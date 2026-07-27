import { mkdir, readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import { TableClient, odata } from "@azure/data-tables";
import { DefaultAzureCredential } from "@azure/identity";
import { BlobServiceClient } from "@azure/storage-blob";
import type { AzureInfraRequest } from "./types.js";

type StoreBackend = {
  all(): Promise<AzureInfraRequest[]>;
  get(id: string): Promise<AzureInfraRequest | undefined>;
  getByFormbricksResponseId(responseId: string): Promise<AzureInfraRequest | undefined>;
  save(request: AzureInfraRequest): Promise<void>;
  delete(id: string): Promise<boolean>;
};

export type RequestStoreOptions =
  | { backend?: "file" }
  | {
      backend: "azure";
      storageAccountName: string;
      blobContainerName: string;
      tableName: string;
    };

export class RequestStore {
  private readonly backend: StoreBackend;

  constructor(dataDir: string, options: RequestStoreOptions = { backend: "file" }) {
    this.backend = options.backend === "azure" ? new AzureRequestStore(options) : new FileRequestStore(dataDir);
  }

  async all(): Promise<AzureInfraRequest[]> {
    return this.backend.all();
  }

  async get(id: string): Promise<AzureInfraRequest | undefined> {
    return this.backend.get(id);
  }

  async getByFormbricksResponseId(responseId: string): Promise<AzureInfraRequest | undefined> {
    return this.backend.getByFormbricksResponseId(responseId);
  }

  async save(request: AzureInfraRequest): Promise<void> {
    await this.backend.save(request);
  }

  async delete(id: string): Promise<boolean> {
    return this.backend.delete(id);
  }
}

class FileRequestStore implements StoreBackend {
  private readonly filePath: string;

  constructor(dataDir: string) {
    this.filePath = path.join(dataDir, "requests.json");
  }

  async all(): Promise<AzureInfraRequest[]> {
    return this.readAll();
  }

  async get(id: string): Promise<AzureInfraRequest | undefined> {
    return (await this.readAll()).find((request) => request.id === id);
  }

  async getByFormbricksResponseId(responseId: string): Promise<AzureInfraRequest | undefined> {
    return (await this.readAll()).find((request) => request.formbricksResponseId === responseId);
  }

  async save(request: AzureInfraRequest): Promise<void> {
    const requests = await this.readAll();
    const index = requests.findIndex((item) => item.id === request.id);
    if (index >= 0) {
      requests[index] = request;
    } else {
      requests.unshift(request);
    }
    await this.writeAll(requests);
  }

  async delete(id: string): Promise<boolean> {
    const requests = await this.readAll();
    const remainingRequests = requests.filter((request) => request.id !== id);
    if (remainingRequests.length === requests.length) {
      return false;
    }
    await this.writeAll(remainingRequests);
    return true;
  }

  private async readAll(): Promise<AzureInfraRequest[]> {
    try {
      const raw = await readFile(this.filePath, "utf8");
      return JSON.parse(raw) as AzureInfraRequest[];
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === "ENOENT") {
        return [];
      }
      throw error;
    }
  }

  private async writeAll(requests: AzureInfraRequest[]): Promise<void> {
    await mkdir(path.dirname(this.filePath), { recursive: true });
    await writeFile(this.filePath, `${JSON.stringify(requests, null, 2)}\n`, "utf8");
  }
}

class AzureRequestStore implements StoreBackend {
  private readonly containerClient;
  private readonly tableClient: TableClient;

  constructor(options: Extract<RequestStoreOptions, { backend: "azure" }>) {
    const credential = new DefaultAzureCredential();
    const blobServiceClient = new BlobServiceClient(`https://${options.storageAccountName}.blob.core.windows.net`, credential);
    this.containerClient = blobServiceClient.getContainerClient(options.blobContainerName);
    this.tableClient = new TableClient(`https://${options.storageAccountName}.table.core.windows.net`, options.tableName, credential);
  }

  async all(): Promise<AzureInfraRequest[]> {
    await this.ensureStorage();
    const requests: AzureInfraRequest[] = [];
    for await (const entity of this.tableClient.listEntities<RequestIndexEntity>({ queryOptions: { filter: odata`PartitionKey eq ${requestPartitionKey}` } })) {
      const request = await this.downloadRequest(entity.blobName);
      if (request) {
        requests.push(request);
      }
    }
    return requests.sort((left, right) => right.createdAt.localeCompare(left.createdAt));
  }

  async get(id: string): Promise<AzureInfraRequest | undefined> {
    await this.ensureStorage();
    try {
      const entity = await this.tableClient.getEntity<RequestIndexEntity>(requestPartitionKey, id);
      return await this.downloadRequest(entity.blobName);
    } catch (error) {
      if (isNotFound(error)) {
        return undefined;
      }
      throw error;
    }
  }

  async getByFormbricksResponseId(responseId: string): Promise<AzureInfraRequest | undefined> {
    return (await this.all()).find((request) => request.formbricksResponseId === responseId);
  }

  async save(request: AzureInfraRequest): Promise<void> {
    await this.ensureStorage();
    const blobName = requestBlobName(request.id);
    const blobClient = this.containerClient.getBlockBlobClient(blobName);
    await blobClient.uploadData(Buffer.from(`${JSON.stringify(request, null, 2)}\n`, "utf8"), {
      blobHTTPHeaders: { blobContentType: "application/json" }
    });
    await this.tableClient.upsertEntity(toRequestIndexEntity(request, blobName), "Replace");
  }

  async delete(id: string): Promise<boolean> {
    await this.ensureStorage();
    try {
      const entity = await this.tableClient.getEntity<RequestIndexEntity>(requestPartitionKey, id);
      await this.containerClient.getBlockBlobClient(entity.blobName).deleteIfExists();
      await this.tableClient.deleteEntity(requestPartitionKey, id);
      return true;
    } catch (error) {
      if (isNotFound(error)) {
        return false;
      }
      throw error;
    }
  }

  private async ensureStorage(): Promise<void> {
    // Storage resources are provisioned outside the app so locked-down accounts do not need runtime create permissions.
    return Promise.resolve();
  }

  private async downloadRequest(blobName: string): Promise<AzureInfraRequest | undefined> {
    try {
      const buffer = await this.containerClient.getBlockBlobClient(blobName).downloadToBuffer();
      return JSON.parse(buffer.toString("utf8")) as AzureInfraRequest;
    } catch (error) {
      if (isNotFound(error)) {
        return undefined;
      }
      throw error;
    }
  }
}

type RequestIndexEntity = {
  partitionKey: string;
  rowKey: string;
  blobName: string;
  status: AzureInfraRequest["status"];
  projectName: string;
  projectOwner: string;
  requesterName?: string;
  requesterEmail?: string;
  department: string;
  costCentreCode: string;
  createdAt: string;
  updatedAt: string;
  monthlyTotal: number;
  currency: string;
  formbricksResponseId?: string;
};

const requestPartitionKey = "requests";

function requestBlobName(requestId: string): string {
  return `requests/${requestId}.json`;
}

function toRequestIndexEntity(request: AzureInfraRequest, blobName: string): RequestIndexEntity {
  return {
    partitionKey: requestPartitionKey,
    rowKey: request.id,
    blobName,
    status: request.status,
    projectName: request.projectName,
    projectOwner: request.projectOwner,
    requesterName: request.requesterName,
    requesterEmail: request.requesterEmail,
    department: request.department,
    costCentreCode: request.costCentreCode,
    createdAt: request.createdAt,
    updatedAt: request.updatedAt,
    monthlyTotal: request.estimate.monthlyTotal,
    currency: request.estimate.currency,
    formbricksResponseId: request.formbricksResponseId
  };
}

function isNotFound(error: unknown): boolean {
  return typeof error === "object" && error !== null && "statusCode" in error && error.statusCode === 404;
}

function isAlreadyExists(error: unknown): boolean {
  return typeof error === "object" && error !== null && "statusCode" in error && error.statusCode === 409;
}
