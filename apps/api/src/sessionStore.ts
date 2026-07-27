import { Buffer } from "node:buffer";
import { TableClient } from "@azure/data-tables";
import { DefaultAzureCredential } from "@azure/identity";
import session, { type SessionData } from "express-session";

type AzureTableSessionStoreOptions = {
  storageAccountName: string;
  tableName: string;
};

type SessionEntity = {
  partitionKey: string;
  rowKey: string;
  data: string;
  expiresAt: string;
};

const sessionPartitionKey = "sessions";
const defaultSessionTtlMs = 8 * 60 * 60 * 1000;

export function createAzureTableSessionStore(options: AzureTableSessionStoreOptions): session.Store {
  return new AzureTableSessionStore(options);
}

class AzureTableSessionStore extends session.Store {
  private readonly tableClient: TableClient;

  constructor(options: AzureTableSessionStoreOptions) {
    super();
    const credential = new DefaultAzureCredential();
    this.tableClient = new TableClient(`https://${options.storageAccountName}.table.core.windows.net`, options.tableName, credential);
  }

  get(sid: string, callback: (error: unknown, session?: SessionData | null) => void): void {
    this.getSession(sid).then((storedSession) => callback(null, storedSession)).catch((error) => callback(error));
  }

  set(sid: string, sess: SessionData, callback?: (error?: unknown) => void): void {
    this.setSession(sid, sess).then(() => callback?.()).catch((error) => callback?.(error));
  }

  destroy(sid: string, callback?: (error?: unknown) => void): void {
    this.destroySession(sid).then(() => callback?.()).catch((error) => callback?.(error));
  }

  touch(sid: string, sess: SessionData, callback?: (error?: unknown) => void): void {
    this.set(sid, sess, callback);
  }

  private async getSession(sid: string): Promise<SessionData | null> {
    try {
      const entity = await this.tableClient.getEntity<SessionEntity>(sessionPartitionKey, rowKeyForSession(sid));
      if (new Date(entity.expiresAt).getTime() <= Date.now()) {
        await this.destroySession(sid);
        return null;
      }
      return JSON.parse(entity.data) as SessionData;
    } catch (error) {
      if (isNotFound(error)) {
        return null;
      }
      throw error;
    }
  }

  private async setSession(sid: string, sess: SessionData): Promise<void> {
    await this.tableClient.upsertEntity(
      {
        partitionKey: sessionPartitionKey,
        rowKey: rowKeyForSession(sid),
        data: JSON.stringify(sess),
        expiresAt: sessionExpiresAt(sess).toISOString()
      },
      "Replace"
    );
  }

  private async destroySession(sid: string): Promise<void> {
    try {
      await this.tableClient.deleteEntity(sessionPartitionKey, rowKeyForSession(sid));
    } catch (error) {
      if (!isNotFound(error)) {
        throw error;
      }
    }
  }
}

function rowKeyForSession(sid: string): string {
  return Buffer.from(sid, "utf8").toString("base64url");
}

function sessionExpiresAt(sess: SessionData): Date {
  const expires = sess.cookie?.expires;
  if (expires instanceof Date && Number.isFinite(expires.getTime())) {
    return expires;
  }
  if (typeof expires === "string") {
    const parsedExpires = new Date(expires);
    if (Number.isFinite(parsedExpires.getTime())) {
      return parsedExpires;
    }
  }
  if (typeof sess.cookie?.maxAge === "number" && Number.isFinite(sess.cookie.maxAge)) {
    return new Date(Date.now() + sess.cookie.maxAge);
  }
  return new Date(Date.now() + defaultSessionTtlMs);
}

function isNotFound(error: unknown): boolean {
  return typeof error === "object" && error !== null && "statusCode" in error && error.statusCode === 404;
}