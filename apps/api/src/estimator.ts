import { config } from "./config.js";
import { environmentCount, listAnswer, numberAnswer, textAnswer } from "./formbricks.js";
import type { EstimateLine, EstimateSnapshot } from "./types.js";

type PricingItem = {
  currencyCode?: string;
  retailPrice?: number;
  unitPrice?: number;
  unitOfMeasure?: string;
  armRegionName?: string;
  location?: string;
  serviceName?: string;
  serviceFamily?: string;
  meterId?: string;
  meterName?: string;
  productName?: string;
  productId?: string;
  skuId?: string;
  skuName?: string;
  armSkuName?: string;
  type?: string;
  priceType?: string;
  effectiveStartDate?: string;
  tierMinimumUnits?: number;
  isPrimaryMeterRegion?: boolean;
};

type RetailPricesResponse = {
  Items?: PricingItem[];
  NextPageLink?: string | null;
};

type BillableQuantity = {
  quantity: number;
  note?: string;
};

type UsageSpec = {
  label: string;
  unit: string;
  defaultValue: number;
  min: number;
  max: number;
  legacyKey?: string;
};

type ServiceSpec = {
  key: string;
  label: string;
  serviceName: string;
  defaultSku: string;
  skuOptions: string[];
  defaultUnitPrice: number;
  fallbackUnit: string;
  usage: UsageSpec;
  meterPreference?: RegExp;
  skuMeterPreferences?: Record<string, RegExp>;
  productPreference?: RegExp;
  meterExclusion?: RegExp;
  usePrimaryMeter?: boolean;
  apiLookup?: boolean;
};

export type ServiceSkuOption = {
  value: string;
  label: string;
  unitPrice: number;
  unit: string;
  meterName?: string;
  productName?: string;
  armSkuName?: string;
};

export type VmInstance = {
  armSkuName: string;
  displayName: string;
  unitPrice: number;
  unit: string;
  tier: string;
  category: string;
  series: string;
  vCpus?: number;
};

type ServiceSelection = {
  service: ServiceSpec;
  rowIndex: number;
};

const RETAIL_PRICES_API_VERSION = "2023-01-01-preview";
const RETAIL_PRICE_LOOKUP_TIMEOUT_MS = 8000;
const MAX_RETAIL_PRICE_PAGES = 8;
const HOURS_PER_MONTH = 730;
const DAYS_PER_MONTH = 30;
const SECONDS_PER_HOUR = 3600;

export type EstimateServiceCatalogItem = {
  key: string;
  label: string;
  defaultSku: string;
  skuOptions: string[];
  usage: UsageSpec;
};

const services: ServiceSpec[] = [
  {
    key: "app_service",
    label: "App Service",
    serviceName: "Azure App Service",
    defaultSku: "P1 v3",
    skuOptions: ["B1", "B2", "B3", "S1", "S2", "P1 v3", "P2 v3", "P1mv3"],
    defaultUnitPrice: 0.13,
    fallbackUnit: "hour",
    usage: { label: "Runtime", unit: "hours/month", defaultValue: 730, min: 1, max: 744, legacyKey: "monthly_runtime_hours" },
    meterPreference: /App$/i,
    productPreference: /Azure App Service/i,
    meterExclusion: /Stamp|Front End|ASIP|IDH|SSL|Domain|Certificate|IP Address|Custom Hostname|Free Tier/i,
    usePrimaryMeter: false,
  },
  {
    key: "virtual_machine",
    label: "Virtual Machine",
    serviceName: "Virtual Machines",
    defaultSku: "Standard_D2s_v5",
    skuOptions: ["Standard_B2s", "Standard_B4ms", "Standard_D2s_v5", "Standard_D4s_v5", "Standard_E2s_v5", "Standard_F2s_v2"],
    defaultUnitPrice: 0.116,
    fallbackUnit: "hour",
    usage: { label: "Runtime", unit: "hours/month", defaultValue: 730, min: 1, max: 744, legacyKey: "monthly_runtime_hours" },
    meterPreference: /D2s v5|D4s v5|B2s|B4ms|E2s|F2s/i,
    meterExclusion: /Spot|Low Priority|Dev.?Test/i,
    usePrimaryMeter: false,
  },
  {
    key: "azure_sql_database",
    label: "Azure SQL Database",
    serviceName: "SQL Database",
    defaultSku: "General Purpose",
    skuOptions: ["Basic", "Standard S0", "Standard S2", "General Purpose", "Business Critical"],
    defaultUnitPrice: 0.22,
    fallbackUnit: "hour",
    usage: { label: "Runtime", unit: "hours/month", defaultValue: 730, min: 1, max: 744, legacyKey: "monthly_runtime_hours" },
    meterPreference: /General Purpose|Business Critical|Standard|Basic/i,
    meterExclusion: /LTR|Long-Term|Backup|Disaster Recovery|Geo-Replication/i,
    usePrimaryMeter: true,
  },
  {
    key: "storage_account",
    label: "Storage Account",
    serviceName: "Storage",
    defaultSku: "Hot LRS",
    skuOptions: ["Hot LRS", "Hot ZRS", "Cool LRS", "Hot GRS", "Cold LRS", "RA-GRS"],
    defaultUnitPrice: 0.0208,
    fallbackUnit: "GB/month",
    usage: { label: "Storage", unit: "GB/month", defaultValue: 10, min: 0, max: 10240, legacyKey: "storage_gb_per_environment" },
    meterPreference: /Data Stored/i,
    productPreference: /^Blob Storage$|^General Purpose/i,
    meterExclusion: /Replication|Sync|Queue|Table|File|Snapshots|Operations|Transactions|Data Retrieval|Early Delete|Index|Other Operations|Put Block|NFS|Lustre|AMLFS|Managed Disk|Premium.*Managed|Standard.*HDD|Standard.*SSD|Ultra|Point-in-time|Storage Tasks|SSH|SFTP|Smart Tier|Hierarchical|Burst|Disk Transactions/i,
    usePrimaryMeter: true,
  },
  {
    key: "key_vault",
    label: "Key Vault",
    serviceName: "Key Vault",
    defaultSku: "Standard",
    skuOptions: ["Standard", "Premium"],
    defaultUnitPrice: 1,
    fallbackUnit: "vault/month",
    usage: { label: "Vaults", unit: "vault/month", defaultValue: 1, min: 1, max: 10 },
    meterPreference: /Operations|Renewal|Rotation/i,
    productPreference: /^Key Vault$/i,
    meterExclusion: /HSM Pool|Managed HSM/i,
    usePrimaryMeter: false,
    apiLookup: false,
  },
  {
    key: "application_insights_log_analytics",
    label: "Application Insights / Log Analytics",
    serviceName: "Log Analytics",
    defaultSku: "Analytics Logs",
    skuOptions: ["Analytics Logs", "Basic Logs", "Auxiliary Logs"],
    defaultUnitPrice: 3.34,
    fallbackUnit: "GB ingested",
    usage: { label: "Data ingestion", unit: "GB/month", defaultValue: 5, min: 0, max: 1024 },
    meterPreference: /Data Ingestion/i,
    skuMeterPreferences: {
      "Analytics Logs": /Analytics Logs Data Ingestion/i,
      "Log Analytics Pay-as-you-go": /Analytics Logs Data Ingestion/i,
      "Basic Logs": /Basic Logs Data Ingestion/i,
      "Auxiliary Logs": /Auxiliary Logs Data Ingestion/i,
    },
    usePrimaryMeter: true,
  },
  {
    key: "azure_kubernetes_service",
    label: "Azure Kubernetes Service (AKS)",
    serviceName: "Azure Kubernetes Service",
    defaultSku: "Standard cluster",
    skuOptions: ["Free cluster", "Standard cluster", "Uptime SLA", "Long Term Support"],
    defaultUnitPrice: 0.1,
    fallbackUnit: "cluster hour",
    usage: { label: "Cluster runtime", unit: "hours/month", defaultValue: 730, min: 1, max: 744, legacyKey: "monthly_runtime_hours" },
    meterPreference: /Standard Hosted Control Plane|Uptime SLA|Long Term Support/i,
    meterExclusion: /Automatic|Compute Optimized|Network Policy|Free Tier/i,
    usePrimaryMeter: false,
  },
  {
    key: "azure_functions",
    label: "Azure Functions",
    serviceName: "Functions",
    defaultSku: "Consumption",
    skuOptions: ["Consumption", "Premium EP1", "Premium EP2", "Dedicated"],
    defaultUnitPrice: 10,
    fallbackUnit: "function app/month",
    usage: { label: "Function apps", unit: "app/month", defaultValue: 1, min: 1, max: 10 },
    meterPreference: /On Demand Execution Time|Premium Memory Duration|Premium vCPU Duration/i,
    meterExclusion: /Always Ready Baseline|Free Tier|Always Ready Total/i,
    usePrimaryMeter: false,
    apiLookup: false,
  },
  {
    key: "azure_cosmos_db",
    label: "Azure Cosmos DB",
    serviceName: "Azure Cosmos DB",
    defaultSku: "Provisioned 400 RU/s",
    skuOptions: ["Serverless", "Provisioned 400 RU/s", "Provisioned 1000 RU/s"],
    defaultUnitPrice: 6.25,
    fallbackUnit: "RU block-hour",
    usage: { label: "Capacity (100 RU/s blocks)", unit: "100 RU/s blocks", defaultValue: 4, min: 1, max: 100 },
    meterPreference: /100 RU\/s|100 RUs|Serverless/i,
    productPreference: /^Azure Cosmos DB$/i,
    meterExclusion: /Garnet|Materialized Views|Dedicated Gateway|Snapshot|PITR|autoscale|DocumentDB|Graph API/i,
    usePrimaryMeter: false,
  },
  {
    key: "container_apps",
    label: "Azure Container Apps",
    serviceName: "Azure Container Apps",
    defaultSku: "Consumption",
    skuOptions: ["Consumption", "Dedicated workload profile"],
    defaultUnitPrice: 0.062,
    fallbackUnit: "vCPU second",
    usage: { label: "Runtime", unit: "hours/month", defaultValue: 730, min: 1, max: 744, legacyKey: "monthly_runtime_hours" },
    meterPreference: /Standard vCPU Active Usage/i,
    meterExclusion: /GPU|Dedicated|Hybrid|Dynamic Sessions|Idle|Memory/i,
    usePrimaryMeter: false,
  },
  {
    key: "container_registry",
    label: "Azure Container Registry",
    serviceName: "Container Registry",
    defaultSku: "Basic",
    skuOptions: ["Basic", "Standard", "Premium"],
    defaultUnitPrice: 5,
    fallbackUnit: "registry-day",
    usage: { label: "Registries", unit: "registry/month", defaultValue: 1, min: 1, max: 10 },
    meterPreference: /Registry Unit/i,
    meterExclusion: /Connected registry|Replication Unit|Task vCPU/i,
    usePrimaryMeter: false,
  },
  {
    key: "service_bus",
    label: "Azure Service Bus",
    serviceName: "Service Bus",
    defaultSku: "Standard",
    skuOptions: ["Basic", "Standard", "Premium Messaging Unit"],
    defaultUnitPrice: 10,
    fallbackUnit: "namespace/month",
    usage: { label: "Namespaces", unit: "namespace/month", defaultValue: 1, min: 1, max: 10 },
    meterPreference: /Standard Base Unit|Standard Messaging Operations|Basic Messaging Operations|Premium Messaging Unit/i,
    meterExclusion: /Geo Replication|WCF Relay|Hybrid Connections|Brokered Connection/i,
    usePrimaryMeter: false,
  },
  {
    key: "event_hubs",
    label: "Azure Event Hubs",
    serviceName: "Event Hubs",
    defaultSku: "Standard Kafka Endpoint",
    skuOptions: ["Basic Throughput Unit", "Standard Kafka Endpoint", "Premium Processing Unit"],
    defaultUnitPrice: 0.09,
    fallbackUnit: "TU hour",
    usage: { label: "Throughput runtime", unit: "hours/month", defaultValue: 730, min: 1, max: 744, legacyKey: "monthly_runtime_hours" },
    meterPreference: /Standard Kafka Endpoint|Standard Throughput Unit|Basic Throughput Unit|Premium Processing Unit/i,
    meterExclusion: /Geo Replication|Extended Retention|Dedicated Capacity/i,
    skuMeterPreferences: {
      "Basic Throughput Unit": /Basic Throughput Unit|Basic Kafka/i,
      "Standard Kafka Endpoint": /Standard Kafka Endpoint/i,
      "Premium Processing Unit": /Premium Processing Unit/i,
    },
    usePrimaryMeter: false,
  },
  {
    key: "azure_cache_for_redis",
    label: "Azure Cache for Redis",
    serviceName: "Redis Cache",
    defaultSku: "Standard C1",
    skuOptions: ["Basic C0", "Basic C1", "Standard C1", "Standard C2", "Premium P1"],
    defaultUnitPrice: 0.138,
    fallbackUnit: "hour",
    usage: { label: "Runtime", unit: "hours/month", defaultValue: 730, min: 1, max: 744, legacyKey: "monthly_runtime_hours" },
    meterPreference: /C1 Cache|C0 Cache Instance|C0 Cache|P1 Cache Instance|P1 Cache/i,
    productPreference: /Azure Redis Cache Standard|Azure Redis Cache Basic|Azure Redis Cache Premium/i,
    meterExclusion: /Managed Redis|Enterprise|Cache Cluster|Replication/i,
    usePrimaryMeter: false,
  },
  {
    key: "application_gateway",
    label: "Application Gateway",
    serviceName: "Application Gateway",
    defaultSku: "Standard v2",
    skuOptions: ["Standard v2", "WAF v2"],
    defaultUnitPrice: 0.29,
    fallbackUnit: "gateway hour",
    usage: { label: "Gateway runtime", unit: "hours/month", defaultValue: 730, min: 1, max: 744, legacyKey: "monthly_runtime_hours" },
    meterPreference: /Standard Fixed Cost|WAF Fixed Cost/i,
    productPreference: /Application Gateway Standard v2|Application Gateway WAF v2/i,
    meterExclusion: /Containers|Captcha|Basic Application Gateway|Application Gateway for Containers/i,
    skuMeterPreferences: {
      "Standard v2": /Standard Fixed Cost/i,
      "WAF v2": /WAF Fixed Cost/i,
    },
    usePrimaryMeter: false,
  },
  {
    key: "load_balancer",
    label: "Load Balancer",
    serviceName: "Load Balancer",
    defaultSku: "Standard",
    skuOptions: ["Basic", "Standard"],
    defaultUnitPrice: 0.025,
    fallbackUnit: "load-balancer hour",
    usage: { label: "Load balancers", unit: "hours/month", defaultValue: 730, min: 1, max: 744 },
    meterPreference: /Standard|Basic/i,
    usePrimaryMeter: false,
    apiLookup: false,
  },
  {
    key: "azure_firewall",
    label: "Azure Firewall",
    serviceName: "Azure Firewall",
    defaultSku: "Standard",
    skuOptions: ["Basic", "Standard", "Premium"],
    defaultUnitPrice: 1.25,
    fallbackUnit: "firewall hour",
    usage: { label: "Firewall runtime", unit: "hours/month", defaultValue: 730, min: 1, max: 744, legacyKey: "monthly_runtime_hours" },
    meterPreference: /Standard Deployment|Premium Deployment|Basic Deployment/i,
    meterExclusion: /Secured Virtual Hub|Data Processed|Capacity Unit|Forced Tunneling/i,
    usePrimaryMeter: false,
  },
  {
    key: "vpn_gateway",
    label: "VPN Gateway",
    serviceName: "VPN Gateway",
    defaultSku: "VpnGw1",
    skuOptions: ["Basic", "VpnGw1", "VpnGw1AZ", "VpnGw2", "VpnGw3"],
    defaultUnitPrice: 0.19,
    fallbackUnit: "gateway hour",
    usage: { label: "Gateway runtime", unit: "hours/month", defaultValue: 730, min: 1, max: 744, legacyKey: "monthly_runtime_hours" },
    meterPreference: /VpnGw1$|VpnGw2$|VpnGw3$|VpnGw1AZ$|Basic Gateway/i,
    meterExclusion: /Advanced Connectivity Add-On|P2S Connection|S2S Connection/i,
    usePrimaryMeter: false,
  },
  {
    key: "bandwidth",
    label: "Bandwidth",
    serviceName: "Bandwidth",
    defaultSku: "Outbound data transfer",
    skuOptions: ["Outbound data transfer"],
    defaultUnitPrice: 0.12,
    fallbackUnit: "GB/month",
    usage: { label: "Outbound data", unit: "GB/month", defaultValue: 1, min: 0, max: 10240, legacyKey: "estimated_outbound_gb_month" },
    meterPreference: /Data Transfer Out|Outbound|Bandwidth/i,
    usePrimaryMeter: false,
  },
];

export const estimateServiceCatalog: EstimateServiceCatalogItem[] = services.map((service) => ({
  key: service.key,
  label: service.label,
  defaultSku: service.defaultSku,
  skuOptions: service.skuOptions,
  usage: service.usage
}));

export async function estimateFromAnswers(answers: Record<string, unknown>): Promise<EstimateSnapshot> {
  const region = textAnswer(answers, "azure_region", config.DEFAULT_AZURE_REGION);
  const envCount = environmentCount(textAnswer(answers, "environments", "Prod"));
  const selectedServices = selectServices(answers);
  const assumptions = [
    `Region: ${region}`,
    `Environment multiplier: ${envCount}`,
    "Retail prices use Azure Retail Prices API consumption meters with primary meter regions where available.",
    "Prices are monthly public pay-as-you-go estimates captured at submission time and exclude taxes, reservations, savings plans, support, and enterprise discounts."
  ];

  const lines: EstimateLine[] = [];
  for (const selection of selectedServices) {
    lines.push(await estimateService(selection.service, answers, region, envCount, selection.rowIndex));
  }

  const outboundGb = numberAnswer(answers, "estimated_outbound_gb_month", 0);
  const hasBandwidthLine = lines.some((line) => line.service === "Bandwidth");
  if (outboundGb > 0 && !hasBandwidthLine) {
    lines.push({
      service: "Bandwidth",
      region,
      sku: "Outbound data transfer",
      quantity: outboundGb,
      unit: "GB/month",
      unitPrice: 0.12,
      monthlyCost: roundMoney(outboundGb * 0.12),
      currency: "USD",
      source: "fallback-assumption",
      notes: "Fallback rate used until a network-specific estimate is configured."
    });
  }

  return {
    generatedAt: new Date().toISOString(),
    region,
    currency: lines[0]?.currency ?? "USD",
    monthlyTotal: roundMoney(lines.reduce((total, line) => total + line.monthlyCost, 0)),
    lines,
    assumptions
  };
}

function selectServices(answers: Record<string, unknown>): ServiceSelection[] {
  const requireAzureResource = textAnswer(answers, "require_azure_resource", "No").toLowerCase() === "yes";
  if (!requireAzureResource) {
    return [];
  }

  const hasCalculatorRows = services.some((service) => serviceFieldRowCount(answers, service) > 0);
  if (hasCalculatorRows) {
    return services.flatMap((service) => {
      const rowCount = serviceFieldRowCount(answers, service);
      const selections: ServiceSelection[] = [];
      for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
        if (fieldValueAt(answers, `service_${service.key}_include`, rowIndex) === "Yes") {
          selections.push({ service, rowIndex });
        }
      }
      return selections;
    });
  }

  const selected = listAnswer(answers, "azure_resource_services");
  if (selected.length === 0) {
    return services
      .filter((service) => ["App Service", "Storage Account", "Application Insights / Log Analytics"].includes(service.label))
      .map((service) => ({ service, rowIndex: 0 }));
  }

  return selected.flatMap((value) => {
    const service = services.find((item) => value.toLowerCase() === item.label.toLowerCase());
    return service ? [{ service, rowIndex: 0 }] : [];
  });
}

async function estimateService(
  service: ServiceSpec,
  answers: Record<string, unknown>,
  region: string,
  envCount: number,
  rowIndex: number
): Promise<EstimateLine> {
  const skuOverride = serviceSkuAnswer(answers, service, rowIndex);
  const sku = skuOverride || service.defaultSku;
  const serviceCount = serviceNumberAnswer(answers, `service_${service.key}_count`, rowIndex, numberAnswer(answers, "resource_quantity_per_environment", 1));
  const usage = serviceUsageAnswer(answers, service, rowIndex);
  const quantity = envCount * serviceCount * usage;

  if (service.apiLookup !== false) {
  try {
    const meterPreference = service.skuMeterPreferences?.[sku] ?? service.meterPreference;
    let effectiveProductPreference = service.productPreference;
    let effectiveMeterExclusion = service.meterExclusion;
    if (service.key === "virtual_machine") {
      const vmOs = (fieldValueAt(answers, "service_virtual_machine_os", rowIndex) || "linux").toLowerCase();
      if (vmOs === "windows") {
        effectiveProductPreference = /Windows/i;
        effectiveMeterExclusion = /Spot|Low Priority|Dev.?Test/i;
      } else {
        effectiveMeterExclusion = /Windows|Spot|Low Priority|Dev.?Test/i;
      }
    }
    const item = await findRetailPrice(service.serviceName, region, meterPreference, sku, effectiveProductPreference, effectiveMeterExclusion, service.usePrimaryMeter);
    if (item) {
      const unitPrice = item.retailPrice ?? item.unitPrice ?? 0;
      const unit = item.unitOfMeasure ?? service.fallbackUnit;
      const billable = normalizeBillableQuantity(quantity, service.usage.unit, unit);
      const meterDescription = [item.productName, item.skuName, item.meterName].filter(Boolean).join(" / ");
      return {
        service: service.label,
        region,
        sku,
        quantity: billable.quantity,
        unit,
        unitPrice,
        monthlyCost: roundMoney(unitPrice * billable.quantity),
        currency: item.currencyCode ?? "USD",
        source: "azure-retail-prices",
        meterName: item.meterName,
        meterId: item.meterId,
        productName: item.productName,
        skuName: item.skuName,
        armSkuName: item.armSkuName,
        unitOfMeasure: item.unitOfMeasure,
        effectiveStartDate: item.effectiveStartDate,
        tierMinimumUnits: item.tierMinimumUnits,
        isPrimaryMeterRegion: item.isPrimaryMeterRegion,
        notes: [meterDescription, billable.note].filter(Boolean).join(". ")
      };
    }
  } catch (error) {
    console.warn(`Retail price lookup failed for ${service.label}:`, error);
  }
  } // end apiLookup check

  const monthlyCost = service.defaultUnitPrice * quantity;
  return {
    service: service.label,
    region,
    sku,
    quantity,
    unit: service.fallbackUnit,
    unitPrice: service.defaultUnitPrice,
    monthlyCost: roundMoney(monthlyCost),
    currency: "USD",
    source: "fallback-assumption",
    notes: "Azure Retail Prices API did not return a confident meter match; fallback assumption used."
  };
}

function serviceUsageAnswer(answers: Record<string, unknown>, service: ServiceSpec, rowIndex: number): number {
  const fallback = service.usage.legacyKey ? numberAnswer(answers, service.usage.legacyKey, service.usage.defaultValue) : service.usage.defaultValue;
  const value = serviceNumberAnswer(answers, `service_${service.key}_usage`, rowIndex, fallback);
  return Math.min(service.usage.max, Math.max(service.usage.min, value));
}

function serviceSkuAnswer(answers: Record<string, unknown>, service: ServiceSpec, rowIndex: number): string {
  const perServiceSku = fieldValueAt(answers, `service_${service.key}_sku`, rowIndex);
  if (perServiceSku) {
    return perServiceSku;
  }
  return service.label === "Azure SQL Database" ? textAnswer(answers, "database_sku") : textAnswer(answers, "compute_sku_or_plan");
}

function serviceNumberAnswer(answers: Record<string, unknown>, key: string, rowIndex: number, fallback: number): number {
  const raw = fieldValueAt(answers, key, rowIndex) || String(fallback);
  const parsed = Number.parseFloat(raw.replace(/,/g, ""));
  return Number.isFinite(parsed) && parsed >= 0 ? parsed : fallback;
}

function serviceFieldRowCount(answers: Record<string, unknown>, service: ServiceSpec): number {
  return Math.max(
    fieldValues(answers[`service_${service.key}_include`]).length,
    fieldValues(answers[`service_${service.key}_sku`]).length,
    fieldValues(answers[`service_${service.key}_count`]).length,
    fieldValues(answers[`service_${service.key}_usage`]).length
  );
}

function fieldValueAt(answers: Record<string, unknown>, key: string, rowIndex: number): string {
  return fieldValues(answers[key])[rowIndex]?.trim() ?? "";
}

function fieldValues(value: unknown): string[] {
  if (Array.isArray(value)) {
    return value.flatMap(fieldValues);
  }
  return value === undefined || value === null ? [] : [String(value)];
}

async function findRetailPrice(
  serviceName: string,
  region: string,
  meterPreference?: RegExp,
  sku?: string,
  productPreference?: RegExp,
  meterExclusion?: RegExp,
  usePrimaryMeter?: boolean
): Promise<PricingItem | undefined> {
  const filter = `serviceName eq '${escapeOData(serviceName)}' and armRegionName eq '${escapeOData(region)}' and priceType eq 'Consumption'`;
  const url = retailPricesUrl();
  url.searchParams.set("$filter", filter);
  if (usePrimaryMeter) {
    url.searchParams.set("meterRegion", "primary");
  }

  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), RETAIL_PRICE_LOOKUP_TIMEOUT_MS);
  try {
    const items = await fetchRetailPricePages(url, controller.signal);
    return selectRetailPriceItem(items, meterPreference, sku, productPreference, meterExclusion);
  } finally {
    clearTimeout(timeout);
  }
}

function retailPricesUrl(): URL {
  const url = new URL(config.AZURE_RETAIL_PRICES_ENDPOINT);
  if (!url.searchParams.has("api-version")) {
    url.searchParams.set("api-version", RETAIL_PRICES_API_VERSION);
  }
  return url;
}

async function fetchRetailPricePages(url: URL, signal: AbortSignal): Promise<PricingItem[]> {
  const items: PricingItem[] = [];
  let nextUrl: string | undefined = url.toString();

  for (let page = 0; page < MAX_RETAIL_PRICE_PAGES && nextUrl; page += 1) {
    const response = await fetch(nextUrl, { signal });
    if (!response.ok) {
      throw new Error(`Azure Retail Prices API returned ${response.status}`);
    }

    const body = (await response.json()) as RetailPricesResponse;
    items.push(...(body.Items ?? []));
    nextUrl = body.NextPageLink ?? undefined;
  }

  return items;
}

function selectRetailPriceItem(items: PricingItem[], meterPreference?: RegExp, sku?: string, productPreference?: RegExp, meterExclusion?: RegExp): PricingItem | undefined {
  return items
    .filter(isConsumptionPrice)
    .map((item) => ({ item, score: scorePricingItem(item, meterPreference, sku, productPreference, meterExclusion) }))
    .sort((left, right) => right.score - left.score || comparePricingItems(left.item, right.item))[0]?.item;
}

function isConsumptionPrice(item: PricingItem): boolean {
  const priceType = item.priceType ?? item.type;
  const price = item.retailPrice ?? item.unitPrice;
  return (!priceType || priceType === "Consumption") && typeof price === "number" && Number.isFinite(price);
}

function scorePricingItem(item: PricingItem, meterPreference?: RegExp, sku?: string, productPreference?: RegExp, meterExclusion?: RegExp): number {
  const itemText = pricingItemText(item);
  let score = 0;

  if (sku && pricingItemMatchesSku(item, sku)) {
    score += 100;
  }
  if (meterPreference?.test(itemText)) {
    score += 70;
  }
  if (productPreference?.test(itemText)) {
    score += 40;
  }
  if (item.isPrimaryMeterRegion) {
    score += 25;
  }
  if ((item.currencyCode ?? "USD") === "USD") {
    score += 10;
  }
  if (item.retailPrice !== undefined) {
    score += 5;
  }
  if ((item.retailPrice ?? item.unitPrice ?? 0) > 0) {
    score += 20;
  }
  if (/free benefit|trial/i.test(itemText)) {
    score -= 60;
  }
  if (/dev.?test|spot|low priority/i.test(itemText)) {
    score -= 80;
  }
  if (meterExclusion?.test(itemText)) {
    score -= 300;
  }

  return score;
}

function comparePricingItems(left: PricingItem, right: PricingItem): number {
  const leftName = pricingItemText(left);
  const rightName = pricingItemText(right);
  return leftName.localeCompare(rightName);
}

function pricingItemMatchesSku(item: PricingItem, sku: string): boolean {
  const selectedSku = normalizePriceText(sku);
  return [item.skuName, item.armSkuName, item.productName, item.meterName].some((value) => normalizePriceText(value ?? "").includes(selectedSku));
}

function pricingItemText(item: PricingItem): string {
  return [item.productName, item.skuName, item.armSkuName, item.meterName, item.unitOfMeasure].filter(Boolean).join(" ");
}

function normalizeBillableQuantity(quantity: number, inputUnit: string, priceUnit: string): BillableQuantity {
  const normalizedInputUnit = normalizePriceText(inputUnit);
  const normalizedPriceUnit = normalizePriceText(priceUnit);

  // Scale divisors: 1M, 10K, 100 GB, etc.
  const divisor = priceUnitDivisor(normalizedPriceUnit);
  if (divisor > 1) {
    return {
      quantity: roundUsage(quantity / divisor),
      note: `${quantity} ${inputUnit} normalised to Azure meter unit ${priceUnit}`
    };
  }

  // GB → TB
  if (normalizedInputUnit.includes("gb") && normalizedPriceUnit.includes("tb")) {
    return {
      quantity: roundUsage(quantity / 1024),
      note: `${quantity} ${inputUnit} normalised to Azure meter unit ${priceUnit}`
    };
  }

  // Monthly capacity/count (non-time, non-storage input) → per-hour meter
  // e.g. Cosmos DB "100 RU/s blocks" → "1/Hour"; Container Registry "registry/month" → "1/Day"
  const isNonTimeInput =
    !normalizedInputUnit.includes("hour") &&
    !normalizedInputUnit.includes("day") &&
    !normalizedInputUnit.includes("second") &&
    !normalizedInputUnit.includes("gb") &&
    !normalizedInputUnit.includes("tb");

  if (isNonTimeInput && normalizedPriceUnit.endsWith("hour")) {
    return {
      quantity: roundUsage(quantity * HOURS_PER_MONTH),
      note: `${quantity} ${inputUnit} × ${HOURS_PER_MONTH} hrs/month`
    };
  }

  if (isNonTimeInput && normalizedPriceUnit.includes("day")) {
    return {
      quantity: roundUsage(quantity * DAYS_PER_MONTH),
      note: `${quantity} ${inputUnit} × ${DAYS_PER_MONTH} days/month`
    };
  }

  // Hours/month → per-second meter (e.g. Container Apps vCPU seconds)
  if (normalizedInputUnit.includes("hour") && normalizedPriceUnit.includes("second")) {
    return {
      quantity: roundUsage(quantity * SECONDS_PER_HOUR),
      note: `${quantity} hrs × ${SECONDS_PER_HOUR} sec/hr`
    };
  }

  return { quantity };
}

function priceUnitDivisor(normalizedPriceUnit: string): number {
  if (normalizedPriceUnit.includes("10k") || normalizedPriceUnit.includes("10000")) {
    return 10000;
  }
  if (normalizedPriceUnit.includes("1million") || normalizedPriceUnit.includes("million") || normalizedPriceUnit.includes("1000000")) {
    return 1000000;
  }
  if (normalizedPriceUnit.includes("100gb")) {
    return 100;
  }
  return 1;
}

function normalizePriceText(value: string): string {
  return value.toLowerCase().replace(/[^a-z0-9]/g, "");
}

function escapeOData(value: string): string {
  return value.replace(/'/g, "''");
}

// ── Public API for dynamic pickers ──────────────────────────────────────────

/** Returns deduplicated SKU options with real prices for a service + region. */
export async function getServiceSkus(serviceKey: string, region: string): Promise<ServiceSkuOption[]> {
  const service = services.find((s) => s.key === serviceKey);
  if (!service || serviceKey === "virtual_machine") return [];

  const filter = `serviceName eq '${escapeOData(service.serviceName)}' and armRegionName eq '${escapeOData(region)}' and priceType eq 'Consumption'`;
  const url = retailPricesUrl();
  url.searchParams.set("$filter", filter);
  if (service.usePrimaryMeter) url.searchParams.set("meterRegion", "primary");

  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), RETAIL_PRICE_LOOKUP_TIMEOUT_MS);
  try {
    const items = await fetchRetailPricePages(url, controller.signal);
    return extractSkuOptions(items, service);
  } catch (error) {
    console.warn(`Service SKU lookup failed for ${service.label}:`, error);
    return [];
  } finally {
    clearTimeout(timeout);
  }
}

function extractSkuOptions(items: PricingItem[], service: ServiceSpec): ServiceSkuOption[] {
  const exclusion = service.meterExclusion;
  const productFilter = service.productPreference;

  const candidates = items.filter((item) => {
    if (!isConsumptionPrice(item)) return false;
    const text = pricingItemText(item);
    if (/free|trial|dev.?test|spot|low priority|always free/i.test(text)) return false;
    if (exclusion?.test(text)) return false;
    if ((item.retailPrice ?? 0) <= 0) return false;
    // When productPreference is set, hard-filter on productName to remove unrelated service families
    if (productFilter && !productFilter.test(item.productName ?? "")) return false;
    return true;
  });

  // Group by skuName (user-friendly label) before armSkuName to collapse Linux/Windows duplicates
  const grouped = new Map<string, { item: PricingItem; score: number }>();
  for (const item of candidates) {
    const key = item.skuName || item.armSkuName || item.meterName;
    if (!key) continue;
    const score = scorePricingItem(item, service.meterPreference, undefined, undefined);
    const existing = grouped.get(key);
    if (!existing || score > existing.score) grouped.set(key, { item, score });
  }

  return Array.from(grouped.values())
    .map(({ item }) => {
      const unitPrice = item.retailPrice ?? 0;
      const unit = item.unitOfMeasure ?? "1 Hour";
      const name = item.skuName || item.armSkuName || item.meterName || "";
      const priceStr = unitPrice < 0.01 ? unitPrice.toFixed(6) : unitPrice.toFixed(4);
      const unitShort = unit.replace(/^1\s*/i, "");
      return {
        value: name,
        label: `${name} \u2014 $${priceStr}/${unitShort}`,
        unitPrice,
        unit,
        meterName: item.meterName,
        productName: item.productName,
        armSkuName: item.armSkuName,
      };
    })
    .sort((a, b) => a.unitPrice - b.unitPrice)
    .slice(0, 50); // cap to keep the dropdown usable
}

/** Returns all VM instances for a region/OS from the Retail Prices API. */
export async function getVmInstances(region: string, os: string): Promise<VmInstance[]> {
  const filter = `serviceName eq 'Virtual Machines' and armRegionName eq '${escapeOData(region)}' and priceType eq 'Consumption'`;
  const url = retailPricesUrl();
  url.searchParams.set("$filter", filter);

  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 15000);
  try {
    const items = await fetchRetailPricePages(url, controller.signal);
    const isWindows = os.toLowerCase() === "windows";
    const osFiltered = items.filter((item) => {
      const hasWindows = /windows/i.test(item.productName ?? "");
      return isWindows ? hasWindows : !hasWindows;
    });

    // Keep the lowest-priced meter per armSkuName (base on-demand rate)
    const byArm = new Map<string, PricingItem>();
    for (const item of osFiltered) {
      if (!item.armSkuName) continue;
      if ((item.retailPrice ?? 0) <= 0) continue;
      if (/spot|low.?priority|dev.?test/i.test(pricingItemText(item))) continue;
      const existing = byArm.get(item.armSkuName);
      if (!existing || (item.retailPrice ?? 0) < (existing.retailPrice ?? 0)) {
        byArm.set(item.armSkuName, item);
      }
    }

    return Array.from(byArm.values())
      .map((item) => ({
        armSkuName: item.armSkuName!,
        displayName: item.skuName ?? item.armSkuName!,
        unitPrice: item.retailPrice ?? 0,
        unit: item.unitOfMeasure ?? "1 Hour",
        tier: item.armSkuName!.startsWith("Basic_") ? "Basic" : "Standard",
        category: inferVmCategory(item.armSkuName!),
        series: inferVmSeries(item.armSkuName!),
        vCpus: parseVmVcpus(item.armSkuName!),
      }))
      .sort((a, b) => a.armSkuName.localeCompare(b.armSkuName));
  } finally {
    clearTimeout(timeout);
  }
}

function inferVmCategory(armSkuName: string): string {
  const norm = armSkuName.replace(/^(Standard_|Basic_)/i, "").toUpperCase();
  if (/^N/.test(norm)) return "GPU";
  if (/^H/.test(norm)) return "High performance compute";
  if (/^L/.test(norm)) return "Storage optimized";
  if (/^F/.test(norm)) return "Compute optimized";
  if (/^(E|M)/.test(norm)) return "Memory optimized";
  return "General purpose";
}

function inferVmSeries(armSkuName: string): string {
  const m = armSkuName.match(/(?:Standard|Basic)_([A-Za-z]+)/i);
  if (!m) return "Other";
  const base = m[1].replace(/\d.*$/, "");
  const v = armSkuName.match(/_v(\d+)/i);
  return `${base}${v ? ` v${v[1]}` : ""} series`;
}

function parseVmVcpus(armSkuName: string): number | undefined {
  const m = armSkuName.match(/(?:Standard|Basic)_[A-Za-z]+([0-9]+)/i);
  return m ? Number.parseInt(m[1], 10) : undefined;
}

function roundMoney(value: number): number {
  return Math.round(value * 100) / 100;
}

function roundUsage(value: number): number {
  return Math.round(value * 10000) / 10000;
}
