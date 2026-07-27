import ExcelJS from "exceljs";
import { parse as parseCsv } from "csv-parse/sync";
import type { EstimateLine, EstimateSnapshot } from "./types.js";

type ExcelLoadBuffer = Parameters<ExcelJS.Workbook["xlsx"]["load"]>[0];

type ParsedRow = {
  service: string;
  sku: string;
  region: string;
  quantity: number;
  unit: string;
  unitPrice: number;
  monthlyCost: number;
  currency: string;
  description: string;
  rawText: string;
};

const DEFAULT_REGION = "unknown";
const DEFAULT_CURRENCY = "USD";
const totalRowPattern = /\b(total|subtotal|grand total|estimated monthly cost|estimated upfront cost)\b/i;
const headerPattern = /service|product|description|region|quantity|qty|unit|price|cost|monthly|sku|meter/i;
const monthlyCostHeaderKeys = ["estimated monthly", "monthly cost", "monthly", "cost/month", "cost"];
const supportedFilePattern = /\.(csv|xlsx)$/i;

export async function parseAzureCalculatorEstimate(buffer: Buffer, fileName: string): Promise<EstimateSnapshot> {
  if (!supportedFilePattern.test(fileName)) {
    throw new Error("Upload the Azure Pricing Calculator estimate as CSV or XLSX.");
  }

  const rows = fileName.toLowerCase().endsWith(".csv") ? rowsFromCsv(buffer) : await rowsFromXlsx(buffer);

  const parsedRows = extractEstimateRows(rows);
  if (parsedRows.length === 0) {
    throw new Error("Could not find Azure Calculator estimate rows. Export the estimate as CSV or Excel, then upload the exported file.");
  }

  const currency = parsedRows.find((row) => row.currency)?.currency || DEFAULT_CURRENCY;
  const region = mostCommon(parsedRows.map((row) => row.region).filter((value) => value && value !== DEFAULT_REGION)) || DEFAULT_REGION;
  const lines: EstimateLine[] = parsedRows.map((row) => ({
    service: row.service,
    region: row.region || region,
    sku: row.sku,
    quantity: row.quantity,
    unit: row.unit,
    unitPrice: row.unitPrice,
    monthlyCost: row.monthlyCost,
    currency: row.currency || currency,
    source: "azure-pricing-calculator",
    notes: row.description || row.rawText
  }));

  return {
    generatedAt: new Date().toISOString(),
    region,
    currency,
    monthlyTotal: roundMoney(lines.reduce((total, line) => total + line.monthlyCost, 0)),
    lines,
    assumptions: [`Imported from Azure Pricing Calculator export ${fileName}.`, "Imported line totals are stored as monthly costs from the calculator export."]
  };
}

function extractEstimateRows(rows: unknown[][]): ParsedRow[] {
  let headers: string[] = [];
  const parsedRows: ParsedRow[] = [];

  for (const row of rows) {
    const cells = row.map((cell) => String(cell ?? "").trim());
    if (cells.every((cell) => cell.length === 0)) {
      continue;
    }

    if (looksLikeHeader(cells)) {
      headers = cells.map(normalizeHeader);
      continue;
    }

    const parsed = headers.length > 0 ? parseWithHeaders(cells, headers) : parseWithoutHeaders(cells);
    if (parsed) {
      parsedRows.push(parsed);
    }
  }

  return parsedRows;
}

function looksLikeHeader(cells: string[]): boolean {
  const matches = cells.filter((cell) => headerPattern.test(cell)).length;
  return matches >= 2 && cells.some((cell) => /monthly|cost|price/i.test(cell));
}

function parseWithHeaders(cells: string[], headers: string[]): ParsedRow | null {
  const value = (...keys: string[]) => {
    for (const key of keys) {
      const index = headers.findIndex((header) => header.includes(key));
      if (index >= 0 && cells[index]) {
        return cells[index];
      }
    }
    return "";
  };

  const rawText = cells.filter(Boolean).join(" | ");
  const service = value("service type", "service", "product name", "product", "category") || firstTextCell(cells);
  if (!service || totalRowPattern.test(service)) {
    return null;
  }

  const hasMonthlyCostHeader = monthlyCostHeaderKeys.some((key) => headers.some((header) => header.includes(key)));
  const monthlyText = value(...monthlyCostHeaderKeys);
  const monthlyCost = parseMoney(monthlyText || (hasMonthlyCostHeader ? "" : lastMoneyCell(cells)));
  if (!Number.isFinite(monthlyCost) || monthlyCost <= 0) {
    return null;
  }

  const quantity = parseNumber(value("quantity", "qty")) || 1;
  const unitPrice = parseMoney(value("unit price", "price")) || roundMoney(monthlyCost / Math.max(quantity, 1));
  const customName = value("custom name", "name");
  const description = value("description");
  const sku = value("sku", "meter") || customName || service;
  const region = value("region", "location") || DEFAULT_REGION;
  const unit = value("unit", "billing unit", "meter unit") || "line";

  return {
    service,
    sku,
    region,
    quantity,
    unit,
    unitPrice,
    monthlyCost: roundMoney(monthlyCost),
    currency: detectCurrency(monthlyText || rawText),
    description,
    rawText
  };
}

function parseWithoutHeaders(cells: string[]): ParsedRow | null {
  const rawText = cells.filter(Boolean).join(" | ");
  const service = firstTextCell(cells);
  const monthlyCost = parseMoney(lastMoneyCell(cells));
  if (!service || totalRowPattern.test(service) || !Number.isFinite(monthlyCost) || monthlyCost <= 0) {
    return null;
  }

  return {
    service,
    sku: cells.find((cell) => cell !== service && /[A-Za-z]/.test(cell)) || service,
    region: cells.find((cell) => /^[a-z]+[a-z0-9-]*$/.test(cell) && cell.length > 5) || DEFAULT_REGION,
    quantity: 1,
    unit: "month",
    unitPrice: roundMoney(monthlyCost),
    monthlyCost: roundMoney(monthlyCost),
    currency: detectCurrency(rawText),
    description: "",
    rawText
  };
}

function normalizeHeader(value: string): string {
  return value.toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
}

function firstTextCell(cells: string[]): string {
  return cells.find((cell) => /[A-Za-z]/.test(cell) && !totalRowPattern.test(cell) && !/^https?:/i.test(cell)) || "";
}

function lastMoneyCell(cells: string[]): string {
  return [...cells].reverse().find((cell) => /[$£€]|\b[A-Z]{3}\b|\d+[,.]\d{2}\b/.test(cell)) || "";
}

function parseMoney(value: string): number {
  const withoutCurrencyWords = value.replace(/\b(USD|AUD|NZD|EUR|GBP|CAD|JPY|INR)\b/gi, "");
  if (/[A-Za-z]/.test(withoutCurrencyWords)) {
    return Number.NaN;
  }

  const cleaned = value.replace(/\(([^)]+)\)/, "-$1").replace(/[^0-9.,-]/g, "");
  if (!cleaned) {
    return Number.NaN;
  }
  const normalized = cleaned.includes(",") && cleaned.includes(".") ? cleaned.replace(/,/g, "") : cleaned.replace(/,/g, ".");
  return Number(normalized);
}

function parseNumber(value: string): number {
  const parsed = Number(value.replace(/[^0-9.-]/g, ""));
  return Number.isFinite(parsed) ? parsed : Number.NaN;
}

function detectCurrency(value: string): string {
  const code = value.match(/\b(USD|AUD|NZD|EUR|GBP|CAD|JPY|INR)\b/i)?.[1];
  if (code) {
    return code.toUpperCase();
  }
  if (value.includes("€")) return "EUR";
  if (value.includes("£")) return "GBP";
  return DEFAULT_CURRENCY;
}

function roundMoney(value: number): number {
  return Math.round(value * 100) / 100;
}

function mostCommon(values: string[]): string {
  const counts = new Map<string, number>();
  for (const value of values) {
    counts.set(value, (counts.get(value) || 0) + 1);
  }
  return [...counts.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] || "";
}

async function rowsFromXlsx(buffer: Buffer): Promise<string[][]> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as unknown as ExcelLoadBuffer);
  const rows: string[][] = [];

  workbook.eachSheet((worksheet) => {
    worksheet.eachRow({ includeEmpty: false }, (row) => {
      const cells = Array.from({ length: row.cellCount }, (_unused, index) => row.getCell(index + 1).text.trim());
      rows.push(trimTrailingEmptyCells(cells));
    });
  });

  return rows;
}

function rowsFromCsv(buffer: Buffer): string[][] {
  return parseCsv(buffer.toString("utf8"), {
    bom: true,
    relaxColumnCount: true,
    skipEmptyLines: false,
    trim: true
  }).map((row: string[]) => trimTrailingEmptyCells(row));
}

function trimTrailingEmptyCells(cells: string[]): string[] {
  const trimmed = [...cells];
  while (trimmed.length > 0 && !trimmed[trimmed.length - 1]) {
    trimmed.pop();
  }
  return trimmed;
}