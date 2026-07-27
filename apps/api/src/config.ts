import "dotenv/config";
import { z } from "zod";

const booleanEnv = (defaultValue: boolean) =>
  z
    .preprocess((value) => {
      if (typeof value !== "string") {
        return value;
      }

      const normalized = value.trim().toLowerCase();
      if (["true", "1", "yes", "on"].includes(normalized)) {
        return true;
      }
      if (["false", "0", "no", "off", ""].includes(normalized)) {
        return false;
      }

      return value;
    }, z.boolean())
    .default(defaultValue);

const optionalUuidEnv = z.preprocess((value) => {
  if (typeof value === "string" && value.trim() === "") {
    return undefined;
  }

  return value;
}, z.string().uuid().optional());

const optionalNonEmptyEnv = z.preprocess((value) => {
  if (typeof value === "string" && value.trim() === "") {
    return undefined;
  }

  return value;
}, z.string().min(1).optional());

const envSchema = z.object({
  PORT: z.coerce.number().int().positive().default(7071),
  APP_BASE_URL: z.string().url().default("http://localhost:7071"),
  CANONICAL_HOST_REDIRECT: booleanEnv(false),
  DATA_DIR: z.string().default("./data"),
  REQUEST_STORAGE_BACKEND: z.enum(["file", "azure"]).default("file"),
  AZURE_STORAGE_ACCOUNT_NAME: optionalNonEmptyEnv,
  AZURE_STORAGE_BLOB_CONTAINER: z.string().min(3).max(63).default("portal-requests"),
  AZURE_STORAGE_TABLE_NAME: z.string().regex(/^[A-Za-z][A-Za-z0-9]{2,62}$/).default("RequestIndex"),
  FINANCE_TEAM_EMAIL: z.string().email().default("finance-team@example.edu"),
  PLATFORM_TEAM_EMAIL: z.string().email().default("cloud-platform@example.edu"),
  GRAPH_MAIL_ENDPOINT: z.string().url().default("https://graph.microsoft.com"),
  GRAPH_MAIL_TENANT_ID: optionalUuidEnv,
  GRAPH_MAIL_CLIENT_ID: optionalUuidEnv,
  GRAPH_MAIL_CLIENT_SECRET: optionalNonEmptyEnv,
  GRAPH_MAIL_SENDER_USER_ID: optionalNonEmptyEnv,
  FORMBRICKS_WEBHOOK_SECRET: z.string().optional(),
  REQUIRE_FORMBRICKS_SIGNATURE: booleanEnv(false),
  DEFAULT_AZURE_REGION: z.string().default("australiaeast"),
  AZURE_RETAIL_PRICES_ENDPOINT: z.string().url().default("https://prices.azure.com/api/retail/prices"),
  AUTH_ENABLED: booleanEnv(true),
  SESSION_SECRET: z.string().min(16).default("local-dev-session-secret-change-me"),
  ENTRA_TENANT_ID: z.string().uuid().default("00000000-0000-0000-0000-000000000000"),
  ENTRA_CLIENT_ID: z.string().uuid().default("00000000-0000-0000-0000-000000000000"),
  ENTRA_REDIRECT_URI: z.string().url().default("http://localhost:7071/auth/callback"),
  AAD_REQUESTER_GROUP_ID: optionalUuidEnv,
  AAD_PLATFORM_GROUP_ID: optionalUuidEnv,
  AAD_FINANCE_GROUP_ID: optionalUuidEnv
}).superRefine((value, context) => {
  if (value.REQUEST_STORAGE_BACKEND === "azure" && !value.AZURE_STORAGE_ACCOUNT_NAME) {
    context.addIssue({
      code: z.ZodIssueCode.custom,
      path: ["AZURE_STORAGE_ACCOUNT_NAME"],
      message: "AZURE_STORAGE_ACCOUNT_NAME is required when REQUEST_STORAGE_BACKEND=azure."
    });
  }
});

export const config = envSchema.parse(process.env);
