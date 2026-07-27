import crypto from "node:crypto";
import type { IncomingHttpHeaders } from "node:http";

const toleranceSeconds = 300;

function decodeSecret(secret: string): Buffer {
  const base64 = secret.startsWith("whsec_") ? secret.slice(6) : secret;
  return Buffer.from(base64, "base64");
}

function headerValue(headers: IncomingHttpHeaders, key: string): string | undefined {
  const value = headers[key];
  return Array.isArray(value) ? value[0] : value;
}

export function verifyFormbricksWebhook(rawBody: string, headers: IncomingHttpHeaders, secret: string): void {
  const webhookId = headerValue(headers, "webhook-id");
  const timestampHeader = headerValue(headers, "webhook-timestamp");
  const signatureHeader = headerValue(headers, "webhook-signature");

  if (!webhookId || !timestampHeader || !signatureHeader) {
    throw new Error("Missing Formbricks webhook signature headers");
  }

  const timestamp = Number.parseInt(timestampHeader, 10);
  const now = Math.floor(Date.now() / 1000);
  if (!Number.isFinite(timestamp) || Math.abs(now - timestamp) > toleranceSeconds) {
    throw new Error("Formbricks webhook timestamp is outside tolerance");
  }

  const signedContent = `${webhookId}.${timestamp}.${rawBody}`;
  const expected = crypto.createHmac("sha256", decodeSecret(secret)).update(signedContent).digest("base64");
  const received = signatureHeader.split(",")[1];
  if (!received) {
    throw new Error("Invalid Formbricks webhook signature format");
  }

  const expectedBuffer = Buffer.from(expected, "utf8");
  const receivedBuffer = Buffer.from(received, "utf8");
  if (expectedBuffer.length !== receivedBuffer.length || !crypto.timingSafeEqual(expectedBuffer, receivedBuffer)) {
    throw new Error("Invalid Formbricks webhook signature");
  }
}
