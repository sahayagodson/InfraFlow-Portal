export type NormalizedSubmission = {
  responseId?: string;
  surveyId?: string;
  event?: string;
  answers: Record<string, unknown>;
};

export function normalizeFormbricksPayload(payload: unknown): NormalizedSubmission {
  const root = asRecord(payload);
  const data = asRecord(root.data);
  const answers = asRecord(data.data ?? root.answers ?? root.data ?? payload);

  return {
    responseId: stringValue(data.id ?? root.responseId),
    surveyId: stringValue(data.surveyId ?? root.surveyId),
    event: stringValue(root.event),
    answers
  };
}

export function textAnswer(answers: Record<string, unknown>, key: string, fallback = ""): string {
  const value = answers[key];
  if (Array.isArray(value)) {
    return value.map((item) => String(item)).join(", ");
  }
  return value === undefined || value === null ? fallback : String(value).trim();
}

export function numberAnswer(answers: Record<string, unknown>, key: string, fallback: number): number {
  const raw = textAnswer(answers, key, String(fallback));
  const parsed = Number.parseFloat(raw.replace(/,/g, ""));
  return Number.isFinite(parsed) && parsed >= 0 ? parsed : fallback;
}

export function listAnswer(answers: Record<string, unknown>, key: string): string[] {
  const value = answers[key];
  if (Array.isArray(value)) {
    return value.map((item) => String(item).trim()).filter(Boolean);
  }
  return textAnswer(answers, key)
    .split(/[,;|]/)
    .map((item) => item.trim())
    .filter(Boolean);
}

export function environmentCount(environments: string): number {
  const normalized = environments.toLowerCase();
  if (normalized.includes("dev") && normalized.includes("test") && normalized.includes("stage") && normalized.includes("prod")) {
    return 4;
  }
  if (normalized.includes("test") && normalized.includes("stage") && normalized.includes("prod")) {
    return 3;
  }
  if (normalized.includes("stage") && normalized.includes("prod")) {
    return 2;
  }
  return Math.max(1, normalized.split(/[,/]/).filter(Boolean).length);
}

function asRecord(value: unknown): Record<string, unknown> {
  return value && typeof value === "object" && !Array.isArray(value) ? (value as Record<string, unknown>) : {};
}

function stringValue(value: unknown): string | undefined {
  return typeof value === "string" && value.length > 0 ? value : undefined;
}
