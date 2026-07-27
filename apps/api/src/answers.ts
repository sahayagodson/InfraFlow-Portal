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
