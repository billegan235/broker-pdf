export const GEMINI_DECISION_MODEL = "gemini-decision-2";
export const GEMINI_DECISION_FALLBACK_MODEL = "gemini-decision-1";
export const DEAL_FOLDER_AUTO_MATCH_THRESHOLD = 0.75;
export const NONE_OPTION_KEY = "__none__";
export const MAX_DECISION_OPTIONS = 80;

export interface DealFolderCandidate {
  id: string;
  propertyAddress: string;
  clientNames?: string;
  status?: string;
}

export interface DealFolderChoiceCriteriaResult {
  criteria: Record<string, string>;
  keyToFolder: Map<string, DealFolderCandidate>;
}

export interface DealFolderChoiceInterpretation {
  matched: boolean;
  folderId?: string;
  propertyAddress?: string;
  confidence: number;
}

/**
 * Builds ChoiceQuestion criteria from active brokerage Deal Folders,
 * prioritizing open/active deals first and reserving `__none__` as a
 * calibrated fallback when no folder clearly matches.
 */
export function buildDealFolderChoiceCriteria(
  folders: DealFolderCandidate[],
  maxOptions = MAX_DECISION_OPTIONS
): DealFolderChoiceCriteriaResult | null {
  if (!Array.isArray(folders) || folders.length === 0 || maxOptions <= 0) {
    return null;
  }

  const valid = folders.filter(
    (f) =>
      f &&
      typeof f.id === "string" &&
      f.id.trim() &&
      typeof f.propertyAddress === "string" &&
      f.propertyAddress.trim()
  );
  if (valid.length === 0) return null;

  const sorted = [...valid].sort((a, b) => {
    const aActive = a.status !== "closed" ? 0 : 1;
    const bActive = b.status !== "closed" ? 0 : 1;
    return aActive - bActive;
  });

  const criteria: Record<string, string> = {};
  const keyToFolder = new Map<string, DealFolderCandidate>();
  const cap = Math.min(maxOptions, 250);

  for (const folder of sorted.slice(0, cap)) {
    const key = `folder_${keyToFolder.size}`;
    const addr = folder.propertyAddress.replace(/\s+/g, " ").trim();
    const clients = (folder.clientNames || "").replace(/\s+/g, " ").trim();
    const meta = [clients ? `Clients: ${clients}` : "", folder.status || ""]
      .filter(Boolean)
      .join(" / ");
    criteria[key] = meta ? `${addr} (${meta})` : addr;
    keyToFolder.set(key, folder);
  }

  if (keyToFolder.size === 0) return null;

  criteria[NONE_OPTION_KEY] =
    "The PDF does not clearly match any listed property deal folder (no matching address or client name).";

  return { criteria, keyToFolder };
}

/**
 * Maps a Gemini Decisions ChoiceAnswer back to a concrete Deal Folder only
 * when confidence meets the calibrated threshold.
 */
export function interpretDealFolderChoiceAnswer(
  answer: unknown,
  keyToFolder: Map<string, DealFolderCandidate>,
  threshold = DEAL_FOLDER_AUTO_MATCH_THRESHOLD
): DealFolderChoiceInterpretation {
  if (!answer || typeof answer !== "object") {
    return { matched: false, confidence: 0 };
  }
  const candidate = answer as {
    type?: unknown;
    choice?: unknown;
    confidence?: unknown;
  };
  if (candidate.type !== "choice" || typeof candidate.choice !== "string") {
    return { matched: false, confidence: 0 };
  }
  const confidence =
    typeof candidate.confidence === "number" && Number.isFinite(candidate.confidence)
      ? Math.max(0, Math.min(1, candidate.confidence))
      : 0;

  if (candidate.choice === NONE_OPTION_KEY) {
    return { matched: false, confidence };
  }
  const folder = keyToFolder.get(candidate.choice);
  if (!folder) {
    return { matched: false, confidence };
  }

  return {
    matched: confidence >= threshold,
    folderId: folder.id,
    propertyAddress: folder.propertyAddress,
    confidence,
  };
}

/**
 * Detects 404 / NOT_FOUND model unavailability errors so callers only fall
 * back from gemini-decision-2 to gemini-decision-1 when the model name is missing.
 */
export function isDecisionModelNotFoundError(err: unknown): boolean {
  const status =
    (err as { status?: unknown; statusCode?: unknown })?.status ??
    (err as { statusCode?: unknown })?.statusCode;
  if (status === 404) return true;
  const msg =
    err instanceof Error
      ? err.message
      : typeof err === "string"
        ? err
        : JSON.stringify(err ?? "");
  return /\b404\b|NOT_FOUND|not found|is not supported|unknown model/i.test(msg);
}
