import fs from "node:fs";
import path from "node:path";
import { app, safeStorage } from "electron";
import type { GmailStatus } from "./types";

export interface StoredGmailTokens {
  accessToken: string;
  refreshToken: string;
  expiresAt: number;
  email: string;
  displayName: string;
  scope: string;
}

export interface StoredGmailAppConfig {
  clientId?: string;
  clientSecret?: string;
}

interface GmailPublicMeta {
  email?: string;
  displayName?: string;
  clientId?: string;
  usingCustomApp?: boolean;
}

let cachedGmailTokens: StoredGmailTokens | null = null;
let cachedGmailAppConfig: {
  clientId: string;
  clientSecret: string;
  usingCustomApp: boolean;
} | null = null;

function getTokensFilePath(): string {
  return path.join(app.getPath("userData"), "gmail-tokens.bin");
}

function getConfigFilePath(): string {
  return path.join(app.getPath("userData"), "gmail-config.bin");
}

function getMetaFilePath(): string {
  return path.join(app.getPath("userData"), "gmail-meta.json");
}

function hasStoredGmailTokens(): boolean {
  try {
    const fp = getTokensFilePath();
    return fs.existsSync(fp) && fs.statSync(fp).size > 0;
  } catch {
    return false;
  }
}

function readGmailMeta(): GmailPublicMeta | null {
  try {
    const fp = getMetaFilePath();
    if (!fs.existsSync(fp)) return null;
    const parsed = JSON.parse(fs.readFileSync(fp, "utf8")) as Partial<GmailPublicMeta>;
    return {
      email: typeof parsed.email === "string" ? parsed.email : undefined,
      displayName: typeof parsed.displayName === "string" ? parsed.displayName : undefined,
      clientId: typeof parsed.clientId === "string" ? parsed.clientId : undefined,
      usingCustomApp: Boolean(parsed.usingCustomApp),
    };
  } catch {
    return null;
  }
}

function writeGmailMeta(patch: GmailPublicMeta): void {
  try {
    const prev = readGmailMeta() || {};
    const merged: GmailPublicMeta = { ...prev, ...patch };
    const fp = getMetaFilePath();
    fs.mkdirSync(path.dirname(fp), { recursive: true });
    fs.writeFileSync(fp, JSON.stringify(merged, null, 2), "utf8");
  } catch {
    // Ignore metadata write failure
  }
}

export function loadGmailAppConfig(): {
  clientId: string;
  clientSecret: string;
  usingCustomApp: boolean;
} {
  if (cachedGmailAppConfig) return cachedGmailAppConfig;
  try {
    const fp = getConfigFilePath();
    if (fs.existsSync(fp) && safeStorage.isEncryptionAvailable()) {
      const parsed = JSON.parse(
        safeStorage.decryptString(fs.readFileSync(fp))
      ) as StoredGmailAppConfig;
      const clientId = (parsed.clientId || "").trim();
      const clientSecret = (parsed.clientSecret || "").trim();
      if (clientId) {
        const cfg = { clientId, clientSecret, usingCustomApp: true };
        cachedGmailAppConfig = cfg;
        writeGmailMeta({ clientId, usingCustomApp: true });
        return cfg;
      }
    }
  } catch {
    // Ignore read/decrypt errors
  }
  const empty = { clientId: "", clientSecret: "", usingCustomApp: false };
  cachedGmailAppConfig = empty;
  return empty;
}

export function saveGmailAppConfig(config: StoredGmailAppConfig): void {
  const clientId = (config.clientId || "").trim();
  const clientSecret = (config.clientSecret || "").trim();
  try {
    const fp = getConfigFilePath();
    fs.mkdirSync(path.dirname(fp), { recursive: true });
    if (!clientId) {
      if (fs.existsSync(fp)) fs.unlinkSync(fp);
      cachedGmailAppConfig = { clientId: "", clientSecret: "", usingCustomApp: false };
      writeGmailMeta({ clientId: undefined, usingCustomApp: false });
      return;
    }
    if (!safeStorage.isEncryptionAvailable()) return;
    const enc = safeStorage.encryptString(JSON.stringify({ clientId, clientSecret }));
    fs.writeFileSync(fp, enc);
    cachedGmailAppConfig = { clientId, clientSecret, usingCustomApp: true };
    writeGmailMeta({ clientId, usingCustomApp: true });
  } catch {
    // Ignore save error
  }
}

export function loadGmailTokens(): StoredGmailTokens | null {
  if (cachedGmailTokens) return cachedGmailTokens;
  try {
    const fp = getTokensFilePath();
    if (!fs.existsSync(fp) || !safeStorage.isEncryptionAvailable()) return null;
    const parsed = JSON.parse(
      safeStorage.decryptString(fs.readFileSync(fp))
    ) as Partial<StoredGmailTokens>;
    if (!parsed.accessToken) return null;
    const result: StoredGmailTokens = {
      accessToken: parsed.accessToken,
      refreshToken: String(parsed.refreshToken || ""),
      expiresAt: Number(parsed.expiresAt || 0),
      email: String(parsed.email || ""),
      displayName: String(parsed.displayName || ""),
      scope: String(parsed.scope || ""),
    };
    writeGmailMeta({ email: result.email, displayName: result.displayName });
    cachedGmailTokens = result;
    return result;
  } catch {
    return null;
  }
}

export function saveGmailTokens(tokens: StoredGmailTokens): { ok: boolean; error?: string } {
  try {
    if (!safeStorage.isEncryptionAvailable()) {
      return { ok: false, error: "OS secure credential storage is unavailable on this machine." };
    }
    const enc = safeStorage.encryptString(JSON.stringify(tokens));
    const fp = getTokensFilePath();
    fs.mkdirSync(path.dirname(fp), { recursive: true });
    fs.writeFileSync(fp, enc);
    cachedGmailTokens = tokens;
    writeGmailMeta({ email: tokens.email, displayName: tokens.displayName });
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export function clearGmailTokens(): boolean {
  cachedGmailTokens = null;
  try {
    const fp = getTokensFilePath();
    if (fs.existsSync(fp)) fs.unlinkSync(fp);
    writeGmailMeta({ email: undefined, displayName: undefined });
    return true;
  } catch {
    return false;
  }
}

export function getGmailStatus(): GmailStatus {
  const connected = hasStoredGmailTokens();
  const meta = readGmailMeta();
  const cfg = cachedGmailAppConfig || {
    clientId: meta?.clientId || "",
    usingCustomApp: Boolean(meta?.usingCustomApp),
  };
  return {
    connected,
    email: connected ? cachedGmailTokens?.email || meta?.email || undefined : undefined,
    displayName: connected
      ? cachedGmailTokens?.displayName || meta?.displayName || undefined
      : undefined,
    clientId: cfg.clientId || undefined,
    usingCustomApp: cfg.usingCustomApp,
  };
}
