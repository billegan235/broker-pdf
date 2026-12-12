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

function getTokensFilePath(): string {
  return path.join(app.getPath("userData"), "gmail-tokens.bin");
}

function getConfigFilePath(): string {
  return path.join(app.getPath("userData"), "gmail-config.bin");
}

export function loadGmailAppConfig(): {
  clientId: string;
  clientSecret: string;
  usingCustomApp: boolean;
} {
  try {
    const fp = getConfigFilePath();
    if (fs.existsSync(fp) && safeStorage.isEncryptionAvailable()) {
      const parsed = JSON.parse(
        safeStorage.decryptString(fs.readFileSync(fp))
      ) as StoredGmailAppConfig;
      const clientId = (parsed.clientId || "").trim();
      const clientSecret = (parsed.clientSecret || "").trim();
      if (clientId) {
        return { clientId, clientSecret, usingCustomApp: true };
      }
    }
  } catch {
    // Ignore read/decrypt errors
  }
  return { clientId: "", clientSecret: "", usingCustomApp: false };
}

export function saveGmailAppConfig(config: StoredGmailAppConfig): void {
  const clientId = (config.clientId || "").trim();
  const clientSecret = (config.clientSecret || "").trim();
  try {
    const fp = getConfigFilePath();
    fs.mkdirSync(path.dirname(fp), { recursive: true });
    if (!clientId) {
      if (fs.existsSync(fp)) fs.unlinkSync(fp);
      return;
    }
    if (!safeStorage.isEncryptionAvailable()) return;
    const enc = safeStorage.encryptString(JSON.stringify({ clientId, clientSecret }));
    fs.writeFileSync(fp, enc);
  } catch {
    // Ignore save error
  }
}

export function loadGmailTokens(): StoredGmailTokens | null {
  try {
    const fp = getTokensFilePath();
    if (!fs.existsSync(fp) || !safeStorage.isEncryptionAvailable()) return null;
    const parsed = JSON.parse(
      safeStorage.decryptString(fs.readFileSync(fp))
    ) as Partial<StoredGmailTokens>;
    if (!parsed.accessToken) return null;
    return {
      accessToken: parsed.accessToken,
      refreshToken: String(parsed.refreshToken || ""),
      expiresAt: Number(parsed.expiresAt || 0),
      email: String(parsed.email || ""),
      displayName: String(parsed.displayName || ""),
      scope: String(parsed.scope || ""),
    };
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
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export function clearGmailTokens(): boolean {
  try {
    const fp = getTokensFilePath();
    if (fs.existsSync(fp)) fs.unlinkSync(fp);
    return true;
  } catch {
    return false;
  }
}

export function getGmailStatus(): GmailStatus {
  const cfg = loadGmailAppConfig();
  const tokens = loadGmailTokens();
  return {
    connected: Boolean(tokens?.accessToken && (tokens?.refreshToken || tokens.expiresAt > Date.now())),
    email: tokens?.email || undefined,
    displayName: tokens?.displayName || undefined,
    clientId: cfg.clientId || undefined,
    usingCustomApp: cfg.usingCustomApp,
  };
}
