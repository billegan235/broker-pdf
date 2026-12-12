import fs from "node:fs";
import path from "node:path";
import { app, safeStorage } from "electron";
import type { BrokerCloudStatus } from "./types";

export const DEFAULT_BROKER_CLOUD_URL = "https://broker-pdf.netlify.app";

export interface StoredCloudSession {
  cloudUrl: string;
  sessionToken: string;
  email: string;
  name: string;
  brokerageName?: string;
}

function getCloudConfigPath(): string {
  return path.join(app.getPath("userData"), "broker-cloud-config.json");
}

function getCloudSessionPath(): string {
  return path.join(app.getPath("userData"), "broker-cloud-session.bin");
}

export function loadCloudUrl(): string {
  try {
    const fp = getCloudConfigPath();
    if (fs.existsSync(fp)) {
      const parsed = JSON.parse(fs.readFileSync(fp, "utf8")) as { cloudUrl?: string };
      const clean = (parsed.cloudUrl || "").trim().replace(/\/+$/, "");
      if (clean && /^https?:\/\//i.test(clean)) return clean;
    }
  } catch {
    // Fallback to default URL
  }
  return DEFAULT_BROKER_CLOUD_URL;
}

export function saveCloudUrl(url: string): string {
  const clean = (url || "").trim().replace(/\/+$/, "") || DEFAULT_BROKER_CLOUD_URL;
  try {
    const fp = getCloudConfigPath();
    fs.mkdirSync(path.dirname(fp), { recursive: true });
    fs.writeFileSync(fp, JSON.stringify({ cloudUrl: clean }, null, 2), "utf8");
  } catch {
    // Ignore write failure
  }
  return clean;
}

export function loadStoredCloudSession(): StoredCloudSession | null {
  try {
    const fp = getCloudSessionPath();
    if (!fs.existsSync(fp) || !safeStorage.isEncryptionAvailable()) return null;
    const parsed = JSON.parse(
      safeStorage.decryptString(fs.readFileSync(fp))
    ) as Partial<StoredCloudSession>;
    if (!parsed.sessionToken) return null;
    return {
      cloudUrl: (parsed.cloudUrl || loadCloudUrl()).replace(/\/+$/, ""),
      sessionToken: parsed.sessionToken,
      email: String(parsed.email || ""),
      name: String(parsed.name || ""),
      brokerageName: String(parsed.brokerageName || "Broker PDF"),
    };
  } catch {
    return null;
  }
}

export function saveStoredCloudSession(session: StoredCloudSession): { ok: boolean; error?: string } {
  try {
    if (!safeStorage.isEncryptionAvailable()) {
      return { ok: false, error: "OS secure credential storage is unavailable." };
    }
    const clean: StoredCloudSession = {
      ...session,
      cloudUrl: (session.cloudUrl || loadCloudUrl()).replace(/\/+$/, ""),
    };
    saveCloudUrl(clean.cloudUrl);
    const enc = safeStorage.encryptString(JSON.stringify(clean));
    const fp = getCloudSessionPath();
    fs.mkdirSync(path.dirname(fp), { recursive: true });
    fs.writeFileSync(fp, enc);
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export function clearStoredCloudSession(): boolean {
  try {
    const fp = getCloudSessionPath();
    if (fs.existsSync(fp)) fs.unlinkSync(fp);
    return true;
  } catch {
    return false;
  }
}

export function getStoredCloudStatus(): BrokerCloudStatus {
  const cloudUrl = loadCloudUrl();
  const sess = loadStoredCloudSession();
  return {
    connected: Boolean(sess?.sessionToken),
    cloudUrl: sess?.cloudUrl || cloudUrl,
    email: sess?.email || undefined,
    name: sess?.name || undefined,
    brokerageName: sess?.brokerageName || "Broker PDF",
  };
}
