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

interface CloudPublicMeta {
  cloudUrl?: string;
  email?: string;
  name?: string;
  brokerageName?: string;
}

let cachedCloudSession: StoredCloudSession | null = null;

function getCloudConfigPath(): string {
  return path.join(app.getPath("userData"), "broker-cloud-config.json");
}

function getCloudSessionPath(): string {
  return path.join(app.getPath("userData"), "broker-cloud-session.bin");
}

function getCloudMetaPath(): string {
  return path.join(app.getPath("userData"), "broker-cloud-meta.json");
}

export function hasStoredCloudSession(): boolean {
  try {
    const fp = getCloudSessionPath();
    return fs.existsSync(fp) && fs.statSync(fp).size > 0;
  } catch {
    return false;
  }
}

function writeCloudMeta(meta: CloudPublicMeta): void {
  try {
    const clean: CloudPublicMeta = {
      ...(meta.cloudUrl ? { cloudUrl: meta.cloudUrl } : {}),
      ...(meta.email ? { email: meta.email } : {}),
      ...(meta.name ? { name: meta.name } : {}),
      ...(meta.brokerageName ? { brokerageName: meta.brokerageName } : {}),
    };
    const fp = getCloudMetaPath();
    fs.mkdirSync(path.dirname(fp), { recursive: true });
    fs.writeFileSync(fp, JSON.stringify(clean, null, 2), "utf8");
  } catch {
    // Ignore metadata write failure
  }
}

function readCloudMeta(): CloudPublicMeta | null {
  try {
    const fp = getCloudMetaPath();
    if (!fs.existsSync(fp)) return null;
    const parsed = JSON.parse(fs.readFileSync(fp, "utf8")) as Partial<CloudPublicMeta>;
    return {
      cloudUrl: typeof parsed.cloudUrl === "string" ? parsed.cloudUrl : undefined,
      email: typeof parsed.email === "string" ? parsed.email : undefined,
      name: typeof parsed.name === "string" ? parsed.name : undefined,
      brokerageName: typeof parsed.brokerageName === "string" ? parsed.brokerageName : undefined,
    };
  } catch {
    return null;
  }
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
  if (cachedCloudSession) return cachedCloudSession;
  try {
    const fp = getCloudSessionPath();
    if (!fs.existsSync(fp) || !safeStorage.isEncryptionAvailable()) return null;
    const parsed = JSON.parse(
      safeStorage.decryptString(fs.readFileSync(fp))
    ) as Partial<StoredCloudSession>;
    if (!parsed.sessionToken) return null;
    const result: StoredCloudSession = {
      cloudUrl: (parsed.cloudUrl || loadCloudUrl()).replace(/\/+$/, ""),
      sessionToken: parsed.sessionToken,
      email: String(parsed.email || ""),
      name: String(parsed.name || ""),
      brokerageName: String(parsed.brokerageName || "Broker PDF"),
    };
    if (!fs.existsSync(getCloudMetaPath())) {
      writeCloudMeta(result);
    }
    cachedCloudSession = result;
    return result;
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
    writeCloudMeta(clean);
    cachedCloudSession = clean;
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export function clearStoredCloudSession(): boolean {
  cachedCloudSession = null;
  try {
    const fp = getCloudSessionPath();
    if (fs.existsSync(fp)) fs.unlinkSync(fp);
    const mp = getCloudMetaPath();
    if (fs.existsSync(mp)) fs.unlinkSync(mp);
    return true;
  } catch {
    return false;
  }
}

export function getStoredCloudStatus(): BrokerCloudStatus {
  const cloudUrl = loadCloudUrl();
  if (cachedCloudSession) {
    return {
      connected: Boolean(cachedCloudSession.sessionToken),
      cloudUrl: cachedCloudSession.cloudUrl || cloudUrl,
      email: cachedCloudSession.email || undefined,
      name: cachedCloudSession.name || undefined,
      brokerageName: cachedCloudSession.brokerageName || "Broker PDF",
    };
  }
  const connected = hasStoredCloudSession();
  const meta = connected ? readCloudMeta() : null;
  return {
    connected,
    cloudUrl: meta?.cloudUrl || cloudUrl,
    email: meta?.email || undefined,
    name: meta?.name || undefined,
    brokerageName: meta?.brokerageName || "Broker PDF",
  };
}
