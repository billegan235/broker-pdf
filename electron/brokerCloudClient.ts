import path from "node:path";
import { shell } from "electron";
import { convertFileToSource } from "./converter";
import {
  clearStoredCloudSession,
  DEFAULT_BROKER_CLOUD_URL,
  getStoredCloudStatus,
  loadCloudUrl,
  loadStoredCloudSession,
  saveCloudUrl,
  saveStoredCloudSession,
} from "./brokerCloudStore";
import type {
  BrokerCloudStatus,
  BrokerDealFolder,
  BrokerDisclosureTemplate,
  BrokerESignEnvelopeSummary,
  BrokerSyncedDoc,
  PageSourceFileResult,
} from "./types";

function getAuthHeaders(): { url: string; token: string } | null {
  const sess = loadStoredCloudSession();
  if (!sess?.sessionToken) return null;
  return {
    url: (sess.cloudUrl || DEFAULT_BROKER_CLOUD_URL).replace(/\/+$/, ""),
    token: sess.sessionToken,
  };
}

export async function fetchCloudPublicConfig(customUrl?: string): Promise<{
  googleClientId?: string;
  brokerageName?: string;
  authenticated?: boolean;
}> {
  const baseUrl = (customUrl || loadCloudUrl()).replace(/\/+$/, "");
  const sess = loadStoredCloudSession();
  try {
    const res = await fetch(`${baseUrl}/api/auth/session`, {
      headers: sess?.sessionToken ? { "x-broker-session": sess.sessionToken } : undefined,
    });
    if (!res.ok) return {};
    const json = (await res.json()) as {
      authenticated?: boolean;
      config?: { googleClientId?: string; brokerageName?: string };
    };
    return {
      authenticated: json.authenticated,
      googleClientId: json.config?.googleClientId || "",
      brokerageName: json.config?.brokerageName || "Broker PDF",
    };
  } catch {
    return {};
  }
}

export async function signInCloudWithPasscode(payload: {
  email: string;
  passcode: string;
  cloudUrl?: string;
}): Promise<{ ok: boolean; status?: BrokerCloudStatus; error?: string }> {
  const cleanUrl = saveCloudUrl(payload.cloudUrl || loadCloudUrl());
  try {
    const res = await fetch(`${cleanUrl}/api/auth/passcode`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        email: payload.email.trim(),
        passcode: payload.passcode.trim(),
      }),
    });
    const json = (await res.json().catch(() => ({}))) as {
      ok?: boolean;
      error?: string;
      sessionToken?: string;
      user?: { email?: string; name?: string };
      config?: { brokerageName?: string };
    };
    if (!res.ok || !json.ok || !json.sessionToken) {
      return { ok: false, error: json.error || `Sign-in failed (${res.status}).` };
    }
    const saved = saveStoredCloudSession({
      cloudUrl: cleanUrl,
      sessionToken: json.sessionToken,
      email: json.user?.email || payload.email.trim(),
      name: json.user?.name || payload.email.split("@")[0] || "Broker",
      brokerageName: json.config?.brokerageName || "Broker PDF",
    });
    if (!saved.ok) return { ok: false, error: saved.error };
    return { ok: true, status: getStoredCloudStatus() };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

async function authedJson<T>(
  apiPath: string,
  init: RequestInit = {}
): Promise<{ ok: true; data: T } | { ok: false; error: string; status?: number; conflict?: boolean }> {
  const auth = getAuthHeaders();
  if (!auth) {
    return { ok: false, error: "Sign in to Broker Cloud first (Deal Folders → Sign In)." };
  }
  try {
    const res = await fetch(`${auth.url}${apiPath}`, {
      ...init,
      headers: {
        "Content-Type": "application/json",
        ...(init.headers as Record<string, string> | undefined),
        "x-broker-session": auth.token,
      },
    });
    if (res.status === 401) {
      clearStoredCloudSession();
      return { ok: false, status: 401, error: "Cloud session expired. Sign in again." };
    }
    const json = (await res.json().catch(() => ({}))) as T & {
      ok?: boolean;
      conflict?: boolean;
      error?: string;
    };
    if (!res.ok) {
      return {
        ok: false,
        status: res.status,
        conflict: Boolean(json.conflict),
        error: json.error || `Request failed (${res.status}).`,
      };
    }
    return { ok: true, data: json };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function listDealFolders(): Promise<{
  ok: boolean;
  folders: BrokerDealFolder[];
  error?: string;
}> {
  const res = await authedJson<{ folders?: BrokerDealFolder[] }>("/api/sync/folders");
  if (!res.ok) return { ok: false, folders: [], error: res.error };
  return { ok: true, folders: res.data.folders || [] };
}

export async function saveDealFolder(folder: Partial<BrokerDealFolder>): Promise<{
  ok: boolean;
  folder?: BrokerDealFolder;
  error?: string;
}> {
  const res = await authedJson<{ folder?: BrokerDealFolder }>("/api/sync/folders", {
    method: "POST",
    body: JSON.stringify(folder),
  });
  if (!res.ok) return { ok: false, error: res.error };
  return { ok: true, folder: res.data.folder };
}

export async function deleteDealFolder(id: string): Promise<{ ok: boolean; error?: string }> {
  const res = await authedJson<{ ok?: boolean }>(`/api/sync/folders/${encodeURIComponent(id)}`, {
    method: "DELETE",
  });
  return res.ok ? { ok: true } : { ok: false, error: res.error };
}

export async function listDisclosureTemplates(): Promise<{
  ok: boolean;
  templates: BrokerDisclosureTemplate[];
  error?: string;
}> {
  const res = await authedJson<{ templates?: BrokerDisclosureTemplate[] }>("/api/sync/templates");
  if (!res.ok) return { ok: false, templates: [], error: res.error };
  return { ok: true, templates: res.data.templates || [] };
}

export async function uploadDisclosureTemplate(payload: {
  name: string;
  category: string;
  filename: string;
  bytes: Uint8Array;
}): Promise<{ ok: boolean; template?: BrokerDisclosureTemplate; error?: string }> {
  const auth = getAuthHeaders();
  if (!auth) return { ok: false, error: "Sign in to Broker Cloud first." };
  const metaHeader = Buffer.from(
    JSON.stringify({
      name: payload.name,
      category: payload.category,
      filename: payload.filename || "Disclosure.pdf",
    }),
    "utf8"
  ).toString("base64");
  try {
    const res = await fetch(`${auth.url}/api/sync/templates`, {
      method: "POST",
      headers: {
        "x-broker-session": auth.token,
        "x-template-meta": metaHeader,
        "Content-Type": "application/pdf",
      },
      body: Buffer.from(payload.bytes),
    });
    const json = (await res.json().catch(() => ({}))) as {
      ok?: boolean;
      template?: BrokerDisclosureTemplate;
      error?: string;
    };
    if (!res.ok || !json.ok) {
      return { ok: false, error: json.error || `Upload failed (${res.status}).` };
    }
    return { ok: true, template: json.template };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function downloadDisclosureTemplate(
  id: string,
  filename: string
): Promise<{ ok: boolean; file?: PageSourceFileResult; error?: string }> {
  const auth = getAuthHeaders();
  if (!auth) return { ok: false, error: "Sign in to Broker Cloud first." };
  try {
    const res = await fetch(`${auth.url}/api/sync/templates/${encodeURIComponent(id)}`, {
      headers: { "x-broker-session": auth.token },
    });
    if (!res.ok) return { ok: false, error: `Could not download template (${res.status}).` };
    const hdrName = res.headers.get("x-template-filename");
    const resolvedName = hdrName ? decodeURIComponent(hdrName) : filename || "Disclosure.pdf";
    const bytes = new Uint8Array(await res.arrayBuffer());
    const file = await convertFileToSource({ name: resolvedName, bytes });
    return { ok: true, file };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function deleteDisclosureTemplate(id: string): Promise<{ ok: boolean; error?: string }> {
  const res = await authedJson<{ ok?: boolean }>(`/api/sync/templates/${encodeURIComponent(id)}`, {
    method: "DELETE",
  });
  return res.ok ? { ok: true } : { ok: false, error: res.error };
}

export async function listSyncedDocs(): Promise<{
  ok: boolean;
  docs: BrokerSyncedDoc[];
  error?: string;
}> {
  const res = await authedJson<{ docs?: BrokerSyncedDoc[] }>("/api/sync/docs");
  if (!res.ok) return { ok: false, docs: [], error: res.error };
  return { ok: true, docs: res.data.docs || [] };
}

export async function pushSyncedDoc(payload: {
  id?: string | null;
  name: string;
  folderName?: string | null;
  expectedRevision?: number | null;
  bytes: Uint8Array;
  forESign?: boolean;
}): Promise<{ ok: boolean; conflict?: boolean; doc?: BrokerSyncedDoc; error?: string }> {
  const auth = getAuthHeaders();
  if (!auth) return { ok: false, error: "Sign in to Broker Cloud first." };
  const metaHeader = Buffer.from(
    JSON.stringify({
      ...(payload.id ? { id: payload.id } : {}),
      name: path.basename(payload.name || "Document.pdf"),
      folderName: payload.folderName || "",
      ...(typeof payload.expectedRevision === "number"
        ? { expectedRevision: payload.expectedRevision }
        : {}),
      sourceDevice: process.platform === "darwin" ? "Mac Desktop" : "Windows Desktop",
      forESign: Boolean(payload.forESign),
    }),
    "utf8"
  ).toString("base64");
  try {
    const res = await fetch(`${auth.url}/api/sync/docs`, {
      method: "POST",
      headers: {
        "x-broker-session": auth.token,
        "x-sync-meta": metaHeader,
        "Content-Type": "application/pdf",
      },
      body: Buffer.from(payload.bytes),
    });
    const json = (await res.json().catch(() => ({}))) as {
      ok?: boolean;
      conflict?: boolean;
      doc?: BrokerSyncedDoc;
      error?: string;
    };
    if (!res.ok || !json.ok) {
      return {
        ok: false,
        conflict: Boolean(json.conflict),
        error: json.error || `Sync push failed (${res.status}).`,
      };
    }
    return { ok: true, doc: json.doc };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function pullSyncedDoc(
  id: string,
  filename: string
): Promise<{
  ok: boolean;
  file?: PageSourceFileResult;
  revision?: number;
  folderName?: string;
  error?: string;
}> {
  const auth = getAuthHeaders();
  if (!auth) return { ok: false, error: "Sign in to Broker Cloud first." };
  try {
    const res = await fetch(`${auth.url}/api/sync/docs/${encodeURIComponent(id)}`, {
      headers: { "x-broker-session": auth.token },
    });
    if (!res.ok) return { ok: false, error: `Pull failed (${res.status}).` };
    let meta: { name?: string; revision?: number; folderName?: string } = {};
    const hdr = res.headers.get("x-sync-meta");
    if (hdr) {
      try {
        meta = JSON.parse(Buffer.from(hdr, "base64").toString("utf8")) as typeof meta;
      } catch {
        meta = {};
      }
    }
    const bytes = new Uint8Array(await res.arrayBuffer());
    const file = await convertFileToSource({
      name: meta.name || filename || "Synced-Document.pdf",
      bytes,
    });
    return {
      ok: true,
      file,
      revision: meta.revision,
      folderName: meta.folderName,
    };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function deleteSyncedDoc(id: string): Promise<{ ok: boolean; error?: string }> {
  const res = await authedJson<{ ok?: boolean }>(`/api/sync/docs/${encodeURIComponent(id)}`, {
    method: "DELETE",
  });
  return res.ok ? { ok: true } : { ok: false, error: res.error };
}

export async function createCollabLink(payload: {
  name: string;
  folderName?: string | null;
  note?: string;
  bytes: Uint8Array;
}): Promise<{ ok: boolean; url?: string; error?: string }> {
  const auth = getAuthHeaders();
  if (!auth) return { ok: false, error: "Sign in to Broker Cloud first." };
  const metaHeader = Buffer.from(
    JSON.stringify({
      name: path.basename(payload.name || "Counter-Offer.pdf"),
      folderName: payload.folderName || "",
      note: payload.note || "",
    }),
    "utf8"
  ).toString("base64");
  try {
    const res = await fetch(`${auth.url}/api/sync/collab`, {
      method: "POST",
      headers: {
        "x-broker-session": auth.token,
        "x-sync-meta": metaHeader,
        "Content-Type": "application/pdf",
      },
      body: Buffer.from(payload.bytes),
    });
    const json = (await res.json().catch(() => ({}))) as {
      ok?: boolean;
      url?: string;
      error?: string;
    };
    if (!res.ok || !json.ok || !json.url) {
      return { ok: false, error: json.error || `Could not create co-op counter link (${res.status}).` };
    }
    return { ok: true, url: json.url };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function openInESignStudio(payload: {
  name: string;
  folderName?: string | null;
  bytes: Uint8Array;
}): Promise<{ ok: boolean; url?: string; error?: string }> {
  const pushed = await pushSyncedDoc({
    name: payload.name,
    folderName: payload.folderName,
    bytes: payload.bytes,
    forESign: true,
  });
  if (!pushed.ok || !pushed.doc?.id) {
    return { ok: false, error: pushed.error || "Could not stage PDF for E-Sign Studio." };
  }
  const baseUrl = (getAuthHeaders()?.url || loadCloudUrl()).replace(/\/+$/, "");
  const studioUrl = `${baseUrl}/?syncDoc=${encodeURIComponent(pushed.doc.id)}&esign=1`;
  await shell.openExternal(studioUrl);
  return { ok: true, url: studioUrl };
}

export async function listESignEnvelopes(): Promise<{
  ok: boolean;
  envelopes: BrokerESignEnvelopeSummary[];
  error?: string;
}> {
  const res = await authedJson<{ envelopes?: BrokerESignEnvelopeSummary[] }>("/api/esign/envelopes");
  if (!res.ok) return { ok: false, envelopes: [], error: res.error };
  return { ok: true, envelopes: res.data.envelopes || [] };
}

export async function downloadESignPdf(
  id: string,
  filename: string
): Promise<{ ok: boolean; file?: PageSourceFileResult; error?: string }> {
  const auth = getAuthHeaders();
  if (!auth) return { ok: false, error: "Sign in to Broker Cloud first." };
  try {
    const res = await fetch(`${auth.url}/api/esign/envelopes/${encodeURIComponent(id)}/pdf`, {
      headers: { "x-broker-session": auth.token },
    });
    if (!res.ok) return { ok: false, error: `Could not download E-Sign PDF (${res.status}).` };
    const bytes = new Uint8Array(await res.arrayBuffer());
    const safeName = (filename || "Executed.pdf").toLowerCase().endsWith(".pdf")
      ? filename
      : `${filename}.pdf`;
    const file = await convertFileToSource({ name: safeName, bytes });
    return { ok: true, file };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function voidESignEnvelope(id: string): Promise<{ ok: boolean; error?: string }> {
  const res = await authedJson<{ ok?: boolean }>(
    `/api/esign/envelopes/${encodeURIComponent(id)}/void`,
    { method: "POST" }
  );
  return res.ok ? { ok: true } : { ok: false, error: res.error };
}

export async function getCloudProfile(): Promise<{
  ok: boolean;
  snippets?: Array<{ id: string; label: string; text: string; category?: string }>;
  brokerageName?: string;
  error?: string;
}> {
  const res = await authedJson<{
    profile?: {
      snippets?: Array<{ id: string; label: string; text: string; category?: string }> | null;
      brokerageName?: string;
    };
  }>("/api/sync/profile");
  if (!res.ok) return { ok: false, error: res.error };
  return {
    ok: true,
    snippets: res.data.profile?.snippets || undefined,
    brokerageName: res.data.profile?.brokerageName || undefined,
  };
}

export async function saveCloudProfile(payload: {
  snippets?: Array<{ id: string; label: string; text: string; category?: string }>;
  brokerageName?: string;
}): Promise<{ ok: boolean; error?: string }> {
  const res = await authedJson<{ ok?: boolean }>("/api/sync/profile", {
    method: "PUT",
    body: JSON.stringify(payload),
  });
  return res.ok ? { ok: true } : { ok: false, error: res.error };
}
