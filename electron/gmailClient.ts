import http from "node:http";
import { shell } from "electron";
import { convertFileToSource } from "./converter";
import { fetchCloudPublicConfig } from "./brokerCloudClient";
import {
  loadCloudUrl,
  loadStoredCloudSession,
  saveStoredCloudSession,
} from "./brokerCloudStore";
import {
  buildGoogleDesktopAuthorizeUrl,
  buildRawMimeDraft,
  dedupeGmailAttachments,
  formatGmailAuthError,
  generateGooglePkcePair,
  isUsefulGmailAttachment,
  sanitizeGmailSearchQuery,
} from "./gmailLogic";
import {
  clearGmailTokens,
  getGmailStatus,
  loadGmailAppConfig,
  loadGmailTokens,
  saveGmailAppConfig,
  saveGmailTokens,
  type StoredGmailTokens,
} from "./gmailStore";
import type {
  CloudDriveFileItem,
  GmailStatus,
  OutlookAttachmentItem,
  OutlookDraftPayload,
  OutlookDraftResult,
  PageSourceFileResult,
} from "./types";

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function listenWithFallbackPort(server: http.Server): Promise<number> {
  return new Promise((resolve, reject) => {
    const onErr = (err: NodeJS.ErrnoException) => {
      if (err.code === "EADDRINUSE") {
        server.removeListener("error", onErr);
        server.listen(0, "127.0.0.1", () => {
          const addr = server.address();
          if (addr && typeof addr !== "string") resolve(addr.port);
          else reject(new Error("Could not open Google callback port."));
        });
      } else {
        reject(err);
      }
    };
    server.once("error", onErr);
    server.listen(42815, "127.0.0.1", () => {
      server.removeListener("error", onErr);
      resolve(42815);
    });
  });
}

async function waitForGoogleLoopbackCallback(
  expectedState: string,
  onListening: (redirectUri: string) => Promise<void>
): Promise<string> {
  return new Promise((resolve, reject) => {
    let settled = false;
    let timer: NodeJS.Timeout | null = null;

    const cleanup = () => {
      if (timer) clearTimeout(timer);
      try {
        server.close();
      } catch {
        // Ignore close errors
      }
    };

    const fail = (err: Error) => {
      if (settled) return;
      settled = true;
      cleanup();
      reject(err);
    };

    const succeed = (code: string) => {
      if (settled) return;
      settled = true;
      cleanup();
      resolve(code);
    };

    const server = http.createServer((req, res) => {
      try {
        const reqUrl = new URL(req.url || "/", "http://127.0.0.1");
        if (reqUrl.pathname !== "/" && reqUrl.pathname !== "/callback") {
          res.writeHead(404);
          res.end("Not found");
          return;
        }
        const errParam = reqUrl.searchParams.get("error");
        const state = reqUrl.searchParams.get("state");
        const code = reqUrl.searchParams.get("code");

        if (errParam) {
          res.writeHead(400, { "Content-Type": "text/html; charset=utf-8" });
          res.end(
            `<html><body style="font-family:-apple-system,sans-serif;background:#0f172a;color:#f1f5f9;display:flex;align-items:center;justify-content:center;height:100vh;margin:0"><div style="max-width:440px;padding:24px;border:1px solid #334155;border-radius:12px;background:#1e293b"><h2>Google Sign-In Cancelled</h2><p>${escapeHtml(
              errParam
            )}</p><p style="color:#94a3b8;font-size:13px">Return to Broker PDF.</p></div></body></html>`
          );
          fail(new Error(errParam));
          return;
        }

        if (!code || state !== expectedState) {
          res.writeHead(400, { "Content-Type": "text/html; charset=utf-8" });
          res.end(
            `<html><body style="font-family:-apple-system,sans-serif;background:#0f172a;color:#f1f5f9;display:flex;align-items:center;justify-content:center;height:100vh;margin:0"><div style="max-width:440px;padding:24px;border:1px solid #334155;border-radius:12px;background:#1e293b"><h2>Verification Failed</h2><p>State mismatch. Try signing in again from Broker PDF.</p></div></body></html>`
          );
          fail(new Error("OAuth state mismatch."));
          return;
        }

        res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" });
        res.end(
          `<html><body style="font-family:-apple-system,sans-serif;background:#0f172a;color:#f1f5f9;display:flex;align-items:center;justify-content:center;height:100vh;margin:0"><div style="max-width:440px;padding:24px;border:1px solid #059669;border-radius:12px;background:#1e293b"><h2 style="margin-top:0;color:#34d399">Connected Gmail &amp; Google Drive</h2><p>Broker PDF is connected. You can close this browser tab.</p></div></body></html>`
        );
        succeed(code);
      } catch (err) {
        fail(err instanceof Error ? err : new Error(String(err)));
      }
    });

    listenWithFallbackPort(server)
      .then((port) => {
        const redirectUri = `http://127.0.0.1:${port}/callback`;
        timer = setTimeout(() => {
          fail(new Error("Google sign-in timed out after 3 minutes."));
        }, 180_000);
        return onListening(redirectUri);
      })
      .catch((err) => fail(err instanceof Error ? err : new Error(String(err))));
  });
}

export async function signInWithGoogle(overrides?: {
  clientId?: string;
  clientSecret?: string;
}): Promise<{ ok: boolean; status?: GmailStatus; error?: string; setupHint?: string }> {
  if (overrides) {
    saveGmailAppConfig(overrides);
  }
  const customCfg = loadGmailAppConfig();
  const cloudUrl = loadCloudUrl();
  let clientId = customCfg.clientId;
  let useServerProxy = false;

  if (!clientId) {
    const pub = await fetchCloudPublicConfig(cloudUrl);
    if (!pub.googleClientId) {
      return {
        ok: false,
        error: "Google OAuth Client ID was not found on Broker Cloud or in Advanced settings.",
      };
    }
    clientId = pub.googleClientId;
    useServerProxy = true;
  }

  const { state, codeVerifier, codeChallenge } = generateGooglePkcePair();

  try {
    let redirectUriUsed = "";
    const code = await waitForGoogleLoopbackCallback(state, async (redirectUri) => {
      redirectUriUsed = redirectUri;
      const authUrl = buildGoogleDesktopAuthorizeUrl({
        clientId,
        redirectUri,
        state,
        codeChallenge,
      });
      await shell.openExternal(authUrl);
    });

    let accessToken = "";
    let refreshToken = "";
    let expiresIn = 3600;
    let scope = "";
    let email = "";
    let displayName = "";

    if (useServerProxy) {
      const exRes = await fetch(`${cloudUrl}/api/google/exchange`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          code,
          codeVerifier,
          redirectUri: redirectUriUsed,
          createAppSession: true,
        }),
      });
      const exJson = (await exRes.json().catch(() => ({}))) as {
        ok?: boolean;
        accessToken?: string;
        refreshToken?: string;
        expiresIn?: number;
        scope?: string;
        email?: string;
        displayName?: string;
        sessionToken?: string;
        error?: string;
      };
      if (!exRes.ok || !exJson.ok || !exJson.accessToken) {
        return { ok: false, ...formatGmailAuthError(exJson.error || `HTTP ${exRes.status}`) };
      }
      accessToken = exJson.accessToken;
      refreshToken = exJson.refreshToken || "";
      expiresIn = Number(exJson.expiresIn || 3600);
      scope = exJson.scope || "";
      email = exJson.email || "Google User";
      displayName = exJson.displayName || email;

      if (exJson.sessionToken && !loadStoredCloudSession()) {
        saveStoredCloudSession({
          cloudUrl,
          sessionToken: exJson.sessionToken,
          email,
          name: displayName,
          brokerageName: "Broker PDF",
        });
      }
    } else {
      const form: Record<string, string> = {
        client_id: clientId,
        code,
        code_verifier: codeVerifier,
        redirect_uri: redirectUriUsed,
        grant_type: "authorization_code",
      };
      if (customCfg.clientSecret) form.client_secret = customCfg.clientSecret;

      const tokenRes = await fetch("https://oauth2.googleapis.com/token", {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: new URLSearchParams(form).toString(),
      });
      const tokenText = await tokenRes.text();
      if (!tokenRes.ok) {
        return { ok: false, ...formatGmailAuthError(tokenText) };
      }
      const tokenJson = JSON.parse(tokenText) as {
        access_token?: string;
        refresh_token?: string;
        expires_in?: number;
        scope?: string;
      };
      if (!tokenJson.access_token) {
        return { ok: false, error: "Google did not return an access token." };
      }
      accessToken = tokenJson.access_token;
      refreshToken = tokenJson.refresh_token || "";
      expiresIn = Number(tokenJson.expires_in || 3600);
      scope = tokenJson.scope || "";

      const meRes = await fetch("https://www.googleapis.com/oauth2/v3/userinfo", {
        headers: { Authorization: `Bearer ${accessToken}` },
      });
      const me = meRes.ok ? ((await meRes.json()) as { email?: string; name?: string }) : {};
      email = me.email || "Google User";
      displayName = me.name || email;
    }

    const saved = saveGmailTokens({
      accessToken,
      refreshToken,
      expiresAt: Date.now() + Math.max(60, expiresIn - 120) * 1000,
      email,
      displayName,
      scope,
    });
    if (!saved.ok) return { ok: false, error: saved.error };
    return { ok: true, status: getGmailStatus() };
  } catch (err) {
    return { ok: false, ...formatGmailAuthError(err instanceof Error ? err.message : String(err)) };
  }
}

export async function getValidGmailAccessToken(): Promise<
  { ok: true; token: string; tokens: StoredGmailTokens } | { ok: false; error: string }
> {
  const existing = loadGmailTokens();
  if (!existing) {
    return { ok: false, error: "Not signed into Gmail / Google Drive yet." };
  }
  if (existing.accessToken && existing.expiresAt > Date.now() + 30_000) {
    return { ok: true, token: existing.accessToken, tokens: existing };
  }
  if (!existing.refreshToken) {
    clearGmailTokens();
    return { ok: false, error: "Gmail session expired. Please reconnect Google." };
  }

  const customCfg = loadGmailAppConfig();
  if (customCfg.clientId) {
    const form: Record<string, string> = {
      client_id: customCfg.clientId,
      refresh_token: existing.refreshToken,
      grant_type: "refresh_token",
    };
    if (customCfg.clientSecret) form.client_secret = customCfg.clientSecret;
    const res = await fetch("https://oauth2.googleapis.com/token", {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams(form).toString(),
    });
    if (!res.ok) {
      clearGmailTokens();
      return { ok: false, error: "Gmail session expired. Reconnect Google." };
    }
    const json = (await res.json()) as { access_token?: string; expires_in?: number; scope?: string };
    if (!json.access_token) {
      return { ok: false, error: "Could not refresh Google access token." };
    }
    const next: StoredGmailTokens = {
      ...existing,
      accessToken: json.access_token,
      expiresAt: Date.now() + Math.max(60, Number(json.expires_in || 3600) - 120) * 1000,
      scope: json.scope || existing.scope,
    };
    saveGmailTokens(next);
    return { ok: true, token: next.accessToken, tokens: next };
  }

  const cloudSess = loadStoredCloudSession();
  if (!cloudSess?.sessionToken) {
    return {
      ok: false,
      error: "Reconnect Gmail (or sign into Broker Cloud Sync) to renew Google access.",
    };
  }
  const refRes = await fetch(`${cloudSess.cloudUrl}/api/google/refresh`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "x-broker-session": cloudSess.sessionToken,
    },
    body: JSON.stringify({ refreshToken: existing.refreshToken }),
  });
  const refJson = (await refRes.json().catch(() => ({}))) as {
    ok?: boolean;
    accessToken?: string;
    expiresIn?: number;
    scope?: string;
    error?: string;
  };
  if (!refRes.ok || !refJson.ok || !refJson.accessToken) {
    return { ok: false, error: refJson.error || "Gmail session expired. Reconnect Google." };
  }
  const next: StoredGmailTokens = {
    ...existing,
    accessToken: refJson.accessToken,
    expiresAt: Date.now() + Math.max(60, Number(refJson.expiresIn || 3600) - 120) * 1000,
    scope: refJson.scope || existing.scope,
  };
  saveGmailTokens(next);
  return { ok: true, token: next.accessToken, tokens: next };
}

interface GmailMessagePart {
  filename?: string;
  mimeType?: string;
  body?: { size?: number; attachmentId?: string };
  headers?: Array<{ name?: string; value?: string }>;
  parts?: GmailMessagePart[];
}

function flattenGmailParts(parts: GmailMessagePart[] | undefined, out: GmailMessagePart[] = []): GmailMessagePart[] {
  if (!parts) return out;
  for (const p of parts) {
    if (p.filename && p.body?.attachmentId) out.push(p);
    if (p.parts) flattenGmailParts(p.parts, out);
  }
  return out;
}

export async function searchGmailAttachments(query: string): Promise<{
  ok: boolean;
  items: OutlookAttachmentItem[];
  error?: string;
}> {
  const auth = await getValidGmailAccessToken();
  if (!auth.ok) return { ok: false, items: [], error: auth.error };

  try {
    const q = sanitizeGmailSearchQuery(query);
    const listQs = new URLSearchParams({ q, maxResults: "18" });
    const listRes = await fetch(
      `https://gmail.googleapis.com/gmail/v1/users/me/messages?${listQs.toString()}`,
      { headers: { Authorization: `Bearer ${auth.token}` } }
    );
    if (!listRes.ok) {
      if (listRes.status === 401) {
        clearGmailTokens();
        return { ok: false, items: [], error: "Gmail session expired. Reconnect Google." };
      }
      return { ok: false, items: [], error: `Gmail search failed (${listRes.status}).` };
    }
    const listJson = (await listRes.json()) as { messages?: Array<{ id: string }> };
    const msgs = (listJson.messages || []).slice(0, 18);
    const items: OutlookAttachmentItem[] = [];

    for (let i = 0; i < msgs.length; i += 5) {
      const batch = msgs.slice(i, i + 5);
      const batchResults = await Promise.all(
        batch.map(async (m) => {
          try {
            const msgRes = await fetch(
              `https://gmail.googleapis.com/gmail/v1/users/me/messages/${encodeURIComponent(
                m.id
              )}?format=full`,
              { headers: { Authorization: `Bearer ${auth.token}` } }
            );
            if (!msgRes.ok) return [];
            const msg = (await msgRes.json()) as {
              id: string;
              snippet?: string;
              internalDate?: string;
              payload?: GmailMessagePart;
            };
            const hdrs = msg.payload?.headers || [];
            const getHdr = (name: string) =>
              hdrs.find((h) => h.name?.toLowerCase() === name)?.value || "";
            const subject = getHdr("subject") || "(No Subject)";
            const fromRaw = getHdr("from") || "Unknown";
            const receivedIso = msg.internalDate
              ? new Date(Number(msg.internalDate)).toISOString()
              : "";
            const flatParts = flattenGmailParts(msg.payload?.parts).filter(isUsefulGmailAttachment);
            return flatParts.map<OutlookAttachmentItem>((p) => ({
              provider: "gmail",
              messageId: msg.id,
              attachmentId: p.body!.attachmentId!,
              name: p.filename || "attachment.pdf",
              contentType: p.mimeType || "application/octet-stream",
              sizeBytes: Number(p.body?.size || 0),
              subject,
              fromName: fromRaw.replace(/<[^>]+>/g, "").trim() || fromRaw,
              fromEmail: fromRaw,
              receivedDateTime: receivedIso,
              preview: (msg.snippet || "").slice(0, 140),
            }));
          } catch {
            return [];
          }
        })
      );
      for (const row of batchResults) items.push(...row);
    }

    items.sort((a, b) => (b.receivedDateTime || "").localeCompare(a.receivedDateTime || ""));
    return { ok: true, items: dedupeGmailAttachments(items) };
  } catch (err) {
    return { ok: false, items: [], error: err instanceof Error ? err.message : String(err) };
  }
}

export async function downloadGmailAttachment(
  messageId: string,
  attachmentId: string,
  filename: string
): Promise<{ ok: boolean; file?: PageSourceFileResult; error?: string }> {
  const auth = await getValidGmailAccessToken();
  if (!auth.ok) return { ok: false, error: auth.error };

  try {
    const res = await fetch(
      `https://gmail.googleapis.com/gmail/v1/users/me/messages/${encodeURIComponent(
        messageId
      )}/attachments/${encodeURIComponent(attachmentId)}`,
      { headers: { Authorization: `Bearer ${auth.token}` } }
    );
    if (!res.ok) {
      return { ok: false, error: `Could not download Gmail attachment (${res.status}).` };
    }
    const json = (await res.json()) as { data?: string };
    if (!json.data) {
      return { ok: false, error: "Gmail attachment contained no binary data." };
    }
    const stdB64 = json.data.replace(/-/g, "+").replace(/_/g, "/");
    const bytes = new Uint8Array(Buffer.from(stdB64, "base64"));
    const converted = await convertFileToSource({
      name: filename || "attachment.pdf",
      bytes,
    });
    return { ok: true, file: converted };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function searchGoogleDriveFiles(query: string): Promise<{
  ok: boolean;
  items: CloudDriveFileItem[];
  error?: string;
}> {
  const auth = await getValidGmailAccessToken();
  if (!auth.ok) return { ok: false, items: [], error: auth.error };

  try {
    const clean = query.replace(/['\\\r\n]+/g, " ").trim().slice(0, 100);
    const qParts = ["trashed = false"];
    if (clean) {
      qParts.push(`name contains '${clean}'`);
    } else {
      qParts.push(
        "(mimeType = 'application/pdf' or mimeType = 'application/vnd.google-apps.document' or mimeType contains 'image/')"
      );
    }
    const qs = new URLSearchParams({
      q: qParts.join(" and "),
      orderBy: "modifiedTime desc",
      pageSize: "24",
      fields: "files(id,name,mimeType,size,modifiedTime)",
    });
    const res = await fetch(`https://www.googleapis.com/drive/v3/files?${qs.toString()}`, {
      headers: { Authorization: `Bearer ${auth.token}` },
    });
    if (!res.ok) {
      return { ok: false, items: [], error: `Google Drive search failed (${res.status}).` };
    }
    const json = (await res.json()) as {
      files?: Array<{
        id: string;
        name: string;
        mimeType?: string;
        size?: string;
        modifiedTime?: string;
      }>;
    };
    const items: CloudDriveFileItem[] = (json.files || [])
      .filter((f) => f.mimeType !== "application/vnd.google-apps.folder")
      .map((f) => ({
        provider: "gdrive",
        fileId: f.id,
        name: f.name,
        mimeType: f.mimeType || "application/pdf",
        sizeBytes: Number(f.size || 0),
        modifiedTime: f.modifiedTime || "",
        isGoogleDoc: f.mimeType === "application/vnd.google-apps.document",
      }));
    return { ok: true, items };
  } catch (err) {
    return { ok: false, items: [], error: err instanceof Error ? err.message : String(err) };
  }
}

export async function downloadGoogleDriveFile(
  fileId: string,
  filename: string,
  isGoogleDoc = false
): Promise<{ ok: boolean; file?: PageSourceFileResult; error?: string }> {
  const auth = await getValidGmailAccessToken();
  if (!auth.ok) return { ok: false, error: auth.error };

  try {
    const endpoint = isGoogleDoc
      ? `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(
          fileId
        )}/export?mimeType=application%2Fpdf`
      : `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?alt=media`;
    const res = await fetch(endpoint, { headers: { Authorization: `Bearer ${auth.token}` } });
    if (!res.ok) {
      return { ok: false, error: `Could not download Google Drive file (${res.status}).` };
    }
    const bytes = new Uint8Array(await res.arrayBuffer());
    const outName = isGoogleDoc && !filename.toLowerCase().endsWith(".pdf") ? `${filename}.pdf` : filename;
    const converted = await convertFileToSource({ name: outName, bytes });
    return { ok: true, file: converted };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function createGmailDraft(payload: OutlookDraftPayload): Promise<OutlookDraftResult> {
  const auth = await getValidGmailAccessToken();
  if (!auth.ok) return { ok: false, error: auth.error };

  try {
    const raw = buildRawMimeDraft({
      to: payload.to || [],
      cc: payload.cc || [],
      subject: payload.subject || "Brokerage Documents",
      body: payload.body || "",
      filename: payload.filename,
      bytes: payload.bytes,
    });

    // Strict Draft-Only endpoint: NEVER calls /messages/send
    const res = await fetch("https://gmail.googleapis.com/gmail/v1/users/me/drafts", {
      method: "POST",
      headers: {
        Authorization: `Bearer ${auth.token}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify({ message: { raw } }),
    });
    if (!res.ok) {
      const txt = await res.text();
      return { ok: false, error: `Gmail draft failed (${res.status}): ${txt.slice(0, 220)}` };
    }
    await shell.openExternal("https://mail.google.com/mail/u/0/#drafts").catch(() => {});
    return {
      ok: true,
      mode: "gmail",
      message: "Saved Gmail Draft with attachment (review & hit Send inside Gmail).",
    };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}
