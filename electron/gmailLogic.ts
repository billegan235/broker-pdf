import crypto from "node:crypto";
import path from "node:path";
import type { OutlookAttachmentItem } from "./types";

export const GOOGLE_DESKTOP_SCOPES = [
  "openid",
  "email",
  "profile",
  "https://www.googleapis.com/auth/gmail.readonly",
  "https://www.googleapis.com/auth/gmail.compose",
  "https://www.googleapis.com/auth/drive.readonly",
].join(" ");

const SUPPORTED_DOC_EXTENSIONS = new Set([
  ".pdf",
  ".docx",
  ".doc",
  ".rtf",
  ".txt",
  ".jpg",
  ".jpeg",
  ".png",
  ".heic",
  ".heif",
  ".webp",
  ".tif",
  ".tiff",
  ".bmp",
]);

const SMALL_IMAGE_EXTENSIONS = new Set([".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"]);
const IGNORED_EXTENSIONS = new Set([".ics", ".p7s", ".vcf", ".asc", ".sig"]);

export function generateGooglePkcePair(): {
  state: string;
  codeVerifier: string;
  codeChallenge: string;
} {
  const b64u = (b: Buffer) => b.toString("base64").replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  const state = b64u(crypto.randomBytes(24));
  const codeVerifier = b64u(crypto.randomBytes(32));
  const codeChallenge = b64u(crypto.createHash("sha256").update(codeVerifier).digest());
  return { state, codeVerifier, codeChallenge };
}

export function buildGoogleDesktopAuthorizeUrl(params: {
  clientId: string;
  redirectUri: string;
  state: string;
  codeChallenge: string;
}): string {
  const qs = new URLSearchParams({
    client_id: params.clientId.trim(),
    redirect_uri: params.redirectUri,
    response_type: "code",
    scope: GOOGLE_DESKTOP_SCOPES,
    access_type: "offline",
    include_granted_scopes: "true",
    state: params.state,
    code_challenge: params.codeChallenge,
    code_challenge_method: "S256",
    prompt: "select_account consent",
  });
  return `https://accounts.google.com/o/oauth2/v2/auth?${qs.toString()}`;
}

export function sanitizeGmailSearchQuery(raw: string): string {
  const cleaned = raw.replace(/[\r\n\t]+/g, " ").trim().slice(0, 160);
  if (!cleaned) return "has:attachment";
  return /has\s*:\s*attachment/i.test(cleaned) ? cleaned : `${cleaned} has:attachment`;
}

export function isUsefulGmailAttachment(part: {
  filename?: string;
  mimeType?: string;
  body?: { size?: number; attachmentId?: string };
  headers?: Array<{ name?: string; value?: string }>;
}): boolean {
  const name = (part.filename || "").trim();
  if (!name || !part.body?.attachmentId) return false;
  const ext = path.extname(name).toLowerCase();
  if (IGNORED_EXTENSIONS.has(ext)) return false;

  const disp = (part.headers || []).find((h) => h.name?.toLowerCase() === "content-disposition")?.value || "";
  if (/^inline/i.test(disp.trim()) && SMALL_IMAGE_EXTENSIONS.has(ext)) return false;
  if (SMALL_IMAGE_EXTENSIONS.has(ext) && typeof part.body?.size === "number" && part.body.size < 12 * 1024) {
    return false;
  }

  if (SUPPORTED_DOC_EXTENSIONS.has(ext)) return true;
  const ct = (part.mimeType || "").toLowerCase();
  return ct === "application/pdf" || ct.startsWith("image/");
}

export function dedupeGmailAttachments(items: OutlookAttachmentItem[]): OutlookAttachmentItem[] {
  const seen = new Set<string>();
  const out: OutlookAttachmentItem[] = [];
  for (const item of items) {
    const day = (item.receivedDateTime || "").slice(0, 10);
    const key = [
      item.name.trim().toLowerCase(),
      String(item.sizeBytes || 0),
      item.subject.trim().toLowerCase(),
      day,
    ].join("|");
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(item);
  }
  return out;
}

export function encodeMimeHeaderValue(val: string): string {
  return val.replace(/[\r\n]+/g, " ").trim();
}

export function buildRawMimeDraft(params: {
  to: string[];
  cc?: string[];
  subject: string;
  body: string;
  filename?: string;
  bytes?: Uint8Array;
}): string {
  const boundary = `broker_pdf_${crypto.randomBytes(8).toString("hex")}`;
  const headers: string[] = [];
  if (params.to.length > 0) headers.push(`To: ${params.to.map(encodeMimeHeaderValue).join(", ")}`);
  if (params.cc && params.cc.length > 0) headers.push(`Cc: ${params.cc.map(encodeMimeHeaderValue).join(", ")}`);
  headers.push(`Subject: ${encodeMimeHeaderValue(params.subject || "Closing Documents")}`);
  headers.push("MIME-Version: 1.0");

  let mimeBody: string;
  if (params.bytes && params.bytes.byteLength > 0 && params.filename) {
    const safeFile = params.filename.replace(/["\r\n]/g, "");
    const b64 = Buffer.from(params.bytes).toString("base64");
    const wrappedB64 = b64.replace(/(.{76})/g, "$1\r\n");
    mimeBody = [
      ...headers,
      `Content-Type: multipart/mixed; boundary="${boundary}"`,
      "",
      `--${boundary}`,
      'Content-Type: text/plain; charset="UTF-8"',
      "Content-Transfer-Encoding: 7bit",
      "",
      params.body || "",
      "",
      `--${boundary}`,
      `Content-Type: application/pdf; name="${safeFile}"`,
      `Content-Disposition: attachment; filename="${safeFile}"`,
      "Content-Transfer-Encoding: base64",
      "",
      wrappedB64,
      "",
      `--${boundary}--`,
    ].join("\r\n");
  } else {
    mimeBody = [
      ...headers,
      'Content-Type: text/plain; charset="UTF-8"',
      "Content-Transfer-Encoding: 7bit",
      "",
      params.body || "",
    ].join("\r\n");
  }

  return Buffer.from(mimeBody, "utf8")
    .toString("base64")
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");
}

export function formatGmailAuthError(rawText: string): {
  error: string;
  setupHint?: string;
} {
  if (/redirect_uri_mismatch/i.test(rawText)) {
    return {
      error: "Google OAuth rejected the desktop loopback redirect URI.",
      setupHint:
        "In Google Cloud Console → Credentials → OAuth Client: use a Desktop App Client ID (or add http://127.0.0.1:42815/callback as an authorized redirect URI) under Advanced.",
    };
  }
  if (/access_denied|Access blocked|testing/i.test(rawText)) {
    return {
      error: "Google blocked sign-in because this Google account isn't added as an OAuth Test User yet.",
      setupHint:
        "Add your email under Google Cloud Console → Google Auth Platform → Audience → Test users (or publish the app).",
    };
  }
  return { error: rawText.slice(0, 320) || "Google sign-in failed." };
}
