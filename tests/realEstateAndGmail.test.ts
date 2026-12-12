import { describe, expect, it } from "vitest";
import { PDFDocument } from "pdf-lib";
import {
  buildRawMimeDraft,
  formatGmailAuthError,
  generateGooglePkcePair,
  isUsefulGmailAttachment,
  sanitizeGmailSearchQuery,
} from "../electron/gmailLogic";
import { BROKER_SECURITY_SUMMARY } from "../src/lib/securityCompliance";
import { DEFAULT_BROKER_SNIPPETS } from "../src/lib/snippets";
import { buildPdfBytes, loadPdfPages } from "../src/lib/pdfEngine";
import type { SourceAsset } from "../src/types/pdf";

describe("real estate broker markup & snippets", () => {
  it("burns strikethrough counter-offer lines and initials_box markups into PDF bytes", async () => {
    const baseDoc = await PDFDocument.create();
    const pg = baseDoc.addPage([612, 792]);
    pg.drawText("Purchase Price: $450,000", { x: 72, y: 700, size: 12 });
    const baseBytes = await baseDoc.save();

    const pages = await loadPdfPages("src_offer", baseBytes);
    expect(pages).toHaveLength(1);

    pages[0].annotations = [
      {
        id: "ann_strike",
        kind: "strikethrough",
        x: 0.25,
        y: 0.11,
        x2: 0.42,
        y2: 0.11,
        width: 0.17,
        height: 0.002,
        color: "#dc2626",
        strokeWidth: 2.2,
      },
      {
        id: "ann_init",
        kind: "initials_box",
        x: 0.78,
        y: 0.1,
        width: 0.09,
        height: 0.04,
        text: "BUYER INIT",
        color: "#059669",
      },
    ];

    const sources = new Map<string, SourceAsset>([
      ["src_offer", { id: "src_offer", kind: "pdf", name: "Offer.pdf", bytes: baseBytes, mimeType: "application/pdf" }],
    ]);

    const outBytes = await buildPdfBytes(sources, pages);
    const loaded = await PDFDocument.load(outBytes);
    expect(loaded.getPageCount()).toBe(1);
    expect(outBytes.byteLength).toBeGreaterThan(baseBytes.byteLength);
  });

  it("provides real estate brokerage snippets and truthful security summary", () => {
    expect(DEFAULT_BROKER_SNIPPETS.some((s) => /radon/i.test(s.label))).toBe(true);
    expect(BROKER_SECURITY_SUMMARY.note).toContain("not an independent CPA SOC 2 Type II audit");
  });
});

describe("gmailLogic helpers", () => {
  it("sanitizes Gmail queries to include has:attachment and builds valid PKCE + MIME drafts", () => {
    expect(sanitizeGmailSearchQuery("742 Evergreen\n")).toBe("742 Evergreen has:attachment");
    expect(sanitizeGmailSearchQuery("")).toBe("has:attachment");

    const pkce = generateGooglePkcePair();
    expect(pkce.state.length).toBeGreaterThan(20);
    expect(pkce.codeVerifier.length).toBeGreaterThan(20);
    expect(pkce.codeChallenge.length).toBeGreaterThan(20);

    expect(
      isUsefulGmailAttachment({
        filename: "Purchase-Counter.pdf",
        mimeType: "application/pdf",
        body: { attachmentId: "att1", size: 42000 },
      })
    ).toBe(true);
    expect(
      isUsefulGmailAttachment({
        filename: "signature-logo.png",
        mimeType: "image/png",
        body: { attachmentId: "att2", size: 3200 },
        headers: [{ name: "Content-Disposition", value: "inline" }],
      })
    ).toBe(false);

    const rawB64Url = buildRawMimeDraft({
      to: ["buyer@example.com"],
      cc: ["coop@example.com"],
      subject: "Counter Offer #1",
      body: "Please review for signature.",
      filename: "Counter.pdf",
      bytes: new Uint8Array([37, 80, 68, 70]),
    });
    const decoded = Buffer.from(rawB64Url.replace(/-/g, "+").replace(/_/g, "/"), "base64").toString(
      "utf8"
    );
    expect(decoded).toContain("To: buyer@example.com");
    expect(decoded).toContain("Cc: coop@example.com");
    expect(decoded).toContain("Subject: Counter Offer #1");
    expect(decoded).toContain('filename="Counter.pdf"');

    expect(formatGmailAuthError("Error: redirect_uri_mismatch").setupHint).toContain("127.0.0.1:42815");
  });
});
