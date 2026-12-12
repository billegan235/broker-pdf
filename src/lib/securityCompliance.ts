export interface SecurityControlItem {
  title: string;
  summary: string;
  details: string[];
}

export const BROKER_SECURITY_SUMMARY = {
  headline: "Broker PDF Security, ESIGN/UETA & Compliance Readiness",
  subhead:
    "Cryptographic document integrity, isolated authentication, and audit-trail controls built for real estate brokerage transactions.",
  note:
    "Important Transparency Note: Broker PDF implements technical security controls aligned with AICPA SOC 2 Trust Services Criteria (Security, Confidentiality, and Processing Integrity) and connects to SOC 2 Type II / ISO 27001 certified Netlify hosting infrastructure. This architectural summary documents our implemented controls and is not an independent CPA SOC 2 Type II audit report of the brokerage itself.",
  sections: [
    {
      title: "1. Encryption & Secrets Isolation",
      summary: "End-to-end transport TLS + OS Keychain / Credential Manager protection",
      details: [
        "All web, API, Cloud Sync, and client signing traffic enforces HTTPS (TLS 1.2+) with HSTS (`max-age=31536000`).",
        "Desktop credentials (Gmail, Outlook, OneDrive, Google Drive, Gemini API key, and Broker Cloud session tokens) are encrypted at rest inside the native macOS Keychain or Windows Credential Manager (DPAPI via Electron safeStorage).",
        "OAuth client secrets and AI gateway keys never reside inside public installers — they stay strictly inside encrypted server environment variables or your local OS vault.",
      ],
    },
    {
      title: "2. Access Control & Signed Sessions",
      summary: "Strict session verification and unguessable signer tokens",
      details: [
        "Cloud sessions use HMAC-SHA-256 signed tokens with constant-time validation (`crypto.timingSafeEqual`).",
        "Each e-signature recipient receives a unique 192-bit (`24-byte` CSPRNG) signing URL token that grants access only to their designated fields.",
        "Sequential signing order locks later signers until prior required signers complete execution when enabled.",
      ],
    },
    {
      title: "3. ESIGN Act, UETA & Tamper-Evident Audit Trails",
      summary: "Federal 15 U.S.C. Ch. 96 & State UETA legal execution",
      details: [
        "Every envelope computes a cryptographic SHA-256 hash of the original uploaded PDF prior to signing.",
        "Signers must affirmatively consent to electronic records before adopting a drawn or calligraphic electronic signature/initials mark.",
        "Every view, consent, and signature event records Central Time + UTC timestamps, signer IP address, and browser User-Agent in a permanent audit log.",
        "Upon final execution, interactive form fields are flattened cleanly, an executed SHA-256 digest is calculated, and a multi-section Broker PDF Certificate of Completion is permanently appended.",
      ],
    },
    {
      title: "4. SOC 2 Alignment & Safe Email Handling",
      summary: "Zero unsolicited sending & strict workspace separation",
      details: [
        "Email actions (Gmail & Microsoft Outlook) operate in strict Draft-Only mode — brokers review and click Send inside their own mailbox.",
        "Broker PDF runs in an isolated codebase, desktop app identifier, Netlify project, and storage buckets, completely separated from mortgage lending systems.",
        "Cloud Sync conflict protection rejects stale overwrites (HTTP 409) when another agent saves a newer revision.",
      ],
    },
  ] as SecurityControlItem[],
};
