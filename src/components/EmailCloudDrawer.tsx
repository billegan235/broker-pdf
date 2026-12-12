import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  ChevronDown,
  ChevronRight,
  Cloud,
  FilePlus2,
  FolderOpen,
  HardDrive,
  Inbox,
  Loader2,
  LogOut,
  Mail,
  Paperclip,
  Search,
  ShieldCheck,
  X,
} from "lucide-react";
import type {
  CloudDriveFileItem,
  GmailStatus,
  OutlookAttachmentItem,
  OutlookStatus,
  PageSourceFileResult,
} from "../../electron/types";

type ProviderMode = "gmail" | "gdrive" | "outlook" | "onedrive";

interface EmailCloudDrawerProps {
  gmailStatus: GmailStatus;
  outlookStatus: OutlookStatus;
  hasOpenDocument: boolean;
  onGmailStatusChange: (next: GmailStatus) => void;
  onOutlookStatusChange: (next: OutlookStatus) => void;
  onOpenFile: (file: PageSourceFileResult, sourceLabel: string) => Promise<void>;
  onInsertFile: (file: PageSourceFileResult, sourceLabel: string) => Promise<void>;
  onClose: () => void;
}

function formatBytes(bytes: number): string {
  if (!bytes) return "";
  if (bytes < 1024 * 1024) return `${Math.max(1, Math.round(bytes / 1024))} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function formatMailDate(iso: string): string {
  if (!iso) return "";
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return "";
  return d.toLocaleDateString(undefined, { month: "short", day: "numeric", year: "numeric" });
}

export const EmailCloudDrawer: React.FC<EmailCloudDrawerProps> = ({
  gmailStatus,
  outlookStatus,
  hasOpenDocument,
  onGmailStatusChange,
  onOutlookStatusChange,
  onOpenFile,
  onInsertFile,
  onClose,
}) => {
  const [provider, setProvider] = useState<ProviderMode>(() => {
    if (gmailStatus.connected) return "gmail";
    if (outlookStatus.connected) return "outlook";
    return "gmail";
  });
  const [query, setQuery] = useState("");
  const [pdfsOnly, setPdfsOnly] = useState(false);
  const [emailItems, setEmailItems] = useState<OutlookAttachmentItem[]>([]);
  const [driveItems, setDriveItems] = useState<CloudDriveFileItem[]>([]);
  const [hasSearched, setHasSearched] = useState(false);
  const [loading, setLoading] = useState(false);
  const [signingIn, setSigningIn] = useState(false);
  const [busyKey, setBusyKey] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [setupHint, setSetupHint] = useState<string | null>(null);
  const [showAdvanced, setShowAdvanced] = useState(false);

  const [customGoogleId, setCustomGoogleId] = useState(gmailStatus.clientId || "");
  const [customGoogleSecret, setCustomGoogleSecret] = useState("");
  const [customTenantId, setCustomTenantId] = useState(outlookStatus.tenantId);
  const [customClientId, setCustomClientId] = useState(outlookStatus.clientId);

  const searchInputRef = useRef<HTMLInputElement | null>(null);
  const isGoogleMode = provider === "gmail" || provider === "gdrive";
  const isConnected = isGoogleMode ? gmailStatus.connected : outlookStatus.connected;

  useEffect(() => {
    if (isConnected) searchInputRef.current?.focus();
  }, [isConnected, provider]);

  const runSearch = useCallback(
    async (searchText: string, allowEmpty = false) => {
      if (!window.brokerPdf || !isConnected) return;
      const trimmed = searchText.trim();
      if (!trimmed && !allowEmpty) {
        searchInputRef.current?.focus();
        return;
      }
      setLoading(true);
      setError(null);
      setSetupHint(null);
      setHasSearched(true);
      try {
        if (provider === "gmail") {
          const res = await window.brokerPdf.gmail.searchAttachments(trimmed);
          if (!res.ok) {
            setError(res.error || "Gmail search failed.");
            setEmailItems([]);
            return;
          }
          setEmailItems(res.items);
          setDriveItems([]);
        } else if (provider === "gdrive") {
          const res = await window.brokerPdf.gmail.searchDrive(trimmed);
          if (!res.ok) {
            setError(res.error || "Google Drive search failed.");
            setDriveItems([]);
            return;
          }
          setDriveItems(res.items);
          setEmailItems([]);
        } else if (provider === "outlook") {
          const res = await window.brokerPdf.outlook.searchAttachments(trimmed);
          if (!res.ok) {
            setError(res.error || "Outlook search failed.");
            setEmailItems([]);
            return;
          }
          setEmailItems(res.items);
          setDriveItems([]);
        } else {
          const res = await window.brokerPdf.outlook.searchOneDrive(trimmed);
          if (!res.ok) {
            setError(res.error || "OneDrive search failed.");
            setDriveItems([]);
            return;
          }
          setDriveItems(res.items);
          setEmailItems([]);
        }
      } finally {
        setLoading(false);
      }
    },
    [provider, isConnected]
  );

  const handleConnectGoogle = async () => {
    if (!window.brokerPdf?.gmail) return;
    setSigningIn(true);
    setError(null);
    setSetupHint(null);
    try {
      const overrides = customGoogleId.trim()
        ? { clientId: customGoogleId.trim(), clientSecret: customGoogleSecret.trim() }
        : undefined;
      const res = await window.brokerPdf.gmail.signIn(overrides);
      if (!res.ok || !res.status) {
        setError(res.error || "Could not sign into Google.");
        setSetupHint(res.setupHint || null);
        return;
      }
      onGmailStatusChange(res.status);
    } finally {
      setSigningIn(false);
    }
  };

  const handleConnectMicrosoft = async () => {
    if (!window.brokerPdf?.outlook) return;
    setSigningIn(true);
    setError(null);
    setSetupHint(null);
    try {
      const overrides =
        customTenantId !== outlookStatus.tenantId || customClientId !== outlookStatus.clientId
          ? { tenantId: customTenantId.trim(), clientId: customClientId.trim() }
          : undefined;
      const res = await window.brokerPdf.outlook.signIn(overrides);
      if (!res.ok || !res.status) {
        setError(res.error || "Could not sign into Microsoft 365.");
        setSetupHint(res.setupHint || null);
        return;
      }
      onOutlookStatusChange(res.status);
    } finally {
      setSigningIn(false);
    }
  };

  const handleDownloadEmailAtt = async (item: OutlookAttachmentItem, mode: "open" | "insert") => {
    if (!window.brokerPdf) return;
    const key = `${item.messageId}:${item.attachmentId}:${mode}`;
    setBusyKey(key);
    setError(null);
    try {
      const res =
        provider === "gmail" || item.provider === "gmail"
          ? await window.brokerPdf.gmail.downloadAttachment(item.messageId, item.attachmentId, item.name)
          : await window.brokerPdf.outlook.downloadAttachment(item.messageId, item.attachmentId, item.name);
      if (!res.ok || !res.file) {
        setError(res.error || `Could not download ${item.name}`);
        return;
      }
      const label = provider === "gmail" ? "Gmail" : "Outlook";
      if (mode === "open") await onOpenFile(res.file, label);
      else await onInsertFile(res.file, label);
    } finally {
      setBusyKey(null);
    }
  };

  const handleDownloadDriveFile = async (item: CloudDriveFileItem, mode: "open" | "insert") => {
    if (!window.brokerPdf) return;
    const key = `${item.fileId}:${mode}`;
    setBusyKey(key);
    setError(null);
    try {
      const res =
        item.provider === "gdrive"
          ? await window.brokerPdf.gmail.downloadDriveFile(item.fileId, item.name, item.isGoogleDoc)
          : await window.brokerPdf.outlook.downloadOneDriveFile(item.fileId, item.name);
      if (!res.ok || !res.file) {
        setError(res.error || `Could not download ${item.name}`);
        return;
      }
      const label = item.provider === "gdrive" ? "Google Drive" : "OneDrive";
      if (mode === "open") await onOpenFile(res.file, label);
      else await onInsertFile(res.file, label);
    } finally {
      setBusyKey(null);
    }
  };

  const filteredEmails = useMemo(() => {
    if (!pdfsOnly) return emailItems;
    return emailItems.filter(
      (i) => i.name.toLowerCase().endsWith(".pdf") || i.contentType.toLowerCase() === "application/pdf"
    );
  }, [emailItems, pdfsOnly]);

  const filteredDrive = useMemo(() => {
    if (!pdfsOnly) return driveItems;
    return driveItems.filter(
      (i) => i.name.toLowerCase().endsWith(".pdf") || i.mimeType.includes("pdf") || i.isGoogleDoc
    );
  }, [driveItems, pdfsOnly]);

  return (
    <aside className="w-[410px] shrink-0 bg-slate-900 border-l border-slate-800 flex flex-col h-full select-none">
      {/* Header */}
      <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between gap-2">
        <div className="flex items-center gap-2 min-w-0">
          <div className="w-7 h-7 rounded-lg bg-sky-500/15 border border-sky-500/30 flex items-center justify-center shrink-0">
            <Inbox className="w-4 h-4 text-sky-400" />
          </div>
          <div className="min-w-0">
            <h2 className="text-xs font-semibold text-slate-100 truncate">
              Gmail, Outlook &amp; Cloud Files
            </h2>
            <p className="text-[11px] text-slate-400 truncate">
              {isConnected
                ? isGoogleMode
                  ? gmailStatus.email || "Google Connected"
                  : outlookStatus.email || "Microsoft 365 Connected"
                : "Connect Gmail / Drive or Microsoft 365"}
            </p>
          </div>
        </div>
        <button
          onClick={onClose}
          className="p-1.5 rounded-lg text-slate-400 hover:text-slate-100 hover:bg-slate-800 cursor-pointer"
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      {/* Provider Switcher */}
      <div className="p-2 border-b border-slate-800 grid grid-cols-4 gap-1 bg-slate-950/60">
        {[
          { id: "gmail", label: "Gmail", connected: gmailStatus.connected },
          { id: "gdrive", label: "G-Drive", connected: gmailStatus.connected },
          { id: "outlook", label: "Outlook", connected: outlookStatus.connected },
          { id: "onedrive", label: "OneDrive", connected: outlookStatus.connected },
        ].map((p) => (
          <button
            key={p.id}
            type="button"
            onClick={() => {
              setProvider(p.id as ProviderMode);
              setError(null);
              setSetupHint(null);
              setHasSearched(false);
              setEmailItems([]);
              setDriveItems([]);
            }}
            className={`py-1.5 px-1.5 rounded-lg text-[11px] font-medium flex items-center justify-center gap-1 border cursor-pointer transition ${
              provider === p.id
                ? "bg-sky-600 border-sky-500 text-white"
                : "bg-slate-900 border-slate-800 text-slate-300 hover:bg-slate-800"
            }`}
          >
            <span
              className={`w-1.5 h-1.5 rounded-full ${
                p.connected ? "bg-emerald-400" : "bg-slate-500"
              }`}
            />
            <span>{p.label}</span>
          </button>
        ))}
      </div>

      {/* Auth or Search Content */}
      {!isConnected ? (
        <div className="p-5 flex-1 overflow-y-auto flex flex-col justify-between gap-4">
          <div className="space-y-4">
            <div className="rounded-xl bg-slate-950/80 border border-slate-800 p-4 space-y-3">
              <div className="flex items-center gap-2 text-xs font-semibold text-slate-100">
                <ShieldCheck className="w-4 h-4 text-emerald-400 shrink-0" />
                <span>
                  {isGoogleMode
                    ? "Connect Gmail & Google Drive"
                    : "Connect Microsoft 365 Outlook & OneDrive"}
                </span>
              </div>
              <p className="text-xs text-slate-400 leading-relaxed">
                {isGoogleMode
                  ? "Search Gmail contract attachments, browse Google Drive PDFs/Docs, and create Gmail drafts (Draft-Only — never auto-sends)."
                  : "Search Outlook email attachments, browse OneDrive folders, and prepare Microsoft 365 email drafts cleanly."}
              </p>
              <button
                type="button"
                disabled={signingIn}
                onClick={() => void (isGoogleMode ? handleConnectGoogle() : handleConnectMicrosoft())}
                className={`w-full h-10 rounded-lg text-xs font-semibold text-white flex items-center justify-center gap-2 disabled:opacity-60 cursor-pointer transition ${
                  isGoogleMode
                    ? "bg-rose-600 hover:bg-rose-500"
                    : "bg-sky-600 hover:bg-sky-500"
                }`}
              >
                {signingIn ? <Loader2 className="w-4 h-4 animate-spin" /> : <Mail className="w-4 h-4" />}
                <span>
                  {signingIn
                    ? "Complete Sign-In in Browser…"
                    : isGoogleMode
                      ? "Sign in with Google Workspace / Gmail"
                      : "Sign in with Microsoft 365"}
                </span>
              </button>
            </div>

            {error && (
              <div className="rounded-xl bg-rose-950/60 border border-rose-500/40 p-3 space-y-1.5 text-xs text-rose-200">
                <div className="flex items-start gap-2">
                  <AlertTriangle className="w-4 h-4 text-rose-400 shrink-0 mt-0.5" />
                  <span>{error}</span>
                </div>
                {setupHint && (
                  <p className="text-[11px] text-amber-200/90 pl-6 leading-relaxed">{setupHint}</p>
                )}
              </div>
            )}

            <div className="border-t border-slate-800 pt-3">
              <button
                type="button"
                onClick={() => setShowAdvanced((v) => !v)}
                className="flex items-center gap-1.5 text-[11px] text-slate-400 hover:text-slate-200 cursor-pointer"
              >
                {showAdvanced ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronRight className="w-3.5 h-3.5" />}
                <span>Advanced Custom App Credentials</span>
              </button>
              {showAdvanced && (
                <div className="mt-3 space-y-2.5 text-xs">
                  {isGoogleMode ? (
                    <>
                      <div>
                        <label className="block text-[11px] text-slate-400 mb-1">
                          Custom Google OAuth Client ID
                        </label>
                        <input
                          type="text"
                          value={customGoogleId}
                          onChange={(e) => setCustomGoogleId(e.target.value)}
                          placeholder="Optional Desktop App Client ID"
                          className="w-full h-8 px-2.5 rounded-lg bg-slate-950 border border-slate-700 text-xs text-slate-100"
                        />
                      </div>
                      <div>
                        <label className="block text-[11px] text-slate-400 mb-1">
                          Client Secret (if required)
                        </label>
                        <input
                          type="password"
                          value={customGoogleSecret}
                          onChange={(e) => setCustomGoogleSecret(e.target.value)}
                          placeholder="Optional Client Secret"
                          className="w-full h-8 px-2.5 rounded-lg bg-slate-950 border border-slate-700 text-xs text-slate-100"
                        />
                      </div>
                    </>
                  ) : (
                    <>
                      <div>
                        <label className="block text-[11px] text-slate-400 mb-1">Entra Tenant ID</label>
                        <input
                          type="text"
                          value={customTenantId}
                          onChange={(e) => setCustomTenantId(e.target.value)}
                          className="w-full h-8 px-2.5 rounded-lg bg-slate-950 border border-slate-700 text-xs text-slate-100"
                        />
                      </div>
                      <div>
                        <label className="block text-[11px] text-slate-400 mb-1">Application Client ID</label>
                        <input
                          type="text"
                          value={customClientId}
                          onChange={(e) => setCustomClientId(e.target.value)}
                          className="w-full h-8 px-2.5 rounded-lg bg-slate-950 border border-slate-700 text-xs text-slate-100"
                        />
                      </div>
                    </>
                  )}
                </div>
              )}
            </div>
          </div>
        </div>
      ) : (
        <>
          <div className="p-3 border-b border-slate-800 space-y-2.5">
            <form
              onSubmit={(e) => {
                e.preventDefault();
                void runSearch(query);
              }}
              className="flex items-center gap-1.5"
            >
              <div className="relative flex-1 min-w-0">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  ref={searchInputRef}
                  type="text"
                  value={query}
                  onChange={(e) => setQuery(e.target.value)}
                  placeholder={
                    provider === "gdrive" || provider === "onedrive"
                      ? "Search Drive files (e.g. Purchase Offer)"
                      : "Search attachments (e.g. Oak St, radon)…"
                  }
                  className="w-full h-8 pl-8 pr-2.5 rounded-lg bg-slate-950 border border-slate-700 text-xs text-slate-100 placeholder:text-slate-500 focus:outline-none focus:border-sky-500"
                />
              </div>
              <button
                type="submit"
                disabled={loading}
                className="h-8 px-2.5 rounded-lg bg-sky-600 hover:bg-sky-500 text-white text-xs font-medium disabled:opacity-50 cursor-pointer"
              >
                {loading ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : "Search"}
              </button>
              <button
                type="button"
                disabled={loading}
                onClick={() => void runSearch("", true)}
                className="h-8 px-2 rounded-lg bg-slate-800 hover:bg-slate-700 text-[11px] text-slate-200 cursor-pointer"
                title="Show recent files"
              >
                Recent
              </button>
            </form>

            <div className="flex items-center justify-between text-[11px] text-slate-400">
              <label className="inline-flex items-center gap-1.5 cursor-pointer">
                <input
                  type="checkbox"
                  checked={pdfsOnly}
                  onChange={(e) => setPdfsOnly(e.target.checked)}
                  className="rounded border-slate-600 bg-slate-950 text-sky-500"
                />
                <span>PDFs only</span>
              </label>
              <button
                type="button"
                onClick={async () => {
                  if (!window.brokerPdf) return;
                  if (isGoogleMode) {
                    const next = await window.brokerPdf.gmail.signOut();
                    onGmailStatusChange(next);
                  } else {
                    const next = await window.brokerPdf.outlook.signOut();
                    onOutlookStatusChange(next);
                  }
                  setEmailItems([]);
                  setDriveItems([]);
                }}
                className="inline-flex items-center gap-1 text-slate-400 hover:text-rose-300 cursor-pointer"
              >
                <LogOut className="w-3 h-3" />
                <span>Sign Out</span>
              </button>
            </div>
          </div>

          <div className="flex-1 overflow-y-auto p-3 space-y-2">
            {error && (
              <div className="rounded-xl bg-rose-950/60 border border-rose-500/40 p-3 text-xs text-rose-200">
                {error}
              </div>
            )}

            {!hasSearched && !loading && (
              <div className="py-12 px-4 text-center space-y-2 text-xs text-slate-400">
                {provider === "gdrive" || provider === "onedrive" ? (
                  <HardDrive className="w-7 h-7 text-slate-600 mx-auto" />
                ) : (
                  <Paperclip className="w-7 h-7 text-slate-600 mx-auto" />
                )}
                <div className="text-slate-200 font-medium">Search on demand</div>
                <p>Enter a property address, client name, or click Recent to list documents.</p>
              </div>
            )}

            {hasSearched && !loading && filteredEmails.length === 0 && filteredDrive.length === 0 && !error && (
              <div className="py-10 text-center text-xs text-slate-400">No matching files found.</div>
            )}

            {filteredEmails.map((item) => {
              const openBusy = busyKey === `${item.messageId}:${item.attachmentId}:open`;
              const insBusy = busyKey === `${item.messageId}:${item.attachmentId}:insert`;
              return (
                <div
                  key={`${item.messageId}-${item.attachmentId}`}
                  className="rounded-xl bg-slate-950/80 border border-slate-800 p-3 space-y-2"
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className="min-w-0">
                      <div className="text-xs font-semibold text-slate-100 truncate">{item.name}</div>
                      <div className="text-[11px] text-slate-400 truncate">
                        {item.fromName} · {formatMailDate(item.receivedDateTime)}
                        {item.sizeBytes > 0 ? ` · ${formatBytes(item.sizeBytes)}` : ""}
                      </div>
                      <div className="text-[11px] text-slate-500 truncate">{item.subject}</div>
                    </div>
                  </div>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      disabled={Boolean(busyKey)}
                      onClick={() => void handleDownloadEmailAtt(item, "open")}
                      className="flex-1 h-7 rounded-md bg-sky-600 hover:bg-sky-500 disabled:opacity-50 text-white text-[11px] font-medium flex items-center justify-center gap-1 cursor-pointer"
                    >
                      {openBusy ? <Loader2 className="w-3 h-3 animate-spin" /> : <FolderOpen className="w-3 h-3" />}
                      <span>Open</span>
                    </button>
                    {hasOpenDocument && (
                      <button
                        type="button"
                        disabled={Boolean(busyKey)}
                        onClick={() => void handleDownloadEmailAtt(item, "insert")}
                        className="h-7 px-2.5 rounded-md bg-slate-800 hover:bg-slate-700 border border-slate-700 text-slate-100 text-[11px] font-medium flex items-center gap-1 cursor-pointer"
                      >
                        {insBusy ? <Loader2 className="w-3 h-3 animate-spin" /> : <FilePlus2 className="w-3 h-3 text-emerald-400" />}
                        <span>+Insert</span>
                      </button>
                    )}
                  </div>
                </div>
              );
            })}

            {filteredDrive.map((item) => {
              const openBusy = busyKey === `${item.fileId}:open`;
              const insBusy = busyKey === `${item.fileId}:insert`;
              return (
                <div key={item.fileId} className="rounded-xl bg-slate-950/80 border border-slate-800 p-3 space-y-2">
                  <div className="min-w-0">
                    <div className="text-xs font-semibold text-slate-100 flex items-center gap-1.5 truncate">
                      <Cloud className="w-3.5 h-3.5 text-emerald-400 shrink-0" />
                      <span className="truncate">{item.name}</span>
                    </div>
                    <div className="text-[11px] text-slate-400 truncate mt-0.5">
                      {item.isGoogleDoc ? "Google Doc (exports PDF)" : formatBytes(item.sizeBytes)}
                      {item.modifiedTime ? ` · ${formatMailDate(item.modifiedTime)}` : ""}
                    </div>
                  </div>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      disabled={Boolean(busyKey)}
                      onClick={() => void handleDownloadDriveFile(item, "open")}
                      className="flex-1 h-7 rounded-md bg-sky-600 hover:bg-sky-500 disabled:opacity-50 text-white text-[11px] font-medium flex items-center justify-center gap-1 cursor-pointer"
                    >
                      {openBusy ? <Loader2 className="w-3 h-3 animate-spin" /> : <FolderOpen className="w-3 h-3" />}
                      <span>Open</span>
                    </button>
                    {hasOpenDocument && (
                      <button
                        type="button"
                        disabled={Boolean(busyKey)}
                        onClick={() => void handleDownloadDriveFile(item, "insert")}
                        className="h-7 px-2.5 rounded-md bg-slate-800 hover:bg-slate-700 border border-slate-700 text-slate-100 text-[11px] font-medium flex items-center gap-1 cursor-pointer"
                      >
                        {insBusy ? <Loader2 className="w-3 h-3 animate-spin" /> : <FilePlus2 className="w-3 h-3 text-emerald-400" />}
                        <span>+Insert</span>
                      </button>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </>
      )}
    </aside>
  );
};
