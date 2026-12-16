import React, { useCallback, useEffect, useRef, useState } from "react";
import {
  CheckCircle2,
  Cloud,
  CloudUpload,
  Copy,
  FileCheck2,
  FilePlus2,
  FileSignature,
  FolderKanban,
  FolderOpen,
  Link2,
  Loader2,
  LogOut,
  Plus,
  RefreshCw,
  ShieldCheck,
  Sparkles,
  Trash2,
  Upload,
  X,
} from "lucide-react";
import type {
  BrokerCloudStatus,
  BrokerDealFolder,
  BrokerDisclosureTemplate,
  BrokerESignEnvelopeSummary,
  BrokerSyncedDoc,
  PageSourceFileResult,
} from "../../electron/types";

export type CloudDrawerTab = "folders" | "disclosures" | "sync" | "esign";

interface CloudSyncDrawerProps {
  status: BrokerCloudStatus;
  initialTab?: CloudDrawerTab;
  hasOpenDocument: boolean;
  documentName: string;
  activeFolderName: string | null;
  syncedDocId: string | null;
  syncedRevision: number | null;
  onSelectFolderName: (folderName: string | null) => void;
  onStatusChange: (next: BrokerCloudStatus) => void;
  onBuildPdfBytes: () => Promise<Uint8Array>;
  onBuildClassificationInput?: () => Promise<{
    textPreview: string;
    pdfBytes?: Uint8Array;
  }>;
  onOpenPdfFile: (
    file: PageSourceFileResult,
    syncMeta?: { syncedDocId?: string; syncedRevision?: number; folderName?: string }
  ) => Promise<void>;
  onAppendDisclosureFile: (file: PageSourceFileResult) => Promise<void>;
  onSyncedDocUpdated: (doc: BrokerSyncedDoc) => void;
  onOpenSecurityModal: () => void;
  onNotify: (msg: string, isError?: boolean) => void;
  onClose: () => void;
}

export const CloudSyncDrawer: React.FC<CloudSyncDrawerProps> = ({
  status,
  initialTab = "folders",
  hasOpenDocument,
  documentName,
  activeFolderName,
  syncedDocId,
  syncedRevision,
  onSelectFolderName,
  onStatusChange,
  onBuildPdfBytes,
  onBuildClassificationInput,
  onOpenPdfFile,
  onAppendDisclosureFile,
  onSyncedDocUpdated,
  onOpenSecurityModal,
  onNotify,
  onClose,
}) => {
  const [tab, setTab] = useState<CloudDrawerTab>(initialTab);
  const [emailInput, setEmailInput] = useState(status.email || "");
  const [passcodeInput, setPasscodeInput] = useState("");
  const [cloudUrlInput, setCloudUrlInput] = useState(status.cloudUrl || "https://broker-pdf.netlify.app");
  const [signingIn, setSigningIn] = useState(false);

  const [folders, setFolders] = useState<BrokerDealFolder[]>([]);
  const [templates, setTemplates] = useState<BrokerDisclosureTemplate[]>([]);
  const [docs, setDocs] = useState<BrokerSyncedDoc[]>([]);
  const [envelopes, setEnvelopes] = useState<BrokerESignEnvelopeSummary[]>([]);
  const [loading, setLoading] = useState(false);
  const [busyId, setBusyId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  // New Deal Folder inputs
  const [newAddress, setNewAddress] = useState("");
  const [newClients, setNewClients] = useState("");
  const [showNewFolder, setShowNewFolder] = useState(false);

  // Co-Op counter link state
  const [coopNote, setCoopNote] = useState("");
  const [lastCoopUrl, setLastCoopUrl] = useState<string | null>(null);

  useEffect(() => {
    setTab(initialTab);
  }, [initialTab]);

  const loadData = useCallback(async () => {
    if (!window.brokerPdf?.cloud || !status.connected) return;
    setLoading(true);
    setError(null);
    try {
      const [fRes, tRes, dRes, eRes] = await Promise.all([
        window.brokerPdf.cloud.listFolders(),
        window.brokerPdf.cloud.listTemplates(),
        window.brokerPdf.cloud.listSyncedDocs(),
        window.brokerPdf.cloud.listESignEnvelopes(),
      ]);
      if (fRes.ok) setFolders(fRes.folders);
      if (tRes.ok) setTemplates(tRes.templates);
      if (dRes.ok) setDocs(dRes.docs);
      if (eRes.ok) setEnvelopes(eRes.envelopes);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Could not load Brokerage Cloud.");
    } finally {
      setLoading(false);
    }
  }, [status.connected]);

  useEffect(() => {
    if (status.connected) void loadData();
  }, [status.connected, loadData]);

  const handleSignIn = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!window.brokerPdf?.cloud) return;
    setSigningIn(true);
    setError(null);
    try {
      const res = await window.brokerPdf.cloud.signInPasscode({
        email: emailInput.trim(),
        passcode: passcodeInput.trim(),
        cloudUrl: cloudUrlInput.trim(),
      });
      if (!res.ok || !res.status) {
        setError(res.error || "Sign-in failed.");
        return;
      }
      setPasscodeInput("");
      onStatusChange(res.status);
      onNotify("Connected to Broker PDF Cloud");
    } finally {
      setSigningIn(false);
    }
  };

  const handleCreateFolder = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!window.brokerPdf?.cloud || !newAddress.trim()) return;
    setBusyId("create-folder");
    try {
      const res = await window.brokerPdf.cloud.saveFolder({
        propertyAddress: newAddress.trim(),
        clientNames: newClients.trim(),
        status: "active",
      });
      if (!res.ok || !res.folder) {
        setError(res.error || "Could not create folder.");
        return;
      }
      setFolders((prev) => [res.folder!, ...prev]);
      onSelectFolderName(res.folder.propertyAddress);
      setNewAddress("");
      setNewClients("");
      setShowNewFolder(false);
    } finally {
      setBusyId(null);
    }
  };

  const handleToggleChecklist = async (fld: BrokerDealFolder, itemId: string) => {
    if (!window.brokerPdf?.cloud) return;
    const updatedChecklist = fld.checklist.map((c) =>
      c.id === itemId ? { ...c, done: !c.done } : c
    );
    const res = await window.brokerPdf.cloud.saveFolder({
      ...fld,
      checklist: updatedChecklist,
    });
    if (res.ok && res.folder) {
      setFolders((prev) => prev.map((x) => (x.id === fld.id ? res.folder! : x)));
    }
  };

  const handleToggleBrokerApproved = async (fld: BrokerDealFolder) => {
    if (!window.brokerPdf?.cloud) return;
    const res = await window.brokerPdf.cloud.saveFolder({
      ...fld,
      brokerApproved: !fld.brokerApproved,
    });
    if (res.ok && res.folder) {
      setFolders((prev) => prev.map((x) => (x.id === fld.id ? res.folder! : x)));
    }
  };

  const handlePushCurrent = async (asCopy = false) => {
    if (!window.brokerPdf?.cloud || !hasOpenDocument) return;
    setBusyId("push-doc");
    setError(null);
    try {
      const bytes = await onBuildPdfBytes();
      const res = await window.brokerPdf.cloud.pushSyncedDoc({
        id: asCopy ? undefined : syncedDocId,
        name: documentName,
        folderName: activeFolderName || "",
        expectedRevision: asCopy ? undefined : syncedRevision,
        bytes,
      });
      if (!res.ok || !res.doc) {
        setError(res.error || "Sync upload failed.");
        return;
      }
      onSyncedDocUpdated(res.doc);
      setDocs((prev) => [res.doc!, ...prev.filter((d) => d.id !== res.doc!.id)]);
      onNotify(`Synced ${res.doc.name} (rev ${res.doc.revision}) to Broker Cloud`);
    } finally {
      setBusyId(null);
    }
  };

  const handleCreateCoopLink = async () => {
    if (!window.brokerPdf?.cloud || !hasOpenDocument) return;
    setBusyId("coop-link");
    setError(null);
    try {
      const bytes = await onBuildPdfBytes();
      const res = await window.brokerPdf.cloud.createCollabLink({
        name: documentName,
        folderName: activeFolderName || "",
        note: coopNote.trim(),
        bytes,
      });
      if (!res.ok || !res.url) {
        setError(res.error || "Could not create co-op counter link.");
        return;
      }
      setLastCoopUrl(res.url);
      await navigator.clipboard?.writeText(res.url).catch(() => {});
      onNotify("Copied Co-Op Counter-Offer link to clipboard!");
    } finally {
      setBusyId(null);
    }
  };

  const handleSendESign = async () => {
    if (!window.brokerPdf?.cloud || !hasOpenDocument) return;
    setBusyId("send-esign");
    setError(null);
    try {
      const bytes = await onBuildPdfBytes();
      const res = await window.brokerPdf.cloud.openInESignStudio({
        name: documentName,
        folderName: activeFolderName || "",
        bytes,
      });
      if (!res.ok) {
        setError(res.error || "Could not stage PDF for E-Sign.");
        return;
      }
      onNotify("Opened E-Sign Studio in your browser with this PDF preloaded!");
    } finally {
      setBusyId(null);
    }
  };

  const handleUploadLocalTemplate = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !window.brokerPdf?.cloud) return;
    setBusyId("upload-tpl");
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const res = await window.brokerPdf.cloud.uploadTemplate({
        name: file.name.replace(/\.pdf$/i, ""),
        category: /radon/i.test(file.name)
          ? "Radon"
          : /lead/i.test(file.name)
            ? "Lead Paint"
            : /disclos/i.test(file.name)
              ? "Property Disclosure"
              : "Addendum",
        filename: file.name,
        bytes,
      });
      if (!res.ok || !res.template) {
        setError(res.error || "Could not upload template.");
        return;
      }
      setTemplates((prev) => [res.template!, ...prev]);
      onNotify(`Saved disclosure "${res.template.name}" to Forms Library`);
    } finally {
      setBusyId(null);
      e.target.value = "";
    }
  };

  const [classifying, setClassifying] = useState(false);
  const [autoMatch, setAutoMatch] = useState<{
    folderId: string;
    propertyAddress: string;
    confidence: number;
  } | null>(null);
  const [autoHint, setAutoHint] = useState<string | null>(null);
  const userTouchedFolderRef = useRef(false);
  const classifySeqRef = useRef(0);
  const lastAutoDocKeyRef = useRef("");

  const handleManualSelectFolder = (folderName: string | null) => {
    userTouchedFolderRef.current = true;
    setAutoMatch(null);
    setAutoHint(null);
    onSelectFolderName(folderName);
  };

  const runAutoClassify = async (folderList: BrokerDealFolder[], force = false) => {
    if (!window.brokerPdf?.ai?.classifyDealFolder || !hasOpenDocument || folderList.length === 0) {
      return;
    }
    if (!force && (activeFolderName || userTouchedFolderRef.current)) return;

    const seq = ++classifySeqRef.current;
    setClassifying(true);
    setAutoHint(null);
    if (force) setAutoMatch(null);
    try {
      const input: { textPreview: string; pdfBytes?: Uint8Array } = onBuildClassificationInput
        ? await onBuildClassificationInput().catch(() => ({ textPreview: "" }))
        : { textPreview: "" };
      const res = await window.brokerPdf.ai.classifyDealFolder({
        documentName,
        textPreview: input.textPreview,
        pdfBytes: input.pdfBytes,
        folders: folderList,
      });
      if (classifySeqRef.current !== seq) return;
      if (res.ok && res.matched && res.folderId && res.propertyAddress) {
        if (force || !userTouchedFolderRef.current) {
          onSelectFolderName(res.propertyAddress);
          setAutoMatch({
            folderId: res.folderId,
            propertyAddress: res.propertyAddress,
            confidence: res.confidence || 0,
          });
        }
      } else if (force) {
        setAutoHint("No high-confidence deal folder match — select manually.");
      }
    } catch {
      // Fail open silently
    } finally {
      if (classifySeqRef.current === seq) {
        setClassifying(false);
      }
    }
  };

  useEffect(() => {
    userTouchedFolderRef.current = false;
    setAutoMatch(null);
    setAutoHint(null);
    lastAutoDocKeyRef.current = "";
  }, [documentName]);

  useEffect(() => {
    if (!status.connected || !hasOpenDocument || folders.length === 0 || activeFolderName) {
      return;
    }
    const key = `${documentName}::${folders.map((f) => f.id).join(",")}`;
    if (lastAutoDocKeyRef.current === key) return;
    lastAutoDocKeyRef.current = key;
    void runAutoClassify(folders, false);
  }, [status.connected, hasOpenDocument, documentName, folders, activeFolderName]);

  return (
    <aside className="w-[420px] shrink-0 bg-[#fffaf3] border-l border-[#cfc4b3] flex flex-col h-full select-none text-[#1c1915]">
      {/* Header */}
      <div className="px-4 py-3 border-b border-[#cfc4b3] bg-[#f6f1e8] flex items-center justify-between gap-2">
        <div className="flex items-center gap-2 min-w-0">
          <div className="w-7 h-7 bg-[#0c1f33] border border-[#c4a265] flex items-center justify-center shrink-0">
            <Cloud className="w-4 h-4 text-[#c4a265]" />
          </div>
          <div className="min-w-0">
            <h2 className="font-egan-display text-xs font-bold text-[#0c1f33] truncate">
              Deal Folders, Disclosures &amp; E-Sign
            </h2>
            <p className="text-[11px] text-[#6b6459] truncate">
              {status.connected ? status.email || "Broker Cloud Connected" : status.cloudUrl}
            </p>
          </div>
        </div>
        <div className="flex items-center gap-1">
          <button
            type="button"
            onClick={onOpenSecurityModal}
            title="Security, ESIGN/UETA & Compliance"
            className="p-1.5 text-[#2f5d50] hover:bg-[#ede6d9] cursor-pointer"
          >
            <ShieldCheck className="w-4 h-4" />
          </button>
          {status.connected && (
            <button
              type="button"
              onClick={() => void loadData()}
              disabled={loading}
              title="Refresh Cloud"
              className="p-1.5 text-[#6b6459] hover:text-[#1c1915] hover:bg-[#ede6d9] cursor-pointer"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${loading ? "animate-spin" : ""}`} />
            </button>
          )}
          <button
            onClick={onClose}
            className="p-1.5 text-[#6b6459] hover:text-[#1c1915] hover:bg-[#ede6d9] cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      </div>

      {/* Tabs */}
      <div className="p-2 border-b border-[#cfc4b3] grid grid-cols-4 gap-1 bg-[#ede6d9]">
        {[
          { id: "folders", label: "Deals", icon: FolderKanban },
          { id: "disclosures", label: "Disclosures", icon: FilePlus2 },
          { id: "sync", label: "Cloud Sync", icon: CloudUpload },
          { id: "esign", label: "E-Sign", icon: FileSignature },
        ].map((item) => {
          const Icon = item.icon;
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => setTab(item.id as CloudDrawerTab)}
              className={`py-1.5 px-1.5 text-[11px] font-medium flex items-center justify-center gap-1 border cursor-pointer transition ${
                tab === item.id
                  ? "bg-[#0c1f33] border-[#c4a265] text-[#fffaf3]"
                  : "bg-[#f6f1e8] border-[#cfc4b3] text-[#1c1915] hover:bg-[#fffaf3]"
              }`}
            >
              <Icon className="w-3 h-3 shrink-0" />
              <span>{item.label}</span>
            </button>
          );
        })}
      </div>

      {!status.connected ? (
        <div className="p-5 flex-1 overflow-y-auto space-y-4">
          <form onSubmit={handleSignIn} className="bg-[#f6f1e8] border border-[#cfc4b3] p-4 space-y-3">
            <div className="text-xs font-semibold text-[#0c1f33]">Connect Brokerage Cloud</div>
            <p className="text-[11px] text-[#6b6459] leading-relaxed">
              Sign in once to sync Deal Folders, Forms &amp; Disclosures, cross-device PDFs (Mac, Windows &amp; iPhone), Co-Op links, and E-Sign Studio.
            </p>
            <div>
              <label className="block text-[11px] text-[#6b6459] mb-1">Your Work Email</label>
              <input
                type="email"
                required
                value={emailInput}
                onChange={(e) => setEmailInput(e.target.value)}
                placeholder="you@yourbrokerage.com"
                className="w-full h-8 px-2.5 bg-[#fffaf3] border border-[#cfc4b3] text-xs text-[#1c1915]"
              />
            </div>
            <div>
              <label className="block text-[11px] text-[#6b6459] mb-1">Team Passcode</label>
              <input
                type="password"
                required
                value={passcodeInput}
                onChange={(e) => setPasscodeInput(e.target.value)}
                placeholder="Enter team passcode"
                className="w-full h-8 px-2.5 bg-[#fffaf3] border border-[#cfc4b3] text-xs text-[#1c1915]"
              />
            </div>
            <div>
              <label className="block text-[11px] text-[#6b6459] mb-1">Broker Cloud URL</label>
              <input
                type="url"
                value={cloudUrlInput}
                onChange={(e) => setCloudUrlInput(e.target.value)}
                className="w-full h-8 px-2.5 bg-[#fffaf3] border border-[#cfc4b3] text-xs text-[#6b6459]"
              />
            </div>
            {error && (
              <div className="bg-[#8f3d32]/10 border border-[#8f3d32]/40 p-2.5 text-xs text-[#8f3d32]">
                {error}
              </div>
            )}
            <button
              type="submit"
              disabled={signingIn}
              className="w-full h-9 bg-[#2f5d50] hover:bg-[#244a3f] text-[#fffaf3] text-xs font-semibold cursor-pointer"
            >
              {signingIn ? "Connecting…" : "Sign In & Enable Cloud Sync"}
            </button>
          </form>
        </div>
      ) : (
        <div className="flex-1 overflow-y-auto p-3 space-y-3">
          {error && (
            <div className="bg-[#8f3d32]/10 border border-[#8f3d32]/40 p-3 text-xs text-[#8f3d32]">
              {error}
            </div>
          )}

          {hasOpenDocument && (folders.length > 0 || classifying || autoMatch || autoHint) && (
            <div className="flex items-center justify-between gap-2 px-2.5 py-1.5 bg-[#f6f1e8] border border-[#cfc4b3] text-[11px]">
              <div className="flex items-center gap-1.5 min-w-0">
                {classifying ? (
                  <>
                    <Loader2 className="w-3.5 h-3.5 animate-spin text-[#a67c3d] shrink-0" />
                    <span className="text-[#6b6459] truncate">
                      Gemini Decision 2 matching Deal Folder…
                    </span>
                  </>
                ) : autoMatch ? (
                  <>
                    <Sparkles className="w-3.5 h-3.5 text-[#2f5d50] shrink-0" />
                    <span className="text-[#2f5d50] font-medium truncate">
                      Auto-matched &ldquo;{autoMatch.propertyAddress}&rdquo; (
                      {Math.round(autoMatch.confidence * 100)}%)
                    </span>
                  </>
                ) : autoHint ? (
                  <span className="text-[#6b6459] truncate">{autoHint}</span>
                ) : (
                  <>
                    <Sparkles className="w-3.5 h-3.5 text-[#a67c3d] shrink-0" />
                    <span className="text-[#6b6459] truncate">
                      Let Gemini Decision 2 match this file to a Deal
                    </span>
                  </>
                )}
              </div>
              {folders.length > 0 && (
                <button
                  type="button"
                  disabled={classifying || loading}
                  onClick={() => void runAutoClassify(folders, true)}
                  className="shrink-0 px-2 py-0.5 bg-[#fffaf3] hover:bg-[#ede6d9] disabled:opacity-45 border border-[#cfc4b3] text-[#0c1f33] font-medium cursor-pointer"
                >
                  {autoMatch ? "Re-check" : "Auto-Match"}
                </button>
              )}
            </div>
          )}

          {/* DEAL FOLDERS */}
          {tab === "folders" && (
            <div className="space-y-3">
              <div className="flex items-center justify-between">
                <span className="text-[11px] font-medium text-[#6b6459]">
                  {activeFolderName ? `Active: ${activeFolderName}` : "Select a Deal Folder"}
                </span>
                <button
                  type="button"
                  onClick={() => setShowNewFolder((v) => !v)}
                  className="px-2.5 py-1 bg-[#2f5d50] hover:bg-[#244a3f] text-[#fffaf3] text-[11px] font-medium inline-flex items-center gap-1 cursor-pointer"
                >
                  <Plus className="w-3 h-3" />
                  <span>New Deal</span>
                </button>
              </div>

              {showNewFolder && (
                <form onSubmit={handleCreateFolder} className="bg-[#f6f1e8] border border-[#2f5d50]/45 p-3 space-y-2">
                  <input
                    type="text"
                    required
                    value={newAddress}
                    onChange={(e) => setNewAddress(e.target.value)}
                    placeholder="Property address (e.g. 742 Evergreen Terrace)"
                    className="w-full h-8 px-2.5 bg-[#fffaf3] border border-[#cfc4b3] text-xs text-[#1c1915]"
                  />
                  <input
                    type="text"
                    value={newClients}
                    onChange={(e) => setNewClients(e.target.value)}
                    placeholder="Buyer / Seller names"
                    className="w-full h-8 px-2.5 bg-[#fffaf3] border border-[#cfc4b3] text-xs text-[#1c1915]"
                  />
                  <button
                    type="submit"
                    disabled={busyId === "create-folder"}
                    className="w-full h-8 bg-[#2f5d50] hover:bg-[#244a3f] text-[#fffaf3] text-xs font-semibold cursor-pointer"
                  >
                    Save Deal Folder
                  </button>
                </form>
              )}

              {folders.map((fld) => {
                const selected = activeFolderName === fld.propertyAddress;
                return (
                  <div
                    key={fld.id}
                    className={`border p-3 space-y-2 ${
                      selected
                        ? "bg-[#2f5d50]/10 border-[#2f5d50]"
                        : "bg-[#f6f1e8] border-[#cfc4b3]"
                    }`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <button
                        type="button"
                        onClick={() =>
                          handleManualSelectFolder(selected ? null : fld.propertyAddress)
                        }
                        className="text-left min-w-0 flex-1 cursor-pointer"
                      >
                        <div className="text-xs font-semibold text-[#0c1f33] truncate">
                          {fld.propertyAddress}
                        </div>
                        {fld.clientNames && (
                          <div className="text-[11px] text-[#6b6459] truncate">{fld.clientNames}</div>
                        )}
                      </button>
                      <button
                        type="button"
                        onClick={async () => {
                          await window.brokerPdf?.cloud.deleteFolder(fld.id);
                          setFolders((p) => p.filter((x) => x.id !== fld.id));
                          if (selected) handleManualSelectFolder(null);
                        }}
                        className="p-1 text-[#6b6459] hover:text-[#8f3d32] cursor-pointer"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>

                    <div className="space-y-1 pt-1 border-t border-[#e5dac8]">
                      {fld.checklist.map((chk) => (
                        <label
                          key={chk.id}
                          className="flex items-center gap-2 text-[11px] text-[#1c1915] cursor-pointer"
                        >
                          <input
                            type="checkbox"
                            checked={chk.done}
                            onChange={() => void handleToggleChecklist(fld, chk.id)}
                            className="border-[#cfc4b3] bg-[#fffaf3] accent-[#2f5d50]"
                          />
                          <span className={chk.done ? "line-through text-[#6b6459]" : ""}>
                            {chk.label}
                          </span>
                        </label>
                      ))}
                    </div>

                    <div className="flex items-center justify-between pt-1">
                      <button
                        type="button"
                        onClick={() => void handleToggleBrokerApproved(fld)}
                        className={`px-2 py-0.5 text-[10px] font-semibold inline-flex items-center gap-1 border cursor-pointer ${
                          fld.brokerApproved
                            ? "bg-[#2f5d50]/15 text-[#2f5d50] border-[#2f5d50]/45"
                            : "bg-[#ede6d9] text-[#6b6459] border-[#cfc4b3]"
                        }`}
                      >
                        <CheckCircle2 className="w-3 h-3" />
                        <span>{fld.brokerApproved ? "Managing Broker Approved" : "Mark Broker Approved"}</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => handleManualSelectFolder(fld.propertyAddress)}
                        className="text-[11px] font-medium text-[#0c1f33] hover:underline cursor-pointer"
                      >
                        {selected ? "Selected ✓" : "Use Folder"}
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}

          {/* DISCLOSURES LIBRARY */}
          {tab === "disclosures" && (
            <div className="space-y-3">
              <label className="w-full h-9 px-3 bg-[#f6f1e8] hover:bg-[#ede6d9] border border-dashed border-[#2f5d50] text-[#2f5d50] text-xs font-medium flex items-center justify-center gap-2 cursor-pointer">
                <Upload className="w-3.5 h-3.5" />
                <span>{busyId === "upload-tpl" ? "Uploading…" : "Upload Disclosure / Addendum PDF Once"}</span>
                <input
                  type="file"
                  accept="application/pdf,.pdf"
                  className="hidden"
                  onChange={handleUploadLocalTemplate}
                />
              </label>

              {templates.length === 0 ? (
                <div className="py-10 text-center text-xs text-[#6b6459]">
                  Upload Radon, Lead-Based Paint, or Property Disclosures once to +Append to any offer in 1 click.
                </div>
              ) : (
                templates.map((tpl) => (
                  <div
                    key={tpl.id}
                    className="bg-[#f6f1e8] border border-[#cfc4b3] p-3 space-y-2"
                  >
                    <div className="flex items-start justify-between gap-2">
                      <div className="min-w-0">
                        <div className="text-xs font-semibold text-[#0c1f33] truncate">{tpl.name}</div>
                        <div className="text-[11px] text-[#6b6459]">
                          {tpl.category} · {tpl.pageCount}p
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={async () => {
                          await window.brokerPdf?.cloud.deleteTemplate(tpl.id);
                          setTemplates((p) => p.filter((x) => x.id !== tpl.id));
                        }}
                        className="p-1 text-[#6b6459] hover:text-[#8f3d32] cursor-pointer"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        disabled={Boolean(busyId)}
                        onClick={async () => {
                          if (!window.brokerPdf?.cloud) return;
                          setBusyId(tpl.id);
                          try {
                            const res = await window.brokerPdf.cloud.downloadTemplate(tpl.id, tpl.filename);
                            if (res.ok && res.file) await onOpenPdfFile(res.file);
                            else setError(res.error || "Download failed");
                          } finally {
                            setBusyId(null);
                          }
                        }}
                        className="flex-1 h-7 bg-[#ede6d9] hover:bg-[#dfd6c7] border border-[#cfc4b3] text-[#1c1915] text-[11px] font-medium inline-flex items-center justify-center gap-1 cursor-pointer"
                      >
                        <FolderOpen className="w-3 h-3" />
                        <span>Open Tab</span>
                      </button>
                      {hasOpenDocument && (
                        <button
                          type="button"
                          disabled={Boolean(busyId)}
                          onClick={async () => {
                            if (!window.brokerPdf?.cloud) return;
                            setBusyId(`app-${tpl.id}`);
                            try {
                              const res = await window.brokerPdf.cloud.downloadTemplate(tpl.id, tpl.filename);
                              if (res.ok && res.file) await onAppendDisclosureFile(res.file);
                              else setError(res.error || "Append failed");
                            } finally {
                              setBusyId(null);
                            }
                          }}
                          className="flex-1 h-7 bg-[#2f5d50] hover:bg-[#244a3f] text-[#fffaf3] text-[11px] font-medium inline-flex items-center justify-center gap-1 cursor-pointer"
                        >
                          <FilePlus2 className="w-3 h-3" />
                          <span>+ Append PDF</span>
                        </button>
                      )}
                    </div>
                  </div>
                ))
              )}
            </div>
          )}

          {/* CLOUD SYNC & CO-OP LINKS */}
          {tab === "sync" && (
            <div className="space-y-3">
              {hasOpenDocument && (
                <div className="bg-[#f6f1e8] border border-[#cfc4b3] p-3 space-y-2.5">
                  <div className="text-xs font-semibold text-[#0c1f33] truncate">{documentName}</div>
                  {activeFolderName && (
                    <div className="text-[11px] text-[#2f5d50] font-medium truncate">
                      Deal Folder: {activeFolderName}
                    </div>
                  )}
                  <div className="flex flex-wrap gap-1.5">
                    <button
                      type="button"
                      disabled={Boolean(busyId)}
                      onClick={() => void handlePushCurrent(false)}
                      className="flex-1 h-8 px-2.5 bg-[#0c1f33] hover:bg-[#16304a] border border-[#c4a265] text-[#fffaf3] text-xs font-medium inline-flex items-center justify-center gap-1.5 cursor-pointer"
                    >
                      {busyId === "push-doc" ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <CloudUpload className="w-3.5 h-3.5 text-[#c4a265]" />}
                      <span>{syncedDocId ? `Push Rev ${(syncedRevision || 1) + 1}` : "Push to Cloud"}</span>
                    </button>
                    <button
                      type="button"
                      disabled={Boolean(busyId)}
                      onClick={() => void handleSendESign()}
                      className="h-8 px-3 bg-[#2f5d50] hover:bg-[#244a3f] text-[#fffaf3] text-xs font-medium inline-flex items-center gap-1.5 cursor-pointer"
                    >
                      {busyId === "send-esign" ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <FileSignature className="w-3.5 h-3.5" />}
                      <span>Send E-Sign</span>
                    </button>
                  </div>

                  {/* Co-Op Counter Link */}
                  <div className="pt-2 border-t border-[#e5dac8] space-y-1.5">
                    <div className="text-[11px] font-medium text-[#8a652e]">
                      Co-Op Counter-Offer Link (Let Outside Agent Strike Out &amp; Edit)
                    </div>
                    <div className="flex gap-1.5">
                      <input
                        type="text"
                        value={coopNote}
                        onChange={(e) => setCoopNote(e.target.value)}
                        placeholder="Optional note for co-op agent…"
                        className="flex-1 h-7 px-2 bg-[#fffaf3] border border-[#cfc4b3] text-[11px] text-[#1c1915]"
                      />
                      <button
                        type="button"
                        disabled={Boolean(busyId)}
                        onClick={() => void handleCreateCoopLink()}
                        className="h-7 px-2.5 bg-[#c4a265] hover:bg-[#b59050] text-[#0c1f33] text-[11px] font-semibold inline-flex items-center gap-1 cursor-pointer shrink-0"
                      >
                        <Link2 className="w-3 h-3" />
                        <span>Create Link</span>
                      </button>
                    </div>
                    {lastCoopUrl && (
                      <div className="flex items-center justify-between gap-1.5 p-1.5 bg-[#ede6d9] border border-[#cfc4b3] text-[10px] text-[#2f5d50]">
                        <span className="truncate">{lastCoopUrl}</span>
                        <button
                          type="button"
                          onClick={() => {
                            void navigator.clipboard?.writeText(lastCoopUrl);
                            onNotify("Copied link");
                          }}
                          className="p-1 hover:bg-[#dfd6c7] cursor-pointer"
                        >
                          <Copy className="w-3 h-3" />
                        </button>
                      </div>
                    )}
                  </div>
                </div>
              )}

              <div className="space-y-1.5">
                <div className="text-[11px] font-medium text-[#6b6459]">
                  Synced Cross-Device Documents ({docs.length})
                </div>
                {docs.map((doc) => (
                  <div
                    key={doc.id}
                    className="bg-[#f6f1e8] border border-[#cfc4b3] p-2.5 flex items-center justify-between gap-2"
                  >
                    <div className="min-w-0">
                      <div className="text-xs font-medium text-[#0c1f33] truncate">{doc.name}</div>
                      <div className="text-[10px] text-[#6b6459] truncate">
                        Rev {doc.revision} · {doc.sourceDevice}
                        {doc.folderName ? ` · ${doc.folderName}` : ""}
                      </div>
                    </div>
                    <div className="flex items-center gap-1 shrink-0">
                      <button
                        type="button"
                        disabled={Boolean(busyId)}
                        onClick={async () => {
                          if (!window.brokerPdf?.cloud) return;
                          setBusyId(doc.id);
                          try {
                            const res = await window.brokerPdf.cloud.pullSyncedDoc(doc.id, doc.name);
                            if (res.ok && res.file) {
                              await onOpenPdfFile(res.file, {
                                syncedDocId: doc.id,
                                syncedRevision: res.revision || doc.revision,
                                folderName: res.folderName || doc.folderName,
                              });
                            } else setError(res.error || "Pull failed");
                          } finally {
                            setBusyId(null);
                          }
                        }}
                        className="px-2.5 py-1 bg-[#0c1f33] hover:bg-[#16304a] text-[#fffaf3] text-[11px] font-medium cursor-pointer"
                      >
                        Open
                      </button>
                      <button
                        type="button"
                        onClick={async () => {
                          await window.brokerPdf?.cloud.deleteSyncedDoc(doc.id);
                          setDocs((p) => p.filter((x) => x.id !== doc.id));
                        }}
                        className="p-1 text-[#6b6459] hover:text-[#8f3d32] cursor-pointer"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* LIVE E-SIGN ENVELOPES */}
          {tab === "esign" && (
            <div className="space-y-3">
              {hasOpenDocument && (
                <button
                  type="button"
                  disabled={Boolean(busyId)}
                  onClick={() => void handleSendESign()}
                  className="w-full h-9 bg-[#2f5d50] hover:bg-[#244a3f] text-[#fffaf3] text-xs font-semibold flex items-center justify-center gap-2 cursor-pointer"
                >
                  {busyId === "send-esign" ? <Loader2 className="w-4 h-4 animate-spin" /> : <FileSignature className="w-4 h-4" />}
                  <span>Send Active PDF to E-Sign Studio</span>
                </button>
              )}

              {envelopes.map((env) => (
                <div
                  key={env.id}
                  className="bg-[#f6f1e8] border border-[#cfc4b3] p-3 space-y-2"
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className="min-w-0">
                      <div className="text-xs font-semibold text-[#0c1f33] truncate">{env.title}</div>
                      <div className="text-[11px] text-[#6b6459]">
                        Status:{" "}
                        <span
                          className={
                            env.status === "completed"
                              ? "text-[#2f5d50] font-semibold"
                              : env.status === "voided"
                                ? "text-[#8f3d32]"
                                : "text-[#8a652e] font-medium"
                          }
                        >
                          {env.status.toUpperCase()}
                        </span>{" "}
                        · {env.pageCount}p
                      </div>
                    </div>
                    {env.status === "completed" && (
                      <button
                        type="button"
                        disabled={Boolean(busyId)}
                        onClick={async () => {
                          if (!window.brokerPdf?.cloud) return;
                          setBusyId(`dl-${env.id}`);
                          try {
                            const res = await window.brokerPdf.cloud.downloadESignPdf(env.id, env.filename);
                            if (res.ok && res.file) await onOpenPdfFile(res.file);
                            else setError(res.error || "Download failed");
                          } finally {
                            setBusyId(null);
                          }
                        }}
                        className="px-2 py-1 bg-[#2f5d50] hover:bg-[#244a3f] text-[#fffaf3] text-[11px] font-medium inline-flex items-center gap-1 cursor-pointer shrink-0"
                      >
                        <FileCheck2 className="w-3 h-3" />
                        <span>Open Signed</span>
                      </button>
                    )}
                  </div>

                  <div className="space-y-1">
                    {env.signerLinks.map((lnk) => (
                      <div
                        key={lnk.signerId}
                        className="flex items-center justify-between gap-2 text-[11px] bg-[#ede6d9] px-2 py-1"
                      >
                        <div className="truncate text-[#1c1915]">
                          {lnk.name} <span className="text-[#6b6459]">({lnk.role})</span>
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span
                            className={`text-[10px] ${
                              lnk.status === "signed" ? "text-[#2f5d50] font-semibold" : "text-[#6b6459]"
                            }`}
                          >
                            {lnk.status}
                          </span>
                          {env.status !== "voided" && lnk.status !== "signed" && (
                            <button
                              type="button"
                              onClick={() => {
                                void navigator.clipboard?.writeText(lnk.url);
                                onNotify(`Copied signing link for ${lnk.name}`);
                              }}
                              title="Copy unique signer link"
                              className="p-0.5 text-[#0c1f33] hover:text-[#2f5d50] cursor-pointer"
                            >
                              <Copy className="w-3 h-3" />
                            </button>
                          )}
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              ))}
            </div>
          )}

          <div className="pt-2 border-t border-[#cfc4b3] flex items-center justify-between text-[11px] text-[#6b6459]">
            <button
              type="button"
              onClick={() => void window.brokerPdf?.openExternalUrl(status.cloudUrl)}
              className="text-[#0c1f33] font-medium hover:underline cursor-pointer"
            >
              Open Web / Mobile Studio ↗
            </button>
            <button
              type="button"
              onClick={async () => {
                if (!window.brokerPdf?.cloud) return;
                const next = await window.brokerPdf.cloud.signOut();
                onStatusChange(next);
              }}
              className="inline-flex items-center gap-1 hover:text-[#8f3d32] cursor-pointer"
            >
              <LogOut className="w-3 h-3" />
              <span>Disconnect</span>
            </button>
          </div>
        </div>
      )}
    </aside>
  );
};
