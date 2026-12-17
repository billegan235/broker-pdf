import { contextBridge, ipcRenderer, webUtils } from "electron";
import type {
  AiCommandMessage,
  AiDocumentContext,
  AiLiveEvent,
  AiSettings,
  BrokerDealFolder,
  BrokerPdfBridge,
  OpenFileResult,
  OutlookDraftPayload,
  PrintPdfDirectPayload,
  PrintWindowOptions,
  RecentFileEntry,
  SavedStamp,
  UpdateStatus,
} from "./types";

const bridge: BrokerPdfBridge = {
  signalRendererReady: () => {
    ipcRenderer.send("app:renderer-ready");
  },

  readClipboardText: () => ipcRenderer.invoke("clipboard:read-text"),

  readClipboardPayload: () => ipcRenderer.invoke("clipboard:read-payload"),

  writeClipboardText: (text: string) => ipcRenderer.invoke("clipboard:write-text", text),

  pasteNative: () => ipcRenderer.invoke("clipboard:paste-native"),

  setClipboardContextState: (state: { canCopy: boolean; canCut: boolean }) => {
    ipcRenderer.send("clipboard:set-context-state", state);
  },

  openNewWindow: (initialFile?: OpenFileResult) => ipcRenderer.invoke("window:open-new", initialFile),

  closeCurrentWindow: () => {
    ipcRenderer.send("window:close-current");
  },

  getPathForFile: (file: File) => {
    try {
      return webUtils.getPathForFile(file) || "";
    } catch {
      return "";
    }
  },

  openExternalUrl: (url: string) => ipcRenderer.invoke("window:open-external-url", url),

  onExternalFileOpen: (cb: (file: OpenFileResult) => void) => {
    const handler = (_event: Electron.IpcRendererEvent, file: OpenFileResult) => cb(file);
    ipcRenderer.on("file:opened-external", handler);
    return () => ipcRenderer.removeListener("file:opened-external", handler);
  },

  onMenuCommand: (cb: (cmd: string) => void) => {
    const handler = (_event: Electron.IpcRendererEvent, cmd: string) => cb(cmd);
    ipcRenderer.on("menu:command", handler);
    return () => ipcRenderer.removeListener("menu:command", handler);
  },

  openPdfDialog: (multi = false) => ipcRenderer.invoke("file:open-dialog", multi),

  openPageSourceDialog: (multi = false) => ipcRenderer.invoke("file:open-page-source-dialog", multi),

  convertFileBytes: (name: string, bytes: Uint8Array) =>
    ipcRenderer.invoke("file:convert-bytes", { name, bytes }),

  readFilePath: (filePath: string) => ipcRenderer.invoke("file:read-path", filePath),

  savePdf: (filePath: string | null, bytes: Uint8Array, suggestedName?: string) =>
    ipcRenderer.invoke("file:save", { filePath, bytes, suggestedName }),

  savePdfAs: (bytes: Uint8Array, suggestedName?: string) =>
    ipcRenderer.invoke("file:save-as", { bytes, suggestedName }),

  saveMultiplePdfs: (files: Array<{ name: string; bytes: Uint8Array }>) =>
    ipcRenderer.invoke("file:save-multiple", files),

  emailPdf: (filename: string, bytes: Uint8Array) =>
    ipcRenderer.invoke("file:email-pdf", { filename, bytes }),

  getPrinters: () => ipcRenderer.invoke("print:get-printers"),

  printPdfDirect: (payload: PrintPdfDirectPayload) => ipcRenderer.invoke("print:pdf-direct", payload),

  printWindow: (options?: PrintWindowOptions) => ipcRenderer.invoke("window:print", options),

  loadStamps: () => ipcRenderer.invoke("stamps:load"),

  saveStamps: (stamps: SavedStamp[]) => ipcRenderer.invoke("stamps:save", stamps),

  recents: {
    list: () => ipcRenderer.invoke("recents:list"),
    add: (filePath: string, name?: string) =>
      ipcRenderer.invoke("recents:add", { filePath, name }),
    open: (filePath: string) => ipcRenderer.invoke("recents:open", filePath),
    clear: () => ipcRenderer.invoke("recents:clear"),
    onUpdated: (cb: (entries: RecentFileEntry[]) => void) => {
      const handler = (_event: Electron.IpcRendererEvent, entries: RecentFileEntry[]) =>
        cb(entries);
      ipcRenderer.on("recents:updated", handler);
      return () => ipcRenderer.removeListener("recents:updated", handler);
    },
  },

  updater: {
    getStatus: () => ipcRenderer.invoke("updater:get-status"),
    checkForUpdates: (manual = true) => ipcRenderer.invoke("updater:check", manual),
    downloadUpdate: () => ipcRenderer.invoke("updater:download"),
    installUpdate: () => ipcRenderer.invoke("updater:install"),
    openReleasesPage: () => ipcRenderer.invoke("updater:open-releases"),
    onStatus: (cb: (status: UpdateStatus) => void) => {
      const handler = (_event: Electron.IpcRendererEvent, status: UpdateStatus) => cb(status);
      ipcRenderer.on("updater:status", handler);
      return () => ipcRenderer.removeListener("updater:status", handler);
    },
  },

  ai: {
    getStatus: () => ipcRenderer.invoke("ai:get-status"),
    saveSettings: (payload: { apiKey?: string; settings: AiSettings }) =>
      ipcRenderer.invoke("ai:save-settings", payload),
    clearApiKey: () => ipcRenderer.invoke("ai:clear-api-key"),
    pickSearchFolder: () => ipcRenderer.invoke("ai:pick-search-folder"),
    testConnection: (candidateApiKey?: string) =>
      ipcRenderer.invoke("ai:test-connection", candidateApiKey),
    runSignatureAudit: (payload: {
      bytes: Uint8Array;
      documentName: string;
      totalPages: number;
      thorough?: boolean;
    }) => ipcRenderer.invoke("ai:run-signature-audit", payload),
    runCommand: (payload: {
      prompt: string;
      history: AiCommandMessage[];
      docContext: AiDocumentContext;
      pdfBytes?: Uint8Array;
    }) => ipcRenderer.invoke("ai:run-command", payload),
    analyzeDocument: (payload: {
      bytes: Uint8Array;
      documentName: string;
      totalPages: number;
      currentPage: number;
      question: string;
      pageNumbers?: number[];
    }) => ipcRenderer.invoke("ai:analyze-document", payload),
    classifyDealFolder: (payload: {
      documentName: string;
      textPreview?: string;
      pdfBytes?: Uint8Array;
      folders: BrokerDealFolder[];
    }) => ipcRenderer.invoke("ai:classify-deal-folder", payload),
    searchLocalFiles: (query: string) => ipcRenderer.invoke("ai:search-local-files", query),
    checkMicPermission: () => ipcRenderer.invoke("ai:check-mic-permission"),
    liveStart: (docContext: AiDocumentContext) => ipcRenderer.invoke("ai:live-start", docContext),
    liveSendAudio: (base64Pcm16k: string) => ipcRenderer.send("ai:live-audio", base64Pcm16k),
    liveSendText: (text: string) => ipcRenderer.send("ai:live-text", text),
    liveSendToolResults: (
      results: Array<{ id: string; name: string; response: Record<string, unknown> }>
    ) => ipcRenderer.send("ai:live-tool-results", results),
    liveStop: () => ipcRenderer.invoke("ai:live-stop"),
    onLiveEvent: (cb: (event: AiLiveEvent) => void) => {
      const handler = (_event: Electron.IpcRendererEvent, eventPayload: AiLiveEvent) =>
        cb(eventPayload);
      ipcRenderer.on("ai:live-event", handler);
      return () => ipcRenderer.removeListener("ai:live-event", handler);
    },
  },

  outlook: {
    getStatus: () => ipcRenderer.invoke("outlook:get-status"),
    signIn: (overrides?: { tenantId?: string; clientId?: string }) =>
      ipcRenderer.invoke("outlook:sign-in", overrides),
    signOut: () => ipcRenderer.invoke("outlook:sign-out"),
    searchAttachments: (query: string) => ipcRenderer.invoke("outlook:search-attachments", query),
    downloadAttachment: (messageId: string, attachmentId: string, filename: string) =>
      ipcRenderer.invoke("outlook:download-attachment", { messageId, attachmentId, filename }),
    searchOneDrive: (query: string) => ipcRenderer.invoke("outlook:search-onedrive", query),
    downloadOneDriveFile: (fileId: string, filename: string) =>
      ipcRenderer.invoke("outlook:download-onedrive", { fileId, filename }),
    createDraft: (payload: OutlookDraftPayload) =>
      ipcRenderer.invoke("outlook:create-draft", payload),
    draftEmailWithAi: (payload: {
      instructions: string;
      documentName?: string;
      currentSummary?: string;
    }) => ipcRenderer.invoke("outlook:draft-with-ai", payload),
  },

  gmail: {
    getStatus: () => ipcRenderer.invoke("gmail:get-status"),
    signIn: (overrides?: { clientId?: string; clientSecret?: string }) =>
      ipcRenderer.invoke("gmail:sign-in", overrides),
    signOut: () => ipcRenderer.invoke("gmail:sign-out"),
    searchAttachments: (query: string) => ipcRenderer.invoke("gmail:search-attachments", query),
    downloadAttachment: (messageId: string, attachmentId: string, filename: string) =>
      ipcRenderer.invoke("gmail:download-attachment", { messageId, attachmentId, filename }),
    searchDrive: (query: string) => ipcRenderer.invoke("gmail:search-drive", query),
    downloadDriveFile: (fileId: string, filename: string, isGoogleDoc?: boolean) =>
      ipcRenderer.invoke("gmail:download-drive", { fileId, filename, isGoogleDoc }),
    createDraft: (payload: OutlookDraftPayload) => ipcRenderer.invoke("gmail:create-draft", payload),
  },

  cloud: {
    getStatus: () => ipcRenderer.invoke("cloud:get-status"),
    setCloudUrl: (url: string) => ipcRenderer.invoke("cloud:set-url", url),
    signInPasscode: (payload: { email: string; passcode: string; cloudUrl?: string }) =>
      ipcRenderer.invoke("cloud:sign-in-passcode", payload),
    signOut: () => ipcRenderer.invoke("cloud:sign-out"),
    listFolders: () => ipcRenderer.invoke("cloud:list-folders"),
    saveFolder: (folder: Partial<BrokerDealFolder>) => ipcRenderer.invoke("cloud:save-folder", folder),
    deleteFolder: (id: string) => ipcRenderer.invoke("cloud:delete-folder", id),
    listTemplates: () => ipcRenderer.invoke("cloud:list-templates"),
    uploadTemplate: (payload: {
      name: string;
      category: string;
      filename: string;
      bytes: Uint8Array;
    }) => ipcRenderer.invoke("cloud:upload-template", payload),
    downloadTemplate: (id: string, filename: string) =>
      ipcRenderer.invoke("cloud:download-template", { id, filename }),
    deleteTemplate: (id: string) => ipcRenderer.invoke("cloud:delete-template", id),
    listSyncedDocs: () => ipcRenderer.invoke("cloud:list-docs"),
    pushSyncedDoc: (payload: {
      id?: string | null;
      name: string;
      folderName?: string | null;
      expectedRevision?: number | null;
      bytes: Uint8Array;
      forESign?: boolean;
    }) => ipcRenderer.invoke("cloud:push-doc", payload),
    pullSyncedDoc: (id: string, filename: string) =>
      ipcRenderer.invoke("cloud:pull-doc", { id, filename }),
    deleteSyncedDoc: (id: string) => ipcRenderer.invoke("cloud:delete-doc", id),
    createCollabLink: (payload: {
      name: string;
      folderName?: string | null;
      note?: string;
      bytes: Uint8Array;
    }) => ipcRenderer.invoke("cloud:create-collab-link", payload),
    openInESignStudio: (payload: {
      name: string;
      folderName?: string | null;
      bytes: Uint8Array;
    }) => ipcRenderer.invoke("cloud:open-esign-studio", payload),
    listESignEnvelopes: () => ipcRenderer.invoke("cloud:list-esign-envelopes"),
    downloadESignPdf: (id: string, filename: string) =>
      ipcRenderer.invoke("cloud:download-esign-pdf", { id, filename }),
    voidESignEnvelope: (id: string) => ipcRenderer.invoke("cloud:void-esign-envelope", id),
    getProfile: () => ipcRenderer.invoke("cloud:get-profile"),
    saveProfile: (payload: {
      snippets?: Array<{ id: string; label: string; text: string; category?: string }>;
      brokerageName?: string;
    }) => ipcRenderer.invoke("cloud:save-profile", payload),
  },
};

contextBridge.exposeInMainWorld("brokerPdf", bridge);
