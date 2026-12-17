export interface OpenFileResult {
  name: string;
  path: string;
  bytes: Uint8Array;
  kind?: "pdf" | "image";
  mimeType?: string;
}

export interface PageSourceFileResult {
  name: string;
  path: string;
  kind: "pdf" | "image";
  mimeType: string;
  bytes: Uint8Array;
}

export interface SaveFileResult {
  ok: boolean;
  canceled?: boolean;
  path?: string;
  name?: string;
  error?: string;
}

export interface SavedStamp {
  id: string;
  label: string;
  kind: "signature" | "initials" | "text";
  imageDataUrl?: string;
  text?: string;
  color?: string;
}

export interface RecentFileEntry {
  path: string;
  name: string;
  openedAt: number;
}

export interface UpdateStatus {
  state: "idle" | "checking" | "available" | "downloading" | "downloaded" | "up-to-date" | "error";
  currentVersion: string;
  version?: string;
  percent?: number;
  manualOnly?: boolean;
  downloadUrl?: string;
  message?: string;
}

export interface AiSettings {
  searchFolders: string[];
  enableWebSearch: boolean;
  voiceName: string;
}

export interface AiStatus {
  configured: boolean;
  settings: AiSettings;
  model: string;
  liveModel: string;
}

export type AiAuditIssueType =
  | "missing_signature"
  | "missing_initial"
  | "missing_date"
  | "incomplete_field";

export interface AiAuditFinding {
  pageNumber: number;
  issueType: AiAuditIssueType;
  party: string;
  detail: string;
  confidence: "high" | "medium" | "low";
}

export interface AiAuditResult {
  ok: boolean;
  documentName: string;
  totalPagesAudited: number;
  clean: boolean;
  summary: string;
  findings: AiAuditFinding[];
  error?: string;
}

export interface AiLocalFileMatch {
  path: string;
  name: string;
  folder: string;
  sizeBytes: number;
  modifiedAt: number;
  reason: string;
}

export interface OutlookStatus {
  connected: boolean;
  email?: string;
  displayName?: string;
  tenantId: string;
  clientId: string;
  usingCustomApp: boolean;
}

export interface OutlookAttachmentItem {
  provider?: "outlook" | "gmail";
  messageId: string;
  attachmentId: string;
  name: string;
  contentType: string;
  sizeBytes: number;
  subject: string;
  fromName: string;
  fromEmail: string;
  receivedDateTime: string;
  preview: string;
}

export interface CloudDriveFileItem {
  provider: "gdrive" | "onedrive";
  fileId: string;
  name: string;
  mimeType: string;
  sizeBytes: number;
  modifiedTime: string;
  isGoogleDoc?: boolean;
}

export interface GmailStatus {
  connected: boolean;
  email?: string;
  displayName?: string;
  clientId?: string;
  usingCustomApp?: boolean;
}

export interface OutlookDraftPayload {
  to: string[];
  cc?: string[];
  subject: string;
  body: string;
  filename?: string;
  bytes?: Uint8Array;
  target?: "auto" | "desktop" | "cloud";
}

export interface OutlookDraftResult {
  ok: boolean;
  mode?: "graph" | "gmail" | "desktop-outlook" | "apple-mail" | "folder";
  webLink?: string;
  message?: string;
  error?: string;
}

export interface BrokerDealChecklistItem {
  id: string;
  label: string;
  done: boolean;
}

export interface BrokerDealFolder {
  id: string;
  propertyAddress: string;
  clientNames: string;
  closingDate?: string;
  status: "active" | "under_contract" | "pending_review" | "closed";
  brokerApproved: boolean;
  checklist: BrokerDealChecklistItem[];
  updatedAt: string;
  updatedBy: string;
}

export interface BrokerDisclosureTemplate {
  id: string;
  name: string;
  category: string;
  filename: string;
  pageCount: number;
  sizeBytes: number;
  updatedAt: string;
  updatedBy: string;
}

export interface BrokerSyncedDoc {
  id: string;
  name: string;
  folderName: string;
  revision: number;
  sizeBytes: number;
  pageCount: number;
  updatedAt: string;
  updatedBy: string;
  sourceDevice: string;
  markupsCount: number;
  forESign?: boolean;
}

export interface BrokerESignSignerSummary {
  id: string;
  name: string;
  email: string;
  role: string;
  action?: "needs_to_sign" | "receives_copy";
  status: "pending" | "viewed" | "signed";
  signedAt?: string;
}

export interface BrokerESignEnvelopeSummary {
  id: string;
  title: string;
  filename: string;
  pageCount: number;
  status: "draft" | "sent" | "partially_signed" | "completed" | "voided";
  sequentialSigning: boolean;
  brokerageName: string;
  createdAt: string;
  updatedAt: string;
  completedAt?: string;
  originalSha256: string;
  executedSha256?: string;
  signers: BrokerESignSignerSummary[];
  signerLinks: Array<{
    signerId: string;
    name: string;
    email: string;
    role: string;
    action: "needs_to_sign" | "receives_copy";
    status: "pending" | "viewed" | "signed";
    url: string;
  }>;
}

export interface BrokerCloudStatus {
  connected: boolean;
  cloudUrl: string;
  email?: string;
  name?: string;
  brokerageName?: string;
  googleClientId?: string;
}

export interface AiActionCall {
  id: string;
  name: string;
  args: Record<string, unknown>;
}

export interface AiDealFolderClassificationResult {
  ok: boolean;
  matched?: boolean;
  folderId?: string;
  propertyAddress?: string;
  confidence?: number;
  model?: string;
  skippedReason?: string;
}

export interface AiDocumentContext {
  hasDocument: boolean;
  documentName: string;
  totalPages: number;
  currentPage: number;
  selectedPages: number[];
  folderName?: string;
  openTabNames: string[];
  documentTextPreview?: string;
}

export interface AiCommandMessage {
  role: "user" | "assistant";
  text: string;
}

export interface AiCommandResponse {
  ok: boolean;
  replyText: string;
  actions: AiActionCall[];
  localFiles?: AiLocalFileMatch[];
  outlookAttachments?: OutlookAttachmentItem[];
  gmailAttachments?: OutlookAttachmentItem[];
  error?: string;
}

export type AiLiveEvent =
  | { type: "status"; status: "connecting" | "connected" | "closed" | "error"; message?: string }
  | { type: "audio"; data: string }
  | { type: "input_transcript"; text: string }
  | { type: "output_transcript"; text: string }
  | { type: "interrupted" }
  | { type: "turn_complete" }
  | {
      type: "tool_call";
      calls: AiActionCall[];
      localFiles?: AiLocalFileMatch[];
      outlookAttachments?: OutlookAttachmentItem[];
      gmailAttachments?: OutlookAttachmentItem[];
    }
  | { type: "error"; message: string };

export interface PrintDeviceInfo {
  name: string;
  displayName: string;
  isDefault: boolean;
  description?: string;
}

export type PrintDuplexMode = "simplex" | "long-edge" | "short-edge";

export interface PrintPdfDirectPayload {
  bytes: Uint8Array;
  filename: string;
  printerName?: string;
  copies?: number;
  color?: boolean;
  duplex?: PrintDuplexMode;
  openInSystemViewer?: boolean;
}

export interface PrintWindowOptions {
  silent?: boolean;
  deviceName?: string;
  copies?: number;
  color?: boolean;
  duplex?: PrintDuplexMode;
}

export interface ClipboardPayload {
  text: string;
  imageDataUrl?: string;
  imageWidth?: number;
  imageHeight?: number;
}

export interface BrokerPdfBridge {
  signalRendererReady: () => void;
  readClipboardText: () => Promise<string>;
  readClipboardPayload: () => Promise<ClipboardPayload>;
  writeClipboardText: (text: string) => Promise<void>;
  pasteNative: () => Promise<void>;
  setClipboardContextState: (state: { canCopy: boolean; canCut: boolean }) => void;
  openNewWindow: (initialFile?: OpenFileResult) => Promise<void>;
  closeCurrentWindow: () => void;
  getPathForFile: (file: File) => string;
  openExternalUrl: (url: string) => Promise<void>;
  onExternalFileOpen: (cb: (file: OpenFileResult) => void) => () => void;
  onMenuCommand: (cb: (cmd: string) => void) => () => void;
  openPdfDialog: (multi?: boolean) => Promise<PageSourceFileResult[]>;
  openPageSourceDialog: (multi?: boolean) => Promise<PageSourceFileResult[]>;
  convertFileBytes: (
    name: string,
    bytes: Uint8Array
  ) => Promise<{ ok: boolean; file?: PageSourceFileResult; error?: string }>;
  readFilePath: (filePath: string) => Promise<PageSourceFileResult | null>;
  savePdf: (filePath: string | null, bytes: Uint8Array, suggestedName?: string) => Promise<SaveFileResult>;
  savePdfAs: (bytes: Uint8Array, suggestedName?: string) => Promise<SaveFileResult>;
  saveMultiplePdfs: (
    files: Array<{ name: string; bytes: Uint8Array }>
  ) => Promise<{ ok: boolean; canceled?: boolean; folderPath?: string; count?: number; error?: string }>;
  emailPdf: (filename: string, bytes: Uint8Array) => Promise<{ ok: boolean; error?: string }>;
  getPrinters: () => Promise<{
    ok: boolean;
    platform: string;
    printers: PrintDeviceInfo[];
    error?: string;
  }>;
  printPdfDirect: (payload: PrintPdfDirectPayload) => Promise<{
    ok: boolean;
    fallbackToWindowPrint?: boolean;
    message?: string;
    error?: string;
  }>;
  printWindow: (options?: PrintWindowOptions) => Promise<{
    ok: boolean;
    canceled?: boolean;
    error?: string;
  }>;
  loadStamps: () => Promise<SavedStamp[]>;
  saveStamps: (stamps: SavedStamp[]) => Promise<boolean>;
  recents: {
    list: () => Promise<RecentFileEntry[]>;
    add: (filePath: string, name?: string) => Promise<RecentFileEntry[]>;
    open: (filePath: string) => Promise<{
      ok: boolean;
      missing?: boolean;
      file?: PageSourceFileResult;
      error?: string;
    }>;
    clear: () => Promise<boolean>;
    onUpdated: (cb: (entries: RecentFileEntry[]) => void) => () => void;
  };
  updater: {
    getStatus: () => Promise<UpdateStatus>;
    checkForUpdates: (manual?: boolean) => Promise<UpdateStatus>;
    downloadUpdate: () => Promise<void>;
    installUpdate: () => Promise<void>;
    openReleasesPage: () => Promise<void>;
    onStatus: (cb: (status: UpdateStatus) => void) => () => void;
  };
  ai: {
    getStatus: () => Promise<AiStatus>;
    saveSettings: (payload: {
      apiKey?: string;
      settings: AiSettings;
    }) => Promise<{ ok: boolean; status?: AiStatus; error?: string }>;
    clearApiKey: () => Promise<{ ok: boolean; status: AiStatus }>;
    pickSearchFolder: () => Promise<string | null>;
    testConnection: (candidateApiKey?: string) => Promise<{
      ok: boolean;
      model?: string;
      error?: string;
    }>;
    runSignatureAudit: (payload: {
      bytes: Uint8Array;
      documentName: string;
      totalPages: number;
      thorough?: boolean;
    }) => Promise<AiAuditResult>;
    runCommand: (payload: {
      prompt: string;
      history: AiCommandMessage[];
      docContext: AiDocumentContext;
      pdfBytes?: Uint8Array;
    }) => Promise<AiCommandResponse>;
    analyzeDocument: (payload: {
      bytes: Uint8Array;
      documentName: string;
      totalPages: number;
      currentPage: number;
      question: string;
      pageNumbers?: number[];
    }) => Promise<{ ok: boolean; answer?: string; error?: string }>;
    classifyDealFolder: (payload: {
      documentName: string;
      textPreview?: string;
      pdfBytes?: Uint8Array;
      folders: BrokerDealFolder[];
    }) => Promise<AiDealFolderClassificationResult>;
    searchLocalFiles: (query: string) => Promise<{
      ok: boolean;
      matches: AiLocalFileMatch[];
      error?: string;
    }>;
    checkMicPermission: () => Promise<{
      ok: boolean;
      status: string;
      error?: string;
    }>;
    liveStart: (docContext: AiDocumentContext) => Promise<{ ok: boolean; error?: string }>;
    liveSendAudio: (base64Pcm16k: string) => void;
    liveSendText: (text: string) => void;
    liveSendToolResults: (
      results: Array<{ id: string; name: string; response: Record<string, unknown> }>
    ) => void;
    liveStop: () => Promise<void>;
    onLiveEvent: (cb: (event: AiLiveEvent) => void) => () => void;
  };
  outlook: {
    getStatus: () => Promise<OutlookStatus>;
    signIn: (overrides?: {
      tenantId?: string;
      clientId?: string;
    }) => Promise<{ ok: boolean; status?: OutlookStatus; error?: string; setupHint?: string }>;
    signOut: () => Promise<OutlookStatus>;
    searchAttachments: (query: string) => Promise<{
      ok: boolean;
      items: OutlookAttachmentItem[];
      error?: string;
    }>;
    downloadAttachment: (
      messageId: string,
      attachmentId: string,
      filename: string
    ) => Promise<{ ok: boolean; file?: PageSourceFileResult; error?: string }>;
    searchOneDrive: (query: string) => Promise<{
      ok: boolean;
      items: CloudDriveFileItem[];
      error?: string;
    }>;
    downloadOneDriveFile: (
      fileId: string,
      filename: string
    ) => Promise<{ ok: boolean; file?: PageSourceFileResult; error?: string }>;
    createDraft: (payload: OutlookDraftPayload) => Promise<OutlookDraftResult>;
    draftEmailWithAi: (payload: {
      instructions: string;
      documentName?: string;
      currentSummary?: string;
    }) => Promise<{
      ok: boolean;
      to?: string[];
      cc?: string[];
      subject?: string;
      body?: string;
      error?: string;
    }>;
  };
  gmail: {
    getStatus: () => Promise<GmailStatus>;
    signIn: (overrides?: {
      clientId?: string;
      clientSecret?: string;
    }) => Promise<{ ok: boolean; status?: GmailStatus; error?: string; setupHint?: string }>;
    signOut: () => Promise<GmailStatus>;
    searchAttachments: (query: string) => Promise<{
      ok: boolean;
      items: OutlookAttachmentItem[];
      error?: string;
    }>;
    downloadAttachment: (
      messageId: string,
      attachmentId: string,
      filename: string
    ) => Promise<{ ok: boolean; file?: PageSourceFileResult; error?: string }>;
    searchDrive: (query: string) => Promise<{
      ok: boolean;
      items: CloudDriveFileItem[];
      error?: string;
    }>;
    downloadDriveFile: (
      fileId: string,
      filename: string,
      isGoogleDoc?: boolean
    ) => Promise<{ ok: boolean; file?: PageSourceFileResult; error?: string }>;
    createDraft: (payload: OutlookDraftPayload) => Promise<OutlookDraftResult>;
  };
  cloud: {
    getStatus: () => Promise<BrokerCloudStatus>;
    setCloudUrl: (url: string) => Promise<BrokerCloudStatus>;
    signInPasscode: (payload: {
      email: string;
      passcode: string;
      cloudUrl?: string;
    }) => Promise<{ ok: boolean; status?: BrokerCloudStatus; error?: string }>;
    signOut: () => Promise<BrokerCloudStatus>;
    listFolders: () => Promise<{ ok: boolean; folders: BrokerDealFolder[]; error?: string }>;
    saveFolder: (folder: Partial<BrokerDealFolder>) => Promise<{
      ok: boolean;
      folder?: BrokerDealFolder;
      error?: string;
    }>;
    deleteFolder: (id: string) => Promise<{ ok: boolean; error?: string }>;
    listTemplates: () => Promise<{
      ok: boolean;
      templates: BrokerDisclosureTemplate[];
      error?: string;
    }>;
    uploadTemplate: (payload: {
      name: string;
      category: string;
      filename: string;
      bytes: Uint8Array;
    }) => Promise<{ ok: boolean; template?: BrokerDisclosureTemplate; error?: string }>;
    downloadTemplate: (id: string, filename: string) => Promise<{
      ok: boolean;
      file?: PageSourceFileResult;
      error?: string;
    }>;
    deleteTemplate: (id: string) => Promise<{ ok: boolean; error?: string }>;
    listSyncedDocs: () => Promise<{ ok: boolean; docs: BrokerSyncedDoc[]; error?: string }>;
    pushSyncedDoc: (payload: {
      id?: string | null;
      name: string;
      folderName?: string | null;
      expectedRevision?: number | null;
      bytes: Uint8Array;
      forESign?: boolean;
    }) => Promise<{
      ok: boolean;
      conflict?: boolean;
      doc?: BrokerSyncedDoc;
      error?: string;
    }>;
    pullSyncedDoc: (id: string, filename: string) => Promise<{
      ok: boolean;
      file?: PageSourceFileResult;
      revision?: number;
      folderName?: string;
      error?: string;
    }>;
    deleteSyncedDoc: (id: string) => Promise<{ ok: boolean; error?: string }>;
    createCollabLink: (payload: {
      name: string;
      folderName?: string | null;
      note?: string;
      bytes: Uint8Array;
    }) => Promise<{ ok: boolean; url?: string; error?: string }>;
    openInESignStudio: (payload: {
      name: string;
      folderName?: string | null;
      bytes: Uint8Array;
    }) => Promise<{ ok: boolean; url?: string; error?: string }>;
    listESignEnvelopes: () => Promise<{
      ok: boolean;
      envelopes: BrokerESignEnvelopeSummary[];
      error?: string;
    }>;
    downloadESignPdf: (id: string, filename: string) => Promise<{
      ok: boolean;
      file?: PageSourceFileResult;
      error?: string;
    }>;
    voidESignEnvelope: (id: string) => Promise<{ ok: boolean; error?: string }>;
    getProfile: () => Promise<{
      ok: boolean;
      snippets?: Array<{ id: string; label: string; text: string; category?: string }>;
      brokerageName?: string;
      error?: string;
    }>;
    saveProfile: (payload: {
      snippets?: Array<{ id: string; label: string; text: string; category?: string }>;
      brokerageName?: string;
    }) => Promise<{ ok: boolean; error?: string }>;
  };
}
