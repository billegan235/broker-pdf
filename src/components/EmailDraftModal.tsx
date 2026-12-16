import React, { useState } from "react";
import {
  CheckCircle2,
  ExternalLink,
  Loader2,
  Mail,
  Paperclip,
  Sparkles,
  X,
} from "lucide-react";

export interface EmailDraftInitialValues {
  to?: string[];
  cc?: string[];
  subject?: string;
  body?: string;
  attachCurrentPdf?: boolean;
}

interface EmailDraftModalProps {
  documentName: string;
  totalPages: number;
  aiConfigured: boolean;
  outlookConnected: boolean;
  outlookEmail?: string;
  gmailConnected: boolean;
  gmailEmail?: string;
  initial?: EmailDraftInitialValues | null;
  onBuildPdfBytes: () => Promise<Uint8Array>;
  onOpenAiSettings: () => void;
  onNotify: (msg: string, isError?: boolean) => void;
  onClose: () => void;
}

function parseAddressList(raw: string): string[] {
  return raw
    .split(/[,;\n]+/)
    .map((s) => s.trim())
    .filter(Boolean);
}

export const EmailDraftModal: React.FC<EmailDraftModalProps> = ({
  documentName,
  totalPages,
  aiConfigured,
  outlookConnected,
  outlookEmail,
  gmailConnected,
  gmailEmail,
  initial,
  onBuildPdfBytes,
  onOpenAiSettings,
  onNotify,
  onClose,
}) => {
  const defaultSubject =
    initial?.subject || (documentName ? documentName.replace(/\.pdf$/i, "") : "Brokerage Documents");

  const [toInput, setToInput] = useState((initial?.to || []).join(", "));
  const [ccInput, setCcInput] = useState((initial?.cc || []).join(", "));
  const [subject, setSubject] = useState(defaultSubject);
  const [body, setBody] = useState(
    initial?.body ?? `Hi,\n\nPlease find the attached document (${documentName}).\n\nThank you,`
  );
  const [attachPdf, setAttachPdf] = useState(initial?.attachCurrentPdf ?? true);

  const [aiPrompt, setAiPrompt] = useState("");
  const [aiGenerating, setAiGenerating] = useState(false);
  const [submittingTarget, setSubmittingTarget] = useState<"desktop" | "cloud" | "gmail" | null>(null);
  const [feedback, setFeedback] = useState<{ ok: boolean; text: string } | null>(null);

  const handleAiWrite = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!aiPrompt.trim() || !window.brokerPdf?.outlook) return;
    if (!aiConfigured) {
      onOpenAiSettings();
      onNotify("Add your Gemini API key in AI Settings to draft emails with AI.", true);
      return;
    }

    setAiGenerating(true);
    setFeedback(null);
    try {
      const res = await window.brokerPdf.outlook.draftEmailWithAi({
        instructions: aiPrompt.trim(),
        documentName,
      });
      if (!res.ok) {
        setFeedback({ ok: false, text: res.error || "Could not write email draft." });
        return;
      }
      if (res.to && res.to.length > 0) setToInput(res.to.join(", "));
      if (res.cc && res.cc.length > 0) setCcInput(res.cc.join(", "));
      if (res.subject) setSubject(res.subject);
      if (res.body) setBody(res.body);
      setAiPrompt("");
      setFeedback({ ok: true, text: "Draft written — review below and pop open Gmail or Outlook when ready." });
    } finally {
      setAiGenerating(false);
    }
  };

  const handleCreateDraft = async (target: "desktop" | "cloud" | "gmail") => {
    if (!window.brokerPdf) return;
    setSubmittingTarget(target);
    setFeedback(null);
    try {
      const bytes = attachPdf ? await onBuildPdfBytes() : undefined;
      const payload = {
        to: parseAddressList(toInput),
        cc: parseAddressList(ccInput),
        subject: subject.trim() || defaultSubject,
        body,
        filename: attachPdf ? documentName : undefined,
        bytes,
        target: target === "gmail" ? ("cloud" as const) : target,
      };
      const res =
        target === "gmail"
          ? await window.brokerPdf.gmail.createDraft(payload)
          : await window.brokerPdf.outlook.createDraft(payload);
      if (!res.ok) {
        setFeedback({ ok: false, text: res.error || "Could not open email draft." });
        return;
      }
      onNotify(res.message || "Opened Draft with your PDF attached.");
      onClose();
    } catch (err) {
      setFeedback({
        ok: false,
        text: err instanceof Error ? err.message : "Failed to prepare email attachment.",
      });
    } finally {
      setSubmittingTarget(null);
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-[#0c1f33]/45 backdrop-blur-xs flex items-center justify-center p-4 text-[#1c1915]">
      <div className="w-full max-w-xl border border-[#cfc4b3] bg-[#fffaf3] shadow-2xl overflow-hidden">
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-[#cfc4b3] bg-[#f6f1e8] flex items-center justify-between gap-2">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-8 h-8 bg-[#0c1f33] border border-[#c4a265] flex items-center justify-center shrink-0">
              <Mail className="w-4 h-4 text-[#c4a265]" />
            </div>
            <div className="min-w-0">
              <h2 className="font-egan-display text-sm font-bold text-[#0c1f33]">
                Draft Email With Final PDF
              </h2>
              <p className="text-[11px] text-[#6b6459] truncate">
                Strict Draft-Only &mdash; opens in Gmail or Outlook for your review before sending
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="p-1.5 text-[#6b6459] hover:text-[#1c1915] hover:bg-[#ede6d9] cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 max-h-[80vh] overflow-y-auto">
          {/* AI Writer Strip */}
          <form
            onSubmit={handleAiWrite}
            className="bg-[#f6f1e8] border border-[#c4a265]/70 p-3 space-y-2"
          >
            <div className="flex items-center gap-1.5 text-[11px] font-semibold text-[#0c1f33]">
              <Sparkles className="w-3.5 h-3.5 text-[#a67c3d]" />
              <span>Tell AI What to Say (Optional)</span>
            </div>
            <div className="flex items-center gap-2">
              <input
                type="text"
                value={aiPrompt}
                onChange={(e) => setAiPrompt(e.target.value)}
                placeholder="e.g. Tell Sarah at Title here's the signed addendum, please confirm receipt"
                className="flex-1 min-w-0 h-8 px-2.5 bg-[#fffaf3] border border-[#cfc4b3] text-xs text-[#1c1915] placeholder:text-[#6b6459] focus:outline-none focus:border-[#0c1f33]"
              />
              <button
                type="submit"
                disabled={!aiPrompt.trim() || aiGenerating}
                className="h-8 px-3 bg-[#0c1f33] hover:bg-[#16304a] border border-[#c4a265] disabled:opacity-40 text-[#fffaf3] text-xs font-medium inline-flex items-center gap-1.5 shrink-0 cursor-pointer"
              >
                {aiGenerating ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Sparkles className="w-3.5 h-3.5 text-[#c4a265]" />}
                <span>Write Draft</span>
              </button>
            </div>
          </form>

          {/* Draft Fields */}
          <div className="space-y-3 text-xs">
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-[11px] font-medium text-[#1c1915] mb-1">To</label>
                <input
                  type="text"
                  value={toInput}
                  onChange={(e) => setToInput(e.target.value)}
                  placeholder="name@company.com, other@company.com"
                  className="w-full h-8 px-2.5 bg-[#f6f1e8] border border-[#cfc4b3] text-xs text-[#1c1915] placeholder:text-[#6b6459] focus:outline-none focus:border-[#0c1f33]"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-[#1c1915] mb-1">CC</label>
                <input
                  type="text"
                  value={ccInput}
                  onChange={(e) => setCcInput(e.target.value)}
                  placeholder="Optional CC emails"
                  className="w-full h-8 px-2.5 bg-[#f6f1e8] border border-[#cfc4b3] text-xs text-[#1c1915] placeholder:text-[#6b6459] focus:outline-none focus:border-[#0c1f33]"
                />
              </div>
            </div>

            <div>
              <label className="block text-[11px] font-medium text-[#1c1915] mb-1">Subject</label>
              <input
                type="text"
                value={subject}
                onChange={(e) => setSubject(e.target.value)}
                className="w-full h-8 px-2.5 bg-[#f6f1e8] border border-[#cfc4b3] text-xs text-[#1c1915] focus:outline-none focus:border-[#0c1f33]"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-[#1c1915] mb-1">Message</label>
              <textarea
                rows={5}
                value={body}
                onChange={(e) => setBody(e.target.value)}
                className="w-full p-2.5 bg-[#f6f1e8] border border-[#cfc4b3] text-xs text-[#1c1915] leading-relaxed focus:outline-none focus:border-[#0c1f33] resize-y"
              />
            </div>

            {/* Attachment pill */}
            <label className="flex items-center justify-between gap-2 px-3 py-2 bg-[#f6f1e8] border border-[#cfc4b3] cursor-pointer">
              <div className="flex items-center gap-2 min-w-0">
                <input
                  type="checkbox"
                  checked={attachPdf}
                  onChange={(e) => setAttachPdf(e.target.checked)}
                  className="border-[#cfc4b3] bg-[#fffaf3] accent-[#2f5d50]"
                />
                <Paperclip className="w-3.5 h-3.5 text-[#a67c3d] shrink-0" />
                <span className="font-medium text-[#0c1f33] truncate">{documentName}</span>
                <span className="text-[11px] text-[#6b6459] shrink-0">({totalPages}p)</span>
              </div>
              <span className="text-[10px] text-[#2f5d50] font-semibold shrink-0">
                Final PDF Included
              </span>
            </label>
          </div>

          {feedback && (
            <div
              className={`px-3 py-2 border text-xs flex items-center gap-2 ${
                feedback.ok
                  ? "bg-[#2f5d50]/12 border-[#2f5d50]/40 text-[#2f5d50]"
                  : "bg-[#8f3d32]/12 border-[#8f3d32]/40 text-[#8f3d32]"
              }`}
            >
              {feedback.ok && <CheckCircle2 className="w-4 h-4 text-[#2f5d50] shrink-0" />}
              <span>{feedback.text}</span>
            </div>
          )}

          {/* Action Buttons */}
          <div className="pt-1 flex flex-wrap items-center justify-between gap-2">
            <button
              type="button"
              onClick={onClose}
              className="h-9 px-3.5 bg-[#ede6d9] hover:bg-[#dfd6c7] border border-[#cfc4b3] text-xs font-medium text-[#1c1915] cursor-pointer"
            >
              Cancel
            </button>

            <div className="flex flex-wrap items-center gap-2">
              {gmailConnected && (
                <button
                  type="button"
                  disabled={Boolean(submittingTarget)}
                  onClick={() => void handleCreateDraft("gmail")}
                  title={`Save draft in ${gmailEmail || "Gmail"} & open Drafts`}
                  className="h-9 px-3.5 bg-[#8f3d32] hover:bg-[#732f26] text-xs font-semibold text-[#fffaf3] inline-flex items-center gap-1.5 disabled:opacity-50 cursor-pointer"
                >
                  {submittingTarget === "gmail" ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <ExternalLink className="w-3.5 h-3.5" />
                  )}
                  <span>Save Gmail Draft</span>
                </button>
              )}

              <button
                type="button"
                disabled={Boolean(submittingTarget)}
                onClick={() => void handleCreateDraft("desktop")}
                className="h-9 px-3.5 bg-[#f6f1e8] hover:bg-[#ede6d9] border border-[#cfc4b3] text-xs font-semibold text-[#0c1f33] inline-flex items-center gap-1.5 disabled:opacity-50 cursor-pointer"
              >
                {submittingTarget === "desktop" ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Mail className="w-3.5 h-3.5 text-[#a67c3d]" />
                )}
                <span>Desktop Mail App</span>
              </button>

              {outlookConnected && (
                <button
                  type="button"
                  disabled={Boolean(submittingTarget)}
                  onClick={() => void handleCreateDraft("cloud")}
                  title={`Save draft in ${outlookEmail || "Microsoft 365"} & pop open`}
                  className="h-9 px-3.5 bg-[#0c1f33] hover:bg-[#16304a] border border-[#c4a265] text-xs font-semibold text-[#fffaf3] inline-flex items-center gap-1.5 disabled:opacity-50 cursor-pointer"
                >
                  {submittingTarget === "cloud" ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <ExternalLink className="w-3.5 h-3.5 text-[#c4a265]" />
                  )}
                  <span>Outlook 365 Draft</span>
                </button>
              )}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
