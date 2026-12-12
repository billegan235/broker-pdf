import React from "react";
import { Lock, ShieldCheck, X } from "lucide-react";
import { BROKER_SECURITY_SUMMARY } from "../lib/securityCompliance";

interface SecurityComplianceModalProps {
  onClose: () => void;
}

export const SecurityComplianceModal: React.FC<SecurityComplianceModalProps> = ({ onClose }) => {
  return (
    <div className="fixed inset-0 z-50 bg-black/75 backdrop-blur-xs flex items-center justify-center p-4">
      <div className="w-full max-w-2xl max-h-[88vh] flex flex-col rounded-2xl bg-slate-900 border border-slate-700 shadow-2xl overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-800 flex items-center justify-between">
          <div className="flex items-center gap-2 text-sm font-semibold text-slate-100">
            <ShieldCheck className="w-4 h-4 text-emerald-400" />
            <span>{BROKER_SECURITY_SUMMARY.headline}</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg hover:bg-slate-800 text-slate-400 hover:text-slate-200 cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-5 space-y-3.5 text-xs text-slate-300 leading-relaxed">
          <p className="text-slate-300">{BROKER_SECURITY_SUMMARY.subhead}</p>

          <div className="rounded-xl bg-amber-950/35 border border-amber-500/35 p-3 text-[11px] text-amber-200 flex items-start gap-2">
            <Lock className="w-4 h-4 text-amber-400 shrink-0 mt-0.5" />
            <span>{BROKER_SECURITY_SUMMARY.note}</span>
          </div>

          {BROKER_SECURITY_SUMMARY.sections.map((sec) => (
            <div
              key={sec.title}
              className="rounded-xl bg-slate-950 border border-slate-800 p-3.5 space-y-1.5"
            >
              <div className="font-bold text-slate-100">{sec.title}</div>
              <div className="text-[11px] text-emerald-400 font-medium">{sec.summary}</div>
              <ul className="list-disc list-inside space-y-1 text-[11px] text-slate-300 pt-1">
                {sec.details.map((d) => (
                  <li key={d}>{d}</li>
                ))}
              </ul>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};
