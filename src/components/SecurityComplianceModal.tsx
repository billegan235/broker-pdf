import React from "react";
import { Lock, ShieldCheck, X } from "lucide-react";
import { BROKER_SECURITY_SUMMARY } from "../lib/securityCompliance";

interface SecurityComplianceModalProps {
  onClose: () => void;
}

export const SecurityComplianceModal: React.FC<SecurityComplianceModalProps> = ({ onClose }) => {
  return (
    <div className="fixed inset-0 z-50 bg-[#0c1f33]/45 backdrop-blur-xs flex items-center justify-center p-4 text-[#1c1915]">
      <div className="w-full max-w-2xl max-h-[88vh] flex flex-col bg-[#fffaf3] border border-[#cfc4b3] shadow-2xl overflow-hidden">
        <div className="px-5 py-3.5 border-b border-[#cfc4b3] bg-[#f6f1e8] flex items-center justify-between">
          <div className="flex items-center gap-2 font-egan-display text-sm font-bold text-[#0c1f33]">
            <ShieldCheck className="w-4 h-4 text-[#2f5d50]" />
            <span>{BROKER_SECURITY_SUMMARY.headline}</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 hover:bg-[#ede6d9] text-[#6b6459] hover:text-[#1c1915] cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-5 space-y-3.5 text-xs text-[#1c1915] leading-relaxed">
          <p className="text-[#6b6459]">{BROKER_SECURITY_SUMMARY.subhead}</p>

          <div className="bg-[#f6f1e8] border border-[#c4a265] p-3 text-[11px] text-[#0c1f33] flex items-start gap-2">
            <Lock className="w-4 h-4 text-[#a67c3d] shrink-0 mt-0.5" />
            <span>{BROKER_SECURITY_SUMMARY.note}</span>
          </div>

          {BROKER_SECURITY_SUMMARY.sections.map((sec) => (
            <div
              key={sec.title}
              className="bg-[#f6f1e8] border border-[#cfc4b3] p-3.5 space-y-1.5"
            >
              <div className="font-bold text-[#0c1f33]">{sec.title}</div>
              <div className="text-[11px] text-[#2f5d50] font-semibold">{sec.summary}</div>
              <ul className="list-disc list-inside space-y-1 text-[11px] text-[#1c1915] pt-1">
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
