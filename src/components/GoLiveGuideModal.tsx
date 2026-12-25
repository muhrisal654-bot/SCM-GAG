import React, { useState } from 'react';
import { BookOpen, Download, X } from 'lucide-react';
import { GO_LIVE_GUIDE_SECTIONS, generateGoLiveGuidePdf } from '../utils/goLivePdf';

interface GoLiveGuideModalProps {
  open: boolean;
  onClose: () => void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

export const GoLiveGuideModal: React.FC<GoLiveGuideModalProps> = ({ open, onClose, showToast }) => {
  const [activeNo, setActiveNo] = useState(GO_LIVE_GUIDE_SECTIONS[0].no);

  if (!open) return null;

  const active = GO_LIVE_GUIDE_SECTIONS.find((s) => s.no === activeNo) || GO_LIVE_GUIDE_SECTIONS[0];

  const handleDownload = () => {
    try {
      generateGoLiveGuidePdf();
      showToast('PDF Panduan Go-Live SCM Site GAG berhasil diunduh!', 'success');
    } catch (err) {
      showToast(err instanceof Error ? `Gagal membuat PDF: ${err.message}` : 'Gagal membuat PDF.', 'error');
    }
  };

  return (
    <div className="fixed inset-0 z-[100] bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-3 sm:p-6">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-5xl max-h-[88vh] flex flex-col overflow-hidden shadow-xl">
        {/* Header */}
        <div className="bg-[#0f2d4a] text-white px-5 py-4 flex items-center justify-between gap-3 shrink-0">
          <div className="flex items-center gap-3 min-w-0">
            <BookOpen className="w-5 h-5 text-sky-300 shrink-0" />
            <div className="min-w-0">
              <h2 className="text-sm sm:text-base font-extrabold truncate">
                Panduan Go-Live &amp; Tutorial Semua Sistem SCM Site GAG
              </h2>
              <p className="text-[11px] text-sky-200 truncate">
                11 Bab lengkap mencakup aturan SOH Oracle, rumus Excel Lubricant (GST01), Fuel (GCT/GFT), &amp; Checklist Go-Live
              </p>
            </div>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleDownload}
              className="inline-flex items-center gap-1.5 min-h-[36px] px-3.5 rounded-lg bg-[#0b6bcb] hover:bg-sky-500 text-white text-xs font-bold whitespace-nowrap transition"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Download PDF</span>
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-2 rounded-lg hover:bg-white/10 text-white transition"
              aria-label="Tutup panduan"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Body */}
        <div className="flex flex-col md:flex-row flex-1 min-h-0">
          {/* Chapter List */}
          <nav className="md:w-72 border-b md:border-b-0 md:border-r border-slate-200 bg-slate-50 overflow-y-auto p-2.5 space-y-1 shrink-0 max-h-44 md:max-h-none">
            {GO_LIVE_GUIDE_SECTIONS.map((sec) => (
              <button
                key={sec.no}
                type="button"
                onClick={() => setActiveNo(sec.no)}
                className={`w-full text-left px-3 py-2 rounded-lg text-xs transition flex items-start gap-2.5 ${
                  activeNo === sec.no
                    ? 'bg-white text-[#0f2d4a] font-bold shadow-xs border border-slate-200'
                    : 'text-slate-600 hover:bg-white/70 hover:text-slate-900'
                }`}
              >
                <span className="font-mono text-[11px] font-bold text-[#0b6bcb] shrink-0 mt-0.5">{sec.no}</span>
                <span className="leading-snug">{sec.title}</span>
              </button>
            ))}
          </nav>

          {/* Active Chapter Detail */}
          <div className="flex-1 overflow-y-auto p-5 sm:p-6 space-y-4">
            <div>
              <div className="text-xs font-mono font-bold text-[#0b6bcb]">BAB {active.no}</div>
              <h3 className="text-lg font-extrabold text-slate-900 mt-0.5">{active.title}</h3>
              <p className="text-sm text-slate-600 mt-1.5 leading-relaxed">{active.summary}</p>
            </div>

            <div className="space-y-2 pt-1">
              <div className="text-xs font-bold uppercase tracking-wide text-slate-500">Langkah &amp; Penjelasan</div>
              <ol className="space-y-2 text-sm text-slate-800">
                {active.steps.map((st, idx) => (
                  <li key={idx} className="flex items-start gap-2.5 leading-relaxed">
                    <span className="font-mono text-xs font-bold text-slate-400 mt-1 shrink-0">{idx + 1}.</span>
                    <span>{st}</span>
                  </li>
                ))}
              </ol>
            </div>

            {active.formulas && active.formulas.length > 0 && (
              <div className="pt-2 space-y-2">
                <div className="text-xs font-bold uppercase tracking-wide text-slate-500">Rumus Sistem &amp; Excel</div>
                <div className="overflow-x-auto border border-slate-200 rounded-lg">
                  <table className="w-full border-collapse text-xs">
                    <thead className="bg-slate-100 text-slate-700">
                      <tr>
                        <th className="py-2 px-3 text-left font-bold">Parameter</th>
                        <th className="py-2 px-3 text-left font-bold">Rumus</th>
                        <th className="py-2 px-3 text-left font-bold">Keterangan</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {active.formulas.map((f) => (
                        <tr key={f.name}>
                          <td className="py-2 px-3 font-bold text-[#0f2d4a]">{f.name}</td>
                          <td className="py-2 px-3 font-mono text-slate-800">{f.formula}</td>
                          <td className="py-2 px-3 text-slate-600">{f.note}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
