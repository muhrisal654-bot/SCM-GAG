import React, { useMemo, useState } from 'react';
import { Calendar, Presentation, X } from 'lucide-react';
import type { AppState, UserAccount } from '../types/warehouse';
import { exportWarehousePresentationPptx, type PptExportOptions } from '../utils/pptExport';

interface PptExportModalProps {
  open: boolean;
  onClose: () => void;
  appState: AppState;
  currentUser: UserAccount | null;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

function getWeekBounds(anchorDate: string): { start: string; end: string } {
  const clean = /^\d{4}-\d{2}-\d{2}$/.test(anchorDate) ? anchorDate : new Date().toISOString().slice(0, 10);
  const [y, m, d] = clean.split('-').map((n) => parseInt(n, 10));
  const dt = new Date(Date.UTC(y, m - 1, d));
  const day = dt.getUTCDay();
  const diffToMon = day === 0 ? -6 : 1 - day;
  const mon = new Date(dt);
  mon.setUTCDate(dt.getUTCDate() + diffToMon);
  const sun = new Date(mon);
  sun.setUTCDate(mon.getUTCDate() + 6);
  return {
    start: mon.toISOString().slice(0, 10),
    end: sun.toISOString().slice(0, 10),
  };
}

function getMonthBounds(ym: string): { start: string; end: string; label: string } {
  const clean = /^\d{4}-\d{2}$/.test(ym) ? ym : new Date().toISOString().slice(0, 7);
  const [y, m] = clean.split('-').map((n) => parseInt(n, 10));
  const lastDay = new Date(Date.UTC(y, m, 0)).getUTCDate();
  const monthNames = [
    'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
    'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember',
  ];
  return {
    start: `${clean}-01`,
    end: `${clean}-${String(lastDay).padStart(2, '0')}`,
    label: `Bulanan (${monthNames[Math.max(0, Math.min(11, m - 1))]} ${y})`,
  };
}

export const PptExportModal: React.FC<PptExportModalProps> = ({
  open,
  onClose,
  appState,
  currentUser,
  showToast,
}) => {
  const defaultDate = appState.sohSyncDate && /^\d{4}-\d{2}-\d{2}$/.test(appState.sohSyncDate)
    ? appState.sohSyncDate
    : new Date().toISOString().slice(0, 10);

  const [mode, setMode] = useState<'ALL' | 'CUSTOM' | 'WEEKLY' | 'MONTHLY'>('ALL');
  const [customStart, setCustomStart] = useState<string>(() => `${defaultDate.slice(0, 7)}-01`);
  const [customEnd, setCustomEnd] = useState<string>(defaultDate);
  const [weekAnchor, setWeekAnchor] = useState<string>(defaultDate);
  const [monthValue, setMonthValue] = useState<string>(defaultDate.slice(0, 7));
  const [busy, setBusy] = useState(false);

  const previewInfo = useMemo<PptExportOptions>(() => {
    if (mode === 'ALL') {
      return { mode: 'ALL', label: 'Semua Periode Data' };
    }
    if (mode === 'WEEKLY') {
      const b = getWeekBounds(weekAnchor);
      return {
        mode: 'WEEKLY',
        startDate: b.start,
        endDate: b.end,
        label: `Mingguan (${b.start} s/d ${b.end})`,
      };
    }
    if (mode === 'MONTHLY') {
      const b = getMonthBounds(monthValue);
      return {
        mode: 'MONTHLY',
        startDate: b.start,
        endDate: b.end,
        label: b.label,
      };
    }
    const start = customStart <= customEnd ? customStart : customEnd;
    const end = customStart <= customEnd ? customEnd : customStart;
    return {
      mode: 'CUSTOM',
      startDate: start,
      endDate: end,
      label: `Rentang Tanggal (${start} s/d ${end})`,
    };
  }, [mode, customStart, customEnd, weekAnchor, monthValue]);

  if (!open) return null;

  const handleExport = async () => {
    setBusy(true);
    try {
      const fileName = await exportWarehousePresentationPptx(appState, currentUser, previewInfo);
      showToast(`Presentasi PowerPoint (${fileName}) berhasil diunduh!`, 'success');
      onClose();
    } catch (err) {
      showToast(
        err instanceof Error ? `Gagal export PPT: ${err.message}` : 'Gagal membuat file PPT.',
        'error'
      );
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="fixed inset-0 z-[90] flex items-center justify-center bg-slate-900/55 backdrop-blur-xs p-4 no-print">
      <div className="w-full max-w-md bg-white border border-slate-200 rounded-2xl shadow-2xl overflow-hidden">
        <div className="flex items-center justify-between px-5 py-3.5 bg-[#0f2d4a] text-white">
          <div className="flex items-center gap-2">
            <Presentation className="w-4 h-4 text-amber-400" />
            <h3 className="text-sm font-extrabold">Export Presentasi PowerPoint (.pptx)</h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            disabled={busy}
            className="p-1 rounded-lg hover:bg-white/15 text-white/80 hover:text-white transition"
            aria-label="Tutup"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4">
          <div className="space-y-1.5">
            <label className="block text-xs font-bold text-slate-700">
              Pilih Periode Transaksi Laporan PPT
            </label>
            <div className="grid grid-cols-2 gap-2">
              {([
                { id: 'ALL', label: 'Semua Data', desc: 'Seluruh histori' },
                { id: 'WEEKLY', label: 'Mingguan', desc: 'Senin – Minggu' },
                { id: 'MONTHLY', label: 'Bulanan', desc: '1 bulan penuh' },
                { id: 'CUSTOM', label: 'Rentang Tanggal', desc: 'Pilih tgl awal–akhir' },
              ] as const).map((opt) => {
                const active = mode === opt.id;
                return (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => setMode(opt.id)}
                    className={`p-2.5 rounded-xl border text-left transition ${
                      active
                        ? 'bg-[#0b6bcb]/10 border-[#0b6bcb] text-[#0f2d4a]'
                        : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100'
                    }`}
                  >
                    <div className="text-xs font-extrabold">{opt.label}</div>
                    <div className="text-[10px] text-slate-500">{opt.desc}</div>
                  </button>
                );
              })}
            </div>
          </div>

          {mode === 'WEEKLY' && (
            <div>
              <label className="block text-[11px] font-bold text-slate-600 mb-1">
                Pilih Tanggal Acuan Minggu
              </label>
              <input
                type="date"
                value={weekAnchor}
                onChange={(e) => setWeekAnchor(e.target.value)}
                className="w-full min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs font-semibold text-slate-900"
              />
            </div>
          )}

          {mode === 'MONTHLY' && (
            <div>
              <label className="block text-[11px] font-bold text-slate-600 mb-1">
                Pilih Bulan Laporan
              </label>
              <input
                type="month"
                value={monthValue}
                onChange={(e) => setMonthValue(e.target.value)}
                className="w-full min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs font-semibold text-slate-900"
              />
            </div>
          )}

          {mode === 'CUSTOM' && (
            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-[11px] font-bold text-slate-600 mb-1">Dari Tanggal</label>
                <input
                  type="date"
                  value={customStart}
                  onChange={(e) => setCustomStart(e.target.value)}
                  className="w-full min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs font-semibold text-slate-900"
                />
              </div>
              <div>
                <label className="block text-[11px] font-bold text-slate-600 mb-1">Sampai Tanggal</label>
                <input
                  type="date"
                  value={customEnd}
                  onChange={(e) => setCustomEnd(e.target.value)}
                  className="w-full min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs font-semibold text-slate-900"
                />
              </div>
            </div>
          )}

          <div className="flex items-center gap-2 rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-[11px] text-slate-600">
            <Calendar className="w-4 h-4 text-[#0b6bcb] shrink-0" />
            <span>
              Cakupan: <strong className="text-slate-900">{previewInfo.label}</strong>
            </span>
          </div>

          <div className="flex items-center justify-end gap-2 pt-1">
            <button
              type="button"
              onClick={onClose}
              disabled={busy}
              className="min-h-[38px] px-4 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs"
            >
              Batal
            </button>
            <button
              type="button"
              onClick={handleExport}
              disabled={busy}
              className="inline-flex items-center gap-1.5 min-h-[38px] px-4 rounded-xl bg-amber-600 hover:bg-amber-500 disabled:opacity-50 text-white font-extrabold text-xs shadow"
            >
              <Presentation className="w-4 h-4" />
              <span>{busy ? 'Membuat PPT...' : 'Download PPT (.pptx)'}</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
