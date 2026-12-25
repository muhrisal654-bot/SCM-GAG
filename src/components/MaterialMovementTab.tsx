import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import { Download, PlusCircle, Search, SlidersHorizontal, TrendingUp } from 'lucide-react';
import type { AppState, InventoryMatrixRow, ReadinessItem } from '../types/warehouse';
import {
  formatCompactIDR,
  isLubricantOrOilItem,
  matchesUniversalSearch,
  normSubinv,
  parseAnyDateToIso,
} from '../data/defaults';

interface MaterialMovementTabProps {
  appState: AppState;
  invHub: InventoryMatrixRow[];
  isViewer: boolean;
  onAddReadinessItems: (items: ReadinessItem[]) => void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

const PAGE_SIZE = 50;

export const MaterialMovementTab: React.FC<MaterialMovementTabProps> = ({
  appState,
  invHub,
  isViewer,
  onAddReadinessItems,
  showToast,
}) => {
  const [search, setSearch] = useState('');
  const [statusFilter, setStatusFilter] = useState<'ALL' | 'FAST' | 'SLOW' | 'DEAD'>('ALL');
  const [recOnly, setRecOnly] = useState(false);
  const [leadTimeDays, setLeadTimeDays] = useState(45);
  const [safetyDays, setSafetyDays] = useState(15);
  const [cycleMonths, setCycleMonths] = useState(2);
  const [page, setPage] = useState(1);

  const readinessSet = useMemo(() => {
    return new Set(
      (appState.readinessItems || []).map((r) => String(r.itemNumber || '').trim().toUpperCase())
    );
  }, [appState.readinessItems]);

  const rows = useMemo(() => {
    const refIso =
      appState.sohSyncDate && /^\d{4}-\d{2}-\d{2}$/.test(appState.sohSyncDate)
        ? appState.sohSyncDate
        : new Date().toISOString().slice(0, 10);
    const refMs = Date.parse(`${refIso}T00:00:00Z`);
    const cutoffMs = refMs - 365 * 86400000;

    // 12-month rolling GI utilization (excluding GST01)
    const giQty12m = new Map<string, number>();
    const giMonths12m = new Map<string, Set<string>>();

    for (let i = 0; i < appState.giTransactions.length; i++) {
      const g = appState.giTransactions[i];
      if (g.status === 'VOID' || normSubinv(g.subinv) === 'GST01') continue;
      const iso = parseAnyDateToIso(g.date);
      if (!iso) continue;
      const ms = Date.parse(`${iso}T00:00:00Z`);
      if (Number.isNaN(ms) || ms < cutoffMs) continue;
      const key = String(g.itemNumber || '').trim().toUpperCase();
      if (!key) continue;
      giQty12m.set(key, (giQty12m.get(key) || 0) + (Number(g.qty) || 0));
      let mSet = giMonths12m.get(key);
      if (!mSet) {
        mSet = new Set<string>();
        giMonths12m.set(key, mSet);
      }
      mSet.add(iso.slice(0, 7));
    }

    const hubByItem = new Map<string, InventoryMatrixRow>();
    for (let i = 0; i < invHub.length; i++) {
      hubByItem.set(String(invHub[i].itemNumber || '').trim().toUpperCase(), invHub[i]);
    }

    const lt = Math.max(1, Number(leadTimeDays) || 45);
    const sd = Math.max(0, Number(safetyDays) || 15);
    const cm = Math.max(1, Number(cycleMonths) || 2);

    const out: Array<{
      itemNumber: string;
      description: string;
      commodity: string;
      category: string;
      uom: string;
      statusMoving: 'FAST' | 'SLOW' | 'DEAD';
      gi12mQty: number;
      activeMonths: number;
      avgPerMonth: number;
      sohHubwh: number;
      unitValue: number;
      suggestMin: number;
      suggestMax: number;
      readinessValuation: number;
      isRecommended: boolean;
      inReadiness: boolean;
    }> = [];

    for (let i = 0; i < appState.masterParts.length; i++) {
      const p = appState.masterParts[i];
      if (isLubricantOrOilItem(p)) continue;
      const key = String(p.itemNumber || '').trim().toUpperCase();
      if (!key) continue;

      const inv = hubByItem.get(key);
      const sohHubwh = Math.max(0, Number(inv?.sohFisik ?? p.oracleSoh ?? p.startHubwh) || 0);
      const giQty = giQty12m.get(key) || 0;
      const activeMonths = giMonths12m.get(key)?.size || 0;
      const avgPerMonth = giQty / 12;

      const mc = String(p.moveCategory || '').toUpperCase();
      let statusMoving: 'FAST' | 'SLOW' | 'DEAD';
      if (mc.includes('FAST')) statusMoving = 'FAST';
      else if (mc.includes('SLOW')) statusMoving = 'SLOW';
      else if (mc.includes('DEAD') || mc.includes('NON')) statusMoving = 'DEAD';
      else if (activeMonths >= 6 || giQty >= 6) statusMoving = 'FAST';
      else if (activeMonths >= 1 || giQty > 0) statusMoving = 'SLOW';
      else statusMoving = 'DEAD';

      // SOP International Min-Max Formula (matching reference image_aba99537.png)
      const dailyUsage = avgPerMonth / 30;
      const safetyStock = dailyUsage * sd;
      const suggestMin = giQty > 0 ? Math.ceil(dailyUsage * lt + safetyStock) : 0;
      const suggestMax = giQty > 0 ? Math.ceil(suggestMin + avgPerMonth * cm) : 0;
      const unitValue = Number(p.unitValue ?? p.listPrice) || 0;
      const readinessValuation = suggestMax * unitValue;
      const isRecommended = statusMoving === 'FAST' || (statusMoving === 'SLOW' && activeMonths >= 3);

      out.push({
        itemNumber: p.itemNumber,
        description: p.description,
        commodity: (p.commodity || p.materialCategoryDesc || p.catalogue || '-').trim(),
        category: (p.materialCategory || p.catalogue || '-').trim(),
        uom: p.uom || 'EA',
        statusMoving,
        gi12mQty: giQty,
        activeMonths,
        avgPerMonth,
        sohHubwh,
        unitValue,
        suggestMin,
        suggestMax,
        readinessValuation,
        isRecommended,
        inReadiness: readinessSet.has(key),
      });
    }

    // Prioritize items with utilization then highest valuation
    out.sort((a, b) => b.gi12mQty - a.gi12mQty || b.readinessValuation - a.readinessValuation);
    return out;
  }, [appState.masterParts, appState.giTransactions, appState.sohSyncDate, invHub, leadTimeDays, safetyDays, cycleMonths, readinessSet]);

  const filtered = useMemo(() => {
    return rows.filter((r) => {
      if (statusFilter !== 'ALL' && r.statusMoving !== statusFilter) return false;
      if (recOnly && !r.isRecommended) return false;
      if (search.trim() && !matchesUniversalSearch(search, r)) return false;
      return true;
    });
  }, [rows, statusFilter, recOnly, search]);

  const summary = useMemo(() => {
    let fast = 0, slow = 0, dead = 0, rec = 0, recVal = 0;
    rows.forEach((r) => {
      if (r.statusMoving === 'FAST') fast++;
      else if (r.statusMoving === 'SLOW') slow++;
      else dead++;
      if (r.isRecommended) {
        rec++;
        recVal += r.readinessValuation;
      }
    });
    return { fast, slow, dead, rec, recVal };
  }, [rows]);

  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  const curPage = Math.min(page, totalPages);
  const pageRows = filtered.slice((curPage - 1) * PAGE_SIZE, curPage * PAGE_SIZE);

  const handleBulkAddRecommended = () => {
    const candidates = rows
      .filter((r) => r.isRecommended && !r.inReadiness)
      .map<ReadinessItem>((r) => ({
        itemNumber: r.itemNumber,
        orgCode: 'C0013W1',
        orgName: 'SMA GAG SITE',
        uom: r.uom,
        createdAt: new Date().toISOString().slice(0, 10),
        remarks: `AUTO SOP (${r.statusMoving})`,
        min: r.suggestMin,
        max: r.suggestMax,
        description: r.description,
        cifd: 0,
      }));
    if (candidates.length === 0) {
      showToast('Semua item rekomendasi sudah ada di Readiness Item List.', 'info');
      return;
    }
    onAddReadinessItems(candidates);
    showToast(`${candidates.length} item rekomendasi ditambahkan ke Readiness Item List GAG!`, 'success');
  };

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(
      filtered.map((r) => ({
        'Item Number': r.itemNumber,
        Description: r.description,
        Commodity: r.commodity,
        Category: r.category,
        'Status Moving': r.statusMoving,
        'Utilisasi 12 Bln (GI)': r.gi12mQty,
        'Bulan Aktif': r.activeMonths,
        'AVG / Bulan': Number(r.avgPerMonth.toFixed(2)),
        'Lead Time (Hari)': leadTimeDays,
        'SOH HUBWH': r.sohHubwh,
        'Suggest MIN': r.suggestMin,
        'Suggest MAX': r.suggestMax,
        'Rekomendasi Valuasi Readiness (Rp)': r.readinessValuation,
        'Masuk Readiness?': r.inReadiness ? 'YA' : r.isRecommended ? 'REKOMENDASI' : 'TIDAK',
      }))
    );
    XLSX.utils.book_append_sheet(wb, ws, 'Material Movement');
    XLSX.writeFile(wb, `Material_Movement_MinMax_SOP_${appState.sohSyncDate || 'NOW'}.xlsx`);
    showToast('File Excel Material Movement & Min-Max SOP berhasil diunduh!', 'success');
  };

  return (
    <section className="space-y-4">
      {/* KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        <div className="bg-white border border-slate-200 rounded-xl p-3.5">
          <div className="text-[10px] font-bold uppercase text-teal-700">Fast Moving</div>
          <div className="text-xl font-black text-slate-900 tabular-nums">{summary.fast.toLocaleString('id-ID')}</div>
          <div className="text-[11px] text-slate-500">SKU prioritas readiness</div>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-3.5">
          <div className="text-[10px] font-bold uppercase text-amber-700">Slow Moving</div>
          <div className="text-xl font-black text-slate-900 tabular-nums">{summary.slow.toLocaleString('id-ID')}</div>
          <div className="text-[11px] text-slate-500">Review reorder selektif</div>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-3.5">
          <div className="text-[10px] font-bold uppercase text-rose-700">Dead Stock</div>
          <div className="text-xl font-black text-slate-900 tabular-nums">{summary.dead.toLocaleString('id-ID')}</div>
          <div className="text-[11px] text-slate-500">Tidak keluar 12 bulan</div>
        </div>
        <div className="bg-white border border-sky-200 rounded-xl p-3.5">
          <div className="text-[10px] font-bold uppercase text-[#0b6bcb]">Rekomendasi Readiness</div>
          <div className="text-xl font-black text-slate-900 tabular-nums">{summary.rec.toLocaleString('id-ID')} SKU</div>
          <div className="text-[11px] text-sky-700 font-semibold">Est. {formatCompactIDR(summary.recVal)}</div>
        </div>
      </div>

      {/* SOP Parameters & Toolbar */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2">
            <SlidersHorizontal className="w-4 h-4 text-[#0b6bcb]" />
            <div>
              <h3 className="text-sm font-extrabold text-slate-900">
                Parameter Rumus Min-Max SOP Internasional
              </h3>
              <p className="text-[11px] text-slate-500 font-mono">
                MIN = Ceil(AVG/30 &times; (Lead Time + Safety Days)) &nbsp;|&nbsp; MAX = Ceil(MIN + AVG &times; Cycle Months)
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 text-xs">
            <label className="flex items-center gap-1.5 bg-slate-50 border border-slate-300 rounded-lg px-2.5 py-1.5 font-bold">
              <span className="text-slate-600">Lead Time:</span>
              <input
                type="number"
                min={1}
                value={leadTimeDays}
                onChange={(e) => setLeadTimeDays(Math.max(1, Number(e.target.value) || 45))}
                className="w-12 bg-white border border-slate-300 rounded px-1.5 py-0.5 text-center font-black"
              />
              <span className="text-slate-500">hr</span>
            </label>
            <label className="flex items-center gap-1.5 bg-slate-50 border border-slate-300 rounded-lg px-2.5 py-1.5 font-bold">
              <span className="text-slate-600">Safety:</span>
              <input
                type="number"
                min={0}
                value={safetyDays}
                onChange={(e) => setSafetyDays(Math.max(0, Number(e.target.value) || 0))}
                className="w-12 bg-white border border-slate-300 rounded px-1.5 py-0.5 text-center font-black"
              />
              <span className="text-slate-500">hr</span>
            </label>
            <label className="flex items-center gap-1.5 bg-slate-50 border border-slate-300 rounded-lg px-2.5 py-1.5 font-bold">
              <span className="text-slate-600">Cycle:</span>
              <input
                type="number"
                min={1}
                value={cycleMonths}
                onChange={(e) => setCycleMonths(Math.max(1, Number(e.target.value) || 2))}
                className="w-12 bg-white border border-slate-300 rounded px-1.5 py-0.5 text-center font-black"
              />
              <span className="text-slate-500">bln</span>
            </label>
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
          <div className="flex flex-wrap items-center gap-2">
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={search}
                onChange={(e) => { setSearch(e.target.value); setPage(1); }}
                placeholder="Cari item number, deskripsi, commodity..."
                className="min-h-[36px] w-64 bg-slate-50 border border-slate-300 rounded-lg pl-8 pr-3 text-xs"
              />
            </div>

            {(['ALL', 'FAST', 'SLOW', 'DEAD'] as const).map((s) => (
              <button
                key={s}
                type="button"
                onClick={() => { setStatusFilter(s); setPage(1); }}
                className={`min-h-[34px] px-3 rounded-lg text-[11px] font-extrabold transition ${
                  statusFilter === s
                    ? 'bg-[#0f2d4a] text-white'
                    : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
                }`}
              >
                {s}
              </button>
            ))}

            <button
              type="button"
              onClick={() => { setRecOnly((v) => !v); setPage(1); }}
              className={`inline-flex items-center gap-1 min-h-[34px] px-3 rounded-lg text-[11px] font-extrabold border transition ${
                recOnly
                  ? 'bg-emerald-600 border-emerald-700 text-white'
                  : 'bg-emerald-50 border-emerald-200 text-emerald-800 hover:bg-emerald-100'
              }`}
            >
              <TrendingUp className="w-3.5 h-3.5" />
              <span>Rekomendasi Saja</span>
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {!isViewer && (
              <button
                type="button"
                onClick={handleBulkAddRecommended}
                className="inline-flex items-center gap-1.5 min-h-[36px] px-3.5 rounded-lg bg-[#0b6bcb] hover:bg-[#0959a8] text-white font-extrabold text-xs"
              >
                <PlusCircle className="w-3.5 h-3.5" />
                <span>+ Semua Rekomendasi ke Readiness</span>
              </button>
            )}
            <button
              type="button"
              onClick={handleExportExcel}
              className="inline-flex items-center gap-1.5 min-h-[36px] px-3.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-xs"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Export Excel</span>
            </button>
          </div>
        </div>
      </div>

      {/* Main Table */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3">
        <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-[560px]">
          <table className="w-full border-collapse text-xs tabular-nums whitespace-nowrap">
            <thead className="bg-[#0f2d4a] text-white sticky top-0 z-10">
              <tr>
                <th className="py-2.5 px-3 text-left font-bold">Item Number</th>
                <th className="py-2.5 px-3 text-left font-bold">Description</th>
                <th className="py-2.5 px-2.5 text-left font-bold">Commodity</th>
                <th className="py-2.5 px-2.5 text-left font-bold">Category</th>
                <th className="py-2.5 px-2.5 text-center font-bold">Status Moving</th>
                <th className="py-2.5 px-2.5 text-right font-bold">Utilisasi 12 Bln</th>
                <th className="py-2.5 px-2.5 text-right font-bold">AVG/Bln</th>
                <th className="py-2.5 px-2.5 text-center font-bold">LT (hr)</th>
                <th className="py-2.5 px-2.5 text-right font-bold">SOH HUBWH</th>
                <th className="py-2.5 px-2.5 text-center font-bold bg-sky-700">Suggest MIN</th>
                <th className="py-2.5 px-2.5 text-center font-bold bg-sky-700">Suggest MAX</th>
                <th className="py-2.5 px-3 text-right font-bold">Valuasi Readiness</th>
                {!isViewer && <th className="py-2.5 px-3 text-center font-bold">Readiness List</th>}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {pageRows.length === 0 ? (
                <tr>
                  <td colSpan={isViewer ? 12 : 13} className="py-8 text-center text-slate-500">
                    Tidak ada data yang cocok dengan filter pencarian.
                  </td>
                </tr>
              ) : (
                pageRows.map((r) => (
                  <tr key={r.itemNumber} className="hover:bg-slate-50">
                    <td className="py-2 px-3 font-mono font-bold text-[#0f2d4a]">{r.itemNumber}</td>
                    <td className="py-2 px-3 max-w-[260px] truncate" title={r.description}>{r.description}</td>
                    <td className="py-2 px-2.5 text-slate-600 max-w-[150px] truncate">{r.commodity}</td>
                    <td className="py-2 px-2.5 text-slate-600">{r.category}</td>
                    <td className="py-2 px-2.5 text-center">
                      <span
                        className={`inline-block px-2 py-0.5 rounded font-black text-[10px] ${
                          r.statusMoving === 'FAST'
                            ? 'bg-teal-100 text-teal-800'
                            : r.statusMoving === 'SLOW'
                              ? 'bg-amber-100 text-amber-800'
                              : 'bg-rose-100 text-rose-800'
                        }`}
                      >
                        {r.statusMoving}
                      </span>
                    </td>
                    <td className="py-2 px-2.5 text-right font-semibold">{r.gi12mQty.toLocaleString('id-ID')}</td>
                    <td className="py-2 px-2.5 text-right font-mono">{r.avgPerMonth.toFixed(1)}</td>
                    <td className="py-2 px-2.5 text-center text-slate-500">{leadTimeDays}</td>
                    <td className="py-2 px-2.5 text-right font-bold">{r.sohHubwh.toLocaleString('id-ID')}</td>
                    <td className="py-2 px-2.5 text-center font-black bg-sky-50 text-sky-900">{r.suggestMin}</td>
                    <td className="py-2 px-2.5 text-center font-black bg-sky-50 text-sky-900">{r.suggestMax}</td>
                    <td className="py-2 px-3 text-right font-mono text-slate-700">
                      {r.readinessValuation > 0 ? formatCompactIDR(r.readinessValuation) : '-'}
                    </td>
                    {!isViewer && (
                      <td className="py-2 px-3 text-center">
                        {r.inReadiness ? (
                          <span className="inline-block px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-700 font-bold text-[10px]">
                            Terdaftar
                          </span>
                        ) : (
                          <button
                            type="button"
                            onClick={() => {
                              onAddReadinessItems([
                                {
                                  itemNumber: r.itemNumber,
                                  orgCode: 'C0013W1',
                                  orgName: 'SMA GAG SITE',
                                  uom: r.uom,
                                  createdAt: new Date().toISOString().slice(0, 10),
                                  remarks: `SOP (${r.statusMoving})`,
                                  min: r.suggestMin,
                                  max: r.suggestMax,
                                  description: r.description,
                                  cifd: 0,
                                },
                              ]);
                              showToast(`${r.itemNumber} ditambahkan ke Readiness Item List GAG.`, 'success');
                            }}
                            className="inline-flex items-center gap-1 px-2 py-1 rounded bg-[#0b6bcb]/10 hover:bg-[#0b6bcb] text-[#0b6bcb] hover:text-white font-bold text-[10px] transition"
                          >
                            + Readiness List
                          </button>
                        )}
                      </td>
                    )}
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500">
          <span>
            Menampilkan {filtered.length === 0 ? 0 : (curPage - 1) * PAGE_SIZE + 1}–{Math.min(curPage * PAGE_SIZE, filtered.length)} dari{' '}
            <strong className="text-slate-900">{filtered.length.toLocaleString('id-ID')}</strong> item (Hal. {curPage}/{totalPages})
          </span>
          <div className="flex gap-1.5">
            <button
              type="button"
              disabled={curPage <= 1}
              onClick={() => setPage((p) => Math.max(1, p - 1))}
              className="px-3 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 disabled:opacity-40 font-bold text-slate-800"
            >
              &lsaquo; Prev
            </button>
            <button
              type="button"
              disabled={curPage >= totalPages}
              onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
              className="px-3 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 disabled:opacity-40 font-bold text-slate-800"
            >
              Next &rsaquo;
            </button>
          </div>
        </div>
      </div>
    </section>
  );
};
