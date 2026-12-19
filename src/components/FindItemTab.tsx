import React, { useMemo, useState } from 'react';
import {
  computePartStockSummary,
  computePrgrRealQtyOpen,
  diffDays,
  findPart,
  formatCompactIDR,
  formatIDR,
  getActiveParts,
  getConsPN,
  getMaterialCat3,
  getPriorityRule,
  parseAnyDateToIso,
} from '../data/defaults';
import type { AppState, EnrichedPRGRMetric, UserAccount } from '../types/warehouse';
import { DataListInput, type DataListOption } from './DataListInput';

interface FindItemTabProps {
  appState: AppState;
  currentUser?: UserAccount | null;
  onQuickGI?: () => void;
  onQuickGR?: (prefill: { po: string; msr: string; item: string; qty: number }) => void;
  onNavigateTandaTerima?: () => void;
}

export const FindItemTab: React.FC<FindItemTabProps> = ({
  appState,
}) => {
  const allMasterParts = appState.masterParts;
  const activePartsCount = useMemo(() => getActiveParts(allMasterParts).length, [allMasterParts]);
  const inactivePartsCount = allMasterParts.length - activePartsCount;

  const [statusFilter, setStatusFilter] = useState<'ALL' | 'Y' | 'N'>('ALL');
  const [query, setQuery] = useState(allMasterParts[0]?.itemNumber || '');

  const scopedMasterParts = useMemo(() => {
    if (statusFilter === 'Y') return allMasterParts.filter((p) => p.isActive !== false);
    if (statusFilter === 'N') return allMasterParts.filter((p) => p.isActive === false);
    return allMasterParts;
  }, [allMasterParts, statusFilter]);

  const partOptions: DataListOption[] = useMemo(
    () =>
      scopedMasterParts.map((p) => ({
        value: p.itemNumber,
        label: p.description,
        sublabel: `${p.uom} • Active: ${p.isActive !== false ? 'Y (SOH Oracle)' : 'N'}`,
      })),
    [scopedMasterParts]
  );

  const matchedParts = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return scopedMasterParts.slice(0, 24);
    const matches: typeof scopedMasterParts = [];
    for (let i = 0; i < scopedMasterParts.length; i++) {
      const p = scopedMasterParts[i];
      if (
        p.itemNumber.toLowerCase().includes(q) ||
        getConsPN(p.itemNumber).toLowerCase().includes(q) ||
        p.description.toLowerCase().includes(q) ||
        (p.locHubwh || '').toLowerCase().includes(q) ||
        (p.locBacklog || '').toLowerCase().includes(q) ||
        (p.locGst01 || '').toLowerCase().includes(q)
      ) {
        matches.push(p);
        if (matches.length >= 24) break;
      }
    }
    return matches;
  }, [scopedMasterParts, query]);

  const selectedPart = useMemo(() => {
    const exact = findPart(scopedMasterParts, query, true);
    if (exact) return exact;
    return matchedParts[0] || null;
  }, [scopedMasterParts, query, matchedParts]);

  const itemDetails = useMemo(() => {
    if (!selectedPart) return null;
    const key = selectedPart.itemNumber.trim().toUpperCase();
    const hub = computePartStockSummary(appState, selectedPart, 'HUBWH');
    const backlog = computePartStockSummary(appState, selectedPart, 'BACKLOG');
    const gst01 = computePartStockSummary(appState, selectedPart, 'GST01');
    const unknown = computePartStockSummary(appState, selectedPart, 'UNKNOWN');

    const todayRef = appState.sohSyncDate || '2026-12-16';
    const relatedPRGR: EnrichedPRGRMetric[] = [];
    for (let idx = 0; idx < appState.prgrList.length; idx++) {
      const row = appState.prgrList[idx];
      if (String(row.itemNumber || '').trim().toUpperCase() !== key) continue;
      const poKey = String(row.poNumber || '').trim().toUpperCase();
      const matchingGRs = appState.grTransactions.filter(
        (g) =>
          g.status !== 'VOID' &&
          String(g.poNumber || '').trim().toUpperCase() === poKey &&
          String(g.itemNumber || '').trim().toUpperCase() === key
      );
      const grLogReceivedQty = matchingGRs.reduce((s, g) => s + (Number(g.qty) || 0), 0);
      const excelReceivedQty = Number(row.receivedQtyExcel) || 0;
      const receivedQty = Math.max(grLogReceivedQty, excelReceivedQty);
      const realQtyOpen = computePrgrRealQtyOpen(row, receivedQty);
      const sortedGrDates = matchingGRs
        .map((g) => parseAnyDateToIso(g.date, ''))
        .filter(Boolean)
        .sort();
      const parsedRowReceipt = parseAnyDateToIso(row.receiptDate, '');
      const refReceiptDate = sortedGrDates.length
        ? sortedGrDates[sortedGrDates.length - 1]
        : parsedRowReceipt || todayRef;
      const refApproved =
        parseAnyDateToIso(row.approvedDateFirst || row.approvedDate, '') || todayRef;
      const parsedLeadFromExcel = Number(row.supplyLeadTime ?? row.totalDays);
      const actualLeadDays =
        sortedGrDates.length || parsedRowReceipt
          ? Math.max(0, diffDays(refApproved, refReceiptDate))
          : Number.isFinite(parsedLeadFromExcel) && parsedLeadFromExcel > 0
            ? parsedLeadFromExcel
            : Math.max(0, diffDays(refApproved, todayRef));
      const prioRule = getPriorityRule(row.priority);
      const targetDays = prioRule.targetDays;
      const varianceDays = actualLeadDays - targetDays;
      relatedPRGR.push({
        ...row,
        _idx: idx,
        receivedQty,
        realQtyOpen,
        isOpen: realQtyOpen > 0,
        openValue: realQtyOpen * (Number(row.unitCost) || 0),
        refReceiptDate,
        hasReceipt: sortedGrDates.length > 0 || Boolean(row.receiptDate),
        actualLeadDays,
        targetDays,
        varianceDays,
        slaStatus: actualLeadDays <= targetDays ? 'ACHIEVE' : 'NOT ACHIEVE',
        prioRule,
      });
    }
    const totalPoOpenQty = relatedPRGR.reduce((s, r) => s + r.realQtyOpen, 0);

    const grLogs = appState.grTransactions
      .filter((g) => g.status !== 'VOID' && g.itemNumber.trim().toUpperCase() === key)
      .map((g) => ({
        id: g.id,
        date: g.date,
        type: 'GR' as const,
        subinv: g.subinv === 'BACWH01' ? 'BACKLOG' : g.subinv,
        doc: `${g.poNumber} / ${g.suratJalan}`,
        dept: g.dept,
        party: g.transportasi || '-',
        qty: g.qty,
        uom: g.uom,
        pic: g.prosesBy,
      }));

    const giLogs = appState.giTransactions
      .filter((g) => g.status !== 'VOID' && g.itemNumber.trim().toUpperCase() === key)
      .map((g) => ({
        id: g.id,
        date: g.date,
        type: 'GI' as const,
        subinv: g.subinv === 'BACWH01' ? 'BACKLOG' : g.subinv,
        doc: g.docNumber,
        dept: g.dept,
        party: `${g.equipNumber || '-'} · ${g.employeeName}`,
        qty: g.qty,
        uom: g.uom,
        pic: g.prosesBy,
      }));

    const movements = [...grLogs, ...giLogs].sort((a, b) => b.date.localeCompare(a.date));

    const totalSoh =
      (hub?.sohFisik || 0) +
      (backlog?.sohFisik || 0) +
      (gst01?.sohFisik || 0) +
      (unknown?.sohFisik || 0);
    const totalAssetVal = totalSoh * (Number(selectedPart.unitValue) || 0);
    const isActiveSoh = selectedPart.isActive !== false;

    return {
      part: selectedPart,
      isActiveSoh,
      activeFlag: isActiveSoh ? ('Y' as const) : ('N' as const),
      hub,
      backlog,
      gst01,
      unknown,
      relatedPRGR,
      totalPoOpenQty,
      movements,
      totalSoh,
      totalAssetVal,
    };
  }, [selectedPart, appState]);

  return (
    <div className="space-y-5">
      {/* SEARCH HEADER */}
      <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-extrabold text-white">
              Find Item &amp; Cek Stok Per Item Number (Acuan Data Master)
            </h2>
            <p className="text-xs text-slate-400 mt-0.5">
              Mengacu pada seluruh <strong className="text-white">Data Master</strong> dengan status <strong className="text-emerald-300">Active (Y)</strong> untuk item terdaftar di SOH Oracle dan <strong className="text-rose-300">Active (N)</strong> untuk item Non-SOH Oracle.
            </p>
          </div>
          <span className="px-3 py-1.5 rounded-xl bg-yellow-400/15 border border-yellow-400/30 text-yellow-400 text-xs font-extrabold self-start lg:self-auto whitespace-nowrap">
            {allMasterParts.length} Data Master ({activePartsCount} Y &bull; {inactivePartsCount} N)
          </span>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end">
          <div className="md:col-span-5">
            <label className="block text-[11px] font-bold text-slate-300 uppercase tracking-wider mb-1">
              Item Number / Keyword Pencarian (Data List Validasi &amp; Ketik)
            </label>
            <DataListInput
              value={query}
              onChange={setQuery}
              options={partOptions}
              placeholder="Ketik Item Number (mis. 100215401) atau nama part..."
              className="font-mono font-bold text-yellow-300"
            />
          </div>
          <div className="md:col-span-2">
            <label className="block text-[11px] font-bold text-slate-300 uppercase tracking-wider mb-1">
              Status Active (SOH Oracle)
            </label>
            <select
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value as 'ALL' | 'Y' | 'N')}
              className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-bold text-white"
            >
              <option value="ALL">Semua ({allMasterParts.length})</option>
              <option value="Y">Active: Y ({activePartsCount})</option>
              <option value="N">Non-Active: N ({inactivePartsCount})</option>
            </select>
          </div>
          <div className="md:col-span-5 flex flex-wrap gap-2">
            <button
              type="button"
              onClick={() => {
                setStatusFilter('ALL');
                setQuery('');
              }}
              className="min-h-[44px] px-4 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-bold text-slate-200 transition"
            >
              Reset Cari
            </button>
          </div>
        </div>

        {/* MATCHED QUICK PICKER */}
        {matchedParts.length > 1 && (
          <div className="pt-2 border-t border-slate-800/80">
            <div className="text-[11px] font-semibold text-slate-400 mb-2">
              Pilih cepat item cocok ({matchedParts.length}):
            </div>
            <div className="flex flex-wrap gap-1.5 max-h-24 overflow-y-auto">
              {matchedParts.slice(0, 12).map((p) => {
                const active = selectedPart?.itemNumber === p.itemNumber;
                const flag = p.isActive !== false ? 'Y' : 'N';
                return (
                  <button
                    key={p.itemNumber}
                    type="button"
                    onClick={() => setQuery(p.itemNumber)}
                    className={`px-2.5 py-1 rounded-lg text-[11px] font-mono font-bold border transition ${
                      active
                        ? 'bg-yellow-400 text-slate-950 border-yellow-300'
                        : flag === 'N'
                          ? 'bg-rose-950/40 hover:bg-rose-900/50 text-rose-200 border-rose-800/60'
                          : 'bg-slate-900 hover:bg-slate-800 text-slate-200 border-slate-700'
                    }`}
                  >
                    [{flag}] {p.itemNumber} &bull; {p.description.slice(0, 24)}
                  </button>
                );
              })}
            </div>
          </div>
        )}
      </div>

      {!itemDetails ? (
        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-10 text-center text-sm text-slate-400">
          Tidak ada Item Master yang cocok dengan kata kunci &ldquo;{query}&rdquo;.
        </div>
      ) : (
        <>
          {!itemDetails.isActiveSoh && (
            <div className="bg-rose-950/50 border border-rose-700/70 rounded-2xl px-4 py-3 text-xs text-rose-200 flex flex-wrap items-center justify-between gap-2">
              <div>
                <strong className="text-rose-300">Status Active: N (Non-Active di SOH Oracle)</strong> — Item ini ada di Data Master, namun tidak termasuk pada upload SOH Oracle terbaru (SOH Oracle = 0).
              </div>
              <span className="px-2.5 py-1 rounded-lg bg-rose-500/20 border border-rose-500/40 text-rose-300 font-mono font-black">
                ACTIVE: N
              </span>
            </div>
          )}

          {/* ITEM IDENTITY SUMMARY */}
          <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 grid grid-cols-1 xl:grid-cols-12 gap-4 items-center">
            <div className="xl:col-span-7 space-y-2">
              <div className="flex flex-wrap items-center gap-2">
                <span className="px-2.5 py-1 rounded-lg bg-yellow-400 text-slate-950 font-mono font-black text-xs">
                  {itemDetails.part.itemNumber}
                </span>
                <span
                  className={`px-2.5 py-1 rounded-lg font-mono font-black text-xs border ${
                    itemDetails.isActiveSoh
                      ? 'bg-emerald-500/20 border-emerald-500/40 text-emerald-300'
                      : 'bg-rose-500/20 border-rose-500/40 text-rose-300'
                  }`}
                >
                  ACTIVE: {itemDetails.activeFlag} {itemDetails.isActiveSoh ? '(SOH ORACLE)' : '(NON-SOH)'}
                </span>
                <span className="px-2.5 py-1 rounded-lg bg-slate-800 border border-slate-700 text-sky-300 font-mono font-bold text-xs">
                  CONS PN: {getConsPN(itemDetails.part.itemNumber)}
                </span>
                <span className="px-2.5 py-1 rounded-lg bg-slate-800 border border-slate-700 text-slate-300 font-bold text-xs">
                  CAT: {itemDetails.part.catalogue || getMaterialCat3(itemDetails.part.description)}
                </span>
                <span className="px-2.5 py-1 rounded-lg bg-slate-800 border border-slate-700 text-slate-200 font-bold text-xs">
                  UoM: {itemDetails.part.uom}
                </span>
              </div>
              <h3 className="text-lg sm:text-xl font-black text-white">
                {itemDetails.part.description}
              </h3>
              <div className="text-xs text-slate-400">
                Harga Satuan:{' '}
                <span className="font-mono font-bold text-slate-200 tabular-nums">
                  {formatIDR(itemDetails.part.unitValue)}
                </span>
              </div>
            </div>

            <div className="xl:col-span-5 grid grid-cols-3 gap-3">
              <div className="bg-slate-900/90 border border-slate-800 rounded-xl p-3">
                <div className="text-[10px] font-bold text-slate-400 uppercase">Total SOH Fisik</div>
                <div className="text-2xl font-black text-yellow-400 mt-1 tabular-nums">
                  {itemDetails.totalSoh} <span className="text-xs font-semibold text-slate-400">{itemDetails.part.uom}</span>
                </div>
              </div>
              <div className="bg-slate-900/90 border border-slate-800 rounded-xl p-3">
                <div className="text-[10px] font-bold text-slate-400 uppercase">PO Open Qty</div>
                <div className="text-2xl font-black text-sky-400 mt-1 tabular-nums">
                  {itemDetails.totalPoOpenQty} <span className="text-xs font-semibold text-slate-400">{itemDetails.part.uom}</span>
                </div>
              </div>
              <div className="bg-slate-900/90 border border-slate-800 rounded-xl p-3">
                <div className="text-[10px] font-bold text-slate-400 uppercase">Total Value</div>
                <div className="text-lg sm:text-xl font-black text-emerald-400 mt-1 tabular-nums truncate">
                  {formatCompactIDR(itemDetails.totalAssetVal)}
                </div>
              </div>
            </div>
          </div>

          {/* SUBINVENTORY STOCK CARDS */}
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
            {/* HUBWH */}
            <div className="bg-[#111827] border border-slate-800 rounded-2xl p-4 space-y-3">
              <div className="flex items-center justify-between border-b border-slate-800 pb-2.5">
                <div>
                  <div className="text-xs font-black text-yellow-400 uppercase tracking-wider">
                    SUBINV: HUBWH
                  </div>
                  <div className="text-[11px] text-slate-400 font-mono">
                    Locator: <strong className="text-white">{itemDetails.hub?.locator || '-'}</strong>
                  </div>
                </div>
                <span
                  className={`px-2 py-0.5 rounded text-[11px] font-extrabold ${
                    itemDetails.hub?.discChek === 'BALANCE'
                      ? 'bg-emerald-500/20 text-emerald-300'
                      : itemDetails.hub?.discChek === 'PLUS'
                        ? 'bg-amber-500/20 text-amber-300'
                        : 'bg-rose-500/20 text-rose-300'
                  }`}
                >
                  {itemDetails.hub?.discChek || 'BALANCE'}
                </span>
              </div>
              <div className="grid grid-cols-2 gap-2 text-xs">
                <div className="bg-slate-900/70 rounded-xl p-2.5">
                  <div className="text-[10px] text-slate-400">SOH Fisik</div>
                  <div className="text-xl font-black text-white tabular-nums">
                    {itemDetails.hub?.sohFisik ?? 0}
                  </div>
                </div>
                <div className="bg-slate-900/70 rounded-xl p-2.5">
                  <div className="text-[10px] text-slate-400">Oracle SOH</div>
                  <div className="text-xl font-black text-sky-300 tabular-nums">
                    {itemDetails.hub?.oracleSoh ?? 0}
                  </div>
                </div>
              </div>
              <div className="flex justify-between text-[11px] text-slate-400 pt-1">
                <span>Start: <strong className="text-slate-200">{itemDetails.hub?.startQty ?? 0}</strong></span>
                <span>GR: <strong className="text-emerald-400">+{itemDetails.hub?.inQty ?? 0}</strong></span>
                <span>GI: <strong className="text-rose-400">-{itemDetails.hub?.outQty ?? 0}</strong></span>
                <span>Disc: <strong className="text-white">{itemDetails.hub?.discSoh ?? 0}</strong></span>
              </div>
            </div>

            {/* BACKLOG */}
            <div className="bg-[#111827] border border-slate-800 rounded-2xl p-4 space-y-3">
              <div className="flex items-center justify-between border-b border-slate-800 pb-2.5">
                <div>
                  <div className="text-xs font-black text-sky-400 uppercase tracking-wider">
                    SUBINV: BACKLOG
                  </div>
                  <div className="text-[11px] text-slate-400 font-mono">
                    Locator: <strong className="text-white">{itemDetails.backlog?.locator || '-'}</strong>
                  </div>
                </div>
                <span className="px-2 py-0.5 rounded bg-sky-500/15 text-sky-300 text-[11px] font-bold">
                  Backlog Stock
                </span>
              </div>
              <div className="grid grid-cols-2 gap-2 text-xs">
                <div className="bg-slate-900/70 rounded-xl p-2.5">
                  <div className="text-[10px] text-slate-400">SOH Fisik BACKLOG</div>
                  <div className="text-xl font-black text-white tabular-nums">
                    {itemDetails.backlog?.sohFisik ?? 0}
                  </div>
                </div>
                <div className="bg-slate-900/70 rounded-xl p-2.5">
                  <div className="text-[10px] text-slate-400">Valuasi BACKLOG</div>
                  <div className="text-sm font-black text-emerald-400 mt-1 tabular-nums truncate">
                    {formatCompactIDR(itemDetails.backlog?.stockValue ?? 0)}
                  </div>
                </div>
              </div>
              <div className="flex justify-between text-[11px] text-slate-400 pt-1">
                <span>Start: <strong className="text-slate-200">{itemDetails.backlog?.startQty ?? 0}</strong></span>
                <span>GR: <strong className="text-emerald-400">+{itemDetails.backlog?.inQty ?? 0}</strong></span>
                <span>GI: <strong className="text-rose-400">-{itemDetails.backlog?.outQty ?? 0}</strong></span>
              </div>
            </div>

            {/* GST01 (LUBRICANT) OR UNKNOWN */}
            {itemDetails.gst01 ? (
              <div className="bg-[#111827] border border-amber-700/60 rounded-2xl p-4 space-y-3">
                <div className="flex items-center justify-between border-b border-slate-800 pb-2.5">
                  <div>
                    <div className="text-xs font-black text-amber-400 uppercase tracking-wider">
                      SUBINV: GST01 (LUBRICANT)
                    </div>
                    <div className="text-[11px] text-slate-400 font-mono">
                      Locator: <strong className="text-white">{itemDetails.gst01.locator || 'GST01'}</strong>
                    </div>
                  </div>
                  <span className="px-2 py-0.5 rounded bg-amber-500/15 text-amber-300 text-[11px] font-bold">
                    {itemDetails.gst01.discChek}
                  </span>
                </div>
                <div className="grid grid-cols-2 gap-2 text-xs">
                  <div className="bg-slate-900/70 rounded-xl p-2.5">
                    <div className="text-[10px] text-slate-400">SOH Fisik GST01</div>
                    <div className="text-xl font-black text-white tabular-nums">
                      {itemDetails.gst01.sohFisik}
                    </div>
                  </div>
                  <div className="bg-slate-900/70 rounded-xl p-2.5">
                    <div className="text-[10px] text-slate-400">SOH Oracle GST01</div>
                    <div className="text-xl font-black text-amber-300 tabular-nums">
                      {itemDetails.gst01.oracleSoh}
                    </div>
                  </div>
                </div>
                <div className="flex justify-between text-[11px] text-slate-400 pt-1">
                  <span>Start: <strong className="text-slate-200">{itemDetails.gst01.startQty}</strong></span>
                  <span>GR: <strong className="text-emerald-400">+{itemDetails.gst01.inQty}</strong></span>
                  <span>GI: <strong className="text-rose-400">-{itemDetails.gst01.outQty}</strong></span>
                  <span>Disc: <strong className="text-white">{itemDetails.gst01.discSoh}</strong></span>
                </div>
              </div>
            ) : (
              <div className="bg-[#111827] border border-slate-800 rounded-2xl p-4 space-y-3">
                <div className="flex items-center justify-between border-b border-slate-800 pb-2.5">
                  <div>
                    <div className="text-xs font-black text-slate-300 uppercase tracking-wider">
                      SUBINV: UNKNOWN
                    </div>
                    <div className="text-[11px] text-slate-400 font-mono">
                      Status Holding / Selisih
                    </div>
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-2 text-xs">
                  <div className="bg-slate-900/70 rounded-xl p-2.5">
                    <div className="text-[10px] text-slate-400">SOH UNKNOWN</div>
                    <div className="text-xl font-black text-white tabular-nums">
                      {itemDetails.unknown?.sohFisik ?? 0}
                    </div>
                  </div>
                  <div className="bg-slate-900/70 rounded-xl p-2.5">
                    <div className="text-[10px] text-slate-400">Start</div>
                    <div className="text-xl font-black text-slate-300 tabular-nums">
                      {itemDetails.unknown?.startQty ?? 0}
                    </div>
                  </div>
                </div>
                <div className="flex justify-between text-[11px] text-slate-400 pt-1">
                  <span>GR: <strong className="text-emerald-400">+{itemDetails.unknown?.inQty ?? 0}</strong></span>
                  <span>GI: <strong className="text-rose-400">-{itemDetails.unknown?.outQty ?? 0}</strong></span>
                </div>
              </div>
            )}
          </div>

          {/* PO / PR-GR & MOVEMENT HISTORY */}
          <div className="grid grid-cols-1 xl:grid-cols-12 gap-4">
            <div className="xl:col-span-5 bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-3">
              <h3 className="text-sm font-extrabold text-white">
                Status PO &amp; PR-GR Item Ini ({itemDetails.relatedPRGR.length})
              </h3>
              <div className="overflow-x-auto border border-slate-800 rounded-xl">
                <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                  <thead className="bg-slate-900 text-slate-400">
                    <tr>
                      <th className="py-2 px-3">PO Number</th>
                      <th className="py-2 px-2">Equip</th>
                      <th className="py-2 px-2 text-center">PO</th>
                      <th className="py-2 px-2 text-center">Open</th>
                      <th className="py-2 px-2 text-center">SLA</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800">
                    {itemDetails.relatedPRGR.length === 0 ? (
                      <tr>
                        <td colSpan={5} className="py-6 text-center text-slate-500">
                          Tidak ada PO di daftar PR-GR untuk item ini.
                        </td>
                      </tr>
                    ) : (
                      itemDetails.relatedPRGR.map((po, idx) => (
                        <tr key={`${po.poNumber}-${idx}`} className="hover:bg-slate-800/50">
                          <td className="py-2 px-3 font-mono font-bold text-yellow-400">
                            {po.poNumber}
                            <div className="text-[10px] text-slate-400 font-normal">{po.msrNumber}</div>
                          </td>
                          <td className="py-2 px-2 text-slate-300 font-semibold">{po.equip}</td>
                          <td className="py-2 px-2 text-center font-mono text-white">{po.qtyPo}</td>
                          <td className="py-2 px-2 text-center font-mono font-black text-sky-400">
                            {po.realQtyOpen}
                          </td>
                          <td className="py-2 px-2 text-center">
                            <span
                              className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                                po.slaStatus === 'ACHIEVE'
                                  ? 'bg-emerald-500/20 text-emerald-300'
                                  : 'bg-rose-500/20 text-rose-300'
                              }`}
                            >
                              {po.slaStatus}
                            </span>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            <div className="xl:col-span-7 bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-3">
              <h3 className="text-sm font-extrabold text-white">
                Riwayat Transaksi GR &amp; GI Item Ini ({itemDetails.movements.length})
              </h3>
              <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-80">
                <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                  <thead className="bg-slate-900 text-slate-400 sticky top-0">
                    <tr>
                      <th className="py-2 px-3">Tanggal</th>
                      <th className="py-2 px-2 text-center">Tipe</th>
                      <th className="py-2 px-2">Subinv</th>
                      <th className="py-2 px-3">No. Doc / PO</th>
                      <th className="py-2 px-3">Unit / Penerima / Trans</th>
                      <th className="py-2 px-2 text-right">Qty</th>
                      <th className="py-2 px-3">PIC</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800">
                    {itemDetails.movements.length === 0 ? (
                      <tr>
                        <td colSpan={7} className="py-6 text-center text-slate-500">
                          Belum ada riwayat GR atau GI untuk item ini.
                        </td>
                      </tr>
                    ) : (
                      itemDetails.movements.map((mv) => (
                        <tr key={mv.id} className="hover:bg-slate-800/50">
                          <td className="py-2 px-3 font-mono text-slate-300">{mv.date}</td>
                          <td className="py-2 px-2 text-center">
                            <span
                              className={`px-2 py-0.5 rounded font-black text-[10px] ${
                                mv.type === 'GR'
                                  ? 'bg-emerald-500/20 text-emerald-300'
                                  : 'bg-rose-500/20 text-rose-300'
                              }`}
                            >
                              {mv.type}
                            </span>
                          </td>
                          <td className="py-2 px-2 font-mono text-slate-200">{mv.subinv}</td>
                          <td className="py-2 px-3 font-mono text-yellow-400">{mv.doc}</td>
                          <td className="py-2 px-3 text-slate-300">{mv.party}</td>
                          <td
                            className={`py-2 px-2 text-right font-mono font-black tabular-nums ${
                              mv.type === 'GR' ? 'text-emerald-400' : 'text-rose-400'
                            }`}
                          >
                            {mv.type === 'GR' ? '+' : '-'}
                            {mv.qty} {mv.uom}
                          </td>
                          <td className="py-2 px-3 text-slate-300">{mv.pic}</td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </>
      )}
    </div>
  );
};
