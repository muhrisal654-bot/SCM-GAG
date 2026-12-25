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
  isFuelOrSolarItem,
  matchesUniversalSearch,
  normalizeItemCode,
  parseAnyDateToIso,
} from '../data/defaults';
import type { AppState, EnrichedPRGRMetric, PartMaster, UserAccount } from '../types/warehouse';
import { computeLubeAnalytics } from '../utils/lubricantEngine';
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
  const allMasterParts = useMemo(() => {
    const existingKeys = new Set(
      appState.masterParts.map((p) => normalizeItemCode(p.itemNumber)).filter(Boolean)
    );
    const extras: PartMaster[] = [];

    const fuelNo = normalizeItemCode(appState.fuelData?.itemNumber) || 'SOLAR-HSD';
    if (!existingKeys.has(fuelNo) && (appState.fuelData?.tanks.length || appState.fuelData?.receives.length)) {
      existingKeys.add(fuelNo);
      extras.push({
        itemNumber: fuelNo,
        description: 'SOLAR / HSD FUEL OIL (BBM SITE GAG)',
        catalogue: 'FUEL',
        uom: 'LITER',
        locHubwh: '',
        locBacklog: '',
        oracleSoh: 0,
        startHubwh: 0,
        startBacklog: 0,
        startUnknown: 0,
        unitValue: Number(appState.fuelData?.poPricePerLiter) || 0,
        isActive: true,
        commodity: 'FUEL / SOLAR',
      });
    }

    (appState.lubricantData?.skus || []).forEach((s) => {
      const k = normalizeItemCode(s.itemNumber);
      if (!k || existingKeys.has(k)) return;
      existingKeys.add(k);
      extras.push({
        itemNumber: k,
        description: s.description || s.category,
        catalogue: 'GST01',
        uom: s.uom || 'DRUM',
        locHubwh: '',
        locBacklog: '',
        locGst01: 'GST01',
        oracleSoh: 0,
        startHubwh: 0,
        startBacklog: 0,
        startGst01: s.openingDrum,
        oracleGst01Soh: s.oracleSohQty ?? s.openingDrum,
        startUnknown: 0,
        unitValue: Number(s.lastPoPrice) || 0,
        isActive: true,
        commodity: 'LUBRICANT & OIL',
      });
    });

    return extras.length ? [...appState.masterParts, ...extras] : appState.masterParts;
  }, [appState.masterParts, appState.lubricantData?.skus, appState.fuelData]);

  const activePartsCount = useMemo(() => getActiveParts(allMasterParts).length, [allMasterParts]);
  const inactivePartsCount = allMasterParts.length - activePartsCount;

  const [statusFilter, setStatusFilter] = useState<'ALL' | 'Y' | 'N'>('ALL');
  const [query, setQuery] = useState(allMasterParts[0]?.itemNumber || '');
  const [showAllMatches, setShowAllMatches] = useState(false);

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
    const q = query.trim();
    if (!q) return scopedMasterParts;
    const matches: typeof scopedMasterParts = [];
    for (let i = 0; i < scopedMasterParts.length; i++) {
      const p = scopedMasterParts[i];
      if (matchesUniversalSearch(q, p) || matchesUniversalSearch(q, getConsPN(p.itemNumber))) {
        matches.push(p);
      }
    }
    return matches;
  }, [scopedMasterParts, query]);

  const selectedPart = useMemo(() => {
    const exact = findPart(scopedMasterParts, query, true);
    if (exact) return exact;
    return matchedParts[0] || null;
  }, [scopedMasterParts, query, matchedParts]);

  const lubeClosingByItem = useMemo(() => {
    const map = new Map<string, { closingDrum: number; openingDrum: number; inDrum: number; outDrum: number; sohValue: number }>();
    if (!appState.lubricantData) return map;
    const res = computeLubeAnalytics(appState.lubricantData);
    res.skuRows.forEach((s) => {
      const k = normalizeItemCode(s.itemNumber);
      const cur = map.get(k) || { closingDrum: 0, openingDrum: 0, inDrum: 0, outDrum: 0, sohValue: 0 };
      map.set(k, {
        closingDrum: cur.closingDrum + s.closingDrum,
        openingDrum: cur.openingDrum + s.openingDrum,
        inDrum: cur.inDrum + s.inDrum,
        outDrum: cur.outDrum + s.outDrum,
        sohValue: cur.sohValue + s.sohValue,
      });
    });
    return map;
  }, [appState.lubricantData]);

  const itemDetails = useMemo(() => {
    if (!selectedPart) return null;
    const key = selectedPart.itemNumber.trim().toUpperCase();
    const hub = computePartStockSummary(appState, selectedPart, 'HUBWH');
    const backlog = computePartStockSummary(appState, selectedPart, 'BACKLOG');
    const gst01 = computePartStockSummary(appState, selectedPart, 'GST01');
    const unknown = computePartStockSummary(appState, selectedPart, 'UNKNOWN');
    const lubeLive = lubeClosingByItem.get(key) || null;
    const isFuelItem =
      (appState.fuelData?.itemNumber && normalizeItemCode(appState.fuelData.itemNumber) === key) ||
      isFuelOrSolarItem(selectedPart);
    const fuelSohL = isFuelItem
      ? (appState.fuelData?.tanks || []).reduce((s, t) => s + (Number(t.sohL) || 0), 0)
      : 0;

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

    const totalSoh = isFuelItem
      ? fuelSohL
      : lubeLive
        ? (hub?.sohFisik || 0) + (backlog?.sohFisik || 0) + lubeLive.closingDrum
        : (hub?.sohFisik || 0) +
          (backlog?.sohFisik || 0) +
          (gst01?.sohFisik || 0) +
          (unknown?.sohFisik || 0);
    const totalAssetVal = isFuelItem
      ? fuelSohL * (Number(appState.fuelData?.poPricePerLiter) || Number(selectedPart.unitValue) || 0)
      : lubeLive
        ? lubeLive.sohValue + ((hub?.sohFisik || 0) + (backlog?.sohFisik || 0)) * (Number(selectedPart.unitValue) || 0)
        : totalSoh * (Number(selectedPart.unitValue) || 0);
    const isActiveSoh = selectedPart.isActive !== false;

    return {
      part: selectedPart,
      isActiveSoh,
      activeFlag: isActiveSoh ? ('Y' as const) : ('N' as const),
      hub,
      backlog,
      gst01,
      unknown,
      lubeLive,
      isFuelItem,
      fuelSohL,
      relatedPRGR,
      totalPoOpenQty,
      movements,
      totalSoh,
      totalAssetVal,
    };
  }, [selectedPart, appState, lubeClosingByItem]);

  return (
    <div className="space-y-5">
      {/* SEARCH HEADER */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-extrabold text-slate-900">
              Find Item &amp; Cek Stok Per Item Number (Acuan Data Master)
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Mengacu pada seluruh <strong className="text-slate-900">Data Master</strong> dengan status <strong className="text-emerald-700">Active (Y)</strong> untuk item terdaftar di SOH Oracle dan <strong className="text-rose-700">Active (N)</strong> untuk item Non-SOH Oracle.
            </p>
          </div>
          <span className="px-3 py-1.5 rounded-xl bg-amber-50 border border-amber-300 text-amber-700 text-xs font-extrabold self-start lg:self-auto whitespace-nowrap">
            {allMasterParts.length} Data Master ({activePartsCount} Y &bull; {inactivePartsCount} N)
          </span>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end">
          <div className="md:col-span-5">
            <label className="block text-[11px] font-bold text-slate-700 uppercase tracking-wider mb-1">
              Item Number / Keyword Pencarian (Data List Validasi &amp; Ketik)
            </label>
            <DataListInput
              value={query}
              onChange={setQuery}
              options={partOptions}
              placeholder="Ketik Item Number (mis. 100215401) atau nama part..."
              className="font-mono font-bold text-amber-700"
            />
          </div>
          <div className="md:col-span-2">
            <label className="block text-[11px] font-bold text-slate-700 uppercase tracking-wider mb-1">
              Status Active (SOH Oracle)
            </label>
            <select
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value as 'ALL' | 'Y' | 'N')}
              className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-xs font-bold text-slate-900"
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
              className="min-h-[44px] px-4 rounded-xl bg-slate-100 hover:bg-slate-200 border border-slate-300 text-xs font-bold text-slate-800 transition"
            >
              Reset Cari
            </button>
          </div>
        </div>

        {/* MATCHED QUICK PICKER (UNLIMITED) */}
        {matchedParts.length > 1 && (
          <div className="pt-2 border-t border-slate-200 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] font-semibold text-slate-500">
              <span>
                Semua item cocok ditemukan ({matchedParts.length.toLocaleString('id-ID')} SKU — pencarian tak terbatas di seluruh kolom):
              </span>
              {matchedParts.length > 24 && (
                <button
                  type="button"
                  onClick={() => setShowAllMatches((v) => !v)}
                  className="text-[#0b6bcb] hover:underline font-bold"
                >
                  {showAllMatches ? 'Ringkas (24 teratas)' : `Tampilkan Semua (${matchedParts.length.toLocaleString('id-ID')})`}
                </button>
              )}
            </div>
            <div className={`flex flex-wrap gap-1.5 overflow-y-auto ${showAllMatches ? 'max-h-60' : 'max-h-24'}`}>
              {(showAllMatches ? matchedParts : matchedParts.slice(0, 24)).map((p) => {
                const active = selectedPart?.itemNumber === p.itemNumber;
                const flag = p.isActive !== false ? 'Y' : 'N';
                return (
                  <button
                    key={p.itemNumber}
                    type="button"
                    onClick={() => setQuery(p.itemNumber)}
                    className={`px-2.5 py-1 rounded-lg text-[11px] font-mono font-bold border transition ${
                      active
                        ? 'bg-[#0b6bcb] text-white border-[#0b6bcb]'
                        : flag === 'N'
                          ? 'bg-rose-50 hover:bg-rose-50 text-rose-800 border-rose-200'
                          : 'bg-slate-50 hover:bg-slate-100 text-slate-800 border-slate-300'
                    }`}
                  >
                    [{flag}] {p.itemNumber} &bull; {p.description.slice(0, 28)}
                  </button>
                );
              })}
            </div>
          </div>
        )}
      </div>

      {!itemDetails ? (
        <div className="bg-white border border-slate-200 rounded-lg p-10 text-center text-sm text-slate-500">
          Tidak ada Item Master yang cocok dengan kata kunci &ldquo;{query}&rdquo;.
        </div>
      ) : (
        <>
          {!itemDetails.isActiveSoh && (
            <div className="bg-rose-50 border border-rose-200 rounded-lg px-4 py-3 text-xs text-rose-800 flex flex-wrap items-center justify-between gap-2">
              <div>
                <strong className="text-rose-700">Status Active: N (Non-Active di SOH Oracle)</strong> — Item ini ada di Data Master, namun tidak termasuk pada upload SOH Oracle terbaru (SOH Oracle = 0).
              </div>
              <span className="px-2.5 py-1 rounded-lg bg-rose-50 border border-rose-200 text-rose-700 font-mono font-black">
                ACTIVE: N
              </span>
            </div>
          )}

          {/* ITEM IDENTITY SUMMARY */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 grid grid-cols-1 xl:grid-cols-12 gap-4 items-center">
            <div className="xl:col-span-7 space-y-2">
              <div className="flex flex-wrap items-center gap-2">
                <span className="px-2.5 py-1 rounded-lg bg-[#0b6bcb] text-white font-mono font-black text-xs">
                  {itemDetails.part.itemNumber}
                </span>
                <span
                  className={`px-2.5 py-1 rounded-lg font-mono font-black text-xs border ${
                    itemDetails.isActiveSoh
                      ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
                      : 'bg-rose-50 border-rose-200 text-rose-700'
                  }`}
                >
                  ACTIVE: {itemDetails.activeFlag} {itemDetails.isActiveSoh ? '(SOH ORACLE)' : '(NON-SOH)'}
                </span>
                <span className="px-2.5 py-1 rounded-lg bg-slate-100 border border-slate-300 text-sky-700 font-mono font-bold text-xs">
                  CONS PN: {getConsPN(itemDetails.part.itemNumber)}
                </span>
                <span className="px-2.5 py-1 rounded-lg bg-slate-100 border border-slate-300 text-slate-700 font-bold text-xs">
                  CAT: {itemDetails.part.catalogue || getMaterialCat3(itemDetails.part.description)}
                </span>
                <span className="px-2.5 py-1 rounded-lg bg-slate-100 border border-slate-300 text-slate-800 font-bold text-xs">
                  UoM: {itemDetails.part.uom}
                </span>
              </div>
              <h3 className="text-lg sm:text-xl font-black text-slate-900">
                {itemDetails.part.description}
              </h3>
              <div className="text-xs text-slate-500">
                Harga Satuan:{' '}
                <span className="font-mono font-bold text-slate-800 tabular-nums">
                  {formatIDR(itemDetails.part.unitValue)}
                </span>
              </div>
            </div>

            <div className="xl:col-span-5 grid grid-cols-3 gap-3">
              <div className="bg-slate-50 border border-slate-200 rounded-xl p-3">
                <div className="text-[10px] font-bold text-slate-500 uppercase">Total SOH Fisik</div>
                <div className="text-2xl font-black text-amber-700 mt-1 tabular-nums">
                  {itemDetails.totalSoh} <span className="text-xs font-semibold text-slate-500">{itemDetails.part.uom}</span>
                </div>
              </div>
              <div className="bg-slate-50 border border-slate-200 rounded-xl p-3">
                <div className="text-[10px] font-bold text-slate-500 uppercase">PO Open Qty</div>
                <div className="text-2xl font-black text-sky-700 mt-1 tabular-nums">
                  {itemDetails.totalPoOpenQty} <span className="text-xs font-semibold text-slate-500">{itemDetails.part.uom}</span>
                </div>
              </div>
              <div className="bg-slate-50 border border-slate-200 rounded-xl p-3">
                <div className="text-[10px] font-bold text-slate-500 uppercase">Total Value</div>
                <div className="text-lg sm:text-xl font-black text-emerald-700 mt-1 tabular-nums truncate">
                  {formatCompactIDR(itemDetails.totalAssetVal)}
                </div>
              </div>
            </div>
          </div>

          {/* SUBINVENTORY STOCK CARDS */}
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
            {/* HUBWH */}
            <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
              <div className="flex items-center justify-between border-b border-slate-200 pb-2.5">
                <div>
                  <div className="text-xs font-black text-amber-700 uppercase tracking-wider">
                    SUBINV: HUBWH
                  </div>
                  <div className="text-[11px] text-slate-500 font-mono">
                    Locator: <strong className="text-slate-900">{itemDetails.hub?.locator || '-'}</strong>
                  </div>
                </div>
                <span
                  className={`px-2 py-0.5 rounded text-[11px] font-extrabold ${
                    itemDetails.hub?.discChek === 'BALANCE'
                      ? 'bg-emerald-50 text-emerald-700'
                      : itemDetails.hub?.discChek === 'PLUS'
                        ? 'bg-amber-50 text-amber-700'
                        : 'bg-rose-50 text-rose-700'
                  }`}
                >
                  {itemDetails.hub?.discChek || 'BALANCE'}
                </span>
              </div>
              <div className="grid grid-cols-2 gap-2 text-xs">
                <div className="bg-slate-50 rounded-xl p-2.5">
                  <div className="text-[10px] text-slate-500">SOH Fisik</div>
                  <div className="text-xl font-black text-slate-900 tabular-nums">
                    {itemDetails.hub?.sohFisik ?? 0}
                  </div>
                </div>
                <div className="bg-slate-50 rounded-xl p-2.5">
                  <div className="text-[10px] text-slate-500">Oracle SOH</div>
                  <div className="text-xl font-black text-sky-700 tabular-nums">
                    {itemDetails.hub?.oracleSoh ?? 0}
                  </div>
                </div>
              </div>
              <div className="flex justify-between text-[11px] text-slate-500 pt-1">
                <span>Start: <strong className="text-slate-800">{itemDetails.hub?.startQty ?? 0}</strong></span>
                <span>GR: <strong className="text-emerald-700">+{itemDetails.hub?.inQty ?? 0}</strong></span>
                <span>GI: <strong className="text-rose-700">-{itemDetails.hub?.outQty ?? 0}</strong></span>
                <span>Disc: <strong className="text-slate-900">{itemDetails.hub?.discSoh ?? 0}</strong></span>
              </div>
            </div>

            {/* BACKLOG */}
            <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
              <div className="flex items-center justify-between border-b border-slate-200 pb-2.5">
                <div>
                  <div className="text-xs font-black text-sky-700 uppercase tracking-wider">
                    SUBINV: BACKLOG
                  </div>
                  <div className="text-[11px] text-slate-500 font-mono">
                    Locator: <strong className="text-slate-900">{itemDetails.backlog?.locator || '-'}</strong>
                  </div>
                </div>
                <span className="px-2 py-0.5 rounded bg-sky-50 text-sky-700 text-[11px] font-bold">
                  Backlog Stock
                </span>
              </div>
              <div className="grid grid-cols-2 gap-2 text-xs">
                <div className="bg-slate-50 rounded-xl p-2.5">
                  <div className="text-[10px] text-slate-500">SOH Fisik BACKLOG</div>
                  <div className="text-xl font-black text-slate-900 tabular-nums">
                    {itemDetails.backlog?.sohFisik ?? 0}
                  </div>
                </div>
                <div className="bg-slate-50 rounded-xl p-2.5">
                  <div className="text-[10px] text-slate-500">Valuasi BACKLOG</div>
                  <div className="text-sm font-black text-emerald-700 mt-1 tabular-nums truncate">
                    {formatCompactIDR(itemDetails.backlog?.stockValue ?? 0)}
                  </div>
                </div>
              </div>
              <div className="flex justify-between text-[11px] text-slate-500 pt-1">
                <span>Start: <strong className="text-slate-800">{itemDetails.backlog?.startQty ?? 0}</strong></span>
                <span>GR: <strong className="text-emerald-700">+{itemDetails.backlog?.inQty ?? 0}</strong></span>
                <span>GI: <strong className="text-rose-700">-{itemDetails.backlog?.outQty ?? 0}</strong></span>
              </div>
            </div>

            {/* FUEL / GST01 (LUBRICANT) OR UNKNOWN */}
            {itemDetails.isFuelItem ? (
              <div className="bg-white border border-sky-200 rounded-lg p-4 space-y-3">
                <div className="flex items-center justify-between border-b border-slate-200 pb-2.5">
                  <div>
                    <div className="text-xs font-black text-sky-700 uppercase tracking-wider">
                      SUBINV: FUEL (SOLAR / GCT-GFT)
                    </div>
                    <div className="text-[11px] text-slate-500 font-mono">
                      Tangki Aktif: <strong className="text-slate-900">{appState.fuelData?.tanks.length || 0} Unit</strong>
                    </div>
                  </div>
                  <span className="px-2 py-0.5 rounded bg-sky-50 text-sky-700 text-[11px] font-bold">
                    LIVE SOH TANGKI
                  </span>
                </div>
                <div className="grid grid-cols-2 gap-2 text-xs">
                  <div className="bg-slate-50 rounded-xl p-2.5">
                    <div className="text-[10px] text-slate-500">Total SOH Solar</div>
                    <div className="text-xl font-black text-slate-900 tabular-nums">
                      {itemDetails.fuelSohL.toLocaleString('id-ID')} L
                    </div>
                  </div>
                  <div className="bg-slate-50 rounded-xl p-2.5">
                    <div className="text-[10px] text-slate-500">Harga PO / Liter</div>
                    <div className="text-lg font-black text-emerald-700 tabular-nums">
                      {formatIDR(appState.fuelData?.poPricePerLiter || 0)}
                    </div>
                  </div>
                </div>
                <div className="flex justify-between text-[11px] text-slate-500 pt-1">
                  <span>Receive: <strong className="text-emerald-700">{(appState.fuelData?.receives || []).filter((r) => r.status !== 'VOID').length}x</strong></span>
                  <span>Refueling: <strong className="text-rose-700">{(appState.fuelData?.refueling || []).filter((r) => r.status !== 'VOID').length}x</strong></span>
                </div>
              </div>
            ) : itemDetails.lubeLive || itemDetails.gst01 ? (
              <div className="bg-white border border-amber-200 rounded-lg p-4 space-y-3">
                <div className="flex items-center justify-between border-b border-slate-200 pb-2.5">
                  <div>
                    <div className="text-xs font-black text-amber-700 uppercase tracking-wider">
                      SUBINV: GST01 (LUBRICANT)
                    </div>
                    <div className="text-[11px] text-slate-500 font-mono">
                      Locator: <strong className="text-slate-900">{itemDetails.gst01?.locator || 'GST01'}</strong>
                    </div>
                  </div>
                  <span className="px-2 py-0.5 rounded bg-amber-500/15 text-amber-700 text-[11px] font-bold">
                    {itemDetails.lubeLive ? 'SYNC LUBRICANT' : itemDetails.gst01?.discChek}
                  </span>
                </div>
                <div className="grid grid-cols-2 gap-2 text-xs">
                  <div className="bg-slate-50 rounded-xl p-2.5">
                    <div className="text-[10px] text-slate-500">SOH Fisik GST01</div>
                    <div className="text-xl font-black text-slate-900 tabular-nums">
                      {itemDetails.lubeLive ? itemDetails.lubeLive.closingDrum : itemDetails.gst01?.sohFisik ?? 0}
                    </div>
                  </div>
                  <div className="bg-slate-50 rounded-xl p-2.5">
                    <div className="text-[10px] text-slate-500">SOH Oracle GST01</div>
                    <div className="text-xl font-black text-amber-700 tabular-nums">
                      {itemDetails.gst01?.oracleSoh ?? 0}
                    </div>
                  </div>
                </div>
                <div className="flex justify-between text-[11px] text-slate-500 pt-1">
                  <span>Start: <strong className="text-slate-800">{itemDetails.lubeLive ? itemDetails.lubeLive.openingDrum : itemDetails.gst01?.startQty ?? 0}</strong></span>
                  <span>GR: <strong className="text-emerald-700">+{itemDetails.lubeLive ? itemDetails.lubeLive.inDrum : itemDetails.gst01?.inQty ?? 0}</strong></span>
                  <span>GI: <strong className="text-rose-700">-{itemDetails.lubeLive ? itemDetails.lubeLive.outDrum : itemDetails.gst01?.outQty ?? 0}</strong></span>
                  <span>Disc: <strong className="text-slate-900">{itemDetails.gst01?.discSoh ?? 0}</strong></span>
                </div>
              </div>
            ) : (
              <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
                <div className="flex items-center justify-between border-b border-slate-200 pb-2.5">
                  <div>
                    <div className="text-xs font-black text-slate-700 uppercase tracking-wider">
                      SUBINV: UNKNOWN
                    </div>
                    <div className="text-[11px] text-slate-500 font-mono">
                      Status Holding / Selisih
                    </div>
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-2 text-xs">
                  <div className="bg-slate-50 rounded-xl p-2.5">
                    <div className="text-[10px] text-slate-500">SOH UNKNOWN</div>
                    <div className="text-xl font-black text-slate-900 tabular-nums">
                      {itemDetails.unknown?.sohFisik ?? 0}
                    </div>
                  </div>
                  <div className="bg-slate-50 rounded-xl p-2.5">
                    <div className="text-[10px] text-slate-500">Start</div>
                    <div className="text-xl font-black text-slate-700 tabular-nums">
                      {itemDetails.unknown?.startQty ?? 0}
                    </div>
                  </div>
                </div>
                <div className="flex justify-between text-[11px] text-slate-500 pt-1">
                  <span>GR: <strong className="text-emerald-700">+{itemDetails.unknown?.inQty ?? 0}</strong></span>
                  <span>GI: <strong className="text-rose-700">-{itemDetails.unknown?.outQty ?? 0}</strong></span>
                </div>
              </div>
            )}
          </div>

          {/* PO / PR-GR & MOVEMENT HISTORY */}
          <div className="grid grid-cols-1 xl:grid-cols-12 gap-4">
            <div className="xl:col-span-5 bg-white border border-slate-200 rounded-lg p-5 space-y-3">
              <h3 className="text-sm font-extrabold text-slate-900">
                Status PO &amp; PR-GR Item Ini ({itemDetails.relatedPRGR.length})
              </h3>
              <div className="overflow-x-auto border border-slate-200 rounded-xl">
                <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                  <thead className="bg-slate-50 text-slate-500">
                    <tr>
                      <th className="py-2 px-3">PO Number</th>
                      <th className="py-2 px-2">Equip</th>
                      <th className="py-2 px-2 text-center">PO</th>
                      <th className="py-2 px-2 text-center">Open</th>
                      <th className="py-2 px-2 text-center">SLA</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {itemDetails.relatedPRGR.length === 0 ? (
                      <tr>
                        <td colSpan={5} className="py-6 text-center text-slate-500">
                          Tidak ada PO di daftar PR-GR untuk item ini.
                        </td>
                      </tr>
                    ) : (
                      itemDetails.relatedPRGR.map((po, idx) => (
                        <tr key={`${po.poNumber}-${idx}`} className="hover:bg-slate-100">
                          <td className="py-2 px-3 font-mono font-bold text-amber-700">
                            {po.poNumber}
                            <div className="text-[10px] text-slate-500 font-normal">{po.msrNumber}</div>
                          </td>
                          <td className="py-2 px-2 text-slate-700 font-semibold">{po.equip}</td>
                          <td className="py-2 px-2 text-center font-mono text-slate-900">{po.qtyPo}</td>
                          <td className="py-2 px-2 text-center font-mono font-black text-sky-700">
                            {po.realQtyOpen}
                          </td>
                          <td className="py-2 px-2 text-center">
                            <span
                              className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                                po.slaStatus === 'ACHIEVE'
                                  ? 'bg-emerald-50 text-emerald-700'
                                  : 'bg-rose-50 text-rose-700'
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

            <div className="xl:col-span-7 bg-white border border-slate-200 rounded-lg p-5 space-y-3">
              <h3 className="text-sm font-extrabold text-slate-900">
                Riwayat Transaksi GR &amp; GI Item Ini ({itemDetails.movements.length})
              </h3>
              <div className="overflow-x-auto border border-slate-200 rounded-xl max-h-80">
                <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                  <thead className="bg-slate-50 text-slate-500 sticky top-0">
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
                  <tbody className="divide-y divide-slate-200">
                    {itemDetails.movements.length === 0 ? (
                      <tr>
                        <td colSpan={7} className="py-6 text-center text-slate-500">
                          Belum ada riwayat GR atau GI untuk item ini.
                        </td>
                      </tr>
                    ) : (
                      itemDetails.movements.map((mv) => (
                        <tr key={mv.id} className="hover:bg-slate-100">
                          <td className="py-2 px-3 font-mono text-slate-700">{mv.date}</td>
                          <td className="py-2 px-2 text-center">
                            <span
                              className={`px-2 py-0.5 rounded font-black text-[10px] ${
                                mv.type === 'GR'
                                  ? 'bg-emerald-50 text-emerald-700'
                                  : 'bg-rose-50 text-rose-700'
                              }`}
                            >
                              {mv.type}
                            </span>
                          </td>
                          <td className="py-2 px-2 font-mono text-slate-800">{mv.subinv}</td>
                          <td className="py-2 px-3 font-mono text-amber-700">{mv.doc}</td>
                          <td className="py-2 px-3 text-slate-700">{mv.party}</td>
                          <td
                            className={`py-2 px-2 text-right font-mono font-black tabular-nums ${
                              mv.type === 'GR' ? 'text-emerald-700' : 'text-rose-700'
                            }`}
                          >
                            {mv.type === 'GR' ? '+' : '-'}
                            {mv.qty} {mv.uom}
                          </td>
                          <td className="py-2 px-3 text-slate-700">{mv.pic}</td>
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
