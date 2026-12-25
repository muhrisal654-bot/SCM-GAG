import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import { Download, Edit3, Upload, X } from 'lucide-react';
import type { AppState, BacklogOverride, PRGRItem } from '../types/warehouse';
import { computePRGRMetrics, formatDisplayDate, formatIDR, matchesUniversalSearch, normSubinv } from '../data/defaults';
import { BACKLOG_HEADERS } from '../utils/excel';
import { executePrintDocument } from '../utils/printHelper';

interface BacklogReportTabProps {
  appState: AppState;
  isViewer?: boolean;
  onSaveBacklogOverride?: (key: string, patch: BacklogOverride) => void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

interface BacklogRow {
  rowKey: string;
  itemNumber: string;
  description: string;
  qtySystem: number;
  qtyOrder: number;
  msrRcv: number;
  actQty: number;
  disc: number;
  uom: string;
  subInventory: string;
  noMsr: string;
  issuedQtyMatched: number;
  remainingQty: number;
  msrStatus: 'Not Issued' | 'Partial Process' | 'Closed';
  noPo: string;
  receiptDate: string;
  agingDay: number;
  price: number;
  totalPrice: number;
  locator: string;
  priorityStatus: string;
  noUnit: string;
  year: string;
  workOrderNo: string;
  maintenanceInstallDate: string;
}

function daysBetweenToday(isoDate: string): number {
  if (!isoDate) return 0;
  const parsed = Date.parse(isoDate);
  if (Number.isNaN(parsed)) return 0;
  return Math.max(0, Math.floor((Date.now() - parsed) / 86400000));
}

export const BacklogReportTab: React.FC<BacklogReportTabProps> = ({
  appState,
  isViewer = false,
  onSaveBacklogOverride,
  showToast,
}) => {
  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState<'ACTIVE' | 'PARTIAL' | 'CLOSED' | 'ALL'>('ACTIVE');
  const [showAllRows, setShowAllRows] = useState(false);
  const [editingRow, setEditingRow] = useState<BacklogRow | null>(null);
  const [editWo, setEditWo] = useState('');
  const [editInstallDate, setEditInstallDate] = useState('');

  const prgrMetrics = useMemo(
    () => computePRGRMetrics(appState),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [appState.prgrList, appState.grTransactions, appState.sohSyncDate]
  );

  const backlogRows = useMemo<BacklogRow[]>(() => {
    const baselineEpoch = appState.sohBaselineEpoch;
    const hasOracleRows = Boolean(appState.sohSourceRowCount);

    // 1. Live SOH & Master lookup map
    const masterMap = new Map<
      string,
      {
        description: string;
        uom: string;
        locator: string;
        sohSystem: number;
        unitValue: number;
        msrPriority: string;
      }
    >();

    appState.masterParts.forEach((p) => {
      if (p.isActive === false) return;
      const key = String(p.itemNumber || '').trim().toUpperCase();
      if (!key) return;
      const hub = Number(p.oracleSoh) || 0;
      const bac = Number(p.oracleBacklogSoh ?? p.startBacklog) || 0;
      const gst = Number(p.oracleGst01Soh ?? p.startGst01) || 0;
      const unk = Number(p.startUnknown) || 0;
      const startSum =
        (Number(p.startHubwh) || 0) +
        (Number(p.startBacklog) || 0) +
        (Number(p.startGst01) || 0) +
        unk;
      const sohSystem =
        hasOracleRows || hub > 0 || bac > 0 || gst > 0 ? hub + bac + gst + unk : startSum;

      masterMap.set(key, {
        description: p.description || '',
        uom: p.uom || 'Ea',
        locator: p.locBacklog || p.locHubwh || '-',
        sohSystem,
        unitValue: Number(p.unitValue) || Number(p.listPrice) || 0,
        msrPriority: p.msrPriority || '',
      });
    });

    // Adjust live SOH with GR/GI after baseline
    appState.grTransactions.forEach((g) => {
      if (g.status === 'VOID') return;
      if (baselineEpoch && (g.createdEpoch ?? 0) <= baselineEpoch) return;
      const key = String(g.itemNumber || '').trim().toUpperCase();
      const cur = masterMap.get(key);
      if (cur) cur.sohSystem += Number(g.qty) || 0;
    });
    appState.giTransactions.forEach((g) => {
      if (g.status === 'VOID') return;
      if (baselineEpoch && (g.createdEpoch ?? 0) <= baselineEpoch) return;
      const key = String(g.itemNumber || '').trim().toUpperCase();
      const cur = masterMap.get(key);
      if (cur) cur.sohSystem -= Number(g.qty) || 0;
    });

    // 2. Last GR price map fallback (latest non-void GR with price > 0)
    const lastGrPriceMap = new Map<string, number>();
    [...appState.grTransactions]
      .filter((g) => g.status !== 'VOID' && (Number(g.price) || 0) > 0)
      .sort((a, b) => (a.date || '').localeCompare(b.date || ''))
      .forEach((g) => {
        const key = String(g.itemNumber || '').trim().toUpperCase();
        const qty = Number(g.qty) || 1;
        const unit = Number(g.price) > 0 ? Number(g.price) / (qty > 0 ? qty : 1) : 0;
        if (key && unit > 0) lastGrPriceMap.set(key, unit);
      });

    // 3. PR-GR lookup map
    const prgrByPoItem = new Map<string, ReturnType<typeof computePRGRMetrics>[number]>();
    const prgrByMsrItem = new Map<string, ReturnType<typeof computePRGRMetrics>[number]>();
    const prgrByItem = new Map<string, ReturnType<typeof computePRGRMetrics>[number]>();
    prgrMetrics.forEach((r) => {
      const poK = String(r.poNumber || '').trim().toUpperCase();
      const msrK = String(r.msrNumber || '').trim().toUpperCase();
      const itemK = String(r.itemNumber || '').trim().toUpperCase();
      if (poK && itemK) prgrByPoItem.set(`${poK}::${itemK}`, r);
      if (msrK && itemK) prgrByMsrItem.set(`${msrK}::${itemK}`, r);
      if (itemK && !prgrByItem.has(itemK)) prgrByItem.set(itemK, r);
    });

    const activeGi = appState.giTransactions.filter((g) => g.status !== 'VOID');
    const overrides = appState.backlogOverrides || {};

    // 4. Every GR with Subinventory BACKLOG enters Monitoring Backlog automatically
    const backlogGrs = appState.grTransactions.filter(
      (g) => g.status !== 'VOID' && normSubinv(g.subinv) === 'BACKLOG'
    );

    const rows: BacklogRow[] = backlogGrs.map((gr) => {
      const itemKey = String(gr.itemNumber || '').trim().toUpperCase();
      const poKey = String(gr.poNumber || '').trim().toUpperCase();
      const msrKey = String(gr.msrNumber || '').trim().toUpperCase();
      const m = masterMap.get(itemKey);

      const linked: (PRGRItem & { receivedQty?: number }) | undefined =
        (poKey && poKey !== '-' ? prgrByPoItem.get(`${poKey}::${itemKey}`) : undefined) ||
        (msrKey && msrKey !== '-' ? prgrByMsrItem.get(`${msrKey}::${itemKey}`) : undefined) ||
        prgrByItem.get(itemKey);

      const actQty = Number(gr.qty) || 0;
      const qtyOrder = Number(linked?.qtyPo) || actQty;
      const msrRcv =
        typeof linked?.receivedQty === 'number' && linked.receivedQty > 0
          ? linked.receivedQty
          : actQty;
      const disc = msrRcv - actQty;

      // Price: PO price from PR-GR first, fallback Last GR price, fallback master unit value
      const poPrice = Number(linked?.unitCost) || 0;
      const grUnitPrice =
        actQty > 0 && (Number(gr.price) || 0) > 0 ? Number(gr.price) / actQty : 0;
      const price =
        poPrice > 0
          ? poPrice
          : lastGrPriceMap.get(itemKey) || grUnitPrice || m?.unitValue || 0;

      // Match GI by (No. MSR + Item Number) OR GI remarks mentioning No. MSR (+ same item)
      const issuedQtyMatched = activeGi.reduce((sum, gi) => {
        if (String(gi.itemNumber || '').trim().toUpperCase() !== itemKey) return sum;
        const giDoc = String(gi.docNumber || '').trim().toUpperCase();
        const giRem = String(gi.remarks || '').trim().toUpperCase();
        const msrMatches =
          msrKey && msrKey !== '-' && (giDoc === msrKey || giDoc.includes(msrKey) || giRem.includes(msrKey));
        if (msrMatches) return sum + (Number(gi.qty) || 0);
        return sum;
      }, 0);

      const remainingQty = Math.max(0, actQty - issuedQtyMatched);
      const msrStatus: BacklogRow['msrStatus'] =
        issuedQtyMatched >= actQty && actQty > 0
          ? 'Closed'
          : issuedQtyMatched > 0
            ? 'Partial Process'
            : 'Not Issued';

      const prioRaw = String(gr.priority || linked?.priority || m?.msrPriority || 'P2')
        .trim()
        .toUpperCase()
        .replace(/^P/, '');
      const priorityStatus = prioRaw ? `P${prioRaw}` : 'P2';
      const noUnit = String(gr.equipment || linked?.equip || '-').trim().toUpperCase() || '-';
      const receiptDate = gr.date || '';
      const year = receiptDate ? receiptDate.slice(0, 4) : '';
      const rowKey = `${msrKey || poKey || gr.id}::${itemKey}`;
      const ov = overrides[rowKey] || overrides[gr.id];

      return {
        rowKey,
        itemNumber: gr.itemNumber,
        description: gr.description || m?.description || linked?.description || '-',
        qtySystem: Math.max(0, m?.sohSystem ?? 0),
        qtyOrder,
        msrRcv,
        actQty,
        disc,
        uom: gr.uom || m?.uom || 'Ea',
        subInventory: 'BACKLOG',
        noMsr: gr.msrNumber || linked?.msrNumber || '-',
        issuedQtyMatched,
        remainingQty,
        msrStatus,
        noPo: gr.poNumber || linked?.poNumber || '-',
        receiptDate,
        agingDay: daysBetweenToday(receiptDate),
        price,
        totalPrice: actQty * price,
        locator: m?.locator || '-',
        priorityStatus,
        noUnit,
        year,
        workOrderNo: ov?.workOrderNo ?? gr.workOrderNo ?? '',
        maintenanceInstallDate: ov?.maintenanceInstallDate ?? gr.maintenanceInstallDate ?? '',
      };
    });

    return rows.sort((a, b) => (b.receiptDate || '').localeCompare(a.receiptDate || ''));
  }, [
    appState.masterParts,
    appState.grTransactions,
    appState.giTransactions,
    appState.sohBaselineEpoch,
    appState.sohSourceRowCount,
    appState.backlogOverrides,
    prgrMetrics,
  ]);

  const filteredRows = useMemo(() => {
    return backlogRows.filter((r) => {
      if (statusFilter === 'ACTIVE' && r.msrStatus === 'Closed') return false;
      if (statusFilter === 'PARTIAL' && r.msrStatus !== 'Partial Process') return false;
      if (statusFilter === 'CLOSED' && r.msrStatus !== 'Closed') return false;
      if (searchQuery.trim() && !matchesUniversalSearch(searchQuery, r)) {
        return false;
      }
      return true;
    });
  }, [backlogRows, statusFilter, searchQuery]);

  const stats = useMemo(() => {
    const active = backlogRows.filter((r) => r.msrStatus !== 'Closed');
    const partial = backlogRows.filter((r) => r.msrStatus === 'Partial Process');
    const closed = backlogRows.filter((r) => r.msrStatus === 'Closed');
    const activeVal = active.reduce((s, r) => s + r.totalPrice, 0);
    return { active: active.length, partial: partial.length, closed: closed.length, activeVal };
  }, [backlogRows]);

  const handleExportExcel = () => {
    const aoa: unknown[][] = [BACKLOG_HEADERS];
    filteredRows.forEach((r, idx) => {
      aoa.push([
        idx + 1,
        r.itemNumber,
        r.description,
        r.qtySystem,
        r.qtyOrder,
        r.msrRcv,
        r.actQty,
        r.disc,
        r.uom,
        r.subInventory,
        r.noMsr,
        r.msrStatus === 'Partial Process'
          ? `Partial Process (Issued ${r.issuedQtyMatched}/${r.actQty})`
          : r.msrStatus,
        r.noPo,
        formatDisplayDate(r.receiptDate),
        r.agingDay,
        r.price,
        r.totalPrice,
        r.locator,
        r.priorityStatus,
        r.noUnit,
        r.year,
        r.workOrderNo,
        r.maintenanceInstallDate,
      ]);
    });
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, 'MONITORING_BACKLOG');
    XLSX.writeFile(wb, `Monitoring_Backlog_GAG_${appState.sohSyncDate || 'LATEST'}.xlsx`);
    showToast(`Berhasil mengunduh ${filteredRows.length} baris Monitoring Backlog (.xlsx).`, 'success');
  };

  const handleImportOverrides = async (file: File) => {
    try {
      if (file.size > 30 * 1024 * 1024) {
        showToast('Ukuran file Excel melebihi batas aman 30 MB.', 'error');
        return;
      }
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellFormula: false, cellStyles: false, cellHTML: false });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '' });
      let updated = 0;
      rows.forEach((row) => {
        const msr = String(row['No. MSR'] || row['NO MSR'] || '').trim().toUpperCase();
        const item = String(row['Item Number'] || row['ITEM NUMBER'] || '').trim().toUpperCase();
        const wo = String(row['No. Work Order'] || row['NO WORK ORDER'] || '').trim();
        const installDate = String(row['Maintenance Install Date'] || '').trim();
        if (!item || (!wo && !installDate)) return;
        const key = `${msr || '-'}::${item}`;
        onSaveBacklogOverride?.(key, {
          workOrderNo: wo || undefined,
          maintenanceInstallDate: installDate || undefined,
        });
        updated++;
      });
      showToast(`Import Backlog selesai: ${updated} baris Work Order / Install Date diperbarui.`, 'success');
    } catch (err) {
      showToast('Gagal import Backlog Excel: ' + (err as Error).message, 'error');
    }
  };

  const openEdit = (row: BacklogRow) => {
    setEditingRow(row);
    setEditWo(row.workOrderNo || '');
    setEditInstallDate(row.maintenanceInstallDate || '');
  };

  const saveEdit = () => {
    if (!editingRow) return;
    onSaveBacklogOverride?.(editingRow.rowKey, {
      workOrderNo: editWo.trim().toUpperCase(),
      maintenanceInstallDate: editInstallDate.trim(),
    });
    showToast(`Work Order & Maintenance Install Date untuk ${editingRow.itemNumber} tersimpan.`, 'success');
    setEditingRow(null);
  };

  return (
    <div className="space-y-4">
      <div id="printable-backlog-report" className="bg-white border border-slate-200 rounded-lg p-5 space-y-4 shadow-xs">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-extrabold text-slate-900">
              Monitoring Backlog (Otomatis dari GR SubInv BACKLOG &amp; Terhubung GI)
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Semua GR bersubinventory <strong className="text-amber-700">BACKLOG</strong> masuk otomatis. Saat No. MSR + Item Number tercatat di{' '}
              <strong className="text-violet-700">Goods Issued (No. Dokumen / Remarks)</strong>, status berubah otomatis ke{' '}
              <strong className="text-amber-700">Partial Process</strong> atau <strong className="text-emerald-700">Closed</strong>.
            </p>
          </div>
          <div className="flex flex-wrap gap-2 no-print">
            {!isViewer && onSaveBacklogOverride && (
              <label className="inline-flex items-center gap-1.5 min-h-[36px] px-3 py-1.5 rounded-md bg-slate-100 hover:bg-slate-200 border border-slate-300 text-slate-800 font-semibold text-xs cursor-pointer">
                <Upload className="w-3.5 h-3.5" />
                Import Backlog (.xlsx)
                <input
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    e.target.value = '';
                    if (f) void handleImportOverrides(f);
                  }}
                />
              </label>
            )}
            <button
              type="button"
              onClick={handleExportExcel}
              className="inline-flex items-center gap-1.5 min-h-[36px] px-3.5 py-1.5 rounded-md bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-xs"
            >
              <Download className="w-3.5 h-3.5" />
              Export Backlog (23 Kolom)
            </button>
            <button
              type="button"
              onClick={() =>
                executePrintDocument({
                  targetSelector: '#printable-backlog-report',
                  documentTitle: 'Monitoring Backlog - Site GAG',
                })
              }
              className="min-h-[36px] px-3.5 py-1.5 rounded-md bg-[#0b6bcb] hover:bg-[#0959a8] text-white font-semibold text-xs"
            >
              Print / PDF
            </button>
          </div>
        </div>

        {/* Summary Cards */}
        <div className="grid grid-cols-1 sm:grid-cols-4 gap-3">
          <div className="bg-slate-50 border border-slate-200 rounded-lg p-3.5">
            <div className="text-[11px] font-semibold text-slate-500">Backlog Aktif</div>
            <div className="text-xl font-bold text-slate-900 tabular-nums mt-0.5">{stats.active} Item</div>
          </div>
          <div className="bg-amber-50 border border-amber-200 rounded-lg p-3.5">
            <div className="text-[11px] font-semibold text-amber-800">Partial Process</div>
            <div className="text-xl font-bold text-amber-700 tabular-nums mt-0.5">{stats.partial} Item</div>
          </div>
          <div className="bg-emerald-50 border border-emerald-200 rounded-lg p-3.5">
            <div className="text-[11px] font-semibold text-emerald-800">Closed (Sudah Issued)</div>
            <div className="text-xl font-bold text-emerald-700 tabular-nums mt-0.5">{stats.closed} Item</div>
          </div>
          <div className="bg-slate-50 border border-slate-200 rounded-lg p-3.5">
            <div className="text-[11px] font-semibold text-slate-500">Nilai Backlog Aktif</div>
            <div className="text-lg font-bold text-rose-700 font-mono tabular-nums mt-0.5">
              {formatIDR(stats.activeVal)}
            </div>
          </div>
        </div>

        {/* Controls */}
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 no-print">
          <div className="inline-flex bg-slate-100 border border-slate-200 rounded-lg p-0.5 self-start">
            {(
              [
                { id: 'ACTIVE', label: 'Aktif (Belum Closed)' },
                { id: 'PARTIAL', label: 'Partial Process' },
                { id: 'CLOSED', label: 'History Closed' },
                { id: 'ALL', label: 'Semua' },
              ] as const
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setStatusFilter(opt.id)}
                className={`px-3 py-1 rounded-md text-[11px] font-bold transition ${
                  statusFilter === opt.id
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Cari Item, MSR, PO, Unit, WO..."
            className="min-h-[36px] bg-white border border-slate-300 rounded-md px-3 text-xs text-slate-900 w-64"
          />
        </div>

        {filteredRows.length > 600 && (
          <div className="flex items-center justify-between text-[11px] bg-sky-50 border border-sky-200 rounded-md px-3 py-1.5 text-sky-900">
            <span>
              Menampilkan {showAllRows ? filteredRows.length.toLocaleString('id-ID') : '600'} dari{' '}
              <strong>{filteredRows.length.toLocaleString('id-ID')}</strong> baris hasil pencarian.
            </span>
            <button
              type="button"
              onClick={() => setShowAllRows((v) => !v)}
              className="font-bold text-[#0b6bcb] hover:underline"
            >
              {showAllRows ? 'Ringkas (600 Baris)' : 'Tampilkan Semua Baris'}
            </button>
          </div>
        )}

        {/* Exact 23-Column Excel Table */}
        <div className="overflow-x-auto border border-slate-300 rounded-lg max-h-[580px]">
          <table className="w-full text-left border-collapse text-[11px] whitespace-nowrap">
            <thead className="sticky top-0 z-10">
              <tr className="bg-[#0b3558] text-white">
                {BACKLOG_HEADERS.map((h) => (
                  <th key={h} className="py-2 px-2.5 border-r border-white/15 font-bold">
                    {h}
                  </th>
                ))}
                {!isViewer && onSaveBacklogOverride && (
                  <th className="py-2 px-2.5 text-center font-bold sticky right-0 bg-[#0b3558]">
                    Aksi
                  </th>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200 bg-white">
              {filteredRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={BACKLOG_HEADERS.length + (!isViewer && onSaveBacklogOverride ? 1 : 0)}
                    className="py-8 text-center text-slate-500"
                  >
                    Belum ada baris Monitoring Backlog untuk filter ini. Input GR dengan Subinventory{' '}
                    <strong>BACKLOG</strong> agar otomatis muncul di sini.
                  </td>
                </tr>
              ) : (
                (showAllRows ? filteredRows : filteredRows.slice(0, 600)).map((r, i) => (
                  <tr key={r.rowKey + '-' + i} className="hover:bg-sky-50/50">
                    <td className="py-1.5 px-2.5 border-r border-slate-200 text-center text-slate-500 font-mono">
                      {i + 1}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 font-mono font-bold text-slate-900">
                      {r.itemNumber}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 text-slate-700 max-w-[220px] truncate">
                      {r.description}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 text-right font-mono tabular-nums">
                      {r.qtySystem}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 text-right font-mono tabular-nums">
                      {r.qtyOrder}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 text-right font-mono tabular-nums">
                      {r.msrRcv}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 text-right font-mono font-bold text-sky-700 tabular-nums">
                      {r.actQty}
                    </td>
                    <td
                      className={`py-1.5 px-2.5 border-r border-slate-200 text-right font-mono font-bold tabular-nums ${
                        r.disc !== 0 ? 'text-rose-700 bg-rose-50/40' : 'text-slate-600'
                      }`}
                    >
                      {r.disc}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200">{r.uom}</td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 font-bold text-amber-700">
                      {r.subInventory}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 font-mono font-bold text-slate-900">
                      {r.noMsr}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200">
                      <span
                        className={`px-2 py-0.5 rounded font-bold text-[10px] ${
                          r.msrStatus === 'Closed'
                            ? 'bg-emerald-50 border border-emerald-200 text-emerald-700'
                            : r.msrStatus === 'Partial Process'
                              ? 'bg-amber-100 border border-amber-300 text-amber-800'
                              : 'bg-slate-100 border border-slate-200 text-slate-700'
                        }`}
                      >
                        {r.msrStatus === 'Partial Process'
                          ? `Partial Process (${r.issuedQtyMatched}/${r.actQty})`
                          : r.msrStatus}
                      </span>
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 font-mono text-amber-700">
                      {r.noPo}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 font-mono">
                      {formatDisplayDate(r.receiptDate)}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 text-center font-mono">
                      {r.agingDay} Hari
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 text-right font-mono tabular-nums">
                      {formatIDR(r.price)}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 text-right font-mono font-bold tabular-nums">
                      {formatIDR(r.totalPrice)}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 font-mono">{r.locator}</td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 text-center font-bold text-amber-700">
                      {r.priorityStatus}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 font-mono">{r.noUnit}</td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 font-mono text-center">
                      {r.year}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 font-mono text-violet-700 font-semibold">
                      {r.workOrderNo || '-'}
                    </td>
                    <td className="py-1.5 px-2.5 border-r border-slate-200 font-mono text-violet-700">
                      {r.maintenanceInstallDate || '-'}
                    </td>
                    {!isViewer && onSaveBacklogOverride && (
                      <td className="py-1 px-2 text-center sticky right-0 bg-white border-l border-slate-200">
                        <button
                          type="button"
                          onClick={() => openEdit(r)}
                          className="inline-flex items-center gap-1 px-2 py-1 rounded bg-amber-100 hover:bg-[#0b6bcb] text-amber-800 hover:text-white font-bold text-[10px] transition"
                        >
                          <Edit3 className="w-3 h-3" />
                          Edit
                        </button>
                      </td>
                    )}
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Edit WO & Install Date Modal */}
      {editingRow && (
        <div className="fixed inset-0 z-50 bg-slate-900/45 flex items-center justify-center p-4">
          <div className="bg-white border border-slate-200 rounded-xl shadow-xl w-full max-w-md p-5 space-y-4">
            <div className="flex items-start justify-between gap-2">
              <div>
                <h3 className="text-sm font-extrabold text-slate-900">
                  Edit Data Backlog — {editingRow.itemNumber}
                </h3>
                <p className="text-[11px] text-slate-500">
                  MSR: {editingRow.noMsr} &bull; PO: {editingRow.noPo}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setEditingRow(null)}
                className="p-1 rounded hover:bg-slate-100 text-slate-500"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="space-y-3 text-xs">
              <div>
                <label className="block font-bold text-slate-700 mb-1">No. Work Order</label>
                <input
                  type="text"
                  value={editWo}
                  onChange={(e) => setEditWo(e.target.value)}
                  placeholder="Contoh: WO-2026-00123"
                  className="w-full h-9 border border-slate-300 rounded-md px-3 font-mono uppercase"
                />
              </div>
              <div>
                <label className="block font-bold text-slate-700 mb-1">
                  Maintenance Install Date
                </label>
                <input
                  type="date"
                  value={editInstallDate}
                  onChange={(e) => setEditInstallDate(e.target.value)}
                  className="w-full h-9 border border-slate-300 rounded-md px-3 font-mono"
                />
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button
                type="button"
                onClick={() => setEditingRow(null)}
                className="px-3.5 py-1.5 rounded-md bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold text-xs"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={saveEdit}
                className="px-4 py-1.5 rounded-md bg-[#0b6bcb] hover:bg-[#0959a8] text-white font-semibold text-xs"
              >
                Simpan
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
