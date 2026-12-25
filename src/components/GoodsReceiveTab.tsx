import React, { useEffect, useMemo, useState } from 'react';
import { Download, Plus, Trash2, Copy, Save } from 'lucide-react';
import {
  SUBINV_OPTIONS,
  TRANSPORT_OPTIONS,
  diffDays,
  formatIDR,
  getPriorityRule,
  getTodayIsoDate,
  isFuelOrSolarItem,
  isServerAdminAccount,
  matchesUniversalSearch,
  normSubinv,
  normalizeItemCode,
} from '../data/defaults';
import type { AppState, GRTransaction, UserAccount } from '../types/warehouse';
import { downloadDatasetTemplate } from '../utils/excel';
import { STANDARD_GAG_TANK_CODES } from '../utils/fuelEngine';
import { resolveItemReference, suggestSubinvForItem } from '../utils/itemSync';
import { FormIntegrityBanner } from './FormIntegrityBanner';

interface GoodsReceiveTabProps {
  appState: AppState;
  currentUser: UserAccount | null;
  isOnlineReady: boolean;
  offlineReason?: string;
  isSubmitting?: boolean;
  onConnectCloud?: () => void;
  prefillData?: { po: string; msr: string; item: string; qty: number } | null;
  onClearPrefill: () => void;
  onSubmitGR: (tx: GRTransaction) => Promise<boolean> | boolean | void;
  onOpenEdit: (id: string) => void;
  onRequestVoid: (id: string) => void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

interface GRRowDraft {
  rowKey: string;
  date: string;
  subinv: string;
  tankCode: string;
  suratJalan: string;
  poNumber: string;
  msrNumber: string;
  itemNumber: string;
  qty: string;
  transportasi: string;
  prosesBy: string;
}

function makeEmptyRow(date: string, prosesBy: string, seq: number): GRRowDraft {
  return {
    rowKey: `gr-row-${Date.now()}-${seq}`,
    date,
    subinv: 'HUBWH',
    tankCode: 'GCT01',
    suratJalan: '',
    poNumber: '',
    msrNumber: '',
    itemNumber: '',
    qty: '',
    transportasi: 'KAPAL / LCT',
    prosesBy,
  };
}

export const GoodsReceiveTab: React.FC<GoodsReceiveTabProps> = ({
  appState,
  currentUser,
  isOnlineReady,
  offlineReason,
  isSubmitting = false,
  onConnectCloud,
  prefillData,
  onClearPrefill,
  onSubmitGR,
  onOpenEdit,
  onRequestVoid,
  showToast,
}) => {
  const isViewer = currentUser?.role === 'VIEWER';
  const isWriteLocked = isViewer || !isOnlineReady || isSubmitting;
  const isLockedUser = Boolean(currentUser?.name && !isServerAdminAccount(currentUser));
  const defaultDate = appState.sohSyncDate || getTodayIsoDate();
  const defaultPic = currentUser?.name ? currentUser.name : appState.warehouseStaff[0] || 'MUH. RISAL';

  const [rows, setRows] = useState<GRRowDraft[]>(() => [makeEmptyRow(defaultDate, defaultPic, 1)]);
  const [seq, setSeq] = useState(2);
  const [savingBatch, setSavingBatch] = useState(false);

  const [searchLog, setSearchLog] = useState('');
  const [filterDate, setFilterDate] = useState('');

  useEffect(() => {
    if (isLockedUser && currentUser?.name) {
      setRows((prev) => prev.map((r) => ({ ...r, prosesBy: currentUser.name })));
    }
  }, [isLockedUser, currentUser]);

  useEffect(() => {
    if (prefillData) {
      setRows((prev) => {
        const first = prev[0] || makeEmptyRow(defaultDate, defaultPic, seq);
        const updatedFirst: GRRowDraft = {
          ...first,
          poNumber: prefillData.po,
          msrNumber: prefillData.msr,
          itemNumber: prefillData.item,
          qty: String(prefillData.qty),
        };
        return [updatedFirst, ...prev.slice(1)];
      });
      onClearPrefill();
    }
  }, [prefillData, onClearPrefill, defaultDate, defaultPic, seq]);

  const grPartOptions = useMemo(() => {
    const seen = new Set<string>();
    const list: { itemNumber: string; description: string }[] = [];
    const pushOpt = (itemNumber: string, description: string) => {
      const k = normalizeItemCode(itemNumber);
      if (!k || seen.has(k)) return;
      seen.add(k);
      list.push({ itemNumber: k, description });
    };
    if (appState.fuelData?.itemNumber) {
      pushOpt(appState.fuelData.itemNumber, 'SOLAR / HSD FUEL OIL (FUEL STATION)');
    }
    pushOpt('SOLAR-HSD', 'SOLAR / BIOSOLAR / HSD FUEL OIL (BBM SITE GAG)');
    (appState.lubricantData?.skus || []).forEach((s) => pushOpt(s.itemNumber, s.description));
    appState.masterParts.forEach((p) => pushOpt(p.itemNumber, p.description));
    appState.prgrList.forEach((r) => pushOpt(r.itemNumber, r.description));
    return list;
  }, [appState.masterParts, appState.lubricantData?.skus, appState.fuelData?.itemNumber, appState.prgrList]);

  const uniquePOs = useMemo(
    () => Array.from(new Set(appState.prgrList.map((r) => r.poNumber).filter(Boolean))),
    [appState.prgrList]
  );
  const uniqueMSRs = useMemo(
    () => Array.from(new Set(appState.prgrList.map((r) => r.msrNumber).filter(Boolean))),
    [appState.prgrList]
  );

  const findPrMatch = (po: string, msr: string) => {
    const poKey = po.trim().toUpperCase();
    const msrKey = msr.trim().toUpperCase();
    if (!poKey) return undefined;
    return (
      appState.prgrList.find(
        (r) => String(r.poNumber).toUpperCase() === poKey && String(r.msrNumber).toUpperCase() === msrKey
      ) || appState.prgrList.find((r) => String(r.poNumber).toUpperCase() === poKey)
    );
  };

  const updateCell = <K extends keyof GRRowDraft>(rowKey: string, field: K, value: GRRowDraft[K]) => {
    setRows((prev) =>
      prev.map((r) => {
        if (r.rowKey !== rowKey) return r;
        const next = { ...r, [field]: value };
        // Auto-fill MSR & Item Number when PO matches PR-GR
        if (field === 'poNumber') {
          const found = appState.prgrList.find(
            (p) => p.poNumber.toUpperCase() === String(value).trim().toUpperCase()
          );
          if (found) {
            if (!next.msrNumber && found.msrNumber) next.msrNumber = found.msrNumber;
            if (!next.itemNumber && found.itemNumber) {
              next.itemNumber = found.itemNumber;
              next.subinv = suggestSubinvForItem(appState, found.itemNumber, next.subinv);
            }
          }
        }
        if (field === 'itemNumber') {
          const itemStr = String(value).trim();
          if (itemStr) {
            next.subinv = suggestSubinvForItem(appState, itemStr, next.subinv);
          }
        }
        return next;
      })
    );
  };

  const addRow = () => {
    const last = rows[rows.length - 1];
    setRows((prev) => [
      ...prev,
      {
        ...makeEmptyRow(last?.date || defaultDate, defaultPic, seq),
        subinv: last?.subinv || 'HUBWH',
        suratJalan: last?.suratJalan || '',
        transportasi: last?.transportasi || 'KAPAL / LCT',
        prosesBy: isLockedUser ? defaultPic : last?.prosesBy || defaultPic,
      },
    ]);
    setSeq((n) => n + 1);
  };

  const duplicateLastRow = () => {
    const last = rows[rows.length - 1];
    if (!last) return addRow();
    setRows((prev) => [
      ...prev,
      {
        ...last,
        rowKey: `gr-row-${Date.now()}-${seq}`,
        itemNumber: '',
        qty: '',
      },
    ]);
    setSeq((n) => n + 1);
  };

  const removeRow = (rowKey: string) => {
    if (rows.length <= 1) {
      setRows([makeEmptyRow(defaultDate, defaultPic, seq)]);
      setSeq((n) => n + 1);
      return;
    }
    setRows((prev) => prev.filter((r) => r.rowKey !== rowKey));
  };

  const handleSaveAll = async (e: React.FormEvent) => {
    e.preventDefault();
    if (isViewer) {
      showToast('Akun Viewer hanya dapat melihat dan memfilter data.', 'error');
      return;
    }
    if (!isOnlineReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung. Input GR dikunci.', 'error');
      return;
    }
    if (isSubmitting || savingBatch) return;

    const filledRows = rows.filter(
      (r) => r.itemNumber.trim() || r.poNumber.trim() || r.suratJalan.trim() || r.qty.trim()
    );
    if (!filledRows.length) {
      showToast('Isi minimal 1 baris transaksi GR pada tabel Excel di atas.', 'error');
      return;
    }

    const validPayloads: { rowKey: string; tx: GRTransaction }[] = [];
    const seenBatchKeys = new Set<string>();
    const nowEpoch = Date.now();

    for (let i = 0; i < filledRows.length; i++) {
      const r = filledRows[i];
      const lineNo = rows.findIndex((x) => x.rowKey === r.rowKey) + 1;
      const sjClean = r.suratJalan.trim().toUpperCase();
      const poClean = r.poNumber.trim().toUpperCase();
      const subClean = normSubinv(r.subinv.trim().toUpperCase() || 'HUBWH') || 'HUBWH';
      const resolvedItem = resolveItemReference(appState, r.itemNumber, subClean);
      const qNum = Number(r.qty);

      if (!sjClean) {
        showToast(`Baris ${lineNo}: NO SURAT JALAN wajib diisi.`, 'error');
        return;
      }
      if (!poClean) {
        showToast(`Baris ${lineNo}: PO / CASH wajib diisi.`, 'error');
        return;
      }
      if (!resolvedItem) {
        showToast(
          `Baris ${lineNo}: ITEM NUMBER "${r.itemNumber}" tidak ditemukan di Item Master / PR-GR / Lube / Fuel.`,
          'error'
        );
        return;
      }
      if (!Number.isFinite(qNum) || qNum <= 0) {
        showToast(`Baris ${lineNo}: QTY RECEIVED harus lebih dari 0.`, 'error');
        return;
      }

      const prMatch = findPrMatch(poClean, r.msrNumber);
      const prPreview =
        poClean === 'CASH SORONG'
          ? 'CASH SORONG'
          : prMatch
            ? prMatch.prNumber
            : 'MANUAL';
      const unitCost = prMatch
        ? Number(prMatch.unitCost) || resolvedItem.unitValue
        : resolvedItem.unitValue || 0;
      const effectiveSubinv =
        subClean === 'UNKNOWN' && resolvedItem.domain === 'FUEL'
          ? 'FUEL'
          : subClean === 'HUBWH' && resolvedItem.domain === 'FUEL'
            ? 'FUEL'
            : subClean;
      const targetTank =
        effectiveSubinv === 'FUEL' || resolvedItem.domain === 'FUEL'
          ? r.tankCode || 'GCT01'
          : undefined;
      const dateIso = r.date || defaultDate;
      const itemNorm = normalizeItemCode(resolvedItem.itemNumber);

      // Intra-batch duplicate guard (same PO + SJ + Item + Subinv + Tank)
      const batchKey = `${poClean}::${sjClean}::${itemNorm}::${effectiveSubinv}::${targetTank || ''}`;
      if (seenBatchKeys.has(batchKey)) {
        showToast(
          `Baris ${lineNo}: Duplikat dalam batch GR (${poClean} / ${sjClean} / ${resolvedItem.itemNumber}). Gabungkan QTY dalam 1 baris.`,
          'error'
        );
        return;
      }
      seenBatchKeys.add(batchKey);

      // Existing active exact-duplicate guard
      const exactDuplicate = appState.grTransactions.some(
        (g) =>
          g.status !== 'VOID' &&
          g.date === dateIso &&
          String(g.poNumber || '').trim().toUpperCase() === poClean &&
          String(g.suratJalan || '').trim().toUpperCase() === sjClean &&
          normalizeItemCode(g.itemNumber) === itemNorm &&
          normSubinv(g.subinv) === effectiveSubinv &&
          Math.abs((Number(g.qty) || 0) - qNum) < 0.0001
      );
      if (exactDuplicate) {
        showToast(
          `Baris ${lineNo}: GR ${poClean} / SJ ${sjClean} untuk ${resolvedItem.itemNumber} (${qNum} ${resolvedItem.uom}) tanggal ${dateIso} sudah tercatat.`,
          'error'
        );
        return;
      }

      validPayloads.push({
        rowKey: r.rowKey,
        tx: {
          id: `GR-${nowEpoch}-${i}`,
          date: dateIso,
          subinv: effectiveSubinv,
          tankCode: targetTank,
          suratJalan: sjClean,
          poNumber: poClean,
          msrNumber: r.msrNumber.trim().toUpperCase(),
          prNumber: prPreview,
          itemNumber: resolvedItem.itemNumber,
          description: resolvedItem.description,
          qty: qNum,
          uom: resolvedItem.uom,
          price: qNum * unitCost,
          dept: prMatch ? prMatch.dept : effectiveSubinv === 'FUEL' ? 'LGTC' : 'MNTC',
          transportasi: r.transportasi.trim().toUpperCase() || 'KAPAL / LCT',
          prosesBy: (isLockedUser ? defaultPic : r.prosesBy).trim().toUpperCase() || defaultPic,
          status: 'ACTIVE',
        },
      });
    }

    setSavingBatch(true);
    let savedCount = 0;
    const savedKeys = new Set<string>();
    try {
      for (const item of validPayloads) {
        const ok = await onSubmitGR(item.tx);
        if (ok !== false) {
          savedCount++;
          savedKeys.add(item.rowKey);
        }
      }
      if (savedCount > 0) {
        setRows((prev) => {
          const remaining = prev.filter((r) => !savedKeys.has(r.rowKey));
          return remaining.length ? remaining : [makeEmptyRow(defaultDate, defaultPic, seq)];
        });
        setSeq((n) => n + 1);
        if (savedCount > 1) {
          showToast(`${savedCount} baris transaksi Goods Receive berhasil disimpan!`, 'success');
        }
      }
    } finally {
      setSavingBatch(false);
    }
  };

  const filteredLogs = appState.grTransactions.filter((r) => {
    if (filterDate && r.date !== filterDate) return false;
    return matchesUniversalSearch(searchLog, r);
  });

  const busy = isSubmitting || savingBatch;

  return (
    <div className="space-y-4">
      {/* Shared HTML datalists */}
      <datalist id="gr-subinv-list">
        {SUBINV_OPTIONS.filter((o) => o.value !== 'UNKNOWN').map((o) => (
          <option key={o.value} value={o.value} />
        ))}
      </datalist>
      <datalist id="gr-po-list">
        {uniquePOs.map((po) => <option key={po} value={po} />)}
        <option value="CASH SORONG">Pembelian Cash Lokal</option>
      </datalist>
      <datalist id="gr-msr-list">
        {uniqueMSRs.map((m) => <option key={m} value={m} />)}
      </datalist>
      <datalist id="gr-part-list">
        {grPartOptions.map((p) => (
          <option key={p.itemNumber} value={p.itemNumber}>{p.description}</option>
        ))}
      </datalist>
      <datalist id="gr-trans-list">
        {TRANSPORT_OPTIONS.map((o) => <option key={o.value} value={o.value} />)}
      </datalist>
      <datalist id="gr-pic-list">
        {(isLockedUser && currentUser?.name ? [currentUser.name] : appState.warehouseStaff).map((s) => (
          <option key={s} value={s} />
        ))}
      </datalist>

      {/* EXCEL-STYLE INPUT SHEET */}
      <div className="bg-white border border-slate-200 rounded-lg shadow-xs overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50">
          <div>
            <h2 className="text-sm font-bold text-slate-900">
              Input Goods Receive (GR) — Format Spreadsheet Excel
            </h2>
            <p className="text-[11px] text-slate-500">
              Ketik langsung di sel tabel seperti Excel (mendukung multi-baris, auto-lookup PR Number, Harga &amp; SLA).
            </p>
          </div>
          <button
            type="button"
            onClick={() => {
              downloadDatasetTemplate('GR', appState);
              showToast('Template Excel GR diunduh.', 'success');
            }}
            className="inline-flex items-center gap-1 min-h-[32px] px-2.5 py-1 rounded bg-white hover:bg-slate-100 border border-slate-300 text-slate-700 font-semibold text-[11px] transition"
          >
            <Download className="w-3.5 h-3.5" />
            Template GR
          </button>
        </div>

        <div className="p-3 space-y-3">
          <FormIntegrityBanner
            moduleTitle="Input Goods Receive (GR)"
            isOnlineReady={isOnlineReady}
            offlineReason={offlineReason}
            lastUpdate={appState.moduleUpdates?.gr}
            totalCount={appState.grTransactions.length}
            countLabel="Total Transaksi GR"
            onConnectCloud={onConnectCloud}
          />

          {isViewer && (
            <div className="bg-amber-50 border border-amber-200 text-amber-800 rounded-md px-3.5 py-2 text-xs font-semibold">
              Mode Viewer: Input &amp; Edit dinonaktifkan. Anda hanya dapat melihat dan memfilter log GR.
            </div>
          )}

          <form onSubmit={handleSaveAll} className="space-y-3">
            <div className="overflow-x-auto border border-slate-300 rounded-md">
              <table className="w-full border-collapse text-xs min-w-[1440px]">
                <thead>
                  <tr className="bg-slate-200/75 text-slate-600 text-[10px] font-mono text-center border-b border-slate-300">
                    <th className="py-1 px-1.5 border-r border-slate-300 w-9">#</th>
                    <th className="py-1 border-r border-slate-300 w-32">A</th>
                    <th className="py-1 border-r border-slate-300 w-24">B</th>
                    <th className="py-1 border-r border-slate-300 w-36">C</th>
                    <th className="py-1 border-r border-slate-300 w-36">D</th>
                    <th className="py-1 border-r border-slate-300 w-32">E</th>
                    <th className="py-1 border-r border-slate-300 w-32">F (AUTO)</th>
                    <th className="py-1 border-r border-slate-300 w-36">G</th>
                    <th className="py-1 border-r border-slate-300 min-w-[190px]">H (AUTO)</th>
                    <th className="py-1 border-r border-slate-300 w-20">I</th>
                    <th className="py-1 border-r border-slate-300 w-28">J</th>
                    <th className="py-1 border-r border-slate-300 w-28">K (AUTO)</th>
                    <th className="py-1 border-r border-slate-300 w-28">L (AUTO)</th>
                    <th className="py-1 border-r border-slate-300 w-32">M</th>
                    <th className="py-1 w-10">Del</th>
                  </tr>
                  <tr className="bg-slate-100 text-slate-800 text-[11px] font-bold border-b border-slate-300 whitespace-nowrap">
                    <th className="py-2 px-1.5 border-r border-slate-300 text-center">No</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">TANGGAL *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">SUB INV *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">NO SURAT JALAN *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">PO / CASH *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">MSR / SRO</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left bg-amber-50/70 text-amber-800">PR NUMBER</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">ITEM NUMBER *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left bg-amber-50/70 text-amber-800">DESCRIPTION</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-right">QTY *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">TRANSPORTASI</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-right bg-emerald-50/70 text-emerald-800">TOTAL PRICE</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-center bg-sky-50/70 text-sky-800">SLA</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">PROSES BY *</th>
                    <th className="py-2 px-1 text-center">&times;</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 bg-white">
                  {rows.map((r, idx) => {
                    const resolved = resolveItemReference(appState, r.itemNumber, r.subinv);
                    const isFuelRow =
                      normSubinv(r.subinv) === 'FUEL' ||
                      resolved?.domain === 'FUEL' ||
                      isFuelOrSolarItem({ subinv: r.subinv, itemNumber: r.itemNumber });
                    const prMatch = findPrMatch(r.poNumber, r.msrNumber);
                    const poKey = r.poNumber.trim().toUpperCase();
                    const prPreview =
                      poKey === 'CASH SORONG'
                        ? 'CASH SORONG'
                        : prMatch
                          ? prMatch.prNumber
                          : poKey
                            ? 'MANUAL'
                            : '';
                    const qNum = Number(r.qty) || 0;
                    const unitCost = prMatch
                      ? Number(prMatch.unitCost) || (resolved ? resolved.unitValue : 0)
                      : resolved
                        ? resolved.unitValue
                        : 0;
                    const totalVal = qNum * unitCost;
                    const slaInfo = (() => {
                      if (poKey === 'CASH SORONG') return { label: 'CASH 0d', ok: true };
                      if (!prMatch) return null;
                      const rule = getPriorityRule(prMatch.priority);
                      const days = Math.max(0, diffDays(prMatch.approvedDateFirst || prMatch.approvedDate, r.date));
                      return { label: `${days}d / ${rule.targetDays}d`, ok: days <= rule.targetDays };
                    })();

                    return (
                      <tr key={r.rowKey} className="hover:bg-sky-50/30">
                        <td className="bg-slate-100 border-r border-slate-300 text-center font-mono text-[11px] font-semibold text-slate-500">
                          {idx + 1}
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="date"
                            disabled={isWriteLocked || busy}
                            value={r.date}
                            onChange={(e) => updateCell(r.rowKey, 'date', e.target.value)}
                            className="w-full h-9 px-2 bg-transparent text-xs font-mono text-slate-900 focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gr-subinv-list"
                            disabled={isWriteLocked || busy}
                            value={r.subinv}
                            onChange={(e) => updateCell(r.rowKey, 'subinv', e.target.value.toUpperCase())}
                            className="w-full h-9 px-2 bg-transparent text-xs font-mono font-semibold text-slate-900 uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            disabled={isWriteLocked || busy}
                            value={r.suratJalan}
                            onChange={(e) => updateCell(r.rowKey, 'suratJalan', e.target.value.toUpperCase())}
                            placeholder="SJ/SRG/2026..."
                            className="w-full h-9 px-2 bg-transparent text-xs font-mono text-slate-900 uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gr-po-list"
                            disabled={isWriteLocked || busy}
                            value={r.poNumber}
                            onChange={(e) => updateCell(r.rowKey, 'poNumber', e.target.value.toUpperCase())}
                            placeholder="PO / CASH"
                            className="w-full h-9 px-2 bg-transparent text-xs font-mono font-bold text-slate-900 uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gr-msr-list"
                            disabled={isWriteLocked || busy}
                            value={r.msrNumber}
                            onChange={(e) => updateCell(r.rowKey, 'msrNumber', e.target.value.toUpperCase())}
                            placeholder="MSR / SRO"
                            className="w-full h-9 px-2 bg-transparent text-xs font-mono text-slate-900 uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="px-2 border-r border-slate-200 bg-amber-50/40 font-mono text-[11px] font-bold text-amber-800 whitespace-nowrap">
                          {prPreview || <span className="text-slate-400 font-normal">-</span>}
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gr-part-list"
                            disabled={isWriteLocked || busy}
                            value={r.itemNumber}
                            onChange={(e) => updateCell(r.rowKey, 'itemNumber', e.target.value.toUpperCase())}
                            placeholder="Ketik / pilih PN"
                            className={`w-full h-9 px-2 bg-transparent text-xs font-mono font-bold uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50 ${
                              r.itemNumber.trim() && !resolved ? 'text-rose-700 bg-rose-50/50' : 'text-slate-900'
                            }`}
                          />
                        </td>
                        <td className="px-2 border-r border-slate-200 bg-amber-50/40 text-[11px] text-slate-700 max-w-[240px]" title={resolved?.description || ''}>
                          {resolved ? (
                            <div className="flex items-center justify-between gap-1.5">
                              <span className="truncate font-medium">{resolved.description}</span>
                              {isFuelRow && (
                                <select
                                  disabled={isWriteLocked || busy}
                                  value={r.tankCode}
                                  onChange={(e) => updateCell(r.rowKey, 'tankCode', e.target.value)}
                                  title="Pilih Tangki Penerima Solar"
                                  className="px-1.5 py-0.5 rounded bg-sky-100 border border-sky-300 text-[10px] font-mono font-bold text-sky-900 shrink-0"
                                >
                                  {STANDARD_GAG_TANK_CODES.map((tc) => (
                                    <option key={tc} value={tc}>{tc}</option>
                                  ))}
                                </select>
                              )}
                            </div>
                          ) : (
                            <span className="text-slate-400 italic">Auto Item Master / Fuel</span>
                          )}
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="number"
                            min="0.01"
                            step="any"
                            disabled={isWriteLocked || busy}
                            value={r.qty}
                            onChange={(e) => updateCell(r.rowKey, 'qty', e.target.value)}
                            placeholder="0"
                            className="w-full h-9 px-2 bg-transparent text-xs font-mono font-bold text-right text-slate-900 tabular-nums focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gr-trans-list"
                            disabled={isWriteLocked || busy}
                            value={r.transportasi}
                            onChange={(e) => updateCell(r.rowKey, 'transportasi', e.target.value.toUpperCase())}
                            className="w-full h-9 px-2 bg-transparent text-xs text-slate-900 uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="px-2 border-r border-slate-200 bg-emerald-50/40 text-right font-mono text-[11px] font-bold text-emerald-700 tabular-nums whitespace-nowrap">
                          {totalVal > 0 ? formatIDR(totalVal) : <span className="text-slate-400 font-normal">-</span>}
                        </td>
                        <td className="px-2 border-r border-slate-200 bg-sky-50/40 text-center font-mono text-[10px] font-bold whitespace-nowrap">
                          {slaInfo ? (
                            <span className={slaInfo.ok ? 'text-emerald-700' : 'text-rose-700'}>
                              {slaInfo.label}
                            </span>
                          ) : (
                            <span className="text-slate-400">-</span>
                          )}
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gr-pic-list"
                            disabled={isWriteLocked || busy || isLockedUser}
                            value={isLockedUser ? defaultPic : r.prosesBy}
                            onChange={(e) => updateCell(r.rowKey, 'prosesBy', e.target.value.toUpperCase())}
                            className="w-full h-9 px-2 bg-transparent text-xs font-semibold text-slate-900 uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-65"
                          />
                        </td>
                        <td className="text-center">
                          <button
                            type="button"
                            disabled={isWriteLocked || busy}
                            onClick={() => removeRow(r.rowKey)}
                            title="Hapus baris"
                            className="p-1.5 rounded hover:bg-rose-50 text-slate-400 hover:text-rose-600 transition disabled:opacity-40"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  disabled={isWriteLocked || busy}
                  onClick={addRow}
                  className="inline-flex items-center gap-1 min-h-[36px] px-3 py-1.5 rounded-md bg-white hover:bg-slate-50 border border-slate-300 text-slate-700 font-semibold text-xs disabled:opacity-45"
                >
                  <Plus className="w-3.5 h-3.5" />
                  Tambah Baris
                </button>
                <button
                  type="button"
                  disabled={isWriteLocked || busy}
                  onClick={duplicateLastRow}
                  className="inline-flex items-center gap-1 min-h-[36px] px-3 py-1.5 rounded-md bg-white hover:bg-slate-50 border border-slate-300 text-slate-700 font-semibold text-xs disabled:opacity-45"
                >
                  <Copy className="w-3.5 h-3.5" />
                  Duplikat Baris (Beda Item)
                </button>
                <span className="text-[11px] text-slate-500">
                  {rows.length} baris siap input
                </span>
              </div>

              <button
                type="submit"
                disabled={isWriteLocked || busy}
                className="inline-flex items-center gap-1.5 min-h-[38px] px-5 py-1.5 rounded-md bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-xs shadow-xs transition disabled:opacity-45 disabled:cursor-not-allowed"
              >
                <Save className="w-3.5 h-3.5" />
                {busy
                  ? 'Menyimpan...'
                  : !isOnlineReady
                    ? 'Terkunci (Offline)'
                    : `Simpan GR (${rows.length} Baris)`}
              </button>
            </div>
          </form>
        </div>
      </div>

      {/* GR Log */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4 shadow-xs">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h3 className="text-sm font-bold text-slate-900">Log Transaksi Goods Receive (GR)</h3>
            <p className="text-xs text-slate-500">
              Klik <strong>Edit</strong> untuk mengubah transaksi langsung di HP atau PC.
            </p>
          </div>
          <div className="flex flex-wrap gap-2">
            <input
              type="text"
              value={searchLog}
              onChange={(e) => setSearchLog(e.target.value)}
              placeholder="Cari PO, MSR, Item, SJ, Trans..."
              className="min-h-[36px] bg-white border border-slate-300 rounded-md px-3 text-xs text-slate-900 w-56"
            />
            <input
              type="date"
              value={filterDate}
              onChange={(e) => setFilterDate(e.target.value)}
              className="min-h-[36px] bg-white border border-slate-300 rounded-md px-3 text-xs text-slate-900"
            />
          </div>
        </div>

        <div className="overflow-x-auto border border-slate-200 rounded-md">
          <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
            <thead className="bg-slate-50 text-sky-700 font-semibold border-b border-slate-200">
              <tr>
                <th className="py-2.5 px-3">Date</th>
                <th className="py-2.5 px-2">Subinv</th>
                <th className="py-2.5 px-3">Surat Jalan</th>
                <th className="py-2.5 px-3">PO / Cash</th>
                <th className="py-2.5 px-3">MSR / SRO</th>
                <th className="py-2.5 px-3">PR Number</th>
                <th className="py-2.5 px-3">Item Number</th>
                <th className="py-2.5 px-3">Description</th>
                <th className="py-2.5 px-2 text-right">Qty</th>
                <th className="py-2.5 px-3">Transportasi</th>
                <th className="py-2.5 px-3 text-right">Price (IDR)</th>
                <th className="py-2.5 px-3">PIC</th>
                <th className="py-2.5 px-3 text-center">Aksi</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filteredLogs.length === 0 ? (
                <tr>
                  <td colSpan={13} className="py-6 text-center text-slate-500">
                    Belum ada transaksi GR.
                  </td>
                </tr>
              ) : (
                filteredLogs.map((r) => {
                  const isVoid = r.status === 'VOID';
                  return (
                    <tr
                      key={r.id}
                      className={isVoid ? 'bg-rose-50 text-slate-500 line-through' : 'hover:bg-slate-50'}
                    >
                      <td className="py-2 px-3 font-mono tabular-nums">{r.date}</td>
                      <td className="py-2 px-2">
                        <span className="px-2 py-0.5 rounded bg-emerald-50 text-emerald-700 font-bold">
                          {r.subinv}
                        </span>
                      </td>
                      <td className="py-2 px-3 font-mono">{r.suratJalan}</td>
                      <td className="py-2 px-3 font-mono font-bold text-slate-900">{r.poNumber}</td>
                      <td className="py-2 px-3 font-mono">{r.msrNumber}</td>
                      <td className="py-2 px-3 font-mono font-bold text-amber-700">{r.prNumber}</td>
                      <td className="py-2 px-3 font-mono font-bold text-slate-900">{r.itemNumber}</td>
                      <td className="py-2 px-3 text-slate-700">{r.description}</td>
                      <td className="py-2 px-2 text-right font-mono font-bold text-emerald-700 tabular-nums">
                        +{r.qty}
                      </td>
                      <td className="py-2 px-3 text-sky-700 font-semibold">{r.transportasi || '-'}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums">{formatIDR(r.price)}</td>
                      <td className="py-2 px-3 text-amber-700 font-semibold">{r.prosesBy}</td>
                      <td className="py-2 px-3 text-center">
                        {isVoid ? (
                          <span className="px-2 py-0.5 rounded bg-rose-50 text-rose-800 text-[10px] font-bold">
                            VOID
                          </span>
                        ) : isViewer ? (
                          <span className="text-[11px] text-slate-500">Read-Only</span>
                        ) : (
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              disabled={!isOnlineReady || busy}
                              onClick={() => onOpenEdit(r.id)}
                              className="min-h-[30px] px-2.5 py-1 rounded bg-amber-100 hover:bg-[#0b6bcb] text-amber-800 hover:text-white font-semibold text-[11px] transition disabled:opacity-40 disabled:cursor-not-allowed"
                            >
                              Edit
                            </button>
                            <button
                              type="button"
                              disabled={!isOnlineReady || busy}
                              onClick={() => onRequestVoid(r.id)}
                              className="min-h-[30px] px-2.5 py-1 rounded bg-rose-50 hover:bg-rose-600 text-rose-700 hover:text-white font-semibold text-[11px] transition disabled:opacity-40 disabled:cursor-not-allowed"
                            >
                              Void
                            </button>
                          </div>
                        )}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
