import React, { useEffect, useMemo, useState } from 'react';
import { Download, Plus, Trash2, Copy, Save } from 'lucide-react';
import {
  DEPT_OPTIONS,
  MONTHS,
  SHIFT_OPTIONS,
  SUBINV_OPTIONS,
  computePartStockSummary,
  getTodayIsoDate,
  isFuelOrSolarItem,
  isServerAdminAccount,
  matchesUniversalSearch,
  normSubinv,
  normalizeItemCode,
} from '../data/defaults';
import type { AppState, GITransaction, UserAccount } from '../types/warehouse';
import { downloadDatasetTemplate } from '../utils/excel';
import { STANDARD_GAG_TANK_CODES } from '../utils/fuelEngine';
import { resolveItemReference, suggestSubinvForItem } from '../utils/itemSync';
import { computeLubeAnalytics } from '../utils/lubricantEngine';
import { FormIntegrityBanner } from './FormIntegrityBanner';

interface GoodsIssuedTabProps {
  appState: AppState;
  currentUser: UserAccount | null;
  isOnlineReady: boolean;
  offlineReason?: string;
  isSubmitting?: boolean;
  onConnectCloud?: () => void;
  onSubmitGI: (tx: GITransaction) => Promise<boolean> | boolean | void;
  onOpenEdit: (id: string) => void;
  onRequestVoid: (id: string) => void;
  onOpenAddPic: () => void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

interface GIRowDraft {
  rowKey: string;
  date: string;
  shift: string;
  subinv: string;
  tankCode: string;
  docNumber: string;
  dept: string;
  itemNumber: string;
  qty: string;
  equip: string;
  empSearch: string;
  prosesBy: string;
  remarks: string;
}

function makeEmptyRow(
  date: string,
  shift: string,
  prosesBy: string,
  seq: number
): GIRowDraft {
  return {
    rowKey: `gi-row-${Date.now()}-${seq}`,
    date,
    shift,
    subinv: 'HUBWH',
    tankCode: 'GFT02',
    docNumber: '',
    dept: 'MNTC',
    itemNumber: '',
    qty: '',
    equip: '',
    empSearch: '',
    prosesBy,
    remarks: '',
  };
}

export const GoodsIssuedTab: React.FC<GoodsIssuedTabProps> = ({
  appState,
  currentUser,
  isOnlineReady,
  offlineReason,
  isSubmitting = false,
  onConnectCloud,
  onSubmitGI,
  onOpenEdit,
  onRequestVoid,
  onOpenAddPic,
  showToast,
}) => {
  const isViewer = currentUser?.role === 'VIEWER';
  const isWriteLocked = isViewer || !isOnlineReady || isSubmitting;
  const isLockedUser = Boolean(currentUser?.name && !isServerAdminAccount(currentUser));
  const defaultShift = currentUser?.shift === 'NIGHT SHIFT' ? 'NIGHT SHIFT' : 'DAY SHIFT';
  const defaultDate = appState.sohSyncDate || getTodayIsoDate();
  const defaultPic = currentUser?.name ? currentUser.name : appState.warehouseStaff[0] || 'MUH. RISAL';

  const [rows, setRows] = useState<GIRowDraft[]>(() => [
    makeEmptyRow(defaultDate, defaultShift, defaultPic, 1),
  ]);
  const [seq, setSeq] = useState(2);
  const [savingBatch, setSavingBatch] = useState(false);

  const [searchLog, setSearchLog] = useState('');
  const [filterDate, setFilterDate] = useState('');

  useEffect(() => {
    if (isLockedUser && currentUser?.name) {
      setRows((prev) => prev.map((r) => ({ ...r, prosesBy: currentUser.name })));
    }
  }, [isLockedUser, currentUser]);

  const giPartOptions = useMemo(() => {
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
    return list;
  }, [appState.masterParts, appState.lubricantData?.skus, appState.fuelData?.itemNumber]);

  const lubeClosingMap = useMemo(() => {
    const m = new Map<string, number>();
    if (!appState.lubricantData) return m;
    const res = computeLubeAnalytics(appState.lubricantData);
    res.skuRows.forEach((s) => {
      const k = normalizeItemCode(s.itemNumber);
      m.set(k, (m.get(k) || 0) + s.closingDrum);
    });
    return m;
  }, [appState.lubricantData]);

  const totalFuelTankSohL = useMemo(
    () => (appState.fuelData?.tanks || []).reduce((s, t) => s + (Number(t.sohL) || 0), 0),
    [appState.fuelData?.tanks]
  );

  const findEmployee = (raw: string) => {
    const q = raw.trim().toUpperCase();
    if (!q) return undefined;
    return appState.masterEmployees.find(
      (e) =>
        e.name.toUpperCase() === q ||
        e.smaId.toUpperCase() === q ||
        e.smagId.toUpperCase() === q
    );
  };

  const getMonthLabel = (dateStr: string) => {
    const mIdx = dateStr ? parseInt(dateStr.split('-')[1], 10) - 1 : 11;
    return MONTHS[Math.max(0, Math.min(11, mIdx))];
  };

  const updateCell = <K extends keyof GIRowDraft>(rowKey: string, field: K, value: GIRowDraft[K]) => {
    setRows((prev) =>
      prev.map((r) => {
        if (r.rowKey !== rowKey) return r;
        const next = { ...r, [field]: value };
        if (field === 'itemNumber') {
          const str = String(value).trim();
          if (str) {
            next.subinv = suggestSubinvForItem(appState, str, next.subinv);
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
        ...makeEmptyRow(last?.date || defaultDate, last?.shift || defaultShift, defaultPic, seq),
        subinv: last?.subinv || 'HUBWH',
        dept: last?.dept || 'MNTC',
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
        rowKey: `gi-row-${Date.now()}-${seq}`,
        itemNumber: '',
        qty: '',
      },
    ]);
    setSeq((n) => n + 1);
  };

  const removeRow = (rowKey: string) => {
    if (rows.length <= 1) {
      setRows([makeEmptyRow(defaultDate, defaultShift, defaultPic, seq)]);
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
      showToast(offlineReason || 'Offline / Cloud belum terhubung. Input GI dikunci.', 'error');
      return;
    }
    if (isSubmitting || savingBatch) return;

    const filledRows = rows.filter(
      (r) => r.itemNumber.trim() || r.docNumber.trim() || r.qty.trim() || r.empSearch.trim()
    );
    if (!filledRows.length) {
      showToast('Isi minimal 1 baris transaksi GI pada tabel Excel di atas.', 'error');
      return;
    }

    const validPayloads: { rowKey: string; tx: GITransaction }[] = [];
    const seenBatchKeys = new Set<string>();
    const requestedPerPool = new Map<string, { label: string; qty: number; avail: number | null; uom: string }>();
    const nowEpoch = Date.now();

    for (let i = 0; i < filledRows.length; i++) {
      const r = filledRows[i];
      const lineNo = rows.findIndex((x) => x.rowKey === r.rowKey) + 1;
      const docClean = r.docNumber.trim().toUpperCase();
      const subClean = normSubinv(r.subinv.trim().toUpperCase() || 'HUBWH') || 'HUBWH';
      const resolvedItem = resolveItemReference(appState, r.itemNumber, subClean);
      const deptMatch = DEPT_OPTIONS.find((d) => d.value.toUpperCase() === r.dept.trim().toUpperCase());
      const empMatch = findEmployee(r.empSearch);
      const qNum = Number(r.qty);

      if (!docClean) {
        showToast(`Baris ${lineNo}: NO DOKUMEN (MSR/SRO) wajib diisi.`, 'error');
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
        showToast(`Baris ${lineNo}: QTY harus lebih dari 0.`, 'error');
        return;
      }
      if (!deptMatch) {
        showToast(`Baris ${lineNo}: DEPT "${r.dept}" tidak valid.`, 'error');
        return;
      }
      if (!empMatch) {
        showToast(`Baris ${lineNo}: Karyawan "${r.empSearch}" tidak ditemukan di Master PT SMA.`, 'error');
        return;
      }

      const effectiveSubinv =
        subClean === 'HUBWH' && resolvedItem.domain === 'FUEL' ? 'FUEL' : subClean;
      const targetTank =
        effectiveSubinv === 'FUEL' || resolvedItem.domain === 'FUEL'
          ? r.tankCode || 'GFT02'
          : undefined;
      const dateIso = r.date || defaultDate;
      const itemNorm = normalizeItemCode(resolvedItem.itemNumber);

      // 1. Intra-batch duplicate guard (same doc + item + subinv + tank)
      const batchKey = `${docClean}::${itemNorm}::${effectiveSubinv}::${targetTank || ''}`;
      if (seenBatchKeys.has(batchKey)) {
        showToast(
          `Baris ${lineNo}: Duplikat dalam batch (${docClean} / ${resolvedItem.itemNumber}). Gabungkan QTY dalam 1 baris agar tidak terjadi penumpukan data.`,
          'error'
        );
        return;
      }
      seenBatchKeys.add(batchKey);

      // 2. Existing active exact-duplicate guard
      const exactDuplicate = appState.giTransactions.some(
        (g) =>
          g.status !== 'VOID' &&
          g.date === dateIso &&
          String(g.docNumber || '').trim().toUpperCase() === docClean &&
          normalizeItemCode(g.itemNumber) === itemNorm &&
          normSubinv(g.subinv) === effectiveSubinv &&
          Math.abs((Number(g.qty) || 0) - qNum) < 0.0001
      );
      if (exactDuplicate) {
        showToast(
          `Baris ${lineNo}: Transaksi GI ${docClean} untuk ${resolvedItem.itemNumber} (${qNum} ${resolvedItem.uom}) pada ${dateIso} sudah tercatat sebelumnya.`,
          'error'
        );
        return;
      }

      // 3. Cumulative Stock-On-Hand Over-Issue Guard
      let poolKey = `${effectiveSubinv}::${itemNorm}`;
      let poolLabel = `${resolvedItem.itemNumber} (${effectiveSubinv})`;
      let poolAvail: number | null = null;

      if (effectiveSubinv === 'FUEL' || resolvedItem.domain === 'FUEL') {
        const tc = String(targetTank || 'GFT02').trim().toUpperCase();
        poolKey = `FUEL::${tc}`;
        poolLabel = `Tangki ${tc}`;
        const tank = appState.fuelData?.tanks.find((t) => String(t.tankCode).toUpperCase() === tc);
        poolAvail = tank ? Number(tank.sohL) || 0 : totalFuelTankSohL;
      } else if (effectiveSubinv === 'GST01' || resolvedItem.domain === 'GST01') {
        const lubeQty = lubeClosingMap.get(itemNorm);
        if (lubeQty !== undefined) {
          poolAvail = lubeQty;
        } else if (resolvedItem.matchedPart) {
          poolAvail = computePartStockSummary(appState, resolvedItem.matchedPart, 'GST01').sohFisik;
        }
      } else if (resolvedItem.matchedPart) {
        poolAvail = computePartStockSummary(appState, resolvedItem.matchedPart, effectiveSubinv).sohFisik;
      }

      const prevPool = requestedPerPool.get(poolKey);
      const nextTotalReq = (prevPool ? prevPool.qty : 0) + qNum;
      requestedPerPool.set(poolKey, {
        label: poolLabel,
        qty: nextTotalReq,
        avail: poolAvail,
        uom: resolvedItem.uom,
      });

      if (poolAvail !== null && nextTotalReq > poolAvail + 0.0001) {
        showToast(
          `Baris ${lineNo}: Stok ${poolLabel} tidak mencukupi! Diminta ${nextTotalReq} ${resolvedItem.uom}, SOH tersedia ${poolAvail} ${resolvedItem.uom}.`,
          'error'
        );
        return;
      }

      const eqTyped = r.equip.trim().toUpperCase();
      validPayloads.push({
        rowKey: r.rowKey,
        tx: {
          id: `GI-${nowEpoch}-${i}`,
          date: dateIso,
          month: getMonthLabel(dateIso),
          shift: r.shift || defaultShift,
          subinv: effectiveSubinv,
          tankCode: targetTank,
          docNumber: docClean,
          dept: deptMatch.value,
          itemNumber: resolvedItem.itemNumber,
          description: resolvedItem.description,
          qty: qNum,
          uom: resolvedItem.uom,
          equipCode: eqTyped,
          equipNumber: eqTyped,
          employeeId: empMatch.smaId,
          smagId: empMatch.smagId,
          employeeName: empMatch.name,
          prosesBy: (isLockedUser ? defaultPic : r.prosesBy).trim().toUpperCase() || defaultPic,
          remarks: r.remarks.trim().toUpperCase() || undefined,
          status: 'ACTIVE',
        },
      });
    }

    setSavingBatch(true);
    let savedCount = 0;
    const savedKeys = new Set<string>();
    try {
      for (const item of validPayloads) {
        const ok = await onSubmitGI(item.tx);
        if (ok !== false) {
          savedCount++;
          savedKeys.add(item.rowKey);
        }
      }
      if (savedCount > 0) {
        setRows((prev) => {
          const remaining = prev.filter((r) => !savedKeys.has(r.rowKey));
          return remaining.length ? remaining : [makeEmptyRow(defaultDate, defaultShift, defaultPic, seq)];
        });
        setSeq((n) => n + 1);
        if (savedCount > 1) {
          showToast(`${savedCount} baris transaksi Goods Issued berhasil disimpan!`, 'success');
        }
      }
    } finally {
      setSavingBatch(false);
    }
  };

  const filteredLogs = appState.giTransactions.filter((r) => {
    if (filterDate && r.date !== filterDate) return false;
    return matchesUniversalSearch(searchLog, r);
  });

  const busy = isSubmitting || savingBatch;

  return (
    <div className="space-y-4">
      {/* Shared HTML datalists for instant Excel-cell autocomplete */}
      <datalist id="gi-shift-list">
        {SHIFT_OPTIONS.map((o) => <option key={o.value} value={o.value} />)}
      </datalist>
      <datalist id="gi-subinv-list">
        {SUBINV_OPTIONS.map((o) => <option key={o.value} value={o.value} />)}
      </datalist>
      <datalist id="gi-dept-list">
        {DEPT_OPTIONS.map((o) => <option key={o.value} value={o.value} />)}
      </datalist>
      <datalist id="gi-part-list">
        {giPartOptions.map((p) => (
          <option key={p.itemNumber} value={p.itemNumber}>{p.description}</option>
        ))}
      </datalist>
      <datalist id="gi-emp-list">
        {appState.masterEmployees.map((e) => (
          <option key={e.smaId} value={e.name}>{`${e.smaId} | ${e.smagId} | ${e.dept}`}</option>
        ))}
      </datalist>
      <datalist id="gi-equip-list">
        {appState.masterEquip.map((eq) => (
          <option key={`${eq.code}-${eq.unitNo}`} value={eq.unitNo || eq.code}>{`${eq.code} | ${eq.model}`}</option>
        ))}
      </datalist>
      <datalist id="gi-pic-list">
        {(isLockedUser && currentUser?.name ? [currentUser.name] : appState.warehouseStaff).map((s) => (
          <option key={s} value={s} />
        ))}
      </datalist>

      {/* EXCEL-STYLE INPUT SHEET */}
      <div className="bg-white border border-slate-200 rounded-lg shadow-xs overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50">
          <div>
            <h2 className="text-sm font-bold text-slate-900">
              Input Goods Issued (GI) — Format Spreadsheet Excel
            </h2>
            <p className="text-[11px] text-slate-500">
              Ketik langsung di sel tabel seperti Excel (mendukung multi-baris, autocomplete, dan auto-lookup otomatis).
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              onClick={() => {
                downloadDatasetTemplate('GI', appState);
                showToast('Template Excel GI diunduh.', 'success');
              }}
              className="inline-flex items-center gap-1 min-h-[32px] px-2.5 py-1 rounded bg-white hover:bg-slate-100 border border-slate-300 text-slate-700 font-semibold text-[11px] transition"
            >
              <Download className="w-3.5 h-3.5" />
              Template GI
            </button>
            {!isViewer && !isLockedUser && (
              <button
                type="button"
                disabled={!isOnlineReady || busy}
                onClick={onOpenAddPic}
                className="min-h-[32px] px-2.5 py-1 rounded bg-white hover:bg-slate-100 border border-slate-300 text-slate-700 font-semibold text-[11px] disabled:opacity-45"
              >
                + PIC
              </button>
            )}
          </div>
        </div>

        <div className="p-3 space-y-3">
          <FormIntegrityBanner
            moduleTitle="Input Goods Issued (GI)"
            isOnlineReady={isOnlineReady}
            offlineReason={offlineReason}
            lastUpdate={appState.moduleUpdates?.gi}
            totalCount={appState.giTransactions.length}
            countLabel="Total Transaksi GI"
            onConnectCloud={onConnectCloud}
          />

          {isViewer && (
            <div className="bg-amber-50 border border-amber-200 text-amber-800 rounded-md px-3.5 py-2 text-xs font-semibold">
              Mode Viewer: Input &amp; Edit dinonaktifkan. Anda hanya dapat melihat dan memfilter log GI.
            </div>
          )}

          <form onSubmit={handleSaveAll} className="space-y-3">
            <div className="overflow-x-auto border border-slate-300 rounded-md">
              <table className="w-full border-collapse text-xs min-w-[1620px]">
                {/* Excel Column Letters Row */}
                <thead>
                  <tr className="bg-slate-200/75 text-slate-600 text-[10px] font-mono text-center border-b border-slate-300">
                    <th className="py-1 px-1.5 border-r border-slate-300 w-9">#</th>
                    <th className="py-1 border-r border-slate-300 w-32">A</th>
                    <th className="py-1 border-r border-slate-300 w-24">B (AUTO)</th>
                    <th className="py-1 border-r border-slate-300 w-28">C</th>
                    <th className="py-1 border-r border-slate-300 w-24">D</th>
                    <th className="py-1 border-r border-slate-300 w-32">E</th>
                    <th className="py-1 border-r border-slate-300 w-20">F</th>
                    <th className="py-1 border-r border-slate-300 w-36">G</th>
                    <th className="py-1 border-r border-slate-300 min-w-[190px]">H (AUTO)</th>
                    <th className="py-1 border-r border-slate-300 w-20">I</th>
                    <th className="py-1 border-r border-slate-300 w-20">J (AUTO)</th>
                    <th className="py-1 border-r border-slate-300 w-28">K</th>
                    <th className="py-1 border-r border-slate-300 w-40">L</th>
                    <th className="py-1 border-r border-slate-300 w-28">M (AUTO)</th>
                    <th className="py-1 border-r border-slate-300 w-24">N (AUTO)</th>
                    <th className="py-1 border-r border-slate-300 w-32">O</th>
                    <th className="py-1 border-r border-slate-300 w-48">P (REMARKS / MSR)</th>
                    <th className="py-1 w-10">Del</th>
                  </tr>
                  <tr className="bg-slate-100 text-slate-800 text-[11px] font-bold border-b border-slate-300 whitespace-nowrap">
                    <th className="py-2 px-1.5 border-r border-slate-300 text-center">No</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">TANGGAL *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left bg-amber-50/70 text-amber-800">MONTH</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">SHIFT *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">SUB INV *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">NO DOKUMEN *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">DEPT *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">ITEM NUMBER *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left bg-amber-50/70 text-amber-800">DESCRIPTION</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-right">QTY *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-center bg-amber-50/70 text-amber-800">UOM / SOH</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">EQUIP / UNIT</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">NAMA KARYAWAN *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left bg-emerald-50/70 text-emerald-800">ID SMA</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left bg-sky-50/70 text-sky-800">ID SMAG</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left">PROSES BY *</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-left bg-violet-50/70 text-violet-800">REMARKS</th>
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
                    const emp = findEmployee(r.empSearch);
                    const avail = (() => {
                      if (!resolved) return null;
                      if (isFuelRow) {
                        const tank = appState.fuelData?.tanks.find((t) => t.tankCode === r.tankCode);
                        return tank ? Number(tank.sohL) || 0 : totalFuelTankSohL;
                      }
                      if (normSubinv(r.subinv) === 'GST01' || resolved.domain === 'GST01') {
                        const lubQty = lubeClosingMap.get(normalizeItemCode(resolved.itemNumber));
                        if (lubQty !== undefined) return lubQty;
                      }
                      if (resolved.matchedPart) {
                        return computePartStockSummary(appState, resolved.matchedPart, r.subinv).sohFisik;
                      }
                      return 0;
                    })();
                    const monthVal = getMonthLabel(r.date);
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
                        <td className="px-2 border-r border-slate-200 bg-amber-50/40 font-mono text-[11px] font-semibold text-amber-800 whitespace-nowrap">
                          {monthVal}
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gi-shift-list"
                            disabled={isWriteLocked || busy}
                            value={r.shift}
                            onChange={(e) => updateCell(r.rowKey, 'shift', e.target.value.toUpperCase())}
                            placeholder="DAY SHIFT"
                            className="w-full h-9 px-2 bg-transparent text-xs text-slate-900 focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gi-subinv-list"
                            disabled={isWriteLocked || busy}
                            value={r.subinv}
                            onChange={(e) => updateCell(r.rowKey, 'subinv', e.target.value.toUpperCase())}
                            placeholder="HUBWH"
                            className="w-full h-9 px-2 bg-transparent text-xs font-mono font-semibold text-slate-900 uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            disabled={isWriteLocked || busy}
                            value={r.docNumber}
                            onChange={(e) => updateCell(r.rowKey, 'docNumber', e.target.value.toUpperCase())}
                            placeholder="MSR2600..."
                            className="w-full h-9 px-2 bg-transparent text-xs font-mono text-slate-900 uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gi-dept-list"
                            disabled={isWriteLocked || busy}
                            value={r.dept}
                            onChange={(e) => updateCell(r.rowKey, 'dept', e.target.value.toUpperCase())}
                            placeholder="MNTC"
                            className="w-full h-9 px-2 bg-transparent text-xs font-bold text-slate-900 uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gi-part-list"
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
                                  title="Pilih Tangki Sumber Refueling"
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
                        <td className="px-2 border-r border-slate-200 bg-amber-50/40 text-center font-mono text-[10px] tabular-nums whitespace-nowrap">
                          {resolved ? (
                            <span className={avail !== null && avail <= 0 ? 'text-rose-700 font-bold' : 'text-emerald-700 font-bold'}>
                              {avail} {resolved.uom}
                            </span>
                          ) : (
                            <span className="text-slate-400">-</span>
                          )}
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gi-equip-list"
                            disabled={isWriteLocked || busy}
                            value={r.equip}
                            onChange={(e) => updateCell(r.rowKey, 'equip', e.target.value.toUpperCase())}
                            placeholder="EX-226"
                            className="w-full h-9 px-2 bg-transparent text-xs font-mono text-slate-900 uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50"
                          />
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gi-emp-list"
                            disabled={isWriteLocked || busy}
                            value={r.empSearch}
                            onChange={(e) => updateCell(r.rowKey, 'empSearch', e.target.value)}
                            placeholder="Nama / ID SMA"
                            className={`w-full h-9 px-2 bg-transparent text-xs focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-50 ${
                              r.empSearch.trim() && !emp ? 'text-rose-700 bg-rose-50/50' : 'text-slate-900'
                            }`}
                          />
                        </td>
                        <td className="px-2 border-r border-slate-200 bg-emerald-50/40 font-mono text-[11px] font-bold text-emerald-700 whitespace-nowrap">
                          {emp?.smaId || <span className="text-slate-400 font-normal">-</span>}
                        </td>
                        <td className="px-2 border-r border-slate-200 bg-sky-50/40 font-mono text-[11px] font-bold text-sky-700 whitespace-nowrap">
                          {emp?.smagId || <span className="text-slate-400 font-normal">-</span>}
                        </td>
                        <td className="p-0 border-r border-slate-200">
                          <input
                            type="text"
                            list="gi-pic-list"
                            disabled={isWriteLocked || busy || isLockedUser}
                            value={isLockedUser ? defaultPic : r.prosesBy}
                            onChange={(e) => updateCell(r.rowKey, 'prosesBy', e.target.value.toUpperCase())}
                            className="w-full h-9 px-2 bg-transparent text-xs font-semibold text-slate-900 uppercase focus:outline-none focus:bg-sky-50 focus:ring-1 focus:ring-inset focus:ring-[#0b6bcb] disabled:opacity-65"
                          />
                        </td>
                        <td className="p-0 border-r border-slate-200 bg-violet-50/20">
                          <input
                            type="text"
                            disabled={isWriteLocked || busy}
                            value={r.remarks}
                            onChange={(e) => updateCell(r.rowKey, 'remarks', e.target.value.toUpperCase())}
                            placeholder="No. MSR Backlog / Catatan"
                            className="w-full h-9 px-2 bg-transparent text-xs text-slate-900 uppercase focus:outline-none focus:bg-violet-50 focus:ring-1 focus:ring-inset focus:ring-violet-500 disabled:opacity-50"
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
                className="inline-flex items-center gap-1.5 min-h-[38px] px-5 py-1.5 rounded-md bg-rose-600 hover:bg-rose-700 text-white font-semibold text-xs shadow-xs transition disabled:opacity-45 disabled:cursor-not-allowed"
              >
                <Save className="w-3.5 h-3.5" />
                {busy
                  ? 'Menyimpan...'
                  : !isOnlineReady
                    ? 'Terkunci (Offline)'
                    : `Simpan GI (${rows.length} Baris)`}
              </button>
            </div>
          </form>
        </div>
      </div>

      {/* GI Log */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4 shadow-xs">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h3 className="text-sm font-bold text-slate-900">
              Log Transaksi Goods Issued (GI)
            </h3>
            <p className="text-xs text-slate-500">
              Setiap baris dapat diedit atau di-Void oleh Supervisor / Shift Admin.
            </p>
          </div>
          <div className="flex flex-wrap gap-2">
            <input
              type="text"
              value={searchLog}
              onChange={(e) => setSearchLog(e.target.value)}
              placeholder="Cari Doc, Item, Karyawan, PIC..."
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
                <th className="py-2.5 px-3">Doc. Number</th>
                <th className="py-2.5 px-2">Dept</th>
                <th className="py-2.5 px-3">Item Number</th>
                <th className="py-2.5 px-3">Description</th>
                <th className="py-2.5 px-2 text-right">Qty</th>
                <th className="py-2.5 px-3">Unit</th>
                <th className="py-2.5 px-3">Karyawan (ID SMA)</th>
                <th className="py-2.5 px-3">PIC</th>
                <th className="py-2.5 px-3">Remarks</th>
                <th className="py-2.5 px-3 text-center">Aksi</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filteredLogs.length === 0 ? (
                <tr>
                  <td colSpan={12} className="py-6 text-center text-slate-500">
                    Belum ada transaksi GI.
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
                        <span className="px-2 py-0.5 rounded bg-slate-100 font-bold text-slate-800">
                          {r.subinv}
                        </span>
                      </td>
                      <td className="py-2 px-3 font-mono font-bold text-sky-700">{r.docNumber}</td>
                      <td className="py-2 px-2 font-bold">{r.dept}</td>
                      <td className="py-2 px-3 font-mono font-bold text-slate-900">{r.itemNumber}</td>
                      <td className="py-2 px-3 text-slate-700">{r.description}</td>
                      <td className="py-2 px-2 text-right font-mono font-bold text-rose-700 tabular-nums">
                        -{r.qty}
                      </td>
                      <td className="py-2 px-3">{r.equipNumber || '-'}</td>
                      <td className="py-2 px-3">
                        <div className="font-bold text-slate-900">{r.employeeName}</div>
                        <div className="text-[10px] font-mono text-emerald-700">
                          {r.employeeId} &bull; {r.smagId || '-'}
                        </div>
                      </td>
                      <td className="py-2 px-3 text-amber-700 font-semibold">{r.prosesBy}</td>
                      <td className="py-2 px-3 text-[11px] text-violet-700 max-w-[180px] truncate" title={r.remarks || ''}>
                        {r.remarks || '-'}
                      </td>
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
