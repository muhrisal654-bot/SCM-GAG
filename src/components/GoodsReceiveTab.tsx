import React, { useEffect, useMemo, useState } from 'react';
import {
  SUBINV_OPTIONS,
  TRANSPORT_OPTIONS,
  diffDays,
  findPart,
  formatDisplayDate,
  formatIDR,
  getActiveParts,
  getPriorityRule,
  getTodayIsoDate,
  isServerAdminAccount,
} from '../data/defaults';
import type { AppState, GRTransaction, UserAccount } from '../types/warehouse';
import { DataListInput, type DataListOption } from './DataListInput';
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

  const [date, setDate] = useState(appState.sohSyncDate || getTodayIsoDate());
  const [subinv, setSubinv] = useState('HUBWH');
  const [suratJalan, setSuratJalan] = useState('');
  const [poNumber, setPoNumber] = useState('');
  const [msrNumber, setMsrNumber] = useState('');
  const [itemNumber, setItemNumber] = useState('');
  const [qty, setQty] = useState('');
  const [transportasi, setTransportasi] = useState('KAPAL / LCT');
  const isLockedUser = Boolean(currentUser?.name && !isServerAdminAccount(currentUser));
  const [prosesBy, setProsesBy] = useState(
    currentUser?.name ? currentUser.name : appState.warehouseStaff[0] || 'MUH. RISAL'
  );

  useEffect(() => {
    if (currentUser?.name && !isServerAdminAccount(currentUser)) {
      setProsesBy(currentUser.name);
    }
  }, [currentUser]);

  const [searchLog, setSearchLog] = useState('');
  const [filterDate, setFilterDate] = useState('');

  useEffect(() => {
    if (prefillData) {
      setPoNumber(prefillData.po);
      setMsrNumber(prefillData.msr);
      setItemNumber(prefillData.item);
      setQty(String(prefillData.qty));
      onClearPrefill();
    }
  }, [prefillData, onClearPrefill]);

  const activeParts = useMemo(() => getActiveParts(appState.masterParts), [appState.masterParts]);

  const partOptions: DataListOption[] = useMemo(
    () =>
      activeParts.map((p) => ({
        value: p.itemNumber,
        label: p.description,
        sublabel: p.uom,
      })),
    [activeParts]
  );

  const poOptions: DataListOption[] = useMemo(() => {
    const unique = Array.from(new Set(appState.prgrList.map((r) => r.poNumber)));
    return [
      ...unique.map((po) => ({ value: po })),
      { value: 'CASH SORONG', label: 'Pembelian Cash Lokal' },
    ];
  }, [appState.prgrList]);

  const msrOptions: DataListOption[] = useMemo(() => {
    const unique = Array.from(new Set(appState.prgrList.map((r) => r.msrNumber)));
    return unique.map((m) => ({ value: m }));
  }, [appState.prgrList]);

  const picOptions: DataListOption[] = useMemo(() => {
    if (isLockedUser && currentUser?.name) {
      return [{ value: currentUser.name }];
    }
    return appState.warehouseStaff.map((s) => ({ value: s }));
  }, [appState.warehouseStaff, isLockedUser, currentUser]);

  const prMatch = useMemo(() => {
    const poKey = poNumber.trim().toUpperCase();
    const msrKey = msrNumber.trim().toUpperCase();
    return (
      appState.prgrList.find(
        (r) =>
          String(r.poNumber).toUpperCase() === poKey &&
          String(r.msrNumber).toUpperCase() === msrKey
      ) || appState.prgrList.find((r) => String(r.poNumber).toUpperCase() === poKey)
    );
  }, [appState.prgrList, poNumber, msrNumber]);

  const effectivePart = useMemo(() => {
    return findPart(appState.masterParts, itemNumber);
  }, [appState.masterParts, itemNumber]);

  const prPreview = useMemo(() => {
    const poKey = poNumber.trim().toUpperCase();
    if (poKey === 'CASH SORONG') return 'CASH SORONG';
    if (prMatch) return prMatch.prNumber;
    return poKey && msrNumber.trim() ? 'MANUAL / TIDAK DI PR-GR' : '';
  }, [poNumber, msrNumber, prMatch]);

  const pricePreview = useMemo(() => {
    const q = Number(qty) || 0;
    const unitCost = prMatch
      ? Number(prMatch.unitCost) || (effectivePart ? Number(effectivePart.unitValue) : 0)
      : effectivePart
        ? Number(effectivePart.unitValue) || 0
        : 0;
    return formatIDR(q * unitCost);
  }, [qty, prMatch, effectivePart]);

  const slaPreview = useMemo(() => {
    if (poNumber.trim().toUpperCase() === 'CASH SORONG') return 'CASH (0 Hari)';
    if (!prMatch) return '-';
    const rule = getPriorityRule(prMatch.priority);
    const refApprovedFirst = prMatch.approvedDateFirst || prMatch.approvedDate;
    const days = Math.max(0, diffDays(refApprovedFirst, date));
    const status = days <= rule.targetDays ? 'ACHIEVE' : 'NOT ACHIEVE';
    return `${days} Hr / Target ${rule.targetDays} Hr (${status})`;
  }, [poNumber, prMatch, date]);

  const handlePOSelect = (opt: DataListOption) => {
    const found = appState.prgrList.find((r) => r.poNumber.toUpperCase() === opt.value.toUpperCase());
    if (found) {
      setMsrNumber(found.msrNumber);
      if (found.itemNumber) setItemNumber(found.itemNumber);
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (isViewer) {
      showToast('Akun Viewer hanya dapat melihat dan memfilter data.', 'error');
      return;
    }
    if (!isOnlineReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung. Input GR dikunci untuk mencegah penumpukan data.', 'error');
      return;
    }
    if (isSubmitting) return;
    if (!effectivePart) {
      showToast('Item Number tidak ditemukan di Item Master!', 'error');
      return;
    }
    const qNum = Number(qty);
    const sjClean = suratJalan.trim().toUpperCase();
    const poClean = poNumber.trim().toUpperCase();
    const nowEpoch = Date.now();
    const hasRecentDuplicate = appState.grTransactions.some(
      (g) =>
        g.status !== 'VOID' &&
        g.date === date &&
        g.suratJalan.toUpperCase() === sjClean &&
        g.poNumber.toUpperCase() === poClean &&
        g.itemNumber.toUpperCase() === effectivePart.itemNumber.toUpperCase() &&
        Number(g.qty) === qNum &&
        (!g.createdEpoch || nowEpoch - g.createdEpoch < 60000)
    );
    if (hasRecentDuplicate) {
      showToast('Data GR identik baru saja dikirim. Cek Log Transaksi untuk menghindari duplikasi.', 'error');
      return;
    }

    const unitCost = prMatch
      ? Number(prMatch.unitCost) || effectivePart.unitValue
      : effectivePart.unitValue || 0;

    const newTx: GRTransaction = {
      id: 'GR-' + nowEpoch,
      date,
      subinv,
      suratJalan: sjClean,
      poNumber: poClean,
      msrNumber: msrNumber.trim().toUpperCase(),
      prNumber: prPreview || 'MANUAL',
      itemNumber: effectivePart.itemNumber,
      description: effectivePart.description,
      qty: qNum,
      uom: effectivePart.uom,
      price: qNum * unitCost,
      dept: prMatch ? prMatch.dept : 'MNTC',
      transportasi: transportasi.trim().toUpperCase(),
      prosesBy: prosesBy.trim().toUpperCase() || 'MUH. RISAL',
      status: 'ACTIVE',
    };

    const ok = await onSubmitGR(newTx);
    if (ok !== false) {
      setSuratJalan('');
      setQty('');
    }
  };

  const filteredLogs = appState.grTransactions.filter((r) => {
    if (filterDate && r.date !== filterDate) return false;
    const q = searchLog.trim().toUpperCase();
    if (!q) return true;
    return (
      r.poNumber.toUpperCase().includes(q) ||
      r.msrNumber.toUpperCase().includes(q) ||
      r.itemNumber.toUpperCase().includes(q) ||
      r.suratJalan.toUpperCase().includes(q) ||
      (r.transportasi || '').toUpperCase().includes(q)
    );
  });

  return (
    <div className="space-y-6">
      <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-800 pb-4">
          <div>
            <h2 className="text-base font-extrabold text-white">
              Form Input Goods Receive (GR) — Penerimaan Barang
            </h2>
            <p className="text-xs text-slate-400 mt-0.5">
              Input penerimaan barang dengan ketik &amp; data list validasi pada Item Number, Transportasi, PO/MSR, dan Proses By.
            </p>
          </div>
          <span className="px-3 py-1 rounded-xl bg-emerald-500/15 border border-emerald-500/30 text-emerald-300 text-xs font-bold">
            {prMatch ? `MATCH PR-GR (P${getPriorityRule(prMatch.priority).code})` : 'Auto Lookup PR-GR'}
          </span>
        </div>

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
          <div className="bg-amber-950/60 border border-amber-700/70 text-amber-200 rounded-xl px-4 py-3 text-xs font-bold">
            Mode Viewer: Anda hanya dapat melihat dan memfilter log Goods Receive (GR). Input &amp; Edit dinonaktifkan.
          </div>
        )}

        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1">1. DATE (Tanggal GR) *</label>
              <input
                type="date"
                required
                disabled={isWriteLocked}
                value={date}
                onChange={(e) => setDate(e.target.value)}
                className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-semibold disabled:opacity-60"
              />
            </div>
            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1">2. SUB INVENTORY *</label>
              <DataListInput
                value={subinv}
                onChange={setSubinv}
                options={SUBINV_OPTIONS.filter((o) => o.value !== 'UNKNOWN')}
                required
                disabled={isWriteLocked}
                uppercase
                placeholder="Pilih Subinv..."
              />
            </div>
            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1">3. NOMOR SURAT JALAN *</label>
              <input
                type="text"
                required
                disabled={isWriteLocked}
                value={suratJalan}
                onChange={(e) => setSuratJalan(e.target.value.toUpperCase())}
                placeholder="Contoh: SJ/SRG/2026/0881"
                className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono uppercase disabled:opacity-60"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1">4. PO / CASH *</label>
              <DataListInput
                value={poNumber}
                onChange={setPoNumber}
                options={poOptions}
                onSelectOption={handlePOSelect}
                required
                disabled={isWriteLocked}
                uppercase
                placeholder="Ketik / Pilih PO..."
                className="font-mono font-bold"
              />
            </div>
            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1">5. MSR / SRO *</label>
              <DataListInput
                value={msrNumber}
                onChange={setMsrNumber}
                options={msrOptions}
                required
                disabled={isWriteLocked}
                uppercase
                placeholder="Ketik / Pilih MSR/SRO..."
                className="font-mono font-bold"
              />
            </div>
            <div>
              <label className="block text-xs font-bold text-yellow-400 mb-1">PR NUMBER [AUTO XLOOKUP]</label>
              <input
                type="text"
                readOnly
                value={prPreview}
                placeholder="Otomatis dari PR-GR..."
                className="w-full min-h-[44px] bg-slate-900 border border-slate-800 rounded-xl px-3 font-mono font-bold text-yellow-400"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-12 gap-4">
            <div className="sm:col-span-4">
              <label className="block text-xs font-bold text-slate-300 mb-1">6. ITEM NUMBER *</label>
              <DataListInput
                value={itemNumber}
                onChange={setItemNumber}
                options={partOptions}
                required
                disabled={isWriteLocked}
                uppercase
                placeholder="Ketik / Pilih Item..."
                className="font-mono font-bold"
              />
            </div>
            <div className="sm:col-span-5">
              <label className="block text-xs font-bold text-yellow-400 mb-1">DESCRIPTION [AUTO XLOOKUP]</label>
              <input
                type="text"
                readOnly
                value={effectivePart ? effectivePart.description : ''}
                placeholder="Otomatis dari Item Master..."
                className="w-full min-h-[44px] bg-slate-900 border border-slate-800 rounded-xl px-3 text-slate-200 font-semibold"
              />
            </div>
            <div className="sm:col-span-3">
              <label className="block text-xs font-bold text-slate-300 mb-1">7. QTY RECEIVED *</label>
              <input
                type="number"
                min="0.01"
                step="any"
                required
                disabled={isWriteLocked}
                value={qty}
                onChange={(e) => setQty(e.target.value)}
                placeholder="0"
                className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono font-bold disabled:opacity-60"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-12 gap-4 items-end">
            <div className="sm:col-span-3">
              <label className="block text-xs font-bold text-slate-300 mb-1">8. TRANSPORTASI *</label>
              <DataListInput
                value={transportasi}
                onChange={setTransportasi}
                options={TRANSPORT_OPTIONS}
                required
                disabled={isWriteLocked}
                uppercase
                placeholder="Ketik / Pilih Transportasi..."
              />
            </div>
            <div className="sm:col-span-2">
              <label className="block text-xs font-bold text-emerald-400 mb-1">TOTAL PRICE [AUTO]</label>
              <input
                type="text"
                readOnly
                value={pricePreview}
                className="w-full min-h-[44px] bg-slate-900 border border-slate-800 rounded-xl px-3 font-mono font-bold text-emerald-400"
              />
            </div>
            <div className="sm:col-span-2">
              <label
                className="block text-xs font-bold text-amber-400 mb-1"
                title="Dihitung dari Approved Date (first time) ke Receipt Date (Tanggal GR)"
              >
                SLA LEAD TIME
              </label>
              <input
                type="text"
                readOnly
                value={slaPreview}
                title={
                  prMatch
                    ? `Approved (1st): ${formatDisplayDate(prMatch.approvedDateFirst || prMatch.approvedDate)} → Receipt: ${formatDisplayDate(date)}`
                    : 'Dihitung dari Approved Date (first time) → Receipt Date'
                }
                className="w-full min-h-[44px] bg-slate-900 border border-slate-800 rounded-xl px-3 font-mono font-bold text-amber-300 text-xs"
              />
            </div>
            <div className="sm:col-span-3">
              <label className="block text-xs font-bold text-slate-300 mb-1">
                9. PROSES BY (PIC) *{' '}
                {isLockedUser && (
                  <span className="text-yellow-400 font-mono text-[10px]">(Terkunci Akun)</span>
                )}
              </label>
              <DataListInput
                value={prosesBy}
                onChange={setProsesBy}
                options={picOptions}
                required
                disabled={isWriteLocked || isLockedUser}
                uppercase
                placeholder="Ketik / Pilih PIC..."
              />
            </div>
            <div className="sm:col-span-2">
              <button
                type="submit"
                disabled={isWriteLocked}
                className="w-full min-h-[44px] bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold rounded-xl shadow-lg transition text-xs sm:text-sm disabled:opacity-45 disabled:cursor-not-allowed"
              >
                {isSubmitting ? 'Menyimpan...' : !isOnlineReady ? 'Terkunci (Offline)' : 'Simpan GR'}
              </button>
            </div>
          </div>
        </form>
      </div>

      {/* GR Log */}
      <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h3 className="text-sm font-extrabold text-white">Log Transaksi Goods Receive (GR)</h3>
            <p className="text-xs text-slate-400">
              Klik <strong>Edit</strong> untuk mengubah transaksi langsung di HP atau PC.
            </p>
          </div>
          <div className="flex flex-wrap gap-2">
            <input
              type="text"
              value={searchLog}
              onChange={(e) => setSearchLog(e.target.value)}
              placeholder="Cari PO, MSR, Item, SJ, Trans..."
              className="min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs text-white w-56"
            />
            <input
              type="date"
              value={filterDate}
              onChange={(e) => setFilterDate(e.target.value)}
              className="min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs text-white"
            />
          </div>
        </div>

        <div className="overflow-x-auto border border-slate-800 rounded-xl">
          <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
            <thead className="bg-slate-900 text-slate-300">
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
            <tbody className="divide-y divide-slate-800">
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
                      className={isVoid ? 'bg-rose-950/30 text-slate-500 line-through' : 'hover:bg-slate-800/60'}
                    >
                      <td className="py-2.5 px-3 font-mono">{r.date}</td>
                      <td className="py-2.5 px-2">
                        <span className="px-2 py-0.5 rounded bg-emerald-500/20 text-emerald-300 font-bold">
                          {r.subinv}
                        </span>
                      </td>
                      <td className="py-2.5 px-3 font-mono">{r.suratJalan}</td>
                      <td className="py-2.5 px-3 font-mono font-bold text-white">{r.poNumber}</td>
                      <td className="py-2.5 px-3 font-mono">{r.msrNumber}</td>
                      <td className="py-2.5 px-3 font-mono font-bold text-yellow-400">{r.prNumber}</td>
                      <td className="py-2.5 px-3 font-mono font-bold text-white">{r.itemNumber}</td>
                      <td className="py-2.5 px-3 text-slate-300">{r.description}</td>
                      <td className="py-2.5 px-2 text-right font-mono font-bold text-emerald-400 tabular-nums">
                        +{r.qty}
                      </td>
                      <td className="py-2.5 px-3 text-sky-300 font-semibold">{r.transportasi || '-'}</td>
                      <td className="py-2.5 px-3 text-right font-mono tabular-nums">{formatIDR(r.price)}</td>
                      <td className="py-2.5 px-3 text-yellow-300 font-semibold">{r.prosesBy}</td>
                      <td className="py-2.5 px-3 text-center">
                        {isVoid ? (
                          <span className="px-2 py-0.5 rounded bg-rose-900 text-rose-200 text-[10px] font-bold">
                            VOID
                          </span>
                        ) : isViewer ? (
                          <span className="text-[11px] text-slate-500">Read-Only</span>
                        ) : (
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              disabled={!isOnlineReady || isSubmitting}
                              onClick={() => onOpenEdit(r.id)}
                              className="min-h-[34px] px-2.5 py-1 rounded-lg bg-yellow-400/20 hover:bg-yellow-400 text-yellow-300 hover:text-slate-950 font-bold text-[11px] transition disabled:opacity-40 disabled:cursor-not-allowed"
                            >
                              Edit
                            </button>
                            <button
                              type="button"
                              disabled={!isOnlineReady || isSubmitting}
                              onClick={() => onRequestVoid(r.id)}
                              className="min-h-[34px] px-2.5 py-1 rounded-lg bg-rose-500/20 hover:bg-rose-600 text-rose-300 hover:text-white font-bold text-[11px] transition disabled:opacity-40 disabled:cursor-not-allowed"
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
