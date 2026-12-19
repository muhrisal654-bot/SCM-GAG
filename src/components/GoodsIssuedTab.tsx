import React, { useEffect, useMemo, useState } from 'react';
import {
  DEPT_OPTIONS,
  MONTHS,
  SHIFT_OPTIONS,
  SUBINV_OPTIONS,
  computePartStockSummary,
  findPart,
  getActiveParts,
  getTodayIsoDate,
  isServerAdminAccount,
} from '../data/defaults';
import type { AppState, GITransaction, UserAccount } from '../types/warehouse';
import { DataListInput, type DataListOption } from './DataListInput';
import { EquipmentSelector } from './EquipmentSelector';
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

  const [date, setDate] = useState(appState.sohSyncDate || getTodayIsoDate());
  const [shift, setShift] = useState(
    currentUser?.shift === 'NIGHT SHIFT' ? 'NIGHT SHIFT' : 'DAY SHIFT'
  );
  const [subinv, setSubinv] = useState('HUBWH');
  const [docNumber, setDocNumber] = useState('');
  const [dept, setDept] = useState('MNTC');
  const [itemNumber, setItemNumber] = useState('');
  const [qty, setQty] = useState('');
  const [empSearch, setEmpSearch] = useState('');
  const [empSmaId, setEmpSmaId] = useState('');
  const [empSmagId, setEmpSmagId] = useState('');
  const [equip, setEquip] = useState('');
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

  const monthPreview = useMemo(() => {
    const mIdx = date ? parseInt(date.split('-')[1], 10) - 1 : 11;
    return MONTHS[Math.max(0, Math.min(11, mIdx))];
  }, [date]);

  const part = useMemo(() => findPart(appState.masterParts, itemNumber), [appState.masterParts, itemNumber]);

  const availStock = useMemo(() => {
    if (!part) return null;
    return computePartStockSummary(appState, part, subinv).sohFisik;
  }, [appState.grTransactions, appState.giTransactions, appState.sohBaselineEpoch, part, subinv]);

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

  const employeeOptions: DataListOption[] = useMemo(
    () =>
      appState.masterEmployees.map((e) => ({
        value: e.name,
        label: `${e.smaId} · ${e.dept}`,
        sublabel: e.smagId,
      })),
    [appState.masterEmployees]
  );

  const picOptions: DataListOption[] = useMemo(() => {
    if (isLockedUser && currentUser?.name) {
      return [{ value: currentUser.name }];
    }
    return appState.warehouseStaff.map((s) => ({ value: s }));
  }, [appState.warehouseStaff, isLockedUser, currentUser]);

  const deptMatch = useMemo(
    () => DEPT_OPTIONS.find((d) => d.value.toUpperCase() === dept.trim().toUpperCase()),
    [dept]
  );

  const empMatch = useMemo(() => {
    const q = empSearch.trim().toUpperCase();
    return appState.masterEmployees.find(
      (e) =>
        e.name.toUpperCase() === q ||
        e.smaId.toUpperCase() === q ||
        e.smagId.toUpperCase() === q
    );
  }, [appState.masterEmployees, empSearch]);

  const handleEmpChange = (val: string) => {
    setEmpSearch(val);
    const q = val.trim().toUpperCase();
    const match = appState.masterEmployees.find(
      (e) =>
        e.name.toUpperCase() === q ||
        e.smaId.toUpperCase() === q ||
        e.smagId.toUpperCase() === q
    );
    if (match) {
      setEmpSmaId(match.smaId);
      setEmpSmagId(match.smagId);
    } else {
      setEmpSmaId('');
      setEmpSmagId('');
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (isViewer) {
      showToast('Akun Viewer hanya dapat melihat dan memfilter data.', 'error');
      return;
    }
    if (!isOnlineReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung. Input GI dikunci untuk mencegah penumpukan data.', 'error');
      return;
    }
    if (isSubmitting) return;
    if (!part) {
      showToast('Item Number tidak ditemukan di Item Master!', 'error');
      return;
    }
    if (!deptMatch) {
      showToast('Validasi Dept Gagal: Pilih Dept yang valid dari daftar!', 'error');
      return;
    }
    if (!empMatch) {
      showToast('Validasi Karyawan Gagal: Pilih Nama Karyawan dari Master PT SMA!', 'error');
      return;
    }

    const docClean = docNumber.trim().toUpperCase();
    const qNum = Number(qty);
    const nowEpoch = Date.now();
    const hasRecentDuplicate = appState.giTransactions.some(
      (g) =>
        g.status !== 'VOID' &&
        g.date === date &&
        g.docNumber.toUpperCase() === docClean &&
        g.itemNumber.toUpperCase() === part.itemNumber.toUpperCase() &&
        Number(g.qty) === qNum &&
        (!g.createdEpoch || nowEpoch - g.createdEpoch < 60000)
    );
    if (hasRecentDuplicate) {
      showToast('Data GI identik baru saja dikirim. Cek Log Transaksi untuk menghindari duplikasi.', 'error');
      return;
    }

    const eqTyped = equip.trim().toUpperCase();
    const newTx: GITransaction = {
      id: 'GI-' + nowEpoch,
      date,
      month: monthPreview,
      shift,
      subinv,
      docNumber: docClean,
      dept: deptMatch.value,
      itemNumber: part.itemNumber,
      description: part.description,
      qty: qNum,
      uom: part.uom,
      equipCode: eqTyped,
      equipNumber: eqTyped,
      employeeId: empMatch.smaId,
      smagId: empMatch.smagId,
      employeeName: empMatch.name,
      prosesBy: prosesBy.trim().toUpperCase() || 'MUH. RISAL',
      status: 'ACTIVE',
    };

    const ok = await onSubmitGI(newTx);
    if (ok !== false) {
      setDocNumber('');
      setItemNumber('');
      setQty('');
    }
  };

  const filteredLogs = appState.giTransactions.filter((r) => {
    if (filterDate && r.date !== filterDate) return false;
    const q = searchLog.trim().toUpperCase();
    if (!q) return true;
    return (
      r.docNumber.toUpperCase().includes(q) ||
      r.itemNumber.toUpperCase().includes(q) ||
      (r.employeeName || '').toUpperCase().includes(q) ||
      (r.prosesBy || '').toUpperCase().includes(q)
    );
  });

  return (
    <div className="space-y-6">
      <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-800 pb-4">
          <div>
            <h2 className="text-base font-extrabold text-white">
              Form Input Goods Issued (GI) — Pengeluaran Barang
            </h2>
            <p className="text-xs text-slate-400 mt-0.5">
              Input pengeluaran material dengan data list validasi Item Master, Karyawan PT SMA, Dept, Shift &amp; Sub Inventory.
            </p>
          </div>
          <span className="px-3 py-1 rounded-xl bg-rose-500/15 border border-rose-500/30 text-rose-300 text-xs font-bold">
            Auto-Update SOH HUBWH / BACKLOG
          </span>
        </div>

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
          <div className="bg-amber-950/60 border border-amber-700/70 text-amber-200 rounded-xl px-4 py-3 text-xs font-bold">
            Mode Viewer: Anda hanya dapat melihat dan memfilter log Goods Issued (GI). Input &amp; Edit dinonaktifkan.
          </div>
        )}

        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1">1. DATE (Tanggal GI) *</label>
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
              <label className="block text-xs font-bold text-yellow-400 mb-1">MONTH [AUTO FORMULA]</label>
              <input
                type="text"
                readOnly
                value={monthPreview}
                className="w-full min-h-[44px] bg-slate-900 border border-slate-800 rounded-xl px-3 font-mono font-bold text-yellow-400"
              />
            </div>
            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1">2. SHIFT *</label>
              <DataListInput
                value={shift}
                onChange={setShift}
                options={SHIFT_OPTIONS}
                required
                disabled={isWriteLocked}
                placeholder="Pilih Shift..."
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1">3. SUB INVENTORY *</label>
              <DataListInput
                value={subinv}
                onChange={setSubinv}
                options={SUBINV_OPTIONS}
                required
                disabled={isWriteLocked}
                uppercase
                placeholder="Pilih Subinv..."
              />
            </div>
            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1">4. DOC. NUMBER (No. MSR / SRO) *</label>
              <input
                type="text"
                required
                disabled={isWriteLocked}
                value={docNumber}
                onChange={(e) => setDocNumber(e.target.value.toUpperCase())}
                placeholder="Contoh: MSR26001245"
                className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono uppercase disabled:opacity-60"
              />
            </div>
            {/* DEPT: Built like employee validation column */}
            <div>
              <div className="flex items-center justify-between mb-1">
                <label className="block text-xs font-bold text-slate-300">5. DEPT. (Validasi) *</label>
                <span
                  className={`text-[10px] font-bold ${
                    deptMatch ? 'text-emerald-400' : 'text-rose-400'
                  }`}
                >
                  {deptMatch ? `VALID (${deptMatch.value})` : 'Pilih Dept Valid'}
                </span>
              </div>
              <DataListInput
                value={dept}
                onChange={setDept}
                options={DEPT_OPTIONS}
                required
                disabled={isWriteLocked}
                uppercase
                placeholder="Ketik atau pilih Dept..."
              />
            </div>
          </div>

          {/* Item Number: Typeable + Data Validasi from Item Master */}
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
                showValidationIndicator
                invalidLabel="Item tidak ditemukan di Item Master"
                placeholder="Ketik / Pilih Item..."
                className="font-mono font-bold"
              />
            </div>
            <div className="sm:col-span-5">
              <label className="block text-xs font-bold text-yellow-400 mb-1">DESCRIPTION [AUTO XLOOKUP]</label>
              <input
                type="text"
                readOnly
                value={part ? part.description : ''}
                placeholder="Otomatis dari Item Master..."
                className="w-full min-h-[44px] bg-slate-900 border border-slate-800 rounded-xl px-3 text-slate-200 font-semibold"
              />
            </div>
            <div className="sm:col-span-3">
              <label className="block text-xs font-bold text-slate-300 mb-1">
                7. QTY ISSUED *{' '}
                {part && availStock !== null && (
                  <span className="text-emerald-400 font-mono">
                    (Stok {subinv}: {availStock} {part.uom})
                  </span>
                )}
              </label>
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

          {/* Employee Validation Box */}
          <div className="bg-[#0f172a] border border-slate-800 rounded-2xl p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <span className="text-xs font-extrabold text-yellow-400 uppercase tracking-wider">
                8. Validasi Karyawan PT Samudera Mulia Abadi (Ketik Nama / ID SMA)
              </span>
              <span
                className={`px-2.5 py-0.5 rounded-full text-[11px] font-bold ${
                  empMatch
                    ? 'bg-emerald-500/20 border border-emerald-500/40 text-emerald-300'
                    : empSearch.trim()
                      ? 'bg-rose-500/20 border border-rose-500/40 text-rose-300'
                      : 'bg-slate-800 text-slate-400'
                }`}
              >
                {empMatch
                  ? `VALID — ${empMatch.name} (${empMatch.dept})`
                  : empSearch.trim()
                    ? 'INVALID — Pilih karyawan dari daftar Master PT SMA'
                    : 'Menunggu Input Nama / ID Karyawan'}
              </span>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-12 gap-3">
              <div className="sm:col-span-6">
                <label className="block text-[11px] font-bold text-slate-400 mb-1">
                  Cari &amp; Pilih Nama Karyawan atau ID SMA/SMAG *
                </label>
                <DataListInput
                  value={empSearch}
                  onChange={handleEmpChange}
                  options={employeeOptions}
                  required
                  disabled={isWriteLocked}
                  placeholder="Ketik nama (mis. WAHAB / SUPRIYANTO) atau ID SMA..."
                />
              </div>
              <div className="sm:col-span-3">
                <label className="block text-[11px] font-bold text-emerald-400 mb-1">
                  EMPLOYEE ID (SMA) [AUTO]
                </label>
                <input
                  type="text"
                  readOnly
                  value={empSmaId}
                  placeholder="SMA..."
                  className="w-full min-h-[44px] bg-slate-900 border border-slate-800 rounded-xl px-3 font-mono font-bold text-emerald-400"
                />
              </div>
              <div className="sm:col-span-3">
                <label className="block text-[11px] font-bold text-sky-400 mb-1">ID SMAG [AUTO]</label>
                <input
                  type="text"
                  readOnly
                  value={empSmagId}
                  placeholder="SMAG..."
                  className="w-full min-h-[44px] bg-slate-900 border border-slate-800 rounded-xl px-3 font-mono font-bold text-sky-400"
                />
              </div>
            </div>
          </div>

          {/* Equipment, PIC & Submit */}
          <div className="grid grid-cols-1 sm:grid-cols-12 gap-4 items-end">
            <div className="sm:col-span-5">
              <label className="block text-xs font-bold text-slate-300 mb-1">
                9. EQUIP. (Validasi Unit / New Eq / Oracle No)
              </label>
              <EquipmentSelector
                value={equip}
                onChange={setEquip}
                masterEquip={appState.masterEquip}
                disabled={isWriteLocked}
                placeholder="Ketik / Pilih Unit (mis. EX-226 / ADT-70)..."
              />
            </div>
            <div className="sm:col-span-4">
              <label className="block text-xs font-bold text-slate-300 mb-1">
                10. PROSES BY (PIC Warehouse) *{' '}
                {isLockedUser && (
                  <span className="text-yellow-400 font-mono text-[10px]">(Terkunci Akun)</span>
                )}
              </label>
              <div className="flex gap-1.5">
                <DataListInput
                  value={prosesBy}
                  onChange={setProsesBy}
                  options={picOptions}
                  required
                  disabled={isWriteLocked || isLockedUser}
                  uppercase
                  placeholder="Pilih / Ketik PIC..."
                />
                {!isViewer && !isLockedUser && (
                  <button
                    type="button"
                    disabled={!isOnlineReady || isSubmitting}
                    onClick={onOpenAddPic}
                    title="Tambah Nama PIC"
                    className="min-h-[44px] px-3.5 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-yellow-400 font-black shrink-0 disabled:opacity-40 disabled:cursor-not-allowed"
                  >
                    +
                  </button>
                )}
              </div>
            </div>
            <div className="sm:col-span-3">
              <button
                type="submit"
                disabled={isWriteLocked}
                className="w-full min-h-[44px] bg-rose-600 hover:bg-rose-500 text-white font-extrabold rounded-xl shadow-lg transition text-xs sm:text-sm disabled:opacity-45 disabled:cursor-not-allowed"
              >
                {isSubmitting ? 'Menyimpan...' : !isOnlineReady ? 'Terkunci (Offline)' : 'Simpan Transaksi GI'}
              </button>
            </div>
          </div>
        </form>
      </div>

      {/* GI Log */}
      <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h3 className="text-sm font-extrabold text-white">
              Log Transaksi Goods Issued (GI)
            </h3>
            <p className="text-xs text-slate-400">
              Setiap baris dapat diedit atau di-Void oleh Supervisor / Shift Admin.
            </p>
          </div>
          <div className="flex flex-wrap gap-2">
            <input
              type="text"
              value={searchLog}
              onChange={(e) => setSearchLog(e.target.value)}
              placeholder="Cari Doc, Item, Karyawan, PIC..."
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
                <th className="py-2.5 px-3">Doc. Number</th>
                <th className="py-2.5 px-2">Dept</th>
                <th className="py-2.5 px-3">Item Number</th>
                <th className="py-2.5 px-3">Description</th>
                <th className="py-2.5 px-2 text-right">Qty</th>
                <th className="py-2.5 px-3">Unit</th>
                <th className="py-2.5 px-3">Karyawan (ID SMA)</th>
                <th className="py-2.5 px-3">PIC</th>
                <th className="py-2.5 px-3 text-center">Aksi</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-800">
              {filteredLogs.length === 0 ? (
                <tr>
                  <td colSpan={11} className="py-6 text-center text-slate-500">
                    Belum ada transaksi GI.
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
                        <span className="px-2 py-0.5 rounded bg-slate-800 font-bold text-slate-200">
                          {r.subinv}
                        </span>
                      </td>
                      <td className="py-2.5 px-3 font-mono font-bold text-sky-400">{r.docNumber}</td>
                      <td className="py-2.5 px-2 font-bold">{r.dept}</td>
                      <td className="py-2.5 px-3 font-mono font-bold text-white">{r.itemNumber}</td>
                      <td className="py-2.5 px-3 text-slate-300">{r.description}</td>
                      <td className="py-2.5 px-2 text-right font-mono font-bold text-rose-400 tabular-nums">
                        -{r.qty}
                      </td>
                      <td className="py-2.5 px-3">{r.equipNumber || '-'}</td>
                      <td className="py-2.5 px-3">
                        <div className="font-bold text-white">{r.employeeName}</div>
                        <div className="text-[10px] font-mono text-emerald-400">
                          {r.employeeId} &bull; {r.smagId || '-'}
                        </div>
                      </td>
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
