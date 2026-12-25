import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  SHIFT_OPTIONS,
  SMA_LOGO_URL,
  findPart,
  formatDisplayDate,
  generateNextTTBNumber,
  getActiveParts,
  getTodayIsoDate,
} from '../data/defaults';
import type {
  AppState,
  TandaTerimaItem,
  TandaTerimaRecord,
  UserAccount,
} from '../types/warehouse';
import { DataListInput, type DataListOption } from './DataListInput';
import { FormIntegrityBanner } from './FormIntegrityBanner';
import { SignatureStamp } from './SignatureStamp';

interface TandaTerimaTabProps {
  appState: AppState;
  currentUser: UserAccount | null;
  isOnlineReady: boolean;
  offlineReason?: string;
  isSubmitting?: boolean;
  onConnectCloud?: () => void;
  onSaveReceipt: (record: TandaTerimaRecord, openPrintAfter: boolean) => Promise<boolean> | boolean | void;
  onVoidReceipt: (id: string) => void;
  onPrintReceipt: (record: TandaTerimaRecord) => void;
  onUpdateReceiptGiMsr?: (id: string, giDoc: string, msrDoc: string) => Promise<boolean> | boolean | void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

type TandaTerimaFormItem = TandaTerimaItem & { qtyText: string };

const TTB_SUBINV_OPTIONS: DataListOption[] = [
  { value: 'HUBWH', label: 'HUBWH (Main Warehouse)' },
  { value: 'BACKLOG', label: 'BACKLOG' },
];

export const TandaTerimaTab: React.FC<TandaTerimaTabProps> = ({
  appState,
  currentUser,
  isOnlineReady,
  offlineReason,
  isSubmitting = false,
  onConnectCloud,
  onSaveReceipt,
  onVoidReceipt,
  onPrintReceipt,
  onUpdateReceiptGiMsr,
  showToast,
}) => {
  const isViewer = currentUser?.role === 'VIEWER';
  const isWriteLocked = isViewer || !isOnlineReady || isSubmitting;
  const submitLockRef = useRef(false);

  const [mode, setMode] = useState<'MANUAL' | 'AUTO_GI'>('MANUAL');
  const [date, setDate] = useState(appState.sohSyncDate || getTodayIsoDate());
  const [shift, setShift] = useState(
    currentUser?.shift === 'NIGHT SHIFT' ? 'NIGHT SHIFT' : 'DAY SHIFT'
  );
  const [sigMode, setSigMode] = useState<'AUTO' | 'QR' | 'IMAGE'>('AUTO');

  const currentAccount = useMemo(() => {
    if (!currentUser) return undefined;
    return (
      appState.users.find(
        (u) =>
          u.username.toUpperCase() === currentUser.username.toUpperCase() ||
          u.name.toUpperCase() === currentUser.name.toUpperCase()
      ) || currentUser
    );
  }, [appState.users, currentUser]);

  const handedBy = (currentAccount?.name || currentUser?.name || appState.warehouseStaff[0] || 'MUH. RISAL').toUpperCase();
  const handedRole = currentAccount?.role || currentUser?.role || 'Warehouseman PT. SMA';

  const defaultMengetahuiName = useMemo(() => {
    const preferred =
      appState.users.find(
        (u) =>
          u.name.toUpperCase() === (appState.signatories?.checkedBy || '').toUpperCase()
      ) ||
      appState.users.find((u) =>
        ['Supervisor', 'SUPERVISOR', 'Head Of Department', 'Foreman'].includes(u.role)
      ) ||
      appState.users[0];
    return preferred?.name || 'SUPERVISOR';
  }, [appState.users, appState.signatories]);

  const [mengetahuiName, setMengetahuiName] = useState<string>(defaultMengetahuiName);

  useEffect(() => {
    if (!appState.users.some((u) => u.name.toUpperCase() === mengetahuiName.toUpperCase())) {
      setMengetahuiName(defaultMengetahuiName);
    }
  }, [appState.users, mengetahuiName, defaultMengetahuiName]);

  const mengetahuiAccount = useMemo(() => {
    return appState.users.find(
      (u) => u.name.toUpperCase() === (mengetahuiName || '').trim().toUpperCase()
    );
  }, [appState.users, mengetahuiName]);

  const [msrDocNumber, setMsrDocNumber] = useState('');
  const [giDocNumber, setGiDocNumber] = useState('');
  const [giMsrModal, setGiMsrModal] = useState<{ id: string; docNumber: string; giDoc: string; msrDoc: string } | null>(null);

  const openTTBCount = useMemo(() => {
    return appState.tandaTerimaList.filter(
      (t) => t.status !== 'VOID' && (!t.statusTt || t.statusTt === 'OPEN')
    ).length;
  }, [appState.tandaTerimaList]);
  const [items, setItems] = useState<TandaTerimaFormItem[]>([
    {
      itemNumber: '',
      description: '',
      uom: '',
      qty: 0,
      qtyText: '',
      msrOrMr: '',
      stock: 'HUBWH',
      unitAndReceiver: '',
      notes: '',
    },
  ]);

  const [selectedGiIds, setSelectedGiIds] = useState<string[]>([]);
  const [giFilterDate, setGiFilterDate] = useState('');
  const [searchLog, setSearchLog] = useState('');
  const [filterLogDate, setFilterLogDate] = useState('');

  const nextDocNumber = useMemo(
    () => generateNextTTBNumber(appState.tandaTerimaList, date),
    [appState.tandaTerimaList, date]
  );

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

  const [filterStatusTt, setFilterStatusTt] = useState<'ALL' | 'OPEN' | 'CLOSED'>('ALL');

  const activeGIs = useMemo(
    () =>
      appState.giTransactions.filter(
        (g) => g.status !== 'VOID' && (!giFilterDate || g.date === giFilterDate)
      ),
    [appState.giTransactions, giFilterDate]
  );

  const handleItemNumberChange = (idx: number, rawItemNo: string) => {
    const part = findPart(appState.masterParts, rawItemNo);
    setItems((prev) =>
      prev.map((it, i) =>
        i === idx
          ? {
              ...it,
              itemNumber: rawItemNo.toUpperCase(),
              description: part ? part.description : '',
              uom: part ? part.uom : '',
            }
          : it
      )
    );
  };

  const updateItemField = (
    idx: number,
    field: keyof TandaTerimaFormItem,
    val: string | number
  ) => {
    setItems((prev) => prev.map((it, i) => (i === idx ? { ...it, [field]: val } : it)));
  };

  const handleQtyTextChange = (idx: number, rawVal: string) => {
    const normalized = rawVal.replace(/,/g, '.');
    if (normalized !== '' && !/^\d*\.?\d*$/.test(normalized)) return;
    const num = parseFloat(normalized);
    setItems((prev) =>
      prev.map((it, i) =>
        i === idx
          ? { ...it, qtyText: normalized, qty: Number.isFinite(num) ? num : 0 }
          : it
      )
    );
  };

  const addItemRow = () => {
    setItems((prev) => [
      ...prev,
      {
        itemNumber: '',
        description: '',
        uom: '',
        qty: 0,
        qtyText: '',
        msrOrMr: '',
        stock: 'HUBWH',
        unitAndReceiver: '',
        notes: '',
      },
    ]);
  };

  const removeItemRow = (idx: number) => {
    if (items.length <= 1) {
      setItems([
        {
          itemNumber: '',
          description: '',
          uom: '',
          qty: 0,
          qtyText: '',
          msrOrMr: '',
          stock: 'HUBWH',
          unitAndReceiver: '',
          notes: '',
        },
      ]);
      return;
    }
    setItems((prev) => prev.filter((_, i) => i !== idx));
  };

  const handlePullFromGI = () => {
    const picked = appState.giTransactions.filter((g) => selectedGiIds.includes(g.id));
    if (picked.length === 0) {
      showToast('Pilih minimal 1 baris transaksi GI terlebih dahulu.', 'error');
      return;
    }
    setItems(
      picked.map((g) => ({
        itemNumber: g.itemNumber,
        description: g.description,
        uom: g.uom || 'Ea',
        qty: g.qty,
        qtyText: String(g.qty),
        msrOrMr: g.docNumber,
        stock: g.subinv,
        unitAndReceiver: `${g.equipNumber ? g.equipNumber + ' / ' : ''}${g.employeeName}`,
        notes: `GI ${g.dept}`,
      }))
    );
    if (picked[0].shift) setShift(picked[0].shift);
    if (picked[0].date) setDate(picked[0].date);
    showToast(`${picked.length} item dari Log GI berhasil dimuat ke Tanda Terima!`, 'success');
  };

  const buildRecordFromSheet = (): TandaTerimaRecord | null => {
    const withItem: TandaTerimaItem[] = items
      .map((it) => {
        const part = findPart(appState.masterParts, it.itemNumber);
        const parsedQty = Number.isFinite(it.qty) && it.qty > 0 ? it.qty : parseFloat(it.qtyText) || 0;
        return {
          itemNumber: part ? part.itemNumber : it.itemNumber.trim().toUpperCase(),
          description: part ? part.description : it.description.trim().toUpperCase(),
          uom: part ? part.uom : it.uom || 'Ea',
          qty: parsedQty,
          msrOrMr: it.msrOrMr,
          stock: it.stock,
          unitAndReceiver: it.unitAndReceiver,
          notes: it.notes,
        };
      })
      .filter((it) => it.itemNumber);

    if (withItem.length === 0) {
      showToast('Isi minimal 1 baris Item Number dan Qty yang valid!', 'error');
      return null;
    }

    const emptyQtyRow = withItem.find((it) => !(Number(it.qty) > 0));
    if (emptyQtyRow) {
      showToast(
        `Isi Qty (> 0) secara manual untuk item ${emptyQtyRow.itemNumber}!`,
        'error'
      );
      return null;
    }

    const cleaned = withItem;

    const missingMaster = cleaned.find((it) => !findPart(appState.masterParts, it.itemNumber));
    if (missingMaster) {
      showToast(`Item ${missingMaster.itemNumber} harus valid dari Item Master!`, 'error');
      return null;
    }

    const firstUnitRec = cleaned[0].unitAndReceiver || '-';
    const empMatch = appState.masterEmployees.find((e) =>
      firstUnitRec.toUpperCase().includes(e.name.toUpperCase())
    );

    const effectiveGi = giDocNumber.trim().toUpperCase();
    const effectiveMsr =
      msrDocNumber.trim().toUpperCase() ||
      (cleaned.find((c) => (c.msrOrMr || '').trim())?.msrOrMr || '').trim().toUpperCase();
    const isClosed = Boolean(effectiveGi && effectiveMsr);

    return {
      id: 'TTB-' + Date.now(),
      docNumber: nextDocNumber,
      date,
      shift,
      dept: empMatch?.dept || 'MNTC',
      receiverName: empMatch ? empMatch.name : firstUnitRec,
      receiverSmaId: empMatch?.smaId || '-',
      receiverSmagId: empMatch?.smagId || '-',
      equipment: firstUnitRec,
      handedBy: handedBy.trim().toUpperCase() || 'MUH. RISAL',
      handedRole,
      mengetahuiName: (mengetahuiAccount?.name || mengetahuiName || 'SUPERVISOR').trim().toUpperCase(),
      mengetahuiRole: mengetahuiAccount?.role || 'Warehouse Supervisor',
      remarks: cleaned.map((c) => c.notes).filter(Boolean).join('; '),
      items: cleaned,
      status: 'ACTIVE',
      statusTt: isClosed ? 'CLOSED' : 'OPEN',
      giDocNumber: effectiveGi,
      msrDocNumber: effectiveMsr,
    };
  };

  const handleSaveAndPrint = async (printImmediately: boolean) => {
    if (isViewer) {
      showToast('Akun Viewer hanya dapat melihat, memfilter, dan mencetak riwayat yang ada.', 'error');
      return;
    }
    if (!isOnlineReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung. Simpan Tanda Terima dikunci.', 'error');
      return;
    }
    if (isSubmitting || submitLockRef.current) return;
    const rec = buildRecordFromSheet();
    if (!rec) return;
    submitLockRef.current = true;
    try {
      const ok = await onSaveReceipt(rec, printImmediately);
      if (ok !== false) {
        setGiDocNumber('');
        setMsrDocNumber('');
      }
    } finally {
      submitLockRef.current = false;
    }
  };

  const filteredLogs = appState.tandaTerimaList.filter((r) => {
    if (filterLogDate && r.date !== filterLogDate) return false;
    const computedStatusTt =
      r.statusTt || (r.giDocNumber?.trim() && r.msrDocNumber?.trim() ? 'CLOSED' : 'OPEN');
    if (filterStatusTt !== 'ALL' && computedStatusTt !== filterStatusTt) return false;
    const q = searchLog.trim().toUpperCase();
    if (!q) return true;
    return (
      r.docNumber.toUpperCase().includes(q) ||
      r.receiverName.toUpperCase().includes(q) ||
      r.handedBy.toUpperCase().includes(q) ||
      (r.giDocNumber || '').toUpperCase().includes(q) ||
      (r.msrDocNumber || '').toUpperCase().includes(q) ||
      r.items.some(
        (it) =>
          it.itemNumber.toUpperCase().includes(q) ||
          it.description.toUpperCase().includes(q) ||
          (it.msrOrMr || '').toUpperCase().includes(q)
      )
    );
  });

  return (
    <div className="space-y-6">
      {/* TOP CONTROL BAR MATCHING REFERENCE SCREENSHOT */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4 no-print">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-extrabold text-slate-900">
              Tanda Terima Barang — Site GAG (C0013W1)
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Pilih mode Tanda Terima Manual atau tarik otomatis dari log GI, lalu klik Cetak / Print Tanda Terima.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={isViewer}
              onClick={() => setMode('MANUAL')}
              className={`min-h-[42px] px-4 py-2 rounded-xl text-xs font-extrabold transition disabled:opacity-50 ${
                mode === 'MANUAL'
                  ? 'bg-[#0b6bcb] text-white shadow'
                  : 'bg-white border border-slate-300 text-slate-800 hover:bg-slate-100'
              }`}
            >
              Tanda Terima Manual
            </button>
            <button
              type="button"
              disabled={isViewer}
              onClick={() => setMode('AUTO_GI')}
              className={`min-h-[42px] px-4 py-2 rounded-xl text-xs font-extrabold transition disabled:opacity-50 ${
                mode === 'AUTO_GI'
                  ? 'bg-[#0b6bcb] text-white shadow'
                  : 'bg-white border border-slate-300 text-slate-800 hover:bg-slate-100'
              }`}
            >
              Auto dari Log GI
            </button>
            {!isViewer && (
              <>
                <button
                  type="button"
                  disabled={isWriteLocked}
                  onClick={() => handleSaveAndPrint(false)}
                  className="min-h-[42px] px-4 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 border border-slate-300 text-slate-800 text-xs font-extrabold transition disabled:opacity-45 disabled:cursor-not-allowed"
                >
                  {isSubmitting ? 'Menyimpan...' : !isOnlineReady ? 'Terkunci (Offline)' : 'Simpan'}
                </button>
                <button
                  type="button"
                  disabled={isWriteLocked}
                  onClick={() => handleSaveAndPrint(true)}
                  className="min-h-[42px] px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-extrabold shadow-lg transition disabled:opacity-45 disabled:cursor-not-allowed"
                >
                  {isSubmitting ? 'Menyimpan...' : !isOnlineReady ? 'Cetak Baru (Offline)' : 'Cetak / Print Tanda Terima'}
                </button>
                <select
                  value={sigMode}
                  onChange={(e) => setSigMode(e.target.value as 'AUTO' | 'QR' | 'IMAGE')}
                  title="Tampilan Tanda Tangan"
                  className="min-h-[42px] bg-white border border-slate-300 rounded-xl px-3 text-xs font-bold text-slate-800"
                >
                  <option value="AUTO">TTD: Auto (Upload / QR)</option>
                  <option value="QR">TTD: QR Approval</option>
                  <option value="IMAGE">TTD: Scan Upload</option>
                </select>
              </>
            )}
          </div>
        </div>

        <FormIntegrityBanner
          moduleTitle="Tanda Terima Barang Manual"
          isOnlineReady={isOnlineReady}
          offlineReason={offlineReason}
          lastUpdate={appState.moduleUpdates?.ttb}
          totalCount={appState.tandaTerimaList.length}
          countLabel="Total TTB Tersimpan"
          onConnectCloud={onConnectCloud}
        />

        {openTTBCount > 0 && (
          <div className="bg-amber-50 border border-amber-200 text-amber-800 rounded-xl px-4 py-3 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div>
              <strong className="text-amber-700">Notifikasi Tanda Terima OPEN ({openTTBCount} Dokumen):</strong>{' '}
              Terdapat {openTTBCount} Tanda Terima Barang yang belum dilengkapi <strong>Nomor GI</strong> &amp; <strong>Nomor MSR</strong>. Silakan lengkapi pada tabel riwayat di bawah untuk mengubah status menjadi <strong>CLOSED</strong>.
            </div>
            <button
              type="button"
              onClick={() => setFilterStatusTt('OPEN')}
              className="px-3 py-1.5 rounded-lg bg-amber-400 hover:bg-amber-300 text-slate-950 font-extrabold text-[11px] shrink-0"
            >
              Lihat yang OPEN ({openTTBCount})
            </button>
          </div>
        )}

        {isViewer && (
          <div className="bg-amber-50 border border-amber-200 text-amber-800 rounded-xl px-4 py-3 text-xs font-bold">
            Mode Viewer: Anda hanya dapat melihat, memfilter, dan mencetak riwayat Tanda Terima Barang yang sudah tersimpan di bawah.
          </div>
        )}

        {!isViewer && (
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-3 pt-1">
            <div>
              <label className="block text-[11px] font-bold text-slate-500 uppercase mb-1">
                NO. TANDA TERIMA * (Otomatis)
              </label>
              <input
                type="text"
                readOnly
                value={nextDocNumber}
                className="w-full min-h-[44px] bg-slate-50 border border-slate-300 rounded-xl px-3 font-mono font-black text-amber-700"
              />
            </div>
            <div>
              <label className="block text-[11px] font-bold text-slate-500 uppercase mb-1">
                SHIFT * (Data List Validasi)
              </label>
              <DataListInput
                value={shift}
                onChange={setShift}
                options={SHIFT_OPTIONS}
                required
                placeholder="Pilih Shift..."
              />
            </div>
            <div>
              <label className="block text-[11px] font-bold text-slate-500 uppercase mb-1">
                TANGGAL *
              </label>
              <input
                type="date"
                value={date}
                onChange={(e) => setDate(e.target.value)}
                className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-semibold"
              />
            </div>
            <div>
              <label className="block text-[11px] font-bold text-slate-500 uppercase mb-1">
                NO. GI (Utama)
              </label>
              <input
                type="text"
                value={giDocNumber}
                onChange={(e) => setGiDocNumber(e.target.value.toUpperCase())}
                placeholder="Kosongkan jika OPEN..."
                className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono text-xs uppercase"
              />
            </div>
            <div>
              <label className="block text-[11px] font-bold text-slate-500 uppercase mb-1">
                NO. MSR (Utama)
              </label>
              <input
                type="text"
                value={msrDocNumber}
                onChange={(e) => setMsrDocNumber(e.target.value.toUpperCase())}
                placeholder="Kosongkan jika OPEN..."
                className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono text-xs uppercase"
              />
            </div>
            <div className="flex items-end">
              <button
                type="button"
                onClick={addItemRow}
                className="w-full min-h-[44px] px-4 rounded-xl bg-blue-600 hover:bg-blue-500 text-white font-extrabold text-xs shadow transition"
              >
                + Tambah Baris Item
              </button>
            </div>
          </div>
        )}

        {/* AUTO FROM GI PANEL */}
        {mode === 'AUTO_GI' && !isViewer && (
          <div className="bg-slate-50 border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <div className="text-xs font-extrabold text-amber-700">
                  Pilih Transaksi dari Log Good Issued (GI) untuk dimuat ke Tanda Terima
                </div>
                <div className="text-[11px] text-slate-500">
                  Centang 1 atau lebih baris GI lalu klik Muat ke Tanda Terima.
                </div>
              </div>
              <div className="flex items-center gap-2">
                <input
                  type="date"
                  value={giFilterDate}
                  onChange={(e) => setGiFilterDate(e.target.value)}
                  className="min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900"
                />
                <button
                  type="button"
                  onClick={handlePullFromGI}
                  className="min-h-[38px] px-4 rounded-xl bg-[#0b6bcb] hover:bg-[#0959a8] text-white font-extrabold text-xs"
                >
                  Muat ke Form ({selectedGiIds.length})
                </button>
              </div>
            </div>
            <div className="max-h-48 overflow-y-auto border border-slate-200 rounded-xl">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-slate-50 text-slate-700 sticky top-0">
                  <tr>
                    <th className="py-2 px-3 w-10">Pilih</th>
                    <th className="py-2 px-3">Date</th>
                    <th className="py-2 px-3">Doc Number</th>
                    <th className="py-2 px-3">Item Number</th>
                    <th className="py-2 px-3">Description</th>
                    <th className="py-2 px-2 text-right">Qty</th>
                    <th className="py-2 px-3">Unit / Penerima</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {activeGIs.map((g) => {
                    const checked = selectedGiIds.includes(g.id);
                    return (
                      <tr
                        key={g.id}
                        onClick={() =>
                          setSelectedGiIds((prev) =>
                            checked ? prev.filter((id) => id !== g.id) : [...prev, g.id]
                          )
                        }
                        className="hover:bg-slate-100 cursor-pointer"
                      >
                        <td className="py-2 px-3">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => {}}
                            className="accent-[#0b6bcb] w-4 h-4"
                          />
                        </td>
                        <td className="py-2 px-3 font-mono">{g.date}</td>
                        <td className="py-2 px-3 font-mono text-sky-700 font-bold">{g.docNumber}</td>
                        <td className="py-2 px-3 font-mono font-bold text-slate-900">{g.itemNumber}</td>
                        <td className="py-2 px-3 text-slate-700">{g.description}</td>
                        <td className="py-2 px-2 text-right font-mono font-bold">{g.qty}</td>
                        <td className="py-2 px-3 text-slate-800">
                          {g.equipNumber ? `${g.equipNumber} / ` : ''}
                          {g.employeeName}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>

      {/* INLINE WHITE PAPER TANDA TERIMA SHEET (MATCHES SCREENSHOT) */}
      {!isViewer && (
        <div
          id="printable-ttb-inline"
          className="bg-white text-slate-900 rounded-lg border border-slate-300 shadow-md p-6 sm:p-8 space-y-5"
        >
          {/* Paper Letterhead */}
          <div className="flex flex-col sm:flex-row sm:items-center justify-between border-b-2 border-slate-200 pb-4 gap-4">
            <div className="flex items-center gap-4">
              <img
                src={SMA_LOGO_URL}
                alt="PT Samudera Mulia Abadi"
                className="w-16 h-16 object-contain shrink-0"
              />
              <div>
                <div className="text-lg sm:text-xl font-black tracking-tight text-slate-900">
                  PT. SAMUDERA MULIA ABADI
                </div>
                <div className="text-xs font-extrabold text-slate-800">
                  MINING CONTRACTOR &bull; SITE GAG (C0013W1)
                </div>
                <div className="text-[11px] text-slate-500">
                  Pulau Gag, Kab. Raja Ampat, Papua Barat Daya
                </div>
              </div>
            </div>
            <div className="sm:text-right">
              <div className="text-base font-black uppercase tracking-wide underline underline-offset-4 text-slate-900">
                TANDA TERIMA BARANG
              </div>
              <div className="text-xs font-mono font-bold text-slate-800 mt-1 space-y-0.5">
                <div>NO : {nextDocNumber}</div>
                <div>SHIFT : {shift}</div>
                <div>DATE : {date}</div>
              </div>
            </div>
          </div>

          {/* Paper Items Table */}
          <div className="overflow-x-auto">
            <table className="w-full border-collapse border border-slate-200 text-xs">
              <thead>
                <tr className="bg-slate-100 text-slate-900 font-extrabold">
                  <th className="border border-slate-200 py-2 px-2 text-center w-10">NO</th>
                  <th className="border border-slate-200 py-2 px-2 text-left min-w-[140px]">
                    ITEM NUMBER
                  </th>
                  <th className="border border-slate-200 py-2 px-2 text-left min-w-[210px]">
                    DESKRIPSI BARANG
                  </th>
                  <th className="border border-slate-200 py-2 px-2 text-center min-w-[92px] w-24">QTY</th>
                  <th className="border border-slate-200 py-2 px-2 text-center w-20">UOM</th>
                  <th className="border border-slate-200 py-2 px-2 text-left min-w-[130px]">
                    NO. MSR
                  </th>
                  <th className="border border-slate-200 py-2 px-2 text-left min-w-[140px]">
                    SUB INVENTORY
                  </th>
                  <th className="border border-slate-200 py-2 px-2 text-left min-w-[180px]">
                    UNIT / NAMA PENERIMA
                  </th>
                  <th className="border border-slate-200 py-2 px-2 text-left min-w-[150px]">
                    REMARK
                  </th>
                  <th className="border border-slate-200 py-2 px-2 text-center w-14 no-print">
                    Hapus
                  </th>
                </tr>
              </thead>
              <tbody>
                {items.map((it, idx) => (
                  <tr key={idx}>
                    <td className="border border-slate-200 py-1.5 px-2 text-center font-mono font-bold">
                      {idx + 1}
                    </td>
                    <td className="border border-slate-200 p-1">
                      <DataListInput
                        value={it.itemNumber}
                        onChange={(v) => handleItemNumberChange(idx, v)}
                        options={partOptions}
                        uppercase
                        placeholder="Item Number..."
                        className="!min-h-[34px] !bg-white !border-slate-300 !text-slate-900 !rounded-md !text-xs font-mono font-bold"
                      />
                    </td>
                    <td className="border border-slate-200 p-1">
                      <input
                        type="text"
                        readOnly
                        value={it.description}
                        placeholder="Deskripsi otomatis..."
                        className="w-full min-h-[34px] bg-slate-50 border border-slate-200 rounded-md px-2 text-xs font-semibold text-slate-800"
                      />
                    </td>
                    <td className="border border-slate-200 p-1 min-w-[92px]">
                      <input
                        type="text"
                        inputMode="decimal"
                        placeholder="Qty..."
                        value={it.qtyText}
                        onChange={(e) => handleQtyTextChange(idx, e.target.value)}
                        className="w-full min-w-[76px] min-h-[34px] bg-white border border-slate-300 rounded-md px-2 text-center text-xs font-mono font-bold text-slate-900 placeholder:text-slate-400"
                      />
                    </td>
                    <td className="border border-slate-200 p-1">
                      <input
                        type="text"
                        readOnly
                        value={it.uom}
                        placeholder="-"
                        className="w-full min-h-[34px] bg-slate-50 border border-slate-200 rounded-md px-2 text-center text-xs font-mono font-bold text-slate-800"
                      />
                    </td>
                    <td className="border border-slate-200 p-1">
                      <input
                        type="text"
                        value={it.msrOrMr || ''}
                        onChange={(e) =>
                          updateItemField(idx, 'msrOrMr', e.target.value.toUpperCase())
                        }
                        placeholder="MSR26..."
                        className="w-full min-h-[34px] bg-white border border-slate-300 rounded-md px-2 text-xs font-mono text-slate-900 uppercase"
                      />
                    </td>
                    <td className="border border-slate-200 p-1">
                      <DataListInput
                        value={it.stock || 'HUBWH'}
                        onChange={(v) => updateItemField(idx, 'stock', v)}
                        options={TTB_SUBINV_OPTIONS}
                        uppercase
                        placeholder="Pilih Sub Inventory..."
                        className="!min-h-[34px] !bg-white !border-slate-300 !text-slate-900 !rounded-md !text-xs font-semibold"
                      />
                    </td>
                    <td className="border border-slate-200 p-1">
                      <input
                        type="text"
                        value={it.unitAndReceiver || ''}
                        onChange={(e) =>
                          updateItemField(idx, 'unitAndReceiver', e.target.value.toUpperCase())
                        }
                        placeholder="Unit / Nama..."
                        className="w-full min-h-[34px] bg-white border border-slate-300 rounded-md px-2 text-xs font-semibold text-slate-900 uppercase"
                      />
                    </td>
                    <td className="border border-slate-200 p-1">
                      <input
                        type="text"
                        value={it.notes || ''}
                        onChange={(e) =>
                          updateItemField(idx, 'notes', e.target.value.toUpperCase())
                        }
                        placeholder="Remark..."
                        className="w-full min-h-[34px] bg-white border border-slate-300 rounded-md px-2 text-xs text-slate-900 uppercase"
                      />
                    </td>
                    <td className="border border-slate-200 p-1 text-center no-print">
                      <button
                        type="button"
                        onClick={() => removeItemRow(idx)}
                        className="min-h-[30px] min-w-[30px] rounded-md bg-rose-600 hover:bg-rose-500 text-white font-black text-xs"
                        title="Hapus Baris"
                      >
                        &times;
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          {/* 3-Column Signatures with Logged-in Account Lock, All Users Mengetahui & Digital Signature */}
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-6 pt-4 text-center text-xs items-start">
            <div className="flex flex-col items-center">
              <div className="font-bold text-slate-800 mb-2">Diserahkan Oleh (Warehouse),</div>
              <div className="w-56 no-print mb-2">
                <div className="min-h-[34px] bg-slate-100 border border-slate-300 rounded-md px-3 flex items-center justify-center text-xs font-extrabold text-slate-900">
                  {handedBy}
                </div>
                <div className="text-[10px] text-amber-700 font-bold mt-0.5">
                  Terkunci sesuai akun login ({handedRole})
                </div>
              </div>
              <SignatureStamp
                heading="Diserahkan"
                name={handedBy}
                roleLabel={handedRole}
                dateLabel={formatDisplayDate(date)}
                signatureUrl={currentAccount?.signatureUrl}
                autoNote="Auto-approved sesuai akun login"
                mode={sigMode}
              />
            </div>

            <div className="flex flex-col items-center">
              <div className="font-bold text-slate-800 mb-2">Mengetahui,</div>
              <div className="w-60 no-print mb-2">
                <select
                  value={mengetahuiAccount?.name || mengetahuiName}
                  onChange={(e) => setMengetahuiName(e.target.value)}
                  className="w-full min-h-[34px] bg-slate-50 border border-slate-300 rounded-md px-2 text-xs font-bold text-slate-900"
                >
                  {appState.users.map((u) => (
                    <option key={u.username} value={u.name}>
                      {u.name} — {u.role}
                    </option>
                  ))}
                </select>
                <div className="text-[10px] text-slate-500 mt-0.5">
                  Pilih dari daftar semua Akun User
                </div>
              </div>
              <SignatureStamp
                heading="Mengetahui"
                name={mengetahuiAccount?.name || mengetahuiName || 'SUPERVISOR'}
                roleLabel={mengetahuiAccount?.role || 'Warehouse Supervisor'}
                dateLabel={formatDisplayDate(date)}
                signatureUrl={mengetahuiAccount?.signatureUrl}
                autoNote="Approved via registered account"
                mode={sigMode}
              />
            </div>

            <div className="flex flex-col items-center">
              <div className="font-bold text-slate-800">Diterima Oleh (User / Mekanik),</div>
              <div className="h-24" />
              <div className="border-t border-slate-200 w-44 pt-1 font-extrabold text-slate-900">
                {items[0]?.unitAndReceiver ? items[0].unitAndReceiver.split('/').pop()?.trim() : ''}
              </div>
              <div className="text-[11px] text-slate-500">Nama &amp; ID SMA</div>
            </div>
          </div>
        </div>
      )}

      {/* HISTORY TABLE */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4 no-print">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h3 className="text-sm font-extrabold text-slate-900">Riwayat Tanda Terima Barang Tersimpan</h3>
            <p className="text-xs text-slate-500">
              Klik <strong>Print</strong> untuk membuka/mencetak ulang dokumen Tanda Terima Barang resmi.
            </p>
          </div>
          <div className="flex flex-wrap gap-2">
            <select
              value={filterStatusTt}
              onChange={(e) => setFilterStatusTt(e.target.value as 'ALL' | 'OPEN' | 'CLOSED')}
              className="min-h-[40px] bg-white border border-slate-300 rounded-xl px-3 text-xs font-bold text-slate-900"
            >
              <option value="ALL">Status: Semua</option>
              <option value="OPEN">OPEN ({openTTBCount})</option>
              <option value="CLOSED">CLOSED</option>
            </select>
            <input
              type="text"
              value={searchLog}
              onChange={(e) => setSearchLog(e.target.value)}
              placeholder="Cari No TT, Item, GI, MSR, Penerima..."
              className="min-h-[40px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 w-56"
            />
            <input
              type="date"
              value={filterLogDate}
              onChange={(e) => setFilterLogDate(e.target.value)}
              className="min-h-[40px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900"
            />
          </div>
        </div>

        <div className="overflow-x-auto border border-slate-200 rounded-xl">
          <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
            <thead className="bg-slate-50 text-slate-700">
              <tr>
                <th className="py-2.5 px-3">No. Tanda Terima</th>
                <th className="py-2.5 px-3">Tanggal</th>
                <th className="py-2.5 px-2">Shift</th>
                <th className="py-2.5 px-3">Item &amp; Qty</th>
                <th className="py-2.5 px-3">No. GI / No. MSR</th>
                <th className="py-2.5 px-3 text-center">Status TTB</th>
                <th className="py-2.5 px-3">Unit / Penerima</th>
                <th className="py-2.5 px-3">Diserahkan / Mengetahui</th>
                <th className="py-2.5 px-3 text-center">Aksi</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filteredLogs.length === 0 ? (
                <tr>
                  <td colSpan={9} className="py-6 text-center text-slate-500">
                    Belum ada Tanda Terima Barang tersimpan.
                  </td>
                </tr>
              ) : (
                filteredLogs.map((r) => {
                  const isVoid = r.status === 'VOID';
                  const effectiveGi = (r.giDocNumber || '').trim();
                  const effectiveMsr =
                    (r.msrDocNumber || '').trim() ||
                    (r.items.find((it) => (it.msrOrMr || '').trim())?.msrOrMr || '').trim();
                  const isClosed = r.statusTt === 'CLOSED' || Boolean(effectiveGi && effectiveMsr);
                  return (
                    <tr
                      key={r.id}
                      className={isVoid ? 'bg-rose-50 text-slate-500 line-through' : 'hover:bg-slate-100'}
                    >
                      <td className="py-2.5 px-3 font-mono font-bold text-amber-700">{r.docNumber}</td>
                      <td className="py-2.5 px-3 font-mono">{r.date}</td>
                      <td className="py-2.5 px-2">{r.shift}</td>
                      <td className="py-2.5 px-3">
                        {r.items.map((it, idx) => (
                          <div key={idx} className="text-slate-800">
                            <span className="font-mono font-bold text-sky-700">{it.itemNumber}</span> — {it.description} ({it.qty} {it.uom})
                          </div>
                        ))}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-[11px]">
                        <div>
                          <span className="text-slate-500">GI:</span>{' '}
                          <span className={effectiveGi ? 'text-emerald-700 font-bold' : 'text-rose-700'}>
                            {effectiveGi || '-'}
                          </span>
                        </div>
                        <div>
                          <span className="text-slate-500">MSR:</span>{' '}
                          <span className={effectiveMsr ? 'text-sky-700 font-bold' : 'text-rose-700'}>
                            {effectiveMsr || '-'}
                          </span>
                        </div>
                      </td>
                      <td className="py-2.5 px-3 text-center">
                        {isVoid ? (
                          <span className="px-2 py-0.5 rounded bg-rose-50 text-rose-800 text-[10px] font-extrabold">
                            VOID
                          </span>
                        ) : isClosed ? (
                          <span className="px-2.5 py-0.5 rounded-full bg-emerald-50 border border-emerald-200 text-emerald-700 text-[10px] font-extrabold">
                            CLOSED
                          </span>
                        ) : (
                          <span className="px-2.5 py-0.5 rounded-full bg-amber-50 border border-amber-200 text-amber-700 text-[10px] font-extrabold">
                            OPEN
                          </span>
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-slate-900 font-semibold">
                        {r.items[0]?.unitAndReceiver || r.receiverName}
                      </td>
                      <td className="py-2.5 px-3">
                        <div className="text-amber-700 font-semibold">{r.handedBy}</div>
                        {r.mengetahuiName && (
                          <div className="text-[11px] text-slate-500">
                            Mengetahui: <span className="text-sky-700 font-semibold">{r.mengetahuiName}</span>
                          </div>
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-center">
                        <div className="inline-flex items-center gap-1.5">
                          {!isVoid && !isViewer && (
                            <button
                              type="button"
                              disabled={!isOnlineReady || isSubmitting}
                              onClick={() =>
                                setGiMsrModal({
                                  id: r.id,
                                  docNumber: r.docNumber,
                                  giDoc: effectiveGi,
                                  msrDoc: effectiveMsr,
                                })
                              }
                              className={`min-h-[34px] px-2.5 py-1 rounded-lg font-bold text-[11px] transition disabled:opacity-40 disabled:cursor-not-allowed ${
                                isClosed
                                  ? 'bg-slate-100 hover:bg-slate-200 text-slate-800'
                                  : 'bg-emerald-600 hover:bg-emerald-500 text-white'
                              }`}
                            >
                              {isClosed ? 'Edit GI/MSR' : 'Input GI & MSR'}
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => onPrintReceipt(r)}
                            className="min-h-[34px] px-3 py-1 rounded-lg bg-amber-100 hover:bg-[#0b6bcb] text-amber-700 hover:text-white font-bold text-[11px] transition"
                          >
                            Print
                          </button>
                          {!isVoid && !isViewer && (
                            <button
                              type="button"
                              disabled={!isOnlineReady || isSubmitting}
                              onClick={() => onVoidReceipt(r.id)}
                              className="min-h-[34px] px-2.5 py-1 rounded-lg bg-rose-50 hover:bg-rose-600 text-rose-700 hover:text-white font-bold text-[11px] transition disabled:opacity-40 disabled:cursor-not-allowed"
                            >
                              Void
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* MODAL INPUT / UPDATE NO. GI & NO. MSR (OPEN -> CLOSED) */}
      {giMsrModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4 no-print">
          <div className="bg-white border border-slate-300 rounded-lg shadow-md max-w-md w-full overflow-hidden">
            <div className="bg-slate-50 px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h3 className="text-sm font-extrabold text-amber-700">
                  Input Nomor GI &amp; Nomor MSR
                </h3>
                <p className="text-[11px] text-slate-500 font-mono mt-0.5">{giMsrModal.docNumber}</p>
              </div>
              <button
                type="button"
                onClick={() => setGiMsrModal(null)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-100 text-slate-700 font-bold"
              >
                &times;
              </button>
            </div>
            <form
              onSubmit={async (e) => {
                e.preventDefault();
                if (!isOnlineReady) {
                  showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
                  return;
                }
                if (isSubmitting) return;
                if (onUpdateReceiptGiMsr) {
                  const ok = await onUpdateReceiptGiMsr(
                    giMsrModal.id,
                    giMsrModal.giDoc.trim().toUpperCase(),
                    giMsrModal.msrDoc.trim().toUpperCase()
                  );
                  if (ok === false) return;
                }
                setGiMsrModal(null);
              }}
              className="p-5 space-y-4"
            >
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Nomor Goods Issued (GI)
                </label>
                <input
                  type="text"
                  disabled={!isOnlineReady || isSubmitting}
                  value={giMsrModal.giDoc}
                  onChange={(e) =>
                    setGiMsrModal((prev) =>
                      prev ? { ...prev, giDoc: e.target.value.toUpperCase() } : null
                    )
                  }
                  placeholder="Contoh: GI-2026-0012"
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono uppercase disabled:opacity-60"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Nomor MSR / MR
                </label>
                <input
                  type="text"
                  disabled={!isOnlineReady || isSubmitting}
                  value={giMsrModal.msrDoc}
                  onChange={(e) =>
                    setGiMsrModal((prev) =>
                      prev ? { ...prev, msrDoc: e.target.value.toUpperCase() } : null
                    )
                  }
                  placeholder="Contoh: MSR26001500"
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono uppercase disabled:opacity-60"
                />
              </div>
              <div className="bg-slate-50 border border-slate-200 rounded-xl p-3 text-xs text-slate-700">
                Status Otomatis:{' '}
                {giMsrModal.giDoc.trim() && giMsrModal.msrDoc.trim() ? (
                  <span className="font-extrabold text-emerald-700">CLOSED (GI &amp; MSR Lengkap)</span>
                ) : (
                  <span className="font-extrabold text-amber-700">OPEN (Menunggu GI &amp; MSR)</span>
                )}
              </div>
              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setGiMsrModal(null)}
                  className="min-h-[42px] px-4 rounded-xl bg-slate-100 text-slate-700 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineReady || isSubmitting}
                  className="min-h-[42px] px-4 rounded-xl bg-emerald-600 hover:bg-emerald-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                >
                  {isSubmitting ? 'Menyimpan...' : !isOnlineReady ? 'Terkunci (Offline)' : 'Simpan Status'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
