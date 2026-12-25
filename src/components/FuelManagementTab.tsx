import React, { useMemo, useRef, useState } from 'react';
import {
  Download,
  Droplet,
  Fuel,
  Plus,
  Trash2,
  Upload,
} from 'lucide-react';
import type {
  AppState,
  FuelModuleState,
  FuelOprCategory,
  FuelReceiveTx,
  FuelRefuelingTx,
  UserAccount,
} from '../types/warehouse';
import { formatCompactIDR, formatIDR, matchesUniversalSearch } from '../data/defaults';
import {
  DEFAULT_FUEL_STATE,
  FUEL_OPR_CATEGORIES,
  FUEL_REFUELING_HEADERS,
  STANDARD_GAG_TANK_CODES,
  buildStandardGagTanks,
  computeFuelAnalytics,
  resolveRefuelingTankCode,
} from '../utils/fuelEngine';
import {
  downloadFuelRefuelingTemplate,
  exportFuelWorkbook,
  importFuelWorkbook,
} from '../utils/fuelExcel';
import { normalizeTankCode } from '../utils/itemSync';
import { FuelStockOnHandBoard } from './FuelStockOnHandBoard';

interface FuelManagementTabProps {
  appState: AppState;
  currentUser: UserAccount | null;
  isOnlineReady?: boolean;
  onUpdateFuelData: (next: FuelModuleState) => void;
  onRequestVoid?: (kind: 'FUEL_REF' | 'FUEL_REC', id: string) => void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

type FuelSubTab = 'DAILY' | 'TANKS' | 'REFUELING' | 'RECEIVE' | 'RATIO' | 'EQ_MATRIX' | 'PLAN' | 'ASSETS';

export const FuelManagementTab: React.FC<FuelManagementTabProps> = ({
  appState,
  currentUser,
  isOnlineReady = true,
  onUpdateFuelData,
  onRequestVoid,
  showToast,
}) => {
  const isViewer = String(currentUser?.role || '').toUpperCase() === 'VIEWER';
  const fileRef = useRef<HTMLInputElement | null>(null);
  const refFileRef = useRef<HTMLInputElement | null>(null);

  const [subTab, setSubTab] = useState<FuelSubTab>('DAILY');
  const [fuelOverviewMode, setFuelOverviewMode] = useState<'DAILY' | 'WEEKLY'>('DAILY');
  const [selectedTankCode, setSelectedTankCode] = useState<string>('');
  const [search, setSearch] = useState('');
  const [monthFilter, setMonthFilter] = useState('');

  // Refueling 25-column connected form
  const [showRefForm, setShowRefForm] = useState(false);
  const [refTxId, setRefTxId] = useState('');
  const [refMobileId, setRefMobileId] = useState('');
  const [refDate, setRefDate] = useState(new Date().toISOString().slice(0, 10));
  const [refActualDate, setRefActualDate] = useState(new Date().toISOString().slice(0, 10));
  const [refActualTime, setRefActualTime] = useState('08:00:00');
  const [refShift, setRefShift] = useState<'I' | 'II'>('I');
  const [refOpr, setRefOpr] = useState<FuelOprCategory>('MINING');
  const [refEqNo, setRefEqNo] = useState('');
  const [refEqCat, setRefEqCat] = useState('');
  const [refModel, setRefModel] = useState('');
  const [refStartTot, setRefStartTot] = useState('');
  const [refEndTot, setRefEndTot] = useState('');
  const [refQtyDirect, setRefQtyDirect] = useState('');
  const [refLastHmKm, setRefLastHmKm] = useState('');
  const [refHmKm, setRefHmKm] = useState('');
  const [refOperatorId, setRefOperatorId] = useState('');
  const [refFuelman, setRefFuelman] = useState('');
  const [refFuelmanId, setRefFuelmanId] = useState('');
  const [refTank, setRefTank] = useState('GFT02');
  const [refStartSounding, setRefStartSounding] = useState('');
  const [refEndSounding, setRefEndSounding] = useState('');
  const [refForeman, setRefForeman] = useState('');
  const [refForemanId, setRefForemanId] = useState('');
  const [refRemarks, setRefRemarks] = useState('');
  const [refOrgCode, setRefOrgCode] = useState('GAG');
  const [refFtsNumber, setRefFtsNumber] = useState('GFT02');
  const [refProjectLocation, setRefProjectLocation] = useState('SITE GAG');

  // Receive quick form
  const [showRecForm, setShowRecForm] = useState(false);
  const [recDate, setRecDate] = useState(new Date().toISOString().slice(0, 10));
  const [recQty, setRecQty] = useState('');
  const [recPo, setRecPo] = useState('');
  const [recPrice, setRecPrice] = useState('');
  const [recShip, setRecShip] = useState('');
  const [recCaptain, setRecCaptain] = useState('');
  const [recTransporter, setRecTransporter] = useState('');
  const [recTank, setRecTank] = useState('GCT01');

  const fuelState: FuelModuleState = useMemo(
    () => appState.fuelData || DEFAULT_FUEL_STATE,
    [appState.fuelData]
  );

  const activeMonth = monthFilter || fuelState.reportMonth || 'ALL';
  const analytics = useMemo(
    () => computeFuelAnalytics(fuelState, activeMonth),
    [fuelState, activeMonth]
  );

  // Connected lookup maps: Master Asset/Equipment, Employees (Fuelman/Foreman/Operator), & Tank Totalisator/HMKM history
  const fuelAssetByUnit = useMemo(() => {
    const map = new Map<
      string,
      { oprCategory: FuelOprCategory; eqCategory: string; modelCode: string; location?: string }
    >();
    (appState.masterEquip || []).forEach((eq) => {
      const info = {
        oprCategory: 'MINING' as FuelOprCategory,
        eqCategory: String(eq.code || eq.model || '').trim().toUpperCase(),
        modelCode: String(eq.model || eq.code || '').trim().toUpperCase(),
      };
      [eq.unitNo, eq.newEqNo, eq.oracleNumber].forEach((raw) => {
        const key = String(raw || '').trim().toUpperCase();
        if (key) map.set(key, info);
      });
    });
    (fuelState.masterAssets || []).forEach((a) => {
      const key = String(a.eqNumber || '').trim().toUpperCase();
      if (!key) return;
      map.set(key, {
        oprCategory: a.oprCategory,
        eqCategory: a.eqCategory || '',
        modelCode: a.code || a.model || '',
        location: a.location,
      });
    });
    return map;
  }, [appState.masterEquip, fuelState.masterAssets]);

  const latestUnitHmMap = useMemo(() => {
    const map = new Map<string, number>();
    (fuelState.refueling || []).forEach((r) => {
      if (r.status === 'VOID') return;
      const key = String(r.equipmentNo || '').trim().toUpperCase();
      const hm = Number(r.hmKmUnit) || Number(r.lastHmKm) || 0;
      if (key && hm > (map.get(key) || 0)) {
        map.set(key, hm);
      }
    });
    return map;
  }, [fuelState.refueling]);

  const latestTankTotMap = useMemo(() => {
    const map = new Map<string, number>();
    (fuelState.refueling || []).forEach((r) => {
      if (r.status === 'VOID') return;
      const tCode = resolveRefuelingTankCode(r.storageLocation, r.ftsNumber);
      const endT = Number(r.endTotalisator) || 0;
      if (tCode && endT > (map.get(tCode) || 0)) {
        map.set(tCode, endT);
      }
    });
    return map;
  }, [fuelState.refueling]);

  const findEmployeeId = (rawNameOrId: string): string => {
    const q = rawNameOrId.trim().toUpperCase();
    if (!q) return '';
    const match = (appState.masterEmployees || []).find(
      (emp) =>
        emp.name.trim().toUpperCase() === q ||
        emp.smaId.trim().toUpperCase() === q ||
        emp.smagId.trim().toUpperCase() === q
    );
    return match ? match.smaId || match.smagId || '' : '';
  };

  const handleUnitChange = (rawVal: string) => {
    setRefEqNo(rawVal);
    const key = rawVal.trim().toUpperCase();
    const asset = fuelAssetByUnit.get(key);
    if (asset) {
      setRefOpr(asset.oprCategory);
      if (asset.eqCategory) setRefEqCat(asset.eqCategory);
      if (asset.modelCode) setRefModel(asset.modelCode);
      if (asset.location && !refProjectLocation.trim()) setRefProjectLocation(asset.location);
    }
    const lastHm = latestUnitHmMap.get(key);
    if (lastHm !== undefined && lastHm > 0) {
      setRefLastHmKm(String(lastHm));
    }
  };

  const handleTankSelectChange = (rawTank: string) => {
    setRefTank(rawTank);
    const code = resolveRefuelingTankCode(rawTank, refFtsNumber);
    if (code.startsWith('GFT')) setRefFtsNumber(code);
    const lastTot = latestTankTotMap.get(code);
    if (lastTot !== undefined && lastTot > 0 && !refStartTot) {
      setRefStartTot(String(lastTot));
    }
  };

  const qLower = search.trim().toLowerCase();

  const filteredRef = useMemo(() => {
    return (fuelState.refueling || [])
      .filter((r) => {
        if (r.status === 'VOID') return false;
        if (activeMonth !== 'ALL' && r.shiftDate && !r.shiftDate.startsWith(activeMonth)) return false;
        if (qLower && !matchesUniversalSearch(qLower, r)) return false;
        return true;
      })
      .sort((a, b) => b.shiftDate.localeCompare(a.shiftDate));
  }, [fuelState.refueling, activeMonth, qLower]);

  const filteredRec = useMemo(() => {
    return (fuelState.receives || [])
      .filter((r) => r.status !== 'VOID' && (!qLower || matchesUniversalSearch(qLower, r)))
      .sort((a, b) => b.date.localeCompare(a.date));
  }, [fuelState.receives, qLower]);

  const filteredAssets = useMemo(() => {
    return (fuelState.masterAssets || []).filter((a) => !qLower || matchesUniversalSearch(qLower, a));
  }, [fuelState.masterAssets, qLower]);

  const filteredEqMatrix = useMemo(() => {
    return analytics.equipmentMatrix.filter((e) => !qLower || matchesUniversalSearch(qLower, e));
  }, [analytics.equipmentMatrix, qLower]);

  const handleImportExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    if (isViewer || !isOnlineReady) {
      showToast(isViewer ? 'Akun Viewer tidak dapat mengubah data.' : 'Cloud offline — upload dikunci.', 'error');
      return;
    }
    try {
      const { nextData, summary } = await importFuelWorkbook(file, fuelState);
      onUpdateFuelData(nextData);
      setMonthFilter(nextData.reportMonth);
      showToast(summary, 'success');
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Gagal membaca file Excel Fuel Report.', 'error');
    }
  };

  const handleImportRefuelingOnly = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    if (isViewer || !isOnlineReady) {
      showToast(isViewer ? 'Akun Viewer tidak dapat mengubah data.' : 'Cloud offline — upload dikunci.', 'error');
      return;
    }
    try {
      const { nextData, summary } = await importFuelWorkbook(file, fuelState, { forceSheetType: 'REFUELING' });
      onUpdateFuelData(nextData);
      setMonthFilter('ALL');
      showToast(summary, 'success');
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Gagal membaca file Excel/CSV Refueling.', 'error');
    }
  };

  const handleLoad15Tanks = () => {
    if (isViewer || !isOnlineReady) {
      showToast(isViewer ? 'Akun Viewer tidak dapat mengubah data.' : 'Cloud offline — simpan dikunci.', 'error');
      return;
    }
    onUpdateFuelData({ ...fuelState, tanks: buildStandardGagTanks() });
    showToast('Struktur 15 tangki standar Site GAG (GCT01–GCT14, GFT01–GFT02) berhasil dimuat.', 'success');
  };

  const handleAddRefueling = (e: React.FormEvent) => {
    e.preventDefault();
    if (isViewer || !isOnlineReady) {
      showToast(isViewer ? 'Akun Viewer tidak dapat mengubah data.' : 'Cloud offline — input dikunci.', 'error');
      return;
    }
    const sTot = Number(refStartTot) || 0;
    const eTot = Number(refEndTot) || 0;
    const direct = Number(refQtyDirect) || 0;
    const qty = eTot > sTot ? eTot - sTot : direct;
    if (!refEqNo.trim() || qty <= 0) {
      showToast('Isi nomor unit dan Qty/Totalisator yang valid.', 'error');
      return;
    }
    const targetTank = resolveRefuelingTankCode(refTank, refFtsNumber);
    const baseTanks = (fuelState.tanks && fuelState.tanks.length > 0)
      ? fuelState.tanks
      : buildStandardGagTanks();
    const matchedTank = baseTanks.find((t) => normalizeTankCode(t.tankCode) === targetTank);
    if (matchedTank && qty > (Number(matchedTank.sohL) || 0) + 0.0001) {
      showToast(
        `Stok tangki ${targetTank} tidak mencukupi! Diminta ${qty.toLocaleString('id-ID')} L, SOH tangki ${(Number(matchedTank.sohL) || 0).toLocaleString('id-ID')} L.`,
        'error'
      );
      return;
    }
    const nextTanks = baseTanks.map((t) =>
      normalizeTankCode(t.tankCode) === targetTank
        ? { ...t, sohL: Math.max(0, Math.round(((Number(t.sohL) || 0) - qty) * 100) / 100) }
        : t
    );
    const actualDateVal = refActualDate || refDate;
    const actualTimeVal = refActualTime.trim() || new Date().toTimeString().slice(0, 8);
    const txIdVal = refTxId.trim() || `TX-${Date.now()}`;
    const resolvedFuelmanId = refFuelmanId.trim() || findEmployeeId(refFuelman);
    const resolvedForemanId = refForemanId.trim() || findEmployeeId(refForeman);
    const tx: FuelRefuelingTx = {
      id: `REF-${Date.now()}`,
      transactionId: txIdVal,
      mobileId: refMobileId.trim() || undefined,
      shiftDate: refDate,
      actualDate: actualDateVal,
      actualTime: actualTimeVal,
      transactionDateTime: `${actualDateVal} ${actualTimeVal}`.trim(),
      shift: refShift,
      oprCategory: refOpr,
      equipmentNo: refEqNo.trim().toUpperCase(),
      eqCategory: refEqCat.trim().toUpperCase(),
      modelCode: refModel.trim().toUpperCase(),
      startTotalisator: sTot,
      endTotalisator: eTot > 0 ? eTot : sTot + qty,
      qtyL: qty,
      lastHmKm: refLastHmKm !== '' ? Number(refLastHmKm) : undefined,
      hmKmUnit: refHmKm !== '' ? Number(refHmKm) : undefined,
      operatorId: refOperatorId.trim().toUpperCase() || undefined,
      fuelmanName: refFuelman.trim(),
      fuelmanId: resolvedFuelmanId || undefined,
      storageLocation: targetTank,
      startSounding: refStartSounding !== '' ? Number(refStartSounding) : undefined,
      endSounding: refEndSounding !== '' ? Number(refEndSounding) : undefined,
      foremanName: refForeman.trim(),
      foremanId: resolvedForemanId || undefined,
      remarks: refRemarks.trim() || undefined,
      orgCode: refOrgCode.trim().toUpperCase() || 'GAG',
      ftsNumber: (refFtsNumber.trim() || targetTank).toUpperCase(),
      projectLocation: refProjectLocation.trim().toUpperCase() || 'SITE GAG',
      status: 'ACTIVE',
    };
    onUpdateFuelData({
      ...fuelState,
      reportMonth: refDate.slice(0, 7),
      tanks: nextTanks,
      refueling: [tx, ...(fuelState.refueling || [])],
    });
    setRefTxId('');
    setRefEqNo('');
    setRefStartTot('');
    setRefEndTot('');
    setRefQtyDirect('');
    setRefLastHmKm('');
    setRefHmKm('');
    setRefRemarks('');
    setShowRefForm(false);
    showToast(`Refueling ${qty.toLocaleString('id-ID')} L untuk ${tx.equipmentNo} tercatat (${targetTank}).`, 'success');
  };

  const handleAddReceive = (e: React.FormEvent) => {
    e.preventDefault();
    if (isViewer || !isOnlineReady) {
      showToast(isViewer ? 'Akun Viewer tidak dapat mengubah data.' : 'Cloud offline — input dikunci.', 'error');
      return;
    }
    const qty = Number(recQty) || 0;
    if (qty <= 0) {
      showToast('Qty Unloading harus lebih dari 0.', 'error');
      return;
    }
    const price = Number(recPrice) || fuelState.poPricePerLiter;
    const targetTank = normalizeTankCode(recTank);
    const baseTanks = (fuelState.tanks && fuelState.tanks.length > 0)
      ? fuelState.tanks
      : buildStandardGagTanks();
    const nextTanks = baseTanks.map((t) =>
      normalizeTankCode(t.tankCode) === targetTank
        ? { ...t, sohL: Math.max(0, Math.round(((Number(t.sohL) || 0) + qty) * 100) / 100) }
        : t
    );
    const tx: FuelReceiveTx = {
      id: `FREC-${Date.now()}`,
      month: recDate.slice(0, 7),
      date: recDate,
      startTotalisator: 0,
      endTotalisator: qty,
      unloadingQtyL: qty,
      poNumber: recPo.trim(),
      poPrice: price,
      totalValue: qty * price,
      transporter: recTransporter.trim(),
      shipId: recShip.trim(),
      captain: recCaptain.trim(),
      storageReceive: targetTank,
      status: 'ACTIVE',
    };
    onUpdateFuelData({
      ...fuelState,
      poPricePerLiter: price > 0 ? price : fuelState.poPricePerLiter,
      tanks: nextTanks,
      receives: [tx, ...(fuelState.receives || [])],
    });
    setRecQty('');
    setRecPo('');
    setShowRecForm(false);
    showToast(`Receive BBM ${qty.toLocaleString('id-ID')} L ke tangki ${targetTank} berhasil dicatat.`, 'success');
  };

  const handleUpdateTank = (
    code: string,
    field: 'capacityL' | 'sohL' | 'deadStockL' | 'status',
    raw: string
  ) => {
    if (isViewer || !isOnlineReady) return;
    if (field === 'status') {
      const nextStatus = raw as 'ACTIVE' | 'MAINTENANCE' | 'INACTIVE';
      onUpdateFuelData({
        ...fuelState,
        tanks: (fuelState.tanks || []).map((t) => (t.tankCode === code ? { ...t, status: nextStatus } : t)),
      });
      return;
    }
    const val = Math.max(0, Number(raw) || 0);
    onUpdateFuelData({
      ...fuelState,
      tanks: (fuelState.tanks || []).map((t) => (t.tankCode === code ? { ...t, [field]: val } : t)),
    });
  };

  const isCompletelyEmpty =
    fuelState.tanks.length === 0 &&
    fuelState.refueling.length === 0 &&
    fuelState.receives.length === 0 &&
    fuelState.masterAssets.length === 0;

  return (
    <section className="space-y-4">
      {/* HEADER BAR */}
      <div className="bg-white border border-slate-200 rounded-lg p-4 sm:p-5 flex flex-col xl:flex-row xl:items-center justify-between gap-4">
        <div className="min-w-0">
          <div className="text-xs text-slate-500 flex items-center gap-2 flex-wrap">
            <span className="font-semibold text-[#0b6bcb]">Fuel Management (GCT / GFT)</span>
            <span aria-hidden="true">&middot;</span>
            <span>Periode {activeMonth}</span>
            <span aria-hidden="true">&middot;</span>
            <span className="tabular-nums">Harga PO: {formatIDR(fuelState.poPricePerLiter)}/L</span>
          </div>
          <h2 className="text-base sm:text-lg font-extrabold text-slate-900 mt-0.5">
            Fuel Report &amp; Solar Monitoring — Site GAG
          </h2>
          <p className="text-xs text-slate-500 mt-0.5">
            Terpisah dari Spare Part &amp; Lubricant. Rumus Excel: 15 Tangki (Dead Stock &amp; Usable), Report Daily <code>SUMIFS</code> Shift I/II, Fuel Ratio (L/WMT), Ref per Equipment &amp; Request Plan.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={handleImportExcel} className="hidden" />
          {!isViewer && (
            <>
              <button
                type="button"
                onClick={() => fileRef.current?.click()}
                className="inline-flex items-center gap-1.5 min-h-[38px] px-3.5 rounded-lg bg-[#0f2d4a] hover:bg-[#163d61] text-white text-xs font-bold whitespace-nowrap"
              >
                <Upload className="w-3.5 h-3.5" />
                <span>Import Fuel Excel</span>
              </button>
              <button
                type="button"
                onClick={() => { setShowRefForm(true); setSubTab('REFUELING'); }}
                className="inline-flex items-center gap-1.5 min-h-[38px] px-3.5 rounded-lg bg-[#0b6bcb] hover:bg-[#0959a8] text-white text-xs font-bold whitespace-nowrap"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Input Refueling</span>
              </button>
            </>
          )}
          <button
            type="button"
            onClick={() => {
              exportFuelWorkbook(fuelState);
              showToast('Export Fuel Report (.xlsx) berhasil.', 'success');
            }}
            className="inline-flex items-center gap-1.5 min-h-[38px] px-3.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Export Excel</span>
          </button>
        </div>
      </div>

      {/* SUB-TAB BAR */}
      <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg border border-slate-200">
        {([
          { id: 'DAILY', label: 'Dashboard & Daily' },
          { id: 'TANKS', label: `15 Tangki (${fuelState.tanks.length})` },
          { id: 'REFUELING', label: `Refueling (${filteredRef.length})` },
          { id: 'RECEIVE', label: `Receive (${filteredRec.length})` },
          { id: 'RATIO', label: 'Fuel Ratio' },
          { id: 'EQ_MATRIX', label: 'Ref per Equipment' },
          { id: 'PLAN', label: 'Request Plan & Site' },
          { id: 'ASSETS', label: `Master Asset (${fuelState.masterAssets.length})` },
        ] as Array<{ id: FuelSubTab; label: string }>).map((t) => (
          <button
            key={t.id}
            type="button"
            onClick={() => setSubTab(t.id)}
            className={`px-3 py-1.5 rounded-md text-xs font-semibold whitespace-nowrap transition ${
              subTab === t.id
                ? 'bg-white text-[#0f2d4a] shadow-xs font-bold'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            {t.label}
          </button>
        ))}
      </div>

      {/* EMPTY STATE */}
      {isCompletelyEmpty && (
        <div className="bg-white border border-dashed border-slate-300 rounded-lg p-8 text-center space-y-3">
          <Fuel className="w-8 h-8 text-slate-400 mx-auto" />
          <h3 className="text-sm font-extrabold text-slate-900">Modul Fuel Management Siap Go-Live</h3>
          <p className="text-xs text-slate-500 max-w-xl mx-auto">
            Upload file Excel <strong>Fuel Report Dec 2026 Update</strong> (sheet <code>Stock On Hand</code>, <code>Refueling</code>, <code>Receive</code>, <code>Master Asset</code>) atau muat template 15 tangki GAG untuk mulai mencatat secara harian.
          </p>
          {!isViewer && (
            <div className="flex flex-wrap justify-center gap-2 pt-1">
              <button type="button" onClick={() => fileRef.current?.click()} className="min-h-[38px] px-4 rounded-lg bg-[#0f2d4a] text-white text-xs font-bold">
                Import Workbook Fuel
              </button>
              <button type="button" onClick={handleLoad15Tanks} className="min-h-[38px] px-4 rounded-lg bg-slate-100 border border-slate-300 text-slate-800 text-xs font-bold">
                Muat 15 Tangki Standar
              </button>
            </div>
          )}
        </div>
      )}

      {/* 1. DASHBOARD DAILY / WEEKLY & STOCK ON HAND OVERVIEW */}
      {subTab === 'DAILY' && !isCompletelyEmpty && (() => {
        const isWeekly = fuelOverviewMode === 'WEEKLY';
        const periodRows = isWeekly ? analytics.last7Days.rows : analytics.dailyRows;
        const periodRefL = isWeekly
          ? periodRows.reduce((s, r) => s + r.refueling, 0)
          : analytics.totalRefuelingL;
        const periodRefVal = isWeekly
          ? periodRows.reduce((s, r) => s + r.valueRefueling, 0)
          : analytics.totalRefuelingValue;
        const periodRecL = isWeekly
          ? periodRows.reduce((s, r) => s + r.receiving, 0)
          : analytics.totalReceiveL;
        const periodRecVal = isWeekly
          ? periodRows.reduce((s, r) => s + r.valueReceiving, 0)
          : analytics.totalReceiveValue;
        const dailyPlanTargetL =
          fuelState.planMonthlyConsL > 0 ? Math.round(fuelState.planMonthlyConsL / 31) : 0;
        const periodPlanL = isWeekly
          ? dailyPlanTargetL * Math.max(1, periodRows.length)
          : fuelState.planMonthlyConsL;
        const planAchievementPct =
          fuelState.planMonthlyConsL > 0
            ? Math.round((periodRefL / fuelState.planMonthlyConsL) * 100)
            : 0;

        // Recompute Opr Category breakdown specifically for active mode (MTD vs Weekly)
        const periodOpr = FUEL_OPR_CATEGORIES.map((cat) => {
          const qtyL = periodRows.reduce((s, r) => {
            if (cat === 'MINING') return s + r.mining;
            if (cat === 'MINE SUPPORT') return s + r.mineSupport;
            if (cat === 'HAULING') return s + r.hauling;
            if (cat === 'SUPPORT LIGHTING') return s + r.supportLighting;
            return s + r.supportSarana;
          }, 0);
          return {
            category: cat,
            qtyL,
            pct: periodRefL > 0 ? Math.round((qtyL / periodRefL) * 100) : 0,
            value: qtyL * fuelState.poPricePerLiter,
          };
        });

        const totalShiftL = Math.max(1, analytics.totalDayShiftL + analytics.totalNightShiftL);
        const dayShiftPct = Math.round((analytics.totalDayShiftL / totalShiftL) * 100);
        const nightShiftPct = 100 - dayShiftPct;
        const avgPeriodRefL =
          periodRows.length > 0 ? Math.round(periodRefL / periodRows.length) : 0;
        const avgPeriodValRp =
          periodRows.length > 0 ? Math.round(periodRefVal / periodRows.length) : 0;

        const maxDailyRef = Math.max(1, ...periodRows.map((d) => d.refueling));
        const maxDailyVal = Math.max(1, ...periodRows.map((d) => d.valueRefueling));

        // Reconstruct estimated historical SOH trajectory backwards from current totalSohL
        const sohTimeline = (() => {
          const asc = analytics.dailyRows;
          if (asc.length === 0) return [] as Array<{ date: string; dayLabel: string; sohL: number; readinessPct: number }>;
          const rev: Array<{ date: string; dayLabel: string; sohL: number; readinessPct: number }> = [];
          let running = analytics.totalSohL;
          for (let i = asc.length - 1; i >= 0; i--) {
            const row = asc[i];
            const sohAtDay = Math.max(0, running);
            const rPct =
              analytics.minStockL > 0
                ? Math.min(100, Math.round((sohAtDay / analytics.minStockL) * 100))
                : 100;
            rev.push({ date: row.date, dayLabel: row.dayLabel, sohL: sohAtDay, readinessPct: rPct });
            running = running + row.refueling - row.receiving;
          }
          return rev.reverse();
        })();
        const maxTimelineSoh = Math.max(
          1,
          analytics.minStockL,
          ...sohTimeline.map((x) => x.sohL)
        );
        const avgDailyReadinessPct =
          sohTimeline.length > 0
            ? Math.round(sohTimeline.reduce((s, x) => s + x.readinessPct, 0) / sohTimeline.length)
            : 100;

        // SVG Donut helper
        const renderDonut = (pctVal: number, accentColor: string, size = 76) => {
          const r = 28;
          const circ = 2 * Math.PI * r;
          const clamped = Math.max(0, Math.min(100, pctVal));
          const dash = (clamped / 100) * circ;
          return (
            <svg width={size} height={size} viewBox="0 0 76 76" className="mx-auto">
              <circle cx="38" cy="38" r={r} fill="none" stroke="#EA580C" strokeOpacity="0.22" strokeWidth="11" />
              <circle
                cx="38"
                cy="38"
                r={r}
                fill="none"
                stroke={accentColor}
                strokeWidth="11"
                strokeDasharray={`${dash} ${circ - dash}`}
                transform="rotate(-90 38 38)"
                strokeLinecap="butt"
              />
              <text
                x="38"
                y="42"
                textAnchor="middle"
                fontSize="13"
                fontWeight="800"
                fill="#0F172A"
                style={{ fontVariantNumeric: 'tabular-nums' }}
              >
                {pctVal}%
              </text>
            </svg>
          );
        };

        // SVG Daily Refueling Line Chart
        const linePts = periodRows;
        const svgW = 540;
        const svgH = 155;
        const padX = 28;
        const padY = 22;
        const plotW = svgW - padX * 2;
        const plotH = svgH - padY * 2;
        const polylinePoints = linePts
          .map((pt, idx) => {
            const x = linePts.length > 1 ? padX + (idx / (linePts.length - 1)) * plotW : padX + plotW / 2;
            const y = padY + plotH - (pt.refueling / maxDailyRef) * plotH;
            return `${x.toFixed(1)},${y.toFixed(1)}`;
          })
          .join(' ');

        return (
          <div className="space-y-4">
            {/* MODE & MONTH CONTROLS */}
            <div className="bg-white border border-slate-200 rounded-lg p-3 flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg border border-slate-200">
                <button
                  type="button"
                  onClick={() => setFuelOverviewMode('DAILY')}
                  className={`px-3 py-1.5 rounded-md text-xs font-bold whitespace-nowrap transition ${
                    !isWeekly ? 'bg-[#0f2d4a] text-white' : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Daily Overview (MTD)
                </button>
                <button
                  type="button"
                  onClick={() => setFuelOverviewMode('WEEKLY')}
                  className={`px-3 py-1.5 rounded-md text-xs font-bold whitespace-nowrap transition ${
                    isWeekly ? 'bg-[#0f2d4a] text-white' : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Weekly Overview (7 Hari Terakhir)
                </button>
              </div>
              <div className="flex items-center gap-2 text-xs">
                <span className="text-slate-500 font-semibold">Bulan:</span>
                <input
                  type="month"
                  value={monthFilter || fuelState.reportMonth}
                  onChange={(e) => setMonthFilter(e.target.value)}
                  className="min-h-[34px] border border-slate-300 rounded-lg px-2.5 text-xs font-semibold"
                />
              </div>
            </div>

            {/* TOP 5 FUEL REPORT KPI CARDS */}
            <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
              <div className="bg-white border border-slate-200 rounded-lg p-3.5 text-center">
                <div className="text-[11px] font-bold uppercase text-slate-500">Refueling</div>
                <div className="text-2xl font-black text-slate-900 mt-1 tabular-nums">
                  {periodRefL.toLocaleString('id-ID')}
                </div>
                <div className="text-[11px] font-semibold text-slate-500">LITER</div>
              </div>
              <div className="bg-white border border-slate-200 rounded-lg p-3.5 text-center">
                <div className="text-[11px] font-bold uppercase text-slate-500">Value Refueling</div>
                <div className="text-2xl font-black text-emerald-700 mt-1 tabular-nums truncate" title={formatIDR(periodRefVal)}>
                  {formatCompactIDR(periodRefVal)}
                </div>
                <div className="text-[11px] text-slate-500 tabular-nums truncate">{formatIDR(periodRefVal)}</div>
              </div>
              <div className="bg-white border border-slate-200 rounded-lg p-3.5 text-center">
                <div className="text-[11px] font-bold uppercase text-slate-500">Receiving</div>
                <div className="text-2xl font-black text-[#0b6bcb] mt-1 tabular-nums">
                  {periodRecL > 0 ? periodRecL.toLocaleString('id-ID') : '-'}
                </div>
                <div className="text-[11px] font-semibold text-slate-500">LITER</div>
              </div>
              <div className="bg-white border border-slate-200 rounded-lg p-3.5 text-center">
                <div className="text-[11px] font-bold uppercase text-slate-500">Value Receiving</div>
                <div className="text-2xl font-black text-[#0b6bcb] mt-1 tabular-nums truncate">
                  {periodRecVal > 0 ? formatCompactIDR(periodRecVal) : '-'}
                </div>
                <div className="text-[11px] font-semibold text-slate-500">RUPIAH</div>
              </div>
              <div className="bg-white border border-slate-200 rounded-lg p-3.5 text-center col-span-2 lg:col-span-1">
                <div className="text-[11px] font-bold uppercase text-slate-500">Plan Refueling</div>
                <div className="text-2xl font-black text-[#0f2d4a] mt-1 tabular-nums">
                  {periodPlanL > 0 ? periodPlanL.toLocaleString('id-ID') : '-'}
                </div>
                <div className="text-[11px] font-semibold text-slate-500">
                  LITER &middot; Ratio {analytics.fuelRatio.actualRatio.toFixed(2)} L/WMT
                </div>
              </div>
            </div>

            {/* 5 OPR CATEGORY DONUTS + OF MONTHLY PLAN DONUT */}
            <div className="grid grid-cols-2 md:grid-cols-3 xl:grid-cols-6 gap-3">
              {periodOpr.map((o) => (
                <div key={o.category} className="bg-white border border-slate-200 rounded-lg p-3 text-center space-y-1">
                  <div className="text-[11px] font-extrabold text-slate-700 truncate">{o.category}</div>
                  <div className="text-sm font-black text-slate-900 tabular-nums">
                    {o.qtyL.toLocaleString('id-ID')} <span className="text-[10px] font-semibold text-slate-500">L</span>
                  </div>
                  {renderDonut(o.pct, '#2563EB', 74)}
                  <div className="text-[11px] font-mono font-bold text-slate-600 tabular-nums truncate">
                    {formatCompactIDR(o.value)}
                  </div>
                </div>
              ))}
              <div className="bg-white border border-slate-200 rounded-lg p-3 text-center space-y-1">
                <div className="text-[11px] font-extrabold text-[#0f2d4a] truncate">OF MONTHLY PLAN</div>
                <div className="text-xs font-semibold text-slate-500 tabular-nums">
                  {periodRefL.toLocaleString('id-ID')} / {fuelState.planMonthlyConsL.toLocaleString('id-ID')} L
                </div>
                {renderDonut(planAchievementPct, '#2563EB', 84)}
                <div className="text-[11px] font-bold text-slate-700 tabular-nums">
                  Fuel Ratio: {analytics.fuelRatio.actualRatio.toFixed(2)} L/WMT
                </div>
              </div>
            </div>

            {/* CAPTURE-EXACT STOCK ON HAND 15 TANGKI BOARD */}
            <FuelStockOnHandBoard
              analytics={analytics}
              minReadinessDays={fuelState.minReadinessDays}
              reportMonth={activeMonth === 'ALL' ? fuelState.reportMonth : activeMonth}
              selectedTankCode={selectedTankCode}
              onSelectTank={(code) => {
                setSelectedTankCode(code);
                handleTankSelectChange(code);
              }}
            />

            {/* LEFT/RIGHT SPLIT: REFUELING CHARTS VS SOH VS MIN STOCK */}
            <div className="grid grid-cols-1 xl:grid-cols-12 gap-4 items-start">
              {/* LEFT SIDE (6/12): REFUELING TREND + SHIFT SPLIT + DAILY VALUE & PLAN % */}
              <div className="xl:col-span-6 space-y-4">
                <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <h3 className="text-xs font-extrabold uppercase text-slate-800">
                      Refueling Trend ({isWeekly ? '7 Hari Terakhir' : 'Harian MTD'})
                    </h3>
                    <div className="text-xs font-mono font-bold text-amber-800 bg-amber-50 border border-amber-200 px-2.5 py-0.5 rounded tabular-nums">
                      AVG {avgPeriodRefL.toLocaleString('id-ID')} L/hr
                    </div>
                  </div>
                  {linePts.length === 0 ? (
                    <div className="py-10 text-center text-xs text-slate-500">Belum ada transaksi refueling pada periode ini.</div>
                  ) : (
                    <div className="overflow-x-auto">
                      <svg viewBox={`0 0 ${svgW} ${svgH}`} className="w-full h-44 min-w-[420px]">
                        {[0.25, 0.5, 0.75, 1].map((g) => {
                          const gy = padY + plotH - g * plotH;
                          return (
                            <line key={g} x1={padX} y1={gy} x2={svgW - padX} y2={gy} stroke="#E2E8F0" strokeDasharray="3 3" />
                          );
                        })}
                        <polyline
                          fill="none"
                          stroke="#1D4ED8"
                          strokeWidth="2.5"
                          points={polylinePoints}
                        />
                        {linePts.map((pt, idx) => {
                          const x = linePts.length > 1 ? padX + (idx / (linePts.length - 1)) * plotW : padX + plotW / 2;
                          const y = padY + plotH - (pt.refueling / maxDailyRef) * plotH;
                          const showLabel = linePts.length <= 12 || idx % 2 === 0 || pt.refueling === maxDailyRef;
                          return (
                            <g key={pt.date}>
                              <circle cx={x} cy={y} r="3.5" fill="#FACC15" stroke="#1E3A8A" strokeWidth="1.5">
                                <title>{`${pt.dayLabel}: ${pt.refueling.toLocaleString('id-ID')} L`}</title>
                              </circle>
                              {showLabel && (
                                <text x={x} y={Math.max(11, y - 7)} textAnchor="middle" fontSize="8.5" fontWeight="700" fill="#0F172A">
                                  {pt.refueling.toLocaleString('id-ID')}
                                </text>
                              )}
                              {(linePts.length <= 15 || idx % 2 === 0) && (
                                <text x={x} y={svgH - 4} textAnchor="middle" fontSize="8.5" fill="#64748B">
                                  {pt.dayLabel}
                                </text>
                              )}
                            </g>
                          );
                        })}
                      </svg>
                    </div>
                  )}

                  {/* Day Shift vs Night Shift proportional bar */}
                  <div className="space-y-1 pt-1">
                    <div className="flex justify-between text-[11px] font-bold tabular-nums">
                      <span className="text-amber-700">DAY SHIFT {dayShiftPct}% ({analytics.totalDayShiftL.toLocaleString('id-ID')} L)</span>
                      <span className="text-slate-700">NIGHT SHIFT {nightShiftPct}% ({analytics.totalNightShiftL.toLocaleString('id-ID')} L)</span>
                    </div>
                    <div className="h-3 w-full rounded-sm overflow-hidden flex bg-slate-200">
                      <div className="bg-amber-400 h-full" style={{ width: `${dayShiftPct}%` }} />
                      <div className="bg-slate-800 h-full" style={{ width: `${nightShiftPct}%` }} />
                    </div>
                  </div>
                </div>
              </div>

              {/* RIGHT SIDE (6/12): VALUE REFUELING & STOCK ON HAND VS MINIMUM STOCK */}
              <div className="xl:col-span-6 space-y-4">
                <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <h3 className="text-xs font-extrabold uppercase text-slate-800">
                      Value Refueling (Last GR Price) &amp; {isWeekly ? '% Daily Plan' : 'Receiving'}
                    </h3>
                    <span className="text-[11px] font-mono font-bold text-slate-700 tabular-nums">
                      AVG {formatCompactIDR(avgPeriodValRp)}/hr
                    </span>
                  </div>
                  <div className="max-h-[210px] overflow-y-auto space-y-1.5 pr-1 text-[11px] tabular-nums">
                    {periodRows.slice(-16).map((d) => {
                      const valPct = Math.round((d.valueRefueling / maxDailyVal) * 100);
                      const dailyPlanPct =
                        dailyPlanTargetL > 0 ? Math.round((d.refueling / dailyPlanTargetL) * 100) : 0;
                      return (
                        <div key={d.date} className="grid grid-cols-12 items-center gap-2">
                          <span className="col-span-2 font-mono font-bold text-slate-600">{d.dayLabel}</span>
                          <div className="col-span-6 h-3.5 bg-slate-100 rounded-xs overflow-hidden flex items-center">
                            <div
                              className="h-full bg-[#1E3A8A]"
                              style={{ width: `${Math.max(d.valueRefueling > 0 ? 4 : 0, valPct)}%` }}
                              title={formatIDR(d.valueRefueling)}
                            />
                          </div>
                          <span className="col-span-4 text-right font-mono font-bold text-slate-800 whitespace-nowrap">
                            {formatCompactIDR(d.valueRefueling)}
                            {isWeekly && dailyPlanTargetL > 0
                              ? ` · ${dailyPlanPct}%`
                              : d.receiving > 0
                                ? ` · +${(d.receiving / 1000).toFixed(1)}kL`
                                : ''}
                          </span>
                        </div>
                      );
                    })}
                  </div>
                </div>

                {/* Stock On Hand vs Minimum Stock & Daily Readiness */}
                <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <h3 className="text-xs font-extrabold uppercase text-slate-800">
                      Stock On Hand vs Minimum Stock ({analytics.minStockL.toLocaleString('id-ID')} L)
                    </h3>
                    <span className="text-xs font-mono font-bold text-[#0f2d4a] tabular-nums">
                      Avg Daily Readiness: {avgDailyReadinessPct}%
                    </span>
                  </div>
                  {sohTimeline.length === 0 ? (
                    <div className="py-6 text-center text-xs text-slate-500">Data grafik SOH vs Minimum Stock akan tampil saat ada aktivitas refueling harian.</div>
                  ) : (
                    <div className="flex items-end gap-1.5 h-32 pt-3 overflow-x-auto">
                      {sohTimeline.slice(-20).map((pt) => {
                        const sohH = Math.round((pt.sohL / maxTimelineSoh) * 100);
                        const minH = Math.round((analytics.minStockL / maxTimelineSoh) * 100);
                        return (
                          <div key={pt.date} className="flex-1 min-w-[20px] flex flex-col items-center justify-end h-full gap-1" title={`${pt.dayLabel}: SOH ${pt.sohL.toLocaleString('id-ID')} L vs Min ${analytics.minStockL.toLocaleString('id-ID')} L (${pt.readinessPct}%)`}>
                            <div className="w-full h-24 flex items-end justify-center gap-0.5">
                              <div className="w-1/2 bg-emerald-700 rounded-t-xs" style={{ height: `${Math.max(4, sohH)}%` }} />
                              <div className="w-1/2 bg-[#1E3A8A] rounded-t-xs" style={{ height: `${Math.max(4, minH)}%` }} />
                            </div>
                            <span className="text-[8.5px] font-mono text-slate-500">{pt.dayLabel}</span>
                          </div>
                        );
                      })}
                    </div>
                  )}
                  <div className="flex items-center justify-end gap-4 text-[10px] font-bold">
                    <span className="text-emerald-700">■ Stock On Hand</span>
                    <span className="text-[#1E3A8A]">■ Minimum Stock ({fuelState.minReadinessDays} Hari)</span>
                  </div>
                </div>
              </div>
            </div>

            {/* EXACT EXCEL REPORT DAILY TABLE (SUMIFS OTOMATIS) */}
            <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h3 className="text-sm font-extrabold text-slate-900">Tabel Report Daily (SUMIFS Otomatis)</h3>
                  <p className="text-xs text-slate-500">
                    Shift I (Day): {analytics.totalDayShiftL.toLocaleString('id-ID')} L &middot; Shift II (Night): {analytics.totalNightShiftL.toLocaleString('id-ID')} L
                  </p>
                </div>
              </div>
              <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-[420px]">
                <table className="w-full border-collapse text-[11px] tabular-nums whitespace-nowrap">
                  <thead className="bg-[#0f2d4a] text-white sticky top-0 z-10">
                    <tr>
                      <th className="py-2 px-2 text-left">Date</th>
                      <th className="py-2 px-2 text-right">Cumulative</th>
                      <th className="py-2 px-2 text-right">Refueling</th>
                      <th className="py-2 px-2 text-right">Day Shift</th>
                      <th className="py-2 px-2 text-right">Night Shift</th>
                      <th className="py-2 px-2 text-right">Mining</th>
                      <th className="py-2 px-2 text-right">Mine Sup.</th>
                      <th className="py-2 px-2 text-right">Hauling</th>
                      <th className="py-2 px-2 text-right">Lighting</th>
                      <th className="py-2 px-2 text-right">Sarana</th>
                      <th className="py-2 px-2 text-right">Value Ref.</th>
                      <th className="py-2 px-2 text-right">Avg</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200 font-mono">
                    {analytics.dailyRows.length === 0 ? (
                      <tr><td colSpan={12} className="py-8 text-center text-slate-500 font-sans">Belum ada data harian pada bulan ini.</td></tr>
                    ) : analytics.dailyRows.map((d) => (
                      <tr key={d.date} className="hover:bg-slate-50">
                        <td className="py-1.5 px-2 font-bold text-[#0f2d4a]">{d.dayLabel}</td>
                        <td className="py-1.5 px-2 text-right">{d.cumulativeRefueling.toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2 text-right font-black text-slate-900">{d.refueling.toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2 text-right text-sky-700">{d.refDayShift.toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2 text-right text-indigo-700">{d.refNightShift.toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2 text-right">{d.mining.toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2 text-right">{d.mineSupport.toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2 text-right">{d.hauling.toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2 text-right">{d.supportLighting.toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2 text-right">{d.supportSarana.toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2 text-right text-emerald-700">{formatCompactIDR(d.valueRefueling)}</td>
                        <td className="py-1.5 px-2 text-right text-slate-600">{d.avgRunning.toLocaleString('id-ID')}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        );
      })()}

      {/* 2. 15 STORAGE TANKS */}
      {subTab === 'TANKS' && (
        <div className="space-y-4">
          <FuelStockOnHandBoard
            analytics={analytics}
            minReadinessDays={fuelState.minReadinessDays}
            reportMonth={activeMonth === 'ALL' ? fuelState.reportMonth : activeMonth}
            selectedTankCode={selectedTankCode}
            onSelectTank={(code) => setSelectedTankCode(code)}
          />
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h3 className="text-sm font-extrabold text-slate-900">Stok &amp; Konfigurasi 15 Tangki Solar (GCT01–GCT14, GFT01–GFT02)</h3>
                <p className="text-xs text-slate-500">
                  Rumus: <code>Usable = MAX(0, SOH − Dead Stock)</code> &middot; <code>Empty = MAX(0, Kapasitas − SOH)</code>
                </p>
              </div>
              {!isViewer && fuelState.tanks.length === 0 && (
                <button type="button" onClick={handleLoad15Tanks} className="min-h-[34px] px-3 rounded-lg bg-[#0b6bcb] text-white text-xs font-bold">
                  Muat 15 Tangki Standar
                </button>
              )}
            </div>

            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full border-collapse text-xs tabular-nums whitespace-nowrap">
                <thead className="bg-[#0f2d4a] text-white">
                  <tr>
                    <th className="py-2 px-3 text-left">Tangki</th>
                    <th className="py-2 px-3 text-left">Lokasi</th>
                    <th className="py-2 px-2 text-center">Status</th>
                    <th className="py-2 px-2 text-right">Kapasitas (L)</th>
                    <th className="py-2 px-2 text-right">SOH (L)</th>
                    <th className="py-2 px-2 text-right">Dead Stock (L)</th>
                    <th className="py-2 px-2 text-right">Usable (L)</th>
                    <th className="py-2 px-2 text-right">Empty Storage</th>
                    <th className="py-2 px-2 text-right">Utilisasi</th>
                    <th className="py-2 px-3 text-right">Nilai SOH</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 font-mono">
                  {analytics.tanks.map((t) => (
                    <tr
                      key={t.tankCode}
                      className={`hover:bg-slate-50 ${selectedTankCode === t.tankCode ? 'bg-sky-50/70' : ''}`}
                    >
                      <td className="py-2 px-3 font-bold text-[#0f2d4a] flex items-center gap-1.5">
                        <Droplet className="w-3.5 h-3.5 text-[#0b6bcb]" />
                        {t.tankCode}
                      </td>
                      <td className="py-2 px-3 font-sans text-slate-600">{t.location}</td>
                      <td className="py-2 px-2 text-center font-sans">
                        {!isViewer ? (
                          <select
                            value={t.status}
                            onChange={(e) => handleUpdateTank(t.tankCode, 'status', e.target.value)}
                            className="border border-slate-200 rounded px-1.5 py-0.5 text-[11px] font-bold bg-white"
                          >
                            <option value="ACTIVE">ACTIVE</option>
                            <option value="MAINTENANCE">MAINTENANCE</option>
                            <option value="INACTIVE">INACTIVE</option>
                          </select>
                        ) : (
                          t.status
                        )}
                      </td>
                      <td className="py-2 px-2 text-right">
                        {!isViewer ? (
                          <input type="number" value={t.capacityL} onChange={(e) => handleUpdateTank(t.tankCode, 'capacityL', e.target.value)} className="w-24 border border-slate-200 rounded px-1.5 py-0.5 text-right" />
                        ) : t.capacityL.toLocaleString('id-ID')}
                      </td>
                      <td className="py-2 px-2 text-right">
                        {!isViewer ? (
                          <input type="number" value={t.sohL} onChange={(e) => handleUpdateTank(t.tankCode, 'sohL', e.target.value)} className="w-24 border border-slate-200 rounded px-1.5 py-0.5 text-right font-bold" />
                        ) : t.sohL.toLocaleString('id-ID')}
                      </td>
                      <td className="py-2 px-2 text-right">
                        {!isViewer ? (
                          <input type="number" value={t.deadStockL} onChange={(e) => handleUpdateTank(t.tankCode, 'deadStockL', e.target.value)} className="w-24 border border-slate-200 rounded px-1.5 py-0.5 text-right" />
                        ) : t.deadStockL.toLocaleString('id-ID')}
                      </td>
                      <td className="py-2 px-2 text-right font-black text-emerald-700">{t.usableL.toLocaleString('id-ID')}</td>
                      <td className="py-2 px-2 text-right text-slate-600">{t.emptyStorageL.toLocaleString('id-ID')}</td>
                      <td className="py-2 px-2 text-right font-bold">{t.utilizationPct}%</td>
                      <td className="py-2 px-3 text-right text-emerald-700 font-bold">{formatCompactIDR(t.sohValue)}</td>
                    </tr>
                  ))}
                  <tr className="bg-slate-50 font-black">
                    <td colSpan={3} className="py-2 px-3 font-sans">TOTAL 15 TANGKI</td>
                    <td className="py-2 px-2 text-right">{analytics.totalCapacityL.toLocaleString('id-ID')}</td>
                    <td className="py-2 px-2 text-right text-[#0b6bcb]">{analytics.totalSohL.toLocaleString('id-ID')}</td>
                    <td className="py-2 px-2 text-right">{analytics.totalDeadStockL.toLocaleString('id-ID')}</td>
                    <td className="py-2 px-2 text-right text-emerald-700">{analytics.totalUsableL.toLocaleString('id-ID')}</td>
                    <td className="py-2 px-2 text-right">{analytics.totalEmptyStorageL.toLocaleString('id-ID')}</td>
                    <td className="py-2 px-2 text-right">{analytics.utilizationPct}%</td>
                    <td className="py-2 px-3 text-right text-emerald-800">{formatCompactIDR(analytics.totalSohValue)}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* 3. REFUELING LOG (25 CONNECTED COLUMNS) */}
      {subTab === 'REFUELING' && (
        <div className="space-y-4">
          <datalist id="fuel-unit-list">
            {Array.from(fuelAssetByUnit.keys()).map((u) => (
              <option key={u} value={u} />
            ))}
          </datalist>
          <datalist id="fuel-employee-list">
            {(appState.masterEmployees || []).map((emp) => (
              <option key={`${emp.smaId}-${emp.name}`} value={emp.name}>
                {emp.smaId || emp.smagId}
              </option>
            ))}
          </datalist>
          <datalist id="fuel-tank-list">
            {STANDARD_GAG_TANK_CODES.map((code) => (
              <option key={code} value={code} />
            ))}
          </datalist>

          {showRefForm && !isViewer && (
            <form onSubmit={handleAddRefueling} className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h3 className="text-sm font-extrabold text-slate-900">Input Refueling Terkoneksi (25 Kolom Standar)</h3>
                  <p className="text-[11px] text-slate-500">
                    Unit terhubung ke Master Asset &amp; HMKM terakhir &middot; Tangki terhubung ke Totalisator terakhir &amp; SOH 15 Tangki &middot; Fuelman/Foreman terhubung ke Master Karyawan.
                  </p>
                </div>
                <button type="button" onClick={() => setShowRefForm(false)} className="text-xs font-bold text-slate-500">Tutup</button>
              </div>
              <div className="grid grid-cols-2 md:grid-cols-4 xl:grid-cols-6 gap-2.5 text-xs">
                <input type="text" value={refTxId} onChange={(e) => setRefTxId(e.target.value)} placeholder="Transaction ID (Auto)" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono" />
                <input type="text" value={refMobileId} onChange={(e) => setRefMobileId(e.target.value)} placeholder="Mobile ID" className="min-h-[36px] border border-slate-300 rounded-lg px-2" />
                <select value={refShift} onChange={(e) => setRefShift(e.target.value as 'I' | 'II')} className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-bold">
                  <option value="I">Shift I (Day)</option>
                  <option value="II">Shift II (Night)</option>
                </select>
                <input type="date" value={refDate} onChange={(e) => { setRefDate(e.target.value); if (!refActualDate) setRefActualDate(e.target.value); }} title="Shift Date" className="min-h-[36px] border border-slate-300 rounded-lg px-2" required />
                <input type="date" value={refActualDate} onChange={(e) => setRefActualDate(e.target.value)} title="Actual Date" className="min-h-[36px] border border-slate-300 rounded-lg px-2" />
                <input type="text" value={refActualTime} onChange={(e) => setRefActualTime(e.target.value)} placeholder="Actual Time (08:00:00)" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono" />

                <input type="text" list="fuel-unit-list" value={refEqNo} onChange={(e) => handleUnitChange(e.target.value)} placeholder="Asset Number * (DT-01)" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-bold uppercase" required />
                <select value={refOpr} onChange={(e) => setRefOpr(e.target.value as FuelOprCategory)} className="min-h-[36px] border border-slate-300 rounded-lg px-2">
                  {FUEL_OPR_CATEGORIES.map((c) => <option key={c} value={c}>{c}</option>)}
                </select>
                <input type="number" step="any" value={refLastHmKm} onChange={(e) => setRefLastHmKm(e.target.value)} placeholder="Latest HMKM (Auto)" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono bg-slate-50" />
                <input type="number" step="any" value={refHmKm} onChange={(e) => setRefHmKm(e.target.value)} placeholder="HMKM Unit" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono" />
                <input type="text" value={refOperatorId} onChange={(e) => setRefOperatorId(e.target.value)} placeholder="Operator ID" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono" />
                <input type="text" list="fuel-tank-list" value={refTank} onChange={(e) => handleTankSelectChange(e.target.value)} placeholder="Storage Location (GFT02)" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-bold uppercase" />

                <input type="number" step="any" value={refStartTot} onChange={(e) => setRefStartTot(e.target.value)} placeholder="Start Totalisator" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono" />
                <input type="number" step="any" value={refEndTot} onChange={(e) => setRefEndTot(e.target.value)} placeholder="End Totalisator" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono" />
                <input
                  type="number"
                  step="any"
                  value={(Number(refEndTot) || 0) > (Number(refStartTot) || 0) ? String(Math.round(((Number(refEndTot) || 0) - (Number(refStartTot) || 0)) * 100) / 100) : refQtyDirect}
                  onChange={(e) => setRefQtyDirect(e.target.value)}
                  placeholder="Qty Refueling (L) *"
                  className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-bold font-mono"
                />
                <input type="number" step="any" value={refStartSounding} onChange={(e) => setRefStartSounding(e.target.value)} placeholder="Start Sounding" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono" />
                <input type="number" step="any" value={refEndSounding} onChange={(e) => setRefEndSounding(e.target.value)} placeholder="End Sounding" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono" />
                <input type="text" list="fuel-tank-list" value={refFtsNumber} onChange={(e) => setRefFtsNumber(e.target.value)} placeholder="FTS Number" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono uppercase" />

                <input
                  type="text"
                  list="fuel-employee-list"
                  value={refFuelman}
                  onChange={(e) => {
                    const v = e.target.value;
                    setRefFuelman(v);
                    const id = findEmployeeId(v);
                    if (id) setRefFuelmanId(id);
                  }}
                  placeholder="Fuelman Name"
                  className="min-h-[36px] border border-slate-300 rounded-lg px-2"
                />
                <input type="text" value={refFuelmanId} onChange={(e) => setRefFuelmanId(e.target.value)} placeholder="Fuelman ID" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono bg-slate-50" />
                <input
                  type="text"
                  list="fuel-employee-list"
                  value={refForeman}
                  onChange={(e) => {
                    const v = e.target.value;
                    setRefForeman(v);
                    const id = findEmployeeId(v);
                    if (id) setRefForemanId(id);
                  }}
                  placeholder="Foreman Name"
                  className="min-h-[36px] border border-slate-300 rounded-lg px-2"
                />
                <input type="text" value={refForemanId} onChange={(e) => setRefForemanId(e.target.value)} placeholder="Foreman ID" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono bg-slate-50" />
                <input type="text" value={refOrgCode} onChange={(e) => setRefOrgCode(e.target.value)} placeholder="Org Code (GAG)" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-mono uppercase" />
                <input type="text" value={refProjectLocation} onChange={(e) => setRefProjectLocation(e.target.value)} placeholder="Project Location" className="min-h-[36px] border border-slate-300 rounded-lg px-2 uppercase" />

                <input type="text" value={refRemarks} onChange={(e) => setRefRemarks(e.target.value)} placeholder="Remarks / Catatan" className="col-span-2 md:col-span-3 xl:col-span-5 min-h-[36px] border border-slate-300 rounded-lg px-2" />
                <button type="submit" className="min-h-[36px] rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white font-bold">Simpan Refueling</button>
              </div>
            </form>
          )}
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <input
              ref={refFileRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleImportRefuelingOnly}
              className="hidden"
            />
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-2">
                <input type="text" value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Cari TX ID, unit, operator, fuelman, tangki, FTS..." className="min-h-[34px] w-72 border border-slate-300 rounded-lg px-3 text-xs" />
                <button
                  type="button"
                  onClick={() => setMonthFilter((m) => (m === 'ALL' ? '' : 'ALL'))}
                  className="min-h-[34px] px-2.5 rounded-lg border border-slate-300 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700 whitespace-nowrap"
                >
                  {activeMonth === 'ALL' ? 'Semua Bulan' : `Bulan: ${activeMonth}`}
                </button>
                <span className="text-[11px] text-slate-500 tabular-nums">
                  {filteredRef.length} transaksi &middot; {filteredRef.reduce((s, r) => s + (Number(r.qtyL) || 0), 0).toLocaleString('id-ID')} L
                </span>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {!isViewer && (
                  <button
                    type="button"
                    onClick={() => refFileRef.current?.click()}
                    className="inline-flex items-center gap-1.5 min-h-[34px] px-3 rounded-lg bg-[#0f2d4a] hover:bg-[#163d61] text-white text-xs font-bold whitespace-nowrap"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    <span>Upload Refueling</span>
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => {
                    downloadFuelRefuelingTemplate();
                    showToast('Template Refueling (25 Kolom) berhasil diunduh.', 'success');
                  }}
                  className="inline-flex items-center gap-1.5 min-h-[34px] px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-bold whitespace-nowrap"
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>Template 25 Kolom</span>
                </button>
                {!isViewer && (
                  <button type="button" onClick={() => setShowRefForm((v) => !v)} className="min-h-[34px] px-3 rounded-lg bg-[#0b6bcb] hover:bg-[#0959a8] text-white text-xs font-bold whitespace-nowrap">
                    + Tambah Refueling
                  </button>
                )}
              </div>
            </div>
            <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-[540px]">
              <table className="w-full border-collapse text-[11px] tabular-nums whitespace-nowrap">
                <thead className="bg-[#0f2d4a] text-white sticky top-0 z-10">
                  <tr>
                    {FUEL_REFUELING_HEADERS.map((h) => (
                      <th key={h} className="py-2 px-2.5 text-left font-bold border-r border-[#163d61]/60 last:border-r-0">
                        {h}
                      </th>
                    ))}
                    {!isViewer && <th className="py-2 px-2.5 text-center sticky right-0 bg-[#0f2d4a]">Aksi</th>}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 font-mono">
                  {filteredRef.length === 0 ? (
                    <tr>
                      <td colSpan={FUEL_REFUELING_HEADERS.length + (isViewer ? 0 : 1)} className="py-8 text-center text-slate-500 font-sans">
                        Belum ada data Refueling. Upload Excel atau tambah transaksi manual (25 kolom terkoneksi).
                      </td>
                    </tr>
                  ) : filteredRef.slice(0, 200).map((r) => {
                    const resolvedTank = resolveRefuelingTankCode(r.storageLocation, r.ftsNumber);
                    const txDateTime = r.transactionDateTime || [r.actualDate || r.shiftDate, r.actualTime].filter(Boolean).join(' ') || '-';
                    return (
                      <tr key={r.id} className="hover:bg-slate-50">
                        <td className="py-1.5 px-2.5 text-slate-700">{r.transactionId || r.id}</td>
                        <td className="py-1.5 px-2.5 text-slate-600">{r.mobileId || '-'}</td>
                        <td className="py-1.5 px-2.5 text-center font-sans font-bold">{r.shift}</td>
                        <td className="py-1.5 px-2.5">{r.shiftDate}</td>
                        <td className="py-1.5 px-2.5">{r.actualDate || r.shiftDate}</td>
                        <td className="py-1.5 px-2.5">{r.actualTime || '-'}</td>
                        <td className="py-1.5 px-2.5 text-slate-600">{txDateTime}</td>
                        <td className="py-1.5 px-2.5 text-right">{(Number(r.startTotalisator) || 0).toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2.5 text-right">{(Number(r.endTotalisator) || 0).toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2.5 text-right font-black text-[#0b6bcb]">{(Number(r.qtyL) || 0).toLocaleString('id-ID')}</td>
                        <td className="py-1.5 px-2.5 font-bold text-[#0f2d4a]" title={`${r.oprCategory} · ${r.modelCode || '-'}`}>{r.equipmentNo}</td>
                        <td className="py-1.5 px-2.5 text-right">{r.lastHmKm !== undefined ? r.lastHmKm.toLocaleString('id-ID') : '-'}</td>
                        <td className="py-1.5 px-2.5 text-right">{r.hmKmUnit !== undefined ? r.hmKmUnit.toLocaleString('id-ID') : '-'}</td>
                        <td className="py-1.5 px-2.5">{r.operatorId || '-'}</td>
                        <td className="py-1.5 px-2.5 font-sans">{r.fuelmanName || '-'}</td>
                        <td className="py-1.5 px-2.5 font-bold text-[#0f2d4a]">{resolvedTank}</td>
                        <td className="py-1.5 px-2.5 text-right">{r.startSounding !== undefined ? r.startSounding : '-'}</td>
                        <td className="py-1.5 px-2.5 text-right">{r.endSounding !== undefined ? r.endSounding : '-'}</td>
                        <td className="py-1.5 px-2.5 font-sans">{r.foremanName || '-'}</td>
                        <td className="py-1.5 px-2.5">{r.fuelmanId || '-'}</td>
                        <td className="py-1.5 px-2.5">{r.foremanId || '-'}</td>
                        <td className="py-1.5 px-2.5 font-sans text-slate-600">{r.remarks || '-'}</td>
                        <td className="py-1.5 px-2.5">{r.orgCode || 'GAG'}</td>
                        <td className="py-1.5 px-2.5">{r.ftsNumber || resolvedTank}</td>
                        <td className="py-1.5 px-2.5 font-sans">{r.projectLocation || 'SITE GAG'}</td>
                        {!isViewer && (
                          <td className="py-1.5 px-2.5 text-center sticky right-0 bg-white">
                            <button
                              type="button"
                              onClick={() => {
                                if (r.status === 'VOID') return;
                                if (isViewer || !isOnlineReady) {
                                  showToast('Cloud offline atau mode Viewer — VOID dikunci.', 'error');
                                  return;
                                }
                                if (onRequestVoid) {
                                  onRequestVoid('FUEL_REF', r.id);
                                  return;
                                }
                                const tankKey = resolveRefuelingTankCode(r.storageLocation, r.ftsNumber);
                                const restoredTanks = (fuelState.tanks || []).map((t) =>
                                  normalizeTankCode(t.tankCode) === tankKey
                                    ? { ...t, sohL: Math.max(0, Math.round(((Number(t.sohL) || 0) + (Number(r.qtyL) || 0)) * 100) / 100) }
                                    : t
                                );
                                onUpdateFuelData({
                                  ...fuelState,
                                  tanks: restoredTanks,
                                  refueling: fuelState.refueling.map((x) => (x.id === r.id ? { ...x, status: 'VOID' } : x)),
                                });
                                showToast(`Refueling ${r.equipmentNo} di-VOID & stok ${tankKey} dikembalikan.`, 'info');
                              }}
                              className="p-1 text-rose-600 hover:bg-rose-50 rounded"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </td>
                        )}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* 4. RECEIVE LOG */}
      {subTab === 'RECEIVE' && (
        <div className="space-y-4">
          {showRecForm && !isViewer && (
            <form onSubmit={handleAddReceive} className="bg-white border border-slate-200 rounded-lg p-4 grid grid-cols-2 md:grid-cols-4 gap-2.5 text-xs">
              <input type="date" value={recDate} onChange={(e) => setRecDate(e.target.value)} className="min-h-[36px] border border-slate-300 rounded-lg px-2" required />
              <input type="number" value={recQty} onChange={(e) => setRecQty(e.target.value)} placeholder="Unloading Qty (L)" className="min-h-[36px] border border-slate-300 rounded-lg px-2 font-bold" required />
              <input type="text" value={recPo} onChange={(e) => setRecPo(e.target.value)} placeholder="PO Number" className="min-h-[36px] border border-slate-300 rounded-lg px-2" />
              <input type="number" value={recPrice} onChange={(e) => setRecPrice(e.target.value)} placeholder={`PO Price (${fuelState.poPricePerLiter})`} className="min-h-[36px] border border-slate-300 rounded-lg px-2" />
              <input type="text" value={recTransporter} onChange={(e) => setRecTransporter(e.target.value)} placeholder="Transporter" className="min-h-[36px] border border-slate-300 rounded-lg px-2" />
              <input type="text" value={recShip} onChange={(e) => setRecShip(e.target.value)} placeholder="Ship ID" className="min-h-[36px] border border-slate-300 rounded-lg px-2" />
              <input type="text" value={recCaptain} onChange={(e) => setRecCaptain(e.target.value)} placeholder="Captain" className="min-h-[36px] border border-slate-300 rounded-lg px-2" />
              <input type="text" value={recTank} onChange={(e) => setRecTank(e.target.value)} placeholder="Storage (GCT01)" className="min-h-[36px] border border-slate-300 rounded-lg px-2" />
              <button type="submit" className="col-span-2 md:col-span-4 min-h-[36px] rounded-lg bg-emerald-600 text-white font-bold">Simpan Receive BBM</button>
            </form>
          )}
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex justify-between items-center">
              <div className="text-xs text-slate-600 tabular-nums">Total Receive: <strong>{analytics.totalReceiveL.toLocaleString('id-ID')} L</strong> &middot; {formatCompactIDR(analytics.totalReceiveValue)}</div>
              {!isViewer && <button type="button" onClick={() => setShowRecForm((v) => !v)} className="min-h-[34px] px-3 rounded-lg bg-emerald-600 text-white text-xs font-bold">+ Tambah Receive</button>}
            </div>
            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full border-collapse text-xs tabular-nums whitespace-nowrap">
                <thead className="bg-[#0f2d4a] text-white">
                  <tr>
                    <th className="py-2 px-3 text-left">Tanggal</th>
                    <th className="py-2 px-3 text-left">PO Number</th>
                    <th className="py-2 px-3 text-left">Kapal / Transporter</th>
                    <th className="py-2 px-2 text-left">Tangki</th>
                    <th className="py-2 px-2 text-right">Qty (L)</th>
                    <th className="py-2 px-2 text-right">Harga/L</th>
                    <th className="py-2 px-3 text-right">Total Nilai</th>
                    {!isViewer && <th className="py-2 px-2 text-center">Aksi</th>}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 font-mono">
                  {filteredRec.length === 0 ? (
                    <tr><td colSpan={isViewer ? 7 : 8} className="py-8 text-center text-slate-500 font-sans">Belum ada data Receive BBM.</td></tr>
                  ) : filteredRec.map((r) => (
                    <tr key={r.id}>
                      <td className="py-2 px-3">{r.date}</td>
                      <td className="py-2 px-3">{r.poNumber || '-'}</td>
                      <td className="py-2 px-3 font-sans">{[r.shipId, r.transporter].filter(Boolean).join(' · ') || '-'}</td>
                      <td className="py-2 px-2">{r.storageReceive}</td>
                      <td className="py-2 px-2 text-right font-bold text-emerald-700">+{r.unloadingQtyL.toLocaleString('id-ID')}</td>
                      <td className="py-2 px-2 text-right">{formatIDR(r.poPrice)}</td>
                      <td className="py-2 px-3 text-right font-bold">{formatIDR(r.totalValue)}</td>
                      {!isViewer && (
                        <td className="py-2 px-2 text-center">
                          <button
                            type="button"
                            onClick={() => {
                              if (r.status === 'VOID') return;
                              if (isViewer || !isOnlineReady) {
                                showToast('Cloud offline atau mode Viewer — VOID dikunci.', 'error');
                                return;
                              }
                              if (onRequestVoid) {
                                onRequestVoid('FUEL_REC', r.id);
                                return;
                              }
                              const tankKey = normalizeTankCode(r.storageReceive);
                              const adjustedTanks = (fuelState.tanks || []).map((t) =>
                                normalizeTankCode(t.tankCode) === tankKey
                                  ? { ...t, sohL: Math.max(0, Math.round(((Number(t.sohL) || 0) - (Number(r.unloadingQtyL) || 0)) * 100) / 100) }
                                  : t
                              );
                              onUpdateFuelData({
                                ...fuelState,
                                tanks: adjustedTanks,
                                receives: fuelState.receives.map((x) => (x.id === r.id ? { ...x, status: 'VOID' } : x)),
                              });
                              showToast(`Receive BBM ${r.poNumber || r.date} di-VOID & stok ${tankKey} disesuaikan.`, 'info');
                            }}
                            className="p-1 text-rose-600 hover:bg-rose-50 rounded"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* 5. FUEL RATIO */}
      {subTab === 'RATIO' && (
        <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
          <div>
            <h3 className="text-sm font-extrabold text-slate-900">Fuel Ratio Analysis (L / WMT)</h3>
            <p className="text-xs text-slate-500">Rumus Excel: <code>Fuel Ratio = Actual Refueling (L) ÷ Actual Barging (WMT)</code></p>
          </div>
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 text-xs tabular-nums">
            <div className="bg-slate-50 rounded-lg p-3.5">
              <div className="text-slate-500">Plan Cons / Barging</div>
              {!isViewer ? (
                <div className="grid grid-cols-2 gap-1.5 mt-1.5">
                  <input type="number" value={fuelState.planMonthlyConsL} onChange={(e) => onUpdateFuelData({ ...fuelState, planMonthlyConsL: Number(e.target.value) || 0 })} placeholder="Plan L" className="border border-slate-300 bg-white rounded px-2 py-1" />
                  <input type="number" value={fuelState.planMonthlyBargingWmt} onChange={(e) => onUpdateFuelData({ ...fuelState, planMonthlyBargingWmt: Number(e.target.value) || 0 })} placeholder="WMT" className="border border-slate-300 bg-white rounded px-2 py-1" />
                </div>
              ) : (
                <div className="font-bold text-slate-900 mt-1">{fuelState.planMonthlyConsL.toLocaleString('id-ID')} L / {fuelState.planMonthlyBargingWmt.toLocaleString('id-ID')} WMT</div>
              )}
            </div>
            <div className="bg-slate-50 rounded-lg p-3.5">
              <div className="text-slate-500">Actual Refueling</div>
              <div className="text-xl font-black text-slate-900 mt-1">{analytics.fuelRatio.actualRefuelingL.toLocaleString('id-ID')} L</div>
            </div>
            <div className="bg-slate-50 rounded-lg p-3.5">
              <div className="text-slate-500">Plan Fuel Ratio</div>
              <div className="text-xl font-black text-[#0b6bcb] mt-1">{analytics.fuelRatio.planRatio.toFixed(2)} L/WMT</div>
            </div>
            <div className="bg-slate-50 rounded-lg p-3.5">
              <div className="text-slate-500">Actual Fuel Ratio</div>
              <div className="text-xl font-black text-emerald-700 mt-1">{analytics.fuelRatio.actualRatio.toFixed(2)} L/WMT</div>
              <div className="text-slate-500 mt-0.5">Variance: {analytics.fuelRatio.variancePct}%</div>
            </div>
          </div>
          {!isViewer && (
            <div className="flex flex-wrap items-end gap-2 pt-1">
              <div>
                <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Actual Barging Bulan Ini (WMT)
                </label>
                <input
                  type="number"
                  step="any"
                  value={analytics.fuelRatio.actualBargingWmt || ''}
                  onChange={(e) => {
                    const wmt = Math.max(0, Number(e.target.value) || 0);
                    onUpdateFuelData({
                      ...fuelState,
                      ratioEntries: [{ date: `${fuelState.reportMonth}-01`, planConsL: 0, planBargingWmt: 0, actualBargingWmt: wmt }],
                    });
                  }}
                  placeholder="Misal: 117894.63"
                  className="min-h-[38px] w-56 border border-slate-300 bg-white rounded-lg px-3 text-sm font-bold tabular-nums"
                />
              </div>
              <span className="text-xs text-slate-500 pb-2.5">
                Perubahan otomatis menghitung ulang Fuel Ratio (L/WMT).
              </span>
            </div>
          )}
        </div>
      )}

      {/* 6. REF PER EQUIPMENT */}
      {subTab === 'EQ_MATRIX' && (
        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h3 className="text-sm font-extrabold text-slate-900">Refueling per Equipment Matrix (01–31)</h3>
            <input type="text" value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Cari unit / model..." className="min-h-[34px] w-56 border border-slate-300 rounded-lg px-2.5 text-xs" />
          </div>
          <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-[520px]">
            <table className="w-full border-collapse text-[11px] tabular-nums whitespace-nowrap">
              <thead className="bg-[#0f2d4a] text-white sticky top-0 z-10">
                <tr>
                  <th className="py-2 px-2.5 text-left sticky left-0 bg-[#0f2d4a]">Equipment</th>
                  <th className="py-2 px-2 text-left">Opr. Cat</th>
                  <th className="py-2 px-2 text-right">Count</th>
                  <th className="py-2 px-2 text-right">Avg/Ref</th>
                  <th className="py-2 px-2 text-right bg-[#163d61]">Total (L)</th>
                  {Array.from({ length: 31 }, (_, i) => String(i + 1).padStart(2, '0')).map((d) => (
                    <th key={d} className="py-2 px-1.5 text-center">{d}</th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200 font-mono">
                {filteredEqMatrix.slice(0, 100).map((e) => (
                  <tr key={e.equipmentNo} className="hover:bg-slate-50">
                    <td className="py-1.5 px-2.5 font-bold text-[#0f2d4a] sticky left-0 bg-white">{e.equipmentNo}</td>
                    <td className="py-1.5 px-2 font-sans">{e.oprCategory}</td>
                    <td className="py-1.5 px-2 text-right">{e.refCount}</td>
                    <td className="py-1.5 px-2 text-right">{e.avgPerRef}</td>
                    <td className="py-1.5 px-2 text-right font-black bg-slate-50">{e.periodQty.toLocaleString('id-ID')}</td>
                    {Array.from({ length: 31 }, (_, i) => String(i + 1).padStart(2, '0')).map((d) => (
                      <td key={d} className="py-1.5 px-1.5 text-right text-slate-600">{e.days[d] ? Math.round(e.days[d]) : ''}</td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* 7. REQUEST PLAN & MULTI-SITE PERFORMANCE */}
      {subTab === 'PLAN' && (
        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-4">
          <div>
            <h3 className="text-sm font-extrabold text-slate-900">SOH Performance Multi-Site (BAKAN / GAG / TANJUNG BULI)</h3>
            <p className="text-xs text-slate-500">Baris <strong>GAG</strong> otomatis mengikuti data tangki &amp; rata-rata konsumsi harian aktif.</p>
          </div>
          <div className="overflow-x-auto border border-slate-200 rounded-lg">
            <table className="w-full border-collapse text-xs tabular-nums">
              <thead className="bg-[#0f2d4a] text-white">
                <tr>
                  <th className="py-2 px-3 text-left">Site</th>
                  <th className="py-2 px-2 text-right">Max Cap (L)</th>
                  <th className="py-2 px-2 text-right">Active Cap (L)</th>
                  <th className="py-2 px-2 text-right">Current SOH (L)</th>
                  <th className="py-2 px-2 text-right">Utilize (%)</th>
                  <th className="py-2 px-2 text-right">Avg Daily (L)</th>
                  <th className="py-2 px-2 text-right">Max Readiness</th>
                  <th className="py-2 px-3 text-right">Act Readiness</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200 font-mono">
                {analytics.siteRows.map((s) => (
                  <tr key={s.site} className={s.site.includes('GAG') ? 'bg-sky-50/70 font-bold' : ''}>
                    <td className="py-2 px-3 font-sans font-bold text-[#0f2d4a]">{s.site}</td>
                    <td className="py-2 px-2 text-right">{s.maxCapacityL.toLocaleString('id-ID')}</td>
                    <td className="py-2 px-2 text-right">{s.activeCapacityL.toLocaleString('id-ID')}</td>
                    <td className="py-2 px-2 text-right text-[#0b6bcb]">{s.currentSohL.toLocaleString('id-ID')}</td>
                    <td className="py-2 px-2 text-right">{s.utilizePct}%</td>
                    <td className="py-2 px-2 text-right">{s.avgDailyL.toLocaleString('id-ID')}</td>
                    <td className="py-2 px-2 text-right">{s.maxReadinessDays} hr</td>
                    <td className="py-2 px-3 text-right text-emerald-700">{s.actualReadinessDays} hr</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* 8. MASTER ASSET */}
      {subTab === 'ASSETS' && (
        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h3 className="text-sm font-extrabold text-slate-900">Master Asset BBM ({filteredAssets.length} Unit)</h3>
            <input type="text" value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Cari unit, model, manufacture..." className="min-h-[34px] w-60 border border-slate-300 rounded-lg px-2.5 text-xs" />
          </div>
          <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-[500px]">
            <table className="w-full border-collapse text-xs tabular-nums whitespace-nowrap">
              <thead className="bg-[#0f2d4a] text-white sticky top-0 z-10">
                <tr>
                  <th className="py-2 px-2.5 text-left">Eq. Number</th>
                  <th className="py-2 px-2 text-left">Opr. Category</th>
                  <th className="py-2 px-2 text-left">Manufacture</th>
                  <th className="py-2 px-2 text-left">Model / Code</th>
                  <th className="py-2 px-2 text-left">Eq. Category</th>
                  <th className="py-2 px-2 text-right">Fuel Cap (L)</th>
                  <th className="py-2 px-2 text-left">Lokasi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredAssets.length === 0 ? (
                  <tr><td colSpan={7} className="py-8 text-center text-slate-500">Belum ada data Master Asset BBM. Import workbook Excel Fuel Report untuk memuat otomatis.</td></tr>
                ) : filteredAssets.slice(0, 200).map((a) => (
                  <tr key={a.id} className="hover:bg-slate-50">
                    <td className="py-1.5 px-2.5 font-mono font-bold text-[#0f2d4a]">{a.eqNumber}</td>
                    <td className="py-1.5 px-2">{a.oprCategory}</td>
                    <td className="py-1.5 px-2">{a.manufacture || '-'}</td>
                    <td className="py-1.5 px-2">{[a.model, a.code].filter(Boolean).join(' / ') || '-'}</td>
                    <td className="py-1.5 px-2">{a.eqCategory || '-'}</td>
                    <td className="py-1.5 px-2 text-right font-mono font-bold">{a.fuelCapacityL.toLocaleString('id-ID')}</td>
                    <td className="py-1.5 px-2">{a.location || '-'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </section>
  );
};
