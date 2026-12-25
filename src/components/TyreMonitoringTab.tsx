import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import { ArrowRight, Check, CircleDot, Download, Edit3, Search, X } from 'lucide-react';
import type { AppState, InventoryMatrixRow, TyreConfigItem } from '../types/warehouse';
import {
  TYRE_SIZE_EQUIP_MAP,
  detectTyreInfo,
  isTyreItem,
  matchesUniversalSearch,
  normSubinv,
  parseAnyDateToIso,
} from '../data/defaults';

interface TyreComputedData {
  readinessRows: Array<{
    size: string;
    equipment: string;
    soh: number;
    planMntc: number;
    min: number;
    max: number;
    readinessPct: number;
    status: 'SAFE' | 'SHORT' | 'CRITICAL';
  }>;
  detailRows: Array<{
    no: number;
    itemNumber: string;
    brand: string;
    size: string;
    equipment: string;
    startQty: number;
    inQty: number;
    outQty: number;
    endQty: number;
    sohSystem: number;
    uom: string;
    stockTakeActual: number | null;
    stockTakeDate: string;
    discrepancy: number | null;
  }>;
  consumptionMatrix: Array<{
    size: string;
    equipment: string;
    months: number[];
    total: number;
  }>;
  receiveMatrix: Array<{
    size: string;
    equipment: string;
    months: number[];
    total: number;
  }>;
  grandOutMonths: number[];
  grandOutTotal: number;
  grandInMonths: number[];
  grandInTotal: number;
}

const MONTH_LABELS = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];

function inferBrand(desc: string): string {
  const u = (desc || '').toUpperCase();
  const known = [
    'BRIDGESTONE', 'GOODTRIP', 'GAJAH TUNGGAL', 'GT RADIAL', 'TECHKING', 'FIRENZA',
    'GITI', 'GAMA', 'MAXAM', 'SAVERO', 'ADVANCE', 'ECED', 'TIBERMAX', 'MICHELIN',
    'DUNLOP', 'GOODYEAR', 'YOKOHAMA', 'HANKOOK', 'TRIANGLE', 'DOUBLE COIN', 'LINGLONG',
    'AEOLUS', 'CHAOYANG', 'WESTLAKE',
  ];
  for (let i = 0; i < known.length; i++) {
    if (u.includes(known[i])) return known[i];
  }
  return '-';
}

function useTyreAnalytics(appState: AppState, invHub: InventoryMatrixRow[]): TyreComputedData {
  return useMemo(() => {
    const cfg = appState.tyreConfig || {};
    const hubByItem = new Map<string, InventoryMatrixRow>();
    for (let i = 0; i < invHub.length; i++) {
      hubByItem.set(String(invHub[i].itemNumber || '').trim().toUpperCase(), invHub[i]);
    }

    const tyreParts = appState.masterParts.filter((p) => isTyreItem(p));
    const sizeAgg = new Map<string, { size: string; equipment: string; soh: number; defaultPlan: number }>();

    // Seed all known tyre sizes so layout always mirrors site fleet standard
    TYRE_SIZE_EQUIP_MAP.forEach((m) => {
      const custom = cfg[`SIZE:${m.size}`];
      sizeAgg.set(m.size, {
        size: m.size,
        equipment: custom?.equipment || m.equipment,
        soh: 0,
        defaultPlan: m.defaultPlan,
      });
    });

    const detailRows: TyreComputedData['detailRows'] = [];
    const partToSize = new Map<string, string>();

    tyreParts.forEach((p) => {
      const key = String(p.itemNumber || '').trim().toUpperCase();
      const info = detectTyreInfo(`${p.itemNumber} ${p.description} ${p.longDescription || ''}`);
      const size = cfg[key]?.size || info?.size || 'TYRE LAINNYA';
      const equipment = cfg[key]?.equipment || info?.equipment || 'EQUIPMENT SITE';
      partToSize.set(key, size);

      if (!sizeAgg.has(size)) {
        sizeAgg.set(size, { size, equipment, soh: 0, defaultPlan: info?.defaultPlan || 2 });
      }
      const inv = hubByItem.get(key);
      const startQty = Number(inv?.startQty ?? p.startHubwh) || 0;
      const inQty = Number(inv?.inQty) || 0;
      const outQty = Number(inv?.outQty) || 0;
      const endQty = Number(inv?.sohFisik ?? (startQty + inQty - outQty)) || 0;
      const sohSystem = Number(inv?.oracleSoh ?? p.oracleSoh) || 0;
      sizeAgg.get(size)!.soh += Math.max(0, endQty);

      const takeCfg = cfg[key];
      const stockTakeActual =
        takeCfg && takeCfg.stockTakeActual !== undefined && takeCfg.stockTakeActual !== null
          ? Number(takeCfg.stockTakeActual)
          : null;
      const stockTakeDate = takeCfg?.stockTakeDate || '';
      const discrepancy = stockTakeActual !== null ? stockTakeActual - sohSystem : null;

      detailRows.push({
        no: detailRows.length + 1,
        itemNumber: p.itemNumber,
        brand: takeCfg?.brand || inferBrand(`${p.description} ${p.longDescription || ''}`),
        size,
        equipment,
        startQty,
        inQty,
        outQty,
        endQty,
        sohSystem,
        uom: p.uom || 'EA',
        stockTakeActual,
        stockTakeDate,
        discrepancy,
      });
    });

    // Sort details by size then item number
    detailRows.sort((a, b) => a.size.localeCompare(b.size) || a.itemNumber.localeCompare(b.itemNumber));
    detailRows.forEach((r, idx) => { r.no = idx + 1; });

    const readinessRows = Array.from(sizeAgg.values()).map((entry) => {
      const sizeCfg = cfg[`SIZE:${entry.size}`];
      const planMntc = sizeCfg?.planMntc !== undefined ? Number(sizeCfg.planMntc) : entry.defaultPlan;
      const min = sizeCfg?.min !== undefined ? Number(sizeCfg.min) : Math.max(2, planMntc * 2);
      const max = sizeCfg?.max !== undefined ? Number(sizeCfg.max) : Math.max(min + 2, planMntc * 3);
      const readinessPct = min > 0 ? Math.round((entry.soh / min) * 100) : entry.soh > 0 ? 100 : 0;
      const status: 'SAFE' | 'SHORT' | 'CRITICAL' =
        readinessPct >= 100 ? 'SAFE' : readinessPct >= 50 ? 'SHORT' : 'CRITICAL';
      return {
        size: entry.size,
        equipment: entry.equipment,
        soh: entry.soh,
        planMntc,
        min,
        max,
        readinessPct,
        status,
      };
    });

    // 12-Month Consumption (GI) & Receive (GR) matrices
    const consMap = new Map<string, number[]>();
    const recvMap = new Map<string, number[]>();
    readinessRows.forEach((r) => {
      consMap.set(r.size, new Array(12).fill(0));
      recvMap.set(r.size, new Array(12).fill(0));
    });

    const grandOutMonths = new Array(12).fill(0);
    const grandInMonths = new Array(12).fill(0);
    const currentYear = (appState.sohSyncDate || new Date().toISOString()).slice(0, 4);

    appState.giTransactions.forEach((g) => {
      if (g.status === 'VOID' || normSubinv(g.subinv) === 'GST01') return;
      const key = String(g.itemNumber || '').trim().toUpperCase();
      let size = partToSize.get(key);
      if (!size && isTyreItem({ itemNumber: g.itemNumber, description: g.description })) {
        size = detectTyreInfo(`${g.itemNumber} ${g.description}`)?.size || 'TYRE LAINNYA';
      }
      if (!size) return;
      const iso = parseAnyDateToIso(g.date);
      if (!iso || iso.slice(0, 4) !== currentYear) return;
      const mIdx = parseInt(iso.slice(5, 7), 10) - 1;
      if (mIdx < 0 || mIdx > 11) return;
      if (!consMap.has(size)) consMap.set(size, new Array(12).fill(0));
      const qty = Number(g.qty) || 0;
      consMap.get(size)![mIdx] += qty;
      grandOutMonths[mIdx] += qty;
    });

    appState.grTransactions.forEach((g) => {
      if (g.status === 'VOID' || normSubinv(g.subinv) === 'GST01') return;
      const key = String(g.itemNumber || '').trim().toUpperCase();
      let size = partToSize.get(key);
      if (!size && isTyreItem({ itemNumber: g.itemNumber, description: g.description })) {
        size = detectTyreInfo(`${g.itemNumber} ${g.description}`)?.size || 'TYRE LAINNYA';
      }
      if (!size) return;
      const iso = parseAnyDateToIso(g.date);
      if (!iso || iso.slice(0, 4) !== currentYear) return;
      const mIdx = parseInt(iso.slice(5, 7), 10) - 1;
      if (mIdx < 0 || mIdx > 11) return;
      if (!recvMap.has(size)) recvMap.set(size, new Array(12).fill(0));
      const qty = Number(g.qty) || 0;
      recvMap.get(size)![mIdx] += qty;
      grandInMonths[mIdx] += qty;
    });

    const consumptionMatrix = readinessRows.map((r) => {
      const months = consMap.get(r.size) || new Array(12).fill(0);
      return {
        size: r.size,
        equipment: r.equipment,
        months,
        total: months.reduce((s, n) => s + n, 0),
      };
    });
    const receiveMatrix = readinessRows.map((r) => {
      const months = recvMap.get(r.size) || new Array(12).fill(0);
      return {
        size: r.size,
        equipment: r.equipment,
        months,
        total: months.reduce((s, n) => s + n, 0),
      };
    });

    return {
      readinessRows,
      detailRows,
      consumptionMatrix,
      receiveMatrix,
      grandOutMonths,
      grandOutTotal: grandOutMonths.reduce((s, n) => s + n, 0),
      grandInMonths,
      grandInTotal: grandInMonths.reduce((s, n) => s + n, 0),
    };
  }, [appState.masterParts, appState.tyreConfig, appState.giTransactions, appState.grTransactions, appState.sohSyncDate, invHub]);
}

function StatusBadge({ status }: { status: 'SAFE' | 'SHORT' | 'CRITICAL' }) {
  if (status === 'SAFE') {
    return (
      <span className="inline-block px-2 py-0.5 rounded bg-emerald-100 border border-emerald-300 text-emerald-800 font-black text-[10px]">
        SAFE
      </span>
    );
  }
  if (status === 'SHORT') {
    return (
      <span className="inline-block px-2 py-0.5 rounded bg-amber-100 border border-amber-300 text-amber-800 font-black text-[10px]">
        SHORT
      </span>
    );
  }
  return (
    <span className="inline-block px-2 py-0.5 rounded bg-rose-100 border border-rose-300 text-rose-800 font-black text-[10px]">
      CRITICAL
    </span>
  );
}

interface TyreReadinessOverviewCardProps {
  appState: AppState;
  invHub: InventoryMatrixRow[];
  onOpenTyreTab: () => void;
}

export const TyreReadinessOverviewCard: React.FC<TyreReadinessOverviewCardProps> = ({
  appState,
  invHub,
  onOpenTyreTab,
}) => {
  const data = useTyreAnalytics(appState, invHub);
  const safeCount = data.readinessRows.filter((r) => r.status === 'SAFE').length;
  const shortCount = data.readinessRows.filter((r) => r.status === 'SHORT').length;
  const critCount = data.readinessRows.filter((r) => r.status === 'CRITICAL').length;
  const totalSoh = data.readinessRows.reduce((s, r) => s + r.soh, 0);

  return (
    <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div>
          <div className="flex items-center gap-2">
            <CircleDot className="w-4 h-4 text-[#0b6bcb]" />
            <h3 className="text-sm font-extrabold text-slate-900">
              Monitoring Readiness Tyre
            </h3>
          </div>
          <p className="text-xs text-slate-500 mt-0.5">
            Total {totalSoh.toLocaleString('id-ID')} ban tersedia &bull;{' '}
            <strong className="text-emerald-700">{safeCount} SAFE</strong> &bull;{' '}
            <strong className="text-amber-700">{shortCount} SHORT</strong> &bull;{' '}
            <strong className="text-rose-700">{critCount} CRITICAL</strong>
          </p>
        </div>

        <button
          type="button"
          onClick={onOpenTyreTab}
          className="inline-flex items-center gap-1.5 min-h-[34px] px-3.5 rounded-lg bg-[#0f2d4a] hover:bg-[#0b6bcb] text-white font-bold text-xs transition"
        >
          <span>Buka Monitoring Tyre</span>
          <ArrowRight className="w-3.5 h-3.5" />
        </button>
      </div>

      <div className="overflow-x-auto border border-slate-200 rounded-lg">
        <table className="w-full border-collapse text-xs tabular-nums min-w-[680px]">
          <thead className="bg-[#0f2d4a] text-white">
            <tr>
              <th className="py-2 px-3 text-left font-bold">Tyre Size</th>
              <th className="py-2 px-3 text-left font-bold">Equipment</th>
              <th className="py-2 px-2.5 text-center font-bold">SOH</th>
              <th className="py-2 px-2.5 text-center font-bold">Plan Mntc</th>
              <th className="py-2 px-2.5 text-center font-bold">Min</th>
              <th className="py-2 px-2.5 text-center font-bold">Max</th>
              <th className="py-2 px-3 text-left font-bold w-40">Readiness</th>
              <th className="py-2 px-3 text-center font-bold">Status</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {data.readinessRows.map((r) => {
              const barPct = Math.min(100, Math.max(0, r.readinessPct));
              const barColor =
                r.status === 'SAFE'
                  ? 'bg-emerald-500'
                  : r.status === 'SHORT'
                    ? 'bg-amber-500'
                    : 'bg-rose-500';
              return (
                <tr key={r.size} className="hover:bg-slate-50">
                  <td className="py-2 px-3 font-mono font-bold text-slate-900 whitespace-nowrap">{r.size}</td>
                  <td className="py-2 px-3 text-slate-600">{r.equipment}</td>
                  <td className="py-2 px-2.5 text-center font-black text-slate-900">{r.soh}</td>
                  <td className="py-2 px-2.5 text-center text-slate-700">{r.planMntc}</td>
                  <td className="py-2 px-2.5 text-center text-slate-700">{r.min}</td>
                  <td className="py-2 px-2.5 text-center text-slate-700">{r.max}</td>
                  <td className="py-2 px-3">
                    <div className="flex items-center gap-2">
                      <div className="flex-1 h-2 bg-slate-200 rounded-full overflow-hidden">
                        <div className={`h-full rounded-full ${barColor}`} style={{ width: `${barPct}%` }} />
                      </div>
                      <span className="font-mono font-bold text-slate-800 w-10 text-right">{r.readinessPct}%</span>
                    </div>
                  </td>
                  <td className="py-2 px-3 text-center">
                    <StatusBadge status={r.status} />
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
};

interface TyreMonitoringTabProps {
  appState: AppState;
  invHub: InventoryMatrixRow[];
  isViewer: boolean;
  onSaveTyreConfig: (key: string, patch: TyreConfigItem) => void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

export const TyreMonitoringTab: React.FC<TyreMonitoringTabProps> = ({
  appState,
  invHub,
  isViewer,
  onSaveTyreConfig,
  showToast,
}) => {
  const [subView, setSubView] = useState<'READINESS' | 'STOCKTAKE' | 'MONTHLY'>('READINESS');
  const [search, setSearch] = useState('');
  const [editingKey, setEditingKey] = useState<string | null>(null);
  const [editPlan, setEditPlan] = useState('');
  const [editMin, setEditMin] = useState('');
  const [editMax, setEditMax] = useState('');
  const [editActual, setEditActual] = useState('');
  const [editTakeDate, setEditTakeDate] = useState('');

  const data = useTyreAnalytics(appState, invHub);
  const todayIso = new Date().toISOString().slice(0, 10);

  const filteredDetails = useMemo(() => {
    if (!search.trim()) return data.detailRows;
    return data.detailRows.filter((r) => matchesUniversalSearch(search, r));
  }, [data.detailRows, search]);

  const filteredReadiness = useMemo(() => {
    if (!search.trim()) return data.readinessRows;
    return data.readinessRows.filter((r) => matchesUniversalSearch(search, r));
  }, [data.readinessRows, search]);

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    const ws1 = XLSX.utils.json_to_sheet(
      data.readinessRows.map((r) => ({
        'TYRE SIZE': r.size,
        EQUIPMENT: r.equipment,
        'STOCK ON HAND': r.soh,
        'PLAN MNTC': r.planMntc,
        MIN: r.min,
        MAX: r.max,
        'READINESS %': `${r.readinessPct}%`,
        STATUS: r.status,
      }))
    );
    XLSX.utils.book_append_sheet(wb, ws1, 'Readiness Tyre');

    const ws2 = XLSX.utils.json_to_sheet(
      data.detailRows.map((r) => ({
        NO: r.no,
        'PART NUMBER': r.itemNumber,
        BRAND: r.brand,
        SIZE: r.size,
        EQUIPMENT: r.equipment,
        'START QTY': r.startQty,
        IN: r.inQty,
        OUT: r.outQty,
        'END QTY': r.endQty,
        'SOH SYSTEM': r.sohSystem,
        UOM: r.uom,
        'STOCK TAKE ACTUAL': r.stockTakeActual ?? '',
        'TGL STOCK TAKE': r.stockTakeDate,
        'DISCREPANCY (Act vs System)': r.discrepancy ?? '',
      }))
    );
    XLSX.utils.book_append_sheet(wb, ws2, 'Stock Take Tyre');

    const makeMonthSheet = (rows: TyreComputedData['consumptionMatrix']) =>
      rows.map((r) => {
        const obj: Record<string, string | number> = {
          'TYRE SIZE': r.size,
          EQUIPMENT: r.equipment,
        };
        MONTH_LABELS.forEach((m, i) => { obj[m] = r.months[i]; });
        obj.TOTAL = r.total;
        return obj;
      });

    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(makeMonthSheet(data.consumptionMatrix)), 'Consumption GI');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(makeMonthSheet(data.receiveMatrix)), 'Receive GR');

    XLSX.writeFile(wb, `Monitoring_Tyre_Site_GAG_${appState.sohSyncDate || todayIso}.xlsx`);
    showToast('File Excel Monitoring Tyre berhasil diunduh!', 'success');
  };

  return (
    <section className="space-y-4">
      {/* Header Toolbar */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          {([
            { id: 'READINESS', label: 'Readiness Tyre' },
            { id: 'STOCKTAKE', label: 'Stock Take & Discrepancy' },
            { id: 'MONTHLY', label: 'Consumption & Receive (Jan–Dec)' },
          ] as const).map((t) => (
            <button
              key={t.id}
              type="button"
              onClick={() => { setSubView(t.id); setEditingKey(null); }}
              className={`min-h-[36px] px-3.5 rounded-lg text-xs font-extrabold transition ${
                subView === t.id
                  ? 'bg-[#0f2d4a] text-white shadow-xs'
                  : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
              }`}
            >
              {t.label}
            </button>
          ))}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Cari ukuran, brand, part number, unit..."
              className="min-h-[36px] w-60 bg-slate-50 border border-slate-300 rounded-lg pl-8 pr-3 text-xs text-slate-900"
            />
          </div>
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

      {/* Sub-view 1: Readiness Tyre */}
      {subView === 'READINESS' && (
        <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3">
          <div className="flex items-center justify-between">
            <div>
              <h3 className="text-sm font-extrabold text-slate-900">Readiness Tyre per Ukuran &amp; Unit</h3>
              <p className="text-xs text-slate-500">
                Stock On Hand terhubung otomatis dari SOH HUBWH. Kolom Plan Maintenance, Min, dan Max dapat diedit sesuai kebutuhan fleet.
              </p>
            </div>
          </div>

          <div className="overflow-x-auto border border-slate-200 rounded-lg">
            <table className="w-full border-collapse text-xs tabular-nums min-w-[780px]">
              <thead className="bg-[#0f2d4a] text-white">
                <tr>
                  <th className="py-2.5 px-3 text-left font-bold">TYRE SIZE</th>
                  <th className="py-2.5 px-3 text-left font-bold">EQUIPMENT</th>
                  <th className="py-2.5 px-3 text-center font-bold">STOCK ON HAND</th>
                  <th className="py-2.5 px-3 text-center font-bold">PLAN MNTC</th>
                  <th className="py-2.5 px-3 text-center font-bold">MIN</th>
                  <th className="py-2.5 px-3 text-center font-bold">MAX</th>
                  <th className="py-2.5 px-3 text-left font-bold w-44">READINESS</th>
                  <th className="py-2.5 px-3 text-center font-bold">STATUS</th>
                  {!isViewer && <th className="py-2.5 px-3 text-center font-bold">AKSI</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredReadiness.map((r) => {
                  const rowKey = `SIZE:${r.size}`;
                  const isEdit = editingKey === rowKey;
                  const barPct = Math.min(100, Math.max(0, r.readinessPct));
                  const barColor =
                    r.status === 'SAFE' ? 'bg-emerald-500' : r.status === 'SHORT' ? 'bg-amber-500' : 'bg-rose-500';

                  return (
                    <tr key={r.size} className="hover:bg-slate-50">
                      <td className="py-2.5 px-3 font-mono font-bold text-slate-900 whitespace-nowrap">{r.size}</td>
                      <td className="py-2.5 px-3 text-slate-700">{r.equipment}</td>
                      <td className="py-2.5 px-3 text-center font-black text-slate-900">{r.soh}</td>
                      <td className="py-2.5 px-3 text-center">
                        {isEdit ? (
                          <input
                            type="number"
                            value={editPlan}
                            onChange={(e) => setEditPlan(e.target.value)}
                            className="w-16 border border-sky-400 rounded px-1.5 py-0.5 text-center font-bold text-xs"
                          />
                        ) : (
                          r.planMntc
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-center">
                        {isEdit ? (
                          <input
                            type="number"
                            value={editMin}
                            onChange={(e) => setEditMin(e.target.value)}
                            className="w-16 border border-sky-400 rounded px-1.5 py-0.5 text-center font-bold text-xs"
                          />
                        ) : (
                          r.min
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-center">
                        {isEdit ? (
                          <input
                            type="number"
                            value={editMax}
                            onChange={(e) => setEditMax(e.target.value)}
                            className="w-16 border border-sky-400 rounded px-1.5 py-0.5 text-center font-bold text-xs"
                          />
                        ) : (
                          r.max
                        )}
                      </td>
                      <td className="py-2.5 px-3">
                        <div className="flex items-center gap-2">
                          <div className="flex-1 h-2.5 bg-slate-200 rounded-full overflow-hidden">
                            <div className={`h-full rounded-full ${barColor}`} style={{ width: `${barPct}%` }} />
                          </div>
                          <span className="font-mono font-bold text-slate-900 w-11 text-right">{r.readinessPct}%</span>
                        </div>
                      </td>
                      <td className="py-2.5 px-3 text-center">
                        <StatusBadge status={r.status} />
                      </td>
                      {!isViewer && (
                        <td className="py-2.5 px-3 text-center">
                          {isEdit ? (
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => {
                                  onSaveTyreConfig(rowKey, {
                                    planMntc: Math.max(0, Number(editPlan) || 0),
                                    min: Math.max(0, Number(editMin) || 0),
                                    max: Math.max(0, Number(editMax) || 0),
                                    equipment: r.equipment,
                                    size: r.size,
                                  });
                                  setEditingKey(null);
                                  showToast(`Target Plan/Min/Max ${r.size} diperbarui.`, 'success');
                                }}
                                className="p-1 rounded bg-emerald-600 text-white hover:bg-emerald-500"
                                title="Simpan"
                              >
                                <Check className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingKey(null)}
                                className="p-1 rounded bg-slate-200 text-slate-700 hover:bg-slate-300"
                                title="Batal"
                              >
                                <X className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          ) : (
                            <button
                              type="button"
                              onClick={() => {
                                setEditingKey(rowKey);
                                setEditPlan(String(r.planMntc));
                                setEditMin(String(r.min));
                                setEditMax(String(r.max));
                              }}
                              className="inline-flex items-center gap-1 px-2 py-1 rounded bg-sky-50 hover:bg-[#0b6bcb] text-[#0b6bcb] hover:text-white font-bold text-[11px] transition"
                            >
                              <Edit3 className="w-3 h-3" />
                              Edit
                            </button>
                          )}
                        </td>
                      )}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Sub-view 2: Monitoring Stock Take & Discrepancy */}
      {subView === 'STOCKTAKE' && (
        <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3">
          <div>
            <h3 className="text-sm font-extrabold text-slate-900">Monitoring Stock Take Harian &amp; Discrepancy Tyre</h3>
            <p className="text-xs text-slate-500">
              Input hasil stock take fisik harian untuk membandingkan selisih (Discrepancy Actual vs System).
            </p>
          </div>

          <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-[580px]">
            <table className="w-full border-collapse text-xs tabular-nums whitespace-nowrap">
              <thead className="bg-[#0f2d4a] text-white sticky top-0 z-10">
                <tr>
                  <th className="py-2.5 px-2.5 text-center font-bold">NO</th>
                  <th className="py-2.5 px-3 text-left font-bold">PART NUMBER</th>
                  <th className="py-2.5 px-2.5 text-left font-bold">BRAND</th>
                  <th className="py-2.5 px-2.5 text-left font-bold">SIZE</th>
                  <th className="py-2.5 px-2.5 text-left font-bold">EQUIPMENT</th>
                  <th className="py-2.5 px-2 text-center font-bold">START</th>
                  <th className="py-2.5 px-2 text-center font-bold">IN</th>
                  <th className="py-2.5 px-2 text-center font-bold">OUT</th>
                  <th className="py-2.5 px-2 text-center font-bold">END QTY</th>
                  <th className="py-2.5 px-2 text-center font-bold bg-amber-600/80">SOH SYSTEM</th>
                  <th className="py-2.5 px-2 text-center font-bold">UOM</th>
                  <th className="py-2.5 px-3 text-center font-bold bg-sky-700">STOCK TAKE ACTUAL</th>
                  <th className="py-2.5 px-3 text-center font-bold bg-sky-700">TGL TAKE</th>
                  <th className="py-2.5 px-3 text-center font-bold">DISCREPANCY</th>
                  {!isViewer && <th className="py-2.5 px-2.5 text-center font-bold">AKSI</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredDetails.length === 0 ? (
                  <tr>
                    <td colSpan={isViewer ? 14 : 15} className="py-8 text-center text-slate-500">
                      Belum ada item Tyre terdeteksi pada Item Master. Pastikan deskripsi atau part number memuat kata &quot;TYRE&quot; atau ukuran ban (contoh: 12.00 R24).
                    </td>
                  </tr>
                ) : (
                  filteredDetails.map((r) => {
                    const rowKey = String(r.itemNumber || '').trim().toUpperCase();
                    const isEdit = editingKey === rowKey;
                    const discClass =
                      r.discrepancy === null
                        ? 'text-slate-400'
                        : r.discrepancy === 0
                          ? 'text-emerald-700 font-bold'
                          : r.discrepancy > 0
                            ? 'text-amber-700 font-black'
                            : 'text-rose-700 font-black';
                    return (
                      <tr key={rowKey} className="hover:bg-slate-50">
                        <td className="py-2 px-2.5 text-center text-slate-500">{r.no}</td>
                        <td className="py-2 px-3 font-mono font-bold text-[#0f2d4a]">{r.itemNumber}</td>
                        <td className="py-2 px-2.5 text-slate-700">{r.brand}</td>
                        <td className="py-2 px-2.5 font-mono font-semibold">{r.size}</td>
                        <td className="py-2 px-2.5 text-slate-600 max-w-[200px] truncate" title={r.equipment}>
                          {r.equipment}
                        </td>
                        <td className="py-2 px-2 text-center">{r.startQty}</td>
                        <td className="py-2 px-2 text-center text-emerald-700 font-semibold">{r.inQty}</td>
                        <td className="py-2 px-2 text-center text-rose-700 font-semibold">{r.outQty}</td>
                        <td className="py-2 px-2 text-center font-bold">{r.endQty}</td>
                        <td className="py-2 px-2 text-center font-black bg-amber-50 text-amber-900">{r.sohSystem}</td>
                        <td className="py-2 px-2 text-center">{r.uom}</td>
                        <td className="py-2 px-3 text-center bg-sky-50/60">
                          {isEdit ? (
                            <input
                              type="number"
                              value={editActual}
                              onChange={(e) => setEditActual(e.target.value)}
                              className="w-20 border border-sky-400 rounded px-1.5 py-0.5 text-center font-bold text-xs bg-white"
                            />
                          ) : r.stockTakeActual !== null ? (
                            <span className="font-black text-sky-900">{r.stockTakeActual}</span>
                          ) : (
                            <span className="text-slate-400">-</span>
                          )}
                        </td>
                        <td className="py-2 px-3 text-center bg-sky-50/60 font-mono text-[11px]">
                          {isEdit ? (
                            <input
                              type="date"
                              value={editTakeDate}
                              onChange={(e) => setEditTakeDate(e.target.value)}
                              className="border border-sky-400 rounded px-1.5 py-0.5 text-[11px] bg-white"
                            />
                          ) : (
                            r.stockTakeDate || '-'
                          )}
                        </td>
                        <td className={`py-2 px-3 text-center font-mono ${discClass}`}>
                          {r.discrepancy === null ? '-' : r.discrepancy > 0 ? `+${r.discrepancy}` : r.discrepancy}
                        </td>
                        {!isViewer && (
                          <td className="py-2 px-2.5 text-center">
                            {isEdit ? (
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => {
                                    onSaveTyreConfig(rowKey, {
                                      stockTakeActual: editActual === '' ? undefined : Number(editActual),
                                      stockTakeDate: editTakeDate || todayIso,
                                      size: r.size,
                                      equipment: r.equipment,
                                      brand: r.brand,
                                    });
                                    setEditingKey(null);
                                    showToast(`Stock take ${r.itemNumber} tersimpan.`, 'success');
                                  }}
                                  className="p-1 rounded bg-emerald-600 text-white hover:bg-emerald-500"
                                  title="Simpan"
                                >
                                  <Check className="w-3.5 h-3.5" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setEditingKey(null)}
                                  className="p-1 rounded bg-slate-200 text-slate-700"
                                  title="Batal"
                                >
                                  <X className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            ) : (
                              <button
                                type="button"
                                onClick={() => {
                                  setEditingKey(rowKey);
                                  setEditActual(r.stockTakeActual !== null ? String(r.stockTakeActual) : String(r.sohSystem));
                                  setEditTakeDate(r.stockTakeDate || todayIso);
                                }}
                                className="inline-flex items-center gap-1 px-2 py-1 rounded bg-sky-50 hover:bg-[#0b6bcb] text-[#0b6bcb] hover:text-white font-bold text-[11px] transition"
                              >
                                <Edit3 className="w-3 h-3" />
                                Input
                              </button>
                            )}
                          </td>
                        )}
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Sub-view 3: Consumption & Receive Jan-Dec */}
      {subView === 'MONTHLY' && (
        <div className="space-y-4">
          <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-2.5">
            <h3 className="text-sm font-extrabold text-slate-900">
              Monitoring Consumption Tyre (GI Jan–Dec {(appState.sohSyncDate || todayIso).slice(0, 4)})
            </h3>
            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full border-collapse text-xs tabular-nums min-w-[920px]">
                <thead className="bg-[#0f2d4a] text-white">
                  <tr>
                    <th className="py-2 px-3 text-left font-bold">TYRE SIZE</th>
                    <th className="py-2 px-3 text-left font-bold">EQUIPMENT</th>
                    {MONTH_LABELS.map((m) => (
                      <th key={m} className="py-2 px-1.5 text-center font-bold">{m}</th>
                    ))}
                    <th className="py-2 px-2.5 text-center font-extrabold bg-[#0b6bcb]">TOTAL</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {data.consumptionMatrix.map((r) => (
                    <tr key={r.size} className="hover:bg-slate-50">
                      <td className="py-2 px-3 font-mono font-bold whitespace-nowrap">{r.size}</td>
                      <td className="py-2 px-3 text-slate-600 text-[11px]">{r.equipment}</td>
                      {r.months.map((v, i) => (
                        <td key={i} className={`py-2 px-1.5 text-center ${v > 0 ? 'font-bold text-slate-900' : 'text-slate-300'}`}>
                          {v}
                        </td>
                      ))}
                      <td className="py-2 px-2.5 text-center font-black bg-sky-50 text-[#0f2d4a]">{r.total}</td>
                    </tr>
                  ))}
                </tbody>
                <tfoot className="bg-slate-100 font-extrabold">
                  <tr>
                    <td colSpan={2} className="py-2 px-3 text-right uppercase">Grand Total</td>
                    {data.grandOutMonths.map((v, i) => (
                      <td key={i} className="py-2 px-1.5 text-center">{v}</td>
                    ))}
                    <td className="py-2 px-2.5 text-center bg-sky-100 text-[#0f2d4a]">{data.grandOutTotal}</td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-2.5">
            <h3 className="text-sm font-extrabold text-slate-900">
              Monitoring Receive Tyre (GR Jan–Dec {(appState.sohSyncDate || todayIso).slice(0, 4)})
            </h3>
            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full border-collapse text-xs tabular-nums min-w-[920px]">
                <thead className="bg-[#0d9488] text-white">
                  <tr>
                    <th className="py-2 px-3 text-left font-bold">TYRE SIZE</th>
                    <th className="py-2 px-3 text-left font-bold">EQUIPMENT</th>
                    {MONTH_LABELS.map((m) => (
                      <th key={m} className="py-2 px-1.5 text-center font-bold">{m}</th>
                    ))}
                    <th className="py-2 px-2.5 text-center font-extrabold bg-[#0f766e]">TOTAL</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {data.receiveMatrix.map((r) => (
                    <tr key={r.size} className="hover:bg-slate-50">
                      <td className="py-2 px-3 font-mono font-bold whitespace-nowrap">{r.size}</td>
                      <td className="py-2 px-3 text-slate-600 text-[11px]">{r.equipment}</td>
                      {r.months.map((v, i) => (
                        <td key={i} className={`py-2 px-1.5 text-center ${v > 0 ? 'font-bold text-emerald-800' : 'text-slate-300'}`}>
                          {v}
                        </td>
                      ))}
                      <td className="py-2 px-2.5 text-center font-black bg-emerald-50 text-emerald-900">{r.total}</td>
                    </tr>
                  ))}
                </tbody>
                <tfoot className="bg-slate-100 font-extrabold">
                  <tr>
                    <td colSpan={2} className="py-2 px-3 text-right uppercase">Grand Total</td>
                    {data.grandInMonths.map((v, i) => (
                      <td key={i} className="py-2 px-1.5 text-center">{v}</td>
                    ))}
                    <td className="py-2 px-2.5 text-center bg-emerald-100 text-emerald-900">{data.grandInTotal}</td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>
        </div>
      )}
    </section>
  );
};
