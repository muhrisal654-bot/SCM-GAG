import React, { useMemo, useState } from 'react';
import {
  computeInventoryMatrix,
  formatCompactIDR,
  formatIDR,
  normSubinv,
} from '../data/defaults';
import type { AppState, UserAccount } from '../types/warehouse';
import { exportSpecificDataset } from '../utils/excel';
import { MultiSelectDropdown } from './MultiSelectDropdown';

interface LubricantOverviewTabProps {
  appState: AppState;
  currentUser: UserAccount | null;
  onQuickGI: () => void;
  onQuickGR: () => void;
  onNavigateImport: () => void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

export const LubricantOverviewTab: React.FC<LubricantOverviewTabProps> = ({
  appState,
  currentUser,
  onQuickGI,
  onQuickGR,
  onNavigateImport,
  showToast,
}) => {
  const isViewer = String(currentUser?.role || '').toUpperCase() === 'VIEWER';

  const [search, setSearch] = useState('');
  const [activeFilter, setActiveFilter] = useState<string[]>(['Y']);
  const [discFilter, setDiscFilter] = useState<string[]>([]);
  const [dateMode, setDateMode] = useState<'all' | 'single' | 'range'>('all');
  const [singleDate, setSingleDate] = useState('');
  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');
  const [viewMode, setViewMode] = useState<'SOH' | 'MOVEMENTS'>('SOH');

  const allLubMatrix = useMemo(
    () => computeInventoryMatrix(appState, 'GST01', true),
    [appState]
  );

  const matchesDate = (dateStr: string) => {
    if (dateMode === 'all') return true;
    if (dateMode === 'single') return !singleDate || dateStr === singleDate;
    if (startDate && dateStr < startDate) return false;
    if (endDate && dateStr > endDate) return false;
    return true;
  };

  const qLower = search.trim().toLowerCase();

  const filteredRows = useMemo(() => {
    return allLubMatrix.filter((r) => {
      if (activeFilter.length > 0 && !activeFilter.includes(r.activeFlag)) return false;
      if (discFilter.length > 0 && !discFilter.includes(r.discChek)) return false;
      if (qLower) {
        const hay = `${r.itemNumber} ${r.consPn} ${r.description} ${r.longDescription || ''} ${r.locator}`.toLowerCase();
        if (!hay.includes(qLower)) return false;
      }
      return true;
    });
  }, [allLubMatrix, activeFilter, discFilter, qLower]);

  const lubGR = useMemo(
    () =>
      appState.grTransactions.filter((g) => {
        if (g.status === 'VOID' || normSubinv(g.subinv) !== 'GST01') return false;
        if (!matchesDate(g.date)) return false;
        if (qLower) {
          const hay = `${g.itemNumber} ${g.description} ${g.poNumber} ${g.suratJalan}`.toLowerCase();
          if (!hay.includes(qLower)) return false;
        }
        return true;
      }),
    [appState.grTransactions, dateMode, singleDate, startDate, endDate, qLower]
  );

  const lubGI = useMemo(
    () =>
      appState.giTransactions.filter((g) => {
        if (g.status === 'VOID' || normSubinv(g.subinv) !== 'GST01') return false;
        if (!matchesDate(g.date)) return false;
        if (qLower) {
          const hay = `${g.itemNumber} ${g.description} ${g.docNumber} ${g.equipNumber || ''} ${g.employeeName}`.toLowerCase();
          if (!hay.includes(qLower)) return false;
        }
        return true;
      }),
    [appState.giTransactions, dateMode, singleDate, startDate, endDate, qLower]
  );

  const kpis = useMemo(() => {
    const activeTotal = allLubMatrix.filter((r) => r.activeFlag === 'Y').length;
    const inactiveTotal = allLubMatrix.length - activeTotal;
    const totalSku = filteredRows.length;
    const totalSohFisik = filteredRows.reduce((s, r) => s + r.sohFisik, 0);
    const totalSohOracle = filteredRows.reduce((s, r) => s + r.oracleSoh, 0);
    const totalStart = filteredRows.reduce((s, r) => s + r.startQty, 0);
    const totalValue = filteredRows.reduce((s, r) => s + r.stockValue, 0);
    const balCount = filteredRows.filter((r) => r.discChek === 'BALANCE').length;
    const plusCount = filteredRows.filter((r) => r.discChek === 'PLUS').length;
    const minusCount = filteredRows.filter((r) => r.discChek === 'MINUS').length;
    const healthPct = totalSku ? Math.round((balCount / totalSku) * 1000) / 10 : 0;
    const grQty = lubGR.reduce((s, g) => s + (Number(g.qty) || 0), 0);
    const giQty = lubGI.reduce((s, g) => s + (Number(g.qty) || 0), 0);
    const diffSoh = totalSohFisik - totalSohOracle;
    return {
      activeTotal,
      inactiveTotal,
      totalSku,
      totalSohFisik,
      totalSohOracle,
      totalStart,
      totalValue,
      balCount,
      plusCount,
      minusCount,
      healthPct,
      grQty,
      giQty,
      diffSoh,
    };
  }, [allLubMatrix, filteredRows, lubGR, lubGI]);

  const topOilConsumers = useMemo(() => {
    const eqMap: Record<
      string,
      { equip: string; model: string; dept: string; qty: number; tx: number; value: number }
    > = {};
    lubGI.forEach((g) => {
      const eqKey = (g.equipNumber || g.equipCode || 'GENERAL').trim().toUpperCase() || 'GENERAL';
      const eqMaster = appState.masterEquip.find(
        (e) => e.unitNo.toUpperCase() === eqKey || e.code.toUpperCase() === eqKey
      );
      const part = allLubMatrix.find(
        (p) => p.itemNumber.toUpperCase() === g.itemNumber.trim().toUpperCase()
      );
      const unitVal = part ? Number(part.unitValue) || 0 : 0;
      if (!eqMap[eqKey]) {
        eqMap[eqKey] = {
          equip: eqKey,
          model: eqMaster?.model || (eqKey === 'GENERAL' ? 'GENERAL / WORKSHOP' : 'HEAVY UNIT'),
          dept: g.dept || eqMaster?.dept || '-',
          qty: 0,
          tx: 0,
          value: 0,
        };
      }
      eqMap[eqKey].qty += Number(g.qty) || 0;
      eqMap[eqKey].tx += 1;
      eqMap[eqKey].value += (Number(g.qty) || 0) * unitVal;
    });
    return Object.values(eqMap).sort((a, b) => b.qty - a.qty || b.value - a.value);
  }, [lubGI, appState.masterEquip, allLubMatrix]);

  const topOilStockRows = useMemo(
    () =>
      [...filteredRows]
        .sort((a, b) => b.stockValue - a.stockValue || b.sohFisik - a.sohFisik)
        .slice(0, 8),
    [filteredRows]
  );

  const movements = useMemo(() => {
    const list = [
      ...lubGR.map((g) => ({
        id: g.id,
        date: g.date,
        type: 'GR' as const,
        doc: `${g.poNumber} / ${g.suratJalan}`,
        itemNumber: g.itemNumber,
        description: g.description,
        party: `${g.dept} · ${g.transportasi || '-'}`,
        qty: g.qty,
        uom: g.uom,
        pic: g.prosesBy,
      })),
      ...lubGI.map((g) => ({
        id: g.id,
        date: g.date,
        type: 'GI' as const,
        doc: g.docNumber,
        itemNumber: g.itemNumber,
        description: g.description,
        party: `${g.equipNumber || g.equipCode || '-'} · ${g.employeeName}`,
        qty: g.qty,
        uom: g.uom,
        pic: g.prosesBy,
      })),
    ];
    return list.sort((a, b) => b.date.localeCompare(a.date));
  }, [lubGR, lubGI]);

  return (
    <section className="space-y-4">
      {/* HEADER & ACTION STRIP */}
      <div className="bg-[#111827] border border-slate-800 rounded-2xl p-4 sm:p-5 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
        <div>
          <div className="text-[11px] font-bold uppercase tracking-wider text-amber-400">
            Subinventory GST01 &bull; Oil &amp; Lubricant Control
          </div>
          <h2 className="text-base sm:text-lg font-extrabold text-white mt-0.5">
            Overview Lubricant &amp; Stock Oil SOH (GST01)
          </h2>
          <p className="text-xs text-slate-400 mt-0.5">
            Khusus menghitung stok oli &amp; pelumas dengan kriteria subinventory <strong className="text-amber-300">GST01</strong>. Item stock reguler tetap terpisah pada <strong className="text-slate-200">HUBWH</strong> dan <strong className="text-slate-200">BACKLOG</strong>.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2 shrink-0">
          {!isViewer && (
            <>
              <button
                type="button"
                onClick={onQuickGI}
                className="min-h-[40px] px-3.5 py-2 rounded-xl bg-yellow-400 hover:bg-yellow-300 text-slate-950 font-extrabold text-xs transition whitespace-nowrap"
              >
                + Input GI Oil
              </button>
              <button
                type="button"
                onClick={onQuickGR}
                className="min-h-[40px] px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-xs transition whitespace-nowrap"
              >
                + Input GR Oil
              </button>
            </>
          )}
          <button
            type="button"
            onClick={() => {
              exportSpecificDataset('LUBRICANT', appState);
              showToast('Data Overview Lubricant (GST01) berhasil diunduh (.xlsx)!', 'success');
            }}
            className="min-h-[40px] px-3.5 py-2 rounded-xl bg-amber-500/20 hover:bg-amber-500/30 border border-amber-500/40 text-amber-300 font-extrabold text-xs transition whitespace-nowrap"
          >
            Export Lubricant (.xlsx)
          </button>
        </div>
      </div>

      {/* FILTER BAR */}
      <div className="bg-[#111827] border border-slate-800 rounded-2xl p-3.5 sm:p-4 space-y-3">
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-12 gap-2.5 items-end">
          <div className="lg:col-span-2">
            <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-wider mb-1">
              Filter Kriteria Subinv
            </label>
            <div className="w-full min-h-[40px] bg-[#0b1120] border border-amber-500/40 rounded-xl px-3 flex items-center text-xs font-extrabold text-amber-300">
              GST01 (Lubricant / Oil)
            </div>
          </div>

          <div className="lg:col-span-2">
            <MultiSelectDropdown
              label="Status Active"
              options={[
                { value: 'Y', label: `Active: Y (${kpis.activeTotal})` },
                { value: 'N', label: `Non-Active: N (${kpis.inactiveTotal})` },
              ]}
              selectedValues={activeFilter}
              onChange={setActiveFilter}
            />
          </div>

          <div className="lg:col-span-2">
            <MultiSelectDropdown
              label="Status DISC.CHEK"
              options={[
                { value: 'BALANCE', label: 'BALANCE' },
                { value: 'PLUS', label: 'PLUS (+)' },
                { value: 'MINUS', label: 'MINUS (-)' },
              ]}
              selectedValues={discFilter}
              onChange={setDiscFilter}
            />
          </div>

          <div className="lg:col-span-2">
            <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-wider mb-1">
              Mode Tanggal Mutasi
            </label>
            <select
              value={dateMode}
              onChange={(e) => setDateMode(e.target.value as 'all' | 'single' | 'range')}
              className="w-full min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-bold text-white"
            >
              <option value="all">Semua Tanggal</option>
              <option value="single">Tanggal Spesifik</option>
              <option value="range">Rentang Tanggal</option>
            </select>
          </div>

          <div className="lg:col-span-3">
            <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-wider mb-1">
              Cari Oil / Item Number / Locator
            </label>
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Contoh: SAE 15W-40, ISO VG 46, locator..."
              className="w-full min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-semibold text-white placeholder:text-slate-500 focus:outline-none focus:border-amber-400"
            />
          </div>

          <div className="lg:col-span-1 flex justify-end">
            <button
              type="button"
              onClick={() => {
                setSearch('');
                setActiveFilter(['Y']);
                setDiscFilter([]);
                setDateMode('all');
              }}
              className="w-full min-h-[40px] px-3 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-bold text-slate-200 transition"
            >
              Reset
            </button>
          </div>
        </div>

        {dateMode === 'single' && (
          <div className="flex flex-wrap items-center gap-3 pt-2 border-t border-slate-800/80">
            <span className="text-[11px] font-bold text-slate-400">Tanggal Mutasi Oil:</span>
            <input
              type="date"
              value={singleDate}
              onChange={(e) => setSingleDate(e.target.value)}
              className="min-h-[38px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-bold text-white"
            />
          </div>
        )}

        {dateMode === 'range' && (
          <div className="flex flex-wrap items-center gap-3 pt-2 border-t border-slate-800/80">
            <span className="text-[11px] font-bold text-slate-400">Rentang Tanggal:</span>
            <input
              type="date"
              value={startDate}
              onChange={(e) => setStartDate(e.target.value)}
              className="min-h-[38px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-bold text-white"
            />
            <span className="text-xs text-slate-500">s/d</span>
            <input
              type="date"
              value={endDate}
              onChange={(e) => setEndDate(e.target.value)}
              className="min-h-[38px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-bold text-white"
            />
          </div>
        )}
      </div>

      {/* 6 KPI CARDS FOR GST01 LUBRICANT */}
      <div className="grid grid-cols-2 md:grid-cols-3 xl:grid-cols-6 gap-3">
        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[11px] font-bold text-slate-400">SKU Oil GST01</span>
            <span className="text-[10px] font-mono font-bold text-amber-300">GST01</span>
          </div>
          <div className="text-xl sm:text-2xl font-black text-white mt-2 tabular-nums">
            {kpis.totalSku.toLocaleString('id-ID')}
          </div>
          <div className="text-[11px] text-slate-400 mt-1.5 truncate">
            {kpis.activeTotal} Aktif &bull; {kpis.inactiveTotal} Non-Active
          </div>
        </div>

        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[11px] font-bold text-slate-400">SOH Fisik Oil</span>
            <span className="text-[10px] font-mono font-bold text-yellow-300">FISIK</span>
          </div>
          <div className="text-xl sm:text-2xl font-black text-yellow-400 mt-2 tabular-nums">
            {kpis.totalSohFisik.toLocaleString('id-ID')}
          </div>
          <div className="text-[11px] text-slate-400 mt-1.5 truncate tabular-nums">
            Start Awal: {kpis.totalStart.toLocaleString('id-ID')}
          </div>
        </div>

        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[11px] font-bold text-slate-400">SOH Oracle GST01</span>
            <span className="text-[10px] font-mono font-bold text-sky-300">SYS</span>
          </div>
          <div className="text-xl sm:text-2xl font-black text-sky-300 mt-2 tabular-nums">
            {kpis.totalSohOracle.toLocaleString('id-ID')}
          </div>
          <div className="text-[11px] text-slate-400 mt-1.5 truncate tabular-nums">
            Selisih: {kpis.diffSoh > 0 ? `+${kpis.diffSoh}` : kpis.diffSoh}
          </div>
        </div>

        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[11px] font-bold text-slate-400">Nilai Stok Oil</span>
            <span className="text-[10px] font-mono font-bold text-emerald-400">IDR</span>
          </div>
          <div className="text-xl sm:text-2xl font-black text-emerald-400 mt-2 tabular-nums truncate">
            {formatCompactIDR(kpis.totalValue)}
          </div>
          <div className="text-[11px] text-slate-400 mt-1.5 truncate tabular-nums">
            {formatIDR(kpis.totalValue)}
          </div>
        </div>

        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[11px] font-bold text-slate-400">Mutasi Oil GST01</span>
            <span className="text-[10px] font-mono font-bold text-slate-300">IN/OUT</span>
          </div>
          <div className="text-xl sm:text-2xl font-black text-white mt-2 tabular-nums">
            {(lubGR.length + lubGI.length).toLocaleString('id-ID')}
          </div>
          <div className="text-[11px] text-slate-400 mt-1.5 truncate tabular-nums">
            GR +{kpis.grQty.toLocaleString('id-ID')} &bull; GI &minus;{kpis.giQty.toLocaleString('id-ID')}
          </div>
        </div>

        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[11px] font-bold text-slate-400">Akurasi Oil (IRA)</span>
            <span className="text-[10px] font-mono font-bold text-emerald-400">BAL</span>
          </div>
          <div className="text-xl sm:text-2xl font-black text-white mt-2 tabular-nums">
            {kpis.healthPct}%
          </div>
          <div className="text-[11px] text-slate-400 mt-1.5 truncate">
            {kpis.balCount} BAL &bull; {kpis.plusCount} PLUS &bull; {kpis.minusCount} MIN
          </div>
        </div>
      </div>

      {/* ANALYTICS ROW: TOP OIL STOCK & OIL USAGE BY UNIT */}
      {allLubMatrix.length > 0 && (
        <div className="grid grid-cols-1 xl:grid-cols-12 gap-4">
          <div className="xl:col-span-7 bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-3">
            <div className="flex items-center justify-between gap-2">
              <div>
                <h3 className="text-sm font-extrabold text-white">
                  Top Stok &amp; Nilai Oil / Lubricant (GST01)
                </h3>
                <p className="text-xs text-slate-400 mt-0.5">
                  Perbandingan SOH Fisik vs SOH Oracle GST01 berdasarkan valuasi tertinggi.
                </p>
              </div>
              <span className="text-xs font-mono font-bold text-amber-300 tabular-nums">
                Top {topOilStockRows.length} SKU
              </span>
            </div>

            <div className="space-y-2.5 pt-1">
              {topOilStockRows.map((row) => {
                const maxVal = Math.max(...topOilStockRows.map((r) => r.stockValue), 1);
                const widthPct = Math.max(4, Math.round((row.stockValue / maxVal) * 100));
                return (
                  <div key={row.itemNumber} className="space-y-1">
                    <div className="flex items-center justify-between gap-3 text-xs">
                      <div className="min-w-0 truncate">
                        <span className="font-mono font-bold text-amber-300">{row.itemNumber}</span>
                        <span className="text-slate-500 mx-1.5">/</span>
                        <span className="font-semibold text-slate-200">{row.description}</span>
                      </div>
                      <div className="font-mono text-right shrink-0 tabular-nums">
                        <span className="font-black text-white">{row.sohFisik}</span>
                        <span className="text-slate-400 ml-1">{row.uom}</span>
                        <span className="text-slate-500 mx-1.5">|</span>
                        <span className="text-emerald-400 font-bold">{formatCompactIDR(row.stockValue)}</span>
                      </div>
                    </div>
                    <div className="h-1.5 w-full rounded-full bg-slate-800 overflow-hidden">
                      <div
                        className="h-full rounded-full bg-amber-400 transition-all duration-200"
                        style={{ width: `${widthPct}%` }}
                      />
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          <div className="xl:col-span-5 bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-3">
            <div className="flex items-center justify-between gap-2">
              <div>
                <h3 className="text-sm font-extrabold text-white">
                  Pemakaian Oil per Equipment (GI GST01)
                </h3>
                <p className="text-xs text-slate-400 mt-0.5">
                  Akumulasi Good Issued subinventory GST01 per unit alat berat.
                </p>
              </div>
              <span className="text-xs font-mono font-bold text-slate-300 tabular-nums">
                {topOilConsumers.length} Unit
              </span>
            </div>

            {topOilConsumers.length === 0 ? (
              <div className="py-10 text-center text-xs text-slate-500 border border-dashed border-slate-800 rounded-xl">
                Belum ada transaksi Good Issued (GI) untuk subinventory GST01 pada periode ini.
              </div>
            ) : (
              <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-64">
                <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                  <thead className="bg-slate-900 text-slate-400 sticky top-0">
                    <tr>
                      <th className="py-2 px-3">Unit / Equip</th>
                      <th className="py-2 px-2">Dept</th>
                      <th className="py-2 px-2 text-right">Tx</th>
                      <th className="py-2 px-3 text-right">Qty Keluar</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800">
                    {topOilConsumers.slice(0, 10).map((eq) => (
                      <tr key={eq.equip} className="hover:bg-slate-800/50">
                        <td className="py-2 px-3">
                          <div className="font-mono font-bold text-yellow-300">{eq.equip}</div>
                          <div className="text-[10px] text-slate-400">{eq.model}</div>
                        </td>
                        <td className="py-2 px-2 font-semibold text-slate-300">{eq.dept}</td>
                        <td className="py-2 px-2 text-right font-mono tabular-nums text-slate-300">{eq.tx}</td>
                        <td className="py-2 px-3 text-right font-mono font-black text-rose-400 tabular-nums">
                          -{eq.qty.toLocaleString('id-ID')}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>
      )}

      {/* MAIN DATA GRID: GST01 SOH MATRIX OR GST01 MOVEMENTS */}
      <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h3 className="text-sm sm:text-base font-extrabold text-white">
              {viewMode === 'SOH'
                ? 'Tabel Monitoring Stock Oil / Lubricant (Subinventory: GST01)'
                : 'Riwayat Transaksi Oil Masuk & Keluar (GR & GI GST01)'}
            </h3>
            <p className="text-xs text-slate-400 mt-0.5 tabular-nums">
              {viewMode === 'SOH'
                ? `Menampilkan ${filteredRows.length} item oil GST01 sesuai filter aktif.`
                : `Menampilkan ${movements.length} transaksi GR & GI untuk subinventory GST01.`}
            </p>
          </div>

          <div className="bg-[#0b1120] border border-slate-700 rounded-xl p-1 flex items-center gap-1 self-start sm:self-auto">
            <button
              type="button"
              onClick={() => setViewMode('SOH')}
              className={`px-3 py-1.5 rounded-lg text-xs font-extrabold transition whitespace-nowrap ${
                viewMode === 'SOH'
                  ? 'bg-amber-400 text-slate-950'
                  : 'text-slate-300 hover:text-white'
              }`}
            >
              Stok Oil GST01 ({filteredRows.length})
            </button>
            <button
              type="button"
              onClick={() => setViewMode('MOVEMENTS')}
              className={`px-3 py-1.5 rounded-lg text-xs font-extrabold transition whitespace-nowrap ${
                viewMode === 'MOVEMENTS'
                  ? 'bg-amber-400 text-slate-950'
                  : 'text-slate-300 hover:text-white'
              }`}
            >
              Mutasi GR / GI ({movements.length})
            </button>
          </div>
        </div>

        {allLubMatrix.length === 0 ? (
          <div className="py-12 px-4 text-center border border-dashed border-slate-800 rounded-xl space-y-3">
            <div className="text-sm font-extrabold text-white">
              Belum Ada Data Oil / Lubricant pada Subinventory GST01
            </div>
            <p className="text-xs text-slate-400 max-w-xl mx-auto">
              Upload file <strong className="text-amber-300">SOH SYSTEM (Oracle)</strong> atau <strong className="text-amber-300">Stock Awal Tahun</strong> yang memiliki kolom Subinventory <strong className="text-white">GST01</strong>, atau catat transaksi GR/GI dengan Subinventory <strong className="text-white">GST01</strong>. Data tersebut otomatis masuk ke halaman Overview Lubricant ini dan tidak mencemari stok HUBWH/BACKLOG.
            </p>
            <div className="flex flex-wrap justify-center gap-2 pt-1">
              <button
                type="button"
                onClick={onNavigateImport}
                className="min-h-[40px] px-4 py-2 rounded-xl bg-amber-400 hover:bg-amber-300 text-slate-950 font-extrabold text-xs transition"
              >
                Buka Form Import Excel SOH
              </button>
            </div>
          </div>
        ) : viewMode === 'SOH' ? (
          <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-[600px]">
            <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
              <thead className="bg-slate-900 text-slate-200 sticky top-0 z-10">
                <tr>
                  <th className="py-2.5 px-3">Item Number</th>
                  <th className="py-2.5 px-3">CONS PN</th>
                  <th className="py-2.5 px-3">Description (Oil / Lubricant)</th>
                  <th className="py-2.5 px-2 text-center">Active</th>
                  <th className="py-2.5 px-2">Subinv</th>
                  <th className="py-2.5 px-3">Locator</th>
                  <th className="py-2.5 px-2">UoM</th>
                  <th className="py-2.5 px-2 text-right">Start</th>
                  <th className="py-2.5 px-2 text-right text-emerald-400">IN (GR)</th>
                  <th className="py-2.5 px-2 text-right text-rose-400">OUT (GI)</th>
                  <th className="py-2.5 px-3 text-right text-yellow-300">SOH Fisik</th>
                  <th className="py-2.5 px-3 text-right text-sky-300">SOH Oracle GST01</th>
                  <th className="py-2.5 px-2 text-right">DISC</th>
                  <th className="py-2.5 px-2 text-center">Status</th>
                  <th className="py-2.5 px-3 text-right">Unit Value</th>
                  <th className="py-2.5 px-3 text-right">Stock Value</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-800 tabular-nums">
                {filteredRows.length === 0 ? (
                  <tr>
                    <td colSpan={16} className="py-8 text-center text-slate-500">
                      Tidak ada item oil GST01 yang cocok dengan filter pencarian saat ini.
                    </td>
                  </tr>
                ) : (
                  filteredRows.map((r) => (
                    <tr
                      key={r.itemNumber}
                      className={`hover:bg-slate-800/60 ${r.activeFlag === 'N' ? 'opacity-70 bg-rose-950/15' : ''}`}
                    >
                      <td className="py-2 px-3 font-mono font-bold text-white">{r.itemNumber}</td>
                      <td className="py-2 px-3 font-mono text-yellow-300">{r.consPn}</td>
                      <td className="py-2 px-3 text-slate-200">{r.description}</td>
                      <td className="py-2 px-2 text-center">
                        <span
                          className={`px-2 py-0.5 rounded font-mono font-black text-[11px] ${
                            r.activeFlag === 'Y'
                              ? 'bg-emerald-500/20 text-emerald-300'
                              : 'bg-rose-500/20 text-rose-300'
                          }`}
                        >
                          {r.activeFlag}
                        </span>
                      </td>
                      <td className="py-2 px-2 font-mono font-bold text-amber-300">GST01</td>
                      <td className="py-2 px-3 font-mono text-slate-300">{r.locator}</td>
                      <td className="py-2 px-2 text-slate-300">{r.uom}</td>
                      <td className="py-2 px-2 text-right font-mono">{r.startQty.toLocaleString('id-ID')}</td>
                      <td className="py-2 px-2 text-right font-mono text-emerald-400">
                        {r.inQty > 0 ? `+${r.inQty.toLocaleString('id-ID')}` : '0'}
                      </td>
                      <td className="py-2 px-2 text-right font-mono text-rose-400">
                        {r.outQty > 0 ? `-${r.outQty.toLocaleString('id-ID')}` : '0'}
                      </td>
                      <td className="py-2 px-3 text-right font-mono font-black text-yellow-300">
                        {r.sohFisik.toLocaleString('id-ID')}
                      </td>
                      <td className="py-2 px-3 text-right font-mono font-bold text-sky-300">
                        {r.oracleSoh.toLocaleString('id-ID')}
                      </td>
                      <td className="py-2 px-2 text-right font-mono font-bold">
                        {r.discSoh > 0 ? `+${r.discSoh}` : r.discSoh}
                      </td>
                      <td className="py-2 px-2 text-center">
                        <span
                          className={`px-2 py-0.5 rounded font-bold text-[10px] ${
                            r.discChek === 'BALANCE'
                              ? 'bg-emerald-500/20 text-emerald-300'
                              : r.discChek === 'PLUS'
                                ? 'bg-amber-500/20 text-amber-300'
                                : 'bg-rose-500/20 text-rose-300'
                          }`}
                        >
                          {r.discChek}
                        </span>
                      </td>
                      <td className="py-2 px-3 text-right font-mono text-slate-300">
                        {formatIDR(r.unitValue)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono font-bold text-emerald-400">
                        {formatIDR(r.stockValue)}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        ) : (
          <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-[550px]">
            <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
              <thead className="bg-slate-900 text-slate-200 sticky top-0 z-10">
                <tr>
                  <th className="py-2.5 px-3">Tanggal</th>
                  <th className="py-2.5 px-2 text-center">Tipe</th>
                  <th className="py-2.5 px-2">Subinv</th>
                  <th className="py-2.5 px-3">No. Dokumen / PO</th>
                  <th className="py-2.5 px-3">Item Number</th>
                  <th className="py-2.5 px-3">Description</th>
                  <th className="py-2.5 px-3">Unit / Penerima / Ket</th>
                  <th className="py-2.5 px-3 text-right">Qty</th>
                  <th className="py-2.5 px-3">PIC</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-800 tabular-nums">
                {movements.length === 0 ? (
                  <tr>
                    <td colSpan={9} className="py-8 text-center text-slate-500">
                      Belum ada mutasi GR atau GI untuk subinventory GST01.
                    </td>
                  </tr>
                ) : (
                  movements.map((m) => (
                    <tr key={m.id} className="hover:bg-slate-800/60">
                      <td className="py-2 px-3 font-mono text-slate-300">{m.date}</td>
                      <td className="py-2 px-2 text-center">
                        <span
                          className={`px-2 py-0.5 rounded font-black text-[10px] ${
                            m.type === 'GR'
                              ? 'bg-emerald-500/20 text-emerald-300'
                              : 'bg-rose-500/20 text-rose-300'
                          }`}
                        >
                          {m.type}
                        </span>
                      </td>
                      <td className="py-2 px-2 font-mono font-bold text-amber-300">GST01</td>
                      <td className="py-2 px-3 font-mono text-yellow-400">{m.doc}</td>
                      <td className="py-2 px-3 font-mono font-bold text-white">{m.itemNumber}</td>
                      <td className="py-2 px-3 text-slate-200">{m.description}</td>
                      <td className="py-2 px-3 text-slate-300">{m.party}</td>
                      <td
                        className={`py-2 px-3 text-right font-mono font-black ${
                          m.type === 'GR' ? 'text-emerald-400' : 'text-rose-400'
                        }`}
                      >
                        {m.type === 'GR' ? '+' : '-'}
                        {m.qty.toLocaleString('id-ID')} {m.uom}
                      </td>
                      <td className="py-2 px-3 text-slate-300">{m.pic}</td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </section>
  );
};
