import React, { useMemo } from 'react';
import { Activity, ShieldAlert } from 'lucide-react';
import type { AppState, InventoryMatrixRow } from '../types/warehouse';
import {
  formatCompactIDR,
  formatIDR,
  getMmBucket,
  getOcBucketFromAgingDays,
  getRankFromMmBucket,
  isLubricantOrOilItem,
  normSubinv,
  parseAnyDateToIso,
} from '../data/defaults';

interface HealthcareAgingCardProps {
  appState: AppState;
  invHub: InventoryMatrixRow[];
  invBac: InventoryMatrixRow[];
}

const RANK_ROWS: Array<{ rank: 'A' | 'B' | 'C' | 'D' | 'E' | 'F'; mmLabel: '11-12' | '8-10' | '6-7' | '4-5' | '1-3' | '0' }> = [
  { rank: 'A', mmLabel: '11-12' },
  { rank: 'B', mmLabel: '8-10' },
  { rank: 'C', mmLabel: '6-7' },
  { rank: 'D', mmLabel: '4-5' },
  { rank: 'E', mmLabel: '1-3' },
  { rank: 'F', mmLabel: '0' },
];

const OC_COLS: Array<{ key: 'OC1' | 'OC2' | 'OC3' | 'OC4' | 'OC5'; label: string; range: string }> = [
  { key: 'OC1', label: 'OC1', range: '1-3 Bulan' },
  { key: 'OC2', label: 'OC2', range: '4-6 Bulan' },
  { key: 'OC3', label: 'OC3', range: '7-9 Bulan' },
  { key: 'OC4', label: 'OC4', range: '10-12 Bulan' },
  { key: 'OC5', label: 'OC5', range: '> 12 Bulan' },
];

function getCellColorClass(rank: string, oc: string, value: number): string {
  if (rank === 'F' && oc === 'OC5') {
    return value > 0
      ? 'bg-rose-600 text-white font-black'
      : 'bg-rose-100 text-rose-800';
  }
  if (rank === 'A' || rank === 'B' || rank === 'C') {
    return value > 0
      ? 'bg-emerald-500/85 text-white font-bold'
      : 'bg-emerald-50 text-emerald-700/70';
  }
  // D, E, and F (OC1-OC4) -> Amber / Yellow zone
  return value > 0
    ? 'bg-amber-300/90 text-slate-900 font-bold'
    : 'bg-amber-50 text-amber-800/70';
}

export const HealthcareAgingCard: React.FC<HealthcareAgingCardProps> = ({
  appState,
  invHub,
  invBac,
}) => {
  const analysis = useMemo(() => {
    const refIso = appState.sohSyncDate && /^\d{4}-\d{2}-\d{2}$/.test(appState.sohSyncDate)
      ? appState.sohSyncDate
      : new Date().toISOString().slice(0, 10);
    const refMs = Date.parse(`${refIso}T00:00:00Z`);
    const cutoff12mMs = refMs - 365 * 86400000;

    // Distinct active GI months in last 12 months per item (used when master part MM is empty)
    const giMonthsByItem = new Map<string, Set<string>>();
    for (let i = 0; i < appState.giTransactions.length; i++) {
      const g = appState.giTransactions[i];
      if (g.status === 'VOID' || normSubinv(g.subinv) === 'GST01') continue;
      const iso = parseAnyDateToIso(g.date);
      if (!iso) continue;
      const ms = Date.parse(`${iso}T00:00:00Z`);
      if (Number.isNaN(ms) || ms < cutoff12mMs) continue;
      const key = String(g.itemNumber || '').trim().toUpperCase();
      if (!key) continue;
      let set = giMonthsByItem.get(key);
      if (!set) {
        set = new Set<string>();
        giMonthsByItem.set(key, set);
      }
      set.add(iso.slice(0, 7));
    }

    // Latest active GR date per item (fallback if part.lastGrDate is missing)
    const lastGrByItem = new Map<string, string>();
    for (let i = 0; i < appState.grTransactions.length; i++) {
      const g = appState.grTransactions[i];
      if (g.status === 'VOID' || normSubinv(g.subinv) === 'GST01') continue;
      const iso = parseAnyDateToIso(g.date);
      if (!iso) continue;
      const key = String(g.itemNumber || '').trim().toUpperCase();
      const prev = lastGrByItem.get(key);
      if (!prev || iso > prev) lastGrByItem.set(key, iso);
    }

    const masterMap = new Map(
      appState.masterParts.map((p) => [String(p.itemNumber || '').trim().toUpperCase(), p])
    );

    // Combine HUBWH + BACKLOG (strictly exclude Lubricant & Oil GST01)
    const combinedVal = new Map<string, { val: number; row: InventoryMatrixRow }>();
    const pushRows = (rows: InventoryMatrixRow[]) => {
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        if (isLubricantOrOilItem(r)) continue;
        const key = String(r.itemNumber || '').trim().toUpperCase();
        if (!key) continue;
        const prev = combinedVal.get(key);
        const v = Math.max(0, Number(r.stockValue) || 0);
        if (prev) prev.val += v;
        else combinedVal.set(key, { val: v, row: r });
      }
    };
    pushRows(invHub);
    pushRows(invBac);

    const matrix: Record<string, Record<string, number>> = {};
    const countMatrix: Record<string, Record<string, number>> = {};
    RANK_ROWS.forEach((rr) => {
      matrix[rr.rank] = { OC1: 0, OC2: 0, OC3: 0, OC4: 0, OC5: 0 };
      countMatrix[rr.rank] = { OC1: 0, OC2: 0, OC3: 0, OC4: 0, OC5: 0 };
    });

    const colTotals: Record<string, number> = { OC1: 0, OC2: 0, OC3: 0, OC4: 0, OC5: 0 };
    let grandTotal = 0;
    let totalSku = 0;

    combinedVal.forEach(({ val, row }, key) => {
      if (val <= 0 && row.sohFisik <= 0) return;
      const p = masterMap.get(key);
      const rawMm =
        p?.mm !== undefined && String(p.mm).trim() !== ''
          ? p.mm
          : giMonthsByItem.get(key)?.size || 0;
      const mmBucket = getMmBucket(rawMm);
      const rank = getRankFromMmBucket(mmBucket);

      let agingDays = 0;
      const agingRaw = p?.agingLastGr;
      if (agingRaw !== undefined && agingRaw !== null && String(agingRaw).trim() !== '' && !Number.isNaN(Number(agingRaw))) {
        agingDays = Math.max(0, Number(agingRaw));
      } else {
        const lastGrIso = parseAnyDateToIso(p?.lastGrDate || lastGrByItem.get(key) || '');
        if (lastGrIso) {
          const grMs = Date.parse(`${lastGrIso}T00:00:00Z`);
          agingDays = Math.max(0, Math.round((refMs - grMs) / 86400000));
        } else {
          // If no GR history at all and dead movement -> > 12 months
          agingDays = mmBucket === '0' ? 400 : 120;
        }
      }

      const oc = getOcBucketFromAgingDays(agingDays);
      matrix[rank][oc] += val;
      countMatrix[rank][oc] += 1;
      colTotals[oc] += val;
      grandTotal += val;
      totalSku += 1;
    });

    const healthyVal =
      (matrix.A.OC1 + matrix.A.OC2 + matrix.A.OC3 + matrix.A.OC4 + matrix.A.OC5) +
      (matrix.B.OC1 + matrix.B.OC2 + matrix.B.OC3 + matrix.B.OC4 + matrix.B.OC5) +
      (matrix.C.OC1 + matrix.C.OC2 + matrix.C.OC3 + matrix.C.OC4 + matrix.C.OC5);
    const deadAgingRiskVal = matrix.F.OC5;
    const watchVal = Math.max(0, grandTotal - healthyVal - deadAgingRiskVal);

    return { matrix, countMatrix, colTotals, grandTotal, totalSku, healthyVal, watchVal, deadAgingRiskVal };
  }, [appState.masterParts, appState.giTransactions, appState.grTransactions, appState.sohSyncDate, invHub, invBac]);

  const pct = (v: number) => (analysis.grandTotal > 0 ? ((v / analysis.grandTotal) * 100).toFixed(1) : '0.0');

  return (
    <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div>
          <div className="flex items-center gap-2">
            <Activity className="w-4 h-4 text-[#0b6bcb]" />
            <h3 className="text-sm font-extrabold text-slate-900">
              Healthcare Calculated by Aging (RANK &times; MM &times; OC1–OC5)
            </h3>
          </div>
          <p className="text-xs text-slate-500 mt-0.5">
            Sumber SOH: <strong className="text-slate-700">SOH Oracle Aktif (HUBWH + BACKLOG) + GR/GI Harian</strong>, dikelompokkan berdasarkan <strong className="text-slate-700">MM</strong> dan umur stok (<strong className="text-slate-700">Aging Last GR</strong>). Tidak termasuk GST01 &amp; Fuel.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 text-[11px]">
          <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-800 font-bold">
            <span className="w-2.5 h-2.5 rounded-xs bg-emerald-500" />
            Sehat (A–C): {pct(analysis.healthyVal)}%
          </span>
          <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md bg-amber-50 border border-amber-200 text-amber-800 font-bold">
            <span className="w-2.5 h-2.5 rounded-xs bg-amber-400" />
            Waspada (D–E / F OC1–4): {pct(analysis.watchVal)}%
          </span>
          <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md bg-rose-50 border border-rose-200 text-rose-800 font-bold">
            <ShieldAlert className="w-3.5 h-3.5 text-rose-600" />
            Kritis Dead (F–OC5): {formatCompactIDR(analysis.deadAgingRiskVal)} ({pct(analysis.deadAgingRiskVal)}%)
          </span>
        </div>
      </div>

      <div className="overflow-x-auto border border-slate-300 rounded-lg">
        <table className="w-full border-collapse text-xs tabular-nums min-w-[780px]">
          <thead>
            <tr className="bg-[#0f2d4a] text-white">
              <th rowSpan={2} className="border border-slate-400/50 py-2 px-3 text-center font-extrabold w-16">
                RANK
              </th>
              <th rowSpan={2} className="border border-slate-400/50 py-2 px-3 text-center font-extrabold w-20">
                MM
              </th>
              <th colSpan={5} className="border border-slate-400/50 py-1.5 px-2 text-center font-extrabold tracking-wide">
                Sum of Value Total (Rp) — Kategori Aging (OC)
              </th>
              <th rowSpan={2} className="border border-slate-400/50 py-2 px-3 text-right font-extrabold bg-[#0b1f33]">
                Grand Total
              </th>
            </tr>
            <tr className="bg-[#163d61] text-white text-[11px]">
              {OC_COLS.map((c) => (
                <th key={c.key} className="border border-slate-400/50 py-1.5 px-2 text-center font-bold">
                  <div>{c.label}</div>
                  <div className="text-[10px] font-medium text-sky-200">{c.range}</div>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {RANK_ROWS.map((rr) => {
              const rowTotal = OC_COLS.reduce((s, c) => s + (analysis.matrix[rr.rank][c.key] || 0), 0);
              return (
                <tr key={rr.rank}>
                  <td className="border border-slate-300 py-2 px-3 text-center font-black bg-slate-100 text-slate-900">
                    {rr.rank}
                  </td>
                  <td className="border border-slate-300 py-2 px-3 text-center font-mono font-bold bg-slate-50 text-slate-700">
                    {rr.mmLabel}
                  </td>
                  {OC_COLS.map((c) => {
                    const val = analysis.matrix[rr.rank][c.key] || 0;
                    const cnt = analysis.countMatrix[rr.rank][c.key] || 0;
                    return (
                      <td
                        key={c.key}
                        title={`${rr.rank} (${rr.mmLabel}) × ${c.label} (${c.range}) — ${cnt} SKU · ${formatIDR(val)}`}
                        className={`border border-slate-300 py-2 px-2.5 text-right font-mono transition ${getCellColorClass(rr.rank, c.key, val)}`}
                      >
                        {val > 0 ? formatIDR(val).replace('Rp', 'Rp ') : '-'}
                      </td>
                    );
                  })}
                  <td className="border border-slate-300 py-2 px-3 text-right font-mono font-extrabold bg-slate-100 text-slate-900">
                    {rowTotal > 0 ? formatIDR(rowTotal).replace('Rp', 'Rp ') : '-'}
                  </td>
                </tr>
              );
            })}
          </tbody>
          <tfoot>
            <tr className="bg-[#0f2d4a]/10 font-extrabold text-slate-900">
              <td colSpan={2} className="border border-slate-300 py-2.5 px-3 text-center uppercase">
                Grand Total
              </td>
              {OC_COLS.map((c) => (
                <td key={c.key} className="border border-slate-300 py-2.5 px-2.5 text-right font-mono">
                  {analysis.colTotals[c.key] > 0 ? formatIDR(analysis.colTotals[c.key]).replace('Rp', 'Rp ') : '-'}
                </td>
              ))}
              <td className="border border-slate-300 py-2.5 px-3 text-right font-mono text-[#0f2d4a] bg-sky-100">
                {formatIDR(analysis.grandTotal).replace('Rp', 'Rp ')}
              </td>
            </tr>
          </tfoot>
        </table>
      </div>

      <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
        <span>
          Total dihitung: <strong className="text-slate-800">{analysis.totalSku.toLocaleString('id-ID')} SKU</strong> aktif (HUBWH &amp; BACKLOG).
        </span>
        <span className="font-mono text-[10px]">
          Rumus MM otomatis: =IFS(MM=&quot;&quot;;&quot;0&quot;;MM&gt;=11;&quot;11-12&quot;;MM&gt;=8;&quot;8-10&quot;;MM&gt;=6;&quot;6-7&quot;;MM&gt;=4;&quot;4-5&quot;;MM&gt;=1;&quot;1-3&quot;;TRUE;&quot;0&quot;)
        </span>
      </div>
    </div>
  );
};
