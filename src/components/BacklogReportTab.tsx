import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import type { AppState, PRGRItem } from '../types/warehouse';
import { computePRGRMetrics, formatDisplayDate, formatIDR, normSubinv } from '../data/defaults';
import { MultiSelectDropdown } from './MultiSelectDropdown';
import { executePrintDocument } from '../utils/printHelper';

interface BacklogReportTabProps {
  appState: AppState;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

type BacklogClass = 'BACKLOG' | 'HUBWH';

interface BacklogDisplayRow {
  id: string;
  source: 'PR-GR' | 'Direct GR';
  classification: BacklogClass;
  prioLabel: string;
  msrNumber: string;
  poNumber: string;
  suratJalan: string;
  itemNumber: string;
  description: string;
  dept: string;
  equip: string;
  qtyGr: number;
  qtyIssuedMatched: number;
  qtyUnissued: number;
  onHandQty: number;
  backlogOnHandQty: number;
  unitCost: number;
  backlogValue: number;
  grDate: string;
}

function classifyEquipAndPrio(
  rawEquip?: string,
  rawPrio?: string
): { classification: BacklogClass; equipNorm: string; prioLabel: string } {
  const equip = String(rawEquip || '').trim().toUpperCase();
  const isGeneralOrEmpty =
    equip === '' ||
    equip === '-' ||
    equip === 'GENERAL' ||
    equip === 'GENERAL GAG' ||
    equip.startsWith('GENERAL ');

  const prioNorm = String(rawPrio || '').trim().toUpperCase().replace(/^P/, '');
  const prioLabel = `P${prioNorm || '2'}`;
  const isP4 = prioNorm === '4';

  const classification: BacklogClass = !isGeneralOrEmpty && !isP4 ? 'BACKLOG' : 'HUBWH';
  return { classification, equipNorm: equip || 'GENERAL', prioLabel };
}

export const BacklogReportTab: React.FC<BacklogReportTabProps> = ({ appState, showToast }) => {
  const [selectedDepts, setSelectedDepts] = useState<string[]>([]);
  const [selectedClass, setSelectedClass] = useState<string[]>(['BACKLOG']);
  const [selectedSources, setSelectedSources] = useState<string[]>([]);
  const [selectedPriorities, setSelectedPriorities] = useState<string[]>([]);
  const [searchQuery, setSearchQuery] = useState('');

  const prgrMetrics = useMemo(
    () => computePRGRMetrics(appState),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [appState.prgrList, appState.grTransactions, appState.sohSyncDate]
  );

  const grReadyRows = useMemo<BacklogDisplayRow[]>(() => {
    const baselineEpoch = appState.sohBaselineEpoch;
    const hasOracleRows = Boolean(appState.sohSourceRowCount);

    // 1. Live On-Hand map per itemNumber (O(1) lookup)
    const onHandMap = new Map<
      string,
      { totalOnHand: number; backlogOnHand: number; unitValue: number }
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
      const baseTotal =
        hasOracleRows || hub > 0 || bac > 0 || gst > 0 ? hub + bac + gst + unk : startSum;

      const cur = onHandMap.get(key) || {
        totalOnHand: 0,
        backlogOnHand: 0,
        unitValue: Number(p.unitValue) || 0,
      };
      cur.totalOnHand += baseTotal;
      cur.backlogOnHand += bac;
      if (cur.unitValue <= 0 && (Number(p.unitValue) || 0) > 0) {
        cur.unitValue = Number(p.unitValue);
      }
      onHandMap.set(key, cur);
    });

    appState.grTransactions.forEach((g) => {
      if (g.status === 'VOID') return;
      if (baselineEpoch && (g.createdEpoch ?? 0) <= baselineEpoch) return;
      const key = String(g.itemNumber || '').trim().toUpperCase();
      if (!key) return;
      const qty = Number(g.qty) || 0;
      const cur = onHandMap.get(key) || { totalOnHand: 0, backlogOnHand: 0, unitValue: 0 };
      cur.totalOnHand += qty;
      if (normSubinv(g.subinv) === 'BACKLOG') {
        cur.backlogOnHand += qty;
      }
      if (cur.unitValue <= 0 && qty > 0 && (Number(g.price) || 0) > 0) {
        cur.unitValue = Number(g.price) / qty;
      }
      onHandMap.set(key, cur);
    });

    appState.giTransactions.forEach((g) => {
      if (g.status === 'VOID') return;
      if (baselineEpoch && (g.createdEpoch ?? 0) <= baselineEpoch) return;
      const key = String(g.itemNumber || '').trim().toUpperCase();
      if (!key) return;
      const qty = Number(g.qty) || 0;
      const cur = onHandMap.get(key) || { totalOnHand: 0, backlogOnHand: 0, unitValue: 0 };
      cur.totalOnHand -= qty;
      if (normSubinv(g.subinv) === 'BACKLOG') {
        cur.backlogOnHand -= qty;
      }
      onHandMap.set(key, cur);
    });

    // 2. GI Issued Quota Map (FIFO deduction per Item + Equipment / Subinv)
    const giEquipQuota = new Map<string, number>();
    const giBacklogQuota = new Map<string, number>();
    const giHubwhQuota = new Map<string, number>();

    appState.giTransactions.forEach((g) => {
      if (g.status === 'VOID') return;
      const itemKey = String(g.itemNumber || '').trim().toUpperCase();
      const qty = Number(g.qty) || 0;
      if (!itemKey || qty <= 0) return;

      const eq = String(g.equipNumber || g.equipCode || '').trim().toUpperCase();
      if (eq && eq !== '-' && eq !== 'GENERAL' && eq !== 'GENERAL GAG') {
        const k = `${itemKey}::${eq}`;
        giEquipQuota.set(k, (giEquipQuota.get(k) || 0) + qty);
      } else if (normSubinv(g.subinv) === 'BACKLOG') {
        giBacklogQuota.set(itemKey, (giBacklogQuota.get(itemKey) || 0) + qty);
      } else {
        giHubwhQuota.set(itemKey, (giHubwhQuota.get(itemKey) || 0) + qty);
      }
    });

    const consumeGiQuota = (
      itemKey: string,
      equipKey: string,
      classification: BacklogClass,
      qtyGr: number
    ): number => {
      let issued = 0;
      if (classification === 'BACKLOG') {
        const eqK = `${itemKey}::${equipKey}`;
        const availEq = giEquipQuota.get(eqK) || 0;
        if (availEq > 0) {
          const take = Math.min(qtyGr, availEq);
          issued += take;
          giEquipQuota.set(eqK, availEq - take);
        }
        if (issued < qtyGr) {
          const availBac = giBacklogQuota.get(itemKey) || 0;
          if (availBac > 0) {
            const take = Math.min(qtyGr - issued, availBac);
            issued += take;
            giBacklogQuota.set(itemKey, availBac - take);
          }
        }
      } else {
        const availHub = giHubwhQuota.get(itemKey) || 0;
        if (availHub > 0) {
          const take = Math.min(qtyGr, availHub);
          issued += take;
          giHubwhQuota.set(itemKey, availHub - take);
        }
      }
      return issued;
    };

    // Index PR-GR by PO::Item so manual GRs don't duplicate PR-GR rows
    const prgrByPoItem = new Set<string>();
    const prgrLookupByItemOrMsr = new Map<string, PRGRItem>();
    appState.prgrList.forEach((p) => {
      const poK = String(p.poNumber || '').trim().toUpperCase();
      const itemK = String(p.itemNumber || '').trim().toUpperCase();
      const msrK = String(p.msrNumber || '').trim().toUpperCase();
      if (poK && itemK) prgrByPoItem.add(`${poK}::${itemK}`);
      if (msrK && itemK) prgrLookupByItemOrMsr.set(`${msrK}::${itemK}`, p);
      if (itemK && !prgrLookupByItemOrMsr.has(itemK)) {
        prgrLookupByItemOrMsr.set(itemK, p);
      }
    });

    const rows: BacklogDisplayRow[] = [];

    // Source A: PR-GR rows that ALREADY GR, NOT YET issued, and still have On-Hand
    prgrMetrics.forEach((r) => {
      const { classification, equipNorm, prioLabel } = classifyEquipAndPrio(r.equip, r.priority);

      const qtyGr =
        r.receivedQty > 0
          ? r.receivedQty
          : r.hasReceipt
            ? Math.max(0, (Number(r.qtyPo) || 0) - (Number(r.cancelQty) || 0))
            : 0;
      if (qtyGr <= 0) return; // Belum GR

      const prgrIssuedStr = String(r.issuedDate || '').trim();
      if (prgrIssuedStr && prgrIssuedStr !== '-') return; // Sudah terissued di PR-GR

      const itemKey = String(r.itemNumber || '').trim().toUpperCase();
      if (!itemKey) return;

      const oh = onHandMap.get(itemKey);
      const onHandQty = Math.max(0, oh?.totalOnHand || 0);
      if (onHandQty <= 0) return; // On-hand habis / 0

      const issuedMatched = consumeGiQuota(itemKey, equipNorm, classification, qtyGr);
      const qtyUnissued = Math.max(0, qtyGr - issuedMatched);
      if (qtyUnissued <= 0) return; // Sudah habis terissued di GI

      const unitCost = Number(r.unitCost) || oh?.unitValue || 0;
      rows.push({
        id: `PRGR-${r._idx}`,
        source: 'PR-GR',
        classification,
        prioLabel,
        msrNumber: r.msrNumber || '-',
        poNumber: r.poNumber || '-',
        suratJalan: r.receiptNumber || '-',
        itemNumber: r.itemNumber,
        description: r.description,
        dept: r.dept || '-',
        equip: equipNorm,
        qtyGr,
        qtyIssuedMatched: issuedMatched,
        qtyUnissued,
        onHandQty,
        backlogOnHandQty: Math.max(0, oh?.backlogOnHand || 0),
        unitCost,
        backlogValue: qtyUnissued * unitCost,
        grDate: r.refReceiptDate || '',
      });
    });

    // Source B: Direct GR transactions (not already counted inside PR-GR)
    appState.grTransactions.forEach((gr) => {
      if (gr.status === 'VOID') return;
      const poK = String(gr.poNumber || '').trim().toUpperCase();
      const itemKey = String(gr.itemNumber || '').trim().toUpperCase();
      const msrK = String(gr.msrNumber || '').trim().toUpperCase();
      if (!itemKey) return;

      if (poK && poK !== '-' && prgrByPoItem.has(`${poK}::${itemKey}`)) return;

      const linkedPrgr =
        (msrK && prgrLookupByItemOrMsr.get(`${msrK}::${itemKey}`)) ||
        prgrLookupByItemOrMsr.get(itemKey);

      const rawEquip = gr.equipment || linkedPrgr?.equip || '';
      const rawPrio = gr.priority || linkedPrgr?.priority || 'P2';
      const { classification, equipNorm, prioLabel } = classifyEquipAndPrio(rawEquip, rawPrio);

      const qtyGr = Number(gr.qty) || 0;
      if (qtyGr <= 0) return;

      const oh = onHandMap.get(itemKey);
      const onHandQty = Math.max(0, oh?.totalOnHand || 0);
      if (onHandQty <= 0) return; // On-hand habis / 0

      const issuedMatched = consumeGiQuota(itemKey, equipNorm, classification, qtyGr);
      const qtyUnissued = Math.max(0, qtyGr - issuedMatched);
      if (qtyUnissued <= 0) return; // Sudah terissued

      const unitCost =
        qtyGr > 0 && (Number(gr.price) || 0) > 0
          ? Number(gr.price) / qtyGr
          : oh?.unitValue || Number(linkedPrgr?.unitCost) || 0;

      rows.push({
        id: `GR-${gr.id}`,
        source: 'Direct GR',
        classification,
        prioLabel,
        msrNumber: gr.msrNumber || '-',
        poNumber: gr.poNumber || '-',
        suratJalan: gr.receiptNumber || gr.suratJalan || '-',
        itemNumber: gr.itemNumber,
        description: gr.description,
        dept: gr.dept || linkedPrgr?.dept || '-',
        equip: equipNorm,
        qtyGr,
        qtyIssuedMatched: issuedMatched,
        qtyUnissued,
        onHandQty,
        backlogOnHandQty: Math.max(0, oh?.backlogOnHand || 0),
        unitCost,
        backlogValue: qtyUnissued * unitCost,
        grDate: gr.date || '',
      });
    });

    return rows.sort((a, b) => (b.grDate || '').localeCompare(a.grDate || ''));
  }, [
    prgrMetrics,
    appState.masterParts,
    appState.grTransactions,
    appState.giTransactions,
    appState.prgrList,
    appState.sohBaselineEpoch,
    appState.sohSourceRowCount,
  ]);

  const deptOptions = useMemo(() => {
    const set = new Set(grReadyRows.map((r) => r.dept).filter(Boolean));
    return Array.from(set).sort().map((d) => ({ value: d, label: d }));
  }, [grReadyRows]);

  const priorityOptions = useMemo(() => {
    const set = new Set(grReadyRows.map((r) => r.prioLabel));
    return Array.from(set).sort().map((p) => ({ value: p, label: p }));
  }, [grReadyRows]);

  const filteredRows = useMemo(() => {
    return grReadyRows.filter((r) => {
      if (selectedClass.length > 0 && !selectedClass.includes(r.classification)) return false;
      if (selectedDepts.length > 0 && !selectedDepts.includes(r.dept)) return false;
      if (selectedSources.length > 0 && !selectedSources.includes(r.source)) return false;
      if (selectedPriorities.length > 0 && !selectedPriorities.includes(r.prioLabel)) return false;
      if (searchQuery.trim()) {
        const q = searchQuery.trim().toUpperCase();
        const hay = `${r.classification} ${r.source} ${r.msrNumber} ${r.poNumber} ${r.suratJalan} ${r.itemNumber} ${r.description} ${r.equip} ${r.dept} ${r.prioLabel}`.toUpperCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [grReadyRows, selectedClass, selectedDepts, selectedSources, selectedPriorities, searchQuery]);

  const totalUnissuedQty = useMemo(
    () => filteredRows.reduce((s, r) => s + r.qtyUnissued, 0),
    [filteredRows]
  );

  const totalBacklogValue = useMemo(
    () => filteredRows.filter((r) => r.classification === 'BACKLOG').reduce((s, r) => s + (Number(r.backlogValue) || 0), 0),
    [filteredRows]
  );

  const totalHubwhValue = useMemo(
    () => filteredRows.filter((r) => r.classification === 'HUBWH').reduce((s, r) => s + (Number(r.backlogValue) || 0), 0),
    [filteredRows]
  );

  const handleExportExcel = () => {
    const rows = filteredRows.map((r, i) => ({
      NO: i + 1,
      KLASIFIKASI: r.classification,
      SUMBER: r.source,
      PRIORITY: r.prioLabel,
      'MSR NUMBER': r.msrNumber,
      'PO NUMBER': r.poNumber,
      'NO. RECEIPT / SJ': r.suratJalan,
      'TGL GR': formatDisplayDate(r.grDate),
      'ITEM NUMBER': r.itemNumber,
      DESCRIPTION: r.description,
      DEPT: r.dept,
      EQUIPMENT: r.equip,
      'QTY GR': r.qtyGr,
      'QTY ISSUED': r.qtyIssuedMatched,
      'QTY BELUM ISSUED': r.qtyUnissued,
      'ON-HAND (SOH)': r.onHandQty,
      'VALUE (IDR)': r.backlogValue,
    }));
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, 'BACKLOG_READY_TO_ISSUE');
    XLSX.writeFile(wb, `Monitoring_Report_Backlog_GAG_${appState.sohSyncDate || 'LATEST'}.xlsx`);
    showToast(`Berhasil mengunduh ${rows.length} baris Monitoring Report Backlog (.xlsx)!`, 'success');
  };

  const handlePrintReport = () => {
    executePrintDocument({
      targetSelector: '#printable-backlog-report',
      documentTitle: 'Monitoring Report Backlog (Sudah GR & Belum Terissued - Site GAG)',
    });
  };

  return (
    <div className="space-y-6">
      <div id="printable-backlog-report" className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-extrabold text-white">
              Monitoring Report Backlog (Sudah GR &amp; Belum Terissued — Ready On-Hand)
            </h2>
            <p className="text-xs text-slate-400 mt-0.5">
              Hanya menampilkan item <strong className="text-emerald-300">PR-GR / Direct GR</strong> yang{' '}
              <strong className="text-yellow-300">sudah GR</strong>,{' '}
              <strong className="text-rose-300">belum terissued</strong>, dan{' '}
              <strong className="text-sky-300">On-Hand (SOH) &gt; 0</strong>. Klasifikasi:{' '}
              <strong className="text-rose-300">BACKLOG</strong> (Equipment spesifik &ne; P4) &amp;{' '}
              <strong className="text-emerald-300">HUBWH</strong> (General / General GAG / P4).
            </p>
          </div>
          <div className="flex flex-wrap gap-2 no-print">
            <button
              type="button"
              onClick={handleExportExcel}
              className="min-h-[38px] px-3.5 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-xs shadow"
            >
              Download Report Excel
            </button>
            <button
              type="button"
              onClick={handlePrintReport}
              className="min-h-[38px] px-3.5 py-1.5 rounded-xl bg-yellow-400 hover:bg-yellow-300 text-slate-950 font-extrabold text-xs shadow"
            >
              Print / PDF Report
            </button>
          </div>
        </div>

        {/* Summary Cards */}
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
          <div className="bg-[#0b1120] border border-slate-800 rounded-xl p-4">
            <div className="text-xs text-slate-400 font-bold">Total Item Terfilter ({totalUnissuedQty.toLocaleString('id-ID')} Unit)</div>
            <div className="text-xl font-extrabold text-white font-mono mt-1">{filteredRows.length} Item</div>
          </div>
          <div className="bg-[#0b1120] border border-slate-800 rounded-xl p-4">
            <div className="text-xs text-slate-400 font-bold">Nilai BACKLOG (Sudah GR, Belum Issued)</div>
            <div className="text-xl font-extrabold text-rose-400 font-mono mt-1">{formatIDR(totalBacklogValue)}</div>
          </div>
          <div className="bg-[#0b1120] border border-slate-800 rounded-xl p-4">
            <div className="text-xs text-slate-400 font-bold">Nilai HUBWH (Sudah GR, Belum Issued)</div>
            <div className="text-xl font-extrabold text-emerald-400 font-mono mt-1">{formatIDR(totalHubwhValue)}</div>
          </div>
        </div>

        {/* Filters */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3 pt-2 no-print">
          <div>
            <MultiSelectDropdown
              label="Klasifikasi"
              options={[
                { value: 'HUBWH', label: 'HUBWH' },
                { value: 'BACKLOG', label: 'BACKLOG' },
              ]}
              selectedValues={selectedClass}
              onChange={setSelectedClass}
            />
          </div>
          <div>
            <MultiSelectDropdown
              label="Departemen"
              options={deptOptions}
              selectedValues={selectedDepts}
              onChange={setSelectedDepts}
            />
          </div>
          <div>
            <MultiSelectDropdown
              label="Sumber Data"
              options={[
                { value: 'PR-GR', label: 'Dari PR-GR' },
                { value: 'Direct GR', label: 'Dari Direct GR' },
              ]}
              selectedValues={selectedSources}
              onChange={setSelectedSources}
            />
          </div>
          <div>
            <MultiSelectDropdown
              label="Priority"
              options={priorityOptions}
              selectedValues={selectedPriorities}
              onChange={setSelectedPriorities}
            />
          </div>
          <div>
            <label className="block text-[11px] font-bold text-slate-400 mb-1">Cari Keyword</label>
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Cari MSR, PO, Item, Desc, Equip..."
              className="w-full min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs text-white"
            />
          </div>
        </div>

        {/* Table */}
        <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-[540px]">
          <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
            <thead className="bg-slate-900 text-slate-300 sticky top-0">
              <tr>
                <th className="py-2.5 px-3">No</th>
                <th className="py-2.5 px-3 text-center">Klasifikasi</th>
                <th className="py-2.5 px-3">Sumber</th>
                <th className="py-2.5 px-3">Tgl GR</th>
                <th className="py-2.5 px-3">MSR / Receipt</th>
                <th className="py-2.5 px-3">PO Number</th>
                <th className="py-2.5 px-3">Item Number</th>
                <th className="py-2.5 px-3">Description</th>
                <th className="py-2.5 px-2 text-center">Priority</th>
                <th className="py-2.5 px-3">Dept</th>
                <th className="py-2.5 px-3">Equipment</th>
                <th className="py-2.5 px-2 text-right">Qty GR</th>
                <th className="py-2.5 px-2 text-right">Belum Issued</th>
                <th className="py-2.5 px-2 text-right">On-Hand (SOH)</th>
                <th className="py-2.5 px-3 text-right">Value</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-800">
              {filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={15} className="py-8 text-center text-slate-500">
                    Tidak ada item yang sudah GR, belum terissued, dan masih memiliki stok On-Hand sesuai filter.
                  </td>
                </tr>
              ) : (
                filteredRows.slice(0, 500).map((r, i) => (
                  <tr key={r.id} className="hover:bg-slate-800/60">
                    <td className="py-2.5 px-3 text-slate-400">{i + 1}</td>
                    <td className="py-2.5 px-3 text-center">
                      <span
                        className={`px-2.5 py-0.5 rounded text-[10px] font-extrabold ${
                          r.classification === 'BACKLOG'
                            ? 'bg-rose-500/20 border border-rose-500/40 text-rose-300'
                            : 'bg-emerald-500/20 border border-emerald-500/40 text-emerald-300'
                        }`}
                      >
                        {r.classification}
                      </span>
                    </td>
                    <td className="py-2.5 px-3">
                      <span
                        className={`px-2 py-0.5 rounded text-[10px] font-extrabold ${
                          r.source === 'PR-GR'
                            ? 'bg-sky-500/20 border border-sky-500/40 text-sky-300'
                            : 'bg-emerald-500/20 border border-emerald-500/40 text-emerald-300'
                        }`}
                      >
                        {r.source}
                      </span>
                    </td>
                    <td className="py-2.5 px-3 font-mono text-slate-300">{formatDisplayDate(r.grDate)}</td>
                    <td className="py-2.5 px-3 font-mono font-bold text-white">
                      {r.msrNumber !== '-' ? r.msrNumber : r.suratJalan}
                    </td>
                    <td className="py-2.5 px-3 font-mono text-yellow-400">{r.poNumber}</td>
                    <td className="py-2.5 px-3 font-mono font-bold text-white">{r.itemNumber}</td>
                    <td className="py-2.5 px-3 text-slate-300 max-w-[240px] truncate">{r.description}</td>
                    <td className="py-2.5 px-2 text-center font-mono font-bold text-amber-300">{r.prioLabel}</td>
                    <td className="py-2.5 px-3 font-bold">{r.dept}</td>
                    <td className="py-2.5 px-3 font-mono font-bold text-sky-300">{r.equip}</td>
                    <td className="py-2.5 px-2 text-right font-mono text-slate-300">{r.qtyGr}</td>
                    <td className="py-2.5 px-2 text-right font-mono font-bold text-amber-300">{r.qtyUnissued}</td>
                    <td className="py-2.5 px-2 text-right font-mono font-bold text-emerald-400">{r.onHandQty}</td>
                    <td className="py-2.5 px-3 text-right font-mono">{formatIDR(r.backlogValue)}</td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
