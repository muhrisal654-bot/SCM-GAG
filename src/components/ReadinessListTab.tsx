import React, { useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import { Check, Download, Edit3, Search, Trash2, Upload, X } from 'lucide-react';
import type { AppState, InventoryMatrixRow, ReadinessItem } from '../types/warehouse';
import { computePRGRMetrics, isLubricantOrOilItem, matchesUniversalSearch } from '../data/defaults';

// EXACT 15 required headers (NO REORDER_POINT header!)
const READINESS_HEADERS = [
  'ITEM_NUMBER',
  'INVENTORY_ORGANIZATION_CODE',
  'INVENTORY_ORGANIZATION_NAME',
  'UNIT_OF_MEASURE',
  'CREATED_AT',
  'REMARKS',
  'SOH',
  'MIN',
  'MAX',
  'DESCRIPTION',
  'CIFD',
  'ON_ORDER',
  'WAIT_SRO',
  'WAIT_PO',
  'WAIT_SUPPLY',
] as const;

interface ReadinessListTabProps {
  appState: AppState;
  invHub: InventoryMatrixRow[];
  isViewer: boolean;
  onReplaceReadinessItems: (items: ReadinessItem[]) => void;
  onUpdateReadinessItem: (itemNumber: string, patch: Partial<ReadinessItem>) => void;
  onDeleteReadinessItem: (itemNumber: string) => void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

const PAGE_SIZE = 50;

export const ReadinessListTab: React.FC<ReadinessListTabProps> = ({
  appState,
  invHub,
  isViewer,
  onReplaceReadinessItems,
  onUpdateReadinessItem,
  onDeleteReadinessItem,
  showToast,
}) => {
  const [search, setSearch] = useState('');
  const [filterMode, setFilterMode] = useState<'ALL' | 'SRO' | 'SHORT' | 'SAFE'>('ALL');
  const [editingItem, setEditingItem] = useState<string | null>(null);
  const [editMin, setEditMin] = useState('');
  const [editMax, setEditMax] = useState('');
  const [editCifd, setEditCifd] = useState('');
  const [editRemarks, setEditRemarks] = useState('');
  const [page, setPage] = useState(1);
  const fileRef = useRef<HTMLInputElement | null>(null);

  const enrichedRows = useMemo(() => {
    const items = appState.readinessItems || [];

    // Strictly HUBWH only (never includes BACKLOG or GST01/Lubricant)
    const hubByItem = new Map<string, InventoryMatrixRow>();
    for (let i = 0; i < invHub.length; i++) {
      const r = invHub[i];
      if (isLubricantOrOilItem(r)) continue;
      hubByItem.set(String(r.itemNumber || '').trim().toUpperCase(), r);
    }

    const masterMap = new Map(
      appState.masterParts.map((p) => [String(p.itemNumber || '').trim().toUpperCase(), p])
    );

    // Live PR-GR open metrics connected to ON_ORDER, WAIT_PO, WAIT_SUPPLY
    const prgrMetrics = computePRGRMetrics(appState);
    const prStats = new Map<string, { onOrder: number; waitPo: number; waitSupply: number }>();
    for (let i = 0; i < prgrMetrics.length; i++) {
      const l = prgrMetrics[i];
      if (!l.isOpen) continue;
      const key = String(l.itemNumber || '').trim().toUpperCase();
      if (!key) continue;
      const prev = prStats.get(key) || { onOrder: 0, waitPo: 0, waitSupply: 0 };
      const openQty = Math.max(0, Number(l.realQtyOpen) || 0);
      const hasPo = Boolean(l.poNumber && String(l.poNumber).trim() !== '' && String(l.poNumber).trim() !== '-');
      if (hasPo) {
        prev.onOrder += openQty;
      } else {
        prev.waitPo += openQty;
      }
      prev.waitSupply += openQty;
      prStats.set(key, prev);
    }

    return items.map((it) => {
      const key = String(it.itemNumber || '').trim().toUpperCase();
      const hubRow = hubByItem.get(key);
      const masterPart = masterMap.get(key);
      const pr = prStats.get(key) || { onOrder: 0, waitPo: 0, waitSupply: 0 };

      const sohHubwh = Math.max(
        0,
        Number(hubRow?.sohFisik ?? masterPart?.oracleSoh ?? masterPart?.startHubwh) || 0
      );
      const minTarget = Math.max(0, Number(it.min) || 0);
      const maxTarget = Math.max(minTarget, Number(it.max) || 0);

      // SRO Calculation (from reference image_aba99537.png — NO REORDER_POINT column displayed!)
      // Stock position = SOH_HUBWH + WAIT_SUPPLY
      // If stockPosition <= minTarget -> WAIT_SRO = max(0, ceil(maxTarget - stockPosition)), else 0
      const stockPosition = sohHubwh + pr.waitSupply;
      const waitSro =
        minTarget > 0 && stockPosition <= minTarget
          ? Math.max(0, Math.ceil(maxTarget - stockPosition))
          : 0;

      return {
        itemNumber: it.itemNumber,
        orgCode: it.orgCode || 'C0013W1',
        orgName: it.orgName || 'SMA GAG SITE',
        uom: it.uom || masterPart?.uom || 'EA',
        createdAt: it.createdAt || new Date().toISOString().slice(0, 10),
        remarks: it.remarks || '',
        soh: sohHubwh,
        min: minTarget,
        max: maxTarget,
        description: it.description || masterPart?.description || '-',
        cifd: Number(it.cifd) || 0,
        onOrder: pr.onOrder,
        waitSro,
        waitPo: pr.waitPo,
        waitSupply: pr.waitSupply,
      };
    });
  }, [appState, invHub]);

  const filtered = useMemo(() => {
    return enrichedRows.filter((r) => {
      if (filterMode === 'SRO' && r.waitSro <= 0) return false;
      if (filterMode === 'SHORT' && r.soh >= r.min) return false;
      if (filterMode === 'SAFE' && r.soh < r.min) return false;
      if (search.trim() && !matchesUniversalSearch(search, r)) return false;
      return true;
    });
  }, [enrichedRows, filterMode, search]);

  const stats = useMemo(() => {
    let needSro = 0, shortSoh = 0, safeSoh = 0;
    enrichedRows.forEach((r) => {
      if (r.waitSro > 0) needSro++;
      if (r.soh < r.min) shortSoh++;
      else safeSoh++;
    });
    const totalHubSku = invHub.filter((r) => !isLubricantOrOilItem(r) && r.sohFisik > 0).length;
    return { total: enrichedRows.length, needSro, shortSoh, safeSoh, totalHubSku };
  }, [enrichedRows, invHub]);

  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  const curPage = Math.min(page, totalPages);
  const pageRows = filtered.slice((curPage - 1) * PAGE_SIZE, curPage * PAGE_SIZE);

  const handleDownloadTemplate = () => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([
      [...READINESS_HEADERS],
      ['100-001', 'C0013W1', 'SMA GAG SITE', 'EA', new Date().toISOString().slice(0, 10), 'CRITICAL', 0, 4, 8, 'CONTOH SPAREPART HUBWH', 0, 0, 0, 0, 0],
    ]);
    XLSX.utils.book_append_sheet(wb, ws, 'Readiness List');
    XLSX.writeFile(wb, 'Template_Readiness_Item_List_GAG.xlsx');
    showToast('Template Excel 15 kolom Readiness Item List berhasil diunduh.', 'success');
  };

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    const rows = filtered.map((r) => ({
      ITEM_NUMBER: r.itemNumber,
      INVENTORY_ORGANIZATION_CODE: r.orgCode,
      INVENTORY_ORGANIZATION_NAME: r.orgName,
      UNIT_OF_MEASURE: r.uom,
      CREATED_AT: r.createdAt,
      REMARKS: r.remarks,
      SOH: r.soh,
      MIN: r.min,
      MAX: r.max,
      DESCRIPTION: r.description,
      CIFD: r.cifd,
      ON_ORDER: r.onOrder,
      WAIT_SRO: r.waitSro,
      WAIT_PO: r.waitPo,
      WAIT_SUPPLY: r.waitSupply,
    }));
    const ws = XLSX.utils.json_to_sheet(rows, { header: [...READINESS_HEADERS] });
    XLSX.utils.book_append_sheet(wb, ws, 'Readiness List GAG');
    XLSX.writeFile(wb, `Readiness_Item_List_GAG_${appState.sohSyncDate || 'NOW'}.xlsx`);
    showToast('Export Excel Readiness Item List GAG (15 kolom) berhasil diunduh!', 'success');
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      if (file.size > 30 * 1024 * 1024) {
        showToast('Ukuran file Excel melebihi batas aman 30 MB.', 'error');
        return;
      }
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellFormula: false, cellStyles: false, cellHTML: false });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const json = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '' });
      const parsed: ReadinessItem[] = [];
      const seen = new Set<string>();
      json.forEach((row) => {
        const get = (k: string) => String(row[k] ?? row[k.toLowerCase()] ?? '').trim();
        const itemNumber = get('ITEM_NUMBER') || get('Item Number');
        if (!itemNumber) return;
        const key = itemNumber.toUpperCase();
        if (seen.has(key)) return;
        seen.add(key);
        parsed.push({
          itemNumber,
          orgCode: get('INVENTORY_ORGANIZATION_CODE') || 'C0013W1',
          orgName: get('INVENTORY_ORGANIZATION_NAME') || 'SMA GAG SITE',
          uom: get('UNIT_OF_MEASURE') || 'EA',
          createdAt: get('CREATED_AT') || new Date().toISOString().slice(0, 10),
          remarks: get('REMARKS'),
          min: Math.max(0, Number(row['MIN'] ?? row['min'] ?? 0) || 0),
          max: Math.max(0, Number(row['MAX'] ?? row['max'] ?? 0) || 0),
          description: get('DESCRIPTION'),
          cifd: Math.max(0, Number(row['CIFD'] ?? row['cifd'] ?? 0) || 0),
        });
      });
      if (parsed.length === 0) {
        showToast('Tidak ada baris ITEM_NUMBER valid di file Excel.', 'error');
        return;
      }
      onReplaceReadinessItems(parsed);
      showToast(`${parsed.length} item Readiness List berhasil diimport!`, 'success');
    } catch (err) {
      showToast(err instanceof Error ? `Gagal import Excel: ${err.message}` : 'Gagal membaca file Excel.', 'error');
    }
  };

  return (
    <section className="space-y-4">
      {/* KPI Comparison Strip (HUBWH Only) */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        <div className="bg-white border border-slate-200 rounded-xl p-3.5">
          <div className="text-[10px] font-bold uppercase text-slate-500">Readiness List vs SOH HUBWH</div>
          <div className="text-xl font-black text-slate-900 tabular-nums">
            {stats.total.toLocaleString('id-ID')} <span className="text-xs font-bold text-slate-400">/ {stats.totalHubSku.toLocaleString('id-ID')} SKU</span>
          </div>
          <div className="text-[11px] text-slate-500">Khusus HUBWH (tanpa BACKLOG/GST01)</div>
        </div>
        <div className="bg-white border border-emerald-200 rounded-xl p-3.5">
          <div className="text-[10px] font-bold uppercase text-emerald-700">Stok Aman (&ge; MIN)</div>
          <div className="text-xl font-black text-emerald-700 tabular-nums">{stats.safeSoh.toLocaleString('id-ID')}</div>
          <div className="text-[11px] text-slate-500">SOH HUBWH memenuhi batas MIN</div>
        </div>
        <div className="bg-white border border-amber-200 rounded-xl p-3.5">
          <div className="text-[10px] font-bold uppercase text-amber-700">Di Bawah MIN</div>
          <div className="text-xl font-black text-amber-700 tabular-nums">{stats.shortSoh.toLocaleString('id-ID')}</div>
          <div className="text-[11px] text-slate-500">Perlu pemantauan supply PR-GR</div>
        </div>
        <div className="bg-white border border-rose-200 rounded-xl p-3.5">
          <div className="text-[10px] font-bold uppercase text-rose-700">Perlu SRO (WAIT_SRO &gt; 0)</div>
          <div className="text-xl font-black text-rose-700 tabular-nums">{stats.needSro.toLocaleString('id-ID')}</div>
          <div className="text-[11px] text-slate-500">Berdasarkan SOH + WAIT_SUPPLY &le; MIN</div>
        </div>
      </div>

      {/* Toolbar */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => { setSearch(e.target.value); setPage(1); }}
              placeholder="Cari ITEM_NUMBER, DESCRIPTION, REMARKS..."
              className="min-h-[36px] w-64 bg-slate-50 border border-slate-300 rounded-lg pl-8 pr-3 text-xs"
            />
          </div>
          {([
            { id: 'ALL', label: 'Semua' },
            { id: 'SRO', label: 'Perlu SRO' },
            { id: 'SHORT', label: 'SOH < MIN' },
            { id: 'SAFE', label: 'SOH >= MIN' },
          ] as const).map((f) => (
            <button
              key={f.id}
              type="button"
              onClick={() => { setFilterMode(f.id); setPage(1); }}
              className={`min-h-[34px] px-3 rounded-lg text-[11px] font-extrabold transition ${
                filterMode === f.id
                  ? 'bg-[#0f2d4a] text-white'
                  : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
              }`}
            >
              {f.label}
            </button>
          ))}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleDownloadTemplate}
            className="inline-flex items-center gap-1.5 min-h-[36px] px-3 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-800 font-bold text-xs"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Template</span>
          </button>
          {!isViewer && (
            <>
              <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={handleImportFile} className="hidden" />
              <button
                type="button"
                onClick={() => fileRef.current?.click()}
                className="inline-flex items-center gap-1.5 min-h-[36px] px-3 rounded-lg bg-[#0b6bcb] hover:bg-[#0959a8] text-white font-extrabold text-xs"
              >
                <Upload className="w-3.5 h-3.5" />
                <span>Import Excel</span>
              </button>
            </>
          )}
          <button
            type="button"
            onClick={handleExportExcel}
            className="inline-flex items-center gap-1.5 min-h-[36px] px-3 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-xs"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Export Excel</span>
          </button>
        </div>
      </div>

      {/* Exact 15-Column Table (NO REORDER_POINT header!) */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3">
        <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-[580px]">
          <table className="w-full border-collapse text-xs tabular-nums whitespace-nowrap">
            <thead className="bg-[#0f2d4a] text-white sticky top-0 z-10">
              <tr>
                {READINESS_HEADERS.map((h) => (
                  <th
                    key={h}
                    className={`py-2.5 px-2.5 font-bold ${
                      h === 'SOH' || h === 'MIN' || h === 'MAX' || h === 'CIFD' || h === 'ON_ORDER' || h === 'WAIT_SRO' || h === 'WAIT_PO' || h === 'WAIT_SUPPLY'
                        ? 'text-center'
                        : 'text-left'
                    } ${h === 'WAIT_SRO' ? 'bg-rose-700' : ''}`}
                  >
                    {h}
                  </th>
                ))}
                {!isViewer && <th className="py-2.5 px-2.5 text-center font-bold">AKSI</th>}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {pageRows.length === 0 ? (
                <tr>
                  <td colSpan={isViewer ? 15 : 16} className="py-10 text-center text-slate-500">
                    Belum ada item pada Readiness Item List GAG. Gunakan tombol <strong>Import Excel</strong> atau tambahkan otomatis dari tab <strong>Material Movement</strong>.
                  </td>
                </tr>
              ) : (
                pageRows.map((r) => {
                  const isEdit = editingItem === r.itemNumber;
                  return (
                    <tr key={r.itemNumber} className="hover:bg-slate-50">
                      <td className="py-2 px-2.5 font-mono font-bold text-[#0f2d4a]">{r.itemNumber}</td>
                      <td className="py-2 px-2.5 font-mono">{r.orgCode}</td>
                      <td className="py-2 px-2.5">{r.orgName}</td>
                      <td className="py-2 px-2.5">{r.uom}</td>
                      <td className="py-2 px-2.5 font-mono text-slate-500">{r.createdAt}</td>
                      <td className="py-2 px-2.5">
                        {isEdit ? (
                          <input
                            type="text"
                            value={editRemarks}
                            onChange={(e) => setEditRemarks(e.target.value)}
                            className="w-32 border border-sky-400 rounded px-1.5 py-0.5 text-xs"
                          />
                        ) : (
                          r.remarks || '-'
                        )}
                      </td>
                      <td className={`py-2 px-2.5 text-center font-black ${r.soh < r.min ? 'text-rose-700' : 'text-emerald-700'}`}>
                        {r.soh}
                      </td>
                      <td className="py-2 px-2.5 text-center font-bold">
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
                      <td className="py-2 px-2.5 text-center font-bold">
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
                      <td className="py-2 px-2.5 max-w-[240px] truncate" title={r.description}>
                        {r.description}
                      </td>
                      <td className="py-2 px-2.5 text-center">
                        {isEdit ? (
                          <input
                            type="number"
                            value={editCifd}
                            onChange={(e) => setEditCifd(e.target.value)}
                            className="w-16 border border-sky-400 rounded px-1.5 py-0.5 text-center font-bold text-xs"
                          />
                        ) : (
                          r.cifd
                        )}
                      </td>
                      <td className="py-2 px-2.5 text-center font-mono text-sky-800">{r.onOrder}</td>
                      <td className={`py-2 px-2.5 text-center font-mono font-black ${r.waitSro > 0 ? 'bg-rose-50 text-rose-700' : 'text-slate-400'}`}>
                        {r.waitSro}
                      </td>
                      <td className="py-2 px-2.5 text-center font-mono text-amber-700">{r.waitPo}</td>
                      <td className="py-2 px-2.5 text-center font-mono font-bold text-slate-900">{r.waitSupply}</td>
                      {!isViewer && (
                        <td className="py-2 px-2.5 text-center">
                          {isEdit ? (
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => {
                                  onUpdateReadinessItem(r.itemNumber, {
                                    min: Math.max(0, Number(editMin) || 0),
                                    max: Math.max(0, Number(editMax) || 0),
                                    cifd: Math.max(0, Number(editCifd) || 0),
                                    remarks: editRemarks,
                                  });
                                  setEditingItem(null);
                                  showToast(`Readiness ${r.itemNumber} diperbarui.`, 'success');
                                }}
                                className="p-1 rounded bg-emerald-600 text-white hover:bg-emerald-500"
                                title="Simpan"
                              >
                                <Check className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingItem(null)}
                                className="p-1 rounded bg-slate-200 text-slate-700"
                                title="Batal"
                              >
                                <X className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          ) : (
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => {
                                  setEditingItem(r.itemNumber);
                                  setEditMin(String(r.min));
                                  setEditMax(String(r.max));
                                  setEditCifd(String(r.cifd));
                                  setEditRemarks(r.remarks);
                                }}
                                className="p-1 rounded bg-sky-50 hover:bg-[#0b6bcb] text-[#0b6bcb] hover:text-white transition"
                                title="Edit MIN/MAX/CIFD/Remarks"
                              >
                                <Edit3 className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => {
                                  onDeleteReadinessItem(r.itemNumber);
                                  showToast(`${r.itemNumber} dihapus dari Readiness List.`, 'info');
                                }}
                                className="p-1 rounded bg-rose-50 hover:bg-rose-600 text-rose-600 hover:text-white transition"
                                title="Hapus"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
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

        <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500">
          <span>
            Menampilkan {filtered.length === 0 ? 0 : (curPage - 1) * PAGE_SIZE + 1}–{Math.min(curPage * PAGE_SIZE, filtered.length)} dari{' '}
            <strong className="text-slate-900">{filtered.length.toLocaleString('id-ID')}</strong> item (Hal. {curPage}/{totalPages})
          </span>
          <div className="flex gap-1.5">
            <button
              type="button"
              disabled={curPage <= 1}
              onClick={() => setPage((p) => Math.max(1, p - 1))}
              className="px-3 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 disabled:opacity-40 font-bold text-slate-800"
            >
              &lsaquo; Prev
            </button>
            <button
              type="button"
              disabled={curPage >= totalPages}
              onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
              className="px-3 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 disabled:opacity-40 font-bold text-slate-800"
            >
              Next &rsaquo;
            </button>
          </div>
        </div>
      </div>
    </section>
  );
};
