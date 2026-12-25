import React, { useMemo, useRef, useState } from 'react';
import {
  BarChart3,
  ClipboardCheck,
  Download,
  FileSpreadsheet,
  Plus,
  Printer,
  Trash2,
  Upload,
} from 'lucide-react';
import type {
  AppState,
  LubeOwnership,
  LubeTransaction,
  LubricantModuleState,
  UserAccount,
} from '../types/warehouse';
import {
  computeInventoryMatrix,
  formatCompactIDR,
  formatIDR,
  isAdBlueItem,
  isFuelOrSolarItem,
  isLubricantOrOilItem,
  isPartGst01,
  matchesUniversalSearch,
  normSubinv,
  normalizeItemCode,
} from '../data/defaults';
import { exportSpecificDataset } from '../utils/excel';
import {
  DEFAULT_LUBE_STATE,
  LUBE_BRANDS,
  LUBE_CATEGORIES,
  buildStandardLubeTemplateSkus,
  computeLubeAnalytics,
  inferLubeBrand,
  inferLubeCategory,
} from '../utils/lubricantEngine';
import { computePartLubeOracleSoh } from '../utils/itemSync';
import { exportLubricantWorkbook, importLubricantWorkbook } from '../utils/lubricantExcel';
import { escapeHtml, printHtmlDocument } from '../utils/printHelper';

interface LubricantOverviewTabProps {
  appState: AppState;
  currentUser: UserAccount | null;
  isOnlineReady?: boolean;
  onQuickGI: () => void;
  onQuickGR: () => void;
  onNavigateImport: () => void;
  onUpdateLubricantData: (next: LubricantModuleState) => void;
  onRequestVoid?: (id: string) => void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

type LubeSubTab = 'DASHBOARD' | 'READINESS' | 'TRANSACTIONS' | 'SRP' | 'FORMS' | 'MONTHLY' | 'ORACLE_GST01';

export const LubricantOverviewTab: React.FC<LubricantOverviewTabProps> = ({
  appState,
  currentUser,
  isOnlineReady = true,
  onQuickGI,
  onQuickGR,
  onNavigateImport,
  onUpdateLubricantData,
  onRequestVoid,
  showToast,
}) => {
  const isViewer = String(currentUser?.role || '').toUpperCase() === 'VIEWER';
  const fileRef = useRef<HTMLInputElement | null>(null);

  const [subTab, setSubTab] = useState<LubeSubTab>('DASHBOARD');
  const [search, setSearch] = useState('');
  const [ownershipFilter, setOwnershipFilter] = useState<'ALL' | 'STOCK' | 'CSG'>('ALL');
  const [brandFilter, setBrandFilter] = useState<string>('ALL');
  const [txTypeFilter, setTxTypeFilter] = useState<'ALL' | 'IN' | 'OUT'>('ALL');
  const [reportStart, setReportStart] = useState('');
  const [reportEnd, setReportEnd] = useState('');
  const [sroFilter, setSroFilter] = useState('');

  // Quick IN/OUT transaction form state
  const [txType, setTxType] = useState<'IN' | 'OUT'>('IN');
  const [txDate, setTxDate] = useState(new Date().toISOString().slice(0, 10));
  const [txItemNo, setTxItemNo] = useState('');
  const [txCategory, setTxCategory] = useState<string>(LUBE_CATEGORIES[0]);
  const [txBrand, setTxBrand] = useState<string>('PERTAMINA');
  const [txOwnership, setTxOwnership] = useState<LubeOwnership>('STOCK');
  const [txQty, setTxQty] = useState('');
  const [txPrice, setTxPrice] = useState('');
  const [txSupplier, setTxSupplier] = useState('');
  const [txDo, setTxDo] = useState('');
  const [txSro, setTxSro] = useState('');
  const [txSrp, setTxSrp] = useState('');
  const [txPo, setTxPo] = useState('');
  const [txPr, setTxPr] = useState('');
  const [txRec, setTxRec] = useState('');
  const [txDept, setTxDept] = useState('MNTC');
  const [txEquip, setTxEquip] = useState('');
  const [txRemarks, setTxRemarks] = useState('');
  const [showTxForm, setShowTxForm] = useState(false);

  const lubeState: LubricantModuleState = useMemo(
    () => appState.lubricantData || DEFAULT_LUBE_STATE,
    [appState.lubricantData]
  );

  const analytics = useMemo(
    () => computeLubeAnalytics(lubeState, reportStart || undefined, reportEnd || undefined),
    [lubeState, reportStart, reportEnd]
  );

  // Authoritative Oracle SOH Lubricant comparison (HUBWH + GST01, excluding AdBlue 1720000Z7JL200 & Fuel Solar)
  const oracleLubeSyncSummary = useMemo(() => {
    const lubeParts = (appState.masterParts || []).filter(
      (p) =>
        !isAdBlueItem(p) &&
        !isFuelOrSolarItem(p) &&
        (isPartGst01(p, appState) || isLubricantOrOilItem(p))
    );
    const totalOracleDrum = Math.round(
      lubeParts.reduce((s, p) => s + computePartLubeOracleSoh(p), 0) * 100
    ) / 100;
    const activeOracleCount = lubeParts.filter((p) => computePartLubeOracleSoh(p) > 0).length;
    return { lubeParts, totalOracleDrum, activeOracleCount };
  }, [appState]);

  // Legacy Oracle GST01 matrix (strictly preserved for reconciliation)
  const oracleGst01 = useMemo(
    () => computeInventoryMatrix(appState, 'GST01', true),
    [appState]
  );
  const oracleGstGR = useMemo(
    () => appState.grTransactions.filter((g) => g.status !== 'VOID' && normSubinv(g.subinv) === 'GST01'),
    [appState.grTransactions]
  );
  const oracleGstGI = useMemo(
    () => appState.giTransactions.filter((g) => g.status !== 'VOID' && normSubinv(g.subinv) === 'GST01'),
    [appState.giTransactions]
  );

  const qLower = search.trim().toLowerCase();

  const filteredSkus = useMemo(() => {
    return analytics.skuRows.filter((s) => {
      if (ownershipFilter !== 'ALL' && s.ownership !== ownershipFilter) return false;
      if (brandFilter !== 'ALL' && s.brand.toUpperCase() !== brandFilter) return false;
      if (qLower && !matchesUniversalSearch(qLower, s)) return false;
      return true;
    });
  }, [analytics.skuRows, ownershipFilter, brandFilter, qLower]);

  const filteredTx = useMemo(() => {
    return (lubeState.transactions || [])
      .filter((t) => {
        if (t.status === 'VOID') return false;
        if (txTypeFilter !== 'ALL' && t.type !== txTypeFilter) return false;
        if (ownershipFilter !== 'ALL' && t.ownership !== ownershipFilter) return false;
        if (brandFilter !== 'ALL' && t.brand.toUpperCase() !== brandFilter) return false;
        if (reportStart && t.date < reportStart) return false;
        if (reportEnd && t.date > reportEnd) return false;
        if (qLower && !matchesUniversalSearch(qLower, t)) return false;
        return true;
      })
      .sort((a, b) => b.date.localeCompare(a.date));
  }, [lubeState.transactions, txTypeFilter, ownershipFilter, brandFilter, reportStart, reportEnd, qLower]);

  const csgTransactions = useMemo(() => {
    return (lubeState.transactions || []).filter((t) => {
      if (t.status === 'VOID' || t.ownership !== 'CSG') return false;
      if (sroFilter.trim() && !(t.sroNumber || '').toUpperCase().includes(sroFilter.trim().toUpperCase())) return false;
      return true;
    });
  }, [lubeState.transactions, sroFilter]);

  const handleImportExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    if (isViewer || !isOnlineReady) {
      showToast(isViewer ? 'Akun Viewer tidak dapat mengubah data.' : 'Cloud offline — upload dikunci.', 'error');
      return;
    }
    try {
      const { nextData, summary } = await importLubricantWorkbook(file, lubeState);
      onUpdateLubricantData(nextData);
      showToast(summary, 'success');
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Gagal membaca Excel Lubricant.', 'error');
    }
  };

  const handleInitStandardTemplate = () => {
    if (isViewer || !isOnlineReady) {
      showToast(isViewer ? 'Akun Viewer tidak dapat mengubah data.' : 'Cloud offline — simpan dikunci.', 'error');
      return;
    }
    onUpdateLubricantData({
      ...lubeState,
      skus: buildStandardLubeTemplateSkus(),
    });
    showToast('Struktur 10 kategori standar Fluid & Lube berhasil dimuat.', 'success');
  };

  const handleSyncOracleSohLube = () => {
    if (isViewer || !isOnlineReady) {
      showToast(isViewer ? 'Akun Viewer tidak dapat mengubah data.' : 'Cloud offline — sinkronisasi dikunci.', 'error');
      return;
    }
    const existingByItem = new Map(
      (lubeState.skus || [])
        .filter((s) => !isAdBlueItem({ itemNumber: s.itemNumber, description: s.description }))
        .map((s) => [normalizeItemCode(s.itemNumber), s])
    );
    const partByItem = new Map(
      oracleLubeSyncSummary.lubeParts.map((p) => [normalizeItemCode(p.itemNumber), p])
    );

    const syncedSkus = new Map(existingByItem);
    oracleLubeSyncSummary.lubeParts.forEach((p) => {
      const k = normalizeItemCode(p.itemNumber);
      const qty = computePartLubeOracleSoh(p);
      const prev = syncedSkus.get(k);
      if (prev) {
        syncedSkus.set(k, {
          ...prev,
          description: p.description || prev.description,
          category: prev.category || inferLubeCategory(p.description),
          brand: prev.brand || inferLubeBrand(p.description),
          openingDrum: qty,
          oracleSohQty: qty,
          lastPoPrice: Number(prev.lastPoPrice) > 0 ? Number(prev.lastPoPrice) : Number(p.unitValue) || 0,
        });
      } else if (qty > 0) {
        syncedSkus.set(k, {
          id: `LUBE-SYNC-${k}`,
          itemNumber: k,
          category: inferLubeCategory(p.description),
          brand: inferLubeBrand(p.description),
          description: p.description || k,
          ownership: 'STOCK',
          uom: p.uom || 'DRUM',
          openingDrum: qty,
          minDrum: 0,
          maxDrum: 0,
          planMonthlyDrum: 0,
          avgMonthlyDrum: 0,
          ltMonths: 1.0,
          ssMonths: 1.0,
          coMonths: 1.0,
          lastPoPrice: Number(p.unitValue) || 0,
          supplier: '',
          onOrderDrum: 0,
          oracleSohQty: qty,
          remarks: 'Sinkron SOH Oracle (HUBWH/GST01)',
        });
      }
    });

    // Zero out stale SKUs not found in Oracle active parts
    syncedSkus.forEach((sku, k) => {
      if (!partByItem.has(k)) {
        syncedSkus.set(k, { ...sku, openingDrum: 0, oracleSohQty: 0 });
      }
    });

    onUpdateLubricantData({
      ...lubeState,
      skus: Array.from(syncedSkus.values()).filter((s) => (Number(s.openingDrum) || 0) > 0 || (Number(s.minDrum) || 0) > 0 || partByItem.has(normalizeItemCode(s.itemNumber))),
      transactions: (lubeState.transactions || []).filter(
        (t) => !isAdBlueItem({ itemNumber: t.itemNumber, description: t.description })
      ),
    });
    showToast(
      `Berhasil menyinkronkan Lubricant ke SOH Oracle: ${oracleLubeSyncSummary.totalOracleDrum.toLocaleString('id-ID')} DRUM (${oracleLubeSyncSummary.activeOracleCount} SKU, AdBlue dikecualikan).`,
      'success'
    );
  };

  const handleAddTx = (e: React.FormEvent) => {
    e.preventDefault();
    if (isViewer || !isOnlineReady) {
      showToast(isViewer ? 'Akun Viewer tidak dapat mengubah data.' : 'Cloud offline — input dikunci.', 'error');
      return;
    }
    const qty = Number(txQty);
    if (!Number.isFinite(qty) || qty <= 0) {
      showToast('Qty Drum harus lebih besar dari 0.', 'error');
      return;
    }
    const price = Number(txPrice) || 0;
    const itemNo = (txItemNo.trim() || txCategory.slice(0, 10)).toUpperCase();
    if (isAdBlueItem({ itemNumber: itemNo, description: txCategory })) {
      showToast('Item ADBLUE (1720000Z7JL200) tidak termasuk kategori Lubricant. Gunakan modul Inventory HUBWH.', 'error');
      return;
    }

    if (txType === 'OUT') {
      const matchedSkuRow =
        analytics.skuRows.find((s) => s.itemNumber.toUpperCase() === itemNo) ||
        analytics.skuRows.find((s) => s.category.toUpperCase() === txCategory.toUpperCase());
      if (matchedSkuRow && qty > matchedSkuRow.closingDrum + 0.0001) {
        showToast(
          `Stok ${matchedSkuRow.category} (${matchedSkuRow.itemNumber}) tidak mencukupi! Diminta ${qty} DRUM, Closing SOH ${matchedSkuRow.closingDrum} DRUM.`,
          'error'
        );
        return;
      }
    }

    const newTx: LubeTransaction = {
      id: `LUBE-${txType}-${Date.now()}`,
      type: txType,
      date: txDate,
      period: txDate.slice(0, 7),
      itemNumber: itemNo,
      category: txCategory,
      brand: txBrand,
      description: txCategory,
      ownership: txOwnership,
      qtyDrum: qty,
      unitPrice: price,
      totalValue: qty * price,
      supplier: txSupplier.trim(),
      doNumber: txDo.trim(),
      sroNumber: txSro.trim(),
      srpNumber: txSrp.trim(),
      poNumber: txPo.trim(),
      prNumber: txPr.trim(),
      recNumber: txRec.trim(),
      department: txDept,
      equipment: txEquip.trim(),
      pic: currentUser?.name || currentUser?.username || 'ADMIN',
      remarks: txRemarks.trim(),
      status: 'ACTIVE',
    };

    const nextSkus = [...(lubeState.skus || [])];
    if (!nextSkus.some((s) => s.itemNumber.toUpperCase() === itemNo)) {
      nextSkus.push({
        id: `LUBE-SKU-${Date.now()}`,
        itemNumber: itemNo,
        category: txCategory,
        brand: txBrand,
        description: txCategory,
        ownership: txOwnership,
        uom: 'DRUM',
        openingDrum: 0,
        minDrum: 0,
        maxDrum: 0,
        planMonthlyDrum: 0,
        avgMonthlyDrum: 0,
        ltMonths: 1,
        ssMonths: 1,
        coMonths: 1,
        lastPoPrice: price,
        supplier: txSupplier.trim(),
        onOrderDrum: 0,
      });
    }

    onUpdateLubricantData({
      ...lubeState,
      skus: nextSkus,
      transactions: [newTx, ...(lubeState.transactions || [])],
    });
    setTxQty('');
    setTxDo('');
    setTxSro('');
    setTxSrp('');
    setTxPo('');
    setTxRemarks('');
    setShowTxForm(false);
    showToast(`Transaksi ${txType} ${qty} DRUM (${txOwnership}) berhasil dicatat.`, 'success');
  };

  const handleVoidTx = (id: string) => {
    if (isViewer || !isOnlineReady) {
      showToast('Cloud offline atau mode Viewer — VOID dikunci.', 'error');
      return;
    }
    if (onRequestVoid) {
      onRequestVoid(id);
      return;
    }
    onUpdateLubricantData({
      ...lubeState,
      transactions: (lubeState.transactions || []).map((t) =>
        t.id === id ? { ...t, status: 'VOID' as const } : t
      ),
    });
    showToast('Transaksi Lubricant di-VOID.', 'info');
  };

  const handleUpdateSkuField = (
    id: string,
    field: 'openingDrum' | 'minDrum' | 'maxDrum' | 'planMonthlyDrum' | 'avgMonthlyDrum' | 'ltMonths' | 'ssMonths' | 'coMonths' | 'lastPoPrice' | 'onOrderDrum',
    val: string
  ) => {
    if (isViewer || !isOnlineReady) return;
    const num = Math.max(0, Number(val) || 0);
    onUpdateLubricantData({
      ...lubeState,
      skus: (lubeState.skus || []).map((s) => (s.id === id ? { ...s, [field]: num } : s)),
    });
  };

  const handlePrintFormSrp = () => {
    const rowsHtml = analytics.skuRows
      .filter((s) => s.srpReqQty > 0 || s.effectiveMin > 0)
      .map(
        (s, i) => `
      <tr>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:center;">${i + 1}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;font-family:monospace;">${escapeHtml(s.itemNumber)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;">${escapeHtml(s.category)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:center;">${escapeHtml(s.brand)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:center;">${escapeHtml(s.ownership)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;">${escapeHtml(s.ltMonths)}/${escapeHtml(s.ssMonths)}/${escapeHtml(s.coMonths)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;">${escapeHtml(s.effectiveMin)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;">${escapeHtml(s.effectiveMax)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;font-weight:bold;">${escapeHtml(s.closingDrum)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;">${escapeHtml(s.serviceLevelPct)}%</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;font-weight:bold;color:#b91c1c;">${escapeHtml(s.srpReqQty)}</td>
      </tr>`
      )
      .join('');
    const sig = lubeState.signatories || DEFAULT_LUBE_STATE.signatories;
    printHtmlDocument(
      'Form SRP - Fluid & Lubricant (GST01)',
      `
      <div style="font-family:Arial,sans-serif;padding:16px;">
        <h2 style="margin:0;color:#0f2d4a;">FORM STOCK REPLENISHMENT PLANNING (SRP) — FLUID &amp; LUBRICANT</h2>
        <p style="margin:4px 0 12px;font-size:12px;color:#475569;">PT Samudera Mulia Abadi — Site GAG • Subinventory GST01 • Periode: ${escapeHtml(lubeState.reportPeriod)}</p>
        <table style="width:100%;border-collapse:collapse;font-size:11px;">
          <thead>
            <tr style="background:#0f2d4a;color:#fff;">
              <th style="border:1px solid #0f2d4a;padding:6px;">No</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Item No</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Kategori</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Brand</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Type</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">LT/SS/CO</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Min</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Max</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">SOH</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Svc Lvl</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Req. Qty</th>
            </tr>
          </thead>
          <tbody>${rowsHtml || '<tr><td colspan="11" style="padding:12px;text-align:center;">Tidak ada data</td></tr>'}</tbody>
        </table>
        <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-top:40px;text-align:center;font-size:11px;">
          <div><div>Prepared By</div><div style="margin-top:48px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.srpPreparedBy)}</div></div>
          <div><div>Checked By</div><div style="margin-top:48px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.srpCheckedBy)}</div></div>
          <div><div>Approved By</div><div style="margin-top:48px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.srpApprovedBy)}</div></div>
          <div><div>Acknowledged By</div><div style="margin-top:48px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.srpAckBy)}</div></div>
        </div>
      </div>`
    );
  };

  const handlePrintFormCsg = () => {
    const rowsHtml = csgTransactions
      .map(
        (t, i) => `
      <tr>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:center;">${i + 1}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;">${escapeHtml(t.date)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:center;font-weight:bold;">${escapeHtml(t.type)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;font-family:monospace;">${escapeHtml(t.sroNumber || '-')}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;font-family:monospace;">${escapeHtml(t.doNumber || '-')}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;">${escapeHtml(t.category)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;">${escapeHtml(t.brand)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;font-weight:bold;">${escapeHtml(t.qtyDrum)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;">${escapeHtml(formatIDR(t.totalValue))}</td>
      </tr>`
      )
      .join('');
    const sig = lubeState.signatories || DEFAULT_LUBE_STATE.signatories;
    printHtmlDocument(
      'Form Summary Transaksi Consignment (CSG)',
      `
      <div style="font-family:Arial,sans-serif;padding:16px;">
        <h2 style="margin:0;color:#0f2d4a;">FORM SUMMARY TRANSAKSI CONSIGNMENT (CSG) — FLUID &amp; LUBRICANT</h2>
        <p style="margin:4px 0 12px;font-size:12px;color:#475569;">PT Samudera Mulia Abadi — Site GAG • Subinventory GST01 ${sroFilter ? `• SRO: ${escapeHtml(sroFilter)}` : ''}</p>
        <table style="width:100%;border-collapse:collapse;font-size:11px;">
          <thead>
            <tr style="background:#0f2d4a;color:#fff;">
              <th style="border:1px solid #0f2d4a;padding:6px;">No</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Tanggal</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Tipe</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">No. SRO</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">No. DO</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Kategori</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Brand</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Qty (Drum)</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Total Nilai</th>
            </tr>
          </thead>
          <tbody>${rowsHtml || '<tr><td colspan="9" style="padding:12px;text-align:center;">Belum ada transaksi CSG</td></tr>'}</tbody>
        </table>
        <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-top:40px;text-align:center;font-size:11px;">
          <div><div>Prepared By</div><div style="margin-top:48px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.srpPreparedBy)}</div></div>
          <div><div>Checked By</div><div style="margin-top:48px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.srpCheckedBy)}</div></div>
          <div><div>Approved By</div><div style="margin-top:48px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.srpApprovedBy)}</div></div>
          <div><div>Acknowledged By</div><div style="margin-top:48px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.srpAckBy)}</div></div>
        </div>
      </div>`
    );
  };

  const handlePrintSummaryWeekly = () => {
    const rowsHtml = analytics.categoryRows
      .map(
        (c, i) => `
      <tr>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:center;">${i + 1}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;">${escapeHtml(c.category)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:center;">${escapeHtml(c.brands.join(', ') || '-')}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;">${escapeHtml(c.openingDrum)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;">${escapeHtml(c.inDrum)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;">${escapeHtml(c.outDrum)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;font-weight:bold;">${escapeHtml(c.closingDrum)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;">${escapeHtml(c.stockDrum)} / ${escapeHtml(c.csgDrum)}</td>
        <td style="border:1px solid #cbd5e1;padding:6px;text-align:right;">${escapeHtml(c.readinessPct)}%</td>
      </tr>`
      )
      .join('');
    const sig = lubeState.signatories || DEFAULT_LUBE_STATE.signatories;
    printHtmlDocument(
      'Summary Weekly Stock Opname - Fluid & Lube',
      `
      <div style="font-family:Arial,sans-serif;padding:16px;">
        <h2 style="margin:0;color:#0f2d4a;">SUMMARY WEEKLY STOCK OPNAME — FLUID &amp; LUBRICANT (GST01)</h2>
        <p style="margin:4px 0 12px;font-size:12px;color:#475569;">PT Samudera Mulia Abadi — Site GAG • Periode: ${escapeHtml(lubeState.reportPeriod)} • Dicetak: ${escapeHtml(new Date().toLocaleDateString('id-ID'))}</p>
        <table style="width:100%;border-collapse:collapse;font-size:11px;">
          <thead>
            <tr style="background:#0f2d4a;color:#fff;">
              <th style="border:1px solid #0f2d4a;padding:6px;">No</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Kategori</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Brand</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Opening</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">IN</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">OUT</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Closing</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Stock / CSG</th>
              <th style="border:1px solid #0f2d4a;padding:6px;">Readiness</th>
            </tr>
          </thead>
          <tbody>${rowsHtml || '<tr><td colspan="9" style="padding:12px;text-align:center;">Tidak ada data</td></tr>'}</tbody>
        </table>
        <div style="display:grid;grid-template-columns:repeat(6,1fr);gap:10px;margin-top:42px;text-align:center;font-size:10px;">
          <div><div>Dibuat Oleh</div><div style="margin-top:46px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.weeklyPreparedBy)}</div></div>
          <div><div>Diperiksa</div><div style="margin-top:46px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.weeklyCheckedBy)}</div></div>
          <div><div>Storekeeper</div><div style="margin-top:46px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.weeklyStoreBy)}</div></div>
          <div><div>SPV Logistik</div><div style="margin-top:46px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.weeklySpvBy)}</div></div>
          <div><div>Project Mgr</div><div style="margin-top:46px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.weeklyPmBy)}</div></div>
          <div><div>SCM Mgr HO</div><div style="margin-top:46px;font-weight:bold;border-top:1px solid #0f172a;padding-top:4px;">${escapeHtml(sig.weeklyScmHoBy)}</div></div>
        </div>
      </div>`
    );
  };

  return (
    <section className="space-y-4">
      {/* HEADER BAR */}
      <div className="bg-white border border-slate-200 rounded-lg p-4 sm:p-5 flex flex-col xl:flex-row xl:items-center justify-between gap-4">
        <div className="min-w-0">
          <div className="text-xs text-slate-500 flex items-center gap-2 flex-wrap">
            <span className="font-semibold text-amber-700">Subinventory GST01</span>
            <span aria-hidden="true">&middot;</span>
            <span>Monitoring Fluid &amp; Lube 2026</span>
            {lubeState.lastImportFile && (
              <>
                <span aria-hidden="true">&middot;</span>
                <span className="truncate">Import terakhir: {lubeState.lastImportFile}</span>
              </>
            )}
          </div>
          <h2 className="text-base sm:text-lg font-extrabold text-slate-900 mt-0.5">
            Fluid &amp; Lubricant Control Center (GST01)
          </h2>
          <p className="text-xs text-slate-500 mt-0.5">
            Terpisah dari Spare Part Overview (HUBWH &amp; BACKLOG). Mengikuti rumus Excel: STOCK vs CSG, Readiness, Plan vs Actual, SRP (LT/SS/CO), Summary Weekly &amp; Report Monthly.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={handleImportExcel} className="hidden" />
          {!isViewer && (
            <>
              <button
                type="button"
                onClick={() => fileRef.current?.click()}
                className="inline-flex items-center gap-1.5 min-h-[38px] px-3.5 rounded-lg bg-[#0f2d4a] hover:bg-[#163d61] text-white text-xs font-bold whitespace-nowrap transition"
              >
                <Upload className="w-3.5 h-3.5" />
                <span>Import Excel Lube</span>
              </button>
              <button
                type="button"
                onClick={() => { setShowTxForm(true); setSubTab('TRANSACTIONS'); }}
                className="inline-flex items-center gap-1.5 min-h-[38px] px-3.5 rounded-lg bg-[#0b6bcb] hover:bg-[#0959a8] text-white text-xs font-bold whitespace-nowrap transition"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Input IN / OUT</span>
              </button>
            </>
          )}
          <button
            type="button"
            onClick={() => {
              exportLubricantWorkbook(lubeState);
              showToast('Export Monitoring Fluid & Lube (.xlsx) berhasil.', 'success');
            }}
            className="inline-flex items-center gap-1.5 min-h-[38px] px-3.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold whitespace-nowrap transition"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Export Excel</span>
          </button>
        </div>
      </div>

      {/* SUB-TAB NAVIGATION */}
      <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg border border-slate-200">
        {([
          { id: 'DASHBOARD', label: 'Dashboard Daily' },
          { id: 'READINESS', label: 'SOH & Readiness' },
          { id: 'TRANSACTIONS', label: `IN / OUT (${filteredTx.length})` },
          { id: 'SRP', label: 'SRP & Req. Qty' },
          { id: 'FORMS', label: 'Form CSG & Weekly' },
          { id: 'MONTHLY', label: 'Report Monthly & 2027' },
          { id: 'ORACLE_GST01', label: `Oracle GST01 (${oracleGst01.length})` },
        ] as Array<{ id: LubeSubTab; label: string }>).map((t) => (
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

      {/* EMPTY STATE ON FIRST GO-LIVE */}
      {lubeState.skus.length === 0 && subTab !== 'ORACLE_GST01' && (
        <div className="bg-white border border-dashed border-slate-300 rounded-lg p-8 text-center space-y-3">
          <FileSpreadsheet className="w-8 h-8 text-slate-400 mx-auto" />
          <h3 className="text-sm font-extrabold text-slate-900">
            Data Monitoring Fluid &amp; Lube Belum Diisi
          </h3>
          <p className="text-xs text-slate-500 max-w-xl mx-auto">
            Upload langsung file Excel <strong>Monitoring Fluid &amp; Lube 2026</strong> (sheet <code>SOH &amp; READINESS</code>, <code>SRP</code>, <code>IN</code>, <code>OUT</code>), atau muat template 10 kategori standar untuk mulai input harian.
          </p>
          {!isViewer && (
            <div className="flex flex-wrap justify-center gap-2 pt-1">
              <button
                type="button"
                onClick={() => fileRef.current?.click()}
                className="min-h-[38px] px-4 rounded-lg bg-[#0f2d4a] hover:bg-[#163d61] text-white text-xs font-bold"
              >
                Import Workbook Excel
              </button>
              <button
                type="button"
                onClick={handleInitStandardTemplate}
                className="min-h-[38px] px-4 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-800 text-xs font-bold border border-slate-300"
              >
                Muat 10 Kategori Standar
              </button>
            </div>
          )}
        </div>
      )}

      {/* ORACLE SOH RECONCILIATION BANNER (HUBWH + GST01, EXCL. ADBLUE) */}
      {oracleLubeSyncSummary.totalOracleDrum > 0 &&
        Math.abs(oracleLubeSyncSummary.totalOracleDrum - analytics.totalSohDrum) > 0.01 && (
          <div className="bg-amber-50 border border-amber-300 rounded-lg px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="text-xs text-amber-950">
              <div className="font-extrabold">
                Selisih SOH Lubricant vs Stock-on-Hand Oracle (Tanpa AdBlue 1720000Z7JL200)
              </div>
              <div className="text-amber-800 mt-0.5 tabular-nums">
                Oracle SOH (HUBWH + GST01):{' '}
                <strong>{oracleLubeSyncSummary.totalOracleDrum.toLocaleString('id-ID')} DRUM</strong>{' '}
                ({oracleLubeSyncSummary.activeOracleCount} item aktif) &middot; Tampilan saat ini:{' '}
                <strong>{analytics.totalSohDrum.toLocaleString('id-ID')} DRUM</strong>
              </div>
            </div>
            {!isViewer && (
              <button
                type="button"
                onClick={handleSyncOracleSohLube}
                className="inline-flex items-center gap-1.5 min-h-[36px] px-3.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-extrabold whitespace-nowrap shrink-0 shadow-xs"
              >
                <ClipboardCheck className="w-3.5 h-3.5" />
                <span>Sinkronkan ke {oracleLubeSyncSummary.totalOracleDrum.toLocaleString('id-ID')} DRUM</span>
              </button>
            )}
          </div>
        )}

      {/* 1. DASHBOARD DAILY REPORT (MATCHING FLUID & LUBE EXCEL OVERVIEW) */}
      {subTab === 'DASHBOARD' && lubeState.skus.length > 0 && (() => {
        const shortCatLabel = (cat: string) =>
          cat
            .replace(/\(.*?\)/g, '')
            .replace('TRANSMISSION/WET BRAKES OIL', 'TRACTOR 10W-30')
            .replace('TRANSMISSION OIL/FLUID', 'ATF / FLUID')
            .replace('TRANSMISSION OIL', 'TRANS OIL')
            .replace('HYDRAULIC OIL', 'HYD OIL')
            .replace('RADIATOR COOLANT', 'COOLANT')
            .trim();
        const cats = analytics.categoryRows;
        const maxRecDrum = Math.max(1, ...cats.map((c) => c.inDrum));
        const maxTransDrum = Math.max(1, ...cats.map((c) => c.outDrum));
        const maxPlanAct = Math.max(1, ...cats.map((c) => Math.max(c.planDrum, c.outDrum)));
        const maxValRow = Math.max(1, ...cats.map((c) => Math.max(c.receivedValue, c.transferValue)));
        const activeDetailSkus = analytics.skuRows
          .filter((s) => s.closingDrum > 0 || s.inDrum > 0 || s.outDrum > 0)
          .sort((a, b) => b.closingDrum - a.closingDrum);

        return (
          <div className="space-y-4">
            {/* 9 EXECUTIVE KPI TILES */}
            <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 xl:grid-cols-9 gap-2.5">
              <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-3">
                <div className="text-[11px] font-semibold text-sky-200 truncate">Total SOH (Drum)</div>
                <div className="text-xl font-black mt-1 tabular-nums">{analytics.totalSohDrum.toLocaleString('id-ID')}</div>
                <div className="text-[11px] text-sky-100/80 mt-0.5 tabular-nums truncate">
                  Stock {analytics.totalStockDrum.toLocaleString('id-ID')} &middot; CSG {analytics.totalCsgDrum.toLocaleString('id-ID')}
                </div>
              </div>
              <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-3">
                <div className="text-[11px] font-semibold text-sky-200 truncate">SOH Value (Last GR)</div>
                <div className="text-xl font-black text-emerald-300 mt-1 tabular-nums truncate">{formatCompactIDR(analytics.totalSohValue)}</div>
                <div className="text-[11px] text-sky-100/80 mt-0.5 tabular-nums truncate">{formatIDR(analytics.totalSohValue)}</div>
              </div>
              <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-3">
                <div className="text-[11px] font-semibold text-sky-200 truncate">Received (Drum)</div>
                <div className="text-xl font-black text-sky-300 mt-1 tabular-nums">{analytics.totalReceivedDrum.toLocaleString('id-ID')}</div>
                <div className="text-[11px] text-sky-100/80 mt-0.5">IN GST01</div>
              </div>
              <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-3">
                <div className="text-[11px] font-semibold text-sky-200 truncate">Value Received</div>
                <div className="text-xl font-black text-sky-300 mt-1 tabular-nums truncate">{formatCompactIDR(analytics.totalReceivedValue)}</div>
                <div className="text-[11px] text-sky-100/80 mt-0.5 tabular-nums truncate">{formatIDR(analytics.totalReceivedValue)}</div>
              </div>
              <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-3">
                <div className="text-[11px] font-semibold text-sky-200 truncate">Transfer to MTC</div>
                <div className="text-xl font-black text-amber-300 mt-1 tabular-nums">{analytics.totalTransferDrum.toLocaleString('id-ID')}</div>
                <div className="text-[11px] text-sky-100/80 mt-0.5">OUT Drum</div>
              </div>
              <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-3">
                <div className="text-[11px] font-semibold text-sky-200 truncate">Value Transfer</div>
                <div className="text-xl font-black text-amber-300 mt-1 tabular-nums truncate">{formatCompactIDR(analytics.totalTransferValue)}</div>
                <div className="text-[11px] text-sky-100/80 mt-0.5 tabular-nums truncate">{formatIDR(analytics.totalTransferValue)}</div>
              </div>
              <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-3">
                <div className="text-[11px] font-semibold text-sky-200 truncate">Overall Readiness</div>
                <div className="text-xl font-black text-emerald-300 mt-1 tabular-nums">{analytics.overallReadinessPct}%</div>
                <div className="text-[11px] text-sky-100/80 mt-0.5">{cats.length} Kategori</div>
              </div>
              <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-3">
                <div className="text-[11px] font-semibold text-sky-200 truncate">Short Stock</div>
                <div className="text-xl font-black text-amber-300 mt-1 tabular-nums">{analytics.shortCount}</div>
                <div className="text-[11px] text-sky-100/80 mt-0.5">Readiness 50–99%</div>
              </div>
              <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-3 col-span-2 sm:col-span-1">
                <div className="text-[11px] font-semibold text-sky-200 truncate">Critical Stock</div>
                <div className="text-xl font-black text-rose-300 mt-1 tabular-nums">{analytics.criticalCount}</div>
                <div className="text-[11px] text-sky-100/80 mt-0.5">Readiness &lt;50%</div>
              </div>
            </div>

            {/* 3-COLUMN ANALYTICAL COCKPIT MATCHING EXCEL DASHBOARD */}
            <div className="grid grid-cols-1 xl:grid-cols-12 gap-4 items-stretch">
              {/* LEFT COL (4/12): STOCK ON HAND & READINESS + DETAIL STOCK ON HAND */}
              <div className="xl:col-span-4 flex flex-col gap-4">
                <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-4 space-y-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <h3 className="text-xs font-extrabold tracking-wide uppercase text-white flex items-center gap-1.5">
                      <BarChart3 className="w-3.5 h-3.5 text-sky-300" />
                      <span>Stock On Hand &amp; Readiness</span>
                    </h3>
                    <span className="text-[11px] text-sky-200 tabular-nums">{cats.length} Kategori</span>
                  </div>
                  <div className="space-y-2">
                    {cats.map((c) => {
                      const segments = 16;
                      const filledSegs = Math.round((Math.min(100, c.readinessPct) / 100) * segments);
                      const segColor =
                        c.readinessPct >= 100 ? 'bg-emerald-400' : c.readinessPct >= 50 ? 'bg-amber-400' : 'bg-rose-500';
                      return (
                        <div key={c.category} className="grid grid-cols-12 items-center gap-2 text-[11px] tabular-nums">
                          <div className="col-span-5 font-semibold text-slate-100 truncate" title={c.category}>
                            {shortCatLabel(c.category)}
                          </div>
                          <div className="col-span-2 text-right font-mono font-bold text-white whitespace-nowrap">
                            {c.closingDrum} DR
                          </div>
                          <div className="col-span-2 text-right font-mono font-bold text-sky-200">
                            {c.readinessPct}%
                          </div>
                          <div className="col-span-3 flex gap-0.5" title={`SOH ${c.closingDrum} / Min ${c.minDrum}`}>
                            {Array.from({ length: segments }).map((_, idx) => (
                              <span
                                key={idx}
                                className={`h-2.5 flex-1 rounded-[1px] ${idx < filledSegs ? segColor : 'bg-white/15'}`}
                              />
                            ))}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>

                <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-4 space-y-2.5 flex-1">
                  <div className="flex items-center justify-between">
                    <h3 className="text-xs font-extrabold uppercase tracking-wide text-white">Detail Stock On Hand</h3>
                    <span className="text-[11px] text-sky-200 tabular-nums">{activeDetailSkus.length} Item Aktif</span>
                  </div>
                  <div className="max-h-[290px] overflow-y-auto pr-1 divide-y divide-white/10 text-[11px] tabular-nums">
                    {activeDetailSkus.map((s) => (
                      <div key={s.id} className="py-1.5 flex items-center justify-between gap-2">
                        <div className="min-w-0">
                          <div className="font-semibold text-slate-100 truncate" title={s.description || s.category}>
                            {s.brand} &middot; {s.description || s.category}
                          </div>
                          <div className="text-[10px] text-sky-200/80 font-mono">
                            {s.itemNumber} &middot; {s.ownership}
                          </div>
                        </div>
                        <div className="font-mono font-black text-white whitespace-nowrap shrink-0">
                          {s.closingDrum} DRUM
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              </div>

              {/* MIDDLE COL (4/12): RECEIVED (DRUM), TRANSFER MTC (DRUM) & VALUE RECEIVE VS TRANSFER */}
              <div className="xl:col-span-4 flex flex-col gap-4">
                <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-4 space-y-2">
                  <div className="flex items-center justify-between">
                    <h3 className="text-xs font-extrabold uppercase tracking-wide text-white">Received (Drum)</h3>
                    <span className="text-xs font-mono font-bold text-sky-300 tabular-nums">Total: {analytics.totalReceivedDrum} DRUM</span>
                  </div>
                  <div className="grid grid-cols-10 gap-1.5 items-end h-32 pt-4">
                    {cats.slice(0, 10).map((c) => {
                      const hPct = Math.round((c.inDrum / maxRecDrum) * 100);
                      return (
                        <div key={c.category} className="flex flex-col items-center justify-end h-full gap-1" title={`${c.category}: ${c.inDrum} DRUM`}>
                          <span className="text-[10px] font-mono font-bold text-sky-200 tabular-nums">{c.inDrum}</span>
                          <div className="w-full bg-white/10 rounded-t-sm h-20 flex items-end overflow-hidden">
                            <div className="w-full bg-sky-400 rounded-t-sm transition-all" style={{ height: `${Math.max(c.inDrum > 0 ? 8 : 0, hPct)}%` }} />
                          </div>
                          <span className="text-[9px] text-slate-300 truncate w-full text-center" title={c.category}>
                            {shortCatLabel(c.category).split(' ')[0]}
                          </span>
                        </div>
                      );
                    })}
                  </div>
                </div>

                <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-4 space-y-2">
                  <div className="flex items-center justify-between">
                    <h3 className="text-xs font-extrabold uppercase tracking-wide text-white">Transfer to Sub Inventory MTC (Drum)</h3>
                    <span className="text-xs font-mono font-bold text-amber-300 tabular-nums">Total: {analytics.totalTransferDrum} DRUM</span>
                  </div>
                  <div className="grid grid-cols-10 gap-1.5 items-end h-32 pt-4">
                    {cats.slice(0, 10).map((c) => {
                      const hPct = Math.round((c.outDrum / maxTransDrum) * 100);
                      return (
                        <div key={c.category} className="flex flex-col items-center justify-end h-full gap-1" title={`${c.category}: ${c.outDrum} DRUM`}>
                          <span className="text-[10px] font-mono font-bold text-amber-300 tabular-nums">{c.outDrum}</span>
                          <div className="w-full bg-white/10 rounded-t-sm h-20 flex items-end overflow-hidden">
                            <div className="w-full bg-orange-500 rounded-t-sm transition-all" style={{ height: `${Math.max(c.outDrum > 0 ? 8 : 0, hPct)}%` }} />
                          </div>
                          <span className="text-[9px] text-slate-300 truncate w-full text-center" title={c.category}>
                            {shortCatLabel(c.category).split(' ')[0]}
                          </span>
                        </div>
                      );
                    })}
                  </div>
                </div>

                <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-4 space-y-2.5 flex-1">
                  <div className="flex items-center justify-between gap-2">
                    <h3 className="text-xs font-extrabold uppercase tracking-wide text-white">Value Receive &amp; Transfer</h3>
                    <div className="flex items-center gap-3 text-[10px]">
                      <span className="text-orange-300 font-semibold">■ Transfer</span>
                      <span className="text-sky-300 font-semibold">■ Received</span>
                    </div>
                  </div>
                  <div className="space-y-2 text-[10px] tabular-nums">
                    {cats.map((c) => {
                      const transW = Math.round((c.transferValue / maxValRow) * 100);
                      const recW = Math.round((c.receivedValue / maxValRow) * 100);
                      return (
                        <div key={c.category} className="space-y-0.5">
                          <div className="flex justify-between gap-2 text-slate-200">
                            <span className="truncate font-semibold">{shortCatLabel(c.category)}</span>
                            <span className="font-mono text-sky-200 shrink-0">
                              OUT {formatCompactIDR(c.transferValue)} &middot; IN {formatCompactIDR(c.receivedValue)}
                            </span>
                          </div>
                          <div className="space-y-0.5">
                            <div className="h-1.5 bg-white/10 rounded-xs overflow-hidden">
                              <div className="h-full bg-orange-500" style={{ width: `${Math.max(c.transferValue > 0 ? 4 : 0, transW)}%` }} />
                            </div>
                            <div className="h-1.5 bg-white/10 rounded-xs overflow-hidden">
                              <div className="h-full bg-sky-400" style={{ width: `${Math.max(c.receivedValue > 0 ? 4 : 0, recW)}%` }} />
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              </div>

              {/* RIGHT COL (4/12): PLAN & ACTUAL CONSUMPTION + STATUS + BRAND BREAKDOWN */}
              <div className="xl:col-span-4 flex flex-col gap-4">
                <div className="bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-4 space-y-3">
                  <div className="flex items-center justify-between gap-2">
                    <h3 className="text-xs font-extrabold uppercase tracking-wide text-white">Plan &amp; Actual Consumption</h3>
                    <div className="flex items-center gap-3 text-[10px]">
                      <span className="text-sky-300 font-semibold">■ Plan</span>
                      <span className="text-orange-300 font-semibold">■ Actual</span>
                    </div>
                  </div>
                  <div className="grid grid-cols-10 gap-1 items-end h-36 pt-4">
                    {cats.slice(0, 10).map((c) => {
                      const planH = Math.round((c.planDrum / maxPlanAct) * 100);
                      const actH = Math.round((c.outDrum / maxPlanAct) * 100);
                      return (
                        <div key={c.category} className="flex flex-col items-center justify-end h-full gap-1" title={`${c.category}: Plan ${c.planDrum}, Actual ${c.outDrum}`}>
                          <div className="text-[9px] font-mono text-slate-200 tabular-nums leading-none">
                            {c.planDrum}/{c.outDrum}
                          </div>
                          <div className="w-full h-24 flex items-end justify-center gap-0.5 bg-white/5 rounded-t-sm px-0.5">
                            <div className="w-1/2 bg-sky-500 rounded-t-xs" style={{ height: `${Math.max(c.planDrum > 0 ? 6 : 0, planH)}%` }} />
                            <div className="w-1/2 bg-orange-500 rounded-t-xs" style={{ height: `${Math.max(c.outDrum > 0 ? 6 : 0, actH)}%` }} />
                          </div>
                          <span className="text-[9px] text-slate-300 truncate w-full text-center">
                            {shortCatLabel(c.category).split(' ')[0]}
                          </span>
                        </div>
                      );
                    })}
                  </div>

                  {/* Per-category Consumption Status */}
                  <div className="grid grid-cols-2 gap-x-3 gap-y-1.5 pt-2 border-t border-white/15 text-[11px] tabular-nums">
                    {cats.map((c) => {
                      const stColor =
                        c.consumptionStatus === 'ON PLAN'
                          ? 'text-emerald-300'
                          : c.consumptionStatus === 'OVER'
                            ? 'text-rose-300'
                            : 'text-sky-200';
                      return (
                        <div key={c.category} className="flex items-center justify-between gap-1.5">
                          <span className="text-slate-200 truncate">{shortCatLabel(c.category)}</span>
                          <span className={`font-mono font-bold shrink-0 ${stColor}`}>{c.consumptionStatus}</span>
                        </div>
                      );
                    })}
                  </div>

                  <div className="grid grid-cols-3 gap-2 pt-2 border-t border-white/15 text-center text-xs font-extrabold tabular-nums">
                    <div className="bg-sky-900/60 border border-sky-700/60 rounded py-1.5 text-sky-200">
                      UNDER {analytics.underCount} ITEM
                    </div>
                    <div className="bg-emerald-900/60 border border-emerald-700/60 rounded py-1.5 text-emerald-200">
                      ON PLAN {analytics.onPlanCount} ITEM
                    </div>
                    <div className="bg-rose-900/60 border border-rose-700/60 rounded py-1.5 text-rose-200">
                      OVER {analytics.overCount} ITEM
                    </div>
                  </div>
                </div>

                {/* Brand & Ownership Breakdown + SRP Req Summary */}
                <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3 flex-1">
                  <div className="flex items-center justify-between">
                    <h3 className="text-xs font-extrabold uppercase text-slate-800">Ringkasan Brand &amp; Kepemilikan</h3>
                    <span className="text-xs font-bold text-rose-700 tabular-nums">SRP Req: {analytics.totalSrpReqDrum} DRUM</span>
                  </div>
                  <div className="divide-y divide-slate-200 text-xs tabular-nums">
                    {analytics.brandBreakdown.map((b) => (
                      <div key={b.brand} className="py-2 flex items-center justify-between gap-2">
                        <div>
                          <div className="font-bold text-slate-900">{b.brand}</div>
                          <div className="text-[11px] text-slate-500">IN +{b.inDrum} &middot; OUT −{b.outDrum} DRUM</div>
                        </div>
                        <div className="text-right font-mono">
                          <div className="font-black text-slate-900">{b.closingDrum} DRUM</div>
                          <div className="text-emerald-700 font-semibold">{formatCompactIDR(b.value)}</div>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              </div>
            </div>
          </div>
        );
      })()}

      {/* 2. SOH & READINESS DETAIL */}
      {subTab === 'READINESS' && lubeState.skus.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Cari item, kategori, brand, supplier..."
                className="min-h-[36px] w-60 border border-slate-300 rounded-lg px-3 text-xs"
              />
              <select
                value={ownershipFilter}
                onChange={(e) => setOwnershipFilter(e.target.value as 'ALL' | 'STOCK' | 'CSG')}
                className="min-h-[36px] border border-slate-300 rounded-lg px-2.5 text-xs font-semibold"
              >
                <option value="ALL">Semua Ownership</option>
                <option value="STOCK">STOCK</option>
                <option value="CSG">CONSIGNMENT (CSG)</option>
              </select>
              <select
                value={brandFilter}
                onChange={(e) => setBrandFilter(e.target.value)}
                className="min-h-[36px] border border-slate-300 rounded-lg px-2.5 text-xs font-semibold"
              >
                <option value="ALL">Semua Brand</option>
                {LUBE_BRANDS.map((b) => <option key={b} value={b}>{b}</option>)}
              </select>
            </div>
            <div className="text-xs text-slate-500 tabular-nums">
              {filteredSkus.length} SKU &middot; Availability: 1=Tersedia, 0=Kosong
            </div>
          </div>

          <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-[540px]">
            <table className="w-full border-collapse text-xs tabular-nums whitespace-nowrap">
              <thead className="bg-[#0f2d4a] text-white sticky top-0 z-10">
                <tr>
                  <th className="py-2.5 px-2.5 text-left">Item No</th>
                  <th className="py-2.5 px-2.5 text-left">Kategori</th>
                  <th className="py-2.5 px-2 text-left">Brand</th>
                  <th className="py-2.5 px-2 text-center">Type</th>
                  <th className="py-2.5 px-2 text-right">Opening</th>
                  <th className="py-2.5 px-2 text-right">IN</th>
                  <th className="py-2.5 px-2 text-right">OUT</th>
                  <th className="py-2.5 px-2.5 text-right">SOH</th>
                  <th className="py-2.5 px-2 text-right">Min</th>
                  <th className="py-2.5 px-2 text-right">Plan</th>
                  <th className="py-2.5 px-2 text-right">Readiness</th>
                  <th className="py-2.5 px-2 text-center">Avail</th>
                  <th className="py-2.5 px-2 text-center">Status</th>
                  <th className="py-2.5 px-2.5 text-right">Last PO Price</th>
                  <th className="py-2.5 px-2.5 text-right">SOH Value</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredSkus.map((s) => (
                  <tr key={s.id} className="hover:bg-slate-50">
                    <td className="py-2 px-2.5 font-mono font-bold text-[#0f2d4a]">{s.itemNumber}</td>
                    <td className="py-2 px-2.5 max-w-[210px] truncate" title={s.category}>{s.category}</td>
                    <td className="py-2 px-2 font-semibold">{s.brand}</td>
                    <td className="py-2 px-2 text-center font-semibold text-slate-700">{s.ownership}</td>
                    <td className="py-2 px-2 text-right">
                      {!isViewer ? (
                        <input
                          type="number"
                          value={s.openingDrum}
                          onChange={(e) => handleUpdateSkuField(s.id, 'openingDrum', e.target.value)}
                          className="w-14 border border-slate-200 rounded px-1 py-0.5 text-right text-xs"
                        />
                      ) : s.openingDrum}
                    </td>
                    <td className="py-2 px-2 text-right text-emerald-700 font-semibold">+{s.inDrum}</td>
                    <td className="py-2 px-2 text-right text-rose-700 font-semibold">−{s.outDrum}</td>
                    <td className="py-2 px-2.5 text-right font-black text-slate-900">{s.closingDrum}</td>
                    <td className="py-2 px-2 text-right">
                      {!isViewer ? (
                        <input
                          type="number"
                          value={s.minDrum}
                          onChange={(e) => handleUpdateSkuField(s.id, 'minDrum', e.target.value)}
                          className="w-14 border border-slate-200 rounded px-1 py-0.5 text-right text-xs"
                        />
                      ) : s.effectiveMin}
                    </td>
                    <td className="py-2 px-2 text-right">
                      {!isViewer ? (
                        <input
                          type="number"
                          value={s.planMonthlyDrum}
                          onChange={(e) => handleUpdateSkuField(s.id, 'planMonthlyDrum', e.target.value)}
                          className="w-14 border border-slate-200 rounded px-1 py-0.5 text-right text-xs"
                        />
                      ) : s.planMonthlyDrum}
                    </td>
                    <td className={`py-2 px-2 text-right font-bold ${s.readinessPct >= 100 ? 'text-emerald-700' : s.readinessPct >= 75 ? 'text-amber-700' : 'text-rose-700'}`}>
                      {s.readinessPct}%
                    </td>
                    <td className="py-2 px-2 text-center font-mono">
                      {s.availability === 1 ? (
                        <span className="text-emerald-700 font-bold">1</span>
                      ) : s.hasAltBrand ? (
                        <span className="text-amber-700 font-bold" title={`Brand alt tersedia: ${s.altBrandNames.join(', ')}`}>0 (Alt)</span>
                      ) : (
                        <span className="text-rose-700 font-bold">0</span>
                      )}
                    </td>
                    <td className="py-2 px-2 text-center font-semibold text-slate-700">{s.consumptionStatus}</td>
                    <td className="py-2 px-2.5 text-right font-mono">
                      {!isViewer ? (
                        <input
                          type="number"
                          value={s.lastPoPrice}
                          onChange={(e) => handleUpdateSkuField(s.id, 'lastPoPrice', e.target.value)}
                          className="w-24 border border-slate-200 rounded px-1 py-0.5 text-right text-xs"
                        />
                      ) : formatIDR(s.lastPoPrice)}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono font-bold text-emerald-700">
                      {formatIDR(s.sohValue)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* 3. TRANSACTIONS IN / OUT (STOCK vs CSG) */}
      {subTab === 'TRANSACTIONS' && (
        <div className="space-y-4">
          {showTxForm && !isViewer && (
            <form onSubmit={handleAddTx} className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
              <div className="flex items-center justify-between">
                <h3 className="text-sm font-extrabold text-slate-900">Input Transaksi Lubricant (IN / OUT)</h3>
                <button type="button" onClick={() => setShowTxForm(false)} className="text-xs font-bold text-slate-500 hover:text-slate-900">
                  Tutup
                </button>
              </div>
              <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-6 gap-2.5 text-xs">
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">Tipe</label>
                  <select value={txType} onChange={(e) => setTxType(e.target.value as 'IN' | 'OUT')} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2 font-bold">
                    <option value="IN">IN (Received)</option>
                    <option value="OUT">OUT (Transfer MTC)</option>
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">Ownership</label>
                  <select value={txOwnership} onChange={(e) => setTxOwnership(e.target.value as LubeOwnership)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2 font-bold">
                    <option value="STOCK">STOCK</option>
                    <option value="CSG">CONSIGNMENT (CSG)</option>
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">Tanggal</label>
                  <input type="date" value={txDate} onChange={(e) => setTxDate(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2" required />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">Item Number</label>
                  <input type="text" value={txItemNo} onChange={(e) => setTxItemNo(e.target.value)} placeholder="Mis: LUB-001" className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2" />
                </div>
                <div className="col-span-2">
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">Kategori</label>
                  <select value={txCategory} onChange={(e) => setTxCategory(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2">
                    {LUBE_CATEGORIES.map((c) => <option key={c} value={c}>{c}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">Brand</label>
                  <select value={txBrand} onChange={(e) => setTxBrand(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2">
                    {LUBE_BRANDS.map((b) => <option key={b} value={b}>{b}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">Qty (DRUM)</label>
                  <input type="number" step="any" value={txQty} onChange={(e) => setTxQty(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2 font-bold" required />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">Harga / Drum (Rp)</label>
                  <input type="number" value={txPrice} onChange={(e) => setTxPrice(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2" />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">No. DO</label>
                  <input type="text" value={txDo} onChange={(e) => setTxDo(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2" />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">No. SRO</label>
                  <input type="text" value={txSro} onChange={(e) => setTxSro(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2" />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">No. SRP</label>
                  <input type="text" value={txSrp} onChange={(e) => setTxSrp(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2" />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">No. PR</label>
                  <input type="text" value={txPr} onChange={(e) => setTxPr(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2" />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">No. PO</label>
                  <input type="text" value={txPo} onChange={(e) => setTxPo(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2" />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">Rec. Number</label>
                  <input type="text" value={txRec} onChange={(e) => setTxRec(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2" />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">Supplier</label>
                  <input type="text" value={txSupplier} onChange={(e) => setTxSupplier(e.target.value)} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2" />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">Dept / Unit</label>
                  <input type="text" value={txEquip || txDept} onChange={(e) => { setTxEquip(e.target.value); setTxDept(e.target.value); }} className="w-full min-h-[36px] border border-slate-300 rounded-lg px-2" />
                </div>
                <div className="col-span-2 md:col-span-1 flex items-end">
                  <button type="submit" className="w-full min-h-[36px] rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white font-bold text-xs">
                    Simpan Transaksi
                  </button>
                </div>
              </div>
              <input
                type="text"
                value={txRemarks}
                onChange={(e) => setTxRemarks(e.target.value)}
                placeholder="Catatan / Remarks (opsional)..."
                className="w-full min-h-[36px] border border-slate-300 rounded-lg px-3 text-xs"
              />
            </form>
          )}

          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-2">
                <select value={txTypeFilter} onChange={(e) => setTxTypeFilter(e.target.value as 'ALL' | 'IN' | 'OUT')} className="min-h-[34px] border border-slate-300 rounded-lg px-2.5 text-xs font-semibold">
                  <option value="ALL">Semua (IN &amp; OUT)</option>
                  <option value="IN">IN (Received)</option>
                  <option value="OUT">OUT (Transfer MTC)</option>
                </select>
                <select value={ownershipFilter} onChange={(e) => setOwnershipFilter(e.target.value as 'ALL' | 'STOCK' | 'CSG')} className="min-h-[34px] border border-slate-300 rounded-lg px-2.5 text-xs font-semibold">
                  <option value="ALL">STOCK &amp; CSG</option>
                  <option value="STOCK">STOCK</option>
                  <option value="CSG">CONSIGNMENT (CSG)</option>
                </select>
                <input type="text" value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Cari DO, PO, SRO, Brand..." className="min-h-[34px] w-56 border border-slate-300 rounded-lg px-2.5 text-xs" />
              </div>
              {!isViewer && (
                <button type="button" onClick={() => setShowTxForm((v) => !v)} className="min-h-[34px] px-3 rounded-lg bg-[#0b6bcb] text-white text-xs font-bold">
                  {showTxForm ? 'Sembunyikan Form' : '+ Tambah Transaksi'}
                </button>
              )}
            </div>

            <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-[520px]">
              <table className="w-full border-collapse text-xs tabular-nums whitespace-nowrap">
                <thead className="bg-[#0f2d4a] text-white sticky top-0 z-10">
                  <tr>
                    <th className="py-2 px-2.5 text-left">Tanggal</th>
                    <th className="py-2 px-2 text-center">Tipe</th>
                    <th className="py-2 px-2 text-center">Type</th>
                    <th className="py-2 px-2.5 text-left">Item / Kategori</th>
                    <th className="py-2 px-2 text-left">Brand</th>
                    <th className="py-2 px-2 text-left">DO / SRO / SRP</th>
                    <th className="py-2 px-2 text-left">PO / Rec</th>
                    <th className="py-2 px-2 text-left">Supplier</th>
                    <th className="py-2 px-2 text-right">Qty</th>
                    <th className="py-2 px-2.5 text-right">Nilai</th>
                    {!isViewer && <th className="py-2 px-2 text-center">Aksi</th>}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {filteredTx.length === 0 ? (
                    <tr><td colSpan={isViewer ? 10 : 11} className="py-8 text-center text-slate-500">Belum ada transaksi IN/OUT.</td></tr>
                  ) : filteredTx.map((t) => (
                    <tr key={t.id} className="hover:bg-slate-50">
                      <td className="py-2 px-2.5 font-mono">{t.date}</td>
                      <td className={`py-2 px-2 text-center font-bold ${t.type === 'IN' ? 'text-emerald-700' : 'text-rose-700'}`}>{t.type}</td>
                      <td className="py-2 px-2 text-center font-semibold">{t.ownership}</td>
                      <td className="py-2 px-2.5 max-w-[200px] truncate" title={t.category}>{t.category}</td>
                      <td className="py-2 px-2">{t.brand}</td>
                      <td className="py-2 px-2 font-mono text-slate-600">{[t.doNumber, t.sroNumber, t.srpNumber].filter(Boolean).join(' / ') || '-'}</td>
                      <td className="py-2 px-2 font-mono text-slate-600">{[t.poNumber, t.recNumber].filter(Boolean).join(' / ') || '-'}</td>
                      <td className="py-2 px-2">{t.supplier || '-'}</td>
                      <td className={`py-2 px-2 text-right font-mono font-bold ${t.type === 'IN' ? 'text-emerald-700' : 'text-rose-700'}`}>
                        {t.type === 'IN' ? '+' : '−'}{t.qtyDrum}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono">{formatIDR(t.totalValue)}</td>
                      {!isViewer && (
                        <td className="py-2 px-2 text-center">
                          <button type="button" onClick={() => handleVoidTx(t.id)} className="p-1 text-rose-600 hover:bg-rose-50 rounded" title="VOID transaksi">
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

      {/* 4. SRP & REQ QTY */}
      {subTab === 'SRP' && lubeState.skus.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-extrabold text-slate-900">Stock Replenishment Planning (SRP)</h3>
              <p className="text-xs text-slate-500">
                Rumus Excel: <code>Min = Avg × (LT + SS)</code> &middot; <code>Max = Avg × (LT + SS + CO)</code> &middot; <code>Req. Qty = MAX(0, CEIL(Max − SOH − OnOrder))</code>
              </p>
            </div>
            <button
              type="button"
              onClick={handlePrintFormSrp}
              className="inline-flex items-center gap-1.5 min-h-[36px] px-3.5 rounded-lg bg-[#0f2d4a] hover:bg-[#163d61] text-white text-xs font-bold"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>Cetak Form SRP</span>
            </button>
          </div>
          <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-[540px]">
            <table className="w-full border-collapse text-xs tabular-nums whitespace-nowrap">
              <thead className="bg-[#0f2d4a] text-white sticky top-0 z-10">
                <tr>
                  <th className="py-2 px-2.5 text-left">Item</th>
                  <th className="py-2 px-2.5 text-left">Kategori</th>
                  <th className="py-2 px-2 text-center">Brand / Type</th>
                  <th className="py-2 px-2 text-right">Avg/Bln</th>
                  <th className="py-2 px-2 text-right">LT</th>
                  <th className="py-2 px-2 text-right">SS</th>
                  <th className="py-2 px-2 text-right">CO</th>
                  <th className="py-2 px-2 text-right">Min Calc</th>
                  <th className="py-2 px-2 text-right">Max Calc</th>
                  <th className="py-2 px-2 text-right">SOH</th>
                  <th className="py-2 px-2 text-right">On Order</th>
                  <th className="py-2 px-2 text-right">Service Lvl</th>
                  <th className="py-2 px-2.5 text-right bg-rose-700">Req. Qty</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {analytics.skuRows.map((s) => (
                  <tr key={s.id} className="hover:bg-slate-50">
                    <td className="py-2 px-2.5 font-mono font-bold text-[#0f2d4a]">{s.itemNumber}</td>
                    <td className="py-2 px-2.5 max-w-[190px] truncate">{s.category}</td>
                    <td className="py-2 px-2 text-center">{s.brand} &middot; {s.ownership}</td>
                    <td className="py-2 px-2 text-right">
                      {!isViewer ? (
                        <input type="number" step="0.1" value={s.avgMonthlyDrum} onChange={(e) => handleUpdateSkuField(s.id, 'avgMonthlyDrum', e.target.value)} className="w-14 border border-slate-200 rounded px-1 py-0.5 text-right" />
                      ) : s.avgMonthlyDrum}
                    </td>
                    <td className="py-2 px-2 text-right">
                      {!isViewer ? (
                        <input type="number" step="0.5" value={s.ltMonths} onChange={(e) => handleUpdateSkuField(s.id, 'ltMonths', e.target.value)} className="w-12 border border-slate-200 rounded px-1 py-0.5 text-right" />
                      ) : s.ltMonths}
                    </td>
                    <td className="py-2 px-2 text-right">
                      {!isViewer ? (
                        <input type="number" step="0.5" value={s.ssMonths} onChange={(e) => handleUpdateSkuField(s.id, 'ssMonths', e.target.value)} className="w-12 border border-slate-200 rounded px-1 py-0.5 text-right" />
                      ) : s.ssMonths}
                    </td>
                    <td className="py-2 px-2 text-right">
                      {!isViewer ? (
                        <input type="number" step="0.5" value={s.coMonths} onChange={(e) => handleUpdateSkuField(s.id, 'coMonths', e.target.value)} className="w-12 border border-slate-200 rounded px-1 py-0.5 text-right" />
                      ) : s.coMonths}
                    </td>
                    <td className="py-2 px-2 text-right font-mono">{s.srpMinCalc}</td>
                    <td className="py-2 px-2 text-right font-mono">{s.srpMaxCalc}</td>
                    <td className="py-2 px-2 text-right font-bold">{s.closingDrum}</td>
                    <td className="py-2 px-2 text-right">
                      {!isViewer ? (
                        <input type="number" value={s.onOrderDrum || 0} onChange={(e) => handleUpdateSkuField(s.id, 'onOrderDrum', e.target.value)} className="w-12 border border-slate-200 rounded px-1 py-0.5 text-right" />
                      ) : (s.onOrderDrum || 0)}
                    </td>
                    <td className="py-2 px-2 text-right font-mono">{s.serviceLevelPct}%</td>
                    <td className={`py-2 px-2.5 text-right font-mono font-black ${s.srpReqQty > 0 ? 'bg-rose-50 text-rose-700' : 'text-slate-400'}`}>
                      {s.srpReqQty}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* 5. FORMS: CSG SUMMARY & WEEKLY OPNAME */}
      {subTab === 'FORMS' && (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
            <div className="flex items-start justify-between gap-2">
              <div>
                <h3 className="text-sm font-extrabold text-slate-900">Form Summary Transaksi Consignment (CSG)</h3>
                <p className="text-xs text-slate-500 mt-0.5">Rekap transaksi kepemilikan CSG berdasarkan nomor SRO lengkap dengan 4 kolom tanda tangan.</p>
              </div>
              <button type="button" onClick={handlePrintFormCsg} className="inline-flex items-center gap-1.5 min-h-[36px] px-3 rounded-lg bg-[#0f2d4a] text-white text-xs font-bold shrink-0">
                <Printer className="w-3.5 h-3.5" />
                <span>Cetak CSG</span>
              </button>
            </div>
            <input
              type="text"
              value={sroFilter}
              onChange={(e) => setSroFilter(e.target.value)}
              placeholder="Filter Nomor SRO (opsional)..."
              className="w-full min-h-[36px] border border-slate-300 rounded-lg px-3 text-xs"
            />
            <div className="text-xs text-slate-600 tabular-nums">
              {csgTransactions.length} transaksi CSG ditemukan &middot; Total {csgTransactions.reduce((s, t) => s + t.qtyDrum, 0)} DRUM
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
            <div className="flex items-start justify-between gap-2">
              <div>
                <h3 className="text-sm font-extrabold text-slate-900">Summary Weekly Stock Opname</h3>
                <p className="text-xs text-slate-500 mt-0.5">Opening + IN − OUT = Closing per kategori lengkap dengan 6 kolom tanda tangan (s/d PM &amp; SCM Mgr HO).</p>
              </div>
              <button type="button" onClick={handlePrintSummaryWeekly} className="inline-flex items-center gap-1.5 min-h-[36px] px-3 rounded-lg bg-emerald-600 text-white text-xs font-bold shrink-0">
                <ClipboardCheck className="w-3.5 h-3.5" />
                <span>Cetak Weekly</span>
              </button>
            </div>
            <div className="text-xs text-slate-600 tabular-nums">
              {analytics.categoryRows.length} kategori &middot; Closing Total {analytics.totalSohDrum} DRUM ({formatCompactIDR(analytics.totalSohValue)})
            </div>
          </div>
        </div>
      )}

      {/* 6. REPORT PPT MONTHLY & 2027 FORECAST */}
      {subTab === 'MONTHLY' && (
        <div className="space-y-4">
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h3 className="text-sm font-extrabold text-slate-900">Report PPT Monthly — Valuasi Received &amp; Transfer to MTC</h3>
                <p className="text-xs text-slate-500">Filter rentang tanggal untuk laporan bulanan (mis. 1 Des s/d 31 Des).</p>
              </div>
              <div className="flex flex-wrap items-center gap-2 text-xs">
                <input type="date" value={reportStart} onChange={(e) => setReportStart(e.target.value)} className="min-h-[34px] border border-slate-300 rounded-lg px-2" />
                <span className="text-slate-500">s/d</span>
                <input type="date" value={reportEnd} onChange={(e) => setReportEnd(e.target.value)} className="min-h-[34px] border border-slate-300 rounded-lg px-2" />
                {(reportStart || reportEnd) && (
                  <button type="button" onClick={() => { setReportStart(''); setReportEnd(''); }} className="text-xs font-bold text-[#0b6bcb]">Reset</button>
                )}
              </div>
            </div>
            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full border-collapse text-xs tabular-nums">
                <thead className="bg-[#0f2d4a] text-white">
                  <tr>
                    <th className="py-2 px-3 text-left">Kategori</th>
                    <th className="py-2 px-2 text-right">Received (Drum)</th>
                    <th className="py-2 px-3 text-right">Value Received</th>
                    <th className="py-2 px-2 text-right">Transfer MTC (Drum)</th>
                    <th className="py-2 px-3 text-right">Value Transfer MTC</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {analytics.categoryRows.map((c) => (
                    <tr key={c.category}>
                      <td className="py-2 px-3 font-semibold">{c.category}</td>
                      <td className="py-2 px-2 text-right font-mono">{c.inDrum}</td>
                      <td className="py-2 px-3 text-right font-mono text-emerald-700">{formatIDR(c.receivedValue)}</td>
                      <td className="py-2 px-2 text-right font-mono">{c.outDrum}</td>
                      <td className="py-2 px-3 text-right font-mono text-amber-700">{formatIDR(c.transferValue)}</td>
                    </tr>
                  ))}
                  <tr className="bg-slate-50 font-black">
                    <td className="py-2 px-3">GRAND TOTAL</td>
                    <td className="py-2 px-2 text-right font-mono">{analytics.totalReceivedDrum}</td>
                    <td className="py-2 px-3 text-right font-mono text-emerald-800">{formatIDR(analytics.totalReceivedValue)}</td>
                    <td className="py-2 px-2 text-right font-mono">{analytics.totalTransferDrum}</td>
                    <td className="py-2 px-3 text-right font-mono text-amber-800">{formatIDR(analytics.totalTransferValue)}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          <div className="grid grid-cols-1 xl:grid-cols-12 gap-4 items-start">
            {/* Snapshot Stock On Hand & Readiness */}
            <div className="xl:col-span-5 bg-[#063B4D] text-white border border-[#0E566E] rounded-lg p-4 space-y-2.5">
              <h3 className="text-xs font-extrabold uppercase tracking-wide text-white">Stock On Hand &amp; Readiness</h3>
              <div className="space-y-2">
                {analytics.categoryRows.map((c) => {
                  const segments = 14;
                  const filled = Math.round((Math.min(100, c.readinessPct) / 100) * segments);
                  const segCol = c.readinessPct >= 100 ? 'bg-emerald-400' : c.readinessPct >= 50 ? 'bg-amber-400' : 'bg-rose-500';
                  return (
                    <div key={c.category} className="grid grid-cols-12 items-center gap-2 text-[11px] tabular-nums">
                      <div className="col-span-5 truncate font-semibold text-slate-100">{c.category}</div>
                      <div className="col-span-2 text-right font-mono font-bold">{c.closingDrum} DR</div>
                      <div className="col-span-2 text-right font-mono text-sky-200">{c.readinessPct}%</div>
                      <div className="col-span-3 flex gap-0.5">
                        {Array.from({ length: segments }).map((_, i) => (
                          <span key={i} className={`h-2.5 flex-1 rounded-[1px] ${i < filled ? segCol : 'bg-white/15'}`} />
                        ))}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Fluid & Lube Plant 2027 (Jan - Mar per Category) */}
            <div className="xl:col-span-7 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
              <div>
                <h3 className="text-sm font-extrabold text-slate-900">Fluid &amp; Lube Plan 2027 (Periode: Jan – Mar)</h3>
                <p className="text-xs text-slate-500">Perencanaan kebutuhan per kategori (DRUM). Total bulanan otomatis terhubung ke ringkasan 2027.</p>
              </div>
              {(() => {
                const catMap = lubeState.categoryForecast2027 || {};
                const rows = LUBE_CATEGORIES.map((cat) => {
                  const matchCat = analytics.categoryRows.find((r) => r.category.toUpperCase() === cat.toUpperCase());
                  const defPlan = matchCat ? Math.round(matchCat.planDrum) : 0;
                  const existing = catMap[cat] || { jan: defPlan, feb: defPlan, mar: defPlan };
                  return { cat, ...existing };
                });
                const totJan = rows.reduce((s, r) => s + r.jan, 0);
                const totFeb = rows.reduce((s, r) => s + r.feb, 0);
                const totMar = rows.reduce((s, r) => s + r.mar, 0);

                const updateCell = (cat: string, field: 'jan' | 'feb' | 'mar', val: number) => {
                  const nextMap: Record<string, { jan: number; feb: number; mar: number }> = { ...catMap };
                  rows.forEach((r) => {
                    nextMap[r.cat] = { jan: r.jan, feb: r.feb, mar: r.mar };
                  });
                  nextMap[cat] = { ...nextMap[cat], [field]: Math.max(0, val) };
                  const sumJan = Object.values(nextMap).reduce((s, x) => s + x.jan, 0);
                  const sumFeb = Object.values(nextMap).reduce((s, x) => s + x.feb, 0);
                  const sumMar = Object.values(nextMap).reduce((s, x) => s + x.mar, 0);
                  onUpdateLubricantData({
                    ...lubeState,
                    categoryForecast2027: nextMap,
                    forecast2027: [
                      { month: '2027-01', label: 'Jan 2027', drumQty: sumJan },
                      { month: '2027-02', label: 'Feb 2027', drumQty: sumFeb },
                      { month: '2027-03', label: 'Mar 2027', drumQty: sumMar },
                    ],
                  });
                };

                return (
                  <div className="overflow-x-auto border border-slate-200 rounded-lg">
                    <table className="w-full border-collapse text-xs tabular-nums">
                      <thead className="bg-emerald-100 text-slate-900">
                        <tr>
                          <th className="py-2 px-3 text-left font-black">DESCRIPTION</th>
                          <th className="py-2 px-3 text-center font-black">JAN</th>
                          <th className="py-2 px-3 text-center font-black">FEB</th>
                          <th className="py-2 px-3 text-center font-black">MAR</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {rows.map((r) => (
                          <tr key={r.cat} className="hover:bg-slate-50">
                            <td className="py-1.5 px-3 font-semibold text-slate-800">{r.cat}</td>
                            {(['jan', 'feb', 'mar'] as const).map((m) => (
                              <td key={m} className="py-1 px-2 text-center">
                                {!isViewer ? (
                                  <input
                                    type="number"
                                    value={r[m]}
                                    onChange={(e) => updateCell(r.cat, m, Number(e.target.value) || 0)}
                                    className="w-16 border border-slate-200 rounded px-1.5 py-0.5 text-center font-mono font-bold"
                                  />
                                ) : (
                                  <span className="font-mono font-bold">{r[m]}</span>
                                )}
                              </td>
                            ))}
                          </tr>
                        ))}
                        <tr className="bg-emerald-100 font-black text-slate-900">
                          <td className="py-2 px-3">TOTAL (DRUM)</td>
                          <td className="py-2 px-3 text-center font-mono">{totJan}</td>
                          <td className="py-2 px-3 text-center font-mono">{totFeb}</td>
                          <td className="py-2 px-3 text-center font-mono">{totMar}</td>
                        </tr>
                      </tbody>
                    </table>
                  </div>
                );
              })()}
            </div>
          </div>
        </div>
      )}

      {/* 7. LEGACY ORACLE GST01 RECONCILIATION */}
      {subTab === 'ORACLE_GST01' && (
        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-extrabold text-slate-900">Rekonsiliasi SOH Oracle GST01</h3>
              <p className="text-xs text-slate-500">
                Data langsung dari upload SOH Oracle (subinventory GST01) &middot; GR: {oracleGstGR.length} &middot; GI: {oracleGstGI.length}
              </p>
            </div>
            <div className="flex flex-wrap gap-2">
              {!isViewer && (
                <>
                  <button type="button" onClick={onQuickGI} className="min-h-[36px] px-3 rounded-lg bg-[#0b6bcb] text-white text-xs font-bold">+ Input GI Oil</button>
                  <button type="button" onClick={onQuickGR} className="min-h-[36px] px-3 rounded-lg bg-emerald-600 text-white text-xs font-bold">+ Input GR Oil</button>
                  <button type="button" onClick={onNavigateImport} className="min-h-[36px] px-3 rounded-lg bg-slate-100 border border-slate-300 text-slate-800 text-xs font-bold">Upload SOH Oracle</button>
                </>
              )}
              <button
                type="button"
                onClick={() => {
                  exportSpecificDataset('LUBRICANT', appState);
                  showToast('Export Oracle GST01 berhasil diunduh.', 'success');
                }}
                className="min-h-[36px] px-3 rounded-lg bg-amber-50 border border-amber-200 text-amber-800 text-xs font-bold"
              >
                Export GST01
              </button>
            </div>
          </div>

          <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-[500px]">
            <table className="w-full border-collapse text-xs tabular-nums whitespace-nowrap">
              <thead className="bg-[#0f2d4a] text-white sticky top-0 z-10">
                <tr>
                  <th className="py-2 px-3 text-left">Item Number</th>
                  <th className="py-2 px-3 text-left">Description</th>
                  <th className="py-2 px-2 text-center">UoM</th>
                  <th className="py-2 px-2 text-right">Oracle GST01</th>
                  <th className="py-2 px-2 text-right">IN (GR)</th>
                  <th className="py-2 px-2 text-right">OUT (GI)</th>
                  <th className="py-2 px-3 text-right">SOH Aktif</th>
                  <th className="py-2 px-3 text-right">Stock Value</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {oracleGst01.length === 0 ? (
                  <tr><td colSpan={8} className="py-8 text-center text-slate-500">Belum ada item GST01 dari upload SOH Oracle.</td></tr>
                ) : oracleGst01.map((r) => (
                  <tr key={r.itemNumber} className="hover:bg-slate-50">
                    <td className="py-2 px-3 font-mono font-bold text-[#0f2d4a]">{r.itemNumber}</td>
                    <td className="py-2 px-3">{r.description}</td>
                    <td className="py-2 px-2 text-center">{r.uom}</td>
                    <td className="py-2 px-2 text-right font-mono">{r.oracleSoh}</td>
                    <td className="py-2 px-2 text-right font-mono text-emerald-700">+{r.inQty}</td>
                    <td className="py-2 px-2 text-right font-mono text-rose-700">−{r.outQty}</td>
                    <td className="py-2 px-3 text-right font-mono font-black">{r.sohFisik}</td>
                    <td className="py-2 px-3 text-right font-mono text-emerald-700 font-bold">{formatIDR(r.stockValue)}</td>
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
