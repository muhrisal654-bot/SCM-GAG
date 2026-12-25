import PptxGenJS from 'pptxgenjs';
import type { AppState, InventoryMatrixRow, UserAccount } from '../types/warehouse';
import {
  PRIORITY_RULES,
  TYRE_SIZE_EQUIP_MAP,
  computeInventoryMatrix,
  computePRGRMetrics,
  detectTyreInfo,
  formatCompactIDR,
  formatIDR,
  getMmBucket,
  getOcBucketFromAgingDays,
  getRankFromMmBucket,
  isFuelOrSolarItem,
  isLubricantOrOilItem,
  isTyreItem,
  normSubinv,
  parseAnyDateToIso,
} from '../data/defaults';
import { DEFAULT_LUBE_STATE, computeLubeAnalytics } from './lubricantEngine';
import { DEFAULT_FUEL_STATE, computeFuelAnalytics } from './fuelEngine';

const COLORS = {
  navy: '0F2D4A',
  navyDark: '0B1F33',
  blue: '0B6BCB',
  teal: '0D9488',
  emerald: '059669',
  amber: 'D97706',
  rose: 'DC2626',
  purple: '7C3AED',
  gold: 'FACC15',
  slate900: '0F172A',
  slate700: '334155',
  slate500: '64748B',
  slate200: 'E2E8F0',
  slate100: 'F1F5F9',
  bgLight: 'F4F6F9',
  white: 'FFFFFF',
};

function addSlideHeader(
  slide: PptxGenJS.Slide,
  title: string,
  subtitle: string,
  pageNo: number,
  totalPages: number,
  syncDate: string,
  sectionTag?: string
) {
  slide.background = { color: COLORS.bgLight };

  slide.addShape('rect', {
    x: 0,
    y: 0,
    w: '100%',
    h: 0.68,
    fill: { color: COLORS.navy },
  });
  slide.addShape('rect', {
    x: 0,
    y: 0.68,
    w: 4.5,
    h: 0.04,
    fill: { color: COLORS.gold },
  });
  slide.addText(title, {
    x: 0.45,
    y: 0.09,
    w: 9.6,
    h: 0.34,
    fontFace: 'Calibri',
    fontSize: 17.5,
    bold: true,
    color: COLORS.white,
  });
  slide.addText(subtitle, {
    x: 0.45,
    y: 0.4,
    w: 10.2,
    h: 0.22,
    fontFace: 'Calibri',
    fontSize: 9.8,
    color: 'CBD5E1',
  });
  slide.addText(
    sectionTag ? `${sectionTag} · Sync ${syncDate}` : `SMA Site GAG · Sync ${syncDate}`,
    {
      x: 9.8,
      y: 0.22,
      w: 3.1,
      h: 0.26,
      fontFace: 'Calibri',
      fontSize: 9,
      align: 'right',
      color: COLORS.gold,
      bold: true,
    }
  );

  // Footer
  slide.addShape('line', {
    x: 0.45,
    y: 7.08,
    w: 12.43,
    h: 0,
    line: { color: COLORS.slate200, width: 1 },
  });
  slide.addText('PT Samudera Mulia Abadi — Warehouse & Supply Chain Control (C0013W1)', {
    x: 0.45,
    y: 7.12,
    w: 9.5,
    h: 0.24,
    fontFace: 'Calibri',
    fontSize: 8.5,
    color: COLORS.slate500,
  });
  slide.addText(`Halaman ${pageNo} / ${totalPages}`, {
    x: 10.8,
    y: 7.12,
    w: 2.08,
    h: 0.24,
    fontFace: 'Calibri',
    fontSize: 8.5,
    align: 'right',
    bold: true,
    color: COLORS.slate700,
  });
}

function addKpiBox(
  slide: PptxGenJS.Slide,
  opts: {
    x: number;
    y: number;
    w: number;
    h: number;
    label: string;
    value: string;
    sub: string;
    accent: string;
  }
) {
  slide.addShape('roundRect', {
    x: opts.x,
    y: opts.y,
    w: opts.w,
    h: opts.h,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  slide.addShape('rect', {
    x: opts.x,
    y: opts.y,
    w: 0.08,
    h: opts.h,
    fill: { color: opts.accent },
  });
  slide.addText(opts.label.toUpperCase(), {
    x: opts.x + 0.16,
    y: opts.y + 0.11,
    w: opts.w - 0.22,
    h: 0.2,
    fontFace: 'Calibri',
    fontSize: 8.2,
    bold: true,
    color: COLORS.slate500,
  });
  slide.addText(opts.value, {
    x: opts.x + 0.16,
    y: opts.y + 0.31,
    w: opts.w - 0.22,
    h: 0.38,
    fontFace: 'Calibri',
    fontSize: 17,
    bold: true,
    color: COLORS.slate900,
  });
  slide.addText(opts.sub, {
    x: opts.x + 0.16,
    y: opts.y + opts.h - 0.26,
    w: opts.w - 0.22,
    h: 0.2,
    fontFace: 'Calibri',
    fontSize: 8.2,
    color: COLORS.slate500,
  });
}

function addBridgeCallout(slide: PptxGenJS.Slide, y: number, text: string, accent: string = COLORS.blue) {
  slide.addShape('roundRect', {
    x: 0.45,
    y,
    w: 12.43,
    h: 0.38,
    rectRadius: 0.05,
    fill: { color: 'EFF6FF' },
    line: { color: 'BFDBFE', width: 0.6 },
  });
  slide.addShape('rect', {
    x: 0.45,
    y,
    w: 0.07,
    h: 0.38,
    fill: { color: accent },
  });
  slide.addText(text, {
    x: 0.62,
    y: y + 0.04,
    w: 12.1,
    h: 0.3,
    fontFace: 'Calibri',
    fontSize: 9.2,
    color: COLORS.navy,
    bold: true,
    valign: 'middle',
  });
}

export interface PptExportOptions {
  mode: 'ALL' | 'CUSTOM' | 'WEEKLY' | 'MONTHLY';
  startDate?: string;
  endDate?: string;
  label?: string;
}

export async function exportWarehousePresentationPptx(
  appState: AppState,
  currentUser?: UserAccount | null,
  options?: PptExportOptions
): Promise<string> {
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE'; // 13.333 x 7.5 in
  pptx.author = currentUser?.name || 'PT Samudera Mulia Abadi';
  pptx.company = 'PT Samudera Mulia Abadi - Site GAG';
  pptx.title = 'Laporan Eksekutif & Analisa Valuasi Persediaan WH Site GAG';

  const syncDate = appState.sohSyncDate || new Date().toISOString().slice(0, 10);
  const prgrDate = appState.prgrSyncDate || syncDate;
  const generatedAt = new Date().toLocaleString('id-ID');
  const TOTAL_PAGES = 15;
  const periodMode = options?.mode || 'ALL';
  const periodStart = options?.startDate || '';
  const periodEnd = options?.endDate || '';
  const periodLabel =
    options?.label ||
    (periodMode === 'ALL'
      ? 'Semua Periode Data'
      : `${periodMode === 'WEEKLY' ? 'Mingguan' : periodMode === 'MONTHLY' ? 'Bulanan' : 'Rentang'} (${periodStart} s/d ${periodEnd})`);
  const matchesPeriod = (dateStr?: string) => {
    if (periodMode === 'ALL' || (!periodStart && !periodEnd)) return true;
    const d = String(dateStr || '').slice(0, 10);
    if (!d) return false;
    if (periodStart && d < periodStart) return false;
    if (periodEnd && d > periodEnd) return false;
    return true;
  };

  // ==================== SHARED LIVE COMPUTATIONS ====================
  const invHubAll = computeInventoryMatrix(appState, 'HUBWH');
  const invBacAll = computeInventoryMatrix(appState, 'BACKLOG');
  const invGst01 = computeInventoryMatrix(appState, 'GST01');

  const invHub = invHubAll.filter((r) => !isLubricantOrOilItem(r) && !isFuelOrSolarItem(r));
  const invBac = invBacAll.filter((r) => !isLubricantOrOilItem(r) && !isFuelOrSolarItem(r));

  const bacByItem = new Map<string, InventoryMatrixRow>();
  for (let i = 0; i < invBac.length; i++) bacByItem.set(invBac[i].itemNumber, invBac[i]);

  const combinedRows = invHub.map((h) => {
    const b = bacByItem.get(h.itemNumber);
    const sohFisik = h.sohFisik + (b?.sohFisik || 0);
    const oracleSoh = h.oracleSoh + (b?.oracleSoh || 0);
    const discSoh = sohFisik - oracleSoh;
    const discChek: 'BALANCE' | 'PLUS' | 'MINUS' =
      discSoh === 0 ? 'BALANCE' : discSoh > 0 ? 'PLUS' : 'MINUS';
    return {
      ...h,
      sohFisik,
      oracleSoh,
      discSoh,
      discChek,
      stockValue: h.stockValue + (b?.stockValue || 0),
    };
  });

  const totalSku = combinedRows.length;
  const totalSohQty = combinedRows.reduce((s, r) => s + r.sohFisik, 0);
  const totalValue = combinedRows.reduce((s, r) => s + r.stockValue, 0);
  const balCount = combinedRows.filter((r) => r.discChek === 'BALANCE').length;
  const plusCount = combinedRows.filter((r) => r.discChek === 'PLUS').length;
  const minusCount = combinedRows.filter((r) => r.discChek === 'MINUS').length;
  const healthPct = totalSku ? Math.round((balCount / totalSku) * 1000) / 10 : 0;
  const discrepancyRiskVal = combinedRows.reduce(
    (s, r) => s + Math.abs(r.discSoh) * (Number(r.unitValue) || 0),
    0
  );

  const masterMap = new Map(
    appState.masterParts.map((p) => [String(p.itemNumber || '').trim().toUpperCase(), p])
  );

  const activeGr = appState.grTransactions.filter((g) => {
    if (g.status === 'VOID' || normSubinv(g.subinv) === 'GST01') return false;
    if (!matchesPeriod(g.date)) return false;
    const p = masterMap.get(String(g.itemNumber || '').trim().toUpperCase());
    return !isLubricantOrOilItem({ ...(p || {}), subinv: g.subinv, description: g.description });
  });
  const activeGi = appState.giTransactions.filter((g) => {
    if (g.status === 'VOID' || normSubinv(g.subinv) === 'GST01') return false;
    if (!matchesPeriod(g.date)) return false;
    const p = masterMap.get(String(g.itemNumber || '').trim().toUpperCase());
    return !isLubricantOrOilItem({ ...(p || {}), subinv: g.subinv, description: g.description });
  });

  const giQtyByItem = new Map<string, number>();
  let giTotalVal = 0;
  activeGi.forEach((g) => {
    const k = String(g.itemNumber || '').trim().toUpperCase();
    giQtyByItem.set(k, (giQtyByItem.get(k) || 0) + (Number(g.qty) || 0));
    const p = masterMap.get(k);
    giTotalVal += (Number(g.qty) || 0) * (Number(p?.unitValue) || 0);
  });

  // Fast / Slow / Dead Stock & ABC Pareto (including Top 10 by Description)
  let fastCount = 0;
  let slowCount = 0;
  let deadCount = 0;
  let fastVal = 0;
  let slowVal = 0;
  let deadVal = 0;
  const valuedEntries: Array<{
    description: string;
    sohQty: number;
    uom: string;
    val: number;
    bucket: 'FAST' | 'SLOW' | 'DEAD';
  }> = [];

  for (let i = 0; i < combinedRows.length; i++) {
    const r = combinedRows[i];
    const p = masterMap.get(String(r.itemNumber || '').trim().toUpperCase());
    const val = Math.max(0, Number(r.stockValue) || 0);
    const mc = String(p?.moveCategory || r.moveCategory || '').toUpperCase();
    let bucket: 'FAST' | 'SLOW' | 'DEAD';
    if (mc.includes('FAST')) bucket = 'FAST';
    else if (mc.includes('SLOW')) bucket = 'SLOW';
    else if (mc.includes('DEAD') || mc.includes('NON') || mc.includes('OBSOLETE')) bucket = 'DEAD';
    else {
      const giOut = giQtyByItem.get(String(r.itemNumber || '').trim().toUpperCase()) || 0;
      bucket = giOut >= 3 ? 'FAST' : giOut > 0 ? 'SLOW' : 'DEAD';
    }
    if (val > 0) {
      valuedEntries.push({
        description: (p?.description || r.description || 'TANPA DESKRIPSI').trim(),
        sohQty: Math.max(0, Number(r.sohFisik) || 0),
        uom: p?.uom || r.uom || 'EA',
        val,
        bucket,
      });
    }
    if (bucket === 'FAST') {
      fastCount++;
      fastVal += val;
    } else if (bucket === 'SLOW') {
      slowCount++;
      slowVal += val;
    } else {
      deadCount++;
      deadVal += val;
    }
  }
  const fsdValTotal = fastVal + slowVal + deadVal;
  const pct = (a: number, b: number) => (b > 0 ? Math.round((a / b) * 1000) / 10 : 0);

  valuedEntries.sort((a, b) => b.val - a.val);
  const posTotal = valuedEntries.reduce((s, e) => s + e.val, 0);
  let aCount = 0, bCount = 0, cCount = 0, aVal = 0, bVal = 0, cVal = 0, running = 0;
  const top10Abc: Array<{
    rank: number;
    description: string;
    abcClass: 'A' | 'B' | 'C';
    moveStatus: 'FAST' | 'SLOW' | 'DEAD';
    sohQty: number;
    uom: string;
    val: number;
    sharePct: number;
    cumPct: number;
  }> = [];

  for (let i = 0; i < valuedEntries.length; i++) {
    const e = valuedEntries[i];
    const share = posTotal > 0 ? running / posTotal : 0;
    let abcClass: 'A' | 'B' | 'C';
    if (i === 0 || share < 0.8) {
      abcClass = 'A';
      aCount++;
      aVal += e.val;
    } else if (share < 0.95) {
      abcClass = 'B';
      bCount++;
      bVal += e.val;
    } else {
      abcClass = 'C';
      cCount++;
      cVal += e.val;
    }
    running += e.val;
    if (i < 10) {
      top10Abc.push({
        rank: i + 1,
        description: e.description,
        abcClass,
        moveStatus: e.bucket,
        sohQty: e.sohQty,
        uom: e.uom,
        val: e.val,
        sharePct: pct(e.val, posTotal),
        cumPct: pct(running, posTotal),
      });
    }
  }
  const aPct = pct(aVal, posTotal);
  const bPct = pct(bVal, posTotal);
  const cPct = pct(cVal, posTotal);

  // Healthcare Aging Matrix (RANK x MM x OC1-OC5)
  const refIso = /^\d{4}-\d{2}-\d{2}$/.test(syncDate) ? syncDate : new Date().toISOString().slice(0, 10);
  const refMs = Date.parse(`${refIso}T00:00:00Z`);
  const cutoff12mMs = refMs - 365 * 86400000;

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

  const rankDefs: Array<{ rank: 'A' | 'B' | 'C' | 'D' | 'E' | 'F'; mmLabel: '11-12' | '8-10' | '6-7' | '4-5' | '1-3' | '0' }> = [
    { rank: 'A', mmLabel: '11-12' },
    { rank: 'B', mmLabel: '8-10' },
    { rank: 'C', mmLabel: '6-7' },
    { rank: 'D', mmLabel: '4-5' },
    { rank: 'E', mmLabel: '1-3' },
    { rank: 'F', mmLabel: '0' },
  ];
  const ocCols: Array<{ key: 'OC1' | 'OC2' | 'OC3' | 'OC4' | 'OC5'; label: string }> = [
    { key: 'OC1', label: 'OC1 (1-3 Bln)' },
    { key: 'OC2', label: 'OC2 (4-6 Bln)' },
    { key: 'OC3', label: 'OC3 (7-9 Bln)' },
    { key: 'OC4', label: 'OC4 (10-12 Bln)' },
    { key: 'OC5', label: 'OC5 (>12 Bln)' },
  ];

  const healthMatrix: Record<string, Record<string, number>> = {};
  rankDefs.forEach((rr) => {
    healthMatrix[rr.rank] = { OC1: 0, OC2: 0, OC3: 0, OC4: 0, OC5: 0 };
  });
  const healthColTotals: Record<string, number> = { OC1: 0, OC2: 0, OC3: 0, OC4: 0, OC5: 0 };
  let healthGrandTotal = 0;

  combinedRows.forEach((r) => {
    if (r.stockValue <= 0 && r.sohFisik <= 0) return;
    const key = String(r.itemNumber || '').trim().toUpperCase();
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
        agingDays = mmBucket === '0' ? 400 : 120;
      }
    }

    const oc = getOcBucketFromAgingDays(agingDays);
    const val = Math.max(0, Number(r.stockValue) || 0);
    healthMatrix[rank][oc] += val;
    healthColTotals[oc] += val;
    healthGrandTotal += val;
  });

  const healthySum = ocCols.reduce(
    (s, c) => s + healthMatrix.A[c.key] + healthMatrix.B[c.key] + healthMatrix.C[c.key],
    0
  );
  const deadAgingSum = healthMatrix.F.OC5;
  const watchSum = Math.max(0, healthGrandTotal - healthySum - deadAgingSum);

  // Top 10 Commodity & Dept GR vs GI
  const commTotals: Record<string, number> = {};
  combinedRows.forEach((r) => {
    const p = masterMap.get(String(r.itemNumber || '').trim().toUpperCase());
    const name =
      (p?.commodity || r.commodity || p?.materialCategoryDesc || p?.inventoryCatalogue || p?.catalogue || 'LAINNYA')
        .trim()
        .toUpperCase() || 'LAINNYA';
    commTotals[name] = (commTotals[name] || 0) + (Number(r.stockValue) || 0);
  });
  const top10Comm = Object.entries(commTotals)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 10);

  const deptGr: Record<string, number> = {};
  const deptGi: Record<string, number> = {};
  activeGr.forEach((g) => {
    const d = (g.dept || 'LAINNYA').trim().toUpperCase() || 'LAINNYA';
    const p = masterMap.get(String(g.itemNumber || '').trim().toUpperCase());
    const v = Number(g.price) > 0 ? Number(g.price) : (Number(g.qty) || 0) * (Number(p?.unitValue) || 0);
    deptGr[d] = (deptGr[d] || 0) + v;
  });
  activeGi.forEach((g) => {
    const d = (g.dept || 'LAINNYA').trim().toUpperCase() || 'LAINNYA';
    const p = masterMap.get(String(g.itemNumber || '').trim().toUpperCase());
    deptGi[d] = (deptGi[d] || 0) + (Number(g.qty) || 0) * (Number(p?.unitValue) || 0);
  });
  const topDepts = Array.from(new Set([...Object.keys(deptGr), ...Object.keys(deptGi)]))
    .sort((a, b) => Math.max(deptGr[b] || 0, deptGi[b] || 0) - Math.max(deptGr[a] || 0, deptGi[a] || 0))
    .slice(0, 6);

  // PR-GR & PO Open
  const prgrMetrics = computePRGRMetrics(appState);
  const openLines = prgrMetrics.filter((l) => l.isOpen);
  const uniqueOpenPO = new Set(openLines.map((l) => l.poNumber)).size;
  const openPoVal = openLines.reduce((s, l) => s + (Number(l.openValue) || 0), 0);
  const overdueLines = openLines.filter((l) => l.actualLeadDays > l.targetDays).length;
  const ltTotal = prgrMetrics.length;
  const ltAch = prgrMetrics.filter((l) => l.slaStatus === 'ACHIEVE').length;
  const ltAchPct = ltTotal ? Math.round((ltAch / ltTotal) * 1000) / 10 : 0;
  const ltAvgDays = ltTotal
    ? (prgrMetrics.reduce((s, l) => s + l.actualLeadDays, 0) / ltTotal).toFixed(1)
    : '0.0';

  // Backlog stats
  const backlogGrs = appState.grTransactions.filter(
    (g) => g.status !== 'VOID' && normSubinv(g.subinv) === 'BACKLOG'
  );
  const activeGiAll = appState.giTransactions.filter((g) => g.status !== 'VOID');
  let bacActiveCount = 0;
  let bacPartialCount = 0;
  let bacClosedCount = 0;
  let bacActiveVal = 0;
  backlogGrs.forEach((gr) => {
    const msrKey = String(gr.msrNumber || '').trim().toUpperCase();
    const itemKey = String(gr.itemNumber || '').trim().toUpperCase();
    const issuedQty = activeGiAll.reduce((s, gi) => {
      if (String(gi.itemNumber || '').trim().toUpperCase() !== itemKey) return s;
      const giDoc = String(gi.docNumber || '').trim().toUpperCase();
      const giRem = String(gi.remarks || '').trim().toUpperCase();
      if (msrKey && (giDoc === msrKey || giRem.includes(msrKey))) {
        return s + (Number(gi.qty) || 0);
      }
      return s;
    }, 0);
    const actQty = Number(gr.qty) || 0;
    const p = masterMap.get(itemKey);
    const unitPrice = Number(gr.price) > 0 && actQty > 0 ? Number(gr.price) / actQty : Number(p?.unitValue) || 0;
    if (actQty > 0 && issuedQty >= actQty) bacClosedCount++;
    else if (issuedQty > 0) {
      bacPartialCount++;
      bacActiveVal += Math.max(0, actQty - issuedQty) * unitPrice;
    } else {
      bacActiveCount++;
      bacActiveVal += actQty * unitPrice;
    }
  });

  // Lubricant GST01
  const lubQty = invGst01.reduce((s, r) => s + r.sohFisik, 0);
  const lubVal = invGst01.reduce((s, r) => s + r.stockValue, 0);
  const lubGrTx = appState.grTransactions.filter((g) => g.status !== 'VOID' && normSubinv(g.subinv) === 'GST01').length;
  const lubGiTx = appState.giTransactions.filter((g) => g.status !== 'VOID' && normSubinv(g.subinv) === 'GST01').length;

  // Tyre Analytics
  const tyreCfg = appState.tyreConfig || {};
  const hubByItemMap = new Map<string, InventoryMatrixRow>();
  for (let i = 0; i < invHubAll.length; i++) {
    hubByItemMap.set(String(invHubAll[i].itemNumber || '').trim().toUpperCase(), invHubAll[i]);
  }
  const tyreSizeAgg = new Map<string, { size: string; equipment: string; soh: number; defaultPlan: number }>();
  TYRE_SIZE_EQUIP_MAP.forEach((m) => {
    const custom = tyreCfg[`SIZE:${m.size}`];
    tyreSizeAgg.set(m.size, {
      size: m.size,
      equipment: custom?.equipment || m.equipment,
      soh: 0,
      defaultPlan: m.defaultPlan,
    });
  });
  const partToTyreSize = new Map<string, string>();
  appState.masterParts.filter((p) => isTyreItem(p)).forEach((p) => {
    const key = String(p.itemNumber || '').trim().toUpperCase();
    const info = detectTyreInfo(`${p.itemNumber} ${p.description} ${p.longDescription || ''}`);
    const size = tyreCfg[key]?.size || info?.size || 'TYRE LAINNYA';
    const equipment = tyreCfg[key]?.equipment || info?.equipment || 'EQUIPMENT SITE';
    partToTyreSize.set(key, size);
    if (!tyreSizeAgg.has(size)) {
      tyreSizeAgg.set(size, { size, equipment, soh: 0, defaultPlan: info?.defaultPlan || 2 });
    }
    const inv = hubByItemMap.get(key);
    const endQty = Number(inv?.sohFisik ?? p.startHubwh) || 0;
    tyreSizeAgg.get(size)!.soh += Math.max(0, endQty);
  });
  const tyreReadinessRows = Array.from(tyreSizeAgg.values()).map((entry) => {
    const sc = tyreCfg[`SIZE:${entry.size}`];
    const planMntc = sc?.planMntc !== undefined ? Number(sc.planMntc) : entry.defaultPlan;
    const min = sc?.min !== undefined ? Number(sc.min) : Math.max(2, planMntc * 2);
    const max = sc?.max !== undefined ? Number(sc.max) : Math.max(min + 2, planMntc * 3);
    const readinessPct = min > 0 ? Math.round((entry.soh / min) * 100) : entry.soh > 0 ? 100 : 0;
    const status: 'SAFE' | 'SHORT' | 'CRITICAL' =
      readinessPct >= 100 ? 'SAFE' : readinessPct >= 50 ? 'SHORT' : 'CRITICAL';
    return { size: entry.size, equipment: entry.equipment, soh: entry.soh, planMntc, min, max, readinessPct, status };
  });
  const tyreTotalSoh = tyreReadinessRows.reduce((s, r) => s + r.soh, 0);
  const tyreSafe = tyreReadinessRows.filter((r) => r.status === 'SAFE').length;
  const tyreShort = tyreReadinessRows.filter((r) => r.status === 'SHORT').length;
  const tyreCrit = tyreReadinessRows.filter((r) => r.status === 'CRITICAL').length;

  const tyreYear = (periodEnd || syncDate || new Date().toISOString()).slice(0, 4);
  const monthLabels = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
  const consBySize = new Map<string, number[]>();
  const recvBySize = new Map<string, number[]>();
  tyreReadinessRows.forEach((r) => {
    consBySize.set(r.size, new Array(12).fill(0));
    recvBySize.set(r.size, new Array(12).fill(0));
  });
  const grandOutM = new Array(12).fill(0);
  const grandInM = new Array(12).fill(0);

  appState.giTransactions.forEach((g) => {
    if (g.status === 'VOID' || normSubinv(g.subinv) === 'GST01') return;
    const key = String(g.itemNumber || '').trim().toUpperCase();
    let size = partToTyreSize.get(key);
    if (!size && isTyreItem({ itemNumber: g.itemNumber, description: g.description })) {
      size = detectTyreInfo(`${g.itemNumber} ${g.description}`)?.size || 'TYRE LAINNYA';
    }
    if (!size) return;
    const iso = parseAnyDateToIso(g.date);
    if (!iso || iso.slice(0, 4) !== tyreYear) return;
    const mIdx = parseInt(iso.slice(5, 7), 10) - 1;
    if (mIdx < 0 || mIdx > 11) return;
    if (!consBySize.has(size)) consBySize.set(size, new Array(12).fill(0));
    const qty = Number(g.qty) || 0;
    consBySize.get(size)![mIdx] += qty;
    grandOutM[mIdx] += qty;
  });
  appState.grTransactions.forEach((g) => {
    if (g.status === 'VOID' || normSubinv(g.subinv) === 'GST01') return;
    const key = String(g.itemNumber || '').trim().toUpperCase();
    let size = partToTyreSize.get(key);
    if (!size && isTyreItem({ itemNumber: g.itemNumber, description: g.description })) {
      size = detectTyreInfo(`${g.itemNumber} ${g.description}`)?.size || 'TYRE LAINNYA';
    }
    if (!size) return;
    const iso = parseAnyDateToIso(g.date);
    if (!iso || iso.slice(0, 4) !== tyreYear) return;
    const mIdx = parseInt(iso.slice(5, 7), 10) - 1;
    if (mIdx < 0 || mIdx > 11) return;
    if (!recvBySize.has(size)) recvBySize.set(size, new Array(12).fill(0));
    const qty = Number(g.qty) || 0;
    recvBySize.get(size)![mIdx] += qty;
    grandInM[mIdx] += qty;
  });

  // Live Lubricant & Fuel Module Analytics
  const lubeState = appState.lubricantData || DEFAULT_LUBE_STATE;
  const lubeAnalytics = computeLubeAnalytics(lubeState, periodStart || undefined, periodEnd || undefined);
  const fuelState = appState.fuelData || DEFAULT_FUEL_STATE;
  const fuelMonthParam = periodMode === 'ALL' ? 'ALL' : (periodStart ? periodStart.slice(0, 7) : fuelState.reportMonth);
  const fuelAnalytics = computeFuelAnalytics(fuelState, fuelMonthParam);

  // ==================== SLIDE 1: COVER ====================
  const s1 = pptx.addSlide();
  s1.background = { color: COLORS.navyDark };
  s1.addShape('rect', { x: 0, y: 0, w: 0.22, h: 7.5, fill: { color: COLORS.gold } });
  s1.addShape('rect', { x: 9.8, y: 0, w: 3.53, h: 7.5, fill: { color: COLORS.navy } });
  s1.addShape('rect', { x: 0.85, y: 1.45, w: 1.6, h: 0.08, fill: { color: COLORS.gold } });
  s1.addText('PT SAMUDERA MULIA ABADI', {
    x: 0.85,
    y: 1.68,
    w: 8.4,
    h: 0.42,
    fontFace: 'Calibri',
    fontSize: 16,
    bold: true,
    color: COLORS.gold,
  });
  s1.addText('Laporan Eksekutif & Arah\nPerubahan Persediaan WH', {
    x: 0.85,
    y: 2.25,
    w: 8.6,
    h: 1.85,
    fontFace: 'Calibri',
    fontSize: 38,
    bold: true,
    color: COLORS.white,
    lineSpacingMultiple: 1.15,
  });
  s1.addText('Site GAG (C0013W1) · Dari Diagnosa Valuasi Menuju Efisiensi Modal & Kesiapan Operasi', {
    x: 0.85,
    y: 4.3,
    w: 8.6,
    h: 0.45,
    fontFace: 'Calibri',
    fontSize: 13.5,
    color: 'CBD5E1',
  });

  addKpiBox(s1, {
    x: 10.2,
    y: 1.65,
    w: 2.75,
    h: 1.05,
    label: 'Inventory Value',
    value: formatCompactIDR(totalValue),
    sub: `${totalSku.toLocaleString('id-ID')} SKU (excl. GST01)`,
    accent: COLORS.emerald,
  });
  addKpiBox(s1, {
    x: 10.2,
    y: 2.95,
    w: 2.75,
    h: 1.05,
    label: 'Dead Stock (F–OC5)',
    value: `${pct(deadAgingSum, healthGrandTotal).toFixed(1)}%`,
    sub: formatCompactIDR(deadAgingSum),
    accent: COLORS.rose,
  });
  addKpiBox(s1, {
    x: 10.2,
    y: 4.25,
    w: 2.75,
    h: 1.05,
    label: 'SLA Lead Time OTIF',
    value: `${ltAchPct}%`,
    sub: `Avg ${ltAvgDays} Hari · ${uniqueOpenPO} PO Open`,
    accent: COLORS.blue,
  });

  s1.addText(
    `Periode Laporan: ${periodLabel}\nSync SOH: ${syncDate}   |   Data PR-GR: ${prgrDate}\nDisusun oleh: ${currentUser?.name || 'Admin Warehouse'}   |   Dicetak: ${generatedAt}`,
    {
      x: 0.85,
      y: 6.08,
      w: 8.5,
      h: 0.72,
      fontFace: 'Calibri',
      fontSize: 10.5,
      color: '94A3B8',
      lineSpacingMultiple: 1.35,
    }
  );

  // Shared card/top10 metrics used across slides
  const cardW = 2.95;
  const cardGap = 0.21;
  const top10TotalVal = top10Abc.reduce((s, r) => s + r.val, 0);
  const top10SharePct = pct(top10TotalVal, posTotal);

  // ==================== SLIDE 2: TUJUAN, ALUR CERITA & KPI UTAMA ====================
  const s2 = pptx.addSlide();
  addSlideHeader(
    s2,
    'Tujuan Laporan, Alur Analisa & KPI Utama',
    'Urutan eksekutif: Fluid & Fuel terlebih dahulu, dilanjutkan diagnosa Inventory, hingga kontrol Expedite & Perubahan',
    2,
    TOTAL_PAGES,
    syncDate,
    '01 · TUJUAN'
  );

  // 4-step connected storyline flow strip (Lubricant & Fuel -> Inventory -> Expedite -> Action)
  const pillars = [
    { no: '01', title: 'Lubricant & Fuel', desc: 'Fluid Lube GST01 & BBM 15 Tangki', color: COLORS.teal, slides: 'Slide 3–4' },
    { no: '02', title: 'Diagnosa Inventory', desc: 'IRA, F/S/D, Pareto, Aging & Tyre', color: COLORS.blue, slides: 'Slide 5–13' },
    { no: '03', title: 'Expedite & SLA PO', desc: 'Lead Time GR & PO Open Overdue', color: COLORS.amber, slides: 'Slide 14' },
    { no: '04', title: 'Aksi Perubahan', desc: 'Roadmap Perbaikan Terukur', color: COLORS.emerald, slides: 'Slide 15' },
  ];
  pillars.forEach((p, idx) => {
    const px = 0.45 + idx * 3.16;
    s2.addShape('roundRect', {
      x: px,
      y: 0.92,
      w: 2.95,
      h: 0.85,
      rectRadius: 0.06,
      fill: { color: COLORS.white },
      line: { color: p.color, width: 1.1 },
    });
    s2.addShape('rect', { x: px, y: 0.92, w: 0.09, h: 0.85, fill: { color: p.color } });
    s2.addText(`${p.no} · ${p.title}`, {
      x: px + 0.16,
      y: 1.0,
      w: 2.1,
      h: 0.24,
      fontFace: 'Calibri',
      fontSize: 10,
      bold: true,
      color: COLORS.slate900,
    });
    s2.addText(p.slides, {
      x: px + 2.05,
      y: 1.0,
      w: 0.8,
      h: 0.24,
      fontFace: 'Calibri',
      fontSize: 8.5,
      bold: true,
      align: 'right',
      color: p.color,
    });
    s2.addText(p.desc, {
      x: px + 0.16,
      y: 1.3,
      w: 2.65,
      h: 0.36,
      fontFace: 'Calibri',
      fontSize: 9.2,
      color: COLORS.slate500,
    });
  });

  const row1Y = 1.98;
  addKpiBox(s2, {
    x: 0.45,
    y: row1Y,
    w: cardW,
    h: 1.08,
    label: 'Total Inventory Value',
    value: formatCompactIDR(totalValue),
    sub: `${totalSohQty.toLocaleString('id-ID')} Unit (${totalSku} SKU)`,
    accent: COLORS.emerald,
  });
  addKpiBox(s2, {
    x: 0.45 + (cardW + cardGap),
    y: row1Y,
    w: cardW,
    h: 1.08,
    label: 'Stock Health (IRA)',
    value: `${healthPct}%`,
    sub: `${balCount} Balance · ${minusCount} Minus`,
    accent: COLORS.blue,
  });
  addKpiBox(s2, {
    x: 0.45 + (cardW + cardGap) * 2,
    y: row1Y,
    w: cardW,
    h: 1.08,
    label: 'Outstanding PO Open',
    value: `${uniqueOpenPO} PO`,
    sub: `${openLines.length} Line · ${formatCompactIDR(openPoVal)}`,
    accent: COLORS.teal,
  });
  addKpiBox(s2, {
    x: 0.45 + (cardW + cardGap) * 3,
    y: row1Y,
    w: cardW,
    h: 1.08,
    label: 'SLA OTIF Achievement',
    value: `${ltAchPct}%`,
    sub: `Avg ${ltAvgDays} Hari (${ltAch}/${ltTotal})`,
    accent: COLORS.purple,
  });

  const valRows = [
    [
      { text: 'Komponen Valuasi', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white } },
      { text: 'Nilai (Rp)', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'right' } },
      { text: 'Porsi / Volume', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'Tujuan Perubahan', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white } },
    ],
    [
      'Fast Moving Capital',
      { text: formatIDR(fastVal), options: { align: 'right' } },
      { text: `${pct(fastVal, fsdValTotal).toFixed(1)}% (${fastCount} SKU)`, options: { align: 'center' } },
      'Jaga ketersediaan & cegah stockout via Min-Max SOP.',
    ],
    [
      'Slow / Dead Stock (Idle)',
      { text: formatIDR(slowVal + deadVal), options: { align: 'right', color: COLORS.rose, bold: true } },
      { text: `${pct(slowVal + deadVal, fsdValTotal).toFixed(1)}% (${slowCount + deadCount} SKU)`, options: { align: 'center' } },
      'Tekan modal mengendap melalui substitusi & transfer.',
    ],
    [
      'Discrepancy Risk (|Selisih|)',
      { text: formatIDR(discrepancyRiskVal), options: { align: 'right', color: COLORS.amber, bold: true } },
      { text: `${plusCount + minusCount} SKU Selisih`, options: { align: 'center' } },
      'Capai akurasi catatan Oracle >= 95% BALANCE.',
    ],
    [
      'Inbound PO Open (In-Transit)',
      { text: formatIDR(openPoVal), options: { align: 'right' } },
      { text: `${overdueLines} Line Overdue`, options: { align: 'center' } },
      'Turunkan keterlambatan pengiriman supplier (Expedite).',
    ],
    [
      'Backlog & Konsumsi GI',
      { text: formatIDR(bacActiveVal + giTotalVal), options: { align: 'right' } },
      { text: `${bacActiveCount + bacPartialCount} Bac Aktif · ${activeGi.length} GI`, options: { align: 'center' } },
      'Percepat pemasangan Backlog & efisiensi burn-rate.',
    ],
  ];
  s2.addTable(valRows as PptxGenJS.TableRow[], {
    x: 0.45,
    y: 3.3,
    w: 12.43,
    colW: [3.1, 2.4, 2.3, 4.63],
    fontSize: 9.8,
    fontFace: 'Calibri',
    border: { type: 'solid', pt: 0.5, color: COLORS.slate200 },
    rowH: 0.48,
    valign: 'middle',
    fill: { color: COLORS.white },
  });

  addBridgeCallout(
    s2,
    6.48,
    'Alur Laporan: Dimulai dari kesiapan Fluid Lubricant & Fuel (→ Slide 3–4), dilanjutkan audit Inventory (→ Slide 5–13), dan ditutup Expedite PO Open (→ Slide 14).',
    COLORS.blue
  );

  // ==================== SLIDE 3: MONITORING FLUID & LUBE (GST01) ====================
  const s3Lube = pptx.addSlide();
  addSlideHeader(
    s3Lube,
    'Monitoring Fluid & Lubricant Overview (GST01)',
    'Pemisahan STOCK vs Consignment (CSG), kesiapan kategori pelumas (tanpa AdBlue), Plan vs Actual konsumsi & SRP',
    3,
    TOTAL_PAGES,
    syncDate,
    '02 · FLUID & LUBE'
  );

  addKpiBox(s3Lube, {
    x: 0.45,
    y: 0.94,
    w: 2.95,
    h: 0.94,
    label: 'Total SOH Fluid & Lube',
    value: `${lubeAnalytics.totalSohDrum.toLocaleString('id-ID')} DRUM`,
    sub: `Stock ${lubeAnalytics.totalStockDrum.toLocaleString('id-ID')} · CSG ${lubeAnalytics.totalCsgDrum.toLocaleString('id-ID')}`,
    accent: COLORS.teal,
  });
  addKpiBox(s3Lube, {
    x: 3.61,
    y: 0.94,
    w: 2.95,
    h: 0.94,
    label: 'SOH Value (Last GR)',
    value: formatCompactIDR(lubeAnalytics.totalSohValue),
    sub: `IN ${lubeAnalytics.totalReceivedDrum} DR · OUT ${lubeAnalytics.totalTransferDrum} DR`,
    accent: COLORS.emerald,
  });
  addKpiBox(s3Lube, {
    x: 6.77,
    y: 0.94,
    w: 2.95,
    h: 0.94,
    label: 'Overall Readiness',
    value: `${lubeAnalytics.overallReadinessPct}%`,
    sub: `${lubeAnalytics.shortCount} Short · ${lubeAnalytics.criticalCount} Critical`,
    accent: COLORS.blue,
  });
  addKpiBox(s3Lube, {
    x: 9.93,
    y: 0.94,
    w: 2.95,
    h: 0.94,
    label: 'Plan vs Actual & SRP',
    value: `${lubeAnalytics.onPlanCount}/${lubeAnalytics.categoryRows.length} On Plan`,
    sub: `SRP Req: ${lubeAnalytics.totalSrpReqDrum} DRUM`,
    accent: COLORS.amber,
  });

  const lubeCats = lubeAnalytics.categoryRows.slice(0, 10);
  s3Lube.addShape('roundRect', {
    x: 0.45,
    y: 2.02,
    w: 5.75,
    h: 4.3,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  s3Lube.addText('Plan vs Actual Consumption (DRUM)', {
    x: 0.65,
    y: 2.16,
    w: 5.3,
    h: 0.28,
    fontFace: 'Calibri',
    fontSize: 12,
    bold: true,
    color: COLORS.navy,
  });
  s3Lube.addChart(
    pptx.ChartType.bar,
    [
      {
        name: 'Plan (Drum)',
        labels: lubeCats.length ? lubeCats.map((c) => c.category.slice(0, 14)) : ['(Kosong)'],
        values: lubeCats.length ? lubeCats.map((c) => Math.round(c.planDrum)) : [0],
      },
      {
        name: 'Actual OUT (Drum)',
        labels: lubeCats.length ? lubeCats.map((c) => c.category.slice(0, 14)) : ['(Kosong)'],
        values: lubeCats.length ? lubeCats.map((c) => Math.round(c.outDrum)) : [0],
      },
    ],
    {
      x: 0.6,
      y: 2.5,
      w: 5.45,
      h: 3.68,
      barDir: 'col',
      showLegend: true,
      legendPos: 't',
      chartColors: [COLORS.blue, COLORS.amber],
    }
  );

  const lubeTableRows = [
    [
      { text: 'Kategori Fluid & Lube', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white } },
      { text: 'SOH', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'Min', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'Ready%', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'IN / OUT', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'Status', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
    ],
    ...(lubeCats.length
      ? lubeCats.map((c) => [
          { text: c.category.slice(0, 28), options: { bold: true, color: COLORS.slate900 } },
          { text: `${c.closingDrum} DR`, options: { align: 'center', bold: true } },
          { text: String(Math.round(c.minDrum)), options: { align: 'center' } },
          { text: `${c.readinessPct}%`, options: { align: 'center', bold: true, color: c.readinessPct >= 100 ? COLORS.emerald : c.readinessPct >= 50 ? COLORS.amber : COLORS.rose } },
          { text: `+${c.inDrum} / -${c.outDrum}`, options: { align: 'center' } },
          { text: c.consumptionStatus, options: { align: 'center', bold: true, color: c.consumptionStatus === 'ON PLAN' ? COLORS.emerald : c.consumptionStatus === 'OVER' ? COLORS.rose : COLORS.blue } },
        ])
      : [[{ text: 'Belum ada data Monitoring Fluid & Lube (unggah workbook Excel untuk sinkron).', options: { colspan: 6, align: 'center', color: COLORS.slate500 } }]]),
  ];
  s3Lube.addTable(lubeTableRows as PptxGenJS.TableRow[], {
    x: 6.35,
    y: 2.02,
    w: 6.53,
    colW: [2.45, 0.78, 0.65, 0.85, 0.9, 0.9],
    fontSize: 8.5,
    fontFace: 'Calibri',
    border: { type: 'solid', pt: 0.5, color: COLORS.slate200 },
    rowH: 0.36,
    valign: 'middle',
    fill: { color: COLORS.white },
  });

  addBridgeCallout(
    s3Lube,
    6.48,
    `Ringkasan Lubricant: ${lubeAnalytics.underCount} Under Plan · ${lubeAnalytics.onPlanCount} On Plan · ${lubeAnalytics.overCount} Over Plan. Berikutnya analisa Fuel & Solar Site GAG (→ Slide 4).`,
    COLORS.teal
  );

  // ==================== SLIDE 4: FUEL MANAGEMENT OVERVIEW ====================
  const s4Fuel = pptx.addSlide();
  addSlideHeader(
    s4Fuel,
    'Fuel Management Overview — Daily, 15 Tangki & Fuel Ratio',
    'Kapasitas tangki GCT/GFT, Usable vs Dead Stock, konsumsi per Opr. Category, Shift I/II & Fuel Ratio (L/WMT)',
    4,
    TOTAL_PAGES,
    syncDate,
    '03 · FUEL CONTROL'
  );

  const fTotalShift = Math.max(1, fuelAnalytics.totalDayShiftL + fuelAnalytics.totalNightShiftL);
  const fDayPct = Math.round((fuelAnalytics.totalDayShiftL / fTotalShift) * 100);
  addKpiBox(s4Fuel, {
    x: 0.45,
    y: 0.94,
    w: 2.95,
    h: 0.94,
    label: 'Refueling Periode Ini',
    value: `${fuelAnalytics.totalRefuelingL.toLocaleString('id-ID')} L`,
    sub: `${formatCompactIDR(fuelAnalytics.totalRefuelingValue)} · Avg ${fuelAnalytics.avgDailyL.toLocaleString('id-ID')} L/hr`,
    accent: COLORS.blue,
  });
  addKpiBox(s4Fuel, {
    x: 3.61,
    y: 0.94,
    w: 2.95,
    h: 0.94,
    label: 'Total SOH (15 Tangki)',
    value: `${fuelAnalytics.totalSohL.toLocaleString('id-ID')} L`,
    sub: `Usable ${fuelAnalytics.totalUsableL.toLocaleString('id-ID')} L · Dead ${fuelAnalytics.totalDeadStockL.toLocaleString('id-ID')} L`,
    accent: COLORS.emerald,
  });
  addKpiBox(s4Fuel, {
    x: 6.77,
    y: 0.94,
    w: 2.95,
    h: 0.94,
    label: 'Readiness Stock Solar',
    value: `${fuelAnalytics.readinessDays} Hari`,
    sub: `Min Stock ${fuelAnalytics.minStockL.toLocaleString('id-ID')} L · Cap ${fuelAnalytics.utilizationPct}%`,
    accent: fuelAnalytics.readinessDays >= fuelState.minReadinessDays ? COLORS.emerald : COLORS.rose,
  });
  addKpiBox(s4Fuel, {
    x: 9.93,
    y: 0.94,
    w: 2.95,
    h: 0.94,
    label: 'Fuel Ratio & Shift Split',
    value: `${fuelAnalytics.fuelRatio.actualRatio.toFixed(2)} L/WMT`,
    sub: `Day ${fDayPct}% / Night ${100 - fDayPct}%`,
    accent: COLORS.amber,
  });

  s4Fuel.addShape('roundRect', {
    x: 0.45,
    y: 2.02,
    w: 5.75,
    h: 4.3,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  s4Fuel.addText('Konsumsi Refueling per Opr. Category (Liter)', {
    x: 0.65,
    y: 2.16,
    w: 5.3,
    h: 0.28,
    fontFace: 'Calibri',
    fontSize: 12,
    bold: true,
    color: COLORS.navy,
  });
  s4Fuel.addChart(
    pptx.ChartType.bar,
    [
      {
        name: 'Refueling (Liter)',
        labels: fuelAnalytics.oprBreakdown.map((o) => o.category),
        values: fuelAnalytics.oprBreakdown.map((o) => Math.round(o.qtyL)),
      },
    ],
    {
      x: 0.6,
      y: 2.5,
      w: 5.45,
      h: 3.68,
      barDir: 'bar',
      showLegend: false,
      showValue: true,
      chartColors: [COLORS.blue],
      dataLabelFontSize: 9,
    }
  );

  const siteTableRows = [
    [
      { text: 'Site / Ringkasan', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white } },
      { text: 'Cap Aktif (L)', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'right' } },
      { text: 'SOH (L)', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'right' } },
      { text: 'Util %', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'Avg/Hr', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'right' } },
      { text: 'Readiness', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
    ],
    ...fuelAnalytics.siteRows.map((sr) => [
      { text: sr.site, options: { bold: true, color: sr.site.includes('GAG') ? COLORS.blue : COLORS.slate900 } },
      { text: sr.activeCapacityL.toLocaleString('id-ID'), options: { align: 'right' } },
      { text: sr.currentSohL.toLocaleString('id-ID'), options: { align: 'right', bold: true } },
      { text: `${sr.utilizePct}%`, options: { align: 'center' } },
      { text: sr.avgDailyL.toLocaleString('id-ID'), options: { align: 'right' } },
      { text: `${sr.actualReadinessDays} hr`, options: { align: 'center', bold: true, color: COLORS.emerald } },
    ]),
  ];
  s4Fuel.addTable(siteTableRows as PptxGenJS.TableRow[], {
    x: 6.38,
    y: 2.02,
    w: 6.5,
    colW: [1.65, 1.15, 1.1, 0.75, 0.95, 0.9],
    fontSize: 8.8,
    fontFace: 'Calibri',
    border: { type: 'solid', pt: 0.5, color: COLORS.slate200 },
    rowH: 0.4,
    valign: 'middle',
    fill: { color: COLORS.white },
  });

  const topTanks = fuelAnalytics.tanks.slice(0, 7);
  const tankRowsTable = [
    [
      { text: 'Tangki', options: { bold: true, fill: { color: '163D61' }, color: COLORS.white } },
      { text: 'Kapasitas (L)', options: { bold: true, fill: { color: '163D61' }, color: COLORS.white, align: 'right' } },
      { text: 'SOH (L)', options: { bold: true, fill: { color: '163D61' }, color: COLORS.white, align: 'right' } },
      { text: 'Usable (L)', options: { bold: true, fill: { color: '163D61' }, color: COLORS.white, align: 'right' } },
      { text: 'Dead Stock', options: { bold: true, fill: { color: '163D61' }, color: COLORS.white, align: 'right' } },
    ],
    ...(topTanks.length
      ? topTanks.map((t) => [
          { text: t.tankCode, options: { bold: true, color: COLORS.navy } },
          { text: t.capacityL.toLocaleString('id-ID'), options: { align: 'right' } },
          { text: t.sohL.toLocaleString('id-ID'), options: { align: 'right', bold: true } },
          { text: t.usableL.toLocaleString('id-ID'), options: { align: 'right', color: COLORS.emerald, bold: true } },
          { text: t.deadStockL.toLocaleString('id-ID'), options: { align: 'right', color: COLORS.slate500 } },
        ])
      : [[{ text: 'Belum ada data 15 Tangki Fuel.', options: { colspan: 5, align: 'center', color: COLORS.slate500 } }]]),
  ];
  s4Fuel.addTable(tankRowsTable as PptxGenJS.TableRow[], {
    x: 6.38,
    y: 3.75,
    w: 6.5,
    colW: [1.1, 1.4, 1.3, 1.35, 1.35],
    fontSize: 8.4,
    fontFace: 'Calibri',
    border: { type: 'solid', pt: 0.5, color: COLORS.slate200 },
    rowH: 0.31,
    valign: 'middle',
    fill: { color: COLORS.white },
  });

  addBridgeCallout(
    s4Fuel,
    6.48,
    `Fokus BBM Site GAG: Empty Storage tersisa ${fuelAnalytics.totalEmptyStorageL.toLocaleString('id-ID')} L · Avg 7 Biggest ${fuelAnalytics.avg7BiggestL.toLocaleString('id-ID')} L/hr. Selanjutnya evaluasi kesehatan stok Inventory (→ Slide 5).`,
    COLORS.blue
  );

  // ==================== SLIDE 5: KESEHATAN STOK (IRA) & SUBINVENTORY ====================
  const s3 = pptx.addSlide();
  addSlideHeader(
    s3,
    'Diagnosa Inventory 1 — Kesehatan Stok (IRA) & Subinventory',
    'Validasi dasar kepercayaan data fisik terhadap Oracle pada HUBWH & BACKLOG (tanpa Lubricant & Fuel)',
    5,
    TOTAL_PAGES,
    syncDate,
    '04 · VALIDASI INVENTORY'
  );

  s3.addShape('roundRect', {
    x: 0.45,
    y: 0.98,
    w: 5.5,
    h: 5.3,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  s3.addText('Distribusi Status SOH (SKU)', {
    x: 0.7,
    y: 1.18,
    w: 5,
    h: 0.3,
    fontFace: 'Calibri',
    fontSize: 13,
    bold: true,
    color: COLORS.slate900,
  });
  s3.addChart(
    pptx.ChartType.doughnut,
    [{ name: 'SKU', labels: ['BALANCE', 'PLUS (+)', 'MINUS (-)'], values: [balCount || 1, plusCount, minusCount] }],
    {
      x: 0.75,
      y: 1.55,
      w: 4.9,
      h: 3.55,
      showLegend: true,
      legendPos: 'b',
      showPercent: true,
      chartColors: [COLORS.emerald, COLORS.amber, COLORS.rose],
      dataLabelColor: COLORS.white,
      dataLabelFontSize: 10,
      holeSize: 55,
    }
  );
  s3.addText(
    `Target SOP IRA: >= 95% BALANCE   |   Saat ini: ${healthPct}% (${balCount} dari ${totalSku} SKU)`,
    {
      x: 0.65,
      y: 5.38,
      w: 5.1,
      h: 0.6,
      fontFace: 'Calibri',
      fontSize: 10,
      align: 'center',
      color: COLORS.slate700,
    }
  );

  const hubVal = invHub.reduce((s, r) => s + r.stockValue, 0);
  const bacVal = invBac.reduce((s, r) => s + r.stockValue, 0);
  const hubQty = invHub.reduce((s, r) => s + r.sohFisik, 0);
  const bacQty = invBac.reduce((s, r) => s + r.sohFisik, 0);
  const hubBal = invHub.filter((r) => r.discChek === 'BALANCE').length;
  const bacBal = invBac.filter((r) => r.discChek === 'BALANCE').length;

  s3.addShape('roundRect', {
    x: 6.25,
    y: 0.98,
    w: 6.63,
    h: 5.3,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  s3.addText('Ringkasan per Subinventory (Non-Lubricant)', {
    x: 6.5,
    y: 1.18,
    w: 6.1,
    h: 0.3,
    fontFace: 'Calibri',
    fontSize: 13,
    bold: true,
    color: COLORS.slate900,
  });

  const subTable = [
    [
      { text: 'Subinventory', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white } },
      { text: 'SKU', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'SOH Qty', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'right' } },
      { text: 'Nilai (Rp)', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'right' } },
      { text: 'IRA %', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
    ],
    [
      'HUBWH (Main WH)',
      { text: invHub.length.toLocaleString('id-ID'), options: { align: 'center' } },
      { text: hubQty.toLocaleString('id-ID'), options: { align: 'right' } },
      { text: formatCompactIDR(hubVal), options: { align: 'right' } },
      { text: `${pct(hubBal, invHub.length)}%`, options: { align: 'center', bold: true, color: COLORS.blue } },
    ],
    [
      'BACKLOG',
      { text: invBac.length.toLocaleString('id-ID'), options: { align: 'center' } },
      { text: bacQty.toLocaleString('id-ID'), options: { align: 'right' } },
      { text: formatCompactIDR(bacVal), options: { align: 'right' } },
      { text: `${pct(bacBal, invBac.length)}%`, options: { align: 'center', bold: true, color: COLORS.teal } },
    ],
    [
      { text: 'TOTAL OVERVIEW', options: { bold: true, fill: { color: COLORS.slate100 } } },
      { text: totalSku.toLocaleString('id-ID'), options: { bold: true, align: 'center', fill: { color: COLORS.slate100 } } },
      { text: totalSohQty.toLocaleString('id-ID'), options: { bold: true, align: 'right', fill: { color: COLORS.slate100 } } },
      { text: formatCompactIDR(totalValue), options: { bold: true, align: 'right', fill: { color: COLORS.slate100 } } },
      { text: `${healthPct}%`, options: { bold: true, align: 'center', fill: { color: COLORS.slate100 }, color: COLORS.emerald } },
    ],
  ];
  s3.addTable(subTable as PptxGenJS.TableRow[], {
    x: 6.5,
    y: 1.65,
    w: 6.13,
    colW: [1.95, 0.85, 1.15, 1.33, 0.85],
    fontSize: 10,
    fontFace: 'Calibri',
    border: { type: 'solid', pt: 0.5, color: COLORS.slate200 },
    rowH: 0.48,
    valign: 'middle',
  });

  s3.addChart(
    pptx.ChartType.bar,
    [{ name: 'Inventory Value (Juta Rp)', labels: ['HUBWH', 'BACKLOG'], values: [Math.round(hubVal / 1e6 * 100) / 100, Math.round(bacVal / 1e6 * 100) / 100] }],
    {
      x: 6.5,
      y: 3.78,
      w: 6.1,
      h: 2.3,
      barDir: 'col',
      showLegend: false,
      showValue: true,
      chartColors: [COLORS.blue],
      valAxisTitle: 'Juta Rp',
      dataLabelFontSize: 10,
    }
  );

  addBridgeCallout(
    s3,
    6.48,
    `Implikasi: Nilai selisih SOH mencapai ${formatCompactIDR(discrepancyRiskVal)}. Selanjutnya, mari bedah apakah stok yang kita simpan aktif berputar atau mengendap (→ Slide 6).`,
    COLORS.teal
  );

  // ==================== SLIDE 6: FAST / SLOW / DEAD STOCK ====================
  const s4 = pptx.addSlide();
  addSlideHeader(
    s4,
    'Diagnosa Inventory 2 — Pergerakan (Fast / Slow / Dead Stock)',
    'Perbandingan proporsi jumlah SKU terhadap nilai modal yang terikat pada HUBWH & BACKLOG',
    6,
    TOTAL_PAGES,
    syncDate,
    '05 · PERGERAKAN'
  );

  const fsdW = 3.98;
  addKpiBox(s4, {
    x: 0.45,
    y: 0.98,
    w: fsdW,
    h: 1.18,
    label: 'Fast Moving',
    value: `${fastCount.toLocaleString('id-ID')} SKU (${pct(fastCount, totalSku)}%)`,
    sub: `${formatIDR(fastVal)} · ${pct(fastVal, fsdValTotal)}% nilai`,
    accent: COLORS.teal,
  });
  addKpiBox(s4, {
    x: 0.45 + fsdW + 0.24,
    y: 0.98,
    w: fsdW,
    h: 1.18,
    label: 'Slow Moving',
    value: `${slowCount.toLocaleString('id-ID')} SKU (${pct(slowCount, totalSku)}%)`,
    sub: `${formatIDR(slowVal)} · ${pct(slowVal, fsdValTotal)}% nilai`,
    accent: COLORS.amber,
  });
  addKpiBox(s4, {
    x: 0.45 + (fsdW + 0.24) * 2,
    y: 0.98,
    w: fsdW,
    h: 1.18,
    label: 'Dead Stock',
    value: `${deadCount.toLocaleString('id-ID')} SKU (${pct(deadCount, totalSku)}%)`,
    sub: `${formatIDR(deadVal)} · ${pct(deadVal, fsdValTotal)}% nilai`,
    accent: COLORS.rose,
  });

  s4.addShape('roundRect', {
    x: 0.45,
    y: 2.38,
    w: 12.43,
    h: 3.9,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  s4.addText('Komparasi % Qty SKU vs % Value (Rp)', {
    x: 0.75,
    y: 2.58,
    w: 8,
    h: 0.3,
    fontFace: 'Calibri',
    fontSize: 13,
    bold: true,
    color: COLORS.slate900,
  });
  s4.addChart(
    pptx.ChartType.bar,
    [
      { name: 'Fast Moving', labels: ['% Qty SKU', '% Value (Rp)'], values: [pct(fastCount, totalSku), pct(fastVal, fsdValTotal)] },
      { name: 'Slow Moving', labels: ['% Qty SKU', '% Value (Rp)'], values: [pct(slowCount, totalSku), pct(slowVal, fsdValTotal)] },
      { name: 'Dead Stock', labels: ['% Qty SKU', '% Value (Rp)'], values: [pct(deadCount, totalSku), pct(deadVal, fsdValTotal)] },
    ],
    {
      x: 0.75,
      y: 2.98,
      w: 11.8,
      h: 3.1,
      barDir: 'bar',
      barGrouping: 'percentStacked',
      showLegend: true,
      legendPos: 't',
      showValue: true,
      dataLabelFormatCode: '0.0"%"',
      dataLabelColor: COLORS.white,
      dataLabelFontSize: 11,
      chartColors: [COLORS.teal, COLORS.amber, COLORS.rose],
    }
  );

  addBridgeCallout(
    s4,
    6.48,
    `Fokus Perubahan: ${pct(deadVal, fsdValTotal).toFixed(1)}% modal berada di Dead Stock. Kita perlu memprioritaskan kontrol lewat Pareto ABC (→ Slide 7 & 8).`,
    COLORS.amber
  );

  // ==================== SLIDE 7: KLASIFIKASI ABC (PARETO VALUE) ====================
  const s5 = pptx.addSlide();
  addSlideHeader(
    s5,
    'Diagnosa Inventory 3 — Klasifikasi ABC (Pareto Value)',
    'Fokus pengendalian modal berdasarkan kontribusi nilai persediaan (tanpa Lubricant & Fuel)',
    7,
    TOTAL_PAGES,
    syncDate,
    '06 · PARETO ABC'
  );

  s5.addShape('roundRect', {
    x: 0.45,
    y: 0.98,
    w: 7.1,
    h: 5.3,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  s5.addText('Distribusi Nilai Stok per Kelas ABC (%)', {
    x: 0.7,
    y: 1.18,
    w: 6.5,
    h: 0.3,
    fontFace: 'Calibri',
    fontSize: 13,
    bold: true,
    color: COLORS.slate900,
  });
  s5.addChart(
    pptx.ChartType.bar,
    [
      {
        name: 'Nilai Stok (%)',
        labels: ['Kelas A (High Value)', 'Kelas B (Medium)', 'Kelas C (Low Value)'],
        values: [aPct, bPct, cPct],
      },
    ],
    {
      x: 0.7,
      y: 1.62,
      w: 6.6,
      h: 4.45,
      barDir: 'col',
      showLegend: false,
      showValue: true,
      dataLabelFormatCode: '0.0"%"',
      chartColors: ['1E3A8A', COLORS.teal, COLORS.amber],
      valAxisMaxVal: 100,
    }
  );

  const abcTable = [
    [
      { text: 'Kelas', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'SKU', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'Nilai (Rp)', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'right' } },
      { text: '%', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
    ],
    ['A', String(aCount), { text: formatCompactIDR(aVal), options: { align: 'right' } }, `${aPct}%`],
    ['B', String(bCount), { text: formatCompactIDR(bVal), options: { align: 'right' } }, `${bPct}%`],
    ['C', String(cCount), { text: formatCompactIDR(cVal), options: { align: 'right' } }, `${cPct}%`],
  ];
  s5.addTable(abcTable as PptxGenJS.TableRow[], {
    x: 7.85,
    y: 0.98,
    w: 5.03,
    colW: [0.85, 1.0, 2.2, 0.98],
    fontSize: 10.5,
    fontFace: 'Calibri',
    align: 'center',
    border: { type: 'solid', pt: 0.5, color: COLORS.slate200 },
    rowH: 0.5,
    valign: 'middle',
    fill: { color: COLORS.white },
  });

  s5.addShape('roundRect', {
    x: 7.85,
    y: 3.22,
    w: 5.03,
    h: 3.06,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  s5.addText('Strategi Kontrol Perubahan', {
    x: 8.1,
    y: 3.42,
    w: 4.5,
    h: 0.3,
    fontFace: 'Calibri',
    fontSize: 12.5,
    bold: true,
    color: COLORS.navy,
  });
  s5.addText(
    [
      { text: 'Kelas A (<= 80% Nilai): ', options: { bold: true, color: '1E3A8A' } },
      { text: 'Cycle count bulanan, kontrol approval ketat, monitor supplier prioritas.\n\n' },
      { text: 'Kelas B (80–95% Nilai): ', options: { bold: true, color: COLORS.teal } },
      { text: 'Cycle count per kuartal, tinjau Min-Max setiap semester.\n\n' },
      { text: 'Kelas C (> 95% Nilai): ', options: { bold: true, color: COLORS.amber } },
      { text: 'Opname tahunan, otomasi pengadaan rutin / bulk order.' },
    ],
    {
      x: 8.1,
      y: 3.82,
      w: 4.5,
      h: 2.3,
      fontFace: 'Calibri',
      fontSize: 10.2,
      color: COLORS.slate700,
    }
  );

  addBridgeCallout(
    s5,
    6.48,
    `Hanya ${aCount} SKU Kelas A menguasai ${aPct}% nilai modal. Slide berikutnya menampilkan 10 Description terbesar sebagai prioritas aksi pertama (→ Slide 8).`,
    COLORS.blue
  );

  // ==================== SLIDE 8: TOP 10 KLASIFIKASI ABC BY DESCRIPTION ====================
  const s6TopAbc = pptx.addSlide();
  addSlideHeader(
    s6TopAbc,
    'Top 10 Klasifikasi ABC (Pareto Value) — by Description',
    'Daftar 10 material bernilai persediaan tertinggi (menampilkan Description, bukan Item Number)',
    8,
    TOTAL_PAGES,
    syncDate,
    '06 · TOP 10 ABC'
  );

  addKpiBox(s6TopAbc, {
    x: 0.45,
    y: 0.94,
    w: 3.98,
    h: 0.92,
    label: 'Nilai Gabungan Top 10',
    value: formatCompactIDR(top10TotalVal),
    sub: `${top10SharePct.toFixed(1)}% dari total aset stok`,
    accent: '1E3A8A',
  });
  addKpiBox(s6TopAbc, {
    x: 4.67,
    y: 0.94,
    w: 3.98,
    h: 0.92,
    label: 'Fast vs Non-Fast di Top 10',
    value: `${top10Abc.filter((x) => x.moveStatus === 'FAST').length} Fast / ${top10Abc.filter((x) => x.moveStatus !== 'FAST').length} Slow-Dead`,
    sub: 'Prioritaskan review item Slow/Dead',
    accent: COLORS.amber,
  });
  addKpiBox(s6TopAbc, {
    x: 8.89,
    y: 0.94,
    w: 3.99,
    h: 0.92,
    label: 'Cakupan Kelas A di Top 10',
    value: `${top10Abc.filter((x) => x.abcClass === 'A').length} dari 10 Item`,
    sub: 'Wajib cycle count & kontrol ketat',
    accent: COLORS.emerald,
  });

  const top10AbcRows = [
    [
      { text: 'No', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'Description', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white } },
      { text: 'Kelas', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'Status', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'SOH Qty', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'right' } },
      { text: 'Nilai Stok (Rp)', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'right' } },
      { text: '% Porsi', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'right' } },
      { text: '% Kum.', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'right' } },
    ],
    ...top10Abc.map((r) => [
      { text: String(r.rank), options: { align: 'center', bold: true, color: COLORS.slate500 } },
      { text: r.description.slice(0, 56), options: { bold: true, color: COLORS.slate900 } },
      {
        text: `Kelas ${r.abcClass}`,
        options: {
          align: 'center',
          bold: true,
          fill: { color: r.abcClass === 'A' ? 'DBEAFE' : r.abcClass === 'B' ? 'CCFBF1' : 'FEF3C7' },
          color: r.abcClass === 'A' ? '1E3A8A' : r.abcClass === 'B' ? '115E59' : '92400E',
        },
      },
      {
        text: r.moveStatus,
        options: {
          align: 'center',
          bold: true,
          color: r.moveStatus === 'FAST' ? COLORS.teal : r.moveStatus === 'SLOW' ? COLORS.amber : COLORS.rose,
        },
      },
      { text: `${r.sohQty.toLocaleString('id-ID')} ${r.uom}`, options: { align: 'right' } },
      { text: formatIDR(r.val), options: { align: 'right', bold: true } },
      { text: `${r.sharePct.toFixed(1)}%`, options: { align: 'right' } },
      { text: `${r.cumPct.toFixed(1)}%`, options: { align: 'right', bold: true, color: COLORS.navy } },
    ]),
  ];

  s6TopAbc.addTable(top10AbcRows as PptxGenJS.TableRow[], {
    x: 0.45,
    y: 2.02,
    w: 12.43,
    colW: [0.55, 4.95, 1.0, 0.98, 1.25, 1.9, 0.9, 0.9],
    fontSize: 9,
    fontFace: 'Calibri',
    border: { type: 'solid', pt: 0.5, color: COLORS.slate200 },
    rowH: 0.39,
    valign: 'middle',
    fill: { color: COLORS.white },
  });

  addBridgeCallout(
    s6TopAbc,
    6.48,
    'Langkah Lanjut: Gabungkan frekuensi pergerakan (MM) & umur stok (Aging Last GR) untuk menemukan modal yang paling berisiko menjadi Dead Aging (→ Slide 9).',
    COLORS.rose
  );

  // ==================== SLIDE 9: HEALTHCARE CALCULATED BY AGING ====================
  const s7Health = pptx.addSlide();
  addSlideHeader(
    s7Health,
    'Healthcare Calculated by Aging (RANK × MM × OC1–OC5)',
    'Peta risiko modal berdasarkan frekuensi gerak (MM) & umur stok (Aging Last GR) — tanpa Lubricant & Fuel',
    9,
    TOTAL_PAGES,
    syncDate,
    '07 · AGING MATRIX'
  );

  addKpiBox(s7Health, {
    x: 0.45,
    y: 0.94,
    w: 3.98,
    h: 0.96,
    label: 'Zona Sehat (Rank A–C)',
    value: `${pct(healthySum, healthGrandTotal).toFixed(1)}%`,
    sub: formatIDR(healthySum),
    accent: COLORS.emerald,
  });
  addKpiBox(s7Health, {
    x: 4.67,
    y: 0.94,
    w: 3.98,
    h: 0.96,
    label: 'Zona Waspada (D–E & F OC1–4)',
    value: `${pct(watchSum, healthGrandTotal).toFixed(1)}%`,
    sub: formatIDR(watchSum),
    accent: COLORS.amber,
  });
  addKpiBox(s7Health, {
    x: 8.89,
    y: 0.94,
    w: 3.99,
    h: 0.96,
    label: 'Kritis Dead Aging (F–OC5)',
    value: `${pct(deadAgingSum, healthGrandTotal).toFixed(1)}%`,
    sub: formatIDR(deadAgingSum),
    accent: COLORS.rose,
  });

  const cellStyle = (rank: string, oc: string, val: number) => {
    if (rank === 'F' && oc === 'OC5') {
      return val > 0
        ? { fill: { color: COLORS.rose }, color: COLORS.white, bold: true }
        : { fill: { color: 'FEE2E2' }, color: '991B1B' };
    }
    if (rank === 'A' || rank === 'B' || rank === 'C') {
      return val > 0
        ? { fill: { color: '10B981' }, color: COLORS.white, bold: true }
        : { fill: { color: 'ECFDF5' }, color: '047857' };
    }
    return val > 0
      ? { fill: { color: 'FCD34D' }, color: COLORS.slate900, bold: true }
      : { fill: { color: 'FFFBEB' }, color: '92400E' };
  };

  const healthRows = [
    [
      { text: 'RANK', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'MM', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      ...ocCols.map((c) => ({
        text: c.label,
        options: { bold: true, fill: { color: '163D61' }, color: COLORS.white, align: 'center' },
      })),
      { text: 'Grand Total', options: { bold: true, fill: { color: COLORS.navyDark }, color: COLORS.white, align: 'right' } },
    ],
    ...rankDefs.map((rr) => {
      const rowTotal = ocCols.reduce((s, c) => s + (healthMatrix[rr.rank][c.key] || 0), 0);
      return [
        { text: rr.rank, options: { bold: true, fill: { color: COLORS.slate100 }, color: COLORS.slate900, align: 'center' } },
        { text: rr.mmLabel, options: { bold: true, fill: { color: 'F8FAFC' }, color: COLORS.slate700, align: 'center' } },
        ...ocCols.map((c) => {
          const val = healthMatrix[rr.rank][c.key] || 0;
          return {
            text: val > 0 ? formatCompactIDR(val) : '-',
            options: { ...cellStyle(rr.rank, c.key, val), align: 'right' },
          };
        }),
        {
          text: rowTotal > 0 ? formatCompactIDR(rowTotal) : '-',
          options: { bold: true, fill: { color: COLORS.slate100 }, color: COLORS.slate900, align: 'right' },
        },
      ];
    }),
    [
      { text: 'TOTAL', options: { bold: true, fill: { color: 'E0F2FE' }, color: COLORS.navy, align: 'center', colspan: 2 } },
      ...ocCols.map((c) => ({
        text: healthColTotals[c.key] > 0 ? formatCompactIDR(healthColTotals[c.key]) : '-',
        options: { bold: true, fill: { color: 'E0F2FE' }, color: COLORS.navy, align: 'right' },
      })),
      {
        text: formatCompactIDR(healthGrandTotal),
        options: { bold: true, fill: { color: 'BAE6FD' }, color: COLORS.navyDark, align: 'right' },
      },
    ],
  ];

  s7Health.addTable(healthRows as PptxGenJS.TableRow[], {
    x: 0.45,
    y: 2.12,
    w: 12.43,
    colW: [0.95, 1.05, 1.72, 1.72, 1.72, 1.72, 1.72, 1.83],
    fontSize: 9.8,
    fontFace: 'Calibri',
    border: { type: 'solid', pt: 0.6, color: 'CBD5E1' },
    rowH: 0.5,
    valign: 'middle',
  });

  addBridgeCallout(
    s7Health,
    6.48,
    `Target Perubahan: Pindahkan modal dari sel F–OC5 (${formatCompactIDR(deadAgingSum)}) melalui evaluasi substitusi & transfer. Selanjutnya tinjau sumber belanja & konsumsi (→ Slide 10).`,
    COLORS.rose
  );

  // ==================== SLIDE 10: TOP 10 COMMODITY & DEPT GR vs GI ====================
  const s8Comm = pptx.addSlide();
  addSlideHeader(
    s8Comm,
    'Top 10 Valuasi by Commodity & Konsumsi Departemen',
    'Menelusuri komoditas dan departemen pendorong pergerakan modal (tanpa Lubricant & Fuel)',
    10,
    TOTAL_PAGES,
    syncDate,
    '08 · KONSUMSI'
  );

  s8Comm.addShape('roundRect', {
    x: 0.45,
    y: 0.98,
    w: 6.8,
    h: 5.3,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  s8Comm.addText('Top 10 Valuasi by Commodity (Juta Rp)', {
    x: 0.7,
    y: 1.18,
    w: 6.3,
    h: 0.3,
    fontFace: 'Calibri',
    fontSize: 13,
    bold: true,
    color: COLORS.slate900,
  });
  s8Comm.addChart(
    pptx.ChartType.bar,
    [
      {
        name: 'Valuasi (Juta Rp)',
        labels: top10Comm.length ? top10Comm.map(([k]) => k.slice(0, 22)) : ['(Kosong)'],
        values: top10Comm.length ? top10Comm.map(([, v]) => Math.round((v / 1e6) * 100) / 100) : [0],
      },
    ],
    {
      x: 0.65,
      y: 1.56,
      w: 6.35,
      h: 4.5,
      barDir: 'bar',
      showLegend: false,
      showValue: true,
      chartColors: [COLORS.blue],
      dataLabelFontSize: 8.5,
    }
  );

  s8Comm.addShape('roundRect', {
    x: 7.5,
    y: 0.98,
    w: 5.38,
    h: 5.3,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  s8Comm.addText('Nilai GR vs GI per Departemen (Juta Rp)', {
    x: 7.75,
    y: 1.18,
    w: 4.9,
    h: 0.3,
    fontFace: 'Calibri',
    fontSize: 13,
    bold: true,
    color: COLORS.slate900,
  });
  s8Comm.addChart(
    pptx.ChartType.bar,
    [
      {
        name: 'GR (Masuk)',
        labels: topDepts.length ? topDepts : ['(Kosong)'],
        values: topDepts.length ? topDepts.map((d) => Math.round(((deptGr[d] || 0) / 1e6) * 100) / 100) : [0],
      },
      {
        name: 'GI (Keluar)',
        labels: topDepts.length ? topDepts : ['(Kosong)'],
        values: topDepts.length ? topDepts.map((d) => Math.round(((deptGi[d] || 0) / 1e6) * 100) / 100) : [0],
      },
    ],
    {
      x: 7.7,
      y: 1.56,
      w: 4.95,
      h: 4.5,
      barDir: 'col',
      showLegend: true,
      legendPos: 't',
      chartColors: [COLORS.emerald, COLORS.rose],
    }
  );

  addBridgeCallout(
    s8Comm,
    6.48,
    'Keseimbangan GR vs GI bergantung pada isolasi item Backlog & monitoring komponen kritis. Lanjut ke Backlog & Subinventory (→ Slide 11).',
    COLORS.teal
  );

  // ==================== SLIDE 11: BACKLOG & ISOLASI DATA ====================
  const s10Iso = pptx.addSlide();
  addSlideHeader(
    s10Iso,
    'Kontrol Terpisah — Backlog & Isolasi Lubricant GST01',
    'Memastikan komitmen proyek (BACKLOG) & pelumas (GST01) terpantau independen tanpa mendistorsi KPI sparepart',
    11,
    TOTAL_PAGES,
    syncDate,
    '09 · ISOLASI DATA'
  );

  s10Iso.addShape('roundRect', {
    x: 0.45,
    y: 0.98,
    w: 6.0,
    h: 5.3,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  s10Iso.addText('Monitoring Backlog (Subinv: BACKLOG)', {
    x: 0.7,
    y: 1.2,
    w: 5.5,
    h: 0.35,
    fontFace: 'Calibri',
    fontSize: 13.5,
    bold: true,
    color: COLORS.navy,
  });
  addKpiBox(s10Iso, {
    x: 0.7,
    y: 1.68,
    w: 2.65,
    h: 1.1,
    label: 'Active / Not Issued',
    value: String(bacActiveCount),
    sub: 'Menunggu GI / WO',
    accent: COLORS.rose,
  });
  addKpiBox(s10Iso, {
    x: 3.55,
    y: 1.68,
    w: 2.65,
    h: 1.1,
    label: 'Partial Process',
    value: String(bacPartialCount),
    sub: 'Issued sebagian',
    accent: COLORS.amber,
  });
  addKpiBox(s10Iso, {
    x: 0.7,
    y: 2.98,
    w: 2.65,
    h: 1.1,
    label: 'Closed (Terpasang)',
    value: String(bacClosedCount),
    sub: 'Selesai di-issue GI',
    accent: COLORS.emerald,
  });
  addKpiBox(s10Iso, {
    x: 3.55,
    y: 2.98,
    w: 2.65,
    h: 1.1,
    label: 'Nilai Backlog Aktif',
    value: formatCompactIDR(bacActiveVal),
    sub: `${backlogGrs.length} total baris GR`,
    accent: COLORS.blue,
  });
  s10Iso.addText(
    'Perubahan Sistem: Setiap item GR dengan subinventory BACKLOG otomatis tampil di Monitoring Backlog dan tertutup otomatis saat No. MSR dicatat di GI (DOC/Remarks).',
    {
      x: 0.7,
      y: 4.35,
      w: 5.5,
      h: 1.4,
      fontFace: 'Calibri',
      fontSize: 9.8,
      color: COLORS.slate700,
    }
  );

  s10Iso.addShape('roundRect', {
    x: 6.88,
    y: 0.98,
    w: 6.0,
    h: 5.3,
    rectRadius: 0.06,
    fill: { color: COLORS.white },
    line: { color: COLORS.slate200, width: 0.75 },
  });
  s10Iso.addText('Lubricant & Oil (Subinv: GST01 — Terpisah)', {
    x: 7.13,
    y: 1.2,
    w: 5.5,
    h: 0.35,
    fontFace: 'Calibri',
    fontSize: 13.5,
    bold: true,
    color: COLORS.teal,
  });
  addKpiBox(s10Iso, {
    x: 7.13,
    y: 1.68,
    w: 2.65,
    h: 1.1,
    label: 'Total SKU Lubricant',
    value: invGst01.length.toLocaleString('id-ID'),
    sub: 'Subinventory GST01',
    accent: COLORS.teal,
  });
  addKpiBox(s10Iso, {
    x: 9.98,
    y: 1.68,
    w: 2.65,
    h: 1.1,
    label: 'SOH Quantity (Excl. AdBlue)',
    value: (lubeAnalytics.totalSohDrum || lubQty).toLocaleString('id-ID'),
    sub: 'Drum Pelumas Aktif',
    accent: COLORS.blue,
  });
  addKpiBox(s10Iso, {
    x: 7.13,
    y: 2.98,
    w: 5.5,
    h: 1.1,
    label: 'Total Valuasi Lubricant',
    value: formatIDR(lubeAnalytics.totalSohValue || lubVal),
    sub: `Transaksi GR: ${lubGrTx}  ·  Transaksi GI: ${lubGiTx}`,
    accent: COLORS.emerald,
  });
  s10Iso.addText(
    'Sesuai kebijakan kontrol Site GAG, kategori Lubricant, Oil, Grease & GST01 dipisahkan dari KPI Overview sparepart agar analisa modal lebih objektif dan akurat.',
    {
      x: 7.13,
      y: 4.35,
      w: 5.5,
      h: 1.4,
      fontFace: 'Calibri',
      fontSize: 9.8,
      color: COLORS.slate700,
    }
  );

  addBridgeCallout(
    s10Iso,
    6.48,
    'Fokus Aset Kritis: Selain sparepart umum, ban (Tyre) adalah komponen berbiaya tinggi yang menentukan availability unit (→ Slide 12 & 13).',
    COLORS.teal
  );

  // ==================== SLIDE 12: MONITORING READINESS TYRE ====================
  const s11Tyre = pptx.addSlide();
  addSlideHeader(
    s11Tyre,
    'Fokus Aset Kritis — Monitoring Readiness Tyre',
    'Kesiapan stok ban HUBWH per ukuran & unit terhadap target Plan Maintenance, Min, dan Max',
    12,
    TOTAL_PAGES,
    syncDate,
    '10 · READINESS TYRE'
  );

  const tyreCardW = 2.95;
  addKpiBox(s11Tyre, {
    x: 0.45,
    y: 0.94,
    w: tyreCardW,
    h: 0.94,
    label: 'Total Stock On Hand',
    value: `${tyreTotalSoh.toLocaleString('id-ID')} Ban`,
    sub: `${tyreReadinessRows.length} kategori ukuran`,
    accent: COLORS.blue,
  });
  addKpiBox(s11Tyre, {
    x: 0.45 + (tyreCardW + cardGap),
    y: 0.94,
    w: tyreCardW,
    h: 0.94,
    label: 'Status SAFE (>=100%)',
    value: `${tyreSafe} Ukuran`,
    sub: 'Stok memenuhi target Min',
    accent: COLORS.emerald,
  });
  addKpiBox(s11Tyre, {
    x: 0.45 + (tyreCardW + cardGap) * 2,
    y: 0.94,
    w: tyreCardW,
    h: 0.94,
    label: 'Status SHORT (50–99%)',
    value: `${tyreShort} Ukuran`,
    sub: 'Perlu tindak lanjut pengadaan',
    accent: COLORS.amber,
  });
  addKpiBox(s11Tyre, {
    x: 0.45 + (tyreCardW + cardGap) * 3,
    y: 0.94,
    w: tyreCardW,
    h: 0.94,
    label: 'Status CRITICAL (<50%)',
    value: `${tyreCrit} Ukuran`,
    sub: 'Prioritas darurat site',
    accent: COLORS.rose,
  });

  const tyreTableRows = [
    [
      { text: 'TYRE SIZE', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white } },
      { text: 'EQUIPMENT', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white } },
      { text: 'SOH', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'PLAN MNTC', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'MIN', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'MAX', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'READINESS %', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'STATUS', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
    ],
    ...tyreReadinessRows.slice(0, 10).map((r) => {
      const statusColor =
        r.status === 'SAFE'
          ? { fill: { color: 'DCFCE7' }, color: '166534' }
          : r.status === 'SHORT'
            ? { fill: { color: 'FEF3C7' }, color: '92400E' }
            : { fill: { color: 'FEE2E2' }, color: '991B1B' };
      return [
        { text: r.size, options: { bold: true, color: COLORS.navy } },
        { text: r.equipment.slice(0, 56), options: { color: COLORS.slate700 } },
        { text: String(r.soh), options: { bold: true, align: 'center' } },
        { text: String(r.planMntc), options: { align: 'center' } },
        { text: String(r.min), options: { align: 'center' } },
        { text: String(r.max), options: { align: 'center' } },
        { text: `${r.readinessPct}%`, options: { bold: true, align: 'center', color: r.status === 'SAFE' ? COLORS.emerald : r.status === 'SHORT' ? COLORS.amber : COLORS.rose } },
        { text: r.status, options: { ...statusColor, bold: true, align: 'center' } },
      ];
    }),
  ];

  s11Tyre.addTable(tyreTableRows as PptxGenJS.TableRow[], {
    x: 0.45,
    y: 2.08,
    w: 12.43,
    colW: [2.05, 4.78, 0.85, 1.05, 0.75, 0.75, 1.15, 1.05],
    fontSize: 9.2,
    fontFace: 'Calibri',
    border: { type: 'solid', pt: 0.5, color: COLORS.slate200 },
    rowH: 0.4,
    valign: 'middle',
    fill: { color: COLORS.white },
  });

  addBridgeCallout(
    s11Tyre,
    6.48,
    'Untuk memvalidasi kecukupan target Min-Max Tyre di atas, mari bandingkan tren Consumption (GI) dan Receive (GR) sepanjang tahun (→ Slide 13).',
    COLORS.amber
  );

  // ==================== SLIDE 13: CONSUMPTION & RECEIVE TYRE (JAN-DEC) ====================
  const s12TyreMonthly = pptx.addSlide();
  addSlideHeader(
    s12TyreMonthly,
    `Monitoring Consumption & Receive Tyre (Jan–Dec ${tyreYear})`,
    'Validasi keseimbangan pasokan (GR) terhadap pemakaian (GI) per ukuran ban selama 12 bulan',
    13,
    TOTAL_PAGES,
    syncDate,
    '11 · TREN TYRE'
  );

  s12TyreMonthly.addText(`MONITORING CONSUMPTION TYRE — GI (${tyreYear})`, {
    x: 0.45,
    y: 0.84,
    w: 12,
    h: 0.22,
    fontFace: 'Calibri',
    fontSize: 10,
    bold: true,
    color: COLORS.navy,
  });

  const consMatrixRows = tyreReadinessRows.slice(0, 9);
  const makeMonthlyTable = (
    sourceMap: Map<string, number[]>,
    grandMonths: number[],
    headerColor: string,
    totalColor: string
  ) => [
    [
      { text: 'TYRE SIZE', options: { bold: true, fill: { color: headerColor }, color: COLORS.white } },
      ...monthLabels.map((m) => ({
        text: m,
        options: { bold: true, fill: { color: headerColor }, color: COLORS.white, align: 'center' },
      })),
      { text: 'TOTAL', options: { bold: true, fill: { color: totalColor }, color: COLORS.white, align: 'center' } },
    ],
    ...consMatrixRows.map((r) => {
      const mArr = sourceMap.get(r.size) || new Array(12).fill(0);
      const sum = mArr.reduce((s, n) => s + n, 0);
      return [
        { text: r.size, options: { bold: true, color: COLORS.slate900 } },
        ...mArr.map((v) => ({
          text: String(v),
          options: { align: 'center', color: v > 0 ? COLORS.slate900 : '94A3B8', bold: v > 0 },
        })),
        { text: String(sum), options: { bold: true, align: 'center', fill: { color: COLORS.slate100 }, color: COLORS.navy } },
      ];
    }),
    [
      { text: 'GRAND TOTAL', options: { bold: true, fill: { color: COLORS.slate100 }, color: COLORS.navy } },
      ...grandMonths.map((v) => ({
        text: String(v),
        options: { bold: true, align: 'center', fill: { color: COLORS.slate100 }, color: COLORS.slate900 },
      })),
      {
        text: String(grandMonths.reduce((s, n) => s + n, 0)),
        options: { bold: true, align: 'center', fill: { color: 'BAE6FD' }, color: COLORS.navyDark },
      },
    ],
  ];

  s12TyreMonthly.addTable(makeMonthlyTable(consBySize, grandOutM, COLORS.navy, COLORS.blue) as PptxGenJS.TableRow[], {
    x: 0.45,
    y: 1.09,
    w: 12.43,
    colW: [2.15, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 1.04],
    fontSize: 8.2,
    fontFace: 'Calibri',
    border: { type: 'solid', pt: 0.4, color: COLORS.slate200 },
    rowH: 0.22,
    valign: 'middle',
    fill: { color: COLORS.white },
  });

  s12TyreMonthly.addText(`MONITORING RECEIVE TYRE — GR (${tyreYear})`, {
    x: 0.45,
    y: 3.74,
    w: 12,
    h: 0.22,
    fontFace: 'Calibri',
    fontSize: 10,
    bold: true,
    color: COLORS.teal,
  });

  s12TyreMonthly.addTable(makeMonthlyTable(recvBySize, grandInM, COLORS.teal, '0F766E') as PptxGenJS.TableRow[], {
    x: 0.45,
    y: 3.99,
    w: 12.43,
    colW: [2.15, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77, 1.04],
    fontSize: 8.2,
    fontFace: 'Calibri',
    border: { type: 'solid', pt: 0.4, color: COLORS.slate200 },
    rowH: 0.22,
    valign: 'middle',
    fill: { color: COLORS.white },
  });

  const totOutY = grandOutM.reduce((s, n) => s + n, 0);
  const totInY = grandInM.reduce((s, n) => s + n, 0);
  addBridgeCallout(
    s12TyreMonthly,
    6.48,
    `Ringkasan ${tyreYear}: Total Receive ${totInY} Ban vs Consumption ${totOutY} Ban (Selisih ${totInY - totOutY >= 0 ? '+' : ''}${totInY - totOutY}). Penutup analisa: Evaluasi Expedite, Lead Time GR & PO Open (→ Slide 14).`,
    COLORS.emerald
  );

  // ==================== SLIDE 14: EXPEDITE, LEAD TIME GR SLA & PO OPEN ====================
  const s14Exp = pptx.addSlide();
  addSlideHeader(
    s14Exp,
    'Kinerja Supply & Expedite — Lead Time GR & PO Open',
    `Data PR-GR per ${prgrDate} — evaluasi pencapaian SLA & prioritas ekspedisi PO Overdue terhadap target priority`,
    14,
    TOTAL_PAGES,
    syncDate,
    '12 · EXPEDITE & SLA'
  );

  addKpiBox(s14Exp, {
    x: 0.45,
    y: 0.96,
    w: 2.95,
    h: 1.05,
    label: 'Total Line PR-GR',
    value: ltTotal.toLocaleString('id-ID'),
    sub: `${prgrMetrics.filter((l) => l.hasReceipt).length} Completed GR`,
    accent: COLORS.blue,
  });
  addKpiBox(s14Exp, {
    x: 3.61,
    y: 0.96,
    w: 2.95,
    h: 1.05,
    label: 'Achieved SLA',
    value: `${ltAchPct}%`,
    sub: `${ltAch} Line Achieve`,
    accent: COLORS.emerald,
  });
  addKpiBox(s14Exp, {
    x: 6.77,
    y: 0.96,
    w: 2.95,
    h: 1.05,
    label: 'Outstanding PO (Expedite)',
    value: `${uniqueOpenPO} PO`,
    sub: `${formatCompactIDR(openPoVal)}`,
    accent: COLORS.teal,
  });
  addKpiBox(s14Exp, {
    x: 9.93,
    y: 0.96,
    w: 2.95,
    h: 1.05,
    label: 'Overdue PO Line',
    value: `${overdueLines}`,
    sub: `Avg GR ${ltAvgDays} Hari`,
    accent: COLORS.rose,
  });

  const prioRows = [
    [
      { text: 'Priority', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'Kategori', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white } },
      { text: 'Target (Hari)', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'Total Line', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
      { text: 'Achieve %', options: { bold: true, fill: { color: COLORS.navy }, color: COLORS.white, align: 'center' } },
    ],
    ...PRIORITY_RULES.slice(0, 8).map((rule) => {
      const sub = prgrMetrics.filter((l) => l.prioRule.code === rule.code);
      const ach = sub.filter((l) => l.slaStatus === 'ACHIEVE').length;
      const pctStr = sub.length ? `${Math.round((ach / sub.length) * 100)}%` : '-';
      return [
        { text: `P${rule.code}`, options: { bold: true, align: 'center' } },
        rule.category.slice(0, 48),
        { text: String(rule.targetDays), options: { align: 'center' } },
        { text: String(sub.length), options: { align: 'center' } },
        { text: pctStr, options: { align: 'center', bold: true, color: COLORS.blue } },
      ];
    }),
  ];
  s14Exp.addTable(prioRows as PptxGenJS.TableRow[], {
    x: 0.45,
    y: 2.24,
    w: 12.43,
    colW: [1.1, 6.23, 1.6, 1.6, 1.9],
    fontSize: 9.5,
    fontFace: 'Calibri',
    border: { type: 'solid', pt: 0.5, color: COLORS.slate200 },
    rowH: 0.45,
    valign: 'middle',
    fill: { color: COLORS.white },
  });

  addBridgeCallout(
    s14Exp,
    6.48,
    `Tindak Lanjut Expedite: ${overdueLines} line overdue wajib diprioritaskan agar kesiapan stok terjaga. Lanjut ke rangkuman rencana aksi perubahan (→ Slide 15).`,
    COLORS.blue
  );

  // ==================== SLIDE 15: PETA JALAN PERUBAHAN & REKOMENDASI ====================
  const s13 = pptx.addSlide();
  addSlideHeader(
    s13,
    'Peta Jalan Perubahan & Rencana Aksi Prioritas',
    'Merangkum seluruh temuan Slide 2–14 menjadi 5 perubahan terukur bagi Fluid/Fuel, Warehouse & Expedite Site GAG',
    15,
    TOTAL_PAGES,
    syncDate,
    '13 · PERUBAHAN'
  );

  const actions = [
    {
      no: '01',
      title: `Readiness Lubricant (${lubeAnalytics.overallReadinessPct}%), Fuel (${fuelAnalytics.readinessDays} Hr) & Tyre (${tyreShort + tyreCrit} Short/Crit)`,
      desc: `Ajukan SRP ${lubeAnalytics.totalSrpReqDrum} Drum pelumas (Slide 3), pastikan stok solar di atas Min ${fuelState.minReadinessDays} Hari (Slide 4), & jaga Min-Max Tyre (Slide 12–13).`,
      target: 'Target: 100% SAFE',
      color: COLORS.emerald,
    },
    {
      no: '02',
      title: `Pengendalian Kelas A & Top 10 Pareto (${top10SharePct.toFixed(1)}% Nilai Stok)`,
      desc: `Fokuskan cycle count bulanan & approval berlapis pada ${aCount} SKU Kelas A — terutama 10 Description terbesar di Slide 8.`,
      target: 'Target: IRA >= 95%',
      color: '1E3A8A',
    },
    {
      no: '03',
      title: `Eksekusi Penurunan Dead Aging F–OC5 (${formatCompactIDR(deadAgingSum)})`,
      desc: `Tinjau item tanpa pergerakan >12 bulan (Slide 9) untuk program substitusi unit, transfer antar-site, atau usulan write-off.`,
      target: 'Target: Bebas Idle Capital',
      color: COLORS.rose,
    },
    {
      no: '04',
      title: `Rekonsiliasi Discrepancy SOH (${formatCompactIDR(discrepancyRiskVal)})`,
      desc: `Selesaikan selisih pada ${plusCount + minusCount} SKU (${minusCount} MINUS) agar angka sistem Oracle sejalan dengan fisik gudang (Slide 5).`,
      target: 'Target: Selisih < 2%',
      color: COLORS.amber,
    },
    {
      no: '05',
      title: `Percepatan Expedite PO Overdue (${overdueLines} Line) & Backlog (${bacActiveCount + bacPartialCount} Line)`,
      desc: `Ekspedisi supplier pada PO melewati SLA (Slide 14) dan lengkapi No. WO serta tanggal pasang Backlog bersama Maintenance (Slide 11).`,
      target: 'Target: SLA >= 85%',
      color: COLORS.blue,
    },
  ];

  actions.forEach((act, idx) => {
    const y = 0.98 + idx * 1.12;
    s13.addShape('roundRect', {
      x: 0.45,
      y,
      w: 12.43,
      h: 0.96,
      rectRadius: 0.06,
      fill: { color: COLORS.white },
      line: { color: COLORS.slate200, width: 0.75 },
    });
    s13.addShape('roundRect', {
      x: 0.65,
      y: y + 0.18,
      w: 0.65,
      h: 0.6,
      rectRadius: 0.08,
      fill: { color: act.color },
    });
    s13.addText(act.no, {
      x: 0.65,
      y: y + 0.18,
      w: 0.65,
      h: 0.6,
      fontFace: 'Calibri',
      fontSize: 16,
      bold: true,
      color: COLORS.white,
      align: 'center',
      valign: 'middle',
    });
    s13.addText(act.title, {
      x: 1.5,
      y: y + 0.14,
      w: 8.8,
      h: 0.3,
      fontFace: 'Calibri',
      fontSize: 12.2,
      bold: true,
      color: COLORS.slate900,
    });
    s13.addText(act.desc, {
      x: 1.5,
      y: y + 0.46,
      w: 9.0,
      h: 0.42,
      fontFace: 'Calibri',
      fontSize: 9.8,
      color: COLORS.slate700,
    });
    s13.addShape('roundRect', {
      x: 10.65,
      y: y + 0.28,
      w: 2.02,
      h: 0.4,
      rectRadius: 0.08,
      fill: { color: COLORS.slate100 },
      line: { color: act.color, width: 0.75 },
    });
    s13.addText(act.target, {
      x: 10.65,
      y: y + 0.28,
      w: 2.02,
      h: 0.4,
      fontFace: 'Calibri',
      fontSize: 9,
      bold: true,
      color: act.color,
      align: 'center',
      valign: 'middle',
    });
  });

  const periodTag = periodMode === 'ALL' ? syncDate : `${periodMode}_${periodStart}_${periodEnd}`;
  const fileName = `Presentasi_WH_Valuation_Site_GAG_${periodTag}.pptx`;
  await pptx.writeFile({ fileName });
  return fileName;
}
