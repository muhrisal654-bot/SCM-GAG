import type {
  FuelModuleState,
  FuelOprCategory,
  FuelTank,
} from '../types/warehouse';
import { cleanExcelError, parseLubeNumber } from './lubricantEngine';

export const FUEL_OPR_CATEGORIES: FuelOprCategory[] = [
  'MINING',
  'MINE SUPPORT',
  'HAULING',
  'SUPPORT LIGHTING',
  'SUPPORT SARANA',
];

export const STANDARD_GAG_TANK_CODES = [
  'GCT01', 'GCT02', 'GCT03', 'GCT04', 'GCT05', 'GCT06', 'GCT07', 'GCT08',
  'GFT01', 'GFT02',
  'GCT10', 'GCT11', 'GCT12', 'GCT13', 'GCT14',
] as const;

export const STANDARD_GAG_TANK_CAPACITIES: Record<string, number> = {
  GCT01: 30000,
  GCT02: 30865,
  GCT03: 30000,
  GCT04: 30000,
  GCT05: 27000,
  GCT06: 24000,
  GCT07: 24000,
  GCT08: 24000,
  GFT01: 16000,
  GFT02: 18000,
  GCT10: 30000,
  GCT11: 45000,
  GCT12: 50000,
  GCT13: 50000,
  GCT14: 50000,
};

export const FUEL_REFUELING_HEADERS = [
  'Transaction ID',
  'Mobile ID',
  'Shift',
  'Shift Date',
  'Actual Date',
  'Actual Time',
  'Transaction Date Time',
  'Start Totalisator',
  'End Totalisator',
  'Qty Refueling',
  'Asset Number',
  'Latest HMKM',
  'HMKM Unit',
  'Operator ID',
  'Fuelman Name',
  'Storage Location',
  'Start Sounding',
  'End Sounding',
  'Foreman Name',
  'Fuelman ID',
  'Foreman ID',
  'Remarks',
  'Org Code',
  'FTS Number',
  'Project Location',
] as const;

export function resolveRefuelingTankCode(
  storageLocation?: string,
  ftsNumber?: string
): string {
  const cleanLoc = String(storageLocation || '').trim().toUpperCase().replace(/\s+/g, '');
  const cleanFts = String(ftsNumber || '').trim().toUpperCase().replace(/\s+/g, '');
  const locMatch = cleanLoc.match(/^(G[CF]T\d{2})$/);
  if (locMatch) return locMatch[1];
  const ftsMatch = cleanFts.match(/^(G[CF]T\d{2})$/);
  if (ftsMatch) return ftsMatch[1];
  if (cleanLoc.includes('GFT02') || cleanFts.includes('GFT02')) return 'GFT02';
  if (cleanLoc.includes('GFT01') || cleanFts.includes('GFT01')) return 'GFT01';
  const gctLoc = cleanLoc.match(/(G[CF]T\d{2})/) || cleanFts.match(/(G[CF]T\d{2})/);
  if (gctLoc) return gctLoc[1];
  return cleanFts || cleanLoc || 'GFT02';
}

export function buildStandardGagTanks(): FuelTank[] {
  return STANDARD_GAG_TANK_CODES.map((code) => {
    const isFieldOrNew =
      code.startsWith('GFT') || ['GCT10', 'GCT11', 'GCT12', 'GCT13', 'GCT14'].includes(code);
    return {
      tankCode: code,
      tankName: code.startsWith('GFT') ? `Fuel Truck / Tank ${code}` : `Storage Tank ${code}`,
      location: code.startsWith('GFT') ? 'MOBILE / FIELD' : 'FUEL STATION GAG',
      capacityL: STANDARD_GAG_TANK_CAPACITIES[code] || 0,
      sohL: 0,
      deadStockL: 0,
      status: isFieldOrNew ? 'ACTIVE' : 'INACTIVE',
      remarks: '',
    };
  });
}

export const DEFAULT_FUEL_STATE: FuelModuleState = {
  reportMonth: new Date().toISOString().slice(0, 7),
  poPricePerLiter: 23760,
  minReadinessDays: 7,
  planMonthlyConsL: 0,
  planMonthlyBargingWmt: 0,
  tanks: [],
  refueling: [],
  receives: [],
  ratioEntries: [],
  requestPlan: [],
  sitePerformance: [
    { site: 'BAKAN', maxCapacityL: 615000, activeCapacityL: 615000, currentSohL: 0, avgDailyL: 0, actConsL: 0, targetReadinessDays: 7 },
    { site: 'GAG', maxCapacityL: 478865, activeCapacityL: 229715, currentSohL: 0, avgDailyL: 0, actConsL: 0, targetReadinessDays: 7 },
    { site: 'TANJUNG BULI', maxCapacityL: 105000, activeCapacityL: 105000, currentSohL: 0, avgDailyL: 0, actConsL: 0, targetReadinessDays: 7 },
  ],
  masterAssets: [],
};

export function normalizeOprCategory(raw: string): FuelOprCategory {
  const s = cleanExcelError(raw).toUpperCase().trim();
  if (s.includes('LIGHT')) return 'SUPPORT LIGHTING';
  if (s.includes('SARANA')) return 'SUPPORT SARANA';
  if (s.includes('HAUL')) return 'HAULING';
  if (s.includes('MINE SUPPORT') || s.includes('SUPPORT')) return 'MINE SUPPORT';
  return 'MINING';
}

export function normalizeFuelShift(raw: string): 'I' | 'II' {
  const s = cleanExcelError(raw).toUpperCase().trim();
  if (s === 'II' || s === '2' || s.includes('NIGHT') || s.includes('MALAM')) return 'II';
  return 'I';
}

export function parseFuelNumber(raw: unknown): number {
  return parseLubeNumber(raw);
}

export interface ComputedTankRow extends FuelTank {
  usableL: number;
  emptyStorageL: number;
  utilizationPct: number;
  sohValue: number;
}

export interface FuelDailyReportRow {
  date: string;
  dayLabel: string;
  refueling: number;
  cumulativeRefueling: number;
  refDayShift: number;
  refNightShift: number;
  mining: number;
  mineSupport: number;
  hauling: number;
  supportLighting: number;
  supportSarana: number;
  receiving: number;
  valueReceiving: number;
  valueRefueling: number;
  avgRunning: number;
}

export interface FuelEquipmentMatrixRow {
  equipmentNo: string;
  eqCategory: string;
  oprCategory: FuelOprCategory;
  modelCode: string;
  days: Record<string, number>; // '01'..'31'
  refCount: number;
  periodQty: number;
  avgPerRef: number;
}

export interface FuelAnalytics {
  tanks: ComputedTankRow[];
  totalCapacityL: number;
  availableCapacityL: number;
  availableEmptyStorageL: number;
  totalSohL: number;
  totalDeadStockL: number;
  totalUsableL: number;
  totalEmptyStorageL: number;
  totalSohValue: number;
  utilizationPct: number;
  totalRefuelingL: number;
  totalRefuelingValue: number;
  totalReceiveL: number;
  totalReceiveValue: number;
  totalDayShiftL: number;
  totalNightShiftL: number;
  activeDaysCount: number;
  avgDailyL: number;
  avg7BiggestL: number;
  readinessDays: number;
  minStockL: number;
  dailyRows: FuelDailyReportRow[];
  last7Days: { rows: FuelDailyReportRow[]; totalL: number; avgL: number };
  oprBreakdown: Array<{ category: FuelOprCategory; qtyL: number; pct: number; value: number }>;
  fuelRatio: {
    actualRefuelingL: number;
    planRefuelingL: number;
    actualBargingWmt: number;
    planBargingWmt: number;
    actualRatio: number; // L/WMT
    planRatio: number; // L/WMT
    variancePct: number;
  };
  equipmentMatrix: FuelEquipmentMatrixRow[];
  requestPlanRows: Array<{
    date: string;
    openingSohL: number;
    planIncomingL: number;
    gnPinjamL: number;
    projectedConsL: number;
    closingSohL: number;
    readinessDays: number;
    emptyStorageL: number;
    remarks: string;
  }>;
  siteRows: Array<{
    site: string;
    maxCapacityL: number;
    activeCapacityL: number;
    currentSohL: number;
    utilizePct: number;
    avgDailyL: number;
    actConsL: number;
    maxReadinessDays: number;
    actualReadinessDays: number;
  }>;
}

export function computeFuelAnalytics(data: FuelModuleState, filterMonth?: string): FuelAnalytics {
  const poPrice = Number(data.poPricePerLiter) || 0;
  const minDays = Number(data.minReadinessDays) || 7;
  const monthKey = filterMonth || data.reportMonth || '';

  // 1. Tanks calculation (ordered consistently along capture order first, then any custom tanks)
  const tankRank = new Map<string, number>(
    STANDARD_GAG_TANK_CODES.map((code, idx) => [code, idx])
  );
  const rawTanks = [...(data.tanks || [])].sort((a, b) => {
    const ra = tankRank.get(String(a.tankCode || '').toUpperCase()) ?? 999;
    const rb = tankRank.get(String(b.tankCode || '').toUpperCase()) ?? 999;
    if (ra !== rb) return ra - rb;
    return String(a.tankCode || '').localeCompare(String(b.tankCode || ''));
  });
  const tanks: ComputedTankRow[] = rawTanks.map((t) => {
    const cap = Math.max(0, Number(t.capacityL) || 0);
    const soh = Math.max(0, Number(t.sohL) || 0);
    const dead = Math.max(0, Number(t.deadStockL) || 0);
    const usableL = Math.max(0, soh - dead);
    const emptyStorageL = Math.max(0, cap - soh);
    const utilizationPct = cap > 0 ? Math.round((soh / cap) * 1000) / 10 : 0;
    return { ...t, capacityL: cap, sohL: soh, deadStockL: dead, usableL, emptyStorageL, utilizationPct, sohValue: soh * poPrice };
  });

  const totalCapacityL = tanks.reduce((s, t) => s + t.capacityL, 0);
  const activeTanks = tanks.filter((t) => t.status === 'ACTIVE');
  const availableCapacityL = activeTanks.reduce((s, t) => s + t.capacityL, 0);
  const availableEmptyStorageL = activeTanks.reduce((s, t) => s + t.emptyStorageL, 0);
  const totalSohL = tanks.reduce((s, t) => s + t.sohL, 0);
  const totalDeadStockL = tanks.reduce((s, t) => s + t.deadStockL, 0);
  const totalUsableL = Math.max(0, totalSohL - totalDeadStockL);
  const totalEmptyStorageL = Math.max(0, totalCapacityL - totalSohL);
  const totalSohValue = totalSohL * poPrice;
  const utilizationPct = totalCapacityL > 0 ? Math.round((totalSohL / totalCapacityL) * 1000) / 10 : 0;

  // Asset lookup map so imported/manual Refueling rows automatically stay connected to Opr. Category
  const assetByUnit = new Map(
    (data.masterAssets || []).map((a) => [String(a.eqNumber || '').trim().toUpperCase(), a])
  );

  // 2. Active refueling & receives (filtered by month if selected)
  const activeRef = (data.refueling || [])
    .filter((r) => {
      if (r.status === 'VOID') return false;
      if (monthKey && monthKey !== 'ALL' && r.shiftDate && !r.shiftDate.startsWith(monthKey)) return false;
      return true;
    })
    .map((r) => {
      const unitKey = String(r.equipmentNo || '').trim().toUpperCase();
      const asset = assetByUnit.get(unitKey);
      if (!asset) return r;
      return {
        ...r,
        oprCategory: asset.oprCategory || r.oprCategory,
        eqCategory: r.eqCategory || asset.eqCategory,
        modelCode: r.modelCode || asset.code || asset.model,
      };
    });

  const activeRec = (data.receives || []).filter((r) => {
    if (r.status === 'VOID') return false;
    if (monthKey && monthKey !== 'ALL' && r.date && !r.date.startsWith(monthKey)) return false;
    return true;
  });

  // 3. Report Daily (Exact Excel SUMIFS replica)
  const byDate = new Map<string, Omit<FuelDailyReportRow, 'cumulativeRefueling' | 'avgRunning'>>();
  const ensureDate = (date: string) => {
    let row = byDate.get(date);
    if (!row) {
      const parts = date.split('-');
      const dLabel = parts.length === 3 ? `${parts[2]}/${parts[1]}` : date;
      row = {
        date,
        dayLabel: dLabel,
        refueling: 0,
        refDayShift: 0,
        refNightShift: 0,
        mining: 0,
        mineSupport: 0,
        hauling: 0,
        supportLighting: 0,
        supportSarana: 0,
        receiving: 0,
        valueReceiving: 0,
        valueRefueling: 0,
      };
      byDate.set(date, row);
    }
    return row;
  };

  let totalDayShiftL = 0;
  let totalNightShiftL = 0;

  for (let i = 0; i < activeRef.length; i++) {
    const r = activeRef[i];
    if (!r.shiftDate) continue;
    const qty = Number(r.qtyL) || 0;
    const d = ensureDate(r.shiftDate);
    d.refueling += qty;
    d.valueRefueling += qty * poPrice;
    if (r.shift === 'II') {
      d.refNightShift += qty;
      totalNightShiftL += qty;
    } else {
      d.refDayShift += qty;
      totalDayShiftL += qty;
    }
    if (r.oprCategory === 'MINING') d.mining += qty;
    else if (r.oprCategory === 'MINE SUPPORT') d.mineSupport += qty;
    else if (r.oprCategory === 'HAULING') d.hauling += qty;
    else if (r.oprCategory === 'SUPPORT LIGHTING') d.supportLighting += qty;
    else if (r.oprCategory === 'SUPPORT SARANA') d.supportSarana += qty;
  }

  let totalReceiveL = 0;
  let totalReceiveValue = 0;
  for (let i = 0; i < activeRec.length; i++) {
    const rec = activeRec[i];
    const qty = Number(rec.unloadingQtyL) || 0;
    const val = Number(rec.totalValue) || qty * (Number(rec.poPrice) || poPrice);
    totalReceiveL += qty;
    totalReceiveValue += val;
    if (rec.date) {
      const d = ensureDate(rec.date);
      d.receiving += qty;
      d.valueReceiving += val;
    }
  }

  const sortedDates = Array.from(byDate.keys()).sort();
  let cum = 0;
  const dailyRows: FuelDailyReportRow[] = sortedDates.map((dt, idx) => {
    const d = byDate.get(dt)!;
    cum += d.refueling;
    return {
      ...d,
      cumulativeRefueling: cum,
      avgRunning: Math.round(cum / (idx + 1)),
    };
  });

  const totalRefuelingL = dailyRows.reduce((s, d) => s + d.refueling, 0);
  const totalRefuelingValue = totalRefuelingL * poPrice;
  const activeRefDays = dailyRows.filter((d) => d.refueling > 0);
  const activeDaysCount = activeRefDays.length;
  const avgDailyL = activeDaysCount > 0 ? Math.round(totalRefuelingL / activeDaysCount) : 0;

  // Excel: Avg 7 Biggest Consumption
  const top7 = [...activeRefDays].sort((a, b) => b.refueling - a.refueling).slice(0, 7);
  const avg7BiggestL = top7.length > 0
    ? Math.round(top7.reduce((s, d) => s + d.refueling, 0) / top7.length)
    : 0;

  // Readiness Days = Usable Stock / Avg Daily (safe guard)
  const readinessDays = avgDailyL > 0 ? Math.round((totalUsableL / avgDailyL) * 10) / 10 : 0;
  const minStockL = avgDailyL * minDays;

  // Right-side 7-day rolling window
  const last7Rows = dailyRows.slice(-7);
  const last7Total = last7Rows.reduce((s, d) => s + d.refueling, 0);
  const last7Days = {
    rows: last7Rows,
    totalL: last7Total,
    avgL: last7Rows.length > 0 ? Math.round(last7Total / last7Rows.length) : 0,
  };

  // Opr. Category Breakdown
  const oprMap = new Map<FuelOprCategory, number>();
  FUEL_OPR_CATEGORIES.forEach((c) => oprMap.set(c, 0));
  activeRef.forEach((r) => oprMap.set(r.oprCategory, (oprMap.get(r.oprCategory) || 0) + (Number(r.qtyL) || 0)));
  const oprBreakdown = FUEL_OPR_CATEGORIES.map((category) => {
    const qtyL = oprMap.get(category) || 0;
    return {
      category,
      qtyL,
      pct: totalRefuelingL > 0 ? Math.round((qtyL / totalRefuelingL) * 1000) / 10 : 0,
      value: qtyL * poPrice,
    };
  });

  // 4. Fuel Ratio (L/WMT)
  const actualBargingWmt = (data.ratioEntries || []).reduce((s, e) => s + (Number(e.actualBargingWmt) || 0), 0);
  const planBargingFromEntries = (data.ratioEntries || []).reduce((s, e) => s + (Number(e.planBargingWmt) || 0), 0);
  const planConsFromEntries = (data.ratioEntries || []).reduce((s, e) => s + (Number(e.planConsL) || 0), 0);
  const planBargingWmt = Number(data.planMonthlyBargingWmt) || planBargingFromEntries;
  const planRefuelingL = Number(data.planMonthlyConsL) || planConsFromEntries;
  const actualRatio = actualBargingWmt > 0 ? Math.round((totalRefuelingL / actualBargingWmt) * 100) / 100 : 0;
  const planRatio = planBargingWmt > 0 ? Math.round((planRefuelingL / planBargingWmt) * 100) / 100 : 0;
  const variancePct = planRatio > 0 ? Math.round(((actualRatio - planRatio) / planRatio) * 1000) / 10 : 0;

  // 5. Ref per Equipment Matrix (Unit x Days 01..31)
  const eqMap = new Map<string, FuelEquipmentMatrixRow>();
  activeRef.forEach((r) => {
    const key = String(r.equipmentNo || 'UNKNOWN').trim().toUpperCase();
    let row = eqMap.get(key);
    if (!row) {
      row = {
        equipmentNo: key,
        eqCategory: r.eqCategory || '-',
        oprCategory: r.oprCategory,
        modelCode: r.modelCode || '-',
        days: {},
        refCount: 0,
        periodQty: 0,
        avgPerRef: 0,
      };
      eqMap.set(key, row);
    }
    const dayStr = (r.shiftDate || '').slice(8, 10);
    const qty = Number(r.qtyL) || 0;
    if (dayStr) row.days[dayStr] = (row.days[dayStr] || 0) + qty;
    row.refCount += 1;
    row.periodQty += qty;
  });
  const equipmentMatrix = Array.from(eqMap.values())
    .map((r) => ({ ...r, avgPerRef: r.refCount > 0 ? Math.round((r.periodQty / r.refCount) * 10) / 10 : 0 }))
    .sort((a, b) => b.periodQty - a.periodQty);

  // 6. Request Plan projection
  let runningSoh = totalSohL;
  const requestPlanRows = (data.requestPlan || [])
    .slice()
    .sort((a, b) => a.date.localeCompare(b.date))
    .map((rp) => {
      const opening = runningSoh;
      const cons = Number(rp.planAvgDailyL) || avgDailyL;
      const incoming = Number(rp.planIncomingL) || 0;
      const pinjam = Number(rp.gnPinjamL) || 0;
      const closing = Math.max(0, opening + incoming + pinjam - cons);
      runningSoh = closing;
      const rDays = cons > 0 ? Math.round((Math.max(0, closing - totalDeadStockL) / cons) * 10) / 10 : 0;
      return {
        date: rp.date,
        openingSohL: opening,
        planIncomingL: incoming,
        gnPinjamL: pinjam,
        projectedConsL: cons,
        closingSohL: closing,
        readinessDays: rDays,
        emptyStorageL: Math.max(0, totalCapacityL - closing),
        remarks: rp.remarks || '',
      };
    });

  // 7. Multi-site SOH Performance (live-sync GAG site row!)
  const siteRows = (data.sitePerformance || []).map((sp) => {
    const isGag = sp.site.toUpperCase().includes('GAG');
    const maxCap = isGag && totalCapacityL > 0 ? totalCapacityL : sp.maxCapacityL;
    const activeCap = sp.activeCapacityL > 0 ? sp.activeCapacityL : maxCap;
    const soh = isGag ? totalSohL : sp.currentSohL;
    const avgD = isGag && avgDailyL > 0 ? avgDailyL : sp.avgDailyL;
    const actC = isGag && totalRefuelingL > 0 ? totalRefuelingL : sp.actConsL;
    const utilizePct = activeCap > 0 ? Math.round((soh / activeCap) * 1000) / 10 : 0;
    const maxReadinessDays = avgD > 0 ? Math.round((activeCap / avgD) * 10) / 10 : 0;
    const actualReadinessDays = avgD > 0 ? Math.round((soh / avgD) * 10) / 10 : 0;
    return {
      site: sp.site,
      maxCapacityL: maxCap,
      activeCapacityL: activeCap,
      currentSohL: soh,
      utilizePct,
      avgDailyL: avgD,
      actConsL: actC,
      maxReadinessDays,
      actualReadinessDays,
    };
  });

  return {
    tanks,
    totalCapacityL,
    availableCapacityL,
    availableEmptyStorageL,
    totalSohL,
    totalDeadStockL,
    totalUsableL,
    totalEmptyStorageL,
    totalSohValue,
    utilizationPct,
    totalRefuelingL,
    totalRefuelingValue,
    totalReceiveL,
    totalReceiveValue,
    totalDayShiftL,
    totalNightShiftL,
    activeDaysCount,
    avgDailyL,
    avg7BiggestL,
    readinessDays,
    minStockL,
    dailyRows,
    last7Days,
    oprBreakdown,
    fuelRatio: {
      actualRefuelingL: totalRefuelingL,
      planRefuelingL,
      actualBargingWmt,
      planBargingWmt,
      actualRatio,
      planRatio,
      variancePct,
    },
    equipmentMatrix,
    requestPlanRows,
    siteRows,
  };
}
