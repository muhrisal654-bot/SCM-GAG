import type {
  LubeForecastEntry,
  LubeOwnership,
  LubeSkuItem,
  LubeTransaction,
  LubricantModuleState,
} from '../types/warehouse';
import { isAdBlueItem } from '../data/defaults';

export const LUBE_CATEGORIES = [
  'ENGINE OIL (15W-40)',
  'HYDRAULIC OIL (VG 68 / ZS 68)',
  'GEAR OIL (80W-90)',
  'GEAR OIL (85W-140)',
  'TRANSMISSION OIL/FLUID (ATF / DIII MV)',
  'TRANSMISSION/WET BRAKES OIL (S4 TXM / MPV / SAE 10W-30)',
  'TRANSMISSION OIL (S4 CX 50 / SAE 50 / ACX 50)',
  'TRANSMISSION OIL (S4 CX 30 / SAE 30 / ACX 30)',
  'GREASE (EPX-NL 2 / MULITIS EP 2)',
  'RADIATOR COOLANT',
] as const;

export const LUBE_BRANDS = ['PERTAMINA', 'TOTAL', 'SINOPEC', 'SHELL'] as const;

export const DEFAULT_LUBE_STATE: LubricantModuleState = {
  reportPeriod: new Date().toISOString().slice(0, 7),
  skus: [],
  transactions: [],
  forecast2027: [
    { month: '2027-01', label: 'Jan 2027', drumQty: 0, notes: '' },
    { month: '2027-02', label: 'Feb 2027', drumQty: 0, notes: '' },
    { month: '2027-03', label: 'Mar 2027', drumQty: 0, notes: '' },
  ],
  signatories: {
    srpPreparedBy: 'MICHAEL PANANGGUNG',
    srpCheckedBy: 'NATAN KANDOU',
    srpApprovedBy: 'NOVI HERYANTO',
    srpAckBy: 'CANDRA KURNIAWAN',
    weeklyPreparedBy: 'STOREKEEPER GST01',
    weeklyCheckedBy: 'INVENTORY OFFICER',
    weeklyStoreBy: 'SUPERVISOR LOGISTIC',
    weeklySpvBy: 'HEAD OF DEPT SCM',
    weeklyPmBy: 'PROJECT MANAGER',
    weeklyScmHoBy: 'SCM MANAGER HO',
  },
};

export function cleanExcelError(raw: unknown): string {
  const s = String(raw ?? '').trim();
  if (!s) return '';
  if (/^(#N\/A|#DIV\/0!|#VALUE!|#REF!|#NAME\?|#NUM!|Err:\d+)$/i.test(s)) return '';
  return s;
}

export function parseLubeNumber(raw: unknown): number {
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : 0;
  const cleaned = cleanExcelError(raw).replace(/Rp|\s|DRUM|L|LITER/gi, '').trim();
  if (!cleaned || cleaned === '-') return 0;
  const hasComma = cleaned.includes(',');
  const hasDot = cleaned.includes('.');
  let norm = cleaned;
  if (hasComma && hasDot) {
    norm = cleaned.lastIndexOf('.') > cleaned.lastIndexOf(',')
      ? cleaned.replace(/,/g, '')
      : cleaned.replace(/\./g, '').replace(',', '.');
  } else if (hasComma) {
    norm = /,\d{3}($|,)/.test(cleaned) ? cleaned.replace(/,/g, '') : cleaned.replace(',', '.');
  } else if (/^\d{1,3}(\.\d{3})+$/.test(cleaned)) {
    norm = cleaned.replace(/\./g, '');
  }
  const n = Number(norm);
  return Number.isFinite(n) ? n : 0;
}

export function inferLubeCategory(text: string): string {
  const t = String(text || '').toUpperCase();
  if (t.includes('GREASE') || t.includes('GEMUK') || t.includes('EPX') || t.includes('MULTIS') || t.includes('MULITIS') || t.includes('GADUS') || t.includes('EP 2') || t.includes('NLGI 2')) {
    return LUBE_CATEGORIES[8];
  }
  if (t.includes('COOLANT') || t.includes('RADIATOR')) return LUBE_CATEGORIES[9];
  if (t.includes('85W-140') || t.includes('85W140')) return LUBE_CATEGORIES[3];
  if (t.includes('80W-90') || t.includes('80W90')) return LUBE_CATEGORIES[2];
  if (t.includes('10W-30') || t.includes('10W30') || t.includes('TXM') || t.includes('MPV') || t.includes('TRACTOR') || t.includes('WET BRAKE')) {
    return LUBE_CATEGORIES[5];
  }
  if (t.includes('ATF') || t.includes('DIII') || t.includes('DEXRON') || t.includes('DEXMATIC')) return LUBE_CATEGORIES[4];
  if (t.includes('CX 50') || t.includes('ACX 50') || t.includes('SAE 50') || t.includes('TRANS 50') || t.includes('TRANSLIK') || t.includes('ROTE')) {
    return LUBE_CATEGORIES[6];
  }
  if (t.includes('CX 30') || t.includes('ACX 30') || t.includes('SAE 30') || t.includes('TRANS 30') || t.includes('T0-4') || t.includes('TO-4') || t.includes('T04') || t.includes('TO4')) {
    return LUBE_CATEGORIES[7];
  }
  if (t.includes('VG 68') || t.includes('VG68') || t.includes('ZS 68') || t.includes('L-HM 68') || t.includes('HM 68') || t.includes('TURALIK') || t.includes('AZOLLA') || t.includes('HYDRAULIC') || t.includes('TELLUS')) {
    return LUBE_CATEGORIES[1];
  }
  if (t.includes('15W-40') || t.includes('15W40') || t.includes('MEDITRAN') || t.includes('RUBIA') || t.includes('RIMULA') || t.includes('ENGINE OIL')) {
    return LUBE_CATEGORIES[0];
  }
  return t.includes('GEAR') || t.includes('RORED') ? LUBE_CATEGORIES[2] : LUBE_CATEGORIES[0];
}

export function inferLubeBrand(text: string): string {
  const t = String(text || '').toUpperCase();
  if (t.includes('SHELL') || t.includes('RIMULA') || t.includes('TELLUS') || t.includes('SPIRAX') || t.includes('GADUS')) return 'SHELL';
  if (t.includes('TOTAL') || t.includes('RUBIA') || t.includes('AZOLLA') || t.includes('DYNATRANS') || t.includes('MULTIS')) return 'TOTAL';
  if (t.includes('SINOPEC') || t.includes('TULUX')) return 'SINOPEC';
  return 'PERTAMINA';
}

export function normalizeOwnership(raw: string): LubeOwnership {
  const t = String(raw || '').trim().toUpperCase();
  if (t.includes('CSG') || t.includes('CONSIGN') || t.includes('KONSINYASI')) return 'CSG';
  return 'STOCK';
}

export function buildStandardLubeTemplateSkus(): LubeSkuItem[] {
  return LUBE_CATEGORIES.map((category, idx) => ({
    id: `LUBE-STD-${idx + 1}`,
    itemNumber: `LUB-${String(idx + 1).padStart(3, '0')}`,
    category,
    brand: idx % 4 === 0 ? 'PERTAMINA' : idx % 4 === 1 ? 'TOTAL' : idx % 4 === 2 ? 'SHELL' : 'SINOPEC',
    description: category,
    ownership: idx === 1 || idx === 6 ? 'CSG' : 'STOCK',
    uom: 'DRUM',
    openingDrum: 0,
    minDrum: 0,
    maxDrum: 0,
    planMonthlyDrum: 0,
    avgMonthlyDrum: 0,
    ltMonths: 1.0,
    ssMonths: 1.0,
    coMonths: 1.0,
    lastPoPrice: 0,
    supplier: '',
    onOrderDrum: 0,
    remarks: '',
  }));
}

export interface ComputedLubeSkuRow extends LubeSkuItem {
  inDrum: number;
  outDrum: number;
  inStockDrum: number;
  inCsgDrum: number;
  outStockDrum: number;
  outCsgDrum: number;
  closingDrum: number;
  receivedValue: number;
  transferValue: number;
  sohValue: number;
  readinessPct: number;
  availability: 0 | 1;
  hasAltBrand: boolean;
  altBrandNames: string[];
  consumptionStatus: 'UNDER' | 'ON PLAN' | 'OVER';
  consumptionVariancePct: number;
  srpMinCalc: number;
  srpMaxCalc: number;
  effectiveMin: number;
  effectiveMax: number;
  serviceLevelPct: number;
  srpReqQty: number;
}

export interface ComputedLubeCategoryRow {
  category: string;
  skuCount: number;
  openingDrum: number;
  inDrum: number;
  outDrum: number;
  closingDrum: number;
  minDrum: number;
  maxDrum: number;
  planDrum: number;
  sohValue: number;
  receivedValue: number;
  transferValue: number;
  readinessPct: number;
  availability: 0 | 1;
  hasAltBrand: boolean;
  consumptionStatus: 'UNDER' | 'ON PLAN' | 'OVER';
  stockDrum: number;
  csgDrum: number;
  brands: string[];
}

export interface ComputedLubeAnalytics {
  skuRows: ComputedLubeSkuRow[];
  categoryRows: ComputedLubeCategoryRow[];
  brandBreakdown: Array<{ brand: string; closingDrum: number; value: number; inDrum: number; outDrum: number }>;
  totalOpeningDrum: number;
  totalSohDrum: number;
  totalSohValue: number;
  totalStockDrum: number;
  totalCsgDrum: number;
  totalReceivedDrum: number;
  totalReceivedValue: number;
  totalTransferDrum: number;
  totalTransferValue: number;
  overallReadinessPct: number;
  shortCount: number;
  criticalCount: number;
  underCount: number;
  onPlanCount: number;
  overCount: number;
  totalSrpReqDrum: number;
  forecastTotalDrum: number;
}

export function getConsumptionStatus(actual: number, plan: number): 'UNDER' | 'ON PLAN' | 'OVER' {
  if (plan <= 0) return actual > 0 ? 'OVER' : 'ON PLAN';
  const ratio = actual / plan;
  if (ratio < 0.9) return 'UNDER';
  if (ratio <= 1.1) return 'ON PLAN';
  return 'OVER';
}

export function computeLubeAnalytics(
  data: LubricantModuleState,
  dateStart?: string,
  dateEnd?: string
): ComputedLubeAnalytics {
  const roundDrum = (n: number) => Math.round(n * 100) / 100;

  const activeTx = (data.transactions || []).filter((t) => {
    if (t.status === 'VOID') return false;
    if (isAdBlueItem({ itemNumber: t.itemNumber, description: t.description })) return false;
    if (dateStart && t.date && t.date < dateStart) return false;
    if (dateEnd && t.date && t.date > dateEnd) return false;
    return true;
  });

  // Pre-aggregate IN/OUT by SKU key (itemNumber|brand|ownership) and fallback by itemNumber
  const inByKey = new Map<string, { all: number; stock: number; csg: number; val: number }>();
  const outByKey = new Map<string, { all: number; stock: number; csg: number; val: number }>();

  const bump = (
    map: Map<string, { all: number; stock: number; csg: number; val: number }>,
    key: string,
    qty: number,
    ownership: LubeOwnership,
    val: number
  ) => {
    const prev = map.get(key) || { all: 0, stock: 0, csg: 0, val: 0 };
    prev.all += qty;
    if (ownership === 'CSG') prev.csg += qty;
    else prev.stock += qty;
    prev.val += val;
    map.set(key, prev);
  };

  for (let i = 0; i < activeTx.length; i++) {
    const tx = activeTx[i];
    const key = String(tx.itemNumber || tx.category || '').trim().toUpperCase();
    const qty = Number(tx.qtyDrum) || 0;
    const val = Number(tx.totalValue) || qty * (Number(tx.unitPrice) || 0);
    if (tx.type === 'IN') bump(inByKey, key, qty, tx.ownership, val);
    else bump(outByKey, key, qty, tx.ownership, val);
  }

  // First pass to compute closing SOH per SKU (excluding AdBlue) so we can detect Alternative Brand availability in same category
  const tempRows = (data.skus || [])
    .filter((sku) => !isAdBlueItem({ itemNumber: sku.itemNumber, description: sku.description }))
    .map((sku) => {
      const key = String(sku.itemNumber || sku.category || '').trim().toUpperCase();
      const inAgg = inByKey.get(key) || { all: 0, stock: 0, csg: 0, val: 0 };
      const outAgg = outByKey.get(key) || { all: 0, stock: 0, csg: 0, val: 0 };
      const opening = Number(sku.openingDrum) || 0;
      const closingDrum = roundDrum(opening + inAgg.all - outAgg.all);
      return { sku, inAgg, outAgg, closingDrum };
    });

  // Category -> available brands map
  const availBrandsByCat = new Map<string, Set<string>>();
  tempRows.forEach(({ sku, closingDrum }) => {
    if (closingDrum > 0) {
      const catKey = sku.category.toUpperCase();
      let set = availBrandsByCat.get(catKey);
      if (!set) {
        set = new Set<string>();
        availBrandsByCat.set(catKey, set);
      }
      set.add((sku.brand || 'OTHER').toUpperCase());
    }
  });

  const skuRows: ComputedLubeSkuRow[] = tempRows.map(({ sku, inAgg, outAgg, closingDrum }) => {
    const price = Number(sku.lastPoPrice) || 0;
    const receivedValue = inAgg.val > 0 ? inAgg.val : inAgg.all * price;
    const transferValue = outAgg.val > 0 ? outAgg.val : outAgg.all * price;
    const sohValue = Math.max(0, closingDrum) * price;

    // SRP Excel formula: Min = Avg * (LT + SS), Max = Avg * (LT + SS + CO)
    const avg = Number(sku.avgMonthlyDrum) || Number(sku.planMonthlyDrum) || 0;
    const lt = Number(sku.ltMonths) || 1;
    const ss = Number(sku.ssMonths) || 1;
    const co = Number(sku.coMonths) || 1;
    const srpMinCalc = Math.round(avg * (lt + ss) * 10) / 10;
    const srpMaxCalc = Math.round(avg * (lt + ss + co) * 10) / 10;
    const effectiveMin = (Number(sku.minDrum) || 0) > 0 ? Number(sku.minDrum) : srpMinCalc;
    const effectiveMax = (Number(sku.maxDrum) || 0) > 0 ? Number(sku.maxDrum) : srpMaxCalc;

    const readinessPct = effectiveMin > 0
      ? Math.min(100, Math.round((Math.max(0, closingDrum) / effectiveMin) * 1000) / 10)
      : 100;

    const availability: 0 | 1 = closingDrum > 0 ? 1 : 0;
    const catAvail = availBrandsByCat.get(sku.category.toUpperCase());
    const altBrandNames = catAvail
      ? Array.from(catAvail).filter((b) => b !== (sku.brand || '').toUpperCase())
      : [];
    const hasAltBrand = availability === 0 && altBrandNames.length > 0;

    const plan = Number(sku.planMonthlyDrum) || 0;
    const consumptionStatus = getConsumptionStatus(outAgg.all, plan);
    const consumptionVariancePct = plan > 0
      ? Math.round(((outAgg.all - plan) / plan) * 1000) / 10
      : 0;

    const serviceLevelPct = effectiveMax > 0
      ? Math.round((Math.max(0, closingDrum) / effectiveMax) * 1000) / 10
      : 100;
    const onOrder = Number(sku.onOrderDrum) || 0;
    const srpReqQty = Math.max(0, Math.ceil(effectiveMax - Math.max(0, closingDrum) - onOrder));

    return {
      ...sku,
      inDrum: inAgg.all,
      outDrum: outAgg.all,
      inStockDrum: inAgg.stock,
      inCsgDrum: inAgg.csg,
      outStockDrum: outAgg.stock,
      outCsgDrum: outAgg.csg,
      closingDrum,
      receivedValue,
      transferValue,
      sohValue,
      readinessPct,
      availability,
      hasAltBrand,
      altBrandNames,
      consumptionStatus,
      consumptionVariancePct,
      srpMinCalc,
      srpMaxCalc,
      effectiveMin,
      effectiveMax,
      serviceLevelPct,
      srpReqQty,
    };
  });

  // Roll up by standardized 10 categories (plus any custom category imported)
  const catMap = new Map<string, ComputedLubeCategoryRow>();
  const ensureCat = (cat: string) => {
    const key = cat.trim() || 'OTHER';
    let row = catMap.get(key);
    if (!row) {
      row = {
        category: key,
        skuCount: 0,
        openingDrum: 0,
        inDrum: 0,
        outDrum: 0,
        closingDrum: 0,
        minDrum: 0,
        maxDrum: 0,
        planDrum: 0,
        sohValue: 0,
        receivedValue: 0,
        transferValue: 0,
        readinessPct: 100,
        availability: 0,
        hasAltBrand: false,
        consumptionStatus: 'ON PLAN',
        stockDrum: 0,
        csgDrum: 0,
        brands: [],
      };
      catMap.set(key, row);
    }
    return row;
  };

  skuRows.forEach((s) => {
    const c = ensureCat(s.category);
    c.skuCount += 1;
    c.openingDrum += Number(s.openingDrum) || 0;
    c.inDrum += s.inDrum;
    c.outDrum += s.outDrum;
    c.closingDrum += s.closingDrum;
    c.minDrum += s.effectiveMin;
    c.maxDrum += s.effectiveMax;
    c.planDrum += Number(s.planMonthlyDrum) || 0;
    c.sohValue += s.sohValue;
    c.receivedValue += s.receivedValue;
    c.transferValue += s.transferValue;
    if (s.ownership === 'CSG') c.csgDrum += s.closingDrum;
    else c.stockDrum += s.closingDrum;
    if (s.brand && !c.brands.includes(s.brand)) c.brands.push(s.brand);
  });

  const categoryRows = Array.from(catMap.values()).map((c) => {
    const readinessPct = c.minDrum > 0
      ? Math.min(100, Math.round((Math.max(0, c.closingDrum) / c.minDrum) * 1000) / 10)
      : 100;
    const availability: 0 | 1 = c.closingDrum > 0 ? 1 : 0;
    const consumptionStatus = getConsumptionStatus(c.outDrum, c.planDrum);
    return {
      ...c,
      readinessPct,
      availability,
      hasAltBrand: c.brands.length > 1 && c.closingDrum > 0,
      consumptionStatus,
    };
  });

  // Brand breakdown
  const brandMap = new Map<string, { brand: string; closingDrum: number; value: number; inDrum: number; outDrum: number }>();
  skuRows.forEach((s) => {
    const b = (s.brand || 'OTHER').toUpperCase();
    const prev = brandMap.get(b) || { brand: b, closingDrum: 0, value: 0, inDrum: 0, outDrum: 0 };
    prev.closingDrum += s.closingDrum;
    prev.value += s.sohValue;
    prev.inDrum += s.inDrum;
    prev.outDrum += s.outDrum;
    brandMap.set(b, prev);
  });

  const totalOpeningDrum = roundDrum(skuRows.reduce((s, r) => s + (Number(r.openingDrum) || 0), 0));
  const totalSohDrum = roundDrum(skuRows.reduce((s, r) => s + r.closingDrum, 0));
  const totalSohValue = Math.round(skuRows.reduce((s, r) => s + r.sohValue, 0));
  const totalStockDrum = roundDrum(skuRows.filter((r) => r.ownership === 'STOCK').reduce((s, r) => s + r.closingDrum, 0));
  const totalCsgDrum = roundDrum(skuRows.filter((r) => r.ownership === 'CSG').reduce((s, r) => s + r.closingDrum, 0));
  const totalReceivedDrum = roundDrum(skuRows.reduce((s, r) => s + r.inDrum, 0));
  const totalReceivedValue = Math.round(skuRows.reduce((s, r) => s + r.receivedValue, 0));
  const totalTransferDrum = roundDrum(skuRows.reduce((s, r) => s + r.outDrum, 0));
  const totalTransferValue = Math.round(skuRows.reduce((s, r) => s + r.transferValue, 0));
  const totalMin = skuRows.reduce((s, r) => s + r.effectiveMin, 0);
  const overallReadinessPct = categoryRows.length === 0
    ? 0
    : totalMin > 0
      ? Math.min(100, Math.round((Math.max(0, totalSohDrum) / totalMin) * 1000) / 10)
      : Math.round((categoryRows.reduce((s, c) => s + c.readinessPct, 0) / categoryRows.length) * 10) / 10;

  const shortCount = categoryRows.filter((c) => c.readinessPct >= 50 && c.readinessPct < 100).length;
  const criticalCount = categoryRows.filter((c) => c.readinessPct < 50).length;
  const underCount = categoryRows.filter((c) => c.consumptionStatus === 'UNDER').length;
  const onPlanCount = categoryRows.filter((c) => c.consumptionStatus === 'ON PLAN').length;
  const overCount = categoryRows.filter((c) => c.consumptionStatus === 'OVER').length;
  const totalSrpReqDrum = skuRows.reduce((s, r) => s + r.srpReqQty, 0);
  const forecastTotalDrum = (data.forecast2027 || []).reduce((s, f: LubeForecastEntry) => s + (Number(f.drumQty) || 0), 0);

  return {
    skuRows,
    categoryRows,
    brandBreakdown: Array.from(brandMap.values()).sort((a, b) => b.closingDrum - a.closingDrum),
    totalOpeningDrum,
    totalSohDrum,
    totalSohValue,
    totalStockDrum,
    totalCsgDrum,
    totalReceivedDrum,
    totalReceivedValue,
    totalTransferDrum,
    totalTransferValue,
    overallReadinessPct,
    shortCount,
    criticalCount,
    underCount,
    onPlanCount,
    overCount,
    totalSrpReqDrum,
    forecastTotalDrum,
  };
}
