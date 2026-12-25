import {
  MONTHS,
  computePrgrRealQtyOpen,
  isAdBlueItem,
  isFuelOrSolarItem,
  isLubricantOrOilItem,
  isPartGst01,
  normSubinv,
  normalizeItemCode,
} from '../data/defaults';
import type {
  AppState,
  FuelModuleState,
  FuelOprCategory,
  FuelReceiveTx,
  FuelRefuelingTx,
  GITransaction,
  GRTransaction,
  LubeSkuItem,
  LubeTransaction,
  LubricantModuleState,
  PRGRItem,
  PartMaster,
} from '../types/warehouse';
import {
  DEFAULT_FUEL_STATE,
  STANDARD_GAG_TANK_CODES,
  buildStandardGagTanks,
  normalizeOprCategory,
  resolveRefuelingTankCode,
} from './fuelEngine';
import {
  DEFAULT_LUBE_STATE,
  inferLubeBrand,
  inferLubeCategory,
} from './lubricantEngine';

export interface ResolvedItemRef {
  itemNumber: string;
  description: string;
  uom: string;
  unitValue: number;
  domain: 'FUEL' | 'GST01' | 'SPAREPART';
  isActiveInMaster: boolean;
  source: 'MASTER' | 'PRGR' | 'LUBE' | 'FUEL';
  matchedPart: PartMaster | null;
  matchedPrgr: PRGRItem | null;
  matchedLubeSku: LubeSkuItem | null;
}

export function normalizeTankCode(raw?: string): string {
  const cleaned = String(raw || '')
    .trim()
    .toUpperCase()
    .replace(/\s+/g, '');
  if (!cleaned) return 'GCT01';
  const exact = STANDARD_GAG_TANK_CODES.find((t) => t === cleaned);
  if (exact) return exact;
  return cleaned;
}

export function findMasterPartAny(parts: PartMaster[], rawItem: string): PartMaster | null {
  const k = normalizeItemCode(rawItem);
  if (!k) return null;
  return (
    parts.find(
      (p) =>
        normalizeItemCode(p.itemNumber) === k ||
        normalizeItemCode(p.altPartNumber) === k ||
        normalizeItemCode(p.longDescription) === k
    ) || null
  );
}

/**
 * Resolves any itemNumber across Item Master (Active Y & N), PR-GR, Lubricant SKUs, and Fuel/Solar.
 * Prevents false "tidak ditemukan" errors for Solar, Lube, Inactive SOH=0 SKUs, or PR-GR items.
 */
export function resolveItemReference(
  state: AppState,
  rawItemNumber: string,
  explicitSubinv?: string
): ResolvedItemRef | null {
  const key = normalizeItemCode(rawItemNumber);
  if (!key) return null;

  const part = findMasterPartAny(state.masterParts, key);
  const prgr =
    state.prgrList.find((r) => normalizeItemCode(r.itemNumber) === key) || null;
  const lubeSku =
    state.lubricantData?.skus.find((s) => normalizeItemCode(s.itemNumber) === key) || null;

  const configuredFuelNo = normalizeItemCode(state.fuelData?.itemNumber);
  const subNorm = explicitSubinv ? normSubinv(explicitSubinv) : '';

  const isFuel =
    subNorm === 'FUEL' ||
    (configuredFuelNo !== '' && configuredFuelNo === key) ||
    isFuelOrSolarItem({
      subinv: explicitSubinv,
      itemNumber: key,
      description: part?.description || prgr?.description,
      commodity: part?.commodity,
      inventoryCatalogue: part?.inventoryCatalogue,
      materialCategoryDesc: part?.materialCategoryDesc,
      materialCategory: part?.materialCategory,
      catalogue: part?.catalogue,
    });

  const isAdBlue = isAdBlueItem({
    itemNumber: key,
    description: part?.description || prgr?.description,
    commodity: part?.commodity,
    catalogue: part?.catalogue,
    materialCategoryDesc: part?.materialCategoryDesc,
  });

  const isGst01 =
    !isFuel &&
    !isAdBlue &&
    (subNorm === 'GST01' ||
      Boolean(lubeSku) ||
      Boolean(part && (isPartGst01(part, state) || isLubricantOrOilItem(part))));

  if (!part && !prgr && !lubeSku && !isFuel) {
    return null;
  }

  const unitValue =
    (prgr && Number(prgr.unitCost) > 0 ? Number(prgr.unitCost) : 0) ||
    (part && Number(part.unitValue) > 0 ? Number(part.unitValue) : 0) ||
    (lubeSku && Number(lubeSku.lastPoPrice) > 0 ? Number(lubeSku.lastPoPrice) : 0) ||
    (isFuel ? Number(state.fuelData?.poPricePerLiter) || 0 : 0);

  const description =
    part?.description ||
    prgr?.description ||
    lubeSku?.description ||
    (isFuel ? 'SOLAR / HSD FUEL OIL (BBM SITE GAG)' : key);

  const uom =
    part?.uom ||
    prgr?.uom ||
    lubeSku?.uom ||
    (isFuel ? 'LITER' : 'Ea');

  const source: ResolvedItemRef['source'] = part
    ? 'MASTER'
    : prgr
      ? 'PRGR'
      : lubeSku
        ? 'LUBE'
        : 'FUEL';

  return {
    itemNumber: part?.itemNumber || prgr?.itemNumber || lubeSku?.itemNumber || key,
    description,
    uom,
    unitValue,
    domain: isFuel ? 'FUEL' : isGst01 ? 'GST01' : 'SPAREPART',
    isActiveInMaster: part ? part.isActive !== false : true,
    source,
    matchedPart: part,
    matchedPrgr: prgr,
    matchedLubeSku: lubeSku,
  };
}

export function suggestSubinvForItem(
  state: AppState,
  rawItemNumber: string,
  currentSubinv?: string
): string {
  const ref = resolveItemReference(state, rawItemNumber);
  if (!ref) {
    if (isFuelOrSolarItem({ itemNumber: rawItemNumber })) return 'FUEL';
    return currentSubinv || 'HUBWH';
  }
  if (ref.domain === 'FUEL') return 'FUEL';
  if (ref.domain === 'GST01') return 'GST01';
  if (
    ref.matchedPart &&
    (Number(ref.matchedPart.oracleBacklogSoh) || 0) > 0 &&
    (Number(ref.matchedPart.oracleSoh) || 0) <= 0
  ) {
    return 'BACKLOG';
  }
  return currentSubinv && currentSubinv !== 'UNKNOWN' ? currentSubinv : 'HUBWH';
}

function isFuelTransaction(
  itemNumber: string,
  subinv: string,
  description: string,
  tankCode: string | undefined,
  state: AppState
): boolean {
  if (normSubinv(subinv) === 'FUEL') return true;
  if (tankCode && /^G[CF]T\d+/i.test(tankCode.trim())) return true;
  const fuelNo = normalizeItemCode(state.fuelData?.itemNumber);
  if (fuelNo && normalizeItemCode(itemNumber) === fuelNo) return true;
  return isFuelOrSolarItem({
    subinv,
    tankCode,
    itemNumber,
    description,
  });
}

function isLubeTransaction(
  itemNumber: string,
  subinv: string,
  description: string,
  state: AppState
): boolean {
  const k = normalizeItemCode(itemNumber);
  const part = findMasterPartAny(state.masterParts, k);
  if (
    isAdBlueItem({
      itemNumber,
      description: description || part?.description,
      commodity: part?.commodity,
      catalogue: part?.catalogue,
      materialCategoryDesc: part?.materialCategoryDesc,
    })
  ) {
    return false;
  }
  if (normSubinv(subinv) === 'GST01') return true;
  if (k && state.lubricantData?.skus.some((s) => normalizeItemCode(s.itemNumber) === k)) {
    return true;
  }
  if (part && (isPartGst01(part, state) || isLubricantOrOilItem(part))) return true;
  return isLubricantOrOilItem({
    subinv,
    itemNumber,
    description,
    commodity: part?.commodity,
    catalogue: part?.catalogue,
    materialCategoryDesc: part?.materialCategoryDesc,
  });
}

export function computePartLubeOracleSoh(p?: PartMaster | null): number {
  if (!p || isAdBlueItem(p) || isFuelOrSolarItem(p)) return 0;
  const gst = Number(p.oracleGst01Soh) || 0;
  const hub = isLubricantOrOilItem(p) ? Number(p.oracleSoh) || 0 : 0;
  const oracleSum = gst + hub;
  if (oracleSum > 0) return oracleSum;
  return (Number(p.startGst01) || 0) + (isLubricantOrOilItem(p) ? Number(p.startHubwh) || 0 : 0);
}

function ensureFuelDataWithTanks(raw?: FuelModuleState): FuelModuleState {
  const base: FuelModuleState = raw
    ? {
        ...DEFAULT_FUEL_STATE,
        ...raw,
        tanks: Array.isArray(raw.tanks) ? [...raw.tanks] : [],
        refueling: Array.isArray(raw.refueling) ? [...raw.refueling] : [],
        receives: Array.isArray(raw.receives) ? [...raw.receives] : [],
        ratioEntries: Array.isArray(raw.ratioEntries) ? [...raw.ratioEntries] : [],
        requestPlan: Array.isArray(raw.requestPlan) ? [...raw.requestPlan] : [],
        sitePerformance: Array.isArray(raw.sitePerformance) && raw.sitePerformance.length
          ? [...raw.sitePerformance]
          : [...DEFAULT_FUEL_STATE.sitePerformance],
        masterAssets: Array.isArray(raw.masterAssets) ? [...raw.masterAssets] : [],
      }
    : {
        ...DEFAULT_FUEL_STATE,
        tanks: buildStandardGagTanks(),
      };
  if (base.tanks.length === 0) {
    base.tanks = buildStandardGagTanks();
  }
  return base;
}

function ensureLubeData(raw?: LubricantModuleState): LubricantModuleState {
  if (!raw) {
    return {
      ...DEFAULT_LUBE_STATE,
      skus: [],
      transactions: [],
    };
  }
  return {
    ...DEFAULT_LUBE_STATE,
    ...raw,
    skus: Array.isArray(raw.skus) ? [...raw.skus] : [],
    transactions: Array.isArray(raw.transactions) ? [...raw.transactions] : [],
    forecast2027: Array.isArray(raw.forecast2027) && raw.forecast2027.length
      ? [...raw.forecast2027]
      : [...DEFAULT_LUBE_STATE.forecast2027],
  };
}

function ensureLubeSkuExists(
  lube: LubricantModuleState,
  itemNumber: string,
  description: string,
  unitPrice: number,
  part?: PartMaster | null,
  supplier?: string
): { lube: LubricantModuleState; sku: LubeSkuItem } {
  const key = normalizeItemCode(itemNumber);
  const existingIdx = lube.skus.findIndex(
    (s) => normalizeItemCode(s.itemNumber) === key
  );
  if (existingIdx >= 0) {
    const cur = lube.skus[existingIdx];
    const nextOracleSoh = part ? computePartLubeOracleSoh(part) : cur.oracleSohQty;
    const nextSku: LubeSkuItem = {
      ...cur,
      itemNumber: key,
      description: cur.description || description || part?.description || key,
      lastPoPrice: unitPrice > 0 ? unitPrice : cur.lastPoPrice || part?.unitValue || 0,
      supplier: cur.supplier || supplier || '',
      oracleSohQty: nextOracleSoh,
    };
    const nextSkus = lube.skus.map((s, idx) => (idx === existingIdx ? nextSku : s));
    return { lube: { ...lube, skus: nextSkus }, sku: nextSku };
  }

  const desc = description || part?.description || key;
  const initialSoh = computePartLubeOracleSoh(part);
  const created: LubeSkuItem = {
    id: `LUBE-SYNC-${key}`,
    itemNumber: key,
    category: inferLubeCategory(desc),
    brand: inferLubeBrand(desc),
    description: desc,
    ownership: 'STOCK',
    uom: part?.uom || 'DRUM',
    openingDrum: initialSoh,
    minDrum: 0,
    maxDrum: 0,
    planMonthlyDrum: 0,
    avgMonthlyDrum: 0,
    ltMonths: 1.0,
    ssMonths: 1.0,
    coMonths: 1.0,
    lastPoPrice: unitPrice > 0 ? unitPrice : Number(part?.unitValue) || 0,
    supplier: supplier || '',
    onOrderDrum: 0,
    oracleSohQty: part ? initialSoh : undefined,
    remarks: 'Auto-sync dari Item Master / Transaksi',
  };
  return {
    lube: { ...lube, skus: [created, ...lube.skus] },
    sku: created,
  };
}

function adjustTankDelta(
  tanks: FuelModuleState['tanks'],
  prevTankCode: string | undefined,
  prevEffectiveQty: number,
  nextTankCode: string,
  nextEffectiveQty: number
) {
  const prevNorm = prevTankCode ? normalizeTankCode(prevTankCode) : '';
  const nextNorm = normalizeTankCode(nextTankCode);

  const hasTarget = tanks.some((t) => normalizeTankCode(t.tankCode) === nextNorm);
  const working = hasTarget
    ? tanks.map((t) => ({ ...t }))
    : [
        ...tanks.map((t) => ({ ...t })),
        {
          tankCode: nextNorm,
          tankName: `Storage Tank ${nextNorm}`,
          location: 'FUEL STATION GAG',
          capacityL: 0,
          sohL: 0,
          deadStockL: 0,
          status: 'ACTIVE' as const,
        },
      ];

  for (let i = 0; i < working.length; i++) {
    const code = normalizeTankCode(working[i].tankCode);
    let soh = Number(working[i].sohL) || 0;
    if (prevNorm && code === prevNorm) {
      soh -= prevEffectiveQty;
    }
    if (code === nextNorm) {
      soh += nextEffectiveQty;
    }
    working[i].sohL = Math.max(0, Math.round(soh * 100) / 100);
  }
  return working;
}

/**
 * Syncs a Main GR transaction (Create, Edit, or Void) into Lubricant GST01 or Fuel Module.
 * Uses deterministic ID `LINK-${tx.id}` so repeated edits/imports NEVER create duplicates.
 */
export function syncGRTransactionToState(
  state: AppState,
  tx: GRTransaction
): {
  nextState: AppState;
  lubeChanged: boolean;
  fuelChanged: boolean;
} {
  if (tx.id.startsWith('LINK-')) {
    return { nextState: state, lubeChanged: false, fuelChanged: false };
  }

  const key = normalizeItemCode(tx.itemNumber);
  const linkedId = `LINK-${tx.id}`;

  if (isFuelTransaction(key, tx.subinv, tx.description, tx.tankCode, state)) {
    const fuel = ensureFuelDataWithTanks(state.fuelData);
    const existingIdx = fuel.receives.findIndex((r) => r.id === linkedId);
    const existing = existingIdx >= 0 ? fuel.receives[existingIdx] : undefined;

    const targetTank = normalizeTankCode(
      tx.tankCode || tx.workOrderNo || existing?.storageReceive || 'GCT01'
    );
    const prevTank = existing?.storageReceive;
    const prevEffQty =
      existing && existing.status !== 'VOID' ? Number(existing.unloadingQtyL) || 0 : 0;
    const newEffQty = tx.status === 'VOID' ? 0 : Math.max(0, Number(tx.qty) || 0);

    const qty = Math.max(0, Number(tx.qty) || 0);
    const totalValue = Number(tx.price) || 0;
    const unitPrice =
      qty > 0 && totalValue > 0
        ? Math.round((totalValue / qty) * 100) / 100
        : fuel.poPricePerLiter || 0;
    const computedTotal = totalValue > 0 ? totalValue : qty * unitPrice;

    const fuelRec: FuelReceiveTx = {
      id: linkedId,
      month: (tx.date || fuel.reportMonth).slice(0, 7),
      date: tx.date,
      startTotalisator: existing?.startTotalisator ?? 0,
      endTotalisator: existing ? existing.startTotalisator + qty : qty,
      unloadingQtyL: qty,
      poNumber: tx.poNumber,
      poPrice: unitPrice,
      totalValue: computedTotal,
      transporter: tx.transportasi || existing?.transporter || '-',
      shipId: tx.suratJalan || existing?.shipId || '-',
      captain: existing?.captain || '-',
      storageReceive: targetTank,
      fuelman: tx.prosesBy,
      remarks: `Sync GR (${tx.poNumber || tx.suratJalan})`,
      status: tx.status === 'VOID' ? 'VOID' : 'ACTIVE',
    };

    const nextReceives =
      existingIdx >= 0
        ? fuel.receives.map((r, i) => (i === existingIdx ? fuelRec : r))
        : [fuelRec, ...fuel.receives];

    const nextTanks = adjustTankDelta(fuel.tanks, prevTank, prevEffQty, targetTank, newEffQty);

    const nextFuel: FuelModuleState = {
      ...fuel,
      itemNumber: fuel.itemNumber || key,
      reportMonth: (tx.date || fuel.reportMonth).slice(0, 7),
      poPricePerLiter: unitPrice > 0 && tx.status !== 'VOID' ? unitPrice : fuel.poPricePerLiter,
      tanks: nextTanks,
      receives: nextReceives,
    };

    return {
      nextState: { ...state, fuelData: nextFuel },
      lubeChanged: false,
      fuelChanged: true,
    };
  }

  if (isLubeTransaction(key, tx.subinv, tx.description, state)) {
    const baseLube = ensureLubeData(state.lubricantData);
    const part = findMasterPartAny(state.masterParts, key);
    const qty = Math.max(0, Number(tx.qty) || 0);
    const totalVal = Number(tx.price) || 0;
    const unitPrice = qty > 0 && totalVal > 0 ? Math.round(totalVal / qty) : part?.unitValue || 0;

    const { lube, sku } = ensureLubeSkuExists(
      baseLube,
      key,
      tx.description,
      unitPrice,
      part,
      tx.supplier
    );

    const lubTx: LubeTransaction = {
      id: linkedId,
      type: 'IN',
      date: tx.date,
      period: (tx.date || lube.reportPeriod).slice(0, 7),
      itemNumber: key,
      category: sku.category,
      brand: sku.brand,
      description: sku.description || tx.description,
      ownership: sku.ownership,
      qtyDrum: qty,
      unitPrice: unitPrice || sku.lastPoPrice,
      totalValue: totalVal > 0 ? totalVal : qty * (unitPrice || sku.lastPoPrice),
      supplier: tx.supplier || sku.supplier || '',
      doNumber: tx.suratJalan,
      sroNumber: tx.msrNumber,
      prNumber: tx.prNumber,
      poNumber: tx.poNumber,
      recNumber: tx.receiptNumber,
      department: tx.dept,
      equipment: tx.equipment,
      pic: tx.prosesBy,
      remarks: `Sync GR (${tx.poNumber || tx.suratJalan})`,
      status: tx.status === 'VOID' ? 'VOID' : 'ACTIVE',
    };

    const existingIdx = lube.transactions.findIndex((t) => t.id === linkedId);
    const nextTransactions =
      existingIdx >= 0
        ? lube.transactions.map((t, i) => (i === existingIdx ? lubTx : t))
        : [lubTx, ...lube.transactions];

    return {
      nextState: {
        ...state,
        lubricantData: {
          ...lube,
          transactions: nextTransactions,
        },
      },
      lubeChanged: true,
      fuelChanged: false,
    };
  }

  return { nextState: state, lubeChanged: false, fuelChanged: false };
}

/**
 * Syncs a Main GI transaction (Create, Edit, or Void) into Lubricant GST01 or Fuel Module.
 */
export function syncGITransactionToState(
  state: AppState,
  tx: GITransaction
): {
  nextState: AppState;
  lubeChanged: boolean;
  fuelChanged: boolean;
} {
  if (tx.id.startsWith('LINK-')) {
    return { nextState: state, lubeChanged: false, fuelChanged: false };
  }

  const key = normalizeItemCode(tx.itemNumber);
  const linkedId = `LINK-${tx.id}`;

  if (isFuelTransaction(key, tx.subinv, tx.description, tx.tankCode, state)) {
    const fuel = ensureFuelDataWithTanks(state.fuelData);
    const existingIdx = fuel.refueling.findIndex((r) => r.id === linkedId);
    const existing = existingIdx >= 0 ? fuel.refueling[existingIdx] : undefined;

    const eqRaw = normalizeItemCode(tx.equipNumber || tx.equipCode);
    const assetMatch = fuel.masterAssets.find(
      (a) =>
        normalizeItemCode(a.eqNumber) === eqRaw ||
        normalizeItemCode(a.eqNumberProd) === eqRaw ||
        normalizeItemCode(a.eqId) === eqRaw
    );
    const equipMatch = state.masterEquip.find(
      (eq) =>
        normalizeItemCode(eq.unitNo) === eqRaw ||
        normalizeItemCode(eq.code) === eqRaw ||
        normalizeItemCode(eq.newEqNo) === eqRaw
    );

    const targetTank = normalizeTankCode(
      resolveRefuelingTankCode(tx.tankCode || existing?.storageLocation, existing?.ftsNumber)
    );
    const prevTank = existing ? resolveRefuelingTankCode(existing.storageLocation, existing.ftsNumber) : undefined;
    const prevEffQty =
      existing && existing.status !== 'VOID' ? Number(existing.qtyL) || 0 : 0;
    const newEffQty = tx.status === 'VOID' ? 0 : Math.max(0, Number(tx.qty) || 0);

    const oprCategory: FuelOprCategory =
      assetMatch?.oprCategory ||
      normalizeOprCategory(tx.dept === 'PROD' ? 'MINING' : tx.dept);

    const refTx: FuelRefuelingTx = {
      id: linkedId,
      transactionId: existing?.transactionId || tx.docNumber || linkedId,
      mobileId: existing?.mobileId,
      shiftDate: tx.date,
      actualDate: existing?.actualDate || tx.date,
      shift: String(tx.shift || '').toUpperCase().includes('NIGHT') ? 'II' : 'I',
      oprCategory,
      equipmentNo: eqRaw || 'GENERAL',
      oracleEqNo: equipMatch?.oracleNumber,
      eqCategory: assetMatch?.eqCategory || equipMatch?.model || 'GENERAL',
      modelCode: assetMatch?.code || assetMatch?.model || equipMatch?.code || '',
      actualTime: existing?.actualTime,
      transactionDateTime: existing?.transactionDateTime || tx.date,
      startTotalisator: existing?.startTotalisator ?? 0,
      endTotalisator: existing
        ? existing.startTotalisator + Math.max(0, Number(tx.qty) || 0)
        : Math.max(0, Number(tx.qty) || 0),
      qtyL: Math.max(0, Number(tx.qty) || 0),
      lastHmKm: existing?.lastHmKm,
      hmKmUnit: existing?.hmKmUnit,
      operatorId: tx.employeeId && tx.employeeId !== '-' ? tx.employeeId : tx.employeeName || existing?.operatorId,
      fuelmanName: tx.prosesBy || existing?.fuelmanName,
      fuelmanId: existing?.fuelmanId,
      storageLocation: targetTank,
      startSounding: existing?.startSounding,
      endSounding: existing?.endSounding,
      foremanName: existing?.foremanName,
      foremanId: existing?.foremanId,
      remarks: tx.remarks || `Sync GI (${tx.docNumber})`,
      orgCode: existing?.orgCode || 'GAG',
      ftsNumber: existing?.ftsNumber || (targetTank.startsWith('GFT') ? targetTank : undefined),
      projectLocation: existing?.projectLocation || 'SITE GAG',
      status: tx.status === 'VOID' ? 'VOID' : 'ACTIVE',
    };

    const nextRefueling =
      existingIdx >= 0
        ? fuel.refueling.map((r, i) => (i === existingIdx ? refTx : r))
        : [refTx, ...fuel.refueling];

    // Subtract outgoing refueling from tank (prevEffQty added back if edited/voided)
    const nextTanks = adjustTankDelta(fuel.tanks, prevTank, -prevEffQty, targetTank, -newEffQty);

    const nextFuel: FuelModuleState = {
      ...fuel,
      itemNumber: fuel.itemNumber || key,
      tanks: nextTanks,
      refueling: nextRefueling,
    };

    return {
      nextState: { ...state, fuelData: nextFuel },
      lubeChanged: false,
      fuelChanged: true,
    };
  }

  if (isLubeTransaction(key, tx.subinv, tx.description, state)) {
    const baseLube = ensureLubeData(state.lubricantData);
    const part = findMasterPartAny(state.masterParts, key);
    const qty = Math.max(0, Number(tx.qty) || 0);
    const { lube, sku } = ensureLubeSkuExists(
      baseLube,
      key,
      tx.description,
      part?.unitValue || 0,
      part
    );

    const unitPrice = sku.lastPoPrice || part?.unitValue || 0;
    const lubTx: LubeTransaction = {
      id: linkedId,
      type: 'OUT',
      date: tx.date,
      period: (tx.date || lube.reportPeriod).slice(0, 7),
      itemNumber: key,
      category: sku.category,
      brand: sku.brand,
      description: sku.description || tx.description,
      ownership: sku.ownership,
      qtyDrum: qty,
      unitPrice,
      totalValue: qty * unitPrice,
      sroNumber: tx.docNumber,
      department: tx.dept,
      equipment: tx.equipNumber || tx.equipCode,
      pic: tx.employeeName ? `${tx.prosesBy} -> ${tx.employeeName}` : tx.prosesBy,
      remarks: tx.remarks || `Sync GI (${tx.docNumber})`,
      status: tx.status === 'VOID' ? 'VOID' : 'ACTIVE',
    };

    const existingIdx = lube.transactions.findIndex((t) => t.id === linkedId);
    const nextTransactions =
      existingIdx >= 0
        ? lube.transactions.map((t, i) => (i === existingIdx ? lubTx : t))
        : [lubTx, ...lube.transactions];

    return {
      nextState: {
        ...state,
        lubricantData: {
          ...lube,
          transactions: nextTransactions,
        },
      },
      lubeChanged: true,
      fuelChanged: false,
    };
  }

  return { nextState: state, lubeChanged: false, fuelChanged: false };
}

/**
 * Reconciles Item Master, PR-GR, Lubricant GST01, and Fuel Solar cleanly by normalized itemNumber.
 * Deduplicates entries and enriches prices, descriptions, suppliers, and On-Order Qty without overwriting user totals.
 */
export function reconcileAllModulesByItemNumber(state: AppState): AppState {
  const partMap = new Map<string, PartMaster>();
  for (let i = 0; i < state.masterParts.length; i++) {
    const p = state.masterParts[i];
    const k = normalizeItemCode(p.itemNumber);
    if (k && !partMap.has(k)) {
      partMap.set(k, p);
    }
  }

  // Index PR-GR open qty & latest unit cost/supplier per itemNumber
  const openQtyByItem = new Map<string, number>();
  const latestPrgrByItem = new Map<string, PRGRItem>();
  const grByPoItem = new Map<string, number>();
  for (let i = 0; i < state.grTransactions.length; i++) {
    const g = state.grTransactions[i];
    if (g.status === 'VOID') continue;
    const pk = `${normalizeItemCode(g.poNumber)}::${normalizeItemCode(g.itemNumber)}`;
    grByPoItem.set(pk, (grByPoItem.get(pk) || 0) + (Number(g.qty) || 0));
  }
  for (let i = 0; i < state.prgrList.length; i++) {
    const r = state.prgrList[i];
    const ik = normalizeItemCode(r.itemNumber);
    if (!ik) continue;
    const received = Math.max(
      grByPoItem.get(`${normalizeItemCode(r.poNumber)}::${ik}`) || 0,
      Number(r.receivedQtyExcel) || 0
    );
    const open = computePrgrRealQtyOpen(r, received);
    if (open > 0) {
      openQtyByItem.set(ik, (openQtyByItem.get(ik) || 0) + open);
    }
    const existing = latestPrgrByItem.get(ik);
    if (!existing || (Number(r.unitCost) || 0) > 0) {
      latestPrgrByItem.set(ik, r);
    }
  }

  // 1. Lubricant (GST01 + HUBWH bulk lubricants, strictly excluding AdBlue 1720000Z7JL200)
  let nextLube = state.lubricantData;
  const hasLubeParts = state.masterParts.some(
    (p) =>
      !isAdBlueItem(p) &&
      !isFuelOrSolarItem(p) &&
      (isPartGst01(p, state) || isLubricantOrOilItem(p))
  );
  if (nextLube || hasLubeParts) {
    const lube = ensureLubeData(nextLube);
    const skuMap = new Map<string, LubeSkuItem>();
    const hasActiveLubeTx = lube.transactions.some(
      (t) =>
        t.status !== 'VOID' &&
        !isAdBlueItem({ itemNumber: t.itemNumber, description: t.description })
    );

    // Deduplicate existing SKUs cleanly by itemNumber::ownership and purge AdBlue
    for (let i = 0; i < lube.skus.length; i++) {
      const s = lube.skus[i];
      const itemKey = normalizeItemCode(s.itemNumber);
      if (!itemKey) continue;
      if (isAdBlueItem({ itemNumber: itemKey, description: s.description })) continue;
      const dedupeKey = `${itemKey}::${s.ownership}`;
      const part = partMap.get(itemKey);
      const prgr = latestPrgrByItem.get(itemKey);
      const prgrOpen = openQtyByItem.get(itemKey);
      const partSoh = part ? computePartLubeOracleSoh(part) : s.oracleSohQty;
      const shouldAutoRefreshOpening =
        part !== undefined &&
        partSoh !== undefined &&
        (s.id.startsWith('LUBE-SYNC-') || (!hasActiveLubeTx && !lube.lastImportFile));

      const enriched: LubeSkuItem = {
        ...s,
        itemNumber: itemKey,
        category: s.category || inferLubeCategory(part?.description || s.description || ''),
        brand: s.brand || inferLubeBrand(part?.description || s.description || ''),
        description: s.description || part?.description || s.category,
        openingDrum: shouldAutoRefreshOpening ? partSoh : s.openingDrum,
        lastPoPrice:
          Number(s.lastPoPrice) > 0
            ? Number(s.lastPoPrice)
            : Number(prgr?.unitCost) > 0
              ? Number(prgr!.unitCost)
              : Number(part?.unitValue) || 0,
        supplier: s.supplier || prgr?.supplier || '',
        onOrderDrum: prgrOpen !== undefined && prgrOpen > 0 ? prgrOpen : s.onOrderDrum || 0,
        oracleSohQty: partSoh,
      };

      const prev = skuMap.get(dedupeKey);
      if (prev) {
        skuMap.set(dedupeKey, {
          ...prev,
          openingDrum: prev.openingDrum || enriched.openingDrum,
          minDrum: Math.max(prev.minDrum, enriched.minDrum),
          maxDrum: Math.max(prev.maxDrum, enriched.maxDrum),
          planMonthlyDrum: Math.max(prev.planMonthlyDrum, enriched.planMonthlyDrum),
          lastPoPrice: enriched.lastPoPrice || prev.lastPoPrice,
          supplier: prev.supplier || enriched.supplier,
          onOrderDrum: Math.max(prev.onOrderDrum || 0, enriched.onOrderDrum || 0),
          oracleSohQty: enriched.oracleSohQty ?? prev.oracleSohQty,
        });
      } else {
        skuMap.set(dedupeKey, enriched);
      }
    }

    // Auto-add missing Lubricant items from masterParts (GST01 + HUBWH bulk lubricants, excl. AdBlue & Fuel)
    for (let i = 0; i < state.masterParts.length; i++) {
      const p = state.masterParts[i];
      if (isAdBlueItem(p) || isFuelOrSolarItem(p)) continue;
      if (!isPartGst01(p, state) && !isLubricantOrOilItem(p)) continue;
      const itemKey = normalizeItemCode(p.itemNumber);
      if (!itemKey) continue;
      const hasAnyOwnership =
        skuMap.has(`${itemKey}::STOCK`) || skuMap.has(`${itemKey}::CSG`);
      if (!hasAnyOwnership) {
        const prgr = latestPrgrByItem.get(itemKey);
        const lubeQty = computePartLubeOracleSoh(p);
        skuMap.set(`${itemKey}::STOCK`, {
          id: `LUBE-SYNC-${itemKey}`,
          itemNumber: itemKey,
          category: inferLubeCategory(p.description),
          brand: inferLubeBrand(p.description),
          description: p.description || itemKey,
          ownership: 'STOCK',
          uom: p.uom || 'DRUM',
          openingDrum: lubeQty,
          minDrum: 0,
          maxDrum: 0,
          planMonthlyDrum: 0,
          avgMonthlyDrum: 0,
          ltMonths: 1.0,
          ssMonths: 1.0,
          coMonths: 1.0,
          lastPoPrice: Number(prgr?.unitCost) || Number(p.unitValue) || 0,
          supplier: prgr?.supplier || '',
          onOrderDrum: openQtyByItem.get(itemKey) || 0,
          oracleSohQty: lubeQty,
          remarks: 'Auto-sync dari SOH Oracle (HUBWH/GST01)',
        });
      }
    }

    // Deduplicate Lube transactions by ID and purge AdBlue transactions
    const seenTx = new Set<string>();
    const dedupedTx: LubeTransaction[] = [];
    for (let i = 0; i < lube.transactions.length; i++) {
      const t = lube.transactions[i];
      if (!t.id || seenTx.has(t.id)) continue;
      if (isAdBlueItem({ itemNumber: t.itemNumber, description: t.description })) continue;
      seenTx.add(t.id);
      dedupedTx.push(t);
    }

    nextLube = {
      ...lube,
      skus: Array.from(skuMap.values()),
      transactions: dedupedTx,
    };
  }

  // 2. Fuel reconciliation
  let nextFuel = state.fuelData;
  const masterFuelPart = state.masterParts.find((p) => isFuelOrSolarItem(p));
  const prgrFuelRow = state.prgrList.find((r) => isFuelOrSolarItem(r));
  if (nextFuel || masterFuelPart) {
    const fuel = ensureFuelDataWithTanks(nextFuel);
    const resolvedFuelItemNo =
      normalizeItemCode(fuel.itemNumber) ||
      normalizeItemCode(masterFuelPart?.itemNumber) ||
      normalizeItemCode(prgrFuelRow?.itemNumber) ||
      undefined;
    const fuelMaster = resolvedFuelItemNo ? partMap.get(resolvedFuelItemNo) : masterFuelPart;
    const fuelPrgr = resolvedFuelItemNo ? latestPrgrByItem.get(resolvedFuelItemNo) : prgrFuelRow;

    const seenRef = new Set<string>();
    const assetLookup = new Map(
      fuel.masterAssets.map((a) => [normalizeItemCode(a.eqNumber), a])
    );
    const equipLookup = new Map(
      state.masterEquip.map((eq) => [normalizeItemCode(eq.unitNo || eq.code), eq])
    );
    const empById = new Map<string, typeof state.masterEmployees[number]>();
    const empByName = new Map<string, typeof state.masterEmployees[number]>();
    state.masterEmployees.forEach((emp) => {
      if (emp.smaId) empById.set(emp.smaId.trim().toUpperCase(), emp);
      if (emp.smagId) empById.set(emp.smagId.trim().toUpperCase(), emp);
      if (emp.name) empByName.set(emp.name.trim().toUpperCase(), emp);
    });

    const dedupedRef = fuel.refueling
      .filter((r) => {
        if (!r.id || seenRef.has(r.id)) return false;
        seenRef.add(r.id);
        return true;
      })
      .map((r) => {
        const unitKey = normalizeItemCode(r.equipmentNo);
        const asset = assetLookup.get(unitKey);
        const eqMatch = equipLookup.get(unitKey);
        const fuelmanEmp =
          (r.fuelmanId ? empById.get(r.fuelmanId.trim().toUpperCase()) : undefined) ||
          (r.fuelmanName ? empByName.get(r.fuelmanName.trim().toUpperCase()) : undefined);
        const foremanEmp =
          (r.foremanId ? empById.get(r.foremanId.trim().toUpperCase()) : undefined) ||
          (r.foremanName ? empByName.get(r.foremanName.trim().toUpperCase()) : undefined);
        return {
          ...r,
          transactionId: r.transactionId || r.id,
          actualDate: r.actualDate || r.shiftDate,
          oprCategory: asset?.oprCategory || r.oprCategory,
          eqCategory: r.eqCategory || asset?.eqCategory || eqMatch?.model || '',
          modelCode: r.modelCode || asset?.code || asset?.model || eqMatch?.code || '',
          oracleEqNo: r.oracleEqNo || eqMatch?.oracleNumber,
          fuelmanName: r.fuelmanName || fuelmanEmp?.name,
          fuelmanId: r.fuelmanId || fuelmanEmp?.smaId || fuelmanEmp?.smagId,
          foremanName: r.foremanName || foremanEmp?.name,
          foremanId: r.foremanId || foremanEmp?.smaId || foremanEmp?.smagId,
          orgCode: r.orgCode || 'GAG',
          projectLocation: r.projectLocation || 'SITE GAG',
        };
      });
    const seenRec = new Set<string>();
    const dedupedRec = fuel.receives.filter((r) => {
      if (!r.id || seenRec.has(r.id)) return false;
      seenRec.add(r.id);
      return true;
    });

    const masterUnitPrice =
      Number(fuelPrgr?.unitCost) || Number(fuelMaster?.unitValue) || 0;

    nextFuel = {
      ...fuel,
      itemNumber: resolvedFuelItemNo,
      poPricePerLiter:
        fuel.poPricePerLiter > 0 ? fuel.poPricePerLiter : masterUnitPrice || 23760,
      refueling: dedupedRef,
      receives: dedupedRec,
    };
  }

  return {
    ...state,
    lubricantData: nextLube,
    fuelData: nextFuel,
  };
}

/**
 * Helper to create a deterministic GR/GI mirror transaction when user records Receive/Refueling inside Fuel tab
 * or IN/OUT inside Lubricant tab (non-LINK entries only, preventing loops/duplication).
 */
export function buildLinkedMainGRFromFuel(
  rec: FuelReceiveTx,
  fuelItemNumber: string | undefined,
  actorName: string
): GRTransaction {
  return {
    id: `LINK-${rec.id}`,
    date: rec.date,
    subinv: 'FUEL',
    tankCode: normalizeTankCode(rec.storageReceive),
    linkedSourceId: rec.id,
    suratJalan: rec.shipId || rec.transporter || '-',
    poNumber: rec.poNumber || 'FUEL-PO',
    msrNumber: '-',
    prNumber: '-',
    itemNumber: normalizeItemCode(fuelItemNumber) || 'SOLAR-HSD',
    description: 'SOLAR / HSD FUEL OIL (BBM SITE GAG)',
    qty: Number(rec.unloadingQtyL) || 0,
    uom: 'LITER',
    price: Number(rec.totalValue) || 0,
    dept: 'LGTC',
    transportasi: rec.transporter || 'VESSEL / KAPAL',
    prosesBy: rec.fuelman || actorName,
    status: rec.status === 'VOID' ? 'VOID' : 'ACTIVE',
    createdEpoch: Date.now(),
  };
}

export function buildLinkedMainGIFromFuel(
  refTx: FuelRefuelingTx,
  fuelItemNumber: string | undefined,
  state: AppState,
  actorName: string
): GITransaction {
  const iso = refTx.shiftDate || state.sohSyncDate;
  const mIdx = Math.max(0, Math.min(11, (parseInt(iso.slice(5, 7), 10) || 12) - 1));
  const resolvedTank = normalizeTankCode(resolveRefuelingTankCode(refTx.storageLocation, refTx.ftsNumber));
  const opKey = String(refTx.operatorId || '').trim().toUpperCase();
  const opEmp = state.masterEmployees.find(
    (e) => e.smaId.toUpperCase() === opKey || e.smagId.toUpperCase() === opKey || e.name.toUpperCase() === opKey
  );
  return {
    id: `LINK-${refTx.id}`,
    date: iso,
    month: MONTHS[mIdx] || 'DEC',
    shift: refTx.shift === 'II' ? 'NIGHT SHIFT' : 'DAY SHIFT',
    subinv: 'FUEL',
    tankCode: resolvedTank,
    linkedSourceId: refTx.id,
    docNumber: refTx.transactionId || `FUEL-${refTx.id.slice(-6)}`,
    dept: refTx.oprCategory === 'MINING' || refTx.oprCategory === 'HAULING' ? 'PROD' : 'MNTC',
    itemNumber: normalizeItemCode(fuelItemNumber) || 'SOLAR-HSD',
    description: 'SOLAR / HSD FUEL OIL (BBM SITE GAG)',
    qty: Number(refTx.qtyL) || 0,
    uom: 'LITER',
    equipCode: refTx.modelCode || refTx.equipmentNo,
    equipNumber: refTx.equipmentNo,
    employeeId: opEmp?.smaId || refTx.operatorId || '-',
    smagId: opEmp?.smagId || '-',
    employeeName: opEmp?.name || refTx.operatorId || refTx.fuelmanName || 'OPERATOR FUEL',
    prosesBy: refTx.fuelmanName || actorName,
    remarks: refTx.remarks || `Tangki ${resolvedTank}`,
    status: refTx.status === 'VOID' ? 'VOID' : 'ACTIVE',
    createdEpoch: Date.now(),
  };
}

export function buildLinkedMainTxFromLube(
  lubeTx: LubeTransaction,
  state: AppState,
  actorName: string
): { gr?: GRTransaction; gi?: GITransaction } {
  const itemNo = normalizeItemCode(lubeTx.itemNumber);
  const part = findMasterPartAny(state.masterParts, itemNo);
  const iso = lubeTx.date || state.sohSyncDate;
  if (lubeTx.type === 'IN') {
    return {
      gr: {
        id: `LINK-${lubeTx.id}`,
        date: iso,
        subinv: 'GST01',
        linkedSourceId: lubeTx.id,
        suratJalan: lubeTx.doNumber || '-',
        poNumber: lubeTx.poNumber || 'LUBE-PO',
        msrNumber: lubeTx.sroNumber || '-',
        prNumber: lubeTx.prNumber || '-',
        itemNumber: part?.itemNumber || itemNo,
        description: part?.description || lubeTx.description || lubeTx.category,
        qty: Number(lubeTx.qtyDrum) || 0,
        uom: part?.uom || 'DRUM',
        price: Number(lubeTx.totalValue) || 0,
        dept: lubeTx.department || 'MNTC',
        transportasi: 'KAPAL / LCT',
        prosesBy: lubeTx.pic || actorName,
        supplier: lubeTx.supplier,
        receiptNumber: lubeTx.recNumber,
        status: lubeTx.status === 'VOID' ? 'VOID' : 'ACTIVE',
        createdEpoch: Date.now(),
      },
    };
  }
  const mIdx = Math.max(0, Math.min(11, (parseInt(iso.slice(5, 7), 10) || 12) - 1));
  return {
    gi: {
      id: `LINK-${lubeTx.id}`,
      date: iso,
      month: MONTHS[mIdx] || 'DEC',
      shift: 'DAY SHIFT',
      subinv: 'GST01',
      linkedSourceId: lubeTx.id,
      docNumber: lubeTx.sroNumber || lubeTx.srpNumber || `LUBE-${lubeTx.id.slice(-6)}`,
      dept: lubeTx.department || 'MNTC',
      itemNumber: part?.itemNumber || itemNo,
      description: part?.description || lubeTx.description || lubeTx.category,
      qty: Number(lubeTx.qtyDrum) || 0,
      uom: part?.uom || 'DRUM',
      equipCode: lubeTx.equipment || 'GENERAL',
      equipNumber: lubeTx.equipment || 'GENERAL',
      employeeId: '-',
      smagId: '-',
      employeeName: lubeTx.pic || 'OPERATOR LUBE',
      prosesBy: lubeTx.pic || actorName,
      remarks: lubeTx.remarks,
      status: lubeTx.status === 'VOID' ? 'VOID' : 'ACTIVE',
      createdEpoch: Date.now(),
    },
  };
}
