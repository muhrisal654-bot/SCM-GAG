import * as XLSX from 'xlsx';
import type { LubeSkuItem, LubeTransaction, LubricantModuleState } from '../types/warehouse';
import { isAdBlueItem, parseAnyDateToIso } from '../data/defaults';
import {
  DEFAULT_LUBE_STATE,
  cleanExcelError,
  computeLubeAnalytics,
  inferLubeBrand,
  inferLubeCategory,
  normalizeOwnership,
  parseLubeNumber,
} from './lubricantEngine';

function findHeaderRow(matrix: unknown[][]): number {
  let bestIdx = 0;
  let bestScore = -1;
  const maxScan = Math.min(matrix.length, 20);
  for (let i = 0; i < maxScan; i++) {
    const row = matrix[i] || [];
    const filled = row.filter((c) => cleanExcelError(c) !== '');
    if (filled.length < 3) continue;
    const textCount = filled.filter((c) => Number.isNaN(Number(String(c).trim()))).length;
    const score = filled.length * 2 + textCount;
    if (score > bestScore) {
      bestScore = score;
      bestIdx = i;
    }
  }
  return bestIdx;
}

const MAX_EXCEL_FILE_BYTES = 30 * 1024 * 1024;
const FORBIDDEN_KEYS = new Set(['__PROTO__', 'CONSTRUCTOR', 'PROTOTYPE']);

function sheetToObjects(ws: XLSX.WorkSheet): Array<Record<string, unknown>> {
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  if (matrix.length < 2) return [];
  const hIdx = findHeaderRow(matrix);
  const headers = (matrix[hIdx] || []).map((h, i) => cleanExcelError(h).replace(/\s+/g, ' ') || `COL_${i}`);
  const out: Array<Record<string, unknown>> = [];
  for (let r = hIdx + 1; r < matrix.length; r++) {
    const raw = matrix[r] || [];
    const hasData = raw.some((c) => cleanExcelError(c) !== '');
    if (!hasData) continue;
    const obj: Record<string, unknown> = Object.create(null);
    headers.forEach((h, idx) => {
      const up = h.toUpperCase();
      if (!FORBIDDEN_KEYS.has(up)) obj[up] = raw[idx];
    });
    out.push(obj);
  }
  return out;
}

function pickVal(row: Record<string, unknown>, keys: string[]): string {
  for (const k of keys) {
    const up = k.toUpperCase();
    if (row[up] !== undefined) {
      const c = cleanExcelError(row[up]);
      if (c) return c;
    }
  }
  const rowKeys = Object.keys(row);
  for (const k of keys) {
    const up = k.toUpperCase();
    const partial = rowKeys.find((rk) => rk.includes(up));
    if (partial) {
      const c = cleanExcelError(row[partial]);
      if (c) return c;
    }
  }
  return '';
}

export async function importLubricantWorkbook(
  file: File,
  existing?: LubricantModuleState
): Promise<{ nextData: LubricantModuleState; summary: string }> {
  if (file.size > MAX_EXCEL_FILE_BYTES) {
    throw new Error('Ukuran file Excel melebihi batas aman 30 MB.');
  }
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellFormula: false, cellStyles: false, cellHTML: false });
  const base: LubricantModuleState = existing
    ? {
        ...existing,
        skus: [...(existing.skus || [])],
        transactions: [...(existing.transactions || [])],
        forecast2027: [...(existing.forecast2027 || DEFAULT_LUBE_STATE.forecast2027)],
        signatories: { ...(existing.signatories || DEFAULT_LUBE_STATE.signatories) },
      }
    : { ...DEFAULT_LUBE_STATE, skus: [], transactions: [] };

  const skuMap = new Map<string, LubeSkuItem>();
  let importedSkus = 0;
  let importedIn = 0;
  let importedOut = 0;
  const freshTx: LubeTransaction[] = [];

  const registerSku = (item: LubeSkuItem) => {
    const k = item.itemNumber.trim().toUpperCase();
    const prev = skuMap.get(k);
    if (prev) {
      skuMap.set(k, {
        ...prev,
        ...item,
        openingDrum: item.openingDrum || prev.openingDrum,
        minDrum: item.minDrum || prev.minDrum,
        maxDrum: item.maxDrum || prev.maxDrum,
        planMonthlyDrum: item.planMonthlyDrum || prev.planMonthlyDrum,
        avgMonthlyDrum: item.avgMonthlyDrum || prev.avgMonthlyDrum,
        lastPoPrice: item.lastPoPrice || prev.lastPoPrice,
        supplier: item.supplier || prev.supplier,
      });
    } else {
      skuMap.set(k, item);
    }
  };

  for (const sheetName of wb.SheetNames) {
    const sn = sheetName.toUpperCase();
    const rows = sheetToObjects(wb.Sheets[sheetName]);
    if (rows.length === 0) continue;

    // 1. SOH & READINESS or SRP sheet
    if (sn.includes('SOH') || sn.includes('READINESS') || (sn === 'SRP')) {
      rows.forEach((r, idx) => {
        const desc = pickVal(r, ['DESCRIPTION', 'ITEM DESC', 'PRODUCT', 'NAMA BARANG', 'SPEC']);
        const itemNo = pickVal(r, ['ITEM NUMBER', 'ITEM CODE', 'PART NUMBER', 'CODE', 'SKU']);
        const catRaw = pickVal(r, ['CATEGORY', 'KATEGORI', 'TYPE', 'GROUP']);
        if (!itemNo && !desc && !catRaw) return;
        if (isAdBlueItem({ itemNumber: itemNo, description: desc, catalogue: catRaw })) return;
        const category = catRaw || inferLubeCategory(desc);
        const brand = pickVal(r, ['BRAND', 'MERK', 'MEREK']) || inferLubeBrand(`${desc} ${catRaw}`);
        const ownership = normalizeOwnership(pickVal(r, ['OWNERSHIP', 'STATUS STOCK', 'STOCK/CSG', 'TYPE STOCK', 'CSG']));
        const opening = parseLubeNumber(pickVal(r, ['SOH (DRUM)', 'STOCK ON HAND (DRUM)', 'OPENING (DRUM)', 'SOH', 'OPENING', 'STOCK ON HAND', 'END STOCK', 'CLOSING']));
        const minDrum = parseLubeNumber(pickVal(r, ['MIN', 'MIN STOCK', 'MINIMUM']));
        const maxDrum = parseLubeNumber(pickVal(r, ['MAX', 'MAX STOCK', 'MAXIMUM']));
        const plan = parseLubeNumber(pickVal(r, ['PLAN', 'PLAN CONSUMPTION', 'PLAN REQUEST', 'FORECAST']));
        const avg = parseLubeNumber(pickVal(r, ['AVG', 'AVERAGE', 'AVG CONS', 'RATA']));
        const price = parseLubeNumber(pickVal(r, ['LAST PO PRICE', 'PRICE', 'UNIT PRICE', 'HARGA']));
        const lt = parseLubeNumber(pickVal(r, ['LT', 'LEAD TIME'])) || 1;
        const ss = parseLubeNumber(pickVal(r, ['SS', 'SAFETY STOCK'])) || 1;
        const co = parseLubeNumber(pickVal(r, ['CO', 'CYCLE ORDER'])) || 1;
        const onOrder = parseLubeNumber(pickVal(r, ['ON ORDER', 'PO OPEN', 'OUTSTANDING']));
        const finalItemNo = itemNo || `LUB-${String(idx + 1).padStart(3, '0')}`;
        registerSku({
          id: `LUBE-IMP-${Date.now()}-${idx}`,
          itemNumber: finalItemNo.toUpperCase(),
          category,
          brand: brand.toUpperCase(),
          description: desc || category,
          ownership,
          uom: pickVal(r, ['UOM', 'UNIT']) || 'DRUM',
          openingDrum: opening,
          minDrum,
          maxDrum,
          planMonthlyDrum: plan,
          avgMonthlyDrum: avg || plan,
          ltMonths: lt,
          ssMonths: ss,
          coMonths: co,
          lastPoPrice: price,
          supplier: pickVal(r, ['SUPPLIER', 'VENDOR']),
          onOrderDrum: onOrder,
          remarks: pickVal(r, ['REMARK', 'NOTES', 'KET']),
        });
        importedSkus++;
      });
    }

    // 2. IN sheet
    if (sn === 'IN' || sn.includes('RECEIVE') || sn.includes('MASUK')) {
      rows.forEach((r, idx) => {
        const desc = pickVal(r, ['DESCRIPTION', 'ITEM DESC', 'PRODUCT', 'NAMA']);
        const itemNo = pickVal(r, ['ITEM NUMBER', 'ITEM CODE', 'PART NUMBER', 'CODE', 'SKU']);
        const qty = parseLubeNumber(pickVal(r, ['QTY', 'JUMLAH', 'IN', 'RECEIVE']));
        if (qty <= 0 || (!itemNo && !desc)) return;
        if (isAdBlueItem({ itemNumber: itemNo, description: desc })) return;
        const category = pickVal(r, ['CATEGORY', 'KATEGORI']) || inferLubeCategory(desc);
        const brand = (pickVal(r, ['BRAND', 'MERK']) || inferLubeBrand(desc)).toUpperCase();
        const ownership = normalizeOwnership(pickVal(r, ['OWNERSHIP', 'STATUS', 'CSG', 'STOCK']));
        const price = parseLubeNumber(pickVal(r, ['PRICE', 'UNIT PRICE', 'HARGA']));
        const total = parseLubeNumber(pickVal(r, ['TOTAL', 'VALUE', 'AMOUNT'])) || qty * price;
        const isoDate = parseAnyDateToIso(pickVal(r, ['DATE', 'TANGGAL', 'REC DATE']), new Date().toISOString().slice(0, 10));
        const finalItem = (itemNo || category.slice(0, 12)).toUpperCase();
        freshTx.push({
          id: `LUBE-IN-${Date.now()}-${idx}`,
          type: 'IN',
          date: isoDate,
          period: pickVal(r, ['PERIOD', 'PERIODE']) || isoDate.slice(0, 7),
          itemNumber: finalItem,
          category,
          brand,
          description: desc || category,
          ownership,
          qtyDrum: qty,
          unitPrice: price,
          totalValue: total,
          supplier: pickVal(r, ['SUPPLIER', 'VENDOR']),
          doNumber: pickVal(r, ['DO', 'SURAT JALAN', 'NO DO']),
          srpNumber: pickVal(r, ['SRP']),
          sroNumber: pickVal(r, ['SRO']),
          prNumber: pickVal(r, ['PR', 'NO PR']),
          poNumber: pickVal(r, ['PO', 'NO PO']),
          recNumber: pickVal(r, ['REC', 'RECEIPT']),
          pic: pickVal(r, ['PIC', 'BY']),
          remarks: pickVal(r, ['REMARK', 'NOTES', 'KET']),
          status: 'ACTIVE',
        });
        if (!skuMap.has(finalItem)) {
          registerSku({
            id: `LUBE-AUTO-${Date.now()}-${idx}`,
            itemNumber: finalItem,
            category,
            brand,
            description: desc || category,
            ownership,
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
            supplier: pickVal(r, ['SUPPLIER', 'VENDOR']),
          });
        }
        importedIn++;
      });
    }

    // 3. OUT sheet
    if (sn === 'OUT' || sn.includes('TRANSFER') || sn.includes('ISSUE') || sn.includes('KELUAR')) {
      rows.forEach((r, idx) => {
        const desc = pickVal(r, ['DESCRIPTION', 'ITEM DESC', 'PRODUCT', 'NAMA']);
        const itemNo = pickVal(r, ['ITEM NUMBER', 'ITEM CODE', 'PART NUMBER', 'CODE', 'SKU']);
        const qty = parseLubeNumber(pickVal(r, ['QTY', 'JUMLAH', 'OUT', 'TRANSFER']));
        if (qty <= 0 || (!itemNo && !desc)) return;
        if (isAdBlueItem({ itemNumber: itemNo, description: desc })) return;
        const category = pickVal(r, ['CATEGORY', 'KATEGORI']) || inferLubeCategory(desc);
        const brand = (pickVal(r, ['BRAND', 'MERK']) || inferLubeBrand(desc)).toUpperCase();
        const ownership = normalizeOwnership(pickVal(r, ['OWNERSHIP', 'STATUS', 'CSG', 'STOCK']));
        const price = parseLubeNumber(pickVal(r, ['PRICE', 'UNIT PRICE', 'HARGA']));
        const total = parseLubeNumber(pickVal(r, ['TOTAL', 'VALUE', 'AMOUNT'])) || qty * price;
        const isoDate = parseAnyDateToIso(pickVal(r, ['DATE', 'TANGGAL', 'TRANS DATE']), new Date().toISOString().slice(0, 10));
        const finalItem = (itemNo || category.slice(0, 12)).toUpperCase();
        freshTx.push({
          id: `LUBE-OUT-${Date.now()}-${idx}`,
          type: 'OUT',
          date: isoDate,
          period: pickVal(r, ['PERIOD', 'PERIODE']) || isoDate.slice(0, 7),
          itemNumber: finalItem,
          category,
          brand,
          description: desc || category,
          ownership,
          qtyDrum: qty,
          unitPrice: price,
          totalValue: total,
          supplier: pickVal(r, ['SUPPLIER', 'VENDOR']),
          doNumber: pickVal(r, ['DO', 'NO DO']),
          sroNumber: pickVal(r, ['SRO']),
          poNumber: pickVal(r, ['PO', 'NO PO']),
          department: pickVal(r, ['DEPT', 'DEPARTMENT']) || 'MNTC',
          equipment: pickVal(r, ['EQUIP', 'UNIT']),
          pic: pickVal(r, ['PIC', 'BY']),
          remarks: pickVal(r, ['REMARK', 'NOTES', 'KET']),
          status: 'ACTIVE',
        });
        importedOut++;
      });
    }
  }

  // Fallback for single-sheet CSV import where sheet name isn't IN/OUT/SOH
  if (importedSkus === 0 && importedIn === 0 && importedOut === 0 && wb.SheetNames.length > 0) {
    const rows = sheetToObjects(wb.Sheets[wb.SheetNames[0]]);
    rows.forEach((r, idx) => {
      const desc = pickVal(r, ['DESCRIPTION', 'DESC', 'PRODUCT', 'CATEGORY']);
      const itemNo = pickVal(r, ['ITEM', 'CODE', 'SKU', 'PART']);
      if (!desc && !itemNo) return;
      if (isAdBlueItem({ itemNumber: itemNo, description: desc })) return;
      const category = pickVal(r, ['CATEGORY']) || inferLubeCategory(desc);
      const finalItem = (itemNo || `LUB-${String(idx + 1).padStart(3, '0')}`).toUpperCase();
      registerSku({
        id: `LUBE-CSV-${Date.now()}-${idx}`,
        itemNumber: finalItem,
        category,
        brand: (pickVal(r, ['BRAND', 'MERK']) || inferLubeBrand(desc)).toUpperCase(),
        description: desc || category,
        ownership: normalizeOwnership(pickVal(r, ['OWNERSHIP', 'STATUS', 'CSG'])),
        uom: pickVal(r, ['UOM']) || 'DRUM',
        openingDrum: parseLubeNumber(pickVal(r, ['SOH', 'OPENING', 'QTY'])),
        minDrum: parseLubeNumber(pickVal(r, ['MIN'])),
        maxDrum: parseLubeNumber(pickVal(r, ['MAX'])),
        planMonthlyDrum: parseLubeNumber(pickVal(r, ['PLAN'])),
        avgMonthlyDrum: parseLubeNumber(pickVal(r, ['AVG'])),
        ltMonths: 1,
        ssMonths: 1,
        coMonths: 1,
        lastPoPrice: parseLubeNumber(pickVal(r, ['PRICE', 'HARGA'])),
        supplier: pickVal(r, ['SUPPLIER']),
      });
      importedSkus++;
    });
  }

  if (skuMap.size === 0 && freshTx.length === 0) {
    throw new Error('Tidak ditemukan data sheet Lubricant yang cocok (SOH & READINESS / SRP / IN / OUT).');
  }

  const nextData: LubricantModuleState = {
    ...base,
    skus: skuMap.size > 0 ? Array.from(skuMap.values()) : base.skus,
    transactions: freshTx.length > 0 ? freshTx : base.transactions,
    lastImportFile: file.name,
    lastImportAt: new Date().toLocaleString('id-ID'),
  };

  return {
    nextData,
    summary: `Import "${file.name}" berhasil: ${skuMap.size} SKU, ${importedIn} IN, ${importedOut} OUT.`,
  };
}

export function exportLubricantWorkbook(data: LubricantModuleState) {
  const analytics = computeLubeAnalytics(data);
  const wb = XLSX.utils.book_new();

  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(
      analytics.categoryRows.map((c) => ({
        CATEGORY: c.category,
        BRANDS: c.brands.join(', '),
        'OPENING (DRUM)': c.openingDrum,
        'IN (DRUM)': c.inDrum,
        'OUT (DRUM)': c.outDrum,
        'SOH (DRUM)': c.closingDrum,
        'STOCK (DRUM)': c.stockDrum,
        'CSG (DRUM)': c.csgDrum,
        'MIN (DRUM)': c.minDrum,
        'MAX (DRUM)': c.maxDrum,
        'PLAN (DRUM)': c.planDrum,
        'READINESS (%)': c.readinessPct,
        'AVAILABILITY (1/0)': c.availability,
        'STATUS KONSUMSI': c.consumptionStatus,
        'SOH VALUE (IDR)': c.sohValue,
      }))
    ),
    'SOH_READINESS'
  );

  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(
      analytics.skuRows.map((s) => ({
        'ITEM NUMBER': s.itemNumber,
        CATEGORY: s.category,
        BRAND: s.brand,
        OWNERSHIP: s.ownership,
        DESCRIPTION: s.description,
        'OPENING': s.openingDrum,
        'IN': s.inDrum,
        'OUT': s.outDrum,
        'SOH': s.closingDrum,
        'LT (BLN)': s.ltMonths,
        'SS (BLN)': s.ssMonths,
        'CO (BLN)': s.coMonths,
        'MIN': s.effectiveMin,
        'MAX': s.effectiveMax,
        'SERVICE LEVEL (%)': s.serviceLevelPct,
        'REQ QTY (SRP)': s.srpReqQty,
        'LAST PO PRICE': s.lastPoPrice,
        'SOH VALUE': s.sohValue,
        SUPPLIER: s.supplier,
      }))
    ),
    'SRP_DETAIL'
  );

  const inRows = data.transactions.filter((t) => t.type === 'IN' && t.status !== 'VOID');
  const outRows = data.transactions.filter((t) => t.type === 'OUT' && t.status !== 'VOID');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(inRows.length ? inRows : [{ NOTE: 'Empty' }]), 'IN');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(outRows.length ? outRows : [{ NOTE: 'Empty' }]), 'OUT');

  XLSX.writeFile(wb, `Monitoring_Fluid_Lube_GST01_${data.reportPeriod || 'NOW'}.xlsx`);
}
