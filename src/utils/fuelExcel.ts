import * as XLSX from 'xlsx';
import type {
  FuelMasterAsset,
  FuelModuleState,
  FuelReceiveTx,
  FuelRefuelingTx,
  FuelTank,
} from '../types/warehouse';
import { parseAnyDateToIso } from '../data/defaults';
import { cleanExcelError } from './lubricantEngine';
import {
  DEFAULT_FUEL_STATE,
  FUEL_REFUELING_HEADERS,
  STANDARD_GAG_TANK_CAPACITIES,
  computeFuelAnalytics,
  normalizeFuelShift,
  normalizeOprCategory,
  parseFuelNumber,
  resolveRefuelingTankCode,
} from './fuelEngine';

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
  const headers = (matrix[hIdx] || []).map((h, i) => cleanExcelError(h).replace(/\s+/g, ' ').trim() || `COL_${i}`);
  const out: Array<Record<string, unknown>> = [];
  for (let r = hIdx + 1; r < matrix.length; r++) {
    const raw = matrix[r] || [];
    if (!raw.some((c) => cleanExcelError(c) !== '')) continue;
    const obj: Record<string, unknown> = Object.create(null);
    headers.forEach((h, idx) => {
      const up = h.toUpperCase();
      if (!FORBIDDEN_KEYS.has(up)) obj[up] = raw[idx];
    });
    out.push(obj);
  }
  return out;
}

function formatExcelTimeValue(raw: unknown): string {
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    const frac = raw >= 1 ? raw - Math.floor(raw) : raw;
    if (frac > 0 && frac < 1) {
      const totalSecs = Math.round(frac * 86400);
      const hh = String(Math.floor(totalSecs / 3600) % 24).padStart(2, '0');
      const mm = String(Math.floor((totalSecs % 3600) / 60)).padStart(2, '0');
      const ss = String(totalSecs % 60).padStart(2, '0');
      return `${hh}:${mm}:${ss}`;
    }
  }
  const s = cleanExcelError(raw).trim();
  if (!s) return '';
  const n = Number(s.replace(',', '.'));
  if (Number.isFinite(n) && n > 0 && n < 1) {
    const totalSecs = Math.round(n * 86400);
    const hh = String(Math.floor(totalSecs / 3600) % 24).padStart(2, '0');
    const mm = String(Math.floor((totalSecs % 3600) / 60)).padStart(2, '0');
    const ss = String(totalSecs % 60).padStart(2, '0');
    return `${hh}:${mm}:${ss}`;
  }
  return s;
}

function pickVal(row: Record<string, unknown>, keys: string[]): string {
  // Pass 1: exact match across all candidate keys first (avoids FUELMAN matching FUELMAN ID)
  for (const k of keys) {
    const up = k.toUpperCase();
    if (row[up] !== undefined) {
      const c = cleanExcelError(row[up]);
      if (c) return c;
    }
  }
  // Pass 2: partial match fallback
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

function pickRawVal(row: Record<string, unknown>, keys: string[]): unknown {
  for (const k of keys) {
    const up = k.toUpperCase();
    if (row[up] !== undefined && cleanExcelError(row[up]) !== '') {
      return row[up];
    }
  }
  const rowKeys = Object.keys(row);
  for (const k of keys) {
    const up = k.toUpperCase();
    const partial = rowKeys.find((rk) => rk.includes(up));
    if (partial && cleanExcelError(row[partial]) !== '') {
      return row[partial];
    }
  }
  return undefined;
}

function hasAnyHeader(rows: Array<Record<string, unknown>>, candidates: string[]): boolean {
  if (!rows.length) return false;
  const keys = Object.keys(rows[0]);
  return candidates.some((c) => keys.some((k) => k === c || k.includes(c)));
}

function isRefuelingSheet(sn: string, rows: Array<Record<string, unknown>>): boolean {
  if (sn.includes('REFUEL') || sn.includes('FUELING')) return true;
  if (
    hasAnyHeader(rows, [
      'TRANSACTION ID',
      'QTY REFUELING',
      'START TOTALISATOR',
      'END TOTALISATOR',
      'FTS NUMBER',
      'FUELMAN ID',
      'LATEST HMKM',
      'HMKM UNIT',
    ])
  ) {
    return true;
  }
  return (
    hasAnyHeader(rows, ['ASSET NUMBER', 'EQUIPMENT NUMBER', 'EQ. NUMBER', 'EQ NUMBER', 'EQUIPMENT', 'UNIT']) &&
    hasAnyHeader(rows, ['SHIFT DATE', 'ACTUAL DATE', 'TOTALISATOR'])
  );
}

function isReceiveSheet(sn: string, rows: Array<Record<string, unknown>>): boolean {
  if (sn.includes('RECEIVE')) return true;
  return hasAnyHeader(rows, ['UNLOADING', 'STORAGE RECEIVE', 'SHIP ID', 'TRANSPORTER', 'CAPTAIN']);
}

function isSohSheet(sn: string, rows: Array<Record<string, unknown>>): boolean {
  if (sn.includes('STOCK ON HAND') || sn === 'SOH') return true;
  return (
    !isRefuelingSheet(sn, rows) &&
    hasAnyHeader(rows, ['DEAD STOCK', 'UNPUMPABLE', 'TANK CODE'])
  );
}

function isMasterAssetSheet(sn: string, rows: Array<Record<string, unknown>>): boolean {
  if (isRefuelingSheet(sn, rows) || isReceiveSheet(sn, rows) || isSohSheet(sn, rows)) return false;
  if (sn.includes('MASTER ASSET') || sn.includes('ASSET')) return true;
  return hasAnyHeader(rows, ['SERIAL NUMBER ENGINE', 'ENGINE SN', 'ENGINE MODEL', 'MANUFACTURE', 'FUEL CAPACITY', 'EQ. ID']);
}

export async function importFuelWorkbook(
  file: File,
  existing?: FuelModuleState,
  options?: { forceSheetType?: 'REFUELING' }
): Promise<{ nextData: FuelModuleState; summary: string }> {
  if (file.size > MAX_EXCEL_FILE_BYTES) {
    throw new Error('Ukuran file Excel melebihi batas aman 30 MB.');
  }
  const buf = await file.arrayBuffer();
  let wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellFormula: false, cellStyles: false, cellHTML: false });

  // Handle semicolon/tab-delimited CSV files cleanly
  if (
    file.name.toLowerCase().endsWith('.csv') &&
    wb.SheetNames.length > 0
  ) {
    const firstRows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
    const firstHeaderCells = firstRows[0] || [];
    if (firstHeaderCells.length <= 2 && String(firstHeaderCells[0] || '').includes(';')) {
      const text = new TextDecoder('utf-8').decode(buf);
      wb = XLSX.read(text, { type: 'string', FS: ';', cellFormula: false, cellStyles: false, cellHTML: false });
    } else if (firstHeaderCells.length <= 2 && String(firstHeaderCells[0] || '').includes('\t')) {
      const text = new TextDecoder('utf-8').decode(buf);
      wb = XLSX.read(text, { type: 'string', FS: '\t', cellFormula: false, cellStyles: false, cellHTML: false });
    }
  }

  const base: FuelModuleState = existing
    ? {
        ...existing,
        tanks: [...(existing.tanks || [])],
        refueling: [...(existing.refueling || [])],
        receives: [...(existing.receives || [])],
        ratioEntries: [...(existing.ratioEntries || [])],
        requestPlan: [...(existing.requestPlan || [])],
        sitePerformance: [...(existing.sitePerformance || DEFAULT_FUEL_STATE.sitePerformance)],
        masterAssets: [...(existing.masterAssets || [])],
      }
    : { ...DEFAULT_FUEL_STATE };

  let cTanks = 0;
  let cRef = 0;
  let cRec = 0;
  let cAssets = 0;
  const freshTanks: FuelTank[] = [];
  const freshRef: FuelRefuelingTx[] = [];
  const freshRec: FuelReceiveTx[] = [];
  const freshAssets: FuelMasterAsset[] = [];

  const sheetData = wb.SheetNames.map((sheetName) => ({
    sn: sheetName.toUpperCase(),
    rows: sheetToObjects(wb.Sheets[sheetName]),
  })).filter((s) => s.rows.length > 0);

  // Pass A: Parse Master Asset & Stock On Hand first so Refueling inherits Opr. Category & Asset links
  if (options?.forceSheetType !== 'REFUELING') {
    for (const { sn, rows } of sheetData) {
      if (isMasterAssetSheet(sn, rows)) {
        rows.forEach((r, idx) => {
          const eqNo = pickVal(r, ['ASSET NUMBER', 'EQ. NUMBER', 'EQ NUMBER', 'EQUIPMENT']);
          if (!eqNo) return;
          freshAssets.push({
            id: `AST-${Date.now()}-${idx}`,
            eqNumber: eqNo.toUpperCase(),
            eqNumberProd: pickVal(r, ['PROD']),
            eqId: pickVal(r, ['EQ. ID', 'EQ ID']),
            oprCategory: normalizeOprCategory(pickVal(r, ['OPERATION CATEGORY', 'OPR'])),
            model: pickVal(r, ['MODEL']),
            code: pickVal(r, ['CODE']),
            manufacture: pickVal(r, ['MANUFACTURE', 'MERK']),
            eqCategory: pickVal(r, ['EQUIPMENT CATEGORY', 'EQ. CATEGORY', 'CATEGORY']),
            engineSn: pickVal(r, ['SERIAL NUMBER ENGINE', 'ENGINE SN']),
            engineModel: pickVal(r, ['ENGINE MODEL']),
            location: pickVal(r, ['LOCATION']),
            locCode: pickVal(r, ['LOC. CODE']),
            eqYear: pickVal(r, ['YEAR']),
            fuelCapacityL: parseFuelNumber(pickVal(r, ['FUEL CAPACITY', 'CAPACITY'])),
            attachment: pickVal(r, ['ATTACHMENT']),
            eqClass: pickVal(r, ['CLASS']),
            userDept: pickVal(r, ['USER', 'DEPT']),
          });
          cAssets++;
        });
      }

      if (isSohSheet(sn, rows)) {
        rows.forEach((r) => {
          const code = pickVal(r, ['STORAGE', 'TANK', 'KODE', 'CODE']).toUpperCase();
          if (!code || (!code.startsWith('GCT') && !code.startsWith('GFT') && !code.includes('TANK'))) return;
          const cap = parseFuelNumber(pickVal(r, ['CAPACITY', 'KAPASITAS', 'MAX'])) || STANDARD_GAG_TANK_CAPACITIES[code] || 0;
          const soh = parseFuelNumber(pickVal(r, ['SOH', 'STOCK ON HAND', 'ACTUAL', 'QTY']));
          const dead = parseFuelNumber(pickVal(r, ['DEAD', 'UNPUMP']));
          const rawStatus = pickVal(r, ['STATUS', 'ACTIVE']).toUpperCase();
          const defaultActive =
            code.startsWith('GFT') || ['GCT10', 'GCT11', 'GCT12', 'GCT13', 'GCT14'].includes(code) || soh - dead > 500;
          const status: FuelTank['status'] =
            rawStatus.includes('INACTIVE') || rawStatus.includes('NON') || rawStatus === 'TIDAK AKTIF'
              ? 'INACTIVE'
              : rawStatus.includes('MAINT')
                ? 'MAINTENANCE'
                : rawStatus === 'ACTIVE' || rawStatus === 'AKTIF'
                  ? 'ACTIVE'
                  : defaultActive
                    ? 'ACTIVE'
                    : 'INACTIVE';

          freshTanks.push({
            tankCode: code,
            tankName: pickVal(r, ['NAME', 'DESC', 'TANK NAME']) || (code.startsWith('GFT') ? `Fuel Truck ${code}` : `Storage Tank ${code}`),
            location: pickVal(r, ['LOC', 'AREA']) || (code.startsWith('GFT') ? 'MOBILE / FIELD' : 'FUEL STATION GAG'),
            capacityL: cap,
            sohL: soh,
            deadStockL: dead,
            status,
            remarks: pickVal(r, ['REMARK', 'KET']),
          });
          cTanks++;
        });
      }
    }
  }

  const assetPool = freshAssets.length > 0 ? freshAssets : base.masterAssets;
  const assetByUnit = new Map(
    assetPool.map((a) => [String(a.eqNumber || '').trim().toUpperCase(), a])
  );

  // Pass B: Parse Refueling (25-column + legacy) & Receive Log
  for (const { sn, rows } of sheetData) {
    const parseAsRefueling =
      options?.forceSheetType === 'REFUELING'
        ? (sn.includes('REFUEL') || !isReceiveSheet(sn, rows))
        : isRefuelingSheet(sn, rows);

    if (parseAsRefueling) {
      rows.forEach((r, idx) => {
        const eq = pickVal(r, ['ASSET NUMBER', 'ASSET NO', 'EQUIPMENT NUMBER', 'EQ. NUMBER', 'EQ NUMBER', 'UNIT', 'EQUIPMENT']);
        const rawQty = parseFuelNumber(pickVal(r, ['QTY REFUELING', 'QTY', 'LITER', 'VOLUME']));
        const startTot = parseFuelNumber(pickVal(r, ['START TOTALISATOR', 'START TOTAL', 'START TOT']));
        const endTot = parseFuelNumber(pickVal(r, ['END TOTALISATOR', 'END TOTAL', 'END TOT']));
        const totDiff = endTot > startTot ? Math.round((endTot - startTot) * 100) / 100 : 0;
        const qty = rawQty > 0 ? rawQty : totDiff;
        const txId = pickVal(r, ['TRANSACTION ID', 'TX ID', 'ID TRANSAKSI']);
        if (!eq && qty <= 0 && !txId) return;

        const mobileId = pickVal(r, ['MOBILE ID', 'DEVICE ID']);
        const rawShiftDate = pickVal(r, ['SHIFT DATE', 'ACTUAL DATE', 'DATE', 'TANGGAL']);
        const rawTxDateTime = pickVal(r, ['TRANSACTION DATE TIME', 'TRANSACTION DATETIME', 'DATETIME']);
        const isoShiftDate = parseAnyDateToIso(rawShiftDate || rawTxDateTime, base.reportMonth + '-01');
        const rawActualDate = pickVal(r, ['ACTUAL DATE']);
        const isoActualDate = rawActualDate ? parseAnyDateToIso(rawActualDate, isoShiftDate) : isoShiftDate;
        const actualTime = formatExcelTimeValue(pickRawVal(r, ['ACTUAL TIME', 'TIME', 'JAM']));
        const txDateTime =
          rawTxDateTime ||
          (isoActualDate && actualTime ? `${isoActualDate} ${actualTime}` : isoActualDate);

        const unitKey = (eq || 'UNKNOWN').toUpperCase();
        const asset = assetByUnit.get(unitKey);
        const oprRaw = pickVal(r, ['OPR. CATEGORY', 'OPR CATEGORY', 'OPERATION CATEGORY']);
        const oprCategory = asset?.oprCategory || normalizeOprCategory(oprRaw);

        const storageLoc = pickVal(r, ['STORAGE LOCATION', 'STORAGE', 'TANK', 'TANGKI']);
        const ftsNumber = pickVal(r, ['FTS NUMBER', 'FTS NO', 'FTS']);
        const resolvedTank = resolveRefuelingTankCode(storageLoc, ftsNumber);

        freshRef.push({
          id: txId || `REF-${Date.now()}-${idx}`,
          transactionId: txId || `REF-${Date.now()}-${idx}`,
          mobileId: mobileId || undefined,
          shiftDate: isoShiftDate,
          actualDate: isoActualDate,
          shift: normalizeFuelShift(pickVal(r, ['SHIFT'])),
          oprCategory,
          equipmentNo: unitKey,
          oracleEqNo: pickVal(r, ['ORACLE']) || undefined,
          eqCategory: pickVal(r, ['EQ. CATEGORY', 'EQ CATEGORY', 'TYPE']) || asset?.eqCategory || '',
          modelCode: pickVal(r, ['MODEL', 'CODE']) || asset?.code || asset?.model || '',
          actualTime: actualTime || undefined,
          transactionDateTime: txDateTime || undefined,
          startTotalisator: startTot,
          endTotalisator: endTot,
          qtyL: qty,
          lastHmKm: parseFuelNumber(pickVal(r, ['LATEST HMKM', 'LAST HMKM', 'LAST HM', 'LAST KM'])),
          hmKmUnit: parseFuelNumber(pickVal(r, ['HMKM UNIT', 'HM/KM', 'HM KM', 'HM', 'KM'])),
          operatorId: pickVal(r, ['OPERATOR ID', 'OPERATOR']) || undefined,
          fuelmanName: pickVal(r, ['FUELMAN NAME', 'FUELMAN']) || undefined,
          fuelmanId: pickVal(r, ['FUELMAN ID']) || undefined,
          storageLocation: storageLoc || resolvedTank,
          startSounding: parseFuelNumber(pickVal(r, ['START SOUNDING', 'START SOUND'])),
          endSounding: parseFuelNumber(pickVal(r, ['END SOUNDING', 'END SOUND'])),
          foremanName: pickVal(r, ['FOREMAN NAME', 'FOREMAN']) || undefined,
          foremanId: pickVal(r, ['FOREMAN ID']) || undefined,
          remarks: pickVal(r, ['REMARKS', 'REMARK', 'NOTES', 'KET']) || undefined,
          orgCode: pickVal(r, ['ORG CODE', 'ORG']) || 'GAG',
          ftsNumber: ftsNumber || (resolvedTank.startsWith('GFT') ? resolvedTank : undefined),
          projectLocation: pickVal(r, ['PROJECT LOCATION', 'PROJECT']) || 'SITE GAG',
          status: 'ACTIVE',
        });
        cRef++;
      });
    }

    if (options?.forceSheetType !== 'REFUELING' && isReceiveSheet(sn, rows)) {
      rows.forEach((r, idx) => {
        const startTot = parseFuelNumber(pickVal(r, ['START TOTAL', 'START TOT']));
        const endTot = parseFuelNumber(pickVal(r, ['END TOTAL', 'END TOT']));
        const rawQty = parseFuelNumber(pickVal(r, ['UNLOADING', 'QTY', 'VOLUME', 'RECEIVE']));
        const qty = rawQty > 0 ? rawQty : endTot > startTot ? endTot - startTot : 0;
        const po = pickVal(r, ['PO NUMBER', 'PO', 'NO PO']);
        if (qty <= 0 && !po) return;
        const isoDate = parseAnyDateToIso(pickVal(r, ['DATE', 'TANGGAL']), base.reportMonth + '-01');
        const price = parseFuelNumber(pickVal(r, ['PO PRICE', 'PRICE', 'HARGA'])) || base.poPricePerLiter;
        const totalVal = parseFuelNumber(pickVal(r, ['TOTAL VALUE', 'VALUE'])) || qty * price;
        freshRec.push({
          id: `FREC-${Date.now()}-${idx}`,
          month: pickVal(r, ['MONTH', 'BULAN']) || isoDate.slice(0, 7),
          date: isoDate,
          startTotalisator: startTot,
          endTotalisator: endTot,
          unloadingQtyL: qty,
          poNumber: po,
          poPrice: price,
          totalValue: totalVal,
          transporter: pickVal(r, ['TRANSPORTER', 'VENDOR']),
          shipId: pickVal(r, ['SHIP', 'KAPAL', 'VESSEL']),
          captain: pickVal(r, ['CAPTAIN', 'NAHKODA']),
          storageReceive: pickVal(r, ['STORAGE', 'TANK']) || 'GCT01',
          startSounding: parseFuelNumber(pickVal(r, ['START SOUND'])),
          endSounding: parseFuelNumber(pickVal(r, ['END SOUND'])),
          soundingVolume: parseFuelNumber(pickVal(r, ['SOUNDING VOL'])),
          fuelman: pickVal(r, ['FUELMAN']),
          foreman: pickVal(r, ['FOREMAN']),
          remarks: pickVal(r, ['REMARK', 'KET']),
          status: 'ACTIVE',
        });
        cRec++;
      });
    }
  }

  if (cTanks === 0 && cRef === 0 && cRec === 0 && cAssets === 0) {
    throw new Error(
      options?.forceSheetType === 'REFUELING'
        ? 'Tidak ditemukan baris data Refueling yang valid pada file yang diunggah (pastikan ada header Asset Number / Qty Refueling / Shift Date).'
        : 'Tidak ditemukan sheet Fuel Report yang valid (Stock On Hand / Refueling / Receive / Master Asset).'
    );
  }

  // When uploading Refueling-only Excel (without Stock On Hand sheet), merge deduplicated by Transaction ID
  let mergedRefueling = base.refueling;
  if (freshRef.length > 0) {
    if (freshTanks.length > 0) {
      mergedRefueling = freshRef;
    } else {
      const byTxKey = new Map<string, FuelRefuelingTx>();
      for (const oldTx of base.refueling || []) {
        const k = String(oldTx.transactionId || oldTx.id).trim().toUpperCase();
        byTxKey.set(k, oldTx);
      }
      for (const newTx of freshRef) {
        const k = String(newTx.transactionId || newTx.id).trim().toUpperCase();
        byTxKey.set(k, newTx);
      }
      mergedRefueling = Array.from(byTxKey.values());
    }
  }

  const detectedMonth = freshRef[0]?.shiftDate?.slice(0, 7) || freshRec[0]?.date?.slice(0, 7) || base.reportMonth;
  const detectedPrice = freshRec.find((r) => r.poPrice > 0)?.poPrice || base.poPricePerLiter;

  const nextData: FuelModuleState = {
    ...base,
    reportMonth: detectedMonth,
    poPricePerLiter: detectedPrice,
    tanks: freshTanks.length > 0 ? freshTanks : base.tanks,
    refueling: mergedRefueling,
    receives: freshRec.length > 0 ? freshRec : base.receives,
    masterAssets: freshAssets.length > 0 ? freshAssets : base.masterAssets,
    lastImportFile: file.name,
    lastImportAt: new Date().toLocaleString('id-ID'),
  };

  return {
    nextData,
    summary: `Import "${file.name}" berhasil: ${cTanks} tangki, ${cRef} refueling, ${cRec} receive, ${cAssets} master asset.`,
  };
}

function mapRefuelingRowForExport(r: FuelRefuelingTx): Record<string, unknown> {
  return {
    'Transaction ID': r.transactionId || r.id,
    'Mobile ID': r.mobileId || '',
    Shift: r.shift === 'II' ? 'NIGHT SHIFT' : 'DAY SHIFT',
    'Shift Date': r.shiftDate,
    'Actual Date': r.actualDate || r.shiftDate,
    'Actual Time': r.actualTime || '',
    'Transaction Date Time':
      r.transactionDateTime ||
      (r.actualTime ? `${r.actualDate || r.shiftDate} ${r.actualTime}` : r.shiftDate),
    'Start Totalisator': Number(r.startTotalisator) || 0,
    'End Totalisator': Number(r.endTotalisator) || 0,
    'Qty Refueling': Number(r.qtyL) || 0,
    'Asset Number': r.equipmentNo,
    'Latest HMKM': r.lastHmKm ?? '',
    'HMKM Unit': r.hmKmUnit ?? '',
    'Operator ID': r.operatorId || '',
    'Fuelman Name': r.fuelmanName || '',
    'Storage Location': r.storageLocation || '',
    'Start Sounding': r.startSounding ?? '',
    'End Sounding': r.endSounding ?? '',
    'Foreman Name': r.foremanName || '',
    'Fuelman ID': r.fuelmanId || '',
    'Foreman ID': r.foremanId || '',
    Remarks: r.remarks || '',
    'Org Code': r.orgCode || 'GAG',
    'FTS Number': r.ftsNumber || '',
    'Project Location': r.projectLocation || 'SITE GAG',
  };
}

export function exportFuelWorkbook(data: FuelModuleState) {
  const analytics = computeFuelAnalytics(data);
  const wb = XLSX.utils.book_new();

  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(
      analytics.tanks.map((t) => ({
        'TANK CODE': t.tankCode,
        NAME: t.tankName,
        LOCATION: t.location,
        STATUS: t.status,
        'CAPACITY (L)': t.capacityL,
        'SOH (L)': t.sohL,
        'DEAD STOCK (L)': t.deadStockL,
        'USABLE (L)': t.usableL,
        'EMPTY STORAGE (L)': t.emptyStorageL,
        'UTILIZATION (%)': t.utilizationPct,
        'VALUE (IDR)': t.sohValue,
      }))
    ),
    'Stock On Hand'
  );

  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(
      analytics.dailyRows.map((d) => ({
        DATE: d.date,
        'CUMULATIVE REFUELING': d.cumulativeRefueling,
        REFUELING: d.refueling,
        'REF DAY SHIFT': d.refDayShift,
        'REF NIGHT SHIFT': d.refNightShift,
        MINING: d.mining,
        'MINE SUPPORT': d.mineSupport,
        HAULING: d.hauling,
        'SUPPORT LIGHTING': d.supportLighting,
        'SUPPORT SARANA': d.supportSarana,
        'VALUE REFUELING': d.valueRefueling,
        AVERAGE: d.avgRunning,
        RECEIVING: d.receiving,
        'VALUE RECEIVING': d.valueReceiving,
      }))
    ),
    'Report Daily'
  );

  const activeRef = (data.refueling || []).filter((r) => r.status !== 'VOID');
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(activeRef.map(mapRefuelingRowForExport), {
      header: [...FUEL_REFUELING_HEADERS],
    }),
    'Refueling'
  );

  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(data.receives.length ? data.receives : [{ NOTE: 'Empty' }]),
    'Receive'
  );
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet(data.masterAssets.length ? data.masterAssets : [{ NOTE: 'Empty' }]),
    'Master Asset'
  );

  XLSX.writeFile(wb, `Fuel_Report_GAG_${data.reportMonth || 'NOW'}.xlsx`);
}

export function downloadFuelRefuelingTemplate() {
  const wb = XLSX.utils.book_new();
  const sampleRow: Record<string, unknown> = {
    'Transaction ID': 'TX-20261224-0001',
    'Mobile ID': 'MOB-FTS-02',
    Shift: 'DAY SHIFT',
    'Shift Date': new Date().toISOString().slice(0, 10),
    'Actual Date': new Date().toISOString().slice(0, 10),
    'Actual Time': '08:30:00',
    'Transaction Date Time': `${new Date().toISOString().slice(0, 10)} 08:30:00`,
    'Start Totalisator': 125400,
    'End Totalisator': 125650,
    'Qty Refueling': 250,
    'Asset Number': 'DT-01',
    'Latest HMKM': 14200,
    'HMKM Unit': 14212,
    'Operator ID': 'SMA260001',
    'Fuelman Name': 'BUDI SANTOSO',
    'Storage Location': 'GFT02',
    'Start Sounding': 185,
    'End Sounding': 180,
    'Foreman Name': 'SUPERVISOR FUEL',
    'Fuelman ID': 'SMA260100',
    'Foreman ID': 'SMA260010',
    Remarks: 'Refueling rutin unit produksi',
    'Org Code': 'GAG',
    'FTS Number': 'GFT02',
    'Project Location': 'SITE GAG',
  };
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.json_to_sheet([sampleRow], { header: [...FUEL_REFUELING_HEADERS] }),
    'Refueling'
  );
  XLSX.writeFile(wb, 'Template_Refueling_25_Kolom_GAG.xlsx');
}
