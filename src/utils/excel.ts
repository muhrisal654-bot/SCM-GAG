import * as XLSX from 'xlsx';
import type { AppState, GITransaction, GRTransaction, ImportIssue } from '../types/warehouse';
import {
  computeInventoryMatrix,
  computePRGRMetrics,
  findPart,
  getConsPN,
  getMaterialCat3,
  normSubinv,
  parseAnyDateToIso,
} from '../data/defaults';
import {
  computePartLubeOracleSoh,
  reconcileAllModulesByItemNumber,
  syncGITransactionToState,
  syncGRTransactionToState,
} from './itemSync';

export type DatasetType =
  | 'SOH'
  | 'PRGR'
  | 'ITEM_MASTER'
  | 'START_STOCK'
  | 'EMPLOYEE'
  | 'EQUIPMENT'
  | 'GR_GI'
  | 'GR'
  | 'GI'
  | 'TANDA_TERIMA'
  | 'LUBRICANT';

export type ImportDatasetType =
  | 'SOH'
  | 'PRGR'
  | 'ITEM_MASTER'
  | 'START_STOCK'
  | 'EMPLOYEE'
  | 'EQUIPMENT'
  | 'GR'
  | 'GI';

export interface ExcelSheetInspection {
  sheetName: string;
  rowCount: number;
  headerRowIndex: number;
  headers: string[];
  sampleRow: Record<string, string>;
}

const MAX_EXCEL_FILE_BYTES = 30 * 1024 * 1024;
const FORBIDDEN_EXCEL_KEYS = new Set(['__PROTO__', 'CONSTRUCTOR', 'PROTOTYPE']);

function assertSafeExcelFileSize(file: File): void {
  if (file.size > MAX_EXCEL_FILE_BYTES) {
    throw new Error('Ukuran file Excel melebihi batas aman 30 MB. Pecah atau kompres file terlebih dahulu.');
  }
}

function applyExcelTableStyling(ws: XLSX.WorkSheet, headers: string[], rowCount: number) {
  if (headers.length > 0) {
    const lastCol = XLSX.utils.encode_col(headers.length - 1);
    const lastRow = Math.max(1, rowCount + 1);
    ws['!autofilter'] = { ref: `A1:${lastCol}${lastRow}` };
    ws['!cols'] = headers.map((h) => ({ wch: Math.max(15, h.length + 5) }));
  }
  return ws;
}

export const PO_OPEN_HEADERS: string[] = [
  'BU Name',
  'PR Number',
  'PR Description',
  'PR Creation Date',
  'PR Approved Date',
  'PR Approved Date (first)',
  'PR Line Status',
  'PR Approve Lead Time',
  'PO Approve Lead Time',
  'Supply Lead Time',
  'Need by To Receive Total Days',
  'Promised To Receive Total Days',
  'Occuring Lead Time',
  'Priority',
  'Need By Date',
  'Requester',
  'Equipment',
  'Department',
  'PR Line Quantity',
  'Deliver To Location',
  'Franco',
  'PO/CR Number',
  'Supplier',
  'TOP',
  'PO/CR Line Status',
  'Part Number',
  'Item Description',
  'PO Line Quantity',
  'PO Line Price',
  'PO Line Value',
  'Discount Type',
  'Discount',
  'Discount Amount',
  'Price After Discount',
  'Value After Discount',
  'Currency',
  'Home Currency',
  'UoM',
  'Brand',
  'PO Buyer',
  'PO Creation Date',
  'PO Approved Date (revision)',
  'PO Approved Date (first)',
  'Promised Delivery Date',
  'Date of Supply',
  'Canceled Date',
  'Receipt Quantity',
  'Receipt Number',
  'Receipt Date',
  'LT PO',
  'LT GR',
  'Total Received Quantity',
  'Canceled Qty',
  'O/S Supply',
  'MSR Number',
  'MSR Status',
  'MSR Creation Date',
  'MSR Approved Date',
  'MSR Type',
  'PO Line Number',
  'ESTIMATED_TIME_ARRIVAL2',
  'Status Name',
  'Reason Name',
  'Remarks',
  'Group',
  'Expedite Name',
];

export const SOH_HEADERS: string[] = [
  'Item Number',
  'Description',
  'Organization Code',
  'Subinventory',
  'Stock-on-Hand',
  'UoM',
  'Source',
  'MSR Priority',
  'Remarks',
  'Long Description',
  'Project',
  'Task',
  'Serial Number',
  'Active',
  'Inventory Item',
  'Stock Enabled',
  'Purchasing Enabled',
  'Transactable',
  'Common Supply',
  'Revision Control',
  'Locator',
  'List Price',
  'Purchasing Catalogue',
  'Unit Value',
  'Total Value',
  'Valuation Unit',
  'Last GR Date',
  'Last GR Type',
];

export const MASTER_HEADERS: string[] = [
  'Organization',
  'Item',
  'Description',
  'Active',
  'Stockable',
  'Purchasable',
  'Transactable',
  'Project',
  'Task',
  'SOH',
  'UOM',
  'Serial Number',
  'Subinventory',
  'Locator',
  'Price',
  'Catalogue',
  'Commodity',
  'Value/Item',
  'Value Total',
  'Valuation Unit',
  'Storage',
  'Last GR',
  'Last GR Remark',
  'Rank',
  'MM',
  'Now',
  'Aging Last GR',
  'OC',
  'OC Level',
  'OC & Rank',
  'Move Category',
];

export const BACKLOG_HEADERS: string[] = [
  'No',
  'Item Number',
  'Description',
  'Qty System',
  'Qty Order',
  'MSR RCV',
  'Act Qty',
  'Disc',
  'UoM',
  'SubInventory',
  'No. MSR',
  'MSR Status',
  'No. Purchase Order',
  'Receipt Date',
  'Aging Day',
  'Price',
  'Total Price',
  'Locator',
  'Priority Status',
  'No Unit',
  'Year',
  'No. Work Order',
  'Maintenance Install Date',
];

export function buildPOOpenRowValues(r: ReturnType<typeof computePRGRMetrics>[number]): unknown[] {
  const poVal = r.totalValue ?? r.qtyPo * r.unitCost;
  return [
    r.buName || 'SMA_GAG',
    r.prNumber || '',
    r.prDesc || '',
    r.prCreationDate || '',
    r.prApprovedDate || r.approvedDate || '',
    r.prApprovedDateFirst || r.prApprovedDate || r.approvedDate || '',
    r.prLineStatus || 'APPROVED',
    r.prApproveLeadTime ?? '',
    r.poApproveLeadTime ?? '',
    r.supplyLeadTime ?? r.actualLeadDays,
    r.needByToReceiveTotalDays ?? '',
    r.promisedToReceiveTotalDays ?? '',
    r.occuringLeadTime ?? r.totalDays ?? r.actualLeadDays,
    r.priority || '',
    r.needByDate || r.ultimateDestDate || '',
    r.requester || '',
    r.equip || '',
    r.dept || '',
    r.prQty ?? r.qtyPo,
    r.deliverToLocation || 'GAG - C0013W1',
    r.franco || '',
    r.poNumber || '',
    r.supplier || '',
    r.top || '',
    r.poStatus || (r.isOpen ? 'OPEN' : 'CLOSED'),
    r.itemNumber || '',
    r.description || '',
    r.qtyPo,
    r.unitCost,
    poVal,
    r.discountType || '',
    r.discount ?? '',
    r.discountAmount ?? '',
    r.priceAfterDiscount ?? r.unitCost,
    r.valueAfterDiscount ?? poVal,
    r.currency || 'IDR',
    r.homeCurrency ?? poVal,
    r.uom || 'Each',
    r.brand || '',
    r.buyer || '',
    r.poCreationDate || '',
    r.approvedDateRevision || '',
    r.approvedDateFirst || r.approvedDate || '',
    r.expectedDeliveryDate || '',
    r.dateOfSupply || '',
    r.canceledDate || '',
    r.receiptQuantity ?? r.receivedQty,
    r.receiptNumber || '',
    r.receiptDate || '',
    r.ltPo ?? '',
    r.ltGr ?? '',
    r.receivedQty,
    r.cancelQty || 0,
    r.realQtyOpen,
    r.msrNumber || '',
    r.msrStatus || '',
    r.msrCreationDate || '',
    r.msrApprovedDate || '',
    r.msrType || '',
    r.poLineNumber || '',
    r.eta || '',
    r.statusName || '',
    r.reasonName || '',
    r.remarks || '',
    r.group || '',
    r.expediteName || '',
  ];
}

export function exportPOOpenExcel(state: AppState, onlyOpen: boolean, isTemplate = false) {
  const wb = XLSX.utils.book_new();
  const rows = isTemplate
    ? []
    : computePRGRMetrics(state).filter((r) => (onlyOpen ? r.isOpen : true));
  const aoa: unknown[][] = [PO_OPEN_HEADERS];
  rows.forEach((r) => aoa.push(buildPOOpenRowValues(r)));
  const ws = applyExcelTableStyling(XLSX.utils.aoa_to_sheet(aoa), PO_OPEN_HEADERS, rows.length);
  XLSX.utils.book_append_sheet(wb, ws, onlyOpen || isTemplate ? 'PO_OPEN' : 'PR-GR');
  const fileName = isTemplate
    ? `Template_PO_OPEN_66_Kolom_${state.sohSyncDate}.xlsx`
    : onlyOpen
      ? `Export_PO_OPEN_GAG_${state.sohSyncDate}.xlsx`
      : `Export_PR_GR_GAG_${state.sohSyncDate}.xlsx`;
  XLSX.writeFile(wb, fileName);
}

function normalizeExcelDate(raw: unknown, fallbackDate: string): string {
  return parseAnyDateToIso(raw, fallbackDate);
}

function detectHeaderRowIndex(matrix: unknown[][]): number {
  const maxScan = Math.min(matrix.length, 15);
  let bestIdx = 0;
  let bestScore = -1;
  for (let i = 0; i < maxScan; i++) {
    const row = matrix[i] || [];
    const nonEmptyCells = row.filter((c) => String(c ?? '').trim() !== '');
    if (nonEmptyCells.length < 2) continue;
    const textCells = nonEmptyCells.filter((c) => Number.isNaN(Number(String(c).trim()))).length;
    const score = nonEmptyCells.length * 2 + textCells;
    if (score > bestScore) {
      bestScore = score;
      bestIdx = i;
    }
  }
  return bestIdx;
}

interface FastMatrixSheet {
  headers: string[];
  headerRowIndex: number;
  dataRows: unknown[][];
  colMap: Map<string, number>;
  colPairs: Array<{ upper: string; idx: number }>;
}

function yieldToMainThread(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

function buildFastMatrixSheet(ws: XLSX.WorkSheet): FastMatrixSheet {
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  if (!matrix.length) {
    return { headers: [], headerRowIndex: 0, dataRows: [], colMap: new Map(), colPairs: [] };
  }

  const headerIdx = detectHeaderRowIndex(matrix);
  const rawHeaderRow = matrix[headerIdx] || [];
  const rawHeaders = rawHeaderRow.map((h, colIdx) => {
    const cleaned = String(h ?? '').replace(/\s+/g, ' ').trim();
    return cleaned || `COL_${colIdx + 1}`;
  });

  const colMap = new Map<string, number>();
  const colPairs: Array<{ upper: string; idx: number }> = [];
  const dupCounts: Record<string, number> = Object.create(null);
  rawHeaders.forEach((hdr, cIdx) => {
    const upper = hdr.toUpperCase();
    if (FORBIDDEN_EXCEL_KEYS.has(upper)) return;
    const n = (dupCounts[upper] = (dupCounts[upper] || 0) + 1);
    colMap.set(`${upper}__${n}`, cIdx);
    colMap.set(upper, cIdx);
    colPairs.push({ upper, idx: cIdx });
  });

  const dataRows: unknown[][] = [];
  for (let r = headerIdx + 1; r < matrix.length; r++) {
    const rawRow = matrix[r];
    if (!rawRow || rawRow.length === 0) continue;
    let hasVal = false;
    for (let c = 0; c < rawRow.length; c++) {
      const v = rawRow[c];
      if (v !== '' && v !== null && v !== undefined && String(v).trim() !== '') {
        hasVal = true;
        break;
      }
    }
    if (hasVal) dataRows.push(rawRow);
  }

  return {
    headers: rawHeaders.filter(
      (h, cIdx) => !h.startsWith('COL_') || dataRows.some((r) => String(r[cIdx] ?? '').trim() !== '')
    ),
    headerRowIndex: headerIdx,
    dataRows,
    colMap,
    colPairs,
  };
}

function getMatrixField(
  row: unknown[],
  colMap: Map<string, number>,
  keys: string[]
): string {
  for (let i = 0; i < keys.length; i++) {
    const idx = colMap.get(keys[i].toUpperCase());
    if (idx === undefined) continue;
    const raw = row[idx];
    if (raw !== undefined && raw !== null) {
      const str = String(raw).trim();
      if (str !== '') return str;
    }
  }
  return '';
}

function findPrefixColIdx(
  colPairs: Array<{ upper: string; idx: number }>,
  prefix: string
): number | undefined {
  const up = prefix.toUpperCase();
  const hit = colPairs.find((p) => p.upper.startsWith(up));
  return hit?.idx;
}

export async function inspectExcelWorkbook(file: File): Promise<{
  fileName: string;
  sheets: ExcelSheetInspection[];
}> {
  assertSafeExcelFileSize(file);
  const buf = await file.arrayBuffer();
  await yieldToMainThread();
  const wb = XLSX.read(new Uint8Array(buf), {
    type: 'array',
    cellStyles: false,
    cellFormula: false,
    cellHTML: false,
    cellNF: false,
  });
  const sheets: ExcelSheetInspection[] = wb.SheetNames.map((sheetName) => {
    const ws = wb.Sheets[sheetName];
    const parsed = buildFastMatrixSheet(ws);
    const first = parsed.dataRows[0] || [];
    const sampleRow: Record<string, string> = Object.create(null);
    parsed.headers.forEach((h) => {
      if (FORBIDDEN_EXCEL_KEYS.has(h.toUpperCase())) return;
      const idx = parsed.colMap.get(h.toUpperCase());
      sampleRow[h] = idx !== undefined ? String(first[idx] ?? '') : '';
    });
    return {
      sheetName,
      rowCount: parsed.dataRows.length,
      headerRowIndex: parsed.headerRowIndex + 1,
      headers: parsed.headers,
      sampleRow,
    };
  });
  return { fileName: file.name, sheets };
}

/**
 * Downloads template populated automatically with the active table data
 * and formatted as a filterable Excel Data Table.
 */
export function downloadDatasetTemplate(dataset: DatasetType, state: AppState) {
  const wb = XLSX.utils.book_new();

  if (dataset === 'SOH') {
    const rows: Record<string, unknown>[] = [];
    state.masterParts.forEach((p) => {
      const org = p.organizationCode || p.sohOrg || 'C0013W1';
      const activeVal = p.isActive === false ? 'N' : 'Y';
      const longDesc = p.longDescription || getConsPN(p.itemNumber);
      const baseFields = {
        'Item Number': p.itemNumber,
        Description: p.description,
        'Organization Code': org,
        UoM: p.uom,
        Source: p.source || 'Free SOH',
        'MSR Priority': p.msrPriority || '',
        Remarks: p.remarks || '',
        'Long Description': longDesc,
        Project: p.project || '',
        Task: p.task || '',
        'Serial Number': p.sn || '',
        Active: activeVal,
        'Inventory Item': p.inventoryItemFlag || 'Y',
        'Stock Enabled': p.stockedEnabled || p.stockableFlag || 'Y',
        'Purchasing Enabled': p.purchasingEnabled || p.purchasableFlag || 'Y',
        Transactable: p.transactableFlag || p.transactionEnabled || 'Y',
        'Common Supply': p.commonSupplyProjectDemand || 'Y',
        'Revision Control': p.revisionControlCode || p.revision || '1',
        'List Price': p.listPrice ?? p.unitValue,
        'Purchasing Catalogue': p.purchasingCatalogue || p.catalogue || p.inventoryCatalogue || '',
        'Unit Value': p.unitValue,
        'Valuation Unit': p.valuationUnit || `SGAGCO-${org}`,
        'Last GR Date': p.lastGrDate || '',
        'Last GR Type': p.lastGrType || '',
      };
      const hasHub = (p.oracleSoh || 0) > 0 || (p.startHubwh || 0) > 0;
      const hasBac = (p.oracleBacklogSoh || 0) > 0 || (p.startBacklog || 0) > 0;
      const hasGst = (p.oracleGst01Soh || 0) > 0 || (p.startGst01 || 0) > 0 || Boolean((p.locGst01 || '').trim());
      if (hasHub || (!hasBac && !hasGst)) {
        const hubVal = p.oracleSoh || p.startHubwh || 0;
        rows.push({
          ...baseFields,
          Subinventory: 'HUBWH',
          'Stock-on-Hand': hubVal,
          Locator: p.locHubwh || '',
          'Total Value': hubVal * (Number(p.unitValue) || 0),
        });
      }
      if (hasBac) {
        const bacVal = p.oracleBacklogSoh ?? p.startBacklog ?? 0;
        rows.push({
          ...baseFields,
          Subinventory: 'BACKLOG',
          'Stock-on-Hand': bacVal,
          Locator: p.locBacklog || '',
          'Total Value': bacVal * (Number(p.unitValue) || 0),
        });
      }
      if (hasGst) {
        const gstVal = p.oracleGst01Soh ?? p.startGst01 ?? 0;
        rows.push({
          ...baseFields,
          Subinventory: 'GST01',
          'Stock-on-Hand': gstVal,
          Locator: p.locGst01 || 'GST01',
          'Total Value': gstVal * (Number(p.unitValue) || 0),
        });
      }
    });
    const ws = applyExcelTableStyling(XLSX.utils.json_to_sheet(rows, { header: SOH_HEADERS }), SOH_HEADERS, rows.length);
    XLSX.utils.book_append_sheet(wb, ws, 'SOH');
    XLSX.writeFile(wb, `Template_SOH_GAG_${state.sohSyncDate}.xlsx`);
  } else if (dataset === 'PRGR') {
    const aoa: unknown[][] = [PO_OPEN_HEADERS];
    computePRGRMetrics(state).forEach((r) => {
      aoa.push(buildPOOpenRowValues(r));
    });
    const ws = applyExcelTableStyling(XLSX.utils.aoa_to_sheet(aoa), PO_OPEN_HEADERS, aoa.length - 1);
    XLSX.utils.book_append_sheet(wb, ws, 'PO_OPEN');
    XLSX.writeFile(wb, `Template_PO_OPEN_GAG_${state.sohSyncDate}.xlsx`);
  } else if (dataset === 'ITEM_MASTER') {
    const rows = state.masterParts.map((p) => {
      const sohTotal = (p.oracleSoh || 0) + (p.oracleBacklogSoh || 0) + (p.oracleGst01Soh || 0);
      const subinv = (p.oracleBacklogSoh || 0) > 0 && !(p.oracleSoh || 0)
        ? 'BACKLOG'
        : (p.oracleGst01Soh || 0) > 0 && !(p.oracleSoh || 0)
          ? 'GST01'
          : 'HUBWH';
      const unitVal = Number(p.unitValue) || 0;
      return {
        Organization: p.sohOrg || p.organizationCode || 'C0013W1',
        Item: p.itemNumber,
        Description: p.description,
        Active: p.isActive === false ? 'N' : 'Y',
        Stockable: p.stockableFlag || p.stockedEnabled || 'Y',
        Purchasable: p.purchasableFlag || p.purchasingEnabled || 'Y',
        Transactable: p.transactableFlag || p.transactionEnabled || 'Y',
        Project: p.project || '',
        Task: p.task || '',
        SOH: sohTotal,
        UOM: p.uom,
        'Serial Number': p.sn || '',
        Subinventory: subinv,
        Locator: subinv === 'BACKLOG' ? p.locBacklog || '' : subinv === 'GST01' ? p.locGst01 || 'GST01' : p.locHubwh || '',
        Price: p.listPrice ?? unitVal,
        Catalogue: p.catalogue || p.inventoryCatalogue || getMaterialCat3(p.description),
        Commodity: p.commodity || p.materialCategoryDesc || p.inventoryCatalogue || p.catalogue || '',
        'Value/Item': unitVal,
        'Value Total': p.totalValue ?? sohTotal * unitVal,
        'Valuation Unit': p.valuationUnit || `SGAGCO-${p.sohOrg || 'C0013W1'}`,
        Storage: p.storage || subinv,
        'Last GR': p.lastGrDate || '',
        'Last GR Remark': p.lastGrRemark || p.lastGrType || '',
        Rank: p.rank || '',
        MM: p.mm || '',
        Now: p.nowFlag || '',
        'Aging Last GR': p.agingLastGr ?? '',
        OC: p.oc || '',
        'OC Level': p.ocLevel || '',
        'OC & Rank': p.ocAndRank || '',
        'Move Category': p.moveCategory || '',
      };
    });
    const ws = applyExcelTableStyling(XLSX.utils.json_to_sheet(rows, { header: MASTER_HEADERS }), MASTER_HEADERS, rows.length);
    XLSX.utils.book_append_sheet(wb, ws, 'DATA_MASTER');
    XLSX.writeFile(wb, `Template_DATA_MASTER_GAG_${state.sohSyncDate}.xlsx`);
  } else if (dataset === 'START_STOCK') {
    const yearLabel = (state.sohSyncDate || '2026').slice(0, 4) || '2026';
    const qtyCol = `START QTY ${yearLabel}`;
    const headers = [
      'PART NUMBER',
      'PART NUMBER ALTERNATIV',
      'DESCRIPTION',
      'MATERIAL CATEGORY',
      'SUB INVENTORY',
      'SUB LOCATOR',
      'EQUIPMENT',
      qtyCol,
    ];
    const rows: Record<string, unknown>[] = [];
    state.masterParts.forEach((p) => {
      const base = {
        'PART NUMBER': p.itemNumber,
        'PART NUMBER ALTERNATIV': p.altPartNumber || '',
        DESCRIPTION: p.description,
        'MATERIAL CATEGORY': p.materialCategoryDesc || p.inventoryCatalogue || p.catalogue || '',
        EQUIPMENT: p.equipApplicability || '',
      };
      const hasHubSt = (p.startHubwh || 0) > 0;
      const hasBacSt = (p.startBacklog || 0) > 0;
      const hasGstSt = (p.startGst01 || 0) > 0 || Boolean((p.locGst01 || '').trim());
      if (hasHubSt || (!hasBacSt && !hasGstSt)) {
        rows.push({
          ...base,
          'SUB INVENTORY': 'HUBWH',
          'SUB LOCATOR': p.locHubwh || '',
          [qtyCol]: p.startHubwh || 0,
        });
      }
      if (hasBacSt) {
        rows.push({
          ...base,
          'SUB INVENTORY': 'BACKLOG',
          'SUB LOCATOR': p.locBacklog || '',
          [qtyCol]: p.startBacklog || 0,
        });
      }
      if (hasGstSt) {
        rows.push({
          ...base,
          'SUB INVENTORY': 'GST01',
          'SUB LOCATOR': p.locGst01 || 'GST01',
          [qtyCol]: p.startGst01 || 0,
        });
      }
    });
    const ws = applyExcelTableStyling(XLSX.utils.json_to_sheet(rows, { header: headers }), headers, rows.length);
    XLSX.utils.book_append_sheet(wb, ws, 'STOCK_AWAL_TAHUN');
    XLSX.writeFile(wb, `Template_Stock_Awal_Tahun_${yearLabel}_GAG.xlsx`);
  } else if (dataset === 'EMPLOYEE') {
    const rows = state.masterEmployees.map((e) => ({
      'ID SMAG': e.smagId,
      'ID SMA': e.smaId,
      'NAMA KARYAWAN': e.name,
      DEPT: e.dept,
    }));
    const headers = ['ID SMAG', 'ID SMA', 'NAMA KARYAWAN', 'DEPT'];
    const ws = applyExcelTableStyling(XLSX.utils.json_to_sheet(rows, { header: headers }), headers, rows.length);
    XLSX.utils.book_append_sheet(wb, ws, 'KARYAWAN_SMA');
    XLSX.writeFile(wb, `Template_Master_Karyawan_SMA_${state.sohSyncDate}.xlsx`);
  } else if (dataset === 'EQUIPMENT') {
    const rows = state.masterEquip.map((eq) => ({
      'EQUIP CODE': eq.code,
      'UNIT NUMBER': eq.unitNo,
      'NEW EQ. NUMBER': eq.newEqNo || '',
      'ORACLE NUMBER': eq.oracleNumber || '',
      MODEL: eq.model,
      DEPT: eq.dept || 'PROD',
    }));
    const headers = ['EQUIP CODE', 'UNIT NUMBER', 'NEW EQ. NUMBER', 'ORACLE NUMBER', 'MODEL', 'DEPT'];
    const ws = applyExcelTableStyling(XLSX.utils.json_to_sheet(rows, { header: headers }), headers, rows.length);
    XLSX.utils.book_append_sheet(wb, ws, 'EQUIPMENT');
    XLSX.writeFile(wb, `Template_Equipment_GAG_${state.sohSyncDate}.xlsx`);
  } else if (dataset === 'GR') {
    const rows = state.grTransactions.map((g) => ({
      TANGGAL: g.date,
      'SUB INVENTORY': g.subinv === 'BACWH01' ? 'BACKLOG' : g.subinv,
      'SURAT JALAN': g.suratJalan,
      'PO NUMBER': g.poNumber,
      'MSR NUMBER': g.msrNumber,
      'PR NUMBER': g.prNumber,
      'ITEM NUMBER': g.itemNumber,
      DESCRIPTION: g.description,
      QTY: g.qty,
      UOM: g.uom,
      'UNIT COST': g.price,
      DEPT: g.dept,
      TRANSPORTASI: g.transportasi || '',
      'PROSES BY': g.prosesBy,
    }));
    const headers = [
      'TANGGAL', 'SUB INVENTORY', 'SURAT JALAN', 'PO NUMBER', 'MSR NUMBER', 'PR NUMBER',
      'ITEM NUMBER', 'DESCRIPTION', 'QTY', 'UOM', 'UNIT COST', 'DEPT', 'TRANSPORTASI', 'PROSES BY',
    ];
    const ws = applyExcelTableStyling(XLSX.utils.json_to_sheet(rows, { header: headers }), headers, rows.length);
    XLSX.utils.book_append_sheet(wb, ws, 'GR');
    XLSX.writeFile(wb, `Template_GR_GAG_${state.sohSyncDate}.xlsx`);
  } else if (dataset === 'GI') {
    const rows = state.giTransactions.map((g) => ({
      TANGGAL: g.date,
      SHIFT: g.shift,
      'SUB INVENTORY': g.subinv === 'BACWH01' ? 'BACKLOG' : g.subinv,
      'NO DOKUMEN': g.docNumber,
      DEPT: g.dept,
      'ITEM NUMBER': g.itemNumber,
      DESCRIPTION: g.description,
      QTY: g.qty,
      UOM: g.uom,
      'EQUIP CODE': g.equipCode,
      'UNIT NUMBER': g.equipNumber,
      'ID SMA': g.employeeId,
      'ID SMAG': g.smagId,
      'NAMA KARYAWAN': g.employeeName,
      'PROSES BY': g.prosesBy,
      REMARKS: g.remarks || '',
    }));
    const headers = [
      'TANGGAL', 'SHIFT', 'SUB INVENTORY', 'NO DOKUMEN', 'DEPT', 'ITEM NUMBER',
      'DESCRIPTION', 'QTY', 'UOM', 'EQUIP CODE', 'UNIT NUMBER', 'ID SMA', 'ID SMAG',
      'NAMA KARYAWAN', 'PROSES BY', 'REMARKS',
    ];
    const ws = applyExcelTableStyling(XLSX.utils.json_to_sheet(rows, { header: headers }), headers, rows.length);
    XLSX.utils.book_append_sheet(wb, ws, 'GI');
    XLSX.writeFile(wb, `Template_GI_GAG_${state.sohSyncDate}.xlsx`);
  }
}

export function exportSpecificDataset(dataset: DatasetType, state: AppState) {
  const wb = XLSX.utils.book_new();
  if (dataset === 'SOH') {
    downloadDatasetTemplate('SOH', state);
  } else if (dataset === 'PRGR') {
    downloadDatasetTemplate('PRGR', state);
  } else if (dataset === 'ITEM_MASTER') {
    downloadDatasetTemplate('ITEM_MASTER', state);
  } else if (dataset === 'GR_GI') {
    const grRows = state.grTransactions.map((g) => ({
      ID: g.id,
      TANGGAL: g.date,
      'SUB INVENTORY': g.subinv === 'BACWH01' ? 'BACKLOG' : g.subinv,
      'SURAT JALAN': g.suratJalan,
      'PO NUMBER': g.poNumber,
      'MSR NUMBER': g.msrNumber,
      'PR NUMBER': g.prNumber,
      'ITEM NUMBER': g.itemNumber,
      DESCRIPTION: g.description,
      QTY: g.qty,
      UOM: g.uom,
      'UNIT COST': g.price,
      DEPT: g.dept,
      TRANSPORTASI: g.transportasi || '',
      'PROSES BY': g.prosesBy,
      STATUS: g.status,
    }));
    const giRows = state.giTransactions.map((g) => ({
      ID: g.id,
      TANGGAL: g.date,
      SHIFT: g.shift,
      'SUB INVENTORY': g.subinv === 'BACWH01' ? 'BACKLOG' : g.subinv,
      'NO DOKUMEN': g.docNumber,
      DEPT: g.dept,
      'ITEM NUMBER': g.itemNumber,
      DESCRIPTION: g.description,
      QTY: g.qty,
      UOM: g.uom,
      'EQUIP CODE': g.equipCode,
      'UNIT NUMBER': g.equipNumber,
      'ID SMA': g.employeeId,
      'ID SMAG': g.smagId,
      'NAMA KARYAWAN': g.employeeName,
      'PROSES BY': g.prosesBy,
      REMARKS: g.remarks || '',
      STATUS: g.status,
    }));
    const grWs = applyExcelTableStyling(
      XLSX.utils.json_to_sheet(grRows),
      Object.keys(grRows[0] || { TANGGAL: '' }),
      grRows.length
    );
    const giWs = applyExcelTableStyling(
      XLSX.utils.json_to_sheet(giRows),
      Object.keys(giRows[0] || { TANGGAL: '' }),
      giRows.length
    );
    XLSX.utils.book_append_sheet(wb, grWs, 'GR_LOG');
    XLSX.utils.book_append_sheet(wb, giWs, 'GI_LOG');
    XLSX.writeFile(wb, `Export_GR_GI_GAG_${state.sohSyncDate}.xlsx`);
  } else if (dataset === 'GR') {
    downloadDatasetTemplate('GR', state);
  } else if (dataset === 'GI') {
    downloadDatasetTemplate('GI', state);
  } else if (dataset === 'START_STOCK') {
    downloadDatasetTemplate('START_STOCK', state);
  } else if (dataset === 'EMPLOYEE') {
    downloadDatasetTemplate('EMPLOYEE', state);
  } else if (dataset === 'EQUIPMENT') {
    downloadDatasetTemplate('EQUIPMENT', state);
  } else if (dataset === 'TANDA_TERIMA') {
    const rows = state.tandaTerimaList.flatMap((t) =>
      t.items.map((it) => ({
        'NO TANDA TERIMA': t.docNumber,
        TANGGAL: t.date,
        SHIFT: t.shift,
        DEPT: t.dept,
        PENERIMA: it.unitAndReceiver || t.receiverName,
        'ID SMA': t.receiverSmaId,
        EQUIPMENT: t.equipment,
        'NO MSR': it.msrOrMr || '',
        STOCK: it.stock || 'HUBWH',
        'ITEM NUMBER': it.itemNumber,
        DESCRIPTION: it.description,
        UOM: it.uom,
        QTY: it.qty,
        REMARK: it.notes || t.remarks || '',
        'DISERAHKAN OLEH': t.handedBy,
        STATUS: t.status,
      }))
    );
    const headers = Object.keys(rows[0] || { 'NO TANDA TERIMA': '' });
    const ws = applyExcelTableStyling(XLSX.utils.json_to_sheet(rows), headers, rows.length);
    XLSX.utils.book_append_sheet(wb, ws, 'TANDA_TERIMA');
    XLSX.writeFile(wb, `Export_Tanda_Terima_GAG_${state.sohSyncDate}.xlsx`);
  } else if (dataset === 'LUBRICANT') {
    const lubRows = computeInventoryMatrix(state, 'GST01', true).map((r) => ({
      'ITEM NUMBER': r.itemNumber,
      'CONS PN': r.consPn,
      DESCRIPTION: r.description,
      UOM: r.uom,
      SUBINVENTORY: 'GST01',
      LOCATOR: r.locator,
      'ACTIVE (Y/N)': r.activeFlag,
      'START QTY': r.startQty,
      'IN (GR)': r.inQty,
      'OUT (GI)': r.outQty,
      'SOH FISIK GST01': r.sohFisik,
      'SOH ORACLE GST01': r.oracleSoh,
      'DISC SOH': r.discSoh,
      'DISC CHEK': r.discChek,
      'UNIT VALUE': r.unitValue,
      'TOTAL VALUE (IDR)': r.stockValue,
    }));
    const lubHeaders = Object.keys(
      lubRows[0] || {
        'ITEM NUMBER': '',
        DESCRIPTION: '',
        SUBINVENTORY: 'GST01',
        'SOH FISIK GST01': 0,
        'SOH ORACLE GST01': 0,
      }
    );
    const lubWs = applyExcelTableStyling(XLSX.utils.json_to_sheet(lubRows, { header: lubHeaders }), lubHeaders, lubRows.length);
    XLSX.utils.book_append_sheet(wb, lubWs, 'LUBRICANT_GST01_SOH');

    const lubTxRows = [
      ...state.grTransactions
        .filter((g) => g.status !== 'VOID' && normSubinv(g.subinv) === 'GST01')
        .map((g) => ({
          TIPE: 'GR',
          TANGGAL: g.date,
          SUBINVENTORY: 'GST01',
          DOKUMEN: g.poNumber || g.suratJalan,
          'ITEM NUMBER': g.itemNumber,
          DESCRIPTION: g.description,
          QTY: g.qty,
          UOM: g.uom,
          DEPT: g.dept,
          UNIT: '-',
          PIC: g.prosesBy,
        })),
      ...state.giTransactions
        .filter((g) => g.status !== 'VOID' && normSubinv(g.subinv) === 'GST01')
        .map((g) => ({
          TIPE: 'GI',
          TANGGAL: g.date,
          SUBINVENTORY: 'GST01',
          DOKUMEN: g.docNumber,
          'ITEM NUMBER': g.itemNumber,
          DESCRIPTION: g.description,
          QTY: g.qty,
          UOM: g.uom,
          DEPT: g.dept,
          UNIT: `${g.equipNumber || g.equipCode || '-'} (${g.employeeName})`,
          PIC: g.prosesBy,
        })),
    ].sort((a, b) => b.TANGGAL.localeCompare(a.TANGGAL));
    const txHeaders = Object.keys(
      lubTxRows[0] || { TIPE: '', TANGGAL: '', SUBINVENTORY: 'GST01', 'ITEM NUMBER': '', QTY: 0 }
    );
    const txWs = applyExcelTableStyling(XLSX.utils.json_to_sheet(lubTxRows, { header: txHeaders }), txHeaders, lubTxRows.length);
    XLSX.utils.book_append_sheet(wb, txWs, 'LUBRICANT_MOVEMENT');
    XLSX.writeFile(wb, `Overview_Lubricant_GST01_GAG_${state.sohSyncDate}.xlsx`);
  }
}

export function exportFullWorkbook(state: AppState) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(computeInventoryMatrix(state, 'HUBWH')), 'HUBWH_SOH');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(computeInventoryMatrix(state, 'BACKLOG')), 'BACKLOG_SOH');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(computeInventoryMatrix(state, 'GST01')), 'GST01_LUBRICANT_SOH');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(computePRGRMetrics(state)), 'PR_GR_OPEN_SLA');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(state.grTransactions), 'GR');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(state.giTransactions), 'GI');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(state.masterEmployees), 'KARYAWAN_SMA');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(state.masterEquip), 'EQUIPMENT');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(state.auditLogs), 'AUDIT_LOG');
  XLSX.writeFile(wb, `SCM_Site_GAG_Workbook_${state.sohSyncDate}.xlsx`);
}

function parseExcelNumber(raw: unknown): number {
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : 0;
  const s = String(raw ?? '').replace(/Rp|\s/gi, '').trim();
  if (!s) return 0;
  // Handle "1,221,333.00" (comma thousands, dot decimal) vs "1.221.333,00" (dot thousands, comma decimal)
  const hasComma = s.includes(',');
  const hasDot = s.includes('.');
  let normalized = s;
  if (hasComma && hasDot) {
    normalized = s.lastIndexOf('.') > s.lastIndexOf(',') ? s.replace(/,/g, '') : s.replace(/\./g, '').replace(',', '.');
  } else if (hasComma) {
    normalized = /,\d{3}($|,)/.test(s) ? s.replace(/,/g, '') : s.replace(',', '.');
  }
  const n = Number(normalized);
  return Number.isFinite(n) ? n : 0;
}

function getField(row: Record<string, unknown>, keys: string[]): string {
  for (const key of keys) {
    if (row[key] !== undefined && row[key] !== null && String(row[key]).trim() !== '') {
      return String(row[key]).trim();
    }
    const foundKey = Object.keys(row).find((rk) => rk.trim().toUpperCase() === key.toUpperCase());
    if (foundKey && row[foundKey] !== undefined && row[foundKey] !== null && String(row[foundKey]).trim() !== '') {
      return String(row[foundKey]).trim();
    }
  }
  return '';
}

function pickSheetName(wb: XLSX.WorkBook, dataset: ImportDatasetType, explicitSheetName?: string): string {
  if (explicitSheetName && wb.SheetNames.includes(explicitSheetName)) {
    return explicitSheetName;
  }
  const hints: Record<ImportDatasetType, string[]> = {
    SOH: ['SOH', 'ORACLE', 'STOCK'],
    PRGR: ['PR-GR', 'PRGR', 'PR_GR', 'PO OPEN'],
    ITEM_MASTER: ['CHEK ITEM', 'ITEM MASTER', 'ITEM_MASTER', 'MASTER'],
    START_STOCK: ['START', 'AWAL', 'OPENING', 'BEGIN'],
    EMPLOYEE: ['KARYAWAN', 'EMPLOYEE', 'MANPOWER'],
    EQUIPMENT: ['EQUIP', 'UNIT'],
    GR: ['GR', 'GOOD RECEIVE', 'RECEIVE'],
    GI: ['GI', 'GOOD ISSUED', 'ISSUED'],
  };
  const candidates = hints[dataset] || [];
  for (const hint of candidates) {
    const match = wb.SheetNames.find((s) => s.toUpperCase().includes(hint));
    if (match) return match;
  }
  return wb.SheetNames[0];
}

function cloneAppStateShallow(state: AppState): AppState {
  return {
    ...state,
    signatories: state.signatories ? { ...state.signatories } : undefined,
    users: [...state.users],
    warehouseStaff: [...state.warehouseStaff],
    masterEmployees: state.masterEmployees.map((e) => ({ ...e })),
    masterEquip: state.masterEquip.map((eq) => ({ ...eq })),
    masterParts: state.masterParts.map((p) => ({ ...p })),
    prgrList: [...state.prgrList],
    grTransactions: [...state.grTransactions],
    giTransactions: [...state.giTransactions],
    tandaTerimaList: [...state.tandaTerimaList],
    auditLogs: [...state.auditLogs],
  };
}

function buildPartIndex(parts: AppState['masterParts']) {
  const byItem = new Map<string, AppState['masterParts'][number]>();
  const byLongDesc = new Map<string, AppState['masterParts'][number]>();
  const byAlt = new Map<string, AppState['masterParts'][number]>();
  const byNorm = new Map<string, AppState['masterParts'][number]>();

  const register = (p: AppState['masterParts'][number]) => {
    const kItem = String(p.itemNumber || '').trim().toUpperCase();
    if (kItem) {
      byItem.set(kItem, p);
      const noZero = kItem.replace(/^0+/, '');
      if (noZero && !byNorm.has(noZero)) byNorm.set(noZero, p);
      const cons = getConsPN(kItem).toUpperCase();
      if (cons && !byNorm.has(cons)) byNorm.set(cons, p);
    }
    const kLong = String(p.longDescription || '').trim().toUpperCase();
    if (kLong) byLongDesc.set(kLong, p);
    const kAlt = String(p.altPartNumber || '').trim().toUpperCase();
    if (kAlt) byAlt.set(kAlt, p);
  };

  for (let i = 0; i < parts.length; i++) {
    register(parts[i]);
  }

  const lookup = (code: string, allowAlt = false) => {
    const k = String(code || '').trim().toUpperCase();
    if (!k) return null;
    const direct = byItem.get(k);
    if (direct) return direct;
    if (!allowAlt) return null;
    return (
      byAlt.get(k) ||
      byLongDesc.get(k) ||
      byNorm.get(k.replace(/^0+/, '')) ||
      byNorm.get(getConsPN(k).toUpperCase()) ||
      null
    );
  };

  return { register, lookup, byLongDesc };
}

export async function parseDedicatedImport(
  file: File,
  dataset: ImportDatasetType,
  state: AppState,
  targetSheetName?: string,
  customSyncDate?: string,
  syncStartWithSoh?: boolean,
  onProgress?: (pct: number, message: string) => void
): Promise<{
  nextState: AppState;
  count: number;
  sheetUsed: string;
  deactivatedCount?: number;
  uniqueSkuCount?: number;
  issues: ImportIssue[];
  skippedCount: number;
  limitReached: boolean;
}> {
  onProgress?.(5, `Membaca file ${file.name}...`);
  assertSafeExcelFileSize(file);
  const buf = await file.arrayBuffer();
  await yieldToMainThread();
  onProgress?.(20, `Membuka workbook Excel...`);
  const wb = XLSX.read(new Uint8Array(buf), {
    type: 'array',
    cellStyles: false,
    cellFormula: false,
    cellHTML: false,
    cellNF: false,
  });
  await yieldToMainThread();
  const sheetUsed = pickSheetName(wb, dataset, targetSheetName);
  const sheet = wb.Sheets[sheetUsed];
  onProgress?.(35, `Mengurai baris sheet "${sheetUsed}"...`);
  const { dataRows, colMap, colPairs } = buildFastMatrixSheet(sheet);
  if (!dataRows.length) {
    throw new Error(`Sheet "${sheetUsed}" kosong atau tidak memiliki baris data.`);
  }
  await yieldToMainThread();

  let nextState = cloneAppStateShallow(state);
  const partIndex = buildPartIndex(nextState.masterParts);
  const g = (row: unknown[], keys: string[]) => getMatrixField(row, colMap, keys);
  let count = 0;
  let skippedCount = 0;
  let deactivatedCount = 0;
  let uniqueSkuCount = 0;
  let limitReached = false;
  const issues: ImportIssue[] = [];
  const issueNow = new Date().toLocaleString('id-ID');
  const pushIssue = (rowNo: number, itemOrRef: string, reason: string, severity: ImportIssue['severity'] = 'WARN') => {
    if (issues.length < 300) {
      issues.push({
        id: `ISS-${Date.now()}-${rowNo}-${issues.length}`,
        timestamp: issueNow,
        dataset,
        fileName: file.name,
        rowNo,
        itemOrRef: itemOrRef || '-',
        reason,
        severity,
      });
    }
  };
  const MAX_RECOMMENDED_ROWS = 25000;
  const totalRows = dataRows.length;
  if (totalRows > MAX_RECOMMENDED_ROWS) {
    limitReached = true;
    pushIssue(
      0,
      `${totalRows} Baris`,
      `Jumlah baris melebihi batas nyaman browser (${MAX_RECOMMENDED_ROWS.toLocaleString('id-ID')} baris). Disarankan arsip data lama agar tetap cepat.`,
      'LIMIT'
    );
  }

  if (dataset === 'SOH') {
    const shouldSyncStart = syncStartWithSoh ?? !state.hasStartStock;
    nextState.masterParts.forEach((p) => {
      p.isActive = false;
      p.oracleSoh = 0;
      p.oracleBacklogSoh = 0;
      p.oracleGst01Soh = 0;
      if (shouldSyncStart) {
        p.startHubwh = 0;
        p.startBacklog = 0;
        p.startGst01 = 0;
        p.startUnknown = 0;
      }
    });

    const seenInFile = new Set<string>();
    const syncDateToUse = customSyncDate || nextState.sohSyncDate || new Date().toISOString().slice(0, 10);

    for (let idx = 0; idx < dataRows.length; idx++) {
      if (idx > 0 && idx % 1500 === 0) {
        onProgress?.(40 + Math.round((idx / totalRows) * 55), `Memproses SOH ${idx}/${totalRows}...`);
        await yieldToMainThread();
      }
      const r = dataRows[idx];
      const itemNo = g(r, [
        'Item Number',
        'ITEM NUMBER',
        'ITEM_NUMBER',
        'ITEM CODE',
        'PART NUMBER',
        'Item',
      ]).toUpperCase();
      if (!itemNo) {
        skippedCount++;
        pushIssue(idx + 2, g(r, ['Description', 'DESCRIPTION']).slice(0, 24), 'Item Number kosong — baris dilewati');
        continue;
      }
      const soh = parseExcelNumber(
        g(r, ['Stock-on-Hand', 'STOCK-ON-HAND', 'SoH', 'SOH', 'SOH ORACLE', 'On Hand', 'ON HAND', 'QTY ON HAND', 'QTY', 'ONHAND'])
      );
      const val = parseExcelNumber(g(r, ['Total Value', 'TOTAL VALUE', 'Value Total', 'Value', 'VALUE', 'STOCK VALUE']));
      const unitCostDirect = parseExcelNumber(g(r, ['Unit Value', 'UNIT VALUE', 'Value/Item', 'UNIT COST', 'PRICE']));
      const listPriceVal = parseExcelNumber(g(r, ['List Price', 'LIST PRICE', 'Price', 'PRICE']));
      const desc = g(r, ['Description', 'Item Description', 'DESCRIPTION', 'ITEM DESC']).toUpperCase();
      const longDescCode = g(r, ['Long Description', 'LONG DESCRIPTION']).toUpperCase();
      const cat = g(r, ['Purchasing Catalogue', 'PURCHASING CATALOGUE', 'Catalogue', 'CATALOGUE', 'Category', 'CAT']).toUpperCase();
      const loc = g(r, ['Locator', 'LOCATOR', 'Locator HUBWH', 'BIN']).toUpperCase();
      const uom = g(r, ['Primary UoM', 'UoM', 'UOM', 'Primary UOM']) || 'Ea';
      const rawOrg = g(r, ['Organization Code', 'ORGANIZATION CODE', 'Organization', 'ORGANIZATION', 'Org']).toUpperCase() || 'C0013W1';
      const rawActiveCol = g(r, ['Active', 'ACTIVE', 'ACTIVE (Y/N)']).toUpperCase();
      const rowIsActive = rawActiveCol === 'N' || rawActiveCol === 'NO' || rawActiveCol === 'INACTIVE' ? false : true;
      const rawSubinv = g(r, [
        'Subinventory',
        'SUB INVENTORY',
        'Subinventory Code',
        'Sub Inventory',
        'SUBINV',
        'STOCK',
      ]).toUpperCase();
      const subTarget =
        normSubinv(rawSubinv) === 'BACKLOG'
          ? 'BACKLOG'
          : normSubinv(rawSubinv) === 'GST01'
            ? 'GST01'
            : normSubinv(rawSubinv) === 'UNKNOWN'
              ? 'UNKNOWN'
              : 'HUBWH';

      const computedUnitVal =
        unitCostDirect > 0 ? unitCostDirect : soh > 0 && val > 0 ? Math.round(val / soh) : 0;

      const existing = partIndex.lookup(itemNo, true);
      if (!seenInFile.has(itemNo)) {
        seenInFile.add(itemNo);
        const invFlag = g(r, ['Inventory Item', 'Inventory Item Flag']).toUpperCase() || undefined;
        const stFlag = g(r, ['Stock Enabled', 'Stockable', 'Stocked Enabled']).toUpperCase() || undefined;
        const purFlag = g(r, ['Purchasing Enabled', 'Purchasable']).toUpperCase() || undefined;
        const trFlag = g(r, ['Transactable', 'Transaction Enabled']).toUpperCase() || undefined;
        const ucFlag = g(r, ['Use Cost', 'Use Cost Flag']).toUpperCase() || undefined;
        const commonSup = g(r, ['Common Supply', 'Common Supply Project Demand']).toUpperCase() || undefined;
        const revVal = g(r, ['Revision Control', 'Revision', 'Revision Control Code']) || undefined;
        const projVal = g(r, ['Project']) || undefined;
        const taskVal = g(r, ['Task']) || undefined;
        const snVal = g(r, ['Serial Number', 'SN']) || undefined;
        const valUnit = g(r, ['Valuation Unit']).toUpperCase() || undefined;
        const srcVal = g(r, ['Source', 'SOURCE']) || undefined;
        const msrPrioVal = g(r, ['MSR Priority', 'MSR PRIORITY']) || undefined;
        const remarksVal = g(r, ['Remarks', 'REMARKS']) || undefined;
        const lastGrDateVal = g(r, ['Last GR Date', 'LAST GR DATE']) || undefined;
        const lastGrTypeVal = g(r, ['Last GR Type', 'LAST GR TYPE']) || undefined;

        if (existing) {
          existing.isActive = rowIsActive;
          existing.oracleSoh = subTarget === 'HUBWH' ? soh : 0;
          existing.oracleBacklogSoh = subTarget === 'BACKLOG' ? soh : 0;
          existing.oracleGst01Soh = subTarget === 'GST01' ? soh : 0;
          if (shouldSyncStart) {
            existing.startHubwh = subTarget === 'HUBWH' ? soh : 0;
            existing.startBacklog = subTarget === 'BACKLOG' ? soh : 0;
            existing.startGst01 = subTarget === 'GST01' ? soh : 0;
            existing.startUnknown = subTarget === 'UNKNOWN' ? soh : 0;
          }
          if (subTarget === 'GST01' && existing.locHubwh === '0101A0101' && !existing.startHubwh) {
            existing.locHubwh = '';
          }
          if (desc) existing.description = desc;
          if (cat) existing.catalogue = cat;
          if (loc) {
            if (subTarget === 'BACKLOG') existing.locBacklog = loc;
            else if (subTarget === 'GST01') existing.locGst01 = loc;
            else if (subTarget === 'HUBWH') existing.locHubwh = loc;
          }
          if (uom) existing.uom = uom;
          if (computedUnitVal > 0) existing.unitValue = computedUnitVal;
          existing.sohOrg = rawOrg;
          if (longDescCode) existing.longDescription = longDescCode;
          if (invFlag) existing.inventoryItemFlag = invFlag;
          if (stFlag) existing.stockableFlag = stFlag;
          if (purFlag) existing.purchasableFlag = purFlag;
          if (trFlag) existing.transactableFlag = trFlag;
          if (ucFlag) existing.useCostFlag = ucFlag;
          if (revVal) existing.revision = revVal;
          if (projVal) existing.project = projVal;
          if (taskVal) existing.task = taskVal;
          if (snVal) existing.sn = snVal;
          if (listPriceVal > 0) existing.listPrice = listPriceVal;
          if (val > 0) existing.totalValue = val;
          if (valUnit) existing.valuationUnit = valUnit;
          if (cat) existing.purchasingCatalogue = cat;
          if (commonSup) existing.commonSupplyProjectDemand = commonSup;
          if (srcVal) existing.source = srcVal;
          if (msrPrioVal) existing.msrPriority = msrPrioVal;
          if (remarksVal) existing.remarks = remarksVal;
          if (lastGrDateVal) existing.lastGrDate = lastGrDateVal;
          if (lastGrTypeVal) existing.lastGrType = lastGrTypeVal;
          partIndex.register(existing);
        } else {
          const created: AppState['masterParts'][number] = {
            itemNumber: itemNo,
            description: desc || 'ITEM IMPORT SOH',
            catalogue: cat || getMaterialCat3(desc),
            uom,
            locHubwh: subTarget === 'HUBWH' ? loc || '0101A0101' : '',
            locBacklog: subTarget === 'BACKLOG' ? loc : '',
            locGst01: subTarget === 'GST01' ? loc || 'GST01' : undefined,
            oracleSoh: subTarget === 'HUBWH' ? soh : 0,
            oracleBacklogSoh: subTarget === 'BACKLOG' ? soh : 0,
            oracleGst01Soh: subTarget === 'GST01' ? soh : 0,
            startHubwh: subTarget === 'HUBWH' ? soh : 0,
            startBacklog: subTarget === 'BACKLOG' ? soh : 0,
            startGst01: subTarget === 'GST01' ? soh : 0,
            startUnknown: subTarget === 'UNKNOWN' ? soh : 0,
            unitValue: computedUnitVal,
            isActive: rowIsActive,
            sohOrg: rawOrg,
            organizationCode: rawOrg,
            longDescription: longDescCode || undefined,
            inventoryItemFlag: invFlag,
            stockableFlag: stFlag,
            purchasableFlag: purFlag,
            transactableFlag: trFlag,
            useCostFlag: ucFlag,
            commonSupplyProjectDemand: commonSup,
            revision: revVal,
            project: projVal,
            task: taskVal,
            sn: snVal,
            purchasingCatalogue: cat || undefined,
            listPrice: listPriceVal > 0 ? listPriceVal : undefined,
            totalValue: val > 0 ? val : undefined,
            valuationUnit: valUnit,
            source: srcVal,
            msrPriority: msrPrioVal,
            remarks: remarksVal,
            lastGrDate: lastGrDateVal,
            lastGrType: lastGrTypeVal,
          };
          nextState.masterParts.push(created);
          partIndex.register(created);
        }
      } else if (existing) {
        if (rowIsActive) existing.isActive = true;
        if (subTarget === 'BACKLOG') {
          existing.oracleBacklogSoh = (existing.oracleBacklogSoh || 0) + soh;
          if (shouldSyncStart) existing.startBacklog += soh;
          if (loc && !existing.locBacklog) existing.locBacklog = loc;
        } else if (subTarget === 'GST01') {
          existing.oracleGst01Soh = (existing.oracleGst01Soh || 0) + soh;
          if (shouldSyncStart) existing.startGst01 = (existing.startGst01 || 0) + soh;
          if (loc && !existing.locGst01) existing.locGst01 = loc;
          else if (!existing.locGst01) existing.locGst01 = 'GST01';
        } else if (subTarget === 'UNKNOWN') {
          if (shouldSyncStart) existing.startUnknown += soh;
        } else {
          existing.oracleSoh += soh;
          if (shouldSyncStart) existing.startHubwh += soh;
          if (loc && (!existing.locHubwh || existing.locHubwh === '0101A0101')) existing.locHubwh = loc;
        }
        if (computedUnitVal > 0 && !existing.unitValue) existing.unitValue = computedUnitVal;
        if (val > 0) existing.totalValue = (existing.totalValue || 0) + val;
      }
      count++;
    }

    uniqueSkuCount = seenInFile.size;
    deactivatedCount = nextState.masterParts.filter((p) => p.isActive === false).length;
    nextState.sohSyncDate = syncDateToUse;
    nextState.sohBaselineEpoch = Date.now();
    nextState.sohSourceRowCount = count;

    // Reset existing Lubricant SKUs' opening stock cleanly from fresh Oracle SOH baseline
    if (nextState.lubricantData) {
      const partLookup = new Map(
        nextState.masterParts.map((p) => [String(p.itemNumber || '').trim().toUpperCase(), p])
      );
      nextState.lubricantData = {
        ...nextState.lubricantData,
        skus: nextState.lubricantData.skus.map((s) => {
          const k = String(s.itemNumber || '').trim().toUpperCase();
          const mp = partLookup.get(k);
          if (!mp) return s;
          const oracleQty = computePartLubeOracleSoh(mp);
          return {
            ...s,
            openingDrum: oracleQty,
            oracleSohQty: oracleQty,
          };
        }),
      };
    }
  } else if (dataset === 'PRGR') {
    const syncDateToUse = customSyncDate || nextState.sohSyncDate || new Date().toISOString().slice(0, 10);
    const freshPrgrList: AppState['prgrList'] = [];
    const prgrKeyIndex = new Map<string, number>();

    for (let idx = 0; idx < dataRows.length; idx++) {
      if (idx > 0 && idx % 1500 === 0) {
        onProgress?.(40 + Math.round((idx / totalRows) * 55), `Memproses PR-GR ${idx}/${totalRows}...`);
        await yieldToMainThread();
      }
      const r = dataRows[idx];
      const pr = g(r, ['PR Number', 'PR NUMBER', 'PR NO', 'PR', 'PR_NUMBER']).toUpperCase();
      const po = g(r, ['PO/CR Number', 'PO/CR NUMBER', 'PO Number', 'PO NUMBER', 'PO NO', 'PO', 'PO_NUMBER']).toUpperCase();
      if (!po && !pr) continue;
      const msr = g(r, ['MSR Number', 'MSR NUMBER', 'MSR NO', 'MSR', 'SRO', 'MSR_NUMBER']).toUpperCase();
      const itemNo = g(r, ['Part Number', 'ITEM NUMBER', 'Item Number', 'ITEM CODE', 'ITEM']).toUpperCase();
      const prQtyRaw = g(r, ['PR Line Quantity', 'Qty__1', 'PR Qty', 'QTY PR']);
      const poQtyRaw = g(r, ['PO Line Quantity', 'Qty__2', 'Qty2', 'Qty 2', 'PO Qty', 'QTY PO', 'Qty', 'QTY_PO']);
      const prQtyVal = parseExcelNumber(prQtyRaw);
      const poQtyVal = parseExcelNumber(poQtyRaw);
      const poStatusRaw = g(r, ['PO/CR Line Status', 'PO/CR LINE STATUS', 'PO Status', 'PO STATUS']);
      const poStatusUpper = poStatusRaw.toUpperCase();
      const effectiveQtyPo = poStatusUpper.includes('CANCEL')
        ? 0
        : poQtyRaw !== ''
          ? poQtyVal
          : prQtyVal;
      const recvQtyVal = parseExcelNumber(g(r, ['Total Received Quantity', 'Received Qty', 'RECEIVED QTY', 'Receipt Quantity']));
      const receiptQtyOnly = parseExcelNumber(g(r, ['Receipt Quantity', 'RECEIPT QUANTITY']));
      const outQtyVal = parseExcelNumber(g(r, ['O/S Supply', 'O/S SUPPLY', 'Outstanding Qty', 'OUTSTANDING QTY']));
      const unitCostVal = parseExcelNumber(g(r, ['PO Line Price', 'Unit Cost', 'UNIT COST', 'PRICE', 'UNIT PRICE']));
      const totalValueVal = parseExcelNumber(g(r, ['PO Line Value', 'Value', 'VALUE', 'TOTAL VALUE']));
      const homeCurrVal = parseExcelNumber(g(r, ['Home Currency', 'HOME CURRENCY']));

      const rawApproved = g(r, [
        'PO Approved Date (first)',
        'Approved Date (first time)',
        'Approved Date(first time)',
        'PO Approved Date (revision)',
        'PR Approved Date',
        'Approved Date',
        'APPROVED DATE',
        'PO APPROVED DATE',
        'PO Creation Date',
        'Creation Date__2',
        'DATE',
      ]);

      const msrCreateRaw = g(r, ['MSR Creation Date']);
      const msrAppRaw = g(r, ['MSR Approved Date']);
      const prCreateRaw = g(r, ['PR Creation Date', 'Creation Date__1']);
      const prAppRaw = g(r, ['PR Approved Date']);
      const prAppFirstRaw = g(r, ['PR Approved Date (first)']);
      const needByRaw = g(r, ['Need By Date', 'Ultimate Destination Date']);
      const poCreateRaw = g(r, ['PO Creation Date', 'Creation Date__2']);
      const appFirstRaw = g(r, ['PO Approved Date (first)', 'Approved Date (first time)', 'Approved Date(first time)']);
      const appRevRaw = g(r, ['PO Approved Date (revision)', 'Approved Date (revision)']);
      const dosRaw = g(r, ['Date of Supply']);
      const expDelRaw = g(r, ['Promised Delivery Date', 'Expected Delivery Date']);
      const cancelDateRaw = g(r, ['Canceled Date']);
      const recvDateRaw = g(r, ['Receipt Date', 'RECEIPT DATE', 'GR Date', 'GR DATE']);
      const issuedDateRaw = g(r, ['Issued Date']);

      const newEntry: AppState['prgrList'][number] = {
        poNumber: po || pr,
        msrNumber: msr,
        prNumber: pr,
        itemNumber: itemNo,
        description: g(r, ['Item Description', 'DESCRIPTION', 'LONG DESCRIPTION']).toUpperCase(),
        priority: g(r, ['Priority', 'PRIORITY', 'PRIO']).replace(/[^0-9]/g, '') || '2',
        dept: g(r, ['Department', 'DEPT', 'DEPARTMENT']).toUpperCase() || 'MNTC',
        equip: g(r, ['Equipment', 'EQUIPMENT', 'EQUIP', 'UNIT']).toUpperCase() || 'GENERAL',
        approvedDate: normalizeExcelDate(rawApproved, syncDateToUse),
        qtyPo: effectiveQtyPo,
        cancelQty: parseExcelNumber(g(r, ['Canceled Qty', 'Canceled Quantity', 'CANCEL QTY', 'CANCEL', 'CANCEL_QTY'])),
        unitCost: unitCostVal,
        supplier: g(r, ['Supplier', 'SUPPLIER']).toUpperCase() || undefined,
        remarks: g(r, ['Remarks', 'REMARKS']) || undefined,
        buName: g(r, ['BU Name', 'Bu Name', 'BU NAME']) || undefined,
        msrStatus: g(r, ['MSR Status', 'MSR STATUS']) || undefined,
        msrCreationDate: msrCreateRaw ? normalizeExcelDate(msrCreateRaw, '') : undefined,
        msrApprovedDate: msrAppRaw ? normalizeExcelDate(msrAppRaw, '') : undefined,
        msrType: g(r, ['MSR Type']) || undefined,
        prDesc: g(r, ['PR Description', 'PR Desc', 'PR DESC']) || undefined,
        franco: g(r, ['Franco', 'FRANCO']).toUpperCase() || undefined,
        prQty: prQtyVal || undefined,
        prCreationDate: prCreateRaw ? normalizeExcelDate(prCreateRaw, '') : undefined,
        prApprovedDate: prAppRaw ? normalizeExcelDate(prAppRaw, '') : undefined,
        prApprovedDateFirst: prAppFirstRaw ? normalizeExcelDate(prAppFirstRaw, '') : undefined,
        prLineStatus: g(r, ['PR Line Status']) || undefined,
        ultimateDestDate: needByRaw ? normalizeExcelDate(needByRaw, '') : undefined,
        needByDate: needByRaw ? normalizeExcelDate(needByRaw, '') : undefined,
        deliverToLocation: g(r, ['Deliver To Location', 'Deliver-to-Location']) || undefined,
        requester: g(r, ['Requester']) || undefined,
        top: g(r, ['TOP']) || undefined,
        poStatus: poStatusRaw || undefined,
        uom: g(r, ['UoM', 'UOM']) || undefined,
        totalValue: totalValueVal || undefined,
        currency: g(r, ['Currency']) || undefined,
        homeCurrency: homeCurrVal || undefined,
        buyer: g(r, ['PO Buyer', 'Buyer']) || undefined,
        poCreationDate: poCreateRaw ? normalizeExcelDate(poCreateRaw, '') : undefined,
        approvedDateFirst: appFirstRaw ? normalizeExcelDate(appFirstRaw, '') : undefined,
        approvedDateRevision: appRevRaw ? normalizeExcelDate(appRevRaw, '') : undefined,
        dateOfSupply: dosRaw ? normalizeExcelDate(dosRaw, '') : undefined,
        expectedDeliveryDate: expDelRaw ? normalizeExcelDate(expDelRaw, '') : undefined,
        brand: g(r, ['Brand']) || undefined,
        outstandingQty: Number.isFinite(outQtyVal) ? outQtyVal : undefined,
        canceledDate: cancelDateRaw ? normalizeExcelDate(cancelDateRaw, '') : undefined,
        receivedQtyExcel: recvQtyVal,
        receiptQuantity: receiptQtyOnly || undefined,
        receiptNumber: g(r, ['Receipt Number']) || undefined,
        receiptDate: recvDateRaw ? normalizeExcelDate(recvDateRaw, '') : undefined,
        issuedDate: issuedDateRaw ? normalizeExcelDate(issuedDateRaw, '') : undefined,
        prApproveLeadTime: g(r, ['PR Approve Lead Time']) || undefined,
        poApproveLeadTime: g(r, ['PO Approve Lead Time']) || undefined,
        supplyLeadTime: g(r, ['Supply Lead Time']) || undefined,
        needByToReceiveTotalDays: g(r, ['Need by To Receive Total Days']) || undefined,
        promisedToReceiveTotalDays: g(r, ['Promised To Receive Total Days']) || undefined,
        occuringLeadTime: g(r, ['Occuring Lead Time']) || undefined,
        discountType: g(r, ['Discount Type']) || undefined,
        discount: g(r, ['Discount']) || undefined,
        discountAmount: g(r, ['Discount Amount']) || undefined,
        priceAfterDiscount: g(r, ['Price After Discount']) || undefined,
        valueAfterDiscount: g(r, ['Value After Discount']) || undefined,
        ltPo: g(r, ['LT PO']) || undefined,
        ltGr: g(r, ['LT GR']) || undefined,
        poLineNumber: g(r, ['PO Line Number']) || undefined,
        kpiValuePct: g(r, ['KPI Value (%)']) || undefined,
        receiveToUltimatePct: g(r, ['Receive Date to Ultimate Destination Date (%)']) || undefined,
        receiveToExpectedPct: g(r, ['Receive Date to Expected Delivery Date (%)']) || undefined,
        eta: g(r, ['ESTIMATED_TIME_ARRIVAL2', 'Estimated Time Arrival']) || undefined,
        totalDays: g(r, ['Occuring Lead Time', 'Total Days']) || undefined,
        statusName: g(r, ['Status Name']) || undefined,
        reasonName: g(r, ['Reason Name']) || undefined,
        group: g(r, ['Group']) || undefined,
        expediteName: g(r, ['Expedite Name']) || undefined,
      };

      const dedupeKey = `${newEntry.poNumber}|${itemNo}|${msr}|${pr}`;
      const existingIdx = prgrKeyIndex.get(dedupeKey);
      if (existingIdx !== undefined) {
        freshPrgrList[existingIdx] = newEntry;
      } else {
        prgrKeyIndex.set(dedupeKey, freshPrgrList.length);
        freshPrgrList.push(newEntry);
      }
      count++;
    }

    nextState.prgrList = freshPrgrList;
    nextState.prgrSyncDate = syncDateToUse;
    if (customSyncDate) nextState.sohSyncDate = customSyncDate;
  } else if (dataset === 'ITEM_MASTER') {
    for (let idx = 0; idx < dataRows.length; idx++) {
      if (idx > 0 && idx % 1500 === 0) {
        onProgress?.(40 + Math.round((idx / totalRows) * 55), `Memproses Item Master ${idx}/${totalRows}...`);
        await yieldToMainThread();
      }
      const r = dataRows[idx];
      const explicitItemNo = g(r, ['Item', 'ITEM', 'ITEM NUMBER', 'Item Number', 'PART NUMBER', 'ITEM CODE']).toUpperCase();
      const longDescCode = g(r, ['Long Description', 'LONG DESCRIPTION']).toUpperCase();
      const itemIdVal = g(r, ['Item ID', 'ITEM ID']);
      const orgIdVal = g(r, ['Organization ID', 'ORGANIZATION ID']);
      const orgVal = g(r, ['Organization', 'ORGANIZATION', 'Organization Code']).toUpperCase();
      const desc = g(r, ['Description', 'DESCRIPTION', 'Item Description']).toUpperCase();
      const itemNo = explicitItemNo || longDescCode;
      if (!itemNo) {
        skippedCount++;
        pushIssue(idx + 2, desc.slice(0, 24), 'Kolom Item / Item Number kosong — baris dilewati');
        continue;
      }

      const rawActive = g(r, ['Active', 'ACTIVE (Y/N)', 'ACTIVE', 'STATUS ACTIVE', 'Status', 'STATUS']).toUpperCase();
      const invFlag = g(r, ['Inventory Item Flag', 'Inventory Item']).toUpperCase();
      const parsedActive =
        rawActive === 'N' || rawActive === 'NO' || rawActive === 'NON-ACTIVE' || rawActive === 'INACTIVE' || rawActive === '0'
          ? false
          : rawActive === 'Y' || rawActive === 'YES' || rawActive === 'ACTIVE' || rawActive === '1'
            ? true
            : invFlag === 'N'
              ? false
              : undefined;

      let existing = partIndex.lookup(itemNo, true);
      if (!existing && longDescCode) {
        existing = partIndex.byLongDesc.get(longDescCode) || null;
      }

      const isActive = parsedActive !== undefined ? parsedActive : existing ? existing.isActive !== false : true;
      const listPriceVal = parseExcelNumber(g(r, ['Price', 'PRICE', 'List Price', 'LIST PRICE', 'UNIT VALUE', 'UNIT COST']));
      const valPerItem = parseExcelNumber(g(r, ['Value/Item', 'VALUE/ITEM', 'Unit Value', 'UNIT VALUE']));
      const valTotal = parseExcelNumber(g(r, ['Value Total', 'VALUE TOTAL', 'Total Value', 'TOTAL VALUE']));
      const sohColVal = parseExcelNumber(g(r, ['SOH', 'SoH', 'Stock-on-Hand', 'START HUBWH']));
      const rawSubinv = g(r, ['Subinventory', 'SUBINVENTORY', 'SUB INVENTORY']).toUpperCase();
      const subTarget = rawSubinv ? normSubinv(rawSubinv) : 'HUBWH';
      const locColVal = g(r, ['Locator', 'LOCATOR', 'LOCATOR HUBWH']).toUpperCase();
      const catVal = g(r, ['Catalogue', 'CATALOGUE', 'Material Category', 'Inventory Catalogue']).toUpperCase();
      const commodityVal = g(r, ['Commodity', 'COMMODITY', 'Material Category Description']).toUpperCase();
      const effectiveUnitVal = valPerItem > 0 ? valPerItem : existing?.unitValue || listPriceVal || 0;

      const payload: AppState['masterParts'][number] = {
        itemNumber: existing ? existing.itemNumber : itemNo,
        itemId: itemIdVal || existing?.itemId,
        organizationId: orgIdVal || existing?.organizationId,
        sohOrg: orgVal || existing?.sohOrg,
        description: desc || existing?.description || 'ITEM BARU',
        catalogue: catVal || existing?.catalogue || getMaterialCat3(desc || existing?.description || ''),
        commodity: commodityVal || existing?.commodity,
        uom: g(r, ['UOM', 'UoM', 'Primary UoM']) || existing?.uom || 'Ea',
        locHubwh: subTarget === 'HUBWH' && locColVal ? locColVal : existing?.locHubwh || '0101A0101',
        locBacklog: subTarget === 'BACKLOG' && locColVal ? locColVal : g(r, ['LOCATOR BACKLOG', 'LOCATOR BACWH01']) || existing?.locBacklog || '',
        locGst01: subTarget === 'GST01' && locColVal ? locColVal : existing?.locGst01,
        oracleSoh: sohColVal > 0 && subTarget === 'HUBWH' ? sohColVal : existing ? existing.oracleSoh : 0,
        oracleBacklogSoh: sohColVal > 0 && subTarget === 'BACKLOG' ? sohColVal : existing?.oracleBacklogSoh,
        oracleGst01Soh: sohColVal > 0 && subTarget === 'GST01' ? sohColVal : existing?.oracleGst01Soh,
        startHubwh: existing ? existing.startHubwh : subTarget === 'HUBWH' ? sohColVal : 0,
        startBacklog: existing ? existing.startBacklog : subTarget === 'BACKLOG' ? sohColVal : 0,
        startUnknown: existing ? existing.startUnknown : 0,
        unitValue: effectiveUnitVal,
        totalValue: valTotal > 0 ? valTotal : existing?.totalValue,
        isActive,
        materialCategory: catVal || existing?.materialCategory,
        materialCategoryDesc: commodityVal || existing?.materialCategoryDesc,
        longDescription: longDescCode || existing?.longDescription,
        itemType: g(r, ['Item Type']).toUpperCase() || existing?.itemType,
        organizationCode: orgVal || existing?.organizationCode,
        purchasingCatalogue: g(r, ['Purchasing Catalogue']).toUpperCase() || catVal || existing?.purchasingCatalogue,
        inventoryCatalogue: g(r, ['Inventory Catalogue']).toUpperCase() || catVal || existing?.inventoryCatalogue,
        costingCatalogue: g(r, ['Costing Catalogue']).toUpperCase() || existing?.costingCatalogue,
        listPrice: listPriceVal || existing?.listPrice,
        statusText: g(r, ['Status']) || existing?.statusText || (isActive ? 'Active' : 'Inactive'),
        stockableFlag: g(r, ['Stockable', 'Stocked Enabled']).toUpperCase() || existing?.stockableFlag,
        stockedEnabled: g(r, ['Stockable', 'Stocked Enabled']) || existing?.stockedEnabled,
        inventoryAssetValue: g(r, ['Inventory Asset Value']) || existing?.inventoryAssetValue,
        purchasableFlag: g(r, ['Purchasable', 'Purchasing Enabled']).toUpperCase() || existing?.purchasableFlag,
        purchasingEnabled: g(r, ['Purchasing Enabled', 'Purchasable']).toUpperCase() || existing?.purchasingEnabled,
        allowItemDescUpdate: g(r, ['Allow Item Desc Update']).toUpperCase() || existing?.allowItemDescUpdate,
        inventoryItemFlag: invFlag || existing?.inventoryItemFlag,
        costingEnabled: g(r, ['Costing Enabled']).toUpperCase() || existing?.costingEnabled,
        transactableFlag: g(r, ['Transactable', 'Transaction Enabled']).toUpperCase() || existing?.transactableFlag,
        transactionEnabled: g(r, ['Transaction Enabled', 'Transactable']).toUpperCase() || existing?.transactionEnabled,
        commonSupplyProjectDemand: g(r, ['Common Supply Project Demand']).toUpperCase() || existing?.commonSupplyProjectDemand,
        revisionControlCode: g(r, ['Revision Control Code']) || existing?.revisionControlCode,
        project: g(r, ['Project', 'PROJECT']) || existing?.project,
        task: g(r, ['Task', 'TASK']) || existing?.task,
        sn: g(r, ['Serial Number', 'SN']) || existing?.sn,
        valuationUnit: g(r, ['Valuation Unit', 'VALUATION UNIT']).toUpperCase() || existing?.valuationUnit,
        storage: g(r, ['Storage', 'STORAGE']).toUpperCase() || existing?.storage,
        lastGrDate: g(r, ['Last GR', 'LAST GR', 'Last GR Date']) || existing?.lastGrDate,
        lastGrRemark: g(r, ['Last GR Remark', 'LAST GR REMARK', 'Last GR Type']) || existing?.lastGrRemark,
        rank: g(r, ['Rank', 'RANK']) || existing?.rank,
        mm: g(r, ['MM']) || existing?.mm,
        nowFlag: g(r, ['Now', 'NOW']) || existing?.nowFlag,
        agingLastGr: g(r, ['Aging Last GR', 'AGING LAST GR']) || existing?.agingLastGr,
        oc: g(r, ['OC']) || existing?.oc,
        ocLevel: g(r, ['OC Level', 'OC LEVEL']) || existing?.ocLevel,
        ocAndRank: g(r, ['OC & Rank', 'OC & RANK']) || existing?.ocAndRank,
        moveCategory: g(r, ['Move Category', 'MOVE CATEGORY']).toUpperCase() || existing?.moveCategory,
      };
      if (existing) {
        Object.assign(existing, payload);
        partIndex.register(existing);
      } else {
        nextState.masterParts.push(payload);
        partIndex.register(payload);
      }
      count++;
    }
  } else if (dataset === 'START_STOCK') {
    const seenStart = new Set<string>();
    const dynStartCol = findPrefixColIdx(colPairs, 'START QTY');

    for (let idx = 0; idx < dataRows.length; idx++) {
      if (idx > 0 && idx % 1500 === 0) {
        onProgress?.(40 + Math.round((idx / totalRows) * 55), `Memproses Start Stock ${idx}/${totalRows}...`);
        await yieldToMainThread();
      }
      const r = dataRows[idx];
      const partNo = g(r, ['PART NUMBER', 'Part Number', 'ITEM NUMBER', 'Item Number']).toUpperCase();
      if (!partNo) continue;
      const altPn = g(r, ['PART NUMBER ALTERNATIV', 'PART NUMBER ALTERNATIVE', 'ALT PART NUMBER']).toUpperCase();
      const desc = g(r, ['DESCRIPTION', 'Description', 'Item Description']).toUpperCase();
      const matCat = g(r, ['MATERIAL CATEGORY', 'Material Category', 'CATALOGUE']).toUpperCase();
      const rawSubinv = g(r, ['SUB INVENTORY', 'Subinventory', 'SUBINV']).toUpperCase() || 'HUBWH';
      const normSub = normSubinv(rawSubinv);
      const subTarget =
        normSub === 'BACKLOG'
          ? 'BACKLOG'
          : normSub === 'GST01'
            ? 'GST01'
            : normSub === 'UNKNOWN'
              ? 'UNKNOWN'
              : 'HUBWH';
      const subLoc = g(r, ['SUB LOCATOR', 'LOCATOR', 'Locator']).toUpperCase();
      const equipApp = g(r, ['EQUIPMENT', 'Equipment']).toUpperCase();

      const rawDynVal = dynStartCol !== undefined ? r[dynStartCol] : undefined;
      const startQty = parseExcelNumber(
        rawDynVal !== undefined && String(rawDynVal).trim() !== ''
          ? rawDynVal
          : g(r, ['START QTY 2026', 'START QTY', 'START'])
      );

      let existing = partIndex.lookup(partNo, true);
      if (!existing && altPn) existing = partIndex.lookup(altPn, true);

      const rowKey = `${partNo}__${subTarget}`;
      const alreadySeenSub = seenStart.has(rowKey);
      seenStart.add(rowKey);

      if (existing) {
        if (desc && !existing.description) existing.description = desc;
        if (altPn) existing.altPartNumber = altPn;
        if (matCat) existing.materialCategoryDesc = matCat;
        if (equipApp) existing.equipApplicability = equipApp;
        if (subTarget === 'BACKLOG') {
          existing.startBacklog = alreadySeenSub ? existing.startBacklog + startQty : startQty;
          if (subLoc) existing.locBacklog = subLoc;
        } else if (subTarget === 'GST01') {
          existing.startGst01 = alreadySeenSub ? (existing.startGst01 || 0) + startQty : startQty;
          if (subLoc) existing.locGst01 = subLoc;
          else if (!existing.locGst01) existing.locGst01 = 'GST01';
        } else if (subTarget === 'UNKNOWN') {
          existing.startUnknown = alreadySeenSub ? existing.startUnknown + startQty : startQty;
        } else {
          existing.startHubwh = alreadySeenSub ? existing.startHubwh + startQty : startQty;
          if (subLoc) existing.locHubwh = subLoc;
        }
        partIndex.register(existing);
      } else {
        const created: AppState['masterParts'][number] = {
          itemNumber: partNo,
          altPartNumber: altPn || undefined,
          description: desc || 'ITEM START STOCK',
          catalogue: getMaterialCat3(matCat || desc),
          materialCategoryDesc: matCat || undefined,
          uom: 'Ea',
          locHubwh: subTarget === 'HUBWH' ? subLoc || '0101A0101' : '',
          locBacklog: subTarget === 'BACKLOG' ? subLoc : '',
          locGst01: subTarget === 'GST01' ? subLoc || 'GST01' : undefined,
          oracleSoh: 0,
          oracleBacklogSoh: 0,
          oracleGst01Soh: 0,
          startHubwh: subTarget === 'HUBWH' ? startQty : 0,
          startBacklog: subTarget === 'BACKLOG' ? startQty : 0,
          startGst01: subTarget === 'GST01' ? startQty : 0,
          startUnknown: subTarget === 'UNKNOWN' ? startQty : 0,
          unitValue: 0,
          equipApplicability: equipApp || undefined,
          isActive: true,
        };
        nextState.masterParts.push(created);
        partIndex.register(created);
      }
      count++;
    }
    nextState.hasStartStock = true;
  } else if (dataset === 'EMPLOYEE') {
    dataRows.forEach((r) => {
      const smaId = g(r, ['ID SMA', 'EMPLOYEE ID', 'SMA ID']).toUpperCase();
      const name = g(r, ['NAMA KARYAWAN', 'EMPLOYEE NAME', 'NAMA']).toUpperCase();
      if (!smaId || !name) return;
      const smagId = g(r, ['ID SMAG', 'SMAG ID']).toUpperCase();
      const dept = g(r, ['DEPT', 'DEPARTMENT']).toUpperCase() || 'MNTC';
      const idx = nextState.masterEmployees.findIndex((x) => x.smaId.toUpperCase() === smaId);
      if (idx >= 0) nextState.masterEmployees[idx] = { smagId, smaId, name, dept };
      else nextState.masterEmployees.push({ smagId, smaId, name, dept });
      count++;
    });
  } else if (dataset === 'EQUIPMENT') {
    dataRows.forEach((r) => {
      const code = g(r, ['EQUIP CODE', 'CODE', 'EQUIPMENT CODE']).toUpperCase();
      const unitNo = g(r, ['UNIT NUMBER', 'UNIT', 'EQUIP', 'EQ. NUMBER', 'EQ NUMBER']).toUpperCase();
      const newEqNo = g(r, ['NEW EQ. NUMBER', 'NEW EQ NUMBER', 'NEW UNIT NUMBER', 'NEW EQ']).toUpperCase();
      const oracleNumber = g(r, ['ORACLE NUMBER', 'ORACLE NO', 'ORACLE']).toUpperCase();
      if (!code && !unitNo && !newEqNo && !oracleNumber) return;
      const model = g(r, ['MODEL', 'TYPE', 'DESCRIPTION']).toUpperCase() || 'HEAVY EQUIPMENT';
      const dept = g(r, ['DEPT', 'DEPARTMENT']).toUpperCase() || 'PROD';
      const finalCode = code || oracleNumber || unitNo || newEqNo;
      const finalUnit = unitNo || newEqNo || code;
      const idx = nextState.masterEquip.findIndex(
        (x) => x.code.toUpperCase() === finalCode || x.unitNo.toUpperCase() === finalUnit
      );
      const equipRecord = {
        code: finalCode,
        unitNo: finalUnit,
        model,
        dept,
        newEqNo: newEqNo || undefined,
        oracleNumber: oracleNumber || undefined,
      };
      if (idx >= 0) nextState.masterEquip[idx] = equipRecord;
      else nextState.masterEquip.push(equipRecord);
      count++;
    });
  } else if (dataset === 'GR') {
    const nowEpoch = Date.now();
    dataRows.forEach((r, idx) => {
      const itemNo = g(r, ['ITEM NUMBER', 'Item Number', 'ITEM']).toUpperCase();
      const qty = parseExcelNumber(g(r, ['QTY', 'QTY GR', 'QUANTITY']));
      if (!itemNo || qty <= 0) {
        skippedCount++;
        pushIssue(idx + 2, itemNo || '-', !itemNo ? 'Item Number GR kosong' : `Qty GR tidak valid (${qty})`);
        return;
      }
      const part = partIndex.lookup(itemNo);
      if (!part) {
        pushIssue(idx + 2, itemNo, 'Item GR belum ada di Data Master (tetap disimpan)', 'WARN');
      }
      const rawSubinv = g(r, ['SUB INVENTORY', 'SUBINV', 'SUBINVENTORY', 'STOCK']).toUpperCase() || 'HUBWH';
      const subinv = normSubinv(rawSubinv);
      const dateStr = normalizeExcelDate(g(r, ['TANGGAL', 'DATE', 'GR DATE']), nextState.sohSyncDate);
      const entry: GRTransaction = {
        id: g(r, ['ID']) || `GR-IMP-${nowEpoch}-${idx}`,
        date: dateStr,
        subinv,
        suratJalan: g(r, ['SURAT JALAN', 'SJ', 'DO NUMBER', 'SURAT_JALAN']).toUpperCase() || '-',
        poNumber: g(r, ['PO NUMBER', 'PO', 'PO_NUMBER']).toUpperCase() || '-',
        msrNumber: g(r, ['MSR NUMBER', 'MSR', 'SRO']).toUpperCase() || '-',
        prNumber: g(r, ['PR NUMBER', 'PR']).toUpperCase() || '-',
        itemNumber: itemNo,
        description:
          g(r, ['DESCRIPTION', 'ITEM DESCRIPTION', 'LONG DESCRIPTION']).toUpperCase() ||
          part?.description ||
          'ITEM RECEIVE',
        qty,
        uom: g(r, ['UOM', 'PRIMARY UOM']) || part?.uom || 'Ea',
        price: parseExcelNumber(g(r, ['UNIT COST', 'PRICE', 'UNIT PRICE'])) || part?.unitValue || 0,
        dept: g(r, ['DEPT', 'DEPARTMENT']).toUpperCase() || 'MNTC',
        transportasi: g(r, ['TRANSPORTASI', 'TRANSPORT', 'EKSPEDISI']).toUpperCase() || 'DARAT',
        prosesBy: g(r, ['PROSES BY', 'PIC', 'OPERATOR']).toUpperCase() || 'MUH. RISAL',
        supplier: g(r, ['SUPPLIER']).toUpperCase() || undefined,
        equipment: g(r, ['EQUIPMENT', 'EQUIP']).toUpperCase() || undefined,
        tankCode: g(r, ['TANGKI', 'TANK', 'STORAGE RECEIVE']).toUpperCase() || undefined,
        priority: g(r, ['PRIORITY']).replace(/[^0-9]/g, '') || undefined,
        receiptNumber: g(r, ['RECEIPT NUMBER', 'RECEIPT']).toUpperCase() || undefined,
        status: 'ACTIVE',
        createdEpoch: nowEpoch + idx,
      };
      nextState.grTransactions.unshift(entry);
      nextState = syncGRTransactionToState(nextState, entry).nextState;
      count++;
    });
  } else if (dataset === 'GI') {
    const nowEpoch = Date.now();
    dataRows.forEach((r, idx) => {
      const itemNo = g(r, ['ITEM NUMBER', 'Item Number', 'ITEM']).toUpperCase();
      const qty = parseExcelNumber(g(r, ['QTY', 'QTY GI', 'QUANTITY']));
      if (!itemNo || qty <= 0) {
        skippedCount++;
        pushIssue(idx + 2, itemNo || '-', !itemNo ? 'Item Number GI kosong' : `Qty GI tidak valid (${qty})`);
        return;
      }
      const part = partIndex.lookup(itemNo);
      if (!part) {
        pushIssue(idx + 2, itemNo, 'Item GI belum ada di Data Master (tetap disimpan)', 'WARN');
      }
      const rawSubinv = g(r, ['SUB INVENTORY', 'SUBINV', 'SUBINVENTORY', 'STOCK']).toUpperCase() || 'HUBWH';
      const subinv = normSubinv(rawSubinv);
      const dateStr = normalizeExcelDate(g(r, ['TANGGAL', 'DATE', 'GI DATE']), nextState.sohSyncDate);
      const entry: GITransaction = {
        id: g(r, ['ID']) || `GI-IMP-${nowEpoch}-${idx}`,
        date: dateStr,
        month: dateStr.slice(0, 7),
        shift: g(r, ['SHIFT']).toUpperCase() || 'MORNING SHIFT',
        subinv,
        docNumber: g(r, ['NO DOKUMEN', 'DOC NUMBER', 'MSR NUMBER', 'NO MSR', 'MR NUMBER', 'NO MR']).toUpperCase() || '-',
        dept: g(r, ['DEPT', 'DEPARTMENT']).toUpperCase() || 'MNTC',
        itemNumber: itemNo,
        description:
          g(r, ['DESCRIPTION', 'ITEM DESCRIPTION', 'LONG DESCRIPTION']).toUpperCase() ||
          part?.description ||
          'ITEM ISSUED',
        qty,
        uom: g(r, ['UOM', 'PRIMARY UOM']) || part?.uom || 'Ea',
        equipCode: g(r, ['EQUIP CODE', 'EQUIPMENT', 'EQUIPMENT NO']).toUpperCase() || 'GENERAL',
        equipNumber: g(r, ['UNIT NUMBER', 'UNIT', 'EQUIP NUMBER', 'EQUIPMENT NO']).toUpperCase() || 'GENERAL',
        employeeId: g(r, ['ID SMA', 'EMPLOYEE ID']).toUpperCase() || '-',
        smagId: g(r, ['ID SMAG', 'SMAG ID']).toUpperCase() || '-',
        employeeName: g(r, ['NAMA KARYAWAN', 'PENERIMA', 'EMPLOYEE NAME']).toUpperCase() || '-',
        prosesBy: g(r, ['PROSES BY', 'PIC', 'OPERATOR']).toUpperCase() || 'MUH. RISAL',
        woNumber: g(r, ['WO NUMBER', 'WO']).toUpperCase() || undefined,
        tankCode: g(r, ['TANGKI', 'TANK', 'STORAGE LOCATION']).toUpperCase() || undefined,
        transactionType: g(r, ['TRANSACTION TYPE']) || undefined,
        remarks: g(r, ['REMARKS', 'REMARK', 'KETERANGAN', 'CATATAN']).toUpperCase() || undefined,
        status: 'ACTIVE',
        createdEpoch: nowEpoch + idx,
      };
      nextState.giTransactions.unshift(entry);
      nextState = syncGITransactionToState(nextState, entry).nextState;
      count++;
    });
  }

  if (dataset !== 'EMPLOYEE' && dataset !== 'EQUIPMENT') {
    nextState = reconcileAllModulesByItemNumber(nextState);
  }

  onProgress?.(100, `Selesai memproses ${count} baris.`);
  return { nextState, count, sheetUsed, deactivatedCount, uniqueSkuCount, issues, skippedCount, limitReached };
}

