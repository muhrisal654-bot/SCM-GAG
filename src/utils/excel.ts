import * as XLSX from 'xlsx';
import type { AppState, GITransaction, GRTransaction } from '../types/warehouse';
import {
  computeInventoryMatrix,
  computePRGRMetrics,
  findPart,
  getConsPN,
  getMaterialCat3,
  normSubinv,
  parseAnyDateToIso,
} from '../data/defaults';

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

function applyExcelTableStyling(ws: XLSX.WorkSheet, headers: string[], rowCount: number) {
  if (headers.length > 0) {
    const lastCol = XLSX.utils.encode_col(headers.length - 1);
    const lastRow = Math.max(1, rowCount + 1);
    ws['!autofilter'] = { ref: `A1:${lastCol}${lastRow}` };
    ws['!cols'] = headers.map((h) => ({ wch: Math.max(15, h.length + 5) }));
  }
  return ws;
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
  const dupCounts: Record<string, number> = {};
  rawHeaders.forEach((hdr, cIdx) => {
    const upper = hdr.toUpperCase();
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
    const sampleRow: Record<string, string> = {};
    parsed.headers.forEach((h) => {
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
    const headers = [
      'Organization', 'Item Number', 'Description', 'Long Description', 'Inventory Item',
      'Active', 'Stockable', 'Purchasable', 'Transactable', 'Use Cost', 'Revision',
      'Project', 'Task', 'SoH', 'SN', 'UoM', 'Locator', 'Subinventory',
      'List Price', 'Catalogue', 'Unit Value', 'Total Value', 'Valuation Unit',
    ];
    const rows: Record<string, unknown>[] = [];
    state.masterParts.forEach((p) => {
      const org = p.sohOrg || 'C0013W1';
      const activeVal = p.isActive === false ? 'N' : 'Y';
      const longDesc = p.longDescription || getConsPN(p.itemNumber);
      const baseFields = {
        Organization: org,
        'Item Number': p.itemNumber,
        Description: p.description,
        'Long Description': longDesc,
        'Inventory Item': p.inventoryItemFlag || 'Y',
        Active: activeVal,
        Stockable: p.stockableFlag || 'Y',
        Purchasable: p.purchasableFlag || 'Y',
        Transactable: p.transactableFlag || 'Y',
        'Use Cost': p.useCostFlag || 'Y',
        Revision: p.revision || '1',
        Project: p.project || '',
        Task: p.task || '',
        SN: p.sn || '',
        UoM: p.uom,
        'List Price': p.listPrice ?? p.unitValue,
        Catalogue: p.catalogue || p.inventoryCatalogue || getMaterialCat3(p.description),
        'Unit Value': p.unitValue,
        'Valuation Unit': p.valuationUnit || `SGAGCO-${org}`,
      };
      const hasHub = (p.oracleSoh || 0) > 0 || (p.startHubwh || 0) > 0;
      const hasBac = (p.oracleBacklogSoh || 0) > 0 || (p.startBacklog || 0) > 0;
      const hasGst = (p.oracleGst01Soh || 0) > 0 || (p.startGst01 || 0) > 0 || Boolean((p.locGst01 || '').trim());
      if (hasHub || (!hasBac && !hasGst)) {
        const hubVal = p.oracleSoh || p.startHubwh || 0;
        rows.push({
          ...baseFields,
          SoH: hubVal,
          Locator: p.locHubwh || '',
          Subinventory: 'HUBWH',
          'Total Value': hubVal * (Number(p.unitValue) || 0),
        });
      }
      if (hasBac) {
        const bacVal = p.oracleBacklogSoh ?? p.startBacklog ?? 0;
        rows.push({
          ...baseFields,
          SoH: bacVal,
          Locator: p.locBacklog || '',
          Subinventory: 'BACKLOG',
          'Total Value': bacVal * (Number(p.unitValue) || 0),
        });
      }
      if (hasGst) {
        const gstVal = p.oracleGst01Soh ?? p.startGst01 ?? 0;
        rows.push({
          ...baseFields,
          SoH: gstVal,
          Locator: p.locGst01 || 'GST01',
          Subinventory: 'GST01',
          'Total Value': gstVal * (Number(p.unitValue) || 0),
        });
      }
    });
    const ws = applyExcelTableStyling(XLSX.utils.json_to_sheet(rows, { header: headers }), headers, rows.length);
    XLSX.utils.book_append_sheet(wb, ws, 'SOH_ORACLE');
    XLSX.writeFile(wb, `Template_SOH_ORACLE_GAG_${state.sohSyncDate}.xlsx`);
  } else if (dataset === 'PRGR') {
    const headers = [
      'Bu Name', 'PR Number', 'MSR Number', 'MSR Status', 'MSR Creation Date', 'MSR Approved Date', 'MSR Type',
      'Part Number', 'Item Description', 'PR Desc', 'Franco', 'Qty', 'Creation Date', 'Approved Date', 'PR Line Status',
      'Priority', 'Ultimate Destination Date', 'Deliver-to-Location', 'Requester', 'Equipment', 'Department',
      'PO Number', 'Supplier', 'TOP', 'PO Status', 'Qty', 'UoM', 'Unit Cost', 'Value', 'Currency', 'Home Currency',
      'Buyer', 'Creation Date', 'Approved Date (first time)', 'Approved Date (revision)', 'Date of Supply',
      'Expected Delivery Date', 'Brand', 'Outstanding Qty', 'Canceled Quantity', 'Canceled Date', 'Received Qty',
      'Receipt Number', 'Receipt Date', 'Issued Date', 'PR Approve Lead Time', 'PO Approve Lead Time',
      'Supply Lead Time', 'KPI Value (%)', 'Receive Date to Ultimate Destination Date (%)',
      'Receive Date to Expected Delivery Date (%)', 'Estimated Time Arrival', 'Total Days',
    ];
    const aoa: unknown[][] = [headers];
    computePRGRMetrics(state).forEach((r) => {
      aoa.push([
        r.buName || 'SMA_GAG',
        r.prNumber || '',
        r.msrNumber || '',
        r.msrStatus || (r.poNumber ? 'Closed' : 'PR Processed'),
        r.msrCreationDate || r.approvedDate || '',
        r.msrApprovedDate || r.approvedDate || '',
        r.msrType || 'Regular',
        r.itemNumber || '',
        r.description || '',
        r.prDesc || r.remarks || '',
        r.franco || 'GAG',
        r.prQty ?? r.qtyPo,
        r.prCreationDate || r.approvedDate || '',
        r.approvedDate || '',
        r.prLineStatus || 'APPROVED',
        r.priority || '',
        r.ultimateDestDate || r.approvedDate || '',
        r.deliverToLocation || 'GAG - C0013W1',
        r.requester || 'INV GAG LOGISTIC',
        r.equip || 'GENERAL',
        r.dept || 'MNTC',
        r.poNumber || '',
        r.supplier || '-',
        r.top || '60 Hari',
        r.poStatus || (r.isOpen ? 'OPEN' : 'CLOSED'),
        r.qtyPo,
        r.uom || 'Each',
        r.unitCost,
        r.totalValue ?? r.qtyPo * r.unitCost,
        r.currency || 'IDR',
        r.homeCurrency ?? r.qtyPo * r.unitCost,
        r.buyer || '',
        r.poCreationDate || r.approvedDate || '',
        r.approvedDateFirst || r.approvedDate || '',
        r.approvedDateRevision || '',
        r.dateOfSupply || '',
        r.expectedDeliveryDate || '',
        r.brand || '',
        r.realQtyOpen,
        r.cancelQty || 0,
        r.canceledDate || '',
        r.receivedQty,
        r.receiptNumber || '',
        r.receiptDate || '',
        r.issuedDate || '',
        r.prApproveLeadTime ?? 0,
        r.poApproveLeadTime ?? 0,
        r.supplyLeadTime ?? r.actualLeadDays,
        r.kpiValuePct ?? '%',
        r.receiveToUltimatePct ?? '%',
        r.receiveToExpectedPct ?? '%',
        r.eta || '',
        r.totalDays ?? r.actualLeadDays,
      ]);
    });
    const ws = applyExcelTableStyling(XLSX.utils.aoa_to_sheet(aoa), headers, aoa.length - 1);
    XLSX.utils.book_append_sheet(wb, ws, 'PR-GR');
    XLSX.writeFile(wb, `Template_PR_GR_GAG_${state.sohSyncDate}.xlsx`);
  } else if (dataset === 'ITEM_MASTER') {
    const headers = [
      'Item ID', 'Organization ID', 'CONS PN', 'Item Number',
      'Description', 'Material Category', 'Material Category Description', 'Long Description', 'Primary UoM',
      'Item Type', 'Organization Code', 'Purchasing Catalogue', 'Inventory Catalogue', 'Costing Catalogue',
      'List Price', 'Status', 'Stocked Enabled', 'Inventory Asset Value', 'Purchasing Enabled',
      'Allow Item Desc Update', 'Inventory Item Flag', 'Costing Enabled', 'Transaction Enabled',
      'Common Supply Project Demand', 'Revision Control Code', 'ACTIVE (Y/N)',
    ];
    const rows = state.masterParts.map((p) => ({
      'Item ID': p.itemId || '',
      'Organization ID': p.organizationId || '300000004744115',
      'CONS PN': getConsPN(p.itemNumber),
      'Item Number': p.itemNumber,
      Description: p.description,
      'Material Category': p.materialCategory || p.catalogue || getMaterialCat3(p.description),
      'Material Category Description': p.materialCategoryDesc || p.inventoryCatalogue || p.catalogue || 'SPARE PARTS',
      'Long Description': p.longDescription || getConsPN(p.itemNumber),
      'Primary UoM': p.uom,
      'Item Type': p.itemType || p.catalogue || getMaterialCat3(p.description),
      'Organization Code': p.organizationCode || 'SMIO',
      'Purchasing Catalogue': p.purchasingCatalogue || 'SPARE PARTS/CONSUMABLES',
      'Inventory Catalogue': p.inventoryCatalogue || p.catalogue || 'SPARE PARTS/CONSUMABLES',
      'Costing Catalogue': p.costingCatalogue || 'CONSUMABLE VALUATED',
      'List Price': p.listPrice ?? p.unitValue,
      Status: p.statusText || (p.isActive === false ? 'Inactive' : 'Active'),
      'Stocked Enabled': p.stockedEnabled || 'Yes',
      'Inventory Asset Value': p.inventoryAssetValue || 'Yes',
      'Purchasing Enabled': p.purchasingEnabled || 'Y',
      'Allow Item Desc Update': p.allowItemDescUpdate || 'Y',
      'Inventory Item Flag': p.inventoryItemFlag || 'Y',
      'Costing Enabled': p.costingEnabled || 'Y',
      'Transaction Enabled': p.transactionEnabled || 'Y',
      'Common Supply Project Demand': p.commonSupplyProjectDemand || 'Y',
      'Revision Control Code': p.revisionControlCode || p.revision || '1',
      'ACTIVE (Y/N)': p.isActive === false ? 'N' : 'Y',
    }));
    const ws = applyExcelTableStyling(XLSX.utils.json_to_sheet(rows, { header: headers }), headers, rows.length);
    XLSX.utils.book_append_sheet(wb, ws, 'ITEM MASTER');
    XLSX.writeFile(wb, `Template_ITEM_MASTER_GAG_${state.sohSyncDate}.xlsx`);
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
    }));
    const headers = [
      'TANGGAL', 'SHIFT', 'SUB INVENTORY', 'NO DOKUMEN', 'DEPT', 'ITEM NUMBER',
      'DESCRIPTION', 'QTY', 'UOM', 'EQUIP CODE', 'UNIT NUMBER', 'ID SMA', 'ID SMAG',
      'NAMA KARYAWAN', 'PROSES BY',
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
}> {
  onProgress?.(5, `Membaca file ${file.name}...`);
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

  const nextState = cloneAppStateShallow(state);
  const partIndex = buildPartIndex(nextState.masterParts);
  const g = (row: unknown[], keys: string[]) => getMatrixField(row, colMap, keys);
  let count = 0;
  let deactivatedCount = 0;
  let uniqueSkuCount = 0;
  const totalRows = dataRows.length;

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
      if (!itemNo) continue;
      const soh = parseExcelNumber(
        g(r, ['SoH', 'SOH', 'SOH ORACLE', 'On Hand', 'ON HAND', 'QTY ON HAND', 'QTY', 'ONHAND'])
      );
      const val = parseExcelNumber(g(r, ['Total Value', 'TOTAL VALUE', 'Value', 'VALUE', 'STOCK VALUE']));
      const unitCostDirect = parseExcelNumber(g(r, ['Unit Value', 'UNIT VALUE', 'UNIT COST', 'PRICE']));
      const listPriceVal = parseExcelNumber(g(r, ['List Price', 'LIST PRICE']));
      const desc = g(r, ['Description', 'Item Description', 'DESCRIPTION', 'ITEM DESC']).toUpperCase();
      const longDescCode = g(r, ['Long Description', 'LONG DESCRIPTION']).toUpperCase();
      const cat = g(r, ['Catalogue', 'CATALOGUE', 'Category', 'CAT']).toUpperCase();
      const loc = g(r, ['Locator', 'LOCATOR', 'Locator HUBWH', 'BIN']).toUpperCase();
      const uom = g(r, ['Primary UoM', 'UoM', 'UOM', 'Primary UOM']) || 'Ea';
      const rawOrg = g(r, ['Organization', 'ORGANIZATION', 'Org']).toUpperCase() || 'C0013W1';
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
        const stFlag = g(r, ['Stockable', 'Stocked Enabled']).toUpperCase() || undefined;
        const purFlag = g(r, ['Purchasable', 'Purchasing Enabled']).toUpperCase() || undefined;
        const trFlag = g(r, ['Transactable', 'Transaction Enabled']).toUpperCase() || undefined;
        const ucFlag = g(r, ['Use Cost', 'Use Cost Flag']).toUpperCase() || undefined;
        const revVal = g(r, ['Revision', 'Revision Control Code']) || undefined;
        const projVal = g(r, ['Project']) || undefined;
        const taskVal = g(r, ['Task']) || undefined;
        const snVal = g(r, ['SN']) || undefined;
        const valUnit = g(r, ['Valuation Unit']).toUpperCase() || undefined;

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
            longDescription: longDescCode || undefined,
            inventoryItemFlag: invFlag,
            stockableFlag: stFlag,
            purchasableFlag: purFlag,
            transactableFlag: trFlag,
            useCostFlag: ucFlag,
            revision: revVal,
            project: projVal,
            task: taskVal,
            sn: snVal,
            listPrice: listPriceVal > 0 ? listPriceVal : undefined,
            totalValue: val > 0 ? val : undefined,
            valuationUnit: valUnit,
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
    if (shouldSyncStart) {
      nextState.sohBaselineEpoch = Date.now();
    }
    nextState.sohSourceRowCount = count;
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
      const po = g(r, ['PO Number', 'PO NUMBER', 'PO NO', 'PO', 'PO_NUMBER']).toUpperCase();
      if (!po && !pr) continue;
      const msr = g(r, ['MSR Number', 'MSR NUMBER', 'MSR NO', 'MSR', 'SRO', 'MSR_NUMBER']).toUpperCase();
      const itemNo = g(r, ['Part Number', 'ITEM NUMBER', 'Item Number', 'ITEM CODE', 'ITEM']).toUpperCase();
      const prQtyRaw = g(r, ['Qty__1', 'PR Qty', 'QTY PR']);
      const poQtyRaw = g(r, ['Qty__2', 'Qty2', 'Qty 2', 'PO Qty', 'QTY PO', 'Qty', 'QTY_PO']);
      const prQtyVal = parseExcelNumber(prQtyRaw);
      const poQtyVal = parseExcelNumber(poQtyRaw);
      const poStatusRaw = g(r, ['PO Status', 'PO STATUS']);
      const poStatusUpper = poStatusRaw.toUpperCase();
      const effectiveQtyPo = poStatusUpper.includes('CANCEL')
        ? 0
        : poQtyRaw !== ''
          ? poQtyVal
          : prQtyVal;
      const recvQtyVal = parseExcelNumber(g(r, ['Received Qty', 'RECEIVED QTY']));
      const outQtyVal = parseExcelNumber(g(r, ['Outstanding Qty', 'OUTSTANDING QTY']));
      const unitCostVal = parseExcelNumber(g(r, ['Unit Cost', 'UNIT COST', 'PRICE', 'UNIT PRICE']));
      const totalValueVal = parseExcelNumber(g(r, ['Value', 'VALUE', 'TOTAL VALUE']));
      const homeCurrVal = parseExcelNumber(g(r, ['Home Currency', 'HOME CURRENCY']));

      const rawApproved = g(r, [
        'Approved Date (first time)',
        'Approved Date(first time)',
        'Approved Date',
        'APPROVED DATE',
        'PO APPROVED DATE',
        'Creation Date__2',
        'DATE',
      ]);

      const msrCreateRaw = g(r, ['MSR Creation Date']);
      const msrAppRaw = g(r, ['MSR Approved Date']);
      const prCreateRaw = g(r, ['Creation Date__1', 'PR Creation Date']);
      const ultDestRaw = g(r, ['Ultimate Destination Date']);
      const poCreateRaw = g(r, ['Creation Date__2', 'PO Creation Date']);
      const appFirstRaw = g(r, ['Approved Date (first time)', 'Approved Date(first time)']);
      const appRevRaw = g(r, ['Approved Date (revision)']);
      const dosRaw = g(r, ['Date of Supply']);
      const expDelRaw = g(r, ['Expected Delivery Date']);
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
        cancelQty: parseExcelNumber(g(r, ['Canceled Quantity', 'CANCEL QTY', 'CANCEL', 'CANCEL_QTY'])),
        unitCost: unitCostVal,
        supplier: g(r, ['Supplier', 'SUPPLIER']).toUpperCase() || undefined,
        buName: g(r, ['Bu Name', 'BU NAME']) || undefined,
        msrStatus: g(r, ['MSR Status', 'MSR STATUS']) || undefined,
        msrCreationDate: msrCreateRaw ? normalizeExcelDate(msrCreateRaw, '') : undefined,
        msrApprovedDate: msrAppRaw ? normalizeExcelDate(msrAppRaw, '') : undefined,
        msrType: g(r, ['MSR Type']) || undefined,
        prDesc: g(r, ['PR Desc', 'PR DESC']) || undefined,
        franco: g(r, ['Franco', 'FRANCO']).toUpperCase() || undefined,
        prQty: prQtyVal || undefined,
        prCreationDate: prCreateRaw ? normalizeExcelDate(prCreateRaw, '') : undefined,
        prLineStatus: g(r, ['PR Line Status']) || undefined,
        ultimateDestDate: ultDestRaw ? normalizeExcelDate(ultDestRaw, '') : undefined,
        deliverToLocation: g(r, ['Deliver-to-Location']) || undefined,
        requester: g(r, ['Requester']) || undefined,
        top: g(r, ['TOP']) || undefined,
        poStatus: poStatusRaw || undefined,
        uom: g(r, ['UoM', 'UOM']) || undefined,
        totalValue: totalValueVal || undefined,
        currency: g(r, ['Currency']) || undefined,
        homeCurrency: homeCurrVal || undefined,
        buyer: g(r, ['Buyer']) || undefined,
        poCreationDate: poCreateRaw ? normalizeExcelDate(poCreateRaw, '') : undefined,
        approvedDateFirst: appFirstRaw ? normalizeExcelDate(appFirstRaw, '') : undefined,
        approvedDateRevision: appRevRaw ? normalizeExcelDate(appRevRaw, '') : undefined,
        dateOfSupply: dosRaw ? normalizeExcelDate(dosRaw, '') : undefined,
        expectedDeliveryDate: expDelRaw ? normalizeExcelDate(expDelRaw, '') : undefined,
        brand: g(r, ['Brand']) || undefined,
        outstandingQty: Number.isFinite(outQtyVal) ? outQtyVal : undefined,
        canceledDate: cancelDateRaw ? normalizeExcelDate(cancelDateRaw, '') : undefined,
        receivedQtyExcel: recvQtyVal,
        receiptNumber: g(r, ['Receipt Number']) || undefined,
        receiptDate: recvDateRaw ? normalizeExcelDate(recvDateRaw, '') : undefined,
        issuedDate: issuedDateRaw ? normalizeExcelDate(issuedDateRaw, '') : undefined,
        prApproveLeadTime: g(r, ['PR Approve Lead Time']) || undefined,
        poApproveLeadTime: g(r, ['PO Approve Lead Time']) || undefined,
        supplyLeadTime: g(r, ['Supply Lead Time']) || undefined,
        kpiValuePct: g(r, ['KPI Value (%)']) || undefined,
        receiveToUltimatePct: g(r, ['Receive Date to Ultimate Destination Date (%)']) || undefined,
        receiveToExpectedPct: g(r, ['Receive Date to Expected Delivery Date (%)']) || undefined,
        eta: g(r, ['Estimated Time Arrival']) || undefined,
        totalDays: g(r, ['Total Days']) || undefined,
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
      const explicitItemNo = g(r, ['ITEM NUMBER', 'Item Number', 'PART NUMBER', 'ITEM CODE']).toUpperCase();
      const longDescCode = g(r, ['Long Description', 'LONG DESCRIPTION']).toUpperCase();
      const itemIdVal = g(r, ['Item ID', 'ITEM ID']);
      const orgIdVal = g(r, ['Organization ID', 'ORGANIZATION ID']);
      const desc = g(r, ['Description', 'DESCRIPTION', 'Item Description']).toUpperCase();
      const itemNo = explicitItemNo || longDescCode;
      if (!itemNo) continue;

      const rawActive = g(r, ['ACTIVE (Y/N)', 'ACTIVE', 'STATUS ACTIVE', 'Status', 'STATUS']).toUpperCase();
      const invFlag = g(r, ['Inventory Item Flag']).toUpperCase();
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
      const listPriceVal = parseExcelNumber(g(r, ['List Price', 'LIST PRICE', 'UNIT VALUE', 'UNIT COST']));
      const matCat = g(r, ['Material Category']).toUpperCase();

      const payload: AppState['masterParts'][number] = {
        itemNumber: existing ? existing.itemNumber : itemNo,
        itemId: itemIdVal || existing?.itemId,
        organizationId: orgIdVal || existing?.organizationId,
        description: desc || existing?.description || 'ITEM BARU',
        catalogue: matCat || existing?.catalogue || getMaterialCat3(desc || existing?.description || ''),
        uom: g(r, ['Primary UoM', 'UOM']) || existing?.uom || 'Ea',
        locHubwh: g(r, ['LOCATOR HUBWH', 'LOCATOR', 'Locator']) || existing?.locHubwh || '0101A0101',
        locBacklog: g(r, ['LOCATOR BACKLOG', 'LOCATOR BACWH01']) || existing?.locBacklog || '',
        oracleSoh: existing ? existing.oracleSoh : parseExcelNumber(g(r, ['START HUBWH', 'SoH'])),
        startHubwh: existing ? existing.startHubwh : parseExcelNumber(g(r, ['START HUBWH', 'SoH'])),
        startBacklog: existing ? existing.startBacklog : parseExcelNumber(g(r, ['START BACKLOG', 'START BACWH01'])),
        startUnknown: existing ? existing.startUnknown : 0,
        unitValue: existing?.unitValue || listPriceVal || 0,
        isActive,
        materialCategory: matCat || existing?.materialCategory,
        materialCategoryDesc: g(r, ['Material Category Description']).toUpperCase() || existing?.materialCategoryDesc,
        longDescription: longDescCode || existing?.longDescription,
        itemType: g(r, ['Item Type']).toUpperCase() || existing?.itemType,
        organizationCode: g(r, ['Organization Code']).toUpperCase() || existing?.organizationCode,
        purchasingCatalogue: g(r, ['Purchasing Catalogue']).toUpperCase() || existing?.purchasingCatalogue,
        inventoryCatalogue: g(r, ['Inventory Catalogue']).toUpperCase() || existing?.inventoryCatalogue,
        costingCatalogue: g(r, ['Costing Catalogue']).toUpperCase() || existing?.costingCatalogue,
        listPrice: listPriceVal || existing?.listPrice,
        statusText: g(r, ['Status']) || existing?.statusText || (isActive ? 'Active' : 'Inactive'),
        stockedEnabled: g(r, ['Stocked Enabled']) || existing?.stockedEnabled,
        inventoryAssetValue: g(r, ['Inventory Asset Value']) || existing?.inventoryAssetValue,
        purchasingEnabled: g(r, ['Purchasing Enabled']).toUpperCase() || existing?.purchasingEnabled,
        allowItemDescUpdate: g(r, ['Allow Item Desc Update']).toUpperCase() || existing?.allowItemDescUpdate,
        inventoryItemFlag: invFlag || existing?.inventoryItemFlag,
        costingEnabled: g(r, ['Costing Enabled']).toUpperCase() || existing?.costingEnabled,
        transactionEnabled: g(r, ['Transaction Enabled']).toUpperCase() || existing?.transactionEnabled,
        commonSupplyProjectDemand: g(r, ['Common Supply Project Demand']).toUpperCase() || existing?.commonSupplyProjectDemand,
        revisionControlCode: g(r, ['Revision Control Code']) || existing?.revisionControlCode,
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
      if (!itemNo || qty <= 0) return;
      const part = partIndex.lookup(itemNo);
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
        priority: g(r, ['PRIORITY']).replace(/[^0-9]/g, '') || undefined,
        receiptNumber: g(r, ['RECEIPT NUMBER', 'RECEIPT']).toUpperCase() || undefined,
        status: 'ACTIVE',
        createdEpoch: nowEpoch + idx,
      };
      nextState.grTransactions.unshift(entry);
      count++;
    });
  } else if (dataset === 'GI') {
    const nowEpoch = Date.now();
    dataRows.forEach((r, idx) => {
      const itemNo = g(r, ['ITEM NUMBER', 'Item Number', 'ITEM']).toUpperCase();
      const qty = parseExcelNumber(g(r, ['QTY', 'QTY GI', 'QUANTITY']));
      if (!itemNo || qty <= 0) return;
      const part = partIndex.lookup(itemNo);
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
        transactionType: g(r, ['TRANSACTION TYPE']) || undefined,
        status: 'ACTIVE',
        createdEpoch: nowEpoch + idx,
      };
      nextState.giTransactions.unshift(entry);
      count++;
    });
  }

  onProgress?.(100, `Selesai memproses ${count} baris.`);
  return { nextState, count, sheetUsed, deactivatedCount, uniqueSkuCount };
}

