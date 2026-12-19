import React, { useMemo, useState } from 'react';
import {
  buildGst01TxSets,
  computeInventoryMatrix,
  computePRGRMetrics,
  formatDisplayDate,
  formatIDR,
  getActiveParts,
  getConsPN,
  getMaterialCat3,
  isPartOnlyGst01Fast,
} from '../data/defaults';
import type { AppState, Employee, Equipment, UserAccount } from '../types/warehouse';
import { downloadDatasetTemplate } from '../utils/excel';
import { DataListInput } from './DataListInput';
import type { DataListOption } from './DataListInput';
import { FormIntegrityBanner } from './FormIntegrityBanner';
import { MultiSelectDropdown } from './MultiSelectDropdown';

export interface StartStockPayload {
  partNumber: string;
  altPartNumber: string;
  description: string;
  materialCategory: string;
  subinv: 'HUBWH' | 'BACKLOG' | 'GST01' | 'UNKNOWN';
  subLocator: string;
  equipment: string;
  startQty: number;
}

interface MonitoringAndMasterTabProps {
  appState: AppState;
  currentUser: UserAccount | null;
  isOnlineReady: boolean;
  offlineReason?: string;
  isSubmitting?: boolean;
  onConnectCloud?: () => void;
  onOpenAddItem: () => void;
  onOpenEditItem: (idx: number) => void;
  onSaveStartStock: (payload: StartStockPayload) => Promise<boolean> | boolean | void;
  onAddEquipment: (eq: Equipment) => Promise<boolean> | boolean | void;
  onUpdateEquipment: (idx: number, eq: Equipment) => Promise<boolean> | boolean | void;
  onAddEmployee: (emp: Employee) => Promise<boolean> | boolean | void;
  onUpdateEmployee: (idx: number, emp: Employee) => Promise<boolean> | boolean | void;
  onOpenEditPRGR: (idx: number) => void;
  onImportDataset: (
    file: File,
    dataset: 'EMPLOYEE' | 'EQUIPMENT' | 'ITEM_MASTER' | 'START_STOCK'
  ) => Promise<boolean> | boolean | void;
  onUpdateSyncDate?: (newDate: string) => Promise<boolean> | boolean | void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

export const MonitoringAndMasterTab: React.FC<MonitoringAndMasterTabProps> = ({
  appState,
  currentUser,
  isOnlineReady,
  offlineReason,
  isSubmitting = false,
  onConnectCloud,
  onOpenAddItem,
  onOpenEditItem,
  onSaveStartStock,
  onAddEquipment,
  onUpdateEquipment,
  onAddEmployee,
  onUpdateEmployee,
  onOpenEditPRGR,
  onImportDataset,
  onUpdateSyncDate,
  showToast,
}) => {
  const isViewer = currentUser?.role === 'VIEWER';
  const isWriteLocked = isViewer || !isOnlineReady || isSubmitting;
  const [subTab, setSubTab] = useState<
    'SOH' | 'ITEM_MASTER' | 'START_STOCK' | 'PRGR' | 'EQUIPMENT' | 'EMPLOYEE'
  >('SOH');
  const [dateDraft, setDateDraft] = useState(appState.sohSyncDate);
  const yearLabel = (appState.sohSyncDate || '2026').slice(0, 4) || '2026';

  const activePartsCount = useMemo(
    () => getActiveParts(appState.masterParts).length,
    [appState.masterParts]
  );
  const inactivePartsCount = appState.masterParts.length - activePartsCount;

  // Pagination for large tables (100 rows/page so 20k+ SKU renders smoothly)
  const PAGE_SIZE = 100;
  const [sohPage, setSohPage] = useState(1);
  const [imPage, setImPage] = useState(1);
  const [startPage, setStartPage] = useState(1);
  const [prgrPage, setPrgrPage] = useState(1);

  // SOH Oracle & Reconciliation filters
  const [sohViewMode, setSohViewMode] = useState<'ORACLE' | 'MATRIX'>('ORACLE');
  const [selectedSubinvs, setSelectedSubinvs] = useState<string[]>([]);
  const [activeFilter, setActiveFilter] = useState<string[]>([]);
  const [discFilter, setDiscFilter] = useState<string[]>([]);
  const [monSearch, setMonSearch] = useState('');

  // Item Master (Excel 21 cols) state
  const [imSearch, setImSearch] = useState('');
  const [imActiveFilter, setImActiveFilter] = useState<string[]>([]);
  const [pendingItemMasterFile, setPendingItemMasterFile] = useState<File | null>(null);
  const [itemMasterInputKey, setItemMasterInputKey] = useState(0);

  // Stock Awal Tahun (Start) state & manual form
  const [startSearch, setStartSearch] = useState('');
  const [startSubFilter, setStartSubFilter] = useState<'ALL' | 'HUBWH' | 'BACKLOG' | 'GST01' | 'UNKNOWN'>('ALL');
  const [pendingStartFile, setPendingStartFile] = useState<File | null>(null);
  const [startInputKey, setStartInputKey] = useState(0);
  const [stPartNo, setStPartNo] = useState('');
  const [stAltPn, setStAltPn] = useState('');
  const [stDesc, setStDesc] = useState('');
  const [stMatCat, setStMatCat] = useState('');
  const [stSubinv, setStSubinv] = useState<'HUBWH' | 'BACKLOG' | 'GST01' | 'UNKNOWN'>('HUBWH');
  const [stLocator, setStLocator] = useState('');
  const [stEquip, setStEquip] = useState('');
  const [stQty, setStQty] = useState('0');

  // PR-GR filter & view toggle
  const [prgrSearch, setPrgrSearch] = useState('');
  const [prgrViewMode, setPrgrViewMode] = useState<'FULL' | 'COMPACT'>('FULL');

  // Equipment state & modal
  const [equipSearch, setEquipSearch] = useState('');
  const [equipModal, setEquipModal] = useState<{ mode: 'ADD' | 'EDIT'; idx?: number } | null>(null);
  const [eqCode, setEqCode] = useState('');
  const [eqUnitNo, setEqUnitNo] = useState('');
  const [eqNewEqNo, setEqNewEqNo] = useState('');
  const [eqOracleNumber, setEqOracleNumber] = useState('');
  const [eqModel, setEqModel] = useState('');
  const [eqDept, setEqDept] = useState('PROD');

  // Employee state & modal
  const [empSearch, setEmpSearch] = useState('');
  const [empModal, setEmpModal] = useState<{ mode: 'ADD' | 'EDIT'; idx?: number } | null>(null);
  const [emSmag, setEmSmag] = useState('');
  const [emSma, setEmSma] = useState('');
  const [emName, setEmName] = useState('');
  const [emDept, setEmDept] = useState('MNTC');

  const [pendingEquipFile, setPendingEquipFile] = useState<File | null>(null);
  const [equipInputKey, setEquipInputKey] = useState(0);
  const [pendingEmpFile, setPendingEmpFile] = useState<File | null>(null);
  const [empInputKey, setEmpInputKey] = useState(0);

  // SOH Matrix rows (Physical vs Oracle comparison — computed ONLY when SOH MATRIX tab is active)
  const matrixSubinv = selectedSubinvs.length === 1 ? selectedSubinvs[0] : 'HUBWH';
  const inventoryRows = useMemo(() => {
    if (subTab !== 'SOH' || sohViewMode !== 'MATRIX') return [];
    const q = monSearch.trim().toUpperCase();
    return computeInventoryMatrix(appState, matrixSubinv, true).filter((r) => {
      if (activeFilter.length > 0 && !activeFilter.includes(r.activeFlag)) return false;
      if (discFilter.length > 0 && !discFilter.includes(r.discChek)) return false;
      if (!q) return true;
      return (
        r.itemNumber.toUpperCase().includes(q) ||
        r.consPn.toUpperCase().includes(q) ||
        r.description.toUpperCase().includes(q) ||
        (r.longDescription || '').toUpperCase().includes(q) ||
        r.locator.toUpperCase().includes(q)
      );
    });
  }, [subTab, sohViewMode, appState, matrixSubinv, activeFilter, discFilter, monSearch]);

  const gst01Sets = useMemo(() => {
    if (subTab !== 'SOH' && subTab !== 'START_STOCK') {
      return { gst01TxItems: new Set<string>(), otherTxItems: new Set<string>() };
    }
    return buildGst01TxSets(appState);
  }, [subTab, appState]);

  // SOH Oracle Exact 23-column capture rows (computed ONLY when SOH ORACLE view is active)
  const oracleDisplayRows = useMemo(() => {
    if (subTab !== 'SOH' || sohViewMode !== 'ORACLE') return [];
    const q = monSearch.trim().toUpperCase();
    const list: Array<{
      key: string;
      idx: number;
      org: string;
      itemNumber: string;
      description: string;
      longDescription: string;
      inventoryItem: string;
      active: 'Y' | 'N';
      stockable: string;
      purchasable: string;
      transactable: string;
      useCost: string;
      revision: string;
      project: string;
      task: string;
      soh: number;
      sn: string;
      uom: string;
      locator: string;
      subinventory: string;
      listPrice: number;
      catalogue: string;
      unitValue: number;
      totalValue: number;
      valuationUnit: string;
    }> = [];

    for (let idx = 0; idx < appState.masterParts.length; idx++) {
      const p = appState.masterParts[idx];
      const activeFlag: 'Y' | 'N' = p.isActive === false ? 'N' : 'Y';
      if (activeFilter.length > 0 && !activeFilter.includes(activeFlag)) continue;

      if (isPartOnlyGst01Fast(p, gst01Sets.gst01TxItems, gst01Sets.otherTxItems)) continue;

      const org = p.sohOrg || 'C0013W1';
      const longDesc = p.longDescription || getConsPN(p.itemNumber);
      const catalogue = p.catalogue || p.inventoryCatalogue || getMaterialCat3(p.description);
      const unitVal = Number(p.unitValue) || 0;
      const listPrice = Number(p.listPrice ?? unitVal) || 0;

      const matchQuery = (locStr: string, subStr: string) => {
        if (!q) return true;
        return (
          p.itemNumber.toUpperCase().includes(q) ||
          p.description.toUpperCase().includes(q) ||
          longDesc.toUpperCase().includes(q) ||
          locStr.toUpperCase().includes(q) ||
          catalogue.toUpperCase().includes(q) ||
          subStr.toUpperCase().includes(q)
        );
      };

      const hubQty = Number(p.oracleSoh) || 0;
      const bacQty = Number(p.oracleBacklogSoh ?? p.startBacklog) || 0;
      const unkQty = Number(p.startUnknown) || 0;
      const allSubinvs = selectedSubinvs.length === 0;

      if (allSubinvs || selectedSubinvs.includes('HUBWH')) {
        if (selectedSubinvs.includes('HUBWH') || hubQty > 0 || bacQty === 0) {
          if (matchQuery(p.locHubwh || '', 'HUBWH')) {
            list.push({
              key: `${p.itemNumber}-HUBWH-${idx}`,
              idx,
              org,
              itemNumber: p.itemNumber,
              description: p.description,
              longDescription: longDesc,
              inventoryItem: p.inventoryItemFlag || 'Y',
              active: activeFlag,
              stockable: p.stockableFlag || 'Y',
              purchasable: p.purchasableFlag || 'Y',
              transactable: p.transactableFlag || 'Y',
              useCost: p.useCostFlag || 'Y',
              revision: p.revision || '1',
              project: p.project || '',
              task: p.task || '',
              soh: hubQty,
              sn: p.sn || '',
              uom: p.uom || 'Ea',
              locator: p.locHubwh || '',
              subinventory: 'HUBWH',
              listPrice,
              catalogue,
              unitValue: unitVal,
              totalValue: hubQty * unitVal,
              valuationUnit: p.valuationUnit || `SGAGCO-${org}`,
            });
          }
        }
      }

      if (allSubinvs || selectedSubinvs.includes('BACKLOG')) {
        if (selectedSubinvs.includes('BACKLOG') || bacQty > 0) {
          if (matchQuery(p.locBacklog || '', 'BACKLOG')) {
            list.push({
              key: `${p.itemNumber}-BACKLOG-${idx}`,
              idx,
              org,
              itemNumber: p.itemNumber,
              description: p.description,
              longDescription: longDesc,
              inventoryItem: p.inventoryItemFlag || 'Y',
              active: activeFlag,
              stockable: p.stockableFlag || 'Y',
              purchasable: p.purchasableFlag || 'Y',
              transactable: p.transactableFlag || 'Y',
              useCost: p.useCostFlag || 'Y',
              revision: p.revision || '1',
              project: p.project || '',
              task: p.task || '',
              soh: bacQty,
              sn: p.sn || '',
              uom: p.uom || 'Ea',
              locator: p.locBacklog || '',
              subinventory: 'BACKLOG',
              listPrice,
              catalogue,
              unitValue: unitVal,
              totalValue: bacQty * unitVal,
              valuationUnit: p.valuationUnit || `SGAGCO-${org}`,
            });
          }
        }
      }

      if (selectedSubinvs.includes('UNKNOWN') && matchQuery('', 'UNKNOWN')) {
        list.push({
          key: `${p.itemNumber}-UNKNOWN-${idx}`,
          idx,
          org,
          itemNumber: p.itemNumber,
          description: p.description,
          longDescription: longDesc,
          inventoryItem: p.inventoryItemFlag || 'Y',
          active: activeFlag,
          stockable: p.stockableFlag || 'Y',
          purchasable: p.purchasableFlag || 'Y',
          transactable: p.transactableFlag || 'Y',
          useCost: p.useCostFlag || 'Y',
          revision: p.revision || '1',
          project: p.project || '',
          task: p.task || '',
          soh: unkQty,
          sn: p.sn || '',
          uom: p.uom || 'Ea',
          locator: '',
          subinventory: 'UNKNOWN',
          listPrice,
          catalogue,
          unitValue: unitVal,
          totalValue: unkQty * unitVal,
          valuationUnit: p.valuationUnit || `SGAGCO-${org}`,
        });
      }
    }

    return list;
  }, [subTab, sohViewMode, appState.masterParts, selectedSubinvs, activeFilter, monSearch, gst01Sets]);

  // Item Master (21 exact Excel columns — computed ONLY when ITEM_MASTER subtab is active)
  const filteredItemMaster = useMemo(() => {
    if (subTab !== 'ITEM_MASTER') return [];
    const q = imSearch.trim().toUpperCase();
    const out: Array<(typeof appState.masterParts)[number] & { _idx: number }> = [];
    for (let idx = 0; idx < appState.masterParts.length; idx++) {
      const p = appState.masterParts[idx];
      const activeFlag: 'Y' | 'N' = p.isActive === false ? 'N' : 'Y';
      if (imActiveFilter.length > 0 && !imActiveFilter.includes(activeFlag)) continue;
      if (
        q &&
        !p.itemNumber.toUpperCase().includes(q) &&
        !p.description.toUpperCase().includes(q) &&
        !(p.longDescription || '').toUpperCase().includes(q) &&
        !(p.materialCategory || '').toUpperCase().includes(q) &&
        !(p.materialCategoryDesc || '').toUpperCase().includes(q)
      ) {
        continue;
      }
      out.push({ ...p, _idx: idx });
    }
    return out;
  }, [subTab, appState.masterParts, imSearch, imActiveFilter]);

  // Start Stock rows (computed ONLY when START_STOCK subtab is active)
  const startStockRows = useMemo(() => {
    if (subTab !== 'START_STOCK') return [];
    const q = startSearch.trim().toUpperCase();
    const rows: Array<{
      key: string;
      idx: number;
      partNumber: string;
      altPartNumber: string;
      description: string;
      materialCategory: string;
      subinv: 'HUBWH' | 'BACKLOG' | 'GST01' | 'UNKNOWN';
      subLocator: string;
      equipment: string;
      startQty: number;
    }> = [];

    for (let idx = 0; idx < appState.masterParts.length; idx++) {
      const p = appState.masterParts[idx];
      const matCat =
        p.materialCategoryDesc || p.inventoryCatalogue || p.catalogue || getMaterialCat3(p.description);
      const matchQuery = (locStr: string, subLabel: string) => {
        if (!q) return true;
        return (
          p.itemNumber.toUpperCase().includes(q) ||
          (p.altPartNumber || '').toUpperCase().includes(q) ||
          p.description.toUpperCase().includes(q) ||
          matCat.toUpperCase().includes(q) ||
          locStr.toUpperCase().includes(q) ||
          (p.equipApplicability || '').toUpperCase().includes(q) ||
          subLabel.includes(q)
        );
      };

      const hubStart = Number(p.startHubwh) || 0;
      const bacStart = Number(p.startBacklog) || 0;
      const gstStart = Number(p.startGst01) || 0;
      const unkStart = Number(p.startUnknown) || 0;
      const onlyGst = isPartOnlyGst01Fast(p, gst01Sets.gst01TxItems, gst01Sets.otherTxItems);

      if (startSubFilter === 'ALL' || startSubFilter === 'HUBWH') {
        if (
          (startSubFilter === 'HUBWH' && !onlyGst) ||
          hubStart > 0 ||
          (!onlyGst && bacStart === 0 && gstStart === 0 && unkStart === 0)
        ) {
          if (matchQuery(p.locHubwh || '', 'HUBWH')) {
            rows.push({
              key: `ST-${p.itemNumber}-HUBWH-${idx}`,
              idx,
              partNumber: p.itemNumber,
              altPartNumber: p.altPartNumber || '',
              description: p.description,
              materialCategory: matCat,
              subinv: 'HUBWH',
              subLocator: p.locHubwh || '',
              equipment: p.equipApplicability || '',
              startQty: hubStart,
            });
          }
        }
      }

      if (startSubFilter === 'ALL' || startSubFilter === 'BACKLOG') {
        if (startSubFilter === 'BACKLOG' || bacStart > 0) {
          if (matchQuery(p.locBacklog || '', 'BACKLOG')) {
            rows.push({
              key: `ST-${p.itemNumber}-BACKLOG-${idx}`,
              idx,
              partNumber: p.itemNumber,
              altPartNumber: p.altPartNumber || '',
              description: p.description,
              materialCategory: matCat,
              subinv: 'BACKLOG',
              subLocator: p.locBacklog || '',
              equipment: p.equipApplicability || '',
              startQty: bacStart,
            });
          }
        }
      }

      if (startSubFilter === 'ALL' || startSubFilter === 'GST01') {
        if (gstStart > 0 || Boolean((p.locGst01 || '').trim()) || (Number(p.oracleGst01Soh) || 0) > 0) {
          if (matchQuery(p.locGst01 || 'GST01', 'GST01')) {
            rows.push({
              key: `ST-${p.itemNumber}-GST01-${idx}`,
              idx,
              partNumber: p.itemNumber,
              altPartNumber: p.altPartNumber || '',
              description: p.description,
              materialCategory: matCat,
              subinv: 'GST01',
              subLocator: p.locGst01 || 'GST01',
              equipment: p.equipApplicability || '',
              startQty: gstStart,
            });
          }
        }
      }

      if ((startSubFilter === 'ALL' || startSubFilter === 'UNKNOWN') && (startSubFilter === 'UNKNOWN' || unkStart > 0)) {
        if (matchQuery('', 'UNKNOWN')) {
          rows.push({
            key: `ST-${p.itemNumber}-UNKNOWN-${idx}`,
            idx,
            partNumber: p.itemNumber,
            altPartNumber: p.altPartNumber || '',
            description: p.description,
            materialCategory: matCat,
            subinv: 'UNKNOWN',
            subLocator: '',
            equipment: p.equipApplicability || '',
            startQty: unkStart,
          });
        }
      }
    }

    return rows;
  }, [subTab, appState.masterParts, startSearch, startSubFilter, gst01Sets]);

  const totalStartQtySum = useMemo(
    () => startStockRows.reduce((s, r) => s + r.startQty, 0),
    [startStockRows]
  );

  // DataList options for Start Stock form (computed ONLY when START_STOCK tab is active)
  const partDataListOptions: DataListOption[] = useMemo(() => {
    if (subTab !== 'START_STOCK') return [];
    return appState.masterParts.map((p) => ({
      value: p.itemNumber,
      label: p.description,
      sublabel: `Start: ${p.startHubwh || p.startGst01 || 0}`,
    }));
  }, [subTab, appState.masterParts]);

  const equipDataListOptions: DataListOption[] = useMemo(() => {
    if (subTab !== 'START_STOCK') return [];
    const set = new Set<string>();
    for (let i = 0; i < appState.masterEquip.length; i++) {
      const e = appState.masterEquip[i];
      set.add(`${e.model} (${e.unitNo})`);
    }
    for (let i = 0; i < appState.masterParts.length; i++) {
      const ea = appState.masterParts[i].equipApplicability;
      if (ea) set.add(ea);
    }
    return Array.from(set).map((m) => ({ value: m }));
  }, [subTab, appState.masterEquip, appState.masterParts]);

  const fillStartFormFromPart = (
    partNo: string,
    targetSub: 'HUBWH' | 'BACKLOG' | 'GST01' | 'UNKNOWN'
  ) => {
    const clean = partNo.trim().toUpperCase();
    const matched = appState.masterParts.find(
      (p) =>
        p.itemNumber.toUpperCase() === clean ||
        (p.altPartNumber || '').toUpperCase() === clean ||
        (p.longDescription || '').toUpperCase() === clean
    );
    if (!matched) return;
    setStAltPn(matched.altPartNumber || '');
    setStDesc(matched.description || '');
    setStMatCat(
      matched.materialCategoryDesc ||
        matched.inventoryCatalogue ||
        matched.catalogue ||
        getMaterialCat3(matched.description)
    );
    setStEquip(matched.equipApplicability || '');
    if (targetSub === 'BACKLOG') {
      setStLocator(matched.locBacklog || '');
      setStQty(String(matched.startBacklog ?? 0));
    } else if (targetSub === 'GST01') {
      setStLocator(matched.locGst01 || 'GST01');
      setStQty(String(matched.startGst01 ?? 0));
    } else if (targetSub === 'UNKNOWN') {
      setStLocator('');
      setStQty(String(matched.startUnknown ?? 0));
    } else {
      setStLocator(matched.locHubwh || '');
      setStQty(String(matched.startHubwh ?? 0));
    }
  };

  const handleStartFormSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (isViewer) {
      showToast('Akun Viewer hanya memiliki akses lihat data.', 'error');
      return;
    }
    if (!isOnlineReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung. Simpan Stock Awal dikunci.', 'error');
      return;
    }
    if (isSubmitting) return;
    const cleanPn = stPartNo.trim().toUpperCase();
    if (!cleanPn) {
      showToast('Part Number / Item Number wajib diisi!', 'error');
      return;
    }
    const qtyNum = Number(stQty);
    if (!Number.isFinite(qtyNum) || qtyNum < 0) {
      showToast('Start Qty harus berupa angka >= 0.', 'error');
      return;
    }
    const ok = await onSaveStartStock({
      partNumber: cleanPn,
      altPartNumber: stAltPn.trim().toUpperCase(),
      description: stDesc.trim().toUpperCase() || 'ITEM START STOCK',
      materialCategory: stMatCat.trim().toUpperCase(),
      subinv: stSubinv,
      subLocator: stLocator.trim().toUpperCase(),
      equipment: stEquip.trim().toUpperCase(),
      startQty: qtyNum,
    });
    if (ok !== false) {
      setStPartNo('');
      setStAltPn('');
      setStDesc('');
      setStMatCat('');
      setStLocator('');
      setStEquip('');
      setStQty('0');
    }
  };

  const filteredPRGR = useMemo(() => {
    if (subTab !== 'PRGR') return [];
    const q = prgrSearch.trim().toUpperCase();
    return computePRGRMetrics(appState).filter((r) => {
      if (!q) return true;
      return (
        r.poNumber.toUpperCase().includes(q) ||
        r.msrNumber.toUpperCase().includes(q) ||
        r.prNumber.toUpperCase().includes(q) ||
        r.itemNumber.toUpperCase().includes(q) ||
        r.description.toUpperCase().includes(q) ||
        (r.supplier || '').toUpperCase().includes(q)
      );
    });
  }, [subTab, appState, prgrSearch]);

  const filteredEquip = useMemo(() => {
    const q = equipSearch.trim().toUpperCase();
    return appState.masterEquip
      .map((row, idx) => ({ ...row, _idx: idx }))
      .filter((e) => {
        if (!q) return true;
        return (
          e.code.toUpperCase().includes(q) ||
          e.unitNo.toUpperCase().includes(q) ||
          (e.newEqNo || '').toUpperCase().includes(q) ||
          (e.oracleNumber || '').toUpperCase().includes(q) ||
          e.model.toUpperCase().includes(q) ||
          (e.dept || '').toUpperCase().includes(q)
        );
      });
  }, [appState.masterEquip, equipSearch]);

  const filteredEmployees = useMemo(() => {
    const q = empSearch.trim().toUpperCase();
    return appState.masterEmployees
      .map((row, idx) => ({ ...row, _idx: idx }))
      .filter((e) => {
        if (!q) return true;
        return (
          e.name.toUpperCase().includes(q) ||
          e.smaId.toUpperCase().includes(q) ||
          e.smagId.toUpperCase().includes(q) ||
          e.dept.toUpperCase().includes(q)
        );
      });
  }, [appState.masterEmployees, empSearch]);

  const openEquipForm = (mode: 'ADD' | 'EDIT', idx?: number) => {
    if (isViewer) {
      showToast('Akun Viewer hanya memiliki akses lihat data.', 'error');
      return;
    }
    if (!isOnlineReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
      return;
    }
    if (mode === 'EDIT' && idx !== undefined) {
      const target = appState.masterEquip[idx];
      setEqCode(target.code);
      setEqUnitNo(target.unitNo);
      setEqNewEqNo(target.newEqNo || '');
      setEqOracleNumber(target.oracleNumber || '');
      setEqModel(target.model);
      setEqDept(target.dept || 'PROD');
    } else {
      setEqCode('');
      setEqUnitNo('');
      setEqNewEqNo('');
      setEqOracleNumber('');
      setEqModel('');
      setEqDept('PROD');
    }
    setEquipModal({ mode, idx });
  };

  const handleEquipSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!isOnlineReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
      return;
    }
    if (isSubmitting) return;
    const payload: Equipment = {
      code: eqCode.trim().toUpperCase(),
      unitNo: eqUnitNo.trim().toUpperCase(),
      newEqNo: eqNewEqNo.trim().toUpperCase() || undefined,
      oracleNumber: eqOracleNumber.trim().toUpperCase() || undefined,
      model: eqModel.trim().toUpperCase() || 'HEAVY EQUIPMENT',
      dept: eqDept.trim().toUpperCase() || 'PROD',
    };
    if (!payload.code || !payload.unitNo) {
      showToast('Kode Equipment dan Unit Number wajib diisi!', 'error');
      return;
    }
    const ok =
      equipModal?.mode === 'EDIT' && equipModal.idx !== undefined
        ? await onUpdateEquipment(equipModal.idx, payload)
        : await onAddEquipment(payload);
    if (ok !== false) setEquipModal(null);
  };

  const openEmpForm = (mode: 'ADD' | 'EDIT', idx?: number) => {
    if (isViewer) {
      showToast('Akun Viewer hanya memiliki akses lihat data.', 'error');
      return;
    }
    if (!isOnlineReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
      return;
    }
    if (mode === 'EDIT' && idx !== undefined) {
      const target = appState.masterEmployees[idx];
      setEmSmag(target.smagId);
      setEmSma(target.smaId);
      setEmName(target.name);
      setEmDept(target.dept);
    } else {
      setEmSmag('');
      setEmSma('');
      setEmName('');
      setEmDept('MNTC');
    }
    setEmpModal({ mode, idx });
  };

  const handleEmpSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!isOnlineReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
      return;
    }
    if (isSubmitting) return;
    const payload: Employee = {
      smagId: emSmag.trim().toUpperCase(),
      smaId: emSma.trim().toUpperCase(),
      name: emName.trim().toUpperCase(),
      dept: emDept.trim().toUpperCase() || 'MNTC',
    };
    if (!payload.smaId || !payload.name) {
      showToast('ID SMA dan Nama Karyawan wajib diisi!', 'error');
      return;
    }
    const ok =
      empModal?.mode === 'EDIT' && empModal.idx !== undefined
        ? await onUpdateEmployee(empModal.idx, payload)
        : await onAddEmployee(payload);
    if (ok !== false) setEmpModal(null);
  };

  return (
    <div className="space-y-5">
      {/* Sub-Navigation Bar */}
      <div className="bg-[#111827] border border-slate-800 rounded-2xl p-2 flex flex-wrap gap-2">
        <button
          type="button"
          onClick={() => setSubTab('SOH')}
          className={`min-h-[40px] px-4 py-2 rounded-xl text-xs font-extrabold transition ${
            subTab === 'SOH' ? 'bg-yellow-400 text-slate-950 shadow' : 'text-slate-300 hover:bg-slate-800'
          }`}
        >
          SOH Oracle ({activePartsCount} Y / {appState.masterParts.length})
        </button>
        <button
          type="button"
          onClick={() => setSubTab('ITEM_MASTER')}
          className={`min-h-[40px] px-4 py-2 rounded-xl text-xs font-extrabold transition ${
            subTab === 'ITEM_MASTER'
              ? 'bg-yellow-400 text-slate-950 shadow'
              : 'text-slate-300 hover:bg-slate-800'
          }`}
        >
          Item Master ({appState.masterParts.length})
        </button>
        <button
          type="button"
          onClick={() => setSubTab('START_STOCK')}
          className={`min-h-[40px] px-4 py-2 rounded-xl text-xs font-extrabold transition ${
            subTab === 'START_STOCK'
              ? 'bg-yellow-400 text-slate-950 shadow'
              : 'text-slate-300 hover:bg-slate-800'
          }`}
        >
          Stock Awal Tahun (Start)
        </button>
        <button
          type="button"
          onClick={() => setSubTab('PRGR')}
          className={`min-h-[40px] px-4 py-2 rounded-xl text-xs font-extrabold transition ${
            subTab === 'PRGR' ? 'bg-yellow-400 text-slate-950 shadow' : 'text-slate-300 hover:bg-slate-800'
          }`}
        >
          Tabel PR-GR ({appState.prgrList.length})
        </button>
        <button
          type="button"
          onClick={() => setSubTab('EQUIPMENT')}
          className={`min-h-[40px] px-4 py-2 rounded-xl text-xs font-extrabold transition ${
            subTab === 'EQUIPMENT'
              ? 'bg-yellow-400 text-slate-950 shadow'
              : 'text-slate-300 hover:bg-slate-800'
          }`}
        >
          Master Equipment ({appState.masterEquip.length})
        </button>
        <button
          type="button"
          onClick={() => setSubTab('EMPLOYEE')}
          className={`min-h-[40px] px-4 py-2 rounded-xl text-xs font-extrabold transition ${
            subTab === 'EMPLOYEE'
              ? 'bg-yellow-400 text-slate-950 shadow'
              : 'text-slate-300 hover:bg-slate-800'
          }`}
        >
          Master Karyawan SMA ({appState.masterEmployees.length})
        </button>
      </div>

      {/* SUB-TAB 1: SOH ORACLE (23 COLUMNS) + RECONCILIATION MATRIX */}
      {subTab === 'SOH' && (
        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
          <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-3">
            <div>
              <h2 className="text-base font-extrabold text-white">
                SOH Oracle (C0013W1) &amp; Rekonsiliasi Stok Fisik
              </h2>
              <p className="text-xs text-slate-400 mt-0.5">
                {appState.sohSourceRowCount ? (
                  <>
                    Sumber SOH Oracle: <strong className="text-sky-300">{appState.sohSourceRowCount} baris Excel</strong> &rarr;{' '}
                  </>
                ) : null}
                <strong className="text-emerald-300">{activePartsCount} SKU Aktif (Y)</strong> &bull;{' '}
                <strong className="text-rose-300">{inactivePartsCount} Non-Active (N)</strong> &bull;{' '}
                Tampil: <strong className="text-yellow-300">{sohViewMode === 'ORACLE' ? oracleDisplayRows.length : inventoryRows.length}</strong> baris
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <div className="bg-[#0b1120] border border-slate-700 rounded-xl p-1 flex items-center gap-1">
                <button
                  type="button"
                  onClick={() => setSohViewMode('ORACLE')}
                  className={`px-3 py-1.5 rounded-lg text-[11px] font-extrabold transition ${
                    sohViewMode === 'ORACLE'
                      ? 'bg-sky-500 text-slate-950'
                      : 'text-slate-300 hover:text-white'
                  }`}
                >
                  Format SOH Oracle (23 Kolom)
                </button>
                <button
                  type="button"
                  onClick={() => setSohViewMode('MATRIX')}
                  className={`px-3 py-1.5 rounded-lg text-[11px] font-extrabold transition ${
                    sohViewMode === 'MATRIX'
                      ? 'bg-yellow-400 text-slate-950'
                      : 'text-slate-300 hover:text-white'
                  }`}
                >
                  Kontrol SOH + IN/OUT (DISC.CHEK)
                </button>
              </div>
              {!isViewer && onUpdateSyncDate && (
                <div className="flex items-center gap-1.5 bg-[#0b1120] border border-slate-700 rounded-xl px-2 py-1">
                  <input
                    type="date"
                    disabled={isWriteLocked}
                    value={dateDraft}
                    onChange={(e) => setDateDraft(e.target.value)}
                    className="bg-transparent text-xs font-mono font-bold text-yellow-300 focus:outline-none disabled:opacity-50"
                    title="Tanggal Update SOH Oracle"
                  />
                  <button
                    type="button"
                    disabled={isWriteLocked}
                    onClick={() => onUpdateSyncDate(dateDraft)}
                    className="px-2.5 py-1 rounded-lg bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 font-extrabold text-[11px]"
                  >
                    Update Tgl
                  </button>
                </div>
              )}
            </div>
          </div>

          <FormIntegrityBanner
            moduleTitle="SOH Oracle & Rekonsiliasi Stok"
            isOnlineReady={isOnlineReady}
            offlineReason={offlineReason}
            lastUpdate={appState.moduleUpdates?.soh}
            totalCount={appState.masterParts.length}
            countLabel="Total SKU Master"
            onConnectCloud={onConnectCloud}
          />

          <div className="flex flex-wrap items-end justify-between gap-2">
            <div className="flex flex-wrap items-end gap-2">
              <div className="w-48">
                <MultiSelectDropdown
                  label="Sub Inventory"
                  options={[
                    { value: 'HUBWH', label: 'HUBWH' },
                    { value: 'BACKLOG', label: 'BACKLOG' },
                    { value: 'UNKNOWN', label: 'UNKNOWN' },
                  ]}
                  selectedValues={selectedSubinvs}
                  onChange={setSelectedSubinvs}
                />
              </div>
              <div className="w-48">
                <MultiSelectDropdown
                  label="Status Active"
                  options={[
                    { value: 'Y', label: `Active: Y (${activePartsCount})` },
                    { value: 'N', label: `Non-Active: N (${inactivePartsCount})` },
                  ]}
                  selectedValues={activeFilter}
                  onChange={setActiveFilter}
                />
              </div>
              {sohViewMode === 'MATRIX' && (
                <div className="w-44">
                  <MultiSelectDropdown
                    label="Status DISC.CHEK"
                    options={[
                      { value: 'BALANCE', label: 'BALANCE' },
                      { value: 'PLUS', label: 'PLUS (+)' },
                      { value: 'MINUS', label: 'MINUS (-)' },
                    ]}
                    selectedValues={discFilter}
                    onChange={setDiscFilter}
                  />
                </div>
              )}
              <input
                type="text"
                value={monSearch}
                onChange={(e) => setMonSearch(e.target.value)}
                placeholder="Cari Item Number, Desc, Long Desc, Locator..."
                className="min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs text-white w-64"
              />
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => {
                  downloadDatasetTemplate('SOH', appState);
                  showToast('Data/Template SOH Oracle (.xlsx) berhasil diunduh.', 'success');
                }}
                className="min-h-[40px] px-3 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-bold text-slate-200"
              >
                Download Data/Template SOH
              </button>
              {!isViewer && (
                <button
                  type="button"
                  onClick={onOpenAddItem}
                  className="min-h-[40px] px-3.5 rounded-xl bg-yellow-400 hover:bg-yellow-300 text-slate-950 font-extrabold text-xs"
                >
                  + Item Master
                </button>
              )}
            </div>
          </div>

          {sohViewMode === 'ORACLE' ? (
            <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-[600px]">
              <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                <thead className="bg-slate-900 text-slate-200 sticky top-0 z-10">
                  <tr>
                    <th className="py-2.5 px-3">Organization</th>
                    <th className="py-2.5 px-3">Item Number</th>
                    <th className="py-2.5 px-3">Description</th>
                    <th className="py-2.5 px-3">Long Description</th>
                    <th className="py-2.5 px-2 text-center">Inventory Item</th>
                    <th className="py-2.5 px-2 text-center">Active</th>
                    <th className="py-2.5 px-2 text-center">Stockable</th>
                    <th className="py-2.5 px-2 text-center">Purchasable</th>
                    <th className="py-2.5 px-2 text-center">Transactable</th>
                    <th className="py-2.5 px-2 text-center">Use Cost</th>
                    <th className="py-2.5 px-2 text-center">Revision</th>
                    <th className="py-2.5 px-2">Project</th>
                    <th className="py-2.5 px-2">Task</th>
                    <th className="py-2.5 px-3 text-right text-yellow-300">SoH</th>
                    <th className="py-2.5 px-2">SN</th>
                    <th className="py-2.5 px-2">UoM</th>
                    <th className="py-2.5 px-3">Locator</th>
                    <th className="py-2.5 px-3">Subinventory</th>
                    <th className="py-2.5 px-3 text-right">List Price</th>
                    <th className="py-2.5 px-3">Catalogue</th>
                    <th className="py-2.5 px-3 text-right">Unit Value</th>
                    <th className="py-2.5 px-3 text-right">Total Value</th>
                    <th className="py-2.5 px-3">Valuation Unit</th>
                    {!isViewer && <th className="py-2.5 px-3 text-center">Aksi</th>}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-800">
                  {oracleDisplayRows.slice((sohPage - 1) * PAGE_SIZE, sohPage * PAGE_SIZE).map((r) => (
                    <tr
                      key={r.key}
                      className={`hover:bg-slate-800/60 ${r.active === 'N' ? 'opacity-70 bg-rose-950/15' : ''}`}
                    >
                      <td className="py-2 px-3 font-mono text-slate-300">{r.org}</td>
                      <td className="py-2 px-3 font-mono font-bold text-white">{r.itemNumber}</td>
                      <td className="py-2 px-3 text-slate-200">{r.description}</td>
                      <td className="py-2 px-3 font-mono text-yellow-400">{r.longDescription}</td>
                      <td className="py-2 px-2 text-center font-mono">{r.inventoryItem}</td>
                      <td className="py-2 px-2 text-center">
                        <span
                          className={`px-2 py-0.5 rounded font-mono font-black text-[11px] ${
                            r.active === 'Y'
                              ? 'bg-emerald-500/20 text-emerald-300'
                              : 'bg-rose-500/20 text-rose-300'
                          }`}
                        >
                          {r.active}
                        </span>
                      </td>
                      <td className="py-2 px-2 text-center font-mono">{r.stockable}</td>
                      <td className="py-2 px-2 text-center font-mono">{r.purchasable}</td>
                      <td className="py-2 px-2 text-center font-mono">{r.transactable}</td>
                      <td className="py-2 px-2 text-center font-mono">{r.useCost}</td>
                      <td className="py-2 px-2 text-center font-mono">{r.revision}</td>
                      <td className="py-2 px-2 text-slate-400">{r.project || ''}</td>
                      <td className="py-2 px-2 text-slate-400">{r.task || ''}</td>
                      <td className="py-2 px-3 text-right font-mono font-black text-yellow-300 tabular-nums">
                        {r.soh}
                      </td>
                      <td className="py-2 px-2 text-slate-400">{r.sn || ''}</td>
                      <td className="py-2 px-2">{r.uom}</td>
                      <td className="py-2 px-3 font-mono text-slate-300">{r.locator}</td>
                      <td className="py-2 px-3 font-bold text-sky-300">{r.subinventory}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums">
                        {r.listPrice.toLocaleString('id-ID')}
                      </td>
                      <td className="py-2 px-3 font-bold text-slate-200">{r.catalogue}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums">
                        {r.unitValue.toLocaleString('id-ID', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                      </td>
                      <td className="py-2 px-3 text-right font-mono font-bold text-emerald-300 tabular-nums">
                        {r.totalValue.toLocaleString('id-ID', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                      </td>
                      <td className="py-2 px-3 font-mono text-slate-400">{r.valuationUnit}</td>
                      {!isViewer && (
                        <td className="py-2 px-3 text-center">
                          <button
                            type="button"
                            disabled={!isOnlineReady || isSubmitting}
                            onClick={() => onOpenEditItem(r.idx)}
                            className="min-h-[30px] px-2.5 py-1 rounded-lg bg-yellow-400/20 hover:bg-yellow-400 text-yellow-300 hover:text-slate-950 font-bold text-[11px] disabled:opacity-40 disabled:cursor-not-allowed"
                          >
                            Edit
                          </button>
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          ) : (
            <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-[600px]">
              <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                <thead className="bg-slate-900 text-slate-300 sticky top-0 z-10">
                  <tr>
                    <th className="py-2.5 px-3">Item Number</th>
                    <th className="py-2.5 px-2 text-center">ACTIVE (Y/N)</th>
                    <th className="py-2.5 px-3 text-yellow-400">CONS PN (&quot;AA&quot;&amp;)</th>
                    <th className="py-2.5 px-3">Item Description</th>
                    <th className="py-2.5 px-2">Catalogue</th>
                    <th className="py-2.5 px-2">Primary UoM</th>
                    <th className="py-2.5 px-2">Locator</th>
                    <th className="py-2.5 px-2 text-right">Start</th>
                    <th className="py-2.5 px-2 text-right text-emerald-400">IN</th>
                    <th className="py-2.5 px-2 text-right text-rose-400">OUT</th>
                    <th className="py-2.5 px-2 text-right text-yellow-400">SOH Fisik</th>
                    <th className="py-2.5 px-2 text-right">SoH (Oracle)</th>
                    <th className="py-2.5 px-2 text-center">DISC.CHEK</th>
                    <th className="py-2.5 px-3 text-right">Value (IDR)</th>
                    {!isViewer && <th className="py-2.5 px-3 text-center">Aksi</th>}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-800">
                  {inventoryRows.slice((sohPage - 1) * PAGE_SIZE, sohPage * PAGE_SIZE).map((r) => (
                    <tr
                      key={r.itemNumber}
                      className={`hover:bg-slate-800/60 ${r.activeFlag === 'N' ? 'opacity-75 bg-rose-950/15' : ''}`}
                    >
                      <td className="py-2.5 px-3 font-mono font-bold text-white">{r.itemNumber}</td>
                      <td className="py-2.5 px-2 text-center">
                        <span
                          className={`px-2 py-0.5 rounded font-mono font-black text-[11px] ${
                            r.activeFlag === 'Y'
                              ? 'bg-emerald-500/20 text-emerald-300'
                              : 'bg-rose-500/20 text-rose-300'
                          }`}
                        >
                          {r.activeFlag}
                        </span>
                      </td>
                      <td className="py-2.5 px-3 font-mono text-yellow-400">{r.consPn}</td>
                      <td className="py-2.5 px-3 text-slate-200">{r.description}</td>
                      <td className="py-2.5 px-2 font-mono font-bold text-sky-400">{r.catalogue || r.cat3}</td>
                      <td className="py-2.5 px-2">{r.uom}</td>
                      <td className="py-2.5 px-2 font-mono text-slate-300">{r.locator}</td>
                      <td className="py-2.5 px-2 text-right font-mono tabular-nums">{r.startQty}</td>
                      <td className="py-2.5 px-2 text-right font-mono text-emerald-400 tabular-nums">+{r.inQty}</td>
                      <td className="py-2.5 px-2 text-right font-mono text-rose-400 tabular-nums">-{r.outQty}</td>
                      <td className="py-2.5 px-2 text-right font-mono font-black text-yellow-400 tabular-nums">{r.sohFisik}</td>
                      <td className="py-2.5 px-2 text-right font-mono text-slate-300 tabular-nums">{r.oracleSoh}</td>
                      <td className="py-2.5 px-2 text-center">
                        {r.discChek === 'BALANCE' ? (
                          <span className="px-2 py-0.5 rounded bg-emerald-500/20 text-emerald-300 font-bold">BALANCE</span>
                        ) : r.discChek === 'PLUS' ? (
                          <span className="px-2 py-0.5 rounded bg-amber-500/20 text-amber-300 font-bold">PLUS (+{r.discSoh})</span>
                        ) : (
                          <span className="px-2 py-0.5 rounded bg-rose-500/20 text-rose-300 font-bold">MINUS ({r.discSoh})</span>
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono tabular-nums">{formatIDR(r.stockValue)}</td>
                      {!isViewer && (
                        <td className="py-2.5 px-3 text-center">
                          <button
                            type="button"
                            disabled={!isOnlineReady || isSubmitting}
                            onClick={() => onOpenEditItem(r._idx)}
                            className="min-h-[34px] px-2.5 py-1 rounded-lg bg-yellow-400/20 hover:bg-yellow-400 text-yellow-300 hover:text-slate-950 font-bold text-[11px] disabled:opacity-40 disabled:cursor-not-allowed"
                          >
                            Edit
                          </button>
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-400 pt-1">
            {(() => {
              const total = sohViewMode === 'ORACLE' ? oracleDisplayRows.length : inventoryRows.length;
              const maxPage = Math.max(1, Math.ceil(total / PAGE_SIZE));
              const cur = Math.min(sohPage, maxPage);
              return (
                <>
                  <span>
                    Menampilkan {total === 0 ? 0 : (cur - 1) * PAGE_SIZE + 1}–{Math.min(cur * PAGE_SIZE, total)} dari{' '}
                    <strong className="text-white">{total.toLocaleString('id-ID')}</strong> baris (Hal. {cur}/{maxPage})
                  </span>
                  <div className="flex gap-1.5">
                    <button
                      type="button"
                      disabled={cur <= 1}
                      onClick={() => setSohPage(Math.max(1, cur - 1))}
                      className="px-3 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-bold"
                    >
                      &lsaquo; Prev
                    </button>
                    <button
                      type="button"
                      disabled={cur >= maxPage}
                      onClick={() => setSohPage(Math.min(maxPage, cur + 1))}
                      className="px-3 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-bold"
                    >
                      Next &rsaquo;
                    </button>
                  </div>
                </>
              );
            })()}
          </div>
        </div>
      )}

      {/* SUB-TAB 2: ITEM MASTER (21 EXACT ORACLE EXCEL COLUMNS) */}
      {subTab === 'ITEM_MASTER' && (
        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
          <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-3">
            <div>
              <h2 className="text-base font-extrabold text-white">
                Item Master (Format Excel Oracle &bull; 25 Kolom + Active Y/N)
              </h2>
              <p className="text-xs text-slate-400 mt-0.5">
                Menampilkan seluruh header Item Master sesuai file Excel Oracle (<code className="text-yellow-300">Item ID, Organization ID, CONS PN, Item Number, Description</code> s/d{' '}
                <code className="text-yellow-300">Revision Control Code</code>).
              </p>
            </div>
            <div className="flex flex-wrap items-end gap-2">
              <div className="w-48">
                <MultiSelectDropdown
                  label="Status Active"
                  options={[
                    { value: 'Y', label: `Active: Y (${activePartsCount})` },
                    { value: 'N', label: `Non-Active: N (${inactivePartsCount})` },
                  ]}
                  selectedValues={imActiveFilter}
                  onChange={setImActiveFilter}
                />
              </div>
              <input
                type="text"
                value={imSearch}
                onChange={(e) => setImSearch(e.target.value)}
                placeholder="Cari Item Number, CONS PN, Desc, Item ID..."
                className="min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs text-white w-60"
              />
              <button
                type="button"
                onClick={() => {
                  downloadDatasetTemplate('ITEM_MASTER', appState);
                  showToast('Data/Template Item Master (.xlsx) berhasil diunduh.', 'success');
                }}
                className="min-h-[40px] px-3 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-bold text-slate-200"
              >
                Download Data/Template
              </button>
              {!isViewer && (
                <>
                  <label className={`min-h-[40px] px-3.5 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-slate-200 text-xs font-bold flex items-center ${isWriteLocked ? 'opacity-45 cursor-not-allowed pointer-events-none' : 'cursor-pointer'}`}>
                    <span>{pendingItemMasterFile ? pendingItemMasterFile.name : 'Choose File Excel'}</span>
                    <input
                      key={itemMasterInputKey}
                      type="file"
                      disabled={isWriteLocked}
                      accept=".xlsx,.xls,.csv"
                      className="hidden"
                      onChange={(e) => setPendingItemMasterFile(e.target.files?.[0] || null)}
                    />
                  </label>
                  <button
                    type="button"
                    disabled={!pendingItemMasterFile || isWriteLocked}
                    onClick={() => {
                      if (!pendingItemMasterFile) return;
                      onImportDataset(pendingItemMasterFile, 'ITEM_MASTER');
                      setPendingItemMasterFile(null);
                      setItemMasterInputKey((k) => k + 1);
                    }}
                    className="min-h-[40px] px-3.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                  >
                    {isSubmitting ? 'Memproses...' : !isOnlineReady ? 'Upload Terkunci' : 'Upload Item Master'}
                  </button>
                  <button
                    type="button"
                    disabled={isWriteLocked}
                    onClick={onOpenAddItem}
                    className="min-h-[40px] px-3.5 rounded-xl bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 font-extrabold text-xs"
                  >
                    + Item Master
                  </button>
                </>
              )}
            </div>
          </div>

          <FormIntegrityBanner
            moduleTitle="Item Master Oracle"
            isOnlineReady={isOnlineReady}
            offlineReason={offlineReason}
            lastUpdate={appState.moduleUpdates?.itemMaster}
            totalCount={appState.masterParts.length}
            countLabel="Total Item Master"
            onConnectCloud={onConnectCloud}
          />

          <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-[600px]">
            <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
              <thead className="bg-slate-900 text-slate-200 sticky top-0 z-10">
                <tr>
                  <th className="py-2.5 px-3">Item ID</th>
                  <th className="py-2.5 px-3">Organization ID</th>
                  <th className="py-2.5 px-3 text-yellow-400">CONS PN</th>
                  <th className="py-2.5 px-3 text-emerald-300">Item Number</th>
                  <th className="py-2.5 px-3">Description</th>
                  <th className="py-2.5 px-2">Material Category</th>
                  <th className="py-2.5 px-3">Material Category Description</th>
                  <th className="py-2.5 px-3 text-yellow-400">Long Description</th>
                  <th className="py-2.5 px-2">Primary UoM</th>
                  <th className="py-2.5 px-2">Item Type</th>
                  <th className="py-2.5 px-2">Organization Code</th>
                  <th className="py-2.5 px-3">Purchasing Catalogue</th>
                  <th className="py-2.5 px-3">Inventory Catalogue</th>
                  <th className="py-2.5 px-3">Costing Catalogue</th>
                  <th className="py-2.5 px-3 text-right">List Price</th>
                  <th className="py-2.5 px-2">Status</th>
                  <th className="py-2.5 px-2 text-center">Stocked Enabled</th>
                  <th className="py-2.5 px-2 text-center">Inventory Asset Value</th>
                  <th className="py-2.5 px-2 text-center">Purchasing Enabled</th>
                  <th className="py-2.5 px-2 text-center">Allow Item Desc Update</th>
                  <th className="py-2.5 px-2 text-center">Inventory Item Flag</th>
                  <th className="py-2.5 px-2 text-center">Costing Enabled</th>
                  <th className="py-2.5 px-2 text-center">Transaction Enabled</th>
                  <th className="py-2.5 px-2 text-center">Common Supply Project Demand</th>
                  <th className="py-2.5 px-3">Revision Control Code</th>
                  <th className="py-2.5 px-2 text-center">ACTIVE (Y/N)</th>
                  {!isViewer && <th className="py-2.5 px-3 text-center">Aksi</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-800">
                {filteredItemMaster.slice((imPage - 1) * PAGE_SIZE, imPage * PAGE_SIZE).map((p) => {
                  const activeFlag: 'Y' | 'N' = p.isActive === false ? 'N' : 'Y';
                  const catCode = p.materialCategory || p.catalogue || getMaterialCat3(p.description);
                  const catDesc = p.materialCategoryDesc || p.inventoryCatalogue || p.catalogue || 'SPARE PARTS';
                  const longCode = p.longDescription || getConsPN(p.itemNumber);
                  const consPnVal = getConsPN(p.itemNumber);
                  return (
                    <tr
                      key={`${p.itemNumber}-${p._idx}`}
                      className={`hover:bg-slate-800/60 ${activeFlag === 'N' ? 'opacity-70 bg-rose-950/15' : ''}`}
                    >
                      <td className="py-2 px-3 font-mono text-slate-400">{p.itemId || '-'}</td>
                      <td className="py-2 px-3 font-mono text-slate-400">{p.organizationId || '300000004744115'}</td>
                      <td className="py-2 px-3 font-mono font-bold text-yellow-400">{consPnVal}</td>
                      <td className="py-2 px-3 font-mono font-bold text-emerald-300">{p.itemNumber}</td>
                      <td className="py-2 px-3 font-semibold text-white">{p.description}</td>
                      <td className="py-2 px-2 font-mono font-bold text-sky-300">{catCode}</td>
                      <td className="py-2 px-3 text-slate-200">{catDesc}</td>
                      <td className="py-2 px-3 font-mono font-bold text-yellow-400">{longCode}</td>
                      <td className="py-2 px-2">{p.uom}</td>
                      <td className="py-2 px-2 font-mono">{p.itemType || catCode}</td>
                      <td className="py-2 px-2 font-mono">{p.organizationCode || 'SMIO'}</td>
                      <td className="py-2 px-3 text-slate-300">
                        {p.purchasingCatalogue || 'SPARE PARTS/CONSUMABLES'}
                      </td>
                      <td className="py-2 px-3 text-slate-300">
                        {p.inventoryCatalogue || p.catalogue || 'SPARE PARTS/CONSUMABLES'}
                      </td>
                      <td className="py-2 px-3 text-slate-300">
                        {p.costingCatalogue || 'CONSUMABLE VALUATED'}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums">
                        {Number(p.listPrice ?? p.unitValue ?? 0).toLocaleString('id-ID')}
                      </td>
                      <td className="py-2 px-2">{p.statusText || (activeFlag === 'Y' ? 'Active' : 'Inactive')}</td>
                      <td className="py-2 px-2 text-center">{p.stockedEnabled || 'Yes'}</td>
                      <td className="py-2 px-2 text-center">{p.inventoryAssetValue || 'Yes'}</td>
                      <td className="py-2 px-2 text-center font-mono">{p.purchasingEnabled || 'Y'}</td>
                      <td className="py-2 px-2 text-center font-mono">{p.allowItemDescUpdate || 'Y'}</td>
                      <td className="py-2 px-2 text-center font-mono">{p.inventoryItemFlag || 'Y'}</td>
                      <td className="py-2 px-2 text-center font-mono">{p.costingEnabled || 'Y'}</td>
                      <td className="py-2 px-2 text-center font-mono">{p.transactionEnabled || 'Y'}</td>
                      <td className="py-2 px-2 text-center font-mono">{p.commonSupplyProjectDemand || 'Y'}</td>
                      <td className="py-2 px-3 font-mono text-slate-400">
                        {p.revisionControlCode || p.revision || '1'}
                      </td>
                      <td className="py-2 px-2 text-center">
                        <span
                          className={`px-2 py-0.5 rounded font-mono font-black text-[11px] ${
                            activeFlag === 'Y'
                              ? 'bg-emerald-500/20 text-emerald-300'
                              : 'bg-rose-500/20 text-rose-300'
                          }`}
                        >
                          {activeFlag}
                        </span>
                      </td>
                      {!isViewer && (
                        <td className="py-2 px-3 text-center">
                          <button
                            type="button"
                            disabled={!isOnlineReady || isSubmitting}
                            onClick={() => onOpenEditItem(p._idx)}
                            className="min-h-[30px] px-2.5 py-1 rounded-lg bg-yellow-400/20 hover:bg-yellow-400 text-yellow-300 hover:text-slate-950 font-bold text-[11px] disabled:opacity-40 disabled:cursor-not-allowed"
                          >
                            Edit
                          </button>
                        </td>
                      )}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-400 pt-1">
            {(() => {
              const total = filteredItemMaster.length;
              const maxPage = Math.max(1, Math.ceil(total / PAGE_SIZE));
              const cur = Math.min(imPage, maxPage);
              return (
                <>
                  <span>
                    Menampilkan {total === 0 ? 0 : (cur - 1) * PAGE_SIZE + 1}–{Math.min(cur * PAGE_SIZE, total)} dari{' '}
                    <strong className="text-white">{total.toLocaleString('id-ID')}</strong> item master (Hal. {cur}/{maxPage})
                  </span>
                  <div className="flex gap-1.5">
                    <button
                      type="button"
                      disabled={cur <= 1}
                      onClick={() => setImPage(Math.max(1, cur - 1))}
                      className="px-3 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-bold"
                    >
                      &lsaquo; Prev
                    </button>
                    <button
                      type="button"
                      disabled={cur >= maxPage}
                      onClick={() => setImPage(Math.min(maxPage, cur + 1))}
                      className="px-3 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-bold"
                    >
                      Next &rsaquo;
                    </button>
                  </div>
                </>
              );
            })()}
          </div>
        </div>
      )}

      {/* SUB-TAB 3: STOCK AWAL TAHUN (FORM INPUT KE START + TABEL 8 KOLOM) */}
      {subTab === 'START_STOCK' && (
        <div className="space-y-4">
          {/* Form Input Stock Awal Tahun ke kolom Start */}
          {!isViewer && (
            <form
              onSubmit={handleStartFormSubmit}
              className="bg-[#111827] border border-yellow-500/40 rounded-2xl p-5 space-y-4"
            >
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                <div>
                  <span className="px-2.5 py-0.5 rounded bg-yellow-400/20 text-yellow-300 text-[10px] font-extrabold uppercase">
                    FORM STOCK AWAL TAHUN ({yearLabel}) &bull; MASUK KE KOLOM START
                  </span>
                  <h2 className="text-base font-extrabold text-white mt-1">
                    Input / Koreksi Stock Awal Tahun (START QTY {yearLabel})
                  </h2>
                  <p className="text-xs text-slate-400">
                    Nilai yang disimpan di sini masuk langsung ke kolom <strong className="text-yellow-300">Start</strong> dan tetap terjaga saat update SOH Oracle harian.
                  </p>
                </div>
                <div className="text-xs bg-[#0b1120] border border-slate-800 rounded-xl px-3 py-2 text-slate-300">
                  Status Baseline Start:{' '}
                  <strong className={appState.hasStartStock ? 'text-emerald-400' : 'text-amber-300'}>
                    {appState.hasStartStock ? 'Terkunci (Stock Awal Aktif)' : 'Belum Dikunci'}
                  </strong>
                </div>
              </div>

              <FormIntegrityBanner
                moduleTitle="Stock Awal Tahun (Start Qty)"
                isOnlineReady={isOnlineReady}
                offlineReason={offlineReason}
                lastUpdate={appState.moduleUpdates?.startStock}
                totalCount={startStockRows.length}
                countLabel="Baris Start Qty"
                onConnectCloud={onConnectCloud}
              />

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                <div>
                  <label className="block text-[11px] font-bold text-slate-300 mb-1">
                    Part Number *
                  </label>
                  <DataListInput
                    value={stPartNo}
                    onChange={(val) => {
                      const up = val.toUpperCase();
                      setStPartNo(up);
                      fillStartFormFromPart(up, stSubinv);
                    }}
                    onSelectOption={(opt) => {
                      setStPartNo(opt.value);
                      fillStartFormFromPart(opt.value, stSubinv);
                    }}
                    options={partDataListOptions}
                    placeholder="Ketik / Pilih Part Number..."
                    uppercase
                    required
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-bold text-slate-300 mb-1">
                    Part Number Alternativ
                  </label>
                  <input
                    type="text"
                    value={stAltPn}
                    onChange={(e) => setStAltPn(e.target.value.toUpperCase())}
                    placeholder="Opsional..."
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono text-xs uppercase focus:outline-none focus:border-yellow-400"
                  />
                </div>
                <div className="sm:col-span-2">
                  <label className="block text-[11px] font-bold text-slate-300 mb-1">
                    Description *
                  </label>
                  <input
                    type="text"
                    required
                    value={stDesc}
                    onChange={(e) => setStDesc(e.target.value.toUpperCase())}
                    placeholder="Nama / Deskripsi Material..."
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-semibold text-xs uppercase focus:outline-none focus:border-yellow-400"
                  />
                </div>

                <div>
                  <label className="block text-[11px] font-bold text-slate-300 mb-1">
                    Material Category
                  </label>
                  <input
                    type="text"
                    value={stMatCat}
                    onChange={(e) => setStMatCat(e.target.value.toUpperCase())}
                    placeholder="Contoh: FILTER & SEPARATION"
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white text-xs uppercase focus:outline-none focus:border-yellow-400"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-bold text-slate-300 mb-1">
                    Sub Inventory *
                  </label>
                  <select
                    value={stSubinv}
                    onChange={(e) => {
                      const nextSub = e.target.value as 'HUBWH' | 'BACKLOG' | 'GST01' | 'UNKNOWN';
                      setStSubinv(nextSub);
                      if (stPartNo.trim()) fillStartFormFromPart(stPartNo, nextSub);
                    }}
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-bold text-xs focus:outline-none focus:border-yellow-400"
                  >
                    <option value="HUBWH">HUBWH</option>
                    <option value="BACKLOG">BACKLOG</option>
                    <option value="GST01">GST01 (Lubricant)</option>
                    <option value="UNKNOWN">UNKNOWN</option>
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-bold text-slate-300 mb-1">
                    Sub Locator
                  </label>
                  <input
                    type="text"
                    value={stLocator}
                    onChange={(e) => setStLocator(e.target.value.toUpperCase())}
                    placeholder="Contoh: 0101D0802"
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono text-xs uppercase focus:outline-none focus:border-yellow-400"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-bold text-slate-300 mb-1">
                    Equipment
                  </label>
                  <DataListInput
                    value={stEquip}
                    onChange={(val) => setStEquip(val.toUpperCase())}
                    options={equipDataListOptions}
                    placeholder="Contoh: EXCAVATOR HITACHI"
                    uppercase
                  />
                </div>
              </div>

              <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3 pt-1">
                <div className="w-full sm:w-56">
                  <label className="block text-[11px] font-bold text-yellow-300 mb-1">
                    START QTY {yearLabel} *
                  </label>
                  <input
                    type="number"
                    min="0"
                    step="any"
                    required
                    value={stQty}
                    onChange={(e) => setStQty(e.target.value)}
                    className="w-full min-h-[44px] bg-[#0b1120] border border-yellow-500/60 rounded-xl px-3 text-yellow-300 font-mono font-black text-base focus:outline-none focus:border-yellow-400"
                  />
                </div>
                <button
                  type="submit"
                  disabled={isWriteLocked}
                  className="min-h-[44px] px-6 py-2.5 rounded-xl bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 font-extrabold text-xs shadow-lg"
                >
                  {isSubmitting ? 'Menyimpan...' : !isOnlineReady ? 'Terkunci (Offline)' : 'Simpan Stock Awal ke Start'}
                </button>
              </div>
            </form>
          )}

          {/* Tabel Stock Awal Tahun (Exact 8 Capture Headers) */}
          <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
            <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-3">
              <div>
                <h3 className="text-base font-extrabold text-white">
                  Tabel Stock Awal Tahun (START QTY {yearLabel})
                </h3>
                <p className="text-xs text-slate-400 mt-0.5">
                  Tampil: <strong className="text-white">{startStockRows.length}</strong> baris &bull; Total Start Qty:{' '}
                  <strong className="text-yellow-300 font-mono">{totalStartQtySum.toLocaleString('id-ID')}</strong>
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <select
                  value={startSubFilter}
                  onChange={(e) =>
                    setStartSubFilter(e.target.value as 'ALL' | 'HUBWH' | 'BACKLOG' | 'GST01' | 'UNKNOWN')
                  }
                  className="min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-bold text-white"
                >
                  <option value="ALL">Sub Inventory: Semua</option>
                  <option value="HUBWH">HUBWH</option>
                  <option value="BACKLOG">BACKLOG</option>
                  <option value="GST01">GST01 (Lubricant)</option>
                  <option value="UNKNOWN">UNKNOWN</option>
                </select>
                <input
                  type="text"
                  value={startSearch}
                  onChange={(e) => setStartSearch(e.target.value)}
                  placeholder="Cari Part Number, Desc, Category, Equipment..."
                  className="min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs text-white w-60"
                />
                <button
                  type="button"
                  onClick={() => {
                    downloadDatasetTemplate('START_STOCK', appState);
                    showToast('Data/Template Stock Awal Tahun (.xlsx) diunduh.', 'success');
                  }}
                  className="min-h-[40px] px-3 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-bold text-slate-200"
                >
                  Download Data/Template
                </button>
                {!isViewer && (
                  <>
                    <label className={`min-h-[40px] px-3.5 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-slate-200 text-xs font-bold flex items-center ${isWriteLocked ? 'opacity-45 cursor-not-allowed pointer-events-none' : 'cursor-pointer'}`}>
                      <span>{pendingStartFile ? pendingStartFile.name : 'Choose File Excel'}</span>
                      <input
                        key={startInputKey}
                        type="file"
                        disabled={isWriteLocked}
                        accept=".xlsx,.xls,.csv"
                        className="hidden"
                        onChange={(e) => setPendingStartFile(e.target.files?.[0] || null)}
                      />
                    </label>
                    <button
                      type="button"
                      disabled={!pendingStartFile || isWriteLocked}
                      onClick={() => {
                        if (!pendingStartFile) return;
                        onImportDataset(pendingStartFile, 'START_STOCK');
                        setPendingStartFile(null);
                        setStartInputKey((k) => k + 1);
                      }}
                      className="min-h-[40px] px-3.5 rounded-xl bg-blue-600 hover:bg-blue-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                    >
                      {isSubmitting ? 'Memproses...' : !isOnlineReady ? 'Upload Terkunci' : 'Upload Stock Awal'}
                    </button>
                  </>
                )}
              </div>
            </div>

            <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-[550px]">
              <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                <thead className="bg-[#0c4a6e] text-white sticky top-0 z-10">
                  <tr>
                    <th className="py-2.5 px-3">PART NUMBER</th>
                    <th className="py-2.5 px-3">PART NUMBER ALTERNATIV</th>
                    <th className="py-2.5 px-3">DESCRIPTION</th>
                    <th className="py-2.5 px-3">MATERIAL CATEGORY</th>
                    <th className="py-2.5 px-3 text-center">SUB INVENTORY</th>
                    <th className="py-2.5 px-3">SUB LOCATOR</th>
                    <th className="py-2.5 px-3">EQUIPMENT</th>
                    <th className="py-2.5 px-3 text-right">START QTY {yearLabel}</th>
                    {!isViewer && <th className="py-2.5 px-3 text-center">Aksi</th>}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-800">
                  {startStockRows.slice((startPage - 1) * PAGE_SIZE, startPage * PAGE_SIZE).map((r) => (
                    <tr key={r.key} className="hover:bg-slate-800/60">
                      <td className="py-2 px-3 font-mono font-bold text-white">{r.partNumber}</td>
                      <td className="py-2 px-3 font-mono text-slate-300">{r.altPartNumber || '-'}</td>
                      <td className="py-2 px-3 text-slate-200">{r.description}</td>
                      <td className="py-2 px-3 text-sky-300 font-semibold">{r.materialCategory}</td>
                      <td className="py-2 px-3 text-center font-bold text-emerald-300">{r.subinv}</td>
                      <td className="py-2 px-3 font-mono text-slate-300">{r.subLocator || '-'}</td>
                      <td className="py-2 px-3 text-slate-300">{r.equipment || '-'}</td>
                      <td className="py-2 px-3 text-right font-mono font-black text-yellow-300 tabular-nums">
                        {r.startQty}
                      </td>
                      {!isViewer && (
                        <td className="py-2 px-3 text-center">
                          <button
                            type="button"
                            onClick={() => {
                              setStPartNo(r.partNumber);
                              setStAltPn(r.altPartNumber);
                              setStDesc(r.description);
                              setStMatCat(r.materialCategory);
                              setStSubinv(r.subinv);
                              setStLocator(r.subLocator);
                              setStEquip(r.equipment);
                              setStQty(String(r.startQty));
                              showToast(`Data ${r.partNumber} (${r.subinv}) dimuat ke Form Start.`, 'info');
                            }}
                            className="min-h-[30px] px-2.5 py-1 rounded-lg bg-yellow-400/20 hover:bg-yellow-400 text-yellow-300 hover:text-slate-950 font-bold text-[11px]"
                          >
                            Edit ke Form
                          </button>
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-400 pt-1">
              {(() => {
                const total = startStockRows.length;
                const maxPage = Math.max(1, Math.ceil(total / PAGE_SIZE));
                const cur = Math.min(startPage, maxPage);
                return (
                  <>
                    <span>
                      Menampilkan {total === 0 ? 0 : (cur - 1) * PAGE_SIZE + 1}–{Math.min(cur * PAGE_SIZE, total)} dari{' '}
                      <strong className="text-white">{total.toLocaleString('id-ID')}</strong> baris (Hal. {cur}/{maxPage})
                    </span>
                    <div className="flex gap-1.5">
                      <button
                        type="button"
                        disabled={cur <= 1}
                        onClick={() => setStartPage(Math.max(1, cur - 1))}
                        className="px-3 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-bold"
                      >
                        &lsaquo; Prev
                      </button>
                      <button
                        type="button"
                        disabled={cur >= maxPage}
                        onClick={() => setStartPage(Math.min(maxPage, cur + 1))}
                        className="px-3 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-bold"
                      >
                        Next &rsaquo;
                      </button>
                    </div>
                  </>
                );
              })()}
            </div>
          </div>
        </div>
      )}

      {/* SUB-TAB 4: PR-GR FORMAT TABLE (53 EXACT ORACLE COLUMNS + COMPACT TOGGLE) */}
      {subTab === 'PRGR' && (
        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
          <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-3">
            <div>
              <h2 className="text-base font-extrabold text-white">Tabel Data Procurement PR-GR</h2>
              <p className="text-xs text-slate-400 mt-0.5">
                Menampilkan seluruh kolom PR-GR sesuai file Excel Oracle (<code className="text-yellow-300">Bu Name</code> s/d{' '}
                <code className="text-yellow-300">Total Days</code>).
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <div className="bg-[#0b1120] border border-slate-700 rounded-xl p-1 flex items-center gap-1">
                <button
                  type="button"
                  onClick={() => setPrgrViewMode('FULL')}
                  className={`px-3 py-1.5 rounded-lg text-[11px] font-extrabold transition ${
                    prgrViewMode === 'FULL'
                      ? 'bg-amber-500 text-slate-950'
                      : 'text-slate-300 hover:text-white'
                  }`}
                >
                  Format Excel (53 Kolom)
                </button>
                <button
                  type="button"
                  onClick={() => setPrgrViewMode('COMPACT')}
                  className={`px-3 py-1.5 rounded-lg text-[11px] font-extrabold transition ${
                    prgrViewMode === 'COMPACT'
                      ? 'bg-yellow-400 text-slate-950'
                      : 'text-slate-300 hover:text-white'
                  }`}
                >
                  Ringkas (12 Kolom)
                </button>
              </div>
              <input
                type="text"
                value={prgrSearch}
                onChange={(e) => setPrgrSearch(e.target.value)}
                placeholder="Cari PO, MSR, PR, Item, Supplier..."
                className="min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs text-white w-60"
              />
              <button
                type="button"
                onClick={() => {
                  downloadDatasetTemplate('PRGR', appState);
                  showToast('Data/Template PR-GR (.xlsx) berhasil diunduh.', 'success');
                }}
                className="min-h-[40px] px-3 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-bold text-slate-200"
              >
                Download Data/Template
              </button>
            </div>
          </div>

          <FormIntegrityBanner
            moduleTitle="Procurement PR-GR"
            isOnlineReady={isOnlineReady}
            offlineReason={offlineReason}
            lastUpdate={appState.moduleUpdates?.prgr}
            totalCount={appState.prgrList.length}
            countLabel="Total Baris PR-GR"
            onConnectCloud={onConnectCloud}
          />

          {prgrViewMode === 'FULL' ? (
            <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-[600px]">
              <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                <thead className="bg-slate-900 text-slate-200 sticky top-0 z-10">
                  <tr>
                    <th className="py-2.5 px-3">Bu Name</th>
                    <th className="py-2.5 px-3">PR Number</th>
                    <th className="py-2.5 px-3">MSR Number</th>
                    <th className="py-2.5 px-3">MSR Status</th>
                    <th className="py-2.5 px-3">MSR Creation Date</th>
                    <th className="py-2.5 px-3">MSR Approved Date</th>
                    <th className="py-2.5 px-3">MSR Type</th>
                    <th className="py-2.5 px-3">Part Number</th>
                    <th className="py-2.5 px-3">Item Description</th>
                    <th className="py-2.5 px-3">PR Desc</th>
                    <th className="py-2.5 px-2">Franco</th>
                    <th className="py-2.5 px-2 text-right">Qty</th>
                    <th className="py-2.5 px-3">Creation Date</th>
                    <th className="py-2.5 px-3">Approved Date</th>
                    <th className="py-2.5 px-3">PR Line Status</th>
                    <th className="py-2.5 px-2 text-center">Priority</th>
                    <th className="py-2.5 px-3">Ultimate Destination Date</th>
                    <th className="py-2.5 px-3">Deliver-to-Location</th>
                    <th className="py-2.5 px-3">Requester</th>
                    <th className="py-2.5 px-3">Equipment</th>
                    <th className="py-2.5 px-3">Department</th>
                    <th className="py-2.5 px-3">PO Number</th>
                    <th className="py-2.5 px-3">Supplier</th>
                    <th className="py-2.5 px-2">TOP</th>
                    <th className="py-2.5 px-2">PO Status</th>
                    <th className="py-2.5 px-2 text-right">Qty</th>
                    <th className="py-2.5 px-2">UoM</th>
                    <th className="py-2.5 px-3 text-right">Unit Cost</th>
                    <th className="py-2.5 px-3 text-right">Value</th>
                    <th className="py-2.5 px-2">Currency</th>
                    <th className="py-2.5 px-3 text-right">Home Currency</th>
                    <th className="py-2.5 px-3">Buyer</th>
                    <th className="py-2.5 px-3">Creation Date</th>
                    <th className="py-2.5 px-3">Approved Date (first time)</th>
                    <th className="py-2.5 px-3">Approved Date (revision)</th>
                    <th className="py-2.5 px-3">Date of Supply</th>
                    <th className="py-2.5 px-3">Expected Delivery Date</th>
                    <th className="py-2.5 px-3">Brand</th>
                    <th className="py-2.5 px-2 text-right">Outstanding Qty</th>
                    <th className="py-2.5 px-2 text-right">Canceled Quantity</th>
                    <th className="py-2.5 px-3">Canceled Date</th>
                    <th className="py-2.5 px-2 text-right">Received Qty</th>
                    <th className="py-2.5 px-3">Receipt Number</th>
                    <th className="py-2.5 px-3">Receipt Date</th>
                    <th className="py-2.5 px-3">Issued Date</th>
                    <th className="py-2.5 px-2 text-right">PR Approve Lead Time</th>
                    <th className="py-2.5 px-2 text-right">PO Approve Lead Time</th>
                    <th className="py-2.5 px-2 text-right">Supply Lead Time</th>
                    <th className="py-2.5 px-2 text-right">KPI Value (%)</th>
                    <th className="py-2.5 px-2 text-right">Receive Date to Ultimate Destination Date (%)</th>
                    <th className="py-2.5 px-2 text-right">Receive Date to Expected Delivery Date (%)</th>
                    <th className="py-2.5 px-3">Estimated Time Arrival</th>
                    <th className="py-2.5 px-2 text-right">Total Days</th>
                    {!isViewer && <th className="py-2.5 px-3 text-center">Aksi</th>}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-800">
                  {filteredPRGR.slice((prgrPage - 1) * PAGE_SIZE, prgrPage * PAGE_SIZE).map((r) => (
                    <tr key={`${r.poNumber}-${r.itemNumber}-${r._idx}`} className="hover:bg-slate-800/60">
                      <td className="py-2 px-3">{r.buName || 'SMA_GAG'}</td>
                      <td className="py-2 px-3 font-mono font-bold text-yellow-400">{r.prNumber || '-'}</td>
                      <td className="py-2 px-3 font-mono text-slate-300">{r.msrNumber || '-'}</td>
                      <td className="py-2 px-3">{r.msrStatus || (r.poNumber ? 'Closed' : 'PR Processed')}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.msrCreationDate || r.approvedDate)}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.msrApprovedDate || r.approvedDate)}</td>
                      <td className="py-2 px-3">{r.msrType || 'Regular'}</td>
                      <td className="py-2 px-3 font-mono font-bold text-sky-400">{r.itemNumber}</td>
                      <td className="py-2 px-3 text-slate-200">{r.description}</td>
                      <td className="py-2 px-3 text-slate-300">{r.prDesc || r.remarks || '-'}</td>
                      <td className="py-2 px-2">{r.franco || 'GAG'}</td>
                      <td className="py-2 px-2 text-right font-mono tabular-nums">{r.prQty ?? r.qtyPo}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.prCreationDate || r.approvedDate)}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.approvedDate)}</td>
                      <td className="py-2 px-3">{r.prLineStatus || 'APPROVED'}</td>
                      <td className="py-2 px-2 text-center font-bold text-amber-300">{r.priority}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.ultimateDestDate || r.approvedDate)}</td>
                      <td className="py-2 px-3">{r.deliverToLocation || 'GAG - C0013W1'}</td>
                      <td className="py-2 px-3">{r.requester || 'INV GAG LOGISTIC'}</td>
                      <td className="py-2 px-3">{r.equip || '-'}</td>
                      <td className="py-2 px-3 font-bold">{r.dept}</td>
                      <td className="py-2 px-3 font-mono font-bold text-white">{r.poNumber || '-'}</td>
                      <td className="py-2 px-3 text-slate-200">{r.supplier || '-'}</td>
                      <td className="py-2 px-2">{r.top || '60 Hari'}</td>
                      <td className="py-2 px-2 font-bold">
                        <span
                          className={`px-2 py-0.5 rounded text-[11px] ${
                            r.isOpen
                              ? 'bg-amber-500/20 text-amber-300'
                              : 'bg-emerald-500/20 text-emerald-300'
                          }`}
                        >
                          {r.poStatus || (r.isOpen ? 'OPEN' : 'CLOSED')}
                        </span>
                      </td>
                      <td className="py-2 px-2 text-right font-mono tabular-nums">{r.qtyPo}</td>
                      <td className="py-2 px-2">{r.uom || 'Each'}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums">
                        {Number(r.unitCost || 0).toLocaleString('id-ID')}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums">
                        {Number(r.totalValue ?? r.qtyPo * r.unitCost).toLocaleString('id-ID')}
                      </td>
                      <td className="py-2 px-2">{r.currency || 'IDR'}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums">
                        {Number(r.homeCurrency ?? r.qtyPo * r.unitCost).toLocaleString('id-ID')}
                      </td>
                      <td className="py-2 px-3">{r.buyer || '-'}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.poCreationDate || r.approvedDate)}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.approvedDateFirst || r.approvedDate)}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.approvedDateRevision)}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.dateOfSupply)}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.expectedDeliveryDate)}</td>
                      <td className="py-2 px-3">{r.brand || '-'}</td>
                      <td className="py-2 px-2 text-right font-mono font-bold text-amber-300 tabular-nums">
                        {r.realQtyOpen}
                      </td>
                      <td className="py-2 px-2 text-right font-mono tabular-nums">{r.cancelQty || 0}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.canceledDate)}</td>
                      <td className="py-2 px-2 text-right font-mono text-emerald-300 tabular-nums">
                        {r.receivedQty}
                      </td>
                      <td className="py-2 px-3 font-mono">{r.receiptNumber || '-'}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.receiptDate || r.refReceiptDate)}</td>
                      <td className="py-2 px-3 font-mono">{formatDisplayDate(r.issuedDate)}</td>
                      <td className="py-2 px-2 text-right font-mono">{r.prApproveLeadTime ?? 0}</td>
                      <td className="py-2 px-2 text-right font-mono">{r.poApproveLeadTime ?? 0}</td>
                      <td className="py-2 px-2 text-right font-mono">{r.supplyLeadTime ?? r.actualLeadDays}</td>
                      <td className="py-2 px-2 text-right font-mono">{r.kpiValuePct ?? '%'}</td>
                      <td className="py-2 px-2 text-right font-mono">{r.receiveToUltimatePct ?? '%'}</td>
                      <td className="py-2 px-2 text-right font-mono">{r.receiveToExpectedPct ?? '%'}</td>
                      <td className="py-2 px-3">{r.eta || '-'}</td>
                      <td className="py-2 px-2 text-right font-mono font-bold">{r.totalDays ?? r.actualLeadDays}</td>
                      {!isViewer && (
                        <td className="py-2 px-3 text-center">
                          <button
                            type="button"
                            disabled={!isOnlineReady || isSubmitting}
                            onClick={() => onOpenEditPRGR(r._idx)}
                            className="min-h-[30px] px-2.5 py-1 rounded-lg bg-yellow-400/20 hover:bg-yellow-400 text-yellow-300 hover:text-slate-950 font-bold text-[11px] disabled:opacity-40 disabled:cursor-not-allowed"
                          >
                            Edit
                          </button>
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          ) : (
            <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-[600px]">
              <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                <thead className="bg-slate-900 text-slate-300 sticky top-0 z-10">
                  <tr>
                    <th className="py-2.5 px-3">PO NUMBER</th>
                    <th className="py-2.5 px-3">MSR NUMBER</th>
                    <th className="py-2.5 px-3">PR NUMBER</th>
                    <th className="py-2.5 px-3">ITEM NUMBER</th>
                    <th className="py-2.5 px-3">DESCRIPTION</th>
                    <th className="py-2.5 px-2 text-center">PRIORITY</th>
                    <th className="py-2.5 px-2">DEPT</th>
                    <th className="py-2.5 px-2">EQUIPMENT</th>
                    <th className="py-2.5 px-2">APPROVED DATE (1ST)</th>
                    <th className="py-2.5 px-2 text-right">QTY PO</th>
                    <th className="py-2.5 px-2 text-right">OPEN QTY</th>
                    <th className="py-2.5 px-3 text-right">UNIT COST</th>
                    {!isViewer && <th className="py-2.5 px-3 text-center">Aksi</th>}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-800">
                  {filteredPRGR.slice((prgrPage - 1) * PAGE_SIZE, prgrPage * PAGE_SIZE).map((r) => (
                    <tr key={`${r.poNumber}-${r.itemNumber}-${r._idx}`} className="hover:bg-slate-800/60">
                      <td className="py-2.5 px-3 font-mono font-bold text-white">{r.poNumber}</td>
                      <td className="py-2.5 px-3 font-mono text-slate-300">{r.msrNumber}</td>
                      <td className="py-2.5 px-3 font-mono font-bold text-yellow-400">{r.prNumber}</td>
                      <td className="py-2.5 px-3 font-mono font-bold text-sky-400">{r.itemNumber}</td>
                      <td className="py-2.5 px-3 text-slate-200">{r.description}</td>
                      <td className="py-2.5 px-2 text-center font-bold text-amber-300">P{r.priority}</td>
                      <td className="py-2.5 px-2 font-bold">{r.dept}</td>
                      <td className="py-2.5 px-2">{r.equip}</td>
                      <td className="py-2.5 px-2 font-mono">{formatDisplayDate(r.approvedDateFirst || r.approvedDate)}</td>
                      <td className="py-2.5 px-2 text-right font-mono tabular-nums">{r.qtyPo}</td>
                      <td className="py-2.5 px-2 text-right font-mono font-bold text-amber-300 tabular-nums">
                        {r.realQtyOpen}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono tabular-nums">{formatIDR(r.unitCost)}</td>
                      {!isViewer && (
                        <td className="py-2.5 px-3 text-center">
                          <button
                            type="button"
                            disabled={!isOnlineReady || isSubmitting}
                            onClick={() => onOpenEditPRGR(r._idx)}
                            className="min-h-[34px] px-2.5 py-1 rounded-lg bg-yellow-400/20 hover:bg-yellow-400 text-yellow-300 hover:text-slate-950 font-bold text-[11px] disabled:opacity-40 disabled:cursor-not-allowed"
                          >
                            Edit
                          </button>
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-400 pt-1">
            {(() => {
              const total = filteredPRGR.length;
              const maxPage = Math.max(1, Math.ceil(total / PAGE_SIZE));
              const cur = Math.min(prgrPage, maxPage);
              return (
                <>
                  <span>
                    Menampilkan {total === 0 ? 0 : (cur - 1) * PAGE_SIZE + 1}–{Math.min(cur * PAGE_SIZE, total)} dari{' '}
                    <strong className="text-white">{total.toLocaleString('id-ID')}</strong> baris PR-GR (Hal. {cur}/{maxPage})
                  </span>
                  <div className="flex gap-1.5">
                    <button
                      type="button"
                      disabled={cur <= 1}
                      onClick={() => setPrgrPage(Math.max(1, cur - 1))}
                      className="px-3 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-bold"
                    >
                      &lsaquo; Prev
                    </button>
                    <button
                      type="button"
                      disabled={cur >= maxPage}
                      onClick={() => setPrgrPage(Math.min(maxPage, cur + 1))}
                      className="px-3 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-bold"
                    >
                      Next &rsaquo;
                    </button>
                  </div>
                </>
              );
            })()}
          </div>
        </div>
      )}

      {/* SUB-TAB 5: MASTER EQUIPMENT */}
      {subTab === 'EQUIPMENT' && (
        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
          <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
            <div>
              <h2 className="text-base font-extrabold text-white">Master Equipment Site GAG</h2>
              <p className="text-xs text-slate-400">
                Data Equipment tersimpan permanen dan dapat diperbarui lewat fitur tambah/edit atau import Excel.
              </p>
            </div>
            <div className="flex flex-wrap gap-2">
              <input
                type="text"
                value={equipSearch}
                onChange={(e) => setEquipSearch(e.target.value)}
                placeholder="Cari Kode, Unit No, Model..."
                className="min-h-[42px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs text-white w-52"
              />
              <button
                type="button"
                onClick={() => downloadDatasetTemplate('EQUIPMENT', appState)}
                className="min-h-[42px] px-3 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-bold text-slate-200"
              >
                Download Data/Template
              </button>
              {!isViewer && (
                <div className="flex flex-wrap items-center gap-2">
                  <label className={`min-h-[42px] px-3.5 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-slate-200 text-xs font-bold flex items-center ${isWriteLocked ? 'opacity-45 cursor-not-allowed pointer-events-none' : 'cursor-pointer'}`}>
                    <span>{pendingEquipFile ? pendingEquipFile.name : 'Choose File Excel'}</span>
                    <input
                      key={equipInputKey}
                      type="file"
                      disabled={isWriteLocked}
                      accept=".xlsx,.xls,.csv"
                      className="hidden"
                      onChange={(e) => setPendingEquipFile(e.target.files?.[0] || null)}
                    />
                  </label>
                  <button
                    type="button"
                    disabled={!pendingEquipFile || isWriteLocked}
                    onClick={() => {
                      if (!pendingEquipFile) return;
                      onImportDataset(pendingEquipFile, 'EQUIPMENT');
                      setPendingEquipFile(null);
                      setEquipInputKey((k) => k + 1);
                    }}
                    className="min-h-[42px] px-3.5 rounded-xl bg-blue-700 hover:bg-blue-600 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                  >
                    {isSubmitting ? 'Memproses...' : !isOnlineReady ? 'Upload Terkunci' : 'Upload Equipment'}
                  </button>
                  <button
                    type="button"
                    disabled={isWriteLocked}
                    onClick={() => openEquipForm('ADD')}
                    className="min-h-[42px] px-3.5 rounded-xl bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 font-extrabold text-xs"
                  >
                    + Tambah Equipment
                  </button>
                </div>
              )}
            </div>
          </div>

          <FormIntegrityBanner
            moduleTitle="Master Equipment"
            isOnlineReady={isOnlineReady}
            offlineReason={offlineReason}
            lastUpdate={appState.moduleUpdates?.equipment}
            totalCount={appState.masterEquip.length}
            countLabel="Total Unit Equipment"
            onConnectCloud={onConnectCloud}
          />

          <div className="overflow-x-auto border border-slate-800 rounded-xl">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-900 text-slate-300">
                <tr>
                  <th className="py-2.5 px-3">Equip Code</th>
                  <th className="py-2.5 px-3">Eq. Number</th>
                  <th className="py-2.5 px-3">New Eq. Number</th>
                  <th className="py-2.5 px-3">Oracle Number</th>
                  <th className="py-2.5 px-3">Model / Tipe Unit</th>
                  <th className="py-2.5 px-3">Dept</th>
                  {!isViewer && <th className="py-2.5 px-3 text-center">Aksi</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-800">
                {filteredEquip.map((eq) => (
                  <tr key={`${eq.code}-${eq._idx}`} className="hover:bg-slate-800/60">
                    <td className="py-2.5 px-3 font-mono font-bold text-yellow-400">{eq.code}</td>
                    <td className="py-2.5 px-3 font-bold text-white">{eq.unitNo}</td>
                    <td className="py-2.5 px-3 font-mono text-emerald-300">{eq.newEqNo || '-'}</td>
                    <td className="py-2.5 px-3 font-mono text-sky-300">{eq.oracleNumber || '-'}</td>
                    <td className="py-2.5 px-3 text-slate-300">{eq.model}</td>
                    <td className="py-2.5 px-3 font-bold">{eq.dept || 'PROD'}</td>
                    {!isViewer && (
                      <td className="py-2.5 px-3 text-center">
                        <button
                          type="button"
                          disabled={isWriteLocked}
                          onClick={() => openEquipForm('EDIT', eq._idx)}
                          className="min-h-[34px] px-2.5 py-1 rounded-lg bg-yellow-400/20 hover:bg-yellow-400 text-yellow-300 hover:text-slate-950 font-bold text-[11px] disabled:opacity-40 disabled:cursor-not-allowed"
                        >
                          Edit
                        </button>
                      </td>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* SUB-TAB 6: MASTER KARYAWAN */}
      {subTab === 'EMPLOYEE' && (
        <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
          <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
            <div>
              <h2 className="text-base font-extrabold text-white">Master Karyawan PT Samudera Mulia Abadi</h2>
              <p className="text-xs text-slate-400">
                Data Karyawan tersimpan permanen dan dapat diperbarui lewat fitur tambah/edit atau import Excel.
              </p>
            </div>
            <div className="flex flex-wrap gap-2">
              <input
                type="text"
                value={empSearch}
                onChange={(e) => setEmpSearch(e.target.value)}
                placeholder="Cari Nama, ID SMA, SMAG..."
                className="min-h-[42px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs text-white w-52"
              />
              <button
                type="button"
                onClick={() => downloadDatasetTemplate('EMPLOYEE', appState)}
                className="min-h-[42px] px-3 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-bold text-slate-200"
              >
                Download Data/Template
              </button>
              {!isViewer && (
                <div className="flex flex-wrap items-center gap-2">
                  <label className={`min-h-[42px] px-3.5 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-slate-200 text-xs font-bold flex items-center ${isWriteLocked ? 'opacity-45 cursor-not-allowed pointer-events-none' : 'cursor-pointer'}`}>
                    <span>{pendingEmpFile ? pendingEmpFile.name : 'Choose File Excel'}</span>
                    <input
                      key={empInputKey}
                      type="file"
                      disabled={isWriteLocked}
                      accept=".xlsx,.xls,.csv"
                      className="hidden"
                      onChange={(e) => setPendingEmpFile(e.target.files?.[0] || null)}
                    />
                  </label>
                  <button
                    type="button"
                    disabled={!pendingEmpFile || isWriteLocked}
                    onClick={() => {
                      if (!pendingEmpFile) return;
                      onImportDataset(pendingEmpFile, 'EMPLOYEE');
                      setPendingEmpFile(null);
                      setEmpInputKey((k) => k + 1);
                    }}
                    className="min-h-[42px] px-3.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                  >
                    {isSubmitting ? 'Memproses...' : !isOnlineReady ? 'Upload Terkunci' : 'Upload Karyawan'}
                  </button>
                  <button
                    type="button"
                    disabled={isWriteLocked}
                    onClick={() => openEmpForm('ADD')}
                    className="min-h-[42px] px-3.5 rounded-xl bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 font-extrabold text-xs"
                  >
                    + Tambah Karyawan
                  </button>
                </div>
              )}
            </div>
          </div>

          <FormIntegrityBanner
            moduleTitle="Master Karyawan PT SMA"
            isOnlineReady={isOnlineReady}
            offlineReason={offlineReason}
            lastUpdate={appState.moduleUpdates?.employee}
            totalCount={appState.masterEmployees.length}
            countLabel="Total Karyawan"
            onConnectCloud={onConnectCloud}
          />

          <div className="overflow-x-auto border border-slate-800 rounded-xl">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-900 text-slate-300">
                <tr>
                  <th className="py-2.5 px-3">ID SMAG</th>
                  <th className="py-2.5 px-3">ID SMA</th>
                  <th className="py-2.5 px-3">Nama Karyawan</th>
                  <th className="py-2.5 px-3">Dept</th>
                  {!isViewer && <th className="py-2.5 px-3 text-center">Aksi</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-800">
                {filteredEmployees.map((emp) => (
                  <tr key={`${emp.smaId}-${emp._idx}`} className="hover:bg-slate-800/60">
                    <td className="py-2.5 px-3 font-mono text-sky-400 font-bold">{emp.smagId || '-'}</td>
                    <td className="py-2.5 px-3 font-mono text-emerald-400 font-bold">{emp.smaId}</td>
                    <td className="py-2.5 px-3 font-bold text-white">{emp.name}</td>
                    <td className="py-2.5 px-3 font-bold">{emp.dept}</td>
                    {!isViewer && (
                      <td className="py-2.5 px-3 text-center">
                        <button
                          type="button"
                          disabled={isWriteLocked}
                          onClick={() => openEmpForm('EDIT', emp._idx)}
                          className="min-h-[34px] px-2.5 py-1 rounded-lg bg-yellow-400/20 hover:bg-yellow-400 text-yellow-300 hover:text-slate-950 font-bold text-[11px] disabled:opacity-40 disabled:cursor-not-allowed"
                        >
                          Edit
                        </button>
                      </td>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* MODAL ADD / EDIT EQUIPMENT */}
      {equipModal && (
        <div className="fixed inset-0 z-50 bg-black/80 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-[#111827] border border-slate-700 rounded-2xl shadow-2xl max-w-md w-full overflow-hidden">
            <div className="bg-slate-900 px-5 py-4 border-b border-slate-800 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-yellow-400">
                {equipModal.mode === 'ADD' ? 'Tambah Equipment Baru' : 'Edit Equipment'}
              </h3>
              <button
                type="button"
                onClick={() => setEquipModal(null)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-800 text-slate-300 font-bold"
              >
                &times;
              </button>
            </div>
            <form onSubmit={handleEquipSubmit} className="p-5 space-y-3">
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">Equip Code *</label>
                <input
                  type="text"
                  required
                  value={eqCode}
                  onChange={(e) => setEqCode(e.target.value.toUpperCase())}
                  placeholder="Contoh: EX020099"
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono uppercase"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">Eq. Number / Unit Number *</label>
                <input
                  type="text"
                  required
                  value={eqUnitNo}
                  onChange={(e) => setEqUnitNo(e.target.value.toUpperCase())}
                  placeholder="Contoh: EX-235"
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-bold uppercase"
                />
              </div>
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-bold text-slate-300 mb-1">New Eq. Number</label>
                  <input
                    type="text"
                    value={eqNewEqNo}
                    onChange={(e) => setEqNewEqNo(e.target.value.toUpperCase())}
                    placeholder="Contoh: EX-3001"
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono uppercase"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-300 mb-1">Oracle Number</label>
                  <input
                    type="text"
                    value={eqOracleNumber}
                    onChange={(e) => setEqOracleNumber(e.target.value.toUpperCase())}
                    placeholder="Contoh: ORC-EX235"
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono uppercase"
                  />
                </div>
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">Model / Tipe</label>
                <input
                  type="text"
                  value={eqModel}
                  onChange={(e) => setEqModel(e.target.value.toUpperCase())}
                  placeholder="Contoh: VOLVO EC480DL"
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white uppercase"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">Dept</label>
                <input
                  type="text"
                  value={eqDept}
                  onChange={(e) => setEqDept(e.target.value.toUpperCase())}
                  placeholder="PROD / MNTC"
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white uppercase"
                />
              </div>
              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setEquipModal(null)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-800 text-slate-300 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineReady || isSubmitting}
                  className="min-h-[44px] px-4 rounded-xl bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 text-xs font-extrabold"
                >
                  {isSubmitting ? 'Menyimpan...' : !isOnlineReady ? 'Terkunci (Offline)' : 'Simpan Equipment'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* MODAL ADD / EDIT KARYAWAN */}
      {empModal && (
        <div className="fixed inset-0 z-50 bg-black/80 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-[#111827] border border-slate-700 rounded-2xl shadow-2xl max-w-md w-full overflow-hidden">
            <div className="bg-slate-900 px-5 py-4 border-b border-slate-800 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-yellow-400">
                {empModal.mode === 'ADD' ? 'Tambah Karyawan PT SMA Baru' : 'Edit Data Karyawan'}
              </h3>
              <button
                type="button"
                onClick={() => setEmpModal(null)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-800 text-slate-300 font-bold"
              >
                &times;
              </button>
            </div>
            <form onSubmit={handleEmpSubmit} className="p-5 space-y-3">
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-bold text-slate-300 mb-1">ID SMAG</label>
                  <input
                    type="text"
                    value={emSmag}
                    onChange={(e) => setEmSmag(e.target.value.toUpperCase())}
                    placeholder="SMAG0450"
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono uppercase"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-300 mb-1">ID SMA *</label>
                  <input
                    type="text"
                    required
                    value={emSma}
                    onChange={(e) => setEmSma(e.target.value.toUpperCase())}
                    placeholder="SMA2001599"
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono uppercase"
                  />
                </div>
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">Nama Lengkap Karyawan *</label>
                <input
                  type="text"
                  required
                  value={emName}
                  onChange={(e) => setEmName(e.target.value.toUpperCase())}
                  placeholder="Contoh: MUH. RISAL"
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-bold uppercase"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">Departemen *</label>
                <input
                  type="text"
                  required
                  value={emDept}
                  onChange={(e) => setEmDept(e.target.value.toUpperCase())}
                  placeholder="MNTC / PROD / LGTC"
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-bold uppercase"
                />
              </div>
              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setEmpModal(null)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-800 text-slate-300 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineReady || isSubmitting}
                  className="min-h-[44px] px-4 rounded-xl bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 text-xs font-extrabold"
                >
                  {isSubmitting ? 'Menyimpan...' : !isOnlineReady ? 'Terkunci (Offline)' : 'Simpan Karyawan'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
