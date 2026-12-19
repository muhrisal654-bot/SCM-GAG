import React, { useEffect, useMemo, useState } from 'react';
import { onAuthStateChanged, type User as FirebaseUser } from 'firebase/auth';
import {
  CategoryValChart,
  DailyTrendChart,
  DeptGIChart,
  LeadTimeSLAChart,
  StockHealthDonutChart,
} from './components/Charts';
import { AdminSecurityTab } from './components/AdminSecurityTab';
import { BacklogReportTab } from './components/BacklogReportTab';
import { FindItemTab } from './components/FindItemTab';
import { FormIntegrityBanner } from './components/FormIntegrityBanner';
import { GoodsIssuedTab } from './components/GoodsIssuedTab';
import { GoodsReceiveTab } from './components/GoodsReceiveTab';
import { LubricantOverviewTab } from './components/LubricantOverviewTab';
import { MonitoringAndMasterTab, type StartStockPayload } from './components/MonitoringAndMasterTab';
import { MultiSelectDropdown } from './components/MultiSelectDropdown';
import { PrintTandaTerimaModal } from './components/PrintTandaTerimaModal';
import { ReportsTab } from './components/ReportsTab';
import { TandaTerimaTab } from './components/TandaTerimaTab';
import {
  CREW_PHOTO_KEY,
  DEFAULT_CREW_PHOTO_SVG,
  DEFAULT_STATE,
  PRIORITY_RULES,
  SESSION_KEY,
  SMA_LOGO_URL,
  STORAGE_KEY,
  computeInventoryMatrix,
  computePRGRMetrics,
  formatCompactIDR,
  formatDisplayDate,
  formatIDR,
  getMaterialCat3,
  getTimeGreeting,
  getTodayIsoDate,
  isAdminAccount,
  isServerAdminAccount,
  isSupervisorRole,
  isViewerRole,
  normSubinv,
  parseAnyDateToIso,
} from './data/defaults';
import type {
  AppState,
  Employee,
  Equipment,
  GITransaction,
  GRTransaction,
  ModuleKey,
  ModuleUpdateInfo,
  PRGRItem,
  PartMaster,
  TabId,
  TandaTerimaRecord,
  UserAccount,
} from './types/warehouse';
import {
  BOOTSTRAPPED_CLOUD_ADMIN_EMAIL,
  auth,
  isBootstrappedCloudAdminEmail,
  signInWithGooglePopup,
  signOutGoogle,
} from './firebase';
import {
  addAuthorizedEmail,
  checkWorkspaceExists,
  ensureGoogleUserProfileAndAccess,
  formatIntegrityTimestamp,
  loadAllAuditLogs,
  loadAllGiTransactions,
  loadAllGrTransactions,
  loadAllOperatorAccounts,
  loadAllTandaTerima,
  loadChunkedCollection,
  loadRegisteredCloudUsersWithAdminStatus,
  loadSingleWorkspaceDoc,
  pushFullStateToCloud,
  removeAuthorizedEmail,
  setCloudAdminRole,
  subscribeWorkspaceLive,
  syncAppendAuditLog,
  syncBatchCreateGI,
  syncBatchCreateGR,
  syncCreateGI,
  syncCreateGR,
  syncCreateTandaTerima,
  syncCrewPhotoToCloud,
  syncDatasetsAndMeta,
  syncEditGI,
  syncEditGR,
  syncOperatorAccount,
  syncResetAllBusinessData,
  syncSignatories,
  syncSupervisorPin,
  syncVoidGI,
  syncVoidGR,
  syncVoidTandaTerima,
  syncUpdateTandaTerimaGiMsr,
  syncWarehouseStaff,
  touchWorkspaceModuleUpdate,
  verifyServerOnlineForWrite,
  type CloudAuthorizedEmail,
  type CloudRegisteredUser,
} from './utils/cloudSync';
import { hashPin, verifyPinMatch } from './utils/pinSecurity';
import {
  downloadDatasetTemplate,
  exportFullWorkbook,
  exportSpecificDataset,
  inspectExcelWorkbook,
  parseDedicatedImport,
} from './utils/excel';
import type { ExcelSheetInspection, ImportDatasetType } from './utils/excel';
import {
  clearDirectoryHandle,
  generateLanServerFiles,
  loadAutoBackupConfig,
  loadDirectoryHandle,
  pickBackupDirectory,
  pushBackupToLanServer,
  saveAutoBackupConfig,
  writeBackupToDirectory,
  type AutoBackupConfig,
} from './utils/autoBackup';
import { executePrintDocument } from './utils/printHelper';
import { clearLargeAppState, loadLargeAppState, saveLargeAppState } from './utils/largeStorage';

interface ToastItem {
  id: number;
  msg: string;
  type: 'success' | 'error' | 'info';
}

function normalizeUserRoleValue(u: UserAccount): UserAccount {
  return (u.role as string) === 'Inventory Office' ? { ...u, role: 'Inventory Officer' } : u;
}

function migrateUsersList(list: UserAccount[]): UserAccount[] {
  const normalized = list.map(normalizeUserRoleValue);
  const hasServerAccount = normalized.some(
    (u) =>
      u.username.trim().toLowerCase() === 'adminserver' ||
      String(u.role || '').trim().toUpperCase() === 'SERVER'
  );
  const updated = hasServerAccount
    ? normalized
    : normalized.map((u) =>
        u.username.trim().toLowerCase() === 'admin'
          ? { ...u, username: 'adminserver', role: 'Server' as const }
          : u
      );

  for (const defU of DEFAULT_STATE.users) {
    if (!updated.some((u) => u.username.toLowerCase() === defU.username.toLowerCase())) {
      updated.push(defU);
    }
  }
  return updated;
}

function repairPrgrRowDates<T extends AppState['prgrList'][number]>(r: T): T {
  const fix = (val?: string) => (val ? parseAnyDateToIso(val, val) : val);
  return {
    ...r,
    approvedDate: fix(r.approvedDate) || '',
    approvedDateFirst: fix(r.approvedDateFirst),
    approvedDateRevision: fix(r.approvedDateRevision),
    receiptDate: fix(r.receiptDate),
    msrCreationDate: fix(r.msrCreationDate),
    msrApprovedDate: fix(r.msrApprovedDate),
    prCreationDate: fix(r.prCreationDate),
    ultimateDestDate: fix(r.ultimateDestDate),
    poCreationDate: fix(r.poCreationDate),
    dateOfSupply: fix(r.dateOfSupply),
    expectedDeliveryDate: fix(r.expectedDeliveryDate),
    canceledDate: fix(r.canceledDate),
    issuedDate: fix(r.issuedDate),
  };
}

function loadInitialState(): AppState {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<AppState>;
      if (parsed && Array.isArray(parsed.masterParts)) {
        const normalizedParts =
          parsed.sohSourceRowCount === undefined
            ? parsed.masterParts.map((p) =>
                (p.startBacklog || 0) + (p.startUnknown || 0) > 0 &&
                p.oracleSoh === (p.startHubwh || 0) + (p.startBacklog || 0) + (p.startUnknown || 0)
                  ? { ...p, oracleSoh: p.startHubwh || 0 }
                  : p
              )
            : parsed.masterParts;
        const merged: AppState = {
          ...DEFAULT_STATE,
          ...parsed,
          sohSyncDate: parseAnyDateToIso(parsed.sohSyncDate, DEFAULT_STATE.sohSyncDate),
          prgrSyncDate: parseAnyDateToIso(parsed.prgrSyncDate, DEFAULT_STATE.prgrSyncDate),
          masterParts: normalizedParts,
          prgrList: Array.isArray(parsed.prgrList)
            ? parsed.prgrList.map(repairPrgrRowDates)
            : DEFAULT_STATE.prgrList,
          grTransactions: Array.isArray(parsed.grTransactions)
            ? parsed.grTransactions.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) }))
            : DEFAULT_STATE.grTransactions,
          giTransactions: Array.isArray(parsed.giTransactions)
            ? parsed.giTransactions.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) }))
            : DEFAULT_STATE.giTransactions,
          users:
            Array.isArray(parsed.users) && parsed.users.length
              ? migrateUsersList(parsed.users)
              : DEFAULT_STATE.users,
          warehouseStaff:
            Array.isArray(parsed.warehouseStaff) && parsed.warehouseStaff.length
              ? parsed.warehouseStaff.includes('MUH. RISAL')
                ? parsed.warehouseStaff
                : ['MUH. RISAL', ...parsed.warehouseStaff]
              : DEFAULT_STATE.warehouseStaff,
          masterEmployees: Array.isArray(parsed.masterEmployees)
            ? parsed.masterEmployees
            : DEFAULT_STATE.masterEmployees,
          masterEquip: Array.isArray(parsed.masterEquip)
            ? parsed.masterEquip
            : DEFAULT_STATE.masterEquip,
          tandaTerimaList: Array.isArray(parsed.tandaTerimaList)
            ? parsed.tandaTerimaList
            : DEFAULT_STATE.tandaTerimaList,
          auditLogs: Array.isArray(parsed.auditLogs)
            ? parsed.auditLogs
            : DEFAULT_STATE.auditLogs,
        };
        return merged;
      }
    }
  } catch {
    // Fallback to default state
  }
  return JSON.parse(JSON.stringify(DEFAULT_STATE)) as AppState;
}

export default function App() {
  const [appState, setAppState] = useState<AppState>(() => loadInitialState());
  const [currentUser, setCurrentUser] = useState<UserAccount | null>(() => {
    try {
      const s = localStorage.getItem(SESSION_KEY);
      if (!s) return null;
      const parsed = normalizeUserRoleValue(JSON.parse(s) as UserAccount);
      if (parsed.username.trim().toLowerCase() === 'admin') {
        const migrated = { ...parsed, username: 'adminserver', role: 'Server' as const };
        localStorage.setItem(SESSION_KEY, JSON.stringify(migrated));
        return migrated;
      }
      return parsed;
    } catch {
      return null;
    }
  });

  const [crewPhoto, setCrewPhoto] = useState<string>(() => {
    try {
      return localStorage.getItem(CREW_PHOTO_KEY) || DEFAULT_CREW_PHOTO_SVG;
    } catch {
      return DEFAULT_CREW_PHOTO_SVG;
    }
  });

  const [activeTab, setActiveTab] = useState<TabId>('tab-dashboard');
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [toasts, setToasts] = useState<ToastItem[]>([]);

  // Hydrate large datasets (e.g. 20k+ Item Master) from IndexedDB when exceeding localStorage 5MB limit
  useEffect(() => {
    let active = true;
    void loadLargeAppState().then((idbState) => {
      if (!active || !idbState || hasCloudHydratedRef.current) return;
      setAppState((prev) => {
        const useIdbParts =
          Array.isArray(idbState.masterParts) &&
          idbState.masterParts.length > prev.masterParts.length;
        const useIdbPrgr =
          Array.isArray(idbState.prgrList) &&
          idbState.prgrList.length > prev.prgrList.length;
        const useIdbEmps =
          Array.isArray(idbState.masterEmployees) &&
          idbState.masterEmployees.length > prev.masterEmployees.length;
        const useIdbEquip =
          Array.isArray(idbState.masterEquip) &&
          idbState.masterEquip.length > prev.masterEquip.length;
        if (!useIdbParts && !useIdbPrgr && !useIdbEmps && !useIdbEquip) return prev;
        return {
          ...prev,
          masterParts: useIdbParts ? idbState.masterParts : prev.masterParts,
          prgrList: useIdbPrgr ? idbState.prgrList.map(repairPrgrRowDates) : prev.prgrList,
          masterEmployees: useIdbEmps ? idbState.masterEmployees : prev.masterEmployees,
          masterEquip: useIdbEquip ? idbState.masterEquip : prev.masterEquip,
          signatories: prev.signatories || idbState.signatories,
          moduleUpdates: prev.moduleUpdates || idbState.moduleUpdates,
          sohSyncDate: parseAnyDateToIso(idbState.sohSyncDate, prev.sohSyncDate),
          prgrSyncDate: parseAnyDateToIso(idbState.prgrSyncDate, prev.prgrSyncDate),
          sohBaselineEpoch: idbState.sohBaselineEpoch ?? prev.sohBaselineEpoch,
          hasStartStock: idbState.hasStartStock ?? prev.hasStartStock,
          sohSourceRowCount: idbState.sohSourceRowCount ?? prev.sohSourceRowCount,
        };
      });
    });
    return () => {
      active = false;
    };
  }, []);

  // Login Form
  const [loginUsername, setLoginUsername] = useState('');
  const [loginPin, setLoginPin] = useState('');
  const [loginError, setLoginError] = useState('');

  // Dashboard Filters
  const [dashDateMode, setDashDateMode] = useState<'all' | 'single' | 'range'>('all');
  const [dashSingleDate, setDashSingleDate] = useState(() => getTodayIsoDate());
  const [dashStartDate, setDashStartDate] = useState(() => `${getTodayIsoDate().slice(0, 7)}-01`);
  const [dashEndDate, setDashEndDate] = useState(() => getTodayIsoDate());
  const [dashSubinv, setDashSubinv] = useState<string[]>([]);
  const [dashDept, setDashDept] = useState<string[]>([]);
  const [dashDiscFilter, setDashDiscFilter] = useState<string[]>([]);
  const [dashMaterialSearch, setDashMaterialSearch] = useState('');
  const [trendViewMode, setTrendViewMode] = useState<'daily' | 'monthly'>('daily');

  // Lead Time Filters
  const [ltStatusFilter, setLtStatusFilter] = useState<string[]>([]);
  const [ltPrioFilter, setLtPrioFilter] = useState<string[]>([]);

  // PO Open Filters & GR Prefill
  const [poOpenSearch, setPoOpenSearch] = useState('');
  const [poOpenDept, setPoOpenDept] = useState<string[]>([]);
  const [grPrefill, setGrPrefill] = useState<{ po: string; msr: string; item: string; qty: number } | null>(null);

  // Modals: Print Tanda Terima, Edit Record, Pin Auth, Change Pin, Add PIC, Add Item
  const [printTTBRecord, setPrintTTBRecord] = useState<TandaTerimaRecord | null>(null);
  const [editModal, setEditModal] = useState<{
    kind: 'GI' | 'GR' | 'PRGR' | 'ITEM';
    idOrIdx: string | number;
    fields: Record<string, string | number>;
  } | null>(null);
  const [editPinInput, setEditPinInput] = useState('');

  const [voidModal, setVoidModal] = useState<{ type: 'GI' | 'GR' | 'TTB'; id: string } | null>(null);
  const [voidReason, setVoidReason] = useState('');
  const [voidPin, setVoidPin] = useState('');
  const [voidError, setVoidError] = useState('');

  const [changePinModal, setChangePinModal] = useState(false);
  const [oldPinInput, setOldPinInput] = useState('');
  const [newPinInput, setNewPinInput] = useState('');

  const [addPicModal, setAddPicModal] = useState(false);
  const [newPicName, setNewPicName] = useState('');

  const [addItemModal, setAddItemModal] = useState(false);
  const [newItemNo, setNewItemNo] = useState('');
  const [newItemDesc, setNewItemDesc] = useState('');
  const [newItemUom, setNewItemUom] = useState('Ea');
  const [newItemLoc, setNewItemLoc] = useState('0101A0101');
  const [newItemSoh, setNewItemSoh] = useState('0');
  const [newItemCost, setNewItemCost] = useState('0');

  // Excel Workbook Structure Inspector (untuk penyamakan format Import / Export)
  const [excelInspection, setExcelInspection] = useState<{
    fileName: string;
    sheets: ExcelSheetInspection[];
  } | null>(null);
  const [inspectFileObj, setInspectFileObj] = useState<File | null>(null);
  const [inspectTargetSheet, setInspectTargetSheet] = useState<string>('');
  const [inspectImportType, setInspectImportType] = useState<ImportDatasetType>('SOH');
  const [pendingInspectFile, setPendingInspectFile] = useState<File | null>(null);
  const [inspectInputKey, setInspectInputKey] = useState(0);
  const [pendingImportFiles, setPendingImportFiles] = useState<
    Partial<Record<ImportDatasetType, File | null>>
  >({});
  const [importInputKeys, setImportInputKeys] = useState<
    Partial<Record<ImportDatasetType, number>>
  >({});
  const [syncDateDraft, setSyncDateDraft] = useState<string>(() => appState.sohSyncDate);
  const [syncSohStartWithOracle, setSyncSohStartWithOracle] = useState<boolean>(
    () => !appState.hasStartStock
  );

  // Auto-Backup ke Folder Server (BACKUP DATA MONITORING DASHBOARD)
  const [backupConfig, setBackupConfig] = useState<AutoBackupConfig>(() => loadAutoBackupConfig());
  const [backupDirHandle, setBackupDirHandle] = useState<FileSystemDirectoryHandle | null>(null);
  const hasMountedRef = React.useRef(false);

  // Firebase Cloud Sync State & Strict Online-Only Integrity Controls
  const [browserOnline, setBrowserOnline] = useState<boolean>(() =>
    typeof navigator !== 'undefined' ? navigator.onLine !== false : true
  );
  const [writeBusy, setWriteBusy] = useState(false);
  const writeBusyRef = React.useRef(false);
  const hasCloudHydratedRef = React.useRef(false);

  const [firebaseUser, setFirebaseUser] = useState<FirebaseUser | null>(null);
  const [authReady, setAuthReady] = useState(false);
  const [cloudStatus, setCloudStatus] = useState<
    'DISCONNECTED' | 'CHECKING' | 'CONNECTED' | 'UNAUTHORIZED'
  >('DISCONNECTED');
  const [cloudIsAdmin, setCloudIsAdmin] = useState(false);
  const [cloudEmail, setCloudEmail] = useState('');
  const [cloudWorkspaceExists, setCloudWorkspaceExists] = useState<boolean | null>(null);
  const [cloudSyncBusy, setCloudSyncBusy] = useState(false);
  const [cloudSyncProgress, setCloudSyncProgress] = useState('');
  const [authorizedEmails, setAuthorizedEmails] = useState<CloudAuthorizedEmail[]>([]);
  const [registeredCloudUsers, setRegisteredCloudUsers] = useState<CloudRegisteredUser[]>([]);
  const loadedChunkEpochRef = React.useRef<string>('');
  const lastSeenModuleEpochsRef = React.useRef<Partial<Record<ModuleKey, number>>>({});
  const initialMetaHandledRef = React.useRef(false);
  const appStateRef = React.useRef(appState);
  appStateRef.current = appState;

  useEffect(() => {
    const goOnline = () => setBrowserOnline(true);
    const goOffline = () => setBrowserOnline(false);
    window.addEventListener('online', goOnline);
    window.addEventListener('offline', goOffline);
    return () => {
      window.removeEventListener('online', goOnline);
      window.removeEventListener('offline', goOffline);
    };
  }, []);

  useEffect(() => {
    loadDirectoryHandle().then((h) => {
      if (h) setBackupDirHandle(h);
    });
  }, []);

  useEffect(() => {
    const unsub = onAuthStateChanged(auth, async (user) => {
      setFirebaseUser(user);
      setAuthReady(true);
      if (!user) {
        setCloudStatus('DISCONNECTED');
        setCloudIsAdmin(false);
        setCloudEmail('');
        setCloudWorkspaceExists(null);
        setAuthorizedEmails([]);
        setRegisteredCloudUsers([]);
        loadedChunkEpochRef.current = '';
        initialMetaHandledRef.current = false;
        lastSeenModuleEpochsRef.current = {};
        return;
      }

      setCloudStatus('CHECKING');
      setCloudEmail(user.email || '');
      const withTimeout = <T,>(promise: Promise<T>, ms: number, msg: string): Promise<T> =>
        Promise.race([
          promise,
          new Promise<T>((_, reject) => setTimeout(() => reject(new Error(msg)), ms)),
        ]);

      try {
        const access = await withTimeout(
          ensureGoogleUserProfileAndAccess(user),
          12000,
          'Verifikasi Cloud melebihi batas waktu (jaringan lambat).'
        );
        setCloudEmail(access.email || user.email || '');
        if (!access.authorized) {
          setCloudStatus('UNAUTHORIZED');
          setCloudIsAdmin(false);
          setCloudWorkspaceExists(null);
          setRegisteredCloudUsers([]);
          return;
        }
        setCloudIsAdmin(access.isCloudAdmin);
        setCloudWorkspaceExists(access.workspaceExists);
        setCloudStatus('CONNECTED');
        if (access.isCloudAdmin || access.isBootstrappedAdmin) {
          void loadRegisteredCloudUsersWithAdminStatus()
            .then(setRegisteredCloudUsers)
            .catch(() => {});
        }
      } catch (err) {
        console.error('Cloud auth init error:', err);
        const errMsg = (err as Error)?.message || '';
        if (errMsg) {
          showToast('Gagal menghubungkan server database: ' + errMsg, 'error');
        }
        setCloudStatus('DISCONNECTED');
        setCloudIsAdmin(false);
        setCloudWorkspaceExists(null);
      }
    });
    return unsub;
  }, []);

  useEffect(() => {
    if (!authReady || !firebaseUser || cloudStatus !== 'CONNECTED' || cloudWorkspaceExists !== true) {
      return;
    }
    initialMetaHandledRef.current = false;
    lastSeenModuleEpochsRef.current = {};
    const unsub = subscribeWorkspaceLive(cloudIsAdmin, {
      onWorkspaceMeta: (meta) => {
        hasCloudHydratedRef.current = true;
        const nextSoh = parseAnyDateToIso(meta.sohSyncDate, DEFAULT_STATE.sohSyncDate);
        const nextPrgr = parseAnyDateToIso(meta.prgrSyncDate, nextSoh);
        setSyncDateDraft(nextSoh);
        setAppState((prev) => ({
          ...prev,
          sohSyncDate: nextSoh,
          prgrSyncDate: nextPrgr,
          hasStartStock: Boolean(meta.hasStartStock),
          sohBaselineEpoch:
            typeof meta.sohBaselineEpoch === 'number'
              ? meta.sohBaselineEpoch
              : Number(meta.sohBaselineEpoch) || prev.sohBaselineEpoch,
          sohSourceRowCount: meta.sohSourceRowCount ?? prev.sohSourceRowCount,
          warehouseStaff:
            Array.isArray(meta.warehouseStaff) && meta.warehouseStaff.length > 0
              ? meta.warehouseStaff
              : prev.warehouseStaff,
          signatories: meta.signatories || prev.signatories,
          moduleUpdates: meta.moduleUpdates || prev.moduleUpdates,
        }));

        const epochKey = `${meta.sohBaselineEpoch || ''}|${meta.masterPartChunkCount}|${meta.prgrChunkCount}|${meta.employeeChunkCount}|${meta.equipChunkCount}`;
        const savedEpochKey = (() => {
          try {
            return localStorage.getItem('scm_last_chunk_epoch_v1') || '';
          } catch {
            return '';
          }
        })();
        const curLocal = appStateRef.current;
        const localMatchesServerEpoch =
          savedEpochKey === epochKey &&
          ((meta.masterPartChunkCount === 0 && curLocal.masterParts.length === 0) ||
            curLocal.masterParts.length > 0);
        if (epochKey !== loadedChunkEpochRef.current) {
          loadedChunkEpochRef.current = epochKey;
          if (!localMatchesServerEpoch) {
            void Promise.all([
              loadChunkedCollection<PartMaster>('master_part_chunks'),
              loadChunkedCollection<PRGRItem>('prgr_chunks'),
              loadChunkedCollection<Employee>('employee_chunks'),
              loadChunkedCollection<Equipment>('equip_chunks'),
            ])
              .then(([parts, prgr, emps, equips]) => {
                try {
                  localStorage.setItem('scm_last_chunk_epoch_v1', epochKey);
                } catch {}
                setAppState((prev) => ({
                  ...prev,
                  masterParts: parts,
                  prgrList: prgr.map(repairPrgrRowDates),
                  masterEmployees: emps,
                  masterEquip: equips,
                }));
              })
              .catch((err) => {
                console.error('Chunked cloud download warning:', err);
              });
          }
        }

        const remoteUpdates = meta.moduleUpdates;
        if (remoteUpdates) {
          if (initialMetaHandledRef.current) {
            const grInfo = remoteUpdates.gr;
            if (grInfo && grInfo.epoch > (lastSeenModuleEpochsRef.current.gr || 0)) {
              if (grInfo.docId && grInfo.docId !== 'BULK') {
                void loadSingleWorkspaceDoc<GRTransaction>('gr_transactions', grInfo.docId).then((docRow) => {
                  if (!docRow) return;
                  const fixed = { ...docRow, date: parseAnyDateToIso(docRow.date, docRow.date) };
                  setAppState((prev) => {
                    const exists = prev.grTransactions.some((x) => x.id === fixed.id);
                    return {
                      ...prev,
                      grTransactions: exists
                        ? prev.grTransactions.map((x) => (x.id === fixed.id ? fixed : x))
                        : [fixed, ...prev.grTransactions],
                    };
                  });
                });
              } else {
                void loadAllGrTransactions().then((rows) =>
                  setAppState((prev) => ({
                    ...prev,
                    grTransactions: rows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
                  }))
                );
              }
            }

            const giInfo = remoteUpdates.gi;
            if (giInfo && giInfo.epoch > (lastSeenModuleEpochsRef.current.gi || 0)) {
              if (giInfo.docId && giInfo.docId !== 'BULK') {
                void loadSingleWorkspaceDoc<GITransaction>('gi_transactions', giInfo.docId).then((docRow) => {
                  if (!docRow) return;
                  const fixed = { ...docRow, date: parseAnyDateToIso(docRow.date, docRow.date) };
                  setAppState((prev) => {
                    const exists = prev.giTransactions.some((x) => x.id === fixed.id);
                    return {
                      ...prev,
                      giTransactions: exists
                        ? prev.giTransactions.map((x) => (x.id === fixed.id ? fixed : x))
                        : [fixed, ...prev.giTransactions],
                    };
                  });
                });
              } else {
                void loadAllGiTransactions().then((rows) =>
                  setAppState((prev) => ({
                    ...prev,
                    giTransactions: rows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
                  }))
                );
              }
            }

            const ttbInfo = remoteUpdates.ttb;
            if (ttbInfo && ttbInfo.epoch > (lastSeenModuleEpochsRef.current.ttb || 0)) {
              if (ttbInfo.docId && ttbInfo.docId !== 'BULK') {
                void loadSingleWorkspaceDoc<TandaTerimaRecord>('tanda_terima', ttbInfo.docId).then((docRow) => {
                  if (!docRow) return;
                  setAppState((prev) => {
                    const exists = prev.tandaTerimaList.some((x) => x.id === docRow.id);
                    return {
                      ...prev,
                      tandaTerimaList: exists
                        ? prev.tandaTerimaList.map((x) => (x.id === docRow.id ? docRow : x))
                        : [docRow, ...prev.tandaTerimaList],
                    };
                  });
                });
              } else {
                void loadAllTandaTerima().then((rows) =>
                  setAppState((prev) => ({ ...prev, tandaTerimaList: rows }))
                );
              }
            }

            const adminInfo = remoteUpdates.admin;
            if (adminInfo && adminInfo.epoch > (lastSeenModuleEpochsRef.current.admin || 0)) {
              if (adminInfo.docId === 'RESET' || adminInfo.action === 'FULL_SYNC') {
                void Promise.all([
                  loadAllGrTransactions(),
                  loadAllGiTransactions(),
                  loadAllTandaTerima(),
                  loadAllAuditLogs(),
                  loadAllOperatorAccounts(),
                ]).then(([grRows, giRows, ttbRows, logRows, opRows]) => {
                  const migrated = opRows.length > 0 ? migrateUsersList(opRows) : null;
                  setAppState((prev) => ({
                    ...prev,
                    grTransactions: grRows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
                    giTransactions: giRows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
                    tandaTerimaList: ttbRows,
                    auditLogs: logRows,
                    users: migrated || prev.users,
                  }));
                });
              } else if (
                adminInfo.action === 'OPERATOR_SYNC' ||
                adminInfo.action === 'PIN_UPDATE'
              ) {
                void loadAllOperatorAccounts().then((list) => {
                  if (list.length > 0) {
                    const migrated = migrateUsersList(list);
                    setAppState((prev) => ({ ...prev, users: migrated }));
                  }
                });
              }
            }
          }

          (Object.keys(remoteUpdates) as ModuleKey[]).forEach((mk) => {
            const ep = remoteUpdates[mk]?.epoch;
            if (typeof ep === 'number') {
              lastSeenModuleEpochsRef.current[mk] = Math.max(
                lastSeenModuleEpochsRef.current[mk] || 0,
                ep
              );
            }
          });
          initialMetaHandledRef.current = true;
        }
      },
      onSecurityPin: (pin) => {
        setAppState((prev) => ({ ...prev, supervisorPin: pin }));
      },
      onOperatorAccounts: (users) => {
        hasCloudHydratedRef.current = true;
        const migrated = migrateUsersList(users);
        setAppState((prev) => {
          const next = { ...prev, users: migrated };
          try {
            const raw = localStorage.getItem(STORAGE_KEY);
            const parsed = raw ? JSON.parse(raw) : {};
            parsed.users = migrated;
            localStorage.setItem(STORAGE_KEY, JSON.stringify(parsed));
          } catch {}
          return next;
        });
        setCurrentUser((prevCur) => {
          if (!prevCur) return prevCur;
          const match = migrated.find(
            (u) => u.username.toLowerCase() === prevCur.username.toLowerCase()
          );
          if (match) {
            localStorage.setItem(SESSION_KEY, JSON.stringify(match));
            return match;
          }
          return prevCur;
        });
      },
      onGrTransactions: (rows) => {
        hasCloudHydratedRef.current = true;
        setAppState((prev) => ({
          ...prev,
          grTransactions: rows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
        }));
      },
      onGiTransactions: (rows) => {
        hasCloudHydratedRef.current = true;
        setAppState((prev) => ({
          ...prev,
          giTransactions: rows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
        }));
      },
      onTandaTerima: (rows) => {
        hasCloudHydratedRef.current = true;
        setAppState((prev) => ({ ...prev, tandaTerimaList: rows }));
      },
      onAuditLogs: (logs) => {
        hasCloudHydratedRef.current = true;
        setAppState((prev) => ({ ...prev, auditLogs: logs }));
      },
      onCrewPhoto: (photo) => {
        try {
          localStorage.setItem(CREW_PHOTO_KEY, photo);
        } catch {
          // Ignore quota
        }
        setCrewPhoto(photo);
      },
      onInitialOperationalData: ({ users, grRows, giRows, ttbRows, logRows }) => {
        hasCloudHydratedRef.current = true;
        const migrated = users.length > 0 ? migrateUsersList(users) : null;
        setAppState((prev) => ({
          ...prev,
          users: migrated || prev.users,
          grTransactions: grRows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
          giTransactions: giRows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
          tandaTerimaList: ttbRows,
          auditLogs: logRows,
        }));
        if (migrated) {
          try {
            const raw = localStorage.getItem(STORAGE_KEY);
            const parsed = raw ? JSON.parse(raw) : {};
            parsed.users = migrated;
            localStorage.setItem(STORAGE_KEY, JSON.stringify(parsed));
          } catch {}
          setCurrentUser((prevCur) => {
            if (!prevCur) return prevCur;
            const match = migrated.find(
              (u) => u.username.toLowerCase() === prevCur.username.toLowerCase()
            );
            if (match) {
              localStorage.setItem(SESSION_KEY, JSON.stringify(match));
              return match;
            }
            return prevCur;
          });
        }
      },
      onAuthorizedEmails: (list) => {
        setAuthorizedEmails(list);
      },
    });
    return () => {
      initialMetaHandledRef.current = false;
      lastSeenModuleEpochsRef.current = {};
      unsub();
    };
  }, [authReady, firebaseUser, cloudStatus, cloudIsAdmin, cloudWorkspaceExists]);

  // Force browser tab favicon to embedded SMA PNG so cached /favicon.ico cannot override it
  useEffect(() => {
    const img = new Image();
    img.onload = () => {
      try {
        const canvas = document.createElement('canvas');
        canvas.width = 64;
        canvas.height = 64;
        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, 64, 64);
        ctx.drawImage(img, 2, 2, 60, 60);
        const dataUrl = canvas.toDataURL('image/png');
        document.querySelectorAll("link[rel*='icon']").forEach((el) => el.remove());
        const link = document.createElement('link');
        link.rel = 'icon';
        link.type = 'image/png';
        link.href = dataUrl;
        document.head.appendChild(link);
      } catch {
        // Ignore canvas favicon error
      }
    };
    img.src = '/sma-logo-icon.png?v=20261217b';
  }, []);

  const updateBackupConfig = (patch: Partial<AutoBackupConfig>) => {
    setBackupConfig((prev) => {
      const next = { ...prev, ...patch };
      saveAutoBackupConfig(next);
      return next;
    });
  };

  const isViewer = isViewerRole(currentUser);
  const isAdminOnly = isAdminAccount(currentUser);

  const showToast = (msg: string, type: 'success' | 'error' | 'info' = 'success') => {
    const id = Date.now() + Math.random();
    setToasts((prev) => [...prev, { id, msg, type }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3500);
  };

  // Persist appState automatically (IndexedDB + localStorage safe fallback) + Auto-Backup ke Folder Server bila aktif
  const lastPersistedSignatureRef = React.useRef<string>('');
  const lastPersistedPartsRef = React.useRef(appState.masterParts);
  const lastPersistedPrgrRef = React.useRef(appState.prgrList);
  useEffect(() => {
    if (!hasMountedRef.current) {
      hasMountedRef.current = true;
      lastPersistedSignatureRef.current = `${appState.masterParts.length}|${appState.prgrList.length}|${appState.grTransactions.length}|${appState.giTransactions.length}|${appState.tandaTerimaList.length}|${appState.masterEmployees.length}|${appState.masterEquip.length}|${appState.sohSyncDate}|${appState.prgrSyncDate}|${appState.sohBaselineEpoch || 0}|${appState.users.length}|${appState.warehouseStaff.length}`;
      lastPersistedPartsRef.current = appState.masterParts;
      lastPersistedPrgrRef.current = appState.prgrList;
      return;
    }

    const dataSignature = `${appState.masterParts.length}|${appState.prgrList.length}|${appState.grTransactions.length}|${appState.giTransactions.length}|${appState.tandaTerimaList.length}|${appState.masterEmployees.length}|${appState.masterEquip.length}|${appState.sohSyncDate}|${appState.prgrSyncDate}|${appState.sohBaselineEpoch || 0}|${appState.users.length}|${appState.warehouseStaff.length}`;
    const shouldPersistHeavy =
      dataSignature !== lastPersistedSignatureRef.current ||
      appState.masterParts !== lastPersistedPartsRef.current ||
      appState.prgrList !== lastPersistedPrgrRef.current;

    const saveTimer = setTimeout(() => {
      if (shouldPersistHeavy) {
        lastPersistedSignatureRef.current = dataSignature;
        lastPersistedPartsRef.current = appState.masterParts;
        lastPersistedPrgrRef.current = appState.prgrList;
        void saveLargeAppState(appState);
      }
      try {
        if (
          appState.masterParts.length > 1500 ||
          appState.prgrList.length > 1500 ||
          appState.grTransactions.length > 1000 ||
          appState.giTransactions.length > 1000
        ) {
          const lightState: AppState = {
            ...appState,
            masterParts: appState.masterParts.slice(0, 300),
            prgrList: appState.prgrList.slice(0, 300),
            grTransactions: appState.grTransactions.slice(0, 200),
            giTransactions: appState.giTransactions.slice(0, 200),
            auditLogs: appState.auditLogs.slice(0, 50),
          };
          localStorage.setItem(STORAGE_KEY, JSON.stringify(lightState));
        } else {
          const serialized = JSON.stringify(appState);
          if (serialized.length < 3_500_000) {
            localStorage.setItem(STORAGE_KEY, serialized);
          } else {
            const lightState: AppState = {
              ...appState,
              masterParts: appState.masterParts.slice(0, 300),
              prgrList: appState.prgrList.slice(0, 300),
              auditLogs: appState.auditLogs.slice(0, 50),
            };
            localStorage.setItem(STORAGE_KEY, JSON.stringify(lightState));
          }
        }
      } catch {
        // Ignore quota errors (IndexedDB holds full state)
      }
    }, 1200);

    if (!backupConfig.enabled) {
      return () => clearTimeout(saveTimer);
    }

    const timer = setTimeout(async () => {
      const photo = localStorage.getItem(CREW_PHOTO_KEY) || null;
      const nowLabel = new Date().toLocaleString('id-ID');
      let updatedStatus = '';
      let updatedMode: AutoBackupConfig['lastBackupMode'] = 'NONE';

      if (backupDirHandle) {
        const res = await writeBackupToDirectory(backupDirHandle, appState, photo, false);
        if (res.ok) {
          updatedStatus = `Tersimpan otomatis ke folder "${backupDirHandle.name}" (${res.files[0]})`;
          updatedMode = 'FOLDER';
        } else {
          updatedStatus = res.error || 'Menunggu izin akses folder backup';
        }
      }

      if (backupConfig.lanServerUrl.trim()) {
        const lanRes = await pushBackupToLanServer(
          backupConfig.lanServerUrl,
          backupConfig.serverFolderPath,
          appState,
          photo
        );
        if (lanRes.ok) {
          updatedStatus = `Tersimpan otomatis ke Server (${lanRes.savedPath || backupConfig.serverFolderPath})`;
          updatedMode = 'LAN_SERVER';
        } else if (!updatedStatus) {
          updatedStatus = `Gagal konek ke Server LAN (${lanRes.error})`;
        }
      }

      if (updatedStatus) {
        updateBackupConfig({
          lastBackupAt: nowLabel,
          lastBackupStatus: updatedStatus,
          lastBackupMode: updatedMode,
        });
      }
    }, 1400);

    return () => {
      clearTimeout(saveTimer);
      clearTimeout(timer);
    };
  }, [appState, backupConfig.enabled, backupConfig.lanServerUrl, backupConfig.serverFolderPath, backupDirHandle]);

  const isCloudLive = Boolean(
    firebaseUser && cloudStatus === 'CONNECTED' && cloudWorkspaceExists === true
  );
  const isBootstrappedAdmin = isBootstrappedCloudAdminEmail(cloudEmail);
  const isOnlineWriteReady = Boolean(browserOnline && isCloudLive);
  const offlineReason = !browserOnline
    ? 'Perangkat sedang OFFLINE (tidak ada koneksi internet). Input, Edit, Void & Upload otomatis dikunci agar data tidak tertumpuk di database.'
    : !firebaseUser
      ? 'Belum login Google Cloud. Klik "Hubungkan Cloud Google" agar form input & upload terbuka.'
      : cloudStatus === 'CHECKING'
        ? 'Sedang memverifikasi koneksi & izin akun di server database...'
        : cloudStatus === 'UNAUTHORIZED'
          ? `Email Google (${cloudEmail || '-'}) belum masuk Allowlist Cloud. Hubungi Admin (${BOOTSTRAPPED_CLOUD_ADMIN_EMAIL}) di Tab Admin.`
          : cloudWorkspaceExists === false
            ? 'Database Cloud Site GAG belum diinisialisasi. Admin Cloud perlu klik "Inisialisasi & Upload Data PC ke Cloud" di Tab Admin.'
            : undefined;

  const getActorLabel = (overrideActor?: UserAccount | null) => {
    const actorObj = overrideActor !== undefined ? overrideActor : currentUser;
    return actorObj ? `${actorObj.name} (${actorObj.role})` : cloudEmail || 'SYSTEM';
  };

  const buildModuleMeta = (
    ref: string,
    totalCount?: number,
    action?: string
  ): ModuleUpdateInfo => ({
    at: formatIntegrityTimestamp(),
    epoch: Date.now(),
    by: getActorLabel(),
    ref,
    totalCount,
    action,
  });

  const runOnlineWrite = async (fn: () => Promise<void>): Promise<boolean> => {
    if (writeBusyRef.current) {
      showToast('Proses penyimpanan/upload sebelumnya masih berjalan. Mohon tunggu sebentar.', 'info');
      return false;
    }
    if (!isOnlineWriteReady || !firebaseUser) {
      showToast(
        offlineReason || 'Offline / Server database belum terhubung. Input & Upload dikunci sementara.',
        'error'
      );
      return false;
    }
    writeBusyRef.current = true;
    setWriteBusy(true);
    try {
      await verifyServerOnlineForWrite(true);
      await fn();
      return true;
    } catch (err) {
      showToast(
        (err as Error)?.message || 'Gagal menyimpan ke server database. Cek koneksi internet Anda.',
        'error'
      );
      return false;
    } finally {
      writeBusyRef.current = false;
      setWriteBusy(false);
    }
  };

  const handleGoogleSignIn = async () => {
    try {
      await signInWithGooglePopup();
      showToast('Login Google berhasil! Memeriksa sinkronisasi Cloud...', 'info');
    } catch (err) {
      const msg = (err as Error)?.message || 'Popup login dibatalkan.';
      if (!msg.includes('popup-closed-by-user')) {
        showToast('Gagal login Google: ' + msg, 'error');
      }
    }
  };

  const handleGoogleSignOut = async () => {
    try {
      await signOutGoogle();
      showToast('Koneksi Google Cloud diputus. Form input & upload dikunci hingga online kembali.', 'info');
    } catch (err) {
      showToast('Gagal keluar dari Google: ' + (err as Error).message, 'error');
    }
  };

  const handlePushLocalToCloud = async () => {
    if (!browserOnline) {
      showToast('Perangkat sedang OFFLINE. Hubungkan internet terlebih dahulu.', 'error');
      return;
    }
    if (!firebaseUser || cloudStatus !== 'CONNECTED') {
      showToast('Login Google dengan akun yang diizinkan terlebih dahulu.', 'error');
      return;
    }
    if (!cloudIsAdmin) {
      showToast('Hanya Cloud Admin yang diizinkan melakukan upload/inisialisasi penuh ke Cloud.', 'error');
      return;
    }
    setCloudSyncBusy(true);
    setCloudSyncProgress('Menyiapkan upload...');
    try {
      const photo = localStorage.getItem(CREW_PHOTO_KEY);
      await pushFullStateToCloud(
        appStateRef.current,
        firebaseUser.uid,
        photo,
        cloudIsAdmin,
        getActorLabel(),
        {
          isInitialBootstrap: cloudWorkspaceExists === false,
          onProgress: (label) => setCloudSyncProgress(label),
        }
      );
      setCloudWorkspaceExists(true);
      loadedChunkEpochRef.current = '';
      try {
        localStorage.removeItem('scm_last_chunk_epoch_v1');
      } catch {}
      showToast(
        'Seluruh data lokal berhasil di-upload & disinkronkan ke server PostgreSQL Cloud SQL!',
        'success'
      );
    } catch (err) {
      showToast('Gagal upload ke server database: ' + (err as Error).message, 'error');
    } finally {
      setCloudSyncBusy(false);
      setCloudSyncProgress('');
    }
  };

  const handleReloadFromCloud = async () => {
    if (!browserOnline) {
      showToast('Perangkat sedang OFFLINE. Tidak dapat memuat ulang dari Cloud.', 'error');
      return;
    }
    if (!firebaseUser || cloudStatus !== 'CONNECTED') return;
    setCloudSyncBusy(true);
    try {
      const exists = await checkWorkspaceExists();
      setCloudWorkspaceExists(exists);
      if (!exists) {
        showToast('Database Cloud masih kosong. Upload data dari Admin Cloud terlebih dahulu.', 'info');
        return;
      }
      const [parts, prgr, emps, equips, grRows, giRows, ttbRows, logRows, opRows] = await Promise.all([
        loadChunkedCollection<PartMaster>('master_part_chunks'),
        loadChunkedCollection<PRGRItem>('prgr_chunks'),
        loadChunkedCollection<Employee>('employee_chunks'),
        loadChunkedCollection<Equipment>('equip_chunks'),
        loadAllGrTransactions(),
        loadAllGiTransactions(),
        loadAllTandaTerima(),
        loadAllAuditLogs(),
        loadAllOperatorAccounts(),
      ]);
      setAppState((prev) => ({
        ...prev,
        masterParts: parts,
        prgrList: prgr.map(repairPrgrRowDates),
        masterEmployees: emps,
        masterEquip: equips,
        grTransactions: grRows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
        giTransactions: giRows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
        tandaTerimaList: ttbRows,
        auditLogs: logRows,
        users: opRows.length > 0 ? migrateUsersList(opRows) : prev.users,
      }));
      showToast('Seluruh data terbaru berhasil dimuat ulang dari server PostgreSQL!', 'success');
    } catch (err) {
      showToast('Gagal memuat ulang dari Cloud: ' + (err as Error).message, 'error');
    } finally {
      setCloudSyncBusy(false);
    }
  };

  const updateStateWithAudit = (
    updater: (prev: AppState) => AppState,
    action: string,
    reference: string,
    details: string,
    overrideActor?: UserAccount | null,
    moduleUpdate?: { key: ModuleKey; meta: ModuleUpdateInfo }
  ) => {
    const actor = getActorLabel(overrideActor);
    const ts = formatIntegrityTimestamp();
    const auditEntry = { timestamp: ts, action, reference, actor, details };
    if (moduleUpdate) {
      lastSeenModuleEpochsRef.current[moduleUpdate.key] = Math.max(
        lastSeenModuleEpochsRef.current[moduleUpdate.key] || 0,
        moduleUpdate.meta.epoch
      );
    }
    setAppState((prev) => {
      const next = updater(prev);
      return {
        ...next,
        moduleUpdates: moduleUpdate
          ? { ...(next.moduleUpdates || {}), [moduleUpdate.key]: moduleUpdate.meta }
          : next.moduleUpdates,
        auditLogs: [auditEntry, ...next.auditLogs],
      };
    });
    if (isCloudLive && firebaseUser) {
      void syncAppendAuditLog(auditEntry, firebaseUser.uid).catch((err) => {
        console.error('Audit log cloud sync warning:', err);
      });
    }
  };

  // Auth handlers
  const handleLogin = async (e: React.FormEvent) => {
    e.preventDefault();
    const u = loginUsername.trim().toLowerCase();
    const p = loginPin.trim();
    const candidate = appState.users.find((x) => x.username.toLowerCase() === u);
    const ok = candidate ? await verifyPinMatch(p, candidate.pin) : false;
    if (!candidate || !ok) {
      setLoginError('Username atau PIN salah! Pastikan akun dan PIN Anda benar.');
      return;
    }
    setCurrentUser(candidate);
    localStorage.setItem(SESSION_KEY, JSON.stringify(candidate));
    setLoginError('');
    if (!isAdminAccount(candidate) && activeTab === 'tab-security') {
      setActiveTab('tab-dashboard');
    }
    updateStateWithAudit(
      (s) => s,
      'USER_LOGIN',
      candidate.username,
      `Login berhasil sebagai ${candidate.name} (${candidate.role})`,
      candidate
    );
    showToast(`Selamat datang, ${candidate.name} (${candidate.role})!`, 'success');
  };

  const handleLogout = () => {
    setCurrentUser(null);
    localStorage.removeItem(SESSION_KEY);
    setLoginPin('');
    setActiveTab('tab-dashboard');
  };

  // Crew Photo Upload with automatic resizing & online-only cloud sync
  const handleCrewPhotoUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (isViewer) {
      showToast('Akun Viewer tidak diizinkan mengubah foto dashboard.', 'error');
      e.target.value = '';
      return;
    }
    if (!isOnlineWriteReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung. Pengubahan foto dikunci sementara.', 'error');
      e.target.value = '';
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        const maxWidth = 1280;
        const scale = img.width > maxWidth ? maxWidth / img.width : 1;
        const canvas = document.createElement('canvas');
        canvas.width = Math.round(img.width * scale);
        canvas.height = Math.round(img.height * scale);
        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        const compressedDataUrl = canvas.toDataURL('image/jpeg', 0.85);
        void runOnlineWrite(async () => {
          await syncCrewPhotoToCloud(compressedDataUrl, firebaseUser!.uid);
          localStorage.setItem(CREW_PHOTO_KEY, compressedDataUrl);
          setCrewPhoto(compressedDataUrl);
          updateStateWithAudit(
            (s) => s,
            'UPDATE_CREW_PHOTO',
            'HEADER_PHOTO',
            'Foto Tim Karyawan PT SMA diperbarui dan tersimpan otomatis ke Cloud'
          );
          showToast('Foto pada dashboard berhasil diubah dan disinkronkan ke Cloud!', 'success');
        });
      };
      img.src = String(reader.result);
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  // Computed Analytics (skipped while logged out so login screen is instant; narrow deps prevent recomputing on unrelated edits)
  const prgrMetrics = useMemo(
    () => (currentUser ? computePRGRMetrics(appState) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [currentUser, appState.prgrList, appState.grTransactions, appState.sohSyncDate]
  );
  const invHub = useMemo(
    () => (currentUser ? computeInventoryMatrix(appState, 'HUBWH') : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [currentUser, appState.masterParts, appState.grTransactions, appState.giTransactions, appState.sohBaselineEpoch]
  );
  const invBac = useMemo(
    () => (currentUser ? computeInventoryMatrix(appState, 'BACKLOG') : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [currentUser, appState.masterParts, appState.grTransactions, appState.giTransactions, appState.sohBaselineEpoch]
  );
  const invGst01 = useMemo(
    () => (currentUser ? computeInventoryMatrix(appState, 'GST01') : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [currentUser, appState.masterParts, appState.grTransactions, appState.giTransactions, appState.sohBaselineEpoch]
  );

  const masterPartMap = useMemo(() => {
    const map = new Map<string, PartMaster>();
    for (let i = 0; i < appState.masterParts.length; i++) {
      const p = appState.masterParts[i];
      const k = String(p.itemNumber || '').trim().toUpperCase();
      if (k) map.set(k, p);
    }
    return map;
  }, [appState.masterParts]);

  const openLines = useMemo(() => prgrMetrics.filter((l) => l.isOpen), [prgrMetrics]);
  const uniqueOpenPOCount = useMemo(() => new Set(openLines.map((l) => l.poNumber)).size, [openLines]);
  const realQtyOpenTotal = useMemo(
    () => openLines.reduce((s, l) => s + l.realQtyOpen, 0),
    [openLines]
  );

  // Dashboard Filtered Transactions
  const matchesDashDate = (dateStr: string) => {
    if (dashDateMode === 'all') return true;
    if (dashDateMode === 'single') return !dashSingleDate || dateStr === dashSingleDate;
    if (dashStartDate && dateStr < dashStartDate) return false;
    if (dashEndDate && dateStr > dashEndDate) return false;
    return true;
  };

  const dashSearchLower = dashMaterialSearch.trim().toLowerCase();

  const dashFilteredGR = useMemo(
    () =>
      appState.grTransactions.filter((g) => {
        if (g.status === 'VOID') return false;
        const sub = normSubinv(g.subinv);
        if (sub === 'GST01') return false;
        if (!matchesDashDate(g.date)) return false;
        if (dashSubinv.length > 0 && !dashSubinv.includes(sub)) return false;
        if (dashDept.length > 0 && !dashDept.includes(g.dept)) return false;
        if (dashSearchLower) {
          const hay = `${g.itemNumber} ${g.description} ${g.poNumber} ${g.suratJalan}`.toLowerCase();
          if (!hay.includes(dashSearchLower)) return false;
        }
        return true;
      }),
    [appState.grTransactions, dashDateMode, dashSingleDate, dashStartDate, dashEndDate, dashSubinv, dashDept, dashSearchLower]
  );

  const dashFilteredGI = useMemo(
    () =>
      appState.giTransactions.filter((g) => {
        if (g.status === 'VOID') return false;
        const sub = normSubinv(g.subinv);
        if (sub === 'GST01') return false;
        if (!matchesDashDate(g.date)) return false;
        if (dashSubinv.length > 0 && !dashSubinv.includes(sub)) return false;
        if (dashDept.length > 0 && !dashDept.includes(g.dept)) return false;
        if (dashSearchLower) {
          const hay = `${g.itemNumber} ${g.description} ${g.docNumber} ${g.equipNumber || ''} ${g.employeeName}`.toLowerCase();
          if (!hay.includes(dashSearchLower)) return false;
        }
        return true;
      }),
    [appState.giTransactions, dashDateMode, dashSingleDate, dashStartDate, dashEndDate, dashSubinv, dashDept, dashSearchLower]
  );

  const dailySummary = useMemo(() => {
    const map: Record<string, { gr: number; gi: number; val: number }> = {};
    dashFilteredGR.forEach((g) => {
      if (!map[g.date]) map[g.date] = { gr: 0, gi: 0, val: 0 };
      map[g.date].gr += 1;
      map[g.date].val += Number(g.price) || 0;
    });
    dashFilteredGI.forEach((g) => {
      if (!map[g.date]) map[g.date] = { gr: 0, gi: 0, val: 0 };
      map[g.date].gi += 1;
      const p = masterPartMap.get(String(g.itemNumber || '').trim().toUpperCase());
      map[g.date].val += (Number(g.qty) || 0) * (p ? Number(p.unitValue) || 0 : 0);
    });
    const sortedDates = Object.keys(map).sort();
    return { map, sortedDates };
  }, [dashFilteredGR, dashFilteredGI, masterPartMap]);

  const monthlySummary = useMemo(() => {
    const map: Record<string, { gr: number; gi: number }> = {};
    dashFilteredGR.forEach((g) => {
      const mKey = (g.date || '').slice(0, 7) || 'UNKNOWN';
      if (!map[mKey]) map[mKey] = { gr: 0, gi: 0 };
      map[mKey].gr += 1;
    });
    dashFilteredGI.forEach((g) => {
      const mKey = (g.date || '').slice(0, 7) || 'UNKNOWN';
      if (!map[mKey]) map[mKey] = { gr: 0, gi: 0 };
      map[mKey].gi += 1;
    });
    const sortedMonths = Object.keys(map).sort();
    return { map, sortedMonths };
  }, [dashFilteredGR, dashFilteredGI]);

  const catTotals = useMemo(() => {
    const totals: Record<string, number> = {};
    const includeHub = dashSubinv.length === 0 || dashSubinv.includes('HUBWH');
    const includeBac = dashSubinv.length === 0 || dashSubinv.includes('BACKLOG');
    const addRows = (rows: typeof invHub) => {
      rows.forEach((it) => {
        const part = masterPartMap.get(String(it.itemNumber || '').trim().toUpperCase());
        const catName =
          (part?.inventoryCatalogue || part?.materialCategoryDesc || part?.catalogue || it.catalogue || 'GENERAL')
            .trim()
            .toUpperCase() || 'GENERAL';
        totals[catName] = (totals[catName] || 0) + (Number(it.stockValue) || 0);
      });
    };
    if (includeHub) addRows(invHub);
    if (includeBac) addRows(invBac);
    return Object.fromEntries(
      Object.entries(totals)
        .sort((a, b) => b[1] - a[1])
        .slice(0, 10)
    );
  }, [invHub, invBac, dashSubinv, masterPartMap]);

  const deptTotals = useMemo(() => {
    const grMap: Record<string, number> = {};
    const giMap: Record<string, number> = {};

    dashFilteredGR.forEach((g) => {
      const dept = (g.dept || 'LAINNYA').trim().toUpperCase() || 'LAINNYA';
      const p = masterPartMap.get(String(g.itemNumber || '').trim().toUpperCase());
      const fallbackVal = (Number(g.qty) || 0) * (p ? Number(p.unitValue) || 0 : 0);
      const val = Number(g.price) > 0 ? Number(g.price) : fallbackVal;
      grMap[dept] = (grMap[dept] || 0) + val;
    });

    dashFilteredGI.forEach((g) => {
      const dept = (g.dept || 'LAINNYA').trim().toUpperCase() || 'LAINNYA';
      const p = masterPartMap.get(String(g.itemNumber || '').trim().toUpperCase());
      const val = (Number(g.qty) || 0) * (p ? Number(p.unitValue) || 0 : 1);
      giMap[dept] = (giMap[dept] || 0) + val;
    });

    const allDepts = Array.from(new Set([...Object.keys(grMap), ...Object.keys(giMap)])).sort(
      (a, b) => Math.max(grMap[b] || 0, giMap[b] || 0) - Math.max(grMap[a] || 0, giMap[a] || 0)
    );

    return {
      labels: allDepts,
      grValues: allDepts.map((d) => grMap[d] || 0),
      giValues: allDepts.map((d) => giMap[d] || 0),
    };
  }, [dashFilteredGR, dashFilteredGI, masterPartMap]);

  // Lead Time Summary
  const ltSummary = useMemo(() => {
    const total = prgrMetrics.length;
    const achieveCount = prgrMetrics.filter((l) => l.slaStatus === 'ACHIEVE').length;
    const notAchieveCount = total - achieveCount;
    const achievePct = total ? Math.round((achieveCount / total) * 100) : 0;
    const avgDays = total
      ? (prgrMetrics.reduce((s, l) => s + l.actualLeadDays, 0) / total).toFixed(1)
      : '0';

    const matrix = PRIORITY_RULES.map((rule) => {
      const subset = prgrMetrics.filter((l) => l.prioRule.code === rule.code);
      const subTotal = subset.length;
      const subAch = subset.filter((l) => l.slaStatus === 'ACHIEVE').length;
      const actPct = subTotal ? Math.round((subAch / subTotal) * 100) : null;
      return { rule, subTotal, subAch, actPct };
    });

    return { total, achieveCount, notAchieveCount, achievePct, avgDays, matrix };
  }, [prgrMetrics]);

  // Overview Subinventory & Stock Health Summary
  const overviewData = useMemo(() => {
    const combinedRows = invHub.map((hubRow, idx) => {
      const bacRow = invBac[idx];
      const combinedSohFisik = hubRow.sohFisik + (bacRow?.sohFisik || 0);
      const combinedOracleSoh = hubRow.oracleSoh + (bacRow?.oracleSoh || 0);
      const combinedDiscSoh = combinedSohFisik - combinedOracleSoh;
      const combinedDiscChek: 'BALANCE' | 'PLUS' | 'MINUS' =
        combinedDiscSoh === 0 ? 'BALANCE' : combinedDiscSoh > 0 ? 'PLUS' : 'MINUS';
      return {
        ...hubRow,
        sohFisik: combinedSohFisik,
        oracleSoh: combinedOracleSoh,
        discSoh: combinedDiscSoh,
        discChek: combinedDiscChek,
        stockValue: hubRow.stockValue + (bacRow?.stockValue || 0),
      };
    });

    const activeRows =
      dashSubinv.length === 1 && dashSubinv[0] === 'HUBWH'
        ? invHub
        : dashSubinv.length === 1 && dashSubinv[0] === 'BACKLOG'
          ? invBac
          : combinedRows;

    const filteredRows = activeRows.filter((row) => {
      if (dashDiscFilter.length > 0 && !dashDiscFilter.includes(row.discChek)) return false;
      if (dashSearchLower) {
        const hay = `${row.itemNumber} ${row.consPn} ${row.description} ${row.locator}`.toLowerCase();
        if (!hay.includes(dashSearchLower)) return false;
      }
      return true;
    });

    const balCount = filteredRows.filter((x) => x.discChek === 'BALANCE').length;
    const plusCount = filteredRows.filter((x) => x.discChek === 'PLUS').length;
    const minusCount = filteredRows.filter((x) => x.discChek === 'MINUS').length;
    const totalSku = filteredRows.length;
    const healthPct = totalSku ? Math.round((balCount / totalSku) * 1000) / 10 : 0;

    const filteredTotalValue = filteredRows.reduce((s, x) => s + x.stockValue, 0);
    const totalSohQty = filteredRows.reduce((s, x) => s + x.sohFisik, 0);

    const buildSubSummary = (code: 'HUBWH' | 'BACKLOG', label: string, rows: typeof invHub) => {
      const subRows = rows.filter((row) => {
        if (dashDiscFilter.length > 0 && !dashDiscFilter.includes(row.discChek)) return false;
        if (dashSearchLower) {
          const hay = `${row.itemNumber} ${row.consPn} ${row.description} ${row.locator}`.toLowerCase();
          if (!hay.includes(dashSearchLower)) return false;
        }
        return true;
      });
      const bal = subRows.filter((x) => x.discChek === 'BALANCE').length;
      const plus = subRows.filter((x) => x.discChek === 'PLUS').length;
      const minus = subRows.filter((x) => x.discChek === 'MINUS').length;
      const pct = subRows.length ? Math.round((bal / subRows.length) * 1000) / 10 : 0;
      const sohQty = subRows.reduce((s, x) => s + x.sohFisik, 0);
      const val = subRows.reduce((s, x) => s + x.stockValue, 0);
      const grTx = dashFilteredGR.filter((g) => normSubinv(g.subinv) === code).length;
      const giTx = dashFilteredGI.filter((g) => normSubinv(g.subinv) === code).length;
      const grQty = dashFilteredGR.filter((g) => normSubinv(g.subinv) === code).reduce((s, g) => s + g.qty, 0);
      return {
        code,
        label,
        skuCount: subRows.length,
        sohQty,
        grTx,
        giTx,
        grQty,
        bal,
        plus,
        minus,
        healthPct: pct,
        value: val,
      };
    };

    const subSummaries = [
      buildSubSummary('HUBWH', 'HUBWH (Main WH GAG)', invHub),
      buildSubSummary('BACKLOG', 'BACKLOG', invBac),
    ].filter((s) => dashSubinv.length === 0 || dashSubinv.includes(s.code));

    const grTotalQty = dashFilteredGR.reduce((s, g) => s + g.qty, 0);
    const giTotalQty = dashFilteredGI.reduce((s, g) => s + g.qty, 0);

    return {
      totalAllSku: invHub.length,
      filteredRows,
      totalSku,
      balCount,
      plusCount,
      minusCount,
      healthPct,
      filteredTotalValue,
      totalSohQty,
      subSummaries,
      grTotalQty,
      giTotalQty,
    };
  }, [
    invHub,
    invBac,
    dashSubinv,
    dashDiscFilter,
    dashSearchLower,
    dashFilteredGR,
    dashFilteredGI,
  ]);

  // International SCM SOP Analytics (Top Items, Equipment, Slow/Dead Stock, PIC Productivity)
  const scmAnalytics = useMemo(() => {
    // Pre-index equipment & invBac in O(N) to prevent O(N^2) scans
    const equipByKey = new Map<string, Equipment>();
    for (let i = 0; i < appState.masterEquip.length; i++) {
      const eq = appState.masterEquip[i];
      if (eq.unitNo) equipByKey.set(eq.unitNo.toUpperCase(), eq);
      if (eq.code) equipByKey.set(eq.code.toUpperCase(), eq);
    }
    const invBacByItem = new Map<string, (typeof invBac)[number]>();
    for (let i = 0; i < invBac.length; i++) {
      invBacByItem.set(invBac[i].itemNumber, invBac[i]);
    }

    // 1. Top Items Out (GI)
    const itemMap: Record<
      string,
      { itemNumber: string; description: string; uom: string; qty: number; tx: number; value: number }
    > = {};
    dashFilteredGI.forEach((g) => {
      const key = g.itemNumber;
      const part = masterPartMap.get(String(key || '').trim().toUpperCase());
      const unitVal = part ? Number(part.unitValue) || 0 : 0;
      if (!itemMap[key]) {
        itemMap[key] = {
          itemNumber: key,
          description: g.description,
          uom: g.uom,
          qty: 0,
          tx: 0,
          value: 0,
        };
      }
      itemMap[key].qty += Number(g.qty) || 0;
      itemMap[key].tx += 1;
      itemMap[key].value += (Number(g.qty) || 0) * unitVal;
    });
    const topItemsOut = Object.values(itemMap).sort((a, b) => b.value - a.value || b.qty - a.qty);

    // 2. Top Equipment / Unit Consumers
    const eqMap: Record<
      string,
      { equip: string; model: string; dept: string; qty: number; tx: number; cost: number }
    > = {};
    dashFilteredGI.forEach((g) => {
      const eqKey = (g.equipNumber || g.equipCode || 'GENERAL').trim().toUpperCase() || 'GENERAL';
      const eqMaster = equipByKey.get(eqKey);
      const part = masterPartMap.get(String(g.itemNumber || '').trim().toUpperCase());
      const unitVal = part ? Number(part.unitValue) || 0 : 0;
      if (!eqMap[eqKey]) {
        eqMap[eqKey] = {
          equip: eqKey,
          model: eqMaster?.model || (eqKey === 'GENERAL' ? 'GENERAL / OPERATIONAL' : 'HEAVY UNIT'),
          dept: g.dept || eqMaster?.dept || '-',
          qty: 0,
          tx: 0,
          cost: 0,
        };
      }
      eqMap[eqKey].qty += Number(g.qty) || 0;
      eqMap[eqKey].tx += 1;
      eqMap[eqKey].cost += (Number(g.qty) || 0) * unitVal;
    });
    const topEquipUsers = Object.values(eqMap).sort((a, b) => b.cost - a.cost || b.qty - a.qty);

    // 3. Slow-Moving & Dead Stock
    const giAllQtyByItem: Record<string, number> = {};
    appState.giTransactions.forEach((g) => {
      if (g.status === 'VOID') return;
      giAllQtyByItem[g.itemNumber] = (giAllQtyByItem[g.itemNumber] || 0) + (Number(g.qty) || 0);
    });

    const slowDeadStock: Array<{
      itemNumber: string;
      description: string;
      uom: string;
      totalSoh: number;
      giOut: number;
      idleVal: number;
      classification: 'DEAD STOCK' | 'SLOW MOVING';
    }> = [];
    let deadStockCount = 0;
    let deadStockValue = 0;

    for (let i = 0; i < invHub.length; i++) {
      const row = invHub[i];
      const bac = invBacByItem.get(row.itemNumber);
      const totalSoh = row.sohFisik + (bac?.sohFisik || 0);
      if (totalSoh <= 0) continue;
      const giOut = giAllQtyByItem[row.itemNumber] || 0;
      if (giOut > 2) continue;
      const idleVal = totalSoh * (Number(row.unitValue) || 0);
      const classification: 'DEAD STOCK' | 'SLOW MOVING' = giOut === 0 ? 'DEAD STOCK' : 'SLOW MOVING';
      if (classification === 'DEAD STOCK') {
        deadStockCount += 1;
        deadStockValue += idleVal;
      }
      slowDeadStock.push({
        itemNumber: row.itemNumber,
        description: row.description,
        uom: row.uom,
        totalSoh,
        giOut,
        idleVal,
        classification,
      });
    }
    slowDeadStock.sort((a, b) => b.idleVal - a.idleVal);

    // 4. PIC Productivity per Shift
    const picMap: Record<
      string,
      { pic: string; dayTx: number; nightTx: number; grTx: number; giTx: number; totalQty: number }
    > = {};
    dashFilteredGR.forEach((g) => {
      const pic = (g.prosesBy || 'SYSTEM').trim().toUpperCase();
      if (!picMap[pic]) {
        picMap[pic] = { pic, dayTx: 0, nightTx: 0, grTx: 0, giTx: 0, totalQty: 0 };
      }
      picMap[pic].grTx += 1;
      picMap[pic].dayTx += 1;
      picMap[pic].totalQty += Number(g.qty) || 0;
    });
    dashFilteredGI.forEach((g) => {
      const pic = (g.prosesBy || 'SYSTEM').trim().toUpperCase();
      if (!picMap[pic]) {
        picMap[pic] = { pic, dayTx: 0, nightTx: 0, grTx: 0, giTx: 0, totalQty: 0 };
      }
      picMap[pic].giTx += 1;
      if ((g.shift || '').toUpperCase().includes('NIGHT')) picMap[pic].nightTx += 1;
      else picMap[pic].dayTx += 1;
      picMap[pic].totalQty += Number(g.qty) || 0;
    });
    const picProductivity = Object.values(picMap).sort(
      (a, b) => b.grTx + b.giTx - (a.grTx + a.giTx) || b.totalQty - a.totalQty
    );

    const totalInvVal = overviewData.filteredTotalValue || 1;
    const deadStockRatioPct = Math.round((deadStockValue / totalInvVal) * 1000) / 10;

    return {
      topItemsOut,
      topEquipUsers,
      slowDeadStock,
      deadStockCount,
      deadStockValue,
      deadStockRatioPct,
      picProductivity,
    };
  }, [
    dashFilteredGI,
    dashFilteredGR,
    masterPartMap,
    appState.masterEquip,
    appState.giTransactions,
    invHub,
    invBac,
    overviewData.filteredTotalValue,
  ]);

  // Handlers for transactions & masters (strictly online-only via Cloud gate)
  const handleSubmitGI = async (tx: GITransaction): Promise<boolean> => {
    const stampedTx: GITransaction = { ...tx, createdEpoch: Date.now() };
    const meta = buildModuleMeta(
      tx.docNumber || tx.itemNumber,
      appStateRef.current.giTransactions.length + 1,
      'CREATE'
    );
    const ok = await runOnlineWrite(async () => {
      await syncCreateGI(stampedTx, firebaseUser!.uid, meta);
      updateStateWithAudit(
        (s) => ({ ...s, giTransactions: [stampedTx, ...s.giTransactions] }),
        'INPUT_GI',
        tx.docNumber,
        `GI ${tx.itemNumber} (-${tx.qty} ${tx.uom}) ke ${tx.employeeName} (${tx.employeeId})`,
        undefined,
        { key: 'gi', meta }
      );
      showToast(`GI tersimpan & tersinkron: ${tx.employeeName} (${tx.employeeId}) — ${tx.qty} ${tx.uom}.`, 'success');
    });
    return ok;
  };

  const handleSubmitGR = async (tx: GRTransaction): Promise<boolean> => {
    const stampedTx: GRTransaction = { ...tx, createdEpoch: Date.now() };
    const meta = buildModuleMeta(
      tx.poNumber || tx.suratJalan || tx.itemNumber,
      appStateRef.current.grTransactions.length + 1,
      'CREATE'
    );
    const ok = await runOnlineWrite(async () => {
      await syncCreateGR(stampedTx, firebaseUser!.uid, meta);
      updateStateWithAudit(
        (s) => ({ ...s, grTransactions: [stampedTx, ...s.grTransactions] }),
        'INPUT_GR',
        tx.poNumber,
        `GR ${tx.itemNumber} (+${tx.qty} ${tx.uom}) SJ ${tx.suratJalan}`,
        undefined,
        { key: 'gr', meta }
      );
      showToast(`GR tersimpan & tersinkron: ${tx.itemNumber} (+${tx.qty} ${tx.uom}).`, 'success');
    });
    return ok;
  };

  const handleSaveTandaTerima = async (
    rec: TandaTerimaRecord,
    openPrintAfter: boolean
  ): Promise<boolean> => {
    const meta = buildModuleMeta(
      rec.docNumber,
      appStateRef.current.tandaTerimaList.length + 1,
      'CREATE'
    );
    const ok = await runOnlineWrite(async () => {
      await syncCreateTandaTerima(rec, firebaseUser!.uid, meta);
      updateStateWithAudit(
        (s) => ({ ...s, tandaTerimaList: [rec, ...s.tandaTerimaList] }),
        'INPUT_TANDA_TERIMA',
        rec.docNumber,
        `Tanda Terima ${rec.docNumber} untuk ${rec.receiverName} (${rec.items.length} item)`,
        undefined,
        { key: 'ttb', meta }
      );
      showToast(`Tanda Terima ${rec.docNumber} berhasil disimpan ke Cloud!`, 'success');
      if (openPrintAfter) setPrintTTBRecord(rec);
    });
    return ok;
  };

  const handleUpdateReceiptGiMsr = async (
    id: string,
    giDoc: string,
    msrDoc: string
  ): Promise<boolean> => {
    const cleanGi = giDoc.trim().toUpperCase();
    const cleanMsr = msrDoc.trim().toUpperCase();
    const nextStatusTt: 'OPEN' | 'CLOSED' = cleanGi && cleanMsr ? 'CLOSED' : 'OPEN';
    const target = appStateRef.current.tandaTerimaList.find((t) => t.id === id);
    const meta = buildModuleMeta(
      `${target?.docNumber || id} (${nextStatusTt})`,
      appStateRef.current.tandaTerimaList.length,
      'UPDATE_GI_MSR'
    );
    const ok = await runOnlineWrite(async () => {
      await syncUpdateTandaTerimaGiMsr(id, cleanGi, cleanMsr, firebaseUser!.uid, meta);
      updateStateWithAudit(
        (s) => ({
          ...s,
          tandaTerimaList: s.tandaTerimaList.map((t) =>
            t.id === id
              ? {
                  ...t,
                  giDocNumber: cleanGi,
                  msrDocNumber: cleanMsr,
                  statusTt: nextStatusTt,
                }
              : t
          ),
        }),
        'UPDATE_TTB_GI_MSR',
        target?.docNumber || id,
        `Update Tanda Terima ${target?.docNumber || id} -> GI: ${cleanGi || '-'}, MSR: ${cleanMsr || '-'} (${nextStatusTt})`,
        undefined,
        { key: 'ttb', meta }
      );
      showToast(
        `Tanda Terima ${target?.docNumber || ''} diperbarui (Status: ${nextStatusTt}).`,
        'success'
      );
    });
    return ok;
  };

  // Open Edit Modal
  const openEditRecordModal = (kind: 'GI' | 'GR' | 'PRGR' | 'ITEM', idOrIdx: string | number) => {
    if (isViewer) {
      showToast('Akun Viewer tidak memiliki izin mengedit data.', 'error');
      return;
    }
    if (!isOnlineWriteReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung. Edit dikunci sementara.', 'error');
      return;
    }
    setEditPinInput('');
    if (kind === 'GI') {
      const row = appState.giTransactions.find((x) => x.id === idOrIdx);
      if (!row) return;
      setEditModal({
        kind,
        idOrIdx,
        fields: {
          date: row.date,
          subinv: row.subinv,
          docNumber: row.docNumber,
          qty: row.qty,
          equipNumber: row.equipNumber || '',
          prosesBy: row.prosesBy,
        },
      });
    } else if (kind === 'GR') {
      const row = appState.grTransactions.find((x) => x.id === idOrIdx);
      if (!row) return;
      setEditModal({
        kind,
        idOrIdx,
        fields: {
          date: row.date,
          subinv: row.subinv,
          suratJalan: row.suratJalan,
          qty: row.qty,
          transportasi: row.transportasi || '',
          prosesBy: row.prosesBy,
        },
      });
    } else if (kind === 'PRGR') {
      const row = appState.prgrList[idOrIdx as number];
      if (!row) return;
      setEditModal({
        kind,
        idOrIdx,
        fields: {
          priority: row.priority,
          approvedDate: parseAnyDateToIso(row.approvedDateFirst || row.approvedDate, ''),
          qtyPo: row.qtyPo,
          cancelQty: row.cancelQty || 0,
        },
      });
    } else if (kind === 'ITEM') {
      const part = appState.masterParts[idOrIdx as number];
      if (!part) return;
      setEditModal({
        kind,
        idOrIdx,
        fields: {
          description: part.description,
          locHubwh: part.locHubwh || '',
          startHubwh: part.startHubwh || 0,
          oracleSoh: part.oracleSoh || 0,
          activeFlag: part.isActive === false ? 'N' : 'Y',
        },
      });
    }
  };

  const handleSaveEditedRecord = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editModal) return;
    if (!isSupervisorRole(currentUser)) {
      const pinOk = await verifyPinMatch(editPinInput.trim(), appState.supervisorPin);
      if (!pinOk) {
        showToast('PIN Adminserver (Anti-Hapus) salah! Perubahan ditolak.', 'error');
        return;
      }
    }

    const { kind, idOrIdx, fields } = editModal;
    await runOnlineWrite(async () => {
      if (kind === 'GI') {
        const target = appStateRef.current.giTransactions.find((r) => r.id === idOrIdx);
        if (!target) return;
        const updatedGi: GITransaction = {
          ...target,
          date: String(fields.date),
          subinv: String(fields.subinv),
          docNumber: String(fields.docNumber).trim().toUpperCase(),
          qty: Number(fields.qty),
          equipNumber: String(fields.equipNumber).trim().toUpperCase(),
          prosesBy: String(fields.prosesBy),
        };
        const meta = buildModuleMeta(
          updatedGi.docNumber,
          appStateRef.current.giTransactions.length,
          'EDIT'
        );
        await syncEditGI(updatedGi, firebaseUser!.uid, meta);
        updateStateWithAudit(
          (s) => ({
            ...s,
            giTransactions: s.giTransactions.map((r) => (r.id === idOrIdx ? updatedGi : r)),
          }),
          'EDIT_GI',
          updatedGi.docNumber,
          `Update GI ${idOrIdx} -> Qty ${fields.qty}`,
          undefined,
          { key: 'gi', meta }
        );
      } else if (kind === 'GR') {
        const target = appStateRef.current.grTransactions.find((r) => r.id === idOrIdx);
        if (!target) return;
        const unitPrice = (Number(target.price) || 0) / (Number(target.qty) || 1);
        const newQty = Number(fields.qty);
        const updatedGr: GRTransaction = {
          ...target,
          date: String(fields.date),
          subinv: String(fields.subinv),
          suratJalan: String(fields.suratJalan).trim().toUpperCase(),
          qty: newQty,
          price: newQty * unitPrice,
          transportasi: String(fields.transportasi).trim().toUpperCase(),
          prosesBy: String(fields.prosesBy),
        };
        const meta = buildModuleMeta(
          updatedGr.suratJalan || updatedGr.poNumber,
          appStateRef.current.grTransactions.length,
          'EDIT'
        );
        await syncEditGR(updatedGr, firebaseUser!.uid, meta);
        updateStateWithAudit(
          (s) => ({
            ...s,
            grTransactions: s.grTransactions.map((r) => (r.id === idOrIdx ? updatedGr : r)),
          }),
          'EDIT_GR',
          updatedGr.suratJalan,
          `Update GR ${idOrIdx} -> Qty ${fields.qty}`,
          undefined,
          { key: 'gr', meta }
        );
      } else if (kind === 'PRGR') {
        const nextPrgr = appStateRef.current.prgrList.map((r, idx) =>
          idx === idOrIdx
            ? {
                ...r,
                priority: String(fields.priority),
                approvedDate: String(fields.approvedDate),
                approvedDateFirst: String(fields.approvedDate),
                qtyPo: Number(fields.qtyPo),
                cancelQty: Number(fields.cancelQty),
              }
            : r
        );
        const meta = buildModuleMeta(`PRGR-${idOrIdx}`, nextPrgr.length, 'EDIT');
        const nextStateSnapshot: AppState = {
          ...appStateRef.current,
          prgrList: nextPrgr,
          moduleUpdates: { ...(appStateRef.current.moduleUpdates || {}), prgr: meta },
        };
        await syncDatasetsAndMeta(nextStateSnapshot, { prgr: true }, firebaseUser!.uid);
        updateStateWithAudit(
          (s) => ({ ...s, prgrList: nextPrgr }),
          'EDIT_PRGR',
          `PRGR-${idOrIdx}`,
          `Update PR-GR Priority P${fields.priority}, QtyPO ${fields.qtyPo}`,
          undefined,
          { key: 'prgr', meta }
        );
      } else if (kind === 'ITEM') {
        const nextIsActive = String(fields.activeFlag || 'Y').toUpperCase() !== 'N';
        const nextParts = appStateRef.current.masterParts.map((p, idx) =>
          idx === idOrIdx
            ? {
                ...p,
                description: String(fields.description).trim().toUpperCase(),
                locHubwh: String(fields.locHubwh).trim().toUpperCase(),
                startHubwh: Number(fields.startHubwh),
                oracleSoh: Number(fields.oracleSoh),
                isActive: nextIsActive,
              }
            : p
        );
        const meta = buildModuleMeta(
          String(fields.description).trim().toUpperCase().slice(0, 60),
          nextParts.length,
          'EDIT'
        );
        const nextStateSnapshot: AppState = {
          ...appStateRef.current,
          masterParts: nextParts,
          moduleUpdates: { ...(appStateRef.current.moduleUpdates || {}), itemMaster: meta },
        };
        await syncDatasetsAndMeta(nextStateSnapshot, { parts: true }, firebaseUser!.uid);
        updateStateWithAudit(
          (s) => ({ ...s, masterParts: nextParts }),
          'EDIT_ITEM',
          `ITEM-${idOrIdx}`,
          `Update Item Master ${fields.description} (Active: ${nextIsActive ? 'Y' : 'N'})`,
          undefined,
          { key: 'itemMaster', meta }
        );
      }

      setEditModal(null);
      showToast('Data berhasil diperbarui, tersinkron Cloud, & rumus dihitung ulang!', 'success');
    });
  };

  // Void Modal
  const requestVoid = (type: 'GI' | 'GR' | 'TTB', id: string) => {
    if (isViewer) {
      showToast('Akun Viewer tidak memiliki izin Void.', 'error');
      return;
    }
    if (!isOnlineWriteReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung. Pembatalan (VOID) dikunci.', 'error');
      return;
    }
    setVoidReason('');
    setVoidPin('');
    setVoidError('');
    setVoidModal({ type, id });
  };

  const confirmVoid = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!voidModal) return;
    const pinOk = await verifyPinMatch(voidPin.trim(), appState.supervisorPin);
    if (!pinOk) {
      setVoidError('PIN Adminserver (Anti-Hapus) salah!');
      return;
    }
    const reason = voidReason.trim() || 'Koreksi input';
    await runOnlineWrite(async () => {
      if (voidModal.type === 'GI') {
        const meta = buildModuleMeta(voidModal.id, appStateRef.current.giTransactions.length, 'VOID');
        await syncVoidGI(voidModal.id, firebaseUser!.uid, meta);
        updateStateWithAudit(
          (s) => ({
            ...s,
            giTransactions: s.giTransactions.map((x) =>
              x.id === voidModal.id ? { ...x, status: 'VOID' } : x
            ),
          }),
          'VOID_GI',
          voidModal.id,
          `VOID disetujui PIN Supervisor. Alasan: ${reason}`,
          undefined,
          { key: 'gi', meta }
        );
      } else if (voidModal.type === 'GR') {
        const meta = buildModuleMeta(voidModal.id, appStateRef.current.grTransactions.length, 'VOID');
        await syncVoidGR(voidModal.id, firebaseUser!.uid, meta);
        updateStateWithAudit(
          (s) => ({
            ...s,
            grTransactions: s.grTransactions.map((x) =>
              x.id === voidModal.id ? { ...x, status: 'VOID' } : x
            ),
          }),
          'VOID_GR',
          voidModal.id,
          `VOID disetujui PIN Supervisor. Alasan: ${reason}`,
          undefined,
          { key: 'gr', meta }
        );
      } else {
        const meta = buildModuleMeta(voidModal.id, appStateRef.current.tandaTerimaList.length, 'VOID');
        await syncVoidTandaTerima(voidModal.id, firebaseUser!.uid, meta);
        updateStateWithAudit(
          (s) => ({
            ...s,
            tandaTerimaList: s.tandaTerimaList.map((x) =>
              x.id === voidModal.id ? { ...x, status: 'VOID' } : x
            ),
          }),
          'VOID_TANDA_TERIMA',
          voidModal.id,
          `VOID Tanda Terima disetujui PIN Supervisor. Alasan: ${reason}`,
          undefined,
          { key: 'ttb', meta }
        );
      }
      setVoidModal(null);
      showToast('Transaksi berhasil di-VOID di Cloud & stok otomatis dikembalikan.', 'success');
    });
  };

  // Update Tanggal SOH & PR-GR
  const handleUpdateSyncDate = async (newDate: string): Promise<boolean> => {
    if (isViewer) {
      showToast('Akun Viewer tidak diizinkan mengubah tanggal periode.', 'error');
      return false;
    }
    const clean = (newDate || '').trim().slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(clean)) {
      showToast('Format tanggal tidak valid. Gunakan format YYYY-MM-DD.', 'error');
      return false;
    }
    return runOnlineWrite(async () => {
      const meta = buildModuleMeta(`Periode ${clean}`, appStateRef.current.masterParts.length, 'UPDATE_DATE');
      const nextStateSnapshot: AppState = {
        ...appStateRef.current,
        sohSyncDate: clean,
        prgrSyncDate: clean,
        moduleUpdates: { ...(appStateRef.current.moduleUpdates || {}), soh: meta },
      };
      await syncDatasetsAndMeta(nextStateSnapshot, { datesOnly: true }, firebaseUser!.uid);
      setSyncDateDraft(clean);
      updateStateWithAudit(
        (s) => ({ ...s, sohSyncDate: clean, prgrSyncDate: clean }),
        'UPDATE_SYNC_DATE',
        clean,
        `Tanggal update SOH Oracle & PR-GR diperbarui menjadi ${clean}`,
        undefined,
        { key: 'soh', meta }
      );
      showToast(`Tanggal update berhasil diperbarui ke ${clean} & tersinkron Cloud!`, 'success');
    });
  };

  // Save Stock Awal Tahun (Manual Form -> Start column)
  const handleSaveStartStock = async (payload: StartStockPayload): Promise<boolean> => {
    if (isViewer) {
      showToast('Akun Viewer tidak diizinkan mengubah Stock Awal Tahun.', 'error');
      return false;
    }
    return runOnlineWrite(async () => {
      const idx = appStateRef.current.masterParts.findIndex(
        (p) =>
          p.itemNumber.toUpperCase() === payload.partNumber ||
          (p.altPartNumber || '').toUpperCase() === payload.partNumber ||
          (p.longDescription || '').toUpperCase() === payload.partNumber
      );
      const nextParts = [...appStateRef.current.masterParts];
      if (idx >= 0) {
        const cur = { ...nextParts[idx] };
        if (payload.description) cur.description = payload.description;
        if (payload.altPartNumber) cur.altPartNumber = payload.altPartNumber;
        if (payload.materialCategory) cur.materialCategoryDesc = payload.materialCategory;
        if (payload.equipment) cur.equipApplicability = payload.equipment;
        if (payload.subinv === 'BACKLOG') {
          cur.startBacklog = payload.startQty;
          if (payload.subLocator) cur.locBacklog = payload.subLocator;
        } else if (payload.subinv === 'GST01') {
          cur.startGst01 = payload.startQty;
          if (payload.subLocator) cur.locGst01 = payload.subLocator;
          else if (!cur.locGst01) cur.locGst01 = 'GST01';
        } else if (payload.subinv === 'UNKNOWN') {
          cur.startUnknown = payload.startQty;
        } else {
          cur.startHubwh = payload.startQty;
          if (payload.subLocator) cur.locHubwh = payload.subLocator;
        }
        nextParts[idx] = cur;
      } else {
        nextParts.unshift({
          itemNumber: payload.partNumber,
          altPartNumber: payload.altPartNumber || undefined,
          description: payload.description || 'ITEM START STOCK',
          catalogue: getMaterialCat3(payload.materialCategory || payload.description),
          materialCategoryDesc: payload.materialCategory || undefined,
          uom: 'Ea',
          locHubwh: payload.subinv === 'HUBWH' ? payload.subLocator || '0101A0101' : '',
          locBacklog: payload.subinv === 'BACKLOG' ? payload.subLocator : '',
          locGst01: payload.subinv === 'GST01' ? payload.subLocator || 'GST01' : undefined,
          oracleSoh: 0,
          oracleBacklogSoh: 0,
          oracleGst01Soh: 0,
          startHubwh: payload.subinv === 'HUBWH' ? payload.startQty : 0,
          startBacklog: payload.subinv === 'BACKLOG' ? payload.startQty : 0,
          startGst01: payload.subinv === 'GST01' ? payload.startQty : 0,
          startUnknown: payload.subinv === 'UNKNOWN' ? payload.startQty : 0,
          unitValue: 0,
          equipApplicability: payload.equipment || undefined,
          isActive: true,
        });
      }
      const meta = buildModuleMeta(
        `${payload.partNumber} (${payload.subinv}: ${payload.startQty})`,
        nextParts.length,
        'START_STOCK'
      );
      const nextStateSnapshot: AppState = {
        ...appStateRef.current,
        masterParts: nextParts,
        hasStartStock: true,
        moduleUpdates: { ...(appStateRef.current.moduleUpdates || {}), startStock: meta },
      };
      await syncDatasetsAndMeta(nextStateSnapshot, { parts: true }, firebaseUser!.uid);
      updateStateWithAudit(
        () => nextStateSnapshot,
        'INPUT_START_STOCK',
        payload.partNumber,
        `Set Start Qty (${payload.subinv}) = ${payload.startQty} untuk ${payload.partNumber}`,
        undefined,
        { key: 'startStock', meta }
      );
      setSyncSohStartWithOracle(false);
      showToast(
        `Stock Awal ${payload.partNumber} (${payload.subinv}: ${payload.startQty}) tersimpan ke Start & Cloud!`,
        'success'
      );
    });
  };

  // Excel Imports & Workbook Structure Inspector (strictly online-only)
  const handleExcelImport = async (
    file: File,
    dataset: ImportDatasetType,
    targetSheetName?: string,
    syncStartOverride?: boolean
  ): Promise<boolean> => {
    if (isViewer) {
      showToast('Akun Viewer tidak diizinkan mengimpor data.', 'error');
      return false;
    }
    return runOnlineWrite(async () => {
      showToast(
        `Memproses ${file.name} (${(file.size / (1024 * 1024)).toFixed(1)} MB) & mengirim ke Cloud...`,
        'info'
      );
      const currentSnapshot = appStateRef.current;
      const effectiveDate =
        syncDateDraft && /^\d{4}-\d{2}-\d{2}$/.test(syncDateDraft)
          ? syncDateDraft
          : currentSnapshot.sohSyncDate;
      const shouldSyncStart =
        dataset === 'SOH' ? syncStartOverride ?? syncSohStartWithOracle : undefined;
      const { nextState, count, sheetUsed, deactivatedCount, uniqueSkuCount } =
        await parseDedicatedImport(
          file,
          dataset,
          currentSnapshot,
          targetSheetName,
          effectiveDate,
          shouldSyncStart
        );

      const modKeyMap: Record<ImportDatasetType, ModuleKey> = {
        SOH: 'soh',
        PRGR: 'prgr',
        ITEM_MASTER: 'itemMaster',
        START_STOCK: 'startStock',
        EMPLOYEE: 'employee',
        EQUIPMENT: 'equipment',
        GR: 'gr',
        GI: 'gi',
      };
      const modKey = modKeyMap[dataset];
      const totalAfter =
        dataset === 'PRGR'
          ? nextState.prgrList.length
          : dataset === 'EMPLOYEE'
            ? nextState.masterEmployees.length
            : dataset === 'EQUIPMENT'
              ? nextState.masterEquip.length
              : dataset === 'GR'
                ? nextState.grTransactions.length
                : dataset === 'GI'
                  ? nextState.giTransactions.length
                  : nextState.masterParts.length;
      const meta = buildModuleMeta(
        `${file.name} (${sheetUsed}, +${count})`,
        totalAfter,
        `IMPORT_${dataset}`
      );
      nextState.moduleUpdates = {
        ...(nextState.moduleUpdates || {}),
        [modKey]: meta,
      };

      if (dataset === 'GR') {
        const addedRows = nextState.grTransactions.slice(0, count);
        await syncBatchCreateGR(addedRows, firebaseUser!.uid, meta);
      } else if (dataset === 'GI') {
        const addedRows = nextState.giTransactions.slice(0, count);
        await syncBatchCreateGI(addedRows, firebaseUser!.uid, meta);
      } else {
        await syncDatasetsAndMeta(
          nextState,
          {
            parts: dataset === 'SOH' || dataset === 'ITEM_MASTER' || dataset === 'START_STOCK',
            prgr: dataset === 'PRGR',
            employees: dataset === 'EMPLOYEE',
            equip: dataset === 'EQUIPMENT',
          },
          firebaseUser!.uid
        );
      }

      void saveLargeAppState(nextState);
      setSyncDateDraft(nextState.sohSyncDate);
      if (dataset === 'START_STOCK' && nextState.hasStartStock) {
        setSyncSohStartWithOracle(false);
      }
      const mergedRows = dataset === 'SOH' && uniqueSkuCount ? Math.max(0, count - uniqueSkuCount) : 0;
      const extraNote =
        dataset === 'SOH'
          ? ` -> ${uniqueSkuCount || count} SKU unik aktif${mergedRows > 0 ? ` (${mergedRows} baris multi-lokasi/subinventory digabung otomatis)` : ''}, ${deactivatedCount || 0} SKU lama non-active`
          : dataset === 'PRGR'
            ? ' (tabel PR-GR diganti baru tanpa menumpuk)'
            : dataset === 'START_STOCK'
              ? ' (Stock Awal Tahun masuk ke kolom Start & terkunci aman)'
              : '';
      updateStateWithAudit(
        () => nextState,
        `IMPORT_${dataset}`,
        `${file.name} (${sheetUsed})`,
        `Berhasil mengimpor ${count} baris ke ${dataset} dari sheet "${sheetUsed}" per ${nextState.sohSyncDate}${extraNote}`,
        undefined,
        { key: modKey, meta }
      );
      showToast(
        `Import ${dataset} berhasil & tersinkron Cloud: ${count} baris per ${nextState.sohSyncDate}${extraNote}!`,
        'success'
      );
    });
  };

  const stageImportFile = (dataset: ImportDatasetType, file: File | null) => {
    setPendingImportFiles((prev) => ({ ...prev, [dataset]: file }));
  };

  const clearStagedImportFile = (dataset: ImportDatasetType) => {
    setPendingImportFiles((prev) => ({ ...prev, [dataset]: null }));
    setImportInputKeys((prev) => ({ ...prev, [dataset]: (prev[dataset] || 0) + 1 }));
  };

  const submitStagedImport = async (dataset: ImportDatasetType) => {
    const file = pendingImportFiles[dataset];
    if (!file) {
      showToast('Pilih file terlebih dahulu lewat Choose File.', 'error');
      return;
    }
    await handleExcelImport(file, dataset);
    clearStagedImportFile(dataset);
  };

  const handleInspectExcelFile = async (file: File) => {
    try {
      const result = await inspectExcelWorkbook(file);
      setExcelInspection(result);
      setInspectFileObj(file);
      setInspectTargetSheet(result.sheets[0]?.sheetName || '');
      showToast(
        `File "${file.name}" terbaca (${result.sheets.length} sheet). Silakan cek atau salin struktur kolomnya.`,
        'success'
      );
    } catch (err) {
      showToast('Gagal membaca file Excel: ' + (err as Error).message, 'error');
    }
  };

  // Backup & Restore JSON
  const handleBackupJson = () => {
    const payload = {
      exportedAt: new Date().toISOString(),
      app: 'Supply Chain Management - Site GAG',
      crewPhoto: localStorage.getItem(CREW_PHOTO_KEY) || null,
      state: appState,
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `Backup_SCM_Site_GAG_${appState.sohSyncDate}.json`;
    a.click();
    updateStateWithAudit((s) => s, 'BACKUP_JSON', a.download, 'Download backup database JSON lengkap');
    showToast('Backup database (.json) berhasil diunduh!', 'success');
  };

  const handleRestoreJson = (file: File) => {
    if (isViewer) {
      showToast('Akun Viewer tidak diizinkan me-restore database.', 'error');
      return;
    }
    if (!isOnlineWriteReady) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung. Restore JSON dikunci.', 'error');
      return;
    }
    if (!cloudIsAdmin) {
      showToast('Restore JSON ke Cloud hanya dapat dilakukan oleh Cloud Admin.', 'error');
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsed = JSON.parse(String(reader.result));
        const restoredState: AppState = parsed.state ? parsed.state : parsed;
        if (!restoredState || !Array.isArray(restoredState.masterParts)) {
          throw new Error('Format file JSON backup tidak valid.');
        }
        const restoredMerged: AppState = {
          ...DEFAULT_STATE,
          ...restoredState,
          sohSyncDate: parseAnyDateToIso(restoredState.sohSyncDate, DEFAULT_STATE.sohSyncDate),
          prgrSyncDate: parseAnyDateToIso(restoredState.prgrSyncDate, DEFAULT_STATE.prgrSyncDate),
          prgrList: Array.isArray(restoredState.prgrList)
            ? restoredState.prgrList.map(repairPrgrRowDates)
            : DEFAULT_STATE.prgrList,
          users:
            Array.isArray(restoredState.users) && restoredState.users.length
              ? migrateUsersList(restoredState.users)
              : DEFAULT_STATE.users,
        };
        void runOnlineWrite(async () => {
          await pushFullStateToCloud(
            restoredMerged,
            firebaseUser!.uid,
            parsed.crewPhoto || null,
            cloudIsAdmin,
            getActorLabel()
          );
          if (parsed.crewPhoto) {
            localStorage.setItem(CREW_PHOTO_KEY, parsed.crewPhoto);
            setCrewPhoto(parsed.crewPhoto);
          }
          const meta = buildModuleMeta(file.name, restoredMerged.masterParts.length, 'RESTORE_JSON');
          updateStateWithAudit(
            () => restoredMerged,
            'RESTORE_JSON',
            file.name,
            'Database berhasil dipulihkan dari file backup JSON ke Cloud',
            undefined,
            { key: 'admin', meta }
          );
          showToast('Database berhasil di-restore dari file JSON & tersinkron Cloud!', 'success');
        });
      } catch (err) {
        showToast('Gagal restore JSON: ' + (err as Error).message, 'error');
      }
    };
    reader.readAsText(file);
  };

  const handlePickBackupFolder = async () => {
    const res = await pickBackupDirectory();
    if (res.error || !res.handle) {
      showToast(res.error || 'Folder gagal dipilih.', 'error');
      return;
    }
    setBackupDirHandle(res.handle);
    const photo = localStorage.getItem(CREW_PHOTO_KEY) || null;
    const writeRes = await writeBackupToDirectory(res.handle, appState, photo, true);
    if (writeRes.ok) {
      const nowLabel = new Date().toLocaleString('id-ID');
      updateBackupConfig({
        enabled: true,
        lastBackupAt: nowLabel,
        lastBackupStatus: `Terhubung & tersimpan ke folder "${res.handle.name}"`,
        lastBackupMode: 'FOLDER',
      });
      showToast(`Folder "${res.handle.name}" terhubung! Auto-backup aktif.`, 'success');
    } else {
      showToast(writeRes.error || 'Folder dipilih, menunggu izin tulis.', 'info');
    }
  };

  const handleDisconnectBackupFolder = async () => {
    await clearDirectoryHandle();
    setBackupDirHandle(null);
    updateBackupConfig({ lastBackupStatus: 'Koneksi folder browser diputus' });
    showToast('Koneksi folder backup diputus.', 'info');
  };

  const handleRunAutoBackupNow = async () => {
    const photo = localStorage.getItem(CREW_PHOTO_KEY) || null;
    const nowLabel = new Date().toLocaleString('id-ID');
    let savedAny = false;

    if (backupDirHandle) {
      const res = await writeBackupToDirectory(backupDirHandle, appState, photo, true);
      if (res.ok) {
        updateBackupConfig({
          lastBackupAt: nowLabel,
          lastBackupStatus: `Sukses backup ke folder "${backupDirHandle.name}" (${res.files.join(', ')})`,
          lastBackupMode: 'FOLDER',
        });
        showToast(`Backup berhasil ditulis ke folder "${backupDirHandle.name}"!`, 'success');
        savedAny = true;
      } else {
        showToast(res.error || 'Gagal menulis ke folder terpilih.', 'error');
      }
    }

    const isSameOriginLan =
      typeof window !== 'undefined' &&
      (window.location.port === '8080' || window.location.hostname === 'localhost');
    if (backupConfig.lanServerUrl.trim() || isSameOriginLan) {
      const lanRes = await pushBackupToLanServer(
        backupConfig.lanServerUrl,
        backupConfig.serverFolderPath,
        appState,
        photo
      );
      if (lanRes.ok) {
        updateBackupConfig({
          lastBackupAt: nowLabel,
          lastBackupStatus: `Sukses backup ke Server (${lanRes.savedPath || backupConfig.serverFolderPath})`,
          lastBackupMode: 'LAN_SERVER',
        });
        showToast(`Backup tersimpan ke Server: ${lanRes.savedPath || backupConfig.serverFolderPath}`, 'success');
        savedAny = true;
      } else if (!savedAny) {
        showToast(`Server LAN belum merespons (${lanRes.error}). Pastikan Start-SMA-Server.ps1 sudah berjalan.`, 'error');
      }
    }

    if (!savedAny && !backupDirHandle && !backupConfig.lanServerUrl.trim() && !isSameOriginLan) {
      showToast(
        'Pilih folder "BACKUP DATA MONITORING DASHBOARD" dulu atau jalankan Start-SMA-Server.ps1.',
        'info'
      );
    }
  };

  const downloadServerScript = (type: 'ps1' | 'node') => {
    const { ps1, nodeJs } = generateLanServerFiles(backupConfig.serverFolderPath);
    const content = type === 'ps1' ? ps1 : nodeJs;
    const blob = new Blob([content], { type: 'text/plain' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = type === 'ps1' ? 'Start-SMA-Server.ps1' : 'server.js';
    a.click();
    showToast(
      `Script ${a.download} diunduh (target auto-backup: ${backupConfig.serverFolderPath}).`,
      'success'
    );
  };

  const handleResetAllBusinessData = async (pinInput: string): Promise<boolean> => {
    if (!isServerAdminAccount(currentUser) || !cloudIsAdmin) {
      showToast('Hanya adminserver & Cloud Admin yang diizinkan mengosongkan database Cloud.', 'error');
      return false;
    }
    const pinOk = await verifyPinMatch(pinInput.trim(), appState.supervisorPin);
    if (!pinOk) {
      showToast('PIN Adminserver (Anti-Hapus) salah! Reset database ditolak.', 'error');
      return false;
    }
    return runOnlineWrite(async () => {
      const today = getTodayIsoDate();
      await syncResetAllBusinessData(today, firebaseUser!.uid, getActorLabel());
      loadedChunkEpochRef.current = '';
      await clearLargeAppState();
      try {
        localStorage.removeItem('scm_last_chunk_epoch_v1');
        localStorage.removeItem(STORAGE_KEY);
      } catch {}
      setSyncDateDraft(today);
      setSyncSohStartWithOracle(true);
      const meta = buildModuleMeta('RESET_ALL_DATA', 0, 'RESET');
      updateStateWithAudit(
        (s) => ({
          ...s,
          sohSyncDate: today,
          prgrSyncDate: today,
          sohBaselineEpoch: undefined,
          sohSourceRowCount: undefined,
          hasStartStock: false,
          masterParts: [],
          prgrList: [],
          grTransactions: [],
          giTransactions: [],
          tandaTerimaList: [],
          masterEmployees: [],
          masterEquip: [],
        }),
        'RESET_BUSINESS_DATA',
        'ALL_DATA',
        'Seluruh data stok, PR-GR, GI, GR, Tanda Terima, Karyawan & Equipment dikosongkan ke 0 di Cloud',
        undefined,
        { key: 'admin', meta }
      );
      showToast('Seluruh data stok & transaksi Cloud berhasil dikosongkan ke 0.', 'success');
    });
  };

  const handlePrintCurrentView = () => {
    const hasInlineTTB =
      activeTab === 'tab-tanda-terima' &&
      !printTTBRecord &&
      Boolean(document.querySelector('#printable-ttb-inline'));
    const tabTitleMap: Record<TabId, string> = {
      'tab-dashboard': 'Laporan Overview & KPI Supply Chain Management',
      'tab-lubricant': 'Laporan Overview Lubricant & Oil SOH (Subinventory GST01)',
      'tab-find': 'Laporan Find Item & Kartu Stok',
      'tab-leadtime': 'Laporan Lead Time PO & SLA (Priority 1–11)',
      'tab-po-open': 'Laporan On Order / PO Open',
      'tab-gi': 'Laporan Transaksi Goods Issued (GI)',
      'tab-gr': 'Laporan Transaksi Goods Receive (GR)',
      'tab-tanda-terima': 'Tanda Terima Barang Resmi',
      'tab-monitoring': 'Laporan Monitoring SOH, PR-GR & Master',
      'tab-backlog': 'Monitoring Report Backlog (PR-GR)',
      'tab-reports': 'Report Goods Receive & Goods Issued Resmi',
      'tab-import': 'Ringkasan Import & Export Excel',
      'tab-security': 'Log Audit & Pengaturan Admin',
    };
    executePrintDocument({
      targetSelector: hasInlineTTB ? '#printable-ttb-inline' : '#printable-area',
      bodyClass: hasInlineTTB ? 'printing-ttb-inline' : undefined,
      documentTitle: tabTitleMap[activeTab] || 'Laporan Supply Chain Management Site GAG',
      onBlockedInPreview: () => {
        showToast(
          'Mode Preview editor memblokir dialog Print browser. Silakan buka link web hasil Publish atau Tab Baru agar tombol Cetak langsung membuka printer tanpa download.',
          'info'
        );
      },
    });
  };

  const switchTab = (tab: TabId) => {
    if (tab === 'tab-security' && !isAdminOnly) {
      showToast('Menu Admin, PIC & Server LAN hanya dapat diakses oleh akun Admin.', 'error');
      return;
    }
    setActiveTab(tab);
    setSidebarOpen(false);
  };

  const greetingText = getTimeGreeting(currentUser?.name);

  return (
    <div className="bg-[#0b1120] text-slate-100 min-h-screen flex flex-col">
      {/* TOASTS */}
      <div className="fixed bottom-4 right-4 z-[70] flex flex-col gap-2 max-w-sm pointer-events-none">
        {toasts.map((t) => {
          const styles =
            t.type === 'success'
              ? 'bg-emerald-900/95 border-emerald-500 text-white'
              : t.type === 'error'
                ? 'bg-rose-900/95 border-rose-500 text-white'
                : 'bg-slate-900/95 border-yellow-400 text-white';
          return (
            <div
              key={t.id}
              className={`pointer-events-auto border px-4 py-3 rounded-2xl shadow-xl text-xs font-bold ${styles}`}
            >
              {t.msg}
            </div>
          );
        })}
      </div>

      {/* USER LOGIN GATE OVERLAY */}
      {!currentUser && (
        <div className="fixed inset-0 z-[60] bg-[#0b1120]/95 backdrop-blur-md flex items-center justify-center p-4 overflow-y-auto">
          <div className="bg-[#111827] border border-slate-800 rounded-3xl shadow-2xl max-w-md w-full overflow-hidden my-auto">
            <div className="bg-gradient-to-r from-[#0f172a] via-[#1e293b] to-[#0f172a] p-6 border-b border-slate-800 flex items-center gap-4">
              <img
                src={SMA_LOGO_URL}
                alt="PT Samudera Mulia Abadi"
                className="w-16 h-14 object-contain bg-white rounded-2xl p-1.5 shadow-md shrink-0"
              />
              <div>
                <span className="px-2.5 py-0.5 rounded-full bg-yellow-400/15 border border-yellow-400/40 text-yellow-400 text-[10px] font-extrabold tracking-wider uppercase">
                  SITE GAG (C0013W1)
                </span>
                <h1 className="text-lg font-extrabold text-white mt-1 leading-tight">
                  Supply Chain Management - Site GAG
                </h1>
                <p className="text-xs text-slate-400">PT Samudera Mulia Abadi &bull; Login Sistem Kontrol</p>
              </div>
            </div>

            <form onSubmit={handleLogin} className="p-6 space-y-4">
              <div>
                <label className="block text-xs font-bold text-slate-300 uppercase tracking-wider mb-1.5">
                  Username / Akun Operator
                </label>
                <input
                  type="text"
                  required
                  autoComplete="username"
                  value={loginUsername}
                  onChange={(e) => setLoginUsername(e.target.value)}
                  placeholder="Masukkan username..."
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3.5 py-2.5 text-white font-semibold focus:outline-none focus:border-yellow-400"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-300 uppercase tracking-wider mb-1.5">
                  PIN / Password Akses
                </label>
                <input
                  type="password"
                  required
                  autoComplete="current-password"
                  value={loginPin}
                  onChange={(e) => setLoginPin(e.target.value)}
                  placeholder="Masukkan PIN..."
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3.5 py-2.5 text-white font-mono font-bold tracking-widest focus:outline-none focus:border-yellow-400"
                />
              </div>

              {loginError && (
                <div className="bg-red-950/80 border border-red-700 text-red-200 text-xs font-semibold px-3.5 py-2.5 rounded-xl">
                  {loginError}
                </div>
              )}

              <button
                type="submit"
                className="w-full min-h-[46px] bg-yellow-400 hover:bg-yellow-300 text-slate-950 font-extrabold rounded-xl shadow-lg transition text-sm"
              >
                Masuk ke Supply Chain Management
              </button>

              <div className="pt-2 border-t border-slate-800 space-y-2">
                {cloudStatus === 'DISCONNECTED' ? (
                  <button
                    type="button"
                    onClick={handleGoogleSignIn}
                    className="w-full min-h-[42px] px-3 rounded-xl bg-emerald-700/80 hover:bg-emerald-600 border border-emerald-500/60 text-white font-bold text-xs transition"
                  >
                    Hubungkan Cloud SQL (Login Google HP/PC)
                  </button>
                ) : (
                  <div className="flex items-center justify-between gap-2 bg-slate-900 border border-slate-800 rounded-xl px-3 py-2 text-[11px]">
                    <span
                      className={`font-bold truncate ${
                        cloudStatus === 'CONNECTED'
                          ? 'text-emerald-300'
                          : cloudStatus === 'UNAUTHORIZED'
                            ? 'text-rose-300'
                            : 'text-sky-300'
                      }`}
                    >
                      {cloudStatus === 'CONNECTED'
                        ? `Cloud Aktif: ${cloudEmail}`
                        : cloudStatus === 'UNAUTHORIZED'
                          ? `Email belum diizinkan: ${cloudEmail}`
                          : 'Memeriksa Cloud...'}
                    </span>
                    <button
                      type="button"
                      onClick={handleGoogleSignOut}
                      className="text-slate-400 hover:text-white font-bold shrink-0"
                    >
                      Putus
                    </button>
                  </div>
                )}
              </div>

              <p className="text-[11px] text-center text-slate-500 pt-1">
                Akses dibatasi. Hubungi Admin Server Warehouse Site GAG untuk pembuatan atau reset akun.
              </p>
            </form>
          </div>
        </div>
      )}

      {/* APP SHELL — only render heavy dashboard DOM after operator login */}
      {currentUser && (
      <div className="flex flex-1 min-h-screen relative">
        {sidebarOpen && (
          <div
            onClick={() => setSidebarOpen(false)}
            className="fixed inset-0 bg-black/70 z-40 lg:hidden"
          />
        )}

        {/* LEFT SIDEBAR NAVIGATION */}
        <aside
          className={`fixed lg:sticky top-0 left-0 z-50 h-screen w-[265px] shrink-0 bg-[#111827] border-r border-slate-800 flex flex-col justify-between transform transition-transform duration-200 ease-out overflow-y-auto ${
            sidebarOpen ? 'translate-x-0' : '-translate-x-full lg:translate-x-0'
          }`}
        >
          <div className="p-4 space-y-5">
            <div className="flex items-center justify-between gap-2 pb-4 border-b border-slate-800">
              <div className="flex items-center gap-3">
                <div className="bg-white rounded-xl p-1 shadow-md shrink-0">
                  <img
                    src={SMA_LOGO_URL}
                    alt="Logo PT Samudera Mulia Abadi"
                    className="w-11 h-10 object-contain"
                  />
                </div>
                <div>
                  <div className="text-sm font-extrabold text-white leading-tight">
                    PT Samudera<br />Mulia Abadi
                  </div>
                  <div className="text-[10px] font-extrabold text-yellow-400 tracking-wider uppercase mt-0.5">
                    SITE GAG &bull; C0013W1
                  </div>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setSidebarOpen(false)}
                className="lg:hidden min-h-[40px] min-w-[40px] rounded-xl bg-slate-800 text-slate-300 flex items-center justify-center text-lg font-bold"
              >
                &times;
              </button>
            </div>

            {/* Logged-In User Card */}
            <div className="bg-[#1e293b]/90 border border-slate-700/80 rounded-2xl p-3 flex items-center justify-between gap-2">
              <div className="min-w-0">
                <div className="text-[10px] font-bold uppercase tracking-wider text-yellow-400">
                  {currentUser?.role || 'GUEST'}
                </div>
                <div className="text-xs font-extrabold text-white truncate">
                  {currentUser?.name || '-'}
                </div>
                <div className="text-[10px] text-slate-400 font-mono">
                  {currentUser?.shift || 'DAY SHIFT'} &bull; C0013W1
                </div>
              </div>
              <button
                type="button"
                onClick={handleLogout}
                className="min-h-[38px] px-2.5 rounded-xl bg-slate-800 hover:bg-red-900/70 border border-slate-700 text-[11px] font-bold text-slate-200 hover:text-white transition shrink-0"
              >
                Keluar
              </button>
            </div>

            {/* Organized Vertical Menu List */}
            <nav className="space-y-4">
              <div className="space-y-1">
                <div className="px-3 text-[10px] font-extrabold uppercase tracking-wider text-slate-500">
                  Monitoring &amp; Analisa
                </div>
                <button
                  type="button"
                  onClick={() => switchTab('tab-dashboard')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center gap-3 transition ${
                    activeTab === 'tab-dashboard'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>Overview &amp; KPI SCM</span>
                </button>

                <button
                  type="button"
                  onClick={() => switchTab('tab-lubricant')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center justify-between transition ${
                    activeTab === 'tab-lubricant'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>Overview Lubricant</span>
                  <span
                    className={`px-1.5 py-0.5 rounded text-[10px] font-mono ${
                      activeTab === 'tab-lubricant'
                        ? 'bg-slate-950/15 text-slate-950 font-extrabold'
                        : 'bg-amber-500/20 text-amber-300'
                    }`}
                  >
                    GST01 &bull; {invGst01.length}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={() => switchTab('tab-find')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center justify-between transition ${
                    activeTab === 'tab-find'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>Find Item &amp; Stok</span>
                  <span className="px-1.5 py-0.5 rounded bg-slate-800 text-slate-300 text-[10px] font-mono">
                    {appState.masterParts.length}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={() => switchTab('tab-leadtime')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center justify-between transition ${
                    activeTab === 'tab-leadtime'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>Lead Time PO &amp; SLA</span>
                  <span className="px-1.5 py-0.5 rounded bg-amber-400/20 text-amber-300 text-[10px] font-mono">
                    P1-P11
                  </span>
                </button>

                <button
                  type="button"
                  onClick={() => switchTab('tab-po-open')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center justify-between transition ${
                    activeTab === 'tab-po-open'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>On Order / PO Open</span>
                  <span className="px-1.5 py-0.5 rounded bg-sky-500/20 text-sky-300 text-[10px] font-mono">
                    {uniqueOpenPOCount}
                  </span>
                </button>
              </div>

              <div className="space-y-1">
                <div className="px-3 text-[10px] font-extrabold uppercase tracking-wider text-slate-500">
                  Operasional Gudang
                </div>
                <button
                  type="button"
                  onClick={() => switchTab('tab-gi')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center gap-3 transition ${
                    activeTab === 'tab-gi'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>Good Issued (GI)</span>
                </button>

                <button
                  type="button"
                  onClick={() => switchTab('tab-gr')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center gap-3 transition ${
                    activeTab === 'tab-gr'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>Good Receive (GR)</span>
                </button>

                <button
                  type="button"
                  onClick={() => switchTab('tab-tanda-terima')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center gap-3 transition ${
                    activeTab === 'tab-tanda-terima'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>Tanda Terima Barang</span>
                </button>
              </div>

              <div className="space-y-1">
                <div className="px-3 text-[10px] font-extrabold uppercase tracking-wider text-slate-500">
                  Master &amp; Sistem
                </div>
                <button
                  type="button"
                  onClick={() => switchTab('tab-monitoring')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center gap-3 transition ${
                    activeTab === 'tab-monitoring'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>Stok SOH, PR-GR &amp; Master</span>
                </button>

                <button
                  type="button"
                  onClick={() => switchTab('tab-backlog')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center gap-3 transition ${
                    activeTab === 'tab-backlog'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>Monitoring Backlog</span>
                </button>

                <button
                  type="button"
                  onClick={() => switchTab('tab-reports')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center gap-3 transition ${
                    activeTab === 'tab-reports'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>GR &amp; GI Reports (Print)</span>
                </button>

                <button
                  type="button"
                  onClick={() => switchTab('tab-import')}
                  className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center gap-3 transition ${
                    activeTab === 'tab-import'
                      ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                      : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                  }`}
                >
                  <span>Form Import / Export Excel</span>
                </button>

                {isAdminOnly && (
                  <button
                    type="button"
                    onClick={() => switchTab('tab-security')}
                    className={`w-full min-h-[42px] px-3.5 py-2 rounded-xl text-xs flex items-center gap-3 transition ${
                      activeTab === 'tab-security'
                        ? 'bg-yellow-400 text-slate-950 font-extrabold shadow-md'
                        : 'font-bold text-slate-300 hover:bg-slate-800 hover:text-white'
                    }`}
                  >
                    <span>Admin, PIC &amp; Server LAN</span>
                  </button>
                )}
              </div>
            </nav>
          </div>

          <div className="p-4 border-t border-slate-800 space-y-2 text-[11px]">
            <div className="flex items-center justify-between text-slate-400">
              <span>PostgreSQL Cloud:</span>
              {cloudStatus === 'CONNECTED' ? (
                <span className="px-2 py-0.5 rounded bg-emerald-950 border border-emerald-700 text-emerald-300 font-bold">
                  {cloudWorkspaceExists === false ? 'SIAP UPLOAD' : 'LIVE SYNC'}
                </span>
              ) : (
                <button
                  type="button"
                  onClick={handleGoogleSignIn}
                  className="px-2 py-0.5 rounded bg-amber-950 border border-amber-700 text-amber-300 font-bold hover:bg-amber-900"
                >
                  HUBUNGKAN
                </button>
              )}
            </div>
            <div className="flex items-center justify-between text-slate-400">
              <span>PIN Anti-Hapus:</span>
              <span className="px-2 py-0.5 rounded bg-rose-950 border border-rose-700 text-rose-300 font-bold">
                TERKUNCI
              </span>
            </div>
            <div className="flex items-center justify-between text-slate-400">
              <span>Sync SOH Oracle:</span>
              <span className="font-mono text-slate-200 font-semibold">{appState.sohSyncDate}</span>
            </div>
          </div>
        </aside>

        {/* RIGHT WORKSPACE */}
        <div className="flex-1 flex flex-col min-w-0">
          {/* TOP MOBILE BAR */}
          <div className="lg:hidden sticky top-0 z-30 bg-[#111827]/95 backdrop-blur border-b border-slate-800 px-4 py-2.5 flex items-center justify-between gap-2 no-print">
            <div className="flex items-center gap-2.5">
              <button
                type="button"
                onClick={() => setSidebarOpen(true)}
                aria-label="Buka Menu"
                className="min-h-[44px] min-w-[44px] rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-yellow-400 flex items-center justify-center"
              >
                <svg className="w-6 h-6" fill="none" stroke="currentColor" strokeWidth="2.2" viewBox="0 0 24 24">
                  <path strokeLinecap="round" strokeLinejoin="round" d="M4 6h16M4 12h16M4 18h16" />
                </svg>
              </button>
              <img
                src={SMA_LOGO_URL}
                alt="SMA"
                className="w-9 h-8 object-contain bg-white rounded-lg p-0.5"
              />
              <div>
                <div className="text-xs font-extrabold text-white leading-tight">
                  Supply Chain Management - Site GAG
                </div>
                <div className="text-[10px] text-yellow-400 font-bold">
                  {currentUser?.name || 'SUPERVISOR'}
                </div>
              </div>
            </div>
            {!isViewer && (
              <button
                type="button"
                onClick={() => switchTab('tab-gi')}
                className="min-h-[40px] px-3 rounded-xl bg-yellow-400 text-slate-950 font-extrabold text-xs shadow"
              >
                + GI / GR
              </button>
            )}
          </div>

          {/* EXECUTIVE HEADER BANNER — Full-Width Edge-to-Edge Landscape Banner */}
          <header className="px-4 sm:px-6 pt-4 sm:pt-5 no-print">
            <div className="relative rounded-2xl overflow-hidden border border-slate-700/80 bg-[#0b1222] shadow-2xl">
              {/* Full-bleed edge-to-edge background photo */}
              <img
                src={crewPhoto}
                alt="Karyawan PT Samudera Mulia Abadi-Site GAG"
                referrerPolicy="no-referrer"
                className="absolute inset-0 w-full h-full object-cover object-center"
              />
              {/* Seamless left-to-right gradient fade + bottom scrim for crisp legibility */}
              <div
                className="absolute inset-0"
                style={{
                  background:
                    'linear-gradient(90deg, rgba(11,18,34,0.96) 0%, rgba(11,18,34,0.88) 42%, rgba(11,18,34,0.52) 72%, rgba(11,18,34,0.22) 100%)',
                }}
              />
              <div className="absolute inset-0 bg-gradient-to-t from-[#0b1120]/85 via-transparent to-[#0b1222]/30" />

              {/* Foreground content across full landscape container */}
              <div className="relative z-10 p-4 sm:p-6 flex flex-col justify-between gap-4 min-h-[168px]">
                {/* Top row: Brand Title on left, ONLY Cetak + Ganti Foto Tim SMA at top-right corner */}
                <div className="flex flex-wrap items-start justify-between gap-3">
                  <div className="flex items-center gap-3.5">
                    <div className="bg-white rounded-xl p-1.5 shadow-lg shrink-0">
                      <img
                        src={SMA_LOGO_URL}
                        alt="PT Samudera Mulia Abadi"
                        className="w-11 h-10 sm:w-12 sm:h-11 object-contain"
                      />
                    </div>
                    <div>
                      <h1 className="text-lg sm:text-2xl font-black text-white tracking-tight drop-shadow-sm">
                        MONITORING &amp; REPORTING WH (C0013W1)
                      </h1>
                      <p className="text-xs sm:text-sm text-slate-200 mt-0.5 font-semibold">
                        PT Samudera Mulia Abadi
                      </p>
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center gap-2 shrink-0">
                    <button
                      type="button"
                      onClick={handlePrintCurrentView}
                      className="min-h-[38px] px-3.5 py-1.5 rounded-xl bg-slate-900/90 hover:bg-slate-800 border border-slate-700 text-white font-bold text-xs transition whitespace-nowrap shrink-0 backdrop-blur-xs shadow"
                    >
                      Cetak
                    </button>
                    {!isViewer && (
                      <label className="min-h-[38px] px-3.5 py-1.5 rounded-xl bg-blue-950/90 hover:bg-blue-900 border border-blue-700/70 text-blue-200 font-bold text-xs cursor-pointer transition flex items-center gap-1.5 whitespace-nowrap shrink-0 backdrop-blur-xs shadow">
                        <span>Ganti Foto Tim SMA</span>
                        <input
                          type="file"
                          accept="image/*"
                          onChange={handleCrewPhotoUpload}
                          className="hidden"
                        />
                      </label>
                    )}
                  </div>
                </div>

                {/* Bottom row: Greeting, Company Slogan & Period aligned bottom-right */}
                <div className="flex justify-end">
                  <div className="flex flex-col sm:items-end justify-end gap-1 shrink-0 bg-[#0b1120]/70 backdrop-blur-xs border border-slate-700/60 rounded-xl px-3.5 py-2.5">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="text-[11px] font-black uppercase tracking-wide text-yellow-400">
                        {greetingText}
                      </span>
                      {cloudStatus === 'CONNECTED' ? (
                        <span className="px-2 py-0.5 rounded bg-emerald-600/30 border border-emerald-500/60 text-emerald-300 text-[10px] font-extrabold">
                          {cloudWorkspaceExists === false ? 'Cloud Kosong' : 'Cloud Live'}
                        </span>
                      ) : (
                        <button
                          type="button"
                          onClick={handleGoogleSignIn}
                          className="px-2 py-0.5 rounded bg-amber-600/30 hover:bg-amber-600/50 border border-amber-500/60 text-amber-200 text-[10px] font-extrabold"
                        >
                          Hubungkan Cloud
                        </button>
                      )}
                    </div>
                    <div className="text-xs font-extrabold text-white">
                      Karyawan PT Samudera Mulia Abadi-Site GAG
                    </div>
                    <div className="flex flex-wrap items-center gap-2 text-[11px]">
                      <span className="font-bold text-yellow-300">
                        PT Samudera Mulia Abadi - Luar Biasa
                      </span>
                      <span className="text-slate-500" aria-hidden="true">
                        &bull;
                      </span>
                      <span className="font-mono font-semibold text-slate-200 tabular-nums">
                        Periode: {appState.sohSyncDate}
                      </span>
                    </div>
                  </div>
                </div>
              </div>

              {/* Bottom gold progress accent line */}
              <div className="relative z-10 h-[3px] w-full bg-slate-800/80 flex">
                <div className="h-full w-1/3 bg-yellow-400" />
                <div className="h-full w-1/6 bg-amber-500/70" />
              </div>
            </div>
          </header>

          {/* MAIN WORKSPACE */}
          <main id="printable-area" className="flex-1 px-4 sm:px-6 py-6 space-y-6">
            {!isOnlineWriteReady && currentUser && (
              <div className="bg-rose-950/90 border border-rose-500/80 rounded-2xl px-4 py-3 flex flex-wrap items-center justify-between gap-3 text-xs no-print shadow-lg">
                <div className="space-y-0.5">
                  <div className="font-extrabold text-rose-200 uppercase tracking-wider text-[11px]">
                    MODE TERKUNCI (OFFLINE / CLOUD BELUM TERHUBUNG)
                  </div>
                  <div className="text-rose-100 font-semibold">
                    {offlineReason}
                  </div>
                </div>
                {!firebaseUser && browserOnline && (
                  <button
                    type="button"
                    onClick={handleGoogleSignIn}
                    className="min-h-[36px] px-4 py-1.5 rounded-xl bg-yellow-400 hover:bg-yellow-300 text-slate-950 font-extrabold text-xs shrink-0"
                  >
                    Hubungkan Cloud Google
                  </button>
                )}
              </div>
            )}
            {/* TAB 1: OVERVIEW & INTERNATIONAL SCM SOP DASHBOARD */}
            {activeTab === 'tab-dashboard' && (
              <section className="space-y-4">
                {/* COMPACT HORIZONTAL FILTER STRIP */}
                <div className="bg-[#111827] border border-slate-800 rounded-2xl p-3.5 sm:p-4 space-y-3">
                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-12 gap-2.5 items-end">
                    <div className="lg:col-span-2">
                      <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-wider mb-1">
                        Mode Tanggal
                      </label>
                      <select
                        value={dashDateMode}
                        onChange={(e) => setDashDateMode(e.target.value as 'all' | 'single' | 'range')}
                        className="w-full min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-bold text-white"
                      >
                        <option value="all">Semua Tanggal</option>
                        <option value="single">Tanggal Spesifik</option>
                        <option value="range">Rentang Tanggal</option>
                      </select>
                    </div>

                    <div className="lg:col-span-2">
                      <MultiSelectDropdown
                        label="Sub Inventory"
                        options={[
                          { value: 'HUBWH', label: 'HUBWH (Main WH)' },
                          { value: 'BACKLOG', label: 'BACKLOG' },
                          { value: 'UNKNOWN', label: 'UNKNOWN' },
                        ]}
                        selectedValues={dashSubinv}
                        onChange={setDashSubinv}
                      />
                    </div>

                    <div className="lg:col-span-2">
                      <MultiSelectDropdown
                        label="Departemen"
                        options={[
                          { value: 'MNTC', label: 'MNTC' },
                          { value: 'MTNC', label: 'MTNC' },
                          { value: 'PROD', label: 'PROD' },
                          { value: 'LGTC', label: 'LGTC' },
                          { value: 'SCM', label: 'SCM' },
                          { value: 'CRCD', label: 'CRCD' },
                          { value: 'HSEN', label: 'HSEN' },
                        ]}
                        selectedValues={dashDept}
                        onChange={setDashDept}
                      />
                    </div>

                    <div className="lg:col-span-2">
                      <MultiSelectDropdown
                        label="Status SOH"
                        options={[
                          { value: 'BALANCE', label: 'BALANCE' },
                          { value: 'PLUS', label: 'PLUS (+)' },
                          { value: 'MINUS', label: 'MINUS (-)' },
                        ]}
                        selectedValues={dashDiscFilter}
                        onChange={setDashDiscFilter}
                      />
                    </div>

                    <div className="lg:col-span-3">
                      <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-wider mb-1">
                        Material / Item / PO / Unit
                      </label>
                      <input
                        type="text"
                        value={dashMaterialSearch}
                        onChange={(e) => setDashMaterialSearch(e.target.value)}
                        placeholder="Cari PN, deskripsi, PO, unit..."
                        className="w-full min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-semibold text-white placeholder:text-slate-500 focus:outline-none focus:border-yellow-400"
                      />
                    </div>

                    <div className="lg:col-span-1 flex justify-end">
                      <button
                        type="button"
                        onClick={() => {
                          setDashDateMode('all');
                          setDashSubinv([]);
                          setDashDept([]);
                          setDashDiscFilter([]);
                          setDashMaterialSearch('');
                        }}
                        className="w-full min-h-[40px] px-3 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-bold text-slate-200 transition"
                      >
                        Reset
                      </button>
                    </div>
                  </div>

                  {dashDateMode === 'single' && (
                    <div className="flex flex-wrap items-center gap-3 pt-1 border-t border-slate-800/80">
                      <span className="text-[11px] font-bold text-slate-400">Tanggal Proses:</span>
                      <input
                        type="date"
                        value={dashSingleDate}
                        onChange={(e) => setDashSingleDate(e.target.value)}
                        className="min-h-[38px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-bold text-white"
                      />
                    </div>
                  )}

                  {dashDateMode === 'range' && (
                    <div className="flex flex-wrap items-center gap-3 pt-1 border-t border-slate-800/80">
                      <span className="text-[11px] font-bold text-slate-400">Rentang Tanggal:</span>
                      <input
                        type="date"
                        value={dashStartDate}
                        onChange={(e) => setDashStartDate(e.target.value)}
                        className="min-h-[38px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-bold text-white"
                      />
                      <span className="text-xs text-slate-500">s/d</span>
                      <input
                        type="date"
                        value={dashEndDate}
                        onChange={(e) => setDashEndDate(e.target.value)}
                        className="min-h-[38px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-bold text-white"
                      />
                    </div>
                  )}
                </div>

                {/* SUMMARY METADATA & STATUS LEGEND BAR */}
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 px-1 text-xs text-slate-400">
                  <div>
                    <span className="font-bold text-white tabular-nums">{overviewData.totalSku}</span> dari{' '}
                    <span className="font-bold text-white tabular-nums">{overviewData.totalAllSku}</span> SKU aktif
                    {appState.sohSourceRowCount && appState.sohSourceRowCount !== overviewData.totalAllSku && (
                      <span className="text-yellow-300 font-semibold">
                        {' '}
                        (dari {appState.sohSourceRowCount.toLocaleString('id-ID')} baris Excel multi-lokasi)
                      </span>
                    )}{' '}
                    &bull;{' '}
                    <span className="font-bold text-white tabular-nums">
                      {dashFilteredGR.length + dashFilteredGI.length}
                    </span>{' '}
                    transaksi &bull; Standar SOP SCM International (SCOR / ISO)
                  </div>
                  <div className="flex flex-wrap items-center gap-3 text-[11px]">
                    <span className="text-slate-500">Status SOH:</span>
                    <span className="flex items-center gap-1.5 text-slate-300">
                      <span className="w-2 h-2 rounded-full bg-emerald-400 inline-block" /> BALANCE
                    </span>
                    <span className="flex items-center gap-1.5 text-slate-300">
                      <span className="w-2 h-2 rounded-full bg-amber-400 inline-block" /> PLUS (+)
                    </span>
                    <span className="flex items-center gap-1.5 text-slate-300">
                      <span className="w-2 h-2 rounded-full bg-rose-400 inline-block" /> MINUS (&minus;)
                    </span>
                  </div>
                </div>

                {/* 6 COMPACT INTERNATIONAL SCM KPI CARDS */}
                <div className="grid grid-cols-2 md:grid-cols-3 xl:grid-cols-6 gap-3">
                  <div
                    onClick={() => switchTab('tab-find')}
                    className="bg-[#111827] hover:border-yellow-400/50 cursor-pointer border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between transition"
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-bold text-slate-400">Stock on Hand</span>
                      <span className="w-6 h-6 rounded-lg bg-slate-800/90 border border-slate-700 text-sky-400 flex items-center justify-center text-[11px] font-black">
                        S
                      </span>
                    </div>
                    <div className="text-xl sm:text-2xl font-black text-white mt-2 tabular-nums">
                      {overviewData.totalSohQty.toLocaleString('id-ID')}{' '}
                      <span className="text-xs font-semibold text-slate-400">Unit</span>
                    </div>
                    <div className="text-[11px] text-slate-400 mt-1.5 truncate">
                      {overviewData.totalSku} SKU &bull; Find Item &rarr;
                    </div>
                  </div>

                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-bold text-slate-400">Inventory Value</span>
                      <span className="w-6 h-6 rounded-lg bg-emerald-950/80 border border-emerald-800/70 text-emerald-400 flex items-center justify-center text-[11px] font-black">
                        Rp
                      </span>
                    </div>
                    <div className="text-xl sm:text-2xl font-black text-emerald-400 mt-2 tabular-nums truncate">
                      {formatCompactIDR(overviewData.filteredTotalValue)}
                    </div>
                    <div className="text-[11px] text-slate-400 mt-1.5 truncate">
                      HUBWH &amp; BACKLOG
                    </div>
                  </div>

                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-bold text-slate-400">Proses Harian</span>
                      <span className="w-6 h-6 rounded-lg bg-yellow-400/15 border border-yellow-400/40 text-yellow-400 flex items-center justify-center text-[11px] font-black">
                        Tx
                      </span>
                    </div>
                    <div className="text-xl sm:text-2xl font-black text-yellow-400 mt-2 tabular-nums">
                      {dashFilteredGR.length + dashFilteredGI.length}
                    </div>
                    <div className="text-[11px] text-slate-400 mt-1.5 truncate">
                      GR {dashFilteredGR.length} (+{overviewData.grTotalQty}) &bull; GI {dashFilteredGI.length} (-{overviewData.giTotalQty})
                    </div>
                  </div>

                  <div
                    onClick={() => switchTab('tab-po-open')}
                    className="bg-[#111827] hover:border-sky-500/60 cursor-pointer border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between transition"
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-bold text-slate-400">Outstanding PO</span>
                      <span className="w-6 h-6 rounded-lg bg-sky-950/80 border border-sky-800/70 text-sky-400 flex items-center justify-center text-[11px] font-black">
                        PO
                      </span>
                    </div>
                    <div className="text-xl sm:text-2xl font-black text-white mt-2 tabular-nums">
                      {realQtyOpenTotal}{' '}
                      <span className="text-xs font-semibold text-slate-400">Ea</span>
                    </div>
                    <div className="text-[11px] text-sky-300 mt-1.5 truncate">
                      {uniqueOpenPOCount} PO Open &bull; Detail &rarr;
                    </div>
                  </div>

                  <div
                    onClick={() => switchTab('tab-leadtime')}
                    className="bg-[#111827] hover:border-amber-500/60 cursor-pointer border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between transition"
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-bold text-slate-400">SLA OTIF (PO&rarr;GR)</span>
                      <span className="w-6 h-6 rounded-lg bg-amber-950/80 border border-amber-800/70 text-amber-400 flex items-center justify-center text-[11px] font-black">
                        %
                      </span>
                    </div>
                    <div className="text-xl sm:text-2xl font-black text-emerald-400 mt-2 tabular-nums">
                      {ltSummary.achievePct}%
                    </div>
                    <div className="text-[11px] text-slate-400 mt-1.5 truncate">
                      {ltSummary.achieveCount} Achieve &bull; {ltSummary.notAchieveCount} Delay
                    </div>
                  </div>

                  <div
                    onClick={() => switchTab('tab-monitoring')}
                    className="bg-[#111827] hover:border-emerald-500/60 cursor-pointer border border-slate-800 rounded-2xl p-3.5 flex flex-col justify-between transition"
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-bold text-slate-400">IRA / Stock Health</span>
                      <span className="w-6 h-6 rounded-lg bg-emerald-950/80 border border-emerald-800/70 text-emerald-400 flex items-center justify-center text-[11px] font-black">
                        &#10003;
                      </span>
                    </div>
                    <div className="text-xl sm:text-2xl font-black text-white mt-2 tabular-nums">
                      {overviewData.healthPct}%
                    </div>
                    <div className="text-[11px] text-slate-400 mt-1.5 truncate">
                      {scmAnalytics.deadStockCount} Dead Stock &bull; {overviewData.minusCount} MIN
                    </div>
                  </div>
                </div>

                {/* ROW 2: STOCK READINESS BY SUBINVENTORY + STOCK HEALTH DOUGHNUT */}
                <div className="grid grid-cols-1 xl:grid-cols-12 gap-4">
                  <div className="xl:col-span-7 bg-[#111827] border border-slate-800 rounded-2xl p-5 flex flex-col justify-between">
                    <div className="flex items-start justify-between gap-3">
                      <div>
                        <h3 className="text-sm font-extrabold text-white">
                          Stock readiness by subinventory (HUBWH &amp; BACKLOG)
                        </h3>
                        <p className="text-xs text-slate-400 mt-0.5">
                          Inventory Record Accuracy (SOH Fisik vs Oracle) dibandingkan capaian OTIF Lead Time PO &rarr; GR.
                        </p>
                      </div>
                      <button
                        type="button"
                        onClick={() => switchTab('tab-monitoring')}
                        className="min-h-[34px] px-3 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-bold text-slate-200 shrink-0 transition"
                      >
                        Detail &rarr;
                      </button>
                    </div>

                    <div className="mt-4 space-y-4">
                      <div className="flex flex-wrap items-center gap-4 text-[11px] text-slate-400">
                        <span className="flex items-center gap-1.5">
                          <span className="w-3 h-1.5 rounded-full bg-yellow-400 inline-block" />
                          Atas: Stock Health (Balance SOH)
                        </span>
                        <span className="flex items-center gap-1.5">
                          <span className="w-3 h-1.5 rounded-full bg-emerald-400 inline-block" />
                          Bawah: OTIF SLA Achieve ({ltSummary.achievePct}%)
                        </span>
                      </div>

                      <div className="space-y-4">
                        {overviewData.subSummaries.map((sub) => (
                          <div key={sub.code} className="space-y-1.5">
                            <div className="flex items-center justify-between text-xs">
                              <span className="font-extrabold text-white">{sub.label}</span>
                              <span className="font-mono font-bold text-slate-200 tabular-nums">
                                {sub.healthPct.toFixed(1)}% / {ltSummary.achievePct.toFixed(1)}%
                              </span>
                            </div>
                            <div className="space-y-1.5">
                              <div className="h-2.5 w-full rounded-full bg-slate-800 overflow-hidden">
                                <div
                                  className="h-full rounded-full bg-yellow-400 transition-all duration-300"
                                  style={{ width: `${Math.min(100, sub.healthPct)}%` }}
                                />
                              </div>
                              <div className="h-2 w-full rounded-full bg-slate-800 overflow-hidden">
                                <div
                                  className="h-full rounded-full bg-emerald-400 transition-all duration-300"
                                  style={{ width: `${Math.min(100, ltSummary.achievePct)}%` }}
                                />
                              </div>
                            </div>
                          </div>
                        ))}
                      </div>

                      <div className="flex justify-between text-[10px] font-mono text-slate-500 pt-1 border-t border-slate-800/80">
                        <span>0%</span>
                        <span>25%</span>
                        <span>50%</span>
                        <span>75%</span>
                        <span>100%</span>
                      </div>
                    </div>
                  </div>

                  <div className="xl:col-span-5 bg-[#111827] border border-slate-800 rounded-2xl p-5 flex flex-col justify-between">
                    <div>
                      <h3 className="text-sm font-extrabold text-white">Stock health (DISC.CHEK)</h3>
                      <p className="text-xs text-slate-400 mt-0.5">
                        Distribusi akurasi stok fisik vs sistem Oracle per SKU; target SOP &ge; 95% BALANCE.
                      </p>
                    </div>

                    <div className="grid grid-cols-1 sm:grid-cols-12 gap-4 items-center my-4">
                      <div className="sm:col-span-5 relative h-40 flex items-center justify-center">
                        <StockHealthDonutChart
                          balance={overviewData.balCount}
                          plus={overviewData.plusCount}
                          minus={overviewData.minusCount}
                        />
                        <div className="absolute inset-0 flex flex-col items-center justify-center pointer-events-none">
                          <span className="text-2xl font-black text-white tabular-nums">
                            {overviewData.totalSku}
                          </span>
                          <span className="text-[10px] text-slate-400 font-semibold">
                            Total SKU
                          </span>
                        </div>
                      </div>

                      <div className="sm:col-span-7 space-y-3 text-xs">
                        <div className="flex items-center justify-between">
                          <div className="flex items-center gap-2">
                            <span className="w-2.5 h-2.5 rounded-sm bg-emerald-400 inline-block" />
                            <span className="font-bold text-slate-200">BALANCE</span>
                          </div>
                          <div className="font-mono tabular-nums">
                            <span className="font-black text-white">{overviewData.balCount}</span>{' '}
                            <span className="text-emerald-400 text-[11px]">
                              ({overviewData.totalSku ? ((overviewData.balCount / overviewData.totalSku) * 100).toFixed(1) : '0.0'}%)
                            </span>
                          </div>
                        </div>

                        <div className="flex items-center justify-between">
                          <div className="flex items-center gap-2">
                            <span className="w-2.5 h-2.5 rounded-sm bg-amber-400 inline-block" />
                            <span className="font-bold text-slate-200">PLUS (+)</span>
                          </div>
                          <div className="font-mono tabular-nums">
                            <span className="font-black text-white">{overviewData.plusCount}</span>{' '}
                            <span className="text-amber-400 text-[11px]">
                              ({overviewData.totalSku ? ((overviewData.plusCount / overviewData.totalSku) * 100).toFixed(1) : '0.0'}%)
                            </span>
                          </div>
                        </div>

                        <div className="flex items-center justify-between">
                          <div className="flex items-center gap-2">
                            <span className="w-2.5 h-2.5 rounded-sm bg-rose-400 inline-block" />
                            <span className="font-bold text-slate-200">MINUS (&minus;)</span>
                          </div>
                          <div className="font-mono tabular-nums">
                            <span className="font-black text-white">{overviewData.minusCount}</span>{' '}
                            <span className="text-rose-400 text-[11px]">
                              ({overviewData.totalSku ? ((overviewData.minusCount / overviewData.totalSku) * 100).toFixed(1) : '0.0'}%)
                            </span>
                          </div>
                        </div>
                      </div>
                    </div>

                    <div className="bg-slate-900/90 border border-slate-800 rounded-xl px-3.5 py-2 flex items-center justify-between text-xs">
                      <span className="text-slate-400">Item sesuai Oracle SOH (IRA)</span>
                      <span className="font-extrabold text-emerald-400 tabular-nums">
                        {overviewData.balCount} baris ({overviewData.healthPct}%)
                      </span>
                    </div>
                  </div>
                </div>

                {/* ROW 3: INVENTORY & INBOUND PIPELINE + INTERNATIONAL SCM SOP SCORECARD */}
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 flex flex-col justify-between space-y-4">
                    <div>
                      <h3 className="text-sm font-extrabold text-white">
                        Inventory &amp; inbound pipeline
                      </h3>
                      <p className="text-xs text-slate-400 mt-0.5">
                        Proporsi SOH Fisik, Qty GR Masuk &amp; Outstanding PO Open (Unit).
                      </p>
                    </div>

                    <div className="flex flex-wrap items-center gap-4 text-[11px] text-slate-300">
                      <span className="flex items-center gap-1.5">
                        <span className="w-2.5 h-2.5 rounded-sm bg-sky-400 inline-block" /> SOH Fisik
                      </span>
                      <span className="flex items-center gap-1.5">
                        <span className="w-2.5 h-2.5 rounded-sm bg-emerald-400 inline-block" /> GR Masuk
                      </span>
                      <span className="flex items-center gap-1.5">
                        <span className="w-2.5 h-2.5 rounded-sm bg-amber-400 inline-block" /> OS PO Open
                      </span>
                    </div>

                    <div className="space-y-3">
                      {(() => {
                        const sohV = Math.max(0, overviewData.totalSohQty);
                        const grV = Math.max(0, overviewData.grTotalQty);
                        const poV = Math.max(0, realQtyOpenTotal);
                        const sum = sohV + grV + poV || 1;
                        return (
                          <div className="space-y-2">
                            <div className="flex items-center justify-between text-xs">
                              <span className="font-bold text-slate-200">SITE GAG (C0013W1)</span>
                              <span className="font-mono font-bold text-white tabular-nums">
                                {(sohV + grV + poV).toLocaleString('id-ID')} Unit
                              </span>
                            </div>
                            <div className="h-3.5 w-full rounded-full bg-slate-800 overflow-hidden flex">
                              <div className="h-full bg-sky-400" style={{ width: `${(sohV / sum) * 100}%` }} />
                              <div className="h-full bg-emerald-400" style={{ width: `${(grV / sum) * 100}%` }} />
                              <div className="h-full bg-amber-400" style={{ width: `${(poV / sum) * 100}%` }} />
                            </div>
                          </div>
                        );
                      })()}

                      <div className="grid grid-cols-3 gap-2 pt-2 border-t border-slate-800/80 text-xs">
                        <div className="bg-slate-900/70 border border-slate-800 rounded-xl p-2.5">
                          <div className="text-[10px] text-slate-400 uppercase font-bold">SOH Fisik</div>
                          <div className="font-mono font-black text-sky-400 mt-0.5 tabular-nums">
                            {overviewData.totalSohQty.toLocaleString('id-ID')}
                          </div>
                        </div>
                        <div className="bg-slate-900/70 border border-slate-800 rounded-xl p-2.5">
                          <div className="text-[10px] text-slate-400 uppercase font-bold">GR Masuk</div>
                          <div className="font-mono font-black text-emerald-400 mt-0.5 tabular-nums">
                            +{overviewData.grTotalQty.toLocaleString('id-ID')}
                          </div>
                        </div>
                        <div className="bg-slate-900/70 border border-slate-800 rounded-xl p-2.5">
                          <div className="text-[10px] text-slate-400 uppercase font-bold">OS PO Open</div>
                          <div className="font-mono font-black text-amber-400 mt-0.5 tabular-nums">
                            {realQtyOpenTotal.toLocaleString('id-ID')}
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>

                  {/* INTERNATIONAL SCM SOP SCORECARD */}
                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 flex flex-col justify-between space-y-4">
                    <div className="flex items-start justify-between gap-2">
                      <div>
                        <h3 className="text-sm font-extrabold text-white">
                          SOP Supply Chain Management Scorecard (SCOR)
                        </h3>
                        <p className="text-xs text-slate-400 mt-0.5">
                          Indikator kinerja pergudangan internasional: IRA, OTIF SLA, Dead Stock &amp; Open Order.
                        </p>
                      </div>
                      <span className="px-2 py-0.5 rounded bg-yellow-400/15 border border-yellow-400/30 text-yellow-400 text-[10px] font-black uppercase shrink-0">
                        ISO / SCOR
                      </span>
                    </div>

                    <div className="space-y-3 text-xs">
                      <div className="space-y-1">
                        <div className="flex justify-between">
                          <span className="text-slate-300 font-semibold">1. Inventory Record Accuracy (IRA &ge; 95%)</span>
                          <span className="font-mono font-bold text-white tabular-nums">{overviewData.healthPct}%</span>
                        </div>
                        <div className="h-2.5 rounded-full bg-slate-800 overflow-hidden">
                          <div
                            className={`h-full rounded-full ${overviewData.healthPct >= 95 ? 'bg-emerald-400' : 'bg-amber-400'}`}
                            style={{ width: `${Math.min(100, overviewData.healthPct)}%` }}
                          />
                        </div>
                      </div>

                      <div className="space-y-1">
                        <div className="flex justify-between">
                          <span className="text-slate-300 font-semibold">2. On-Time In-Full (OTIF PO &rarr; GR SLA)</span>
                          <span className="font-mono font-bold text-white tabular-nums">{ltSummary.achievePct}%</span>
                        </div>
                        <div className="h-2.5 rounded-full bg-slate-800 overflow-hidden">
                          <div
                            className="h-full rounded-full bg-sky-400"
                            style={{ width: `${Math.min(100, ltSummary.achievePct)}%` }}
                          />
                        </div>
                      </div>

                      <div className="space-y-1">
                        <div className="flex justify-between">
                          <span className="text-slate-300 font-semibold">3. Dead Stock Value Exposure (&le; 15% Target)</span>
                          <span className="font-mono font-bold text-rose-300 tabular-nums">
                            {scmAnalytics.deadStockRatioPct}% ({formatCompactIDR(scmAnalytics.deadStockValue)})
                          </span>
                        </div>
                        <div className="h-2.5 rounded-full bg-slate-800 overflow-hidden">
                          <div
                            className="h-full rounded-full bg-rose-400"
                            style={{ width: `${Math.min(100, scmAnalytics.deadStockRatioPct)}%` }}
                          />
                        </div>
                      </div>
                    </div>

                    <div className="pt-2 border-t border-slate-800/80 flex items-center justify-between text-xs">
                      <span className="text-slate-400">
                        Rata-rata Lead Time: <strong className="text-white">{ltSummary.avgDays} Hari</strong>
                      </span>
                      <span className="font-mono font-bold text-amber-300 tabular-nums">
                        {openLines.length} Active Open Line
                      </span>
                    </div>
                  </div>
                </div>

                {/* ROW 4: SUBINVENTORY & SITE SUMMARY TABLE */}
                <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-3">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                    <div>
                      <h3 className="text-sm font-extrabold text-white">
                        Subinventory &amp; Site Summary (HUBWH &amp; BACKLOG)
                      </h3>
                      <p className="text-xs text-slate-400">
                        Klik subinventory untuk memfilter dashboard atau buka tab stok detail.
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => switchTab('tab-monitoring')}
                      className="min-h-[36px] px-3.5 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-bold text-slate-200 self-start sm:self-auto transition"
                    >
                      Lihat semua &rarr;
                    </button>
                  </div>

                  <div className="overflow-x-auto border border-slate-800 rounded-xl">
                    <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                      <thead className="bg-slate-900 text-slate-400 text-[11px] uppercase tracking-wider">
                        <tr>
                          <th className="py-2.5 px-3">Subinv / Site</th>
                          <th className="py-2.5 px-2 text-center">SKU</th>
                          <th className="py-2.5 px-3 text-right">SOH (Qty)</th>
                          <th className="py-2.5 px-2 text-center">GR Tx</th>
                          <th className="py-2.5 px-2 text-center">GI Tx</th>
                          <th className="py-2.5 px-2 text-center">Balance</th>
                          <th className="py-2.5 px-2 text-center">Plus (+)</th>
                          <th className="py-2.5 px-2 text-center">Minus (&minus;)</th>
                          <th className="py-2.5 px-3">Stock Health %</th>
                          <th className="py-2.5 px-3 text-right">Est. Value</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-800">
                        {overviewData.subSummaries.map((sub) => (
                          <tr
                            key={sub.code}
                            onClick={() =>
                              setDashSubinv((prev) =>
                                prev.length === 1 && prev[0] === sub.code ? [] : [sub.code]
                              )
                            }
                            className="hover:bg-slate-800/70 cursor-pointer transition"
                          >
                            <td className="py-2.5 px-3 font-extrabold text-yellow-400">
                              {sub.label}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-white tabular-nums">
                              {sub.skuCount}
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono font-bold text-white tabular-nums">
                              {sub.sohQty.toLocaleString('id-ID')}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-emerald-400 font-bold tabular-nums">
                              {sub.grTx}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-rose-400 font-bold tabular-nums">
                              {sub.giTx}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-emerald-400 font-bold tabular-nums">
                              {sub.bal}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-amber-400 font-bold tabular-nums">
                              {sub.plus}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-rose-400 font-bold tabular-nums">
                              {sub.minus}
                            </td>
                            <td className="py-2.5 px-3">
                              <div className="flex items-center gap-2">
                                <div className="w-20 h-2 rounded-full bg-slate-800 overflow-hidden">
                                  <div
                                    className="h-full rounded-full bg-yellow-400"
                                    style={{ width: `${Math.min(100, sub.healthPct)}%` }}
                                  />
                                </div>
                                <span className="font-mono font-bold text-white tabular-nums">
                                  {sub.healthPct.toFixed(1)}%
                                </span>
                              </div>
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono font-bold text-emerald-400 tabular-nums">
                              {formatCompactIDR(sub.value)}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                {/* ROW 5: TREN GR VS GI (HARIAN & BULANAN TOGGLE) + REKAP HARIAN */}
                <div className="grid grid-cols-1 xl:grid-cols-12 gap-4">
                  <div className="xl:col-span-7 bg-[#111827] border border-slate-800 rounded-2xl p-5">
                    <div className="flex flex-wrap items-center justify-between gap-2 mb-4">
                      <div>
                        <h3 className="text-sm font-extrabold text-white">
                          Tren Proses GR vs GI ({trendViewMode === 'daily' ? 'Per Hari' : 'Per Bulan'})
                        </h3>
                        <p className="text-xs text-slate-400">
                          Perbandingan jumlah transaksi masuk (GR) dan keluar (GI) per periode
                        </p>
                      </div>
                      <div className="inline-flex rounded-xl bg-slate-900 border border-slate-800 p-1">
                        <button
                          type="button"
                          onClick={() => setTrendViewMode('daily')}
                          className={`px-3 py-1 rounded-lg text-xs font-extrabold transition ${
                            trendViewMode === 'daily'
                              ? 'bg-yellow-400 text-slate-950'
                              : 'text-slate-400 hover:text-white'
                          }`}
                        >
                          Per Hari
                        </button>
                        <button
                          type="button"
                          onClick={() => setTrendViewMode('monthly')}
                          className={`px-3 py-1 rounded-lg text-xs font-extrabold transition ${
                            trendViewMode === 'monthly'
                              ? 'bg-yellow-400 text-slate-950'
                              : 'text-slate-400 hover:text-white'
                          }`}
                        >
                          Per Bulan
                        </button>
                      </div>
                    </div>
                    <div className="h-60 sm:h-64">
                      <DailyTrendChart
                        dates={
                          trendViewMode === 'daily'
                            ? dailySummary.sortedDates
                            : monthlySummary.sortedMonths
                        }
                        grCounts={
                          trendViewMode === 'daily'
                            ? dailySummary.sortedDates.map((d) => dailySummary.map[d].gr)
                            : monthlySummary.sortedMonths.map((m) => monthlySummary.map[m].gr)
                        }
                        giCounts={
                          trendViewMode === 'daily'
                            ? dailySummary.sortedDates.map((d) => dailySummary.map[d].gi)
                            : monthlySummary.sortedMonths.map((m) => monthlySummary.map[m].gi)
                        }
                      />
                    </div>
                  </div>

                  <div className="xl:col-span-5 bg-[#111827] border border-slate-800 rounded-2xl p-5 flex flex-col">
                    <div className="flex items-center justify-between mb-3">
                      <div>
                        <h3 className="text-sm font-extrabold text-white">
                          Rekap Proses Harian per Tanggal
                        </h3>
                        <p className="text-xs text-slate-400">Tap tanggal untuk filter harian</p>
                      </div>
                      <span className="px-2.5 py-1 rounded-lg bg-slate-800 text-slate-300 text-xs font-bold">
                        {dailySummary.sortedDates.length} Hari
                      </span>
                    </div>
                    <div className="overflow-x-auto max-h-64 border border-slate-800 rounded-xl flex-1">
                      <table className="w-full text-left border-collapse text-xs">
                        <thead className="bg-slate-900 text-slate-300 sticky top-0">
                          <tr>
                            <th className="py-2.5 px-3">Tanggal</th>
                            <th className="py-2.5 px-2 text-center">GR</th>
                            <th className="py-2.5 px-2 text-center">GI</th>
                            <th className="py-2.5 px-2 text-center">Total</th>
                            <th className="py-2.5 px-3 text-right">Est. Value</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-800">
                          {dailySummary.sortedDates.length === 0 ? (
                            <tr>
                              <td colSpan={5} className="py-6 text-center text-slate-500">
                                Tidak ada transaksi pada filter ini.
                              </td>
                            </tr>
                          ) : (
                            [...dailySummary.sortedDates].reverse().map((dt) => {
                              const d = dailySummary.map[dt];
                              return (
                                <tr
                                  key={dt}
                                  onClick={() => {
                                    setDashDateMode('single');
                                    setDashSingleDate(dt);
                                  }}
                                  className="hover:bg-slate-800/70 cursor-pointer"
                                >
                                  <td className="py-2 px-3 font-mono font-bold text-yellow-400">{dt}</td>
                                  <td className="py-2 px-2 text-center font-mono text-emerald-400 font-bold">
                                    {d.gr}
                                  </td>
                                  <td className="py-2 px-2 text-center font-mono text-rose-400 font-bold">
                                    {d.gi}
                                  </td>
                                  <td className="py-2 px-2 text-center font-mono text-white font-black">
                                    {d.gr + d.gi}
                                  </td>
                                  <td className="py-2 px-3 text-right font-mono text-slate-300 tabular-nums">
                                    {formatCompactIDR(d.val)}
                                  </td>
                                </tr>
                              );
                            })
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>

                {/* ROW 6: TOP ITEM KELUAR & TOP EQUIPMENT PEMAKAI SPAREPART */}
                <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-3">
                    <div className="flex items-center justify-between">
                      <div>
                        <h3 className="text-sm font-extrabold text-white">
                          Top Item Paling Banyak Keluar (Fast-Moving GI)
                        </h3>
                        <p className="text-xs text-slate-400">
                          Peringkat material berdasarkan total pengeluaran &amp; nilai konsumsi (Pareto ABC)
                        </p>
                      </div>
                      <span className="px-2.5 py-1 rounded-lg bg-rose-500/15 text-rose-300 text-xs font-bold">
                        Top {Math.min(10, scmAnalytics.topItemsOut.length)}
                      </span>
                    </div>
                    <div className="overflow-x-auto border border-slate-800 rounded-xl">
                      <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                        <thead className="bg-slate-900 text-slate-400">
                          <tr>
                            <th className="py-2 px-3">#</th>
                            <th className="py-2 px-3">Item &amp; Deskripsi</th>
                            <th className="py-2 px-2 text-center">GI Tx</th>
                            <th className="py-2 px-2 text-right">Qty Keluar</th>
                            <th className="py-2 px-3 text-right">Est. Value</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-800">
                          {scmAnalytics.topItemsOut.length === 0 ? (
                            <tr>
                              <td colSpan={5} className="py-6 text-center text-slate-500">
                                Belum ada pengeluaran GI pada filter ini.
                              </td>
                            </tr>
                          ) : (
                            scmAnalytics.topItemsOut.slice(0, 10).map((it, idx) => (
                              <tr key={it.itemNumber} className="hover:bg-slate-800/50">
                                <td className="py-2 px-3 font-mono font-bold text-yellow-400">
                                  #{idx + 1}
                                </td>
                                <td className="py-2 px-3">
                                  <div className="font-mono font-bold text-sky-400">{it.itemNumber}</div>
                                  <div className="text-[11px] text-slate-300 truncate max-w-[220px]">
                                    {it.description}
                                  </div>
                                </td>
                                <td className="py-2 px-2 text-center font-mono text-slate-300">{it.tx}x</td>
                                <td className="py-2 px-2 text-right font-mono font-black text-rose-400 tabular-nums">
                                  -{it.qty} {it.uom}
                                </td>
                                <td className="py-2 px-3 text-right font-mono font-bold text-white tabular-nums">
                                  {formatCompactIDR(it.value)}
                                </td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>

                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-3">
                    <div className="flex items-center justify-between">
                      <div>
                        <h3 className="text-sm font-extrabold text-white">
                          Top Equipment / Unit Pemakai Sparepart
                        </h3>
                        <p className="text-xs text-slate-400">
                          Analisa beban konsumsi sparepart &amp; biaya perawatan per unit alat berat
                        </p>
                      </div>
                      <span className="px-2.5 py-1 rounded-lg bg-amber-500/15 text-amber-300 text-xs font-bold">
                        Fleet Cost
                      </span>
                    </div>
                    <div className="overflow-x-auto border border-slate-800 rounded-xl">
                      <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                        <thead className="bg-slate-900 text-slate-400">
                          <tr>
                            <th className="py-2 px-3">Unit / Equip</th>
                            <th className="py-2 px-3">Model</th>
                            <th className="py-2 px-2 text-center">Dept</th>
                            <th className="py-2 px-2 text-right">Qty Part</th>
                            <th className="py-2 px-3 text-right">Biaya Sparepart</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-800">
                          {scmAnalytics.topEquipUsers.length === 0 ? (
                            <tr>
                              <td colSpan={5} className="py-6 text-center text-slate-500">
                                Belum ada pemakaian unit pada filter ini.
                              </td>
                            </tr>
                          ) : (
                            scmAnalytics.topEquipUsers.slice(0, 6).map((eq) => (
                              <tr key={eq.equip} className="hover:bg-slate-800/50">
                                <td className="py-2 px-3 font-mono font-extrabold text-yellow-400">
                                  {eq.equip}
                                </td>
                                <td className="py-2 px-3 text-slate-200 font-semibold">{eq.model}</td>
                                <td className="py-2 px-2 text-center font-bold text-slate-300">{eq.dept}</td>
                                <td className="py-2 px-2 text-right font-mono font-bold text-white tabular-nums">
                                  {eq.qty} ({eq.tx}x)
                                </td>
                                <td className="py-2 px-3 text-right font-mono font-bold text-emerald-400 tabular-nums">
                                  {formatCompactIDR(eq.cost)}
                                </td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>

                {/* ROW 7: SLOW-MOVING / DEAD STOCK + PRODUKTIVITAS PIC PER SHIFT */}
                <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-3">
                    <div className="flex items-center justify-between">
                      <div>
                        <h3 className="text-sm font-extrabold text-white">
                          Item Slow-Moving &amp; Dead Stock (Capital Tied-Up)
                        </h3>
                        <p className="text-xs text-slate-400">
                          Material dengan SOH &gt; 0 namun tanpa/minim pergerakan keluar (GI)
                        </p>
                      </div>
                      <span className="px-2.5 py-1 rounded-lg bg-rose-500/15 text-rose-300 text-xs font-bold">
                        {scmAnalytics.slowDeadStock.length} Item
                      </span>
                    </div>
                    <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-72">
                      <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                        <thead className="bg-slate-900 text-slate-400 sticky top-0">
                          <tr>
                            <th className="py-2 px-3">Item Number</th>
                            <th className="py-2 px-2 text-right">Total SOH</th>
                            <th className="py-2 px-2 text-center">GI Out</th>
                            <th className="py-2 px-2 text-center">Status</th>
                            <th className="py-2 px-3 text-right">Idle Value</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-800">
                          {scmAnalytics.slowDeadStock.length === 0 ? (
                            <tr>
                              <td colSpan={5} className="py-6 text-center text-emerald-400 font-bold">
                                Semua stok aktif bergerak (0 Dead Stock).
                              </td>
                            </tr>
                          ) : (
                            scmAnalytics.slowDeadStock.slice(0, 8).map((sd) => (
                              <tr key={sd.itemNumber} className="hover:bg-slate-800/50">
                                <td className="py-2 px-3">
                                  <div className="font-mono font-bold text-white">{sd.itemNumber}</div>
                                  <div className="text-[11px] text-slate-400 truncate max-w-[200px]">
                                    {sd.description}
                                  </div>
                                </td>
                                <td className="py-2 px-2 text-right font-mono font-bold text-yellow-400 tabular-nums">
                                  {sd.totalSoh} {sd.uom}
                                </td>
                                <td className="py-2 px-2 text-center font-mono text-slate-300">
                                  {sd.giOut}
                                </td>
                                <td className="py-2 px-2 text-center">
                                  <span
                                    className={`px-2 py-0.5 rounded text-[10px] font-extrabold ${
                                      sd.classification === 'DEAD STOCK'
                                        ? 'bg-rose-500/20 text-rose-300'
                                        : 'bg-amber-500/20 text-amber-300'
                                    }`}
                                  >
                                    {sd.classification}
                                  </span>
                                </td>
                                <td className="py-2 px-3 text-right font-mono font-bold text-slate-200 tabular-nums">
                                  {formatCompactIDR(sd.idleVal)}
                                </td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>

                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-3">
                    <div className="flex items-center justify-between">
                      <div>
                        <h3 className="text-sm font-extrabold text-white">
                          Produktivitas PIC Warehouse per Shift
                        </h3>
                        <p className="text-xs text-slate-400">
                          Volume transaksi GR + GI yang diproses PIC pada DAY SHIFT &amp; NIGHT SHIFT
                        </p>
                      </div>
                      <span className="px-2.5 py-1 rounded-lg bg-emerald-500/15 text-emerald-300 text-xs font-bold">
                        {scmAnalytics.picProductivity.length} PIC Aktif
                      </span>
                    </div>
                    <div className="overflow-x-auto border border-slate-800 rounded-xl max-h-72">
                      <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                        <thead className="bg-slate-900 text-slate-400 sticky top-0">
                          <tr>
                            <th className="py-2 px-3">Nama PIC Warehouse</th>
                            <th className="py-2 px-2 text-center">DAY</th>
                            <th className="py-2 px-2 text-center">NIGHT</th>
                            <th className="py-2 px-2 text-center">GR / GI</th>
                            <th className="py-2 px-3 text-right">Total Qty</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-800">
                          {scmAnalytics.picProductivity.length === 0 ? (
                            <tr>
                              <td colSpan={5} className="py-6 text-center text-slate-500">
                                Belum ada transaksi PIC pada filter ini.
                              </td>
                            </tr>
                          ) : (
                            scmAnalytics.picProductivity.map((p) => (
                              <tr key={p.pic} className="hover:bg-slate-800/50">
                                <td className="py-2 px-3 font-extrabold text-white">{p.pic}</td>
                                <td className="py-2 px-2 text-center font-mono text-yellow-400 font-bold tabular-nums">
                                  {p.dayTx}
                                </td>
                                <td className="py-2 px-2 text-center font-mono text-sky-400 font-bold tabular-nums">
                                  {p.nightTx}
                                </td>
                                <td className="py-2 px-2 text-center font-mono text-slate-200 tabular-nums">
                                  <span className="text-emerald-400 font-bold">{p.grTx}</span> /{' '}
                                  <span className="text-rose-400 font-bold">{p.giTx}</span>
                                </td>
                                <td className="py-2 px-3 text-right font-mono font-black text-white tabular-nums">
                                  {p.totalQty.toLocaleString('id-ID')} Unit
                                </td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>

                {/* ROW 8: CATEGORY VALUATION & DEPT CONSUMPTION CHARTS */}
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5">
                    <h3 className="text-sm font-extrabold text-white mb-1">
                      Top 10 Valuasi Persediaan per Kategori (Inventory Catalogue)
                    </h3>
                    <p className="text-xs text-slate-400 mb-3">
                      Distribusi nilai aset stok Site GAG berdasarkan Inventory Catalogue (Electrical Part, Consumable, dll)
                    </p>
                    <div className="h-64">
                      <CategoryValChart
                        labels={Object.keys(catTotals)}
                        values={Object.values(catTotals)}
                      />
                    </div>
                  </div>

                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5">
                    <h3 className="text-sm font-extrabold text-white mb-1">
                      Perbandingan Konsumsi per Departemen (GR vs GI)
                    </h3>
                    <p className="text-xs text-slate-400 mb-3">
                      Perbandingan nilai Goods Receive (GR) dan Goods Issued (GI) per departemen
                    </p>
                    <div className="h-56">
                      <DeptGIChart
                        labels={deptTotals.labels}
                        grValues={deptTotals.grValues}
                        giValues={deptTotals.giValues}
                      />
                    </div>
                  </div>
                </div>
              </section>
            )}

            {/* TAB 1L: OVERVIEW LUBRICANT & OIL SOH (GST01) */}
            {activeTab === 'tab-lubricant' && (
              <LubricantOverviewTab
                appState={appState}
                currentUser={currentUser}
                onQuickGI={() => switchTab('tab-gi')}
                onQuickGR={() => switchTab('tab-gr')}
                onNavigateImport={() => switchTab('tab-import')}
                showToast={showToast}
              />
            )}

            {/* TAB 1B: FIND ITEM & CEK STOK PER ITEM NUMBER */}
            {activeTab === 'tab-find' && (
              <FindItemTab
                appState={appState}
                currentUser={currentUser}
                onQuickGI={() => switchTab('tab-gi')}
                onQuickGR={(prefill) => {
                  setGrPrefill(prefill);
                  switchTab('tab-gr');
                }}
                onNavigateTandaTerima={() => switchTab('tab-tanda-terima')}
              />
            )}

            {/* TAB 2: LEAD TIME PO & SLA */}
            {activeTab === 'tab-leadtime' && (
              <section className="space-y-6">
                <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-4">
                    <div className="text-[11px] font-bold uppercase text-slate-400">
                      Total PO Dievaluasi
                    </div>
                    <div className="text-2xl font-black text-white mt-1 tabular-nums">
                      {ltSummary.total} PO Line
                    </div>
                    <div className="text-xs text-slate-400 mt-1">
                      Berdasarkan Approved Date (first time) &rarr; Receipt Date
                    </div>
                  </div>
                  <div className="bg-[#111827] border border-emerald-800/70 rounded-2xl p-4">
                    <div className="text-[11px] font-bold uppercase text-emerald-400">
                      Status: ACHIEVE (Sesuai Target)
                    </div>
                    <div className="text-2xl font-black text-emerald-400 mt-1 tabular-nums">
                      {ltSummary.achieveCount} ({ltSummary.achievePct}%)
                    </div>
                    <div className="text-xs text-emerald-300/80 mt-1">
                      Actual Days &le; Target PO to GR
                    </div>
                  </div>
                  <div className="bg-[#111827] border border-rose-800/70 rounded-2xl p-4">
                    <div className="text-[11px] font-bold uppercase text-rose-400">
                      Status: NOT ACHIEVE (Terlambat)
                    </div>
                    <div className="text-2xl font-black text-rose-400 mt-1 tabular-nums">
                      {ltSummary.notAchieveCount} ({100 - ltSummary.achievePct}%)
                    </div>
                    <div className="text-xs text-rose-300/80 mt-1">
                      Actual Days &gt; Target PO to GR
                    </div>
                  </div>
                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-4">
                    <div className="text-[11px] font-bold uppercase text-yellow-400">
                      Rata-Rata Lead Time Aktual
                    </div>
                    <div className="text-2xl font-black text-yellow-400 mt-1 tabular-nums">
                      {ltSummary.avgDays} Hari
                    </div>
                    <div className="text-xs text-slate-400 mt-1">
                      Dari PO Approve hingga Barang Tiba
                    </div>
                  </div>
                </div>

                <div className="grid grid-cols-1 xl:grid-cols-12 gap-6">
                  <div className="xl:col-span-5 bg-[#111827] border border-slate-800 rounded-2xl p-5 flex flex-col justify-between">
                    <div>
                      <h3 className="text-sm font-extrabold text-white">
                        Grafik Actual vs Target Achievement (%) per Priority
                      </h3>
                      <p className="text-xs text-slate-400 mb-3">
                        Perbandingan capaian SLA pengiriman terhadap standar target PT SMA
                      </p>
                    </div>
                    <div className="h-80">
                      <LeadTimeSLAChart
                        labels={ltSummary.matrix.map((m) => `P${m.rule.code}`)}
                        targetSeries={ltSummary.matrix.map((m) => m.rule.targetAchievePct)}
                        actualSeries={ltSummary.matrix.map((m) => (m.actPct !== null ? m.actPct : 0))}
                      />
                    </div>
                  </div>

                  <div className="xl:col-span-7 bg-[#111827] border border-slate-800 rounded-2xl p-5">
                    <h3 className="text-sm font-extrabold text-white mb-1">
                      Standar Spreading Priority (Priority 1 – 11) &amp; Capaian SLA
                    </h3>
                    <p className="text-xs text-slate-400 mb-3">
                      Referensi Target PO to GR (Days) &amp; Target Achievement (%) Site GAG
                    </p>
                    <div className="overflow-x-auto border border-slate-800 rounded-xl">
                      <table className="w-full text-left border-collapse text-xs">
                        <thead className="bg-slate-900 text-slate-300">
                          <tr>
                            <th className="py-2.5 px-2.5">Priority</th>
                            <th className="py-2.5 px-3">Order Category</th>
                            <th className="py-2.5 px-2 text-center">Target Days</th>
                            <th className="py-2.5 px-2 text-center">Dept</th>
                            <th className="py-2.5 px-2 text-center">Target %</th>
                            <th className="py-2.5 px-2 text-center">Actual %</th>
                            <th className="py-2.5 px-2 text-center">Status SLA</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-800">
                          {ltSummary.matrix.map(({ rule, subTotal, subAch, actPct }) => (
                            <tr key={rule.code} className="hover:bg-slate-800/60">
                              <td className="py-2 px-2.5 font-extrabold text-yellow-400">{rule.label}</td>
                              <td className="py-2 px-3 text-slate-200 font-semibold">{rule.category}</td>
                              <td className="py-2 px-2 text-center font-mono font-bold text-white">
                                {rule.targetDays}d
                              </td>
                              <td className="py-2 px-2 text-center font-bold text-slate-300">{rule.dept}</td>
                              <td className="py-2 px-2 text-center font-mono text-sky-400 font-bold">
                                {rule.targetAchievePct}%
                              </td>
                              <td
                                className={`py-2 px-2 text-center font-mono font-black ${
                                  actPct !== null && actPct >= rule.targetAchievePct
                                    ? 'text-emerald-400'
                                    : 'text-amber-300'
                                }`}
                              >
                                {actPct !== null ? `${actPct}% (${subAch}/${subTotal})` : '-'}
                              </td>
                              <td className="py-2 px-2 text-center">
                                {actPct === null ? (
                                  <span className="px-2 py-0.5 rounded bg-slate-800 text-slate-400 font-bold">
                                    NO DATA
                                  </span>
                                ) : actPct >= rule.targetAchievePct ? (
                                  <span className="px-2 py-0.5 rounded bg-emerald-500/20 text-emerald-300 font-bold">
                                    ACHIEVE
                                  </span>
                                ) : (
                                  <span className="px-2 py-0.5 rounded bg-rose-500/20 text-rose-300 font-bold">
                                    NOT ACHIEVE
                                  </span>
                                )}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>

                {/* Detailed PO Lead Time Table */}
                <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                    <div>
                      <h3 className="text-sm font-extrabold text-white">
                        Detail Evaluasi Lead Time PO Approve &rarr; GR (ACHIEVE / NOT ACHIEVE)
                      </h3>
                      <p className="text-xs text-slate-400">
                        Menghitung selisih hari antara Approved Date (first time) dan Receipt Date
                      </p>
                    </div>
                    <div className="flex flex-wrap items-end gap-2">
                      <div className="w-48">
                        <MultiSelectDropdown
                          label="Status SLA"
                          options={[
                            { value: 'ACHIEVE', label: 'ACHIEVE' },
                            { value: 'NOT ACHIEVE', label: 'NOT ACHIEVE' },
                          ]}
                          selectedValues={ltStatusFilter}
                          onChange={setLtStatusFilter}
                        />
                      </div>
                      <div className="w-56">
                        <MultiSelectDropdown
                          label="Priority (P1–P11)"
                          options={PRIORITY_RULES.map((p) => ({
                            value: p.code,
                            label: `${p.label} — ${p.category} (${p.targetDays}d)`,
                          }))}
                          selectedValues={ltPrioFilter}
                          onChange={setLtPrioFilter}
                        />
                      </div>
                    </div>
                  </div>

                  <div className="overflow-x-auto border border-slate-800 rounded-xl">
                    <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                      <thead className="bg-slate-900 text-slate-300">
                        <tr>
                          <th className="py-2.5 px-3">PO Number</th>
                          <th className="py-2.5 px-3">MSR / PR</th>
                          <th className="py-2.5 px-3">Item &amp; Description</th>
                          <th className="py-2.5 px-2">Priority</th>
                          <th className="py-2.5 px-2">Dept</th>
                          <th className="py-2.5 px-2">Approved (1st Time)</th>
                          <th className="py-2.5 px-2">Receipt Date</th>
                          <th className="py-2.5 px-2 text-center">Target (Hari)</th>
                          <th className="py-2.5 px-2 text-center">Aktual (Hari)</th>
                          <th className="py-2.5 px-2 text-center">Selisih</th>
                          <th className="py-2.5 px-3 text-center">Hasil SLA</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-800">
                        {prgrMetrics
                          .filter(
                            (l) =>
                              (ltStatusFilter.length === 0 || ltStatusFilter.includes(l.slaStatus)) &&
                              (ltPrioFilter.length === 0 || ltPrioFilter.includes(l.prioRule.code))
                          )
                          .map((l) => {
                            const ach = l.slaStatus === 'ACHIEVE';
                            return (
                              <tr key={`${l.poNumber}-${l._idx}`} className="hover:bg-slate-800/60">
                                <td className="py-2.5 px-3 font-mono font-bold text-white">{l.poNumber}</td>
                                <td className="py-2.5 px-3 font-mono text-slate-300">
                                  {l.msrNumber} / {l.prNumber}
                                </td>
                                <td className="py-2.5 px-3 text-slate-200">
                                  <span className="font-mono text-sky-400 font-bold">{l.itemNumber}</span> —{' '}
                                  {l.description}
                                </td>
                                <td className="py-2.5 px-2">
                                  <span className="px-2 py-0.5 rounded bg-slate-800 font-bold text-amber-300">
                                    P{l.prioRule.code}
                                  </span>
                                </td>
                                <td className="py-2.5 px-2 font-bold">{l.dept}</td>
                                <td className="py-2.5 px-2 font-mono text-slate-300">
                                  {formatDisplayDate(l.approvedDateFirst || l.approvedDate)}
                                </td>
                                <td className="py-2.5 px-2 font-mono text-slate-300">
                                  {formatDisplayDate(l.refReceiptDate)}{' '}
                                  {!l.hasReceipt && (
                                    <span className="text-[10px] text-amber-400">(OPEN)</span>
                                  )}
                                </td>
                                <td className="py-2.5 px-2 text-center font-mono font-bold">{l.targetDays}</td>
                                <td
                                  className={`py-2.5 px-2 text-center font-mono font-black ${
                                    ach ? 'text-emerald-400' : 'text-rose-400'
                                  }`}
                                >
                                  {l.actualLeadDays}
                                </td>
                                <td
                                  className={`py-2.5 px-2 text-center font-mono ${
                                    l.varianceDays <= 0 ? 'text-emerald-400' : 'text-rose-400'
                                  }`}
                                >
                                  {l.varianceDays > 0 ? `+${l.varianceDays}` : l.varianceDays}d
                                </td>
                                <td className="py-2.5 px-3 text-center">
                                  <span
                                    className={`px-2.5 py-0.5 rounded-full font-extrabold text-[11px] ${
                                      ach
                                        ? 'bg-emerald-500/20 text-emerald-300 border border-emerald-500/40'
                                        : 'bg-rose-500/20 text-rose-300 border border-rose-500/40'
                                    }`}
                                  >
                                    {l.slaStatus}
                                  </span>
                                </td>
                              </tr>
                            );
                          })}
                      </tbody>
                    </table>
                  </div>
                </div>
              </section>
            )}

            {/* TAB 3: ON ORDER / PO OPEN */}
            {activeTab === 'tab-po-open' && (
              <section className="space-y-6">
                <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
                  <div className="bg-[#111827] border border-sky-800/70 rounded-2xl p-4">
                    <div className="text-[11px] font-bold uppercase text-sky-400">
                      Jumlah PO Berstatus OPEN
                    </div>
                    <div className="text-2xl sm:text-3xl font-black text-white mt-1 tabular-nums">
                      {uniqueOpenPOCount} PO
                    </div>
                    <div className="text-xs text-slate-400 mt-1">
                      Unique PO &bull; <strong className="text-sky-300">{openLines.length} Line</strong> OPEN (Real Qty Open &gt; 0)
                    </div>
                  </div>
                  <div className="bg-[#111827] border border-yellow-600/60 rounded-2xl p-4">
                    <div className="text-[11px] font-bold uppercase text-yellow-400">
                      Total Real Qty Open
                    </div>
                    <div className="text-2xl sm:text-3xl font-black text-yellow-400 mt-1 tabular-nums">
                      {realQtyOpenTotal.toLocaleString('id-ID')} Unit
                    </div>
                    <div className="text-xs text-slate-400 mt-1">
                      Hanya PO Status OPEN (Qty PO - Cancel - Received)
                    </div>
                  </div>
                  <div className="bg-[#111827] border border-slate-800 rounded-2xl p-4">
                    <div className="text-[11px] font-bold uppercase text-emerald-400">
                      Total Value PO Open
                    </div>
                    <div className="text-2xl font-black text-emerald-400 mt-1 tabular-nums">
                      {formatCompactIDR(openLines.reduce((s, l) => s + l.openValue, 0))}
                    </div>
                    <div className="text-xs text-slate-400 mt-1">Real Qty Open &times; Unit Cost</div>
                  </div>
                  <div className="bg-[#111827] border border-rose-800/70 rounded-2xl p-4">
                    <div className="text-[11px] font-bold uppercase text-rose-400">
                      PO Open Melewati Target (Overdue)
                    </div>
                    <div className="text-2xl font-black text-rose-400 mt-1 tabular-nums">
                      {openLines.filter((l) => l.slaStatus === 'NOT ACHIEVE').length} Line
                    </div>
                    <div className="text-xs text-slate-400 mt-1">Umur PO melebihi Target Priority</div>
                  </div>
                </div>

                <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 space-y-4">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                    <div>
                      <h3 className="text-sm font-extrabold text-white">
                        Monitoring On Order / PO Open &amp; Real Qty Open
                      </h3>
                      <p className="text-xs text-slate-400">
                        Sisa kuantitas PO aktif yang belum diterima di gudang Site GAG.
                      </p>
                    </div>
                    <div className="flex flex-wrap items-end gap-2">
                      <input
                        type="text"
                        value={poOpenSearch}
                        onChange={(e) => setPoOpenSearch(e.target.value)}
                        placeholder="Cari PO, MSR, PR, Item..."
                        className="min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs text-white w-60"
                      />
                      <div className="w-48">
                        <MultiSelectDropdown
                          label="Departemen"
                          options={[
                            { value: 'MNTC', label: 'MNTC' },
                            { value: 'MTNC', label: 'MTNC' },
                            { value: 'PROD', label: 'PROD' },
                            { value: 'LGTC', label: 'LGTC' },
                            { value: 'SCM', label: 'SCM' },
                            { value: 'CRCD', label: 'CRCD' },
                          ]}
                          selectedValues={poOpenDept}
                          onChange={setPoOpenDept}
                        />
                      </div>
                    </div>
                  </div>

                  <div className="overflow-x-auto border border-slate-800 rounded-xl">
                    <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                      <thead className="bg-slate-900 text-slate-300">
                        <tr>
                          <th className="py-2.5 px-3">PO Number</th>
                          <th className="py-2.5 px-3">MSR / PR</th>
                          <th className="py-2.5 px-3">Item Number</th>
                          <th className="py-2.5 px-3">Description</th>
                          <th className="py-2.5 px-2">Prio</th>
                          <th className="py-2.5 px-2">Dept</th>
                          <th className="py-2.5 px-2 text-right">Qty PO</th>
                          <th className="py-2.5 px-2 text-right">Received</th>
                          <th className="py-2.5 px-2 text-right text-yellow-400">Real Qty Open</th>
                          <th className="py-2.5 px-3 text-right">Open Value</th>
                          <th className="py-2.5 px-2 text-center">Aging / Target</th>
                          {!isViewer && <th className="py-2.5 px-3 text-center">Aksi</th>}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-800">
                        {openLines
                          .filter((l) => {
                            if (poOpenDept.length > 0 && !poOpenDept.includes(l.dept)) return false;
                            const q = poOpenSearch.trim().toUpperCase();
                            if (!q) return true;
                            return (
                              l.poNumber.toUpperCase().includes(q) ||
                              l.msrNumber.toUpperCase().includes(q) ||
                              l.prNumber.toUpperCase().includes(q) ||
                              l.itemNumber.toUpperCase().includes(q) ||
                              l.description.toUpperCase().includes(q)
                            );
                          })
                          .map((l) => {
                            const overdue = l.slaStatus === 'NOT ACHIEVE';
                            return (
                              <tr key={`${l.poNumber}-${l._idx}`} className="hover:bg-slate-800/60">
                                <td className="py-2.5 px-3 font-mono font-bold text-white">{l.poNumber}</td>
                                <td className="py-2.5 px-3 font-mono text-slate-300">
                                  {l.msrNumber} / <span className="text-yellow-400">{l.prNumber}</span>
                                </td>
                                <td className="py-2.5 px-3 font-mono font-bold text-sky-400">{l.itemNumber}</td>
                                <td className="py-2.5 px-3 text-slate-200">{l.description}</td>
                                <td className="py-2.5 px-2">
                                  <span className="px-2 py-0.5 rounded bg-slate-800 font-bold text-amber-300">
                                    P{l.prioRule.code}
                                  </span>
                                </td>
                                <td className="py-2.5 px-2 font-bold">{l.dept}</td>
                                <td className="py-2.5 px-2 text-right font-mono tabular-nums">{l.qtyPo}</td>
                                <td className="py-2.5 px-2 text-right font-mono text-emerald-400 tabular-nums">
                                  {l.receivedQty}
                                </td>
                                <td className="py-2.5 px-2 text-right font-mono font-black text-yellow-400 tabular-nums">
                                  {l.realQtyOpen}
                                </td>
                                <td className="py-2.5 px-3 text-right font-mono tabular-nums">
                                  {formatIDR(l.openValue)}
                                </td>
                                <td className="py-2.5 px-2 text-center font-mono">
                                  <span
                                    className={`px-2 py-0.5 rounded font-bold ${
                                      overdue
                                        ? 'bg-rose-500/20 text-rose-300'
                                        : 'bg-emerald-500/20 text-emerald-300'
                                    }`}
                                  >
                                    {l.actualLeadDays}d / {l.targetDays}d
                                  </span>
                                </td>
                                {!isViewer && (
                                  <td className="py-2.5 px-3 text-center">
                                    <div className="inline-flex gap-1.5">
                                      <button
                                        type="button"
                                        onClick={() => {
                                          setGrPrefill({
                                            po: l.poNumber,
                                            msr: l.msrNumber,
                                            item: l.itemNumber,
                                            qty: l.realQtyOpen,
                                          });
                                          switchTab('tab-gr');
                                        }}
                                        className="min-h-[34px] px-2.5 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white font-bold text-[11px]"
                                      >
                                        Terima (GR)
                                      </button>
                                      <button
                                        type="button"
                                        onClick={() => openEditRecordModal('PRGR', l._idx)}
                                        className="min-h-[34px] px-2.5 py-1 rounded-lg bg-yellow-400/20 hover:bg-yellow-400 text-yellow-300 hover:text-slate-950 font-bold text-[11px]"
                                      >
                                        Edit
                                      </button>
                                    </div>
                                  </td>
                                )}
                              </tr>
                            );
                          })}
                      </tbody>
                    </table>
                  </div>
                </div>
              </section>
            )}

            {/* TAB 4: GOODS ISSUED (GI) */}
            {activeTab === 'tab-gi' && (
              <GoodsIssuedTab
                appState={appState}
                currentUser={currentUser}
                isOnlineReady={isOnlineWriteReady}
                offlineReason={offlineReason}
                isSubmitting={writeBusy}
                onConnectCloud={handleGoogleSignIn}
                onSubmitGI={handleSubmitGI}
                onOpenEdit={(id) => openEditRecordModal('GI', id)}
                onRequestVoid={(id) => requestVoid('GI', id)}
                onOpenAddPic={() => setAddPicModal(true)}
                showToast={showToast}
              />
            )}

            {/* TAB 5: GOODS RECEIVE (GR) */}
            {activeTab === 'tab-gr' && (
              <GoodsReceiveTab
                appState={appState}
                currentUser={currentUser}
                isOnlineReady={isOnlineWriteReady}
                offlineReason={offlineReason}
                isSubmitting={writeBusy}
                onConnectCloud={handleGoogleSignIn}
                prefillData={grPrefill}
                onClearPrefill={() => setGrPrefill(null)}
                onSubmitGR={handleSubmitGR}
                onOpenEdit={(id) => openEditRecordModal('GR', id)}
                onRequestVoid={(id) => requestVoid('GR', id)}
                showToast={showToast}
              />
            )}

            {/* TAB 6: TANDA TERIMA BARANG MANUAL & PRINT */}
            {activeTab === 'tab-tanda-terima' && (
              <TandaTerimaTab
                appState={appState}
                currentUser={currentUser}
                isOnlineReady={isOnlineWriteReady}
                offlineReason={offlineReason}
                isSubmitting={writeBusy}
                onConnectCloud={handleGoogleSignIn}
                onSaveReceipt={handleSaveTandaTerima}
                onVoidReceipt={(id) => requestVoid('TTB', id)}
                onPrintReceipt={(rec) => setPrintTTBRecord(rec)}
                onUpdateReceiptGiMsr={handleUpdateReceiptGiMsr}
                showToast={showToast}
              />
            )}

            {/* TAB 7: STOK SOH, PR-GR, EQUIPMENT & EMPLOYEE MASTER */}
            {activeTab === 'tab-monitoring' && (
              <MonitoringAndMasterTab
                appState={appState}
                currentUser={currentUser}
                isOnlineReady={isOnlineWriteReady}
                offlineReason={offlineReason}
                isSubmitting={writeBusy}
                onConnectCloud={handleGoogleSignIn}
                onOpenAddItem={() => setAddItemModal(true)}
                onOpenEditItem={(idx) => openEditRecordModal('ITEM', idx)}
                onSaveStartStock={handleSaveStartStock}
                onAddEquipment={async (eq: Equipment) =>
                  runOnlineWrite(async () => {
                    const nextEquip = [eq, ...appStateRef.current.masterEquip];
                    const meta = buildModuleMeta(eq.unitNo || eq.code, nextEquip.length, 'CREATE');
                    const nextStateSnapshot: AppState = {
                      ...appStateRef.current,
                      masterEquip: nextEquip,
                      moduleUpdates: { ...(appStateRef.current.moduleUpdates || {}), equipment: meta },
                    };
                    await syncDatasetsAndMeta(nextStateSnapshot, { equip: true }, firebaseUser!.uid);
                    updateStateWithAudit(
                      (s) => ({ ...s, masterEquip: nextEquip }),
                      'ADD_EQUIPMENT',
                      eq.code,
                      `Tambah Equipment baru: ${eq.unitNo} (${eq.model})`,
                      undefined,
                      { key: 'equipment', meta }
                    );
                    showToast(`Equipment ${eq.unitNo} berhasil ditambahkan & tersinkron Cloud!`, 'success');
                  })
                }
                onUpdateEquipment={async (idx: number, eq: Equipment) =>
                  runOnlineWrite(async () => {
                    const nextEquip = appStateRef.current.masterEquip.map((x, i) => (i === idx ? eq : x));
                    const meta = buildModuleMeta(eq.unitNo || eq.code, nextEquip.length, 'EDIT');
                    const nextStateSnapshot: AppState = {
                      ...appStateRef.current,
                      masterEquip: nextEquip,
                      moduleUpdates: { ...(appStateRef.current.moduleUpdates || {}), equipment: meta },
                    };
                    await syncDatasetsAndMeta(nextStateSnapshot, { equip: true }, firebaseUser!.uid);
                    updateStateWithAudit(
                      (s) => ({ ...s, masterEquip: nextEquip }),
                      'EDIT_EQUIPMENT',
                      eq.code,
                      `Update Equipment ${eq.unitNo}`,
                      undefined,
                      { key: 'equipment', meta }
                    );
                    showToast(`Equipment ${eq.unitNo} berhasil diperbarui di Cloud!`, 'success');
                  })
                }
                onAddEmployee={async (emp: Employee) =>
                  runOnlineWrite(async () => {
                    const nextEmps = [emp, ...appStateRef.current.masterEmployees];
                    const meta = buildModuleMeta(`${emp.name} (${emp.smaId})`, nextEmps.length, 'CREATE');
                    const nextStateSnapshot: AppState = {
                      ...appStateRef.current,
                      masterEmployees: nextEmps,
                      moduleUpdates: { ...(appStateRef.current.moduleUpdates || {}), employee: meta },
                    };
                    await syncDatasetsAndMeta(nextStateSnapshot, { employees: true }, firebaseUser!.uid);
                    updateStateWithAudit(
                      (s) => ({ ...s, masterEmployees: nextEmps }),
                      'ADD_EMPLOYEE',
                      emp.smaId,
                      `Tambah Karyawan baru: ${emp.name} (${emp.dept})`,
                      undefined,
                      { key: 'employee', meta }
                    );
                    showToast(`Karyawan ${emp.name} berhasil ditambahkan & tersinkron Cloud!`, 'success');
                  })
                }
                onUpdateEmployee={async (idx: number, emp: Employee) =>
                  runOnlineWrite(async () => {
                    const nextEmps = appStateRef.current.masterEmployees.map((x, i) =>
                      i === idx ? emp : x
                    );
                    const meta = buildModuleMeta(`${emp.name} (${emp.smaId})`, nextEmps.length, 'EDIT');
                    const nextStateSnapshot: AppState = {
                      ...appStateRef.current,
                      masterEmployees: nextEmps,
                      moduleUpdates: { ...(appStateRef.current.moduleUpdates || {}), employee: meta },
                    };
                    await syncDatasetsAndMeta(nextStateSnapshot, { employees: true }, firebaseUser!.uid);
                    updateStateWithAudit(
                      (s) => ({ ...s, masterEmployees: nextEmps }),
                      'EDIT_EMPLOYEE',
                      emp.smaId,
                      `Update Karyawan ${emp.name}`,
                      undefined,
                      { key: 'employee', meta }
                    );
                    showToast(`Karyawan ${emp.name} berhasil diperbarui di Cloud!`, 'success');
                  })
                }
                onOpenEditPRGR={(idx) => openEditRecordModal('PRGR', idx)}
                onImportDataset={(file, dataset) => handleExcelImport(file, dataset)}
                onUpdateSyncDate={handleUpdateSyncDate}
                showToast={showToast}
              />
            )}

            {activeTab === 'tab-backlog' && (
              <BacklogReportTab appState={appState} showToast={showToast} />
            )}

            {activeTab === 'tab-reports' && (
              <ReportsTab appState={appState} currentUser={currentUser} showToast={showToast} />
            )}

            {/* TAB 8: FORM IMPORT / EXPORT EXCEL */}
            {activeTab === 'tab-import' && (
              <section className="space-y-6">
                <FormIntegrityBanner
                  moduleTitle="Import / Export Excel"
                  isOnlineReady={isOnlineWriteReady}
                  offlineReason={offlineReason}
                  lastUpdate={
                    appState.moduleUpdates?.soh ||
                    appState.moduleUpdates?.prgr ||
                    appState.moduleUpdates?.itemMaster
                  }
                  totalCount={appState.masterParts.length}
                  countLabel="Total SKU Master"
                  onConnectCloud={handleGoogleSignIn}
                />
                <div className="bg-[#111827] border border-slate-800 rounded-2xl p-5 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
                  <div>
                    <h2 className="text-base font-extrabold text-white">
                      Form Khusus Import &amp; Export Excel (.xlsx) per Dataset
                    </h2>
                    <p className="text-xs text-slate-400 mt-0.5">
                      Upload <strong className="text-yellow-300">SOH</strong> otomatis mengganti daftar SKU aktif (SKU tidak diupload menjadi <strong className="text-rose-300">Non-Active &amp; tidak terbaca</strong>) dan mereset stok Oracle &amp; PR-GR agar tidak tertumpuk dengan periode sebelumnya.
                    </p>
                  </div>
                  <div className="flex flex-wrap items-center gap-2 shrink-0">
                    {!isViewer && (
                      <div className="flex items-center gap-2 bg-[#0b1120] border border-slate-700 rounded-xl px-3 py-1.5">
                        <span className="text-[11px] font-bold text-slate-400 whitespace-nowrap">
                          Tanggal Update:
                        </span>
                        <input
                          type="date"
                          disabled={!isOnlineWriteReady || writeBusy}
                          value={syncDateDraft}
                          onChange={(e) => setSyncDateDraft(e.target.value)}
                          className="bg-transparent text-xs font-mono font-bold text-yellow-300 focus:outline-none disabled:opacity-50"
                        />
                        <button
                          type="button"
                          disabled={!isOnlineWriteReady || writeBusy}
                          onClick={() => handleUpdateSyncDate(syncDateDraft)}
                          className="min-h-[32px] px-3 py-1 rounded-lg bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 font-extrabold text-[11px] whitespace-nowrap"
                        >
                          Update Tanggal
                        </button>
                      </div>
                    )}
                    <button
                      type="button"
                      onClick={() => {
                        exportFullWorkbook(appState);
                        showToast('Full Workbook (.xlsx) berhasil diunduh!', 'success');
                      }}
                      className="min-h-[44px] px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-xs shadow-lg shrink-0"
                    >
                      Export Full Workbook 2026 (.xlsx)
                    </button>
                  </div>
                </div>

                {/* ANALISA & PENYAMAKAN STRUKTUR EXCEL ASLI */}
                <div className="bg-[#111827] border border-cyan-700/60 rounded-2xl p-5 space-y-4">
                  <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
                    <div>
                      <div className="text-[11px] font-extrabold uppercase tracking-wider text-cyan-300">
                        Bantu Samakan Format Import &amp; Export Excel
                      </div>
                      <h3 className="text-sm font-extrabold text-white mt-0.5">
                        Lampirkan / Analisa File Excel (.xlsx / .xls / .csv) Anda di Sini
                      </h3>
                      <p className="text-xs text-slate-400 mt-0.5">
                        Karena file <code className="text-cyan-300">.xlsx</code> tidak bisa di-upload langsung di chat, pilih file Excel Anda di sini, klik <strong className="text-cyan-300">Analisa File Excel</strong>, lalu klik <strong className="text-yellow-300">Salin Semua Struktur Kolom</strong> &amp; <strong className="text-white">Paste (Ctrl+V)</strong> ke chat.
                      </p>
                    </div>
                    <div className="flex flex-wrap items-center gap-2 shrink-0">
                      <input
                        key={inspectInputKey}
                        type="file"
                        accept=".xlsx,.xls,.csv"
                        onChange={(e) => setPendingInspectFile(e.target.files?.[0] || null)}
                        className="block w-full sm:w-auto max-w-xs text-xs text-slate-300 file:mr-2.5 file:py-2 file:px-3 file:rounded-xl file:border-0 file:text-xs file:font-extrabold file:bg-slate-800 file:text-slate-100 hover:file:bg-slate-700 cursor-pointer"
                      />
                      <button
                        type="button"
                        disabled={!pendingInspectFile}
                        onClick={() => {
                          if (pendingInspectFile) handleInspectExcelFile(pendingInspectFile);
                        }}
                        className="min-h-[40px] px-4 py-2 rounded-xl bg-cyan-600 hover:bg-cyan-500 disabled:opacity-45 disabled:cursor-not-allowed text-white font-extrabold text-xs transition shrink-0"
                      >
                        Analisa File Excel
                      </button>
                      {pendingInspectFile && (
                        <button
                          type="button"
                          onClick={() => {
                            setPendingInspectFile(null);
                            setInspectInputKey((k) => k + 1);
                          }}
                          className="min-h-[40px] px-3 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-300 font-bold text-xs"
                        >
                          Batal
                        </button>
                      )}
                    </div>
                  </div>

                  {excelInspection && (
                    <div className="pt-3 border-t border-slate-800 space-y-3">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div className="text-xs font-bold text-slate-200">
                          File: <span className="text-yellow-300">{excelInspection.fileName}</span>{' '}
                          <span className="text-slate-400">({excelInspection.sheets.length} sheet ditemukan)</span>
                        </div>
                        <button
                          type="button"
                          onClick={() => {
                            const summary = [
                              `FILE EXCEL: ${excelInspection.fileName}`,
                              ...excelInspection.sheets.map((s) => {
                                const samplePairs = s.headers
                                  .map((h) => `${h}: "${s.sampleRow[h] || '-'}"`)
                                  .join(' | ');
                                return [
                                  `\n### Sheet "${s.sheetName}" (${s.rowCount} baris, Header baris ${s.headerRowIndex})`,
                                  `Kolom: ${s.headers.join(' | ')}`,
                                  `Contoh Baris 1: ${samplePairs}`,
                                ].join('\n');
                              }),
                            ].join('\n');
                            navigator.clipboard?.writeText(summary);
                            showToast('Struktur semua sheet, header, & contoh baris berhasil disalin! Silakan Paste (Ctrl+V) di chat.', 'success');
                          }}
                          className="min-h-[36px] px-3 py-1.5 rounded-xl bg-cyan-600/20 hover:bg-cyan-600/35 border border-cyan-500/50 text-xs font-extrabold text-cyan-300"
                        >
                          Salin Semua Struktur Kolom (Untuk Paste ke Chat)
                        </button>
                      </div>

                      <div className="flex flex-wrap gap-1.5">
                        {excelInspection.sheets.map((sh) => (
                          <button
                            key={sh.sheetName}
                            type="button"
                            onClick={() => setInspectTargetSheet(sh.sheetName)}
                            className={`px-3 py-1.5 rounded-lg text-xs font-bold transition ${
                              inspectTargetSheet === sh.sheetName
                                ? 'bg-yellow-400 text-slate-950'
                                : 'bg-slate-800 text-slate-300 hover:bg-slate-700'
                            }`}
                          >
                            {sh.sheetName} ({sh.rowCount})
                          </button>
                        ))}
                      </div>

                      {(() => {
                        const activeSheet =
                          excelInspection.sheets.find((s) => s.sheetName === inspectTargetSheet) ||
                          excelInspection.sheets[0];
                        if (!activeSheet) return null;
                        return (
                          <div className="bg-[#0b1120] border border-slate-800 rounded-xl p-4 space-y-3">
                            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                              <span className="font-bold text-white">
                                Sheet: {activeSheet.sheetName} &bull; Header di baris ke-{activeSheet.headerRowIndex} &bull; {activeSheet.rowCount} baris data
                              </span>
                            </div>
                            <div className="overflow-x-auto">
                              <table className="w-full text-left text-xs border-collapse">
                                <thead>
                                  <tr className="border-b border-slate-800 text-slate-400">
                                    <th className="py-1.5 pr-4 font-bold">Nama Kolom Excel</th>
                                    <th className="py-1.5 font-bold">Contoh Data Baris Pertama</th>
                                  </tr>
                                </thead>
                                <tbody>
                                  {activeSheet.headers.map((h) => (
                                    <tr key={h} className="border-b border-slate-800/60">
                                      <td className="py-1.5 pr-4 font-mono text-yellow-300 font-semibold">{h}</td>
                                      <td className="py-1.5 text-slate-300">
                                        {activeSheet.sampleRow[h] || <span className="text-slate-600">-</span>}
                                      </td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>

                            {!isViewer && inspectFileObj && (
                              <div className="pt-2 border-t border-slate-800 flex flex-wrap items-center gap-2">
                                <span className="text-xs font-bold text-slate-300">
                                  Impor sheet ini ke dataset:
                                </span>
                                <select
                                  value={inspectImportType}
                                  onChange={(e) => setInspectImportType(e.target.value as ImportDatasetType)}
                                  className="min-h-[38px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-xs font-bold text-white"
                                >
                                  <option value="SOH">SOH SYSTEM (Oracle 23 Kolom)</option>
                                  <option value="PRGR">PR-GR (PO Open &amp; SLA 53 Kolom)</option>
                                  <option value="ITEM_MASTER">ITEM MASTER (Oracle 21 Kolom)</option>
                                  <option value="START_STOCK">STOCK AWAL TAHUN (START QTY)</option>
                                  <option value="GR">GOOD RECEIVE (GR)</option>
                                  <option value="GI">GOOD ISSUED (GI)</option>
                                  <option value="EMPLOYEE">MASTER KARYAWAN</option>
                                  <option value="EQUIPMENT">MASTER EQUIPMENT</option>
                                </select>
                                <button
                                  type="button"
                                  disabled={!isOnlineWriteReady || writeBusy}
                                  onClick={() =>
                                    handleExcelImport(inspectFileObj, inspectImportType, activeSheet.sheetName)
                                  }
                                  className="min-h-[38px] px-4 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                                >
                                  Impor Sheet &quot;{activeSheet.sheetName}&quot; Sekarang
                                </button>
                              </div>
                            )}
                          </div>
                        );
                      })()}
                    </div>
                  )}
                </div>

                <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                  {/* Form 1: SOH SYSTEM */}
                  <div className="bg-[#111827] border border-blue-800/60 rounded-2xl p-5 space-y-4">
                    <div>
                      <span className="px-2.5 py-0.5 rounded bg-blue-500/20 text-blue-300 text-[10px] font-extrabold uppercase">
                        FORM 1 &bull; SOH SYSTEM (ORACLE)
                      </span>
                      <h3 className="text-sm font-extrabold text-white mt-1">
                        Import / Export Tabel SOH SYSTEM
                      </h3>
                      <p className="text-xs text-slate-400 mt-0.5">
                        Format 23 kolom Oracle: <code className="text-slate-200">Organization, Item Number, Description, Long Description, Inventory Item, Active, ..., SoH, UoM, Locator, Subinventory, Unit Value, Total Value, Valuation Unit</code>.
                      </p>
                      <div className="mt-2 text-[11px] text-slate-400 font-mono">
                        Last Update: <span className="text-yellow-300 font-bold">{appState.moduleUpdates?.soh?.at || appState.sohSyncDate}</span> &bull; {appState.moduleUpdates?.soh?.by || '-'}
                      </div>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          downloadDatasetTemplate('SOH', appState);
                          showToast('Template Data Table SOH SYSTEM diunduh.', 'success');
                        }}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-xs font-bold text-slate-200 border border-slate-700"
                      >
                        Template SOH (Data Table)
                      </button>
                      <button
                        type="button"
                        onClick={() => exportSpecificDataset('SOH', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-blue-700 hover:bg-blue-600 text-xs font-bold text-white"
                      >
                        Export SOH (.xlsx)
                      </button>
                    </div>
                    {!isViewer && (
                      <div className="pt-3 border-t border-slate-800 space-y-2.5">
                        <label className="flex items-center gap-2 text-[11px] font-bold text-slate-300 cursor-pointer select-none">
                          <input
                            type="checkbox"
                            checked={syncSohStartWithOracle}
                            onChange={(e) => setSyncSohStartWithOracle(e.target.checked)}
                            className="w-4 h-4 rounded accent-yellow-400"
                          />
                          <span>
                            Sekaligus timpa kolom <strong className="text-yellow-300">Start Qty</strong> ke nilai SOH Oracle
                            (nonaktifkan agar Stock Awal Tahun tidak berubah)
                          </span>
                        </label>
                        <label className="block text-[11px] font-bold text-slate-300">
                          Pilih File SOH SYSTEM (.xlsx / .csv) lalu klik Upload:
                        </label>
                        <input
                          key={importInputKeys.SOH || 0}
                          type="file"
                          disabled={!isOnlineWriteReady || writeBusy}
                          accept=".xlsx,.xls,.csv"
                          onChange={(e) => stageImportFile('SOH', e.target.files?.[0] || null)}
                          className="block w-full text-xs text-slate-300 file:mr-3 file:py-2 file:px-3.5 file:rounded-xl file:border-0 file:text-xs file:font-extrabold file:bg-slate-800 file:text-slate-100 hover:file:bg-slate-700 cursor-pointer disabled:opacity-45"
                        />
                        <div className="flex flex-wrap items-center gap-2">
                          <button
                            type="button"
                            disabled={!pendingImportFiles.SOH || !isOnlineWriteReady || writeBusy}
                            onClick={() => submitStagedImport('SOH')}
                            className="min-h-[40px] px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold transition"
                          >
                            {!isOnlineWriteReady ? 'Upload Terkunci (Offline)' : 'Upload & Proses SOH'}
                          </button>
                          {pendingImportFiles.SOH && (
                            <button
                              type="button"
                              onClick={() => clearStagedImportFile('SOH')}
                              className="min-h-[40px] px-3 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-300 text-xs font-bold"
                            >
                              Batal
                            </button>
                          )}
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Form 2: PR-GR */}
                  <div className="bg-[#111827] border border-amber-700/60 rounded-2xl p-5 space-y-4">
                    <div>
                      <span className="px-2.5 py-0.5 rounded bg-amber-500/20 text-amber-300 text-[10px] font-extrabold uppercase">
                        FORM 2 &bull; PROCUREMENT PR-GR
                      </span>
                      <h3 className="text-sm font-extrabold text-white mt-1">
                        Import / Export Tabel PR-GR
                      </h3>
                      <p className="text-xs text-slate-400 mt-0.5">
                        Format 53 kolom Oracle: <code className="text-slate-200">Bu Name, PR Number, MSR Number, Part Number, PO Number, Outstanding Qty, Received Qty, ... Total Days</code>.
                      </p>
                      <div className="mt-2 text-[11px] text-slate-400 font-mono">
                        Last Update: <span className="text-yellow-300 font-bold">{appState.moduleUpdates?.prgr?.at || appState.prgrSyncDate}</span> &bull; {appState.moduleUpdates?.prgr?.by || '-'}
                      </div>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          downloadDatasetTemplate('PRGR', appState);
                          showToast('Template Data Table PR-GR diunduh.', 'success');
                        }}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-xs font-bold text-slate-200 border border-slate-700"
                      >
                        Template PR-GR (Data Table)
                      </button>
                      <button
                        type="button"
                        onClick={() => exportSpecificDataset('PRGR', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-amber-600 hover:bg-amber-500 text-white text-xs font-bold"
                      >
                        Export PR-GR (.xlsx)
                      </button>
                    </div>
                    {!isViewer && (
                      <div className="pt-3 border-t border-slate-800 space-y-2.5">
                        <label className="block text-[11px] font-bold text-slate-300">
                          Pilih File PR-GR (.xlsx / .csv) lalu klik Upload:
                        </label>
                        <input
                          key={importInputKeys.PRGR || 0}
                          type="file"
                          disabled={!isOnlineWriteReady || writeBusy}
                          accept=".xlsx,.xls,.csv"
                          onChange={(e) => stageImportFile('PRGR', e.target.files?.[0] || null)}
                          className="block w-full text-xs text-slate-300 file:mr-3 file:py-2 file:px-3.5 file:rounded-xl file:border-0 file:text-xs file:font-extrabold file:bg-slate-800 file:text-slate-100 hover:file:bg-slate-700 cursor-pointer disabled:opacity-45"
                        />
                        <div className="flex flex-wrap items-center gap-2">
                          <button
                            type="button"
                            disabled={!pendingImportFiles.PRGR || !isOnlineWriteReady || writeBusy}
                            onClick={() => submitStagedImport('PRGR')}
                            className="min-h-[40px] px-4 py-2 rounded-xl bg-amber-500 hover:bg-amber-400 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 text-xs font-extrabold transition"
                          >
                            {!isOnlineWriteReady ? 'Upload Terkunci (Offline)' : 'Upload & Proses PR-GR'}
                          </button>
                          {pendingImportFiles.PRGR && (
                            <button
                              type="button"
                              onClick={() => clearStagedImportFile('PRGR')}
                              className="min-h-[40px] px-3 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-300 text-xs font-bold"
                            >
                              Batal
                            </button>
                          )}
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Form 3: ITEM MASTER */}
                  <div className="bg-[#111827] border border-yellow-600/60 rounded-2xl p-5 space-y-4">
                    <div>
                      <span className="px-2.5 py-0.5 rounded bg-yellow-400/20 text-yellow-300 text-[10px] font-extrabold uppercase">
                        FORM 3 &bull; ITEM MASTER (ORACLE)
                      </span>
                      <h3 className="text-sm font-extrabold text-white mt-1">
                        Import / Export Item Master
                      </h3>
                      <p className="text-xs text-slate-400 mt-0.5">
                        Format 25 kolom Oracle: <code className="text-yellow-400">Item ID, Organization ID, CONS PN, Item Number, Description, Material Category, ... Revision Control Code</code>.
                      </p>
                      <div className="mt-2 text-[11px] text-slate-400 font-mono">
                        Last Update: <span className="text-yellow-300 font-bold">{appState.moduleUpdates?.itemMaster?.at || appState.sohSyncDate}</span> &bull; {appState.moduleUpdates?.itemMaster?.by || '-'}
                      </div>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          downloadDatasetTemplate('ITEM_MASTER', appState);
                          showToast('Template Data Table Item Master diunduh.', 'success');
                        }}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-xs font-bold text-slate-200 border border-slate-700"
                      >
                        Template Item Master (Data Table)
                      </button>
                      <button
                        type="button"
                        onClick={() => exportSpecificDataset('ITEM_MASTER', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-yellow-400 hover:bg-yellow-300 text-slate-950 text-xs font-extrabold"
                      >
                        Export Item Master (.xlsx)
                      </button>
                    </div>
                    {!isViewer && (
                      <div className="pt-3 border-t border-slate-800 space-y-2.5">
                        <label className="block text-[11px] font-bold text-slate-300">
                          Pilih File Item Master (.xlsx / .csv) lalu klik Upload:
                        </label>
                        <input
                          key={importInputKeys.ITEM_MASTER || 0}
                          type="file"
                          disabled={!isOnlineWriteReady || writeBusy}
                          accept=".xlsx,.xls,.csv"
                          onChange={(e) => stageImportFile('ITEM_MASTER', e.target.files?.[0] || null)}
                          className="block w-full text-xs text-slate-300 file:mr-3 file:py-2 file:px-3.5 file:rounded-xl file:border-0 file:text-xs file:font-extrabold file:bg-slate-800 file:text-slate-100 hover:file:bg-slate-700 cursor-pointer disabled:opacity-45"
                        />
                        <div className="flex flex-wrap items-center gap-2">
                          <button
                            type="button"
                            disabled={!pendingImportFiles.ITEM_MASTER || !isOnlineWriteReady || writeBusy}
                            onClick={() => submitStagedImport('ITEM_MASTER')}
                            className="min-h-[40px] px-4 py-2 rounded-xl bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 text-xs font-extrabold transition"
                          >
                            {!isOnlineWriteReady ? 'Upload Terkunci (Offline)' : 'Upload & Proses Item Master'}
                          </button>
                          {pendingImportFiles.ITEM_MASTER && (
                            <button
                              type="button"
                              onClick={() => clearStagedImportFile('ITEM_MASTER')}
                              className="min-h-[40px] px-3 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-300 text-xs font-bold"
                            >
                              Batal
                            </button>
                          )}
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Form 4: KARYAWAN, EQUIPMENT & LOG GR/GI */}
                  <div className="bg-[#111827] border border-emerald-700/60 rounded-2xl p-5 space-y-4">
                    <div>
                      <span className="px-2.5 py-0.5 rounded bg-emerald-500/20 text-emerald-300 text-[10px] font-extrabold uppercase">
                        FORM 4 &bull; KARYAWAN, EQUIPMENT &amp; LOG TRANSAKSI
                      </span>
                      <h3 className="text-sm font-extrabold text-white mt-1">
                        Import / Export Karyawan, Equipment, GR, GI &amp; Tanda Terima
                      </h3>
                      <p className="text-xs text-slate-400 mt-0.5">
                        Semua template Data Table menggunakan isi tabel aktif dan dapat langsung diimpor kembali.
                      </p>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button
                        type="button"
                        onClick={() => downloadDatasetTemplate('GR', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-xs font-bold text-slate-200 border border-slate-700"
                      >
                        Template GR
                      </button>
                      <button
                        type="button"
                        onClick={() => downloadDatasetTemplate('GI', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-xs font-bold text-slate-200 border border-slate-700"
                      >
                        Template GI
                      </button>
                      <button
                        type="button"
                        onClick={() => downloadDatasetTemplate('EMPLOYEE', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-xs font-bold text-slate-200 border border-slate-700"
                      >
                        Template Karyawan
                      </button>
                      <button
                        type="button"
                        onClick={() => downloadDatasetTemplate('EQUIPMENT', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-xs font-bold text-slate-200 border border-slate-700"
                      >
                        Template Equipment
                      </button>
                      <button
                        type="button"
                        onClick={() => exportSpecificDataset('GR_GI', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold"
                      >
                        Export GR &amp; GI (.xlsx)
                      </button>
                      <button
                        type="button"
                        onClick={() => exportSpecificDataset('TANDA_TERIMA', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-sky-600 hover:bg-sky-500 text-white text-xs font-bold"
                      >
                        Export Tanda Terima
                      </button>
                    </div>
                    {!isViewer && (
                      <div className="pt-3 border-t border-slate-800 grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                        <div className="space-y-2 bg-[#0b1120] border border-slate-800 rounded-xl p-3">
                          <label className="block text-[11px] font-bold text-slate-300">
                            File Log GR (.xlsx):
                          </label>
                          <div className="text-[10px] text-slate-500 font-mono">
                            Last Update: {appState.moduleUpdates?.gr?.at || '-'}
                          </div>
                          <input
                            key={importInputKeys.GR || 0}
                            type="file"
                            disabled={!isOnlineWriteReady || writeBusy}
                            accept=".xlsx,.xls,.csv"
                            onChange={(e) => stageImportFile('GR', e.target.files?.[0] || null)}
                            className="block w-full text-xs text-slate-300 file:mr-2 file:py-1.5 file:px-3 file:rounded-lg file:border-0 file:text-xs file:font-extrabold file:bg-slate-800 file:text-slate-100 cursor-pointer disabled:opacity-45"
                          />
                          <div className="flex items-center gap-2">
                            <button
                              type="button"
                              disabled={!pendingImportFiles.GR || !isOnlineWriteReady || writeBusy}
                              onClick={() => submitStagedImport('GR')}
                              className="min-h-[36px] px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                            >
                              Upload GR
                            </button>
                            {pendingImportFiles.GR && (
                              <button
                                type="button"
                                onClick={() => clearStagedImportFile('GR')}
                                className="min-h-[36px] px-2.5 py-1.5 rounded-lg bg-slate-800 text-slate-300 text-xs font-bold"
                              >
                                Batal
                              </button>
                            )}
                          </div>
                        </div>

                        <div className="space-y-2 bg-[#0b1120] border border-slate-800 rounded-xl p-3">
                          <label className="block text-[11px] font-bold text-slate-300">
                            File Log GI (.xlsx):
                          </label>
                          <div className="text-[10px] text-slate-500 font-mono">
                            Last Update: {appState.moduleUpdates?.gi?.at || '-'}
                          </div>
                          <input
                            key={importInputKeys.GI || 0}
                            type="file"
                            disabled={!isOnlineWriteReady || writeBusy}
                            accept=".xlsx,.xls,.csv"
                            onChange={(e) => stageImportFile('GI', e.target.files?.[0] || null)}
                            className="block w-full text-xs text-slate-300 file:mr-2 file:py-1.5 file:px-3 file:rounded-lg file:border-0 file:text-xs file:font-extrabold file:bg-slate-800 file:text-slate-100 cursor-pointer disabled:opacity-45"
                          />
                          <div className="flex items-center gap-2">
                            <button
                              type="button"
                              disabled={!pendingImportFiles.GI || !isOnlineWriteReady || writeBusy}
                              onClick={() => submitStagedImport('GI')}
                              className="min-h-[36px] px-3 py-1.5 rounded-lg bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 text-xs font-extrabold"
                            >
                              Upload GI
                            </button>
                            {pendingImportFiles.GI && (
                              <button
                                type="button"
                                onClick={() => clearStagedImportFile('GI')}
                                className="min-h-[36px] px-2.5 py-1.5 rounded-lg bg-slate-800 text-slate-300 text-xs font-bold"
                              >
                                Batal
                              </button>
                            )}
                          </div>
                        </div>

                        <div className="space-y-2 bg-[#0b1120] border border-slate-800 rounded-xl p-3">
                          <label className="block text-[11px] font-bold text-slate-300">
                            File Karyawan (.xlsx):
                          </label>
                          <div className="text-[10px] text-slate-500 font-mono">
                            Last Update: {appState.moduleUpdates?.employee?.at || '-'}
                          </div>
                          <input
                            key={importInputKeys.EMPLOYEE || 0}
                            type="file"
                            disabled={!isOnlineWriteReady || writeBusy}
                            accept=".xlsx,.xls,.csv"
                            onChange={(e) => stageImportFile('EMPLOYEE', e.target.files?.[0] || null)}
                            className="block w-full text-xs text-slate-300 file:mr-2 file:py-1.5 file:px-3 file:rounded-lg file:border-0 file:text-xs file:font-extrabold file:bg-slate-800 file:text-slate-100 cursor-pointer disabled:opacity-45"
                          />
                          <div className="flex items-center gap-2">
                            <button
                              type="button"
                              disabled={!pendingImportFiles.EMPLOYEE || !isOnlineWriteReady || writeBusy}
                              onClick={() => submitStagedImport('EMPLOYEE')}
                              className="min-h-[36px] px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                            >
                              Upload Karyawan
                            </button>
                            {pendingImportFiles.EMPLOYEE && (
                              <button
                                type="button"
                                onClick={() => clearStagedImportFile('EMPLOYEE')}
                                className="min-h-[36px] px-2.5 py-1.5 rounded-lg bg-slate-800 text-slate-300 text-xs font-bold"
                              >
                                Batal
                              </button>
                            )}
                          </div>
                        </div>

                        <div className="space-y-2 bg-[#0b1120] border border-slate-800 rounded-xl p-3">
                          <label className="block text-[11px] font-bold text-slate-300">
                            File Equipment (.xlsx):
                          </label>
                          <div className="text-[10px] text-slate-500 font-mono">
                            Last Update: {appState.moduleUpdates?.equipment?.at || '-'}
                          </div>
                          <input
                            key={importInputKeys.EQUIPMENT || 0}
                            type="file"
                            disabled={!isOnlineWriteReady || writeBusy}
                            accept=".xlsx,.xls,.csv"
                            onChange={(e) => stageImportFile('EQUIPMENT', e.target.files?.[0] || null)}
                            className="block w-full text-xs text-slate-300 file:mr-2 file:py-1.5 file:px-3 file:rounded-lg file:border-0 file:text-xs file:font-extrabold file:bg-slate-800 file:text-slate-100 cursor-pointer disabled:opacity-45"
                          />
                          <div className="flex items-center gap-2">
                            <button
                              type="button"
                              disabled={!pendingImportFiles.EQUIPMENT || !isOnlineWriteReady || writeBusy}
                              onClick={() => submitStagedImport('EQUIPMENT')}
                              className="min-h-[36px] px-3 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                            >
                              Upload Equipment
                            </button>
                            {pendingImportFiles.EQUIPMENT && (
                              <button
                                type="button"
                                onClick={() => clearStagedImportFile('EQUIPMENT')}
                                className="min-h-[36px] px-2.5 py-1.5 rounded-lg bg-slate-800 text-slate-300 text-xs font-bold"
                              >
                                Batal
                              </button>
                            )}
                          </div>
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Form 5: STOCK AWAL TAHUN (START QTY) */}
                  <div className="bg-[#111827] border border-cyan-600/60 rounded-2xl p-5 space-y-4 md:col-span-2">
                    <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                      <div>
                        <span className="px-2.5 py-0.5 rounded bg-cyan-500/20 text-cyan-300 text-[10px] font-extrabold uppercase">
                          FORM 5 &bull; STOCK AWAL TAHUN (START QTY)
                        </span>
                        <h3 className="text-sm font-extrabold text-white mt-1">
                          Import / Export Stock Awal Tahun (Masuk ke Kolom Start)
                        </h3>
                        <p className="text-xs text-slate-400 mt-0.5">
                          Format 8 kolom: <code className="text-cyan-300">PART NUMBER, PART NUMBER ALTERNATIV, DESCRIPTION, MATERIAL CATEGORY, SUB INVENTORY, SUB LOCATOR, EQUIPMENT, START QTY 2026</code>.
                        </p>
                        <div className="mt-1.5 text-[11px] text-slate-400 font-mono">
                          Last Update: <span className="text-yellow-300 font-bold">{appState.moduleUpdates?.startStock?.at || '-'}</span> &bull; {appState.moduleUpdates?.startStock?.by || '-'}
                        </div>
                      </div>
                      <div className="flex flex-wrap gap-2 shrink-0">
                        <button
                          type="button"
                          onClick={() => {
                            downloadDatasetTemplate('START_STOCK', appState);
                            showToast('Template Data Table Stock Awal Tahun diunduh.', 'success');
                          }}
                          className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-xs font-bold text-slate-200 border border-slate-700"
                        >
                          Template Stock Awal
                        </button>
                        <button
                          type="button"
                          onClick={() => exportSpecificDataset('START_STOCK', appState)}
                          className="min-h-[40px] px-3 py-1.5 rounded-xl bg-cyan-600 hover:bg-cyan-500 text-white text-xs font-extrabold"
                        >
                          Export Stock Awal (.xlsx)
                        </button>
                      </div>
                    </div>
                    {!isViewer && (
                      <div className="pt-3 border-t border-slate-800 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                        <input
                          key={importInputKeys.START_STOCK || 0}
                          type="file"
                          disabled={!isOnlineWriteReady || writeBusy}
                          accept=".xlsx,.xls,.csv"
                          onChange={(e) => stageImportFile('START_STOCK', e.target.files?.[0] || null)}
                          className="block w-full sm:w-auto text-xs text-slate-300 file:mr-3 file:py-2 file:px-3.5 file:rounded-xl file:border-0 file:text-xs file:font-extrabold file:bg-slate-800 file:text-slate-100 hover:file:bg-slate-700 cursor-pointer disabled:opacity-45"
                        />
                        <div className="flex flex-wrap items-center gap-2">
                          <button
                            type="button"
                            disabled={!pendingImportFiles.START_STOCK || !isOnlineWriteReady || writeBusy}
                            onClick={() => submitStagedImport('START_STOCK')}
                            className="min-h-[40px] px-4 py-2 rounded-xl bg-cyan-600 hover:bg-cyan-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold transition"
                          >
                            {!isOnlineWriteReady ? 'Upload Terkunci (Offline)' : 'Upload & Proses Stock Awal ke Start'}
                          </button>
                          {pendingImportFiles.START_STOCK && (
                            <button
                              type="button"
                              onClick={() => clearStagedImportFile('START_STOCK')}
                              className="min-h-[40px] px-3 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-300 text-xs font-bold"
                            >
                              Batal
                            </button>
                          )}
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              </section>
            )}

            {/* TAB 9: ADMIN, PIC & SERVER LAN (ONLY VISIBLE TO ADMIN / SUPERVISOR) */}
            {activeTab === 'tab-security' && isAdminOnly && currentUser && (
              <AdminSecurityTab
                appState={appState}
                currentUser={currentUser}
                isOnlineReady={isOnlineWriteReady}
                offlineReason={offlineReason}
                isSubmitting={writeBusy}
                backupConfig={backupConfig}
                dirHandleName={backupDirHandle?.name || null}
                onUpdateSignatories={(sigs) =>
                  runOnlineWrite(async () => {
                    const meta = buildModuleMeta(
                      `Signatories: ${sigs.createdBy}`,
                      undefined,
                      'SIGNATORY_SYNC'
                    );
                    await syncSignatories(sigs, firebaseUser!.uid, meta);
                    updateStateWithAudit(
                      (s) => ({ ...s, signatories: sigs }),
                      'UPDATE_SIGNATORIES',
                      'REPORT_SIGNATURES',
                      `Update signatories: Created By (${sigs.createdBy}), Checked By (${sigs.checkedBy}), Acknowledged By (${sigs.acknowledgedBy})`,
                      undefined,
                      { key: 'admin', meta }
                    );
                    showToast('Signatories Report berhasil disimpan & tersinkron Cloud!', 'success');
                  })
                }
                cloud={{
                  status: cloudStatus,
                  email: cloudEmail,
                  isCloudAdmin: cloudIsAdmin,
                  isBootstrappedAdmin,
                  workspaceExists: cloudWorkspaceExists,
                  syncBusy: cloudSyncBusy,
                  syncProgress: cloudSyncProgress,
                  authorizedEmails,
                  registeredCloudUsers,
                  onSignInGoogle: handleGoogleSignIn,
                  onSignOutGoogle: handleGoogleSignOut,
                  onPushLocalToCloud: handlePushLocalToCloud,
                  onReloadFromCloud: handleReloadFromCloud,
                  onAddAuthorizedEmail: (email, note) => {
                    if (!firebaseUser) return;
                    void runOnlineWrite(async () => {
                      await addAuthorizedEmail(email, note, firebaseUser.uid);
                      showToast(`Email ${email} diizinkan mengakses Cloud Site GAG.`, 'success');
                    });
                  },
                  onRemoveAuthorizedEmail: (email) => {
                    if (!firebaseUser) return;
                    void runOnlineWrite(async () => {
                      await removeAuthorizedEmail(email);
                      showToast(`Akses email ${email} dihapus.`, 'info');
                    });
                  },
                  onRefreshCloudUsers: () => {
                    if (!cloudIsAdmin && !isBootstrappedAdmin) return;
                    void loadRegisteredCloudUsersWithAdminStatus()
                      .then((list) => {
                        setRegisteredCloudUsers(list);
                        showToast(`Daftar akun Google Cloud diperbarui (${list.length} akun).`, 'info');
                      })
                      .catch((e) =>
                        showToast('Gagal memuat daftar user Cloud: ' + (e as Error).message, 'error')
                      );
                  },
                  onToggleCloudAdmin: (targetUid, targetEmail, makeAdmin) => {
                    if (!firebaseUser || !isBootstrappedAdmin) return;
                    void runOnlineWrite(async () => {
                      await setCloudAdminRole(targetUid, targetEmail, makeAdmin, firebaseUser.uid);
                      const refreshed = await loadRegisteredCloudUsersWithAdminStatus();
                      setRegisteredCloudUsers(refreshed);
                      showToast(
                        makeAdmin
                          ? `${targetEmail} diangkat menjadi Cloud Admin.`
                          : `Hak Cloud Admin ${targetEmail} dicabut.`,
                        'success'
                      );
                    });
                  },
                }}
                onUpdateBackupConfig={updateBackupConfig}
                onPickBackupFolder={handlePickBackupFolder}
                onDisconnectBackupFolder={handleDisconnectBackupFolder}
                onRunAutoBackupNow={handleRunAutoBackupNow}
                onSaveUserEdit={async (idx, updated) => {
                  if (!isServerAdminAccount(currentUser)) {
                    showToast('Hanya adminserver yang dapat mengubah Username, PIC, Role, atau PIN!', 'error');
                    return false;
                  }
                  if (!cloudIsAdmin) {
                    showToast('Akun Google Anda bukan Cloud Admin sehingga tidak dapat mengubah akun operator.', 'error');
                    return false;
                  }
                  const duplicate = appStateRef.current.users.some(
                    (u, i) => i !== idx && u.username.toLowerCase() === updated.username.toLowerCase()
                  );
                  if (duplicate) {
                    showToast(`Username "${updated.username}" sudah terdaftar!`, 'error');
                    return false;
                  }
                  return runOnlineWrite(async () => {
                    const hashedPin = await hashPin(updated.pin || '1111');
                    const finalUser: UserAccount = { ...updated, pin: hashedPin };
                    const prevUser = appStateRef.current.users[idx];
                    const nextUsers = appStateRef.current.users.map((u, i) =>
                      i === idx ? finalUser : u
                    );
                    const isSupTarget = isServerAdminAccount(finalUser);
                    const nextSupPin = isSupTarget ? hashedPin : appStateRef.current.supervisorPin;
                    const meta = buildModuleMeta(finalUser.username, nextUsers.length, 'OPERATOR_SYNC');

                    await syncOperatorAccount(finalUser, firebaseUser!.uid, prevUser?.username, meta);
                    if (isSupTarget) {
                      await syncSupervisorPin(nextSupPin, nextUsers, firebaseUser!.uid, meta);
                    }
                    updateStateWithAudit(
                      (s) => ({ ...s, users: nextUsers, supervisorPin: nextSupPin }),
                      'EDIT_USER',
                      finalUser.username,
                      `Ubah akun ${prevUser ? prevUser.username + ' -> ' : ''}${finalUser.username}: Nama=${finalUser.name}, Role=${finalUser.role}`,
                      undefined,
                      { key: 'admin', meta }
                    );
                    if (
                      prevUser &&
                      currentUser.username.toLowerCase() === prevUser.username.toLowerCase()
                    ) {
                      setCurrentUser(finalUser);
                      localStorage.setItem(SESSION_KEY, JSON.stringify(finalUser));
                    }
                    showToast(`Akun ${finalUser.username} berhasil diperbarui & tersinkron Cloud!`, 'success');
                  });
                }}
                onAddUser={async (newUser) => {
                  if (!isServerAdminAccount(currentUser)) {
                    showToast('Hanya adminserver yang dapat menambah akun user!', 'error');
                    return false;
                  }
                  if (!cloudIsAdmin) {
                    showToast('Akun Google Anda bukan Cloud Admin sehingga tidak dapat menambah akun operator.', 'error');
                    return false;
                  }
                  if (
                    appStateRef.current.users.some(
                      (u) => u.username.toLowerCase() === newUser.username.toLowerCase()
                    )
                  ) {
                    showToast('Username sudah terdaftar!', 'error');
                    return false;
                  }
                  return runOnlineWrite(async () => {
                    const hashedPin = await hashPin(newUser.pin || '1111');
                    const finalUser: UserAccount = { ...newUser, pin: hashedPin };
                    const nextUsers = [...appStateRef.current.users, finalUser];
                    const meta = buildModuleMeta(finalUser.username, nextUsers.length, 'OPERATOR_SYNC');
                    await syncOperatorAccount(finalUser, firebaseUser!.uid, undefined, meta);
                    updateStateWithAudit(
                      (s) => ({ ...s, users: nextUsers }),
                      'ADD_USER',
                      finalUser.username,
                      `Tambah akun ${finalUser.name} (${finalUser.role})`,
                      undefined,
                      { key: 'admin', meta }
                    );
                    showToast(`Akun ${finalUser.username} berhasil ditambahkan & tersinkron Cloud!`, 'success');
                  });
                }}
                onAddPic={async (name) => {
                  if (!isServerAdminAccount(currentUser)) {
                    showToast('Hanya adminserver yang dapat menambah daftar PIC!', 'error');
                    return false;
                  }
                  if (appStateRef.current.warehouseStaff.includes(name)) return true;
                  return runOnlineWrite(async () => {
                    const nextStaff = [...appStateRef.current.warehouseStaff, name];
                    const meta = buildModuleMeta(name, nextStaff.length, 'STAFF_SYNC');
                    await syncWarehouseStaff(nextStaff, firebaseUser!.uid, meta);
                    updateStateWithAudit(
                      (s) => ({ ...s, warehouseStaff: nextStaff }),
                      'ADD_PIC',
                      name,
                      `Tambah PIC Warehouse: ${name}`,
                      undefined,
                      { key: 'admin', meta }
                    );
                    showToast(`PIC ${name} berhasil ditambahkan ke Cloud!`, 'success');
                  });
                }}
                onUpdatePic={async (idx, name) => {
                  if (!isServerAdminAccount(currentUser)) {
                    showToast('Hanya adminserver yang dapat mengubah nama PIC!', 'error');
                    return false;
                  }
                  return runOnlineWrite(async () => {
                    const nextStaff = appStateRef.current.warehouseStaff.map((p, i) =>
                      i === idx ? name : p
                    );
                    const meta = buildModuleMeta(name, nextStaff.length, 'STAFF_SYNC');
                    await syncWarehouseStaff(nextStaff, firebaseUser!.uid, meta);
                    updateStateWithAudit(
                      (s) => ({ ...s, warehouseStaff: nextStaff }),
                      'EDIT_PIC',
                      name,
                      `Update nama PIC menjadi ${name}`,
                      undefined,
                      { key: 'admin', meta }
                    );
                    showToast(`Nama PIC diperbarui menjadi ${name} di Cloud!`, 'success');
                  });
                }}
                onOpenChangePin={() => {
                  if (!isServerAdminAccount(currentUser) || !cloudIsAdmin) {
                    showToast('Hanya adminserver & Cloud Admin yang dapat mengganti PIN Anti-Hapus!', 'error');
                    return;
                  }
                  if (!isOnlineWriteReady) {
                    showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
                    return;
                  }
                  setChangePinModal(true);
                }}
                onBackupJson={handleBackupJson}
                onRestoreJson={handleRestoreJson}
                onResetAllBusinessData={handleResetAllBusinessData}
                onDownloadServerScript={downloadServerScript}
                showToast={showToast}
              />
            )}
          </main>
        </div>
      </div>
      )}

      {/* PRINT TANDA TERIMA MODAL */}
      <PrintTandaTerimaModal
        record={printTTBRecord}
        users={appState.users}
        onClose={() => setPrintTTBRecord(null)}
        showToast={showToast}
      />

      {/* EDIT RECORD MODAL */}
      {editModal && (
        <div className="fixed inset-0 z-50 bg-black/80 backdrop-blur-xs flex items-center justify-center p-4 overflow-y-auto">
          <div className="bg-[#111827] border border-slate-700 rounded-2xl shadow-2xl max-w-lg w-full overflow-hidden my-auto">
            <div className="bg-slate-900 px-5 py-4 border-b border-slate-800 flex items-center justify-between">
              <div>
                <h3 className="text-sm font-extrabold text-yellow-400">
                  Edit Data {editModal.kind}
                </h3>
                <p className="text-[11px] text-slate-400">
                  Perubahan langsung memperbarui stok &amp; laporan
                </p>
              </div>
              <button
                type="button"
                onClick={() => setEditModal(null)}
                className="min-h-[38px] min-w-[38px] rounded-xl bg-slate-800 text-slate-300 font-bold text-lg"
              >
                &times;
              </button>
            </div>
            <form onSubmit={handleSaveEditedRecord} className="p-5 space-y-3.5">
              {editModal.kind === 'GI' && (
                <>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Tanggal</label>
                      <input
                        type="date"
                        value={editModal.fields.date}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, date: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Subinv</label>
                      <select
                        value={editModal.fields.subinv}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, subinv: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white"
                      >
                        <option value="HUBWH">HUBWH</option>
                        <option value="BACKLOG">BACKLOG</option>
                        <option value="UNKNOWN">UNKNOWN</option>
                      </select>
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Doc Number</label>
                      <input
                        type="text"
                        value={editModal.fields.docNumber}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, docNumber: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Qty Issued</label>
                      <input
                        type="number"
                        step="any"
                        min="0.01"
                        value={editModal.fields.qty}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, qty: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono font-bold"
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Unit / Equip</label>
                      <input
                        type="text"
                        value={editModal.fields.equipNumber}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, equipNumber: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">PIC Warehouse</label>
                      <select
                        value={editModal.fields.prosesBy}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, prosesBy: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white"
                      >
                        {appState.warehouseStaff.map((s) => (
                          <option key={s} value={s}>
                            {s}
                          </option>
                        ))}
                      </select>
                    </div>
                  </div>
                </>
              )}

              {editModal.kind === 'GR' && (
                <>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Tanggal GR</label>
                      <input
                        type="date"
                        value={editModal.fields.date}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, date: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Subinv</label>
                      <select
                        value={editModal.fields.subinv}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, subinv: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white"
                      >
                        <option value="HUBWH">HUBWH</option>
                        <option value="BACKLOG">BACKLOG</option>
                      </select>
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Surat Jalan</label>
                      <input
                        type="text"
                        value={editModal.fields.suratJalan}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, suratJalan: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Qty Received</label>
                      <input
                        type="number"
                        step="any"
                        min="0.01"
                        value={editModal.fields.qty}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, qty: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono font-bold"
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Transportasi</label>
                      <input
                        type="text"
                        value={editModal.fields.transportasi}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, transportasi: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">PIC Warehouse</label>
                      <select
                        value={editModal.fields.prosesBy}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, prosesBy: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white"
                      >
                        {appState.warehouseStaff.map((s) => (
                          <option key={s} value={s}>
                            {s}
                          </option>
                        ))}
                      </select>
                    </div>
                  </div>
                </>
              )}

              {editModal.kind === 'PRGR' && (
                <>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Priority (1–11)</label>
                      <select
                        value={editModal.fields.priority}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, priority: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white"
                      >
                        {PRIORITY_RULES.map((p) => (
                          <option key={p.code} value={p.code}>
                            P{p.code} - {p.category} ({p.targetDays}d)
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Approved Date (first time)</label>
                      <input
                        type="date"
                        value={editModal.fields.approvedDate}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, approvedDate: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white"
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Qty PO</label>
                      <input
                        type="number"
                        value={editModal.fields.qtyPo}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, qtyPo: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Cancel Qty</label>
                      <input
                        type="number"
                        value={editModal.fields.cancelQty}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, cancelQty: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                      />
                    </div>
                  </div>
                </>
              )}

              {editModal.kind === 'ITEM' && (
                <>
                  <div>
                    <label className="block text-xs font-bold text-slate-300 mb-1">Item Description</label>
                    <input
                      type="text"
                      value={editModal.fields.description}
                      onChange={(e) =>
                        setEditModal({
                          ...editModal,
                          fields: { ...editModal.fields, description: e.target.value },
                        })
                      }
                      className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white"
                    />
                  </div>
                  <div className="grid grid-cols-3 gap-2">
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Locator HUBWH</label>
                      <input
                        type="text"
                        value={editModal.fields.locHubwh}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, locHubwh: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Start HUBWH</label>
                      <input
                        type="number"
                        value={editModal.fields.startHubwh}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, startHubwh: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-300 mb-1">Oracle SoH</label>
                      <input
                        type="number"
                        value={editModal.fields.oracleSoh}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, oracleSoh: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                      />
                    </div>
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-300 mb-1">
                      Status Active SOH Oracle (Y / N)
                    </label>
                    <select
                      value={String(editModal.fields.activeFlag || 'Y')}
                      onChange={(e) =>
                        setEditModal({
                          ...editModal,
                          fields: { ...editModal.fields, activeFlag: e.target.value },
                        })
                      }
                      className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-bold"
                    >
                      <option value="Y">Y — Active (Terdaftar di SOH Oracle)</option>
                      <option value="N">N — Non-Active (Tidak di SOH Oracle)</option>
                    </select>
                  </div>
                </>
              )}

              {!isSupervisorRole(currentUser) && (
                <div className="pt-2 border-t border-slate-800">
                  <label className="block text-xs font-bold text-rose-400 mb-1">
                    Verifikasi PIN Adminserver (Anti-Hapus) *
                  </label>
                  <input
                    type="password"
                    required
                    value={editPinInput}
                    onChange={(e) => setEditPinInput(e.target.value)}
                    placeholder="PIN Adminserver (Default: 2026)"
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono font-bold tracking-widest"
                  />
                </div>
              )}

              <div className="flex justify-end gap-2 pt-3">
                <button
                  type="button"
                  onClick={() => setEditModal(null)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-800 text-slate-300 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineWriteReady || writeBusy}
                  className="min-h-[44px] px-5 rounded-xl bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 text-xs font-extrabold"
                >
                  Simpan Perubahan
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* VOID SUPERVISOR PIN MODAL */}
      {voidModal && (
        <div className="fixed inset-0 z-50 bg-black/80 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-[#111827] border border-slate-700 rounded-2xl shadow-2xl max-w-md w-full overflow-hidden">
            <div className="bg-slate-900 px-5 py-4 border-b border-slate-800 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-rose-400">
                Otorisasi PIN Adminserver (Anti-Hapus)
              </h3>
              <button
                type="button"
                onClick={() => setVoidModal(null)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-800 text-slate-300 font-bold"
              >
                &times;
              </button>
            </div>
            <form onSubmit={confirmVoid} className="p-5 space-y-4">
              <div className="bg-amber-950/50 border border-amber-700/60 rounded-xl p-3 text-xs text-amber-200">
                Anda akan membatalkan (VOID) transaksi {voidModal.type} ({voidModal.id}). Data tetap tercatat di Audit Log.
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">
                  Alasan Pembatalan (VOID) *
                </label>
                <input
                  type="text"
                  value={voidReason}
                  onChange={(e) => setVoidReason(e.target.value)}
                  placeholder="Contoh: Salah input QTY / Dokumen"
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white text-xs"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">
                  PIN Adminserver (Anti-Hapus) * <span className="text-slate-400 font-normal">(Default: 2026)</span>
                </label>
                <input
                  type="password"
                  required
                  value={voidPin}
                  onChange={(e) => setVoidPin(e.target.value)}
                  placeholder="••••"
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono font-bold tracking-widest text-center"
                />
              </div>
              {voidError && <div className="text-xs font-bold text-rose-400">{voidError}</div>}
              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setVoidModal(null)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-800 text-slate-300 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineWriteReady || writeBusy}
                  className="min-h-[44px] px-4 rounded-xl bg-rose-600 hover:bg-rose-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                >
                  Verifikasi &amp; Jalankan
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* CHANGE PIN MODAL */}
      {changePinModal && (
        <div className="fixed inset-0 z-50 bg-black/80 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-[#111827] border border-slate-700 rounded-2xl shadow-2xl max-w-md w-full overflow-hidden">
            <div className="bg-slate-900 px-5 py-4 border-b border-slate-800 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-white">Ganti PIN Adminserver (Anti-Hapus)</h3>
              <button
                type="button"
                onClick={() => setChangePinModal(false)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-800 text-slate-300 font-bold"
              >
                &times;
              </button>
            </div>
            <form
              onSubmit={async (e) => {
                e.preventDefault();
                if (!isServerAdminAccount(currentUser) || !cloudIsAdmin) {
                  showToast('Hanya adminserver & Cloud Admin yang dapat mengganti PIN Anti-Hapus!', 'error');
                  return;
                }
                const oldOk = await verifyPinMatch(oldPinInput.trim(), appState.supervisorPin);
                if (!oldOk) {
                  showToast('PIN lama tidak sesuai!', 'error');
                  return;
                }
                const nextPinPlain = newPinInput.trim();
                const hashedPin = await hashPin(nextPinPlain);
                await runOnlineWrite(async () => {
                  const nextUsers = appStateRef.current.users.map((u) =>
                    isServerAdminAccount(u) ? { ...u, pin: hashedPin } : u
                  );
                  const meta = buildModuleMeta('PIN_ANTI_HAPUS', nextUsers.length, 'PIN_UPDATE');
                  await syncSupervisorPin(hashedPin, nextUsers, firebaseUser!.uid, meta);
                  updateStateWithAudit(
                    (s) => ({ ...s, supervisorPin: hashedPin, users: nextUsers }),
                    'CHANGE_PIN',
                    'SECURITY',
                    'PIN Adminserver (Anti-Hapus) berhasil diperbarui (SHA-256) di PostgreSQL Cloud SQL',
                    undefined,
                    { key: 'admin', meta }
                  );
                  const updatedSelf = nextUsers.find(
                    (u) => currentUser && u.username.toLowerCase() === currentUser.username.toLowerCase()
                  );
                  if (updatedSelf) {
                    setCurrentUser(updatedSelf);
                    localStorage.setItem(SESSION_KEY, JSON.stringify(updatedSelf));
                  }
                  setOldPinInput('');
                  setNewPinInput('');
                  setChangePinModal(false);
                  showToast('PIN Adminserver (Anti-Hapus) berhasil diganti & tersinkron Cloud!', 'success');
                });
              }}
              className="p-5 space-y-3"
            >
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">
                  PIN Lama adminserver * (Default: 2026)
                </label>
                <input
                  type="password"
                  required
                  value={oldPinInput}
                  onChange={(e) => setOldPinInput(e.target.value)}
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">
                  PIN Baru (Min. 4 digit) *
                </label>
                <input
                  type="password"
                  required
                  minLength={4}
                  value={newPinInput}
                  onChange={(e) => setNewPinInput(e.target.value)}
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                />
              </div>
              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setChangePinModal(false)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-800 text-slate-300 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineWriteReady || writeBusy}
                  className="min-h-[44px] px-4 rounded-xl bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 text-xs font-extrabold"
                >
                  Simpan PIN
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ADD PIC MODAL */}
      {addPicModal && (
        <div className="fixed inset-0 z-50 bg-black/80 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-[#111827] border border-slate-700 rounded-2xl shadow-2xl max-w-sm w-full overflow-hidden">
            <div className="bg-slate-900 px-5 py-4 border-b border-slate-800 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-white">Tambah Nama PIC Warehouse</h3>
              <button
                type="button"
                onClick={() => setAddPicModal(false)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-800 text-slate-300 font-bold"
              >
                &times;
              </button>
            </div>
            <form
              onSubmit={async (e) => {
                e.preventDefault();
                const name = newPicName.trim().toUpperCase();
                if (!name) return;
                if (appStateRef.current.warehouseStaff.includes(name)) {
                  setNewPicName('');
                  setAddPicModal(false);
                  showToast(`PIC ${name} sudah ada dalam daftar.`, 'info');
                  return;
                }
                await runOnlineWrite(async () => {
                  const nextStaff = [...appStateRef.current.warehouseStaff, name];
                  const meta = buildModuleMeta(name, nextStaff.length, 'STAFF_SYNC');
                  await syncWarehouseStaff(nextStaff, firebaseUser!.uid, meta);
                  updateStateWithAudit(
                    (s) => ({ ...s, warehouseStaff: nextStaff }),
                    'ADD_PIC',
                    name,
                    `Tambah PIC Warehouse: ${name}`,
                    undefined,
                    { key: 'admin', meta }
                  );
                  setNewPicName('');
                  setAddPicModal(false);
                  showToast(`PIC ${name} berhasil ditambahkan ke Cloud!`, 'success');
                });
              }}
              className="p-5 space-y-3"
            >
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">Nama Lengkap PIC *</label>
                <input
                  type="text"
                  required
                  value={newPicName}
                  onChange={(e) => setNewPicName(e.target.value.toUpperCase())}
                  placeholder="Contoh: MUH. RISAL"
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-bold uppercase"
                />
              </div>
              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setAddPicModal(false)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-800 text-slate-300 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineWriteReady || writeBusy}
                  className="min-h-[44px] px-4 rounded-xl bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 text-xs font-extrabold"
                >
                  Tambah PIC
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ADD ITEM MASTER MODAL */}
      {addItemModal && (
        <div className="fixed inset-0 z-50 bg-black/80 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-[#111827] border border-slate-700 rounded-2xl shadow-2xl max-w-md w-full overflow-hidden">
            <div className="bg-slate-900 px-5 py-4 border-b border-slate-800 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-yellow-400">
                Tambah Item Master Baru (CHEK ITEM)
              </h3>
              <button
                type="button"
                onClick={() => setAddItemModal(false)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-800 text-slate-300 font-bold"
              >
                &times;
              </button>
            </div>
            <form
              onSubmit={async (e) => {
                e.preventDefault();
                const itemNumber = newItemNo.trim().toUpperCase();
                const description = newItemDesc.trim().toUpperCase();
                const startHubwh = Number(newItemSoh) || 0;
                const unitValue = Number(newItemCost) || 0;
                await runOnlineWrite(async () => {
                  const nextParts = [
                    {
                      itemNumber,
                      description,
                      catalogue: description.slice(0, 3),
                      uom: newItemUom.trim() || 'Ea',
                      locHubwh: newItemLoc.trim().toUpperCase() || '0101A0101',
                      locBacklog: '',
                      oracleSoh: startHubwh,
                      startHubwh,
                      startBacklog: 0,
                      startUnknown: 0,
                      unitValue,
                      isActive: true,
                    },
                    ...appStateRef.current.masterParts,
                  ];
                  const meta = buildModuleMeta(itemNumber, nextParts.length, 'CREATE');
                  const nextStateSnapshot: AppState = {
                    ...appStateRef.current,
                    masterParts: nextParts,
                    moduleUpdates: { ...(appStateRef.current.moduleUpdates || {}), itemMaster: meta },
                  };
                  await syncDatasetsAndMeta(nextStateSnapshot, { parts: true }, firebaseUser!.uid);
                  updateStateWithAudit(
                    (s) => ({ ...s, masterParts: nextParts }),
                    'ADD_ITEM',
                    itemNumber,
                    `Tambah Item Master baru: ${description}`,
                    undefined,
                    { key: 'itemMaster', meta }
                  );
                  setNewItemNo('');
                  setNewItemDesc('');
                  setAddItemModal(false);
                  showToast(`Item ${itemNumber} (CONS PN: AA${itemNumber}) ditambahkan & tersinkron Cloud!`, 'success');
                });
              }}
              className="p-5 space-y-3"
            >
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">Item Number *</label>
                <input
                  type="text"
                  required
                  value={newItemNo}
                  onChange={(e) => setNewItemNo(e.target.value.toUpperCase())}
                  placeholder="Contoh: 100254890"
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono font-bold uppercase"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-300 mb-1">
                  Long Description * (3 huruf awal = Material Category)
                </label>
                <input
                  type="text"
                  required
                  value={newItemDesc}
                  onChange={(e) => setNewItemDesc(e.target.value.toUpperCase())}
                  placeholder="Contoh: FIL, ELEMENT HYDRAULIC FILTER"
                  className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-semibold uppercase"
                />
              </div>
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-bold text-slate-300 mb-1">Primary UoM *</label>
                  <input
                    type="text"
                    required
                    value={newItemUom}
                    onChange={(e) => setNewItemUom(e.target.value)}
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-300 mb-1">Locator HUBWH</label>
                  <input
                    type="text"
                    value={newItemLoc}
                    onChange={(e) => setNewItemLoc(e.target.value.toUpperCase())}
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono uppercase"
                  />
                </div>
              </div>
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-bold text-slate-300 mb-1">Start Qty HUBWH</label>
                  <input
                    type="number"
                    min="0"
                    value={newItemSoh}
                    onChange={(e) => setNewItemSoh(e.target.value)}
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-300 mb-1">Unit Cost (IDR)</label>
                  <input
                    type="number"
                    min="0"
                    value={newItemCost}
                    onChange={(e) => setNewItemCost(e.target.value)}
                    className="w-full min-h-[44px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 text-white font-mono"
                  />
                </div>
              </div>
              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setAddItemModal(false)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-800 text-slate-300 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineWriteReady || writeBusy}
                  className="min-h-[44px] px-4 rounded-xl bg-yellow-400 hover:bg-yellow-300 disabled:opacity-45 disabled:cursor-not-allowed text-slate-950 text-xs font-extrabold"
                >
                  Simpan Item
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}
