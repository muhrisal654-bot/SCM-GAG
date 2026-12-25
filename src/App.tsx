import React, { useEffect, useMemo, useState } from 'react';
import { onAuthStateChanged, type User as FirebaseUser } from 'firebase/auth';
import {
  Activity,
  AlertTriangle,
  ArrowDownToLine,
  ArrowUpFromLine,
  Bell,
  BookOpen,
  CalendarCheck,
  Camera,
  CheckCircle2,
  CircleDot,
  ClipboardList,
  Clock,
  Database,
  DollarSign,
  Download,
  Droplets,
  FileCheck2,
  FileSpreadsheet,
  Fuel,
  Hourglass,
  LayoutDashboard,
  LogOut,
  Menu,
  MoreVertical,
  Package,
  PackageOpen,
  Presentation,
  Printer,
  RefreshCw,
  Search,
  ShieldCheck,
  TrendingUp,
  Upload,
  User as UserIcon,
  X,
  XCircle,
} from 'lucide-react';
import {
  AbcParetoChart,
  CategoryValChart,
  DailyTrendChart,
  DeptGIChart,
  FastSlowDeadBarChart,
  LeadTimeSLAChart,
  StockHealthDonutChart,
} from './components/Charts';
import { AdminSecurityTab } from './components/AdminSecurityTab';
import { BacklogReportTab } from './components/BacklogReportTab';
import { FindItemTab } from './components/FindItemTab';
import { FormIntegrityBanner } from './components/FormIntegrityBanner';
import { FuelManagementTab } from './components/FuelManagementTab';
import { GoLiveGuideModal } from './components/GoLiveGuideModal';
import { GoodsIssuedTab } from './components/GoodsIssuedTab';
import { GoodsReceiveTab } from './components/GoodsReceiveTab';
import { HealthcareAgingCard } from './components/HealthcareAgingCard';
import { LubricantOverviewTab } from './components/LubricantOverviewTab';
import { MaterialMovementTab } from './components/MaterialMovementTab';
import { MonitoringAndMasterTab, type StartStockPayload } from './components/MonitoringAndMasterTab';
import { MultiSelectDropdown } from './components/MultiSelectDropdown';
import { PptExportModal } from './components/PptExportModal';
import { PrintTandaTerimaModal } from './components/PrintTandaTerimaModal';
import { ReadinessListTab } from './components/ReadinessListTab';
import { ReportsTab } from './components/ReportsTab';
import { TandaTerimaTab } from './components/TandaTerimaTab';
import { TyreMonitoringTab, TyreReadinessOverviewCard } from './components/TyreMonitoringTab';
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
  isFuelOrSolarItem,
  isLubricantOrOilItem,
  isServerAdminAccount,
  isSupervisorRole,
  isViewerRole,
  matchesUniversalSearch,
  normSubinv,
  parseAnyDateToIso,
} from './data/defaults';
import type {
  AppState,
  BacklogOverride,
  Employee,
  Equipment,
  GITransaction,
  GRTransaction,
  ImportIssue,
  ModuleKey,
  ModuleUpdateInfo,
  PRGRItem,
  PartMaster,
  ReadinessItem,
  TabId,
  TandaTerimaRecord,
  TyreConfigItem,
  UserAccount,
} from './types/warehouse';
import {
  BOOTSTRAPPED_CLOUD_ADMIN_EMAIL,
  auth,
  clearOperatorSessionToken,
  getOperatorSessionToken,
  isBootstrappedCloudAdminEmail,
  setOperatorSessionToken,
  signInWithGooglePopup,
  signOutGoogle,
} from './firebase';
import {
  addAuthorizedEmail,
  bootstrapAdminOnServer,
  changeSupervisorPinOnServer,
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
  loadWorkspaceModulesData,
  operatorLoginOnServer,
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
  syncVoidGI,
  syncVoidGR,
  syncVoidTandaTerima,
  syncUpdateTandaTerimaGiMsr,
  syncWarehouseStaff,
  syncWorkspaceModulesData,
  touchWorkspaceModuleUpdate,
  verifyServerOnlineForWrite,
  verifySupervisorPinOnServer,
  type CloudAuthorizedEmail,
  type CloudRegisteredUser,
} from './utils/cloudSync';
import { DEFAULT_FUEL_STATE, STANDARD_GAG_TANK_CODES, resolveRefuelingTankCode } from './utils/fuelEngine';
import { DEFAULT_LUBE_STATE } from './utils/lubricantEngine';
import {
  buildLinkedMainGIFromFuel,
  buildLinkedMainGRFromFuel,
  buildLinkedMainTxFromLube,
  normalizeTankCode,
  reconcileAllModulesByItemNumber,
  syncGITransactionToState,
  syncGRTransactionToState,
} from './utils/itemSync';
import {
  PO_OPEN_HEADERS,
  buildPOOpenRowValues,
  downloadDatasetTemplate,
  exportFullWorkbook,
  exportPOOpenExcel,
  exportSpecificDataset,
  inspectExcelWorkbook,
  parseDedicatedImport,
} from './utils/excel';
import type { ExcelSheetInspection, ImportDatasetType } from './utils/excel';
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
  const normalized = list.map((u) => {
    const roleFixed = normalizeUserRoleValue(u);
    const uname = String(roleFixed.username || '').trim().toLowerCase();
    const hasPin = Boolean(roleFixed.hasPin || (roleFixed.pin && String(roleFixed.pin).trim().length > 0));
    if (uname === 'admin') {
      return { ...roleFixed, username: 'adminserver', role: 'Server' as const, pin: '', hasPin };
    }
    return { ...roleFixed, pin: '', hasPin };
  });
  return normalized.length > 0 ? normalized : DEFAULT_STATE.users;
}

function sanitizeStateForLocalCache(s: AppState): AppState {
  return {
    ...s,
    supervisorPin: '',
    users: (s.users || []).map((u) => ({
      username: u.username,
      name: u.name,
      role: u.role,
      shift: u.shift,
      pin: '',
      hasPin: Boolean(u.hasPin || (u.pin && String(u.pin).trim().length > 0)),
      signatureUrl: u.signatureUrl,
    })),
  };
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
        return sanitizeStateForLocalCache(merged);
      }
    }
  } catch {
    // Fallback to default state
  }
  return sanitizeStateForLocalCache(JSON.parse(JSON.stringify(DEFAULT_STATE)) as AppState);
}

const IDLE_TIMEOUT_MS = 60 * 60 * 1000; // 1 jam tanpa interaksi
const LAST_ACTIVITY_KEY = 'SMA_GAG_LAST_ACTIVITY_MS';

export default function App() {
  const [appState, setAppState] = useState<AppState>(() => loadInitialState());
  const [currentUser, setCurrentUser] = useState<UserAccount | null>(() => {
    try {
      // Hapus sesi lama di localStorage agar keluar/close browser selalu wajib login ulang
      localStorage.removeItem(SESSION_KEY);
      if (!getOperatorSessionToken()) {
        sessionStorage.removeItem(SESSION_KEY);
        return null;
      }
      const s = sessionStorage.getItem(SESSION_KEY);
      if (!s) return null;
      const lastRaw = sessionStorage.getItem(LAST_ACTIVITY_KEY);
      const lastTs = lastRaw ? Number(lastRaw) : NaN;
      if (Number.isFinite(lastTs) && Date.now() - lastTs >= IDLE_TIMEOUT_MS) {
        sessionStorage.removeItem(SESSION_KEY);
        sessionStorage.removeItem(LAST_ACTIVITY_KEY);
        clearOperatorSessionToken();
        return null;
      }
      const parsed = normalizeUserRoleValue(JSON.parse(s) as UserAccount);
      const sanitized: UserAccount = {
        username: parsed.username,
        name: parsed.name,
        role: parsed.role,
        shift: parsed.shift,
        hasPin: parsed.hasPin ?? true,
        signatureUrl: parsed.signatureUrl,
      };
      if (!Number.isFinite(lastTs)) {
        sessionStorage.setItem(LAST_ACTIVITY_KEY, String(Date.now()));
      }
      if (sanitized.username.trim().toLowerCase() === 'admin') {
        const migrated = { ...sanitized, username: 'adminserver', role: 'Server' as const };
        sessionStorage.setItem(SESSION_KEY, JSON.stringify(migrated));
        return migrated;
      }
      return sanitized;
    } catch {
      return null;
    }
  });
  const lastActivityRef = React.useRef<number>(Date.now());

  const [crewPhoto, setCrewPhoto] = useState<string>(() => {
    try {
      return localStorage.getItem(CREW_PHOTO_KEY) || DEFAULT_CREW_PHOTO_SVG;
    } catch {
      return DEFAULT_CREW_PHOTO_SVG;
    }
  });

  const [activeTab, setActiveTab] = useState<TabId>('tab-dashboard');
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [notifOpen, setNotifOpen] = useState(false);
  const [pptModalOpen, setPptModalOpen] = useState(false);
  const [goLiveGuideOpen, setGoLiveGuideOpen] = useState(false);
  const [heroMenuOpen, setHeroMenuOpen] = useState(false);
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
        const useIdbLube = !prev.lubricantData && Boolean(idbState.lubricantData);
        const useIdbFuel = !prev.fuelData && Boolean(idbState.fuelData);
        if (!useIdbParts && !useIdbPrgr && !useIdbEmps && !useIdbEquip && !useIdbLube && !useIdbFuel) return prev;
        return {
          ...prev,
          masterParts: useIdbParts ? idbState.masterParts : prev.masterParts,
          prgrList: useIdbPrgr ? idbState.prgrList.map(repairPrgrRowDates) : prev.prgrList,
          masterEmployees: useIdbEmps ? idbState.masterEmployees : prev.masterEmployees,
          masterEquip: useIdbEquip ? idbState.masterEquip : prev.masterEquip,
          lubricantData: useIdbLube ? idbState.lubricantData : prev.lubricantData,
          fuelData: useIdbFuel ? idbState.fuelData : prev.fuelData,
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
  const [poOpenViewMode, setPoOpenViewMode] = useState<'compact' | 'full'>('compact');
  const [grPrefill, setGrPrefill] = useState<{ po: string; msr: string; item: string; qty: number } | null>(null);

  // Modals: Print Tanda Terima, Edit Record, Pin Auth, Change Pin, Add PIC, Add Item
  const [printTTBRecord, setPrintTTBRecord] = useState<TandaTerimaRecord | null>(null);
  const [editModal, setEditModal] = useState<{
    kind: 'GI' | 'GR' | 'PRGR' | 'ITEM';
    idOrIdx: string | number;
    fields: Record<string, string | number>;
  } | null>(null);
  const [editPinInput, setEditPinInput] = useState('');

  const [voidModal, setVoidModal] = useState<{
    type: 'GI' | 'GR' | 'TTB' | 'LUBE' | 'FUEL_REF' | 'FUEL_REC';
    id: string;
  } | null>(null);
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
  const [serverOperatorCount, setServerOperatorCount] = useState<number>(0);
  const [serverHasSupervisorPin, setServerHasSupervisorPin] = useState<boolean>(false);
  const [loginBusy, setLoginBusy] = useState(false);
  const [bootstrapPass, setBootstrapPass] = useState('');
  const [bootstrapPin, setBootstrapPin] = useState('');
  const [bootstrapBusy, setBootstrapBusy] = useState(false);
  const [cloudSyncBusy, setCloudSyncBusy] = useState(false);
  const [cloudSyncProgress, setCloudSyncProgress] = useState('');
  const [authorizedEmails, setAuthorizedEmails] = useState<CloudAuthorizedEmail[]>([]);
  const [registeredCloudUsers, setRegisteredCloudUsers] = useState<CloudRegisteredUser[]>([]);
  const loadedChunkEpochRef = React.useRef<string>('');
  const lastSeenModuleEpochsRef = React.useRef<Partial<Record<ModuleKey, number>>>({});
  const initialMetaHandledRef = React.useRef(false);
  const appStateRef = React.useRef(appState);
  appStateRef.current = appState;
  const fuelLubeSyncQueueRef = React.useRef<Promise<void>>(Promise.resolve());

  const enqueueFuelLubeCloudSync = (task: () => Promise<void>): Promise<void> => {
    const next = fuelLubeSyncQueueRef.current.then(task, task);
    fuelLubeSyncQueueRef.current = next.catch(() => {});
    return next;
  };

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
    const unsub = onAuthStateChanged(auth, async (user) => {
      setFirebaseUser(user);
      setAuthReady(true);
      if (!user) {
        setCloudStatus('DISCONNECTED');
        setCloudIsAdmin(false);
        setCloudEmail('');
        setCloudWorkspaceExists(null);
        setServerOperatorCount(0);
        setServerHasSupervisorPin(false);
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
          setServerOperatorCount(0);
          setServerHasSupervisorPin(false);
          setRegisteredCloudUsers([]);
          return;
        }
        setCloudIsAdmin(access.isCloudAdmin);
        setCloudWorkspaceExists(access.workspaceExists);
        setServerOperatorCount(access.operatorCount);
        setServerHasSupervisorPin(access.hasSupervisorPin);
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
        setServerOperatorCount(0);
        setServerHasSupervisorPin(false);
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
        const remoteAdminForReset = meta.moduleUpdates?.admin;
        const lastHandledResetEpoch = (() => {
          try {
            return Number(localStorage.getItem('scm_last_reset_epoch_v1') || 0);
          } catch {
            return 0;
          }
        })();
        const serverIsEmptyAfterReset =
          remoteAdminForReset?.docId === 'RESET' &&
          typeof remoteAdminForReset.epoch === 'number' &&
          meta.masterPartChunkCount === 0 &&
          meta.prgrChunkCount === 0 &&
          meta.employeeChunkCount === 0 &&
          meta.equipChunkCount === 0;

        if (serverIsEmptyAfterReset && remoteAdminForReset.epoch > lastHandledResetEpoch) {
          loadedChunkEpochRef.current = epochKey;
          void clearLargeAppState();
          try {
            localStorage.setItem('scm_last_reset_epoch_v1', String(remoteAdminForReset.epoch));
            localStorage.setItem('scm_last_chunk_epoch_v1', epochKey);
            localStorage.removeItem(STORAGE_KEY);
          } catch {}
          setAppState((prev) => ({
            ...prev,
            hasStartStock: false,
            sohSourceRowCount: 0,
            masterParts: [],
            prgrList: [],
            grTransactions: [],
            giTransactions: [],
            tandaTerimaList: [],
            masterEmployees: [],
            masterEquip: [],
            readinessItems: [],
            tyreConfig: {},
            backlogOverrides: {},
            importIssues: [],
            lubricantData: undefined,
            fuelData: undefined,
          }));
          if (initialMetaHandledRef.current) {
            showToast(
              'Database dikosongkan dari PC Admin. Cache perangkat ini otomatis dibersihkan.',
              'info'
            );
          }
        } else {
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
                  setAppState((prev) =>
                    reconcileAllModulesByItemNumber({
                      ...prev,
                      masterParts: parts,
                      prgrList: prgr.map(repairPrgrRowDates),
                      masterEmployees: emps,
                      masterEquip: equips,
                    })
                  );
                })
                .catch((err) => {
                  console.error('Chunked cloud download warning:', err);
                });
            }
          }
        }

        const remoteUpdates = meta.moduleUpdates;
        if (remoteUpdates) {
          if (initialMetaHandledRef.current) {
            const grInfo = remoteUpdates.gr;
            if (grInfo && grInfo.epoch > (lastSeenModuleEpochsRef.current.gr || 0)) {
              void loadAllGrTransactions().then((rows) =>
                setAppState((prev) => ({
                  ...prev,
                  grTransactions: rows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
                }))
              );
            }

            const giInfo = remoteUpdates.gi;
            if (giInfo && giInfo.epoch > (lastSeenModuleEpochsRef.current.gi || 0)) {
              void loadAllGiTransactions().then((rows) =>
                setAppState((prev) => ({
                  ...prev,
                  giTransactions: rows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
                }))
              );
            }

            const ttbInfo = remoteUpdates.ttb;
            if (ttbInfo && ttbInfo.epoch > (lastSeenModuleEpochsRef.current.ttb || 0)) {
              void loadAllTandaTerima().then((rows) =>
                setAppState((prev) => ({ ...prev, tandaTerimaList: rows }))
              );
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
      onSecurityPinStatus: (configured) => {
        setServerHasSupervisorPin(configured);
      },
      onOperatorAccounts: (users) => {
        hasCloudHydratedRef.current = true;
        const migrated = migrateUsersList(users);
        setServerOperatorCount(migrated.filter((u) => u.hasPin).length);
        setAppState((prev) => ({ ...prev, users: migrated }));
        setCurrentUser((prevCur) => {
          if (!prevCur) return prevCur;
          const match = migrated.find(
            (u) => u.username.toLowerCase() === prevCur.username.toLowerCase()
          );
          if (match) {
            try {
              sessionStorage.setItem(SESSION_KEY, JSON.stringify(match));
            } catch {}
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
        if (migrated) {
          setServerOperatorCount(migrated.filter((u) => u.hasPin).length);
        }
        setAppState((prev) => ({
          ...prev,
          users: migrated || prev.users,
          grTransactions: grRows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
          giTransactions: giRows.map((g) => ({ ...g, date: parseAnyDateToIso(g.date, g.date) })),
          tandaTerimaList: ttbRows,
          auditLogs: logRows,
        }));
        if (migrated) {
          setCurrentUser((prevCur) => {
            if (!prevCur) return prevCur;
            const match = migrated.find(
              (u) => u.username.toLowerCase() === prevCur.username.toLowerCase()
            );
            if (match) {
              try {
                sessionStorage.setItem(SESSION_KEY, JSON.stringify(match));
              } catch {}
              return match;
            }
            return prevCur;
          });
        }
      },
      onAuthorizedEmails: (list) => {
        setAuthorizedEmails(list);
      },
      onModulesData: ({ lubricantData, fuelData, extraData }) => {
        setAppState((prev) =>
          reconcileAllModulesByItemNumber({
            ...prev,
            lubricantData: lubricantData ?? prev.lubricantData,
            fuelData: fuelData ?? prev.fuelData,
            readinessItems: extraData?.readinessItems ?? prev.readinessItems,
            tyreConfig: extraData?.tyreConfig ?? prev.tyreConfig,
            backlogOverrides: extraData?.backlogOverrides ?? prev.backlogOverrides,
          })
        );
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

  const isViewer = isViewerRole(currentUser);
  const isAdminOnly = isAdminAccount(currentUser);

  const showToast = (msg: string, type: 'success' | 'error' | 'info' = 'success') => {
    const id = Date.now() + Math.random();
    setToasts((prev) => [...prev, { id, msg, type }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3500);
  };

  // Persist appState automatically (IndexedDB + localStorage safe fallback)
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
      const safeState = sanitizeStateForLocalCache(appState);
      if (shouldPersistHeavy) {
        lastPersistedSignatureRef.current = dataSignature;
        lastPersistedPartsRef.current = appState.masterParts;
        lastPersistedPrgrRef.current = appState.prgrList;
        void saveLargeAppState(safeState);
      }
      try {
        if (
          safeState.masterParts.length > 1500 ||
          safeState.prgrList.length > 1500 ||
          safeState.grTransactions.length > 1000 ||
          safeState.giTransactions.length > 1000
        ) {
          const lightState: AppState = {
            ...safeState,
            masterParts: safeState.masterParts.slice(0, 300),
            prgrList: safeState.prgrList.slice(0, 300),
            grTransactions: safeState.grTransactions.slice(0, 200),
            giTransactions: safeState.giTransactions.slice(0, 200),
            auditLogs: safeState.auditLogs.slice(0, 50),
          };
          localStorage.setItem(STORAGE_KEY, JSON.stringify(lightState));
        } else {
          const serialized = JSON.stringify(safeState);
          if (serialized.length < 3_500_000) {
            localStorage.setItem(STORAGE_KEY, serialized);
          } else {
            const lightState: AppState = {
              ...safeState,
              masterParts: safeState.masterParts.slice(0, 300),
              prgrList: safeState.prgrList.slice(0, 300),
              auditLogs: safeState.auditLogs.slice(0, 50),
            };
            localStorage.setItem(STORAGE_KEY, JSON.stringify(lightState));
          }
        }
      } catch {
        // Ignore quota errors (IndexedDB holds full state)
      }
    }, 1200);

    return () => {
      clearTimeout(saveTimer);
    };
  }, [appState]);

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
      const [parts, prgr, emps, equips, grRows, giRows, ttbRows, logRows, opRows, modulesData] =
        await Promise.all([
          loadChunkedCollection<PartMaster>('master_part_chunks'),
          loadChunkedCollection<PRGRItem>('prgr_chunks'),
          loadChunkedCollection<Employee>('employee_chunks'),
          loadChunkedCollection<Equipment>('equip_chunks'),
          loadAllGrTransactions(),
          loadAllGiTransactions(),
          loadAllTandaTerima(),
          loadAllAuditLogs(),
          loadAllOperatorAccounts(),
          loadWorkspaceModulesData().catch(() => null),
        ]);
      setAppState((prev) =>
        reconcileAllModulesByItemNumber({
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
          lubricantData: modulesData?.lubricantData ?? prev.lubricantData,
          fuelData: modulesData?.fuelData ?? prev.fuelData,
          readinessItems: modulesData?.extraData?.readinessItems ?? prev.readinessItems,
          tyreConfig: modulesData?.extraData?.tyreConfig ?? prev.tyreConfig,
          backlogOverrides: modulesData?.extraData?.backlogOverrides ?? prev.backlogOverrides,
        })
      );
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
    moduleUpdate?: { key: ModuleKey; meta: ModuleUpdateInfo },
    skipCloudAppend = false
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
    if (!skipCloudAppend && isCloudLive && firebaseUser) {
      void syncAppendAuditLog(auditEntry, firebaseUser.uid).catch((err) => {
        console.error('Audit log cloud sync warning:', err);
      });
    }
  };

  // Listener jika token operator (X-Operator-Token) ditolak / kedaluwarsa oleh server
  useEffect(() => {
    const onExpired = () => {
      clearOperatorSessionToken();
      setCurrentUser(null);
      try {
        sessionStorage.removeItem(SESSION_KEY);
        sessionStorage.removeItem(LAST_ACTIVITY_KEY);
        localStorage.removeItem(SESSION_KEY);
      } catch {}
      setLoginUsername('');
      setLoginPin('');
      setLoginError('Sesi operator berakhir di server. Silakan login kembali.');
      setActiveTab('tab-dashboard');
      showToast('Sesi operator berakhir atau perlu login ulang di server.', 'info');
    };
    window.addEventListener('scm-operator-expired', onExpired);
    return () => window.removeEventListener('scm-operator-expired', onExpired);
  }, []);

  // Auth handlers (strictly server-verified via PostgreSQL + scrypt + HMAC session token)
  const handleLogin = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!browserOnline || !firebaseUser || cloudStatus !== 'CONNECTED') {
      setLoginError('Hubungkan Google Cloud terlebih dahulu sebelum login operator.');
      return;
    }
    const u = loginUsername.trim().toLowerCase();
    const p = loginPin.trim();
    if (!u || !p) {
      setLoginError('Masukkan Username dan Password.');
      return;
    }
    setLoginBusy(true);
    setLoginError('');
    try {
      const resp = await operatorLoginOnServer(u, p);
      setOperatorSessionToken(resp.operatorToken);
      const cleanUser: UserAccount = {
        ...normalizeUserRoleValue(resp.user),
        pin: '',
        hasPin: true,
      };
      const now = Date.now();
      lastActivityRef.current = now;
      try {
        localStorage.removeItem(SESSION_KEY);
        sessionStorage.setItem(SESSION_KEY, JSON.stringify(cleanUser));
        sessionStorage.setItem(LAST_ACTIVITY_KEY, String(now));
      } catch {}
      setCurrentUser(cleanUser);
      setLoginPin('');
      setLoginError('');
      if (!isAdminAccount(cleanUser) && activeTab === 'tab-security') {
        setActiveTab('tab-dashboard');
      }
      updateStateWithAudit(
        (s) => s,
        'USER_LOGIN',
        cleanUser.username,
        `Login berhasil sebagai ${cleanUser.name} (${cleanUser.role})`,
        cleanUser,
        undefined,
        true
      );
      showToast(`Selamat datang, ${cleanUser.name} (${cleanUser.role})!`, 'success');
    } catch (err) {
      setLoginError((err as Error)?.message || 'Username atau Password salah!');
    } finally {
      setLoginBusy(false);
    }
  };

  const handleBootstrapAdmin = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!browserOnline || !firebaseUser || cloudStatus !== 'CONNECTED' || !cloudIsAdmin) {
      setLoginError('Hanya Cloud Admin yang terhubung yang dapat melakukan aktivasi awal server.');
      return;
    }
    const pass = bootstrapPass.trim();
    const pin = bootstrapPin.trim();
    if (pass.length < 6) {
      setLoginError('Password adminserver minimal 6 karakter.');
      return;
    }
    if (pin.length < 4) {
      setLoginError('PIN Anti-Hapus minimal 4 karakter.');
      return;
    }
    setBootstrapBusy(true);
    setLoginError('');
    try {
      const resp = await bootstrapAdminOnServer(pass, pin, 'Admin Server GAG');
      setOperatorSessionToken(resp.operatorToken);
      const cleanUser: UserAccount = {
        ...normalizeUserRoleValue(resp.user),
        pin: '',
        hasPin: true,
      };
      setServerOperatorCount((c) => Math.max(1, c));
      setServerHasSupervisorPin(true);
      setCloudWorkspaceExists(true);
      const now = Date.now();
      lastActivityRef.current = now;
      try {
        localStorage.removeItem(SESSION_KEY);
        sessionStorage.setItem(SESSION_KEY, JSON.stringify(cleanUser));
        sessionStorage.setItem(LAST_ACTIVITY_KEY, String(now));
      } catch {}
      setBootstrapPass('');
      setBootstrapPin('');
      setCurrentUser(cleanUser);
      setAppState((prev) => {
        const exists = prev.users.some((x) => x.username.toLowerCase() === cleanUser.username.toLowerCase());
        return {
          ...prev,
          users: exists
            ? prev.users.map((x) => (x.username.toLowerCase() === cleanUser.username.toLowerCase() ? cleanUser : x))
            : [cleanUser, ...prev.users],
        };
      });
      showToast('Aktivasi adminserver & PIN Anti-Hapus berhasil! Selamat datang.', 'success');
    } catch (err) {
      setLoginError((err as Error)?.message || 'Gagal melakukan aktivasi awal adminserver.');
    } finally {
      setBootstrapBusy(false);
    }
  };

  const handleLogout = () => {
    clearOperatorSessionToken();
    setCurrentUser(null);
    try {
      sessionStorage.removeItem(SESSION_KEY);
      sessionStorage.removeItem(LAST_ACTIVITY_KEY);
      localStorage.removeItem(SESSION_KEY);
    } catch {}
    setHeroMenuOpen(false);
    setSidebarOpen(false);
    setNotifOpen(false);
    setPptModalOpen(false);
    setLoginUsername('');
    setLoginPin('');
    setLoginError('');
    setActiveTab('tab-dashboard');
  };

  // Auto-logout jika tidak ada interaksi selama 1 jam
  useEffect(() => {
    if (!currentUser) return;
    let lastSavedAt = 0;
    try {
      const saved = Number(sessionStorage.getItem(LAST_ACTIVITY_KEY));
      lastActivityRef.current = Number.isFinite(saved) && saved > 0 ? saved : Date.now();
      sessionStorage.setItem(LAST_ACTIVITY_KEY, String(lastActivityRef.current));
      lastSavedAt = Date.now();
    } catch {
      lastActivityRef.current = Date.now();
    }

    const triggerIdleLogout = () => {
      clearOperatorSessionToken();
      setCurrentUser(null);
      try {
        sessionStorage.removeItem(SESSION_KEY);
        sessionStorage.removeItem(LAST_ACTIVITY_KEY);
        localStorage.removeItem(SESSION_KEY);
      } catch {}
      setHeroMenuOpen(false);
      setSidebarOpen(false);
      setNotifOpen(false);
      setPptModalOpen(false);
      setLoginUsername('');
      setLoginPin('');
      setLoginError('');
      setActiveTab('tab-dashboard');
      showToast(
        'Sesi berakhir otomatis karena tidak ada aktivitas selama 1 jam. Silakan login kembali.',
        'info'
      );
    };

    const isExpired = () => {
      let latest = lastActivityRef.current;
      try {
        const stored = Number(sessionStorage.getItem(LAST_ACTIVITY_KEY));
        if (Number.isFinite(stored) && stored > latest) {
          latest = stored;
          lastActivityRef.current = stored;
        }
      } catch {}
      return Date.now() - latest >= IDLE_TIMEOUT_MS;
    };

    const recordActivity = () => {
      if (isExpired()) {
        triggerIdleLogout();
        return;
      }
      const now = Date.now();
      lastActivityRef.current = now;
      if (now - lastSavedAt >= 10_000) {
        lastSavedAt = now;
        try {
          sessionStorage.setItem(LAST_ACTIVITY_KEY, String(now));
        } catch {}
      }
    };

    const checkIdle = () => {
      if (isExpired()) {
        triggerIdleLogout();
      }
    };

    const events: (keyof WindowEventMap)[] = [
      'mousemove',
      'mousedown',
      'keydown',
      'scroll',
      'touchstart',
      'click',
      'pointerdown',
    ];
    events.forEach((ev) => window.addEventListener(ev, recordActivity, { passive: true }));
    window.addEventListener('focus', checkIdle);
    document.addEventListener('visibilitychange', checkIdle);
    const intervalId = window.setInterval(checkIdle, 30_000);

    return () => {
      events.forEach((ev) => window.removeEventListener(ev, recordActivity));
      window.removeEventListener('focus', checkIdle);
      document.removeEventListener('visibilitychange', checkIdle);
      window.clearInterval(intervalId);
    };
  }, [currentUser]);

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

  // Strictly exclude Lubricant & Oil / GST01 / Fuel Solar items from ALL Sparepart Overview KPIs & charts
  const overviewInvHub = useMemo(
    () => invHub.filter((row) => !isLubricantOrOilItem(row) && !isFuelOrSolarItem(row)),
    [invHub]
  );
  const overviewInvBac = useMemo(
    () => invBac.filter((row) => !isLubricantOrOilItem(row) && !isFuelOrSolarItem(row)),
    [invBac]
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
        if (sub === 'GST01' || sub === 'FUEL') return false;
        const part = masterPartMap.get(String(g.itemNumber || '').trim().toUpperCase());
        const combined = {
          subinv: g.subinv,
          tankCode: g.tankCode,
          description: g.description || part?.description,
          itemNumber: g.itemNumber,
          commodity: part?.commodity,
          inventoryCatalogue: part?.inventoryCatalogue,
          materialCategoryDesc: part?.materialCategoryDesc,
          materialCategory: part?.materialCategory,
          catalogue: part?.catalogue,
        };
        if (isLubricantOrOilItem(combined) || isFuelOrSolarItem(combined)) {
          return false;
        }
        if (!matchesDashDate(g.date)) return false;
        if (dashSubinv.length > 0 && !dashSubinv.includes(sub)) return false;
        if (dashDept.length > 0 && !dashDept.includes(g.dept)) return false;
        if (dashSearchLower && !matchesUniversalSearch(dashSearchLower, part ? { ...g, ...part } : g)) {
          return false;
        }
        return true;
      }),
    [appState.grTransactions, masterPartMap, dashDateMode, dashSingleDate, dashStartDate, dashEndDate, dashSubinv, dashDept, dashSearchLower]
  );

  const dashFilteredGI = useMemo(
    () =>
      appState.giTransactions.filter((g) => {
        if (g.status === 'VOID') return false;
        const sub = normSubinv(g.subinv);
        if (sub === 'GST01' || sub === 'FUEL') return false;
        const part = masterPartMap.get(String(g.itemNumber || '').trim().toUpperCase());
        const combined = {
          subinv: g.subinv,
          tankCode: g.tankCode,
          description: g.description || part?.description,
          itemNumber: g.itemNumber,
          commodity: part?.commodity,
          inventoryCatalogue: part?.inventoryCatalogue,
          materialCategoryDesc: part?.materialCategoryDesc,
          materialCategory: part?.materialCategory,
          catalogue: part?.catalogue,
        };
        if (isLubricantOrOilItem(combined) || isFuelOrSolarItem(combined)) {
          return false;
        }
        if (!matchesDashDate(g.date)) return false;
        if (dashSubinv.length > 0 && !dashSubinv.includes(sub)) return false;
        if (dashDept.length > 0 && !dashDept.includes(g.dept)) return false;
        if (dashSearchLower && !matchesUniversalSearch(dashSearchLower, part ? { ...g, ...part } : g)) {
          return false;
        }
        return true;
      }),
    [appState.giTransactions, masterPartMap, dashDateMode, dashSingleDate, dashStartDate, dashEndDate, dashSubinv, dashDept, dashSearchLower]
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
    const addRows = (rows: typeof overviewInvHub) => {
      rows.forEach((it) => {
        const part = masterPartMap.get(String(it.itemNumber || '').trim().toUpperCase());
        if (isLubricantOrOilItem(part || it) || isFuelOrSolarItem(part || it)) return;
        const commodityName =
          (
            part?.commodity ||
            it.commodity ||
            part?.materialCategoryDesc ||
            part?.inventoryCatalogue ||
            part?.catalogue ||
            it.catalogue ||
            'LAINNYA'
          )
            .trim()
            .toUpperCase() || 'LAINNYA';
        if (
          commodityName.includes('LUBRICANT') ||
          commodityName.includes('FLUIDS & LUB') ||
          commodityName.includes('GREASE') ||
          commodityName.includes('PELUMAS') ||
          /\bOIL\b/.test(commodityName) ||
          /\bOLI\b/.test(commodityName)
        ) {
          return;
        }
        totals[commodityName] = (totals[commodityName] || 0) + (Number(it.stockValue) || 0);
      });
    };
    if (includeHub) addRows(overviewInvHub);
    if (includeBac) addRows(overviewInvBac);
    return Object.fromEntries(
      Object.entries(totals)
        .sort((a, b) => b[1] - a[1])
        .slice(0, 10)
    );
  }, [overviewInvHub, overviewInvBac, dashSubinv, masterPartMap]);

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
    const achievePct = total ? Math.round((achieveCount / total) * 10000) / 100 : 0;
    const notAchievePct = total ? Math.round((notAchieveCount / total) * 10000) / 100 : 0;
    const avgDays = total
      ? (prgrMetrics.reduce((s, l) => s + l.actualLeadDays, 0) / total).toFixed(2)
      : '0.00';
    const completedCount = prgrMetrics.filter((l) => l.hasReceipt).length;
    const outstandingCount = prgrMetrics.filter((l) => l.isOpen).length;

    const matrix = PRIORITY_RULES.map((rule) => {
      const subset = prgrMetrics.filter((l) => l.prioRule.code === rule.code);
      const subTotal = subset.length;
      const subAch = subset.filter((l) => l.slaStatus === 'ACHIEVE').length;
      const actPct = subTotal ? Math.round((subAch / subTotal) * 100) : null;
      return { rule, subTotal, subAch, actPct };
    });

    const agingByPriority = PRIORITY_RULES.map((rule) => {
      const subset = prgrMetrics.filter((l) => l.isOpen && l.prioRule.code === rule.code);
      const b0_12 = subset.filter((l) => l.actualLeadDays <= 12).length;
      const b13_19 = subset.filter((l) => l.actualLeadDays >= 13 && l.actualLeadDays <= 19).length;
      const b20_21 = subset.filter((l) => l.actualLeadDays >= 20 && l.actualLeadDays <= 21).length;
      const b22_45 = subset.filter((l) => l.actualLeadDays >= 22 && l.actualLeadDays <= 45).length;
      const b46up = subset.filter((l) => l.actualLeadDays >= 46).length;
      return {
        code: rule.code,
        label: rule.label,
        b0_12,
        b13_19,
        b20_21,
        b22_45,
        b46up,
        total: subset.length,
      };
    }).filter((r) => r.total > 0);

    return {
      total,
      achieveCount,
      notAchieveCount,
      achievePct,
      notAchievePct,
      avgDays,
      completedCount,
      outstandingCount,
      matrix,
      agingByPriority,
    };
  }, [prgrMetrics]);

  // Overview Subinventory & Stock Health Summary (strictly excluding Lubricant & Oil / GST01)
  const overviewData = useMemo(() => {
    const hasSohOrActivity = (row: (typeof overviewInvHub)[number]) =>
      row.oracleSoh > 0 ||
      row.sohFisik > 0 ||
      row.inQty > 0 ||
      row.outQty > 0 ||
      row.startQty > 0;

    const sohHubRows = overviewInvHub.filter(hasSohOrActivity);
    const sohBacRows = overviewInvBac.filter(hasSohOrActivity);

    const bacByItem = new Map<string, (typeof overviewInvBac)[number]>();
    for (let i = 0; i < overviewInvBac.length; i++) {
      bacByItem.set(overviewInvBac[i].itemNumber, overviewInvBac[i]);
    }
    const combinedRows = overviewInvHub
      .map((hubRow) => {
        const bacRow = bacByItem.get(hubRow.itemNumber);
        const combinedSohFisik = hubRow.sohFisik + (bacRow?.sohFisik || 0);
        const combinedOracleSoh = hubRow.oracleSoh + (bacRow?.oracleSoh || 0);
        const combinedDiscSoh = combinedSohFisik - combinedOracleSoh;
        const combinedDiscChek: 'BALANCE' | 'PLUS' | 'MINUS' =
          combinedDiscSoh === 0 ? 'BALANCE' : combinedDiscSoh > 0 ? 'PLUS' : 'MINUS';
        const combinedInQty = hubRow.inQty + (bacRow?.inQty || 0);
        const combinedOutQty = hubRow.outQty + (bacRow?.outQty || 0);
        const combinedStartQty = hubRow.startQty + (bacRow?.startQty || 0);
        return {
          ...hubRow,
          inQty: combinedInQty,
          outQty: combinedOutQty,
          startQty: combinedStartQty,
          sohFisik: combinedSohFisik,
          oracleSoh: combinedOracleSoh,
          discSoh: combinedDiscSoh,
          discChek: combinedDiscChek,
          stockValue: hubRow.stockValue + (bacRow?.stockValue || 0),
        };
      })
      .filter(hasSohOrActivity);

    const activeRows =
      dashSubinv.length === 1 && dashSubinv[0] === 'HUBWH'
        ? sohHubRows
        : dashSubinv.length === 1 && dashSubinv[0] === 'BACKLOG'
          ? sohBacRows
          : combinedRows;

    const filteredRows = activeRows.filter((row) => {
      if (dashDiscFilter.length > 0 && !dashDiscFilter.includes(row.discChek)) return false;
      if (dashSearchLower && !matchesUniversalSearch(dashSearchLower, row)) return false;
      return true;
    });

    const balCount = filteredRows.filter((x) => x.discChek === 'BALANCE').length;
    const plusCount = filteredRows.filter((x) => x.discChek === 'PLUS').length;
    const minusCount = filteredRows.filter((x) => x.discChek === 'MINUS').length;
    const totalSku = filteredRows.length;
    const healthPct = totalSku ? Math.round((balCount / totalSku) * 1000) / 10 : 0;

    const filteredTotalValue = filteredRows.reduce((s, x) => s + x.stockValue, 0);
    const totalSohQty = filteredRows.reduce((s, x) => s + x.sohFisik, 0);

    const buildSubSummary = (code: 'HUBWH' | 'BACKLOG', label: string, rows: typeof overviewInvHub) => {
      const subRows = rows.filter((row) => {
        if (dashDiscFilter.length > 0 && !dashDiscFilter.includes(row.discChek)) return false;
        if (dashSearchLower && !matchesUniversalSearch(dashSearchLower, row)) return false;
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
      buildSubSummary('HUBWH', 'HUBWH (Main WH GAG)', sohHubRows),
      buildSubSummary('BACKLOG', 'BACKLOG', sohBacRows),
    ].filter((s) => dashSubinv.length === 0 || dashSubinv.includes(s.code));

    const grTotalQty = dashFilteredGR.reduce((s, g) => s + g.qty, 0);
    const giTotalQty = dashFilteredGI.reduce((s, g) => s + g.qty, 0);

    return {
      totalAllSku: combinedRows.length,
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
    overviewInvHub,
    overviewInvBac,
    dashSubinv,
    dashDiscFilter,
    dashSearchLower,
    dashFilteredGR,
    dashFilteredGI,
  ]);

  // Fast / Slow / Dead Stock & ABC Pareto (non-lubricant Overview SKUs)
  const stockMovingAndAbc = useMemo(() => {
    const giQtyByItem = new Map<string, number>();
    for (let i = 0; i < appState.giTransactions.length; i++) {
      const g = appState.giTransactions[i];
      if (g.status === 'VOID') continue;
      if (normSubinv(g.subinv) === 'GST01') continue;
      const key = String(g.itemNumber || '').trim().toUpperCase();
      if (!key) continue;
      giQtyByItem.set(key, (giQtyByItem.get(key) || 0) + (Number(g.qty) || 0));
    }

    let fastCount = 0;
    let slowCount = 0;
    let deadCount = 0;
    let fastVal = 0;
    let slowVal = 0;
    let deadVal = 0;

    const valuedEntries: Array<{
      description: string;
      sohFisik: number;
      uom: string;
      val: number;
      bucket: 'FAST' | 'SLOW' | 'DEAD';
    }> = [];
    for (let i = 0; i < overviewData.filteredRows.length; i++) {
      const row = overviewData.filteredRows[i];
      const part = masterPartMap.get(String(row.itemNumber || '').trim().toUpperCase());
      const val = Math.max(0, Number(row.stockValue) || 0);

      const moveCat = String(part?.moveCategory || row.moveCategory || '').trim().toUpperCase();
      let bucket: 'FAST' | 'SLOW' | 'DEAD';
      if (moveCat.includes('FAST')) {
        bucket = 'FAST';
      } else if (moveCat.includes('SLOW')) {
        bucket = 'SLOW';
      } else if (moveCat.includes('DEAD') || moveCat.includes('NON') || moveCat.includes('OBSOLETE')) {
        bucket = 'DEAD';
      } else {
        const giOut = giQtyByItem.get(String(row.itemNumber || '').trim().toUpperCase()) || 0;
        if (giOut >= 3) bucket = 'FAST';
        else if (giOut > 0) bucket = 'SLOW';
        else bucket = 'DEAD';
      }

      if (val > 0) {
        valuedEntries.push({
          description: (part?.description || row.description || 'TANPA DESKRIPSI').trim(),
          sohFisik: Math.max(0, Number(row.sohFisik) || 0),
          uom: part?.uom || row.uom || 'EA',
          val,
          bucket,
        });
      }

      if (bucket === 'FAST') {
        fastCount += 1;
        fastVal += val;
      } else if (bucket === 'SLOW') {
        slowCount += 1;
        slowVal += val;
      } else {
        deadCount += 1;
        deadVal += val;
      }
    }

    const totalSku = fastCount + slowCount + deadCount;
    const totalVal = fastVal + slowVal + deadVal;
    const pct = (part: number, whole: number) =>
      whole > 0 ? Math.round((part / whole) * 1000) / 10 : 0;

    // ABC Pareto sorted descending by stock value
    valuedEntries.sort((a, b) => b.val - a.val);
    const totalPosVal = valuedEntries.reduce((s, e) => s + e.val, 0);
    let aVal = 0;
    let bVal = 0;
    let cVal = 0;
    let aCount = 0;
    let bCount = 0;
    let cCount = 0;
    let running = 0;
    const top10Abc: Array<{
      rank: number;
      description: string;
      abcClass: 'A' | 'B' | 'C';
      moveStatus: 'FAST' | 'SLOW' | 'DEAD';
      sohQty: number;
      uom: string;
      stockValue: number;
      sharePct: number;
      cumPct: number;
    }> = [];

    for (let i = 0; i < valuedEntries.length; i++) {
      const e = valuedEntries[i];
      const prevShare = totalPosVal > 0 ? running / totalPosVal : 0;
      let abcClass: 'A' | 'B' | 'C';
      if (i === 0 || prevShare < 0.8) {
        abcClass = 'A';
        aVal += e.val;
        aCount += 1;
      } else if (prevShare < 0.95) {
        abcClass = 'B';
        bVal += e.val;
        bCount += 1;
      } else {
        abcClass = 'C';
        cVal += e.val;
        cCount += 1;
      }
      running += e.val;
      if (i < 10) {
        top10Abc.push({
          rank: i + 1,
          description: e.description,
          abcClass,
          moveStatus: e.bucket,
          sohQty: e.sohFisik,
          uom: e.uom,
          stockValue: e.val,
          sharePct: pct(e.val, totalPosVal),
          cumPct: pct(running, totalPosVal),
        });
      }
    }

    const aValPct = pct(aVal, totalPosVal);
    const bValPct = pct(bVal, totalPosVal);
    const cValPct = pct(cVal, totalPosVal);

    return {
      fastCount,
      slowCount,
      deadCount,
      fastVal,
      slowVal,
      deadVal,
      totalSku,
      totalVal,
      fastSkuPct: pct(fastCount, totalSku),
      slowSkuPct: pct(slowCount, totalSku),
      deadSkuPct: pct(deadCount, totalSku),
      fastValPct: pct(fastVal, totalVal),
      slowValPct: pct(slowVal, totalVal),
      deadValPct: pct(deadVal, totalVal),
      abc: {
        aCount,
        bCount,
        cCount,
        aVal,
        bVal,
        cVal,
        valPcts: [aValPct, bValPct, cValPct],
        cumPcts: totalPosVal > 0 ? [aValPct, Math.min(100, Math.round((aValPct + bValPct) * 10) / 10), 100] : [0, 0, 0],
      },
      top10Abc,
    };
  }, [overviewData.filteredRows, appState.giTransactions, masterPartMap]);

  // International SCM SOP Analytics (Top Items, Equipment, Slow/Dead Stock, PIC Productivity)
  const scmAnalytics = useMemo(() => {
    // Pre-index equipment & invBac in O(N) to prevent O(N^2) scans
    const equipByKey = new Map<string, Equipment>();
    for (let i = 0; i < appState.masterEquip.length; i++) {
      const eq = appState.masterEquip[i];
      if (eq.unitNo) equipByKey.set(eq.unitNo.toUpperCase(), eq);
      if (eq.code) equipByKey.set(eq.code.toUpperCase(), eq);
    }
    const invBacByItem = new Map<string, (typeof overviewInvBac)[number]>();
    for (let i = 0; i < overviewInvBac.length; i++) {
      invBacByItem.set(overviewInvBac[i].itemNumber, overviewInvBac[i]);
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

    for (let i = 0; i < overviewInvHub.length; i++) {
      const row = overviewInvHub[i];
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
    overviewInvHub,
    overviewInvBac,
    overviewData.filteredTotalValue,
  ]);

  // Handlers for transactions & masters (strictly online-only via Cloud gate + atomic server sync)
  const handleSubmitGI = async (tx: GITransaction): Promise<boolean> => {
    const stampedTx: GITransaction = { ...tx, createdEpoch: Date.now() };
    const meta = buildModuleMeta(
      tx.docNumber || tx.itemNumber,
      appStateRef.current.giTransactions.length + 1,
      'CREATE'
    );
    const { nextState: syncedSnapshot, lubeChanged, fuelChanged } = syncGITransactionToState(
      appStateRef.current,
      stampedTx
    );
    const ok = await runOnlineWrite(async () => {
      await syncCreateGI(stampedTx, firebaseUser!.uid, meta, {
        modulesSync:
          lubeChanged || fuelChanged
            ? {
                lubricantData: lubeChanged ? syncedSnapshot.lubricantData : undefined,
                fuelData: fuelChanged ? syncedSnapshot.fuelData : undefined,
                moduleKey: fuelChanged ? 'fuel' : 'lubricant',
                moduleMeta: buildModuleMeta(tx.itemNumber, undefined, 'SYNC_GI'),
              }
            : undefined,
      });
      updateStateWithAudit(
        (s) => {
          const synced = syncGITransactionToState(s, stampedTx).nextState;
          return { ...synced, giTransactions: [stampedTx, ...synced.giTransactions] };
        },
        'INPUT_GI',
        tx.docNumber,
        `GI ${tx.itemNumber} (-${tx.qty} ${tx.uom}) ke ${tx.employeeName} (${tx.employeeId})`,
        undefined,
        { key: 'gi', meta }
      );
      showToast(
        `GI tersimpan & tersinkron${fuelChanged ? ' (Fuel Tank SOH)' : lubeChanged ? ' (Lubricant GST01)' : ''}: ${tx.employeeName} (${tx.employeeId}) — ${tx.qty} ${tx.uom}.`,
        'success'
      );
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
    const { nextState: syncedSnapshot, lubeChanged, fuelChanged } = syncGRTransactionToState(
      appStateRef.current,
      stampedTx
    );
    const ok = await runOnlineWrite(async () => {
      await syncCreateGR(stampedTx, firebaseUser!.uid, meta, {
        modulesSync:
          lubeChanged || fuelChanged
            ? {
                lubricantData: lubeChanged ? syncedSnapshot.lubricantData : undefined,
                fuelData: fuelChanged ? syncedSnapshot.fuelData : undefined,
                moduleKey: fuelChanged ? 'fuel' : 'lubricant',
                moduleMeta: buildModuleMeta(tx.itemNumber, undefined, 'SYNC_GR'),
              }
            : undefined,
      });
      updateStateWithAudit(
        (s) => {
          const synced = syncGRTransactionToState(s, stampedTx).nextState;
          return { ...synced, grTransactions: [stampedTx, ...synced.grTransactions] };
        },
        'INPUT_GR',
        tx.poNumber,
        `GR ${tx.itemNumber} (+${tx.qty} ${tx.uom}) SJ ${tx.suratJalan}`,
        undefined,
        { key: 'gr', meta }
      );
      showToast(
        `GR tersimpan & tersinkron${fuelChanged ? ` (Fuel ${tx.tankCode || 'GCT01'})` : lubeChanged ? ' (Lubricant GST01)' : ''}: ${tx.itemNumber} (+${tx.qty} ${tx.uom}).`,
        'success'
      );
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
          tankCode: row.tankCode || 'GFT02',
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
          tankCode: row.tankCode || 'GCT01',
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
    const isSup = isSupervisorRole(currentUser);
    const cleanEditPin = editPinInput.trim();
    if (!isSup && !cleanEditPin) {
      showToast('Masukkan PIN Adminserver (Anti-Hapus) terlebih dahulu!', 'error');
      return;
    }

    const { kind, idOrIdx, fields } = editModal;
    await runOnlineWrite(async () => {
      if (kind === 'GI') {
        const target = appStateRef.current.giTransactions.find((r) => r.id === idOrIdx);
        if (!target) return;
        const nextSub = String(fields.subinv);
        const updatedGi: GITransaction = {
          ...target,
          date: String(fields.date),
          subinv: nextSub,
          tankCode:
            normSubinv(nextSub) === 'FUEL'
              ? String(fields.tankCode || target.tankCode || 'GFT02').trim().toUpperCase()
              : undefined,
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
        const { nextState: syncedSnapshot, lubeChanged, fuelChanged } = syncGITransactionToState(
          appStateRef.current,
          updatedGi
        );
        await syncEditGI(updatedGi, firebaseUser!.uid, meta, {
          supervisorPin: isSup ? undefined : cleanEditPin,
          modulesSync:
            lubeChanged || fuelChanged
              ? {
                  lubricantData: lubeChanged ? syncedSnapshot.lubricantData : undefined,
                  fuelData: fuelChanged ? syncedSnapshot.fuelData : undefined,
                  moduleKey: fuelChanged ? 'fuel' : 'lubricant',
                  moduleMeta: buildModuleMeta(updatedGi.itemNumber, undefined, 'EDIT_SYNC_GI'),
                }
              : undefined,
        });
        updateStateWithAudit(
          (s) => {
            const synced = syncGITransactionToState(s, updatedGi).nextState;
            return {
              ...synced,
              giTransactions: synced.giTransactions.map((r) => (r.id === idOrIdx ? updatedGi : r)),
            };
          },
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
        const nextSub = String(fields.subinv);
        const updatedGr: GRTransaction = {
          ...target,
          date: String(fields.date),
          subinv: nextSub,
          tankCode:
            normSubinv(nextSub) === 'FUEL'
              ? String(fields.tankCode || target.tankCode || 'GCT01').trim().toUpperCase()
              : undefined,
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
        const { nextState: syncedSnapshot, lubeChanged, fuelChanged } = syncGRTransactionToState(
          appStateRef.current,
          updatedGr
        );
        await syncEditGR(updatedGr, firebaseUser!.uid, meta, {
          supervisorPin: isSup ? undefined : cleanEditPin,
          modulesSync:
            lubeChanged || fuelChanged
              ? {
                  lubricantData: lubeChanged ? syncedSnapshot.lubricantData : undefined,
                  fuelData: fuelChanged ? syncedSnapshot.fuelData : undefined,
                  moduleKey: fuelChanged ? 'fuel' : 'lubricant',
                  moduleMeta: buildModuleMeta(updatedGr.itemNumber, undefined, 'EDIT_SYNC_GR'),
                }
              : undefined,
        });
        updateStateWithAudit(
          (s) => {
            const synced = syncGRTransactionToState(s, updatedGr).nextState;
            return {
              ...synced,
              grTransactions: synced.grTransactions.map((r) => (r.id === idOrIdx ? updatedGr : r)),
            };
          },
          'EDIT_GR',
          updatedGr.suratJalan,
          `Update GR ${idOrIdx} -> Qty ${fields.qty}`,
          undefined,
          { key: 'gr', meta }
        );
      } else if (kind === 'PRGR') {
        if (!isSup) {
          await verifySupervisorPinOnServer(cleanEditPin);
        }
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
        const nextStateSnapshot = reconcileAllModulesByItemNumber({
          ...appStateRef.current,
          prgrList: nextPrgr,
          moduleUpdates: { ...(appStateRef.current.moduleUpdates || {}), prgr: meta },
        });
        await syncDatasetsAndMeta(nextStateSnapshot, { prgr: true }, firebaseUser!.uid);
        if (
          nextStateSnapshot.lubricantData !== appStateRef.current.lubricantData ||
          nextStateSnapshot.fuelData !== appStateRef.current.fuelData
        ) {
          await syncWorkspaceModulesData({
            lubricantData: nextStateSnapshot.lubricantData,
            fuelData: nextStateSnapshot.fuelData,
          });
        }
        updateStateWithAudit(
          (s) =>
            reconcileAllModulesByItemNumber({
              ...s,
              prgrList: nextPrgr,
            }),
          'EDIT_PRGR',
          `PRGR-${idOrIdx}`,
          `Update PR-GR Priority P${fields.priority}, QtyPO ${fields.qtyPo}`,
          undefined,
          { key: 'prgr', meta }
        );
      } else if (kind === 'ITEM') {
        if (!isSup) {
          await verifySupervisorPinOnServer(cleanEditPin);
        }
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
        const nextStateSnapshot = reconcileAllModulesByItemNumber({
          ...appStateRef.current,
          masterParts: nextParts,
          moduleUpdates: { ...(appStateRef.current.moduleUpdates || {}), itemMaster: meta },
        });
        await syncDatasetsAndMeta(nextStateSnapshot, { parts: true }, firebaseUser!.uid);
        if (
          nextStateSnapshot.lubricantData !== appStateRef.current.lubricantData ||
          nextStateSnapshot.fuelData !== appStateRef.current.fuelData
        ) {
          await syncWorkspaceModulesData({
            lubricantData: nextStateSnapshot.lubricantData,
            fuelData: nextStateSnapshot.fuelData,
          });
        }
        updateStateWithAudit(
          (s) =>
            reconcileAllModulesByItemNumber({
              ...s,
              masterParts: nextParts,
            }),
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
  const requestVoid = (type: 'GI' | 'GR' | 'TTB' | 'LUBE' | 'FUEL_REF' | 'FUEL_REC', id: string) => {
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
    const cleanPin = voidPin.trim();
    if (!cleanPin) {
      setVoidError('Masukkan PIN Adminserver (Anti-Hapus)!');
      return;
    }
    setVoidError('');
    const reason = voidReason.trim() || 'Koreksi input';
    await runOnlineWrite(async () => {
      try {
        if (voidModal.type === 'GI') {
          const meta = buildModuleMeta(voidModal.id, appStateRef.current.giTransactions.length, 'VOID');
          const target = appStateRef.current.giTransactions.find((x) => x.id === voidModal.id);
          const voidedTarget = target ? { ...target, status: 'VOID' as const } : null;
          const syncRes = voidedTarget
            ? syncGITransactionToState(appStateRef.current, voidedTarget)
            : { nextState: appStateRef.current, lubeChanged: false, fuelChanged: false };
          await syncVoidGI(voidModal.id, firebaseUser!.uid, meta, {
            supervisorPin: cleanPin,
            modulesSync:
              syncRes.lubeChanged || syncRes.fuelChanged
                ? {
                    lubricantData: syncRes.lubeChanged ? syncRes.nextState.lubricantData : undefined,
                    fuelData: syncRes.fuelChanged ? syncRes.nextState.fuelData : undefined,
                    moduleKey: syncRes.fuelChanged ? 'fuel' : 'lubricant',
                    moduleMeta: buildModuleMeta(voidModal.id, undefined, 'VOID_SYNC_GI'),
                  }
                : undefined,
          });
          updateStateWithAudit(
            (s) => {
              const curTarget = s.giTransactions.find((x) => x.id === voidModal.id);
              const synced = curTarget
                ? syncGITransactionToState(s, { ...curTarget, status: 'VOID' }).nextState
                : s;
              return {
                ...synced,
                giTransactions: synced.giTransactions.map((x) =>
                  x.id === voidModal.id ? { ...x, status: 'VOID' } : x
                ),
              };
            },
            'VOID_GI',
            voidModal.id,
            `VOID disetujui PIN Supervisor. Alasan: ${reason}`,
            undefined,
            { key: 'gi', meta }
          );
        } else if (voidModal.type === 'GR') {
          const meta = buildModuleMeta(voidModal.id, appStateRef.current.grTransactions.length, 'VOID');
          const target = appStateRef.current.grTransactions.find((x) => x.id === voidModal.id);
          const voidedTarget = target ? { ...target, status: 'VOID' as const } : null;
          const syncRes = voidedTarget
            ? syncGRTransactionToState(appStateRef.current, voidedTarget)
            : { nextState: appStateRef.current, lubeChanged: false, fuelChanged: false };
          await syncVoidGR(voidModal.id, firebaseUser!.uid, meta, {
            supervisorPin: cleanPin,
            modulesSync:
              syncRes.lubeChanged || syncRes.fuelChanged
                ? {
                    lubricantData: syncRes.lubeChanged ? syncRes.nextState.lubricantData : undefined,
                    fuelData: syncRes.fuelChanged ? syncRes.nextState.fuelData : undefined,
                    moduleKey: syncRes.fuelChanged ? 'fuel' : 'lubricant',
                    moduleMeta: buildModuleMeta(voidModal.id, undefined, 'VOID_SYNC_GR'),
                  }
                : undefined,
          });
          updateStateWithAudit(
            (s) => {
              const curTarget = s.grTransactions.find((x) => x.id === voidModal.id);
              const synced = curTarget
                ? syncGRTransactionToState(s, { ...curTarget, status: 'VOID' }).nextState
                : s;
              return {
                ...synced,
                grTransactions: synced.grTransactions.map((x) =>
                  x.id === voidModal.id ? { ...x, status: 'VOID' } : x
                ),
              };
            },
            'VOID_GR',
            voidModal.id,
            `VOID disetujui PIN Supervisor. Alasan: ${reason}`,
            undefined,
            { key: 'gr', meta }
          );
        } else if (voidModal.type === 'TTB') {
          const meta = buildModuleMeta(voidModal.id, appStateRef.current.tandaTerimaList.length, 'VOID');
          await syncVoidTandaTerima(voidModal.id, firebaseUser!.uid, meta, {
            supervisorPin: cleanPin,
          });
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
        } else if (voidModal.type === 'LUBE') {
          await verifySupervisorPinOnServer(cleanPin);
          const curLube = appStateRef.current.lubricantData || DEFAULT_LUBE_STATE;
          const targetTx = (curLube.transactions || []).find((t) => t.id === voidModal.id);
          if (!targetTx || targetTx.status === 'VOID') {
            throw new Error('Transaksi Lubricant tidak ditemukan atau sudah di-VOID.');
          }
          const linkedMainId = targetTx.id.startsWith('LINK-')
            ? targetTx.id.slice(5)
            : `LINK-${targetTx.id}`;
          const nextLube = {
            ...curLube,
            transactions: curLube.transactions.map((t) =>
              t.id === voidModal.id ? { ...t, status: 'VOID' as const } : t
            ),
          };
          const modMeta = buildModuleMeta(voidModal.id, nextLube.transactions.length, 'VOID_LUBE');
          const nextSnapshot = reconcileAllModulesByItemNumber({
            ...appStateRef.current,
            lubricantData: nextLube,
            grTransactions:
              targetTx.type === 'IN'
                ? appStateRef.current.grTransactions.map((g) =>
                    g.id === linkedMainId ? { ...g, status: 'VOID' as const } : g
                  )
                : appStateRef.current.grTransactions,
            giTransactions:
              targetTx.type === 'OUT'
                ? appStateRef.current.giTransactions.map((g) =>
                    g.id === linkedMainId ? { ...g, status: 'VOID' as const } : g
                  )
                : appStateRef.current.giTransactions,
          });
          await syncWorkspaceModulesData({
            lubricantData: nextSnapshot.lubricantData,
            moduleKey: 'lubricant',
            moduleMeta: modMeta,
          });
          if (targetTx.type === 'IN' && appStateRef.current.grTransactions.some((g) => g.id === linkedMainId && g.status !== 'VOID')) {
            await syncVoidGR(linkedMainId, firebaseUser!.uid, modMeta, { supervisorPin: cleanPin });
          } else if (targetTx.type === 'OUT' && appStateRef.current.giTransactions.some((g) => g.id === linkedMainId && g.status !== 'VOID')) {
            await syncVoidGI(linkedMainId, firebaseUser!.uid, modMeta, { supervisorPin: cleanPin });
          }
          updateStateWithAudit(
            () => nextSnapshot,
            'VOID_LUBE',
            voidModal.id,
            `VOID Lubricant (${targetTx.itemNumber}) disetujui PIN Supervisor. Alasan: ${reason}`,
            undefined,
            { key: 'lubricant', meta: modMeta }
          );
        } else if (voidModal.type === 'FUEL_REF') {
          await verifySupervisorPinOnServer(cleanPin);
          const curFuel = appStateRef.current.fuelData || DEFAULT_FUEL_STATE;
          const targetRef = (curFuel.refueling || []).find((r) => r.id === voidModal.id);
          if (!targetRef || targetRef.status === 'VOID') {
            throw new Error('Transaksi Refueling tidak ditemukan atau sudah di-VOID.');
          }
          const linkedGiId = targetRef.id.startsWith('LINK-')
            ? targetRef.id.slice(5)
            : `LINK-${targetRef.id}`;
          const tankKey = normalizeTankCode(
            resolveRefuelingTankCode(targetRef.storageLocation, targetRef.ftsNumber)
          );
          const nextFuel = {
            ...curFuel,
            tanks: (curFuel.tanks || []).map((t) =>
              normalizeTankCode(t.tankCode) === tankKey
                ? {
                    ...t,
                    sohL: Math.max(0, Math.round(((Number(t.sohL) || 0) + (Number(targetRef.qtyL) || 0)) * 100) / 100),
                  }
                : t
            ),
            refueling: curFuel.refueling.map((r) =>
              r.id === voidModal.id ? { ...r, status: 'VOID' as const } : r
            ),
          };
          const modMeta = buildModuleMeta(voidModal.id, nextFuel.refueling.length, 'VOID_FUEL_REF');
          const nextSnapshot = reconcileAllModulesByItemNumber({
            ...appStateRef.current,
            fuelData: nextFuel,
            giTransactions: appStateRef.current.giTransactions.map((g) =>
              g.id === linkedGiId ? { ...g, status: 'VOID' as const } : g
            ),
          });
          await syncWorkspaceModulesData({
            fuelData: nextSnapshot.fuelData,
            moduleKey: 'fuel',
            moduleMeta: modMeta,
          });
          if (appStateRef.current.giTransactions.some((g) => g.id === linkedGiId && g.status !== 'VOID')) {
            await syncVoidGI(linkedGiId, firebaseUser!.uid, modMeta, { supervisorPin: cleanPin });
          }
          updateStateWithAudit(
            () => nextSnapshot,
            'VOID_FUEL_REFUELING',
            voidModal.id,
            `VOID Refueling (${targetRef.equipmentNo}, +${targetRef.qtyL}L ke ${tankKey}) disetujui PIN Supervisor. Alasan: ${reason}`,
            undefined,
            { key: 'fuel', meta: modMeta }
          );
        } else if (voidModal.type === 'FUEL_REC') {
          await verifySupervisorPinOnServer(cleanPin);
          const curFuel = appStateRef.current.fuelData || DEFAULT_FUEL_STATE;
          const targetRec = (curFuel.receives || []).find((r) => r.id === voidModal.id);
          if (!targetRec || targetRec.status === 'VOID') {
            throw new Error('Transaksi Receive BBM tidak ditemukan atau sudah di-VOID.');
          }
          const linkedGrId = targetRec.id.startsWith('LINK-')
            ? targetRec.id.slice(5)
            : `LINK-${targetRec.id}`;
          const tankKey = normalizeTankCode(targetRec.storageReceive);
          const nextFuel = {
            ...curFuel,
            tanks: (curFuel.tanks || []).map((t) =>
              normalizeTankCode(t.tankCode) === tankKey
                ? {
                    ...t,
                    sohL: Math.max(0, Math.round(((Number(t.sohL) || 0) - (Number(targetRec.unloadingQtyL) || 0)) * 100) / 100),
                  }
                : t
            ),
            receives: curFuel.receives.map((r) =>
              r.id === voidModal.id ? { ...r, status: 'VOID' as const } : r
            ),
          };
          const modMeta = buildModuleMeta(voidModal.id, nextFuel.receives.length, 'VOID_FUEL_REC');
          const nextSnapshot = reconcileAllModulesByItemNumber({
            ...appStateRef.current,
            fuelData: nextFuel,
            grTransactions: appStateRef.current.grTransactions.map((g) =>
              g.id === linkedGrId ? { ...g, status: 'VOID' as const } : g
            ),
          });
          await syncWorkspaceModulesData({
            fuelData: nextSnapshot.fuelData,
            moduleKey: 'fuel',
            moduleMeta: modMeta,
          });
          if (appStateRef.current.grTransactions.some((g) => g.id === linkedGrId && g.status !== 'VOID')) {
            await syncVoidGR(linkedGrId, firebaseUser!.uid, modMeta, { supervisorPin: cleanPin });
          }
          updateStateWithAudit(
            () => nextSnapshot,
            'VOID_FUEL_RECEIVE',
            voidModal.id,
            `VOID Receive BBM (${targetRec.poNumber || targetRec.date}, -${targetRec.unloadingQtyL}L dari ${tankKey}) disetujui PIN Supervisor. Alasan: ${reason}`,
            undefined,
            { key: 'fuel', meta: modMeta }
          );
        }
        setVoidModal(null);
        showToast('Transaksi berhasil di-VOID di Cloud & stok otomatis dikembalikan.', 'success');
      } catch (err) {
        setVoidError((err as Error)?.message || 'Gagal memverifikasi atau mem-VOID transaksi.');
        throw err;
      }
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
      const {
        nextState,
        count,
        sheetUsed,
        deactivatedCount,
        uniqueSkuCount,
        issues,
        skippedCount,
        limitReached,
      } = await parseDedicatedImport(
        file,
        dataset,
        currentSnapshot,
        targetSheetName,
        effectiveDate,
        shouldSyncStart
      );

      if (issues && issues.length > 0) {
        const mergedIssues: ImportIssue[] = [...issues, ...(currentSnapshot.importIssues || [])].slice(
          0,
          300
        );
        nextState.importIssues = mergedIssues;
      }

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

      const modulesSyncPayload =
        nextState.lubricantData !== currentSnapshot.lubricantData ||
        nextState.fuelData !== currentSnapshot.fuelData
          ? {
              lubricantData:
                nextState.lubricantData !== currentSnapshot.lubricantData
                  ? nextState.lubricantData
                  : undefined,
              fuelData:
                nextState.fuelData !== currentSnapshot.fuelData ? nextState.fuelData : undefined,
            }
          : undefined;

      if (dataset === 'GR') {
        const addedRows = nextState.grTransactions.slice(0, count);
        await syncBatchCreateGR(addedRows, firebaseUser!.uid, meta, {
          modulesSync: modulesSyncPayload,
        });
      } else if (dataset === 'GI') {
        const addedRows = nextState.giTransactions.slice(0, count);
        await syncBatchCreateGI(addedRows, firebaseUser!.uid, meta, {
          modulesSync: modulesSyncPayload,
        });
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
        if (modulesSyncPayload) {
          await syncWorkspaceModulesData(modulesSyncPayload);
        }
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
      const issueNote =
        skippedCount > 0 || limitReached
          ? ` • ${skippedCount} baris dilewati/tidak terimport${limitReached ? ' (LIMIT DATA TERCAPAI)' : ''} — cek ikon lonceng!`
          : '';
      updateStateWithAudit(
        () => nextState,
        `IMPORT_${dataset}`,
        `${file.name} (${sheetUsed})`,
        `Berhasil mengimpor ${count} baris ke ${dataset} dari sheet "${sheetUsed}" per ${nextState.sohSyncDate}${extraNote}${issueNote}`,
        undefined,
        { key: modKey, meta }
      );
      showToast(
        `Import ${dataset} berhasil & tersinkron Cloud: ${count} baris per ${nextState.sohSyncDate}${extraNote}${issueNote}`,
        skippedCount > 0 || limitReached ? 'info' : 'success'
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
      state: sanitizeStateForLocalCache(appState),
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
        const restoredMerged: AppState = sanitizeStateForLocalCache({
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
              : appStateRef.current.users,
        });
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

  const handleResetAllBusinessData = async (pinInput: string): Promise<boolean> => {
    if (!isServerAdminAccount(currentUser) || !cloudIsAdmin) {
      showToast('Hanya adminserver & Cloud Admin yang diizinkan mengosongkan database Cloud.', 'error');
      return false;
    }
    const cleanPin = pinInput.trim();
    if (!cleanPin) {
      showToast('Masukkan PIN Adminserver (Anti-Hapus) terlebih dahulu!', 'error');
      return false;
    }
    return runOnlineWrite(async () => {
      const today = getTodayIsoDate();
      await syncResetAllBusinessData(today, firebaseUser!.uid, getActorLabel(), cleanPin);
      loadedChunkEpochRef.current = '';
      await clearLargeAppState();
      try {
        localStorage.removeItem('scm_last_chunk_epoch_v1');
        localStorage.removeItem(STORAGE_KEY);
      } catch {}
      setSyncDateDraft(today);
      setSyncSohStartWithOracle(true);
      const meta = buildModuleMeta('RESET_ALL_DATA', 0, 'RESET');
      try {
        localStorage.setItem('scm_last_reset_epoch_v1', String(meta.epoch));
      } catch {}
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
          readinessItems: [],
          tyreConfig: {},
          backlogOverrides: {},
          importIssues: [],
          lubricantData: undefined,
          fuelData: undefined,
        }),
        'RESET_BUSINESS_DATA',
        'ALL_DATA',
        'Seluruh data stok, PR-GR, GI, GR, Tanda Terima, Karyawan, Equipment, Readiness & Tyre dikosongkan ke 0 di Cloud',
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
      'tab-fuel': 'Laporan Fuel Management & Solar Monitoring (GCT / GFT)',
      'tab-find': 'Laporan Find Item & Kartu Stok',
      'tab-leadtime': 'Laporan Lead Time PO & SLA (Priority 1–11)',
      'tab-po-open': 'Laporan On Order / PO Open',
      'tab-gi': 'Laporan Transaksi Goods Issued (GI)',
      'tab-gr': 'Laporan Transaksi Goods Receive (GR)',
      'tab-tanda-terima': 'Tanda Terima Barang Resmi',
      'tab-monitoring': 'Laporan Monitoring SOH, PR-GR & Master',
      'tab-backlog': 'Monitoring Report Backlog (PR-GR)',
      'tab-tyre': 'Monitoring Readiness Tyre & Stock Take',
      'tab-movement': 'Material Movement & Min-Max SOP Internasional',
      'tab-readiness': 'Readiness Item List GAG (HUBWH)',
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
    setHeroMenuOpen(false);
  };

  const greetingText = getTimeGreeting(currentUser?.name);

  const tabHeaderMeta: Record<TabId, { title: string; subtitle: string }> = {
    'tab-dashboard': {
      title: 'Overview & KPI Supply Chain Management',
      subtitle: 'Monitoring Stock on Hand, Inventory Value, GR/GI, PO Open & SLA Achievement Site GAG',
    },
    'tab-lubricant': {
      title: 'Fluid & Lubricant Control Center',
      subtitle: 'Subinventory GST01 — Monitoring Fluid & Lube 2026 (STOCK vs CSG, SRP, Weekly & Monthly)',
    },
    'tab-fuel': {
      title: 'Fuel Management & Solar Monitoring',
      subtitle: '15 Tangki Site GAG (GCT/GFT) — Report Daily, Refueling Shift I/II, Receive & Fuel Ratio',
    },
    'tab-find': {
      title: 'Find Item & Kartu Stok',
      subtitle: 'Pencarian cepat part number, lokasi rak, riwayat PR-GR & transaksi',
    },
    'tab-leadtime': {
      title: 'Procurement Lead Time GR Dashboard',
      subtitle: 'Monitoring Average GR Aging & SLA Achievement based on Priority and Target Lead Time',
    },
    'tab-po-open': {
      title: 'On Order / PO Open Monitoring',
      subtitle: 'Sisa kuantitas & nilai PO berstatus OPEN yang belum diterima di gudang Site GAG',
    },
    'tab-gi': {
      title: 'Goods Issued (GI)',
      subtitle: 'Pencatatan pengeluaran barang gudang ke unit & departemen',
    },
    'tab-gr': {
      title: 'Goods Receive (GR)',
      subtitle: 'Pencatatan penerimaan barang PO di gudang Site GAG',
    },
    'tab-tanda-terima': {
      title: 'Tanda Terima Barang',
      subtitle: 'Pembuatan, verifikasi tanda tangan QR & cetak bukti tanda terima resmi',
    },
    'tab-monitoring': {
      title: 'Monitoring SOH, PR-GR & Master Data',
      subtitle: 'Kontrol akurasi fisik vs sistem Oracle, PR-GR, karyawan & equipment',
    },
    'tab-backlog': {
      title: 'Monitoring Report Backlog',
      subtitle: 'Analisis item PR-GR tertunda dan aging pengiriman',
    },
    'tab-tyre': {
      title: 'Monitoring Readiness Tyre',
      subtitle: 'Kesiapan ban per ukuran, stock take harian & matriks konsumsi Jan–Dec',
    },
    'tab-movement': {
      title: 'Material Movement & Min-Max SOP',
      subtitle: 'Analisa utilisasi GI 12 bulan berjalan & rekomendasi Min-Max standar internasional',
    },
    'tab-readiness': {
      title: 'Readiness Item List GAG',
      subtitle: 'Perbandingan khusus Subinventory HUBWH dengan Supply PR-GR & perhitungan WAIT_SRO',
    },
    'tab-reports': {
      title: 'GR & GI Reports (Print)',
      subtitle: 'Laporan resmi Goods Receive & Goods Issued siap cetak',
    },
    'tab-import': {
      title: 'Bulk Upload & Export Excel',
      subtitle: 'Import file Oracle Excel (SOH, PR-GR, Master) dan export laporan terstruktur',
    },
    'tab-security': {
      title: 'Admin, PIC & Cloud Security',
      subtitle: 'Manajemen akun operator, PIN Adminserver, akses Google Cloud & log audit',
    },
  };
  const currentTabMeta = tabHeaderMeta[activeTab] || tabHeaderMeta['tab-dashboard'];

  return (
    <div className="bg-[#f4f6f9] text-slate-900 min-h-screen flex flex-col">
      {/* TOASTS */}
      <div className="fixed bottom-4 right-4 z-[70] flex flex-col gap-2 max-w-sm pointer-events-none">
        {toasts.map((t) => {
          const styles =
            t.type === 'success'
              ? 'bg-emerald-700 border-emerald-800 text-white'
              : t.type === 'error'
                ? 'bg-rose-700 border-rose-800 text-white'
                : 'bg-[#0f2d4a] border-[#0b6bcb] text-white';
          return (
            <div
              key={t.id}
              className={`pointer-events-auto border px-4 py-2.5 rounded-lg shadow-lg text-xs font-semibold ${styles}`}
            >
              {t.msg}
            </div>
          );
        })}
      </div>

      {/* USER LOGIN GATE OVERLAY */}
      {!currentUser && (
        <div className="fixed inset-0 z-[60] bg-[#f4f6f9] flex items-center justify-center p-4 overflow-y-auto">
          <div className="bg-white border border-slate-200 rounded-xl shadow-sm max-w-md w-full overflow-hidden my-auto">
            <div className="bg-[#0f2d4a] px-6 py-5 flex items-center gap-4">
              <img
                src={SMA_LOGO_URL}
                alt="PT Samudera Mulia Abadi"
                className="w-12 h-11 object-contain bg-white rounded-lg p-1 shrink-0"
              />
              <div>
                <div className="text-[10px] font-bold tracking-wider uppercase text-sky-300">
                  Site GAG &bull; C0013W1
                </div>
                <h1 className="text-base font-bold text-white leading-tight mt-0.5">
                  Supply Chain Management
                </h1>
                <p className="text-xs text-slate-300">Samudera Mulia Abadi, PT</p>
              </div>
            </div>

            {cloudStatus === 'CONNECTED' &&
            cloudIsAdmin &&
            (cloudWorkspaceExists === false ||
              (serverOperatorCount === 0 && !serverHasSupervisorPin)) ? (
              <form
                autoComplete="off"
                onSubmit={handleBootstrapAdmin}
                className="p-6 space-y-4"
              >
                <div className="bg-sky-50 border border-sky-200 rounded-md p-3 text-xs text-sky-900">
                  <p className="font-bold">Aktivasi Adminserver Pertama Kali</p>
                  <p className="mt-1 text-[11px] leading-relaxed text-sky-800">
                    Cloud Admin terhubung ({cloudEmail}). Atur password awal untuk akun{' '}
                    <span className="font-mono font-bold">adminserver</span> dan PIN Anti-Hapus server agar sistem siap digunakan.
                  </p>
                </div>

                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Password Baru <span className="font-mono">adminserver</span> (Min. 6 karakter) *
                  </label>
                  <input
                    type="password"
                    required
                    minLength={6}
                    autoComplete="new-password"
                    value={bootstrapPass}
                    onChange={(e) => setBootstrapPass(e.target.value)}
                    placeholder="Masukkan password adminserver..."
                    className="w-full min-h-[42px] bg-white border border-slate-300 rounded-md px-3.5 py-2 text-sm text-slate-900 font-mono tracking-widest placeholder:text-slate-400 focus:outline-none focus:border-[#0b6bcb] focus:ring-1 focus:ring-[#0b6bcb]/30"
                  />
                </div>

                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1.5">
                    PIN Adminserver (Anti-Hapus, Min. 4 digit) *
                  </label>
                  <input
                    type="password"
                    required
                    minLength={4}
                    autoComplete="new-password"
                    value={bootstrapPin}
                    onChange={(e) => setBootstrapPin(e.target.value)}
                    placeholder="Masukkan PIN Anti-Hapus..."
                    className="w-full min-h-[42px] bg-white border border-slate-300 rounded-md px-3.5 py-2 text-sm text-slate-900 font-mono tracking-widest placeholder:text-slate-400 focus:outline-none focus:border-[#0b6bcb] focus:ring-1 focus:ring-[#0b6bcb]/30"
                  />
                </div>

                {loginError && (
                  <div className="bg-rose-50 border border-rose-200 text-rose-700 text-xs font-medium px-3.5 py-2.5 rounded-md">
                    {loginError}
                  </div>
                )}

                <button
                  type="submit"
                  disabled={bootstrapBusy}
                  className="w-full min-h-[42px] bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white font-semibold rounded-md transition text-sm"
                >
                  {bootstrapBusy ? 'Mengaktifkan Server...' : 'Aktifkan Adminserver & Masuk'}
                </button>

                <div className="pt-3 border-t border-slate-200 flex items-center justify-between gap-2 bg-slate-50 border border-slate-200 rounded-md px-3 py-2 text-[11px]">
                  <span className="font-semibold truncate text-emerald-700">
                    Cloud Aktif: {cloudEmail}
                  </span>
                  <button
                    type="button"
                    onClick={handleGoogleSignOut}
                    className="text-slate-500 hover:text-slate-900 font-semibold shrink-0"
                  >
                    Putus
                  </button>
                </div>
              </form>
            ) : (
              <form
                key={currentUser ? 'auth-in' : 'auth-out'}
                autoComplete="off"
                onSubmit={handleLogin}
                className="p-6 space-y-4"
              >
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Username
                  </label>
                  <input
                    type="text"
                    name="scm_login_user"
                    required
                    autoComplete="off"
                    value={loginUsername}
                    onChange={(e) => setLoginUsername(e.target.value)}
                    placeholder="Masukkan username..."
                    className="w-full min-h-[42px] bg-white border border-slate-300 rounded-md px-3.5 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none focus:border-[#0b6bcb] focus:ring-1 focus:ring-[#0b6bcb]/30"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Password
                  </label>
                  <input
                    type="password"
                    name="scm_login_pass"
                    required
                    autoComplete="new-password"
                    value={loginPin}
                    onChange={(e) => setLoginPin(e.target.value)}
                    placeholder="Masukkan password..."
                    className="w-full min-h-[42px] bg-white border border-slate-300 rounded-md px-3.5 py-2 text-sm text-slate-900 font-mono tracking-widest placeholder:text-slate-400 focus:outline-none focus:border-[#0b6bcb] focus:ring-1 focus:ring-[#0b6bcb]/30"
                  />
                </div>

                {cloudStatus !== 'CONNECTED' && (
                  <div className="bg-amber-50 border border-amber-200 text-amber-800 text-[11px] font-medium px-3 py-2 rounded-md">
                    Hubungkan Google Cloud di bawah terlebih dahulu sebelum masuk ke sistem.
                  </div>
                )}

                {loginError && (
                  <div className="bg-rose-50 border border-rose-200 text-rose-700 text-xs font-medium px-3.5 py-2.5 rounded-md">
                    {loginError}
                  </div>
                )}

                <button
                  type="submit"
                  disabled={loginBusy || cloudStatus !== 'CONNECTED'}
                  className="w-full min-h-[42px] bg-[#0b6bcb] hover:bg-[#0959a8] disabled:opacity-50 disabled:cursor-not-allowed text-white font-semibold rounded-md transition text-sm"
                >
                  {loginBusy ? 'Memverifikasi di Server...' : 'Masuk ke Sistem'}
                </button>

                <div className="pt-3 border-t border-slate-200 space-y-2">
                  {cloudStatus === 'DISCONNECTED' ? (
                    <button
                      type="button"
                      onClick={handleGoogleSignIn}
                      className="w-full min-h-[40px] px-3 rounded-md bg-white hover:bg-slate-50 border border-slate-300 text-slate-700 font-semibold text-xs transition"
                    >
                      Hubungkan Cloud SQL (Login Google HP/PC)
                    </button>
                  ) : (
                    <div className="flex items-center justify-between gap-2 bg-slate-50 border border-slate-200 rounded-md px-3 py-2 text-[11px]">
                      <span
                        className={`font-semibold truncate ${
                          cloudStatus === 'CONNECTED'
                            ? 'text-emerald-700'
                            : cloudStatus === 'UNAUTHORIZED'
                              ? 'text-rose-700'
                              : 'text-sky-700'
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
                        className="text-slate-500 hover:text-slate-900 font-semibold shrink-0"
                      >
                        Putus
                      </button>
                    </div>
                  )}
                </div>

                <div className="pt-2.5 border-t border-slate-100 text-center space-y-1.5">
                  <p className="text-[11px] font-semibold text-slate-700">
                    Pemberitahuan Akses &amp; Sinkronisasi Sistem
                  </p>
                  <p className="text-[10.5px] leading-relaxed text-slate-500">
                    Setiap akun memiliki hak akses berbeda sesuai peran kerja dan seluruh aktivitas tercatat pada jejak audit terpusat. Data tersinkronisasi otomatis lintas perangkat saat Cloud terhubung.
                  </p>
                  <p className="text-[10px] leading-relaxed text-slate-400">
                    Demi keamanan, sesi berakhir saat browser ditutup atau tidak aktif selama 1 jam. Hubungi Admin Server Warehouse Site GAG untuk pembuatan atau reset akun.
                  </p>
                </div>
              </form>
            )}
          </div>
        </div>
      )}

      {/* APP SHELL — only render heavy dashboard DOM after operator login */}
      {currentUser && (
      <div className="flex flex-col flex-1 min-h-screen relative">
        {/* SLIM DEEP NAVY TOP BAR (Reference Style) */}
        <div className="sticky top-0 z-40 h-12 bg-[#0f2d4a] text-white border-b border-white/10 px-3 sm:px-4 flex items-center justify-between gap-3 no-print">
          <div className="flex items-center gap-2.5 min-w-0">
            <button
              type="button"
              onClick={() => setSidebarOpen((v) => !v)}
              aria-label="Toggle Menu"
              className="w-8 h-8 rounded hover:bg-white/10 flex items-center justify-center text-white shrink-0 transition"
            >
              <Menu className="w-5 h-5" />
            </button>
            <img
              src={SMA_LOGO_URL}
              alt="SMA"
              className="w-7 h-6 object-contain bg-white rounded p-0.5 shrink-0"
            />
            <span className="text-sm font-semibold tracking-tight truncate">
              Samudera Mulia Abadi, PT
            </span>
            <span className="hidden md:inline text-white/35">|</span>
            <span className="hidden md:inline text-xs text-sky-200/90 font-medium truncate">
              Site GAG (C0013W1)
            </span>
          </div>

          <div className="flex items-center gap-2.5 shrink-0">
            {(() => {
              const totalRecords =
                appState.masterParts.length +
                appState.prgrList.length +
                appState.grTransactions.length +
                appState.giTransactions.length;
              const isNearLimit = totalRecords >= 20000;
              const issueList = appState.importIssues || [];
              const badgeCount = issueList.length + (isNearLimit ? 1 : 0);
              return (
                <div className="relative">
                  <button
                    type="button"
                    onClick={() => setNotifOpen((v) => !v)}
                    title="Notifikasi Sistem & Log Import"
                    className="relative w-8 h-8 rounded hover:bg-white/10 flex items-center justify-center text-sky-100 hover:text-white transition"
                  >
                    <Bell className="w-4 h-4" />
                    {badgeCount > 0 && (
                      <span className="absolute -top-0.5 -right-0.5 min-w-[16px] h-4 px-1 rounded-full bg-rose-500 text-white text-[9px] font-black flex items-center justify-center">
                        {badgeCount > 99 ? '99+' : badgeCount}
                      </span>
                    )}
                  </button>
                  {notifOpen && (
                    <div className="fixed sm:absolute right-2 sm:right-0 top-12 sm:top-10 w-[calc(100vw-1rem)] sm:w-96 max-h-[70vh] bg-white text-slate-900 border border-slate-200 rounded-xl shadow-2xl z-50 flex flex-col overflow-hidden">
                      <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between bg-slate-50">
                        <div>
                          <div className="text-xs font-extrabold text-slate-900">
                            Notifikasi Data &amp; Log Import
                          </div>
                          <div className="text-[10px] text-slate-500">
                            Total data aktif: {totalRecords.toLocaleString('id-ID')} baris
                          </div>
                        </div>
                        <div className="flex items-center gap-1.5">
                          {issueList.length > 0 && (
                            <button
                              type="button"
                              onClick={() => {
                                updateStateWithAudit(
                                  (s) => ({ ...s, importIssues: [] }),
                                  'CLEAR_IMPORT_LOG',
                                  'NOTIF',
                                  'Membersihkan log notifikasi data tidak terimport'
                                );
                              }}
                              className="px-2 py-1 rounded bg-slate-200 hover:bg-slate-300 text-[10px] font-bold text-slate-700"
                            >
                              Bersihkan
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => setNotifOpen(false)}
                            className="p-1 rounded hover:bg-slate-200 text-slate-500"
                          >
                            <X className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </div>
                      <div className="overflow-y-auto divide-y divide-slate-100 max-h-80">
                        {isNearLimit && (
                          <div className="p-3 bg-amber-50 text-amber-900 text-xs flex gap-2">
                            <AlertTriangle className="w-4 h-4 shrink-0 text-amber-600 mt-0.5" />
                            <div>
                              <div className="font-bold">Peringatan Kapasitas Data ({totalRecords.toLocaleString('id-ID')} baris)</div>
                              <p className="text-[11px] text-amber-800 mt-0.5">
                                Jumlah data sudah tinggi. Disarankan export/arsip berkala agar performa browser tetap ringan.
                              </p>
                            </div>
                          </div>
                        )}
                        {issueList.length === 0 ? (
                          <div className="p-5 text-center text-xs text-slate-500">
                            Tidak ada data gagal/dilewati saat import Excel.
                          </div>
                        ) : (
                          issueList.map((iss) => (
                            <div key={iss.id} className="p-3 text-xs hover:bg-slate-50 space-y-0.5">
                              <div className="flex items-center justify-between gap-2">
                                <span
                                  className={`px-1.5 py-0.5 rounded text-[9px] font-black uppercase ${
                                    iss.severity === 'LIMIT'
                                      ? 'bg-rose-100 text-rose-700'
                                      : iss.severity === 'ERROR'
                                        ? 'bg-red-100 text-red-700'
                                        : 'bg-amber-100 text-amber-800'
                                  }`}
                                >
                                  {iss.severity} · {iss.dataset}
                                </span>
                                <span className="text-[10px] font-mono text-slate-400">
                                  Baris #{iss.rowNo}
                                </span>
                              </div>
                              <div className="font-bold text-slate-800 truncate">
                                {iss.itemOrRef || '-'} <span className="font-normal text-slate-400">({iss.fileName})</span>
                              </div>
                              <div className="text-[11px] text-slate-600">{iss.reason}</div>
                              <div className="text-[10px] text-slate-400 font-mono">{iss.timestamp}</div>
                            </div>
                          ))
                        )}
                      </div>
                    </div>
                  )}
                </div>
              );
            })()}
            {cloudStatus === 'CONNECTED' ? (
              <span className="hidden sm:inline-flex items-center gap-1.5 text-[11px] font-medium text-emerald-300">
                <span className="w-1.5 h-1.5 rounded-full bg-emerald-400" />
                {cloudWorkspaceExists === false ? 'Cloud Ready' : 'Cloud Live'}
              </span>
            ) : (
              <button
                type="button"
                onClick={handleGoogleSignIn}
                className="px-2.5 py-1 rounded bg-amber-500 hover:bg-amber-400 text-slate-950 text-[11px] font-bold transition whitespace-nowrap"
              >
                Hubungkan Cloud
              </button>
            )}
            <div className="h-5 w-px bg-white/15 hidden sm:block" />
            <div className="flex items-center gap-2 text-xs">
              <UserIcon className="w-4 h-4 text-sky-200" />
              <span className="hidden sm:inline font-medium max-w-[140px] truncate">
                {currentUser?.name || currentUser?.username}
              </span>
            </div>
            <button
              type="button"
              onClick={handleLogout}
              title="Keluar"
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded hover:bg-white/10 text-xs font-medium text-slate-200 hover:text-white transition"
            >
              <LogOut className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">Keluar</span>
            </button>
          </div>
        </div>

        <div className="flex flex-1 min-h-0 relative">
          {sidebarOpen && (
            <div
              onClick={() => setSidebarOpen(false)}
              className="fixed inset-0 bg-slate-900/40 z-40"
            />
          )}

          {/* LEFT SIDEBAR NAVIGATION (Collapsible Drawer via Hamburger Button on ALL screens) */}
          <aside
            className={`fixed top-12 left-0 z-50 h-[calc(100vh-3rem)] w-[248px] shrink-0 bg-[#133554] text-slate-100 flex flex-col justify-between transform transition-transform duration-200 ease-out overflow-y-auto shadow-2xl no-print ${
              sidebarOpen ? 'translate-x-0' : '-translate-x-full'
            }`}
          >
            <div className="py-3 flex flex-col">
              <div className="flex items-center justify-between px-4 pb-2.5 border-b border-white/10 mb-2">
                <span className="text-xs font-semibold text-white">Menu Navigasi</span>
                <button
                  type="button"
                  onClick={() => setSidebarOpen(false)}
                  className="p-1 rounded hover:bg-white/10 text-slate-200"
                  aria-label="Tutup Menu"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>

              <nav className="space-y-4">
                <div className="space-y-0.5">
                  <div className="px-4 pb-1 text-[10px] font-semibold uppercase tracking-wider text-sky-200/60">
                    Monitoring &amp; Analisa
                  </div>
                  {[
                    { id: 'tab-dashboard' as TabId, label: 'Overview & KPI', icon: LayoutDashboard },
                    { id: 'tab-leadtime' as TabId, label: 'Lead Time GR', icon: Clock, badge: 'P1-11' },
                    { id: 'tab-po-open' as TabId, label: 'PO Open', icon: PackageOpen, badge: String(uniqueOpenPOCount) },
                    { id: 'tab-lubricant' as TabId, label: 'Lubricant GST01', icon: Droplets, badge: String((appState.lubricantData?.skus.length || 0) || invGst01.length) },
                    { id: 'tab-fuel' as TabId, label: 'Fuel Management', icon: Fuel, badge: String(appState.fuelData?.tanks.length || 0) },
                    { id: 'tab-tyre' as TabId, label: 'Monitoring Tyre', icon: CircleDot },
                    { id: 'tab-movement' as TabId, label: 'Material Movement', icon: TrendingUp },
                    { id: 'tab-readiness' as TabId, label: 'Readiness Item List', icon: ClipboardList, badge: String((appState.readinessItems || []).length) },
                    { id: 'tab-find' as TabId, label: 'Find Item & Stok', icon: Search, badge: String(appState.masterParts.length) },
                  ].map((item) => {
                    const Icon = item.icon;
                    const active = activeTab === item.id;
                    return (
                      <button
                        key={item.id}
                        type="button"
                        onClick={() => switchTab(item.id)}
                        className={`w-full px-4 py-2.5 text-[13px] flex items-center justify-between gap-2 transition text-left ${
                          active
                            ? 'bg-[#0b6bcb] text-white font-semibold'
                            : 'text-slate-200/90 hover:bg-white/8 hover:text-white font-medium'
                        }`}
                      >
                        <span className="flex items-center gap-2.5 min-w-0">
                          <Icon className="w-4 h-4 shrink-0 opacity-90" />
                          <span className="truncate">{item.label}</span>
                        </span>
                        {item.badge && (
                          <span
                            className={`text-[10px] font-mono tabular-nums px-1.5 py-0.5 rounded shrink-0 ${
                              active ? 'bg-white/20 text-white' : 'bg-white/10 text-sky-200'
                            }`}
                          >
                            {item.badge}
                          </span>
                        )}
                      </button>
                    );
                  })}
                </div>

                <div className="space-y-0.5">
                  <div className="px-4 pb-1 text-[10px] font-semibold uppercase tracking-wider text-sky-200/60">
                    Operasional Gudang
                  </div>
                  {[
                    { id: 'tab-gi' as TabId, label: 'Goods Issued (GI)', icon: ArrowUpFromLine },
                    { id: 'tab-gr' as TabId, label: 'Goods Receive (GR)', icon: ArrowDownToLine },
                    { id: 'tab-tanda-terima' as TabId, label: 'Tanda Terima', icon: FileCheck2 },
                  ].map((item) => {
                    const Icon = item.icon;
                    const active = activeTab === item.id;
                    return (
                      <button
                        key={item.id}
                        type="button"
                        onClick={() => switchTab(item.id)}
                        className={`w-full px-4 py-2.5 text-[13px] flex items-center gap-2.5 transition text-left ${
                          active
                            ? 'bg-[#0b6bcb] text-white font-semibold'
                            : 'text-slate-200/90 hover:bg-white/8 hover:text-white font-medium'
                        }`}
                      >
                        <Icon className="w-4 h-4 shrink-0 opacity-90" />
                        <span className="truncate">{item.label}</span>
                      </button>
                    );
                  })}
                </div>

                <div className="space-y-0.5">
                  <div className="px-4 pb-1 text-[10px] font-semibold uppercase tracking-wider text-sky-200/60">
                    Master &amp; Sistem
                  </div>
                  {[
                    { id: 'tab-monitoring' as TabId, label: 'Stok & Master Data', icon: Database },
                    { id: 'tab-backlog' as TabId, label: 'Monitoring Backlog', icon: AlertTriangle },
                    { id: 'tab-reports' as TabId, label: 'Reports (Print)', icon: Printer },
                    { id: 'tab-import' as TabId, label: 'Bulk Upload / Export', icon: FileSpreadsheet },
                    ...(isAdminOnly
                      ? [{ id: 'tab-security' as TabId, label: 'Admin & Cloud', icon: ShieldCheck }]
                      : []),
                  ].map((item) => {
                    const Icon = item.icon;
                    const active = activeTab === item.id;
                    return (
                      <button
                        key={item.id}
                        type="button"
                        onClick={() => switchTab(item.id)}
                        className={`w-full px-4 py-2.5 text-[13px] flex items-center gap-2.5 transition text-left ${
                          active
                            ? 'bg-[#0b6bcb] text-white font-semibold'
                            : 'text-slate-200/90 hover:bg-white/8 hover:text-white font-medium'
                        }`}
                      >
                        <Icon className="w-4 h-4 shrink-0 opacity-90" />
                        <span className="truncate">{item.label}</span>
                      </button>
                    );
                  })}
                </div>

                <div className="px-3 pt-2">
                  <button
                    type="button"
                    onClick={() => {
                      setGoLiveGuideOpen(true);
                      setSidebarOpen(false);
                    }}
                    className="w-full px-3 py-2 rounded-lg bg-white/10 hover:bg-white/20 text-sky-100 hover:text-white text-xs font-bold flex items-center gap-2 transition"
                  >
                    <BookOpen className="w-4 h-4 shrink-0 text-sky-300" />
                    <span className="truncate">Panduan Go-Live (PDF)</span>
                  </button>
                </div>
              </nav>
            </div>

            <div className="px-4 py-3 border-t border-white/10 space-y-1.5 text-[11px] text-sky-100/75">
              <div className="flex items-center justify-between">
                <span>Role</span>
                <span className="font-semibold text-white">{currentUser?.role || 'GUEST'}</span>
              </div>
              <div className="flex items-center justify-between">
                <span>PIN Anti-Hapus</span>
                <span className="font-semibold text-emerald-300">Aktif</span>
              </div>
              <div className="flex items-center justify-between">
                <span>Sync SOH</span>
                <span className="font-mono text-white tabular-nums">{appState.sohSyncDate}</span>
              </div>
            </div>
          </aside>

          {/* RIGHT WORKSPACE */}
          <div className="flex-1 flex flex-col min-w-0 bg-[#f4f6f9]">
            {/* UNIFIED STICKY (FREEZE TOP ROW) TEAM PHOTO HERO BANNER FOR ALL TABS */}
            <header className="sticky top-12 z-30 px-4 sm:px-6 pt-2.5 pb-1.5 bg-[#f4f6f9]/95 backdrop-blur-xs no-print">
              <div
                className={`relative rounded-xl border border-slate-300/80 bg-[#0b1222] shadow-sm flex flex-col justify-between ${
                  activeTab === 'tab-dashboard'
                    ? 'min-h-[108px] sm:min-h-[120px]'
                    : 'min-h-[92px] sm:min-h-[102px]'
                }`}
              >
                {/* Clipped Background Layer (Photo + Gradient Scrim + Bottom Gold Bar) */}
                <div className="absolute inset-0 rounded-xl overflow-hidden pointer-events-none">
                  {crewPhoto && (
                    <img
                      src={crewPhoto}
                      alt="Tim PT Samudera Mulia Abadi"
                      referrerPolicy="no-referrer"
                      className="absolute inset-0 w-full h-full object-cover object-center"
                    />
                  )}
                  <div
                    className="absolute inset-0"
                    style={{
                      background:
                        'linear-gradient(90deg, rgba(11,18,34,0.94) 0%, rgba(11,18,34,0.82) 44%, rgba(11,18,34,0.42) 76%, rgba(11,18,34,0.22) 100%)',
                    }}
                  />
                  <div className="absolute bottom-0 left-0 right-0 h-[3px] flex">
                    <div className="h-full w-2/5 bg-yellow-400" />
                    <div className="h-full w-1/4 bg-amber-500/80" />
                    <div className="h-full flex-1 bg-white/15" />
                  </div>
                </div>

                {/* Clean 3-Dots Action Menu (Export PPT, Cetak, Foto Tim) */}
                <div className="absolute top-2.5 right-2.5 z-30">
                  <button
                    type="button"
                    onClick={() => setHeroMenuOpen((v) => !v)}
                    title="Menu Aksi (Export PPT, Cetak, Foto Tim)"
                    aria-label="Menu Aksi"
                    className="w-8 h-8 rounded-lg bg-slate-950/75 hover:bg-slate-900 border border-white/25 text-white flex items-center justify-center backdrop-blur-xs shadow-sm transition"
                  >
                    <MoreVertical className="w-4 h-4" />
                  </button>

                  <input
                    id="hero-crew-photo-input"
                    type="file"
                    accept="image/*"
                    onChange={handleCrewPhotoUpload}
                    className="hidden"
                  />
                  {heroMenuOpen && (
                    <>
                      <div
                        className="fixed inset-0 z-20"
                        onClick={() => setHeroMenuOpen(false)}
                      />
                      <div className="relative z-30 mt-1.5 w-48 ml-auto -mr-0.5 rounded-xl bg-white border border-slate-200 shadow-xl py-1.5 text-xs overflow-hidden">
                        <button
                          type="button"
                          onClick={() => {
                            setHeroMenuOpen(false);
                            setPptModalOpen(true);
                          }}
                          className="w-full px-3.5 py-2.5 flex items-center gap-2.5 text-left font-bold text-slate-800 hover:bg-amber-50 hover:text-amber-800 transition"
                        >
                          <Presentation className="w-4 h-4 text-amber-600 shrink-0" />
                          <span>Export PPT (.pptx)</span>
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setHeroMenuOpen(false);
                            handlePrintCurrentView();
                          }}
                          className="w-full px-3.5 py-2.5 flex items-center gap-2.5 text-left font-bold text-slate-800 hover:bg-slate-100 transition"
                        >
                          <Printer className="w-4 h-4 text-slate-600 shrink-0" />
                          <span>Cetak Halaman</span>
                        </button>
                        {!isViewer && (
                          <button
                            type="button"
                            onClick={() => {
                              setHeroMenuOpen(false);
                              (document.getElementById('hero-crew-photo-input') as HTMLInputElement | null)?.click();
                            }}
                            className="w-full px-3.5 py-2.5 flex items-center gap-2.5 text-left font-bold text-slate-800 hover:bg-sky-50 hover:text-[#0b6bcb] transition"
                          >
                            <Camera className="w-4 h-4 text-[#0b6bcb] shrink-0" />
                            <span>Ganti Foto Tim</span>
                          </button>
                        )}
                      </div>
                    </>
                  )}
                </div>

                {/* Main Hero Content (padded right so Greeting Card never overlaps 3-dots) */}
                <div className="relative z-10 flex flex-col md:flex-row md:items-end justify-between gap-2.5 px-4 sm:px-5 pt-3.5 pb-3 pr-14 sm:pr-14">
                  {/* Left Brand + Dynamic Tab Title */}
                  <div className="flex items-center gap-3 min-w-0">
                    <div className="w-10 h-10 sm:w-11 sm:h-11 rounded-xl bg-white p-1 shadow-md flex items-center justify-center shrink-0">
                      <img
                        src={SMA_LOGO_URL}
                        alt="SMA Logo"
                        className="w-full h-full object-contain"
                      />
                    </div>
                    <div className="min-w-0">
                      <h1 className="text-sm sm:text-lg font-black text-white tracking-tight leading-tight drop-shadow-xs truncate">
                        {activeTab === 'tab-dashboard'
                          ? 'MONITORING & REPORTING WH (C0013W1)'
                          : currentTabMeta.title.toUpperCase()}
                      </h1>
                      <p className="text-[11px] sm:text-xs font-medium text-slate-200 leading-tight mt-0.5 truncate">
                        {activeTab === 'tab-dashboard'
                          ? 'PT Samudera Mulia Abadi'
                          : currentTabMeta.subtitle}
                      </p>
                    </div>
                  </div>

                  {/* Bottom-Right Greeting & Cloud Status Card (clear of 3-dots button) */}
                  <div className="self-end md:self-auto bg-slate-950/75 border border-white/15 backdrop-blur-xs rounded-lg px-3 py-1.5 text-right space-y-0.5 shrink-0">
                    <div className="flex items-center justify-end gap-1.5">
                      <span className="text-[10px] font-extrabold text-yellow-400 tracking-wide uppercase">
                        {greetingText}
                      </span>
                      {isCloudLive ? (
                        <span className="px-1.5 py-0.5 rounded bg-emerald-500/20 border border-emerald-400/40 text-emerald-300 text-[9px] font-bold">
                          Cloud Live
                        </span>
                      ) : (
                        <button
                          type="button"
                          onClick={handleGoogleSignIn}
                          className="px-1.5 py-0.5 rounded bg-amber-500/25 hover:bg-amber-500/40 border border-amber-400/50 text-amber-200 text-[9px] font-bold transition"
                        >
                          Hubungkan Cloud
                        </button>
                      )}
                      {activeTab !== 'tab-dashboard' && (
                        <button
                          type="button"
                          onClick={() => window.location.reload()}
                          title="Refresh Data"
                          className="p-0.5 rounded hover:bg-white/15 text-sky-300 transition"
                        >
                          <RefreshCw className="w-3 h-3" />
                        </button>
                      )}
                    </div>
                    <div className="text-[10px] font-bold text-white leading-tight">
                      Karyawan PT Samudera Mulia Abadi–Site GAG
                    </div>
                    <div className="text-[9px] sm:text-[10px] leading-tight">
                      <span className="text-yellow-300 font-semibold">
                        PT Samudera Mulia Abadi - Luar Biasa
                      </span>
                      <span className="text-slate-400 mx-1.5">&bull;</span>
                      <span className="text-slate-200 font-mono">
                        SOH: {appState.sohSyncDate}
                      </span>
                    </div>
                  </div>
                </div>
              </div>
            </header>

            {/* MAIN WORKSPACE */}
            <main id="printable-area" className="flex-1 px-4 sm:px-6 py-4 space-y-4">
              {!isOnlineWriteReady && currentUser && (
                <div className="bg-rose-50 border border-rose-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3 text-xs no-print">
                  <div className="space-y-0.5">
                    <div className="font-bold text-rose-800 uppercase tracking-wider text-[11px]">
                      Mode Terkunci (Offline / Cloud Belum Terhubung)
                    </div>
                    <div className="text-rose-700 font-medium">
                      {offlineReason}
                    </div>
                  </div>
                  {!firebaseUser && browserOnline && (
                    <button
                      type="button"
                      onClick={handleGoogleSignIn}
                      className="min-h-[34px] px-3.5 py-1.5 rounded-md bg-[#0b6bcb] hover:bg-[#0959a8] text-white font-semibold text-xs shrink-0"
                    >
                      Hubungkan Cloud Google
                    </button>
                  )}
                </div>
              )}
            {/* TAB 1: OVERVIEW & INTERNATIONAL SCM SOP DASHBOARD */}
            {activeTab === 'tab-dashboard' && (
              <section className="space-y-4">
                {/* CLEAN PARAMETERS FILTER STRIP (Reference Style) */}
                <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-xs space-y-3">
                  <div className="text-xs font-bold text-slate-800">Parameters</div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-12 gap-3 items-end">
                    <div className="lg:col-span-2">
                      <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                        Mode Tanggal
                      </label>
                      <select
                        value={dashDateMode}
                        onChange={(e) => setDashDateMode(e.target.value as 'all' | 'single' | 'range')}
                        className="w-full min-h-[38px] bg-white border border-slate-300 rounded-md px-3 text-xs font-medium text-slate-800 focus:outline-none focus:border-[#0b6bcb]"
                      >
                        <option value="all">All Dates</option>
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
                      <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                        Material / Item / PO / Unit
                      </label>
                      <input
                        type="text"
                        value={dashMaterialSearch}
                        onChange={(e) => setDashMaterialSearch(e.target.value)}
                        placeholder="Cari PN, deskripsi, PO, unit..."
                        className="w-full min-h-[38px] bg-white border border-slate-300 rounded-md px-3 text-xs font-medium text-slate-800 placeholder:text-slate-400 focus:outline-none focus:border-[#0b6bcb] focus:ring-1 focus:ring-[#0b6bcb]/30"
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
                        className="w-full min-h-[38px] px-3 rounded-md bg-slate-100 hover:bg-slate-200 border border-slate-300 text-xs font-semibold text-slate-700 transition"
                      >
                        Reset
                      </button>
                    </div>
                  </div>

                  {dashDateMode === 'single' && (
                    <div className="flex flex-wrap items-center gap-3 pt-1 border-t border-slate-200">
                      <span className="text-[11px] font-bold text-slate-500">Tanggal Proses:</span>
                      <input
                        type="date"
                        value={dashSingleDate}
                        onChange={(e) => setDashSingleDate(e.target.value)}
                        className="min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs font-bold text-slate-900"
                      />
                    </div>
                  )}

                  {dashDateMode === 'range' && (
                    <div className="flex flex-wrap items-center gap-3 pt-1 border-t border-slate-200">
                      <span className="text-[11px] font-bold text-slate-500">Rentang Tanggal:</span>
                      <input
                        type="date"
                        value={dashStartDate}
                        onChange={(e) => setDashStartDate(e.target.value)}
                        className="min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs font-bold text-slate-900"
                      />
                      <span className="text-xs text-slate-500">s/d</span>
                      <input
                        type="date"
                        value={dashEndDate}
                        onChange={(e) => setDashEndDate(e.target.value)}
                        className="min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs font-bold text-slate-900"
                      />
                    </div>
                  )}
                </div>

                {/* SUMMARY METADATA & STATUS LEGEND BAR */}
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 px-1 text-xs text-slate-500">
                  <div>
                    <span className="font-bold text-slate-900 tabular-nums">{overviewData.totalSku.toLocaleString('id-ID')}</span> dari{' '}
                    <span className="font-bold text-slate-900 tabular-nums">{overviewData.totalAllSku.toLocaleString('id-ID')}</span> SKU ON Oracle / Received
                    {appState.sohSourceRowCount && appState.sohSourceRowCount !== overviewData.totalAllSku && (
                      <span className="text-amber-700 font-semibold">
                        {' '}
                        (dari {appState.sohSourceRowCount.toLocaleString('id-ID')} baris Excel multi-lokasi)
                      </span>
                    )}{' '}
                    &bull;{' '}
                    <span className="font-bold text-slate-900 tabular-nums">
                      {dashFilteredGR.length + dashFilteredGI.length}
                    </span>{' '}
                    transaksi &bull; Standar SOP SCM International (SCOR / ISO)
                  </div>
                  <div className="flex flex-wrap items-center gap-3 text-[11px]">
                    <span className="text-slate-500">Status SOH:</span>
                    <span className="flex items-center gap-1.5 text-slate-700">
                      <span className="w-2 h-2 rounded-full bg-emerald-400 inline-block" /> BALANCE
                    </span>
                    <span className="flex items-center gap-1.5 text-slate-700">
                      <span className="w-2 h-2 rounded-full bg-amber-400 inline-block" /> PLUS (+)
                    </span>
                    <span className="flex items-center gap-1.5 text-slate-700">
                      <span className="w-2 h-2 rounded-full bg-rose-400 inline-block" /> MINUS (&minus;)
                    </span>
                  </div>
                </div>

                {/* ALERT STRIP: IMPORT ISSUES OR DATA LIMIT */}
                {(() => {
                  const totalRec =
                    appState.masterParts.length +
                    appState.prgrList.length +
                    appState.grTransactions.length +
                    appState.giTransactions.length;
                  const issueLen = (appState.importIssues || []).length;
                  const nearLimit = totalRec >= 20000;
                  if (!issueLen && !nearLimit) return null;
                  return (
                    <div
                      onClick={() => setNotifOpen(true)}
                      className="cursor-pointer bg-amber-50 hover:bg-amber-100 border border-amber-300 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-900 transition"
                    >
                      <div className="flex items-center gap-2 font-semibold">
                        <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                        <span>
                          {nearLimit
                            ? `Peringatan kapasitas: ${totalRec.toLocaleString('id-ID')} baris tersimpan di sistem. `
                            : ''}
                          {issueLen > 0
                            ? `${issueLen} catatan data dilewati/tidak terimport saat upload Excel.`
                            : ''}
                        </span>
                      </div>
                      <span className="text-[11px] font-extrabold text-amber-800 underline">
                        Lihat Log Notifikasi &rarr;
                      </span>
                    </div>
                  );
                })()}

                {/* 6 COMPACT SINGLE-ROW KPI CARDS + VALUATION ANALYTICS STRIP */}
                {(() => {
                  const openPoVal = openLines.reduce((s, l) => s + (Number(l.openValue) || 0), 0);
                  const overduePoCount = openLines.filter((l) => l.actualLeadDays > l.targetDays).length;
                  const discRiskVal = overviewData.filteredRows.reduce(
                    (s, r) => s + Math.abs(r.discSoh) * (Number(r.unitValue) || 0),
                    0
                  );
                  const grValTotal = dashFilteredGR.reduce((s, g) => {
                    const p = masterPartMap.get(String(g.itemNumber || '').trim().toUpperCase());
                    return s + (Number(g.price) > 0 ? Number(g.price) : (Number(g.qty) || 0) * (Number(p?.unitValue) || 0));
                  }, 0);
                  const giValTotal = dashFilteredGI.reduce((s, g) => {
                    const p = masterPartMap.get(String(g.itemNumber || '').trim().toUpperCase());
                    return s + (Number(g.qty) || 0) * (Number(p?.unitValue) || 0);
                  }, 0);
                  const avgValPerSku = overviewData.totalSku ? overviewData.filteredTotalValue / overviewData.totalSku : 0;
                  const bacVal = overviewData.subSummaries.find((x) => x.code === 'BACKLOG')?.value || 0;
                  const bacSku = overviewData.subSummaries.find((x) => x.code === 'BACKLOG')?.skuCount || 0;

                  return (
                    <div className="space-y-2">
                      {/* Row 1: 6 Core Operational KPIs in 1 tight horizontal row */}
                      <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2">
                        <div
                          onClick={() => switchTab('tab-find')}
                          className="bg-white hover:border-[#0b6bcb]/60 cursor-pointer border border-slate-200 rounded-lg px-2.5 py-2 shadow-xs flex items-center gap-2 transition min-w-0"
                        >
                          <div className="w-8 h-8 rounded-full bg-[#1f8ce6] text-white flex items-center justify-center shrink-0">
                            <Package className="w-4 h-4" />
                          </div>
                          <div className="min-w-0">
                            <div className="text-[10px] font-bold text-slate-500 uppercase truncate">Stock on Hand</div>
                            <div className="text-base font-black text-slate-900 tabular-nums leading-tight truncate">
                              {overviewData.totalSohQty.toLocaleString('id-ID')}
                            </div>
                            <div className="text-[10px] text-slate-500 truncate">{overviewData.totalSku} SKU aktif</div>
                          </div>
                        </div>

                        <div className="bg-white border border-slate-200 rounded-lg px-2.5 py-2 shadow-xs flex items-center gap-2 min-w-0">
                          <div className="w-8 h-8 rounded-full bg-[#22a559] text-white flex items-center justify-center shrink-0">
                            <DollarSign className="w-4 h-4" />
                          </div>
                          <div className="min-w-0">
                            <div className="text-[10px] font-bold text-slate-500 uppercase truncate">Inventory Value</div>
                            <div className="text-base font-black text-slate-900 tabular-nums leading-tight truncate">
                              {formatCompactIDR(overviewData.filteredTotalValue)}
                            </div>
                            <div className="text-[10px] text-emerald-700 font-semibold truncate">
                              Avg {formatCompactIDR(avgValPerSku)}/SKU
                            </div>
                          </div>
                        </div>

                        <div className="bg-white border border-slate-200 rounded-lg px-2.5 py-2 shadow-xs flex items-center gap-2 min-w-0">
                          <div className="w-8 h-8 rounded-full bg-[#d96b1b] text-white flex items-center justify-center shrink-0">
                            <Activity className="w-4 h-4" />
                          </div>
                          <div className="min-w-0">
                            <div className="text-[10px] font-bold text-slate-500 uppercase truncate">Arus GR / GI</div>
                            <div className="text-base font-black text-slate-900 tabular-nums leading-tight truncate">
                              {dashFilteredGR.length + dashFilteredGI.length} Tx
                            </div>
                            <div className="text-[10px] text-slate-500 truncate">
                              {formatCompactIDR(grValTotal)} / {formatCompactIDR(giValTotal)}
                            </div>
                          </div>
                        </div>

                        <div
                          onClick={() => switchTab('tab-po-open')}
                          className="bg-white hover:border-teal-500/60 cursor-pointer border border-slate-200 rounded-lg px-2.5 py-2 shadow-xs flex items-center gap-2 transition min-w-0"
                        >
                          <div className="w-8 h-8 rounded-full bg-[#0d9488] text-white flex items-center justify-center shrink-0">
                            <Hourglass className="w-4 h-4" />
                          </div>
                          <div className="min-w-0">
                            <div className="text-[10px] font-bold text-slate-500 uppercase truncate">PO Open</div>
                            <div className="text-base font-black text-slate-900 tabular-nums leading-tight truncate">
                              {uniqueOpenPOCount.toLocaleString('id-ID')} PO
                            </div>
                            <div className="text-[10px] text-teal-700 font-semibold truncate">
                              {formatCompactIDR(openPoVal)}
                            </div>
                          </div>
                        </div>

                        <div
                          onClick={() => switchTab('tab-leadtime')}
                          className="bg-white hover:border-purple-500/60 cursor-pointer border border-slate-200 rounded-lg px-2.5 py-2 shadow-xs flex items-center gap-2 transition min-w-0"
                        >
                          <div className="w-8 h-8 rounded-full bg-[#7c3aed] text-white flex items-center justify-center shrink-0">
                            <Clock className="w-4 h-4" />
                          </div>
                          <div className="min-w-0">
                            <div className="text-[10px] font-bold text-slate-500 uppercase truncate">SLA OTIF</div>
                            <div className="text-base font-black text-slate-900 tabular-nums leading-tight truncate">
                              {ltSummary.achievePct}%
                            </div>
                            <div className="text-[10px] text-purple-700 font-semibold truncate">
                              Avg {ltSummary.avgDays} Hari
                            </div>
                          </div>
                        </div>

                        <div
                          onClick={() => switchTab('tab-monitoring')}
                          className="bg-white hover:border-rose-500/60 cursor-pointer border border-slate-200 rounded-lg px-2.5 py-2 shadow-xs flex items-center gap-2 transition min-w-0"
                        >
                          <div className="w-8 h-8 rounded-full bg-[#c62828] text-white flex items-center justify-center shrink-0">
                            <CheckCircle2 className="w-4 h-4" />
                          </div>
                          <div className="min-w-0">
                            <div className="text-[10px] font-bold text-slate-500 uppercase truncate">Stock Health</div>
                            <div className="text-base font-black text-slate-900 tabular-nums leading-tight truncate">
                              {overviewData.healthPct}%
                            </div>
                            <div className="text-[10px] text-rose-700 font-semibold truncate">
                              {overviewData.minusCount} MIN &bull; {scmAnalytics.deadStockCount} Dead
                            </div>
                          </div>
                        </div>
                      </div>

                      {/* Row 1B: Compact Valuation & Capital Risk Strip (excl. Lubricant & Oil GST01) */}
                      <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                        <div
                          onClick={() => switchTab('tab-monitoring')}
                          className="cursor-pointer bg-white hover:border-orange-300 border border-orange-200 rounded-lg px-2.5 py-2 min-w-0 transition"
                        >
                          <div className="text-[10px] font-bold text-orange-700 uppercase truncate">Discrepancy Risk</div>
                          <div className="text-sm font-black text-slate-900 tabular-nums truncate">
                            {formatCompactIDR(discRiskVal)}
                          </div>
                          <div className="text-[10px] text-slate-500 truncate">
                            {overviewData.plusCount + overviewData.minusCount} SKU selisih SOH
                          </div>
                        </div>

                        <div
                          onClick={() => switchTab('tab-po-open')}
                          className="cursor-pointer bg-white hover:border-sky-300 border border-sky-200 rounded-lg px-2.5 py-2 min-w-0 transition"
                        >
                          <div className="text-[10px] font-bold text-sky-700 uppercase truncate">Inbound In-Transit</div>
                          <div className="text-sm font-black text-slate-900 tabular-nums truncate">
                            {formatCompactIDR(openPoVal)}
                          </div>
                          <div className="text-[10px] text-slate-500 truncate">
                            {overduePoCount} line overdue SLA
                          </div>
                        </div>

                        <div
                          onClick={() => switchTab('tab-backlog')}
                          className="cursor-pointer bg-white hover:border-indigo-300 border border-indigo-200 rounded-lg px-2.5 py-2 min-w-0 transition"
                        >
                          <div className="text-[10px] font-bold text-indigo-700 uppercase truncate">Backlog Valuation</div>
                          <div className="text-sm font-black text-slate-900 tabular-nums truncate">
                            {formatCompactIDR(bacVal)}
                          </div>
                          <div className="text-[10px] text-slate-500 truncate">
                            {bacSku} SKU Subinv BACKLOG
                          </div>
                        </div>
                      </div>
                    </div>
                  );
                })()}

                {/* ROW 2: FAST / SLOW / DEAD STOCK & ABC PARETO (Excl. Lubricant & Oil / GST01) */}
                <div className="grid grid-cols-1 xl:grid-cols-12 gap-4">
                  <div className="xl:col-span-7 bg-white border border-slate-200 rounded-lg p-5 space-y-4">
                    <div className="flex flex-wrap items-start justify-between gap-2">
                      <div>
                        <h3 className="text-sm font-extrabold text-slate-900">
                          Fast / Slow / Dead Stock: % SKU vs % Value
                        </h3>
                        <p className="text-xs text-slate-500 mt-0.5">
                          Distribusi pergerakan stok HUBWH &amp; BACKLOG (tidak termasuk Lubricant &amp; Oil GST01).
                        </p>
                      </div>
                      <span className="text-[11px] font-mono text-slate-500 bg-slate-100 px-2.5 py-1 rounded">
                        {stockMovingAndAbc.totalSku.toLocaleString('id-ID')} SKU &bull; {formatCompactIDR(stockMovingAndAbc.totalVal)}
                      </span>
                    </div>

                    <div className="grid grid-cols-3 gap-2">
                      <div className="rounded-lg border border-teal-200 bg-teal-50/70 p-2.5 min-w-0">
                        <div className="flex items-center justify-between">
                          <span className="text-[11px] font-bold text-teal-800 uppercase">Fast Moving</span>
                          <span className="text-[11px] font-extrabold text-teal-700 tabular-nums">
                            {stockMovingAndAbc.fastSkuPct.toFixed(1)}%
                          </span>
                        </div>
                        <div className="text-xl font-black text-slate-900 tabular-nums mt-1">
                          {stockMovingAndAbc.fastCount.toLocaleString('id-ID')} SKU
                        </div>
                        <div className="text-[11px] font-mono text-teal-800 mt-0.5 tabular-nums">
                          {formatCompactIDR(stockMovingAndAbc.fastVal)} ({stockMovingAndAbc.fastValPct.toFixed(1)}%)
                        </div>
                      </div>

                      <div className="rounded-lg border border-amber-200 bg-amber-50/70 p-2.5 min-w-0">
                        <div className="flex items-center justify-between">
                          <span className="text-[11px] font-bold text-amber-800 uppercase">Slow Moving</span>
                          <span className="text-[11px] font-extrabold text-amber-700 tabular-nums">
                            {stockMovingAndAbc.slowSkuPct.toFixed(1)}%
                          </span>
                        </div>
                        <div className="text-xl font-black text-slate-900 tabular-nums mt-1">
                          {stockMovingAndAbc.slowCount.toLocaleString('id-ID')} SKU
                        </div>
                        <div className="text-[11px] font-mono text-amber-800 mt-0.5 tabular-nums">
                          {formatCompactIDR(stockMovingAndAbc.slowVal)} ({stockMovingAndAbc.slowValPct.toFixed(1)}%)
                        </div>
                      </div>

                      <div className="rounded-lg border border-rose-200 bg-rose-50/70 p-2.5 min-w-0">
                        <div className="flex items-center justify-between">
                          <span className="text-[11px] font-bold text-rose-800 uppercase">Dead Stock</span>
                          <span className="text-[11px] font-extrabold text-rose-700 tabular-nums">
                            {stockMovingAndAbc.deadSkuPct.toFixed(1)}%
                          </span>
                        </div>
                        <div className="text-xl font-black text-slate-900 tabular-nums mt-1">
                          {stockMovingAndAbc.deadCount.toLocaleString('id-ID')} SKU
                        </div>
                        <div className="text-[11px] font-mono text-rose-800 mt-0.5 tabular-nums">
                          {formatCompactIDR(stockMovingAndAbc.deadVal)} ({stockMovingAndAbc.deadValPct.toFixed(1)}%)
                        </div>
                      </div>
                    </div>

                    <div className="h-36">
                      <FastSlowDeadBarChart
                        fastSkuPct={stockMovingAndAbc.fastSkuPct}
                        slowSkuPct={stockMovingAndAbc.slowSkuPct}
                        deadSkuPct={stockMovingAndAbc.deadSkuPct}
                        fastValPct={stockMovingAndAbc.fastValPct}
                        slowValPct={stockMovingAndAbc.slowValPct}
                        deadValPct={stockMovingAndAbc.deadValPct}
                      />
                    </div>
                  </div>

                  <div className="xl:col-span-5 bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between space-y-3">
                    <div>
                      <h3 className="text-sm font-extrabold text-slate-900">
                        Klasifikasi ABC (Pareto Value)
                      </h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        Kelas A (&le;80% nilai stok), Kelas B (80&ndash;95%), Kelas C (&gt;95%) tanpa Lubricant &amp; Oil.
                      </p>
                    </div>
                    <div className="h-44">
                      <AbcParetoChart
                        valPcts={stockMovingAndAbc.abc.valPcts}
                        cumPcts={stockMovingAndAbc.abc.cumPcts}
                      />
                    </div>
                    <div className="grid grid-cols-3 gap-2 text-[11px] pt-2 border-t border-slate-200">
                      <div className="text-center">
                        <div className="font-bold text-blue-900">A ({stockMovingAndAbc.abc.aCount} SKU)</div>
                        <div className="font-mono text-slate-600 tabular-nums">{formatCompactIDR(stockMovingAndAbc.abc.aVal)}</div>
                      </div>
                      <div className="text-center">
                        <div className="font-bold text-teal-800">B ({stockMovingAndAbc.abc.bCount} SKU)</div>
                        <div className="font-mono text-slate-600 tabular-nums">{formatCompactIDR(stockMovingAndAbc.abc.bVal)}</div>
                      </div>
                      <div className="text-center">
                        <div className="font-bold text-amber-800">C ({stockMovingAndAbc.abc.cCount} SKU)</div>
                        <div className="font-mono text-slate-600 tabular-nums">{formatCompactIDR(stockMovingAndAbc.abc.cVal)}</div>
                      </div>
                    </div>
                  </div>
                </div>

                {/* ROW 2A: TOP 10 KLASIFIKASI ABC (PARETO VALUE) BY DESCRIPTION */}
                <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
                  <div className="flex flex-wrap items-start justify-between gap-2">
                    <div>
                      <h3 className="text-sm font-extrabold text-slate-900">
                        Top 10 Klasifikasi ABC (Pareto Value)
                      </h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        10 material dengan nilai stok tertinggi berdasarkan <strong className="text-slate-700">Description</strong> (tanpa Item Number &amp; tanpa Lubricant &amp; Oil GST01).
                      </p>
                    </div>
                    <span className="text-[11px] font-bold text-blue-900 bg-blue-50 border border-blue-200 rounded-md px-2.5 py-1">
                      Fokus Audit Kelas A &le; 80% Nilai
                    </span>
                  </div>

                  <div className="overflow-x-auto border border-slate-200 rounded-lg">
                    <table className="w-full border-collapse text-xs tabular-nums min-w-[700px]">
                      <thead className="bg-[#0f2d4a] text-white">
                        <tr>
                          <th className="py-2 px-2.5 text-center font-bold w-12">No</th>
                          <th className="py-2 px-3 text-left font-bold">Description</th>
                          <th className="py-2 px-2.5 text-center font-bold w-24">Kelas ABC</th>
                          <th className="py-2 px-2.5 text-center font-bold w-28">Status Moving</th>
                          <th className="py-2 px-3 text-right font-bold w-28">SOH Qty</th>
                          <th className="py-2 px-3 text-right font-bold w-36">Nilai Stok (Rp)</th>
                          <th className="py-2 px-2.5 text-right font-bold w-24">% Porsi</th>
                          <th className="py-2 px-2.5 text-right font-bold w-28">% Kumulatif</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {stockMovingAndAbc.top10Abc.length === 0 ? (
                          <tr>
                            <td colSpan={8} className="py-6 text-center text-slate-500">
                              Belum ada data valuasi stok aktif untuk dihitung ke klasifikasi ABC.
                            </td>
                          </tr>
                        ) : (
                          stockMovingAndAbc.top10Abc.map((item) => (
                            <tr key={`${item.rank}-${item.description}`} className="hover:bg-slate-50">
                              <td className="py-2 px-2.5 text-center font-bold text-slate-500">{item.rank}</td>
                              <td className="py-2 px-3 font-semibold text-slate-900">{item.description}</td>
                              <td className="py-2 px-2.5 text-center">
                                <span
                                  className={`inline-block px-2 py-0.5 rounded font-black text-[10px] ${
                                    item.abcClass === 'A'
                                      ? 'bg-blue-100 text-blue-900 border border-blue-200'
                                      : item.abcClass === 'B'
                                        ? 'bg-teal-100 text-teal-800 border border-teal-200'
                                        : 'bg-amber-100 text-amber-800 border border-amber-200'
                                  }`}
                                >
                                  Kelas {item.abcClass}
                                </span>
                              </td>
                              <td className="py-2 px-2.5 text-center">
                                <span
                                  className={`inline-block px-2 py-0.5 rounded font-bold text-[10px] ${
                                    item.moveStatus === 'FAST'
                                      ? 'bg-teal-50 text-teal-700'
                                      : item.moveStatus === 'SLOW'
                                        ? 'bg-amber-50 text-amber-700'
                                        : 'bg-rose-50 text-rose-700'
                                  }`}
                                >
                                  {item.moveStatus}
                                </span>
                              </td>
                              <td className="py-2 px-3 text-right font-mono text-slate-700 whitespace-nowrap">
                                {item.sohQty.toLocaleString('id-ID')} {item.uom}
                              </td>
                              <td className="py-2 px-3 text-right font-mono font-bold text-slate-900 whitespace-nowrap">
                                {formatIDR(item.stockValue)}
                              </td>
                              <td className="py-2 px-2.5 text-right font-mono text-slate-700">
                                {item.sharePct.toFixed(1)}%
                              </td>
                              <td className="py-2 px-2.5 text-right font-mono font-bold text-[#0f2d4a]">
                                {item.cumPct.toFixed(1)}%
                              </td>
                            </tr>
                          ))
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>

                {/* ROW 2B: STOCK READINESS BY SUBINVENTORY + STOCK HEALTH DOUGHNUT */}
                <div className="grid grid-cols-1 xl:grid-cols-12 gap-4">
                  <div className="xl:col-span-7 bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between">
                    <div className="flex items-start justify-between gap-3">
                      <div>
                        <h3 className="text-sm font-extrabold text-slate-800">
                          Stock readiness by subinventory (HUBWH &amp; BACKLOG)
                        </h3>
                        <p className="text-xs text-slate-500 mt-0.5">
                          Inventory Record Accuracy (SOH Fisik vs Oracle) dibandingkan capaian OTIF Lead Time PO &rarr; GR.
                        </p>
                      </div>
                      <button
                        type="button"
                        onClick={() => switchTab('tab-monitoring')}
                        className="min-h-[34px] px-3 rounded-xl bg-slate-100 hover:bg-slate-200 border border-slate-300 text-xs font-bold text-slate-800 shrink-0 transition"
                      >
                        Detail &rarr;
                      </button>
                    </div>

                    <div className="mt-4 space-y-4">
                      <div className="flex flex-wrap items-center gap-4 text-[11px] text-slate-500">
                        <span className="flex items-center gap-1.5">
                          <span className="w-3 h-1.5 rounded-full bg-[#1f8ce6] inline-block" />
                          Atas: Stock Health (Balance SOH)
                        </span>
                        <span className="flex items-center gap-1.5">
                          <span className="w-3 h-1.5 rounded-full bg-[#22a559] inline-block" />
                          Bawah: OTIF SLA Achieve ({ltSummary.achievePct}%)
                        </span>
                      </div>

                      <div className="space-y-4">
                        {overviewData.subSummaries.map((sub) => (
                          <div key={sub.code} className="space-y-1.5">
                            <div className="flex items-center justify-between text-xs">
                              <span className="font-extrabold text-slate-800">{sub.label}</span>
                              <span className="font-mono font-bold text-slate-800 tabular-nums">
                                {sub.healthPct.toFixed(1)}% / {ltSummary.achievePct.toFixed(1)}%
                              </span>
                            </div>
                            <div className="space-y-1.5">
                              <div className="h-2.5 w-full rounded-full bg-slate-100 overflow-hidden">
                                <div
                                  className="h-full rounded-full bg-[#1f8ce6] transition-all duration-300"
                                  style={{ width: `${Math.min(100, sub.healthPct)}%` }}
                                />
                              </div>
                              <div className="h-2 w-full rounded-full bg-slate-100 overflow-hidden">
                                <div
                                  className="h-full rounded-full bg-[#22a559] transition-all duration-300"
                                  style={{ width: `${Math.min(100, ltSummary.achievePct)}%` }}
                                />
                              </div>
                            </div>
                          </div>
                        ))}
                      </div>

                      <div className="flex justify-between text-[10px] font-mono text-slate-500 pt-1 border-t border-slate-200">
                        <span>0%</span>
                        <span>25%</span>
                        <span>50%</span>
                        <span>75%</span>
                        <span>100%</span>
                      </div>
                    </div>
                  </div>

                  <div className="xl:col-span-5 bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between">
                    <div>
                      <h3 className="text-sm font-extrabold text-slate-800">Stock health (DISC.CHEK)</h3>
                      <p className="text-xs text-slate-500 mt-0.5">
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
                          <span className="text-2xl font-black text-slate-800 tabular-nums">
                            {overviewData.totalSku}
                          </span>
                          <span className="text-[10px] text-slate-500 font-semibold">
                            Total SKU
                          </span>
                        </div>
                      </div>

                      <div className="sm:col-span-7 space-y-3 text-xs">
                        <div className="flex items-center justify-between">
                          <div className="flex items-center gap-2">
                            <span className="w-2.5 h-2.5 rounded-sm bg-[#22a559] inline-block" />
                            <span className="font-bold text-slate-800">BALANCE</span>
                          </div>
                          <div className="font-mono tabular-nums">
                            <span className="font-black text-slate-800">{overviewData.balCount}</span>{' '}
                            <span className="text-emerald-700 text-[11px]">
                              ({overviewData.totalSku ? ((overviewData.balCount / overviewData.totalSku) * 100).toFixed(1) : '0.0'}%)
                            </span>
                          </div>
                        </div>

                        <div className="flex items-center justify-between">
                          <div className="flex items-center gap-2">
                            <span className="w-2.5 h-2.5 rounded-sm bg-amber-400 inline-block" />
                            <span className="font-bold text-slate-800">PLUS (+)</span>
                          </div>
                          <div className="font-mono tabular-nums">
                            <span className="font-black text-slate-900">{overviewData.plusCount}</span>{' '}
                            <span className="text-amber-700 text-[11px]">
                              ({overviewData.totalSku ? ((overviewData.plusCount / overviewData.totalSku) * 100).toFixed(1) : '0.0'}%)
                            </span>
                          </div>
                        </div>

                        <div className="flex items-center justify-between">
                          <div className="flex items-center gap-2">
                            <span className="w-2.5 h-2.5 rounded-sm bg-rose-400 inline-block" />
                            <span className="font-bold text-slate-800">MINUS (&minus;)</span>
                          </div>
                          <div className="font-mono tabular-nums">
                            <span className="font-black text-slate-900">{overviewData.minusCount}</span>{' '}
                            <span className="text-rose-700 text-[11px]">
                              ({overviewData.totalSku ? ((overviewData.minusCount / overviewData.totalSku) * 100).toFixed(1) : '0.0'}%)
                            </span>
                          </div>
                        </div>
                      </div>
                    </div>

                    <div className="bg-slate-50 border border-slate-200 rounded-xl px-3.5 py-2 flex items-center justify-between text-xs">
                      <span className="text-slate-500">Item sesuai Oracle SOH (IRA)</span>
                      <span className="font-extrabold text-emerald-700 tabular-nums">
                        {overviewData.balCount} baris ({overviewData.healthPct}%)
                      </span>
                    </div>
                  </div>
                </div>

                {/* ROW 3: INVENTORY & INBOUND PIPELINE + INTERNATIONAL SCM SOP SCORECARD */}
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                  <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between space-y-4">
                    <div>
                      <h3 className="text-sm font-extrabold text-slate-900">
                        Inventory &amp; inbound pipeline
                      </h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        Proporsi SOH Fisik, Qty GR Masuk &amp; Outstanding PO Open (Unit).
                      </p>
                    </div>

                    <div className="flex flex-wrap items-center gap-4 text-[11px] text-slate-700">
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
                              <span className="font-bold text-slate-800">SITE GAG (C0013W1)</span>
                              <span className="font-mono font-bold text-slate-900 tabular-nums">
                                {(sohV + grV + poV).toLocaleString('id-ID')} Unit
                              </span>
                            </div>
                            <div className="h-3.5 w-full rounded-full bg-slate-100 overflow-hidden flex">
                              <div className="h-full bg-sky-400" style={{ width: `${(sohV / sum) * 100}%` }} />
                              <div className="h-full bg-emerald-400" style={{ width: `${(grV / sum) * 100}%` }} />
                              <div className="h-full bg-amber-400" style={{ width: `${(poV / sum) * 100}%` }} />
                            </div>
                          </div>
                        );
                      })()}

                      <div className="grid grid-cols-3 gap-2 pt-2 border-t border-slate-200 text-xs">
                        <div className="bg-slate-50 border border-slate-200 rounded-xl p-2.5">
                          <div className="text-[10px] text-slate-500 uppercase font-bold">SOH Fisik</div>
                          <div className="font-mono font-black text-sky-700 mt-0.5 tabular-nums">
                            {overviewData.totalSohQty.toLocaleString('id-ID')}
                          </div>
                        </div>
                        <div className="bg-slate-50 border border-slate-200 rounded-xl p-2.5">
                          <div className="text-[10px] text-slate-500 uppercase font-bold">GR Masuk</div>
                          <div className="font-mono font-black text-emerald-700 mt-0.5 tabular-nums">
                            +{overviewData.grTotalQty.toLocaleString('id-ID')}
                          </div>
                        </div>
                        <div className="bg-slate-50 border border-slate-200 rounded-xl p-2.5">
                          <div className="text-[10px] text-slate-500 uppercase font-bold">OS PO Open</div>
                          <div className="font-mono font-black text-amber-700 mt-0.5 tabular-nums">
                            {realQtyOpenTotal.toLocaleString('id-ID')}
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>

                  {/* INTERNATIONAL SCM SOP SCORECARD */}
                  <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between space-y-4">
                    <div className="flex items-start justify-between gap-2">
                      <div>
                        <h3 className="text-sm font-extrabold text-slate-900">
                          SOP Supply Chain Management Scorecard (SCOR)
                        </h3>
                        <p className="text-xs text-slate-500 mt-0.5">
                          Indikator kinerja pergudangan internasional: IRA, OTIF SLA, Dead Stock &amp; Open Order.
                        </p>
                      </div>
                      <span className="px-2 py-0.5 rounded bg-amber-50 border border-amber-300 text-amber-700 text-[10px] font-black uppercase shrink-0">
                        ISO / SCOR
                      </span>
                    </div>

                    <div className="space-y-3 text-xs">
                      <div className="space-y-1">
                        <div className="flex justify-between">
                          <span className="text-slate-700 font-semibold">1. Inventory Record Accuracy (IRA &ge; 95%)</span>
                          <span className="font-mono font-bold text-slate-900 tabular-nums">{overviewData.healthPct}%</span>
                        </div>
                        <div className="h-2.5 rounded-full bg-slate-100 overflow-hidden">
                          <div
                            className={`h-full rounded-full ${overviewData.healthPct >= 95 ? 'bg-emerald-400' : 'bg-amber-400'}`}
                            style={{ width: `${Math.min(100, overviewData.healthPct)}%` }}
                          />
                        </div>
                      </div>

                      <div className="space-y-1">
                        <div className="flex justify-between">
                          <span className="text-slate-700 font-semibold">2. On-Time In-Full (OTIF PO &rarr; GR SLA)</span>
                          <span className="font-mono font-bold text-slate-900 tabular-nums">{ltSummary.achievePct}%</span>
                        </div>
                        <div className="h-2.5 rounded-full bg-slate-100 overflow-hidden">
                          <div
                            className="h-full rounded-full bg-sky-400"
                            style={{ width: `${Math.min(100, ltSummary.achievePct)}%` }}
                          />
                        </div>
                      </div>

                      <div className="space-y-1">
                        <div className="flex justify-between">
                          <span className="text-slate-700 font-semibold">3. Dead Stock Value Exposure (&le; 15% Target)</span>
                          <span className="font-mono font-bold text-rose-700 tabular-nums">
                            {scmAnalytics.deadStockRatioPct}% ({formatCompactIDR(scmAnalytics.deadStockValue)})
                          </span>
                        </div>
                        <div className="h-2.5 rounded-full bg-slate-100 overflow-hidden">
                          <div
                            className="h-full rounded-full bg-rose-400"
                            style={{ width: `${Math.min(100, scmAnalytics.deadStockRatioPct)}%` }}
                          />
                        </div>
                      </div>
                    </div>

                    <div className="pt-2 border-t border-slate-200 flex items-center justify-between text-xs">
                      <span className="text-slate-500">
                        Rata-rata Lead Time: <strong className="text-slate-900">{ltSummary.avgDays} Hari</strong>
                      </span>
                      <span className="font-mono font-bold text-amber-700 tabular-nums">
                        {openLines.length} Active Open Line
                      </span>
                    </div>
                  </div>
                </div>

                {/* ROW 4: SUBINVENTORY & SITE SUMMARY TABLE */}
                <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                    <div>
                      <h3 className="text-sm font-extrabold text-slate-900">
                        Subinventory &amp; Site Summary (HUBWH &amp; BACKLOG)
                      </h3>
                      <p className="text-xs text-slate-500">
                        Klik subinventory untuk memfilter dashboard atau buka tab stok detail.
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => switchTab('tab-monitoring')}
                      className="min-h-[36px] px-3.5 rounded-xl bg-slate-100 hover:bg-slate-200 border border-slate-300 text-xs font-bold text-slate-800 self-start sm:self-auto transition"
                    >
                      Lihat semua &rarr;
                    </button>
                  </div>

                  <div className="overflow-x-auto border border-slate-200 rounded-xl">
                    <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                      <thead className="bg-slate-50 text-slate-500 text-[11px] uppercase tracking-wider">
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
                      <tbody className="divide-y divide-slate-200">
                        {overviewData.subSummaries.map((sub) => (
                          <tr
                            key={sub.code}
                            onClick={() =>
                              setDashSubinv((prev) =>
                                prev.length === 1 && prev[0] === sub.code ? [] : [sub.code]
                              )
                            }
                            className="hover:bg-slate-100 cursor-pointer transition"
                          >
                            <td className="py-2.5 px-3 font-extrabold text-amber-700">
                              {sub.label}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-slate-900 tabular-nums">
                              {sub.skuCount}
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono font-bold text-slate-900 tabular-nums">
                              {sub.sohQty.toLocaleString('id-ID')}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-emerald-700 font-bold tabular-nums">
                              {sub.grTx}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-rose-700 font-bold tabular-nums">
                              {sub.giTx}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-emerald-700 font-bold tabular-nums">
                              {sub.bal}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-amber-700 font-bold tabular-nums">
                              {sub.plus}
                            </td>
                            <td className="py-2.5 px-2 text-center font-mono text-rose-700 font-bold tabular-nums">
                              {sub.minus}
                            </td>
                            <td className="py-2.5 px-3">
                              <div className="flex items-center gap-2">
                                <div className="w-20 h-2 rounded-full bg-slate-100 overflow-hidden">
                                  <div
                                    className="h-full rounded-full bg-[#0b6bcb]"
                                    style={{ width: `${Math.min(100, sub.healthPct)}%` }}
                                  />
                                </div>
                                <span className="font-mono font-bold text-slate-900 tabular-nums">
                                  {sub.healthPct.toFixed(1)}%
                                </span>
                              </div>
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono font-bold text-emerald-700 tabular-nums">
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
                  <div className="xl:col-span-7 bg-white border border-slate-200 rounded-lg p-5">
                    <div className="flex flex-wrap items-center justify-between gap-2 mb-4">
                      <div>
                        <h3 className="text-sm font-extrabold text-slate-900">
                          Tren Proses GR vs GI ({trendViewMode === 'daily' ? 'Per Hari' : 'Per Bulan'})
                        </h3>
                        <p className="text-xs text-slate-500">
                          Perbandingan jumlah transaksi masuk (GR) dan keluar (GI) per periode
                        </p>
                      </div>
                      <div className="inline-flex rounded-xl bg-slate-50 border border-slate-200 p-1">
                        <button
                          type="button"
                          onClick={() => setTrendViewMode('daily')}
                          className={`px-3 py-1 rounded-lg text-xs font-extrabold transition ${
                            trendViewMode === 'daily'
                              ? 'bg-[#0b6bcb] text-white'
                              : 'text-slate-500 hover:text-slate-900'
                          }`}
                        >
                          Per Hari
                        </button>
                        <button
                          type="button"
                          onClick={() => setTrendViewMode('monthly')}
                          className={`px-3 py-1 rounded-lg text-xs font-extrabold transition ${
                            trendViewMode === 'monthly'
                              ? 'bg-[#0b6bcb] text-white'
                              : 'text-slate-500 hover:text-slate-900'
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

                  <div className="xl:col-span-5 bg-white border border-slate-200 rounded-lg p-5 flex flex-col">
                    <div className="flex items-center justify-between mb-3">
                      <div>
                        <h3 className="text-sm font-extrabold text-slate-900">
                          Rekap Proses Harian per Tanggal
                        </h3>
                        <p className="text-xs text-slate-500">Tap tanggal untuk filter harian</p>
                      </div>
                      <span className="px-2.5 py-1 rounded-lg bg-slate-100 text-slate-700 text-xs font-bold">
                        {dailySummary.sortedDates.length} Hari
                      </span>
                    </div>
                    <div className="overflow-x-auto max-h-64 border border-slate-200 rounded-xl flex-1">
                      <table className="w-full text-left border-collapse text-xs">
                        <thead className="bg-slate-50 text-slate-700 sticky top-0">
                          <tr>
                            <th className="py-2.5 px-3">Tanggal</th>
                            <th className="py-2.5 px-2 text-center">GR</th>
                            <th className="py-2.5 px-2 text-center">GI</th>
                            <th className="py-2.5 px-2 text-center">Total</th>
                            <th className="py-2.5 px-3 text-right">Est. Value</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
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
                                  className="hover:bg-slate-100 cursor-pointer"
                                >
                                  <td className="py-2 px-3 font-mono font-bold text-amber-700">{dt}</td>
                                  <td className="py-2 px-2 text-center font-mono text-emerald-700 font-bold">
                                    {d.gr}
                                  </td>
                                  <td className="py-2 px-2 text-center font-mono text-rose-700 font-bold">
                                    {d.gi}
                                  </td>
                                  <td className="py-2 px-2 text-center font-mono text-slate-900 font-black">
                                    {d.gr + d.gi}
                                  </td>
                                  <td className="py-2 px-3 text-right font-mono text-slate-700 tabular-nums">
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
                  <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
                    <div className="flex items-center justify-between">
                      <div>
                        <h3 className="text-sm font-extrabold text-slate-900">
                          Top Item Paling Banyak Keluar (Fast-Moving GI)
                        </h3>
                        <p className="text-xs text-slate-500">
                          Peringkat material berdasarkan total pengeluaran &amp; nilai konsumsi (Pareto ABC)
                        </p>
                      </div>
                      <span className="px-2.5 py-1 rounded-lg bg-rose-500/15 text-rose-700 text-xs font-bold">
                        Top {Math.min(10, scmAnalytics.topItemsOut.length)}
                      </span>
                    </div>
                    <div className="overflow-x-auto border border-slate-200 rounded-xl">
                      <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                        <thead className="bg-slate-50 text-slate-500">
                          <tr>
                            <th className="py-2 px-3">#</th>
                            <th className="py-2 px-3">Item &amp; Deskripsi</th>
                            <th className="py-2 px-2 text-center">GI Tx</th>
                            <th className="py-2 px-2 text-right">Qty Keluar</th>
                            <th className="py-2 px-3 text-right">Est. Value</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
                          {scmAnalytics.topItemsOut.length === 0 ? (
                            <tr>
                              <td colSpan={5} className="py-6 text-center text-slate-500">
                                Belum ada pengeluaran GI pada filter ini.
                              </td>
                            </tr>
                          ) : (
                            scmAnalytics.topItemsOut.slice(0, 10).map((it, idx) => (
                              <tr key={it.itemNumber} className="hover:bg-slate-100">
                                <td className="py-2 px-3 font-mono font-bold text-amber-700">
                                  #{idx + 1}
                                </td>
                                <td className="py-2 px-3">
                                  <div className="font-mono font-bold text-sky-700">{it.itemNumber}</div>
                                  <div className="text-[11px] text-slate-700 truncate max-w-[220px]">
                                    {it.description}
                                  </div>
                                </td>
                                <td className="py-2 px-2 text-center font-mono text-slate-700">{it.tx}x</td>
                                <td className="py-2 px-2 text-right font-mono font-black text-rose-700 tabular-nums">
                                  -{it.qty} {it.uom}
                                </td>
                                <td className="py-2 px-3 text-right font-mono font-bold text-slate-900 tabular-nums">
                                  {formatCompactIDR(it.value)}
                                </td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
                    <div className="flex items-center justify-between">
                      <div>
                        <h3 className="text-sm font-extrabold text-slate-900">
                          Top Equipment / Unit Pemakai Sparepart
                        </h3>
                        <p className="text-xs text-slate-500">
                          Analisa beban konsumsi sparepart &amp; biaya perawatan per unit alat berat
                        </p>
                      </div>
                      <span className="px-2.5 py-1 rounded-lg bg-amber-500/15 text-amber-700 text-xs font-bold">
                        Fleet Cost
                      </span>
                    </div>
                    <div className="overflow-x-auto border border-slate-200 rounded-xl">
                      <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                        <thead className="bg-slate-50 text-slate-500">
                          <tr>
                            <th className="py-2 px-3">Unit / Equip</th>
                            <th className="py-2 px-3">Model</th>
                            <th className="py-2 px-2 text-center">Dept</th>
                            <th className="py-2 px-2 text-right">Qty Part</th>
                            <th className="py-2 px-3 text-right">Biaya Sparepart</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
                          {scmAnalytics.topEquipUsers.length === 0 ? (
                            <tr>
                              <td colSpan={5} className="py-6 text-center text-slate-500">
                                Belum ada pemakaian unit pada filter ini.
                              </td>
                            </tr>
                          ) : (
                            scmAnalytics.topEquipUsers.slice(0, 6).map((eq) => (
                              <tr key={eq.equip} className="hover:bg-slate-100">
                                <td className="py-2 px-3 font-mono font-extrabold text-amber-700">
                                  {eq.equip}
                                </td>
                                <td className="py-2 px-3 text-slate-800 font-semibold">{eq.model}</td>
                                <td className="py-2 px-2 text-center font-bold text-slate-700">{eq.dept}</td>
                                <td className="py-2 px-2 text-right font-mono font-bold text-slate-900 tabular-nums">
                                  {eq.qty} ({eq.tx}x)
                                </td>
                                <td className="py-2 px-3 text-right font-mono font-bold text-emerald-700 tabular-nums">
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
                  <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
                    <div className="flex items-center justify-between">
                      <div>
                        <h3 className="text-sm font-extrabold text-slate-900">
                          Item Slow-Moving &amp; Dead Stock (Capital Tied-Up)
                        </h3>
                        <p className="text-xs text-slate-500">
                          Material dengan SOH &gt; 0 namun tanpa/minim pergerakan keluar (GI)
                        </p>
                      </div>
                      <span className="px-2.5 py-1 rounded-lg bg-rose-500/15 text-rose-700 text-xs font-bold">
                        {scmAnalytics.slowDeadStock.length} Item
                      </span>
                    </div>
                    <div className="overflow-x-auto border border-slate-200 rounded-xl max-h-72">
                      <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                        <thead className="bg-slate-50 text-slate-500 sticky top-0">
                          <tr>
                            <th className="py-2 px-3">Item Number</th>
                            <th className="py-2 px-2 text-right">Total SOH</th>
                            <th className="py-2 px-2 text-center">GI Out</th>
                            <th className="py-2 px-2 text-center">Status</th>
                            <th className="py-2 px-3 text-right">Idle Value</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
                          {scmAnalytics.slowDeadStock.length === 0 ? (
                            <tr>
                              <td colSpan={5} className="py-6 text-center text-emerald-700 font-bold">
                                Semua stok aktif bergerak (0 Dead Stock).
                              </td>
                            </tr>
                          ) : (
                            scmAnalytics.slowDeadStock.slice(0, 8).map((sd) => (
                              <tr key={sd.itemNumber} className="hover:bg-slate-100">
                                <td className="py-2 px-3">
                                  <div className="font-mono font-bold text-slate-900">{sd.itemNumber}</div>
                                  <div className="text-[11px] text-slate-500 truncate max-w-[200px]">
                                    {sd.description}
                                  </div>
                                </td>
                                <td className="py-2 px-2 text-right font-mono font-bold text-amber-700 tabular-nums">
                                  {sd.totalSoh} {sd.uom}
                                </td>
                                <td className="py-2 px-2 text-center font-mono text-slate-700">
                                  {sd.giOut}
                                </td>
                                <td className="py-2 px-2 text-center">
                                  <span
                                    className={`px-2 py-0.5 rounded text-[10px] font-extrabold ${
                                      sd.classification === 'DEAD STOCK'
                                        ? 'bg-rose-50 text-rose-700'
                                        : 'bg-amber-50 text-amber-700'
                                    }`}
                                  >
                                    {sd.classification}
                                  </span>
                                </td>
                                <td className="py-2 px-3 text-right font-mono font-bold text-slate-800 tabular-nums">
                                  {formatCompactIDR(sd.idleVal)}
                                </td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
                    <div className="flex items-center justify-between">
                      <div>
                        <h3 className="text-sm font-extrabold text-slate-900">
                          Produktivitas PIC Warehouse per Shift
                        </h3>
                        <p className="text-xs text-slate-500">
                          Volume transaksi GR + GI yang diproses PIC pada DAY SHIFT &amp; NIGHT SHIFT
                        </p>
                      </div>
                      <span className="px-2.5 py-1 rounded-lg bg-emerald-50 text-emerald-700 text-xs font-bold">
                        {scmAnalytics.picProductivity.length} PIC Aktif
                      </span>
                    </div>
                    <div className="overflow-x-auto border border-slate-200 rounded-xl max-h-72">
                      <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                        <thead className="bg-slate-50 text-slate-500 sticky top-0">
                          <tr>
                            <th className="py-2 px-3">Nama PIC Warehouse</th>
                            <th className="py-2 px-2 text-center">DAY</th>
                            <th className="py-2 px-2 text-center">NIGHT</th>
                            <th className="py-2 px-2 text-center">GR / GI</th>
                            <th className="py-2 px-3 text-right">Total Qty</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
                          {scmAnalytics.picProductivity.length === 0 ? (
                            <tr>
                              <td colSpan={5} className="py-6 text-center text-slate-500">
                                Belum ada transaksi PIC pada filter ini.
                              </td>
                            </tr>
                          ) : (
                            scmAnalytics.picProductivity.map((p) => (
                              <tr key={p.pic} className="hover:bg-slate-100">
                                <td className="py-2 px-3 font-extrabold text-slate-900">{p.pic}</td>
                                <td className="py-2 px-2 text-center font-mono text-amber-700 font-bold tabular-nums">
                                  {p.dayTx}
                                </td>
                                <td className="py-2 px-2 text-center font-mono text-sky-700 font-bold tabular-nums">
                                  {p.nightTx}
                                </td>
                                <td className="py-2 px-2 text-center font-mono text-slate-800 tabular-nums">
                                  <span className="text-emerald-700 font-bold">{p.grTx}</span> /{' '}
                                  <span className="text-rose-700 font-bold">{p.giTx}</span>
                                </td>
                                <td className="py-2 px-3 text-right font-mono font-black text-slate-900 tabular-nums">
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
                  <div className="bg-white border border-slate-200 rounded-lg p-5">
                    <h3 className="text-sm font-extrabold text-slate-900 mb-1">
                      Top 10 Valuasi by Commodity
                    </h3>
                    <p className="text-xs text-slate-500 mb-3">
                      Distribusi nilai aset stok Site GAG berdasarkan Commodity (tanpa kategori Lubricant &amp; Oil &mdash; dikelola khusus di menu Lubricant GST01)
                    </p>
                    <div className="h-64">
                      <CategoryValChart
                        labels={Object.keys(catTotals)}
                        values={Object.values(catTotals)}
                      />
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded-lg p-5">
                    <h3 className="text-sm font-extrabold text-slate-900 mb-1">
                      Perbandingan Konsumsi per Departemen (GR vs GI)
                    </h3>
                    <p className="text-xs text-slate-500 mb-3">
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

                {/* ROW 9: HEALTHCARE CALCULATED BY AGING (RANK x MM x OC1-OC5) */}
                <HealthcareAgingCard
                  appState={appState}
                  invHub={invHub}
                  invBac={invBac}
                />

                {/* ROW 10: MONITORING READINESS TYRE */}
                <TyreReadinessOverviewCard
                  appState={appState}
                  invHub={invHub}
                  onOpenTyreTab={() => switchTab('tab-tyre')}
                />
              </section>
            )}

            {/* TAB 1L: OVERVIEW LUBRICANT & OIL SOH (GST01) */}
            {activeTab === 'tab-lubricant' && (
              <LubricantOverviewTab
                appState={appState}
                currentUser={currentUser}
                isOnlineReady={isOnlineWriteReady}
                onQuickGI={() => switchTab('tab-gi')}
                onQuickGR={() => switchTab('tab-gr')}
                onNavigateImport={() => switchTab('tab-import')}
                onRequestVoid={(id) => requestVoid('LUBE', id)}
                onUpdateLubricantData={(next) => {
                  if (isViewer || !isOnlineWriteReady || !firebaseUser) {
                    showToast(
                      offlineReason || 'Cloud offline atau mode Viewer — perubahan Lubricant dikunci.',
                      'error'
                    );
                    return;
                  }
                  const prevTxList = appStateRef.current.lubricantData?.transactions || [];
                  const prevMap = new Map(prevTxList.map((t) => [t.id, t]));
                  const nextTxList = next.transactions || [];
                  const isBulkDelta = Math.abs(nextTxList.length - prevTxList.length) > 3;

                  const addedManual = !isBulkDelta
                    ? nextTxList.filter((t) => !t.id.startsWith('LINK-') && !prevMap.has(t.id))
                    : [];

                  const actor = getActorLabel();
                  const linkedGrAdd: GRTransaction[] = [];
                  const linkedGiAdd: GITransaction[] = [];

                  addedManual.forEach((tx) => {
                    const built = buildLinkedMainTxFromLube(tx, appStateRef.current, actor);
                    if (built.gr) linkedGrAdd.push(built.gr);
                    if (built.gi) linkedGiAdd.push(built.gi);
                  });

                  const modMeta = buildModuleMeta(
                    `GST01 (${next.skus.length} SKU)`,
                    nextTxList.length,
                    'UPDATE_LUBRICANT'
                  );

                  updateStateWithAudit(
                    (s) => {
                      const nextGr = [
                        ...linkedGrAdd.filter(
                          (ng) => !s.grTransactions.some((ex) => ex.id === ng.id)
                        ),
                        ...s.grTransactions,
                      ];
                      const nextGi = [
                        ...linkedGiAdd.filter(
                          (ng) => !s.giTransactions.some((ex) => ex.id === ng.id)
                        ),
                        ...s.giTransactions,
                      ];
                      return reconcileAllModulesByItemNumber({
                        ...s,
                        lubricantData: next,
                        grTransactions: nextGr,
                        giTransactions: nextGi,
                      });
                    },
                    'UPDATE_LUBRICANT',
                    'GST01',
                    `Pembaruan data Lubricant GST01 (${next.skus.length} SKU, ${nextTxList.length} transaksi)`,
                    undefined,
                    { key: 'lubricant', meta: modMeta }
                  );

                  const reconciled = reconcileAllModulesByItemNumber({
                    ...appStateRef.current,
                    lubricantData: next,
                  });
                  const uid = firebaseUser.uid;
                  const modulesPayload = {
                    lubricantData: reconciled.lubricantData,
                    moduleKey: 'lubricant' as const,
                    moduleMeta: modMeta,
                  };
                  void enqueueFuelLubeCloudSync(async () => {
                    await verifyServerOnlineForWrite(true);
                    if (linkedGrAdd.length === 1 && linkedGiAdd.length === 0) {
                      await syncCreateGR(linkedGrAdd[0], uid, modMeta, { modulesSync: modulesPayload });
                    } else if (linkedGiAdd.length === 1 && linkedGrAdd.length === 0) {
                      await syncCreateGI(linkedGiAdd[0], uid, modMeta, { modulesSync: modulesPayload });
                    } else {
                      await syncWorkspaceModulesData(modulesPayload);
                      if (linkedGrAdd.length > 0) {
                        await syncBatchCreateGR(linkedGrAdd, uid, modMeta);
                      }
                      if (linkedGiAdd.length > 0) {
                        await syncBatchCreateGI(linkedGiAdd, uid, modMeta);
                      }
                    }
                  }).catch((err) => {
                    showToast(
                      'Gagal menyinkronkan data Lubricant ke Cloud: ' +
                        ((err as Error)?.message || 'Koneksi bermasalah'),
                      'error'
                    );
                  });
                }}
                showToast={showToast}
              />
            )}

            {/* TAB 1F: FUEL MANAGEMENT (GCT / GFT) */}
            {activeTab === 'tab-fuel' && (
              <FuelManagementTab
                appState={appState}
                currentUser={currentUser}
                isOnlineReady={isOnlineWriteReady}
                onRequestVoid={(kind, id) => requestVoid(kind, id)}
                onUpdateFuelData={(next) => {
                  if (isViewer || !isOnlineWriteReady || !firebaseUser) {
                    showToast(
                      offlineReason || 'Cloud offline atau mode Viewer — perubahan Fuel dikunci.',
                      'error'
                    );
                    return;
                  }
                  const prevFuel = appStateRef.current.fuelData;
                  const prevRecMap = new Map((prevFuel?.receives || []).map((r) => [r.id, r]));
                  const prevRefMap = new Map((prevFuel?.refueling || []).map((r) => [r.id, r]));
                  const nextRec = next.receives || [];
                  const nextRef = next.refueling || [];

                  const isRecBulk = Math.abs(nextRec.length - prevRecMap.size) > 3;
                  const isRefBulk = Math.abs(nextRef.length - prevRefMap.size) > 3;

                  const addedRec = !isRecBulk
                    ? nextRec.filter((r) => !r.id.startsWith('LINK-') && !prevRecMap.has(r.id))
                    : [];
                  const addedRef = !isRefBulk
                    ? nextRef.filter((r) => !r.id.startsWith('LINK-') && !prevRefMap.has(r.id))
                    : [];

                  const actor = getActorLabel();
                  const fuelItemNo = next.itemNumber || prevFuel?.itemNumber;
                  const linkedGrAdd = addedRec.map((r) =>
                    buildLinkedMainGRFromFuel(r, fuelItemNo, actor)
                  );
                  const linkedGiAdd = addedRef.map((r) =>
                    buildLinkedMainGIFromFuel(r, fuelItemNo, appStateRef.current, actor)
                  );

                  const modMeta = buildModuleMeta(
                    `FUEL (${next.tanks.length} tangki)`,
                    nextRef.length + nextRec.length,
                    'UPDATE_FUEL'
                  );

                  updateStateWithAudit(
                    (s) => {
                      const nextGr = [
                        ...linkedGrAdd.filter(
                          (ng) => !s.grTransactions.some((ex) => ex.id === ng.id)
                        ),
                        ...s.grTransactions,
                      ];
                      const nextGi = [
                        ...linkedGiAdd.filter(
                          (ng) => !s.giTransactions.some((ex) => ex.id === ng.id)
                        ),
                        ...s.giTransactions,
                      ];
                      return reconcileAllModulesByItemNumber({
                        ...s,
                        fuelData: next,
                        grTransactions: nextGr,
                        giTransactions: nextGi,
                      });
                    },
                    'UPDATE_FUEL',
                    'FUEL_GAG',
                    `Pembaruan data Fuel Management (${next.tanks.length} tangki, ${nextRef.length} refueling)`,
                    undefined,
                    { key: 'fuel', meta: modMeta }
                  );

                  const reconciled = reconcileAllModulesByItemNumber({
                    ...appStateRef.current,
                    fuelData: next,
                  });
                  const uid = firebaseUser.uid;
                  const modulesPayload = {
                    fuelData: reconciled.fuelData,
                    moduleKey: 'fuel' as const,
                    moduleMeta: modMeta,
                  };
                  void enqueueFuelLubeCloudSync(async () => {
                    await verifyServerOnlineForWrite(true);
                    if (linkedGrAdd.length === 1 && linkedGiAdd.length === 0) {
                      await syncCreateGR(linkedGrAdd[0], uid, modMeta, { modulesSync: modulesPayload });
                    } else if (linkedGiAdd.length === 1 && linkedGrAdd.length === 0) {
                      await syncCreateGI(linkedGiAdd[0], uid, modMeta, { modulesSync: modulesPayload });
                    } else {
                      await syncWorkspaceModulesData(modulesPayload);
                      if (linkedGrAdd.length > 0) {
                        await syncBatchCreateGR(linkedGrAdd, uid, modMeta);
                      }
                      if (linkedGiAdd.length > 0) {
                        await syncBatchCreateGI(linkedGiAdd, uid, modMeta);
                      }
                    }
                  }).catch((err) => {
                    showToast(
                      'Gagal menyinkronkan data Fuel ke Cloud: ' +
                        ((err as Error)?.message || 'Koneksi bermasalah'),
                      'error'
                    );
                  });
                }}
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

            {/* TAB 2: LEAD TIME PO & SLA (Reference Screenshot Layout) */}
            {activeTab === 'tab-leadtime' && (
              <section className="space-y-4">
                <div className="grid grid-cols-2 md:grid-cols-3 xl:grid-cols-6 gap-3">
                  <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-xs flex items-center gap-3">
                    <div className="w-11 h-11 rounded-full bg-[#1f8ce6] text-white flex items-center justify-center shrink-0">
                      <ClipboardList className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div className="text-[11px] font-semibold text-slate-600 truncate">Total PO</div>
                      <div className="text-xl font-bold text-slate-900 tabular-nums leading-tight mt-0.5">
                        {ltSummary.total.toLocaleString('id-ID')}
                      </div>
                      <div className="text-[11px] text-slate-500">PO</div>
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-xs flex items-center gap-3">
                    <div className="w-11 h-11 rounded-full bg-[#22a559] text-white flex items-center justify-center shrink-0">
                      <CheckCircle2 className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div className="text-[11px] font-semibold text-slate-600 truncate">Achieved PO</div>
                      <div className="text-xl font-bold text-slate-900 tabular-nums leading-tight mt-0.5">
                        {ltSummary.achieveCount.toLocaleString('id-ID')}
                      </div>
                      <div className="text-[11px] text-emerald-700 font-semibold tabular-nums">
                        PO ({ltSummary.achievePct.toFixed(2)}%)
                      </div>
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-xs flex items-center gap-3">
                    <div className="w-11 h-11 rounded-full bg-[#c62828] text-white flex items-center justify-center shrink-0">
                      <XCircle className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div className="text-[11px] font-semibold text-slate-600 truncate">Not Achieved PO</div>
                      <div className="text-xl font-bold text-slate-900 tabular-nums leading-tight mt-0.5">
                        {ltSummary.notAchieveCount.toLocaleString('id-ID')}
                      </div>
                      <div className="text-[11px] text-rose-700 font-semibold tabular-nums">
                        PO ({ltSummary.notAchievePct.toFixed(2)}%)
                      </div>
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-xs flex items-center gap-3">
                    <div className="w-11 h-11 rounded-full bg-[#7c3aed] text-white flex items-center justify-center shrink-0">
                      <Clock className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div className="text-[11px] font-semibold text-slate-600 truncate">Average GR Aging</div>
                      <div className="text-xl font-bold text-slate-900 tabular-nums leading-tight mt-0.5">
                        {ltSummary.avgDays}
                      </div>
                      <div className="text-[11px] text-slate-500">Days</div>
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-xs flex items-center gap-3">
                    <div className="w-11 h-11 rounded-full bg-[#d96b1b] text-white flex items-center justify-center shrink-0">
                      <CalendarCheck className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div className="text-[11px] font-semibold text-slate-600 truncate">Completed PO (GR)</div>
                      <div className="text-xl font-bold text-slate-900 tabular-nums leading-tight mt-0.5">
                        {ltSummary.completedCount.toLocaleString('id-ID')}
                      </div>
                      <div className="text-[11px] text-slate-500">PO</div>
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-xs flex items-center gap-3">
                    <div className="w-11 h-11 rounded-full bg-[#0d9488] text-white flex items-center justify-center shrink-0">
                      <Hourglass className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div className="text-[11px] font-semibold text-slate-600 truncate">Outstanding PO</div>
                      <div className="text-xl font-bold text-slate-900 tabular-nums leading-tight mt-0.5">
                        {ltSummary.outstandingCount.toLocaleString('id-ID')}
                      </div>
                      <div className="text-[11px] text-slate-500">Line Open</div>
                    </div>
                  </div>
                </div>

                {/* Aging Distribution (Outstanding PO) Table matching reference */}
                <div className="bg-white border border-slate-200 rounded-lg p-5 shadow-xs space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <h3 className="text-sm font-bold text-slate-900">
                      Aging Distribution (Outstanding PO)
                    </h3>
                    <span className="text-[11px] text-slate-500 tabular-nums">
                      Total Open: <strong className="text-slate-800">{ltSummary.outstandingCount.toLocaleString('id-ID')}</strong> line
                    </span>
                  </div>
                  <div className="overflow-x-auto border border-slate-200 rounded-md">
                    <table className="w-full text-center border-collapse text-xs tabular-nums">
                      <thead className="bg-slate-50 border-b border-slate-200 text-sky-700 font-semibold">
                        <tr>
                          <th className="py-2.5 px-3 text-left">Priority</th>
                          <th className="py-2.5 px-3">A. 0 - 12 Days</th>
                          <th className="py-2.5 px-3">B. 13 - 19 Days</th>
                          <th className="py-2.5 px-3">C. 20 - 21 Days</th>
                          <th className="py-2.5 px-3">D. 22 - 45 Days</th>
                          <th className="py-2.5 px-3">E. 46 Days Up</th>
                          <th className="py-2.5 px-3">Grand Total</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {ltSummary.agingByPriority.length === 0 ? (
                          <tr>
                            <td colSpan={7} className="py-6 text-slate-500">
                              Belum ada data PO Open untuk distribusi aging.
                            </td>
                          </tr>
                        ) : (
                          ltSummary.agingByPriority.map((row) => (
                            <tr key={row.code} className="hover:bg-slate-50">
                              <td className="py-2 px-3 text-left font-semibold text-slate-800">{row.code} ({row.label})</td>
                              <td className="py-2 px-3 text-sky-700">{row.b0_12}</td>
                              <td className="py-2 px-3 text-sky-700">{row.b13_19}</td>
                              <td className="py-2 px-3 text-sky-700">{row.b20_21}</td>
                              <td className="py-2 px-3 text-sky-700">{row.b22_45}</td>
                              <td className="py-2 px-3 text-sky-700 font-semibold">{row.b46up}</td>
                              <td className="py-2 px-3 font-bold text-slate-900">{row.total}</td>
                            </tr>
                          ))
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>

                <div className="grid grid-cols-1 xl:grid-cols-12 gap-6">
                  <div className="xl:col-span-5 bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between">
                    <div>
                      <h3 className="text-sm font-extrabold text-slate-800">
                        Grafik Actual vs Target Achievement (%) per Priority
                      </h3>
                      <p className="text-xs text-slate-500 mb-3">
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

                  <div className="xl:col-span-7 bg-white border border-slate-200 rounded-lg p-5">
                    <h3 className="text-sm font-extrabold text-slate-800 mb-1">
                      Standar Spreading Priority (Priority 1 – 11) &amp; Capaian SLA
                    </h3>
                    <p className="text-xs text-slate-500 mb-3">
                      Referensi Target PO to GR (Days) &amp; Target Achievement (%) Site GAG
                    </p>
                    <div className="overflow-x-auto border border-slate-200 rounded-xl">
                      <table className="w-full text-left border-collapse text-xs">
                        <thead className="bg-slate-50 text-slate-700">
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
                        <tbody className="divide-y divide-slate-200">
                          {ltSummary.matrix.map(({ rule, subTotal, subAch, actPct }) => (
                            <tr key={rule.code} className="hover:bg-slate-50">
                              <td className="py-2 px-2.5 font-extrabold text-amber-700">{rule.label}</td>
                              <td className="py-2 px-3 text-slate-800 font-semibold">{rule.category}</td>
                              <td className="py-2 px-2 text-center font-mono font-bold text-slate-800">
                                {rule.targetDays}d
                              </td>
                              <td className="py-2 px-2 text-center font-bold text-slate-700">{rule.dept}</td>
                              <td className="py-2 px-2 text-center font-mono text-sky-700 font-bold">
                                {rule.targetAchievePct}%
                              </td>
                              <td
                                className={`py-2 px-2 text-center font-mono font-black ${
                                  actPct !== null && actPct >= rule.targetAchievePct
                                    ? 'text-emerald-700'
                                    : 'text-amber-700'
                                }`}
                              >
                                {actPct !== null ? `${actPct}% (${subAch}/${subTotal})` : '-'}
                              </td>
                              <td className="py-2 px-2 text-center">
                                {actPct === null ? (
                                  <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-500 font-bold">
                                    NO DATA
                                  </span>
                                ) : actPct >= rule.targetAchievePct ? (
                                  <span className="px-2 py-0.5 rounded bg-emerald-500/20 text-emerald-700 font-bold">
                                    ACHIEVE
                                  </span>
                                ) : (
                                  <span className="px-2 py-0.5 rounded bg-rose-500/20 text-rose-700 font-bold">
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
                <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                    <div>
                      <h3 className="text-sm font-extrabold text-slate-800">
                        Detail Evaluasi Lead Time PO Approve &rarr; GR (ACHIEVE / NOT ACHIEVE)
                      </h3>
                      <p className="text-xs text-slate-500">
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

                  <div className="overflow-x-auto border border-slate-200 rounded-xl">
                    <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                      <thead className="bg-slate-50 text-slate-700">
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
                      <tbody className="divide-y divide-slate-200">
                        {prgrMetrics
                          .filter(
                            (l) =>
                              (ltStatusFilter.length === 0 || ltStatusFilter.includes(l.slaStatus)) &&
                              (ltPrioFilter.length === 0 || ltPrioFilter.includes(l.prioRule.code))
                          )
                          .map((l) => {
                            const ach = l.slaStatus === 'ACHIEVE';
                            return (
                              <tr key={`${l.poNumber}-${l._idx}`} className="hover:bg-slate-100">
                                <td className="py-2.5 px-3 font-mono font-bold text-slate-900">{l.poNumber}</td>
                                <td className="py-2.5 px-3 font-mono text-slate-700">
                                  {l.msrNumber} / {l.prNumber}
                                </td>
                                <td className="py-2.5 px-3 text-slate-800">
                                  <span className="font-mono text-sky-700 font-bold">{l.itemNumber}</span> —{' '}
                                  {l.description}
                                </td>
                                <td className="py-2.5 px-2">
                                  <span className="px-2 py-0.5 rounded bg-slate-100 font-bold text-amber-700">
                                    P{l.prioRule.code}
                                  </span>
                                </td>
                                <td className="py-2.5 px-2 font-bold">{l.dept}</td>
                                <td className="py-2.5 px-2 font-mono text-slate-700">
                                  {formatDisplayDate(l.approvedDateFirst || l.approvedDate)}
                                </td>
                                <td className="py-2.5 px-2 font-mono text-slate-700">
                                  {formatDisplayDate(l.refReceiptDate)}{' '}
                                  {!l.hasReceipt && (
                                    <span className="text-[10px] text-amber-700">(OPEN)</span>
                                  )}
                                </td>
                                <td className="py-2.5 px-2 text-center font-mono font-bold">{l.targetDays}</td>
                                <td
                                  className={`py-2.5 px-2 text-center font-mono font-black ${
                                    ach ? 'text-emerald-700' : 'text-rose-700'
                                  }`}
                                >
                                  {l.actualLeadDays}
                                </td>
                                <td
                                  className={`py-2.5 px-2 text-center font-mono ${
                                    l.varianceDays <= 0 ? 'text-emerald-700' : 'text-rose-700'
                                  }`}
                                >
                                  {l.varianceDays > 0 ? `+${l.varianceDays}` : l.varianceDays}d
                                </td>
                                <td className="py-2.5 px-3 text-center">
                                  <span
                                    className={`px-2.5 py-0.5 rounded-full font-extrabold text-[11px] ${
                                      ach
                                        ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                                        : 'bg-rose-50 text-rose-700 border border-rose-200'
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
              <section className="space-y-4">
                <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-3">
                  <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-xs flex items-center gap-3.5">
                    <div className="w-11 h-11 rounded-full bg-[#1f8ce6] text-white flex items-center justify-center shrink-0">
                      <PackageOpen className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div className="text-[11px] font-semibold text-slate-500">Jumlah PO Berstatus OPEN</div>
                      <div className="text-2xl font-bold text-slate-900 tabular-nums leading-tight mt-0.5">
                        {uniqueOpenPOCount} <span className="text-sm font-medium text-slate-500">PO</span>
                      </div>
                      <div className="text-[11px] text-slate-500">
                        Unique PO · <strong className="text-sky-700">{openLines.length} Line</strong> OPEN
                      </div>
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-xs flex items-center gap-3.5">
                    <div className="w-11 h-11 rounded-full bg-[#d96b1b] text-white flex items-center justify-center shrink-0">
                      <Package className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div className="text-[11px] font-semibold text-slate-500">Total Real Qty Open</div>
                      <div className="text-2xl font-bold text-slate-900 tabular-nums leading-tight mt-0.5 truncate">
                        {realQtyOpenTotal.toLocaleString('id-ID')}
                      </div>
                      <div className="text-[11px] text-slate-500">Qty PO - Cancel - Received</div>
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-xs flex items-center gap-3.5">
                    <div className="w-11 h-11 rounded-full bg-[#22a559] text-white flex items-center justify-center shrink-0">
                      <DollarSign className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div className="text-[11px] font-semibold text-slate-500">Total Value PO Open</div>
                      <div className="text-2xl font-bold text-slate-900 tabular-nums leading-tight mt-0.5 truncate">
                        {formatCompactIDR(openLines.reduce((s, l) => s + l.openValue, 0))}
                      </div>
                      <div className="text-[11px] text-slate-500">Real Qty Open × Unit Cost</div>
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-xs flex items-center gap-3.5">
                    <div className="w-11 h-11 rounded-full bg-[#c62828] text-white flex items-center justify-center shrink-0">
                      <AlertTriangle className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div className="text-[11px] font-semibold text-slate-500">PO Open Overdue</div>
                      <div className="text-2xl font-bold text-slate-900 tabular-nums leading-tight mt-0.5">
                        {openLines.filter((l) => l.slaStatus === 'NOT ACHIEVE').length}{' '}
                        <span className="text-sm font-medium text-slate-500">Line</span>
                      </div>
                      <div className="text-[11px] text-rose-700 font-medium">Melebihi Target Priority</div>
                    </div>
                  </div>
                </div>

                <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
                  <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-3">
                    <div>
                      <h3 className="text-sm font-extrabold text-slate-900">
                        Monitoring On Order / PO Open &amp; Real Qty Open
                      </h3>
                      <p className="text-xs text-slate-500">
                        Struktur standar <strong className="text-slate-700">66 kolom</strong> PO Open (<code className="text-sky-700">BU Name</code> s/d <code className="text-sky-700">Expedite Name</code>).
                      </p>
                    </div>
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          exportPOOpenExcel(appState, true, true);
                          showToast('Template PO Open (66 Kolom) berhasil diunduh.', 'success');
                        }}
                        className="inline-flex items-center gap-1.5 min-h-[36px] px-3 py-1.5 rounded-md bg-slate-100 hover:bg-slate-200 border border-slate-300 text-slate-800 font-semibold text-xs transition whitespace-nowrap"
                      >
                        <Download className="w-3.5 h-3.5" />
                        <span>Template PO Open (66 Kolom)</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          exportPOOpenExcel(appState, true, false);
                          showToast('Export PO Open (.xlsx - 66 Kolom) berhasil diunduh.', 'success');
                        }}
                        className="inline-flex items-center gap-1.5 min-h-[36px] px-3 py-1.5 rounded-md bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-xs transition whitespace-nowrap"
                      >
                        <FileSpreadsheet className="w-3.5 h-3.5" />
                        <span>Export PO Open (.xlsx)</span>
                      </button>
                      {!isViewer && (
                        <label
                          className={`inline-flex items-center gap-1.5 min-h-[36px] px-3 py-1.5 rounded-md font-semibold text-xs transition whitespace-nowrap ${
                            !isOnlineWriteReady || writeBusy
                              ? 'bg-slate-200 text-slate-500 cursor-not-allowed'
                              : 'bg-[#0b6bcb] hover:bg-[#0959a8] text-white cursor-pointer'
                          }`}
                        >
                          <Upload className="w-3.5 h-3.5" />
                          <span>Upload PO Open (.xlsx)</span>
                          <input
                            type="file"
                            accept=".xlsx,.xls,.csv"
                            disabled={!isOnlineWriteReady || writeBusy}
                            onChange={(e) => {
                              const file = e.target.files?.[0];
                              e.target.value = '';
                              if (file) void handleExcelImport(file, 'PRGR');
                            }}
                            className="hidden"
                          />
                        </label>
                      )}
                    </div>
                  </div>

                  <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3 pt-2 border-t border-slate-100">
                    <div className="inline-flex bg-slate-100 border border-slate-200 rounded-lg p-0.5 self-start">
                      <button
                        type="button"
                        onClick={() => setPoOpenViewMode('compact')}
                        className={`px-3 py-1.5 rounded-md text-[11px] font-bold transition ${
                          poOpenViewMode === 'compact'
                            ? 'bg-white text-slate-900 shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Ringkas (12 Kolom)
                      </button>
                      <button
                        type="button"
                        onClick={() => setPoOpenViewMode('full')}
                        className={`px-3 py-1.5 rounded-md text-[11px] font-bold transition ${
                          poOpenViewMode === 'full'
                            ? 'bg-[#0b6bcb] text-white shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Lengkap (66 Kolom Excel)
                      </button>
                    </div>
                    <div className="flex flex-wrap items-end gap-2">
                      <input
                        type="text"
                        value={poOpenSearch}
                        onChange={(e) => setPoOpenSearch(e.target.value)}
                        placeholder="Cari PO, MSR, PR, Item, Expedite..."
                        className="min-h-[38px] bg-white border border-slate-300 rounded-lg px-3 text-xs text-slate-900 w-60"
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

                  {(() => {
                    const filteredOpen = openLines.filter((l) => {
                      if (poOpenDept.length > 0 && !poOpenDept.includes(l.dept)) return false;
                      if (poOpenSearch.trim() && !matchesUniversalSearch(poOpenSearch, l)) return false;
                      return true;
                    });

                    if (poOpenViewMode === 'full') {
                      return (
                        <div className="overflow-x-auto border border-slate-300 rounded-lg max-h-[600px]">
                          <table className="w-full text-left border-collapse text-[11px] whitespace-nowrap">
                            <thead className="sticky top-0 z-10">
                              <tr className="bg-[#0b3558] text-white">
                                <th className="py-2 px-2.5 border-r border-white/15 text-center font-bold">#</th>
                                {PO_OPEN_HEADERS.map((h) => (
                                  <th
                                    key={h}
                                    className="py-2 px-2.5 border-r border-white/15 font-bold"
                                  >
                                    {h}
                                  </th>
                                ))}
                                {!isViewer && (
                                  <th className="py-2 px-2.5 text-center font-bold sticky right-0 bg-[#0b3558]">
                                    Aksi
                                  </th>
                                )}
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-200">
                              {filteredOpen.map((l, rowIdx) => {
                                const values = buildPOOpenRowValues(l);
                                return (
                                  <tr
                                    key={`${l.poNumber}-${l._idx}`}
                                    className="hover:bg-sky-50/60"
                                  >
                                    <td className="py-1.5 px-2.5 border-r border-slate-200 text-center text-slate-500 font-mono">
                                      {rowIdx + 1}
                                    </td>
                                    {values.map((val, colIdx) => (
                                      <td
                                        key={PO_OPEN_HEADERS[colIdx]}
                                        className={`py-1.5 px-2.5 border-r border-slate-200 font-mono ${
                                          colIdx === 53
                                            ? 'font-bold text-amber-700 bg-amber-50/40'
                                            : 'text-slate-800'
                                        }`}
                                      >
                                        {typeof val === 'number'
                                          ? val.toLocaleString('id-ID')
                                          : String(val ?? '')}
                                      </td>
                                    ))}
                                    {!isViewer && (
                                      <td className="py-1.5 px-2 text-center sticky right-0 bg-white border-l border-slate-200">
                                        <div className="inline-flex gap-1">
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
                                            className="px-2 py-1 rounded bg-emerald-600 hover:bg-emerald-500 text-white font-bold text-[10px]"
                                          >
                                            GR
                                          </button>
                                          <button
                                            type="button"
                                            onClick={() => openEditRecordModal('PRGR', l._idx)}
                                            className="px-2 py-1 rounded bg-amber-100 hover:bg-[#0b6bcb] text-amber-700 hover:text-white font-bold text-[10px]"
                                          >
                                            Edit
                                          </button>
                                        </div>
                                      </td>
                                    )}
                                  </tr>
                                );
                              })}
                              {filteredOpen.length === 0 && (
                                <tr>
                                  <td
                                    colSpan={PO_OPEN_HEADERS.length + (isViewer ? 1 : 2)}
                                    className="py-8 text-center text-slate-500"
                                  >
                                    Tidak ada baris PO Open yang sesuai filter.
                                  </td>
                                </tr>
                              )}
                            </tbody>
                          </table>
                        </div>
                      );
                    }

                    return (
                      <div className="overflow-x-auto border border-slate-200 rounded-xl">
                        <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                          <thead className="bg-slate-50 text-slate-700">
                            <tr>
                              <th className="py-2.5 px-3">PO Number</th>
                              <th className="py-2.5 px-3">MSR / PR</th>
                              <th className="py-2.5 px-3">Item Number</th>
                              <th className="py-2.5 px-3">Description</th>
                              <th className="py-2.5 px-2">Prio</th>
                              <th className="py-2.5 px-2">Dept</th>
                              <th className="py-2.5 px-2 text-right">Qty PO</th>
                              <th className="py-2.5 px-2 text-right">Received</th>
                              <th className="py-2.5 px-2 text-right text-amber-700">Real Qty Open</th>
                              <th className="py-2.5 px-3 text-right">Open Value</th>
                              <th className="py-2.5 px-2 text-center">Aging / Target</th>
                              {!isViewer && <th className="py-2.5 px-3 text-center">Aksi</th>}
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200">
                            {filteredOpen.map((l) => {
                              const overdue = l.slaStatus === 'NOT ACHIEVE';
                              return (
                                <tr key={`${l.poNumber}-${l._idx}`} className="hover:bg-slate-50">
                                  <td className="py-2.5 px-3 font-mono font-bold text-slate-800">{l.poNumber}</td>
                                  <td className="py-2.5 px-3 font-mono text-slate-700">
                                    {l.msrNumber} / <span className="text-amber-700">{l.prNumber}</span>
                                  </td>
                                  <td className="py-2.5 px-3 font-mono font-bold text-sky-700">{l.itemNumber}</td>
                                  <td className="py-2.5 px-3 text-slate-800">{l.description}</td>
                                  <td className="py-2.5 px-2">
                                    <span className="px-2 py-0.5 rounded bg-slate-100 font-bold text-amber-700">
                                      P{l.prioRule.code}
                                    </span>
                                  </td>
                                  <td className="py-2.5 px-2 font-bold">{l.dept}</td>
                                  <td className="py-2.5 px-2 text-right font-mono tabular-nums">{l.qtyPo}</td>
                                  <td className="py-2.5 px-2 text-right font-mono text-emerald-700 tabular-nums">
                                    {l.receivedQty}
                                  </td>
                                  <td className="py-2.5 px-2 text-right font-mono font-black text-amber-700 tabular-nums">
                                    {l.realQtyOpen}
                                  </td>
                                  <td className="py-2.5 px-3 text-right font-mono tabular-nums">
                                    {formatIDR(l.openValue)}
                                  </td>
                                  <td className="py-2.5 px-2 text-center font-mono">
                                    <span
                                      className={`px-2 py-0.5 rounded font-bold ${
                                        overdue
                                          ? 'bg-rose-500/20 text-rose-700'
                                          : 'bg-emerald-500/20 text-emerald-700'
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
                                          className="min-h-[34px] px-2.5 py-1 rounded-lg bg-amber-100 hover:bg-[#0b6bcb] text-amber-700 hover:text-white font-bold text-[11px]"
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
                    );
                  })()}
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
              <BacklogReportTab
                appState={appState}
                isViewer={isViewer}
                onSaveBacklogOverride={(key: string, patch: BacklogOverride) => {
                  if (isViewer || !isOnlineWriteReady || !firebaseUser) {
                    showToast(
                      offlineReason || 'Cloud offline atau mode Viewer — perubahan Backlog dikunci.',
                      'error'
                    );
                    return;
                  }
                  const cur = appStateRef.current;
                  const nextBacklogOverrides = {
                    ...(cur.backlogOverrides || {}),
                    [key]: {
                      ...(cur.backlogOverrides?.[key] || {}),
                      ...patch,
                    },
                  };
                  const modMeta = buildModuleMeta(
                    `Backlog (${key})`,
                    Object.keys(nextBacklogOverrides).length,
                    'EDIT_BACKLOG'
                  );
                  updateStateWithAudit(
                    (s) => ({
                      ...s,
                      backlogOverrides: {
                        ...(s.backlogOverrides || {}),
                        [key]: {
                          ...(s.backlogOverrides?.[key] || {}),
                          ...patch,
                        },
                      },
                    }),
                    'EDIT_BACKLOG',
                    key,
                    `Update WO / Install Date Backlog (${patch.workOrderNo || '-'})`,
                    undefined,
                    { key: 'extra', meta: modMeta }
                  );
                  void enqueueFuelLubeCloudSync(async () => {
                    await verifyServerOnlineForWrite(true);
                    await syncWorkspaceModulesData({
                      extraData: {
                        readinessItems: cur.readinessItems || [],
                        tyreConfig: cur.tyreConfig || {},
                        backlogOverrides: nextBacklogOverrides,
                      },
                      moduleKey: 'extra',
                      moduleMeta: modMeta,
                    });
                  }).catch((err) => {
                    showToast(
                      'Gagal menyinkronkan Backlog ke Cloud: ' +
                        ((err as Error)?.message || 'Koneksi bermasalah'),
                      'error'
                    );
                  });
                }}
                showToast={showToast}
              />
            )}

            {activeTab === 'tab-tyre' && (
              <TyreMonitoringTab
                appState={appState}
                invHub={invHub}
                isViewer={isViewer}
                onSaveTyreConfig={(key: string, patch: TyreConfigItem) => {
                  if (isViewer || !isOnlineWriteReady || !firebaseUser) {
                    showToast(
                      offlineReason || 'Cloud offline atau mode Viewer — perubahan Tyre dikunci.',
                      'error'
                    );
                    return;
                  }
                  const cur = appStateRef.current;
                  const nextTyreConfig = {
                    ...(cur.tyreConfig || {}),
                    [key]: {
                      ...(cur.tyreConfig?.[key] || {}),
                      ...patch,
                    },
                  };
                  const modMeta = buildModuleMeta(
                    `Tyre (${key})`,
                    Object.keys(nextTyreConfig).length,
                    'EDIT_TYRE_CONFIG'
                  );
                  updateStateWithAudit(
                    (s) => ({
                      ...s,
                      tyreConfig: {
                        ...(s.tyreConfig || {}),
                        [key]: {
                          ...(s.tyreConfig?.[key] || {}),
                          ...patch,
                        },
                      },
                    }),
                    'EDIT_TYRE_CONFIG',
                    key,
                    `Update Monitoring Tyre (${key})`,
                    undefined,
                    { key: 'extra', meta: modMeta }
                  );
                  void enqueueFuelLubeCloudSync(async () => {
                    await verifyServerOnlineForWrite(true);
                    await syncWorkspaceModulesData({
                      extraData: {
                        readinessItems: cur.readinessItems || [],
                        tyreConfig: nextTyreConfig,
                        backlogOverrides: cur.backlogOverrides || {},
                      },
                      moduleKey: 'extra',
                      moduleMeta: modMeta,
                    });
                  }).catch((err) => {
                    showToast(
                      'Gagal menyinkronkan Monitoring Tyre ke Cloud: ' +
                        ((err as Error)?.message || 'Koneksi bermasalah'),
                      'error'
                    );
                  });
                }}
                showToast={showToast}
              />
            )}

            {activeTab === 'tab-movement' && (
              <MaterialMovementTab
                appState={appState}
                invHub={invHub}
                isViewer={isViewer}
                onAddReadinessItems={(newItems: ReadinessItem[]) => {
                  if (isViewer || !isOnlineWriteReady || !firebaseUser) {
                    showToast(
                      offlineReason || 'Cloud offline atau mode Viewer — perubahan Readiness dikunci.',
                      'error'
                    );
                    return;
                  }
                  const cur = appStateRef.current;
                  const existing = [...(cur.readinessItems || [])];
                  const seen = new Set(existing.map((x) => String(x.itemNumber || '').trim().toUpperCase()));
                  newItems.forEach((it) => {
                    const k = String(it.itemNumber || '').trim().toUpperCase();
                    if (k && !seen.has(k)) {
                      seen.add(k);
                      existing.push(it);
                    }
                  });
                  const modMeta = buildModuleMeta(
                    `Readiness (+${newItems.length} item)`,
                    existing.length,
                    'ADD_READINESS_ITEMS'
                  );
                  updateStateWithAudit(
                    (s) => {
                      const prevList = [...(s.readinessItems || [])];
                      const prevSeen = new Set(prevList.map((x) => String(x.itemNumber || '').trim().toUpperCase()));
                      newItems.forEach((it) => {
                        const k = String(it.itemNumber || '').trim().toUpperCase();
                        if (k && !prevSeen.has(k)) {
                          prevSeen.add(k);
                          prevList.push(it);
                        }
                      });
                      return { ...s, readinessItems: prevList };
                    },
                    'ADD_READINESS_ITEMS',
                    `${newItems.length} item`,
                    `Tambahkan ${newItems.length} item dari Material Movement ke Readiness Item List GAG`,
                    undefined,
                    { key: 'extra', meta: modMeta }
                  );
                  void enqueueFuelLubeCloudSync(async () => {
                    await verifyServerOnlineForWrite(true);
                    await syncWorkspaceModulesData({
                      extraData: {
                        readinessItems: existing,
                        tyreConfig: cur.tyreConfig || {},
                        backlogOverrides: cur.backlogOverrides || {},
                      },
                      moduleKey: 'extra',
                      moduleMeta: modMeta,
                    });
                  }).catch((err) => {
                    showToast(
                      'Gagal menyinkronkan Readiness List ke Cloud: ' +
                        ((err as Error)?.message || 'Koneksi bermasalah'),
                      'error'
                    );
                  });
                }}
                showToast={showToast}
              />
            )}

            {activeTab === 'tab-readiness' && (
              <ReadinessListTab
                appState={appState}
                invHub={invHub}
                isViewer={isViewer}
                onReplaceReadinessItems={(items: ReadinessItem[]) => {
                  if (isViewer || !isOnlineWriteReady || !firebaseUser) {
                    showToast(
                      offlineReason || 'Cloud offline atau mode Viewer — import Readiness dikunci.',
                      'error'
                    );
                    return;
                  }
                  const cur = appStateRef.current;
                  const modMeta = buildModuleMeta(
                    `Readiness Import (${items.length} item)`,
                    items.length,
                    'IMPORT_READINESS_LIST'
                  );
                  updateStateWithAudit(
                    (s) => ({ ...s, readinessItems: items }),
                    'IMPORT_READINESS_LIST',
                    `${items.length} item`,
                    `Import Excel Readiness Item List GAG (${items.length} baris)`,
                    undefined,
                    { key: 'extra', meta: modMeta }
                  );
                  void enqueueFuelLubeCloudSync(async () => {
                    await verifyServerOnlineForWrite(true);
                    await syncWorkspaceModulesData({
                      extraData: {
                        readinessItems: items,
                        tyreConfig: cur.tyreConfig || {},
                        backlogOverrides: cur.backlogOverrides || {},
                      },
                      moduleKey: 'extra',
                      moduleMeta: modMeta,
                    });
                  }).catch((err) => {
                    showToast(
                      'Gagal menyinkronkan Readiness Import ke Cloud: ' +
                        ((err as Error)?.message || 'Koneksi bermasalah'),
                      'error'
                    );
                  });
                }}
                onUpdateReadinessItem={(itemNumber: string, patch: Partial<ReadinessItem>) => {
                  if (isViewer || !isOnlineWriteReady || !firebaseUser) {
                    showToast(
                      offlineReason || 'Cloud offline atau mode Viewer — edit Readiness dikunci.',
                      'error'
                    );
                    return;
                  }
                  const target = String(itemNumber || '').trim().toUpperCase();
                  const cur = appStateRef.current;
                  const nextItems = (cur.readinessItems || []).map((it) =>
                    String(it.itemNumber || '').trim().toUpperCase() === target
                      ? { ...it, ...patch }
                      : it
                  );
                  const modMeta = buildModuleMeta(
                    `Readiness (${itemNumber})`,
                    nextItems.length,
                    'EDIT_READINESS_ITEM'
                  );
                  updateStateWithAudit(
                    (s) => ({
                      ...s,
                      readinessItems: (s.readinessItems || []).map((it) =>
                        String(it.itemNumber || '').trim().toUpperCase() === target
                          ? { ...it, ...patch }
                          : it
                      ),
                    }),
                    'EDIT_READINESS_ITEM',
                    itemNumber,
                    `Update MIN/MAX/CIFD/Remarks Readiness Item (${itemNumber})`,
                    undefined,
                    { key: 'extra', meta: modMeta }
                  );
                  void enqueueFuelLubeCloudSync(async () => {
                    await verifyServerOnlineForWrite(true);
                    await syncWorkspaceModulesData({
                      extraData: {
                        readinessItems: nextItems,
                        tyreConfig: cur.tyreConfig || {},
                        backlogOverrides: cur.backlogOverrides || {},
                      },
                      moduleKey: 'extra',
                      moduleMeta: modMeta,
                    });
                  }).catch((err) => {
                    showToast(
                      'Gagal menyinkronkan Readiness Item ke Cloud: ' +
                        ((err as Error)?.message || 'Koneksi bermasalah'),
                      'error'
                    );
                  });
                }}
                onDeleteReadinessItem={(itemNumber: string) => {
                  if (isViewer || !isOnlineWriteReady || !firebaseUser) {
                    showToast(
                      offlineReason || 'Cloud offline atau mode Viewer — hapus Readiness dikunci.',
                      'error'
                    );
                    return;
                  }
                  const target = String(itemNumber || '').trim().toUpperCase();
                  const cur = appStateRef.current;
                  const nextItems = (cur.readinessItems || []).filter(
                    (it) => String(it.itemNumber || '').trim().toUpperCase() !== target
                  );
                  const modMeta = buildModuleMeta(
                    `Readiness Del (${itemNumber})`,
                    nextItems.length,
                    'DELETE_READINESS_ITEM'
                  );
                  updateStateWithAudit(
                    (s) => ({
                      ...s,
                      readinessItems: (s.readinessItems || []).filter(
                        (it) => String(it.itemNumber || '').trim().toUpperCase() !== target
                      ),
                    }),
                    'DELETE_READINESS_ITEM',
                    itemNumber,
                    `Hapus item dari Readiness Item List GAG (${itemNumber})`,
                    undefined,
                    { key: 'extra', meta: modMeta }
                  );
                  void enqueueFuelLubeCloudSync(async () => {
                    await verifyServerOnlineForWrite(true);
                    await syncWorkspaceModulesData({
                      extraData: {
                        readinessItems: nextItems,
                        tyreConfig: cur.tyreConfig || {},
                        backlogOverrides: cur.backlogOverrides || {},
                      },
                      moduleKey: 'extra',
                      moduleMeta: modMeta,
                    });
                  }).catch((err) => {
                    showToast(
                      'Gagal menyinkronkan Hapus Readiness ke Cloud: ' +
                        ((err as Error)?.message || 'Koneksi bermasalah'),
                      'error'
                    );
                  });
                }}
                showToast={showToast}
              />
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
                <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
                  <div>
                    <h2 className="text-base font-extrabold text-slate-900">
                      Form Khusus Import &amp; Export Excel (.xlsx) per Dataset
                    </h2>
                    <p className="text-xs text-slate-500 mt-0.5">
                      Upload <strong className="text-amber-700">SOH</strong> otomatis mengganti daftar SKU aktif (SKU tidak diupload menjadi <strong className="text-rose-700">Non-Active &amp; tidak terbaca</strong>) dan mereset stok Oracle &amp; PR-GR agar tidak tertumpuk dengan periode sebelumnya.
                    </p>
                  </div>
                  <div className="flex flex-wrap items-center gap-2 shrink-0">
                    {!isViewer && (
                      <div className="flex items-center gap-2 bg-slate-50 border border-slate-300 rounded-xl px-3 py-1.5">
                        <span className="text-[11px] font-bold text-slate-500 whitespace-nowrap">
                          Tanggal Update:
                        </span>
                        <input
                          type="date"
                          disabled={!isOnlineWriteReady || writeBusy}
                          value={syncDateDraft}
                          onChange={(e) => setSyncDateDraft(e.target.value)}
                          className="bg-transparent text-xs font-mono font-bold text-amber-700 focus:outline-none disabled:opacity-50"
                        />
                        <button
                          type="button"
                          disabled={!isOnlineWriteReady || writeBusy}
                          onClick={() => handleUpdateSyncDate(syncDateDraft)}
                          className="min-h-[32px] px-3 py-1 rounded-lg bg-[#0b6bcb] hover:bg-[#0959a8] disabled:opacity-45 disabled:cursor-not-allowed text-white font-extrabold text-[11px] whitespace-nowrap"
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
                <div className="bg-white border border-cyan-200 rounded-lg p-5 space-y-4">
                  <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
                    <div>
                      <div className="text-[11px] font-extrabold uppercase tracking-wider text-cyan-700">
                        Bantu Samakan Format Import &amp; Export Excel
                      </div>
                      <h3 className="text-sm font-extrabold text-slate-900 mt-0.5">
                        Lampirkan / Analisa File Excel (.xlsx / .xls / .csv) Anda di Sini
                      </h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        Karena file <code className="text-cyan-700">.xlsx</code> tidak bisa di-upload langsung di chat, pilih file Excel Anda di sini, klik <strong className="text-cyan-700">Analisa File Excel</strong>, lalu klik <strong className="text-amber-700">Salin Semua Struktur Kolom</strong> &amp; <strong className="text-slate-900">Paste (Ctrl+V)</strong> ke chat.
                      </p>
                    </div>
                    <div className="flex flex-wrap items-center gap-2 shrink-0">
                      <input
                        key={inspectInputKey}
                        type="file"
                        accept=".xlsx,.xls,.csv"
                        onChange={(e) => setPendingInspectFile(e.target.files?.[0] || null)}
                        className="block w-full sm:w-auto max-w-xs text-xs text-slate-700 file:mr-2.5 file:py-2 file:px-3 file:rounded-xl file:border-0 file:text-xs file:font-extrabold file:bg-slate-100 file:text-slate-900 hover:file:bg-slate-200 cursor-pointer"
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
                          className="min-h-[40px] px-3 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs"
                        >
                          Batal
                        </button>
                      )}
                    </div>
                  </div>

                  {excelInspection && (
                    <div className="pt-3 border-t border-slate-200 space-y-3">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div className="text-xs font-bold text-slate-800">
                          File: <span className="text-amber-700">{excelInspection.fileName}</span>{' '}
                          <span className="text-slate-500">({excelInspection.sheets.length} sheet ditemukan)</span>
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
                          className="min-h-[36px] px-3 py-1.5 rounded-xl bg-cyan-600/20 hover:bg-cyan-600/35 border border-cyan-500/50 text-xs font-extrabold text-cyan-700"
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
                                ? 'bg-[#0b6bcb] text-white'
                                : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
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
                          <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 space-y-3">
                            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                              <span className="font-bold text-slate-900">
                                Sheet: {activeSheet.sheetName} &bull; Header di baris ke-{activeSheet.headerRowIndex} &bull; {activeSheet.rowCount} baris data
                              </span>
                            </div>
                            <div className="overflow-x-auto">
                              <table className="w-full text-left text-xs border-collapse">
                                <thead>
                                  <tr className="border-b border-slate-200 text-slate-500">
                                    <th className="py-1.5 pr-4 font-bold">Nama Kolom Excel</th>
                                    <th className="py-1.5 font-bold">Contoh Data Baris Pertama</th>
                                  </tr>
                                </thead>
                                <tbody>
                                  {activeSheet.headers.map((h) => (
                                    <tr key={h} className="border-b border-slate-200">
                                      <td className="py-1.5 pr-4 font-mono text-amber-700 font-semibold">{h}</td>
                                      <td className="py-1.5 text-slate-700">
                                        {activeSheet.sampleRow[h] || <span className="text-slate-600">-</span>}
                                      </td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>

                            {!isViewer && inspectFileObj && (
                              <div className="pt-2 border-t border-slate-200 flex flex-wrap items-center gap-2">
                                <span className="text-xs font-bold text-slate-700">
                                  Impor sheet ini ke dataset:
                                </span>
                                <select
                                  value={inspectImportType}
                                  onChange={(e) => setInspectImportType(e.target.value as ImportDatasetType)}
                                  className="min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs font-bold text-slate-900"
                                >
                                  <option value="SOH">SOH SYSTEM (28 Kolom)</option>
                                  <option value="PRGR">PR-GR (PO Open &amp; SLA 66 Kolom)</option>
                                  <option value="ITEM_MASTER">DATA MASTER (31 Kolom)</option>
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
                  <div className="bg-white border border-blue-200 rounded-lg p-5 space-y-4">
                    <div>
                      <span className="px-2.5 py-0.5 rounded bg-blue-50 text-blue-700 text-[10px] font-extrabold uppercase">
                        FORM 1 &bull; SOH SYSTEM (ORACLE)
                      </span>
                      <h3 className="text-sm font-extrabold text-slate-900 mt-1">
                        Import / Export Tabel SOH SYSTEM
                      </h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        Format 28 kolom SOH: <code className="text-slate-800">Item Number, Description, Organization Code, Subinventory, Stock-on-Hand, UoM, Source, MSR Priority, Remarks, Long Description, ..., Last GR Date, Last GR Type</code>.
                      </p>
                      <div className="mt-2 text-[11px] text-slate-500 font-mono">
                        Last Update: <span className="text-amber-700 font-bold">{appState.moduleUpdates?.soh?.at || appState.sohSyncDate}</span> &bull; {appState.moduleUpdates?.soh?.by || '-'}
                      </div>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          downloadDatasetTemplate('SOH', appState);
                          showToast('Template Data Table SOH SYSTEM diunduh.', 'success');
                        }}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-xs font-bold text-slate-800 border border-slate-300"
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
                      <div className="pt-3 border-t border-slate-200 space-y-2.5">
                        <label className="flex items-center gap-2 text-[11px] font-bold text-slate-700 cursor-pointer select-none">
                          <input
                            type="checkbox"
                            checked={syncSohStartWithOracle}
                            onChange={(e) => setSyncSohStartWithOracle(e.target.checked)}
                            className="w-4 h-4 rounded accent-[#0b6bcb]"
                          />
                          <span>
                            Sekaligus timpa kolom <strong className="text-amber-700">Start Qty</strong> ke nilai SOH Oracle
                            (nonaktifkan agar Stock Awal Tahun tidak berubah)
                          </span>
                        </label>
                        <label className="block text-[11px] font-bold text-slate-700">
                          Pilih File SOH SYSTEM (.xlsx / .csv) lalu klik Upload:
                        </label>
                        <input
                          key={importInputKeys.SOH || 0}
                          type="file"
                          disabled={!isOnlineWriteReady || writeBusy}
                          accept=".xlsx,.xls,.csv"
                          onChange={(e) => stageImportFile('SOH', e.target.files?.[0] || null)}
                          className="block w-full text-xs text-slate-700 file:mr-3 file:py-2 file:px-3.5 file:rounded-xl file:border-0 file:text-xs file:font-extrabold file:bg-slate-100 file:text-slate-900 hover:file:bg-slate-200 cursor-pointer disabled:opacity-45"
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
                              className="min-h-[40px] px-3 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold"
                            >
                              Batal
                            </button>
                          )}
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Form 2: PR-GR / PO OPEN */}
                  <div className="bg-white border border-amber-200 rounded-lg p-5 space-y-4">
                    <div>
                      <span className="px-2.5 py-0.5 rounded bg-amber-50 text-amber-700 text-[10px] font-extrabold uppercase">
                        FORM 2 &bull; PO OPEN / PROCUREMENT PR-GR
                      </span>
                      <h3 className="text-sm font-extrabold text-slate-900 mt-1">
                        Import / Export Tabel PO Open &amp; PR-GR (66 Kolom)
                      </h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        Format 66 kolom PO Open / PR-GR: <code className="text-slate-800">BU Name, PR Number, PO/CR Number, Part Number, O/S Supply, ... Group, Expedite Name</code>.
                      </p>
                      <div className="mt-2 text-[11px] text-slate-500 font-mono">
                        Last Update: <span className="text-amber-700 font-bold">{appState.moduleUpdates?.prgr?.at || appState.prgrSyncDate}</span> &bull; {appState.moduleUpdates?.prgr?.by || '-'}
                      </div>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          exportPOOpenExcel(appState, true, true);
                          showToast('Template PO Open kosong (66 kolom) diunduh.', 'success');
                        }}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-sky-50 hover:bg-sky-100 text-xs font-bold text-[#0b6bcb] border border-sky-200"
                      >
                        Template PO Open Kosong (66 Kolom)
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          downloadDatasetTemplate('PRGR', appState);
                          showToast('Template Data Table PR-GR (66 kolom) diunduh.', 'success');
                        }}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-xs font-bold text-slate-800 border border-slate-300"
                      >
                        Template PR-GR (Data Table)
                      </button>
                      <button
                        type="button"
                        onClick={() => exportPOOpenExcel(appState, false, false)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-amber-600 hover:bg-amber-500 text-white text-xs font-bold"
                      >
                        Export PR-GR (.xlsx)
                      </button>
                    </div>
                    {!isViewer && (
                      <div className="pt-3 border-t border-slate-200 space-y-2.5">
                        <label className="block text-[11px] font-bold text-slate-700">
                          Pilih File PR-GR (.xlsx / .csv) lalu klik Upload:
                        </label>
                        <input
                          key={importInputKeys.PRGR || 0}
                          type="file"
                          disabled={!isOnlineWriteReady || writeBusy}
                          accept=".xlsx,.xls,.csv"
                          onChange={(e) => stageImportFile('PRGR', e.target.files?.[0] || null)}
                          className="block w-full text-xs text-slate-700 file:mr-3 file:py-2 file:px-3.5 file:rounded-xl file:border-0 file:text-xs file:font-extrabold file:bg-slate-100 file:text-slate-900 hover:file:bg-slate-200 cursor-pointer disabled:opacity-45"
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
                              className="min-h-[40px] px-3 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold"
                            >
                              Batal
                            </button>
                          )}
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Form 3: ITEM MASTER */}
                  <div className="bg-white border border-amber-300 rounded-lg p-5 space-y-4">
                    <div>
                      <span className="px-2.5 py-0.5 rounded bg-amber-100 text-amber-700 text-[10px] font-extrabold uppercase">
                        FORM 3 &bull; ITEM MASTER (ORACLE)
                      </span>
                      <h3 className="text-sm font-extrabold text-slate-900 mt-1">
                        Import / Export Item Master
                      </h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        Format 31 kolom Data Master: <code className="text-amber-700">Organization, Item, Description, Active, Stockable, Purchasable, Transactable, ..., Commodity, Value/Item, Value Total, Valuation Unit, Storage, Last GR, Last GR Remark, Rank, MM, Now, Aging Last GR, OC, OC Level, OC &amp; Rank, Move Category</code>.
                      </p>
                      <div className="mt-2 text-[11px] text-slate-500 font-mono">
                        Last Update: <span className="text-amber-700 font-bold">{appState.moduleUpdates?.itemMaster?.at || appState.sohSyncDate}</span> &bull; {appState.moduleUpdates?.itemMaster?.by || '-'}
                      </div>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          downloadDatasetTemplate('ITEM_MASTER', appState);
                          showToast('Template Data Table Item Master diunduh.', 'success');
                        }}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-xs font-bold text-slate-800 border border-slate-300"
                      >
                        Template Item Master (Data Table)
                      </button>
                      <button
                        type="button"
                        onClick={() => exportSpecificDataset('ITEM_MASTER', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-[#0b6bcb] hover:bg-[#0959a8] text-white text-xs font-extrabold"
                      >
                        Export Item Master (.xlsx)
                      </button>
                    </div>
                    {!isViewer && (
                      <div className="pt-3 border-t border-slate-200 space-y-2.5">
                        <label className="block text-[11px] font-bold text-slate-700">
                          Pilih File Item Master (.xlsx / .csv) lalu klik Upload:
                        </label>
                        <input
                          key={importInputKeys.ITEM_MASTER || 0}
                          type="file"
                          disabled={!isOnlineWriteReady || writeBusy}
                          accept=".xlsx,.xls,.csv"
                          onChange={(e) => stageImportFile('ITEM_MASTER', e.target.files?.[0] || null)}
                          className="block w-full text-xs text-slate-700 file:mr-3 file:py-2 file:px-3.5 file:rounded-xl file:border-0 file:text-xs file:font-extrabold file:bg-slate-100 file:text-slate-900 hover:file:bg-slate-200 cursor-pointer disabled:opacity-45"
                        />
                        <div className="flex flex-wrap items-center gap-2">
                          <button
                            type="button"
                            disabled={!pendingImportFiles.ITEM_MASTER || !isOnlineWriteReady || writeBusy}
                            onClick={() => submitStagedImport('ITEM_MASTER')}
                            className="min-h-[40px] px-4 py-2 rounded-xl bg-[#0b6bcb] hover:bg-[#0959a8] disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold transition"
                          >
                            {!isOnlineWriteReady ? 'Upload Terkunci (Offline)' : 'Upload & Proses Item Master'}
                          </button>
                          {pendingImportFiles.ITEM_MASTER && (
                            <button
                              type="button"
                              onClick={() => clearStagedImportFile('ITEM_MASTER')}
                              className="min-h-[40px] px-3 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold"
                            >
                              Batal
                            </button>
                          )}
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Form 4: KARYAWAN, EQUIPMENT & LOG GR/GI */}
                  <div className="bg-white border border-emerald-200 rounded-lg p-5 space-y-4">
                    <div>
                      <span className="px-2.5 py-0.5 rounded bg-emerald-50 text-emerald-700 text-[10px] font-extrabold uppercase">
                        FORM 4 &bull; KARYAWAN, EQUIPMENT &amp; LOG TRANSAKSI
                      </span>
                      <h3 className="text-sm font-extrabold text-slate-900 mt-1">
                        Import / Export Karyawan, Equipment, GR, GI &amp; Tanda Terima
                      </h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        Semua template Data Table menggunakan isi tabel aktif dan dapat langsung diimpor kembali.
                      </p>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button
                        type="button"
                        onClick={() => downloadDatasetTemplate('GR', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-xs font-bold text-slate-800 border border-slate-300"
                      >
                        Template GR
                      </button>
                      <button
                        type="button"
                        onClick={() => downloadDatasetTemplate('GI', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-xs font-bold text-slate-800 border border-slate-300"
                      >
                        Template GI
                      </button>
                      <button
                        type="button"
                        onClick={() => downloadDatasetTemplate('EMPLOYEE', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-xs font-bold text-slate-800 border border-slate-300"
                      >
                        Template Karyawan
                      </button>
                      <button
                        type="button"
                        onClick={() => downloadDatasetTemplate('EQUIPMENT', appState)}
                        className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-xs font-bold text-slate-800 border border-slate-300"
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
                      <div className="pt-3 border-t border-slate-200 grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                        <div className="space-y-2 bg-slate-50 border border-slate-200 rounded-xl p-3">
                          <label className="block text-[11px] font-bold text-slate-700">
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
                            className="block w-full text-xs text-slate-700 file:mr-2 file:py-1.5 file:px-3 file:rounded-lg file:border-0 file:text-xs file:font-extrabold file:bg-slate-100 file:text-slate-900 cursor-pointer disabled:opacity-45"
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
                                className="min-h-[36px] px-2.5 py-1.5 rounded-lg bg-slate-100 text-slate-700 text-xs font-bold"
                              >
                                Batal
                              </button>
                            )}
                          </div>
                        </div>

                        <div className="space-y-2 bg-slate-50 border border-slate-200 rounded-xl p-3">
                          <label className="block text-[11px] font-bold text-slate-700">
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
                            className="block w-full text-xs text-slate-700 file:mr-2 file:py-1.5 file:px-3 file:rounded-lg file:border-0 file:text-xs file:font-extrabold file:bg-slate-100 file:text-slate-900 cursor-pointer disabled:opacity-45"
                          />
                          <div className="flex items-center gap-2">
                            <button
                              type="button"
                              disabled={!pendingImportFiles.GI || !isOnlineWriteReady || writeBusy}
                              onClick={() => submitStagedImport('GI')}
                              className="min-h-[36px] px-3 py-1.5 rounded-lg bg-[#0b6bcb] hover:bg-[#0959a8] disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                            >
                              Upload GI
                            </button>
                            {pendingImportFiles.GI && (
                              <button
                                type="button"
                                onClick={() => clearStagedImportFile('GI')}
                                className="min-h-[36px] px-2.5 py-1.5 rounded-lg bg-slate-100 text-slate-700 text-xs font-bold"
                              >
                                Batal
                              </button>
                            )}
                          </div>
                        </div>

                        <div className="space-y-2 bg-slate-50 border border-slate-200 rounded-xl p-3">
                          <label className="block text-[11px] font-bold text-slate-700">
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
                            className="block w-full text-xs text-slate-700 file:mr-2 file:py-1.5 file:px-3 file:rounded-lg file:border-0 file:text-xs file:font-extrabold file:bg-slate-100 file:text-slate-900 cursor-pointer disabled:opacity-45"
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
                                className="min-h-[36px] px-2.5 py-1.5 rounded-lg bg-slate-100 text-slate-700 text-xs font-bold"
                              >
                                Batal
                              </button>
                            )}
                          </div>
                        </div>

                        <div className="space-y-2 bg-slate-50 border border-slate-200 rounded-xl p-3">
                          <label className="block text-[11px] font-bold text-slate-700">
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
                            className="block w-full text-xs text-slate-700 file:mr-2 file:py-1.5 file:px-3 file:rounded-lg file:border-0 file:text-xs file:font-extrabold file:bg-slate-100 file:text-slate-900 cursor-pointer disabled:opacity-45"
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
                                className="min-h-[36px] px-2.5 py-1.5 rounded-lg bg-slate-100 text-slate-700 text-xs font-bold"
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
                  <div className="bg-white border border-cyan-200 rounded-lg p-5 space-y-4 md:col-span-2">
                    <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                      <div>
                        <span className="px-2.5 py-0.5 rounded bg-cyan-50 text-cyan-700 text-[10px] font-extrabold uppercase">
                          FORM 5 &bull; STOCK AWAL TAHUN (START QTY)
                        </span>
                        <h3 className="text-sm font-extrabold text-slate-900 mt-1">
                          Import / Export Stock Awal Tahun (Masuk ke Kolom Start)
                        </h3>
                        <p className="text-xs text-slate-500 mt-0.5">
                          Format 8 kolom: <code className="text-cyan-700">PART NUMBER, PART NUMBER ALTERNATIV, DESCRIPTION, MATERIAL CATEGORY, SUB INVENTORY, SUB LOCATOR, EQUIPMENT, START QTY 2026</code>.
                        </p>
                        <div className="mt-1.5 text-[11px] text-slate-500 font-mono">
                          Last Update: <span className="text-amber-700 font-bold">{appState.moduleUpdates?.startStock?.at || '-'}</span> &bull; {appState.moduleUpdates?.startStock?.by || '-'}
                        </div>
                      </div>
                      <div className="flex flex-wrap gap-2 shrink-0">
                        <button
                          type="button"
                          onClick={() => {
                            downloadDatasetTemplate('START_STOCK', appState);
                            showToast('Template Data Table Stock Awal Tahun diunduh.', 'success');
                          }}
                          className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-xs font-bold text-slate-800 border border-slate-300"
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
                      <div className="pt-3 border-t border-slate-200 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                        <input
                          key={importInputKeys.START_STOCK || 0}
                          type="file"
                          disabled={!isOnlineWriteReady || writeBusy}
                          accept=".xlsx,.xls,.csv"
                          onChange={(e) => stageImportFile('START_STOCK', e.target.files?.[0] || null)}
                          className="block w-full sm:w-auto text-xs text-slate-700 file:mr-3 file:py-2 file:px-3.5 file:rounded-xl file:border-0 file:text-xs file:font-extrabold file:bg-slate-100 file:text-slate-900 hover:file:bg-slate-200 cursor-pointer disabled:opacity-45"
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
                              className="min-h-[40px] px-3 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold"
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
                  const rawPin = updated.pin ? String(updated.pin).trim() : '';
                  const prevUser = appStateRef.current.users[idx];
                  if (rawPin && rawPin.length < 4) {
                    showToast('Password baru minimal 4 karakter!', 'error');
                    return false;
                  }
                  if (!prevUser && !rawPin) {
                    showToast('Masukkan password untuk akun operator!', 'error');
                    return false;
                  }
                  return runOnlineWrite(async () => {
                    const finalUser: UserAccount = {
                      ...updated,
                      pin: '',
                      hasPin: rawPin ? true : Boolean(prevUser?.hasPin),
                    };
                    const nextUsers = appStateRef.current.users.map((u, i) =>
                      i === idx ? finalUser : u
                    );
                    const meta = buildModuleMeta(finalUser.username, nextUsers.length, 'OPERATOR_SYNC');

                    await syncOperatorAccount(
                      { ...updated, pin: rawPin },
                      firebaseUser!.uid,
                      prevUser?.username,
                      meta
                    );
                    updateStateWithAudit(
                      (s) => ({ ...s, users: nextUsers }),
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
                      try {
                        sessionStorage.setItem(SESSION_KEY, JSON.stringify(finalUser));
                      } catch {}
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
                  const rawPin = newUser.pin ? String(newUser.pin).trim() : '';
                  if (rawPin.length < 4) {
                    showToast('Password operator baru minimal 4 karakter!', 'error');
                    return false;
                  }
                  return runOnlineWrite(async () => {
                    const finalUser: UserAccount = { ...newUser, pin: '', hasPin: true };
                    const nextUsers = [...appStateRef.current.users, finalUser];
                    const meta = buildModuleMeta(finalUser.username, nextUsers.length, 'OPERATOR_SYNC');
                    await syncOperatorAccount(
                      { ...newUser, pin: rawPin },
                      firebaseUser!.uid,
                      undefined,
                      meta
                    );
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
                onExportExcel={() => exportFullWorkbook(appState)}
                onRestoreJson={handleRestoreJson}
                onResetAllBusinessData={handleResetAllBusinessData}
                showToast={showToast}
              />
            )}
          </main>
        </div>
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
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4 overflow-y-auto">
          <div className="bg-white border border-slate-300 rounded-lg shadow-md max-w-lg w-full overflow-hidden my-auto">
            <div className="bg-slate-50 px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h3 className="text-sm font-extrabold text-amber-700">
                  Edit Data {editModal.kind}
                </h3>
                <p className="text-[11px] text-slate-500">
                  Perubahan langsung memperbarui stok &amp; laporan
                </p>
              </div>
              <button
                type="button"
                onClick={() => setEditModal(null)}
                className="min-h-[38px] min-w-[38px] rounded-xl bg-slate-100 text-slate-700 font-bold text-lg"
              >
                &times;
              </button>
            </div>
            <form onSubmit={handleSaveEditedRecord} className="p-5 space-y-3.5">
              {editModal.kind === 'GI' && (
                <>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Tanggal</label>
                      <input
                        type="date"
                        value={editModal.fields.date}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, date: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Subinv</label>
                      <select
                        value={editModal.fields.subinv}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, subinv: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900"
                      >
                        <option value="HUBWH">HUBWH</option>
                        <option value="BACKLOG">BACKLOG</option>
                        <option value="GST01">GST01 (Lubricant)</option>
                        <option value="FUEL">FUEL (Solar / BBM)</option>
                        <option value="UNKNOWN">UNKNOWN</option>
                      </select>
                    </div>
                  </div>
                  {normSubinv(String(editModal.fields.subinv)) === 'FUEL' && (
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">
                        Tangki Fuel (GCT / GFT)
                      </label>
                      <select
                        value={String(editModal.fields.tankCode || 'GFT02')}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, tankCode: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-sky-50 border border-sky-300 rounded-xl px-3 text-sky-900 font-bold"
                      >
                        {STANDARD_GAG_TANK_CODES.map((tc) => (
                          <option key={tc} value={tc}>
                            {tc}
                          </option>
                        ))}
                      </select>
                    </div>
                  )}
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Doc Number</label>
                      <input
                        type="text"
                        value={editModal.fields.docNumber}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, docNumber: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Qty Issued</label>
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
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono font-bold"
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Unit / Equip</label>
                      <input
                        type="text"
                        value={editModal.fields.equipNumber}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, equipNumber: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">PIC Warehouse</label>
                      <select
                        value={editModal.fields.prosesBy}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, prosesBy: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900"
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
                      <label className="block text-xs font-bold text-slate-700 mb-1">Tanggal GR</label>
                      <input
                        type="date"
                        value={editModal.fields.date}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, date: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Subinv</label>
                      <select
                        value={editModal.fields.subinv}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, subinv: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900"
                      >
                        <option value="HUBWH">HUBWH</option>
                        <option value="BACKLOG">BACKLOG</option>
                        <option value="GST01">GST01 (Lubricant)</option>
                        <option value="FUEL">FUEL (Solar / BBM)</option>
                      </select>
                    </div>
                  </div>
                  {normSubinv(String(editModal.fields.subinv)) === 'FUEL' && (
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">
                        Tangki Penerima Fuel (GCT / GFT)
                      </label>
                      <select
                        value={String(editModal.fields.tankCode || 'GCT01')}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, tankCode: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-sky-50 border border-sky-300 rounded-xl px-3 text-sky-900 font-bold"
                      >
                        {STANDARD_GAG_TANK_CODES.map((tc) => (
                          <option key={tc} value={tc}>
                            {tc}
                          </option>
                        ))}
                      </select>
                    </div>
                  )}
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Surat Jalan</label>
                      <input
                        type="text"
                        value={editModal.fields.suratJalan}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, suratJalan: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Qty Received</label>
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
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono font-bold"
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Transportasi</label>
                      <input
                        type="text"
                        value={editModal.fields.transportasi}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, transportasi: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">PIC Warehouse</label>
                      <select
                        value={editModal.fields.prosesBy}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, prosesBy: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900"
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
                      <label className="block text-xs font-bold text-slate-700 mb-1">Priority (1–11)</label>
                      <select
                        value={editModal.fields.priority}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, priority: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900"
                      >
                        {PRIORITY_RULES.map((p) => (
                          <option key={p.code} value={p.code}>
                            P{p.code} - {p.category} ({p.targetDays}d)
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Approved Date (first time)</label>
                      <input
                        type="date"
                        value={editModal.fields.approvedDate}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, approvedDate: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900"
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Qty PO</label>
                      <input
                        type="number"
                        value={editModal.fields.qtyPo}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, qtyPo: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Cancel Qty</label>
                      <input
                        type="number"
                        value={editModal.fields.cancelQty}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, cancelQty: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                      />
                    </div>
                  </div>
                </>
              )}

              {editModal.kind === 'ITEM' && (
                <>
                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-1">Item Description</label>
                    <input
                      type="text"
                      value={editModal.fields.description}
                      onChange={(e) =>
                        setEditModal({
                          ...editModal,
                          fields: { ...editModal.fields, description: e.target.value },
                        })
                      }
                      className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900"
                    />
                  </div>
                  <div className="grid grid-cols-3 gap-2">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Locator HUBWH</label>
                      <input
                        type="text"
                        value={editModal.fields.locHubwh}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, locHubwh: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Start HUBWH</label>
                      <input
                        type="number"
                        value={editModal.fields.startHubwh}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, startHubwh: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">Oracle SoH</label>
                      <input
                        type="number"
                        value={editModal.fields.oracleSoh}
                        onChange={(e) =>
                          setEditModal({
                            ...editModal,
                            fields: { ...editModal.fields, oracleSoh: e.target.value },
                          })
                        }
                        className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                      />
                    </div>
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-1">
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
                      className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-bold"
                    >
                      <option value="Y">Y — Active (Terdaftar di SOH Oracle)</option>
                      <option value="N">N — Non-Active (Tidak di SOH Oracle)</option>
                    </select>
                  </div>
                </>
              )}

              {!isSupervisorRole(currentUser) && (
                <div className="pt-2 border-t border-slate-200">
                  <label className="block text-xs font-bold text-rose-700 mb-1">
                    Verifikasi PIN Adminserver (Anti-Hapus) *
                  </label>
                  <input
                    type="password"
                    required
                    value={editPinInput}
                    onChange={(e) => setEditPinInput(e.target.value)}
                    placeholder="Masukkan PIN Adminserver"
                    className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono font-bold tracking-widest"
                  />
                </div>
              )}

              <div className="flex justify-end gap-2 pt-3">
                <button
                  type="button"
                  onClick={() => setEditModal(null)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-100 text-slate-700 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineWriteReady || writeBusy}
                  className="min-h-[44px] px-5 rounded-xl bg-[#0b6bcb] hover:bg-[#0959a8] disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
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
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white border border-slate-300 rounded-lg shadow-md max-w-md w-full overflow-hidden">
            <div className="bg-slate-50 px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-rose-700">
                Otorisasi PIN Adminserver (Anti-Hapus)
              </h3>
              <button
                type="button"
                onClick={() => setVoidModal(null)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-100 text-slate-700 font-bold"
              >
                &times;
              </button>
            </div>
            <form onSubmit={confirmVoid} className="p-5 space-y-4">
              <div className="bg-amber-50 border border-amber-200 rounded-xl p-3 text-xs text-amber-800">
                Anda akan membatalkan (VOID) transaksi {voidModal.type} ({voidModal.id}). Data tetap tercatat di Audit Log.
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Alasan Pembatalan (VOID) *
                </label>
                <input
                  type="text"
                  value={voidReason}
                  onChange={(e) => setVoidReason(e.target.value)}
                  placeholder="Contoh: Salah input QTY / Dokumen"
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 text-xs"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  PIN Adminserver (Anti-Hapus) *
                </label>
                <input
                  type="password"
                  required
                  value={voidPin}
                  onChange={(e) => setVoidPin(e.target.value)}
                  placeholder="••••"
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono font-bold tracking-widest text-center"
                />
              </div>
              {voidError && <div className="text-xs font-bold text-rose-700">{voidError}</div>}
              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setVoidModal(null)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-100 text-slate-700 text-xs font-bold"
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
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white border border-slate-300 rounded-lg shadow-md max-w-md w-full overflow-hidden">
            <div className="bg-slate-50 px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-slate-900">Ganti PIN Adminserver (Anti-Hapus)</h3>
              <button
                type="button"
                onClick={() => setChangePinModal(false)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-100 text-slate-700 font-bold"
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
                const oldPinPlain = oldPinInput.trim();
                const nextPinPlain = newPinInput.trim();
                if (!oldPinPlain || nextPinPlain.length < 4) {
                  showToast('Masukkan PIN lama dan PIN baru (minimal 4 digit)!', 'error');
                  return;
                }
                await runOnlineWrite(async () => {
                  const meta = buildModuleMeta(
                    'PIN_ANTI_HAPUS',
                    appStateRef.current.users.length,
                    'PIN_UPDATE'
                  );
                  await changeSupervisorPinOnServer(oldPinPlain, nextPinPlain, meta);
                  setServerHasSupervisorPin(true);
                  updateStateWithAudit(
                    (s) => s,
                    'CHANGE_PIN',
                    'SECURITY',
                    'PIN Adminserver (Anti-Hapus) berhasil diperbarui di PostgreSQL Cloud SQL',
                    undefined,
                    { key: 'admin', meta }
                  );
                  setOldPinInput('');
                  setNewPinInput('');
                  setChangePinModal(false);
                  showToast('PIN Adminserver (Anti-Hapus) berhasil diganti & tersinkron Cloud!', 'success');
                });
              }}
              className="p-5 space-y-3"
            >
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  PIN Lama adminserver *
                </label>
                <input
                  type="password"
                  required
                  value={oldPinInput}
                  onChange={(e) => setOldPinInput(e.target.value)}
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  PIN Baru (Min. 4 digit) *
                </label>
                <input
                  type="password"
                  required
                  minLength={4}
                  value={newPinInput}
                  onChange={(e) => setNewPinInput(e.target.value)}
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                />
              </div>
              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setChangePinModal(false)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-100 text-slate-700 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineWriteReady || writeBusy}
                  className="min-h-[44px] px-4 rounded-xl bg-[#0b6bcb] hover:bg-[#0959a8] disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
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
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white border border-slate-300 rounded-lg shadow-md max-w-sm w-full overflow-hidden">
            <div className="bg-slate-50 px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-slate-900">Tambah Nama PIC Warehouse</h3>
              <button
                type="button"
                onClick={() => setAddPicModal(false)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-100 text-slate-700 font-bold"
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
                <label className="block text-xs font-bold text-slate-700 mb-1">Nama Lengkap PIC *</label>
                <input
                  type="text"
                  required
                  value={newPicName}
                  onChange={(e) => setNewPicName(e.target.value.toUpperCase())}
                  placeholder="Contoh: MUH. RISAL"
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-bold uppercase"
                />
              </div>
              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setAddPicModal(false)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-100 text-slate-700 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineWriteReady || writeBusy}
                  className="min-h-[44px] px-4 rounded-xl bg-[#0b6bcb] hover:bg-[#0959a8] disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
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
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white border border-slate-300 rounded-lg shadow-md max-w-md w-full overflow-hidden">
            <div className="bg-slate-50 px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-amber-700">
                Tambah Item Master Baru (CHEK ITEM)
              </h3>
              <button
                type="button"
                onClick={() => setAddItemModal(false)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-100 text-slate-700 font-bold"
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
                <label className="block text-xs font-bold text-slate-700 mb-1">Item Number *</label>
                <input
                  type="text"
                  required
                  value={newItemNo}
                  onChange={(e) => setNewItemNo(e.target.value.toUpperCase())}
                  placeholder="Contoh: 100254890"
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono font-bold uppercase"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Long Description * (3 huruf awal = Material Category)
                </label>
                <input
                  type="text"
                  required
                  value={newItemDesc}
                  onChange={(e) => setNewItemDesc(e.target.value.toUpperCase())}
                  placeholder="Contoh: FIL, ELEMENT HYDRAULIC FILTER"
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-semibold uppercase"
                />
              </div>
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">Primary UoM *</label>
                  <input
                    type="text"
                    required
                    value={newItemUom}
                    onChange={(e) => setNewItemUom(e.target.value)}
                    className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">Locator HUBWH</label>
                  <input
                    type="text"
                    value={newItemLoc}
                    onChange={(e) => setNewItemLoc(e.target.value.toUpperCase())}
                    className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono uppercase"
                  />
                </div>
              </div>
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">Start Qty HUBWH</label>
                  <input
                    type="number"
                    min="0"
                    value={newItemSoh}
                    onChange={(e) => setNewItemSoh(e.target.value)}
                    className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">Unit Cost (IDR)</label>
                  <input
                    type="number"
                    min="0"
                    value={newItemCost}
                    onChange={(e) => setNewItemCost(e.target.value)}
                    className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono"
                  />
                </div>
              </div>
              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setAddItemModal(false)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-100 text-slate-700 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!isOnlineWriteReady || writeBusy}
                  className="min-h-[44px] px-4 rounded-xl bg-[#0b6bcb] hover:bg-[#0959a8] disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                >
                  Simpan Item
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      <PptExportModal
        open={pptModalOpen}
        onClose={() => setPptModalOpen(false)}
        appState={appState}
        currentUser={currentUser}
        showToast={showToast}
      />

      <GoLiveGuideModal
        open={goLiveGuideOpen}
        onClose={() => setGoLiveGuideOpen(false)}
        showToast={showToast}
      />
    </div>
  );
}
