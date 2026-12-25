export type UserRole =
  | 'Server'
  | 'Inventory Officer'
  | 'Expedite Officer'
  | 'Head Of Department'
  | 'Supervisor'
  | 'Foreman'
  | 'Storeman'
  | 'Fuelman'
  | 'Helper Storeman'
  | 'Admin Logistic'
  | 'VIEWER'
  | 'SUPERVISOR'
  | 'SHIFT_ADMIN';

export type TabId =
  | 'tab-dashboard'
  | 'tab-lubricant'
  | 'tab-fuel'
  | 'tab-find'
  | 'tab-leadtime'
  | 'tab-po-open'
  | 'tab-gi'
  | 'tab-gr'
  | 'tab-tanda-terima'
  | 'tab-monitoring'
  | 'tab-backlog'
  | 'tab-tyre'
  | 'tab-movement'
  | 'tab-readiness'
  | 'tab-reports'
  | 'tab-import'
  | 'tab-security';

export interface UserAccount {
  username: string;
  name: string;
  role: UserRole;
  shift: string;
  pin?: string;
  hasPin?: boolean;
  signatureUrl?: string;
}

export interface Employee {
  smagId: string;
  smaId: string;
  name: string;
  dept: string;
}

export interface Equipment {
  code: string;
  unitNo: string;
  model: string;
  dept?: string;
  newEqNo?: string;
  oracleNumber?: string;
}

export interface PartMaster {
  itemNumber: string;
  description: string;
  catalogue?: string;
  uom: string;
  locHubwh: string;
  locBacklog: string;
  locGst01?: string;
  oracleSoh: number;
  startHubwh: number;
  startBacklog: number;
  startGst01?: number;
  startUnknown: number;
  unitValue: number;
  isActive?: boolean;
  // Oracle Item Master Excel columns
  itemId?: string;
  organizationId?: string;
  materialCategory?: string;
  materialCategoryDesc?: string;
  longDescription?: string;
  itemType?: string;
  organizationCode?: string;
  purchasingCatalogue?: string;
  inventoryCatalogue?: string;
  costingCatalogue?: string;
  listPrice?: number;
  statusText?: string;
  stockedEnabled?: string;
  inventoryAssetValue?: string;
  purchasingEnabled?: string;
  allowItemDescUpdate?: string;
  inventoryItemFlag?: string;
  costingEnabled?: string;
  transactionEnabled?: string;
  commonSupplyProjectDemand?: string;
  revisionControlCode?: string;
  // Oracle SOH Excel columns (Inventory Item State V2 Report)
  sohOrg?: string;
  stockableFlag?: string;
  purchasableFlag?: string;
  transactableFlag?: string;
  useCostFlag?: string;
  revision?: string;
  project?: string;
  task?: string;
  sn?: string;
  totalValue?: number;
  valuationUnit?: string;
  // Stock Awal Tahun (Start Qty) Excel & Form fields
  altPartNumber?: string;
  equipApplicability?: string;
  oracleBacklogSoh?: number;
  oracleGst01Soh?: number;
  // Additional 28-column SOH & 31-column Data Master fields
  source?: string;
  msrPriority?: string;
  remarks?: string;
  lastGrDate?: string;
  lastGrType?: string;
  lastGrRemark?: string;
  commodity?: string;
  storage?: string;
  rank?: string;
  mm?: string;
  mmBucket?: string;
  nowFlag?: string;
  agingLastGr?: number | string;
  oc?: string;
  ocLevel?: string;
  ocAndRank?: string;
  moveCategory?: string;
}

export interface PRGRItem {
  poNumber: string;
  msrNumber: string;
  prNumber: string;
  itemNumber: string;
  description: string;
  priority: string;
  dept: string;
  equip: string;
  approvedDate: string;
  qtyPo: number;
  cancelQty: number;
  unitCost: number;
  supplier?: string;
  remarks?: string;
  // Oracle PR-GR Excel columns
  buName?: string;
  msrStatus?: string;
  msrCreationDate?: string;
  msrApprovedDate?: string;
  msrType?: string;
  prDesc?: string;
  franco?: string;
  prQty?: number;
  prCreationDate?: string;
  prLineStatus?: string;
  ultimateDestDate?: string;
  deliverToLocation?: string;
  requester?: string;
  top?: string;
  poStatus?: string;
  uom?: string;
  totalValue?: number;
  currency?: string;
  homeCurrency?: number;
  buyer?: string;
  poCreationDate?: string;
  approvedDateFirst?: string;
  approvedDateRevision?: string;
  dateOfSupply?: string;
  expectedDeliveryDate?: string;
  brand?: string;
  outstandingQty?: number;
  canceledDate?: string;
  receivedQtyExcel?: number;
  receiptNumber?: string;
  receiptDate?: string;
  issuedDate?: string;
  prApproveLeadTime?: number | string;
  poApproveLeadTime?: number | string;
  supplyLeadTime?: number | string;
  kpiValuePct?: string;
  receiveToUltimatePct?: string;
  receiveToExpectedPct?: string;
  eta?: string;
  totalDays?: number | string;
  // Additional 66-column PO Open / PR-GR fields
  prApprovedDate?: string;
  prApprovedDateFirst?: string;
  needByToReceiveTotalDays?: number | string;
  promisedToReceiveTotalDays?: number | string;
  occuringLeadTime?: number | string;
  needByDate?: string;
  discountType?: string;
  discount?: number | string;
  discountAmount?: number | string;
  priceAfterDiscount?: number | string;
  valueAfterDiscount?: number | string;
  receiptQuantity?: number;
  ltPo?: number | string;
  ltGr?: number | string;
  poLineNumber?: string;
  statusName?: string;
  reasonName?: string;
  group?: string;
  expediteName?: string;
}

export interface GRTransaction {
  id: string;
  date: string;
  subinv: string;
  suratJalan: string;
  poNumber: string;
  msrNumber: string;
  prNumber: string;
  itemNumber: string;
  description: string;
  qty: number;
  uom: string;
  price: number;
  dept: string;
  transportasi?: string;
  prosesBy: string;
  status: 'ACTIVE' | 'VOID';
  createdEpoch?: number;
  supplier?: string;
  equipment?: string;
  priority?: string;
  receiptNumber?: string;
  workOrderNo?: string;
  maintenanceInstallDate?: string;
  tankCode?: string;
  linkedSourceId?: string;
}

export interface GITransaction {
  id: string;
  date: string;
  month: string;
  shift: string;
  subinv: string;
  docNumber: string;
  dept: string;
  itemNumber: string;
  description: string;
  qty: number;
  uom: string;
  equipCode: string;
  equipNumber: string;
  employeeId: string;
  smagId: string;
  employeeName: string;
  prosesBy: string;
  status: 'ACTIVE' | 'VOID';
  createdEpoch?: number;
  woNumber?: string;
  transactionType?: string;
  remarks?: string;
  tankCode?: string;
  linkedSourceId?: string;
}

export interface ImportIssue {
  id: string;
  timestamp: string;
  dataset: string;
  fileName: string;
  rowNo: number;
  itemOrRef: string;
  reason: string;
  severity: 'WARN' | 'ERROR' | 'LIMIT';
}

export interface BacklogOverride {
  workOrderNo?: string;
  maintenanceInstallDate?: string;
  remarks?: string;
}

export interface TandaTerimaItem {
  itemNumber: string;
  description: string;
  uom: string;
  qty: number;
  msrOrMr?: string;
  stock?: string;
  unitAndReceiver?: string;
  notes?: string;
}

export interface TandaTerimaRecord {
  id: string;
  docNumber: string;
  date: string;
  shift: string;
  dept: string;
  receiverName: string;
  receiverSmaId: string;
  receiverSmagId: string;
  equipment: string;
  handedBy: string;
  handedRole?: string;
  mengetahuiName?: string;
  mengetahuiRole?: string;
  remarks: string;
  items: TandaTerimaItem[];
  status: 'ACTIVE' | 'VOID';
  statusTt?: 'OPEN' | 'CLOSED';
  giDocNumber?: string;
  msrDocNumber?: string;
}

export interface AuditLog {
  timestamp: string;
  action: string;
  reference: string;
  actor: string;
  details: string;
}

export type ModuleKey =
  | 'gr'
  | 'gi'
  | 'ttb'
  | 'soh'
  | 'itemMaster'
  | 'startStock'
  | 'prgr'
  | 'equipment'
  | 'employee'
  | 'lubricant'
  | 'fuel'
  | 'extra'
  | 'admin';

export interface WorkspaceExtraModulesData {
  readinessItems?: ReadinessItem[];
  tyreConfig?: Record<string, TyreConfigItem>;
  backlogOverrides?: Record<string, BacklogOverride>;
}

export interface ModuleUpdateInfo {
  at: string;
  epoch: number;
  by: string;
  ref: string;
  totalCount?: number;
  action?: string;
  docId?: string;
}

export type WorkspaceModuleUpdates = Partial<Record<ModuleKey, ModuleUpdateInfo>>;

export interface AppState {
  sohSyncDate: string;
  sohBaselineEpoch?: number;
  sohSourceRowCount?: number;
  hasStartStock?: boolean;
  prgrSyncDate?: string;
  supervisorPin: string;
  signatories?: {
    createdBy: string;
    checkedBy: string;
    acknowledgedBy: string;
  };
  moduleUpdates?: WorkspaceModuleUpdates;
  users: UserAccount[];
  warehouseStaff: string[];
  masterEmployees: Employee[];
  masterEquip: Equipment[];
  masterParts: PartMaster[];
  prgrList: PRGRItem[];
  grTransactions: GRTransaction[];
  giTransactions: GITransaction[];
  tandaTerimaList: TandaTerimaRecord[];
  auditLogs: AuditLog[];
  backlogOverrides?: Record<string, BacklogOverride>;
  importIssues?: ImportIssue[];
  tyreConfig?: Record<string, TyreConfigItem>;
  readinessItems?: ReadinessItem[];
  lubricantData?: LubricantModuleState;
  fuelData?: FuelModuleState;
}

/* =====================================================================
 * LUBRICANT & FLUID MODULE (Monitoring Fluid & Lube 2026 - GST01)
 * ===================================================================== */
export type LubeOwnership = 'STOCK' | 'CSG';

export interface LubeSkuItem {
  id: string;
  itemNumber: string;
  category: string;
  brand: string;
  description: string;
  ownership: LubeOwnership;
  uom: string;
  openingDrum: number;
  minDrum: number;
  maxDrum: number;
  planMonthlyDrum: number;
  avgMonthlyDrum: number;
  ltMonths: number;
  ssMonths: number;
  coMonths: number;
  lastPoPrice: number;
  supplier: string;
  isAltBrand?: boolean;
  onOrderDrum?: number;
  oracleSohQty?: number;
  remarks?: string;
}

export interface LubeTransaction {
  id: string;
  type: 'IN' | 'OUT';
  date: string;
  period: string;
  itemNumber: string;
  category: string;
  brand: string;
  description: string;
  ownership: LubeOwnership;
  qtyDrum: number;
  unitPrice: number;
  totalValue: number;
  supplier?: string;
  doNumber?: string;
  srpNumber?: string;
  sroNumber?: string;
  prNumber?: string;
  poNumber?: string;
  recNumber?: string;
  department?: string;
  equipment?: string;
  pic?: string;
  remarks?: string;
  status: 'ACTIVE' | 'VOID';
}

export interface LubeForecastEntry {
  month: string; // e.g., '2027-01'
  label: string; // e.g., 'Jan 2027'
  drumQty: number;
  notes?: string;
}

export interface LubeSignatories {
  srpPreparedBy: string;
  srpCheckedBy: string;
  srpApprovedBy: string;
  srpAckBy: string;
  weeklyPreparedBy: string;
  weeklyCheckedBy: string;
  weeklyStoreBy: string;
  weeklySpvBy: string;
  weeklyPmBy: string;
  weeklyScmHoBy: string;
}

export interface LubricantModuleState {
  reportPeriod: string; // e.g., '2026-12'
  skus: LubeSkuItem[];
  transactions: LubeTransaction[];
  forecast2027: LubeForecastEntry[];
  categoryForecast2027?: Record<string, { jan: number; feb: number; mar: number }>;
  signatories: LubeSignatories;
  lastImportFile?: string;
  lastImportAt?: string;
}

/* =====================================================================
 * FUEL MANAGEMENT MODULE (Fuel Report Dec 2026 Update - GCT/GFT)
 * ===================================================================== */
export type FuelOprCategory =
  | 'MINING'
  | 'MINE SUPPORT'
  | 'HAULING'
  | 'SUPPORT LIGHTING'
  | 'SUPPORT SARANA';

export interface FuelTank {
  tankCode: string;
  tankName: string;
  location: string;
  capacityL: number;
  sohL: number;
  deadStockL: number;
  status: 'ACTIVE' | 'MAINTENANCE' | 'INACTIVE';
  remarks?: string;
}

export interface FuelRefuelingTx {
  id: string;
  transactionId?: string;
  mobileId?: string;
  shiftDate: string; // YYYY-MM-DD
  actualDate?: string; // YYYY-MM-DD
  shift: 'I' | 'II';
  oprCategory: FuelOprCategory;
  equipmentNo: string; // Asset Number
  oracleEqNo?: string;
  eqCategory: string;
  modelCode: string;
  actualTime?: string;
  transactionDateTime?: string;
  startTotalisator: number;
  endTotalisator: number;
  qtyL: number;
  lastHmKm?: number;
  hmKmUnit?: number;
  operatorId?: string;
  fuelmanName?: string;
  fuelmanId?: string;
  storageLocation: string;
  startSounding?: number;
  endSounding?: number;
  foremanName?: string;
  foremanId?: string;
  remarks?: string;
  orgCode?: string;
  ftsNumber?: string;
  projectLocation?: string;
  status: 'ACTIVE' | 'VOID';
}

export interface FuelReceiveTx {
  id: string;
  month: string;
  date: string;
  startTotalisator: number;
  endTotalisator: number;
  unloadingQtyL: number;
  poNumber: string;
  poPrice: number;
  totalValue: number;
  transporter: string;
  shipId: string;
  captain: string;
  storageReceive: string;
  startSounding?: number;
  endSounding?: number;
  soundingVolume?: number;
  fuelman?: string;
  foreman?: string;
  remarks?: string;
  status: 'ACTIVE' | 'VOID';
}

export interface FuelRatioEntry {
  date: string;
  planConsL: number;
  planBargingWmt: number;
  actualBargingWmt: number;
  remarks?: string;
}

export interface FuelRequestPlanEntry {
  date: string;
  gnPinjamL: number;
  planAvgDailyL: number;
  planIncomingL: number;
  remarks?: string;
}

export interface FuelSitePerformance {
  site: string;
  maxCapacityL: number;
  activeCapacityL: number;
  currentSohL: number;
  avgDailyL: number;
  actConsL: number;
  targetReadinessDays: number;
}

export interface FuelMasterAsset {
  id: string;
  eqNumber: string;
  eqNumberProd?: string;
  eqId?: string;
  oprCategory: FuelOprCategory;
  model: string;
  code: string;
  manufacture: string;
  eqCategory: string;
  engineSn?: string;
  engineModel?: string;
  location?: string;
  locCode?: string;
  eqYear?: string;
  fuelCapacityL: number;
  attachment?: string;
  eqClass?: string;
  userDept?: string;
}

export interface FuelModuleState {
  itemNumber?: string;
  reportMonth: string; // e.g., '2026-12'
  poPricePerLiter: number;
  minReadinessDays: number;
  planMonthlyConsL: number;
  planMonthlyBargingWmt: number;
  tanks: FuelTank[];
  refueling: FuelRefuelingTx[];
  receives: FuelReceiveTx[];
  ratioEntries: FuelRatioEntry[];
  requestPlan: FuelRequestPlanEntry[];
  sitePerformance: FuelSitePerformance[];
  masterAssets: FuelMasterAsset[];
  lastImportFile?: string;
  lastImportAt?: string;
}

export interface TyreConfigItem {
  planMntc?: number;
  min?: number;
  max?: number;
  stockTakeActual?: number;
  stockTakeDate?: string;
  equipment?: string;
  size?: string;
  brand?: string;
}

export interface ReadinessItem {
  itemNumber: string;
  orgCode?: string;
  orgName?: string;
  uom?: string;
  createdAt?: string;
  remarks?: string;
  min: number;
  max: number;
  description?: string;
  cifd?: number;
}

export interface PriorityRule {
  code: string;
  label: string;
  category: string;
  targetDays: number;
  dept: string;
  targetAchievePct: number;
}

export interface EnrichedPRGRMetric extends PRGRItem {
  _idx: number;
  receivedQty: number;
  realQtyOpen: number;
  isOpen: boolean;
  openValue: number;
  refReceiptDate: string;
  hasReceipt: boolean;
  actualLeadDays: number;
  targetDays: number;
  varianceDays: number;
  slaStatus: 'ACHIEVE' | 'NOT ACHIEVE';
  prioRule: PriorityRule;
}

export interface InventoryMatrixRow extends PartMaster {
  _idx: number;
  consPn: string;
  cat3: string;
  locator: string;
  startQty: number;
  inQty: number;
  outQty: number;
  sohFisik: number;
  discSoh: number;
  discChek: 'BALANCE' | 'PLUS' | 'MINUS';
  stockValue: number;
  activeFlag: 'Y' | 'N';
}
