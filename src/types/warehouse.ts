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
  | 'tab-find'
  | 'tab-leadtime'
  | 'tab-po-open'
  | 'tab-gi'
  | 'tab-gr'
  | 'tab-tanda-terima'
  | 'tab-monitoring'
  | 'tab-backlog'
  | 'tab-reports'
  | 'tab-import'
  | 'tab-security';

export interface UserAccount {
  username: string;
  name: string;
  role: UserRole;
  shift: string;
  pin: string;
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
  | 'admin';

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
