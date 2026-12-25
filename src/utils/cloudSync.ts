import type { User } from 'firebase/auth';
import { WORKSPACE_ID, auth, authFetch, clearOperatorSessionToken } from '../firebase';
import type {
  AppState,
  AuditLog,
  FuelModuleState,
  GITransaction,
  GRTransaction,
  LubricantModuleState,
  ModuleKey,
  ModuleUpdateInfo,
  TandaTerimaRecord,
  UserAccount,
  WorkspaceExtraModulesData,
  WorkspaceModuleUpdates,
} from '../types/warehouse';

export interface CloudWorkspaceMeta {
  workspaceId: string;
  sohSyncDate: string;
  prgrSyncDate: string;
  hasStartStock: boolean;
  sohBaselineEpoch?: number;
  sohSourceRowCount?: number;
  masterPartCount?: number;
  prgrCount?: number;
  employeeCount?: number;
  equipCount?: number;
  masterPartChunkCount: number;
  prgrChunkCount: number;
  employeeChunkCount: number;
  equipChunkCount: number;
  warehouseStaff: string[];
  signatories?: {
    createdBy: string;
    checkedBy: string;
    acknowledgedBy: string;
  };
  moduleUpdates?: WorkspaceModuleUpdates;
  updatedByUid: string;
  updatedAt?: string;
}

export interface CloudAuthorizedEmail {
  email: string;
  note: string;
  addedByUid: string;
}

export interface CloudRegisteredUser {
  uid: string;
  email: string;
  displayName?: string;
  isAdmin?: boolean;
}

export interface AtomicModulesSyncPayload {
  lubricantData?: LubricantModuleState;
  fuelData?: FuelModuleState;
  extraData?: WorkspaceExtraModulesData;
  moduleKey?: 'lubricant' | 'fuel' | 'extra';
  moduleMeta?: ModuleUpdateInfo;
}

export const CHUNK_SIZE_PARTS = 280;
export const CHUNK_SIZE_PRGR = 220;
export const CHUNK_SIZE_EMP = 400;
export const CHUNK_SIZE_EQUIP = 400;

const UPLOAD_BATCH_ROWS = 2500;
const DOWNLOAD_PAGE_ROWS = 15000;
const TX_UPLOAD_BATCH = 1000;

export function sanitizeDocId(raw: string, fallbackPrefix = 'doc'): string {
  const cleaned = String(raw || '')
    .trim()
    .replace(/[^a-zA-Z0-9_-]/g, '_')
    .slice(0, 76);
  return cleaned || `${fallbackPrefix}_${Date.now()}`;
}

export function formatIntegrityTimestamp(d = new Date()): string {
  try {
    const pad = (n: number) => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())} WIT`;
  } catch {
    return new Date().toISOString().replace('T', ' ').slice(0, 19) + ' WIT';
  }
}

function isPlainObject(val: unknown): val is Record<string, unknown> {
  if (val === null || typeof val !== 'object') return false;
  const proto = Object.getPrototypeOf(val);
  return proto === Object.prototype || proto === null;
}

export function stripUndefinedDeep<T>(value: T): T {
  if (Array.isArray(value)) {
    return value.map((v) => stripUndefinedDeep(v)) as unknown as T;
  }
  if (isPlainObject(value)) {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value)) {
      if (v !== undefined) {
        out[k] = stripUndefinedDeep(v);
      }
    }
    return out as T;
  }
  return value;
}

async function apiJson<T>(url: string, init?: RequestInit): Promise<T> {
  const res = await authFetch(url, init);
  const text = await res.text();
  let data: unknown = null;
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = null;
    }
  }
  if (!res.ok) {
    const obj = data && typeof data === 'object' ? (data as { error?: unknown; code?: unknown }) : null;
    if (res.status === 401 && obj?.code === 'OPERATOR_SESSION_EXPIRED') {
      clearOperatorSessionToken();
      if (typeof window !== 'undefined') {
        window.dispatchEvent(new CustomEvent('scm-operator-expired'));
      }
    }
    const msg =
      obj && typeof obj.error === 'string'
        ? obj.error
        : `Permintaan server gagal (HTTP ${res.status}).`;
    throw new Error(msg);
  }
  return (data ?? {}) as T;
}

function mapChunkCollectionToKind(colName: string): 'parts' | 'prgr' | 'employees' | 'equipment' {
  switch (colName) {
    case 'master_part_chunks':
      return 'parts';
    case 'prgr_chunks':
      return 'prgr';
    case 'employee_chunks':
      return 'employees';
    case 'equip_chunks':
      return 'equipment';
    default:
      throw new Error(`Koleksi dataset tidak dikenal: ${colName}`);
  }
}

/**
 * Strict Online-Only Server Gate:
 * Verifies browser network AND live PostgreSQL API server connectivity before any input or upload.
 */
export async function verifyServerOnlineForWrite(requireWorkspace = true): Promise<void> {
  if (typeof navigator !== 'undefined' && navigator.onLine === false) {
    throw new Error('Koneksi perangkat sedang OFFLINE. Input & Upload dikunci sementara agar data tidak tertumpuk.');
  }
  if (!auth.currentUser) {
    throw new Error('Belum login Google Cloud. Hubungkan Cloud terlebih dahulu sebelum input/upload.');
  }
  const access = await apiJson<{ authorized: boolean; workspaceExists: boolean }>('/api/auth/access');
  if (!access.authorized) {
    throw new Error('Email Google Anda belum memiliki izin akses database server.');
  }
  if (requireWorkspace && !access.workspaceExists) {
    throw new Error(
      'Database Cloud Site GAG belum diinisialisasi. Admin harus melakukan inisialisasi Cloud terlebih dahulu.'
    );
  }
}

export async function ensureGoogleUserProfileAndAccess(
  _user: User
): Promise<{
  authorized: boolean;
  isCloudAdmin: boolean;
  isBootstrappedAdmin: boolean;
  email: string;
  workspaceExists: boolean;
  operatorCount: number;
  hasSupervisorPin: boolean;
}> {
  const res = await apiJson<{
    authorized: boolean;
    isCloudAdmin: boolean;
    isBootstrappedAdmin: boolean;
    email: string;
    workspaceExists: boolean;
    operatorCount?: number;
    hasSupervisorPin?: boolean;
  }>('/api/auth/access');
  return {
    authorized: Boolean(res.authorized),
    isCloudAdmin: Boolean(res.isCloudAdmin),
    isBootstrappedAdmin: Boolean(res.isBootstrappedAdmin),
    email: String(res.email || '').toLowerCase(),
    workspaceExists: Boolean(res.workspaceExists),
    operatorCount: Number(res.operatorCount) || 0,
    hasSupervisorPin: Boolean(res.hasSupervisorPin),
  };
}

export async function bootstrapAdminOnServer(
  adminPassword: string,
  supervisorPin: string,
  adminName?: string
): Promise<{ ok: boolean; user: UserAccount; operatorToken: string }> {
  return apiJson<{ ok: boolean; user: UserAccount; operatorToken: string }>('/api/auth/bootstrap-admin', {
    method: 'POST',
    body: JSON.stringify({
      adminPassword: String(adminPassword || '').trim(),
      supervisorPin: String(supervisorPin || '').trim(),
      adminName: adminName ? String(adminName).trim() : undefined,
    }),
  });
}

export async function operatorLoginOnServer(
  username: string,
  password: string
): Promise<{ ok: boolean; user: UserAccount; operatorToken: string }> {
  return apiJson<{ ok: boolean; user: UserAccount; operatorToken: string }>('/api/auth/operator-login', {
    method: 'POST',
    body: JSON.stringify({
      username: String(username || '').trim().toLowerCase(),
      password: String(password || '').trim(),
    }),
  });
}

export async function verifySupervisorPinOnServer(pin: string): Promise<void> {
  await apiJson<{ ok: boolean }>('/api/security/verify-pin', {
    method: 'POST',
    body: JSON.stringify({ pin: String(pin || '').trim() }),
  });
}

export async function changeSupervisorPinOnServer(
  oldPin: string,
  newPin: string,
  moduleMeta?: ModuleUpdateInfo
): Promise<void> {
  await apiJson<{ ok: boolean }>('/api/security/pin', {
    method: 'PUT',
    body: JSON.stringify({
      oldPin: String(oldPin || '').trim(),
      newPin: String(newPin || '').trim(),
      moduleMeta,
    }),
  });
}

export async function checkWorkspaceExists(): Promise<boolean> {
  const res = await apiJson<{ workspaceExists: boolean }>('/api/auth/access');
  return Boolean(res.workspaceExists);
}

export async function loadAllWorkspaceDocs<T>(colName: string, _pageSize = 500): Promise<T[]> {
  if (colName === 'operator_accounts') {
    return (await loadAllOperatorAccounts()) as unknown as T[];
  }
  if (colName === 'gr_transactions') {
    return (await loadAllGrTransactions()) as unknown as T[];
  }
  if (colName === 'gi_transactions') {
    return (await loadAllGiTransactions()) as unknown as T[];
  }
  if (colName === 'tanda_terima') {
    return (await loadAllTandaTerima()) as unknown as T[];
  }
  if (colName === 'audit_logs') {
    return (await loadAllAuditLogs()) as unknown as T[];
  }
  return loadChunkedCollection<T>(colName);
}

export async function loadChunkedCollection<T>(colName: string): Promise<T[]> {
  const kind = mapChunkCollectionToKind(colName);
  const merged: T[] = [];
  let offset = 0;
  while (true) {
    const page = await apiJson<{ items: T[]; total: number; offset: number }>(
      `/api/dataset/${kind}?limit=${DOWNLOAD_PAGE_ROWS}&offset=${offset}`
    );
    const items = Array.isArray(page.items) ? page.items : [];
    merged.push(...items);
    if (items.length < DOWNLOAD_PAGE_ROWS || merged.length >= (page.total || 0)) {
      break;
    }
    offset += items.length;
  }
  return merged;
}

export async function loadAllAuthorizedEmails(): Promise<CloudAuthorizedEmail[]> {
  const res = await apiJson<{ items: CloudAuthorizedEmail[] }>('/api/admin/authorized-emails');
  return Array.isArray(res.items) ? res.items : [];
}

export async function loadAllOperatorAccounts(): Promise<UserAccount[]> {
  const res = await apiJson<{
    items: Array<{
      username: string;
      name: string;
      role: string;
      shift: string;
      hasPin?: boolean;
      signatureUrl?: string;
    }>;
  }>('/api/operators');
  return (Array.isArray(res.items) ? res.items : []).map((v) => ({
    username: String(v.username || ''),
    name: String(v.name || ''),
    role: (v.role || 'Admin Logistic') as UserAccount['role'],
    shift: String(v.shift || 'DAY SHIFT'),
    pin: '',
    hasPin: Boolean(v.hasPin),
    signatureUrl: v.signatureUrl ? String(v.signatureUrl) : undefined,
  }));
}

export async function loadAllGrTransactions(): Promise<GRTransaction[]> {
  const res = await apiJson<{ items: GRTransaction[] }>('/api/tx/gr');
  return Array.isArray(res.items) ? res.items : [];
}

export async function loadAllGiTransactions(): Promise<GITransaction[]> {
  const res = await apiJson<{ items: GITransaction[] }>('/api/tx/gi');
  return Array.isArray(res.items) ? res.items : [];
}

export async function loadAllTandaTerima(): Promise<TandaTerimaRecord[]> {
  const res = await apiJson<{ items: TandaTerimaRecord[] }>('/api/tx/ttb');
  return Array.isArray(res.items) ? res.items : [];
}

export async function loadAllAuditLogs(): Promise<AuditLog[]> {
  const res = await apiJson<{ items: AuditLog[] }>('/api/audit-logs');
  return Array.isArray(res.items) ? res.items : [];
}

export async function loadSingleWorkspaceDoc<T>(colName: string, _docId: string): Promise<T | null> {
  if (colName === 'workspaces') {
    const res = await authFetch('/api/workspace/meta');
    if (res.status === 404) return null;
    if (!res.ok) throw new Error('Gagal membaca metadata workspace dari server.');
    return (await res.json()) as T;
  }
  if (colName === 'security_settings') {
    const res = await apiJson<{ configured?: boolean }>('/api/security/pin');
    return { configured: Boolean(res.configured) } as unknown as T;
  }
  if (colName === 'workspace_media') {
    const res = await apiJson<{ crewPhoto: string }>('/api/workspace/media');
    return { crewPhoto: res.crewPhoto } as unknown as T;
  }
  return null;
}

async function replaceDatasetBatched<T>(
  kind: 'parts' | 'prgr' | 'employees' | 'equipment',
  items: T[],
  onBatchDone?: (rowsSent: number) => void
): Promise<void> {
  const replaceToken = `${kind}_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;

  if (items.length === 0) {
    await apiJson(`/api/dataset/${kind}/replace`, {
      method: 'POST',
      body: JSON.stringify({ mode: 'init', items: [], replaceToken }),
    });
    await apiJson(`/api/dataset/${kind}/replace`, {
      method: 'POST',
      body: JSON.stringify({ mode: 'finalize', items: [], replaceToken }),
    });
    return;
  }

  for (let i = 0; i < items.length; i += UPLOAD_BATCH_ROWS) {
    const slice = items.slice(i, i + UPLOAD_BATCH_ROWS);
    const mode = i === 0 ? 'init' : 'append';
    await apiJson(`/api/dataset/${kind}/replace`, {
      method: 'POST',
      body: JSON.stringify({ mode, items: stripUndefinedDeep(slice), replaceToken }),
    });
    onBatchDone?.(slice.length);
  }

  await apiJson(`/api/dataset/${kind}/replace`, {
    method: 'POST',
    body: JSON.stringify({ mode: 'finalize', items: [], replaceToken }),
  });
}

async function saveMetaFromState(
  state: AppState,
  overrides?: Partial<CloudWorkspaceMeta>
): Promise<void> {
  await apiJson('/api/workspace/meta', {
    method: 'PUT',
    body: JSON.stringify(
      stripUndefinedDeep({
        sohSyncDate: String(state.sohSyncDate || '').slice(0, 20),
        prgrSyncDate: String(state.prgrSyncDate || state.sohSyncDate || '').slice(0, 20),
        hasStartStock: Boolean(state.hasStartStock),
        sohBaselineEpoch: overrides?.sohBaselineEpoch ?? state.sohBaselineEpoch,
        sohSourceRowCount: overrides?.sohSourceRowCount ?? state.sohSourceRowCount,
        masterPartCount: overrides?.masterPartCount ?? state.masterParts.length,
        prgrCount: overrides?.prgrCount ?? state.prgrList.length,
        employeeCount: overrides?.employeeCount ?? state.masterEmployees.length,
        equipCount: overrides?.equipCount ?? state.masterEquip.length,
        warehouseStaff: (state.warehouseStaff || []).slice(0, 500).map((s) => String(s).slice(0, 120)),
        signatories: overrides?.signatories ?? state.signatories,
        moduleUpdates: overrides?.moduleUpdates ?? state.moduleUpdates,
      })
    ),
  });
}

export async function touchWorkspaceModuleUpdate(
  moduleKey: ModuleKey,
  info: ModuleUpdateInfo,
  _uid: string
): Promise<void> {
  await apiJson('/api/workspace/module-update', {
    method: 'POST',
    body: JSON.stringify({
      moduleKey,
      info: stripUndefinedDeep({
        at: String(info.at || formatIntegrityTimestamp()).slice(0, 40),
        epoch: Number(info.epoch) || Date.now(),
        by: String(info.by || 'SYSTEM').slice(0, 120),
        ref: String(info.ref || '-').slice(0, 160),
        totalCount: info.totalCount !== undefined ? Number(info.totalCount) : undefined,
        action: info.action ? String(info.action).slice(0, 60) : undefined,
        docId: info.docId ? String(info.docId).slice(0, 80) : undefined,
      }),
    }),
  });
}

export async function pushFullStateToCloud(
  state: AppState,
  _uid: string,
  crewPhoto?: string | null,
  _isCloudAdmin = false,
  actorName = 'SYSTEM',
  options?: {
    isInitialBootstrap?: boolean;
    onProgress?: (label: string) => void;
  }
): Promise<void> {
  const report = (label: string) => options?.onProgress?.(label);
  report('Cek koneksi PostgreSQL server...');
  await verifyServerOnlineForWrite(false);

  const nextEpochNum = Date.now();
  const nowStr = formatIntegrityTimestamp();

  const fullModuleUpdates: WorkspaceModuleUpdates = {
    ...(state.moduleUpdates || {}),
    soh: {
      at: nowStr,
      epoch: nextEpochNum,
      by: actorName,
      ref: `Sync SOH (${state.masterParts.length} SKU)`,
      totalCount: state.masterParts.length,
      action: 'BULK_IMPORT',
      docId: 'BULK',
    },
    prgr: {
      at: nowStr,
      epoch: nextEpochNum,
      by: actorName,
      ref: `Sync PR-GR (${state.prgrList.length} baris)`,
      totalCount: state.prgrList.length,
      action: 'BULK_IMPORT',
      docId: 'BULK',
    },
    gr: {
      at: nowStr,
      epoch: nextEpochNum,
      by: actorName,
      ref: `Sync GR (${state.grTransactions.length} log)`,
      totalCount: state.grTransactions.length,
      action: 'BULK_IMPORT',
      docId: 'BULK',
    },
    gi: {
      at: nowStr,
      epoch: nextEpochNum,
      by: actorName,
      ref: `Sync GI (${state.giTransactions.length} log)`,
      totalCount: state.giTransactions.length,
      action: 'BULK_IMPORT',
      docId: 'BULK',
    },
    ttb: {
      at: nowStr,
      epoch: nextEpochNum,
      by: actorName,
      ref: `Sync TTB (${state.tandaTerimaList.length} dok)`,
      totalCount: state.tandaTerimaList.length,
      action: 'BULK_IMPORT',
      docId: 'BULK',
    },
    admin: {
      at: nowStr,
      epoch: nextEpochNum,
      by: actorName,
      ref: 'Inisialisasi / Upload Full PostgreSQL',
      action: 'FULL_SYNC',
      docId: 'FULL',
    },
  };

  report('Menyiapkan workspace PostgreSQL...');
  await saveMetaFromState(state, {
    sohBaselineEpoch: nextEpochNum,
    moduleUpdates: fullModuleUpdates,
  });

  if (crewPhoto && !crewPhoto.startsWith('data:image/svg+xml') && crewPhoto.length <= 1_400_000) {
    await apiJson('/api/workspace/media', {
      method: 'PUT',
      body: JSON.stringify({ crewPhoto }),
    });
  }

  const grandRows = Math.max(
    1,
    state.masterParts.length +
      state.prgrList.length +
      state.masterEmployees.length +
      state.masterEquip.length +
      state.grTransactions.length +
      state.giTransactions.length +
      state.tandaTerimaList.length +
      state.auditLogs.length
  );
  let doneRows = 0;
  const bump = (delta: number, label: string) => {
    doneRows += delta;
    const pct = Math.min(99, Math.round((doneRows / grandRows) * 100));
    report(`${label} (${pct}%)`);
  };

  await replaceDatasetBatched('parts', state.masterParts, (n) => bump(n, 'Upload Item Master'));
  await replaceDatasetBatched('prgr', state.prgrList, (n) => bump(n, 'Upload PR-GR'));
  await replaceDatasetBatched('employees', state.masterEmployees, (n) => bump(n, 'Upload Karyawan'));
  await replaceDatasetBatched('equipment', state.masterEquip, (n) => bump(n, 'Upload Equipment'));

  for (let i = 0; i < state.grTransactions.length; i += TX_UPLOAD_BATCH) {
    const slice = state.grTransactions.slice(i, i + TX_UPLOAD_BATCH);
    await apiJson('/api/tx/gr/batch', {
      method: 'POST',
      body: JSON.stringify({ rows: stripUndefinedDeep(slice) }),
    });
    bump(slice.length, 'Upload GR');
  }
  for (let i = 0; i < state.giTransactions.length; i += TX_UPLOAD_BATCH) {
    const slice = state.giTransactions.slice(i, i + TX_UPLOAD_BATCH);
    await apiJson('/api/tx/gi/batch', {
      method: 'POST',
      body: JSON.stringify({ rows: stripUndefinedDeep(slice) }),
    });
    bump(slice.length, 'Upload GI');
  }
  for (let i = 0; i < state.tandaTerimaList.length; i += 400) {
    const slice = state.tandaTerimaList.slice(i, i + 400);
    await apiJson('/api/tx/ttb/batch', {
      method: 'POST',
      body: JSON.stringify({ rows: stripUndefinedDeep(slice) }),
    });
    bump(slice.length, 'Upload Tanda Terima');
  }
  for (let i = 0; i < state.auditLogs.length; i += TX_UPLOAD_BATCH) {
    const slice = state.auditLogs.slice(i, i + TX_UPLOAD_BATCH);
    await apiJson('/api/audit-logs/batch', {
      method: 'POST',
      body: JSON.stringify({ rows: stripUndefinedDeep(slice) }),
    });
    bump(slice.length, 'Upload Audit Log');
  }

  const hasExtraData =
    (state.readinessItems && state.readinessItems.length > 0) ||
    (state.tyreConfig && Object.keys(state.tyreConfig).length > 0) ||
    (state.backlogOverrides && Object.keys(state.backlogOverrides).length > 0);

  if (state.lubricantData || state.fuelData || hasExtraData) {
    report('Upload Modul Lubricant, Fuel & Operasional...');
    await syncWorkspaceModulesData({
      lubricantData: state.lubricantData,
      fuelData: state.fuelData,
      extraData: {
        readinessItems: state.readinessItems || [],
        tyreConfig: state.tyreConfig || {},
        backlogOverrides: state.backlogOverrides || {},
      },
    });
  }

  report('Selesai 100%!');
}

export async function syncCreateGR(
  tx: GRTransaction,
  _uid: string,
  moduleMeta?: ModuleUpdateInfo,
  options?: { modulesSync?: AtomicModulesSyncPayload }
): Promise<void> {
  await apiJson('/api/tx/gr', {
    method: 'POST',
    body: JSON.stringify(
      stripUndefinedDeep({
        tx,
        moduleMeta,
        modulesSync: options?.modulesSync,
      })
    ),
  });
}

export async function syncBatchCreateGR(
  rows: GRTransaction[],
  _uid: string,
  moduleMeta?: ModuleUpdateInfo,
  options?: { modulesSync?: AtomicModulesSyncPayload }
): Promise<void> {
  for (let i = 0; i < rows.length; i += TX_UPLOAD_BATCH) {
    const isLast = i + TX_UPLOAD_BATCH >= rows.length;
    await apiJson('/api/tx/gr/batch', {
      method: 'POST',
      body: JSON.stringify(
        stripUndefinedDeep({
          rows: rows.slice(i, i + TX_UPLOAD_BATCH),
          moduleMeta: isLast ? moduleMeta : undefined,
          modulesSync: isLast ? options?.modulesSync : undefined,
        })
      ),
    });
  }
}

export async function syncEditGR(
  tx: GRTransaction,
  _uid: string,
  moduleMeta?: ModuleUpdateInfo,
  options?: { supervisorPin?: string; modulesSync?: AtomicModulesSyncPayload }
): Promise<void> {
  const safeId = sanitizeDocId(tx.id, 'GR');
  await apiJson(`/api/tx/gr/${encodeURIComponent(safeId)}`, {
    method: 'PUT',
    body: JSON.stringify(
      stripUndefinedDeep({
        tx,
        moduleMeta,
        supervisorPin: options?.supervisorPin,
        modulesSync: options?.modulesSync,
      })
    ),
  });
}

export async function syncVoidGR(
  id: string,
  _uid: string,
  moduleMeta?: ModuleUpdateInfo,
  options?: { supervisorPin?: string; modulesSync?: AtomicModulesSyncPayload }
): Promise<void> {
  const safeId = sanitizeDocId(id, 'GR');
  await apiJson(`/api/tx/gr/${encodeURIComponent(safeId)}/void`, {
    method: 'POST',
    body: JSON.stringify(
      stripUndefinedDeep({
        moduleMeta,
        supervisorPin: options?.supervisorPin,
        modulesSync: options?.modulesSync,
      })
    ),
  });
}

export async function syncCreateGI(
  tx: GITransaction,
  _uid: string,
  moduleMeta?: ModuleUpdateInfo,
  options?: { modulesSync?: AtomicModulesSyncPayload }
): Promise<void> {
  await apiJson('/api/tx/gi', {
    method: 'POST',
    body: JSON.stringify(
      stripUndefinedDeep({
        tx,
        moduleMeta,
        modulesSync: options?.modulesSync,
      })
    ),
  });
}

export async function syncBatchCreateGI(
  rows: GITransaction[],
  _uid: string,
  moduleMeta?: ModuleUpdateInfo,
  options?: { modulesSync?: AtomicModulesSyncPayload }
): Promise<void> {
  for (let i = 0; i < rows.length; i += TX_UPLOAD_BATCH) {
    const isLast = i + TX_UPLOAD_BATCH >= rows.length;
    await apiJson('/api/tx/gi/batch', {
      method: 'POST',
      body: JSON.stringify(
        stripUndefinedDeep({
          rows: rows.slice(i, i + TX_UPLOAD_BATCH),
          moduleMeta: isLast ? moduleMeta : undefined,
          modulesSync: isLast ? options?.modulesSync : undefined,
        })
      ),
    });
  }
}

export async function syncEditGI(
  tx: GITransaction,
  _uid: string,
  moduleMeta?: ModuleUpdateInfo,
  options?: { supervisorPin?: string; modulesSync?: AtomicModulesSyncPayload }
): Promise<void> {
  const safeId = sanitizeDocId(tx.id, 'GI');
  await apiJson(`/api/tx/gi/${encodeURIComponent(safeId)}`, {
    method: 'PUT',
    body: JSON.stringify(
      stripUndefinedDeep({
        tx,
        moduleMeta,
        supervisorPin: options?.supervisorPin,
        modulesSync: options?.modulesSync,
      })
    ),
  });
}

export async function syncVoidGI(
  id: string,
  _uid: string,
  moduleMeta?: ModuleUpdateInfo,
  options?: { supervisorPin?: string; modulesSync?: AtomicModulesSyncPayload }
): Promise<void> {
  const safeId = sanitizeDocId(id, 'GI');
  await apiJson(`/api/tx/gi/${encodeURIComponent(safeId)}/void`, {
    method: 'POST',
    body: JSON.stringify(
      stripUndefinedDeep({
        moduleMeta,
        supervisorPin: options?.supervisorPin,
        modulesSync: options?.modulesSync,
      })
    ),
  });
}

export async function syncCreateTandaTerima(
  rec: TandaTerimaRecord,
  _uid: string,
  moduleMeta?: ModuleUpdateInfo
): Promise<void> {
  await apiJson('/api/tx/ttb', {
    method: 'POST',
    body: JSON.stringify({ rec: stripUndefinedDeep(rec), moduleMeta }),
  });
}

export async function syncVoidTandaTerima(
  id: string,
  _uid: string,
  moduleMeta?: ModuleUpdateInfo,
  options?: { supervisorPin?: string }
): Promise<void> {
  const safeId = sanitizeDocId(id, 'TTB');
  await apiJson(`/api/tx/ttb/${encodeURIComponent(safeId)}/void`, {
    method: 'POST',
    body: JSON.stringify(
      stripUndefinedDeep({
        moduleMeta,
        supervisorPin: options?.supervisorPin,
      })
    ),
  });
}

export async function syncUpdateTandaTerimaGiMsr(
  id: string,
  giDoc: string,
  msrDoc: string,
  _uid: string,
  moduleMeta?: ModuleUpdateInfo
): Promise<void> {
  const safeId = sanitizeDocId(id, 'TTB');
  await apiJson(`/api/tx/ttb/${encodeURIComponent(safeId)}/gi-msr`, {
    method: 'PUT',
    body: JSON.stringify({ giDoc, msrDoc, moduleMeta }),
  });
}

export async function syncOperatorAccount(
  user: UserAccount,
  _uid: string,
  oldUsername?: string,
  moduleMeta?: ModuleUpdateInfo
): Promise<void> {
  const cleanPin = user.pin ? String(user.pin).trim() : '';
  await apiJson('/api/operators', {
    method: 'POST',
    body: JSON.stringify({
      user: {
        username: sanitizeDocId(user.username.toLowerCase(), 'user').slice(0, 64),
        name: String(user.name || user.username).trim(),
        role: user.role,
        shift: user.shift,
        pin: cleanPin,
        signatureUrl: user.signatureUrl || '',
      },
      oldUsername,
      moduleMeta,
    }),
  });
}

export async function syncWarehouseStaff(
  staff: string[],
  uid: string,
  moduleMeta?: ModuleUpdateInfo
): Promise<void> {
  await apiJson('/api/workspace/meta', {
    method: 'PUT',
    body: JSON.stringify({
      warehouseStaff: staff.slice(0, 500).map((s) => String(s).slice(0, 120)),
    }),
  });
  if (moduleMeta) {
    await touchWorkspaceModuleUpdate('admin', { ...moduleMeta, docId: 'PIC', action: 'STAFF_SYNC' }, uid);
  }
}

export async function syncSignatories(
  signatories: { createdBy: string; checkedBy: string; acknowledgedBy: string },
  uid: string,
  moduleMeta?: ModuleUpdateInfo
): Promise<void> {
  await apiJson('/api/workspace/meta', {
    method: 'PUT',
    body: JSON.stringify({ signatories }),
  });
  if (moduleMeta) {
    await touchWorkspaceModuleUpdate(
      'admin',
      { ...moduleMeta, docId: 'SIGNATORIES', action: 'SIGNATORY_SYNC' },
      uid
    );
  }
}

export async function syncCrewPhotoToCloud(crewPhoto: string, _uid: string): Promise<void> {
  if (crewPhoto.length > 1_400_000) return;
  await apiJson('/api/workspace/media', {
    method: 'PUT',
    body: JSON.stringify({ crewPhoto }),
  });
}

export async function syncDatasetsAndMeta(
  nextState: AppState,
  flags: {
    parts?: boolean;
    prgr?: boolean;
    employees?: boolean;
    equip?: boolean;
    datesOnly?: boolean;
  },
  _uid: string
): Promise<void> {
  const nextEpochNum = Date.now();
  if (flags.parts) {
    await replaceDatasetBatched('parts', nextState.masterParts);
  }
  if (flags.prgr) {
    await replaceDatasetBatched('prgr', nextState.prgrList);
  }
  if (flags.employees) {
    await replaceDatasetBatched('employees', nextState.masterEmployees);
  }
  if (flags.equip) {
    await replaceDatasetBatched('equipment', nextState.masterEquip);
  }
  await saveMetaFromState(nextState, {
    sohBaselineEpoch:
      flags.parts || flags.prgr || flags.employees || flags.equip
        ? nextEpochNum
        : nextState.sohBaselineEpoch,
  });
}

export async function loadWorkspaceModulesData(): Promise<{
  lubricantData: LubricantModuleState | null;
  fuelData: FuelModuleState | null;
  extraData: WorkspaceExtraModulesData | null;
}> {
  const res = await apiJson<{
    lubricantData: LubricantModuleState | null;
    fuelData: FuelModuleState | null;
    extraData?: WorkspaceExtraModulesData | null;
  }>('/api/workspace/modules-data');
  return {
    lubricantData: res.lubricantData ?? null,
    fuelData: res.fuelData ?? null,
    extraData: res.extraData ?? null,
  };
}

export async function syncWorkspaceModulesData(payload: {
  lubricantData?: LubricantModuleState;
  fuelData?: FuelModuleState;
  extraData?: WorkspaceExtraModulesData;
  moduleKey?: 'lubricant' | 'fuel' | 'extra';
  moduleMeta?: ModuleUpdateInfo;
}): Promise<void> {
  await apiJson('/api/workspace/modules-data', {
    method: 'PUT',
    body: JSON.stringify(stripUndefinedDeep(payload)),
  });
}

export async function syncAppendAuditLog(entry: AuditLog, _uid: string): Promise<void> {
  await apiJson('/api/audit-logs', {
    method: 'POST',
    body: JSON.stringify({ entry: stripUndefinedDeep(entry) }),
  });
}

export async function syncResetAllBusinessData(
  today: string,
  _uid: string,
  actorName = 'ADMIN',
  supervisorPin?: string
): Promise<void> {
  await apiJson('/api/workspace/reset', {
    method: 'POST',
    body: JSON.stringify(
      stripUndefinedDeep({
        today,
        actorName,
        at: formatIntegrityTimestamp(),
        supervisorPin,
      })
    ),
  });
}

export async function addAuthorizedEmail(
  rawEmail: string,
  note: string,
  _uid: string
): Promise<void> {
  await apiJson('/api/admin/authorized-emails', {
    method: 'POST',
    body: JSON.stringify({ email: rawEmail.trim().toLowerCase(), note }),
  });
}

export async function removeAuthorizedEmail(rawEmail: string): Promise<void> {
  const email = rawEmail.trim().toLowerCase();
  await apiJson(`/api/admin/authorized-emails/${encodeURIComponent(email)}`, {
    method: 'DELETE',
  });
}

export async function loadRegisteredCloudUsersWithAdminStatus(): Promise<CloudRegisteredUser[]> {
  const res = await apiJson<{ items: CloudRegisteredUser[] }>('/api/admin/users');
  return Array.isArray(res.items) ? res.items : [];
}

export async function setCloudAdminRole(
  targetUid: string,
  targetEmail: string,
  makeAdmin: boolean,
  _actorUid: string
): Promise<void> {
  await apiJson(`/api/admin/users/${encodeURIComponent(targetUid)}/admin`, {
    method: 'PUT',
    body: JSON.stringify({ targetEmail, makeAdmin }),
  });
}

export interface LiveCloudCallbacks {
  onWorkspaceMeta: (meta: CloudWorkspaceMeta) => void;
  onSecurityPinStatus?: (configured: boolean) => void;
  onOperatorAccounts: (users: UserAccount[]) => void;
  onGrTransactions: (rows: GRTransaction[]) => void;
  onGiTransactions: (rows: GITransaction[]) => void;
  onTandaTerima: (rows: TandaTerimaRecord[]) => void;
  onAuditLogs: (logs: AuditLog[]) => void;
  onCrewPhoto: (photo: string) => void;
  onModulesData?: (data: {
    lubricantData: LubricantModuleState | null;
    fuelData: FuelModuleState | null;
    extraData?: WorkspaceExtraModulesData | null;
  }) => void;
  onAuthorizedEmails?: (emails: CloudAuthorizedEmail[]) => void;
  onInitialOperationalData?: (bundle: {
    users: UserAccount[];
    grRows: GRTransaction[];
    giRows: GITransaction[];
    ttbRows: TandaTerimaRecord[];
    logRows: AuditLog[];
  }) => void;
}

export function subscribeWorkspaceLive(
  isCloudAdmin: boolean,
  callbacks: LiveCloudCallbacks
): () => void {
  let active = true;
  let lastMetaStamp = '';

  const loadMetaAndChanges = async (isInitial: boolean) => {
    try {
      const meta = await apiJson<CloudWorkspaceMeta>('/api/workspace/meta');
      if (!active) return;
      const nextStamp = `${meta.updatedAt || ''}|${meta.sohBaselineEpoch || ''}|${meta.masterPartCount || 0}|${meta.prgrCount || 0}|${JSON.stringify(meta.moduleUpdates || {})}`;
      if (isInitial || nextStamp !== lastMetaStamp) {
        lastMetaStamp = nextStamp;
        callbacks.onWorkspaceMeta(meta);
        if (!isInitial) {
          const [opUsers, grRows, giRows, ttbRows, logRows, pinRes, modRes] = await Promise.all([
            loadAllOperatorAccounts(),
            loadAllGrTransactions(),
            loadAllGiTransactions(),
            loadAllTandaTerima(),
            loadAllAuditLogs(),
            apiJson<{ configured?: boolean }>('/api/security/pin').catch(() => ({ configured: false })),
            callbacks.onModulesData
              ? loadWorkspaceModulesData().catch(() => null)
              : Promise.resolve(null),
          ]);
          if (!active) return;
          if (opUsers.length > 0) callbacks.onOperatorAccounts(opUsers);
          callbacks.onGrTransactions(grRows);
          callbacks.onGiTransactions(giRows);
          callbacks.onTandaTerima(ttbRows);
          callbacks.onAuditLogs(logRows);
          callbacks.onSecurityPinStatus?.(Boolean(pinRes.configured));
          if (modRes && callbacks.onModulesData) callbacks.onModulesData(modRes);
        }
      }
    } catch (err) {
      if (!active) return;
      if (isInitial) {
        console.error('Initial PostgreSQL workspace meta load warning:', err);
      }
    }
  };

  void Promise.all([
    loadMetaAndChanges(true),
    loadAllOperatorAccounts(),
    loadAllGrTransactions(),
    loadAllGiTransactions(),
    loadAllTandaTerima(),
    loadAllAuditLogs(),
    apiJson<{ configured?: boolean }>('/api/security/pin').catch(() => ({ configured: false })),
    apiJson<{ crewPhoto: string }>('/api/workspace/media').catch(() => ({ crewPhoto: '' })),
    callbacks.onModulesData
      ? loadWorkspaceModulesData().catch(() => null)
      : Promise.resolve(null),
    isCloudAdmin && callbacks.onAuthorizedEmails
      ? loadAllAuthorizedEmails().catch(() => null)
      : Promise.resolve(null),
  ])
    .then(([, opUsers, grRows, giRows, ttbRows, logRows, pinRes, mediaRes, modRes, authEmails]) => {
      if (!active) return;
      if (callbacks.onInitialOperationalData) {
        callbacks.onInitialOperationalData({
          users: opUsers,
          grRows,
          giRows,
          ttbRows,
          logRows,
        });
      } else {
        if (opUsers.length > 0) callbacks.onOperatorAccounts(opUsers);
        callbacks.onGrTransactions(grRows);
        callbacks.onGiTransactions(giRows);
        callbacks.onTandaTerima(ttbRows);
        callbacks.onAuditLogs(logRows);
      }
      callbacks.onSecurityPinStatus?.(Boolean(pinRes.configured));
      if (mediaRes.crewPhoto) callbacks.onCrewPhoto(mediaRes.crewPhoto);
      if (modRes && callbacks.onModulesData) callbacks.onModulesData(modRes);
      if (authEmails && callbacks.onAuthorizedEmails) {
        callbacks.onAuthorizedEmails(authEmails);
      }
    })
    .catch((err) => {
      console.error('Initial PostgreSQL load warning:', err);
    });

  // Lightweight single-row meta poll every 15s while tab is visible
  const timer = window.setInterval(() => {
    if (!active || document.visibilityState !== 'visible') return;
    void loadMetaAndChanges(false);
  }, 15000);

  return () => {
    active = false;
    window.clearInterval(timer);
    void WORKSPACE_ID;
  };
}
