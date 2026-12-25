import 'dotenv/config';
import crypto from 'node:crypto';
import express, { type NextFunction, type Request, type Response } from 'express';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { and, asc, desc, eq, sql } from 'drizzle-orm';
import { db } from './src/db/index.ts';
import {
  auditLogs,
  authorizedEmails,
  cloudUsers,
  employees,
  equipment,
  giTransactions,
  grTransactions,
  masterParts,
  operatorAccounts,
  prgrItems,
  tandaTerima,
  workspaceMeta,
  workspaceModules,
} from './src/db/schema.ts';
import {
  WORKSPACE_ID,
  isBootstrappedEmail,
  requireAdmin,
  requireAuth,
  requireAuthorized,
  resolveAccessForUser,
  type AuthRequest,
} from './src/middleware/auth.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env['PORT']) || 3000;
const CHUNK_SIZE_PARTS = 280;
const CHUNK_SIZE_PRGR = 220;
const CHUNK_SIZE_EMP = 400;
const CHUNK_SIZE_EQUIP = 400;

const LEGACY_SHA256_PREFIX = 'sha256:';
const LEGACY_SHA256_SALT = 'SMA_SITE_GAG_C0013W1_PIN_V1::';
const SCRYPT_PREFIX = 'scrypt:';
const OPERATOR_SESSION_SECRET =
  process.env['OPERATOR_SESSION_SECRET'] || crypto.randomBytes(32).toString('hex');
const OPERATOR_TOKEN_TTL_MS = 10 * 60 * 60 * 1000; // 10 hours

interface OperatorTokenPayload {
  username: string;
  name: string;
  role: string;
  exp: number;
}

interface OperatorAuthRequest extends AuthRequest {
  operator?: OperatorTokenPayload;
}

const failedAttemptStore = new Map<string, { count: number; lockUntil: number }>();
const MAX_AUTH_FAILURES = 5;
const AUTH_LOCKOUT_MS = 15 * 60 * 1000;

const datasetReplaceLocks = new Map<
  string,
  { token: string; uid: string; startedAt: number }
>();
const DATASET_LOCK_TTL_MS = 10 * 60 * 1000;

function checkRateLimit(key: string): { allowed: true } | { allowed: false; message: string } {
  const rec = failedAttemptStore.get(key);
  if (!rec) return { allowed: true };
  const now = Date.now();
  if (rec.lockUntil > now) {
    const mins = Math.max(1, Math.ceil((rec.lockUntil - now) / 60000));
    return {
      allowed: false,
      message: `Terlalu banyak percobaan gagal. Dikunci sementara selama ${mins} menit.`,
    };
  }
  if (rec.lockUntil > 0 && rec.lockUntil <= now) {
    failedAttemptStore.delete(key);
  }
  return { allowed: true };
}

function recordAuthFailure(key: string): void {
  const now = Date.now();
  const prev = failedAttemptStore.get(key);
  const nextCount = (prev && prev.lockUntil <= now ? prev.count : 0) + 1;
  failedAttemptStore.set(key, {
    count: nextCount,
    lockUntil: nextCount >= MAX_AUTH_FAILURES ? now + AUTH_LOCKOUT_MS : 0,
  });
}

function clearAuthFailures(key: string): void {
  failedAttemptStore.delete(key);
}

function safeEqualText(a: string, b: string): boolean {
  const bufA = Buffer.from(a, 'utf8');
  const bufB = Buffer.from(b, 'utf8');
  if (bufA.length !== bufB.length) return false;
  return crypto.timingSafeEqual(bufA, bufB);
}

function hashPasswordServer(rawInput: string): string {
  const clean = String(rawInput || '').trim();
  if (!clean) return '';
  if (clean.startsWith(SCRYPT_PREFIX) && clean.split(':').length === 3) {
    return clean;
  }
  const salt = crypto.randomBytes(16).toString('hex');
  const derived = crypto.scryptSync(clean, salt, 64).toString('hex');
  return `${SCRYPT_PREFIX}${salt}:${derived}`;
}

function verifyPasswordServer(
  rawInput: string,
  storedSecret: string
): { valid: boolean; needsUpgrade: boolean } {
  const input = String(rawInput || '').trim();
  const stored = String(storedSecret || '').trim();
  if (!input || !stored) return { valid: false, needsUpgrade: false };

  if (stored.startsWith(SCRYPT_PREFIX)) {
    const parts = stored.split(':');
    if (parts.length !== 3 || !parts[1] || !parts[2]) {
      return { valid: false, needsUpgrade: false };
    }
    try {
      const derived = crypto.scryptSync(input, parts[1], 64).toString('hex');
      return { valid: safeEqualText(derived, parts[2]), needsUpgrade: false };
    } catch {
      return { valid: false, needsUpgrade: false };
    }
  }

  if (stored.startsWith(LEGACY_SHA256_PREFIX)) {
    const hex = crypto
      .createHash('sha256')
      .update(`${LEGACY_SHA256_SALT}${input}`)
      .digest('hex');
    const candidate = `${LEGACY_SHA256_PREFIX}${hex}`;
    return { valid: safeEqualText(candidate, stored), needsUpgrade: true };
  }

  // Legacy plaintext compatibility with automatic upgrade on valid check
  return { valid: safeEqualText(input, stored), needsUpgrade: true };
}

function signOperatorToken(op: { username: string; name: string; role: string }): string {
  const payload: OperatorTokenPayload = {
    username: op.username,
    name: op.name,
    role: op.role,
    exp: Date.now() + OPERATOR_TOKEN_TTL_MS,
  };
  const body = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64url');
  const sig = crypto
    .createHmac('sha256', OPERATOR_SESSION_SECRET)
    .update(body)
    .digest('base64url');
  return `${body}.${sig}`;
}

function parseOperatorToken(
  tokenHeader: string | string[] | undefined
): { status: 'MISSING' | 'INVALID' | 'VALID'; payload?: OperatorTokenPayload } {
  const raw = Array.isArray(tokenHeader) ? tokenHeader[0] : tokenHeader;
  if (!raw || !raw.trim()) return { status: 'MISSING' };
  const parts = raw.trim().split('.');
  if (parts.length !== 2 || !parts[0] || !parts[1]) return { status: 'INVALID' };
  const [body, sig] = parts;
  const expectedSig = crypto
    .createHmac('sha256', OPERATOR_SESSION_SECRET)
    .update(body)
    .digest('base64url');
  if (!safeEqualText(sig, expectedSig)) return { status: 'INVALID' };
  try {
    const decoded = JSON.parse(Buffer.from(body, 'base64url').toString('utf8')) as OperatorTokenPayload;
    if (!decoded?.username || !decoded?.role || !decoded.exp || decoded.exp <= Date.now()) {
      return { status: 'INVALID' };
    }
    return { status: 'VALID', payload: decoded };
  } catch {
    return { status: 'INVALID' };
  }
}

function isServerOrSupervisorRole(role?: string, username?: string): boolean {
  const r = String(role || '').trim().toUpperCase();
  const u = String(username || '').trim().toLowerCase();
  return u === 'adminserver' || r === 'SERVER' || r === 'SUPERVISOR';
}

function isStrictServerAdminRole(role?: string, username?: string): boolean {
  const r = String(role || '').trim().toUpperCase();
  const u = String(username || '').trim().toLowerCase();
  return u === 'adminserver' || r === 'SERVER';
}

const ALLOWED_OPERATOR_ROLES = new Set([
  'SERVER',
  'INVENTORY OFFICER',
  'EXPEDITE OFFICER',
  'HEAD OF DEPARTMENT',
  'SUPERVISOR',
  'FOREMAN',
  'STOREMAN',
  'FUELMAN',
  'HELPER STOREMAN',
  'ADMIN LOGISTIC',
  'VIEWER',
  'SHIFT_ADMIN',
]);

function isSafeRasterDataUrl(value: string): boolean {
  if (!value) return true;
  return /^data:image\/(png|jpeg|jpg|webp);base64,[A-Za-z0-9+/=]+$/i.test(value.trim());
}

const requireOperator = (
  req: OperatorAuthRequest,
  res: Response,
  next: NextFunction
): void => {
  const parsed = parseOperatorToken(req.headers['x-operator-token']);
  if (parsed.status !== 'VALID' || !parsed.payload) {
    res.status(401).json({
      code: 'OPERATOR_SESSION_EXPIRED',
      error: 'Sesi login operator tidak ditemukan atau telah berakhir. Silakan login operator kembali.',
    });
    return;
  }
  req.operator = parsed.payload;
  next();
};

const requireNonViewer = (
  req: OperatorAuthRequest,
  res: Response,
  next: NextFunction
): void => {
  const parsed = parseOperatorToken(req.headers['x-operator-token']);
  if (parsed.status !== 'VALID' || !parsed.payload) {
    res.status(401).json({
      code: 'OPERATOR_SESSION_EXPIRED',
      error: 'Sesi login operator tidak ditemukan atau telah berakhir. Silakan login operator kembali.',
    });
    return;
  }
  req.operator = parsed.payload;
  if (String(parsed.payload.role || '').trim().toUpperCase() === 'VIEWER') {
    res.status(403).json({
      error: 'Akses ditolak: Akun VIEWER hanya diizinkan melihat dan mencetak laporan.',
    });
    return;
  }
  next();
};

function buildVerifiedActorLabel(req: OperatorAuthRequest): string {
  const email = String(req.user?.email || 'cloud').toLowerCase();
  if (req.operator) {
    return `${req.operator.name} (${req.operator.role}) [${email}]`.slice(0, 160);
  }
  return email.slice(0, 160);
}

async function verifySupervisorPinOnServer(
  uid: string,
  pinInput: string
): Promise<{ ok: true } | { ok: false; status: number; error: string }> {
  const rlKey = `pin:${uid}`;
  const rl = checkRateLimit(rlKey);
  if (!rl.allowed) {
    return { ok: false, status: 429, error: rl.message };
  }
  const cleanPin = String(pinInput || '').trim();
  if (!cleanPin) {
    return { ok: false, status: 400, error: 'PIN Adminserver (Anti-Hapus) wajib diisi.' };
  }

  const [metaRow] = await db
    .select({ supervisorPin: workspaceMeta.supervisorPin })
    .from(workspaceMeta)
    .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
    .limit(1);

  let storedSecret = String(metaRow?.supervisorPin || '').trim();
  if (!storedSecret) {
    const [adminOp] = await db
      .select({ pin: operatorAccounts.pin })
      .from(operatorAccounts)
      .where(
        and(
          eq(operatorAccounts.workspaceId, WORKSPACE_ID),
          eq(operatorAccounts.username, 'adminserver')
        )
      )
      .limit(1);
    storedSecret = String(adminOp?.pin || '').trim();
  }

  if (!storedSecret) {
    return {
      ok: false,
      status: 403,
      error: 'PIN Adminserver belum dikonfigurasi di server.',
    };
  }

  const check = verifyPasswordServer(cleanPin, storedSecret);
  if (!check.valid) {
    recordAuthFailure(rlKey);
    return { ok: false, status: 401, error: 'PIN Adminserver (Anti-Hapus) salah!' };
  }

  clearAuthFailures(rlKey);
  if (check.needsUpgrade) {
    const upgraded = hashPasswordServer(cleanPin);
    await db
      .update(workspaceMeta)
      .set({ supervisorPin: upgraded, updatedAt: new Date() })
      .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID));
  }
  return { ok: true };
}

function sanitizeId(raw: unknown, fallbackPrefix = 'doc'): string {
  const cleaned = String(raw || '')
    .trim()
    .replace(/[^a-zA-Z0-9_-]/g, '_')
    .slice(0, 76);
  return cleaned || `${fallbackPrefix}_${Date.now()}`;
}

function asPlainObject(value: unknown): Record<string, unknown> {
  if (value && typeof value === 'object' && !Array.isArray(value)) {
    return value as Record<string, unknown>;
  }
  return {};
}

function handleDbError(res: Response, context: string, error: unknown, userMessage?: string): void {
  console.error(`[DB:${context}]`, error);
  res.status(500).json({
    error: userMessage || 'Terjadi gangguan saat mengakses database server. Silakan coba lagi.',
  });
}

function formatMetaResponse(row: typeof workspaceMeta.$inferSelect) {
  return {
    workspaceId: row.workspaceId,
    sohSyncDate: row.sohSyncDate,
    prgrSyncDate: row.prgrSyncDate,
    hasStartStock: row.hasStartStock,
    sohBaselineEpoch: row.sohBaselineEpoch ?? undefined,
    sohSourceRowCount: row.sohSourceRowCount ?? undefined,
    masterPartCount: row.masterPartCount,
    prgrCount: row.prgrCount,
    employeeCount: row.employeeCount,
    equipCount: row.equipCount,
    masterPartChunkCount: Math.ceil(row.masterPartCount / CHUNK_SIZE_PARTS),
    prgrChunkCount: Math.ceil(row.prgrCount / CHUNK_SIZE_PRGR),
    employeeChunkCount: Math.ceil(row.employeeCount / CHUNK_SIZE_EMP),
    equipChunkCount: Math.ceil(row.equipCount / CHUNK_SIZE_EQUIP),
    warehouseStaff: Array.isArray(row.warehouseStaff) ? row.warehouseStaff : [],
    signatories: row.signatories ?? undefined,
    moduleUpdates: (row.moduleUpdates as Record<string, unknown> | null) ?? undefined,
    updatedByUid: row.updatedByUid,
    updatedAt: row.updatedAt ? row.updatedAt.toISOString() : undefined,
  };
}

function normalizeGrRow(raw: Record<string, unknown>, idOverride?: string) {
  const safeId = sanitizeId(idOverride ?? raw.id, 'GR');
  return {
    id: safeId,
    payload: {
      ...raw,
      id: safeId,
      date: String(raw.date || '').slice(0, 20),
      subinv: String(raw.subinv || 'HUBWH').slice(0, 40),
      suratJalan: String(raw.suratJalan || '').slice(0, 120),
      poNumber: String(raw.poNumber || '').slice(0, 80),
      msrNumber: String(raw.msrNumber || '').slice(0, 80),
      prNumber: String(raw.prNumber || '').slice(0, 80),
      itemNumber: String(raw.itemNumber || '').slice(0, 80),
      description: String(raw.description || '').slice(0, 300),
      qty: Math.max(0, Number(raw.qty) || 0),
      uom: String(raw.uom || '').slice(0, 32),
      price: Number(raw.price) || 0,
      dept: String(raw.dept || '').slice(0, 40),
      transportasi: String(raw.transportasi || '').slice(0, 100),
      prosesBy: String(raw.prosesBy || '').slice(0, 120),
      status: raw.status === 'VOID' ? 'VOID' : 'ACTIVE',
      createdEpoch: raw.createdEpoch !== undefined ? Number(raw.createdEpoch) : undefined,
    },
    txDate: String(raw.date || '').slice(0, 20),
    status: raw.status === 'VOID' ? 'VOID' : 'ACTIVE',
    createdEpoch: raw.createdEpoch !== undefined ? Number(raw.createdEpoch) : null,
  };
}

function normalizeGiRow(raw: Record<string, unknown>, idOverride?: string) {
  const safeId = sanitizeId(idOverride ?? raw.id, 'GI');
  return {
    id: safeId,
    payload: {
      ...raw,
      id: safeId,
      date: String(raw.date || '').slice(0, 20),
      month: String(raw.month || '').slice(0, 20),
      shift: String(raw.shift || '').slice(0, 40),
      subinv: String(raw.subinv || 'HUBWH').slice(0, 40),
      docNumber: String(raw.docNumber || '').slice(0, 100),
      dept: String(raw.dept || '').slice(0, 40),
      itemNumber: String(raw.itemNumber || '').slice(0, 80),
      description: String(raw.description || '').slice(0, 300),
      qty: Math.max(0, Number(raw.qty) || 0),
      uom: String(raw.uom || '').slice(0, 32),
      equipCode: String(raw.equipCode || '').slice(0, 60),
      equipNumber: String(raw.equipNumber || '').slice(0, 80),
      employeeId: String(raw.employeeId || '').slice(0, 60),
      smagId: String(raw.smagId || '').slice(0, 60),
      employeeName: String(raw.employeeName || '').slice(0, 120),
      prosesBy: String(raw.prosesBy || '').slice(0, 120),
      remarks: String(raw.remarks || '').slice(0, 300),
      status: raw.status === 'VOID' ? 'VOID' : 'ACTIVE',
      createdEpoch: raw.createdEpoch !== undefined ? Number(raw.createdEpoch) : undefined,
    },
    txDate: String(raw.date || '').slice(0, 20),
    status: raw.status === 'VOID' ? 'VOID' : 'ACTIVE',
    createdEpoch: raw.createdEpoch !== undefined ? Number(raw.createdEpoch) : null,
  };
}

function normalizeTtbRow(raw: Record<string, unknown>, idOverride?: string) {
  const safeId = sanitizeId(idOverride ?? raw.id, 'TTB');
  const items = Array.isArray(raw.items) ? raw.items.slice(0, 200) : [];
  return {
    id: safeId,
    docNumber: String(raw.docNumber || '').slice(0, 80),
    txDate: String(raw.date || '').slice(0, 20),
    status: raw.status === 'VOID' ? 'VOID' : 'ACTIVE',
    payload: {
      ...raw,
      id: safeId,
      docNumber: String(raw.docNumber || '').slice(0, 80),
      date: String(raw.date || '').slice(0, 20),
      shift: String(raw.shift || '').slice(0, 40),
      dept: String(raw.dept || '').slice(0, 40),
      receiverName: String(raw.receiverName || '').slice(0, 120),
      receiverSmaId: String(raw.receiverSmaId || '').slice(0, 60),
      receiverSmagId: String(raw.receiverSmagId || '').slice(0, 60),
      equipment: String(raw.equipment || '').slice(0, 80),
      handedBy: String(raw.handedBy || '').slice(0, 120),
      remarks: String(raw.remarks || '').slice(0, 400),
      status: raw.status === 'VOID' ? 'VOID' : 'ACTIVE',
      statusTt: raw.statusTt === 'CLOSED' ? 'CLOSED' : 'OPEN',
      items,
      handedRole: raw.handedRole ? String(raw.handedRole).slice(0, 64) : undefined,
      mengetahuiName: raw.mengetahuiName ? String(raw.mengetahuiName).slice(0, 120) : undefined,
      mengetahuiRole: raw.mengetahuiRole ? String(raw.mengetahuiRole).slice(0, 64) : undefined,
      giDocNumber: raw.giDocNumber ? String(raw.giDocNumber).slice(0, 100) : undefined,
      msrDocNumber: raw.msrDocNumber ? String(raw.msrDocNumber).slice(0, 100) : undefined,
    },
  };
}

type DbTx = Parameters<Parameters<typeof db.transaction>[0]>[0];

async function applyModuleUpdateTx(
  executor: DbTx | typeof db,
  moduleKey: string,
  info: Record<string, unknown>,
  uid: string
) {
  const safeKey = sanitizeId(moduleKey, 'admin').slice(0, 32);
  const cleanInfo = {
    at: String(info.at || new Date().toISOString().replace('T', ' ').slice(0, 19) + ' WIT').slice(0, 40),
    epoch: Number(info.epoch) || Date.now(),
    by: String(info.by || 'SYSTEM').slice(0, 120),
    ref: String(info.ref || '-').slice(0, 160),
    ...(info.totalCount !== undefined ? { totalCount: Number(info.totalCount) } : {}),
    ...(info.action ? { action: String(info.action).slice(0, 60) } : {}),
    ...(info.docId ? { docId: String(info.docId).slice(0, 80) } : {}),
  };

  const [existing] = await executor
    .select({ moduleUpdates: workspaceMeta.moduleUpdates })
    .from(workspaceMeta)
    .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
    .limit(1);

  if (!existing) return;
  const merged = {
    ...asPlainObject(existing.moduleUpdates),
    [safeKey]: cleanInfo,
  };
  await executor
    .update(workspaceMeta)
    .set({
      moduleUpdates: merged,
      updatedByUid: uid,
      updatedAt: new Date(),
    })
    .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID));
}

async function applyModuleUpdate(moduleKey: string, info: Record<string, unknown>, uid: string) {
  return applyModuleUpdateTx(db, moduleKey, info, uid);
}

async function applyModulesSyncTx(
  tx: DbTx,
  modulesSyncRaw: unknown,
  uid: string
): Promise<void> {
  if (!modulesSyncRaw || typeof modulesSyncRaw !== 'object') return;
  const syncObj = asPlainObject(modulesSyncRaw);
  const hasLube = syncObj.lubricantData !== undefined;
  const hasFuel = syncObj.fuelData !== undefined;
  const hasExtra = syncObj.extraData !== undefined;
  if (!hasLube && !hasFuel && !hasExtra) return;

  const [existing] = await tx
    .select({
      lubricantData: workspaceModules.lubricantData,
      fuelData: workspaceModules.fuelData,
      extraData: workspaceModules.extraData,
    })
    .from(workspaceModules)
    .where(eq(workspaceModules.workspaceId, WORKSPACE_ID))
    .limit(1);

  const nextLube = hasLube
    ? ((syncObj.lubricantData as Record<string, unknown> | null) ?? null)
    : (existing?.lubricantData ?? null);
  const nextFuel = hasFuel
    ? ((syncObj.fuelData as Record<string, unknown> | null) ?? null)
    : (existing?.fuelData ?? null);
  const nextExtra = hasExtra
    ? ((syncObj.extraData as Record<string, unknown> | null) ?? null)
    : (existing?.extraData ?? null);

  await tx
    .insert(workspaceModules)
    .values({
      workspaceId: WORKSPACE_ID,
      lubricantData: nextLube,
      fuelData: nextFuel,
      extraData: nextExtra,
      updatedByUid: uid,
      updatedAt: new Date(),
    })
    .onConflictDoUpdate({
      target: workspaceModules.workspaceId,
      set: {
        lubricantData: nextLube,
        fuelData: nextFuel,
        extraData: nextExtra,
        updatedByUid: uid,
        updatedAt: new Date(),
      },
    });

  if (syncObj.moduleMeta && syncObj.moduleKey) {
    await applyModuleUpdateTx(
      tx,
      String(syncObj.moduleKey),
      asPlainObject(syncObj.moduleMeta),
      uid
    );
  }
}

async function batchInsertRows<T>(rows: T[], size: number, fn: (slice: T[]) => Promise<unknown>) {
  for (let i = 0; i < rows.length; i += size) {
    await fn(rows.slice(i, i + size));
  }
}

async function startServer() {
  const app = express();
  app.set('trust proxy', 1);
  app.use(express.json({ limit: '50mb' }));

  // Lightweight health endpoint (no DB probe on startup/health check)
  app.get('/api/health', (_req: Request, res: Response) => {
    res.json({ ok: true, engine: 'postgresql' });
  });

  // Auth & workspace access resolution (never leaks secrets or hashes)
  app.get('/api/auth/access', requireAuth, async (req: AuthRequest, res: Response) => {
    try {
      const access = await resolveAccessForUser(req.user!);
      let workspaceExists = false;
      let operatorCount = 0;
      let hasSupervisorPin = false;
      if (access.authorized) {
        const [meta] = await db
          .select({
            workspaceId: workspaceMeta.workspaceId,
            supervisorPin: workspaceMeta.supervisorPin,
          })
          .from(workspaceMeta)
          .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
          .limit(1);
        workspaceExists = Boolean(meta);
        hasSupervisorPin = Boolean(meta?.supervisorPin && meta.supervisorPin.trim());
        const [{ cnt }] = await db
          .select({ cnt: sql<number>`count(*)::int` })
          .from(operatorAccounts)
          .where(and(eq(operatorAccounts.workspaceId, WORKSPACE_ID), sql`length(trim(${operatorAccounts.pin})) > 0`));
        operatorCount = cnt || 0;
      }
      res.json({ ...access, workspaceExists, operatorCount, hasSupervisorPin });
    } catch (error) {
      handleDbError(res, 'auth_access', error, 'Gagal memverifikasi akses akun di server.');
    }
  });

  // First-time Adminserver Claim / Bootstrap (only works before any operator has an active password)
  app.post('/api/auth/bootstrap-admin', requireAuth, requireAuthorized, requireAdmin, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const adminPassword = String(body.adminPassword || '').trim();
      const supervisorPin = String(body.supervisorPin || '').trim();
      const adminName = String(body.adminName || 'SUPERVISOR KONTROL').trim().toUpperCase().slice(0, 120);

      if (adminPassword.length < 6) {
        res.status(400).json({ error: 'Password Adminserver minimal 6 karakter.' });
        return;
      }
      if (supervisorPin.length < 4) {
        res.status(400).json({ error: 'PIN Anti-Hapus minimal 4 karakter.' });
        return;
      }

      const uid = req.user!.uid;
      const actorEmail = String(req.user!.email || 'cloud').toLowerCase();
      const hashedAdminPass = hashPasswordServer(adminPassword);
      const hashedSupPin = hashPasswordServer(supervisorPin);

      const claimed = await db.transaction(async (tx) => {
        const [{ activeCnt }] = await tx
          .select({ activeCnt: sql<number>`count(*)::int` })
          .from(operatorAccounts)
          .where(
            and(
              eq(operatorAccounts.workspaceId, WORKSPACE_ID),
              sql`length(trim(${operatorAccounts.pin})) > 0`
            )
          );
        const [meta] = await tx
          .select({ supervisorPin: workspaceMeta.supervisorPin })
          .from(workspaceMeta)
          .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
          .limit(1);

        if ((activeCnt || 0) > 0 && meta?.supervisorPin?.trim()) {
          return false;
        }

        await tx
          .insert(workspaceMeta)
          .values({
            workspaceId: WORKSPACE_ID,
            supervisorPin: hashedSupPin,
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .onConflictDoUpdate({
            target: workspaceMeta.workspaceId,
            set: {
              supervisorPin: hashedSupPin,
              updatedByUid: uid,
              updatedAt: new Date(),
            },
          });

        await tx
          .insert(operatorAccounts)
          .values({
            username: 'adminserver',
            workspaceId: WORKSPACE_ID,
            name: adminName || 'SUPERVISOR KONTROL',
            role: 'Server',
            shift: 'DAY SHIFT',
            pin: hashedAdminPass,
            signatureUrl: '',
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .onConflictDoUpdate({
            target: operatorAccounts.username,
            set: {
              workspaceId: WORKSPACE_ID,
              name: adminName || 'SUPERVISOR KONTROL',
              role: 'Server',
              shift: 'DAY SHIFT',
              pin: hashedAdminPass,
              updatedByUid: uid,
              updatedAt: new Date(),
            },
          });

        await tx.insert(auditLogs).values({
          workspaceId: WORKSPACE_ID,
          timestamp: new Date().toISOString().replace('T', ' ').slice(0, 19) + ' WIT',
          action: 'BOOTSTRAP_ADMIN',
          reference: 'adminserver',
          actor: `${adminName || 'SUPERVISOR KONTROL'} (Server) [${actorEmail}]`.slice(0, 160),
          details: 'Aktivasi akun Adminserver & PIN Anti-Hapus pertama kali berhasil.',
          createdByUid: uid,
        });

        return true;
      });

      if (!claimed) {
        res.status(409).json({
          error: 'Akun Adminserver sudah aktif. Silakan login menggunakan username & password Anda.',
        });
        return;
      }

      const userOut = {
        username: 'adminserver',
        name: adminName || 'SUPERVISOR KONTROL',
        role: 'Server',
        shift: 'DAY SHIFT',
      };
      const operatorToken = signOperatorToken(userOut);
      res.json({ ok: true, user: userOut, operatorToken });
    } catch (error) {
      handleDbError(res, 'bootstrap_admin', error);
    }
  });

  // Server-side Operator Login with scrypt verification, legacy auto-upgrade, and brute-force lockout
  app.post('/api/auth/operator-login', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const rawUsername = String(body.username || '').trim().toLowerCase();
      const rawPassword = String(body.password || '').trim();
      const uname = sanitizeId(rawUsername, 'user').slice(0, 64);

      if (!rawUsername || !rawPassword) {
        res.status(400).json({ error: 'Username dan Password wajib diisi.' });
        return;
      }

      const uid = req.user!.uid;
      const rlKey = `login:${uid}:${uname}`;
      const rl = checkRateLimit(rlKey);
      if (!rl.allowed) {
        res.status(429).json({ error: rl.message });
        return;
      }

      const [row] = await db
        .select()
        .from(operatorAccounts)
        .where(and(eq(operatorAccounts.workspaceId, WORKSPACE_ID), eq(operatorAccounts.username, uname)))
        .limit(1);

      if (!row) {
        recordAuthFailure(rlKey);
        res.status(401).json({ error: 'Username atau Password salah! Pastikan akun dan password Anda benar.' });
        return;
      }

      if (!row.pin || !row.pin.trim()) {
        res.status(403).json({
          error: `Akun "${row.username}" belum diatur password-nya. Hubungi adminserver untuk aktivasi password.`,
        });
        return;
      }

      const check = verifyPasswordServer(rawPassword, row.pin);
      if (!check.valid) {
        recordAuthFailure(rlKey);
        res.status(401).json({ error: 'Username atau Password salah! Pastikan akun dan password Anda benar.' });
        return;
      }

      clearAuthFailures(rlKey);

      if (check.needsUpgrade) {
        const upgraded = hashPasswordServer(rawPassword);
        await db
          .update(operatorAccounts)
          .set({ pin: upgraded, updatedAt: new Date() })
          .where(and(eq(operatorAccounts.workspaceId, WORKSPACE_ID), eq(operatorAccounts.username, row.username)));
      }

      const userOut = {
        username: row.username,
        name: row.name,
        role: row.role,
        shift: row.shift,
        signatureUrl: row.signatureUrl || undefined,
      };
      const operatorToken = signOperatorToken({
        username: row.username,
        name: row.name,
        role: row.role,
      });

      const email = String(req.user!.email || 'cloud').toLowerCase();
      await db.insert(auditLogs).values({
        workspaceId: WORKSPACE_ID,
        timestamp: new Date().toISOString().replace('T', ' ').slice(0, 19) + ' WIT',
        action: 'USER_LOGIN',
        reference: row.username,
        actor: `${row.name} (${row.role}) [${email}]`.slice(0, 160),
        details: `Login server terverifikasi sebagai ${row.name} (${row.role})`,
        createdByUid: uid,
      });

      res.json({ ok: true, user: userOut, operatorToken });
    } catch (error) {
      handleDbError(res, 'operator_login', error, 'Gagal memverifikasi login operator di server.');
    }
  });

  // Verify Supervisor PIN on server (rate-limited)
  app.post('/api/security/verify-pin', requireAuth, requireAuthorized, requireOperator, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const pinInput = String(asPlainObject(req.body).pin || '');
      const check = await verifySupervisorPinOnServer(req.user!.uid, pinInput);
      if (!check.ok) {
        res.status(check.status).json({ error: check.error });
        return;
      }
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'verify_pin', error);
    }
  });

  // Workspace meta
  app.get('/api/workspace/meta', requireAuth, requireAuthorized, async (_req: AuthRequest, res: Response) => {
    try {
      const [row] = await db
        .select()
        .from(workspaceMeta)
        .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
        .limit(1);
      if (!row) {
        res.status(404).json({ error: 'Workspace belum diinisialisasi.', exists: false });
        return;
      }
      res.json(formatMetaResponse(row));
    } catch (error) {
      handleDbError(res, 'get_meta', error);
    }
  });

  app.put('/api/workspace/meta', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const uid = req.user!.uid;
      const [existing] = await db
        .select()
        .from(workspaceMeta)
        .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
        .limit(1);

      const nextStaff = Array.isArray(body.warehouseStaff)
        ? body.warehouseStaff.slice(0, 500).map((s) => String(s).slice(0, 120))
        : existing?.warehouseStaff ?? [];

      const rawSig = body.signatories !== undefined ? asPlainObject(body.signatories) : null;
      const nextSig = rawSig
        ? {
            createdBy: String(rawSig.createdBy || '').slice(0, 120),
            checkedBy: String(rawSig.checkedBy || '').slice(0, 120),
            acknowledgedBy: String(rawSig.acknowledgedBy || '').slice(0, 120),
          }
        : existing?.signatories ?? null;

      const nextModuleUpdates =
        body.moduleUpdates !== undefined
          ? asPlainObject(body.moduleUpdates)
          : existing?.moduleUpdates ?? null;

      const values = {
        workspaceId: WORKSPACE_ID,
        sohSyncDate: String(body.sohSyncDate ?? existing?.sohSyncDate ?? '2026-12-16').slice(0, 20),
        prgrSyncDate: String(body.prgrSyncDate ?? existing?.prgrSyncDate ?? '2026-12-16').slice(0, 20),
        hasStartStock:
          body.hasStartStock !== undefined ? Boolean(body.hasStartStock) : existing?.hasStartStock ?? false,
        sohBaselineEpoch:
          body.sohBaselineEpoch !== undefined
            ? Number(body.sohBaselineEpoch)
            : existing?.sohBaselineEpoch ?? null,
        sohSourceRowCount:
          body.sohSourceRowCount !== undefined
            ? Number(body.sohSourceRowCount)
            : existing?.sohSourceRowCount ?? null,
        masterPartCount:
          body.masterPartCount !== undefined
            ? Math.max(0, Number(body.masterPartCount) || 0)
            : existing?.masterPartCount ?? 0,
        prgrCount:
          body.prgrCount !== undefined
            ? Math.max(0, Number(body.prgrCount) || 0)
            : existing?.prgrCount ?? 0,
        employeeCount:
          body.employeeCount !== undefined
            ? Math.max(0, Number(body.employeeCount) || 0)
            : existing?.employeeCount ?? 0,
        equipCount:
          body.equipCount !== undefined
            ? Math.max(0, Number(body.equipCount) || 0)
            : existing?.equipCount ?? 0,
        warehouseStaff: nextStaff,
        signatories: nextSig,
        moduleUpdates: nextModuleUpdates,
        updatedByUid: uid,
        updatedAt: new Date(),
      };

      const [saved] = await db
        .insert(workspaceMeta)
        .values({
          ...values,
          crewPhoto: existing?.crewPhoto ?? '',
          supervisorPin: existing?.supervisorPin ?? '',
        })
        .onConflictDoUpdate({
          target: workspaceMeta.workspaceId,
          set: values,
        })
        .returning();

      res.json(formatMetaResponse(saved));
    } catch (error) {
      handleDbError(res, 'put_meta', error);
    }
  });

  app.post('/api/workspace/module-update', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const moduleKey = String(body.moduleKey || 'admin');
      const info = asPlainObject(body.info);
      await applyModuleUpdate(moduleKey, info, req.user!.uid);
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'module_update', error);
    }
  });

  // Lubricant, Fuel & Extra workspace module JSONB storage
  app.get('/api/workspace/modules-data', requireAuth, requireAuthorized, async (_req: AuthRequest, res: Response) => {
    try {
      const [row] = await db
        .select({
          lubricantData: workspaceModules.lubricantData,
          fuelData: workspaceModules.fuelData,
          extraData: workspaceModules.extraData,
        })
        .from(workspaceModules)
        .where(eq(workspaceModules.workspaceId, WORKSPACE_ID))
        .limit(1);
      res.json({
        lubricantData: row?.lubricantData ?? null,
        fuelData: row?.fuelData ?? null,
        extraData: row?.extraData ?? null,
      });
    } catch (error) {
      handleDbError(res, 'get_modules_data', error);
    }
  });

  app.put('/api/workspace/modules-data', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const uid = req.user!.uid;
      await db.transaction(async (tx) => {
        await applyModulesSyncTx(tx, body, uid);
      });
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'put_modules_data', error);
    }
  });

  // Media (crew photo)
  app.get('/api/workspace/media', requireAuth, requireAuthorized, async (_req: AuthRequest, res: Response) => {
    try {
      const [row] = await db
        .select({ crewPhoto: workspaceMeta.crewPhoto })
        .from(workspaceMeta)
        .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
        .limit(1);
      res.json({ crewPhoto: row?.crewPhoto || '' });
    } catch (error) {
      handleDbError(res, 'get_media', error);
    }
  });

  app.put('/api/workspace/media', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const crewPhoto = String(asPlainObject(req.body).crewPhoto || '').trim();
      if (crewPhoto.length > 1_500_000) {
        res.status(400).json({ error: 'Ukuran foto terlalu besar.' });
        return;
      }
      if (crewPhoto && !isSafeRasterDataUrl(crewPhoto)) {
        res.status(400).json({ error: 'Format foto tidak valid. Gunakan PNG, JPEG, atau WebP.' });
        return;
      }
      await db
        .update(workspaceMeta)
        .set({ crewPhoto, updatedByUid: req.user!.uid, updatedAt: new Date() })
        .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID));
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'put_media', error);
    }
  });

  // Security PIN status (NEVER returns PIN hash)
  app.get('/api/security/pin', requireAuth, requireAuthorized, async (_req: AuthRequest, res: Response) => {
    try {
      const [row] = await db
        .select({ supervisorPin: workspaceMeta.supervisorPin })
        .from(workspaceMeta)
        .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
        .limit(1);
      res.json({ configured: Boolean(row?.supervisorPin && row.supervisorPin.trim()) });
    } catch (error) {
      handleDbError(res, 'get_pin', error);
    }
  });

  // Change Anti-Hapus PIN (strictly server-verified oldPin + adminserver + Cloud Admin)
  app.put('/api/security/pin', requireAuth, requireAuthorized, requireAdmin, requireOperator, async (req: OperatorAuthRequest, res: Response) => {
    try {
      if (!isStrictServerAdminRole(req.operator?.role, req.operator?.username)) {
        res.status(403).json({ error: 'Hanya akun adminserver yang dapat mengubah PIN Anti-Hapus.' });
        return;
      }
      const body = asPlainObject(req.body);
      const oldPin = String(body.oldPin || '').trim();
      const newPin = String(body.newPin || '').trim();
      const moduleMeta = body.moduleMeta ? asPlainObject(body.moduleMeta) : null;
      const uid = req.user!.uid;

      if (newPin.length < 4) {
        res.status(400).json({ error: 'PIN Anti-Hapus baru minimal 4 karakter.' });
        return;
      }

      const [existingMeta] = await db
        .select({ supervisorPin: workspaceMeta.supervisorPin })
        .from(workspaceMeta)
        .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
        .limit(1);

      if (existingMeta?.supervisorPin && existingMeta.supervisorPin.trim()) {
        const oldCheck = await verifySupervisorPinOnServer(uid, oldPin);
        if (!oldCheck.ok) {
          res.status(oldCheck.status).json({ error: oldCheck.error });
          return;
        }
      }

      const hashedNewPin = hashPasswordServer(newPin);
      await db.transaction(async (tx) => {
        await tx
          .update(workspaceMeta)
          .set({ supervisorPin: hashedNewPin, updatedByUid: uid, updatedAt: new Date() })
          .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID));

        if (moduleMeta) {
          await applyModuleUpdateTx(tx, 'admin', { ...moduleMeta, docId: WORKSPACE_ID, action: 'PIN_UPDATE' }, uid);
        }
      });

      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'put_pin', error);
    }
  });

  // Operator accounts (NEVER exposes password/PIN hashes to browser)
  app.get('/api/operators', requireAuth, requireAuthorized, async (_req: AuthRequest, res: Response) => {
    try {
      const rows = await db
        .select({
          username: operatorAccounts.username,
          name: operatorAccounts.name,
          role: operatorAccounts.role,
          shift: operatorAccounts.shift,
          signatureUrl: operatorAccounts.signatureUrl,
          hasPin: sql<boolean>`length(trim(${operatorAccounts.pin})) > 0`,
        })
        .from(operatorAccounts)
        .where(eq(operatorAccounts.workspaceId, WORKSPACE_ID))
        .orderBy(asc(operatorAccounts.username));
      res.json({
        items: rows.map((v) => ({
          username: v.username,
          name: v.name,
          role: v.role,
          shift: v.shift,
          hasPin: Boolean(v.hasPin),
          signatureUrl: v.signatureUrl || undefined,
        })),
      });
    } catch (error) {
      handleDbError(res, 'get_operators', error);
    }
  });

  app.post('/api/operators', requireAuth, requireAuthorized, requireAdmin, requireOperator, async (req: OperatorAuthRequest, res: Response) => {
    try {
      if (!isStrictServerAdminRole(req.operator?.role, req.operator?.username)) {
        res.status(403).json({ error: 'Hanya akun adminserver yang dapat mengelola akun operator.' });
        return;
      }
      const body = asPlainObject(req.body);
      const u = asPlainObject(body.user);
      const cleanNew = sanitizeId(String(u.username || '').toLowerCase(), 'user').slice(0, 64);
      const cleanOld = body.oldUsername
        ? sanitizeId(String(body.oldUsername).toLowerCase(), 'user').slice(0, 64)
        : null;
      const rawPin = String(u.pin || '').trim();
      const uid = req.user!.uid;

      if (!cleanNew || !String(u.name || '').trim()) {
        res.status(400).json({ error: 'Username dan Nama/PIC wajib diisi.' });
        return;
      }

      const rawRole = String(u.role || 'Admin Logistic').trim().slice(0, 64);
      if (!ALLOWED_OPERATOR_ROLES.has(rawRole.toUpperCase())) {
        res.status(400).json({ error: 'Role operator tidak dikenali.' });
        return;
      }
      if (cleanOld === 'adminserver' && cleanNew !== 'adminserver') {
        res.status(403).json({ error: 'Username adminserver tidak dapat diubah.' });
        return;
      }
      if (cleanNew === 'adminserver' && rawRole.toUpperCase() !== 'SERVER') {
        res.status(403).json({ error: 'Role akun adminserver harus tetap Server.' });
        return;
      }

      const signatureUrl = String(u.signatureUrl || '').trim().slice(0, 200_000);
      if (signatureUrl && !isSafeRasterDataUrl(signatureUrl)) {
        res.status(400).json({ error: 'Format gambar tanda tangan tidak valid (hanya PNG/JPEG/WebP).' });
        return;
      }

      const [existingRow] = await db
        .select()
        .from(operatorAccounts)
        .where(
          and(
            eq(operatorAccounts.workspaceId, WORKSPACE_ID),
            eq(operatorAccounts.username, cleanOld || cleanNew)
          )
        )
        .limit(1);

      let finalStoredPin = '';
      if (rawPin) {
        if (rawPin.length < 4 && !rawPin.startsWith(SCRYPT_PREFIX) && !rawPin.startsWith(LEGACY_SHA256_PREFIX)) {
          res.status(400).json({ error: 'Password/PIN baru minimal 4 karakter.' });
          return;
        }
        finalStoredPin = hashPasswordServer(rawPin);
      } else if (existingRow?.pin && existingRow.pin.trim()) {
        // Preserve existing hashed PIN on profile edit if left blank
        finalStoredPin = existingRow.pin;
      } else {
        res.status(400).json({ error: 'Password/PIN wajib diisi untuk akun baru (min. 4 karakter).' });
        return;
      }

      await db.transaction(async (tx) => {
        if (cleanOld && cleanOld !== cleanNew) {
          await tx
            .delete(operatorAccounts)
            .where(and(eq(operatorAccounts.workspaceId, WORKSPACE_ID), eq(operatorAccounts.username, cleanOld)));
        }
        await tx
          .insert(operatorAccounts)
          .values({
            username: cleanNew,
            workspaceId: WORKSPACE_ID,
            name: String(u.name || cleanNew).slice(0, 120),
            role: rawRole,
            shift: String(u.shift || 'DAY SHIFT').slice(0, 40),
            pin: finalStoredPin,
            signatureUrl,
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .onConflictDoUpdate({
            target: operatorAccounts.username,
            set: {
              workspaceId: WORKSPACE_ID,
              name: String(u.name || cleanNew).slice(0, 120),
              role: rawRole,
              shift: String(u.shift || 'DAY SHIFT').slice(0, 40),
              pin: finalStoredPin,
              signatureUrl,
              updatedByUid: uid,
              updatedAt: new Date(),
            },
          });

        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'admin',
            { ...asPlainObject(body.moduleMeta), docId: cleanNew, action: 'OPERATOR_SYNC' },
            uid
          );
        }
      });

      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'save_operator', error);
    }
  });

  // Large master datasets (parts, prgr, employees, equipment)
  app.get('/api/dataset/:kind', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    const kind = String(req.params.kind || '').toLowerCase();
    const limitParam = Number(req.query.limit);
    const offsetParam = Number(req.query.offset);
    const hasPagination = Number.isFinite(limitParam) && limitParam > 0;
    const limitVal = hasPagination ? Math.min(25000, Math.floor(limitParam)) : undefined;
    const offsetVal = Number.isFinite(offsetParam) && offsetParam >= 0 ? Math.floor(offsetParam) : 0;

    try {
      let items: Record<string, unknown>[] = [];
      let total = 0;

      if (kind === 'parts') {
        const [{ cnt }] = await db
          .select({ cnt: sql<number>`count(*)::int` })
          .from(masterParts)
          .where(eq(masterParts.workspaceId, WORKSPACE_ID));
        total = cnt || 0;
        const q = db
          .select({ payload: masterParts.payload })
          .from(masterParts)
          .where(eq(masterParts.workspaceId, WORKSPACE_ID))
          .orderBy(asc(masterParts.id));
        const rows = hasPagination ? await q.limit(limitVal!).offset(offsetVal) : await q;
        items = rows.map((r) => r.payload);
      } else if (kind === 'prgr') {
        const [{ cnt }] = await db
          .select({ cnt: sql<number>`count(*)::int` })
          .from(prgrItems)
          .where(eq(prgrItems.workspaceId, WORKSPACE_ID));
        total = cnt || 0;
        const q = db
          .select({ payload: prgrItems.payload })
          .from(prgrItems)
          .where(eq(prgrItems.workspaceId, WORKSPACE_ID))
          .orderBy(asc(prgrItems.id));
        const rows = hasPagination ? await q.limit(limitVal!).offset(offsetVal) : await q;
        items = rows.map((r) => r.payload);
      } else if (kind === 'employees') {
        const [{ cnt }] = await db
          .select({ cnt: sql<number>`count(*)::int` })
          .from(employees)
          .where(eq(employees.workspaceId, WORKSPACE_ID));
        total = cnt || 0;
        const q = db
          .select({ payload: employees.payload })
          .from(employees)
          .where(eq(employees.workspaceId, WORKSPACE_ID))
          .orderBy(asc(employees.id));
        const rows = hasPagination ? await q.limit(limitVal!).offset(offsetVal) : await q;
        items = rows.map((r) => r.payload);
      } else if (kind === 'equipment') {
        const [{ cnt }] = await db
          .select({ cnt: sql<number>`count(*)::int` })
          .from(equipment)
          .where(eq(equipment.workspaceId, WORKSPACE_ID));
        total = cnt || 0;
        const q = db
          .select({ payload: equipment.payload })
          .from(equipment)
          .where(eq(equipment.workspaceId, WORKSPACE_ID))
          .orderBy(asc(equipment.id));
        const rows = hasPagination ? await q.limit(limitVal!).offset(offsetVal) : await q;
        items = rows.map((r) => r.payload);
      } else {
        res.status(400).json({ error: 'Jenis dataset tidak dikenali.' });
        return;
      }

      res.json({ items, total, offset: offsetVal });
    } catch (error) {
      handleDbError(res, `get_dataset_${kind}`, error);
    }
  });

  app.post('/api/dataset/:kind/replace', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    const kind = String(req.params.kind || '').toLowerCase();
    const body = asPlainObject(req.body);
    const mode = String(body.mode || 'append');
    const replaceToken = String(body.replaceToken || '').trim().slice(0, 80);
    const rawItems = Array.isArray(body.items) ? body.items : [];
    const uid = req.user!.uid;

    if (!['parts', 'prgr', 'employees', 'equipment'].includes(kind)) {
      res.status(400).json({ error: 'Jenis dataset tidak dikenali.' });
      return;
    }

    const now = Date.now();
    const activeLock = datasetReplaceLocks.get(kind);
    if (mode === 'init') {
      if (
        activeLock &&
        now - activeLock.startedAt < DATASET_LOCK_TTL_MS &&
        replaceToken &&
        activeLock.token !== replaceToken
      ) {
        res.status(409).json({
          error: 'Proses upload dataset yang sama sedang berjalan di perangkat lain. Tunggu beberapa detik lalu coba lagi.',
        });
        return;
      }
      if (replaceToken) {
        datasetReplaceLocks.set(kind, { token: replaceToken, uid, startedAt: now });
      }
    } else if (replaceToken && activeLock && activeLock.token !== replaceToken) {
      res.status(409).json({
        error: 'Sesi upload dataset tertimpa proses upload baru. Muat ulang data lalu ulangi upload.',
      });
      return;
    }

    try {
      if (mode === 'init') {
        if (kind === 'parts') {
          await db.delete(masterParts).where(eq(masterParts.workspaceId, WORKSPACE_ID));
        } else if (kind === 'prgr') {
          await db.delete(prgrItems).where(eq(prgrItems.workspaceId, WORKSPACE_ID));
        } else if (kind === 'employees') {
          await db.delete(employees).where(eq(employees.workspaceId, WORKSPACE_ID));
        } else if (kind === 'equipment') {
          await db.delete(equipment).where(eq(equipment.workspaceId, WORKSPACE_ID));
        }
      }

      if (rawItems.length > 0) {
        const objects = rawItems.map((it) => asPlainObject(it));
        if (kind === 'parts') {
          await batchInsertRows(objects, 500, (slice) =>
            db.insert(masterParts).values(
              slice.map((p) => ({
                workspaceId: WORKSPACE_ID,
                itemNumber: String(p.itemNumber || '').slice(0, 80),
                payload: p,
              }))
            )
          );
        } else if (kind === 'prgr') {
          await batchInsertRows(objects, 500, (slice) =>
            db.insert(prgrItems).values(
              slice.map((p) => ({
                workspaceId: WORKSPACE_ID,
                poNumber: String(p.poNumber || '').slice(0, 80),
                itemNumber: String(p.itemNumber || '').slice(0, 80),
                payload: p,
              }))
            )
          );
        } else if (kind === 'employees') {
          await batchInsertRows(objects, 500, (slice) =>
            db.insert(employees).values(
              slice.map((p) => ({
                workspaceId: WORKSPACE_ID,
                smaId: String(p.smaId || p.id || '').slice(0, 60),
                payload: p,
              }))
            )
          );
        } else if (kind === 'equipment') {
          await batchInsertRows(objects, 500, (slice) =>
            db.insert(equipment).values(
              slice.map((p) => ({
                workspaceId: WORKSPACE_ID,
                eqNumber: String(p.eqNumber || p.code || '').slice(0, 80),
                payload: p,
              }))
            )
          );
        }
      }

      if (mode === 'finalize') {
        let count = 0;
        if (kind === 'parts') {
          const [{ cnt }] = await db
            .select({ cnt: sql<number>`count(*)::int` })
            .from(masterParts)
            .where(eq(masterParts.workspaceId, WORKSPACE_ID));
          count = cnt || 0;
          await db
            .update(workspaceMeta)
            .set({ masterPartCount: count, updatedByUid: uid, updatedAt: new Date() })
            .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID));
        } else if (kind === 'prgr') {
          const [{ cnt }] = await db
            .select({ cnt: sql<number>`count(*)::int` })
            .from(prgrItems)
            .where(eq(prgrItems.workspaceId, WORKSPACE_ID));
          count = cnt || 0;
          await db
            .update(workspaceMeta)
            .set({ prgrCount: count, updatedByUid: uid, updatedAt: new Date() })
            .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID));
        } else if (kind === 'employees') {
          const [{ cnt }] = await db
            .select({ cnt: sql<number>`count(*)::int` })
            .from(employees)
            .where(eq(employees.workspaceId, WORKSPACE_ID));
          count = cnt || 0;
          await db
            .update(workspaceMeta)
            .set({ employeeCount: count, updatedByUid: uid, updatedAt: new Date() })
            .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID));
        } else if (kind === 'equipment') {
          const [{ cnt }] = await db
            .select({ cnt: sql<number>`count(*)::int` })
            .from(equipment)
            .where(eq(equipment.workspaceId, WORKSPACE_ID));
          count = cnt || 0;
          await db
            .update(workspaceMeta)
            .set({ equipCount: count, updatedByUid: uid, updatedAt: new Date() })
            .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID));
        }
        datasetReplaceLocks.delete(kind);
        res.json({ ok: true, count });
        return;
      }

      res.json({ ok: true, inserted: rawItems.length });
    } catch (error) {
      datasetReplaceLocks.delete(kind);
      handleDbError(res, `replace_dataset_${kind}`, error);
    }
  });

  // GR Transactions
  app.get('/api/tx/gr', requireAuth, requireAuthorized, async (_req: AuthRequest, res: Response) => {
    try {
      const rows = await db
        .select({ payload: grTransactions.payload })
        .from(grTransactions)
        .where(eq(grTransactions.workspaceId, WORKSPACE_ID))
        .orderBy(desc(grTransactions.createdEpoch), desc(grTransactions.txDate));
      res.json({ items: rows.map((r) => r.payload) });
    } catch (error) {
      handleDbError(res, 'get_gr', error);
    }
  });

  app.post('/api/tx/gr', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const norm = normalizeGrRow(asPlainObject(body.tx));
      if (!norm.payload.itemNumber.trim() || !(norm.payload.qty > 0)) {
        res.status(400).json({ error: 'Item Number wajib diisi dan Qty GR harus lebih dari 0.' });
        return;
      }
      const uid = req.user!.uid;
      const isLinkedMirror = norm.id.startsWith('LINK-');

      const result = await db.transaction(async (tx) => {
        const [existing] = await tx
          .select({ id: grTransactions.id, status: grTransactions.status })
          .from(grTransactions)
          .where(and(eq(grTransactions.workspaceId, WORKSPACE_ID), eq(grTransactions.id, norm.id)))
          .limit(1);

        if (existing) {
          if (existing.status === 'VOID') {
            return { conflict: 'Transaksi GR berstatus VOID sudah terkunci dan tidak dapat ditimpa atau diaktifkan kembali.' };
          }
          if (!isLinkedMirror) {
            return { conflict: `ID transaksi GR (${norm.id}) sudah tercatat di server. Gunakan Edit atau muat ulang data.` };
          }
        }

        await tx
          .insert(grTransactions)
          .values({
            id: norm.id,
            workspaceId: WORKSPACE_ID,
            txDate: norm.txDate,
            status: norm.status,
            createdEpoch: norm.createdEpoch,
            payload: norm.payload,
            createdByUid: uid,
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .onConflictDoUpdate({
            target: grTransactions.id,
            set: {
              txDate: norm.txDate,
              status: norm.status,
              createdEpoch: norm.createdEpoch,
              payload: norm.payload,
              updatedByUid: uid,
              updatedAt: new Date(),
            },
          });

        await applyModulesSyncTx(tx, body.modulesSync, uid);
        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'gr',
            { ...asPlainObject(body.moduleMeta), docId: norm.id, action: 'CREATE' },
            uid
          );
        }
        return { conflict: null };
      });

      if (result.conflict) {
        res.status(409).json({ error: result.conflict });
        return;
      }
      res.json({ ok: true, id: norm.id });
    } catch (error) {
      handleDbError(res, 'create_gr', error);
    }
  });

  app.post('/api/tx/gr/batch', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const rawRows = Array.isArray(body.rows) ? body.rows : [];
      const uid = req.user!.uid;
      const now = new Date();
      const mapped = rawRows
        .map((r, i) => {
          const obj = asPlainObject(r);
          const norm = normalizeGrRow(obj, obj.id ? String(obj.id) : `GR_${Date.now()}_${i}`);
          if (!norm.payload.itemNumber.trim()) return null;
          if (norm.status !== 'VOID' && !(norm.payload.qty > 0)) return null;
          return {
            id: norm.id,
            workspaceId: WORKSPACE_ID,
            txDate: norm.txDate,
            status: norm.status,
            createdEpoch: norm.createdEpoch,
            payload: norm.payload,
            createdByUid: uid,
            updatedByUid: uid,
            updatedAt: now,
          };
        })
        .filter((x): x is NonNullable<typeof x> => x !== null);

      await db.transaction(async (tx) => {
        await batchInsertRows(mapped, 500, (slice) =>
          tx
            .insert(grTransactions)
            .values(slice)
            .onConflictDoUpdate({
              target: grTransactions.id,
              set: {
                txDate: sql`excluded.tx_date`,
                status: sql`excluded.status`,
                createdEpoch: sql`excluded.created_epoch`,
                payload: sql`excluded.payload`,
                updatedByUid: sql`excluded.updated_by_uid`,
                updatedAt: sql`excluded.updated_at`,
              },
              setWhere: sql`${grTransactions.status} <> 'VOID'`,
            })
        );
        await applyModulesSyncTx(tx, body.modulesSync, uid);
        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'gr',
            { ...asPlainObject(body.moduleMeta), docId: 'BULK', action: 'BULK_IMPORT' },
            uid
          );
        }
      });

      res.json({ ok: true, count: mapped.length });
    } catch (error) {
      handleDbError(res, 'batch_gr', error);
    }
  });

  app.put('/api/tx/gr/:id', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'GR');
      const body = asPlainObject(req.body);
      const txBody = asPlainObject(body.tx);
      const uid = req.user!.uid;

      if (!isServerOrSupervisorRole(req.operator?.role, req.operator?.username)) {
        const pinCheck = await verifySupervisorPinOnServer(uid, String(body.supervisorPin || ''));
        if (!pinCheck.ok) {
          res.status(pinCheck.status).json({ error: pinCheck.error });
          return;
        }
      }

      const outcome = await db.transaction(async (tx) => {
        const [existing] = await tx
          .select()
          .from(grTransactions)
          .where(and(eq(grTransactions.workspaceId, WORKSPACE_ID), eq(grTransactions.id, safeId)))
          .limit(1);
        if (!existing) return { status: 404 as const, error: 'Transaksi GR tidak ditemukan.' };
        if (existing.status === 'VOID') {
          return { status: 409 as const, error: 'Transaksi GR yang sudah di-VOID tidak dapat diedit.' };
        }

        const existingPayload = asPlainObject(existing.payload);
        const nextSub = String(txBody.subinv ?? existingPayload.subinv ?? 'HUBWH').slice(0, 40);
        const nextTank =
          txBody.tankCode !== undefined
            ? String(txBody.tankCode || '').slice(0, 40) || undefined
            : existingPayload.tankCode
              ? String(existingPayload.tankCode).slice(0, 40)
              : undefined;

        const nextQty = Number(txBody.qty ?? existingPayload.qty);
        if (!Number.isFinite(nextQty) || nextQty <= 0) {
          return { status: 400 as const, error: 'Qty GR harus berupa angka lebih dari 0.' };
        }

        const nextPayload = {
          ...existingPayload,
          date: String(txBody.date ?? existingPayload.date ?? '').slice(0, 20),
          subinv: nextSub,
          ...(nextTank ? { tankCode: nextTank } : {}),
          suratJalan: String(txBody.suratJalan ?? existingPayload.suratJalan ?? '').slice(0, 120),
          qty: nextQty,
          price: Number(txBody.price ?? existingPayload.price) || 0,
          transportasi: String(txBody.transportasi ?? existingPayload.transportasi ?? '').slice(0, 100),
          prosesBy: String(txBody.prosesBy ?? existingPayload.prosesBy ?? '').slice(0, 120),
        };
        if (!nextTank) delete nextPayload.tankCode;

        await tx
          .update(grTransactions)
          .set({
            txDate: nextPayload.date,
            payload: nextPayload,
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .where(and(eq(grTransactions.workspaceId, WORKSPACE_ID), eq(grTransactions.id, safeId)));

        await applyModulesSyncTx(tx, body.modulesSync, uid);
        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'gr',
            { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'EDIT' },
            uid
          );
        }
        return { status: 200 as const };
      });

      if (outcome.status !== 200) {
        res.status(outcome.status).json({ error: outcome.error });
        return;
      }
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'edit_gr', error);
    }
  });

  app.post('/api/tx/gr/:id/void', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'GR');
      const body = asPlainObject(req.body);
      const uid = req.user!.uid;

      const pinCheck = await verifySupervisorPinOnServer(uid, String(body.supervisorPin || ''));
      if (!pinCheck.ok) {
        res.status(pinCheck.status).json({ error: pinCheck.error });
        return;
      }

      const outcome = await db.transaction(async (tx) => {
        const [existing] = await tx
          .select()
          .from(grTransactions)
          .where(and(eq(grTransactions.workspaceId, WORKSPACE_ID), eq(grTransactions.id, safeId)))
          .limit(1);
        if (!existing) return { status: 404 as const, error: 'Transaksi GR tidak ditemukan.' };
        if (existing.status === 'VOID') {
          return { status: 409 as const, error: 'Transaksi GR ini sudah berstatus VOID.' };
        }

        const nextPayload = { ...asPlainObject(existing.payload), status: 'VOID' };
        await tx
          .update(grTransactions)
          .set({
            status: 'VOID',
            payload: nextPayload,
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .where(and(eq(grTransactions.workspaceId, WORKSPACE_ID), eq(grTransactions.id, safeId)));

        await applyModulesSyncTx(tx, body.modulesSync, uid);
        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'gr',
            { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'VOID' },
            uid
          );
        }
        return { status: 200 as const };
      });

      if (outcome.status !== 200) {
        res.status(outcome.status).json({ error: outcome.error });
        return;
      }
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'void_gr', error);
    }
  });

  // GI Transactions
  app.get('/api/tx/gi', requireAuth, requireAuthorized, async (_req: AuthRequest, res: Response) => {
    try {
      const rows = await db
        .select({ payload: giTransactions.payload })
        .from(giTransactions)
        .where(eq(giTransactions.workspaceId, WORKSPACE_ID))
        .orderBy(desc(giTransactions.createdEpoch), desc(giTransactions.txDate));
      res.json({ items: rows.map((r) => r.payload) });
    } catch (error) {
      handleDbError(res, 'get_gi', error);
    }
  });

  app.post('/api/tx/gi', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const norm = normalizeGiRow(asPlainObject(body.tx));
      if (!norm.payload.itemNumber.trim() || !(norm.payload.qty > 0)) {
        res.status(400).json({ error: 'Item Number wajib diisi dan Qty GI harus lebih dari 0.' });
        return;
      }
      const uid = req.user!.uid;
      const isLinkedMirror = norm.id.startsWith('LINK-');

      const result = await db.transaction(async (tx) => {
        const [existing] = await tx
          .select({ id: giTransactions.id, status: giTransactions.status })
          .from(giTransactions)
          .where(and(eq(giTransactions.workspaceId, WORKSPACE_ID), eq(giTransactions.id, norm.id)))
          .limit(1);

        if (existing) {
          if (existing.status === 'VOID') {
            return { conflict: 'Transaksi GI berstatus VOID sudah terkunci dan tidak dapat ditimpa atau diaktifkan kembali.' };
          }
          if (!isLinkedMirror) {
            return { conflict: `ID transaksi GI (${norm.id}) sudah tercatat di server. Gunakan Edit atau muat ulang data.` };
          }
        }

        await tx
          .insert(giTransactions)
          .values({
            id: norm.id,
            workspaceId: WORKSPACE_ID,
            txDate: norm.txDate,
            status: norm.status,
            createdEpoch: norm.createdEpoch,
            payload: norm.payload,
            createdByUid: uid,
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .onConflictDoUpdate({
            target: giTransactions.id,
            set: {
              txDate: norm.txDate,
              status: norm.status,
              createdEpoch: norm.createdEpoch,
              payload: norm.payload,
              updatedByUid: uid,
              updatedAt: new Date(),
            },
          });

        await applyModulesSyncTx(tx, body.modulesSync, uid);
        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'gi',
            { ...asPlainObject(body.moduleMeta), docId: norm.id, action: 'CREATE' },
            uid
          );
        }
        return { conflict: null };
      });

      if (result.conflict) {
        res.status(409).json({ error: result.conflict });
        return;
      }
      res.json({ ok: true, id: norm.id });
    } catch (error) {
      handleDbError(res, 'create_gi', error);
    }
  });

  app.post('/api/tx/gi/batch', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const rawRows = Array.isArray(body.rows) ? body.rows : [];
      const uid = req.user!.uid;
      const now = new Date();
      const mapped = rawRows
        .map((r, i) => {
          const obj = asPlainObject(r);
          const norm = normalizeGiRow(obj, obj.id ? String(obj.id) : `GI_${Date.now()}_${i}`);
          if (!norm.payload.itemNumber.trim()) return null;
          if (norm.status !== 'VOID' && !(norm.payload.qty > 0)) return null;
          return {
            id: norm.id,
            workspaceId: WORKSPACE_ID,
            txDate: norm.txDate,
            status: norm.status,
            createdEpoch: norm.createdEpoch,
            payload: norm.payload,
            createdByUid: uid,
            updatedByUid: uid,
            updatedAt: now,
          };
        })
        .filter((x): x is NonNullable<typeof x> => x !== null);

      await db.transaction(async (tx) => {
        await batchInsertRows(mapped, 500, (slice) =>
          tx
            .insert(giTransactions)
            .values(slice)
            .onConflictDoUpdate({
              target: giTransactions.id,
              set: {
                txDate: sql`excluded.tx_date`,
                status: sql`excluded.status`,
                createdEpoch: sql`excluded.created_epoch`,
                payload: sql`excluded.payload`,
                updatedByUid: sql`excluded.updated_by_uid`,
                updatedAt: sql`excluded.updated_at`,
              },
              setWhere: sql`${giTransactions.status} <> 'VOID'`,
            })
        );
        await applyModulesSyncTx(tx, body.modulesSync, uid);
        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'gi',
            { ...asPlainObject(body.moduleMeta), docId: 'BULK', action: 'BULK_IMPORT' },
            uid
          );
        }
      });

      res.json({ ok: true, count: mapped.length });
    } catch (error) {
      handleDbError(res, 'batch_gi', error);
    }
  });

  app.put('/api/tx/gi/:id', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'GI');
      const body = asPlainObject(req.body);
      const txBody = asPlainObject(body.tx);
      const uid = req.user!.uid;

      if (!isServerOrSupervisorRole(req.operator?.role, req.operator?.username)) {
        const pinCheck = await verifySupervisorPinOnServer(uid, String(body.supervisorPin || ''));
        if (!pinCheck.ok) {
          res.status(pinCheck.status).json({ error: pinCheck.error });
          return;
        }
      }

      const outcome = await db.transaction(async (tx) => {
        const [existing] = await tx
          .select()
          .from(giTransactions)
          .where(and(eq(giTransactions.workspaceId, WORKSPACE_ID), eq(giTransactions.id, safeId)))
          .limit(1);
        if (!existing) return { status: 404 as const, error: 'Transaksi GI tidak ditemukan.' };
        if (existing.status === 'VOID') {
          return { status: 409 as const, error: 'Transaksi GI yang sudah di-VOID tidak dapat diedit.' };
        }

        const existingPayload = asPlainObject(existing.payload);
        const nextSub = String(txBody.subinv ?? existingPayload.subinv ?? 'HUBWH').slice(0, 40);
        const nextTank =
          txBody.tankCode !== undefined
            ? String(txBody.tankCode || '').slice(0, 40) || undefined
            : existingPayload.tankCode
              ? String(existingPayload.tankCode).slice(0, 40)
              : undefined;

        const nextQty = Number(txBody.qty ?? existingPayload.qty);
        if (!Number.isFinite(nextQty) || nextQty <= 0) {
          return { status: 400 as const, error: 'Qty GI harus berupa angka lebih dari 0.' };
        }

        const nextPayload = {
          ...existingPayload,
          date: String(txBody.date ?? existingPayload.date ?? '').slice(0, 20),
          month: String(txBody.month ?? existingPayload.month ?? '').slice(0, 20),
          subinv: nextSub,
          ...(nextTank ? { tankCode: nextTank } : {}),
          docNumber: String(txBody.docNumber ?? existingPayload.docNumber ?? '').slice(0, 100),
          qty: nextQty,
          equipNumber: String(txBody.equipNumber ?? existingPayload.equipNumber ?? '').slice(0, 80),
          prosesBy: String(txBody.prosesBy ?? existingPayload.prosesBy ?? '').slice(0, 120),
        };
        if (!nextTank) delete nextPayload.tankCode;

        await tx
          .update(giTransactions)
          .set({
            txDate: nextPayload.date,
            payload: nextPayload,
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .where(and(eq(giTransactions.workspaceId, WORKSPACE_ID), eq(giTransactions.id, safeId)));

        await applyModulesSyncTx(tx, body.modulesSync, uid);
        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'gi',
            { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'EDIT' },
            uid
          );
        }
        return { status: 200 as const };
      });

      if (outcome.status !== 200) {
        res.status(outcome.status).json({ error: outcome.error });
        return;
      }
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'edit_gi', error);
    }
  });

  app.post('/api/tx/gi/:id/void', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'GI');
      const body = asPlainObject(req.body);
      const uid = req.user!.uid;

      const pinCheck = await verifySupervisorPinOnServer(uid, String(body.supervisorPin || ''));
      if (!pinCheck.ok) {
        res.status(pinCheck.status).json({ error: pinCheck.error });
        return;
      }

      const outcome = await db.transaction(async (tx) => {
        const [existing] = await tx
          .select()
          .from(giTransactions)
          .where(and(eq(giTransactions.workspaceId, WORKSPACE_ID), eq(giTransactions.id, safeId)))
          .limit(1);
        if (!existing) return { status: 404 as const, error: 'Transaksi GI tidak ditemukan.' };
        if (existing.status === 'VOID') {
          return { status: 409 as const, error: 'Transaksi GI ini sudah berstatus VOID.' };
        }

        const nextPayload = { ...asPlainObject(existing.payload), status: 'VOID' };
        await tx
          .update(giTransactions)
          .set({
            status: 'VOID',
            payload: nextPayload,
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .where(and(eq(giTransactions.workspaceId, WORKSPACE_ID), eq(giTransactions.id, safeId)));

        await applyModulesSyncTx(tx, body.modulesSync, uid);
        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'gi',
            { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'VOID' },
            uid
          );
        }
        return { status: 200 as const };
      });

      if (outcome.status !== 200) {
        res.status(outcome.status).json({ error: outcome.error });
        return;
      }
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'void_gi', error);
    }
  });

  // Tanda Terima
  app.get('/api/tx/ttb', requireAuth, requireAuthorized, async (_req: AuthRequest, res: Response) => {
    try {
      const rows = await db
        .select({ payload: tandaTerima.payload })
        .from(tandaTerima)
        .where(eq(tandaTerima.workspaceId, WORKSPACE_ID))
        .orderBy(desc(tandaTerima.id), desc(tandaTerima.txDate));
      res.json({ items: rows.map((r) => r.payload) });
    } catch (error) {
      handleDbError(res, 'get_ttb', error);
    }
  });

  app.post('/api/tx/ttb', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const norm = normalizeTtbRow(asPlainObject(body.rec));
      if (!norm.docNumber.trim() || norm.payload.items.length === 0) {
        res.status(400).json({ error: 'Nomor dokumen Tanda Terima dan minimal 1 item wajib diisi.' });
        return;
      }
      const uid = req.user!.uid;

      const conflict = await db.transaction(async (tx) => {
        const [existing] = await tx
          .select({ status: tandaTerima.status })
          .from(tandaTerima)
          .where(and(eq(tandaTerima.workspaceId, WORKSPACE_ID), eq(tandaTerima.id, norm.id)))
          .limit(1);
        if (existing) {
          if (existing.status === 'VOID') {
            return 'Dokumen Tanda Terima berstatus VOID sudah terkunci.';
          }
          return `ID dokumen Tanda Terima (${norm.id}) sudah tercatat di server.`;
        }
        const [dupDoc] = await tx
          .select({ id: tandaTerima.id })
          .from(tandaTerima)
          .where(
            and(
              eq(tandaTerima.workspaceId, WORKSPACE_ID),
              eq(tandaTerima.docNumber, norm.docNumber),
              eq(tandaTerima.status, 'ACTIVE')
            )
          )
          .limit(1);
        if (dupDoc) {
          return `Nomor dokumen Tanda Terima (${norm.docNumber}) sudah digunakan. Muat ulang data untuk nomor urut terbaru.`;
        }
        await tx.insert(tandaTerima).values({
          id: norm.id,
          workspaceId: WORKSPACE_ID,
          docNumber: norm.docNumber,
          txDate: norm.txDate,
          status: norm.status,
          payload: norm.payload,
          createdByUid: uid,
          updatedByUid: uid,
          updatedAt: new Date(),
        });
        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'ttb',
            { ...asPlainObject(body.moduleMeta), docId: norm.id, action: 'CREATE' },
            uid
          );
        }
        return null;
      });

      if (conflict) {
        res.status(409).json({ error: conflict });
        return;
      }
      res.json({ ok: true, id: norm.id });
    } catch (error) {
      handleDbError(res, 'create_ttb', error);
    }
  });

  app.post('/api/tx/ttb/batch', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const rawRows = Array.isArray(body.rows) ? body.rows : [];
      const uid = req.user!.uid;
      const now = new Date();
      const mapped = rawRows.map((r, i) => {
        const obj = asPlainObject(r);
        const norm = normalizeTtbRow(obj, obj.id ? String(obj.id) : `TTB_${Date.now()}_${i}`);
        return {
          id: norm.id,
          workspaceId: WORKSPACE_ID,
          docNumber: norm.docNumber,
          txDate: norm.txDate,
          status: norm.status,
          payload: norm.payload,
          createdByUid: uid,
          updatedByUid: uid,
          updatedAt: now,
        };
      });
      await db.transaction(async (tx) => {
        await batchInsertRows(mapped, 300, (slice) =>
          tx
            .insert(tandaTerima)
            .values(slice)
            .onConflictDoUpdate({
              target: tandaTerima.id,
              set: {
                docNumber: sql`excluded.doc_number`,
                txDate: sql`excluded.tx_date`,
                status: sql`excluded.status`,
                payload: sql`excluded.payload`,
                updatedByUid: sql`excluded.updated_by_uid`,
                updatedAt: sql`excluded.updated_at`,
              },
              setWhere: sql`${tandaTerima.status} <> 'VOID'`,
            })
        );
      });
      res.json({ ok: true, count: mapped.length });
    } catch (error) {
      handleDbError(res, 'batch_ttb', error);
    }
  });

  app.put('/api/tx/ttb/:id/gi-msr', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'TTB');
      const body = asPlainObject(req.body);
      const giDocNumber = String(body.giDoc || '').trim().slice(0, 100);
      const msrDocNumber = String(body.msrDoc || '').trim().slice(0, 100);
      const isClosed = Boolean(giDocNumber && msrDocNumber);
      const uid = req.user!.uid;

      const outcome = await db.transaction(async (tx) => {
        const [existing] = await tx
          .select()
          .from(tandaTerima)
          .where(and(eq(tandaTerima.workspaceId, WORKSPACE_ID), eq(tandaTerima.id, safeId)))
          .limit(1);
        if (!existing) return { status: 404 as const, error: 'Dokumen Tanda Terima tidak ditemukan.' };
        if (existing.status === 'VOID') {
          return { status: 409 as const, error: 'Dokumen Tanda Terima yang sudah di-VOID tidak dapat diubah.' };
        }

        const nextPayload = {
          ...asPlainObject(existing.payload),
          giDocNumber,
          msrDocNumber,
          statusTt: isClosed ? 'CLOSED' : 'OPEN',
        };

        await tx
          .update(tandaTerima)
          .set({ payload: nextPayload, updatedByUid: uid, updatedAt: new Date() })
          .where(and(eq(tandaTerima.workspaceId, WORKSPACE_ID), eq(tandaTerima.id, safeId)));

        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'ttb',
            { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'UPDATE_GI_MSR' },
            uid
          );
        }
        return { status: 200 as const };
      });

      if (outcome.status !== 200) {
        res.status(outcome.status).json({ error: outcome.error });
        return;
      }
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'update_ttb_gi_msr', error);
    }
  });

  app.post('/api/tx/ttb/:id/void', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'TTB');
      const body = asPlainObject(req.body);
      const uid = req.user!.uid;

      const pinCheck = await verifySupervisorPinOnServer(uid, String(body.supervisorPin || ''));
      if (!pinCheck.ok) {
        res.status(pinCheck.status).json({ error: pinCheck.error });
        return;
      }

      const outcome = await db.transaction(async (tx) => {
        const [existing] = await tx
          .select()
          .from(tandaTerima)
          .where(and(eq(tandaTerima.workspaceId, WORKSPACE_ID), eq(tandaTerima.id, safeId)))
          .limit(1);
        if (!existing) return { status: 404 as const, error: 'Dokumen Tanda Terima tidak ditemukan.' };
        if (existing.status === 'VOID') {
          return { status: 409 as const, error: 'Dokumen Tanda Terima ini sudah berstatus VOID.' };
        }

        const nextPayload = { ...asPlainObject(existing.payload), status: 'VOID' };
        await tx
          .update(tandaTerima)
          .set({
            status: 'VOID',
            payload: nextPayload,
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .where(and(eq(tandaTerima.workspaceId, WORKSPACE_ID), eq(tandaTerima.id, safeId)));

        if (body.moduleMeta) {
          await applyModuleUpdateTx(
            tx,
            'ttb',
            { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'VOID' },
            uid
          );
        }
        return { status: 200 as const };
      });

      if (outcome.status !== 200) {
        res.status(outcome.status).json({ error: outcome.error });
        return;
      }
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'void_ttb', error);
    }
  });

  // Audit logs (append-only; actor strictly bound server-side)
  app.get('/api/audit-logs', requireAuth, requireAuthorized, async (_req: AuthRequest, res: Response) => {
    try {
      const rows = await db
        .select({
          timestamp: auditLogs.timestamp,
          action: auditLogs.action,
          reference: auditLogs.reference,
          actor: auditLogs.actor,
          details: auditLogs.details,
        })
        .from(auditLogs)
        .where(eq(auditLogs.workspaceId, WORKSPACE_ID))
        .orderBy(desc(auditLogs.timestamp), desc(auditLogs.id));
      res.json({ items: rows });
    } catch (error) {
      handleDbError(res, 'get_audit_logs', error);
    }
  });

  app.post('/api/audit-logs', requireAuth, requireAuthorized, requireOperator, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const entry = asPlainObject(req.body.entry ?? req.body);
      await db.insert(auditLogs).values({
        workspaceId: WORKSPACE_ID,
        timestamp: String(entry.timestamp || '').slice(0, 40),
        action: String(entry.action || '').slice(0, 60),
        reference: String(entry.reference || '').slice(0, 160),
        actor: buildVerifiedActorLabel(req),
        details: String(entry.details || '').slice(0, 500),
        createdByUid: req.user!.uid,
      });
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'create_audit_log', error);
    }
  });

  app.post('/api/audit-logs/batch', requireAuth, requireAuthorized, requireNonViewer, async (req: OperatorAuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const rawRows: unknown[] = Array.isArray(body.rows) ? body.rows : [];
      if (rawRows.length > 1000) {
        res.status(400).json({ error: 'Batch audit log maksimal 1.000 baris per permintaan.' });
        return;
      }
      const uid = req.user!.uid;
      const verifiedActor = buildVerifiedActorLabel(req);
      const mapped = rawRows.map((r: unknown) => {
        const e = asPlainObject(r);
        return {
          workspaceId: WORKSPACE_ID,
          timestamp: String(e.timestamp || '').slice(0, 40),
          action: String(e.action || '').slice(0, 60),
          reference: String(e.reference || '').slice(0, 160),
          actor: verifiedActor,
          details: String(e.details || '').slice(0, 500),
          createdByUid: uid,
        };
      });
      await db.transaction(async (tx) => {
        await batchInsertRows(mapped, 500, (slice) => tx.insert(auditLogs).values(slice));
      });
      res.json({ ok: true, count: mapped.length });
    } catch (error) {
      handleDbError(res, 'batch_audit_logs', error);
    }
  });

  // Reset all business data (keeps users, allowlist, operators, staff, signatories, photo, PIN, audit logs)
  app.post('/api/workspace/reset', requireAuth, requireAuthorized, requireAdmin, requireOperator, async (req: OperatorAuthRequest, res: Response) => {
    try {
      if (!isStrictServerAdminRole(req.operator?.role, req.operator?.username)) {
        res.status(403).json({ error: 'Hanya akun adminserver yang dapat mengosongkan database.' });
        return;
      }
      const body = asPlainObject(req.body);
      const uid = req.user!.uid;
      const pinCheck = await verifySupervisorPinOnServer(uid, String(body.supervisorPin || ''));
      if (!pinCheck.ok) {
        res.status(pinCheck.status).json({ error: pinCheck.error });
        return;
      }

      const today = String(body.today || new Date().toISOString().slice(0, 10)).slice(0, 20);
      const actorName = buildVerifiedActorLabel(req);
      const epoch = Date.now();
      const nowStr = String(body.at || new Date().toISOString().replace('T', ' ').slice(0, 19) + ' WIT').slice(0, 40);

      await db.transaction(async (tx) => {
        const [existingMeta] = await tx
          .select({
            supervisorPin: workspaceMeta.supervisorPin,
            crewPhoto: workspaceMeta.crewPhoto,
            signatories: workspaceMeta.signatories,
            warehouseStaff: workspaceMeta.warehouseStaff,
          })
          .from(workspaceMeta)
          .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
          .limit(1);

        await tx.delete(masterParts).where(eq(masterParts.workspaceId, WORKSPACE_ID));
        await tx.delete(prgrItems).where(eq(prgrItems.workspaceId, WORKSPACE_ID));
        await tx.delete(employees).where(eq(employees.workspaceId, WORKSPACE_ID));
        await tx.delete(equipment).where(eq(equipment.workspaceId, WORKSPACE_ID));
        await tx.delete(grTransactions).where(eq(grTransactions.workspaceId, WORKSPACE_ID));
        await tx.delete(giTransactions).where(eq(giTransactions.workspaceId, WORKSPACE_ID));
        await tx.delete(tandaTerima).where(eq(tandaTerima.workspaceId, WORKSPACE_ID));
        await tx.delete(workspaceModules).where(eq(workspaceModules.workspaceId, WORKSPACE_ID));

        await tx
          .insert(workspaceMeta)
          .values({
            workspaceId: WORKSPACE_ID,
            sohSyncDate: today,
            prgrSyncDate: today,
            hasStartStock: false,
            sohBaselineEpoch: epoch,
            sohSourceRowCount: 0,
            masterPartCount: 0,
            prgrCount: 0,
            employeeCount: 0,
            equipCount: 0,
            warehouseStaff: existingMeta?.warehouseStaff ?? [],
            signatories: existingMeta?.signatories ?? null,
            crewPhoto: existingMeta?.crewPhoto ?? '',
            supervisorPin: existingMeta?.supervisorPin ?? '',
            moduleUpdates: {
              admin: {
                at: nowStr,
                epoch,
                by: actorName,
                ref: 'RESET_ALL_DATA',
                action: 'RESET',
                docId: 'RESET',
              },
            },
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .onConflictDoUpdate({
            target: workspaceMeta.workspaceId,
            set: {
              sohSyncDate: today,
              prgrSyncDate: today,
              hasStartStock: false,
              sohBaselineEpoch: epoch,
              sohSourceRowCount: 0,
              masterPartCount: 0,
              prgrCount: 0,
              employeeCount: 0,
              equipCount: 0,
              moduleUpdates: {
                admin: {
                  at: nowStr,
                  epoch,
                  by: actorName,
                  ref: 'RESET_ALL_DATA',
                  action: 'RESET',
                  docId: 'RESET',
                },
              },
              updatedByUid: uid,
              updatedAt: new Date(),
            },
          });

        await tx.insert(auditLogs).values({
          workspaceId: WORKSPACE_ID,
          timestamp: nowStr,
          action: 'RESET_BUSINESS_DATA',
          reference: 'ALL_DATA',
          actor: actorName,
          details: 'Reset seluruh data stok, PR-GR, GI, GR, Tanda Terima, Fuel & Lubricant ke 0 (terverifikasi PIN Anti-Hapus).',
          createdByUid: uid,
        });
      });

      res.json({ ok: true, epoch });
    } catch (error) {
      handleDbError(res, 'reset_workspace', error);
    }
  });

  // Admin: authorized emails allowlist
  app.get('/api/admin/authorized-emails', requireAuth, requireAuthorized, requireAdmin, async (_req: AuthRequest, res: Response) => {
    try {
      const rows = await db
        .select({
          email: authorizedEmails.email,
          note: authorizedEmails.note,
          addedByUid: authorizedEmails.addedByUid,
        })
        .from(authorizedEmails)
        .orderBy(asc(authorizedEmails.email));
      res.json({ items: rows });
    } catch (error) {
      handleDbError(res, 'list_authorized_emails', error);
    }
  });

  app.post('/api/admin/authorized-emails', requireAuth, requireAuthorized, requireAdmin, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const email = String(body.email || '').trim().toLowerCase();
      const note = String(body.note || '').slice(0, 120);
      if (!email || !email.includes('@')) {
        res.status(400).json({ error: 'Format email Google tidak valid.' });
        return;
      }
      await db
        .insert(authorizedEmails)
        .values({ email, note, addedByUid: req.user!.uid })
        .onConflictDoUpdate({
          target: authorizedEmails.email,
          set: { note, addedByUid: req.user!.uid },
        });
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'add_authorized_email', error);
    }
  });

  app.delete('/api/admin/authorized-emails/:email', requireAuth, requireAuthorized, requireAdmin, async (req: AuthRequest, res: Response) => {
    try {
      const email = decodeURIComponent(String(req.params.email || '')).trim().toLowerCase();
      if (!email) {
        res.status(400).json({ error: 'Email kosong.' });
        return;
      }
      await db.delete(authorizedEmails).where(eq(authorizedEmails.email, email));
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'remove_authorized_email', error);
    }
  });

  // Admin: registered Google users & admin role toggle
  app.get('/api/admin/users', requireAuth, requireAuthorized, requireAdmin, async (_req: AuthRequest, res: Response) => {
    try {
      const rows = await db
        .select({
          uid: cloudUsers.uid,
          email: cloudUsers.email,
          displayName: cloudUsers.displayName,
          isAdmin: cloudUsers.isAdmin,
        })
        .from(cloudUsers)
        .orderBy(asc(cloudUsers.email));
      res.json({
        items: rows.map((u) => ({
          uid: u.uid,
          email: u.email,
          displayName: u.displayName || undefined,
          isAdmin: u.isAdmin || isBootstrappedEmail(u.email),
        })),
      });
    } catch (error) {
      handleDbError(res, 'list_users', error);
    }
  });

  app.put('/api/admin/users/:uid/admin', requireAuth, requireAuthorized, requireAdmin, async (req: AuthRequest, res: Response) => {
    if (!req.isBootstrappedAdmin) {
      res.status(403).json({ error: 'Hanya Admin Utama yang dapat mengubah status Cloud Admin.' });
      return;
    }
    try {
      const targetUid = String(req.params.uid || '').trim();
      const body = asPlainObject(req.body);
      const makeAdmin = Boolean(body.makeAdmin);
      const targetEmail = String(body.targetEmail || '').trim().toLowerCase();

      if (isBootstrappedEmail(targetEmail) && !makeAdmin) {
        res.status(400).json({ error: 'Admin Utama tidak dapat dicabut akses adminnya.' });
        return;
      }

      await db
        .update(cloudUsers)
        .set({ isAdmin: makeAdmin, updatedAt: new Date() })
        .where(eq(cloudUsers.uid, targetUid));
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'set_user_admin', error);
    }
  });

  // Catch-all for unknown /api routes
  app.use('/api/*', (_req: Request, res: Response) => {
    res.status(404).json({ error: 'Endpoint API tidak ditemukan.' });
  });

  // Frontend serving: Vite middleware in dev, dist/ static + SPA fallback in production
  const isProd = process.env['NODE_ENV'] === 'production';
  if (!isProd) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req: Request, res: Response) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Fatal server startup error:', err);
  process.exit(1);
});
