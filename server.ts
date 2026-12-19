import 'dotenv/config';
import express, { type Request, type Response } from 'express';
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

async function applyModuleUpdate(moduleKey: string, info: Record<string, unknown>, uid: string) {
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

  const [existing] = await db
    .select({ moduleUpdates: workspaceMeta.moduleUpdates })
    .from(workspaceMeta)
    .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
    .limit(1);

  if (!existing) return;
  const merged = {
    ...(asPlainObject(existing.moduleUpdates)),
    [safeKey]: cleanInfo,
  };
  await db
    .update(workspaceMeta)
    .set({
      moduleUpdates: merged,
      updatedByUid: uid,
      updatedAt: new Date(),
    })
    .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID));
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

  // Auth & workspace access resolution
  app.get('/api/auth/access', requireAuth, async (req: AuthRequest, res: Response) => {
    try {
      const access = await resolveAccessForUser(req.user!);
      let workspaceExists = false;
      if (access.authorized) {
        const [meta] = await db
          .select({ workspaceId: workspaceMeta.workspaceId })
          .from(workspaceMeta)
          .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
          .limit(1);
        workspaceExists = Boolean(meta);
      }
      res.json({ ...access, workspaceExists });
    } catch (error) {
      handleDbError(res, 'auth_access', error, 'Gagal memverifikasi akses akun di server.');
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

  app.put('/api/workspace/meta', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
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
          supervisorPin: existing?.supervisorPin ?? '2026',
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

  app.post('/api/workspace/module-update', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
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

  app.put('/api/workspace/media', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const crewPhoto = String(asPlainObject(req.body).crewPhoto || '');
      if (crewPhoto.length > 1_500_000) {
        res.status(400).json({ error: 'Ukuran foto terlalu besar.' });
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

  // Security PIN
  app.get('/api/security/pin', requireAuth, requireAuthorized, async (_req: AuthRequest, res: Response) => {
    try {
      const [row] = await db
        .select({ supervisorPin: workspaceMeta.supervisorPin })
        .from(workspaceMeta)
        .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID))
        .limit(1);
      res.json({ supervisorPin: row?.supervisorPin || '' });
    } catch (error) {
      handleDbError(res, 'get_pin', error);
    }
  });

  app.put('/api/security/pin', requireAuth, requireAuthorized, requireAdmin, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const supervisorPin = String(body.supervisorPin || '').slice(0, 128);
      const users = Array.isArray(body.users) ? body.users : null;
      const moduleMeta = body.moduleMeta ? asPlainObject(body.moduleMeta) : null;
      const uid = req.user!.uid;

      if (!supervisorPin) {
        res.status(400).json({ error: 'PIN supervisor wajib diisi.' });
        return;
      }

      await db.transaction(async (tx) => {
        await tx
          .update(workspaceMeta)
          .set({ supervisorPin, updatedByUid: uid, updatedAt: new Date() })
          .where(eq(workspaceMeta.workspaceId, WORKSPACE_ID));

        if (users && users.length > 0) {
          for (const rawUser of users) {
            const u = asPlainObject(rawUser);
            const uname = sanitizeId(String(u.username || '').toLowerCase(), 'user').slice(0, 64);
            await tx
              .insert(operatorAccounts)
              .values({
                username: uname,
                workspaceId: WORKSPACE_ID,
                name: String(u.name || uname).slice(0, 120),
                role: String(u.role || 'Admin Logistic').slice(0, 64),
                shift: String(u.shift || 'DAY SHIFT').slice(0, 40),
                pin: String(u.pin || '1111').slice(0, 128),
                signatureUrl: String(u.signatureUrl || '').slice(0, 200_000),
                updatedByUid: uid,
                updatedAt: new Date(),
              })
              .onConflictDoUpdate({
                target: operatorAccounts.username,
                set: {
                  workspaceId: WORKSPACE_ID,
                  name: String(u.name || uname).slice(0, 120),
                  role: String(u.role || 'Admin Logistic').slice(0, 64),
                  shift: String(u.shift || 'DAY SHIFT').slice(0, 40),
                  pin: String(u.pin || '1111').slice(0, 128),
                  signatureUrl: String(u.signatureUrl || '').slice(0, 200_000),
                  updatedByUid: uid,
                  updatedAt: new Date(),
                },
              });
          }
        }
      });

      if (moduleMeta) {
        await applyModuleUpdate('admin', { ...moduleMeta, docId: WORKSPACE_ID, action: 'PIN_UPDATE' }, uid);
      }

      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'put_pin', error);
    }
  });

  // Operator accounts
  app.get('/api/operators', requireAuth, requireAuthorized, async (_req: AuthRequest, res: Response) => {
    try {
      const rows = await db
        .select()
        .from(operatorAccounts)
        .where(eq(operatorAccounts.workspaceId, WORKSPACE_ID))
        .orderBy(asc(operatorAccounts.username));
      res.json({
        items: rows.map((v) => ({
          username: v.username,
          name: v.name,
          role: v.role,
          shift: v.shift,
          pin: v.pin,
          signatureUrl: v.signatureUrl || undefined,
        })),
      });
    } catch (error) {
      handleDbError(res, 'get_operators', error);
    }
  });

  app.post('/api/operators', requireAuth, requireAuthorized, requireAdmin, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const u = asPlainObject(body.user);
      const cleanNew = sanitizeId(String(u.username || '').toLowerCase(), 'user').slice(0, 64);
      const cleanOld = body.oldUsername
        ? sanitizeId(String(body.oldUsername).toLowerCase(), 'user').slice(0, 64)
        : null;
      const uid = req.user!.uid;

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
            role: String(u.role || 'Admin Logistic').slice(0, 64),
            shift: String(u.shift || 'DAY SHIFT').slice(0, 40),
            pin: String(u.pin || '1111').slice(0, 128),
            signatureUrl: String(u.signatureUrl || '').slice(0, 200_000),
            updatedByUid: uid,
            updatedAt: new Date(),
          })
          .onConflictDoUpdate({
            target: operatorAccounts.username,
            set: {
              workspaceId: WORKSPACE_ID,
              name: String(u.name || cleanNew).slice(0, 120),
              role: String(u.role || 'Admin Logistic').slice(0, 64),
              shift: String(u.shift || 'DAY SHIFT').slice(0, 40),
              pin: String(u.pin || '1111').slice(0, 128),
              signatureUrl: String(u.signatureUrl || '').slice(0, 200_000),
              updatedByUid: uid,
              updatedAt: new Date(),
            },
          });
      });

      if (body.moduleMeta) {
        await applyModuleUpdate(
          'admin',
          { ...asPlainObject(body.moduleMeta), docId: cleanNew, action: 'OPERATOR_SYNC' },
          uid
        );
      }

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

  app.post('/api/dataset/:kind/replace', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    const kind = String(req.params.kind || '').toLowerCase();
    const body = asPlainObject(req.body);
    const mode = String(body.mode || 'append');
    const rawItems = Array.isArray(body.items) ? body.items : [];
    const uid = req.user!.uid;

    if (!['parts', 'prgr', 'employees', 'equipment'].includes(kind)) {
      res.status(400).json({ error: 'Jenis dataset tidak dikenali.' });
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
        res.json({ ok: true, count });
        return;
      }

      res.json({ ok: true, inserted: rawItems.length });
    } catch (error) {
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

  app.post('/api/tx/gr', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const norm = normalizeGrRow(asPlainObject(body.tx));
      const uid = req.user!.uid;
      await db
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
      if (body.moduleMeta) {
        await applyModuleUpdate(
          'gr',
          { ...asPlainObject(body.moduleMeta), docId: norm.id, action: 'CREATE' },
          uid
        );
      }
      res.json({ ok: true, id: norm.id });
    } catch (error) {
      handleDbError(res, 'create_gr', error);
    }
  });

  app.post('/api/tx/gr/batch', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const rawRows = Array.isArray(body.rows) ? body.rows : [];
      const uid = req.user!.uid;
      const now = new Date();
      const mapped = rawRows.map((r, i) => {
        const obj = asPlainObject(r);
        const norm = normalizeGrRow(obj, obj.id ? String(obj.id) : `GR_${Date.now()}_${i}`);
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
      });
      await batchInsertRows(mapped, 500, (slice) =>
        db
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
          })
      );
      if (body.moduleMeta) {
        await applyModuleUpdate(
          'gr',
          { ...asPlainObject(body.moduleMeta), docId: 'BULK', action: 'BULK_IMPORT' },
          uid
        );
      }
      res.json({ ok: true, count: mapped.length });
    } catch (error) {
      handleDbError(res, 'batch_gr', error);
    }
  });

  app.put('/api/tx/gr/:id', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'GR');
      const body = asPlainObject(req.body);
      const tx = asPlainObject(body.tx);
      const uid = req.user!.uid;

      const [existing] = await db
        .select()
        .from(grTransactions)
        .where(and(eq(grTransactions.workspaceId, WORKSPACE_ID), eq(grTransactions.id, safeId)))
        .limit(1);
      if (!existing) {
        res.status(404).json({ error: 'Transaksi GR tidak ditemukan.' });
        return;
      }

      const nextPayload = {
        ...asPlainObject(existing.payload),
        date: String(tx.date ?? existing.payload.date ?? '').slice(0, 20),
        subinv: String(tx.subinv ?? existing.payload.subinv ?? 'HUBWH').slice(0, 40),
        suratJalan: String(tx.suratJalan ?? existing.payload.suratJalan ?? '').slice(0, 120),
        qty: Math.max(0, Number(tx.qty ?? existing.payload.qty) || 0),
        price: Number(tx.price ?? existing.payload.price) || 0,
        transportasi: String(tx.transportasi ?? existing.payload.transportasi ?? '').slice(0, 100),
        prosesBy: String(tx.prosesBy ?? existing.payload.prosesBy ?? '').slice(0, 120),
      };

      await db
        .update(grTransactions)
        .set({
          txDate: nextPayload.date,
          payload: nextPayload,
          updatedByUid: uid,
          updatedAt: new Date(),
        })
        .where(and(eq(grTransactions.workspaceId, WORKSPACE_ID), eq(grTransactions.id, safeId)));

      if (body.moduleMeta) {
        await applyModuleUpdate(
          'gr',
          { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'EDIT' },
          uid
        );
      }
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'edit_gr', error);
    }
  });

  app.post('/api/tx/gr/:id/void', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'GR');
      const body = asPlainObject(req.body);
      const uid = req.user!.uid;

      const [existing] = await db
        .select()
        .from(grTransactions)
        .where(and(eq(grTransactions.workspaceId, WORKSPACE_ID), eq(grTransactions.id, safeId)))
        .limit(1);
      if (!existing) {
        res.status(404).json({ error: 'Transaksi GR tidak ditemukan.' });
        return;
      }

      const nextPayload = { ...asPlainObject(existing.payload), status: 'VOID' };
      await db
        .update(grTransactions)
        .set({
          status: 'VOID',
          payload: nextPayload,
          updatedByUid: uid,
          updatedAt: new Date(),
        })
        .where(and(eq(grTransactions.workspaceId, WORKSPACE_ID), eq(grTransactions.id, safeId)));

      if (body.moduleMeta) {
        await applyModuleUpdate(
          'gr',
          { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'VOID' },
          uid
        );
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

  app.post('/api/tx/gi', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const norm = normalizeGiRow(asPlainObject(body.tx));
      const uid = req.user!.uid;
      await db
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
      if (body.moduleMeta) {
        await applyModuleUpdate(
          'gi',
          { ...asPlainObject(body.moduleMeta), docId: norm.id, action: 'CREATE' },
          uid
        );
      }
      res.json({ ok: true, id: norm.id });
    } catch (error) {
      handleDbError(res, 'create_gi', error);
    }
  });

  app.post('/api/tx/gi/batch', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const rawRows = Array.isArray(body.rows) ? body.rows : [];
      const uid = req.user!.uid;
      const now = new Date();
      const mapped = rawRows.map((r, i) => {
        const obj = asPlainObject(r);
        const norm = normalizeGiRow(obj, obj.id ? String(obj.id) : `GI_${Date.now()}_${i}`);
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
      });
      await batchInsertRows(mapped, 500, (slice) =>
        db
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
          })
      );
      if (body.moduleMeta) {
        await applyModuleUpdate(
          'gi',
          { ...asPlainObject(body.moduleMeta), docId: 'BULK', action: 'BULK_IMPORT' },
          uid
        );
      }
      res.json({ ok: true, count: mapped.length });
    } catch (error) {
      handleDbError(res, 'batch_gi', error);
    }
  });

  app.put('/api/tx/gi/:id', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'GI');
      const body = asPlainObject(req.body);
      const tx = asPlainObject(body.tx);
      const uid = req.user!.uid;

      const [existing] = await db
        .select()
        .from(giTransactions)
        .where(and(eq(giTransactions.workspaceId, WORKSPACE_ID), eq(giTransactions.id, safeId)))
        .limit(1);
      if (!existing) {
        res.status(404).json({ error: 'Transaksi GI tidak ditemukan.' });
        return;
      }

      const nextPayload = {
        ...asPlainObject(existing.payload),
        date: String(tx.date ?? existing.payload.date ?? '').slice(0, 20),
        month: String(tx.month ?? existing.payload.month ?? '').slice(0, 20),
        subinv: String(tx.subinv ?? existing.payload.subinv ?? 'HUBWH').slice(0, 40),
        docNumber: String(tx.docNumber ?? existing.payload.docNumber ?? '').slice(0, 100),
        qty: Math.max(0, Number(tx.qty ?? existing.payload.qty) || 0),
        equipNumber: String(tx.equipNumber ?? existing.payload.equipNumber ?? '').slice(0, 80),
        prosesBy: String(tx.prosesBy ?? existing.payload.prosesBy ?? '').slice(0, 120),
      };

      await db
        .update(giTransactions)
        .set({
          txDate: nextPayload.date,
          payload: nextPayload,
          updatedByUid: uid,
          updatedAt: new Date(),
        })
        .where(and(eq(giTransactions.workspaceId, WORKSPACE_ID), eq(giTransactions.id, safeId)));

      if (body.moduleMeta) {
        await applyModuleUpdate(
          'gi',
          { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'EDIT' },
          uid
        );
      }
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'edit_gi', error);
    }
  });

  app.post('/api/tx/gi/:id/void', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'GI');
      const body = asPlainObject(req.body);
      const uid = req.user!.uid;

      const [existing] = await db
        .select()
        .from(giTransactions)
        .where(and(eq(giTransactions.workspaceId, WORKSPACE_ID), eq(giTransactions.id, safeId)))
        .limit(1);
      if (!existing) {
        res.status(404).json({ error: 'Transaksi GI tidak ditemukan.' });
        return;
      }

      const nextPayload = { ...asPlainObject(existing.payload), status: 'VOID' };
      await db
        .update(giTransactions)
        .set({
          status: 'VOID',
          payload: nextPayload,
          updatedByUid: uid,
          updatedAt: new Date(),
        })
        .where(and(eq(giTransactions.workspaceId, WORKSPACE_ID), eq(giTransactions.id, safeId)));

      if (body.moduleMeta) {
        await applyModuleUpdate(
          'gi',
          { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'VOID' },
          uid
        );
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

  app.post('/api/tx/ttb', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const norm = normalizeTtbRow(asPlainObject(body.rec));
      const uid = req.user!.uid;
      await db
        .insert(tandaTerima)
        .values({
          id: norm.id,
          workspaceId: WORKSPACE_ID,
          docNumber: norm.docNumber,
          txDate: norm.txDate,
          status: norm.status,
          payload: norm.payload,
          createdByUid: uid,
          updatedByUid: uid,
          updatedAt: new Date(),
        })
        .onConflictDoUpdate({
          target: tandaTerima.id,
          set: {
            docNumber: norm.docNumber,
            txDate: norm.txDate,
            status: norm.status,
            payload: norm.payload,
            updatedByUid: uid,
            updatedAt: new Date(),
          },
        });
      if (body.moduleMeta) {
        await applyModuleUpdate(
          'ttb',
          { ...asPlainObject(body.moduleMeta), docId: norm.id, action: 'CREATE' },
          uid
        );
      }
      res.json({ ok: true, id: norm.id });
    } catch (error) {
      handleDbError(res, 'create_ttb', error);
    }
  });

  app.post('/api/tx/ttb/batch', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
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
      await batchInsertRows(mapped, 300, (slice) =>
        db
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
          })
      );
      res.json({ ok: true, count: mapped.length });
    } catch (error) {
      handleDbError(res, 'batch_ttb', error);
    }
  });

  app.put('/api/tx/ttb/:id/gi-msr', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'TTB');
      const body = asPlainObject(req.body);
      const giDocNumber = String(body.giDoc || '').trim().slice(0, 100);
      const msrDocNumber = String(body.msrDoc || '').trim().slice(0, 100);
      const isClosed = Boolean(giDocNumber && msrDocNumber);
      const uid = req.user!.uid;

      const [existing] = await db
        .select()
        .from(tandaTerima)
        .where(and(eq(tandaTerima.workspaceId, WORKSPACE_ID), eq(tandaTerima.id, safeId)))
        .limit(1);
      if (!existing) {
        res.status(404).json({ error: 'Dokumen Tanda Terima tidak ditemukan.' });
        return;
      }

      const nextPayload = {
        ...asPlainObject(existing.payload),
        giDocNumber,
        msrDocNumber,
        statusTt: isClosed ? 'CLOSED' : 'OPEN',
      };

      await db
        .update(tandaTerima)
        .set({ payload: nextPayload, updatedByUid: uid, updatedAt: new Date() })
        .where(and(eq(tandaTerima.workspaceId, WORKSPACE_ID), eq(tandaTerima.id, safeId)));

      if (body.moduleMeta) {
        await applyModuleUpdate(
          'ttb',
          { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'UPDATE_GI_MSR' },
          uid
        );
      }
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'update_ttb_gi_msr', error);
    }
  });

  app.post('/api/tx/ttb/:id/void', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const safeId = sanitizeId(req.params.id, 'TTB');
      const body = asPlainObject(req.body);
      const uid = req.user!.uid;

      const [existing] = await db
        .select()
        .from(tandaTerima)
        .where(and(eq(tandaTerima.workspaceId, WORKSPACE_ID), eq(tandaTerima.id, safeId)))
        .limit(1);
      if (!existing) {
        res.status(404).json({ error: 'Dokumen Tanda Terima tidak ditemukan.' });
        return;
      }

      const nextPayload = { ...asPlainObject(existing.payload), status: 'VOID' };
      await db
        .update(tandaTerima)
        .set({
          status: 'VOID',
          payload: nextPayload,
          updatedByUid: uid,
          updatedAt: new Date(),
        })
        .where(and(eq(tandaTerima.workspaceId, WORKSPACE_ID), eq(tandaTerima.id, safeId)));

      if (body.moduleMeta) {
        await applyModuleUpdate(
          'ttb',
          { ...asPlainObject(body.moduleMeta), docId: safeId, action: 'VOID' },
          uid
        );
      }
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'void_ttb', error);
    }
  });

  // Audit logs (append-only)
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

  app.post('/api/audit-logs', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const entry = asPlainObject(req.body.entry ?? req.body);
      await db.insert(auditLogs).values({
        workspaceId: WORKSPACE_ID,
        timestamp: String(entry.timestamp || '').slice(0, 40),
        action: String(entry.action || '').slice(0, 60),
        reference: String(entry.reference || '').slice(0, 160),
        actor: String(entry.actor || '').slice(0, 160),
        details: String(entry.details || '').slice(0, 500),
        createdByUid: req.user!.uid,
      });
      res.json({ ok: true });
    } catch (error) {
      handleDbError(res, 'create_audit_log', error);
    }
  });

  app.post('/api/audit-logs/batch', requireAuth, requireAuthorized, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const rawRows: unknown[] = Array.isArray(body.rows) ? body.rows : [];
      const uid = req.user!.uid;
      const mapped = rawRows.map((r: unknown) => {
        const e = asPlainObject(r);
        return {
          workspaceId: WORKSPACE_ID,
          timestamp: String(e.timestamp || '').slice(0, 40),
          action: String(e.action || '').slice(0, 60),
          reference: String(e.reference || '').slice(0, 160),
          actor: String(e.actor || '').slice(0, 160),
          details: String(e.details || '').slice(0, 500),
          createdByUid: uid,
        };
      });
      await batchInsertRows(mapped, 500, (slice) => db.insert(auditLogs).values(slice));
      res.json({ ok: true, count: mapped.length });
    } catch (error) {
      handleDbError(res, 'batch_audit_logs', error);
    }
  });

  // Reset all business data (keeps users, allowlist, operators, staff, signatories, photo, PIN, audit logs)
  app.post('/api/workspace/reset', requireAuth, requireAuthorized, requireAdmin, async (req: AuthRequest, res: Response) => {
    try {
      const body = asPlainObject(req.body);
      const today = String(body.today || new Date().toISOString().slice(0, 10)).slice(0, 20);
      const actorName = String(body.actorName || 'ADMIN').slice(0, 120);
      const epoch = Date.now();
      const nowStr = String(body.at || new Date().toISOString().replace('T', ' ').slice(0, 19) + ' WIT').slice(0, 40);
      const uid = req.user!.uid;

      await db.transaction(async (tx) => {
        await tx.delete(masterParts).where(eq(masterParts.workspaceId, WORKSPACE_ID));
        await tx.delete(prgrItems).where(eq(prgrItems.workspaceId, WORKSPACE_ID));
        await tx.delete(employees).where(eq(employees.workspaceId, WORKSPACE_ID));
        await tx.delete(equipment).where(eq(equipment.workspaceId, WORKSPACE_ID));
        await tx.delete(grTransactions).where(eq(grTransactions.workspaceId, WORKSPACE_ID));
        await tx.delete(giTransactions).where(eq(giTransactions.workspaceId, WORKSPACE_ID));
        await tx.delete(tandaTerima).where(eq(tandaTerima.workspaceId, WORKSPACE_ID));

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
            warehouseStaff: [],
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
