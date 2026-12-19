import type { NextFunction, Request, Response } from 'express';
import type { DecodedIdToken } from 'firebase-admin/auth';
import { eq } from 'drizzle-orm';
import { adminAuth } from '../lib/firebase-admin.ts';
import { db } from '../db/index.ts';
import { authorizedEmails, cloudUsers } from '../db/schema.ts';

export const BOOTSTRAPPED_ADMIN_EMAIL = 'muhrisal654@gmail.com';
export const WORKSPACE_ID = 'site_gag';

export interface AuthRequest extends Request {
  user?: DecodedIdToken;
  isCloudAdmin?: boolean;
  isBootstrappedAdmin?: boolean;
  isAuthorized?: boolean;
}

export function isBootstrappedEmail(email?: string | null): boolean {
  return String(email || '').trim().toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL;
}

export const requireAuth = async (
  req: AuthRequest,
  res: Response,
  next: NextFunction
): Promise<void> => {
  const authHeader = req.headers.authorization;
  if (!authHeader || !authHeader.startsWith('Bearer ')) {
    res.status(401).json({ error: 'Belum login Google Cloud. Silakan login terlebih dahulu.' });
    return;
  }

  const token = authHeader.slice('Bearer '.length).trim();
  if (!token) {
    res.status(401).json({ error: 'Token login kosong.' });
    return;
  }

  try {
    const decoded = await adminAuth.verifyIdToken(token);
    if (!decoded.email_verified) {
      res.status(403).json({ error: 'Email Google belum terverifikasi.' });
      return;
    }
    req.user = decoded;
    next();
  } catch (error) {
    console.error('Error verifying Firebase ID token:', error);
    res.status(401).json({ error: 'Sesi login Google tidak valid atau kadaluarsa.' });
  }
};

export async function resolveAccessForUser(decoded: DecodedIdToken) {
  const uid = decoded.uid;
  const emailLower = String(decoded.email || '').trim().toLowerCase();
  const displayName = String(decoded.name || emailLower).slice(0, 120);
  const bootstrapped = isBootstrappedEmail(emailLower);

  const [existing] = await db
    .select()
    .from(cloudUsers)
    .where(eq(cloudUsers.uid, uid))
    .limit(1);

  const userRow =
    (
      await db
        .insert(cloudUsers)
        .values({
          uid,
          email: emailLower,
          displayName,
          isAdmin: bootstrapped ? true : existing?.isAdmin ?? false,
          updatedAt: new Date(),
        })
        .onConflictDoUpdate({
          target: cloudUsers.uid,
          set: {
            email: emailLower,
            displayName,
            isAdmin: bootstrapped ? true : existing?.isAdmin ?? false,
            updatedAt: new Date(),
          },
        })
        .returning()
    )[0];

  const isCloudAdmin = bootstrapped || Boolean(userRow?.isAdmin);
  if (isCloudAdmin) {
    return {
      authorized: true,
      isCloudAdmin: true,
      isBootstrappedAdmin: bootstrapped,
      email: emailLower,
    };
  }

  const [allow] = await db
    .select()
    .from(authorizedEmails)
    .where(eq(authorizedEmails.email, emailLower))
    .limit(1);

  return {
    authorized: Boolean(allow),
    isCloudAdmin: false,
    isBootstrappedAdmin: false,
    email: emailLower,
  };
}

export const requireAuthorized = async (
  req: AuthRequest,
  res: Response,
  next: NextFunction
): Promise<void> => {
  if (!req.user) {
    res.status(401).json({ error: 'Belum login.' });
    return;
  }
  try {
    const access = await resolveAccessForUser(req.user);
    req.isCloudAdmin = access.isCloudAdmin;
    req.isBootstrappedAdmin = access.isBootstrappedAdmin;
    req.isAuthorized = access.authorized;
    if (!access.authorized) {
      res.status(403).json({
        error: `Email ${access.email} belum terdaftar pada Allowlist Cloud Site GAG.`,
      });
      return;
    }
    next();
  } catch (error) {
    console.error('Authorization check failed:', error);
    res.status(500).json({ error: 'Gagal memverifikasi izin akun di database server.' });
  }
};

export const requireAdmin = (
  req: AuthRequest,
  res: Response,
  next: NextFunction
): void => {
  if (!req.isCloudAdmin) {
    res.status(403).json({ error: 'Aksi ini khusus Cloud Admin.' });
    return;
  }
  next();
};
