import { initializeApp } from 'firebase/app';
import {
  GoogleAuthProvider,
  getAuth,
  signInWithPopup,
  signOut,
  type User,
} from 'firebase/auth';
import firebaseConfig from '../firebase-applet-config.json';

export const BOOTSTRAPPED_CLOUD_ADMIN_EMAIL = 'muhrisal654@gmail.com';
export const WORKSPACE_ID = 'site_gag';

export const firebaseApp = initializeApp(firebaseConfig);
export const auth = getAuth(firebaseApp);

const googleProvider = new GoogleAuthProvider();
googleProvider.setCustomParameters({ prompt: 'select_account' });

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

export interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  };
}

export function handleFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null
): never {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo:
        auth.currentUser?.providerData?.map((provider) => ({
          providerId: provider.providerId,
          email: provider.email,
        })) || [],
    },
    operationType,
    path,
  };
  console.error('Cloud API Error: ', JSON.stringify(errInfo));
  throw new Error(errInfo.error);
}

export const OPERATOR_TOKEN_KEY = 'SMA_GAG_OP_TOKEN_V4';
let memoryOperatorToken: string | null = null;

function purgeStoredOperatorTokens(): void {
  try {
    if (typeof sessionStorage !== 'undefined') sessionStorage.removeItem(OPERATOR_TOKEN_KEY);
    if (typeof localStorage !== 'undefined') localStorage.removeItem(OPERATOR_TOKEN_KEY);
  } catch {
    // ignore storage access issues
  }
}

export function getOperatorSessionToken(): string | null {
  purgeStoredOperatorTokens();
  return memoryOperatorToken;
}

export function setOperatorSessionToken(token: string | null): void {
  const clean = token ? String(token).trim() : '';
  memoryOperatorToken = clean || null;
  purgeStoredOperatorTokens();
}

export function clearOperatorSessionToken(): void {
  setOperatorSessionToken(null);
}

export async function authFetch(input: string, init?: RequestInit): Promise<Response> {
  if (typeof navigator !== 'undefined' && navigator.onLine === false) {
    throw new Error('Koneksi perangkat sedang OFFLINE. Periksa jaringan internet Anda.');
  }
  await auth.authStateReady();
  const user = auth.currentUser;
  if (!user) {
    throw new Error('Belum login Google Cloud. Silakan klik "Hubungkan Cloud Google" terlebih dahulu.');
  }
  const token = await user.getIdToken();
  const headers = new Headers(init?.headers);
  headers.set('Authorization', `Bearer ${token}`);
  const opToken = getOperatorSessionToken();
  if (opToken && !headers.has('X-Operator-Token')) {
    headers.set('X-Operator-Token', opToken);
  }
  if (init?.body && !headers.has('Content-Type')) {
    headers.set('Content-Type', 'application/json');
  }
  return fetch(input, { ...init, headers });
}

export async function testConnection(): Promise<boolean> {
  try {
    const res = await fetch('/api/health', { cache: 'no-store' });
    return res.ok;
  } catch {
    return false;
  }
}

export function isBootstrappedCloudAdminEmail(email?: string | null): boolean {
  return String(email || '').trim().toLowerCase() === BOOTSTRAPPED_CLOUD_ADMIN_EMAIL;
}

export async function signInWithGooglePopup(): Promise<User> {
  const result = await signInWithPopup(auth, googleProvider);
  return result.user;
}

export async function signOutGoogle(): Promise<void> {
  clearOperatorSessionToken();
  await signOut(auth);
}
