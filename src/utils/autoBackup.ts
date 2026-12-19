import type { AppState } from '../types/warehouse';

export const DEFAULT_SERVER_BACKUP_FOLDER = 'Z:\\02. WAREHOUSE\\BACKUP DATA MONITORING DASHBOARD';
export const UNC_SERVER_BACKUP_FOLDER = '\\\\10.10.105.252\\02. WAREHOUSE\\BACKUP DATA MONITORING DASHBOARD';
export const AUTO_BACKUP_CFG_KEY = 'scm_gag_auto_backup_cfg_v1';

export interface AutoBackupConfig {
  enabled: boolean;
  serverFolderPath: string;
  lanServerUrl: string;
  lastBackupAt?: string;
  lastBackupStatus?: string;
  lastBackupMode?: 'FOLDER' | 'LAN_SERVER' | 'NONE';
}

export const DEFAULT_AUTO_BACKUP_CFG: AutoBackupConfig = {
  enabled: true,
  serverFolderPath: DEFAULT_SERVER_BACKUP_FOLDER,
  lanServerUrl: '',
  lastBackupAt: '',
  lastBackupStatus: 'Belum ada auto-backup',
  lastBackupMode: 'NONE',
};

export function loadAutoBackupConfig(): AutoBackupConfig {
  try {
    const raw = localStorage.getItem(AUTO_BACKUP_CFG_KEY);
    if (raw) {
      return { ...DEFAULT_AUTO_BACKUP_CFG, ...JSON.parse(raw) };
    }
  } catch {
    // Ignore storage error
  }
  return { ...DEFAULT_AUTO_BACKUP_CFG };
}

export function saveAutoBackupConfig(cfg: AutoBackupConfig) {
  try {
    localStorage.setItem(AUTO_BACKUP_CFG_KEY, JSON.stringify(cfg));
  } catch {
    // Ignore storage error
  }
}

// IndexedDB helper for storing FileSystemDirectoryHandle across browser reloads
const IDB_NAME = 'scm_site_gag_fs_handles';
const IDB_STORE = 'handles';
const IDB_DIR_KEY = 'backup_dir_handle';

function openHandleDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB tidak tersedia di browser ini.'));
      return;
    }
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Gagal membuka IndexedDB.'));
  });
}

export async function saveDirectoryHandle(handle: FileSystemDirectoryHandle): Promise<void> {
  const db = await openHandleDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(IDB_STORE, 'readwrite');
    tx.objectStore(IDB_STORE).put(handle, IDB_DIR_KEY);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error || new Error('Gagal menyimpan folder handle.'));
  });
}

export async function loadDirectoryHandle(): Promise<FileSystemDirectoryHandle | null> {
  try {
    const db = await openHandleDb();
    return await new Promise((resolve) => {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const req = tx.objectStore(IDB_STORE).get(IDB_DIR_KEY);
      req.onsuccess = () => resolve((req.result as FileSystemDirectoryHandle) || null);
      req.onerror = () => resolve(null);
    });
  } catch {
    return null;
  }
}

export async function clearDirectoryHandle(): Promise<void> {
  try {
    const db = await openHandleDb();
    await new Promise<void>((resolve) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).delete(IDB_DIR_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    });
  } catch {
    // ignore
  }
}

export function isFolderPickerSupported(): boolean {
  return typeof window !== 'undefined' && 'showDirectoryPicker' in window;
}

export async function pickBackupDirectory(): Promise<{
  handle?: FileSystemDirectoryHandle;
  error?: string;
}> {
  if (!isFolderPickerSupported()) {
    return {
      error:
        'Browser ini belum mendukung pemilihan folder langsung. Gunakan Google Chrome / Microsoft Edge terbaru atau jalankan via Server LAN (Start-SMA-Server.ps1).',
    };
  }
  try {
    const picker = (
      window as unknown as {
        showDirectoryPicker: (opts?: { mode?: 'read' | 'readwrite'; id?: string }) => Promise<FileSystemDirectoryHandle>;
      }
    ).showDirectoryPicker;
    const handle = await picker({ mode: 'readwrite', id: 'sma-gag-backup' });
    await saveDirectoryHandle(handle);
    return { handle };
  } catch (err) {
    const e = err as Error;
    if (e.name === 'AbortError') {
      return { error: 'Pemilihan folder dibatalkan.' };
    }
    if (e.name === 'SecurityError' || String(e.message).toLowerCase().includes('frame')) {
      return {
        error:
          'Akses folder langsung diblokir di dalam iframe preview. Buka aplikasi di Tab Baru atau gunakan script Server LAN (Start-SMA-Server.ps1) agar auto-backup langsung menulis ke Z:\\02. WAREHOUSE\\BACKUP DATA MONITORING DASHBOARD.',
      };
    }
    return { error: e.message || 'Gagal membuka folder backup.' };
  }
}

export async function verifyDirPermission(
  handle: FileSystemDirectoryHandle,
  requestIfNeeded: boolean
): Promise<boolean> {
  const h = handle as unknown as {
    queryPermission?: (opts: { mode: string }) => Promise<string>;
    requestPermission?: (opts: { mode: string }) => Promise<string>;
  };
  if (h.queryPermission) {
    const status = await h.queryPermission({ mode: 'readwrite' });
    if (status === 'granted') return true;
  }
  if (requestIfNeeded && h.requestPermission) {
    const req = await h.requestPermission({ mode: 'readwrite' });
    return req === 'granted';
  }
  return false;
}

export function buildBackupPayload(appState: AppState, crewPhoto: string | null) {
  return {
    exportedAt: new Date().toISOString(),
    app: 'Supply Chain Management - Site GAG',
    site: 'C0013W1',
    syncDate: appState.sohSyncDate,
    crewPhoto,
    state: appState,
  };
}

export async function writeBackupToDirectory(
  handle: FileSystemDirectoryHandle,
  appState: AppState,
  crewPhoto: string | null,
  requestIfNeeded = false
): Promise<{ ok: boolean; files: string[]; error?: string }> {
  try {
    const granted = await verifyDirPermission(handle, requestIfNeeded);
    if (!granted) {
      return {
        ok: false,
        files: [],
        error: 'Izin tulis ke folder backup belum aktif. Klik "Backup ke Folder Sekarang" untuk menyetujui izin.',
      };
    }
    const payload = buildBackupPayload(appState, crewPhoto);
    const jsonText = JSON.stringify(payload, null, 2);
    const todayLocal = new Date().toLocaleDateString('en-CA');
    const dailyFile = `Backup_SCM_Site_GAG_${todayLocal}.json`;
    const latestFile = 'Backup_SCM_Site_GAG_LATEST.json';

    for (const fileName of [latestFile, dailyFile]) {
      const fileHandle = await handle.getFileHandle(fileName, { create: true });
      const writable = await fileHandle.createWritable();
      await writable.write(jsonText);
      await writable.close();
    }

    return { ok: true, files: [latestFile, dailyFile] };
  } catch (err) {
    return { ok: false, files: [], error: (err as Error).message };
  }
}

export async function pushBackupToLanServer(
  lanServerUrl: string,
  backupFolderPath: string,
  appState: AppState,
  crewPhoto: string | null
): Promise<{ ok: boolean; savedPath?: string; error?: string }> {
  const cleanUrl = lanServerUrl.trim().replace(/\/+$/, '');
  const endpoint = cleanUrl ? `${cleanUrl}/api/sync` : '/api/sync';
  try {
    const payload = buildBackupPayload(appState, crewPhoto);
    const res = await fetch(endpoint, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-Backup-Folder': backupFolderPath || DEFAULT_SERVER_BACKUP_FOLDER,
      },
      body: JSON.stringify(payload),
    });
    if (!res.ok) {
      return { ok: false, error: `HTTP ${res.status}` };
    }
    const data = (await res.json().catch(() => ({}))) as { ok?: boolean; backupFiles?: string[] };
    return {
      ok: true,
      savedPath: data.backupFiles?.[0] || backupFolderPath,
    };
  } catch (err) {
    return { ok: false, error: (err as Error).message };
  }
}

export function generateLanServerFiles(backupFolderPath: string) {
  const safeFolder = (backupFolderPath || DEFAULT_SERVER_BACKUP_FOLDER).replace(/\\/g, '\\\\');

  const ps1 = `# Start-SMA-Server.ps1 — PT Samudera Mulia Abadi Site GAG
# Auto-Backup Target: ${backupFolderPath || DEFAULT_SERVER_BACKUP_FOLDER}
$ErrorActionPreference = "Continue"
$env:BACKUP_DIR = "${backupFolderPath || DEFAULT_SERVER_BACKUP_FOLDER}"
Write-Host "==========================================================" -ForegroundColor Yellow
Write-Host "  SUPPLY CHAIN MANAGEMENT - SITE GAG (C0013W1)" -ForegroundColor Cyan
Write-Host "  Auto-Backup Folder: $env:BACKUP_DIR" -ForegroundColor Green
Write-Host "==========================================================" -ForegroundColor Yellow
node server.js
`;

  const nodeJs = `// server.js — Anti-Delete LAN Server & Auto-Backup PT Samudera Mulia Abadi (Site GAG)
const http = require('http');
const fs = require('fs');
const path = require('path');

const PORT = Number(process.env.PORT || 8080);
const DEFAULT_BACKUP_DIR = ${JSON.stringify(backupFolderPath || DEFAULT_SERVER_BACKUP_FOLDER)};
const FALLBACK_DIR = path.join(__dirname, 'BACKUP DATA MONITORING DASHBOARD');

function resolveBackupDir(reqFolderHeader) {
  const candidate = (reqFolderHeader || process.env.BACKUP_DIR || DEFAULT_BACKUP_DIR).trim();
  try {
    if (!fs.existsSync(candidate)) fs.mkdirSync(candidate, { recursive: true });
    fs.accessSync(candidate, fs.constants.W_OK);
    return candidate;
  } catch {
    if (!fs.existsSync(FALLBACK_DIR)) fs.mkdirSync(FALLBACK_DIR, { recursive: true });
    return FALLBACK_DIR;
  }
}

function writeJsonBackup(rawBody, reqFolderHeader) {
  const dir = resolveBackupDir(reqFolderHeader);
  const now = new Date();
  const pad = (n) => String(n).padStart(2, '0');
  const todayDate = now.getFullYear() + '-' + pad(now.getMonth() + 1) + '-' + pad(now.getDate());
  const latestPath = path.join(dir, 'Backup_SCM_Site_GAG_LATEST.json');
  const dailyPath = path.join(dir, 'Backup_SCM_Site_GAG_' + todayDate + '.json');
  fs.writeFileSync(path.join(__dirname, 'db_gag.json'), rawBody, 'utf8');
  fs.writeFileSync(latestPath, rawBody, 'utf8');
  fs.writeFileSync(dailyPath, rawBody, 'utf8');
  return [latestPath, dailyPath];
}

http.createServer((req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, X-Backup-Folder');

  if (req.method === 'OPTIONS') {
    res.writeHead(204);
    return res.end();
  }
  if (req.method === 'DELETE') {
    res.writeHead(403, { 'Content-Type': 'application/json' });
    return res.end(JSON.stringify({ ok: false, error: 'DELETE BLOCKED (ANTI-HAPUS)' }));
  }
  if (req.url === '/api/sync' && req.method === 'POST') {
    let body = '';
    req.on('data', (c) => { body += c; });
    req.on('end', () => {
      try {
        const files = writeJsonBackup(body, req.headers['x-backup-folder']);
        res.writeHead(200, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ ok: true, backupFiles: files, savedAt: new Date().toISOString() }));
      } catch (err) {
        res.writeHead(500, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ ok: false, error: err.message }));
      }
    });
    return;
  }
  if (req.url === '/api/status') {
    const dir = resolveBackupDir(req.headers['x-backup-folder']);
    res.writeHead(200, { 'Content-Type': 'application/json' });
    return res.end(JSON.stringify({ ok: true, backupDir: dir }));
  }
  if (fs.existsSync(path.join(__dirname, 'index.html'))) {
    res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
    return res.end(fs.readFileSync(path.join(__dirname, 'index.html')));
  }
  res.writeHead(200, { 'Content-Type': 'application/json' });
  res.end(JSON.stringify({ ok: true, service: 'SMA GAG Auto-Backup Server', target: '${safeFolder}' }));
}).listen(PORT, '0.0.0.0', () => {
  console.log('Server SCM Site GAG aktif di http://0.0.0.0:' + PORT);
  console.log('Folder Auto-Backup: ' + resolveBackupDir());
});
`;

  return { ps1, nodeJs };
}
