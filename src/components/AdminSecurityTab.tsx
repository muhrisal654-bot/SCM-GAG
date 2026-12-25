import React, { useState } from 'react';
import type { AppState, UserAccount, UserRole } from '../types/warehouse';
import type { CloudAuthorizedEmail, CloudRegisteredUser } from '../utils/cloudSync';
import { SMA_LOGO_URL, STORAGE_KEY, USER_ROLE_OPTIONS, isServerAdminAccount } from '../data/defaults';
import { isHashedPin } from '../utils/pinSecurity';
import { clearLargeAppState } from '../utils/largeStorage';
import { FormIntegrityBanner } from './FormIntegrityBanner';
import { SignatureStamp } from './SignatureStamp';

export interface CloudControlProps {
  status: 'DISCONNECTED' | 'CHECKING' | 'CONNECTED' | 'UNAUTHORIZED';
  email: string;
  isCloudAdmin: boolean;
  isBootstrappedAdmin: boolean;
  workspaceExists: boolean | null;
  syncBusy: boolean;
  syncProgress?: string;
  authorizedEmails: CloudAuthorizedEmail[];
  registeredCloudUsers: CloudRegisteredUser[];
  onSignInGoogle: () => void;
  onSignOutGoogle: () => void;
  onPushLocalToCloud: () => void;
  onReloadFromCloud: () => void;
  onAddAuthorizedEmail: (email: string, note: string) => void;
  onRemoveAuthorizedEmail: (email: string) => void;
  onRefreshCloudUsers: () => void;
  onToggleCloudAdmin: (targetUid: string, targetEmail: string, makeAdmin: boolean) => void;
}

interface AdminSecurityTabProps {
  appState: AppState;
  currentUser: UserAccount;
  isOnlineReady: boolean;
  offlineReason?: string;
  isSubmitting?: boolean;
  cloud: CloudControlProps;
  onSaveUserEdit: (idx: number, updated: UserAccount) => Promise<boolean> | boolean | void;
  onAddUser: (newUser: UserAccount) => Promise<boolean> | boolean | void;
  onAddPic: (name: string) => Promise<boolean> | boolean | void;
  onUpdatePic: (idx: number, name: string) => Promise<boolean> | boolean | void;
  onUpdateSignatories?: (sigs: {
    createdBy: string;
    checkedBy: string;
    acknowledgedBy: string;
  }) => Promise<boolean> | boolean | void;
  onOpenChangePin: () => void;
  onBackupJson: () => void;
  onExportExcel?: () => void;
  onRestoreJson: (file: File) => void;
  onResetAllBusinessData: (pinInput: string) => Promise<boolean> | boolean | void;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

export const AdminSecurityTab: React.FC<AdminSecurityTabProps> = ({
  appState,
  currentUser,
  isOnlineReady,
  offlineReason,
  isSubmitting = false,
  cloud,
  onSaveUserEdit,
  onAddUser,
  onAddPic,
  onUpdatePic,
  onUpdateSignatories,
  onOpenChangePin,
  onBackupJson,
  onExportExcel,
  onRestoreJson,
  onResetAllBusinessData,
  showToast,
}) => {
  const canEditAccounts = isServerAdminAccount(currentUser);
  const canWriteCloud = isOnlineReady && !isSubmitting;
  const canManageAdminCloud = canWriteCloud && cloud.isCloudAdmin;
  const [newEmailInput, setNewEmailInput] = useState('');
  const [newEmailNote, setNewEmailNote] = useState('');

  const [userModal, setUserModal] = useState<{ mode: 'ADD' | 'EDIT'; idx?: number } | null>(null);
  const [uUsername, setUUsername] = useState('');
  const [uName, setUName] = useState('');
  const [uRole, setURole] = useState<UserRole>('Admin Logistic');
  const [uShift, setUShift] = useState('DAY SHIFT');
  const [uPin, setUPin] = useState('');
  const [uExistingHasPin, setUExistingHasPin] = useState(false);
  const [uSignatureUrl, setUSignatureUrl] = useState('');

  const [newPicInput, setNewPicInput] = useState('');
  const [editingPicIdx, setEditingPicIdx] = useState<number | null>(null);
  const [editingPicValue, setEditingPicValue] = useState('');

  const hodSupervisorUsers = appState.users.filter((u) => {
    const r = String(u.role || '').toUpperCase();
    return r === 'HEAD OF DEPARTMENT' || r === 'SUPERVISOR' || r === 'FOREMAN';
  });

  const [sigCheckedBy, setSigCheckedBy] = useState(
    appState.signatories?.checkedBy || appState.warehouseStaff[0] || 'THULIE G.'
  );
  const [sigAcknowledgedBy, setSigAcknowledgedBy] = useState(
    appState.signatories?.acknowledgedBy || hodSupervisorUsers[0]?.name || 'NOVI HERYANTO'
  );

  const [auditSearch, setAuditSearch] = useState('');
  const [pendingJsonFile, setPendingJsonFile] = useState<File | null>(null);
  const [jsonInputKey, setJsonInputKey] = useState(0);
  const [resetModalOpen, setResetModalOpen] = useState(false);
  const [resetPinInput, setResetPinInput] = useState('');
  const [lastSavedCred, setLastSavedCred] = useState<{
    username: string;
    name: string;
    pin: string;
  } | null>(null);

  const generateRandomPin = () => {
    const arr = new Uint32Array(1);
    crypto.getRandomValues(arr);
    const pin = String(100000 + (arr[0] % 900000));
    setUPin(pin);
  };

  const openEditUser = (idx: number) => {
    if (!canWriteCloud) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
      return;
    }
    const u = appState.users[idx];
    const rawRole = u.role as string;
    const normalizedRole: UserRole =
      rawRole === 'SUPERVISOR'
        ? 'Supervisor'
        : rawRole === 'SHIFT_ADMIN'
          ? 'Admin Logistic'
          : rawRole === 'Inventory Office'
            ? 'Inventory Officer'
            : u.role;
    setUUsername(u.username);
    setUName(u.name);
    setURole(normalizedRole);
    setUShift(u.shift);
    setUExistingHasPin(Boolean(u.hasPin || isHashedPin(u.pin || '')));
    setUPin('');
    setUSignatureUrl(u.signatureUrl || '');
    setUserModal({ mode: 'EDIT', idx });
  };

  const openAddUserModal = () => {
    if (!canWriteCloud) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
      return;
    }
    setUUsername('');
    setUName('');
    setURole('Admin Logistic');
    setUShift('DAY SHIFT');
    setUExistingHasPin(false);
    setUPin('');
    setUSignatureUrl('');
    setUserModal({ mode: 'ADD' });
  };

  const handleSignatureFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      const maxW = 360;
      const maxH = 140;
      const scale = Math.min(maxW / img.width, maxH / img.height, 1);
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.round(img.width * scale));
      canvas.height = Math.max(1, Math.round(img.height * scale));
      const ctx = canvas.getContext('2d');
      if (ctx) {
        ctx.clearRect(0, 0, canvas.width, canvas.height);
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        const compressed = canvas.toDataURL('image/png');
        if (compressed.length > 135000) {
          setUSignatureUrl(canvas.toDataURL('image/jpeg', 0.75));
        } else {
          setUSignatureUrl(compressed);
        }
      }
      URL.revokeObjectURL(url);
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      showToast('Gagal membaca file tanda tangan.', 'error');
    };
    img.src = url;
    e.target.value = '';
  };

  const handleUserSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!canEditAccounts) {
      showToast('Hanya adminserver yang dapat mengubah Username, PIC, Role, dan PIN!', 'error');
      return;
    }
    if (!canWriteCloud) {
      showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
      return;
    }
    const cleanUsername = uUsername.trim().toLowerCase();
    const typedPin = uPin.trim();
    const isEditWithExisting = userModal?.mode === 'EDIT' && uExistingHasPin;
    if (!cleanUsername || !uName.trim() || (!isEditWithExisting && !typedPin)) {
      showToast('Username, Nama / PIC, dan Password/PIN wajib diisi!', 'error');
      return;
    }
    if (typedPin && typedPin.length < 4) {
      showToast('PIN/Password baru minimal 4 karakter!', 'error');
      return;
    }
    const duplicate = appState.users.some(
      (u, idx) =>
        (userModal?.mode === 'ADD' || idx !== userModal?.idx) &&
        u.username.trim().toLowerCase() === cleanUsername
    );
    if (duplicate) {
      showToast(`Username "${cleanUsername}" sudah digunakan akun lain!`, 'error');
      return;
    }
    const payload: UserAccount = {
      username: cleanUsername,
      name: uName.trim().toUpperCase(),
      role: uRole,
      shift: uShift.trim().toUpperCase(),
      pin: typedPin,
      hasPin: isEditWithExisting || Boolean(typedPin),
      signatureUrl: uSignatureUrl || undefined,
    };
    const ok =
      userModal?.mode === 'EDIT' && userModal.idx !== undefined
        ? await onSaveUserEdit(userModal.idx, payload)
        : await onAddUser(payload);
    if (ok !== false) {
      if (typedPin) {
        setLastSavedCred({
          username: payload.username,
          name: payload.name,
          pin: typedPin,
        });
      }
      setUserModal(null);
    }
  };

  const handleDownloadSquareIcon = (sourceUrl: string, fileName = 'LOGO_SMA_Square_512x512.png') => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => {
      const size = 512;
      const canvas = document.createElement('canvas');
      canvas.width = size;
      canvas.height = size;
      const ctx = canvas.getContext('2d');
      if (!ctx) return;
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, size, size);
      const pad = 28;
      const avail = size - pad * 2;
      const scale = Math.min(avail / img.width, avail / img.height);
      const w = img.width * scale;
      const h = img.height * scale;
      ctx.drawImage(img, (size - w) / 2, (size - h) / 2, w, h);
      const link = document.createElement('a');
      link.download = fileName;
      link.href = canvas.toDataURL('image/png');
      link.click();
      if (sourceUrl.startsWith('blob:')) URL.revokeObjectURL(sourceUrl);
      showToast('Icon persegi 512×512 PNG berhasil diunduh! Siap di-upload ke menu Publish.', 'success');
    };
    img.onerror = () => {
      if (sourceUrl.startsWith('blob:')) URL.revokeObjectURL(sourceUrl);
      showToast('Gagal memuat gambar untuk dikonversi ke ukuran persegi.', 'error');
    };
    img.src = sourceUrl;
  };

  const filteredAudit = appState.auditLogs.filter((a) => {
    const q = auditSearch.trim().toUpperCase();
    if (!q) return true;
    return (
      a.action.toUpperCase().includes(q) ||
      a.reference.toUpperCase().includes(q) ||
      a.actor.toUpperCase().includes(q) ||
      a.details.toUpperCase().includes(q)
    );
  });

  return (
    <div className="space-y-6">
      <FormIntegrityBanner
        moduleTitle="Admin, Keamanan Akses & Server LAN"
        isOnlineReady={isOnlineReady}
        offlineReason={offlineReason}
        lastUpdate={appState.moduleUpdates?.admin}
        totalCount={appState.auditLogs.length}
        countLabel="Total Audit Log"
        onConnectCloud={cloud.onSignInGoogle}
      />

      {/* CLOUD FIREBASE SYNC (HP + PC KANTOR REAL-TIME) */}
      <div className="bg-white border border-emerald-200 rounded-lg p-5 space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <span className="px-2.5 py-0.5 rounded bg-emerald-50 text-emerald-700 text-[10px] font-extrabold uppercase">
                POSTGRESQL CLOUD SQL &bull; MULTI-DEVICE (HP &amp; PC KANTOR)
              </span>
              <span
                className={`px-2.5 py-0.5 rounded text-[10px] font-extrabold uppercase ${
                  cloud.status === 'CONNECTED'
                    ? 'bg-emerald-600/30 text-emerald-700 border border-emerald-600/60'
                    : cloud.status === 'UNAUTHORIZED'
                      ? 'bg-rose-600/30 text-rose-700 border border-rose-600/60'
                      : cloud.status === 'CHECKING'
                        ? 'bg-sky-600/30 text-sky-700 border border-sky-600/60'
                        : 'bg-amber-600/20 text-amber-700 border border-amber-200'
                }`}
              >
                {cloud.status === 'CONNECTED'
                  ? `TERHUBUNG: ${cloud.email}`
                  : cloud.status === 'UNAUTHORIZED'
                    ? `EMAIL BELUM DIIZINKAN: ${cloud.email}`
                    : cloud.status === 'CHECKING'
                      ? 'MEMERIKSA AKSES CLOUD...'
                      : 'BELUM LOGIN GOOGLE (MODE LOKAL)'}
              </span>
            </div>
            <h3 className="text-sm font-extrabold text-slate-900 mt-1.5">
              Sinkronisasi Real-Time PostgreSQL Cloud SQL (HP Android/iPhone &amp; PC Kantor)
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Login Google untuk menyinkronkan SOH, PR-GR, GI, GR, Tanda Terima, Akun &amp; PIC secara otomatis antara HP dan PC kantor, sekaligus tetap menyimpan backup lokal &amp; folder server <code className="text-amber-700">Z:\</code>.
            </p>
          </div>
          <div className="flex flex-wrap gap-2 shrink-0">
            {cloud.status === 'DISCONNECTED' ? (
              <button
                type="button"
                onClick={cloud.onSignInGoogle}
                className="min-h-[40px] px-4 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-xs shadow"
              >
                Login Google untuk Cloud Sync
              </button>
            ) : (
              <>
                {cloud.status === 'CONNECTED' && (
                  <>
                    <button
                      type="button"
                      disabled={
                        cloud.syncBusy ||
                        (cloud.workspaceExists === false
                          ? !cloud.isCloudAdmin
                          : !isOnlineReady || !cloud.isCloudAdmin)
                      }
                      onClick={cloud.onPushLocalToCloud}
                      className="min-h-[40px] px-3.5 rounded-xl bg-[#0b6bcb] hover:bg-[#0959a8] disabled:opacity-45 disabled:cursor-not-allowed text-white font-extrabold text-xs shadow"
                    >
                      {cloud.syncBusy
                        ? cloud.syncProgress || 'Menyinkronkan...'
                        : cloud.workspaceExists === false
                          ? 'Inisialisasi & Upload Data PC ke Cloud'
                          : 'Upload Data Lokal Browser ke Cloud'}
                    </button>
                    <button
                      type="button"
                      disabled={cloud.syncBusy}
                      onClick={cloud.onReloadFromCloud}
                      className="min-h-[40px] px-3.5 rounded-xl bg-sky-700 hover:bg-sky-600 disabled:opacity-50 text-white font-bold text-xs"
                    >
                      Muat Ulang dari Cloud
                    </button>
                  </>
                )}
                <button
                  type="button"
                  onClick={cloud.onSignOutGoogle}
                  className="min-h-[40px] px-3 rounded-xl bg-slate-100 hover:bg-slate-200 border border-slate-300 text-slate-800 font-bold text-xs"
                >
                  Putuskan Google
                </button>
              </>
            )}
          </div>
        </div>

        {cloud.syncBusy && cloud.syncProgress && (
          <div className="bg-sky-50 border border-sky-600/80 rounded-xl p-3 text-xs text-sky-800 font-bold flex items-center gap-2">
            <span className="inline-block w-2.5 h-2.5 rounded-full bg-sky-400 animate-pulse shrink-0" />
            <span>Proses Sinkronisasi Cloud: {cloud.syncProgress} — mohon jangan tutup halaman ini sampai selesai.</span>
          </div>
        )}

        {cloud.status === 'CONNECTED' && cloud.workspaceExists === false && (
          <div className="bg-amber-50 border border-amber-200 rounded-xl p-3 text-xs text-amber-800">
            Database Cloud Site GAG masih kosong. Jika Anda membuka dari <strong>PC Kantor</strong> yang sudah berisi data SOH/PR-GR/transaksi, klik tombol kuning <strong>&ldquo;Inisialisasi &amp; Upload Data PC ke Cloud&rdquo;</strong> di atas agar langsung muncul di HP.
          </div>
        )}

        {cloud.status === 'UNAUTHORIZED' && (
          <div className="bg-rose-50 border border-rose-200 rounded-xl p-3 text-xs text-rose-800">
            Akun Google <strong>{cloud.email}</strong> belum terdaftar pada daftar email yang diizinkan. Silakan login dengan akun utama (<strong>muhrisal654@gmail.com</strong>) atau minta Admin Cloud menambahkan email ini.
          </div>
        )}

        {cloud.status === 'CONNECTED' && cloud.isCloudAdmin && (
          <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <div>
                <div className="text-xs font-extrabold text-slate-900">
                  Pembatasan Akses 3 Lapis (Cara Membatasi Pengguna &amp; Hak Akses)
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5 space-y-0.5">
                  <div>1. <strong className="text-emerald-700">Allowlist Email Google</strong>: Hanya email Google di daftar bawah ini yang bisa login &amp; menyambung ke database Cloud Site GAG.</div>
                  <div>2. <strong className="text-sky-700">Role Cloud Admin</strong>: Khusus Admin Cloud yang bisa mengelola akun, menambah email izin, dan (khusus akun <strong className="text-amber-700">adminserver</strong>) mengubah PIN Anti-Hapus.</div>
                  <div>3. <strong className="text-amber-700">Role Akun &amp; PIN Operator</strong>: Batasi operator hanya di <strong className="text-slate-900">PIC masing-masing</strong>, atau jadikan <strong className="text-slate-900">VIEWER</strong> untuk lihat/cetak saja.</div>
                </div>
              </div>
            </div>

            <form
              onSubmit={(e) => {
                e.preventDefault();
                if (!canManageAdminCloud) {
                  showToast(offlineReason || 'Harus online & login sebagai Cloud Admin.', 'error');
                  return;
                }
                const em = newEmailInput.trim().toLowerCase();
                if (!em || !em.includes('@')) {
                  showToast('Masukkan alamat email Google yang valid.', 'error');
                  return;
                }
                cloud.onAddAuthorizedEmail(em, newEmailNote.trim());
                setNewEmailInput('');
                setNewEmailNote('');
              }}
              className="grid grid-cols-1 sm:grid-cols-12 gap-2"
            >
              <input
                type="email"
                disabled={!canManageAdminCloud}
                value={newEmailInput}
                onChange={(e) => setNewEmailInput(e.target.value)}
                placeholder="email.tim@gmail.com"
                className="sm:col-span-5 min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 font-mono disabled:opacity-50"
              />
              <input
                type="text"
                disabled={!canManageAdminCloud}
                value={newEmailNote}
                onChange={(e) => setNewEmailNote(e.target.value)}
                placeholder="Nama / Jabatan (misal: Rifky - Admin Shift Malam)"
                className="sm:col-span-5 min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 disabled:opacity-50"
              />
              <button
                type="submit"
                disabled={!canManageAdminCloud}
                className="sm:col-span-2 min-h-[38px] px-3 rounded-xl bg-emerald-600 hover:bg-emerald-500 disabled:opacity-45 disabled:cursor-not-allowed text-white font-extrabold text-xs"
              >
                + Izinkan Email
              </button>
            </form>

            {cloud.authorizedEmails.length > 0 && (
              <div className="flex flex-wrap gap-2 pt-1">
                {cloud.authorizedEmails.map((item) => (
                  <div
                    key={item.email}
                    className="flex items-center gap-2 bg-white border border-slate-300 rounded-xl px-3 py-1.5 text-xs"
                  >
                    <span className="font-mono text-emerald-700 font-bold">{item.email}</span>
                    {item.note && <span className="text-slate-500">({item.note})</span>}
                    <button
                      type="button"
                      disabled={!canManageAdminCloud}
                      onClick={() => cloud.onRemoveAuthorizedEmail(item.email)}
                      className="text-rose-700 hover:text-rose-700 font-extrabold ml-1 disabled:opacity-40"
                      title="Hapus akses email ini"
                    >
                      &times;
                    </button>
                  </div>
                ))}
              </div>
            )}

            {cloud.isBootstrappedAdmin && (
              <div className="pt-3 border-t border-slate-200 space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <div className="text-[11px] font-bold text-slate-700">
                    Kelola Cloud Admin (Khusus Admin Utama <span className="text-emerald-700 font-mono">muhrisal654@gmail.com</span>):
                  </div>
                  <button
                    type="button"
                    disabled={!canManageAdminCloud}
                    onClick={cloud.onRefreshCloudUsers}
                    className="px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-[11px] font-bold text-sky-700 disabled:opacity-40"
                  >
                    Muat Daftar User Google
                  </button>
                </div>
                {cloud.registeredCloudUsers.length > 0 && (
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                    {cloud.registeredCloudUsers.map((cu) => (
                      <div
                        key={cu.uid}
                        className="flex items-center justify-between gap-2 bg-white border border-slate-200 rounded-xl px-3 py-2 text-xs"
                      >
                        <div className="min-w-0">
                          <div className="font-mono font-bold text-slate-900 truncate">{cu.email || cu.uid}</div>
                          <div className="text-[10px] text-slate-500 truncate">
                            {cu.displayName || 'Google User'} &bull;{' '}
                            <span className={cu.isAdmin ? 'text-emerald-700 font-bold' : 'text-slate-500'}>
                              {cu.isAdmin ? 'Cloud Admin' : 'Operator Cloud'}
                            </span>
                          </div>
                        </div>
                        {cu.email.toLowerCase() !== 'muhrisal654@gmail.com' && (
                          <button
                            type="button"
                            disabled={!canManageAdminCloud}
                            onClick={() => cloud.onToggleCloudAdmin(cu.uid, cu.email, !cu.isAdmin)}
                            className={`px-2.5 py-1 rounded-lg text-[10px] font-extrabold shrink-0 disabled:opacity-40 ${
                              cu.isAdmin
                                ? 'bg-rose-600/30 hover:bg-rose-600 text-rose-800'
                                : 'bg-sky-600/30 hover:bg-sky-600 text-sky-800'
                            }`}
                          >
                            {cu.isAdmin ? 'Cabut Admin' : 'Jadikan Admin'}
                          </button>
                        )}
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}
          </div>
        )}
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        {/* Manajemen Akun User (Edit Nama/PIC, Role, PIN) */}
        <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-extrabold text-slate-900">
                Manajemen Akun User (Edit Nama / PIC, Role &amp; PIN)
              </h3>
              <p className="text-xs text-slate-500">
                Khusus <strong className="text-amber-700">adminserver</strong> yang dapat mengubah Username, Nama / PIC, Role (Server, Inventory Officer, Expedite Officer, Head Of Department, Supervisor, Foreman, Storeman, Fuelman, Helper Storeman, Admin Logistic), dan PIN login.
              </p>
            </div>
            <div className="flex gap-2">
              {canEditAccounts && (
                <>
                  <button
                    type="button"
                    disabled={!canManageAdminCloud}
                    onClick={openAddUserModal}
                    className="min-h-[38px] px-3 rounded-xl bg-[#0b6bcb] hover:bg-[#0959a8] disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                  >
                    + Akun
                  </button>
                  <button
                    type="button"
                    disabled={!canManageAdminCloud}
                    onClick={onOpenChangePin}
                    className="min-h-[38px] px-3 rounded-xl bg-rose-600 hover:bg-rose-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                  >
                    PIN Anti-Hapus
                  </button>
                </>
              )}
            </div>
          </div>

          <div className="overflow-x-auto border border-slate-200 rounded-xl">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-50 text-slate-700">
                <tr>
                  <th className="py-2.5 px-3">Username</th>
                  <th className="py-2.5 px-3">Nama / PIC</th>
                  <th className="py-2.5 px-3">Role</th>
                  <th className="py-2.5 px-2 text-center">TTD</th>
                  <th className="py-2.5 px-2 text-center">PIN</th>
                  <th className="py-2.5 px-3 text-center">Aksi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {appState.users.map((u, idx) => (
                  <tr key={u.username} className="hover:bg-slate-100">
                    <td className="py-2.5 px-3 font-mono font-bold text-amber-700">{u.username}</td>
                    <td className="py-2.5 px-3 font-bold text-slate-900">{u.name}</td>
                    <td className="py-2.5 px-3">
                      <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-800 font-bold">
                        {u.role}
                      </span>
                    </td>
                    <td className="py-2.5 px-2 text-center">
                      {u.signatureUrl ? (
                        <span className="px-2 py-0.5 rounded bg-emerald-50 text-emerald-700 font-bold text-[10px]">
                          TTD Image
                        </span>
                      ) : (
                        <span className="px-2 py-0.5 rounded bg-sky-50 text-sky-700 font-bold text-[10px]">
                          QR Auto
                        </span>
                      )}
                    </td>
                    <td className="py-2.5 px-2 text-center font-mono text-slate-700">
                      {u.hasPin || isHashedPin(u.pin || '') ? (
                        <span
                          title="Password/PIN tersimpan terenkripsi scrypt di server PostgreSQL."
                          className="inline-flex items-center px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-700 font-sans font-bold text-[10px]"
                        >
                          Tersimpan Aman
                        </span>
                      ) : (
                        <span className="inline-flex items-center px-2 py-0.5 rounded bg-amber-50 border border-amber-200 text-amber-700 font-sans font-bold text-[10px]">
                          Belum Diatur
                        </span>
                      )}
                    </td>
                    <td className="py-2.5 px-3 text-center">
                      {canEditAccounts ? (
                        <button
                          type="button"
                          disabled={!canManageAdminCloud}
                          onClick={() => openEditUser(idx)}
                          className="min-h-[32px] px-2.5 py-1 rounded-lg bg-amber-100 hover:bg-[#0b6bcb] text-amber-700 hover:text-white font-bold text-[11px] disabled:opacity-40 disabled:cursor-not-allowed"
                        >
                          Edit
                        </button>
                      ) : (
                        <span className="text-[11px] text-slate-500">Hanya adminserver</span>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {lastSavedCred && canEditAccounts && (
            <div className="bg-emerald-50 border border-emerald-600/70 rounded-xl p-3 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="space-y-0.5">
                <div className="text-emerald-700 font-extrabold">
                  PIN Baru Tersimpan (Tampil Sementara — Tidak Disimpan Polos di Database)
                </div>
                <div className="text-slate-800 font-mono">
                  Username: <strong className="text-amber-700">{lastSavedCred.username}</strong> &bull; Nama: <strong>{lastSavedCred.name}</strong> &bull; PIN: <strong className="text-slate-800 bg-slate-50 px-2 py-0.5 rounded">{lastSavedCred.pin}</strong>
                </div>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => {
                    const msg = `Akun SCM Site GAG\nUsername: ${lastSavedCred.username}\nNama: ${lastSavedCred.name}\nPIN Login: ${lastSavedCred.pin}`;
                    void navigator.clipboard
                      ?.writeText(msg)
                      .then(() => showToast('Info akun & PIN disalin! Siap ditempel ke WhatsApp/catatan pribadi.', 'success'))
                      .catch(() => showToast('Gagal menyalin otomatis. Catat manual dari layar.', 'error'));
                  }}
                  className="min-h-[34px] px-3 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-[11px]"
                >
                  Salin untuk WA / Catatan
                </button>
                <button
                  type="button"
                  onClick={() => setLastSavedCred(null)}
                  className="min-h-[34px] px-2.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-[11px]"
                >
                  Tutup
                </button>
              </div>
            </div>
          )}
          <p className="text-[11px] text-slate-500">
            Demi keamanan, PIN lama yang sudah <strong className="text-emerald-700">Terenkripsi</strong> tidak dapat ditampilkan ulang. Jika operator lupa PIN, klik <strong>Edit</strong> &rarr; ketik PIN baru atau klik <strong>Acak PIN</strong> &rarr; simpan (tidak perlu tahu PIN lama).
          </p>
        </div>

        {/* Backup Cloud SQL & Arsip Manual / Restore */}
        <div className="space-y-6">
          <div className="bg-white border border-emerald-200 rounded-lg p-5 space-y-4">
            <div className="flex flex-wrap items-start justify-between gap-2">
              <div>
                <span className="px-2.5 py-0.5 rounded bg-emerald-50 text-emerald-700 text-[10px] font-extrabold uppercase">
                  DATABASE CLOUD SQL &bull; BACKUP &amp; RESTORE
                </span>
                <h3 className="text-sm font-extrabold text-slate-900 mt-1">
                  Backup &amp; Arsip Database (.json / .xlsx)
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Semua transaksi GI, GR, Tanda Terima, SOH, dan PO Open otomatis tersimpan langsung di server database{' '}
                  <strong className="text-slate-800">PostgreSQL (Cloud SQL)</strong>. Gunakan tombol di bawah untuk membuat arsip cadangan berkala (disarankan 1× seminggu / closing bulan) ke folder{' '}
                  <code className="text-amber-700">Z:\02. WAREHOUSE\BACKUP DATA MONITORING DASHBOARD</code>.
                </p>
              </div>
              <span
                className={`px-2.5 py-1 rounded-full text-[10px] font-extrabold shrink-0 border ${
                  isOnlineReady
                    ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
                    : 'bg-amber-50 border-amber-200 text-amber-700'
                }`}
              >
                {isOnlineReady ? 'Cloud SQL Live' : 'Offline / Menunggu Koneksi'}
              </span>
            </div>

            <div className="flex flex-wrap gap-2.5">
              <button
                type="button"
                onClick={onBackupJson}
                className="min-h-[42px] px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-xs shadow"
              >
                Download Backup (.json)
              </button>
              {onExportExcel && (
                <button
                  type="button"
                  onClick={onExportExcel}
                  className="min-h-[42px] px-4 py-2 rounded-xl bg-[#0b6bcb] hover:bg-[#0959a8] text-white font-extrabold text-xs shadow"
                >
                  Export Workbook Excel (.xlsx)
                </button>
              )}
              <label className="min-h-[42px] px-4 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 border border-slate-300 text-slate-800 font-bold text-xs cursor-pointer flex items-center">
                <span>{pendingJsonFile ? pendingJsonFile.name : 'Choose File (.json)'}</span>
                <input
                  key={jsonInputKey}
                  type="file"
                  accept=".json,application/json"
                  className="hidden"
                  onChange={(e) => setPendingJsonFile(e.target.files?.[0] || null)}
                />
              </label>
              <button
                type="button"
                disabled={!pendingJsonFile || !canWriteCloud}
                onClick={() => {
                  if (!pendingJsonFile) return;
                  onRestoreJson(pendingJsonFile);
                  setPendingJsonFile(null);
                  setJsonInputKey((k) => k + 1);
                }}
                className="min-h-[42px] px-4 py-2 rounded-xl bg-blue-700 hover:bg-blue-600 disabled:opacity-45 disabled:cursor-not-allowed text-white font-extrabold text-xs shadow"
              >
                {isSubmitting ? 'Memproses...' : !isOnlineReady ? 'Restore Terkunci (Offline)' : 'Proses Restore (.json)'}
              </button>
            </div>
            {canEditAccounts && (
              <div className="pt-3 border-t border-slate-200 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="text-[11px] text-slate-500">
                    Butuh Icon aplikasi ukuran persegi <strong className="text-slate-800">1:1 (512×512)</strong> untuk Publish? (File asli 605×768 ditolak karena tidak persegi)
                  </div>
                  <div className="flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={() => handleDownloadSquareIcon(SMA_LOGO_URL)}
                      className="min-h-[36px] px-3 py-1.5 rounded-xl bg-sky-700 hover:bg-sky-600 text-white font-bold text-xs"
                    >
                      Download Icon SMA 512×512
                    </button>
                    <label className="min-h-[36px] px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 border border-slate-300 text-slate-800 font-bold text-xs cursor-pointer flex items-center">
                      <span>Ubah Gambar Lain jadi 512×512</span>
                      <input
                        type="file"
                        accept="image/*"
                        className="hidden"
                        onChange={(e) => {
                          const file = e.target.files?.[0];
                          if (!file) return;
                          const url = URL.createObjectURL(file);
                          handleDownloadSquareIcon(url, 'Icon_Aplikasi_512x512.png');
                          e.target.value = '';
                        }}
                      />
                    </label>
                  </div>
                </div>
                <div className="pt-2 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3">
                  <div className="text-[11px] text-slate-500">
                    Ingin mengosongkan seluruh stok, PR-GR, GI/GR, &amp; master agar mulai dari 0? (Akun login &amp; PIC tetap aman)
                  </div>
                  <div className="flex flex-wrap gap-2">
                    <button
                      type="button"
                      disabled={!canWriteCloud}
                      onClick={() => {
                        setResetPinInput('');
                        setResetModalOpen(true);
                      }}
                      className="min-h-[38px] px-3.5 py-1.5 rounded-xl bg-rose-50 hover:bg-rose-800 disabled:opacity-45 disabled:cursor-not-allowed border border-rose-200 text-rose-800 font-extrabold text-xs"
                    >
                      Kosongkan Data (Mulai dari 0)
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        void (async () => {
                          await clearLargeAppState();
                          try {
                            localStorage.removeItem('scm_last_chunk_epoch_v1');
                            localStorage.removeItem(STORAGE_KEY);
                          } catch {}
                          showToast('Cache browser berhasil dibersihkan. Halaman akan dimuat ulang...', 'success');
                          setTimeout(() => window.location.reload(), 600);
                        })();
                      }}
                      className="min-h-[38px] px-3.5 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 border border-slate-300 text-slate-800 font-bold text-xs"
                    >
                      Bersihkan Cache Browser
                    </button>
                  </div>
                </div>
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Manajemen Daftar PIC Warehouse */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h3 className="text-sm font-extrabold text-slate-900">Daftar Nama PIC Logistic &amp; Warehouse</h3>
            <p className="text-xs text-slate-500">
              Digunakan sebagai data list validasi pada Proses By (GI, GR, Tanda Terima).{' '}
              {!canEditAccounts && <span className="text-amber-700">(Hanya adminserver yang dapat mengubah PIC)</span>}
            </p>
          </div>
          {canEditAccounts && (
            <form
              onSubmit={async (e) => {
                e.preventDefault();
                if (!canWriteCloud) {
                  showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
                  return;
                }
                if (!newPicInput.trim()) return;
                const ok = await onAddPic(newPicInput.trim().toUpperCase());
                if (ok !== false) setNewPicInput('');
              }}
              className="flex gap-2"
            >
              <input
                type="text"
                disabled={!canWriteCloud}
                value={newPicInput}
                onChange={(e) => setNewPicInput(e.target.value.toUpperCase())}
                placeholder="Tambah nama PIC..."
                className="min-h-[40px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 uppercase disabled:opacity-50"
              />
              <button
                type="submit"
                disabled={!canWriteCloud}
                className="min-h-[40px] px-3.5 rounded-xl bg-[#0b6bcb] disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
              >
                + Tambah PIC
              </button>
            </form>
          )}
        </div>
        <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-4 gap-2.5">
          {appState.warehouseStaff.map((pic, idx) => (
            <div
              key={`${pic}-${idx}`}
              className="bg-white border border-slate-300 rounded-xl px-3 py-2 flex items-center justify-between gap-2"
            >
              {canEditAccounts && editingPicIdx === idx ? (
                <div className="flex items-center gap-1.5 w-full">
                  <input
                    type="text"
                    value={editingPicValue}
                    onChange={(e) => setEditingPicValue(e.target.value.toUpperCase())}
                    className="w-full bg-slate-50 border border-slate-300 rounded-lg px-2 py-1 text-xs text-slate-800 font-bold uppercase"
                  />
                  <button
                    type="button"
                    disabled={!canWriteCloud}
                    onClick={async () => {
                      if (editingPicValue.trim()) {
                        await onUpdatePic(idx, editingPicValue.trim().toUpperCase());
                      }
                      setEditingPicIdx(null);
                    }}
                    className="px-2 py-1 rounded-lg bg-emerald-600 disabled:opacity-40 text-white text-[11px] font-bold"
                  >
                    OK
                  </button>
                </div>
              ) : (
                <>
                  <span className="text-xs font-bold text-slate-900 truncate">{pic}</span>
                  {canEditAccounts && (
                    <button
                      type="button"
                      disabled={!canWriteCloud}
                      onClick={() => {
                        setEditingPicIdx(idx);
                        setEditingPicValue(pic);
                      }}
                      className="text-[11px] font-bold text-amber-700 hover:text-amber-700 disabled:opacity-40 shrink-0"
                    >
                      Edit
                    </button>
                  )}
                </>
              )}
            </div>
          ))}
        </div>
      </div>

      {/* Pengaturan Tanda Tangan (Signatories) untuk Report GR & GI */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
        <div>
          <h3 className="text-sm font-extrabold text-slate-900">Pengaturan Tanda Tangan Report GR &amp; GI</h3>
          <p className="text-xs text-slate-500">
            <strong>Created By</strong> otomatis terkunci sesuai akun yang login beserta tanda tangan yang terdaftar. <strong>Checked By</strong> dipilih dari Daftar PIC Warehouse, dan <strong>Acknowledged By</strong> dipilih dari akun HOD / Supervisor.
          </p>
        </div>
        <form
          onSubmit={async (e) => {
            e.preventDefault();
            if (!canWriteCloud) {
              showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
              return;
            }
            if (onUpdateSignatories) {
              await onUpdateSignatories({
                createdBy: currentUser.name.trim().toUpperCase(),
                checkedBy: sigCheckedBy.trim().toUpperCase(),
                acknowledgedBy: sigAcknowledgedBy.trim().toUpperCase(),
              });
            }
          }}
          className="grid grid-cols-1 sm:grid-cols-3 gap-4 items-end"
        >
          <div>
            <label className="block text-xs font-bold text-slate-700 mb-1">
              Created By (Lock Akun Login)
            </label>
            <input
              type="text"
              readOnly
              value={`${currentUser.name} (${currentUser.role})`}
              className="w-full min-h-[40px] bg-slate-50 border border-slate-300 rounded-xl px-3 text-xs text-amber-700 font-bold uppercase cursor-not-allowed"
            />
          </div>
          <div>
            <label className="block text-xs font-bold text-slate-700 mb-1">
              Checked By (Daftar PIC Warehouse)
            </label>
            <select
              disabled={!canEditAccounts || !canWriteCloud}
              value={sigCheckedBy}
              onChange={(e) => setSigCheckedBy(e.target.value)}
              className="w-full min-h-[40px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 font-bold uppercase disabled:opacity-60"
            >
              {Array.from(
                new Set([
                  ...appState.warehouseStaff,
                  ...(sigCheckedBy ? [sigCheckedBy] : []),
                ])
              ).map((pic) => (
                <option key={pic} value={pic}>
                  {pic}
                </option>
              ))}
            </select>
          </div>
          <div className="flex gap-2 items-end">
            <div className="w-full">
              <label className="block text-xs font-bold text-slate-700 mb-1">
                Acknowledged By (Akun HOD / Supervisor)
              </label>
              <select
                disabled={!canEditAccounts || !canWriteCloud}
                value={sigAcknowledgedBy}
                onChange={(e) => setSigAcknowledgedBy(e.target.value)}
                className="w-full min-h-[40px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 font-bold uppercase disabled:opacity-60"
              >
                {hodSupervisorUsers.map((u) => (
                  <option key={u.username} value={u.name}>
                    {u.name} ({u.role})
                  </option>
                ))}
                {!hodSupervisorUsers.some((u) => u.name.toUpperCase() === sigAcknowledgedBy.toUpperCase()) &&
                  sigAcknowledgedBy && (
                    <option value={sigAcknowledgedBy}>{sigAcknowledgedBy}</option>
                  )}
              </select>
            </div>
            {canEditAccounts && (
              <button
                type="submit"
                disabled={!canWriteCloud}
                className="min-h-[40px] px-4 rounded-xl bg-[#0b6bcb] disabled:opacity-45 disabled:cursor-not-allowed text-white font-extrabold text-xs shrink-0"
              >
                {isSubmitting ? 'Menyimpan...' : !isOnlineReady ? 'Terkunci' : 'Simpan'}
              </button>
            )}
          </div>
        </form>
      </div>

      {/* Audit Log */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <div>
            <h3 className="text-sm font-extrabold text-slate-900">
              Audit Log Keamanan &amp; Riwayat Perubahan Data oleh User (Append-Only)
            </h3>
            <p className="text-xs text-slate-500">
              Mencatat seluruh aktivitas login, input, edit, void, import Excel, backup/restore, dan perubahan user.
            </p>
          </div>
          <input
            type="text"
            value={auditSearch}
            onChange={(e) => setAuditSearch(e.target.value)}
            placeholder="Filter Audit Log..."
            className="min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 w-56"
          />
        </div>
        <div className="overflow-x-auto border border-slate-200 rounded-xl max-h-80">
          <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
            <thead className="bg-slate-50 text-slate-700 sticky top-0">
              <tr>
                <th className="py-2.5 px-3">Waktu (WIT)</th>
                <th className="py-2.5 px-3">Aktivitas</th>
                <th className="py-2.5 px-3">Referensi</th>
                <th className="py-2.5 px-3">User / Otorisator</th>
                <th className="py-2.5 px-3">Keterangan</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filteredAudit.slice(0, 80).map((a, i) => (
                <tr key={i} className="hover:bg-slate-100">
                  <td className="py-2 px-3 font-mono text-slate-500">{a.timestamp}</td>
                  <td className="py-2 px-3 font-bold text-amber-700">{a.action}</td>
                  <td className="py-2 px-3 font-mono text-slate-900">{a.reference}</td>
                  <td className="py-2 px-3 text-slate-700">{a.actor}</td>
                  <td className="py-2 px-3 text-slate-500">{a.details}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* MODAL ADD / EDIT USER ACCOUNT */}
      {userModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white border border-slate-300 rounded-lg shadow-md max-w-md w-full overflow-hidden">
            <div className="bg-slate-50 px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-amber-700">
                {userModal.mode === 'ADD' ? 'Tambah Akun User Baru' : `Edit Akun: ${uUsername}`}
              </h3>
              <button
                type="button"
                onClick={() => setUserModal(null)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-100 text-slate-700 font-bold"
              >
                &times;
              </button>
            </div>
            <form onSubmit={handleUserSubmit} className="p-5 space-y-3">
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">Username *</label>
                <input
                  type="text"
                  required
                  disabled={!canEditAccounts}
                  value={uUsername}
                  onChange={(e) =>
                    setUUsername(e.target.value.replace(/[^a-zA-Z0-9_-]/g, '').toLowerCase())
                  }
                  placeholder="Contoh: adminserver / operator_1"
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono disabled:opacity-60"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">Nama / PIC *</label>
                <input
                  type="text"
                  required
                  value={uName}
                  onChange={(e) => setUName(e.target.value.toUpperCase())}
                  placeholder="Contoh: MUH. RISAL"
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-bold uppercase"
                />
              </div>
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">Role *</label>
                  <select
                    value={uRole}
                    onChange={(e) => setURole(e.target.value as UserRole)}
                    className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-bold text-xs"
                  >
                    {USER_ROLE_OPTIONS.map((opt) => (
                      <option key={opt.value} value={opt.value}>
                        {opt.label}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">Shift</label>
                  <select
                    value={uShift}
                    onChange={(e) => setUShift(e.target.value)}
                    className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-bold"
                  >
                    <option value="DAY SHIFT">DAY SHIFT</option>
                    <option value="NIGHT SHIFT">NIGHT SHIFT</option>
                    <option value="ALL SHIFT">ALL SHIFT</option>
                  </select>
                </div>
              </div>
              <div>
                <div className="flex items-center justify-between gap-2 mb-1">
                  <label className="block text-xs font-bold text-slate-700">
                    PIN Login {userModal.mode === 'EDIT' && uExistingHasPin ? '(Kosongkan jika tidak ganti PIN)' : '*'}
                  </label>
                  <button
                    type="button"
                    onClick={generateRandomPin}
                    className="px-2 py-0.5 rounded bg-sky-600/25 hover:bg-sky-600/40 border border-sky-200 text-sky-700 font-bold text-[10px]"
                  >
                    Acak PIN (6 digit)
                  </button>
                </div>
                <input
                  type="text"
                  required={userModal.mode === 'ADD' || !uExistingHasPin}
                  value={uPin}
                  onChange={(e) => setUPin(e.target.value)}
                  placeholder={
                    userModal.mode === 'EDIT' && uExistingHasPin
                      ? 'Biarkan kosong untuk PIN saat ini, atau ketik PIN baru (min. 4)'
                      : 'Minimal 4 digit'
                  }
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono font-bold"
                />
              </div>
              <div className="border border-slate-300 rounded-xl p-3 bg-slate-50 space-y-2.5">
                <div className="flex items-center justify-between gap-2">
                  <label className="text-xs font-bold text-slate-700">
                    Registrasi Tanda Tangan Akun
                  </label>
                  <div className="flex gap-1.5">
                    <label className="px-2.5 py-1 rounded-lg bg-sky-600 hover:bg-sky-500 text-white text-[11px] font-bold cursor-pointer">
                      <span>Upload TTD</span>
                      <input
                        type="file"
                        accept="image/*"
                        onChange={handleSignatureFileChange}
                        className="hidden"
                      />
                    </label>
                    {uSignatureUrl && (
                      <button
                        type="button"
                        onClick={() => setUSignatureUrl('')}
                        className="px-2.5 py-1 rounded-lg bg-rose-600/30 hover:bg-rose-600/50 text-rose-800 text-[11px] font-bold"
                      >
                        Pakai QR Auto
                      </button>
                    )}
                  </div>
                </div>
                <div className="bg-white rounded-lg p-2 flex justify-center">
                  <SignatureStamp
                    heading="Created by"
                    name={uName || uUsername || 'NAMA PIC'}
                    roleLabel={uRole}
                    dateLabel={new Date().toLocaleDateString('en-GB', {
                      day: '2-digit',
                      month: 'short',
                      year: 'numeric',
                    })}
                    signatureUrl={uSignatureUrl || undefined}
                  />
                </div>
                <p className="text-[10px] text-slate-500 leading-snug">
                  Jika gambar TTD tidak diupload, sistem otomatis menghasilkan stempel QR Approval resmi akun ini pada form cetak GR &amp; GI Report.
                </p>
              </div>
              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setUserModal(null)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-100 text-slate-700 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="min-h-[44px] px-4 rounded-xl bg-[#0b6bcb] text-white text-xs font-extrabold"
                >
                  Simpan Akun
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* MODAL RESET KOSONGKAN DATA (PIN PROTECTED) */}
      {resetModalOpen && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white border border-rose-200 rounded-lg shadow-md max-w-md w-full overflow-hidden">
            <div className="bg-slate-50 px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-extrabold text-rose-700">
                Kosongkan Seluruh Data (Mulai dari 0)
              </h3>
              <button
                type="button"
                onClick={() => setResetModalOpen(false)}
                className="min-h-[36px] min-w-[36px] rounded-xl bg-slate-100 text-slate-700 font-bold"
              >
                &times;
              </button>
            </div>
            <form
              onSubmit={async (e) => {
                e.preventDefault();
                if (!canWriteCloud) {
                  showToast(offlineReason || 'Offline / Cloud belum terhubung.', 'error');
                  return;
                }
                const ok = await onResetAllBusinessData(resetPinInput.trim());
                if (ok !== false) {
                  setResetModalOpen(false);
                  setResetPinInput('');
                }
              }}
              className="p-5 space-y-4"
            >
              <div className="bg-rose-50 border border-rose-200 rounded-xl p-3 text-xs text-rose-800 leading-relaxed">
                Tindakan ini akan mengosongkan Item Master, SOH, Start Qty, PR-GR, GI, GR, Tanda Terima, Karyawan &amp; Equipment pada PostgreSQL Cloud SQL &amp; browser ini menjadi <strong>0</strong>. Akun User, Daftar PIC &amp; PIN Adminserver (Anti-Hapus) tetap tersimpan.
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Masukkan PIN Adminserver (Anti-Hapus) *
                </label>
                <input
                  type="password"
                  required
                  value={resetPinInput}
                  onChange={(e) => setResetPinInput(e.target.value)}
                  placeholder="Masukkan PIN Adminserver"
                  className="w-full min-h-[44px] bg-white border border-slate-300 rounded-xl px-3 text-slate-900 font-mono font-bold tracking-widest text-center"
                />
              </div>
              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setResetModalOpen(false)}
                  className="min-h-[44px] px-4 rounded-xl bg-slate-100 text-slate-700 text-xs font-bold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  disabled={!canWriteCloud}
                  className="min-h-[44px] px-4 rounded-xl bg-rose-600 hover:bg-rose-500 disabled:opacity-45 disabled:cursor-not-allowed text-white text-xs font-extrabold"
                >
                  {isSubmitting ? 'Memproses...' : !isOnlineReady ? 'Terkunci (Offline)' : 'Ya, Kosongkan Data'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
