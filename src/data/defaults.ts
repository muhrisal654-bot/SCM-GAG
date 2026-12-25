import type {
  AppState,
  EnrichedPRGRMetric,
  InventoryMatrixRow,
  PartMaster,
  PriorityRule,
  TandaTerimaRecord,
  UserAccount,
  UserRole,
} from '../types/warehouse';

export const SMA_LOGO_URL = '/assets/aistudio/LOGO_PT_Samudera_Mulia_Abadi_065936e3.jpg';

export const DEFAULT_CREW_PHOTO_SVG =
  'data:image/svg+xml;utf8,' +
  encodeURIComponent(`
    <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 360">
      <defs>
        <linearGradient id="sky" x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stop-color="#0f172a"/>
          <stop offset="60%" stop-color="#1e3a8a"/>
          <stop offset="100%" stop-color="#334155"/>
        </linearGradient>
        <linearGradient id="hill" x1="0" y1="0" x2="1" y2="0">
          <stop offset="0%" stop-color="#14532d"/>
          <stop offset="100%" stop-color="#365314"/>
        </linearGradient>
      </defs>
      <rect width="800" height="360" fill="url(#sky)"/>
      <path d="M0,210 Q180,120 380,185 T800,165 L800,360 L0,360 Z" fill="url(#hill)" opacity="0.85"/>
      <path d="M0,245 L800,225 L800,360 L0,360 Z" fill="#1e293b"/>
      <rect x="40" y="135" width="260" height="115" rx="6" fill="#0f172a" stroke="#475569" stroke-width="2"/>
      <polygon points="30,135 170,95 310,135" fill="#1d4ed8"/>
      <rect x="65" y="165" width="75" height="85" fill="#334155"/>
      <rect x="165" y="165" width="110" height="50" fill="#020617"/>
      <text x="220" y="194" fill="#facc15" font-family="Arial,sans-serif" font-weight="900" font-size="14" text-anchor="middle">HUBWH GAG</text>
      <g transform="translate(520,165)">
        <rect x="20" y="25" width="130" height="55" rx="8" fill="#eab308"/>
        <polygon points="0,15 110,5 125,35 10,35" fill="#facc15"/>
        <rect x="115" y="15" width="42" height="38" rx="4" fill="#0f172a" stroke="#facc15" stroke-width="2"/>
        <circle cx="48" cy="84" r="22" fill="#090d16" stroke="#94a3b8" stroke-width="4"/>
        <circle cx="128" cy="84" r="22" fill="#090d16" stroke="#94a3b8" stroke-width="4"/>
      </g>
      <g transform="translate(275,155)">
        <circle cx="30" cy="32" r="14" fill="#cbd5e1"/>
        <path d="M14,26 Q30,10 46,26 Z" fill="#facc15"/>
        <rect x="12" y="48" width="36" height="65" rx="8" fill="#1d4ed8"/>
        <rect x="16" y="52" width="28" height="55" fill="#84cc16" opacity="0.9"/>
        <circle cx="85" cy="28" r="15" fill="#e2e8f0"/>
        <path d="M68,22 Q85,5 102,22 Z" fill="#ffffff"/>
        <rect x="65" y="45" width="40" height="68" rx="8" fill="#0f172a"/>
        <rect x="70" y="50" width="30" height="58" fill="#facc15"/>
        <circle cx="145" cy="25" r="16" fill="#f1f5f9"/>
        <path d="M127,19 Q145,2 163,19 Z" fill="#facc15"/>
        <rect x="123" y="43" width="44" height="72" rx="9" fill="#1e3a8a"/>
        <rect x="129" y="48" width="32" height="62" fill="#84cc16"/>
        <circle cx="205" cy="29" r="15" fill="#cbd5e1"/>
        <path d="M188,23 Q205,6 222,23 Z" fill="#facc15"/>
        <rect x="186" y="46" width="38" height="67" rx="8" fill="#1d4ed8"/>
        <rect x="191" y="51" width="28" height="57" fill="#facc15"/>
        <circle cx="260" cy="33" r="14" fill="#e2e8f0"/>
        <path d="M244,27 Q260,11 276,27 Z" fill="#ffffff"/>
        <rect x="242" y="49" width="36" height="64" rx="8" fill="#0f172a"/>
        <rect x="247" y="54" width="26" height="54" fill="#84cc16"/>
      </g>
    </svg>
  `);

export const STORAGE_KEY = 'SMA_GAG_WAREHOUSE_CONTROL_V4';
export const SESSION_KEY = 'SMA_GAG_ACTIVE_SESSION_V4';
export const CREW_PHOTO_KEY = 'SMA_GAG_CREW_PHOTO_V4';

export const MONTHS = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];

export const SHIFT_OPTIONS = [
  { value: 'DAY SHIFT', label: 'DAY SHIFT (Pagi)' },
  { value: 'NIGHT SHIFT', label: 'NIGHT SHIFT (Malam)' },
];

export const SUBINV_OPTIONS = [
  { value: 'HUBWH', label: 'HUBWH (Main Warehouse)' },
  { value: 'BACKLOG', label: 'BACKLOG' },
  { value: 'GST01', label: 'GST01 (Lubricant / Oil)' },
  { value: 'FUEL', label: 'FUEL (Solar / BBM — GCT/GFT)' },
  { value: 'UNKNOWN', label: 'UNKNOWN' },
];

export const DEPT_OPTIONS = [
  { value: 'MNTC', label: 'MNTC — Maintenance' },
  { value: 'PROD', label: 'PROD — Production' },
  { value: 'LGTC', label: 'LGTC — Logistic' },
  { value: 'SCM', label: 'SCM — Supply Chain Management' },
  { value: 'CRCD', label: 'CRCD — Component Rebuild' },
  { value: 'HSEN', label: 'HSEN — Health Safety & Environment' },
  { value: 'HRDT', label: 'HRDT — HRD & GA' },
  { value: 'CONS', label: 'CONS — Construction' },
];

export const TRANSPORT_OPTIONS = [
  { value: 'KAPAL / LCT', label: 'KAPAL / LCT (Angkutan Laut)' },
  { value: 'SPEEDBOAT', label: 'SPEEDBOAT (Express Gag)' },
  { value: 'TRUCK / DUMP', label: 'TRUCK / DUMP' },
  { value: 'PICKUP', label: 'PICKUP / LV SITE' },
  { value: 'PESAWAT / CARGO', label: 'PESAWAT / AIR CARGO' },
  { value: 'HANDCARRY', label: 'HANDCARRY' },
];

export const PRIORITY_RULES: PriorityRule[] = [
  { code: '1', label: 'Priority 1', category: 'UN SCHEDULE BREAKDOWN', targetDays: 12, dept: 'MNTC', targetAchievePct: 60 },
  { code: '2', label: 'Priority 2', category: 'NORMAL ORDER - NON SPAREPART', targetDays: 19, dept: 'ALL DEPT', targetAchievePct: 60 },
  { code: '3', label: 'Priority 3', category: 'BACKLOG', targetDays: 42, dept: 'MNTC', targetAchievePct: 75 },
  { code: '4', label: 'Priority 4', category: 'REPLENISHMENT STOCK - SCM', targetDays: 21, dept: 'SCM', targetAchievePct: 65 },
  { code: '5', label: 'Priority 5', category: 'UNDERCARRIAGE / COMPONENT / UNIT / CONTRACT / SPECIAL TOOLS', targetDays: 45, dept: 'ALL DEPT', targetAchievePct: 70 },
  { code: '6', label: 'Priority 6', category: 'LONG TERM BREAKDOWN', targetDays: 90, dept: 'MNTC', targetAchievePct: 75 },
  { code: '7', label: 'Priority 7', category: 'SAFETY ISSUE / ENVIRONMENTAL ISSUE / MANAGEMENT ISSUE', targetDays: 12, dept: 'ALL DEPT', targetAchievePct: 60 },
  { code: '8', label: 'Priority 8', category: 'REPLENISHMENT STOCK - CRCD', targetDays: 90, dept: 'CRCD', targetAchievePct: 75 },
  { code: '9', label: 'Priority 9', category: 'ABUSE OF BREAKDOWN', targetDays: 90, dept: 'MNTC', targetAchievePct: 60 },
  { code: '10', label: 'Priority 10', category: 'CONSIGNMENT / VHS', targetDays: 2, dept: 'MNTC', targetAchievePct: 95 },
  { code: '11', label: 'Priority 11', category: 'ROUTINE - SPAREPART', targetDays: 19, dept: 'MNTC', targetAchievePct: 60 },
];

export function getTodayIsoDate(): string {
  try {
    return new Date().toLocaleDateString('en-CA');
  } catch {
    return new Date().toISOString().slice(0, 10);
  }
}

export const USER_ROLE_OPTIONS: { value: UserRole; label: string }[] = [
  { value: 'Server', label: 'Server' },
  { value: 'Inventory Officer', label: 'Inventory Officer' },
  { value: 'Expedite Officer', label: 'Expedite Officer' },
  { value: 'Head Of Department', label: 'Head Of Department' },
  { value: 'Supervisor', label: 'Supervisor' },
  { value: 'Foreman', label: 'Foreman' },
  { value: 'Storeman', label: 'Storeman' },
  { value: 'Fuelman', label: 'Fuelman' },
  { value: 'Helper Storeman', label: 'Helper Storeman' },
  { value: 'Admin Logistic', label: 'Admin Logistic' },
  { value: 'VIEWER', label: 'VIEWER (Lihat & Filter Saja)' },
];

export function isViewerRole(user?: UserAccount | null): boolean {
  return String(user?.role || '').toUpperCase() === 'VIEWER';
}

export function isServerAdminAccount(user?: UserAccount | null): boolean {
  if (!user) return false;
  const uname = String(user.username || '').trim().toLowerCase();
  const r = String(user.role || '').trim().toUpperCase();
  return uname === 'adminserver' || r === 'SERVER';
}

export function isSupervisorRole(user?: UserAccount | null): boolean {
  if (!user) return false;
  const r = String(user.role || '').trim().toUpperCase();
  return r === 'SUPERVISOR' || isServerAdminAccount(user);
}

export function isAdminAccount(user?: UserAccount | null): boolean {
  if (!user) return false;
  const r = String(user.role || '').trim().toUpperCase();
  return isServerAdminAccount(user) || r === 'SUPERVISOR';
}

export const DEFAULT_STATE: AppState = {
  sohSyncDate: getTodayIsoDate(),
  prgrSyncDate: getTodayIsoDate(),
  hasStartStock: false,
  supervisorPin: '',
  signatories: {
    createdBy: 'RIAN BANDOLA',
    checkedBy: 'THULIE G.',
    acknowledgedBy: 'NOVI HERYANTO',
  },
  users: [
    { username: 'adminserver', name: 'SUPERVISOR KONTROL', role: 'Server', shift: 'DAY SHIFT', pin: '' },
    { username: 'gag-hod', name: 'HEAD OF DEPARTMENT GAG', role: 'Head Of Department', shift: 'DAY SHIFT', pin: '' },
    { username: 'pagi', name: 'MUH. RISAL', role: 'Admin Logistic', shift: 'DAY SHIFT', pin: '' },
    { username: 'malam', name: 'RIFKY KOROPIT', role: 'Admin Logistic', shift: 'NIGHT SHIFT', pin: '' },
    { username: 'viewer', name: 'MANAGEMENT SITE GAG', role: 'VIEWER', shift: 'ALL SHIFT', pin: '' },
  ],
  warehouseStaff: [
    'MUH. RISAL',
    'RIFKY KOROPIT',
    'MASRI RIZAL',
    'RIAN BANDOLA',
    'DAVID TALUBUN',
    'VIRJIL RORY',
    'ANDRIANSYAH WIJAYA',
    'SALDY TAHULENDING',
  ],
  masterEmployees: [],
  masterEquip: [],
  masterParts: [],
  prgrList: [],
  grTransactions: [],
  giTransactions: [],
  tandaTerimaList: [],
  auditLogs: [],
};

export function getTimeGreeting(userName?: string): string {
  const hr = new Date().getHours();
  let salam = 'Selamat Malam';
  if (hr >= 4 && hr < 11) salam = 'Selamat Pagi';
  else if (hr >= 11 && hr < 15) salam = 'Selamat Siang';
  else if (hr >= 15 && hr < 18) salam = 'Selamat Sore';
  return userName ? `${salam}, ${userName}` : salam;
}

export function getPriorityRule(prioInput?: string): PriorityRule {
  const num = String(prioInput || '2').replace(/[^0-9]/g, '') || '2';
  return PRIORITY_RULES.find((p) => p.code === num) || PRIORITY_RULES[1];
}

export function formatIDR(num: number | string): string {
  return 'Rp ' + Math.round(Number(num) || 0).toLocaleString('id-ID');
}

export function formatCompactIDR(num: number | string): string {
  const v = Number(num) || 0;
  if (v >= 1e9) return 'Rp ' + (v / 1e9).toFixed(2) + ' M';
  if (v >= 1e6) return 'Rp ' + (v / 1e6).toFixed(1) + ' Jt';
  return formatIDR(v);
}

const MONTH_MAP: Record<string, number> = {
  jan: 1,
  januari: 1,
  feb: 2,
  peb: 2,
  februari: 2,
  mar: 3,
  maret: 3,
  apr: 4,
  april: 4,
  may: 5,
  mei: 5,
  jun: 6,
  juni: 6,
  jul: 7,
  juli: 7,
  aug: 8,
  agu: 8,
  agt: 8,
  agustus: 8,
  sep: 9,
  sept: 9,
  september: 9,
  oct: 10,
  okt: 10,
  oktober: 10,
  nov: 11,
  november: 11,
  dec: 12,
  des: 12,
  desember: 12,
};

const DISPLAY_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

export function excelSerialToIsoDate(serial: number): string {
  if (!Number.isFinite(serial) || serial <= 25000 || serial >= 80000) return '';
  const utcMs = (Math.floor(serial) - 25569) * 86400000;
  const d = new Date(utcMs);
  if (Number.isNaN(d.getTime())) return '';
  return d.toISOString().slice(0, 10);
}

export function parseAnyDateToIso(raw: unknown, fallbackDate = ''): string {
  if (raw === undefined || raw === null || raw === '') return fallbackDate;
  if (typeof raw === 'number') {
    const fromNum = excelSerialToIsoDate(raw);
    return fromNum || fallbackDate;
  }
  const str = String(raw).trim();
  if (!str) return fallbackDate;

  // Auto-repair previously corrupted JS Date('+046221-12') outputs from Excel serial numbers
  const corruptedSerial = str.match(/^\+?0?(\d{5})(?:-\d{2})?$/);
  if (corruptedSerial) {
    const fromCorrupted = excelSerialToIsoDate(Number(corruptedSerial[1]));
    if (fromCorrupted) return fromCorrupted;
  }

  // Raw Excel serial string (integer or float e.g. "46221" or "46221.4875")
  if (/^\d{5}(?:\.\d+)?$/.test(str)) {
    const fromStrSerial = excelSerialToIsoDate(Number(str));
    if (fromStrSerial) return fromStrSerial;
  }

  // Standard ISO YYYY-MM-DD (or YYYY/MM/DD)
  const isoMatch = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    if (y >= 1990 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }

  // Named month formats: "1-jan-2026", "01 Jan 2026", "1/Jan/26"
  const namedMatch = str.match(/^(\d{1,2})[-/\s.]([A-Za-z]+)[-/\s.,]+(\d{2,4})(?:\s.*)?$/);
  if (namedMatch) {
    const day = Number(namedMatch[1]);
    const mKey = namedMatch[2].toLowerCase();
    const month = MONTH_MAP[mKey] || MONTH_MAP[mKey.slice(0, 3)];
    let year = Number(namedMatch[3]);
    if (year < 100) year += 2000;
    if (month && day >= 1 && day <= 31 && year >= 1990 && year <= 2100) {
      return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    }
  }

  // Slash/dash numeric formats: "01/01/2026", "18-07-2026", "07/18/2026"
  const dmyMatch = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})(?:\s.*)?$/);
  if (dmyMatch) {
    const p1 = Number(dmyMatch[1]);
    const p2 = Number(dmyMatch[2]);
    let year = Number(dmyMatch[3]);
    if (year < 100) year += 2000;
    const day = p2 > 12 ? p2 : p1;
    const month = p2 > 12 ? p1 : p2;
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31 && year >= 1990 && year <= 2100) {
      return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    }
  }

  // Safe local-date fallback (never use toISOString() which shifts UTC by timezone)
  const dt = new Date(str);
  if (!Number.isNaN(dt.getTime())) {
    const y = dt.getFullYear();
    if (y >= 1990 && y <= 2100) {
      const m = String(dt.getMonth() + 1).padStart(2, '0');
      const d = String(dt.getDate()).padStart(2, '0');
      return `${y}-${m}-${d}`;
    }
  }

  return fallbackDate;
}

export function formatDisplayDate(raw?: string | null): string {
  if (!raw) return '-';
  const iso = parseAnyDateToIso(raw, '');
  if (!iso) return String(raw).trim() || '-';
  const parts = iso.split('-');
  if (parts.length !== 3) return iso;
  const year = parts[0];
  const monthIdx = Number(parts[1]) - 1;
  const day = Number(parts[2]);
  const monthName = DISPLAY_MONTHS[monthIdx];
  if (!monthName || !day) return iso;
  return `${day}-${monthName}-${year}`;
}

export function diffDays(dateStart?: string, dateEnd?: string): number {
  const sIso = parseAnyDateToIso(dateStart, '');
  const eIso = parseAnyDateToIso(dateEnd, '');
  if (!sIso || !eIso) return 0;
  const d1 = new Date(sIso + 'T00:00:00');
  const d2 = new Date(eIso + 'T00:00:00');
  if (Number.isNaN(d1.getTime()) || Number.isNaN(d2.getTime())) return 0;
  return Math.round((d2.getTime() - d1.getTime()) / 86400000);
}

export function getConsPN(itemNumber: string): string {
  return 'AA' + String(itemNumber || '').trim();
}

export function getMaterialCat3(longDesc: string): string {
  return String(longDesc || '').trim().slice(0, 3).toUpperCase() || 'GEN';
}

export function getActiveParts(masterParts: PartMaster[]): PartMaster[] {
  return masterParts.filter((p) => p.isActive !== false);
}

export function findPart(
  masterParts: PartMaster[],
  itemNumber: string,
  includeInactive = false
): PartMaster | null {
  const k = String(itemNumber || '').trim().toUpperCase();
  if (!k) return null;
  const pool = includeInactive ? masterParts : masterParts.filter((p) => p.isActive !== false);
  return pool.find((p) => String(p.itemNumber).trim().toUpperCase() === k) || null;
}

const ROMAN_MONTHS = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];

export function generateNextTTBNumber(list: TandaTerimaRecord[], dateStr?: string): string {
  const parsed = dateStr ? new Date(dateStr + 'T00:00:00') : new Date();
  const year = Number.isNaN(parsed.getTime()) ? 2026 : parsed.getFullYear();
  const monthIdx = Number.isNaN(parsed.getTime()) ? 11 : parsed.getMonth();
  const roman = ROMAN_MONTHS[monthIdx] || 'XII';

  let maxSeq = 0;
  list.forEach((rec) => {
    const firstPart = String(rec.docNumber || '').match(/^(\d+)/);
    const lastPart = String(rec.docNumber || '').match(/(\d+)$/);
    const n1 = firstPart ? parseInt(firstPart[1], 10) : 0;
    const n2 = lastPart ? parseInt(lastPart[1], 10) : 0;
    const candidate = n1 > 0 && n1 < 1000 ? n1 : n2 > 0 && n2 < 1000 ? n2 : list.length;
    if (candidate > maxSeq) maxSeq = candidate;
  });
  const nextSeq = String(Math.max(maxSeq + 1, list.length + 1)).padStart(4, '0');
  return `${nextSeq}/TT/${roman}/${year}`;
}

export function computePrgrRealQtyOpen(
  row: { qtyPo?: number; cancelQty?: number; poStatus?: string },
  receivedQty: number
): number {
  const statusUpper = String(row.poStatus || '').trim().toUpperCase();
  // Hanya hitung sebagai PO OPEN jika punya PO Status aktif (bukan kosong/PR tanpa PO, bukan CANCELED, bukan CLOSED / CLOSED FOR RECEIVING)
  if (!statusUpper || statusUpper.includes('CANCEL') || statusUpper.includes('CLOSED')) {
    return 0;
  }
  const qtyPo = Number(row.qtyPo) || 0;
  const cancelQty = Number(row.cancelQty) || 0;
  return Math.max(0, qtyPo - cancelQty - receivedQty);
}

export function computePRGRMetrics(state: AppState): EnrichedPRGRMetric[] {
  const todayRef = state.sohSyncDate || '2026-12-16';
  const grByPo = new Map<string, typeof state.grTransactions>();
  const grByPoItem = new Map<string, typeof state.grTransactions>();

  for (let i = 0; i < state.grTransactions.length; i++) {
    const g = state.grTransactions[i];
    if (g.status === 'VOID') continue;
    const poK = String(g.poNumber || '').trim().toUpperCase();
    const itemK = String(g.itemNumber || '').trim().toUpperCase();
    if (!poK) continue;
    const listPo = grByPo.get(poK);
    if (listPo) listPo.push(g);
    else grByPo.set(poK, [g]);
    if (itemK) {
      const pk = `${poK}::${itemK}`;
      const listPi = grByPoItem.get(pk);
      if (listPi) listPi.push(g);
      else grByPoItem.set(pk, [g]);
    }
  }

  return state.prgrList.map((row, idx) => {
    const poKey = String(row.poNumber || '').trim().toUpperCase();
    const itemKey = String(row.itemNumber || '').trim().toUpperCase();
    const matchingGRs = poKey
      ? (itemKey ? grByPoItem.get(`${poKey}::${itemKey}`) : grByPo.get(poKey)) || []
      : [];

    let grLogReceivedQty = 0;
    let latestGrDate = '';
    for (let j = 0; j < matchingGRs.length; j++) {
      const g = matchingGRs[j];
      grLogReceivedQty += Number(g.qty) || 0;
      const gd = parseAnyDateToIso(g.date, '');
      if (gd && gd > latestGrDate) latestGrDate = gd;
    }

    const excelReceivedQty = Number(row.receivedQtyExcel) || 0;
    const receivedQty = Math.max(grLogReceivedQty, excelReceivedQty);
    const realQtyOpen = computePrgrRealQtyOpen(row, receivedQty);
    const isOpen = realQtyOpen > 0;

    const parsedRowReceipt = parseAnyDateToIso(row.receiptDate, '');
    const refReceiptDate = latestGrDate || parsedRowReceipt || todayRef;
    const refApproved =
      parseAnyDateToIso(row.approvedDateFirst || row.approvedDate, '') || todayRef;
    const parsedLeadFromExcel = Number(row.supplyLeadTime ?? row.totalDays);
    const actualLeadDays =
      latestGrDate || parsedRowReceipt
        ? Math.max(0, diffDays(refApproved, refReceiptDate))
        : Number.isFinite(parsedLeadFromExcel) && parsedLeadFromExcel > 0
          ? parsedLeadFromExcel
          : Math.max(0, diffDays(refApproved, todayRef));

    const prioRule = getPriorityRule(row.priority);
    const targetDays = prioRule.targetDays;
    const varianceDays = actualLeadDays - targetDays;
    const slaStatus = actualLeadDays <= targetDays ? 'ACHIEVE' : 'NOT ACHIEVE';

    return {
      ...row,
      _idx: idx,
      receivedQty,
      realQtyOpen,
      isOpen,
      openValue: realQtyOpen * (Number(row.unitCost) || 0),
      refReceiptDate,
      hasReceipt: Boolean(latestGrDate) || Boolean(row.receiptDate),
      actualLeadDays,
      targetDays,
      varianceDays,
      slaStatus,
      prioRule,
    };
  });
}

export function normalizeItemCode(raw?: string | null): string {
  return String(raw || '').trim().toUpperCase();
}

export function normSubinv(s: string): string {
  const cleaned = String(s || '')
    .trim()
    .toUpperCase()
    .replace(/[\s-]+/g, '');
  if (cleaned === 'BACWH01' || cleaned === 'BACKLOG') return 'BACKLOG';
  if (cleaned === 'GST01') return 'GST01';
  if (
    cleaned === 'FUEL' ||
    cleaned === 'SOLAR' ||
    cleaned === 'HSD' ||
    cleaned === 'BBM' ||
    cleaned === 'BIOSOLAR' ||
    cleaned === 'FUELSTATION' ||
    /^G[CF]T\d+$/.test(cleaned)
  ) {
    return 'FUEL';
  }
  if (cleaned === 'UNKNOWN') return 'UNKNOWN';
  if (cleaned === 'HUBWH') return 'HUBWH';
  return String(s || '').trim().toUpperCase();
}

export function buildGst01TxSets(state?: AppState): {
  gst01TxItems: Set<string>;
  otherTxItems: Set<string>;
} {
  const gst01TxItems = new Set<string>();
  const otherTxItems = new Set<string>();
  if (!state) return { gst01TxItems, otherTxItems };

  for (let i = 0; i < state.grTransactions.length; i++) {
    const g = state.grTransactions[i];
    if (g.status === 'VOID') continue;
    const key = String(g.itemNumber).trim().toUpperCase();
    if (!key) continue;
    if (normSubinv(g.subinv) === 'GST01') gst01TxItems.add(key);
    else otherTxItems.add(key);
  }
  for (let i = 0; i < state.giTransactions.length; i++) {
    const g = state.giTransactions[i];
    if (g.status === 'VOID') continue;
    const key = String(g.itemNumber).trim().toUpperCase();
    if (!key) continue;
    if (normSubinv(g.subinv) === 'GST01') gst01TxItems.add(key);
    else otherTxItems.add(key);
  }
  return { gst01TxItems, otherTxItems };
}

export function isPartGst01Fast(
  part: PartMaster,
  gst01TxItems?: Set<string>
): boolean {
  const hasStockOrLoc =
    (Number(part.oracleGst01Soh) || 0) > 0 ||
    (Number(part.startGst01) || 0) > 0 ||
    Boolean((part.locGst01 || '').trim());
  if (hasStockOrLoc) return true;
  if (!gst01TxItems) return false;
  return gst01TxItems.has(String(part.itemNumber).trim().toUpperCase());
}

export function isPartOnlyGst01Fast(
  part: PartMaster,
  gst01TxItems?: Set<string>,
  otherTxItems?: Set<string>
): boolean {
  if (!isPartGst01Fast(part, gst01TxItems)) return false;
  const hasHubOrBacklogStock =
    (Number(part.oracleSoh) || 0) > 0 ||
    (Number(part.startHubwh) || 0) > 0 ||
    (Number(part.oracleBacklogSoh) || 0) > 0 ||
    (Number(part.startBacklog) || 0) > 0 ||
    (Number(part.startUnknown) || 0) > 0 ||
    Boolean((part.locBacklog || '').trim()) ||
    Boolean((part.locHubwh || '').trim() && (part.locHubwh || '').trim() !== '0101A0101');
  if (hasHubOrBacklogStock) return false;
  if (!otherTxItems) return true;
  return !otherTxItems.has(String(part.itemNumber).trim().toUpperCase());
}

export function isPartGst01(part: PartMaster, state?: AppState): boolean {
  const { gst01TxItems } = buildGst01TxSets(state);
  return isPartGst01Fast(part, gst01TxItems);
}

export function isPartOnlyGst01(part: PartMaster, state?: AppState): boolean {
  const { gst01TxItems, otherTxItems } = buildGst01TxSets(state);
  return isPartOnlyGst01Fast(part, gst01TxItems, otherTxItems);
}

/**
 * Unlimited multi-keyword (AND) search across ALL fields of any record/array/object.
 * Example: "filter cat 320" matches if "filter", "cat", and "320" each appear anywhere in the record.
 */
export function matchesUniversalSearch(query: string, source: unknown): boolean {
  const q = String(query || '').trim().toLowerCase();
  if (!q) return true;
  const tokens = q.split(/\s+/).filter(Boolean);
  if (tokens.length === 0) return true;

  let hay = '';
  if (typeof source === 'string' || typeof source === 'number') {
    hay = String(source).toLowerCase();
  } else if (Array.isArray(source)) {
    const parts: string[] = [];
    for (let i = 0; i < source.length; i++) {
      const v = source[i];
      if (v !== null && v !== undefined && v !== '') parts.push(String(v));
    }
    hay = parts.join(' ').toLowerCase();
  } else if (source && typeof source === 'object') {
    const values = Object.values(source as Record<string, unknown>);
    const parts: string[] = [];
    for (let i = 0; i < values.length; i++) {
      const v = values[i];
      if (v !== null && v !== undefined && v !== '' && typeof v !== 'object') {
        parts.push(String(v));
      }
    }
    hay = parts.join(' ').toLowerCase();
  } else {
    return false;
  }

  for (let i = 0; i < tokens.length; i++) {
    if (!hay.includes(tokens[i])) return false;
  }
  return true;
}

/**
 * Exact formula matching Excel:
 * =IFS(Y2="";"0";Y2>=11;"11-12";Y2>=8;"8-10";Y2>=6;"6-7";Y2>=4;"4-5";Y2>=1;"1-3";TRUE;"0")
 */
export function getMmBucket(mmRaw?: number | string | null): '11-12' | '8-10' | '6-7' | '4-5' | '1-3' | '0' {
  if (mmRaw === null || mmRaw === undefined || String(mmRaw).trim() === '') return '0';
  const num = Number(String(mmRaw).replace(',', '.'));
  if (Number.isNaN(num)) {
    const s = String(mmRaw).trim();
    if (s === '11-12' || s === '8-10' || s === '6-7' || s === '4-5' || s === '1-3') return s;
    return '0';
  }
  if (num >= 11) return '11-12';
  if (num >= 8) return '8-10';
  if (num >= 6) return '6-7';
  if (num >= 4) return '4-5';
  if (num >= 1) return '1-3';
  return '0';
}

export function getRankFromMmBucket(bucket: '11-12' | '8-10' | '6-7' | '4-5' | '1-3' | '0'): 'A' | 'B' | 'C' | 'D' | 'E' | 'F' {
  switch (bucket) {
    case '11-12': return 'A';
    case '8-10': return 'B';
    case '6-7': return 'C';
    case '4-5': return 'D';
    case '1-3': return 'E';
    default: return 'F';
  }
}

export function getOcBucketFromAgingDays(agingDays: number): 'OC1' | 'OC2' | 'OC3' | 'OC4' | 'OC5' {
  if (agingDays <= 90) return 'OC1';
  if (agingDays <= 180) return 'OC2';
  if (agingDays <= 270) return 'OC3';
  if (agingDays <= 365) return 'OC4';
  return 'OC5';
}

export const TYRE_SIZE_EQUIP_MAP: Array<{ pattern: RegExp; size: string; equipment: string; defaultPlan: number }> = [
  { pattern: /11\.00[\s-]*R?20/i, size: 'TYRE 11.00 R20', equipment: 'MANHAUL/SERVICE TRUCK HINO', defaultPlan: 4 },
  { pattern: /12\.00[\s-]*R?20/i, size: 'TYRE 12.00 R20', equipment: 'DUMP TRUCK/WATER TRUCK QUESTER CWE370 / SHACMAN 10 RODA', defaultPlan: 30 },
  { pattern: /12\.00[\s-]*R?24/i, size: 'TYRE 12.00 R24', equipment: 'DUMP TRUCK/FUEL TRUCK RENAULT K-RANGE / VOLVO FMX 400 / SHACMAN X3000 12-RODA', defaultPlan: 60 },
  { pattern: /14\.00[\s-]*R?24/i, size: 'TYRE 14.00 R24', equipment: 'MOTOR GRADER 120K/120NG', defaultPlan: 2 },
  { pattern: /23\.1[\s-]*R?26|23\.01[\s-]*R?26/i, size: 'TYRE 23.1 R26', equipment: 'COMPACTOR BOMAG', defaultPlan: 2 },
  { pattern: /29\.5[\s-]*R?25/i, size: 'TYRE 29.5 R25', equipment: 'ADT VOLVO A40G', defaultPlan: 4 },
  { pattern: /265[\s/-]*75[\s-]*R?16/i, size: 'TYRE 265-75 R16', equipment: 'LIGHT VEHICLE', defaultPlan: 2 },
  { pattern: /265[\s/-]*70[\s-]*R?17/i, size: 'TYRE 265-70 R17', equipment: 'LIGHT VEHICLE', defaultPlan: 2 },
  { pattern: /7\.50[\s-]*R?16/i, size: 'TYRE 7.50 R16', equipment: 'TRUCK BARANG HINO', defaultPlan: 2 },
];

export function detectTyreInfo(text: string): { size: string; equipment: string; defaultPlan: number } | null {
  for (let i = 0; i < TYRE_SIZE_EQUIP_MAP.length; i++) {
    const entry = TYRE_SIZE_EQUIP_MAP[i];
    if (entry.pattern.test(text)) {
      return { size: entry.size, equipment: entry.equipment, defaultPlan: entry.defaultPlan };
    }
  }
  return null;
}

export function isTyreItem(p?: {
  itemNumber?: string;
  description?: string;
  longDescription?: string;
  commodity?: string;
  catalogue?: string;
  materialCategoryDesc?: string;
}): boolean {
  if (!p) return false;
  const hay = [
    p.itemNumber,
    p.description,
    p.longDescription,
    p.commodity,
    p.catalogue,
    p.materialCategoryDesc,
  ]
    .filter(Boolean)
    .join(' ')
    .toUpperCase();
  if (!hay) return false;
  if (hay.includes('TYRE') || hay.includes('TIRE')) return true;
  return Boolean(detectTyreInfo(hay));
}

export function isAdBlueItem(p?: {
  itemNumber?: string;
  description?: string;
  longDescription?: string;
  commodity?: string;
  catalogue?: string;
  materialCategoryDesc?: string;
}): boolean {
  if (!p) return false;
  const itemNo = normalizeItemCode(p.itemNumber);
  if (itemNo === '1720000Z7JL200') return true;
  const hay = [
    p.itemNumber,
    p.description,
    p.longDescription,
    p.commodity,
    p.catalogue,
    p.materialCategoryDesc,
  ]
    .filter(Boolean)
    .join(' ')
    .toUpperCase();
  if (!hay) return false;
  return /\bAD\s*BLUE\b|1720000Z7JL200|\bUREA\s*DEF\b/.test(hay);
}

export function isLubricantOrOilItem(p?: {
  subinv?: string;
  catalogue?: string;
  commodity?: string;
  inventoryCatalogue?: string;
  materialCategoryDesc?: string;
  materialCategory?: string;
  description?: string;
  longDescription?: string;
  itemNumber?: string;
}): boolean {
  if (!p) return false;
  if (isAdBlueItem(p)) return false;
  if (p.subinv && normSubinv(p.subinv) === 'GST01') return true;
  const descAndItem = [p.itemNumber, p.description, p.longDescription]
    .filter(Boolean)
    .join(' ')
    .toUpperCase();
  const hay = [
    p.commodity,
    p.inventoryCatalogue,
    p.materialCategoryDesc,
    p.materialCategory,
    p.catalogue,
    descAndItem,
  ]
    .filter(Boolean)
    .join(' ')
    .toUpperCase();
  if (!hay) return false;
  // Bulk drum packaging always represents fluid/lubricant stock (never a mechanical sparepart)
  const isBulkDrum =
    /(SINOPEC|PERTAMINA|SHELL|TOTAL)-DRUM|@(178KG|180KG|200L|209L)/.test(descAndItem);
  // Exclude mechanical spareparts (filters, hoses, pumps, sensors, etc.) unless explicitly bulk drum
  if (
    !isBulkDrum &&
    /\b(FILTER|ELEMENT|HOSE|PIPE|PUMP|VALVE|SEAL|GASKET|O-RING|ORING|SENSOR|SWITCH|COOLER|TANK|CAP|BRACKET|CLAMP|PLUG|NOZZLE|GAUGE|BREATHER|GUN|FUNNEL|THERMOSTAT|RADIATOR\s*HOSE)\b/.test(
      descAndItem
    )
  ) {
    return false;
  }
  return (
    isBulkDrum ||
    hay.includes('LUBRICANT') ||
    hay.includes('FLUIDS & LUB') ||
    hay.includes('GREASE') ||
    hay.includes('PELUMAS') ||
    hay.includes('GEMUK') ||
    /\b(MEDITRAN|TURALIK|RORED|TRANSLIK|EPX-NL|T0-4|TO-4|ATF\s*III|PERTAMINA\s*ATF|HD\s*COOLANT|RADIATOR\s*COOLANT|TRACTOR\s*OIL|TRANSMIS+ION\s*FLUID)\b/.test(
      hay
    ) ||
    /\bOIL\b/.test(hay) ||
    /\bOLI\b/.test(hay)
  );
}

export function isFuelOrSolarItem(p?: {
  subinv?: string;
  tankCode?: string;
  catalogue?: string;
  commodity?: string;
  inventoryCatalogue?: string;
  materialCategoryDesc?: string;
  materialCategory?: string;
  description?: string;
  itemNumber?: string;
}): boolean {
  if (!p) return false;
  if (p.subinv && normSubinv(p.subinv) === 'FUEL') return true;
  if (p.tankCode && /^G[CF]T\d+/i.test(p.tankCode.trim())) return true;
  const hay = [
    p.commodity,
    p.inventoryCatalogue,
    p.materialCategoryDesc,
    p.materialCategory,
    p.catalogue,
    p.description,
    p.itemNumber,
  ]
    .filter(Boolean)
    .join(' ')
    .toUpperCase();
  if (!hay) return false;
  // Never misclassify spareparts like FUEL FILTER, SOLAR PANEL, FUEL PUMP, FUEL TANK, etc. as bulk Diesel/Solar
  if (
    /\b(FILTER|PUMP|HOSE|NOZZLE|INJECTOR|TANK|CAP|GAUGE|SENSOR|SEPARATOR|VALVE|PIPE|LINE|PANEL|GASKET|SEAL|ORING|BRACKET|SWITCH|RELAY|ELEMENT|KIT|ASSY|CAPACITOR|SOLENOID|PLUG|LAMP|CHARGER|INVERTER|REGULATOR|METER|STRAINER)\b/.test(
      hay
    )
  ) {
    return false;
  }
  return /\b(SOLAR|BIOSOLAR|BIO SOLAR|HSD|HIGH SPEED DIESEL|DIESEL FUEL|FUEL OIL|DEXLITE|B30|B35|B40|MINYAK SOLAR|BBM)\b/.test(
    hay
  );
}

export function computePartStockSummary(
  state: AppState,
  part: PartMaster,
  subinvTarget = 'HUBWH',
  idx = 0
): InventoryMatrixRow {
  const targetNorm = normSubinv(subinvTarget);
  const baselineEpoch = state.sohBaselineEpoch;
  const key = String(part.itemNumber).trim().toUpperCase();
  const isRowActive = part.isActive !== false;

  const startQty =
    targetNorm === 'HUBWH'
      ? Number(part.startHubwh) || 0
      : targetNorm === 'BACKLOG'
        ? Number(part.startBacklog) || 0
        : targetNorm === 'GST01'
          ? Number(part.startGst01) || 0
          : targetNorm === 'FUEL'
            ? 0
            : Number(part.startUnknown) || 0;

  const locator =
    targetNorm === 'HUBWH'
      ? part.locHubwh || '-'
      : targetNorm === 'BACKLOG'
        ? part.locBacklog || '-'
        : targetNorm === 'GST01'
          ? part.locGst01 || 'GST01'
          : targetNorm === 'FUEL'
            ? 'GCT01-GFT02'
            : 'UNKNOWN';

  let inQty = 0;
  for (let i = 0; i < state.grTransactions.length; i++) {
    const g = state.grTransactions[i];
    if (
      g.status !== 'VOID' &&
      (!baselineEpoch || (g.createdEpoch ?? 0) > baselineEpoch) &&
      String(g.itemNumber).trim().toUpperCase() === key &&
      normSubinv(g.subinv) === targetNorm
    ) {
      inQty += Number(g.qty) || 0;
    }
  }

  let outQty = 0;
  for (let i = 0; i < state.giTransactions.length; i++) {
    const g = state.giTransactions[i];
    if (
      g.status !== 'VOID' &&
      (!baselineEpoch || (g.createdEpoch ?? 0) > baselineEpoch) &&
      String(g.itemNumber).trim().toUpperCase() === key &&
      normSubinv(g.subinv) === targetNorm
    ) {
      outQty += Number(g.qty) || 0;
    }
  }

  const oracleSoh =
    targetNorm === 'HUBWH'
      ? Number(part.oracleSoh) || 0
      : targetNorm === 'BACKLOG' && part.oracleBacklogSoh !== undefined
        ? Number(part.oracleBacklogSoh) || 0
        : targetNorm === 'GST01'
          ? Number(part.oracleGst01Soh) || 0
          : startQty;
  const useOracleBaseline =
    (targetNorm === 'HUBWH' || targetNorm === 'BACKLOG' || targetNorm === 'GST01') &&
    (Boolean(state.sohBaselineEpoch) || oracleSoh > 0);
  const sohFisik = useOracleBaseline
    ? oracleSoh + inQty - outQty
    : startQty + inQty - outQty;
  const physicalFromStart = startQty + inQty - outQty;
  const discSoh = useOracleBaseline
    ? physicalFromStart - oracleSoh
    : sohFisik - oracleSoh;
  const discChek = discSoh === 0 ? 'BALANCE' : discSoh > 0 ? 'PLUS' : 'MINUS';
  const stockValue = sohFisik * (Number(part.unitValue) || 0);

  return {
    ...part,
    _idx: idx,
    consPn: getConsPN(part.itemNumber),
    cat3: getMaterialCat3(part.description),
    locator,
    startQty,
    inQty,
    outQty,
    sohFisik,
    oracleSoh,
    discSoh,
    discChek,
    stockValue,
    activeFlag: isRowActive ? 'Y' : 'N',
  };
}

export function computeInventoryMatrix(
  state: AppState,
  subinvTarget = 'HUBWH',
  includeInactive = false
): InventoryMatrixRow[] {
  const targetNorm = normSubinv(subinvTarget);
  const baselineEpoch = state.sohBaselineEpoch;

  // Single O(T) pass to pre-index GR, GI, and GST01 transaction sets
  const { gst01TxItems, otherTxItems } = buildGst01TxSets(state);
  const inByItem = new Map<string, number>();
  const outByItem = new Map<string, number>();

  for (let i = 0; i < state.grTransactions.length; i++) {
    const g = state.grTransactions[i];
    if (g.status === 'VOID') continue;
    if (baselineEpoch && (g.createdEpoch ?? 0) <= baselineEpoch) continue;
    if (normSubinv(g.subinv) !== targetNorm) continue;
    const key = String(g.itemNumber).trim().toUpperCase();
    if (key) inByItem.set(key, (inByItem.get(key) || 0) + (Number(g.qty) || 0));
  }

  for (let i = 0; i < state.giTransactions.length; i++) {
    const g = state.giTransactions[i];
    if (g.status === 'VOID') continue;
    if (baselineEpoch && (g.createdEpoch ?? 0) <= baselineEpoch) continue;
    if (normSubinv(g.subinv) !== targetNorm) continue;
    const key = String(g.itemNumber).trim().toUpperCase();
    if (key) outByItem.set(key, (outByItem.get(key) || 0) + (Number(g.qty) || 0));
  }

  const rows: InventoryMatrixRow[] = [];

  for (let idx = 0; idx < state.masterParts.length; idx++) {
    const part = state.masterParts[idx];
    const isRowActive = part.isActive !== false;
    if (!includeInactive && !isRowActive) continue;

    if (targetNorm === 'GST01') {
      if (!isPartGst01Fast(part, gst01TxItems)) continue;
    } else if (targetNorm === 'FUEL') {
      if (!isFuelOrSolarItem(part)) continue;
    } else if (targetNorm === 'HUBWH' || targetNorm === 'BACKLOG') {
      if (isPartOnlyGst01Fast(part, gst01TxItems, otherTxItems)) continue;
      if (isFuelOrSolarItem(part)) continue;
    }

    const key = String(part.itemNumber).trim().toUpperCase();
    const startQty =
      targetNorm === 'HUBWH'
        ? Number(part.startHubwh) || 0
        : targetNorm === 'BACKLOG'
          ? Number(part.startBacklog) || 0
          : targetNorm === 'GST01'
            ? Number(part.startGst01) || 0
            : targetNorm === 'FUEL'
              ? 0
              : Number(part.startUnknown) || 0;
    const locator =
      targetNorm === 'HUBWH'
        ? part.locHubwh || '-'
        : targetNorm === 'BACKLOG'
          ? part.locBacklog || '-'
          : targetNorm === 'GST01'
            ? part.locGst01 || 'GST01'
            : targetNorm === 'FUEL'
              ? 'GCT01-GFT02'
              : 'UNKNOWN';

    const inQty = inByItem.get(key) || 0;
    const outQty = outByItem.get(key) || 0;
    const oracleSoh =
      targetNorm === 'HUBWH'
        ? Number(part.oracleSoh) || 0
        : targetNorm === 'BACKLOG' && part.oracleBacklogSoh !== undefined
          ? Number(part.oracleBacklogSoh) || 0
          : targetNorm === 'GST01'
            ? Number(part.oracleGst01Soh) || 0
            : startQty;
    const useOracleBaseline =
      (targetNorm === 'HUBWH' || targetNorm === 'BACKLOG' || targetNorm === 'GST01') &&
      (Boolean(state.sohBaselineEpoch) || oracleSoh > 0);
    const sohFisik = useOracleBaseline
      ? oracleSoh + inQty - outQty
      : startQty + inQty - outQty;
    const physicalFromStart = startQty + inQty - outQty;
    const discSoh = useOracleBaseline
      ? physicalFromStart - oracleSoh
      : sohFisik - oracleSoh;
    const discChek = discSoh === 0 ? 'BALANCE' : discSoh > 0 ? 'PLUS' : 'MINUS';
    const stockValue = sohFisik * (Number(part.unitValue) || 0);

    rows.push({
      ...part,
      _idx: idx,
      consPn: getConsPN(part.itemNumber),
      cat3: getMaterialCat3(part.description),
      locator,
      startQty,
      inQty,
      outQty,
      sohFisik,
      oracleSoh,
      discSoh,
      discChek,
      stockValue,
      activeFlag: isRowActive ? 'Y' : 'N',
    });
  }

  return rows;
}
