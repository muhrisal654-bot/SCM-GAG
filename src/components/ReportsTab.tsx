import React, { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import type { AppState, GITransaction, GRTransaction, PRGRItem, PartMaster, UserAccount } from '../types/warehouse';
import { Presentation } from 'lucide-react';
import { normSubinv } from '../data/defaults';
import { executePrintDocument } from '../utils/printHelper';
import { MultiSelectDropdown } from './MultiSelectDropdown';
import { PptExportModal } from './PptExportModal';
import { SignatureStamp } from './SignatureStamp';

interface ReportsTabProps {
  appState: AppState;
  currentUser: UserAccount | null;
  showToast: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

function getPeriodBounds(
  periodType: 'DAILY' | 'WEEKLY' | 'MONTHLY' | 'YEARLY',
  selectedDate: string
): { start: string; end: string } {
  const clean = /^\d{4}-\d{2}-\d{2}$/.test(selectedDate) ? selectedDate : new Date().toISOString().slice(0, 10);
  if (periodType === 'DAILY') return { start: clean, end: clean };
  if (periodType === 'WEEKLY') {
    const [y, m, d] = clean.split('-').map((n) => parseInt(n, 10));
    const dt = new Date(Date.UTC(y, m - 1, d));
    const day = dt.getUTCDay();
    const diffToMon = day === 0 ? -6 : 1 - day;
    const mon = new Date(dt);
    mon.setUTCDate(dt.getUTCDate() + diffToMon);
    const sun = new Date(mon);
    sun.setUTCDate(mon.getUTCDate() + 6);
    return { start: mon.toISOString().slice(0, 10), end: sun.toISOString().slice(0, 10) };
  }
  if (periodType === 'MONTHLY') {
    const ym = clean.slice(0, 7);
    const [y, m] = ym.split('-').map((n) => parseInt(n, 10));
    const lastDay = new Date(Date.UTC(y, m, 0)).getUTCDate();
    return { start: `${ym}-01`, end: `${ym}-${String(lastDay).padStart(2, '0')}` };
  }
  const yr = clean.slice(0, 4);
  return { start: `${yr}-01-01`, end: `${yr}-12-31` };
}

function formatNumCommaDecimal(n: number, decimals = 2): string {
  const val = Number(n) || 0;
  return val.toLocaleString('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

function formatUnitCostDisplay(n: number): string {
  const val = Number(n) || 0;
  const hasDecimals = Math.abs(val - Math.round(val)) > 0.001;
  return val.toLocaleString('id-ID', {
    minimumFractionDigits: hasDecimals ? 2 : 0,
    maximumFractionDigits: 2,
  });
}

function formatRupiahComma(n: number): string {
  const val = Number(n) || 0;
  return (
    'Rp' +
    val.toLocaleString('id-ID', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    })
  );
}

function formatUsDateTime(isoDate: string, epoch?: number): string {
  if (epoch) {
    const d = new Date(epoch);
    const mm = d.getMonth() + 1;
    const dd = d.getDate();
    const yyyy = d.getFullYear();
    const time = d.toLocaleTimeString('en-US', { hour12: true });
    return `${mm}/${dd}/${yyyy} ${time}`;
  }
  const parts = (isoDate || '').split('-');
  if (parts.length === 3) {
    return `${parseInt(parts[1], 10)}/${parseInt(parts[2], 10)}/${parts[0]}`;
  }
  return isoDate || '-';
}

function formatStampDate(isoDate?: string): string {
  if (isoDate && /^\d{4}-\d{2}-\d{2}$/.test(isoDate)) {
    const [y, m, d] = isoDate.split('-').map((n) => parseInt(n, 10));
    const dt = new Date(Date.UTC(y, m - 1, d));
    return dt.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', timeZone: 'UTC' }).replace(/ /g, '-');
  }
  return new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }).replace(/ /g, '-');
}

export const ReportsTab: React.FC<ReportsTabProps> = ({ appState, currentUser, showToast }) => {
  const [reportType, setReportType] = useState<'GR' | 'GI'>('GI');
  const [periodType, setPeriodType] = useState<'DAILY' | 'WEEKLY' | 'MONTHLY' | 'YEARLY'>('DAILY');
  const [selectedDate, setSelectedDate] = useState(() => appState.sohSyncDate || new Date().toISOString().slice(0, 10));
  const [selectedSubinvs, setSelectedSubinvs] = useState<string[]>([]);
  const [selectedDepts, setSelectedDepts] = useState<string[]>([]);
  const [selectedPics, setSelectedPics] = useState<string[]>([]);
  const [sigDisplayMode, setSigDisplayMode] = useState<'AUTO' | 'QR' | 'IMAGE'>('AUTO');
  const [pptModalOpen, setPptModalOpen] = useState(false);

  // Locked Creator = Logged-in account
  const createdByName = (currentUser?.name || appState.signatories?.createdBy || 'OPERATOR WAREHOUSE').toUpperCase();
  const createdByRole = currentUser?.role || 'Storeman';

  // Checked By = Selectable from PIC Warehouse list
  const [checkedByName, setCheckedByName] = useState(
    () => appState.signatories?.checkedBy || appState.warehouseStaff[0] || 'THULIE G.'
  );

  // Acknowledged By = Selectable from HOD & Supervisor accounts
  const hodSupervisorUsers = useMemo(() => {
    return appState.users.filter((u) => {
      const r = String(u.role || '').toUpperCase();
      return r === 'HEAD OF DEPARTMENT' || r === 'SUPERVISOR' || r === 'FOREMAN';
    });
  }, [appState.users]);

  const [acknowledgedByName, setAcknowledgedByName] = useState(() => {
    const r = String(currentUser?.role || '').toUpperCase();
    if (r === 'HEAD OF DEPARTMENT' || r === 'SUPERVISOR') {
      return currentUser!.name;
    }
    return appState.signatories?.acknowledgedBy || hodSupervisorUsers[0]?.name || 'NOVI HERYANTO';
  });

  useEffect(() => {
    const r = String(currentUser?.role || '').toUpperCase();
    if ((r === 'HEAD OF DEPARTMENT' || r === 'SUPERVISOR') && currentUser?.name) {
      setAcknowledgedByName(currentUser.name);
    }
  }, [currentUser]);

  const periodBounds = useMemo(() => getPeriodBounds(periodType, selectedDate), [periodType, selectedDate]);

  // O(1) lookup maps for fast report enrichment
  const partMap = useMemo(() => {
    const map = new Map<string, PartMaster>();
    appState.masterParts.forEach((p) => {
      const k = String(p.itemNumber || '').trim().toUpperCase();
      if (k) map.set(k, p);
    });
    return map;
  }, [appState.masterParts]);

  const prgrMap = useMemo(() => {
    const byPoItem = new Map<string, PRGRItem>();
    const byMsrItem = new Map<string, PRGRItem>();
    const byPo = new Map<string, PRGRItem>();
    appState.prgrList.forEach((r) => {
      const po = String(r.poNumber || '').trim().toUpperCase();
      const msr = String(r.msrNumber || '').trim().toUpperCase();
      const item = String(r.itemNumber || '').trim().toUpperCase();
      if (po && item) byPoItem.set(`${po}|${item}`, r);
      if (msr && item) byMsrItem.set(`${msr}|${item}`, r);
      if (po && !byPo.has(po)) byPo.set(po, r);
    });
    return { byPoItem, byMsrItem, byPo };
  }, [appState.prgrList]);

  const userByName = useMemo(() => {
    const map = new Map<string, UserAccount>();
    appState.users.forEach((u) => {
      map.set(u.name.trim().toUpperCase(), u);
    });
    return map;
  }, [appState.users]);

  const filteredData = useMemo(() => {
    const list = reportType === 'GI' ? appState.giTransactions : appState.grTransactions;
    return list.filter((g) => {
      if (g.status === 'VOID') return false;
      const sub = normSubinv(g.subinv);
      if (selectedSubinvs.length > 0 && !selectedSubinvs.includes(sub)) return false;
      if (selectedDepts.length > 0 && !selectedDepts.includes(g.dept)) return false;
      if (selectedPics.length > 0 && !selectedPics.includes((g.prosesBy || '').trim().toUpperCase())) return false;
      const d = g.date || '';
      return d >= periodBounds.start && d <= periodBounds.end;
    });
  }, [
    appState.giTransactions,
    appState.grTransactions,
    reportType,
    periodBounds,
    selectedSubinvs,
    selectedDepts,
    selectedPics,
  ]);

  const giRowsFormatted = useMemo(() => {
    if (reportType !== 'GI') return [];
    return (filteredData as GITransaction[]).map((g, idx) => {
      const part = partMap.get(String(g.itemNumber || '').trim().toUpperCase());
      const unitPrice = part ? Number(part.unitValue) || 0 : 0;
      const qty = Number(g.qty) || 0;
      const totalPrice = qty * unitPrice;
      const equipNo = (g.equipNumber || g.equipCode || '').trim();
      const hasEquip = equipNo !== '' && equipNo !== '-';
      const txType =
        g.transactionType ||
        (hasEquip ? 'Work in Process Material Issue' : 'Movement Request Issue');
      return {
        no: idx + 1,
        businessUnit: 'SMA_GAG',
        ioCode: 'C0013W1',
        itemNumber: g.itemNumber,
        itemDescription: g.description,
        quantity: qty,
        uom: g.uom || part?.uom || 'Ea',
        unitPrice,
        totalPrice,
        subinventory: normSubinv(g.subinv),
        transactionDate: formatUsDateTime(g.date, g.createdEpoch),
        transactionType: txType,
        msrNumber: g.docNumber || '',
        woNumber: g.woNumber || (hasEquip && g.equipNumber !== 'GENERAL' ? `WO-GAG-${String(g.docNumber || '').slice(-5) || idx + 1}` : ''),
        department: g.dept || '',
        equipmentNo: equipNo === '-' ? '' : equipNo,
      };
    });
  }, [filteredData, reportType, partMap]);

  const grRowsFormatted = useMemo(() => {
    if (reportType !== 'GR') return [];
    return (filteredData as GRTransaction[]).map((g, idx) => {
      const itemKey = String(g.itemNumber || '').trim().toUpperCase();
      const poKey = String(g.poNumber || '').trim().toUpperCase();
      const msrKey = String(g.msrNumber || '').trim().toUpperCase();
      const part = partMap.get(itemKey);
      const prMatch =
        prgrMap.byPoItem.get(`${poKey}|${itemKey}`) ||
        prgrMap.byMsrItem.get(`${msrKey}|${itemKey}`) ||
        prgrMap.byPo.get(poKey);

      const qty = Number(g.qty) || 0;
      const fallbackUnit = (prMatch ? Number(prMatch.unitCost) : 0) || (part ? Number(part.unitValue) : 0);
      const storedTotal = Number(g.price) || 0;
      const valueReceive = storedTotal > 0 ? storedTotal : qty * fallbackUnit;
      const unitPrice = qty > 0 && valueReceive > 0 ? valueReceive / qty : fallbackUnit;

      return {
        no: idx + 1,
        businessUnit: 'SMA_GAG',
        io: 'C0013W1',
        receiveDate: g.date,
        itemNumber: g.itemNumber,
        itemDescription: g.description,
        quantity: qty,
        uom: g.uom || part?.uom || 'Ea',
        unitPrice,
        valueReceive,
        currency: 'IDR',
        supplier: g.supplier || prMatch?.supplier || '-',
        msrNumber: g.msrNumber === '-' ? '' : g.msrNumber || '',
        priority: g.priority || prMatch?.priority || '',
        department: g.dept || prMatch?.dept || '',
        equipment: g.equipment || prMatch?.equip || '',
        poNumber: g.poNumber || '',
        receiptNumber: g.receiptNumber || prMatch?.receiptNumber || (g.suratJalan !== '-' ? g.suratJalan : '') || '',
        subinventory: normSubinv(g.subinv),
        destinationType: 'INVENTORY',
      };
    });
  }, [filteredData, reportType, partMap, prgrMap]);

  const totalValue = useMemo(() => {
    if (reportType === 'GI') {
      return giRowsFormatted.reduce((sum, r) => sum + r.totalPrice, 0);
    }
    return grRowsFormatted.reduce((sum, r) => sum + r.valueReceive, 0);
  }, [reportType, giRowsFormatted, grRowsFormatted]);

  const subinvOptions = [
    { value: 'HUBWH', label: 'HUBWH' },
    { value: 'BACKLOG', label: 'BACKLOG' },
    { value: 'GST01', label: 'GST01' },
  ];

  const deptOptions = useMemo(() => {
    const set = new Set(
      [...appState.giTransactions, ...appState.grTransactions].map((x) => x.dept).filter(Boolean)
    );
    return Array.from(set).map((d) => ({ value: d, label: d }));
  }, [appState.giTransactions, appState.grTransactions]);

  const picOptions = useMemo(() => {
    const set = new Set(
      [
        ...appState.warehouseStaff,
        ...appState.giTransactions.map((x) => x.prosesBy),
        ...appState.grTransactions.map((x) => x.prosesBy),
      ]
        .map((s) => String(s || '').trim().toUpperCase())
        .filter(Boolean)
    );
    return Array.from(set).map((p) => ({ value: p, label: p }));
  }, [appState.warehouseStaff, appState.giTransactions, appState.grTransactions]);

  const checkerUser = userByName.get(checkedByName.trim().toUpperCase());
  const approverUser = userByName.get(acknowledgedByName.trim().toUpperCase());
  const stampDateLabel = formatStampDate(selectedDate);

  const handlePrint = () => {
    const title =
      reportType === 'GI'
        ? `Material Issued by Date (${periodBounds.start} - ${periodBounds.end})`
        : `Receiving Report (${periodBounds.start} - ${periodBounds.end})`;

    executePrintDocument({
      targetSelector: '#printable-official-reports',
      documentTitle: title,
      onBlockedInPreview: () => {
        showToast(
          'Browser Preview memblokir dialog cetak langsung. Gunakan hasil Publish atau tab cetak langsung.',
          'info'
        );
      },
    });
  };

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    if (reportType === 'GI') {
      const sheetRows = giRowsFormatted.map((r) => ({
        No: r.no,
        'Business Unit': r.businessUnit,
        'IO Code': r.ioCode,
        'Item Number': r.itemNumber,
        'Item Description': r.itemDescription,
        Quantity: r.quantity,
        UoM: r.uom,
        'Unit Price': r.unitPrice,
        'Total Price': r.totalPrice,
        Subinventory: r.subinventory,
        'Transaction Date': r.transactionDate,
        'Transaction Type': r.transactionType,
        'MSR Number': r.msrNumber,
        'WO Number': r.woNumber,
        Department: r.department,
        'Equipment No': r.equipmentNo,
      }));
      const ws = XLSX.utils.json_to_sheet(sheetRows);
      XLSX.utils.book_append_sheet(wb, ws, 'Material Issued by Date');
      XLSX.writeFile(wb, `Material_Issued_by_Date_${periodBounds.start}_${periodBounds.end}.xlsx`);
    } else {
      const sheetRows = grRowsFormatted.map((r) => ({
        No: r.no,
        'Business Unit': r.businessUnit,
        IO: r.io,
        'Receive Date': r.receiveDate,
        'Item Number': r.itemNumber,
        'Item Description': r.itemDescription,
        Quantity: r.quantity,
        UoM: r.uom,
        'Unit Price': r.unitPrice,
        'Value Receive': r.valueReceive,
        Currency: r.currency,
        Supplier: r.supplier,
        'MSR Number': r.msrNumber,
        Priority: r.priority,
        Department: r.department,
        Equipment: r.equipment,
        'PO Number': r.poNumber,
        'Receipt Number': r.receiptNumber,
        Subinventory: r.subinventory,
        'Destination Type': r.destinationType,
      }));
      const ws = XLSX.utils.json_to_sheet(sheetRows);
      XLSX.utils.book_append_sheet(wb, ws, 'Receiving Report');
      XLSX.writeFile(wb, `Receiving_Report_${periodBounds.start}_${periodBounds.end}.xlsx`);
    }
    showToast(`File Excel ${reportType === 'GI' ? 'Material Issued' : 'Receiving Report'} berhasil diunduh!`, 'success');
  };

  return (
    <div className="space-y-6">
      {/* Control Toolbar (No Print) */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4 no-print">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-extrabold text-slate-900">
              Report GR &amp; GI (Harian, Mingguan, Bulanan, Tahunan)
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Format Oracle resmi (<strong className="text-amber-700">Material Issued by Date</strong> &amp; <strong className="text-emerald-700">Receiving Report</strong>) lengkap dengan Tanda Tangan Otomatis.
            </p>
          </div>
          <div className="flex flex-wrap gap-2">
            <button
              type="button"
              onClick={() => setPptModalOpen(true)}
              className="inline-flex items-center gap-1.5 min-h-[40px] px-4 rounded-xl bg-amber-600 hover:bg-amber-500 text-white font-extrabold text-xs shadow"
            >
              <Presentation className="w-4 h-4" />
              <span>Export PPT (.pptx)</span>
            </button>
            <button
              type="button"
              onClick={handleExportExcel}
              className="min-h-[40px] px-4 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-xs shadow"
            >
              Download Excel (.xlsx)
            </button>
            <button
              type="button"
              onClick={handlePrint}
              className="min-h-[40px] px-4 rounded-xl bg-[#0b6bcb] hover:bg-[#0959a8] text-white font-extrabold text-xs shadow"
            >
              Cetak / Print PDF Report
            </button>
          </div>
        </div>

        {/* Filter Row */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-3 bg-slate-50 border border-slate-200 rounded-xl p-4">
          <div>
            <label className="block text-[11px] font-bold text-slate-500 mb-1">Jenis Report</label>
            <select
              value={reportType}
              onChange={(e) => setReportType(e.target.value as 'GR' | 'GI')}
              className="w-full min-h-[40px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 font-bold"
            >
              <option value="GI">Material Issued (GI Report)</option>
              <option value="GR">Receiving Report (GR Report)</option>
            </select>
          </div>

          <div>
            <label className="block text-[11px] font-bold text-slate-500 mb-1">Periode</label>
            <select
              value={periodType}
              onChange={(e) => setPeriodType(e.target.value as 'DAILY' | 'WEEKLY' | 'MONTHLY' | 'YEARLY')}
              className="w-full min-h-[40px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 font-bold"
            >
              <option value="DAILY">Harian (Daily)</option>
              <option value="WEEKLY">Mingguan (Weekly)</option>
              <option value="MONTHLY">Bulanan (Monthly)</option>
              <option value="YEARLY">Tahunan (Yearly)</option>
            </select>
          </div>

          <div>
            <label className="block text-[11px] font-bold text-slate-500 mb-1">Tanggal Acuan</label>
            <input
              type="date"
              value={selectedDate}
              onChange={(e) => setSelectedDate(e.target.value)}
              className="w-full min-h-[40px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 font-semibold"
            />
          </div>

          <div>
            <MultiSelectDropdown
              label="Subinventory"
              options={subinvOptions}
              selectedValues={selectedSubinvs}
              onChange={setSelectedSubinvs}
            />
          </div>

          <div>
            <MultiSelectDropdown
              label="Departemen"
              options={deptOptions}
              selectedValues={selectedDepts}
              onChange={setSelectedDepts}
            />
          </div>

          <div>
            <MultiSelectDropdown
              label="PIC Warehouse"
              options={picOptions}
              selectedValues={selectedPics}
              onChange={setSelectedPics}
            />
          </div>
        </div>

        {/* Signatories Bar (Role-Locked + Dropdowns) */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 bg-slate-50 border border-slate-200 rounded-xl p-4">
          <div>
            <label className="block text-[11px] font-bold text-slate-500 mb-1">
              Create by. (Terkunci Akun Login)
            </label>
            <input
              type="text"
              readOnly
              value={`${createdByName} — ${createdByRole}`}
              className="w-full min-h-[38px] bg-slate-50 border border-amber-300 rounded-xl px-3 text-xs text-amber-700 font-bold cursor-not-allowed"
            />
          </div>

          <div>
            <label className="block text-[11px] font-bold text-slate-500 mb-1">
              Checked By. (Daftar PIC Warehouse)
            </label>
            <select
              value={checkedByName}
              onChange={(e) => setCheckedByName(e.target.value)}
              className="w-full min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 font-bold uppercase"
            >
              {Array.from(
                new Set([
                  ...appState.warehouseStaff,
                  ...(checkedByName ? [checkedByName] : []),
                ])
              ).map((pic) => (
                <option key={pic} value={pic}>
                  {pic}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-[11px] font-bold text-slate-500 mb-1">
              Acknowledged By. (HOD / Supervisor)
            </label>
            <select
              value={acknowledgedByName}
              onChange={(e) => setAcknowledgedByName(e.target.value)}
              className="w-full min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 font-bold uppercase"
            >
              {hodSupervisorUsers.map((u) => (
                <option key={u.username} value={u.name}>
                  {u.name} ({u.role})
                </option>
              ))}
              {!hodSupervisorUsers.some(
                (u) => u.name.toUpperCase() === acknowledgedByName.toUpperCase()
              ) &&
                acknowledgedByName && (
                  <option value={acknowledgedByName}>{acknowledgedByName}</option>
                )}
            </select>
          </div>

          <div>
            <label className="block text-[11px] font-bold text-slate-500 mb-1">
              Tampilan Tanda Tangan
            </label>
            <select
              value={sigDisplayMode}
              onChange={(e) => setSigDisplayMode(e.target.value as 'AUTO' | 'QR' | 'IMAGE')}
              className="w-full min-h-[38px] bg-white border border-slate-300 rounded-xl px-3 text-xs text-slate-900 font-bold"
            >
              <option value="AUTO">Otomatis (TTD Terdaftar / QR)</option>
              <option value="QR">QR Approval Stamp</option>
              <option value="IMAGE">Gambar TTD Akun</option>
            </select>
          </div>
        </div>
      </div>

      {/* PRINTABLE OFFICIAL REPORT SHEET MATCHING ATTACHED ORACLE/EXCEL FORMATS */}
      <div
        id="printable-official-reports"
        className="bg-white text-black border border-slate-300 rounded-xl shadow-md p-5 sm:p-7 space-y-3"
      >
        {/* Top-Left Exact Title Block */}
        <div>
          <h3 className="text-lg font-extrabold text-black leading-tight">
            {reportType === 'GI' ? 'Material Issued by Date' : 'Receiving Report'}
          </h3>
          <div className="text-xs font-medium text-black mt-0.5">
            Periodical Date: {periodBounds.start} - {periodBounds.end}
          </div>
        </div>

        {/* Exact Blue Header Table */}
        <div className="overflow-x-auto">
          {reportType === 'GI' ? (
            <table className="report-blue-table w-full border-collapse border border-black text-[10px] leading-tight">
              <thead>
                <tr style={{ backgroundColor: '#5b9bd5', color: '#000000' }}>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">No</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Business Unit</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">IO Code</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Item Number</th>
                  <th className="border border-black py-1.5 px-2 text-center font-bold whitespace-nowrap">Item Description</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Quantity</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">UoM</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Unit Price</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Total Price</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Subinventory</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Transaction Date</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Transaction Type</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">MSR Number</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">WO Number</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Department</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Equipment No</th>
                </tr>
              </thead>
              <tbody>
                {giRowsFormatted.length === 0 ? (
                  <tr>
                    <td colSpan={16} className="border border-black py-6 text-center text-slate-600">
                      Tidak ada transaksi Material Issued (GI) pada periode {periodBounds.start} - {periodBounds.end}.
                    </td>
                  </tr>
                ) : (
                  giRowsFormatted.map((r) => (
                    <tr key={`gi-${r.no}-${r.itemNumber}`}>
                      <td className="border border-black py-1 px-1.5 text-center">{r.no}</td>
                      <td className="border border-black py-1 px-1.5 text-center whitespace-nowrap">{r.businessUnit}</td>
                      <td className="border border-black py-1 px-1.5 text-center whitespace-nowrap">{r.ioCode}</td>
                      <td className="border border-black py-1 px-1.5 font-mono whitespace-nowrap">{r.itemNumber}</td>
                      <td className="border border-black py-1 px-1.5 min-w-[160px]">{r.itemDescription}</td>
                      <td className="border border-black py-1 px-1.5 text-center font-mono">{r.quantity}</td>
                      <td className="border border-black py-1 px-1.5 text-center">{r.uom}</td>
                      <td className="border border-black py-1 px-1.5 text-right font-mono whitespace-nowrap">
                        {formatUnitCostDisplay(r.unitPrice)}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-right font-mono whitespace-nowrap">
                        {formatNumCommaDecimal(r.totalPrice)}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-center">{r.subinventory}</td>
                      <td className="border border-black py-1 px-1.5 text-center font-mono whitespace-nowrap">
                        {r.transactionDate}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-center whitespace-nowrap">
                        {r.transactionType}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-center font-mono whitespace-nowrap">
                        {r.msrNumber}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-center font-mono whitespace-nowrap">
                        {r.woNumber}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-center font-semibold">{r.department}</td>
                      <td className="border border-black py-1 px-1.5 text-center font-mono whitespace-nowrap">
                        {r.equipmentNo}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
              <tfoot>
                <tr>
                  <td colSpan={8} className="border border-black py-1 px-2 text-right font-extrabold">
                    TOTAL VALUE
                  </td>
                  <td className="border border-black py-1 px-1.5 text-right font-extrabold font-mono whitespace-nowrap">
                    {formatRupiahComma(totalValue)}
                  </td>
                  <td colSpan={7} className="border border-black py-1 px-1.5" />
                </tr>
              </tfoot>
            </table>
          ) : (
            <table className="report-blue-table w-full border-collapse border border-black text-[10px] leading-tight">
              <thead>
                <tr style={{ backgroundColor: '#5b9bd5', color: '#000000' }}>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">No</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Business Unit</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">IO</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Receive Date</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Item Number</th>
                  <th className="border border-black py-1.5 px-2 text-center font-bold whitespace-nowrap">Item Description</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Quantity</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">UoM</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Unit Price</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Value Receive</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Currency</th>
                  <th className="border border-black py-1.5 px-2 text-center font-bold whitespace-nowrap">Supplier</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">MSR Number</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Priority</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Department</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Equipment</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">PO Number</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Receipt Number</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Subinventory</th>
                  <th className="border border-black py-1.5 px-1.5 text-center font-bold whitespace-nowrap">Destination Type</th>
                </tr>
              </thead>
              <tbody>
                {grRowsFormatted.length === 0 ? (
                  <tr>
                    <td colSpan={20} className="border border-black py-6 text-center text-slate-600">
                      Tidak ada transaksi Goods Receive (GR) pada periode {periodBounds.start} - {periodBounds.end}.
                    </td>
                  </tr>
                ) : (
                  grRowsFormatted.map((r) => (
                    <tr key={`gr-${r.no}-${r.itemNumber}`}>
                      <td className="border border-black py-1 px-1.5 text-center">{r.no}</td>
                      <td className="border border-black py-1 px-1.5 text-center whitespace-nowrap">{r.businessUnit}</td>
                      <td className="border border-black py-1 px-1.5 text-center whitespace-nowrap">{r.io}</td>
                      <td className="border border-black py-1 px-1.5 text-center font-mono whitespace-nowrap">
                        {r.receiveDate}
                      </td>
                      <td className="border border-black py-1 px-1.5 font-mono whitespace-nowrap">{r.itemNumber}</td>
                      <td className="border border-black py-1 px-1.5 min-w-[160px]">{r.itemDescription}</td>
                      <td className="border border-black py-1 px-1.5 text-center font-mono">{r.quantity}</td>
                      <td className="border border-black py-1 px-1.5 text-center">{r.uom}</td>
                      <td className="border border-black py-1 px-1.5 text-right font-mono whitespace-nowrap">
                        {formatNumCommaDecimal(r.unitPrice)}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-right font-mono whitespace-nowrap">
                        {formatNumCommaDecimal(r.valueReceive)}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-center">{r.currency}</td>
                      <td className="border border-black py-1 px-1.5 whitespace-nowrap">{r.supplier}</td>
                      <td className="border border-black py-1 px-1.5 text-center font-mono whitespace-nowrap">
                        {r.msrNumber}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-center">{r.priority}</td>
                      <td className="border border-black py-1 px-1.5 text-center font-semibold">{r.department}</td>
                      <td className="border border-black py-1 px-1.5 text-center font-mono whitespace-nowrap">
                        {r.equipment}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-center font-mono whitespace-nowrap">
                        {r.poNumber}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-center font-mono whitespace-nowrap">
                        {r.receiptNumber}
                      </td>
                      <td className="border border-black py-1 px-1.5 text-center">{r.subinventory}</td>
                      <td className="border border-black py-1 px-1.5 text-center whitespace-nowrap">
                        {r.destinationType}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
              <tfoot>
                <tr>
                  <td colSpan={9} className="border border-black py-1 px-2 text-right font-extrabold">
                    TOTAL VALUE
                  </td>
                  <td className="border border-black py-1 px-1.5 text-right font-extrabold font-mono whitespace-nowrap">
                    {formatRupiahComma(totalValue)}
                  </td>
                  <td colSpan={10} className="border border-black py-1 px-1.5" />
                </tr>
              </tfoot>
            </table>
          )}
        </div>

        {/* Exact Outer Bordered 3-Column Signature Box */}
        <div className="report-sig-box border border-black grid grid-cols-1 sm:grid-cols-3 gap-4 py-3 px-4">
          <div className="flex flex-col items-center justify-center">
            <SignatureStamp
              heading="Create by."
              name={createdByName}
              roleLabel={createdByRole}
              dateLabel={stampDateLabel}
              signatureUrl={currentUser?.signatureUrl}
              autoNote="Auto-approved as the document creator"
              mode={sigDisplayMode}
            />
          </div>
          <div className="flex flex-col items-center justify-center">
            <SignatureStamp
              heading="Checked By."
              name={checkedByName}
              roleLabel={checkerUser?.role || 'Warehouse / Supervisor Logistik'}
              dateLabel={stampDateLabel}
              signatureUrl={checkerUser?.signatureUrl}
              autoNote="Verified & checked by PIC Warehouse"
              mode={sigDisplayMode}
            />
          </div>
          <div className="flex flex-col items-center justify-center">
            <SignatureStamp
              heading="Acknowledged By."
              name={acknowledgedByName}
              roleLabel={approverUser?.role || 'HOD SCM SITE'}
              dateLabel={stampDateLabel}
              signatureUrl={approverUser?.signatureUrl}
              autoNote="Acknowledged by HOD / Supervisor"
              mode={sigDisplayMode}
            />
          </div>
        </div>
      </div>

      <PptExportModal
        open={pptModalOpen}
        onClose={() => setPptModalOpen(false)}
        appState={appState}
        currentUser={currentUser}
        showToast={showToast}
      />
    </div>
  );
};
