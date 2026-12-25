import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';

export interface GuideSection {
  no: string;
  title: string;
  summary: string;
  steps: string[];
  formulas?: Array<{ name: string; formula: string; note: string }>;
}

export const GO_LIVE_GUIDE_SECTIONS: GuideSection[] = [
  {
    no: '01',
    title: 'Akses Login, Hak Akses Role & Keamanan Sesi',
    summary:
      'Setiap personel wajib masuk menggunakan akun pribadi (Username & Password). Akses menu dan tombol edit disesuaikan dengan peran kerja masing-masing.',
    steps: [
      'Buka aplikasi SCM Site GAG melalui browser (Chrome/Edge disarankan).',
      'Masukkan Username dan Password pribadi yang terdaftar oleh Admin Server.',
      'Sistem otomatis keluar jika browser ditutup (sessionStorage) atau tidak ada interaksi selama 1 jam penuh (idle timeout).',
      'Role VIEWER hanya dapat melihat data, filter, export Excel/PPT, dan mencetak laporan (tidak dapat input/hapus/upload).',
      'Seluruh aksi penting (input GR/GI, upload SOH, void, reset data) tercatat otomatis di Audit Log terpusat.',
    ],
  },
  {
    no: '02',
    title: 'Persiapan Go-Live & Reset Data Terpusat',
    summary:
      'Sebelum mulai transaksi Go-Live nyata, Admin Server dapat mengosongkan seluruh data uji coba hanya dengan satu klik dari PC Admin.',
    steps: [
      'Masuk sebagai Admin Server lalu buka menu "Admin & Cloud".',
      'Klik tombol "Reset Data Bisnis ke 0" untuk mengosongkan stok, PR-GR, GI, GR, Tanda Terima, Karyawan, Equipment, Readiness, Tyre, Lubricant, dan Fuel.',
      'Saat reset dijalankan, server mengirim penanda reset ke seluruh perangkat lain (PC/HP) agar cache IndexedDB & localStorage otomatis dibersihkan tanpa perlu hapus cache manual.',
      'Setelah data benar-benar kosong, unggah file master final (Data Master, Karyawan, Equipment, SOH Oracle, PR-GR) sebagai baseline resmi Go-Live.',
    ],
  },
  {
    no: '03',
    title: 'Aturan Sumber SOH Aktif (Oracle SOH + GR/GI Harian)',
    summary:
      'Sumber utama Stock On Hand (SOH) untuk seluruh analisis Spare Part adalah SOH Oracle yang Anda upload terakhir, ditambah Goods Receive (GR) dan dikurangi Goods Issue (GI) harian sesudah tanggal upload.',
    steps: [
      'Subinventory HUBWH dan BACKLOG digabung sebagai SOH Active Site GAG pada Overview, Inventory Value, dan Quadrant/Aging.',
      'Subinventory GST01 (Oli/Lubricant/Grease) dan modul Fuel (GCT/GFT) dipisahkan secara ketat agar tidak mencemari KPI Spare Part.',
      'Setiap kali Anda mengunggah file SOH Oracle terbaru, sistem otomatis memperbarui sohBaselineEpoch sehingga hanya GR/GI yang diinput setelah upload tersebut yang ikut dihitung.',
      'Readiness Item List, Material Movement, Tyre Monitoring, dan Healthcare Aging otomatis mengikuti SOH Oracle aktif + mutasi GR/GI harian.',
    ],
    formulas: [
      {
        name: 'SOH Aktif (HUBWH / BACKLOG / GST01)',
        formula: 'SOH Oracle Upload + GR Harian Pasca-Upload − GI Harian Pasca-Upload',
        note: 'Menjadi acuan tunggal Overview, Quadrant Aging, dan Readiness.',
      },
      {
        name: 'Discrepancy Audit (DISC)',
        formula: '(Start Qty + GR − GI) − SOH Oracle',
        note: 'Tetap disimpan untuk audit selisih terhadap Stock Awal Tahun.',
      },
    ],
  },
  {
    no: '04',
    title: 'Urutan Upload Excel Master & Transaksi Harian',
    summary:
      'Lakukan upload melalui menu "Bulk Upload / Export" sesuai urutan agar relasi antar part, unit, dan PO terbaca sempurna.',
    steps: [
      'Langkah 1: Upload Master Karyawan (ID SMAG, ID SMA, Nama, Dept) & Master Equipment.',
      'Langkah 2: Upload Item Master (DATA_MASTER 31 kolom) untuk melengkapi Commodity, Rank, MM, Aging Last GR.',
      'Langkah 3: Upload SOH SYSTEM (Oracle) — tentukan tanggal sync agar baseline tercatat rapi.',
      'Langkah 4: Upload PR-GR / PO OPEN (66 kolom) untuk mengaktifkan Lead Time SLA & PO Open.',
      'Harian: Gunakan menu Goods Receive (GR), Goods Issued (GI), dan Tanda Terima untuk pencatatan harian. Setiap GR aktif langsung menambah SOH Aktif dan menutup sisa PO Open.',
    ],
  },
  {
    no: '05',
    title: 'Overview KPI, Quadrant Aging & Lead Time SLA (P1–P11)',
    summary:
      'Memantau kesehatan stok Site GAG, aging stok mati, dan pencapaian pengiriman PO berdasarkan prioritas.',
    steps: [
      'Overview KPI menampilkan SKU aktif (HUBWH + BACKLOG), Total SOH, Inventory Value, Discrepancy Risk, Inbound In-Transit, serta Top 10 ABC.',
      'Healthcare Aging (RANK × MM × OC1–OC5) mengelompokkan valuasi stok berdasarkan frekuensi gerak bulanan (MM) dan umur sejak Last GR (OC1: 1–3 bln s/d OC5: >12 bln).',
      'Lead Time GR membandingkan Actual Lead Time terhadap target tiap prioritas (P1–P11) dengan status ACHIEVE / NOT ACHIEVE.',
      'PO Open hanya menghitung PO berstatus aktif (tidak termasuk CLOSED atau CANCELED).',
    ],
    formulas: [
      { name: 'MM Bucket & RANK', formula: 'A: 11–12 | B: 8–10 | C: 6–7 | D: 4–5 | E: 1–3 | F: 0', note: 'Sesuai rumus IFS Excel.' },
      { name: 'Aging OC Bucket', formula: 'OC1≤90hr | OC2≤180hr | OC3≤270hr | OC4≤365hr | OC5>365hr', note: 'Dari Aging Last GR.' },
      { name: 'Real Qty Open PO', formula: 'MAX(0, Qty PO − Cancel Qty − Received Qty)', note: 'Hanya PO aktif.' },
    ],
  },
  {
    no: '06',
    title: 'Monitoring Tyre, Material Movement & Readiness List',
    summary:
      'Ketiga tab saling terhubung untuk mengendalikan stok kritis HUBWH sesuai standar SOP internasional.',
    steps: [
      'Monitoring Tyre memisahkan stok ban per ukuran & unit aplikasi, lengkap dengan pencatatan Stock Take.',
      'Material Movement menganalisis GI 12 bulan terakhir untuk mengklasifikasikan FAST / SLOW / DEAD MOVING dan menyarankan Min-Max.',
      'Readiness Item List memakai 15 kolom standar (khusus HUBWH tanpa BACKLOG/GST01) dan otomatis menarik ON_ORDER, WAIT_PO, WAIT_SUPPLY dari PO Open.',
    ],
    formulas: [
      { name: 'WAIT_SRO', formula: 'IF(SOH_HUBWH + WAIT_SUPPLY <= MIN, CEIL(MAX − (SOH + WAIT_SUPPLY)), 0)', note: 'Menghindari over-order saat PO sudah jalan.' },
    ],
  },
  {
    no: '07',
    title: 'Modul Lubricant & Fluid (GST01 — Monitoring Fluid & Lube 2026)',
    summary:
      'Mengelola 10 kategori pelumas berbasis Drum, 4 merek (PERTAMINA, TOTAL, SINOPEC, SHELL), serta pemisahan kepemilikan STOCK vs CONSIGNMENT (CSG).',
    steps: [
      'Buka tab "Lubricant GST01". Upload langsung workbook Excel "Monitoring Fluid & Lube 2026" atau klik "Muat 10 Kategori Standar".',
      'Sub-tab "Dashboard Daily": lihat SOH Drum, Valuasi, Received MTD, Transfer ke MTC MTD, Overall Readiness, serta status Under / On Plan / Over.',
      'Sub-tab "IN / OUT": catat penerimaan & transfer MTC lengkap dengan Ownership (STOCK/CSG), DO, SRO, SRP, PR, PO, Rec. Number, Supplier.',
      'Sub-tab "SRP & Req. Qty": kelola parameter LT, SS, CO (bulan) lalu cetak "Form SRP" lengkap dengan 4 kolom tanda tangan.',
      'Sub-tab "Form CSG & Weekly": cetak "Form Summary CSG" per SRO dan "Summary Weekly Stock Opname" (6 kolom tanda tangan).',
      'Sub-tab "Report Monthly & 2027": filter tanggal laporan bulanan dan perbarui proyeksi drum tahun 2027.',
    ],
    formulas: [
      { name: 'Closing SOH (Drum)', formula: 'Opening Drum + IN (Received) − OUT (Transfer MTC)', note: 'Per SKU & Kategori.' },
      { name: 'Readiness %', formula: 'MIN(100%, SOH ÷ Min × 100%)', note: 'Aman jika Min = 0.' },
      { name: 'Status Konsumsi', formula: '<90% Plan = UNDER | 90–110% = ON PLAN | >110% = OVER', note: 'Plan vs Actual OUT.' },
      { name: 'SRP Min / Max', formula: 'Min = Avg × (LT + SS) | Max = Avg × (LT + SS + CO)', note: 'LT/SS/CO dalam bulan.' },
      { name: 'SRP Req. Qty', formula: 'MAX(0, CEIL(Max − SOH − On Order))', note: 'Rekomendasi pemesanan.' },
      { name: 'Availability', formula: '1 jika SOH > 0, selain itu 0 (cek Brand Alternatif)', note: 'Tersedia otomatis.' },
    ],
  },
  {
    no: '08',
    title: 'Modul Fuel Management (GCT01–GCT14 & GFT01–GFT02)',
    summary:
      'Mengelola Solar/BBM (Liter) secara menyeluruh dari 15 tangki, refueling Shift I/II, penerimaan kapal, rasio L/WMT, matriks per unit, hingga performa multi-site.',
    steps: [
      'Buka tab "Fuel Management". Upload workbook Excel "Fuel Report Dec 2026 Update" atau klik "Muat 15 Tangki Standar".',
      'Sub-tab "Report Daily & KPI": rekap otomatis harian (persis SUMIFS Excel) per Day/Night Shift & 5 Opr. Category + tabel 7 hari terakhir.',
      'Sub-tab "15 Tangki": kelola Capacity, SOH, dan Dead Stock (Unpumpable) — Usable & Empty Storage dihitung otomatis.',
      'Sub-tab "Refueling": input pengisian Shift I/II dengan Start/End Totalisator (otomatis hitung Qty) dan HM/KM unit.',
      'Sub-tab "Receive": catat bongkar muat BBM lengkap dengan PO, harga/L, kapal, kapten, transporter.',
      'Sub-tab "Fuel Ratio": input Plan Cons/Barging & Actual Barging WMT untuk melihat rasio konsumsi L/WMT.',
      'Sub-tab "Ref per Equipment" & "Master Asset": pantau matriks pengisian unit tanggal 01–31 dan kapasitas tangki unit.',
    ],
    formulas: [
      { name: 'Usable Stock', formula: 'MAX(0, SOH − Dead Stock)', note: 'Volume solar yang dapat dipompa.' },
      { name: 'Empty Storage', formula: 'MAX(0, Capacity − SOH)', note: 'Ruang kosong tangki.' },
      { name: 'Qty Refueling', formula: 'IF(End Totalisator > Start, End − Start, Qty Langsung)', note: 'Anti nilai minus.' },
      { name: 'Readiness Days', formula: 'Usable Stock ÷ Avg Daily Consumption', note: 'Hari ketahanan stok.' },
      { name: 'Fuel Ratio', formula: 'Actual Refueling (L) ÷ Actual Barging (WMT)', note: 'Satuan L/WMT.' },
    ],
  },
  {
    no: '09',
    title: 'Export PPT (13 Slide), Cetak Laporan & Foto Tim',
    summary:
      'Semua laporan dapat dipresentasikan ke manajemen langsung dari menu titik tiga (⋮) pada banner atas setiap halaman.',
    steps: [
      'Klik ikon titik tiga (⋮) di pojok kanan atas banner Foto Tim.',
      'Pilih "Export PPT" untuk mengunduh presentasi 13 slide terhubung otomatis (pilih periode harian/mingguan/bulanan).',
      'Pilih "Cetak" untuk mencetak laporan aktif saat ini dengan format rapi A4/Landscape.',
      'Pilih "Foto Tim" untuk mengganti foto banner bersama seluruh tim Site GAG.',
    ],
  },
  {
    no: '10',
    title: 'Sinkronisasi Cloud & Multi-Perangkat',
    summary:
      'Aplikasi terhubung ke database Cloud SQL PostgreSQL agar seluruh admin shift pagi, shift malam, dan manajemen melihat data yang sama secara real-time.',
    steps: [
      'Pastikan perangkat terhubung internet sebelum melakukan input atau upload data.',
      'Setiap kali Admin mengunggah data atau mereset sistem, metadata sinkronisasi otomatis diperbarui.',
      'Jika terjadi perbedaan tampilan pada PC lama, tekan tombol Refresh browser atau login ulang.',
    ],
  },
  {
    no: '11',
    title: 'Checklist Go-Live & Troubleshooting Singkat',
    summary:
      'Gunakan daftar periksa ini sebelum serah terima operasional penuh kepada tim site.',
    steps: [
      '[ ] Admin telah menjalankan Reset Data Bisnis ke 0 sebelum upload data Go-Live.',
      '[ ] Master Karyawan, Master Equipment, dan Item Master sudah ter-upload tanpa error.',
      '[ ] SOH Oracle terbaru (HUBWH, BACKLOG, GST01) sudah ter-upload dan diverifikasi totalnya.',
      '[ ] PR-GR / PO Open aktif sudah ter-upload dan target SLA P1–P11 sudah sesuai.',
      '[ ] Workbook Lubricant (GST01) dan Fuel Report (15 tangki) sudah ter-upload & tervalidasi.',
      '[ ] Akun login setiap operator shift (pagi, malam, fuelman, viewer, HOD) sudah diuji.',
      'Troubleshooting: Jika angka SOH terlihat berbeda dengan Excel mentah, periksa filter Subinventory (GST01 dipisah dari HUBWH/BACKLOG) dan pastikan baris Active = Y.',
    ],
  },
];

export function generateGoLiveGuidePdf() {
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  const pageW = doc.internal.pageSize.getWidth();
  const pageH = doc.internal.pageSize.getHeight();
  const todayStr = new Date().toLocaleDateString('id-ID', {
    day: '2-digit',
    month: 'long',
    year: 'numeric',
  });

  // COVER PAGE
  doc.setFillColor(15, 45, 74); // #0f2d4a
  doc.rect(0, 0, pageW, pageH, 'F');

  doc.setFillColor(11, 107, 203); // #0b6bcb accent stripe
  doc.rect(0, 0, pageW, 8, 'F');

  doc.setTextColor(148, 197, 255);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(11);
  doc.text('PT SAMUDERA MULIA ABADI — SITE GAG', 20, 48);

  doc.setTextColor(255, 255, 255);
  doc.setFontSize(26);
  doc.text('PANDUAN GO-LIVE &\nTUTORIAL OPERASIONAL\nSISTEM SCM SITE GAG', 20, 68);

  doc.setDrawColor(11, 107, 203);
  doc.setLineWidth(1.2);
  doc.line(20, 110, 95, 110);

  doc.setTextColor(226, 232, 240);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(11.5);
  doc.text(
    'Mencakup: Spare Part (HUBWH & BACKLOG), Quadrant Aging,\nReadiness Item List, Tyre Monitoring, Material Movement,\nFluid & Lubricant (GST01 — STOCK vs CSG & SRP),\nFuel Management (15 Tangki GCT/GFT & Fuel Ratio),\nserta Sinkronisasi Cloud & Keamanan Akses.',
    20,
    126
  );

  // Meta Box on Cover
  doc.setFillColor(22, 61, 97);
  doc.roundedRect(20, 225, pageW - 40, 40, 3, 3, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(10);
  doc.text('Tanggal Dokumen:', 28, 239);
  doc.text('Dokumen:', 28, 248);
  doc.text('Target Pengguna:', 28, 257);
  doc.setFont('helvetica', 'normal');
  doc.text(todayStr, 72, 239);
  doc.text('Panduan Resmi Go-Live (Versi 2026)', 72, 248);
  doc.text('Admin Server, Inventory, Expedite, Storeman, Fuelman, HOD & Management', 72, 257);

  // TABLE OF CONTENTS PAGE
  doc.addPage();
  doc.setFillColor(15, 45, 74);
  doc.rect(0, 0, pageW, 20, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.text('DAFTAR ISI — PANDUAN GO-LIVE SCM SITE GAG', 14, 13);

  autoTable(doc, {
    startY: 28,
    head: [['Bab', 'Judul Pembahasan', 'Ringkasan']],
    body: GO_LIVE_GUIDE_SECTIONS.map((s) => [s.no, s.title, s.summary]),
    headStyles: { fillColor: [15, 45, 74], textColor: 255, fontSize: 9.5 },
    bodyStyles: { fontSize: 8.5, cellPadding: 3 },
    columnStyles: { 0: { cellWidth: 14, halign: 'center', fontStyle: 'bold' }, 1: { cellWidth: 66, fontStyle: 'bold' } },
    margin: { left: 14, right: 14 },
  });

  // CONTENT SECTIONS
  let cursorY = 28;
  doc.addPage();

  const drawHeader = () => {
    doc.setFillColor(15, 45, 74);
    doc.rect(0, 0, pageW, 14, 'F');
    doc.setTextColor(255, 255, 255);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.5);
    doc.text('PT Samudera Mulia Abadi — Panduan Go-Live Sistem SCM Site GAG', 14, 9.2);
  };
  drawHeader();

  GO_LIVE_GUIDE_SECTIONS.forEach((sec) => {
    if (cursorY > pageH - 55) {
      doc.addPage();
      drawHeader();
      cursorY = 24;
    }

    doc.setTextColor(11, 107, 203);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9.5);
    doc.text(`BAB ${sec.no}`, 14, cursorY);

    doc.setTextColor(15, 45, 74);
    doc.setFontSize(13);
    const titleLines = doc.splitTextToSize(sec.title, pageW - 28);
    doc.text(titleLines, 14, cursorY + 6);
    cursorY += 6 + titleLines.length * 6;

    doc.setTextColor(71, 85, 105);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9.2);
    const sumLines = doc.splitTextToSize(sec.summary, pageW - 28);
    doc.text(sumLines, 14, cursorY);
    cursorY += sumLines.length * 4.5 + 3;

    doc.setTextColor(15, 23, 42);
    doc.setFontSize(9);
    sec.steps.forEach((st, idx) => {
      const prefix = st.startsWith('[ ]') || st.startsWith('Troubleshooting:') ? '' : `${idx + 1}. `;
      const lines = doc.splitTextToSize(`${prefix}${st}`, pageW - 34);
      if (cursorY + lines.length * 4.5 > pageH - 18) {
        doc.addPage();
        drawHeader();
        cursorY = 24;
      }
      doc.text(lines, 18, cursorY);
      cursorY += lines.length * 4.3 + 1.4;
    });

    if (sec.formulas && sec.formulas.length > 0) {
      if (cursorY > pageH - 45) {
        doc.addPage();
        drawHeader();
        cursorY = 24;
      }
      autoTable(doc, {
        startY: cursorY + 2,
        head: [['Parameter', 'Rumus Sistem / Excel', 'Keterangan']],
        body: sec.formulas.map((f) => [f.name, f.formula, f.note]),
        headStyles: { fillColor: [11, 107, 203], textColor: 255, fontSize: 8.5 },
        bodyStyles: { fontSize: 8, cellPadding: 2.5 },
        columnStyles: { 0: { cellWidth: 46, fontStyle: 'bold' }, 1: { cellWidth: 78 } },
        margin: { left: 14, right: 14 },
      });
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      cursorY = ((doc as any).lastAutoTable?.finalY || cursorY + 24) + 10;
    } else {
      cursorY += 8;
    }
  });

  // Page numbers footer
  const totalPages = doc.getNumberOfPages();
  for (let p = 2; p <= totalPages; p++) {
    doc.setPage(p);
    doc.setTextColor(100, 116, 139);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.text(`Halaman ${p} dari ${totalPages}`, pageW - 14, pageH - 8, { align: 'right' });
    doc.text(`Dicetak: ${todayStr}`, 14, pageH - 8);
  }

  doc.save(`Panduan_Go_Live_SCM_Site_GAG_${new Date().toISOString().slice(0, 10)}.pdf`);
}
