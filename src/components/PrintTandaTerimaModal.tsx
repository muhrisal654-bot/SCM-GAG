import React, { useEffect, useState } from 'react';
import { SMA_LOGO_URL, formatDisplayDate } from '../data/defaults';
import type { TandaTerimaRecord, UserAccount } from '../types/warehouse';
import { executePrintDocument } from '../utils/printHelper';
import { SignatureStamp } from './SignatureStamp';

interface PrintTandaTerimaModalProps {
  record: TandaTerimaRecord | null;
  users?: UserAccount[];
  onClose: () => void;
  showToast?: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

export const PrintTandaTerimaModal: React.FC<PrintTandaTerimaModalProps> = ({
  record,
  users = [],
  onClose,
  showToast,
}) => {
  const [previewBlockedUrl, setPreviewBlockedUrl] = useState<string | null>(null);

  useEffect(() => {
    setPreviewBlockedUrl(null);
  }, [record]);

  useEffect(() => {
    return () => {
      if (previewBlockedUrl) URL.revokeObjectURL(previewBlockedUrl);
    };
  }, [previewBlockedUrl]);

  if (!record) return null;

  const findAccount = (name?: string) => {
    const q = String(name || '').trim().toUpperCase();
    if (!q) return undefined;
    return users.find((u) => u.name.trim().toUpperCase() === q);
  };

  const handedAccount = findAccount(record.handedBy);
  const mengetahuiDisplayName = record.mengetahuiName || 'SUPERVISOR';
  const mengetahuiAccount = findAccount(mengetahuiDisplayName);

  const handlePrint = () => {
    setPreviewBlockedUrl(null);
    executePrintDocument({
      targetSelector: '#printable-ttb-area',
      bodyClass: 'printing-ttb',
      documentTitle: `Tanda Terima Barang - ${record.docNumber}`,
      onBlockedInPreview: (blobUrl) => {
        if (blobUrl) setPreviewBlockedUrl(blobUrl);
        showToast?.(
          'Jendela Preview memblokir dialog printer. Klik "Buka Tab Cetak Langsung" atau cetak langsung di URL hasil Publish.',
          'info'
        );
      },
    });
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/80 backdrop-blur-xs flex items-center justify-center p-4 overflow-y-auto">
      <div className="bg-[#111827] border border-slate-700 rounded-2xl shadow-2xl max-w-4xl w-full overflow-hidden my-auto">
        <div className="bg-slate-900 px-5 py-3.5 border-b border-slate-800 flex flex-wrap items-center justify-between gap-2 no-print">
          <div>
            <h3 className="text-sm font-extrabold text-yellow-400">Preview Cetak Tanda Terima Barang</h3>
            <p className="text-[11px] text-slate-400 font-mono">{record.docNumber}</p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handlePrint}
              className="min-h-[40px] px-4 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-xs"
            >
              Cetak / Print Langsung
            </button>
            <button
              type="button"
              onClick={onClose}
              className="min-h-[40px] min-w-[40px] rounded-xl bg-slate-800 text-slate-300 font-bold text-lg"
            >
              &times;
            </button>
          </div>
        </div>

        {previewBlockedUrl && (
          <div className="bg-amber-950/80 border-b border-amber-700/70 px-5 py-3 flex flex-wrap items-center justify-between gap-3 text-xs text-amber-100 no-print">
            <span>
              Mode <strong>Preview Editor</strong> memblokir dialog Print langsung. Di link <strong>Publish</strong>, tombol Cetak akan mencetak langsung tanpa tab tambahan.
            </span>
            <a
              href={previewBlockedUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="min-h-[36px] px-3.5 py-1.5 rounded-xl bg-yellow-400 hover:bg-yellow-300 text-slate-950 font-extrabold text-xs inline-flex items-center shrink-0"
            >
              Buka Tab Cetak Langsung (Tanpa Download)
            </a>
          </div>
        )}

        {/* Printable Document Sheet matching reference screenshot */}
        <div id="printable-ttb-area" className="bg-white text-slate-900 p-6 sm:p-8 space-y-5">
          <div className="flex items-center justify-between border-b-2 border-slate-900 pb-4 gap-4">
            <div className="flex items-center gap-4">
              <img
                src={SMA_LOGO_URL}
                alt="PT Samudera Mulia Abadi"
                className="w-16 h-16 object-contain"
              />
              <div>
                <div className="text-lg font-black tracking-tight text-slate-900 uppercase">
                  PT. SAMUDERA MULIA ABADI
                </div>
                <div className="text-xs font-extrabold text-slate-800">
                  MINING CONTRACTOR &bull; SITE GAG (C0013W1)
                </div>
                <div className="text-[11px] text-slate-500">
                  Pulau Gag, Kab. Raja Ampat, Papua Barat Daya
                </div>
              </div>
            </div>
            <div className="text-right">
              <div className="text-base font-black uppercase tracking-wide underline underline-offset-4 text-slate-900">
                TANDA TERIMA BARANG
              </div>
              <div className="text-xs font-mono font-bold text-slate-900 mt-1 space-y-0.5">
                <div>NO : {record.docNumber}</div>
                <div>SHIFT : {record.shift}</div>
                <div>DATE : {record.date}</div>
              </div>
            </div>
          </div>

          {/* Items Table */}
          <table className="w-full border-collapse border border-slate-800 text-xs">
            <thead>
              <tr className="bg-slate-100 text-slate-900 font-extrabold">
                <th className="border border-slate-800 py-2 px-2 text-center w-10">NO</th>
                <th className="border border-slate-800 py-2 px-2 text-left">ITEM NUMBER</th>
                <th className="border border-slate-800 py-2 px-2 text-left">DESKRIPSI BARANG</th>
                <th className="border border-slate-800 py-2 px-2 text-center w-14">QTY</th>
                <th className="border border-slate-800 py-2 px-2 text-center w-14">UOM</th>
                <th className="border border-slate-800 py-2 px-2 text-left">NO. MSR</th>
                <th className="border border-slate-800 py-2 px-2 text-center">SUB INVENTORY</th>
                <th className="border border-slate-800 py-2 px-2 text-left">UNIT / NAMA PENERIMA</th>
                <th className="border border-slate-800 py-2 px-2 text-left">REMARK</th>
              </tr>
            </thead>
            <tbody>
              {record.items.map((item, i) => (
                <tr key={i}>
                  <td className="border border-slate-800 py-2 px-2 text-center font-mono">{i + 1}</td>
                  <td className="border border-slate-800 py-2 px-2 font-mono font-bold">{item.itemNumber}</td>
                  <td className="border border-slate-800 py-2 px-2">{item.description}</td>
                  <td className="border border-slate-800 py-2 px-2 text-center font-mono font-bold">{item.qty}</td>
                  <td className="border border-slate-800 py-2 px-2 text-center font-mono">{item.uom}</td>
                  <td className="border border-slate-800 py-2 px-2 font-mono">{item.msrOrMr || '-'}</td>
                  <td className="border border-slate-800 py-2 px-2 text-center font-semibold">{item.stock || 'HUBWH'}</td>
                  <td className="border border-slate-800 py-2 px-2">
                    {item.unitAndReceiver || `${record.equipment ? record.equipment + ' / ' : ''}${record.receiverName}`}
                  </td>
                  <td className="border border-slate-800 py-2 px-2">{item.notes || record.remarks || '-'}</td>
                </tr>
              ))}
            </tbody>
          </table>

          {/* Signatures */}
          <div className="grid grid-cols-3 gap-4 pt-6 text-center text-xs items-start">
            <div className="flex flex-col items-center">
              <div className="font-bold text-slate-700 mb-2">Diserahkan Oleh (Warehouse),</div>
              <SignatureStamp
                heading="Diserahkan"
                name={record.handedBy}
                roleLabel={record.handedRole || handedAccount?.role || 'Warehouseman PT. SMA'}
                dateLabel={formatDisplayDate(record.date)}
                signatureUrl={handedAccount?.signatureUrl}
                autoNote="Auto-approved sesuai akun login"
              />
            </div>
            <div className="flex flex-col items-center">
              <div className="font-bold text-slate-700 mb-2">Mengetahui,</div>
              <SignatureStamp
                heading="Mengetahui"
                name={mengetahuiDisplayName}
                roleLabel={record.mengetahuiRole || mengetahuiAccount?.role || 'Warehouse Supervisor'}
                dateLabel={formatDisplayDate(record.date)}
                signatureUrl={mengetahuiAccount?.signatureUrl}
                autoNote="Approved via registered account"
              />
            </div>
            <div className="flex flex-col items-center">
              <div className="font-bold text-slate-700">Diterima Oleh (User / Mekanik),</div>
              <div className="h-24" />
              <div className="border-t border-slate-900 w-44 pt-1 font-extrabold">
                {record.receiverName !== '-' ? record.receiverName : ''}
              </div>
              <div className="text-[10px] text-slate-500 font-mono">
                Nama &amp; ID SMA {record.receiverSmaId !== '-' ? `(${record.receiverSmaId})` : ''}
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
