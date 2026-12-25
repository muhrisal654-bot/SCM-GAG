import React from 'react';
import type { ModuleUpdateInfo } from '../types/warehouse';

interface FormIntegrityBannerProps {
  moduleTitle: string;
  isOnlineReady: boolean;
  offlineReason?: string;
  lastUpdate?: ModuleUpdateInfo;
  totalCount?: number;
  countLabel?: string;
  onConnectCloud?: () => void;
}

export const FormIntegrityBanner: React.FC<FormIntegrityBannerProps> = ({
  moduleTitle,
  isOnlineReady,
  offlineReason,
  lastUpdate,
  totalCount,
  countLabel = 'Data Tersinkron',
  onConnectCloud,
}) => {
  return (
    <div
      className={`rounded-lg border px-4 py-3 text-xs space-y-2.5 ${
        isOnlineReady
          ? 'bg-white border-slate-200 text-slate-700'
          : 'bg-rose-50 border-rose-200 text-rose-900'
      }`}
    >
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-2">
          <span
            className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded font-bold text-[10px] uppercase tracking-wider ${
              isOnlineReady
                ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                : 'bg-rose-600 text-white'
            }`}
          >
            {isOnlineReady ? 'ONLINE • CLOUD LIVE' : 'OFFLINE / TERKUNCI'}
          </span>
          <span className="font-semibold text-slate-800">
            Integritas {moduleTitle}
          </span>
        </div>

        {!isOnlineReady && onConnectCloud && (
          <button
            type="button"
            onClick={onConnectCloud}
            className="min-h-[30px] px-3 py-1 rounded-md bg-[#0b6bcb] hover:bg-[#0959a8] text-white font-semibold text-[11px] transition shrink-0"
          >
            Hubungkan Cloud Google
          </button>
        )}
      </div>

      {!isOnlineReady && (
        <div className="text-[11px] font-medium text-rose-800 leading-relaxed">
          {offlineReason ||
            'Koneksi internet / server PostgreSQL Cloud SQL tidak aktif. Input, Edit, Void & Upload otomatis dikunci agar data tidak tertumpuk atau bentrok di database.'}
        </div>
      )}

      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2 pt-2 border-t border-slate-200 text-[11px]">
        <div className="bg-slate-50 border border-slate-200/80 rounded-md px-2.5 py-1.5">
          <span className="text-slate-500 block text-[10px] uppercase font-semibold">
            Last Update (Server)
          </span>
          <span className="font-mono font-semibold text-slate-900 tabular-nums">
            {lastUpdate?.at || 'Belum ada pembaruan'}
          </span>
        </div>
        <div className="bg-slate-50 border border-slate-200/80 rounded-md px-2.5 py-1.5">
          <span className="text-slate-500 block text-[10px] uppercase font-semibold">
            Diperbarui Oleh
          </span>
          <span className="font-semibold text-slate-900 truncate block">
            {lastUpdate?.by || '-'}
          </span>
        </div>
        <div className="bg-slate-50 border border-slate-200/80 rounded-md px-2.5 py-1.5">
          <span className="text-slate-500 block text-[10px] uppercase font-semibold">
            Referensi Terakhir
          </span>
          <span className="font-mono text-sky-700 font-medium truncate block">
            {lastUpdate?.ref || '-'}
          </span>
        </div>
        <div className="bg-slate-50 border border-slate-200/80 rounded-md px-2.5 py-1.5">
          <span className="text-slate-500 block text-[10px] uppercase font-semibold">
            {countLabel}
          </span>
          <span className="font-mono font-bold text-emerald-700 tabular-nums">
            {(totalCount ?? lastUpdate?.totalCount ?? 0).toLocaleString('id-ID')}
          </span>
        </div>
      </div>
    </div>
  );
};
