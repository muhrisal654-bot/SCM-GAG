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
      className={`rounded-xl border px-3.5 py-2.5 text-xs space-y-2 ${
        isOnlineReady
          ? 'bg-slate-900/80 border-emerald-700/50 text-slate-200'
          : 'bg-rose-950/75 border-rose-600/80 text-rose-100'
      }`}
    >
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-2">
          <span
            className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded font-extrabold text-[10px] uppercase tracking-wider ${
              isOnlineReady
                ? 'bg-emerald-500/20 text-emerald-300 border border-emerald-500/40'
                : 'bg-rose-600 text-white'
            }`}
          >
            <span
              className={`w-1.5 h-1.5 rounded-full ${
                isOnlineReady ? 'bg-emerald-400 animate-pulse' : 'bg-white'
              }`}
            />
            {isOnlineReady ? 'ONLINE • CLOUD LIVE' : 'OFFLINE / TERKUNCI'}
          </span>
          <span className="font-bold text-slate-200">
            Integritas {moduleTitle}
          </span>
        </div>

        {!isOnlineReady && onConnectCloud && (
          <button
            type="button"
            onClick={onConnectCloud}
            className="min-h-[30px] px-3 py-1 rounded-lg bg-yellow-400 hover:bg-yellow-300 text-slate-950 font-extrabold text-[11px] transition shrink-0"
          >
            Hubungkan Cloud Google
          </button>
        )}
      </div>

      {!isOnlineReady && (
        <div className="text-[11px] font-semibold text-rose-200 leading-relaxed">
          {offlineReason ||
            'Koneksi internet / server PostgreSQL Cloud SQL tidak aktif. Input, Edit, Void & Upload otomatis dikunci agar data tidak tertumpuk atau bentrok di database.'}
        </div>
      )}

      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2 pt-1 border-t border-slate-800/80 text-[11px]">
        <div className="bg-[#0b1120]/70 rounded-lg px-2.5 py-1.5">
          <span className="text-slate-400 block text-[10px] uppercase font-bold">
            Last Update (Server)
          </span>
          <span className="font-mono font-bold text-yellow-300">
            {lastUpdate?.at || 'Belum ada pembaruan'}
          </span>
        </div>
        <div className="bg-[#0b1120]/70 rounded-lg px-2.5 py-1.5">
          <span className="text-slate-400 block text-[10px] uppercase font-bold">
            Diperbarui Oleh
          </span>
          <span className="font-bold text-white truncate block">
            {lastUpdate?.by || '-'}
          </span>
        </div>
        <div className="bg-[#0b1120]/70 rounded-lg px-2.5 py-1.5">
          <span className="text-slate-400 block text-[10px] uppercase font-bold">
            Referensi Terakhir
          </span>
          <span className="font-mono text-sky-300 truncate block">
            {lastUpdate?.ref || '-'}
          </span>
        </div>
        <div className="bg-[#0b1120]/70 rounded-lg px-2.5 py-1.5">
          <span className="text-slate-400 block text-[10px] uppercase font-bold">
            {countLabel}
          </span>
          <span className="font-mono font-extrabold text-emerald-300">
            {(totalCount ?? lastUpdate?.totalCount ?? 0).toLocaleString('id-ID')}
          </span>
        </div>
      </div>
    </div>
  );
};
