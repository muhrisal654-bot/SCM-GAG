import React from 'react';

interface ErrorBoundaryState {
  hasError: boolean;
  message: string;
}

export class ErrorBoundary extends React.Component<
  { children: React.ReactNode },
  ErrorBoundaryState
> {
  constructor(props: { children: React.ReactNode }) {
    super(props);
    this.state = { hasError: false, message: '' };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      message: error?.message || 'Terjadi kesalahan pada aplikasi.',
    };
  }

  componentDidCatch(error: Error, info: React.ErrorInfo): void {
    console.error('ErrorBoundary caught error:', error, info);
  }

  render() {
    if (this.state.hasError) {
      let friendlyMsg = this.state.message;
      try {
        const parsed = JSON.parse(this.state.message) as {
          error?: string;
          operationType?: string;
          path?: string;
        };
        if (parsed && parsed.error) {
          friendlyMsg = `Akses Server (${parsed.operationType || 'sync'} ${parsed.path || ''}): ${parsed.error}`;
        }
      } catch {
        // Not a JSON error payload
      }

      return (
        <div className="min-h-screen bg-[#0b1120] text-slate-100 flex items-center justify-center p-6">
          <div className="max-w-lg w-full bg-[#111827] border border-rose-700 rounded-2xl p-6 shadow-2xl space-y-4">
            <div className="flex items-center gap-3">
              <span className="px-2.5 py-1 rounded-lg bg-rose-600 text-white text-xs font-extrabold">
                GANGGUAN SISTEM
              </span>
              <h2 className="text-base font-extrabold text-white">
                Supply Chain Management - Site GAG
              </h2>
            </div>
            <p className="text-xs text-slate-300 leading-relaxed break-words bg-slate-900 border border-slate-800 rounded-xl p-3 font-mono">
              {friendlyMsg}
            </p>
            <p className="text-xs text-slate-400">
              Jika muncul pesan izin akses, pastikan akun Google Anda sudah didaftarkan di daftar akses email oleh Admin Server (`muhrisal654@gmail.com`).
            </p>
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="min-h-[42px] px-4 rounded-xl bg-yellow-400 hover:bg-yellow-300 text-slate-950 font-extrabold text-xs"
            >
              Muat Ulang Aplikasi
            </button>
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}
