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
        <div className="min-h-screen bg-[#f4f6f9] text-slate-900 flex items-center justify-center p-6">
          <div className="max-w-lg w-full bg-white border border-rose-200 rounded-xl p-6 shadow-sm space-y-4">
            <div className="flex items-center gap-3">
              <span className="px-2.5 py-1 rounded-md bg-rose-600 text-white text-xs font-bold">
                GANGGUAN SISTEM
              </span>
              <h2 className="text-base font-bold text-slate-900">
                Supply Chain Management - Site GAG
              </h2>
            </div>
            <p className="text-xs text-slate-700 leading-relaxed break-words bg-slate-50 border border-slate-200 rounded-lg p-3 font-mono">
              {friendlyMsg}
            </p>
            <p className="text-xs text-slate-500">
              Jika muncul pesan izin akses, pastikan akun Google Anda sudah didaftarkan di daftar akses email oleh Admin Server (`muhrisal654@gmail.com`).
            </p>
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="min-h-[40px] px-4 rounded-md bg-[#0b6bcb] hover:bg-[#0959a8] text-white font-semibold text-xs transition"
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
