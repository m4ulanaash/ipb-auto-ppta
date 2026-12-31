import React from 'react';
import { AlertTriangle, RefreshCw, RotateCcw } from 'lucide-react';

interface ErrorBoundaryProps {
  children: React.ReactNode;
  sectionName?: string;
  onReset?: () => void;
}

interface ErrorBoundaryState {
  hasError: boolean;
  error: Error | null;
}

export class ErrorBoundary extends React.Component<ErrorBoundaryProps, ErrorBoundaryState> {
  constructor(props: ErrorBoundaryProps) {
    super(props);
    this.state = { hasError: false, error: null };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return { hasError: true, error };
  }

  componentDidCatch(_error: Error, _info: React.ErrorInfo): void {
    // Error is captured in state and displayed gracefully to the user.
  }

  private handleReset = () => {
    this.setState({ hasError: false, error: null });
    this.props.onReset?.();
  };

  private handleReload = () => {
    window.location.reload();
  };

  render() {
    if (!this.state.hasError) {
      return this.props.children;
    }

    const { sectionName } = this.props;
    const message = this.state.error?.message || 'Terjadi kesalahan tak terduga saat merender tampilan.';

    return (
      <div
        role="alert"
        className="mx-auto my-8 flex max-w-xl flex-col items-center rounded-2xl border border-rose-200 bg-white p-6 text-center shadow-sm"
      >
        <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-xl bg-rose-50 text-rose-600">
          <AlertTriangle className="h-6 w-6" />
        </div>
        <h2 className="text-[16px] font-semibold text-[#1b1e23]">
          {sectionName ? `Terjadi kendala pada ${sectionName}` : 'Terjadi kendala pada aplikasi'}
        </h2>
        <p className="mt-1.5 text-[13px] leading-relaxed text-[#4c5056]">
          Pemrosesan halaman terhenti sementara. Data draf yang tersimpan di browser tetap aman.
          Jika kendala terjadi saat membuka berkas <code>.docx</code>, pastikan berkas tidak rusak atau terproteksi kata sandi.
        </p>

        <details className="mt-4 w-full rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2.5 text-left">
          <summary className="cursor-pointer text-[12px] font-medium text-slate-600">
            Detail teknis kesalahan
          </summary>
          <pre className="mt-2 max-h-36 overflow-auto whitespace-pre-wrap break-words font-mono text-[11px] text-rose-700">
            {message}
          </pre>
        </details>

        <div className="mt-5 flex flex-wrap items-center justify-center gap-2.5">
          <button
            type="button"
            onClick={this.handleReset}
            className="inline-flex items-center gap-1.5 rounded-xl bg-[#0b2545] px-4 py-2 text-[13px] font-medium text-white transition hover:bg-[#133866]"
          >
            <RotateCcw className="h-3.5 w-3.5" />
            Coba Muat Ulang Bagian Ini
          </button>
          <button
            type="button"
            onClick={this.handleReload}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-4 py-2 text-[13px] font-medium text-slate-700 transition hover:bg-slate-50"
          >
            <RefreshCw className="h-3.5 w-3.5" />
            Muat Ulang Halaman
          </button>
        </div>
      </div>
    );
  }
}
