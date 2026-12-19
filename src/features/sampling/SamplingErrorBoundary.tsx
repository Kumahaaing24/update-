import React, { Component, type ErrorInfo, type ReactNode } from 'react';
import { AlertTriangle, RotateCcw } from 'lucide-react';

interface SamplingErrorBoundaryProps {
  children: ReactNode;
}

interface SamplingErrorBoundaryState {
  hasError: boolean;
  errorMessage: string;
  isCacheOrChunkMismatch: boolean;
  isReloading: boolean;
}

function isStaleChunkOrReactMismatchError(message: string): boolean {
  const lower = message.toLowerCase();
  return (
    lower.includes("reading 'usememo'") ||
    lower.includes("reading 'usestate'") ||
    lower.includes("reading 'useeffect'") ||
    lower.includes("reading 'useref'") ||
    lower.includes('invalid hook call') ||
    lower.includes('failed to fetch dynamically imported module') ||
    lower.includes('importing a module script failed') ||
    lower.includes('loading chunk') ||
    lower.includes('chunkloaderror')
  );
}

export class SamplingErrorBoundary extends Component<
  SamplingErrorBoundaryProps,
  SamplingErrorBoundaryState
> {
  constructor(props: SamplingErrorBoundaryProps) {
    super(props);
    this.state = {
      hasError: false,
      errorMessage: '',
      isCacheOrChunkMismatch: false,
      isReloading: false,
    };
  }

  static getDerivedStateFromError(error: Error): SamplingErrorBoundaryState {
    const message =
      error?.message || 'Terjadi kesalahan saat memuat modul Sampling.';
    return {
      hasError: true,
      errorMessage: message,
      isCacheOrChunkMismatch: isStaleChunkOrReactMismatchError(message),
      isReloading: false,
    };
  }

  componentDidCatch(error: Error, info: ErrorInfo): void {
    console.error('[SamplingErrorBoundary]', error, info.componentStack);
  }

  handleRetry = async (): Promise<void> => {
    if (!this.state.isCacheOrChunkMismatch) {
      this.setState({
        hasError: false,
        errorMessage: '',
        isCacheOrChunkMismatch: false,
        isReloading: false,
      });
      return;
    }

    this.setState({ isReloading: true });

    try {
      // Bersihkan hanya cache aset app-shell/static lama tanpa menyentuh localStorage atau IndexedDB
      if (typeof window !== 'undefined' && 'caches' in window) {
        const cacheNames = await window.caches.keys();
        await Promise.all(
          cacheNames.map((cacheName) => {
            if (
              cacheName.startsWith('mybranch-app-shell-') ||
              cacheName.startsWith('mybranch-static-assets-') ||
              cacheName.startsWith('workbox-precache-')
            ) {
              return window.caches.delete(cacheName);
            }
            return Promise.resolve(false);
          })
        );
      }

      if (typeof navigator !== 'undefined' && 'serviceWorker' in navigator) {
        const regs = await navigator.serviceWorker.getRegistrations();
        await Promise.all(
          regs.map((reg) =>
            reg.update().catch(() => {
              // ignore individual registration update failures
            })
          )
        );
        const waitingWorker =
          regs.find((r) => Boolean(r.waiting))?.waiting ||
          window.__PWA_SW_REGISTRATION__?.waiting ||
          null;
        if (waitingWorker) {
          window.__PWA_APPLY_UPDATE_REQUESTED__ = true;
          waitingWorker.postMessage({ type: 'SKIP_WAITING' });
        }
      }
    } catch {
      // Tetap lanjutkan reload agar bundle versi terbaru dimuat bersih
    }

    window.location.reload();
  };

  render(): ReactNode {
    if (this.state.hasError) {
      return (
        <section
          role="alert"
          className="bg-white border border-rose-200 rounded-2xl p-6 sm:p-8 text-center space-y-4 shadow-xs"
        >
          <div className="w-12 h-12 rounded-xl bg-rose-50 border border-rose-100 text-rose-600 flex items-center justify-center mx-auto">
            <AlertTriangle className="w-6 h-6" strokeWidth={2} />
          </div>
          <div className="space-y-1 max-w-md mx-auto">
            <h2 className="text-base font-bold text-slate-900">
              Modul Sampling Mengalami Kendala
            </h2>
            <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
              {this.state.errorMessage}
            </p>
            {this.state.isCacheOrChunkMismatch && (
              <p className="text-xs text-slate-500 leading-relaxed pt-1">
                Versi cache lama terdeteksi. Klik tombol di bawah untuk menyegarkan aset aplikasi tanpa menghapus data tersimpan.
              </p>
            )}
          </div>
          <button
            type="button"
            disabled={this.state.isReloading}
            onClick={() => void this.handleRetry()}
            className="min-h-[40px] px-4 py-2 bg-teal-600 hover:bg-teal-700 disabled:opacity-60 text-white text-xs sm:text-sm font-semibold rounded-xl transition-colors inline-flex items-center justify-center gap-2 cursor-pointer"
          >
            <RotateCcw
              className={`w-4 h-4 ${this.state.isReloading ? 'animate-spin' : ''}`}
              strokeWidth={2}
            />
            {this.state.isReloading
              ? 'Menyegarkan Modul...'
              : 'Muat Ulang Modul Sampling'}
          </button>
        </section>
      );
    }

    return this.props.children;
  }
}

export default SamplingErrorBoundary;
