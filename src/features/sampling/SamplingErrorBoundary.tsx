import React, { Component, type ErrorInfo, type ReactNode } from 'react';
import { AlertTriangle, RotateCcw } from 'lucide-react';

interface SamplingErrorBoundaryProps {
  children: ReactNode;
}

interface SamplingErrorBoundaryState {
  hasError: boolean;
  errorMessage: string;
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
    };
  }

  static getDerivedStateFromError(error: Error): SamplingErrorBoundaryState {
    return {
      hasError: true,
      errorMessage: error?.message || 'Terjadi kesalahan saat memuat modul Sampling.',
    };
  }

  componentDidCatch(error: Error, info: ErrorInfo): void {
    console.error('[SamplingErrorBoundary]', error, info.componentStack);
  }

  handleRetry = (): void => {
    this.setState({ hasError: false, errorMessage: '' });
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
          </div>
          <button
            type="button"
            onClick={this.handleRetry}
            className="min-h-[40px] px-4 py-2 bg-teal-600 hover:bg-teal-700 text-white text-xs sm:text-sm font-semibold rounded-xl transition-colors inline-flex items-center justify-center gap-2 cursor-pointer"
          >
            <RotateCcw className="w-4 h-4" strokeWidth={2} />
            Muat Ulang Modul Sampling
          </button>
        </section>
      );
    }

    return this.props.children;
  }
}

export default SamplingErrorBoundary;
