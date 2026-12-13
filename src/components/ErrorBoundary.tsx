import React from 'react';

interface ErrorBoundaryProps {
  children: React.ReactNode;
}

interface ErrorBoundaryState {
  hasError: boolean;
  errorMessage: string;
}

export class ErrorBoundary extends React.Component<ErrorBoundaryProps, ErrorBoundaryState> {
  declare readonly props: ErrorBoundaryProps;
  declare setState: (
    nextState: ErrorBoundaryState | Partial<ErrorBoundaryState>
  ) => void;
  state: ErrorBoundaryState = { hasError: false, errorMessage: '' };

  constructor(props: ErrorBoundaryProps) {
    super(props);
  }

  static getDerivedStateFromError(error: unknown): ErrorBoundaryState {
    const raw = error instanceof Error ? error.message : String(error || 'حدث خطأ غير متوقع');
    let friendly = 'حدث خطأ غير متوقع أثناء تشغيل التطبيق. يمكنك إعادة تحميل الصفحة لاستئناف العمل بأمان.';
    try {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed.error === 'string') {
        if (parsed.error.toLowerCase().includes('permission')) {
          friendly = 'انتهت صلاحية الجلسة أو تعذر الوصول للمستند السحابي. تم الحفاظ على بياناتك محلياً.';
        } else {
          friendly = parsed.error;
        }
      }
    } catch {
      if (raw && raw.length < 240) {
        friendly = raw;
      }
    }
    return { hasError: true, errorMessage: friendly };
  }

  componentDidCatch(error: Error, errorInfo: React.ErrorInfo): void {
    console.error('Application ErrorBoundary caught:', error, errorInfo);
  }

  handleReload = (): void => {
    this.setState({ hasError: false, errorMessage: '' });
    if (typeof window !== 'undefined') {
      window.location.reload();
    }
  };

  render(): React.ReactNode {
    if (this.state.hasError) {
      return (
        <div
          dir="rtl"
          className="min-h-screen bg-slate-950 text-slate-100 flex items-center justify-center p-6 font-sans"
        >
          <div className="max-w-md w-full bg-slate-900 border border-slate-700 rounded-2xl p-6 shadow-2xl space-y-4 text-center">
            <div className="w-12 h-12 mx-auto rounded-xl bg-rose-500/20 border border-rose-500/40 text-rose-400 flex items-center justify-center text-xl font-bold">
              !
            </div>
            <h1 className="text-lg font-bold text-white">تعذر عرض هذه الواجهة مؤقتاً</h1>
            <p className="text-xs text-slate-300 leading-relaxed">{this.state.errorMessage}</p>
            <div className="flex items-center justify-center gap-2 pt-2">
              <button
                type="button"
                onClick={this.handleReload}
                className="px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-500 text-white text-xs font-bold transition cursor-pointer"
              >
                إعادة تحميل المحرر
              </button>
              <button
                type="button"
                onClick={() => this.setState({ hasError: false, errorMessage: '' })}
                className="px-4 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-200 text-xs font-bold border border-slate-700 transition cursor-pointer"
              >
                محاولة المتابعة
              </button>
            </div>
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}
