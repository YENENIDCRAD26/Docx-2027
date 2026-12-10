import React from 'react';
import { SeparatorHorizontal, EyeOff } from 'lucide-react';

export interface PageBreakDividerProps {
  pageNumber: number;
  onInsertBreak?: (afterPageIndex: number) => void;
  pageIndex: number;
  widthCm?: number;
  onToggleWebView?: () => void;
}

export const PageBreakDivider: React.FC<PageBreakDividerProps> = ({
  pageNumber,
  onInsertBreak,
  pageIndex,
  widthCm,
  onToggleWebView,
}) => {
  return (
    <div
      contentEditable={false}
      role="separator"
      aria-label={`فاصل بين الصفحة ${pageNumber} والصفحة ${pageNumber + 1}`}
      onMouseDown={(e) => {
        if ((e.target as HTMLElement).closest('[data-break-action="true"]')) {
          return;
        }
        e.preventDefault();
      }}
      onDoubleClick={() => onToggleWebView?.()}
      style={{
        ...(widthCm ? { width: `${widthCm}cm` } : {}),
        height: 'auto',
        minHeight: '28px',
      }}
      className="no-print w-[210mm] max-w-full mx-auto my-2.5 px-3 py-1 select-none relative z-[1] flex items-center justify-center gap-2 shrink-0 group cursor-pointer clear-both"
      title={`فاصل صفحات بين ص ${pageNumber} وص ${pageNumber + 1} - انقر نقراً مزدوجاً للتبديل لوضع الويب`}
    >
      <div className="flex-1 border-t border-dashed border-slate-300 group-hover:border-sky-500 transition-colors" />
      <div className="opacity-85 group-hover:opacity-100 transition-opacity px-2.5 py-0.5 text-[10px] rounded-full bg-slate-700 text-white flex items-center gap-2 shrink-0 shadow-2xs">
        <span>ص {pageNumber} ⟷ ص {pageNumber + 1}</span>
        {onInsertBreak && (
          <button
            type="button"
            data-break-action="true"
            onClick={() => onInsertBreak?.(pageIndex)}
            className="text-sky-300 hover:text-white underline cursor-pointer"
            title="إدراج فاصل جديد"
          >
            + فاصل
          </button>
        )}
        {onToggleWebView && (
          <button
            type="button"
            data-break-action="true"
            onClick={onToggleWebView}
            className="text-slate-300 hover:text-white cursor-pointer"
            title="إخفاء الفواصل"
          >
            <EyeOff className="w-2.5 h-2.5" />
          </button>
        )}
      </div>
      <div className="flex-1 border-t border-dashed border-slate-300 group-hover:border-sky-500 transition-colors" />
    </div>
  );
};

