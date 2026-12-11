import React, { useState, useEffect, useCallback, useRef } from 'react';
import { FileText, ChevronUp, ChevronDown, Hash, ArrowLeft, ArrowRight, Plus, Trash2, RotateCcw } from 'lucide-react';

interface DynamicPaginationFooterProps {
  fallbackPageCount?: number;
  className?: string;
  onPageChange?: (pageNumber: number) => void;
  onAddPage?: () => void;
  onDeletePage?: () => void;
  onResetTo5Pages?: () => void;
}

export const DynamicPaginationFooter: React.FC<DynamicPaginationFooterProps> = React.memo(({
  fallbackPageCount = 5,
  className = '',
  onPageChange,
  onAddPage,
  onDeletePage,
  onResetTo5Pages,
}) => {
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [totalPages, setTotalPages] = useState<number>(fallbackPageCount);
  const [isJumpModalOpen, setIsJumpModalOpen] = useState<boolean>(false);
  const [jumpPageInput, setJumpPageInput] = useState<string>('1');
  const modalRef = useRef<HTMLDivElement | null>(null);
  const scrollRafRef = useRef<number | null>(null);
  const calcTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  // حساب الصفحة الحالية وإجمالي عدد الصفحات استناداً إلى .editable-content-stream وارتفاع المحتوى
  const calculatePagination = useCallback(() => {
    try {
      const primaryStream = (document.querySelector('.editable-content-stream') || 
                            document.getElementById('pages-wrapper')) as HTMLElement | null;
      
      const container = (document.getElementById('editor-main-container') ||
                         document.querySelector('.document-editor-container')) as HTMLElement | null;

      const pageElements = Array.from(
        document.querySelectorAll('.page-container, .word-page-editor, .page-sheet-wrapper')
      ) as HTMLElement[];

      let calculatedTotal = Math.max(1, fallbackPageCount);
      const pageStandardHeight = 1122;

      if (pageElements.length > 0) {
        calculatedTotal = pageElements.length;
      } else if (primaryStream) {
        const streamHeight = primaryStream.scrollHeight || 0;
        calculatedTotal = Math.max(1, Math.ceil(streamHeight / pageStandardHeight));
      }

      setTotalPages((prev) => (prev === calculatedTotal ? prev : calculatedTotal));

      let activePage = 1;
      const sel = window.getSelection();

      if (sel && sel.rangeCount > 0 && sel.anchorNode) {
        const anchorEl =
          sel.anchorNode.nodeType === Node.ELEMENT_NODE
            ? (sel.anchorNode as HTMLElement)
            : sel.anchorNode.parentElement;
        const pageIdxAttr = anchorEl?.closest?.('[data-page-index]')?.getAttribute('data-page-index');
        if (pageIdxAttr !== null && pageIdxAttr !== undefined) {
          const parsedIdx = parseInt(pageIdxAttr, 10);
          if (!Number.isNaN(parsedIdx)) {
            activePage = parsedIdx + 1;
          }
        } else {
          const range = sel.getRangeAt(0);
          const clientRects = range.getClientRects();
          let rect: DOMRect | null = clientRects.length > 0 ? clientRects[0] : range.getBoundingClientRect();

          if (!rect || (rect.top === 0 && rect.bottom === 0)) {
            const fallbackEl =
              range.startContainer.nodeType === Node.ELEMENT_NODE
                ? (range.startContainer as HTMLElement)
                : range.startContainer.parentElement;
            if (fallbackEl) {
              rect = fallbackEl.getBoundingClientRect();
            }
          }

          if (rect && rect.top !== 0) {
            if (pageElements.length > 0) {
              const containingPageIdx = pageElements.findIndex((pe) => {
                const pRect = pe.getBoundingClientRect();
                return rect!.top >= pRect.top - 20 && rect!.top <= pRect.bottom + 20;
              });
              if (containingPageIdx !== -1) activePage = containingPageIdx + 1;
            } else if (primaryStream) {
              const streamRect = primaryStream.getBoundingClientRect();
              const caretRelativeTop = rect.top - streamRect.top + primaryStream.scrollTop;
              activePage = Math.max(1, Math.ceil(caretRelativeTop / pageStandardHeight));
            }
          }
        }
      } else if (container && pageElements.length > 0) {
        const containerRect = container.getBoundingClientRect();
        const centerY = containerRect.top + container.clientHeight / 2;

        let closestIdx = 0;
        let minD = Infinity;
        pageElements.forEach((pe, idx) => {
          const r = pe.getBoundingClientRect();
          const d = Math.abs((r.top + r.bottom) / 2 - centerY);
          if (d < minD) { minD = d; closestIdx = idx; }
        });
        activePage = closestIdx + 1;
      } else if (primaryStream) {
        activePage = Math.max(1, Math.floor(primaryStream.scrollTop / pageStandardHeight) + 1);
      }

      const nextActive = Math.min(calculatedTotal, Math.max(1, activePage));
      setCurrentPage((prev) => (prev === nextActive ? prev : nextActive));
    } catch (e) {
      console.warn('Pagination engine notice:', e);
    }
  }, [fallbackPageCount]);

  useEffect(() => {
    calculatePagination();

    const container = (document.getElementById('editor-main-container') ||
      document.querySelector('.document-editor-container')) as HTMLElement | null;

    const handleScroll = () => {
      if (scrollRafRef.current !== null) return;
      scrollRafRef.current = requestAnimationFrame(() => {
        scrollRafRef.current = null;
        calculatePagination();
      });
    };

    const handleDeferredRecalc = () => {
      if (calcTimerRef.current) clearTimeout(calcTimerRef.current);
      calcTimerRef.current = setTimeout(() => {
        calcTimerRef.current = null;
        requestAnimationFrame(() => calculatePagination());
      }, 180);
    };

    if (container) {
      container.addEventListener('scroll', handleScroll, { passive: true });
    }
    document.addEventListener('selectionchange', handleDeferredRecalc);
    window.addEventListener('resize', handleScroll);

    const observer = new MutationObserver(() => handleDeferredRecalc());
    const streamEl = document.querySelector('.editable-content-stream') || document.getElementById('pages-wrapper');
    if (streamEl) {
      observer.observe(streamEl, { childList: true });
    }

    return () => {
      if (scrollRafRef.current !== null) {
        cancelAnimationFrame(scrollRafRef.current);
        scrollRafRef.current = null;
      }
      if (calcTimerRef.current) {
        clearTimeout(calcTimerRef.current);
        calcTimerRef.current = null;
      }
      if (container) {
        container.removeEventListener('scroll', handleScroll);
      }
      document.removeEventListener('selectionchange', handleDeferredRecalc);
      window.removeEventListener('resize', handleScroll);
      observer.disconnect();
    };
  }, [calculatePagination]);

  const jumpToPage = (pageNum: number) => {
    const targetNum = Math.min(totalPages, Math.max(1, pageNum));
    const pageElements = Array.from(
      document.querySelectorAll('.page-container, .word-page-editor, .page-sheet-wrapper, [data-doc-editor="true"]')
    ) as HTMLElement[];

    const targetEl = pageElements[targetNum - 1];
    if (targetEl) {
      targetEl.scrollIntoView({ behavior: 'smooth', block: 'start' });
      targetEl.focus();
      setCurrentPage(targetNum);
      if (onPageChange) onPageChange(targetNum);
    }
    setIsJumpModalOpen(false);
  };

  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      if (modalRef.current && !modalRef.current.contains(e.target as Node)) {
        setIsJumpModalOpen(false);
      }
    };
    if (isJumpModalOpen) {
      document.addEventListener('mousedown', handleClickOutside);
    }
    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
    };
  }, [isJumpModalOpen]);

  return (
    <div className={`relative inline-flex items-center gap-1.5 ${className}`} dir="rtl">
      {/* Dynamic Page Indicator Badge with Quick Jump Toggle */}
      <button
        type="button"
        onClick={() => {
          setJumpPageInput(String(currentPage));
          setIsJumpModalOpen((prev) => !prev);
        }}
        className="flex items-center gap-1 px-2 py-0.5 rounded bg-indigo-950/80 hover:bg-indigo-900/90 text-indigo-200 border border-indigo-700/60 hover:border-indigo-500 transition-all text-[9.5px] font-bold cursor-pointer group shadow-sm shrink-0"
        title="انقر للانتقال السريع وإدارة صفات المستند"
      >
        <FileText className="w-2.5 h-2.5 text-indigo-400 group-hover:scale-110 transition-transform" />
        <span className="font-mono">
          صفحة <b className="text-white font-extrabold">{currentPage}</b> من <b className="text-amber-300 font-extrabold">{totalPages}</b>
        </span>
        <ChevronUp className="w-2 h-2 text-indigo-400 opacity-60 group-hover:opacity-100" />
      </button>

      {/* Manual Page Controls (Add Page / Delete Page) */}
      <div className="flex items-center gap-1 bg-slate-900/80 p-0.5 rounded border border-slate-700/60">
        {onAddPage && (
          <button
            type="button"
            onClick={onAddPage}
            className="flex items-center gap-0.5 px-1 py-0.2 rounded bg-emerald-950/70 hover:bg-emerald-800 text-emerald-300 hover:text-white border border-emerald-700/50 text-[8.5px] font-bold transition cursor-pointer"
            title="إضافة صفحة جديدة يدوياً (+1)"
          >
            <Plus className="w-2.5 h-2.5" />
            <span className="hidden sm:inline">صفحة</span>
          </button>
        )}

        {onDeletePage && (
          <button
            type="button"
            onClick={onDeletePage}
            className="flex items-center gap-0.5 px-1 py-0.2 rounded bg-rose-950/70 hover:bg-rose-800 text-rose-300 hover:text-white border border-rose-700/50 text-[8.5px] font-bold transition cursor-pointer"
            title="حذف الصفحة الحالية / الأخيرة"
          >
            <Trash2 className="w-2.5 h-2.5" />
            <span className="hidden sm:inline">حذف</span>
          </button>
        )}

        {onResetTo5Pages && totalPages !== 5 && (
          <button
            type="button"
            onClick={onResetTo5Pages}
            className="flex items-center gap-0.5 px-1 py-0.2 rounded bg-amber-950/70 hover:bg-amber-800 text-amber-300 hover:text-white border border-amber-700/50 text-[8.5px] font-bold transition cursor-pointer"
            title="إعادة ضبط عدد الصفحات إلى 5 صفحات افتراضية"
          >
            <RotateCcw className="w-2 h-2" />
            <span className="font-mono text-[8px]">5 صفحات</span>
          </button>
        )}
      </div>

      {/* Quick Previous & Next Page Navigation Arrows */}
      {totalPages > 1 && (
        <div className="flex items-center gap-0.5">
          <button
            type="button"
            onClick={() => jumpToPage(currentPage - 1)}
            disabled={currentPage <= 1}
            className="p-0.5 rounded text-slate-400 hover:text-white disabled:opacity-30 disabled:pointer-events-none hover:bg-slate-700 transition cursor-pointer"
            title="الصفحة السابقة"
          >
            <ArrowRight className="w-2.5 h-2.5" />
          </button>
          <button
            type="button"
            onClick={() => jumpToPage(currentPage + 1)}
            disabled={currentPage >= totalPages}
            className="p-0.5 rounded text-slate-400 hover:text-white disabled:opacity-30 disabled:pointer-events-none hover:bg-slate-700 transition cursor-pointer"
            title="الصفحة التالية"
          >
            <ArrowLeft className="w-2.5 h-2.5" />
          </button>
        </div>
      )}

      {/* Jump to Page Popover Modal */}
      {isJumpModalOpen && (
        <div
          ref={modalRef}
          className="absolute bottom-full mb-1 right-0 bg-slate-900 border border-slate-700 rounded-lg shadow-xl p-2.5 z-50 text-slate-200 min-w-[220px] animate-in fade-in slide-in-from-bottom-2 duration-150"
        >
          <div className="flex items-center justify-between pb-1.5 mb-2 border-b border-slate-800 text-[10px] font-bold text-slate-300">
            <span className="flex items-center gap-1">
              <Hash className="w-3 h-3 text-indigo-400" />
              إدارة صفحات المستند
            </span>
            <span className="text-amber-400 text-[9px] font-mono font-extrabold">{totalPages} صفحات</span>
          </div>

          <form
            onSubmit={(e) => {
              e.preventDefault();
              const parsed = parseInt(jumpPageInput, 10);
              if (!isNaN(parsed)) {
                jumpToPage(parsed);
              }
            }}
            className="flex items-center gap-1.5 mb-2"
          >
            <input
              type="number"
              min={1}
              max={totalPages}
              value={jumpPageInput}
              onChange={(e) => setJumpPageInput(e.target.value)}
              className="w-16 bg-slate-800 border border-slate-600 rounded px-1.5 py-0.5 text-center text-xs text-white font-mono focus:outline-none focus:border-indigo-500"
              autoFocus
            />
            <button
              type="submit"
              className="flex-1 bg-indigo-600 hover:bg-indigo-500 text-white rounded px-2 py-1 text-[10px] font-bold transition cursor-pointer"
            >
              انتقال
            </button>
          </form>

          {/* Direct Manual Page Actions in Popover */}
          <div className="space-y-1 pt-1.5 border-t border-slate-800">
            {onAddPage && (
              <button
                type="button"
                onClick={() => {
                  onAddPage();
                  setIsJumpModalOpen(false);
                }}
                className="w-full flex items-center justify-between px-2 py-1 bg-emerald-950/60 hover:bg-emerald-900 text-emerald-300 rounded text-[10px] font-bold transition cursor-pointer"
              >
                <span className="flex items-center gap-1">
                  <Plus className="w-3 h-3 text-emerald-400" />
                  إضافة صفحة جديدة
                </span>
                <span className="text-[9px] font-mono text-emerald-400">+1</span>
              </button>
            )}

            {onDeletePage && totalPages > 1 && (
              <button
                type="button"
                onClick={() => {
                  onDeletePage();
                  setIsJumpModalOpen(false);
                }}
                className="w-full flex items-center justify-between px-2 py-1 bg-rose-950/60 hover:bg-rose-900 text-rose-300 rounded text-[10px] font-bold transition cursor-pointer"
              >
                <span className="flex items-center gap-1">
                  <Trash2 className="w-3 h-3 text-rose-400" />
                  حذف الصفحة الحالية
                </span>
                <span className="text-[9px] font-mono text-rose-400">-{currentPage}</span>
              </button>
            )}

            {onResetTo5Pages && (
              <button
                type="button"
                onClick={() => {
                  onResetTo5Pages();
                  setIsJumpModalOpen(false);
                }}
                className="w-full flex items-center justify-between px-2 py-1 bg-amber-950/60 hover:bg-amber-900 text-amber-300 rounded text-[10px] font-bold transition cursor-pointer"
              >
                <span className="flex items-center gap-1">
                  <RotateCcw className="w-3 h-3 text-amber-400" />
                  ضبط 5 صفحات افتراضية
                </span>
                <span className="text-[9px] font-mono text-amber-400">5P</span>
              </button>
            )}
          </div>
        </div>
      )}
    </div>
  );
});
