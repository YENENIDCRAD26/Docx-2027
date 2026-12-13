import React, { useState, useRef, useEffect, useCallback } from 'react';
import { FileText, Plus, Trash2, ZoomIn, ZoomOut, Layers, ScrollText } from 'lucide-react';
import { PageBreakDivider } from './PageBreakDivider';

export const DocumentEditor: React.FC = () => {
  const [pages, setPages] = useState<string[]>([
    `<p style="margin: 0 0 12px 0; line-height: 1.6; font-weight: bold; text-align: center;">بسم الله الرحمن الرحيم</p><p style="margin: 0 0 12px 0; line-height: 1.6;">أمام محكمة القفر الابتدائية...</p>`
  ]);
  const [activePageIndex, setActivePageIndex] = useState<number>(0);
  
  // ثوابت مقاسات A4 القياسية الموحدة لمنع التفاوت بين الويب والأندرويد
  const [zoomLevel, setZoomLevel] = useState<number>(100); // نسبة التكبير والتصحيح
  const [viewMode, setViewMode] = useState<'paginated' | 'continuous'>('paginated');

  const contentStreamRef = useRef<HTMLDivElement>(null);
  const pageRefs = useRef<(HTMLDivElement | null)[]>([]);

  // إحداثيات ثابتة لصفحة A4 (بالبكسل الموحد عند 96 DPI لضمان التوافق التام)
  const A4_WIDTH_PX = 794;  // يعادل 210 مم
  const A4_HEIGHT_PX = 1123; // يعادل 297 مم

  // عند التبديل إلى وضع الويب، اجمع النص مرة واحدة وأزل أي فواصل أو تكرارات ناتجة عن الصفحات
  const getUnifiedWebHtml = (pagesInput: string[]) => {
    const parser = new DOMParser();
    const seenBlocks = new Set<string>();
    const unifiedParts: string[] = [];

    pagesInput.forEach((pageContent) => {
      const doc = parser.parseFromString(pageContent, 'text/html');
      // إزالة أي عناصر فاصل صفحات مضمّنة داخل المحتوى
      doc.querySelectorAll('[data-page-break], .page-break-indicator').forEach((el) => el.remove());

      Array.from(doc.body.children).forEach((child) => {
        const normalizedText = child.textContent?.replace(/\s+/g, ' ').trim() || '';
        const outerHtml = child.outerHTML.trim();
        if (!outerHtml) return;

        // منع إدراج نفس الكتلة النصية المتطابقة مرتين متتاليتين أثناء التوحيد
        const signature = normalizedText || outerHtml;
        if (normalizedText && seenBlocks.has(signature)) {
          return;
        }
        if (normalizedText) {
          seenBlocks.add(signature);
        }
        unifiedParts.push(outerHtml);
      });
    });

    return unifiedParts.join('');
  };

  // توسيط المؤشر الرأسي التلقائي لحماية النص من الاختفاء خلف لوحة المفاتيح
  const scrollToActiveCaret = useCallback(() => {
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0 || !contentStreamRef.current) return;

    const range = selection.getRangeAt(0);
    const span = document.createElement('span');
    try {
      range.insertNode(span);
      const spanRect = span.getBoundingClientRect();
      const container = contentStreamRef.current;
      const containerRect = container.getBoundingClientRect();

      const targetScrollTop = container.scrollTop + (spanRect.top - containerRect.top) - (containerRect.height / 2) + (spanRect.height / 2);
      
      container.scrollTo({
        top: targetScrollTop,
        behavior: 'smooth'
      });

      span.remove();
    } catch (e) {}
  }, []);

  useEffect(() => {
    const handleSelectionChange = () => {
      const activeElement = document.activeElement;
      if (activeElement && activeElement.classList.contains('document-page')) {
        scrollToActiveCaret();
      }
    };

    document.addEventListener('selectionchange', handleSelectionChange);
    return () => document.removeEventListener('selectionchange', handleSelectionChange);
  }, [scrollToActiveCaret]);

  // التدفق التلقائي الموحد عند امتلاء الصفحة (بحد أقصى 10 صفحات)
  const handleContentInput = (index: number, newHtml: string) => {
    const updatedPages = [...pages];
    updatedPages[index] = newHtml;

    const pageElement = pageRefs.current[index];
    if (pageElement && pageElement.scrollHeight > A4_HEIGHT_PX - 100) {
      if (updatedPages.length < 10 && index === updatedPages.length - 1) {
        updatedPages.push(`<p style="margin: 0 0 12px 0; line-height: 1.6;"><br></p>`);
        setPages(updatedPages);
        setActivePageIndex(index + 1);
        return;
      }
    }

    setPages(updatedPages);
  };

  // إضافة صفحة جديدة بعد صفحة محددة عبر فاصل الصفحات
  const handleInsertBreakAfter = (afterPageIndex: number) => {
    if (pages.length >= 10) return;
    const updated = [...pages];
    updated.splice(afterPageIndex + 1, 0, `<p style="margin: 0 0 12px 0; line-height: 1.6;"><br></p>`);
    setPages(updated);
    setActivePageIndex(afterPageIndex + 1);
    setTimeout(() => {
      pageRefs.current[afterPageIndex + 1]?.focus();
    }, 30);
  };

  // إضافة صفحة جديدة يدوياً
  const handleAddPage = () => {
    if (pages.length < 10) {
      setPages([...pages, `<p style="margin: 0 0 12px 0; line-height: 1.6;"><br></p>`]);
      setActivePageIndex(pages.length);
    }
  };

  // حذف صفحة مع حماية بقاء صفحة واحدة على الأقل
  const handleDeletePage = (index: number) => {
    if (pages.length > 1) {
      const updated = pages.filter((_, idx) => idx !== index);
      setPages(updated);
      setActivePageIndex(Math.max(0, index - 1));
    }
  };

  return (
    <div className="flex flex-col h-screen bg-slate-900 select-none overflow-hidden" dir="rtl">
      
      {/* شريط الحالة والتحكم العلوي */}
      <div className="flex flex-wrap items-center justify-between px-4 py-2 bg-slate-800 border-b border-slate-700 text-xs text-slate-200 shrink-0 gap-2">
        <div className="flex items-center gap-2">
          <span className="font-bold flex items-center gap-1.5 text-blue-400">
            <FileText className="w-4 h-4" /> صفحات المستند:
          </span>
          <span className="px-2.5 py-1 bg-slate-900 text-blue-300 font-mono rounded border border-slate-700 text-[11px]">
            {pages.length} / 10 صفحة (وضع مطابق: ويب وأندرويد)
          </span>
        </div>

        {/* أزرار التحكم بالتكبير والتصغير */}
        <div className="flex items-center gap-1 bg-slate-900 px-2 py-1 rounded-lg border border-slate-700">
          <button
            type="button"
            onClick={() => setZoomLevel((z) => Math.max(50, z - 10))}
            className="p-1 hover:bg-slate-800 text-slate-400 hover:text-white rounded"
            title="تصغير"
          >
            <ZoomOut className="w-3.5 h-3.5" />
          </button>
          <span className="font-mono text-[11px] text-blue-400 w-9 text-center font-bold">
            {zoomLevel}%
          </span>
          <button
            type="button"
            onClick={() => setZoomLevel((z) => Math.min(200, z + 10))}
            className="p-1 hover:bg-slate-800 text-slate-400 hover:text-white rounded"
            title="تكبير"
          >
            <ZoomIn className="w-3.5 h-3.5" />
          </button>
        </div>

        {/* أزرار تبديل وضع العرض الموحد وإضافة صفحة */}
        <div className="flex items-center gap-2">
          <div className="flex items-center gap-1 bg-slate-900 p-1 rounded-lg border border-slate-700">
            <button
              type="button"
              onClick={() => setViewMode('paginated')}
              className={`flex items-center gap-1.5 px-3 py-1.5 rounded text-xs font-bold transition-colors cursor-pointer whitespace-nowrap ${
                viewMode === 'paginated'
                  ? 'bg-blue-600 text-white'
                  : 'bg-slate-800 hover:bg-slate-700 text-slate-300'
              }`}
            >
              <Layers className="w-3.5 h-3.5" />
              فواصل الصفحات (0.5cm)
            </button>

            <button
              type="button"
              onClick={() => setViewMode('continuous')}
              className={`flex items-center gap-1.5 px-3 py-1.5 rounded text-xs font-bold transition-colors cursor-pointer whitespace-nowrap ${
                viewMode === 'continuous'
                  ? 'bg-blue-600 text-white'
                  : 'bg-slate-800 hover:bg-slate-700 text-slate-300'
              }`}
            >
              <ScrollText className="w-3.5 h-3.5" />
              المستند المتصل
            </button>
          </div>

          {pages.length < 10 && (
            <button
              type="button"
              onClick={handleAddPage}
              className="flex items-center gap-1 px-3 py-1 bg-blue-600 hover:bg-blue-700 text-white rounded font-semibold shadow-xs transition cursor-pointer"
              title="إضافة صفحة جديدة"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>إضافة صفحة</span>
            </button>
          )}
        </div>
      </div>

      {/* حاوية محتوى المستندات الموحدة */}
      <div 
        ref={contentStreamRef}
        className="flex-1 overflow-y-auto p-4 sm:p-8 bg-slate-950 flex flex-col items-center gap-6 pb-[45vh]"
        style={{
          transform: zoomLevel !== 100 ? `scale(${zoomLevel / 100})` : undefined,
          transformOrigin: 'top center',
        }}
      >
        {viewMode === 'paginated' ? (
          // 📄 صفحات A4 مستقلة وثابتة المقاسات داخل حاوية تدفق واحدة (flex-col)
          <div className="flex flex-col items-center w-full">
            {pages.map((pageHtml, idx) => (
              <React.Fragment key={idx}>
                <div className="a4-page-sheet flex flex-col items-center relative group">
                  {pages.length > 1 && (
                    <button
                      type="button"
                      onClick={() => handleDeletePage(idx)}
                      className="absolute left-3 top-2 z-20 p-1.5 bg-rose-600/80 hover:bg-rose-600 text-white rounded-lg shadow-md opacity-0 group-hover:opacity-100 transition cursor-pointer flex items-center gap-1 text-[10px]"
                      title="حذف هذه الصفحة"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      <span>حذف الصفحة</span>
                    </button>
                  )}

                  <div
                    ref={(el) => {
                      pageRefs.current[idx] = el;
                    }}
                    onClick={() => setActivePageIndex(idx)}
                    className={`a4-page-editable document-page bg-white text-slate-900 shadow-2xl rounded-sm outline-none transition-all cursor-text relative ${activePageIndex === idx ? 'ring-2 ring-blue-500' : ''}`}
                    style={{
                      width: `${A4_WIDTH_PX}px`,
                      minHeight: `${A4_HEIGHT_PX}px`,
                      padding: '25mm',
                      boxSizing: 'border-box',
                      direction: 'rtl',
                      textAlign: 'right',
                      whiteSpace: 'pre-wrap',
                      wordBreak: 'normal',
                      overflowWrap: 'break-word',
                      overflow: 'visible'
                    }}
                    contentEditable={true}
                    suppressContentEditableWarning={true}
                    dangerouslySetInnerHTML={{ __html: pageHtml }}
                    onInput={(e) => handleContentInput(idx, e.currentTarget.innerHTML)}
                  />
                </div>

                {idx < pages.length - 1 && (
                  <PageBreakDivider
                    pageNumber={idx + 1}
                    pageIndex={idx}
                    onInsertBreak={handleInsertBreakAfter}
                  />
                )}
              </React.Fragment>
            ))}
          </div>
        ) : (
          // 📜 المستند المتصل الموحد
          <div
            onClick={() => setActivePageIndex(0)}
            className="document-page bg-white text-slate-900 shadow-2xl rounded-sm outline-none cursor-text relative ring-2 ring-blue-500"
            style={{
              width: `${A4_WIDTH_PX}px`,
              minHeight: `${A4_HEIGHT_PX}px`,
              padding: '25mm',
              boxSizing: 'border-box',
              wordBreak: 'break-word',
              overflowWrap: 'break-word'
            }}
            contentEditable={true}
            suppressContentEditableWarning={true}
            dangerouslySetInnerHTML={{ 
              __html: getUnifiedWebHtml(pages)
            }}
            onInput={(e) => {
              setPages([e.currentTarget.innerHTML]);
            }}
          />
        )}
      </div>

    </div>
  );
};

export default DocumentEditor;
