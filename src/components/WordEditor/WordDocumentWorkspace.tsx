import React, { useState, useRef, useEffect } from 'react';
import { 
  ArrowUpDown, Columns, Square, Layout, Hash, Plus 
} from 'lucide-react';
import { WordDocumentState } from '../../types';

interface WordWorkspaceProps {
  docState: WordDocumentState;
  onUpdateDoc: (partial: Partial<WordDocumentState>) => void;
  zoomLevel: number;
}

export type PaperSize = 'A4' | 'A3' | 'Letter' | 'Legal' | 'A5';
export type PageOrientation = 'portrait' | 'landscape';
export type PageMargin = 'normal' | 'narrow' | 'wide';

export const PAPER_DIMENSIONS: Record<PaperSize, { width: number; height: number; label: string }> = {
  A4: { width: 794, height: 1123, label: 'A4 (21 × 29.7 سم)' },
  A3: { width: 1123, height: 1587, label: 'A3 (29.7 × 42 سم)' },
  Letter: { width: 816, height: 1056, label: 'Letter (خطاب)' },
  Legal: { width: 816, height: 1344, label: 'Legal (قانوني)' },
  A5: { width: 559, height: 794, label: 'A5 (14.8 × 21 سم)' },
};

export const MARGIN_SIZES: Record<PageMargin, { padding: string; label: string }> = {
  normal: { padding: '96px 76px', label: 'عادي (2.5 سم)' },
  narrow: { padding: '48px 48px', label: 'ضيق (1.27 سم)' },
  wide: { padding: '96px 192px', label: 'عريض (هوامش واسعة)' },
};

export const WordDocumentWorkspace: React.FC<WordWorkspaceProps> = ({
  docState,
  onUpdateDoc,
  zoomLevel = 100,
}) => {
  const [paperSize, setPaperSize] = useState<PaperSize>('A4');
  const [orientation, setOrientation] = useState<PageOrientation>('portrait');
  const [marginType, setMarginType] = useState<PageMargin>('normal');
  const [pageBorder, setPageBorder] = useState<string>('1px solid #cbd5e1');
  const [pageBgColor, setPageBgColor] = useState<string>('#ffffff');
  const [showRulers, setShowRulers] = useState<boolean>(true);

  const editorRef = useRef<HTMLDivElement>(null);

  const handleInput = () => {
    if (editorRef.current) {
      onUpdateDoc({ contentHtml: editorRef.current.innerHTML });
    }
  };

  useEffect(() => {
    if (editorRef.current && docState.contentHtml !== editorRef.current.innerHTML) {
      editorRef.current.innerHTML = docState.contentHtml || '';
    }
  }, [docState.contentHtml]);

  const handleAddNewPage = () => {
    const pageBreakHtml = `<div class="word-page-break page-break w-full bg-gray-200 my-4 select-none" style="height: 0.4cm;" contenteditable="false" data-page-break="true"></div><div class="min-h-[200mm] outline-none" dir="rtl" contenteditable="true" data-doc-editor="true" style="direction: rtl; text-align: right; unicode-bidi: embed;"><p dir="rtl" style="text-align: right;"><br></p></div>`;
    if (editorRef.current) {
      editorRef.current.innerHTML += pageBreakHtml;
      onUpdateDoc({ contentHtml: editorRef.current.innerHTML });
      const editors = editorRef.current.parentElement?.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');
      const lastEditor = editors && editors.length > 0 ? editors[editors.length - 1] : null;
      if (lastEditor) {
        lastEditor.focus({ preventScroll: true });
        try {
          const sel = window.getSelection();
          const range = document.createRange();
          range.setStart(lastEditor.firstElementChild || lastEditor, 0);
          range.collapse(true);
          sel?.removeAllRanges();
          sel?.addRange(range);
        } catch {}
      }
    }
  };

  const currentDim = PAPER_DIMENSIONS[paperSize];
  const finalWidth = orientation === 'portrait' ? currentDim.width : currentDim.height;
  const finalHeight = orientation === 'portrait' ? currentDim.height : currentDim.width;

  return (
    <div 
      dir="rtl"
      className="word-workspace-container flex flex-col items-center flex-1 bg-slate-200 dark:bg-slate-950 overflow-auto select-text relative"
      style={{ minHeight: 'calc(100vh - 120px)' }}
    >
      {/* شريط إعدادات وتخطيط الصفحة */}
      <div className="flex items-center gap-3 bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 px-4 py-1.5 rounded-lg shadow-sm m-4 text-xs text-slate-700 dark:text-slate-200 z-20 sticky top-2">
        <div className="flex items-center gap-1.5 border-l pl-3 border-slate-200 dark:border-slate-700">
          <Layout size={14} className="text-blue-600" />
          <span>المقاس:</span>
          <select 
            value={paperSize} 
            onChange={(e) => setPaperSize(e.target.value as PaperSize)}
            className="bg-slate-50 dark:bg-slate-800 border rounded px-1.5 py-0.5 border-slate-300 dark:border-slate-600 outline-none"
          >
            {Object.entries(PAPER_DIMENSIONS).map(([key, val]) => (
              <option key={key} value={key}>{val.label}</option>
            ))}
          </select>
        </div>

        <div className="flex items-center gap-1.5 border-l pl-3 border-slate-200 dark:border-slate-700">
          <ArrowUpDown size={14} className="text-blue-600" />
          <span>الاتجاه:</span>
          <select 
            value={orientation} 
            onChange={(e) => setOrientation(e.target.value as PageOrientation)}
            className="bg-slate-50 dark:bg-slate-800 border rounded px-1.5 py-0.5 border-slate-300 dark:border-slate-600 outline-none"
          >
            <option value="portrait">عمودي</option>
            <option value="landscape">أفقي</option>
          </select>
        </div>

        <div className="flex items-center gap-1.5 border-l pl-3 border-slate-200 dark:border-slate-700">
          <Columns size={14} className="text-blue-600" />
          <span>الهوامش:</span>
          <select 
            value={marginType} 
            onChange={(e) => setMarginType(e.target.value as PageMargin)}
            className="bg-slate-50 dark:bg-slate-800 border rounded px-1.5 py-0.5 border-slate-300 dark:border-slate-600 outline-none"
          >
            {Object.entries(MARGIN_SIZES).map(([key, val]) => (
              <option key={key} value={key}>{val.label}</option>
            ))}
          </select>
        </div>

        <div className="flex items-center gap-1.5 border-l pl-3 border-slate-200 dark:border-slate-700">
          <Square size={14} className="text-blue-600" />
          <span>الإطار:</span>
          <select 
            value={pageBorder} 
            onChange={(e) => setPageBorder(e.target.value)}
            className="bg-slate-50 dark:bg-slate-800 border rounded px-1.5 py-0.5 border-slate-300 dark:border-slate-600 outline-none"
          >
            <option value="1px solid #cbd5e1">إطار خفيف</option>
            <option value="3px double #1e3a8a">إطار مزدوج</option>
            <option value="none">بدون إطار</option>
          </select>
        </div>

        <button 
          onClick={handleAddNewPage}
          className="flex items-center gap-1 bg-blue-600 hover:bg-blue-700 text-white px-2.5 py-1 rounded shadow transition"
        >
          <Plus size={13} />
          <span>إدراج صفحة</span>
        </button>
      </div>

      {/* حاوية العمل مع المساطر */}
      <div className="flex flex-col items-center pb-12 w-full">
        
        {/* مساحة العرض الرئيسية */}
        <div 
          className="relative transition-transform duration-200"
          style={{
            transform: `scale(${zoomLevel / 100})`,
            transformOrigin: 'top center',
            paddingTop: '0.3cm',
            paddingBottom: '2rem',
            paddingLeft: '2rem',
            paddingRight: '2rem'
          }}
        >
          {/* المسطرة الأفقية في الجانب العلوي */}
          {showRulers && (
            <div 
              className="absolute -top-6 right-0 bg-slate-100 dark:bg-slate-800 border-b border-x border-slate-300 dark:border-slate-700 flex items-end justify-between px-2 text-[9px] text-slate-500 select-none z-10"
              style={{ width: `${finalWidth}px`, height: '24px' }}
            >
              {Array.from({ length: 11 }).map((_, i) => (
                <div key={i} className="flex flex-col items-center">
                  <span>{i * 2}</span>
                  <div className="h-2 w-[1px] bg-slate-400"></div>
                </div>
              ))}
            </div>
          )}

          {/* المسطرة العمودية في الجانب الأيمن */}
          {showRulers && (
            <div 
              className="absolute top-0 -right-6 bg-slate-100 dark:bg-slate-800 border-l border-y border-slate-300 dark:border-slate-700 flex flex-col items-center justify-between py-2 text-[9px] text-slate-500 select-none z-10"
              style={{ width: '24px', height: `${finalHeight}px` }}
            >
              {Array.from({ length: 11 }).map((_, i) => (
                <div key={i} className="flex items-center">
                  <div className="w-2 h-[1px] bg-slate-400"></div>
                </div>
              ))}
            </div>
          )}

          {/* ورقة المستند */}
          <div 
            className="word-page-sheet bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 relative flex flex-col justify-between transition-all duration-200"
            style={{
              width: `${finalWidth}px`,
              minHeight: `${finalHeight}px`,
              padding: MARGIN_SIZES[marginType].padding,
              borderRadius: '6px',
              border: pageBorder === 'none' ? 'none' : '1px solid rgba(203, 213, 225, 0.9)',
              boxShadow: '0 16px 40px -8px rgba(15, 23, 42, 0.16), 0 0 1px 1px rgba(15, 23, 42, 0.08)',
              backgroundColor: pageBgColor
            }}
          >
            <div
              ref={editorRef}
              id="word-body-editable"
              dir={docState.direction || 'rtl'}
              data-doc-editor="true"
              contentEditable={true}
              onInput={handleInput}
              className="outline-none focus:outline-none flex-1 leading-relaxed text-right"
              style={{
                fontFamily: docState.fontFamily || "'Amiri', serif",
                fontSize: `${docState.fontSize || 14}pt`,
                color: docState.textColor || '#0f172a',
                direction: docState.direction || 'rtl',
                textAlign: docState.textAlign || 'right',
                unicodeBidi: 'embed',
              }}
            />
            
            <div className="w-full pt-4 mt-8 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-[11px] text-slate-400 select-none" contentEditable={false}>
              <span>Office Pro 2026</span>
              <div className="flex items-center gap-1 font-mono">
                <Hash size={12} />
                <span>الصفحة 1 من 1</span>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
