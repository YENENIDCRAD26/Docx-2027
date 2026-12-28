import React, { useState, useEffect, useRef } from 'react';
import { WordDocumentState } from '../../types';
import { 
  AlignJustify,
  FileText, 
  Layout, 
  StretchVertical, 
  Palette, 
  Frame, 
  Check, 
  ChevronDown, 
  SlidersHorizontal,
  Eye,
  EyeOff,
  SeparatorHorizontal,
  ScrollText,
  Hash,
} from 'lucide-react';
import { MarginsDropdownMenu } from './MarginsDropdownMenu';
import { getUnifiedMarginsCm, mergeLinkedFlowHtml } from '../../utils/paperDimensions';
import {
  isPageLinesEnabled,
  PAGE_LINE_COLOR_SWATCHES,
  PAGE_LINE_PRESETS,
  PAGE_LINE_SPACING_OPTIONS,
} from '../../utils/pageLinesConfig';
import { PageBackgroundMenuContent } from './PageBackgroundMenuContent';

export interface LayoutRibbonDispatcherProps {
  docState: WordDocumentState;
  onUpdateDoc: (updatedState: Partial<WordDocumentState>) => void;
  onOpenFillEffects?: (tab: 'gradient' | 'pattern' | 'picture') => void;
  className?: string;
}

const LayoutRibbonDispatcherComponent: React.FC<LayoutRibbonDispatcherProps> = ({
  docState,
  onUpdateDoc,
  onOpenFillEffects,
  className = '',
}) => {
  const [activeMenu, setActiveMenu] = useState<string | null>(null);
  const [menuCoords, setMenuCoords] = useState<{ top?: number; bottom?: number; right: number; maxHeight?: number } | null>(null);
  const containerRef = useRef<HTMLDivElement | null>(null);
  const savedSelectionRef = useRef<Range | null>(null);

  const captureEditorSelection = () => {
    try {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0) {
        const anchorEl =
          sel.anchorNode?.nodeType === 1
            ? (sel.anchorNode as HTMLElement)
            : sel.anchorNode?.parentElement;
        if (anchorEl?.closest('[data-doc-editor="true"], #word-body-editable')) {
          savedSelectionRef.current = sel.getRangeAt(0).cloneRange();
        }
      }
    } catch {}
  };

  // تتبع تحديد المحرر وإغلاق القوائم عند النقر خارجها
  useEffect(() => {
    const handleSelectionChange = () => captureEditorSelection();
    const handleClickOutside = (event: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(event.target as Node)) {
        setActiveMenu(null);
        setMenuCoords(null);
      }
    };
    document.addEventListener('selectionchange', handleSelectionChange);
    document.addEventListener('mousedown', handleClickOutside);
    return () => {
      document.removeEventListener('selectionchange', handleSelectionChange);
      document.removeEventListener('mousedown', handleClickOutside);
    };
  }, []);

  // حساب الإحداثيات الديناميكية لجعل القائمة منبثقة وعائمة أمام المستند بحرية
  const toggleMenu = (menuName: string, e: React.MouseEvent<HTMLButtonElement>) => {
    e.stopPropagation();
    captureEditorSelection();
    if (activeMenu === menuName) {
      setActiveMenu(null);
      setMenuCoords(null);
    } else {
      const rect = e.currentTarget.getBoundingClientRect();
      const openUpward = rect.top > window.innerHeight * 0.55;
      const right = Math.max(8, Math.min(window.innerWidth - 260, window.innerWidth - rect.right));
      setMenuCoords(
        openUpward
          ? {
              bottom: Math.max(8, window.innerHeight - rect.top + 6),
              right,
              maxHeight: Math.max(180, rect.top - 16),
            }
          : {
              top: rect.bottom + 6,
              right,
              maxHeight: Math.max(180, window.innerHeight - rect.bottom - 16),
            }
      );
      setActiveMenu(menuName);
    }
  };

  const applyLayoutProperty = (key: string, value: any) => {
    if (typeof onUpdateDoc === 'function') {
      onUpdateDoc({ [key]: value });
    }
    setActiveMenu(null);
    setMenuCoords(null);
  };

  const currentPaperSize = (docState as any)?.pageSize || docState?.paperSize || 'A4';
  const currentLineSpacing = docState?.lineSpacing ?? 1.15;
  const currentOrientation = docState?.orientation || 'portrait';
  const currentColumns = docState?.columns || 1;
  const currentBorder = docState?.pageBorderStyle || 'none';

  const isContinuousFlow = docState?.viewLayoutMode === 'continuous' || docState?.showPageBreaks === false;
  const pageBreaksEnabled = docState?.showPageBreaks !== false && docState?.viewLayoutMode !== 'continuous';
  const pageBreakMarksEnabled = pageBreaksEnabled && docState?.showPageBreakMarks !== false;
  const bordersEnabled = Boolean(
    docState?.showBorders && 
    (docState?.borderStyle || docState?.pageBorderStyle) && 
    docState?.borderStyle !== 'none' && 
    docState?.pageBorderStyle !== 'none'
  );
  const pageLinesEnabled = isPageLinesEnabled(docState);
  const currentPageLineStyle = docState?.pageLineStyle || 'none';
  const currentPageLineColor = docState?.pageLineColor || '#93c5fd';
  const currentPageLineSpacing = docState?.pageLineSpacing || 28;
  const currentMarginRule =
    docState?.pageLineMarginRule !== undefined
      ? Boolean(docState.pageLineMarginRule)
      : currentPageLineStyle === 'legal';

  const handleContinuousFlowToggle = () => {
    const nextContinuous = !isContinuousFlow;
    if (nextContinuous) {
      const mergedHtml = mergeLinkedFlowHtml(docState?.contentHtml || '');
      onUpdateDoc({
        viewLayoutMode: 'continuous',
        showPageBreaks: false,
        contentHtml: mergedHtml,
      });
    } else {
      onUpdateDoc({
        viewLayoutMode: 'paginated',
        showPageBreaks: true,
      });
    }
  };

  const handlePageBreakToggle = () => {
    const nextEnabled = !pageBreaksEnabled;
    onUpdateDoc({
      showPageBreaks: nextEnabled,
      viewLayoutMode: nextEnabled ? 'paginated' : 'continuous',
    });
  };

  const handlePageBreakMarksToggle = () => {
    if (!pageBreaksEnabled) {
      onUpdateDoc({
        showPageBreaks: true,
        viewLayoutMode: 'paginated',
        showPageBreakMarks: true,
      });
      return;
    }
    onUpdateDoc({
      showPageBreakMarks: !pageBreakMarksEnabled,
    });
  };

  const handleBorderToggle = () => {
    if (bordersEnabled) {
      onUpdateDoc({
        showBorders: false,
        borderStyle: 'none',
        pageBorderStyle: 'none',
        pageBorderPreset: 'none',
        pageBorderArt: 'none',
      });
    } else {
      onUpdateDoc({
        showBorders: true,
        borderStyle: 'court',
        pageBorderStyle: 'court',
        pageBorderPreset: 'box',
        pageBorderSides: { top: true, bottom: true, right: true, left: true },
        pageBorderArt: 'none',
      });
    }
  };

  return (
    <div 
      id="tab-layout-content"
      ref={containerRef}
      onMouseDown={(e) => {
        const t = e.target as HTMLElement;
        if (t.closest('button') && !t.closest('input, select, textarea, label')) {
          e.preventDefault();
        }
      }}
      className={`ribbon-toolbar-row flex flex-col gap-1 px-2 py-1 bg-gradient-to-b from-sky-50 via-sky-100/85 to-blue-100/75 border-b border-sky-200/80 select-none text-[11px] relative z-40 w-full ${className}`} 
      dir="rtl"
    >
      {/* السطر الأول: فواصل الصفحات، حدود وإطارات الصفحة، اتجاه الورقة */}
      <div className="ribbon-scroll-row gap-1.5">
        {/* مجموعة إعدادات الصفحة السريعة: فواصل الصفحات وإطار الصفحة */}
        <div className="toolbar-group flex items-center gap-1.5 shrink-0 pl-2 ml-0.5 border-l border-sky-300/65">
        {/* مفتاح تبديل وضع «التدفق المستمر» لدمج كافة صفحات المستند في حاوية واحدة متصلة */}
        <button
          id="toggleContinuousFlowBtn"
          type="button"
          role="switch"
          aria-checked={isContinuousFlow}
          className={`flex items-center gap-1.5 px-2.5 h-[28px] rounded-lg text-[11px] transition cursor-pointer shadow-2xs border ${
            isContinuousFlow
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
              : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
          }`}
          onClick={handleContinuousFlowToggle}
          title={isContinuousFlow ? 'إلغاء وضع التدفق المستمر والعودة لصفحات المستند المنفصلة' : 'تفعيل وضع «التدفق المستمر» (دمج كافة صفحات المستند في حاوية واحدة بدون فواصل مع تدفق سلس)'}
        >
          <ScrollText className={`w-3.5 h-3.5 shrink-0 ${isContinuousFlow ? 'text-amber-800' : 'text-sky-700'}`} />
          <span className={`w-6 h-3.5 rounded-full relative transition-colors shrink-0 ${isContinuousFlow ? 'bg-amber-500' : 'bg-slate-300'}`}>
            <span className={`absolute top-0.5 w-2.5 h-2.5 rounded-full bg-white shadow-2xs transition-all ${isContinuousFlow ? 'left-0.5' : 'right-0.5'}`} />
          </span>
          <span>التدفق المستمر: {isContinuousFlow ? 'مفعل' : 'معطل'}</span>
        </button>

        {/* زر إظهار / إخفاء فواصل الصفحات المحسن */}
        <button
          id="togglePageBreaksBtn"
          type="button"
          className={`flex items-center gap-1.5 px-2.5 h-[28px] rounded-lg text-[11px] transition cursor-pointer shadow-2xs border ${
            pageBreaksEnabled 
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold' 
              : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
          }`}
          onClick={handlePageBreakToggle}
          title={pageBreaksEnabled ? 'إخفاء فواصل الصفحات (عرض مستمر متواصل)' : 'إظهار فواصل الصفحات (عرض صفحات A4 منفصلة)'}
        >
          {pageBreaksEnabled ? (
            <Eye className="w-3.5 h-3.5 text-amber-800 shrink-0" />
          ) : (
            <EyeOff className="w-3.5 h-3.5 text-slate-500 shrink-0" />
          )}
          <SeparatorHorizontal className={`w-3.5 h-3.5 shrink-0 ${pageBreaksEnabled ? 'text-amber-700' : 'text-slate-400'}`} />
          <span>{pageBreaksEnabled ? 'فواصل الصفحات: ظاهرة' : 'فواصل الصفحات: مخفية'}</span>
        </button>

        {/* تبديل إظهار/إخفاء علامات فواصل الصفحات المرئية داخل وضع المستند */}
        <button
          id="togglePageBreakMarksBtn"
          type="button"
          role="switch"
          aria-checked={pageBreakMarksEnabled}
          className={`flex items-center gap-1.5 px-2.5 h-[28px] rounded-lg text-[11px] transition cursor-pointer shadow-2xs border ${
            pageBreakMarksEnabled
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
              : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
          }`}
          onClick={handlePageBreakMarksToggle}
          title={pageBreakMarksEnabled ? 'إخفاء علامات وحدود فواصل الصفحات المرئية داخل وضع المستند' : 'إظهار علامات فواصل الصفحات والحدود المرئية داخل وضع المستند لتحرير أدق'}
        >
          <span
            className={`w-6 h-3.5 rounded-full relative transition-colors shrink-0 ${
              pageBreakMarksEnabled ? 'bg-amber-500' : 'bg-slate-300'
            }`}
          >
            <span
              className={`absolute top-0.5 w-2.5 h-2.5 rounded-full bg-white shadow-2xs transition-all ${
                pageBreakMarksEnabled ? 'left-0.5' : 'right-0.5'
              }`}
            />
          </span>
          <span>علامات الفواصل</span>
        </button>

        {/* زر إطار وحدود الصفحة */}
        <button
          id="toggleBordersBtn"
          type="button"
          className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg text-[11px] transition cursor-pointer shadow-2xs border ${
            bordersEnabled
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
              : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
          }`}
          onClick={handleBorderToggle}
          title={bordersEnabled ? 'إخفاء وحذف إطار وحدود الصفحة' : 'إضافة وتفعيل إطار رسمي للصفحة'}
        >
          <Frame className={`w-3.5 h-3.5 shrink-0 ${bordersEnabled ? 'text-amber-800' : 'text-sky-700'}`} />
          <span>{bordersEnabled ? 'إطار الصفحة: مفعل' : 'بدون إطار'}</span>
        </button>
      </div>

      {/* أزرار اتجاه الورقة المباشرة */}
      <div className="flex items-center gap-0.5 bg-[#eef3f9] p-0.5 h-[28px] rounded-lg border border-slate-300/80 shadow-2xs shrink-0">
        <button
          type="button"
          onClick={() => applyLayoutProperty('orientation', 'portrait')}
          className={`px-3 h-full rounded-md cursor-pointer transition text-[11px] flex items-center ${
            currentOrientation !== 'landscape' ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 font-bold shadow-2xs' : 'text-slate-800 hover:bg-sky-100/80 font-semibold'
          }`}
        >
          عمودي
        </button>
        <div className="w-px h-3.5 bg-sky-300/55 shrink-0" />
        <button
          type="button"
          onClick={() => applyLayoutProperty('orientation', 'landscape')}
          className={`px-3 h-full rounded-md cursor-pointer transition text-[11px] flex items-center ${
            currentOrientation === 'landscape' ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 font-bold shadow-2xs' : 'text-slate-800 hover:bg-sky-100/80 font-semibold'
          }`}
        >
          أفقي
        </button>
      </div>
      </div>

      {/* السطر الثاني: الورق، الهوامش، إطارات المستند، التباعد، الألوان، السمة، الأعمدة، الترقيم */}
      <div className="ribbon-scroll-row gap-1.5">
      {/* 1. قائمة مقاسات وأحجام الورق الموسعة */}
      <div className="relative shrink-0">
        <button
          type="button"
          onClick={(e) => toggleMenu('pageSize', e)}
          className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg border text-[11px] cursor-pointer transition shadow-2xs ${
            activeMenu === 'pageSize'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
          }`}
        >
          <FileText className={`w-3.5 h-3.5 shrink-0 ${activeMenu === 'pageSize' ? 'text-amber-800' : 'text-sky-700'}`} />
          <span>الورق: {currentPaperSize}</span>
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
        </button>

        {activeMenu === 'pageSize' && menuCoords && (
          <div 
            className="fixed w-56 bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 ring-1 ring-sky-950/5 z-[99999] p-1.5 space-y-1 text-right max-h-72 overflow-y-auto"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
          >
            <div className="px-2 py-1 text-[11px] font-bold text-slate-600 border-b border-sky-100">
              قائمة مقاسات الورق الموسعة:
            </div>
            {[
              { id: 'A4', label: 'A4 (210 × 297 مم)', desc: 'القياسي للمستندات' },
              { id: 'A3', label: 'A3 (297 × 420 مم)', desc: 'للمخططات واللوحات الواسعة' },
              { id: 'A5', label: 'A5 (148 × 210 مم)', desc: 'للكتيبات والدفاتر' },
              { id: 'A6', label: 'A6 (105 × 148 مم)', desc: 'للبطاقات والملاحظات' },
              { id: 'Letter', label: 'Letter (216 × 279 مم)', desc: 'المراسلات القياسية' },
              { id: 'Legal', label: 'Legal (216 × 356 مم)', desc: 'العقود والمذكرات القانونية' },
              { id: 'Executive', label: 'Executive (184 × 267 مم)', desc: 'مذكرات تنفيذية' },
              { id: 'B4', label: 'B4 (250 × 353 مم)', desc: 'حجم متوسط' },
              { id: 'B5', label: 'B5 (176 × 250 مم)', desc: 'للكتب والمذكرات' },
            ].map((size) => (
              <button
                key={size.id}
                type="button"
                onClick={() => applyLayoutProperty('pageSize', size.id)}
                className={`w-full text-right px-2.5 py-1.5 rounded-lg text-xs transition cursor-pointer flex items-center justify-between ${
                  currentPaperSize === size.id
                    ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 font-bold shadow-2xs'
                    : 'hover:bg-sky-50 text-slate-800'
                }`}
              >
                <div>
                  <div className="font-bold">{size.label}</div>
                  <div className={`text-[10px] ${currentPaperSize === size.id ? 'text-amber-800' : 'text-slate-400'}`}>{size.desc}</div>
                </div>
                {currentPaperSize === size.id && <Check className="w-3.5 h-3.5 text-amber-700 shrink-0" />}
              </button>
            ))}
          </div>
        )}
      </div>

      {/* 3. قائمة الهوامش الموسعة */}
      <div className="relative shrink-0">
        <button
          type="button"
          onClick={(e) => toggleMenu('margins', e)}
          className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg border text-[11px] cursor-pointer transition shadow-2xs ${
            activeMenu === 'margins'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
          }`}
        >
          <Layout className={`w-3.5 h-3.5 shrink-0 ${activeMenu === 'margins' ? 'text-amber-800' : 'text-sky-700'}`} />
          <span>الهوامش</span>
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
        </button>

        {activeMenu === 'margins' && menuCoords && (
          <div 
            className="fixed z-[99999]"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
          >
            <MarginsDropdownMenu 
              activeMargin={docState.margins as string}
              initialCustomMargins={getUnifiedMarginsCm(docState.margins as string, docState.customMargins)}
              onSelectMargin={(_val, id, customObj, keepOpen) => {
                onUpdateDoc({ 
                  margins: id as any,
                  customMargins: customObj || getUnifiedMarginsCm(id),
                  marginTopBottom: undefined, 
                  marginLeftRight: undefined, 
                });
                requestAnimationFrame(() => {
                  try {
                    window.dispatchEvent(new CustomEvent('word-force-reflow-pagination'));
                  } catch {}
                });
                if (!keepOpen) {
                  setActiveMenu(null);
                  setMenuCoords(null);
                }
              }}
            />
          </div>
        )}
      </div>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* 4. قائمة إطارات وحدود الصفحة الموسعة مع ميزة تفعيل وإخفاء الإطار */}
      <div className="flex items-center gap-1 shrink-0">
        <div className="relative">
          <button
            type="button"
            onClick={(e) => toggleMenu('borders', e)}
            className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg border text-[11px] cursor-pointer transition shadow-2xs ${
              activeMenu === 'borders' || (docState?.showBorders && docState?.borderStyle !== 'none') 
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold' 
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
            }`}
            title="إطارات وحدود الصفحة (تفعيل إضافة إطار أو بدون إطار)"
          >
            <Frame className={`w-3.5 h-3.5 shrink-0 ${activeMenu === 'borders' || (docState?.showBorders && docState?.borderStyle !== 'none') ? 'text-amber-800' : 'text-sky-700'}`} />
            <span>إطارات المستند</span>
            <span className={`text-[9.5px] px-1.5 py-0.2 rounded font-bold ${
              docState?.showBorders && docState?.borderStyle !== 'none'
                ? 'bg-amber-200/80 text-amber-950'
                : 'bg-slate-200/80 text-slate-600'
            }`}>
              {docState?.showBorders && docState?.borderStyle !== 'none' ? 'مفعل' : 'بدون إطار'}
            </span>
            <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
          </button>

          {activeMenu === 'borders' && menuCoords && (
            <div 
              className="fixed w-76 bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 ring-1 ring-sky-950/5 z-[99999] p-2 space-y-2 text-right max-h-80 overflow-y-auto"
              style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
            >
              <div className="px-2 py-1 text-[11px] font-bold text-slate-700 border-b border-sky-100 flex items-center justify-between">
                <span>إطارات وحدود المستند (Page Borders):</span>
                <button
                  type="button"
                  onClick={() => {
                    onUpdateDoc({ showBorders: false, borderStyle: 'none', pageBorderStyle: 'none', pageBorderArt: 'none', pageBorderPreset: 'none' });
                    setActiveMenu(null);
                    setMenuCoords(null);
                  }}
                  className="text-[10px] text-rose-600 hover:text-rose-800 font-bold cursor-pointer"
                >
                  ✕ إخفاء الإطار
                </button>
              </div>

              {/* Quick Actions Header: إضافة إطار / بدون إطار */}
              <div className="grid grid-cols-2 gap-1.5 pb-1 border-b border-slate-100">
                <button
                  type="button"
                  onClick={() => {
                    onUpdateDoc({ showBorders: false, borderStyle: 'none', pageBorderStyle: 'none', pageBorderArt: 'none', pageBorderPreset: 'none' });
                    setActiveMenu(null);
                    setMenuCoords(null);
                  }}
                  className={`p-1.5 rounded-lg border font-bold text-xs flex items-center justify-center gap-1.5 transition cursor-pointer ${
                    !docState?.showBorders || docState?.borderStyle === 'none'
                      ? 'bg-rose-50 border-rose-400 text-rose-800 ring-1 ring-rose-300'
                      : 'bg-white border-slate-200 hover:bg-rose-50 text-slate-700'
                  }`}
                >
                  <span>🚫</span>
                  <span>بدون إطار (إخفاء)</span>
                </button>

                <button
                  type="button"
                  onClick={() => {
                    onUpdateDoc({ showBorders: true, borderStyle: 'court', pageBorderStyle: 'court' });
                    setActiveMenu(null);
                    setMenuCoords(null);
                  }}
                  className={`p-1.5 rounded-lg border font-bold text-xs flex items-center justify-center gap-1.5 transition cursor-pointer ${
                    docState?.showBorders && docState?.borderStyle !== 'none'
                      ? 'bg-emerald-50 border-emerald-500 text-emerald-800 ring-1 ring-emerald-300'
                      : 'bg-white border-slate-200 hover:bg-emerald-50 text-slate-700'
                  }`}
                >
                  <span>🖼️</span>
                  <span>إضافة إطار الصفحة</span>
                </button>
              </div>

              {/* Full border styles list */}
              <div className="space-y-1">
                {[
                  { id: 'none', label: 'بدون إطار (صفحة ناصعة بدون حدود)', icon: '🚫' },
                  { id: 'single', label: 'إطار أحادي بسيط (1pt Single Line)', icon: '▢' },
                  { id: 'double', label: 'إطار كحلي مزدوج (Double Navy)', icon: '⧉' },
                  { id: 'court', label: 'إطار مذكرات المحاكم والدعاوى (رسمي معتمد)', icon: '⚖️' },
                  { id: 'royal', label: 'إطار أندلسي ملكي مزخرف (Royal Frame)', icon: '❖' },
                  { id: 'islamic', label: 'إطار زخرفي إسلامي ديواني (Islamic)', icon: '◈' },
                  { id: 'certificate', label: 'إطار شهادات التقدير والوثائق المعتمدة', icon: '🎖️' },
                  { id: 'gold', label: 'إطار ذهبي فاخر (Gold Ornate)', icon: '✨' },
                  { id: 'shadow', label: 'إطار مجسم مع ظل بارز (3D Shadow Box)', icon: '❐' },
                  { id: 'dashed', label: 'إطار مقطع / منقط رسمي (Dashed Border)', icon: '╌' },
                  { id: 'triple', label: 'إطار ثلاثي الخطوط فاخر (Triple Line)', icon: '☰' },
                ].map((b) => {
                  const isCurrent = (b.id === 'none' && (!docState?.showBorders || docState?.borderStyle === 'none')) ||
                    (docState?.showBorders && (docState?.borderStyle === b.id || docState?.pageBorderStyle === b.id));
                  return (
                    <button
                      key={b.id}
                      type="button"
                      onClick={() => {
                        const isNone = b.id === 'none';
                        const isArt = ['royal', 'islamic', 'certificate', 'gold'].includes(b.id);
                        onUpdateDoc({
                          showBorders: !isNone,
                          borderStyle: b.id as any,
                          pageBorderStyle: b.id as any,
                          pageBorderPreset: isNone ? 'none' : (b.id === 'shadow' ? 'shadow' : 'box'),
                          pageBorderSides: { top: !isNone, bottom: !isNone, right: !isNone, left: !isNone },
                          pageBorderArt: isArt ? b.id : 'none',
                        });
                        setActiveMenu(null);
                        setMenuCoords(null);
                      }}
                      className={`w-full text-right px-2.5 py-1.5 rounded-lg text-xs transition flex items-center justify-between font-bold cursor-pointer ${
                        isCurrent
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 shadow-2xs'
                          : 'hover:bg-sky-50 text-slate-800'
                      }`}
                    >
                      <div className="flex items-center gap-2">
                        <span>{b.icon}</span>
                        <span>{b.label}</span>
                      </div>
                      {isCurrent && <Check className="w-3.5 h-3.5 text-amber-700 shrink-0" />}
                    </button>
                  );
                })}
              </div>
            </div>
          )}
        </div>

        {/* 4b. قائمة تسطير الصفحة السريعة */}
        <div className="relative shrink-0">
          <button
            type="button"
            onClick={(e) => toggleMenu('pageLines', e)}
            className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg border text-[11px] cursor-pointer transition shadow-2xs ${
              activeMenu === 'pageLines' || pageLinesEnabled
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
            }`}
            title="تسطير الصفحة (مسطر، قانوني، مربعات، نقطي)"
          >
            <AlignJustify className={`w-3.5 h-3.5 shrink-0 ${pageLinesEnabled || activeMenu === 'pageLines' ? 'text-amber-800' : 'text-sky-700'}`} />
            <span>تسطير الصفحة</span>
            <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
          </button>

          {activeMenu === 'pageLines' && menuCoords && (
            <div
              className="fixed w-72 bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 ring-1 ring-sky-950/5 z-[99999] p-2.5 space-y-2 text-right max-h-80 overflow-y-auto"
              style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
            >
              <div className="px-1 pb-1 text-[11px] font-bold text-slate-700 border-b border-sky-100 flex items-center justify-between">
                <span>نمط تسطير الصفحة (Page Lines):</span>
                {pageLinesEnabled && (
                  <button
                    type="button"
                    onClick={() => {
                      onUpdateDoc({ pageLineStyle: 'none', pageLineMarginRule: false });
                      setActiveMenu(null);
                      setMenuCoords(null);
                    }}
                    className="text-[10px] text-rose-600 hover:text-rose-800 font-bold cursor-pointer"
                  >
                    ✕ إلغاء التسطير
                  </button>
                )}
              </div>

              <div className="space-y-1 max-h-44 overflow-y-auto pl-0.5">
                {PAGE_LINE_PRESETS.map((preset) => {
                  const isCurrent = currentPageLineStyle === preset.id;
                  return (
                    <button
                      key={preset.id}
                      type="button"
                      onClick={() => {
                        onUpdateDoc({
                          pageLineStyle: preset.id,
                          pageLineSpacing: preset.defaultSpacing,
                          pageLineColor: preset.defaultColor || currentPageLineColor,
                          pageLineMarginRule:
                            preset.id === 'none'
                              ? false
                              : preset.defaultMarginRule !== undefined
                              ? preset.defaultMarginRule
                              : currentMarginRule,
                        });
                        setActiveMenu(null);
                        setMenuCoords(null);
                      }}
                      className={`w-full text-right px-2.5 py-1.5 rounded-lg text-xs transition flex items-center justify-between font-bold cursor-pointer ${
                        isCurrent
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 shadow-2xs'
                          : 'hover:bg-sky-50 text-slate-800'
                      }`}
                    >
                      <span className="flex items-center gap-2">
                        <span>{preset.icon}</span>
                        <span>{preset.name}</span>
                      </span>
                      {isCurrent && <Check className="w-3.5 h-3.5 text-amber-700 shrink-0" />}
                    </button>
                  );
                })}
              </div>

              <div className="pt-1.5 border-t border-sky-100 space-y-2">
                <div className="flex items-center justify-between text-[11px] font-bold text-slate-600">
                  <span>لون التسطير:</span>
                  <div className="flex items-center gap-1">
                    {PAGE_LINE_COLOR_SWATCHES.slice(0, 6).map((sw) => (
                      <button
                        key={sw.color}
                        type="button"
                        onClick={() => onUpdateDoc({ pageLineColor: sw.color })}
                        className={`w-4 h-4 rounded-full border cursor-pointer transition ${
                          currentPageLineColor.toLowerCase() === sw.color.toLowerCase()
                            ? 'ring-2 ring-amber-500 scale-110'
                            : 'border-slate-300'
                        }`}
                        style={{ backgroundColor: sw.color }}
                        title={sw.label}
                      />
                    ))}
                  </div>
                </div>

                <div className="flex items-center justify-between text-[11px] font-bold text-slate-600">
                  <span>تباعد التسطير:</span>
                  <div className="flex items-center gap-1">
                    {PAGE_LINE_SPACING_OPTIONS.map((sp) => (
                      <button
                        key={sp.value}
                        type="button"
                        onClick={() =>
                          onUpdateDoc({
                            pageLineSpacing: sp.value,
                            ...(currentPageLineStyle === 'none' ? { pageLineStyle: 'ruled' } : {}),
                          })
                        }
                        className={`px-1.5 py-0.5 rounded text-[10px] border cursor-pointer ${
                          currentPageLineSpacing === sp.value
                            ? 'bg-sky-700 text-white border-sky-700 font-bold'
                            : 'bg-slate-100 border-slate-300 text-slate-700'
                        }`}
                      >
                        {sp.label}
                      </button>
                    ))}
                  </div>
                </div>

                <button
                  type="button"
                  onClick={() =>
                    onUpdateDoc({
                      pageLineMarginRule: !currentMarginRule,
                      ...(currentPageLineStyle === 'none' && !currentMarginRule ? { pageLineStyle: 'ruled' } : {}),
                    })
                  }
                  className={`w-full py-1.5 px-2.5 rounded-lg border text-[11px] font-bold flex items-center justify-between cursor-pointer transition ${
                    currentMarginRule
                      ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950'
                      : 'bg-[#eef3f9] border-slate-300 text-slate-700 hover:bg-sky-50'
                  }`}
                >
                  <span>خط الهامش العمودي الجانبي</span>
                  <span>{currentMarginRule ? 'مفعل ✓' : 'معطل'}</span>
                </button>
              </div>
            </div>
          )}
        </div>
      </div>

      {/* 5. قائمة تباعد الأسطر والفقرات الموسعة */}
      <div className="relative shrink-0">
        <button
          type="button"
          onClick={(e) => toggleMenu('lineSpacing', e)}
          className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg border text-[11px] cursor-pointer transition shadow-2xs ${
            activeMenu === 'lineSpacing'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
          }`}
        >
          <StretchVertical className={`w-3.5 h-3.5 shrink-0 ${activeMenu === 'lineSpacing' ? 'text-amber-800' : 'text-sky-700'}`} />
          <span>التباعد: {currentLineSpacing}</span>
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
        </button>

        {activeMenu === 'lineSpacing' && menuCoords && (
          <div 
            className="fixed w-52 bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 ring-1 ring-sky-950/5 z-[99999] p-2 space-y-2 text-right max-h-72 overflow-y-auto"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
          >
            <div className="px-1 text-[11px] font-bold text-slate-600 border-b border-sky-100 pb-1">
              خيارات تباعد الأسطر الموسعة:
            </div>
            <div className="grid grid-cols-2 gap-1.5">
              {[
                { val: 1.0, label: '1.0 مفرد' },
                { val: 1.15, label: '1.15 قياسي' },
                { val: 1.25, label: '1.25 متوازن' },
                { val: 1.5, label: '1.5 سطر ونصف' },
                { val: 1.8, label: '1.8 واسع' },
                { val: 2.0, label: '2.0 مزدوج' },
                { val: 2.5, label: '2.5 عريض' },
                { val: 3.0, label: '3.0 ثلاثي' },
              ].map((item) => (
                <button
                  key={item.val}
                  type="button"
                  onClick={() => applyLayoutProperty('lineSpacing', item.val)}
                  className={`py-1.5 rounded-lg font-bold text-center border text-xs cursor-pointer transition ${
                    currentLineSpacing === item.val
                      ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 shadow-2xs'
                      : 'bg-[#eef3f9] border-slate-200 text-slate-800 hover:bg-sky-100/70'
                  }`}
                >
                  {item.label}
                </button>
              ))}
            </div>
          </div>
        )}
      </div>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* 6. قائمة لون خلفية الصفحة الموسعة */}
      <div className="relative shrink-0">
        <button
          type="button"
          onClick={(e) => toggleMenu('pageColor', e)}
          className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg border text-[11px] cursor-pointer transition shadow-2xs ${
            activeMenu === 'pageColor'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
          }`}
          title="تغيير لون ورقة المستند داخل المحرر"
        >
          <Palette className="w-3.5 h-3.5 text-amber-600 shrink-0" />
          <span>لون الورقة</span>
          <div className="w-2.5 h-2.5 rounded-full border border-slate-400" style={{ backgroundColor: docState?.pageBgColor || '#ffffff' }} />
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
        </button>

        {activeMenu === 'pageColor' && menuCoords && (
          <div 
            className="fixed w-72 bg-white/95 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 ring-1 ring-sky-950/5 z-[99999] p-2.5 text-right max-h-[80vh] overflow-y-auto"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
          >
            <PageBackgroundMenuContent
              docState={docState}
              onUpdateDoc={onUpdateDoc}
              onOpenFillEffects={(tab) => onOpenFillEffects?.(tab)}
              onClose={() => {
                setActiveMenu(null);
                setMenuCoords(null);
              }}
            />
          </div>
        )}
      </div>
      {/* 6.5 Document Theme Color */}
      <div className="relative shrink-0">
        <button
          type="button"
          onClick={(e) => toggleMenu('themeColor', e)}
          className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg border text-[11px] cursor-pointer transition shadow-2xs ${
            activeMenu === 'themeColor'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
          }`}
          title="لون السمة الرئيسية للمستند (العناوين، الإطارات، والاقتباسات)"
        >
          <Palette className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
          <span>سمة المستند</span>
          <div className="w-2.5 h-2.5 rounded-sm border border-slate-400" style={{ backgroundColor: docState?.themeColor || '#2563eb' }} />
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
        </button>

        {activeMenu === 'themeColor' && menuCoords && (
          <div 
            className="fixed w-64 bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 ring-1 ring-sky-950/5 z-[99999] p-2.5 space-y-2 text-right max-h-80 overflow-y-auto"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
          >
            <div className="px-1 text-[11px] font-bold text-slate-600 border-b border-sky-100 pb-1 flex items-center justify-between">
              <span>اختر لون سمة المستند:</span>
              <button
                type="button"
                onClick={() => {
                  onUpdateDoc({ themeColor: '#2563eb', borderColor: '#1e3a8a' });
                  setActiveMenu(null);
                  setMenuCoords(null);
                }}
                className="text-[10px] text-indigo-600 hover:underline font-bold cursor-pointer"
              >
                افتراضي
              </button>
            </div>
            <div className="grid grid-cols-2 gap-1.5">
              {[
                { color: '#2563eb', label: 'أزرق احترافي' },
                { color: '#16a34a', label: 'أخضر زمردي' },
                { color: '#dc2626', label: 'أحمر مرجاني' },
                { color: '#9333ea', label: 'بنفسجي ملكي' },
                { color: '#ea580c', label: 'برتقالي حيوي' },
                { color: '#0891b2', label: 'سيان هادئ' },
                { color: '#4f46e5', label: 'نيلي غامق' },
                { color: '#1e293b', label: 'رمادي فحمي' },
              ].map((item) => {
                const isSelected = (docState?.themeColor || '#2563eb').toLowerCase() === item.color.toLowerCase();
                return (
                  <button
                    key={item.color}
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      onUpdateDoc({
                        themeColor: item.color,
                        borderColor: item.color,
                      });
                      setActiveMenu(null);
                      setMenuCoords(null);
                    }}
                    className={`p-1.5 rounded-lg border flex items-center justify-between gap-1.5 font-bold text-xs cursor-pointer transition ${
                      isSelected
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 shadow-2xs'
                        : 'border-slate-200 hover:bg-sky-50 text-slate-800'
                    }`}
                  >
                    <div className="flex items-center gap-1.5 min-w-0">
                      <span className="w-3.5 h-3.5 rounded-sm border border-slate-300 shrink-0" style={{ backgroundColor: item.color }} />
                      <span className="truncate">{item.label}</span>
                    </div>
                    {isSelected && <Check className="w-3.5 h-3.5 text-amber-700 shrink-0" />}
                  </button>
                );
              })}
            </div>
            <div className="pt-1.5 border-t border-sky-100 flex items-center justify-between">
              <label className="text-[11px] font-bold text-slate-600 flex items-center gap-2 cursor-pointer">
                <span>سمة مخصصة:</span>
                <input
                  type="color"
                  value={docState?.themeColor || '#2563eb'}
                  onChange={(e) => {
                    onUpdateDoc({
                      themeColor: e.target.value,
                      borderColor: e.target.value,
                    });
                  }}
                  className="w-7 h-6 rounded border border-slate-300 cursor-pointer p-0 bg-transparent"
                />
              </label>
              <span className="text-[10px] font-mono text-slate-400">{docState?.themeColor || '#2563eb'}</span>
            </div>
          </div>
        )}
      </div>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* 7. قائمة الأعمدة الموسعة */}
      <div className="relative shrink-0">
        <button
          type="button"
          onClick={(e) => toggleMenu('columns', e)}
          className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg border text-[11px] cursor-pointer transition shadow-2xs ${
            activeMenu === 'columns'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
          }`}
        >
          <SlidersHorizontal className={`w-3.5 h-3.5 shrink-0 ${activeMenu === 'columns' ? 'text-amber-800' : 'text-sky-700'}`} />
          <span>الأعمدة: {currentColumns}</span>
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
        </button>

        {activeMenu === 'columns' && menuCoords && (
          <div 
            className="fixed w-48 bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 ring-1 ring-sky-950/5 z-[99999] p-1.5 space-y-1 text-right"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
          >
            <div className="px-2 py-1 text-[11px] font-bold text-slate-600 border-b border-sky-100">
              تخطيط الأعمدة الصحفية:
            </div>
            {[
              { count: 1 as const, label: 'عمود واحد (افتراضي)' },
              { count: 2 as const, label: 'عمودان (تخطيط صحفي)' },
              { count: 3 as const, label: 'ثلاثة أعمدة متوازية' },
            ].map((col) => (
              <button
                key={col.count}
                type="button"
                onClick={() => {
                  captureEditorSelection();
                  const snapshotRange = savedSelectionRef.current;
                  applyLayoutProperty('columns', col.count);
                  window.dispatchEvent(
                    new CustomEvent('word-apply-newspaper-columns', {
                      detail: { columns: col.count, selectionRange: snapshotRange },
                    })
                  );
                }}
                className={`w-full text-right px-2.5 py-1.5 rounded-lg text-xs font-bold transition flex justify-between items-center cursor-pointer ${
                  currentColumns === col.count
                    ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 shadow-2xs'
                    : 'hover:bg-sky-50 text-slate-800'
                }`}
              >
                <span>{col.label}</span>
                {currentColumns === col.count && <Check className="w-3.5 h-3.5 text-amber-700 shrink-0" />}
              </button>
            ))}
          </div>
        )}
      </div>

      {/* 8. قائمة ترقيم الصفحات وإظهارها/إخفائها */}
      <div className="relative shrink-0">
        <button
          type="button"
          onClick={(e) => toggleMenu('pageNumbering', e)}
          className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg border text-[11px] cursor-pointer transition shadow-2xs ${
            activeMenu === 'pageNumbering'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
          }`}
        >
          <Hash className={`w-3.5 h-3.5 shrink-0 ${activeMenu === 'pageNumbering' ? 'text-amber-800' : 'text-sky-700'}`} />
          <span>ترقيم الصفحات</span>
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
        </button>

        {activeMenu === 'pageNumbering' && menuCoords && (
          <div 
            className="fixed w-64 bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 ring-1 ring-sky-950/5 z-[99999] p-2.5 space-y-2 text-right"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
          >
            <div className="px-2 py-1 text-[11px] font-bold text-slate-600 border-b border-sky-100 flex items-center justify-between">
              <span>إعدادات ترقيم الصفحات:</span>
              <button
                type="button"
                onClick={() => {
                  const current = docState.pageNumbering?.enabled ?? true;
                  onUpdateDoc({ pageNumbering: { ...(docState.pageNumbering || {}), enabled: !current } });
                }}
                className={`text-[10px] px-2 py-0.5 rounded font-bold border transition ${
                  docState.pageNumbering?.enabled !== false ? 'bg-emerald-100 text-emerald-800 border-emerald-300' : 'bg-slate-100 text-slate-600 border-slate-200'
                }`}
              >
                {docState.pageNumbering?.enabled !== false ? 'مفعل ✓' : 'معطل ✕'}
              </button>
            </div>

            {/* Position Selector */}
            <div className="space-y-1">
              <label className="block text-[10px] font-bold text-slate-500 uppercase">موقع رقم الصفحة:</label>
              <div className="grid grid-cols-2 gap-1 text-[11px]">
                {[
                  { id: 'bottom-right', label: 'أسفل اليمين' },
                  { id: 'bottom-center', label: 'أسفل الوسط' },
                  { id: 'bottom-left', label: 'أسفل اليسار' },
                  { id: 'top-right', label: 'أعلى اليمين' },
                  { id: 'top-center', label: 'أعلى الوسط' },
                  { id: 'top-left', label: 'أعلى اليسار' },
                ].map((pos) => (
                  <button
                    key={pos.id}
                    type="button"
                    onClick={() => {
                      const isTop = pos.id.startsWith('top');
                      onUpdateDoc({
                        showFooter: docState.showFooter,
                        showHeader: isTop ? true : docState.showHeader,
                        pageNumbering: {
                          ...(docState.pageNumbering || { format: 'page_x_of_y' }),
                          enabled: true,
                          position: pos.id as any,
                        },
                      });
                    }}
                    className={`px-2 py-1 rounded-lg text-right transition truncate cursor-pointer font-bold ${
                      (docState.pageNumbering?.position || 'bottom-center') === pos.id && docState.pageNumbering?.enabled !== false
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 shadow-2xs'
                        : 'bg-[#eef3f9] hover:bg-sky-50 text-slate-800'
                    }`}
                  >
                    {pos.label}
                  </button>
                ))}
              </div>
            </div>

            {/* Format Selector */}
            <div className="pt-1 border-t border-sky-100 space-y-1">
              <label className="block text-[10px] font-bold text-slate-500 uppercase">تنسيق أرقام الصفحة:</label>
              <div className="space-y-1 text-xs">
                {[
                  { id: 'x_slash_y_arabic', label: 'ترقيم عربي رسمي (٢/١)', example: '٢/١' },
                  { id: 'page_x_of_y', label: 'صفحة X من Y', example: 'صفحة 1 من 3' },
                  { id: 'arabic_numbers', label: 'أرقام عربية قياسية', example: '1, 2, 3' },
                  { id: 'arabic_indic', label: 'أرقام مشرقية (هندية)', example: '١, ٢, ٣' },
                  { id: 'roman', label: 'ترقيم روماني', example: 'I, II, III' },
                  { id: 'alphabetical', label: 'حروف أبجدية', example: 'أ، ب، ج' },
                  { id: 'dash_x_dash', label: 'شرطة كلاسيكية', example: '– 1 –' },
                ].map((fmt) => (
                  <button
                    key={fmt.id}
                    type="button"
                    onClick={() => {
                      onUpdateDoc({
                        pageNumbering: {
                          ...(docState.pageNumbering || { position: 'bottom-center' }),
                          enabled: true,
                          format: fmt.id as any,
                        },
                      });
                      setActiveMenu(null);
                      setMenuCoords(null);
                    }}
                    className={`w-full px-2 py-1 rounded-lg flex items-center justify-between text-right transition cursor-pointer font-bold ${
                      (docState.pageNumbering?.format || 'page_x_of_y') === fmt.id && docState.pageNumbering?.enabled !== false
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 shadow-2xs'
                        : 'bg-[#eef3f9] hover:bg-sky-50 text-slate-800'
                    }`}
                  >
                    <span className="text-[11px]">{fmt.label}</span>
                    <span className={`font-mono text-[10px] px-1 rounded ${
                      (docState.pageNumbering?.format || 'page_x_of_y') === fmt.id && docState.pageNumbering?.enabled !== false
                        ? 'bg-amber-200/80 text-amber-950'
                        : 'bg-slate-200 text-slate-600'
                    }`}>{fmt.example}</span>
                  </button>
                ))}
              </div>
            </div>

            {/* Numbering Mode Selector */}
            <div className="pt-1 border-t border-sky-100 space-y-1">
              <label className="block text-[10px] font-bold text-slate-500 uppercase">نظام الترقيم:</label>
              <div className="flex flex-col gap-1 text-[11px]">
                <button
                  type="button"
                  onClick={() => {
                    onUpdateDoc({
                      pageNumbering: {
                        ...(docState.pageNumbering || { enabled: true, position: 'bottom-center' }),
                        numberingMode: 'continuous',
                      },
                    });
                  }}
                  className={`px-2 py-1.5 rounded-lg text-right transition font-bold flex items-center justify-between cursor-pointer ${
                    (docState.pageNumbering?.numberingMode || 'continuous') === 'continuous'
                      ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 shadow-2xs'
                      : 'bg-[#eef3f9] hover:bg-sky-50 text-slate-800'
                  }`}
                >
                  <span>ترقيم مستمر (كامل المستند)</span>
                  {(docState.pageNumbering?.numberingMode || 'continuous') === 'continuous' && <Check className="w-3.5 h-3.5 text-amber-700" />}
                </button>
                <button
                  type="button"
                  onClick={() => {
                    onUpdateDoc({
                      pageNumbering: {
                        ...(docState.pageNumbering || { enabled: true, position: 'bottom-center' }),
                        numberingMode: 'per-section',
                      },
                    });
                  }}
                  className={`px-2 py-1.5 rounded-lg text-right transition font-bold flex items-center justify-between cursor-pointer ${
                    docState.pageNumbering?.numberingMode === 'per-section'
                      ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 shadow-2xs'
                      : 'bg-[#eef3f9] hover:bg-sky-50 text-slate-800'
                  }`}
                >
                  <span>ترقيم مستقل لكل قسم (Section)</span>
                  {docState.pageNumbering?.numberingMode === 'per-section' && <Check className="w-3.5 h-3.5 text-amber-700" />}
                </button>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* 9. زر إظهار وإخفاء حدود الطباعة */}
      <button
        type="button"
        onClick={() => onUpdateDoc({ showMarginGuides: !(docState?.showMarginGuides === true) })}
        className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg border text-[11px] transition cursor-pointer shadow-2xs shrink-0 ${
          docState?.showMarginGuides === true
            ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
            : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
        }`}
        title="إظهار أو إخفاء حدود الطباعة المتقطعة داخل الصفحة"
      >
        {docState?.showMarginGuides === true ? (
          <Eye className="w-3.5 h-3.5 text-amber-800 shrink-0" />
        ) : (
          <EyeOff className="w-3.5 h-3.5 text-slate-500 shrink-0" />
        )}
        <span>حدود الطباعة</span>
        <span className={`text-[9.5px] px-1.5 py-0.2 rounded font-bold ${
          docState?.showMarginGuides === true ? 'bg-amber-200/80 text-amber-950' : 'bg-slate-200/80 text-slate-600'
        }`}>
          {docState?.showMarginGuides === true ? 'ظاهرة' : 'مخفية'}
        </span>
      </button>
      </div>

    </div>
  );
};

export const LayoutRibbonDispatcher = React.memo(LayoutRibbonDispatcherComponent, (prev, next) => {
  if (
    prev.className !== next.className ||
    prev.onUpdateDoc !== next.onUpdateDoc ||
    prev.onOpenFillEffects !== next.onOpenFillEffects
  ) {
    return false;
  }
  const p = prev.docState;
  const n = next.docState;
  if (p === n) return true;
  return (
    p.paperSize === n.paperSize &&
    (p as any).pageSize === (n as any).pageSize &&
    p.orientation === n.orientation &&
    p.margins === n.margins &&
    p.customMargins === n.customMargins &&
    p.lineSpacing === n.lineSpacing &&
    p.columns === n.columns &&
    p.pageBgColor === n.pageBgColor &&
    p.pageBackground === n.pageBackground &&
    p.pageBorderStyle === n.pageBorderStyle &&
    p.borderStyle === n.borderStyle &&
    p.showBorders === n.showBorders &&
    p.pageLineStyle === n.pageLineStyle &&
    p.pageLineColor === n.pageLineColor &&
    p.pageLineSpacing === n.pageLineSpacing &&
    p.pageLineMarginRule === n.pageLineMarginRule &&
    p.pageLineOpacity === n.pageLineOpacity &&
    p.showPageBreaks === n.showPageBreaks &&
    p.showPageBreakMarks === n.showPageBreakMarks &&
    p.viewLayoutMode === n.viewLayoutMode &&
    p.showRuler === n.showRuler &&
    p.showMarginGuides === n.showMarginGuides &&
    p.showHeader === n.showHeader &&
    p.showFooter === n.showFooter &&
    p.paragraphSpacingBefore === n.paragraphSpacingBefore &&
    p.paragraphSpacingAfter === n.paragraphSpacingAfter &&
    p.firstLineIndent === n.firstLineIndent
  );
});
