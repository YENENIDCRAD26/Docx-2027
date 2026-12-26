import React, { useState, useRef, useEffect } from 'react';
import {
  Bold,
  Italic,
  Underline,
  Strikethrough,
  AlignRight,
  AlignCenter,
  AlignLeft,
  Plus,
  Trash2,
  Table as TableIcon,
  Sigma,
  FileSpreadsheet,
  Download,
  Printer,
  ChevronRight,
  ChevronLeft,
  ChevronDown,
  ChevronUp,
  Palette,
  Percent,
  DollarSign,
  Hash,
  ArrowUpDown,
  Filter,
  Sparkles,
  Image as ImageIcon,
  Copy,
  Scissors,
  Clipboard,
  Paintbrush,
  WrapText,
  Combine,
  Grid,
  Check,
  Search,
  Eraser,
  Type,
  ArrowDownAZ,
  ArrowUpZA,
  Eye,
  Sliders,
  Layers,
  FileText,
  Save,
  Share2,
  HardDrive,
  ShieldCheck,
  BarChart3,
  PieChart as PieChartIcon,
  LineChart as LineChartIcon,
  Undo2,
  Redo2,
  ArrowLeftRight,
  FolderOpen,
  FilePlus,
  Smartphone,
  Loader2,
  Shapes,
  Stamp,
  X
} from 'lucide-react';
import { CellData, ExcelSheet } from '../../types';
import { AutoSumFunc, extractCellFormat } from '../../utils/excelCalculations';
import { addClipboardHistoryItem } from '../../utils/clipboardHistory';
import {
  AiAssetCategory,
  AiGeneratedAsset,
  fetchAiGeneratedAssets,
  svgMarkupToDataUri,
} from '../../services/aiAssetsClient';
import {
  EXTERNAL_AI_PLATFORMS,
  type ExternalAiPlatformId,
} from '../../utils/externalAiPlatforms';

const EXCEL_AI_CATEGORY_OPTIONS: { id: AiAssetCategory; label: string }[] = [
  { id: 'all', label: 'الكل (شامل)' },
  { id: 'symbols', label: 'رموز قضائية ومالية' },
  { id: 'shapes', label: 'أشكال ذكية' },
  { id: 'images', label: 'صور ورسوم SVG' },
  { id: 'backgrounds', label: 'خلفيات الخلايا' },
  { id: 'themes', label: 'سمات الجداول' },
];

interface ExcelRibbonProps {
  activeTab?: string;
  onSelectTab?: (tab: string) => void;
  selectedCell: string;
  selectedCellData?: CellData;
  onUpdateSelectedCell: (partial: Partial<CellData>) => void;
  formulaInput: string;
  onFormulaInputChange: (val: string) => void;
  onFormulaInputSubmit: () => void;
  onInsertFormula: (formulaTemplate: string) => void;
  onFreezePanes: (type: 'row' | 'col' | 'none') => void;
  onInsertRow: () => void;
  onDeleteRow: () => void;
  onInsertCol: () => void;
  onDeleteCol: () => void;
  onClearCell?: () => void;
  onExportXlsx: () => void;
  onExportCsv: () => void;
  onExportPdf: () => void;
  onPrint: () => void;
  onSaveDocument?: () => void;
  onSaveAsDocument?: () => void;
  onShareDocument?: () => void;
  onOpenPermissionsModal?: () => void;
  activeSheet?: ExcelSheet;
  onOpenSimulator?: () => void;
  onApplyTableStyle?: (styleType: string) => void;
  onSortColumn?: (col: string, direction: 'asc' | 'desc') => void;
  onInsertImage?: (url: string) => void;
  selectedRange?: { start: string; end: string } | null;
  onMergeCells?: () => void;
  onUnmergeCells?: () => void;
  isCurrentMerged?: boolean;
  setViewMode?: (mode: 'normal' | 'page') => void;
  toggleGridlines?: (show: boolean) => void;
  onNewDocument?: () => void;
  onOpenChartModal?: () => void;
  onInsertChart?: (type: 'column' | 'pie' | 'line' | 'area') => void;
  onOpenExcelTemplates?: () => void;
  onUndo?: () => void;
  onRedo?: () => void;
  canUndo?: boolean;
  canRedo?: boolean;
  undoCount?: number;
  redoCount?: number;
  copiedFormat?: Partial<CellData> | null;
  onCopyFormat?: () => void;
  onPasteFormat?: () => void;
  onAutoSum?: (funcName?: AutoSumFunc) => void;
  onOpenImageModal?: () => void;
  onOpenWordExcelSync?: () => void;
  onOpenDocument?: () => void;
  onOpenXlsxDocument?: () => void;
  onOpenPdfDocument?: () => void;
  onNewBlankWorkbook?: () => void;
  onOpenLocalStorage?: () => void;
  isBarsHidden?: boolean;
  onToggleBarsHidden?: () => void;
  suppressSystemKeyboard?: boolean;
  keyboardHeight?: number;
  onBottomHeightChange?: (heightPx: number) => void;
  onOpenPlatformMiniWindow?: (platform: ExternalAiPlatformId) => void;
  onClosePlatformMiniWindow?: (platform?: ExternalAiPlatformId) => void;
  openPlatformStudios?: Record<ExternalAiPlatformId, boolean>;
  isPlatformMiniWindowOpen?: boolean;
  platformMiniWindowId?: ExternalAiPlatformId;
  [key: string]: any;
}

export const ExcelRibbon: React.FC<ExcelRibbonProps> = ({
  activeTab = 'home',
  onSelectTab,
  selectedCell = 'A1',
  selectedCellData,
  onUpdateSelectedCell,
  formulaInput = '',
  onFormulaInputChange,
  onFormulaInputSubmit,
  onInsertFormula,
  onFreezePanes,
  onInsertRow,
  onDeleteRow,
  onInsertCol,
  onDeleteCol,
  onClearCell,
  onExportXlsx,
  onExportCsv,
  onExportPdf,
  onPrint,
  onSaveDocument,
  onSaveAsDocument,
  onShareDocument,
  onOpenPermissionsModal,
  onNewDocument,
  activeSheet,
  onOpenSimulator,
  onApplyTableStyle,
  onSortColumn,
  onInsertImage,
  selectedRange,
  onMergeCells,
  onUnmergeCells,
  isCurrentMerged = false,
  setViewMode,
  toggleGridlines,
  onOpenChartModal,
  onInsertChart,
  onOpenExcelTemplates,
  onUndo,
  onRedo,
  canUndo = false,
  canRedo = false,
  undoCount = 0,
  redoCount = 0,
  copiedFormat: externalCopiedFormat,
  onCopyFormat,
  onPasteFormat,
  onAutoSum,
  onOpenImageModal,
  onOpenWordExcelSync,
  onOpenDocument,
  onOpenXlsxDocument,
  onOpenPdfDocument,
  onNewBlankWorkbook,
  onOpenLocalStorage,
  isBarsHidden,
  onToggleBarsHidden,
  suppressSystemKeyboard = false,
  keyboardHeight = 0,
  onBottomHeightChange,
  onOpenPlatformMiniWindow,
  onClosePlatformMiniWindow,
  openPlatformStudios,
  isPlatformMiniWindowOpen = false,
  platformMiniWindowId = 'gemini',
}) => {
  const [internalTab, setInternalTab] = useState<string>(activeTab);
  const currentTab = onSelectTab ? activeTab : internalTab;
  const setTab = onSelectTab || setInternalTab;

  // Track active popup menu with position coordinates to prevent layer overlap or clipping
  const [activeMenu, setActiveMenu] = useState<{ id: string; rect: DOMRect } | null>(null);
  const [internalCopiedFormat, setInternalCopiedFormat] = useState<Partial<CellData> | null>(null);
  const effectiveCopiedFormat = externalCopiedFormat !== undefined ? externalCopiedFormat : internalCopiedFormat;

  // حالة محرك الذكاء الاصطناعي للمزايا الموسعة في إكسل (AI Assets)
  const [aiCategory, setAiCategory] = useState<AiAssetCategory>('all');
  const [aiPrompt, setAiPrompt] = useState('');
  const [aiAssets, setAiAssets] = useState<AiGeneratedAsset[]>([]);
  const [aiLoading, setAiLoading] = useState(false);
  const [aiError, setAiError] = useState<string | null>(null);
  const [appliedAiId, setAppliedAiId] = useState<string | null>(null);

  const handleGenerateAiAssets = async (categoryOverride?: AiAssetCategory) => {
    const chosenCat = categoryOverride || aiCategory;
    setAiCategory(chosenCat);
    setAiLoading(true);
    setAiError(null);
    setActiveMenu(null);
    try {
      const sheetContext = [
        activeSheet?.name ? `ورقة العمل: ${activeSheet.name}` : '',
        selectedCell ? `الخلية المحددة: ${selectedCell}` : '',
        selectedCellData?.value ? `قيمة الخلية: ${selectedCellData.value}` : '',
      ]
        .filter(Boolean)
        .join(' | ');

      const assets = await fetchAiGeneratedAssets({
        category: chosenCat,
        contextText: sheetContext,
        prompt: aiPrompt,
        mode: 'excel',
      });
      setAiAssets(assets);
      if (assets.length === 0) {
        setAiError('لم يُرجع الذكاء الاصطناعي عناصر لهذا الطلب. حاول وصفاً أوضح.');
      }
    } catch (err: any) {
      setAiError(err?.message || 'تعذر الاتصال بمحرك الذكاء الاصطناعي');
    } finally {
      setAiLoading(false);
    }
  };

  const handleApplyAiAsset = (asset: AiGeneratedAsset) => {
    if (asset.category === 'backgrounds' || asset.category === 'themes') {
      const cellPatch: Partial<CellData> = {
        ...(asset.cellBg || asset.pageBgColor ? { bg: asset.cellBg || asset.pageBgColor } : {}),
        ...(asset.cellColor || asset.themeColor ? { color: asset.cellColor || asset.themeColor } : {}),
        ...(asset.fontFamily ? { fontFamily: asset.fontFamily } : {}),
        ...(asset.category === 'themes' ? { bold: true } : {}),
      };
      if (Object.keys(cellPatch).length > 0) {
        onUpdateSelectedCell(cellPatch);
      }
    } else if ((asset.category === 'images' || asset.category === 'shapes') && asset.svgMarkup && onInsertImage) {
      onInsertImage(svgMarkupToDataUri(asset.svgMarkup));
    } else if (asset.svgMarkup && !asset.cellValue && onInsertImage) {
      onInsertImage(svgMarkupToDataUri(asset.svgMarkup));
    } else {
      const rawHtmlText = (asset.htmlContent || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
      const valueToInsert = asset.cellValue || rawHtmlText || asset.label;
      onUpdateSelectedCell({
        value: valueToInsert,
        formula: undefined,
        ...(asset.cellBg ? { bg: asset.cellBg } : {}),
        ...(asset.cellColor ? { color: asset.cellColor } : {}),
        ...(asset.fontFamily ? { fontFamily: asset.fontFamily } : {}),
      });
    }

    setAppliedAiId(asset.id);
    setTimeout(() => setAppliedAiId((prev) => (prev === asset.id ? null : prev)), 1800);
  };

  const getAiCategoryIcon = (category: AiGeneratedAsset['category']) => {
    switch (category) {
      case 'symbols':
        return <Sigma className="w-3 h-3 text-indigo-600 shrink-0" />;
      case 'shapes':
        return <Shapes className="w-3 h-3 text-blue-600 shrink-0" />;
      case 'images':
        return <ImageIcon className="w-3 h-3 text-emerald-600 shrink-0" />;
      case 'backgrounds':
        return <Palette className="w-3 h-3 text-amber-600 shrink-0" />;
      case 'themes':
        return <Stamp className="w-3 h-3 text-purple-600 shrink-0" />;
    }
  };

  const [isRibbonCollapsed, setIsRibbonCollapsed] = useState(false);
  const [internalKeyboardVisible, setInternalKeyboardVisible] = useState(false);
  const bottomRibbonRef = useRef<HTMLDivElement>(null);
  const effectiveBarsHidden = isBarsHidden !== undefined ? isBarsHidden : internalKeyboardVisible;

  useEffect(() => {
    if (isBarsHidden !== undefined) return;
    const handleResize = () => {
      if (window.visualViewport) {
        const heightDiff = Math.max(0, window.innerHeight - window.visualViewport.height);
        setInternalKeyboardVisible(heightDiff > 150);
      }
    };
    window.visualViewport?.addEventListener('resize', handleResize);
    window.visualViewport?.addEventListener('scroll', handleResize);
    return () => {
      window.visualViewport?.removeEventListener('resize', handleResize);
      window.visualViewport?.removeEventListener('scroll', handleResize);
    };
  }, [isBarsHidden]);

  useEffect(() => {
    if (!onBottomHeightChange) return;
    if (effectiveBarsHidden) {
      onBottomHeightChange(0);
      return;
    }
    const el = bottomRibbonRef.current;
    if (!el) return;
    const reportHeight = () => {
      onBottomHeightChange(el.getBoundingClientRect().height || 0);
    };
    reportHeight();
    if (typeof ResizeObserver !== 'undefined') {
      const ro = new ResizeObserver(reportHeight);
      ro.observe(el);
      return () => {
        ro.disconnect();
        onBottomHeightChange(0);
      };
    }
    return () => onBottomHeightChange(0);
  }, [onBottomHeightChange, effectiveBarsHidden, isRibbonCollapsed, currentTab]);

  const handleRibbonButtonMouseDown = (e: React.MouseEvent) => {
    const target = e.target as HTMLElement;
    if (target.closest('button') && !target.closest('input, select, textarea, label')) {
      e.preventDefault();
    }
  };

  const colors = [
    '#000000', '#1e293b', '#475569', '#64748b', '#dc2626', '#ea580c',
    '#d97706', '#16a34a', '#059669', '#0284c7', '#2563eb', '#7c3aed',
    '#ffffff', '#f8fafc', '#f1f5f9', '#fee2e2', '#ffedd5', '#fef3c7',
    '#dcfce7', '#e0f2fe', '#dbeafe', '#ede9fe', '#fce7f3', '#fae8ff'
  ];

  const fontFamilies = [
    'Arial', 'Calibri', 'Cairo', 'Tahoma', 'Segoe UI',
    'Simplified Arabic', 'Amiri', 'Playpen Sans Arabic', 'Aref Ruqaa',
    'Aref Ruqaa Ink', 'Harmattan', 'Vibes', 'Caveat', 'Kalam',
    'Reenie Beanie', 'Homemade Apple', 'Patrick Hand',
    'Greta Text Arabic', '29LT Bukra',
    'Vazir', 'Helvetica World', 'Mizan', 'HS Headline', 'HS Gold',
    'Manchette', 'Mango', 'Modhesh', 'Makana', 'Mostaqbali',
    'Miqdam', 'Maharah', 'Mobtakar', 'Wahaj', 'Greta Arabic Condensed',
    'Times New Roman', 'Courier New'
  ];

  const fontSizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 36, 48];

  // Outside click to close active popup safely without freezing
  useEffect(() => {
    const handleOutsideClick = (e: MouseEvent | TouchEvent) => {
      const target = e.target as HTMLElement;
      if (!target.closest('[data-ribbon-menu="true"]') && !target.closest('[data-ribbon-trigger="true"]')) {
        setActiveMenu(null);
      }
    };
    if (activeMenu) {
      document.addEventListener('mousedown', handleOutsideClick);
      document.addEventListener('touchstart', handleOutsideClick);
      return () => {
        document.removeEventListener('mousedown', handleOutsideClick);
        document.removeEventListener('touchstart', handleOutsideClick);
      };
    }
  }, [activeMenu]);

  const toggleMenu = (id: string, e: React.MouseEvent<HTMLElement>) => {
    e.stopPropagation();
    if (activeMenu?.id === id) {
      setActiveMenu(null);
    } else {
      const rect = e.currentTarget.getBoundingClientRect();
      setActiveMenu({ id, rect });
    }
  };

  const closeMenu = () => setActiveMenu(null);

  // Formatting actions
  const currentFontSize = selectedCellData?.fontSize || 11;
  const currentFontFamily = selectedCellData?.fontFamily || 'Arial';

  const handleIncreaseFontSize = () => {
    onUpdateSelectedCell({ fontSize: currentFontSize + 1 });
  };

  const handleDecreaseFontSize = () => {
    onUpdateSelectedCell({ fontSize: Math.max(6, currentFontSize - 1) });
  };

  const handleCopyCell = () => {
    const val = selectedCellData?.formula || selectedCellData?.value || '';
    try {
      localStorage.setItem('excel_internal_clipboard', String(val));
      addClipboardHistoryItem(String(val), 'excel');
    } catch {}
    if (navigator.clipboard?.writeText) {
      navigator.clipboard.writeText(String(val)).catch(() => {});
    }
  };

  const handleCutCell = () => {
    handleCopyCell();
    onUpdateSelectedCell({ value: '', formula: undefined });
  };

  const handlePasteCell = async () => {
    let text = '';
    try {
      if (navigator.clipboard?.readText) {
        text = await navigator.clipboard.readText();
      }
    } catch (err) {
      console.warn('Clipboard read error:', err);
    }
    if (!text) {
      try {
        text = localStorage.getItem('excel_internal_clipboard') || '';
      } catch {}
    }
    if (text) {
      const trimmed = text.trim();
      if (trimmed.startsWith('=')) {
        onUpdateSelectedCell({ value: '', formula: trimmed });
      } else {
        onUpdateSelectedCell({ value: text, formula: undefined });
      }
    }
  };

  const handleCopyFormatAction = () => {
    if (onCopyFormat) {
      onCopyFormat();
      return;
    }
    setInternalCopiedFormat(extractCellFormat(selectedCellData));
  };

  const handlePasteFormatAction = () => {
    if (onPasteFormat) {
      onPasteFormat();
      return;
    }
    if (internalCopiedFormat) {
      onUpdateSelectedCell(internalCopiedFormat);
    }
  };

  // Number format helpers
  const handleApplyCurrencyFormat = (fmt: 'currency_yer' | 'currency_sar' | 'currency_usd' | 'general') => {
    onUpdateSelectedCell({ format: fmt });
  };

  const handleQuickPercent = () => {
    const rawVal = parseFloat(String(selectedCellData?.value || '0').replace(/[^0-9.-]+/g, ''));
    if (!isNaN(rawVal)) {
      onUpdateSelectedCell({ 
        value: `${(rawVal).toFixed(1)}%`,
        format: 'percent'
      });
    } else {
      onUpdateSelectedCell({ format: 'percent' });
    }
  };

  const handleQuickComma = () => {
    const rawVal = parseFloat(String(selectedCellData?.value || '0').replace(/[^0-9.-]+/g, ''));
    if (!isNaN(rawVal)) {
      onUpdateSelectedCell({ 
        value: rawVal.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
        format: 'number'
      });
    }
  };

  const handleIncreaseDecimals = () => {
    const rawVal = parseFloat(String(selectedCellData?.value || '0').replace(/[^0-9.-]+/g, ''));
    if (!isNaN(rawVal)) {
      onUpdateSelectedCell({ value: rawVal.toFixed(3) });
    }
  };

  const handleDecreaseDecimals = () => {
    const rawVal = parseFloat(String(selectedCellData?.value || '0').replace(/[^0-9.-]+/g, ''));
    if (!isNaN(rawVal)) {
      onUpdateSelectedCell({ value: rawVal.toFixed(0) });
    }
  };

  return (
    <>
      {/* 1. Real Formula Bar (fx) - Stays docked cleanly at the top above the spreadsheet grid */}
      <div
        className="w-full flex items-center gap-1.5 px-2 bg-slate-50 border-b border-slate-300 h-7 min-h-[28px] max-h-[28px] text-xs shrink-0 select-none z-30 no-print"
        dir="rtl"
      >
        <div className="flex items-center bg-white border border-slate-300 rounded px-2 py-0.5 min-w-[60px] text-center font-mono font-bold text-slate-700 shadow-2xs text-[11px] select-all">
          {selectedCell}
        </div>

        {/* Quick Undo / Redo inside Formula Bar */}
        <div className="flex items-center gap-0.5 bg-white border border-slate-300 rounded px-0.5 h-[22px] shrink-0">
          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => onUndo?.()}
            disabled={!canUndo}
            className={`h-[18px] px-1 flex items-center justify-center rounded transition ${
              canUndo
                ? 'hover:bg-emerald-50 text-emerald-700 cursor-pointer active:scale-95'
                : 'opacity-40 cursor-not-allowed text-slate-400'
            }`}
            title={canUndo ? `تراجع (${Math.max(1, undoCount)}) • Ctrl+Z` : 'لا توجد خطوات للتراجع'}
          >
            <Undo2 className="w-3 h-3" />
          </button>
          <div className="w-px h-3 bg-slate-200" />
          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => onRedo?.()}
            disabled={!canRedo}
            className={`h-[18px] px-1 flex items-center justify-center rounded transition ${
              canRedo
                ? 'hover:bg-emerald-50 text-emerald-700 cursor-pointer active:scale-95'
                : 'opacity-40 cursor-not-allowed text-slate-400'
            }`}
            title={canRedo ? `تقدم (${Math.max(1, redoCount)}) • Ctrl+Y` : 'لا توجد خطوات للتقدم'}
          >
            <Redo2 className="w-3 h-3" />
          </button>
        </div>

        <div className="flex items-center justify-center text-slate-400 font-serif italic font-bold px-1 select-none text-[11px]">
          fx
        </div>

        <form
          onSubmit={(e) => {
            e.preventDefault();
            onFormulaInputSubmit();
          }}
          className="flex-1 flex items-center gap-1 h-full"
        >
          <input
            id="excel-formula-input"
            type="text"
            inputMode={suppressSystemKeyboard ? 'none' : 'text'}
            value={formulaInput}
            onChange={(e) => onFormulaInputChange(e.target.value)}
            placeholder="أدخل قيمة أو صيغة رياضية تبدأ بعلامة (=) مثل =SUM(A1:A5)"
            className="flex-1 bg-white border border-slate-300 rounded px-2 py-0.5 text-slate-800 font-mono text-[11px] focus:outline-none focus:border-emerald-500 shadow-inner h-[22px]"
          />
          <button
            type="submit"
            onMouseDown={(e) => e.preventDefault()}
            className="px-2.5 h-[22px] bg-emerald-600 hover:bg-emerald-700 text-white rounded text-[10px] font-bold transition shadow-2xs cursor-pointer shrink-0"
          >
            تطبيق ✓
          </button>
        </form>
      </div>

      {/* 2. Bottom-Docked Excel Tabs + Two-Row Popup Toolbar (مع الإخفاء التلقائي/اليدوي الذكي) */}
      <div
        ref={bottomRibbonRef}
        tabIndex={-1}
        data-bottom-ribbon-root="true"
        style={{ bottom: `calc(1.0cm + ${effectiveBarsHidden ? 0 : keyboardHeight}px)` }}
        className={`fixed left-0 right-0 z-40 bg-gradient-to-b from-sky-50 via-sky-100/90 to-blue-100/80 border-t border-sky-200/90 border-b-[2.5px] border-b-sky-700 rounded-t-xl select-none no-print shadow-[0_-6px_20px_-4px_rgba(2,132,199,0.18)] overflow-visible ribbon-touch-optimize ${
          effectiveBarsHidden ? 'hidden pointer-events-none' : 'block'
        }`}
        dir="rtl"
        onMouseDown={handleRibbonButtonMouseDown}
      >
        {/* شريط التبويبات السفلي لإكسل */}
        <div className="flex items-center bg-gradient-to-b from-sky-100/95 via-sky-50/90 to-sky-100/75 border-b border-sky-200/80 rounded-t-xl px-2 h-[32px] min-h-[32px] overflow-x-auto overflow-y-hidden touch-pan-x scrollbar-none gap-1 text-[11px] font-bold">
          {[
            { id: 'home', label: 'الرئيسية' },
            { id: 'insert', label: 'إدراج' },
            { id: 'formulas', label: 'الصيغ والدوال' },
            { id: 'data', label: 'بيانات' },
            { id: 'view', label: 'عرض' },
            { id: 'data_layout', label: 'تنسيق الجدول' },
            { id: 'file', label: 'ملف والطباعة' },
          ].map((t) => {
            const isActive = currentTab === t.id;
            return (
              <button
                key={t.id}
                type="button"
                onClick={() => {
                  if (isRibbonCollapsed) setIsRibbonCollapsed(false);
                  setTab(t.id);
                }}
                className={`flex items-center gap-1 px-2.5 h-[26px] rounded-t-lg transition cursor-pointer shrink-0 text-[11px] ${
                  isActive
                    ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-t-2 border-t-amber-500 border-x border-amber-300 border-b-transparent font-bold shadow-2xs -mb-[1px] z-10'
                    : 'bg-[#eef3f9]/85 text-slate-700 hover:text-slate-950 hover:bg-sky-50 border border-slate-300/60 font-semibold'
                }`}
              >
                <span>{t.label}</span>
              </button>
            );
          })}

          <div className="mr-auto flex items-center gap-1 shrink-0">
            <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />
            {onToggleBarsHidden && (
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={onToggleBarsHidden}
                className="flex items-center gap-1 px-2 h-[24px] text-[10.5px] font-bold text-amber-950 bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 hover:from-amber-200 hover:to-orange-200 border border-amber-400 rounded-lg shadow-2xs transition cursor-pointer shrink-0"
                title="طَي شريط التبويبات وشريط الحالة السفلية مؤقتاً (مع بقاء مفاتيح CTRL/ALT/SHIFT نشطة)"
              >
                <ChevronDown className="w-3 h-3" />
                <span>طَي الأشرطة</span>
              </button>
            )}
            <button
              type="button"
              onClick={() => setIsRibbonCollapsed((prev) => !prev)}
              className="h-[24px] w-[26px] flex items-center justify-center bg-[#eef3f9] hover:bg-sky-100 text-slate-700 border border-slate-300/80 rounded-lg transition cursor-pointer shadow-2xs"
              title={isRibbonCollapsed ? 'إظهار شريط الأدوات' : 'طَي شريط الأدوات'}
            >
              {isRibbonCollapsed ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
            </button>
          </div>
        </div>

        {/* شريط الأدوات المنبثق في سطرين أفقيين مع التمرير السلس */}
        {!isRibbonCollapsed && (
          <div
            onWheel={(e) => {
              const target = e.target as HTMLElement | null;
              const row = target?.closest('.ribbon-scroll-row') as HTMLElement | null;
              if (row && row.scrollWidth > row.clientWidth && Math.abs(e.deltaY) > Math.abs(e.deltaX)) {
                row.scrollLeft -= e.deltaY;
              }
            }}
            className="ribbon-two-row-panel relative bg-gradient-to-b from-sky-50/95 via-sky-100/75 to-blue-100/70 border-b border-sky-200/80 py-1 px-2 w-full overflow-y-auto overflow-x-hidden text-slate-800 text-[11px]"
          >
            {/* ======================= TAB 1: HOME (الرئيسية) - سطرين ======================= */}
            {currentTab === 'home' && (
              <div className="ribbon-tab-content-group w-full">
                {/* السطر الأول: التراجع والحافظة والخطوط والألوان */}
                <div className="ribbon-scroll-row">
                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      onClick={() => onUndo?.()}
                      disabled={!canUndo}
                      className={`h-[28px] px-2 flex items-center gap-1 rounded-lg border text-[11px] font-semibold transition ${
                        canUndo
                          ? 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80 shadow-2xs active:scale-95 cursor-pointer'
                          : 'bg-[#eef3f9]/50 border-slate-200/70 opacity-45 cursor-not-allowed text-slate-400'
                      }`}
                      title={canUndo ? `تراجع عن آخر خطوة (${Math.max(1, undoCount)}) • Ctrl+Z` : 'لا توجد خطوات للتراجع'}
                    >
                      <Undo2 className="w-3.5 h-3.5 text-sky-700" />
                      <span>تراجع</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => onRedo?.()}
                      disabled={!canRedo}
                      className={`h-[28px] px-2 flex items-center gap-1 rounded-lg border text-[11px] font-semibold transition ${
                        canRedo
                          ? 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80 shadow-2xs active:scale-95 cursor-pointer'
                          : 'bg-[#eef3f9]/50 border-slate-200/70 opacity-45 cursor-not-allowed text-slate-400'
                      }`}
                      title={canRedo ? `تقدم (${Math.max(1, redoCount)}) • Ctrl+Y` : 'لا توجد خطوات للتقدم'}
                    >
                      <Redo2 className="w-3.5 h-3.5 text-sky-700" />
                      <span>تقدم</span>
                    </button>
                  </div>

                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      onClick={handlePasteCell}
                      className="h-[28px] px-2 flex items-center gap-1 rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer"
                      title="لصق المحتوى (Ctrl+V)"
                    >
                      <Clipboard className="w-3.5 h-3.5 text-sky-700" />
                      <span>لصق</span>
                    </button>
                    <button
                      type="button"
                      onClick={handleCutCell}
                      className="h-[28px] w-[28px] flex items-center justify-center rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 shadow-2xs active:scale-95 transition cursor-pointer"
                      title="قص (Ctrl+X)"
                    >
                      <Scissors className="w-3.5 h-3.5 text-slate-700" />
                    </button>
                    <button
                      type="button"
                      onClick={handleCopyCell}
                      className="h-[28px] w-[28px] flex items-center justify-center rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 shadow-2xs active:scale-95 transition cursor-pointer"
                      title="نسخ (Ctrl+C)"
                    >
                      <Copy className="w-3.5 h-3.5 text-slate-700" />
                    </button>
                    <button
                      type="button"
                      onClick={handleCopyFormatAction}
                      className={`h-[28px] px-2 flex items-center gap-1 rounded-lg border text-[11px] active:scale-95 transition cursor-pointer shadow-2xs ${
                        effectiveCopiedFormat
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80 font-semibold'
                      }`}
                      title="نسخ تنسيق الخلية"
                    >
                      <Paintbrush className="w-3.5 h-3.5 text-amber-700" />
                      <span>نسخ التنسيق</span>
                    </button>
                    <button
                      type="button"
                      onClick={handlePasteFormatAction}
                      disabled={!effectiveCopiedFormat}
                      className={`h-[28px] px-2 flex items-center gap-1 rounded-lg border text-[11px] transition shadow-2xs ${
                        effectiveCopiedFormat
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 hover:from-amber-200 hover:to-orange-200 text-amber-950 border-amber-400 font-bold active:scale-95 cursor-pointer'
                          : 'bg-[#eef3f9]/50 border-slate-200/70 opacity-45 cursor-not-allowed text-slate-400 font-semibold'
                      }`}
                      title="لصق التنسيق"
                    >
                      <Palette className="w-3.5 h-3.5 text-amber-700" />
                      <span>لصق التنسيق</span>
                    </button>
                  </div>

                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                  <div className="flex items-center gap-1 shrink-0">
                    <select
                      value={currentFontFamily}
                      onChange={(e) => onUpdateSelectedCell({ fontFamily: e.target.value })}
                      className="h-[28px] text-[11px] px-1.5 bg-[#eef3f9] hover:bg-sky-50 border border-slate-300/80 text-slate-800 rounded-lg focus:outline-none focus:border-amber-400 font-sans font-semibold cursor-pointer max-w-[92px] shadow-2xs"
                      title="نوع الخط"
                    >
                      {fontFamilies.map((f) => (
                        <option key={f} value={f}>{f}</option>
                      ))}
                    </select>

                    <select
                      value={currentFontSize}
                      onChange={(e) => onUpdateSelectedCell({ fontSize: Number(e.target.value) })}
                      className="h-[28px] text-[11px] px-1 bg-[#eef3f9] hover:bg-sky-50 border border-slate-300/80 text-slate-800 rounded-lg focus:outline-none focus:border-amber-400 font-mono font-semibold cursor-pointer w-[46px] shadow-2xs"
                      title="حجم الخط"
                    >
                      {fontSizes.map((s) => (
                        <option key={s} value={s}>{s}</option>
                      ))}
                    </select>

                    <button
                      type="button"
                      onClick={handleIncreaseFontSize}
                      className="h-[28px] px-1.5 flex items-center justify-center rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 font-bold text-[11px] shadow-2xs active:scale-95 transition cursor-pointer"
                      title="تكبير الخط"
                    >
                      A▲
                    </button>
                    <button
                      type="button"
                      onClick={handleDecreaseFontSize}
                      className="h-[28px] px-1.5 flex items-center justify-center rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 font-bold text-[11px] shadow-2xs active:scale-95 transition cursor-pointer"
                      title="تصغير الخط"
                    >
                      A▼
                    </button>

                    <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                    <button
                      type="button"
                      onClick={() => onUpdateSelectedCell({ bold: !selectedCellData?.bold })}
                      className={`h-[28px] w-[28px] flex items-center justify-center rounded-lg border transition active:scale-95 cursor-pointer shadow-2xs ${
                        selectedCellData?.bold
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 font-bold border-amber-400'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
                      }`}
                      title="عريض (Bold)"
                    >
                      <Bold className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => onUpdateSelectedCell({ italic: !selectedCellData?.italic })}
                      className={`h-[28px] w-[28px] flex items-center justify-center rounded-lg border transition active:scale-95 cursor-pointer shadow-2xs ${
                        selectedCellData?.italic
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 font-bold border-amber-400'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
                      }`}
                      title="مائل (Italic)"
                    >
                      <Italic className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => onUpdateSelectedCell({ underline: !selectedCellData?.underline })}
                      className={`h-[28px] w-[28px] flex items-center justify-center rounded-lg border transition active:scale-95 cursor-pointer shadow-2xs ${
                        selectedCellData?.underline
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 font-bold border-amber-400'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
                      }`}
                      title="تسطير (Underline)"
                    >
                      <Underline className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => onUpdateSelectedCell({ strike: !selectedCellData?.strike })}
                      className={`h-[28px] w-[28px] flex items-center justify-center rounded-lg border transition active:scale-95 cursor-pointer shadow-2xs ${
                        selectedCellData?.strike
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 font-bold border-amber-400'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
                      }`}
                      title="يتوسطه خط"
                    >
                      <Strikethrough className="w-3.5 h-3.5" />
                    </button>

                    <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                    <button
                      type="button"
                      data-ribbon-trigger="true"
                      onClick={(e) => toggleMenu('borders', e)}
                      className={`h-[28px] px-1.5 flex items-center gap-0.5 rounded-lg border active:scale-95 transition cursor-pointer shadow-2xs ${
                        activeMenu?.id === 'borders'
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
                      }`}
                      title="حدود الخلايا (Borders)"
                    >
                      <Grid className="w-3.5 h-3.5" />
                      <ChevronDown className="w-3 h-3 text-slate-500" />
                    </button>
                    <button
                      type="button"
                      data-ribbon-trigger="true"
                      onClick={(e) => toggleMenu('fill_color', e)}
                      className={`h-[28px] px-1.5 flex items-center gap-1 rounded-lg border active:scale-95 transition cursor-pointer shadow-2xs ${
                        activeMenu?.id === 'fill_color'
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
                      }`}
                      title="لون تعبئة الخلية"
                    >
                      <Palette className="w-3.5 h-3.5 text-amber-600" />
                      <span className="w-2.5 h-2.5 rounded-full border border-slate-400" style={{ backgroundColor: selectedCellData?.bg || '#ffffff' }} />
                      <ChevronDown className="w-3 h-3 text-slate-500" />
                    </button>
                    <button
                      type="button"
                      data-ribbon-trigger="true"
                      onClick={(e) => toggleMenu('text_color', e)}
                      className={`h-[28px] px-1.5 flex items-center gap-1 rounded-lg border active:scale-95 transition cursor-pointer shadow-2xs ${
                        activeMenu?.id === 'text_color'
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
                      }`}
                      title="لون النص"
                    >
                      <span className="font-serif font-black text-xs text-rose-600">A</span>
                      <span className="w-2.5 h-2.5 rounded-full border border-slate-400" style={{ backgroundColor: selectedCellData?.color || '#000000' }} />
                      <ChevronDown className="w-3 h-3 text-slate-500" />
                    </button>
                  </div>
                </div>

                {/* السطر الثاني: المحاذاة والأرقام والصفوف والأعمدة والتحرير السريع */}
                <div className="ribbon-scroll-row">
                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      onClick={() => onUpdateSelectedCell({ align: 'right' })}
                      className={`h-[28px] w-[28px] flex items-center justify-center rounded-lg border transition active:scale-95 cursor-pointer shadow-2xs ${
                        (selectedCellData?.align === 'right' || !selectedCellData?.align)
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 font-bold border-amber-400'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
                      }`}
                      title="محاذاة إلى اليمين"
                    >
                      <AlignRight className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => onUpdateSelectedCell({ align: 'center' })}
                      className={`h-[28px] w-[28px] flex items-center justify-center rounded-lg border transition active:scale-95 cursor-pointer shadow-2xs ${
                        selectedCellData?.align === 'center'
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 font-bold border-amber-400'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
                      }`}
                      title="توسيط أفقي"
                    >
                      <AlignCenter className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => onUpdateSelectedCell({ align: 'left' })}
                      className={`h-[28px] w-[28px] flex items-center justify-center rounded-lg border transition active:scale-95 cursor-pointer shadow-2xs ${
                        selectedCellData?.align === 'left'
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 font-bold border-amber-400'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
                      }`}
                      title="محاذاة إلى اليسار"
                    >
                      <AlignLeft className="w-3.5 h-3.5" />
                    </button>

                    <button
                      type="button"
                      onClick={() => onUpdateSelectedCell({ wrapText: !selectedCellData?.wrapText })}
                      className={`h-[28px] px-2 flex items-center gap-1 rounded-lg border text-[11px] transition active:scale-95 cursor-pointer shadow-2xs ${
                        selectedCellData?.wrapText
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 font-bold border-amber-400'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80 font-semibold'
                      }`}
                      title="التفاف النص داخل الخلية"
                    >
                      <WrapText className="w-3.5 h-3.5 text-sky-700" />
                      <span>التفاف</span>
                    </button>

                    <button
                      type="button"
                      onClick={() => {
                        if (isCurrentMerged) onUnmergeCells?.();
                        else onMergeCells?.();
                      }}
                      className={`h-[28px] px-2 flex items-center gap-1 rounded-lg border text-[11px] transition active:scale-95 cursor-pointer shadow-2xs ${
                        isCurrentMerged
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 font-bold border-amber-400'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80 font-semibold'
                      }`}
                      title="دمج وتوسيط الخلايا المحددة"
                    >
                      <Combine className="w-3.5 h-3.5 text-sky-700" />
                      <span>{isCurrentMerged ? 'إلغاء الدمج' : 'دمج وتوسيط'}</span>
                    </button>
                  </div>

                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                  <div className="flex items-center gap-1 shrink-0">
                    <select
                      value={selectedCellData?.format || 'general'}
                      onChange={(e) => onUpdateSelectedCell({ format: e.target.value })}
                      className="h-[28px] text-[11px] px-1.5 bg-[#eef3f9] hover:bg-sky-50 border border-slate-300/80 text-slate-800 rounded-lg focus:outline-none focus:border-amber-400 font-semibold cursor-pointer max-w-[95px] shadow-2xs"
                      title="تنسيق الأرقام"
                    >
                      <option value="general">عام</option>
                      <option value="number">رقم</option>
                      <option value="currency_yer">الريال اليمني</option>
                      <option value="currency_sar">عملة (ر.س)</option>
                      <option value="currency_usd">عملة ($)</option>
                      <option value="percent">نسبة %</option>
                      <option value="date">تاريخ</option>
                      <option value="text">نص</option>
                    </select>

                    <button
                      type="button"
                      data-ribbon-trigger="true"
                      onClick={(e) => toggleMenu('currency_menu', e)}
                      className={`h-[28px] px-1.5 flex items-center gap-0.5 rounded-lg border active:scale-95 transition cursor-pointer text-[11px] shadow-2xs ${
                        selectedCellData?.format?.startsWith('currency_') || activeMenu?.id === 'currency_menu'
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80 font-semibold'
                      }`}
                      title="قائمة العملة"
                    >
                      <DollarSign className="w-3.5 h-3.5 text-emerald-700" />
                      <ChevronDown className="w-3 h-3 text-slate-500" />
                    </button>

                    <button
                      type="button"
                      onClick={handleQuickPercent}
                      className={`h-[28px] w-[28px] flex items-center justify-center rounded-lg border active:scale-95 transition cursor-pointer shadow-2xs ${
                        selectedCellData?.format === 'percent'
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
                      }`}
                      title="نسبة مئوية (%)"
                    >
                      <Percent className="w-3.5 h-3.5 text-sky-700" />
                    </button>

                    <button
                      type="button"
                      onClick={handleQuickComma}
                      className="h-[28px] px-2 flex items-center justify-center rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 active:scale-95 transition cursor-pointer font-bold text-[11px] shadow-2xs"
                      title="فواصل الآلاف"
                    >
                      ,
                    </button>
                    <button
                      type="button"
                      onClick={handleIncreaseDecimals}
                      className="h-[28px] px-1.5 flex items-center justify-center rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 active:scale-95 transition cursor-pointer font-mono text-[10px] font-bold shadow-2xs"
                      title="زيادة المنازل العشرية"
                    >
                      .00→
                    </button>
                    <button
                      type="button"
                      onClick={handleDecreaseDecimals}
                      className="h-[28px] px-1.5 flex items-center justify-center rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 active:scale-95 transition cursor-pointer font-mono text-[10px] font-bold shadow-2xs"
                      title="إنقاص المنازل العشرية"
                    >
                      ←.0
                    </button>
                  </div>

                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      data-ribbon-trigger="true"
                      onClick={(e) => toggleMenu('conditional_formatting', e)}
                      className={`h-[28px] px-2 flex items-center gap-1 rounded-lg border text-[11px] active:scale-95 transition cursor-pointer shadow-2xs ${
                        activeMenu?.id === 'conditional_formatting'
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80 font-semibold'
                      }`}
                      title="تنسيق شرطي"
                    >
                      <Sparkles className="w-3.5 h-3.5 text-purple-600" />
                      <span>تنسيق شرطي</span>
                      <ChevronDown className="w-3 h-3 text-slate-500" />
                    </button>

                    <button
                      type="button"
                      data-ribbon-trigger="true"
                      onClick={(e) => toggleMenu('table_styles', e)}
                      className={`h-[28px] px-2 flex items-center gap-1 rounded-lg border text-[11px] active:scale-95 transition cursor-pointer shadow-2xs ${
                        activeMenu?.id === 'table_styles'
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80 font-semibold'
                      }`}
                      title="تنسيق كجدول"
                    >
                      <TableIcon className="w-3.5 h-3.5 text-sky-700" />
                      <span>كجدول</span>
                      <ChevronDown className="w-3 h-3 text-slate-500" />
                    </button>

                    <div className="flex items-center h-[28px] rounded-lg border border-slate-300/80 bg-[#eef3f9] overflow-hidden shadow-2xs">
                      <button
                        type="button"
                        onClick={() => (onAutoSum ? onAutoSum('SUM') : onInsertFormula('=SUM(A1:A10)'))}
                        className="h-full px-2 flex items-center gap-1 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold active:scale-95 transition cursor-pointer"
                        title="الجمع التلقائي (AutoSum)"
                      >
                        <Sigma className="w-3.5 h-3.5 text-emerald-700" />
                        <span>جمع</span>
                      </button>
                      <div className="w-px h-3.5 bg-sky-300/55 shrink-0" />
                      <button
                        type="button"
                        data-ribbon-trigger="true"
                        onClick={(e) => toggleMenu('autosum', e)}
                        className={`h-full px-1 flex items-center justify-center transition cursor-pointer ${
                          activeMenu?.id === 'autosum'
                            ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950'
                            : 'hover:bg-sky-100/80 text-slate-700'
                        }`}
                        title="دوال الجمع"
                      >
                        <ChevronDown className="w-3 h-3" />
                      </button>
                    </div>

                    <button
                      type="button"
                      data-ribbon-trigger="true"
                      onClick={(e) => toggleMenu('clear', e)}
                      className={`h-[28px] px-2 flex items-center gap-1 rounded-lg border text-[11px] active:scale-95 transition cursor-pointer shadow-2xs ${
                        activeMenu?.id === 'clear'
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                          : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80 font-semibold'
                      }`}
                      title="مسح المحتوى أو التنسيق"
                    >
                      <Eraser className="w-3.5 h-3.5 text-rose-600" />
                      <span>مسح</span>
                    </button>

                    <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                    <button
                      type="button"
                      onClick={onInsertRow}
                      className="h-[28px] px-2 flex items-center gap-1 rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer"
                      title="إدراج صف"
                    >
                      <Plus className="w-3.5 h-3.5 text-emerald-600" />
                      <span>صف</span>
                    </button>
                    <button
                      type="button"
                      onClick={onDeleteRow}
                      className="h-[28px] px-2 flex items-center gap-1 rounded-lg bg-[#eef3f9] hover:bg-rose-50 border border-slate-300/80 text-rose-700 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer"
                      title="حذف صف"
                    >
                      <Trash2 className="w-3.5 h-3.5 text-rose-600" />
                      <span>حذف صف</span>
                    </button>
                    <button
                      type="button"
                      onClick={onInsertCol}
                      className="h-[28px] px-2 flex items-center gap-1 rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer"
                      title="إدراج عمود"
                    >
                      <Plus className="w-3.5 h-3.5 text-sky-700" />
                      <span>عمود</span>
                    </button>
                    <button
                      type="button"
                      onClick={onDeleteCol}
                      className="h-[28px] px-2 flex items-center gap-1 rounded-lg bg-[#eef3f9] hover:bg-rose-50 border border-slate-300/80 text-rose-700 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer"
                      title="حذف عمود"
                    >
                      <Trash2 className="w-3.5 h-3.5 text-rose-600" />
                      <span>حذف عمود</span>
                    </button>

                    {onSortColumn && (
                      <button
                        type="button"
                        onClick={() => onSortColumn(selectedCell.replace(/\d+/, '') || 'A', 'asc')}
                        className="h-[28px] px-2 flex items-center gap-1 rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer"
                        title="فرز تصاعدي"
                      >
                        <ArrowDownAZ className="w-3.5 h-3.5 text-sky-700" />
                        <span>فرز</span>
                      </button>
                    )}

                    <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                    {onOpenChartModal && (
                      <button
                        type="button"
                        onClick={onOpenChartModal}
                        className="h-[28px] px-2 flex items-center gap-1 rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 text-[11px] font-semibold active:scale-95 transition cursor-pointer shadow-2xs"
                        title="مخطط بياني"
                      >
                        <BarChart3 className="w-3.5 h-3.5 text-emerald-700" />
                        <span>مخطط</span>
                      </button>
                    )}

                    {onOpenExcelTemplates && (
                      <button
                        type="button"
                        onClick={onOpenExcelTemplates}
                        className="h-[28px] px-2.5 bg-gradient-to-r from-emerald-600 to-teal-600 text-white rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1"
                        title="قوالب مالية"
                      >
                        <FileSpreadsheet className="w-3.5 h-3.5" />
                        <span>قوالب</span>
                      </button>
                    )}

                    {onSaveDocument && (
                      <button
                        type="button"
                        onClick={onSaveDocument}
                        className="h-[28px] px-2.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1"
                        title="حفظ المصنف (Ctrl+S)"
                      >
                        <Save className="w-3.5 h-3.5" />
                        <span>حفظ</span>
                      </button>
                    )}

                    {onShareDocument && (
                      <button
                        type="button"
                        onClick={onShareDocument}
                        className="h-[28px] px-2.5 bg-gradient-to-r from-blue-600 to-indigo-600 text-white rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1"
                        title="مشاركة"
                      >
                        <Share2 className="w-3.5 h-3.5" />
                        <span>مشاركة</span>
                      </button>
                    )}

                    <button
                      type="button"
                      onClick={onExportPdf}
                      className="h-[28px] px-2.5 bg-rose-600 hover:bg-rose-700 text-white rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1"
                      title="تصدير PDF"
                    >
                      <Download className="w-3.5 h-3.5" />
                      <span>PDF</span>
                    </button>

                    {onOpenWordExcelSync && (
                      <button
                        type="button"
                        onClick={onOpenWordExcelSync}
                        className="h-[28px] px-2.5 bg-teal-700 hover:bg-teal-800 text-white rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1"
                        title="مزامنة وورد"
                      >
                        <ArrowLeftRight className="w-3.5 h-3.5 text-emerald-200" />
                        <span>مزامنة</span>
                      </button>
                    )}
                  </div>
                </div>
              </div>
            )}

            {/* ======================= TAB 2: INSERT (إدراج) - سطرين ======================= */}
            {currentTab === 'insert' && (
              <div className="ribbon-tab-content-group w-full">
                <div className="ribbon-scroll-row">
                  <div className="inline-flex items-center gap-0.5 shrink-0">
                    <button
                      type="button"
                      onClick={() => handleGenerateAiAssets()}
                      disabled={aiLoading}
                      className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-gradient-to-l from-violet-600 to-indigo-600 hover:from-violet-700 hover:to-indigo-700 text-white text-[11px] font-bold shadow-2xs active:scale-95 transition cursor-pointer shrink-0 disabled:opacity-60"
                      title="توليد وجلب رموز قضائية وأشكال ذكية وصور وخلفيات وسمات للخلايا بالذكاء الاصطناعي"
                    >
                      {aiLoading ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Sparkles className="w-3.5 h-3.5 text-amber-300" />}
                      <span>{aiLoading ? 'جاري التوليد...' : 'مزايا AI ✨'}</span>
                    </button>
                    <button
                      type="button"
                      data-ribbon-trigger="true"
                      onClick={(e) => toggleMenu('ai_assets_menu', e)}
                      className={`h-[28px] px-1.5 flex items-center justify-center rounded-lg border cursor-pointer shrink-0 shadow-2xs transition ${
                        activeMenu?.id === 'ai_assets_menu'
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                          : 'bg-[#eef3f9] border-slate-300/80 hover:bg-sky-100/80 text-slate-800'
                      }`}
                      title="تخصيص فئة ووصف المزايا الذكية"
                    >
                      <ChevronDown className="w-3 h-3" />
                    </button>
                  </div>

                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                  {onOpenPlatformMiniWindow && (
                    <div className="flex items-center gap-1 shrink-0">
                      {EXTERNAL_AI_PLATFORMS.map((platformCfg) => {
                        const isPlatOpen = Boolean(
                          openPlatformStudios
                            ? openPlatformStudios[platformCfg.id]
                            : isPlatformMiniWindowOpen && platformMiniWindowId === platformCfg.id
                        );
                        return (
                          <div key={platformCfg.id} className="inline-flex items-center gap-0.5 shrink-0">
                            <button
                              type="button"
                              onClick={() => onOpenPlatformMiniWindow(platformCfg.id)}
                              className={`h-[28px] px-2 flex items-center gap-1 rounded-lg border text-[10.5px] font-extrabold active:scale-95 transition cursor-pointer shrink-0 whitespace-nowrap ${
                                platformCfg.stripBtnClass
                              } ${isPlatOpen ? platformCfg.stripActiveClass : ''}`}
                              title={`فتح استديو ${platformCfg.name} لمعالجة جداول Excel والصيغ`}
                            >
                              <span>{platformCfg.badgeDot}</span>
                              <span>{platformCfg.name}</span>
                            </button>
                            {isPlatOpen && onClosePlatformMiniWindow && (
                              <button
                                type="button"
                                onClick={() => onClosePlatformMiniWindow(platformCfg.id)}
                                className="h-[28px] px-1.5 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-[10px] font-black flex items-center justify-center cursor-pointer shrink-0"
                                title={`إغلاق استديو ${platformCfg.name}`}
                              >
                                <X className="w-3 h-3 stroke-[2.5]" />
                              </button>
                            )}
                          </div>
                        );
                      })}
                    </div>
                  )}

                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                  <button
                    type="button"
                    onClick={onInsertRow}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <TableIcon className="w-3.5 h-3.5 text-emerald-700" />
                    <span>إدراج صف / جدول</span>
                  </button>

                  <button
                    type="button"
                    onClick={onInsertCol}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <Plus className="w-3.5 h-3.5 text-sky-700" />
                    <span>إدراج عمود</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => {
                      if (onOpenImageModal) onOpenImageModal();
                      else if (onInsertImage) onInsertImage('');
                    }}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <ImageIcon className="w-3.5 h-3.5 text-sky-700" />
                    <span>صورة</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onInsertFormula('=HYPERLINK("https://", "الرابط")')}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <FileText className="w-3.5 h-3.5 text-cyan-700" />
                    <span>رابط تشعبي</span>
                  </button>
                </div>

                <div className="ribbon-scroll-row">
                  {aiError && (
                    <span className="inline-flex items-center gap-1 px-2 h-[28px] bg-rose-50 border border-rose-200 text-rose-700 rounded-lg text-[11px] font-bold shrink-0">
                      <span>{aiError}</span>
                    </span>
                  )}

                  {aiAssets.map((asset) => {
                    const isApplied = appliedAiId === asset.id;
                    return (
                      <button
                        key={asset.id}
                        type="button"
                        onClick={() => handleApplyAiAsset(asset)}
                        className={`h-[28px] px-2.5 flex items-center gap-1 rounded-lg border text-[11px] active:scale-95 transition cursor-pointer shrink-0 shadow-2xs ${
                          isApplied
                            ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                            : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80 font-semibold'
                        }`}
                        title={`${asset.description || asset.label} (انقر للتطبيق على الخلية أو الورقة)`}
                      >
                        <span
                          className="w-2.5 h-2.5 rounded-full border border-white/80 shrink-0"
                          style={{ backgroundColor: asset.badgeColor || '#4f46e5' }}
                        />
                        {getAiCategoryIcon(asset.category)}
                        <span>{isApplied ? 'تم التطبيق ✓' : asset.label}</span>
                      </button>
                    );
                  })}

                  <button
                    type="button"
                    onClick={onOpenChartModal}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-bold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <BarChart3 className="w-3.5 h-3.5" />
                    <span>معالج المخططات</span>
                  </button>

                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                  <button
                    type="button"
                    onClick={() => onInsertChart?.('column')}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <BarChart3 className="w-3.5 h-3.5 text-sky-700" />
                    <span>عمودي</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onInsertChart?.('pie')}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <PieChartIcon className="w-3.5 h-3.5 text-amber-600" />
                    <span>دائري</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onInsertChart?.('line')}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <LineChartIcon className="w-3.5 h-3.5 text-purple-600" />
                    <span>خطي</span>
                  </button>

                  {onOpenWordExcelSync && (
                    <>
                      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />
                      <button
                        type="button"
                        onClick={onOpenWordExcelSync}
                        className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-teal-700 hover:bg-teal-800 text-white text-[11px] font-bold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                      >
                        <ArrowLeftRight className="w-3.5 h-3.5" />
                        <span>مزامنة مع وورد</span>
                      </button>
                    </>
                  )}
                </div>
              </div>
            )}

            {/* ======================= TAB 3: FORMULAS (الصيغ والدوال) - سطرين ======================= */}
            {currentTab === 'formulas' && (
              <div className="ribbon-tab-content-group w-full">
                <div className="ribbon-scroll-row">
                  <button
                    type="button"
                    data-ribbon-trigger="true"
                    onClick={(e) => toggleMenu('formulas_menu', e)}
                    className={`h-[28px] px-2.5 rounded-lg border text-[11px] font-bold flex items-center gap-1 shadow-2xs active:scale-95 transition cursor-pointer shrink-0 ${
                      activeMenu?.id === 'formulas_menu'
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                        : 'bg-emerald-600 hover:bg-emerald-700 text-white border-emerald-700'
                    }`}
                    title="مكتبة الدوال الحسابية المتقدمة"
                  >
                    <span className="font-serif italic font-bold">fx</span>
                    <span>إدراج دالة ▾</span>
                  </button>

                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                  {onOpenPlatformMiniWindow && (
                    <div className="flex items-center gap-1 shrink-0">
                      {EXTERNAL_AI_PLATFORMS.map((platformCfg) => {
                        const isPlatOpen = Boolean(
                          openPlatformStudios
                            ? openPlatformStudios[platformCfg.id]
                            : isPlatformMiniWindowOpen && platformMiniWindowId === platformCfg.id
                        );
                        return (
                          <button
                            key={platformCfg.id}
                            type="button"
                            onClick={() => onOpenPlatformMiniWindow(platformCfg.id)}
                            className={`h-[28px] px-2 flex items-center gap-1 rounded-lg border text-[10.5px] font-extrabold active:scale-95 transition cursor-pointer shrink-0 whitespace-nowrap ${
                              platformCfg.stripBtnClass
                            } ${isPlatOpen ? platformCfg.stripActiveClass : ''}`}
                            title={`تشغيل ${platformCfg.name} لتوليد وشرح الصيغ`}
                          >
                            <span>{platformCfg.badgeDot}</span>
                            <span>{platformCfg.name}</span>
                          </button>
                        );
                      })}
                      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />
                    </div>
                  )}

                  {[
                    { label: '∑ جمع (SUM)', autoFn: 'SUM' as AutoSumFunc, f: '=SUM(A1:A10)' },
                    { label: 'متوسط (AVERAGE)', autoFn: 'AVERAGE' as AutoSumFunc, f: '=AVERAGE(A1:A10)' },
                    { label: 'عد (COUNT)', autoFn: 'COUNT' as AutoSumFunc, f: '=COUNT(A1:A10)' },
                    { label: 'أقصى (MAX)', autoFn: 'MAX' as AutoSumFunc, f: '=MAX(A1:A10)' },
                    { label: 'أدنى (MIN)', autoFn: 'MIN' as AutoSumFunc, f: '=MIN(A1:A10)' },
                  ].map((item) => (
                    <button
                      key={item.label}
                      type="button"
                      onClick={() => {
                        if (item.autoFn && onAutoSum) onAutoSum(item.autoFn);
                        else onInsertFormula(item.f);
                      }}
                      className="h-[28px] px-2.5 rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/80 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                    >
                      {item.label}
                    </button>
                  ))}
                </div>

                <div className="ribbon-scroll-row">
                  {[
                    { label: 'شرط IF', f: '=IF(B2>50, "ناجح", "راسب")' },
                    { label: 'VLOOKUP', f: '=VLOOKUP(A1, B1:D10, 2, FALSE)' },
                    { label: 'XLOOKUP', f: '=XLOOKUP(A1, B1:B10, C1:C10, "غير متوفر")' },
                    { label: 'SUMIF', f: '=SUMIF(A1:A20, ">50", B1:B20)' },
                    { label: 'COUNTIF', f: '=COUNTIF(A1:A20, ">100")' },
                  ].map((item) => (
                    <button
                      key={item.label}
                      type="button"
                      onClick={() => onInsertFormula(item.f)}
                      className="h-[28px] px-2.5 rounded-lg bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/80 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                    >
                      {item.label}
                    </button>
                  ))}
                </div>
              </div>
            )}

            {/* ======================= TAB 4: DATA (بيانات) - سطرين ======================= */}
            {currentTab === 'data' && (
              <div className="ribbon-tab-content-group w-full">
                <div className="ribbon-scroll-row">
                  {onSortColumn && (
                    <>
                      <button
                        type="button"
                        onClick={() => onSortColumn(selectedCell.replace(/\d+/, '') || 'A', 'asc')}
                        className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                      >
                        <ArrowDownAZ className="w-3.5 h-3.5 text-sky-700" />
                        <span>فرز أ-ي</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => onSortColumn(selectedCell.replace(/\d+/, '') || 'A', 'desc')}
                        className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                      >
                        <ArrowUpZA className="w-3.5 h-3.5 text-sky-700" />
                        <span>فرز ي-أ</span>
                      </button>
                    </>
                  )}

                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                  <button
                    type="button"
                    onClick={() => {}}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <Filter className="w-3.5 h-3.5 text-emerald-700" />
                    <span>تصفية البيانات</span>
                  </button>
                </div>

                <div className="ribbon-scroll-row">
                  <button
                    type="button"
                    onClick={() => onFreezePanes('row')}
                    className="h-[28px] px-2.5 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs transition cursor-pointer shrink-0"
                  >
                    تجميد الصف العلوي
                  </button>
                  <button
                    type="button"
                    onClick={() => onFreezePanes('col')}
                    className="h-[28px] px-2.5 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs transition cursor-pointer shrink-0"
                  >
                    تجميد العمود الأول
                  </button>
                  {onOpenWordExcelSync && (
                    <>
                      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />
                      <button
                        type="button"
                        onClick={onOpenWordExcelSync}
                        className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-teal-700 hover:bg-teal-800 text-white text-[11px] font-bold active:scale-95 transition cursor-pointer shadow-2xs shrink-0"
                      >
                        <ArrowLeftRight className="w-3.5 h-3.5 text-emerald-200" />
                        <span>ربط ومزامنة مع وورد</span>
                      </button>
                    </>
                  )}
                </div>
              </div>
            )}

            {/* ======================= TAB 5: VIEW (عرض) - سطرين ======================= */}
            {currentTab === 'view' && (
              <div className="ribbon-tab-content-group w-full">
                <div className="ribbon-scroll-row">
                  <button
                    type="button"
                    onClick={() => setViewMode?.('normal')}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <TableIcon className="w-3.5 h-3.5 text-emerald-700" />
                    <span>عرض عادي</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setViewMode?.('page')}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-sky-700" />
                    <span>تخطيط الصفحة</span>
                  </button>
                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />
                  <button
                    type="button"
                    onClick={() => toggleGridlines?.(true)}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <Grid className="w-3.5 h-3.5 text-slate-700" />
                    <span>خطوط الشبكة</span>
                  </button>
                </div>

                <div className="ribbon-scroll-row">
                  <button
                    type="button"
                    onClick={() => onFreezePanes('row')}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <span>تجميد الصف العلوي</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onFreezePanes('col')}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <span>تجميد العمود</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onFreezePanes('none')}
                    className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs active:scale-95 transition cursor-pointer shrink-0"
                  >
                    <span>إلغاء التجميد</span>
                  </button>
                </div>
              </div>
            )}

            {/* ======================= TAB 6: DATA LAYOUT (الجداول والتنسيق) - سطرين ======================= */}
            {currentTab === 'data_layout' && (
              <div className="ribbon-tab-content-group w-full">
                <div className="ribbon-scroll-row">
                  {onApplyTableStyle && (
                    <>
                      <span className="text-[11px] font-bold text-slate-600 shrink-0">أنماط الجدول:</span>
                      <button
                        type="button"
                        onClick={() => onApplyTableStyle('navy')}
                        className="h-[28px] px-2.5 rounded-lg text-[11px] font-bold bg-blue-900 text-white hover:bg-blue-800 shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                      >
                        أزرق ملكي
                      </button>
                      <button
                        type="button"
                        onClick={() => onApplyTableStyle('green')}
                        className="h-[28px] px-2.5 rounded-lg text-[11px] font-bold bg-emerald-700 text-white hover:bg-emerald-600 shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                      >
                        أخضر مالي
                      </button>
                      <button
                        type="button"
                        onClick={() => onApplyTableStyle('slate')}
                        className="h-[28px] px-2.5 rounded-lg text-[11px] font-bold bg-slate-700 text-white hover:bg-slate-600 shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                      >
                        رمادي كلاسيك
                      </button>
                    </>
                  )}
                </div>

                <div className="ribbon-scroll-row">
                  <button
                    type="button"
                    data-ribbon-trigger="true"
                    onClick={(e) => toggleMenu('borders', e)}
                    className={`h-[28px] px-2.5 flex items-center gap-1 rounded-lg border text-[11px] active:scale-95 transition cursor-pointer shrink-0 shadow-2xs ${
                      activeMenu?.id === 'borders'
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                        : 'bg-[#eef3f9] border-slate-300/80 hover:bg-sky-100/80 text-slate-800 font-semibold'
                    }`}
                  >
                    <Grid className="w-3.5 h-3.5 text-slate-700" />
                    <span>حدود الخلايا</span>
                  </button>
                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />
                  <button
                    type="button"
                    onClick={() => onFreezePanes('row')}
                    className="h-[28px] px-2.5 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs transition cursor-pointer shrink-0"
                  >
                    تجميد صف
                  </button>
                  <button
                    type="button"
                    onClick={() => onFreezePanes('col')}
                    className="h-[28px] px-2.5 rounded-lg bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 text-[11px] font-semibold shadow-2xs transition cursor-pointer shrink-0"
                  >
                    تجميد عمود
                  </button>
                  {onOpenWordExcelSync && (
                    <>
                      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />
                      <button
                        type="button"
                        onClick={onOpenWordExcelSync}
                        className="h-[28px] px-2.5 flex items-center gap-1 rounded-lg bg-teal-700 hover:bg-teal-800 text-white text-[11px] font-bold shadow-2xs transition cursor-pointer shrink-0"
                      >
                        <ArrowLeftRight className="w-3.5 h-3.5" />
                        <span>مزامنة مع وورد</span>
                      </button>
                    </>
                  )}
                </div>
              </div>
            )}

            {/* ======================= TAB 7: FILE (ملف والطباعة) - سطرين ======================= */}
            {currentTab === 'file' && (
              <div className="ribbon-tab-content-group w-full">
                {/* السطر الأول: حفظ وفتح واستيراد */}
                <div className="ribbon-scroll-row">
                  {onSaveDocument && (
                    <button
                      type="button"
                      onClick={onSaveDocument}
                      className="h-[28px] px-2.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                      title="حفظ مصنف إكسل (Ctrl+S)"
                    >
                      <Save className="w-3.5 h-3.5" />
                      <span>حفظ المصنف</span>
                    </button>
                  )}

                  {onSaveAsDocument && (
                    <button
                      type="button"
                      onClick={onSaveAsDocument}
                      className="h-[28px] px-2.5 bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/80 rounded-lg text-[11px] font-semibold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                      title="حفظ باسم مخصص"
                    >
                      <HardDrive className="w-3.5 h-3.5 text-sky-700" />
                      <span>حفظ باسم...</span>
                    </button>
                  )}

                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                  {onOpenXlsxDocument && (
                    <button
                      type="button"
                      onClick={onOpenXlsxDocument}
                      className="h-[28px] px-2.5 bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/80 rounded-lg text-[11px] font-semibold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                    >
                      <FolderOpen className="w-3.5 h-3.5 text-amber-600" />
                      <span>فتح XLSX</span>
                    </button>
                  )}

                  {onOpenPdfDocument && (
                    <button
                      type="button"
                      onClick={onOpenPdfDocument}
                      className="h-[28px] px-2.5 bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/80 rounded-lg text-[11px] font-semibold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                    >
                      <FileText className="w-3.5 h-3.5 text-rose-600" />
                      <span>فتح PDF</span>
                    </button>
                  )}

                  {onOpenDocument && !onOpenXlsxDocument && (
                    <button
                      type="button"
                      onClick={onOpenDocument}
                      className="h-[28px] px-2.5 bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/80 rounded-lg text-[11px] font-semibold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                    >
                      <FolderOpen className="w-3.5 h-3.5 text-amber-600" />
                      <span>فتح ملف...</span>
                    </button>
                  )}

                  {onOpenLocalStorage && (
                    <button
                      type="button"
                      onClick={onOpenLocalStorage}
                      className="h-[28px] px-2.5 bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/80 rounded-lg text-[11px] font-semibold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                    >
                      <Smartphone className="w-3.5 h-3.5 text-purple-700" />
                      <span>استيراد أندرويد</span>
                    </button>
                  )}
                </div>

                {/* السطر الثاني: جديد، قوالب، مشاركة، طباعة، تصدير */}
                <div className="ribbon-scroll-row">
                  {onNewBlankWorkbook && (
                    <button
                      type="button"
                      onClick={onNewBlankWorkbook}
                      className="h-[28px] px-2.5 bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/80 rounded-lg text-[11px] font-semibold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                    >
                      <FilePlus className="w-3.5 h-3.5 text-sky-700" />
                      <span>جديد فارغ</span>
                    </button>
                  )}

                  {onNewDocument && (
                    <button
                      type="button"
                      onClick={onNewDocument}
                      className="h-[28px] px-2.5 bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/80 rounded-lg text-[11px] font-semibold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                    >
                      <Plus className="w-3.5 h-3.5 text-emerald-600" />
                      <span>قوالب جديدة</span>
                    </button>
                  )}

                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                  {onShareDocument && (
                    <button
                      type="button"
                      onClick={onShareDocument}
                      className="h-[28px] px-2.5 bg-gradient-to-r from-blue-600 to-indigo-600 text-white rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                    >
                      <Share2 className="w-3.5 h-3.5 text-white" />
                      <span>مشاركة</span>
                    </button>
                  )}

                  <button
                    type="button"
                    onClick={onPrint}
                    className="h-[28px] px-2.5 bg-gradient-to-r from-indigo-600 to-blue-700 text-white rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                  >
                    <Printer className="w-3.5 h-3.5" />
                    <span>طباعة</span>
                  </button>

                  <button
                    type="button"
                    onClick={onExportXlsx}
                    className="h-[28px] px-2.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                  >
                    <Download className="w-3.5 h-3.5" />
                    <span>تصدير XLSX</span>
                  </button>

                  <button
                    type="button"
                    onClick={onExportCsv}
                    className="h-[28px] px-2.5 bg-teal-600 hover:bg-teal-700 text-white rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                    <span>تصدير CSV</span>
                  </button>

                  <button
                    type="button"
                    onClick={onExportPdf}
                    className="h-[28px] px-2.5 bg-rose-600 hover:bg-rose-700 text-white rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                  >
                    <Download className="w-3.5 h-3.5" />
                    <span>تصدير PDF</span>
                  </button>

                  {onOpenPermissionsModal && (
                    <button
                      type="button"
                      onClick={onOpenPermissionsModal}
                      className="h-[28px] px-2.5 bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/80 rounded-lg text-[11px] font-semibold shadow-2xs transition active:scale-95 cursor-pointer flex items-center gap-1 shrink-0"
                    >
                      <ShieldCheck className="w-3.5 h-3.5 text-purple-700" />
                      <span>أذونات أندرويد</span>
                    </button>
                  )}
                </div>
              </div>
            )}
          </div>
        )}
      </div>

      {/* 4. SAFE FLOATING MENUS (ANCHORED FIXED POPOVER - OPENS UPWARD FROM BOTTOM BAR) */}
      {activeMenu && (() => {
        const openUpward = activeMenu.rect.top > window.innerHeight * 0.5;
        return (
          <div
            data-ribbon-menu="true"
            className="fixed z-[9999] bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 ring-1 ring-sky-950/5 p-2 animate-in fade-in zoom-in-95 text-xs text-right"
            style={{
              ...(openUpward
                ? { bottom: Math.max(48, window.innerHeight - activeMenu.rect.top + 6) }
                : { top: activeMenu.rect.bottom + 4 }),
              right: Math.max(8, Math.min(window.innerWidth - 270, window.innerWidth - activeMenu.rect.right)),
              maxWidth: '280px',
              maxHeight: openUpward
                ? `${Math.max(160, activeMenu.rect.top - 16)}px`
                : `${Math.max(160, window.innerHeight - activeMenu.rect.bottom - 16)}px`,
              overflowY: 'auto',
            }}
            onMouseDown={(e) => {
              if ((e.target as HTMLElement).closest('button')) {
                e.preventDefault();
              }
            }}
            onClick={(e) => e.stopPropagation()}
          >
          {/* Menu: Borders */}
          {activeMenu.id === 'borders' && (
            <div className="flex flex-col gap-1 w-48">
              <div className="text-[10px] font-bold text-slate-400 border-b border-slate-100 pb-1">حدود الخلايا</div>
              {[
                { label: 'كل الحدود (All Borders)', style: 'all', icon: Grid },
                { label: 'إطار سميك (Thick Box)', style: 'box', icon: Grid },
                { label: 'حد سفلي (Bottom Border)', style: 'bottom', icon: Grid },
                { label: 'حد سفلي مزدوج', style: 'double_bottom', icon: Grid },
                { label: 'إزالة الحدود (No Border)', style: 'none', icon: Eraser },
              ].map((b) => (
                <button
                  key={b.label}
                  type="button"
                  onClick={() => {
                    onUpdateSelectedCell({ border: b.style !== 'none', borderStyle: b.style });
                    closeMenu();
                  }}
                  className="w-full text-right px-2.5 py-1.5 hover:bg-emerald-50 text-slate-700 rounded text-[11px] font-medium flex items-center justify-between transition cursor-pointer"
                >
                  <span>{b.label}</span>
                  <b.icon className="w-3.5 h-3.5 text-slate-400" />
                </button>
              ))}
            </div>
          )}

          {/* Menu: Fill Color */}
          {activeMenu.id === 'fill_color' && (
            <div className="w-52">
              <div className="text-[10px] font-bold text-slate-400 border-b border-slate-100 pb-1 mb-1.5 flex justify-between items-center">
                <span>لون تعبئة الخلية</span>
                <button
                  type="button"
                  onClick={() => {
                    onUpdateSelectedCell({ bg: undefined });
                    closeMenu();
                  }}
                  className="text-rose-600 hover:underline text-[9px]"
                >
                  بلا تعبئة
                </button>
              </div>
              <div className="grid grid-cols-6 gap-1.5">
                {colors.map((c) => (
                  <button
                    key={c}
                    type="button"
                    onClick={() => {
                      onUpdateSelectedCell({ bg: c });
                      closeMenu();
                    }}
                    className="w-7 h-7 rounded border border-slate-300 hover:scale-110 transition shadow-2xs cursor-pointer flex items-center justify-center"
                    style={{ backgroundColor: c }}
                  >
                    {selectedCellData?.bg === c && <Check className="w-3.5 h-3.5 text-slate-900 invert" />}
                  </button>
                ))}
              </div>
            </div>
          )}

          {/* Menu: Text Color */}
          {activeMenu.id === 'text_color' && (
            <div className="w-52">
              <div className="text-[10px] font-bold text-slate-400 border-b border-slate-100 pb-1 mb-1.5 flex justify-between items-center">
                <span>لون النص</span>
                <button
                  type="button"
                  onClick={() => {
                    onUpdateSelectedCell({ color: '#000000' });
                    closeMenu();
                  }}
                  className="text-slate-600 hover:underline text-[9px]"
                >
                  تلقائي أسود
                </button>
              </div>
              <div className="grid grid-cols-6 gap-1.5">
                {colors.map((c) => (
                  <button
                    key={c}
                    type="button"
                    onClick={() => {
                      onUpdateSelectedCell({ color: c });
                      closeMenu();
                    }}
                    className="w-7 h-7 rounded border border-slate-300 hover:scale-110 transition shadow-2xs cursor-pointer flex items-center justify-center"
                    style={{ backgroundColor: c }}
                  >
                    {selectedCellData?.color === c && <Check className="w-3.5 h-3.5 text-slate-900 invert" />}
                  </button>
                ))}
              </div>
            </div>
          )}

          {/* Menu: Conditional Formatting */}
          {activeMenu.id === 'conditional_formatting' && (
            <div className="flex flex-col gap-1 w-56">
              <div className="text-[10px] font-bold text-slate-400 border-b border-slate-100 pb-1">أنماط التنسيق الشرطي</div>
              <button
                type="button"
                onClick={() => {
                  onUpdateSelectedCell({ bg: '#dcfce7', color: '#166534', bold: true });
                  closeMenu();
                }}
                className="w-full text-right px-2.5 py-1.5 hover:bg-emerald-50 text-slate-700 rounded text-[11px] font-medium transition cursor-pointer flex items-center justify-between"
              >
                <span>تمييز الخلايا (&gt; 50) بأخضر</span>
                <span className="w-3 h-3 rounded bg-emerald-300" />
              </button>
              <button
                type="button"
                onClick={() => {
                  onUpdateSelectedCell({ bg: '#fee2e2', color: '#991b1b', bold: true });
                  closeMenu();
                }}
                className="w-full text-right px-2.5 py-1.5 hover:bg-rose-50 text-slate-700 rounded text-[11px] font-medium transition cursor-pointer flex items-center justify-between"
              >
                <span>تمييز القيم السالبة بأحمر</span>
                <span className="w-3 h-3 rounded bg-rose-300" />
              </button>
              <button
                type="button"
                onClick={() => {
                  onUpdateSelectedCell({ bg: '#e0f2fe', color: '#075985', bold: true });
                  closeMenu();
                }}
                className="w-full text-right px-2.5 py-1.5 hover:bg-blue-50 text-slate-700 rounded text-[11px] font-medium transition cursor-pointer flex items-center justify-between"
              >
                <span>تدرج أشرطة البيانات الزرقاء</span>
                <span className="w-3 h-3 rounded bg-blue-300" />
              </button>
              <button
                type="button"
                onClick={() => {
                  onUpdateSelectedCell({ bg: undefined, color: undefined });
                  closeMenu();
                }}
                className="w-full text-right px-2.5 py-1 text-rose-600 hover:bg-rose-50 rounded text-[10px] font-bold transition cursor-pointer border-t border-slate-100 mt-1"
              >
                مسح قواعد التنسيق الشرطي
              </button>
            </div>
          )}

          {/* Menu: Format as Table */}
          {activeMenu.id === 'table_styles' && (
            <div className="flex flex-col gap-1 w-52">
              <div className="text-[10px] font-bold text-slate-400 border-b border-slate-100 pb-1">أنماط الجداول الجاهزة</div>
              {[
                { label: 'أزرق ملكي (Navy)', id: 'navy', color: '#1e3a8a' },
                { label: 'أخضر مالي (Emerald)', id: 'green', color: '#047857' },
                { label: 'رمادي كلاسيك (Slate)', id: 'slate', color: '#334155' },
                { label: 'برتقالي حديث (Amber)', id: 'amber', color: '#b45309' },
              ].map((style) => (
                <button
                  key={style.id}
                  type="button"
                  onClick={() => {
                    if (onApplyTableStyle) onApplyTableStyle(style.id);
                    closeMenu();
                  }}
                  className="w-full text-right px-2.5 py-1.5 hover:bg-slate-100 rounded text-[11px] font-medium transition cursor-pointer flex items-center justify-between"
                >
                  <span>{style.label}</span>
                  <span className="w-4 h-4 rounded border" style={{ backgroundColor: style.color }} />
                </button>
              ))}
            </div>
          )}

          {/* Menu: Currency Selector */}
          {activeMenu.id === 'currency_menu' && (
            <div className="flex flex-col gap-1 w-56">
              <div className="text-[10px] font-bold text-slate-400 border-b border-slate-100 pb-1">اختيار تنسيق العملة</div>
              {[
                { label: 'الريال اليمني (ر.ي)', id: 'currency_yer' as const, badge: 'ر.ي' },
                { label: 'الريال السعودي (ر.س)', id: 'currency_sar' as const, badge: 'ر.س' },
                { label: 'الدولار الأمريكي ($)', id: 'currency_usd' as const, badge: '$' },
                { label: 'بلا عملة (عام)', id: 'general' as const, badge: 'عام' },
              ].map((cur) => {
                const isSelected = (selectedCellData?.format || 'general') === cur.id;
                return (
                  <button
                    key={cur.id}
                    type="button"
                    onClick={() => {
                      handleApplyCurrencyFormat(cur.id);
                      closeMenu();
                    }}
                    className={`w-full text-right px-2.5 py-1.5 rounded-lg text-[11px] font-semibold transition cursor-pointer flex items-center justify-between ${
                      isSelected
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 font-bold shadow-2xs'
                        : 'hover:bg-sky-50 text-slate-800'
                    }`}
                  >
                    <span>{cur.label}</span>
                    <span className={`text-[10px] bg-white border px-1.5 py-0.5 rounded font-bold ${
                      isSelected ? 'border-amber-300 text-amber-900' : 'border-slate-200 text-sky-800'
                    }`}>
                      {cur.badge}
                    </span>
                  </button>
                );
              })}
            </div>
          )}

          {/* Menu: AutoSum */}
          {activeMenu.id === 'autosum' && (
            <div className="flex flex-col gap-1 w-52">
              <div className="text-[10px] font-bold text-slate-400 border-b border-slate-100 pb-1">دوال الجمع والحساب السريع</div>
              {[
                { label: 'المجموع (SUM)', fn: 'SUM' as AutoSumFunc, formula: '=SUM(A1:A10)' },
                { label: 'المتوسط (AVERAGE)', fn: 'AVERAGE' as AutoSumFunc, formula: '=AVERAGE(A1:A10)' },
                { label: 'عد الأرقام (COUNT)', fn: 'COUNT' as AutoSumFunc, formula: '=COUNT(A1:A10)' },
                { label: 'الحد الأقصى (MAX)', fn: 'MAX' as AutoSumFunc, formula: '=MAX(A1:A10)' },
                { label: 'الحد الأدنى (MIN)', fn: 'MIN' as AutoSumFunc, formula: '=MIN(A1:A10)' },
              ].map((f) => (
                <button
                  key={f.label}
                  type="button"
                  onClick={() => {
                    if (onAutoSum) {
                      onAutoSum(f.fn);
                    } else {
                      onInsertFormula(f.formula);
                    }
                    closeMenu();
                  }}
                  className="w-full text-right px-2.5 py-1.5 hover:bg-emerald-50 rounded text-[11px] font-medium text-slate-700 transition cursor-pointer flex items-center justify-between"
                >
                  <span>{f.label}</span>
                  <span className="text-[9px] bg-emerald-100 text-emerald-800 px-1 py-0.5 rounded font-mono font-bold">تطبيق</span>
                </button>
              ))}
            </div>
          )}

          {/* Menu: Clear */}
          {activeMenu.id === 'clear' && (
            <div className="flex flex-col gap-1 w-44">
              <div className="text-[10px] font-bold text-slate-400 border-b border-slate-100 pb-1">خيارات المسح</div>
              <button
                type="button"
                onClick={() => {
                  onUpdateSelectedCell({
                    value: '',
                    formula: undefined,
                    bg: undefined,
                    color: undefined,
                    bold: false,
                    italic: false,
                    underline: false,
                    border: false
                  });
                  closeMenu();
                }}
                className="w-full text-right px-2.5 py-1.5 hover:bg-rose-50 text-rose-700 rounded text-[11px] font-semibold transition cursor-pointer"
              >
                مسح الكل (محتوى وتنسيق)
              </button>
              <button
                type="button"
                onClick={() => {
                  onUpdateSelectedCell({
                    bg: undefined,
                    color: undefined,
                    bold: false,
                    italic: false,
                    underline: false,
                    border: false
                  });
                  closeMenu();
                }}
                className="w-full text-right px-2.5 py-1.5 hover:bg-slate-100 text-slate-700 rounded text-[11px] font-medium transition cursor-pointer"
              >
                مسح التنسيقات فقط
              </button>
              <button
                type="button"
                onClick={() => {
                  if (onClearCell) {
                    onClearCell();
                  } else {
                    onUpdateSelectedCell({ value: '', formula: undefined });
                  }
                  closeMenu();
                }}
                className="w-full text-right px-2.5 py-1.5 hover:bg-slate-100 text-slate-700 rounded text-[11px] font-medium transition cursor-pointer"
              >
                مسح المحتويات فقط
              </button>
            </div>
          )}

          {/* Menu: Advanced Formulas */}
          {activeMenu.id === 'formulas_menu' && (
            <div className="flex flex-col gap-1 w-64">
              <div className="text-[10px] font-bold text-slate-400 border-b border-slate-100 pb-1">مكتبة الدوال المتقدمة</div>
              {[
                { label: 'VLOOKUP (بحث عمودي)', f: '=VLOOKUP(A1, B1:D10, 2, FALSE)' },
                { label: 'XLOOKUP (بحث متطور حديث)', f: '=XLOOKUP(A1, B1:B10, C1:C10, "غير متوفر")' },
                { label: 'IF (دالة الشرط المنطقي)', f: '=IF(B2>50, "ناجح", "راسب")' },
                { label: 'COUNTIF (عد بشرط)', f: '=COUNTIF(A1:A20, ">100")' },
                { label: 'SUMIF (جمع بشرط)', f: '=SUMIF(A1:A20, ">50", B1:B20)' },
                { label: 'CONCAT (دمج النصوص)', f: '=CONCAT(A1, " ", B1)' },
              ].map((item) => (
                <button
                  key={item.label}
                  type="button"
                  onClick={() => {
                    onInsertFormula(item.f);
                    closeMenu();
                  }}
                  className="w-full text-right px-2.5 py-1.5 hover:bg-emerald-50 text-slate-700 rounded text-[11px] font-semibold transition cursor-pointer flex items-center justify-between"
                >
                  <span className="font-mono text-[10px]">{item.label}</span>
                  <span className="text-[9px] bg-emerald-100 text-emerald-800 px-1 py-0.5 rounded font-mono font-bold">إدراج</span>
                </button>
              ))}
            </div>
          )}
          {/* Menu: AI Assets Generator */}
          {activeMenu.id === 'ai_assets_menu' && (
            <div className="flex flex-col gap-2 w-64 text-right">
              <div className="flex items-center justify-between border-b border-slate-100 pb-1 text-[11px] font-bold text-indigo-900">
                <span className="flex items-center gap-1">
                  <Sparkles className="w-3.5 h-3.5 text-violet-600" />
                  <span>توليد مزايا الجدول بالذكاء الاصطناعي</span>
                </span>
                <button
                  type="button"
                  onClick={closeMenu}
                  className="p-0.5 text-slate-400 hover:text-slate-600 cursor-pointer"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </div>

              <div className="grid grid-cols-2 gap-1">
                {EXCEL_AI_CATEGORY_OPTIONS.map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => handleGenerateAiAssets(opt.id)}
                    className={`px-2 py-1.5 rounded-lg text-[10.5px] font-bold border text-right cursor-pointer transition ${
                      aiCategory === opt.id
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 shadow-2xs'
                        : 'bg-[#eef3f9] hover:bg-sky-50 text-slate-800 border-slate-200'
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>

              <div className="pt-1.5 border-t border-slate-100 flex gap-1">
                <input
                  type="text"
                  value={aiPrompt}
                  onChange={(e) => setAiPrompt(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      handleGenerateAiAssets();
                    }
                  }}
                  placeholder="صف الشكل أو الرمز أو الخلفية..."
                  className="flex-1 bg-slate-50 border border-slate-300 rounded px-2 py-1 text-xs text-slate-900 outline-none"
                />
                <button
                  type="button"
                  onClick={() => handleGenerateAiAssets()}
                  className="px-2.5 py-1 bg-indigo-600 hover:bg-indigo-700 text-white rounded text-xs font-bold cursor-pointer"
                >
                  توليد
                </button>
              </div>
            </div>
          )}
          </div>
        );
      })()}
    </>
  );
};
