import React, { useState, useMemo, useEffect } from 'react';
import { 
  X, 
  FileDown, 
  Layout, 
  AlignJustify, 
  Check, 
  Loader2,
  FileText,
  Printer,
  Table as TableIcon,
  ShieldCheck,
  BookmarkCheck,
  Sparkles,
  Layers,
  Ratio,
  Share2,
  Lock,
  Key,
  Eye,
  EyeOff
} from 'lucide-react';
import { PdfExportOptions, WordDocumentState, ExcelSheet } from '../types';
import {
  generateWordPdfBlob,
  generateExcelPdfBlob,
  shareDocument,
  parsePageRange,
  paginateExcelRowsByHeight,
  estimateVectorPdfSize
} from '../utils/fileHandlers';
import {
  getExcelPrintBounds,
  getExcelColumnWidthsPercent,
  resolveFontStack,
  normalizeHtmlFontFamilies
} from '../utils/excelCalculations';
import { 
  calculateUnifiedPaperDimensionsAndScale, 
  calculateUnifiedDocumentPages, 
  formatPaperDimensionsLabel,
  UNIFIED_PAPER_SIZES,
  resolveWordDocumentMetrics,
  resolveWordEffectiveHeaderFooter,
  ensureDocumentFontsLoaded,
  extractDocumentFontNames,
  sanitizeWordHtmlForExportAndPreview
} from '../utils/paperDimensions';

interface PdfExportModalProps {
  isOpen: boolean;
  onClose: () => void;
  documentTitle: string;
  type: 'word' | 'excel';
  onExport: (options: PdfExportOptions, customFilename: string) => Promise<void>;
  onPrintDirect?: () => void;
  wordState?: WordDocumentState;
  activeSheet?: ExcelSheet;
}

export const PdfExportModal: React.FC<PdfExportModalProps> = ({
  isOpen,
  onClose,
  documentTitle,
  type,
  onExport,
  onPrintDirect,
  wordState,
  activeSheet,
}) => {
  const anyWord = wordState as any;
  const initialHasEdgeMargins = Boolean(anyWord?.marginTopBottom || anyWord?.marginLeftRight);
  const [orientation, setOrientation] = useState<'portrait' | 'landscape'>(
    wordState?.orientation || (type === 'excel' ? 'landscape' : 'portrait')
  );
  const [margins, setMargins] = useState<string>(
    type === 'excel'
      ? 'narrow'
      : initialHasEdgeMargins || wordState?.margins === 'custom'
      ? 'custom'
      : (wordState?.margins || 'fine_02')
  );
  const [paperSize, setPaperSize] = useState<'a3' | 'a4' | 'a5' | 'letter' | 'legal'>(
    ((anyWord?.pageSize || wordState?.paperSize || 'a4').toLowerCase() as any)
  );
  const [pdfStandard, setPdfStandard] = useState<'standard' | 'interactive' | 'pdf_a' | 'pdf_x' | 'pdf_e'>('standard');
  const [excelFitMode, setExcelFitMode] = useState<'fit-columns' | 'fit-sheet' | 'normal'>('fit-columns');
  const [showGridlines, setShowGridlines] = useState(true);
  const [repeatHeaderRow, setRepeatHeaderRow] = useState(true);
  const [filename, setFilename] = useState(documentTitle);
  const [saveAsDefault, setSaveAsDefault] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [activeAction, setActiveAction] = useState<'export' | 'share' | null>(null);
  const [exportProgress, setExportProgress] = useState<{ current: number; total: number } | null>(null);

  // Page range options (تحديد الصفحات المراد تصديرها)
  const [pageRangeMode, setPageRangeMode] = useState<'all' | 'current' | 'custom'>('all');
  const [customPageRange, setCustomPageRange] = useState('');

  // Password protection options
  const [enablePassword, setEnablePassword] = useState(false);
  const [pdfPassword, setPdfPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);

  const [fontsVersion, setFontsVersion] = useState(0);

  useEffect(() => {
    if (!isOpen) return;
    setFilename(documentTitle);
    setExportProgress(null);
    setActiveAction(null);
    if (type === 'word' && wordState) {
      const w = wordState as any;
      const hasEdge = Boolean(w.marginTopBottom || w.marginLeftRight);
      setOrientation(wordState.orientation || 'portrait');
      setPaperSize(((w.pageSize || wordState.paperSize || 'a4').toLowerCase() as any));
      setMargins(hasEdge || wordState.margins === 'custom' ? 'custom' : (wordState.margins || 'minimum'));

      let cancelled = false;
      Promise.all([
        ensureDocumentFontsLoaded(extractDocumentFontNames(wordState), 2200).catch(() => {}),
        typeof document !== 'undefined' && document.fonts?.ready ? document.fonts.ready.catch(() => {}) : Promise.resolve(),
      ]).then(() => {
        if (!cancelled) setFontsVersion((v) => v + 1);
      }).catch(() => {});
      return () => {
        cancelled = true;
      };
    } else if (type === 'excel') {
      setOrientation('landscape');
      setMargins('narrow');
    }
  }, [isOpen, type, wordState, documentTitle]);

  // Synchronized Unified Paper Dimensions & Mathematical Metrics
  const unifiedMetrics = useMemo(() => {
    if (type === 'word' && wordState) {
      return resolveWordDocumentMetrics(wordState, {
        paperSize,
        orientation,
        margins,
      });
    }
    return calculateUnifiedPaperDimensionsAndScale({
      paperSize,
      orientation,
      margins,
      customMargins: wordState?.customMargins,
      showHeader: false,
      showFooter: false,
    });
  }, [type, paperSize, orientation, margins, wordState]);

  // Synchronized Total Page Count (Exact 100% parity with WordEditor, PrintPreviewModal, and PDF Export)
  const documentPages = useMemo(() => {
    if (type === 'word' && wordState) {
      const normalizedHtml = normalizeHtmlFontFamilies(sanitizeWordHtmlForExportAndPreview(wordState.contentHtml || ''));
      const pages = calculateUnifiedDocumentPages(normalizedHtml, unifiedMetrics);
      return Math.max(1, pages.length);
    }
    if (type === 'excel' && activeSheet) {
      if (excelFitMode === 'fit-sheet') return 1;
      const { maxRow, maxCol } = getExcelPrintBounds(activeSheet, false);
      const colWidthPcts = getExcelColumnWidthsPercent(activeSheet, maxCol, maxRow);
      const fontSizePt = maxCol > 16 ? 7 : maxCol > 12 ? 8 : maxCol > 8 ? 9 : 10;
      const cellPadding = maxCol > 16 ? '3px 4px' : maxCol > 12 ? '4px 5px' : maxCol > 8 ? '4px 6px' : '5px 7px';
      const printableW = Math.max(200, unifiedMetrics.widthPx - Math.max(14, unifiedMetrics.marginsPx.left) - Math.max(14, unifiedMetrics.marginsPx.right));
      const availH = Math.max(180, unifiedMetrics.heightPx - Math.max(14, unifiedMetrics.marginsPx.top) - Math.max(14, unifiedMetrics.marginsPx.bottom));
      const groups = paginateExcelRowsByHeight(
        activeSheet,
        maxRow,
        maxCol,
        colWidthPcts,
        printableW,
        availH,
        fontSizePt,
        cellPadding,
        excelFitMode,
        repeatHeaderRow,
        showGridlines
      );
      return Math.max(1, groups.length);
    }
    return 1;
  }, [type, wordState, activeSheet, unifiedMetrics, excelFitMode, repeatHeaderRow, showGridlines, fontsVersion]);

  // Calculated active page array based on range mode
  const selectedPages = useMemo(() => {
    if (pageRangeMode === 'all') {
      return Array.from({ length: documentPages }, (_, i) => i + 1);
    }
    if (pageRangeMode === 'current') {
      const curr = Math.min(Math.max(1, wordState?.currentPage || 1), documentPages);
      return [curr];
    }
    return parsePageRange(customPageRange, documentPages);
  }, [pageRangeMode, customPageRange, documentPages, wordState?.currentPage]);

  const pdfSizeEstimate = useMemo(
    () =>
      estimateVectorPdfSize({
        mode: type,
        pageCount: selectedPages.length || documentPages,
        doc: wordState,
        sheet: activeSheet,
      }),
    [type, selectedPages.length, documentPages, wordState, activeSheet]
  );

  if (!isOpen) return null;

  const handleExport = async () => {
    setIsExporting(true);
    setActiveAction('export');
    setExportProgress(null);
    try {
      if (typeof document !== 'undefined' && document.fonts?.ready) {
        await document.fonts.ready.catch(() => {});
      }
      if (saveAsDefault) {
        try {
          const defaults = {
            orientation,
            margins,
            paperSize,
            pdfStandard,
            updatedAt: new Date().toISOString()
          };
          localStorage.setItem('office_default_pdf_settings', JSON.stringify(defaults));
        } catch (e) {
          console.warn('Failed to save default PDF settings:', e);
        }
      }

      const passwordOptions = enablePassword && pdfPassword.trim() ? {
        enabled: true,
        password: pdfPassword.trim(),
        ownerPassword: pdfPassword.trim(),
      } : undefined;

      const effectiveHF = type === 'excel'
        ? { showHeader: false, showFooter: false }
        : resolveWordEffectiveHeaderFooter(wordState);

      await onExport(
        {
          orientation,
          margins: margins as any,
          customMargins: unifiedMetrics.marginsCm,
          paperSize: paperSize as any,
          pdfStandard,
          includeHeaderFooter: type === 'excel' ? false : (effectiveHF.showHeader || effectiveHF.showFooter),
          showHeader: effectiveHF.showHeader,
          showFooter: effectiveHF.showFooter,
          headerText: type === 'excel' ? '' : (wordState?.headerText || ''),
          footerText: type === 'excel' ? '' : (wordState?.footerText || ''),
          pageBgColor: type === 'excel' ? '#ffffff' : (wordState?.pageBgColor || '#ffffff'),
          excelFitMode,
          showGridlines,
          repeatHeaderRow,
          passwordProtection: passwordOptions,
          pageRangeMode,
          customPageRange: pageRangeMode === 'custom' ? customPageRange : undefined,
          currentPage: wordState?.currentPage || 1,
          onProgress: (current, total) => setExportProgress({ current, total }),
        },
        filename
      );
      onClose();
    } catch (err) {
      console.error('PDF export failed:', err);
    } finally {
      setIsExporting(false);
      setActiveAction(null);
      setExportProgress(null);
    }
  };

  const handleSharePdf = async () => {
    setIsExporting(true);
    setActiveAction('share');
    setExportProgress(null);
    try {
      if (typeof document !== 'undefined' && document.fonts?.ready) {
        await document.fonts.ready.catch(() => {});
      }
      const passwordOptions = enablePassword && pdfPassword.trim() ? {
        enabled: true,
        password: pdfPassword.trim(),
        ownerPassword: pdfPassword.trim(),
      } : undefined;

      const effectiveHF = type === 'excel'
        ? { showHeader: false, showFooter: false }
        : resolveWordEffectiveHeaderFooter(wordState);

      const options: PdfExportOptions = {
        orientation,
        margins: margins as any,
        customMargins: unifiedMetrics.marginsCm,
        paperSize: paperSize as any,
        pdfStandard,
        includeHeaderFooter: type === 'excel' ? false : (effectiveHF.showHeader || effectiveHF.showFooter),
        showHeader: effectiveHF.showHeader,
        showFooter: effectiveHF.showFooter,
        headerText: type === 'excel' ? '' : (wordState?.headerText || ''),
        footerText: type === 'excel' ? '' : (wordState?.footerText || ''),
        pageBgColor: type === 'excel' ? '#ffffff' : (wordState?.pageBgColor || '#ffffff'),
        excelFitMode,
        showGridlines,
        repeatHeaderRow,
        passwordProtection: passwordOptions,
        pageRangeMode,
        customPageRange: pageRangeMode === 'custom' ? customPageRange : undefined,
        currentPage: wordState?.currentPage || 1,
        onProgress: (current, total) => setExportProgress({ current, total }),
      };
      const cleanName = filename.trim() || documentTitle;
      if (type === 'word' && wordState) {
        const blob = await generateWordPdfBlob(wordState, options);
        await shareDocument(blob, `${cleanName}.pdf`, `مشاركة مستند PDF: ${cleanName}`);
      } else if (type === 'excel' && activeSheet) {
        const blob = await generateExcelPdfBlob(documentTitle, activeSheet, options, cleanName);
        await shareDocument(blob, `${cleanName}.pdf`, `مشاركة جدول PDF: ${cleanName}`);
      } else {
        await handleExport();
      }
      onClose();
    } catch (e: any) {
      if (e?.name !== 'AbortError') {
        console.error('Share PDF error:', e);
      }
    } finally {
      setIsExporting(false);
      setActiveAction(null);
      setExportProgress(null);
    }
  };

  const handleDirectPrint = () => {
    if (onPrintDirect) {
      onClose();
      onPrintDirect();
    } else {
      window.print();
    }
  };

  return (
    <div className="fixed inset-0 z-[200] flex items-center justify-center bg-black/60 p-4 backdrop-blur-xs">
      <div 
        id="pdf-export-modal"
        className="w-full max-w-lg rounded-2xl bg-white shadow-2xl border border-slate-200 overflow-hidden animate-in fade-in zoom-in duration-200 font-sans"
        dir="rtl"
      >
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-100 px-5 py-3.5 bg-linear-to-l from-red-50 via-white to-white">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-red-100 text-red-600 shadow-xs">
              <FileDown className="h-5 w-5" />
            </div>
            <div>
              <h2 className="text-base font-bold text-slate-800">
                تصدير PDF أو طباعة مباشرة
              </h2>
              <p className="text-xs text-slate-500">
                {type === 'word' ? 'تخطيط ومعاينة مستند وورد عالي الدقة' : 'جدول إكسل مع التنسيقات والخلايا'}
              </p>
            </div>
          </div>
          <button
            id="close-pdf-modal-btn"
            onClick={onClose}
            disabled={isExporting}
            className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-600 transition-colors"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {/* Body */}
        <div className="p-5 space-y-4 max-h-[75vh] overflow-y-auto">
          {/* Filename */}
          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1.5">
              اسم الملف المصدر:
            </label>
            <div className="relative">
              <input
                id="pdf-filename-input"
                type="text"
                value={filename}
                onChange={(e) => setFilename(e.target.value)}
                className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm text-slate-800 focus:border-red-500 focus:ring-2 focus:ring-red-100 outline-hidden font-medium"
                placeholder="اسم الملف"
              />
              <span className="absolute left-3 top-2.5 text-xs text-slate-400 font-mono">
                .pdf
              </span>
            </div>
          </div>

          {/* PDF Standard Profile */}
          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1.5">
              معيار وتوافق ملف PDF (نظام أندرويد والأجهزة):
            </label>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              {[
                { 
                  id: 'standard', 
                  title: 'Standard PDF (القياسي)', 
                  desc: 'مدعوم 100% عبر أي متصفح وقارئ PDF على أندرويد',
                  tag: 'توافق 100%'
                },
                { 
                  id: 'interactive', 
                  title: 'Interactive PDF (تفاعلي)', 
                  desc: 'تعبئة استمارات وكتابة مباشرة (Adobe Acrobat)',
                  tag: 'تفاعلي'
                },
                { 
                  id: 'pdf_a', 
                  title: 'PDF/A (أرشفة وحفظ محمي)', 
                  desc: 'حفظ مستندي طويل الأمد للقراءة الموثقة',
                  tag: 'أرشيف محمي'
                },
                { 
                  id: 'pdf_x', 
                  title: 'PDF/X (مطابع وتجهيز تجاري)', 
                  desc: 'دقة ألوان وطباعة عالية للمطابع التجارية',
                  tag: 'مطابع'
                },
                { 
                  id: 'pdf_e', 
                  title: 'PDF/E (رسوم هندسية)', 
                  desc: 'مخططات وتطبيقات هندسية متخصصة',
                  tag: 'هندسي'
                },
              ].map((std) => (
                <button
                  key={std.id}
                  type="button"
                  onClick={() => setPdfStandard(std.id as any)}
                  className={`p-2.5 text-right rounded-xl border transition text-xs flex flex-col justify-between ${
                    pdfStandard === std.id
                      ? 'border-red-600 bg-red-50/70 text-red-900 shadow-2xs font-bold'
                      : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-center justify-between mb-1">
                    <span className="font-bold">{std.title}</span>
                    <span className="text-[10px] bg-red-100 text-red-700 font-bold px-1.5 py-0.2 rounded">
                      {std.tag}
                    </span>
                  </div>
                  <p className="text-[10px] text-slate-500 font-normal leading-tight">{std.desc}</p>
                </button>
              ))}
            </div>
          </div>

          {/* Password Protection (تشفير وحماية بكلمة مرور) */}
          <div className="rounded-2xl border border-red-200/80 bg-red-50/40 p-3.5 space-y-2.5">
            <div className="flex items-center justify-between">
              <label className="flex items-center gap-2 cursor-pointer font-bold text-xs text-slate-800 select-none">
                <input
                  type="checkbox"
                  checked={enablePassword}
                  onChange={(e) => setEnablePassword(e.target.checked)}
                  className="w-4 h-4 rounded text-red-600 accent-red-600 cursor-pointer"
                />
                <span className="flex items-center gap-1.5 text-slate-900 font-bold">
                  <Lock className="w-4 h-4 text-red-600" />
                  <span>تشفير وحماية الملف بكلمة مرور (Password Protection)</span>
                </span>
              </label>
              <span className="text-[10px] bg-red-100 text-red-700 font-bold px-2 py-0.5 rounded-full">
                حماية الوثائق 🔒
              </span>
            </div>

            {enablePassword && (
              <div className="pt-2 border-t border-red-200/80 space-y-2 animate-in fade-in duration-150">
                <p className="text-[11px] text-slate-600">
                  سيُطلب من أي مستخدم إدخال كلمة المرور هذه لقراءة وتصفح ملف الـ PDF:
                </p>
                <div className="relative">
                  <input
                    type={showPassword ? 'text' : 'password'}
                    value={pdfPassword}
                    onChange={(e) => setPdfPassword(e.target.value)}
                    placeholder="أدخل كلمة المرور المطلوبة لفتح الملف..."
                    className="w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2 text-xs font-semibold text-slate-800 pr-9 focus:border-red-500 focus:ring-2 focus:ring-red-100 outline-hidden"
                  />
                  <button
                    type="button"
                    onClick={() => setShowPassword(!showPassword)}
                    className="absolute left-2.5 top-2 text-slate-400 hover:text-slate-600 p-0.5 cursor-pointer"
                    title={showPassword ? 'إخفاء كلمة المرور' : 'إظهار كلمة المرور'}
                  >
                    {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                  </button>
                  <Key className="w-4 h-4 text-slate-400 absolute right-2.5 top-2.5" />
                </div>
              </div>
            )}
          </div>

          {/* Page Range Selection (تحديد الصفحات المراد تصديرها) */}
          <div className="rounded-2xl border border-blue-200/80 bg-blue-50/40 p-3.5 space-y-3">
            <div className="flex items-center justify-between">
              <span className="flex items-center gap-1.5 font-bold text-xs text-slate-800">
                <Layers className="w-4 h-4 text-blue-600" />
                <span>الصفحات المراد تصديرها (Page Range):</span>
              </span>
              <span className="text-[10px] bg-blue-100 text-blue-800 font-bold px-2 py-0.5 rounded-full font-mono">
                {selectedPages.length} من {documentPages} {selectedPages.length === 1 ? 'صفحة' : 'صفحات'}
              </span>
            </div>

            <div className="grid grid-cols-3 gap-2">
              <button
                type="button"
                onClick={() => setPageRangeMode('all')}
                className={`p-2 rounded-xl border text-right transition cursor-pointer ${
                  pageRangeMode === 'all'
                    ? 'border-blue-600 bg-blue-600 text-white font-bold shadow-2xs'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-blue-50/50'
                }`}
              >
                <div className="text-[11px] font-bold">كافة الصفحات</div>
                <div className={`text-[9px] ${pageRangeMode === 'all' ? 'text-blue-100' : 'text-slate-500'}`}>
                  1 إلى {documentPages}
                </div>
              </button>

              <button
                type="button"
                onClick={() => setPageRangeMode('current')}
                className={`p-2 rounded-xl border text-right transition cursor-pointer ${
                  pageRangeMode === 'current'
                    ? 'border-blue-600 bg-blue-600 text-white font-bold shadow-2xs'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-blue-50/50'
                }`}
              >
                <div className="text-[11px] font-bold">الصفحة الحالية</div>
                <div className={`text-[9px] ${pageRangeMode === 'current' ? 'text-blue-100' : 'text-slate-500'}`}>
                  صفحة {Math.min(Math.max(1, wordState?.currentPage || 1), documentPages)}
                </div>
              </button>

              <button
                type="button"
                onClick={() => setPageRangeMode('custom')}
                className={`p-2 rounded-xl border text-right transition cursor-pointer ${
                  pageRangeMode === 'custom'
                    ? 'border-blue-600 bg-blue-600 text-white font-bold shadow-2xs'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-blue-50/50'
                }`}
              >
                <div className="text-[11px] font-bold">نطاق مخصص</div>
                <div className={`text-[9px] ${pageRangeMode === 'custom' ? 'text-blue-100' : 'text-slate-500'}`}>
                  تحديد نطاق
                </div>
              </button>
            </div>

            {pageRangeMode === 'custom' && (
              <div className="space-y-2 pt-1 animate-in fade-in duration-150">
                <div>
                  <label className="block text-[11px] text-slate-600 mb-1 font-medium">
                    أدخل أرقام الصفحات أو النطاق (مثال: <span className="font-mono dir-ltr text-blue-700 font-bold">1, 3, 5-8</span>):
                  </label>
                  <input
                    type="text"
                    value={customPageRange}
                    onChange={(e) => setCustomPageRange(e.target.value)}
                    placeholder="مثال: 1, 2-5 أو 1, 3, 7"
                    className="w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-xs font-mono text-slate-800 focus:border-blue-500 focus:ring-2 focus:ring-blue-100 outline-hidden"
                  />
                </div>

                {/* Quick preset chips */}
                <div className="flex flex-wrap gap-1.5 items-center">
                  <span className="text-[10px] text-slate-500 font-semibold">اختصارات سريعة:</span>
                  {[
                    { label: 'الصفحة 1', val: '1' },
                    ...(documentPages >= 3 ? [{ label: 'الصفحات 1-3', val: '1-3' }] : []),
                    ...(documentPages >= 5 ? [{ label: 'الصفحات 2-5', val: '2-5' }] : []),
                    { label: 'الصفحات الفردية', val: Array.from({ length: documentPages }, (_, i) => i + 1).filter(p => p % 2 !== 0).join(', ') },
                    { label: 'الصفحات الزوجية', val: Array.from({ length: documentPages }, (_, i) => i + 1).filter(p => p % 2 === 0).join(', ') },
                  ].map((chip) => (
                    <button
                      key={chip.label}
                      type="button"
                      onClick={() => setCustomPageRange(chip.val)}
                      className="text-[10px] bg-white border border-blue-200 text-blue-700 hover:bg-blue-100 font-medium px-2 py-0.5 rounded-lg transition-colors cursor-pointer"
                    >
                      {chip.label}
                    </button>
                  ))}
                </div>

                {/* Parsed output summary badge */}
                <div className="text-[10px] bg-blue-100/80 border border-blue-200 text-blue-900 rounded-lg p-2 font-medium flex items-center justify-between">
                  <span>الصفحات المحددة للتصدير:</span>
                  <span className="font-mono font-bold text-blue-950">
                    {selectedPages.length > 0 ? selectedPages.join(', ') : 'لا يوجد صفحات مطابقة'}
                  </span>
                </div>
              </div>
            )}
          </div>

          {/* Excel Specific Print & Fit Options */}
          {type === 'excel' && (
            <div className="space-y-3 bg-emerald-50/70 p-3.5 rounded-2xl border border-emerald-200">
              <div className="flex items-center justify-between border-b border-emerald-200 pb-1.5">
                <span className="font-bold text-emerald-900 text-xs flex items-center gap-1.5">
                  <TableIcon className="w-4 h-4 text-emerald-700" />
                  <span>خيارات تناسب وتخطيط جدول Excel:</span>
                </span>
                <span className="text-[10px] font-bold bg-emerald-100 text-emerald-800 px-2 py-0.5 rounded-full">
                  إكسل 📊
                </span>
              </div>

              {/* Column Fit Mode */}
              <div className="space-y-1.5">
                <label className="text-xs font-semibold text-emerald-950 block">
                  تناسب الصفحة والتحجيم (Scaling):
                </label>
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-1.5">
                  <button
                    type="button"
                    onClick={() => setExcelFitMode('fit-columns')}
                    className={`p-2 rounded-xl border text-right transition cursor-pointer ${
                      excelFitMode === 'fit-columns'
                        ? 'bg-emerald-600 text-white border-emerald-700 font-bold shadow-xs'
                        : 'bg-white text-slate-700 border-emerald-200 hover:bg-emerald-100/50'
                    }`}
                  >
                    <div className="text-[11px] font-bold">تناسب الأعمدة 🎯</div>
                    <div className={`text-[9px] ${excelFitMode === 'fit-columns' ? 'text-emerald-100' : 'text-slate-500'}`}>
                      ملاءمة كافة الأعمدة في الصفحة
                    </div>
                  </button>

                  <button
                    type="button"
                    onClick={() => setExcelFitMode('fit-sheet')}
                    className={`p-2 rounded-xl border text-right transition cursor-pointer ${
                      excelFitMode === 'fit-sheet'
                        ? 'bg-emerald-600 text-white border-emerald-700 font-bold shadow-xs'
                        : 'bg-white text-slate-700 border-emerald-200 hover:bg-emerald-100/50'
                    }`}
                  >
                    <div className="text-[11px] font-bold">ملاءمة الورقة 📄</div>
                    <div className={`text-[9px] ${excelFitMode === 'fit-sheet' ? 'text-emerald-100' : 'text-slate-500'}`}>
                      كامل الجدول في صفحة واحدة
                    </div>
                  </button>

                  <button
                    type="button"
                    onClick={() => setExcelFitMode('normal')}
                    className={`p-2 rounded-xl border text-right transition cursor-pointer ${
                      excelFitMode === 'normal'
                        ? 'bg-emerald-600 text-white border-emerald-700 font-bold shadow-xs'
                        : 'bg-white text-slate-700 border-emerald-200 hover:bg-emerald-100/50'
                    }`}
                  >
                    <div className="text-[11px] font-bold">الحجم الفعلي 📏</div>
                    <div className={`text-[9px] ${excelFitMode === 'normal' ? 'text-emerald-100' : 'text-slate-500'}`}>
                      الحجم الطبيعي 100%
                    </div>
                  </button>
                </div>
              </div>

              {/* Toggles */}
              <div className="pt-2 border-t border-emerald-200/80 flex flex-wrap items-center justify-between gap-2 text-xs">
                <label className="flex items-center gap-2 cursor-pointer font-medium text-emerald-950">
                  <input
                    type="checkbox"
                    checked={showGridlines}
                    onChange={(e) => setShowGridlines(e.target.checked)}
                    className="accent-emerald-600 rounded cursor-pointer"
                  />
                  <span>إظهار خطوط شبكة الجدول (Gridlines)</span>
                </label>
                <label className="flex items-center gap-2 cursor-pointer font-medium text-emerald-950">
                  <input
                    type="checkbox"
                    checked={repeatHeaderRow}
                    onChange={(e) => setRepeatHeaderRow(e.target.checked)}
                    className="accent-emerald-600 rounded cursor-pointer"
                  />
                  <span>تكرار صف العناوين في كل صفحة</span>
                </label>
              </div>
            </div>
          )}

          {/* Orientation */}
          <div>
            <div className="flex items-center justify-between mb-1.5">
              <label className="block text-xs font-semibold text-slate-700">
                اتجاه الصفحة:
              </label>
              {type === 'excel' && (
                <span className="text-[10px] text-emerald-700 font-bold bg-emerald-100 px-2 py-0.5 rounded-full">
                  موصى به لجداول البيانات: أفقي (Landscape) ↔
                </span>
              )}
            </div>
            <div className="grid grid-cols-2 gap-2.5">
              <button
                type="button"
                id="pdf-orient-portrait"
                onClick={() => setOrientation('portrait')}
                className={`flex items-center justify-center gap-2 p-2.5 rounded-xl border text-xs font-bold transition-all ${
                  orientation === 'portrait'
                    ? 'border-red-600 bg-red-50/60 text-red-700 shadow-xs'
                    : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                }`}
              >
                <div className="h-4 w-3.5 border-2 border-current rounded-xs" />
                <span>عمودي (Portrait) ↕</span>
                {orientation === 'portrait' && <Check className="h-3.5 w-3.5 text-red-600 mr-auto" />}
              </button>

              <button
                type="button"
                id="pdf-orient-landscape"
                onClick={() => setOrientation('landscape')}
                className={`flex items-center justify-center gap-2 p-2.5 rounded-xl border text-xs font-bold transition-all ${
                  orientation === 'landscape'
                    ? 'border-red-600 bg-red-50/60 text-red-700 shadow-xs'
                    : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                }`}
              >
                <div className="h-3 w-4.5 border-2 border-current rounded-xs" />
                <span>أفقي (Landscape) ↔</span>
                {orientation === 'landscape' && <Check className="h-3.5 w-3.5 text-red-600 mr-auto" />}
              </button>
            </div>
          </div>

          {/* Paper Size with focus on A4, Letter, A5 */}
          <div>
            <div className="flex items-center justify-between mb-1.5">
              <label className="text-xs font-semibold text-slate-700">
                حجم الورق الرياضي (A4, Letter, A5):
              </label>
              <span className="text-[10px] font-mono text-red-600 bg-red-50 px-2 py-0.5 rounded-full border border-red-200 font-bold">
                {unifiedMetrics.paperSize}: {unifiedMetrics.widthMm} × {unifiedMetrics.heightMm} مم
              </span>
            </div>
            <div className="grid grid-cols-3 sm:grid-cols-5 gap-1.5">
              {[
                { id: 'a4', label: 'A4', desc: '210×297 مم', tag: 'قياسي' },
                { id: 'letter', label: 'Letter', desc: '216×279 مم', tag: 'أمريكي' },
                { id: 'a5', label: 'A5', desc: '148×210 مم', tag: 'كتيب' },
                { id: 'a3', label: 'A3', desc: '297×420 مم', tag: 'كبير' },
                { id: 'legal', label: 'Legal', desc: '216×356 مم', tag: 'قانوني' },
              ].map((p) => (
                <button
                  key={p.id}
                  type="button"
                  id={`pdf-paper-${p.id}`}
                  onClick={() => setPaperSize(p.id as any)}
                  className={`p-2 text-center rounded-xl border transition-all cursor-pointer ${
                    paperSize === p.id
                      ? 'border-red-600 bg-red-50/70 text-red-800 shadow-xs font-bold ring-2 ring-red-400/40'
                      : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-center justify-between">
                    <p className="text-xs font-bold">{p.label}</p>
                    <span className="text-[8px] bg-slate-100 text-slate-500 rounded px-1">{p.tag}</span>
                  </div>
                  <p className="text-[9px] text-slate-400 mt-0.5 font-mono">{p.desc}</p>
                </button>
              ))}
            </div>
          </div>

          {/* Unified Dimensions & Page Count Live Metric Indicator */}
          <div className="rounded-xl border border-red-200/80 bg-linear-to-l from-red-50/60 via-amber-50/30 to-blue-50/40 p-3 shadow-2xs">
            <div className="flex items-center justify-between text-xs font-bold text-slate-800 mb-2">
              <span className="flex items-center gap-1.5 text-red-700">
                <Ratio className="w-3.5 h-3.5 text-red-600" />
                <span>حسابات المقاس والصفحات الموحدة (100% تطابق):</span>
              </span>
              <span className="bg-red-600 text-white font-mono text-[10px] px-2 py-0.5 rounded-full font-bold">
                {documentPages} {documentPages === 1 ? 'صفحة واحدة' : 'صفحات'}
              </span>
            </div>

            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-[11px] text-slate-600">
              <div className="bg-white/80 border border-slate-200/80 p-2 rounded-lg">
                <span className="text-[9px] text-slate-400 block">المقاس الفعلي:</span>
                <span className="font-bold text-slate-800 font-mono">
                  {unifiedMetrics.widthMm} × {unifiedMetrics.heightMm} مم
                </span>
              </div>
              <div className="bg-white/80 border border-slate-200/80 p-2 rounded-lg">
                <span className="text-[9px] text-slate-400 block">الأبعاد (سم و px):</span>
                <span className="font-bold text-slate-800 font-mono">
                  {unifiedMetrics.widthCm}×{unifiedMetrics.heightCm} سم
                </span>
              </div>
              <div className="bg-white/80 border border-slate-200/80 p-2 rounded-lg">
                <span className="text-[9px] text-slate-400 block">الحجم المتوقع (متجهي):</span>
                <span className="font-bold text-red-700 font-mono block">
                  {pdfSizeEstimate.formattedSize}
                </span>
                <span className="text-[9px] text-slate-500 font-mono">
                  ({pdfSizeEstimate.formattedRange})
                </span>
              </div>
              <div className="bg-white/80 border border-slate-200/80 p-2 rounded-lg">
                <span className="text-[9px] text-slate-400 block">تطابق العرض والطباعة:</span>
                <span className="font-bold text-emerald-700 flex items-center gap-1">
                  <Check className="w-3 h-3 text-emerald-600" />
                  <span>تطابق 100% وقابل للتحرير</span>
                </span>
              </div>
            </div>
          </div>

          {/* Margins */}
          <div>
            <div className="flex items-center justify-between mb-1.5">
              <label className="block text-xs font-semibold text-slate-700">
                هوامش الصفحة:
              </label>
              <span className="text-[10px] font-mono text-red-700 bg-red-50 px-2 py-0.5 rounded-full border border-red-200 font-bold">
                علوي {unifiedMetrics.marginsCm.top} سم | جانبي {unifiedMetrics.marginsCm.right} سم
              </span>
            </div>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
              {[
                { id: 'fine_02', label: 'افتراضي (0.2 سم)', desc: '2 مم مطابق للمحرر' },
                { id: 'narrow', label: 'ضيق', desc: '12.7 مم' },
                { id: 'normal', label: 'عادي', desc: '25.4 مم' },
                { id: 'wide', label: 'واسع', desc: '38.1 مم' },
              ].map((m) => (
                <button
                  key={m.id}
                  type="button"
                  id={`pdf-margin-${m.id}`}
                  onClick={() => setMargins(m.id)}
                  className={`p-2 text-center rounded-xl border transition-all cursor-pointer ${
                    margins === m.id
                      ? 'border-red-600 bg-red-50/60 text-red-700 shadow-xs font-bold'
                      : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                  }`}
                >
                  <p className="text-xs font-bold">{m.label}</p>
                  <p className="text-[10px] text-slate-400 mt-0.5">{m.desc}</p>
                </button>
              ))}
            </div>
            {margins === 'custom' && (
              <div className="mt-2 rounded-xl border border-amber-200 bg-amber-50/70 px-3 py-1.5 text-[11px] font-bold text-amber-800 flex items-center justify-between">
                <span>تمت مطابقة الهوامش المخصصة للمستند تلقائياً</span>
                <span className="font-mono">
                  {unifiedMetrics.marginsCm.top} / {unifiedMetrics.marginsCm.right} / {unifiedMetrics.marginsCm.bottom} / {unifiedMetrics.marginsCm.left} سم
                </span>
              </div>
            )}
          </div>

          {/* Save Defaults Checkbox */}
          <div className="rounded-xl bg-slate-50 p-2.5 border border-slate-200 flex items-center justify-between text-xs">
            <label className="flex items-center gap-2 cursor-pointer font-medium text-slate-700 select-none">
              <input
                type="checkbox"
                checked={saveAsDefault}
                onChange={(e) => setSaveAsDefault(e.target.checked)}
                className="w-4 h-4 rounded text-red-600 accent-red-600 cursor-pointer"
              />
              <span className="flex items-center gap-1">
                <BookmarkCheck className="w-3.5 h-3.5 text-red-600" />
                <span>حفظ هذه الإعدادات كافتراضية لعمليات التصدير القادمة</span>
              </span>
            </label>
          </div>
        </div>

        {/* Footer actions with Direct Print and Export */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 bg-slate-50 px-5 py-3.5">
          <button
            type="button"
            onClick={handleDirectPrint}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-300 bg-white px-3.5 py-2 text-xs font-bold text-slate-800 shadow-2xs hover:bg-slate-100 transition-colors cursor-pointer"
            title="طباعة مباشرة عبر طابعة النظام"
          >
            <Printer className="h-4 w-4 text-blue-600" />
            <span>طباعة مباشرة 🖨️</span>
          </button>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              id="cancel-pdf-btn"
              onClick={onClose}
              disabled={isExporting}
              className="rounded-xl border border-slate-200 px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-white transition-colors cursor-pointer"
            >
              إلغاء
            </button>
            <button
              type="button"
              id="share-pdf-btn"
              onClick={handleSharePdf}
              disabled={isExporting}
              className="inline-flex items-center gap-1.5 rounded-xl bg-gradient-to-r from-emerald-600 to-teal-600 px-4 py-2 text-xs font-bold text-white shadow-sm hover:from-emerald-500 hover:to-teal-500 transition-colors disabled:opacity-50 cursor-pointer"
            >
              {activeAction === 'share' && isExporting ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span>
                    {exportProgress
                      ? `جارٍ التجهيز (${exportProgress.current}/${exportProgress.total})...`
                      : 'جارٍ التجهيز...'}
                  </span>
                </>
              ) : (
                <>
                  <Share2 className="h-4 w-4" />
                  <span>مشاركة PDF 📤</span>
                </>
              )}
            </button>
            <button
              type="button"
              id="confirm-pdf-export-btn"
              onClick={handleExport}
              disabled={isExporting}
              className="inline-flex items-center gap-2 rounded-xl bg-red-600 px-5 py-2 text-xs font-bold text-white shadow-sm hover:bg-red-700 transition-colors disabled:opacity-50 cursor-pointer"
            >
              {activeAction === 'export' && isExporting ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span>
                    {exportProgress
                      ? `جارٍ التجهيز (${exportProgress.current}/${exportProgress.total})...`
                      : 'جارٍ المعالجة...'}
                  </span>
                </>
              ) : (
                <>
                  <FileDown className="h-4 w-4" />
                  <span>تصدير ملف PDF الآن</span>
                </>
              )}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
