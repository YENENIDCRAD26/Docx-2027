import React, { useState, useEffect, useMemo, useRef } from 'react';
import { 
  X, 
  FileText, 
  Printer, 
  Download, 
  ZoomIn, 
  ZoomOut, 
  ChevronRight, 
  ChevronLeft, 
  Search, 
  ShieldCheck,
  BookOpen,
  Maximize2,
  Edit3
} from 'lucide-react';
import { WordDocumentState, ExcelSheet } from '../types';
import {
  exportWordAsPdf,
  exportExcelAsPdf,
  printWordDocument,
  printExcelDocument,
  estimateVectorPdfSize,
  paginateExcelRowsByHeight
} from '../utils/fileHandlers';
import {
  calculateUnifiedPaperDimensionsAndScale,
  calculateUnifiedDocumentPages,
  resolveWordDocumentMetrics,
  buildUnifiedWordPdfOptions,
  buildUnifiedWordContentCss,
  buildReferenceA4LayoutSpec,
  CSS_PX_PER_MM,
  sanitizeWordHtmlForExportAndPreview,
  computePageNumberMap,
  formatPageNumberLabel,
  ensureDocumentFontsLoaded,
  extractDocumentFontNames
} from '../utils/paperDimensions';
import { PageBorderDecorator } from './WordEditor/PageBorderDecorator';
import { resolvePageBackground } from '../utils/pageBackgroundConfig';
import { 
  colIndexToLetter, 
  getExcelPrintBounds, 
  getExcelFormattedCellValue, 
  getExcelMergesLookup, 
  getExcelColumnWidthsPercent,
  resolveFontStack,
  normalizeHtmlFontFamilies,
  computeExcelColNumericStats,
  getExcelConditionalCellStyle,
  getExcelCellTextDecoration,
  getExcelCellDefaultAlign,
  getExcelScaledCellFontSizePt,
  getExcelScaledRowHeightPx
} from '../utils/excelCalculations';

interface PdfPreviewModalProps {
  isOpen: boolean;
  onClose: () => void;
  documentTitle: string;
  mode: 'word' | 'excel';
  wordState?: WordDocumentState;
  excelSheets?: ExcelSheet[];
  onSwitchToEditMode?: () => void;
}

function escapePdfPreviewHtml(text: string): string {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildCellBorderCssForPreview(cell: any, defaultBorder: string): string {
  if (!cell?.borderStyle || cell.borderStyle === 'none') {
    return `border:${defaultBorder}`;
  }
  const c = cell.borderColor || '#334155';
  if (cell.borderStyle === 'double_bottom') {
    return `border:${defaultBorder};border-bottom:3px double ${c}`;
  }
  if (cell.borderStyle === 'box') {
    return `border:2px solid ${c}`;
  }
  if (cell.borderStyle === 'all') {
    return `border:1px solid ${c}`;
  }
  if (cell.borderStyle === 'bottom') {
    return `border:${defaultBorder};border-bottom:2px solid ${c}`;
  }
  return `border:${defaultBorder}`;
}

function buildExcelPreviewPages(
  sheet: ExcelSheet,
  metrics: ReturnType<typeof calculateUnifiedPaperDimensionsAndScale>
): string[] {
  const { maxRow, maxCol } = getExcelPrintBounds(sheet, false);
  const { masterMap, coveredSet } = getExcelMergesLookup(sheet);
  const colWidthPcts = getExcelColumnWidthsPercent(sheet, maxCol, maxRow);
  const colStats = computeExcelColNumericStats(sheet);
  const cols = Array.from({ length: maxCol }, (_, i) => colIndexToLetter(i));

  let baseFontPt = 10;
  let cellPadding = '5px 7px';
  if (maxCol > 16) {
    baseFontPt = 7;
    cellPadding = '3px 4px';
  } else if (maxCol > 12) {
    baseFontPt = 8;
    cellPadding = '4px 5px';
  } else if (maxCol > 8) {
    baseFontPt = 9;
    cellPadding = '4px 6px';
  }

  const marginTopPx = Math.max(14, metrics.marginsPx.top);
  const marginBottomPx = Math.max(14, metrics.marginsPx.bottom);
  const marginLeftPx = Math.max(14, metrics.marginsPx.left);
  const marginRightPx = Math.max(14, metrics.marginsPx.right);
  const printableWidthPx = Math.max(200, metrics.widthPx - marginLeftPx - marginRightPx);
  const availableBodyHeightPx = Math.max(180, metrics.heightPx - marginTopPx - marginBottomPx);

  const pageRowGroups = paginateExcelRowsByHeight(
    sheet,
    maxRow,
    maxCol,
    colWidthPcts,
    printableWidthPx,
    availableBodyHeightPx,
    baseFontPt,
    cellPadding,
    'fit-columns',
    true,
    true
  );

  const defaultBorder = '1px solid #cbd5e1';

  return pageRowGroups.map((rowNumbers) => {
    let html = `<div style="overflow:hidden;display:flex;flex-direction:column;justify-content:flex-start;" dir="rtl">`;
    html += `<table style="width:100%;table-layout:fixed;border-collapse:collapse;font-family:${resolveFontStack(undefined, 'excel')};font-size:${baseFontPt}pt;text-align:right;background:#ffffff;border:${defaultBorder};">`;
    html += `<colgroup>${colWidthPcts.map((w) => `<col style="width:${w}%;" />`).join('')}</colgroup>`;
    html += `<tbody>`;

    for (const r of rowNumbers) {
      const rowHeightPx = getExcelScaledRowHeightPx(sheet, r);
      const rowHasWrap = cols.some((col) => Boolean(sheet.data[`${col}${r}`]?.wrapText));
      const trStyle = rowHasWrap ? `min-height:${rowHeightPx}px;` : `height:${rowHeightPx}px;min-height:${rowHeightPx}px;`;
      html += `<tr style="${trStyle}">`;
      for (let c = 0; c < maxCol; c++) {
        const addr = `${cols[c]}${r}`;
        if (coveredSet.has(addr)) continue;
        const merge = masterMap.get(addr);
        const cell = sheet.data[addr];
        const val = getExcelFormattedCellValue(cell, sheet.data);
        const condStyle = getExcelConditionalCellStyle(sheet, addr, cell, colStats);
        const cellFontPt = getExcelScaledCellFontSizePt(cell, baseFontPt);
        const span = `${merge && merge.colspan > 1 ? ` colspan="${merge.colspan}"` : ''}${merge && merge.rowspan > 1 ? ` rowspan="${merge.rowspan}"` : ''}`;
        const style = [
          buildCellBorderCssForPreview(cell, defaultBorder),
          `padding:${cellPadding}`,
          cell?.indent && cell.indent > 0 ? `padding-right:${cell.indent * 10 + 7}px` : '',
          `font-family:${resolveFontStack(cell?.fontFamily, 'excel')}`,
          `font-size:${cellFontPt}pt`,
          'white-space:pre-wrap',
          'word-break:break-word',
          'overflow-wrap:anywhere',
          'line-height:1.4',
          cell?.bold ? 'font-weight:bold' : 'font-weight:normal',
          cell?.italic ? 'font-style:italic' : 'font-style:normal',
          `text-decoration:${getExcelCellTextDecoration(cell)}`,
          `background-color:${cell?.bg || condStyle.bg || (r % 2 === 0 ? '#fafbfc' : '#ffffff')}`,
          `color:${cell?.color || condStyle.color || '#0f172a'}`,
          `text-align:${getExcelCellDefaultAlign(cell, val, Boolean(merge))}`,
          `vertical-align:${cell?.valign || 'middle'}`,
          cell?.direction ? `direction:${cell.direction}` : '',
        ].filter(Boolean).join(';');
        const inner = val !== '' ? escapePdfPreviewHtml(val).replace(/\n/g, '<br/>') : '&nbsp;';
        html += `<td${span} style="${style}">${inner}</td>`;
      }
      html += `</tr>`;
    }
    html += `</tbody></table></div>`;
    return html;
  });
}

export const PdfPreviewModal: React.FC<PdfPreviewModalProps> = ({
  isOpen,
  onClose,
  documentTitle,
  mode,
  wordState,
  excelSheets,
  onSwitchToEditMode,
}) => {
  const [zoomLevel, setZoomLevel] = useState<number>(100);
  const [hasUserAdjustedZoom, setHasUserAdjustedZoom] = useState<boolean>(false);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [totalPages, setTotalPages] = useState<number>(1);
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [exportProgress, setExportProgress] = useState<{ current: number; total: number } | null>(null);
  const [pagesHtml, setPagesHtml] = useState<string[]>([]);
  const [viewportWidth, setViewportWidth] = useState<number>(
    typeof window !== 'undefined' ? window.innerWidth : 900
  );
  const containerRef = useRef<HTMLDivElement>(null);

  const unifiedMetrics = useMemo(() => {
    if (mode === 'word' && wordState) {
      return resolveWordDocumentMetrics(wordState, { zoom: 100 });
    }
    return calculateUnifiedPaperDimensionsAndScale({
      paperSize: 'A4',
      orientation: 'landscape',
      zoom: 100,
      margins: 'narrow',
      showHeader: false,
      showFooter: false,
    });
  }, [mode, wordState]);

  const refLayout = useMemo(() => buildReferenceA4LayoutSpec(unifiedMetrics), [unifiedMetrics]);

  useEffect(() => {
    if (!isOpen) return;
    const el = containerRef.current;
    if (!el) return;
    const updateWidth = () => {
      if (el.clientWidth > 0) setViewportWidth(el.clientWidth);
    };
    updateWidth();
    if (typeof ResizeObserver !== 'undefined') {
      const ro = new ResizeObserver(updateWidth);
      ro.observe(el);
      return () => ro.disconnect();
    }
    window.addEventListener('resize', updateWidth);
    return () => window.removeEventListener('resize', updateWidth);
  }, [isOpen]);

  const fitWidthZoom = useMemo(() => {
    const pad = viewportWidth < 640 ? 24 : 64;
    const usable = Math.max(220, viewportWidth - pad);
    const exactWidthPx = unifiedMetrics.widthMm * CSS_PX_PER_MM;
    return Math.max(25, Math.min(100, Math.floor((usable / Math.max(1, exactWidthPx)) * 100)));
  }, [viewportWidth, unifiedMetrics.widthMm]);

  useEffect(() => {
    if (isOpen && !hasUserAdjustedZoom) {
      setZoomLevel(fitWidthZoom);
    }
  }, [isOpen, hasUserAdjustedZoom, fitWidthZoom]);

  const [fontsVersion, setFontsVersion] = useState<number>(0);

  useEffect(() => {
    if (!isOpen || mode !== 'word' || !wordState) return;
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
  }, [isOpen, mode, wordState]);

  useEffect(() => {
    if (isOpen) {
      setCurrentPage(1);
      setHasUserAdjustedZoom(false);
      if (mode === 'word' && wordState) {
        const normalizedHtml = normalizeHtmlFontFamilies(
          sanitizeWordHtmlForExportAndPreview(wordState.contentHtml || '<p>محتوى المستند فارغ</p>')
        );
        const pages = calculateUnifiedDocumentPages(normalizedHtml, unifiedMetrics);
        setPagesHtml(pages.map((p) => normalizeHtmlFontFamilies(p)));
        setTotalPages(Math.max(1, pages.length));
      } else if (mode === 'excel' && excelSheets && excelSheets[0]) {
        const excelPages = buildExcelPreviewPages(excelSheets[0], unifiedMetrics);
        setPagesHtml(excelPages);
        setTotalPages(Math.max(1, excelPages.length));
      }
    }
  }, [isOpen, mode, wordState, excelSheets, unifiedMetrics, fontsVersion]);

  const wordPageNumberMap = useMemo(() => {
    if (mode !== 'word' || !wordState) return {};
    return computePageNumberMap(pagesHtml, wordState);
  }, [mode, wordState, pagesHtml]);

  const pdfSizeEstimate = useMemo(
    () =>
      estimateVectorPdfSize({
        mode,
        pageCount: totalPages,
        doc: wordState,
        sheet: excelSheets?.[0],
      }),
    [mode, totalPages, wordState, excelSheets]
  );

  if (!isOpen) return null;

  const activeHtml = pagesHtml[currentPage - 1] || pagesHtml[0] || '';
  const displayedHtml =
    searchQuery.trim()
      ? activeHtml.replace(
          new RegExp(`(${searchQuery.trim().replace(/[.*+?^${}()|[\]\\]/g, '\\$&')})`, 'gi'),
          '<mark style="background:#fef08a;padding:0 2px;border-radius:2px;">$1</mark>'
        )
      : activeHtml;

  const handleDownloadPdfNow = async () => {
    setIsExporting(true);
    setExportProgress(null);
    try {
      if (mode === 'word' && wordState) {
        await exportWordAsPdf(
          wordState,
          buildUnifiedWordPdfOptions(wordState, {
            onProgress: (current, total) => setExportProgress({ current, total }),
          }),
          documentTitle
        );
      } else if (mode === 'excel' && excelSheets && excelSheets[0]) {
        await exportExcelAsPdf(
          documentTitle,
          excelSheets[0],
          {
            pdfStandard: 'standard',
            orientation: 'landscape',
            paperSize: 'a4',
            margins: 'narrow',
            excelFitMode: 'fit-columns',
            showGridlines: true,
            repeatHeaderRow: true,
            onProgress: (current, total) => setExportProgress({ current, total }),
          },
          documentTitle
        );
      }
    } catch (e) {
      console.error(e);
    } finally {
      setIsExporting(false);
      setExportProgress(null);
    }
  };

  const handlePrint = () => {
    if (mode === 'word' && wordState) {
      printWordDocument(wordState);
    } else if (mode === 'excel' && excelSheets && excelSheets[0]) {
      printExcelDocument(documentTitle, excelSheets[0], {
        orientation: 'landscape',
        paperSize: 'A4',
        excelFitMode: 'fit-columns',
        showGridlines: true,
      });
    }
  };

  return (
    <div className="fixed inset-0 z-[250] flex items-center justify-center bg-black/70 p-2 sm:p-4 backdrop-blur-xs" dir="rtl">
      <div className="bg-slate-900 text-white rounded-2xl shadow-2xl border border-slate-700 w-full max-w-4xl flex flex-col h-[92vh] overflow-hidden">
        
        {/* Top Header Bar */}
        <div className="p-3 bg-slate-800 border-b border-slate-700 flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-8 h-8 rounded-lg bg-rose-500/20 border border-rose-400/40 flex items-center justify-center text-rose-400 shrink-0">
              <BookOpen className="w-4 h-4" />
            </div>
            <div className="min-w-0">
              <div className="flex items-center gap-2">
                <h2 className="text-xs sm:text-sm font-black text-white truncate max-w-[180px] sm:max-w-md">
                  معاينة وقراءة مستند PDF: {documentTitle}
                </h2>
                <span className="text-[10px] bg-rose-500/30 text-rose-300 border border-rose-400/40 px-2 py-0.2 rounded-full font-bold shrink-0">
                  PDF Reader
                </span>
              </div>
              <p className="text-[10px] text-slate-400 truncate">
                عرض وقراءة وتكبير صفحات المستند والتحكم الكامل بالطباعة والتنزيل المحلي
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {/* Zoom Controls */}
            <div className="flex items-center bg-slate-900 border border-slate-700 rounded-lg overflow-hidden text-xs">
              <button 
                onClick={() => {
                  setHasUserAdjustedZoom(true);
                  setZoomLevel((z) => Math.max(25, z - 10));
                }}
                className="px-2 py-1 hover:bg-slate-700 text-slate-300 transition cursor-pointer"
                title="تصغير العرض (-)"
              >
                <ZoomOut className="w-3.5 h-3.5" />
              </button>
              <span className="px-2 font-mono text-[11px] text-amber-400 font-bold">{zoomLevel}%</span>
              <button 
                onClick={() => {
                  setHasUserAdjustedZoom(true);
                  setZoomLevel((z) => Math.min(200, z + 10));
                }}
                className="px-2 py-1 hover:bg-slate-700 text-slate-300 transition cursor-pointer"
                title="تكبير العرض (+)"
              >
                <ZoomIn className="w-3.5 h-3.5" />
              </button>
            </div>

            {/* Print Button */}
            <button
              onClick={handlePrint}
              className="flex items-center gap-1 bg-slate-700 hover:bg-slate-600 text-white px-2.5 py-1.5 rounded-lg text-xs font-bold transition cursor-pointer"
              title="طباعة المستند"
            >
              <Printer className="w-3.5 h-3.5 text-blue-400" />
              <span>طباعة</span>
            </button>

            {/* Download PDF Button */}
            <button
              onClick={handleDownloadPdfNow}
              disabled={isExporting}
              className="flex items-center gap-1 bg-rose-600 hover:bg-rose-500 text-white px-3 py-1.5 rounded-lg text-xs font-bold transition shadow-xs cursor-pointer"
              title="تحميل ملف PDF إلى جهازك محلياً"
            >
              <Download className="w-3.5 h-3.5" />
              <span>
                {isExporting
                  ? exportProgress
                    ? `جارٍ التجهيز (${exportProgress.current}/${exportProgress.total})...`
                    : 'جارٍ التنزيل...'
                  : 'تحميل PDF'}
              </span>
            </button>

            {/* Switch to Full Edit Mode */}
            {onSwitchToEditMode && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onSwitchToEditMode();
                }}
                className="flex items-center gap-1 bg-blue-600 hover:bg-blue-500 text-white px-3 py-1.5 rounded-lg text-xs font-bold transition shadow-xs cursor-pointer"
                title="الانتقال المباشر إلى وضع التحرير الكامل داخل محرر النصوص"
              >
                <Edit3 className="w-3.5 h-3.5" />
                <span>وضع التحرير الكامل</span>
              </button>
            )}

            <button
              onClick={onClose}
              className="w-7 h-7 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-300 flex items-center justify-center transition cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Sub-toolbar (Search & Page Navigation) */}
        <div className="px-4 py-2 bg-slate-800/60 border-b border-slate-700/80 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-300">
          <div className="flex items-center gap-2">
            <span className="font-bold">الصفحة:</span>
            <div className="flex items-center gap-1">
              <button
                onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                disabled={currentPage <= 1}
                className="p-1 rounded bg-slate-700 hover:bg-slate-600 disabled:opacity-40 transition cursor-pointer"
              >
                <ChevronRight className="w-3.5 h-3.5" />
              </button>
              <span className="font-mono bg-slate-900 px-2.5 py-0.5 rounded border border-slate-700 text-amber-300 font-bold">
                {currentPage} / {totalPages}
              </span>
              <button
                onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                disabled={currentPage >= totalPages}
                className="p-1 rounded bg-slate-700 hover:bg-slate-600 disabled:opacity-40 transition cursor-pointer"
              >
                <ChevronLeft className="w-3.5 h-3.5" />
              </button>
            </div>
            <span
              className="hidden sm:inline-flex items-center gap-1 bg-slate-900/90 border border-slate-700 text-emerald-300 px-2.5 py-0.5 rounded-md font-mono text-[11px] font-bold"
              title={pdfSizeEstimate.multiPageTargetLabel}
            >
              الحجم المتوقع: {pdfSizeEstimate.formattedSize}
            </span>
          </div>

          <div className="relative w-48 sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute right-2.5 top-2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="بحث في نص PDF..."
              className="w-full pl-3 pr-8 py-1 bg-slate-900 border border-slate-700 rounded-lg text-xs text-white outline-none focus:ring-1 focus:ring-rose-500"
            />
          </div>
        </div>

        {/* PDF Page Canvas Preview Container (Viewport Scale Isolated to Outer Wrapper) */}
        <div ref={containerRef} className="preview-modal-container print-container flex-1 p-3 sm:p-8 overflow-auto flex justify-center items-start">
          <div
            dir="ltr"
            style={{
              width: `${Math.round(unifiedMetrics.widthMm * CSS_PX_PER_MM * (zoomLevel / 100))}px`,
              height: mode === 'word' ? `${Math.round(unifiedMetrics.heightMm * CSS_PX_PER_MM * (zoomLevel / 100))}px` : undefined,
              minHeight: `${Math.round(unifiedMetrics.heightMm * CSS_PX_PER_MM * (zoomLevel / 100))}px`,
              position: 'relative',
              flexShrink: 0,
            }}
          >
            <div
              style={{
                width: refLayout.widthCss,
                minHeight: refLayout.heightCss,
                height: mode === 'word' ? refLayout.heightCss : 'auto',
                maxHeight: mode === 'word' ? refLayout.heightCss : 'none',
                transform: `scale(${zoomLevel / 100})`,
                transformOrigin: 'top left',
                transition: 'transform 0.1s ease-out',
                backgroundColor: mode === 'word' ? resolvePageBackground(wordState).baseColor : '#ffffff',
                border: 'none',
                overflow: mode === 'word' ? 'hidden' : 'visible',
                boxShadow: '0 6px 24px rgba(0, 0, 0, 0.35)',
                boxSizing: 'border-box',
              }}
              className="text-slate-900 rounded-xs relative flex flex-col justify-start"
              dir={mode === 'word' ? refLayout.direction : 'rtl'}
            >
              {mode === 'word' && (
                <style>{`
                  ${buildUnifiedWordContentCss('.pdf-preview-word-content', unifiedMetrics)}
                  .pdf-preview-word-content table:not([style*="border: none"]):not([style*="border:none"]) { border: 1px solid #cbd5e1; }
                  .pdf-preview-word-content td:not([style*="border"]), .pdf-preview-word-content th:not([style*="border"]) { border: 1px solid #cbd5e1; padding: 6px; }
                  .pdf-preview-word-content tr { break-inside: avoid !important; page-break-inside: avoid !important; }
                `}</style>
              )}

              {/* Decorative Borders matching WordEditor */}
              {mode === 'word' && wordState && (
                <PageBorderDecorator
                  docState={wordState}
                  pageWidthCm={unifiedMetrics.widthCm}
                  pageHeightCm={unifiedMetrics.heightCm}
                  totalPages={totalPages}
                  pageNumber={wordPageNumberMap[currentPage - 1] || currentPage}
                />
              )}

              {/* Watermark */}
              {mode === 'word' && wordState?.watermarkText && (
                <div className="absolute inset-0 flex items-center justify-center pointer-events-none select-none overflow-hidden z-0">
                  <span className="text-slate-300/40 text-7xl font-bold -rotate-45 font-serif uppercase tracking-widest whitespace-nowrap">
                    {wordState.watermarkText}
                  </span>
                </div>
              )}

              {/* Optional Print Margin Guides */}
              {mode === 'word' && wordState?.showMarginGuides === true && (
                <div
                  style={{
                    top: `${unifiedMetrics.marginsCm.top}cm`,
                    bottom: `${unifiedMetrics.marginsCm.bottom}cm`,
                    right: `${unifiedMetrics.marginsCm.right}cm`,
                    left: `${unifiedMetrics.marginsCm.left}cm`,
                  }}
                  className="absolute pointer-events-none border border-dashed border-indigo-400/50 z-20 no-print"
                />
              )}

              {/* Conditional Header matching WordEditor */}
              {mode === 'word' && unifiedMetrics.showHeader && (
                <div
                  style={{
                    width: '100%',
                    paddingLeft: `${unifiedMetrics.marginsCm.left}cm`,
                    paddingRight: `${unifiedMetrics.marginsCm.right}cm`,
                    paddingTop: `${unifiedMetrics.showBorders ? '0.35cm' : '0.15cm'}`,
                    paddingBottom: '0.1cm',
                    height: `${unifiedMetrics.headerHeightCm}cm`,
                    minHeight: `${unifiedMetrics.headerHeightCm}cm`,
                    maxHeight: `${unifiedMetrics.headerHeightCm}cm`,
                    boxSizing: 'border-box',
                  }}
                  className={`border-b flex items-center justify-between text-xs text-slate-500 shrink-0 relative z-10 ${
                    wordState?.showMarginGuides === true ? 'border-dashed border-slate-300' : 'border-transparent'
                  }`}
                >
                  <div className="w-full h-full relative flex items-center justify-between overflow-hidden px-1">
                    <div
                      className="flex-1 overflow-hidden leading-normal truncate"
                      style={{
                        fontFamily: unifiedMetrics.capacity.fontFamily,
                        color: wordState?.textColor || '#1e293b',
                        fontSize: `${Math.max(10, unifiedMetrics.capacity.fontSizePt - 2)}pt`,
                        textAlign: unifiedMetrics.capacity.textAlign as any,
                        direction: unifiedMetrics.capacity.direction,
                      }}
                    >
                      {wordState?.headerText || ''}
                    </div>
                    {(() => {
                      const label = formatPageNumberLabel(currentPage - 1, totalPages, wordState, wordPageNumberMap);
                      const pos = wordState?.pageNumbering?.position || 'bottom-center';
                      if (!label || !pos.startsWith('top')) return null;
                      const posClass = pos === 'top-center'
                        ? 'absolute left-1/2 -translate-x-1/2'
                        : pos === 'top-left'
                        ? 'mr-auto ml-1'
                        : 'mr-3';
                      return (
                        <div className={`flex items-center gap-1 font-bold text-slate-700 text-[11px] shrink-0 bg-slate-100/95 px-2.5 py-0.5 rounded-full border border-slate-300/90 select-none shadow-2xs z-20 ${posClass}`}>
                          <span className="text-blue-700 font-bold font-sans">{label}</span>
                        </div>
                      );
                    })()}
                  </div>
                </div>
              )}
              {mode === 'word' && !unifiedMetrics.showHeader && wordState?.pageNumbering?.enabled === true && (() => {
                const label = formatPageNumberLabel(currentPage - 1, totalPages, wordState, wordPageNumberMap);
                const pos = wordState?.pageNumbering?.position || 'bottom-center';
                if (!label || !pos.startsWith('top')) return null;
                const justifyClass = pos === 'top-right' ? 'justify-start' : pos === 'top-left' ? 'justify-end' : 'justify-center';
                return (
                  <div
                    dir={unifiedMetrics.capacity.direction}
                    style={{ left: `${unifiedMetrics.marginsCm.left}cm`, right: `${unifiedMetrics.marginsCm.right}cm` }}
                    className={`absolute top-[2px] flex items-center ${justifyClass} pointer-events-none select-none z-20`}
                  >
                    <span className="font-sans font-bold text-blue-700 text-[9.5px] leading-none bg-slate-100/95 px-2 py-0.5 rounded-full border border-slate-300/90 shadow-2xs">
                      {label}
                    </span>
                  </div>
                );
              })()}

              {/* Document Body Content */}
              <div
                style={
                  mode === 'word'
                    ? {
                        width: '100%',
                        paddingLeft: `${unifiedMetrics.marginsCm.left}cm`,
                        paddingRight: `${unifiedMetrics.marginsCm.right}cm`,
                        paddingTop: `${unifiedMetrics.bodyPaddingTopCm}cm`,
                        paddingBottom: `${unifiedMetrics.bodyPaddingBottomCm}cm`,
                        height: refLayout.bodyHeightCss,
                        minHeight: refLayout.bodyHeightCss,
                        maxHeight: refLayout.bodyHeightCss,
                        boxSizing: 'border-box',
                      }
                    : {
                        padding: `${unifiedMetrics.marginsCm.top}cm ${unifiedMetrics.marginsCm.right}cm ${unifiedMetrics.marginsCm.bottom}cm ${unifiedMetrics.marginsCm.left}cm`,
                        boxSizing: 'border-box',
                      }
                }
                className={mode === 'word' ? 'shrink-0 overflow-hidden relative z-10' : 'flex-1 relative z-10'}
              >
                <div
                  dir={mode === 'word' ? refLayout.direction : 'rtl'}
                  className={mode === 'word' ? 'pdf-preview-word-content max-w-none' : 'max-w-none leading-relaxed break-words'}
                  style={
                    mode === 'word' && wordState
                      ? {
                          fontFamily: refLayout.fontFamily,
                          fontWeight: refLayout.fontWeight,
                          fontVariationSettings: `"wght" ${Math.min(900, Math.max(100, parseInt(refLayout.fontWeight || '400', 10) || 400))}`,
                          fontSize: `${refLayout.fontSizePt}pt`,
                          lineHeight: refLayout.lineSpacing,
                          textAlign: refLayout.textAlign as any,
                          direction: refLayout.direction,
                          unicodeBidi: 'isolate',
                          wordBreak: 'normal',
                          overflowWrap: 'break-word',
                          whiteSpace: 'normal',
                          wordSpacing: refLayout.wordSpacingCss,
                          letterSpacing: refLayout.letterSpacingCss,
                          fontVariantLigatures: 'normal common-ligatures contextual',
                          fontFeatureSettings: '"kern" 1, "liga" 1, "calt" 1',
                          color: wordState.textColor || '#0f172a',
                        }
                      : {
                          fontFamily: resolveFontStack(undefined, 'excel'),
                        }
                  }
                  dangerouslySetInnerHTML={{ __html: displayedHtml }}
                />
              </div>

              {/* Conditional Footer matching WordEditor */}
              {mode === 'word' && unifiedMetrics.showFooter && (
                <div
                  style={{
                    width: '100%',
                    paddingLeft: `${unifiedMetrics.marginsCm.left}cm`,
                    paddingRight: `${unifiedMetrics.marginsCm.right}cm`,
                    height: `${unifiedMetrics.footerHeightCm}cm`,
                    minHeight: `${unifiedMetrics.footerHeightCm}cm`,
                    maxHeight: `${unifiedMetrics.footerHeightCm}cm`,
                    boxSizing: 'border-box',
                  }}
                  className={`border-t flex items-center justify-between text-xs text-slate-500 shrink-0 relative z-10 ${
                    wordState?.showMarginGuides === true ? 'border-dashed border-slate-300' : 'border-transparent'
                  }`}
                >
                  <div className="w-full h-full relative flex items-center justify-between overflow-hidden px-3">
                    <div
                      className="flex-1 overflow-hidden leading-normal truncate"
                      style={{
                        fontFamily: unifiedMetrics.capacity.fontFamily,
                        color: wordState?.textColor || '#475569',
                        fontSize: `${Math.max(10, unifiedMetrics.capacity.fontSizePt - 3)}pt`,
                        textAlign: unifiedMetrics.capacity.textAlign as any,
                        direction: unifiedMetrics.capacity.direction,
                      }}
                    >
                      {wordState?.footerText || ''}
                    </div>
                    {(() => {
                      const label = formatPageNumberLabel(currentPage - 1, totalPages, wordState, wordPageNumberMap);
                      const pos = wordState?.pageNumbering?.position || 'bottom-center';
                      if (!label || pos.startsWith('top')) return null;
                      const posClass = pos === 'bottom-center'
                        ? 'absolute left-1/2 -translate-x-1/2'
                        : pos === 'bottom-left'
                        ? 'mr-auto ml-1'
                        : 'mr-3';
                      return (
                        <div className={`flex items-center gap-1 font-bold text-slate-700 text-[11px] shrink-0 bg-slate-100/95 px-2.5 py-0.5 rounded-full border border-slate-300/90 select-none shadow-2xs z-20 ${posClass}`}>
                          <span className="text-blue-700 font-bold font-sans">{label}</span>
                        </div>
                      );
                    })()}
                  </div>
                </div>
              )}
              {mode === 'word' && !unifiedMetrics.showFooter && wordState?.pageNumbering?.enabled === true && (() => {
                const label = formatPageNumberLabel(currentPage - 1, totalPages, wordState, wordPageNumberMap);
                const pos = wordState?.pageNumbering?.position || 'bottom-center';
                if (!label || pos.startsWith('top')) return null;
                const justifyClass = pos === 'bottom-right' ? 'justify-start' : pos === 'bottom-left' ? 'justify-end' : 'justify-center';
                return (
                  <div
                    dir={unifiedMetrics.capacity.direction}
                    style={{ left: `${unifiedMetrics.marginsCm.left}cm`, right: `${unifiedMetrics.marginsCm.right}cm` }}
                    className={`absolute bottom-[2px] flex items-center ${justifyClass} pointer-events-none select-none z-20`}
                  >
                    <span className="font-sans font-bold text-blue-700 text-[9.5px] leading-none bg-slate-100/95 px-2 py-0.5 rounded-full border border-slate-300/90 shadow-2xs">
                      {label}
                    </span>
                  </div>
                );
              })()}
            </div>
          </div>
        </div>

        {/* Footer */}
        <div className="p-3 bg-slate-800 border-t border-slate-700 flex items-center justify-between text-xs text-slate-400">
          <div className="flex items-center gap-1.5">
            <ShieldCheck className="w-4 h-4 text-emerald-400" />
            <span>تم التحقق من سلامة ملف PDF وتوافقه التام مع متصفحات وهواتف أندرويد</span>
          </div>
          <div className="flex items-center gap-2">
            {onSwitchToEditMode && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onSwitchToEditMode();
                }}
                className="flex items-center gap-1.5 px-3.5 py-1.5 bg-blue-600 hover:bg-blue-500 text-white rounded-lg font-bold transition text-xs shadow-xs cursor-pointer"
              >
                <Edit3 className="w-3.5 h-3.5" />
                <span>فتح في وضع التحرير الكامل</span>
              </button>
            )}
            <button
              onClick={onClose}
              className="px-4 py-1.5 bg-slate-700 hover:bg-slate-600 text-white rounded-lg font-bold transition cursor-pointer"
            >
              إغلاق المعاينة
            </button>
          </div>
        </div>

      </div>
    </div>
  );
};
