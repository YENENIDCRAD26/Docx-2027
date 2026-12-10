/**
 * Unified Paper Dimensions, Scaling & Pagination System
 * النظام الموحد لقياسات الورق ونسبة العرض والتجزئة الرياضية للصفحات
 * 
 * Ensures 100% mathematical consistency across:
 * 1. WordEditor (Canvas, Rulers, Boundaries, Page Count)
 * 2. PrintPreviewModal (Preview Sheets, Margins, Total Pages)
 * 3. PdfExportModal / PdfPreviewModal (Paper Choice, Scale, Page Count Feedback)
 * 4. exportWordAsPdf / generateWordPdfBlob (jsPDF & SVG/canvas page slicing)
 */

import type { WordDocumentState, PdfExportOptions } from '../types';
import {
  extractFontNamesFromHtml,
  getHandwritingTypographyProfile,
  HANDWRITING_FONT_CSS_SELECTORS,
  normalizeHtmlFontFamilies,
  resolveFontStack,
} from './excelCalculations';
import { isFlowWrapperClass, isProtectedBlockContainer } from './wordHtmlNormalizer';

export type SupportedPaperKey = 'A4' | 'Letter' | 'A5' | 'A3' | 'Legal' | 'Executive' | 'B4' | 'B5' | 'A6' | 'A2' | 'A1';

export interface PaperSizeDefinition {
  id: SupportedPaperKey;
  nameAr: string;
  descAr: string;
  widthMm: number;
  heightMm: number;
  isPrimary?: boolean;
}

/**
 * Standard physical paper specifications in millimeters
 * A4, Letter, and A5 are the primary standard sizes
 */
export const UNIFIED_PAPER_SIZES: Record<SupportedPaperKey, PaperSizeDefinition> = {
  A4: {
    id: 'A4',
    nameAr: 'A4 (قياسي دولي)',
    descAr: '210 × 297 مم',
    widthMm: 210,
    heightMm: 297,
    isPrimary: true,
  },
  Letter: {
    id: 'Letter',
    nameAr: 'Letter (رسالة قياسي)',
    descAr: '215.9 × 279.4 مم',
    widthMm: 215.9,
    heightMm: 279.4,
    isPrimary: true,
  },
  A5: {
    id: 'A5',
    nameAr: 'A5 (دفاتر ومفكرات)',
    descAr: '148 × 210 مم',
    widthMm: 148,
    heightMm: 210,
    isPrimary: true,
  },
  A3: {
    id: 'A3',
    nameAr: 'A3 (كبير للمخططات)',
    descAr: '297 × 420 مم',
    widthMm: 297,
    heightMm: 420,
  },
  Legal: {
    id: 'Legal',
    nameAr: 'Legal (قانوني طويل)',
    descAr: '215.9 × 355.6 مم',
    widthMm: 215.9,
    heightMm: 355.6,
  },
  Executive: {
    id: 'Executive',
    nameAr: 'Executive (تنفيذي)',
    descAr: '184.15 × 266.7 مم',
    widthMm: 184.15,
    heightMm: 266.7,
  },
  B4: {
    id: 'B4',
    nameAr: 'B4 (مجلات وتقارير)',
    descAr: '250 × 353 مم',
    widthMm: 250,
    heightMm: 353,
  },
  B5: {
    id: 'B5',
    nameAr: 'B5 (كتيبات قياسية)',
    descAr: '176 × 250 مم',
    widthMm: 176,
    heightMm: 250,
  },
  A6: {
    id: 'A6',
    nameAr: 'A6 (بطاقات وملاحظات)',
    descAr: '105 × 148 مم',
    widthMm: 105,
    heightMm: 148,
  },
  A2: {
    id: 'A2',
    nameAr: 'A2 (لوحات ومخططات كبرى)',
    descAr: '420 × 594 مم',
    widthMm: 420,
    heightMm: 594,
  },
  A1: {
    id: 'A1',
    nameAr: 'A1 (لوحات هندسية ضخمة)',
    descAr: '594 × 841 مم',
    widthMm: 594,
    heightMm: 841,
  },
};

/**
 * Normalizes any string paper identifier (e.g. 'a4', 'LETTER', 'a5') to a canonical SupportedPaperKey
 */
export function normalizePaperSize(raw?: string): SupportedPaperKey {
  if (!raw) return 'A4';
  const clean = raw.trim().toLowerCase();
  if (clean === 'a1') return 'A1';
  if (clean === 'a2') return 'A2';
  if (clean === 'a3') return 'A3';
  if (clean === 'a4') return 'A4';
  if (clean === 'a5') return 'A5';
  if (clean === 'a6') return 'A6';
  if (clean === 'letter') return 'Letter';
  if (clean === 'legal') return 'Legal';
  if (clean === 'executive') return 'Executive';
  if (clean === 'b4') return 'B4';
  if (clean === 'b5') return 'B5';
  
  for (const key of Object.keys(UNIFIED_PAPER_SIZES) as SupportedPaperKey[]) {
    if (key.toLowerCase() === clean) return key;
  }
  return 'A4';
}

export interface UnifiedMargins {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

/**
 * Standard CSS/physical conversions
 * Standard CSS resolution: 96 DPI (96 pixels per inch)
 * 1 inch = 25.4 mm = 2.54 cm = 72 pt (PDF points)
 */
export const CSS_PX_PER_MM = 96 / 25.4; // ~3.779527559 px/mm
export const CSS_PX_PER_CM = 96 / 2.54; // ~37.79527559 px/cm
export const PT_PER_MM = 72 / 25.4;     // ~2.834645669 pt/mm
export const PT_TO_PX = 96 / 72;        // ~1.333333333 px/pt

/**
 * Computes standard margins in centimeters
 */
export function getUnifiedMarginsCm(
  marginsPreset?: string,
  customMargins?: Partial<UnifiedMargins>
): UnifiedMargins {
  if (marginsPreset === 'custom' && customMargins) {
    return {
      top: Math.max(0.0, Number(customMargins.top) ?? 0.2),
      bottom: Math.max(0.0, Number(customMargins.bottom) ?? 0.2),
      left: Math.max(0.0, Number(customMargins.left) ?? 0.2),
      right: Math.max(0.0, Number(customMargins.right) ?? 0.2),
    };
  }
  if (marginsPreset && (marginsPreset.includes('cm') || !isNaN(Number(marginsPreset)))) {
    const val = Math.max(0.0, parseFloat(marginsPreset) || 0.2);
    return { top: val, bottom: val, left: val, right: val };
  }
  switch (marginsPreset) {
    case 'fine_00':
    case '0.0cm':
      return { top: 0.0, bottom: 0.0, left: 0.0, right: 0.0 };
    case 'fine_01':
    case '0.1cm':
      return { top: 0.1, bottom: 0.1, left: 0.1, right: 0.1 };
    case 'fine_02':
    case '0.2cm':
      return { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 };
    case 'fine_03':
    case '0.3cm':
      return { top: 0.3, bottom: 0.3, left: 0.3, right: 0.3 };
    case 'fine_04':
    case '0.4cm':
      return { top: 0.4, bottom: 0.4, left: 0.4, right: 0.4 };
    case 'minimum':
    case 'ultra-narrow':
    case '0.5cm':
      return { top: 0.5, bottom: 0.5, left: 0.5, right: 0.5 };
    case 'narrow':
    case '1.27cm':
      return { top: 1.27, bottom: 1.27, left: 1.27, right: 1.27 };
    case 'moderate':
      return { top: 2.54, bottom: 2.54, left: 1.9, right: 1.9 };
    case 'wide':
      return { top: 2.54, bottom: 2.54, left: 3.81, right: 3.81 };
    case 'normal':
      return { top: 2.54, bottom: 2.54, left: 2.54, right: 2.54 };
    default:
      return { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 };
  }
}

export interface UnifiedDimensionParams {
  paperSize?: string;
  orientation?: 'portrait' | 'landscape';
  zoom?: number; // Zoom percentage e.g. 100 for 100%
  margins?: string;
  customMargins?: Partial<UnifiedMargins>;
  marginTopBottom?: string | number;
  marginLeftRight?: string | number;
  showHeader?: boolean;
  showFooter?: boolean;
  showBorders?: boolean;
  headerHeightCm?: number;
  footerHeightCm?: number;
  fontSize?: number; // In points (default: 14)
  lineSpacing?: number; // Multiplier
  linesPerPage?: number; // Target lines per page (default: 44 lines, adjustable)
  fontFamily?: string;
  wordSpacing?: number;
  paragraphSpacingBefore?: number;
  paragraphSpacingAfter?: number;
  firstLineIndent?: number;
  textAlign?: string;
  direction?: 'rtl' | 'ltr';
  containerWidth?: number; // Optional viewport/container width in pixels
  containerHeight?: number;
}

export interface UnifiedPaperMetrics {
  paperSize: SupportedPaperKey;
  paperDef: PaperSizeDefinition;
  orientation: 'portrait' | 'landscape';
  isLandscape: boolean;

  // Millimeters
  widthMm: number;
  heightMm: number;

  // Centimeters (for Word CSS cm values & rulers)
  widthCm: number;
  heightCm: number;

  // Pixels (CSS at 96 DPI)
  widthPx: number;
  heightPx: number;

  // Points (PDF pt at 72 DPI)
  widthPt: number;
  heightPt: number;

  // Scale factor (1.0 = 100%)
  scale: number;
  zoom: number;
  fitWidthScale?: number;

  // Margins in cm and px
  marginsCm: UnifiedMargins;
  marginsPx: UnifiedMargins;

  // Header, Footer & Border visibility + exact body padding matching WordEditor
  showHeader: boolean;
  showFooter: boolean;
  showBorders: boolean;
  headerHeightCm: number;
  footerHeightCm: number;
  headerHeightPx: number;
  footerHeightPx: number;
  bodyPaddingTopCm: number;
  bodyPaddingBottomCm: number;
  bodyPaddingTopPx: number;
  bodyPaddingBottomPx: number;

  // Printable Content Area
  printableWidthCm: number;
  printableHeightCm: number;
  printableWidthPx: number;
  printableHeightPx: number;

  // Mathematical capacity estimation & synchronized typography
  capacity: {
    linesPerPage: number;
    wordsPerLine: number;
    wordsPerPage: number;
    lineHeightPx: number;
    fontSizePt: number;
    fontSizePx: number;
    lineSpacing: number;
    fontFamily: string;
    wordSpacingPt: number;
    paragraphSpacingBeforePt: number;
    paragraphSpacingAfterPt: number;
    firstLineIndentCss: string;
    textAlign: string;
    direction: 'rtl' | 'ltr';
  };
}

/**
 * Unified mathematical calculation function for scale, dimensions, and capacity
 * Used across WordEditor, PrintPreviewModal, and PdfExportModal
 */
export function calculateUnifiedPaperDimensionsAndScale(
  params: UnifiedDimensionParams
): UnifiedPaperMetrics {
  const normalizedKey = normalizePaperSize(params.paperSize);
  const paperDef = UNIFIED_PAPER_SIZES[normalizedKey] || UNIFIED_PAPER_SIZES.A4;
  const orientation = params.orientation === 'landscape' ? 'landscape' : 'portrait';
  const isLandscape = orientation === 'landscape';

  // Physical mm dimensions (swap width & height if landscape)
  const widthMm = isLandscape ? paperDef.heightMm : paperDef.widthMm;
  const heightMm = isLandscape ? paperDef.widthMm : paperDef.heightMm;

  // Centimeter dimensions
  const widthCm = Math.round((widthMm / 10) * 100) / 100;
  const heightCm = Math.round((heightMm / 10) * 100) / 100;

  // 96 DPI CSS Pixels
  const widthPx = Math.round(widthMm * CSS_PX_PER_MM);
  const heightPx = Math.round(heightMm * CSS_PX_PER_MM);

  // 72 DPI PDF Points
  const widthPt = Math.round(widthMm * PT_PER_MM * 100) / 100;
  const heightPt = Math.round(heightMm * PT_PER_MM * 100) / 100;

  // Zoom and scale
  const zoom = typeof params.zoom === 'number' && params.zoom > 0 ? params.zoom : 100;
  const scale = zoom / 100;

  let fitWidthScale: number | undefined;
  if (params.containerWidth && params.containerWidth > 100) {
    const availableW = params.containerWidth - 64; // subtract padding
    fitWidthScale = Math.min(1.5, Math.max(0.2, Math.round((availableW / widthPx) * 100) / 100));
  }

  // Margins (supports marginTopBottom / marginLeftRight overrides identically to WordEditor)
  const mtb = params.marginTopBottom !== undefined && params.marginTopBottom !== ''
    ? parseFloat(String(params.marginTopBottom))
    : undefined;
  const mlr = params.marginLeftRight !== undefined && params.marginLeftRight !== ''
    ? parseFloat(String(params.marginLeftRight))
    : undefined;
  const hasMtb = mtb !== undefined && !Number.isNaN(mtb);
  const hasMlr = mlr !== undefined && !Number.isNaN(mlr);

  const effectiveMarginsPreset = (hasMtb || hasMlr) ? 'custom' : params.margins;
  const effectiveCustomMargins = (hasMtb || hasMlr)
    ? {
        top: hasMtb ? mtb! : (params.customMargins?.top ?? 1.8),
        bottom: hasMtb ? mtb! : (params.customMargins?.bottom ?? 1.8),
        left: hasMlr ? mlr! : (params.customMargins?.left ?? 1.8),
        right: hasMlr ? mlr! : (params.customMargins?.right ?? 1.8),
      }
    : params.customMargins;

  const marginsCm = getUnifiedMarginsCm(effectiveMarginsPreset, effectiveCustomMargins);
  const marginsPx = {
    top: Math.round(marginsCm.top * CSS_PX_PER_CM),
    bottom: Math.round(marginsCm.bottom * CSS_PX_PER_CM),
    left: Math.round(marginsCm.left * CSS_PX_PER_CM),
    right: Math.round(marginsCm.right * CSS_PX_PER_CM),
  };

  // Header, Footer and Decorative Border cushions matching WordEditor 1:1
  const showHeader = params.showHeader !== false;
  const showFooter = params.showFooter !== false;
  const showBorders = Boolean(params.showBorders);

  const headerHeightCm = showHeader
    ? (typeof params.headerHeightCm === 'number' ? Math.max(0.85, params.headerHeightCm) : Math.max(0.9, Math.min(1.5, marginsCm.top * 0.55)))
    : 0;
  const footerHeightCm = showFooter
    ? (typeof params.footerHeightCm === 'number' ? Math.max(0.75, params.footerHeightCm) : Math.max(0.8, Math.min(1.3, marginsCm.bottom * 0.45)))
    : 0;

  const headerHeightPx = Math.round(headerHeightCm * CSS_PX_PER_CM);
  const footerHeightPx = Math.round(footerHeightCm * CSS_PX_PER_CM);

  const bodyPaddingTopCm = showHeader
    ? Math.max(0.15, marginsCm.top - headerHeightCm)
    : (showBorders ? Math.max(marginsCm.top, 0.75) : marginsCm.top);
  const bodyPaddingBottomCm = showFooter
    ? Math.max(0.15, marginsCm.bottom - footerHeightCm)
    : (showBorders ? Math.max(marginsCm.bottom, 0.75) : marginsCm.bottom);

  const bodyPaddingTopPx = Math.round(bodyPaddingTopCm * CSS_PX_PER_CM);
  const bodyPaddingBottomPx = Math.round(bodyPaddingBottomCm * CSS_PX_PER_CM);

  const totalTopReservedCm = headerHeightCm + bodyPaddingTopCm;
  const totalBottomReservedCm = footerHeightCm + bodyPaddingBottomCm;
  const totalTopReservedPx = headerHeightPx + bodyPaddingTopPx;
  const totalBottomReservedPx = footerHeightPx + bodyPaddingBottomPx;

  const exactPrintableWidthCm = Math.max(2, widthCm - marginsCm.left - marginsCm.right);
  const exactPrintableHeightCm = Math.max(3, heightCm - totalTopReservedCm - totalBottomReservedCm);
  const printableWidthCm = Math.max(2, Math.round(exactPrintableWidthCm * 1000) / 1000);
  const printableHeightCm = Math.max(3, Math.round(exactPrintableHeightCm * 1000) / 1000);

  const printableWidthPx = Math.max(100, exactPrintableWidthCm * CSS_PX_PER_CM);
  const printableHeightPx = Math.max(150, Math.min(heightPx - totalTopReservedPx - totalBottomReservedPx, exactPrintableHeightCm * CSS_PX_PER_CM));

  // Capacity calculations & typography matching WordEditor 1:1 (respects lineSpacing directly so full A4 height is usable)
  const ptSize = params.fontSize || 14;
  const fontSizePx = ptSize * PT_TO_PX;

  const hwProfile = getHandwritingTypographyProfile(params.fontFamily);
  let lSpacing = params.lineSpacing && params.lineSpacing > 0 ? params.lineSpacing : 1.15;
  if (hwProfile.isHandwriting) {
    lSpacing = Math.max(lSpacing, hwProfile.minLineSpacing);
  }
  let lineHeightPx = Math.max(14, Math.round(fontSizePx * lSpacing * 10) / 10);

  if (params.linesPerPage && params.linesPerPage !== 44 && !params.lineSpacing) {
    const targetLinesPerPage = Math.max(10, Math.min(80, params.linesPerPage));
    lineHeightPx = Math.max(14, Math.round((printableHeightPx / targetLinesPerPage) * 10) / 10);
    lSpacing = Math.round((lineHeightPx / fontSizePx) * 100) / 100;
  }

  const linesPerPage = Math.max(6, Math.floor(printableHeightPx / lineHeightPx));
  const fontFamily = resolveFontStack(params.fontFamily, 'word');
  const rawWordSpacing = params.wordSpacing ?? 0;
  const wordSpacingPt = hwProfile.isHandwriting
    ? Math.max(rawWordSpacing, hwProfile.minWordSpacingPt)
    : rawWordSpacing;
  const paragraphSpacingBeforePt = params.paragraphSpacingBefore ?? 0;
  const paragraphSpacingAfterPt = params.paragraphSpacingAfter ?? 2;
  const rawIndent = params.firstLineIndent ?? 0;
  const firstLineIndentCss = rawIndent <= 5 && rawIndent > 0 ? `${rawIndent}cm` : `${rawIndent}pt`;
  const textAlign = params.textAlign || 'right';
  const direction: 'rtl' | 'ltr' = params.direction === 'ltr' ? 'ltr' : 'rtl';

  // Arabic Cairo / Amiri average word width factor is approx 2.7 * font size
  const avgWordWidthPx = Math.max(22, fontSizePx * 2.7);
  const wordsPerLine = Math.max(4, Math.floor(printableWidthPx / avgWordWidthPx));
  const wordsPerPage = Math.max(60, Math.floor(linesPerPage * wordsPerLine));

  return {
    paperSize: normalizedKey,
    paperDef,
    orientation,
    isLandscape,
    widthMm,
    heightMm,
    widthCm,
    heightCm,
    widthPx,
    heightPx,
    widthPt,
    heightPt,
    scale,
    zoom,
    fitWidthScale,
    marginsCm,
    marginsPx,
    showHeader,
    showFooter,
    showBorders,
    headerHeightCm,
    footerHeightCm,
    headerHeightPx,
    footerHeightPx,
    bodyPaddingTopCm,
    bodyPaddingBottomCm,
    bodyPaddingTopPx,
    bodyPaddingBottomPx,
    printableWidthCm,
    printableHeightCm,
    printableWidthPx,
    printableHeightPx,
    capacity: {
      linesPerPage,
      wordsPerLine,
      wordsPerPage,
      lineHeightPx,
      fontSizePt: ptSize,
      fontSizePx,
      lineSpacing: lSpacing,
      fontFamily,
      wordSpacingPt,
      paragraphSpacingBeforePt,
      paragraphSpacingAfterPt,
      firstLineIndentCss,
      textAlign,
      direction,
    },
  };
}

export const PAGE_BOTTOM_SAFETY_PX = 18;

/**
 * Unified usable content height per page shared across paginateSection, syncPagesReflow, and WordEditor.
 * Factors exact printable height, line-height cushion for Arabic ascenders/descenders, and block margin safety.
 */
export function getUsablePageContentHeightPx(metrics: UnifiedPaperMetrics): number {
  const exactPhysicalHeightPx =
    metrics.printableHeightCm > 0
      ? metrics.printableHeightCm * CSS_PX_PER_CM
      : metrics.printableHeightPx;
  const effectiveBase = Math.min(metrics.printableHeightPx, exactPhysicalHeightPx);
  const lineHeightPx = Math.max(14, metrics.capacity.lineHeightPx || 22);
  const lineCushionPx = Math.max(PAGE_BOTTOM_SAFETY_PX, Math.ceil(lineHeightPx * 0.75));
  return Math.max(120, Math.floor(effectiveBase) - lineCushionPx);
}

export function resolveWordEffectiveHeaderFooter(
  doc?: Partial<WordDocumentState> | null,
  overrides?: { showHeader?: boolean; showFooter?: boolean }
): { showHeader: boolean; showFooter: boolean } {
  const showHeader =
    overrides?.showHeader !== undefined
      ? overrides.showHeader
      : (doc?.showHeader !== false ||
          (doc?.pageNumbering?.enabled !== false &&
            Boolean(doc?.pageNumbering?.position?.startsWith('top'))));

  const showFooter =
    overrides?.showFooter !== undefined
      ? overrides.showFooter
      : (doc?.showFooter !== false ||
          (doc?.pageNumbering?.enabled === true &&
            !doc?.pageNumbering?.position?.startsWith('top')));

  return { showHeader, showFooter };
}

/**
 * Resolves unified layout & typography parameters from a WordDocumentState + optional export/preview overrides.
 * Guarantees WordEditor, PrintPreviewModal, PdfExportModal, PdfPreviewModal, PrintHandler, and PDF Export share 100% identical metrics.
 */
export function resolveWordDocumentLayoutParams(
  doc?: Partial<WordDocumentState> | null,
  overrides?: Partial<UnifiedDimensionParams>
): UnifiedDimensionParams {
  const anyDoc = doc as any;
  const paperSize = overrides?.paperSize || anyDoc?.pageSize || doc?.paperSize || 'A4';
  const orientation = overrides?.orientation || doc?.orientation || 'portrait';

  const hasExplicitMarginsOverride = overrides?.margins !== undefined;
  const hasExplicitCustomOverride = overrides?.customMargins !== undefined;
  const hasExplicitEdgeOverride =
    overrides?.marginTopBottom !== undefined || overrides?.marginLeftRight !== undefined;
  const effectiveMargins = hasExplicitMarginsOverride ? overrides!.margins : (doc?.margins || 'fine_02');
  const effectiveCustomMargins = overrides?.customMargins || doc?.customMargins;
  const overridesMatchDocPreset =
    hasExplicitMarginsOverride && overrides!.margins === doc?.margins;
  const shouldUseEdgeSpacing =
    hasExplicitEdgeOverride ||
    ((!hasExplicitMarginsOverride || overridesMatchDocPreset) && !hasExplicitCustomOverride) ||
    (effectiveMargins === 'custom' && !hasExplicitCustomOverride);

  const showBorders =
    overrides?.showBorders !== undefined
      ? overrides.showBorders
      : Boolean(doc?.showBorders && (doc?.borderStyle || doc?.pageBorderStyle) && (doc?.borderStyle || doc?.pageBorderStyle) !== 'none');

  const { showHeader, showFooter } = resolveWordEffectiveHeaderFooter(doc, {
    showHeader: overrides?.showHeader,
    showFooter: overrides?.showFooter,
  });

  return {
    paperSize,
    orientation,
    zoom: overrides?.zoom,
    margins: effectiveMargins,
    customMargins: effectiveCustomMargins,
    marginTopBottom:
      overrides?.marginTopBottom !== undefined
        ? overrides.marginTopBottom
        : (shouldUseEdgeSpacing ? anyDoc?.marginTopBottom : undefined),
    marginLeftRight:
      overrides?.marginLeftRight !== undefined
        ? overrides.marginLeftRight
        : (shouldUseEdgeSpacing ? anyDoc?.marginLeftRight : undefined),
    showHeader,
    showFooter,
    showBorders,
    headerHeightCm: overrides?.headerHeightCm,
    footerHeightCm: overrides?.footerHeightCm,
    fontSize: overrides?.fontSize ?? doc?.fontSize ?? 14,
    lineSpacing: overrides?.lineSpacing ?? doc?.lineSpacing ?? 1.15,
    linesPerPage: overrides?.linesPerPage ?? doc?.linesPerPage ?? 44,
    fontFamily: overrides?.fontFamily ?? doc?.fontFamily ?? "'Amiri', serif",
    wordSpacing: overrides?.wordSpacing ?? doc?.wordSpacing ?? 0,
    paragraphSpacingBefore: overrides?.paragraphSpacingBefore ?? doc?.paragraphSpacingBefore ?? 0,
    paragraphSpacingAfter: overrides?.paragraphSpacingAfter ?? doc?.paragraphSpacingAfter ?? 2,
    firstLineIndent: overrides?.firstLineIndent ?? doc?.firstLineIndent ?? 0,
    textAlign: overrides?.textAlign ?? doc?.textAlign ?? 'right',
    direction: overrides?.direction ?? doc?.direction ?? 'rtl',
    containerWidth: overrides?.containerWidth,
    containerHeight: overrides?.containerHeight,
  };
}

export function resolveWordDocumentMetrics(
  doc?: Partial<WordDocumentState> | null,
  overrides?: Partial<UnifiedDimensionParams>
): UnifiedPaperMetrics {
  return calculateUnifiedPaperDimensionsAndScale(resolveWordDocumentLayoutParams(doc, overrides));
}

export function buildUnifiedWordPdfOptions(
  doc?: Partial<WordDocumentState> | null,
  overrides?: Partial<PdfExportOptions>
): PdfExportOptions {
  const anyDoc = doc as any;
  const resolved = resolveWordDocumentMetrics(doc, {
    paperSize: overrides?.paperSize,
    orientation: overrides?.orientation,
    margins: overrides?.margins,
    customMargins: overrides?.customMargins,
    showHeader: overrides?.showHeader,
    showFooter: overrides?.showFooter,
  });
  const hasEdge = Boolean(anyDoc?.marginTopBottom !== undefined || anyDoc?.marginLeftRight !== undefined);
  const effectiveMarginsPreset =
    overrides?.margins !== undefined
      ? overrides.margins
      : hasEdge || doc?.margins === 'custom'
      ? 'custom'
      : (doc?.margins || 'fine_02');

  return {
    pdfStandard: 'standard',
    ...overrides,
    orientation: resolved.orientation,
    paperSize: resolved.paperSize.toLowerCase() as PdfExportOptions['paperSize'],
    margins: effectiveMarginsPreset as PdfExportOptions['margins'],
    customMargins: overrides?.customMargins || resolved.marginsCm,
    includeHeaderFooter:
      overrides?.includeHeaderFooter !== undefined
        ? overrides.includeHeaderFooter
        : (resolved.showHeader || resolved.showFooter),
    showHeader: resolved.showHeader,
    showFooter: resolved.showFooter,
    headerText: overrides?.headerText !== undefined ? overrides.headerText : (doc?.headerText || ''),
    footerText: overrides?.footerText !== undefined ? overrides.footerText : (doc?.footerText || ''),
    pageBgColor: overrides?.pageBgColor || doc?.pageBgColor || '#ffffff',
    currentPage: overrides?.currentPage ?? doc?.currentPage ?? 1,
  };
}

export function toIndicNumerals(num: number): string {
  const indicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
  return num.toString().replace(/\d/g, (d) => indicDigits[parseInt(d, 10)]);
}

export function toRomanNumerals(num: number): string {
  const lookup: Record<string, number> = { M: 1000, CM: 900, D: 500, CD: 400, C: 100, XC: 90, L: 50, XL: 40, X: 10, IX: 9, V: 5, IV: 4, I: 1 };
  let roman = '';
  let n = Math.max(1, num);
  for (const key in lookup) {
    while (n >= lookup[key]) {
      roman += key;
      n -= lookup[key];
    }
  }
  return roman || 'I';
}

export function toArabicAlphabetical(num: number): string {
  const arabicLetters = ['أ', 'ب', 'ج', 'د', 'هـ', 'و', 'ز', 'ح', 'ط', 'ي', 'ك', 'ل', 'م', 'ن', 'س', 'ع', 'ف', 'ص', 'ق', 'ر', 'ش', 'ت', 'ث', 'خ', 'ذ', 'ض', 'ظ', 'غ'];
  return arabicLetters[(Math.max(1, num) - 1) % arabicLetters.length] || `${num}`;
}

export function computePageNumberMap(
  pagesHtml: string[],
  doc?: Partial<WordDocumentState> | null
): Record<number, number> {
  const map: Record<number, number> = {};
  const numbering = doc?.pageNumbering as any;
  const startAt = Number(numbering?.startAt) > 0 ? Number(numbering.startAt) : 1;
  let currentNum = startAt;
  pagesHtml.forEach((_, idx) => {
    if (numbering?.numberingMode === 'per-section' && idx > 0) {
      const prevHtml = pagesHtml[idx - 1] || '';
      const hasSectionBreak =
        prevHtml.includes('word-section-break') ||
        prevHtml.includes('data-section-break') ||
        prevHtml.includes('=== فاصل قسم') ||
        prevHtml.includes('Section Break');
      if (hasSectionBreak) {
        currentNum = startAt;
      }
    }
    map[idx] = currentNum;
    currentNum += 1;
  });
  return map;
}

export function formatPageNumberLabel(
  pageIndex: number,
  totalPages: number,
  doc?: Partial<WordDocumentState> | null,
  pageNumberMap?: Record<number, number>
): string | null {
  const opts = doc?.pageNumbering as any;
  if (opts && opts.enabled === false) return null;
  const fmt = opts?.format || 'page_x_of_y';
  const safeTotal = Math.max(1, totalPages);
  const pageNum = pageNumberMap?.[pageIndex] || (pageIndex + 1);

  switch (fmt) {
    case 'arabic_numbers':
      return `${pageNum}`;
    case 'roman':
      return toRomanNumerals(pageNum);
    case 'alphabetical':
      return toArabicAlphabetical(pageNum);
    case 'x_of_y':
      return `${pageNum} من ${safeTotal}`;
    case 'x_slash_y':
    case 'x_slash_y_arabic':
      return `${pageNum} / ${safeTotal}`;
    case 'dash_x_dash':
      return `– ${pageNum} –`;
    case 'arabic_indic':
      return `صفحة ${toIndicNumerals(pageNum)} من ${toIndicNumerals(safeTotal)}`;
    case 'page_x_of_y':
    default:
      return `صفحة ${pageNum} من ${safeTotal}`;
  }
}

export function extractDocumentFontNames(
  doc?: Partial<WordDocumentState> | null,
  extraHtml?: string
): string[] {
  const html = extraHtml ?? doc?.contentHtml ?? '';
  return [
    doc?.fontFamily || "'Amiri', serif",
    ...extractFontNamesFromHtml(html),
  ].filter(Boolean);
}

const CORE_ARABIC_FONTS = [
  'Amiri',
  'Cairo',
  'Tajawal',
  'Noto Naskh Arabic',
  'Noto Kufi Arabic',
  'IBM Plex Sans Arabic',
  'Scheherazade New',
  'Lateef',
  'Readex Pro',
  'Changa',
  'Almarai',
  'El Messiri',
  'Mada',
  'Markazi Text',
  'Playpen Sans Arabic',
  'Aref Ruqaa',
  'Aref Ruqaa Ink',
  'Harmattan',
  'Vibes',
  'Lemonada',
  'Marhey',
  'Gulzar',
  'Noto Nastaliq Urdu',
  'Caveat',
  'Kalam',
  'Reenie Beanie',
  'Homemade Apple',
  'Patrick Hand',
  'Shadows Into Light',
  'Bad Script',
  'Dancing Script',
  'Indie Flower',
];

export async function ensureDocumentFontsLoaded(
  fontNames: string[] = [],
  timeoutMs: number = 2200
): Promise<void> {
  if (typeof document === 'undefined') return;
  try {
    const fontSet = (document as any).fonts as FontFaceSet | undefined;
    if (fontSet) {
      const prevStatus = `${fontSet.status}:${fontSet.size}`;
      const targets = new Set<string>(CORE_ARABIC_FONTS);
      for (const entry of fontNames) {
        if (!entry) continue;
        entry.split(',').forEach((part) => {
          const clean = part.replace(/['"]/g, '').trim();
          if (clean && !/^(sans-serif|serif|monospace|cursive|system-ui|inherit|initial|unset)$/i.test(clean)) {
            targets.add(clean);
          }
        });
      }
      const loadPromises: Promise<any>[] = [];
      if (typeof fontSet.load === 'function') {
        const weights = ['400', '700', '500', '600', '300', '800', '900'];
        targets.forEach((fontName) => {
          // Always prioritize regular + bold, plus additional weights
          weights.forEach((w) => {
            loadPromises.push(fontSet.load(`${w} 14pt "${fontName}"`).catch(() => {}));
          });
        });
      }
      if (fontSet.ready) {
        loadPromises.push(fontSet.ready.catch(() => {}));
      }
      await Promise.race([
        Promise.all(loadPromises),
        new Promise((resolve) => setTimeout(resolve, timeoutMs)),
      ]);
      const nextStatus = `${fontSet.status}:${fontSet.size}`;
      if (prevStatus !== nextStatus || fontSet.status === 'loaded') {
        clearUnifiedPaginationCache();
      }
    }
  } catch {}

  // Let Blink/WebKit settle Arabic font shaping & glyph bounding boxes before measurement or capture
  if (typeof requestAnimationFrame === 'function') {
    await new Promise<void>((resolve) =>
      requestAnimationFrame(() => requestAnimationFrame(() => resolve()))
    );
  }
}

/**
 * Shared CSS rules injected into WordEditor, PrintPreviewModal, PdfPreviewModal, PDF export containers,
 * PrintHandler, and the measurement sandbox so line wrapping, paragraph spacing, headings, lists, and tashkeel match 1:1.
 */
export function buildUnifiedWordContentCss(
  scopeSelector: string,
  metrics: UnifiedPaperMetrics
): string {
  const {
    lineSpacing,
    fontFamily,
    fontSizePt,
    wordSpacingPt,
    paragraphSpacingBeforePt,
    paragraphSpacingAfterPt,
    firstLineIndentCss,
    textAlign,
    direction,
  } = metrics.capacity;
  const headingTopPt = Math.max(6, paragraphSpacingBeforePt + 6);

  return `
    ${scopeSelector},
    ${scopeSelector} * {
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
      box-sizing: border-box !important;
      max-width: 100% !important;
    }
    ${scopeSelector},
    ${scopeSelector} p,
    ${scopeSelector} div:not([data-word-image-wrapper]),
    ${scopeSelector} span,
    ${scopeSelector} li,
    ${scopeSelector} h1,
    ${scopeSelector} h2,
    ${scopeSelector} h3,
    ${scopeSelector} h4,
    ${scopeSelector} h5,
    ${scopeSelector} h6,
    ${scopeSelector} td,
    ${scopeSelector} th {
      line-height: ${lineSpacing} !important;
      letter-spacing: 0 !important;
      font-kerning: normal;
      font-variant-ligatures: normal common-ligatures contextual;
      font-feature-settings: "kern" 1, "liga" 1, "calt" 1;
      text-rendering: auto;
    }
    ${scopeSelector} {
      font-family: ${fontFamily};
      font-size: ${fontSizePt}pt;
      line-height: ${lineSpacing} !important;
      word-spacing: ${wordSpacingPt}pt;
      text-align: ${textAlign};
      direction: ${direction};
      unicode-bidi: embed;
      orphans: 3;
      widows: 3;
      overflow-wrap: break-word !important;
      word-wrap: break-word !important;
      word-break: normal !important;
      white-space: pre-wrap !important;
      hyphens: none !important;
      -webkit-text-size-adjust: 100% !important;
      text-size-adjust: 100% !important;
      box-sizing: border-box !important;
    }
    ${scopeSelector} p,
    ${scopeSelector} div:not([data-word-image-wrapper]):not([data-page-break]),
    ${scopeSelector} blockquote {
      width: 100% !important;
      max-width: 100% !important;
      box-sizing: border-box !important;
      min-height: 1.3em;
      margin-top: ${paragraphSpacingBeforePt}pt !important;
      margin-bottom: ${paragraphSpacingAfterPt}pt !important;
      word-spacing: ${wordSpacingPt}pt !important;
      unicode-bidi: embed !important;
      orphans: 3;
      widows: 3;
      overflow: visible;
      overflow-wrap: break-word !important;
      word-break: normal !important;
      white-space: pre-wrap !important;
      hyphens: none !important;
    }
    ${scopeSelector} [dir="auto"],
    ${scopeSelector} [dir="rtl"],
    ${scopeSelector} [dir="ltr"] {
      unicode-bidi: embed !important;
    }
    ${scopeSelector} p:empty {
      min-height: 1.3em;
    }
    ${scopeSelector} p:empty::before {
      content: '\\FEFF';
    }
    ${scopeSelector} p:not([style*="text-align: center"]):not([style*="text-align:center"]):not([style*="text-align: left"]):not([style*="text-align:left"]) {
      text-indent: ${firstLineIndentCss};
    }
    ${scopeSelector} h1,
    ${scopeSelector} h2,
    ${scopeSelector} h3,
    ${scopeSelector} h4,
    ${scopeSelector} h5,
    ${scopeSelector} h6 {
      margin-top: ${headingTopPt}pt !important;
      margin-bottom: ${paragraphSpacingAfterPt}pt !important;
      text-indent: 0 !important;
      clear: both !important;
      overflow: visible;
      break-after: avoid !important;
      page-break-after: avoid !important;
      break-inside: avoid !important;
      page-break-inside: avoid !important;
      overflow-wrap: break-word !important;
      word-break: normal !important;
      white-space: pre-wrap !important;
      unicode-bidi: embed !important;
    }
    ${scopeSelector} ol,
    ${scopeSelector} ul {
      display: block !important;
      width: 100% !important;
      max-width: 100% !important;
      box-sizing: border-box !important;
      clear: both !important;
      margin-top: 4pt !important;
      margin-bottom: 6pt !important;
      padding-right: 22px !important;
      padding-left: 0 !important;
      unicode-bidi: embed !important;
    }
    ${scopeSelector} ol[dir="ltr"],
    ${scopeSelector} ul[dir="ltr"] {
      padding-left: 22px !important;
      padding-right: 0 !important;
    }
    ${scopeSelector} li {
      display: list-item !important;
      width: 100% !important;
      max-width: 100% !important;
      box-sizing: border-box !important;
      clear: both !important;
      margin-top: 2pt !important;
      margin-bottom: 3pt !important;
      orphans: 3;
      widows: 3;
      overflow: visible;
      overflow-wrap: break-word !important;
      word-break: normal !important;
      white-space: pre-wrap !important;
      hyphens: none !important;
      unicode-bidi: embed !important;
    }
    ${scopeSelector} span {
      overflow: visible;
    }
    ${scopeSelector} blockquote,
    ${scopeSelector} tr,
    ${scopeSelector} figure,
    ${scopeSelector} [data-word-image-wrapper] {
      break-inside: avoid !important;
      page-break-inside: avoid !important;
    }
    ${scopeSelector} table {
      max-width: 100% !important;
      border-collapse: collapse !important;
      margin: 8px 0 !important;
    }
    ${scopeSelector} table:not([style*="width"]) {
      width: 100%;
    }
    ${scopeSelector} table:not([data-autofit="contents"]) {
      table-layout: fixed;
    }
    ${scopeSelector} table[data-autofit="contents"] {
      table-layout: auto !important;
    }
    ${scopeSelector} thead {
      display: table-header-group;
    }
    ${scopeSelector} td,
    ${scopeSelector} th {
      word-wrap: break-word !important;
      overflow-wrap: break-word !important;
      word-break: normal !important;
      white-space: pre-wrap;
    }
    ${scopeSelector} img {
      max-width: 100% !important;
      height: auto;
      break-inside: avoid !important;
      page-break-inside: avoid !important;
    }
    ${scopeSelector} strong, ${scopeSelector} b { font-weight: bold; }
    ${scopeSelector} em, ${scopeSelector} i { font-style: italic; }
    ${scopeSelector} u { text-decoration: underline; }
    ${scopeSelector} .no-print, ${scopeSelector} button { display: none !important; }
    ${HANDWRITING_FONT_CSS_SELECTORS.map(
      (fam) => `${scopeSelector} [style*="${fam}"]`
    ).join(',\n    ')},
    ${scopeSelector} [data-handwriting-font="true"] {
      line-height: ${Math.max(lineSpacing, 1.72)} !important;
      word-spacing: ${Math.max(wordSpacingPt, 1.8)}pt !important;
      letter-spacing: 0 !important;
      font-variant-ligatures: normal common-ligatures contextual !important;
      font-feature-settings: "kern" 1, "liga" 1, "calt" 1 !important;
    }
    ${HANDWRITING_FONT_CSS_SELECTORS.map(
      (fam) => `${scopeSelector} p[style*="${fam}"], ${scopeSelector} div[style*="${fam}"]`
    ).join(',\n    ')} {
      padding-top: 1.5pt;
      padding-bottom: 1.5pt;
    }
  `;
}

// Hidden measurement sandbox for exact pixel heights across all elements (display: flow-root prevents margin-collapse distortion)
let measurementSandboxHost: HTMLElement | null = null;
let measurementSandbox: HTMLElement | null = null;
let lastSandboxStyleHash = '';

function getMeasurementSandbox(metrics: UnifiedPaperMetrics): HTMLElement | null {
  if (typeof document === 'undefined') return null;
  let styleEl = document.getElementById('word-page-measurement-sandbox-style') as HTMLStyleElement | null;
  if (!styleEl) {
    styleEl = document.createElement('style');
    styleEl.id = 'word-page-measurement-sandbox-style';
    document.head.appendChild(styleEl);
  }

  const sandboxWidthCm = Math.max(2, +(metrics.widthCm - metrics.marginsCm.left - metrics.marginsCm.right).toFixed(4));
  const sandboxWidthCss = `${sandboxWidthCm}cm`;
  const sandboxStyleHash = [
    sandboxWidthCm,
    metrics.capacity.fontFamily,
    metrics.capacity.fontSizePt,
    metrics.capacity.lineSpacing,
    metrics.capacity.wordSpacingPt,
    metrics.capacity.paragraphSpacingBeforePt,
    metrics.capacity.paragraphSpacingAfterPt,
    metrics.capacity.firstLineIndentCss,
    metrics.capacity.textAlign,
    metrics.capacity.direction,
  ].join('|');

  if (lastSandboxStyleHash !== sandboxStyleHash) {
    styleEl.textContent = `
      ${buildUnifiedWordContentCss('#word-page-measurement-sandbox', metrics)}
      #word-page-measurement-sandbox-host {
        position: fixed !important;
        left: -99999px !important;
        top: 0px !important;
        width: 5000px !important;
        min-width: 5000px !important;
        max-width: none !important;
        overflow: visible !important;
        visibility: hidden !important;
        pointer-events: none !important;
        z-index: -9999 !important;
        contain: layout style;
      }
      #word-page-measurement-sandbox {
        display: flow-root !important;
        position: relative !important;
        width: ${sandboxWidthCss} !important;
        min-width: ${sandboxWidthCss} !important;
        max-width: ${sandboxWidthCss} !important;
        padding: 0 !important;
        margin: 0 !important;
        border: 0 !important;
        box-sizing: border-box !important;
        overflow: visible !important;
        -webkit-text-size-adjust: 100% !important;
        text-size-adjust: 100% !important;
      }
    `;
    lastSandboxStyleHash = sandboxStyleHash;
  }

  if (!measurementSandboxHost || !measurementSandboxHost.isConnected) {
    measurementSandboxHost = document.createElement('div');
    measurementSandboxHost.id = 'word-page-measurement-sandbox-host';
    measurementSandboxHost.setAttribute('aria-hidden', 'true');
    measurementSandboxHost.style.position = 'fixed';
    measurementSandboxHost.style.left = '-99999px';
    measurementSandboxHost.style.top = '0px';
    measurementSandboxHost.style.width = '5000px';
    measurementSandboxHost.style.minWidth = '5000px';
    measurementSandboxHost.style.maxWidth = 'none';
    measurementSandboxHost.style.visibility = 'hidden';
    measurementSandboxHost.style.pointerEvents = 'none';
    measurementSandboxHost.style.zIndex = '-9999';
    document.body.appendChild(measurementSandboxHost);
  }

  if (!measurementSandbox || !measurementSandbox.isConnected || measurementSandbox.parentElement !== measurementSandboxHost) {
    measurementSandbox = document.createElement('div');
    measurementSandbox.id = 'word-page-measurement-sandbox';
    measurementSandbox.setAttribute('aria-hidden', 'true');
    measurementSandboxHost.appendChild(measurementSandbox);
  }

  measurementSandbox.style.setProperty('width', sandboxWidthCss, 'important');
  measurementSandbox.style.setProperty('min-width', sandboxWidthCss, 'important');
  measurementSandbox.style.setProperty('max-width', sandboxWidthCss, 'important');
  measurementSandbox.style.direction = metrics.capacity.direction || 'rtl';
  measurementSandbox.style.unicodeBidi = 'embed';
  measurementSandbox.style.wordBreak = 'normal';
  measurementSandbox.style.overflowWrap = 'break-word';
  measurementSandbox.style.whiteSpace = 'pre-wrap';
  measurementSandbox.style.textAlign = metrics.capacity.textAlign || 'right';
  measurementSandbox.style.fontFamily = metrics.capacity.fontFamily || "'Amiri', serif";
  measurementSandbox.style.fontSize = `${metrics.capacity.fontSizePt || 14}pt`;
  measurementSandbox.style.lineHeight = `${metrics.capacity.lineSpacing || 1.6}`;
  measurementSandbox.style.wordSpacing = `${metrics.capacity.wordSpacingPt ?? 0}pt`;
  (measurementSandbox.style as any).webkitTextSizeAdjust = '100%';
  (measurementSandbox.style as any).textSizeAdjust = '100%';
  return measurementSandbox;
}

function measureSandboxRealBottomPx(sandbox: HTMLElement): number {
  const sandboxRect = sandbox.getBoundingClientRect();
  let h = Math.max(sandbox.offsetHeight || 0, sandboxRect.height || 0);
  const lastEl = sandbox.lastElementChild as HTMLElement | null;
  if (lastEl) {
    const lastRect = lastEl.getBoundingClientRect();
    const childBottom = lastRect.bottom - sandboxRect.top;
    if (childBottom > h) {
      h = childBottom;
    }
  }
  return h;
}

export function measureAssembledHtmlHeightPx(
  assembledInnerHtml: string,
  metrics: UnifiedPaperMetrics,
  wrapperOpen: string = '',
  wrapperClose: string = ''
): number | null {
  if (typeof document === 'undefined' || !assembledInnerHtml || !assembledInnerHtml.trim()) {
    return null;
  }
  try {
    const sandbox = getMeasurementSandbox(metrics);
    if (!sandbox) return null;
    const htmlToMeasure = wrapperOpen ? `${wrapperOpen}${assembledInnerHtml}${wrapperClose}` : assembledInnerHtml;
    sandbox.innerHTML = normalizeHtmlFontFamilies(htmlToMeasure);
    const measuredHeight = measureSandboxRealBottomPx(sandbox);
    return measuredHeight > 0 ? measuredHeight : null;
  } catch {
    return null;
  }
}

function measureBlocksBatchHeightsPx(
  blocks: string[],
  metrics: UnifiedPaperMetrics,
  wrapperOpen: string = '',
  wrapperClose: string = ''
): number[] | null {
  if (typeof document === 'undefined' || blocks.length === 0) return null;
  try {
    const sandbox = getMeasurementSandbox(metrics);
    if (!sandbox) return null;
    const wrappedHtml = blocks
      .map(
        (b, idx) =>
          `<div data-measure-slot="${idx}" style="display:flow-root;width:100%;margin:0;padding:0;border:0;box-sizing:border-box;">${normalizeHtmlFontFamilies(b)}</div>`
      )
      .join('');
    sandbox.innerHTML = wrapperOpen ? `${wrapperOpen}${wrappedHtml}${wrapperClose}` : wrappedHtml;
    const slots = sandbox.querySelectorAll<HTMLElement>('[data-measure-slot]');
    if (slots.length !== blocks.length) return null;
    const heights: number[] = new Array(blocks.length);
    for (let i = 0; i < slots.length; i++) {
      const h = slots[i].getBoundingClientRect().height || slots[i].offsetHeight;
      heights[i] = h > 0 ? h : 0;
    }
    return heights;
  } catch {
    return null;
  }
}

export function estimateHtmlBlockHeightPx(
  blockHtml: string,
  metrics: UnifiedPaperMetrics,
  wrapperOpen: string = '',
  wrapperClose: string = ''
): number {
  if (!blockHtml || !blockHtml.trim()) return 0;

  // 1. If in browser DOM, measure real rendered height directly with flow-root BFC!
  const domMeasured = measureAssembledHtmlHeightPx(blockHtml, metrics, wrapperOpen, wrapperClose);
  if (domMeasured !== null && domMeasured > 0) {
    return domMeasured;
  }

  // 2. Mathematical estimation fallback
  const trimmed = blockHtml.trim();
  const lineHeightPx = metrics.capacity.lineHeightPx || 22;
  const printableWidthPx = metrics.printableWidthPx || 650;

  // Table
  if (/<table\b/i.test(trimmed)) {
    const rowMatches = trimmed.match(/<tr\b/gi);
    const rowCount = rowMatches ? rowMatches.length : 1;
    return Math.max(40, rowCount * Math.max(34, Math.round(lineHeightPx * 1.35)) + 16);
  }

  // Img
  if (/<img\b/i.test(trimmed)) {
    const heightMatch = trimmed.match(/height:\s*(\d+)px/i) || trimmed.match(/height="(\d+)"/i);
    if (heightMatch && heightMatch[1]) {
      return parseInt(heightMatch[1], 10) + 16;
    }
    return 220;
  }

  // Hr
  if (/<hr\b/i.test(trimmed)) return 24;

  // Headings
  if (/<h1\b/i.test(trimmed)) {
    const clean = trimmed.replace(/<[^>]*>/g, '').trim();
    const lines = Math.max(1, Math.ceil((clean.length * 16) / printableWidthPx));
    return lines * Math.round(lineHeightPx * 1.8) + 24;
  }
  if (/<h2\b/i.test(trimmed)) {
    const clean = trimmed.replace(/<[^>]*>/g, '').trim();
    const lines = Math.max(1, Math.ceil((clean.length * 14) / printableWidthPx));
    return lines * Math.round(lineHeightPx * 1.5) + 20;
  }
  if (/<h3\b/i.test(trimmed)) {
    const clean = trimmed.replace(/<[^>]*>/g, '').trim();
    const lines = Math.max(1, Math.ceil((clean.length * 12) / printableWidthPx));
    return lines * Math.round(lineHeightPx * 1.3) + 16;
  }

  // Lists
  if (/<(?:ul|ol)\b/i.test(trimmed)) {
    const liMatches = trimmed.match(/<li\b[\s\S]*?<\/li>/gi) || trimmed.match(/<li\b/gi);
    const liCount = liMatches ? liMatches.length : 1;
    let totalListHeight = 12;
    if (Array.isArray(liMatches)) {
      for (const li of liMatches) {
        const liText = li.replace(/<[^>]*>/g, '').trim();
        const liLines = Math.max(1, Math.ceil((liText.length * 8.5) / printableWidthPx));
        totalListHeight += liLines * lineHeightPx + 6;
      }
    } else {
      totalListHeight += liCount * (lineHeightPx + 8);
    }
    return totalListHeight;
  }

  // Blockquote
  if (/<blockquote\b/i.test(trimmed)) {
    const clean = trimmed.replace(/<[^>]*>/g, '').trim();
    const lines = Math.max(1, Math.ceil((clean.length * 8.5) / (printableWidthPx - 40)));
    return lines * lineHeightPx + 20;
  }

  // Check if flex container with side-by-side columns
  if (/display:\s*flex/i.test(trimmed) && !/flex-direction:\s*column/i.test(trimmed)) {
    // For horizontal flex container (like the parties table), height is the MAX of columns, not the sum!
    const cleanText = trimmed.replace(/<[^>]*>/g, '').trim();
    const approxLines = Math.max(4, Math.ceil(cleanText.length / 80));
    return approxLines * lineHeightPx + 24;
  }

  // General text or div
  const brCount = (trimmed.match(/<br\s*\/?>/gi) || []).length;
  const cleanText = trimmed.replace(/<[^>]*>/g, '').trim();

  if (!cleanText) {
    if (brCount > 0) return brCount * lineHeightPx + 4;
    return 0; // Empty container has 0 height!
  }

  const approxCharWidthPx = Math.max(6.5, (metrics.capacity.lineHeightPx / (1.6 * 1.333)) * 0.58);
  const charsPerLine = Math.max(20, Math.floor(printableWidthPx / approxCharWidthPx));
  const wrappedLines = Math.max(1, Math.ceil(cleanText.length / charsPerLine));
  const totalLines = wrappedLines + brCount;

  return totalLines * lineHeightPx + 10;
}

let flowSequenceCounter = 0;

function nextFlowId(existingAttrHtml?: string): string {
  if (existingAttrHtml) {
    const match = existingAttrHtml.match(/data-flow-id=["']([^"']+)["']/i);
    if (match && match[1]) return match[1];
  }
  flowSequenceCounter += 1;
  return `flow-${flowSequenceCounter}`;
}

function nextListItemFlowId(existingAttrHtml?: string): string {
  if (existingAttrHtml) {
    const match = existingAttrHtml.match(/data-flow-item-id=["']([^"']+)["']/i);
    if (match && match[1]) return match[1];
  }
  flowSequenceCounter += 1;
  return `flow-li-${flowSequenceCounter}`;
}

function stripFlowAttributes(attrs: string): string {
  return attrs
    .replace(/\sdata-flow-id=["'][^"']*["']/gi, '')
    .replace(/\sdata-flow-part=["'][^"']*["']/gi, '')
    .replace(/\sdata-flow-item-id=["'][^"']*["']/gi, '')
    .replace(/\sdata-flow-justify=["'][^"']*["']/gi, '')
    .replace(/\sdata-flow-ended-br=["'][^"']*["']/gi, '');
}

interface DomSplitPoint {
  type: 'text' | 'br';
  node: Node;
  offset: number;
}

function collectCleanDomSplitPoints(rootEl: HTMLElement): DomSplitPoint[] {
  const points: DomSplitPoint[] = [];
  const walker = document.createTreeWalker(
    rootEl,
    NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT,
    null
  );
  let curr: Node | null;
  while ((curr = walker.nextNode())) {
    if (curr.nodeType === Node.ELEMENT_NODE) {
      const el = curr as HTMLElement;
      if (el.tagName === 'BR') {
        points.push({ type: 'br', node: el, offset: 0 });
      }
      continue;
    }
    const tNode = curr as Text;
    if (tNode.parentElement?.closest('[data-word-caret="1"]')) continue;
    const text = tNode.nodeValue || '';
    if (!text) continue;

    let lastRecordedPos = 0;
    for (let idx = 0; idx < text.length; idx++) {
      const ch = text[idx];
      // Split ONLY on true whitespace/newline boundaries — never inside numbers (e.g. 5,500,000), dates, or punctuation
      if (/\s|\n/.test(ch)) {
        const splitPos = idx + 1;
        if (splitPos > 0 && splitPos <= text.length) {
          points.push({ type: 'text', node: tNode, offset: splitPos });
          lastRecordedPos = splitPos;
        }
      } else if (idx - lastRecordedPos >= 64) {
        const prevCh = idx > 0 ? text[idx - 1] : '';
        const insideNumericToken =
          /[0-9\u0660-\u0669.,\/\-]/.test(ch) || /[0-9\u0660-\u0669.,\/\-]/.test(prevCh);
        if (!insideNumericToken) {
          // Fallback break checkpoint inside extraordinarily long unbroken non-numeric tokens/URLs
          points.push({ type: 'text', node: tNode, offset: idx });
          lastRecordedPos = idx;
        }
      }
    }
    if (lastRecordedPos < text.length && text.length > 0) {
      points.push({ type: 'text', node: tNode, offset: text.length });
    }
  }
  return points;
}

function trimSeamWhitespace(container: HTMLElement, side: 'trailing' | 'leading'): void {
  const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT, null);
  const textNodes: Text[] = [];
  let n: Text | null;
  while ((n = walker.nextNode() as Text | null)) {
    textNodes.push(n);
  }
  if (side === 'trailing') {
    for (let i = textNodes.length - 1; i >= 0; i--) {
      const tn = textNodes[i];
      const val = tn.nodeValue || '';
      const trimmed = val.replace(/[ \t\u00A0]+$/g, '');
      tn.nodeValue = trimmed;
      if (trimmed.length > 0) break;
    }
  } else {
    for (let i = 0; i < textNodes.length; i++) {
      const tn = textNodes[i];
      const val = tn.nodeValue || '';
      const trimmed = val.replace(/^[ \t\u00A0]+/g, '');
      tn.nodeValue = trimmed;
      if (trimmed.length > 0) break;
    }
  }
}

function splitElementAtPoint(
  rootEl: HTMLElement,
  point: DomSplitPoint,
  buildContainers: (frag1: DocumentFragment, frag2: DocumentFragment, endedAtBr: boolean) => [HTMLElement, HTMLElement]
): [string, string] | null {
  try {
    const endedAtBr = point.type === 'br';
    const range1 = document.createRange();
    range1.setStart(rootEl, 0);
    if (point.type === 'text') {
      range1.setEnd(point.node, point.offset);
    } else {
      // Exclude the seam <br> from part1 so part1 never gains a phantom trailing blank line at page bottom
      range1.setEndBefore(point.node);
    }
    const frag1 = range1.cloneContents();

    const range2 = document.createRange();
    if (point.type === 'text') {
      range2.setStart(point.node, point.offset);
    } else {
      range2.setStartAfter(point.node);
    }
    range2.setEnd(rootEl, rootEl.childNodes.length);
    const frag2 = range2.cloneContents();

    const [c1, c2] = buildContainers(frag1, frag2, endedAtBr);
    trimSeamWhitespace(c1, 'trailing');
    trimSeamWhitespace(c2, 'leading');

    const hasContent1 = Boolean(
      c1.textContent?.trim() || c1.querySelector('img, table, [data-word-caret="1"]')
    );
    const hasContent2 = Boolean(
      c2.textContent?.trim() || c2.querySelector('img, table, [data-word-caret="1"]')
    );
    if (!hasContent1 || !hasContent2) return null;

    return [c1.outerHTML, c2.outerHTML];
  } catch {
    return null;
  }
}

function binarySearchDomElementSplit(
  rootEl: HTMLElement,
  maxPageHeightPx: number,
  metrics: UnifiedPaperMetrics,
  buildPair: (pt: DomSplitPoint) => [string, string] | null,
  prefixBlocksHtml: string = '',
  wrapperOpen: string = '',
  wrapperClose: string = '',
  minPart1Lines: number = 2.0,
  minPart2Lines: number = 2.0,
  containerContext?: { open: string; close: string }
): [string, string] | null {
  const points = collectCleanDomSplitPoints(rootEl);
  if (points.length < 2) return null;

  const lineHeightPx = Math.max(14, metrics.capacity.lineHeightPx || 22);
  const ctxOpen = containerContext?.open || '';
  const ctxClose = containerContext?.close || '';

  const measurePrefixAndPart = (partHtml: string): number => {
    const bodyWithClose = ctxClose ? `${partHtml}${ctxClose}` : partHtml;
    const combined = prefixBlocksHtml ? `${prefixBlocksHtml}${bodyWithClose}` : bodyWithClose;
    const measured = measureAssembledHtmlHeightPx(combined, metrics, wrapperOpen, wrapperClose);
    if (measured !== null) return measured;
    return estimateHtmlBlockHeightPx(combined, metrics, wrapperOpen, wrapperClose);
  };

  const measureSoloPart = (partHtml: string): number => {
    const wrapped = ctxOpen || ctxClose ? `${ctxOpen}${partHtml}${ctxClose}` : partHtml;
    return (
      measureAssembledHtmlHeightPx(wrapped, metrics, wrapperOpen, wrapperClose) ??
      estimateHtmlBlockHeightPx(wrapped, metrics, wrapperOpen, wrapperClose)
    );
  };

  let lo = 0;
  let hi = points.length - 1;
  let bestIdx = -1;
  let bestPair: [string, string] | null = null;

  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    let pair = buildPair(points[mid]);
    let effectiveMid = mid;

    if (!pair) {
      // Search outward within the active window [lo..hi] to find a valid split boundary without blindly discarding half the search space
      let resolved = false;
      for (let step = 1; mid - step >= lo || mid + step <= hi; step++) {
        if (mid - step >= lo) {
          const leftPair = buildPair(points[mid - step]);
          if (leftPair) {
            pair = leftPair;
            effectiveMid = mid - step;
            resolved = true;
            break;
          }
        }
        if (mid + step <= hi) {
          const rightPair = buildPair(points[mid + step]);
          if (rightPair) {
            pair = rightPair;
            effectiveMid = mid + step;
            resolved = true;
            break;
          }
        }
      }
      if (!resolved || !pair) break;
    }

    const h = measurePrefixAndPart(pair[0]);
    if (h <= maxPageHeightPx) {
      bestIdx = effectiveMid;
      bestPair = pair;
      lo = effectiveMid + 1;
    } else {
      hi = effectiveMid - 1;
    }
  }

  // Fallback boundary scan downward if binary search ended cleanly at a boundary point
  if (!bestPair) {
    const startScan = Math.min(points.length - 1, Math.max(0, hi));
    for (let idx = startScan; idx >= 0; idx--) {
      const pair = buildPair(points[idx]);
      if (!pair) continue;
      const h = measurePrefixAndPart(pair[0]);
      if (h <= maxPageHeightPx) {
        bestIdx = idx;
        bestPair = pair;
        break;
      }
    }
  }

  if (!bestPair || bestIdx < 0) return null;

  // Enforce Orphans guard: part1 must have at least ~minPart1Lines rendered height
  const part1SoloH = measureSoloPart(bestPair[0]);
  if (part1SoloH < lineHeightPx * minPart1Lines) {
    return null;
  }

  // Enforce Widows guard: if part2 is shorter than minPart2Lines, pull 1 line back when safe
  const part2SoloH = measureSoloPart(bestPair[1]);
  if (part2SoloH < lineHeightPx * minPart2Lines && bestIdx > 1) {
    for (let backIdx = bestIdx - 1; backIdx >= 0; backIdx--) {
      const backPair = buildPair(points[backIdx]);
      if (!backPair) continue;
      const backPart1H = measureSoloPart(backPair[0]);
      const backPart2H = measureSoloPart(backPair[1]);
      if (backPart1H < lineHeightPx * minPart1Lines) break;
      if (backPart2H >= lineHeightPx * minPart2Lines) {
        bestPair = backPair;
        break;
      }
    }
  }

  return bestPair;
}

/**
 * Safely splits an HTML block at a clean word or list-item boundary without breaking HTML tags or truncating words.
 * Uses exact DOM sandbox binary search in browser so pages fill tightly with zero wasted gaps,
 * while stamping data-flow-id so split fragments can seamlessly merge back on underflow / deletion.
 */
export function splitHtmlBlockSafely(
  blockHtml: string,
  maxAvailableHeightPx: number,
  metrics: UnifiedPaperMetrics,
  prefixBlocksHtml: string = '',
  wrapperOpen: string = '',
  wrapperClose: string = '',
  pageLimitPx?: number
): [string, string] | null {
  const lineHeightPx = Math.max(14, metrics.capacity.lineHeightPx || 22);
  const effectivePageLimit = pageLimitPx ?? maxAvailableHeightPx;

  // Orphans guard: require at least ~2 lines available before splitting oversized blocks/lists
  if (maxAvailableHeightPx < lineHeightPx * 2.0) {
    return null;
  }

  // 0. Tables (<table>): split cleanly by row boundaries (repeating <thead>) so multi-row tables fill Page 1 without blank gaps or overflow clipping
  if (/^<table\b/i.test(blockHtml.trim())) {
    if (typeof document !== 'undefined') {
      try {
        const tempTblDiv = document.createElement('div');
        tempTblDiv.innerHTML = blockHtml;
        const tableEl = tempTblDiv.firstElementChild as HTMLTableElement | null;
        if (tableEl && tableEl.tagName === 'TABLE') {
          const tableFlowId = nextFlowId(tableEl.outerHTML);
          const theadEl = tableEl.querySelector(':scope > thead') as HTMLElement | null;
          const tbodyEl = tableEl.querySelector(':scope > tbody') as HTMLElement | null;
          const tfootEl = tableEl.querySelector(':scope > tfoot') as HTMLElement | null;
          const rowContainer = tbodyEl || tableEl;
          const bodyRows = Array.from(rowContainer.children).filter((ch) => ch.tagName === 'TR') as HTMLElement[];

          if (bodyRows.length >= 2) {
            const makeTableFragmentHtml = (rows: HTMLElement[], part: 'start' | 'cont'): string => {
              const clone = tableEl.cloneNode(false) as HTMLTableElement;
              clone.removeAttribute('data-flow-justify');
              clone.removeAttribute('data-flow-ended-br');
              clone.setAttribute('data-flow-id', tableFlowId);
              clone.setAttribute('data-flow-part', part);
              if (theadEl) {
                clone.appendChild(theadEl.cloneNode(true));
              }
              const tb = document.createElement('tbody');
              rows.forEach((r) => tb.appendChild(r.cloneNode(true)));
              clone.appendChild(tb);
              if (tfootEl && part === 'cont') {
                clone.appendChild(tfootEl.cloneNode(true));
              }
              return clone.outerHTML;
            };

            const measureTblPrefix = (tblFrag: string): number => {
              const combined = prefixBlocksHtml ? `${prefixBlocksHtml}${tblFrag}` : tblFrag;
              return (
                measureAssembledHtmlHeightPx(combined, metrics, wrapperOpen, wrapperClose) ??
                estimateHtmlBlockHeightPx(combined, metrics, wrapperOpen, wrapperClose)
              );
            };

            let fittingRows = 0;
            for (let r = 1; r < bodyRows.length; r++) {
              const candidateTbl = makeTableFragmentHtml(bodyRows.slice(0, r), 'start');
              if (measureTblPrefix(candidateTbl) <= effectivePageLimit) {
                fittingRows = r;
              } else {
                break;
              }
            }

            if (fittingRows >= 1 && fittingRows < bodyRows.length) {
              return [
                makeTableFragmentHtml(bodyRows.slice(0, fittingRows), 'start'),
                makeTableFragmentHtml(bodyRows.slice(fittingRows), 'cont'),
              ];
            }
          }
        }
      } catch (tblErr) {
        console.warn('Table split notice:', tblErr);
      }
    }
    return null;
  }

  // 1. Lists (<ul> / <ol>): measure directly inside DOM and support splitting both between <li>s AND inside tall <li>s
  if (/^<(?:ul|ol)\b/i.test(blockHtml.trim())) {
    const listTagMatch = blockHtml.trim().match(/^<([uo]l)([^>]*)>/i);
    if (listTagMatch) {
      const tag = listTagMatch[1].toLowerCase();
      const rawAttrs = listTagMatch[2] || '';
      const flowId = nextFlowId(rawAttrs);
      const cleanAttrs = stripFlowAttributes(rawAttrs).replace(/\sstart=["'][^"']*["']/gi, '');
      const baseStartMatch = rawAttrs.match(/\sstart=["'](\d+)["']/i);
      const baseStartNum = baseStartMatch ? Math.max(1, parseInt(baseStartMatch[1], 10)) : 1;

      if (typeof document !== 'undefined') {
        const tempListDiv = document.createElement('div');
        tempListDiv.innerHTML = blockHtml;
        const listEl = tempListDiv.firstElementChild as HTMLElement | null;
        if (listEl) {
          const liEls = Array.from(listEl.children).filter((c) => c.tagName === 'LI') as HTMLElement[];
          if (liEls.length > 0) {
            const makeListHtml = (itemsHtml: string[], part: 'start' | 'cont', startOffset = 0) => {
              const effectiveStart = baseStartNum + startOffset;
              const startAttr = tag === 'ol' && (part === 'cont' || effectiveStart > 1) ? ` start="${effectiveStart}"` : '';
              return `<${tag}${cleanAttrs}${startAttr} data-flow-id="${flowId}" data-flow-part="${part}">${itemsHtml.join('')}</${tag}>`;
            };

            const measureWithPrefix = (listFragmentHtml: string): number => {
              const combined = prefixBlocksHtml ? `${prefixBlocksHtml}${listFragmentHtml}` : listFragmentHtml;
              return (
                measureAssembledHtmlHeightPx(combined, metrics, wrapperOpen, wrapperClose) ??
                estimateHtmlBlockHeightPx(combined, metrics, wrapperOpen, wrapperClose)
              );
            };

            let fittingCount = 0;
            for (let k = 1; k <= liEls.length; k++) {
              const candidateList = makeListHtml(
                liEls.slice(0, k).map((li) => li.outerHTML),
                'start'
              );
              if (measureWithPrefix(candidateList) <= effectivePageLimit) {
                fittingCount = k;
              } else {
                break;
              }
            }

            // Only split inside a single <li> if that individual <li> is taller than an entire page!
            // Intact <li> items that fit on one page move whole to the next page without mid-sentence fragmentation.
            if (fittingCount < liEls.length) {
              const boundaryLi = liEls[fittingCount];
              const liSoloHtml = makeListHtml([boundaryLi.outerHTML], 'start');
              const liSoloHeight =
                measureAssembledHtmlHeightPx(liSoloHtml, metrics, wrapperOpen, wrapperClose) ??
                estimateHtmlBlockHeightPx(liSoloHtml, metrics, wrapperOpen, wrapperClose);
              const singlePageMaxH = getUsablePageContentHeightPx(metrics);
              const liTextWords = (boundaryLi.textContent || '').trim().split(/\s+/).filter(Boolean);
              const prevPrefixHtml = fittingCount > 0
                ? `${prefixBlocksHtml}${makeListHtml(liEls.slice(0, fittingCount).map((li) => li.outerHTML), 'start')}`
                : prefixBlocksHtml;
              const usedPrevH = prevPrefixHtml
                ? (measureAssembledHtmlHeightPx(prevPrefixHtml, metrics, wrapperOpen, wrapperClose) ?? 0)
                : 0;
              const remainingAfterPrefix = effectivePageLimit - usedPrevH;

              if (
                liSoloHeight > singlePageMaxH &&
                (liTextWords.length >= 4 || boundaryLi.querySelector('br')) &&
                remainingAfterPrefix >= lineHeightPx * 2.0
              ) {
                const liFlowId = nextListItemFlowId(boundaryLi.outerHTML);
                const listOpenStartAttr = tag === 'ol' && baseStartNum > 1 ? ` start="${baseStartNum}"` : '';
                const listOpenTag = `<${tag}${cleanAttrs}${listOpenStartAttr} data-flow-id="${flowId}" data-flow-part="start">`;
                const listCloseTag = `</${tag}>`;
                const liSplit = binarySearchDomElementSplit(
                  boundaryLi,
                  effectivePageLimit,
                  metrics,
                  (pt) =>
                    splitElementAtPoint(boundaryLi, pt, (frag1, frag2, endedAtBr) => {
                      const li1 = boundaryLi.cloneNode(false) as HTMLElement;
                      li1.appendChild(frag1);
                      li1.setAttribute('data-flow-item-id', liFlowId);
                      li1.setAttribute('data-flow-part', 'start');
                      if (endedAtBr) li1.setAttribute('data-flow-ended-br', 'true');

                      const li2 = boundaryLi.cloneNode(false) as HTMLElement;
                      li2.appendChild(frag2);
                      li2.setAttribute('data-flow-item-id', liFlowId);
                      li2.setAttribute('data-flow-part', 'cont');
                      li2.removeAttribute('data-flow-ended-br');
                      return [li1, li2];
                    }),
                  fittingCount > 0
                    ? `${prefixBlocksHtml}${listOpenTag}${liEls.slice(0, fittingCount).map((l) => l.outerHTML).join('')}`
                    : `${prefixBlocksHtml}${listOpenTag}`,
                  wrapperOpen,
                  wrapperClose,
                  2.0,
                  2.0,
                  { open: listOpenTag, close: listCloseTag }
                );

                if (liSplit) {
                  const [liPart1, liPart2] = liSplit;
                  const part1Items = [...liEls.slice(0, fittingCount).map((l) => l.outerHTML), liPart1];
                  const part2Items = [liPart2, ...liEls.slice(fittingCount + 1).map((l) => l.outerHTML)];
                  const listPart1 = makeListHtml(part1Items, 'start');
                  const listPart2 = makeListHtml(part2Items, 'cont', fittingCount);
                  if (measureWithPrefix(listPart1) <= effectivePageLimit) {
                    return [listPart1, listPart2];
                  }
                }
              }
            }

            if (fittingCount >= 1 && fittingCount < liEls.length) {
              // Avoid 1-short-item widow at top of next page when >= 3 items exist and pull-back wastes < 2 lines
              let finalIdx = fittingCount;
              if (liEls.length >= 3 && liEls.length - finalIdx === 1 && finalIdx >= 2) {
                const lastLiH = estimateHtmlBlockHeightPx(liEls[liEls.length - 1].outerHTML, metrics);
                if (lastLiH < lineHeightPx * 2.1) {
                  finalIdx -= 1;
                }
              }
              return [
                makeListHtml(liEls.slice(0, finalIdx).map((li) => li.outerHTML), 'start'),
                makeListHtml(liEls.slice(finalIdx).map((li) => li.outerHTML), 'cont', finalIdx),
              ];
            }
          }
        }
      }

      // Node/SSR fallback for lists
      const liMatches = blockHtml.match(/<li\b[\s\S]*?<\/li>/gi);
      if (liMatches && liMatches.length >= 2) {
        let currentH = 12;
        let splitIdx = 0;
        for (let i = 0; i < liMatches.length; i++) {
          const itemH = estimateHtmlBlockHeightPx(liMatches[i], metrics);
          if (currentH + itemH <= maxAvailableHeightPx) {
            currentH += itemH;
            splitIdx = i + 1;
          } else {
            break;
          }
        }
        if (liMatches.length >= 3 && liMatches.length - splitIdx === 1 && splitIdx >= 2) {
          splitIdx -= 1;
        }
        if (splitIdx >= 1 && splitIdx < liMatches.length) {
          const part1 = `<${tag}${cleanAttrs} data-flow-id="${flowId}" data-flow-part="start">${liMatches.slice(0, splitIdx).join('')}</${tag}>`;
          const startAttr = tag === 'ol' ? ` start="${baseStartNum + splitIdx}"` : '';
          const part2 = `<${tag}${cleanAttrs}${startAttr} data-flow-id="${flowId}" data-flow-part="cont">${liMatches.slice(splitIdx).join('')}</${tag}>`;
          return [part1, part2];
        }
      }
    }
    return null;
  }

  // 2. Extract block tag and attributes
  const openTagMatch = blockHtml.trim().match(/^<([a-z0-9]+)([^>]*)>/i);
  if (!openTagMatch) return null;
  const tagName = openTagMatch[1];
  const rawAttrs = openTagMatch[2] || '';
  const flowId = nextFlowId(rawAttrs);
  const tagAttrs = stripFlowAttributes(rawAttrs);

  const rawText = blockHtml.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
  const words = rawText.split(/\s+/).filter(Boolean);
  const brCount = (blockHtml.match(/<br\b/gi) || []).length;
  if (words.length < 2 && brCount < 1 && rawText.length < 48) {
    return null;
  }

  // 3. Exact Browser DOM Binary-Search Split (accurate across any font, size, line spacing, bold/spans, or <br>)
  if (typeof document !== 'undefined') {
    try {
      const tempDiv = document.createElement('div');
      tempDiv.innerHTML = blockHtml;
      const rootEl = tempDiv.firstElementChild as HTMLElement | null;
      if (rootEl) {
        const domSplit = binarySearchDomElementSplit(
          rootEl,
          effectivePageLimit,
          metrics,
          (pt) =>
            splitElementAtPoint(rootEl, pt, (frag1, frag2, endedAtBr) => {
              const container1 = rootEl.cloneNode(false) as HTMLElement;
              container1.appendChild(frag1);
              container1.setAttribute('data-flow-id', flowId);
              container1.setAttribute('data-flow-part', 'start');
              container1.removeAttribute('data-flow-justify');
              if (endedAtBr) {
                container1.setAttribute('data-flow-ended-br', 'true');
              }

              const container2 = rootEl.cloneNode(false) as HTMLElement;
              container2.appendChild(frag2);
              container2.setAttribute('data-flow-id', flowId);
              container2.setAttribute('data-flow-part', 'cont');
              container2.removeAttribute('data-flow-ended-br');
              container2.removeAttribute('data-flow-justify');
              // Clear first-line indent on split continuation paragraph so it flows naturally
              if (!container2.style.textIndent) {
                container2.style.textIndent = '0px';
              }
              return [container1, container2];
            }),
          prefixBlocksHtml,
          wrapperOpen,
          wrapperClose,
          2.0,
          2.0
        );
        if (domSplit) {
          return domSplit;
        }
      }
    } catch (domErr) {
      console.warn('DOM Range block splitting notice:', domErr);
    }
    return null;
  }

  // 4. SSR / Non-DOM mathematical fallback
  const approxCharWidthPx = Math.max(6.5, (metrics.capacity.lineHeightPx / (1.6 * 1.333)) * 0.58);
  const printableWidthPx = metrics.printableWidthPx || 650;
  const charsPerLine = Math.max(20, Math.floor(printableWidthPx / approxCharWidthPx));
  const availableLines = Math.floor(maxAvailableHeightPx / lineHeightPx);
  if (availableLines < 1) return null;

  const targetChars = availableLines * charsPerLine;
  let wordsPart1: string[] = [];
  let wordsPart2: string[] = [];
  let charSum = 0;
  for (let i = 0; i < words.length; i++) {
    charSum += words[i].length + 1;
    if (charSum <= targetChars) {
      wordsPart1.push(words[i]);
    } else {
      wordsPart2 = words.slice(i);
      break;
    }
  }

  if (wordsPart1.length >= 2 && wordsPart2.length >= 2) {
    return [
      `<${tagName}${tagAttrs} data-flow-id="${flowId}" data-flow-part="start">${wordsPart1.join(' ')}</${tagName}>`,
      `<${tagName}${tagAttrs} data-flow-id="${flowId}" data-flow-part="cont">${wordsPart2.join(' ')}</${tagName}>`
    ];
  }

  return null;
}

/**
 * Robustly removes consecutive identical HTML blocks to prevent paragraph duplication
 * during real-time DOM-to-State synchronization.
 */
export function deduplicateConsecutiveHtmlBlocks(html: string): string {
  if (!html || html.length < 20) return html;
  if (typeof DOMParser !== 'undefined') {
    try {
      const parser = new DOMParser();
      const doc = parser.parseFromString(html, 'text/html');
      const body = doc.body;
      const children = Array.from(body.children);
      let prevText = '';
      let prevHtml = '';
      for (let i = 0; i < children.length; i++) {
        const el = children[i];
        const curText = el.textContent?.trim() || '';
        const curHtml = el.outerHTML.trim();
        if (curText && curText === prevText && curText.length > 15) {
          el.remove();
          continue;
        }
        if (curHtml && curHtml === prevHtml && curHtml.length > 25) {
          el.remove();
          continue;
        }
        prevText = curText;
        prevHtml = curHtml;
      }
      return body.innerHTML;
    } catch {
      return html;
    }
  }
  return html;
}

export interface ExtractedDocumentBlocks {
  wrapperOpen: string;
  wrapperClose: string;
  blocks: string[];
}

export function extractTopLevelDocumentBlocks(sectionHtml: string): ExtractedDocumentBlocks {
  if (!sectionHtml || !sectionHtml.trim()) {
    return { wrapperOpen: '', wrapperClose: '', blocks: ['<p><br></p>'] };
  }

  // 1. In browser environment: parse using DOM tree without destroying cohesive section containers
  if (typeof document !== 'undefined') {
    try {
      const tempDiv = document.createElement('div');
      tempDiv.innerHTML = sectionHtml;

      let root: HTMLElement = tempDiv;
      let wrapperOpen = '';
      let wrapperClose = '';

      // Detect if the entire document is enclosed in a master flow wrapper (e.g. .court-memo-document, .pdf-content, .docx-content)
      if (tempDiv.children.length === 1 && tempDiv.firstElementChild?.tagName === 'DIV') {
        const first = tempDiv.firstElementChild as HTMLElement;
        if (isFlowWrapperClass(first) || !isProtectedBlockContainer(first)) {
          const tag = first.tagName.toLowerCase();
          let attrs = '';
          for (let j = 0; j < first.attributes.length; j++) {
            const attr = first.attributes[j];
            if (attr.name === 'style') {
              const cleanedStyle = attr.value
                .replace(/(?:min-|max-)?height\s*:\s*[^;]+;?/gi, '')
                .replace(/line-height\s*:\s*[^;]+;?/gi, '')
                .trim();
              if (cleanedStyle) attrs += ` style="${cleanedStyle}"`;
            } else {
              attrs += ` ${attr.name}="${attr.value}"`;
            }
          }
          wrapperOpen = `<${tag}${attrs}>`;
          wrapperClose = `</${tag}>`;
          root = first;
        }
      }

      const blocks: string[] = [];
      const pushNodeBlocks = (node: ChildNode, inheritedCss: string = '') => {
        if (node.nodeType === Node.COMMENT_NODE) return;
        if (node.nodeType === Node.TEXT_NODE) {
          const txt = node.nodeValue?.trim();
          if (txt) {
            blocks.push(inheritedCss ? `<p style="${inheritedCss}">${txt}</p>` : `<p>${txt}</p>`);
          }
          return;
        }
        if (node.nodeType === Node.ELEMENT_NODE) {
          const el = node as HTMLElement;
          if (!el.textContent?.trim() && !el.querySelector('img, table, hr, br, input, iframe, svg, [data-word-caret]')) {
            return;
          }

          const tag = el.tagName.toLowerCase();
          const isBreakMarker =
            el.hasAttribute('data-manual') ||
            el.hasAttribute('data-page-break') ||
            el.classList.contains('word-page-break') ||
            el.classList.contains('page-break');

          // Sanitize any pasted page-level / hard height/overflow/break locks on structural content containers
          if (el.style) {
            el.style.minHeight = '';
            el.style.maxHeight = '';
            if (tag !== 'img' && tag !== 'table' && tag !== 'td' && tag !== 'th' && tag !== 'tr') {
              el.style.height = '';
              el.style.lineHeight = '';
            }
            if (tag === 'p' || tag === 'li' || tag === 'div' || tag === 'blockquote' || tag === 'pre' || tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4' || tag === 'h5' || tag === 'h6') {
              el.style.lineHeight = '';
              if (el.style.marginTop && parseFloat(el.style.marginTop) > 10) {
                el.style.marginTop = '';
              }
              if (el.style.marginBottom && parseFloat(el.style.marginBottom) > 10) {
                el.style.marginBottom = '';
              }
            }
            if (el.style.overflow === 'hidden' || el.style.overflowY === 'hidden') {
              el.style.overflow = '';
              el.style.overflowY = '';
            }
            if (el.style.whiteSpace === 'nowrap' || el.style.whiteSpace === 'pre') {
              el.style.whiteSpace = '';
            }
            if (el.style.wordBreak === 'keep-all') {
              el.style.wordBreak = '';
            }
            if (!isBreakMarker) {
              el.style.pageBreakAfter = '';
              el.style.pageBreakBefore = '';
              el.style.breakAfter = '';
              el.style.breakBefore = '';
            }
          }

          // Clean sub-elements inside lists, divs, or blocks so pasted external line-heights/margins don't inflate measurement
          el.querySelectorAll<HTMLElement>('p, li, div, span, strong, b, em, i, u, mark, blockquote, h1, h2, h3, h4, h5, h6').forEach((subEl) => {
            if (subEl.style) {
              subEl.style.minHeight = '';
              subEl.style.maxHeight = '';
              subEl.style.height = '';
              subEl.style.lineHeight = '';
              if (subEl.style.marginTop && parseFloat(subEl.style.marginTop) > 10) {
                subEl.style.marginTop = '';
              }
              if (subEl.style.marginBottom && parseFloat(subEl.style.marginBottom) > 10) {
                subEl.style.marginBottom = '';
              }
              if (subEl.style.whiteSpace === 'nowrap' || subEl.style.whiteSpace === 'pre') {
                subEl.style.whiteSpace = '';
              }
            }
          });

          const styleAttr = (el.getAttribute('style') || '').trim();
          const hasVisibleBackground =
            /background(?:-color)?\s*:\s*(?!transparent\b|inherit\b|initial\b|none\b|#fff(?:fff)?\b|rgb\(\s*255\s*,\s*255\s*,\s*255\s*\)|rgba\(\s*[^,]+,\s*[^,]+,\s*[^,]+,\s*0(?:\.0+)?\s*\))/i.test(styleAttr);
          const hasVisibleBorder =
            /border(?:-top|-bottom|-left|-right)?\s*:\s*(?!none\b|0(?:px|pt|cm|em)?\b)/i.test(styleAttr);

          const isStyledCardOrLayout =
            /display\s*:\s*flex/i.test(styleAttr) ||
            /display\s*:\s*grid/i.test(styleAttr) ||
            hasVisibleBorder ||
            hasVisibleBackground ||
            isBreakMarker;

          const hasBlockChildren = Array.from(el.children).some((ch) =>
            ['P', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'BLOCKQUOTE', 'DIV', 'SECTION', 'ARTICLE', 'TABLE', 'HR'].includes(ch.tagName)
          );

          if (
            (tag === 'div' || tag === 'section' || tag === 'article' || tag === 'main') &&
            (isFlowWrapperClass(el) || (!isStyledCardOrLayout && hasBlockChildren))
          ) {
            const combinedCss = isFlowWrapperClass(el)
              ? inheritedCss
              : [inheritedCss, styleAttr].filter(Boolean).join('; ');
            Array.from(el.childNodes).forEach((child) => pushNodeBlocks(child, combinedCss));
            return;
          }

          if (inheritedCss && !el.getAttribute('style')) {
            const clone = el.cloneNode(true) as HTMLElement;
            clone.setAttribute('style', inheritedCss);
            blocks.push(clone.outerHTML);
          } else if (inheritedCss) {
            const clone = el.cloneNode(true) as HTMLElement;
            clone.setAttribute('style', `${inheritedCss}; ${clone.getAttribute('style') || ''}`);
            blocks.push(clone.outerHTML);
          } else {
            blocks.push(el.outerHTML);
          }
        }
      };

      const childNodes = Array.from(root.childNodes);
      for (const node of childNodes) {
        pushNodeBlocks(node);
      }

      if (blocks.length > 0) {
        return { wrapperOpen, wrapperClose, blocks };
      }
    } catch (err) {
      console.warn('DOM block extraction notice:', err);
    }
  }

  // 2. SSR or Fallback: parse wrapper and top-level tags safely
  const trimmed = sectionHtml.trim();
  let wrapperOpen = '';
  let wrapperClose = '';
  let content = trimmed;

  const wrapperMatch = trimmed.match(/^<div(\s+class="[^"]*"[^>]*)>([\s\S]*)<\/div>$/i);
  if (wrapperMatch) {
    const openTagEnd = trimmed.indexOf('>');
    wrapperOpen = trimmed.slice(0, openTagEnd + 1);
    wrapperClose = '</div>';
    content = trimmed.slice(openTagEnd + 1, -6).trim();
  }

  const rawBlocks = content
    .split(/(?=<(?:p|h[1-6]|table|ul|ol|blockquote|div|hr)\b)/gi)
    .filter((b) => b && b.trim().length > 0);

  return {
    wrapperOpen,
    wrapperClose,
    blocks: rawBlocks.length > 0 ? rawBlocks : [content]
  };
}

export const MANUAL_PAGE_BREAK_HTML =
  '<div class="word-page-break page-break w-full select-none" contenteditable="false" data-manual="true" data-page-break="manual" role="separator" aria-label="فاصل صفحات" style="display: block; break-after: page; page-break-after: always; clear: both; height: 10px; min-height: 10px; margin: 4px 0px; padding: 0px; border: none; user-select: none; overflow: visible;"></div>';

const NON_MANUAL_PAGE_BREAK_REGEX =
  /<div(?![^>]*data-manual="true")[^>]*data-page-break="auto"[^>]*>[\s\S]*?<\/div>|<div(?![^>]*data-manual="true")[^>]*class="[^"]*(?:word-page-break|page-break)[^"]*"[^>]*>[\s\S]*?<\/div>|<hr(?![^>]*data-manual="true")[^>]*class="[^"]*(?:word-page-break|page-break)[^"]*"[^>]*\/?>/gi;

/**
 * Merges linked document flow HTML across automatic page boundaries:
 * - Strips non-manual auto break markers
 * - Recombines consecutive/interleaved wrapper containers (e.g. .court-memo-document)
 * - Stitches split fragments sharing the same data-flow-id and data-flow-item-id back into one continuous block
 */
export function mergeLinkedFlowHtml(chunksOrHtml: string | string[]): string {
  const joined = Array.isArray(chunksOrHtml)
    ? chunksOrHtml.filter((c) => Boolean(c && c.trim())).join('')
    : (chunksOrHtml || '');

  const withoutAutoBreaks = joined.replace(NON_MANUAL_PAGE_BREAK_REGEX, '');
  if (!withoutAutoBreaks.trim()) return '<p><br></p>';

  if (typeof document === 'undefined') {
    return withoutAutoBreaks;
  }

  // Fast-path: skip expensive full-document DOM parsing when no split flow markers or multi-wrapper/list seams exist
  if (!withoutAutoBreaks.includes('data-flow-')) {
    const hasKnownWrapper =
      withoutAutoBreaks.includes('court-memo-document') ||
      withoutAutoBreaks.includes('pdf-content') ||
      withoutAutoBreaks.includes('docx-content') ||
      withoutAutoBreaks.includes('html-imported-content');
    const lowerSample = withoutAutoBreaks.length < 300_000 ? withoutAutoBreaks.toLowerCase() : withoutAutoBreaks;
    const firstOl = lowerSample.indexOf('<ol');
    const hasMultipleOls = firstOl !== -1 && lowerSample.indexOf('<ol', firstOl + 3) !== -1;
    if (!hasKnownWrapper && !hasMultipleOls) {
      return withoutAutoBreaks;
    }
  }

  try {
    const root = document.createElement('div');
    root.innerHTML = withoutAutoBreaks;

    // 1. Unify flow wrappers (.court-memo-document, .pdf-content, .docx-content, .html-imported-content) across pages
    const flowWrappers = Array.from(root.children).filter(
      (ch): ch is HTMLElement => ch.tagName === 'DIV' && isFlowWrapperClass(ch)
    );
    if (flowWrappers.length > 0) {
      const primaryWrapper = flowWrappers[0];
      const topChildren = Array.from(root.childNodes);
      let seenPrimary = false;
      for (const ch of topChildren) {
        if (ch === primaryWrapper) {
          seenPrimary = true;
          continue;
        }
        if (ch.nodeType === Node.ELEMENT_NODE && isFlowWrapperClass(ch as Element)) {
          while (ch.firstChild) {
            primaryWrapper.appendChild(ch.firstChild);
          }
          (ch as HTMLElement).remove();
        } else if (seenPrimary) {
          primaryWrapper.appendChild(ch);
        }
      }
      // For imported pdf/docx/html wrappers, unwrap children directly into root so there is zero wrapper nesting overhead
      if (!primaryWrapper.classList.contains('court-memo-document')) {
        while (primaryWrapper.firstChild) {
          root.insertBefore(primaryWrapper.firstChild, primaryWrapper);
        }
        primaryWrapper.remove();
      }
    }

    // 2. Recursively re-join split <li> items sharing data-flow-item-id first
    const itemFlowNodes = Array.from(root.querySelectorAll<HTMLElement>('[data-flow-item-id]'));
    const byItemFlowId = new Map<string, HTMLElement[]>();
    for (const el of itemFlowNodes) {
      const fid = el.getAttribute('data-flow-item-id');
      if (!fid) continue;
      const arr = byItemFlowId.get(fid) || [];
      arr.push(el);
      byItemFlowId.set(fid, arr);
    }

    byItemFlowId.forEach((group) => {
      if (group.length === 0) return;
      const primary = group[0];
      for (let g = 1; g < group.length; g++) {
        const cont = group[g];
        if (!cont.isConnected) continue;
        const pText = primary.textContent || '';
        const cText = cont.textContent || '';
        if (!pText.trim() && primary.innerHTML.replace(/<br\s*\/?>/gi, '').trim() === '') {
          primary.innerHTML = '';
        }
        const needsSpace =
          pText.length > 0 &&
          cText.length > 0 &&
          !/\s$/.test(pText) &&
          !/^\s/.test(cText);
        if (needsSpace) {
          primary.appendChild(document.createTextNode(' '));
        }
        while (cont.firstChild) {
          primary.appendChild(cont.firstChild);
        }
        cont.remove();
      }
      primary.removeAttribute('data-flow-item-id');
      primary.removeAttribute('data-flow-part');
      primary.removeAttribute('data-flow-ended-br');
      primary.removeAttribute('data-flow-justify');
    });

    // 3. Re-join split top-level blocks sharing the same data-flow-id
    const flowNodes = Array.from(root.querySelectorAll<HTMLElement>('[data-flow-id]'));
    const byFlowId = new Map<string, HTMLElement[]>();
    for (const el of flowNodes) {
      const fid = el.getAttribute('data-flow-id');
      if (!fid) continue;
      const arr = byFlowId.get(fid) || [];
      arr.push(el);
      byFlowId.set(fid, arr);
    }

    byFlowId.forEach((group) => {
      if (group.length === 0) return;
      const primary = group[0];
      for (let g = 1; g < group.length; g++) {
        const cont = group[g];
        if (!cont.isConnected) continue;

        if (primary.tagName === 'TABLE' && cont.tagName === 'TABLE') {
          const primaryTbody = (primary.querySelector(':scope > tbody') as HTMLElement | null) || primary;
          const contTbody = (cont.querySelector(':scope > tbody') as HTMLElement | null) || cont;
          const contRows = Array.from(contTbody.children).filter((ch) => ch.tagName === 'TR');
          contRows.forEach((tr) => primaryTbody.appendChild(tr));
          const contTfoot = cont.querySelector(':scope > tfoot');
          if (contTfoot && !primary.querySelector(':scope > tfoot')) {
            primary.appendChild(contTfoot);
          }
        } else if (primary.tagName === 'UL' || primary.tagName === 'OL') {
          while (cont.firstChild) {
            primary.appendChild(cont.firstChild);
          }
        } else {
          const pText = primary.textContent || '';
          const cText = cont.textContent || '';
          const endedAtBr = primary.getAttribute('data-flow-ended-br') === 'true';
          if (!pText.trim() && primary.innerHTML.replace(/<br\s*\/?>/gi, '').trim() === '') {
            primary.innerHTML = '';
          }
          if (endedAtBr) {
            primary.appendChild(document.createElement('br'));
            primary.removeAttribute('data-flow-ended-br');
          } else {
            const needsSpace =
              pText.length > 0 &&
              cText.length > 0 &&
              !/\s$/.test(pText) &&
              !/^\s/.test(cText);
            if (needsSpace) {
              primary.appendChild(document.createTextNode(' '));
            }
          }
          while (cont.firstChild) {
            primary.appendChild(cont.firstChild);
          }
        }
        cont.remove();
      }
      primary.removeAttribute('data-flow-id');
      primary.removeAttribute('data-flow-part');
      primary.removeAttribute('data-flow-ended-br');
      primary.removeAttribute('data-flow-justify');
    });

    // 4. Also merge immediately adjacent <ol start="N"> siblings matching preceding <ol> count (even if data-flow-id was cleared)
    const allOls = Array.from(root.querySelectorAll<HTMLOListElement>('ol'));
    for (let idx = 0; idx < allOls.length; idx++) {
      const ol = allOls[idx];
      if (!ol.isConnected || ol.hasAttribute('data-manual')) continue;
      let nextSib = ol.nextElementSibling;
      while (nextSib && nextSib.tagName === 'OL' && !nextSib.hasAttribute('data-manual')) {
        const nextOl = nextSib as HTMLOListElement;
        const startAttr = nextOl.getAttribute('start');
        const nextStart = startAttr ? parseInt(startAttr, 10) : NaN;
        const prevStart = parseInt(ol.getAttribute('start') || '1', 10) || 1;
        const prevCount = Array.from(ol.children).filter((c) => c.tagName === 'LI').length;
        if (!Number.isNaN(nextStart) && nextStart > 1 && nextStart === prevStart + prevCount) {
          const following = nextOl.nextElementSibling;
          while (nextOl.firstChild) {
            ol.appendChild(nextOl.firstChild);
          }
          nextOl.remove();
          nextSib = following;
        } else {
          break;
        }
      }
    }

    return root.innerHTML || '<p><br></p>';
  } catch (err) {
    console.warn('mergeLinkedFlowHtml notice:', err);
    return withoutAutoBreaks;
  }
}

/**
 * Reassembles page DOM chunks back into unified document HTML:
 * - Preserves explicit manual page breaks where manualBreakAfter[i] is true
 * - Seamlessly merges continuous flow chunks where manualBreakAfter[i] is false
 */
export function reassembleLinkedDocumentHtml(
  chunks: string[],
  manualBreakAfter: boolean[] = [],
  manualBreakHtml: string = MANUAL_PAGE_BREAK_HTML
): string {
  if (!chunks || chunks.length === 0) return '<p><br></p>';

  const sections: string[] = [];
  let currentGroup: string[] = [];

  for (let i = 0; i < chunks.length; i++) {
    currentGroup.push(chunks[i] || '');
    if (manualBreakAfter[i]) {
      sections.push(mergeLinkedFlowHtml(currentGroup));
      currentGroup = [];
    }
  }
  if (currentGroup.length > 0) {
    sections.push(mergeLinkedFlowHtml(currentGroup));
  }

  return sections.filter((s) => s.trim().length > 0).join(manualBreakHtml) || '<p><br></p>';
}

function isKeepWithNextHeadingBlock(blockHtml: string): boolean {
  const trimmed = blockHtml.trim();
  if (/^<h[1-6]\b/i.test(trimmed)) return true;
  const plain = trimmed.replace(/<[^>]*>/g, '').trim();
  if (
    (/[:：]\s*$/.test(plain) && plain.length < 120) ||
    /^(?:أولاً|ثانياً|ثالثاً|رابعاً|خامساً|سادساً|سابعاً|ثامناً|تاسعاً|عاشراً|الموضوع|بناءً|تمهيد|مقدمة)\b/i.test(plain) ||
    (/<u\b/i.test(trimmed) && plain.length < 100 && /[:：]$/.test(plain))
  ) {
    return true;
  }
  return false;
}

/**
 * Paginates an individual continuous HTML section based on exact pixel height capacity
 * Takes into account headings (Keep-With-Next), Orphans & Widows control, lists, tables, and wrapping.
 */
function paginateSection(
  sectionHtml: string,
  metrics: UnifiedPaperMetrics
): string[] {
  if (!sectionHtml || !sectionHtml.trim()) {
    return ['<p><br></p>'];
  }

  // Exact usable body height per page matching physical printable area with bottom safety margin for diacritics/descenders
  const maxPageHeightPx = getUsablePageContentHeightPx(metrics);
  const lineHeightPx = Math.max(14, metrics.capacity.lineHeightPx || 22);

  // Extract clean top-level document blocks and document wrapper
  const { wrapperOpen, wrapperClose, blocks } = extractTopLevelDocumentBlocks(sectionHtml);

  if (blocks.length === 0) {
    return [sectionHtml];
  }

  const isNonCaretBlankBlock = (blockHtml: string): boolean => {
    const trimmed = blockHtml.trim();
    if (!trimmed) return true;
    if (trimmed.includes('data-word-caret') || trimmed.includes('data-enter-line') || trimmed.includes('data-word-shape')) return false;
    if (/<(?:img|table|hr|canvas|svg|iframe)\b/i.test(trimmed)) return false;
    if (!/^<(?:p|div)\b/i.test(trimmed)) return false;
    const plainText = trimmed.replace(/<[^>]+>/g, '').replace(/&nbsp;/gi, ' ').trim();
    return plainText.length === 0;
  };

  const trimTrailingNonCaretBlankBlocks = (pageBlocks: string[]): string[] => {
    const copy = pageBlocks.slice();
    while (copy.length > 0 && isNonCaretBlankBlock(copy[copy.length - 1])) {
      copy.pop();
    }
    return copy;
  };

  const assemblePage = (pageBlocks: string[], trimTrailingBlanks = false): string => {
    const effective = trimTrailingBlanks ? trimTrailingNonCaretBlankBlocks(pageBlocks) : pageBlocks;
    const joined = effective.join('');
    if (!joined) return '';
    if (wrapperOpen && !joined.startsWith(wrapperOpen.slice(0, 20))) {
      return `${wrapperOpen}${joined}${wrapperClose}`;
    }
    return joined;
  };

  const measurePageBlocksHeight = (pageBlocks: string[], fallbackApproxPx: number): number => {
    if (pageBlocks.length === 0) return 0;
    const realCumulative = measureAssembledHtmlHeightPx(pageBlocks.join(''), metrics, wrapperOpen, wrapperClose);
    if (realCumulative !== null) {
      return realCumulative;
    }
    return fallbackApproxPx;
  };

  // Quick check: measure entire section together inside live flow-root sandbox
  const fullSectionMeasured = measureAssembledHtmlHeightPx(blocks.join(''), metrics, wrapperOpen, wrapperClose);
  if (fullSectionMeasured !== null) {
    if (fullSectionMeasured <= maxPageHeightPx) {
      return [assemblePage(blocks)];
    }
  } else {
    let totalEstimatedHeight = 0;
    for (const block of blocks) {
      totalEstimatedHeight += estimateHtmlBlockHeightPx(block, metrics, wrapperOpen, wrapperClose);
    }
    if (totalEstimatedHeight <= maxPageHeightPx) {
      return [assemblePage(blocks)];
    }
  }

  // Pre-measure ALL blocks in 1 single browser layout instead of O(N^2) sandbox reflows
  const batchHeights = measureBlocksBatchHeightsPx(blocks, metrics, wrapperOpen, wrapperClose);
  const blockHeights = blocks.map((block, idx) =>
    batchHeights && batchHeights[idx] > 0
      ? batchHeights[idx]
      : estimateHtmlBlockHeightPx(block, metrics, wrapperOpen, wrapperClose)
  );

  const pages: string[] = [];
  let currentPageBlocks: string[] = [];
  let currentHeightPx = 0;

  const isBlockSplittableTag = (htmlBlock: string) => {
    const trimmed = htmlBlock.trim();
    if (trimmed.includes('data-word-shape') || trimmed.includes('word-shape-wrapper')) return false;
    if (/^<(?:img|figure|hr)\b/i.test(trimmed)) return false;
    if (/^<(?:table|p|div|ul|ol|blockquote|pre|section|article)\b/i.test(trimmed)) {
      return /^<table\b/i.test(trimmed) || !/<(?:img)\b/i.test(trimmed) || trimmed.replace(/<[^>]*>/g, '').trim().length > 60;
    }
    return false;
  };

  const pushCompletedPage = (pageBlocks: string[], trimTrailingBlanks: boolean) => {
    const assembled = assemblePage(pageBlocks, trimTrailingBlanks);
    if (assembled) {
      pages.push(assembled);
    }
  };

  const pushAndSplitRemainingBlock = (blockToPlace: string, estHeight: number) => {
    const canSplit = isBlockSplittableTag(blockToPlace);
    let remainingBlock = blockToPlace;
    let remainingH = measurePageBlocksHeight([remainingBlock], estHeight);
    let safetyCounter = 0;

    while (remainingH > maxPageHeightPx && canSplit && safetyCounter < 250) {
      safetyCounter += 1;
      const splitResult = splitHtmlBlockSafely(
        remainingBlock,
        maxPageHeightPx,
        metrics,
        '',
        wrapperOpen,
        wrapperClose,
        maxPageHeightPx
      );
      if (!splitResult) break;
      const [partA, partB] = splitResult;
      pushCompletedPage([partA], true);
      remainingBlock = partB;
      remainingH = measurePageBlocksHeight(
        [remainingBlock],
        estimateHtmlBlockHeightPx(remainingBlock, metrics, wrapperOpen, wrapperClose)
      );
    }

    currentPageBlocks = [remainingBlock];
    currentHeightPx = remainingH;
  };

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    const blockHeight = blockHeights[i];

    // Skip redundant blank non-caret block when landing cleanly at the top of a spilled page
    if (currentPageBlocks.length === 0 && pages.length > 0 && isNonCaretBlankBlock(block)) {
      continue;
    }

    const candidateBlocks = [...currentPageBlocks, block];
    const optimisticTotalPx = currentHeightPx + blockHeight;
    // Measure exact margin-collapsed height whenever approaching or crossing page boundary
    const nearOrOverBoundary = optimisticTotalPx > maxPageHeightPx - lineHeightPx * 5.0;
    const candidateHeight = nearOrOverBoundary
      ? measurePageBlocksHeight(candidateBlocks, optimisticTotalPx)
      : optimisticTotalPx;

    // Keep-With-Next: never orphan a heading (h1-h6) alone at bottom of a page
    if (currentPageBlocks.length > 0 && isKeepWithNextHeadingBlock(block) && i + 1 < blocks.length) {
      const nextBlockH = blockHeights[i + 1];
      const minFollowHeight = Math.min(nextBlockH, lineHeightPx * 1.45);
      if (candidateHeight + minFollowHeight > maxPageHeightPx) {
        pushCompletedPage(currentPageBlocks, true);
        currentPageBlocks = [];
        currentHeightPx = 0;
        pushAndSplitRemainingBlock(block, blockHeight);
        continue;
      }
    }

    // If cumulative height fits cleanly within current page
    if (candidateHeight <= maxPageHeightPx) {
      currentPageBlocks = candidateBlocks;
      currentHeightPx = candidateHeight;
      continue;
    }

    // Re-measure true margin-collapsed height of currentPageBlocks before evaluating boundary handling
    const actualCurrentHeightPx =
      currentPageBlocks.length > 0
        ? measurePageBlocksHeight(currentPageBlocks, currentHeightPx)
        : 0;
    const remainingSpacePx = Math.max(0, maxPageHeightPx - actualCurrentHeightPx);

    // Keep intact paragraphs/blocks whole when they fit on one page; only split multi-item lists/tables OR oversized single blocks (> maxPageHeightPx)
    const isMultiItemContainer = /^<(?:ul|ol|table)\b/i.test(block.trim());
    const singleBlockExceedsPage = blockHeight > maxPageHeightPx;
    const isSplittable = isBlockSplittableTag(block) && (isMultiItemContainer || singleBlockExceedsPage);
    if (isSplittable && currentPageBlocks.length > 0 && remainingSpacePx >= lineHeightPx * 2.0) {
      const prefixHtml = currentPageBlocks.join('');
      const splitResult = splitHtmlBlockSafely(
        block,
        remainingSpacePx,
        metrics,
        prefixHtml,
        wrapperOpen,
        wrapperClose,
        maxPageHeightPx
      );
      if (splitResult) {
        const [partA, partB] = splitResult;
        currentPageBlocks.push(partA);
        pushCompletedPage(currentPageBlocks, true);
        currentPageBlocks = [];
        currentHeightPx = 0;

        // Recursively handle partB in case partB itself spans multiple pages
        pushAndSplitRemainingBlock(
          partB,
          estimateHtmlBlockHeightPx(partB, metrics, wrapperOpen, wrapperClose)
        );
        continue;
      }
    }

    // Flush currentPageBlocks and start a fresh page with this block (splitting if oversized)
    if (currentPageBlocks.length > 0) {
      pushCompletedPage(currentPageBlocks, true);
      currentPageBlocks = [];
      currentHeightPx = 0;
    }

    if (pages.length > 0 && isNonCaretBlankBlock(block)) {
      continue;
    }

    pushAndSplitRemainingBlock(block, blockHeight);
  }

  if (currentPageBlocks.length > 0) {
    pushCompletedPage(currentPageBlocks, pages.length > 0);
  }

  while (pages.length > 1 && isNonCaretBlankBlock(pages[pages.length - 1])) {
    pages.pop();
  }

  return pages.length > 0 ? pages : [sectionHtml];
}

export interface PaginatedDocumentResult {
  pages: string[];
  manualBreakAfter: boolean[];
}

interface CachedPaginationEntry {
  html: string;
  result: PaginatedDocumentResult;
}

const paginationResultCache = new Map<string, CachedPaginationEntry>();

export function clearUnifiedPaginationCache(): void {
  paginationResultCache.clear();
  lastSandboxStyleHash = '';
}

function fastStringHash(str: string): number {
  let h1 = 0xdeadbeef ^ str.length;
  let h2 = 0x41c6ce57 ^ str.length;
  const len = str.length;
  for (let i = 0; i < len; i++) {
    const ch = str.charCodeAt(i);
    h1 = Math.imul(h1 ^ ch, 2654435761);
    h2 = Math.imul(h2 ^ ch, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return 4294967296 * (2097151 & h2) + (h1 >>> 0);
}

/**
 * Paginates document HTML while tracking which page boundaries correspond to explicit manual breaks
 * (data-manual="true") versus automatic continuous-flow pagination boundaries.
 */
export function calculateUnifiedDocumentPagesWithMeta(
  rawHtml: string,
  metrics: UnifiedPaperMetrics
): PaginatedDocumentResult {
  const html = normalizeHtmlFontFamilies(rawHtml || '');
  if (!html || !html.trim()) {
    return { pages: ['<p><br></p>'], manualBreakAfter: [false] };
  }

  const isTransientCaretProbe = html.includes('data-word-caret');
  const canUseCache = typeof document !== 'undefined' && !isTransientCaretProbe && html.length < 3_000_000;
  const fontsSignature =
    typeof document !== 'undefined' && 'fonts' in document
      ? `${document.fonts.status}:${document.fonts.size}`
      : 'ssr';
  const cacheKey = canUseCache
    ? [
        metrics.printableWidthPx,
        metrics.printableHeightPx,
        metrics.capacity.fontFamily,
        metrics.capacity.fontSizePt,
        metrics.capacity.lineSpacing,
        metrics.capacity.lineHeightPx,
        metrics.capacity.wordSpacingPt,
        metrics.capacity.paragraphSpacingBeforePt,
        metrics.capacity.paragraphSpacingAfterPt,
        metrics.capacity.firstLineIndentCss,
        metrics.capacity.textAlign,
        metrics.capacity.direction,
        fontsSignature,
        html.length,
        fastStringHash(html),
      ].join('::')
    : '';

  if (cacheKey) {
    const hit = paginationResultCache.get(cacheKey);
    if (hit && hit.html === html) {
      // Refresh LRU order
      paginationResultCache.delete(cacheKey);
      paginationResultCache.set(cacheKey, hit);
      return { pages: [...hit.result.pages], manualBreakAfter: [...hit.result.manualBreakAfter] };
    }
  }

  const commitCache = (res: PaginatedDocumentResult): PaginatedDocumentResult => {
    if (cacheKey) {
      if (paginationResultCache.size >= 16) {
        const oldestKey = paginationResultCache.keys().next().value;
        if (oldestKey !== undefined) paginationResultCache.delete(oldestKey);
      }
      paginationResultCache.set(cacheKey, {
        html,
        result: {
          pages: [...res.pages],
          manualBreakAfter: [...res.manualBreakAfter],
        },
      });
    }
    return res;
  };

  const pageBreakRegex = /<div[^>]*class="[^"]*(?:word-page-break|page-break)[^"]*"[^>]*>[\s\S]*?<\/div>|<div[^>]*data-page-break(?:="[^"]*")?[^>]*>[\s\S]*?<\/div>|<div[^>]*data-manual="true"[^>]*>[\s\S]*?<\/div>|<hr[^>]*class="[^"]*(?:word-page-break|manual-page-break|page-break)[^"]*"[^>]*\/?>/gi;

  const hasMeaningfulContent = (htmlContent: string) => {
    if (!htmlContent) return false;
    const stripped = htmlContent.replace(/<[^>]*>/g, '').replace(/&nbsp;/g, ' ').trim();
    const hasMedia = /<(?:img|table|canvas|svg|iframe)\b/i.test(htmlContent);
    const hasCaret = /data-word-caret="1"/i.test(htmlContent);
    return stripped.length > 0 || hasMedia || hasCaret;
  };

  // Walk all matches so non-manual page breaks merge continuously instead of creating isolated slices
  const sections: string[] = [];
  let buffer = '';
  let lastIdx = 0;
  let match: RegExpExecArray | null;

  pageBreakRegex.lastIndex = 0;
  while ((match = pageBreakRegex.exec(html)) !== null) {
    const chunk = html.slice(lastIdx, match.index);
    const dividerTag = match[0];
    const isExplicitManual =
      /data-manual=["']true["']/i.test(dividerTag) ||
      /data-page-break=["']manual["']/i.test(dividerTag) ||
      /manual-page-break/i.test(dividerTag);

    buffer += chunk;
    if (isExplicitManual) {
      sections.push(buffer);
      buffer = '';
    }
    lastIdx = match.index + dividerTag.length;
  }
  buffer += html.slice(lastIdx);
  if (buffer || sections.length === 0) {
    sections.push(buffer);
  }

  if (sections.length === 1) {
    const singleFlow = mergeLinkedFlowHtml(sections[0]);
    const pages = paginateSection(singleFlow, metrics);
    return commitCache({
      pages,
      manualBreakAfter: pages.map(() => false),
    });
  }

  const resultPages: string[] = [];
  const manualBreakAfter: boolean[] = [];

  for (let i = 0; i < sections.length; i++) {
    const rawSec = sections[i];
    const hasExplicitBlockOrContent =
      hasMeaningfulContent(rawSec) ||
      /<(?:p|div|li|h[1-6]|br|hr)\b/i.test(rawSec || '');
    if (i === 0 && !hasExplicitBlockOrContent && sections.length > 1) {
      continue;
    }
    if (i === sections.length - 1 && !hasExplicitBlockOrContent && resultPages.length > 0) {
      continue;
    }
    if (resultPages.length > 0) {
      manualBreakAfter[resultPages.length - 1] = true;
    }
    const sec = rawSec && rawSec.trim().length > 0 ? mergeLinkedFlowHtml(rawSec) : '<p><br></p>';
    const subPages = paginateSection(sec, metrics);
    const safeSub = subPages.length > 0 ? subPages : ['<p><br></p>'];
    for (let s = 0; s < safeSub.length; s++) {
      resultPages.push(safeSub[s]);
      manualBreakAfter.push(false);
    }
  }

  if (resultPages.length === 0) {
    return commitCache({ pages: ['<p><br></p>'], manualBreakAfter: [false] });
  }

  return commitCache({ pages: resultPages, manualBreakAfter });
}

/**
 * Unified document page splitting algorithm
 * Guarantees identical page count and slicing in WordEditor, PrintPreviewModal, PdfExportModal, and PDF Export
 */
export function calculateUnifiedDocumentPages(
  html: string,
  metrics: UnifiedPaperMetrics
): string[] {
  return calculateUnifiedDocumentPagesWithMeta(html, metrics).pages;
}

/**
 * Human-readable Arabic label for paper dimensions
 */
export function formatPaperDimensionsLabel(metrics: UnifiedPaperMetrics): string {
  const orient = metrics.isLandscape ? 'أفقي' : 'عمودي';
  return `${metrics.paperSize} (${metrics.widthMm} × ${metrics.heightMm} مم - ${orient})`;
}

export type ViewMode = 'document' | 'web';

export interface PaperMetrics {
  pageWidthPx: number;
  pageHeightPx: number;
  printableHeightPx: number;
  paddingTopPx: number;
  paddingBottomPx: number;
  viewMode?: ViewMode;
  isIsolatedPages?: boolean;
  capacity: {
    lineHeightPx: number;
    linesPerPage?: number;
  };
}

export interface ReflowContext {
  viewMode: ViewMode;
  showPageBreaks: boolean;
  paperMetrics: PaperMetrics;
  effectiveManualBreaks: boolean[];
  isDeleteOp: boolean;
  forceRepaginate: boolean;
}

/**
 * يعيد ارتفاع الصفحة الفعلي والهوامش بشكل ثابت ومطابق في كلا الوضعين (المستند والويب)
 * وفي وضع الويب يُلغى العزل ويُصبح الارتفاع غير مقيد (POSITIVE_INFINITY) لتدفق حر
 */
export function getUnifiedPageLayout(
  paperMetrics: PaperMetrics,
  viewMode: ViewMode = 'document'
) {
  const effectiveViewMode = paperMetrics.viewMode || viewMode;
  const paddingTopPx = Math.max(0, Math.round(paperMetrics.paddingTopPx));
  const paddingBottomPx = Math.max(0, Math.round(paperMetrics.paddingBottomPx));

  if (effectiveViewMode === 'web') {
    return {
      pageWidthPx: Math.round(paperMetrics.pageWidthPx),
      pageHeightPx: Number.POSITIVE_INFINITY,
      printableHeightPx: Number.POSITIVE_INFINITY,
      paddingTopPx,
      paddingBottomPx,
      isIsolatedPages: false,
    };
  }

  const pageHeightPx = Math.max(200, Math.round(paperMetrics.pageHeightPx));
  const printableHeightPx = Math.max(
    100,
    Math.floor(
      paperMetrics.printableHeightPx || (pageHeightPx - paddingTopPx - paddingBottomPx)
    )
  );

  return {
    pageWidthPx: Math.round(paperMetrics.pageWidthPx),
    pageHeightPx,
    printableHeightPx,
    paddingTopPx,
    paddingBottomPx,
    isIsolatedPages: true,
  };
}

/**
 * تحويل UnifiedPaperMetrics إلى PaperMetrics متوافقة بالكامل
 */
export function toPaperMetrics(metrics: UnifiedPaperMetrics, viewMode?: ViewMode): PaperMetrics {
  return {
    pageWidthPx: metrics.widthPx,
    pageHeightPx: metrics.heightPx,
    printableHeightPx: metrics.printableHeightPx,
    paddingTopPx: metrics.marginsPx.top,
    paddingBottomPx: metrics.marginsPx.bottom,
    viewMode,
    isIsolatedPages: viewMode !== 'web',
    capacity: {
      lineHeightPx: metrics.capacity.lineHeightPx || 20,
      linesPerPage: metrics.capacity.linesPerPage || 44,
    },
  };
}

/**
 * فحص وتنفيذ التدفق الأمامي والعكسي للصفحات بناءً على الارتفاع الموحد
 * دون تعطيل التدفق عند إخفاء فواصل الصفحات أو التبديل إلى وضع الويب.
 */
export function syncPagesReflow(params: {
  pagesEl: HTMLElement[];
  activeIdx: number;
  ctx: ReflowContext;
  measureContentHeight: (el: HTMLElement) => number;
  ensureNextPage: (afterIdx: number) => HTMLElement;
  removeEmptyTrailingPages: () => void;
}) {
  const {
    pagesEl,
    activeIdx,
    ctx,
    measureContentHeight,
    ensureNextPage,
    removeEmptyTrailingPages,
  } = params;

  // إيقاف الترحيل والتقسيم القسري بين الصفحات في syncPagesReflow عند viewMode === 'web'
  if (ctx.viewMode === 'web') {
    return;
  }

  const layout = getUnifiedPageLayout(ctx.paperMetrics);
  const lineHeightPx = Math.max(14, ctx.paperMetrics.capacity.lineHeightPx || 20);
  const safetyPx = Math.max(PAGE_BOTTOM_SAFETY_PX, Math.ceil(lineHeightPx * 0.75));
  const maxAllowedH = Math.max(120, Math.floor(layout.printableHeightPx) - safetyPx);

  // 1. التدفق للأمام: ترحيل الفائض من الصفحة النشطة والصفحات المتأثرة إلى الصفحة التالية
  for (let i = Math.max(0, activeIdx); i < pagesEl.length; i++) {
    const pageEl = pagesEl[i];
    if (!pageEl) continue;

    while (measureContentHeight(pageEl) > maxAllowedH + 1 && pageEl.lastElementChild) {
      const nextPageEl = ensureNextPage(i);
      const overflowingNode = pageEl.lastElementChild;
      nextPageEl.prepend(overflowingNode);
    }
  }

  // 2. التدفق العكسي: سحب المحتوى من الصفحة التالية إلى الصفحة الحالية عند توفر مساحة
  for (let i = 0; i < pagesEl.length - 1; i++) {
    if (ctx.effectiveManualBreaks[i]) continue;

    const currentEl = pagesEl[i];
    const nextEl = pagesEl[i + 1];
    if (!currentEl || !nextEl) continue;

    while (nextEl.firstElementChild) {
      const candidate = nextEl.firstElementChild as HTMLElement;
      const currentH = measureContentHeight(currentEl);
      const candidateH = candidate.offsetHeight || lineHeightPx;
      const hasSpaceForMore = currentH + candidateH <= maxAllowedH + 0.5;

      if (!hasSpaceForMore && !ctx.isDeleteOp && !ctx.forceRepaginate) {
        break;
      }

      if (currentH + candidateH <= maxAllowedH + 0.5) {
        currentEl.append(candidate);
      } else {
        break;
      }
    }
  }

  // 3. تنظيف الصفحات الفارغة في النهاية مع الإبقاء على صفحة واحدة على الأقل
  removeEmptyTrailingPages();
}
