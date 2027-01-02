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
import { isFlowWrapperClass, isProtectedBlockContainer, unwrapPageFlowContainer, stripSpellcheckMarkupFromHtml } from './wordHtmlNormalizer';
import { ensureCustomFontsLoadedForExport } from './customFontsManager';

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
export const ONE_CM_PX = CSS_PX_PER_CM; // Exact 1cm in CSS pixels (96 DPI)
export const STUDIO_SINGLE_ROW_HEIGHT_CM = 1;
export const STUDIO_SINGLE_ROW_HEIGHT_PX = ONE_CM_PX;
export const STUDIO_SINGLE_ROW_HEIGHT_CSS = '1cm';
export const PT_PER_MM = 72 / 25.4;     // ~2.834645669 pt/mm
export const PT_TO_PX = 96 / 72;        // ~1.333333333 px/pt

/**
 * Default surrounding safety frame around the A4 sheet inside the editor scroll container (0.5cm on all sides).
 * Strictly visual viewport padding — never alters physical A4 print/PDF dimensions (210mm × 297mm).
 */
export const DEFAULT_VIEWPORT_SAFETY_PADDING_CM = 0.5;
export const DEFAULT_VIEWPORT_SAFETY_PADDING_CSS = '0.5cm';
export const DEFAULT_VIEWPORT_SAFETY_PADDING_PX =
  Math.round(DEFAULT_VIEWPORT_SAFETY_PADDING_CM * CSS_PX_PER_CM * 100) / 100;

export interface EditorViewportMetrics {
  safetyPaddingCm: number;
  safetyPaddingCss: string;
  safetyPaddingPx: number;
  scaledPageWidthMm: number;
  scaledPageWidthCss: string;
  scaledPageWidthPx: number;
  scaledPageHeightPx: number;
  requiresHorizontalScroll: boolean;
  shouldCenterHorizontally: boolean;
  fitWidthScale?: number;
}

/**
 * Computes scroll-container centering & overflow metrics for a given zoom scale and viewport width.
 * Leaves reference A4 (210mm × 297mm) layout/print/PDF dimensions strictly unchanged.
 */
export function computeEditorViewportMetrics(
  metrics: UnifiedPaperMetrics,
  scale: number,
  containerWidthPx?: number
): EditorViewportMetrics {
  const safeScale = Number.isFinite(scale) && scale > 0 ? scale : 1;
  const safetyPaddingPx = DEFAULT_VIEWPORT_SAFETY_PADDING_PX;
  const scaledPageWidthMm = Math.round(metrics.widthMm * safeScale * 1000) / 1000;
  const scaledPageWidthCss = safeScale === 1 ? `${metrics.widthMm}mm` : `${scaledPageWidthMm}mm`;
  const scaledPageWidthPx = Math.round(metrics.widthPx * safeScale * 100) / 100;
  const scaledPageHeightPx = Math.round(metrics.heightPx * safeScale * 100) / 100;

  let requiresHorizontalScroll = false;
  let fitWidthScale: number | undefined;
  if (typeof containerWidthPx === 'number' && containerWidthPx > 0) {
    const requiredTotalWidth = scaledPageWidthPx + safetyPaddingPx * 2;
    requiresHorizontalScroll = containerWidthPx + 0.5 < requiredTotalWidth;
    const availableW = Math.max(80, containerWidthPx - safetyPaddingPx * 2);
    fitWidthScale = Math.min(2, Math.max(0.4, Math.round((availableW / metrics.widthPx) * 100) / 100));
  }

  return {
    safetyPaddingCm: DEFAULT_VIEWPORT_SAFETY_PADDING_CM,
    safetyPaddingCss: DEFAULT_VIEWPORT_SAFETY_PADDING_CSS,
    safetyPaddingPx,
    scaledPageWidthMm,
    scaledPageWidthCss,
    scaledPageWidthPx,
    scaledPageHeightPx,
    requiresHorizontalScroll,
    shouldCenterHorizontally: !requiresHorizontalScroll,
    fitWidthScale,
  };
}

/**
 * Computes standard margins in centimeters
 */
export function getUnifiedMarginsCm(
  marginsPreset?: string,
  customMargins?: Partial<UnifiedMargins>
): UnifiedMargins {
  if (marginsPreset === 'custom' && customMargins) {
    const parseMargin = (val: unknown, fallback = 0.5) => {
      const n = Number(val);
      return Number.isFinite(n) ? Math.max(0.0, n) : fallback;
    };
    return {
      top: parseMargin(customMargins.top, 0.5),
      bottom: parseMargin(customMargins.bottom, 0.5),
      left: parseMargin(customMargins.left, 0.5),
      right: parseMargin(customMargins.right, 0.5),
    };
  }
  if (marginsPreset && (marginsPreset.includes('cm') || !isNaN(Number(marginsPreset)))) {
    const parsed = parseFloat(marginsPreset);
    const val = Number.isFinite(parsed) ? Math.max(0.0, parsed) : 0.5;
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
      return { top: 0.5, bottom: 0.5, left: 0.5, right: 0.5 };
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
  fontWeight?: string;
  wordSpacing?: number;
  wordSpacingUnit?: 'px' | 'em' | 'pt';
  letterSpacing?: number;
  letterSpacingUnit?: 'px' | 'em';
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
    fontWeight: string;
    wordSpacingPt: number;
    wordSpacingUnit: 'px' | 'em' | 'pt';
    wordSpacingCss: string;
    letterSpacing: number;
    letterSpacingUnit: 'px' | 'em';
    letterSpacingCss: string;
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
    const availableW = Math.max(80, params.containerWidth - DEFAULT_VIEWPORT_SAFETY_PADDING_PX * 2); // subtract 0.5cm padding on both sides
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
        top: hasMtb ? mtb! : (params.customMargins?.top ?? 0.5),
        bottom: hasMtb ? mtb! : (params.customMargins?.bottom ?? 0.5),
        left: hasMlr ? mlr! : (params.customMargins?.left ?? 0.5),
        right: hasMlr ? mlr! : (params.customMargins?.right ?? 0.5),
      }
    : params.customMargins;

  const marginsCm = getUnifiedMarginsCm(effectiveMarginsPreset, effectiveCustomMargins);
  const marginsPx = {
    top: Math.round(marginsCm.top * CSS_PX_PER_CM),
    bottom: Math.round(marginsCm.bottom * CSS_PX_PER_CM),
    left: Math.round(marginsCm.left * CSS_PX_PER_CM),
    right: Math.round(marginsCm.right * CSS_PX_PER_CM),
  };

  // Header, Footer and Body Padding matching WordEditor 1:1 without hidden bottom/top inflation
  const showHeader = params.showHeader !== false;
  const showFooter = params.showFooter !== false;
  const showBorders = Boolean(params.showBorders);

  const headerHeightCm = showHeader
    ? (typeof params.headerHeightCm === 'number' ? Math.max(0.55, params.headerHeightCm) : Math.max(0.65, Math.min(1.4, marginsCm.top * 0.55)))
    : 0;
  const footerHeightCm = showFooter
    ? (typeof params.footerHeightCm === 'number' ? Math.max(0.45, params.footerHeightCm) : Math.max(0.5, Math.min(1.2, marginsCm.bottom * 0.5)))
    : 0;

  const headerHeightPx = Math.round(headerHeightCm * CSS_PX_PER_CM);
  const footerHeightPx = Math.round(footerHeightCm * CSS_PX_PER_CM);

  const bodyPaddingTopCm = showHeader
    ? Math.max(0.1, marginsCm.top - headerHeightCm)
    : marginsCm.top;
  const bodyPaddingBottomCm = showFooter
    ? Math.max(0.1, marginsCm.bottom - footerHeightCm)
    : marginsCm.bottom;

  const bodyPaddingTopPx = Math.round(bodyPaddingTopCm * CSS_PX_PER_CM);
  const bodyPaddingBottomPx = Math.round(bodyPaddingBottomCm * CSS_PX_PER_CM);

  const totalTopReservedCm = headerHeightCm + bodyPaddingTopCm;
  const totalBottomReservedCm = footerHeightCm + bodyPaddingBottomCm;
  const totalTopReservedPx = headerHeightPx + bodyPaddingTopPx;
  const totalBottomReservedPx = footerHeightPx + bodyPaddingBottomPx;

  const printableWidthCm = Math.max(2, Math.round((widthCm - marginsCm.left - marginsCm.right) * 100) / 100);
  const printableHeightCm = Math.max(3, Math.round((heightCm - totalTopReservedCm - totalBottomReservedCm) * 100) / 100);

  const printableWidthPx = Math.max(100, widthPx - marginsPx.left - marginsPx.right);
  const printableHeightPx = Math.max(150, heightPx - totalTopReservedPx - totalBottomReservedPx);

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
  const fontWeight = params.fontWeight ? String(params.fontWeight) : '400';
  const rawWordSpacing = Number.isFinite(Number(params.wordSpacing)) ? Number(params.wordSpacing) : 0;
  const wordSpacingUnit: 'px' | 'em' | 'pt' =
    params.wordSpacingUnit === 'em' || params.wordSpacingUnit === 'pt' || params.wordSpacingUnit === 'px'
      ? params.wordSpacingUnit
      : rawWordSpacing !== 0
      ? 'pt'
      : 'px';
  const rawWordSpacingPt =
    wordSpacingUnit === 'pt'
      ? rawWordSpacing
      : wordSpacingUnit === 'em'
      ? Math.round(rawWordSpacing * ptSize * 100) / 100
      : Math.round(((rawWordSpacing * 72) / 96) * 100) / 100;
  const wordSpacingPt = hwProfile.isHandwriting
    ? Math.max(rawWordSpacingPt, hwProfile.minWordSpacingPt)
    : rawWordSpacingPt;
  const wordSpacingCss =
    hwProfile.isHandwriting && rawWordSpacingPt < hwProfile.minWordSpacingPt
      ? `${hwProfile.minWordSpacingPt}pt`
      : rawWordSpacing === 0
      ? '0px'
      : `${rawWordSpacing}${wordSpacingUnit}`;

  const direction: 'rtl' | 'ltr' = params.direction === 'ltr' ? 'ltr' : 'rtl';
  const letterSpacing = Number.isFinite(Number(params.letterSpacing)) ? Number(params.letterSpacing) : 0;
  const letterSpacingUnit: 'px' | 'em' = params.letterSpacingUnit === 'em' ? 'em' : 'px';
  const letterSpacingCss = letterSpacing === 0 ? '0px' : `${letterSpacing}${letterSpacingUnit}`;

  const paragraphSpacingBeforePt = params.paragraphSpacingBefore ?? 0;
  const paragraphSpacingAfterPt = params.paragraphSpacingAfter ?? 2;
  const rawIndent = params.firstLineIndent ?? 0;
  const firstLineIndentCss = rawIndent <= 5 && rawIndent > 0 ? `${rawIndent}cm` : `${rawIndent}pt`;
  const textAlign = params.textAlign || 'right';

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
      fontWeight,
      wordSpacingPt,
      wordSpacingUnit,
      wordSpacingCss,
      letterSpacing,
      letterSpacingUnit,
      letterSpacingCss,
      paragraphSpacingBeforePt,
      paragraphSpacingAfterPt,
      firstLineIndentCss,
      textAlign,
      direction,
    },
  };
}

/**
 * Computes the single authoritative usable body height inside a page in CSS pixels,
 * unifying physical cm dimensions and line-height diacritic safety buffer across
 * pagination, live overflow guards, and reflow sync.
 */
export function getUsablePageContentHeightPx(metrics: UnifiedPaperMetrics): number {
  const exactPhysicalHeightPx =
    metrics.printableHeightCm > 0
      ? metrics.printableHeightCm * CSS_PX_PER_CM
      : metrics.printableHeightPx;
  const effectiveBase = Math.min(metrics.printableHeightPx, exactPhysicalHeightPx);
  // هامش أمان دقيق لا يسرق ارتفاع سطر كامل أسفل الصفحة لأن التشكيل وحروف النزول تستفيد من paddingBottom الفعلي
  const safetyBufferPx = metrics.marginsCm.bottom < 0.15 ? 4 : 2;
  return Math.max(120, Math.floor(effectiveBase) - safetyBufferPx);
}

export const WORD_EDITOR_FLUSH_SYNC_EVENT = 'office-word-flush-sync';

export function flushWordEditorLiveDomSync(): void {
  if (typeof window === 'undefined') return;
  try {
    window.dispatchEvent(new CustomEvent(WORD_EDITOR_FLUSH_SYNC_EVENT));
  } catch {}
}

export interface ReferenceA4LayoutSpec {
  widthMm: number;
  heightMm: number;
  widthCss: string;
  heightCss: string;
  printableWidthMm: number;
  printableWidthCss: string;
  bodyHeightCss: string;
  headerHeightCss: string;
  footerHeightCss: string;
  paddingTopCss: string;
  paddingBottomCss: string;
  paddingLeftCss: string;
  paddingRightCss: string;
  fontFamily: string;
  fontWeight: string;
  fontSizePt: number;
  lineSpacing: number;
  firstLineIndentCss: string;
  letterSpacingCss: string;
  wordSpacingCss: string;
  direction: 'rtl' | 'ltr';
  textAlign: string;
}

/**
 * Single Source of Truth for physical A4 (or active paper) page geometry & typography
 * shared identically by WordEditor, PrintPreviewModal, PdfPreviewModal, PrintHandler, and PDF Export.
 */
export function buildReferenceA4LayoutSpec(metrics: UnifiedPaperMetrics): ReferenceA4LayoutSpec {
  const printableWidthMm = Math.max(
    20,
    Math.round((metrics.widthMm - (metrics.marginsCm.left + metrics.marginsCm.right) * 10) * 1000) / 1000
  );
  const direction = metrics.capacity.direction;
  return {
    widthMm: metrics.widthMm,
    heightMm: metrics.heightMm,
    widthCss: `${metrics.widthMm}mm`,
    heightCss: `${metrics.heightMm}mm`,
    printableWidthMm,
    printableWidthCss: `${printableWidthMm}mm`,
    bodyHeightCss: `calc(${metrics.heightMm}mm - ${metrics.headerHeightCm + metrics.footerHeightCm}cm)`,
    headerHeightCss: `${metrics.headerHeightCm}cm`,
    footerHeightCss: `${metrics.footerHeightCm}cm`,
    paddingTopCss: `${metrics.bodyPaddingTopCm}cm`,
    paddingBottomCss: `${metrics.bodyPaddingBottomCm}cm`,
    paddingLeftCss: `${metrics.marginsCm.left}cm`,
    paddingRightCss: `${metrics.marginsCm.right}cm`,
    fontFamily: metrics.capacity.fontFamily,
    fontWeight: metrics.capacity.fontWeight,
    fontSizePt: metrics.capacity.fontSizePt,
    lineSpacing: metrics.capacity.lineSpacing,
    firstLineIndentCss: metrics.capacity.firstLineIndentCss,
    letterSpacingCss: metrics.capacity.letterSpacingCss,
    wordSpacingCss: metrics.capacity.wordSpacingCss,
    direction,
    textAlign: metrics.capacity.textAlign,
  };
}

/**
 * Generates exact 1:1 @page rule with margin: 0 (e.g. `@page { size: A4 portrait; margin: 0; }`)
 */
export function buildUnifiedAtPageCss(metrics: UnifiedPaperMetrics): string {
  const orientation = metrics.orientation === 'landscape' ? 'landscape' : 'portrait';
  const namedCssSizes = new Set<SupportedPaperKey>(['A4', 'A3', 'A5', 'Letter', 'Legal']);
  const sizeExpr = namedCssSizes.has(metrics.paperSize)
    ? `${metrics.paperSize} ${orientation}`
    : `${metrics.widthMm}mm ${metrics.heightMm}mm`;
  return `@page { size: ${sizeExpr}; margin: 0; }`;
}

export function resolveWordEffectiveHeaderFooter(
  doc?: Partial<WordDocumentState> | null,
  overrides?: { showHeader?: boolean; showFooter?: boolean }
): { showHeader: boolean; showFooter: boolean } {
  const showHeader =
    overrides?.showHeader !== undefined
      ? overrides.showHeader
      : doc?.showHeader !== false;

  const showFooter =
    overrides?.showFooter !== undefined
      ? overrides.showFooter
      : doc?.showFooter !== false;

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
  const effectiveMargins = hasExplicitMarginsOverride ? overrides!.margins : (doc?.margins || 'minimum');
  const effectiveCustomMargins = overrides?.customMargins || doc?.customMargins;
  const overridesMatchDocPreset =
    hasExplicitMarginsOverride && overrides!.margins === doc?.margins;
  const shouldUseEdgeSpacing =
    hasExplicitEdgeOverride ||
    ((!hasExplicitMarginsOverride || overridesMatchDocPreset) && !hasExplicitCustomOverride) ||
    (effectiveMargins === 'custom' && !hasExplicitCustomOverride);

  const rawBorderStyle = String(doc?.borderStyle || doc?.pageBorderStyle || 'none').trim() || 'none';
  const rawBorderArt = String(doc?.pageBorderArt || 'none').trim() || 'none';
  const borderSides = doc?.pageBorderSides;
  const anyBorderSideEnabled = !borderSides || borderSides.top !== false || borderSides.bottom !== false || borderSides.right !== false || borderSides.left !== false;
  const showBorders =
    overrides?.showBorders !== undefined
      ? overrides.showBorders
      : Boolean(doc?.showBorders && (rawBorderStyle !== 'none' || rawBorderArt !== 'none') && anyBorderSideEnabled);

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
    fontWeight: overrides?.fontWeight ?? doc?.fontWeight ?? (doc?.isBold ? '700' : '400'),
    wordSpacing: overrides?.wordSpacing ?? doc?.wordSpacing ?? 0,
    wordSpacingUnit:
      overrides?.wordSpacingUnit ??
      doc?.wordSpacingUnit ??
      ((overrides?.wordSpacing ?? doc?.wordSpacing ?? 0) !== 0 ? 'pt' : 'px'),
    letterSpacing: overrides?.letterSpacing ?? doc?.letterSpacing ?? 0,
    letterSpacingUnit: overrides?.letterSpacingUnit ?? doc?.letterSpacingUnit ?? 'px',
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
      : (doc?.margins || 'minimum');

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

const loadedFontFamiliesCache = new Set<string>();

export async function ensureDocumentFontsLoaded(
  fontNames: string[] = [],
  timeoutMs: number = 350
): Promise<void> {
  if (typeof document === 'undefined') return;
  try {
    const fontSet = (document as any).fonts as FontFaceSet | undefined;
    if (fontSet) {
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

      const missingTargets = Array.from(targets).filter((name) => !loadedFontFamiliesCache.has(name.toLowerCase()));
      if (missingTargets.length === 0 || fontSet.status === 'loaded') {
        return;
      }

      const loadPromises: Promise<any>[] = [];
      if (typeof fontSet.load === 'function') {
        missingTargets.slice(0, 4).forEach((fontName) => {
          loadPromises.push(fontSet.load(`400 14pt "${fontName}"`).catch(() => {}));
          loadPromises.push(fontSet.load(`700 14pt "${fontName}"`).catch(() => {}));
        });
      }
      await Promise.race([
        Promise.all(loadPromises),
        new Promise((resolve) => setTimeout(resolve, Math.min(timeoutMs, 400))),
      ]);
      missingTargets.forEach((fontName) => loadedFontFamiliesCache.add(fontName.toLowerCase()));
    }
    // Always verify any user-installed custom fonts referenced by the document are registered & loaded
    await ensureCustomFontsLoadedForExport(fontNames).catch(() => {});
  } catch {}
}

const PDF_RTL_ARABIC_CHAR_REGEX = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;

/**
 * Enforces explicit RTL direction & unicode-bidi: isolate on the PDF/Print root container,
 * paragraphs, numbered lines, lists, headings, shape text boxes, and inline badges so Arabic numerals
 * and bullet/numbered items remain anchored on the right identically to the Word Editor and Preview.
 */
export function enforcePdfExportRtlAndAlignment(
  rootEl: HTMLElement | null | undefined,
  defaultDir: 'rtl' | 'ltr' = 'rtl',
  defaultTextAlign?: string
): void {
  if (!rootEl || typeof rootEl.querySelectorAll !== 'function') return;
  const resolvedRootDir: 'rtl' | 'ltr' = defaultDir === 'ltr' ? 'ltr' : 'rtl';
  const rootExplicitDir = (rootEl.getAttribute('dir') || rootEl.style.direction || '').toLowerCase();
  const effectiveRootDir: 'rtl' | 'ltr' =
    rootExplicitDir === 'ltr' ? 'ltr' : rootExplicitDir === 'rtl' ? 'rtl' : resolvedRootDir;

  rootEl.setAttribute('dir', effectiveRootDir);
  rootEl.style.direction = effectiveRootDir;
  rootEl.style.unicodeBidi = 'isolate';
  if (!rootEl.style.textAlign) {
    rootEl.style.textAlign = defaultTextAlign || (effectiveRootDir === 'ltr' ? 'left' : 'right');
  }

  const resolveExplicitAlign = (el: HTMLElement): string => {
    const inlineAlign = (el.style.textAlign || '').trim().toLowerCase();
    if (inlineAlign) return inlineAlign;
    const attrAlign = (el.getAttribute('align') || '').trim().toLowerCase();
    if (attrAlign) return attrAlign;
    return '';
  };

  const rootHasArabic = PDF_RTL_ARABIC_CHAR_REGEX.test(rootEl.textContent || '');

  const resolveListDir = (listEl: HTMLElement): 'rtl' | 'ltr' => {
    const explicitMarker = (listEl.getAttribute('data-explicit-dir') || '').trim().toLowerCase();
    if (explicitMarker === 'ltr') return 'ltr';
    if (explicitMarker === 'rtl') return 'rtl';
    const txt = (listEl.textContent || '').trim();
    if (PDF_RTL_ARABIC_CHAR_REGEX.test(txt)) return 'rtl';
    if (effectiveRootDir === 'rtl') {
      const ownDir = (listEl.getAttribute('dir') || '').trim().toLowerCase();
      if (ownDir === 'ltr' && !rootHasArabic && /[A-Za-z]/.test(txt)) {
        return 'ltr';
      }
      return 'rtl';
    }
    return effectiveRootDir;
  };

  const resolveEffectiveDir = (el: HTMLElement): 'rtl' | 'ltr' => {
    const tagName = el.tagName.toLowerCase();
    if (tagName === 'ol' || tagName === 'ul') {
      return resolveListDir(el);
    }
    if (tagName === 'li') {
      const parentList = el.closest('ol, ul') as HTMLElement | null;
      if (parentList && rootEl.contains(parentList)) {
        return resolveListDir(parentList);
      }
    }
    const ownDir = (el.getAttribute('dir') || el.style.direction || '').trim().toLowerCase();
    if (ownDir === 'ltr' || ownDir === 'rtl') return ownDir;
    const ancestor = el.parentElement?.closest('[dir="ltr"], [dir="rtl"]') as HTMLElement | null;
    if (ancestor && rootEl.contains(ancestor)) {
      const ancDir = (ancestor.getAttribute('dir') || '').trim().toLowerCase();
      if (ancDir === 'ltr' || ancDir === 'rtl') return ancDir;
    }
    if (ownDir === 'auto') {
      const txt = (el.textContent || '').trim();
      if (txt && !PDF_RTL_ARABIC_CHAR_REGEX.test(txt) && /[A-Za-z]/.test(txt)) {
        return 'ltr';
      }
    }
    return effectiveRootDir;
  };

  const blocks = rootEl.querySelectorAll<HTMLElement>(
    'p, h1, h2, h3, h4, h5, h6, li, ol, ul, blockquote, pre, td, th, .word-shape-text, [dir="auto"]'
  );
  blocks.forEach((el) => {
    const rawTag = el.tagName.toLowerCase();
    const effectiveDir = resolveEffectiveDir(el);
    const explicitAlign = resolveExplicitAlign(el);

    const existingUnicodeBidi = (el.style.unicodeBidi || '').trim().toLowerCase();
    el.setAttribute('dir', effectiveDir);
    el.style.direction = effectiveDir;
    if (existingUnicodeBidi !== 'plaintext') {
      el.style.unicodeBidi = 'isolate';
    }

    if (rawTag === 'ul' || rawTag === 'ol') {
      el.style.listStylePosition = 'outside';
      if (effectiveDir === 'rtl') {
        const curPadR = parseFloat(el.style.paddingRight || '0') || 0;
        el.style.paddingRight = `${Math.min(72, Math.max(24, curPadR))}px`;
        el.style.paddingLeft = '0';
        el.style.marginLeft = '0';
        if (!el.style.marginRight) el.style.marginRight = '0';
      } else {
        const curPadL = parseFloat(el.style.paddingLeft || '0') || 0;
        el.style.paddingLeft = `${Math.min(72, Math.max(24, curPadL))}px`;
        el.style.paddingRight = '0';
        el.style.marginRight = '0';
        if (!el.style.marginLeft) el.style.marginLeft = '0';
      }
      if (explicitAlign && !(effectiveDir === 'rtl' && explicitAlign === 'left' && el.getAttribute('data-align-mode') !== 'left')) {
        el.style.textAlign = explicitAlign;
      } else {
        el.style.textAlign = effectiveDir === 'rtl' ? 'right' : 'left';
      }
    } else if (rawTag === 'li') {
      el.style.listStylePosition = 'outside';
      if (effectiveDir === 'rtl') {
        el.style.paddingLeft = '0';
        el.style.marginLeft = '0';
      } else {
        el.style.paddingRight = '0';
        el.style.marginRight = '0';
      }
      if (explicitAlign && !(effectiveDir === 'rtl' && explicitAlign === 'left' && el.getAttribute('data-align-mode') !== 'left')) {
        el.style.textAlign = explicitAlign;
      } else {
        el.style.textAlign = effectiveDir === 'rtl' ? 'right' : (defaultTextAlign || 'left');
      }
    } else if (explicitAlign) {
      el.style.textAlign = explicitAlign;
      if (explicitAlign === 'center') {
        el.style.setProperty('text-align-last', 'center');
        el.style.setProperty('text-indent', '0px');
      } else if (explicitAlign === 'left' || explicitAlign === 'right') {
        el.style.setProperty('text-align-last', explicitAlign);
      }
    } else if (rawTag !== 'td' && rawTag !== 'th') {
      if (effectiveDir !== effectiveRootDir) {
        el.style.textAlign = effectiveDir === 'ltr' ? 'left' : 'right';
      } else if (!el.style.textAlign && defaultTextAlign && rawTag === 'p') {
        el.style.textAlign = defaultTextAlign;
      }
    }
  });

  rootEl.querySelectorAll<HTMLElement>('span, mark, code, a').forEach((inlineEl) => {
    if (inlineEl.classList.contains('spellcheck-error') || inlineEl.hasAttribute('data-spellcheck-error')) {
      return;
    }
    const ownDir = (inlineEl.getAttribute('dir') || '').trim().toLowerCase();
    if (ownDir === 'auto') {
      inlineEl.setAttribute('dir', resolveEffectiveDir(inlineEl));
    }
    const existingBidi = (inlineEl.style.unicodeBidi || '').trim().toLowerCase();
    if (!existingBidi && (ownDir === 'rtl' || ownDir === 'ltr' || inlineEl.tagName === 'A' || inlineEl.hasAttribute('data-inline-border'))) {
      inlineEl.style.unicodeBidi = 'isolate';
    }
  });
}

const ARABIC_INDIC_DIGITS = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];

export const ARABIC_ABJAD_LETTERS = [
  'أ', 'ب', 'ج', 'د', 'هـ', 'و', 'ز', 'ح', 'ط', 'ي',
  'ك', 'ل', 'م', 'ن', 'س', 'ع', 'ف', 'ص', 'ق', 'ر',
  'ش', 'ت', 'ث', 'خ', 'ذ', 'ض', 'ظ', 'غ',
];

export const ARABIC_LEGAL_ORDINALS = [
  'أولاً:', 'ثانياً:', 'ثالثاً:', 'رابعاً:', 'خامساً:',
  'سادساً:', 'سابعاً:', 'ثامناً:', 'تاسعاً:', 'عاشراً:',
  'حادي عشر:', 'ثاني عشر:', 'ثالث عشر:', 'رابع عشر:', 'خامس عشر:',
  'سادس عشر:', 'سابع عشر:', 'ثامن عشر:', 'تاسع عشر:', 'عشرون:',
];

export function toArabicIndicDigits(num: number): string {
  return String(num)
    .split('')
    .map((ch) => {
      const code = ch.charCodeAt(0) - 48;
      return code >= 0 && code <= 9 ? ARABIC_INDIC_DIGITS[code] : ch;
    })
    .join('');
}

export function toArabicAbjadCounter(num: number): string {
  if (!Number.isFinite(num) || num <= 0) return String(num);
  const idx = Math.floor(num) - 1;
  if (idx < ARABIC_ABJAD_LETTERS.length) {
    return ARABIC_ABJAD_LETTERS[idx];
  }
  return toArabicIndicDigits(num);
}

export function toAlphabeticCounter(num: number, uppercase: boolean): string {
  if (num <= 0) return String(num);
  let n = num;
  let result = '';
  while (n > 0) {
    n -= 1;
    const ch = String.fromCharCode(97 + (n % 26));
    result = ch + result;
    n = Math.floor(n / 26);
  }
  return uppercase ? result.toUpperCase() : result;
}

export function toRomanCounter(num: number, uppercase: boolean): string {
  if (num <= 0 || num >= 4000) return String(num);
  const table: Array<[number, string]> = [
    [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'],
    [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'],
    [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i'],
  ];
  let rem = num;
  let out = '';
  for (const [val, sym] of table) {
    while (rem >= val) {
      out += sym;
      rem -= val;
    }
  }
  return uppercase ? out.toUpperCase() : out;
}

export function formatNumberingCounter(num: number, styleId: string): string {
  const key = (styleId || 'decimal').trim().toLowerCase();
  if (key === 'decimal-parentheses') {
    return `(${num})`;
  }
  if (key === 'decimal-comma') {
    return `${num},`;
  }
  if (key === 'arabic-indic') {
    return `${toArabicIndicDigits(num)}.`;
  }
  if (key === 'arabic-abjad') {
    return `${toArabicAbjadCounter(num)}،`;
  }
  if (key === 'decimal-leading-zero') {
    const abs = Math.abs(num);
    const padded = abs < 10 ? `0${abs}` : String(abs);
    return `${num < 0 ? `-${padded}` : padded}.`;
  }
  if (key === 'lower-alpha' || key === 'lower-latin') {
    return `${toAlphabeticCounter(num, false)}.`;
  }
  if (key === 'upper-alpha' || key === 'upper-latin') {
    return `${toAlphabeticCounter(num, true)}.`;
  }
  if (key === 'lower-roman') {
    return `${toRomanCounter(num, false)}.`;
  }
  if (key === 'upper-roman') {
    return `${toRomanCounter(num, true)}.`;
  }
  if (key === 'legal-ordinal') {
    const idx = Math.floor(num) - 1;
    if (idx >= 0 && idx < ARABIC_LEGAL_ORDINALS.length) {
      return ARABIC_LEGAL_ORDINALS[idx];
    }
    return `البند ${toArabicIndicDigits(num)}:`;
  }
  return `${num}.`;
}

function formatPdfExplicitListMarkerText(
  tagName: 'ol' | 'ul',
  index: number,
  rawListStyleType: string,
  numberingStyleAttr: string,
  htmlTypeAttr: string,
  bulletCharAttr?: string
): string {
  const styleKey = (rawListStyleType || '').trim().toLowerCase();
  const numStyle = (numberingStyleAttr || '').trim().toLowerCase();
  const typeAttr = (htmlTypeAttr || '').trim();
  const customBullet = (bulletCharAttr || '').trim();

  if (tagName === 'ul') {
    if (customBullet && customBullet !== 'none') return customBullet;
    if (styleKey === 'none') return '';
    if (styleKey === 'circle' || typeAttr.toLowerCase() === 'circle') return '◦';
    if (styleKey === 'square' || typeAttr.toLowerCase() === 'square') return '▪';
    return '•';
  }

  if (styleKey === 'none' && numStyle === 'none') return '';

  const effective = numStyle || (styleKey !== 'none' ? styleKey : '') || (
    typeAttr === 'a' ? 'lower-alpha' :
    typeAttr === 'A' ? 'upper-alpha' :
    typeAttr === 'i' ? 'lower-roman' :
    typeAttr === 'I' ? 'upper-roman' :
    'decimal'
  );

  if (effective === 'none') return '';
  return formatNumberingCounter(index, effective);
}

export const PDF_CLONE_EXPLICIT_LIST_MARKERS_CSS = `
  .print-worksheet-content ul,
  .print-worksheet-content ol,
  .print-worksheet-content li,
  .preview-word-content ul,
  .preview-word-content ol,
  .preview-word-content li,
  .pdf-preview-word-content ul,
  .pdf-preview-word-content ol,
  .pdf-preview-word-content li,
  .pdf-word-content ul,
  .pdf-word-content ol,
  .pdf-word-content li {
    list-style: none !important;
    list-style-type: none !important;
    list-style-image: none !important;
  }
  .print-worksheet-content ul[data-bullet-char] > li::before,
  .preview-word-content ul[data-bullet-char] > li::before,
  .pdf-preview-word-content ul[data-bullet-char] > li::before,
  .pdf-word-content ul[data-bullet-char] > li::before {
    content: none !important;
    display: none !important;
  }
  .print-worksheet-content ul:not([data-explicit-dir="ltr"]),
  .print-worksheet-content ol:not([data-explicit-dir="ltr"]),
  .preview-word-content ul:not([data-explicit-dir="ltr"]),
  .preview-word-content ol:not([data-explicit-dir="ltr"]),
  .pdf-preview-word-content ul:not([data-explicit-dir="ltr"]),
  .pdf-preview-word-content ol:not([data-explicit-dir="ltr"]),
  .pdf-word-content ul:not([data-explicit-dir="ltr"]),
  .pdf-word-content ol:not([data-explicit-dir="ltr"]) {
    direction: rtl !important;
    text-align: right !important;
    padding-right: 16px;
    padding-left: 0 !important;
    margin-left: 0 !important;
    unicode-bidi: isolate !important;
  }
  .print-worksheet-content li:not([data-explicit-dir="ltr"]),
  .preview-word-content li:not([data-explicit-dir="ltr"]),
  .pdf-preview-word-content li:not([data-explicit-dir="ltr"]),
  .pdf-word-content li:not([data-explicit-dir="ltr"]) {
    display: block !important;
    direction: rtl !important;
    text-align: right !important;
    padding-right: 0 !important;
    padding-left: 0 !important;
    margin-left: 0 !important;
    text-indent: 0 !important;
    unicode-bidi: isolate !important;
  }
  .print-worksheet-content li[data-explicit-dir="ltr"],
  .preview-word-content li[data-explicit-dir="ltr"],
  .pdf-preview-word-content li[data-explicit-dir="ltr"],
  .pdf-word-content li[data-explicit-dir="ltr"] {
    display: block !important;
    padding-left: 0 !important;
    padding-right: 0 !important;
    text-indent: 0 !important;
  }
  .print-worksheet-content li::marker,
  .print-worksheet-content ul::marker,
  .print-worksheet-content ol::marker,
  .preview-word-content li::marker,
  .preview-word-content ul::marker,
  .preview-word-content ol::marker,
  .pdf-preview-word-content li::marker,
  .pdf-preview-word-content ul::marker,
  .pdf-preview-word-content ol::marker,
  .pdf-word-content li::marker,
  .pdf-word-content ul::marker,
  .pdf-word-content ol::marker {
    content: none !important;
    display: none !important;
  }
  .print-worksheet-content li > p,
  .print-worksheet-content li > div,
  .preview-word-content li > p,
  .preview-word-content li > div,
  .pdf-preview-word-content li > p,
  .pdf-preview-word-content li > div,
  .pdf-word-content li > p,
  .pdf-word-content li > div {
    text-indent: 0 !important;
    padding-right: 0 !important;
    padding-left: 0 !important;
    margin-top: 0 !important;
  }
  [data-pdf-list-marker="1"] {
    display: inline-block !important;
    margin-left: 6px !important;
    margin-right: 0 !important;
    font-weight: inherit !important;
    unicode-bidi: isolate !important;
  }
`;

/**
 * Cloned-DOM-only pass for PDF generation:
 * Replaces CSS ::marker bullets and numbers (which jump to the left in PDF rasterizers under RTL)
 * with explicit inline-block <span data-pdf-list-marker="1" dir="rtl"> elements anchored on the right,
 * and enforces strict RTL + right padding/alignment on lists and content blocks without touching Editor or Preview.
 */
export function transformPdfCloneListsToExplicitRtlMarkers(
  contentRootEl: HTMLElement | null | undefined,
  defaultDir: 'rtl' | 'ltr' = 'rtl'
): void {
  if (!contentRootEl || typeof contentRootEl.querySelectorAll !== 'function') return;
  const ownerDoc = contentRootEl.ownerDocument || (typeof document !== 'undefined' ? document : null);
  if (!ownerDoc) return;

  const rootDir: 'rtl' | 'ltr' =
    (contentRootEl.getAttribute('dir') || contentRootEl.style.direction || defaultDir).toLowerCase() === 'ltr'
      ? 'ltr'
      : 'rtl';

  // Ensure paragraphs and content divs inside the PDF content container never retain accidental LTR or left padding
  contentRootEl.querySelectorAll<HTMLElement>('p, div').forEach((blockEl) => {
    if (
      blockEl.matches(
        '[data-word-image-wrapper], [data-word-shape], .word-shape-wrapper, .word-shape-visual, .word-shape-text, [data-word-shape-layer], .word-page-break, .page-break'
      ) ||
      blockEl.closest('[data-word-image-wrapper], [data-word-shape], .word-shape-wrapper')
    ) {
      return;
    }

    const explicitDirAttr = (blockEl.getAttribute('data-explicit-dir') || blockEl.getAttribute('dir') || '').trim().toLowerCase();
    const isExplicitLtr = explicitDirAttr === 'ltr';
    if (!isExplicitLtr && rootDir === 'rtl') {
      const existingBidi = (blockEl.style.unicodeBidi || '').trim().toLowerCase();
      blockEl.setAttribute('dir', 'rtl');
      blockEl.style.setProperty('direction', 'rtl', 'important');
      if (existingBidi !== 'plaintext') {
        blockEl.style.setProperty('unicode-bidi', 'isolate', 'important');
      }

      const inlineAlign = (blockEl.style.textAlign || blockEl.getAttribute('align') || '').trim().toLowerCase();
      const alignMode = (blockEl.getAttribute('data-align-mode') || '').trim().toLowerCase();
      const rootInheritedAlign = (contentRootEl.style.textAlign || '').trim().toLowerCase();
      const insideTableCell = Boolean(blockEl.closest('td, th'));
      if (
        !insideTableCell &&
        inlineAlign !== 'center' &&
        inlineAlign !== 'justify' &&
        alignMode !== 'center' &&
        alignMode !== 'justify' &&
        !(inlineAlign === '' && rootInheritedAlign === 'justify') &&
        !(inlineAlign === 'left' && alignMode === 'left')
      ) {
        blockEl.style.setProperty('text-align', 'right', 'important');
      }
      if (blockEl.style.paddingLeft && blockEl.style.paddingLeft !== '0' && blockEl.style.paddingLeft !== '0px') {
        blockEl.style.setProperty('padding-left', '0', 'important');
      }
    }

    if (blockEl.parentElement?.tagName.toLowerCase() === 'li') {
      blockEl.style.setProperty('text-indent', '0', 'important');
      blockEl.style.setProperty('padding-right', '0', 'important');
      blockEl.style.setProperty('padding-left', '0', 'important');
      blockEl.style.setProperty('margin-top', '0', 'important');
    }
  });

  // Process every <ul> and <ol> in document order (handling nested lists independently via direct children)
  const lists = Array.from(contentRootEl.querySelectorAll<HTMLElement>('ul, ol'));
  lists.forEach((listEl) => {
    const tagName = listEl.tagName.toLowerCase() as 'ol' | 'ul';
    const explicitListDir = (listEl.getAttribute('data-explicit-dir') || '').trim().toLowerCase();
    const listHasArabic = PDF_RTL_ARABIC_CHAR_REGEX.test(listEl.textContent || '');
    const listIsLtr = explicitListDir === 'ltr' && !listHasArabic;
    const listDir: 'rtl' | 'ltr' = listIsLtr ? 'ltr' : (rootDir === 'rtl' || listHasArabic ? 'rtl' : 'ltr');

    // Read numbering & custom bullet metadata BEFORE clearing CSS list-style-type
    const rawListStyleType = listEl.style.listStyleType || '';
    const numberingStyleAttr = listEl.getAttribute('data-numbering-style') || '';
    const bulletCharAttr = listEl.getAttribute('data-bullet-char') || '';
    const htmlTypeAttr = listEl.getAttribute('type') || '';
    const isReversed = listEl.hasAttribute('reversed');
    const parsedStart = parseInt(listEl.getAttribute('start') || '', 10);

    // Disable default browser/PDF markers completely
    listEl.style.setProperty('list-style', 'none', 'important');
    listEl.style.setProperty('list-style-type', 'none', 'important');
    listEl.style.setProperty('list-style-image', 'none', 'important');

    if (listDir === 'rtl') {
      listEl.setAttribute('dir', 'rtl');
      listEl.style.setProperty('direction', 'rtl', 'important');
      listEl.style.setProperty('text-align', 'right', 'important');
      listEl.style.setProperty('unicode-bidi', 'isolate', 'important');
      const existingPadR = parseFloat(listEl.style.paddingRight || '0') || 0;
      listEl.style.setProperty('padding-right', `${Math.min(72, Math.max(16, existingPadR))}px`, 'important');
      listEl.style.setProperty('padding-left', '0', 'important');
      if (!listEl.style.marginRight) {
        listEl.style.setProperty('margin-right', '0', 'important');
      }
      listEl.style.setProperty('margin-left', '0', 'important');
    }

    const directItems = Array.from(listEl.children).filter(
      (child): child is HTMLLIElement => child.tagName.toLowerCase() === 'li'
    );

    const countedLength = directItems.filter((li) => li.getAttribute('data-flow-part') !== 'cont').length;
    let runningIndex = !Number.isNaN(parsedStart)
      ? parsedStart
      : (isReversed ? countedLength : 1);

    directItems.forEach((li) => {
      const liOwnStyleType = li.style.listStyleType || '';
      const isContinuationFragment = li.getAttribute('data-flow-part') === 'cont';

      // Disable native ::marker on <li>
      li.style.setProperty('display', 'block', 'important');
      li.style.setProperty('list-style', 'none', 'important');
      li.style.setProperty('list-style-type', 'none', 'important');
      li.style.setProperty('list-style-image', 'none', 'important');

      if (listDir === 'rtl') {
        li.setAttribute('dir', 'rtl');
        li.style.setProperty('direction', 'rtl', 'important');
        li.style.setProperty('text-align', 'right', 'important');
        li.style.setProperty('unicode-bidi', 'isolate', 'important');
        li.style.setProperty('padding-right', '0', 'important');
        li.style.setProperty('padding-left', '0', 'important');
        if (!li.style.marginRight) {
          li.style.setProperty('margin-right', '0', 'important');
        }
        li.style.setProperty('margin-left', '0', 'important');
        li.style.setProperty('text-indent', '0', 'important');
      }

      if (isContinuationFragment) {
        return;
      }

      if (tagName === 'ol') {
        const liValueAttr = li.getAttribute('value');
        if (liValueAttr !== null && liValueAttr.trim() !== '') {
          const parsedVal = parseInt(liValueAttr, 10);
          if (!Number.isNaN(parsedVal)) {
            runningIndex = parsedVal;
          }
        }
      }

      const currentNumber = runningIndex;
      runningIndex += isReversed ? -1 : 1;

      // Avoid duplicate marker injection if element was already transformed
      const alreadyHasMarker = Boolean(
        li.querySelector(':scope > [data-pdf-list-marker="1"], :scope > p > [data-pdf-list-marker="1"], :scope > div > [data-pdf-list-marker="1"]')
      );
      if (alreadyHasMarker) {
        return;
      }

      // Strip any redundant leading bullet or number prefix in the text node or inner block to prevent duplication (e.g. "• •")
      const firstTextNode = Array.from(li.childNodes).find(
        (n) => n.nodeType === Node.TEXT_NODE && (n.textContent || '').trim().length > 0
      ) as Text | undefined;
      if (firstTextNode) {
        const trimmedText = (firstTextNode.textContent || '').trim();
        if (tagName === 'ul') {
          if (/^[•\-*▪▫■□◆◇●○🔹🔸✔️☑✅⁃]/.test(trimmedText)) {
            firstTextNode.textContent = (firstTextNode.textContent || '').replace(/^[•\-*▪▫■□◆◇●○🔹🔸✔️☑✅⁃]+\s*/, '');
          }
        } else if (tagName === 'ol') {
          const numPrefixRegex = new RegExp(`^(\\(?\\d+\\)?|[أ-ي]\\-|[أ-ي]\\.)\\s*`);
          if (numPrefixRegex.test(trimmedText)) {
            firstTextNode.textContent = (firstTextNode.textContent || '').replace(numPrefixRegex, '');
          }
        }
      }

      const firstElChild = Array.from(li.children).find(
        (el) => /^(p|div)$/i.test(el.tagName) && !el.matches('[data-word-image-wrapper], [data-word-shape], .word-shape-wrapper, ul, ol, table')
      ) as HTMLElement | undefined;
      if (firstElChild && firstElChild.firstChild && firstElChild.firstChild.nodeType === Node.TEXT_NODE) {
        const elText = (firstElChild.firstChild.textContent || '').trim();
        if (tagName === 'ul' && /^[•\-*▪▫■□◆◇●○🔹🔸✔️☑✅⁃]/.test(elText)) {
          firstElChild.firstChild.textContent = (firstElChild.firstChild.textContent || '').replace(/^[•\-*▪▫■□◆◇●○🔹🔸✔️☑✅⁃]+\s*/, '');
        } else if (tagName === 'ol') {
          const numPrefixRegex = new RegExp(`^(\\(?\\d+\\)?|[أ-ي]\\-|[أ-ي]\\.)\\s*`);
          if (numPrefixRegex.test(elText)) {
            firstElChild.firstChild.textContent = (firstElChild.firstChild.textContent || '').replace(numPrefixRegex, '');
          }
        }
      }

      const liBulletAttr = li.getAttribute('data-bullet-char') || bulletCharAttr;
      const markerText = formatPdfExplicitListMarkerText(
        tagName,
        currentNumber,
        liOwnStyleType || rawListStyleType,
        numberingStyleAttr,
        htmlTypeAttr,
        liBulletAttr
      );
      if (!markerText) {
        return;
      }

      const markerSpan = ownerDoc.createElement('span');
      markerSpan.setAttribute('data-pdf-list-marker', '1');
      markerSpan.setAttribute('dir', listDir);
      markerSpan.style.display = 'inline-block';
      if (listDir === 'rtl') {
        markerSpan.style.marginLeft = '6px';
        markerSpan.style.marginRight = '0';
      } else {
        markerSpan.style.marginRight = '6px';
        markerSpan.style.marginLeft = '0';
      }
      markerSpan.style.fontWeight = tagName === 'ul' && liBulletAttr ? 'normal' : 'inherit';
      if (tagName === 'ul' && liBulletAttr) {
        markerSpan.style.fontFamily = '"Segoe UI Symbol", "Apple Color Emoji", "Segoe UI Emoji", "Noto Color Emoji", "DejaVu Sans", sans-serif';
      }
      markerSpan.style.unicodeBidi = 'isolate';
      markerSpan.textContent = markerText;

      // If <li> begins immediately with a <p> or <div> wrapper (common in DOCX imports),
      // place the marker inside the leading block element so it stays inline on line 1.
      let hasLeadingInlineContent = false;
      for (const childNode of Array.from(li.childNodes)) {
        if (childNode.nodeType === Node.TEXT_NODE) {
          if ((childNode.textContent || '').trim().length > 0) {
            hasLeadingInlineContent = true;
            break;
          }
        } else if (childNode.nodeType === Node.ELEMENT_NODE) {
          const el = childNode as HTMLElement;
          const childTag = el.tagName.toLowerCase();
          if (
            (childTag === 'p' || childTag === 'div') &&
            !el.matches('[data-word-image-wrapper], [data-word-shape], .word-shape-wrapper, ul, ol, table')
          ) {
            el.style.setProperty('text-indent', '0', 'important');
            el.insertBefore(markerSpan, el.firstChild);
            return;
          }
          hasLeadingInlineContent = true;
          break;
        }
      }

      if (hasLeadingInlineContent || li.firstChild) {
        li.insertBefore(markerSpan, li.firstChild);
      } else {
        li.appendChild(markerSpan);
      }
    });
  });
}

export const PDF_EXPORT_UI_IGNORE_SELECTOR = [
  '.no-print',
  '.ui-floating-tools',
  '.resize-handle',
  '.shape-selection-overlay',
  '.shape-resize-handle',
  '.image-selection-overlay',
  '.image-resize-handle',
  '.page-boundary-dot',
  '.crop-mark',
  '.ruler',
  '[data-ruler]',
  '.editor-ruler',
  '.word-ruler',
  '.horizontal-ruler',
  '.vertical-ruler',
  '[data-word-caret="1"]',
  '.word-caret',
  '.caret-indicator',
  '.selection-overlay',
  '[data-selection-overlay="true"]',
  '[data-preview-guide="true"]',
  '[data-print-margin-guide="true"]',
  '[data-ui-badge="true"]',
  '[data-temp-badge="true"]',
  '[data-editing-badge="true"]',
  '[data-pdf-status-banner="true"]',
  '[data-print-hide="true"]',
  '[data-export-ignore="true"]',
  '[data-shape-gallery-portal="true"]',
  '.floating-toolbar',
  'script',
].join(', ');

export const PDF_BIDI_ISOLATION_CSS = `
  .page-container,
  .word-page-editor,
  .print-page-sheet,
  .print-preview-export-sheet,
  [data-preview-sheet="true"],
  [data-page-offscreen="true"] {
    content-visibility: visible !important;
    contain: none !important;
  }
  bdi,
  [data-numeric="true"],
  [data-financial="true"],
  [data-bidi-isolate="true"],
  .bidi-isolate,
  .financial-amount,
  [data-currency="true"] {
    unicode-bidi: isolate !important;
  }
  [data-bidi-ws-guard="1"] {
    unicode-bidi: isolate !important;
    word-spacing: 0px !important;
  }
  [data-word-caret="1"],
  .word-caret,
  .caret-indicator,
  .ruler,
  [data-ruler],
  .editor-ruler,
  .word-ruler,
  .horizontal-ruler,
  .vertical-ruler,
  [data-editing-badge="true"],
  [data-temp-badge="true"],
  [data-pdf-status-banner="true"],
  [data-selection-overlay="true"],
  .selection-overlay,
  [data-print-margin-guide="true"],
  [data-preview-guide="true"],
  .shape-selection-overlay,
  .shape-resize-handle,
  .image-selection-overlay,
  .image-resize-handle,
  [data-export-ignore="true"] {
    display: none !important;
    visibility: hidden !important;
  }
  ::selection {
    background: transparent !important;
    color: inherit !important;
  }
  * {
    caret-color: transparent !important;
  }
`;

export const PDF_MATERIALIZED_LIST_MARKERS_CSS = `
  ol[data-pdf-materialized-list="true"],
  ul[data-pdf-materialized-list="true"],
  ol[data-pdf-materialized-list="true"] > li,
  ul[data-pdf-materialized-list="true"] > li,
  li[data-pdf-materialized-item="true"] {
    list-style: none !important;
    list-style-type: none !important;
    list-style-image: none !important;
    overflow: visible !important;
  }
  ol[data-pdf-materialized-list="true"] > li,
  ul[data-pdf-materialized-list="true"] > li,
  li[data-pdf-materialized-item="true"] {
    display: block !important;
    position: relative !important;
  }
  ol[data-pdf-materialized-list="true"] > li::marker,
  ul[data-pdf-materialized-list="true"] > li::marker,
  li[data-pdf-materialized-item="true"]::marker {
    content: none !important;
    display: none !important;
  }
  ul[data-pdf-materialized-list="true"][data-bullet-char] > li::before,
  li[data-pdf-materialized-item="true"]::before {
    content: none !important;
    display: none !important;
  }
  span[data-pdf-marker="true"] {
    position: absolute !important;
    top: 0 !important;
    display: inline-block !important;
    white-space: nowrap !important;
    overflow: visible !important;
    pointer-events: none !important;
    user-select: none !important;
    unicode-bidi: isolate !important;
    font-variant-numeric: normal !important;
    letter-spacing: 0px !important;
    word-spacing: 0px !important;
    text-indent: 0px !important;
    line-height: inherit !important;
    font-weight: inherit !important;
    font-size: inherit !important;
    color: inherit !important;
    z-index: 2 !important;
  }
  .preview-word-content,
  .print-worksheet-content,
  .pdf-preview-word-content,
  .pdf-word-content {
    overflow-x: visible !important;
  }
`;

function parsePxFromInlineLength(raw: string | null | undefined): number {
  if (!raw) return 0;
  const trimmed = raw.trim().toLowerCase();
  if (!trimmed) return 0;
  const num = parseFloat(trimmed);
  if (Number.isNaN(num) || !Number.isFinite(num)) return 0;
  if (trimmed.endsWith('cm')) return num * 37.795275591;
  if (trimmed.endsWith('mm')) return num * 3.7795275591;
  if (trimmed.endsWith('pt')) return num * (96 / 72);
  if (trimmed.endsWith('em') || trimmed.endsWith('rem')) return num * 16;
  return num;
}

/**
 * Cloned-DOM-only pass for PDF / Print export:
 * 1. Prevents right-edge RTL clipping by relaxing horizontal overflow: hidden on line/list/body wrappers
 *    while preserving vertical page-break bounds and A4 (210mm x 297mm) dimensions.
 * 2. Converts every <ol> / <ul> / <li> inside clonedRoot to list-style: none and materializes the real
 *    visible number (Arabic-Indic digits in RTL: ١. ٢. ٣. ٤. ٥.) or bullet inside
 *    <span data-pdf-marker="true"> positioned inside the list's padding-inline-start gutter so
 *    line-wrapping, spacing, and page breaks stay 100% identical to the live preview without relying on ::marker.
 * Never mutates the live editor DOM.
 */
export function materializeListNumbersForPdf(
  clonedRoot: HTMLElement | null | undefined,
  defaultDir: 'rtl' | 'ltr' = 'rtl'
): void {
  if (!clonedRoot || typeof clonedRoot.querySelectorAll !== 'function') return;
  const ownerDoc = clonedRoot.ownerDocument || (typeof document !== 'undefined' ? document : null);
  if (!ownerDoc) return;

  const rootDir: 'rtl' | 'ltr' =
    (clonedRoot.getAttribute('dir') || clonedRoot.style.direction || defaultDir).toLowerCase() === 'ltr'
      ? 'ltr'
      : 'rtl';

  // Ensure horizontal overflow never clips the right start edge of RTL lines or list markers
  // while keeping vertical clipping on fixed-height page bodies so page breaks never drift.
  const relaxHorizontalOverflow = (el: HTMLElement) => {
    const ov = (el.style.overflow || '').trim().toLowerCase();
    const ovX = (el.style.overflowX || '').trim().toLowerCase();
    if (ov === 'hidden' || ov === 'clip' || ovX === 'hidden' || ovX === 'clip') {
      const ovY = (el.style.overflowY || '').trim().toLowerCase();
      el.style.setProperty('overflow-x', 'visible', 'important');
      if (ov === 'hidden' || ov === 'clip' || ovY === 'hidden' || ovY === 'clip') {
        el.style.setProperty('overflow-y', 'hidden', 'important');
      }
    }
  };

  // Relax direct body wrapper inside A4 sheet clones (e.g. PrintPreviewModal export source body div)
  Array.from(clonedRoot.children).forEach((child) => {
    if (child instanceof HTMLElement && !child.hasAttribute('data-page-background-layer')) {
      const isSheetBody =
        child.matches('.print-worksheet-content, .preview-word-content, .pdf-preview-word-content, .pdf-word-content') ||
        Boolean(child.querySelector('ol, ul, li, .preview-word-content, .print-worksheet-content'));
      if (isSheetBody) {
        relaxHorizontalOverflow(child);
      }
    }
  });

  clonedRoot
    .querySelectorAll<HTMLElement>(
      '.print-worksheet-content, .preview-word-content, .pdf-preview-word-content, .pdf-word-content, [data-doc-editor="true"], [data-word-target="body"]'
    )
    .forEach((contentContainer) => {
      relaxHorizontalOverflow(contentContainer);
    });

  // Also ensure the cloned root sheet itself doesn't slice horizontal list start margins
  // when rendering an inner body container directly.
  if (
    clonedRoot.matches(
      '.print-worksheet-content, .preview-word-content, .pdf-preview-word-content, .pdf-word-content'
    )
  ) {
    relaxHorizontalOverflow(clonedRoot);
  }

  const resolveElementDir = (el: HTMLElement): 'rtl' | 'ltr' => {
    const explicit = (el.getAttribute('data-explicit-dir') || '').trim().toLowerCase();
    if (explicit === 'ltr') return 'ltr';
    if (explicit === 'rtl') return 'rtl';
    let cur: HTMLElement | null = el;
    while (cur && cur !== clonedRoot.parentElement) {
      const d = (cur.getAttribute('data-explicit-dir') || cur.getAttribute('dir') || cur.style.direction || '').trim().toLowerCase();
      if (d === 'ltr' || d === 'rtl') {
        return d;
      }
      cur = cur.parentElement;
    }
    return rootDir;
  };

  const lists = Array.from(clonedRoot.querySelectorAll<HTMLElement>('ol, ul'));
  lists.forEach((listEl) => {
    if (listEl.closest('svg, script, style')) return;

    const tagName = listEl.tagName.toLowerCase() as 'ol' | 'ul';
    const inheritedDir = resolveElementDir(listEl);
    const listHasArabic = PDF_RTL_ARABIC_CHAR_REGEX.test(listEl.textContent || '');
    const isExplicitLtr = (listEl.getAttribute('data-explicit-dir') || '').trim().toLowerCase() === 'ltr';
    const listDir: 'rtl' | 'ltr' = isExplicitLtr && !listHasArabic
      ? 'ltr'
      : (inheritedDir === 'rtl' || listHasArabic ? 'rtl' : 'ltr');

    // Read numbering metadata BEFORE clearing list-style
    const rawListStyleType = listEl.style.listStyleType || '';
    const numberingStyleAttr = listEl.getAttribute('data-numbering-style') || '';
    const bulletCharAttr = listEl.getAttribute('data-bullet-char') || '';
    const htmlTypeAttr = listEl.getAttribute('type') || '';
    const isReversed = listEl.hasAttribute('reversed');
    const parsedStart = parseInt(listEl.getAttribute('start') || '', 10);

    const directItems = Array.from(listEl.children).filter(
      (child): child is HTMLLIElement => child.tagName.toLowerCase() === 'li'
    );

    const countedItems = directItems.filter((li) => li.getAttribute('data-flow-part') !== 'cont');
    const countedLength = countedItems.length;
    const startNumber = !Number.isNaN(parsedStart)
      ? parsedStart
      : (isReversed ? countedLength : 1);

    // Pre-scan max numeric value to reserve exact padding-inline-start so numbers never clip
    let maxNumberAbs = Math.abs(startNumber);
    if (tagName === 'ol') {
      let scanIdx = startNumber;
      directItems.forEach((li) => {
        if (li.getAttribute('data-flow-part') === 'cont') return;
        const valAttr = li.getAttribute('value');
        if (valAttr !== null && valAttr.trim() !== '') {
          const parsedVal = parseInt(valAttr, 10);
          if (!Number.isNaN(parsedVal)) scanIdx = parsedVal;
        }
        if (Math.abs(scanIdx) > maxNumberAbs) maxNumberAbs = Math.abs(scanIdx);
        scanIdx += isReversed ? -1 : 1;
      });
    }

    const minGutterPx =
      tagName === 'ul'
        ? (bulletCharAttr ? 28 : 24)
        : (maxNumberAbs >= 100 ? 44 : maxNumberAbs >= 10 ? 34 : 26);

    const existingPadPx = parsePxFromInlineLength(
      listDir === 'rtl'
        ? (listEl.style.paddingRight || listEl.style.paddingInlineStart)
        : (listEl.style.paddingLeft || listEl.style.paddingInlineStart)
    );
    const gutterPx = Math.max(minGutterPx, Math.round(existingPadPx));
    const markerGapPx = 6;
    const markerWidthPx = Math.max(14, gutterPx - markerGapPx);

    // Convert <ol>/<ul> to list-style: none and ensure overflow: visible
    listEl.setAttribute('data-pdf-materialized-list', 'true');
    listEl.style.setProperty('list-style', 'none', 'important');
    listEl.style.setProperty('list-style-type', 'none', 'important');
    listEl.style.setProperty('list-style-image', 'none', 'important');
    listEl.style.setProperty('overflow', 'visible', 'important');
    listEl.style.setProperty('overflow-x', 'visible', 'important');
    listEl.style.setProperty('position', 'relative');

    if (listDir === 'rtl') {
      listEl.style.setProperty('padding-right', `${gutterPx}px`, 'important');
      listEl.style.setProperty('padding-inline-start', `${gutterPx}px`, 'important');
    } else {
      listEl.style.setProperty('padding-left', `${gutterPx}px`, 'important');
      listEl.style.setProperty('padding-inline-start', `${gutterPx}px`, 'important');
    }

    let runningIndex = startNumber;

    directItems.forEach((li) => {
      const liOwnStyleType = li.style.listStyleType || '';
      const isContinuationFragment = li.getAttribute('data-flow-part') === 'cont';

      // Convert <li> to list-style: none + block with relative anchor so ::marker is never needed
      li.setAttribute('data-pdf-materialized-item', 'true');
      li.style.setProperty('list-style', 'none', 'important');
      li.style.setProperty('list-style-type', 'none', 'important');
      li.style.setProperty('list-style-image', 'none', 'important');
      li.style.setProperty('display', 'block', 'important');
      li.style.setProperty('position', 'relative', 'important');
      li.style.setProperty('overflow', 'visible', 'important');
      li.style.setProperty('overflow-x', 'visible', 'important');
      li.style.setProperty('text-indent', '0px', 'important');

      if (isContinuationFragment) {
        return;
      }

      if (tagName === 'ol') {
        const liValueAttr = li.getAttribute('value');
        if (liValueAttr !== null && liValueAttr.trim() !== '') {
          const parsedVal = parseInt(liValueAttr, 10);
          if (!Number.isNaN(parsedVal)) {
            runningIndex = parsedVal;
          }
        }
      }

      const currentNumber = runningIndex;
      runningIndex += isReversed ? -1 : 1;

      // Avoid duplicate markers if already materialized
      if (
        li.querySelector(
          ':scope > [data-pdf-marker="true"], :scope > p > [data-pdf-marker="true"], :scope > div > [data-pdf-marker="true"], :scope > [data-pdf-list-marker], :scope > p > [data-pdf-list-marker], :scope > div > [data-pdf-list-marker]'
        )
      ) {
        return;
      }

      // Compute visible marker text preserving explicit data-numbering-style (including custom start, parentheses, comma, and Arabic Abjad)
      const liBulletAttr = li.getAttribute('data-bullet-char') || bulletCharAttr;
      const effectiveNumStyle = numberingStyleAttr.trim().toLowerCase();
      const effectiveStyle = (effectiveNumStyle || liOwnStyleType || rawListStyleType || '').trim().toLowerCase();
      let markerText = '';
      if (tagName === 'ol') {
        if (effectiveStyle === 'none') {
          markerText = '';
        } else if (
          effectiveNumStyle &&
          [
            'decimal',
            'decimal-parentheses',
            'decimal-comma',
            'decimal-leading-zero',
            'arabic-indic',
            'arabic-abjad',
            'lower-alpha',
            'lower-latin',
            'upper-alpha',
            'upper-latin',
            'lower-roman',
            'upper-roman',
            'legal-ordinal',
          ].includes(effectiveNumStyle)
        ) {
          markerText = formatNumberingCounter(currentNumber, effectiveNumStyle);
        } else if (
          listDir === 'rtl' &&
          !['lower-alpha', 'lower-latin', 'upper-alpha', 'upper-latin', 'lower-roman', 'upper-roman', 'decimal-leading-zero'].includes(effectiveStyle)
        ) {
          markerText = `${toArabicIndicDigits(currentNumber)}.`;
        } else {
          markerText = formatPdfExplicitListMarkerText(
            'ol',
            currentNumber,
            liOwnStyleType || rawListStyleType,
            numberingStyleAttr,
            htmlTypeAttr,
            liBulletAttr
          );
        }
      } else {
        markerText = formatPdfExplicitListMarkerText(
          'ul',
          currentNumber,
          liOwnStyleType || rawListStyleType,
          numberingStyleAttr,
          htmlTypeAttr,
          liBulletAttr
        );
      }

      if (!markerText) {
        return;
      }

      // Prevent duplicate markers when list item text already starts with a redundant bullet/number + punctuation
      const stripRedundantPrefix = (textNode: Text | null | undefined) => {
        if (!textNode) return;
        const raw = textNode.textContent || '';
        const trimmed = raw.trimStart();
        if (!trimmed) return;
        if (tagName === 'ul') {
          if (/^[•·▪▫■□◆◇●○◦🔹🔸✔️✔☑✅⁃]+\s+/.test(trimmed)) {
            textNode.textContent = raw.replace(/^\s*[•·▪▫■□◆◇●○◦🔹🔸✔️✔☑✅⁃]+\s+/, '');
          }
        } else if (tagName === 'ol') {
          const dupNumRegex =
            /^\s*(?:\([0-9٠-٩]+\)|[0-9٠-٩]+[.\-،,)]|[IVXLCDMivxlcdm]+\.|[A-Za-z][.\-)]|(?:هـ|[أبتثجحخدذرزسشصضطظعغفقكلمنوي])[.\-،,)])\s+/;
          if (dupNumRegex.test(raw)) {
            textNode.textContent = raw.replace(dupNumRegex, '');
          }
        }
      };

      const firstTextNode = Array.from(li.childNodes).find(
        (n) => n.nodeType === Node.TEXT_NODE && (n.textContent || '').trim().length > 0
      ) as Text | undefined;
      stripRedundantPrefix(firstTextNode);

      const firstLeadingBlock = Array.from(li.children).find(
        (el) => /^(p|div)$/i.test(el.tagName) && !el.matches('[data-word-image-wrapper], [data-word-shape], .word-shape-wrapper, ul, ol, table')
      ) as HTMLElement | undefined;

      // Determine insertion target: if <li> opens with a <p>/<div>, anchor inside it for exact baseline parity
      let insertTarget: HTMLElement = li;
      let hasLeadingInline = false;
      for (const childNode of Array.from(li.childNodes)) {
        if (childNode.nodeType === Node.TEXT_NODE) {
          if ((childNode.textContent || '').trim().length > 0) {
            hasLeadingInline = true;
            break;
          }
        } else if (childNode.nodeType === Node.ELEMENT_NODE) {
          const childEl = childNode as HTMLElement;
          if (firstLeadingBlock && childEl === firstLeadingBlock) {
            insertTarget = firstLeadingBlock;
            if (firstLeadingBlock.firstChild && firstLeadingBlock.firstChild.nodeType === Node.TEXT_NODE) {
              stripRedundantPrefix(firstLeadingBlock.firstChild as Text);
            }
            break;
          }
          hasLeadingInline = true;
          break;
        }
      }

      if (insertTarget !== li) {
        insertTarget.style.setProperty('position', 'relative', 'important');
        insertTarget.style.setProperty('overflow', 'visible', 'important');
        insertTarget.style.setProperty('overflow-x', 'visible', 'important');
        insertTarget.style.setProperty('text-indent', '0px', 'important');
        insertTarget.style.setProperty('padding-right', '0px', 'important');
        insertTarget.style.setProperty('padding-left', '0px', 'important');
      }

      const targetPadTop = parsePxFromInlineLength(insertTarget.style.paddingTop);

      const markerSpan = ownerDoc.createElement('span');
      markerSpan.setAttribute('data-pdf-marker', 'true');
      markerSpan.setAttribute('dir', listDir);
      markerSpan.setAttribute('aria-hidden', 'false');
      markerSpan.style.setProperty('position', 'absolute', 'important');
      markerSpan.style.setProperty('top', `${Math.max(0, Math.round(targetPadTop))}px`, 'important');
      if (listDir === 'rtl') {
        markerSpan.style.setProperty('right', `-${gutterPx}px`, 'important');
        markerSpan.style.setProperty('left', 'auto', 'important');
        markerSpan.style.setProperty('text-align', 'left', 'important');
      } else {
        markerSpan.style.setProperty('left', `-${gutterPx}px`, 'important');
        markerSpan.style.setProperty('right', 'auto', 'important');
        markerSpan.style.setProperty('text-align', 'right', 'important');
      }
      markerSpan.style.setProperty('width', `${markerWidthPx}px`, 'important');
      markerSpan.style.setProperty('display', 'inline-block', 'important');
      markerSpan.style.setProperty('white-space', 'nowrap', 'important');
      markerSpan.style.setProperty('overflow', 'visible', 'important');
      markerSpan.style.setProperty('pointer-events', 'none', 'important');
      markerSpan.style.setProperty('unicode-bidi', 'isolate', 'important');
      markerSpan.style.setProperty('font-variant-numeric', 'normal', 'important');
      markerSpan.style.setProperty('letter-spacing', '0px', 'important');
      markerSpan.style.setProperty('word-spacing', '0px', 'important');
      markerSpan.style.setProperty('text-indent', '0px', 'important');
      markerSpan.style.setProperty('line-height', 'inherit', 'important');
      if (tagName === 'ul' && liBulletAttr) {
        markerSpan.style.setProperty('font-weight', 'normal', 'important');
        markerSpan.style.setProperty('font-family', '"Segoe UI Symbol", "Apple Color Emoji", "Segoe UI Emoji", "Noto Color Emoji", "DejaVu Sans", sans-serif', 'important');
      } else {
        markerSpan.style.setProperty('font-weight', li.style.fontWeight || 'inherit', 'important');
        if (li.style.fontSize) {
          markerSpan.style.setProperty('font-size', li.style.fontSize, 'important');
        }
        if (li.style.fontFamily) {
          markerSpan.style.setProperty('font-family', li.style.fontFamily, 'important');
        }
        if (li.style.color) {
          markerSpan.style.setProperty('color', li.style.color, 'important');
        }
      }
      markerSpan.textContent = markerText;

      if (hasLeadingInline || insertTarget.firstChild) {
        insertTarget.insertBefore(markerSpan, insertTarget.firstChild);
      } else {
        insertTarget.appendChild(markerSpan);
      }
    });
  });
}

export const NEWSPAPER_COLUMN_GAP_PX = 24;
export const NEWSPAPER_COLUMN_RULE = '1px solid #cbd5e1';

/** Adjustable PDF Export Compression & Quality Constants (balanced JPEG 0.82–0.85, scale 2) */
export const PDF_TEXT_PAGE_QUALITY = 0.84;
export const PDF_TEXT_PAGE_SCALE = 2;
export const PDF_IMAGE_PAGE_QUALITY = 0.83;
export const PDF_IMAGE_PAGE_SCALE = 2;

export function applyNewspaperColumnsAttributes(
  el: HTMLElement,
  columns: 2 | 3,
  dir: 'rtl' | 'ltr' = 'rtl'
): HTMLElement {
  const safeDir: 'rtl' | 'ltr' = dir === 'ltr' ? 'ltr' : 'rtl';
  const align = safeDir === 'ltr' ? 'left' : 'right';
  el.setAttribute('data-newspaper-columns', String(columns));
  el.setAttribute('dir', safeDir);
  el.style.direction = safeDir;
  el.style.textAlign = align;
  el.style.columnCount = String(columns);
  el.style.columnGap = `${NEWSPAPER_COLUMN_GAP_PX}px`;
  el.style.columnRule = NEWSPAPER_COLUMN_RULE;
  el.style.width = '100%';
  el.style.boxSizing = 'border-box';
  return el;
}

export function createNewspaperColumnsContainer(
  doc: Document,
  columns: 2 | 3,
  dir: 'rtl' | 'ltr' = 'rtl'
): HTMLDivElement {
  const div = doc.createElement('div');
  applyNewspaperColumnsAttributes(div, columns, dir);
  return div;
}

export function unwrapNewspaperColumnsElement(
  colEl: HTMLElement,
  fallbackDir: 'rtl' | 'ltr' = 'rtl'
): HTMLElement[] {
  const parent = colEl.parentNode;
  if (!parent) return [];
  const doc = colEl.ownerDocument || document;
  const colDir: 'rtl' | 'ltr' =
    (colEl.getAttribute('dir') || fallbackDir).toLowerCase() === 'ltr' ? 'ltr' : 'rtl';
  const movedBlocks: HTMLElement[] = [];

  while (colEl.firstChild) {
    const child = colEl.firstChild;
    if (child.nodeType === Node.TEXT_NODE) {
      const txt = child.nodeValue || '';
      if (!txt.trim()) {
        child.remove();
        continue;
      }
      const p = doc.createElement('p');
      p.setAttribute('dir', colDir);
      p.style.direction = colDir;
      p.style.textAlign = colDir === 'ltr' ? 'left' : 'right';
      p.appendChild(child);
      parent.insertBefore(p, colEl);
      movedBlocks.push(p);
    } else if (child.nodeType === Node.ELEMENT_NODE) {
      const childEl = child as HTMLElement;
      parent.insertBefore(childEl, colEl);
      movedBlocks.push(childEl);
    } else {
      parent.insertBefore(child, colEl);
    }
  }

  colEl.remove();
  return movedBlocks;
}

function getLogicalTextLengthForSelectionEdge(el: HTMLElement, node: Node, offset: number): number {
  try {
    const r = el.ownerDocument.createRange();
    r.setStart(el, 0);
    r.setEnd(node, offset);
    return (r.toString() || '').replace(/[\u200B\uFEFF]/g, '').length;
  } catch {
    return 0;
  }
}

function doesRangeMeaningfullyTouchBlock(range: Range, blockEl: HTMLElement): boolean {
  try {
    if (!range.intersectsNode(blockEl)) return false;
    if (range.collapsed) return true;
    // Exclude blocks touched only at a zero-length boundary edge
    if (
      range.endContainer === blockEl &&
      range.endOffset === 0
    ) {
      return false;
    }
    if (blockEl.contains(range.endContainer)) {
      const lenBeforeEnd = getLogicalTextLengthForSelectionEdge(blockEl, range.endContainer, range.endOffset);
      if (lenBeforeEnd === 0 && !blockEl.querySelector('img, table, hr, svg, [data-word-shape]')) {
        return false;
      }
    }
    if (blockEl.contains(range.startContainer) && range.startContainer !== range.endContainer) {
      const totalLen = (blockEl.textContent || '').replace(/[\u200B\uFEFF]/g, '').length;
      const lenBeforeStart = getLogicalTextLengthForSelectionEdge(blockEl, range.startContainer, range.startOffset);
      if (totalLen > 0 && lenBeforeStart >= totalLen) {
        return false;
      }
    }
    return true;
  } catch {
    return false;
  }
}

export interface ApplyNewspaperColumnsResult {
  applied: boolean;
  targetWrapper: HTMLElement | null;
  focusBlock: HTMLElement | null;
}

export function applyNewspaperColumnsToEditorDom(params: {
  pageEl: HTMLElement;
  selectionRange?: Range | null;
  columns: 1 | 2 | 3;
  fallbackDirection?: 'rtl' | 'ltr';
}): ApplyNewspaperColumnsResult {
  const { pageEl, selectionRange, columns, fallbackDirection = 'rtl' } = params;
  if (!pageEl) {
    return { applied: false, targetWrapper: null, focusBlock: null };
  }

  // Strip any stale transient caret probes before restructuring DOM
  pageEl.querySelectorAll('[data-word-caret="1"]').forEach((m) => m.remove());

  const doc = pageEl.ownerDocument || document;
  const root = unwrapPageFlowContainer(pageEl);
  const defaultDir: 'rtl' | 'ltr' = fallbackDirection === 'ltr' ? 'ltr' : 'rtl';
  const validRange =
    selectionRange && root.contains(selectionRange.commonAncestorContainer)
      ? selectionRange
      : null;

  const isExcludedFlowChild = (el: HTMLElement): boolean =>
    el.hasAttribute('data-manual') ||
    el.hasAttribute('data-page-break') ||
    el.classList.contains('word-page-break') ||
    el.classList.contains('page-break') ||
    el.getAttribute('data-free-position') === 'true' ||
    el.classList.contains('word-shape-wrapper');

  const resolveBlockDir = (sampleText: string): 'rtl' | 'ltr' => {
    if (/[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/.test(sampleText)) {
      return 'rtl';
    }
    return defaultDir;
  };

  const ensureRootDirectTextWrapped = () => {
    const childrenSnapshot = Array.from(root.childNodes);
    for (const n of childrenSnapshot) {
      if (n.nodeType === Node.TEXT_NODE) {
        const val = n.nodeValue || '';
        if (!val.trim()) {
          n.remove();
          continue;
        }
        const p = doc.createElement('p');
        const pDir = resolveBlockDir(val);
        p.setAttribute('dir', pDir);
        p.style.direction = pDir;
        p.style.textAlign = pDir === 'ltr' ? 'left' : 'right';
        root.insertBefore(p, n);
        p.appendChild(n);
      }
    }
  };

  if (columns === 1) {
    const allCols = Array.from(root.querySelectorAll<HTMLElement>('[data-newspaper-columns]'));
    if (allCols.length === 0) {
      return { applied: true, targetWrapper: null, focusBlock: (root.firstElementChild as HTMLElement) || null };
    }

    let targets: HTMLElement[] = [];
    if (validRange) {
      targets = allCols.filter(
        (col) =>
          col.contains(validRange.startContainer) ||
          col.contains(validRange.endContainer) ||
          doesRangeMeaningfullyTouchBlock(validRange, col)
      );
    }
    if (targets.length === 0) {
      targets = allCols;
    }

    let firstFocus: HTMLElement | null = null;
    for (const col of targets) {
      const moved = unwrapNewspaperColumnsElement(col, defaultDir);
      if (!firstFocus && moved.length > 0) {
        firstFocus = moved[0];
      }
    }

    if (root.children.length === 0) {
      const p = doc.createElement('p');
      p.setAttribute('dir', defaultDir);
      p.style.direction = defaultDir;
      p.style.textAlign = defaultDir === 'ltr' ? 'left' : 'right';
      p.innerHTML = '<br>';
      root.appendChild(p);
      firstFocus = p;
    }

    return { applied: true, targetWrapper: null, focusBlock: firstFocus };
  }

  // columns === 2 || columns === 3
  ensureRootDirectTextWrapped();

  const findCaretColumnsAncestor = (node: Node | null | undefined): HTMLElement | null => {
    if (!node) return null;
    const el = node.nodeType === Node.ELEMENT_NODE ? (node as HTMLElement) : node.parentElement;
    const found = el?.closest('[data-newspaper-columns]') as HTMLElement | null;
    return found && root.contains(found) ? found : null;
  };

  if (validRange && !validRange.collapsed) {
    const startCol = findCaretColumnsAncestor(validRange.startContainer);
    const endCol = findCaretColumnsAncestor(validRange.endContainer);

    // Selection wholly inside a single [data-newspaper-columns] container
    if (startCol && startCol === endCol) {
      const colChildren = Array.from(startCol.children) as HTMLElement[];
      const touched = colChildren.filter(
        (ch) => !isExcludedFlowChild(ch) && doesRangeMeaningfullyTouchBlock(validRange, ch)
      );
      if (touched.length === 0 || touched.length >= colChildren.length) {
        const colDir = resolveBlockDir(startCol.textContent || '');
        applyNewspaperColumnsAttributes(startCol, columns, colDir);
        return { applied: true, targetWrapper: startCol, focusBlock: touched[0] || (startCol.firstElementChild as HTMLElement) || startCol };
      }

      // Partial subset selected inside an existing column container: split cleanly without nesting
      const firstIdx = colChildren.indexOf(touched[0]);
      const lastIdx = colChildren.indexOf(touched[touched.length - 1]);
      const prevColsAttr = (parseInt(startCol.getAttribute('data-newspaper-columns') || '2', 10) === 3 ? 3 : 2) as 2 | 3;
      const oldDir: 'rtl' | 'ltr' = (startCol.getAttribute('dir') || defaultDir).toLowerCase() === 'ltr' ? 'ltr' : 'rtl';
      const selectedDir = resolveBlockDir(touched.map((b) => b.textContent || '').join(' '));

      const beforeEls = colChildren.slice(0, firstIdx);
      const midEls = colChildren.slice(firstIdx, lastIdx + 1);
      const afterEls = colChildren.slice(lastIdx + 1);

      const parent = startCol.parentNode!;
      const newMidWrapper = createNewspaperColumnsContainer(doc, columns, selectedDir);
      midEls.forEach((el) => newMidWrapper.appendChild(el));

      if (beforeEls.length === 0) {
        parent.insertBefore(newMidWrapper, startCol);
        if (afterEls.length === 0) {
          startCol.remove();
        }
      } else {
        parent.insertBefore(newMidWrapper, startCol.nextSibling);
        if (afterEls.length > 0) {
          const afterWrapper = createNewspaperColumnsContainer(doc, prevColsAttr, oldDir);
          afterEls.forEach((el) => afterWrapper.appendChild(el));
          parent.insertBefore(afterWrapper, newMidWrapper.nextSibling);
        }
      }

      return { applied: true, targetWrapper: newMidWrapper, focusBlock: (newMidWrapper.firstElementChild as HTMLElement) || newMidWrapper };
    }

    // Selection spans normal flow blocks (or crosses a columns container)
    const crossedCols = Array.from(root.querySelectorAll<HTMLElement>('[data-newspaper-columns]')).filter(
      (col) =>
        col.contains(validRange.startContainer) ||
        col.contains(validRange.endContainer) ||
        doesRangeMeaningfullyTouchBlock(validRange, col)
    );
    crossedCols.forEach((col) => unwrapNewspaperColumnsElement(col, defaultDir));

    const rootChildren = Array.from(root.children) as HTMLElement[];
    const touchedIndices: number[] = [];
    rootChildren.forEach((ch, idx) => {
      if (isExcludedFlowChild(ch)) return;
      if (doesRangeMeaningfullyTouchBlock(validRange, ch)) {
        touchedIndices.push(idx);
      }
    });

    if (touchedIndices.length === 0) {
      const startEl =
        validRange.startContainer.nodeType === Node.ELEMENT_NODE
          ? (validRange.startContainer as HTMLElement)
          : validRange.startContainer.parentElement;
      const directBlock = rootChildren.find((ch) => !isExcludedFlowChild(ch) && startEl && ch.contains(startEl));
      if (directBlock) {
        touchedIndices.push(rootChildren.indexOf(directBlock));
      }
    }

    if (touchedIndices.length > 0) {
      const minIdx = touchedIndices[0];
      const maxIdx = touchedIndices[touchedIndices.length - 1];
      const blocksToWrap: HTMLElement[] = [];
      for (let i = minIdx; i <= maxIdx; i++) {
        const ch = rootChildren[i];
        if (!ch || isExcludedFlowChild(ch)) continue;
        if (ch.hasAttribute('data-newspaper-columns')) {
          const moved = unwrapNewspaperColumnsElement(ch, defaultDir);
          blocksToWrap.push(...moved);
        } else {
          blocksToWrap.push(ch);
        }
      }

      if (blocksToWrap.length > 0) {
        const sampleText = blocksToWrap.map((b) => b.textContent || '').join(' ');
        const colDir = resolveBlockDir(sampleText);
        const wrapper = createNewspaperColumnsContainer(doc, columns, colDir);
        const anchorNode = blocksToWrap[0];
        anchorNode.parentNode?.insertBefore(wrapper, anchorNode);
        blocksToWrap.forEach((b) => wrapper.appendChild(b));
        return { applied: true, targetWrapper: wrapper, focusBlock: (wrapper.firstElementChild as HTMLElement) || wrapper };
      }
    }
  }

  // Collapsed caret or no selection:
  // 1) If caret is already inside a [data-newspaper-columns] container, update its column count
  if (validRange) {
    const caretCol = findCaretColumnsAncestor(validRange.startContainer);
    if (caretCol) {
      const colDir = resolveBlockDir(caretCol.textContent || '');
      applyNewspaperColumnsAttributes(caretCol, columns, colDir);
      return { applied: true, targetWrapper: caretCol, focusBlock: (caretCol.firstElementChild as HTMLElement) || caretCol };
    }
  }

  // 2) Apply to the active page's flow blocks (unwrapping any nested column wrappers so nesting never occurs)
  const existingRootCols = Array.from(root.querySelectorAll<HTMLElement>('[data-newspaper-columns]'));
  const directFlowBlocks = (Array.from(root.children) as HTMLElement[]).filter((ch) => !isExcludedFlowChild(ch));
  if (existingRootCols.length === 1 && directFlowBlocks.length === 1 && directFlowBlocks[0] === existingRootCols[0]) {
    const colDir = resolveBlockDir(existingRootCols[0].textContent || '');
    applyNewspaperColumnsAttributes(existingRootCols[0], columns, colDir);
    return { applied: true, targetWrapper: existingRootCols[0], focusBlock: (existingRootCols[0].firstElementChild as HTMLElement) || existingRootCols[0] };
  }

  existingRootCols.forEach((col) => unwrapNewspaperColumnsElement(col, defaultDir));
  const finalBlocks = (Array.from(root.children) as HTMLElement[]).filter((ch) => !isExcludedFlowChild(ch));

  if (finalBlocks.length === 0) {
    const p = doc.createElement('p');
    p.setAttribute('dir', defaultDir);
    p.style.direction = defaultDir;
    p.style.textAlign = defaultDir === 'ltr' ? 'left' : 'right';
    p.innerHTML = '<br>';
    const wrapper = createNewspaperColumnsContainer(doc, columns, defaultDir);
    wrapper.appendChild(p);
    root.appendChild(wrapper);
    return { applied: true, targetWrapper: wrapper, focusBlock: p };
  }

  const pageText = finalBlocks.map((b) => b.textContent || '').join(' ');
  const colDir = resolveBlockDir(pageText);
  const wrapper = createNewspaperColumnsContainer(doc, columns, colDir);
  const firstFlow = finalBlocks[0];
  firstFlow.parentNode?.insertBefore(wrapper, firstFlow);
  finalBlocks.forEach((b) => wrapper.appendChild(b));
  return { applied: true, targetWrapper: wrapper, focusBlock: (wrapper.firstElementChild as HTMLElement) || wrapper };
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
    fontWeight,
    fontSizePt,
    wordSpacingPt,
    wordSpacingCss,
    letterSpacingCss,
    paragraphSpacingBeforePt,
    paragraphSpacingAfterPt,
    firstLineIndentCss,
    textAlign,
    direction,
  } = metrics.capacity;
  const headingTopPt = Math.max(6, paragraphSpacingBeforePt + 6);
  const fontWeightNum = Math.min(900, Math.max(100, parseInt(fontWeight, 10) || 400));
  const weightStrokePx =
    fontWeightNum <= 400
      ? 0
      : Math.min(0.55, Math.round(((fontWeightNum - 400) / 500) * 0.55 * 100) / 100);
  const weightStrokeCss =
    weightStrokePx > 0
      ? `-webkit-text-stroke: ${weightStrokePx}px currentColor; paint-order: stroke fill;`
      : '';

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
    ${scopeSelector} div:not([data-word-image-wrapper]):not([data-word-shape]):not(.word-shape-visual):not(.word-shape-text),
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
      font-kerning: normal;
      font-variant-ligatures: normal common-ligatures contextual;
      font-feature-settings: "kern" 1, "liga" 1, "calt" 1;
      text-rendering: auto;
    }
    ${scopeSelector} {
      font-family: ${fontFamily};
      font-weight: ${fontWeight};
      font-variation-settings: "wght" ${fontWeightNum};
      ${weightStrokeCss}
      font-size: ${fontSizePt}pt;
      line-height: ${lineSpacing} !important;
      word-spacing: ${wordSpacingCss};
      letter-spacing: ${letterSpacingCss};
      font-variant-ligatures: normal common-ligatures contextual;
      font-feature-settings: "kern" 1, "liga" 1, "calt" 1;
      text-align: ${textAlign};
      direction: ${direction};
      unicode-bidi: isolate;
      orphans: 3;
      widows: 3;
      min-width: 0;
      overflow-wrap: break-word !important;
      word-wrap: break-word !important;
      word-break: normal !important;
      hyphens: none !important;
      -webkit-text-size-adjust: 100% !important;
      text-size-adjust: 100% !important;
    }
    ${scopeSelector} p {
      min-height: 1.3em;
      margin-top: ${paragraphSpacingBeforePt}pt !important;
      margin-bottom: ${paragraphSpacingAfterPt}pt !important;
      direction: ${direction};
      unicode-bidi: isolate;
      orphans: 3;
      widows: 3;
      overflow: visible;
      overflow-wrap: break-word !important;
      word-break: normal !important;
    }
    ${scopeSelector} [dir="auto"] {
      direction: ${direction};
      unicode-bidi: isolate;
    }
    ${scopeSelector} [style*="unicode-bidi: plaintext"],
    ${scopeSelector} [style*="unicode-bidi:plaintext"] {
      unicode-bidi: plaintext;
    }
    ${scopeSelector} p:empty {
      min-height: 1.3em;
    }
    ${scopeSelector} p:empty::before {
      content: '\\FEFF';
    }
    ${scopeSelector} p:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]):not([style*="text-align: left"]):not([style*="text-align:left"]) {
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
      direction: ${direction};
      unicode-bidi: isolate;
    }
    ${scopeSelector} p[style*="justify"],
    ${scopeSelector} li[style*="justify"]:not([data-kashida]):not([data-canva-kashida="true"]):not([data-kashida-list-compat="true"]) {
      text-justify: inter-word;
      text-align-last: ${direction === 'rtl' ? 'right' : 'left'};
    }
    ${scopeSelector} p[data-kashida="auto"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} p[data-kashida="low"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} p[data-kashida="medium"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} p[data-kashida="high"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} p[data-canva-kashida="true"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} p[data-kashida-isolated="true"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} p[data-kashida-list-compat="true"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} [data-kashida="auto"]:not(li):not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} [data-kashida="low"]:not(li):not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} [data-kashida="medium"]:not(li):not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} [data-kashida="high"]:not(li):not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]) {
      display: block !important;
      clear: both !important;
      text-indent: 0 !important;
      text-align: justify;
      text-justify: kashida !important;
      text-align-last: ${direction === 'rtl' ? 'right' : 'left'};
      unicode-bidi: isolate !important;
    }
    ${scopeSelector} li[data-kashida="auto"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} li[data-kashida="low"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} li[data-kashida="medium"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} li[data-kashida="high"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} li[data-canva-kashida="true"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} li[data-kashida-isolated="true"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
    ${scopeSelector} li[data-kashida-list-compat="true"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]) {
      display: list-item !important;
      list-style-position: outside !important;
      clear: both !important;
      text-indent: 0 !important;
      text-align: justify !important;
      text-justify: kashida !important;
      text-align-last: ${direction === 'rtl' ? 'right' : 'left'} !important;
      unicode-bidi: isolate !important;
    }
    ${scopeSelector} ol[data-explicit-dir="ltr"] > li[data-kashida]:not([data-kashida="none"]),
    ${scopeSelector} ul[data-explicit-dir="ltr"] > li[data-kashida]:not([data-kashida="none"]),
    ${scopeSelector} li[dir="ltr"][data-kashida]:not([data-kashida="none"]) {
      text-align: justify !important;
      text-align-last: left !important;
    }
    ${scopeSelector} [data-line-fit="reflow_pull"],
    ${scopeSelector} [data-line-fit="fit_stretch_shrink"] {
      unicode-bidi: isolate !important;
      font-variant-ligatures: normal common-ligatures contextual;
      font-feature-settings: "kern" 1, "liga" 1, "calt" 1;
    }
    ${scopeSelector} [dir="rtl"] [data-line-fit]:not([data-custom-spacing="true"]),
    ${scopeSelector} [data-line-fit][dir="rtl"]:not([data-custom-spacing="true"]) {
      letter-spacing: 0px;
    }
    ${scopeSelector} [data-line-fit="fit_stretch_shrink"][data-line-fit-full="true"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]) {
      text-align: justify !important;
      text-justify: kashida !important;
      text-align-last: justify !important;
    }
    ${scopeSelector} [data-align-mode="center"],
    ${scopeSelector} p[style*="text-align: center"],
    ${scopeSelector} p[style*="text-align:center"],
    ${scopeSelector} h1[style*="text-align: center"],
    ${scopeSelector} h1[style*="text-align:center"],
    ${scopeSelector} h2[style*="text-align: center"],
    ${scopeSelector} h2[style*="text-align:center"],
    ${scopeSelector} h3[style*="text-align: center"],
    ${scopeSelector} h3[style*="text-align:center"],
    ${scopeSelector} h4[style*="text-align: center"],
    ${scopeSelector} h4[style*="text-align:center"],
    ${scopeSelector} h5[style*="text-align: center"],
    ${scopeSelector} h5[style*="text-align:center"],
    ${scopeSelector} h6[style*="text-align: center"],
    ${scopeSelector} h6[style*="text-align:center"],
    ${scopeSelector} blockquote[style*="text-align: center"],
    ${scopeSelector} blockquote[style*="text-align:center"] {
      text-align: center !important;
      text-align-last: center !important;
      text-indent: 0 !important;
    }
    ${scopeSelector} ol,
    ${scopeSelector} ul {
      display: block !important;
      clear: both !important;
      margin-top: 4pt !important;
      margin-bottom: 6pt !important;
      margin-right: 0;
      margin-left: 0;
      padding-right: ${direction === 'rtl' ? '24px' : '0'};
      padding-left: ${direction === 'rtl' ? '0' : '24px'};
      list-style-position: outside !important;
      direction: ${direction} !important;
      text-align: ${direction === 'rtl' ? 'right' : 'left'};
      unicode-bidi: isolate;
    }
    ${scopeSelector} ol ol,
    ${scopeSelector} ol ul,
    ${scopeSelector} ul ol,
    ${scopeSelector} ul ul {
      margin-top: 2pt !important;
      margin-bottom: 2pt !important;
      padding-right: ${direction === 'rtl' ? '22px' : '0'};
      padding-left: ${direction === 'rtl' ? '0' : '22px'};
    }
    ${scopeSelector} ol {
      list-style-type: decimal;
    }
    ${scopeSelector} ol[data-numbering-style="arabic-indic"],
    ${scopeSelector} ol[data-numbering-style="arabic-abjad"] {
      list-style-type: arabic-indic;
    }
    ${scopeSelector} ul {
      list-style-type: disc;
    }
    ${scopeSelector} ul[data-bullet-char] {
      list-style: none !important;
      list-style-type: none !important;
      list-style-image: none !important;
    }
    ${scopeSelector} ul[data-bullet-char]:not([data-explicit-dir="ltr"]) {
      padding-right: 28px;
      padding-left: 0;
    }
    ${scopeSelector} ul[data-bullet-char][data-explicit-dir="ltr"] {
      padding-left: 28px;
      padding-right: 0;
    }
    ${scopeSelector} ul[data-bullet-char] > li {
      list-style: none !important;
      list-style-type: none !important;
      position: relative;
    }
    ${scopeSelector} ul[data-bullet-char]:not([data-explicit-dir="ltr"]) > li:not([data-flow-part="cont"])::before {
      content: var(--bullet-char, "•");
      position: absolute;
      right: -1.45em;
      top: 0;
      width: 1.3em;
      text-align: center;
      line-height: inherit;
      font-style: normal;
      font-weight: normal;
      letter-spacing: 0px;
      unicode-bidi: isolate;
      font-family: "Segoe UI Symbol", "Apple Color Emoji", "Segoe UI Emoji", "Noto Color Emoji", "DejaVu Sans", sans-serif;
    }
    ${scopeSelector} ul[data-bullet-char][data-explicit-dir="ltr"] > li:not([data-flow-part="cont"])::before {
      content: var(--bullet-char, "•");
      position: absolute;
      left: -1.45em;
      top: 0;
      width: 1.3em;
      text-align: center;
      line-height: inherit;
      font-style: normal;
      font-weight: normal;
      letter-spacing: 0px;
      unicode-bidi: isolate;
      font-family: "Segoe UI Symbol", "Apple Color Emoji", "Segoe UI Emoji", "Noto Color Emoji", "DejaVu Sans", sans-serif;
    }
    ${scopeSelector} ul[data-bullet-char] > li[data-flow-part="cont"]::before {
      content: none !important;
      display: none !important;
    }
    ${scopeSelector} ol[data-explicit-dir="ltr"],
    ${scopeSelector} ul[data-explicit-dir="ltr"] {
      direction: ltr !important;
      text-align: left;
      padding-left: 24px;
      padding-right: 0;
    }
    ${scopeSelector} li {
      display: list-item !important;
      clear: both !important;
      margin-top: 2pt !important;
      margin-bottom: 3pt !important;
      orphans: 3;
      widows: 3;
      overflow: visible;
      overflow-wrap: break-word !important;
      word-break: normal !important;
      direction: ${direction} !important;
      text-align: ${direction === 'rtl' ? 'right' : 'left'};
      list-style-position: outside !important;
      unicode-bidi: isolate;
    }
    ${scopeSelector} ol[data-explicit-dir="ltr"] > li,
    ${scopeSelector} ul[data-explicit-dir="ltr"] > li {
      direction: ltr !important;
      text-align: left;
    }
    ${scopeSelector} li[data-flow-part="cont"],
    ${scopeSelector} li[data-flow-part="cont"]::marker {
      list-style-type: none !important;
      content: none !important;
    }
    ${scopeSelector} span:not(.spellcheck-error):not([data-spellcheck-error]),
    ${scopeSelector} mark,
    ${scopeSelector} code {
      overflow: visible;
    }
    ${scopeSelector} span[dir]:not(.spellcheck-error):not([data-spellcheck-error]),
    ${scopeSelector} mark,
    ${scopeSelector} code {
      unicode-bidi: isolate;
    }
    ${scopeSelector} span[data-inline-border="true"] {
      display: inline;
      box-decoration-break: clone;
      -webkit-box-decoration-break: clone;
      letter-spacing: 0px;
      unicode-bidi: isolate;
      word-break: normal;
      overflow-wrap: break-word;
      box-sizing: border-box;
    }
    ${scopeSelector} [data-newspaper-columns] {
      display: block !important;
      width: 100% !important;
      max-width: 100% !important;
      box-sizing: border-box !important;
      direction: rtl !important;
      text-align: right;
      unicode-bidi: isolate;
      column-gap: ${NEWSPAPER_COLUMN_GAP_PX}px !important;
      -webkit-column-gap: ${NEWSPAPER_COLUMN_GAP_PX}px !important;
      column-rule: ${NEWSPAPER_COLUMN_RULE} !important;
      -webkit-column-rule: ${NEWSPAPER_COLUMN_RULE} !important;
      column-fill: balance;
      clear: both !important;
      margin: 0 0 4pt 0 !important;
      padding: 0 !important;
      overflow: visible;
      overflow-wrap: break-word !important;
      word-wrap: break-word !important;
      word-break: normal !important;
      hyphens: none !important;
    }
    ${scopeSelector} [data-newspaper-columns="2"] {
      -webkit-column-count: 2 !important;
      column-count: 2 !important;
    }
    ${scopeSelector} [data-newspaper-columns="3"] {
      -webkit-column-count: 3 !important;
      column-count: 3 !important;
    }
    ${scopeSelector} [data-newspaper-columns][dir="ltr"] {
      direction: ltr !important;
      text-align: left;
    }
    ${scopeSelector} [data-newspaper-columns] > p,
    ${scopeSelector} [data-newspaper-columns] > div:not([data-word-image-wrapper]):not([data-word-shape]) {
      direction: inherit;
      max-width: 100% !important;
      overflow-wrap: break-word !important;
      word-wrap: break-word !important;
      word-break: normal !important;
      clear: none !important;
    }
    ${scopeSelector} [data-newspaper-columns] h1,
    ${scopeSelector} [data-newspaper-columns] h2,
    ${scopeSelector} [data-newspaper-columns] h3,
    ${scopeSelector} [data-newspaper-columns] h4,
    ${scopeSelector} [data-newspaper-columns] h5,
    ${scopeSelector} [data-newspaper-columns] h6 {
      clear: none !important;
      break-after: avoid !important;
      page-break-after: avoid !important;
    }
    ${scopeSelector} [data-newspaper-columns] ol:not([data-explicit-dir="ltr"]),
    ${scopeSelector} [data-newspaper-columns] ul:not([data-explicit-dir="ltr"]) {
      direction: rtl !important;
      text-align: right;
      unicode-bidi: isolate;
      clear: none !important;
    }
    ${scopeSelector} [data-newspaper-columns] li:not([data-explicit-dir="ltr"]) {
      direction: rtl !important;
      text-align: right;
      list-style-position: outside !important;
      clear: none !important;
      overflow-wrap: break-word !important;
      word-break: normal !important;
    }
    ${scopeSelector} [data-newspaper-columns] table,
    ${scopeSelector} [data-newspaper-columns] img,
    ${scopeSelector} [data-newspaper-columns] figure,
    ${scopeSelector} [data-newspaper-columns] blockquote,
    ${scopeSelector} [data-newspaper-columns] [data-word-image-wrapper],
    ${scopeSelector} [data-newspaper-columns] [data-word-shape="true"],
    ${scopeSelector} [data-newspaper-columns] .word-shape-wrapper {
      max-width: 100% !important;
      break-inside: avoid !important;
      page-break-inside: avoid !important;
    }
    ${scopeSelector} [data-word-caret="1"] {
      display: inline-block !important;
      width: 0px !important;
      height: 0px !important;
      overflow: hidden !important;
      font-size: 0 !important;
      line-height: 0 !important;
      padding: 0 !important;
      margin: 0 !important;
      border: 0 !important;
      vertical-align: baseline !important;
      pointer-events: none !important;
    }
    ${scopeSelector} pre {
      white-space: pre-wrap !important;
      unicode-bidi: isolate;
    }
    ${scopeSelector} blockquote,
    ${scopeSelector} tr,
    ${scopeSelector} figure,
    ${scopeSelector} [data-word-image-wrapper],
    ${scopeSelector} [data-word-shape="true"],
    ${scopeSelector} .word-shape-wrapper {
      break-inside: avoid !important;
      page-break-inside: avoid !important;
      max-width: 100% !important;
      transform-origin: center center;
    }
    ${scopeSelector} .word-shape-visual,
    ${scopeSelector} .word-shape-visual svg {
      max-width: 100% !important;
      box-sizing: border-box !important;
    }
    ${scopeSelector} .word-shape-visual svg path,
    ${scopeSelector} .word-shape-visual svg rect,
    ${scopeSelector} .word-shape-visual svg circle,
    ${scopeSelector} .word-shape-visual svg ellipse,
    ${scopeSelector} .word-shape-visual svg polygon,
    ${scopeSelector} .word-shape-visual svg polyline,
    ${scopeSelector} .word-shape-visual svg line {
      vector-effect: non-scaling-stroke;
    }
    ${scopeSelector} .word-shape-text {
      outline: none;
      box-sizing: border-box !important;
      word-break: normal !important;
      overflow-wrap: break-word !important;
      max-width: 100% !important;
      direction: rtl;
      unicode-bidi: plaintext;
      letter-spacing: 0px !important;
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
      overflow-wrap: anywhere !important;
    }
    ${scopeSelector} img {
      max-width: 100% !important;
      height: auto;
      break-inside: avoid !important;
      page-break-inside: avoid !important;
    }
    ${scopeSelector} strong:not([data-font-weight]):not([style*="font-weight"]), ${scopeSelector} b:not([data-font-weight]):not([style*="font-weight"]), ${scopeSelector} h1:not([data-font-weight]):not([style*="font-weight"]), ${scopeSelector} h2:not([data-font-weight]):not([style*="font-weight"]), ${scopeSelector} h3:not([data-font-weight]):not([style*="font-weight"]) { font-weight: ${Number(fontWeight) >= 700 ? '800' : '700'}; }
    ${scopeSelector} [data-font-weight] { paint-order: stroke fill; }
    ${scopeSelector} em, ${scopeSelector} i { font-style: italic; }
    ${scopeSelector} u { text-decoration: underline; }
    ${scopeSelector} a.word-hyperlink,
    ${scopeSelector} a[href] {
      color: #1d4ed8;
      text-decoration: underline;
      text-underline-offset: 2px;
      text-decoration-thickness: 1px;
      unicode-bidi: isolate;
      cursor: text;
    }
    ${scopeSelector} a.word-hyperlink-excel { color: #047857; }
    ${scopeSelector} a.word-hyperlink-word { color: #1d4ed8; }
    ${scopeSelector} a.word-hyperlink-canva { color: #6d28d9; }
    ${scopeSelector} a.word-hyperlink-file { color: #0f766e; }
    ${scopeSelector} a.word-hyperlink-internal { color: #b45309; text-decoration-style: dashed; }
    ${scopeSelector} .no-print, ${scopeSelector} .word-hyperlink-popover, ${scopeSelector} .word-hyperlink-badge, ${scopeSelector} .shape-selection-overlay, ${scopeSelector} .shape-resize-handle, ${scopeSelector} .image-selection-overlay, ${scopeSelector} .image-resize-handle, ${scopeSelector} [data-print-margin-guide="true"], ${scopeSelector} [data-preview-guide="true"], ${scopeSelector} [data-print-hide="true"], ${scopeSelector} button { display: none !important; }
    ${HANDWRITING_FONT_CSS_SELECTORS.map(
      (fam) => `${scopeSelector} [style*="${fam}"]`
    ).join(',\n    ')},
    ${scopeSelector} [data-handwriting-font="true"] {
      line-height: ${Math.max(lineSpacing, 1.72)} !important;
      word-spacing: ${wordSpacingPt < 1.8 ? '1.8pt' : wordSpacingCss} !important;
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

  const sandboxWidthMm = Math.max(
    20,
    Math.round((metrics.widthMm - (metrics.marginsCm.left + metrics.marginsCm.right) * 10) * 1000) / 1000
  );
  const sandboxStyleHash = [
    sandboxWidthMm,
    metrics.capacity.fontFamily,
    metrics.capacity.fontWeight,
    metrics.capacity.fontSizePt,
    metrics.capacity.lineSpacing,
    metrics.capacity.wordSpacingCss,
    metrics.capacity.letterSpacingCss,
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
        width: ${sandboxWidthMm}mm !important;
        min-width: ${sandboxWidthMm}mm !important;
        max-width: ${sandboxWidthMm}mm !important;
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

  const sandboxLetterSpacing =
    metrics.capacity.direction === 'rtl' ? '0px' : (metrics.capacity.letterSpacingCss || '0px');
  measurementSandbox.style.setProperty('width', `${sandboxWidthMm}mm`, 'important');
  measurementSandbox.style.setProperty('min-width', `${sandboxWidthMm}mm`, 'important');
  measurementSandbox.style.setProperty('max-width', `${sandboxWidthMm}mm`, 'important');
  measurementSandbox.style.direction = metrics.capacity.direction || 'rtl';
  measurementSandbox.style.textAlign = metrics.capacity.textAlign || 'right';
  measurementSandbox.style.fontFamily = metrics.capacity.fontFamily || "'Amiri', serif";
  measurementSandbox.style.fontWeight = metrics.capacity.fontWeight || '400';
  measurementSandbox.style.fontVariationSettings = `"wght" ${Math.min(900, Math.max(100, parseInt(metrics.capacity.fontWeight || '400', 10) || 400))}`;
  measurementSandbox.style.fontSize = `${metrics.capacity.fontSizePt || 14}pt`;
  measurementSandbox.style.lineHeight = `${metrics.capacity.lineSpacing || 1.15}`;
  measurementSandbox.style.wordSpacing = metrics.capacity.wordSpacingCss || '0px';
  measurementSandbox.style.letterSpacing = sandboxLetterSpacing;
  (measurementSandbox.style as any).webkitTextSizeAdjust = '100%';
  (measurementSandbox.style as any).textSizeAdjust = '100%';
  return measurementSandbox;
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
    const measuredHeight = sandbox.offsetHeight || sandbox.getBoundingClientRect().height;
    return measuredHeight > 0 ? measuredHeight : null;
  } catch {
    return null;
  }
}

const BLOCK_HEIGHT_CACHE_MAX = 2500;
const blockHeightCache = new Map<string, number>();

function buildBlockMeasureSignature(metrics: UnifiedPaperMetrics, wrapperOpen: string): string {
  const fontsSig =
    typeof document !== 'undefined' && 'fonts' in document
      ? `${document.fonts.status}:${document.fonts.size}`
      : 'ssr';
  return [
    metrics.widthMm,
    metrics.marginsCm.left,
    metrics.marginsCm.right,
    metrics.capacity.fontFamily,
    metrics.capacity.fontWeight,
    metrics.capacity.fontSizePt,
    metrics.capacity.lineSpacing,
    metrics.capacity.wordSpacingCss,
    metrics.capacity.letterSpacingCss,
    metrics.capacity.paragraphSpacingBeforePt,
    metrics.capacity.paragraphSpacingAfterPt,
    metrics.capacity.firstLineIndentCss,
    metrics.capacity.textAlign,
    metrics.capacity.direction,
    fontsSig,
    wrapperOpen,
  ].join('|');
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

function resolveBlocksHeightsPx(
  blocks: string[],
  metrics: UnifiedPaperMetrics,
  wrapperOpen: string = '',
  wrapperClose: string = ''
): number[] {
  if (blocks.length === 0) return [];
  const canCache = typeof document !== 'undefined';
  const sig = canCache ? buildBlockMeasureSignature(metrics, wrapperOpen) : '';
  const heights: number[] = new Array(blocks.length);
  const uncachedIndices: number[] = [];
  const uncachedBlocks: string[] = [];

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    const cacheableBlock = canCache && block.length < 24_000 && !block.includes('data-word-caret');
    if (cacheableBlock) {
      const key = `${sig}::${block}`;
      const cached = blockHeightCache.get(key);
      if (cached !== undefined) {
        blockHeightCache.delete(key);
        blockHeightCache.set(key, cached);
        heights[i] = cached;
        continue;
      }
    }
    uncachedIndices.push(i);
    uncachedBlocks.push(block);
  }

  if (uncachedBlocks.length > 0) {
    const batch = measureBlocksBatchHeightsPx(uncachedBlocks, metrics, wrapperOpen, wrapperClose);
    for (let u = 0; u < uncachedIndices.length; u++) {
      const origIdx = uncachedIndices[u];
      const block = uncachedBlocks[u];
      const measured =
        batch && batch[u] > 0
          ? batch[u]
          : estimateHtmlBlockHeightPx(block, metrics, wrapperOpen, wrapperClose);
      heights[origIdx] = measured;

      if (canCache && measured > 0 && block.length < 24_000 && !block.includes('data-word-caret')) {
        if (blockHeightCache.size >= BLOCK_HEIGHT_CACHE_MAX) {
          const oldest = blockHeightCache.keys().next().value;
          if (oldest !== undefined) blockHeightCache.delete(oldest);
        }
        blockHeightCache.set(`${sig}::${block}`, measured);
      }
    }
  }

  return heights;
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
    .replace(/\sdata-flow-item-id=["'][^"']*["']/gi, '');
}

interface DomSplitPoint {
  type: 'text' | 'afterNode';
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
        points.push({ type: 'afterNode', node: el, offset: 0 });
      }
      continue;
    }
    const tNode = curr as Text;
    if (tNode.parentElement?.closest('[data-word-caret="1"]')) continue;
    const text = tNode.nodeValue || '';
    if (!text) continue;

    for (let idx = 0; idx < text.length; idx++) {
      const ch = text[idx];
      if (/\s|[،,.;:!?\-\u060C\u061B]/.test(ch)) {
        const splitPos = idx + 1;
        if (splitPos > 0 && splitPos <= text.length) {
          points.push({ type: 'text', node: tNode, offset: splitPos });
        }
      }
    }
    if (!/\s$/.test(text) && text.length > 0) {
      points.push({ type: 'text', node: tNode, offset: text.length });
    }
  }
  return points;
}

function splitElementAtPoint(
  rootEl: HTMLElement,
  point: DomSplitPoint,
  buildContainers: (frag1: DocumentFragment, frag2: DocumentFragment) => [HTMLElement, HTMLElement]
): [string, string] | null {
  try {
    const range1 = document.createRange();
    range1.setStart(rootEl, 0);
    if (point.type === 'text') {
      range1.setEnd(point.node, point.offset);
    } else {
      range1.setEndAfter(point.node);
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

    const [c1, c2] = buildContainers(frag1, frag2);
    const hasContent1 = Boolean(
      c1.textContent?.trim() || c1.querySelector('img, table, svg, [data-word-shape], [data-word-caret="1"]')
    );
    const hasContent2 = Boolean(
      c2.textContent?.trim() || c2.querySelector('img, table, svg, [data-word-shape], [data-word-caret="1"]')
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
  minPart1Lines: number = 0.8,
  minPart2Lines: number = 0.6,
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
    const pair = buildPair(points[mid]);
    if (!pair) {
      if (mid < points.length / 2) {
        lo = mid + 1;
      } else {
        hi = mid - 1;
      }
      continue;
    }
    const h = measurePrefixAndPart(pair[0]);
    if (h <= maxPageHeightPx) {
      bestIdx = mid;
      bestPair = pair;
      lo = mid + 1;
    } else {
      hi = mid - 1;
    }
  }

  // If binary search hit invalid point at boundary, scan nearby indices cleanly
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

  // Enforce Widows guard: if part2 is a tiny 1-line orphan, pull 1 line back into part2 when safe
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

  // Orphans guard: require at least ~1 line available on the current page before splitting
  if (maxAvailableHeightPx < lineHeightPx * 0.85) {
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

            // Try splitting the boundary <li> itself if space remains (handles 1-item/2-item huge lists AND long Arabic bullets!)
            if (fittingCount < liEls.length) {
              const boundaryLi = liEls[fittingCount];
              const liTextWords = (boundaryLi.textContent || '').trim().split(/\s+/).filter(Boolean);
              const prevPrefixHtml = fittingCount > 0
                ? `${prefixBlocksHtml}${makeListHtml(liEls.slice(0, fittingCount).map((li) => li.outerHTML), 'start')}`
                : prefixBlocksHtml;
              const usedPrevH = prevPrefixHtml
                ? (measureAssembledHtmlHeightPx(prevPrefixHtml, metrics, wrapperOpen, wrapperClose) ?? 0)
                : 0;
              const remainingAfterPrefix = effectivePageLimit - usedPrevH;

              if (liTextWords.length >= 2 && remainingAfterPrefix >= lineHeightPx * 0.85) {
                const liFlowId = nextListItemFlowId(boundaryLi.outerHTML);
                const listOpenStartAttr = tag === 'ol' && baseStartNum > 1 ? ` start="${baseStartNum}"` : '';
                const listOpenTag = `<${tag}${cleanAttrs}${listOpenStartAttr} data-flow-id="${flowId}" data-flow-part="start">`;
                const listCloseTag = `</${tag}>`;
                const liSplit = binarySearchDomElementSplit(
                  boundaryLi,
                  effectivePageLimit,
                  metrics,
                  (pt) =>
                    splitElementAtPoint(boundaryLi, pt, (frag1, frag2) => {
                      const li1 = boundaryLi.cloneNode(false) as HTMLElement;
                      li1.appendChild(frag1);
                      li1.setAttribute('data-flow-item-id', liFlowId);
                      li1.setAttribute('data-flow-part', 'start');

                      const li2 = boundaryLi.cloneNode(false) as HTMLElement;
                      li2.appendChild(frag2);
                      li2.setAttribute('data-flow-item-id', liFlowId);
                      li2.setAttribute('data-flow-part', 'cont');
                      return [li1, li2];
                    }),
                  fittingCount > 0
                    ? `${prefixBlocksHtml}${listOpenTag}${liEls.slice(0, fittingCount).map((l) => l.outerHTML).join('')}`
                    : `${prefixBlocksHtml}${listOpenTag}`,
                  wrapperOpen,
                  wrapperClose,
                  0.8,
                  0.6,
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
  if (words.length < 2 && brCount < 1) {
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
            splitElementAtPoint(rootEl, pt, (frag1, frag2) => {
              const container1 = rootEl.cloneNode(false) as HTMLElement;
              container1.appendChild(frag1);
              container1.setAttribute('data-flow-id', flowId);
              container1.setAttribute('data-flow-part', 'start');

              const container2 = rootEl.cloneNode(false) as HTMLElement;
              container2.appendChild(frag2);
              container2.setAttribute('data-flow-id', flowId);
              container2.setAttribute('data-flow-part', 'cont');
              // Clear first-line indent on split continuation paragraph so it flows naturally
              if (!rootEl.hasAttribute('data-newspaper-columns') && !container2.style.textIndent) {
                container2.style.textIndent = '0px';
              }
              return [container1, container2];
            }),
          prefixBlocksHtml,
          wrapperOpen,
          wrapperClose,
          0.8,
          0.6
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
          const isShapeBlock = Boolean(
            el.hasAttribute('data-word-shape') ||
            el.classList.contains('word-shape-wrapper') ||
            el.closest('[data-word-shape="true"]')
          );
          if (
            !isShapeBlock &&
            !el.textContent?.trim() &&
            !el.querySelector('img, table, hr, br, input, iframe, svg, [data-word-shape], .word-shape-wrapper, [data-word-caret]')
          ) {
            return;
          }

          const tag = el.tagName.toLowerCase();
          const isBreakMarker =
            el.hasAttribute('data-manual') ||
            el.hasAttribute('data-page-break') ||
            el.classList.contains('word-page-break') ||
            el.classList.contains('page-break');

          // Sanitize any pasted page-level / hard height/overflow/break locks on structural content containers (preserve custom shape dimensions)
          if (el.style && !isShapeBlock) {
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
            if (el.style.whiteSpace === 'nowrap' || el.style.whiteSpace === 'pre' || el.style.whiteSpace === 'pre-wrap') {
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
          if (!isShapeBlock) {
            el.querySelectorAll<HTMLElement>('p, li, div, span, strong, b, em, i, u, mark, blockquote, h1, h2, h3, h4, h5, h6').forEach((subEl) => {
              if (subEl.closest('[data-word-shape="true"]') || subEl.hasAttribute('data-word-shape')) return;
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
                if (subEl.style.whiteSpace === 'nowrap' || subEl.style.whiteSpace === 'pre' || subEl.style.whiteSpace === 'pre-wrap') {
                  subEl.style.whiteSpace = '';
                }
              }
            });
          }

          const styleAttr = (el.getAttribute('style') || '').trim();
          const hasVisibleBackground =
            /background(?:-color)?\s*:\s*(?!transparent\b|inherit\b|initial\b|none\b|#fff(?:fff)?\b|rgb\(\s*255\s*,\s*255\s*,\s*255\s*\)|rgba\(\s*[^,]+,\s*[^,]+,\s*[^,]+,\s*0(?:\.0+)?\s*\))/i.test(styleAttr);
          const hasVisibleBorder =
            /border(?:-top|-bottom|-left|-right)?\s*:\s*(?!none\b|0(?:px|pt|cm|em)?\b)/i.test(styleAttr);

          const isStyledCardOrLayout =
            isShapeBlock ||
            el.hasAttribute('data-newspaper-columns') ||
            /display\s*:\s*flex/i.test(styleAttr) ||
            /display\s*:\s*grid/i.test(styleAttr) ||
            hasVisibleBorder ||
            hasVisibleBackground ||
            el.hasAttribute('data-flow-id') ||
            isBreakMarker ||
            Boolean(el.querySelector('table, svg, [data-word-shape]'));

          const hasBlockChildren = Array.from(el.children).some((ch) =>
            ['P', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'BLOCKQUOTE', 'DIV', 'SECTION', 'ARTICLE', 'HR'].includes(ch.tagName)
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
  '<div class="word-page-break page-break w-full select-none" contenteditable="false" data-manual="true" data-page-break="manual" role="separator" aria-label="فاصل صفحات" style="display: block; break-after: page; page-break-after: always; clear: both; height: 0px; min-height: 0px; max-height: 0px; margin: 0px; padding: 0px; border: none; user-select: none; pointer-events: none; overflow: hidden;"></div>';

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

        if (primary.tagName === 'UL' || primary.tagName === 'OL' || primary.hasAttribute('data-newspaper-columns')) {
          while (cont.firstChild) {
            primary.appendChild(cont.firstChild);
          }
        } else {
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
        }
        cont.remove();
      }
      primary.removeAttribute('data-flow-id');
      primary.removeAttribute('data-flow-part');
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
  return (
    /^<h[1-6]\b/i.test(trimmed) ||
    /data-keep-with-next=["']true["']/i.test(trimmed) ||
    /(?:break-after|page-break-after)\s*:\s*avoid/i.test(trimmed)
  );
}

function isPageBreakBeforeBlock(blockHtml: string): boolean {
  const trimmed = blockHtml.trim();
  return (
    /data-page-break-before=["']true["']/i.test(trimmed) ||
    /(?:break-before|page-break-before)\s*:\s*(?:page|always)/i.test(trimmed)
  );
}

/**
 * Paginates an individual continuous HTML section based on exact pixel height capacity
 * Takes into account headings (Keep-With-Next), page-break-before, Orphans & Widows control, lists, tables, and wrapping.
 */
function paginateSection(
  sectionHtml: string,
  metrics: UnifiedPaperMetrics
): string[] {
  if (!sectionHtml || !sectionHtml.trim()) {
    return ['<p><br></p>'];
  }

  // Exact usable body height per page synchronized across editor, preview, and PDF export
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
    if (trimmed.includes('data-word-caret') || trimmed.includes('data-enter-line')) return false;
    if (/<(?:img|table|hr|canvas|svg|iframe)\b|data-word-shape|word-shape-wrapper/i.test(trimmed)) return false;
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

  // Resolve block heights incrementally using cached measurements for unchanged blocks
  const blockHeights = resolveBlocksHeightsPx(blocks, metrics, wrapperOpen, wrapperClose);
  let totalBlockHeightSum = 0;
  for (let i = 0; i < blockHeights.length; i++) {
    totalBlockHeightSum += blockHeights[i];
  }

  // Quick single-page fit check without redundant full-document DOM layout on large multi-page docs
  if (totalBlockHeightSum <= maxPageHeightPx * 0.85) {
    return [assemblePage(blocks)];
  }
  if (totalBlockHeightSum <= maxPageHeightPx * 1.35) {
    const fullSectionMeasured = measureAssembledHtmlHeightPx(blocks.join(''), metrics, wrapperOpen, wrapperClose);
    if (fullSectionMeasured !== null && fullSectionMeasured <= maxPageHeightPx) {
      return [assemblePage(blocks)];
    }
  }

  const pages: string[] = [];
  let currentPageBlocks: string[] = [];
  let currentHeightPx = 0;

  const isBlockSplittableTag = (htmlBlock: string) =>
    /^<(?:p|div|ul|ol|blockquote|pre|section|article)\b/i.test(htmlBlock.trim()) &&
    !/<(?:table|img|svg|hr)\b|data-word-shape|word-shape-wrapper/i.test(htmlBlock);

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

    // Honor explicit paragraph setting "فاصل صفحة قبل" (break-before: page) naturally without manual barriers
    if (currentPageBlocks.length > 0 && isPageBreakBeforeBlock(block)) {
      pushCompletedPage(currentPageBlocks, true);
      currentPageBlocks = [];
      currentHeightPx = 0;
      pushAndSplitRemainingBlock(block, blockHeight);
      continue;
    }

    const candidateBlocks = [...currentPageBlocks, block];
    const optimisticTotalPx = currentHeightPx + blockHeight;
    // Measure exact margin-collapsed height when approaching or crossing page boundary
    const nearOrOverBoundary = optimisticTotalPx > maxPageHeightPx - lineHeightPx * 3.5;
    const candidateHeight = nearOrOverBoundary
      ? measurePageBlocksHeight(candidateBlocks, optimisticTotalPx)
      : optimisticTotalPx;

    // Keep-With-Next: never orphan a heading (h1-h6 or paragraph with break-after: avoid) alone at bottom of a page
    if (currentPageBlocks.length > 0 && isKeepWithNextHeadingBlock(block) && i + 1 < blocks.length) {
      const nextBlockH = blockHeights[i + 1];
      const minFollowHeight = Math.min(nextBlockH, lineHeightPx * 2.1);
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

    // Re-measure true margin-collapsed height of currentPageBlocks before computing remaining space for splitting!
    const actualCurrentHeightPx =
      currentPageBlocks.length > 0
        ? measurePageBlocksHeight(currentPageBlocks, currentHeightPx)
        : 0;
    const remainingSpacePx = Math.max(0, maxPageHeightPx - actualCurrentHeightPx);

    // Block does NOT fit completely on current page -> split paragraph/list cleanly right against currentPageBlocks!
    const isSplittable = isBlockSplittableTag(block);
    if (isSplittable && currentPageBlocks.length > 0 && remainingSpacePx >= lineHeightPx * 0.85) {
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
  blockHeightCache.clear();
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
        metrics.capacity.fontWeight,
        metrics.capacity.fontSizePt,
        metrics.capacity.lineSpacing,
        metrics.capacity.lineHeightPx,
        metrics.capacity.wordSpacingCss,
        metrics.capacity.letterSpacingCss,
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
    const hasMedia = /<(?:img|table|canvas|svg|iframe)\b|data-word-shape|word-shape-wrapper/i.test(htmlContent);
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
    const secHasMeaning = hasMeaningfulContent(rawSec);
    const hasExplicitBlockOrContent =
      secHasMeaning ||
      /<(?:p|div|li|h[1-6]|br|hr)\b/i.test(rawSec || '');
    if (i === 0 && !hasExplicitBlockOrContent && sections.length > 1) {
      continue;
    }
    if (i > 0 && i < sections.length - 1 && !secHasMeaning) {
      continue;
    }
    if (i === sections.length - 1 && !secHasMeaning && resultPages.length > 0) {
      const prevHasMeaning = hasMeaningfulContent(resultPages[resultPages.length - 1]);
      if (!prevHasMeaning || !hasExplicitBlockOrContent) {
        continue;
      }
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
  printableHeightCm?: number;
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
    printableHeightCm: metrics.printableHeightCm,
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
  const exactPhysicalPx =
    ctx.paperMetrics.printableHeightCm && ctx.paperMetrics.printableHeightCm > 0
      ? ctx.paperMetrics.printableHeightCm * CSS_PX_PER_CM
      : layout.printableHeightPx;
  const effectiveBase = Math.min(layout.printableHeightPx, exactPhysicalPx);
  const safetyBufferPx = layout.paddingBottomPx < 6 ? 4 : 2;
  const maxAllowedH = Math.max(120, Math.floor(effectiveBase) - safetyBufferPx);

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

const CANVA_ARABIC_CHAR_REGEX = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;

/**
 * استخراج نص منسق يحافظ على اتجاه RTL وبنية الفقرات والعناوين وقوائم الترقيم (1. ، •) والجداول
 * عند تجهيز محتوى حاوية المحرر لمنصات الذكاء الاصطناعي و Canva.
 */
export function extractStructuredRtlTextFromHtml(html: string): string {
  const raw = (html || '').trim();
  if (!raw) return '';

  const cleanText = (s: string) =>
    s
      .replace(/[\u200B\uFEFF]/g, '')
      .replace(/\u00A0/g, ' ')
      .replace(/[ \t]+/g, ' ');

  if (typeof document === 'undefined') {
    return raw
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/(p|div|h[1-6]|li|tr|blockquote)>/gi, '\n')
      .replace(/<[^>]+>/g, ' ')
      .replace(/&nbsp;/gi, ' ')
      .replace(/[ \t]+\n/g, '\n')
      .replace(/\n[ \t]+/g, '\n')
      .replace(/\n{3,}/g, '\n\n')
      .trim();
  }

  try {
    const container = document.createElement('div');
    container.innerHTML = raw;
    container.querySelectorAll('[data-word-caret], [data-manual-page-break], [data-page-break], script, style').forEach((n) => n.remove());

    const lines: string[] = [];

    const readInlineText = (node: Node): string => {
      if (node.nodeType === Node.TEXT_NODE) {
        return cleanText(node.nodeValue || '');
      }
      if (node.nodeType !== Node.ELEMENT_NODE) return '';
      const el = node as HTMLElement;
      const tag = el.tagName.toLowerCase();
      if (tag === 'br') return '\n';
      let out = '';
      el.childNodes.forEach((ch) => {
        out += readInlineText(ch);
      });
      return out;
    };

    const walkBlocks = (parent: Node) => {
      parent.childNodes.forEach((node) => {
        if (node.nodeType === Node.TEXT_NODE) {
          const txt = cleanText(node.nodeValue || '').trim();
          if (txt) lines.push(txt);
          return;
        }
        if (node.nodeType !== Node.ELEMENT_NODE) return;
        const el = node as HTMLElement;
        const tag = el.tagName.toLowerCase();

        if (tag === 'ol' || tag === 'ul') {
          const isOrdered = tag === 'ol';
          const startNum = isOrdered ? Math.max(1, parseInt(el.getAttribute('start') || '1', 10) || 1) : 1;
          let itemIdx = 0;
          Array.from(el.children).forEach((ch) => {
            if (ch.tagName.toLowerCase() === 'li') {
              const liClone = ch.cloneNode(true) as HTMLElement;
              liClone.querySelectorAll('ol, ul').forEach((nested) => nested.remove());
              const liText = readInlineText(liClone).replace(/\n+/g, ' ').trim();
              if (liText) {
                const prefix = isOrdered ? `${startNum + itemIdx}. ` : '• ';
                lines.push(`${prefix}${liText}`);
                itemIdx++;
              }
              ch.querySelectorAll(':scope > ol, :scope > ul').forEach((nested) => {
                walkBlocks(nested);
              });
            } else {
              walkBlocks(ch);
            }
          });
          lines.push('');
          return;
        }

        if (tag === 'table') {
          el.querySelectorAll('tr').forEach((tr) => {
            const cells = Array.from(tr.querySelectorAll('th, td')).map((cell) =>
              readInlineText(cell).replace(/\n+/g, ' ').trim()
            );
            if (cells.some(Boolean)) {
              lines.push(cells.join(' | '));
            }
          });
          lines.push('');
          return;
        }

        if (
          tag === 'p' ||
          tag === 'h1' ||
          tag === 'h2' ||
          tag === 'h3' ||
          tag === 'h4' ||
          tag === 'h5' ||
          tag === 'h6' ||
          tag === 'blockquote' ||
          tag === 'li' ||
          tag === 'pre'
        ) {
          const hasNestedBlocks = Boolean(el.querySelector('p, h1, h2, h3, h4, h5, h6, ol, ul, table, blockquote'));
          if (hasNestedBlocks) {
            walkBlocks(el);
            return;
          }
          const txt = readInlineText(el)
            .split('\n')
            .map((l) => l.trim())
            .filter(Boolean)
            .join('\n');
          if (txt) {
            lines.push(txt);
            if (tag !== 'li') {
              // فصل حدود الفقرات والعناوين بسطر فارغ لضمان عدم اندماج فقرتين عند التصدير أو المعالجة
              lines.push('');
            }
          }
          return;
        }

        if (tag === 'div' || tag === 'section' || tag === 'article' || tag === 'main') {
          const hasBlockChildren = Array.from(el.children).some((ch) =>
            ['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'OL', 'UL', 'TABLE', 'BLOCKQUOTE', 'PRE'].includes(
              ch.tagName
            )
          );
          if (hasBlockChildren) {
            walkBlocks(el);
          } else {
            const txt = readInlineText(el).trim();
            if (txt) {
              lines.push(txt);
              lines.push('');
            }
          }
          return;
        }

        const inlineTxt = readInlineText(el).trim();
        if (inlineTxt) lines.push(inlineTxt);
      });
    };

    walkBlocks(container);
    return lines
      .join('\n')
      .replace(/[ \t]+\n/g, '\n')
      .replace(/\n[ \t]+/g, '\n')
      .replace(/\n{3,}/g, '\n\n')
      .trim();
  } catch {
    return raw.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
  }
}

/**
 * استخراج النص المحدد داخل حاوية المحرر مع الحفاظ على ترقيم القوائم والفقرات واتجاه RTL.
 */
export function extractStructuredRtlSelection(range?: Range | null): string {
  if (typeof window === 'undefined' || typeof document === 'undefined') return '';
  try {
    const sel = window.getSelection();
    const targetRange = range || (sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : null);
    if (!targetRange || targetRange.collapsed) return '';

    const anchorEl =
      targetRange.commonAncestorContainer.nodeType === Node.ELEMENT_NODE
        ? (targetRange.commonAncestorContainer as HTMLElement)
        : targetRange.commonAncestorContainer.parentElement;

    if (anchorEl && !anchorEl.closest('[data-word-target="body"]')) {
      return '';
    }

    const temp = document.createElement('div');
    temp.setAttribute('dir', 'rtl');
    temp.appendChild(targetRange.cloneContents());

    const ancestorList = anchorEl?.closest('ol, ul') as HTMLElement | null;
    if (ancestorList && !temp.querySelector('ol, ul') && temp.querySelector('li')) {
      const wrapper = document.createElement(ancestorList.tagName.toLowerCase());
      if (ancestorList.tagName.toLowerCase() === 'ol') {
        const firstSelectedLi = anchorEl?.closest('li');
        if (firstSelectedLi) {
          const allLis = Array.from(ancestorList.children).filter((c) => c.tagName === 'LI');
          const idx = allLis.indexOf(firstSelectedLi);
          const baseStart = Math.max(1, parseInt(ancestorList.getAttribute('start') || '1', 10) || 1);
          if (idx >= 0) wrapper.setAttribute('start', String(baseStart + idx));
        }
      }
      while (temp.firstChild) wrapper.appendChild(temp.firstChild);
      temp.appendChild(wrapper);
    }

    const structured = extractStructuredRtlTextFromHtml(temp.innerHTML);
    return structured || targetRange.toString().trim();
  } catch {
    return '';
  }
}

export type ScopedEditorRtlMode = 'paragraph' | 'selection' | 'currentPage' | 'allPages';

/**
 * استخراج نص جميع صفحات المستند بالترتيب مع الحفاظ على بنية الفقرات والترقيم واتجاه RTL.
 */
export function extractStructuredRtlTextFromPages(pageHtmls: string[]): string {
  if (!Array.isArray(pageHtmls) || pageHtmls.length === 0) return '';
  return pageHtmls
    .map((html) => extractStructuredRtlTextFromHtml(html || '').trim())
    .filter(Boolean)
    .join('\n\n')
    .trim();
}

/**
 * استخراج النص المستهدف حسب النطاق المختار في استديوهات الذكاء الاصطناعي:
 * - paragraph: الفقرة المحددة التي يقف فيها المؤشر حالياً بدقة
 * - selection: النص المحدد فقط عبر Selection أو savedSelectionRange
 * - currentPage: الصفحة النشطة التي يقف فيها المؤشر فقط
 * - allPages: كامل صفحات المستند بالترتيب
 */
export function extractScopedEditorRtlText(params: {
  scope: ScopedEditorRtlMode;
  savedSelectionRange?: Range | null;
  activePageHtml?: string;
  pageHtmls?: string[];
  fullDocumentHtml?: string;
}): string {
  const { scope, savedSelectionRange, activePageHtml = '', pageHtmls = [], fullDocumentHtml = '' } = params;

  if (scope === 'paragraph') {
    if (typeof window !== 'undefined' && typeof document !== 'undefined') {
      const sel = window.getSelection();
      const liveRange = sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : null;
      const liveAnchor = liveRange
        ? liveRange.startContainer.nodeType === Node.ELEMENT_NODE
          ? (liveRange.startContainer as HTMLElement)
          : liveRange.startContainer.parentElement
        : null;
      const isLiveInBody = Boolean(liveAnchor?.closest?.('[data-word-target="body"]'));
      const effectiveRange = isLiveInBody && liveRange ? liveRange : savedSelectionRange;

      if (effectiveRange && document.contains(effectiveRange.startContainer)) {
        const anchorEl =
          effectiveRange.startContainer.nodeType === Node.ELEMENT_NODE
            ? (effectiveRange.startContainer as HTMLElement)
            : effectiveRange.startContainer.parentElement;
        const paraEl = anchorEl?.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, tr, div[data-word-block]') as HTMLElement | null;
        if (paraEl) {
          const paraText = extractStructuredRtlTextFromHtml(paraEl.outerHTML || paraEl.innerHTML);
          if (paraText) return paraText;
        }
      }
    }
    if (activePageHtml) {
      if (typeof DOMParser !== 'undefined') {
        try {
          const doc = new DOMParser().parseFromString(activePageHtml, 'text/html');
          const firstP = doc.querySelector('p, h1, h2, h3, h4, h5, h6, li, blockquote');
          if (firstP) {
            const pText = extractStructuredRtlTextFromHtml(firstP.outerHTML || firstP.innerHTML);
            if (pText) return pText;
          }
        } catch {}
      }
      return extractStructuredRtlTextFromHtml(activePageHtml).split('\n')[0] || '';
    }
    return '';
  }

  if (scope === 'selection') {
    if (typeof window !== 'undefined' && typeof document !== 'undefined') {
      const sel = window.getSelection();
      const liveRange = sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : null;
      const liveAnchor = liveRange
        ? liveRange.startContainer.nodeType === Node.ELEMENT_NODE
          ? (liveRange.startContainer as HTMLElement)
          : liveRange.startContainer.parentElement
        : null;
      const isLiveInBody = Boolean(liveAnchor?.closest?.('[data-word-target="body"]'));

      if (isLiveInBody && liveRange && !liveRange.collapsed) {
        return extractStructuredRtlSelection(liveRange);
      }
      if (
        savedSelectionRange &&
        !savedSelectionRange.collapsed &&
        document.contains(savedSelectionRange.startContainer)
      ) {
        return extractStructuredRtlSelection(savedSelectionRange);
      }
    }
    return '';
  }

  if (scope === 'currentPage') {
    return extractStructuredRtlTextFromHtml(activePageHtml);
  }

  // allPages
  const fromPages = extractStructuredRtlTextFromPages(pageHtmls);
  if (fromPages) return fromPages;
  return extractStructuredRtlTextFromHtml(fullDocumentHtml);
}

/**
 * تطبيع وتنقية المحتوى والتنسيقات القادمة من Canva أو المنصات الذكية
 * لضمان التوافق التام مع أبعاد صفحة المحرر (مثل A4)، واتجاه dir="rtl"،
 * ومحاذاة النقاط والأرقام في بداية السطر يميناً، ومنع التضييق أو التكسّر العمودي أو القص اليساري.
 */
export function normalizeCanvaImportedHtml(rawHtml: string, lineSpacingVal: number = 1.6): string {
  const html = (rawHtml || '')
    .trim()
    .replace(/^```(?:html|xml|xhtml)?\s*\n?/i, '')
    .replace(/\n?```\s*$/i, '')
    .replace(/<!DOCTYPE[^>]*>/gi, '')
    .replace(/<\/?(?:html|head|body)[^>]*>/gi, '')
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<o:p>\s*<\/o:p>/gi, '')
    .trim();

  if (!html) return '';
  if (typeof document === 'undefined') return stripRandomKashidaAndNormalizeArabic(html);

  try {
    const host = document.createElement('div');
    host.innerHTML = html;

    host
      .querySelectorAll('script, style, meta, link, title, xml, head, noscript, iframe, object, embed, button, input, select, textarea')
      .forEach((n) => n.remove());

    let unwrapped = true;
    let passes = 0;
    while (unwrapped && passes < 6) {
      unwrapped = false;
      passes++;
      const wrappers = Array.from(
        host.querySelectorAll<HTMLElement>('section, article, main, aside, header, footer, figure, form, fieldset, center, div')
      );
      for (const el of wrappers) {
        if (!el.parentNode) continue;
        if (
          el.hasAttribute('data-newspaper-columns') ||
          el.hasAttribute('data-word-shape') ||
          el.hasAttribute('data-editor-shape') ||
          el.classList.contains('word-shape-wrapper')
        ) {
          continue;
        }
        const hasBlockChildren = Array.from(el.children).some((ch) =>
          ['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'OL', 'UL', 'TABLE', 'BLOCKQUOTE', 'PRE', 'HR', 'SECTION', 'ARTICLE'].includes(
            ch.tagName
          )
        );
        if (el.tagName !== 'DIV' || hasBlockChildren) {
          while (el.firstChild) {
            el.parentNode.insertBefore(el.firstChild, el);
          }
          el.remove();
          unwrapped = true;
        }
      }
    }

    host.querySelectorAll<HTMLElement>('div, pre').forEach((blk) => {
      if (!blk.parentNode) return;
      if (
        blk.hasAttribute('data-newspaper-columns') ||
        blk.hasAttribute('data-word-shape') ||
        blk.hasAttribute('data-editor-shape') ||
        blk.classList.contains('word-shape-wrapper')
      ) {
        return;
      }
      const p = document.createElement('p');
      if (blk.getAttribute('dir')) p.setAttribute('dir', blk.getAttribute('dir')!);
      if (blk.style?.textAlign) p.style.textAlign = blk.style.textAlign;
      if (blk.style?.fontWeight) p.style.fontWeight = blk.style.fontWeight;
      if (blk.style?.fontStyle) p.style.fontStyle = blk.style.fontStyle;
      if (blk.style?.color) p.style.color = blk.style.color;
      while (blk.firstChild) p.appendChild(blk.firstChild);
      if (!p.textContent?.trim() && !p.querySelector('img, table, br, svg')) {
        p.innerHTML = '<br>';
      }
      blk.parentNode.replaceChild(p, blk);
    });

    const fullText = host.textContent || '';
    const docIsRtl = CANVA_ARABIC_CHAR_REGEX.test(fullText) || !/[a-zA-Z]{4,}/.test(fullText);

    host.querySelectorAll<HTMLElement>('*').forEach((el) => {
      if (
        el.hasAttribute('data-word-shape') ||
        el.hasAttribute('data-editor-shape') ||
        el.closest('[data-word-shape="true"], [data-editor-shape="true"], .word-shape-wrapper')
      ) {
        return;
      }

      const tag = el.tagName.toLowerCase();
      Array.from(el.attributes).forEach((attr) => {
        if (attr.name.toLowerCase().startsWith('on')) {
          el.removeAttribute(attr.name);
        }
      });

      el.style.position = '';
      el.style.top = '';
      el.style.left = '';
      el.style.right = '';
      el.style.bottom = '';
      el.style.float = '';
      el.style.transform = '';
      el.style.writingMode = '';
      el.style.textOrientation = '';
      el.style.clip = '';
      el.style.clipPath = '';
      if (!el.hasAttribute('data-newspaper-columns')) {
        el.style.columnCount = '';
        el.style.columns = '';
        el.style.columnWidth = '';
      }
      if (el.style.overflow === 'hidden' || el.style.overflowX === 'hidden' || el.style.overflowY === 'hidden') {
        el.style.overflow = '';
        el.style.overflowX = '';
        el.style.overflowY = '';
      }
      if (el.style.whiteSpace === 'nowrap' || el.style.whiteSpace === 'pre' || el.style.whiteSpace === 'pre-wrap') {
        el.style.whiteSpace = '';
      }

      if (tag !== 'img' && tag !== 'table' && tag !== 'td' && tag !== 'th' && tag !== 'tr') {
        el.style.width = '';
        el.style.minWidth = '';
        el.style.maxWidth = '100%';
        el.style.height = '';
        el.style.minHeight = '';
        el.style.maxHeight = '';
        el.style.flex = '';
        el.style.flexBasis = '';
      }

      if (['flex', 'grid', 'inline-flex', 'inline-grid', 'inline-block', 'table-cell'].includes(el.style.display) && tag !== 'td' && tag !== 'th') {
        el.style.display = '';
      }

      const textSample = el.textContent || '';
      const elIsRtl = CANVA_ARABIC_CHAR_REGEX.test(textSample) || docIsRtl;

      if (tag === 'ol' || tag === 'ul') {
        el.setAttribute('dir', elIsRtl ? 'rtl' : 'ltr');
        el.style.direction = elIsRtl ? 'rtl' : 'ltr';
        el.style.unicodeBidi = 'isolate';
        el.style.textAlign = elIsRtl ? 'right' : 'left';
        el.style.listStylePosition = 'inside';
        el.style.paddingRight = elIsRtl ? '0.9em' : '0';
        el.style.paddingLeft = elIsRtl ? '0' : '1.1em';
        el.style.marginRight = '0';
        el.style.marginLeft = '0';
        el.style.marginTop = el.style.marginTop || '4pt';
        el.style.marginBottom = el.style.marginBottom || '4pt';
        el.style.width = '100%';
        el.style.maxWidth = '100%';
        el.style.boxSizing = 'border-box';
        el.style.wordBreak = 'normal';
        el.style.overflowWrap = 'break-word';
        return;
      }

      if (tag === 'li') {
        el.setAttribute('dir', elIsRtl ? 'rtl' : 'ltr');
        el.style.direction = elIsRtl ? 'rtl' : 'ltr';
        el.style.unicodeBidi = 'embed';
        el.style.textAlign = elIsRtl ? 'right' : 'left';
        el.style.listStylePosition = 'inside';
        el.style.display = 'list-item';
        el.style.marginLeft = '0';
        el.style.marginRight = '0';
        el.style.paddingLeft = '0';
        el.style.paddingRight = '0';
        el.style.textIndent = '0';
        el.style.maxWidth = '100%';
        el.style.boxSizing = 'border-box';
        el.style.wordBreak = 'normal';
        el.style.overflowWrap = 'break-word';
        return;
      }

      if (tag === 'table') {
        el.setAttribute('dir', elIsRtl ? 'rtl' : 'ltr');
        el.style.direction = elIsRtl ? 'rtl' : 'ltr';
        el.style.width = '100%';
        el.style.maxWidth = '100%';
        el.style.borderCollapse = 'collapse';
        el.style.boxSizing = 'border-box';
        el.style.marginLeft = '0';
        el.style.marginRight = '0';
        return;
      }

      if (tag === 'td' || tag === 'th') {
        el.style.wordBreak = 'normal';
        el.style.overflowWrap = 'anywhere';
        el.style.boxSizing = 'border-box';
        if (elIsRtl && (!el.style.textAlign || el.style.textAlign === 'left')) {
          el.style.textAlign = 'right';
        }
        return;
      }

      if (tag === 'p' || tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4' || tag === 'h5' || tag === 'h6' || tag === 'blockquote') {
        const hasIntentionalKashida =
          el.hasAttribute('data-canva-kashida') ||
          el.hasAttribute('data-kashida') ||
          (el.style?.getPropertyValue?.('text-justify') || '').toLowerCase() === 'kashida';
        el.setAttribute('dir', elIsRtl ? 'rtl' : 'ltr');
        el.style.direction = elIsRtl ? 'rtl' : 'ltr';
        el.style.unicodeBidi = 'isolate';
        el.style.marginLeft = '';
        el.style.marginRight = '';
        el.style.paddingLeft = '';
        el.style.paddingRight = '';
        el.style.textIndent = '';
        el.style.maxWidth = '100%';
        el.style.boxSizing = 'border-box';
        el.style.wordBreak = 'normal';
        el.style.overflowWrap = 'break-word';
        if (!el.style.lineHeight) {
          el.style.lineHeight = String(lineSpacingVal || 1.6);
        }
        const isExplicitCenter =
          el.getAttribute('data-align-mode') === 'center' ||
          el.style.textAlign === 'center' ||
          /\btext-align\s*:\s*center\b/i.test(el.getAttribute('style') || '');
        if (isExplicitCenter) {
          el.removeAttribute('data-kashida-isolated');
          el.removeAttribute('data-canva-kashida');
          el.removeAttribute('data-kashida');
          el.removeAttribute('data-line-fit-full');
          el.setAttribute('data-align-mode', 'center');
          el.style.display = 'block';
          el.style.width = '100%';
          el.style.textAlign = 'center';
          el.style.setProperty('text-align-last', 'center');
          el.style.setProperty('text-indent', '0px');
        } else if (hasIntentionalKashida && tag === 'p') {
          el.setAttribute('data-canva-kashida', 'true');
          el.setAttribute('data-kashida-isolated', 'true');
          if (!el.getAttribute('data-kashida')) {
            el.setAttribute('data-kashida', 'medium');
          }
          el.style.display = 'block';
          el.style.clear = 'both';
          el.style.textAlign = 'justify';
          el.style.setProperty('text-justify', 'kashida');
          el.style.setProperty('text-align-last', elIsRtl ? 'right' : 'left');
        } else if (elIsRtl) {
          if (!el.style.textAlign || el.style.textAlign === 'left' || el.style.textAlign === 'start') {
            el.style.textAlign = 'right';
          }
        }
        const c = (el.style.color || '').replace(/\s+/g, '').toLowerCase();
        if (c === '#fff' || c === '#ffffff' || c === 'white' || c === 'rgb(255,255,255)') {
          el.style.color = '';
        }
      }
    });

    const hasAnyIntentionalKashida = Boolean(
      host.querySelector('[data-canva-kashida="true"], [data-kashida]')
    );
    if (!hasAnyIntentionalKashida) {
      return stripRandomKashidaAndNormalizeArabic(host.innerHTML.trim());
    }
    // تنظيف الكشيدة العشوائية خارج الفقرات المعلمة فقط مع الحفاظ التام على كشيدة Canva المقصودة
    host.childNodes.forEach((node) => {
      if (node.nodeType === Node.ELEMENT_NODE) {
        const el = node as HTMLElement;
        if (!el.hasAttribute('data-canva-kashida') && !el.hasAttribute('data-kashida')) {
          el.innerHTML = stripRandomKashidaAndNormalizeArabic(el.innerHTML);
        }
      }
    });
    return host.innerHTML.trim();
  } catch {
    return stripRandomKashidaAndNormalizeArabic(html);
  }
}

/**
 * Sanitizes Word HTML for export (DOCX, PDF, etc.) and print preview:
 * removes spellcheck error tags, caret marker artifacts, and editing flags.
 */
export function sanitizeWordHtmlForExportAndPreview(rawHtml: string): string {
  if (!rawHtml) return '';
  let clean = stripSpellcheckMarkupFromHtml(rawHtml);
  clean = clean.replace(/<span\b[^>]*class=["'][^"']*word-caret-marker[^"']*["'][^>]*>.*?<\/span>/gi, '');
  clean = clean.replace(/\bcontenteditable=["'][^"']*["']/gi, '');
  return clean.trim();
}

/**
 * الحزمة الافتراضية الموحدة للاستديوهات الثلاثة (Gemini / ChatGPT / Canva):
 * - العناوين البارزة: خط بارز، حجم متدرج بالنقاط، سماكة محددة بالنقاط، ولون رسمي متناسق
 * - الفقرات والبنود: RTL، تباعد أسطر مريح، وحماية الترقيم الهرمي (أولاً، ثانياً، 1 -، 2 -)
 */
export const UNIFIED_STUDIO_TYPOGRAPHY_PRESET = {
  headingFontFamily: "'Cairo', 'Tajawal', 'Traditional Arabic', 'Amiri', sans-serif",
  bodyFontFamily: "'Cairo', 'Tajawal', 'Traditional Arabic', sans-serif",
  headings: {
    1: { sizePt: 16, weight: 700, borderBottomPt: 1.5, color: '#0f172a', marginTopPt: 12, marginBottomPt: 6, lineHeight: 1.4 },
    2: { sizePt: 14, weight: 700, borderBottomPt: 1, color: '#1e3a8a', marginTopPt: 10, marginBottomPt: 5, lineHeight: 1.45 },
    3: { sizePt: 12.5, weight: 700, borderBottomPt: 0.5, color: '#1e293b', marginTopPt: 8, marginBottomPt: 4, lineHeight: 1.5 },
  },
  paragraph: {
    fontSizePt: 12,
    color: '#0f172a',
    lineSpacing: 1.6,
    marginBottomPt: 6,
  },
  clauseAccentColor: '#1e3a8a',
} as const;

export type CanvaKashidaLevel = 'auto' | 'low' | 'medium' | 'high';

export interface AdaptiveKashidaConfig {
  /** عتبة الفراغ الكبير في السطر الأخير (الافتراضي: 0.70 أي 70%) */
  largeGapThreshold: number;
  /** عتبة الفراغ المتوسط في السطر الأخير (الافتراضي: 0.50 أي 50%) */
  mediumGapThreshold: number;
  /** خيار عكس العتبات للاختبار: يعكس سلوك الفراغ الكبير والمتوسط */
  invertThresholds: boolean;
}

export const DEFAULT_ADAPTIVE_KASHIDA_CONFIG: AdaptiveKashidaConfig = {
  largeGapThreshold: 0.7,
  mediumGapThreshold: 0.5,
  invertThresholds: false,
};

const ADAPTIVE_KASHIDA_CONFIG_KEY = 'office_adaptive_kashida_config_v1';

export function sanitizeAdaptiveKashidaConfig(
  raw?: Partial<AdaptiveKashidaConfig> | null
): AdaptiveKashidaConfig {
  const rawLarge = Number(raw?.largeGapThreshold);
  const rawMedium = Number(raw?.mediumGapThreshold);
  const largeGapThreshold = Number.isFinite(rawLarge)
    ? Math.min(0.92, Math.max(0.45, Math.round(rawLarge * 100) / 100))
    : DEFAULT_ADAPTIVE_KASHIDA_CONFIG.largeGapThreshold;
  const maxMedium = Math.max(0.25, Math.round((largeGapThreshold - 0.05) * 100) / 100);
  const mediumGapThreshold = Number.isFinite(rawMedium)
    ? Math.min(maxMedium, Math.max(0.2, Math.round(rawMedium * 100) / 100))
    : Math.min(maxMedium, DEFAULT_ADAPTIVE_KASHIDA_CONFIG.mediumGapThreshold);
  return {
    largeGapThreshold,
    mediumGapThreshold,
    invertThresholds: Boolean(raw?.invertThresholds),
  };
}

export function loadAdaptiveKashidaConfig(): AdaptiveKashidaConfig {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const saved = window.localStorage.getItem(ADAPTIVE_KASHIDA_CONFIG_KEY);
      if (saved) {
        return sanitizeAdaptiveKashidaConfig(JSON.parse(saved));
      }
    }
  } catch {
    // ignore storage read errors
  }
  return { ...DEFAULT_ADAPTIVE_KASHIDA_CONFIG };
}

export function saveAdaptiveKashidaConfig(
  patch: Partial<AdaptiveKashidaConfig>
): AdaptiveKashidaConfig {
  const current = loadAdaptiveKashidaConfig();
  const next = sanitizeAdaptiveKashidaConfig({ ...current, ...patch });
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(ADAPTIVE_KASHIDA_CONFIG_KEY, JSON.stringify(next));
    }
  } catch {
    // ignore storage write errors
  }
  return next;
}

export type AdaptiveKashidaMode = 'reduced_gentle' | 'balanced_boost' | 'natural_fill';

export interface AdaptiveKashidaProfile {
  mode: AdaptiveKashidaMode;
  gapBand: 'large' | 'medium' | 'small';
  effectiveBand: 'large' | 'medium' | 'small';
  gapRatio: number;
  stride: number;
  insertsPerWord: number;
  maxWordsRatio: number;
  minWordsCap: number;
  wordSpacingCss: string;
  letterSpacingCss: string;
}

export interface LastLineGapMeasurement {
  gapRatio: number;
  remainingGapPx: number;
  lineWidthPx: number;
  lastLineWidthPx: number;
  lineCount: number;
}

const HIERARCHICAL_ARABIC_ORDINAL_REGEX =
  /^(?:أولاً|أولا|ثانياً|ثانيا|ثالثاً|ثالثا|رابعاً|رابعا|خامساً|خامسا|سادساً|سادسا|سابعاً|سابعا|ثامناً|ثامنا|تاسعاً|تاسعا|عاشراً|عاشرا|تمهيد|مادة\s*\(\s*\d+\s*\)|البند\s+(?:الأول|الثاني|الثالث|الرابع|الخامس|السادس|\d+)|الفصل\s+(?:الأول|الثاني|الثالث|\d+)|القسم\s+(?:الأول|الثاني|الثالث|\d+))(?:\s*[:：\-])?/;

const HIERARCHICAL_NUMERIC_DASH_REGEX = /^([0-9٠-٩]{1,3})\s*([-–—\.\)])\s+(.+)$/;
const INLINE_DATE_TOKEN_REGEX =
  /^(?:\d{1,4}[\/\-]\d{1,2}[\/\-]\d{1,4}|[٠-٩]{1,4}[\/\-][٠-٩]{1,2}[\/\-][٠-٩]{1,4})$/;

// الحروف العربية القابلة للوصل من اليسار (ثنائية الاتصال) — لا تشمل (ا أ إ آ ة د ذ ر ز و ؤ ى ء)
const LEFT_JOINING_ARABIC_CHARS = new Set([
  'ب', 'ت', 'ث', 'ج', 'ح', 'خ', 'س', 'ش', 'ص', 'ض', 'ط', 'ظ',
  'ع', 'غ', 'ف', 'ق', 'ك', 'ل', 'م', 'ن', 'ه', 'ي', 'ئ',
]);
const ARABIC_DIACRITICS_REGEX = /[\u064B-\u065F\u0670]/;
const ARABIC_LETTER_REGEX = /[\u0621-\u064A\u066E-\u06D3]/;
const ALEF_VARIANTS = new Set(['ا', 'أ', 'إ', 'آ']);
const HIGH_PRIORITY_KASHIDA_LETTERS = new Set(['س', 'ش', 'ص', 'ض', 'ط', 'ظ', 'ف', 'ق', 'ك', 'م', 'ع', 'غ', 'ب', 'ت']);

/**
 * فحص ما إذا كان السطر مستبعداً تلقائياً من الكشيدة (البسملة، التوقيعات، العناوين القصيرة، الأرقام المحضة، التواريخ، الفواصل).
 */
export function isKashidaExcludedBlock(rawLine: string, tagName?: string): boolean {
  const clean = (rawLine || '')
    .replace(/<[^>]+>/g, ' ')
    .replace(/[\u0640\u2066\u2067\u2068\u2069]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
  if (!clean) return true;
  if (tagName && /^h[1-6]$/i.test(tagName)) return true;
  // فواصل وعلامات سطور
  if (/^[-=_*•·.…—–\s]{3,}$/.test(clean)) return true;
  // البسملة
  const cleanNoTashkeel = clean.replace(/[\u064B-\u065F\u0670]/g, '');
  if (/بسم\s+الله\s+الرحمن\s+الرحيم/.test(cleanNoTashkeel)) return true;
  // التوقيعات والختاميات وعبارات التحية
  if (
    /^(?:والله\s+ولي\s+التوفيق|وبالله\s+التوفيق|وتفضلوا\s+بقبول|مع\s+خالص\s+التحية|والسلام\s+عليكم|التوقيع|الختم|التاريخ\s*:|الموافق\s*:|حرر\s+في\b|تاريخ\s+التحرير|الطرف\s+(?:الأول|الثاني)|المُقر\s+بما\s+فيه|الشاهد\s*(?:الأول|الثاني)?|الاسم\s*:|الصفة\s*:|مقدم\s+الطلب|وكيل\s+)/.test(
      cleanNoTashkeel
    )
  ) {
    return true;
  }
  if (/(?:[.…]{4,}|_{4,}|-{4,})/.test(clean)) return true;
  // أرقام أو مبالغ محضة أو تواريخ (هجري / ميلادي)
  if (/^[\d٠-٩\s,٬./:-]+$/.test(clean)) return true;
  if (
    /^(?:تاريخ\s*:?\s*|الموافق\s*:?\s*)?(?:\d{1,4}[\/\-.\s]\d{1,2}[\/\-.\s]\d{1,4}|[٠-٩]{1,4}[\/\-.\s][٠-٩]{1,2}[\/\-.\s][٠-٩]{1,4})(?:\s*[هـم])?$/.test(
      cleanNoTashkeel
    )
  ) {
    return true;
  }
  // دعم وضع التوافق للفقرات التي تبدأ بأرقام أو نقاط (مثل 1-، 1.، (1)، •، ✓، -) أو عناصر <li>
  const isListItem = Boolean(tagName && /^li$/i.test(tagName));
  const listPrefixMatch = clean.match(
    /^(?:[•·▪■●○✓✔◆◇▸▹►◄—–\-*]+\s*|\(?\s*[\d٠-٩]{1,3}\s*[\)\.\-–—:]\s*|\(?\s*(?:أ|ب|ج|د|هـ|و|ز|ح|ط|ي)\s*[\)\.\-–—:]\s*)/
  );
  const bodyAfterPrefix = listPrefixMatch ? clean.slice(listPrefixMatch[0].length).trim() : clean;
  const hasListPrefix = isListItem || Boolean(listPrefixMatch);

  if (hasListPrefix) {
    const bodyWords = bodyAfterPrefix.split(/\s+/).filter(Boolean);
    const hasArabicWords = /[\u0621-\u064A]{2,}/.test(bodyAfterPrefix);
    // اسمح بالكشيدة للفقرات المرقّمة والمنقّطة التي تحتوي نصاً عربياً حقيقياً، مع استثناء السطور القصيرة جداً أو الرقمية المحضة
    if (!hasArabicWords || bodyWords.length < 3 || bodyAfterPrefix.length < 16) {
      return true;
    }
    return false;
  }

  // العناوين القصيرة جداً أو التي تنتهي بنقطتين وعدد كلماتها قليل
  const words = clean.split(/\s+/).filter(Boolean);
  if (words.length <= 5 || clean.length < 34) return true;
  if ((clean.endsWith(':') || clean.endsWith('：')) && words.length <= 9) return true;
  return false;
}

let cachedKashidaMeasureHost: HTMLDivElement | null = null;
function getKashidaMeasureSandbox(): HTMLDivElement | null {
  if (typeof document === 'undefined' || !document.body) return null;
  if (cachedKashidaMeasureHost && document.body.contains(cachedKashidaMeasureHost)) {
    return cachedKashidaMeasureHost;
  }
  const host = document.createElement('div');
  host.id = 'word-kashida-measure-sandbox';
  host.setAttribute('aria-hidden', 'true');
  host.style.cssText =
    'position:fixed;left:-99999px;top:0;visibility:hidden;pointer-events:none;z-index:-1;margin:0;padding:0;box-sizing:border-box;overflow:visible;';
  document.body.appendChild(host);
  cachedKashidaMeasureHost = host;
  return host;
}

function estimateLastLineGapRatioFallback(
  cleanText: string,
  lineWidthPx: number,
  fontSizePt: number,
  fontFamily: string
): LastLineGapMeasurement {
  const safeLineWidth = Math.max(120, lineWidthPx);
  const fontSizePx = Math.max(10, fontSizePt) * PT_TO_PX;
  let lastLineW = 0;
  let lineCount = 1;

  if (typeof document !== 'undefined') {
    try {
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d');
      if (ctx) {
        ctx.font = `400 ${fontSizePx}px ${fontFamily}`;
        const spaceW = Math.max(3, ctx.measureText(' ').width);
        const words = cleanText.split(/\s+/).filter(Boolean);
        let curW = 0;
        for (const word of words) {
          const wWidth = ctx.measureText(word).width;
          if (curW === 0) {
            curW = wWidth;
          } else if (curW + spaceW + wWidth <= safeLineWidth) {
            curW += spaceW + wWidth;
          } else {
            lineCount++;
            curW = wWidth;
          }
        }
        lastLineW = Math.min(safeLineWidth, curW);
        const remainingGapPx = Math.max(0, safeLineWidth - lastLineW);
        return {
          gapRatio: Math.min(1, Math.max(0, remainingGapPx / safeLineWidth)),
          remainingGapPx,
          lineWidthPx: safeLineWidth,
          lastLineWidthPx: lastLineW,
          lineCount,
        };
      }
    } catch {
      // fallback below
    }
  }

  const avgCharPx = Math.max(6, fontSizePx * 0.52);
  const totalPx = cleanText.length * avgCharPx;
  lineCount = Math.max(1, Math.ceil(totalPx / safeLineWidth));
  const modPx = totalPx % safeLineWidth;
  lastLineW = modPx === 0 && totalPx > 0 ? safeLineWidth : modPx;
  const remainingGapPx = Math.max(0, safeLineWidth - lastLineW);
  return {
    gapRatio: Math.min(1, Math.max(0, remainingGapPx / safeLineWidth)),
    remainingGapPx,
    lineWidthPx: safeLineWidth,
    lastLineWidthPx: lastLineW,
    lineCount,
  };
}

/**
 * قياس نسبة الفراغ المتبقي في السطر الأخير لكل فقرة (`gapRatio = remainingGap / lineWidth`)
 * وفق عرض السطر الفعلي في الصفحة النشطة (A4 أو المقاس المحدد).
 */
export function computeParagraphLastLineGapRatio(
  paragraphText: string,
  options: {
    lineWidthPx?: number;
    fontSizePt?: number;
    fontFamily?: string;
    lineSpacing?: number;
  } = {}
): LastLineGapMeasurement {
  const cleanText = (paragraphText || '').replace(/\u0640+/g, '').replace(/\s+/g, ' ').trim();
  const lineWidthPx = Math.max(120, Math.round(options.lineWidthPx || 718));
  const fontSizePt = Math.max(8, options.fontSizePt || UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.fontSizePt);
  const fontFamily = options.fontFamily || UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily;
  const lineSpacing = Math.max(1, options.lineSpacing || UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.lineSpacing);

  if (!cleanText) {
    return {
      gapRatio: 0,
      remainingGapPx: 0,
      lineWidthPx,
      lastLineWidthPx: lineWidthPx,
      lineCount: 1,
    };
  }

  const sandbox = getKashidaMeasureSandbox();
  if (sandbox) {
    try {
      sandbox.style.width = `${lineWidthPx}px`;
      sandbox.innerHTML = '';
      const p = document.createElement('p');
      p.setAttribute('dir', 'rtl');
      p.style.cssText = `margin:0;padding:0;width:${lineWidthPx}px;direction:rtl;text-align:right;unicode-bidi:isolate;font-family:${fontFamily};font-size:${fontSizePt}pt;line-height:${lineSpacing};word-break:normal;overflow-wrap:break-word;white-space:normal;`;
      p.textContent = cleanText;
      sandbox.appendChild(p);

      const pRect = p.getBoundingClientRect();
      const measuredLineWidth = pRect.width > 40 ? pRect.width : lineWidthPx;
      const range = document.createRange();
      range.selectNodeContents(p);
      const rects = Array.from(range.getClientRects()).filter((r) => r.width > 0.5 && r.height > 0.5);

      if (rects.length > 0) {
        const fontSizePx = fontSizePt * PT_TO_PX;
        const lineSnapTol = Math.max(4, fontSizePx * 0.45);
        const lines: Array<{ top: number; minLeft: number; maxRight: number }> = [];

        for (const r of rects) {
          let target = lines.find((ln) => Math.abs(ln.top - r.top) <= lineSnapTol);
          if (!target) {
            target = { top: r.top, minLeft: r.left, maxRight: r.right };
            lines.push(target);
          } else {
            target.minLeft = Math.min(target.minLeft, r.left);
            target.maxRight = Math.max(target.maxRight, r.right);
          }
        }
        lines.sort((a, b) => a.top - b.top);
        const lastLine = lines[lines.length - 1];
        const lastLineWidthPx = Math.min(measuredLineWidth, Math.max(0, lastLine.maxRight - lastLine.minLeft));
        const remainingGapPx = Math.max(0, measuredLineWidth - lastLineWidthPx);
        sandbox.innerHTML = '';
        return {
          gapRatio: Math.min(1, Math.max(0, remainingGapPx / measuredLineWidth)),
          remainingGapPx,
          lineWidthPx: measuredLineWidth,
          lastLineWidthPx,
          lineCount: lines.length,
        };
      }
      sandbox.innerHTML = '';
    } catch {
      sandbox.innerHTML = '';
    }
  }

  return estimateLastLineGapRatioFallback(cleanText, lineWidthPx, fontSizePt, fontFamily);
}

export interface ElementLineFitMetrics extends LastLineGapMeasurement {
  spaceCount: number;
  lastLineSpaceCount: number;
  isTrailingOrphan: boolean;
  isSparseSingleLine: boolean;
  allLineWidthsPx: number[];
}

/**
 * قياس مقاييس الأسطر داخل بلوك التحرير نسبة لعرض A4 القابل للطباعة دون حقن وسوم تقطّع الكلمات.
 */
export function measureElementLineFitMetrics(
  blockEl: HTMLElement,
  printableWidthPx?: number
): ElementLineFitMetrics {
  const rawText = (blockEl.textContent || '').replace(/\u0640+/g, '');
  const normalizedText = rawText.replace(/\s+/g, ' ').trim();
  const totalSpaces = Math.max(0, (normalizedText.match(/ /g) || []).length);

  let effectiveLineWidthPx =
    printableWidthPx && printableWidthPx > 120
      ? printableWidthPx
      : blockEl.clientWidth || 718;

  if (typeof window !== 'undefined' && typeof window.getComputedStyle === 'function') {
    const cs = window.getComputedStyle(blockEl);
    const padL = parseFloat(cs.paddingLeft) || 0;
    const padR = parseFloat(cs.paddingRight) || 0;
    if (blockEl.clientWidth > 40) {
      const boxContentW = Math.max(120, blockEl.clientWidth - padL - padR);
      effectiveLineWidthPx =
        printableWidthPx && printableWidthPx > 120
          ? Math.min(printableWidthPx, boxContentW)
          : boxContentW;
    }
  }

  // قياس مباشر لعقدة DOM الحالية باستخدام Range.getClientRects() دون تعديل DOM
  if (typeof document !== 'undefined' && blockEl.isConnected && normalizedText.length > 0) {
    try {
      const range = document.createRange();
      range.selectNodeContents(blockEl);
      const rects = Array.from(range.getClientRects()).filter((r) => r.width > 0.5 && r.height > 0.5);
      if (rects.length > 0) {
        const fontSizePx =
          typeof window !== 'undefined' && typeof window.getComputedStyle === 'function'
            ? parseFloat(window.getComputedStyle(blockEl).fontSize) || 18.6
            : 18.6;
        const lineSnapTol = Math.max(4, fontSizePx * 0.45);
        const lines: Array<{ top: number; minLeft: number; maxRight: number }> = [];
        for (const r of rects) {
          let target = lines.find((ln) => Math.abs(ln.top - r.top) <= lineSnapTol);
          if (!target) {
            target = { top: r.top, minLeft: r.left, maxRight: r.right };
            lines.push(target);
          } else {
            target.minLeft = Math.min(target.minLeft, r.left);
            target.maxRight = Math.max(target.maxRight, r.right);
          }
        }
        lines.sort((a, b) => a.top - b.top);
        const allLineWidthsPx = lines.map((ln) => Math.min(effectiveLineWidthPx, Math.max(0, ln.maxRight - ln.minLeft)));
        const lastLineWidthPx = allLineWidthsPx[allLineWidthsPx.length - 1] ?? 0;
        const remainingGapPx = Math.max(0, effectiveLineWidthPx - lastLineWidthPx);
        const gapRatio = Math.min(1, Math.max(0, remainingGapPx / effectiveLineWidthPx));
        const avgSpacesPerLine = lines.length > 0 ? totalSpaces / lines.length : totalSpaces;
        const lastLineSpaceCount =
          lines.length <= 1
            ? totalSpaces
            : Math.max(0, Math.round(avgSpacesPerLine * Math.max(0.25, 1 - gapRatio)));

        return {
          gapRatio,
          remainingGapPx,
          lineWidthPx: effectiveLineWidthPx,
          lastLineWidthPx,
          lineCount: lines.length,
          spaceCount: totalSpaces,
          lastLineSpaceCount,
          isTrailingOrphan: lines.length > 1 && lastLineWidthPx <= effectiveLineWidthPx * 0.38,
          isSparseSingleLine:
            lines.length === 1 &&
            lastLineWidthPx < effectiveLineWidthPx * 0.92 &&
            lastLineWidthPx >= effectiveLineWidthPx * 0.25,
          allLineWidthsPx,
        };
      }
    } catch {
      // fall through to sandbox measurement
    }
  }

  const base = measureElementLastLineGapRatio(blockEl);
  const ratioLineW = base.lineWidthPx > 40 ? base.lineWidthPx : effectiveLineWidthPx;
  const lastLineSpaceCount =
    base.lineCount <= 1
      ? totalSpaces
      : Math.max(0, Math.round((totalSpaces / Math.max(1, base.lineCount)) * Math.max(0.25, 1 - base.gapRatio)));

  return {
    ...base,
    spaceCount: totalSpaces,
    lastLineSpaceCount,
    isTrailingOrphan: base.lineCount > 1 && base.lastLineWidthPx <= ratioLineW * 0.38,
    isSparseSingleLine:
      base.lineCount === 1 &&
      base.lastLineWidthPx < ratioLineW * 0.92 &&
      base.lastLineWidthPx >= ratioLineW * 0.25,
    allLineWidthsPx: [base.lastLineWidthPx],
  };
}

/**
 * قياس نسبة فراغ السطر الأخير لعنصر DOM موجود داخل المحرر دون التأثير على التخطيط المرئي.
 */
export function measureElementLastLineGapRatio(blockEl: HTMLElement): LastLineGapMeasurement {
  const cleanText = (blockEl.textContent || '').replace(/\u0640+/g, '').replace(/\s+/g, ' ').trim();
  let lineWidthPx = blockEl.clientWidth || 718;
  let fontSizePt: number = UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.fontSizePt;
  let fontFamily: string = UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily;
  let lineSpacing: number = UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.lineSpacing;

  if (typeof window !== 'undefined' && typeof window.getComputedStyle === 'function') {
    const cs = window.getComputedStyle(blockEl);
    const padL = parseFloat(cs.paddingLeft) || 0;
    const padR = parseFloat(cs.paddingRight) || 0;
    if (blockEl.clientWidth > 40) {
      lineWidthPx = Math.max(120, blockEl.clientWidth - padL - padR);
    }
    const fontPx = parseFloat(cs.fontSize);
    if (Number.isFinite(fontPx) && fontPx > 6) {
      fontSizePt = fontPx / PT_TO_PX;
    }
    if (cs.fontFamily) fontFamily = cs.fontFamily;
    const lhPx = parseFloat(cs.lineHeight);
    if (Number.isFinite(lhPx) && Number.isFinite(fontPx) && fontPx > 0) {
      lineSpacing = Math.max(1, Math.min(3, lhPx / fontPx));
    }
  }

  return computeParagraphLastLineGapRatio(cleanText, {
    lineWidthPx,
    fontSizePt,
    fontFamily,
    lineSpacing,
  });
}

/**
 * تحديد استراتيجية الكشيدة التكيفية بناءً على نسبة الفراغ (`gapRatio`) وعتبتي 70% و 50% (+ خيار عكس العتبات).
 */
export function resolveAdaptiveKashidaProfile(
  gapRatio: number,
  baseLevel: CanvaKashidaLevel = 'medium',
  config: AdaptiveKashidaConfig = loadAdaptiveKashidaConfig(),
  lineCount: number = 2
): AdaptiveKashidaProfile {
  const sanitizedCfg = sanitizeAdaptiveKashidaConfig(config);
  const clampedGap = Math.min(1, Math.max(0, Number.isFinite(gapRatio) ? gapRatio : 0.4));

  const gapBand: 'large' | 'medium' | 'small' =
    clampedGap >= sanitizedCfg.largeGapThreshold
      ? 'large'
      : clampedGap >= sanitizedCfg.mediumGapThreshold
      ? 'medium'
      : 'small';

  const effectiveBand: 'large' | 'medium' | 'small' =
    sanitizedCfg.invertThresholds && (gapBand === 'large' || gapBand === 'medium')
      ? gapBand === 'large'
        ? 'medium'
        : 'large'
      : gapBand;

  // 1) فراغ كبير (>= 70%): تقليص امتداد الكشيدة وتخفيف التمديد لتفادي تمطيط عنيف يمزق الكلمات
  if (effectiveBand === 'large') {
    return {
      mode: 'reduced_gentle',
      gapBand,
      effectiveBand,
      gapRatio: clampedGap,
      stride: baseLevel === 'high' ? 2 : baseLevel === 'medium' ? 3 : 4,
      insertsPerWord: 1,
      maxWordsRatio: baseLevel === 'high' ? 0.32 : baseLevel === 'medium' ? 0.22 : 0.14,
      minWordsCap: baseLevel === 'high' ? 6 : 4,
      wordSpacingCss: lineCount <= 1 ? '0px' : '0.3px',
      letterSpacingCss: '0px',
    };
  }

  // 2) فراغ متوسط (50% - 70%): زيادة متدرجة ومتزنة لملء نهاية السطر مع محاذاة البداية والنهاية
  if (effectiveBand === 'medium') {
    if (baseLevel === 'low') {
      return {
        mode: 'balanced_boost',
        gapBand,
        effectiveBand,
        gapRatio: clampedGap,
        stride: 2,
        insertsPerWord: 1,
        maxWordsRatio: 0.6,
        minWordsCap: 10,
        wordSpacingCss: '0.8px',
        letterSpacingCss: '0px',
      };
    }
    if (baseLevel === 'high') {
      return {
        mode: 'balanced_boost',
        gapBand,
        effectiveBand,
        gapRatio: clampedGap,
        stride: 1,
        insertsPerWord: 3,
        maxWordsRatio: 1.0,
        minWordsCap: 42,
        wordSpacingCss: '1.8px',
        letterSpacingCss: '0px',
      };
    }
    return {
      mode: 'balanced_boost',
      gapBand,
      effectiveBand,
      gapRatio: clampedGap,
      stride: 1,
      insertsPerWord: 2,
      maxWordsRatio: 0.85,
      minWordsCap: 24,
      wordSpacingCss: '1.3px',
      letterSpacingCss: '0px',
    };
  }

  // 3) فراغ صغير (< 50%): ضبط طبيعي متوازن يغلق حواف السطر بدقة
  if (baseLevel === 'low') {
    return {
      mode: 'natural_fill',
      gapBand,
      effectiveBand,
      gapRatio: clampedGap,
      stride: 3,
      insertsPerWord: 1,
      maxWordsRatio: 0.38,
      minWordsCap: 6,
      wordSpacingCss: '0.4px',
      letterSpacingCss: '0px',
    };
  }
  if (baseLevel === 'high') {
    return {
      mode: 'natural_fill',
      gapBand,
      effectiveBand,
      gapRatio: clampedGap,
      stride: 1,
      insertsPerWord: 2,
      maxWordsRatio: 0.9,
      minWordsCap: 32,
      wordSpacingCss: '1.1px',
      letterSpacingCss: '0px',
    };
  }
  return {
    mode: 'natural_fill',
    gapBand,
    effectiveBand,
    gapRatio: clampedGap,
    stride: 2,
    insertsPerWord: 1,
    maxWordsRatio: 0.65,
    minWordsCap: 14,
    wordSpacingCss: '0.75px',
    letterSpacingCss: '0px',
  };
}

/**
 * حقن كشيدة ذكية داخل كلمة عربية واحدة دون كسر «لا» أو تشويه التشكيل،
 * مع تنظيف أي سلاسل تطويل `ـ` متكررة مسبقاً.
 */
function insertSmartKashidaInWord(word: string, insertsWanted: number): string {
  if (!word || insertsWanted <= 0) return (word || '').replace(/\u0640+/g, '');
  // إزالة أي كشيدة قديمة أو سلاسل متكررة أولاً لمنع التراكم أو التداخل
  const baseWord = word.replace(/\u0640+/g, '');
  // حماية الكلمات المحتوية على أرقام أو رموز لاتينية
  if (/[0-9٠-٩A-Za-z]/.test(baseWord)) return baseWord;

  // استخراج الوحدات (حرف + تشكيل تابع له)
  const units: Array<{ base: string; marks: string }> = [];
  for (let i = 0; i < baseWord.length; i++) {
    const ch = baseWord[i];
    if (ARABIC_DIACRITICS_REGEX.test(ch)) {
      if (units.length > 0) {
        units[units.length - 1].marks += ch;
      }
    } else {
      units.push({ base: ch, marks: '' });
    }
  }

  const arabicCount = units.filter((u) => ARABIC_LETTER_REGEX.test(u.base)).length;
  if (arabicCount < 4) return baseWord;

  // تحديد المواضع المسموح فيها بإضافة الكشيدة (من اليمين لليسار)
  const candidates: Array<{ idx: number; score: number }> = [];
  for (let i = 0; i < units.length - 1; i++) {
    const curr = units[i].base;
    const next = units[i + 1].base;
    if (!LEFT_JOINING_ARABIC_CHARS.has(curr)) continue;
    if (!ARABIC_LETTER_REGEX.test(next)) continue;

    // قاعدة حاسمة: منع كسر اللام ألف (لا / لأ / لإ / لآ) قطعياً
    if (curr === 'ل' && ALEF_VARIANTS.has(next)) continue;
    // تجنب فصل بادئة الجر الأحادية مع ال التعريف (بالـ / للـ / كالـ / فالـ)
    if (i === 0 && (curr === 'ب' || curr === 'ل' || curr === 'ك' || curr === 'ف') && next === 'ا') continue;
    if (i === 1 && units[0].base === 'ا' && curr === 'ل') continue;

    let score = 10;
    if (HIGH_PRIORITY_KASHIDA_LETTERS.has(curr)) score += 15;
    if (i >= 1 && i <= units.length - 2) score += 8;
    if (i === units.length - 2) score += 12;
    candidates.push({ idx: i, score });
  }

  if (candidates.length === 0) return baseWord;

  candidates.sort((a, b) => b.score - a.score || b.idx - a.idx);
  const chosenIndices = new Set<number>();
  const maxSlots = insertsWanted >= 3 ? 2 : 1;
  for (const cand of candidates) {
    if (chosenIndices.size >= maxSlots) break;
    if (chosenIndices.has(cand.idx - 1) || chosenIndices.has(cand.idx + 1)) continue;
    chosenIndices.add(cand.idx);
  }

  const repeatCount = insertsWanted >= 3 ? 2 : insertsWanted >= 2 ? 2 : 1;
  let out = '';
  for (let i = 0; i < units.length; i++) {
    out += units[i].base + units[i].marks;
    if (chosenIndices.has(i)) {
      out += '\u0640'.repeat(chosenIndices.size > 1 && i !== candidates[0].idx ? 1 : repeatCount);
    }
  }
  return out;
}

/**
 * تطبيق كشيدة ذكية على نص فقرة واحدة معزولة وفق الملف التكيفي لنسبة فراغ السطر الأخير
 * (دون المساس ببادئة الترقيم الهرمي أو التواريخ أو الأرقام والمبالغ).
 */
export function applySmartCanvaKashidaToParagraphText(
  paragraphText: string,
  level: CanvaKashidaLevel = 'medium',
  adaptiveProfile?: AdaptiveKashidaProfile
): string {
  const cleaned = (paragraphText || '')
    .replace(/\u0640+/g, '')
    .replace(/([\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF\u064B-\u065F\u0670])[\u200B\u200C\u200D\u200E\u200F\u2060\uFEFF\u00AD\u034F\u180E]+(?=[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF])/g, '$1')
    .trim();
  if (!cleaned || isKashidaExcludedBlock(cleaned)) return cleaned;

  // فصل بادئة الترقيم الهرمي إن وجدت (أولاً: / 1 - / 2 -) للحفاظ عليها دون تمديد
  let prefix = '';
  let body = cleaned;
  const numDashMatch = cleaned.match(HIERARCHICAL_NUMERIC_DASH_REGEX);
  if (numDashMatch) {
    prefix = `${numDashMatch[1]} ${numDashMatch[2]} `;
    body = numDashMatch[3];
  } else {
    const ordinalMatch = cleaned.match(HIERARCHICAL_ARABIC_ORDINAL_REGEX);
    if (ordinalMatch && cleaned.length > ordinalMatch[0].length + 10) {
      prefix = ordinalMatch[0].trimEnd() + ' ';
      body = cleaned.slice(ordinalMatch[0].length).trimStart();
    }
  }

  // تقسيم مع حماية التسلسلات المحمية بعلامات العزل (\u2066...\u2069 أو \u2068...\u2069)
  const tokens = body.split(/(\s+|[\u2066\u2068][^\u2069]*\u2069)/g);
  const candidateTokensCount = tokens.filter((tok) => {
    if (!tok || /^\s+$/.test(tok) || /^[\u2066\u2068]/.test(tok)) return false;
    if (/[0-9٠-٩]/.test(tok) || INLINE_DATE_TOKEN_REGEX.test(tok)) return false;
    const pureArabic = tok.replace(/[^\u0621-\u064A\u064B-\u065F\u0670\u066E-\u06D3]/g, '');
    return pureArabic.length >= 4;
  }).length;

  const stride = adaptiveProfile?.stride ?? (level === 'low' ? 3 : level === 'medium' ? 2 : 1);
  const insertsPerWord = adaptiveProfile?.insertsPerWord ?? (level === 'low' ? 1 : level === 'medium' ? 1 : 2);
  const maxWordsToStretch = adaptiveProfile
    ? Math.max(adaptiveProfile.minWordsCap, Math.ceil(candidateTokensCount * adaptiveProfile.maxWordsRatio))
    : level === 'low'
    ? 6
    : level === 'medium'
    ? 14
    : 40;

  let eligibleWordIndex = 0;
  let stretchedCount = 0;

  const processed = tokens
    .map((tok) => {
      if (!tok || /^\s+$/.test(tok) || /^[\u2066\u2068]/.test(tok)) return tok;
      if (/[0-9٠-٩]/.test(tok) || INLINE_DATE_TOKEN_REGEX.test(tok)) return tok;
      const pureArabic = tok.replace(/[^\u0621-\u064A\u064B-\u065F\u0670\u066E-\u06D3]/g, '');
      if (pureArabic.length < 4) return tok;

      const shouldApply = eligibleWordIndex % stride === 0 && stretchedCount < maxWordsToStretch;
      eligibleWordIndex++;
      if (!shouldApply) return tok;

      // فصل أي علامة ترقيم ملتصقة
      const match = tok.match(/^([^\u0621-\u06D3]*)([\u0621-\u06D3\u064B-\u065F\u0670]+)([^\u0621-\u06D3]*)$/);
      if (!match) return tok;
      const stretchedCore = insertSmartKashidaInWord(match[2], insertsPerWord);
      if (stretchedCore !== match[2]) {
        stretchedCount++;
      }
      return `${match[1]}${stretchedCore}${match[3]}`;
    })
    .join('');

  return `${prefix}${processed}`;
}

/**
 * عزل كل فقرة/عنوان ككتلة مستقلة تماماً من HTML أو نص، دون دمج أي فقرتين.
 */
export function isolateParagraphBlocksFromHtmlOrText(rawInput: string): Array<{
  type: 'heading' | 'paragraph' | 'listItem' | 'hr' | 'table';
  headingLevel?: 1 | 2 | 3;
  text: string;
  rawHtml?: string;
}> {
  const input = (rawInput || '').trim();
  if (!input) return [];

  const blocks: Array<{
    type: 'heading' | 'paragraph' | 'listItem' | 'hr' | 'table';
    headingLevel?: 1 | 2 | 3;
    text: string;
    rawHtml?: string;
  }> = [];

  if (typeof document !== 'undefined' && /<[a-z][\s\S]*>/i.test(input)) {
    const host = document.createElement('div');
    host.innerHTML = input;

    const pushHeadingOrPara = (el: HTMLElement, explicitLevel?: 1 | 2 | 3) => {
      const txt = (el.textContent || '').replace(/\u0640+/g, '').replace(/\s+/g, ' ').trim();
      if (!txt && el.tagName.toLowerCase() !== 'hr') return;
      if (explicitLevel) {
        blocks.push({ type: 'heading', headingLevel: explicitLevel, text: txt, rawHtml: el.outerHTML });
        return;
      }
      if (/^[-=_]{3,}$/.test(txt)) {
        blocks.push({ type: 'hr', text: '' });
        return;
      }
      const detectedLevel = detectHeadingLevelForLine(txt, blocks.length === 0);
      if (detectedLevel) {
        blocks.push({ type: 'heading', headingLevel: detectedLevel, text: txt, rawHtml: el.outerHTML });
      } else {
        blocks.push({ type: 'paragraph', text: txt, rawHtml: el.outerHTML });
      }
    };

    const walk = (root: HTMLElement) => {
      Array.from(root.childNodes).forEach((node) => {
        if (node.nodeType === Node.TEXT_NODE) {
          const t = (node.textContent || '').replace(/\u0640+/g, '').trim();
          if (t) {
            t.split(/\n+/).forEach((sub) => {
              const s = sub.trim();
              if (!s) return;
              const lvl = detectHeadingLevelForLine(s, blocks.length === 0);
              blocks.push(lvl ? { type: 'heading', headingLevel: lvl, text: s } : { type: 'paragraph', text: s });
            });
          }
          return;
        }
        if (node.nodeType !== Node.ELEMENT_NODE) return;
        const el = node as HTMLElement;
        const tag = el.tagName.toLowerCase();
        if (tag === 'hr') {
          blocks.push({ type: 'hr', text: '' });
          return;
        }
        if (tag === 'table') {
          blocks.push({ type: 'table', text: (el.textContent || '').trim(), rawHtml: el.outerHTML });
          return;
        }
        if (tag === 'h1') return pushHeadingOrPara(el, 1);
        if (tag === 'h2') return pushHeadingOrPara(el, 2);
        if (tag === 'h3' || tag === 'h4' || tag === 'h5' || tag === 'h6') return pushHeadingOrPara(el, 3);
        if (tag === 'p' || tag === 'blockquote' || tag === 'pre') {
          const innerBreaks = el.querySelectorAll('p, h1, h2, h3, h4, h5, h6').length > 0;
          if (innerBreaks) return walk(el);
          // إذا احتوى <p> على <br> نفصل الأسطر إذا كانت فقرات مستقلة
          const rawParts = el.innerHTML
            .split(/<br\s*\/?>/gi)
            .map((frag) => frag.replace(/<[^>]+>/g, ' ').replace(/&nbsp;/gi, ' ').replace(/\u0640+/g, '').replace(/\s+/g, ' ').trim())
            .filter(Boolean);
          if (rawParts.length <= 1) {
            return pushHeadingOrPara(el);
          }
          rawParts.forEach((part) => {
            if (/^[-=_]{3,}$/.test(part)) {
              blocks.push({ type: 'hr', text: '' });
            } else {
              const lvl = detectHeadingLevelForLine(part, blocks.length === 0);
              blocks.push(lvl ? { type: 'heading', headingLevel: lvl, text: part } : { type: 'paragraph', text: part });
            }
          });
          return;
        }
        if (tag === 'ol' || tag === 'ul') {
          const isOrdered = tag === 'ol';
          let seq = Math.max(1, parseInt(el.getAttribute('start') || '1', 10) || 1);
          Array.from(el.children).forEach((ch) => {
            if (ch.tagName.toLowerCase() === 'li') {
              const txt = (ch.textContent || '').replace(/\u0640+/g, '').replace(/\s+/g, ' ').trim();
              if (txt) {
                const prefixed = isOrdered ? `${seq}. ${txt}` : `• ${txt}`;
                blocks.push({ type: 'paragraph', text: prefixed });
                seq++;
              }
            }
          });
          return;
        }
        if (tag === 'div' || tag === 'section' || tag === 'article' || tag === 'main') {
          const hasBlocks = Boolean(el.querySelector('p, div, h1, h2, h3, h4, h5, h6, ol, ul, table, blockquote, hr'));
          if (hasBlocks) return walk(el);
          return pushHeadingOrPara(el);
        }
        pushHeadingOrPara(el);
      });
    };

    walk(host);
    if (blocks.length > 0) return blocks;
  }

  // نص عادي: عزل كل سطر غير فارغ ككتلة مستقلة لمنع اندماج أي فقرتين
  const lines = input.replace(/\r\n?/g, '\n').split('\n');
  lines.forEach((line, idx) => {
    const clean = line.replace(/\u0640+/g, '').replace(/\s+/g, ' ').trim();
    if (!clean) return;
    if (/^[-=_]{3,}$/.test(clean)) {
      blocks.push({ type: 'hr', text: '' });
      return;
    }
    const cleanH = clean.replace(/^#{1,3}\s+/, '');
    const explicitHash = line.trim().match(/^(#{1,3})\s+/);
    if (explicitHash) {
      const lvl = Math.min(3, explicitHash[1].length) as 1 | 2 | 3;
      blocks.push({ type: 'heading', headingLevel: lvl, text: cleanH });
      return;
    }
    const lvl = detectHeadingLevelForLine(cleanH, idx === 0);
    if (lvl) {
      blocks.push({ type: 'heading', headingLevel: lvl, text: cleanH });
    } else {
      blocks.push({ type: 'paragraph', text: cleanH });
    }
  });
  return blocks;
}

function detectHeadingLevelForLine(line: string, isFirstLine: boolean): 1 | 2 | 3 | null {
  const clean = (line || '').trim();
  if (!clean) return null;
  const cleanNoTashkeel = clean.replace(/[\u064B-\u065F\u0670]/g, '');
  if (/^بسم\s+الله\s+الرحمن\s+الرحيم$/.test(cleanNoTashkeel)) return 2;
  // إذا كان يحتوي على جملة طويلة أو علامة ترقيم جملة وليس عنواناً، هو فقرة
  if (clean.length > 88 || /[.،؛!؟]$/.test(clean)) return null;
  // البند الهرمي مع جسم نص طويل يعتبر فقرة محمية بالترقيم وليس عنواناً مستقلاً
  if (HIERARCHICAL_NUMERIC_DASH_REGEX.test(clean) && clean.length > 48) return null;
  if (/^(?:أولاً|أولا|ثانياً|ثانيا|ثالثاً|ثالثا|رابعاً|رابعا|خامساً|خامسا|سادساً|سادسا|سابعاً|سابعا|ثامناً|ثامنا|تاسعاً|تاسعا|عاشراً|عاشرا)\s*[:：]/.test(clean) && clean.length > 52) {
    return null;
  }
  if (isFirstLine && clean.length <= 72 && !/^[0-9٠-٩]/.test(clean)) return 1;
  if (
    clean.length <= 72 &&
    /^(?:الموضوع|العنوان|عريضة|مذكرة|عقد|اتفاقية|لائحة|تقرير|خطاب|قرار|محضر|الخلاصة|النتائج|التوصيات|الطلبات|الخاتمة|مقدمة|التمهيد|الباب|الفصل|المادة|القسم)\b/.test(
      cleanNoTashkeel
    )
  ) {
    return 2;
  }
  if ((clean.endsWith(':') || clean.endsWith('：')) && clean.split(/\s+/).length <= 7) {
    return 3;
  }
  return null;
}

function buildUnifiedHeadingHtml(level: 1 | 2 | 3, contentHtml: string, centerAlign: boolean = false): string {
  const spec = UNIFIED_STUDIO_TYPOGRAPHY_PRESET.headings[level];
  const align = centerAlign ? 'center' : 'right';
  const borderCss = level <= 2 && !centerAlign
    ? `border-bottom: ${spec.borderBottomPt}pt solid ${level === 1 ? '#cbd5e1' : '#dbeafe'}; padding-bottom: 3pt;`
    : '';
  return `<h${level} dir="rtl" style="direction: rtl; text-align: ${align}; unicode-bidi: isolate; font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.headingFontFamily}; font-size: ${spec.sizePt}pt; font-weight: ${spec.weight}; color: ${spec.color}; line-height: ${spec.lineHeight}; margin: ${spec.marginTopPt}pt 0 ${spec.marginBottomPt}pt; ${borderCss} width: 100%; max-width: 100%; box-sizing: border-box;">${contentHtml}</h${level}>`;
}

function formatHierarchicalPrefixHtml(text: string): string {
  const trimmed = (text || '').trim();
  const ordinalMatch = trimmed.match(
    /^((?:أولاً|أولا|ثانياً|ثانيا|ثالثاً|ثالثا|رابعاً|رابعا|خامساً|خامسا|سادساً|سادسا|سابعاً|سابعا|ثامناً|ثامنا|تاسعاً|تاسعا|عاشراً|عاشرا)\s*[:：]?)\s*(.*)$/
  );
  if (ordinalMatch) {
    const label = ordinalMatch[1];
    const rest = ordinalMatch[2];
    return `<strong style="color: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.clauseAccentColor}; font-weight: 700;">${label}</strong>${rest ? ' ' + rest : ''}`;
  }
  const numDash = trimmed.match(HIERARCHICAL_NUMERIC_DASH_REGEX);
  if (numDash) {
    return `<strong style="color: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.clauseAccentColor}; font-weight: 700;">\u2066${numDash[1]}\u2069 ${numDash[2]}</strong> ${numDash[3]}`;
  }
  return trimmed;
}

/**
 * تطبيق ميزة Canva الذكية: «كشيدة لملء السطر» التكيفية حسب نسبة فراغ السطر الأخير (`gapRatio = remainingGap / lineWidth`)
 * مع عزل حدود كل فقرة مستقلّةً، وضبط عتبتي 70% و 50% (وقابلية عكسهما للاختبار)، والاستثناءات التلقائية.
 */
export function applySmartCanvaKashidaToHtml(
  rawInput: string,
  options: {
    level?: CanvaKashidaLevel;
    lineSpacing?: number;
    paperSize?: SupportedPaperKey;
    orientation?: 'portrait' | 'landscape';
    margins?: string;
    customMargins?: Partial<UnifiedMargins>;
    fontSize?: number;
    fontFamily?: string;
    adaptiveConfig?: AdaptiveKashidaConfig;
  } = {}
): {
  html: string;
  text: string;
  stretchedParagraphs: number;
  reducedCount: number;
  boostedCount: number;
  avgGapRatio: number;
  configUsed: AdaptiveKashidaConfig;
} {
  const {
    level = 'medium',
    lineSpacing = UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.lineSpacing,
    paperSize = 'A4',
    orientation = 'portrait',
    margins = 'minimum',
    customMargins,
    fontSize = UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.fontSizePt,
    fontFamily = UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily,
    adaptiveConfig = loadAdaptiveKashidaConfig(),
  } = options;
  const configUsed = sanitizeAdaptiveKashidaConfig(adaptiveConfig);

  const metrics = calculateUnifiedPaperDimensionsAndScale({
    paperSize,
    orientation,
    margins,
    customMargins,
    fontSize,
    fontFamily,
    lineSpacing,
  });
  const lineWidthPx = metrics.printableWidthPx;

  const blocks = isolateParagraphBlocksFromHtmlOrText(rawInput);
  if (blocks.length === 0) {
    return {
      html: '',
      text: '',
      stretchedParagraphs: 0,
      reducedCount: 0,
      boostedCount: 0,
      avgGapRatio: 0,
      configUsed,
    };
  }

  let stretchedCount = 0;
  let reducedCount = 0;
  let boostedCount = 0;
  let gapRatioSum = 0;
  let gapRatioSamples = 0;
  const htmlParts: string[] = [];
  const textParts: string[] = [];

  for (const blk of blocks) {
    if (blk.type === 'hr') {
      htmlParts.push('<hr style="border: 0; border-top: 1pt solid #cbd5e1; margin: 10pt 0; clear: both;" />');
      textParts.push('---');
      continue;
    }
    if (blk.type === 'table' && blk.rawHtml) {
      htmlParts.push(blk.rawHtml);
      textParts.push(blk.text);
      continue;
    }
    if (blk.type === 'heading') {
      const lvl = blk.headingLevel || 2;
      const isBasmalah = /بسم\s+الله\s+الرحمن\s+الرحيم/.test(blk.text.replace(/[\u064B-\u065F\u0670]/g, ''));
      htmlParts.push(buildUnifiedHeadingHtml(lvl, formatHierarchicalPrefixHtml(blk.text), isBasmalah));
      textParts.push(blk.text);
      continue;
    }

    // عزل حدود الفقرة ومعالجتها ككتلة مستقلة تماماً (مع تنظيف أي تطويل مكرر قبل إعادة الحساب)
    const numbersFixed = correctArabicNumbersAndAmounts(blk.text).text.replace(/\u0640+/g, '');
    const isExcluded = isKashidaExcludedBlock(numbersFixed);
    if (isExcluded) {
      const isCentered = /بسم\s+الله\s+الرحمن\s+الرحيم|والله\s+ولي\s+التوفيق/.test(
        numbersFixed.replace(/[\u064B-\u065F\u0670]/g, '')
      );
      htmlParts.push(
        isCentered
          ? `<p dir="rtl" data-align-mode="center" style="display: block; clear: both; direction: rtl; text-align: center; text-align-last: center; text-indent: 0px; unicode-bidi: isolate; font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily}; color: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.color}; line-height: ${lineSpacing}; margin-top: 0pt; margin-bottom: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.marginBottomPt}pt; width: 100%; max-width: 100%; box-sizing: border-box;">${formatHierarchicalPrefixHtml(numbersFixed)}</p>`
          : `<p dir="rtl" data-align-mode="right" style="display: block; clear: both; direction: rtl; text-align: right; text-align-last: right; unicode-bidi: isolate; font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily}; color: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.color}; line-height: ${lineSpacing}; margin-top: 0pt; margin-bottom: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.marginBottomPt}pt; width: 100%; max-width: 100%; box-sizing: border-box;">${formatHierarchicalPrefixHtml(numbersFixed)}</p>`
      );
      textParts.push(numbersFixed);
      continue;
    }

    // حساب نسبة الفراغ المتبقي في السطر الأخير لهذه الفقرة المعزولة (`gapRatio = remainingGap / lineWidth`)
    const gapMeasure = computeParagraphLastLineGapRatio(numbersFixed, {
      lineWidthPx,
      fontSizePt: fontSize,
      fontFamily,
      lineSpacing,
    });
    const profile = resolveAdaptiveKashidaProfile(
      gapMeasure.gapRatio,
      level,
      configUsed,
      gapMeasure.lineCount
    );
    gapRatioSum += gapMeasure.gapRatio;
    gapRatioSamples++;
    if (profile.mode === 'reduced_gentle') reducedCount++;
    else if (profile.mode === 'balanced_boost') boostedCount++;

    const kashidaParaText = applySmartCanvaKashidaToParagraphText(numbersFixed, level, profile);
    if (kashidaParaText.includes('\u0640')) {
      stretchedCount++;
    }
    htmlParts.push(
      `<p dir="rtl" data-canva-kashida="true" data-kashida="${level}" data-kashida-isolated="true" data-kashida-mode="${profile.mode}" data-kashida-gap-ratio="${gapMeasure.gapRatio.toFixed(3)}" style="display: block; clear: both; direction: rtl; text-align: justify; text-justify: kashida; text-align-last: right; unicode-bidi: isolate; word-spacing: ${profile.wordSpacingCss}; letter-spacing: ${profile.letterSpacingCss}; font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily}; color: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.color}; line-height: ${lineSpacing}; margin-top: 0pt; margin-bottom: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.marginBottomPt}pt; width: 100%; max-width: 100%; box-sizing: border-box;">${formatHierarchicalPrefixHtml(kashidaParaText)}</p>`
    );
    textParts.push(kashidaParaText);
  }

  return {
    html: htmlParts.join(''),
    text: textParts.join('\n\n'),
    stretchedParagraphs: stretchedCount,
    reducedCount,
    boostedCount,
    avgGapRatio: gapRatioSamples > 0 ? Math.round((gapRatioSum / gapRatioSamples) * 100) / 100 : 0,
    configUsed,
  };
}

/**
 * خيارات التنسيق والتصميم وضبط تخطيط الصفحة وفق مقاييس أبعاد الورق
 */
export interface PaperLayoutFormattingOptions {
  alignment?: 'justify' | 'right' | 'center';
  numberingStyle?: 'ordered' | 'bullet' | 'none';
  headingLevel?: 1 | 2 | 3 | 'none';
  tableStyle?: boolean;
  columnCount?: 1 | 2 | 3;
  paperSize?: SupportedPaperKey;
  lineSpacing?: number;
  applyUnifiedPreset?: boolean;
}

/**
 * إزالة الكشيدة والتطويل العشوائي (\u0640) من النص العربي المستورد (مثل الـموضــوع -> الموضوع)
 * مع الحفاظ التام على التشكيل وتسلسل «لا» والأرقام والترقيم وعلامات HTML.
 */
export function stripRandomKashidaAndNormalizeArabic(input: string): string {
  if (!input) return '';
  const cleanTextSegment = (seg: string): string =>
    seg
      .replace(/([\u0621-\u064A\u066E-\u06D3])\u0640+([\u0621-\u064A\u064B-\u065F\u0670\u066E-\u06D3]?)/g, '$1$2')
      .replace(/\u0640{2,}/g, '')
      .replace(/\u0640(?=[\u0621-\u064A\u064B-\u065F\u0670])/g, '');

  if (/<[^>]+>/.test(input)) {
    return input
      .split(/(<[^>]+>)/g)
      .map((part) => (part.startsWith('<') && part.endsWith('>') ? part : cleanTextSegment(part)))
      .join('');
  }
  return cleanTextSegment(input);
}

/**
 * تصحيح الأرقام والمبالغ المالية وفواصل الآلاف وتثبيت اتجاهها في النص العربي (RTL)
 * وحماية الترقيم الهرمي (أولاً، ثانياً، 1 -، 2 -) وصيغ الآلاف (650,000 / 3,360,000 / 1,500,000).
 */
export function correctArabicNumbersAndAmounts(rawText: string): {
  text: string;
  html: string;
  correctionsCount: number;
} {
  if (!rawText) return { text: '', html: '', correctionsCount: 0 };

  let count = 0;
  const kashidaCleaned = stripRandomKashidaAndNormalizeArabic(rawText);
  if (kashidaCleaned !== rawText) count++;
  const lines = kashidaCleaned.replace(/\r\n?/g, '\n').split('\n');
  const correctedLines: string[] = [];

  for (const line of lines) {
    let l = line.trim();
    if (!l) {
      correctedLines.push('');
      continue;
    }

    // 1. تصحيح فواصل الآلاف المتباعدة أو المكسورة متعددة الخانات (مثل 3 , 360 , 000 -> 3,360,000)
    const spacedThousands = l.replace(/(\b[0-9٠-٩]{1,3})(?:\s*[,٬]\s*([0-9٠-٩]{3}))+\b/g, (match) => {
      const normalized = match.replace(/\s*[,٬]\s*/g, ',');
      if (normalized !== match) count++;
      return normalized;
    });
    if (spacedThousands !== l) {
      l = spacedThousands;
    }

    // 2. تصحيح الأرقام المقلوبة في الآلاف فقط عندما تكون من خانة ثلاثية مبدوءة بصفرين + خانة قصيرة (005,12 -> 12,500)
    const reversedNumberMatch = l.replace(/\b(00[1-9]),([1-9][0-9]{0,2})\b/g, (_, rightPart, leftPart) => {
      count++;
      return `${leftPart},${rightPart.split('').reverse().join('')}`;
    });
    if (reversedNumberMatch !== l) {
      l = reversedNumberMatch;
    }

    // 3. تصحيح مبالغ العملات وتثبيتها بعزل رقمي RTL دون تكسير فواصل الآلاف (650,000 / 3,360,000)
    const currencyNormalized = l
      .replace(/([0-9٠-٩]+(?:[,٬.][0-9٠-٩]+)*)\s*(?:ريال\s*سعودي|ر\.س\b)/g, (_, amt) => {
        count++;
        return `\u2066${amt}\u2069 ريال سعودي`;
      })
      .replace(/([0-9٠-٩]+(?:[,٬.][0-9٠-٩]+)*)\s*(?:درهم|د\.إ)/g, (_, amt) => {
        count++;
        return `\u2066${amt}\u2069 درهم`;
      })
      .replace(/([0-9٠-٩]+(?:[,٬.][0-9٠-٩]+)*)\s*(?:جنيه|ج\.م)/g, (_, amt) => {
        count++;
        return `\u2066${amt}\u2069 جنيه`;
      })
      .replace(/([0-9٠-٩]+(?:[,٬.][0-9٠-٩]+)*)\s*(?:دولار|\$)/g, (_, amt) => {
        count++;
        return `\u2066${amt}\u2069 دولار`;
      });
    if (currencyNormalized !== l) {
      l = currencyNormalized;
    }

    // 4. حماية الترقيم الهرمي (أولاً: / ثانياً: / 1 - / 2 -) بدلاً من تحويله أو إفساده
    const hierarchyProtected = l
      .replace(/^([0-9٠-٩]{1,3})\s*-\s*(?=\S)/, (_, num) => `${num} - `)
      .replace(/^(أولا|ثانيا|ثالثا|رابعا|خامسا|سادسا|سابعا|ثامنا|تاسعا|عاشرا)(?!ً)(\s*[:：])?/, (_, w, colon) => {
        count++;
        return `${w}ً${colon || ':'}`;
      });
    if (hierarchyProtected !== l) {
      l = hierarchyProtected;
    }

    // 5. حماية مقطع «لا» من الانعكاس إلى «ال» في العبارات العربية والنظامية
    const lamAlefProtected = l
      .replace(/\bفقط\s+ال\s+غير\b/g, () => {
        count++;
        return 'فقط لا غير';
      })
      .replace(/\bال\s+يجوز\b/g, () => {
        count++;
        return 'لا يجوز';
      })
      .replace(/\bال\s+مانع\b/g, () => {
        count++;
        return 'لا مانع';
      })
      .replace(/\bال\s+سيما\b/g, () => {
        count++;
        return 'لا سيما';
      });
    if (lamAlefProtected !== l) {
      l = lamAlefProtected;
    }

    correctedLines.push(l);
  }

  const finalCleanText = correctedLines.join('\n');
  const blocks = isolateParagraphBlocksFromHtmlOrText(finalCleanText);
  const finalHtml = blocks
    .map((blk) => {
      if (blk.type === 'heading') {
        const lvl = blk.headingLevel || 2;
        const isBasmalah = /بسم\s+الله\s+الرحمن\s+الرحيم/.test(blk.text.replace(/[\u064B-\u065F\u0670]/g, ''));
        return buildUnifiedHeadingHtml(lvl, formatHierarchicalPrefixHtml(blk.text), isBasmalah);
      }
      if (blk.type === 'hr') {
        return '<hr style="border: 0; border-top: 1pt solid #cbd5e1; margin: 10pt 0;" />';
      }
      return `<p dir="rtl" style="direction: rtl; text-align: justify; text-justify: inter-word; line-height: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.lineSpacing}; margin-top: 0pt; margin-bottom: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.marginBottomPt}pt; unicode-bidi: isolate;">${formatHierarchicalPrefixHtml(blk.text)}</p>`;
    })
    .join('');

  return {
    text: finalCleanText,
    html: finalHtml || `<p dir="rtl"><br></p>`,
    correctionsCount: count,
  };
}

/**
 * تطبيق وضبط التنسيق والتصميم وتخطيط الصفحة وفق أبعاد ومقاييس paperDimensions
 * مع الحزمة الافتراضية الموحدة وعزل حدود الفقرات وحماية الترقيم الهرمي.
 */
export function formatHtmlWithPaperLayout(
  rawInput: string,
  options: PaperLayoutFormattingOptions = {}
): { html: string; text: string } {
  const {
    alignment = 'justify',
    numberingStyle = 'none',
    headingLevel = 'none',
    tableStyle = false,
    columnCount = 1,
    lineSpacing = UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.lineSpacing,
    applyUnifiedPreset = true,
  } = options;

  const rawClean = stripRandomKashidaAndNormalizeArabic((rawInput || '').trim());
  if (!rawClean) return { html: '', text: '' };

  const plainText = rawClean.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
  const alignStyle =
    alignment === 'center'
      ? 'text-align: center;'
      : alignment === 'right'
      ? 'text-align: right;'
      : 'text-align: justify; text-justify: inter-word; text-align-last: right;';

  // 1. تنسيق الجداول إذا كان النمط جدولاً
  if (tableStyle || (plainText.includes('|') && rawClean.split('\n').length >= 2)) {
    const lines = rawClean
      .split('\n')
      .map((l) => l.trim())
      .filter(Boolean);
    const rows = lines.map((l) =>
      l.includes('|')
        ? l.replace(/^\|/, '').replace(/\|$/, '').split('|').map((c) => c.trim())
        : l.includes(':')
        ? l.split(':').map((c) => c.trim())
        : [l]
    );
    const maxCols = Math.max(2, ...rows.map((r) => r.length));
    const headerRow = rows[0] || ['البند', 'البيان'];
    while (headerRow.length < maxCols) headerRow.push(`عمود ${headerRow.length + 1}`);
    const bodyRows = rows.slice(1);

    const theadHtml = `<thead><tr style="background-color: #f1f5f9; border-bottom: 1.5pt solid #1e3a8a;">${headerRow
      .map((h) => `<th dir="rtl" style="direction: rtl; text-align: right; padding: 6pt 10pt; font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.headingFontFamily}; font-weight: 700; color: #0f172a; border: 1px solid #cbd5e1; font-size: 11pt;">${h}</th>`)
      .join('')}</tr></thead>`;

    const tbodyHtml = `<tbody>${bodyRows
      .map(
        (r, rIdx) =>
          `<tr style="background-color: ${rIdx % 2 === 0 ? '#ffffff' : '#f8fafc'};">${Array.from({ length: maxCols }).map(
            (_, cIdx) => `<td dir="rtl" style="direction: rtl; text-align: right; padding: 5pt 10pt; border: 1px solid #e2e8f0; font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily}; color: #0f172a; font-size: 10.5pt; line-height: 1.5;">${r[cIdx] || ''}</td>`
          ).join('')}</tr>`
      )
      .join('')}</tbody>`;

    const tableHtml = `<table dir="rtl" style="direction: rtl; width: 100%; max-width: 100%; border-collapse: collapse; margin: 10pt 0; box-sizing: border-box; font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily};">${theadHtml}${tbodyHtml}</table>`;
    return { html: tableHtml, text: plainText };
  }

  // 2. عزل الفقرات ككتل مستقلة بدلاً من دمج الأسطر
  const isolatedBlocks = isolateParagraphBlocksFromHtmlOrText(rawClean);
  const lines = isolatedBlocks.map((b) => b.text).filter(Boolean);

  // 3. تنسيق القوائم الترقيمية أو النقطية فقط عند الطلب الصريح
  if (numberingStyle === 'ordered') {
    const listItems = lines
      .map((l) => l.replace(/^(\d+[\.\-\)]|[-–•*])\s*/, ''))
      .map((item) => `<li dir="rtl" style="direction: rtl; text-align: right; margin-bottom: 4pt; line-height: ${lineSpacing}; font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily}; color: #0f172a;">${item}</li>`)
      .join('');
    const olHtml = `<ol dir="rtl" style="direction: rtl; text-align: right; list-style-position: inside; padding-right: 1.2em; padding-left: 0; margin: 8pt 0; line-height: ${lineSpacing}; width: 100%; max-width: 100%; box-sizing: border-box;">${listItems}</ol>`;
    return { html: olHtml, text: lines.map((l, idx) => `${idx + 1}. ${l.replace(/^(\d+[\.\-\)]|[-–•*])\s*/, '')}`).join('\n') };
  }

  if (numberingStyle === 'bullet') {
    const listItems = lines
      .map((l) => l.replace(/^(\d+[\.\-\)]|[-–•*])\s*/, ''))
      .map((item) => `<li dir="rtl" style="direction: rtl; text-align: right; margin-bottom: 4pt; line-height: ${lineSpacing}; font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily}; color: #0f172a;">${item}</li>`)
      .join('');
    const ulHtml = `<ul dir="rtl" style="direction: rtl; text-align: right; list-style-position: inside; padding-right: 1.2em; padding-left: 0; margin: 8pt 0; line-height: ${lineSpacing}; width: 100%; max-width: 100%; box-sizing: border-box;">${listItems}</ul>`;
    return { html: ulHtml, text: lines.map((l) => `• ${l.replace(/^(\d+[\.\-\)]|[-–•*])\s*/, '')}`).join('\n') };
  }

  // 4. تحويل مباشر لمستوى عنوان صريح
  if (headingLevel === 1 || headingLevel === 2 || headingLevel === 3) {
    const hHtml = buildUnifiedHeadingHtml(headingLevel, plainText, alignment === 'center');
    return { html: hHtml, text: plainText };
  }

  // 5. بناء الفقرات والعناوين المعزولة وفق الحزمة الموحدة مع حماية الترقيم الهرمي والأرقام
  const bodyFontCss = applyUnifiedPreset ? `font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily}; color: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.color};` : '';
  const paragraphsHtml = isolatedBlocks
    .map((blk) => {
      if (blk.type === 'hr') {
        return '<hr style="border: 0; border-top: 1pt solid #cbd5e1; margin: 10pt 0;" />';
      }
      if (blk.type === 'heading' && applyUnifiedPreset) {
        const lvl = blk.headingLevel || 2;
        const isBasmalah = /بسم\s+الله\s+الرحمن\s+الرحيم/.test(blk.text.replace(/[\u064B-\u065F\u0670]/g, ''));
        return buildUnifiedHeadingHtml(lvl, formatHierarchicalPrefixHtml(blk.text), isBasmalah || alignment === 'center');
      }
      const fixedText = correctArabicNumbersAndAmounts(blk.text).text || blk.text;
      const isCenteredClosing = /بسم\s+الله\s+الرحمن\s+الرحيم|والله\s+ولي\s+التوفيق/.test(
        fixedText.replace(/[\u064B-\u065F\u0670]/g, '')
      );
      const effectiveAlign = isCenteredClosing ? 'text-align: center;' : alignStyle;
      return `<p dir="rtl" style="direction: rtl; ${effectiveAlign} ${bodyFontCss} line-height: ${lineSpacing}; margin-top: 0pt; margin-bottom: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.marginBottomPt}pt; width: 100%; max-width: 100%; box-sizing: border-box; unicode-bidi: isolate;">${formatHierarchicalPrefixHtml(fixedText)}</p>`;
    })
    .join('');

  if (columnCount && columnCount > 1) {
    const colHtml = `<div class="word-newspaper-columns" data-newspaper-columns="${columnCount}" dir="rtl" style="direction: rtl; column-count: ${columnCount}; column-gap: 1.4em; width: 100%; max-width: 100%; box-sizing: border-box; text-align: justify; line-height: ${lineSpacing};">${paragraphsHtml}</div>`;
    return { html: colHtml, text: lines.join('\n\n') };
  }

  return { html: paragraphsHtml, text: lines.join('\n\n') };
}

/**
 * اقتراح وضبط تخطيط صفحة متناسق وفق أبعاد الورق الفعلية في paperDimensions
 */
export function suggestPageLayoutForPaper(
  paperSize?: string,
  rawText: string = ''
): { html: string; text: string; summaryNote: string } {
  const key = normalizePaperSize(paperSize);
  const spec = UNIFIED_PAPER_SIZES[key];
  const wordCount = rawText.trim() ? rawText.trim().split(/\s+/).filter(Boolean).length : 0;
  const recommendedLineSpacing = spec.widthMm <= 160 ? 1.45 : spec.widthMm >= 250 ? 1.7 : 1.6;
  const recommendedColumns: 1 | 2 = spec.widthMm >= 250 && wordCount > 80 ? 2 : 1;

  const formatted = formatHtmlWithPaperLayout(rawText, {
    alignment: 'justify',
    paperSize: key,
    lineSpacing: recommendedLineSpacing,
    columnCount: recommendedColumns,
    applyUnifiedPreset: true,
  });

  const summaryNote = `تم ضبط تخطيط ورقة ${spec.id} (${spec.widthMm}×${spec.heightMm} مم — تباعد ${recommendedLineSpacing}${recommendedColumns > 1 ? ' — عمودان' : ''}) ✓`;
  return {
    html: formatted.html,
    text: formatted.text,
    summaryNote,
  };
}

// =========================================================================
// Unified Desktop-Word Hyperlink System (Word / Excel / Canva / Web / Internal)
// =========================================================================

export type WordHyperlinkType = 'web' | 'word' | 'excel' | 'canva' | 'file' | 'internal';

export type WordHyperlinkSyncState = 'synced' | 'linked' | 'external' | 'internal' | 'detached';

export interface WordHyperlinkData {
  url: string;
  displayText: string;
  screenTip?: string;
  type: WordHyperlinkType;
  targetDocId?: string;
  targetDocName?: string;
  targetSheetName?: string;
  targetCellRef?: string;
  syncState: WordHyperlinkSyncState;
  openInNewTab?: boolean;
}

export interface InternalDocumentBookmark {
  id: string;
  label: string;
  type: 'heading' | 'paragraph' | 'page' | 'bookmark';
  pageNumber: number;
  excerpt: string;
}

export function escapeHyperlinkAttr(value: string): string {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

export function escapeHyperlinkText(value: string): string {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

export function sanitizeHyperlinkUrl(rawUrl: string): {
  safeUrl: string;
  isSafe: boolean;
  reason?: string;
} {
  const trimmed = String(rawUrl || '').trim();
  if (!trimmed) {
    return { safeUrl: '', isSafe: false, reason: 'يرجى إدخال عنوان رابط أو مرجع.' };
  }

  // Strip control characters and whitespace tricks before scheme check
  const normalizedForCheck = trimmed.replace(/[\u0000-\u001F\u007F\s]+/g, '').toLowerCase();

  if (
    normalizedForCheck.startsWith('javascript:') ||
    normalizedForCheck.startsWith('vbscript:') ||
    normalizedForCheck.startsWith('data:') ||
    normalizedForCheck.startsWith('file:')
  ) {
    return {
      safeUrl: '',
      isSafe: false,
      reason: 'هذا النوع من الروابط غير مسموح به لأسباب الأمان. استخدم https:// أو مرجعاً داخلياً أو word:// أو excel://.',
    };
  }

  if (
    trimmed.startsWith('#') ||
    /^(https?:|mailto:|tel:|word:|excel:|canva:|doc:)/i.test(trimmed)
  ) {
    return { safeUrl: trimmed, isSafe: true };
  }

  // Auto-upgrade bare domain / path URLs to https://
  if (/^[a-z0-9-]+(\.[a-z0-9-]+)+([/:?#].*)?$/i.test(trimmed)) {
    return { safeUrl: `https://${trimmed}`, isSafe: true };
  }

  return {
    safeUrl: '',
    isSafe: false,
    reason: 'تنسيق الرابط غير مدعوم. ابدأ بـ https:// أو # للمراجع الداخلية أو word:// أو excel://.',
  };
}

export function detectHyperlinkType(
  url: string,
  existingTypeAttr?: string | null
): WordHyperlinkType {
  const explicit = (existingTypeAttr || '').trim().toLowerCase();
  if (
    explicit === 'web' ||
    explicit === 'word' ||
    explicit === 'excel' ||
    explicit === 'canva' ||
    explicit === 'file' ||
    explicit === 'internal'
  ) {
    return explicit;
  }

  const lower = String(url || '').trim().toLowerCase();
  if (lower.startsWith('#')) return 'internal';
  if (lower.startsWith('canva://') || lower.includes('canva.com') || lower.includes('canva.link')) return 'canva';
  if (lower.startsWith('excel://') || /\.(xlsx|xls|csv)(\?|#|$)/i.test(lower)) return 'excel';
  if (lower.startsWith('word://') || lower.startsWith('doc://') || /\.(docx|doc|rtf)(\?|#|$)/i.test(lower)) return 'word';
  if (/\.(pdf|png|jpe?g|webp)(\?|#|$)/i.test(lower)) return 'file';
  return 'web';
}

export function resolveHyperlinkSyncState(
  type: WordHyperlinkType,
  hasResolvedTarget: boolean
): WordHyperlinkSyncState {
  if (type === 'internal') return 'internal';
  if (type === 'excel' || type === 'word') return hasResolvedTarget ? 'synced' : 'linked';
  if (type === 'canva') return hasResolvedTarget ? 'linked' : 'external';
  return 'external';
}

export function getHyperlinkTypeLabelAr(type: WordHyperlinkType): string {
  switch (type) {
    case 'word':
      return 'مستند Word';
    case 'excel':
      return 'جدول Excel';
    case 'canva':
      return 'تصميم Canva';
    case 'file':
      return 'ملف خارجي';
    case 'internal':
      return 'مرجع داخلي';
    default:
      return 'رابط ويب';
  }
}

export function getHyperlinkSyncLabelAr(state: WordHyperlinkSyncState): string {
  switch (state) {
    case 'synced':
      return 'متزامن';
    case 'linked':
      return 'مرتبط';
    case 'internal':
      return 'مرجع داخلي';
    case 'detached':
      return 'غير متصل';
    default:
      return 'خارجي';
  }
}

export function getHyperlinkAccentColor(type: WordHyperlinkType): string {
  switch (type) {
    case 'excel':
      return '#047857';
    case 'canva':
      return '#6d28d9';
    case 'file':
      return '#0f766e';
    case 'internal':
      return '#b45309';
    default:
      return '#1d4ed8';
  }
}

export function applyHyperlinkAttributesToElement(
  anchor: HTMLAnchorElement,
  data: WordHyperlinkData
): boolean {
  const checked = sanitizeHyperlinkUrl(data.url);
  if (!checked.isSafe || !checked.safeUrl) return false;

  const linkType = data.type || detectHyperlinkType(checked.safeUrl);
  const syncState = data.syncState || resolveHyperlinkSyncState(linkType, Boolean(data.targetDocId || data.targetSheetName || checked.safeUrl.startsWith('#')));
  const isExternalHttp = /^https?:\/\//i.test(checked.safeUrl);
  const accentColor = getHyperlinkAccentColor(linkType);
  const tipText = (data.screenTip || '').trim() || `${getHyperlinkTypeLabelAr(linkType)}: ${data.displayText || checked.safeUrl}`;

  anchor.setAttribute('href', checked.safeUrl);
  anchor.setAttribute('title', tipText);
  anchor.setAttribute('data-word-hyperlink', 'true');
  anchor.setAttribute('data-link-type', linkType);
  anchor.setAttribute('data-sync-state', syncState);
  anchor.setAttribute('data-link-target', data.targetDocName || checked.safeUrl);

  if (data.targetDocId) anchor.setAttribute('data-link-doc-id', data.targetDocId);
  else anchor.removeAttribute('data-link-doc-id');

  if (data.targetSheetName) anchor.setAttribute('data-link-sheet', data.targetSheetName);
  else anchor.removeAttribute('data-link-sheet');

  if (data.targetCellRef) anchor.setAttribute('data-link-cell', data.targetCellRef);
  else anchor.removeAttribute('data-link-cell');

  if (isExternalHttp && data.openInNewTab !== false) {
    anchor.setAttribute('target', '_blank');
    anchor.setAttribute('rel', 'noopener noreferrer');
  } else {
    anchor.removeAttribute('target');
    anchor.removeAttribute('rel');
  }

  anchor.className = `word-hyperlink word-hyperlink-${linkType}`;
  anchor.style.color = accentColor;
  anchor.style.textDecoration = 'underline';
  anchor.style.textDecorationStyle = linkType === 'internal' ? 'dashed' : 'solid';
  anchor.style.textUnderlineOffset = '2px';
  anchor.style.unicodeBidi = 'isolate';

  if (data.displayText && data.displayText.trim()) {
    anchor.textContent = data.displayText.trim();
  }
  return true;
}

export function buildHyperlinkAnchorHtml(data: WordHyperlinkData): string {
  const checked = sanitizeHyperlinkUrl(data.url);
  if (!checked.isSafe || !checked.safeUrl) return '';

  const linkType = data.type || detectHyperlinkType(checked.safeUrl);
  const syncState = data.syncState || resolveHyperlinkSyncState(linkType, Boolean(data.targetDocId || data.targetSheetName || checked.safeUrl.startsWith('#')));
  const isExternalHttp = /^https?:\/\//i.test(checked.safeUrl);
  const display = escapeHyperlinkText((data.displayText || checked.safeUrl).trim());
  const tip = escapeHyperlinkAttr((data.screenTip || '').trim() || `${getHyperlinkTypeLabelAr(linkType)}: ${data.displayText || checked.safeUrl}`);
  const accentColor = getHyperlinkAccentColor(linkType);
  const decorationStyle = linkType === 'internal' ? 'dashed' : 'solid';

  const extraAttrs = [
    data.targetDocId ? `data-link-doc-id="${escapeHyperlinkAttr(data.targetDocId)}"` : '',
    data.targetSheetName ? `data-link-sheet="${escapeHyperlinkAttr(data.targetSheetName)}"` : '',
    data.targetCellRef ? `data-link-cell="${escapeHyperlinkAttr(data.targetCellRef)}"` : '',
    isExternalHttp && data.openInNewTab !== false ? 'target="_blank" rel="noopener noreferrer"' : '',
  ]
    .filter(Boolean)
    .join(' ');

  return `<a href="${escapeHyperlinkAttr(checked.safeUrl)}" data-word-hyperlink="true" data-link-type="${escapeHyperlinkAttr(linkType)}" data-sync-state="${escapeHyperlinkAttr(syncState)}" data-link-target="${escapeHyperlinkAttr(data.targetDocName || checked.safeUrl)}" title="${tip}" class="word-hyperlink word-hyperlink-${escapeHyperlinkAttr(linkType)}" ${extraAttrs} style="color: ${accentColor}; text-decoration: underline; text-decoration-style: ${decorationStyle}; text-underline-offset: 2px; unicode-bidi: isolate;">${display}</a>`;
}

export function extractHyperlinkDataFromElement(anchor: HTMLAnchorElement): WordHyperlinkData {
  const rawHref = anchor.getAttribute('href') || '';
  const type = detectHyperlinkType(rawHref, anchor.getAttribute('data-link-type'));
  const targetDocId = anchor.getAttribute('data-link-doc-id') || undefined;
  const targetDocName = anchor.getAttribute('data-link-target') || undefined;
  const targetSheetName = anchor.getAttribute('data-link-sheet') || undefined;
  const targetCellRef = anchor.getAttribute('data-link-cell') || undefined;
  const rawSync = anchor.getAttribute('data-sync-state') as WordHyperlinkSyncState | null;
  const syncState: WordHyperlinkSyncState =
    rawSync === 'synced' || rawSync === 'linked' || rawSync === 'external' || rawSync === 'internal' || rawSync === 'detached'
      ? rawSync
      : resolveHyperlinkSyncState(type, Boolean(targetDocId || targetSheetName || rawHref.startsWith('#')));

  return {
    url: rawHref,
    displayText: (anchor.textContent || '').trim(),
    screenTip: anchor.getAttribute('title') || '',
    type,
    targetDocId,
    targetDocName,
    targetSheetName,
    targetCellRef,
    syncState,
    openInNewTab: anchor.getAttribute('target') === '_blank',
  };
}

export function splitPagesPreserveBreaks(contentHtml: string): string[] {
  const raw = String(contentHtml || '');
  if (!raw.trim()) return [''];
  const splitRegex = /<div[^>]*data-page-break=["']true["'][^>]*>[\s\S]*?<\/div>|<hr[^>]*class=["'][^"']*page-break[^"']*["'][^>]*\/?>/gi;
  return raw.split(splitRegex).map((p) => p.trim()).filter(Boolean);
}

export function extractInternalBookmarksFromPages(pages: string[]): InternalDocumentBookmark[] {
  const bookmarks: InternalDocumentBookmark[] = [];
  const seenIds = new Set<string>();

  const makeSlug = (prefix: string, idx: number, text: string): string => {
    const base = text
      .trim()
      .slice(0, 24)
      .replace(/[^\u0600-\u06FFa-zA-Z0-9]+/g, '-')
      .replace(/^-+|-+$/g, '');
    let candidate = base ? `${prefix}-${idx + 1}-${base}` : `${prefix}-${idx + 1}`;
    let counter = 2;
    while (seenIds.has(candidate)) {
      candidate = `${prefix}-${idx + 1}-${counter++}`;
    }
    seenIds.add(candidate);
    return candidate;
  };

  const totalPages = Math.max(1, pages.length);
  for (let pIdx = 0; pIdx < totalPages; pIdx++) {
    const pageNum = pIdx + 1;
    const pageId = `word-page-${pageNum}`;
    if (!seenIds.has(pageId)) {
      seenIds.add(pageId);
      bookmarks.push({
        id: pageId,
        label: `صفحة ${pageNum}`,
        type: 'page',
        pageNumber: pageNum,
        excerpt: `الانتقال مباشرة إلى بداية الصفحة رقم ${pageNum}`,
      });
    }

    const html = pages[pIdx] || '';
    if (!html || typeof document === 'undefined') continue;
    try {
      const probe = document.createElement('div');
      probe.innerHTML = html;

      probe.querySelectorAll<HTMLElement>('h1, h2, h3, h4, h5, h6, [id]').forEach((el, idx) => {
        const text = (el.textContent || '').replace(/\s+/g, ' ').trim();
        if (!text || text.length < 2) return;
        const rawId = el.getAttribute('id')?.trim();
        const isHeading = /^H[1-6]$/.test(el.tagName);
        const bmId = rawId && !seenIds.has(rawId) ? rawId : makeSlug(isHeading ? 'heading' : 'bookmark', pIdx * 100 + idx, text);
        seenIds.add(bmId);
        bookmarks.push({
          id: bmId,
          label: text.length > 52 ? `${text.slice(0, 52)}…` : text,
          type: isHeading ? 'heading' : 'bookmark',
          pageNumber: pageNum,
          excerpt: text.slice(0, 90),
        });
      });

      const paragraphs = Array.from(probe.querySelectorAll<HTMLElement>('p')).slice(0, 30);
      paragraphs.forEach((p, idx) => {
        const text = (p.textContent || '').replace(/\s+/g, ' ').trim();
        if (!text || text.length < 10) return;
        if (bookmarks.length >= 60) return;
        const rawId = p.getAttribute('id')?.trim();
        const bmId = rawId && !seenIds.has(rawId) ? rawId : makeSlug('para', pIdx * 100 + idx, text);
        seenIds.add(bmId);
        bookmarks.push({
          id: bmId,
          label: text.length > 48 ? `${text.slice(0, 48)}…` : text,
          type: 'paragraph',
          pageNumber: pageNum,
          excerpt: text.slice(0, 90),
        });
      });
    } catch {
      // ignore invalid HTML chunks
    }
  }

  return bookmarks;
}


