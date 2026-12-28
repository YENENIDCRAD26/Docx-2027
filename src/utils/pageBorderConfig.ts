import {
  PageBorderApplyTo,
  PageBorderMarginsPt,
  PageBorderMeasureFrom,
  PageBorderPreset,
  PageBorderSides,
  WordDocumentState,
} from '../types';
import { getUnifiedMarginsCm, resolveWordEffectiveHeaderFooter } from './paperDimensions';

export const CM_TO_PT = 72 / 2.54; // ~28.3464567 pt/cm
export const PT_TO_PX = 96 / 72; // 1.3333333 px/pt

export const DEFAULT_BORDER_MARGINS_PT: PageBorderMarginsPt = {
  top: 14,
  bottom: 14,
  right: 14,
  left: 14,
};

export const OFFICE_DEFAULT_BORDER_MARGINS_PT: PageBorderMarginsPt = {
  top: 24,
  bottom: 24,
  right: 24,
  left: 24,
};

export const DEFAULT_BORDER_SIDES: PageBorderSides = {
  top: true,
  bottom: true,
  right: true,
  left: true,
};

export interface PageBorderPatternDef {
  id: string;
  label: string;
  cssKind:
    | 'solid'
    | 'dotted'
    | 'dashed'
    | 'dashed-wide'
    | 'dash-dot'
    | 'dash-dot-dot'
    | 'double'
    | 'triple'
    | 'thick-thin'
    | 'thin-thick'
    | '3d-ridge'
    | '3d-groove';
  defaultWidthPt?: number;
}

export const PAGE_BORDER_PATTERNS: PageBorderPatternDef[] = [
  { id: 'single', label: 'خط متصل مفرد', cssKind: 'solid' },
  { id: 'dotted', label: 'خط منقط', cssKind: 'dotted' },
  { id: 'dashed', label: 'شرط متقطعة قصيرة', cssKind: 'dashed' },
  { id: 'dashed-wide', label: 'شرط متقطعة طويلة', cssKind: 'dashed-wide' },
  { id: 'dash-dot', label: 'شرطة ونقطة', cssKind: 'dash-dot' },
  { id: 'dash-dot-dot', label: 'شرطة ونقطتان', cssKind: 'dash-dot-dot' },
  { id: 'double', label: 'خط مزدوج متساوٍ', cssKind: 'double' },
  { id: 'triple', label: 'خط ثلاثي فاخر', cssKind: 'triple' },
  { id: 'thick-thin', label: 'خط عريض خارجي ورفيع داخلي', cssKind: 'thick-thin', defaultWidthPt: 4.5 },
  { id: 'thin-thick', label: 'خط رفيع خارجي وعريض داخلي', cssKind: 'thin-thick', defaultWidthPt: 4.5 },
  { id: 'court', label: 'إطار المحاكم المزدوج الرسمي', cssKind: 'thick-thin', defaultWidthPt: 3 },
  { id: 'classic', label: 'إطار كلاسيكي بظل خفيف', cssKind: 'solid', defaultWidthPt: 2.25 },
  { id: 'shadow', label: 'إطار مجسم مع ظل جانبي', cssKind: 'solid', defaultWidthPt: 2.25 },
];

export interface PageBorderArtDef {
  id: string;
  label: string;
  badge: string;
  defaultColor?: string;
}

export const PAGE_BORDER_ART_FRAMES: PageBorderArtDef[] = [
  { id: 'none', label: '(بلا)', badge: '—' },
  { id: 'royal', label: 'إطار أندلسي ملكي بزوايا عربية', badge: '❖', defaultColor: '#1e3a8a' },
  { id: 'islamic', label: 'إطار زخرفي إسلامي ديواني', badge: '◈', defaultColor: '#065f46' },
  { id: 'certificate', label: 'إطار شهادات التقدير الرسمية', badge: '🎖️', defaultColor: '#1e3a8a' },
  { id: 'gold', label: 'إطار ذهبي فاخر للوثائق', badge: '✨', defaultColor: '#b45309' },
];

export const PAGE_BORDER_WIDTH_OPTIONS: Array<{ value: number; label: string }> = [
  { value: 0.25, label: '0.25 نقطة' },
  { value: 0.5, label: '0.5 نقطة' },
  { value: 0.75, label: '0.75 نقطة' },
  { value: 1, label: '1 نقطة' },
  { value: 1.5, label: '1.5 نقطة' },
  { value: 2.25, label: '2.25 نقطة' },
  { value: 3, label: '3 نقطة' },
  { value: 4.5, label: '4.5 نقطة' },
  { value: 6, label: '6 نقطة' },
];

export const PAGE_BORDER_COLOR_PALETTE: string[] = [
  '#000000',
  '#1e293b',
  '#1e3a8a',
  '#1d4ed8',
  '#0369a1',
  '#047857',
  '#b45309',
  '#b91c1c',
  '#c00000',
  '#7c3aed',
  '#475569',
  '#64748b',
  '#2563eb',
  '#0d9488',
  '#d97706',
  '#dc2626',
  '#9333ea',
  '#334155',
];

export const ART_BORDER_STYLE_IDS = new Set([
  'royal',
  'islamic',
  'andalous',
  'diwani',
  'certificate',
  'gold',
]);

export function parseBorderWidthPt(rawWidth?: string | number, fallback: number = 2.25): number {
  if (typeof rawWidth === 'number' && !Number.isNaN(rawWidth) && rawWidth > 0) {
    return rawWidth;
  }
  if (typeof rawWidth === 'string') {
    const parsed = parseFloat(rawWidth);
    if (!Number.isNaN(parsed) && parsed > 0) {
      return parsed;
    }
  }
  return fallback;
}

export function normalizeBorderSides(sides?: Partial<PageBorderSides> | null): PageBorderSides {
  if (!sides) return { ...DEFAULT_BORDER_SIDES };
  return {
    top: sides.top !== false,
    bottom: sides.bottom !== false,
    right: sides.right !== false,
    left: sides.left !== false,
  };
}

export function normalizeBorderMarginsPt(margins?: Partial<PageBorderMarginsPt> | null): PageBorderMarginsPt {
  const clampPt = (v: unknown, def: number) => {
    const num = typeof v === 'number' ? v : Number(v);
    if (Number.isNaN(num)) return def;
    return Math.max(0, Math.min(72, Math.round(num * 10) / 10));
  };
  return {
    top: clampPt(margins?.top, DEFAULT_BORDER_MARGINS_PT.top),
    bottom: clampPt(margins?.bottom, DEFAULT_BORDER_MARGINS_PT.bottom),
    right: clampPt(margins?.right, DEFAULT_BORDER_MARGINS_PT.right),
    left: clampPt(margins?.left, DEFAULT_BORDER_MARGINS_PT.left),
  };
}

export function inferBorderPreset(
  rawStyle: string,
  sides: PageBorderSides,
  explicitPreset?: PageBorderPreset
): PageBorderPreset {
  if (rawStyle === 'none' || (!sides.top && !sides.bottom && !sides.right && !sides.left)) {
    return 'none';
  }
  const allSidesOn = sides.top && sides.bottom && sides.right && sides.left;
  if (!allSidesOn) return 'custom';
  if (explicitPreset && explicitPreset !== 'none' && explicitPreset !== 'custom') {
    return explicitPreset;
  }
  if (rawStyle === 'shadow') return 'shadow';
  return 'box';
}

export function doesBorderApplyToPage(
  applyTo: PageBorderApplyTo | undefined,
  pageNumber: number = 1
): boolean {
  const mode = applyTo || 'whole-document';
  if (mode === 'first-page-only') {
    return pageNumber <= 1;
  }
  if (mode === 'all-except-first') {
    return pageNumber > 1;
  }
  return true;
}

export interface ResolvedPageBorderLayout {
  enabled: boolean;
  appliesToPage: boolean;
  rawStyle: string;
  artFrame: string;
  patternId: string;
  preset: PageBorderPreset;
  sides: PageBorderSides;
  color: string;
  widthPt: number;
  widthPx: number;
  measureFrom: PageBorderMeasureFrom;
  marginsPt: PageBorderMarginsPt;
  insetPt: PageBorderMarginsPt;
  alwaysInFront: boolean;
  surroundHeader: boolean;
  surroundFooter: boolean;
  alignWithText: boolean;
  applyTo: PageBorderApplyTo;
  zIndex: number;
  frameThicknessPt: number;
  innerGapPt: number;
  isOrnateFrame: boolean;
}

/**
 * Computes the real visual thickness (in pt) from the outer edge of the frame
 * to its innermost stroke/ornament so thick or decorative borders sit inside the margin band
 * without touching the text or numbered lines.
 */
export function computeFrameThicknessPt(
  artFrame: string,
  patternId: string,
  preset: PageBorderPreset,
  widthPt: number
): { frameThicknessPt: number; innerGapPt: number; isOrnateFrame: boolean } {
  const effectiveStyle = artFrame !== 'none' ? artFrame : patternId;
  if (!effectiveStyle || effectiveStyle === 'none') {
    return { frameThicknessPt: 0, innerGapPt: 0, isOrnateFrame: false };
  }

  const isShadowOr3D = preset === 'shadow' || preset === '3d' || effectiveStyle === 'shadow';
  const shadowReservePt = isShadowOr3D ? 3 : 0;

  if (
    effectiveStyle === 'royal' ||
    effectiveStyle === 'islamic' ||
    effectiveStyle === 'andalous' ||
    effectiveStyle === 'diwani'
  ) {
    const outerW = Math.max(widthPt, 2);
    // outer border + 10px (~7.5pt) inner dashed ring + slight visual cushion
    return { frameThicknessPt: Math.round((outerW + 8.5 + shadowReservePt) * 10) / 10, innerGapPt: 8, isOrnateFrame: true };
  }

  if (effectiveStyle === 'certificate') {
    const outerW = Math.max(widthPt, 3);
    // outer border + 12px (~9pt) inner dashed ring
    return { frameThicknessPt: Math.round((outerW + 9.5 + shadowReservePt) * 10) / 10, innerGapPt: 8, isOrnateFrame: true };
  }

  if (effectiveStyle === 'gold') {
    const outerW = Math.max(widthPt, 2.75);
    // outer border + 6px (~4.5pt) gold inner ring + corner diamond
    return { frameThicknessPt: Math.round((outerW + 6.5 + shadowReservePt) * 10) / 10, innerGapPt: 7.5, isOrnateFrame: true };
  }

  if (effectiveStyle === 'triple') {
    const linePt = Math.max(0.75, widthPt * 0.35);
    const step1Pt = Math.max(2.6, linePt + 2);
    return {
      frameThicknessPt: Math.round((step1Pt * 2 + linePt + shadowReservePt) * 10) / 10,
      innerGapPt: 7,
      isOrnateFrame: false,
    };
  }

  if (
    effectiveStyle === 'court' ||
    effectiveStyle === 'double' ||
    effectiveStyle === 'double-navy' ||
    effectiveStyle === 'thick-thin' ||
    effectiveStyle === 'thin-thick'
  ) {
    const isThickThin = effectiveStyle === 'thick-thin' || effectiveStyle === 'court';
    const isThinThick = effectiveStyle === 'thin-thick';
    const outerPt = isThickThin
      ? Math.max(1.5, widthPt * 0.65)
      : isThinThick
      ? Math.max(0.75, widthPt * 0.28)
      : Math.max(0.75, widthPt * 0.42);
    const innerPt = isThickThin
      ? Math.max(0.75, widthPt * 0.25)
      : isThinThick
      ? Math.max(1.5, widthPt * 0.65)
      : outerPt;
    const gapPt = Math.max(2.25, outerPt + 1.5);
    return {
      frameThicknessPt: Math.round((gapPt + innerPt + shadowReservePt) * 10) / 10,
      innerGapPt: 6.5,
      isOrnateFrame: false,
    };
  }

  return {
    frameThicknessPt: Math.round((widthPt + shadowReservePt) * 10) / 10,
    innerGapPt: isShadowOr3D ? 7 : 6,
    isOrnateFrame: false,
  };
}

export function resolvePageBorderLayout(
  docState: Partial<WordDocumentState> | null | undefined,
  pageNumber: number = 1
): ResolvedPageBorderLayout {
  const rawStyle = (docState?.borderStyle || docState?.pageBorderStyle || 'none').trim() || 'none';
  const sides = normalizeBorderSides(docState?.pageBorderSides);
  const anySideEnabled = sides.top || sides.bottom || sides.right || sides.left;
  const enabled = Boolean(docState?.showBorders) && rawStyle !== 'none' && anySideEnabled;
  const applyTo: PageBorderApplyTo = docState?.pageBorderApplyTo || 'whole-document';
  const appliesToPage = enabled && doesBorderApplyToPage(applyTo, pageNumber);

  const explicitArt = docState?.pageBorderArt;
  const artFrame =
    explicitArt && explicitArt !== 'none'
      ? explicitArt
      : ART_BORDER_STYLE_IDS.has(rawStyle)
      ? rawStyle
      : 'none';

  const patternId = artFrame !== 'none' && ART_BORDER_STYLE_IDS.has(rawStyle) ? 'double' : rawStyle;
  const preset = inferBorderPreset(rawStyle, sides, docState?.pageBorderPreset);
  const color = docState?.borderColor || docState?.pageBorderColor || docState?.themeColor || '#1e3a8a';
  const widthPt = parseBorderWidthPt(docState?.pageBorderWidth ?? docState?.borderWidth, 2.25);
  const widthPx = Math.max(0.75, widthPt * PT_TO_PX);

  const measureFrom: PageBorderMeasureFrom = docState?.pageBorderMeasureFrom === 'text' ? 'text' : 'edge';
  const marginsPt = normalizeBorderMarginsPt(docState?.pageBorderMarginsPt);

  const alwaysInFront = docState?.pageBorderAlwaysInFront !== false;
  const surroundHeader = docState?.pageBorderSurroundHeader !== false;
  const surroundFooter = docState?.pageBorderSurroundFooter !== false;
  const alignWithText = docState?.pageBorderAlignWithText === true;

  const { showHeader, showFooter } = resolveWordEffectiveHeaderFooter(docState);

  const mtb = (docState as any)?.marginTopBottom !== undefined && (docState as any)?.marginTopBottom !== ''
    ? parseFloat(String((docState as any).marginTopBottom))
    : undefined;
  const mlr = (docState as any)?.marginLeftRight !== undefined && (docState as any)?.marginLeftRight !== ''
    ? parseFloat(String((docState as any).marginLeftRight))
    : undefined;
  const hasMtb = mtb !== undefined && !Number.isNaN(mtb);
  const hasMlr = mlr !== undefined && !Number.isNaN(mlr);
  const effectiveMarginsPreset = hasMtb || hasMlr ? 'custom' : docState?.margins;
  const effectiveCustom = hasMtb || hasMlr
    ? {
        top: hasMtb ? mtb! : (docState?.customMargins?.top ?? 0.5),
        bottom: hasMtb ? mtb! : (docState?.customMargins?.bottom ?? 0.5),
        left: hasMlr ? mlr! : (docState?.customMargins?.left ?? 0.5),
        right: hasMlr ? mlr! : (docState?.customMargins?.right ?? 0.5),
      }
    : docState?.customMargins;

  const marginsCm = getUnifiedMarginsCm(effectiveMarginsPreset, effectiveCustom);
  const headerHeightCm = showHeader ? Math.max(0.65, Math.min(1.4, marginsCm.top * 0.55)) : 0;
  const footerHeightCm = showFooter ? Math.max(0.5, Math.min(1.2, marginsCm.bottom * 0.5)) : 0;

  const { frameThicknessPt, innerGapPt, isOrnateFrame } = enabled
    ? computeFrameThicknessPt(artFrame, patternId, preset, widthPt)
    : { frameThicknessPt: 0, innerGapPt: 0, isOrnateFrame: false };

  // Hard minimum print-safe clearance from the outer A4 paper edge (~0.28cm–0.42cm)
  // so frames never glue to the physical edge of the sheet even when margins are narrow.
  const minPaperEdgeSafePt = isOrnateFrame ? 10 : 8;
  const bandOutwardPt = frameThicknessPt + innerGapPt;

  const computeMarginAnchoredInsetPt = (
    boundaryPt: number,
    userOffsetPt: number,
    preferInsideMarginBand: boolean
  ): number => {
    const safeOuterMax = Math.max(minPaperEdgeSafePt, boundaryPt - frameThicknessPt - 3);
    const idealFramedPos = Math.max(minPaperEdgeSafePt, boundaryPt - bandOutwardPt);

    if (preferInsideMarginBand) {
      // Anchor officially inside the document margin band around the text area
      // while allowing subtle user customization within [minPaperEdgeSafePt, safeOuterMax].
      const hasCustomMarginOffset =
        docState?.pageBorderMarginsPt !== undefined &&
        userOffsetPt !== DEFAULT_BORDER_MARGINS_PT.top;
      if (hasCustomMarginOffset && boundaryPt > bandOutwardPt + minPaperEdgeSafePt) {
        const clampedCustom = Math.max(minPaperEdgeSafePt, Math.min(safeOuterMax, userOffsetPt));
        return Math.round(clampedCustom * 10) / 10;
      }
      return Math.round(idealFramedPos * 10) / 10;
    }

    // Measure outward from printable text bounds (bounded so frame stays off the paper edge and off the text)
    const desiredFromText = boundaryPt - Math.min(userOffsetPt, Math.max(frameThicknessPt + 2, boundaryPt - minPaperEdgeSafePt));
    const clampedFromText = Math.max(minPaperEdgeSafePt, Math.min(safeOuterMax, Math.min(desiredFromText, idealFramedPos)));
    return Math.round(clampedFromText * 10) / 10;
  };

  let insetPt: PageBorderMarginsPt;
  if (!enabled) {
    insetPt = { top: 0, bottom: 0, right: 0, left: 0 };
  } else {
    const bodyTopBoundaryPt = (showHeader ? Math.max(marginsCm.top, headerHeightCm + 0.1) : marginsCm.top) * CM_TO_PT;
    const bodyBottomBoundaryPt = (showFooter ? Math.max(marginsCm.bottom, footerHeightCm + 0.1) : marginsCm.bottom) * CM_TO_PT;

    const topBoundaryPt = showHeader && !surroundHeader
      ? Math.max(bodyTopBoundaryPt, headerHeightCm * CM_TO_PT + bandOutwardPt * 0.5)
      : marginsCm.top * CM_TO_PT;
    const bottomBoundaryPt = showFooter && !surroundFooter
      ? Math.max(bodyBottomBoundaryPt, footerHeightCm * CM_TO_PT + bandOutwardPt * 0.5)
      : marginsCm.bottom * CM_TO_PT;

    const rightBoundaryPt = marginsCm.right * CM_TO_PT;
    const leftBoundaryPt = marginsCm.left * CM_TO_PT;

    const useMarginBand = measureFrom === 'edge';
    // When surrounding header/footer, ensure top/bottom border sits neatly above header/footer content
    const effectiveTopPt =
      showHeader && surroundHeader
        ? Math.max(minPaperEdgeSafePt, Math.min(topBoundaryPt - innerGapPt, 12))
        : computeMarginAnchoredInsetPt(topBoundaryPt, marginsPt.top, useMarginBand);
    const effectiveBottomPt =
      showFooter && surroundFooter
        ? Math.max(minPaperEdgeSafePt, Math.min(bottomBoundaryPt - innerGapPt, 12))
        : computeMarginAnchoredInsetPt(bottomBoundaryPt, marginsPt.bottom, useMarginBand);

    insetPt = {
      top: Math.round(effectiveTopPt * 10) / 10,
      bottom: Math.round(effectiveBottomPt * 10) / 10,
      right: computeMarginAnchoredInsetPt(rightBoundaryPt, marginsPt.right, useMarginBand),
      left: computeMarginAnchoredInsetPt(leftBoundaryPt, marginsPt.left, useMarginBand),
    };
  }

  return {
    enabled,
    appliesToPage,
    rawStyle,
    artFrame,
    patternId,
    preset,
    sides,
    color,
    widthPt,
    widthPx,
    measureFrom,
    marginsPt,
    insetPt,
    alwaysInFront,
    surroundHeader,
    surroundFooter,
    alignWithText,
    applyTo,
    zIndex: alwaysInFront ? 22 : 3,
    frameThicknessPt,
    innerGapPt,
    isOrnateFrame,
  };
}

export function adjustHexColor(hex: string, amount: number): string {
  const clean = (hex || '#1e3a8a').replace('#', '');
  const full = clean.length === 3 ? clean.split('').map((c) => c + c).join('') : clean;
  if (!/^[0-9a-fA-F]{6}$/.test(full)) return hex || '#1e3a8a';
  const clampByte = (n: number) => Math.max(0, Math.min(255, n));
  const r = clampByte(parseInt(full.slice(0, 2), 16) + amount);
  const g = clampByte(parseInt(full.slice(2, 4), 16) + amount);
  const b = clampByte(parseInt(full.slice(4, 6), 16) + amount);
  return `#${r.toString(16).padStart(2, '0')}${g.toString(16).padStart(2, '0')}${b.toString(16).padStart(2, '0')}`;
}
