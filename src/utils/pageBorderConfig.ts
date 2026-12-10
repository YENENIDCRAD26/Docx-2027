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
        top: hasMtb ? mtb! : (docState?.customMargins?.top ?? 1.8),
        bottom: hasMtb ? mtb! : (docState?.customMargins?.bottom ?? 1.8),
        left: hasMlr ? mlr! : (docState?.customMargins?.left ?? 1.8),
        right: hasMlr ? mlr! : (docState?.customMargins?.right ?? 1.8),
      }
    : docState?.customMargins;

  const marginsCm = getUnifiedMarginsCm(effectiveMarginsPreset, effectiveCustom);
  const headerHeightCm = showHeader ? Math.max(0.9, Math.min(1.5, marginsCm.top * 0.55)) : 0;
  const footerHeightCm = showFooter ? Math.max(0.8, Math.min(1.3, marginsCm.bottom * 0.45)) : 0;

  let insetPt: PageBorderMarginsPt;
  if (measureFrom === 'edge') {
    insetPt = {
      top: Math.round((marginsPt.top + (!surroundHeader && showHeader ? headerHeightCm * CM_TO_PT : 0)) * 10) / 10,
      bottom: Math.round((marginsPt.bottom + (!surroundFooter && showFooter ? footerHeightCm * CM_TO_PT : 0)) * 10) / 10,
      right: marginsPt.right,
      left: marginsPt.left,
    };
  } else {
    // Measure outward from printable text bounds
    const bodyTopCm = showHeader
      ? Math.max(marginsCm.top, headerHeightCm + 0.15)
      : marginsCm.top;
    const bodyBottomCm = showFooter
      ? Math.max(marginsCm.bottom, footerHeightCm + 0.15)
      : marginsCm.bottom;
    const textTopBoundaryCm = surroundHeader && showHeader ? marginsCm.top : bodyTopCm;
    const textBottomBoundaryCm = surroundFooter && showFooter ? marginsCm.bottom : bodyBottomCm;

    insetPt = {
      top: Math.max(2, Math.round((textTopBoundaryCm * CM_TO_PT - Math.min(marginsPt.top, textTopBoundaryCm * CM_TO_PT - 2)) * 10) / 10),
      bottom: Math.max(2, Math.round((textBottomBoundaryCm * CM_TO_PT - Math.min(marginsPt.bottom, textBottomBoundaryCm * CM_TO_PT - 2)) * 10) / 10),
      right: Math.max(2, Math.round((marginsCm.right * CM_TO_PT - Math.min(marginsPt.right, Math.max(0, marginsCm.right * CM_TO_PT - 2))) * 10) / 10),
      left: Math.max(2, Math.round((marginsCm.left * CM_TO_PT - Math.min(marginsPt.left, Math.max(0, marginsCm.left * CM_TO_PT - 2))) * 10) / 10),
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
