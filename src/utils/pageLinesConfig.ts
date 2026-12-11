import { PageLineStyle, WordDocumentState } from '../types';

export interface PageLinePresetInfo {
  id: PageLineStyle;
  name: string;
  shortLabel: string;
  description: string;
  defaultSpacing: number;
  icon: string;
  defaultMarginRule?: boolean;
  defaultColor?: string;
}

export const PAGE_LINE_PRESETS: PageLinePresetInfo[] = [
  {
    id: 'none',
    name: 'بدون تسطير (صفحة ناصعة)',
    shortLabel: 'بدون تسطير',
    description: 'صفحة فارغة خالية من خطوط التسطير',
    defaultSpacing: 28,
    icon: '🚫',
  },
  {
    id: 'ruled',
    name: 'مسطر قياسي (خط متصل)',
    shortLabel: 'مسطر قياسي',
    description: 'أسطر دفتر قياسية متوازنة للنصوص والملاحظات',
    defaultSpacing: 28,
    icon: '📝',
  },
  {
    id: 'narrow',
    name: 'مسطر ضيق (كثيف)',
    shortLabel: 'مسطر ضيق',
    description: 'مسافات أسطر ضيقة لاستيعاب نصوص أكثر',
    defaultSpacing: 22,
    icon: '≡',
  },
  {
    id: 'wide',
    name: 'مسطر واسع (مريح)',
    shortLabel: 'مسطر واسع',
    description: 'مسافات أسطر واسعة للخط الواضح والملاحظات',
    defaultSpacing: 36,
    icon: '☰',
  },
  {
    id: 'legal',
    name: 'مسطر قانوني (مع خط هامش)',
    shortLabel: 'مسطر قانوني',
    description: 'تسطير مفكرة رسمية مع خط هامش عمودي مزدوج',
    defaultSpacing: 28,
    icon: '⚖️',
    defaultMarginRule: true,
    defaultColor: '#93c5fd',
  },
  {
    id: 'double',
    name: 'تسطير مزدوج أنيق',
    shortLabel: 'تسطير مزدوج',
    description: 'خطوط تسطير مزدوجة لتنظيم الوثائق الرسمية',
    defaultSpacing: 32,
    icon: '═',
  },
  {
    id: 'dashed',
    name: 'تسطير متقطع',
    shortLabel: 'مسطر متقطع',
    description: 'خطوط إرشادية متقطعة خفيفة غير مزاحمة للنص',
    defaultSpacing: 28,
    icon: '╌',
  },
  {
    id: 'dotted',
    name: 'تسطير منقط',
    shortLabel: 'مسطر منقط',
    description: 'أسطر منقطة دقيقة مثالية للكتابة والملفات',
    defaultSpacing: 26,
    icon: '⋯',
  },
  {
    id: 'grid',
    name: 'شبكة مربعات (مربعات قياسية)',
    shortLabel: 'مربعات',
    description: 'شبكة مربعات متقاطعة للحسابات والجداول والرسوم',
    defaultSpacing: 24,
    icon: '▦',
  },
  {
    id: 'grid-fine',
    name: 'شبكة هندسية دقيقة',
    shortLabel: 'شبكة دقيقة',
    description: 'شبكة بيانية متقاربة عالية الدقة',
    defaultSpacing: 16,
    icon: '⊞',
  },
  {
    id: 'dots',
    name: 'تسطير نقطي (Dot Grid)',
    shortLabel: 'نقطي',
    description: 'توزيع نقطي عصري للتخطيط وتنسيق الصفحات',
    defaultSpacing: 22,
    icon: '⠿',
  },
];

export const PAGE_LINE_COLOR_SWATCHES = [
  { color: '#93c5fd', label: 'أزرق سماوي (دفتر)' },
  { color: '#94a3b8', label: 'رمادي مكتبي' },
  { color: '#cbd5e1', label: 'رمادي ناعم' },
  { color: '#86efac', label: 'أخضر هادئ' },
  { color: '#fca5a5', label: 'وردي مرجاني' },
  { color: '#fcd34d', label: 'ذهبي دافئ' },
  { color: '#1e3a8a', label: 'كحلي رسمي' },
];

export const PAGE_LINE_SPACING_OPTIONS = [
  { value: 18, label: 'دقيق جداً' },
  { value: 22, label: 'ضيق' },
  { value: 28, label: 'قياسي' },
  { value: 34, label: 'واسع' },
  { value: 42, label: 'عريض' },
];

export function isPageLinesEnabled(docState?: Partial<WordDocumentState> | null): boolean {
  return Boolean(docState?.pageLineStyle && docState.pageLineStyle !== 'none');
}

export function getPageLinePreset(style?: PageLineStyle | string): PageLinePresetInfo {
  return PAGE_LINE_PRESETS.find((p) => p.id === style) || PAGE_LINE_PRESETS[0];
}

export interface ResolvedPageLineLayout {
  enabled: boolean;
  style: PageLineStyle;
  color: string;
  spacingPx: number;
  opacity: number;
  marginRule: boolean;
  direction: 'rtl' | 'ltr';
  topCm: number;
  bottomCm: number;
  leftCm: number;
  rightCm: number;
  marginRuleOffsetCm: number;
  rowCount: number;
  colCount: number;
  cssBorderStyle: 'solid' | 'dashed' | 'dotted' | 'double';
  borderWidthPx: number;
  isGrid: boolean;
  isDotGrid: boolean;
  hasTopAccentRule: boolean;
}

const PX_PER_CM = 96 / 2.54;

export function resolvePageLineLayout(
  docState: Partial<WordDocumentState>,
  pageWidthCm: number = 21,
  pageHeightCm: number = 29.7,
  hasBorderFrame: boolean = false
): ResolvedPageLineLayout {
  const style = (docState.pageLineStyle || 'none') as PageLineStyle;
  const enabled = style !== 'none';
  const preset = getPageLinePreset(style);
  const rawSpacing = Number(docState.pageLineSpacing);
  const spacingPx =
    Number.isFinite(rawSpacing) && rawSpacing >= 12 && rawSpacing <= 72
      ? Math.round(rawSpacing)
      : preset.defaultSpacing;

  const color = docState.pageLineColor || preset.defaultColor || '#93c5fd';
  const rawOpacity = Number(docState.pageLineOpacity);
  const opacity = Number.isFinite(rawOpacity) && rawOpacity >= 0.15 && rawOpacity <= 1 ? rawOpacity : 0.78;
  const marginRule = docState.pageLineMarginRule !== undefined ? Boolean(docState.pageLineMarginRule) : style === 'legal';
  const direction: 'rtl' | 'ltr' = docState.direction === 'ltr' ? 'ltr' : 'rtl';

  // Keep ruled lines cleanly inside ornamental/double borders when border frame is active
  const topCm = hasBorderFrame ? 1.05 : 1.0;
  const bottomCm = hasBorderFrame ? 0.95 : 0.75;
  const leftCm = hasBorderFrame ? 0.9 : 0;
  const rightCm = hasBorderFrame ? 0.9 : 0;
  const marginRuleOffsetCm = hasBorderFrame ? 2.1 : 1.75;

  const usableHeightPx = Math.max(40, (pageHeightCm - topCm - bottomCm) * PX_PER_CM);
  const usableWidthPx = Math.max(40, (pageWidthCm - leftCm - rightCm) * PX_PER_CM);

  const rowCount = Math.min(90, Math.max(1, Math.floor(usableHeightPx / spacingPx)));
  const isGrid = style === 'grid' || style === 'grid-fine';
  const isDotGrid = style === 'dots';
  const colCount = isGrid ? Math.min(80, Math.max(1, Math.floor(usableWidthPx / spacingPx))) : 0;

  let cssBorderStyle: 'solid' | 'dashed' | 'dotted' | 'double' = 'solid';
  let borderWidthPx = 1;
  if (style === 'dashed') cssBorderStyle = 'dashed';
  else if (style === 'dotted') cssBorderStyle = 'dotted';
  else if (style === 'double') {
    cssBorderStyle = 'double';
    borderWidthPx = 3;
  }

  return {
    enabled,
    style,
    color,
    spacingPx,
    opacity,
    marginRule,
    direction,
    topCm,
    bottomCm,
    leftCm,
    rightCm,
    marginRuleOffsetCm,
    rowCount,
    colCount,
    cssBorderStyle,
    borderWidthPx,
    isGrid,
    isDotGrid,
    hasTopAccentRule: style === 'ruled' || style === 'wide' || style === 'narrow' || style === 'legal' || style === 'double',
  };
}

export function buildPageLinesOverlayHtml(
  docState: Partial<WordDocumentState>,
  pageWidthCm: number = 21,
  pageHeightCm: number = 29.7,
  hasBorderFrame: boolean = false
): string {
  const layout = resolvePageLineLayout(docState, pageWidthCm, pageHeightCm, hasBorderFrame);
  if (!layout.enabled) return '';

  const marginLineColor = '#f87171';
  const horizontalMarginOffsetCm = Math.max(0, layout.marginRuleOffsetCm - (layout.direction === 'rtl' ? layout.rightCm : layout.leftCm));

  const marginRuleHtml = layout.marginRule
    ? `<div style="position: absolute; top: 0; bottom: 0; ${layout.direction === 'rtl' ? `right: ${horizontalMarginOffsetCm}cm;` : `left: ${horizontalMarginOffsetCm}cm;`} width: 4px; ${layout.direction === 'rtl' ? `border-right: 1px solid ${marginLineColor}; border-left: 1px solid ${marginLineColor};` : `border-left: 1px solid ${marginLineColor}; border-right: 1px solid ${marginLineColor};`} opacity: 0.72; pointer-events: none; -webkit-print-color-adjust: exact; print-color-adjust: exact;"></div>`
    : '';

  if (layout.isDotGrid) {
    return `
      <div
        data-page-lines-layer="true"
        aria-hidden="true"
        style="position: absolute; top: ${layout.topCm}cm; right: ${layout.rightCm}cm; bottom: ${layout.bottomCm}cm; left: ${layout.leftCm}cm; pointer-events: none; user-select: none; z-index: 4; overflow: hidden; opacity: ${layout.opacity}; background-image: radial-gradient(circle, ${layout.color} 1.25px, transparent 1.25px); background-size: ${layout.spacingPx}px ${layout.spacingPx}px; background-position: center top; -webkit-print-color-adjust: exact; print-color-adjust: exact;"
      >
        ${marginRuleHtml}
      </div>
    `;
  }

  let rowsHtml = '';
  for (let i = 0; i < layout.rowCount; i++) {
    rowsHtml += `<div style="width: 100%; height: ${layout.spacingPx}px; box-sizing: border-box; border-bottom: ${layout.borderWidthPx}px ${layout.cssBorderStyle} ${layout.color}; flex-shrink: 0;"></div>`;
  }

  let colsHtml = '';
  if (layout.isGrid && layout.colCount > 0) {
    let colDivs = '';
    for (let c = 0; c < layout.colCount; c++) {
      colDivs += `<div style="height: 100%; width: ${layout.spacingPx}px; box-sizing: border-box; border-left: 1px solid ${layout.color}; flex-shrink: 0;"></div>`;
    }
    colsHtml = `<div dir="ltr" style="position: absolute; inset: 0; display: flex; flex-direction: row; pointer-events: none; overflow: hidden;">${colDivs}</div>`;
  }

  const topHeaderRuleCss = layout.hasTopAccentRule
    ? `border-top: 2px solid ${layout.color};`
    : '';

  return `
    <div
      data-page-lines-layer="true"
      aria-hidden="true"
      style="position: absolute; top: ${layout.topCm}cm; right: ${layout.rightCm}cm; bottom: ${layout.bottomCm}cm; left: ${layout.leftCm}cm; pointer-events: none; user-select: none; z-index: 4; overflow: hidden; opacity: ${layout.opacity}; display: flex; flex-direction: column; ${topHeaderRuleCss} -webkit-print-color-adjust: exact; print-color-adjust: exact;"
    >
      ${colsHtml}
      ${rowsHtml}
      ${marginRuleHtml}
    </div>
  `;
}
