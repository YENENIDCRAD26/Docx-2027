export type ShapeCategoryTab = 'all' | 'basic' | 'lines' | 'geometry' | 'math' | 'decorative';

export interface ShapeControlPoint {
  x?: number;
  y?: number;
  deg?: number;
  skew?: number;
  inset?: number;
  innerRatio?: number;
}

export interface ShapeCatalogItem {
  id: string;
  name: string;
  category: Exclude<ShapeCategoryTab, 'all'>;
  hasEditableText?: boolean;
  aspectLocked?: boolean;
  defaultWidthPx: number;
  defaultHeightPx?: number;
  accentColor: string;
  fillColor: string;
  strokeColor: string;
  textColor?: string;
  strokeWidth?: number;
  strokeStyle?: 'solid' | 'dashed' | 'double';
  defaultCtrl?: ShapeControlPoint;
  previewSvg: string;
  generateHtml: (uid?: string) => string;
}

export const RECENT_SHAPES_STORAGE_KEY = 'office_word_recent_shapes_v1';
const MAX_RECENT_SHAPES = 8;

export function createShapeUid(): string {
  return `shape_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
}

export function getRecentShapeIds(): string[] {
  try {
    const raw = localStorage.getItem(RECENT_SHAPES_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed.filter((id): id is string => typeof id === 'string') : [];
  } catch {
    return [];
  }
}

export function recordRecentShapeId(shapeId: string): string[] {
  const existing = getRecentShapeIds().filter((id) => id !== shapeId);
  const next = [shapeId, ...existing].slice(0, MAX_RECENT_SHAPES);
  try {
    localStorage.setItem(RECENT_SHAPES_STORAGE_KEY, JSON.stringify(next));
  } catch {}
  return next;
}

export const SHAPE_TABS: Array<{ id: ShapeCategoryTab; label: string }> = [
  { id: 'all', label: 'الكل' },
  { id: 'basic', label: 'أساسية ونص' },
  { id: 'lines', label: 'خطوط وموصلات' },
  { id: 'geometry', label: 'هندسة وزوايا' },
  { id: 'math', label: 'رموز رياضية' },
  { id: 'decorative', label: 'زخرفة وإشارات' },
];

export const SHAPE_SECTION_TITLES: Record<Exclude<ShapeCategoryTab, 'all'>, string> = {
  basic: 'الأشكال الأساسية ومربعات النص',
  lines: 'الخطوط والأسهم والموصلات',
  geometry: 'الهندسة والزوايا',
  math: 'الرموز الرياضية',
  decorative: 'الإشارات التوضيحية والزخرفة الإسلامية',
};

function enforceNonScalingStroke(svgBody: string): string {
  return svgBody.replace(
    /<(path|rect|circle|ellipse|polygon|polyline|line)\b(?![^>]*\bvector-effect=)/gi,
    '<$1 vector-effect="non-scaling-stroke"'
  );
}

interface WrapSvgOptions {
  id: string;
  category: Exclude<ShapeCategoryTab, 'all'>;
  defaultWidthPx: number;
  viewBoxW: number;
  viewBoxH: number;
  fillColor: string;
  strokeColor: string;
  textColor?: string;
  strokeWidth?: number;
  strokeStyle?: 'solid' | 'dashed' | 'double';
  aspectLocked?: boolean;
  defaultCtrl?: ShapeControlPoint;
  defaultText?: string;
  textInset?: string;
  textFontSize?: string;
}

function wrapSvgShape(opts: WrapSvgOptions, uid: string, innerSvgElements: string): string {
  const aspectLocked = opts.aspectLocked !== false;
  const preserveAspectRatio = aspectLocked ? 'xMidYMid meet' : 'none';
  const defaultHeightPx = Math.round((opts.defaultWidthPx * opts.viewBoxH) / Math.max(1, opts.viewBoxW));
  const ctrlAttr = opts.defaultCtrl
    ? ` data-shape-ctrl='${JSON.stringify(opts.defaultCtrl)}'`
    : '';
  const processedBody = enforceNonScalingStroke(innerSvgElements);
  const svgMarkup = `<svg viewBox="0 0 ${opts.viewBoxW} ${opts.viewBoxH}" preserveAspectRatio="${preserveAspectRatio}" style="width:100%;height:100%;display:block;overflow:visible;" xmlns="http://www.w3.org/2000/svg">${processedBody}</svg>`;

  const textLayer = opts.defaultText
    ? `<div class="word-shape-text" contenteditable="true" dir="rtl" style="position:absolute;inset:${opts.textInset || '16% 14%'};display:flex;flex-direction:column;align-items:center;justify-content:center;outline:none;overflow:hidden;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;letter-spacing:0px;text-align:center;color:${opts.textColor || opts.strokeColor};font-weight:700;font-size:${opts.textFontSize || 'inherit'};line-height:1.55;">${opts.defaultText}</div>`
    : '';

  return `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="${opts.id}" data-shape-id="${opts.id}" data-shape-category="${opts.category}" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-aspect-locked="${aspectLocked ? 'true' : 'false'}" data-shape-fill="${opts.fillColor}" data-shape-stroke="${opts.strokeColor}" data-shape-stroke-width="${opts.strokeWidth ?? 3}" data-shape-stroke-style="${opts.strokeStyle ?? 'solid'}" data-shape-text-color="${opts.textColor || opts.strokeColor}"${ctrlAttr} contenteditable="false" dir="rtl" style="display:block;width:${opts.defaultWidthPx}px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;user-select:none;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;height:${defaultHeightPx}px;max-width:100%;display:block;position:relative;box-sizing:border-box;">${svgMarkup}${textLayer}</div>
</div>`;
}

export const SHAPE_CATALOG: ShapeCatalogItem[] = [
  // ===================== 1. الأشكال الأساسية ومربعات النص =====================
  {
    id: 'rect',
    name: 'مستطيل',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: false,
    defaultWidthPx: 220,
    defaultHeightPx: 110,
    accentColor: '#2563eb',
    fillColor: '#eff6ff',
    strokeColor: '#2563eb',
    textColor: '#1e3a8a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="6" width="52" height="28" rx="2" fill="#eff6ff" stroke="#2563eb" stroke-width="2.5"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="rect" data-shape-id="rect" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-aspect-locked="false" data-shape-fill="#eff6ff" data-shape-stroke="#2563eb" data-shape-stroke-width="2" data-shape-stroke-style="solid" data-shape-text-color="#1e3a8a" contenteditable="false" dir="rtl" style="display:block;width:220px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;height:110px;background-color:#eff6ff;border:2px solid #2563eb;border-radius:3px;padding:8px 12px;display:flex;align-items:center;justify-content:center;position:relative;box-sizing:border-box;overflow:hidden;"></div>
</div>`,
  },
  {
    id: 'rounded-rect',
    name: 'مستطيل مستدير',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: false,
    defaultWidthPx: 220,
    defaultHeightPx: 110,
    accentColor: '#16a34a',
    fillColor: '#f0fdf4',
    strokeColor: '#16a34a',
    textColor: '#14532d',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="6" width="52" height="28" rx="9" fill="#f0fdf4" stroke="#16a34a" stroke-width="2.5"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="rounded-rect" data-shape-id="rounded-rect" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-aspect-locked="false" data-shape-fill="#f0fdf4" data-shape-stroke="#16a34a" data-shape-stroke-width="2" data-shape-stroke-style="solid" data-shape-text-color="#14532d" contenteditable="false" dir="rtl" style="display:block;width:220px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;height:110px;background-color:#f0fdf4;border:2px solid #16a34a;border-radius:16px;padding:8px 12px;display:flex;align-items:center;justify-content:center;position:relative;box-sizing:border-box;overflow:hidden;"></div>
</div>`,
  },
  {
    id: 'textbox',
    name: 'مربع نص حر',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: false,
    defaultWidthPx: 340,
    defaultHeightPx: 88,
    accentColor: '#334155',
    fillColor: '#ffffff',
    strokeColor: '#475569',
    textColor: '#0f172a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="6" width="52" height="28" rx="3" fill="#ffffff" stroke="#475569" stroke-width="2" stroke-dasharray="4 2"/><line x1="14" y1="15" x2="50" y2="15" stroke="#64748b" stroke-width="2"/><line x1="20" y1="23" x2="50" y2="23" stroke="#94a3b8" stroke-width="2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="textbox" data-shape-id="textbox" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-aspect-locked="false" data-shape-fill="#ffffff" data-shape-stroke="#475569" data-shape-stroke-width="1.5" data-shape-stroke-style="solid" data-shape-text-color="#0f172a" contenteditable="false" dir="rtl" style="display:block;width:340px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;min-height:80px;background-color:#ffffff;border:1.5px solid #475569;border-radius:6px;padding:12px 16px;box-sizing:border-box;box-shadow:0 2px 6px rgba(15,23,42,0.06);overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;min-height:52px;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;letter-spacing:0px;text-align:right;color:#0f172a;font-size:inherit;line-height:1.6;">اكتب النص المطلوب داخل هذا المربع...</div>
  </div>
</div>`,
  },
  {
    id: 'circle',
    name: 'دائرة',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 140,
    defaultHeightPx: 140,
    accentColor: '#0284c7',
    fillColor: '#e0f2fe',
    strokeColor: '#0284c7',
    textColor: '#0c4a6e',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><circle cx="32" cy="20" r="15" fill="#e0f2fe" stroke="#0284c7" stroke-width="2.5"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'circle',
          category: 'basic',
          defaultWidthPx: 140,
          viewBoxW: 120,
          viewBoxH: 120,
          fillColor: '#e0f2fe',
          strokeColor: '#0284c7',
          textColor: '#0c4a6e',
          aspectLocked: true,
        },
        uid,
        `<ellipse cx="60" cy="60" rx="54" ry="54" fill="#e0f2fe" stroke="#0284c7" stroke-width="3"/>`
      ),
  },
  {
    id: 'triangle',
    name: 'مثلث',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 150,
    defaultHeightPx: 130,
    accentColor: '#dc2626',
    fillColor: '#fef2f2',
    strokeColor: '#dc2626',
    textColor: '#7f1d1d',
    defaultCtrl: { x: 60 },
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="32,4 56,35 8,35" fill="#fef2f2" stroke="#dc2626" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'triangle',
          category: 'basic',
          defaultWidthPx: 150,
          viewBoxW: 120,
          viewBoxH: 105,
          fillColor: '#fef2f2',
          strokeColor: '#dc2626',
          textColor: '#7f1d1d',
          aspectLocked: true,
          defaultCtrl: { x: 60 },
        },
        uid,
        `<polygon points="60,6 114,98 6,98" fill="#fef2f2" stroke="#dc2626" stroke-width="3" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'parallelogram',
    name: 'متوازي أضلاع',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 210,
    defaultHeightPx: 105,
    accentColor: '#0284c7',
    fillColor: '#eff6ff',
    strokeColor: '#0284c7',
    textColor: '#1e3a8a',
    defaultCtrl: { skew: 36 },
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="16,7 56,7 48,33 8,33" fill="#eff6ff" stroke="#0284c7" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'parallelogram',
          category: 'basic',
          defaultWidthPx: 210,
          viewBoxW: 180,
          viewBoxH: 90,
          fillColor: '#eff6ff',
          strokeColor: '#0284c7',
          textColor: '#1e3a8a',
          aspectLocked: true,
          defaultCtrl: { skew: 36 },
        },
        uid,
        `<polygon points="36,6 174,6 144,84 6,84" fill="#eff6ff" stroke="#0284c7" stroke-width="3" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'trapezoid',
    name: 'شبه منحرف',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 210,
    defaultHeightPx: 105,
    accentColor: '#db2777',
    fillColor: '#fdf2f8',
    strokeColor: '#db2777',
    textColor: '#831843',
    defaultCtrl: { inset: 38 },
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="18,7 46,7 56,33 8,33" fill="#fdf2f8" stroke="#db2777" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'trapezoid',
          category: 'basic',
          defaultWidthPx: 210,
          viewBoxW: 180,
          viewBoxH: 90,
          fillColor: '#fdf2f8',
          strokeColor: '#db2777',
          textColor: '#831843',
          aspectLocked: true,
          defaultCtrl: { inset: 38 },
        },
        uid,
        `<polygon points="38,6 142,6 174,84 6,84" fill="#fdf2f8" stroke="#db2777" stroke-width="3" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'diamond',
    name: 'معين',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 150,
    defaultHeightPx: 120,
    accentColor: '#7c3aed',
    fillColor: '#f5f3ff',
    strokeColor: '#7c3aed',
    textColor: '#4c1d95',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="32,4 56,20 32,36 8,20" fill="#f5f3ff" stroke="#7c3aed" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'diamond',
          category: 'basic',
          defaultWidthPx: 150,
          viewBoxW: 120,
          viewBoxH: 96,
          fillColor: '#f5f3ff',
          strokeColor: '#7c3aed',
          textColor: '#4c1d95',
          aspectLocked: true,
        },
        uid,
        `<polygon points="60,6 114,48 60,90 6,48" fill="#f5f3ff" stroke="#7c3aed" stroke-width="3" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'pentagon',
    name: 'خماسي',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 150,
    defaultHeightPx: 140,
    accentColor: '#0891b2',
    fillColor: '#ecfeff',
    strokeColor: '#0891b2',
    textColor: '#164e63',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="32,4 54,17 45,36 19,36 10,17" fill="#ecfeff" stroke="#0891b2" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'pentagon',
          category: 'basic',
          defaultWidthPx: 150,
          viewBoxW: 120,
          viewBoxH: 112,
          fillColor: '#ecfeff',
          strokeColor: '#0891b2',
          textColor: '#164e63',
          aspectLocked: true,
        },
        uid,
        `<polygon points="60,6 112,42 92,104 28,104 8,42" fill="#ecfeff" stroke="#0891b2" stroke-width="3" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'octagon',
    name: 'مثمن',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 150,
    defaultHeightPx: 140,
    accentColor: '#d97706',
    fillColor: '#fffbeb',
    strokeColor: '#d97706',
    textColor: '#78350f',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="22,5 42,5 54,14 54,26 42,35 22,35 10,26 10,14" fill="#fffbeb" stroke="#d97706" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'octagon',
          category: 'basic',
          defaultWidthPx: 150,
          viewBoxW: 120,
          viewBoxH: 112,
          fillColor: '#fffbeb',
          strokeColor: '#d97706',
          textColor: '#78350f',
          aspectLocked: true,
        },
        uid,
        `<polygon points="38,6 82,6 114,36 114,76 82,106 38,106 6,76 6,36" fill="#fffbeb" stroke="#d97706" stroke-width="3" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'heart',
    name: 'قلب',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 130,
    defaultHeightPx: 120,
    accentColor: '#e11d48',
    fillColor: '#ffe4e6',
    strokeColor: '#e11d48',
    textColor: '#881337',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M32 34 C32 34 15 24 15 14 C15 8 20 5 25 5 C28 5 30 7 32 10 C34 7 36 5 39 5 C44 5 49 8 49 14 C49 24 32 34 32 34 Z" fill="#ffe4e6" stroke="#e11d48" stroke-width="2.2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'heart',
          category: 'basic',
          defaultWidthPx: 130,
          viewBoxW: 100,
          viewBoxH: 92,
          fillColor: '#ffe4e6',
          strokeColor: '#e11d48',
          textColor: '#881337',
          aspectLocked: true,
        },
        uid,
        `<path d="M50 86 C50 86 10 61 10 33 C10 17 23 8 36 8 C44 8 48 13 50 17 C52 13 56 8 64 8 C77 8 90 17 90 33 C90 61 50 86 50 86 Z" fill="#ffe4e6" stroke="#e11d48" stroke-width="3"/>`
      ),
  },
  {
    id: 'star-5',
    name: 'نجمة',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 130,
    defaultHeightPx: 124,
    accentColor: '#ca8a04',
    fillColor: '#fef08a',
    strokeColor: '#ca8a04',
    textColor: '#713f12',
    defaultCtrl: { innerRatio: 0.42 },
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="32,4 37,15 49,15 39,23 43,35 32,28 21,35 25,23 15,15 27,15" fill="#fef08a" stroke="#ca8a04" stroke-width="2" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'star-5',
          category: 'basic',
          defaultWidthPx: 130,
          viewBoxW: 110,
          viewBoxH: 105,
          fillColor: '#fef08a',
          strokeColor: '#ca8a04',
          textColor: '#713f12',
          aspectLocked: true,
          defaultCtrl: { innerRatio: 0.42 },
        },
        uid,
        `<polygon points="55,6 68,38 103,38 75,59 86,95 55,73 24,95 35,59 7,38 42,38" fill="#fef08a" stroke="#ca8a04" stroke-width="3" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'callout',
    name: 'فقاعة',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: false,
    defaultWidthPx: 320,
    accentColor: '#4338ca',
    fillColor: '#eef2ff',
    strokeColor: '#4338ca',
    textColor: '#1e1b4b',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M10 6 H54 A4 4 0 0 1 58 10 V24 A4 4 0 0 1 54 28 H36 L26 36 L26 28 H10 A4 4 0 0 1 6 24 V10 A4 4 0 0 1 10 6 Z" fill="#eef2ff" stroke="#4338ca" stroke-width="2.2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="callout" data-shape-id="callout" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-aspect-locked="false" data-shape-fill="#eef2ff" data-shape-stroke="#4338ca" data-shape-stroke-width="2" data-shape-stroke-style="solid" data-shape-text-color="#1e1b4b" contenteditable="false" dir="rtl" style="display:block;width:320px;max-width:100%;margin:10px auto 18px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;background-color:#eef2ff;border:2px solid #4338ca;border-radius:12px;padding:12px 16px;box-sizing:border-box;overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;min-height:36px;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;letter-spacing:0px;text-align:right;color:#1e1b4b;font-weight:500;line-height:1.6;">ملاحظة أو تعليق توضيحي...</div>
  </div>
</div>`,
  },
  {
    id: 'title-strip',
    name: 'شريط عنوان',
    category: 'basic',
    hasEditableText: true,
    aspectLocked: false,
    defaultWidthPx: 440,
    accentColor: '#1e40af',
    fillColor: '#eff6ff',
    strokeColor: '#1e40af',
    textColor: '#1e3a8a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="11" width="52" height="18" rx="3" fill="#eff6ff" stroke="#1e40af" stroke-width="2"/><rect x="52" y="11" width="6" height="18" fill="#1e40af"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="title-strip" data-shape-id="title-strip" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-aspect-locked="false" data-shape-fill="#eff6ff" data-shape-stroke="#1e40af" data-shape-stroke-width="1.5" data-shape-stroke-style="solid" data-shape-text-color="#1e3a8a" contenteditable="false" dir="rtl" style="display:block;width:440px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;background-color:#eff6ff;border:1.5px solid #1e40af;border-right:8px solid #1e40af;border-radius:4px;padding:10px 16px;box-sizing:border-box;overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;letter-spacing:0px;text-align:right;color:#1e3a8a;font-weight:700;font-size:1.05em;line-height:1.5;">عنوان القسم أو البند الرئيسي</div>
  </div>
</div>`,
  },

  // ===================== 2. الخطوط والأسهم والموصلات =====================
  {
    id: 'line-solid',
    name: 'خط مفرد',
    category: 'lines',
    aspectLocked: false,
    defaultWidthPx: 500,
    accentColor: '#1e293b',
    fillColor: 'transparent',
    strokeColor: '#1e293b',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="6" y1="20" x2="58" y2="20" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'line-solid',
          category: 'lines',
          defaultWidthPx: 500,
          viewBoxW: 400,
          viewBoxH: 18,
          fillColor: 'transparent',
          strokeColor: '#1e293b',
          aspectLocked: false,
        },
        uid,
        `<line x1="4" y1="9" x2="396" y2="9" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/>`
      ),
  },
  {
    id: 'line-double',
    name: 'خط مزدوج',
    category: 'lines',
    aspectLocked: false,
    defaultWidthPx: 500,
    accentColor: '#1e293b',
    fillColor: 'transparent',
    strokeColor: '#1e293b',
    strokeStyle: 'double',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="6" y1="16" x2="58" y2="16" stroke="#1e293b" stroke-width="2"/><line x1="6" y1="24" x2="58" y2="24" stroke="#1e293b" stroke-width="2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'line-double',
          category: 'lines',
          defaultWidthPx: 500,
          viewBoxW: 400,
          viewBoxH: 22,
          fillColor: 'transparent',
          strokeColor: '#1e293b',
          strokeStyle: 'double',
          aspectLocked: false,
        },
        uid,
        `<line x1="4" y1="7" x2="396" y2="7" stroke="#1e293b" stroke-width="2.5" stroke-linecap="round"/><line x1="4" y1="15" x2="396" y2="15" stroke="#1e293b" stroke-width="2.5" stroke-linecap="round"/>`
      ),
  },
  {
    id: 'line-dashed',
    name: 'خط متقطع',
    category: 'lines',
    aspectLocked: false,
    defaultWidthPx: 500,
    accentColor: '#475569',
    fillColor: 'transparent',
    strokeColor: '#475569',
    strokeStyle: 'dashed',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="6" y1="20" x2="58" y2="20" stroke="#475569" stroke-width="3" stroke-dasharray="6 4" stroke-linecap="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'line-dashed',
          category: 'lines',
          defaultWidthPx: 500,
          viewBoxW: 400,
          viewBoxH: 18,
          fillColor: 'transparent',
          strokeColor: '#475569',
          strokeStyle: 'dashed',
          aspectLocked: false,
        },
        uid,
        `<line x1="4" y1="9" x2="396" y2="9" stroke="#475569" stroke-width="3" stroke-dasharray="12 8" stroke-linecap="round"/>`
      ),
  },
  {
    id: 'arrow-left',
    name: 'سهم لليسار',
    category: 'lines',
    aspectLocked: false,
    defaultWidthPx: 260,
    accentColor: '#2563eb',
    fillColor: 'transparent',
    strokeColor: '#2563eb',
    defaultCtrl: { x: 28 },
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="56" y1="20" x2="14" y2="20" stroke="#2563eb" stroke-width="3" stroke-linecap="round"/><polygon points="8,20 20,13 20,27" fill="#2563eb"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'arrow-left',
          category: 'lines',
          defaultWidthPx: 260,
          viewBoxW: 240,
          viewBoxH: 36,
          fillColor: 'transparent',
          strokeColor: '#2563eb',
          aspectLocked: false,
          defaultCtrl: { x: 28 },
        },
        uid,
        `<line x1="230" y1="18" x2="24" y2="18" stroke="#2563eb" stroke-width="3.5" stroke-linecap="round"/><polygon points="8,18 28,8 28,28" fill="#2563eb"/>`
      ),
  },
  {
    id: 'arrow-right',
    name: 'سهم لليمين',
    category: 'lines',
    aspectLocked: false,
    defaultWidthPx: 260,
    accentColor: '#2563eb',
    fillColor: 'transparent',
    strokeColor: '#2563eb',
    defaultCtrl: { x: 212 },
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="8" y1="20" x2="50" y2="20" stroke="#2563eb" stroke-width="3" stroke-linecap="round"/><polygon points="56,20 44,13 44,27" fill="#2563eb"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'arrow-right',
          category: 'lines',
          defaultWidthPx: 260,
          viewBoxW: 240,
          viewBoxH: 36,
          fillColor: 'transparent',
          strokeColor: '#2563eb',
          aspectLocked: false,
          defaultCtrl: { x: 212 },
        },
        uid,
        `<line x1="10" y1="18" x2="216" y2="18" stroke="#2563eb" stroke-width="3.5" stroke-linecap="round"/><polygon points="232,18 212,8 212,28" fill="#2563eb"/>`
      ),
  },
  {
    id: 'arrow-double',
    name: 'سهم مزدوج',
    category: 'lines',
    aspectLocked: false,
    defaultWidthPx: 280,
    accentColor: '#0284c7',
    fillColor: 'transparent',
    strokeColor: '#0284c7',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="14" y1="20" x2="50" y2="20" stroke="#0284c7" stroke-width="3"/><polygon points="7,20 18,13 18,27" fill="#0284c7"/><polygon points="57,20 46,13 46,27" fill="#0284c7"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'arrow-double',
          category: 'lines',
          defaultWidthPx: 280,
          viewBoxW: 260,
          viewBoxH: 36,
          fillColor: 'transparent',
          strokeColor: '#0284c7',
          aspectLocked: false,
        },
        uid,
        `<line x1="26" y1="18" x2="234" y2="18" stroke="#0284c7" stroke-width="3.5"/><polygon points="8,18 28,8 28,28" fill="#0284c7"/><polygon points="252,18 232,8 232,28" fill="#0284c7"/>`
      ),
  },
  {
    id: 'connector-curved',
    name: 'موصل منحني',
    category: 'lines',
    aspectLocked: true,
    defaultWidthPx: 220,
    accentColor: '#7c3aed',
    fillColor: 'transparent',
    strokeColor: '#7c3aed',
    defaultCtrl: { x: 100, y: 10 },
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M10 30 Q32 4 54 30" fill="none" stroke="#7c3aed" stroke-width="3" stroke-linecap="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'connector-curved',
          category: 'lines',
          defaultWidthPx: 220,
          viewBoxW: 200,
          viewBoxH: 76,
          fillColor: 'transparent',
          strokeColor: '#7c3aed',
          aspectLocked: true,
          defaultCtrl: { x: 100, y: 10 },
        },
        uid,
        `<path d="M12 60 Q100 10 188 60" fill="none" stroke="#7c3aed" stroke-width="3.5" stroke-linecap="round"/><circle cx="12" cy="60" r="4" fill="#7c3aed"/><polygon points="192,62 179,51 176,65" fill="#7c3aed"/>`
      ),
  },
  {
    id: 'connector-elbow',
    name: 'موصل زاوية قائمة',
    category: 'lines',
    aspectLocked: true,
    defaultWidthPx: 220,
    accentColor: '#334155',
    fillColor: 'transparent',
    strokeColor: '#334155',
    defaultCtrl: { x: 98, y: 38 },
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polyline points="10,30 32,30 32,10 50,10" fill="none" stroke="#334155" stroke-width="3" stroke-linejoin="round"/><polygon points="56,10 47,5 47,15" fill="#334155"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'connector-elbow',
          category: 'lines',
          defaultWidthPx: 220,
          viewBoxW: 200,
          viewBoxH: 76,
          fillColor: 'transparent',
          strokeColor: '#334155',
          aspectLocked: true,
          defaultCtrl: { x: 98, y: 38 },
        },
        uid,
        `<polyline points="12,60 98,60 98,16 178,16" fill="none" stroke="#334155" stroke-width="3.5" stroke-linejoin="round" stroke-linecap="round"/><polygon points="192,16 174,7 174,25" fill="#334155"/>`
      ),
  },

  // ===================== 3. الهندسة والزوايا =====================
  {
    id: 'angle-right',
    name: 'زاوية قائمة 90°',
    category: 'geometry',
    aspectLocked: true,
    defaultWidthPx: 140,
    accentColor: '#0369a1',
    fillColor: '#e0f2fe',
    strokeColor: '#0369a1',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polyline points="16,6 16,32 52,32" fill="none" stroke="#0369a1" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/><rect x="16" y="21" width="11" height="11" fill="#e0f2fe" stroke="#0369a1" stroke-width="1.8"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'angle-right',
          category: 'geometry',
          defaultWidthPx: 140,
          viewBoxW: 120,
          viewBoxH: 110,
          fillColor: '#e0f2fe',
          strokeColor: '#0369a1',
          aspectLocked: true,
        },
        uid,
        `<rect x="20" y="66" width="22" height="22" fill="#e0f2fe" stroke="#0369a1" stroke-width="2.2"/><polyline points="20,14 20,88 106,88" fill="none" stroke="#0369a1" stroke-width="3.5" stroke-linecap="round" stroke-linejoin="round"/><polygon points="20,8 14,20 26,20" fill="#0369a1"/><polygon points="112,88 100,82 100,94" fill="#0369a1"/>`
      ),
  },
  {
    id: 'angle-acute',
    name: 'زاوية حادة',
    category: 'geometry',
    aspectLocked: true,
    defaultWidthPx: 150,
    accentColor: '#1d4ed8',
    fillColor: '#dbeafe',
    strokeColor: '#1d4ed8',
    defaultCtrl: { deg: 45 },
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M14,32 L50,32 M14,32 L44,10" fill="none" stroke="#1d4ed8" stroke-width="2.5" stroke-linecap="round"/><path d="M28,32 A14,14 0 0 0 25,24" fill="none" stroke="#1d4ed8" stroke-width="1.8"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'angle-acute',
          category: 'geometry',
          defaultWidthPx: 150,
          viewBoxW: 130,
          viewBoxH: 105,
          fillColor: '#dbeafe',
          strokeColor: '#1d4ed8',
          aspectLocked: true,
          defaultCtrl: { deg: 45 },
        },
        uid,
        `<path data-role="sector" d="M22 86 L56 86 A34 34 0 0 0 46 62 Z" fill="#dbeafe" fill-opacity="0.7" stroke="none"/><path data-role="arc" d="M56 86 A34 34 0 0 0 46 62" fill="none" stroke="#1d4ed8" stroke-width="2.2"/><line data-role="base-ray" x1="22" y1="86" x2="116" y2="86" stroke="#1d4ed8" stroke-width="3.2" stroke-linecap="round"/><line data-role="arm-ray" x1="22" y1="86" x2="88" y2="20" stroke="#1d4ed8" stroke-width="3.2" stroke-linecap="round"/><circle cx="22" cy="86" r="3.5" fill="#1d4ed8"/>`
      ),
  },
  {
    id: 'angle-obtuse',
    name: 'زاوية منفرجة',
    category: 'geometry',
    aspectLocked: true,
    defaultWidthPx: 170,
    accentColor: '#7c3aed',
    fillColor: '#ede9fe',
    strokeColor: '#7c3aed',
    defaultCtrl: { deg: 125 },
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M28,32 L56,32 M28,32 L10,10" fill="none" stroke="#7c3aed" stroke-width="2.5" stroke-linecap="round"/><path d="M40,32 A12,12 0 0 0 21,22" fill="none" stroke="#7c3aed" stroke-width="1.8"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'angle-obtuse',
          category: 'geometry',
          defaultWidthPx: 170,
          viewBoxW: 150,
          viewBoxH: 105,
          fillColor: '#ede9fe',
          strokeColor: '#7c3aed',
          aspectLocked: true,
          defaultCtrl: { deg: 125 },
        },
        uid,
        `<path data-role="sector" d="M62 86 L94 86 A32 32 0 0 0 43.6 59.8 Z" fill="#ede9fe" fill-opacity="0.75" stroke="none"/><path data-role="arc" d="M94 86 A32 32 0 0 0 43.6 59.8" fill="none" stroke="#7c3aed" stroke-width="2.2"/><line data-role="base-ray" x1="62" y1="86" x2="140" y2="86" stroke="#7c3aed" stroke-width="3.2" stroke-linecap="round"/><line data-role="arm-ray" x1="62" y1="86" x2="14" y2="17" stroke="#7c3aed" stroke-width="3.2" stroke-linecap="round"/><circle cx="62" cy="86" r="3.5" fill="#7c3aed"/>`
      ),
  },
  {
    id: 'angle-arc',
    name: 'قوس زاوية',
    category: 'geometry',
    aspectLocked: true,
    defaultWidthPx: 145,
    accentColor: '#059669',
    fillColor: '#d1fae5',
    strokeColor: '#059669',
    defaultCtrl: { deg: 65 },
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M16 32 L50 32 A34 34 0 0 0 31 6 Z" fill="#d1fae5" stroke="#059669" stroke-width="2.2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'angle-arc',
          category: 'geometry',
          defaultWidthPx: 145,
          viewBoxW: 130,
          viewBoxH: 110,
          fillColor: '#d1fae5',
          strokeColor: '#059669',
          aspectLocked: true,
          defaultCtrl: { deg: 65 },
        },
        uid,
        `<path data-role="sector" d="M22 92 L106 92 A84 84 0 0 0 57.5 15.9 Z" fill="#d1fae5" fill-opacity="0.6" stroke="#059669" stroke-width="2.5" stroke-linejoin="round"/><path data-role="arc" d="M62 92 A40 40 0 0 0 38.9 55.7" fill="none" stroke="#047857" stroke-width="2.5"/>`
      ),
  },
  {
    id: 'triangle-right',
    name: 'مثلث قائم',
    category: 'geometry',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 150,
    accentColor: '#0284c7',
    fillColor: '#e0f2fe',
    strokeColor: '#0284c7',
    textColor: '#0c4a6e',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="14,6 14,34 52,34" fill="#e0f2fe" stroke="#0284c7" stroke-width="2.4" stroke-linejoin="round"/><rect x="14" y="25" width="9" height="9" fill="none" stroke="#0284c7" stroke-width="1.6"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'triangle-right',
          category: 'geometry',
          defaultWidthPx: 150,
          viewBoxW: 120,
          viewBoxH: 105,
          fillColor: '#e0f2fe',
          strokeColor: '#0284c7',
          textColor: '#0c4a6e',
          aspectLocked: true,
        },
        uid,
        `<polygon points="14,10 14,96 108,96" fill="#e0f2fe" stroke="#0284c7" stroke-width="3" stroke-linejoin="round"/><rect x="14" y="78" width="18" height="18" fill="none" stroke="#0284c7" stroke-width="2"/>`
      ),
  },
  {
    id: 'triangle-equilateral',
    name: 'متساوي الأضلاع',
    category: 'geometry',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 150,
    accentColor: '#0d9488',
    fillColor: '#ccfbf1',
    strokeColor: '#0d9488',
    textColor: '#134e4a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="32,5 52,35 12,35" fill="#ccfbf1" stroke="#0d9488" stroke-width="2.4" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'triangle-equilateral',
          category: 'geometry',
          defaultWidthPx: 150,
          viewBoxW: 120,
          viewBoxH: 104,
          fillColor: '#ccfbf1',
          strokeColor: '#0d9488',
          textColor: '#134e4a',
          aspectLocked: true,
        },
        uid,
        `<polygon points="60,8 110,95 10,95" fill="#ccfbf1" stroke="#0d9488" stroke-width="3" stroke-linejoin="round"/><line x1="31" y1="50" x2="39" y2="54" stroke="#0d9488" stroke-width="2"/><line x1="89" y1="50" x2="81" y2="54" stroke="#0d9488" stroke-width="2"/><line x1="60" y1="90" x2="60" y2="100" stroke="#0d9488" stroke-width="2"/>`
      ),
  },
  {
    id: 'polygon-hexagon',
    name: 'مضلع سداسي',
    category: 'geometry',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 145,
    accentColor: '#4f46e5',
    fillColor: '#eef2ff',
    strokeColor: '#4f46e5',
    textColor: '#312e81',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="22,5 42,5 53,20 42,35 22,35 11,20" fill="#eef2ff" stroke="#4f46e5" stroke-width="2.4" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'polygon-hexagon',
          category: 'geometry',
          defaultWidthPx: 145,
          viewBoxW: 120,
          viewBoxH: 104,
          fillColor: '#eef2ff',
          strokeColor: '#4f46e5',
          textColor: '#312e81',
          aspectLocked: true,
        },
        uid,
        `<polygon points="34,8 86,8 112,52 86,96 34,96 8,52" fill="#eef2ff" stroke="#4f46e5" stroke-width="3" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'coord-axes',
    name: 'محور إحداثيات',
    category: 'geometry',
    aspectLocked: true,
    defaultWidthPx: 170,
    accentColor: '#1e293b',
    fillColor: 'transparent',
    strokeColor: '#1e293b',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="32" y1="4" x2="32" y2="36" stroke="#1e293b" stroke-width="2"/><line x1="10" y1="20" x2="54" y2="20" stroke="#1e293b" stroke-width="2"/><polygon points="32,2 28,8 36,8" fill="#1e293b"/><polygon points="56,20 50,16 50,24" fill="#1e293b"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'coord-axes',
          category: 'geometry',
          defaultWidthPx: 170,
          viewBoxW: 140,
          viewBoxH: 140,
          fillColor: 'transparent',
          strokeColor: '#1e293b',
          aspectLocked: true,
        },
        uid,
        `<line x1="70" y1="10" x2="70" y2="132" stroke="#1e293b" stroke-width="2.5"/><line x1="8" y1="70" x2="130" y2="70" stroke="#1e293b" stroke-width="2.5"/><polygon points="70,4 65,14 75,14" fill="#1e293b"/><polygon points="136,70 126,65 126,75" fill="#1e293b"/><line x1="40" y1="65" x2="40" y2="75" stroke="#1e293b" stroke-width="1.8"/><line x1="100" y1="65" x2="100" y2="75" stroke="#1e293b" stroke-width="1.8"/><line x1="65" y1="40" x2="75" y2="40" stroke="#1e293b" stroke-width="1.8"/><line x1="65" y1="100" x2="75" y2="100" stroke="#1e293b" stroke-width="1.8"/>`
      ),
  },

  // ===================== 4. الرموز الرياضية =====================
  {
    id: 'math-sqrt',
    name: 'جذر √',
    category: 'math',
    aspectLocked: true,
    defaultWidthPx: 90,
    accentColor: '#1e3a8a',
    fillColor: '#eff6ff',
    strokeColor: '#1e3a8a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polyline points="12,22 20,22 28,33 38,8 54,8" fill="none" stroke="#1e3a8a" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'math-sqrt',
          category: 'math',
          defaultWidthPx: 90,
          viewBoxW: 90,
          viewBoxH: 72,
          fillColor: '#eff6ff',
          strokeColor: '#1e3a8a',
          aspectLocked: true,
        },
        uid,
        `<rect x="4" y="4" width="82" height="64" rx="8" fill="#eff6ff" fill-opacity="0.6" stroke="#bfdbfe" stroke-width="1.5"/><polyline points="12,40 22,40 33,60 49,14 78,14" fill="none" stroke="#1e3a8a" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'math-integral',
    name: 'تكامل ∫',
    category: 'math',
    aspectLocked: true,
    defaultWidthPx: 76,
    accentColor: '#1e3a8a',
    fillColor: '#eff6ff',
    strokeColor: '#1e3a8a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M40,8 C33,6 32,14 32,20 C32,26 31,34 24,32" fill="none" stroke="#1e3a8a" stroke-width="3" stroke-linecap="round"/><circle cx="40" cy="8" r="2" fill="#1e3a8a"/><circle cx="24" cy="32" r="2" fill="#1e3a8a"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'math-integral',
          category: 'math',
          defaultWidthPx: 76,
          viewBoxW: 76,
          viewBoxH: 96,
          fillColor: '#eff6ff',
          strokeColor: '#1e3a8a',
          aspectLocked: true,
        },
        uid,
        `<rect x="4" y="4" width="68" height="88" rx="8" fill="#eff6ff" fill-opacity="0.6" stroke="#bfdbfe" stroke-width="1.5"/><path d="M52 16 C42 10 38 22 38 48 C38 74 34 86 24 80" fill="none" stroke="#1e3a8a" stroke-width="4.5" stroke-linecap="round"/><circle cx="52" cy="16" r="3" fill="#1e3a8a"/><circle cx="24" cy="80" r="3" fill="#1e3a8a"/>`
      ),
  },
  {
    id: 'math-sum',
    name: 'مجموع ∑',
    category: 'math',
    aspectLocked: true,
    defaultWidthPx: 82,
    accentColor: '#1e3a8a',
    fillColor: '#eff6ff',
    strokeColor: '#1e3a8a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polyline points="46,8 18,8 34,20 18,32 46,32" fill="none" stroke="#1e3a8a" stroke-width="2.8" stroke-linecap="round" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'math-sum',
          category: 'math',
          defaultWidthPx: 82,
          viewBoxW: 82,
          viewBoxH: 82,
          fillColor: '#eff6ff',
          strokeColor: '#1e3a8a',
          aspectLocked: true,
        },
        uid,
        `<rect x="4" y="4" width="74" height="74" rx="8" fill="#eff6ff" fill-opacity="0.6" stroke="#bfdbfe" stroke-width="1.5"/><polyline points="62,16 20,16 44,41 20,66 62,66" fill="none" stroke="#1e3a8a" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'math-limit',
    name: 'نهاية lim',
    category: 'math',
    aspectLocked: true,
    defaultWidthPx: 96,
    accentColor: '#1e3a8a',
    fillColor: '#eff6ff',
    strokeColor: '#1e3a8a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><text x="32" y="21" text-anchor="middle" font-size="16" font-weight="bold" fill="#1e3a8a" font-family="serif">lim</text><text x="32" y="34" text-anchor="middle" font-size="10" fill="#1e40af" font-family="serif">x→∞</text></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'math-limit',
          category: 'math',
          defaultWidthPx: 96,
          viewBoxW: 96,
          viewBoxH: 76,
          fillColor: '#eff6ff',
          strokeColor: '#1e3a8a',
          aspectLocked: true,
        },
        uid,
        `<rect x="4" y="4" width="88" height="68" rx="8" fill="#eff6ff" fill-opacity="0.6" stroke="#bfdbfe" stroke-width="1.5"/><text x="48" y="38" text-anchor="middle" font-size="28" font-weight="bold" fill="#1e3a8a" font-family="Georgia, 'Times New Roman', serif">lim</text><text x="48" y="59" text-anchor="middle" font-size="15" font-weight="600" fill="#1e40af" font-family="Georgia, 'Times New Roman', serif">x → a</text>`
      ),
  },
  {
    id: 'math-equal',
    name: 'يساوي =',
    category: 'math',
    aspectLocked: true,
    defaultWidthPx: 76,
    accentColor: '#0f172a',
    fillColor: '#f8fafc',
    strokeColor: '#0f172a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="16" y1="15" x2="48" y2="15" stroke="#0f172a" stroke-width="3" stroke-linecap="round"/><line x1="16" y1="25" x2="48" y2="25" stroke="#0f172a" stroke-width="3" stroke-linecap="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'math-equal',
          category: 'math',
          defaultWidthPx: 76,
          viewBoxW: 76,
          viewBoxH: 60,
          fillColor: '#f8fafc',
          strokeColor: '#0f172a',
          aspectLocked: true,
        },
        uid,
        `<rect x="4" y="4" width="68" height="52" rx="8" fill="#f8fafc" fill-opacity="0.6" stroke="#cbd5e1" stroke-width="1.5"/><line x1="18" y1="23" x2="58" y2="23" stroke="#0f172a" stroke-width="4.5" stroke-linecap="round"/><line x1="18" y1="37" x2="58" y2="37" stroke="#0f172a" stroke-width="4.5" stroke-linecap="round"/>`
      ),
  },
  {
    id: 'math-not-equal',
    name: 'لا يساوي ≠',
    category: 'math',
    aspectLocked: true,
    defaultWidthPx: 76,
    accentColor: '#be123c',
    fillColor: '#fff1f2',
    strokeColor: '#be123c',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="16" y1="15" x2="48" y2="15" stroke="#be123c" stroke-width="2.8" stroke-linecap="round"/><line x1="16" y1="25" x2="48" y2="25" stroke="#be123c" stroke-width="2.8" stroke-linecap="round"/><line x1="40" y1="7" x2="24" y2="33" stroke="#be123c" stroke-width="2.8" stroke-linecap="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'math-not-equal',
          category: 'math',
          defaultWidthPx: 76,
          viewBoxW: 76,
          viewBoxH: 64,
          fillColor: '#fff1f2',
          strokeColor: '#be123c',
          aspectLocked: true,
        },
        uid,
        `<rect x="4" y="4" width="68" height="56" rx="8" fill="#fff1f2" fill-opacity="0.6" stroke="#fecdd3" stroke-width="1.5"/><line x1="18" y1="25" x2="58" y2="25" stroke="#be123c" stroke-width="4.2" stroke-linecap="round"/><line x1="18" y1="39" x2="58" y2="39" stroke="#be123c" stroke-width="4.2" stroke-linecap="round"/><line x1="48" y1="12" x2="28" y2="52" stroke="#be123c" stroke-width="4.2" stroke-linecap="round"/>`
      ),
  },
  {
    id: 'math-gt-lt',
    name: 'أكبر / أصغر',
    category: 'math',
    aspectLocked: true,
    defaultWidthPx: 88,
    accentColor: '#0f172a',
    fillColor: '#f8fafc',
    strokeColor: '#0f172a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polyline points="12,11 26,20 12,29" fill="none" stroke="#0f172a" stroke-width="2.8" stroke-linecap="round" stroke-linejoin="round"/><polyline points="52,11 38,20 52,29" fill="none" stroke="#0f172a" stroke-width="2.8" stroke-linecap="round" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'math-gt-lt',
          category: 'math',
          defaultWidthPx: 88,
          viewBoxW: 88,
          viewBoxH: 60,
          fillColor: '#f8fafc',
          strokeColor: '#0f172a',
          aspectLocked: true,
        },
        uid,
        `<rect x="4" y="4" width="80" height="52" rx="8" fill="#f8fafc" fill-opacity="0.6" stroke="#cbd5e1" stroke-width="1.5"/><polyline points="16,15 36,30 16,45" fill="none" stroke="#0f172a" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/><polyline points="72,15 52,30 72,45" fill="none" stroke="#0f172a" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'math-theta',
    name: 'زاوية θ',
    category: 'math',
    aspectLocked: true,
    defaultWidthPx: 76,
    accentColor: '#6d28d9',
    fillColor: '#f5f3ff',
    strokeColor: '#6d28d9',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><ellipse cx="32" cy="20" rx="10" ry="14" fill="none" stroke="#6d28d9" stroke-width="2.6"/><line x1="22" y1="20" x2="42" y2="20" stroke="#6d28d9" stroke-width="2.4"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'math-theta',
          category: 'math',
          defaultWidthPx: 76,
          viewBoxW: 76,
          viewBoxH: 76,
          fillColor: '#f5f3ff',
          strokeColor: '#6d28d9',
          aspectLocked: true,
        },
        uid,
        `<rect x="4" y="4" width="68" height="68" rx="8" fill="#f5f3ff" fill-opacity="0.6" stroke="#ddd6fe" stroke-width="1.5"/><ellipse cx="38" cy="38" rx="16" ry="24" fill="none" stroke="#6d28d9" stroke-width="4"/><line x1="22" y1="38" x2="54" y2="38" stroke="#6d28d9" stroke-width="3.6"/>`
      ),
  },
  {
    id: 'math-perp',
    name: 'عمودي ⊥',
    category: 'math',
    aspectLocked: true,
    defaultWidthPx: 76,
    accentColor: '#0369a1',
    fillColor: '#f0f9ff',
    strokeColor: '#0369a1',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="32" y1="8" x2="32" y2="32" stroke="#0369a1" stroke-width="2.8" stroke-linecap="round"/><line x1="14" y1="32" x2="50" y2="32" stroke="#0369a1" stroke-width="2.8" stroke-linecap="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'math-perp',
          category: 'math',
          defaultWidthPx: 76,
          viewBoxW: 76,
          viewBoxH: 72,
          fillColor: '#f0f9ff',
          strokeColor: '#0369a1',
          aspectLocked: true,
        },
        uid,
        `<rect x="4" y="4" width="68" height="64" rx="8" fill="#f0f9ff" fill-opacity="0.6" stroke="#bae6fd" stroke-width="1.5"/><line x1="38" y1="16" x2="38" y2="56" stroke="#0369a1" stroke-width="4.2" stroke-linecap="round"/><line x1="16" y1="56" x2="60" y2="56" stroke="#0369a1" stroke-width="4.2" stroke-linecap="round"/>`
      ),
  },
  {
    id: 'math-parallel',
    name: 'متوازي ∥',
    category: 'math',
    aspectLocked: true,
    defaultWidthPx: 76,
    accentColor: '#047857',
    fillColor: '#ecfdf5',
    strokeColor: '#047857',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="25" y1="7" x2="25" y2="33" stroke="#047857" stroke-width="2.8" stroke-linecap="round"/><line x1="39" y1="7" x2="39" y2="33" stroke="#047857" stroke-width="2.8" stroke-linecap="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'math-parallel',
          category: 'math',
          defaultWidthPx: 76,
          viewBoxW: 76,
          viewBoxH: 72,
          fillColor: '#ecfdf5',
          strokeColor: '#047857',
          aspectLocked: true,
        },
        uid,
        `<rect x="4" y="4" width="68" height="64" rx="8" fill="#ecfdf5" fill-opacity="0.6" stroke="#a7f3d0" stroke-width="1.5"/><line x1="28" y1="14" x2="28" y2="58" stroke="#047857" stroke-width="4.2" stroke-linecap="round"/><line x1="48" y1="14" x2="48" y2="58" stroke="#047857" stroke-width="4.2" stroke-linecap="round"/>`
      ),
  },
  {
    id: 'math-fraction',
    name: 'نسبة / كسر',
    category: 'math',
    hasEditableText: false,
    aspectLocked: true,
    defaultWidthPx: 86,
    accentColor: '#1e3a8a',
    fillColor: '#eff6ff',
    strokeColor: '#1e3a8a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><text x="32" y="15" text-anchor="middle" font-size="13" font-weight="bold" fill="#1e3a8a" font-family="serif">a</text><line x1="18" y1="20" x2="46" y2="20" stroke="#1e3a8a" stroke-width="2.2"/><text x="32" y="34" text-anchor="middle" font-size="13" font-weight="bold" fill="#1e3a8a" font-family="serif">b</text></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'math-fraction',
          category: 'math',
          defaultWidthPx: 86,
          viewBoxW: 86,
          viewBoxH: 86,
          fillColor: '#eff6ff',
          strokeColor: '#1e3a8a',
          aspectLocked: true,
        },
        uid,
        `<rect x="4" y="4" width="78" height="78" rx="8" fill="#eff6ff" fill-opacity="0.6" stroke="#bfdbfe" stroke-width="1.5"/><text x="43" y="34" text-anchor="middle" font-size="24" font-weight="bold" fill="#1e3a8a" font-family="Georgia, 'Times New Roman', serif">a</text><line x1="20" y1="44" x2="66" y2="44" stroke="#1e3a8a" stroke-width="3.2" stroke-linecap="round"/><text x="43" y="68" text-anchor="middle" font-size="24" font-weight="bold" fill="#1e3a8a" font-family="Georgia, 'Times New Roman', serif">b</text>`
      ),
  },

  // ===================== 5. الإشارات التوضيحية والزخرفة الإسلامية =====================
  {
    id: 'legal-notice-box',
    name: 'تنبيه قانوني',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: false,
    defaultWidthPx: 500,
    accentColor: '#b45309',
    fillColor: '#fffbeb',
    strokeColor: '#d97706',
    textColor: '#78350f',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="7" width="52" height="26" rx="4" fill="#fffbeb" stroke="#d97706" stroke-width="2"/><line x1="15" y1="16" x2="49" y2="16" stroke="#b45309" stroke-width="2"/><line x1="21" y1="24" x2="49" y2="24" stroke="#d97706" stroke-width="2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="legal-notice-box" data-shape-id="legal-notice-box" data-shape-category="decorative" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-aspect-locked="false" data-shape-fill="#fffbeb" data-shape-stroke="#d97706" data-shape-stroke-width="1.5" data-shape-stroke-style="solid" data-shape-text-color="#78350f" contenteditable="false" dir="rtl" style="display:block;width:500px;max-width:100%;margin:12px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;background-color:#fffbeb;border:1.5px solid #d97706;border-right:5px solid #b45309;border-radius:6px;padding:12px 16px;box-sizing:border-box;overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;min-height:42px;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;letter-spacing:0px;text-align:right;color:#78350f;line-height:1.65;"><strong>تنبيه هام:</strong> أدخل النص التنظيمي أو الملاحظة القانونية هنا...</div>
  </div>
</div>`,
  },
  {
    id: 'bookmark-ribbon',
    name: 'إشارة مرجعية',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 260,
    accentColor: '#be123c',
    fillColor: '#fff1f2',
    strokeColor: '#be123c',
    textColor: '#881337',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M12,10 H54 L46,20 L54,30 H12 Z" fill="#fff1f2" stroke="#be123c" stroke-width="2" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'bookmark-ribbon',
          category: 'decorative',
          defaultWidthPx: 260,
          viewBoxW: 260,
          viewBoxH: 64,
          fillColor: '#fff1f2',
          strokeColor: '#be123c',
          textColor: '#881337',
          aspectLocked: true,
          defaultText: 'إشارة مرجعية هامة',
          textInset: '14% 18% 14% 12%',
        },
        uid,
        `<path d="M10 8 H248 L228 32 L248 56 H10 Z" fill="#fff1f2" stroke="#be123c" stroke-width="2.5" stroke-linejoin="round"/><line x1="18" y1="14" x2="18" y2="50" stroke="#e11d48" stroke-width="3" stroke-linecap="round"/>`
      ),
  },
  {
    id: 'official-seal',
    name: 'ختم / شارة',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 148,
    accentColor: '#047857',
    fillColor: '#ecfdf5',
    strokeColor: '#047857',
    textColor: '#065f46',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><circle cx="32" cy="20" r="14" fill="#ecfdf5" stroke="#047857" stroke-width="2" stroke-dasharray="3 1.5"/><circle cx="32" cy="20" r="10" fill="none" stroke="#047857" stroke-width="1.5"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'official-seal',
          category: 'decorative',
          defaultWidthPx: 148,
          viewBoxW: 148,
          viewBoxH: 148,
          fillColor: '#ecfdf5',
          strokeColor: '#047857',
          textColor: '#065f46',
          aspectLocked: true,
          defaultText: 'معتمد رسمياً',
          textInset: '22% 18%',
          textFontSize: '0.9em',
        },
        uid,
        `<circle cx="74" cy="74" r="66" fill="#ecfdf5" stroke="#047857" stroke-width="2.6" stroke-dasharray="6 3"/><circle cx="74" cy="74" r="56" fill="none" stroke="#047857" stroke-width="2"/><circle cx="74" cy="74" r="46" fill="#ffffff" fill-opacity="0.7" stroke="#10b981" stroke-width="1.2"/>`
      ),
  },
  {
    id: 'legal-brackets',
    name: 'أقواس قانونية',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 440,
    accentColor: '#1e3a8a',
    fillColor: '#f8fafc',
    strokeColor: '#1e3a8a',
    textColor: '#0f172a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M18,7 C12,7 12,17 8,20 C12,23 12,33 18,33" fill="none" stroke="#1e3a8a" stroke-width="2.4" stroke-linecap="round"/><path d="M46,7 C52,7 52,17 56,20 C52,23 52,33 46,33" fill="none" stroke="#1e3a8a" stroke-width="2.4" stroke-linecap="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'legal-brackets',
          category: 'decorative',
          defaultWidthPx: 440,
          viewBoxW: 440,
          viewBoxH: 88,
          fillColor: '#f8fafc',
          strokeColor: '#1e3a8a',
          textColor: '#0f172a',
          aspectLocked: true,
          defaultText: 'نص المادة أو البند القانوني المحصور بين الأقواس',
          textInset: '12% 11%',
        },
        uid,
        `<rect x="26" y="8" width="388" height="72" rx="10" fill="#f8fafc" stroke="none"/><path d="M34 10 C18 10 20 38 10 44 C20 50 18 78 34 78" fill="none" stroke="#1e3a8a" stroke-width="3.2" stroke-linecap="round"/><path d="M406 10 C422 10 420 38 430 44 C420 50 422 78 406 78" fill="none" stroke="#1e3a8a" stroke-width="3.2" stroke-linecap="round"/>`
      ),
  },
  {
    id: 'decorative-divider',
    name: 'فاصل زخرفي',
    category: 'decorative',
    aspectLocked: true,
    defaultWidthPx: 460,
    accentColor: '#b45309',
    fillColor: '#fef3c7',
    strokeColor: '#b45309',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="6" y1="20" x2="24" y2="20" stroke="#b45309" stroke-width="2"/><polygon points="32,14 38,20 32,26 26,20" fill="#fef3c7" stroke="#b45309" stroke-width="1.8"/><line x1="40" y1="20" x2="58" y2="20" stroke="#b45309" stroke-width="2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'decorative-divider',
          category: 'decorative',
          defaultWidthPx: 460,
          viewBoxW: 460,
          viewBoxH: 34,
          fillColor: '#fef3c7',
          strokeColor: '#b45309',
          aspectLocked: true,
        },
        uid,
        `<line x1="12" y1="17" x2="196" y2="17" stroke="#b45309" stroke-width="2.2" stroke-linecap="round"/><line x1="48" y1="11" x2="188" y2="11" stroke="#d97706" stroke-width="1"/><polygon points="230,5 246,17 230,29 214,17" fill="#fef3c7" stroke="#b45309" stroke-width="2.2" stroke-linejoin="round"/><circle cx="230" cy="17" r="4" fill="#b45309"/><line x1="264" y1="17" x2="448" y2="17" stroke="#b45309" stroke-width="2.2" stroke-linecap="round"/><line x1="272" y1="11" x2="412" y2="11" stroke="#d97706" stroke-width="1"/>`
      ),
  },
  {
    id: 'islamic-mihrab-arch',
    name: 'قوس محرابي إسلامي',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 280,
    accentColor: '#0f766e',
    fillColor: '#f0fdfa',
    strokeColor: '#0f766e',
    textColor: '#134e4a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M16,35 V18 Q16,8 32,4 Q48,8 48,18 V35 Z" fill="#f0fdfa" stroke="#0f766e" stroke-width="2.2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'islamic-mihrab-arch',
          category: 'decorative',
          defaultWidthPx: 280,
          viewBoxW: 260,
          viewBoxH: 200,
          fillColor: '#f0fdfa',
          strokeColor: '#0f766e',
          textColor: '#134e4a',
          aspectLocked: true,
          defaultText: 'بسم الله الرحمن الرحيم',
          textInset: '32% 16% 14% 16%',
        },
        uid,
        `<path d="M22 188 V86 C22 46 66 22 130 12 C194 22 238 46 238 86 V188 Z" fill="#f0fdfa" stroke="#0f766e" stroke-width="3" stroke-linejoin="round"/><path d="M32 178 V90 C32 56 72 34 130 24 C188 34 228 56 228 90 V178 Z" fill="none" stroke="#b45309" stroke-width="1.6" stroke-linejoin="round"/>`
      ),
  },
  {
    id: 'islamic-quranic-frame',
    name: 'إطار قرآني / قضائي',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 480,
    accentColor: '#92400e',
    fillColor: '#fffdf7',
    strokeColor: '#b45309',
    textColor: '#451a03',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="5" width="52" height="30" rx="2" fill="#fffdf7" stroke="#b45309" stroke-width="2"/><polygon points="32,2 36,6 32,10 28,6" fill="#fef3c7" stroke="#92400e" stroke-width="1.2"/><polygon points="32,30 36,34 32,38 28,34" fill="#fef3c7" stroke="#92400e" stroke-width="1.2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'islamic-quranic-frame',
          category: 'decorative',
          defaultWidthPx: 480,
          viewBoxW: 480,
          viewBoxH: 132,
          fillColor: '#fffdf7',
          strokeColor: '#b45309',
          textColor: '#451a03',
          aspectLocked: true,
          defaultText: 'بسم الله الرحمن الرحيم — إطار قرآني وقضائي مزخرف',
          textInset: '20% 9%',
        },
        uid,
        `<rect x="12" y="14" width="456" height="104" rx="8" fill="#fffdf7" stroke="#b45309" stroke-width="3"/><rect x="20" y="22" width="440" height="88" rx="4" fill="none" stroke="#d97706" stroke-width="1.4"/><polygon points="240,4 252,14 240,24 228,14" fill="#fef3c7" stroke="#92400e" stroke-width="1.8"/><polygon points="240,108 252,118 240,128 228,118" fill="#fef3c7" stroke="#92400e" stroke-width="1.8"/><circle cx="20" cy="22" r="5" fill="#fef3c7" stroke="#92400e" stroke-width="1.5"/><circle cx="460" cy="22" r="5" fill="#fef3c7" stroke="#92400e" stroke-width="1.5"/><circle cx="20" cy="110" r="5" fill="#fef3c7" stroke="#92400e" stroke-width="1.5"/><circle cx="460" cy="110" r="5" fill="#fef3c7" stroke="#92400e" stroke-width="1.5"/>`
      ),
  },
  {
    id: 'islamic-star-8',
    name: 'نجمة ثمانية إسلامية',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 140,
    accentColor: '#b45309',
    fillColor: '#fef3c7',
    strokeColor: '#b45309',
    textColor: '#78350f',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><g transform="translate(32,20)"><rect x="-11" y="-11" width="22" height="22" fill="#fef3c7" stroke="#b45309" stroke-width="1.8"/><rect x="-11" y="-11" width="22" height="22" transform="rotate(45)" fill="#fef3c7" stroke="#b45309" stroke-width="1.8"/></g></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'islamic-star-8',
          category: 'decorative',
          defaultWidthPx: 140,
          viewBoxW: 120,
          viewBoxH: 120,
          fillColor: '#fef3c7',
          strokeColor: '#b45309',
          textColor: '#78350f',
          aspectLocked: true,
        },
        uid,
        `<g transform="translate(60,60)"><rect x="-36" y="-36" width="72" height="72" fill="#fef3c7" stroke="#b45309" stroke-width="3"/><rect x="-36" y="-36" width="72" height="72" transform="rotate(45)" fill="#fef3c7" fill-opacity="0.88" stroke="#b45309" stroke-width="3"/><circle cx="0" cy="0" r="14" fill="#fffbeb" stroke="#d97706" stroke-width="2.5"/></g>`
      ),
  },
  {
    id: 'islamic-octagram-interlace',
    name: 'مثمن إسلامي متداخل',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 150,
    accentColor: '#047857',
    fillColor: '#ecfdf5',
    strokeColor: '#047857',
    textColor: '#064e3b',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><g transform="translate(32,20)"><polygon points="0,-15 4,-4 15,0 4,4 0,15 -4,4 -15,0 -4,-4" fill="#ecfdf5" stroke="#047857" stroke-width="1.6"/><rect x="-9" y="-9" width="18" height="18" transform="rotate(45)" fill="none" stroke="#b45309" stroke-width="1.4"/></g></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'islamic-octagram-interlace',
          category: 'decorative',
          defaultWidthPx: 150,
          viewBoxW: 140,
          viewBoxH: 140,
          fillColor: '#ecfdf5',
          strokeColor: '#047857',
          textColor: '#064e3b',
          aspectLocked: true,
        },
        uid,
        `<g transform="translate(70,70)"><polygon points="0,-58 17,-17 58,0 17,17 0,58 -17,17 -58,0 -17,-17" fill="#ecfdf5" stroke="#047857" stroke-width="2.6" stroke-linejoin="round"/><rect x="-34" y="-34" width="68" height="68" transform="rotate(45)" fill="#fffbeb" fill-opacity="0.55" stroke="#b45309" stroke-width="2.2"/><circle cx="0" cy="0" r="20" fill="#ffffff" stroke="#047857" stroke-width="2"/></g>`
      ),
  },
  {
    id: 'islamic-crescent-divider',
    name: 'فاصل هلالي إسلامي',
    category: 'decorative',
    aspectLocked: true,
    defaultWidthPx: 460,
    accentColor: '#0f766e',
    fillColor: '#ccfbf1',
    strokeColor: '#0f766e',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="6" y1="20" x2="22" y2="20" stroke="#0f766e" stroke-width="2"/><path d="M35,12 A9,9 0 1 0 35,28 A7,7 0 1 1 35,12 Z" fill="#0f766e"/><line x1="42" y1="20" x2="58" y2="20" stroke="#0f766e" stroke-width="2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'islamic-crescent-divider',
          category: 'decorative',
          defaultWidthPx: 460,
          viewBoxW: 460,
          viewBoxH: 44,
          fillColor: '#ccfbf1',
          strokeColor: '#0f766e',
          aspectLocked: true,
        },
        uid,
        `<line x1="12" y1="22" x2="192" y2="22" stroke="#0f766e" stroke-width="2.2" stroke-linecap="round"/><path d="M236 8 A15 15 0 1 0 236 36 A11.5 11.5 0 1 1 236 8 Z" fill="#0f766e" stroke="#0f766e" stroke-width="1.2"/><polygon points="242,17 244,21 248,22 244,23 242,27 240,23 236,22 240,21" fill="#b45309"/><line x1="268" y1="22" x2="448" y2="22" stroke="#0f766e" stroke-width="2.2" stroke-linecap="round"/>`
      ),
  },
  {
    id: 'ornate-double-frame',
    name: 'إطار مزدوج أنيق',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: false,
    defaultWidthPx: 480,
    accentColor: '#0f766e',
    fillColor: '#f8fafc',
    strokeColor: '#0f766e',
    textColor: '#0f172a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="5" y="5" width="54" height="30" rx="3" fill="#f8fafc" stroke="#0f766e" stroke-width="2"/><rect x="9" y="9" width="46" height="22" rx="1" fill="none" stroke="#b45309" stroke-width="1.2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="ornate-double-frame" data-shape-id="ornate-double-frame" data-shape-category="decorative" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-aspect-locked="false" data-shape-fill="#f8fafc" data-shape-stroke="#0f766e" data-shape-stroke-width="2.5" data-shape-stroke-style="double" data-shape-text-color="#0f172a" contenteditable="false" dir="rtl" style="display:block;width:480px;max-width:100%;margin:12px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;border:2.5px solid #0f766e;padding:4px;background-color:#f8fafc;border-radius:6px;box-sizing:border-box;overflow:hidden;">
    <div style="border:1.5px solid #b45309;padding:12px 16px;border-radius:3px;box-sizing:border-box;">
      <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;min-height:40px;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;letter-spacing:0px;text-align:center;color:#0f172a;font-weight:600;line-height:1.7;">إطار مزدوج أنيق للنصوص والعناوين الرسمية</div>
    </div>
  </div>
</div>`,
  },
  {
    id: 'islamic-corner-frame',
    name: 'إطار زخرفي إسلامي',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: false,
    defaultWidthPx: 500,
    accentColor: '#b45309',
    fillColor: '#fffdf7',
    strokeColor: '#b45309',
    textColor: '#451a03',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="5" width="52" height="30" fill="#fffdf7" stroke="#b45309" stroke-width="2"/><path d="M6 12 H13 V5 M51 5 V12 H58 M6 28 H13 V35 M51 35 V28 H58" fill="none" stroke="#92400e" stroke-width="2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="islamic-corner-frame" data-shape-id="islamic-corner-frame" data-shape-category="decorative" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-aspect-locked="false" data-shape-fill="#fffdf7" data-shape-stroke="#b45309" data-shape-stroke-width="2" data-shape-stroke-style="double" data-shape-text-color="#451a03" contenteditable="false" dir="rtl" style="display:block;width:500px;max-width:100%;margin:12px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;background-color:#fffdf7;border:2px solid #b45309;padding:14px 20px;position:relative;box-sizing:border-box;box-shadow:inset 0 0 0 4px #fffdf7, inset 0 0 0 5.5px #d97706;overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;min-height:44px;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;letter-spacing:0px;text-align:center;color:#451a03;font-weight:700;line-height:1.7;">بسم الله الرحمن الرحيم — نص الإطار الزخرفي</div>
  </div>
</div>`,
  },
  {
    id: 'ribbon-banner',
    name: 'شريط عنوان زخرفي',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 420,
    accentColor: '#1d4ed8',
    fillColor: '#dbeafe',
    strokeColor: '#1d4ed8',
    textColor: '#1e3a8a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M4 12 L14 12 L14 8 L50 8 L50 12 L60 12 L55 20 L60 28 L50 28 L50 32 L14 32 L14 28 L4 28 L9 20 Z" fill="#dbeafe" stroke="#1d4ed8" stroke-width="2" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'ribbon-banner',
          category: 'decorative',
          defaultWidthPx: 420,
          viewBoxW: 420,
          viewBoxH: 76,
          fillColor: '#dbeafe',
          strokeColor: '#1d4ed8',
          textColor: '#1e3a8a',
          aspectLocked: true,
          defaultText: 'شريط العنوان الرئيسي',
          textInset: '16% 18%',
          textFontSize: '1.05em',
        },
        uid,
        `<path d="M8 22 H58 V12 H362 V22 H412 L396 38 L412 54 H362 V64 H58 V54 H8 L24 38 Z" fill="#dbeafe" stroke="#1d4ed8" stroke-width="2.6" stroke-linejoin="round"/><line x1="58" y1="22" x2="58" y2="54" stroke="#1d4ed8" stroke-width="2"/><line x1="362" y1="22" x2="362" y2="54" stroke="#1d4ed8" stroke-width="2"/>`
      ),
  },
  {
    id: 'shield',
    name: 'درع حماية',
    category: 'decorative',
    hasEditableText: true,
    aspectLocked: true,
    defaultWidthPx: 130,
    accentColor: '#16a34a',
    fillColor: '#dcfce7',
    strokeColor: '#16a34a',
    textColor: '#14532d',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M32 4 L48 11 V21 C48 30 32 36 32 36 C32 36 16 30 16 21 V11 Z" fill="#dcfce7" stroke="#16a34a" stroke-width="2.2" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        {
          id: 'shield',
          category: 'decorative',
          defaultWidthPx: 130,
          viewBoxW: 100,
          viewBoxH: 112,
          fillColor: '#dcfce7',
          strokeColor: '#16a34a',
          textColor: '#14532d',
          aspectLocked: true,
        },
        uid,
        `<path d="M50 6 L90 24 L90 58 C90 85 50 106 50 106 C50 106 10 85 10 58 L10 24 Z" fill="#dcfce7" stroke="#16a34a" stroke-width="3" stroke-linejoin="round"/>`
      ),
  },
];

export function getShapeCatalogItem(shapeId: string): ShapeCatalogItem | undefined {
  return SHAPE_CATALOG.find((item) => item.id === shapeId);
}
