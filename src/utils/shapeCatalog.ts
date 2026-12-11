export type ShapeCategoryTab = 'all' | 'basic' | 'lines' | 'decorative';

export interface ShapeCatalogItem {
  id: string;
  name: string;
  category: Exclude<ShapeCategoryTab, 'all'>;
  hasEditableText?: boolean;
  defaultWidthPx: number;
  defaultHeightPx?: number;
  accentColor: string;
  fillColor: string;
  strokeColor: string;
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
  { id: 'basic', label: 'أشكال أساسية' },
  { id: 'lines', label: 'خطوط وأسهم' },
  { id: 'decorative', label: 'زخرفة' },
];

export const SHAPE_SECTION_TITLES: Record<Exclude<ShapeCategoryTab, 'all'>, string> = {
  basic: 'الأشكال الأساسية ومربعات النص',
  lines: 'الخطوط والأسهم والموصلات',
  decorative: 'أشكال زخرفية وإطارات وشرائط إسلامية',
};

function wrapSvgShape(
  item: {
    id: string;
    category: Exclude<ShapeCategoryTab, 'all'>;
    defaultWidthPx: number;
    defaultHeightPx?: number;
    fillColor: string;
    strokeColor: string;
  },
  uid: string,
  svgMarkup: string
): string {
  const widthStyle = `${item.defaultWidthPx}px`;
  return `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="${item.id}" data-shape-id="${item.id}" data-shape-category="${item.category}" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="${item.fillColor}" data-shape-stroke="${item.strokeColor}" contenteditable="false" dir="rtl" style="display:block;width:${widthStyle};max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;user-select:none;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;max-width:100%;display:block;position:relative;box-sizing:border-box;">${svgMarkup}</div>
</div>`;
}

export const SHAPE_CATALOG: ShapeCatalogItem[] = [
  // ===================== 1. الأشكال الأساسية ومربعات النص =====================
  {
    id: 'rect',
    name: 'مستطيل',
    category: 'basic',
    hasEditableText: true,
    defaultWidthPx: 220,
    defaultHeightPx: 110,
    accentColor: '#2563eb',
    fillColor: '#eff6ff',
    strokeColor: '#2563eb',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="6" width="52" height="28" rx="2" fill="#eff6ff" stroke="#2563eb" stroke-width="2.5"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="rect" data-shape-id="rect" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#eff6ff" data-shape-stroke="#2563eb" contenteditable="false" dir="rtl" style="display:block;width:220px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;height:110px;background-color:#eff6ff;border:2px solid #2563eb;border-radius:3px;padding:8px 12px;display:flex;align-items:center;justify-content:center;position:relative;box-sizing:border-box;overflow:hidden;"></div>
</div>`,
  },
  {
    id: 'rounded-rect',
    name: 'مستطيل مستدير',
    category: 'basic',
    hasEditableText: true,
    defaultWidthPx: 220,
    defaultHeightPx: 110,
    accentColor: '#16a34a',
    fillColor: '#f0fdf4',
    strokeColor: '#16a34a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="6" width="52" height="28" rx="9" fill="#f0fdf4" stroke="#16a34a" stroke-width="2.5"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="rounded-rect" data-shape-id="rounded-rect" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#f0fdf4" data-shape-stroke="#16a34a" contenteditable="false" dir="rtl" style="display:block;width:220px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;height:110px;background-color:#f0fdf4;border:2px solid #16a34a;border-radius:16px;padding:8px 12px;display:flex;align-items:center;justify-content:center;position:relative;box-sizing:border-box;overflow:hidden;"></div>
</div>`,
  },
  {
    id: 'circle',
    name: 'دائرة / بيضاوي',
    category: 'basic',
    hasEditableText: true,
    defaultWidthPx: 140,
    defaultHeightPx: 140,
    accentColor: '#0284c7',
    fillColor: '#e0f2fe',
    strokeColor: '#0284c7',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><ellipse cx="32" cy="20" rx="22" ry="15" fill="#e0f2fe" stroke="#0284c7" stroke-width="2.5"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="circle" data-shape-id="circle" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#e0f2fe" data-shape-stroke="#0284c7" contenteditable="false" dir="rtl" style="display:block;width:140px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;height:140px;background-color:#e0f2fe;border:2px solid #0284c7;border-radius:9999px;padding:12px 14px;display:flex;align-items:center;justify-content:center;position:relative;box-sizing:border-box;overflow:hidden;"></div>
</div>`,
  },
  {
    id: 'triangle',
    name: 'مثلث',
    category: 'basic',
    defaultWidthPx: 150,
    defaultHeightPx: 130,
    accentColor: '#dc2626',
    fillColor: '#fef2f2',
    strokeColor: '#dc2626',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="32,4 56,35 8,35" fill="#fef2f2" stroke="#dc2626" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'triangle', category: 'basic', defaultWidthPx: 150, fillColor: '#fef2f2', strokeColor: '#dc2626' },
        uid,
        `<svg viewBox="0 0 120 105" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><polygon points="60,6 114,98 6,98" fill="#fef2f2" stroke="#dc2626" stroke-width="3" stroke-linejoin="round"/></svg>`
      ),
  },
  {
    id: 'diamond',
    name: 'معين',
    category: 'basic',
    defaultWidthPx: 150,
    defaultHeightPx: 120,
    accentColor: '#7c3aed',
    fillColor: '#f5f3ff',
    strokeColor: '#7c3aed',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="32,4 56,20 32,36 8,20" fill="#f5f3ff" stroke="#7c3aed" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'diamond', category: 'basic', defaultWidthPx: 150, fillColor: '#f5f3ff', strokeColor: '#7c3aed' },
        uid,
        `<svg viewBox="0 0 120 96" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><polygon points="60,6 114,48 60,90 6,48" fill="#f5f3ff" stroke="#7c3aed" stroke-width="3" stroke-linejoin="round"/></svg>`
      ),
  },
  {
    id: 'pentagon',
    name: 'خماسي',
    category: 'basic',
    defaultWidthPx: 150,
    defaultHeightPx: 140,
    accentColor: '#0891b2',
    fillColor: '#ecfeff',
    strokeColor: '#0891b2',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="32,4 54,17 45,36 19,36 10,17" fill="#ecfeff" stroke="#0891b2" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'pentagon', category: 'basic', defaultWidthPx: 150, fillColor: '#ecfeff', strokeColor: '#0891b2' },
        uid,
        `<svg viewBox="0 0 120 112" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><polygon points="60,6 112,42 92,104 28,104 8,42" fill="#ecfeff" stroke="#0891b2" stroke-width="3" stroke-linejoin="round"/></svg>`
      ),
  },
  {
    id: 'octagon',
    name: 'ثماني',
    category: 'basic',
    defaultWidthPx: 150,
    defaultHeightPx: 140,
    accentColor: '#d97706',
    fillColor: '#fffbeb',
    strokeColor: '#d97706',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="22,5 42,5 54,14 54,26 42,35 22,35 10,26 10,14" fill="#fffbeb" stroke="#d97706" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'octagon', category: 'basic', defaultWidthPx: 150, fillColor: '#fffbeb', strokeColor: '#d97706' },
        uid,
        `<svg viewBox="0 0 120 112" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><polygon points="38,6 82,6 114,36 114,76 82,106 38,106 6,76 6,36" fill="#fffbeb" stroke="#d97706" stroke-width="3" stroke-linejoin="round"/></svg>`
      ),
  },
  {
    id: 'parallelogram',
    name: 'متوازي أضلاع',
    category: 'basic',
    defaultWidthPx: 210,
    defaultHeightPx: 100,
    accentColor: '#0284c7',
    fillColor: '#eff6ff',
    strokeColor: '#0284c7',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="16,7 56,7 48,33 8,33" fill="#eff6ff" stroke="#0284c7" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'parallelogram', category: 'basic', defaultWidthPx: 210, fillColor: '#eff6ff', strokeColor: '#0284c7' },
        uid,
        `<svg viewBox="0 0 180 90" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><polygon points="36,6 174,6 144,84 6,84" fill="#eff6ff" stroke="#0284c7" stroke-width="3" stroke-linejoin="round"/></svg>`
      ),
  },
  {
    id: 'trapezoid',
    name: 'شبه منحرف',
    category: 'basic',
    defaultWidthPx: 210,
    defaultHeightPx: 100,
    accentColor: '#db2777',
    fillColor: '#fdf2f8',
    strokeColor: '#db2777',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="18,7 46,7 56,33 8,33" fill="#fdf2f8" stroke="#db2777" stroke-width="2.5" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'trapezoid', category: 'basic', defaultWidthPx: 210, fillColor: '#fdf2f8', strokeColor: '#db2777' },
        uid,
        `<svg viewBox="0 0 180 90" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><polygon points="38,6 142,6 174,84 6,84" fill="#fdf2f8" stroke="#db2777" stroke-width="3" stroke-linejoin="round"/></svg>`
      ),
  },
  {
    id: 'textbox',
    name: 'مربع نص حر',
    category: 'basic',
    hasEditableText: true,
    defaultWidthPx: 340,
    defaultHeightPx: 88,
    accentColor: '#334155',
    fillColor: '#ffffff',
    strokeColor: '#475569',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="6" width="52" height="28" rx="3" fill="#ffffff" stroke="#475569" stroke-width="2" stroke-dasharray="4 2"/><line x1="14" y1="15" x2="50" y2="15" stroke="#64748b" stroke-width="2"/><line x1="20" y1="23" x2="50" y2="23" stroke="#94a3b8" stroke-width="2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="textbox" data-shape-id="textbox" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#ffffff" data-shape-stroke="#475569" contenteditable="false" dir="rtl" style="display:block;width:340px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;min-height:80px;background-color:#ffffff;border:1.5px solid #475569;border-radius:6px;padding:12px 16px;box-sizing:border-box;box-shadow:0 2px 6px rgba(15,23,42,0.06);overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;min-height:52px;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;text-align:right;color:#0f172a;font-size:inherit;line-height:1.6;">اكتب النص المطلوب داخل هذا المربع...</div>
  </div>
</div>`,
  },
  {
    id: 'callout',
    name: 'فقاعة شرح',
    category: 'basic',
    hasEditableText: true,
    defaultWidthPx: 320,
    accentColor: '#4338ca',
    fillColor: '#eef2ff',
    strokeColor: '#4338ca',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M10 6 H54 A4 4 0 0 1 58 10 V24 A4 4 0 0 1 54 28 H36 L26 36 L26 28 H10 A4 4 0 0 1 6 24 V10 A4 4 0 0 1 10 6 Z" fill="#eef2ff" stroke="#4338ca" stroke-width="2.2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="callout" data-shape-id="callout" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#eef2ff" data-shape-stroke="#4338ca" contenteditable="false" dir="rtl" style="display:block;width:320px;max-width:100%;margin:10px auto 18px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;background-color:#eef2ff;border:2px solid #4338ca;border-radius:12px;padding:12px 16px;box-sizing:border-box;overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;min-height:36px;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;text-align:right;color:#1e1b4b;font-weight:500;line-height:1.6;">ملاحظة أو تعليق توضيحي...</div>
  </div>
</div>`,
  },

  // ===================== 2. الخطوط والأسهم والموصلات =====================
  {
    id: 'line-solid',
    name: 'خط مستقيم',
    category: 'lines',
    defaultWidthPx: 520,
    accentColor: '#1e293b',
    fillColor: 'transparent',
    strokeColor: '#1e293b',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="6" y1="20" x2="58" y2="20" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'line-solid', category: 'lines', defaultWidthPx: 520, fillColor: 'transparent', strokeColor: '#1e293b' },
        uid,
        `<svg viewBox="0 0 400 18" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><line x1="4" y1="9" x2="396" y2="9" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/></svg>`
      ),
  },
  {
    id: 'arrow-left',
    name: 'سهم لليسار',
    category: 'lines',
    defaultWidthPx: 260,
    accentColor: '#2563eb',
    fillColor: 'transparent',
    strokeColor: '#2563eb',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="56" y1="20" x2="14" y2="20" stroke="#2563eb" stroke-width="3" stroke-linecap="round"/><polygon points="8,20 20,13 20,27" fill="#2563eb"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'arrow-left', category: 'lines', defaultWidthPx: 260, fillColor: 'transparent', strokeColor: '#2563eb' },
        uid,
        `<svg viewBox="0 0 240 36" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><line x1="230" y1="18" x2="24" y2="18" stroke="#2563eb" stroke-width="4" stroke-linecap="round"/><polygon points="8,18 28,8 28,28" fill="#2563eb"/></svg>`
      ),
  },
  {
    id: 'arrow-right',
    name: 'سهم لليمين',
    category: 'lines',
    defaultWidthPx: 260,
    accentColor: '#2563eb',
    fillColor: 'transparent',
    strokeColor: '#2563eb',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="8" y1="20" x2="50" y2="20" stroke="#2563eb" stroke-width="3" stroke-linecap="round"/><polygon points="56,20 44,13 44,27" fill="#2563eb"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'arrow-right', category: 'lines', defaultWidthPx: 260, fillColor: 'transparent', strokeColor: '#2563eb' },
        uid,
        `<svg viewBox="0 0 240 36" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><line x1="10" y1="18" x2="216" y2="18" stroke="#2563eb" stroke-width="4" stroke-linecap="round"/><polygon points="232,18 212,8 212,28" fill="#2563eb"/></svg>`
      ),
  },
  {
    id: 'arrow-double',
    name: 'سهم مزدوج',
    category: 'lines',
    defaultWidthPx: 280,
    accentColor: '#0284c7',
    fillColor: 'transparent',
    strokeColor: '#0284c7',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="14" y1="20" x2="50" y2="20" stroke="#0284c7" stroke-width="3"/><polygon points="7,20 18,13 18,27" fill="#0284c7"/><polygon points="57,20 46,13 46,27" fill="#0284c7"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'arrow-double', category: 'lines', defaultWidthPx: 280, fillColor: 'transparent', strokeColor: '#0284c7' },
        uid,
        `<svg viewBox="0 0 260 36" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><line x1="26" y1="18" x2="234" y2="18" stroke="#0284c7" stroke-width="4"/><polygon points="8,18 28,8 28,28" fill="#0284c7"/><polygon points="252,18 232,8 232,28" fill="#0284c7"/></svg>`
      ),
  },
  {
    id: 'connector-elbow',
    name: 'موصل منكسر',
    category: 'lines',
    defaultWidthPx: 220,
    accentColor: '#334155',
    fillColor: 'transparent',
    strokeColor: '#334155',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polyline points="10,30 32,30 32,10 50,10" fill="none" stroke="#334155" stroke-width="3" stroke-linejoin="round"/><polygon points="56,10 47,5 47,15" fill="#334155"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'connector-elbow', category: 'lines', defaultWidthPx: 220, fillColor: 'transparent', strokeColor: '#334155' },
        uid,
        `<svg viewBox="0 0 200 72" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><polyline points="12,58 98,58 98,14 178,14" fill="none" stroke="#334155" stroke-width="4" stroke-linejoin="round" stroke-linecap="round"/><polygon points="192,14 174,5 174,23" fill="#334155"/></svg>`
      ),
  },
  {
    id: 'connector-curved',
    name: 'موصل منحني',
    category: 'lines',
    defaultWidthPx: 220,
    accentColor: '#7c3aed',
    fillColor: 'transparent',
    strokeColor: '#7c3aed',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M10 30 Q32 4 54 30" fill="none" stroke="#7c3aed" stroke-width="3" stroke-linecap="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'connector-curved', category: 'lines', defaultWidthPx: 220, fillColor: 'transparent', strokeColor: '#7c3aed' },
        uid,
        `<svg viewBox="0 0 200 68" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><path d="M12 56 Q100 4 188 56" fill="none" stroke="#7c3aed" stroke-width="4" stroke-linecap="round"/></svg>`
      ),
  },
  {
    id: 'line-dashed',
    name: 'خط متقطع',
    category: 'lines',
    defaultWidthPx: 520,
    accentColor: '#475569',
    fillColor: 'transparent',
    strokeColor: '#475569',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><line x1="6" y1="20" x2="58" y2="20" stroke="#475569" stroke-width="3" stroke-dasharray="6 4" stroke-linecap="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'line-dashed', category: 'lines', defaultWidthPx: 520, fillColor: 'transparent', strokeColor: '#475569' },
        uid,
        `<svg viewBox="0 0 400 18" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><line x1="4" y1="9" x2="396" y2="9" stroke="#475569" stroke-width="3" stroke-dasharray="12 8" stroke-linecap="round"/></svg>`
      ),
  },

  // ===================== 3. أشكال زخرفية وإطارات وشرائط إسلامية =====================
  {
    id: 'ornate-double-frame',
    name: 'إطار مزدوج أنيق',
    category: 'decorative',
    hasEditableText: true,
    defaultWidthPx: 480,
    accentColor: '#0f766e',
    fillColor: '#f8fafc',
    strokeColor: '#0f766e',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="5" y="5" width="54" height="30" rx="3" fill="#f8fafc" stroke="#0f766e" stroke-width="2"/><rect x="9" y="9" width="46" height="22" rx="1" fill="none" stroke="#b45309" stroke-width="1.2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="ornate-double-frame" data-shape-id="ornate-double-frame" data-shape-category="decorative" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#f8fafc" data-shape-stroke="#0f766e" contenteditable="false" dir="rtl" style="display:block;width:480px;max-width:100%;margin:12px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;border:2.5px solid #0f766e;padding:4px;background-color:#f8fafc;border-radius:6px;box-sizing:border-box;overflow:hidden;">
    <div style="border:1.5px solid #b45309;padding:12px 16px;border-radius:3px;box-sizing:border-box;">
      <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;min-height:40px;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;text-align:center;color:#0f172a;font-weight:600;line-height:1.7;">إطار مزدوج أنيق للنصوص والعناوين الرسمية</div>
    </div>
  </div>
</div>`,
  },
  {
    id: 'islamic-corner-frame',
    name: 'إطار زخرفي إسلامي',
    category: 'decorative',
    hasEditableText: true,
    defaultWidthPx: 500,
    accentColor: '#b45309',
    fillColor: '#fffdf7',
    strokeColor: '#b45309',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="5" width="52" height="30" fill="#fffdf7" stroke="#b45309" stroke-width="2"/><path d="M6 12 H13 V5 M51 5 V12 H58 M6 28 H13 V35 M51 35 V28 H58" fill="none" stroke="#92400e" stroke-width="2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="islamic-corner-frame" data-shape-id="islamic-corner-frame" data-shape-category="decorative" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#fffdf7" data-shape-stroke="#b45309" contenteditable="false" dir="rtl" style="display:block;width:500px;max-width:100%;margin:12px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;background-color:#fffdf7;border:2px solid #b45309;padding:14px 20px;position:relative;box-sizing:border-box;box-shadow:inset 0 0 0 4px #fffdf7, inset 0 0 0 5.5px #d97706;overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;min-height:44px;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;text-align:center;color:#451a03;font-weight:700;line-height:1.7;">بسم الله الرحمن الرحيم — نص الإطار الزخرفي</div>
  </div>
</div>`,
  },
  {
    id: 'ribbon-banner',
    name: 'شريط عنوان زخرفي',
    category: 'decorative',
    hasEditableText: true,
    defaultWidthPx: 420,
    accentColor: '#1d4ed8',
    fillColor: '#dbeafe',
    strokeColor: '#1d4ed8',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M4 12 L14 12 L14 8 L50 8 L50 12 L60 12 L55 20 L60 28 L50 28 L50 32 L14 32 L14 28 L4 28 L9 20 Z" fill="#dbeafe" stroke="#1d4ed8" stroke-width="2" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="ribbon-banner" data-shape-id="ribbon-banner" data-shape-category="decorative" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#dbeafe" data-shape-stroke="#1d4ed8" contenteditable="false" dir="rtl" style="display:block;width:420px;max-width:100%;margin:12px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;background:linear-gradient(180deg,#eff6ff 0%,#dbeafe 100%);border:2px solid #1d4ed8;border-radius:4px;padding:10px 24px;position:relative;box-sizing:border-box;box-shadow:0 3px 8px rgba(29,78,216,0.12);overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;text-align:center;color:#1e3a8a;font-weight:700;font-size:1.05em;line-height:1.5;">شريط العنوان الرئيسي</div>
  </div>
</div>`,
  },
  {
    id: 'islamic-star-8',
    name: 'نجمة ثمانية إسلامية',
    category: 'decorative',
    defaultWidthPx: 140,
    accentColor: '#b45309',
    fillColor: '#fef3c7',
    strokeColor: '#b45309',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><g transform="translate(32,20)"><rect x="-11" y="-11" width="22" height="22" fill="#fef3c7" stroke="#b45309" stroke-width="1.8"/><rect x="-11" y="-11" width="22" height="22" transform="rotate(45)" fill="#fef3c7" stroke="#b45309" stroke-width="1.8"/></g></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'islamic-star-8', category: 'decorative', defaultWidthPx: 140, fillColor: '#fef3c7', strokeColor: '#b45309' },
        uid,
        `<svg viewBox="0 0 120 120" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><g transform="translate(60,60)"><rect x="-36" y="-36" width="72" height="72" fill="#fef3c7" stroke="#b45309" stroke-width="3"/><rect x="-36" y="-36" width="72" height="72" transform="rotate(45)" fill="#fef3c7" fill-opacity="0.88" stroke="#b45309" stroke-width="3"/><circle cx="0" cy="0" r="14" fill="#fffbeb" stroke="#d97706" stroke-width="2.5"/></g></svg>`
      ),
  },
  {
    id: 'star-5',
    name: 'نجمة خماسية',
    category: 'decorative',
    defaultWidthPx: 130,
    accentColor: '#ca8a04',
    fillColor: '#fef08a',
    strokeColor: '#ca8a04',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><polygon points="32,4 37,15 49,15 39,23 43,35 32,28 21,35 25,23 15,15 27,15" fill="#fef08a" stroke="#ca8a04" stroke-width="2" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'star-5', category: 'decorative', defaultWidthPx: 130, fillColor: '#fef08a', strokeColor: '#ca8a04' },
        uid,
        `<svg viewBox="0 0 110 105" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><polygon points="55,6 68,38 103,38 75,59 86,95 55,73 24,95 35,59 7,38 42,38" fill="#fef08a" stroke="#ca8a04" stroke-width="3" stroke-linejoin="round"/></svg>`
      ),
  },
  {
    id: 'shield',
    name: 'درع حماية',
    category: 'decorative',
    defaultWidthPx: 130,
    accentColor: '#16a34a',
    fillColor: '#dcfce7',
    strokeColor: '#16a34a',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M32 4 L48 11 V21 C48 30 32 36 32 36 C32 36 16 30 16 21 V11 Z" fill="#dcfce7" stroke="#16a34a" stroke-width="2.2" stroke-linejoin="round"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'shield', category: 'decorative', defaultWidthPx: 130, fillColor: '#dcfce7', strokeColor: '#16a34a' },
        uid,
        `<svg viewBox="0 0 100 112" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><path d="M50 6 L90 24 L90 58 C90 85 50 106 50 106 C50 106 10 85 10 58 L10 24 Z" fill="#dcfce7" stroke="#16a34a" stroke-width="3" stroke-linejoin="round"/></svg>`
      ),
  },
  {
    id: 'heart',
    name: 'قلب',
    category: 'decorative',
    defaultWidthPx: 130,
    accentColor: '#e11d48',
    fillColor: '#ffe4e6',
    strokeColor: '#e11d48',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><path d="M32 34 C32 34 15 24 15 14 C15 8 20 5 25 5 C28 5 30 7 32 10 C34 7 36 5 39 5 C44 5 49 8 49 14 C49 24 32 34 32 34 Z" fill="#ffe4e6" stroke="#e11d48" stroke-width="2.2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      wrapSvgShape(
        { id: 'heart', category: 'decorative', defaultWidthPx: 130, fillColor: '#ffe4e6', strokeColor: '#e11d48' },
        uid,
        `<svg viewBox="0 0 100 92" style="width:100%;height:auto;display:block;" xmlns="http://www.w3.org/2000/svg"><path d="M50 86 C50 86 10 61 10 33 C10 17 23 8 36 8 C44 8 48 13 50 17 C52 13 56 8 64 8 C77 8 90 17 90 33 C90 61 50 86 50 86 Z" fill="#ffe4e6" stroke="#e11d48" stroke-width="3"/></svg>`
      ),
  },
  {
    id: 'legal-notice-box',
    name: 'صندوق تنبيه قانوني',
    category: 'decorative',
    hasEditableText: true,
    defaultWidthPx: 500,
    accentColor: '#b45309',
    fillColor: '#fffbeb',
    strokeColor: '#d97706',
    previewSvg: `<svg viewBox="0 0 64 40" width="52" height="32"><rect x="6" y="7" width="52" height="26" rx="4" fill="#fffbeb" stroke="#d97706" stroke-width="2"/><line x1="15" y1="16" x2="49" y2="16" stroke="#b45309" stroke-width="2"/><line x1="21" y1="24" x2="49" y2="24" stroke="#d97706" stroke-width="2"/></svg>`,
    generateHtml: (uid = createShapeUid()) =>
      `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="legal-notice-box" data-shape-id="legal-notice-box" data-shape-category="decorative" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#fffbeb" data-shape-stroke="#d97706" contenteditable="false" dir="rtl" style="display:block;width:500px;max-width:100%;margin:12px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;background-color:#fffbeb;border:1.5px solid #d97706;border-right:5px solid #b45309;border-radius:6px;padding:12px 16px;box-sizing:border-box;overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;min-height:42px;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;text-align:right;color:#78350f;line-height:1.65;"><strong>تنبيه هام:</strong> أدخل النص التنظيمي أو الملاحظة القانونية هنا...</div>
  </div>
</div>`,
  },
];

export function getShapeCatalogItem(shapeId: string): ShapeCatalogItem | undefined {
  return SHAPE_CATALOG.find((item) => item.id === shapeId);
}
