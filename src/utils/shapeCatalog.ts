export type ShapeCategoryId = 'recent' | 'basic' | 'lines' | 'islamic';
export type ShapeWrapMode = 'inline' | 'float-right' | 'float-left' | 'front' | 'behind';
export type ShapeStrokeDash = 'solid' | 'dashed' | 'dotted' | 'none';
export type ShapeImageFit = 'cover' | 'contain';
export type ShapeImageMaskMode = 'clip' | 'overlay';
export type ShapeImageLayerOrder = 'under-border' | 'over-border';

export interface ShapeDefinition {
  id: string;
  label: string;
  category: Exclude<ShapeCategoryId, 'recent'>;
  defaultWidth: number;
  defaultHeight: number;
  defaultFill: string;
  defaultOpacity: number;
  defaultStroke: string;
  defaultStrokeWidth: number;
  defaultStrokeDash: ShapeStrokeDash;
  defaultText: string;
  supportsText: boolean;
  defaultTextColor: string;
  isLineOrArrow?: boolean;
}

export interface ActiveShapeFormatState {
  shapeId: string;
  label: string;
  fill: string;
  opacity: number;
  stroke: string;
  strokeWidth: number;
  strokeDash: ShapeStrokeDash;
  wrapMode: ShapeWrapMode;
  rotationDeg: number;
  zIndex: number;
  textColor: string;
  textAlign: 'right' | 'center' | 'left';
  widthPx: number;
  heightPx: number;
  supportsText: boolean;
  imageSrc: string;
  imageFit: ShapeImageFit;
  imageMaskMode: ShapeImageMaskMode;
  imageScale: number;
  imageOffsetX: number;
  imageOffsetY: number;
  imageOpacity: number;
  imageLayerOrder: ShapeImageLayerOrder;
}

const RECENT_SHAPES_STORAGE_KEY = 'word_recent_shapes_v1';

export const SHAPE_CATALOG: ShapeDefinition[] = [
  // الأشكال الأساسية
  {
    id: 'square',
    label: 'مربع',
    category: 'basic',
    defaultWidth: 130,
    defaultHeight: 130,
    defaultFill: '#eff6ff',
    defaultOpacity: 100,
    defaultStroke: '#2563eb',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'نص',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'rectangle',
    label: 'مستطيل',
    category: 'basic',
    defaultWidth: 220,
    defaultHeight: 110,
    defaultFill: '#eff6ff',
    defaultOpacity: 100,
    defaultStroke: '#2563eb',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'أدخل النص هنا',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'rounded-rect',
    label: 'مستطيل بزوايا دائرية',
    category: 'basic',
    defaultWidth: 220,
    defaultHeight: 110,
    defaultFill: '#f0fdf4',
    defaultOpacity: 100,
    defaultStroke: '#16a34a',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'نص توضيحي',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'circle',
    label: 'دائرة / بيضاوي',
    category: 'basic',
    defaultWidth: 140,
    defaultHeight: 140,
    defaultFill: '#fef3c7',
    defaultOpacity: 100,
    defaultStroke: '#d97706',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'عنوان',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'triangle',
    label: 'مثلث',
    category: 'basic',
    defaultWidth: 160,
    defaultHeight: 135,
    defaultFill: '#fef2f2',
    defaultOpacity: 100,
    defaultStroke: '#dc2626',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'مثلث',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'diamond',
    label: 'معين',
    category: 'basic',
    defaultWidth: 160,
    defaultHeight: 130,
    defaultFill: '#f5f3ff',
    defaultOpacity: 100,
    defaultStroke: '#7c3aed',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'معين',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'pentagon',
    label: 'خماسي',
    category: 'basic',
    defaultWidth: 150,
    defaultHeight: 140,
    defaultFill: '#ecfeff',
    defaultOpacity: 100,
    defaultStroke: '#0891b2',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'خماسي',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'hexagon',
    label: 'سداسي',
    category: 'basic',
    defaultWidth: 160,
    defaultHeight: 135,
    defaultFill: '#eff6ff',
    defaultOpacity: 100,
    defaultStroke: '#1d4ed8',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'سداسي',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'octagon',
    label: 'مثمن',
    category: 'basic',
    defaultWidth: 150,
    defaultHeight: 150,
    defaultFill: '#fffbeb',
    defaultOpacity: 100,
    defaultStroke: '#b45309',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'مثمن',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'parallelogram',
    label: 'متوازي أضلاع',
    category: 'basic',
    defaultWidth: 210,
    defaultHeight: 105,
    defaultFill: '#f0f9ff',
    defaultOpacity: 100,
    defaultStroke: '#0284c7',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'متوازي أضلاع',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'trapezoid',
    label: 'شبه منحرف',
    category: 'basic',
    defaultWidth: 210,
    defaultHeight: 105,
    defaultFill: '#fdf2f8',
    defaultOpacity: 100,
    defaultStroke: '#db2777',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'شبه منحرف',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'frame',
    label: 'إطار',
    category: 'basic',
    defaultWidth: 230,
    defaultHeight: 140,
    defaultFill: '#f8fafc',
    defaultOpacity: 100,
    defaultStroke: '#334155',
    defaultStrokeWidth: 3,
    defaultStrokeDash: 'solid',
    defaultText: 'إطار محتوى',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'textbox',
    label: 'مربع نص',
    category: 'basic',
    defaultWidth: 260,
    defaultHeight: 110,
    defaultFill: '#ffffff',
    defaultOpacity: 100,
    defaultStroke: '#64748b',
    defaultStrokeWidth: 1.5,
    defaultStrokeDash: 'solid',
    defaultText: 'اكتب النص هنا...',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },

  // الخطوط والأسهم
  {
    id: 'line',
    label: 'خط مستقيم',
    category: 'lines',
    defaultWidth: 230,
    defaultHeight: 34,
    defaultFill: 'transparent',
    defaultOpacity: 100,
    defaultStroke: '#1e293b',
    defaultStrokeWidth: 2.5,
    defaultStrokeDash: 'solid',
    defaultText: '',
    supportsText: false,
    defaultTextColor: '#0f172a',
    isLineOrArrow: true,
  },
  {
    id: 'arrow-one',
    label: 'سهم باتجاه واحد',
    category: 'lines',
    defaultWidth: 230,
    defaultHeight: 42,
    defaultFill: '#2563eb',
    defaultOpacity: 100,
    defaultStroke: '#2563eb',
    defaultStrokeWidth: 2.5,
    defaultStrokeDash: 'solid',
    defaultText: '',
    supportsText: false,
    defaultTextColor: '#0f172a',
    isLineOrArrow: true,
  },
  {
    id: 'arrow-two',
    label: 'سهم باتجاهين',
    category: 'lines',
    defaultWidth: 230,
    defaultHeight: 42,
    defaultFill: '#0f766e',
    defaultOpacity: 100,
    defaultStroke: '#0f766e',
    defaultStrokeWidth: 2.5,
    defaultStrokeDash: 'solid',
    defaultText: '',
    supportsText: false,
    defaultTextColor: '#0f172a',
    isLineOrArrow: true,
  },
  {
    id: 'connector-elbow',
    label: 'خط زاوية / موصل',
    category: 'lines',
    defaultWidth: 210,
    defaultHeight: 90,
    defaultFill: 'transparent',
    defaultOpacity: 100,
    defaultStroke: '#334155',
    defaultStrokeWidth: 2.5,
    defaultStrokeDash: 'solid',
    defaultText: '',
    supportsText: false,
    defaultTextColor: '#0f172a',
    isLineOrArrow: true,
  },
  {
    id: 'arc-curve',
    label: 'قوس / منحنى',
    category: 'lines',
    defaultWidth: 210,
    defaultHeight: 85,
    defaultFill: 'transparent',
    defaultOpacity: 100,
    defaultStroke: '#7c3aed',
    defaultStrokeWidth: 2.5,
    defaultStrokeDash: 'solid',
    defaultText: '',
    supportsText: false,
    defaultTextColor: '#0f172a',
    isLineOrArrow: true,
  },
  {
    id: 'brackets',
    label: 'أقواس حاصرة',
    category: 'lines',
    defaultWidth: 220,
    defaultHeight: 100,
    defaultFill: 'transparent',
    defaultOpacity: 100,
    defaultStroke: '#1e3a8a',
    defaultStrokeWidth: 2.5,
    defaultStrokeDash: 'solid',
    defaultText: 'نص محصور بين الأقواس',
    supportsText: true,
    defaultTextColor: '#0f172a',
    isLineOrArrow: true,
  },

  // أشكال زخرفية / إطارات ذات طابع إسلامي وعربي
  {
    id: 'islamic-frame-octagonal',
    label: 'إطار هندسي مثمن إسلامي',
    category: 'islamic',
    defaultWidth: 290,
    defaultHeight: 155,
    defaultFill: '#fffbeb',
    defaultOpacity: 100,
    defaultStroke: '#b45309',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'بِسْمِ اللَّهِ الرَّحْمَٰنِ الرَّحِيمِ',
    supportsText: true,
    defaultTextColor: '#78350f',
  },
  {
    id: 'islamic-double-border',
    label: 'برواز زخرفي عربي مزدوج',
    category: 'islamic',
    defaultWidth: 320,
    defaultHeight: 145,
    defaultFill: '#f8fafc',
    defaultOpacity: 100,
    defaultStroke: '#0f766e',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'عنوان الموضوع أو المذكرة',
    supportsText: true,
    defaultTextColor: '#0f172a',
  },
  {
    id: 'islamic-title-ribbon',
    label: 'شريط عنوان زخرفي',
    category: 'islamic',
    defaultWidth: 320,
    defaultHeight: 82,
    defaultFill: '#fef3c7',
    defaultOpacity: 100,
    defaultStroke: '#92400e',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'العنوان الرئيسي المزخرف',
    supportsText: true,
    defaultTextColor: '#78350f',
  },
  {
    id: 'islamic-arch-medallion',
    label: 'إطار قوس إسلامي',
    category: 'islamic',
    defaultWidth: 220,
    defaultHeight: 175,
    defaultFill: '#f0fdf4',
    defaultOpacity: 100,
    defaultStroke: '#047857',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'الآية الكريمة أو الشعار',
    supportsText: true,
    defaultTextColor: '#064e3b',
  },
  {
    id: 'islamic-ornate-banner',
    label: 'شريط عربي مزخرف للفقرات',
    category: 'islamic',
    defaultWidth: 330,
    defaultHeight: 90,
    defaultFill: '#eef2ff',
    defaultOpacity: 100,
    defaultStroke: '#3730a3',
    defaultStrokeWidth: 2,
    defaultStrokeDash: 'solid',
    defaultText: 'خاتمة أو فقرة مميزة',
    supportsText: true,
    defaultTextColor: '#1e1b4b',
  },
];

export function getShapeDefinition(shapeId: string): ShapeDefinition {
  return SHAPE_CATALOG.find((s) => s.id === shapeId) || SHAPE_CATALOG[1];
}

export function getRecentShapeIds(): string[] {
  try {
    const raw = localStorage.getItem(RECENT_SHAPES_STORAGE_KEY);
    if (!raw) return ['rectangle', 'textbox', 'arrow-one', 'islamic-title-ribbon'];
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed)) {
      const valid = parsed.filter((id) => typeof id === 'string' && SHAPE_CATALOG.some((s) => s.id === id));
      if (valid.length > 0) return valid.slice(0, 8);
    }
  } catch {}
  return ['rectangle', 'textbox', 'arrow-one', 'islamic-title-ribbon'];
}

export function recordRecentShapeId(shapeId: string): string[] {
  const current = getRecentShapeIds().filter((id) => id !== shapeId);
  const next = [shapeId, ...current].slice(0, 8);
  try {
    localStorage.setItem(RECENT_SHAPES_STORAGE_KEY, JSON.stringify(next));
  } catch {}
  return next;
}

export function getDashArrayCss(dash: ShapeStrokeDash): string {
  if (dash === 'dashed') return '8,5';
  if (dash === 'dotted') return '2.5,4.5';
  return '';
}

export function getShapeCssClipPath(shapeId: string): string {
  switch (shapeId) {
    case 'circle':
      return 'ellipse(47% 45% at 50% 50%)';
    case 'rounded-rect':
      return 'inset(3.5% 2% round 14px)';
    case 'triangle':
      return 'polygon(50% 5%, 97% 95%, 3% 95%)';
    case 'diamond':
      return 'polygon(50% 5%, 97% 50%, 50% 95%, 3% 50%)';
    case 'pentagon':
      return 'polygon(50% 5%, 96% 38%, 79% 95%, 21% 95%, 4% 38%)';
    case 'hexagon':
      return 'polygon(26% 5%, 74% 5%, 97% 50%, 74% 95%, 26% 95%, 3% 50%)';
    case 'octagon':
      return 'polygon(31% 5%, 69% 5%, 97% 32%, 97% 68%, 69% 95%, 31% 95%, 3% 68%, 3% 32%)';
    case 'parallelogram':
      return 'polygon(18% 7%, 97% 7%, 82% 93%, 3% 93%)';
    case 'trapezoid':
      return 'polygon(20% 7%, 80% 7%, 97% 93%, 3% 93%)';
    case 'frame':
      return 'inset(15% 10%)';
    case 'islamic-frame-octagonal':
      return 'polygon(14% 10%, 86% 10%, 94% 23%, 94% 77%, 86% 90%, 14% 90%, 6% 77%, 6% 23%)';
    case 'islamic-double-border':
      return 'inset(8% 5% round 3px)';
    case 'islamic-title-ribbon':
      return 'polygon(16% 14%, 84% 14%, 89% 50%, 84% 86%, 16% 86%, 11% 50%)';
    case 'islamic-arch-medallion':
      return 'polygon(9% 91%, 9% 41%, 17% 26%, 32% 16%, 50% 10%, 68% 16%, 83% 26%, 91% 41%, 91% 91%)';
    case 'islamic-ornate-banner':
      return 'polygon(16% 13%, 84% 13%, 91% 29%, 94% 50%, 91% 71%, 84% 87%, 16% 87%, 9% 71%, 6% 50%, 9% 29%)';
    case 'square':
    case 'rectangle':
    case 'textbox':
      return 'inset(3.5% 2%)';
    default:
      return 'none';
  }
}

export interface ShapeVisualOptions {
  fill: string;
  opacity: number;
  stroke: string;
  strokeWidth: number;
  strokeDash: ShapeStrokeDash;
  renderMode?: 'all' | 'fill-only' | 'stroke-only';
}

export function buildShapeSvgMarkup(shapeId: string, opts: ShapeVisualOptions): string {
  const mode = opts.renderMode || 'all';
  const showFill = mode !== 'stroke-only';
  const showStroke = mode !== 'fill-only';

  const fillVal = !showFill || opts.fill === 'transparent' || opts.fill === 'none' ? 'none' : opts.fill;
  const fillOpacity = fillVal === 'none' ? 0 : Math.max(0, Math.min(100, opts.opacity)) / 100;
  const effectiveStrokeWidth = !showStroke || opts.strokeDash === 'none' ? 0 : Math.max(0, opts.strokeWidth);
  const strokeVal = !showStroke || effectiveStrokeWidth <= 0 ? 'none' : opts.stroke;
  const dashAttr = getDashArrayCss(opts.strokeDash);
  const strokeAttrs = `stroke="${strokeVal}" stroke-width="${effectiveStrokeWidth}" ${dashAttr ? `stroke-dasharray="${dashAttr}"` : ''} stroke-linecap="round" stroke-linejoin="round" vector-effect="non-scaling-stroke"`;
  const fillAttrs = `fill="${fillVal}" fill-opacity="${fillOpacity}"`;

  let body = '';
  switch (shapeId) {
    case 'square':
    case 'rectangle':
    case 'textbox':
      body = `<rect x="4" y="4" width="192" height="112" ${fillAttrs} ${strokeAttrs} />`;
      break;
    case 'rounded-rect':
      body = `<rect x="4" y="4" width="192" height="112" rx="18" ry="18" ${fillAttrs} ${strokeAttrs} />`;
      break;
    case 'circle':
      body = `<ellipse cx="100" cy="60" rx="94" ry="54" ${fillAttrs} ${strokeAttrs} />`;
      break;
    case 'triangle':
      body = `<polygon points="100,6 194,114 6,114" ${fillAttrs} ${strokeAttrs} />`;
      break;
    case 'diamond':
      body = `<polygon points="100,6 194,60 100,114 6,60" ${fillAttrs} ${strokeAttrs} />`;
      break;
    case 'pentagon':
      body = `<polygon points="100,6 192,46 158,114 42,114 8,46" ${fillAttrs} ${strokeAttrs} />`;
      break;
    case 'hexagon':
      body = `<polygon points="52,6 148,6 194,60 148,114 52,114 6,60" ${fillAttrs} ${strokeAttrs} />`;
      break;
    case 'octagon':
      body = `<polygon points="62,6 138,6 194,38 194,82 138,114 62,114 6,82 6,38" ${fillAttrs} ${strokeAttrs} />`;
      break;
    case 'parallelogram':
      body = `<polygon points="36,8 194,8 164,112 6,112" ${fillAttrs} ${strokeAttrs} />`;
      break;
    case 'trapezoid':
      body = `<polygon points="40,8 160,8 194,112 6,112" ${fillAttrs} ${strokeAttrs} />`;
      break;
    case 'frame':
      body = `
        <path d="M6,6 H194 V114 H6 Z M22,20 V100 H178 V20 Z" fill-rule="evenodd" ${fillAttrs} ${strokeAttrs} />
        ${showStroke ? `<rect x="22" y="20" width="156" height="80" fill="none" ${strokeAttrs} />` : ''}
      `;
      break;
    case 'line':
      body = showStroke ? `<line x1="8" y1="60" x2="192" y2="60" fill="none" ${strokeAttrs} />` : '';
      break;
    case 'arrow-one': {
      const headColor = strokeVal === 'none' ? '#2563eb' : strokeVal;
      body = showStroke
        ? `<line x1="190" y1="60" x2="22" y2="60" fill="none" ${strokeAttrs} /><polygon points="8,60 32,42 26,60 32,78" fill="${headColor}" stroke="none" />`
        : '';
      break;
    }
    case 'arrow-two': {
      const headColor = strokeVal === 'none' ? '#0f766e' : strokeVal;
      body = showStroke
        ? `<line x1="22" y1="60" x2="178" y2="60" fill="none" ${strokeAttrs} /><polygon points="8,60 32,42 26,60 32,78" fill="${headColor}" stroke="none" /><polygon points="192,60 168,42 174,60 168,78" fill="${headColor}" stroke="none" />`
        : '';
      break;
    }
    case 'connector-elbow': {
      const headColor = strokeVal === 'none' ? '#334155' : strokeVal;
      body = showStroke
        ? `<polyline points="184,22 100,22 100,98 24,98" fill="none" ${strokeAttrs} /><polygon points="10,98 30,85 25,98 30,111" fill="${headColor}" stroke="none" />`
        : '';
      break;
    }
    case 'arc-curve':
      body = showStroke ? `<path d="M12,96 Q100,8 188,96" fill="none" ${strokeAttrs} />` : '';
      break;
    case 'brackets':
      body = `
        ${showFill ? `<rect x="22" y="10" width="156" height="100" ${fillAttrs} stroke="none" />` : ''}
        ${showStroke ? `<path d="M28,10 Q10,10 10,32 V48 Q10,60 3,60 Q10,60 10,72 V88 Q10,110 28,110" fill="none" ${strokeAttrs} /><path d="M172,10 Q190,10 190,32 V48 Q190,60 197,60 Q190,60 190,72 V88 Q190,110 172,110" fill="none" ${strokeAttrs} />` : ''}
      `;
      break;
    case 'islamic-frame-octagonal': {
      const accentStroke = opts.stroke === 'none' ? '#b45309' : opts.stroke;
      body = `
        <polygon points="24,6 176,6 194,24 194,96 176,114 24,114 6,96 6,24" ${fillAttrs} ${strokeAttrs} />
        ${
          showStroke
            ? `<polygon points="30,13 170,13 187,29 187,91 170,107 30,107 13,91 13,29" fill="none" stroke="${accentStroke}" stroke-width="1.2" vector-effect="non-scaling-stroke" />
               <polygon points="18,18 24,13 29,18 24,23" fill="${accentStroke}" opacity="0.65" />
               <polygon points="171,18 176,13 182,18 176,23" fill="${accentStroke}" opacity="0.65" />
               <polygon points="18,102 24,97 29,102 24,107" fill="${accentStroke}" opacity="0.65" />
               <polygon points="171,102 176,97 182,102 176,107" fill="${accentStroke}" opacity="0.65" />`
            : ''
        }
      `;
      break;
    }
    case 'islamic-double-border': {
      const accentStroke = opts.stroke === 'none' ? '#0f766e' : opts.stroke;
      body = `
        <rect x="5" y="5" width="190" height="110" rx="4" ${fillAttrs} ${strokeAttrs} />
        ${
          showStroke
            ? `<rect x="11" y="11" width="178" height="98" rx="2" fill="none" stroke="${accentStroke}" stroke-width="1" vector-effect="non-scaling-stroke" />
               <path d="M5,24 L24,5 M176,5 L195,24 M5,96 L24,115 M176,115 L195,96" fill="none" stroke="${accentStroke}" stroke-width="1.4" vector-effect="non-scaling-stroke" />
               <circle cx="15" cy="15" r="2.2" fill="${accentStroke}" />
               <circle cx="185" cy="15" r="2.2" fill="${accentStroke}" />
               <circle cx="15" cy="105" r="2.2" fill="${accentStroke}" />
               <circle cx="185" cy="105" r="2.2" fill="${accentStroke}" />`
            : ''
        }
      `;
      break;
    }
    case 'islamic-title-ribbon': {
      const accentStroke = opts.stroke === 'none' ? '#92400e' : opts.stroke;
      body = `
        ${
          showFill
            ? `<polygon points="4,22 28,22 18,60 28,98 4,98 14,60" fill="${accentStroke}" fill-opacity="0.16" stroke="none" />
               <polygon points="196,22 172,22 182,60 172,98 196,98 186,60" fill="${accentStroke}" fill-opacity="0.16" stroke="none" />`
            : ''
        }
        ${
          showStroke
            ? `<polygon points="4,22 28,22 18,60 28,98 4,98 14,60" fill="none" stroke="${accentStroke}" stroke-width="1.4" vector-effect="non-scaling-stroke" />
               <polygon points="196,22 172,22 182,60 172,98 196,98 186,60" fill="none" stroke="${accentStroke}" stroke-width="1.4" vector-effect="non-scaling-stroke" />`
            : ''
        }
        <polygon points="28,12 172,12 182,60 172,108 28,108 18,60" ${fillAttrs} ${strokeAttrs} />
        ${
          showStroke
            ? `<polygon points="34,19 166,19 174,60 166,101 34,101 26,60" fill="none" stroke="${accentStroke}" stroke-width="1" stroke-dasharray="3,2" vector-effect="non-scaling-stroke" />`
            : ''
        }
      `;
      break;
    }
    case 'islamic-arch-medallion': {
      const accentStroke = opts.stroke === 'none' ? '#047857' : opts.stroke;
      body = `
        <path d="M12,114 V48 Q12,24 100,6 Q188,24 188,48 V114 Z" ${fillAttrs} ${strokeAttrs} />
        ${
          showStroke
            ? `<path d="M20,107 V50 Q20,30 100,14 Q180,30 180,50 V107 Z" fill="none" stroke="${accentStroke}" stroke-width="1.2" vector-effect="non-scaling-stroke" />
               <polygon points="100,19 105,25 100,31 95,25" fill="${accentStroke}" opacity="0.7" />`
            : ''
        }
      `;
      break;
    }
    case 'islamic-ornate-banner': {
      const accentStroke = opts.stroke === 'none' ? '#3730a3' : opts.stroke;
      body = `
        <path d="M28,10 H172 C184,10 194,32 194,60 C194,88 184,110 172,110 H28 C16,110 6,88 6,60 C6,32 16,10 28,10 Z" ${fillAttrs} ${strokeAttrs} />
        ${
          showStroke
            ? `<path d="M32,17 H168 C178,17 186,36 186,60 C186,84 178,103 168,103 H32 C22,103 14,84 14,60 C14,36 22,17 32,17 Z" fill="none" stroke="${accentStroke}" stroke-width="1" vector-effect="non-scaling-stroke" />
               <polygon points="22,60 28,53 34,60 28,67" fill="${accentStroke}" opacity="0.75" />
               <polygon points="166,60 172,53 178,60 172,67" fill="${accentStroke}" opacity="0.75" />`
            : ''
        }
      `;
      break;
    }
    default:
      body = `<rect x="4" y="4" width="192" height="112" ${fillAttrs} ${strokeAttrs} />`;
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 120" preserveAspectRatio="none" style="width:100%;height:100%;display:block;overflow:visible;pointer-events:none;">${body}</svg>`;
}

export function buildShapeBlockHtml(shapeId: string): string {
  const def = getShapeDefinition(shapeId);
  const svgMarkup = buildShapeSvgMarkup(def.id, {
    fill: def.defaultFill,
    opacity: def.defaultOpacity,
    stroke: def.defaultStroke,
    strokeWidth: def.defaultStrokeWidth,
    strokeDash: def.defaultStrokeDash,
    renderMode: 'all',
  });

  const textLayer = def.supportsText
    ? `<div class="word-shape-text" dir="rtl" contenteditable="true" style="position:relative;z-index:5;width:100%;height:100%;display:flex;flex-direction:column;justify-content:center;align-items:stretch;padding:10px 14px;direction:rtl;text-align:right;color:${def.defaultTextColor};font-size:13pt;line-height:1.4;outline:none;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;cursor:text;">${def.defaultText}</div>`
    : '';

  return `<div class="word-shape-wrapper" data-word-shape="true" data-shape-id="${def.id}" data-shape-fill="${def.defaultFill}" data-shape-opacity="${def.defaultOpacity}" data-shape-stroke="${def.defaultStroke}" data-shape-stroke-width="${def.defaultStrokeWidth}" data-shape-stroke-dash="${def.defaultStrokeDash}" data-shape-wrap="inline" data-shape-rotate="0" data-shape-text-color="${def.defaultTextColor}" data-shape-text-align="right" data-z-index="12" contenteditable="false" dir="rtl" style="position:relative;display:block;width:${def.defaultWidth}px;height:${def.defaultHeight}px;max-width:100%;margin:10px auto;z-index:12;box-sizing:border-box;direction:rtl;cursor:move;user-select:none;"><div class="word-shape-visual" style="position:absolute;inset:0;width:100%;height:100%;z-index:1;pointer-events:none;">${svgMarkup}</div>${textLayer}</div><p dir="rtl" style="text-align:right;"><br></p>`;
}

export function readShapeFormatState(el: HTMLElement): ActiveShapeFormatState {
  const shapeId = el.getAttribute('data-shape-id') || 'rectangle';
  const def = getShapeDefinition(shapeId);
  const fill = el.getAttribute('data-shape-fill') || def.defaultFill;
  const opacity = Number(el.getAttribute('data-shape-opacity') ?? def.defaultOpacity);
  const stroke = el.getAttribute('data-shape-stroke') || def.defaultStroke;
  const strokeWidth = Number(el.getAttribute('data-shape-stroke-width') ?? def.defaultStrokeWidth);
  const strokeDash = (el.getAttribute('data-shape-stroke-dash') as ShapeStrokeDash) || def.defaultStrokeDash;
  const wrapMode = (el.getAttribute('data-shape-wrap') as ShapeWrapMode) || 'inline';
  const rotMatch = (el.style.transform || '').match(/rotate\((-?\d+(?:\.\d+)?)deg\)/);
  const rotationDeg = rotMatch ? Math.round(parseFloat(rotMatch[1])) : Number(el.getAttribute('data-shape-rotate') || 0);
  const zIndex = Number(el.style.zIndex || el.getAttribute('data-z-index') || 12);
  const textEl = el.querySelector<HTMLElement>('.word-shape-text');
  const textColor = el.getAttribute('data-shape-text-color') || textEl?.style.color || def.defaultTextColor;
  const textAlign =
    ((el.getAttribute('data-shape-text-align') || textEl?.style.textAlign || 'right') as 'right' | 'center' | 'left');

  const imgEl = el.querySelector<HTMLImageElement>('img.word-shape-img');
  const imageSrc = el.getAttribute('data-shape-image-src') || imgEl?.getAttribute('src') || '';
  const imageFit = (el.getAttribute('data-shape-image-fit') as ShapeImageFit) || 'cover';
  const imageMaskMode = (el.getAttribute('data-shape-image-mask') as ShapeImageMaskMode) || 'clip';
  const imageScale = Number(el.getAttribute('data-shape-image-scale') ?? 100);
  const imageOffsetX = Number(el.getAttribute('data-shape-image-x') ?? 0);
  const imageOffsetY = Number(el.getAttribute('data-shape-image-y') ?? 0);
  const imageOpacity = Number(el.getAttribute('data-shape-image-opacity') ?? 100);
  const imageLayerOrder =
    (el.getAttribute('data-shape-image-layer') as ShapeImageLayerOrder) || 'under-border';

  return {
    shapeId,
    label: def.label,
    fill,
    opacity: Number.isFinite(opacity) ? opacity : 100,
    stroke,
    strokeWidth: Number.isFinite(strokeWidth) ? strokeWidth : 2,
    strokeDash,
    wrapMode,
    rotationDeg: Number.isFinite(rotationDeg) ? rotationDeg : 0,
    zIndex: Number.isFinite(zIndex) ? zIndex : 12,
    textColor,
    textAlign,
    widthPx: Math.round(el.offsetWidth || parseFloat(el.style.width) || def.defaultWidth),
    heightPx: Math.round(el.offsetHeight || parseFloat(el.style.height) || def.defaultHeight),
    supportsText: Boolean(textEl) || def.supportsText,
    imageSrc,
    imageFit,
    imageMaskMode,
    imageScale: Number.isFinite(imageScale) ? imageScale : 100,
    imageOffsetX: Number.isFinite(imageOffsetX) ? imageOffsetX : 0,
    imageOffsetY: Number.isFinite(imageOffsetY) ? imageOffsetY : 0,
    imageOpacity: Number.isFinite(imageOpacity) ? imageOpacity : 100,
    imageLayerOrder,
  };
}

export function applyShapeFormatUpdate(
  el: HTMLElement,
  patch: Partial<ActiveShapeFormatState>,
  pageEl?: HTMLElement | null
): void {
  const current = readShapeFormatState(el);
  const next: ActiveShapeFormatState = { ...current, ...patch };
  const def = getShapeDefinition(next.shapeId);

  el.setAttribute('data-shape-fill', next.fill);
  el.setAttribute('data-shape-opacity', String(next.opacity));
  el.setAttribute('data-shape-stroke', next.stroke);
  el.setAttribute('data-shape-stroke-width', String(next.strokeWidth));
  el.setAttribute('data-shape-stroke-dash', next.strokeDash);
  el.setAttribute('data-shape-wrap', next.wrapMode);
  el.setAttribute('data-shape-rotate', String(next.rotationDeg));
  el.setAttribute('data-shape-text-color', next.textColor);
  el.setAttribute('data-shape-text-align', next.textAlign);
  el.setAttribute('data-z-index', String(next.zIndex));

  if (next.imageSrc) {
    el.setAttribute('data-shape-image-src', next.imageSrc);
    el.setAttribute('data-shape-image-fit', next.imageFit);
    el.setAttribute('data-shape-image-mask', next.imageMaskMode);
    el.setAttribute('data-shape-image-scale', String(next.imageScale));
    el.setAttribute('data-shape-image-x', String(next.imageOffsetX));
    el.setAttribute('data-shape-image-y', String(next.imageOffsetY));
    el.setAttribute('data-shape-image-opacity', String(next.imageOpacity));
    el.setAttribute('data-shape-image-layer', next.imageLayerOrder);
  } else {
    el.removeAttribute('data-shape-image-src');
    el.removeAttribute('data-shape-image-fit');
    el.removeAttribute('data-shape-image-mask');
    el.removeAttribute('data-shape-image-scale');
    el.removeAttribute('data-shape-image-x');
    el.removeAttribute('data-shape-image-y');
    el.removeAttribute('data-shape-image-opacity');
    el.removeAttribute('data-shape-image-layer');
  }

  // Clear untouched default placeholder text automatically when attaching an image for the first time
  const textEl = el.querySelector<HTMLElement>('.word-shape-text');
  if (!current.imageSrc && next.imageSrc && textEl && textEl.textContent?.trim() === def.defaultText.trim()) {
    textEl.innerHTML = '';
  }

  let visual = el.querySelector<HTMLElement>('.word-shape-visual');
  if (!visual) {
    visual = document.createElement('div');
    visual.className = 'word-shape-visual';
    visual.style.cssText = 'position:absolute;inset:0;width:100%;height:100%;z-index:1;pointer-events:none;';
    el.insertBefore(visual, el.firstChild);
  }

  let imgLayer = el.querySelector<HTMLElement>('.word-shape-image-layer');
  let borderVisual = el.querySelector<HTMLElement>('.word-shape-border-visual');

  if (next.imageSrc) {
    visual.innerHTML = buildShapeSvgMarkup(next.shapeId, {
      fill: next.fill,
      opacity: next.opacity,
      stroke: next.stroke,
      strokeWidth: next.strokeWidth,
      strokeDash: next.strokeDash,
      renderMode: 'fill-only',
    });

    if (!imgLayer) {
      imgLayer = document.createElement('div');
      imgLayer.className = 'word-shape-image-layer';
      el.insertBefore(imgLayer, visual.nextSibling);
    }

    const clipCss = next.imageMaskMode === 'clip' ? getShapeCssClipPath(next.shapeId) : 'none';
    const imgZ = next.imageLayerOrder === 'over-border' ? 4 : 2;
    imgLayer.style.cssText = `position:absolute;inset:0;width:100%;height:100%;z-index:${imgZ};overflow:hidden;pointer-events:none;clip-path:${clipCss};-webkit-clip-path:${clipCss};display:flex;align-items:center;justify-content:center;`;

    let imgEl = imgLayer.querySelector<HTMLImageElement>('img.word-shape-img');
    if (!imgEl) {
      imgEl = document.createElement('img');
      imgEl.className = 'word-shape-img';
      imgEl.alt = 'صورة داخل الشكل';
      imgLayer.appendChild(imgEl);
    }
    if (imgEl.getAttribute('src') !== next.imageSrc) {
      imgEl.src = next.imageSrc;
    }
    imgEl.style.cssText = `width:100%;height:100%;display:block;object-fit:${next.imageFit};object-position:50% 50%;transform:translate(${next.imageOffsetX}%, ${next.imageOffsetY}%) scale(${next.imageScale / 100});transform-origin:center center;opacity:${Math.max(0.05, Math.min(1, next.imageOpacity / 100))};pointer-events:none;user-select:none;`;

    if (!borderVisual) {
      borderVisual = document.createElement('div');
      borderVisual.className = 'word-shape-border-visual';
      el.insertBefore(borderVisual, imgLayer.nextSibling);
    }
    borderVisual.style.cssText = 'position:absolute;inset:0;width:100%;height:100%;z-index:3;pointer-events:none;';
    borderVisual.innerHTML = buildShapeSvgMarkup(next.shapeId, {
      fill: next.fill,
      opacity: next.opacity,
      stroke: next.stroke,
      strokeWidth: next.strokeWidth,
      strokeDash: next.strokeDash,
      renderMode: 'stroke-only',
    });
  } else {
    imgLayer?.remove();
    borderVisual?.remove();
    visual.innerHTML = buildShapeSvgMarkup(next.shapeId, {
      fill: next.fill,
      opacity: next.opacity,
      stroke: next.stroke,
      strokeWidth: next.strokeWidth,
      strokeDash: next.strokeDash,
      renderMode: 'all',
    });
  }

  if (textEl) {
    textEl.style.zIndex = '5';
    textEl.style.color = next.textColor;
    textEl.style.textAlign = next.textAlign;
    if (!textEl.getAttribute('dir')) {
      textEl.setAttribute('dir', 'rtl');
      textEl.style.direction = 'rtl';
    }
  }

  el.style.transform = next.rotationDeg !== 0 ? `rotate(${next.rotationDeg}deg)` : '';
  el.style.zIndex = String(next.zIndex);

  if (patch.wrapMode !== undefined) {
    if (next.wrapMode === 'front' || next.wrapMode === 'behind') {
      const targetPage = pageEl || (el.closest('[data-doc-editor="true"]') as HTMLElement | null);
      const curW = el.offsetWidth || next.widthPx || 180;
      const curH = el.offsetHeight || next.heightPx || 100;
      const maxLeft = targetPage ? Math.max(8, targetPage.clientWidth - curW - 8) : 450;
      const maxTop = targetPage ? Math.max(8, targetPage.clientHeight - curH - 8) : 700;
      const startLeft = Math.max(8, Math.min(maxLeft, parseFloat(el.style.left) || el.offsetLeft || 40));
      const startTop = Math.max(8, Math.min(maxTop, parseFloat(el.style.top) || el.offsetTop || 40));

      el.setAttribute('data-free-position', 'true');
      el.style.position = 'absolute';
      el.style.float = 'none';
      el.style.margin = '0';
      el.style.left = `${Math.round(startLeft)}px`;
      el.style.top = `${Math.round(startTop)}px`;
      const autoZ = next.wrapMode === 'front' ? Math.max(25, next.zIndex) : Math.min(5, next.zIndex);
      el.style.zIndex = String(autoZ);
      el.setAttribute('data-z-index', String(autoZ));
    } else {
      el.removeAttribute('data-free-position');
      el.style.position = 'relative';
      el.style.left = '';
      el.style.top = '';
      if (next.wrapMode === 'float-right') {
        el.style.float = 'right';
        el.style.display = 'inline-block';
        el.style.margin = '4px 0 10px 14px';
      } else if (next.wrapMode === 'float-left') {
        el.style.float = 'left';
        el.style.display = 'inline-block';
        el.style.margin = '4px 14px 10px 0';
      } else {
        el.style.float = 'none';
        el.style.display = 'block';
        el.style.margin = '10px auto';
      }
    }
  }
}

export async function readImageFileForShape(file: File, maxDim = 1200): Promise<string> {
  const rawDataUrl = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(new Error('تعذر قراءة ملف الصورة'));
    reader.readAsDataURL(file);
  });

  return new Promise<string>((resolve) => {
    const img = new Image();
    img.onload = () => {
      const w = img.naturalWidth || img.width;
      const h = img.naturalHeight || img.height;
      if (!w || !h || (w <= maxDim && h <= maxDim)) {
        resolve(rawDataUrl);
        return;
      }
      const ratio = Math.min(maxDim / w, maxDim / h);
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.round(w * ratio));
      canvas.height = Math.max(1, Math.round(h * ratio));
      const ctx = canvas.getContext('2d');
      if (!ctx) {
        resolve(rawDataUrl);
        return;
      }
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      // Preserve PNG alpha transparency for portraits/cutouts/frames
      const keepPng = file.type === 'image/png' || file.type === 'image/webp' || file.type === 'image/svg+xml';
      resolve(canvas.toDataURL(keepPng ? 'image/png' : 'image/jpeg', 0.9));
    };
    img.onerror = () => resolve(rawDataUrl);
    img.src = rawDataUrl;
  });
}
