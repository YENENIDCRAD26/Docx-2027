import {
  PageBackgroundConfig,
  PageGradientDirection,
  WordDocumentState,
} from '../types';

/**
 * Office-style 10 columns x 6 rows Theme Colors Matrix
 */
export const OFFICE_THEME_COLOR_MATRIX: string[][] = [
  // Row 0: Base Theme Colors
  ['#ffffff', '#000000', '#e7e6e6', '#44546a', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'],
  // Row 1: Lighter 80% / Dark 15%
  ['#f2f2f2', '#7f7f7f', '#d0cece', '#d6dce4', '#d9e1f2', '#fce4d6', '#ededed', '#fff2cc', '#ddebf7', '#e2efda'],
  // Row 2: Lighter 60%
  ['#d9d9d9', '#595959', '#aeaaaa', '#adb9ca', '#b4c6e7', '#f8cbad', '#dbdbdb', '#ffe699', '#bdd7ee', '#c6e0b4'],
  // Row 3: Lighter 40%
  ['#bfbfbf', '#3f3f3f', '#757171', '#8497b0', '#8ea9db', '#f4b084', '#c9c9c9', '#ffd966', '#9bc2e6', '#a9d08e'],
  // Row 4: Darker 25%
  ['#a6a6a6', '#262626', '#3a3838', '#333f4f', '#305496', '#c65911', '#7b7b7b', '#bf8f00', '#2f75b5', '#548235'],
  // Row 5: Darker 50%
  ['#808080', '#0d0d0d', '#161616', '#222b35', '#203764', '#833c0c', '#525252', '#806000', '#1f4e78', '#375623'],
];

export const OFFICE_STANDARD_COLORS: Array<{ color: string; label: string }> = [
  { color: '#c00000', label: 'أحمر داكن' },
  { color: '#ff0000', label: 'أحمر' },
  { color: '#ffc000', label: 'ذهبي كهرماني' },
  { color: '#ffff00', label: 'أصفر' },
  { color: '#92d050', label: 'أخضر فاتح' },
  { color: '#00b050', label: 'أخضر' },
  { color: '#00b0f0', label: 'سماوي' },
  { color: '#0070c0', label: 'أزرق' },
  { color: '#002060', label: 'سماوي' },
  { color: '#7030a0', label: 'أرجواني' },
];

export interface GradientPresetDef {
  id: string;
  label: string;
  color1: string;
  color2: string;
  direction: PageGradientDirection;
}

export const PAGE_GRADIENT_PRESETS: GradientPresetDef[] = [
  { id: 'parchment-gold', label: 'رقعة ذهبية دافئة', color1: '#fffdf7', color2: '#f6e7c8', direction: 'radial' },
  { id: 'sky-calm', label: 'سماوي هادئ', color1: '#ffffff', color2: '#dbeafe', direction: 'vertical' },
  { id: 'rose-blush', label: 'وردي ناعم للدعوات', color1: '#fff9fa', color2: '#fce7f3', direction: 'diagonal-down' },
  { id: 'royal-ivory', label: 'عاجي ملكي للشهادات', color1: '#ffffff', color2: '#fef3c7', direction: 'radial' },
  { id: 'emerald-mint', label: 'زمردي رسمي', color1: '#ffffff', color2: '#d1fae5', direction: 'vertical' },
  { id: 'slate-silver', label: 'فضي تنفيذي', color1: '#ffffff', color2: '#e2e8f0', direction: 'diagonal-up' },
  { id: 'sunset-warm', label: 'غروب دافئ', color1: '#fff7ed', color2: '#fed7aa', direction: 'horizontal' },
  { id: 'navy-night', label: 'ليلي كحلي داكن', color1: '#1e293b', color2: '#0f172a', direction: 'vertical' },
];

export interface PatternPresetDef {
  id: string;
  label: string;
  defaultColor: string;
  defaultBgColor: string;
}

export const PAGE_PATTERN_PRESETS: PatternPresetDef[] = [
  { id: 'arabesque-grid', label: 'زخرفة هندسية عربية', defaultColor: '#b45309', defaultBgColor: '#fffdf7' },
  { id: 'linen-weave', label: 'نسيج الكتان الفاخر', defaultColor: '#94a3b8', defaultBgColor: '#ffffff' },
  { id: 'diagonal-fine', label: 'خطوط مائلة خفيفة', defaultColor: '#cbd5e1', defaultBgColor: '#ffffff' },
  { id: 'crosshatch', label: 'شبكة متقاطعة ناعمة', defaultColor: '#93c5fd', defaultBgColor: '#f8fafc' },
  { id: 'dots-classic', label: 'نقاط ورق البردي', defaultColor: '#d97706', defaultBgColor: '#fffbeb' },
  { id: 'diamond-lattice', label: 'معينات مذهبة', defaultColor: '#ca8a04', defaultBgColor: '#fefce8' },
  { id: 'waves-soft', label: 'أمواج مائية هادئة', defaultColor: '#38bdf8', defaultBgColor: '#f0f9ff' },
  { id: 'bricks-subtle', label: 'طوب معماري خفيف', defaultColor: '#a1a1aa', defaultBgColor: '#fafafa' },
];

export function buildPatternSvgDataUrl(patternId: string, color: string = '#b45309'): string {
  const c = color || '#b45309';
  let svg = '';
  switch (patternId) {
    case 'arabesque-grid':
      svg = `<svg xmlns="http://www.w3.org/2000/svg" width="48" height="48" viewBox="0 0 48 48"><path d="M24 0 L48 24 L24 48 L0 24 Z" fill="none" stroke="${c}" stroke-width="0.9" stroke-opacity="0.32"/><circle cx="24" cy="24" r="6" fill="none" stroke="${c}" stroke-width="0.8" stroke-opacity="0.28"/><circle cx="0" cy="0" r="4" fill="none" stroke="${c}" stroke-width="0.7" stroke-opacity="0.24"/><circle cx="48" cy="48" r="4" fill="none" stroke="${c}" stroke-width="0.7" stroke-opacity="0.24"/></svg>`;
      break;
    case 'linen-weave':
      svg = `<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 12 12"><path d="M0 3 H12 M0 9 H12 M3 0 V12 M9 0 V12" stroke="${c}" stroke-width="0.6" stroke-opacity="0.22"/></svg>`;
      break;
    case 'diagonal-fine':
      svg = `<svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 14 14"><path d="M-2,14 L14,-2 M0,16 L16,0" stroke="${c}" stroke-width="0.9" stroke-opacity="0.3"/></svg>`;
      break;
    case 'crosshatch':
      svg = `<svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 18 18"><path d="M0,18 L18,0 M0,0 L18,18" stroke="${c}" stroke-width="0.7" stroke-opacity="0.28"/></svg>`;
      break;
    case 'dots-classic':
      svg = `<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16"><circle cx="4" cy="4" r="1.1" fill="${c}" fill-opacity="0.35"/><circle cx="12" cy="12" r="1.1" fill="${c}" fill-opacity="0.35"/></svg>`;
      break;
    case 'diamond-lattice':
      svg = `<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24"><path d="M12 0 L24 12 L12 24 L0 12 Z" fill="none" stroke="${c}" stroke-width="0.85" stroke-opacity="0.34"/></svg>`;
      break;
    case 'waves-soft':
      svg = `<svg xmlns="http://www.w3.org/2000/svg" width="40" height="20" viewBox="0 0 40 20"><path d="M0 10 Q10 2 20 10 T40 10" fill="none" stroke="${c}" stroke-width="0.9" stroke-opacity="0.32"/></svg>`;
      break;
    case 'bricks-subtle':
      svg = `<svg xmlns="http://www.w3.org/2000/svg" width="32" height="16" viewBox="0 0 32 16"><path d="M0 8 H32 M16 0 V8 M0 8 V16 M32 8 V16" fill="none" stroke="${c}" stroke-width="0.75" stroke-opacity="0.28"/></svg>`;
      break;
    default:
      svg = `<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24"><circle cx="12" cy="12" r="1" fill="${c}" fill-opacity="0.3"/></svg>`;
      break;
  }
  return `data:image/svg+xml;utf8,${encodeURIComponent(svg)}`;
}

export interface PicturePresetDef {
  id: string;
  label: string;
  dataUrl: string;
  recommendedOpacity: number;
}

function encodeSvgDataUrl(svg: string): string {
  return `data:image/svg+xml;utf8,${encodeURIComponent(svg)}`;
}

export const PAGE_PICTURE_PRESETS: PicturePresetDef[] = [
  {
    id: 'rose-invitation',
    label: 'ورود رومانسية (دعوات ومناسبات)',
    recommendedOpacity: 65,
    dataUrl: encodeSvgDataUrl(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 794 1123" preserveAspectRatio="none">
        <defs>
          <radialGradient id="bgWash" cx="50%" cy="50%" r="70%">
            <stop offset="0%" stop-color="#fffdfb"/>
            <stop offset="68%" stop-color="#fdf1ef"/>
            <stop offset="100%" stop-color="#f3d8d5"/>
          </radialGradient>
        </defs>
        <rect width="794" height="1123" fill="url(#bgWash)"/>
        <g opacity="0.45">
          <circle cx="95" cy="95" r="85" fill="#e8b4b8"/>
          <circle cx="145" cy="68" r="55" fill="#f3cfd2"/>
          <circle cx="68" cy="155" r="52" fill="#df9aa2"/>
          <path d="M95 55 C115 70, 120 110, 95 130 C70 110, 75 70, 95 55 Z" fill="#c97982" opacity="0.55"/>
          <path d="M165 40 C205 60, 225 90, 210 125 C175 110, 155 75, 165 40 Z" fill="#9fb699" opacity="0.6"/>
          <path d="M40 180 C65 215, 95 235, 130 218 C110 185, 75 165, 40 180 Z" fill="#9fb699" opacity="0.6"/>
        </g>
        <g opacity="0.45" transform="translate(794, 0) scale(-1, 1)">
          <circle cx="95" cy="95" r="85" fill="#e8b4b8"/>
          <circle cx="145" cy="68" r="55" fill="#f3cfd2"/>
          <circle cx="68" cy="155" r="52" fill="#df9aa2"/>
          <path d="M165 40 C205 60, 225 90, 210 125 C175 110, 155 75, 165 40 Z" fill="#9fb699" opacity="0.6"/>
        </g>
        <g opacity="0.45" transform="translate(0, 1123) scale(1, -1)">
          <circle cx="95" cy="95" r="85" fill="#e8b4b8"/>
          <circle cx="145" cy="68" r="55" fill="#f3cfd2"/>
          <circle cx="68" cy="155" r="52" fill="#df9aa2"/>
          <path d="M165 40 C205 60, 225 90, 210 125 C175 110, 155 75, 165 40 Z" fill="#9fb699" opacity="0.6"/>
        </g>
        <g opacity="0.45" transform="translate(794, 1123) scale(-1, -1)">
          <circle cx="95" cy="95" r="85" fill="#e8b4b8"/>
          <circle cx="145" cy="68" r="55" fill="#f3cfd2"/>
          <circle cx="68" cy="155" r="52" fill="#df9aa2"/>
          <path d="M165 40 C205 60, 225 90, 210 125 C175 110, 155 75, 165 40 Z" fill="#9fb699" opacity="0.6"/>
        </g>
        <rect x="28" y="28" width="738" height="1067" fill="none" stroke="#c89d66" stroke-width="2" opacity="0.55"/>
        <rect x="36" y="36" width="722" height="1051" fill="none" stroke="#c89d66" stroke-width="0.8" opacity="0.4"/>
      </svg>
    `),
  },
  {
    id: 'royal-certificate',
    label: 'رقعة شهادات التقدير الملكية',
    recommendedOpacity: 85,
    dataUrl: encodeSvgDataUrl(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 794 1123" preserveAspectRatio="none">
        <defs>
          <radialGradient id="certGrad" cx="50%" cy="48%" r="65%">
            <stop offset="0%" stop-color="#ffffff"/>
            <stop offset="75%" stop-color="#fcf8ed"/>
            <stop offset="100%" stop-color="#efe2c3"/>
          </radialGradient>
        </defs>
        <rect width="794" height="1123" fill="url(#certGrad)"/>
        <circle cx="397" cy="561" r="240" fill="none" stroke="#d4af37" stroke-width="1.5" stroke-dasharray="6 6" opacity="0.22"/>
        <circle cx="397" cy="561" r="195" fill="none" stroke="#1e3a8a" stroke-width="1" opacity="0.12"/>
        <path d="M0 0 L180 0 Q80 60 0 180 Z" fill="#1e3a8a" opacity="0.09"/>
        <path d="M794 0 L614 0 Q714 60 794 180 Z" fill="#1e3a8a" opacity="0.09"/>
        <path d="M0 1123 L180 1123 Q80 1063 0 943 Z" fill="#1e3a8a" opacity="0.09"/>
        <path d="M794 1123 L614 1123 Q714 1063 794 943 Z" fill="#1e3a8a" opacity="0.09"/>
      </svg>
    `),
  },
  {
    id: 'marble-gold',
    label: 'رخام أبيض بعروق ذهبية',
    recommendedOpacity: 75,
    dataUrl: encodeSvgDataUrl(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 794 1123" preserveAspectRatio="none">
        <rect width="794" height="1123" fill="#fcfcfd"/>
        <path d="M-20 140 C190 220, 320 90, 560 260 C680 340, 760 290, 820 350" fill="none" stroke="#d4af37" stroke-width="2.2" opacity="0.24"/>
        <path d="M-10 420 C210 350, 410 540, 620 430 C710 390, 770 460, 810 440" fill="none" stroke="#94a3b8" stroke-width="3" opacity="0.16"/>
        <path d="M-20 790 C160 880, 380 700, 590 860 C700 940, 770 890, 820 960" fill="none" stroke="#d4af37" stroke-width="1.8" opacity="0.22"/>
        <path d="M120 -10 C220 260, 140 540, 290 860 C340 960, 310 1060, 360 1140" fill="none" stroke="#cbd5e1" stroke-width="2.5" opacity="0.18"/>
      </svg>
    `),
  },
  {
    id: 'islamic-medallion',
    label: 'خلفية زخرفية إسلامية ناعمة',
    recommendedOpacity: 60,
    dataUrl: encodeSvgDataUrl(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 794 1123" preserveAspectRatio="none">
        <defs>
          <radialGradient id="islGrad" cx="50%" cy="50%" r="68%">
            <stop offset="0%" stop-color="#ffffff"/>
            <stop offset="100%" stop-color="#ecfdf5"/>
          </radialGradient>
        </defs>
        <rect width="794" height="1123" fill="url(#islGrad)"/>
        <g transform="translate(397,561)" opacity="0.14" stroke="#065f46" fill="none">
          <rect x="-150" y="-150" width="300" height="300" stroke-width="2"/>
          <rect x="-150" y="-150" width="300" height="300" transform="rotate(45)" stroke-width="2"/>
          <circle cx="0" cy="0" r="210" stroke-width="1.5" stroke-dasharray="8 6"/>
          <circle cx="0" cy="0" r="110" stroke-width="1.2"/>
        </g>
      </svg>
    `),
  },
];

export function buildGradientCss(
  c1: string = '#ffffff',
  c2: string = '#dbeafe',
  direction: PageGradientDirection = 'vertical'
): string {
  switch (direction) {
    case 'horizontal':
      return `linear-gradient(to left, ${c1}, ${c2})`;
    case 'diagonal-down':
      return `linear-gradient(135deg, ${c1}, ${c2})`;
    case 'diagonal-up':
      return `linear-gradient(45deg, ${c1}, ${c2})`;
    case 'radial':
      return `radial-gradient(circle at center, ${c1} 0%, ${c2} 100%)`;
    case 'vertical':
    default:
      return `linear-gradient(to bottom, ${c1}, ${c2})`;
  }
}

export function isHexColorDark(hex: string): boolean {
  const clean = (hex || '').replace('#', '').trim();
  const full = clean.length === 3 ? clean.split('').map((c) => c + c).join('') : clean;
  if (!/^[0-9a-fA-F]{6}$/.test(full)) return false;
  const r = parseInt(full.slice(0, 2), 16);
  const g = parseInt(full.slice(2, 4), 16);
  const b = parseInt(full.slice(4, 6), 16);
  return (0.299 * r + 0.587 * g + 0.114 * b) / 255 < 0.42;
}

export function computeSmartTextColor(bgColor: string, currentTextColor?: string): string | undefined {
  const isDark = isHexColorDark(bgColor);
  const prev = (currentTextColor || '').toLowerCase();
  if (isDark) return '#f8fafc';
  if (prev === '#f8fafc' || prev === '#ffffff') return '#0f172a';
  return currentTextColor;
}

export interface ResolvedPageBackground {
  mode: PageBackgroundConfig['mode'];
  baseColor: string;
  hasOverlay: boolean;
  opacity01: number;
  gradientCss?: string;
  patternDataUrl?: string;
  patternBgColor?: string;
  pictureUrl?: string;
  pictureFit: 'cover' | 'contain' | 'tile';
}

export function resolvePageBackground(
  docState?: Partial<WordDocumentState> | null
): ResolvedPageBackground {
  const cfg = docState?.pageBackground;
  const fallbackBg = docState?.pageBgColor || '#ffffff';

  if (!cfg || cfg.mode === 'none' || cfg.mode === 'solid') {
    const baseColor = cfg?.mode === 'none' ? '#ffffff' : (cfg?.color || fallbackBg);
    return {
      mode: cfg?.mode || (baseColor !== '#ffffff' ? 'solid' : 'none'),
      baseColor,
      hasOverlay: false,
      opacity01: 1,
      pictureFit: 'cover',
    };
  }

  const rawOpacity = typeof cfg.opacity === 'number' && !Number.isNaN(cfg.opacity) ? cfg.opacity : 100;
  const opacity01 = Math.max(0, Math.min(1, rawOpacity / 100));

  if (cfg.mode === 'gradient') {
    const c1 = cfg.gradientColor1 || '#ffffff';
    const c2 = cfg.gradientColor2 || '#dbeafe';
    const dir = cfg.gradientDirection || 'vertical';
    return {
      mode: 'gradient',
      baseColor: '#ffffff',
      hasOverlay: true,
      opacity01,
      gradientCss: buildGradientCss(c1, c2, dir),
      pictureFit: 'cover',
    };
  }

  if (cfg.mode === 'pattern') {
    const patId = cfg.patternId || 'arabesque-grid';
    const patColor = cfg.patternColor || '#b45309';
    const patBg = cfg.patternBgColor || '#fffdf7';
    return {
      mode: 'pattern',
      baseColor: '#ffffff',
      hasOverlay: true,
      opacity01,
      patternDataUrl: buildPatternSvgDataUrl(patId, patColor),
      patternBgColor: patBg,
      pictureFit: 'tile',
    };
  }

  if (cfg.mode === 'picture') {
    const preset = cfg.picturePresetId
      ? PAGE_PICTURE_PRESETS.find((p) => p.id === cfg.picturePresetId)
      : undefined;
    const url = cfg.pictureDataUrl || preset?.dataUrl;
    return {
      mode: 'picture',
      baseColor: '#ffffff',
      hasOverlay: Boolean(url),
      opacity01,
      pictureUrl: url,
      pictureFit: cfg.pictureFit || 'cover',
    };
  }

  return {
    mode: 'none',
    baseColor: fallbackBg,
    hasOverlay: false,
    opacity01: 1,
    pictureFit: 'cover',
  };
}

export function buildPageBackgroundLayerHtml(
  docState?: Partial<WordDocumentState> | null
): string {
  const bg = resolvePageBackground(docState);
  if (!bg.hasOverlay) return '';

  const baseWrapperCss =
    'position: absolute; inset: 0; top: 0; right: 0; bottom: 0; left: 0; width: 100%; height: 100%; pointer-events: none; user-select: none; z-index: 0; overflow: hidden; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important;';

  if (bg.mode === 'gradient' && bg.gradientCss) {
    return `<div data-page-background-layer="true" aria-hidden="true" style="${baseWrapperCss} background: ${bg.gradientCss}; opacity: ${bg.opacity01};"></div>`;
  }

  if (bg.mode === 'pattern' && bg.patternDataUrl) {
    return `<div data-page-background-layer="true" aria-hidden="true" style="${baseWrapperCss} background-color: ${bg.patternBgColor || '#ffffff'}; background-image: url('${bg.patternDataUrl}'); background-repeat: repeat; opacity: ${bg.opacity01};"></div>`;
  }

  if (bg.mode === 'picture' && bg.pictureUrl) {
    if (bg.pictureFit === 'tile') {
      return `<div data-page-background-layer="true" aria-hidden="true" style="${baseWrapperCss} background-image: url('${bg.pictureUrl}'); background-repeat: repeat; background-size: 220px auto; opacity: ${bg.opacity01};"></div>`;
    }
    const fitCss = bg.pictureFit === 'contain' ? 'contain' : 'cover';
    return `<div data-page-background-layer="true" aria-hidden="true" style="${baseWrapperCss}"><img src="${bg.pictureUrl}" alt="" style="width: 100%; height: 100%; object-fit: ${fitCss}; object-position: center; display: block; opacity: ${bg.opacity01}; pointer-events: none; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important;" /></div>`;
  }

  return '';
}
