import { Capacitor } from '@capacitor/core';
import { isOfflineModeActive } from './offlineModeManager';

export type AiAssetCategory =
  | 'all'
  | 'symbols'
  | 'shapes'
  | 'images'
  | 'backgrounds'
  | 'themes';

export interface AiGeneratedAsset {
  id: string;
  category: 'symbols' | 'shapes' | 'images' | 'backgrounds' | 'themes';
  label: string;
  description: string;
  htmlContent?: string;
  svgMarkup?: string;
  pageBgColor?: string;
  themeColor?: string;
  fontFamily?: string;
  borderStyle?: string;
  watermarkText?: string;
  badgeColor: string;
  cellValue?: string;
  cellBg?: string;
  cellColor?: string;
}

export function sanitizeAiHtml(raw: string): string {
  return raw
    .replace(/<script[\s\S]*?>[\s\S]*?<\/script>/gi, '')
    .replace(/<iframe[\s\S]*?>[\s\S]*?<\/iframe>/gi, '')
    .replace(/\son[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/javascript:/gi, '');
}

export function svgMarkupToDataUri(svgMarkup: string): string {
  const clean = sanitizeAiHtml(svgMarkup).trim();
  const withXmlns = clean.includes('xmlns=')
    ? clean
    : clean.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(withXmlns)}`;
}

export function generateLocalOfflineAssets(params: {
  category?: AiAssetCategory;
  contextText?: string;
  prompt?: string;
  mode?: 'word' | 'excel';
}): AiGeneratedAsset[] {
  const category = params.category || 'all';
  const promptNote = (params.prompt || params.contextText || '').trim().slice(0, 48);
  const customStampLabel = promptNote || 'ختم اعتماد رسمي';
  const isExcel = params.mode === 'excel';

  const symbolAssets: AiGeneratedAsset[] = [
    {
      id: 'local_sym_bismillah',
      category: 'symbols',
      label: 'بسملة وزخرفة افتتاحية',
      description: 'ترويسة افتتاحية منسقة للمستندات والخطابات الرسمية (محلي)',
      htmlContent:
        '<p style="text-align:center;font-weight:700;font-size:16pt;color:#1e3a8a;margin:6pt 0;">﷽</p>',
      badgeColor: '#1e3a8a',
      cellValue: isExcel ? '✓ معتمد' : undefined,
      cellBg: isExcel ? '#eff6ff' : undefined,
      cellColor: isExcel ? '#1e3a8a' : undefined,
    },
    {
      id: 'local_sym_legal_section',
      category: 'symbols',
      label: 'رموز البنود القانونية (§ • ⚖️)',
      description: 'علامات فواصل المواد القانونية والترقيم الاحترافي',
      htmlContent:
        '<span style="display:inline-flex;align-items:center;gap:4px;font-weight:700;color:#0f172a;">⚖️ المادة (§) —</span>',
      badgeColor: '#0f766e',
      cellValue: isExcel ? '§ بند نظامي' : undefined,
      cellBg: isExcel ? '#f0fdfa' : undefined,
      cellColor: isExcel ? '#0f766e' : undefined,
    },
    {
      id: 'local_sym_check_stamp',
      category: 'symbols',
      label: 'شارة اعتماد ومراجعة (✓)',
      description: 'وسم تدقيق وموافقة جاهز لإدراجه في الفقرات أو خلايا الجداول',
      htmlContent:
        '<span style="display:inline-block;padding:2px 8px;border:1px solid #059669;border-radius:4px;color:#065f46;background:#ecfdf5;font-weight:700;font-size:10.5pt;">✓ تمت المراجعة والاعتماد</span>',
      badgeColor: '#059669',
      cellValue: isExcel ? '✓ مطابق' : undefined,
      cellBg: isExcel ? '#ecfdf5' : undefined,
      cellColor: isExcel ? '#065f46' : undefined,
    },
  ];

  const shapeAssets: AiGeneratedAsset[] = [
    {
      id: 'local_shape_header_banner',
      category: 'shapes',
      label: 'شريط عنوان رسمي',
      description: 'إطار عنوان بارز متدرج متوافق مع هوامش A4',
      svgMarkup:
        '<svg viewBox="0 0 420 72" width="420" height="72" xmlns="http://www.w3.org/2000/svg"><defs><linearGradient id="g1" x1="0" y1="0" x2="1" y2="0"><stop offset="0%" stop-color="#1e3a8a"/><stop offset="100%" stop-color="#2563eb"/></linearGradient></defs><rect x="2" y="4" width="416" height="64" rx="8" fill="url(#g1)"/><rect x="8" y="10" width="404" height="52" rx="6" fill="none" stroke="#93c5fd" stroke-width="1.2"/><text x="210" y="43" text-anchor="middle" fill="#ffffff" font-family="Cairo, Arial, sans-serif" font-size="18" font-weight="700">' +
        customStampLabel.replace(/[<>&"']/g, '') +
        '</text></svg>',
      badgeColor: '#2563eb',
    },
    {
      id: 'local_shape_summary_box',
      category: 'shapes',
      label: 'بطاقة خلاصة قانونية',
      description: 'مربع تنبيه جانبي لتلخيص القرارات أو البنود الجوهرية',
      htmlContent:
        '<div style="border-right:4px solid #1d4ed8;background:#f8fafc;padding:10pt 12pt;margin:8pt 0;border-radius:4px;color:#0f172a;"><strong style="color:#1e3a8a;">ملخص تنفيذي:</strong> ' +
        (promptNote ? promptNote.replace(/[<>&"']/g, '') : 'تُدرج هنا النتيجة النهائية والمطالبات المعتمدة بدقة.') +
        '</div>',
      badgeColor: '#1d4ed8',
      cellValue: isExcel ? 'إجمالي معتمد' : undefined,
      cellBg: isExcel ? '#dbeafe' : undefined,
      cellColor: isExcel ? '#1e3a8a' : undefined,
    },
  ];

  const imageAssets: AiGeneratedAsset[] = [
    {
      id: 'local_img_official_seal',
      category: 'images',
      label: 'ختم رسمي متجهي (SVG)',
      description: 'ختم دائري بدقة عالية قابل للطباعة بدون إنترنت',
      svgMarkup:
        '<svg viewBox="0 0 180 180" width="140" height="140" xmlns="http://www.w3.org/2000/svg"><circle cx="90" cy="90" r="80" fill="none" stroke="#1e3a8a" stroke-width="4"/><circle cx="90" cy="90" r="70" fill="none" stroke="#1e3a8a" stroke-width="1.5" stroke-dasharray="4 3"/><circle cx="90" cy="90" r="44" fill="#eff6ff" stroke="#1e3a8a" stroke-width="1.8"/><text x="90" y="84" text-anchor="middle" fill="#1e3a8a" font-family="Cairo, Arial, sans-serif" font-size="14" font-weight="800">معتمد رسمياً</text><text x="90" y="106" text-anchor="middle" fill="#2563eb" font-family="Cairo, Arial, sans-serif" font-size="11" font-weight="700">OFFICE PRO</text></svg>',
      badgeColor: '#0284c7',
    },
    {
      id: 'local_img_divider_ornament',
      category: 'images',
      label: 'فاصل زخرفي كلاسيكي',
      description: 'فاصل متناظر أنيق بين أقسام العريضة أو التقرير',
      svgMarkup:
        '<svg viewBox="0 0 400 32" width="360" height="28" xmlns="http://www.w3.org/2000/svg"><line x1="16" y1="16" x2="165" y2="16" stroke="#94a3b8" stroke-width="1.5"/><polygon points="200,5 212,16 200,27 188,16" fill="#1e3a8a"/><circle cx="176" cy="16" r="3" fill="#3b82f6"/><circle cx="224" cy="16" r="3" fill="#3b82f6"/><line x1="235" y1="16" x2="384" y2="16" stroke="#94a3b8" stroke-width="1.5"/></svg>',
      badgeColor: '#4f46e5',
    },
  ];

  const backgroundAssets: AiGeneratedAsset[] = [
    {
      id: 'local_bg_ivory_formal',
      category: 'backgrounds',
      label: 'ورق عاجي رسمي دافئ',
      description: 'خلفية ورق مريحة للعين ومناسبة للعقود والمذكرات',
      pageBgColor: '#fffdf7',
      borderStyle: 'classic',
      badgeColor: '#b45309',
    },
    {
      id: 'local_bg_ice_executive',
      category: 'backgrounds',
      label: 'ورق أبيض نقي تنفيذي',
      description: 'خلفية بيضاء ساطعة مع إطار رسمي مزدوج',
      pageBgColor: '#ffffff',
      borderStyle: 'double',
      badgeColor: '#1e40af',
    },
    {
      id: 'local_bg_watermark_draft',
      category: 'backgrounds',
      label: 'خلفية مع علامة مائية (مسودة)',
      description: 'خلفية هادئة مزودة بعلامة مائية واضحة للمراجعة',
      pageBgColor: '#f8fafc',
      watermarkText: promptNote || 'نسخة للمراجعة',
      badgeColor: '#475569',
    },
  ];

  const themeAssets: AiGeneratedAsset[] = [
    {
      id: 'local_theme_royal_judicial',
      category: 'themes',
      label: 'نسق قضائي رصين (Amiri + أزرق داكن)',
      description: 'خط أميري وتباين أزرق ملكي مع حدود كلاسيكية متوازنة',
      themeColor: '#1e3a8a',
      fontFamily: 'Amiri',
      pageBgColor: '#ffffff',
      borderStyle: 'classic',
      badgeColor: '#1e3a8a',
      cellBg: isExcel ? '#eff6ff' : undefined,
      cellColor: isExcel ? '#1e3a8a' : undefined,
    },
    {
      id: 'local_theme_modern_cairo',
      category: 'themes',
      label: 'نسق تنفيذي حديث (Cairo + زمردي)',
      description: 'خط القاهرة العصري للتقارير الإدارية وجداول الأعمال',
      themeColor: '#065f46',
      fontFamily: 'Cairo',
      pageBgColor: '#ffffff',
      borderStyle: 'single',
      badgeColor: '#059669',
      cellBg: isExcel ? '#ecfdf5' : undefined,
      cellColor: isExcel ? '#065f46' : undefined,
    },
  ];

  const byCat: Record<string, AiGeneratedAsset[]> = {
    symbols: symbolAssets,
    shapes: shapeAssets,
    images: imageAssets,
    backgrounds: backgroundAssets,
    themes: themeAssets,
  };

  if (category !== 'all' && byCat[category]) {
    return byCat[category];
  }

  return [
    ...symbolAssets.slice(0, 2),
    ...shapeAssets,
    ...imageAssets,
    ...backgroundAssets.slice(0, 2),
    ...themeAssets,
  ];
}

export async function fetchAiGeneratedAssets(params: {
  category?: AiAssetCategory;
  contextText?: string;
  prompt?: string;
  mode?: 'word' | 'excel';
}): Promise<AiGeneratedAsset[]> {
  if (isOfflineModeActive() || Capacitor.isNativePlatform()) {
    return generateLocalOfflineAssets(params);
  }

  try {
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timer = controller && typeof window !== 'undefined' ? window.setTimeout(() => controller.abort(), 8000) : null;
    try {
      const response = await fetch('/api/ai-assets', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(params),
        signal: controller?.signal,
      });

      const data = await response.json().catch(() => ({}));
      if (response.ok && Array.isArray(data?.assets) && data.assets.length > 0) {
        return data.assets as AiGeneratedAsset[];
      }
    } finally {
      if (timer !== null && typeof window !== 'undefined') {
        window.clearTimeout(timer);
      }
    }
  } catch {
    // Seamless offline/local asset generation fallback
  }

  return generateLocalOfflineAssets(params);
}
