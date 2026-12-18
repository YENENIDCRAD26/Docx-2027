export type ExternalAiPlatformId = 'gemini' | 'chatgpt' | 'canva';

export type ExternalAiStyleId = 'legal' | 'formal' | 'eloquent' | 'simplified' | 'concise';

import {
  preserveArabicNumberDirection,
  sanitizeAndNumberParagraphs,
  sanitizeAiPrintHtmlPreservingFont,
} from './arabicNumberDirectionUtils';
import {
  applySmartCanvaKashidaToHtml,
  CanvaKashidaLevel,
  correctArabicNumbersAndAmounts,
  formatHtmlWithPaperLayout,
  stripRandomKashidaAndNormalizeArabic,
  SupportedPaperKey,
  UNIFIED_STUDIO_TYPOGRAPHY_PRESET,
} from './paperDimensions';

export interface ExternalAiPlatformConfig {
  id: ExternalAiPlatformId;
  name: string;
  arabicName: string;
  badgeDot: string;
  url: string;
  roleLabel: string;
  taskGoal: string;
  cardDescription: string;
  ribbonBtnClass: string;
  stripBtnClass: string;
  stripActiveClass: string;
  cardContainerClass: string;
  cardActiveClass: string;
  badgePillClass: string;
}

export const EXTERNAL_AI_PLATFORMS: ExternalAiPlatformConfig[] = [
  {
    id: 'gemini',
    name: 'Gemini',
    arabicName: 'جيمني',
    badgeDot: '🔵',
    url: 'https://gemini.google.com',
    roleLabel: 'الصياغة والتحليل والمراجعة',
    taskGoal: 'الصياغة والتحليل والمراجعة اللغوية والقانونية بدقة عالية وتنظيم الفقرات',
    cardDescription: 'إعداد ومراجعة وتحسين الصياغة والتحليل اللغوي والقانوني مع سياق المستند.',
    ribbonBtnClass: 'text-blue-700 hover:bg-blue-50 border-blue-200',
    stripBtnClass: 'bg-blue-600 hover:bg-blue-700 text-white border-blue-700',
    stripActiveClass: 'ring-2 ring-blue-300 shadow-sm',
    cardContainerClass:
      'border-blue-300 dark:border-blue-800 bg-blue-50/90 dark:bg-blue-950/40 hover:bg-blue-100/90 text-blue-900 dark:text-blue-100',
    cardActiveClass: 'ring-2 ring-blue-500 border-blue-600 shadow-md',
    badgePillClass: 'bg-blue-600/15 text-blue-800 dark:text-blue-200 border-blue-400/40',
  },
  {
    id: 'chatgpt',
    name: 'ChatGPT',
    arabicName: 'جي بي شات',
    badgeDot: '🟢',
    url: 'https://chatgpt.com',
    roleLabel: 'الصياغة والتحليل والمراجعة',
    taskGoal: 'الصياغة والتحليل والمراجعة اللغوية والقانونية بدقة عالية وتنظيم الفقرات',
    cardDescription: 'إعداد ومراجعة وتحسين الصياغة والتحليل اللغوي والقانوني للنص المحدد أو المستند.',
    ribbonBtnClass: 'text-emerald-700 hover:bg-emerald-50 border-emerald-200',
    stripBtnClass: 'bg-emerald-600 hover:bg-emerald-700 text-white border-emerald-700',
    stripActiveClass: 'ring-2 ring-emerald-300 shadow-sm',
    cardContainerClass:
      'border-emerald-300 dark:border-emerald-800 bg-emerald-50/90 dark:bg-emerald-950/40 hover:bg-emerald-100/90 text-emerald-900 dark:text-emerald-100',
    cardActiveClass: 'ring-2 ring-emerald-500 border-emerald-600 shadow-md',
    badgePillClass: 'bg-emerald-600/15 text-emerald-800 dark:text-emerald-200 border-emerald-400/40',
  },
  {
    id: 'canva',
    name: 'Canva',
    arabicName: 'كانفا',
    badgeDot: '🟣',
    url: 'https://canva.link/hx7wcieonbx1021',
    roleLabel: 'التصميم والعرض البصري',
    taskGoal: 'التصميم والعرض البصري الاحترافي وتنسيق المحتوى للطباعة والعرض مع الحفاظ على دقة النص',
    cardDescription: 'تحويل نص المستند وصياغته إلى تصميم وعرض بصري احترافي متكامل عبر Canva.',
    ribbonBtnClass: 'text-purple-700 hover:bg-purple-50 border-purple-200',
    stripBtnClass: 'bg-purple-600 hover:bg-purple-700 text-white border-purple-700',
    stripActiveClass: 'ring-2 ring-purple-300 shadow-sm',
    cardContainerClass:
      'border-purple-300 dark:border-purple-800 bg-purple-50/90 dark:bg-purple-950/40 hover:bg-purple-100/90 text-purple-900 dark:text-purple-100',
    cardActiveClass: 'ring-2 ring-purple-500 border-purple-600 shadow-md',
    badgePillClass: 'bg-purple-600/15 text-purple-800 dark:text-purple-200 border-purple-400/40',
  },
];

export function isExternalAiPlatformId(val?: string): val is ExternalAiPlatformId {
  return val === 'gemini' || val === 'chatgpt' || val === 'canva';
}

export function getExternalAiPlatformConfig(platform: ExternalAiPlatformId): ExternalAiPlatformConfig {
  return EXTERNAL_AI_PLATFORMS.find((p) => p.id === platform) || EXTERNAL_AI_PLATFORMS[0];
}

export function resolveExternalAiStyleLabel(style: ExternalAiStyleId = 'legal'): string {
  switch (style) {
    case 'legal':
      return 'قضائي وقانوني';
    case 'formal':
      return 'رسمي وإداري';
    case 'eloquent':
      return 'فصيح وبليغ';
    case 'simplified':
      return 'مبسط وواضح';
    case 'concise':
      return 'موجز ومباشر';
    default:
      return 'قضائي وقانوني';
  }
}

export interface PrepareExternalAiInput {
  platform: ExternalAiPlatformId;
  selectedText?: string;
  inputText?: string;
  documentText?: string;
  documentTitle?: string;
  style?: ExternalAiStyleId;
}

export interface PreparedExternalAiPayload {
  config: ExternalAiPlatformConfig;
  sourceText: string;
  styleLabel: string;
  formattedPrompt: string;
  statusMessage: string;
}

export function prepareExternalAiPayload({
  platform,
  selectedText = '',
  inputText = '',
  documentText = '',
  documentTitle = '',
  style = 'legal',
}: PrepareExternalAiInput): PreparedExternalAiPayload {
  const config = getExternalAiPlatformConfig(platform);
  const liveSel = typeof window !== 'undefined' ? window.getSelection()?.toString()?.trim() || '' : '';
  const sourceText =
    selectedText.trim() ||
    liveSel ||
    inputText.trim() ||
    documentText.slice(0, 15000).trim();
  const styleLabel = resolveExternalAiStyleLabel(style);
  const titleLine = documentTitle.trim() ? `[المستند: ${documentTitle.trim()}]` : '';
  const layoutDirective =
    platform === 'canva'
      ? '[توجيه التوافق: الحفاظ على اتجاه RTL، محاذاة الترقيم والنقاط في بداية السطر يميناً، وبنية الفقرات المتوافقة مع صفحة A4 دون تضييق للأسطر]'
      : '[توجيه التوافق: الحفاظ على اتجاه RTL وبنية الفقرات والترقيم الدقيق]';

  const formattedPrompt = [
    `[طلب من محرر Word — المنصة: ${config.name} (${config.arabicName})]`,
    `[هدف المهمة (${config.roleLabel}): ${config.taskGoal}]`,
    `[نمط الصياغة: ${styleLabel}]`,
    layoutDirective,
    titleLine,
    '',
    '"""',
    sourceText || 'يرجى إعداد محتوى احترافي متكامل مناسب للمستند النشط.',
    '"""',
  ]
    .filter((line, idx) => idx !== 4 || line !== '')
    .join('\n');

  const statusMessage =
    platform === 'canva'
      ? `تم تجهيز محتوى الحاوية بترقيمه واتجاه RTL وفتحه في نافذة ${config.name} المصغرة داخل المحرر ✓`
      : `تم تجهيز الأمر (${config.roleLabel}) ونسخه وفتح ${config.name} في نافذة مصغرة داخل التطبيق ✓`;

  return {
    config,
    sourceText,
    styleLabel,
    formattedPrompt,
    statusMessage,
  };
}

export function isPreparedExternalPromptWrapper(text: string): boolean {
  return text.trim().startsWith('[طلب من محرر Word — المنصة:');
}

export function launchExternalAiPlatform(
  input: PrepareExternalAiInput & { openNewTab?: boolean }
): PreparedExternalAiPayload {
  const payload = prepareExternalAiPayload(input);

  try {
    if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
      void navigator.clipboard.writeText(payload.formattedPrompt).catch(() => {});
    }
  } catch {
    // Ignore clipboard rejection in restricted contexts
  }

  // يُمنع فتح صفحة أو تبويب خارجي جديد خارج إطار التطبيق؛ يتم الفتح داخل النافذة المصغرة في التطبيق فقط.
  return payload;
}

export interface SavedStudioFormat {
  id: string;
  platform: ExternalAiPlatformId;
  title: string;
  action: string;
  html: string;
  text: string;
  createdAt: number;
  isDefault?: boolean;
}

const STUDIO_FORMATS_STORAGE_PREFIX = 'office_studio_saved_formats_v1_';

function getDefaultStudioFormats(platform: ExternalAiPlatformId): SavedStudioFormat[] {
  const hFont = UNIFIED_STUDIO_TYPOGRAPHY_PRESET.headingFontFamily;
  const bFont = UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily;
  if (platform === 'gemini') {
    return [
      {
        id: 'gemini-default-structured-points',
        platform: 'gemini',
        title: 'تنسيق فقرات وبنود مرقّمة (RTL)',
        action: 'format_paragraphs',
        html:
          `<h2 dir="rtl" style="direction: rtl; text-align: right; font-family: ${hFont}; font-weight: 700; font-size: 14pt; color: #1e3a8a; border-bottom: 1pt solid #dbeafe; padding-bottom: 3pt; margin: 10pt 0 5pt;">الموضوع: مذكرة منظمة ومعتمدة</h2>` +
          `<p dir="rtl" style="direction: rtl; text-align: justify; text-align-last: right; font-family: ${bFont}; color: #0f172a; line-height: 1.6; margin-bottom: 6pt; unicode-bidi: isolate;">مقدمة تمهيدية توضح السياق العام والهدف الرئيسي للموضوع بصياغة واضحة ومترابطة.</p>` +
          `<p dir="rtl" style="direction: rtl; text-align: justify; text-align-last: right; font-family: ${bFont}; color: #0f172a; line-height: 1.6; margin-bottom: 6pt; unicode-bidi: isolate;"><strong style="color: #1e3a8a; font-weight: 700;">أولاً:</strong> عرض الوقائع والبيانات الأساسية بوضوح وإيجاز.</p>` +
          `<p dir="rtl" style="direction: rtl; text-align: justify; text-align-last: right; font-family: ${bFont}; color: #0f172a; line-height: 1.6; margin-bottom: 6pt; unicode-bidi: isolate;"><strong style="color: #1e3a8a; font-weight: 700;">\u20661\u2069 -</strong> التحليل النظامي والإجرائي وفق الضوابط المعتمدة.</p>`,
        text:
          'الموضوع: مذكرة منظمة ومعتمدة\n\n' +
          'مقدمة تمهيدية توضح السياق العام والهدف الرئيسي للموضوع بصياغة واضحة ومترابطة.\n\n' +
          'أولاً: عرض الوقائع والبيانات الأساسية بوضوح وإيجاز.\n\n' +
          '1 - التحليل النظامي والإجرائي وفق الضوابط المعتمدة.',
        createdAt: 1700000000001,
        isDefault: true,
      },
      {
        id: 'gemini-default-bullet-summary',
        platform: 'gemini',
        title: 'نقاط ملخص تنفيذي يمين السطر',
        action: 'summarize',
        html:
          `<h3 dir="rtl" style="direction: rtl; text-align: right; font-family: ${hFont}; font-weight: 700; font-size: 12.5pt; color: #1e293b; margin: 8pt 0 4pt;">الخلاصة التنفيذية</h3>` +
          `<ul dir="rtl" style="direction: rtl; text-align: right; list-style-position: inside; padding-right: 0.9em; margin: 6pt 0; line-height: 1.6;">` +
          `<li dir="rtl" style="direction: rtl; text-align: right; font-family: ${bFont}; color: #0f172a;">المحور الأول: النتيجة الرئيسية والقرار المقترح.</li>` +
          `<li dir="rtl" style="direction: rtl; text-align: right; font-family: ${bFont}; color: #0f172a;">المحور الثاني: الجدول الزمني والتزامات التنفيذ.</li>` +
          `</ul>`,
        text:
          'الخلاصة التنفيذية\n' +
          '• المحور الأول: النتيجة الرئيسية والقرار المقترح.\n' +
          '• المحور الثاني: الجدول الزمني والتزامات التنفيذ.',
        createdAt: 1700000000002,
        isDefault: true,
      },
    ];
  }

  if (platform === 'chatgpt') {
    return [
      {
        id: 'chatgpt-default-formal-letter',
        platform: 'chatgpt',
        title: 'خطاب رسمي منسق مع عناوين',
        action: 'rewrite_formal',
        html:
          `<h2 dir="rtl" style="direction: rtl; text-align: center; font-family: ${hFont}; font-weight: 700; font-size: 14pt; color: #1e3a8a; margin: 10pt 0 5pt;">بسم الله الرحمن الرحيم</h2>` +
          `<h3 dir="rtl" style="direction: rtl; text-align: right; font-family: ${hFont}; font-weight: 700; font-size: 12.5pt; color: #1e293b; margin: 8pt 0 4pt;">الموضوع: خطاب رسمي</h3>` +
          `<p dir="rtl" style="direction: rtl; text-align: justify; text-align-last: right; font-family: ${bFont}; color: #0f172a; line-height: 1.6; margin-bottom: 6pt; unicode-bidi: isolate;">تحية طيبة وبعد، نفيدكم بموافقتنا المبدئية على المقترح المقدم وفق الضوابط والبنود التالية:</p>` +
          `<p dir="rtl" style="direction: rtl; text-align: justify; text-align-last: right; font-family: ${bFont}; color: #0f172a; line-height: 1.6; margin-bottom: 6pt; unicode-bidi: isolate;"><strong style="color: #1e3a8a; font-weight: 700;">\u20661\u2069 -</strong> الالتزام الكامل بالمعايير التنظيمية وجودة المخرجات.</p>` +
          `<p dir="rtl" style="direction: rtl; text-align: justify; text-align-last: right; font-family: ${bFont}; color: #0f172a; line-height: 1.6; margin-bottom: 6pt; unicode-bidi: isolate;"><strong style="color: #1e3a8a; font-weight: 700;">\u20662\u2069 -</strong> رفع التقارير الدورية لمتابعة نسب الإنجاز.</p>`,
        text:
          'بسم الله الرحمن الرحيم\n\n' +
          'الموضوع: خطاب رسمي\n\n' +
          'تحية طيبة وبعد، نفيدكم بموافقتنا المبدئية على المقترح المقدم وفق الضوابط والبنود التالية:\n\n' +
          '1 - الالتزام الكامل بالمعايير التنظيمية وجودة المخرجات.\n\n' +
          '2 - رفع التقارير الدورية لمتابعة نسب الإنجاز.',
        createdAt: 1700000000003,
        isDefault: true,
      },
      {
        id: 'chatgpt-default-comparison-table',
        platform: 'chatgpt',
        title: 'جدول بيانات ومقارنة بعرض الصفحة',
        action: 'create_table',
        html:
          '<h3 dir="rtl" style="direction: rtl; text-align: right; font-weight: bold; font-size: 12.5pt; margin: 8pt 0 4pt;">جدول المتابعة والبيانات</h3>' +
          '<table dir="rtl" style="width: 100%; max-width: 100%; border-collapse: collapse; direction: rtl; margin: 8pt 0; font-size: 11pt;">' +
          '<thead><tr>' +
          '<th style="border: 1px solid #334155; background-color: #f1f5f9; padding: 6pt 8pt; text-align: right; font-weight: bold;">البند</th>' +
          '<th style="border: 1px solid #334155; background-color: #f1f5f9; padding: 6pt 8pt; text-align: right; font-weight: bold;">التفاصيل</th>' +
          '<th style="border: 1px solid #334155; background-color: #f1f5f9; padding: 6pt 8pt; text-align: right; font-weight: bold;">الحالة</th>' +
          '</tr></thead><tbody><tr>' +
          '<td style="border: 1px solid #94a3b8; padding: 6pt 8pt; text-align: right;">البند الأول</td>' +
          '<td style="border: 1px solid #94a3b8; padding: 6pt 8pt; text-align: right;">توصيف العمل والالتزامات</td>' +
          '<td style="border: 1px solid #94a3b8; padding: 6pt 8pt; text-align: right;">معتمد</td>' +
          '</tr></tbody></table>',
        text: 'جدول المتابعة والبيانات\n| البند | التفاصيل | الحالة |\n| --- | --- | --- |\n| البند الأول | توصيف العمل والالتزامات | معتمد |',
        createdAt: 1700000000004,
        isDefault: true,
      },
    ];
  }

  return [
    {
      id: 'canva-default-visual-card',
      platform: 'canva',
      title: 'قالب عرض بصري متوافق مع A4',
      action: 'format_paragraphs',
      html:
        '<h2 dir="rtl" style="direction: rtl; text-align: right; font-weight: bold; font-size: 15pt; color: #1e293b; border-bottom: 2px solid #7c3aed; padding-bottom: 4pt; margin: 8pt 0 8pt;">عنوان العرض البصري الرئيسي</h2>' +
        '<p dir="rtl" style="direction: rtl; text-align: right; line-height: 1.65; margin-bottom: 6pt;">ملخص تعريفي منسق بعرض الصفحة الكامل ومتوافق مع الطباعة وتصدير PDF دون قص أو تضييق.</p>' +
        '<ul dir="rtl" style="direction: rtl; text-align: right; list-style-position: inside; padding-right: 0.9em; margin: 6pt 0; line-height: 1.65;">' +
        '<li dir="rtl" style="direction: rtl; text-align: right;">نقطة عرض أولى واضحة ومرتبة من اليمين.</li>' +
        '<li dir="rtl" style="direction: rtl; text-align: right;">نقطة عرض ثانية متسقة مع أبعاد الورقة.</li>' +
        '</ul>',
      text:
        'عنوان العرض البصري الرئيسي\n' +
        'ملخص تعريفي منسق بعرض الصفحة الكامل ومتوافق مع الطباعة وتصدير PDF دون قص أو تضييق.\n' +
        '• نقطة عرض أولى واضحة ومرتبة من اليمين.\n' +
        '• نقطة عرض ثانية متسقة مع أبعاد الورقة.',
      createdAt: 1700000000005,
      isDefault: true,
    },
    {
      id: 'canva-default-numbered-sections',
      platform: 'canva',
      title: 'أقسام مرقّمة وعناوين بارزة (Canva)',
      action: 'restructure',
      html:
        '<h3 dir="rtl" style="direction: rtl; text-align: right; font-weight: bold; font-size: 13pt; color: #4c1d95; margin: 8pt 0 4pt;">أولاً: الأهداف والمرتكزات</h3>' +
        '<ol dir="rtl" style="direction: rtl; text-align: right; list-style-position: inside; padding-right: 0.9em; margin: 6pt 0; line-height: 1.65;">' +
        '<li dir="rtl" style="direction: rtl; text-align: right;">رفع جودة العرض البصري وتوحيد الهوية.</li>' +
        '<li dir="rtl" style="direction: rtl; text-align: right;">تحسين قابلية القراءة والطباعة على ورق A4.</li>' +
        '</ol>',
      text:
        'أولاً: الأهداف والمرتكزات\n' +
        '1. رفع جودة العرض البصري وتوحيد الهوية.\n' +
        '2. تحسين قابلية القراءة والطباعة على ورق A4.',
      createdAt: 1700000000006,
      isDefault: true,
    },
  ];
}

export function loadStudioSavedFormats(platform: ExternalAiPlatformId): SavedStudioFormat[] {
  const defaults = getDefaultStudioFormats(platform);
  if (typeof window === 'undefined' || !window.localStorage) {
    return defaults;
  }
  try {
    const raw = window.localStorage.getItem(`${STUDIO_FORMATS_STORAGE_PREFIX}${platform}`);
    if (!raw) {
      window.localStorage.setItem(`${STUDIO_FORMATS_STORAGE_PREFIX}${platform}`, JSON.stringify(defaults));
      return defaults;
    }
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed) || parsed.length === 0) {
      return defaults;
    }
    return parsed.filter(
      (item): item is SavedStudioFormat =>
        Boolean(item && typeof item.id === 'string' && typeof item.title === 'string' && (item.html || item.text))
    );
  } catch {
    return defaults;
  }
}

export function saveStudioFormat(
  platform: ExternalAiPlatformId,
  item: Omit<SavedStudioFormat, 'id' | 'platform' | 'createdAt'>
): SavedStudioFormat[] {
  const existing = loadStudioSavedFormats(platform);
  const newEntry: SavedStudioFormat = {
    ...item,
    id: `${platform}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    platform,
    html: sanitizeAiPrintHtmlPreservingFont(item.html),
    text: preserveArabicNumberDirection(item.text || item.html.replace(/<[^>]+>/g, ' ').trim()),
    createdAt: Date.now(),
    isDefault: false,
  };
  const next = [newEntry, ...existing].slice(0, 24);
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(`${STUDIO_FORMATS_STORAGE_PREFIX}${platform}`, JSON.stringify(next));
    }
  } catch {
    // Ignore storage quota errors
  }
  return next;
}

export function deleteStudioFormat(platform: ExternalAiPlatformId, id: string): SavedStudioFormat[] {
  const existing = loadStudioSavedFormats(platform);
  const next = existing.filter((item) => item.id !== id);
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(`${STUDIO_FORMATS_STORAGE_PREFIX}${platform}`, JSON.stringify(next));
    }
  } catch {
    // Ignore storage quota errors
  }
  return next;
}

/**
 * تطبيق ميزة Canva الذكية: «كشيدة لملء السطر» بثلاث درجات (منخفض / متوسط / ممتلئ)
 * مع عزل كل فقرة مستقلّةً وتطبيق الحزمة الموحدة والاستثناءات التلقائية.
 */
export function applyCanvaSmartKashidaFormatting(
  rawInput: string,
  level: CanvaKashidaLevel = 'medium',
  paperSize?: SupportedPaperKey,
  lineSpacing: number = UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.lineSpacing,
  extraOptions?: {
    orientation?: 'portrait' | 'landscape';
    margins?: string;
    customMargins?: { top?: number; bottom?: number; left?: number; right?: number };
    fontSize?: number;
    fontFamily?: string;
    adaptiveConfig?: import('./paperDimensions').AdaptiveKashidaConfig;
  }
): {
  resultText: string;
  resultHtml: string;
  note: string;
  stretchedParagraphs: number;
  reducedCount: number;
  boostedCount: number;
} {
  const kashidaRes = applySmartCanvaKashidaToHtml(rawInput, {
    level,
    paperSize,
    lineSpacing,
    orientation: extraOptions?.orientation,
    margins: extraOptions?.margins,
    customMargins: extraOptions?.customMargins,
    fontSize: extraOptions?.fontSize,
    fontFamily: extraOptions?.fontFamily,
    adaptiveConfig: extraOptions?.adaptiveConfig,
  });
  const levelLabel = level === 'low' ? 'منخفض' : level === 'high' ? 'ممتلئ' : 'متوسط';
  const largePct = Math.round(kashidaRes.configUsed.largeGapThreshold * 100);
  const medPct = Math.round(kashidaRes.configUsed.mediumGapThreshold * 100);
  const invLabel = kashidaRes.configUsed.invertThresholds ? ' — وضع العتبات المعكوسة' : '';
  return {
    resultText: kashidaRes.text,
    resultHtml: kashidaRes.html,
    stretchedParagraphs: kashidaRes.stretchedParagraphs,
    reducedCount: kashidaRes.reducedCount,
    boostedCount: kashidaRes.boostedCount,
    note: `تم تطبيق «كشيدة لملء السطر (${levelLabel})» على ${kashidaRes.stretchedParagraphs} فقرة معزولة (تقليص ≥${largePct}%: ${kashidaRes.reducedCount} | موازنة ≥${medPct}%: ${kashidaRes.boostedCount}${invLabel}) عبر Canva ✓`,
  };
}

/**
 * Enhanced Offline AI Studio Processing with Arabic Number Directionality,
 * Hierarchical Numbering Protection, Unified Typography Preset, and Canva Smart Kashida.
 */
export function applyOfflineStudioFormatting(
  platform: ExternalAiPlatformId,
  rawText: string,
  action: string,
  options?: {
    kashidaLevel?: CanvaKashidaLevel;
    paperSize?: SupportedPaperKey;
    lineSpacing?: number;
    orientation?: 'portrait' | 'landscape';
    margins?: string;
    customMargins?: { top?: number; bottom?: number; left?: number; right?: number };
    fontSize?: number;
    fontFamily?: string;
    adaptiveConfig?: import('./paperDimensions').AdaptiveKashidaConfig;
  }
): { resultText: string; resultHtml: string; note: string } {
  const config = getExternalAiPlatformConfig(platform);

  // Canva Smart Line-Fill Kashida (منخفض / متوسط / ممتلئ)
  if (action === 'kashida_fill' || action === 'kashida_low' || action === 'kashida_medium' || action === 'kashida_high') {
    const level: CanvaKashidaLevel =
      action === 'kashida_low'
        ? 'low'
        : action === 'kashida_high'
        ? 'high'
        : options?.kashidaLevel || 'medium';
    const res = applyCanvaSmartKashidaFormatting(
      rawText,
      level,
      options?.paperSize,
      options?.lineSpacing || UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.lineSpacing,
      {
        orientation: options?.orientation,
        margins: options?.margins,
        customMargins: options?.customMargins,
        fontSize: options?.fontSize,
        fontFamily: options?.fontFamily,
        adaptiveConfig: options?.adaptiveConfig,
      }
    );
    return {
      resultText: res.resultText,
      resultHtml: res.resultHtml,
      note: res.note,
    };
  }

  const kashidaCleaned = stripRandomKashidaAndNormalizeArabic(rawText || '');
  const normalizedLines = kashidaCleaned
    .replace(/\r\n?/g, '\n')
    .split('\n')
    .map((line) => line.replace(/[ \t]{2,}/g, ' ').trim())
    .filter((line, idx, arr) => !(line === '' && arr[idx - 1] === ''));

  const escapeHtml = (s: string) =>
    preserveArabicNumberDirection(
      s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    );

  const nonEmptyLines = normalizedLines.filter(Boolean);
  if (nonEmptyLines.length === 0) {
    return { resultText: '', resultHtml: '', note: '' };
  }

  // Number & Amount Correction mode
  if (action === 'correct_numbers') {
    const corr = correctArabicNumbersAndAmounts(kashidaCleaned);
    return {
      resultText: corr.text,
      resultHtml: corr.html,
      note: `تم تصحيح وتنسيق الأرقام والمبالغ المالية والترقيم (${corr.correctionsCount} تعديل) محلياً عبر استديو ${config.name} ✓`,
    };
  }

  // Multi-column layout mode
  if (action === 'columns') {
    const colFormatted = formatHtmlWithPaperLayout(kashidaCleaned, {
      alignment: 'justify',
      columnCount: 2,
      lineSpacing: options?.lineSpacing || 1.6,
      paperSize: options?.paperSize,
      applyUnifiedPreset: true,
    });
    return {
      resultText: preserveArabicNumberDirection(colFormatted.text),
      resultHtml: colFormatted.html,
      note: `تم تنسيق النص بنظام الأعمدة المتوازنة وفق الحزمة الموحدة عبر استديو ${config.name} ✓`,
    };
  }

  // Table conversion mode when requested offline
  if (action === 'create_table') {
    const rows = nonEmptyLines.map((line) =>
      line.includes('|')
        ? line.replace(/^\|/, '').replace(/\|$/, '').split('|').map((c) => c.trim())
        : line.includes(':')
        ? line.split(':').map((c) => c.trim())
        : [line]
    );
    const colCount = Math.max(2, ...rows.map((r) => r.length));
    const headRow = rows[0] || ['البند', 'التفاصيل'];
    while (headRow.length < colCount) headRow.push(`عمود ${headRow.length + 1}`);
    const bodyRows = rows.length > 1 ? rows.slice(1) : [headRow];

    const thead = `<tr>${headRow
      .map(
        (c) =>
          `<th style="border: 1px solid #cbd5e1; background-color: #f1f5f9; padding: 6pt 8pt; text-align: right; unicode-bidi: isolate; font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.headingFontFamily}; font-weight: 700; color: #0f172a;">${escapeHtml(c)}</th>`
      )
      .join('')}</tr>`;
    const tbody = bodyRows
      .map((r) => {
        const cells = [...r];
        while (cells.length < colCount) cells.push('—');
        return `<tr>${cells
          .map(
            (c) =>
              `<td style="border: 1px solid #cbd5e1; padding: 6pt 8pt; text-align: right; unicode-bidi: isolate; font-family: ${UNIFIED_STUDIO_TYPOGRAPHY_PRESET.bodyFontFamily}; color: #0f172a;">${escapeHtml(c)}</td>`
          )
          .join('')}</tr>`;
      })
      .join('');

    const html = `<table dir="rtl" style="width: 100%; max-width: 100%; border-collapse: collapse; direction: rtl; unicode-bidi: isolate; margin: 8pt 0; font-size: 11pt;"><thead>${thead}</thead><tbody>${tbody}</tbody></table>`;
    const text = preserveArabicNumberDirection(nonEmptyLines.join('\n\n'));
    return {
      resultText: text,
      resultHtml: html,
      note: `تم تنسيق الجدول بالحزمة الموحدة عبر استديو ${config.name} (اتجاه الأرقام العربية والتنظيم الرسمي) ✓`,
    };
  }

  // تطبيق الحزمة الافتراضية الموحدة مع عزل الفقرات وحماية الترقيم الهرمي
  if (action === 'format_paragraphs' || action === 'enhance_text' || action === 'proofread' || action === 'suggest_layout') {
    const unified = formatHtmlWithPaperLayout(kashidaCleaned, {
      alignment: 'justify',
      lineSpacing: options?.lineSpacing || UNIFIED_STUDIO_TYPOGRAPHY_PRESET.paragraph.lineSpacing,
      paperSize: options?.paperSize,
      applyUnifiedPreset: true,
    });
    return {
      resultText: stripRandomKashidaAndNormalizeArabic(preserveArabicNumberDirection(unified.text)),
      resultHtml: unified.html,
      note: `تم تطبيق الحزمة الافتراضية الموحدة وعزل الفقرات وحماية الترقيم الهرمي عبر استديو ${config.name} ✓`,
    };
  }

  const structured = sanitizeAndNumberParagraphs(nonEmptyLines);
  return {
    resultText: stripRandomKashidaAndNormalizeArabic(preserveArabicNumberDirection(structured.text)),
    resultHtml: stripRandomKashidaAndNormalizeArabic(structured.html),
    note: `تم تنسيق المحتوى بالحزمة الموحدة وعزل الفقرات بدقة عبر استديو ${config.name} ✓`,
  };
}

export interface StudioQuotaDefaults {
  totalCredits: number;
  durationMinutes: number;
  totalSeconds: number;
}

export const STUDIO_QUOTA_DEFAULTS: Record<ExternalAiPlatformId, StudioQuotaDefaults> = {
  gemini: { totalCredits: 60, durationMinutes: 90, totalSeconds: 90 * 60 },
  chatgpt: { totalCredits: 50, durationMinutes: 75, totalSeconds: 75 * 60 },
  canva: { totalCredits: 40, durationMinutes: 60, totalSeconds: 60 * 60 },
};

export interface StudioQuotaState {
  platform: ExternalAiPlatformId;
  gmailAccount: string;
  recentGmails: string[];
  totalCredits: number;
  remainingCredits: number;
  completedTasks?: number;
  producedWords?: number;
  totalSeconds: number;
  remainingSeconds: number;
  isPaused: boolean;
  started: boolean;
  resetAt: number | null;
  lastRenewalDate: string;
  lastRenewedAt: number;
  nextRenewalAt: number;
  updatedAt: number;
}

const STUDIO_QUOTA_STORAGE_PREFIX = 'office_studio_quota_v1_';
const DAY_DURATION_MS = 24 * 60 * 60 * 1000;

export function getStudioQuotaStorageKey(platform: ExternalAiPlatformId): string {
  return `${STUDIO_QUOTA_STORAGE_PREFIX}${platform}`;
}

export function getLocalDayKey(now: Date = new Date()): string {
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, '0');
  const day = String(now.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

export function getNextDailyRenewalTimestamp(now: Date = new Date()): number {
  const nextMidnight = new Date(
    now.getFullYear(),
    now.getMonth(),
    now.getDate() + 1,
    0,
    0,
    0,
    0
  ).getTime();
  return Math.min(nextMidnight, now.getTime() + DAY_DURATION_MS);
}

export function createDefaultStudioQuotaState(
  platform: ExternalAiPlatformId,
  gmailAccount: string = '',
  recentGmails: string[] = []
): StudioQuotaState {
  const defaults = STUDIO_QUOTA_DEFAULTS[platform];
  const now = new Date();
  const nowMs = now.getTime();
  return {
    platform,
    gmailAccount,
    recentGmails,
    totalCredits: defaults.totalCredits,
    remainingCredits: defaults.totalCredits,
    completedTasks: 0,
    producedWords: 0,
    totalSeconds: defaults.totalSeconds,
    remainingSeconds: defaults.totalSeconds,
    isPaused: true,
    started: false,
    resetAt: null,
    lastRenewalDate: getLocalDayKey(now),
    lastRenewedAt: nowMs,
    nextRenewalAt: getNextDailyRenewalTimestamp(now),
    updatedAt: nowMs,
  };
}

export function saveStudioQuotaState(
  platform: ExternalAiPlatformId,
  state: StudioQuotaState
): StudioQuotaState {
  const next: StudioQuotaState = {
    ...state,
    platform,
    updatedAt: Date.now(),
  };
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(getStudioQuotaStorageKey(platform), JSON.stringify(next));
    }
  } catch {
    // Ignore localStorage quota errors
  }
  return next;
}

export function needsDailyQuotaRenewal(
  state: Pick<StudioQuotaState, 'lastRenewalDate' | 'lastRenewedAt' | 'nextRenewalAt'>,
  now: Date = new Date()
): boolean {
  const todayKey = getLocalDayKey(now);
  const nowMs = now.getTime();
  if (!state.lastRenewalDate || state.lastRenewalDate !== todayKey) {
    return true;
  }
  if (typeof state.nextRenewalAt === 'number' && Number.isFinite(state.nextRenewalAt) && nowMs >= state.nextRenewalAt) {
    return true;
  }
  if (
    typeof state.lastRenewedAt === 'number' &&
    Number.isFinite(state.lastRenewedAt) &&
    nowMs - state.lastRenewedAt >= DAY_DURATION_MS
  ) {
    return true;
  }
  return false;
}

export function renewStudioDailyQuota(
  platform: ExternalAiPlatformId,
  baseState?: Partial<StudioQuotaState>,
  preserveRunningState: boolean = false
): StudioQuotaState {
  const defaults = STUDIO_QUOTA_DEFAULTS[platform];
  const now = new Date();
  const nowMs = now.getTime();
  const isPaused = preserveRunningState && baseState?.isPaused === false ? false : true;
  return saveStudioQuotaState(platform, {
    platform,
    gmailAccount: typeof baseState?.gmailAccount === 'string' ? baseState.gmailAccount : '',
    recentGmails: Array.isArray(baseState?.recentGmails) ? baseState.recentGmails : [],
    totalCredits: defaults.totalCredits,
    remainingCredits: defaults.totalCredits,
    completedTasks: 0,
    producedWords: 0,
    totalSeconds: defaults.totalSeconds,
    remainingSeconds: defaults.totalSeconds,
    isPaused,
    started: preserveRunningState ? Boolean(baseState?.started) : false,
    resetAt: null,
    lastRenewalDate: getLocalDayKey(now),
    lastRenewedAt: nowMs,
    nextRenewalAt: getNextDailyRenewalTimestamp(now),
    updatedAt: nowMs,
  });
}

export function loadStudioQuotaState(platform: ExternalAiPlatformId): StudioQuotaState {
  const defaults = STUDIO_QUOTA_DEFAULTS[platform];
  const fallback = createDefaultStudioQuotaState(platform);
  if (typeof window === 'undefined' || !window.localStorage) {
    return fallback;
  }
  try {
    const raw = window.localStorage.getItem(getStudioQuotaStorageKey(platform));
    if (!raw) {
      return saveStudioQuotaState(platform, fallback);
    }
    const parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object') {
      return saveStudioQuotaState(platform, fallback);
    }

    const gmailAccount = typeof parsed.gmailAccount === 'string' ? parsed.gmailAccount.trim() : '';
    const recentGmails = Array.isArray(parsed.recentGmails)
      ? parsed.recentGmails.filter((x: unknown): x is string => typeof x === 'string' && x.includes('@')).slice(0, 5)
      : [];

    const now = new Date();
    const todayKey = getLocalDayKey(now);
    const parsedLastRenewalDate =
      typeof parsed.lastRenewalDate === 'string' ? parsed.lastRenewalDate : '';
    const parsedLastRenewedAt =
      typeof parsed.lastRenewedAt === 'number' && Number.isFinite(parsed.lastRenewedAt)
        ? parsed.lastRenewedAt
        : 0;
    const parsedNextRenewalAt =
      typeof parsed.nextRenewalAt === 'number' && Number.isFinite(parsed.nextRenewalAt)
        ? parsed.nextRenewalAt
        : 0;

    const upgradedFromLegacyLimits =
      parsed.totalCredits !== defaults.totalCredits || parsed.totalSeconds !== defaults.totalSeconds;
    if (
      upgradedFromLegacyLimits ||
      needsDailyQuotaRenewal({
        lastRenewalDate: parsedLastRenewalDate,
        lastRenewedAt: parsedLastRenewedAt,
        nextRenewalAt: parsedNextRenewalAt,
      }, now)
    ) {
      return renewStudioDailyQuota(
        platform,
        {
          gmailAccount,
          recentGmails,
          isPaused: typeof parsed.isPaused === 'boolean' ? parsed.isPaused : true,
          started: Boolean(parsed.started),
        },
        true
      );
    }

    const remainingCredits =
      typeof parsed.remainingCredits === 'number' && Number.isFinite(parsed.remainingCredits)
        ? Math.max(0, Math.min(defaults.totalCredits, Math.floor(parsed.remainingCredits)))
        : defaults.totalCredits;
    const completedTasks =
      typeof parsed.completedTasks === 'number' && Number.isFinite(parsed.completedTasks)
        ? Math.max(0, Math.floor(parsed.completedTasks))
        : Math.max(0, defaults.totalCredits - remainingCredits);
    const producedWords =
      typeof parsed.producedWords === 'number' && Number.isFinite(parsed.producedWords)
        ? Math.max(0, Math.floor(parsed.producedWords))
        : 0;

    return {
      platform,
      gmailAccount,
      recentGmails,
      totalCredits: defaults.totalCredits,
      remainingCredits,
      completedTasks,
      producedWords,
      totalSeconds: defaults.totalSeconds,
      remainingSeconds: defaults.totalSeconds,
      isPaused: typeof parsed.isPaused === 'boolean' ? parsed.isPaused : false,
      started: Boolean(parsed.started),
      resetAt: null,
      lastRenewalDate: parsedLastRenewalDate || todayKey,
      lastRenewedAt: parsedLastRenewedAt || now.getTime(),
      nextRenewalAt: parsedNextRenewalAt || getNextDailyRenewalTimestamp(now),
      updatedAt: typeof parsed.updatedAt === 'number' ? parsed.updatedAt : now.getTime(),
    };
  } catch {
    return saveStudioQuotaState(platform, fallback);
  }
}

export function isStudioQuotaExhausted(state: StudioQuotaState): boolean {
  // رصيد الإنتاج الفعلي المنجز فقط (لا يُحتسب بالوقت)
  return state.remainingCredits <= 0;
}

export function activateStudioQuotaTimer(platform: ExternalAiPlatformId): StudioQuotaState {
  const current = loadStudioQuotaState(platform);
  return saveStudioQuotaState(platform, {
    ...current,
    started: true,
    isPaused: isStudioQuotaExhausted(current),
    resetAt: null,
  });
}

export function pauseStudioQuotaTimer(
  platform: ExternalAiPlatformId,
  _overrideRemainingSeconds?: number
): StudioQuotaState {
  const current = loadStudioQuotaState(platform);
  return saveStudioQuotaState(platform, {
    ...current,
    isPaused: true,
    resetAt: null,
  });
}

export function tickStudioQuotaTimer(platform: ExternalAiPlatformId): StudioQuotaState {
  // احتساب الرصيد يعتمد على الإنتاج الفعلي المنجز لا على الوقت المنقضي
  return loadStudioQuotaState(platform);
}

export function consumeStudioCredit(
  platform: ExternalAiPlatformId,
  producedWordsCount: number = 0
): {
  allowed: boolean;
  state: StudioQuotaState;
} {
  const current = loadStudioQuotaState(platform);
  if (isStudioQuotaExhausted(current)) {
    const paused = saveStudioQuotaState(platform, {
      ...current,
      isPaused: true,
      resetAt: null,
    });
    return { allowed: false, state: paused };
  }
  const nextCredits = Math.max(0, current.remainingCredits - 1);
  const exhaustedNow = nextCredits <= 0;
  const next = saveStudioQuotaState(platform, {
    ...current,
    started: true,
    remainingCredits: nextCredits,
    completedTasks: (current.completedTasks || 0) + 1,
    producedWords: (current.producedWords || 0) + Math.max(0, Math.floor(producedWordsCount || 0)),
    isPaused: exhaustedNow,
    resetAt: null,
  });
  return { allowed: true, state: next };
}

export function switchStudioGmailAndResetQuota(
  platform: ExternalAiPlatformId,
  newGmail: string
): { ok: boolean; error?: string; state: StudioQuotaState } {
  const cleanGmail = (newGmail || '').trim().toLowerCase();
  const current = loadStudioQuotaState(platform);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanGmail)) {
    return {
      ok: false,
      error: 'يرجى إدخال بريد Gmail صالح (مثال: name@gmail.com).',
      state: current,
    };
  }
  const defaults = STUDIO_QUOTA_DEFAULTS[platform];
  const recentGmails = [
    cleanGmail,
    ...current.recentGmails.filter((g) => g.toLowerCase() !== cleanGmail),
  ].slice(0, 5);
  const now = new Date();
  const nowMs = now.getTime();

  const resetState = saveStudioQuotaState(platform, {
    platform,
    gmailAccount: cleanGmail,
    recentGmails,
    totalCredits: defaults.totalCredits,
    remainingCredits: defaults.totalCredits,
    completedTasks: 0,
    producedWords: 0,
    totalSeconds: defaults.totalSeconds,
    remainingSeconds: defaults.totalSeconds,
    isPaused: false,
    started: true,
    resetAt: null,
    lastRenewalDate: getLocalDayKey(now),
    lastRenewedAt: nowMs,
    nextRenewalAt: getNextDailyRenewalTimestamp(now),
    updatedAt: nowMs,
  });

  return { ok: true, state: resetState };
}

export function formatStudioCountdown(totalSec: number): {
  minutes: string;
  seconds: string;
  formatted: string;
} {
  const safe = Math.max(0, Math.floor(totalSec || 0));
  const mins = Math.floor(safe / 60);
  const secs = safe % 60;
  const minutes = String(mins).padStart(2, '0');
  const seconds = String(secs).padStart(2, '0');
  return {
    minutes,
    seconds,
    formatted: `${minutes}:${seconds}`,
  };
}

export function formatTimeUntilNextRenewal(
  nextRenewalAt: number,
  nowMs: number = Date.now()
): {
  hours: string;
  minutes: string;
  seconds: string;
  compactLabel: string;
  fullLabel: string;
} {
  const diffSeconds = Math.max(0, Math.floor((nextRenewalAt - nowMs) / 1000));
  const hrs = Math.floor(diffSeconds / 3600);
  const mins = Math.floor((diffSeconds % 3600) / 60);
  const secs = diffSeconds % 60;
  const hours = String(hrs).padStart(2, '0');
  const minutes = String(mins).padStart(2, '0');
  const seconds = String(secs).padStart(2, '0');
  return {
    hours,
    minutes,
    seconds,
    compactLabel: hrs > 0 ? `${hrs}س ${mins}د` : `${mins}د ${secs}ث`,
    fullLabel: `${hours}:${minutes}:${seconds}`,
  };
}

export type StudioTargetScope = 'paragraph' | 'selection' | 'currentPage' | 'allPages';

export const STUDIO_TARGET_SCOPES: ReadonlyArray<{
  id: StudioTargetScope;
  label: string;
  description: string;
}> = [
  {
    id: 'paragraph',
    label: 'الفقرة المحددة',
    description: 'جلب الفقرة النشطة التي يقف فيها المؤشر وتطبيق التنسيق عليها مباشرة دون المساس ببقية الصفحة',
  },
  {
    id: 'selection',
    label: 'النص المحدد',
    description: 'جلب النص المظلل فقط داخل الصفحة وتطبيق التنسيق عليه بدقة دون تغيير بقية الصفحة',
  },
  {
    id: 'currentPage',
    label: 'الصفحة الحالية',
    description: 'جلب محتوى الصفحة النشطة التي يقف فيها المؤشر وتطبيق النتيجة عليها فقط',
  },
  {
    id: 'allPages',
    label: 'كل المستند',
    description: 'جلب محتوى جميع صفحات المستند بالترتيب وتطبيق النتيجة على كامل المستند مع إعادة التوزيع',
  },
];

const STUDIO_SCOPE_STORAGE_PREFIX = 'office_studio_scope_v1_';

export function getStudioScopeStorageKey(platform: ExternalAiPlatformId): string {
  return `${STUDIO_SCOPE_STORAGE_PREFIX}${platform}`;
}

export function hasSavedStudioTargetScope(platform: ExternalAiPlatformId): boolean {
  if (typeof window === 'undefined' || !window.localStorage) return false;
  try {
    const raw = window.localStorage.getItem(getStudioScopeStorageKey(platform));
    return raw === 'paragraph' || raw === 'selection' || raw === 'currentPage' || raw === 'allPages';
  } catch {
    return false;
  }
}

export function loadStudioTargetScope(
  platform: ExternalAiPlatformId,
  fallback: StudioTargetScope = 'paragraph'
): StudioTargetScope {
  if (typeof window === 'undefined' || !window.localStorage) return fallback;
  try {
    const raw = window.localStorage.getItem(getStudioScopeStorageKey(platform));
    if (raw === 'paragraph' || raw === 'selection' || raw === 'currentPage' || raw === 'allPages') {
      return raw;
    }
  } catch {
    // Ignore storage read error
  }
  return fallback;
}

export function saveStudioTargetScope(
  platform: ExternalAiPlatformId,
  scope: StudioTargetScope
): StudioTargetScope {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(getStudioScopeStorageKey(platform), scope);
    }
  } catch {
    // Ignore storage write error
  }
  return scope;
}
