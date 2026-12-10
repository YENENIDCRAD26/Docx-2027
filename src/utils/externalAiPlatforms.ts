export type ExternalAiPlatformId = 'gemini' | 'chatgpt' | 'canva';

export type ExternalAiStyleId = 'legal' | 'formal' | 'eloquent' | 'simplified' | 'concise';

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
    liveSel ||
    selectedText.trim() ||
    inputText.trim() ||
    documentText.slice(0, 15000).trim();
  const styleLabel = resolveExternalAiStyleLabel(style);
  const titleLine = documentTitle.trim() ? `[المستند: ${documentTitle.trim()}]` : '';

  const formattedPrompt = [
    `[طلب من محرر Word — المنصة: ${config.name} (${config.arabicName})]`,
    `[هدف المهمة (${config.roleLabel}): ${config.taskGoal}]`,
    `[نمط الصياغة: ${styleLabel}]`,
    titleLine,
    '',
    '"""',
    sourceText || 'يرجى إعداد محتوى احترافي متكامل مناسب للمستند النشط.',
    '"""',
  ]
    .filter((line, idx) => idx !== 3 || line !== '')
    .join('\n');

  const statusMessage = `تم تجهيز الأمر (${config.roleLabel}) ونسخه وفتح ${config.name} في نافذة مصغرة داخل التطبيق ✓`;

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
