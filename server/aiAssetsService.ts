import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';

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

export interface GenerateAiAssetsParams {
  category?: AiAssetCategory;
  contextText?: string;
  prompt?: string;
  mode?: 'word' | 'excel';
}

const VALID_CATEGORIES = new Set(['symbols', 'shapes', 'images', 'backgrounds', 'themes']);

function sanitizeHtmlOrSvg(raw: string | undefined): string | undefined {
  if (!raw || typeof raw !== 'string') return undefined;
  return raw
    .replace(/<script[\s\S]*?>[\s\S]*?<\/script>/gi, '')
    .replace(/<iframe[\s\S]*?>[\s\S]*?<\/iframe>/gi, '')
    .replace(/\son[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/javascript:/gi, '')
    .trim();
}

function getAiClient(): GoogleGenAI {
  const rawApiKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || '').trim();
  const apiKey = rawApiKey && rawApiKey !== 'MY_GEMINI_API_KEY' ? rawApiKey : '';
  if (!apiKey) {
    const err = new Error('مفتاح Gemini API غير مهيأ. يرجى التحقق من Settings > Secrets.');
    (err as any).statusCode = 503;
    throw err;
  }

  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

function getFallbackAssets(category: AiAssetCategory, mode: 'word' | 'excel'): AiGeneratedAsset[] {
  const allFallback: AiGeneratedAsset[] = [
    {
      id: 'fallback_symbol_1',
      category: 'symbols',
      label: 'ميزان العدالة (⚖️)',
      description: 'رمز العدالة القضائي الرسمي للإدراج الفوري في المذكرات.',
      htmlContent: '<span style="font-size:16pt; color:#1d4ed8; font-weight:bold;">⚖️</span>',
      badgeColor: '#2563eb',
      cellValue: '⚖️ عدالة',
    },
    {
      id: 'fallback_symbol_2',
      category: 'symbols',
      label: 'مادة قانونية (§)',
      description: 'رمز الإشارة إلى المواد القانونية واللوائح التنفيذية.',
      htmlContent: '<span style="font-weight:bold; color:#b91c1c;">المادة (§): </span>',
      badgeColor: '#dc2626',
      cellValue: 'المادة (§)',
    },
    {
      id: 'fallback_shape_1',
      category: 'shapes',
      label: 'صندوق تنبيه قانوني',
      description: 'صندوق إطار ملون للتنبيهات والأحكام القضائية الهامة.',
      htmlContent: '<div style="background:#eff6ff; border-right:4px solid #2563eb; padding:10px 14px; margin:10px 0; border-radius:4px; font-weight:bold; color:#1e40af;">تنبيه قضائي هام: يُعتبر هذا المستند سنداً تنفيذياً معتمداً.</div>',
      badgeColor: '#3b82f6',
      cellValue: 'تنبيه قضائي',
      cellBg: '#eff6ff',
      cellColor: '#1e40af',
    },
    {
      id: 'fallback_image_1',
      category: 'images',
      label: 'ختم شعار العدالة SVG',
      description: 'شعار رسم توضيحي عدلي بصيغة SVG عالية الدقة.',
      svgMarkup: '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 100"><rect width="200" height="100" rx="8" fill="#1e3a8a"/><text x="100" y="45" font-family="serif" font-size="16" fill="#ffffff" text-anchor="middle" font-weight="bold">محكمة الاستئناف</text><text x="100" y="72" font-family="sans-serif" font-size="11" fill="#93c5fd" text-anchor="middle">الجمهورية اليمنية - الدائرة القضائية</text></svg>',
      badgeColor: '#1d4ed8',
    },
    {
      id: 'fallback_bg_1',
      category: 'backgrounds',
      label: 'خلفية كريمي مستندات',
      description: 'خلفية صفحة هادئة ومريحة للعين للمستندات الرسمية.',
      pageBgColor: '#fdfbf7',
      watermarkText: 'سند رسمي معتمد',
      badgeColor: '#d97706',
      cellBg: '#fdfbf7',
    },
    {
      id: 'fallback_theme_1',
      category: 'themes',
      label: 'سمة المحاكم القانونية',
      description: 'خط أميري أصيل مع أزرق ملكي وإطار قضائي رسمي.',
      fontFamily: "'Amiri', serif",
      themeColor: '#1e3a8a',
      pageBgColor: '#ffffff',
      borderStyle: 'court',
      badgeColor: '#1e3a8a',
      cellBg: '#1e3a8a',
      cellColor: '#ffffff',
    },
  ];

  if (category === 'all') {
    return allFallback;
  }
  return allFallback.filter((a) => a.category === category);
}

async function withRetry<T>(fn: () => Promise<T>, maxAttempts = 2): Promise<T> {
  let lastError: unknown;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      return await fn();
    } catch (err: any) {
      lastError = err;
      const status = err?.status || err?.statusCode || 0;
      const isRetryable = status === 429 || status >= 500 || status === 0;
      if (!isRetryable || attempt === maxAttempts) {
        throw err;
      }
      await new Promise((r) => setTimeout(r, 400 * attempt));
    }
  }
  throw lastError;
}

export async function generateAiAssets(params: GenerateAiAssetsParams): Promise<AiGeneratedAsset[]> {
  const category = params.category || 'all';
  const mode = params.mode === 'excel' ? 'excel' : 'word';

  try {
    const ai = getAiClient();
    const contextSnippet = (params.contextText || '').trim().slice(0, 600);
    const customPrompt = (params.prompt || '').trim().slice(0, 300);

    const categoryFocus =
      category === 'all'
        ? 'ولّد مجموعة متوازنة مكونة من 6 عناصر تغطي: الرموز القضائية (symbols)، الأشكال الذكية التوضيحية (shapes)، الصور والشارات الرسومية SVG (images)، خلفيات الصفحات الهادئة (backgrounds)، والسمات والأنماط القانونية المتكاملة (themes).'
        : `ولّد 5 عناصر متنوعة ومبتكرة حصراً من فئة (${category}).`;

    const modeHint =
      mode === 'excel'
        ? 'السياق الحالي هو معالج جداول البيانات (Excel). للرموز والأشكال قدّم نصوصاً أو شارات خلوية واضحة في cellValue/cellBg/cellColor، وللصور قدّم svgMarkup رسومي واضح، وللسمات قدّم ألوان خلايا ورؤوس جداول احترافية.'
        : 'السياق الحالي هو محرر المستندات القانونية والإدارية (Word). اجعل htmlContent متوافقاً مع RTL وcontentEditable وبألوان واضحة وخطوط عربية أنيقة بدون <script>.';

    const userPrompt = `
${categoryFocus}
${modeHint}
${contextSnippet ? `\nمقتطف من المستند الحالي للاستلهام:\n"""${contextSnippet}"""` : ''}
${customPrompt ? `\nطلب المستخدم المحدد: "${customPrompt}"` : ''}

تأكد من:
1. كتابة label قصيراً ومباشراً بالعربية (2 إلى 4 كلمات) ليناسب العرض كزر سريع في السطر الثاني من شريط الإدراج.
2. لفئة "symbols": وفّر htmlContent يحتوي رمزاً قضائياً أو ختماً رسمياً أو مادة قانونية بتصميم CSS مضمن (inline style) أنيق، وكذلك cellValue مختصر عند الحاجة.
3. لفئة "shapes": وفّر htmlContent يحتوي شكلاً ذكياً أو مخططاً انسيابياً أو صندوق مراحل/تنبيه RTL مرسوماً بـ HTML/SVG النظيف.
4. لفئة "images": وفّر svgMarkup متكاملاً (<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 240 120" ...>...</svg>) لشارة أو ختم عدلي أو رسم توضيحي احترافي.
5. لفئة "backgrounds": وفّر pageBgColor (كود HEX هادئ مناسب للقراءة والطباعة) وwatermarkText اختياري.
6. لفئة "themes": وفّر themeColor وpageBgColor وfontFamily (مثل "'Amiri', serif" أو "'Cairo', sans-serif" أو "'Traditional Arabic', serif" أو "'Tajawal', sans-serif") وborderStyle ('court' | 'royal' | 'gold' | '1px solid #2b579a' | 'none')، وكذلك cellBg وcellColor لتنسيق خلايا إكسل.
`.trim();

    const response = await withRetry(() =>
      ai.models.generateContent({
        model: 'gemini-4-hydrogen',
        contents: userPrompt,
        config: {
          thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
          systemInstruction:
            'أنت محرك ذكاء اصطناعي لتصميم المستندات العربية القانونية والإدارية وجداول البيانات الاحترافية. أرجع JSON مطابقاً تماماً للمخطط المحدد دون أي نصوص خارج JSON.',
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              assets: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    id: { type: Type.STRING },
                    category: { type: Type.STRING },
                    label: { type: Type.STRING },
                    description: { type: Type.STRING },
                    htmlContent: { type: Type.STRING },
                    svgMarkup: { type: Type.STRING },
                    pageBgColor: { type: Type.STRING },
                    themeColor: { type: Type.STRING },
                    fontFamily: { type: Type.STRING },
                    borderStyle: { type: Type.STRING },
                    watermarkText: { type: Type.STRING },
                    badgeColor: { type: Type.STRING },
                    cellValue: { type: Type.STRING },
                    cellBg: { type: Type.STRING },
                    cellColor: { type: Type.STRING },
                  },
                  required: ['id', 'category', 'label', 'description', 'badgeColor'],
                },
              },
            },
            required: ['assets'],
          },
        },
      })
    );

    const rawText = (response.text || '').trim();
    const parsed = JSON.parse(rawText || '{"assets":[]}');
    const list = Array.isArray(parsed?.assets) ? parsed.assets : [];

    if (list.length === 0) {
      return getFallbackAssets(category, mode);
    }

    return list.map((item: any, idx: number) => {
      const safeCategory = VALID_CATEGORIES.has(item?.category)
        ? item.category
        : category !== 'all'
        ? category
        : 'symbols';

      return {
        id: String(item?.id || `ai_asset_${Date.now()}_${idx}`),
        category: safeCategory,
        label: String(item?.label || `ميزة ذكية ${idx + 1}`).slice(0, 42),
        description: String(item?.description || '').slice(0, 140),
        htmlContent: sanitizeHtmlOrSvg(item?.htmlContent),
        svgMarkup: sanitizeHtmlOrSvg(item?.svgMarkup),
        pageBgColor: typeof item?.pageBgColor === 'string' ? item.pageBgColor : undefined,
        themeColor: typeof item?.themeColor === 'string' ? item.themeColor : undefined,
        fontFamily: typeof item?.fontFamily === 'string' ? item.fontFamily : undefined,
        borderStyle: typeof item?.borderStyle === 'string' ? item.borderStyle : undefined,
        watermarkText: typeof item?.watermarkText === 'string' ? item.watermarkText : undefined,
        badgeColor: typeof item?.badgeColor === 'string' && item.badgeColor ? item.badgeColor : '#4f46e5',
        cellValue: typeof item?.cellValue === 'string' ? item.cellValue : undefined,
        cellBg: typeof item?.cellBg === 'string' ? item.cellBg : undefined,
        cellColor: typeof item?.cellColor === 'string' ? item.cellColor : undefined,
      } as AiGeneratedAsset;
    });
  } catch (err: any) {
    console.warn('AI Assets generation fallback to built-in legal/excel assets:', err?.message || err);
    return getFallbackAssets(category, mode);
  }
}
