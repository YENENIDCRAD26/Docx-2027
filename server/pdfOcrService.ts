import { GoogleGenAI, Type } from '@google/genai';

export interface PdfOcrPageInput {
  pageNumber: number;
  imageBase64: string;
  mimeType?: string;
}

export interface PdfOcrPageResult {
  pageNumber: number;
  html: string;
}

export class PdfOcrServiceError extends Error {
  statusCode: number;
  constructor(message: string, statusCode = 500) {
    super(message);
    this.statusCode = statusCode;
  }
}

export function isPdfOcrAiConfigured(): boolean {
  const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || '').trim();
  return Boolean(rawKey && rawKey !== 'MY_GEMINI_API_KEY');
}

function getGenAiClient(): GoogleGenAI {
  const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || '').trim();
  const apiKey = rawKey && rawKey !== 'MY_GEMINI_API_KEY' ? rawKey : '';
  if (!apiKey) {
    throw new PdfOcrServiceError(
      'مفتاح Gemini API غير مهيأ في الخادم لقراءة صفحات PDF بالذكاء الاصطناعي. يرجى إضافة GEMINI_API_KEY في لوحة Settings > Secrets.',
      503
    );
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

function stripDataUrlPrefix(base64OrDataUrl: string): { mimeType: string; data: string } {
  const match = base64OrDataUrl.match(/^data:([^;]+);base64,(.+)$/s);
  if (match) {
    return {
      mimeType: match[1] || 'image/jpeg',
      data: match[2].trim(),
    };
  }
  return {
    mimeType: 'image/jpeg',
    data: base64OrDataUrl.trim(),
  };
}

function sanitizeOcrHtmlFragment(html: string): string {
  if (!html) return '';
  return html
    .replace(/^```html\s*/i, '')
    .replace(/^```\s*/i, '')
    .replace(/```\s*$/i, '')
    .replace(/<\/?(?:html|head|body)\b[^>]*>/gi, '')
    .replace(/<p[^>]*>\s*(?:<br\s*\/?>|&nbsp;|\s)*<\/p>/gi, '')
    .trim();
}

async function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export async function ocrPdfPagesWithGemini(pages: PdfOcrPageInput[]): Promise<PdfOcrPageResult[]> {
  if (!Array.isArray(pages) || pages.length === 0) {
    throw new PdfOcrServiceError('لم يتم إرسال أي صفحات PDF للمعالجة.', 400);
  }

  const batch = pages.slice(0, 4);
  const ai = getGenAiClient();

  const parts: Array<any> = [];
  for (const page of batch) {
    const parsed = stripDataUrlPrefix(page.imageBase64);
    parts.push({
      text: `=== PAGE ${page.pageNumber} ===`,
    });
    parts.push({
      inlineData: {
        mimeType: page.mimeType || parsed.mimeType || 'image/jpeg',
        data: parsed.data,
      },
    });
  }

  parts.push({
    text: `أنت خبير متخصص في الرقمنة القانونية والإدارية واستخراج النصوص العربية والإنجليزية من صور صفحات مستندات PDF بدقة تامة 100%.

المطلوب:
استخرج كامل النص الظاهر في كل صورة صفحة أعلاه حرفياً وبنفس الترتيب الدقيق للقراءة (من اليمين إلى اليسار للنصوص العربية، ومن اليسار إلى اليمين للأرقام والرموز حسب سياقها الصحيح).

قواعد صارمة جداً:
1. لا تلخّص، ولا تحذف، ولا تخمّن، ولا تغيّر أي كلمة أو اسم أو رقم أو تاريخ أو علامة ترقيم. اقرأ التواريخ والأرقام بدقة بالغة (مثل 1446هـ أو 2026/10/25م أو أرقام القضايا والبنود).
2. أخرج محتوى كل صفحة بصيغة HTML نظيفة وجاهزة للتحرير المباشر داخل محرر مستندات:
   - العناوين الرئيسية والفرعية بأحجامها النسبية الدقيقة: <h1>/<h2>/<h3> مع dir="rtl" و style="direction: rtl; text-align: (right|center); font-size: ...pt;" و<strong>.
   - الفقرات النصية المتصلة: <p dir="rtl" style="direction: rtl; text-align: right;">...</p> (ادمج كافة الأسطر الملتفة لنفس الفقرة في وسم <p> واحد متصل، ولا تجعل الكلمات المفردة أو حروف الجر فقرات منفصلة، ولا تستخدم text-align: justify أبداً).
   - البنود والقوائم: حافظ على تسلسل البنود الرئيسية (1. ، 2. ، أولاً: ...) وقوائم النقاط (<ol>/<ul>) ومستويات إزاحتها (margin-right) كما في الصفحة الأصلية دون تحويل البنود الرئيسية إلى نقاط فرعية.
   - الجداول إن وُجدت: <table dir="rtl" style="width: 100%; border-collapse: collapse;">...</table> مع <tr> و <th>/<td>.
3. لا تكتب وسوم <html> أو <body> أو كتل Markdown مثل \`\`\`html.
4. صحّح فقط انعكاس الأقواس البصري بحيث تظهر الأقواس العربية منطقياً مثل (النص هنا).
5. أعد النتيجة كـ JSON مطابق للمخطط المحدد لكل pageNumber.`,
  });

  let lastError: any = null;
  for (let attempt = 0; attempt < 3; attempt++) {
    try {
      const response = await ai.models.generateContent({
        model: 'gemini-4-hydrogen',
        contents: { parts },
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              pages: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    pageNumber: { type: Type.INTEGER },
                    html: { type: Type.STRING },
                  },
                  required: ['pageNumber', 'html'],
                },
              },
            },
            required: ['pages'],
          },
        },
      });

      const rawJson = (response.text || '').trim();
      const parsed = JSON.parse(rawJson || '{}');
      const resultPages: PdfOcrPageResult[] = Array.isArray(parsed.pages)
        ? parsed.pages.map((p: any, idx: number) => ({
            pageNumber: Number(p?.pageNumber) || batch[idx]?.pageNumber || idx + 1,
            html: sanitizeOcrHtmlFragment(String(p?.html || '')),
          }))
        : [];

      if (resultPages.length === 0) {
        throw new PdfOcrServiceError('لم يرجع محرك القراءة الذكي نصوصاً صالحة لهذه الصفحات.', 502);
      }

      return resultPages;
    } catch (err: any) {
      lastError = err;
      const status = err?.statusCode || err?.status || 500;
      const msg = String(err?.message || '');
      const isRetryable =
        status === 429 ||
        status === 503 ||
        status === 502 ||
        /429|503|RESOURCE_EXHAUSTED|UNAVAILABLE|overloaded|fetch/i.test(msg);

      if (isRetryable && attempt < 2) {
        await sleep(850 * Math.pow(2, attempt));
        continue;
      }
      break;
    }
  }

  const status = lastError?.statusCode || lastError?.status || 500;
  const rawMsg = String(lastError?.message || '');
  let friendlyMsg = rawMsg || 'تعذر استخراج نص PDF عبر الذكاء الاصطناعي.';
  if (status === 403 || status === 400 || /API_KEY_INVALID|PERMISSION_DENIED/i.test(rawMsg)) {
    friendlyMsg = 'تعذر التحقق من مفتاح Gemini API. يرجى التأكد من تهيئة المفتاح في Settings > Secrets.';
  } else if (status === 429 || /RESOURCE_EXHAUSTED/i.test(rawMsg)) {
    friendlyMsg = 'تم تجاوز حد الطلبات المؤقت لواجهة Gemini API. يرجى المحاولة بعد قليل أو مراجعة Settings > Secrets.';
  } else if (status === 404 || /NOT_FOUND/i.test(rawMsg)) {
    friendlyMsg = 'نموذج القراءة الذكية المطلوب غير متاح حالياً في Gemini API.';
  }
  throw new PdfOcrServiceError(
    friendlyMsg,
    typeof status === 'number' && status >= 400 ? status : 500
  );
}
