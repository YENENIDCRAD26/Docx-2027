import { GoogleGenAI } from '@google/genai';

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
  let cleaned = html
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F\uFFFD]/g, '')
    .replace(/^```html\s*/i, '')
    .replace(/^```\s*/i, '')
    .replace(/```\s*$/i, '')
    .replace(/<\/?(?:html|head|body)\b[^>]*>/gi, '')
    // Remove stray horizontal rules erroneously emitted for lined-notebook paper background lines
    .replace(/<hr\b[^>]*\/?>/gi, '')
    // Remove exported page-footer pills like "صفحة 1 من 7" / "Page 2 of 7"
    .replace(/<(?:p|div|span)\b[^>]*>\s*(?:صفحة|الصفحة|Page)\s*[\d\u0660-\u0669]+\s*(?:من|of|\/)\s*[\d\u0660-\u0669]+\s*<\/(?:p|div|span)>/gi, '')
    // Collapse accidentally duplicated leading item numbers (e.g. "5 - 5 -" or "٦. ٦.") without touching financial figures
    .replace(/(<(?:p|li)\b[^>]*>\s*(?:<[^>]+>\s*)*)([\d\u0660-\u0669]{1,2}\s*[\-\.،\)])\s*\2\s*/gi, '$1$2 ')
    .replace(/<p[^>]*>\s*(?:<br\s*\/?>|&nbsp;|\s)*<\/p>/gi, '')
    .replace(/\u00AD/g, '')
    .replace(/[ \t]{2,}/g, ' ')
    .trim();

  // Reject if raw PDF headers/objects or UTF-8-as-Latin1 Mojibake ever appear in OCR output
  if (/%PDF-\d\.\d|%%EOF|\bstartxref\b|\bendobj\b|\bendstream\b|\/FlateDecode\b|\/CIDFontType|\/ToUnicode|(?:[\u00D8\u00D9][\u0080-\u00BF]){4,}/.test(cleaned)) {
    return '';
  }
  return cleaned;
}

function parseOcrJsonText(rawText: string): any {
  const trimmed = rawText
    .trim()
    .replace(/^```json\s*/i, '')
    .replace(/^```\s*/i, '')
    .replace(/```\s*$/i, '')
    .trim();
  if (!trimmed) return {};
  return JSON.parse(trimmed);
}

async function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function buildOcrSystemInstruction(): string {
  return `أنت خبير متخصص في الرقمنة القانونية والإدارية واستخراج النصوص العربية والإنجليزية من صور صفحات مستندات PDF (بما في ذلك المستندات المصدّرة سابقاً من محرر مستندات عربي بخلفيات ورقية مسطّرة أو مزخرفة) بدقة تامة 100%.

المطلوب:
استخرج كامل النص الظاهر في صورة الصفحة حرفياً وبنفس الترتيب الدقيق للقراءة (من اليمين إلى اليسار للنصوص العربية، ومن اليسار إلى اليمين للأرقام والتواريخ والرموز حسب سياقها الصحيح).

قواعد صارمة جداً:
1. لا تلخّص، ولا تحذف، ولا تخمّن، ولا تغيّر أي كلمة أو اسم أو رقم أو تاريخ أو علامة ترقيم. اقرأ التواريخ والأرقام بدقة بالغة (مثل 1442هـ أو 2026/10/25م أو أرقام القضايا والبنود).
2. عند وجود رقم مالي أو عددي مشوّش أو متداخل بصرياً (مثل تداخل رقم فوق رقم)، تحقّق منه بدقة مقابل التفقيط المكتوب بالكلمات المجاورة له مباشرةً (مثل "ثلاثة ملايين وخمسمائة ألف" = 3,500,000) دون تغيير الأرقام الواضحة.
3. تجاهل تماماً الخطوط الأفقية الزرقاء/الرمادية الخاصة بخلفية الورق المسطّر (لا تكتب <hr> ولا شرطات سفلية ولا خطوط شطب).
4. تجاهل تماماً شارات أرقام الصفحات في تذييل الصفحة المصدّرة مثل (صفحة 1 من 7) أو (Page 1 of 7) حتى لا تختلط بنص الفقرات.
5. أخرج محتوى الصفحة بصيغة HTML نظيفة وجاهزة للتحرير المباشر داخل محرر مستندات A4:
   - البسملة في أعلى الصفحة (مثل: بسم الله الرحمن الرحيم) أو الخاتمة (مثل: والله ولي التوفيق): <p dir="rtl" data-align-mode="center" style="direction: rtl; unicode-bidi: plaintext; letter-spacing: 0px; text-align: center; font-weight: 700;">...</p>.
   - إذا كان سطر المخاطبة يحتوي على عبارة يميناً (مثل: فضيلة القاضي / ...) وعبارة دعائية يساراً في نفس السطر (مثل: حفظكم الله ورعاكم)، ضعهما في جدول بلا حدود: <table dir="rtl" style="width: 100%; border: none; border-collapse: collapse;"><tbody><tr><td style="border: none; text-align: right; font-weight: 600;">...</td><td style="border: none; text-align: left; font-weight: 600; white-space: nowrap;">...</td></tr></tbody></table>.
   - العناوين الرئيسية والفرعية بأحجامها النسبية الدقيقة وألوانها الواضحة عند تميّزها (مثل الأزرق الداكن أو البني أو العنّابي): <h1>/<h2>/<h3> مع dir="rtl" و style="direction: rtl; unicode-bidi: plaintext; letter-spacing: 0px; text-align: (right|center); font-size: ...pt; color: #...;" و<strong>.
   - الفقرات النصية المتصلة: <p dir="rtl" style="direction: rtl; unicode-bidi: plaintext; letter-spacing: 0px; text-align: right;">...</p> (ادمج كافة الأسطر الملتفة لنفس الفقرة في وسم <p> واحد متصل، ولا تجعل الكلمات المفردة أو حروف الجر فقرات منفصلة، ولا تستخدم text-align: justify أبداً).
   - حافظ على التمييز العريض (<strong>) والألوان البارزة للعبارات التمهيدية والعناوين الفرعية داخل الفقرات دون المبالغة.
   - البنود والقوائم: حافظ على تسلسل البنود الرئيسية والفرعية كما في الأصل (أولاً:، ثانياً:، 1 -، 2 -، ١ .، ٢ .، •) في فقرات مستقلة واضحة أو قوائم (<ol>/<ul>) دون دمج بندين معاً أو تحويل البنود الرئيسية إلى نقاط متداخلة.
   - الجداول الحقيقية للبيانات إن وُجدت: <table dir="rtl" style="width: 100%; border-collapse: collapse;">...</table> مع <tr> و <th>/<td>.
6. لا تكتب وسوم <html> أو <body> أو كتل Markdown مثل \`\`\`html.
7. صحّح انعكاس الأقواس البصري بحيث تظهر الأقواس العربية منطقياً مثل (النص هنا).
8. أعد النتيجة كـ JSON مطابق للمخطط المحدد لكل pageNumber.`;
}

async function callGeminiOcrBatch(
  ai: GoogleGenAI,
  batch: PdfOcrPageInput[],
  thinkingLevel: 'low' | 'minimal' = 'low',
  timeoutMs = 26_000
): Promise<PdfOcrPageResult[]> {
  const inputBlocks: Array<
    | { type: 'text'; text: string }
    | { type: 'image'; mime_type: string; data: string }
  > = [];

  for (const page of batch) {
    const parsed = stripDataUrlPrefix(page.imageBase64);
    inputBlocks.push({
      type: 'text',
      text: `استخرج كامل النص والتنسيق من الصفحة رقم ${page.pageNumber} فقط (=== PAGE ${page.pageNumber} ===).`,
    });
    inputBlocks.push({
      type: 'image',
      mime_type: page.mimeType || parsed.mimeType || 'image/jpeg',
      data: parsed.data,
    });
  }

  const controller = new AbortController();
  let timeoutId: ReturnType<typeof setTimeout> | undefined;
  const timeoutPromise = new Promise<never>((_, reject) => {
    timeoutId = setTimeout(() => {
      controller.abort();
      reject(
        new PdfOcrServiceError(
          'انتهت مهلة قراءة الصفحة الحالية على الخادم (504). جرّب «استخراج الصفحة الحالية فقط» أو تقسيم الملف.',
          504
        )
      );
    }, timeoutMs);
  });

  let interaction: any;
  try {
    interaction = await Promise.race([
      ai.interactions.create(
        {
          model: 'gemini-helium',
          input: inputBlocks,
          system_instruction: buildOcrSystemInstruction(),
          generation_config: {
            thinking_level: thinkingLevel,
          },
          response_format: {
            type: 'text',
            mime_type: 'application/json',
            schema: {
              type: 'object',
              properties: {
                pages: {
                  type: 'array',
                  items: {
                    type: 'object',
                    properties: {
                      pageNumber: { type: 'integer' },
                      html: { type: 'string' },
                    },
                    required: ['pageNumber', 'html'],
                  },
                },
              },
              required: ['pages'],
            },
          },
          store: false,
        },
        { signal: controller.signal }
      ),
      timeoutPromise,
    ]);
  } catch (err: any) {
    if (err instanceof PdfOcrServiceError) {
      throw err;
    }
    if (err?.name === 'AbortError' || controller.signal.aborted) {
      throw new PdfOcrServiceError(
        'انتهت مهلة قراءة الصفحة الحالية (504). أُوقفت العملية مع الاحتفاظ بالصفحات الناجحة.',
        504
      );
    }
    throw err;
  } finally {
    if (timeoutId) clearTimeout(timeoutId);
  }

  const rawJson = (interaction?.output_text || '').trim();
  const parsed = parseOcrJsonText(rawJson);
  return Array.isArray(parsed.pages)
    ? parsed.pages
        .map((p: any, idx: number) => ({
          pageNumber: Number(p?.pageNumber) || batch[idx]?.pageNumber || idx + 1,
          html: sanitizeOcrHtmlFragment(String(p?.html || '')),
        }))
        .filter((p: PdfOcrPageResult) => p.html.length > 0)
    : [];
}

export async function ocrPdfPagesWithGemini(pages: PdfOcrPageInput[]): Promise<PdfOcrPageResult[]> {
  if (!Array.isArray(pages) || pages.length === 0) {
    throw new PdfOcrServiceError('لم يتم إرسال أي صفحات PDF للمعالجة.', 400);
  }

  // Process strictly 1 page per HTTP request to stay safely under reverse-proxy timeouts (prevent 504)
  const batch = pages.slice(0, 1);
  const ai = getGenAiClient();

  let lastError: any = null;
  const attempts: Array<{ thinkingLevel: 'low' | 'minimal'; timeoutMs: number }> = [
    { thinkingLevel: 'low', timeoutMs: 26_000 },
    { thinkingLevel: 'minimal', timeoutMs: 18_000 },
  ];

  for (let attempt = 0; attempt < attempts.length; attempt++) {
    const cfg = attempts[attempt];
    try {
      const resultPages = await callGeminiOcrBatch(ai, batch, cfg.thinkingLevel, cfg.timeoutMs);

      if (resultPages.length === 0) {
        throw new PdfOcrServiceError('لم يرجع محرك القراءة الذكي نصوصاً صالحة لهذه الصفحة.', 502);
      }

      return resultPages;
    } catch (err: any) {
      lastError = err;
      const status = err?.statusCode || err?.status || 500;
      const msg = String(err?.message || '');
      const isRateLimit = status === 429 || /429|RESOURCE_EXHAUSTED|rate limit|quota/i.test(msg);
      if (isRateLimit) {
        throw new PdfOcrServiceError(
          'تم تجاوز حد الطلبات المؤقت لواجهة Gemini API (429). انتظر انتهاء فترة التهدئة أو راجع Settings > Secrets لتبديل المفتاح/المشروع.',
          429
        );
      }
      const isTimeout = status === 504 || status === 408 || /abort|timeout|504/i.test(msg);
      const isRetryable =
        isTimeout ||
        status === 503 ||
        status === 502 ||
        err instanceof SyntaxError ||
        /503|UNAVAILABLE|overloaded|fetch|JSON/i.test(msg);

      if (isRetryable && attempt < attempts.length - 1) {
        if (!isTimeout) await sleep(500);
        continue;
      }
      break;
    }
  }

  const status = lastError?.statusCode || lastError?.status || 500;
  const rawMsg = String(lastError?.message || '');
  let friendlyMsg = rawMsg || 'تعذر استخراج نص PDF عبر الذكاء الاصطناعي.';
  if (status === 504 || status === 408 || /abort|timeout|504/i.test(rawMsg)) {
    friendlyMsg = 'انتهت مهلة قراءة الصفحة الحالية على الخادم (504). جرّب «استخراج الصفحة الحالية فقط» أو تقسيم الملف.';
  } else if (status === 403 || status === 400 || /API_KEY_INVALID|PERMISSION_DENIED/i.test(rawMsg)) {
    friendlyMsg = 'تعذر التحقق من مفتاح Gemini API. يرجى التأكد من تهيئة المفتاح في Settings > Secrets.';
  } else if (status === 429 || /RESOURCE_EXHAUSTED|quota|rate limit/i.test(rawMsg)) {
    friendlyMsg = 'تم تجاوز حد الطلبات المؤقت لواجهة Gemini API (429). انتظر انتهاء فترة التهدئة أو راجع Settings > Secrets لتبديل المفتاح/المشروع.';
  } else if (status === 404 || /NOT_FOUND/i.test(rawMsg)) {
    friendlyMsg = 'نموذج القراءة الذكية المطلوب غير متاح حالياً في Gemini API.';
  }
  throw new PdfOcrServiceError(
    friendlyMsg,
    typeof status === 'number' && status >= 400 ? status : 500
  );
}
