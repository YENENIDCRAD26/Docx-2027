import { GoogleGenAI } from '@google/genai';
import { htmlToPlainEditableText, plainTextToPrintHtml, sanitizeAiPrintHtml } from '../src/utils/aiHtmlSanitizer';
import { stripRandomKashidaAndNormalizeArabic } from '../src/utils/paperDimensions';

export interface WordAiRequest {
  action:
    | 'rewrite'
    | 'enhance_text'
    | 'format_paragraphs'
    | 'create_table'
    | 'clean_spaces'
    | 'custom_command'
    | 'proofread'
    | 'restructure'
    | 'tashkeel'
    | 'summarize'
    | 'expand'
    | 'correct_numbers'
    | 'excel_formula'
    | 'excel_explain_formula'
    | 'excel_clean_data'
    | 'excel_smart_fill'
    | 'excel_analyze'
    | 'draft'
    | 'continue'
    | 'extract'
    | 'chat';
  text?: string;
  style?: 'legal' | 'formal' | 'eloquent' | 'simplified' | 'concise';
  prompt?: string;
  category?: 'legal_petition' | 'legal_memo' | 'official_letter' | 'contract' | 'report' | 'custom';
  documentContext?: string;
  messages?: Array<{ role: 'user' | 'model'; content: string }>;
}

export interface WordAiResponse {
  result: string;
  resultHtml: string;
  action: string;
  metadata?: Record<string, any>;
}

const STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION = `أنت محرر ومصمم مستندات Word عربي احترافي رفيع المستوى.
يجب عليك الالتزام الصارم بجميع القواعد التالية في المخرجات:
1. أرجع المخرجات بصيغة HTML منسق جاهز للطباعة مباشرة داخل محرر مستندات Word فقط (بدون علامات <html> أو <head> أو <body> أو <style> وبدون تغليف Markdown مثل \`\`\`html).
2. التزم التزاماً تاماً باللغة العربية الفصحى الرصينة واتجاه القراءة من اليمين إلى اليسار (dir="rtl" و unicode-bidi: isolate).
3. طبّق الحزمة الافتراضية الموحدة بدقة:
   - العناوين البارزة (بتدرج نقطي وسماكة ولون رسمي):
     * <h1>: font-size: 16pt; font-weight: 700; color: #0f172a;
     * <h2>: font-size: 14pt; font-weight: 700; color: #1e3a8a;
     * <h3>: font-size: 12.5pt; font-weight: 700; color: #1e293b;
   - الفقرات النصية المعزولة (لا تدمج فقرتين متجاورتين أبداً): <p dir="rtl" style="direction: rtl; text-align: justify; text-align-last: right; unicode-bidi: isolate; line-height: 1.6; margin-top: 0pt; margin-bottom: 6pt;">
   - حماية الترقيم الهرمي كما هو دون حذف أو تحويل (أولاً، ثانياً، ثالثاً، 1 -، 2 -).
   - للجداول: <table dir="rtl" style="width: 100%; border-collapse: collapse; direction: rtl; margin: 8pt 0; font-size: 11pt;"> مع خلايا رؤوس <th> وخلايا <td> بإطار واضح.
4. حافظ بدقة تامة على جميع الأسماء والأرقام وفواصل الآلاف (مثل 650,000 و 3,360,000 و 1,500,000) والتواريخ والمبالغ المالية دون تحريف أو عكس، وأعد النتيجة مباشرة دون مقدمات.`;

function getGeminiClient(): GoogleGenAI {
  const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || '').trim();
  const apiKey = rawKey && rawKey !== 'MY_GEMINI_API_KEY' ? rawKey : '';
  if (!apiKey) {
    const err = new Error('مفتاح Gemini API غير مهيأ في الخادم. يرجى إضافة GEMINI_API_KEY من Settings > Secrets.') as Error & {
      statusCode?: number;
    };
    err.statusCode = 503;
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

async function generateWithRetry(
  ai: GoogleGenAI,
  params: Parameters<GoogleGenAI['models']['generateContent']>[0],
  maxRetries: number = 2
) {
  let lastErr: any;
  const delays = [450, 950];
  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      return await ai.models.generateContent(params);
    } catch (err: any) {
      lastErr = err;
      const status = err?.status || err?.statusCode || 0;
      const msg = String(err?.message || '');
      const isTransient =
        status === 503 ||
        status === 429 ||
        status === 502 ||
        /503|UNAVAILABLE|RESOURCE_EXHAUSTED|overloaded|try again/i.test(msg);
      if (!isTransient || attempt === maxRetries) {
        throw err;
      }
      await new Promise((r) => setTimeout(r, delays[attempt] ?? 950));
    }
  }
  throw lastErr;
}

function buildHtmlResponse(rawModelOutput: string, action: string, extraMeta: Record<string, any> = {}): WordAiResponse {
  const kashidaCleaned = stripRandomKashidaAndNormalizeArabic(rawModelOutput);
  const resultHtml = sanitizeAiPrintHtml(kashidaCleaned);
  const result = stripRandomKashidaAndNormalizeArabic(htmlToPlainEditableText(resultHtml));
  return {
    result,
    resultHtml,
    action,
    metadata: {
      engine: 'gemini',
      model: 'gemini-4-hydrogen',
      ...extraMeta,
    },
  };
}

export async function processWordAiRequest(req: WordAiRequest): Promise<WordAiResponse> {
  const ai = getGeminiClient();
  const model = 'gemini-4-hydrogen';

  try {
    switch (req.action) {
      case 'rewrite': {
        const stylePrompts: Record<string, string> = {
          legal:
            'أعد صياغة النص التالي بأسلوب قضائي وقانوني رصين ومحكم يتناسب مع اللوائح والمرافعات والطلبات القضائية، مع الحفاظ التام على جميع الأسماء والأرقام وفواصل الآلاف والترقيم الهرمي (أولاً، ثانياً، 1 -، 2 -) وعزل كل فقرة، وتنسيقه في HTML متكامل جاهز للطباعة.',
          formal:
            'أعد صياغة النص التالي بأسلوب رسمي إداري واضح ومحكم لغوياً يتوافق مع الخطابات والوثائق الحكومية والرسمية، منسقاً في فقرات وعناوين HTML جاهزة للطباعة.',
          eloquent:
            'أعد صياغة النص التالي بلغة عربية فصحى بليغة وحسن بيان مع المحافظة على المعنى الأصلي كاملاً وتنسيقه في HTML احترافي.',
          simplified:
            'أعد صياغة النص بأسلوب مبسط وواضح ومباشر في فقرات وقوائم HTML منسقة جاهزة للطباعة.',
          concise:
            'أعد صياغة النص بأسلوب مكثف ومركز يختزل الحشو ويوضح المقصد في نقاط وفقرات HTML منسقة.',
        };
        const instruction = stylePrompts[req.style || 'legal'] || stylePrompts.legal;
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى تحديد نص أو كتابة محتوى في المستند أولاً.'), { statusCode: 400 });
        }

        const response = await generateWithRetry(ai, {
          model,
          contents: `${instruction}\n\nسياق المستند:\n"""\n${(req.documentContext || '').slice(0, 4000)}\n"""\n\nالنص المطلوب معالجته:\n"""\n${targetText}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || targetText, 'rewrite', {
          style: req.style || 'legal',
          summaryNote: `تمت الصياغة عبر Gemini AI بصيغة HTML منسقة (${req.style === 'formal' ? 'رسمي وإداري' : 'قضائي وقانوني'}) ✓`,
        });
      }

      case 'enhance_text': {
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى تحديد نص أو كتابة محتوى في المستند أولاً.'), { statusCode: 400 });
        }

        const response = await generateWithRetry(ai, {
          model,
          contents: `حسّن النص التالي لغوياً وأسلوبياً مع تصحيح الأخطاء الإملائية والنحوية وضبط علامات الترقيم وترابط الجمل مع عزل كل فقرة مستقلّةً والحفاظ التام على الترقيم الهرمي (أولاً، ثانياً، 1 -، 2 -) والأرقام وفواصل الآلاف، وأخرجه بصيغة HTML منسق RTL:\n\n"""\n${targetText}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || targetText, 'enhance_text', {
          style: req.style || 'formal',
          summaryNote: 'تم تحسين النص وتنسيقه عبر Gemini AI بصيغة HTML جاهزة للتطبيق ✓',
        });
      }

      case 'format_paragraphs': {
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى تحديد نص أو كتابة محتوى في المستند أولاً.'), { statusCode: 400 });
        }

        const response = await generateWithRetry(ai, {
          model,
          contents: `حسّن وضع وتنسيق فقرات النص التالي وفق الحزمة الافتراضية الموحدة: اعزل كل فقرة في وسم <p> مستقل دون دمج فقرتين، وأبرز العناوين بتدرج رسمي <h1>/<h2>/<h3>، واحمِ الترقيم الهرمي (أولاً، ثانياً، 1 -، 2 -) والأرقام وفواصل الآلاف دون تغيير أو حذف:\n\n"""\n${targetText}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || targetText, 'format_paragraphs', {
          summaryNote: 'تم تحسين وضع الفقرات وتنسيقها بالحزمة الافتراضية الموحدة ✓',
        });
      }

      case 'create_table': {
        const targetText = req.text?.trim() || req.prompt?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى تحديد النص أو كتابة بيانات الجدول المطلوب إنشاؤه.'), { statusCode: 400 });
        }

        const response = await generateWithRetry(ai, {
          model,
          contents: `حوّل البيانات أو النص التالي إلى جدول HTML احترافي منسق بالكامل باتجاه RTL مع عنوان <h3> وترويسة <thead> واضحة وصفوف منظمة <tbody> وحدود ظاهرة لجميع الخلايا (border: 1px solid ...):\n\n"""\n${targetText}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || targetText, 'create_table', {
          summaryNote: 'تم إنشاء وتنسيق الجدول عبر Gemini AI بحدود واضحة واتجاه RTL ✓',
        });
      }

      case 'clean_spaces': {
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى تحديد نص أو كتابة محتوى في المستند أولاً.'), { statusCode: 400 });
        }

        const cleaned = stripRandomKashidaAndNormalizeArabic(targetText)
          .replace(/\r\n/g, '\n')
          .replace(/\u00A0/g, ' ')
          .replace(/[ \t\u200B\u200C\u200D]{2,}/g, ' ')
          .replace(/^[ \t]+|[ \t]+$/gm, '')
          .replace(/[ \t]+([،؛:.!؟»)])/g, '$1')
          .replace(/\n{3,}/g, '\n\n')
          .trim();

        const resultHtml = plainTextToPrintHtml(cleaned, 1.6);
        return {
          result: cleaned,
          resultHtml,
          action: 'clean_spaces',
          metadata: {
            engine: 'gemini',
            summaryNote: 'تم تنظيف المسافات الزائدة وتوحيد التباعد مع الحفاظ على بنية الفقرات ✓',
          },
        };
      }

      case 'custom_command': {
        const userCommand = req.prompt?.trim() || '';
        if (!userCommand) {
          throw Object.assign(new Error('يرجى كتابة الأمر المطلوب تنفيذه في حقل الأمر الحر.'), { statusCode: 400 });
        }
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        const promptContents = targetText
          ? `نفّذ الأمر التالي بدقة واحترافية على النص المرفق، مع الحفاظ التام على الأسماء والأرقام والتواريخ وبنية الفقرات واتجاه القراءة RTL، ودون تغيير أي إعدادات صفحة أو طباعة:

الأمر المطلوب:
"""
${userCommand}
"""

النص المستهدف:
"""
${targetText}
"""`
          : `نفّذ الأمر التالي وأنشئ محتوى عربياً احترافياً منسقاً بصيغة HTML جاهزة للطباعة RTL دون أي مقدمات جانبية:

الأمر المطلوب:
"""
${userCommand}
"""

سياق المستند (إن وجد):
"""
${(req.documentContext || '').slice(0, 4000)}
"""`;

        const response = await generateWithRetry(ai, {
          model,
          contents: promptContents,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || targetText, 'custom_command', {
          summaryNote: 'تم تنفيذ الأمر الحر عبر Gemini AI بصيغة HTML منسقة RTL ✓',
        });
      }

      case 'proofread': {
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى تحديد نص للتدقيق اللغوي أولاً.'), { statusCode: 400 });
        }

        const response = await generateWithRetry(ai, {
          model,
          contents: `دقق النص التالي لغوياً وإملائياً ونحوياً وصحح الهمزات والتاء المربوطة وعلامات الترقيم مع الحفاظ على المعنى والأسماء والأرقام وإخراجه بصيغة HTML منسق RTL:\n\n"""\n${targetText}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || targetText, 'proofread', {
          summaryNote: 'تم التدقيق اللغوي والإملائي عبر Gemini AI ✓',
        });
      }

      case 'restructure': {
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى تحديد نص لإعادة هيكلته أولاً.'), { statusCode: 400 });
        }

        const response = await generateWithRetry(ai, {
          model,
          contents: `أعد هيكلة النص التالي إلى عناوين رئيسية وفرعية <h2>/<h3> وفقرات <p> متسلسلة وقوائم مرقمة <ol> منظمة (الوقائع، الأسانيد، الخلاصة والطلبات) دون حذف أي بيانات أو أسماء أو أرقام:\n\n"""\n${targetText}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || targetText, 'restructure', {
          summaryNote: 'تمت إعادة هيكلة المستند بصيغة HTML منسقة عبر Gemini AI ✓',
        });
      }

      case 'tashkeel': {
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى تحديد نص لضبط تشكيله أولاً.'), { statusCode: 400 });
        }

        const response = await generateWithRetry(ai, {
          model,
          contents: `اضبط النص العربي التالي بالشكل التام والصحيح نحوياً ودلالياً (حركات الحروف والإعراب والتنوين والشدات)، مع الحفاظ على الكلمات وإخراجه بصيغة فقرات HTML منسقة RTL:\n\n"""\n${targetText}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || targetText, 'tashkeel', {
          summaryNote: 'تم ضبط التشكيل التام عبر Gemini AI ✓',
        });
      }

      case 'summarize': {
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى تحديد نص أو وجود محتوى في الصفحة لتلخيصه.'), { statusCode: 400 });
        }

        const response = await generateWithRetry(ai, {
          model,
          contents: `لخّص النص التالي في ملخص تنفيذي مركز مع عنوان <h3> وفقرة موجزة ثم قائمة مرقمة <ol> بأبرز النقاط والوقائع والطلبات بصيغة HTML منسقة RTL:\n\n"""\n${targetText}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || '', 'summarize', {
          summaryNote: 'تم إعداد الملخص التنفيذي المنسق عبر Gemini AI ✓',
        });
      }

      case 'expand': {
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى تحديد فقرة أو نص لتوسيعه.'), { statusCode: 400 });
        }

        const response = await generateWithRetry(ai, {
          model,
          contents: `قم بتوسيع وتفصيل الفقرة التالية بإثراء الحجج والأسانيد المنطقية والموضوعية مع المحافظة على التناسق وإخراج النتيجة بفقرات HTML منسقة RTL:\n\n"""\n${targetText}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || targetText, 'expand', {
          summaryNote: 'تم توسيع النص وإثراؤه عبر Gemini AI ✓',
        });
      }

      case 'continue': {
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى كتابة نص ليتم إكماله.'), { statusCode: 400 });
        }

        const response = await generateWithRetry(ai, {
          model,
          contents: `أكمل النص التالي بفقرة أو فقرتين متصلتين بالسياق مباشرة وبصياغة عربية رصينة في HTML <p> منسق RTL (أعطِ فقط التكملة الجديدة دون تكرار النص السابق):\n\n"""\n${targetText.slice(-1500)}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || '', 'continue', {
          summaryNote: 'تم إكمال الفقرة عبر Gemini AI ✓',
        });
      }

      case 'draft': {
        const userPrompt = req.prompt?.trim() || req.text?.trim() || '';
        if (!userPrompt) {
          throw Object.assign(new Error('يرجى كتابة موضوع أو تفاصيل النص المراد توليده.'), { statusCode: 400 });
        }

        const categoryDescriptions: Record<string, string> = {
          legal_petition:
            'عريضة دعوى قضائية متكاملة (البسملة، المحكمة، بيانات المدعي والمدعى عليه، وقائع الدعوى مرقمة في <ol>، الأسانيد الشرعية والقانونية، والطلبات الختامية)',
          legal_memo:
            'مذكرة مرافعة أو رد ختامي قضائي رصين يفند ادعاءات الخصم ويثبت الحقوق بالأدلة والبراهين',
          official_letter:
            'خطاب رسمي أو معروض إداري متكامل الديباجة والموضوع والطلب والخاتمة',
          contract:
            'عقد رسمي متكامل البنود (الديباجة، الطرفان، البنود المرقمة، الالتزامات، والتوقيعات)',
          report:
            'تقرير مهني وإداري مفصل بعناوين <h2>/<h3> وجدول ملخص أو قوائم توصيات',
          custom: 'مستند عربي احترافي منسق بعناوين وفقرات وقوائم وجداول عند الحاجة',
        };

        const selectedCategoryDesc = categoryDescriptions[req.category || 'custom'] || categoryDescriptions.custom;

        const response = await generateWithRetry(ai, {
          model,
          contents: `قم بصياغة وتوليد ${selectedCategoryDesc} استناداً إلى المطلوب التالي وبصيغة HTML منسق جاهز للطباعة RTL:\n\nالمطلوب:\n"""\n${userPrompt}\n"""\n\nسياق المستند الحالي:\n"""\n${(req.documentContext || '').slice(-1500)}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || '', 'draft', {
          category: req.category,
          summaryNote: 'تم توليد المستند المنسق عبر Gemini AI بنجاح ✓',
        });
      }

      case 'extract': {
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى إدخال نص لاستخراج البيانات منه.'), { statusCode: 400 });
        }

        const response = await generateWithRetry(ai, {
          model,
          contents: `استخرج من المستند التالي الأطراف والمبالغ المالية والتواريخ والطلبات الجوهرية واعرضها في جدول HTML منسق RTL مع عناوين <h3> وقائمة ملخصة:\n\n"""\n${targetText}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || '', 'extract', {
          summaryNote: 'تم استخراج البيانات وتنسيقها في جدول عبر Gemini AI ✓',
        });
      }

      case 'chat': {
        const userPrompt = req.prompt?.trim() || req.text?.trim() || '';
        if (!userPrompt) {
          throw Object.assign(new Error('يرجى كتابة سؤالك أو طلبك في المحادثة.'), { statusCode: 400 });
        }

        const historyFormatted = (req.messages || [])
          .map((m) => `${m.role === 'user' ? 'المستخدم' : 'المساعد'}: ${m.content}`)
          .join('\n');

        const response = await generateWithRetry(ai, {
          model,
          contents: `سياق المستند الحالي:\n"""\n${(req.documentContext || '').slice(0, 10000)}\n"""\n\nسجل المحادثة:\n${historyFormatted}\n\nطلب المستخدم:\n${userPrompt}`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || '', 'chat', {
          summaryNote: 'تمت الإجابة وتجهيز الصياغة عبر Gemini AI ✓',
        });
      }

      case 'excel_formula':
      case 'excel_explain_formula':
      case 'excel_clean_data':
      case 'excel_smart_fill':
      case 'excel_analyze': {
        const targetText = req.text?.trim() || req.documentContext?.trim() || '';
        const prompt = req.prompt?.trim() || '';
        const taskLabels: Record<string, string> = {
          excel_formula: 'توليد صيغة إكسل دقيقة (SUM/AVERAGE/IF/VLOOKUP/COUNTIF)',
          excel_explain_formula: 'شرح المعادلات واكتشاف أخطاء الصيغ وتصحيحها',
          excel_clean_data: 'تنظيف البيانات وإزالة التكرار وتنسيق الأرقام والعملات',
          excel_smart_fill: 'اقتراح التعبئة الذكية للخلايا والصفوف والأعمدة',
          excel_analyze: 'تلخيص الجدول واستخراج الأنماط واقتراح الرسم البياني المناسب',
        };
        const response = await generateWithRetry(ai, {
          model,
          contents: `أنت خبير جداول Excel وبيانات مالية وإحصائية باللغة العربية.
المهمة المطلوبة: ${taskLabels[req.action] || req.action}
الطلب الخاص (إن وجد): ${prompt || 'تحليل وتنفيذ وفق بيانات النطاق'}
بيانات النطاق / الخلايا:
"""
${targetText.slice(0, 6000)}
"""
أعد الإجابة بصيغة HTML عربي RTL مختصرة ومنظمة في جدول HTML يوضح الخلايا/الصيغة/النتيجة أو التوصية بدقة.`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });
        return buildHtmlResponse(response.text || targetText, req.action, {
          summaryNote: `تم تنفيذ (${taskLabels[req.action]}) عبر Gemini AI ✓`,
        });
      }

      default:
        throw Object.assign(new Error(`إجراء الذكاء الاصطناعي غير مدعوم: ${req.action}`), { statusCode: 400 });
    }
  } catch (err: any) {
    const status = err?.status || err?.statusCode || 500;
    const rawMsg = String(err?.message || '');
    if (status === 403 || status === 400 || /API_KEY_INVALID|PERMISSION_DENIED/i.test(rawMsg)) {
      err.message = 'تعذر التحقق من مفتاح Gemini API. يرجى التأكد من تهيئة المفتاح في Settings > Secrets.';
    } else if (status === 429 || /RESOURCE_EXHAUSTED/i.test(rawMsg)) {
      err.message = 'تم تجاوز حد الطلبات المؤقت لواجهة Gemini API. يرجى المحاولة بعد قليل أو مراجعة Settings > Secrets.';
    } else if (status === 404 || /NOT_FOUND/i.test(rawMsg)) {
      err.message = 'النموذج المطلوب غير متاح حالياً في Gemini API.';
    }
    throw err;
  }
}
