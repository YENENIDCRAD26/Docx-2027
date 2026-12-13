import { GoogleGenAI } from '@google/genai';
import { htmlToPlainEditableText, plainTextToPrintHtml, sanitizeAiPrintHtml } from '../src/utils/aiHtmlSanitizer';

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
2. التزم التزاماً تاماً باللغة العربية الفصحى الرصينة واتجاه القراءة من اليمين إلى اليسار (dir="rtl").
3. استخدم الوسوم والأنماط التالية بدقة:
   - للعناوين الرئيسية والفرعية: <h2 dir="rtl" style="direction: rtl; text-align: right; font-weight: bold; font-size: 14pt; margin: 10pt 0 6pt;"> أو <h3 dir="rtl" style="direction: rtl; text-align: right; font-weight: bold; font-size: 12.5pt; margin: 8pt 0 4pt;">
   - للفقرات النصية: <p dir="rtl" style="direction: rtl; text-align: justify; line-height: 1.6; margin-bottom: 6pt;">
   - للقوائم المرقمة والنقطية: <ol dir="rtl" style="direction: rtl; text-align: right; padding-right: 20pt; margin: 6pt 0; line-height: 1.6;"> أو <ul dir="rtl" style="direction: rtl; text-align: right; padding-right: 20pt; margin: 6pt 0; line-height: 1.6;"> مع عناصر <li>
   - للجداول: <table dir="rtl" style="width: 100%; border-collapse: collapse; direction: rtl; margin: 8pt 0; font-size: 11pt;"> مع خلايا رؤوس <th> بإطار واضح (border: 1px solid #334155; background-color: #f1f5f9; padding: 6pt 8pt; text-align: right; font-weight: bold;) وخلايا <td> بإطار واضح (border: 1px solid #94a3b8; padding: 6pt 8pt; text-align: right;).
4. حافظ بدقة تامة على جميع الأسماء والأرقام والتواريخ والمبالغ المالية الواردة في النص دون تحريف أو حذف، وأعد النتيجة المنسقة مباشرة دون أي مقدمات أو شروحات جانبية.`;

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

function buildHtmlResponse(rawModelOutput: string, action: string, extraMeta: Record<string, any> = {}): WordAiResponse {
  const resultHtml = sanitizeAiPrintHtml(rawModelOutput);
  const result = htmlToPlainEditableText(resultHtml);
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
            'أعد صياغة النص التالي بأسلوب قضائي وقانوني رصين ومحكم يتناسب مع اللوائح والمرافعات والطلبات القضائية، مع الحفاظ التام على جميع الأسماء والأرقام والتواريخ والمطالبات المالية وتنسيقه في HTML متكامل جاهز للطباعة.',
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

        const response = await ai.models.generateContent({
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

        const response = await ai.models.generateContent({
          model,
          contents: `حسّن النص التالي لغوياً وأسلوبياً مع تصحيح الأخطاء الإملائية والنحوية وضبط علامات الترقيم وترابط الجمل مع الحفاظ الكامل على الأسماء والأرقام والتواريخ، وأخرجه بصيغة HTML منسق جاهز للطباعة:\n\n"""\n${targetText}\n"""`,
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

        const response = await ai.models.generateContent({
          model,
          contents: `أعد تنظيم وتنسيق فقرات النص التالي بشكل احترافي: قسّمه إلى عناوين فرعية واضحة <h3> وفقرات متوازنة <p style="text-align: justify; line-height: 1.6;"> وقوائم مرقمة <ol> عند اللزوم، مع ضبط علامات الترقيم العربية واتجاه RTL دون حذف أي معلومات:\n\n"""\n${targetText}\n"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION,
          },
        });

        return buildHtmlResponse(response.text || targetText, 'format_paragraphs', {
          summaryNote: 'تم تحسين وتنسيق الفقرات عبر Gemini AI بصيغة HTML احترافية ✓',
        });
      }

      case 'create_table': {
        const targetText = req.text?.trim() || req.prompt?.trim() || req.documentContext?.trim() || '';
        if (!targetText) {
          throw Object.assign(new Error('يرجى تحديد النص أو كتابة بيانات الجدول المطلوب إنشاؤه.'), { statusCode: 400 });
        }

        const response = await ai.models.generateContent({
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

        const cleaned = targetText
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

        const response = await ai.models.generateContent({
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

        const response = await ai.models.generateContent({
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

        const response = await ai.models.generateContent({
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

        const response = await ai.models.generateContent({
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

        const response = await ai.models.generateContent({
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

        const response = await ai.models.generateContent({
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

        const response = await ai.models.generateContent({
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

        const response = await ai.models.generateContent({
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

        const response = await ai.models.generateContent({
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

        const response = await ai.models.generateContent({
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
