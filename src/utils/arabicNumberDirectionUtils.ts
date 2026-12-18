/**
 * Professional Utilities for Arabic Number Directionality, Sequential Paragraph Numbering,
 * and Official Formatting Preservation across Gemini, ChatGPT, and Canva studios.
 */

const ARABIC_INDIC_DIGITS_REGEX = /[٠١٢٣٤٥٦٧٨٩]/g;
const ARABIC_DIGIT_MAP: Record<string, string> = {
  '٠': '0', '١': '1', '٢': '2', '٣': '3', '٤': '4',
  '٥': '5', '٦': '6', '٧': '7', '٨': '8', '٩': '9'
};

export function preserveArabicNumberDirection(text: string): string {
  if (!text) return '';
  // Skip HTML tags cleanly and avoid double-wrapping already isolated sequences (\u202A/\u2066/\u2068...\u202C/\u2069)
  const isolateToken = (seg: string) =>
    seg
      .replace(/([\u202A\u2066\u2068][^\u202C\u2069]*[\u202C\u2069])|([0-9٠-٩]+(?:[\/,\-.:][0-9٠-٩]+)*[%$£€]?)/g, (full, existing, num) => {
        if (existing) return existing;
        if (!num) return full;
        return `\u2066${num}\u2069`;
      });

  if (/<[^>]+>/.test(text)) {
    return text
      .split(/(<[^>]+>)/g)
      .map((part) => (part.startsWith('<') && part.endsWith('>') ? part : isolateToken(part)))
      .join('');
  }
  return isolateToken(text);
}

export function sanitizeAndNumberParagraphs(rawLines: string[]): { text: string; html: string } {
  const lines = (rawLines || []).map((l) => l.trim()).filter(Boolean);
  if (lines.length === 0) return { text: '', html: '' };

  const textParts: string[] = [];
  const htmlParts: string[] = [];
  let listItems: string[] = [];
  let listOrdered = false;

  const flushList = () => {
    if (listItems.length === 0) return;
    const tag = listOrdered ? 'ol' : 'ul';
    const itemsHtml = listItems
      .map(
        (item) =>
          `<li dir="rtl" style="direction: rtl; text-align: right; unicode-bidi: isolate; list-style-position: inside;">${preserveArabicNumberDirection(item)}</li>`
      )
      .join('');
    htmlParts.push(
      `<${tag} dir="rtl" style="direction: rtl; text-align: right; unicode-bidi: isolate; list-style-position: inside; padding-right: 0.9em; padding-left: 0; margin: 6pt 0; line-height: 1.6; width: 100%; max-width: 100%; box-sizing: border-box;">${itemsHtml}</${tag}>`
    );
    listItems = [];
  };

  lines.forEach((line, idx) => {
    const cleanNoTashkeel = line.replace(/[\u064B-\u065F\u0670]/g, '');
    // حماية الترقيم الهرمي مثل (1 - ...) أو (أولاً: ...) دون تحويله إلى قائمة <ol> تفقد رمز الشرطة أو اللفظ
    const hierarchicalDashMatch = line.match(/^([0-9٠-٩]{1,3})\s*([-–—])\s+(.+)$/);
    const hierarchicalOrdinalMatch = line.match(
      /^((?:أولاً|أولا|ثانياً|ثانيا|ثالثاً|ثالثا|رابعاً|رابعا|خامساً|خامسا|سادساً|سادسا|سابعاً|سابعا|ثامناً|ثامنا|تاسعاً|تاسعا|عاشراً|عاشرا)\s*[:：]?)\s*(.*)$/
    );

    if (hierarchicalDashMatch) {
      flushList();
      const label = `\u2066${hierarchicalDashMatch[1]}\u2069 ${hierarchicalDashMatch[2]}`;
      const body = preserveArabicNumberDirection(hierarchicalDashMatch[3]);
      htmlParts.push(
        `<p dir="rtl" style="direction: rtl; text-align: justify; text-align-last: right; unicode-bidi: isolate; line-height: 1.6; margin-top: 0pt; margin-bottom: 6pt; max-width: 100%; box-sizing: border-box;"><strong style="color: #1e3a8a; font-weight: 700;">${label}</strong> ${body}</p>`
      );
      textParts.push(line);
      return;
    }

    if (hierarchicalOrdinalMatch && line.length > hierarchicalOrdinalMatch[1].length + 6) {
      flushList();
      const label = hierarchicalOrdinalMatch[1];
      const body = preserveArabicNumberDirection(hierarchicalOrdinalMatch[2]);
      htmlParts.push(
        `<p dir="rtl" style="direction: rtl; text-align: justify; text-align-last: right; unicode-bidi: isolate; line-height: 1.6; margin-top: 0pt; margin-bottom: 6pt; max-width: 100%; box-sizing: border-box;"><strong style="color: #1e3a8a; font-weight: 700;">${label}</strong> ${body}</p>`
      );
      textParts.push(line);
      return;
    }

    // العناوين البارزة بتدرج موحد
    const isHeading =
      line.length <= 78 &&
      !/[.،؛!؟]$/.test(line) &&
      (idx === 0 ||
        ((line.endsWith(':') || line.endsWith('：')) && line.split(/\s+/).length <= 8) ||
        /^(?:بسم الله الرحمن الرحيم|الموضوع\b|عقد\b|مذكرة\b|عريضة\b|تقرير\b|الخلاصة|النتائج|التوصيات|الخاتمة|مقدمة|التمهيد|البند\b|الفصل\b|القسم\b)/.test(
          cleanNoTashkeel
        ));

    if (isHeading) {
      flushList();
      const cleanH = line.replace(/^#+\s*/, '');
      const isBasmalah = /^بسم\s+الله\s+الرحمن\s+الرحيم/.test(cleanNoTashkeel);
      const isFirstMain = idx === 0 && !isBasmalah;
      const tag = isFirstMain ? 'h1' : isBasmalah ? 'h2' : 'h3';
      const sizePt = tag === 'h1' ? 16 : tag === 'h2' ? 14 : 12.5;
      const color = tag === 'h1' ? '#0f172a' : tag === 'h2' ? '#1e3a8a' : '#1e293b';
      htmlParts.push(
        `<${tag} dir="rtl" style="direction: rtl; text-align: ${isBasmalah ? 'center' : 'right'}; unicode-bidi: isolate; font-family: 'Cairo', 'Tajawal', 'Traditional Arabic', sans-serif; font-weight: 700; font-size: ${sizePt}pt; color: ${color}; margin: 10pt 0 5pt; max-width: 100%; box-sizing: border-box;">${preserveArabicNumberDirection(cleanH)}</${tag}>`
      );
      textParts.push(cleanH);
      return;
    }

    // قوائم النقاط أو الأرقام الصريحة (1. / •) دون إجبار الفقرات العادية
    const orderedMatch = line.match(/^(\d+[.)])\s+(.+)$/);
    if (orderedMatch) {
      if (listItems.length > 0 && !listOrdered) flushList();
      listOrdered = true;
      listItems.push(orderedMatch[2].trim());
      textParts.push(line);
      return;
    }

    const bulletMatch = line.match(/^([-–•*])\s+(.+)$/);
    if (bulletMatch) {
      if (listItems.length > 0 && listOrdered) flushList();
      listOrdered = false;
      listItems.push(bulletMatch[2].trim());
      textParts.push(line);
      return;
    }

    // عزل كل فقرة ككتلة مستقلة تماماً
    flushList();
    htmlParts.push(
      `<p dir="rtl" style="direction: rtl; text-align: justify; text-align-last: right; unicode-bidi: isolate; font-family: 'Cairo', 'Tajawal', 'Traditional Arabic', sans-serif; color: #0f172a; line-height: 1.6; margin-top: 0pt; margin-bottom: 6pt; max-width: 100%; box-sizing: border-box;">${preserveArabicNumberDirection(line)}</p>`
    );
    textParts.push(line);
  });

  flushList();

  return {
    text: textParts.join('\n\n'),
    html: htmlParts.join(''),
  };
}

export function sanitizeAiPrintHtmlPreservingFont(rawHtml: string): string {
  if (!rawHtml) return '';
  if (typeof document === 'undefined') return rawHtml;

  try {
    const div = document.createElement('div');
    div.innerHTML = rawHtml;

    div.querySelectorAll('script, style, meta, link, title').forEach(n => n.remove());

    div.querySelectorAll<HTMLElement>('*').forEach(el => {
      // Preserve explicit font-family, font-size, text-align if defined by user document
      const style = el.style;
      if (style) {
        style.position = '';
        style.top = '';
        style.left = '';
        style.right = '';
        style.bottom = '';
        style.float = '';
        style.transform = '';
        style.maxWidth = '100%';
        style.boxSizing = 'border-box';
        if (!style.direction) {
          style.direction = 'rtl';
        }
        if (!style.unicodeBidi) {
          style.unicodeBidi = 'isolate';
        }
      }
      el.setAttribute('dir', 'rtl');
    });

    return div.innerHTML;
  } catch {
    return rawHtml;
  }
}
