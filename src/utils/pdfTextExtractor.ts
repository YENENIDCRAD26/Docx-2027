import * as pdfjsLib from 'pdfjs-dist';
import type { PaperSize, WordDocumentState } from '../types';
import { resolveFontStack } from './excelCalculations';
import {
  stripKashidaBidiAndStrayDiacritics,
  reassembleSplitArabicWords,
  normalizeBracketsPunctuationAndParagraphs,
} from './pdfArabicNormalizer';
import { MANUAL_PAGE_BREAK_HTML } from './paperDimensions';
import {
  normalizeImportedWordHtml,
  normalizeEditorListsDirection,
} from './wordHtmlNormalizer';

/**
 * High-precision PDF text & structure extractor tuned for Arabic (RTL), Presentation Forms,
 * PUA ligature glyphs, combining diacritics, mirrored parentheses, explicit narrow spaces,
 * visual-ligature inversion repair, tabular column reconstruction, list/heading hierarchy,
 * exact font/size/indentation preservation, and document geometry preservation.
 */

export interface PdfLineSegment {
  text: string;
  minX: number;
  maxX: number;
}

export interface PdfStyledRun {
  text: string;
  isBold: boolean;
  isItalic: boolean;
  fontSize: number;
  fontFamily: string;
}

export interface PdfLinkAnnotation {
  url: string;
  x1: number;
  y1: number;
  x2: number;
  y2: number;
}

export interface PdfExtractedLine {
  y: number;
  minX: number;
  maxX: number;
  fontSize: number;
  fontFamily: string;
  isBold: boolean;
  isItalic?: boolean;
  hasArabic: boolean;
  isHeading: boolean;
  headingLevel: 0 | 1 | 2 | 3;
  isCentered: boolean;
  align: 'right' | 'center' | 'left' | 'justify';
  text: string;
  runs?: PdfStyledRun[];
  segments?: PdfLineSegment[];
  links?: Array<{ url: string; fullSpan?: boolean }>;
}

export interface PdfTextQualityAssessment {
  isEmpty: boolean;
  isCorrupted: boolean;
  reason: string;
  score: number;
}

export type PdfErrorKind =
  | 'timeout_504'
  | 'rate_limit_429'
  | 'scanned_no_text'
  | 'ai_unconfigured'
  | 'corrupted_binary'
  | 'network'
  | 'other';

export interface PdfContentValidationResult {
  isValid: boolean;
  reason: string;
  isBinaryOrHeader: boolean;
  isMojibake: boolean;
}

const RAW_PDF_HEADER_REGEX = /%PDF-\d\.\d|%%EOF|\bstartxref\b|\bxref\s+\d+\s+\d+\b|\b\d+\s+\d+\s+obj\b|\bendobj\b|\bendstream\b|\/(?:FlateDecode|DCTDecode|ASCII85Decode|LZWDecode|RunLengthDecode|JBIG2Decode|JPXDecode|CIDFontType[02]?|FontDescriptor|ToUnicode|XObject|ExtGState|MediaBox|CropBox|Outlines)\b/;
const RAW_PDF_SECONDARY_TOKEN_REGEX = /\/(?:Type\s*\/(?:Page|Pages|Catalog|Font|XObject)|Subtype\s*\/(?:Image|Type0|CIDFontType2|TrueType)|Root\s+\d+\s+\d+\s+R|Catalog|Resources|Contents|Parent)\b|\b\d+\s+\d+\s+R\b|<<[\s\S]{0,160}\/Type\s*\//g;
const BINARY_CONTROL_CHAR_REGEX = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/;
const UTF8_LATIN1_ARABIC_MOJIBAKE_REGEX = /(?:[\u00D8\u00D9][\u0080-\u00BF\u20AC\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u017D\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u017E\u0178])/g;
const UTF8_LATIN1_GENERAL_MOJIBAKE_REGEX = /(?:Ã[\u0080-\u00BF]|Â[\u0080-\u00BF]|Ð[\u0080-\u00BF]|Ñ[\u0080-\u00BF]|â€[\u0098-\u009F\u2122\u02DC\u201D\u201C])/g;

/**
 * Validates extracted PDF HTML or plain text before it enters WordEditor state, word counters,
 * undo/redo history, or syncLinkedDocumentFlow. Rejects raw binary streams, broken PDF headers,
 * replacement characters, and Latin-1 / CMap Mojibake.
 */
export function validateExtractedPdfContent(inputHtmlOrText: string): PdfContentValidationResult {
  if (!inputHtmlOrText || typeof inputHtmlOrText !== 'string') {
    return { isValid: true, reason: '', isBinaryOrHeader: false, isMojibake: false };
  }

  // Exclude safe embedded data-URI payloads (images) before scanning raw markup/text
  const withoutDataUris = inputHtmlOrText.replace(/data:image\/[a-zA-Z0-9+.-]+;base64,[A-Za-z0-9+/=\s]+/gi, ' ');

  if (BINARY_CONTROL_CHAR_REGEX.test(withoutDataUris)) {
    return {
      isValid: false,
      reason: 'تم رصد محارف تحكم أو بيانات ثنائية غير نصية في مخرجات PDF',
      isBinaryOrHeader: true,
      isMojibake: false,
    };
  }

  // Check raw string BEFORE stripping HTML tags so PDF dictionaries like <</Type /Catalog>> are not masked
  if (/%PDF-\d\.\d|%%EOF|\bstartxref\b|\bxref\s+\d+\s+\d+\b|\bendobj\b|\bendstream\b|\/FlateDecode\b|\/CIDFontType[02]?\b|\/ToUnicode\b|\/FontDescriptor\b|þÿ/.test(withoutDataUris)) {
    return {
      isValid: false,
      reason: 'تم رصد ترويسات أو كائنات PDF خام مكسورة في النص المستخرج',
      isBinaryOrHeader: true,
      isMojibake: false,
    };
  }

  // Strip ONLY legitimate HTML element tags (not arbitrary <...> brackets or PDF dictionaries)
  const plainText = withoutDataUris
    .replace(/<\/?(?:p|div|span|strong|em|b|i|u|s|sub|sup|h[1-6]|ul|ol|li|table|thead|tbody|tfoot|tr|td|th|blockquote|pre|a|br|hr|img|svg|path|g|rect|circle)\b[^>]*>/gi, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (!plainText) {
    return { isValid: true, reason: '', isBinaryOrHeader: false, isMojibake: false };
  }

  const primaryPdfMatch = RAW_PDF_HEADER_REGEX.test(plainText);
  const secondaryPdfHits = plainText.match(RAW_PDF_SECONDARY_TOKEN_REGEX)?.length || 0;
  if (primaryPdfMatch || secondaryPdfHits >= 2) {
    return {
      isValid: false,
      reason: 'تم رصد ترويسات أو وسوم بنية PDF خام بدلاً من النص المقروء',
      isBinaryOrHeader: true,
      isMojibake: false,
    };
  }

  const replacementHits = (plainText.match(/\uFFFD/g) || []).length;
  const puaHits = (plainText.match(/[\uE000-\uF8FF]/g) || []).length;
  if (replacementHits >= 2 || puaHits >= 3) {
    return {
      isValid: false,
      reason: 'رموز ترميز تالفة أو خطوط غير قابلة لفك التشفير في PDF',
      isBinaryOrHeader: false,
      isMojibake: true,
    };
  }

  const arabicMojibakeHits = (plainText.match(UTF8_LATIN1_ARABIC_MOJIBAKE_REGEX) || []).length;
  const generalMojibakeHits = (plainText.match(UTF8_LATIN1_GENERAL_MOJIBAKE_REGEX) || []).length;
  if (arabicMojibakeHits >= 3 || generalMojibakeHits >= 3) {
    return {
      isValid: false,
      reason: 'تم رصد نص مشوّه بترميز خاطئ (Mojibake / Latin-1)',
      isBinaryOrHeader: false,
      isMojibake: true,
    };
  }

  const nonWs = plainText.replace(/\s+/g, '');
  if (nonWs.length >= 16) {
    const latin1ExtCount = (nonWs.match(/[\u0080-\u00FF\u2500-\u257F\uFFFD]/g) || []).length;
    const arabicCount = (nonWs.match(/[\u0600-\u06FF]/g) || []).length;
    if (latin1ExtCount >= 6 && latin1ExtCount / nonWs.length >= 0.22 && arabicCount / nonWs.length < 0.25) {
      return {
        isValid: false,
        reason: 'نسبة مرتفعة من الرموز اللاتينية المشوّهة (Mojibake)',
        isBinaryOrHeader: false,
        isMojibake: true,
      };
    }

    const weirdSymbolCount = (nonWs.match(/[^\u0600-\u06FF\u0750-\u077F\u08A0-\u08FFA-Za-z0-9\u0660-\u0669.,،؛:!؟?\-—–/\\()\[\]{}«»"'@#$%&*+=_]/g) || []).length;
    if (weirdSymbolCount >= 8 && weirdSymbolCount / nonWs.length >= 0.28) {
      return {
        isValid: false,
        reason: 'نسبة مرتفعة من الرموز غير المفهومة أو البيانات الثنائية',
        isBinaryOrHeader: true,
        isMojibake: true,
      };
    }
  }

  return { isValid: true, reason: '', isBinaryOrHeader: false, isMojibake: false };
}

export interface PdfRecoverySession {
  id: string;
  title: string;
  rawBytes: Uint8Array;
  totalPages: number;
  corruptedPageNumbers: number[];
  scannedPageNumbers: number[];
  pendingPageNumbers: number[];
  completedPageNumbers: number[];
  failedPageNumbers: number[];
  cleanPageCount: number;
  isProcessing: boolean;
  currentProcessingPage: number | null;
  lastError: string | null;
  lastErrorCode: number | null;
  hasTimeoutError: boolean;
  errorKind: PdfErrorKind | null;
}

export interface RichPdfImportResult {
  html: string;
  totalPages: number;
  cleanPagesCount: number;
  recoveredPagesCount: number;
  pendingOcrPagesCount: number;
  failedPageNumbers?: number[];
  sessionId: string | null;
  ocrError: string | null;
  lastErrorCode?: number | null;
  hasTimeoutError?: boolean;
  errorKind?: PdfErrorKind | null;
  extractedMetadata?: Partial<WordDocumentState>;
}

const ARABIC_CHAR_REGEX = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;
const ARABIC_DIACRITIC_ONLY_REGEX = /^[\u064B-\u065F\u0670\u06D6-\u06ED\uFE70-\uFE7F]+$/;

// Valid 1-2 character Arabic particles/nouns used during OCR-corruption quality checks
const VALID_SHORT_ARABIC_WORDS = new Set([
  'و', 'في', 'من', 'عن', 'على', 'إلى', 'الى', 'أن', 'ان', 'إن', 'أو', 'او', 'لا', 'ما',
  'لم', 'لن', 'قد', 'هل', 'بل', 'ثم', 'مع', 'هو', 'هي', 'هم', 'هن', 'كل', 'أي', 'اي',
  'ذو', 'ذي', 'ذا', 'بن', 'أم', 'ام', 'أب', 'اب', 'أخ', 'اخ', 'يد', 'دم', 'فم', 'غد',
  'جد', 'حق', 'رد', 'ضد', 'نص', 'حد', 'سن', 'صف', 'خط', 'صك', 'له', 'لها', 'لهم', 'به',
  'بها', 'بهم', 'لو', 'كم', 'كي', 'يا', 'اذ', 'إذ', 'عد', 'تم', 'ضن', 'رد', 'سر', 'بر',
  'حج', 'عم', 'خو', 'بي', 'لي', 'في', 'هـ', 'م', 'س', 'ص', 'ق', 'ج', 'د', 'أ', 'ب', 'ت',
]);

// Map PUA + Isolated/Medial Arabic Presentation Form diacritics directly to combining marks BEFORE NFKC
// (Prevents NFKC from turning \uFE76 into " \u064E" or \uFE77 into "ـ\u064E")
const PUA_AND_PRESENTATION_MAP: Record<string, string> = {
  '\uE8D4': '\u0644',
  '\uE86B': '\u064B',
  '\uE827': '\u0651',
  '\uE828': '\u0652',
  '\uE829': '\u064E',
  '\uE82A': '\u064F',
  '\uE82B': '\u0650',
  '\uE82C': '\u064C',
  '\uE82D': '\u064D',
  '\uFE70': '\u064B',
  '\uFE71': '\u064B',
  '\uFE72': '\u064C',
  '\uFE73': '\u064C',
  '\uFE74': '\u064D',
  '\uFE76': '\u064E',
  '\uFE77': '\u064E',
  '\uFE78': '\u064F',
  '\uFE79': '\u064F',
  '\uFE7A': '\u0650',
  '\uFE7B': '\u0650',
  '\uFE7C': '\u0651',
  '\uFE7D': '\u0651',
  '\uFE7E': '\u0652',
  '\uFE7F': '\u0652',
  '\uFEFB': 'لا',
  '\uFEFC': 'لا',
  '\uFEF5': 'لآ',
  '\uFEF6': 'لآ',
  '\uFEF7': 'لأ',
  '\uFEF8': 'لأ',
  '\uFEF9': 'لإ',
  '\uFEFA': 'لإ',
  '\uFDF2': 'الله',
  '\uFDFA': 'صلى الله عليه وسلم',
};

export function escapePdfHtmlText(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function normalizePdfGlyphText(raw: string): string {
  if (!raw) return '';
  let mapped = '';
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    mapped += PUA_AND_PRESENTATION_MAP[ch] ?? ch;
  }
  return mapped
    .replace(/[\u200B-\u200F\u202A-\u202E\u2066-\u2069\u2060\u180E\uFEFF\u00AD]/g, '')
    .normalize('NFKC')
    .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, ' ')
    .replace(/(^|\s)([\u064B-\u065F\u0670]+)([\u0621-\u064A\u0671-\u06D3])/g, '$1$3$2')
    .normalize('NFC');
}

function canonicalizeArabicDiacriticsOrder(str: string): string {
  return str
    .replace(/([\u064B-\u0650\u0652\u0670])\u0651/g, '\u0651$1')
    .replace(/[\u064E-\u0650\u0652]\u064B/g, '\u064B')
    .replace(/\u064B[\u064E-\u0650\u0652]/g, '\u064B');
}

export const LAM_ALEF_SWAP_EVIDENCE_REGEX =
  /األ|اإل|اآل|اال[\u0621-\u064A\u064B-\u0652]|[\u0621-\u064A]ال[\u064B-\u0652]+(?=\s|$|[،؛.!؟:\)\]»"'])|(^|[\s(\[«"'])(?:إال|لئال|أوالً|مثالً|فضالً|أصالً|عقالً|بدالً|حاالً|خالل|عالقة|ثالثة|اسالم|إسالم|مالحظ|إعالم|استعالم|صالحية|استقالل|احتالل|إخالل|انحالل|استدالل|أوالد|تالوة|تالميذ|الالزم|الالئح|الالفت|هؤالء|ألن|ألجل|ألحد|ألسباب|إلدارة|إلجراء|إلعادة|إلثبات|إلصدار|إللغاء)(?=\s|$|[\u0621-\u064A،؛.!؟:\)\]»"'])/;

/**
 * Repairs Microsoft Word / Windows PDF / ToUnicode CMap Arabic ligature inversions where
 * two-character ligatures (مح, لح, لا, لأ, لإ, لآ, لم, ين) are emitted in visual LTR order (حم, حل, ال, أل, إل, آل, مل, ني).
 */
export function repairArabicVisualLigatureSwaps(
  text: string,
  forceLamAlefContext: boolean = false
): string {
  if (!text) return text;
  const hasSwapMarker =
    /حمكم|احملكم|عبدالسالم|اإلسالم|االسالم|الإلبتدائي|احلنظل|أمني\s+السر|املدع|املوضوع|املذكور|املحكم|احلكم|احلقوق/.test(
      text
    );
  const hasLamAlefSwap = forceLamAlefContext || LAM_ALEF_SWAP_EVIDENCE_REGEX.test(text);

  let out = text
    .replace(/حمكم/g, 'محكم')
    .replace(/احملكم/g, 'المحكم')
    .replace(/باحملكم/g, 'بالمحكم')
    .replace(/عبد\s*السالم/g, 'عبدالسلام')
    .replace(/الإلبتدائي/g, 'الابتدائي')
    .replace(/اإلسالم/g, 'الإسلام')
    .replace(/االسالم/g, 'الاسلام')
    .replace(/أمني\s+السر/g, 'أمين السر')
    .replace(/أميني\s+السر/g, 'أمين السر')
    .replace(/احلنظل/g, 'الحنظل')
    // 100%-unambiguous visual Lam-Alef inversions (impossible sequences in standard Arabic orthography)
    .replace(/األ/g, 'الأ')
    .replace(/اإل/g, 'الإ')
    .replace(/اآل/g, 'الآ')
    .replace(/اال(?=[\u0621-\u064A\u064B-\u0652])/g, 'الا')
    .replace(/([\u0621-\u064A])ال([\u064B-\u0652]+)(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1لا$2')
    .replace(/(^|[\s(\[«"'])إال(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1إلا')
    .replace(/(^|[\s(\[«"'])لئال(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1لئلا')
    .replace(/هؤالء/g, 'هؤلاء')
    .replace(/(^|[\s(\[«"'])(و|ف|ب|ك)?ال(?=\s+(?:بد|سيما|شك|ريب|حول|قوة|إله|أحد|شيء|يحق|يجوز|يمكن|يوجد|يزال|يزول|يقل|يزيد|يقبل|يصح|ينبغي|يخفى|يعدو|يتجاوز|تتجاوز|تقل|تزيد|تقبل|تزال|مانع|ضرر|بأس|مفر|غنى|أساس|علاقة|صحة|خلاف|أقل|أكثر|مناص|جدوى|محالة))(?=\s)/g, '$1$2لا')
    .replace(/خالل/g, 'خلال')
    .replace(/عالقة/g, 'علاقة')
    .replace(/عالقات/g, 'علاقات')
    .replace(/ثالثة/g, 'ثلاثة')
    .replace(/ثالثين/g, 'ثلاثين')
    .replace(/ثالثون/g, 'ثلاثون')
    .replace(/مالحظ/g, 'ملاحظ')
    .replace(/(^|[\s(\[وبلكف])إعالم/g, '$1إعلام')
    .replace(/(^|[\s(\[وبلكف])استعالم/g, '$1استعلام')
    .replace(/صالحية/g, 'صلاحية')
    .replace(/صالحيات/g, 'صلاحيات')
    .replace(/استقالل/g, 'استقلال')
    .replace(/احتالل/g, 'احتلال')
    .replace(/إخالل/g, 'إخلال')
    .replace(/انحالل/g, 'انحلال')
    .replace(/استدالل/g, 'استدلال')
    .replace(/أوالد/g, 'أولاد')
    .replace(/تالوة/g, 'تلاوة')
    .replace(/تالفي/g, 'تلافي')
    .replace(/تالميذ/g, 'تلاميذ')
    .replace(/الالزم/g, 'اللازم')
    .replace(/الالئح/g, 'اللائح')
    .replace(/الالفت/g, 'اللافت')
    .replace(/الالحق/g, 'اللاحق')
    .replace(/ماليين/g, 'ملايين')
    .replace(/مالبس/g, 'ملابس')
    .replace(/(^|[\s(\[وبلكف])ألن(ه|ها|هم|هما|هن|ني|نا|ك|كم)?(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1لأن$2')
    .replace(/(^|[\s(\[وبكف])أل(جل|حد|سباب|وراق|نواع|صحاب|حكام|فراد|عمال|غراض|مور)(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1لأ$2')
    .replace(/(^|[\s(\[وبكف])إل(دارة|جراء|جراءات|عادة|ثبات|صدار|لغاء|تمام|شعار|نشاء|نهاء|عداد|قامة|حالة|زالة|ضافة|بالغ|رفاق|يضاح|دخال|نجاز|سقاط|يقاف|عفاء|خلاء|مضاء|عالن|عالم)(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1لإ$2');

  if (hasSwapMarker) {
    out = out
      .replace(/(^|[\s(\[وبلكف])امل(دع|وضوع|ذكور|طلوب|حكم|قر|شار|ستند|ستأنف|ورث|ال|بلغ|كان|سأل|جني|توف|نقول|نازع|عترض|قيد|رفوع|وقر)/g, '$1الم$2')
      .replace(/(^|[\s(\[وبلكف])احل(ق|كم|مد|ال|ضر|ضور|صر|جز|دود|ماية|نظل|اصل|قيقي|ياة)/g, '$1الح$2')
      .replace(/(^|[\s(\[وبلكف])السالم(?=\s|$|[،.:\)])/g, '$1السلام');
  }

  if (hasLamAlefSwap) {
    out = out
      .replace(/(^|[\s(\[«"'])(و|ف|ب|ك)?ال(?=\s+[يتنأ][\u0621-\u064A]{2,})/g, '$1$2لا')
      .replace(/(^|[\s(\[«"'])أال(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1ألا')
      .replace(/(^|[\s(\[«"'])ولال(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1وللا')
      .replace(/(^|[\s(\[وبلكف])(محاو|تحوي|تعدي|تسهي|معام|مراس|احتما|اتصا|تساؤ|مشغو|مدخو|توصي|بطو|مؤه|تشكي|مداو|مقو)الت(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1$2لات')
      .replace(/(^|[\s(\[وبلكف])(الحق|الفت|الئق|الزم|كالم|بالغ)(?=اً|ا|\s|$|[،؛.!؟:\)\]»"'])/g, (_m, p1, word) => {
        const rep = word.replace(/ال/g, 'لا');
        return `${p1}${rep}`;
      })
      .replace(/(^|[\s(\[وبلكف])سالمة(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1سلامة')
      .replace(/(^|[\s(\[وبلكف])السالمة(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1السلامة')
      .replace(/(^|[\s(\[وبلكف])السالم(?=\s|$|[،؛.!؟:\)\]»"'])/g, '$1السلام');
  }

  return out;
}

export function repairSplitArabicWordFragments(text: string): string {
  if (!text) return text;
  return text
    .replace(/(^|[\s(\[«"'])([اأإآبتثجحخدذرزسشصضطظعغفقكلمنهيئ][\u064B-\u065F\u0670]*)\s+([\u0621-\u064A][\u064B-\u065F\u0670\u0640]*[\u0621-\u064A][\u064B-\u065F\u0670\u0640\u0621-\u064A]*)/g, (full, prefix, lead, rest, offset) => {
      const beforeContext = text.slice(Math.max(0, offset - 32), offset + prefix.length);
      if (/[0-9\u0660-\u0669]\s*$/.test(beforeContext)) return full;
      return `${prefix}${lead}${rest}`;
    })
    .replace(/(^|[\s(\[«"'])([\u0621-\u064A][\u064B-\u065F\u0670\u0640\u0621-\u064A]*[\u0621-\u064A][\u064B-\u065F\u0670]*)\s+([ةىئؤء][\u064B-\u065F\u0670]*)(?=$|[\s،؛.!؟:\)\]»"'])/g, '$1$2$3');
}

function repairVisualLtrArabicLineIfReversed(text: string): string {
  if (!text || !ARABIC_CHAR_REGEX.test(text)) return text;
  const logicalHits = (text.match(/(?:^|\s)(?:في|من|على|إلى|عن|أن|إن|التي|الذي|هذا|هذه|المادة|البند|رقم|بتاريخ|لا|ولا)(?=\s|$)/g) || []).length;
  const visualReversedHits = (text.match(/(?:^|\s)(?:يف|نم|ىلع|ىلإ|نع|نأ|نإ|يتلا|يذلا|اذه|ذهه|ةداملا|دنبلا|مقر|خيراتب|ملاسلا|ةيبرعلا|ةمكحملا)(?=\s|$)/g) || []).length;
  if (visualReversedHits < 2 || visualReversedHits <= logicalHits * 2) {
    return text;
  }

  // Flip visual-LTR Arabic segments back to logical RTL while keeping Latin/number runs intact
  const tokens = text.split(/(\s+)/);
  const flipped = tokens
    .reverse()
    .map((tok) => {
      if (!tok || /^\s+$/.test(tok)) return tok;
      if (ARABIC_CHAR_REGEX.test(tok) && !/[A-Za-z]/.test(tok)) {
        const chars = Array.from(tok).reverse().join('');
        return swapMirroredBrackets(chars);
      }
      return swapMirroredBrackets(tok);
    })
    .join('');

  return flipped;
}

/**
 * Cleans false intra-word spaces caused by negative font kerning on right-side Arabic letters
 * (notably Amiri PDF TJ spacing before 'ي') and restores RTL conjunction prefixes attached visually
 * to the right side of numeric dates (e.g. "2026/10/4و" -> "و2026/10/4").
 */
function repairRtlTokenArtifacts(text: string, forceLamAlefContext: boolean = false): string {
  let out = repairVisualLtrArabicLineIfReversed(text);
  out = stripKashidaBidiAndStrayDiacritics(out, {
    stripKashidaAndBidi: true,
    stripStrayDiacritics: true,
  });
  // Collapse stray spaces around numeric date slashes/hyphens inside multi-segment dates/refs, NOT leading list item "1 - 2026"
  out = out
    .replace(/(?!^\s*[0-9\u0660-\u0669]{1,3}\s*[\-\/]\s+)([0-9\u0660-\u0669])\s*([\/\-])\s*(?=[0-9\u0660-\u0669])/g, '$1$2')
    // Fix conjunction "و" serialized at right end of date/number inside a single PDF token
    .replace(/(^|[\s(\[])(\d{1,4}(?:[\/\-\.]\d{1,4})+)(و)(?=\s|$|[مهمـ،.:\)])/g, '$1$3$2')
    // Repair well-known Arabic Amiri TJ kerning splits right before medial/final 'ي'
    .replace(/(^|[\s(\[وبلكف])عر\s+(يض(?:ة|تين|ةً)?)(?=\s|$|[،.:\)])/g, '$1عر$2')
    .replace(/(^|[\s(\[وبلكف])صر\s+(يح(?:اً|ا)?)(?=\s|$|[،.:\)])/g, '$1صر$2')
    .replace(/(^|[\s(\[وبلكف])مصار\s+(يف(?:هم|ها|ه)?)(?=\s|$|[،.:\)])/g, '$1مصار$2')
    .replace(/(^|[\s(\[وبلكف])تعو\s+(يض(?:اً|ا)?)(?=\s|$|[،.:\)])/g, '$1تعو$2')
    .replace(/(^|[\s(\[وبلكف])طو\s+(يل(?:ة|اً|ا)?)(?=\s|$|[،.:\)])/g, '$1طو$2')
    .replace(/(^|[\s(\[وبلكف])الرعو\s+(ية)(?=\s|$|[،.:\)])/g, '$1الرعو$2')
    .replace(/(^|[\s(\[وبلكف])(ال)?ر\s+(يع)(?=\s|$|[،.:\)])/g, '$1$2ر$3')
    .replace(/(^|[\s(\[وبلكف])نور\s+(ية)(?=\s|$|[،.:\)])/g, '$1نور$2')
    .replace(/(^|[\s(\[وبلكف])ير\s+(يم)(?=\s|$|[،.:\)])/g, '$1ير$2')
    .replace(/(^|[\s(\[وبلكف])تغر\s+(يم(?:ه|هم|ها)?)(?=\s|$|[،.:\)])/g, '$1تغر$2')
    .replace(/(^|[\s(\[وبلكف])(ال)?جر\s+(ياني)(?=\s|$|[،.:\)])/g, '$1$2جر$3');

  out = reassembleSplitArabicWords(out);
  out = repairArabicVisualLigatureSwaps(out, forceLamAlefContext);
  out = normalizeBracketsPunctuationAndParagraphs(out, {
    fixBrackets: true,
    fixPunctuation: true,
    splitParagraphs: false,
  });
  return out;
}

function swapMirroredBrackets(text: string): string {
  return text.replace(/[()[\]{}«»]/g, (ch) => {
    switch (ch) {
      case '(':
        return ')';
      case ')':
        return '(';
      case '[':
        return ']';
      case ']':
        return '[';
      case '{':
        return '}';
      case '}':
        return '{';
      case '«':
        return '»';
      case '»':
        return '«';
      default:
        return ch;
    }
  });
}

function measureLineBracketStats(text: string): {
  normalPairs: number;
  invertedPairs: number;
  negBalance: number;
  isListMarkerOnly: boolean;
} {
  const normMatches = text.match(/\([^()]*\)|\[[^\[\]]*\]|«[^«»]*»/g);
  const invMatches = text.match(/\)[^()]*\(|\]\[|»[^«»]*«/g);
  const isListMarkerOnly =
    /^\s*(?:\d{1,2}|[\u0660-\u0669]{1,2}|[أ-ي]|[a-zA-Z])\)\s/.test(text) &&
    !text.includes('(');

  let bal = 0;
  let negBalance = 0;
  for (const ch of text) {
    if (ch === '(' || ch === '[' || ch === '«') bal++;
    else if (ch === ')' || ch === ']' || ch === '»') {
      bal--;
      if (bal < 0) negBalance++;
    }
  }
  return {
    normalPairs: normMatches ? normMatches.length : 0,
    invertedPairs: invMatches ? invMatches.length : 0,
    negBalance: isListMarkerOnly ? 0 : negBalance,
    isListMarkerOnly,
  };
}

function fixArabicParenthesisBalance(lines: PdfExtractedLine[]): void {
  let pageNormalPairs = 0;
  let pageInvertedPairs = 0;
  let pageUnclosedFlipScore = 0;

  for (const line of lines) {
    if (!line.hasArabic) continue;
    const stats = measureLineBracketStats(line.text);
    pageNormalPairs += stats.normalPairs;
    pageInvertedPairs += stats.invertedPairs;
    if (stats.normalPairs === 0 && stats.invertedPairs === 0) {
      pageUnclosedFlipScore += stats.negBalance;
    }
  }

  const mirrorEntirePage = pageInvertedPairs > pageNormalPairs || (pageNormalPairs === 0 && pageUnclosedFlipScore > 0);

  for (const line of lines) {
    if (!line.hasArabic) continue;
    const stats = measureLineBracketStats(line.text);
    if (stats.isListMarkerOnly) continue;
    if (mirrorEntirePage || stats.invertedPairs > stats.normalPairs || (stats.normalPairs === 0 && stats.negBalance > 0)) {
      line.text = swapMirroredBrackets(line.text);
      if (line.runs) {
        line.runs.forEach((r) => {
          r.text = swapMirroredBrackets(r.text);
        });
      }
    }
  }
}

interface PdfResolvedFontInfo {
  fontFamily: string;
  isBold: boolean;
  isItalic: boolean;
}

const KNOWN_PDF_ARABIC_WEB_FONTS: Array<{ test: RegExp; stack: string }> = [
  { test: /\bamiri\s*quran\b/i, stack: "'Amiri Quran', 'Amiri', serif" },
  { test: /\bamiri\b/i, stack: "'Amiri', 'Noto Naskh Arabic', serif" },
  { test: /\bcairo\b/i, stack: "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif" },
  { test: /\btajawal\b/i, stack: "'Tajawal', 'Cairo', sans-serif" },
  { test: /\bibm\s*plex\s*sans\s*arabic\b/i, stack: "'IBM Plex Sans Arabic', 'Cairo', 'Tajawal', sans-serif" },
  { test: /\bnoto\s*naskh\s*arabic\b/i, stack: "'Noto Naskh Arabic', 'Amiri', serif" },
  { test: /\bnoto\s*kufi\s*arabic\b/i, stack: "'Noto Kufi Arabic', 'Cairo', sans-serif" },
  { test: /\bnoto\s*sans\s*arabic\b/i, stack: "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif" },
  { test: /\bnoto\s*nastaliq\b/i, stack: "'Noto Nastaliq Urdu', 'Amiri', serif" },
  { test: /\balmarai\b/i, stack: "'Almarai', 'Cairo', sans-serif" },
  { test: /\bel\s*messiri\b/i, stack: "'El Messiri', 'Cairo', sans-serif" },
  { test: /\bmarkazi\s*text\b/i, stack: "'Markazi Text', 'Noto Naskh Arabic', 'Amiri', serif" },
  { test: /\breadex\s*pro\b/i, stack: "'Readex Pro', 'Cairo', 'Tajawal', sans-serif" },
  { test: /\bchanga\b/i, stack: "'Changa', 'Cairo', 'Tajawal', sans-serif" },
  { test: /\bmada\b/i, stack: "'Mada', 'Cairo', 'Tajawal', sans-serif" },
  { test: /\bscheherazade\b/i, stack: "'Scheherazade New', 'Noto Naskh Arabic', 'Amiri', serif" },
  { test: /\bharmattan\b/i, stack: "'Harmattan', 'Noto Naskh Arabic', serif" },
  { test: /\blateef\b/i, stack: "'Lateef', 'Noto Naskh Arabic', serif" },
  { test: /\baref\s*ruqaa\s*ink\b/i, stack: "'Aref Ruqaa Ink', 'Aref Ruqaa', cursive, serif" },
  { test: /\baref\s*ruqaa\b/i, stack: "'Aref Ruqaa', 'Noto Naskh Arabic', cursive, serif" },
  { test: /\breem\s*kufi\b/i, stack: "'Reem Kufi', 'Noto Kufi Arabic', sans-serif" },
  { test: /\bkufam\b/i, stack: "'Kufam', 'Cairo', sans-serif" },
  { test: /\blalezar\b/i, stack: "'Lalezar', 'Cairo', sans-serif" },
  { test: /\bvazirmatn|vazir\b/i, stack: "'Vazirmatn', 'Cairo', sans-serif" },
  { test: /\bplaypen\s*sans\s*arabic\b/i, stack: "'Playpen Sans Arabic', 'Cairo', cursive" },
  // Classical/Office Arabic Naskh & Serif fonts -> map to sturdy Noto Naskh Arabic (never thin/shrunken)
  {
    test: /\b(?:traditional\s*arabic|simplified\s*arabic|arabic\s*typesetting|sakkal\s*majalla|andalus|adobe\s*arabic|decotype|lotus|badr|sultan|xb\s*yas|xb\s*zar|axt|times\s*new\s*roman|times|georgia|cambria|garamond|palatino)\b/i,
    stack: "'Noto Naskh Arabic', 'Amiri', serif",
  },
  // Office / System Sans-serif Arabic & Latin fonts -> map to crisp cohesive Cairo + IBM Plex Sans Arabic
  {
    test: /\b(?:arial|tahoma|calibri|segoe\s*ui|helvetica|verdana|roboto|dejavu\s*sans|geeza\s*pro|al\s*mohanad|almohanad|ae_almohanad|yakout|droid\s*arabic\s*kufi|kufi)\b/i,
    stack: "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  },
  { test: /\bcourier\b/i, stack: "'Courier New', 'Cairo', monospace" },
];

function cleanPdfFontDescriptorName(raw: string): string {
  return raw
    .replace(/^[A-Za-z]{6}\+/, '')
    .replace(/[,_]/g, ' ')
    .replace(/([a-z])([A-Z])/g, '$1 $2')
    .replace(/-(?:Regular|Roman|Normal|Medium|Medi|SemiBold|DemiBold|Demi|Bold|ExtraBold|UltraBold|Black|Heavy|Light|Thin|Italic|Oblique|Slanted|BoldItalic|BI|BD|IT|MT|PSMT|PS|Std|Pro|W\d+)\b/gi, '')
    .replace(/\b(?:MT|PSMT|PS|Std|Pro)\b/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

interface PdfFontObjMeta {
  name?: string;
  bold?: boolean;
  black?: boolean;
  italic?: boolean;
}

function resolvePdfItemFont(
  rawFontId: string,
  styles?: Record<string, any>,
  extraFontMeta?: Record<string, PdfFontObjMeta>
): PdfResolvedFontInfo {
  const styleFamily = String(styles?.[rawFontId]?.fontFamily || '');
  const meta = extraFontMeta?.[rawFontId];
  const objName = String(meta?.name || '');
  const combined = `${objName} ${styleFamily} ${rawFontId}`.trim();

  const isBold =
    Boolean(meta?.bold || meta?.black) ||
    /(?:bold|black|heavy|semibold|demibold|demi|medi|medium|extrab|ultrab|-bd\b|\bw[6-9]\b|\b[6-9]00\b)/i.test(combined);
  const isItalic =
    Boolean(meta?.italic) || /(?:italic|oblique|slanted|-it\b)/i.test(combined);

  const candidates = [objName, styleFamily, rawFontId]
    .map(cleanPdfFontDescriptorName)
    .filter(Boolean);

  for (const cand of candidates) {
    for (const entry of KNOWN_PDF_ARABIC_WEB_FONTS) {
      if (entry.test.test(cand)) {
        return { fontFamily: entry.stack, isBold, isItalic };
      }
    }
  }

  const lowerStyle = styleFamily.toLowerCase();
  if (lowerStyle === 'monospace' || /\bmonospace\b/.test(lowerStyle)) {
    return { fontFamily: "'Courier New', 'Cairo', monospace", isBold, isItalic };
  }

  // Formal cohesive Arabic Naskh default (clean weight steps 400/600/700, crisp diacritics & symbols)
  return { fontFamily: "'Noto Naskh Arabic', 'Amiri', 'Cairo', serif", isBold, isItalic };
}

interface RawGlyphItem {
  text: string;
  x: number;
  y: number;
  w: number;
  streamIndex: number;
  fontSize: number;
  fontFamily: string;
  isBold: boolean;
  isItalic?: boolean;
  isDiacriticOnly: boolean;
  isSpaceOnly: boolean;
}

interface LineCluster {
  baseY: number;
  y: number;
  items: RawGlyphItem[];
}

function shouldInsertGapSpace(prevText: string, currText: string, gapPx: number, fontSize: number): boolean {
  if (!prevText || !currText) return false;
  if (/\s$/.test(prevText) || /^\s/.test(currText)) return false;
  if (ARABIC_DIACRITIC_ONLY_REGEX.test(currText.trim())) return false;

  const spaceThreshold = Math.max(1.8, fontSize * 0.17);
  if (gapPx <= spaceThreshold) return false;

  if (/^[0-9\u0660-\u0669]$/.test(prevText.slice(-1)) && /^[0-9\u0660-\u0669]$/.test(currText[0]) && gapPx < fontSize * 0.25) {
    return false;
  }

  return true;
}

const STRONG_LTR_ITEM_REGEX = /[A-Za-z0-9\u0660-\u0669]/;
const DATE_OR_NUM_BRIDGE_REGEX = /^[/\-.,:%]+$/;

function classifyGlyphScript(text: string): 'rtl' | 'ltr' | 'neutral' {
  const hasAr = ARABIC_CHAR_REGEX.test(text);
  const hasLtrOrNum = STRONG_LTR_ITEM_REGEX.test(text);
  if (hasAr && !hasLtrOrNum) return 'rtl';
  if (hasLtrOrNum && !hasAr) return 'ltr';
  if (hasAr) return 'rtl';
  return 'neutral';
}

interface OrderedRunUnit {
  x: number;
  w: number;
  streamIndex: number;
  fontSize: number;
  fontFamily: string;
  isBold: boolean;
  isItalic?: boolean;
  text: string;
  isSpaceOnly: boolean;
}

function groupRtlVisualUnits(visibleOrSpaceItems: RawGlyphItem[]): OrderedRunUnit[] {
  // Sort left-to-right first so contiguous visual LTR glyph tokens (Latin words, numbers, Hijri/Gregorian dates)
  // are fused left-to-right before arranging all units Right-to-Left on the Arabic line.
  const ltrSorted = visibleOrSpaceItems.map((it) => ({ ...it })).sort((a, b) => {
    const d = a.x - b.x;
    if (Math.abs(d) > 0.35) return d;
    return a.streamIndex - b.streamIndex;
  });
  const units: OrderedRunUnit[] = [];

  let i = 0;
  while (i < ltrSorted.length) {
    const cur = ltrSorted[i];
    if (cur.isSpaceOnly) {
      units.push({
        x: cur.x,
        w: cur.w,
        streamIndex: cur.streamIndex,
        fontSize: cur.fontSize,
        fontFamily: cur.fontFamily,
        isBold: cur.isBold,
        isItalic: cur.isItalic,
        text: cur.text,
        isSpaceOnly: true,
      });
      i++;
      continue;
    }

    const curScript = classifyGlyphScript(cur.text);
    if (curScript !== 'ltr') {
      units.push({
        x: cur.x,
        w: cur.w,
        streamIndex: cur.streamIndex,
        fontSize: cur.fontSize,
        fontFamily: cur.fontFamily,
        isBold: cur.isBold,
        isItalic: cur.isItalic,
        text: cur.text,
        isSpaceOnly: false,
      });
      i++;
      continue;
    }

    // Group contiguous visual LTR tokens + small numeric bridge separators (/ - . : , %)
    // when they share compatible style
    let combinedText = cur.text;
    let groupMinX = cur.x;
    let groupMaxX = cur.x + cur.w;
    let maxFont = cur.fontSize;
    const baseFamily = cur.fontFamily;
    const baseStreamIdx = cur.streamIndex;
    let allBold = cur.isBold;
    let allItalic = Boolean(cur.isItalic);
    let j = i + 1;

    while (j < ltrSorted.length) {
      const next = ltrSorted[j];
      if (next.isSpaceOnly) {
        const peek = ltrSorted[j + 1];
        if (
          peek &&
          !peek.isSpaceOnly &&
          classifyGlyphScript(peek.text) === 'ltr' &&
          peek.isBold === allBold &&
          Math.abs(peek.fontSize - maxFont) < 0.8
        ) {
          const gapAcrossSpace = peek.x - groupMaxX;
          if (gapAcrossSpace <= Math.max(maxFont, peek.fontSize) * 1.45) {
            combinedText += ' ' + peek.text;
            groupMaxX = Math.max(groupMaxX, peek.x + peek.w);
            maxFont = Math.max(maxFont, peek.fontSize);
            allItalic = allItalic && Boolean(peek.isItalic);
            j += 2;
            continue;
          }
        }
        break;
      }

      const nextScript = classifyGlyphScript(next.text);
      const gap = next.x - groupMaxX;
      if (gap > Math.max(maxFont, next.fontSize) * 1.35) {
        break;
      }

      if (nextScript === 'ltr' && next.isBold === allBold && Math.abs(next.fontSize - maxFont) < 0.8) {
        const needsSpace =
          shouldInsertGapSpace(combinedText, next.text, gap, Math.max(maxFont, next.fontSize));
        combinedText += (needsSpace ? ' ' : '') + next.text;
        groupMaxX = Math.max(groupMaxX, next.x + next.w);
        maxFont = Math.max(maxFont, next.fontSize);
        allItalic = allItalic && Boolean(next.isItalic);
        j++;
        continue;
      }

      if (nextScript === 'neutral' && DATE_OR_NUM_BRIDGE_REGEX.test(next.text.trim())) {
        const after = ltrSorted[j + 1];
        // Only bridge tight intra-number/date punctuation (e.g. 2026/10/25), NOT list separators like "1- 2026"
        if (
          after &&
          !after.isSpaceOnly &&
          classifyGlyphScript(after.text) === 'ltr' &&
          next.x - groupMaxX <= maxFont * 0.4 &&
          after.x - (next.x + next.w) <= Math.max(maxFont, after.fontSize) * 0.45
        ) {
          combinedText += next.text.trim() + after.text;
          groupMaxX = Math.max(groupMaxX, after.x + after.w);
          maxFont = Math.max(maxFont, after.fontSize);
          allBold = allBold && after.isBold;
          allItalic = allItalic && Boolean(after.isItalic);
          j += 2;
          continue;
        }
      }

      break;
    }

    units.push({
      x: groupMinX,
      w: Math.max(0, groupMaxX - groupMinX),
      streamIndex: baseStreamIdx,
      fontSize: maxFont,
      fontFamily: baseFamily,
      isBold: allBold,
      isItalic: allItalic,
      text: combinedText,
      isSpaceOnly: false,
    });
    i = j;
  }

  // Sort units strictly Right-to-Left by descending X coordinate for Arabic lines
  // If two glyphs share virtually the same origin X (e.g. split Lam-Alef glyphs), preserve stream order
  units.sort((a, b) => {
    const xDiff = b.x - a.x;
    if (Math.abs(xDiff) > 0.45) return xDiff;
    return a.streamIndex - b.streamIndex;
  });
  return units;
}

function assembleLineItems(cluster: LineCluster, pageWidth: number, medianSize: number): PdfExtractedLine | null {
  const rawItems = cluster.items;
  if (rawItems.length === 0) return null;

  const combinedProbe = rawItems.map((it) => it.text).join('');
  const hasArabic = ARABIC_CHAR_REGEX.test(combinedProbe);

  const visibleOrSpaceItems = rawItems.filter((it) => !it.isDiacriticOnly);
  const glyphItems = visibleOrSpaceItems.filter((it) => !it.isSpaceOnly);
  const diacriticItems = rawItems.filter((it) => it.isDiacriticOnly);

  if (glyphItems.length === 0) return null;

  const baseCopy = visibleOrSpaceItems.map((it) => ({ ...it }));
  const glyphsForDiacritics = baseCopy.filter((it) => !it.isSpaceOnly);

  if (diacriticItems.length > 0 && glyphsForDiacritics.length > 0) {
    for (const d of diacriticItems) {
      const diacStr = d.text.trim();
      const dCenter = d.x + d.w / 2;
      let bestTarget: RawGlyphItem | null = null;
      let bestScore = Infinity;

      if (hasArabic && diacStr === '\u064B') {
        for (const b of glyphsForDiacritics) {
          const bRightEdge = b.x + b.w;
          const tailChar = b.text.trim().slice(-1);
          const isTanwinHost = /[اأإآىةء]/.test(tailChar);
          if (isTanwinHost && b.x >= d.x - 1.5 && b.x - d.x <= Math.max(5.5, b.fontSize * 0.36)) {
            const dist = Math.abs(b.x - d.x);
            if (dist < bestScore) {
              bestScore = dist;
              bestTarget = b;
            }
          }
          if (isTanwinHost && dCenter >= b.x - 1.5 && dCenter <= bRightEdge + 1.5) {
            bestTarget = b;
            bestScore = 0;
            break;
          }
        }
      }

      if (!bestTarget) {
        bestScore = Infinity;
        for (const b of glyphsForDiacritics) {
          const left = b.x - 1.2;
          const right = b.x + Math.max(b.w, 1) + 1.2;
          if (dCenter >= left && dCenter <= right) {
            const dist = Math.abs(dCenter - (b.x + b.w / 2));
            if (dist < bestScore) {
              bestScore = dist;
              bestTarget = b;
            }
          }
        }
      }

      if (!bestTarget) {
        bestScore = Infinity;
        for (const b of glyphsForDiacritics) {
          const dist = Math.min(
            Math.abs(dCenter - b.x),
            Math.abs(dCenter - (b.x + b.w)),
            Math.abs(dCenter - (b.x + b.w / 2))
          );
          if (dist < bestScore && dist <= Math.max(6, b.fontSize * 0.65)) {
            bestScore = dist;
            bestTarget = b;
          }
        }
      }

      if (bestTarget) {
        bestTarget.text = canonicalizeArabicDiacriticsOrder(`${bestTarget.text}${diacStr}`);
      }
    }
  }

  const orderedUnits: OrderedRunUnit[] = hasArabic
    ? groupRtlVisualUnits(baseCopy)
    : baseCopy
        .map((it) => ({
          x: it.x,
          w: it.w,
          streamIndex: it.streamIndex,
          fontSize: it.fontSize,
          fontFamily: it.fontFamily,
          isBold: it.isBold,
          isItalic: it.isItalic,
          text: it.text,
          isSpaceOnly: it.isSpaceOnly,
        }))
        .sort((a, b) => {
          const d = a.x - b.x;
          if (Math.abs(d) > 0.35) return d;
          return a.streamIndex - b.streamIndex;
        });

  const nonSpaceUnits = orderedUnits.filter((it) => !it.isSpaceOnly);
  if (nonSpaceUnits.length === 0) return null;

  let assembled = '';
  let minX = Infinity;
  let maxX = -Infinity;
  let lastGlyph: OrderedRunUnit | null = null;
  let pendingExplicitSpace = false;

  // Track styled inline runs to preserve bold lead-ins, mixed sizes, and mixed fonts within lines
  const rawRuns: PdfStyledRun[] = [];
  const pushToRuns = (txt: string, unit: OrderedRunUnit) => {
    if (!txt) return;
    const prev = rawRuns[rawRuns.length - 1];
    if (
      prev &&
      prev.isBold === unit.isBold &&
      prev.isItalic === Boolean(unit.isItalic) &&
      Math.abs(prev.fontSize - unit.fontSize) < 0.5 &&
      prev.fontFamily === unit.fontFamily
    ) {
      prev.text += txt;
    } else {
      rawRuns.push({
        text: txt,
        isBold: unit.isBold,
        isItalic: Boolean(unit.isItalic),
        fontSize: unit.fontSize,
        fontFamily: unit.fontFamily,
      });
    }
  };

  // Track horizontal column segments for PDF table reconstruction
  const segments: PdfLineSegment[] = [];
  let segText = '';
  let segMinX = Infinity;
  let segMaxX = -Infinity;
  const LEADING_LIST_MARKER_ONLY_REGEX =
    /^(?:[0-9\u0660-\u0669]{1,3}[\.\-\)\/:]?|\([0-9\u0660-\u0669]{1,3}\)|[\[\(]?[أ-يa-zA-Z][\.\-\)\/:]?|[\u2022\u25CF\u25CB\u25AA\u25AB\u25A0\u25A1\u2756\u25C4\u2713•○●▪▫■□❖►\-*])$/;

  for (const item of orderedUnits) {
    if (item.isSpaceOnly) {
      if (lastGlyph) {
        pendingExplicitSpace = true;
      }
      continue;
    }

    if (item.x < minX) minX = item.x;
    if (item.x + item.w > maxX) maxX = item.x + item.w;

    if (!lastGlyph) {
      assembled = item.text;
      pushToRuns(item.text, item);
      segText = item.text;
      segMinX = item.x;
      segMaxX = item.x + item.w;
      lastGlyph = item;
      pendingExplicitSpace = false;
      continue;
    }

    const gap = hasArabic
      ? lastGlyph.x - (item.x + item.w)
      : item.x - (lastGlyph.x + lastGlyph.w);

    const maxItemFont = Math.max(lastGlyph.fontSize, item.fontSize);
    const trimmedLeadingSeg = segText.trim();
    const isLeadingMarkerTabGap =
      segments.length === 0 &&
      trimmedLeadingSeg.length <= 10 &&
      LEADING_LIST_MARKER_ONLY_REGEX.test(trimmedLeadingSeg);
    const isWideColumnGap = !isLeadingMarkerTabGap && gap > Math.max(maxItemFont * 4.2, 42);
    const needsSpace =
      pendingExplicitSpace ||
      isLeadingMarkerTabGap ||
      shouldInsertGapSpace(assembled, item.text, gap, maxItemFont);

    if (isWideColumnGap) {
      if (trimmedLeadingSeg) {
        segments.push({ text: trimmedLeadingSeg, minX: segMinX, maxX: segMaxX });
      }
      segText = item.text;
      segMinX = item.x;
      segMaxX = item.x + item.w;
    } else {
      segText += (needsSpace && !/\s$/.test(segText) && !/^\s/.test(item.text) ? ' ' : '') + item.text;
      segMinX = Math.min(segMinX, item.x);
      segMaxX = Math.max(segMaxX, item.x + item.w);
    }

    if ((isWideColumnGap || needsSpace) && !/\s$/.test(assembled) && !/^\s/.test(item.text)) {
      assembled += ' ' + item.text;
      pushToRuns(' ' + item.text, item);
    } else {
      assembled += item.text;
      pushToRuns(item.text, item);
    }

    lastGlyph = item;
    pendingExplicitSpace = false;
  }

  if (segText.trim()) {
    segments.push({ text: segText.trim(), minX: segMinX, maxX: segMaxX });
  }

  const normalizeRunText = (t: string): string => {
    let r = canonicalizeArabicDiacriticsOrder(t)
      .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, ' ')
      .replace(/[\u200B-\u200F\u202A-\u202E\u2066-\u2069\u2060\u180E\uFEFF\u00AD]/g, '')
      .replace(/\s+([\u064B-\u065F\u0670])/g, '$1')
      .replace(/ {2,}/g, ' ')
      .normalize('NFC');
    if (hasArabic) r = repairRtlTokenArtifacts(r);
    return r;
  };

  let cleaned = normalizeRunText(assembled).trim();
  if (hasArabic) {
    for (const s of segments) {
      s.text = normalizeRunText(s.text).trim();
    }
  }

  if (!cleaned) return null;

  // Compute character-weighted dominant fontSize and fontFamily for the line
  const sizeCharWeights = new Map<number, number>();
  const familyCharWeights = new Map<string, number>();
  let boldWeightChars = 0;
  let italicWeightChars = 0;
  let totalTextChars = 0;

  for (const it of nonSpaceUnits) {
    const len = Math.max(1, it.text.trim().length);
    totalTextChars += len;
    if (it.isBold) boldWeightChars += len;
    if (it.isItalic) italicWeightChars += len;
    const roundedSize = Math.round(it.fontSize * 2) / 2;
    sizeCharWeights.set(roundedSize, (sizeCharWeights.get(roundedSize) || 0) + len);
    familyCharWeights.set(it.fontFamily, (familyCharWeights.get(it.fontFamily) || 0) + len);
  }

  let dominantLineSize = nonSpaceUnits[0].fontSize;
  let bestSizeWeight = -1;
  sizeCharWeights.forEach((w, sz) => {
    if (w > bestSizeWeight) {
      bestSizeWeight = w;
      dominantLineSize = sz;
    }
  });

  let dominantLineFamily = nonSpaceUnits[0].fontFamily;
  let bestFamWeight = -1;
  familyCharWeights.forEach((w, fam) => {
    if (w > bestFamWeight) {
      bestFamWeight = w;
      dominantLineFamily = fam;
    }
  });

  const allBold = totalTextChars > 0 && boldWeightChars / totalTextChars >= 0.72;
  const allItalic = totalTextChars > 0 && italicWeightChars / totalTextChars >= 0.72;

  const cleanedRuns: PdfStyledRun[] = [];
  for (const r of rawRuns) {
    const txt = normalizeRunText(r.text);
    if (!txt) continue;
    const prev = cleanedRuns[cleanedRuns.length - 1];
    if (
      prev &&
      prev.isBold === r.isBold &&
      prev.isItalic === r.isItalic &&
      Math.abs(prev.fontSize - r.fontSize) < 0.5 &&
      prev.fontFamily === r.fontFamily
    ) {
      prev.text += txt;
    } else {
      cleanedRuns.push({ ...r, text: txt });
    }
  }
  const hasRichRuns =
    cleanedRuns.length > 1 &&
    cleanedRuns.some(
      (r) =>
        r.isBold !== allBold ||
        r.isItalic !== allItalic ||
        Math.abs(r.fontSize - dominantLineSize) >= 0.5 ||
        r.fontFamily !== dominantLineFamily
    );

  // Provisional alignment (refined with full page column bounds in refinePageLinesLayout)
  const lineCenterX = (minX + maxX) / 2;
  const lineWidth = Math.max(0, maxX - minX);
  const isCentered =
    pageWidth > 0 &&
    lineWidth < pageWidth * 0.65 &&
    minX > pageWidth * 0.18 &&
    maxX < pageWidth * 0.82 &&
    Math.abs(lineCenterX - pageWidth / 2) <= pageWidth * 0.06;

  let align: 'right' | 'center' | 'left' | 'justify' = hasArabic ? 'right' : 'left';
  if (isCentered) align = 'center';

  let headingLevel: 0 | 1 | 2 | 3 = 0;
  if (dominantLineSize >= medianSize + 4.5 && cleaned.length <= 150) {
    headingLevel = 1;
  } else if (dominantLineSize >= medianSize + 2.0 && cleaned.length <= 150) {
    headingLevel = 2;
  } else if (allBold && (isCentered || lineWidth < pageWidth * 0.58 || /:\s*$/.test(cleaned)) && cleaned.length <= 95 && segments.length <= 1) {
    headingLevel = 3;
  }

  return {
    y: cluster.y,
    minX: Number.isFinite(minX) ? minX : 0,
    maxX: Number.isFinite(maxX) ? maxX : 0,
    fontSize: dominantLineSize,
    fontFamily: dominantLineFamily,
    isBold: allBold,
    isItalic: allItalic,
    hasArabic,
    isHeading: headingLevel > 0,
    headingLevel,
    isCentered,
    align,
    text: cleaned,
    runs: hasRichRuns ? cleanedRuns : undefined,
    segments: segments.length > 1 ? segments : undefined,
  };
}

interface PageLayoutMetricsCtx {
  colLeftX: number;
  colRightX: number;
  colSpan: number;
  medianLineStep: number;
}

function computePageLayoutMetrics(lines: PdfExtractedLine[], pageWidth: number, medianSize: number): PageLayoutMetricsCtx {
  const validLines = lines.filter((l) => l.maxX > l.minX && (!l.segments || l.segments.length <= 1));
  if (validLines.length === 0) {
    return {
      colLeftX: Math.max(24, pageWidth * 0.08),
      colRightX: Math.max(120, pageWidth * 0.92),
      colSpan: Math.max(100, pageWidth * 0.84),
      medianLineStep: medianSize * 1.45,
    };
  }

  const sortedMinX = validLines.map((l) => l.minX).sort((a, b) => a - b);
  const sortedMaxX = validLines.map((l) => l.maxX).sort((a, b) => a - b);
  const colLeftX = sortedMinX[Math.floor(sortedMinX.length * 0.08)] ?? sortedMinX[0];
  const colRightX = sortedMaxX[Math.min(sortedMaxX.length - 1, Math.floor(sortedMaxX.length * 0.92))] ?? sortedMaxX[sortedMaxX.length - 1];
  const colSpan = Math.max(100, colRightX - colLeftX);

  const stepSamples: number[] = [];
  for (let i = 1; i < lines.length; i++) {
    const dy = lines[i - 1].y - lines[i].y;
    const baseSz = Math.max(lines[i - 1].fontSize, lines[i].fontSize);
    if (dy >= baseSz * 0.85 && dy <= baseSz * 2.2) {
      stepSamples.push(dy);
    }
  }
  stepSamples.sort((a, b) => a - b);
  const medianLineStep = stepSamples.length > 0 ? stepSamples[Math.floor(stepSamples.length / 2)] : medianSize * 1.45;

  return { colLeftX, colRightX, colSpan, medianLineStep };
}

function refinePageLinesLayout(lines: PdfExtractedLine[], pageWidth: number, medianSize: number): PageLayoutMetricsCtx {
  const ctx = computePageLayoutMetrics(lines, pageWidth, medianSize);
  const { colLeftX, colRightX, colSpan } = ctx;
  const colCenterX = (colLeftX + colRightX) / 2;

  for (const line of lines) {
    const lineWidth = Math.max(0, line.maxX - line.minX);
    const rightGap = colRightX - line.maxX;
    const leftGap = line.minX - colLeftX;
    const startGap = line.hasArabic ? Math.abs(rightGap) : Math.abs(leftGap);
    const startTolerance = Math.max(18, line.fontSize * 1.45);
    const isFlushAtStart = startGap <= startTolerance;

    const minCenterInset = Math.max(22, line.fontSize * 1.7);
    const lineCenterX = (line.minX + line.maxX) / 2;
    const isCentered =
      !isFlushAtStart &&
      rightGap > minCenterInset &&
      leftGap > minCenterInset &&
      lineWidth < colSpan * 0.86 &&
      Math.abs(lineCenterX - colCenterX) <= Math.max(20, colSpan * 0.08);

    let align: 'right' | 'center' | 'left' | 'justify' = line.hasArabic ? 'right' : 'left';
    if (isCentered) {
      align = 'center';
    } else if (
      line.hasArabic &&
      !isFlushAtStart &&
      rightGap > colSpan * 0.36 &&
      Math.abs(leftGap) <= Math.max(24, line.fontSize * 1.8)
    ) {
      align = 'left';
    } else if (
      !line.hasArabic &&
      !isFlushAtStart &&
      leftGap > colSpan * 0.36 &&
      Math.abs(rightGap) <= Math.max(24, line.fontSize * 1.8)
    ) {
      align = 'right';
    }

    line.isCentered = isCentered;
    line.align = align;

    let headingLevel: 0 | 1 | 2 | 3 = 0;
    if (line.fontSize >= medianSize + 4.5 && line.text.length <= 150) {
      headingLevel = 1;
    } else if (line.fontSize >= medianSize + 2.0 && line.text.length <= 150) {
      headingLevel = 2;
    } else if (
      line.isBold &&
      (isCentered || lineWidth < colSpan * 0.62 || /:\s*$/.test(line.text)) &&
      line.text.length <= 95 &&
      (!line.segments || line.segments.length <= 1)
    ) {
      headingLevel = 3;
    }
    line.headingLevel = headingLevel;
    line.isHeading = headingLevel > 0;
  }

  return ctx;
}

const CLAUSE_OR_LIST_STARTER_REGEX =
  /^(?:(?:\d{1,3}|[\u0660-\u0669]{1,3})\s*[\.\-\)\/:–—](?:\s|$)|[\(\[]\s*(?:\d{1,3}|[\u0660-\u0669]{1,3}|[أ-يa-zA-Z])\s*[\)\]](?:\s|$)|[أبجدهوزحطيكلمنسعفصقرشتثخذضظغ]\s*[\.\-\)\/:](?:\s|$)|[\u2022\u25CF\u25CB\u25AA\u25AB\u25A0\u25A1\u2756\u25C4\u2713•○●▪▫■□❖►]|[-*]\s|(?:أولاً|ثانياً|ثالثاً|رابعاً|خامساً|سادساً|سابعاً|ثامناً|تاسعاً|عاشراً|حادي\s+عشر|ثاني\s+عشر|المادة|البند|الفقرة|الموضوع|الخلاصة|الطلبات|بناءً\s+على|حيث\s+إن|وحيث\s+إن|لذلك|وعليه)\b\s*[:\-]?)/i;

function shouldStartNewParagraph(
  prev: PdfExtractedLine,
  curr: PdfExtractedLine,
  layoutCtx: PageLayoutMetricsCtx
): boolean {
  const { colLeftX, colRightX, colSpan, medianLineStep } = layoutCtx;
  if (prev.isHeading || curr.isHeading) return true;
  if (prev.isCentered !== curr.isCentered) return true;
  if (prev.align !== curr.align) return true;
  if (Math.abs(prev.fontSize - curr.fontSize) >= 1.8) return true;

  const prevTrim = prev.text.trim();
  const currTrim = curr.text.trim();

  // Keep standalone page footer/header lines isolated so they never merge into adjacent paragraphs
  if (/^(?:الصفحة|صفحة|Page)\s+\d+/i.test(currTrim) || /^(?:الصفحة|صفحة|Page)\s+\d+/i.test(prevTrim)) {
    return true;
  }

  // Always start a new paragraph/item on explicit clause/number/bullet starters
  if (CLAUSE_OR_LIST_STARTER_REGEX.test(currTrim)) {
    return true;
  }

  if (/:\s*$/.test(prevTrim)) return true;

  // Detect true PDF paragraph spacing gap (tightened so 4pt-8pt spaceAfter splits paragraphs cleanly)
  const dy = prev.y - curr.y;
  const maxParagraphStep = Math.max(medianLineStep * 1.18, medianLineStep + 3.2);
  if (dy > maxParagraphStep) return true;

  if (prev.isCentered && curr.isCentered) {
    return dy > Math.max(prev.fontSize, curr.fontSize) * 1.75 || /[.!؟؛:]$/.test(prevTrim);
  }

  // First-line indentation on curr unconditionally starts a new paragraph
  const prevStartX = prev.hasArabic ? prev.maxX : prev.minX;
  const currStartX = curr.hasArabic ? curr.maxX : curr.minX;
  const currInsetDelta = prev.hasArabic ? prevStartX - currStartX : currStartX - prevStartX;
  if (currInsetDelta >= Math.max(10, curr.fontSize * 0.75)) {
    return true;
  }

  // Estimate whether the first token of curr could have fit on prev (hard break vs natural line wrap)
  const firstTok = currTrim.split(/\s+/)[0] || '';
  const estFirstTokenWidth = Math.max(16, firstTok.length * curr.fontSize * 0.48);
  const availableEndGap = prev.hasArabic
    ? Math.max(0, prev.minX - colLeftX)
    : Math.max(0, colRightX - prev.maxX);
  const clearlyHadRoomOnPrev = availableEndGap > Math.max(estFirstTokenWidth + 14, curr.fontSize * 2.2);

  if (prev.hasArabic !== curr.hasArabic) {
    if (dy > medianLineStep * 1.12 || clearlyHadRoomOnPrev || /[.!؟؛:]$/.test(prevTrim)) {
      return true;
    }
  }

  const prevWidth = Math.max(0, prev.maxX - prev.minX);
  if (prev.isBold !== curr.isBold && clearlyHadRoomOnPrev && prevWidth < colSpan * 0.78) {
    return true;
  }

  if (clearlyHadRoomOnPrev && /[.!؟؛:»"\)\]]$/.test(prevTrim)) {
    return true;
  }

  if (availableEndGap > colSpan * 0.22 && dy >= medianLineStep * 1.06) {
    return true;
  }

  return false;
}

export function extractLinesFromPdfTextContent(
  textContent: { items: any[]; styles?: Record<string, any> },
  pageWidth: number = 595,
  extraFontMeta?: Record<string, PdfFontObjMeta>
): {
  lines: PdfExtractedLine[];
  totalChars: number;
  medianSize: number;
  dominantFontFamily: string;
  medianLineStep: number;
  colLeftX: number;
  colRightX: number;
  rawCombined: string;
} {
  const rawGlyphs: RawGlyphItem[] = [];
  const weightedSizes: Array<{ size: number; weight: number; family: string }> = [];
  let totalChars = 0;
  let rawCombined = '';
  let streamIdx = 0;

  for (const item of textContent.items || []) {
    if (!item || typeof item.str !== 'string') continue;
    const currentStreamIdx = streamIdx++;
    const normalized = normalizePdfGlyphText(item.str);
    const rawW = Number(item.width) || 0;
    const w = Math.abs(rawW);
    const isSpaceOnly = !normalized.trim();

    if (isSpaceOnly && w <= 0.15) continue;

    const rawX = Number(item.transform?.[4]) || 0;
    const x = rawW < 0 ? rawX - w : rawX;
    const y = Number(item.transform?.[5]) || 0;
    const t = item.transform;
    const scaleX = t ? Math.hypot(Number(t[0]) || 0, Number(t[1]) || 0) : 0;
    const scaleY = t ? Math.hypot(Number(t[2]) || 0, Number(t[3]) || 0) : 0;
    const rawPt = scaleY > 0.5 ? scaleY : scaleX > 0.5 ? scaleX : (Number(item.height) || 12);
    const fontSize = Math.max(7, Math.round(rawPt * 2) / 2);

    const fontInfo = resolvePdfItemFont(String(item.fontName || ''), textContent.styles, extraFontMeta);
    const trimmed = normalized.trim();
    const isDiacriticOnly = !isSpaceOnly && ARABIC_DIACRITIC_ONLY_REGEX.test(trimmed);

    if (!isSpaceOnly && !isDiacriticOnly) {
      const charWeight = Math.max(1, trimmed.length);
      totalChars += trimmed.length;
      weightedSizes.push({ size: fontSize, weight: charWeight, family: fontInfo.fontFamily });
      rawCombined += trimmed + ' ';
    } else if (!isSpaceOnly) {
      totalChars += trimmed.length;
      rawCombined += trimmed + ' ';
    }

    rawGlyphs.push({
      text: isSpaceOnly ? ' ' : normalized,
      x,
      y,
      w,
      streamIndex: currentStreamIdx,
      fontSize,
      fontFamily: fontInfo.fontFamily,
      isBold: fontInfo.isBold,
      isItalic: fontInfo.isItalic,
      isDiacriticOnly,
      isSpaceOnly,
    });
  }

  if (rawGlyphs.length === 0) {
    return {
      lines: [],
      totalChars: 0,
      medianSize: 12,
      dominantFontFamily: "'Noto Naskh Arabic', 'Amiri', 'Cairo', serif",
      medianLineStep: 17,
      colLeftX: Math.max(24, pageWidth * 0.08),
      colRightX: Math.max(120, pageWidth * 0.92),
      rawCombined: '',
    };
  }

  // Character-weighted dominant font size & font family
  const sizeBuckets = new Map<number, number>();
  const familyBuckets = new Map<string, number>();
  for (const entry of weightedSizes) {
    sizeBuckets.set(entry.size, (sizeBuckets.get(entry.size) || 0) + entry.weight);
    familyBuckets.set(entry.family, (familyBuckets.get(entry.family) || 0) + entry.weight);
  }
  let medianSize = 12;
  let maxSizeWeight = -1;
  sizeBuckets.forEach((wt, sz) => {
    if (wt > maxSizeWeight) {
      maxSizeWeight = wt;
      medianSize = sz;
    }
  });
  let dominantFontFamily = "'Noto Naskh Arabic', 'Amiri', 'Cairo', serif";
  let maxFamWeight = -1;
  familyBuckets.forEach((wt, fam) => {
    if (wt > maxFamWeight) {
      maxFamWeight = wt;
      dominantFontFamily = fam;
    }
  });

  rawGlyphs.sort((a, b) => b.y - a.y);
  const clusters: LineCluster[] = [];

  for (const glyph of rawGlyphs) {
    const trimmedG = glyph.text.trim();
    const isShortMarkerToken =
      !glyph.isSpaceOnly &&
      !glyph.isDiacriticOnly &&
      trimmedG.length <= 4 &&
      /^[0-9\u0660-\u0669.\-\)\/\(\[\]]+$/.test(trimmedG);
    const tol = glyph.isDiacriticOnly
      ? Math.max(3.6, glyph.fontSize * 0.45)
      : isShortMarkerToken
      ? Math.max(4.2, glyph.fontSize * 0.36)
      : Math.max(3.0, glyph.fontSize * 0.28);

    let matchedCluster: LineCluster | null = null;
    let bestYDiff = Infinity;
    for (let idx = clusters.length - 1; idx >= Math.max(0, clusters.length - 20); idx--) {
      const diff = Math.abs(clusters[idx].baseY - glyph.y);
      if (diff <= tol && diff < bestYDiff) {
        bestYDiff = diff;
        matchedCluster = clusters[idx];
      }
    }
    if (matchedCluster) {
      matchedCluster.items.push(glyph);
      if (!glyph.isDiacriticOnly) {
        const nonDiacCount = matchedCluster.items.filter((i) => !i.isDiacriticOnly).length;
        matchedCluster.y = (matchedCluster.y * (nonDiacCount - 1) + glyph.y) / nonDiacCount;
      }
    } else {
      clusters.push({
        baseY: glyph.y,
        y: glyph.y,
        items: [glyph],
      });
    }
  }

  clusters.sort((a, b) => b.y - a.y);

  const lines: PdfExtractedLine[] = [];
  for (const cluster of clusters) {
    const assembled = assembleLineItems(cluster, pageWidth, medianSize);
    if (assembled) {
      lines.push(assembled);
    }
  }

  // Page-wide visual Lam-Alef CMap swap propagation (fixes lines with standalone "ال يوجد" etc.)
  const pageHasLamAlefSwap = lines.some((l) => l.hasArabic && LAM_ALEF_SWAP_EVIDENCE_REGEX.test(l.text));
  if (pageHasLamAlefSwap) {
    for (const l of lines) {
      if (!l.hasArabic) continue;
      l.text = repairArabicVisualLigatureSwaps(l.text, true);
      if (l.runs) {
        l.runs.forEach((r) => {
          r.text = repairArabicVisualLigatureSwaps(r.text, true);
        });
      }
      if (l.segments) {
        l.segments.forEach((s) => {
          s.text = repairArabicVisualLigatureSwaps(s.text, true);
        });
      }
    }
  }

  const layoutCtx = refinePageLinesLayout(lines, pageWidth, medianSize);
  fixArabicParenthesisBalance(lines);

  return {
    lines,
    totalChars,
    medianSize,
    dominantFontFamily,
    medianLineStep: layoutCtx.medianLineStep,
    colLeftX: layoutCtx.colLeftX,
    colRightX: layoutCtx.colRightX,
    rawCombined,
  };
}

/**
 * Assesses whether extracted PDF text is clean digital text, empty (scanned image),
 * or corrupted due to a bad OCR layer / damaged ToUnicode font CMap.
 */
export function assessPdfPageTextQuality(
  lines: PdfExtractedLine[],
  totalChars: number,
  rawCombined: string = ''
): PdfTextQualityAssessment {
  if (totalChars < 5 || lines.length === 0) {
    return {
      isEmpty: true,
      isCorrupted: false,
      reason: 'صفحة ممسوحة ضوئياً لا تحتوي على نص مباشر',
      score: 0,
    };
  }

  const joined = lines.map((l) => l.text).join(' ');
  let penalty = 0;
  const reasons: string[] = [];

  // 0. Guard against binary bytes, raw PDF structure headers, and Latin-1 / CMap Mojibake
  const guardJoined = validateExtractedPdfContent(joined);
  const guardRaw = validateExtractedPdfContent(rawCombined);
  if (!guardJoined.isValid || !guardRaw.isValid) {
    penalty += 85;
    reasons.push(guardJoined.reason || guardRaw.reason || 'رموز مشفّرة أو ترويسات PDF تالفة');
  }

  // 1. Replacement characters or unmapped PUA symbols
  if (/\uFFFD|[\uE000-\uF8FF]/.test(joined) || /\uFFFD/.test(rawCombined)) {
    penalty += 45;
    reasons.push('رموز ترميز غير مقروءة');
  }

  // 2. Impossible repeated Arabic consonant runs (e.g. "حيثثثثت الثثثثن" from bad OCR/ToUnicode)
  const impossibleRepeatMatches = joined.match(
    /([ثشصضطظعغجحخقكزذئؤ])\1{2,}|([\u0621-\u063F\u0641-\u064A])\2{3,}/g
  );
  if (impossibleRepeatMatches && impossibleRepeatMatches.length > 0) {
    penalty += Math.min(80, impossibleRepeatMatches.length * 32);
    reasons.push('تكرارات حروف غير صالحة من طبقة OCR أو خط معطوب');
  }

  // 3. Fragmented 1-2 letter isolated Arabic noise tokens (e.g. "ا دعئثثثثت ع دثثثثع ن")
  const tokens = joined
    .split(/\s+/)
    .map((t) => t.replace(/^[\(\)\[\]«»"':،؛.!?\-]+|[\(\)\[\]«»"':،؛.!?\-]+$/g, ''))
    .filter((t) => t.length > 0);

  if (tokens.length >= 10) {
    const arabicTokens = tokens.filter((t) => ARABIC_CHAR_REGEX.test(t));
    if (arabicTokens.length >= 8) {
      let brokenShortCount = 0;
      for (const tok of arabicTokens) {
        const bare = tok.replace(/[\u064B-\u065F\u0670\u0640]/g, '');
        if (bare.length > 0 && bare.length <= 2 && !VALID_SHORT_ARABIC_WORDS.has(bare)) {
          brokenShortCount++;
        }
      }
      const brokenRatio = brokenShortCount / arabicTokens.length;
      if (brokenRatio >= 0.22) {
        penalty += Math.round(brokenRatio * 140);
        reasons.push('تقطع وتجزؤ شديد في الكلمات العربية');
      }
    }
  }

  // 4. Severe known OCR garbling combinations
  const severeOcrPatterns = joined.match(/املذل|تاتع\s+ح\s+م|مسعذ|تشأن\s+دلي|حيثث|الثث|ثثثث/g);
  if (severeOcrPatterns && severeOcrPatterns.length >= 2) {
    penalty += Math.min(60, severeOcrPatterns.length * 20);
    reasons.push('أخطاء تعرف ضوئي (OCR) متكررة في النص');
  }

  const score = Math.max(0, 100 - penalty);
  return {
    isEmpty: false,
    isCorrupted: penalty >= 40,
    reason: reasons.join('، '),
    score,
  };
}

const BULLET_LIST_PREFIX_REGEX = /^([\u2022\u25CF\u25CB\u25AA\u25AB\u25A0\u25A1\u2756\u25C4\u2713•○●▪▫■□❖►]|[-*])\s+(.+)$/;
const NUMBERED_LIST_PREFIX_REGEX = /^([0-9\u0660-\u0669]{1,3})([.)])\s+(.+)$/;

function parseArabicOrWesternInt(numStr: string): number {
  const western = numStr.replace(/[\u0660-\u0669]/g, (d) => String(d.charCodeAt(0) - 0x0660));
  const parsed = parseInt(western, 10);
  return Number.isFinite(parsed) && parsed > 0 ? parsed : 1;
}

function getBulletListStyleType(marker: string): string {
  if (marker === '○' || marker === '\u25CB') return 'circle';
  if (marker === '▪' || marker === '▫' || marker === '■' || marker === '□' || marker === '\u25AA' || marker === '\u25AB' || marker === '\u25A0' || marker === '\u25A1') {
    return 'square';
  }
  return 'disc';
}

function ptOffsetToIndentCm(pt: number, maxCm = 4.2): string {
  const cm = Math.round(Math.min(maxCm, Math.max(0, (pt * 2.54) / 72)) * 100) / 100;
  return cm >= 0.2 ? `${cm}cm` : '';
}

function formatLineHtmlWithLinks(
  rawText: string,
  links?: Array<{ url: string; fullSpan?: boolean }>
): string {
  const safe = escapePdfHtmlText(rawText);
  const urlRegex = /(https?:\/\/[^\s<>"'()]+|mailto:[^\s<>"'()]+)/gi;
  let result = safe.replace(urlRegex, (match) => {
    const cleanHref = match.replace(/[.,،؛:!?]+$/, '');
    const trailing = match.slice(cleanHref.length);
    return `<a href="${cleanHref}" target="_blank" rel="noopener noreferrer" style="color: #2563eb; text-decoration: underline;">${cleanHref}</a>${trailing}`;
  });

  if (links && links.length > 0 && !/<a\b/i.test(result)) {
    const fullLink = links.find((l) => l.fullSpan) || links[0];
    if (fullLink?.url) {
      const safeHref = escapePdfHtmlText(fullLink.url);
      if (fullLink.fullSpan || links.length === 1) {
        result = `<a href="${safeHref}" target="_blank" rel="noopener noreferrer" style="color: #2563eb; text-decoration: underline;">${result}</a>`;
      }
    }
  }
  return result;
}

function renderRunsHtml(
  runs: PdfStyledRun[],
  blockBold: boolean,
  blockItalic: boolean,
  blockFontSize: number,
  blockFontFamily: string,
  links?: Array<{ url: string; fullSpan?: boolean }>
): string {
  const htmlParts = runs.map((r) => {
    const cleanTxt = r.text
      .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, ' ')
      .replace(/ {2,}/g, ' ')
      .replace(/([0-9\u0660-\u0669])\s*([\/\-])\s*(?=[0-9\u0660-\u0669])/g, '$1$2')
      .normalize('NFC');
    let seg = formatLineHtmlWithLinks(cleanTxt, undefined);
    const spanStyles: string[] = [];
    if (Math.abs(r.fontSize - blockFontSize) >= 0.5) {
      spanStyles.push(`font-size: ${r.fontSize}pt`);
    }
    if (r.fontFamily && r.fontFamily !== blockFontFamily) {
      spanStyles.push(`font-family: ${r.fontFamily}`);
    }
    if (spanStyles.length > 0) {
      seg = `<span style="${spanStyles.join('; ')};">${seg}</span>`;
    }
    if (r.isItalic && !blockItalic) seg = `<em>${seg}</em>`;
    if (r.isBold && !blockBold) seg = `<strong>${seg}</strong>`;
    return seg;
  });
  let joined = htmlParts.join('');
  if (links && links.length === 1 && links[0]?.fullSpan && !/<a\b/i.test(joined)) {
    const safeHref = escapePdfHtmlText(links[0].url);
    joined = `<a href="${safeHref}" target="_blank" rel="noopener noreferrer" style="color: #2563eb; text-decoration: underline;">${joined}</a>`;
  }
  return joined;
}

export interface PdfHtmlBuildOptions {
  colLeftX?: number;
  colRightX?: number;
  docFontSize?: number;
  docFontFamily?: string;
}

export function buildEditableHtmlFromPdfLines(
  lines: PdfExtractedLine[],
  options?: PdfHtmlBuildOptions
): string {
  if (lines.length === 0) return '';

  const fallbackCtx = computePageLayoutMetrics(lines, 595, options?.docFontSize || 14);
  const colLeftX = options?.colLeftX ?? fallbackCtx.colLeftX;
  const colRightX = options?.colRightX ?? fallbackCtx.colRightX;
  const colSpan = Math.max(100, colRightX - colLeftX);
  const layoutCtx: PageLayoutMetricsCtx = {
    colLeftX,
    colRightX,
    colSpan,
    medianLineStep: fallbackCtx.medianLineStep,
  };

  // Determine dominant docFontSize & docFontFamily fallback if not passed
  let docFontSize = options?.docFontSize;
  let docFontFamily = options?.docFontFamily;
  if (!docFontSize || !docFontFamily) {
    const szWeights = new Map<number, number>();
    const famWeights = new Map<string, number>();
    for (const l of lines) {
      const wt = Math.max(1, l.text.length);
      szWeights.set(l.fontSize, (szWeights.get(l.fontSize) || 0) + wt);
      famWeights.set(l.fontFamily, (famWeights.get(l.fontFamily) || 0) + wt);
    }
    if (!docFontSize) {
      let best = -1;
      szWeights.forEach((w, sz) => {
        if (w > best) {
          best = w;
          docFontSize = sz;
        }
      });
      docFontSize = docFontSize || 12;
    }
    if (!docFontFamily) {
      let best = -1;
      famWeights.forEach((w, fam) => {
        if (w > best) {
          best = w;
          docFontFamily = fam;
        }
      });
      docFontFamily = docFontFamily || "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif";
    }
  }

  const getLineIndentPt = (l: PdfExtractedLine) =>
    l.hasArabic ? Math.max(0, colRightX - l.maxX) : Math.max(0, l.minX - colLeftX);

  const htmlBlocks: string[] = [];
  let i = 0;

  while (i < lines.length) {
    const startLine = lines[i];

    // 1. Multi-column tabular rows detection (>= 2 consecutive lines with multiple separated columns)
    if (startLine.segments && startLine.segments.length >= 2) {
      let tableEnd = i + 1;
      const baseCols = startLine.segments.length;
      while (tableEnd < lines.length) {
        const nextRow = lines[tableEnd];
        const dy = lines[tableEnd - 1].y - nextRow.y;
        if (
          nextRow.segments &&
          nextRow.segments.length >= 2 &&
          Math.abs(nextRow.segments.length - baseCols) <= 1 &&
          dy <= Math.max(lines[tableEnd - 1].fontSize, nextRow.fontSize) * 3.4
        ) {
          tableEnd++;
        } else {
          break;
        }
      }

      if (tableEnd - i >= 2) {
        const tableRows = lines.slice(i, tableEnd);
        const colCount = Math.max(...tableRows.map((r) => r.segments?.length || 1));
        const isRtl = startLine.hasArabic;
        const dirAttr = isRtl ? 'rtl' : 'ltr';
        let tableHtml = `<p dir="${dirAttr}"><br></p><table dir="${dirAttr}" class="word-editor-table" style="border-collapse: collapse; width: 100%; margin: 12px 0; border: 1px solid #cbd5e1;"><tbody>`;
        tableRows.forEach((row, rIdx) => {
          const segs = row.segments || [{ text: row.text, minX: row.minX, maxX: row.maxX }];
          tableHtml += '<tr>';
          const rowSizeCss = Math.abs(row.fontSize - docFontSize!) >= 0.5 ? ` font-size: ${row.fontSize}pt;` : '';
          const rowFamCss = row.fontFamily !== docFontFamily ? ` font-family: ${row.fontFamily};` : '';
          for (let c = 0; c < colCount; c++) {
            const cellText = escapePdfHtmlText(segs[c]?.text || '');
            const isHdr = rIdx === 0 && row.isBold;
            const bg = isHdr ? ' background-color: #f1f5f9; font-weight: bold;' : '';
            tableHtml += `<td dir="${dirAttr}" style="border: 1px solid #cbd5e1; padding: 6px 8px; text-align: ${isRtl ? 'right' : 'left'}; min-width: 40px;${rowSizeCss}${rowFamCss}${bg}">${cellText || '<br>'}</td>`;
          }
          tableHtml += '</tr>';
        });
        tableHtml += `</tbody></table><p dir="${dirAttr}"><br></p>`;
        htmlBlocks.push(tableHtml);
        i = tableEnd;
        continue;
      }
    }

    // 2. Headings hierarchy (H1 / H2 / H3) — always emit explicit font-size so CSS resets never shrink headings
    if (startLine.isHeading) {
      let headingText = startLine.text;
      const headingLinks = startLine.links ? [...startLine.links] : [];
      let j = i + 1;
      while (
        j < lines.length &&
        lines[j].isHeading &&
        lines[j].headingLevel === startLine.headingLevel &&
        lines[j].align === startLine.align &&
        Math.abs(lines[j].fontSize - startLine.fontSize) < 0.8 &&
        !NUMBERED_LIST_PREFIX_REGEX.test(lines[j].text.trim()) &&
        !BULLET_LIST_PREFIX_REGEX.test(lines[j].text.trim())
      ) {
        headingText += ' ' + lines[j].text;
        if (lines[j].links) headingLinks.push(...lines[j].links);
        j++;
      }
      const safe = formatLineHtmlWithLinks(headingText.trim(), headingLinks);
      const tag = startLine.headingLevel === 1 ? 'h1' : startLine.headingLevel === 3 ? 'h3' : 'h2';
      const dir = startLine.hasArabic ? 'rtl' : 'ltr';
      const defaultAlign = dir === 'rtl' ? 'right' : 'left';
      const hStyles: string[] = [`font-size: ${startLine.fontSize}pt`];
      if (startLine.fontFamily !== docFontFamily) {
        hStyles.push(`font-family: ${startLine.fontFamily}`);
      }
      if (startLine.align !== defaultAlign) {
        hStyles.push(`text-align: ${startLine.align}`);
      } else if (!startLine.isCentered) {
        const indentCm = ptOffsetToIndentCm(getLineIndentPt(startLine));
        if (indentCm) {
          hStyles.push(`${dir === 'rtl' ? 'margin-right' : 'margin-left'}: ${indentCm}`);
        }
      }
      const contentHtml = startLine.isItalic ? `<em><strong>${safe}</strong></em>` : `<strong>${safe}</strong>`;
      htmlBlocks.push(`<${tag} dir="${dir}" style="${hStyles.join('; ')};">${contentHtml}</${tag}>`);
      i = j;
      continue;
    }

    // 3. Bullet List (<ul>) — preserve bullet style, exact indentation level, and prevent splitting hanging-indented continuations
    const bulletMatch = startLine.text.trim().match(BULLET_LIST_PREFIX_REGEX);
    const nextBulletMatch = lines[i + 1]?.text.trim().match(BULLET_LIST_PREFIX_REGEX);
    const isGenuineBulletStart =
      Boolean(bulletMatch) &&
      (bulletMatch![1] !== '-' && bulletMatch![1] !== '*'
        ? true
        : Boolean(nextBulletMatch) || getLineIndentPt(startLine) >= 8);

    if (bulletMatch && isGenuineBulletStart) {
      const listItems: string[] = [];
      const dir = startLine.hasArabic ? 'rtl' : 'ltr';
      const baseIndentPt = getLineIndentPt(startLine);
      const listStyleType = getBulletListStyleType(bulletMatch[1]);
      let j = i;

      while (j < lines.length) {
        const curLine = lines[j];
        const m = curLine.text.trim().match(BULLET_LIST_PREFIX_REGEX);
        if (!m) break;
        const curIndentPt = getLineIndentPt(curLine);
        if (j > i && Math.abs(curIndentPt - baseIndentPt) >= 12) {
          // Indentation level changed (sub-list vs parent list): emit separate <ul> with exact indent
          break;
        }
        let itemText = m[2].trim();
        const itemLinks = curLine.links ? [...curLine.links] : [];
        let k = j + 1;
        while (k < lines.length) {
          const contLine = lines[k];
          if (
            contLine.isHeading ||
            contLine.segments?.length ||
            BULLET_LIST_PREFIX_REGEX.test(contLine.text.trim()) ||
            NUMBERED_LIST_PREFIX_REGEX.test(contLine.text.trim())
          ) {
            break;
          }
          // Allow continuation wrapped lines aligned near bullet text or bullet edge
          const contIndentPt = getLineIndentPt(contLine);
          const sameOrHangingIndent = contIndentPt >= Math.max(0, baseIndentPt - 8) && contIndentPt <= baseIndentPt + 36;
          if (!sameOrHangingIndent && shouldStartNewParagraph(lines[k - 1], contLine, layoutCtx)) {
            break;
          }
          const dy = lines[k - 1].y - contLine.y;
          if (dy > Math.max(layoutCtx.medianLineStep * 1.38, contLine.fontSize * 1.95)) {
            break;
          }
          if (/[.!؟؛:]$/.test(lines[k - 1].text.trim())) {
            const firstTok = contLine.text.trim().split(/\s+/)[0] || '';
            const estW = Math.max(16, firstTok.length * contLine.fontSize * 0.48);
            const availEnd = lines[k - 1].hasArabic
              ? Math.max(0, lines[k - 1].minX - colLeftX)
              : Math.max(0, colRightX - lines[k - 1].maxX);
            if (availEnd > estW + 20) break;
          }
          itemText += ' ' + contLine.text.trim();
          if (contLine.links) itemLinks.push(...contLine.links);
          k++;
        }
        const cleanedItem = itemText
          .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, ' ')
          .replace(/ {2,}/g, ' ')
          .replace(/([0-9\u0660-\u0669])\s*([\/\-])\s*(?=[0-9\u0660-\u0669])/g, '$1$2')
          .normalize('NFC')
          .trim();
        const liStyles: string[] = [];
        if (Math.abs(curLine.fontSize - docFontSize!) >= 0.5) liStyles.push(`font-size: ${curLine.fontSize}pt`);
        if (curLine.fontFamily !== docFontFamily) liStyles.push(`font-family: ${curLine.fontFamily}`);
        const liStyleAttr = liStyles.length > 0 ? ` style="${liStyles.join('; ')};"` : '';
        let liInner = formatLineHtmlWithLinks(cleanedItem, itemLinks);
        if (curLine.isBold) liInner = `<strong>${liInner}</strong>`;
        listItems.push(`<li dir="${dir}"${liStyleAttr}>${liInner}</li>`);
        j = k;
      }

      const ulStyles: string[] = [];
      if (listStyleType !== 'disc') ulStyles.push(`list-style-type: ${listStyleType}`);
      const extraIndentCm = ptOffsetToIndentCm(Math.max(0, baseIndentPt - 8));
      if (extraIndentCm) {
        ulStyles.push(`${dir === 'rtl' ? 'margin-right' : 'margin-left'}: ${extraIndentCm}`);
      }
      const ulStyleAttr = ulStyles.length > 0 ? ` style="${ulStyles.join('; ')};"` : '';
      htmlBlocks.push(`<ul dir="${dir}"${ulStyleAttr}>${listItems.join('')}</ul>`);
      i = j;
      continue;
    }

    // 4. Numbered List (<ol>) ONLY when >= 2 consecutive numbered items at matching indentation level
    //    (Look ahead past wrapped continuation lines of the 1st item; single standalone clauses remain <p> with original prefix!)
    const numMatch = startLine.text.trim().match(NUMBERED_LIST_PREFIX_REGEX);
    let nextNumLineMatch: RegExpMatchArray | null = null;
    let nextNumLineIndentDiff = Infinity;
    const baseNumIndentPt = getLineIndentPt(startLine);
    if (numMatch) {
      let probeIdx = i + 1;
      while (probeIdx < lines.length && probeIdx <= i + 6) {
        const probeLine = lines[probeIdx];
        if (probeLine.isHeading || probeLine.segments?.length || BULLET_LIST_PREFIX_REGEX.test(probeLine.text.trim())) {
          break;
        }
        const mProbe = probeLine.text.trim().match(NUMBERED_LIST_PREFIX_REGEX);
        if (mProbe) {
          nextNumLineMatch = mProbe;
          nextNumLineIndentDiff = Math.abs(getLineIndentPt(probeLine) - baseNumIndentPt);
          break;
        }
        const dyProbe = lines[probeIdx - 1].y - probeLine.y;
        if (dyProbe > Math.max(layoutCtx.medianLineStep * 1.38, probeLine.fontSize * 1.95)) {
          break;
        }
        probeIdx++;
      }
    }
    const nextNumSameIndent = Boolean(nextNumLineMatch) && nextNumLineIndentDiff < 12;

    if (numMatch && nextNumLineMatch && nextNumSameIndent) {
      const listItems: string[] = [];
      const dir = startLine.hasArabic ? 'rtl' : 'ltr';
      const startNum = parseArabicOrWesternInt(numMatch[1]);
      const usesArabicIndic = /[\u0660-\u0669]/.test(numMatch[1]);
      let expectedNextNum = startNum;
      let j = i;

      while (j < lines.length) {
        const curLine = lines[j];
        const m = curLine.text.trim().match(NUMBERED_LIST_PREFIX_REGEX);
        if (!m) break;
        const curIndentPt = getLineIndentPt(curLine);
        if (j > i && Math.abs(curIndentPt - baseNumIndentPt) >= 12) {
          break;
        }
        const curNum = parseArabicOrWesternInt(m[1]);
        let itemText = m[3].trim();
        const itemLinks = curLine.links ? [...curLine.links] : [];
        let k = j + 1;
        while (k < lines.length) {
          const contLine = lines[k];
          if (
            contLine.isHeading ||
            contLine.segments?.length ||
            BULLET_LIST_PREFIX_REGEX.test(contLine.text.trim()) ||
            NUMBERED_LIST_PREFIX_REGEX.test(contLine.text.trim())
          ) {
            break;
          }
          const contIndentPt = getLineIndentPt(contLine);
          const sameOrHangingIndent = contIndentPt >= Math.max(0, baseNumIndentPt - 8) && contIndentPt <= baseNumIndentPt + 36;
          if (!sameOrHangingIndent && shouldStartNewParagraph(lines[k - 1], contLine, layoutCtx)) {
            break;
          }
          const dy = lines[k - 1].y - contLine.y;
          if (dy > Math.max(layoutCtx.medianLineStep * 1.38, contLine.fontSize * 1.95)) {
            break;
          }
          if (/[.!؟؛:]$/.test(lines[k - 1].text.trim())) {
            const firstTok = contLine.text.trim().split(/\s+/)[0] || '';
            const estW = Math.max(16, firstTok.length * contLine.fontSize * 0.48);
            const availEnd = lines[k - 1].hasArabic
              ? Math.max(0, lines[k - 1].minX - colLeftX)
              : Math.max(0, colRightX - lines[k - 1].maxX);
            if (availEnd > estW + 20) break;
          }
          itemText += ' ' + contLine.text.trim();
          if (contLine.links) itemLinks.push(...contLine.links);
          k++;
        }
        const cleanedItem = itemText
          .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, ' ')
          .replace(/ {2,}/g, ' ')
          .replace(/([0-9\u0660-\u0669])\s*([\/\-])\s*(?=[0-9\u0660-\u0669])/g, '$1$2')
          .normalize('NFC')
          .trim();
        const liStyles: string[] = [];
        if (Math.abs(curLine.fontSize - docFontSize!) >= 0.5) liStyles.push(`font-size: ${curLine.fontSize}pt`);
        if (curLine.fontFamily !== docFontFamily) liStyles.push(`font-family: ${curLine.fontFamily}`);
        const liStyleAttr = liStyles.length > 0 ? ` style="${liStyles.join('; ')};"` : '';
        const valAttr = curNum !== expectedNextNum ? ` value="${curNum}"` : '';
        expectedNextNum = curNum + 1;
        let liInner = formatLineHtmlWithLinks(cleanedItem, itemLinks);
        if (curLine.isBold) liInner = `<strong>${liInner}</strong>`;
        listItems.push(`<li dir="${dir}"${valAttr}${liStyleAttr}>${liInner}</li>`);
        j = k;
      }

      const startAttr = startNum > 1 ? ` start="${startNum}"` : '';
      const numStyleAttr = usesArabicIndic ? ` data-numbering-style="arabic-indic"` : '';
      const olStyles: string[] = [];
      if (usesArabicIndic) olStyles.push('list-style-type: arabic-indic');
      const extraIndentCm = ptOffsetToIndentCm(Math.max(0, baseNumIndentPt - 8));
      if (extraIndentCm) {
        olStyles.push(`${dir === 'rtl' ? 'margin-right' : 'margin-left'}: ${extraIndentCm}`);
      }
      const olStyleAttr = olStyles.length > 0 ? ` style="${olStyles.join('; ')};"` : '';
      htmlBlocks.push(`<ol dir="${dir}"${startAttr}${numStyleAttr}${olStyleAttr}>${listItems.join('')}</ol>`);
      i = j;
      continue;
    }

    // 5. Standard Paragraph grouping (merge consecutive lines cleanly into one continuous <p>)
    const groupLines: PdfExtractedLine[] = [startLine];
    const groupLinks: Array<{ url: string; fullSpan?: boolean }> = startLine.links ? [...startLine.links] : [];
    let prevLine = startLine;
    let j = i + 1;

    while (j < lines.length) {
      const nextLine = lines[j];
      if (nextLine.segments && nextLine.segments.length >= 2) break;
      if (shouldStartNewParagraph(prevLine, nextLine, layoutCtx)) {
        break;
      }
      groupLines.push(nextLine);
      if (nextLine.links) groupLinks.push(...nextLine.links);
      prevLine = nextLine;
      j++;
    }

    const joinedText = groupLines
      .map((l) => l.text)
      .join(' ')
      .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, ' ')
      .replace(/ {2,}/g, ' ')
      .replace(/([0-9\u0660-\u0669])\s*([\/\-])\s*(?=[0-9\u0660-\u0669])/g, '$1$2')
      .normalize('NFC')
      .trim();

    if (joinedText) {
      const dir = startLine.hasArabic ? 'rtl' : 'ltr';
      const defaultAlign = dir === 'rtl' ? 'right' : 'left';
      let effectiveAlign = startLine.align || defaultAlign;

      // Detect true PDF justification strictly on multi-line paragraphs where non-last lines touch both margins
      if (groupLines.length >= 2 && effectiveAlign === defaultAlign) {
        const bodyLinesForJustify = groupLines.slice(0, -1);
        const justifyTolerance = Math.max(12, startLine.fontSize * 1.1);
        const bothEdgeMatches = bodyLinesForJustify.filter(
          (l) => Math.abs(colRightX - l.maxX) <= justifyTolerance && Math.abs(l.minX - colLeftX) <= justifyTolerance
        ).length;
        if (bothEdgeMatches >= Math.max(1, Math.ceil(bodyLinesForJustify.length * 0.75))) {
          effectiveAlign = 'justify';
        }
      }

      // Compute block horizontal indentation & first-line indent from original PDF coordinates
      const pStyles: string[] = [];
      if (dir === 'rtl') {
        pStyles.push('direction: rtl', 'unicode-bidi: plaintext', 'letter-spacing: 0px');
      }
      if (effectiveAlign !== defaultAlign) {
        pStyles.push(`text-align: ${effectiveAlign}`);
      } else if (dir === 'rtl') {
        pStyles.push('text-align: right');
      }

      if (effectiveAlign !== 'center' && (effectiveAlign === defaultAlign || effectiveAlign === 'justify')) {
        if (groupLines.length >= 2) {
          const tailIndents = groupLines.slice(1).map(getLineIndentPt);
          const blockIndentPt = Math.min(...tailIndents);
          const firstIndentPt = getLineIndentPt(startLine);
          const blockMarginCm = ptOffsetToIndentCm(blockIndentPt);
          if (blockMarginCm) {
            pStyles.push(`${dir === 'rtl' ? 'margin-right' : 'margin-left'}: ${blockMarginCm}`);
          }
          const firstLineDeltaPt = firstIndentPt - blockIndentPt;
          if (firstLineDeltaPt >= 8 && firstLineDeltaPt <= 90) {
            const firstCm = ptOffsetToIndentCm(firstLineDeltaPt, 2.5);
            if (firstCm) pStyles.push(`text-indent: ${firstCm}`);
          }
        } else {
          const singleIndentPt = getLineIndentPt(startLine);
          if (singleIndentPt >= 8 && singleIndentPt <= colSpan * 0.45) {
            const marginCm = ptOffsetToIndentCm(singleIndentPt);
            if (marginCm) {
              pStyles.push(`${dir === 'rtl' ? 'margin-right' : 'margin-left'}: ${marginCm}`);
            }
          }
        }
      }

      // Dominant fontSize & fontFamily for this paragraph
      const pFontSize = startLine.fontSize;
      const pFontFamily = startLine.fontFamily;
      if (Math.abs(pFontSize - docFontSize!) >= 0.5) {
        pStyles.push(`font-size: ${pFontSize}pt`);
      }
      if (pFontFamily !== docFontFamily) {
        pStyles.push(`font-family: ${pFontFamily}`);
      }

      const styleAttr = pStyles.length > 0 ? ` style="${pStyles.join('; ')};"` : '';

      const allBoldInGroup = groupLines.every((l) => l.isBold && !l.runs);
      const allItalicInGroup = groupLines.every((l) => l.isItalic && !l.runs);
      const hasMixedStyles =
        groupLines.some((l) => Boolean(l.runs)) ||
        (!allBoldInGroup && groupLines.some((l) => l.isBold)) ||
        (!allItalicInGroup && groupLines.some((l) => l.isItalic)) ||
        groupLines.some((l) => Math.abs(l.fontSize - pFontSize) >= 0.5 || l.fontFamily !== pFontFamily);

      let inner = '';
      if (hasMixedStyles) {
        inner = groupLines
          .map((l) => {
            if (l.runs && l.runs.length > 0) {
              return renderRunsHtml(
                l.runs,
                allBoldInGroup,
                allItalicInGroup,
                pFontSize,
                pFontFamily,
                l.links?.length === 1 ? l.links : undefined
              );
            }
            const cleanPart = l.text
              .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, ' ')
              .replace(/ {2,}/g, ' ')
              .normalize('NFC')
              .trim();
            let seg = formatLineHtmlWithLinks(cleanPart, l.links?.length === 1 ? l.links : undefined);
            const spanStyles: string[] = [];
            if (Math.abs(l.fontSize - pFontSize) >= 0.5) spanStyles.push(`font-size: ${l.fontSize}pt`);
            if (l.fontFamily !== pFontFamily) spanStyles.push(`font-family: ${l.fontFamily}`);
            if (spanStyles.length > 0) seg = `<span style="${spanStyles.join('; ')};">${seg}</span>`;
            if (l.isItalic && !allItalicInGroup) seg = `<em>${seg}</em>`;
            if (l.isBold && !allBoldInGroup) seg = `<strong>${seg}</strong>`;
            return seg;
          })
          .join(' ');
      } else {
        let safe = formatLineHtmlWithLinks(joinedText, groupLinks.length === 1 ? groupLinks : undefined);
        if (allItalicInGroup) safe = `<em>${safe}</em>`;
        if (allBoldInGroup) safe = `<strong>${safe}</strong>`;
        inner = safe;
      }
      htmlBlocks.push(`<p dir="${dir}"${styleAttr}>${inner}</p>`);
    }

    i = j;
  }

  return htmlBlocks.join('');
}

async function renderPdfPageToJpeg(page: any, maxWidthPx = 1550, quality = 0.9): Promise<{ dataUrl: string; base64: string }> {
  const baseViewport = page.getViewport({ scale: 1 });
  const targetScale = baseViewport.width > 0 ? Math.min(2.2, Math.max(1.35, maxWidthPx / baseViewport.width)) : 1.75;
  const hiViewport = page.getViewport({ scale: targetScale });
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(hiViewport.width);
  canvas.height = Math.round(hiViewport.height);
  const ctx = canvas.getContext('2d');
  if (!ctx) {
    throw new Error('تعذر تهيئة لوحة الرسم لصفحة PDF.');
  }
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvasContext: ctx, viewport: hiViewport }).promise;
  const dataUrl = canvas.toDataURL('image/jpeg', quality);
  const base64 = dataUrl.includes(',') ? dataUrl.split(',')[1] : dataUrl;
  canvas.width = 0;
  canvas.height = 0;
  return { dataUrl, base64 };
}

function stripExportedPdfFooterPills(html: string): string {
  if (!html) return '';
  return html
    .replace(/<(?:p|div|span)\b[^>]*>\s*(?:صفحة|الصفحة|Page)\s*[\d\u0660-\u0669]+\s*(?:من|of|\/)\s*[\d\u0660-\u0669]+\s*<\/(?:p|div|span)>/gi, '')
    .trim();
}

const DUPLICATE_LEADING_NUMBER_RE = /^([\d\u0660-\u0669]{1,3}\s*[\-\.،\)\/])\s*\1\s*/;
const OL_MANUAL_NUMBER_PREFIX_RE = /^[\d\u0660-\u0669]{1,3}\s*[\-\.،\)]\s+/;

/**
 * Converts clean extracted PDF HTML into structured, directly editable WordEditor blocks
 * (headings, paragraphs, RTL ordered/unordered lists, tables) without nested wrapper bloat,
 * duplicate leading item numbers, binary/Mojibake payloads, or automatic fallback images.
 */
export function normalizeExtractedPdfToEditableHtml(
  rawHtml: string,
  options?: { allowManualFallbackImages?: boolean }
): string {
  if (!rawHtml || !rawHtml.trim()) return '';
  const initialGuard = validateExtractedPdfContent(rawHtml);
  if (!initialGuard.isValid) return '';

  let working = stripExportedPdfFooterPills(rawHtml);
  if (!options?.allowManualFallbackImages) {
    working = working.replace(
      /<div\b[^>]*data-pdf-fallback-page=["']?\d+["']?[^>]*>[\s\S]*?<\/div>/gi,
      ''
    );
  }
  if (!working.trim()) return '';

  working = normalizeImportedWordHtml(working);
  if (!working.trim()) return '';

  if (typeof DOMParser === 'undefined') {
    const fallbackGuard = validateExtractedPdfContent(working);
    return fallbackGuard.isValid ? working : '';
  }

  try {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div>${working}</div>`, 'text/html');
    const root = doc.body.firstElementChild as HTMLElement | null;
    if (!root) return '';

    // Remove empty/nested unstyled span wrappers to keep inline editing crisp
    for (let pass = 0; pass < 3; pass++) {
      let changed = false;
      root.querySelectorAll('span').forEach((span) => {
        if (!span.parentNode) return;
        const hasMeaningfulAttr = Array.from(span.attributes).some(
          (a) => a.name !== 'dir' || (a.value !== 'rtl' && a.value !== 'auto')
        );
        const isEmptyText =
          !span.textContent?.trim() && !span.querySelector('img, svg, br');
        if (isEmptyText) {
          span.remove();
          changed = true;
        } else if (!hasMeaningfulAttr) {
          while (span.firstChild) {
            span.parentNode.insertBefore(span.firstChild, span);
          }
          span.remove();
          changed = true;
        }
      });
      if (!changed) break;
    }

    // Collapse accidentally duplicated leading item numbers and strip manual prefixes inside <ol><li>
    root.querySelectorAll<HTMLElement>('p, li').forEach((block) => {
      if (block.querySelector('table, img, svg, [data-word-shape]')) return;
      const walker = doc.createTreeWalker(block, NodeFilter.SHOW_TEXT, null);
      let firstText: Text | null = null;
      let node: Text | null;
      while ((node = walker.nextNode() as Text | null)) {
        if ((node.nodeValue || '').trim().length > 0) {
          firstText = node;
          break;
        }
      }
      if (!firstText || !firstText.nodeValue) return;
      let updated = firstText.nodeValue.replace(DUPLICATE_LEADING_NUMBER_RE, '$1 ');
      if (block.tagName === 'LI' && block.parentElement?.tagName === 'OL') {
        updated = updated.replace(OL_MANUAL_NUMBER_PREFIX_RE, '');
      }
      if (updated !== firstText.nodeValue) {
        firstText.nodeValue = updated;
      }
    });

    // Ensure top-level leaf <div> blocks (not manual breaks/shapes/images/fallback pages) become editable <p>
    Array.from(root.children).forEach((child) => {
      if (!(child instanceof HTMLElement)) return;
      if (
        child.tagName === 'DIV' &&
        !child.hasAttribute('data-manual') &&
        !child.hasAttribute('data-page-break') &&
        !child.hasAttribute('data-pdf-fallback-page') &&
        !child.hasAttribute('data-newspaper-columns') &&
        !child.hasAttribute('data-word-shape') &&
        !child.hasAttribute('data-editor-shape') &&
        !child.hasAttribute('data-word-image-wrapper') &&
        !child.querySelector('p, h1, h2, h3, h4, h5, h6, ol, ul, table, div')
      ) {
        const p = doc.createElement('p');
        const dirAttr = child.getAttribute('dir') || 'rtl';
        p.setAttribute('dir', dirAttr === 'ltr' ? 'ltr' : 'rtl');
        if (child.getAttribute('style')) {
          p.setAttribute('style', child.getAttribute('style') || '');
        }
        const pdfPage = child.getAttribute('data-pdf-page');
        if (pdfPage) p.setAttribute('data-pdf-page', pdfPage);
        const ocrPage = child.getAttribute('data-pdf-ocr-page');
        if (ocrPage) p.setAttribute('data-pdf-ocr-page', ocrPage);
        while (child.firstChild) p.appendChild(child.firstChild);
        child.replaceWith(p);
      }
    });

    normalizeEditorListsDirection(root, 'rtl');

    const cleaned = root.innerHTML.trim();
    if (!cleaned) return '';
    const finalGuard = validateExtractedPdfContent(cleaned);
    return finalGuard.isValid ? cleaned : '';
  } catch {
    const fallbackGuard = validateExtractedPdfContent(working);
    return fallbackGuard.isValid ? working : '';
  }
}

async function checkServerAiAvailability(): Promise<boolean> {
  if (typeof window === 'undefined') return false;
  if (
    (typeof navigator !== 'undefined' && navigator.onLine === false) ||
    localStorage.getItem('app_force_offline_mode') === 'true'
  ) {
    return false;
  }

  try {
    const { Capacitor } = await import('@capacitor/core');
    if (Capacitor.isNativePlatform()) {
      return false;
    }
  } catch {
    // ignore dynamic import notice
  }

  try {
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timer = controller ? setTimeout(() => controller.abort(), 3000) : null;
    const resp = await fetch('/api/health', {
      method: 'GET',
      signal: controller?.signal,
    });
    if (timer) clearTimeout(timer);
    if (!resp.ok) {
      return false;
    }
    const data = await resp.json().catch(() => null);
    if (typeof data?.aiAvailable === 'boolean') {
      return data.aiAvailable;
    }
    return false;
  } catch {
    return false;
  }
}

export class PdfOcrRequestError extends Error {
  statusCode: number;
  isTimeout: boolean;
  constructor(message: string, statusCode = 500, isTimeout = false) {
    super(message);
    this.name = 'PdfOcrRequestError';
    this.statusCode = statusCode;
    this.isTimeout = isTimeout;
  }
}

export function classifyPdfOcrError(
  errorCode?: number | null,
  errorMsg?: string | null,
  isTimeoutFlag = false
): PdfErrorKind {
  const msg = String(errorMsg || '');
  if (errorCode === 429 || /429|RESOURCE_EXHAUSTED|rate limit|quota|تجاوز حد الطلبات/i.test(msg)) {
    return 'rate_limit_429';
  }
  if (isTimeoutFlag || errorCode === 504 || errorCode === 408 || /504|408|timeout|abort|مهلة/i.test(msg)) {
    return 'timeout_504';
  }
  if (errorCode === 503 && /GEMINI_API_KEY|Settings > Secrets|غير مهيأ/i.test(msg)) {
    return 'ai_unconfigured';
  }
  if (errorCode === 0 || /failed to fetch|networkerror|تعذر الاتصال بخادم/i.test(msg)) {
    return 'network';
  }
  if (/ممسوح ضوئياً|بلا طبقة نصية|لا يحتوي على طبقة نصية|Scanned/i.test(msg)) {
    return 'scanned_no_text';
  }
  if (/ثنائية|ترويسات|مشفّرة|Mojibake|رموز ترميز/i.test(msg)) {
    return 'corrupted_binary';
  }
  return 'other';
}

const delayMs = (ms: number) => new Promise<void>((resolve) => window.setTimeout(resolve, ms));

async function requestBatchPdfOcr(
  batch: Array<{ pageNumber: number; imageBase64: string; mimeType: string }>,
  timeoutMs = 55_000
): Promise<Map<number, string>> {
  const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = controller ? window.setTimeout(() => controller.abort(), timeoutMs) : null;

  let resp: Response;
  try {
    resp = await fetch('/api/pdf-ocr', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ pages: batch }),
      signal: controller?.signal,
    });
  } catch (err: any) {
    if (timer !== null) window.clearTimeout(timer);
    if (err?.name === 'AbortError' || controller?.signal.aborted) {
      throw new PdfOcrRequestError(
        'انتهت مهلة الاتصال أثناء استخراج الصفحة الحالية (504). جرّب «استخراج الصفحة الحالية فقط» أو تقسيم الملف.',
        504,
        true
      );
    }
    throw new PdfOcrRequestError(
      err?.message || 'تعذر الاتصال بخادم استخراج نص PDF.',
      0,
      false
    );
  } finally {
    if (timer !== null) window.clearTimeout(timer);
  }

  const rawText = await resp.text().catch(() => '');
  let payload: any = {};
  if (rawText) {
    try {
      payload = JSON.parse(rawText);
    } catch {
      payload = {};
    }
  }

  if (!resp.ok) {
    const isTimeoutStatus = resp.status === 504 || resp.status === 408;
    const msg =
      payload?.error ||
      (isTimeoutStatus
        ? `انتهت مهلة قراءة الصفحة الحالية (${resp.status}). جرّب «استخراج الصفحة الحالية فقط» أو تقسيم الملف.`
        : resp.status === 429
        ? 'تم تجاوز حد الطلبات المؤقت لواجهة Gemini API (429). انتظر انتهاء فترة التهدئة أو راجع Settings > Secrets.'
        : `فشل استخراج نص PDF (${resp.status})`);
    throw new PdfOcrRequestError(msg, resp.status, isTimeoutStatus);
  }

  const resultMap = new Map<number, string>();
  const pages = Array.isArray(payload?.pages) ? payload.pages : [];
  for (const item of pages) {
    const pNum = Number(item?.pageNumber);
    const html = String(item?.html || '').trim();
    if (pNum > 0 && html) {
      resultMap.set(pNum, html);
    }
  }
  return resultMap;
}

/**
 * Per-page OCR request with bounded exponential backoff (900ms -> 1800ms) for transient
 * 502/503/network errors only. Immediately short-circuits on 504 (timeout), 429 (rate limit),
 * or missing API key so we never hammer the server or delay error feedback.
 */
async function requestSinglePageOcrWithBackoff(
  pagePayload: { pageNumber: number; imageBase64: string; mimeType: string },
  timeoutMs = 55_000,
  shouldAbort?: () => boolean
): Promise<Map<number, string>> {
  const maxAttempts = 2;
  let lastErr: any = null;
  for (let attempt = 0; attempt < maxAttempts; attempt++) {
    if (shouldAbort?.()) {
      throw new PdfOcrRequestError('تم إيقاف العملية من قِبَل المستخدم.', 499, false);
    }
    try {
      return await requestBatchPdfOcr([pagePayload], timeoutMs);
    } catch (err: any) {
      lastErr = err;
      const code = err instanceof PdfOcrRequestError ? err.statusCode : (err?.statusCode || err?.status || null);
      const isTimeout = err instanceof PdfOcrRequestError ? err.isTimeout : false;
      const kind = classifyPdfOcrError(code, err?.message, isTimeout);

      // Never retry 504, 429, or unconfigured API key — stop immediately!
      if (kind === 'timeout_504' || kind === 'rate_limit_429' || kind === 'ai_unconfigured') {
        throw err;
      }

      const isTransient = code === 502 || code === 503 || kind === 'network';
      if (isTransient && attempt < maxAttempts - 1 && !shouldAbort?.()) {
        const backoffMs = 900 * Math.pow(2, attempt); // 900ms, then 1800ms
        await delayMs(backoffMs);
        continue;
      }
      throw err;
    }
  }
  throw lastErr;
}

class PdfImportSessionManager {
  private sessions = new Map<string, PdfRecoverySession>();
  private listeners = new Set<() => void>();
  private activeAbortFlags = new Map<string, boolean>();

  public subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  }

  private notify(): void {
    this.listeners.forEach((fn) => {
      try {
        fn();
      } catch {}
    });
  }

  public getSession(sessionId: string | null | undefined): PdfRecoverySession | null {
    if (!sessionId) return null;
    return this.sessions.get(sessionId) || null;
  }

  public stopSession(sessionId: string): void {
    this.activeAbortFlags.set(sessionId, true);
    const session = this.sessions.get(sessionId);
    if (session && session.isProcessing) {
      session.currentProcessingPage = null;
      this.notify();
    }
  }

  public createSession(
    data: Omit<
      PdfRecoverySession,
      'id' | 'isProcessing' | 'currentProcessingPage' | 'failedPageNumbers' | 'lastErrorCode' | 'hasTimeoutError' | 'errorKind'
    > & {
      failedPageNumbers?: number[];
      lastErrorCode?: number | null;
      hasTimeoutError?: boolean;
      errorKind?: PdfErrorKind | null;
    }
  ): PdfRecoverySession {
    // Keep only the latest 3 sessions to prevent excessive memory retention on mobile
    if (this.sessions.size >= 3) {
      const oldestKey = this.sessions.keys().next().value;
      if (oldestKey) {
        this.sessions.delete(oldestKey);
        this.activeAbortFlags.delete(oldestKey);
      }
    }
    const id = `pdf_rec_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
    const inferredKind: PdfErrorKind | null =
      data.errorKind !== undefined
        ? data.errorKind
        : data.lastError || data.hasTimeoutError || data.lastErrorCode
        ? classifyPdfOcrError(data.lastErrorCode, data.lastError, data.hasTimeoutError)
        : data.scannedPageNumbers.length > 0 && data.cleanPageCount === 0 && data.completedPageNumbers.length === 0
        ? 'scanned_no_text'
        : null;
    const session: PdfRecoverySession = {
      ...data,
      failedPageNumbers: data.failedPageNumbers ? [...data.failedPageNumbers] : [],
      lastErrorCode: data.lastErrorCode ?? null,
      hasTimeoutError: Boolean(data.hasTimeoutError),
      errorKind: inferredKind,
      currentProcessingPage: null,
      id,
      isProcessing: false,
    };
    this.sessions.set(id, session);
    this.notify();
    return session;
  }

  public dismissSession(sessionId: string): void {
    this.activeAbortFlags.set(sessionId, true);
    this.sessions.delete(sessionId);
    this.activeAbortFlags.delete(sessionId);
    this.notify();
  }

  public resetForFullRetry(sessionId: string): PdfRecoverySession | null {
    const session = this.sessions.get(sessionId);
    if (!session) return null;
    const allTargetPages =
      session.scannedPageNumbers.length > 0 || session.corruptedPageNumbers.length > 0
        ? Array.from(new Set([...session.scannedPageNumbers, ...session.corruptedPageNumbers])).sort((a, b) => a - b)
        : Array.from({ length: session.totalPages }, (_, i) => i + 1);
    session.pendingPageNumbers = allTargetPages;
    session.completedPageNumbers = [];
    session.failedPageNumbers = [];
    session.lastError = null;
    session.lastErrorCode = null;
    session.hasTimeoutError = false;
    session.errorKind = null;
    session.currentProcessingPage = null;
    this.activeAbortFlags.set(sessionId, false);
    this.notify();
    return session;
  }

  public async processNextOcrBatch(
    sessionId: string,
    count = 6,
    options?: {
      targetPageNumber?: number;
      onPageDone?: (pageResult: { pageNumber: number; html: string }) => void;
    }
  ): Promise<{
    html: string;
    pageResults: Array<{ pageNumber: number; html: string }>;
    processedCount: number;
    error: string | null;
    errorCode: number | null;
    hasTimeoutError: boolean;
  }> {
    const session = this.sessions.get(sessionId);
    const hasExplicitTarget =
      typeof options?.targetPageNumber === 'number' &&
      options.targetPageNumber >= 1 &&
      Boolean(session && options.targetPageNumber <= session.totalPages);
    if (!session || (!hasExplicitTarget && session.pendingPageNumbers.length === 0)) {
      return {
        html: '',
        pageResults: [],
        processedCount: 0,
        error: null,
        errorCode: null,
        hasTimeoutError: false,
      };
    }

    this.activeAbortFlags.set(sessionId, false);
    session.isProcessing = true;
    session.lastError = null;
    session.lastErrorCode = null;
    session.hasTimeoutError = false;
    session.errorKind = null;
    const targetPages = hasExplicitTarget
      ? [Math.floor(options!.targetPageNumber!)]
      : session.pendingPageNumbers.slice(0, count);
    session.currentProcessingPage = targetPages[0] ?? null;
    this.notify();

    const collectedHtml: string[] = [];
    const pageResults: Array<{ pageNumber: number; html: string }> = [];
    const succeededPages: number[] = [];
    const failedPages: number[] = [];
    let batchError: string | null = null;
    let errorCode: number | null = null;
    let hasTimeoutError = false;
    let pdfDoc: any = null;

    try {
      const aiAvailable = await checkServerAiAvailability();
      if (!aiAvailable) {
        batchError = 'مفتاح Gemini API غير مهيأ في الخادم لقراءة صفحات PDF بالذكاء الاصطناعي. أضف GEMINI_API_KEY من Settings > Secrets.';
        errorCode = 503;
        session.lastError = batchError;
        session.lastErrorCode = 503;
        session.errorKind = 'ai_unconfigured';
        return {
          html: '',
          pageResults: [],
          processedCount: 0,
          error: batchError,
          errorCode,
          hasTimeoutError: false,
        };
      }

      const loadingTask = pdfjsLib.getDocument({ data: session.rawBytes.slice() } as any);
      pdfDoc = await loadingTask.promise;

      // Process strictly 1 page per request with explicit timeout + bounded backoff for transient errors
      for (const pNum of targetPages) {
        if (this.activeAbortFlags.get(sessionId)) {
          break;
        }
        session.currentProcessingPage = pNum;
        this.notify();

        const page = await pdfDoc.getPage(pNum);
        const rendered = await renderPdfPageToJpeg(page, 1100, 0.75);
        if (typeof page.cleanup === 'function') page.cleanup();

        const ocrMap = await requestSinglePageOcrWithBackoff(
          {
            pageNumber: pNum,
            imageBase64: rendered.base64,
            mimeType: 'image/jpeg',
          },
          55_000,
          () => Boolean(this.activeAbortFlags.get(sessionId))
        );

        const rawPageHtml = ocrMap.get(pNum);
        if (rawPageHtml) {
          const pageHtml = normalizeExtractedPdfToEditableHtml(rawPageHtml);
          const guard = pageHtml ? validateExtractedPdfContent(pageHtml) : null;
          if (pageHtml && guard?.isValid) {
            const pageResult = { pageNumber: pNum, html: pageHtml };
            collectedHtml.push(pageHtml);
            pageResults.push(pageResult);
            succeededPages.push(pNum);
            // Commit progress immediately so UI advances 1/7 -> 2/7 -> ... and saves before any later failure
            session.completedPageNumbers = Array.from(new Set([...session.completedPageNumbers, pNum])).sort((a, b) => a - b);
            session.pendingPageNumbers = session.pendingPageNumbers.filter((p) => p !== pNum);
            session.failedPageNumbers = session.failedPageNumbers.filter((p) => p !== pNum);
            session.errorKind = null;
            options?.onPageDone?.(pageResult);
            this.notify();
          } else {
            failedPages.push(pNum);
            if (guard && !guard.isValid) {
              batchError = `تم رفض مخرجات تالفة أو رموز ثنائية في الصفحة ${pNum}: ${guard.reason}`;
              session.lastError = batchError;
              session.errorKind = 'corrupted_binary';
            }
          }
        } else {
          failedPages.push(pNum);
        }
      }
    } catch (err: any) {
      const code = err instanceof PdfOcrRequestError ? err.statusCode : (err?.statusCode || err?.status || null);
      if (code === 499) {
        // User-initiated stop — do not flag as an error
        return {
          html: collectedHtml.join(''),
          pageResults,
          processedCount: succeededPages.length,
          error: null,
          errorCode: null,
          hasTimeoutError: false,
        };
      }
      const isTimeoutFlag = err instanceof PdfOcrRequestError ? err.isTimeout : false;
      const errKind = classifyPdfOcrError(code, err?.message, isTimeoutFlag);
      const isTimeout = errKind === 'timeout_504';

      errorCode = code || (isTimeout ? 504 : errKind === 'rate_limit_429' ? 429 : null);
      hasTimeoutError = isTimeout;
      batchError =
        err?.message ||
        (isTimeout
          ? 'انتهت مهلة قراءة الصفحة الحالية (504). جرّب «استخراج الصفحة الحالية فقط» أو تقسيم الملف.'
          : errKind === 'rate_limit_429'
          ? 'تم تجاوز حد الطلبات المؤقت لواجهة Gemini API (429). انتظر انتهاء فترة التهدئة أو راجع Settings > Secrets.'
          : 'تعذر قراءة الصفحة الحالية من PDF عبر الذكاء الاصطناعي.');

      if (session.currentProcessingPage !== null) {
        failedPages.push(session.currentProcessingPage);
      }
      session.lastError = batchError;
      session.lastErrorCode = errorCode;
      session.hasTimeoutError = hasTimeoutError;
      session.errorKind = errKind;
    } finally {
      if (pdfDoc && typeof pdfDoc.destroy === 'function') {
        await pdfDoc.destroy().catch(() => {});
      }
      if (failedPages.length > 0) {
        session.failedPageNumbers = Array.from(new Set([...session.failedPageNumbers, ...failedPages])).sort((a, b) => a - b);
      }
      session.currentProcessingPage = null;
      session.isProcessing = false;
      this.notify();
    }

    return {
      html: collectedHtml.join(''),
      pageResults,
      processedCount: succeededPages.length,
      error: batchError,
      errorCode,
      hasTimeoutError,
    };
  }

  public async renderRemainingBatchAsImages(
    sessionId: string,
    count = 10
  ): Promise<{ html: string; pageResults: Array<{ pageNumber: number; html: string }>; processedCount: number; error: string | null }> {
    const session = this.sessions.get(sessionId);
    if (!session || session.pendingPageNumbers.length === 0) {
      return { html: '', pageResults: [], processedCount: 0, error: null };
    }

    session.isProcessing = true;
    session.lastError = null;
    this.notify();

    const targetPages = session.pendingPageNumbers.slice(0, count);
    const imgBlocks: string[] = [];
    const pageResults: Array<{ pageNumber: number; html: string }> = [];
    const renderedPages: number[] = [];
    let renderError: string | null = null;
    let pdfDoc: any = null;

    try {
      const loadingTask = pdfjsLib.getDocument({ data: session.rawBytes.slice() } as any);
      pdfDoc = await loadingTask.promise;

      for (const pNum of targetPages) {
        const page = await pdfDoc.getPage(pNum);
        const rendered = await renderPdfPageToJpeg(page, 1300, 0.86);
        const block = `<div data-pdf-fallback-page="${pNum}" style="text-align: center; margin: 6pt 0;"><img src="${rendered.dataUrl}" alt="صفحة PDF ${pNum}" style="max-width: 100%; height: auto; border: 1px solid #cbd5e1; border-radius: 4px;" /></div>`;
        imgBlocks.push(block);
        pageResults.push({ pageNumber: pNum, html: block });
        renderedPages.push(pNum);
        if (typeof page.cleanup === 'function') page.cleanup();
      }
    } catch (err: any) {
      renderError = err?.message || 'تعذر تحويل صفحات PDF المتبقية إلى صور.';
      session.lastError = renderError;
    } finally {
      if (pdfDoc && typeof pdfDoc.destroy === 'function') {
        await pdfDoc.destroy().catch(() => {});
      }
      if (renderedPages.length > 0) {
        const doneSet = new Set(renderedPages);
        session.completedPageNumbers = [...session.completedPageNumbers, ...renderedPages];
        session.pendingPageNumbers = session.pendingPageNumbers.filter((p) => !doneSet.has(p));
      }
      session.isProcessing = false;
      this.notify();
    }

    return {
      html: imgBlocks.join(''),
      pageResults,
      processedCount: renderedPages.length,
      error: renderError,
    };
  }
}

export const pdfImportSessionManager = new PdfImportSessionManager();

function detectPdfPaperSize(widthPt: number, heightPt: number): {
  paperSize: PaperSize;
  orientation: 'portrait' | 'landscape';
} {
  const orientation: 'portrait' | 'landscape' = widthPt > heightPt + 5 ? 'landscape' : 'portrait';
  const shortMm = (Math.min(widthPt, heightPt) * 25.4) / 72;
  const longMm = (Math.max(widthPt, heightPt) * 25.4) / 72;

  const presets: Array<{ id: PaperSize; w: number; h: number }> = [
    { id: 'A4', w: 210, h: 297 },
    { id: 'Letter', w: 215.9, h: 279.4 },
    { id: 'A5', w: 148, h: 210 },
    { id: 'A3', w: 297, h: 420 },
    { id: 'Legal', w: 215.9, h: 355.6 },
    { id: 'Executive', w: 184.15, h: 266.7 },
    { id: 'B4', w: 250, h: 353 },
    { id: 'B5', w: 176, h: 250 },
    { id: 'A6', w: 105, h: 148 },
  ];

  let bestId: PaperSize = 'A4';
  let bestDiff = Infinity;
  for (const p of presets) {
    const diff = Math.abs(shortMm - p.w) + Math.abs(longMm - p.h);
    if (diff < bestDiff) {
      bestDiff = diff;
      bestId = p.id;
    }
  }
  return {
    paperSize: bestDiff <= 20 ? bestId : 'A4',
    orientation,
  };
}

async function extractEmbeddedImagesFromPdfPage(page: any): Promise<string[]> {
  const images: string[] = [];
  try {
    if (typeof page.getOperatorList !== 'function' || typeof document === 'undefined') {
      return images;
    }
    const ops = await page.getOperatorList();
    const fns = ops.fnArray;
    const args = ops.argsArray;
    const paintOps = new Set([
      (pdfjsLib as any).OPS?.paintImageXObject,
      (pdfjsLib as any).OPS?.paintInlineImageXObject,
      (pdfjsLib as any).OPS?.paintImageMaskXObject,
    ]);
    for (let i = 0; i < fns.length; i++) {
      if (paintOps.has(fns[i])) {
        const objId = args[i]?.[0];
        if (!objId || typeof objId !== 'string') continue;
        let imgObj: any = null;
        if (page.objs && typeof page.objs.get === 'function') {
          imgObj = await new Promise((resolve) => {
            try {
              page.objs.get(objId, (data: any) => resolve(data));
            } catch {
              resolve(null);
            }
          });
        }
        if (imgObj && imgObj.data && imgObj.width >= 40 && imgObj.height >= 40) {
          const isFullPageScan =
            (imgObj.width >= 900 && imgObj.height >= 1200) ||
            (imgObj.width >= 1200 && imgObj.height >= 900);
          if (!isFullPageScan && images.length < 5) {
            const canvas = document.createElement('canvas');
            canvas.width = imgObj.width;
            canvas.height = imgObj.height;
            const ctx = canvas.getContext('2d');
            if (ctx) {
              const imgData = ctx.createImageData(imgObj.width, imgObj.height);
              const srcData = imgObj.data;
              if (srcData.length === imgObj.width * imgObj.height * 4) {
                imgData.data.set(srcData);
              } else if (srcData.length === imgObj.width * imgObj.height * 3) {
                let p = 0;
                for (let j = 0; j < srcData.length; j += 3) {
                  imgData.data[p++] = srcData[j];
                  imgData.data[p++] = srcData[j + 1];
                  imgData.data[p++] = srcData[j + 2];
                  imgData.data[p++] = 255;
                }
              }
              ctx.putImageData(imgData, 0, 0);
              images.push(canvas.toDataURL('image/jpeg', 0.85));
            }
          }
        }
      }
    }
  } catch (err) {
    console.warn('PDF image extraction notice:', err);
  }
  return images;
}

async function extractLinkAnnotationsFromPdfPage(page: any): Promise<PdfLinkAnnotation[]> {
  const links: PdfLinkAnnotation[] = [];
  try {
    if (typeof page?.getAnnotations !== 'function') return links;
    const annots = await page.getAnnotations();
    if (!Array.isArray(annots)) return links;
    for (const ann of annots) {
      const url = typeof ann?.url === 'string' ? ann.url.trim() : '';
      if (!url || !/^(https?:\/\/|mailto:|tel:)/i.test(url)) continue;
      if (!Array.isArray(ann?.rect) || ann.rect.length < 4) continue;
      const x1 = Math.min(Number(ann.rect[0]) || 0, Number(ann.rect[2]) || 0);
      const x2 = Math.max(Number(ann.rect[0]) || 0, Number(ann.rect[2]) || 0);
      const y1 = Math.min(Number(ann.rect[1]) || 0, Number(ann.rect[3]) || 0);
      const y2 = Math.max(Number(ann.rect[1]) || 0, Number(ann.rect[3]) || 0);
      if (x2 > x1 && y2 > y1) {
        links.push({ url, x1, y1, x2, y2 });
      }
    }
  } catch {}
  return links;
}

function attachLinkAnnotationsToLines(lines: PdfExtractedLine[], pageLinks: PdfLinkAnnotation[]): void {
  if (!pageLinks.length || !lines.length) return;
  for (const line of lines) {
    const lineW = Math.max(1, line.maxX - line.minX);
    const matched: Array<{ url: string; fullSpan?: boolean }> = [];
    for (const ann of pageLinks) {
      const yOverlap = line.y >= ann.y1 - line.fontSize * 0.45 && line.y <= ann.y2 + line.fontSize * 0.35;
      const xOverlapStart = Math.max(line.minX - 2, ann.x1);
      const xOverlapEnd = Math.min(line.maxX + 2, ann.x2);
      if (yOverlap && xOverlapEnd > xOverlapStart) {
        const overlapRatio = (xOverlapEnd - xOverlapStart) / lineW;
        if (!matched.some((m) => m.url === ann.url)) {
          matched.push({ url: ann.url, fullSpan: overlapRatio >= 0.65 });
        }
      }
    }
    if (matched.length > 0) {
      line.links = matched;
    }
  }
}

export async function extractRichPdfImportResult(
  pdfDocument: any,
  options?: {
    renderScannedFallback?: boolean;
    enableSmartOcr?: boolean;
    autoOcrLimit?: number;
    sourceArrayBuffer?: ArrayBuffer;
    title?: string;
  }
): Promise<RichPdfImportResult> {
  const renderScannedFallback = options?.renderScannedFallback !== false;
  const enableSmartOcr = options?.enableSmartOcr !== false && typeof window !== 'undefined' && typeof document !== 'undefined';
  const autoOcrLimit = options?.autoOcrLimit ?? 12;
  const numPages = pdfDocument?.numPages || 0;

  interface AnalyzedPage {
    pageNumber: number;
    html: string;
    quality: PdfTextQualityAssessment;
    lines: PdfExtractedLine[];
    colLeftX: number;
    colRightX: number;
    embeddedImages: string[];
  }

  const analyzedPages: AnalyzedPage[] = [];
  const recoveryPageNums: number[] = [];
  const corruptedPageNums: number[] = [];
  const scannedPageNums: number[] = [];
  let cleanPagesCount = 0;

  // Geometry & typography telemetry across clean digital pages
  let firstViewportWidth = 595;
  let firstViewportHeight = 842;
  let rtlLineCount = 0;
  let ltrLineCount = 0;
  const globalSizeWeights = new Map<number, number>();
  const globalFamilyWeights = new Map<string, number>();
  let totalCleanFontChars = 0;
  let totalCleanBoldChars = 0;
  const lineSpacingRatios: number[] = [];
  const leftMarginSamplesCm: number[] = [];
  const rightMarginSamplesCm: number[] = [];
  const topMarginSamplesCm: number[] = [];
  const bottomMarginSamplesCm: number[] = [];

  for (let p = 1; p <= numPages; p++) {
    const page = await pdfDocument.getPage(p);
    const viewport = page.getViewport({ scale: 1 });
    if (p === 1) {
      firstViewportWidth = viewport.width || 595;
      firstViewportHeight = viewport.height || 842;
    }
    const textContent = await page.getTextContent();

    // Collect true embedded/system PDF font names & bold/italic flags from page.commonObjs when available
    const extraFontMeta: Record<string, PdfFontObjMeta> = {};
    try {
      const fontKeys = new Set<string>(Object.keys((textContent as any)?.styles || {}));
      for (const it of textContent.items || []) {
        if ((it as any)?.fontName) fontKeys.add(String((it as any).fontName));
      }
      fontKeys.forEach((fk) => {
        try {
          if (page.commonObjs && typeof page.commonObjs.has === 'function' && page.commonObjs.has(fk)) {
            const obj = page.commonObjs.get(fk);
            if (obj) {
              extraFontMeta[fk] = {
                name: obj.name ? String(obj.name) : undefined,
                bold: Boolean(obj.bold),
                black: Boolean(obj.black),
                italic: Boolean(obj.italic),
              };
            }
          }
        } catch {}
      });
    } catch {}

    const { lines, totalChars, rawCombined, medianLineStep, colLeftX, colRightX } = extractLinesFromPdfTextContent(
      textContent,
      viewport.width || 595,
      extraFontMeta
    );
    const pageLinks = await extractLinkAnnotationsFromPdfPage(page);
    attachLinkAnnotationsToLines(lines, pageLinks);
    const quality = assessPdfPageTextQuality(lines, totalChars, rawCombined);

    if (!quality.isEmpty && lines.length > 0) {
      const nonSingleMargins = lines.filter((l) => l.maxX > l.minX);
      if (nonSingleMargins.length > 0) {
        const minPageX = Math.min(...nonSingleMargins.map((l) => l.minX));
        const maxPageX = Math.max(...nonSingleMargins.map((l) => l.maxX));
        const topLineY = Math.max(...nonSingleMargins.map((l) => l.y + l.fontSize));
        const bottomLineY = Math.min(...nonSingleMargins.map((l) => l.y));
        const ptToCm = 2.54 / 72;
        leftMarginSamplesCm.push(Math.max(0.5, Math.min(3.8, minPageX * ptToCm)));
        rightMarginSamplesCm.push(Math.max(0.5, Math.min(3.8, Math.max(0, (viewport.width || 595) - maxPageX) * ptToCm)));
        topMarginSamplesCm.push(Math.max(0.5, Math.min(3.8, Math.max(0, (viewport.height || 842) - topLineY) * ptToCm)));
        bottomMarginSamplesCm.push(Math.max(0.5, Math.min(3.8, Math.max(0, bottomLineY) * ptToCm)));
      }
      for (const l of lines) {
        if (l.hasArabic) rtlLineCount++;
        else ltrLineCount++;
        if (!quality.isCorrupted) {
          const wt = Math.max(1, l.text.length);
          globalSizeWeights.set(l.fontSize, (globalSizeWeights.get(l.fontSize) || 0) + wt);
          globalFamilyWeights.set(l.fontFamily, (globalFamilyWeights.get(l.fontFamily) || 0) + wt);
          totalCleanFontChars += wt;
          if (l.isBold) totalCleanBoldChars += wt;
        }
      }
      if (!quality.isCorrupted && medianLineStep > 0) {
        const pageBodySz = lines.reduce((acc, l) => acc + l.fontSize, 0) / lines.length;
        if (pageBodySz > 0) {
          const ratio = medianLineStep / pageBodySz;
          if (ratio >= 1.05 && ratio <= 2.15) {
            lineSpacingRatios.push(ratio);
          }
        }
      }
    }

    const embeddedImages = await extractEmbeddedImagesFromPdfPage(page);
    const hasContent = lines.length > 0 || embeddedImages.length > 0;

    if (!hasContent) {
      scannedPageNums.push(p);
      recoveryPageNums.push(p);
    } else if (quality.isCorrupted && lines.length > 0) {
      corruptedPageNums.push(p);
      recoveryPageNums.push(p);
    } else {
      cleanPagesCount++;
    }

    analyzedPages.push({
      pageNumber: p,
      html: '',
      quality,
      lines,
      colLeftX,
      colRightX,
      embeddedImages,
    });

    if (typeof page.cleanup === 'function') {
      page.cleanup();
    }
  }

  // Compute true document-wide body fontSize, fontFamily, fontWeight (600-700 for Arabic PDFs), and lineSpacing
  let docFontSize = 14;
  let bestGlobalSizeWt = -1;
  globalSizeWeights.forEach((wt, sz) => {
    if (wt > bestGlobalSizeWt) {
      bestGlobalSizeWt = wt;
      docFontSize = sz;
    }
  });
  if (bestGlobalSizeWt <= 0 && analyzedPages.some((ap) => ap.lines.length > 0 && !ap.quality.isCorrupted)) {
    const firstNonEmpty = analyzedPages.find((ap) => ap.lines.length > 0 && !ap.quality.isCorrupted)!;
    docFontSize = firstNonEmpty.lines[0]?.fontSize || 14;
  }
  docFontSize = Math.max(8, Math.min(32, Math.round(docFontSize * 2) / 2));

  let docFontFamily = "'Noto Naskh Arabic', 'Amiri', 'Cairo', serif";
  let bestGlobalFamWt = -1;
  globalFamilyWeights.forEach((wt, fam) => {
    if (wt > bestGlobalFamWt) {
      bestGlobalFamWt = wt;
      docFontFamily = fam;
    }
  });
  docFontFamily = resolveFontStack(docFontFamily, 'word');

  const isPredominantlyBoldPdf = totalCleanFontChars > 0 && totalCleanBoldChars / totalCleanFontChars >= 0.55;
  const isArabicPdfDoc = totalCleanFontChars === 0 ? true : rtlLineCount >= ltrLineCount;
  // Formal Arabic PDF imports render with Semi-Bold (600) or Bold (700) so text stays crisp & dark without thin/light degradation
  const docFontWeight: string = isPredominantlyBoldPdf ? '700' : isArabicPdfDoc ? '600' : '400';

  let docLineSpacing: number | undefined;
  if (lineSpacingRatios.length > 0) {
    lineSpacingRatios.sort((a, b) => a - b);
    const medRatio = lineSpacingRatios[Math.floor(lineSpacingRatios.length / 2)];
    docLineSpacing = Math.max(1.15, Math.min(1.95, Math.round(medRatio * 20) / 20));
  }

  for (const ap of analyzedPages) {
    // Reject corrupted/garbled/Mojibake page text completely instead of inserting it into the editor
    if (ap.quality.isCorrupted) {
      ap.html = '';
      continue;
    }
    let pageHtml =
      ap.lines.length > 0
        ? buildEditableHtmlFromPdfLines(ap.lines, {
            colLeftX: ap.colLeftX,
            colRightX: ap.colRightX,
            docFontSize,
            docFontFamily,
          })
        : '';
    if (pageHtml && !validateExtractedPdfContent(pageHtml).isValid) {
      pageHtml = '';
      if (!corruptedPageNums.includes(ap.pageNumber)) {
        corruptedPageNums.push(ap.pageNumber);
      }
      if (!recoveryPageNums.includes(ap.pageNumber)) {
        recoveryPageNums.push(ap.pageNumber);
      }
      cleanPagesCount = Math.max(0, cleanPagesCount - 1);
      ap.quality = {
        ...ap.quality,
        isCorrupted: true,
        reason: 'تم رفض مخرجات تالفة أو مشفّرة قبل الإدراج',
      };
      ap.html = '';
      continue;
    }
    if (ap.embeddedImages.length > 0) {
      const imgBlocks = ap.embeddedImages
        .map(
          (imgUrl) =>
            `<p dir="rtl"><br></p><p dir="rtl" style="text-align: center;"><img src="${imgUrl}" alt="صورة من المستند" style="max-width: 85%; height: auto; border: 1px solid #cbd5e1; border-radius: 4px;" /></p><p dir="rtl"><br></p>`
        )
        .join('');
      pageHtml = pageHtml ? `${pageHtml}${imgBlocks}` : imgBlocks;
    }
    ap.html = pageHtml;
  }

  let recoveredPagesCount = 0;
  let ocrError: string | null = null;
  let lastErrorCode: number | null = null;
  let hasTimeoutError = false;
  let errorKind: PdfErrorKind | null = null;
  const failedPageNumbers: number[] = [];
  const completedOcrSet = new Set<number>();

  if (recoveryPageNums.length > 0 && enableSmartOcr) {
    const aiAvailable = await checkServerAiAvailability();
    if (!aiAvailable) {
      ocrError = 'مفتاح Gemini API غير مهيأ في الخادم لقراءة صفحات PDF بالذكاء الاصطناعي. أضف GEMINI_API_KEY من Settings > Secrets لإتاحة القراءة الذكية.';
      lastErrorCode = 503;
      errorKind = 'ai_unconfigured';
    } else {
      // Extract strictly 1 page per request with explicit timeout + bounded backoff for transient errors;
      // stop immediately on 504 / 429 and preserve every succeeded page before surfacing the error.
      const autoBatchPages = recoveryPageNums.slice(0, Math.max(1, autoOcrLimit));
      let activePageNum: number | null = null;
      try {
        for (const pNum of autoBatchPages) {
          activePageNum = pNum;
          const page = await pdfDocument.getPage(pNum);
          const rendered = await renderPdfPageToJpeg(page, 1100, 0.75);
          if (typeof page.cleanup === 'function') page.cleanup();

          const ocrMap = await requestSinglePageOcrWithBackoff(
            {
              pageNumber: pNum,
              imageBase64: rendered.base64,
              mimeType: 'image/jpeg',
            },
            55_000
          );
          const rawOcrHtml = ocrMap.get(pNum);
          if (rawOcrHtml) {
            const ocrHtml = normalizeExtractedPdfToEditableHtml(rawOcrHtml);
            const guard = ocrHtml ? validateExtractedPdfContent(ocrHtml) : null;
            const target = analyzedPages[pNum - 1];
            if (target && ocrHtml && guard?.isValid) {
              target.html = ocrHtml;
              completedOcrSet.add(pNum);
              recoveredPagesCount++;
            } else {
              failedPageNumbers.push(pNum);
              if (guard && !guard.isValid) {
                ocrError = `تم رفض مخرجات تالفة أو رموز ثنائية في الصفحة ${pNum}: ${guard.reason}`;
                errorKind = 'corrupted_binary';
              }
            }
          } else {
            failedPageNumbers.push(pNum);
          }
        }
      } catch (err: any) {
        const code = err instanceof PdfOcrRequestError ? err.statusCode : (err?.statusCode || err?.status || null);
        const isTimeoutFlag = err instanceof PdfOcrRequestError ? err.isTimeout : false;
        const kind = classifyPdfOcrError(code, err?.message, isTimeoutFlag);
        const isTimeout = kind === 'timeout_504';

        errorKind = kind;
        lastErrorCode = code || (isTimeout ? 504 : kind === 'rate_limit_429' ? 429 : null);
        hasTimeoutError = isTimeout;
        ocrError =
          err?.message ||
          (isTimeout
            ? 'انتهت مهلة قراءة الصفحة الحالية (504). جرّب «استخراج الصفحة الحالية فقط» أو تقسيم الملف.'
            : kind === 'rate_limit_429'
            ? 'تم تجاوز حد الطلبات المؤقت لواجهة Gemini API (429). انتظر انتهاء فترة التهدئة أو راجع Settings > Secrets.'
            : 'تعذر تشغيل القراءة الذكية التلقائية لصفحات PDF.');
        if (activePageNum !== null) {
          failedPageNumbers.push(activePageNum);
        }
        console.warn('Smart PDF OCR notice:', ocrError);
      }
    }
  } else if (scannedPageNums.length > 0 && cleanPagesCount === 0 && recoveredPagesCount === 0) {
    errorKind = 'scanned_no_text';
  } else if (corruptedPageNums.length > 0 && cleanPagesCount === 0 && recoveredPagesCount === 0) {
    errorKind = 'corrupted_binary';
    ocrError = 'تم رفض طبقة نص مشفّرة أو تالفة داخل ملف PDF قبل الإدراج. جرّب «استخراج الصفحة الحالية فقط» أو إعادة المحاولة.';
  }

  // Strictly block automatic image fallback whenever 504 / timeout / OCR error occurred (user requirement)
  if (renderScannedFallback && !hasTimeoutError && !ocrError && typeof document !== 'undefined') {
    let fallbackImagesCount = 0;
    for (const item of analyzedPages) {
      if (!item.html.trim() && !completedOcrSet.has(item.pageNumber) && fallbackImagesCount < 10) {
        try {
          const page = await pdfDocument.getPage(item.pageNumber);
          const rendered = await renderPdfPageToJpeg(page, 1250, 0.85);
          item.html = `<div data-pdf-fallback-page="${item.pageNumber}" style="text-align: center; margin: 6pt 0;"><img src="${rendered.dataUrl}" alt="صفحة PDF ${item.pageNumber}" style="max-width: 95%; height: auto; border: 1px solid #cbd5e1; border-radius: 4px;" /></div>`;
          fallbackImagesCount++;
          if (typeof page.cleanup === 'function') page.cleanup();
        } catch (renderErr) {
          console.warn('Scanned PDF page render notice:', renderErr);
        }
      }
    }
  }

  const remainingPendingPages = recoveryPageNums.filter((p) => !completedOcrSet.has(p));
  let finalHtml = '';
  for (let i = 0; i < analyzedPages.length; i++) {
    const ap = analyzedPages[i];
    const hasManualFallback = /data-pdf-fallback-page/.test(ap.html || '');
    let curHtml = (
      ap.html
        ? normalizeExtractedPdfToEditableHtml(ap.html, { allowManualFallbackImages: hasManualFallback })
        : ''
    ).trim();
    if (!curHtml) continue;

    // Ensure root element or paragraphs carry authentic PDF page attribute
    if (typeof document !== 'undefined') {
      try {
        const temp = document.createElement('div');
        temp.innerHTML = curHtml;
        for (const child of Array.from(temp.children)) {
          if (!child.hasAttribute('data-pdf-page') && !child.hasAttribute('data-pdf-ocr-page')) {
            child.setAttribute('data-pdf-page', String(ap.pageNumber));
          }
        }
        curHtml = temp.innerHTML;
      } catch {}
    }

    if (!finalHtml) {
      finalHtml = curHtml;
    } else {
      // Each source PDF page is preserved on its own authentic A4 page
      finalHtml = `${finalHtml}\n${MANUAL_PAGE_BREAK_HTML}\n${curHtml}`;
    }
  }

  let sessionId: string | null = null;
  if ((remainingPendingPages.length > 0 || numPages > 0) && typeof window !== 'undefined') {
    let safeRawBytes: Uint8Array | null = null;
    if (options?.sourceArrayBuffer) {
      try {
        if (options.sourceArrayBuffer.byteLength > 0) {
          safeRawBytes = new Uint8Array(options.sourceArrayBuffer).slice();
        }
      } catch {
        safeRawBytes = null;
      }
    }
    if (!safeRawBytes && typeof pdfDocument?.getData === 'function') {
      try {
        const docData = await pdfDocument.getData();
        if (docData && docData.byteLength > 0) {
          safeRawBytes = new Uint8Array(docData).slice();
        }
      } catch {
        safeRawBytes = null;
      }
    }

    if (safeRawBytes && safeRawBytes.byteLength > 0) {
      const session = pdfImportSessionManager.createSession({
        title: options?.title || 'مستند PDF',
        rawBytes: safeRawBytes,
        totalPages: numPages,
        corruptedPageNumbers: corruptedPageNums,
        scannedPageNumbers: scannedPageNums,
        pendingPageNumbers: remainingPendingPages,
        completedPageNumbers: Array.from(completedOcrSet),
        failedPageNumbers,
        cleanPageCount: cleanPagesCount,
        lastError: ocrError,
        lastErrorCode,
        hasTimeoutError,
        errorKind,
      });
      sessionId = session.id;
    }
  }

  // Fallback if all pages were skipped and no clean/recovered text was produced yet
  if (!finalHtml.trim() && analyzedPages.length > 0) {
    finalHtml = analyzedPages
      .slice(0, 6)
      .map((p) => p.html)
      .filter(Boolean)
      .join('');
  }
  if (!finalHtml.trim()) {
    finalHtml = '<p dir="rtl"><br></p>';
  }

  const { paperSize, orientation } =
    cleanPagesCount === 0 && recoveredPagesCount === 0
      ? { paperSize: 'A4' as PaperSize, orientation: 'portrait' as const }
      : detectPdfPaperSize(firstViewportWidth, firstViewportHeight);
  let detectedDirection: 'rtl' | 'ltr' = cleanPagesCount === 0 && recoveredPagesCount === 0
    ? 'rtl'
    : rtlLineCount >= ltrLineCount
    ? 'rtl'
    : 'ltr';
  if ((cleanPagesCount > 0 || recoveredPagesCount > 0) && rtlLineCount === 0 && ltrLineCount === 0) {
    const plainOcr = finalHtml.replace(/<[^>]*>/g, ' ');
    const arMatches = plainOcr.match(/[\u0600-\u06FF]/g)?.length || 0;
    const latMatches = plainOcr.match(/[A-Za-z]/g)?.length || 0;
    detectedDirection = arMatches >= latMatches ? 'rtl' : 'ltr';
  }
  const round2 = (n: number) => Math.round(n * 100) / 100;
  const minOrDefault = (arr: number[], fallback: number) =>
    arr.length > 0 ? round2(Math.min(...arr)) : fallback;
  const extractedMargins =
    cleanPagesCount > 0 && leftMarginSamplesCm.length > 0
      ? {
          top: minOrDefault(topMarginSamplesCm, 1.27),
          bottom: minOrDefault(bottomMarginSamplesCm, 1.27),
          left: minOrDefault(leftMarginSamplesCm, 1.27),
          right: minOrDefault(rightMarginSamplesCm, 1.27),
        }
      : undefined;

  const extractedMetadata: Partial<WordDocumentState> = {
    paperSize,
    orientation,
    direction: detectedDirection,
    textAlign: detectedDirection === 'rtl' ? 'right' : 'left',
    fontSize: docFontSize,
    fontFamily: docFontFamily,
    fontWeight: docFontWeight,
    isBold: Number(docFontWeight) >= 700,
    ...(docLineSpacing ? { lineSpacing: docLineSpacing } : {}),
    ...(extractedMargins ? { margins: 'custom', customMargins: extractedMargins } : {}),
  };

  return {
    html: finalHtml,
    totalPages: numPages,
    cleanPagesCount,
    recoveredPagesCount,
    pendingOcrPagesCount: remainingPendingPages.length,
    failedPageNumbers,
    sessionId,
    ocrError,
    lastErrorCode,
    hasTimeoutError,
    errorKind,
    extractedMetadata,
  };
}

export async function extractFormattedHtmlFromPdfDocument(
  pdfDocument: any,
  options?: { renderScannedFallback?: boolean; enableSmartOcr?: boolean }
): Promise<string> {
  const res = await extractRichPdfImportResult(pdfDocument, options);
  return res.html;
}
