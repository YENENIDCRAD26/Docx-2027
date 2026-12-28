/**
 * Arabic PDF OCR & ToUnicode CMap Text Normalization Engine
 *
 * Designed for lossless legal/administrative Arabic documents before insertion at caretAnchor
 * and calling syncLinkedDocumentFlow inside a single atomic Undo/Redo step.
 *
 * Guarantees:
 * - Output HTML blocks strictly carry: dir="rtl", direction: rtl, unicode-bidi: plaintext, letter-spacing: 0px
 * - NEVER silently force-replaces proper names or titles (e.g. غلاب/غالب، صالح/سالح، الجلال/الجـالل).
 *   Instead surfaces them in an interactive Diff Review List (قائمة مراجعة الفروقات) with approved=false
 *   so the user decides before final commit.
 */

export type PdfDiffCategory = 'safe_normalization' | 'name_title';

export type PdfStructuralRuleId =
  | 'rule_kashida_bidi'
  | 'rule_stray_diacritics'
  | 'rule_brackets_spacing'
  | 'rule_punctuation_cleanup'
  | 'rule_paragraph_splitting';

export interface PdfNormalizationDiffItem {
  id: string;
  category: PdfDiffCategory;
  kind: 'structural' | 'token' | 'contextual';
  ruleId?: PdfStructuralRuleId;
  original: string;
  replacement: string;
  contextSnippet: string;
  reason: string;
  approved: boolean;
  count: number;
  /** Exact source substring/phrase to match (used for token & name_title toggles) */
  matchText?: string;
  /** Original suggested replacement before any user edit */
  defaultReplacement?: string;
  /** Context regex source for contextual items like medical عالج -> علاج */
  contextRegexSource?: string;
  /** Character offset in normalized working text for single-occurrence targeting if needed */
  occurrenceIndex?: number;
}

export interface PdfNormalizationStats {
  kashidaRemoved: number;
  bidiRemoved: number;
  strayDiacriticsRemoved: number;
  splitWordsJoined: number;
  bracketsSeparated: number;
  punctuationFixed: number;
  paragraphsSplit: number;
  nameCandidatesFound: number;
}

export interface PdfNormalizationAnalysis {
  originalText: string;
  baseNormalizedText: string;
  finalText: string;
  finalHtml: string;
  diffItems: PdfNormalizationDiffItem[];
  hasPdfArtifacts: boolean;
  hasSensitiveNames: boolean;
  stats: PdfNormalizationStats;
}

const ARABIC_CHAR_CLASS = '\\u0621-\\u064A\\u0671-\\u06D3';
const ARABIC_DIACRITIC_CLASS = '\\u064B-\\u065F\\u0670';
const ARABIC_TANWIN_CLASS = '\\u064B\\u064C\\u064D';
const HIDDEN_BIDI_AND_ZW_REGEX = /[\u200B-\u200F\u202A-\u202E\u2066-\u2069\u2060\u180E\uFEFF\u00AD]/g;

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

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function normalizePresentationAndHiddenChars(raw: string): string {
  if (!raw) return '';
  let mapped = '';
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    mapped += PUA_AND_PRESENTATION_MAP[ch] ?? ch;
  }
  return mapped
    .replace(/\r\n?/g, '\n')
    .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, ' ')
    .normalize('NFKC')
    .normalize('NFC');
}

/**
 * Strips excess Kashida/Tatweel (\u0640+), hidden Bidi controls (\u200e, \u200f, \u202a-\u202e, \u2066-\u2069),
 * zero-width characters, diacritics attached to digits (e.g. 2ً40 -> 240), and stray mid-word
 * diacritics/Tanwin (e.g. بهًيئتهـا -> بهيئتها), while preserving valid word-final Tanwin (أولاً، ثانياً، عملاً).
 */
export function stripKashidaBidiAndStrayDiacritics(
  raw: string,
  options?: { stripKashidaAndBidi?: boolean; stripStrayDiacritics?: boolean }
): string {
  if (!raw) return '';
  const doKashidaBidi = options?.stripKashidaAndBidi !== false;
  const doDiacritics = options?.stripStrayDiacritics !== false;

  let out = normalizePresentationAndHiddenChars(raw);

  if (doKashidaBidi) {
    out = out
      .replace(HIDDEN_BIDI_AND_ZW_REGEX, '')
      // Remove excess Kashida / Tatweel characters while preserving single Hijri year marker (e.g. 1442هـ)
      .replace(/([0-9\u0660-\u0669]ه)\u0640+/g, '$1\uE000')
      .replace(/\u0640+/g, '')
      .replace(/\uE000/g, '\u0640');
  }

  if (doDiacritics) {
    // Remove diacritics glued before/between/after Western or Arabic-Indic digits (e.g. 2ً40 -> 240)
    out = out
      .replace(new RegExp(`([0-9\\u0660-\\u0669])[${ARABIC_DIACRITIC_CLASS}]+`, 'g'), '$1')
      .replace(new RegExp(`[${ARABIC_DIACRITIC_CLASS}]+(?=[0-9\\u0660-\\u0669])`, 'g'), '')
      // Remove stray diacritics glued onto brackets, slashes, or punctuation (e.g. "(ً", "/ً")
      .replace(new RegExp(`([(\\[«"'/:،؛.!؟\\-])[${ARABIC_DIACRITIC_CLASS}]+`, 'g'), '$1')
      .replace(new RegExp(`[${ARABIC_DIACRITIC_CLASS}]+(?=[)\\]»"'/:،؛.!؟])`, 'g'), '')
      // Strip orphaned word-start Tanwin before Arabic letters (Arabic never begins a word with Tanwin)
      .replace(new RegExp(`(^|[\\s(\\[«"'])[${ARABIC_TANWIN_CLASS}]+(?=[${ARABIC_CHAR_CLASS}])`, 'g'), '$1')
      // Remove spaces right before combining diacritics inside Arabic runs
      .replace(new RegExp(`([${ARABIC_CHAR_CLASS}])\\s+([${ARABIC_DIACRITIC_CLASS}]+)`, 'g'), '$1$2')
      // Swap non-Tanwin diacritic appearing at start of word before first Arabic letter (OCR artifact)
      .replace(new RegExp(`(^|\\s)([\\u064E-\\u065F\\u0670]+)([${ARABIC_CHAR_CLASS}])`, 'g'), '$1$3$2')
      // Remove illegal mid-word Tanwin (ً ٌ ٍ) before another Arabic letter or Tatweel (e.g. بهًيئتهـا -> بهيئتها)
      .replace(
        new RegExp(`([${ARABIC_CHAR_CLASS}])[${ARABIC_TANWIN_CLASS}]+(?=[${ARABIC_CHAR_CLASS}\\u0640])`, 'g'),
        '$1'
      )
      // Remove standalone floating diacritics surrounded by whitespace/boundaries
      .replace(new RegExp(`(^|\\s)[${ARABIC_DIACRITIC_CLASS}]+(?=$|\\s)`, 'g'), '$1')
      // Collapse repeated identical diacritics on same letter
      .replace(new RegExp(`([${ARABIC_DIACRITIC_CLASS}])\\1+`, 'g'), '$1')
      // Canonicalize Shadda order and collapse multiple conflicting vowels on same consonant
      .replace(/([\u064B-\u0650\u0652\u0670])\u0651/g, '\u0651$1')
      .replace(/[\u064E-\u0650\u0652]([\u064B-\u064D])/g, '$1')
      .replace(/([\u064B-\u064D])[\u064E-\u0650\u0652]/g, '$1');
  }

  return out.normalize('NFC');
}

/**
 * Unambiguous visual LTR-reversed Arabic legal/document tokens (NEVER proper names).
 */
const UNAMBIGUOUS_REVERSED_ARABIC_MAP: Array<[RegExp, string]> = [
  [/ميحرلا\s*نمحرلا\s*هللا\s*مسب/g, 'بسم الله الرحمن الرحيم'],
  [/ميحرلانمحرلاهللامسب/g, 'بسم الله الرحمن الرحيم'],
  [/هيلع\s*ىعدملا|هيلعىعدملا|ىعدملا\s*هيلع/g, 'المدعى عليه'],
  [/ةمكحملا/g, 'المحكمة'],
  [/نيعدملا/g, 'المدعين'],
  [/ةكرتلا/g, 'التركة'],
  [/ةمسقلا/g, 'القسمة'],
  [/ةيضقلا/g, 'القضية'],
  [/ةليضف/g, 'فضيلة'],
  [/ةنسل/g, 'لسنة'],
  [/ةيماتخلا/g, 'الختامية'],
  [/ةعفارملا/g, 'المرافعة'],
  [/ةضيرعلا/g, 'العريضة'],
  [/ةلماشلا/g, 'الشاملة'],
  [/ةثلاثلا/g, 'الثلاثة'],
  [/ةينوناقلا/g, 'القانونية'],
  [/ةيعرشلا/g, 'الشرعية'],
  [/ةيئاضقلا/g, 'القضائية'],
  [/ةحلسألا/g, 'الأسلحة'],
  [/ةيبنجلا/g, 'الجنبية'],
  [/ةشاعإلا/g, 'الإعاشة'],
  [/ةيونسلا/g, 'السنوية'],
  [/فيراصم/g, 'مصاريف'],
  [/فيلاكت/g, 'تكاليف'],
  [/ميمرت/g, 'ترميم'],
  [/غلابملا/g, 'المبالغ'],
  [/ةئامسمخ/g, 'خمسمائة'],
  [/ةئامتس/g, 'ستمائة'],
  [/ةئامثالث/g, 'ثلاثمائة'],
  [/نينويلم/g, 'مليونين'],
  [/نييلام/g, 'ملايين'],
  [/هللاو/g, 'والله'],
];

/**
 * Unambiguous Lam-Alef (`ال` <-> `لا`) and PDF glyph swaps (strictly excluding proper names/titles).
 */
const UNAMBIGUOUS_LIGATURE_SWAP_RULES: Array<{ regex: RegExp; replacer: string }> = [
  { regex: /األ/g, replacer: 'الأ' },
  { regex: /اإل/g, replacer: 'الإ' },
  { regex: /اآل/g, replacer: 'الآ' },
  { regex: /اال(?=[\u0621-\u064A\u064B-\u0652])/g, replacer: 'الا' },
  { regex: /(^|[\s(\[«"'])إال(?=\s|$|[،؛.!؟:\)\]»"'])/g, replacer: '$1إلا' },
  { regex: /(^|[\s(\[«"'])لئال(?=\s|$|[،؛.!؟:\)\]»"'])/g, replacer: '$1لئلا' },
  { regex: /هؤالء/g, replacer: 'هؤلاء' },
  { regex: /الإخالء|الاخالء/g, replacer: 'الإخلاء' },
  { regex: /(^|[\s(\[«"'وبلفك])(?:إ|ا)\s*خالء(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1إخلاء' },
  { regex: /انقالب/g, replacer: 'انقلاب' },
  { regex: /استقالل/g, replacer: 'استقلال' },
  { regex: /استيالء/g, replacer: 'استيلاء' },
  { regex: /احتالل/g, replacer: 'احتلال' },
  { regex: /إخالل/g, replacer: 'إخلال' },
  { regex: /انحالل/g, replacer: 'انحلال' },
  { regex: /استدالل/g, replacer: 'استدلال' },
  { regex: /مالحظ/g, replacer: 'ملاحظ' },
  { regex: /صالحية/g, replacer: 'صلاحية' },
  { regex: /صالحيات/g, replacer: 'صلاحيات' },
  { regex: /بطالن/g, replacer: 'بطلان' },
  { regex: /خالل/g, replacer: 'خلال' },
  { regex: /عالقة/g, replacer: 'علاقة' },
  { regex: /عالقات/g, replacer: 'علاقات' },
  { regex: /قالدات/g, replacer: 'قلادات' },
  { regex: /ثالثة/g, replacer: 'ثلاثة' },
  { regex: /ثالثين/g, replacer: 'ثلاثين' },
  { regex: /ثالثون/g, replacer: 'ثلاثون' },
  { regex: /ماليين/g, replacer: 'ملايين' },
  { regex: /مالبس/g, replacer: 'ملابس' },
  { regex: /أوالد/g, replacer: 'أولاد' },
  { regex: /تالوة/g, replacer: 'تلاوة' },
  { regex: /تالفي/g, replacer: 'تلافي' },
  { regex: /تالميذ/g, replacer: 'تلاميذ' },
  { regex: /الالزم/g, replacer: 'اللازم' },
  { regex: /الالئح/g, replacer: 'اللائح' },
  { regex: /الالفت/g, replacer: 'اللافت' },
  { regex: /الالحق/g, replacer: 'اللاحق' },
  { regex: /(^|[\s(\[وبلكف])إعالم/g, replacer: '$1إعلام' },
  { regex: /(^|[\s(\[وبلكف])استعالم/g, replacer: '$1استعلام' },
  { regex: /(^|[\s(\[وبلكف])إعالن/g, replacer: '$1إعلان' },
  { regex: /(^|[\s(\[وبلكف])أعال(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1أعلا' },
  { regex: /(^|[\s(\[وبلكف])السالمة(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1السلامة' },
  { regex: /(^|[\s(\[وبلكف])السالم(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1السلام' },
  { regex: /(^|[\s(\[وبلكف])سالمة(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1سلامة' },
  { regex: /(^|[\s(\[وبلكف])بالغ(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1بلاغ' },
  { regex: /(^|[\s(\[وبلكف])كالم(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1كلام' },
  { regex: /(^|[\s(\[وبلكف])امتالك(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1امتلاك' },
  { regex: /(^|[\s(\[وبلكف])استغالل(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1استغلال' },
  { regex: /(^|[\s(\[وبلكف])أوالً(?=$|[\s،؛.!؟:\)\]»"':])/g, replacer: '$1أولاً' },
  { regex: /(^|[\s(\[وبلكف])مثالً(?=$|[\s،؛.!؟:\)\]»"':])/g, replacer: '$1مثلاً' },
  { regex: /(^|[\s(\[وبلكف])فضالً(?=$|[\s،؛.!؟:\)\]»"':])/g, replacer: '$1فضلاً' },
  { regex: /(^|[\s(\[وبلكف])أصالً(?=$|[\s،؛.!؟:\)\]»"':])/g, replacer: '$1أصلاً' },
  { regex: /(^|[\s(\[وبلكف])عقالً(?=$|[\s،؛.!؟:\)\]»"':])/g, replacer: '$1عقلاً' },
  { regex: /(^|[\s(\[وبلكف])بدالً(?=$|[\s،؛.!؟:\)\]»"':])/g, replacer: '$1بدلاً' },
  { regex: /(^|[\s(\[وبلكف])حاالً(?=$|[\s،؛.!؟:\)\]»"':])/g, replacer: '$1حالاً' },
  { regex: /(^|[\s(\[وبلكف])عمالً(?=$|[\s،؛.!؟:\)\]»"':])/g, replacer: '$1عملاً' },
  { regex: /(^|[\s(\[وبلكف])ليالً?(?=\s+ونهار)/g, replacer: '$1ليلاً' },
  { regex: /(^|[\s(\[«"'])أال(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1ألا' },
  { regex: /(^|[\s(\[وبلكف])ألن(ه|ها|هم|هما|هن|ني|نا|ك|كم)?(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1لأن$2' },
  { regex: /(^|[\s(\[وبكف])أل(جل|حد|سباب|وراق|نواع|صحاب|حكام|فراد|عمال|غراض|مور)(?=$|[\s،؛.!؟:\)\]»"'])/g, replacer: '$1لأ$2' },
  {
    regex:
      /(^|[\s(\[وبكف])إل(دارة|جراء|جراءات|عادة|ثبات|صدار|لغاء|تمام|شعار|نشاء|نهاء|عداد|قامة|حالة|زالة|ضافة|بالغ|رفاق|يضاح|دخال|نجاز|سقاط|يقاف|عفاء|خلاء|مضاء|عالن|عالم|ثارة)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    replacer: '$1لإ$2',
  },
];

// Medical treatment context regexes for عالج -> علاج (high confidence, noun position)
// Note: JavaScript \b only works on ASCII \w, so Arabic boundaries MUST use explicit lookahead.
const ARABIC_WORD_END = '(?=$|[\\s،؛.!؟:\\)\\]»"\'\\-])';
const MEDICAL_PRECEDED_REGEX = new RegExp(
  `(^|[\\s(\\[«"'])((?:في|عن|على|إلى|من|نحو|تحت|قيد|بعد|قبل|بشأن|لتغطية|مقابل|ب|ل|تكاليف|مصاريف|نفقات|بدل|أجرة|أجور|فاتورة|فواتير|قيمة|تقرير|مصروفات|مستلزمات|حساب|ثمن)\\s+)([وف]?ال)?عالج${ARABIC_WORD_END}`,
  'g'
);
const MEDICAL_ATTACHED_PREP_REGEX = new RegExp(
  `(^|[\\s(\\[«"'])([وف]?(?:بال|ولل|لل|كال))عالج${ARABIC_WORD_END}`,
  'g'
);
const MEDICAL_FOLLOWED_REGEX = new RegExp(
  `(^|[\\s(\\[«"'])([وف]?(?:ال)?)عالج(?=\\s+(?:والدواء|الطبي|الصحي|النفسي|الجراحي|الفوري|المستعجل|اللازم|المرضى|بالمستشفى|في\\s+المستشفى|والبناء|والإقامة|والاستشفاء|والتمريض|والد|والده|والدها|المورث|المريض|المصاب|مرض|أو\\s+البناء)${ARABIC_WORD_END})`,
  'g'
);
const THALATH_COUNT_REGEX = new RegExp(
  `(^|[\\s(\\[«"'])([وبلفك]?)ثالث(?=(?:\\s*\\(\\s*[3٣]\\s*\\)|\\s+[3٣](?=$|[\\s،؛.!؟:\\)\\]»"']))?\\s*(?:قلادات|قالدات|قلادة|قلائد|أيام|سنوات|سنين|أشهر|شهور|أعوام|مرات|بنات|أخوات|أطراف|أشخاص|جنابي|ملايين|آلاف|رؤوس|قطع|أقداح|بصائر|أبقار|أسلحة|صفحات|عقارات|حالات|أحكام|طلبات|بنود|فقرات|مواد|جنيهات|سيارات|غرف|شقق|محلات|أراضي|أسطوانات|أوراق|حبات|دعاوى|قضايا|دفعات|أقساط)${ARABIC_WORD_END})`,
  'g'
);

// Protected proper names & ambiguous surnames/titles that must NEVER be silently mutated
const PROTECTED_SPLIT_NAME_EXCEPTIONS = new Set([
  'غالب',
  'غلاب',
  'سالح',
  'حلاص',
  'صالح',
  'الجلال',
  'الجالل',
  'دمحم',
  'دمحأ',
  'هدبع',
  'حجار',
  'مساق',
]);

/**
 * Reassembles broken Arabic letters and PDF ligature fragments safely while
 * protecting proper names & titles for user Diff Review.
 */
export function reassembleSplitArabicWords(
  text: string,
  options?: { allowTokenOverrides?: Set<string> | null; applyContextualMedical?: boolean }
): string {
  if (!text) return text;
  const allowSet = options?.allowTokenOverrides ?? null;
  const isAllowed = (orig: string): boolean => !allowSet || allowSet.has(orig);

  let out = text;

  // 1. Specific high-priority split word rules & compound fixes
  const explicitRules: Array<{ regex: RegExp; originalKey: string; replaceFn: (...args: string[]) => string }> = [
    {
      regex: /(^|[\s(\[«"'])ب\s+س\s*م(?=$|[\s،؛.!؟:\)\]»"'])/g,
      originalKey: 'ب سم',
      replaceFn: (_m, p1) => `${p1}بسم`,
    },
    {
      regex: /(^|[\s(\[«"'])ف\s+ضيل\s*([ةه])(?=$|[\s،؛.!؟:\)\]»"'])/g,
      originalKey: 'ف ضيلة',
      replaceFn: (_m, p1, p2) => `${p1}فضيل${p2}`,
    },
    {
      regex: /(^|[\s(\[«"'])([وبف]?)ك\s*ا?لشنكوف(?=$|[\s،؛.!؟:\)\]»"'])/g,
      originalKey: 'ك الشنكوف',
      replaceFn: (_m, p1, p2 = '') => `${p1}${p2}كلاشنكوف`,
    },
    {
      regex: /(^|[\s(\[«"'])([وبفك]?)(?:ج\s+رمل|جر\s+مل)(?=$|[\s،؛.!؟:\)\]»"'])/g,
      originalKey: 'ج رمل',
      replaceFn: (_m, p1, p2 = '') => `${p1}${p2}جرمل`,
    },
    {
      regex: /(^|[\s(\[«"'])([وفب]?)م\s+قدم(و|وا|ة|ي|ين|ه|ها|هم)(?=$|[\s،؛.!؟:\)\]»"'])/g,
      originalKey: 'م قدمو',
      replaceFn: (_m, p1, p2 = '', p3 = 'و') => `${p1}${p2}مقدم${p3}`,
    },
    {
      regex: /(^|[\s(\[«"'])ر\s+يال(?=$|[\s،؛.!؟:\)\]»"'])/g,
      originalKey: 'ر يال',
      replaceFn: (_m, p1) => `${p1}ريال`,
    },
    {
      regex: new RegExp(
        `(^|[\\s(\\[«"'])سالح(?=\\s+(?:آلي|ألماني|روسي|كلاشنكوف|ك\\s+الشنكوف|المورث|ناري|أبيض|شخصي)${ARABIC_WORD_END})`,
        'g'
      ),
      originalKey: 'سالح',
      replaceFn: (_m, p1) => `${p1}سلاح`,
    },
  ];

  for (const rule of explicitRules) {
    out = out.replace(rule.regex, (...args) => {
      const full = String(args[0] || '');
      const prefix = String(args[1] || '');
      const core = full.slice(prefix.length).trim();
      if (!isAllowed(core) && !isAllowed(rule.originalKey)) {
        return full;
      }
      return rule.replaceFn(...(args as string[]));
    });
  }

  // 2. Unambiguous visual-reversed legal words
  for (const [revRx, fixed] of UNAMBIGUOUS_REVERSED_ARABIC_MAP) {
    out = out.replace(revRx, (m) => {
      if (!isAllowed(m.trim())) return m;
      return fixed;
    });
  }

  // 2b. Sequences of >=3 consecutive isolated single Arabic letters (e.g. "ا ل م و ض و ع", "ف ض ي ل ة")
  out = out.replace(
    /(^|[\s(\[«"'])([اأإآبتثجحخدذرزسشصضطظعغفقكلمنهي](?:\s+[اأإآبتثجحخدذرزسشصضطظعغفقكلمنهيئةىؤ]){2,})(?=$|[\s،؛.!؟:\)\]»"'])/g,
    (full, prefix, seq) => {
      const trimmed = seq.trim();
      if (/^أ\s+ب\s+[تج](?:\s+ث)?$/.test(trimmed)) return full;
      if (!isAllowed(trimmed)) return full;
      const merged = trimmed.replace(/\s+/g, '');
      if (PROTECTED_SPLIT_NAME_EXCEPTIONS.has(merged)) return full;
      return `${prefix}${merged}`;
    }
  );

  // Iterative convergence pass for multi-split Arabic words (e.g. "ا لموضوع", "ف ضيل ة")
  for (let pass = 0; pass < 3; pass++) {
    const beforePass = out;

    // 3. Detached definite article "ا ل..." -> "ال..." (e.g. "ا لموضوع" -> "الموضوع", "ا لمدعى" -> "المدعى")
    out = out.replace(
      new RegExp(`(^|[\\s(\\[«"'])ا\\s+ل([${ARABIC_CHAR_CLASS}][${ARABIC_CHAR_CLASS}${ARABIC_DIACRITIC_CLASS}]+)`, 'g'),
      (full, prefix, rest) => {
        const candidate = `ا ل${rest}`;
        if (!isAllowed(candidate)) return full;
        return `${prefix}ال${rest}`;
      }
    );

    // 4. Generic single non-standalone Arabic letter split from its word stem (excluding conjunction 'و' and valid letter markers)
    out = out.replace(
      new RegExp(
        `(^|[\\s(\\[«"'])([اأإآبتثجحخدذرزسشصضطظعغفقكلمنهيئ][${ARABIC_DIACRITIC_CLASS}]*)\\s+([${ARABIC_CHAR_CLASS}][${ARABIC_DIACRITIC_CLASS}]*[${ARABIC_CHAR_CLASS}][${ARABIC_CHAR_CLASS}${ARABIC_DIACRITIC_CLASS}]*)`,
        'g'
      ),
      (full, prefix, lead, rest, offset) => {
        const fullClean = `${lead} ${rest}`;
        if (!isAllowed(fullClean)) return full;
        const before = out.slice(Math.max(0, offset - 28), offset + prefix.length);
        if (/[0-9\u0660-\u0669]\s*$/.test(before) && lead === 'م') return full;
        if (/^[(\[]/.test(prefix) && lead.length === 1) return full;
        if (/^\s*(?:ب|ت|ث|ج|ح|خ|د|ذ|ر|ز|س|ش|ص|ض|ط|ظ|ع|غ|ف|ق|ك|ل|م|ن|ه|ي)$/.test(lead)) {
          const joined = `${lead}${rest}`;
          if (PROTECTED_SPLIT_NAME_EXCEPTIONS.has(joined)) return full;
          return `${prefix}${joined}`;
        }
        return full;
      }
    );

    // 5. Detached single trailing feminine/hamza ending ("... ة" or "... ى" split after word)
    out = out.replace(
      new RegExp(
        `(^|[\\s(\\[«"'])([${ARABIC_CHAR_CLASS}]{2,}[${ARABIC_DIACRITIC_CLASS}]*)\\s+([ةىئؤء][${ARABIC_DIACRITIC_CLASS}]*)(?=$|[\\s،؛.!؟:\\)\\]»"'])`,
        'g'
      ),
      (full, prefix, stem, tail) => {
        const raw = `${stem} ${tail}`;
        if (!isAllowed(raw)) return full;
        return `${prefix}${stem}${tail}`;
      }
    );

    if (out === beforePass) break;
  }

  // 6. Unambiguous Lam-Alef swaps ("إخالء" -> "إخلاء", "قالدات" -> "قلادات", etc.)
  for (const rule of UNAMBIGUOUS_LIGATURE_SWAP_RULES) {
    out = out.replace(rule.regex, (...args) => {
      const m = String(args[0] || '');
      const hasLeadDelim = /^[\s(\[«"'وبلكف]/.test(m) && rule.regex.source.startsWith('(^|');
      const prefix = hasLeadDelim ? String(args[1] || '') : '';
      const core = (prefix ? m.slice(prefix.length) : m).trim();
      if (!isAllowed(core) && !isAllowed(m.trim())) return m;
      return m.replace(new RegExp(rule.regex.source, rule.regex.flags.replace('g', '')), rule.replacer);
    });
  }

  // 7. Count-context "ثالث (3) قلادات" -> "ثلاث (3) قلادات" (never harms "الطرف الثالث")
  out = out.replace(THALATH_COUNT_REGEX, (full, p1, p2 = '') => {
    const core = `${p2}ثالث`;
    if (!isAllowed(core) && !isAllowed('ثالث')) return full;
    return `${p1}${p2}ثلاث`;
  });

  // 8. Contextual medical treatment "عالج" -> "علاج"
  if (options?.applyContextualMedical !== false) {
    out = out
      .replace(MEDICAL_PRECEDED_REGEX, (full, p1, p2, al = '') => {
        if (!isAllowed(`${al}عالج`) && !isAllowed('عالج')) return full;
        return `${p1}${p2}${al}علاج`;
      })
      .replace(MEDICAL_ATTACHED_PREP_REGEX, (full, p1, prep = '') => {
        const core = `${prep}عالج`;
        if (!isAllowed(core) && !isAllowed('عالج')) return full;
        return `${p1}${prep}علاج`;
      })
      .replace(MEDICAL_FOLLOWED_REGEX, (full, p1, al = '') => {
        if (!isAllowed(`${al}عالج`) && !isAllowed('عالج')) return full;
        return `${p1}${al}علاج`;
      });
  }

  return out;
}

/**
 * Separates tightly attached brackets around numbers/words (e.g. "رقم(42)لسنة" -> "رقم (42) لسنة"),
 * cleans repeated punctuation ("،،،" -> "،", "...." -> ".") without breaking decimals/thousands,
 * and splits major legal/ordinal headings & list items into independent lines/paragraphs.
 */
export function normalizeBracketsPunctuationAndParagraphs(
  text: string,
  options?: {
    fixBrackets?: boolean;
    fixPunctuation?: boolean;
    splitParagraphs?: boolean;
  }
): string {
  if (!text) return '';
  let out = text;

  if (options?.fixBrackets !== false) {
    out = out
      // Tighten internal whitespace inside (), [], «»
      .replace(/([(\[«])\s+/g, '$1')
      .replace(/\s+([)\]»])/g, '$1')
      // Ensure clean space before '(' / '[' / '«' when attached directly to word or digit
      .replace(/([\u0621-\u064A\u0671-\u06D3\u0660-\u06690-9A-Za-z])(\(|\[|«)/g, '$1 $2')
      // Ensure clean space after ')' / ']' / '»' when attached directly to word or digit (not punctuation)
      .replace(/(\)|\]|»)([\u0621-\u064A\u0671-\u06D3\u0660-\u06690-9A-Za-z])/g, '$1 $2');
  }

  if (options?.fixPunctuation !== false) {
    out = out
      // Repeated commas: "،،،" or ",,," or ",،" -> "،" (without touching single digit commas like 3,360,000)
      .replace(/[،,]{2,}/g, '،')
      // Repeated periods: "...." or "..." or ".." -> "." (without touching decimal points like 45.5)
      .replace(/\.{2,}/g, '.')
      // Mixed repeated punctuation combos like "،..." or "..،" -> single mark
      .replace(/[،,]\s*\.{2,}/g, '.')
      .replace(/\.{2,}\s*[،,]/g, '.')
      // Repeated Arabic semicolons / question / exclamation marks
      .replace(/؛{2,}/g, '؛')
      .replace(/؟{2,}/g, '؟')
      .replace(/!{2,}/g, '!')
      // Tighten space before punctuation
      .replace(/\s+([،؛.!؟:])/g, '$1')
      // Single space after Arabic comma / semicolon when followed directly by a letter
      .replace(/([،؛])(?=[\u0621-\u064A\u0671-\u06D3A-Za-z])/g, '$1 ')
      // Collapse multi-spaces inside lines (keeping newlines intact)
      .replace(/[ \t]{2,}/g, ' ');
  }

  if (options?.splitParagraphs !== false) {
    out = out
      // Split inline ordinal headings (أولاً، ثانياً، ثالثاً، رابعاً، خامساً...) whether preceded by space or sentence punctuation
      .replace(
        /(?:(?<=[^\n])\s+|(?<=[.،؛:؟!\)\]»"])\s*)((?:أولاً|ثانياً|ثالثاً|رابعاً|خامساً|سادساً|سابعاً|ثامناً|تاسعاً|عاشراً|أولا|ثانيا|ثالثا|رابعا|خامسا)\s*(?:[:：\-،]|(?=\s+[\u0621-\u064A\u0671-\u06D3])))/g,
        '\n$1'
      )
      // Split inline numbered hyphen items ("1 - ...", "2 - ...", "1-...", "١ - ...") into independent paragraphs (guarding against dates/ranges)
      .replace(
        /(?:(?<=[^\n\d\-\/])\s+|(?<=[.،؛:؟!\)\]»"])\s*)((?:[1-9]\d?|[\u0661-\u0669][\u0660-\u0669]?)\s*-\s*)(?=[\u0621-\u064A\u0671-\u06D3])/g,
        '\n$1'
      )
      // Split inline OCR-reversed "-1 " / "-2 " items after sentence punctuation
      .replace(
        /(?<=[.،؛:؟!\)])\s*(-\s*[1-9]\d?\s+)(?=[\u0621-\u064A\u0671-\u06D3])/g,
        '\n$1'
      )
      // Split inline Arabic-Indic numbered dot items ("١. ...", "٢. ...") always, and Western numbered dot items ("1. ...", "2. ...") when starting a clause
      .replace(
        /(?:(?<=[^\n\d.])\s+|(?<=[.،؛:؟!\)\]»"])\s*)((?:[\u0661-\u0669][\u0660-\u0669]?)\s*\.\s*)(?=[\u0621-\u064A\u0671-\u06D3])/g,
        '\n$1'
      )
      .replace(
        /(?:(?<=[^\n\d.])\s+|(?<=[.،؛:؟!\)\]»"])\s*)((?:[1-9]|1[0-9]|20)\s*\.\s+)(?=[\u0621-\u064A\u0671-\u06D3](?!\s))/g,
        '\n$1'
      )
      // Split major colon headings preceded by period/bracket/punctuation
      .replace(
        /(?<=[.!؟؛\)])\s*((?:الموضوع|الطلبات\s+الختامية|الوقائع|الأسباب|الخلاصة|الحيثيات)\s*:)/g,
        '\n$1'
      );
  }

  return out
    .split('\n')
    .map((line) =>
      line
        .replace(/[ \t]+/g, ' ')
        .trim()
        // Collapse duplicated item prefixes at line start (e.g. "5 - 5 -" or "٦. ٦." or "3) 3)") without touching financial figures like 3,360,000
        .replace(/^((?:[1-9]\d?|[\u0661-\u0669][\u0660-\u0669]?)\s*[\-\.\)])\s*\1\s*/u, '$1 ')
    )
    .filter((line) => line.length > 0)
    .join('\n');
}

/**
 * Formats plain normalized text into independent RTL paragraphs preserving:
 * letter-spacing: 0px, dir="rtl", unicode-bidi: plaintext.
 */
export function formatNormalizedPdfTextToHtml(normalizedText: string): string {
  if (!normalizedText || !normalizedText.trim()) {
    return '<p dir="rtl" style="direction: rtl; unicode-bidi: plaintext; letter-spacing: 0px; text-align: right;"><br></p>';
  }

  const lines = normalizedText
    .replace(/\r\n?/g, '\n')
    .split('\n')
    .map((l) => l.trim())
    .filter((l) => l.length > 0);

  if (lines.length === 0) {
    return '<p dir="rtl" style="direction: rtl; unicode-bidi: plaintext; letter-spacing: 0px; text-align: right;"><br></p>';
  }

  return lines
    .map((line) => {
      const isCenteredHeading =
        /^[\[\(\s«"]*بسم\s+الله\s+الرحمن\s+الرحيم[\]\)\s»"]*$/.test(line) ||
        /^والله\s+ولي\s+التوفيق[،.]*$/.test(line);
      const align = isCenteredHeading ? 'center' : 'right';
      return `<p dir="rtl" style="direction: rtl; unicode-bidi: plaintext; letter-spacing: 0px; text-align: ${align};">${escapeHtml(line)}</p>`;
    })
    .join('\n');
}

interface SensitiveNameCandidatePattern {
  id: string;
  regex: RegExp;
  getOriginal: (match: RegExpExecArray) => string;
  getReplacement: (match: RegExpExecArray) => string;
  reason: string;
}

const SENSITIVE_NAME_AND_TITLE_PATTERNS: SensitiveNameCandidatePattern[] = [
  {
    id: 'name_ghalab_ghalib',
    // غالب when in a person-name / surname context (never auto-overwrite!)
    regex:
      /(?:(?:الأستاذ|الأخ|العدل|القاضي|المدعى\s+عليه|وكيل|وكيلهم|المفوض|أنس|مسعد|محمد|دمحم|علي|أحمد|دمحأ|قاسم|مساق|صالح|سالح|حلاص|راجح|حجار|عبده|هدبع|محسن|نسحم|دولة|مناف|ياسر|عبد\s*العزيز)[\s/:]+(?:[\u0621-\u064A]{2,14}\s+){0,5})(غالب)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[1],
    getReplacement: () => 'غلاب',
    reason: 'اسم علم / لقب عائلي (غالب ↔ غلاب) — لا يُستبدل تلقائياً إلا بموافقتك',
  },
  {
    id: 'name_ghalab_to_ghalib',
    // غلاب surfaced for Diff Review (approved=false by default so it remains غلاب unless user switches to غالب)
    regex: /(^|[\s/(\[«"'])(غلاب)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'غالب',
    reason: 'اسم علم / لقب عائلي (غلاب ↔ غالب) — يُترك كما هو افتراضياً للمراجعة قبل الاعتماد',
  },
  {
    id: 'name_salih_salih_ocr',
    regex: /(^|[\s/(\[«"']|(?<=^|[\s/(\[«"'])و)(حلاص|سالح)(?![\s]+(?:آلي|ألماني|روسي|كلاشنكوف|ك\s+الشنكوف|المورث|ناري|أبيض|شخصي)(?=$|[\s،؛.!؟:\)\]»"']))(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'صالح',
    reason: 'اسم علم / لقب محتمل تأثر بالـ OCR (سالح / حلاص → صالح)',
  },
  {
    id: 'name_salih_in_person_context',
    regex:
      /(?:(?:العدل|الأخ|الأستاذ|الشيخ|القاضي|عبده|محمد|أحمد|علي|يحيى|ناصر)[\s/:]+(?:[\u0621-\u064A]{2,14}\s+){0,2})(صالح)(?=$|[\s،؛.!؟:\)\]»"'])|(^|[\s/(\[«"'])(صالح)(?=\s+(?:أحمد|محمد|علي|غالب|غلاب|عبده|ناصر)${ARABIC_WORD_END})/g,
    getOriginal: (m) => m[1] || m[3],
    getReplacement: () => 'سالح',
    reason: 'اسم علم (صالح ↔ سالح) — للمراجعة فقط ويُبقى افتراضياً دون تغيير',
  },
  {
    id: 'name_jalal',
    regex: /(^|[\s/(\[«"']|(?<=^|[\s/(\[«"'])و)(الجـ?الل)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'الجلال',
    reason: 'اسم علم / لقب عائلي (الجـالل / الجالل ↔ الجلال) — للمراجعة قبل الاعتماد',
  },
  {
    id: 'name_muhammad_rev',
    regex: /(^|[\s/(\[«"']|(?<=^|[\s/(\[«"'])و)(دمحم)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'محمد',
    reason: 'اسم علم معكوس بصرياً (دمحم → محمد)',
  },
  {
    id: 'name_ahmad_rev',
    regex: /(^|[\s/(\[«"']|(?<=^|[\s/(\[«"'])و)(دمحأ)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'أحمد',
    reason: 'اسم علم معكوس بصرياً (دمحأ → أحمد)',
  },
  {
    id: 'name_abduh_rev',
    regex: /(^|[\s/(\[«"']|(?<=^|[\s/(\[«"'])و)(هدبع)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'عبده',
    reason: 'اسم علم معكوس بصرياً (هدبع → عبده)',
  },
  {
    id: 'name_rajeh_rev',
    regex: /(^|[\s/(\[«"']|(?<=^|[\s/(\[«"'])و)(حجار)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'راجح',
    reason: 'اسم علم / لقب معكوس بصرياً (حجار → راجح)',
  },
  {
    id: 'name_qasim_rev',
    regex: /(^|[\s/(\[«"']|(?<=^|[\s/(\[«"'])و)(مساق)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'قاسم',
    reason: 'اسم علم معكوس بصرياً (مساق → قاسم)',
  },
  {
    id: 'name_muhsin_rev',
    regex: /(^|[\s/(\[«"']|(?<=^|[\s/(\[«"'])و)(نسحم)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'محسن',
    reason: 'اسم علم معكوس بصرياً (نسحم → محسن)',
  },
  {
    id: 'name_hanzali_rev',
    regex: /(^|[\s/(\[«"']|(?<=^|[\s/(\[«"'])و)(يلظنحلا)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'الحنظلي',
    reason: 'لقب معكوس بصرياً (يلظنحلا → الحنظلي)',
  },
  {
    id: 'name_moraheq_rev',
    regex: /(^|[\s/(\[«"']|(?<=^|[\s/(\[«"'])و)(قهارم)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'مراهق',
    reason: 'اسم موضع / علم معكوس بصرياً (قهارم → مراهق)',
  },
  {
    id: 'name_yarim_rev',
    regex: /(^|[\s/(\[«"']|(?<=^|[\s/(\[«"'])و)(ميري)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: () => 'يريم',
    reason: 'اسم مدينة / علم معكوس بصرياً (ميري → يريم)',
  },
  {
    id: 'ambiguous_aalaj',
    // Remaining عالج outside the clear medical context (might be a verb or OCR noun علاج)
    regex: /(^|[\s/(\[«"'])((?:ال)?عالج)(?=$|[\s،؛.!؟:\)\]»"'])/g,
    getOriginal: (m) => m[2],
    getReplacement: (m) => (m[2].startsWith('ال') ? 'العلاج' : 'علاج'),
    reason: 'لفظ (عالج / علاج) خارج السياق الطبي الصريح — تأكد هل هو فعل ماضٍ أم اسم',
  },
];

function buildContextSnippet(text: string, index: number, spanLen: number): string {
  const start = Math.max(0, index - 28);
  const end = Math.min(text.length, index + spanLen + 28);
  const prefix = start > 0 ? '…' : '';
  const suffix = end < text.length ? '…' : '';
  return `${prefix}${text.slice(start, end).replace(/\s+/g, ' ').trim()}${suffix}`;
}

/**
 * Fast heuristic check to detect whether pasted or imported Arabic text shows PDF extraction artifacts
 * or sensitive name/title candidates requiring normalization & Diff Review.
 */
export function looksLikeCorruptedArabicPdfText(text: string): boolean {
  if (!text || text.trim().length < 2) return false;
  const hasArabic = /[\u0600-\u06FF\uFB50-\uFDFF\uFE70-\uFEFF]/.test(text);
  if (!hasArabic) return false;

  if (/\u0640/.test(text)) return true;
  if (new RegExp(HIDDEN_BIDI_AND_ZW_REGEX.source).test(text)) return true;
  if (/[\uFB50-\uFDFF\uFE70-\uFEFF]/.test(text)) return true;
  if (new RegExp(`[0-9\\u0660-\\u0669][${ARABIC_DIACRITIC_CLASS}]|[${ARABIC_DIACRITIC_CLASS}][0-9\\u0660-\\u0669]`).test(text)) return true;
  if (new RegExp(`[${ARABIC_CHAR_CLASS}][${ARABIC_TANWIN_CLASS}][${ARABIC_CHAR_CLASS}]`).test(text)) return true;
  if (new RegExp(`(^|\\s)[${ARABIC_TANWIN_CLASS}]+[${ARABIC_CHAR_CLASS}]|[(\\[«"'/:،؛.!؟\\-][${ARABIC_DIACRITIC_CLASS}]`).test(text)) return true;
  if (/(?:^|\s)(?:ب\s+سم|ف\s+ضيل\s*[ةه]|ا\s+ل[\u0621-\u064A]|[وبف]?ك\s*ا?لشنكوف|[وبفك]?(?:ج\s+رمل|جر\s+مل)|[وفب]?م\s+قدم[وواةي]|إخالء|اخالء|الاخالء|الإخالء|قالدات|ميحرلا|هيلعىعدملا)(?=\s|$|[،؛.!؟:\(\)])/.test(text)) return true;
  if (/ث\u0640*الث\s*(?:\(\s*[3٣]\s*\))?\s*(?:قالدات|قلادات|قلائد|قلادة)/.test(text)) return true;
  if (/[\u0621-\u064A0-9\u0660-\u0669][(\[«]|\([0-9\u0660-\u0669]+\)[\u0621-\u064A]/.test(text)) return true;
  if (/[،,]{2,}|\.{2,}/.test(text)) return true;
  if (/(?:(?<=[^\n])\s+|(?<=[.،؛:؟!\)\]»"])\s*)(?:(?:أولاً|ثانياً|ثالثاً|رابعاً|خامساً)\s*[:：\-،]|(?:[1-9]|[\u0661-\u0669])\s*-\s*[\u0621-\u064A]|[\u0661-\u0669]\.\s*[\u0621-\u064A])/.test(text)) return true;
  if (/(?:^|\s|و)(?:سالح|حلاص|الجالل|الجـالل|دمحم|دمحأ|هدبع|حجار|مساق|قهارم|ميري)(?=$|[\s،؛.!؟:\)])/.test(text)) return true;
  if (/(?:^|\s)(?:(?:في|على|عن|تكاليف|نفقات|مصاريف|فواتير|بدل|أجرة)\s+(?:ال)?عالج|[وف]?(?:بال|ولل|لل)عالج)(?=$|[\s،؛.!؟:\)])/.test(text)) return true;
  if (/(?:الأستاذ|الأخ|العدل|القاضي|المدعى\s+عليه|وكيل|وكيلهم|أنس|مسعد|محمد|دمحم|علي|أحمد|دمحأ|قاسم|راجح|حجار|عبده|هدبع|محسن|دولة|مناف|ياسر)\s+(?:[\u0621-\u064A]{2,14}\s+){0,5}غالب(?=$|[\s،؛.!؟:\)])/.test(text)) return true;

  return false;
}

/**
 * Analyzes raw Arabic text from PDF / clipboard, executes deterministic safe cleanup rules,
 * tracks each change & every sensitive proper name/title candidate inside `diffItems` for Diff Review.
 */
export function analyzePdfArabicText(rawText: string): PdfNormalizationAnalysis {
  const originalText = rawText || '';
  const stats: PdfNormalizationStats = {
    kashidaRemoved: 0,
    bidiRemoved: 0,
    strayDiacriticsRemoved: 0,
    splitWordsJoined: 0,
    bracketsSeparated: 0,
    punctuationFixed: 0,
    paragraphsSplit: 0,
    nameCandidatesFound: 0,
  };

  const diffItems: PdfNormalizationDiffItem[] = [];

  // 1. Detect structural pass #1: Excess Kashida & hidden Bidi controls
  const kashidaMatches = originalText.match(/\u0640+/g) || [];
  const bidiMatches = originalText.match(HIDDEN_BIDI_AND_ZW_REGEX) || [];
  stats.kashidaRemoved = kashidaMatches.length;
  stats.bidiRemoved = bidiMatches.length;

  const afterPresAndBidi = stripKashidaBidiAndStrayDiacritics(originalText, {
    stripKashidaAndBidi: true,
    stripStrayDiacritics: false,
  });

  if (stats.kashidaRemoved > 0 || stats.bidiRemoved > 0) {
    const sampleTokenMatch =
      originalText.match(/[^\s\n]*\u0640+[^\s\n]*/) ||
      originalText.match(/[^\s\n]*[\u200E\u200F\u202A-\u202E\u2066-\u2069][^\s\n]*/);
    const sampleOrig = sampleTokenMatch ? sampleTokenMatch[0] : 'كشيدة / محارف Bidi مخفية';
    const sampleFixed = sampleTokenMatch
      ? stripKashidaBidiAndStrayDiacritics(sampleOrig, { stripKashidaAndBidi: true, stripStrayDiacritics: false })
      : 'نص نظيف بدون كشيدة أو محارف مخفية';
    diffItems.push({
      id: 'struct_kashida_bidi',
      category: 'safe_normalization',
      kind: 'structural',
      ruleId: 'rule_kashida_bidi',
      original: sampleOrig,
      replacement: sampleFixed || 'إزالة المحارف المخفية',
      contextSnippet: 'تنظيف التطويل الزائد ومحارف الاتجاه المخفية مع الإبقاء على letter-spacing: 0px',
      reason: `إزالة (${stats.kashidaRemoved}) تطويل كشيدة و(${stats.bidiRemoved}) محرف تحكم Bidi مخفي`,
      approved: true,
      count: stats.kashidaRemoved + stats.bidiRemoved,
    });
  }

  // 2. Detect structural pass #2: Stray diacritics on digits & mid-word Tanwin (2ً40 -> 240, بهًيئتها -> بهيئتها)
  const afterDiacritics = stripKashidaBidiAndStrayDiacritics(afterPresAndBidi, {
    stripKashidaAndBidi: false,
    stripStrayDiacritics: true,
  });
  if (afterDiacritics !== afterPresAndBidi) {
    const strayRegex = new RegExp(
      `[^\\s\\n]*(?:[0-9\\u0660-\\u0669][${ARABIC_DIACRITIC_CLASS}]+|[${ARABIC_DIACRITIC_CLASS}]+[0-9\\u0660-\\u0669]|[${ARABIC_CHAR_CLASS}][${ARABIC_TANWIN_CLASS}]+[${ARABIC_CHAR_CLASS}\\u0640]|[(\\[«"'/:،؛.!؟\\-][${ARABIC_DIACRITIC_CLASS}]+|[${ARABIC_DIACRITIC_CLASS}]+[)\\]»"'/:،؛.!؟])[^\\s\\n]*|(?:^|\\s)[${ARABIC_TANWIN_CLASS}]+[${ARABIC_CHAR_CLASS}]+`,
      'g'
    );
    const straySamples = Array.from(afterPresAndBidi.matchAll(strayRegex));
    stats.strayDiacriticsRemoved = Math.max(1, straySamples.length);
    const firstSample = (straySamples[0]?.[0] || '2ً40 / بهًيئتها').trim();
    const fixedSample = stripKashidaBidiAndStrayDiacritics(firstSample, {
      stripKashidaAndBidi: false,
      stripStrayDiacritics: true,
    });
    diffItems.push({
      id: 'struct_stray_diacritics',
      category: 'safe_normalization',
      kind: 'structural',
      ruleId: 'rule_stray_diacritics',
      original: firstSample,
      replacement: fixedSample,
      contextSnippet: straySamples[0]
        ? buildContextSnippet(afterPresAndBidi, straySamples[0].index || 0, firstSample.length)
        : 'تشكيل شارد ملتصق بالأرقام أو وسط الكلمة',
      reason: 'إزالة التشكيل الشارد الملتصق بالأرقام أو المتداخل وسط الكلمات',
      approved: true,
      count: stats.strayDiacriticsRemoved,
    });
  }

  // 3. Detect & record individual safe word / fragment / contextual replacements
  const afterSafeTokens = reassembleSplitArabicWords(afterDiacritics);
  if (afterSafeTokens !== afterDiacritics) {
    const probePatterns: Array<{
      id: string;
      regex: RegExp;
      reason: string;
      isContextual?: boolean;
      overrideReplacement?: string;
      hasPrefixGroup?: boolean;
      splitSingleLetter?: boolean;
    }> = [
      { id: 'tok_bism', regex: /(^|[\s(\[«"'])(ب\s+س\s*م)(?=$|[\s،؛.!؟:\)\]»"'])/g, reason: 'تجميع حروف البسملة المقطّعة', hasPrefixGroup: true },
      { id: 'tok_fadila', regex: /(^|[\s(\[«"'])(ف\s+ضيل\s*[ةه])(?=$|[\s،؛.!؟:\)\]»"'])/g, reason: 'تجميع كلمة فضيلة المقطّعة', hasPrefixGroup: true },
      { id: 'tok_al_split', regex: new RegExp(`(^|[\\s(\\[«"'])(ا\\s+ل[${ARABIC_CHAR_CLASS}][${ARABIC_CHAR_CLASS}${ARABIC_DIACRITIC_CLASS}]+)`, 'g'), reason: 'وصل همزة الوصل باللام في (الـ...)', hasPrefixGroup: true },
      { id: 'tok_kalashnikov', regex: /(^|[\s(\[«"'])([وبف]?ك\s*ا?لشنكوف)(?=$|[\s،؛.!؟:\)\]»"'])/g, reason: 'تصحيح تقطّع (كلاشنكوف)', hasPrefixGroup: true },
      { id: 'tok_jarmal', regex: /(^|[\s(\[«"'])([وبفك]?(?:ج\s+رمل|جر\s+مل))(?=$|[\s،؛.!؟:\)\]»"'])/g, reason: 'تجميع كلمة (جرمل)', hasPrefixGroup: true },
      { id: 'tok_muqaddimo', regex: /(^|[\s(\[«"'])([وفب]?م\s+قدم(?:و|وا|ة|ي|ين|ه|ها|هم))(?=$|[\s،؛.!؟:\)\]»"'])/g, reason: 'تجميع كلمة (مقدمو)', hasPrefixGroup: true },
      { id: 'tok_ikhla', regex: /(الإخالء|الاخالء|(?:إ|ا)\s*خالء|إخالء|اخالء)/g, reason: 'إصلاح تبديل اللام ألف (إخالء → إخلاء)' },
      { id: 'tok_qaladat', regex: /(قالدات)/g, reason: 'إصلاح تبديل اللام ألف (قالدات → قلادات)' },
      {
        id: 'tok_multi_single_seq',
        regex: /(^|[\s(\[«"'])([اأإآبتثجحخدذرزسشصضطظعغفقكلمنهي](?:\s+[اأإآبتثجحخدذرزسشصضطظعغفقكلمنهيئةىؤ]){2,})(?=$|[\s،؛.!؟:\)\]»"'])/g,
        reason: 'دمج الحروف العربية المتفرقة في كلمة واحدة',
        hasPrefixGroup: true,
      },
      {
        id: 'tok_thalath_count',
        regex: new RegExp(
          `(^|[\\s(\\[«"'])([وبلفك]?ثالث)(?=(?:\\s*\\(\\s*[3٣]\\s*\\)|\\s+[3٣](?=$|[\\s،؛.!؟:\\)\\]»"']))?\\s*(?:قلادات|قالدات|قلادة|قلائد|أيام|سنوات|سنين|أشهر|شهور|أعوام|مرات|بنات|أخوات|أطراف|أشخاص|جنابي|ملايين|آلاف|رؤوس|قطع|أقداح|بصائر|أبقار|أسلحة|صفحات|عقارات|حالات|أحكام|طلبات|بنود|فقرات|مواد|جنيهات|سيارات|غرف|شقق|محلات|أراضي|أسطوانات|أوراق|حبات|دعاوى|قضايا|دفعات|أقساط)${ARABIC_WORD_END})`,
          'g'
        ),
        reason: 'إصلاح تبديل اللام ألف في العدد المعدود (ثالث → ثلاث)',
        hasPrefixGroup: true,
      },
      {
        id: 'tok_medical_ilaj',
        regex: new RegExp(
          `(?:^|[\\s(\\[«"'])(?:(?:في|عن|على|إلى|من|نحو|تحت|قيد|بعد|قبل|بشأن|لتغطية|مقابل|ب|ل|تكاليف|مصاريف|نفقات|بدل|أجرة|أجور|فاتورة|فواتير|قيمة|تقرير|مصروفات|مستلزمات|حساب|ثمن)\\s+((?:[وف]?ال)?عالج)|([وف]?(?:بال|ولل|لل|كال)عالج)|((?:[وف]?ال)?عالج)(?=\\s+(?:والدواء|الطبي|الصحي|النفسي|الجراحي|الفوري|المستعجل|اللازم|المرضى|بالمستشفى|في\\s+المستشفى|والبناء|والإقامة|والاستشفاء|والتمريض|والد|والده|والدها|المورث|المريض|المصاب|مرض|أو\\s+البناء)${ARABIC_WORD_END}))`,
          'g'
        ),
        reason: 'تحويل (عالج → علاج) في سياق الاستشفاء والنفقات الطبية',
        isContextual: true,
      },
      {
        id: 'tok_single_split',
        regex: new RegExp(
          `(^|[\\s(\\[«"'])([بتثجحخدذرزسشصضطظعغفقكلمني])\\s+([${ARABIC_CHAR_CLASS}][${ARABIC_DIACRITIC_CLASS}]*[${ARABIC_CHAR_CLASS}][${ARABIC_CHAR_CLASS}${ARABIC_DIACRITIC_CLASS}]*)`,
          'g'
        ),
        reason: 'دمج حرف عربي منفصل بالكلمة',
        hasPrefixGroup: true,
        splitSingleLetter: true,
      },
    ];

    const seenPairKeys = new Set<string>();
    for (const probe of probePatterns) {
      const rx = new RegExp(probe.regex.source, probe.regex.flags);
      let m: RegExpExecArray | null;
      while ((m = rx.exec(afterDiacritics)) !== null) {
        const rawGroup = probe.splitSingleLetter
          ? `${m[2] || ''} ${m[3] || ''}`.trim()
          : probe.hasPrefixGroup
          ? (m[2] || '').trim()
          : (m[1] || m[2] || m[3] || m[0] || '').trim();
        if (!rawGroup) continue;
        const fixedLeaf = probe.overrideReplacement
          ? probe.overrideReplacement
          : probe.id === 'tok_thalath_count'
          ? rawGroup.replace(/ثالث$/, 'ثلاث')
          : probe.isContextual
          ? rawGroup.replace(/^([وف]?(?:بال|ولل|لل|كال|ال)?)عالج$/, '$1علاج')
          : reassembleSplitArabicWords(rawGroup);
        if (!fixedLeaf || fixedLeaf === rawGroup) continue;

        const key = `${rawGroup}=>${fixedLeaf}`;
        if (seenPairKeys.has(key)) {
          const existing = diffItems.find(
            (d) => d.category === 'safe_normalization' && d.original === rawGroup && d.replacement === fixedLeaf
          );
          if (existing) existing.count += 1;
          continue;
        }
        seenPairKeys.add(key);
        stats.splitWordsJoined += 1;
        diffItems.push({
          id: `${probe.id}_${seenPairKeys.size}`,
          category: 'safe_normalization',
          kind: probe.isContextual ? 'contextual' : 'token',
          original: rawGroup,
          replacement: fixedLeaf,
          defaultReplacement: fixedLeaf,
          matchText: rawGroup,
          contextSnippet: buildContextSnippet(afterDiacritics, m.index, m[0].length),
          reason: probe.reason,
          approved: true,
          count: 1,
        });
      }
    }

    // Fallback catch-all if other Lam-Alef/reversed swaps changed text without hitting named probes
    for (const [revRx, fixed] of UNAMBIGUOUS_REVERSED_ARABIC_MAP) {
      const matches = afterDiacritics.match(revRx);
      if (matches && matches.length > 0 && !seenPairKeys.has(`${matches[0]}=>${fixed}`)) {
        seenPairKeys.add(`${matches[0]}=>${fixed}`);
        stats.splitWordsJoined += matches.length;
        diffItems.push({
          id: `tok_rev_${seenPairKeys.size}`,
          category: 'safe_normalization',
          kind: 'token',
          original: matches[0],
          replacement: fixed,
          defaultReplacement: fixed,
          matchText: matches[0],
          contextSnippet: `${matches[0]} ← ${fixed}`,
          reason: 'إصلاح كلمة عربية معكوسة بصرياً من PDF',
          approved: true,
          count: matches.length,
        });
      }
    }
    for (const rule of UNAMBIGUOUS_LIGATURE_SWAP_RULES) {
      const matches = afterDiacritics.match(rule.regex);
      if (!matches || matches.length === 0) continue;
      for (const rawHit of matches) {
        const cleanedHit = rawHit.trim();
        const fixedHit = reassembleSplitArabicWords(cleanedHit);
        if (!cleanedHit || fixedHit === cleanedHit) continue;
        const k = `${cleanedHit}=>${fixedHit}`;
        if (seenPairKeys.has(k)) continue;
        seenPairKeys.add(k);
        stats.splitWordsJoined += 1;
        diffItems.push({
          id: `tok_lig_${seenPairKeys.size}`,
          category: 'safe_normalization',
          kind: 'token',
          original: cleanedHit,
          replacement: fixedHit,
          defaultReplacement: fixedHit,
          matchText: cleanedHit,
          contextSnippet: `${cleanedHit} ← ${fixedHit}`,
          reason: 'إصلاح تبديل اللام ألف / الهمزة في PDF',
          approved: true,
          count: 1,
        });
      }
    }
  }

  // 4. Detect structural pass #3: Brackets spacing (e.g. رقم(42)لسنة -> رقم (42) لسنة)
  const afterBrackets = normalizeBracketsPunctuationAndParagraphs(afterSafeTokens, {
    fixBrackets: true,
    fixPunctuation: false,
    splitParagraphs: false,
  });
  if (afterBrackets !== afterSafeTokens) {
    const bracketHits =
      afterSafeTokens.match(
        /(?:[\u0621-\u064A0-9\u0660-\u0669]+[\(\[«][^()\[\]«»\n]*[\)\]»][\u0621-\u064A0-9\u0660-\u0669]*)|(?:[\(\[«]\s+)|(?:\s+[\)\]»])/g
      ) || [];
    stats.bracketsSeparated = Math.max(1, bracketHits.length);
    const sampleRaw = bracketHits[0] || 'رقم(42)لسنة';
    const sampleFixed = normalizeBracketsPunctuationAndParagraphs(sampleRaw, {
      fixBrackets: true,
      fixPunctuation: false,
      splitParagraphs: false,
    });
    diffItems.push({
      id: 'struct_brackets',
      category: 'safe_normalization',
      kind: 'structural',
      ruleId: 'rule_brackets_spacing',
      original: sampleRaw,
      replacement: sampleFixed,
      contextSnippet: 'فصل الأقواس الملتصقة بالكلمات والأرقام وضبط مسافاتها الداخلية',
      reason: 'فصل الأقواس والترقيم الملتصق بالكلمات',
      approved: true,
      count: stats.bracketsSeparated,
    });
  }

  // 5. Detect structural pass #4: Punctuation cleanup (،،، / ....)
  const afterPunct = normalizeBracketsPunctuationAndParagraphs(afterBrackets, {
    fixBrackets: false,
    fixPunctuation: true,
    splitParagraphs: false,
  });
  if (afterPunct !== afterBrackets) {
    const punctHits = afterBrackets.match(/[،,]{2,}|\.{2,}|؛{2,}|؟{2,}|\s+[،؛.!؟:]/g) || [];
    stats.punctuationFixed = Math.max(1, punctHits.length);
    diffItems.push({
      id: 'struct_punctuation',
      category: 'safe_normalization',
      kind: 'structural',
      ruleId: 'rule_punctuation_cleanup',
      original: punctHits.slice(0, 2).join(' ، ') || '،،، / ....',
      replacement: '، / .',
      contextSnippet: 'تنظيف تكرار الفواصل والنقاط والمسافات الزائدة قبل علامات الترقيم',
      reason: 'تنظيف تكرار الفواصل (،،، / ....) وضبط الترقيم',
      approved: true,
      count: stats.punctuationFixed,
    });
  }

  // 6. Detect structural pass #5: Split headings & numbered clauses into independent paragraphs
  const baseNormalizedText = normalizeBracketsPunctuationAndParagraphs(afterPunct, {
    fixBrackets: false,
    fixPunctuation: false,
    splitParagraphs: true,
  });
  const baseLineCount = afterPunct.split('\n').filter((l) => l.trim()).length;
  const splitLineCount = baseNormalizedText.split('\n').filter((l) => l.trim()).length;
  if (splitLineCount > baseLineCount) {
    stats.paragraphsSplit = splitLineCount - baseLineCount;
    diffItems.push({
      id: 'struct_paragraphs',
      category: 'safe_normalization',
      kind: 'structural',
      ruleId: 'rule_paragraph_splitting',
      original: 'عناوين وبنود متداخلة في سطر واحد',
      replacement: `${splitLineCount} فقرات مستقلة`,
      contextSnippet: 'فصل (أولاً، ثانياً، ثالثاً، رابعاً، خامساً، 1 -، 2 -، ١.، ٢.) إلى فقرات RTL مستقلة',
      reason: `تقسيم (${stats.paragraphsSplit}) عنوان/بند مدمج إلى فقرات مستقلة`,
      approved: true,
      count: stats.paragraphsSplit,
    });
  }

  // 7. Detect Proper Names, Titles & Ambiguous Words for Diff Review (NEVER auto-applied; approved=false)
  const seenNameKeys = new Set<string>();
  for (const pat of SENSITIVE_NAME_AND_TITLE_PATTERNS) {
    const rx = new RegExp(pat.regex.source, pat.regex.flags);
    let m: RegExpExecArray | null;
    while ((m = rx.exec(baseNormalizedText)) !== null) {
      const orig = pat.getOriginal(m);
      const repl = pat.getReplacement(m);
      if (!orig || !repl || orig === repl) continue;

      const matchStart = m.index + m[0].lastIndexOf(orig);
      const key = `${orig}=>${repl}`;
      if (seenNameKeys.has(key)) {
        const existing = diffItems.find(
          (d) => d.category === 'name_title' && d.original === orig && d.replacement === repl
        );
        if (existing) existing.count += 1;
        continue;
      }
      seenNameKeys.add(key);
      stats.nameCandidatesFound += 1;

      diffItems.push({
        id: `${pat.id}_${seenNameKeys.size}`,
        category: 'name_title',
        kind: 'token',
        original: orig,
        replacement: repl,
        matchText: orig,
        contextSnippet: buildContextSnippet(baseNormalizedText, matchStart, orig.length),
        reason: pat.reason,
        approved: false, // CRITICAL: Never force-replace names/titles silently!
        count: 1,
      });
    }
  }

  // Also preserve mention if الجـالل originally had Tatweel before Tatweel stripping
  const rawJalalHit = originalText.match(/الج\u0640+الل/)?.[0];
  if (rawJalalHit) {
    const existingJalal = diffItems.find(
      (d) => d.category === 'name_title' && (d.matchText === 'الجالل' || d.matchText === 'الجـالل')
    );
    if (existingJalal) {
      existingJalal.original = rawJalalHit;
      existingJalal.matchText = rawJalalHit;
    } else if (!seenNameKeys.has(`${rawJalalHit}=>الجلال`) && !seenNameKeys.has('الجالل=>الجلال')) {
      const idx = baseNormalizedText.indexOf('الجالل');
      if (idx >= 0) {
        seenNameKeys.add(`${rawJalalHit}=>الجلال`);
        stats.nameCandidatesFound += 1;
        diffItems.push({
          id: 'name_jalal_tatweel',
          category: 'name_title',
          kind: 'token',
          original: rawJalalHit,
          replacement: 'الجلال',
          matchText: rawJalalHit,
          contextSnippet: buildContextSnippet(baseNormalizedText, idx, 6),
          reason: 'اسم علم / لقب (الجـالل ↔ الجلال) — للمراجعة قبل الاعتماد النهائي',
          approved: false,
          count: 1,
        });
      }
    }
  }

  // Put sensitive name_title candidates FIRST in the Diff Review UI so user always sees them upfront
  const orderedDiffItems = [
    ...diffItems.filter((d) => d.category === 'name_title'),
    ...diffItems.filter((d) => d.category === 'safe_normalization'),
  ];

  const finalHtml = formatNormalizedPdfTextToHtml(baseNormalizedText);
  const hasSensitiveNames = orderedDiffItems.some((d) => d.category === 'name_title');
  const hasPdfArtifacts =
    orderedDiffItems.length > 0 ||
    baseNormalizedText !== originalText.trim() ||
    looksLikeCorruptedArabicPdfText(originalText);

  return {
    originalText,
    baseNormalizedText,
    finalText: baseNormalizedText,
    finalHtml,
    diffItems: orderedDiffItems,
    hasPdfArtifacts,
    hasSensitiveNames,
    stats,
  };
}

/**
 * Computes the final normalized text & HTML from the user's current selections in Diff Review (`قائمة مراجعة الفروقات`).
 * Structural items toggle their corresponding pass; token/name items toggle individual replacements;
 * custom user edits to `item.replacement` are applied faithfully.
 */
export function buildFinalNormalizedPdfTextAndHtml(
  analysis: PdfNormalizationAnalysis,
  items: PdfNormalizationDiffItem[]
): { text: string; html: string } {
  const structuralState = new Map<PdfStructuralRuleId, boolean>();
  const approvedSafeTokens = new Set<string>();
  const approvedContextualMedical = items.some(
    (d) => d.category === 'safe_normalization' && d.kind === 'contextual' && d.approved
  );

  for (const item of items) {
    if (item.ruleId) {
      structuralState.set(item.ruleId, item.approved);
    } else if (item.category === 'safe_normalization' && item.approved && item.matchText) {
      approvedSafeTokens.add(item.matchText);
    }
  }

  const hasTokenFilter = items.some((d) => d.category === 'safe_normalization' && d.kind === 'token');

  // Re-run safe passes respecting structural & safe-token checkboxes
  let text = stripKashidaBidiAndStrayDiacritics(analysis.originalText, {
    stripKashidaAndBidi: structuralState.get('rule_kashida_bidi') !== false,
    stripStrayDiacritics: structuralState.get('rule_stray_diacritics') !== false,
  });

  text = reassembleSplitArabicWords(text, {
    allowTokenOverrides: hasTokenFilter ? approvedSafeTokens : null,
    applyContextualMedical: items.some((d) => d.category === 'safe_normalization' && d.kind === 'contextual')
      ? approvedContextualMedical
      : true,
  });

  // Apply any user-edited custom replacement on approved safe token items (if user tweaked text)
  for (const item of items) {
    if (item.category === 'safe_normalization' && item.kind === 'token' && item.approved && item.matchText) {
      const baseline = item.defaultReplacement || reassembleSplitArabicWords(item.matchText);
      if (baseline && item.replacement && baseline !== item.replacement) {
        text = text.replace(new RegExp(escapeRegExp(baseline), 'g'), item.replacement);
      }
    }
  }

  text = normalizeBracketsPunctuationAndParagraphs(text, {
    fixBrackets: structuralState.get('rule_brackets_spacing') !== false,
    fixPunctuation: structuralState.get('rule_punctuation_cleanup') !== false,
    splitParagraphs: structuralState.get('rule_paragraph_splitting') !== false,
  });

  // Apply ONLY explicitly approved proper name / title replacements from Diff Review
  for (const item of items) {
    if (item.category !== 'name_title' || !item.approved || !item.matchText || !item.replacement) continue;
    const strippedMatch = item.matchText.replace(/\u0640+/g, '');
    const patternBody = !/\s/.test(strippedMatch) && strippedMatch.length > 0
      ? Array.from(strippedMatch).map((ch) => escapeRegExp(ch)).join('\\u0640*')
      : escapeRegExp(item.matchText);
    const rx = new RegExp(`(^|[\\s/(\\[«"']|(?<=^|[\\s/(\\[«"'])و)${patternBody}(?=$|[\\s،؛.!؟:\\)\\]»"'])`, 'g');
    text = text.replace(rx, `$1${item.replacement}`);
  }

  return {
    text,
    html: formatNormalizedPdfTextToHtml(text),
  };
}
