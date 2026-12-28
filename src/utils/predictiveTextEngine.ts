/**
 * Predictive Text Engine for ArabVirtualKeyboard
 * Provides fast, offline, zero-latency contextual word completion,
 * next-word bigram prediction, document-aware suggestions, and Excel formula auto-complete.
 */
import {
  ARABIC_FREQUENT_WORDS,
  ARABIC_COMMON_PARAGRAPHS,
  ARABIC_BIGRAM_PREDICTIONS,
  normalizeArabic,
} from './arabicDictionary';

export interface TextSuggestion {
  text: string;
  category?: string;
  source?: 'dictionary' | 'context' | 'formula' | 'phrase' | 'history' | 'document';
  confidence?: number;
  displayText?: string;
  /** Whether selecting this replaces the active partial word prefix or inserts at caret */
  actionType?: 'replace-prefix' | 'insert-next';
}

export interface TypingContextInfo {
  prefix: string;
  prevWord: string;
  isAfterSpace: boolean;
  isAtStart: boolean;
  detectedLang: 'ar' | 'en';
  isNumericPrefix?: boolean;
}

export interface DocumentContextCache {
  words: string[];
  bigrams: Map<string, string[]>;
}

const LEARNED_WORDS_STORAGE_KEY = 'arab_office_keyboard_learned_words_v1';
const MAX_LEARNED_WORDS = 240;

export interface LearnedWordEntry {
  word: string;
  count: number;
  lastUsed: number;
}

let learnedWordsMemoryCache: Record<string, { count: number; lastUsed: number }> | null = null;
let learnedWordsFlushTimer: number | null = null;
let learnedWordsDirty = false;

// Common Excel Formulas for Spreadsheet mode
const EXCEL_FORMULAS = [
  { text: '=SUM(', label: '=SUM(مجموع)', category: 'math' },
  { text: '=AVERAGE(', label: '=AVERAGE(متوسط)', category: 'math' },
  { text: '=COUNT(', label: '=COUNT(عد)', category: 'math' },
  { text: '=COUNTA(', label: '=COUNTA(عد غير الفارغة)', category: 'math' },
  { text: '=IF(', label: '=IF(شرط)', category: 'logic' },
  { text: '=SUMIF(', label: '=SUMIF(جمع شرطي)', category: 'math' },
  { text: '=COUNTIF(', label: '=COUNTIF(عد شرطي)', category: 'logic' },
  { text: '=MAX(', label: '=MAX(أكبر قيمة)', category: 'math' },
  { text: '=MIN(', label: '=MIN(أصغر قيمة)', category: 'math' },
  { text: '=VLOOKUP(', label: '=VLOOKUP(بحث)', category: 'lookup' },
  { text: '=CONCATENATE(', label: '=CONCATENATE(دمج)', category: 'text' },
  { text: '=ROUND(', label: '=ROUND(تقريب)', category: 'math' },
  { text: '=TODAY()', label: '=TODAY(تاريخ اليوم)', category: 'date' },
  { text: '=NOW()', label: '=NOW(الوقت الآن)', category: 'date' },
];

const EXCEL_ARABIC_TERMS = [
  'المجموع',
  'الإجمالي',
  'المعدل',
  'المتوسط',
  'النسبة المئوية',
  'الرصيد الافتتاحي',
  'الرصيد الختامي',
  'البيان',
  'التاريخ',
  'مدين',
  'دائن',
  'الملاحظات',
  'الكمية',
  'السعر الإفرادي',
  'القيمة الإجمالية',
  'الضريبة المضافة',
  'صافي الربح',
  'المصروفات',
  'الإيرادات',
];

// High-frequency everyday & correspondence Arabic words (complements ARABIC_FREQUENT_WORDS)
const EXTENDED_ARABIC_WORDS: Array<{ word: string; freq: number; category: string }> = [
  { word: 'الأخ', freq: 98, category: 'honorific' },
  { word: 'الأخت', freq: 94, category: 'honorific' },
  { word: 'الإخوة', freq: 96, category: 'honorific' },
  { word: 'الأخوات', freq: 90, category: 'honorific' },
  { word: 'الأخيرة', freq: 92, category: 'general' },
  { word: 'الأخير', freq: 91, category: 'general' },
  { word: 'الأخرى', freq: 93, category: 'general' },
  { word: 'الآخر', freq: 90, category: 'general' },
  { word: 'الاختصاص', freq: 89, category: 'legal' },
  { word: 'الاختبار', freq: 88, category: 'academic' },
  { word: 'الاختيار', freq: 88, category: 'general' },
  { word: 'الاختلاف', freq: 86, category: 'general' },
  { word: 'الأخبار', freq: 87, category: 'general' },
  { word: 'الأخلاق', freq: 85, category: 'general' },
  { word: 'الأستاذ', freq: 96, category: 'honorific' },
  { word: 'الأستاذة', freq: 93, category: 'honorific' },
  { word: 'الإدارة', freq: 95, category: 'administrative' },
  { word: 'الإدارية', freq: 92, category: 'administrative' },
  { word: 'الإجازة', freq: 90, category: 'administrative' },
  { word: 'الإجراء', freq: 91, category: 'administrative' },
  { word: 'الإجمالي', freq: 92, category: 'finance' },
  { word: 'الإحاطة', freq: 89, category: 'administrative' },
  { word: 'الإرسال', freq: 88, category: 'administrative' },
  { word: 'الاستلام', freq: 90, category: 'administrative' },
  { word: 'الاستفسار', freq: 89, category: 'administrative' },
  { word: 'الاستمارة', freq: 86, category: 'administrative' },
  { word: 'الاسم', freq: 94, category: 'general' },
  { word: 'الإشارة', freq: 91, category: 'administrative' },
  { word: 'الإصدار', freq: 88, category: 'administrative' },
  { word: 'الإضافة', freq: 90, category: 'general' },
  { word: 'الإعلان', freq: 89, category: 'administrative' },
  { word: 'الاقتراح', freq: 88, category: 'administrative' },
  { word: 'الالتزام', freq: 90, category: 'legal' },
  { word: 'الانتهاء', freq: 88, category: 'general' },
  { word: 'الأنظمة', freq: 91, category: 'legal' },
  { word: 'الأهداف', freq: 89, category: 'administrative' },
  { word: 'الأوراق', freq: 90, category: 'administrative' },
  { word: 'الأولى', freq: 93, category: 'general' },
  { word: 'الأولوية', freq: 88, category: 'administrative' },
  { word: 'الإيرادات', freq: 89, category: 'finance' },
  { word: 'الأهمية', freq: 91, category: 'general' },
  { word: 'الأسلوب', freq: 87, category: 'general' },
  { word: 'الأمانة', freq: 88, category: 'administrative' },
  { word: 'بسم', freq: 99, category: 'honorific' },
  { word: 'الله', freq: 99, category: 'honorific' },
  { word: 'الرحمن', freq: 98, category: 'honorific' },
  { word: 'الرحيم', freq: 98, category: 'honorific' },
  { word: 'الحمد', freq: 95, category: 'honorific' },
  { word: 'الشكر', freq: 94, category: 'honorific' },
  { word: 'التقدير', freq: 95, category: 'honorific' },
  { word: 'الاحترام', freq: 95, category: 'honorific' },
  { word: 'الكريم', freq: 95, category: 'honorific' },
  { word: 'الفاضل', freq: 94, category: 'honorific' },
  { word: 'المحترم', freq: 96, category: 'honorific' },
  { word: 'المحترمة', freq: 92, category: 'honorific' },
  { word: 'الموقر', freq: 93, category: 'honorific' },
  { word: 'السادة', freq: 94, category: 'honorific' },
  { word: 'السيد', freq: 95, category: 'honorific' },
  { word: 'السيدة', freq: 91, category: 'honorific' },
  { word: 'تحية', freq: 95, category: 'honorific' },
  { word: 'طيبة', freq: 94, category: 'honorific' },
  { word: 'وبعد', freq: 95, category: 'administrative' },
  { word: 'الموافق', freq: 93, category: 'administrative' },
  { word: 'تحريراً', freq: 87, category: 'administrative' },
  { word: 'بشأن', freq: 94, category: 'administrative' },
  { word: 'علماً', freq: 92, category: 'administrative' },
  { word: 'نأمل', freq: 91, category: 'administrative' },
  { word: 'يرجى', freq: 94, category: 'administrative' },
  { word: 'نود', freq: 92, category: 'administrative' },
  { word: 'نحيطكم', freq: 90, category: 'administrative' },
  { word: 'وتفضلوا', freq: 93, category: 'honorific' },
  { word: 'شاكرين', freq: 92, category: 'honorific' },
  { word: 'برجاء', freq: 89, category: 'administrative' },
  { word: 'المذكور', freq: 90, category: 'legal' },
  { word: 'أعلاه', freq: 91, category: 'administrative' },
  { word: 'أدناه', freq: 89, category: 'administrative' },
  { word: 'مرفق', freq: 92, category: 'administrative' },
  { word: 'التوقيع', freq: 93, category: 'administrative' },
  { word: 'الختم', freq: 89, category: 'administrative' },
];

// Common Arabic next-word collocations & single-word bigrams
const ARABIC_COLLOCATIONS: Record<string, string[]> = {
  'السلام': ['عليكم', 'عليكم ورحمة الله وبركاته'],
  'تحية': ['طيبة', 'طيبة وبعد،', 'عاطرة'],
  'بناء': ['على', 'على ما تقدم', 'على توجيهاتكم'],
  'بناءً': ['على', 'على ما تقدم', 'على توجيهاتكم'],
  'يرجى': ['التكرم', 'الموافقة', 'الاطلاع', 'التوجيه بما يلزم'],
  'وتفضلوا': ['بقبول', 'بقبول فائق الاحترام والتقدير'],
  'شاكرين': ['لكم', 'ومقدرين حسن تعاونكم'],
  'إشارة': ['إلى', 'إلى الموضوع أعلاه'],
  'نود': ['إفادتكم', 'إحاطتكم علماً بأن'],
  'الموضوع': ['طلب', 'تقرير', 'إشعار', 'اعتماد'],
  'الموضوع:': ['طلب موافقة رسمية', 'تقرير دوري', 'إشعار إداري'],
  'وفقا': ['للأنظمة', 'للشروط', 'لما ورد'],
  'وفقاً': ['للأنظمة', 'للشروط', 'لما ورد'],
  'السيد': ['المدير العام', 'الفاضل', 'المحترم'],
  'الأخ': ['الكريم', 'الفاضل', 'العزيز', 'المحترم'],
  'الأخت': ['الكريمة', 'الفاضلة', 'العزيزة', 'المحترمة'],
  'الإخوة': ['الأفاضل', 'الكرام', 'الأعزاء', 'الزملاء'],
  'الأستاذ': ['الفاضل', 'الكريم', 'الدكتور', 'المحترم'],
  'المحترم': ['تحية طيبة وبعد،', 'حفظه الله ورعاه'],
  'في': ['هذا', 'الموضوع', 'الوقت', 'حال', 'سبيل'],
  'من': ['خلال', 'أجل', 'قبل', 'جهة', 'أهم'],
  'على': ['سبيل', 'أن', 'النحو', 'أساس', 'الرغم'],
  'إلى': ['السيد', 'الأخ', 'الإخوة', 'سعادة', 'جانب'],
  'مع': ['خالص', 'أطيب', 'فائق', 'وافر', 'جزيل'],
  'خالص': ['التحية', 'الشكر', 'التقدير', 'الود'],
  'أطيب': ['التحيات', 'الأمنيات', 'التمنيات'],
  'لا': ['يزال', 'يوجد', 'مانع', 'سيما', 'بد', 'يجوز', 'تزال'],
};

const ARABIC_STARTERS: Array<{ text: string; category: string }> = [
  { text: 'بسم الله الرحمن الرحيم', category: 'opening' },
  { text: 'السلام عليكم ورحمة الله وبركاته', category: 'opening' },
  { text: 'تحية طيبة وبعد،', category: 'opening' },
  { text: 'الأخ', category: 'honorific' },
  { text: 'السيد', category: 'honorific' },
  { text: 'الموضوع:', category: 'administrative' },
  { text: 'بناءً على', category: 'administrative' },
  { text: 'يرجى التكرم', category: 'administrative' },
];

// Common English words and phrases
const ENGLISH_FREQUENT_WORDS = [
  'the', 'and', 'for', 'that', 'this', 'with', 'from', 'have', 'are', 'not', 'will', 'your', 'our',
  'document', 'report', 'office', 'service', 'client', 'project', 'company', 'department', 'manager',
  'meeting', 'summary', 'please', 'regards', 'sincerely', 'approval', 'review', 'attached', 'confirm',
  'total', 'average', 'balance', 'account', 'invoice', 'payment', 'date', 'amount', 'schedule',
  'request', 'letter', 'agreement', 'contract', 'subject', 'reference', 'thank', 'thanks', 'dear',
  'hello', 'welcome', 'information', 'details', 'update', 'important', 'required', 'following',
];

const ENGLISH_BIGRAMS: Record<string, string[]> = {
  dear: ['Sir/Madam,', 'Mr.', 'Team,', 'Colleagues,'],
  please: ['find attached', 'note that', 'confirm', 'let us know'],
  thank: ['you', 'you for your cooperation.'],
  best: ['regards,', 'wishes,'],
  sincerely: ['yours,'],
  in: ['reference to', 'accordance with', 'order to', 'addition'],
  as: ['per our discussion', 'soon as possible', 'follows:'],
  for: ['your review', 'more information', 'example,'],
};

const ENGLISH_PHRASES = [
  'Dear Sir/Madam,',
  'Please find attached',
  'Thank you for your cooperation.',
  'Best regards,',
  'Sincerely yours,',
  'In reference to your inquiry',
  'As per our discussion',
];

const ENGLISH_STARTERS = ['Dear Sir/Madam,', 'Please', 'Subject:', 'In reference to', 'Thank you', 'Best regards,'];

const ARABIC_CHAR_REGEX = /[\u0600-\u0620\u0621-\u065F\u066E-\u06D5\u0750-\u077F\u08A0-\u08FF]/;
const LATIN_CHAR_REGEX = /[a-zA-Z]/;
const PURE_NUMBER_OR_AMOUNT_REGEX = /^[0-9\u0660-\u0669\u06F0-\u06F9]+(?:[.,،٬٫:/\-][0-9\u0660-\u0669\u06F0-\u06F9]+)*%?$/;

/**
 * Extract active prefix & preceding word directly before the caret
 */
export function extractTypingContext(
  rawTextBeforeCaret: string,
  preferredLang: 'ar' | 'en' = 'ar'
): TypingContextInfo {
  const text = rawTextBeforeCaret || '';
  const isAtStart = text.trim().length === 0;
  const isAfterSpace = text.length > 0 && /[\s\u00A0]$/.test(text);

  let prefix = '';
  let beforePrefix = text;
  let isNumericPrefix = false;

  if (!isAfterSpace && text.length > 0) {
    // Preserve multi-segment numbers/amounts/dates (e.g., 3,360,000 / 45.5 / ١٥٠٬٠٠٠ / 2026/1/4) as a single numeric token
    const numericAmountMatch = text.match(
      /(?:^|[\s\u00A0()\[\]{}«»"'=+*/])([0-9\u0660-\u0669\u06F0-\u06F9]+(?:[.,،٬٫:/\-][0-9\u0660-\u0669\u06F0-\u06F9]+)*%?)$/
    );
    if (numericAmountMatch) {
      prefix = numericAmountMatch[1];
      beforePrefix = text.slice(0, text.length - prefix.length);
      isNumericPrefix = true;
    } else {
      const prefixMatch = text.match(/([=\u0600-\u06FF\u0750-\u077F\u08A0-\u08FFa-zA-Z0-9_\u064B-\u065F\u0670\u0640]+)$/);
      if (prefixMatch) {
        prefix = prefixMatch[1];
        beforePrefix = text.slice(0, text.length - prefix.length);
        isNumericPrefix = !prefix.startsWith('=') && PURE_NUMBER_OR_AMOUNT_REGEX.test(prefix);
      }
    }
  }

  let prevWord = '';
  const trimmedBefore = beforePrefix.trimEnd();
  if (trimmedBefore.length > 0) {
    const prevMatch = trimmedBefore.match(/([^\s\u00A0،؛.!?؟()"'«»]+)[،؛.!?؟:]*$/);
    if (prevMatch) {
      prevWord = prevMatch[1].replace(/^[«"'(\[]+|[»"')\]،؛.!?؟]+$/g, '');
    }
  }

  let detectedLang: 'ar' | 'en' = preferredLang;
  if (ARABIC_CHAR_REGEX.test(prefix)) {
    detectedLang = 'ar';
  } else if (prefix.startsWith('=') || LATIN_CHAR_REGEX.test(prefix)) {
    detectedLang = 'en';
  } else if (ARABIC_CHAR_REGEX.test(prevWord)) {
    detectedLang = 'ar';
  } else if (LATIN_CHAR_REGEX.test(prevWord)) {
    detectedLang = 'en';
  }

  return {
    prefix,
    prevWord,
    isAfterSpace,
    isAtStart,
    detectedLang,
    isNumericPrefix,
  };
}

/**
 * Persist accepted & typed words locally with frequency + recency ranking
 */
function scoreLearnedEntry(entry: { count: number; lastUsed: number }, now: number): number {
  const ageHours = Math.max(0, (now - (entry.lastUsed || 0)) / 3600000);
  const recencyBoost = 24 / (1 + ageHours / 18);
  return entry.count * 6 + recencyBoost;
}

function loadLearnedWordsCache(): Record<string, { count: number; lastUsed: number }> {
  if (learnedWordsMemoryCache !== null) return learnedWordsMemoryCache;
  const fresh: Record<string, { count: number; lastUsed: number }> = {};
  if (typeof window === 'undefined' || !window.localStorage) {
    learnedWordsMemoryCache = fresh;
    return fresh;
  }
  try {
    const raw = window.localStorage.getItem(LEARNED_WORDS_STORAGE_KEY);
    if (!raw) {
      learnedWordsMemoryCache = fresh;
      return fresh;
    }
    const parsed = JSON.parse(raw);
    if (parsed && typeof parsed === 'object') {
      const now = Date.now();
      for (const [key, val] of Object.entries(parsed)) {
        if (!key || key.length < 2) continue;
        if (typeof val === 'number' && Number.isFinite(val)) {
          fresh[key] = { count: Math.max(1, val), lastUsed: now - 86400000 };
        } else if (val && typeof val === 'object') {
          const obj = val as { count?: number; lastUsed?: number };
          const count = typeof obj.count === 'number' && Number.isFinite(obj.count) ? Math.max(1, obj.count) : 1;
          const lastUsed = typeof obj.lastUsed === 'number' && Number.isFinite(obj.lastUsed) ? obj.lastUsed : now;
          fresh[key] = { count, lastUsed };
        }
      }
    }
  } catch {
    // ignore corrupted storage
  }
  learnedWordsMemoryCache = fresh;
  return fresh;
}

function trimLearnedWordsCache(map: Record<string, { count: number; lastUsed: number }>): void {
  const entries = Object.entries(map);
  if (entries.length <= MAX_LEARNED_WORDS) return;
  const now = Date.now();
  entries.sort((a, b) => scoreLearnedEntry(b[1], now) - scoreLearnedEntry(a[1], now));
  const next: Record<string, { count: number; lastUsed: number }> = {};
  for (const [k, v] of entries.slice(0, MAX_LEARNED_WORDS)) {
    next[k] = v;
  }
  learnedWordsMemoryCache = next;
}

export function flushLearnedWords(): void {
  if (learnedWordsFlushTimer !== null) {
    window.clearTimeout(learnedWordsFlushTimer);
    learnedWordsFlushTimer = null;
  }
  if (!learnedWordsDirty || !learnedWordsMemoryCache) return;
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    trimLearnedWordsCache(learnedWordsMemoryCache);
    window.localStorage.setItem(LEARNED_WORDS_STORAGE_KEY, JSON.stringify(learnedWordsMemoryCache));
    learnedWordsDirty = false;
  } catch {
    // ignore storage quota errors
  }
}

export function getLearnedWordsList(): LearnedWordEntry[] {
  const map = loadLearnedWordsCache();
  const now = Date.now();
  return Object.entries(map)
    .map(([word, meta]) => ({ word, count: meta.count, lastUsed: meta.lastUsed }))
    .sort((a, b) => scoreLearnedEntry(b, now) - scoreLearnedEntry(a, now));
}

export function removeLearnedWord(word: string): LearnedWordEntry[] {
  const map = loadLearnedWordsCache();
  if (word in map) {
    delete map[word];
    learnedWordsDirty = true;
    flushLearnedWords();
  }
  return getLearnedWordsList();
}

export function clearAllLearnedWords(): void {
  learnedWordsMemoryCache = {};
  learnedWordsDirty = false;
  if (learnedWordsFlushTimer !== null) {
    window.clearTimeout(learnedWordsFlushTimer);
    learnedWordsFlushTimer = null;
  }
  if (typeof window !== 'undefined' && window.localStorage) {
    try {
      window.localStorage.removeItem(LEARNED_WORDS_STORAGE_KEY);
    } catch {}
  }
}

function getLearnedWordsMap(): Record<string, { count: number; lastUsed: number }> {
  return loadLearnedWordsCache();
}

function isLearnableToken(raw: string): boolean {
  const clean = (raw || '').trim();
  if (clean.length < 2 || clean.length > 42 || clean.startsWith('=')) return false;
  if (PURE_NUMBER_OR_AMOUNT_REGEX.test(clean)) return false;
  return ARABIC_CHAR_REGEX.test(clean) || LATIN_CHAR_REGEX.test(clean);
}

export function queueLearnedWord(rawText: string, flushDelayMs = 900): void {
  const clean = (rawText || '')
    .trim()
    .replace(/^[«"'(\[{،؛.!?؟:]+|[»"')\]}،؛.!?؟:]+$/g, '');
  if (!isLearnableToken(clean)) return;
  const map = loadLearnedWordsCache();
  const now = Date.now();
  const prev = map[clean];
  map[clean] = { count: (prev?.count || 0) + 1, lastUsed: now };

  const parts = clean.split(/\s+/).filter((p) => isLearnableToken(p));
  if (parts.length > 1 && parts.length <= 5) {
    for (const part of parts) {
      const pPrev = map[part];
      map[part] = { count: (pPrev?.count || 0) + 1, lastUsed: now };
    }
  }
  learnedWordsDirty = true;
  if (typeof window === 'undefined') return;
  if (learnedWordsFlushTimer !== null) return;
  learnedWordsFlushTimer = window.setTimeout(() => {
    flushLearnedWords();
  }, flushDelayMs);
}

export function recordLearnedWord(rawText: string): void {
  queueLearnedWord(rawText, 0);
  flushLearnedWords();
}

/**
 * Extract unique meaningful words and adjacent word pairs from the active document
 */
export function extractDocumentContext(docText: string): DocumentContextCache {
  const words: string[] = [];
  const bigrams = new Map<string, string[]>();
  if (!docText) return { words, bigrams };

  const tokens = docText.match(/[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FFa-zA-Z0-9\u064B-\u065F\u0670]{2,}/g);
  if (!tokens) return { words, bigrams };

  const freqMap = new Map<string, number>();
  const bigramSetMap = new Map<string, Set<string>>();

  for (let i = 0; i < tokens.length && i < 2500; i++) {
    const tok = tokens[i];
    freqMap.set(tok, (freqMap.get(tok) || 0) + 1);
    if (i > 0) {
      const prevNorm = ARABIC_CHAR_REGEX.test(tokens[i - 1])
        ? normalizeArabic(tokens[i - 1])
        : tokens[i - 1].toLowerCase();
      if (!bigramSetMap.has(prevNorm)) {
        bigramSetMap.set(prevNorm, new Set());
      }
      const nextSet = bigramSetMap.get(prevNorm)!;
      if (nextSet.size < 6 && tokens[i] !== tokens[i - 1]) {
        nextSet.add(tokens[i]);
      }
    }
  }

  const sortedWords = Array.from(freqMap.entries())
    .sort((a, b) => b[1] - a[1])
    .slice(0, 220)
    .map(([w]) => w);

  bigramSetMap.forEach((set, key) => {
    bigrams.set(key, Array.from(set));
  });

  return { words: sortedWords, bigrams };
}

/**
 * Unified contextual prediction API for the virtual keyboard prediction bar
 */
export function getContextualKeyboardSuggestions(params: {
  textBeforeCaret: string;
  activeParagraphText?: string;
  preferredLang?: 'ar' | 'en';
  mode?: 'word' | 'excel';
  docContext?: DocumentContextCache;
  limit?: number;
}): TextSuggestion[] {
  const {
    textBeforeCaret,
    activeParagraphText,
    preferredLang = 'ar',
    mode = 'word',
    docContext,
    limit = 8,
  } = params;

  const ctx = extractTypingContext(textBeforeCaret, preferredLang);
  const { prefix, prevWord, isAfterSpace, isAtStart, detectedLang, isNumericPrefix } = ctx;
  const paragraphCtx = activeParagraphText ? extractDocumentContext(activeParagraphText.slice(0, 1800)) : null;

  const results: TextSuggestion[] = [];
  const addedNorm = new Set<string>();

  const pushSuggestion = (item: TextSuggestion) => {
    if (results.length >= limit) return;
    const key = ARABIC_CHAR_REGEX.test(item.text)
      ? normalizeArabic(item.text)
      : item.text.trim().toLowerCase();
    if (!key || addedNorm.has(key)) return;
    addedNorm.add(key);
    results.push(item);
  };

  // -------------------------------------------------------------------------
  // Case 0: Numeric / amount prefix -> NEVER overwrite numbers/amounts; offer safe insert-next units only
  // -------------------------------------------------------------------------
  if (prefix.length > 0 && isNumericPrefix) {
    if (detectedLang === 'ar') {
      for (const unit of ['ريال', 'دولار', 'ألف', 'مليون', '٪', 'ريال يمني', 'ساعة', 'م']) {
        pushSuggestion({
          text: unit,
          category: 'finance',
          source: 'context',
          confidence: 0.92,
          actionType: 'insert-next',
        });
      }
    } else {
      for (const unit of ['USD', 'SAR', '%', 'items', 'days']) {
        pushSuggestion({
          text: unit,
          category: 'finance',
          source: 'context',
          confidence: 0.92,
          actionType: 'insert-next',
        });
      }
    }
    return results;
  }

  // -------------------------------------------------------------------------
  // Case 1: Active word/formula prefix being typed right before the caret
  // -------------------------------------------------------------------------
  if (prefix.length > 0) {
    // 1A. Excel formulas when starting with '=' or English formula names
    if (mode === 'excel' && (prefix.startsWith('=') || LATIN_CHAR_REGEX.test(prefix))) {
      const upper = prefix.toUpperCase();
      for (const f of EXCEL_FORMULAS) {
        const nameOnly = f.text.replace('=', '').replace('(', '');
        if (f.text.toUpperCase().startsWith(upper) || (!prefix.startsWith('=') && nameOnly.startsWith(upper))) {
          pushSuggestion({
            text: f.text,
            displayText: f.label,
            category: f.category,
            source: 'formula',
            confidence: 0.99,
            actionType: 'replace-prefix',
          });
        }
      }
    }

    const isArabicPrefix = ARABIC_CHAR_REGEX.test(prefix) || detectedLang === 'ar';
    const learnedMap = getLearnedWordsMap();
    const scoreNow = Date.now();
    const learnedEntries = Object.entries(learnedMap).sort(
      (a, b) => scoreLearnedEntry(b[1], scoreNow) - scoreLearnedEntry(a[1], scoreNow)
    );

    if (isArabicPrefix && !prefix.startsWith('=')) {
      const normPrefix = normalizeArabic(prefix);
      const rawStrippedPrefix = prefix.replace(/[\u064B-\u065F\u0670\u0640]/g, '');

      // When user just typed exact 'لا' / 'لأ' / 'لإ' / 'لآ', prioritize next-word collocations that keep 'لا' intact
      if (/^ل[اأإآ]$/.test(rawStrippedPrefix)) {
        for (const nextOpt of ARABIC_COLLOCATIONS['لا'] || []) {
          pushSuggestion({
            text: nextOpt,
            category: 'phrase',
            source: 'context',
            confidence: 0.96,
            actionType: 'insert-next',
          });
        }
      }

      // 1B. Learned user vocabulary matching Arabic prefix (ranked by frequency + recency)
      for (const [word, meta] of learnedEntries) {
        if (!ARABIC_CHAR_REGEX.test(word)) continue;
        const normWord = normalizeArabic(word);
        if (normWord.startsWith(normPrefix) && normWord !== normPrefix) {
          pushSuggestion({
            text: word,
            source: 'history',
            confidence: 0.985 + Math.min(0.014, meta.count * 0.002),
            actionType: 'replace-prefix',
          });
        }
      }

      // 1C. Active paragraph words matching Arabic prefix (high contextual relevance)
      if (paragraphCtx?.words.length) {
        for (const pWord of paragraphCtx.words) {
          if (!ARABIC_CHAR_REGEX.test(pWord)) continue;
          const normP = normalizeArabic(pWord);
          if (normP.startsWith(normPrefix) && normP !== normPrefix) {
            pushSuggestion({
              text: pWord,
              source: 'context',
              confidence: 0.98,
              actionType: 'replace-prefix',
            });
          }
        }
      }

      // 1D. Document words matching Arabic prefix
      if (docContext?.words.length) {
        for (const docWord of docContext.words) {
          if (!ARABIC_CHAR_REGEX.test(docWord)) continue;
          const normDoc = normalizeArabic(docWord);
          if (normDoc.startsWith(normPrefix) && normDoc !== normPrefix) {
            pushSuggestion({
              text: docWord,
              source: 'document',
              confidence: 0.96,
              actionType: 'replace-prefix',
            });
          }
        }
      }

      // 1D. Excel Arabic terms in spreadsheet mode
      if (mode === 'excel') {
        for (const term of EXCEL_ARABIC_TERMS) {
          const normTerm = normalizeArabic(term);
          if (normTerm.startsWith(normPrefix) && normTerm !== normPrefix) {
            pushSuggestion({
              text: term,
              category: 'finance',
              source: 'context',
              confidence: 0.95,
              actionType: 'replace-prefix',
            });
          }
        }
      }

      // 1E. Combined Extended + Dictionary Arabic prefix matching (scored)
      const candidates: Array<{ word: string; category: string; score: number }> = [];
      const seenCandidate = new Set<string>();

      const evaluateCandidate = (word: string, freq: number, category: string) => {
        const normWord = normalizeArabic(word);
        if (normWord === normPrefix || seenCandidate.has(normWord)) return;
        const rawStrippedWord = word.replace(/[\u064B-\u065F\u0670\u0640]/g, '');

        if (normWord.startsWith(normPrefix)) {
          seenCandidate.add(normWord);
          // Favor words closer to exact hamza/alif typing and higher frequency
          const exactRawBonus = rawStrippedWord.startsWith(rawStrippedPrefix) ? 25 : 0;
          const conciseBonus = Math.max(0, 14 - word.length);
          candidates.push({
            word,
            category,
            score: freq + exactRawBonus + conciseBonus,
          });
        }
      };

      for (const item of EXTENDED_ARABIC_WORDS) {
        evaluateCandidate(item.word, item.freq, item.category);
      }
      for (const item of ARABIC_FREQUENT_WORDS) {
        evaluateCandidate(item.word, item.freq ?? 50, item.category);
      }

      candidates.sort((a, b) => b.score - a.score);
      for (const c of candidates) {
        pushSuggestion({
          text: c.word,
          category: c.category,
          source: 'dictionary',
          confidence: Math.min(0.95, c.score / 120),
          actionType: 'replace-prefix',
        });
        if (results.length >= limit) break;
      }

      // 1F. Definite-article 'ال' assist if user omitted 'ال' (e.g., "اخو" -> "الإخوة")
      if (results.length < limit && normPrefix.length >= 2 && !normPrefix.startsWith('ال')) {
        for (const item of EXTENDED_ARABIC_WORDS) {
          const normWord = normalizeArabic(item.word);
          if (normWord.startsWith('ال') && normWord.slice(2).startsWith(normPrefix)) {
            pushSuggestion({
              text: item.word,
              category: item.category,
              source: 'dictionary',
              confidence: 0.78,
              actionType: 'replace-prefix',
            });
          }
          if (results.length >= limit) break;
        }
        for (const item of ARABIC_FREQUENT_WORDS) {
          const normWord = normalizeArabic(item.word);
          if (normWord.startsWith('ال') && normWord.slice(2).startsWith(normPrefix)) {
            pushSuggestion({
              text: item.word,
              category: item.category,
              source: 'dictionary',
              confidence: 0.72,
              actionType: 'replace-prefix',
            });
          }
          if (results.length >= limit) break;
        }
      }

      // 1G. Collocation / phrase completion if prefix starts a common key
      if (results.length < limit && normPrefix.length >= 2) {
        for (const [key, nextPhrases] of Object.entries(ARABIC_COLLOCATIONS)) {
          const normKey = normalizeArabic(key);
          if (normKey.startsWith(normPrefix) && nextPhrases.length > 0) {
            pushSuggestion({
              text: `${key} ${nextPhrases[0]}`,
              category: 'phrase',
              source: 'phrase',
              confidence: 0.82,
              actionType: 'replace-prefix',
            });
          }
          if (results.length >= limit) break;
        }
      }
    } else {
      // English prefix completions
      const lowerPrefix = prefix.toLowerCase();

      for (const [word] of learnedEntries) {
        if (!LATIN_CHAR_REGEX.test(word)) continue;
        if (word.toLowerCase().startsWith(lowerPrefix) && word.toLowerCase() !== lowerPrefix) {
          pushSuggestion({
            text: word,
            source: 'history',
            confidence: 0.97,
            actionType: 'replace-prefix',
          });
        }
      }

      if (docContext?.words.length) {
        for (const docWord of docContext.words) {
          if (!LATIN_CHAR_REGEX.test(docWord)) continue;
          if (docWord.toLowerCase().startsWith(lowerPrefix) && docWord.toLowerCase() !== lowerPrefix) {
            pushSuggestion({
              text: docWord,
              source: 'document',
              confidence: 0.94,
              actionType: 'replace-prefix',
            });
          }
        }
      }

      for (const word of ENGLISH_FREQUENT_WORDS) {
        if (word.startsWith(lowerPrefix) && word !== lowerPrefix) {
          pushSuggestion({
            text: word,
            category: 'general',
            source: 'dictionary',
            confidence: 0.85,
            actionType: 'replace-prefix',
          });
        }
        if (results.length >= limit) break;
      }

      for (const phrase of ENGLISH_PHRASES) {
        if (phrase.toLowerCase().startsWith(lowerPrefix)) {
          pushSuggestion({
            text: phrase,
            category: 'phrase',
            source: 'phrase',
            confidence: 0.8,
            actionType: 'replace-prefix',
          });
        }
        if (results.length >= limit) break;
      }
    }

    return results;
  }

  // -------------------------------------------------------------------------
  // Case 2: Caret is after whitespace -> Predict next contextual word (Bigram)
  // -------------------------------------------------------------------------
  if (prevWord && (isAfterSpace || !isAtStart)) {
    const isPrevArabic = ARABIC_CHAR_REGEX.test(prevWord) || detectedLang === 'ar';

    if (isPrevArabic) {
      const normPrev = normalizeArabic(prevWord);

      // 2A. Active paragraph bigrams first
      const paraNext = paragraphCtx?.bigrams.get(normPrev);
      if (paraNext?.length) {
        for (const w of paraNext) {
          pushSuggestion({
            text: w,
            source: 'context',
            confidence: 0.98,
            actionType: 'insert-next',
          });
        }
      }

      // 2B. Document bigrams
      const docNext = docContext?.bigrams.get(normPrev);
      if (docNext?.length) {
        for (const w of docNext) {
          pushSuggestion({
            text: w,
            source: 'document',
            confidence: 0.96,
            actionType: 'insert-next',
          });
        }
      }

      // 2B. Collocations for prevWord
      for (const [key, phrases] of Object.entries(ARABIC_COLLOCATIONS)) {
        if (normalizeArabic(key) === normPrev) {
          for (const p of phrases) {
            pushSuggestion({
              text: p,
              category: 'phrase',
              source: 'context',
              confidence: 0.95,
              actionType: 'insert-next',
            });
          }
        }
      }

      // 2C. Dictionary Bigrams (ARABIC_BIGRAM_PREDICTIONS)
      for (const [key, nextList] of Object.entries(ARABIC_BIGRAM_PREDICTIONS)) {
        if (normalizeArabic(key) === normPrev) {
          for (const w of nextList) {
            pushSuggestion({
              text: w,
              source: 'context',
              confidence: 0.92,
              actionType: 'insert-next',
            });
          }
        }
      }

      // 2D. Common Arabic transition words
      const transitions = ['في', 'من', 'على', 'إلى', 'أن', 'هذا', 'الموضوع', 'الكريم', 'المحترم'];
      for (const t of transitions) {
        if (normalizeArabic(t) !== normPrev) {
          pushSuggestion({
            text: t,
            source: 'dictionary',
            confidence: 0.6,
            actionType: 'insert-next',
          });
        }
      }
    } else {
      const lowerPrev = prevWord.toLowerCase();
      const docNext = docContext?.bigrams.get(lowerPrev);
      if (docNext?.length) {
        for (const w of docNext) {
          pushSuggestion({
            text: w,
            source: 'document',
            confidence: 0.96,
            actionType: 'insert-next',
          });
        }
      }

      const enNext = ENGLISH_BIGRAMS[lowerPrev];
      if (enNext?.length) {
        for (const w of enNext) {
          pushSuggestion({
            text: w,
            source: 'context',
            confidence: 0.92,
            actionType: 'insert-next',
          });
        }
      }

      for (const fallback of ['the', 'and', 'for', 'with', 'to', 'in']) {
        if (fallback !== lowerPrev) {
          pushSuggestion({
            text: fallback,
            source: 'dictionary',
            confidence: 0.6,
            actionType: 'insert-next',
          });
        }
      }
    }

    return results;
  }

  // -------------------------------------------------------------------------
  // Case 3: Empty document or start of line -> Helpful starter suggestions
  // -------------------------------------------------------------------------
  if (mode === 'excel') {
    for (const f of EXCEL_FORMULAS.slice(0, 4)) {
      pushSuggestion({
        text: f.text,
        displayText: f.label,
        category: f.category,
        source: 'formula',
        confidence: 0.9,
        actionType: 'insert-next',
      });
    }
    for (const term of EXCEL_ARABIC_TERMS.slice(0, 4)) {
      pushSuggestion({
        text: term,
        category: 'finance',
        source: 'context',
        confidence: 0.85,
        actionType: 'insert-next',
      });
    }
    return results;
  }

  if (preferredLang === 'en') {
    for (const starter of ENGLISH_STARTERS) {
      pushSuggestion({
        text: starter,
        source: 'phrase',
        confidence: 0.85,
        actionType: 'insert-next',
      });
    }
  } else {
    for (const starter of ARABIC_STARTERS) {
      pushSuggestion({
        text: starter.text,
        category: starter.category,
        source: 'phrase',
        confidence: 0.88,
        actionType: 'insert-next',
      });
    }
  }

  return results;
}

/**
 * Legacy helper preserved for compatibility
 */
export function getPredictiveSuggestions(
  rawBuffer: string,
  language: 'ar' | 'en' | string = 'ar',
  mode: 'word' | 'excel' = 'word',
  limit: number = 6
): TextSuggestion[] {
  const buffer = rawBuffer ? rawBuffer.trim() : '';
  if (!buffer) return [];

  const results = getContextualKeyboardSuggestions({
    textBeforeCaret: rawBuffer,
    preferredLang: language === 'en' ? 'en' : 'ar',
    mode,
    limit,
  });

  if (results.length < limit && language === 'ar' && buffer.length >= 2) {
    const normBuffer = normalizeArabic(buffer);
    const existing = new Set(results.map((r) => r.text));
    for (const p of ARABIC_COMMON_PARAGRAPHS) {
      const normTitle = normalizeArabic(p.title);
      const normShortcut = p.shortcut ? normalizeArabic(p.shortcut) : '';
      if (normShortcut === normBuffer || normTitle.includes(normBuffer)) {
        const snippet = p.text.length > 60 ? p.text.slice(0, 57) + '...' : p.text;
        if (!existing.has(snippet)) {
          existing.add(snippet);
          results.push({
            text: snippet,
            category: p.category,
            source: 'phrase',
            confidence: 0.9,
          });
        }
      }
      if (results.length >= limit) break;
    }
  }

  return results;
}
