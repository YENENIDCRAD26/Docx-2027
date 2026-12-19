// Comprehensive Arabic Spell Checker & Legal Proofreading Engine
// محرك التدقيق الإملائي السريع واللغوي الذكي للغة العربية

export interface SpellCheckResult {
  word: string;
  suggestions: string[];
  explanation?: string;
  type?: 'spelling' | 'hamza' | 'taa' | 'grammar' | 'legal' | 'tanween' | 'split-word';
}

export const USER_DICTIONARY_KEY = 'office_user_custom_dictionary';
export const CUSTOM_ARABIC_DICT_KEY = 'custom_arabic_dictionary';
export const SESSION_IGNORED_KEY = 'office_spell_ignored_words';

const DIACRITICS_AND_TATWEEL_REGEX = /[\u0640\u064B-\u065F\u0670]/g;
const SURROUNDING_PUNCT_REGEX = /^[.,/#!$%^&*;:{}=\-_`~()?"'«»[\]<>،؛؟]+|[.,/#!$%^&*;:{}=\-_`~()?"'«»[\]<>،؛؟]+$/g;

export function stripArabicDiacritics(word: string): string {
  return (word || '').replace(DIACRITICS_AND_TATWEEL_REGEX, '').trim();
}

export function normalizeSpellToken(word: string): string {
  return stripArabicDiacritics((word || '').trim().replace(SURROUNDING_PUNCT_REGEX, ''));
}

function readStoredWordArray(storage: Storage | undefined, key: string): string[] {
  if (!storage) return [];
  try {
    const saved = storage.getItem(key);
    if (!saved) return [];
    const parsed = JSON.parse(saved);
    return Array.isArray(parsed) ? parsed.filter((w): w is string => typeof w === 'string' && w.trim().length > 0) : [];
  } catch {
    return [];
  }
}

export function getUserDictionaryWords(): string[] {
  if (typeof window === 'undefined') return [];
  const merged = new Set<string>([
    ...readStoredWordArray(window.localStorage, USER_DICTIONARY_KEY),
    ...readStoredWordArray(window.localStorage, CUSTOM_ARABIC_DICT_KEY),
  ]);
  return Array.from(merged);
}

export function getSessionIgnoredWords(): string[] {
  if (typeof window === 'undefined') return [];
  return readStoredWordArray(window.sessionStorage, SESSION_IGNORED_KEY);
}

export function getIgnoredWords(): Set<string> {
  const combined = new Set<string>();
  getUserDictionaryWords().forEach((w) => {
    combined.add(w);
    const norm = normalizeSpellToken(w);
    if (norm) combined.add(norm);
  });
  getSessionIgnoredWords().forEach((w) => {
    combined.add(w);
    const norm = normalizeSpellToken(w);
    if (norm) combined.add(norm);
  });
  return combined;
}

export function isWordIgnoredOrInDictionary(word: string, cachedSet?: Set<string>): boolean {
  if (!word) return false;
  const set = cachedSet || getIgnoredWords();
  const trimmed = word.trim();
  if (set.has(trimmed)) return true;
  const noTatweel = trimmed.replace(/\u0640/g, '');
  if (noTatweel && set.has(noTatweel)) return true;
  const norm = normalizeSpellToken(trimmed);
  return Boolean(norm && set.has(norm));
}

function emitDictionaryUpdated(word: string, action: 'add' | 'remove' | 'ignore' | 'clear') {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(
      new CustomEvent('custom-arabic-dictionary-updated', { detail: { word, action } })
    );
  }
}

export function unwrapMatchingSpellcheckWordsInDom(word: string): number {
  if (typeof document === 'undefined' || !word) return 0;
  const targetNorm = normalizeSpellToken(word);
  let removed = 0;
  document
    .querySelectorAll<HTMLElement>('.spellcheck-error, .arabic-spell-error, .grammar-error')
    .forEach((el) => {
      const attrWord = el.getAttribute('data-word') || el.textContent || '';
      const attrNorm = normalizeSpellToken(attrWord);
      const textNorm = normalizeSpellToken(el.textContent || '');
      if (
        attrWord.trim() === word.trim() ||
        (targetNorm && (attrNorm === targetNorm || textNorm === targetNorm))
      ) {
        const parent = el.parentNode;
        if (parent) {
          const textNode = document.createTextNode(el.textContent || '');
          parent.replaceChild(textNode, el);
          if (typeof (parent as HTMLElement).normalize === 'function') {
            (parent as HTMLElement).normalize();
          }
          removed += 1;
        }
      }
    });
  return removed;
}

export function addWordToDictionary(word: string): void {
  if (!word) return;
  const trimmed = word.trim().replace(SURROUNDING_PUNCT_REGEX, '');
  if (!trimmed) return;
  const normKey = normalizeSpellToken(trimmed) || trimmed;
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const list = readStoredWordArray(window.localStorage, USER_DICTIONARY_KEY);
      if (!list.includes(trimmed)) {
        window.localStorage.setItem(USER_DICTIONARY_KEY, JSON.stringify([...list, trimmed]));
      }
      const customList = readStoredWordArray(window.localStorage, CUSTOM_ARABIC_DICT_KEY);
      if (!customList.includes(normKey)) {
        window.localStorage.setItem(CUSTOM_ARABIC_DICT_KEY, JSON.stringify([...customList, normKey]));
      }
    }
    unwrapMatchingSpellcheckWordsInDom(trimmed);
    emitDictionaryUpdated(trimmed, 'add');
  } catch {
    // ignore storage quota errors
  }
}

export function removeWordFromDictionary(word: string): void {
  if (!word) return;
  const targetNorm = normalizeSpellToken(word);
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const filterFn = (item: string) =>
        item.trim() !== word.trim() && normalizeSpellToken(item) !== targetNorm;
      const list = readStoredWordArray(window.localStorage, USER_DICTIONARY_KEY).filter(filterFn);
      window.localStorage.setItem(USER_DICTIONARY_KEY, JSON.stringify(list));
      const customList = readStoredWordArray(window.localStorage, CUSTOM_ARABIC_DICT_KEY).filter(filterFn);
      window.localStorage.setItem(CUSTOM_ARABIC_DICT_KEY, JSON.stringify(customList));
    }
    emitDictionaryUpdated(word, 'remove');
  } catch {
    // ignore
  }
}

export function clearUserDictionary(): void {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.removeItem(USER_DICTIONARY_KEY);
      window.localStorage.removeItem(CUSTOM_ARABIC_DICT_KEY);
    }
    emitDictionaryUpdated('', 'clear');
  } catch {
    // ignore
  }
}

export function ignoreWordLocally(word: string): void {
  if (!word) return;
  const trimmed = word.trim().replace(SURROUNDING_PUNCT_REGEX, '');
  if (!trimmed) return;
  try {
    if (typeof window !== 'undefined' && window.sessionStorage) {
      const list = readStoredWordArray(window.sessionStorage, SESSION_IGNORED_KEY);
      if (!list.includes(trimmed)) {
        window.sessionStorage.setItem(SESSION_IGNORED_KEY, JSON.stringify([...list, trimmed]));
      }
    }
    unwrapMatchingSpellcheckWordsInDom(trimmed);
    emitDictionaryUpdated(trimmed, 'ignore');
  } catch {
    // ignore
  }
}

export function clearSessionIgnoredWords(): void {
  try {
    if (typeof window !== 'undefined' && window.sessionStorage) {
      window.sessionStorage.removeItem(SESSION_IGNORED_KEY);
    }
    emitDictionaryUpdated('', 'clear');
  } catch {
    // ignore
  }
}

// Comprehensive Arabic typo, hamza, taa marbuta, tanween & legal dictionary map
export const ARABIC_PROOFREADING_MAP: Record<
  string,
  { suggestions: string[]; explanation: string; type: 'spelling' | 'hamza' | 'taa' | 'grammar' | 'legal' | 'tanween' }
> = {
  // 1. أخطاء همزة الوصل والقطع الشائعة
  'انشاء': { suggestions: ['إنشاء'], explanation: 'همزة قطع في مصدر الفعل الرباعي (إنشاء)', type: 'hamza' },
  'انشاءالله': { suggestions: ['إن شاء الله'], explanation: 'تكتب مجزأة (إن شاء الله)', type: 'grammar' },
  'انشاء الله': { suggestions: ['إن شاء الله'], explanation: 'تكتب همزة قطع مجزأة (إن شاء الله)', type: 'grammar' },
  'ان شاء الله': { suggestions: ['إن شاء الله'], explanation: 'تكتب بهمزة قطع (إن شاء الله)', type: 'grammar' },
  'جزاك اللة خير': { suggestions: ['جزاك الله خيرًا'], explanation: 'لفظ الجلالة بالهاء وتنوين النصب (خيرًا)', type: 'grammar' },
  
  // همزات الوصل في الأفعال والمصادر السداسية والخماسية
  'إستخراج': { suggestions: ['استخراج'], explanation: 'همزة وصل في مصدر الفعل السداسي (استخراج)', type: 'hamza' },
  'أستخراج': { suggestions: ['استخراج'], explanation: 'همزة وصل في مصدر الفعل السداسي (استخراج)', type: 'hamza' },
  'إستخدام': { suggestions: ['استخدام'], explanation: 'همزة وصل في مصدر الفعل السداسي (استخدام)', type: 'hamza' },
  'أستخدام': { suggestions: ['استخدام'], explanation: 'همزة وصل في مصدر الفعل السداسي (استخدام)', type: 'hamza' },
  'إستعمال': { suggestions: ['استعمال'], explanation: 'همزة وصل في مصدر سداسي (استعمال)', type: 'hamza' },
  'أستعمال': { suggestions: ['استعمال'], explanation: 'همزة وصل في مصدر سداسي (استعمال)', type: 'hamza' },
  'إستعلام': { suggestions: ['استعلام'], explanation: 'همزة وصل في مصدر سداسي (استعلام)', type: 'hamza' },
  'أستعلام': { suggestions: ['استعلام'], explanation: 'همزة وصل في مصدر سداسي (استعلام)', type: 'hamza' },
  'إستقبال': { suggestions: ['استقبال'], explanation: 'همزة وصل في مصدر سداسي (استقبال)', type: 'hamza' },
  'أستقبال': { suggestions: ['استقبال'], explanation: 'همزة وصل في مصدر سداسي (استقبال)', type: 'hamza' },
  'إستثمار': { suggestions: ['استثمار'], explanation: 'همزة وصل في مصدر سداسي (استثمار)', type: 'hamza' },
  'أستثمار': { suggestions: ['استثمار'], explanation: 'همزة وصل في مصدر سداسي (استثمار)', type: 'hamza' },
  'إستئناف': { suggestions: ['استئناف'], explanation: 'همزة وصل في مصدر سداسي (استئناف)', type: 'hamza' },
  'أستئناف': { suggestions: ['استئناف'], explanation: 'همزة وصل في مصدر سداسي (استئناف)', type: 'hamza' },
  'إستدعاء': { suggestions: ['استدعاء'], explanation: 'همزة وصل في مصدر سداسي (استدعاء)', type: 'hamza' },
  'أستدعاء': { suggestions: ['استدعاء'], explanation: 'همزة وصل في مصدر سداسي (استدعاء)', type: 'hamza' },
  'إستمارة': { suggestions: ['استمارة'], explanation: 'همزة وصل (استمارة)', type: 'hamza' },
  'أستمارة': { suggestions: ['استمارة'], explanation: 'همزة وصل (استمارة)', type: 'hamza' },
  'إستحقاق': { suggestions: ['استحقاق'], explanation: 'همزة وصل في مصدر سداسي (استحقاق)', type: 'hamza' },
  'أستحقاق': { suggestions: ['استحقاق'], explanation: 'همزة وصل في مصدر سداسي (استحقاق)', type: 'hamza' },
  'إستكمال': { suggestions: ['استكمال'], explanation: 'همزة وصل في مصدر سداسي (استكمال)', type: 'hamza' },
  'أستكمال': { suggestions: ['استكمال'], explanation: 'همزة وصل في مصدر سداسي (استكمال)', type: 'hamza' },
  'إستمرار': { suggestions: ['استمرار'], explanation: 'همزة وصل في مصدر سداسي (استمرار)', type: 'hamza' },
  'أستمرار': { suggestions: ['استمرار'], explanation: 'همزة وصل في مصدر سداسي (استمرار)', type: 'hamza' },
  'إستثنائي': { suggestions: ['استثنائي'], explanation: 'همزة وصل (استثنائي)', type: 'hamza' },
  'أستثنائي': { suggestions: ['استثنائي'], explanation: 'همزة وصل (استثنائي)', type: 'hamza' },
  'إستفادة': { suggestions: ['استفادة'], explanation: 'همزة وصل في مصدر سداسي (استفادة)', type: 'hamza' },
  'أستفادة': { suggestions: ['استفادة'], explanation: 'همزة وصل في مصدر سداسي (استفادة)', type: 'hamza' },
  'إستفسار': { suggestions: ['استفسار'], explanation: 'همزة وصل في مصدر سداسي (استفسار)', type: 'hamza' },
  'أستفسار': { suggestions: ['استفسار'], explanation: 'همزة وصل في مصدر سداسي (استفسار)', type: 'hamza' },
  'إستبدال': { suggestions: ['استبدال'], explanation: 'همزة وصل في مصدر سداسي (استبدال)', type: 'hamza' },
  'أستبدال': { suggestions: ['استبدال'], explanation: 'همزة وصل في مصدر سداسي (استبدال)', type: 'hamza' },
  'إستلام': { suggestions: ['استلام'], explanation: 'همزة وصل في مصدر خماسي/سداسي (استلام)', type: 'hamza' },
  'أستلام': { suggestions: ['استلام'], explanation: 'همزة وصل (استلام)', type: 'hamza' },
  'إستنتاج': { suggestions: ['استنتاج'], explanation: 'همزة وصل في مصدر سداسي (استنتاج)', type: 'hamza' },
  'أستنتاج': { suggestions: ['استنتاج'], explanation: 'همزة وصل في مصدر سداسي (استنتاج)', type: 'hamza' },
  'إستراتيجية': { suggestions: ['استراتيجية'], explanation: 'تكتب بهمزة وصل (استراتيجية)', type: 'hamza' },
  'أستراتيجية': { suggestions: ['استراتيجية'], explanation: 'تكتب بهمزة وصل (استراتيجية)', type: 'hamza' },

  // مصادر خماسية همزتها وصل
  'إنتهاء': { suggestions: ['انتهاء'], explanation: 'همزة وصل في مصدر الفعل الخماسي (انتهاء)', type: 'hamza' },
  'أنتهاء': { suggestions: ['انتهاء'], explanation: 'همزة وصل في مصدر خماسي (انتهاء)', type: 'hamza' },
  'إنتظار': { suggestions: ['انتظار'], explanation: 'همزة وصل في مصدر خماسي (انتظار)', type: 'hamza' },
  'أنتظار': { suggestions: ['انتظار'], explanation: 'همزة وصل في مصدر خماسي (انتظار)', type: 'hamza' },
  'إنتخابات': { suggestions: ['انتخابات'], explanation: 'همزة وصل (انتخابات)', type: 'hamza' },
  'أنتخابات': { suggestions: ['انتخابات'], explanation: 'همزة وصل (انتخابات)', type: 'hamza' },
  'إجتماع': { suggestions: ['اجتماع'], explanation: 'همزة وصل في مصدر خماسي (اجتماع)', type: 'hamza' },
  'أجتماع': { suggestions: ['اجتماع'], explanation: 'همزة وصل في مصدر خماسي (اجتماع)', type: 'hamza' },
  'إعتذار': { suggestions: ['اعتذار'], explanation: 'همزة وصل في مصدر خماسي (اعتذار)', type: 'hamza' },
  'أعتذار': { suggestions: ['اعتذار'], explanation: 'همزة وصل في مصدر خماسي (اعتذار)', type: 'hamza' },
  'إعتماد': { suggestions: ['اعتماد'], explanation: 'همزة وصل في مصدر خماسي (اعتماد)', type: 'hamza' },
  'أعتماد': { suggestions: ['اعتماد'], explanation: 'همزة وصل في مصدر خماسي (اعتماد)', type: 'hamza' },
  'إقتصاد': { suggestions: ['اقتصاد'], explanation: 'همزة وصل في مصدر خماسي (اقتصاد)', type: 'hamza' },
  'أقتصاد': { suggestions: ['اقتصاد'], explanation: 'همزة وصل في مصدر خماسي (اقتصاد)', type: 'hamza' },
  'إكتشاف': { suggestions: ['اكتشاف'], explanation: 'همزة وصل في مصدر خماسي (اكتشاف)', type: 'hamza' },
  'أكتشاف': { suggestions: ['اكتشاف'], explanation: 'همزة وصل في مصدر خماسي (اكتشاف)', type: 'hamza' },
  'إلتزام': { suggestions: ['التزام'], explanation: 'همزة وصل في مصدر خماسي (التزام)', type: 'hamza' },
  'أللتزام': { suggestions: ['التزام'], explanation: 'همزة وصل في مصدر خماسي (التزام)', type: 'hamza' },
  'إمتياز': { suggestions: ['امتياز'], explanation: 'همزة وصل في مصدر خماسي (امتياز)', type: 'hamza' },
  'أمتياز': { suggestions: ['امتياز'], explanation: 'همزة وصل في مصدر خماسي (امتياز)', type: 'hamza' },
  'إتحاد': { suggestions: ['اتحاد'], explanation: 'همزة وصل في مصدر خماسي (اتحاد)', type: 'hamza' },
  'أتحاد': { suggestions: ['اتحاد'], explanation: 'همزة وصل في مصدر خماسي (اتحاد)', type: 'hamza' },
  'إتفاق': { suggestions: ['اتفاق'], explanation: 'همزة وصل في مصدر خماسي (اتفاق)', type: 'hamza' },
  'أتفاق': { suggestions: ['اتفاق'], explanation: 'همزة وصل في مصدر خماسي (اتفاق)', type: 'hamza' },
  'إتفاقية': { suggestions: ['اتفاقية'], explanation: 'همزة وصل (اتفاقية)', type: 'hamza' },
  'أتفاقية': { suggestions: ['اتفاقية'], explanation: 'همزة وصل (اتفاقية)', type: 'hamza' },
  'إنتصار': { suggestions: ['انتصار'], explanation: 'همزة وصل في مصدر خماسي (انتصار)', type: 'hamza' },
  'أنتصار': { suggestions: ['انتصار'], explanation: 'همزة وصل في مصدر خماسي (انتصار)', type: 'hamza' },
  'إنتشار': { suggestions: ['انتشار'], explanation: 'همزة وصل في مصدر خماسي (انتشار)', type: 'hamza' },
  'أنتشار': { suggestions: ['انتشار'], explanation: 'همزة وصل في مصدر خماسي (انتشار)', type: 'hamza' },
  'إنتقال': { suggestions: ['انتقال'], explanation: 'همزة وصل في مصدر خماسي (انتقال)', type: 'hamza' },
  'أنتقال': { suggestions: ['انتقال'], explanation: 'همزة وصل في مصدر خماسي (انتقال)', type: 'hamza' },
  'إنتظام': { suggestions: ['انتظام'], explanation: 'همزة وصل في مصدر خماسي (انتظام)', type: 'hamza' },
  'أنتظام': { suggestions: ['انتظام'], explanation: 'همزة وصل في مصدر خماسي (انتظام)', type: 'hamza' },
  'إحتساب': { suggestions: ['احتساب'], explanation: 'همزة وصل في مصدر خماسي (احتساب)', type: 'hamza' },
  'إحترام': { suggestions: ['احترام'], explanation: 'همزة وصل في مصدر خماسي (احترام)', type: 'hamza' },
  'أحترام': { suggestions: ['احترام'], explanation: 'همزة وصل في مصدر خماسي (احترام)', type: 'hamza' },
  'إختصاص': { suggestions: ['اختصاص'], explanation: 'همزة وصل في مصدر خماسي (اختصاص)', type: 'hamza' },
  'أختصاص': { suggestions: ['اختصاص'], explanation: 'همزة وصل في مصدر خماسي (اختصاص)', type: 'hamza' },
  'إختيار': { suggestions: ['اختيار'], explanation: 'همزة وصل في مصدر خماسي (اختيار)', type: 'hamza' },
  'أختيار': { suggestions: ['اختيار'], explanation: 'همزة وصل في مصدر خماسي (اختيار)', type: 'hamza' },
  'إختبار': { suggestions: ['اختبار'], explanation: 'همزة وصل في مصدر خماسي (اختبار)', type: 'hamza' },
  'أختبار': { suggestions: ['اختبار'], explanation: 'همزة وصل في مصدر خماسي (اختبار)', type: 'hamza' },
  'إبتداء': { suggestions: ['ابتداء'], explanation: 'همزة وصل في مصدر خماسي (ابتداء)', type: 'hamza' },
  'إبتكار': { suggestions: ['ابتكار'], explanation: 'همزة وصل في مصدر خماسي (ابتكار)', type: 'hamza' },
  'إفتتاح': { suggestions: ['افتتاح'], explanation: 'همزة وصل في مصدر خماسي (افتتاح)', type: 'hamza' },
  'إقتراح': { suggestions: ['اقتراح'], explanation: 'همزة وصل في مصدر خماسي (اقتراح)', type: 'hamza' },

  // همزات القطع في مصادر الأفعال الرباعية
  'اعلان': { suggestions: ['إعلان'], explanation: 'همزة قطع في مصدر الفعل الرباعي (إعلان)', type: 'hamza' },
  'أعلان': { suggestions: ['إعلان'], explanation: 'همزة قطع مكسورة أسفل الألف (إعلان)', type: 'hamza' },
  'ارسال': { suggestions: ['إرسال'], explanation: 'همزة قطع في مصدر رباعي (إرسال)', type: 'hamza' },
  'أرسال': { suggestions: ['إرسال'], explanation: 'همزة قطع أسفل الألف (إرسال)', type: 'hamza' },
  'انجاز': { suggestions: ['إنجاز'], explanation: 'همزة قطع في مصدر رباعي (إنجاز)', type: 'hamza' },
  'أنجاز': { suggestions: ['إنجاز'], explanation: 'همزة قطع أسفل الألف (إنجاز)', type: 'hamza' },
  'انتاج': { suggestions: ['إنتاج'], explanation: 'همزة قطع في مصدر رباعي (إنتاج)', type: 'hamza' },
  'أنتاج': { suggestions: ['إنتاج'], explanation: 'همزة قطع أسفل الألف (إنتاج)', type: 'hamza' },
  'احصاء': { suggestions: ['إحصاء'], explanation: 'همزة قطع في مصدر رباعي (إحصاء)', type: 'hamza' },
  'أحصاء': { suggestions: ['إحصاء'], explanation: 'همزة قطع أسفل الألف (إحصاء)', type: 'hamza' },
  'اشراف': { suggestions: ['إشراف'], explanation: 'همزة قطع في مصدر رباعي (إشراف)', type: 'hamza' },
  'أشراف': { suggestions: ['إشراف'], explanation: 'همزة قطع أسفل الألف (إشراف)', type: 'hamza' },
  'اصدار': { suggestions: ['إصدار'], explanation: 'همزة قطع في مصدر رباعي (إصدار)', type: 'hamza' },
  'أصدار': { suggestions: ['إصدار'], explanation: 'همزة قطع أسفل الألف (إصدار)', type: 'hamza' },
  'اضراب': { suggestions: ['إضراب'], explanation: 'همزة قطع في مصدر رباعي (إضراب)', type: 'hamza' },
  'أضراب': { suggestions: ['إضراب'], explanation: 'همزة قطع أسفل الألف (إضراب)', type: 'hamza' },
  'اطلاق': { suggestions: ['إطلاق'], explanation: 'همزة قطع في مصدر رباعي (إطلاق)', type: 'hamza' },
  'أطلاق': { suggestions: ['إطلاق'], explanation: 'همزة قطع أسفل الألف (إطلاق)', type: 'hamza' },
  'اهدار': { suggestions: ['إهدار'], explanation: 'همزة قطع في مصدر رباعي (إهدار)', type: 'hamza' },
  'ابلاغ': { suggestions: ['إبلاغ'], explanation: 'همزة قطع في مصدر رباعي (إبلاغ)', type: 'hamza' },
  'اهداء': { suggestions: ['إهداء'], explanation: 'همزة قطع في مصدر رباعي (إهداء)', type: 'hamza' },
  'اقرار': { suggestions: ['إقرار'], explanation: 'مصدر رباعي همزته قطع (إقرار)', type: 'legal' },
  'أقرار': { suggestions: ['إقرار'], explanation: 'همزة قطع أسفل الألف (إقرار)', type: 'legal' },
  'الزام': { suggestions: ['إلزام'], explanation: 'مصدر رباعي همزته قطع (إلزام)', type: 'legal' },
  'ألزام': { suggestions: ['إلزام'], explanation: 'همزة قطع أسفل الألف (إلزام)', type: 'legal' },
  'اثبات': { suggestions: ['إثبات'], explanation: 'مصدر رباعي همزته قطع (إثبات)', type: 'legal' },
  'أثبات': { suggestions: ['إثبات'], explanation: 'همزة قطع أسفل الألف (إثبات)', type: 'legal' },
  'احالة': { suggestions: ['إحالة'], explanation: 'مصدر رباعي همزته قطع (إحالة)', type: 'legal' },
  'أحالة': { suggestions: ['إحالة'], explanation: 'همزة قطع أسفل الألف (إحالة)', type: 'legal' },
  'افادة': { suggestions: ['إفادة'], explanation: 'مصدر رباعي همزته قطع (إفادة)', type: 'legal' },
  'أفادة': { suggestions: ['إفادة'], explanation: 'همزة قطع أسفل الألف (إفادة)', type: 'legal' },
  'اعادة': { suggestions: ['إعادة'], explanation: 'مصدر رباعي همزته قطع (إعادة)', type: 'hamza' },
  'أعاده': { suggestions: ['إعادة'], explanation: 'همزة قطع وتاء مربوطة (إعادة)', type: 'hamza' },
  'أعادة': { suggestions: ['إعادة'], explanation: 'همزة قطع أسفل الألف (إعادة)', type: 'hamza' },
  'ادارة': { suggestions: ['إدارة'], explanation: 'مصدر رباعي همزته قطع وتاء مربوطة (إدارة)', type: 'hamza' },
  'أدارة': { suggestions: ['إدارة'], explanation: 'همزة قطع أسفل الألف (إدارة)', type: 'hamza' },
  'ارادة': { suggestions: ['إرادة'], explanation: 'مصدر رباعي همزته قطع (إرادة)', type: 'hamza' },
  'أرادة': { suggestions: ['إرادة'], explanation: 'همزة قطع أسفل الألف (إرادة)', type: 'hamza' },
  'اقامة': { suggestions: ['إقامة'], explanation: 'مصدر رباعي همزته قطع (إقامة)', type: 'hamza' },
  'أقامة': { suggestions: ['إقامة'], explanation: 'همزة قطع أسفل الألف (إقامة)', type: 'hamza' },
  'اجابة': { suggestions: ['إجابة'], explanation: 'مصدر رباعي همزته قطع (إجابة)', type: 'hamza' },
  'أجابة': { suggestions: ['إجابة'], explanation: 'همزة قطع أسفل الألف (إجابة)', type: 'hamza' },
  'اشارة': { suggestions: ['إشارة'], explanation: 'همزة قطع أسفل الألف (إشارة)', type: 'hamza' },
  'أشارة': { suggestions: ['إشارة'], explanation: 'همزة قطع أسفل الألف (إشارة)', type: 'hamza' },
  'انفاق': { suggestions: ['إنفاق'], explanation: 'همزة قطع في مصدر رباعي (إنفاق)', type: 'hamza' },
  'انقاذ': { suggestions: ['إنقاذ'], explanation: 'همزة قطع في مصدر رباعي (إنقاذ)', type: 'hamza' },
  'اصلاح': { suggestions: ['إصلاح'], explanation: 'همزة قطع في مصدر رباعي (إصلاح)', type: 'hamza' },
  'اخطار': { suggestions: ['إخطار'], explanation: 'همزة قطع في مصدر رباعي (إخطار)', type: 'legal' },
  'أخطار': { suggestions: ['إخطار'], explanation: 'همزة قطع أسفل الألف في المصدر (إخطار)', type: 'legal' },

  // الأسماء العشرة السماعية (همزة وصل)
  'إسم': { suggestions: ['اسم'], explanation: 'من الأسماء العشرة همزتها وصل (اسم)', type: 'hamza' },
  'أسم': { suggestions: ['اسم'], explanation: 'من الأسماء العشرة همزتها وصل (اسم)', type: 'hamza' },
  'إبن': { suggestions: ['ابن'], explanation: 'من الأسماء العشرة همزتها وصل (ابن)', type: 'hamza' },
  'أبن': { suggestions: ['ابن'], explanation: 'من الأسماء العشرة همزتها وصل (ابن)', type: 'hamza' },
  'إبنة': { suggestions: ['ابنة'], explanation: 'من الأسماء العشرة همزتها وصل (ابنة)', type: 'hamza' },
  'أبنة': { suggestions: ['ابنة'], explanation: 'من الأسماء العشرة همزتها وصل (ابنة)', type: 'hamza' },
  'إمرأة': { suggestions: ['امرأة'], explanation: 'من الأسماء العشرة همزتها وصل (امرأة)', type: 'hamza' },
  'أمرأة': { suggestions: ['امرأة'], explanation: 'من الأسماء العشرة همزتها وصل (امرأة)', type: 'hamza' },
  'إمرؤ': { suggestions: ['امرؤ'], explanation: 'من الأسماء العشرة همزتها وصل (امرؤ)', type: 'hamza' },
  'أمرؤ': { suggestions: ['امرؤ'], explanation: 'من الأسماء العشرة همزتها وصل (امرؤ)', type: 'hamza' },
  'إثنان': { suggestions: ['اثنان'], explanation: 'همزة وصل (اثنان)', type: 'hamza' },
  'أثنان': { suggestions: ['اثنان'], explanation: 'همزة وصل (اثنان)', type: 'hamza' },
  'إثنين': { suggestions: ['اثنين'], explanation: 'همزة وصل (اثنين)', type: 'hamza' },
  'أثنين': { suggestions: ['اثنين'], explanation: 'همزة وصل (اثنين)', type: 'hamza' },
  'إثنتان': { suggestions: ['اثنتان'], explanation: 'همزة وصل (اثنتان)', type: 'hamza' },
  'إثنتين': { suggestions: ['اثنتين'], explanation: 'همزة وصل (اثنتين)', type: 'hamza' },

  // أسماء الأعلام (همزة قطع)
  'احمد': { suggestions: ['أحمد'], explanation: 'اسم علم همزته قطع (أحمد)', type: 'hamza' },
  'اكرم': { suggestions: ['أكرم'], explanation: 'اسم علم همزته قطع (أكرم)', type: 'hamza' },
  'انور': { suggestions: ['أنور'], explanation: 'اسم علم همزته قطع (أنور)', type: 'hamza' },
  'امجد': { suggestions: ['أمجد'], explanation: 'اسم علم همزته قطع (أمجد)', type: 'hamza' },
  'اشرف': { suggestions: ['أشرف'], explanation: 'اسم علم همزته قطع (أشرف)', type: 'hamza' },
  'اسامة': { suggestions: ['أسامة'], explanation: 'اسم علم همزته قطع (أسامة)', type: 'hamza' },
  'ايمن': { suggestions: ['أيمن'], explanation: 'اسم علم همزته قطع (أيمن)', type: 'hamza' },
  'امير': { suggestions: ['أمير'], explanation: 'اسم علم همزته قطع (أمير)', type: 'hamza' },
  'ابراهيم': { suggestions: ['إبراهيم'], explanation: 'اسم علم همزته قطع أسفل الألف (إبراهيم)', type: 'hamza' },
  'اسماعيل': { suggestions: ['إسماعيل'], explanation: 'اسم علم همزته قطع أسفل الألف (إسماعيل)', type: 'hamza' },
  'اسلام': { suggestions: ['إسلام'], explanation: 'همزة قطع أسفل الألف (إسلام)', type: 'hamza' },
  'ايمان': { suggestions: ['إيمان'], explanation: 'همزة قطع أسفل الألف (إيمان)', type: 'hamza' },
  'اماني': { suggestions: ['أماني'], explanation: 'همزة قطع (أماني)', type: 'hamza' },
  'اسماء': { suggestions: ['أسماء'], explanation: 'همزة قطع (أسماء)', type: 'hamza' },

  // 2. أخطاء التاء المربوطة والهاء
  'هذاه': { suggestions: ['هذه'], explanation: 'اسم إشارة ينتهي بالهاء (هذه)', type: 'taa' },
  'مكتبه': { suggestions: ['مكتبة'], explanation: 'اسم مؤنث ينتهي بالتاء المربوطة (مكتبة)', type: 'taa' },
  'محكمه': { suggestions: ['محكمة'], explanation: 'اسم مؤنث ينتهي بالتاء المربوطة (محكمة)', type: 'taa' },
  'عريضه': { suggestions: ['عريضة'], explanation: 'اسم مؤنث ينتهي بالتاء المربوطة (عريضة)', type: 'taa' },
  'لائحه': { suggestions: ['لائحة'], explanation: 'اسم مؤنث ينتهي بالتاء المربوطة (لائحة)', type: 'taa' },
  'مذكره': { suggestions: ['مذكرة'], explanation: 'اسم مؤنث ينتهي بالتاء المربوطة (مذكرة)', type: 'taa' },
  'وثيقه': { suggestions: ['وثيقة'], explanation: 'اسم مؤنث ينتهي بالتاء المربوطة (وثيقة)', type: 'taa' },
  'قضيه': { suggestions: ['قضية'], explanation: 'اسم مؤنث ينتهي بالتاء المربوطة (قضية)', type: 'taa' },
  'تركه': { suggestions: ['تركة'], explanation: 'اسم مؤنث ينتهي بالتاء المربوطة (تركة)', type: 'taa' },
  'امانه': { suggestions: ['أمانة'], explanation: 'همزة قطع وتاء مربوطة (أمانة)', type: 'taa' },
  'عقوبه': { suggestions: ['عقوبة'], explanation: 'اسم مؤنث ينتهي بالتاء المربوطة (عقوبة)', type: 'taa' },
  'مرافعه': { suggestions: ['مرافعة'], explanation: 'اسم مؤنث ينتهي بالتاء المربوطة (مرافعة)', type: 'taa' },
  'المحكمه': { suggestions: ['المحكمة'], explanation: 'تنتهي بالتاء المربوطة (المحكمة)', type: 'taa' },
  'الوالده': { suggestions: ['الوالدة'], explanation: 'تنتهي بالتاء المربوطة (الوالدة)', type: 'taa' },
  'الزوجه': { suggestions: ['الزوجة'], explanation: 'تنتهي بالتاء المربوطة (الزوجة)', type: 'taa' },
  'حياه': { suggestions: ['حياة'], explanation: 'تنتهي بالتاء المربوطة (حياة)', type: 'taa' },
  'مكه': { suggestions: ['مكة'], explanation: 'اسم علم مؤنث ينتهي بالتاء المربوطة (مكة)', type: 'taa' },
  'مدينه': { suggestions: ['مدينة'], explanation: 'اسم مؤنث ينتهي بالتاء المربوطة (مدينة)', type: 'taa' },
  'كتابه': { suggestions: ['كتابة'], explanation: 'مصدر ينتهي بالتاء المربوطة (كتابة)', type: 'taa' },
  'صوره': { suggestions: ['صورة'], explanation: 'تنتهي بالتاء المربوطة (صورة)', type: 'taa' },
  'قوه': { suggestions: ['قوة'], explanation: 'تنتهي بالتاء المربوطة (قوة)', type: 'taa' },
  'قراءه': { suggestions: ['قراءة'], explanation: 'تنتهي بالتاء المربوطة (قراءة)', type: 'taa' },
  'صيغه': { suggestions: ['صيغة'], explanation: 'تنتهي بالتاء المربوطة (صيغة)', type: 'taa' },
  'طريقه': { suggestions: ['طريقة'], explanation: 'تنتهي بالتاء المربوطة (طريقة)', type: 'taa' },
  'نهايه': { suggestions: ['نهاية'], explanation: 'تنتهي بالتاء المربوطة (نهاية)', type: 'taa' },
  'بدايه': { suggestions: ['بداية'], explanation: 'تنتهي بالتاء المربوطة (بداية)', type: 'taa' },
  'حكومه': { suggestions: ['حكومة'], explanation: 'تنتهي بالتاء المربوطة (حكومة)', type: 'taa' },
  'دوله': { suggestions: ['دولة'], explanation: 'تنتهي بالتاء المربوطة (دولة)', type: 'taa' },
  'منظمه': { suggestions: ['منظمة'], explanation: 'تنتهي بالتاء المربوطة (منظمة)', type: 'taa' },
  'شركه': { suggestions: ['شركة'], explanation: 'تنتهي بالتاء المربوطة (شركة)', type: 'taa' },
  'لجنه': { suggestions: ['لجنة'], explanation: 'تنتهي بالتاء المربوطة (لجنة)', type: 'taa' },
  'جامعه': { suggestions: ['جامعة'], explanation: 'تنتهي بالتاء المربوطة (جامعة)', type: 'taa' },
  'مدرسه': { suggestions: ['مدرسة'], explanation: 'تنتهي بالتاء المربوطة (مدرسة)', type: 'taa' },
  'شريعه': { suggestions: ['شريعة'], explanation: 'تنتهي بالتاء المربوطة (شريعة)', type: 'taa' },
  'سلطه': { suggestions: ['سلطة'], explanation: 'تنتهي بالتاء المربوطة (سلطة)', type: 'taa' },
  'هيئه': { suggestions: ['هيئة'], explanation: 'تنتهي بالتاء المربوطة (هيئة)', type: 'taa' },
  'جلسه': { suggestions: ['جلسة'], explanation: 'تنتهي بالتاء المربوطة (جلسة)', type: 'taa' },
  'خطه': { suggestions: ['خطة'], explanation: 'تنتهي بالتاء المربوطة (خطة)', type: 'taa' },
  'فكره': { suggestions: ['فكرة'], explanation: 'تنتهي بالتاء المربوطة (فكرة)', type: 'taa' },
  'فرصه': { suggestions: ['فرصة'], explanation: 'تنتهي بالتاء المربوطة (فرصة)', type: 'taa' },
  'خدمه': { suggestions: ['خدمة'], explanation: 'تنتهي بالتاء المربوطة (خدمة)', type: 'taa' },
  'عمليه': { suggestions: ['عملية'], explanation: 'تنتهي بالتاء المربوطة (عملية)', type: 'taa' },
  'تقنيه': { suggestions: ['تقنية'], explanation: 'تنتهي بالتاء المربوطة (تقنية)', type: 'taa' },
  'اهميه': { suggestions: ['أهمية'], explanation: 'همزة قطع وتاء مربوطة (أهمية)', type: 'taa' },
  'صحه': { suggestions: ['صحة'], explanation: 'تنتهي بالتاء المربوطة (صحة)', type: 'taa' },

  // كلمات تنتهي بالهاء ونقطها بالتاء خطأ
  'وجة': { suggestions: ['وجه'], explanation: 'تنتهي بالهاء الأصلية غير منقوطة (وجه)', type: 'taa' },
  'مياة': { suggestions: ['مياه'], explanation: 'تنتهي بالهاء الأصلية غير منقوطة (مياه)', type: 'taa' },
  'شباة': { suggestions: ['شباه', 'شبه'], explanation: 'تنتهي بالهاء (شبه / شباه)', type: 'taa' },
  'تجاة': { suggestions: ['تجاه'], explanation: 'تنتهي بالهاء (تجاه)', type: 'taa' },
  'افواة': { suggestions: ['أفواه'], explanation: 'تنتهي بالهاء (أفواه)', type: 'taa' },
  'فقة': { suggestions: ['فقه'], explanation: 'تنتهي بالهاء (فقه)', type: 'taa' },
  'اشباة': { suggestions: ['أشباه'], explanation: 'تنتهي بالهاء (أشباه)', type: 'taa' },
  'متشابة': { suggestions: ['متشابه'], explanation: 'تنتهي بالهاء (متشابه)', type: 'taa' },

  // 3. أخطاء الألف المقصورة والياء
  'الي': { suggestions: ['إلى'], explanation: 'حرف جر همزته قطع وألف مقصورة (إلى)', type: 'spelling' },
  'إلي': { suggestions: ['إلى'], explanation: 'تكتب بالألف المقصورة (إلى)', type: 'spelling' },
  'حتي': { suggestions: ['حتى'], explanation: 'تكتب بالألف المقصورة (حتى)', type: 'spelling' },
  'متي': { suggestions: ['متى'], explanation: 'تكتب بالألف المقصورة (متى)', type: 'spelling' },
  'لدي': { suggestions: ['لدى'], explanation: 'تكتب بالألف المقصورة (لدى)', type: 'spelling' },
  'سعي': { suggestions: ['سعى'], explanation: 'فعل ثلاثي يكتب بالألف المقصورة (سعى)', type: 'spelling' },
  'قضي': { suggestions: ['قضى'], explanation: 'فعل ثلاثي يكتب بالألف المقصورة (قضى)', type: 'spelling' },
  'جري': { suggestions: ['جرى'], explanation: 'فعل ثلاثي يكتب بالألف المقصورة (جرى)', type: 'spelling' },
  'روي': { suggestions: ['روى'], explanation: 'فعل ثلاثي يكتب بالألف المقصورة (روى)', type: 'spelling' },
  'شفي': { suggestions: ['شفى'], explanation: 'فعل ثلاثي يكتب بالألف المقصورة (شفى)', type: 'spelling' },
  'مستشفي': { suggestions: ['مستشفى'], explanation: 'اسم زائد على ثلاثة أحرف يكتب بالألف المقصورة (مستشفى)', type: 'spelling' },
  'منتدي': { suggestions: ['منتدى'], explanation: 'اسم زائد على ثلاثة أحرف يكتب بالألف المقصورة (منتدى)', type: 'spelling' },
  'مرتضي': { suggestions: ['مرتضى'], explanation: 'تكتب بالألف المقصورة (مرتضى)', type: 'spelling' },
  'مصطفي': { suggestions: ['مصطفى'], explanation: 'تكتب بالألف المقصورة (مصطفى)', type: 'spelling' },
  'كبري': { suggestions: ['كبرى'], explanation: 'تكتب بالألف المقصورة (كبرى)', type: 'spelling' },
  'صغري': { suggestions: ['صغرى'], explanation: 'تكتب بالألف المقصورة (صغرى)', type: 'spelling' },
  'اخري': { suggestions: ['أخرى'], explanation: 'همزة قطع وألف مقصورة (أخرى)', type: 'spelling' },
  'أخري': { suggestions: ['أخرى'], explanation: 'تكتب بالألف المقصورة (أخرى)', type: 'spelling' },
  'اولي': { suggestions: ['أولى'], explanation: 'همزة قطع وألف مقصورة (أولى)', type: 'spelling' },
  'دعوي': { suggestions: ['دعوى'], explanation: 'تكتب بالألف المقصورة (دعوى)', type: 'legal' },
  'دعوه': { suggestions: ['دعوى', 'دعوة'], explanation: 'دعوى قضائية أو دعوة عامة', type: 'legal' },
  'فتوي': { suggestions: ['فتوى'], explanation: 'تكتب بالألف المقصورة (فتوى)', type: 'legal' },
  'فتاوي': { suggestions: ['فتاوى'], explanation: 'تكتب بالألف المقصورة (فتاوى)', type: 'legal' },
  'شكوي': { suggestions: ['شكوى'], explanation: 'تكتب بالألف المقصورة (شكوى)', type: 'legal' },
  'شكوني': { suggestions: ['شكوى'], explanation: 'تكتب بالألف المقصورة (شكوى)', type: 'legal' },

  // 4. أخطاء التنوين وكتابته نوناً صريحة
  'شكرن': { suggestions: ['شكرًا'], explanation: 'تنوين نصب يكتب فتحتين على ألف (شكرًا) وليس نوناً', type: 'tanween' },
  'عفون': { suggestions: ['عفوًا'], explanation: 'تنوين نصب (عفوًا) وليس نوناً', type: 'tanween' },
  'مرحبن': { suggestions: ['مرحبًا'], explanation: 'تنوين نصب (مرحبًا) وليس نوناً', type: 'tanween' },
  'اهلن': { suggestions: ['أهلًا'], explanation: 'همزة قطع وتنوين نصب (أهلًا)', type: 'tanween' },
  'جدن': { suggestions: ['جدًا'], explanation: 'تنوين نصب (جدًا) وليس نوناً', type: 'tanween' },
  'دائمن': { suggestions: ['دائمًا'], explanation: 'تنوين نصب (دائمًا) وليس نوناً', type: 'tanween' },
  'ايضن': { suggestions: ['أيضًا'], explanation: 'همزة قطع وتنوين نصب (أيضًا)', type: 'tanween' },
  'صباحن': { suggestions: ['صباحًا'], explanation: 'تنوين نصب (صباحًا)', type: 'tanween' },
  'مسائن': { suggestions: ['مساءً'], explanation: 'تنوين نصب على الهمزة المتطرفة (مساءً)', type: 'tanween' },
  'سوءن': { suggestions: ['سوءًا'], explanation: 'تنوين نصب (سوءًا)', type: 'tanween' },
  'حاليين': { suggestions: ['حاليًا'], explanation: 'الظرف يكتب بتنوين النصب (حاليًا)', type: 'tanween' },

  // ظروف شائعة تكتب بالتنوين
  'شكرا': { suggestions: ['شكرًا'], explanation: 'تنوين نصب بالألف (شكرًا)', type: 'tanween' },
  'مرحبا': { suggestions: ['مرحبًا'], explanation: 'تنوين نصب بالألف (مرحبًا)', type: 'tanween' },
  'جدا': { suggestions: ['جدًا'], explanation: 'تنوين نصب بالألف (جدًا)', type: 'tanween' },
  'دائما': { suggestions: ['دائمًا'], explanation: 'تنوين نصب بالألف (دائمًا)', type: 'tanween' },
  'ايضا': { suggestions: ['أيضًا'], explanation: 'همزة قطع وتنوين نصب (أيضًا)', type: 'tanween' },
  'أيضا': { suggestions: ['أيضًا'], explanation: 'تنوين نصب بالألف (أيضًا)', type: 'tanween' },
  'صباحا': { suggestions: ['صباحًا'], explanation: 'تنوين نصب بالألف (صباحًا)', type: 'tanween' },
  'مساءا': { suggestions: ['مساءً'], explanation: 'همزة متطرفة بعد ألف لا يزاد بعدها ألف تنوين (مساءً)', type: 'tanween' },
  'سوءا': { suggestions: ['سوءًا'], explanation: 'تنوين نصب (سوءًا)', type: 'tanween' },

  // 5. الهمزات المتوسطة والمتطرفة
  'مسؤليه': { suggestions: ['مسؤولية'], explanation: 'تكتب الهمزة المتوسطة على الواو (مسؤولية)', type: 'hamza' },
  'مسئولية': { suggestions: ['مسؤولية'], explanation: 'تكتب الهمزة على الواو (مسؤولية)', type: 'hamza' },
  'مسؤل': { suggestions: ['مسؤول'], explanation: 'تكتب على الواو (مسؤول)', type: 'hamza' },
  'مسئول': { suggestions: ['مسؤول'], explanation: 'تكتب على الواو (مسؤول)', type: 'hamza' },
  'مساّلة': { suggestions: ['مسألة'], explanation: 'تكتب الهمزة المتوسطة على الألف (مسألة)', type: 'hamza' },
  'مسئلة': { suggestions: ['مسألة'], explanation: 'تكتب الهمزة المتوسطة على الألف (مسألة)', type: 'hamza' },
  'مسأله': { suggestions: ['مسألة'], explanation: 'تنتهي بالتاء المربوطة (مسألة)', type: 'hamza' },
  'رأيس': { suggestions: ['رئيس'], explanation: 'الهمزة مكسورة فتكتب على نبرة/ياء (رئيس)', type: 'hamza' },
  'رئس': { suggestions: ['رئيس'], explanation: 'تكتب على ياء (رئيس)', type: 'hamza' },
  'شئ': { suggestions: ['شيء'], explanation: 'همزة متطرفة بعد ساكن تكتب على السطر (شيء)', type: 'hamza' },
  'شاطء': { suggestions: ['شاطئ'], explanation: 'همزة متطرفة بعد مكسور تكتب على الياء (شاطئ)', type: 'hamza' },
  'قارء': { suggestions: ['قارئ'], explanation: 'همزة متطرفة بعد مكسور تكتب على الياء (قارئ)', type: 'hamza' },
  'مبتدء': { suggestions: ['مبتدئ'], explanation: 'همزة متطرفة بعد مكسور تكتب على الياء (مبتدئ)', type: 'hamza' },
  'خطاء': { suggestions: ['خطأ'], explanation: 'تكتب على الألف (خطأ)', type: 'hamza' },
  'ملجاء': { suggestions: ['ملجأ'], explanation: 'تكتب على الألف (ملجأ)', type: 'hamza' },
  'مبداء': { suggestions: ['مبدأ'], explanation: 'تكتب على الألف (مبدأ)', type: 'hamza' },
  'منشاء': { suggestions: ['منشأ'], explanation: 'تكتب على الألف (منشأ)', type: 'hamza' },
  'عبئ': { suggestions: ['عبء'], explanation: 'تكتب على السطر بعد ساكن (عبء)', type: 'hamza' },
  'بطئ': { suggestions: ['بطيء'], explanation: 'تكتب على السطر بعد ياء ساكنة (بطيء)', type: 'hamza' },
  'جزءا': { suggestions: ['جزءًا'], explanation: 'تنوين نصب (جزءًا)', type: 'hamza' },

  // 6. أدوات النحو والإشارة والأسماء الموصولة
  'لاكن': { suggestions: ['لكن'], explanation: 'تكتب بدون ألف بعد اللام (لكن)', type: 'grammar' },
  'لاكنها': { suggestions: ['لكنها'], explanation: 'تكتب بدون ألف بعد اللام (لكنها)', type: 'grammar' },
  'لاكنهم': { suggestions: ['لكنهم'], explanation: 'تكتب بدون ألف بعد اللام (لكنهم)', type: 'grammar' },
  'هاذا': { suggestions: ['هذا'], explanation: 'اسم إشارة يكتب بدون ألف بعد الهاء (هذا)', type: 'grammar' },
  'هاذه': { suggestions: ['هذه'], explanation: 'اسم إشارة يكتب بدون ألف بعد الهاء (هذه)', type: 'grammar' },
  'هاذان': { suggestions: ['هذان'], explanation: 'يكتب بدون ألف بعد الهاء (هذان)', type: 'grammar' },
  'هاؤلاء': { suggestions: ['هؤلاء'], explanation: 'يكتب بدون ألف بعد الهاء (هؤلاء)', type: 'grammar' },
  'هاكذا': { suggestions: ['هكذا'], explanation: 'تكتب بدون ألف بعد الهاء (هكذا)', type: 'grammar' },
  'ذالك': { suggestions: ['ذلك'], explanation: 'اسم إشارة يكتب بدون ألف بعد الذال (ذلك)', type: 'grammar' },
  'كذالك': { suggestions: ['كذلك'], explanation: 'تكتب بدون ألف بعد الذال (كذلك)', type: 'grammar' },
  'أولائك': { suggestions: ['أولئك'], explanation: 'تكتب على نبرة بدون ألف (أولئك)', type: 'grammar' },
  'اولئك': { suggestions: ['أولئك'], explanation: 'همزة قطع مضمومة (أولئك)', type: 'grammar' },
  'الذيين': { suggestions: ['الذين'], explanation: 'اسم موصول يكتب بلام واحدة (الذين)', type: 'grammar' },
  'اللذين': { suggestions: ['الذين'], explanation: 'اسم موصول يكتب بلام واحدة للجمع (الذين)', type: 'grammar' },
  'التيين': { suggestions: ['اللتين'], explanation: 'تكتب بلامين (اللتين)', type: 'grammar' },
  'إللي': { suggestions: ['الذي', 'التي'], explanation: 'لفظ عامي، الأصح كتابة اسم الموصول الفصيح', type: 'grammar' },
  'اللة': { suggestions: ['الله'], explanation: 'لفظ الجلالة يكتب بالهاء الأصلية (الله)', type: 'grammar' },

  // مصطلحات قانونية شائعة
  'مداعاة': { suggestions: ['مدعى'], explanation: 'المصطلح القانوني الصحيح هو (مدعى عليه/مدعي)', type: 'legal' },
  'المداعاة': { suggestions: ['المدعى'], explanation: 'المصطلح القانوني الصحيح هو (المدعى عليه)', type: 'legal' },
  'مداعي': { suggestions: ['مدعٍ', 'المدعي'], explanation: 'في حالة الرفع/الجر تكتب (مدعٍ) أو مع التعريف (المدعي)', type: 'legal' },
};

/**
 * Checks a single word or token against common spelling rules and known errors.
 */
export function checkTextSpelling(rawWord: string): SpellCheckResult[] {
  if (!rawWord || rawWord.trim().length <= 1) return [];

  // Strip non-Arabic/non-alphanumeric punctuation surrounding word
  const trimmedWord = rawWord.trim().replace(SURROUNDING_PUNCT_REGEX, '');
  if (!trimmedWord || trimmedWord.length <= 1) return [];

  // كشف المحارف الخفية التي تفصل الحروف المتصلة داخل الكلمة العربية الواحدة
  if (hasInternalZeroWidthArabic(trimmedWord)) {
    const mergedClean = stripInternalZeroWidthArabic(trimmedWord);
    if (mergedClean && mergedClean !== trimmedWord) {
      return [{
        word: trimmedWord,
        suggestions: [mergedClean],
        explanation: 'توجد محارف خفية (Zero-Width) تفصل حروف الكلمة العربية — انقر للدمج والإصلاح الفوري',
        type: 'split-word',
      }];
    }
  }

  // تجاهل علامات التطويل/الكشيدة المنفردة أو الحروف الممدودة عند الفحص الإملائي
  if (/^[\u0640]+$/.test(trimmedWord)) return [];
  const noTatweelWord = trimmedWord.replace(/\u0640/g, '');
  if (!noTatweelWord || noTatweelWord.length <= 1) return [];

  // Check if word is ignored by user locally or saved in user dictionary
  const ignored = getIgnoredWords();
  if (isWordIgnoredOrInDictionary(trimmedWord, ignored)) return [];

  const cleanWord = stripArabicDiacritics(noTatweelWord);
  if (!cleanWord || cleanWord.length <= 1) return [];

  // 1. Direct lookup in our proofreading dictionary map (exact and diacritic-stripped)
  const directEntry = ARABIC_PROOFREADING_MAP[noTatweelWord] || ARABIC_PROOFREADING_MAP[cleanWord];
  if (directEntry) {
    return [{
      word: trimmedWord,
      suggestions: directEntry.suggestions,
      explanation: directEntry.explanation,
      type: directEntry.type,
    }];
  }

  // 2. Dynamic Algorithmic Rules
  // Rule A: Hexagram / Sadasy Prefix with Wasl Hamza (إست... or أست...)
  if ((cleanWord.startsWith('إست') || cleanWord.startsWith('أست')) && cleanWord.length >= 5) {
    const corrected = 'است' + cleanWord.slice(3);
    return [{
      word: cleanWord,
      suggestions: [corrected],
      explanation: 'همزة وصل في مشتقات الفعل السداسي، لا تكتب الهمزة قطعاً',
      type: 'hamza',
    }];
  }

  // Rule B: Pentagram / Khumasy Prefixes with Wasl Hamza (إنت... / أفت... / إعت... / إجت...)
  const khumasyPrefixes = [
    { bad: 'إنت', good: 'انت', desc: 'افتعل / انفعل' },
    { bad: 'أنت', good: 'انت', desc: 'افتعل / انفعل' },
    { bad: 'إعت', good: 'اعت', desc: 'افتعل' },
    { bad: 'أعت', good: 'اعت', desc: 'افتعل' },
    { bad: 'إجت', good: 'اجت', desc: 'افتعل' },
    { bad: 'أجت', good: 'اجت', desc: 'افتعل' },
    { bad: 'إقت', good: 'اقت', desc: 'افتعل' },
    { bad: 'أقت', good: 'اقت', desc: 'افتعل' },
    { bad: 'إلت', good: 'الت', desc: 'افتعل' },
    { bad: 'ألت', good: 'الت', desc: 'افتعل' },
  ];

  for (const kp of khumasyPrefixes) {
    if (cleanWord.startsWith(kp.bad) && cleanWord.length >= 5) {
      // Exclude simple forms like "أنت" pronoun
      if (cleanWord === 'أنت' || cleanWord === 'أنتِ' || cleanWord === 'أنتم' || cleanWord === 'أنتن') continue;
      const corrected = kp.good + cleanWord.slice(kp.bad.length);
      return [{
        word: cleanWord,
        suggestions: [corrected],
        explanation: 'همزة وصل في صيغ الأفعال والمصادر الخماسية، تحذف الهمزة',
        type: 'hamza',
      }];
    }
  }

  // Rule C: Words ending in 'ه' where it should typically be 'ة'
  if (cleanWord.endsWith('ه') && cleanWord.length >= 4) {
    const taaCandidate = cleanWord.slice(0, -1) + 'ة';
    const highFrequencyFeminineNouns = [
      'مدرسة', 'جامعة', 'مكتبة', 'شركة', 'وزارة', 'محكمة', 'قضية', 'جلسة', 'عريضة', 
      'وثيقة', 'لائحة', 'مذكرة', 'صفحة', 'هيئة', 'منظمة', 'سلطة', 'لجنة', 'عقوبة',
      'تركة', 'أمانة', 'مرافعة', 'الوالدة', 'الزوجة', 'المحكمة', 'الشهادة', 'النيابة',
      'حياة', 'صورة', 'طريقة', 'بداية', 'نهاية', 'دولة', 'حكومة', 'خطة', 'فكرة', 'فرصة',
      'خدمة', 'عملية', 'تقنية', 'صحة', 'ثقافة', 'رياضة', 'سياسة', 'حاجة', 'غرفة', 'شاشة'
    ];
    if (highFrequencyFeminineNouns.includes(taaCandidate)) {
      return [{
        word: cleanWord,
        suggestions: [taaCandidate],
        explanation: 'كلمة تنتهي بالتاء المربوطة المنقوطة (ة) وليس الهاء',
        type: 'taa',
      }];
    }
  }

  // Rule D: Words ending in 'ي' where it should be 'ى' (Alif Maqsura)
  if (cleanWord.endsWith('ي') && cleanWord.length >= 3) {
    const maqsuraKnown: Record<string, string> = {
      'الي': 'إلى',
      'حتي': 'حتى',
      'دعوي': 'دعوى',
      'فتوي': 'فتوى',
      'فتاوي': 'فتاوى',
      'شكوي': 'شكوى',
      'شكوني': 'شكوى',
      'مستشفي': 'مستشفى',
      'منتدي': 'منتدى',
      'مرتضي': 'مرتضى',
      'مصطفي': 'مصطفى',
      'كبري': 'كبرى',
      'صغري': 'صغرى',
      'أخري': 'أخرى',
      'اخري': 'أخرى',
      'اولي': 'أولى',
    };
    if (maqsuraKnown[cleanWord]) {
      return [{
        word: cleanWord,
        suggestions: [maqsuraKnown[cleanWord]],
        explanation: 'تكتب بالألف المقصورة (ى)',
        type: 'spelling',
      }];
    }
  }

  // Rule E: Tanween with noon suffix (e.g. word ending with 'ن' that is an adverb)
  if (cleanWord.endsWith('ن') && cleanWord.length >= 4) {
    const noonTanweenMap: Record<string, string> = {
      'شكرن': 'شكرًا',
      'عفون': 'عفوًا',
      'مرحبن': 'مرحبًا',
      'اهلن': 'أهلًا',
      'أهلن': 'أهلًا',
      'جدن': 'جدًا',
      'دائمن': 'دائمًا',
      'ايضن': 'أيضًا',
      'أيضن': 'أيضًا',
      'صباحن': 'صباحًا',
      'مسائن': 'مساءً',
      'سوءن': 'سوءًا',
    };
    if (noonTanweenMap[cleanWord]) {
      return [{
        word: cleanWord,
        suggestions: [noonTanweenMap[cleanWord]],
        explanation: 'تنوين نصب يكتب بالفتحتين وليس بالنون الصريحة',
        type: 'tanween',
      }];
    }
  }

  return [];
}

export interface LocalProofreadCorrectionItem {
  original: string;
  suggestion: string;
  type: 'spelling' | 'grammar' | 'punctuation' | 'style';
  explanation: string;
}

export interface LocalProofreadAnalysisResult {
  originalText: string;
  correctedText: string;
  corrections: LocalProofreadCorrectionItem[];
  source: 'rules';
}

export function runLocalProofreadAnalysis(rawText: string): LocalProofreadAnalysisResult {
  const originalText = String(rawText || '').trim();
  if (!originalText) {
    return {
      originalText: '',
      correctedText: '',
      corrections: [],
      source: 'rules',
    };
  }

  const corrections: LocalProofreadCorrectionItem[] = [];
  const seenPairs = new Set<string>();
  let correctedText = originalText;

  const pushCorrection = (
    original: string,
    suggestion: string,
    type: 'spelling' | 'grammar' | 'punctuation' | 'style',
    explanation: string
  ) => {
    const cleanOrig = original.trim();
    const cleanSugg = suggestion.trim();
    if (!cleanOrig || !cleanSugg || cleanOrig === cleanSugg) return;
    const key = `${cleanOrig}=>${cleanSugg}`;
    if (seenPairs.has(key)) return;
    seenPairs.add(key);
    corrections.push({
      original: cleanOrig,
      suggestion: cleanSugg,
      type,
      explanation,
    });
  };

  // 0. Detect and repair disconnected/split Arabic words & internal zero-width chars first
  const splitFixes = fixSplitArabicWordsInText(correctedText);
  if (splitFixes.fixedCount > 0) {
    splitFixes.fixes.forEach((f) => {
      pushCorrection(
        f.original,
        f.suggestion,
        'spelling',
        'كلمة عربية مقطّعة أو منفصلة الحروف — تم دمجها للحفاظ على اتصال الخط العربي'
      );
    });
    correctedText = splitFixes.text;
  }

  // 1. Word-by-word Arabic spelling/hamza/taa/legal dictionary inspection
  const tokens = correctedText.split(/\s+/);
  for (const token of tokens) {
    const cleanToken = token.replace(SURROUNDING_PUNCT_REGEX, '').trim();
    if (!cleanToken || cleanToken.length <= 1) continue;
    const findings = checkTextSpelling(cleanToken);
    if (findings.length > 0 && findings[0].suggestions.length > 0) {
      const finding = findings[0];
      const suggestion = finding.suggestions[0];
      const mappedType: 'spelling' | 'grammar' | 'punctuation' | 'style' =
        finding.type === 'grammar'
          ? 'grammar'
          : finding.type === 'legal'
          ? 'style'
          : 'spelling';
      pushCorrection(
        cleanToken,
        suggestion,
        mappedType,
        finding.explanation || 'تصحيح إملائي ولغوي عربي'
      );
      const escaped = cleanToken.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      correctedText = correctedText.replace(
        new RegExp(`(^|\\s)${escaped}(?=\\s|$|[.,،؛؟!])`, 'g'),
        `$1${suggestion}`
      );
    }
  }

  // 2. Common Arabic grammar & style patterns
  const grammarRules: Array<{
    pattern: RegExp;
    replacement: string;
    originalLabel: string;
    suggestionLabel: string;
    explanation: string;
    type: 'grammar' | 'style';
  }> = [
    {
      pattern: /\bحيث أن\b/g,
      replacement: 'حيث إن',
      originalLabel: 'حيث أن',
      suggestionLabel: 'حيث إن',
      explanation: 'تُكسر همزة (إنّ) وجوباً بعد (حيث)',
      type: 'grammar',
    },
    {
      pattern: /\bاذ أن\b|\bإذ أن\b/g,
      replacement: 'إذ إن',
      originalLabel: 'إذ أن',
      suggestionLabel: 'إذ إن',
      explanation: 'تُكسر همزة (إنّ) وجوباً بعد (إذ)',
      type: 'grammar',
    },
    {
      pattern: /\bإنشاء الله\b/g,
      replacement: 'إن شاء الله',
      originalLabel: 'إنشاء الله',
      suggestionLabel: 'إن شاء الله',
      explanation: 'تُكتب منفصلة (إن شاء الله) لأنها من المشيئة',
      type: 'grammar',
    },
    {
      pattern: /\bمدعي عليه\b|\bالمدعي عليه\b/g,
      replacement: 'المدعى عليه',
      originalLabel: 'المدعي عليه',
      suggestionLabel: 'المدعى عليه',
      explanation: 'اسم مفعول بصيغة المبني للمجهول يكتب بألف مقصورة (المدعى عليه)',
      type: 'style',
    },
  ];

  for (const rule of grammarRules) {
    if (rule.pattern.test(correctedText)) {
      pushCorrection(rule.originalLabel, rule.suggestionLabel, rule.type, rule.explanation);
      correctedText = correctedText.replace(rule.pattern, rule.replacement);
    }
  }

  // 3. Punctuation & whitespace cleanup
  if (/\s+([،؛؟!.])/.test(correctedText)) {
    pushCorrection('مسافة قبل علامة الترقيم', 'حذف المسافة الزائدة', 'punctuation', 'تلتصق علامات الترقيم بالكلمة التي تسبقها مباشرة دون مسافة');
    correctedText = correctedText.replace(/\s+([،؛؟!.])/g, '$1');
  }
  if (/([،؛؟!])(?=[\u0600-\u06FFa-zA-Z0-9])/.test(correctedText)) {
    correctedText = correctedText.replace(/([،؛؟!])(?=[\u0600-\u06FFa-zA-Z0-9])/g, '$1 ');
  }
  if (/ {2,}/.test(correctedText)) {
    correctedText = correctedText.replace(/ {2,}/g, ' ');
  }

  return {
    originalText,
    correctedText: correctedText.trim(),
    corrections,
    source: 'rules',
  };
}

// =========================================================================
// Split / Disconnected Arabic Word Detection & Zero-Width Sanitizer
// =========================================================================

export const ARABIC_FULL_LETTER_CLASS = '\\u0621-\\u064A\\u066E-\\u06D3\\u0750-\\u077F\\u08A0-\\u08FF\\uFB50-\\uFDFF\\uFE70-\\uFEFF';
export const ARABIC_DIACRITIC_CLASS = '\\u064B-\\u065F\\u0670\\u06D6-\\u06ED';
export const ARABIC_ZW_CLASS = '\\u200B\\u200C\\u200D\\u200E\\u200F\\u2060\\uFEFF\\u00AD\\u034F\\u180E';

const INTERNAL_ZW_ARABIC_RE = new RegExp(
  `([${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}])[${ARABIC_ZW_CLASS}]+(?=[${ARABIC_FULL_LETTER_CLASS}])`,
  'g'
);

const INTERNAL_ZW_TEST_RE = new RegExp(
  `[${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}][${ARABIC_ZW_CLASS}]+[${ARABIC_FULL_LETTER_CLASS}]`
);

export function hasInternalZeroWidthArabic(text: string): boolean {
  if (!text) return false;
  return INTERNAL_ZW_TEST_RE.test(text);
}

export function stripInternalZeroWidthArabic(text: string): string {
  if (!text) return text;
  let out = text;
  let prev = '';
  let guard = 0;
  while (out !== prev && guard < 4) {
    prev = out;
    out = out.replace(INTERNAL_ZW_ARABIC_RE, '$1');
    guard++;
  }
  return out;
}

export interface SplitArabicWordMatch {
  start: number;
  end: number;
  original: string;
  suggestion: string;
  explanation: string;
}

const HIGH_CONFIDENCE_WAW_PAIRS = new Set([
  'رحمة', 'بركاته', 'ذلك', 'عليه', 'عليها', 'عليهم', 'لكن', 'قد', 'لقد',
  'بعد', 'قبل', 'كذلك', 'كما', 'مما', 'عما', 'فيما', 'حيث', 'المدعى', 'المدعي',
  'بناء', 'نظرا', 'نظراً', 'حرصا', 'حرصاً', 'تأسيسا', 'تأسيساً', 'وفق', 'طبقا',
  'طبقاً', 'لا', 'لم', 'لن', 'لو', 'إن', 'أن', 'إذا', 'إذ', 'حتى', 'منه', 'منها',
]);

// Single Arabic letters that are never valid standalone words in normal prose
const NON_STANDALONE_SINGLE_AR_PREFIXES = new Set([
  'ب', 'ف', 'ك', 'ت', 'س', 'ل', 'ن', 'ي', 'ق', 'ع', 'ح', 'خ', 'ج',
  'ش', 'ص', 'ض', 'ط', 'ظ', 'غ', 'ث', 'ذ', 'ز', 'ر', 'د', 'ة', 'ؤ', 'ئ', 'ى', 'م',
]);

// Common legal/header abbreviation pairs where single letter + punctuation should stay separate
const ABBREV_NEXT_PUNCT_RE = /^[-–—.:؛،/\\)\]}»]/;

export function findSplitArabicWordsInText(text: string): SplitArabicWordMatch[] {
  if (!text || text.length < 2) return [];
  const matches: SplitArabicWordMatch[] = [];
  const occupied: Array<[number, number]> = [];

  const isOccupied = (start: number, end: number): boolean =>
    occupied.some(([s, e]) => start < e && end > s);

  const pushMatch = (start: number, end: number, original: string, suggestion: string, explanation: string) => {
    const cleanOrig = original;
    const cleanSugg = stripInternalZeroWidthArabic(suggestion);
    if (!cleanOrig || !cleanSugg || cleanOrig === cleanSugg) return;
    // Never touch numbers, amounts, dates, or Lam-Alef standalone
    if (/[0-9٠-٩]/.test(cleanOrig)) return;
    if (isOccupied(start, end)) return;
    occupied.push([start, end]);
    matches.push({ start, end, original: cleanOrig, suggestion: cleanSugg, explanation });
  };

  // 1) Words broken internally by invisible zero-width characters (e.g. م\u200Cوضوع, ب\u200Bسم)
  const zwWordRe = new RegExp(
    `[${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}]+(?:[${ARABIC_ZW_CLASS}]+[${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}]+)+`,
    'g'
  );
  let m: RegExpExecArray | null;
  while ((m = zwWordRe.exec(text)) !== null) {
    const orig = m[0];
    const sugg = stripInternalZeroWidthArabic(orig);
    pushMatch(
      m.index,
      m.index + orig.length,
      orig,
      sugg,
      'توجد محارف خفية تفصل الحروف المتصلة داخل الكلمة — انقر للدمج والإصلاح الفوري'
    );
  }

  // 2) Fully spaced-out letters (3+ single Arabic letters separated by spaces: e.g. "ب س م" -> "بسم", "ق ا ن و ن" -> "قانون")
  const spacedLettersRe = new RegExp(
    `(^|[^${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}0-9٠-٩])((?:[${ARABIC_FULL_LETTER_CLASS}][${ARABIC_DIACRITIC_CLASS}]?[ \\t\\u00A0]+){2,}[${ARABIC_FULL_LETTER_CLASS}][${ARABIC_DIACRITIC_CLASS}]?)(?=$|[^${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}])`,
    'g'
  );
  while ((m = spacedLettersRe.exec(text)) !== null) {
    const prefix = m[1] || '';
    const orig = m[2];
    const start = m.index + prefix.length;
    const end = start + orig.length;
    const afterChar = text[end] || '';
    if (ABBREV_NEXT_PUNCT_RE.test(afterChar)) continue;
    const merged = orig.replace(/[ \t\u00A0]+/g, '');
    if (merged.length >= 3) {
      pushMatch(
        start,
        end,
        orig,
        merged,
        'حروف عربية منفصلة بمسافات داخل كلمة واحدة — انقر لدمجها فورياً'
      );
    }
  }

  // 3) Detached definite article "ال" (e.g. "ال موضوع" -> "الموضوع", "ال مدعى" -> "المدعى", "ال قانون" -> "القانون")
  const splitAlRe = new RegExp(
    `(^|[^${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}0-9٠-٩])(ال)[ \\t\\u00A0]+[\\u200B\\u200C\\u200D]*([${ARABIC_FULL_LETTER_CLASS}][${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}]{1,})(?=$|[^${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}])`,
    'g'
  );
  while ((m = splitAlRe.exec(text)) !== null) {
    const prefix = m[1] || '';
    const part1 = m[2];
    const part2 = m[3];
    const start = m.index + prefix.length;
    const full = text.slice(start, m.index + m[0].length);
    const end = start + full.length;
    const afterChar = text[end] || '';
    if (ABBREV_NEXT_PUNCT_RE.test(afterChar)) continue;
    // Skip "ال" before another "ال" or standalone pronoun words rarely intended as attached
    const basePart2 = stripArabicDiacritics(part2);
    if (basePart2.startsWith('ال')) continue;
    pushMatch(
      start,
      end,
      full,
      `${part1}${part2}`,
      `انفصال أداة التعريف «ال» عن الكلمة — المقترح: «${part1}${part2}»`
    );
  }

  // 4) Detached single connecting letter before an Arabic word fragment (e.g. "ب سم" -> "بسم", "ف ضيلة" -> "فضيلة", "ق انون" -> "قانون")
  const splitSingleRe = new RegExp(
    `(^|[^${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}0-9٠-٩])([${ARABIC_FULL_LETTER_CLASS}][${ARABIC_DIACRITIC_CLASS}]?)[ \\t\\u00A0]+[\\u200B\\u200C\\u200D]*([${ARABIC_FULL_LETTER_CLASS}][${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}]{1,})(?=$|[^${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}])`,
    'g'
  );
  while ((m = splitSingleRe.exec(text)) !== null) {
    const prefix = m[1] || '';
    const letterRaw = m[2];
    const letterBase = stripArabicDiacritics(letterRaw);
    const restRaw = m[3];
    const restBase = stripArabicDiacritics(restRaw);
    const start = m.index + prefix.length;
    const full = text.slice(start, m.index + m[0].length);
    const end = start + full.length;

    // Never merge single-letter list markers like "ب -", "أ .", "س :", or after digits like "1446 هـ"
    const prevChar = text[start - 1] || '';
    if (/[0-9٠-٩(\[«]/.test(prevChar)) continue;
    const afterChar = text[end] || '';
    if (/^[-–—.:؛/\\)\]}»]/.test(afterChar)) continue;
    // Skip single letter followed by a short 1-char suffix or currency/abbrev tokens
    if (restBase === 'هـ' || restBase === 'م' || restBase === 'س' || restBase === 'ص') continue;

    let shouldMerge = false;
    if (letterBase === 'و' && HIGH_CONFIDENCE_WAW_PAIRS.has(restBase)) {
      shouldMerge = true;
    } else if (NON_STANDALONE_SINGLE_AR_PREFIXES.has(letterBase) && restBase.length >= 2) {
      shouldMerge = true;
    }

    if (!shouldMerge) continue;

    pushMatch(
      start,
      end,
      full,
      `${letterRaw}${restRaw}`,
      `انفصال حرف داخل كلمة عربية متصلة — انقر للدمج: «${letterRaw}${restRaw}»`
    );
  }

  return matches.sort((a, b) => a.start - b.start);
}

export function fixSplitArabicWordsInText(text: string): {
  text: string;
  fixedCount: number;
  fixes: Array<{ original: string; suggestion: string }>;
} {
  if (!text) return { text: text || '', fixedCount: 0, fixes: [] };
  const matches = findSplitArabicWordsInText(text);
  if (matches.length === 0) {
    return { text, fixedCount: 0, fixes: [] };
  }

  let out = '';
  let cursor = 0;
  const fixes: Array<{ original: string; suggestion: string }> = [];
  for (const m of matches) {
    if (m.start < cursor) continue;
    out += text.slice(cursor, m.start) + m.suggestion;
    cursor = m.end;
    fixes.push({ original: m.original, suggestion: m.suggestion });
  }
  out += text.slice(cursor);

  return {
    text: out,
    fixedCount: fixes.length,
    fixes,
  };
}


