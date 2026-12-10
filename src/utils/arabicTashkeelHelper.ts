export interface ArabicTashkeelOption {
  id: string;
  /** الرمز المعروض للمستخدم داخل القائمة المنبثقة */
  display: string;
  /** النص المراد إدراجه أو استبداله */
  value: string;
  /** تسمية توضيحية للحركة أو الشكل */
  label: string;
  /** نوع الخيار: حركة تشكيل أو شكل حرف بديل أو إزالة التشكيل */
  kind: 'diacritic' | 'variant' | 'clear';
  /** علامة التشكيل المجردة إن وجدت */
  markOnly?: string;
}

export interface ArabicClusterMatch {
  baseChar: string;
  fullCluster: string;
  startOffset: number;
  endOffset: number;
}

export const ARABIC_DIACRITIC_REGEX = /[\u064B-\u065F\u0670]/;
export const ARABIC_DIACRITICS_GLOBAL_REGEX = /[\u064B-\u065F\u0670]/g;

/**
 * الحروف العربية الأساسية القابلة للتشكيل (باستثناء التطويل ـ)
 */
export const ARABIC_BASE_LETTER_REGEX = /^[\u0621-\u063A\u0641-\u064A\u0671]$/;

export function isArabicDiacriticChar(ch: string): boolean {
  return Boolean(ch && ARABIC_DIACRITIC_REGEX.test(ch));
}

export function isArabicBaseLetter(ch: string): boolean {
  return Boolean(ch && (ARABIC_BASE_LETTER_REGEX.test(ch) || ch === 'لا'));
}

export function stripArabicTashkeel(text: string): string {
  return (text || '').replace(ARABIC_DIACRITICS_GLOBAL_REGEX, '');
}

const STANDARD_TASHKEEL_DEFS: Array<{ mark: string; label: string }> = [
  { mark: '\u064E', label: 'فتحة' },
  { mark: '\u064F', label: 'ضمة' },
  { mark: '\u0650', label: 'كسرة' },
  { mark: '\u064B', label: 'تنوين فتح' },
  { mark: '\u064C', label: 'تنوين ضم' },
  { mark: '\u064D', label: 'تنوين كسر' },
  { mark: '\u0652', label: 'سكون' },
  { mark: '\u0651', label: 'شدة' },
  { mark: '\u0651\u064E', label: 'شدة مع فتحة' },
  { mark: '\u0651\u064F', label: 'شدة مع ضمة' },
  { mark: '\u0651\u0650', label: 'شدة مع كسرة' },
  { mark: '\u0651\u064B', label: 'شدة مع تنوين فتح' },
  { mark: '\u0651\u064C', label: 'شدة مع تنوين ضم' },
  { mark: '\u0651\u064D', label: 'شدة مع تنوين كسر' },
];

const ALEF_HAMZA_SET = new Set(['ا', 'أ', 'إ', 'آ', 'ؤ', 'ئ', 'ء', 'ٱ']);

/**
 * استخراج قائمة خيارات التشكيل وأشكال الألف والهمزة المناسبة للحرف العربي
 */
export function getArabicTashkeelOptions(rawBaseChar: string): ArabicTashkeelOption[] {
  const baseChar = stripArabicTashkeel(rawBaseChar).trim();
  if (!baseChar || !isArabicBaseLetter(baseChar)) {
    return [];
  }

  const options: ArabicTashkeelOption[] = [];
  const seenValues = new Set<string>();

  const pushOption = (opt: ArabicTashkeelOption) => {
    if (seenValues.has(opt.value)) return;
    seenValues.add(opt.value);
    options.push(opt);
  };

  if (ALEF_HAMZA_SET.has(baseChar)) {
    const hamzaVariants: Array<{ ch: string; label: string }> = [
      { ch: 'أ', label: 'ألف مهموزة للأعلى' },
      { ch: 'إ', label: 'ألف مهموزة للأسفل' },
      { ch: 'آ', label: 'ألف مد' },
      { ch: 'ؤ', label: 'همزة على واو' },
      { ch: 'ئ', label: 'همزة على نبرة' },
      { ch: 'ء', label: 'همزة على السطر' },
      { ch: 'ا', label: 'ألف مجردة' },
    ];
    for (const v of hamzaVariants) {
      if (v.ch !== baseChar) {
        pushOption({
          id: `var-${v.ch}`,
          display: v.ch,
          value: v.ch,
          label: v.label,
          kind: 'variant',
        });
      }
    }

    if (baseChar === 'ا') {
      const alefDiacritics: Array<{ value: string; label: string; markOnly: string }> = [
        { value: 'أ\u064E', label: 'ألف مهموزة بالفتحة (أَ)', markOnly: '\u064E' },
        { value: 'إ\u0650', label: 'ألف مهموزة بالكسرة (إِ)', markOnly: '\u0650' },
        { value: 'أ\u064F', label: 'ألف مهموزة بالضمة (أُ)', markOnly: '\u064F' },
        { value: 'ا\u064B', label: 'ألف بتنوين الفتح (اً)', markOnly: '\u064B' },
        { value: 'ا\u064D', label: 'ألف بتنوين الكسر (اٍ)', markOnly: '\u064D' },
        { value: 'ا\u064C', label: 'ألف بتنوين الضم (اٌ)', markOnly: '\u064C' },
        { value: 'أ\u064B', label: 'ألف مهموزة بتنوين الفتح (أً)', markOnly: '\u064B' },
        { value: 'أ\u0652', label: 'ألف مهموزة بالسكون (أْ)', markOnly: '\u0652' },
      ];
      for (const ad of alefDiacritics) {
        pushOption({
          id: `alef-diac-${ad.value}`,
          display: ad.value,
          value: ad.value,
          label: ad.label,
          kind: 'diacritic',
          markOnly: ad.markOnly,
        });
      }
    }
  } else if (baseChar === 'لا') {
    const laVariants: Array<{ ch: string; label: string }> = [
      { ch: 'لأ', label: 'لام ألف مهموزة للأعلى' },
      { ch: 'لإ', label: 'لام ألف مهموزة للأسفل' },
      { ch: 'لآ', label: 'لام ألف مد' },
    ];
    for (const v of laVariants) {
      pushOption({
        id: `var-${v.ch}`,
        display: v.ch,
        value: v.ch,
        label: v.label,
        kind: 'variant',
      });
    }
  } else if (baseChar === 'و') {
    pushOption({ id: 'var-ؤ', display: 'ؤ', value: 'ؤ', label: 'همزة على واو', kind: 'variant' });
  } else if (baseChar === 'ي' || baseChar === 'ى') {
    if (baseChar === 'ي') {
      pushOption({ id: 'var-ى', display: 'ى', value: 'ى', label: 'ألف مقصورة', kind: 'variant' });
    } else {
      pushOption({ id: 'var-ي', display: 'ي', value: 'ي', label: 'ياء منقوطة', kind: 'variant' });
    }
    pushOption({ id: 'var-ئ', display: 'ئ', value: 'ئ', label: 'همزة على نبرة', kind: 'variant' });
  } else if (baseChar === 'ه') {
    pushOption({ id: 'var-ة', display: 'ة', value: 'ة', label: 'تاء مربوطة', kind: 'variant' });
  } else if (baseChar === 'ة') {
    pushOption({ id: 'var-ه', display: 'ه', value: 'ه', label: 'هاء', kind: 'variant' });
  }

  const effectiveDiacritics =
    baseChar === 'ا'
      ? STANDARD_TASHKEEL_DEFS.filter((d) =>
          ['\u064E', '\u064F', '\u0650', '\u064B', '\u064C', '\u064D', '\u0652'].includes(d.mark)
        )
      : STANDARD_TASHKEEL_DEFS;

  for (const def of effectiveDiacritics) {
    const combined = `${baseChar}${def.mark}`;
    pushOption({
      id: `diac-${def.mark}`,
      display: combined,
      value: combined,
      label: `${def.label} (${def.mark})`,
      kind: 'diacritic',
      markOnly: def.mark,
    });
  }

  options.push({
    id: 'clear-tashkeel',
    display: baseChar,
    value: baseChar,
    label: 'إزالة التشكيل',
    kind: 'clear',
  });

  return options;
}

/**
 * استخراج الحرف العربي وتشكيله إن وجد عند موضع المؤشر في عقدة نصية
 */
export function extractArabicClusterAtOffset(text: string, offset: number): ArabicClusterMatch | null {
  if (!text) return null;
  let idx = -1;

  if (offset >= 0 && offset < text.length && (isArabicBaseLetter(text[offset]) || isArabicDiacriticChar(text[offset]))) {
    idx = offset;
  } else if (
    offset - 1 >= 0 &&
    offset - 1 < text.length &&
    (isArabicBaseLetter(text[offset - 1]) || isArabicDiacriticChar(text[offset - 1]))
  ) {
    idx = offset - 1;
  }

  if (idx < 0) return null;

  while (idx > 0 && isArabicDiacriticChar(text[idx])) {
    idx--;
  }

  const baseChar = text[idx];
  if (!isArabicBaseLetter(baseChar)) return null;

  const startOffset = idx;
  let endOffset = idx + 1;
  while (endOffset < text.length && isArabicDiacriticChar(text[endOffset])) {
    endOffset++;
  }

  return {
    baseChar,
    fullCluster: text.slice(startOffset, endOffset),
    startOffset,
    endOffset,
  };
}
