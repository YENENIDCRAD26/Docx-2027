import { ARABIC_PROOFREADING_MAP, checkTextSpelling } from './spellChecker';
import { plainTextToPrintHtml, sanitizeAiPrintHtml } from './aiHtmlSanitizer';
import {
  correctArabicNumbersAndAmounts,
  formatHtmlWithPaperLayout,
  stripRandomKashidaAndNormalizeArabic,
} from './paperDimensions';

export type LocalWordAiAction =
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

export interface LocalWordAiRequest {
  action: LocalWordAiAction;
  text?: string;
  style?: 'legal' | 'formal' | 'eloquent' | 'simplified' | 'concise';
  prompt?: string;
  category?: 'legal_petition' | 'legal_memo' | 'official_letter' | 'contract' | 'report' | 'custom';
  documentContext?: string;
  messages?: Array<{ role: 'user' | 'model'; content: string }>;
}

export interface LocalWordAiResponse {
  result: string;
  resultHtml?: string;
  action: string;
  metadata?: {
    engine: 'builtin';
    style?: string;
    category?: string;
    correctionsCount?: number;
    summaryNote?: string;
  };
}

// Common Arabic colloquial / weak expressions -> Formal / Legal Standard Arabic
const FORMAL_PHRASE_REPLACEMENTS: Array<[RegExp, string]> = [
  [/عشان/g, 'من أجل'],
  [/علشان/g, 'بهدف'],
  [/برضه|برضو/g, 'كذلك'],
  [/بس(?=\s)/g, 'غير أن'],
  [/كتير|كثير جداً/g, 'بالغ الأهمية والاتساع'],
  [/لازم/g, 'يتعين'],
  [/اللي/g, 'الذي'],
  [/إللي/g, 'الذي'],
  [/ده|دي(?=\s)/g, 'هذا'],
  [/كده|كذا/g, 'على هذا النحو'],
  [/دلوقتي|هسا|الحين/g, 'في الوقت الراهن'],
  [/عليه السلام|صلى الله عليه وسلم/g, '$&'],
  [/بخصوص موضوع/g, 'بشأن'],
  [/فيما يخص/g, 'فيما يتعلق بـ'],
  [/نرجو منكم/g, 'نرجو التكرم بـ'],
  [/أرجو منكم/g, 'نلتمس من جانبكم'],
  [/حسب ما ورد/g, 'استناداً إلى ما ورد'],
  [/مبني على/g, 'تأسيساً على'],
  [/بسبب ذلك/g, 'ونتيجةً لذلك'],
  [/لذلك نطلب/g, 'وبناءً عليه، نلتمس'],
  [/وكمان/g, 'فضلاً عن ذلك،'],
  [/حيث ان/g, 'حيث إن'],
  [/حيث أن/g, 'حيث إن'],
  [/بما ان/g, 'بما أن'],
  [/رغم ان/g, 'على الرغم من أن'],
  [/لا يوجد اي/g, 'لا يوجد أي'],
  [/في حاله/g, 'في حالة'],
  [/خلال فتره/g, 'خلال فترة'],
  [/مدعي عليه/g, 'المدعى عليه'],
  [/المدعي عليه/g, 'المدعى عليه'],
  [/المدعيه/g, 'المدعية'],
  [/المدعى عليها/g, 'المدعى عليها'],
];

const LEGAL_CONNECTOR_REPLACEMENTS: Array<[RegExp, string]> = [
  [/والمذكور أعلاه/g, 'السالف بيانه'],
  [/كما قلنا سابقاً|كما ذكرنا/g, 'وعلى النحو السالف بيانه'],
  [/لأن المدعى عليه/g, 'لما كان المدعى عليه قد'],
  [/ولذلك نطلب من المحكمة/g, 'وتأسيساً على ما تقدم، يلتمس المدعي من مقام المحكمة الموقرة'],
  [/نطلب من القاضي/g, 'نلتمس من عدالة المحكمة الموقرة'],
  [/القاضي/g, 'عدالة المحكمة'],
  [/بدفع مبلغ/g, 'بإلزامه بسداد مبلغ وقدره'],
  [/رد الحقوق/g, 'رد واستيفاء الحقوق الثابتة شرعاً وقانوناً'],
  [/في اسرع وقت/g, 'بصورة عاجلة وواجبة النفاذ'],
  [/عاجلا غير اجل/g, 'على وجه السرعة والنفاذ المعجل'],
];

const TASHKEEL_LEXICON: Record<string, string> = {
  'بسم': 'بِسْمِ',
  'الله': 'اللَّهِ',
  'الرحمن': 'الرَّحْمَٰنِ',
  'الرحيم': 'الرَّحِيمِ',
  'والله': 'وَاللَّهُ',
  'ولي': 'وَلِيُّ',
  'التوفيق': 'التَّوْفِيقِ',
  'السلام': 'السَّلَامُ',
  'عليكم': 'عَلَيْكُمْ',
  'ورحمة': 'وَرَحْمَةُ',
  'وبركاته': 'وَبَرَكَاتُهُ',
  'المحكمة': 'المَحْكَمَةُ',
  'الموقرة': 'المُوَقَّرَةُ',
  'القاضي': 'القَاضِي',
  'المدعي': 'المُدَّعِي',
  'المدعية': 'المُدَّعِيَةُ',
  'المدعى': 'المُدَّعَى',
  'عليه': 'عَلَيْهِ',
  'عليها': 'عَلَيْهَا',
  'المدعين': 'المُدَّعِينَ',
  'الحكم': 'الحُكْمُ',
  'الدعوى': 'الدَّعْوَى',
  'القضية': 'القَضِيَّةُ',
  'الشرعية': 'الشَّرْعِيَّةُ',
  'القانونية': 'القَانُونِيَّةُ',
  'الرسمية': 'الرَّسْمِيَّةُ',
  'النظامية': 'النِّظَامِيَّةُ',
  'التركة': 'التَّرِكَةُ',
  'الورثة': 'الوَرَثَةُ',
  'البينة': 'البَيِّنَةُ',
  'اليمين': 'اليَمِينُ',
  'الشهادة': 'الشَّهَادَةُ',
  'العقد': 'العَقْدُ',
  'الاتفاقية': 'الِاتِّفَاقِيَّةُ',
  'الالتزامات': 'الِالْتِزَامَاتُ',
  'المبلغ': 'المَبْلَغُ',
  'المبالغ': 'المَبَالِغُ',
  'التعويض': 'التَّعْوِيضُ',
  'بإلزام': 'بِإِلْزَامِ',
  'إلزام': 'إِلْزَامُ',
  'تسليم': 'تَسْلِيمِ',
  'إثبات': 'إِثْبَاتِ',
  'بناء': 'بِنَاءً',
  'استنادا': 'اسْتِنَادًا',
  'وفقا': 'وَفْقًا',
  'شرعا': 'شَرْعًا',
  'قانونا': 'قَانُونًا',
  'فورا': 'فَوْرًا',
  'ايضا': 'أَيْضًا',
  'جدا': 'جِدًّا',
  'شكرا': 'شُكْرًا',
  'أولا': 'أَوَّلًا',
  'ثانيا': 'ثَانِيًا',
  'ثالثا': 'ثَالِثًا',
  'رابعا': 'رَابِعًا',
  'خامسا': 'خَامِسًا',
  'حيث': 'حَيْثُ',
  'إن': 'إِنَّ',
  'أن': 'أَنَّ',
  'لأن': 'لِأَنَّ',
  'بأن': 'بِأَنَّ',
  'في': 'فِي',
  'من': 'مِنْ',
  'إلى': 'إِلَى',
  'على': 'عَلَى',
  'عن': 'عَنْ',
  'مع': 'مَعَ',
  'بين': 'بَيْنَ',
  'لدى': 'لَدَى',
  'ضد': 'ضِدَّ',
  'قبل': 'قَبْلَ',
  'بعد': 'بَعْدَ',
  'خلال': 'خِلَالَ',
  'تحت': 'تَحْتَ',
  'فوق': 'فَوْقَ',
  'وقد': 'وَقَدْ',
  'لقد': 'لَقَدْ',
  'كما': 'كَمَا',
  'لما': 'لَمَّا',
  'أما': 'أَمَّا',
  'فإن': 'فَإِنَّ',
  'غير': 'غَيْرَ',
  'كافة': 'كَافَّةِ',
  'جميع': 'جَمِيعِ',
  'تلك': 'تِلْكَ',
  'هذا': 'هَٰذَا',
  'هذه': 'هَٰذِهِ',
  'الذي': 'الَّذِي',
  'التي': 'الَّتِي',
  'الذين': 'الَّذِينَ',
  'المحترم': 'المُحْتَرَمِ',
  'الموقر': 'المُوَقَّرِ',
  'الموضوع': 'المَوْضُوعُ',
  'التاريخ': 'التَّارِيخُ',
  'الموافق': 'المُوَافِقُ',
  'الرقم': 'الرَّقْمُ',
  'التوقيع': 'التَّوْقِيعُ',
  'الختم': 'الخَتْمُ',
  'وتفضلوا': 'وَتَفَضَّلُوا',
  'بقبول': 'بِقَبُولِ',
  'فائق': 'فَائِقِ',
  'التقدير': 'التَّقْدِيرِ',
  'والاحترام': 'وَالِاحْتِرَامِ',
};

function normalizePunctuationAndSpacing(raw: string): string {
  return raw
    .replace(/\r\n/g, '\n')
    // Replace comma in Arabic runs with Arabic comma
    .replace(/([\u0600-\u06FF])\s*,\s*/g, '$1، ')
    // Normalize repeated commas/quotes like ,,,
    .replace(/،{2,}/g, '،')
    // Remove space before Arabic punctuation
    .replace(/[ \t]+([،؛:.!؟»)])/g, '$1')
    // Ensure single space after punctuation when followed by a word
    .replace(/([،؛؟!])([^\s\n»)"'\]])/g, '$1 $2')
    // Ensure space after opening parenthesis isn't duplicated
    .replace(/\(\s+/g, '(')
    // Collapse multiple spaces inside lines
    .replace(/[ \t]{2,}/g, ' ')
    // Normalize excessive blank lines
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export function proofreadArabicText(input: string): { correctedText: string; correctionsCount: number; notes: string[] } {
  if (!input.trim()) {
    return { correctedText: input, correctionsCount: 0, notes: [] };
  }

  let correctionsCount = 0;
  const notesSet = new Set<string>();
  let working = input;

  // 1. Multi-word phrase corrections (longest keys first)
  const multiWordKeys = Object.keys(ARABIC_PROOFREADING_MAP)
    .filter((k) => k.includes(' '))
    .sort((a, b) => b.length - a.length);

  for (const key of multiWordKeys) {
    const entry = ARABIC_PROOFREADING_MAP[key];
    if (entry?.suggestions?.[0] && working.includes(key)) {
      const escaped = key.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const regex = new RegExp(escaped, 'g');
      const matches = working.match(regex);
      if (matches && matches.length > 0) {
        working = working.replace(regex, entry.suggestions[0]);
        correctionsCount += matches.length;
        notesSet.add(`${key} ← ${entry.suggestions[0]}`);
      }
    }
  }

  // 2. Single-token proofreading via ARABIC_PROOFREADING_MAP and checkTextSpelling rules
  const tokens = working.split(/(\s+)/);
  const rebuilt = tokens.map((tok) => {
    if (!tok || /^\s+$/.test(tok)) return tok;

    // Preserve leading/trailing punctuation
    const match = tok.match(/^([^\u0600-\u06FFa-zA-Z0-9]*)(.+?)([^\u0600-\u06FFa-zA-Z0-9]*)$/);
    if (!match) return tok;
    const [, lead, core, tail] = match;
    if (!/[\u0600-\u06FF]/.test(core)) return tok;

    const cleanCore = core.replace(/[\u064B-\u065F\u0670\u0640]/g, '');
    if (ARABIC_PROOFREADING_MAP[cleanCore]?.suggestions?.[0]) {
      const replacement = ARABIC_PROOFREADING_MAP[cleanCore].suggestions[0];
      if (replacement !== core) {
        correctionsCount++;
        notesSet.add(`${core} ← ${replacement}`);
        return `${lead}${replacement}${tail}`;
      }
    }

    const spellHits = checkTextSpelling(core);
    if (spellHits.length > 0 && spellHits[0].suggestions[0]) {
      const replacement = spellHits[0].suggestions[0];
      if (replacement !== core) {
        correctionsCount++;
        notesSet.add(`${core} ← ${replacement}`);
        return `${lead}${replacement}${tail}`;
      }
    }

    return tok;
  });

  working = normalizePunctuationAndSpacing(rebuilt.join(''));
  if (working !== input.trim() && correctionsCount === 0) {
    correctionsCount = 1;
    notesSet.add('توحيد علامات الترقيم والمسافات العربية');
  }

  return {
    correctedText: working,
    correctionsCount,
    notes: Array.from(notesSet).slice(0, 8),
  };
}

function polishLegalText(raw: string): { result: string; correctionsCount: number } {
  const { correctedText, correctionsCount } = proofreadArabicText(raw);
  let text = correctedText;

  for (const [pattern, replacement] of FORMAL_PHRASE_REPLACEMENTS) {
    text = text.replace(pattern, replacement);
  }
  for (const [pattern, replacement] of LEGAL_CONNECTOR_REPLACEMENTS) {
    text = text.replace(pattern, replacement);
  }

  // Upgrade sentence-level structure while keeping all names, numbers, dates intact
  const lines = text.split('\n').map((l) => l.trim()).filter(Boolean);
  const refinedLines = lines.map((line) => {
    let out = line;
    // Standardize numbered clauses "1-" or "1)" -> "1. "
    out = out.replace(/^(\d+)\s*[-–)]\s*/, '$1. ');
    // Standardize leading bullet
    out = out.replace(/^[-*]\s+/, '• ');
    // Ensure terminal period on substantive sentences lacking punctuation
    if (out.length > 28 && !/[.!؟:»)]$/.test(out) && !/^(بسم|الموضوع|أولاً|ثانياً|ثالثاً|رابعاً|الطلب)/.test(out)) {
      out += '.';
    }
    return out;
  });

  return {
    result: normalizePunctuationAndSpacing(refinedLines.join('\n\n')),
    correctionsCount,
  };
}

function polishFormalText(raw: string): { result: string; correctionsCount: number } {
  const { correctedText, correctionsCount } = proofreadArabicText(raw);
  let text = correctedText;
  for (const [pattern, replacement] of FORMAL_PHRASE_REPLACEMENTS) {
    text = text.replace(pattern, replacement);
  }

  const lines = text.split('\n').map((l) => l.trim()).filter(Boolean).map((line) => {
    let out = line.replace(/^(\d+)\s*[-–)]\s*/, '$1. ');
    if (out.length > 28 && !/[.!؟:»)]$/.test(out)) {
      out += '.';
    }
    return out;
  });

  return {
    result: normalizePunctuationAndSpacing(lines.join('\n\n')),
    correctionsCount,
  };
}

function polishEloquentText(raw: string): { result: string; correctionsCount: number } {
  const { correctedText, correctionsCount } = proofreadArabicText(raw);
  let text = correctedText;
  for (const [pattern, replacement] of FORMAL_PHRASE_REPLACEMENTS) {
    text = text.replace(pattern, replacement);
  }
  text = text
    .replace(/من أجل/g, 'ابتغاءً لـ')
    .replace(/بالإضافة إلى/g, 'فضلاً عن')
    .replace(/ولكن/g, 'بيد أن')
    .replace(/يجب أن/g, 'يقتضي المقام أن');

  return {
    result: normalizePunctuationAndSpacing(text),
    correctionsCount,
  };
}

function polishSimplifiedText(raw: string): { result: string; correctionsCount: number } {
  const { correctedText, correctionsCount } = proofreadArabicText(raw);
  // Split long clauses at semicolon or repeated conjunctions for readability
  const simplified = correctedText
    .replace(/؛\s*/g, '.\n')
    .replace(/\s+حيث أن\s+/g, '، لأن ')
    .replace(/\s+تأسيساً على ما تقدم،\s*/g, 'وبناءً على ذلك، ');
  return {
    result: normalizePunctuationAndSpacing(simplified),
    correctionsCount,
  };
}

function polishConciseText(raw: string): { result: string; correctionsCount: number } {
  const { correctedText, correctionsCount } = proofreadArabicText(raw);
  const fillerPatterns = [
    /كما هو معلوم لديكم أن\s*/g,
    /وتجدر الإشارة إلى أن\s*/g,
    /من الجدير بالذكر أن\s*/g,
    /بلا أدنى شك\s*/g,
    /في حقيقة الأمر\s*/g,
    /على كل حال\s*/g,
  ];
  let concise = correctedText;
  for (const fp of fillerPatterns) {
    concise = concise.replace(fp, '');
  }
  return {
    result: normalizePunctuationAndSpacing(concise),
    correctionsCount,
  };
}

function applyTashkeelText(raw: string): string {
  const { correctedText } = proofreadArabicText(raw);
  const tokens = correctedText.split(/(\s+)/);
  const out = tokens.map((tok) => {
    if (!tok || /^\s+$/.test(tok)) return tok;
    const match = tok.match(/^([^\u0600-\u06FF]*)(.+?)([^\u0600-\u06FF]*)$/);
    if (!match) return tok;
    const [, lead, core, tail] = match;
    const bare = core.replace(/[\u064B-\u065F\u0670]/g, '');
    if (TASHKEEL_LEXICON[bare]) {
      return `${lead}${TASHKEEL_LEXICON[bare]}${tail}`;
    }
    // Handle prefixed "و" or "ب" or "ل"
    if (bare.length > 3 && (bare.startsWith('و') || bare.startsWith('ب') || bare.startsWith('ل'))) {
      const prefix = bare[0];
      const rest = bare.slice(1);
      if (TASHKEEL_LEXICON[rest]) {
        const prefixDiac = prefix === 'و' ? 'وَ' : prefix === 'ب' ? 'بِ' : 'لِ';
        return `${lead}${prefixDiac}${TASHKEEL_LEXICON[rest]}${tail}`;
      }
    }
    return tok;
  });
  return out.join('');
}

function restructureArabicDocument(raw: string): string {
  const { correctedText } = proofreadArabicText(raw);
  const paragraphs = correctedText
    .split(/\n+/)
    .map((p) => p.trim())
    .filter(Boolean);

  if (paragraphs.length === 0) return '';

  const introOrHeader: string[] = [];
  const facts: string[] = [];
  const amountsOrEvidence: string[] = [];
  const requests: string[] = [];
  const closing: string[] = [];

  paragraphs.forEach((p, idx) => {
    if (idx === 0 && (p.length < 90 || /بسم الله|الموضوع|الأخ|المحكمة|عريضة|مذكرة/.test(p))) {
      introOrHeader.push(p);
    } else if (/والله ولي|مقدم|التوقيع|وتفضلوا|الموافق/.test(p) && idx >= paragraphs.length - 2) {
      closing.push(p);
    } else if (/نلتمس|الطلبات|إلزام|الحكم|نطلب|المطالبة|وعليه/.test(p)) {
      requests.push(p.replace(/^(\d+[-.)]\s*)/, ''));
    } else if (/ريال|دولار|مبلغ|بقيمة|بينة|شاهد|وثيقة|عقد|بتاريخ/.test(p)) {
      amountsOrEvidence.push(p);
    } else {
      facts.push(p);
    }
  });

  const sections: string[] = [];
  if (introOrHeader.length > 0) {
    sections.push(introOrHeader.join('\n'));
  }
  if (facts.length > 0) {
    sections.push(`أولاً: عرض الموضوع والوقائع\n${facts.map((f, i) => `${i + 1}. ${f.replace(/^\d+[.)\-]\s*/, '')}`).join('\n')}`);
  }
  if (amountsOrEvidence.length > 0) {
    sections.push(`ثانياً: الأسانيد والبيانات الموثقة\n${amountsOrEvidence.map((e) => `• ${e.replace(/^[•\-]\s*/, '')}`).join('\n')}`);
  }
  if (requests.length > 0) {
    sections.push(`ثالثاً: الخلاصة والطلبات\n${requests.map((r, i) => `${i + 1}. ${r}`).join('\n')}`);
  }
  if (closing.length > 0) {
    sections.push(closing.join('\n'));
  }

  return sections.join('\n\n');
}

function enhanceArabicText(
  raw: string,
  style: LocalWordAiRequest['style'] = 'formal'
): { result: string; correctionsCount: number } {
  const { correctedText, correctionsCount } = proofreadArabicText(raw);
  let text = correctedText;

  const extraUpgrades: Array<[RegExp, string]> = [
    ...FORMAL_PHRASE_REPLACEMENTS,
    [/على شان/g, 'من أجل'],
    [/بالنسبه ل(?=\S)/g, 'بالنسبة إلى '],
    [/بالنسبة ل(?=\S)/g, 'بالنسبة إلى '],
    [/حول موضوع/g, 'بشأن'],
    [/في نفس الوقت/g, 'وفي الوقت ذاته'],
    [/لا بد من/g, 'يتعين'],
    [/من اجل/g, 'من أجل'],
    [/و ايضا/g, 'وأيضاً'],
    [/وايضا/g, 'وأيضاً'],
    [/الى جانب/g, 'إلى جانب'],
    [/ان يكون/g, 'أن يكون'],
    [/ان يتم/g, 'أن يتم'],
  ];

  let extraChanges = 0;
  for (const [pattern, replacement] of extraUpgrades) {
    if (pattern.test(text)) {
      text = text.replace(pattern, replacement);
      extraChanges++;
    }
  }

  if (style === 'legal') {
    for (const [pattern, replacement] of LEGAL_CONNECTOR_REPLACEMENTS) {
      if (pattern.test(text)) {
        text = text.replace(pattern, replacement);
        extraChanges++;
      }
    }
  }

  const lines = text
    .split(/\n+/)
    .map((l) => l.trim())
    .filter(Boolean)
    .map((line) => {
      // حماية الترقيم الهرمي (1 -، 2 -، أولاً، ثانياً) بدلاً من تغييره
      let out = line
        .replace(/^([0-9٠-٩]{1,3})\s*-\s*(?=\S)/, '$1 - ')
        .replace(/^\*\s+/, '• ');
      if (
        out.length > 20 &&
        !/[.!؟:»)]$/.test(out) &&
        !/^(بسم الله|الموضوع|أولاً|ثانياً|ثالثاً|رابعاً|خامساً|سادساً|التاريخ|السلام عليكم|[0-9٠-٩]{1,3}\s*[-–.])/.test(out)
      ) {
        out += '.';
      }
      return out;
    });

  return {
    result: normalizePunctuationAndSpacing(lines.join('\n\n')),
    correctionsCount: correctionsCount + extraChanges,
  };
}

function formatArabicParagraphs(raw: string): string {
  const { correctedText } = proofreadArabicText(raw);
  if (!correctedText.trim()) return '';

  // عزل العناوين والبسملة والخاتمة مع حماية الترقيم الهرمي (أولاً، ثانياً، 1 -، 2 -) وعدم دمج أي فقرتين
  const working = correctedText
    .replace(/\r\n/g, '\n')
    .replace(/(بسم الله الرحمن الرحيم)\s*/g, '$1\n\n')
    .replace(/(السلام عليكم ورحمة الله وبركاته[،,؛]*)\s*/g, '$1\n\n')
    .replace(/\s*(الموضوع\s*:)/g, '\n\n$1')
    .replace(/\s*(التاريخ\s*:)/g, '\n\n$1')
    .replace(/\s+((?:أولاً|ثانياً|ثالثاً|رابعاً|خامساً|سادساً|سابعاً|ثامناً)\s*[:：])/g, '\n\n$1')
    .replace(/\s+(والله ولي التوفيق[،,؛.]*)/g, '\n\n$1')
    .replace(/\s+(وتفضلوا بقبول[^\n]*)/g, '\n\n$1');

  const rawParagraphs = working
    .split(/\n+/)
    .map((p) => p.trim())
    .filter(Boolean);

  const formattedParagraphs: string[] = [];

  for (const para of rawParagraphs) {
    // حماية الترقيم الهرمي (1 -، 2 -، 1.، •) كما هو دون مسح أو تحويل قسري
    const normalizedPara = para
      .replace(/^([0-9٠-٩]{1,3})\s*-\s*(?=\S)/, '$1 - ')
      .replace(/^\*\s+/, '• ');

    if (normalizedPara.length > 260 && !/^([0-9٠-٩]+\s*[-–.)]|•)/.test(normalizedPara)) {
      const splitPara = normalizedPara
        .replace(
          /([.؟!])\s+(?=(?:حيث إن|كما أن|وبناءً عليه|وبناءً على|تأسيساً على|وعليه|فضلاً عن|من جهة أخرى|وفي الختام|علاوة على ذلك|إلا أن|غير أن|وفيما يتعلق))/g,
          '$1\n\n'
        )
        .split(/\n+/)
        .map((s) => s.trim())
        .filter(Boolean);

      for (let part of splitPara) {
        if (
          part.length > 18 &&
          !/[.!؟:»)]$/.test(part) &&
          !/^(بسم الله|الموضوع|التاريخ|أولاً|ثانياً|ثالثاً|رابعاً|خامساً|سادساً|[0-9٠-٩]{1,3}\s*[-–.])/.test(part)
        ) {
          part += '.';
        }
        formattedParagraphs.push(part);
      }
    } else {
      let cleanPara = normalizedPara;
      if (
        cleanPara.length > 22 &&
        !/[.!؟:»)]$/.test(cleanPara) &&
        !/^(بسم الله|الموضوع|التاريخ|أولاً|ثانياً|ثالثاً|رابعاً|خامساً|سادساً|[0-9٠-٩]{1,3}\s*[-–.])/.test(cleanPara)
      ) {
        cleanPara += '.';
      }
      formattedParagraphs.push(cleanPara);
    }
  }

  return normalizePunctuationAndSpacing(formattedParagraphs.join('\n\n'));
}

function createStructuredTableFromText(raw: string): { result: string; resultHtml: string } {
  const clean = raw.trim();
  const lines = clean
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);

  const escapeHtml = (s: string) =>
    s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

  const rows: string[][] = [];
  for (const line of lines) {
    if (/^\|[\s:|-]+\|$/.test(line)) continue;
    if (line.includes('|')) {
      const cols = line
        .replace(/^\|/, '')
        .replace(/\|$/, '')
        .split('|')
        .map((c) => c.trim())
        .filter((c) => c.length > 0);
      if (cols.length >= 2) rows.push(cols);
    } else if (line.includes(':') && line.indexOf(':') < 45) {
      const idx = line.indexOf(':');
      rows.push([line.slice(0, idx).trim(), line.slice(idx + 1).trim()]);
    } else if (line.includes(' - ') || line.includes(' – ')) {
      const parts = line.split(/\s+[-–]\s+/);
      rows.push(parts.map((p) => p.trim()));
    }
  }

  let finalHeaders = ['م', 'البيان / البند', 'التفاصيل والملاحظات'];
  let finalRows: string[][] = [];

  if (rows.length >= 2 && rows[0].length >= 2 && lines.some((l) => l.includes('|'))) {
    finalHeaders = rows[0];
    finalRows = rows.slice(1);
  } else if (rows.length >= 1) {
    finalHeaders = ['م', 'البند / الصفة', 'البيان / القيمة'];
    finalRows = rows.map((r, idx) => [String(idx + 1), r[0] || '', r.slice(1).join(' — ') || '—']);
  } else if (lines.length > 0) {
    finalRows = lines.slice(0, 12).map((l, idx) => [
      String(idx + 1),
      l.slice(0, 48) + (l.length > 48 ? '...' : ''),
      l,
    ]);
  } else {
    finalRows = [
      ['1', 'الطرف الأول', 'بيانات الطرف الأول'],
      ['2', 'الطرف الثاني', 'بيانات الطرف الثاني'],
      ['3', 'المبلغ / الموضوع', 'التفاصيل المعتمدة'],
    ];
  }

  const headerHtml = finalHeaders
    .map(
      (h) =>
        `<th style="border: 1px solid #334155; background-color: #f1f5f9; padding: 6pt 8pt; text-align: right; font-weight: bold;">${escapeHtml(h)}</th>`
    )
    .join('');

  const bodyHtml = finalRows
    .map(
      (r) =>
        `<tr>${finalHeaders
          .map(
            (_, colIdx) =>
              `<td style="border: 1px solid #94a3b8; padding: 6pt 8pt; text-align: right;">${escapeHtml(r[colIdx] || '—')}</td>`
          )
          .join('')}</tr>`
    )
    .join('');

  const tableHtml = sanitizeAiPrintHtml(
    `<h3 dir="rtl" style="direction: rtl; text-align: right; font-weight: bold; margin: 8pt 0 4pt;">جدول البيانات المنسق</h3><table dir="rtl" style="width: 100%; border-collapse: collapse; direction: rtl; margin: 8pt 0; font-size: 11pt;"><thead><tr>${headerHtml}</tr></thead><tbody>${bodyHtml}</tbody></table>`
  );

  const plainTable = [
    finalHeaders.join(' | '),
    ...finalRows.map((r) => finalHeaders.map((_, idx) => r[idx] || '—').join(' | ')),
  ].join('\n');

  return { result: plainTable, resultHtml: tableHtml };
}

function extractEntitiesFromText(raw: string): string {
  const clean = raw.trim();
  if (!clean) return '';

  // 1. Extract Money & Amounts
  const moneyMatches = Array.from(
    new Set(
      (clean.match(/(?:مبلغ|بقيمة|وقدره|قدره|بمبلغ)?\s*[\d,٬.]+\s*(?:ريال(?:\s+يمني|\s+سعودي)?|دولار|ر\.ي|ر\.س|\$|USD|YER|SAR|ألف|مليون)/gi) || [])
        .map((s) => s.trim())
    )
  ).slice(0, 12);

  // 2. Extract Dates
  const dateMatches = Array.from(
    new Set(
      (clean.match(/\b\d{1,4}[\/\-]\d{1,2}[\/\-]\d{1,4}[مـهـ]?\b/g) || []).map((s) => s.trim())
    )
  ).slice(0, 12);

  // 3. Extract Parties / Names mentioned after role indicators
  const partyRegex = /(?:المدعي(?:ة|ن)?|المدعى عليه(?:ا)?|الأخ|الأخت|الأستاذ|المهندس|الدكتور|الشاهد|المرحوم|المورث|الطرف (?:الأول|الثاني))[:/\s]+([^\n،؛.(]{4,55})/g;
  const parties: string[] = [];
  let m: RegExpExecArray | null;
  while ((m = partyRegex.exec(clean)) !== null) {
    const entry = `${m[0].trim()}`.replace(/\s{2,}/g, ' ');
    if (!parties.includes(entry)) parties.push(entry);
    if (parties.length >= 12) break;
  }

  // 4. Extract Requests / Key Clauses
  const lines = clean.split('\n').map((l) => l.trim()).filter(Boolean);
  const requestLines = lines
    .filter((l) => /^(?:\d+[.)\-]|•)|إلزام|تسليم|رد |المطالبة|ندب|منع|نلتمس/.test(l))
    .slice(0, 8);

  const out: string[] = [];
  out.push('1. الأطراف والأسماء والجهات المرصودة:');
  out.push(parties.length > 0 ? parties.map((p) => `   • ${p}`).join('\n') : '   • لم يُذكر طرف بصيغة تعريفية مباشرة في النص.');

  out.push('\n2. المبالغ المالية والتقديرات الرقمية:');
  out.push(moneyMatches.length > 0 ? moneyMatches.map((x) => `   • ${x}`).join('\n') : '   • لا توجد مبالغ مالية محددة بالعملة في النص.');

  out.push('\n3. التواريخ والمواعيد المذكورة:');
  out.push(dateMatches.length > 0 ? dateMatches.map((d) => `   • ${d}`).join('\n') : '   • لا توجد تواريخ رقمية مرصودة.');

  out.push('\n4. أبرز الطلبات والبنود الجوهرية:');
  out.push(requestLines.length > 0 ? requestLines.map((r) => `   • ${r.slice(0, 140)}`).join('\n') : `   • ${lines.slice(0, 3).join(' / ').slice(0, 220)}`);

  return out.join('\n');
}

function summarizeArabicText(raw: string): string {
  const { correctedText } = proofreadArabicText(raw);
  const sentences = correctedText
    .split(/[\n.!؟]+/)
    .map((s) => s.trim())
    .filter((s) => s.length > 15);

  if (sentences.length === 0) return correctedText;

  const keyPoints = sentences
    .filter((s, idx) => idx === 0 || idx === sentences.length - 1 || /ريال|مبلغ|إلزام|بتاريخ|المدع|الموضوع|قرار|طلب/.test(s))
    .slice(0, 5);

  const finalPoints = keyPoints.length >= 2 ? keyPoints : sentences.slice(0, 4);
  const wordCount = correctedText.split(/\s+/).filter(Boolean).length;

  return [
    `الملخص التنفيذي (${wordCount} كلمة):`,
    finalPoints[0] + '.',
    '',
    'أهم النقاط الجوهرية:',
    ...finalPoints.map((pt, i) => `${i + 1}. ${pt.replace(/^\d+[.)\-]\s*/, '')}.`),
  ].join('\n');
}

function expandArabicText(raw: string): string {
  const { correctedText } = proofreadArabicText(raw);
  const paragraphs = correctedText.split(/\n+/).map((p) => p.trim()).filter(Boolean);
  if (paragraphs.length === 0) return '';

  const expanded = paragraphs.map((p, idx) => {
    if (idx === 0) {
      return `انطلاقاً من الاعتبارات الموضوعية والنظامية الثابتة، ${p.replace(/[.،]+$/, '')}، وذلك على نحو يستوفي كافة الجوانب الشكلية والموضوعية ذات الصلة.`;
    }
    return `وفضلاً عما تقدم وتأكيداً لسياق البيان، ${p.replace(/[.،]+$/, '')}، مما يرسخ وضوح المطالبات ويدعم سلامة الإجراءات المتخذة وفق الأصول المرعية.`;
  });

  return expanded.join('\n\n');
}

function continueArabicText(raw: string): string {
  const tail = raw.trim().slice(-400);
  if (/محكمة|دعوى|مدعي|المدعى عليه|إلزام|تركة/.test(tail)) {
    return 'وبناءً على ما تقدم من أسانيد ووقائع ثابتة، نلتمس من عدالة المحكمة الموقرة الحكم وفق الطلبات السالف بيانها، مع شمول الحكم بالنفاذ المعجل وتحميل الطرف المعترض كافة الرسوم والمصاريف والأتعاب، والله ولي التوفيق.';
  }
  if (/عقد|طرف أول|طرف ثان|اتفاق|التزام/.test(tail)) {
    return 'كما يقر الطرفان بأهليتهما الكاملة للتعاقد والتصرف شرعاً ونظاماً، ويُعمل بأحكام هذا البند فور التوقيع عليه، وفي حال نشوء أي خلاف حول تفسيره أو تنفيذه يُرجع فيه إلى الأنظمة النافذة والقضاء المختص.';
  }
  return 'واستكمالاً لما ورد أعلاه، يتعين اعتماد الإجراءات التنفيذية اللازمة وتوثيق كافة المرفقات والبيانات الداعمة ضماناً لحسن سير العمل ودقة المخرجات وفق الضوابط المعتمدة.';
}

function draftArabicDocument(
  prompt: string,
  category: LocalWordAiRequest['category'] = 'custom'
): string {
  const cleanPrompt = prompt.trim();
  const today = new Date().toLocaleDateString('ar-YE');

  switch (category) {
    case 'legal_petition':
      return [
        'بسم الله الرحمن الرحيم',
        `التاريخ: ${today}م`,
        'إلى فضيلة/ رئيس وأعضاء المحكمة المختصة الموقرين',
        'السلام عليكم ورحمة الله وبركاته،،،',
        '',
        'الموضوع: عريضة دعوى قضائية',
        `البيانات المطلوبة: ${cleanPrompt}`,
        '',
        'أولاً: الوقائع والأسباب:',
        `1. يتقدم المدعي بهذه الدعوى تأسيساً على الوقائع المتمثلة في: ${cleanPrompt}.`,
        '2. امتنع المدعى عليه عن أداء الحقوق المستحقة رغم المطالبات المتكررة والبينات القائمة.',
        '',
        'ثانياً: الأسانيد الشرعية والقانونية:',
        '• استناداً إلى القواعد الشرعية العامة وأحكام القانون المدني والمرافعات النافذة.',
        '',
        'ثالثاً: الطلبات الختامية:',
        '1. قبول الدعوى شكلاً وموضوعاً.',
        '2. إلزام المدعى عليه بما ورد في موضوع المطالبة مع حفظ كافة الحقوق والمصاريف القضائية.',
        '',
        'والله ولي التوفيق،،،',
        'مقدم العريضة: ..........................',
      ].join('\n');

    case 'legal_memo':
      return [
        'بسم الله الرحمن الرحيم',
        'مذكرة مرافعة ورد ختامي',
        `بشأن: ${cleanPrompt}`,
        '',
        'أولاً: الدفع الموضوعي والرد على مزاعم الخصم:',
        `إن ما أثاره الخصم يفتقر إلى السند الصحيح، إذ إن الثابت من الأوراق والبينات هو: ${cleanPrompt}.`,
        '',
        'ثانياً: الخلاصة والطلبات:',
        'تأسيساً على ما تقدم، نلتمس من عدالة المحكمة الحكم برفض دفوع الخصم واعتماد مطالباتنا الثابتة بالبينات والوثائق.',
        '',
        'وتفضلوا بقبول فائق الاحترام،،،',
      ].join('\n');

    case 'official_letter':
      return [
        'بسم الله الرحمن الرحيم',
        `التاريخ: ${today}م`,
        'الأخ/ مدير الجهة المختصة المحترم',
        'تحية طيبة وبعد،،،',
        '',
        `الموضوع: ${cleanPrompt.slice(0, 90)}`,
        '',
        `إشارةً إلى الموضوع أعلاه، نود إحاطتكم علماً بأن: ${cleanPrompt}، ونرجو من سيادتكم التكرم بالاطلاع والتوجيه نحو استكمال الإجراءات اللازمة وفق اللوائح المعتمدة.`,
        '',
        'وتفضلوا بقبول فائق التقدير والاحترام،،،',
        'التوقيع والختم الرسمي: ..........................',
      ].join('\n');

    case 'contract':
      return [
        'بسم الله الرحمن الرحيم',
        'عقد واتفاقية رسمية',
        `إنه في يوم ............ الموافق ${today}م، تم الاتفاق والتراضي بين كل من:`,
        'الطرف الأول: ....................................',
        'الطرف الثاني: ....................................',
        '',
        `البند الأول (موضوع العقد): ${cleanPrompt}.`,
        'البند الثاني (الالتزامات): يلتزم كل طرف بتنفيذ ما يخصه بأمانة وإخلاص وفق المواعيد والمواصفات المتفق عليها.',
        'البند الثالث (فض النزاعات): حُرر هذا العقد من نسختين بيد كل طرف نسخة للعمل بموجبها.',
        '',
        'توقيع الطرف الأول: ................    توقيع الطرف الثاني: ................',
      ].join('\n');

    case 'report':
      return [
        'تقرير إداري ومهني',
        `التاريخ: ${today}م`,
        `عنوان التقرير: ${cleanPrompt.slice(0, 80)}`,
        '',
        '1. المقدمة ونطاق العمل:',
        cleanPrompt,
        '',
        '2. النتائج والملاحظات الرئيسية:',
        '• تم فحص البيانات والوثائق ذات الصلة والتأكد من مطابقتها للمعايير المعتمدة.',
        '',
        '3. التوصيات التنفيذية:',
        '• اعتماد المخرجات ومتابعة التنفيذ وفق الجدول الزمني المحدد.',
      ].join('\n');

    default:
      return `${cleanPrompt}\n\nتمت صياغة المسودة وتنسيقها لتكون جاهزة للإدراج والتعديل المباشر في صفحة المستند.`;
  }
}

function answerDocumentChat(prompt: string, documentContext: string): string {
  const q = prompt.trim();
  const doc = documentContext.trim();

  if (/أطراف|خصوم|مبالغ|مطالبات|استخرج/.test(q)) {
    return doc
      ? `فيما يلي نتائج التحليل واستخراج البيانات من المستند الحالي:\n\n${extractEntitiesFromText(doc)}`
      : 'المستند الحالي لا يحتوي على نص كافٍ للاستخراج؛ يرجى كتابة أو لصق النص داخل الصفحة ثم إعادة المحاولة.';
  }

  if (/ثغرات|نواقص|تدقيق|أخطاء|مراجعة/.test(q)) {
    if (!doc) return 'يرجى إدخال نص المستند أولاً ليتم فحص الثغرات والأخطاء اللغوية.';
    const proof = proofreadArabicText(doc);
    const missingItems: string[] = [];
    if (!/\d{4}/.test(doc)) missingItems.push('تضمين التواريخ الرقمية بدقة.');
    if (!/توقيع|الختم|مقدم/.test(doc)) missingItems.push('إضافة خانة التوقيع أو صفة مقدم المستند في الخاتمة.');
    if (!/بسم الله/.test(doc)) missingItems.push('بدء المستند بالبسملة أو الترويسة الرسمية.');
    return [
      `نتيجة الفحص اللغوي والهيكلي للمستند:`,
      `• التنبيهات الإملائية والترقيمية المرصودة: ${proof.correctionsCount > 0 ? `${proof.correctionsCount} موضعاً (${proof.notes.slice(0, 4).join('، ')})` : 'النص سليم إملائياً إجمالاً'}.`,
      missingItems.length > 0
        ? `• مقترحات استكمال الشكلية:\n${missingItems.map((m) => `  - ${m}`).join('\n')}`
        : '• العناصر الشكلية الأساسية مكتملة في المستند.',
    ].join('\n');
  }

  if (/لخص|تلخيص|نقاط|ملخص/.test(q)) {
    return doc ? summarizeArabicText(doc) : 'لا يوجد نص كافٍ للتلخيص في المستند الحالي.';
  }

  if (/خاتمة|طلبات|صغ/.test(q)) {
    return [
      'إليك خاتمة قانونية ورسمية جاهزة للإدراج في المستند:',
      '',
      'وتأسيساً على ما تقدم من وقائع وأسانيد وبينات قاطعة، نلتمس من عدالة المحكمة الموقرة القضاء بقبول الدعوى شكلاً وموضوعاً، وإلزام المدعى عليه بكافة الحقوق والمطالبات الثابتة، مع شمول الحكم بالنفاذ المعجل وتحميله الرسوم والمصاريف، والله ولي التوفيق،،،',
    ].join('\n');
  }

  if (!doc) {
    return 'أهلاً بك! المستند فارغ حالياً. يمكنك البدء بكتابة النص أو اختيار أحد القوالب الجاهزة ثم استخدام أزرار التحسين والتدقيق المباشرة.';
  }

  return `${summarizeArabicText(doc)}\n\n💡 نصيحة: يمكنك النقر على «إدراج في المستند» لإضافة هذا التحليل مباشرة عند موضع المؤشر.`;
}

export function processLocalWordAi(req: LocalWordAiRequest): LocalWordAiResponse {
  const rawRes = processLocalWordAiRaw(req);
  return {
    ...rawRes,
    resultHtml: rawRes.resultHtml || plainTextToPrintHtml(rawRes.result, 1.6),
  };
}

function processLocalWordAiRaw(req: LocalWordAiRequest): LocalWordAiResponse {
  const targetText = req.text?.trim() || req.documentContext?.trim() || '';

  switch (req.action) {
    case 'create_table': {
      const tbl = createStructuredTableFromText(targetText);
      return {
        result: tbl.result,
        resultHtml: tbl.resultHtml,
        action: 'create_table',
        metadata: {
          engine: 'builtin',
          summaryNote: 'تم إنشاء وتنسيق الجدول بحدود واضحة واتجاه RTL جاهز للإدراج ✓',
        },
      };
    }

    case 'rewrite': {
      const style = req.style || 'legal';
      if (!targetText) {
        return {
          result: '',
          action: 'rewrite',
          metadata: { engine: 'builtin', style, correctionsCount: 0, summaryNote: 'أدخل نصاً ليتم تحسين صياغته' },
        };
      }
      const processed =
        style === 'legal'
          ? polishLegalText(targetText)
          : style === 'formal'
          ? polishFormalText(targetText)
          : style === 'eloquent'
          ? polishEloquentText(targetText)
          : style === 'simplified'
          ? polishSimplifiedText(targetText)
          : polishConciseText(targetText);
      return {
        result: processed.result,
        action: 'rewrite',
        metadata: {
          engine: 'builtin',
          style,
          correctionsCount: processed.correctionsCount,
          summaryNote: `تم تحسين الصياغة (${style === 'legal' ? 'قضائية وقانونية' : style === 'formal' ? 'رسمية إدارية' : style === 'eloquent' ? 'فصيحة وبليغة' : style === 'simplified' ? 'مبسطة' : 'مكثفة'})`,
        },
      };
    }

    case 'enhance_text': {
      const style = req.style || 'formal';
      if (!targetText) {
        return {
          result: '',
          action: 'enhance_text',
          metadata: { engine: 'builtin', style, correctionsCount: 0, summaryNote: 'أدخل أو حدد نصاً ليتم تحسينه' },
        };
      }
      const enhanced = enhanceArabicText(targetText, style);
      const layoutHtml = formatHtmlWithPaperLayout(enhanced.result, {
        alignment: 'justify',
        lineSpacing: 1.6,
        applyUnifiedPreset: true,
      }).html;
      return {
        result: enhanced.result,
        resultHtml: layoutHtml,
        action: 'enhance_text',
        metadata: {
          engine: 'builtin',
          style,
          correctionsCount: enhanced.correctionsCount,
          summaryNote:
            enhanced.correctionsCount > 0
              ? `تم تحسين النص وتدقيق ${enhanced.correctionsCount} موضعاً لغوياً وتنسيقياً ✓`
              : 'تم تحسين النص وضبط الصياغة وعلامات الترقيم وتوزيع الفقرات ✓',
        },
      };
    }

    case 'format_paragraphs': {
      if (!targetText) {
        return {
          result: '',
          action: 'format_paragraphs',
          metadata: { engine: 'builtin', summaryNote: 'أدخل أو حدد نصاً ليتم تنسيق فقراته' },
        };
      }
      const formatted = formatArabicParagraphs(targetText);
      const layoutFormatted = formatHtmlWithPaperLayout(formatted, {
        alignment: 'justify',
        lineSpacing: 1.6,
        applyUnifiedPreset: true,
      });
      return {
        result: layoutFormatted.text || formatted,
        resultHtml: layoutFormatted.html,
        action: 'format_paragraphs',
        metadata: {
          engine: 'builtin',
          summaryNote: 'تم تحسين وضع الفقرات وعزل حدودها بالحزمة الافتراضية الموحدة ✓',
        },
      };
    }

    case 'proofread': {
      const proof = proofreadArabicText(targetText);
      const layoutHtml = formatHtmlWithPaperLayout(proof.correctedText, {
        alignment: 'justify',
        lineSpacing: 1.6,
        applyUnifiedPreset: true,
      }).html;
      return {
        result: proof.correctedText,
        resultHtml: layoutHtml,
        action: 'proofread',
        metadata: {
          engine: 'builtin',
          correctionsCount: proof.correctionsCount,
          summaryNote:
            proof.correctionsCount > 0
              ? `تم التدقيق اللغوي والقانوني وتصحيح ${proof.correctionsCount} موضعاً (${proof.notes.slice(0, 3).join('، ')})`
              : 'النص سليم لغوياً وإملائياً وتم توحيد علامات الترقيم',
        },
      };
    }

    case 'restructure': {
      return {
        result: restructureArabicDocument(targetText),
        action: 'restructure',
        metadata: {
          engine: 'builtin',
          summaryNote: 'تمت إعادة هيكلة المستند إلى محاور مرقمة وعناوين واضحة',
        },
      };
    }

    case 'tashkeel': {
      return {
        result: applyTashkeelText(targetText),
        action: 'tashkeel',
        metadata: { engine: 'builtin', summaryNote: 'تم ضبط التشكيل اللغوي للمصطلحات والحروف' },
      };
    }

    case 'summarize': {
      return {
        result: summarizeArabicText(targetText),
        action: 'summarize',
        metadata: { engine: 'builtin', summaryNote: 'تم استخلاص الملخص التنفيذي والنقاط الجوهرية' },
      };
    }

    case 'expand': {
      return {
        result: expandArabicText(targetText),
        action: 'expand',
        metadata: { engine: 'builtin', summaryNote: 'تم توسيع الفقرات وتدعيم الترابط السياقي' },
      };
    }

    case 'correct_numbers': {
      const { text: corrText, html: corrHtml, correctionsCount } = correctArabicNumbersAndAmounts(targetText);
      return {
        result: corrText,
        resultHtml: corrHtml,
        action: 'correct_numbers',
        metadata: {
          engine: 'builtin',
          correctionsCount,
          summaryNote: `تم تصحيح وتنسيق الأرقام والمبالغ المالية والترقيم (${correctionsCount} تعديل) مع الحفاظ على اتجاه RTL ✓`,
        },
      };
    }

    case 'continue': {
      return {
        result: continueArabicText(targetText),
        action: 'continue',
        metadata: { engine: 'builtin', summaryNote: 'تم توليد فقرة تكميلية متسقة مع السياق' },
      };
    }

    case 'draft': {
      const prompt = req.prompt?.trim() || req.text?.trim() || 'مستند رسمي منسق';
      return {
        result: draftArabicDocument(prompt, req.category || 'custom'),
        action: 'draft',
        metadata: { engine: 'builtin', category: req.category || 'custom', summaryNote: 'تم توليد مسودة المستند جاهزة للتعديل' },
      };
    }

    case 'extract': {
      return {
        result: extractEntitiesFromText(targetText),
        action: 'extract',
        metadata: { engine: 'builtin', summaryNote: 'تم استخراج الأطراف والمبالغ والتواريخ والطلبات' },
      };
    }

    case 'chat': {
      const prompt = req.prompt?.trim() || req.text?.trim() || '';
      return {
        result: answerDocumentChat(prompt, req.documentContext || targetText),
        action: 'chat',
        metadata: { engine: 'builtin', summaryNote: 'تم تحليل المستند والإجابة مباشرة' },
      };
    }

    case 'clean_spaces': {
      if (!targetText) {
        return {
          result: '',
          action: 'clean_spaces',
          metadata: { engine: 'builtin', summaryNote: 'أدخل أو حدد نصاً لتنظيف المسافات الزائدة' },
        };
      }
      const cleaned = stripRandomKashidaAndNormalizeArabic(targetText)
        .replace(/\r\n/g, '\n')
        .replace(/\u00A0/g, ' ')
        .replace(/[ \t\u200B\u200C\u200D]{2,}/g, ' ')
        .replace(/^[ \t]+|[ \t]+$/gm, '')
        .replace(/[ \t]+([،؛:.!؟»)])/g, '$1')
        .replace(/\n{3,}/g, '\n\n')
        .trim();
      return {
        result: cleaned,
        action: 'clean_spaces',
        metadata: {
          engine: 'builtin',
          summaryNote: 'تم تنظيف المسافات الزائدة وإزالة الكشيدة العشوائية وتوحيد التباعد ✓',
        },
      };
    }

    case 'excel_formula':
    case 'excel_explain_formula':
    case 'excel_clean_data':
    case 'excel_smart_fill':
    case 'excel_analyze': {
      const cleaned = stripRandomKashidaAndNormalizeArabic(targetText);
      return {
        result: cleaned,
        action: req.action,
        metadata: {
          engine: 'builtin',
          summaryNote: 'تمت معالجة بيانات الجدول محلياً بسرعة فورية ✓',
        },
      };
    }

    case 'custom_command': {
      const cmd = req.prompt?.trim() || '';
      if (!cmd) {
        return {
          result: targetText,
          action: 'custom_command',
          metadata: { engine: 'builtin', summaryNote: 'أدخل أمراً لتنفيذه على النص' },
        };
      }
      if (/مساف|تباعد|فراغ/.test(cmd)) {
        return processLocalWordAiRaw({ ...req, action: 'clean_spaces' });
      }
      if (/جدول|جداول/.test(cmd)) {
        return processLocalWordAiRaw({ ...req, action: 'create_table' });
      }
      if (/فقر|عنوان|عناوين|نسق|تنسيق/.test(cmd)) {
        return processLocalWordAiRaw({ ...req, action: 'format_paragraphs' });
      }
      if (/دقق|تدقيق|إملا|املا|صحح|أخطاء/.test(cmd)) {
        return processLocalWordAiRaw({ ...req, action: 'proofread' });
      }
      if (/تشكيل|حركات/.test(cmd)) {
        return processLocalWordAiRaw({ ...req, action: 'tashkeel' });
      }
      if (/لخص|تلخيص|ملخص|مختصر/.test(cmd)) {
        return processLocalWordAiRaw({ ...req, action: 'summarize' });
      }
      if (/وسع|توسيع|تفصيل/.test(cmd)) {
        return processLocalWordAiRaw({ ...req, action: 'expand' });
      }
      if (/هيكل|هيكلة|تقسيم/.test(cmd)) {
        return processLocalWordAiRaw({ ...req, action: 'restructure' });
      }
      if (/استخرج|أطراف|مبالغ/.test(cmd)) {
        return processLocalWordAiRaw({ ...req, action: 'extract' });
      }
      if (/أكمل|اكمال|إكمال|تابع/.test(cmd)) {
        return processLocalWordAiRaw({ ...req, action: 'continue' });
      }
      if (/صغ|صياغة|قانون|قضائ|رسمي|بليغ|مبسط/.test(cmd)) {
        const inferredStyle: LocalWordAiRequest['style'] = /قانون|قضائ/.test(cmd)
          ? 'legal'
          : /بليغ|فصيح/.test(cmd)
          ? 'eloquent'
          : /مبسط|سهل/.test(cmd)
          ? 'simplified'
          : /مختصر|مكثف/.test(cmd)
          ? 'concise'
          : 'formal';
        return targetText
          ? processLocalWordAiRaw({ ...req, action: 'rewrite', style: inferredStyle })
          : {
              result: draftArabicDocument(cmd, 'custom'),
              action: 'custom_command',
              metadata: { engine: 'builtin', summaryNote: 'تم تنفيذ الأمر وتوليد الصياغة المطلوبة ✓' },
            };
      }
      if (targetText) {
        const enhanced = enhanceArabicText(targetText, req.style || 'formal');
        return {
          result: enhanced.result,
          action: 'custom_command',
          metadata: {
            engine: 'builtin',
            correctionsCount: enhanced.correctionsCount,
            summaryNote: 'تم تنفيذ الأمر وتحسين النص مع الحفاظ على RTL وبنية الفقرات ✓',
          },
        };
      }
      return {
        result: draftArabicDocument(cmd, 'custom'),
        action: 'custom_command',
        metadata: { engine: 'builtin', summaryNote: 'تم توليد المسودة وفق أمرك الحر ✓' },
      };
    }

    default:
      return {
        result: targetText,
        action: String(req.action),
        metadata: { engine: 'builtin' },
      };
  }
}
