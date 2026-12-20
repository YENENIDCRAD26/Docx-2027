import React, { useState, useRef, useEffect, useMemo } from 'react';
import {
  Bold,
  Italic,
  Underline,
  Strikethrough,
  Subscript,
  Superscript,
  List,
  ListOrdered,
  Indent,
  Outdent,
  Paintbrush,
  Eraser,
  Highlighter,
  PaintBucket,
  Type,
  Sparkles,
  Palette,
  ChevronDown,
  Check,
  CheckSquare,
  Square,
  Scissors,
  Copy,
  Clipboard,
  Undo2,
  Redo2,
  Search,
  Table as TableIcon,
  BookmarkPlus,
  ArrowRightLeft,
  X,
  FilePlus,
  Quote,
  Heading1,
  Heading2,
  Heading3,
  Clock,
  SpellCheck,
  BookOpen,
  Trash2
} from 'lucide-react';
import { WordDocumentState } from '../../types';
import { 
  clearFormattingInParagraphs, 
  applyWordParagraphAlignment, 
  getActiveParagraphAlignment, 
  WordAlignmentType, 
  KashidaLevel,
  LineFitMode,
  LineFitPreset,
  LineFitScope,
  applyA4LineFitToEditor,
  getActiveBlockLineFitState,
  isArabicTextPresent,
  snapRangeToWholeWordBoundaries,
  cleanupExtraWhitespaceInWord,
  hasActiveWordTextSelection,
  WhitespaceCleanupMode
} from '../../utils/formattingUtils';
import { AlignmentRibbon } from './AlignmentRibbon';
import {
  calculateUnifiedPaperDimensionsAndScale,
  calculateUnifiedDocumentPagesWithMeta,
  resolveWordDocumentMetrics,
  reassembleLinkedDocumentHtml,
  MANUAL_PAGE_BREAK_HTML,
  ensureDocumentFontsLoaded,
} from '../../utils/paperDimensions';
import { isHandwritingFontFamily } from '../../utils/excelCalculations';
import { normalizeEditorListsDirection, stripSpellcheckMarkupFromHtml } from '../../utils/wordHtmlNormalizer';
import {
  getUserDictionaryWords,
  addWordToDictionary,
  removeWordFromDictionary,
  clearUserDictionary,
} from '../../utils/spellChecker';
import {
  RecentFontEntry,
  buildRecentFontKey,
  loadRecentFonts,
  recordRecentFontUsage,
  RECENT_FONTS_UPDATED_EVENT,
  normalizeFontPrimaryName,
} from '../../utils/recentFonts';

export const FONT_GROUPS = [
  {
    category: '⚖️ الخطوط الرسمية والقضائية والتراثية (النسخ، الرقعة، الديواني)',
    fonts: [
      { name: 'النسخ الأصيل الأميري — عادي (Amiri)', shortName: 'الأميري (النسخ الرسمي)', value: "'Amiri', serif", sample: 'بسم الله الرحمن الرحيم — عريضة دعوى', weight: '400', tag: 'نسخ رسمي' },
      { name: 'النسخ الأصيل الأميري — عريض (Amiri Bold)', shortName: 'الأميري عريض', value: "'Amiri', serif", sample: 'محكمة القفر الابتدائية — حكم قضائي', weight: '700', tag: 'عناوين رسمية' },
      { name: 'نسخ طباعي واضح (Noto Naskh Arabic)', shortName: 'نسخ نوتو الرسمي', value: "'Noto Naskh Arabic', serif", sample: 'نص قانوني واضح ومتوازن التشكيل', weight: '400', tag: 'نسخ طباعي' },
      { name: 'نسخ طباعي متوسط السماكة (Noto Naskh Medium)', shortName: 'نسخ نوتو متوسط', value: "'Noto Naskh Arabic', serif", sample: 'ثانياً: في التكييف القانوني للنزاع', weight: '500', tag: 'متوسط 500' },
      { name: 'النسخ العربي التقليدي (Traditional Arabic)', shortName: 'النسخ التقليدي', value: "'Traditional Arabic', 'Amiri', serif", sample: 'المادة (172) من قانون المرافعات', weight: '400', tag: 'معتمد رسمي' },
      { name: 'الرقعة الرسمية الحرة (Aref Ruqaa)', shortName: 'خط الرقعة', value: "'Aref Ruqaa', serif", sample: 'والله ولي التوفيق،،، التوقيع المعتمد', weight: '400', tag: 'رقعة' },
      { name: 'رقعة الحبر السائل (Aref Ruqaa Ink)', shortName: 'رقعة الحبر', value: "'Aref Ruqaa Ink', 'Aref Ruqaa', serif", sample: 'مذكرة ومخطوطة بحبر القصبة', weight: '400', tag: 'رقعة حبر' },
      { name: 'الخط الديواني الرسمي (Lateef)', shortName: 'الخط الديواني', value: "'Lateef', cursive, serif", sample: 'ديوان المظالم والمراسلات الرسمية', weight: '400', tag: 'ديواني' },
      { name: 'الديواني الجلي (Rakkas)', shortName: 'الديواني الجلي', value: "'Rakkas', 'Lateef', cursive", sample: 'شعار الديوان والبسملة الرسمية', weight: '700', tag: 'ديواني جلي' },
      { name: 'شهرزاد المحقق للتشكيل (Scheherazade New)', shortName: 'شهرزاد المحقق', value: "'Scheherazade New', serif", sample: 'بِسْمِ اللَّهِ الرَّحْمَٰنِ الرَّحِيمِ', weight: '400', tag: 'تشكيل كامل' },
    ]
  },
  {
    category: '✍️ الخطوط اليدوية الحقيقية (كتابة طبيعية بالقلم والحبر)',
    isHandwritingSection: true,
    fonts: [
      { name: 'خط القلم اليومي الطبيعي — عادي (Playpen Sans Arabic)', shortName: 'قلم يومي حُر', value: "'Playpen Sans Arabic', 'Caveat', cursive", sample: 'بِسْمِ اللَّهِ — كتابة يدوية طبيعية بالقلم', weight: '400', tag: 'قلم جاف' },
      { name: 'خط القلم اليومي الطبيعي — متوسط (Playpen Sans Arabic)', shortName: 'قلم يومي متوسط', value: "'Playpen Sans Arabic', 'Caveat', cursive", sample: 'ملاحظات يومية سريعة بخط اليد 2026', weight: '500', tag: 'قلم جل' },
      { name: 'خط القلم اليومي الطبيعي — عريض (Playpen Sans Arabic Bold)', shortName: 'قلم عريض حُر', value: "'Playpen Sans Arabic', 'Caveat', cursive", sample: 'عناوين وملاحظات بقلم حبر عريض', weight: '700', tag: 'حبر عريض' },
      { name: 'خط الرقعة اليدوي الحر (Aref Ruqaa)', shortName: 'رقعة يدوية حرة', value: "'Aref Ruqaa', 'Caveat', cursive, serif", sample: 'كتابة رقعة طبيعية انسيابية بالقلم', weight: '400', tag: 'رقعة حرة' },
      { name: 'خط رقعة الحبر السائل بالقصبة (Aref Ruqaa Ink)', shortName: 'رقعة الحبر السائل', value: "'Aref Ruqaa Ink', 'Aref Ruqaa', 'Caveat', cursive, serif", sample: 'توقيع ومخطوطة بحبر القصبة السائل', weight: '400', tag: 'حبر سائل' },
      { name: 'خط المفكرة السريعة المائل (Harmattan Pen)', shortName: 'مفكرة يدوية', value: "'Harmattan', 'Playpen Sans Arabic', cursive", sample: 'تدوين يومي سريع بانسيابية طبيعية', weight: '400', tag: 'ملاحظات' },
      { name: 'خط التوقيع الانسيابي الحر (Vibes Pen)', shortName: 'توقيع انسيابي حُر', value: "'Vibes', 'Playpen Sans Arabic', 'Caveat', cursive", sample: 'توقيع شخصي انسيابي حُر 2026', weight: '400', tag: 'توقيع حُر' },
      { name: 'خط القلم العفوي المرن (Lemonada Hand)', shortName: 'قلم عفوي ناعم', value: "'Lemonada', 'Playpen Sans Arabic', cursive", sample: 'ملاحظة ودية بقلم جل ناعم', weight: '400', tag: 'قلم ناعم' },
      { name: 'خط القصبة الحرة (Lateef Manuscript)', shortName: 'قصبة يدوية حرة', value: "'Lateef', 'Playpen Sans Arabic', cursive, serif", sample: 'رسالة أدبية بقلم القصبة التقليدي', weight: '400', tag: 'قصب حُر' },
      { name: 'خط النستعليق اليدوي الرشيق (Gulzar Ink)', shortName: 'نستعليق يدوي مائل', value: "'Gulzar', 'Noto Nastaliq Urdu', serif", sample: 'أَبيات وملاحظات مائلة بالحبر', weight: '400', tag: 'حبر مائل' },
      { name: 'خط الكراسة اليومي (Caveat — لاتيني وعربي)', shortName: 'Caveat (كراسة)', value: "'Caveat', 'Playpen Sans Arabic', cursive", sample: 'Daily Handwritten Notes — ملاحظات', weight: '400', tag: 'قلم جاف' },
      { name: 'خط القلم الجاف السريع (Reenie Beanie)', shortName: 'Reenie Beanie (سريع)', value: "'Reenie Beanie', 'Playpen Sans Arabic', cursive", sample: 'Quick Ballpoint Signature 2026', weight: '400', tag: 'قلم جاف' },
      { name: 'خط التوقيع الشخصي بالحبر (Homemade Apple)', shortName: 'Homemade Apple (توقيع)', value: "'Homemade Apple', 'Playpen Sans Arabic', cursive", sample: 'Authentic Ink Signature — توقيع', weight: '400', tag: 'توقيع شخصي' },
      { name: 'خط الملاحظات بالحبر السائل (Kalam Pen)', shortName: 'Kalam (حبر سائل)', value: "'Kalam', 'Playpen Sans Arabic', cursive", sample: 'Fast Ink Handwriting — تدوين', weight: '400', tag: 'حبر سائل' },
      { name: 'خط الدفتر الشخصي (Patrick Hand)', shortName: 'Patrick Hand (دفتر)', value: "'Patrick Hand', 'Playpen Sans Arabic', cursive", sample: 'Clean Notebook Pen — مفكرة', weight: '400', tag: 'مفكرة' },
      { name: 'خط القلم المائل التلقائي (Shadows Into Light)', shortName: 'Shadows Into Light', value: "'Shadows Into Light', 'Playpen Sans Arabic', cursive", sample: 'Natural Slanted Pen Notes', weight: '400', tag: 'مائل طبيعي' },
      { name: 'خط المخطوطة الحرة المائلة (Bad Script)', shortName: 'Bad Script (مائل)', value: "'Bad Script', 'Playpen Sans Arabic', cursive", sample: 'Fluid Personal Lettering 2026', weight: '400', tag: 'مخطوطة' },
    ]
  },
  {
    category: '✒️ الخطوط التقليدية والتراثية والمصحفية (عادي 400 ومتين 700)',
    fonts: [
      { name: 'الخط الأميري — عادي', shortName: 'الأميري عادي', value: "'Amiri', serif", sample: 'أبجد هوز الأميري', weight: '400' },
      { name: 'الخط الأميري — متين', shortName: 'الأميري متين', value: "'Amiri', serif", sample: 'أبجد هوز الأميري', weight: '700' },
      { name: 'خط الثلث — عادي', shortName: 'الثلث عادي', value: "'Aref Ruqaa', 'Amiri', serif", sample: 'أبجد هوز الثلث', weight: '400' },
      { name: 'خط الثلث — متين', shortName: 'الثلث متين', value: "'Aref Ruqaa', 'Amiri Quran', serif", sample: 'أبجد هوز الثلث', weight: '700' },
      { name: 'الخط الديواني — عادي', shortName: 'الديواني عادي', value: "'Lateef', 'Diwani Letter', cursive", sample: 'أبجد هوز الديواني', weight: '400' },
      { name: 'الخط الديواني — متين', shortName: 'الديواني متين', value: "'Rakkas', 'Lateef', cursive", sample: 'أبجد هوز الديواني', weight: '700' },
      { name: 'الخط الفارسي (نستعليق) — عادي', shortName: 'الفارسي عادي', value: "'Noto Nastaliq Urdu', 'Gulzar', serif", sample: 'أبجد هوز الفارسي', weight: '400' },
      { name: 'الخط الفارسي (نستعليق) — متين', shortName: 'الفارسي متين', value: "'Noto Nastaliq Urdu', 'Gulzar', serif", sample: 'أبجد هوز الفارسي', weight: '700' },
      { name: 'الخط المغربي — عادي', shortName: 'المغربي عادي', value: "'Katibeh', 'Scheherazade New', serif", sample: 'أبجد هوز المغربي', weight: '400' },
      { name: 'الخط المغربي — متين', shortName: 'المغربي متين', value: "'Katibeh', 'Scheherazade New', serif", sample: 'أبجد هوز المغربي', weight: '700' },
      { name: 'الخط العثماني (مصحف) — عادي', shortName: 'العثماني عادي', value: "'Amiri Quran', 'Scheherazade New', serif", sample: 'أبجد هوز العثماني', weight: '400' },
      { name: 'الخط العثماني (مصحف) — متين', shortName: 'العثماني متين', value: "'Scheherazade New', 'Amiri Quran', serif", sample: 'أبجد هوز العثماني', weight: '700' },
      { name: 'MCS Riqaa', shortName: 'MCS Riqaa', value: "'MCS Riqaa', 'Aref Ruqaa', serif", sample: 'أبجد هوز MCS Riqaa' },
      { name: 'FS_Riqaa', shortName: 'FS_Riqaa', value: "'FS_Riqaa', 'Aref Ruqaa', serif", sample: 'أبجد هوز FS_Riqaa' },
    ]
  },
  {
    category: '📜 خطوط العناوين والديباجة (واضح وعريض)',
    fonts: [
      { name: 'Arial', shortName: 'Arial', value: "Arial, sans-serif", sample: 'Office Pro 2026' },
      { name: 'Tahoma', shortName: 'Tahoma', value: "Tahoma, sans-serif", sample: 'Office Pro 2026' },
      { name: 'Simplified Arabic', shortName: 'Simplified Arabic', value: "'Simplified Arabic', 'Traditional Arabic', 'Amiri', serif", sample: 'أبجد هوز Simplified' },
      { name: 'Times New Roman', shortName: 'Times New Roman', value: "'Times New Roman', serif", sample: 'Office Pro 2026' },
    ]
  },
  {
    category: '💪 1. خطوط عريضة هندسية وحديثة (للإعلانات والعناوين)',
    fonts: [
      { name: 'Mango — عريض جداً وناعم الحواف للشعارات والسوشيال ميديا', shortName: 'Mango', value: "'Mango', 'Lalezar', 'Cairo', sans-serif", sample: 'أبجد هوز Mango', weight: '800' },
      { name: 'Modhesh — خط ثقيل وممتلئ للعناوين القصيرة', shortName: 'Modhesh', value: "'Modhesh', 'Lalezar', 'Changa', sans-serif", sample: 'أبجد هوز Modhesh', weight: '900' },
      { name: 'Makana — عريض وصلب للإعلانات التجارية والعروض', shortName: 'Makana', value: "'Makana', 'Cairo', 'Changa', sans-serif", sample: 'أبجد هوز Makana', weight: '900' },
      { name: 'Mostaqbali — عريض هندسي مستقبلي للمحتوى التقني', shortName: 'Mostaqbali', value: "'Mostaqbali', 'Kufam', 'Changa', sans-serif", sample: 'أبجد هوز Mostaqbali', weight: '800' },
      { name: 'Cairo (Black / ExtraBold) — الأشهر والأكثر مرونة للعناوين العريضة', shortName: 'Cairo Black', value: "'Cairo', sans-serif", sample: 'أبجد هوز Cairo', weight: '900' },
      { name: 'Tajawal (Black / ExtraBold) — هندسي ناعم الحواف للعناوين الواضحة', shortName: 'Tajawal Black', value: "'Tajawal', sans-serif", sample: 'أبجد هوز Tajawal', weight: '900' },
      { name: 'IBM Plex Sans Arabic (Bold) — احترافي رسمي شديد الوضوح', shortName: 'IBM Plex Bold', value: "'IBM Plex Sans Arabic', sans-serif", sample: 'أبجد هوز IBM Plex', weight: '700' },
      { name: 'Changa (ExtraBold) — عريض جداً ذو زوايا حادة ومربعة', shortName: 'Changa ExtraBold', value: "'Changa', sans-serif", sample: 'أبجد هوز Changa', weight: '800' },
      { name: '29LT Bukra (Bold) — هندسي متوازن وأنيق للهويات البصرية', shortName: '29LT Bukra Bold', value: "'29LT Bukra', 'Readex Pro', 'Cairo', sans-serif", sample: 'أبجد هوز 29LT Bukra', weight: '700' },
      { name: 'Lalezar — سميك بلمسة عصرية مستوحاة من ملصقات السينما', shortName: 'Lalezar', value: "'Lalezar', 'Cairo', sans-serif", sample: 'أبجد هوز Lalezar', weight: '400' },
    ]
  },
  {
    category: '🏛️ 2. خطوط كوفية سميكة (للشعارات والعناوين الهندسية الثقيلة)',
    fonts: [
      { name: 'Noto Kufi Arabic (Black / ExtraBold) — كوفي حديث ومتين للرسميات', shortName: 'Noto Kufi Black', value: "'Noto Kufi Arabic', sans-serif", sample: 'أبجد هوز كوفي', weight: '900' },
      { name: 'Reem Kufi (Bold) — مستوحى من الكوفي الفاطمي بالسماكة والأصالة', shortName: 'Reem Kufi Bold', value: "'Reem Kufi', 'Noto Kufi Arabic', sans-serif", sample: 'أبجد هوز ريم كوفي', weight: '700' },
      { name: 'Kufam (Black) — كوفي عريض وعصري للشعارات والعناوين الكبرى', shortName: 'Kufam Black', value: "'Kufam', 'Noto Kufi Arabic', sans-serif", sample: 'أبجد هوز كوفام', weight: '900' },
    ]
  },
  {
    category: '📜 3. خطوط نسخ ورقعة وأميري سميكة (للمحتوى الكلاسيكي والأدبي)',
    fonts: [
      { name: 'Amiri (Bold) — لعناوين الكتب والمقالات والتصاميم التراثية الفخمة', shortName: 'Amiri Bold', value: "'Amiri', serif", sample: 'أبجد هوز أميري', weight: '700' },
      { name: 'Aref Ruqaa (Bold) — رقعة سميك وحيوي للعناوين والاقتباسات', shortName: 'Aref Ruqaa Bold', value: "'Aref Ruqaa', serif", sample: 'أبجد هوز رقعة', weight: '700' },
      { name: 'Noto Naskh Arabic (Bold) — نسخ تقليدي عريض لأقصى درجات القراءة', shortName: 'Noto Naskh Bold', value: "'Noto Naskh Arabic', serif", sample: 'أبجد هوز نسخ', weight: '700' },
      { name: 'Qahiri — رقعة هندسي سميك جداً للعناوين الفنية واللافتات', shortName: 'Qahiri', value: "'Qahiri', 'Aref Ruqaa', sans-serif", sample: 'أبجد هوز قاهري', weight: '400' },
    ]
  },
  {
    category: '📰 4. خطوط إعلانية وصحفية سميكة (للمانشيتات والعروض التجارية)',
    fonts: [
      { name: 'HS Headline — خط صحفي عريض للعناوين الرئيسية الكبرى', shortName: 'HS Headline', value: "'HS Headline', 'Changa', 'Cairo', sans-serif", sample: 'أبجد هوز HS Headline', weight: '800' },
      { name: 'HS Gold — خط عريض فخم للعناوين الرسمية والشهادات', shortName: 'HS Gold', value: "'HS Gold', 'Kufam', 'Noto Kufi Arabic', sans-serif", sample: 'أبجد هوز HS Gold', weight: '800' },
      { name: 'Manchette — مخصص لمانشيتات الصحف والإعلانات البارزة', shortName: 'Manchette', value: "'Manchette', 'Changa', 'Noto Kufi Arabic', sans-serif", sample: 'أبجد هوز Manchette', weight: '800' },
      { name: 'El Messiri (Bold) — يجمع بين لمسة النسخ واللمسة العصرية العريضة', shortName: 'El Messiri Bold', value: "'El Messiri', sans-serif", sample: 'أبجد هوز المسيري', weight: '700' },
      { name: 'Mada (Black) — سميك ومضغوط قليلاً للمساحات الضيقة', shortName: 'Mada Black', value: "'Mada', 'Cairo', sans-serif", sample: 'أبجد هوز مدى', weight: '900' },
      { name: 'Miqdam — عريض حاد الزوايا للعناوين الرسمية والرياضية', shortName: 'Miqdam', value: "'Miqdam', 'Kufam', 'Changa', sans-serif", sample: 'أبجد هوز Miqdam', weight: '800' },
      { name: 'Maharah — متوازن واضح وسميك للعناوين الفرعية والرئيسية', shortName: 'Maharah', value: "'Maharah', 'Readex Pro', 'Almarai', sans-serif", sample: 'أبجد هوز Maharah', weight: '700' },
    ]
  },
  {
    category: '✨ خطوط عريضة إبداعية وفنية (للشعارات والتصاميم)',
    fonts: [
      { name: 'Mobtakar — عريض غير تقليدي للهويات الإبداعية', shortName: 'Mobtakar', value: "'Mobtakar', 'Lalezar', 'Reem Kufi', sans-serif", sample: 'أبجد هوز Mobtakar', weight: '800' },
      { name: 'Wahaj — سميك بلمسة فنية مشرقة للبوسترات واللافتات', shortName: 'Wahaj', value: "'Wahaj', 'Lalezar', 'El Messiri', sans-serif", sample: 'أبجد هوز Wahaj', weight: '800' },
      { name: 'Greta Arabic Condensed — عريض ومضغوط للعناوين الطويلة', shortName: 'Greta Condensed', value: "'Greta Arabic Condensed', 'Changa', 'Noto Kufi Arabic', sans-serif", sample: 'أبجد هوز Greta Condensed', weight: '800' },
    ]
  },
  {
    category: '📖 الخطوط النصية والطويلة (تدعم التشكيل والقراءة المستمرة)',
    fonts: [
      { name: 'IBM Plex Sans Arabic (ضبط دقيق للحركات والتشكيل هندسياً)', shortName: 'IBM Plex Sans', value: "'IBM Plex Sans Arabic', sans-serif", sample: 'أَبْجَدُ هَوَّزَ' },
      { name: 'Greta Text Arabic (الأفضل للنصوص الطويلة والمطبوعات)', shortName: 'Greta Text Arabic', value: "'Greta Text Arabic', 'Markazi Text', 'Amiri', serif", sample: 'أبجد هوز Greta' },
      { name: 'Cairo — كايرو (يدعم التشكيل ممتاز للفقرات والعناوين)', shortName: 'Cairo', value: "'Cairo', sans-serif", sample: 'أَبْجَدُ هَوَّزَ' },
      { name: 'Tajawal — تجول (ناعم ومقروء ويُظهر التشكيل بوضوح)', shortName: 'Tajawal', value: "'Tajawal', sans-serif", sample: 'أَبْجَدُ هَوَّزَ' },
      { name: '29LT Bukra (هندسي أنيق يدعم الحركات الأساسية بوضوح)', shortName: '29LT Bukra', value: "'29LT Bukra', 'Readex Pro', 'Cairo', sans-serif", sample: 'أَبْجَدُ هَوَّزَ' },
      { name: '29LT Adir (أنيق ومقروء للنصوص المتوسطة)', shortName: '29LT Adir', value: "'29LT Adir', 'IBM Plex Sans Arabic', 'Cairo', sans-serif", sample: 'أبجد هوز 29LT Adir' },
      { name: '29LT Azer (حديث وواضح للفقرات)', shortName: '29LT Azer', value: "'29LT Azer', 'Tajawal', 'Cairo', sans-serif", sample: 'أبجد هوز 29LT Azer' },
      { name: 'Helvetica World (كلاسيكي رسمي وبسيط)', shortName: 'Helvetica World', value: "'Helvetica World', 'IBM Plex Sans Arabic', 'Arial', sans-serif", sample: 'أبجد هوز Helvetica' },
      { name: 'Vazir (نظيف ومريح للعين)', shortName: 'Vazir', value: "'Vazir', 'Vazirmatn', 'Cairo', sans-serif", sample: 'أبجد هوز Vazir' },
      { name: 'Yasmin (ناعم للكتب والمقالات)', shortName: 'Yasmin', value: "'Yasmin', 'Markazi Text', 'Amiri', serif", sample: 'أبجد هوز Yasmin' },
      { name: 'Harir (رشيق وناعم للنصوص الأدبية)', shortName: 'Harir', value: "'Harir', 'Tajawal', 'IBM Plex Sans Arabic', sans-serif", sample: 'أبجد هوز Harir' },
      { name: 'Mizan (متوازن للنصوص العامة)', shortName: 'Mizan', value: "'Mizan', 'IBM Plex Sans Arabic', 'Cairo', sans-serif", sample: 'أبجد هوز Mizan' },
      { name: 'XB Yas (نسخ مبسط للمستندات)', shortName: 'XB Yas', value: "'XB Yas', 'Scheherazade New', 'Amiri', serif", sample: 'أبجد هوز XB Yas' },
      { name: 'XM Yekan (واضح للنصوص الرقمية والمطبوعة)', shortName: 'XM Yekan', value: "'XM Yekan', 'Vazirmatn', 'IBM Plex Sans Arabic', sans-serif", sample: 'أبجد هوز XM Yekan' },
    ]
  },
  {
    category: '🎨 خطوط فنية وتراثية ويدوية تدعم التشكيل (للمخطوطات والشعر)',
    fonts: [
      { name: 'Aref Ruqaa — عارف رقعة (يدعم التشكيل وطابع يدوي جميل)', shortName: 'Aref Ruqaa', value: "'Aref Ruqaa', serif", sample: 'أَبْجَدُ هَوَّزَ' },
      { name: 'Gulzar (نستعليق أنيق يدعم التشكيل الفني للشعر والبطاقات)', shortName: 'Gulzar', value: "'Gulzar', 'Amiri', serif", sample: 'أَبْجَدُ هَوَّزَ' },
      { name: 'Noto Nastaliq Urdu (نستعليق فارسي يدعم التشكيل الفني)', shortName: 'Noto Nastaliq', value: "'Noto Nastaliq Urdu', serif", sample: 'أَبْجَدُ هَوَّزَ' },
      { name: 'Uthman (خط النسخ العثماني - يشبه المصحف)', shortName: 'Uthman', value: "'Uthman', 'Uthman Taha', 'Amiri Quran', 'Amiri', serif", sample: 'أبجد هوز Uthman' },
      { name: 'Handset Nastaliq Urdu (نستعليق كلاسيكي)', shortName: 'Handset Nastaliq', value: "'Handset Nastaliq Urdu', 'Noto Nastaliq Urdu', 'Gulzar', serif", sample: 'أبجد هوز Nastaliq' },
      { name: 'Wafir (نسخ فني كلاسيكي)', shortName: 'Wafir', value: "'Wafir', 'Amiri', 'Scheherazade New', serif", sample: 'أبجد هوز Wafir' },
      { name: 'Wafir Meshed (نسخة متشابكة وزخرفية)', shortName: 'Wafir Meshed', value: "'Wafir Meshed', 'Rakkas', 'Amiri', serif", sample: 'أبجد هوز Wafir Meshed' },
      { name: 'Adam Script (يدوي انسيابي للتوقيعات والدعوات)', shortName: 'Adam Script', value: "'Vibes', 'Playpen Sans Arabic', 'Caveat', cursive", sample: 'أبجد هوز Adam Script' },
      { name: 'Yadawi (يحاكي الكتابة اليدوية اليومية)', shortName: 'Yadawi', value: "'Playpen Sans Arabic', 'Aref Ruqaa', 'Vibes', cursive", sample: 'أبجد هوز Yadawi' },
      { name: 'Hasan Enas (يدوي فني أصيل)', shortName: 'Hasan Enas', value: "'Aref Ruqaa Ink', 'Aref Ruqaa', 'Playpen Sans Arabic', cursive", sample: 'أبجد هوز Hasan Enas' },
      { name: 'Naghamah (انسيابي ناعم فني)', shortName: 'Naghamah', value: "'Naghamah', 'Vibes', 'El Messiri', sans-serif", sample: 'أبجد هوز Naghamah' },
      { name: 'Afeesh (مرح وكرتوني)', shortName: 'Afeesh', value: "'Afeesh', 'Lemonada', 'Marhey', cursive", sample: 'أبجد هوز Afeesh' },
      { name: 'BALABELOO (زخرفي مرح للأطفال)', shortName: 'BALABELOO', value: "'BALABELOO', 'Lemonada', 'Changa', sans-serif", sample: 'أبجد هوز BALABELOO' },
      { name: 'HILLARY (فني هندسي غير تقليدي)', shortName: 'HILLARY', value: "'HILLARY', 'Kufam', 'Changa', sans-serif", sample: 'أبجد هوز HILLARY' },
    ]
  },
  {
    category: '📜 خط النسخ الأصيل',
    fonts: [
      { name: 'خط النسخ الأصيل (Amiri)', shortName: 'النسخ الأصيل', value: "'Amiri', serif", sample: 'أحمد عبد الوهاب' },
      { name: 'نسخ طباعي (Noto Naskh)', shortName: 'النسخ الطباعي', value: "'Noto Naskh Arabic', serif", sample: 'أحمد عبد الوهاب' },
    ]
  },
  {
    category: '🖋️ خط الرقعة',
    fonts: [
      { name: 'خط الرقعة الأصيل (Aref Ruqaa)', shortName: 'الرقعة الأصيل', value: "'Aref Ruqaa', serif", sample: 'أحمد عبد الوهاب' },
      { name: 'رقعة الحبر بالقصبة (Aref Ruqaa Ink)', shortName: 'رقعة الحبر', value: "'Aref Ruqaa Ink', serif", sample: 'أحمد عبد الوهاب' },
    ]
  },
  {
    category: '🏛️ الخط الكوفي',
    fonts: [
      { name: 'الخط الكوفي البارز (Noto Kufi)', shortName: 'الكوفي البارز', value: "'Noto Kufi Arabic', sans-serif", sample: 'أحمد عبد الوهاب' },
      { name: 'الكوفي الفاطمي (Reem Kufi)', shortName: 'الكوفي الفاطمي', value: "'Reem Kufi', sans-serif", sample: 'أحمد عبد الوهاب' },
      { name: 'الكوفي المربع الهندسي (Reem Kufi Ink)', shortName: 'الكوفي المربع', value: "'Reem Kufi Ink', sans-serif", sample: 'أحمد عبد الوهاب' },
    ]
  },
  {
    category: '✒️ خط الثلث والمصاحف',
    fonts: [
      { name: 'خط الثلث والمصاحف (Amiri Quran)', shortName: 'الثلث والمصاحف', value: "'Amiri Quran', serif", sample: 'أحمد عبد الوهاب' },
      { name: 'شهرزاد المحقق (Scheherazade New)', shortName: 'شهرزاد المحقق', value: "'Scheherazade New', serif", sample: 'أحمد عبد الوهاب' },
    ]
  },
  {
    category: '📜 الخط الديواني والزخرفي',
    fonts: [
      { name: 'الخط الديواني (Lateef)', shortName: 'الخط الديواني', value: "'Lateef', cursive", sample: 'أحمد عبد الوهاب' },
      { name: 'الديواني الجلي (Rakkas)', shortName: 'الديواني الجلي', value: "'Rakkas', cursive", sample: 'أحمد عبد الوهاب' },
      { name: 'مرحي الزخرفي (Marhey)', shortName: 'مرحي الزخرفي', value: "'Marhey', cursive", sample: 'أحمد عبد الوهاب' },
    ]
  },
  {
    category: '💻 الخطوط العصرية والحديثة',
    fonts: [
      { name: 'القاهرة (Cairo)', shortName: 'القاهرة (Cairo)', value: "'Cairo', sans-serif", sample: 'أحمد عبد الوهاب' },
      { name: 'تجوال (Tajawal)', shortName: 'تجوال (Tajawal)', value: "'Tajawal', sans-serif", sample: 'أحمد عبد الوهاب' },
      { name: 'المراعي (Almarai)', shortName: 'المراعي (Almarai)', value: "'Almarai', sans-serif", sample: 'أحمد عبد الوهاب' },
      { name: 'المسيري (El Messiri)', shortName: 'المسيري (El Messiri)', value: "'El Messiri', sans-serif", sample: 'أحمد عبد الوهاب' },
    ]
  },
  {
    category: '🌐 الخطوط اللاتينية',
    fonts: [
      { name: 'Arial', shortName: 'Arial', value: "Arial, sans-serif", sample: 'Office Pro 2026' },
      { name: 'Times New Roman', shortName: 'Times New Roman', value: "'Times New Roman', serif", sample: 'Office Pro 2026' },
    ]
  }
];

export const getFontDisplayName = (val?: string) => {
  if (!val) return 'النسخ الأصيل (Amiri)';
  const normalizedVal = val.replace(/['"]/g, '').toLowerCase();
  for (const group of FONT_GROUPS) {
    for (const f of group.fonts) {
      const primaryKey = f.value.split(',')[0].replace(/['"]/g, '').toLowerCase();
      if (normalizedVal.includes(primaryKey) || f.value === val) {
        return f.shortName;
      }
    }
  }
  return val.split(',')[0].replace(/['"]/g, '').trim() || 'النسخ الأصيل';
};

interface WordHomeTabProps {
  docState: WordDocumentState;
  getLatestDocState?: () => WordDocumentState;
  onUpdateDoc: (partial: Partial<WordDocumentState>) => void;
  onExecCommand: (cmd: string, val?: string) => void;
  onUndo?: () => void;
  onRedo?: () => void;
  canUndo?: boolean;
  canRedo?: boolean;
  undoCount?: number;
  redoCount?: number;
  onOpenFontGallery: () => void;
  onOpenFindReplace: (initialMode?: 'find' | 'replace', prefillSearch?: string) => void;
  onOpenSaveStyle: () => void;
  onAddNewPage?: () => void;
  onInsertPageBreak?: () => void;
  onInsertTable?: (rows: number, cols: number) => void;
  customStyles?: Array<{
    id: string;
    title: string;
    preview: string;
    cardClass: string;
    fontFamily?: string;
    fontSize?: number;
    isBold?: boolean;
    isItalic?: boolean;
    textColor?: string;
    backgroundColor?: string;
  }>;
  onApplyCustomStyle?: (style: any) => void;
  formatPainterActive: boolean;
  onToggleFormatPainter: (e: React.MouseEvent) => void;
  onApplyFormatPainter: () => void;
  extraRow2?: React.ReactNode;
  onOpenWordAi?: () => void;
  onRemoveManualPageBreaks?: () => void;
  onToggleFormattingMarks?: () => void;
}

const WordHomeTabComponent: React.FC<WordHomeTabProps> = ({
  docState,
  getLatestDocState,
  onUpdateDoc,
  onExecCommand,
  onUndo,
  onRedo,
  canUndo,
  canRedo,
  undoCount = 0,
  redoCount = 0,
  onOpenFontGallery,
  onOpenFindReplace,
  onOpenSaveStyle,
  onAddNewPage,
  onInsertPageBreak,
  onInsertTable,
  customStyles = [],
  onApplyCustomStyle,
  formatPainterActive,
  onToggleFormatPainter,
  onApplyFormatPainter,
  extraRow2,
  onOpenWordAi,
  onRemoveManualPageBreaks,
  onToggleFormattingMarks,
}) => {
  // Popover State (Only one open at a time, positioned via fixed coordinates so no layer clipping)
  type ActiveDropdownType =
    | null
    | 'fontFamily'
    | 'fontWeight'
    | 'fontSize'
    | 'textColor'
    | 'highlight'
    | 'tashkeel'
    | 'lineSpacing'
    | 'letterSpacing'
    | 'wordSpacing'
    | 'firstLineIndent'
    | 'textEffects'
    | 'paragraphShading'
    | 'paragraphBorders'
    | 'stylesGallery'
    | 'quickTable'
    | 'pasteMenu'
    | 'underlineStyles'
    | 'numberingStyles'
    | 'extraSpaces'
    | 'spellCheckDict';

  const [activeDropdown, setActiveDropdown] = useState<ActiveDropdownType>(null);
  const [dropdownCoords, setDropdownCoords] = useState<{ top?: number; bottom?: number; right: number; maxHeight?: number }>({ top: 0, right: 0 });
  const [spaceCleanupStatus, setSpaceCleanupStatus] = useState<string | null>(null);
  const [spaceCleanupScopeHint, setSpaceCleanupScopeHint] = useState<'selection' | 'document'>('document');
  const [userDictWords, setUserDictWords] = useState<string[]>(() => getUserDictionaryWords());
  const [newDictWord, setNewDictWord] = useState<string>('');

  // Tracking current selection formatting for ribbon highlighting
  const [activeDirection, setActiveDirection] = useState<'rtl' | 'ltr'>(docState.direction || 'rtl');
  const [activeAlign, setActiveAlign] = useState<WordAlignmentType>('right');
  const [kashidaLevel, setKashidaLevel] = useState<KashidaLevel>('none');

  const handleAlignment = (align: WordAlignmentType) => {
    restoreSelection();
    setActiveAlign(align);
    applyWordParagraphAlignment(align, { kashidaLevel });
    saveCurrentSelection();
    onUpdateDoc({ contentHtml: getFullDocHtml() });
  };

  const handleSelectKashida = (level: KashidaLevel) => {
    restoreSelection();
    setKashidaLevel(level);
    applyWordParagraphAlignment(activeAlign, { kashidaLevel: level });
    saveCurrentSelection();
    onUpdateDoc({ contentHtml: getFullDocHtml() });
  };

  const [isOrderedListActive, setIsOrderedListActive] = useState(false);
  const [isUnorderedListActive, setIsUnorderedListActive] = useState(false);
  const isBulletsActive = isUnorderedListActive;
  const [activeNumberingStyle, setActiveNumberingStyle] = useState<string>('decimal');
  const [quickTableRows, setQuickTableRows] = useState(3);
  const [quickTableCols, setQuickTableCols] = useState(3);

  // Text color scopes & recent colors
  const [textColorScope, setTextColorScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('selected');
  const [recentColors, setRecentColors] = useState<string[]>(() => {
    try {
      const saved = localStorage.getItem('office_recent_colors');
      if (saved) return JSON.parse(saved);
    } catch {}
    return ['#0f172a', '#1e3a8a', '#2563eb', '#059669', '#d97706', '#dc2626', '#7c3aed', '#475569'];
  });

  // Font Family & Font Weight state & scopes
  const FONT_WEIGHT_OPTIONS = [
    { value: '300', label: 'خفيف', badge: '300' },
    { value: '400', label: 'عادي', badge: '400' },
    { value: '500', label: 'متوسط', badge: '500' },
    { value: '600', label: 'شبه عريض', badge: '600' },
    { value: '700', label: 'عريض', badge: '700' },
    { value: '800', label: 'سميك جداً', badge: '800' },
    { value: '900', label: 'فائق السماكة', badge: '900' },
  ];

  const normalizeWeightValue = (raw?: string | number | null): string => {
    if (!raw && raw !== 0) return '400';
    const str = String(raw).trim().toLowerCase();
    if (str === 'normal') return '400';
    if (str === 'bold') return '700';
    const num = parseInt(str, 10);
    if (!isNaN(num)) {
      const clamped = Math.max(300, Math.min(900, num));
      const snapped = Math.round(clamped / 50) * 50;
      return String(snapped);
    }
    return '400';
  };

  const getWeightLabel = (weightVal: string): string => {
    const num = parseInt(normalizeWeightValue(weightVal), 10) || 400;
    if (num <= 350) return 'خفيف';
    if (num <= 450) return 'عادي';
    if (num <= 550) return 'متوسط';
    if (num <= 650) return 'شبه عريض';
    if (num <= 750) return 'عريض';
    if (num <= 850) return 'سميك جداً';
    return 'فائق السماكة';
  };

  // Helper: compute weight styles with real font-variation-settings and gentle optical balance that keeps diacritics crisp
  const getWeightStyles = (weight: string) => {
    const norm = normalizeWeightValue(weight);
    const num = parseInt(norm, 10);
    const variation = `'wght' ${num}`;
    let stroke = '';
    if (num <= 450) {
      stroke = '';
    } else if (num <= 550) {
      stroke = '0.08px currentColor';
    } else if (num <= 650) {
      stroke = '0.16px currentColor';
    } else if (num <= 750) {
      stroke = '0.24px currentColor';
    } else if (num <= 850) {
      stroke = '0.34px currentColor';
    } else {
      stroke = '0.46px currentColor';
    }
    return {
      fontWeight: norm,
      fontVariationSettings: variation,
      webkitTextStroke: stroke,
    };
  };

  const applyWeightToElement = (el: HTMLElement, weight: string) => {
    const ws = getWeightStyles(weight);
    el.style.fontWeight = ws.fontWeight;
    el.style.fontVariationSettings = ws.fontVariationSettings;
    if (ws.webkitTextStroke) {
      el.style.webkitTextStroke = ws.webkitTextStroke;
    } else {
      el.style.removeProperty('-webkit-text-stroke');
      el.style.webkitTextStroke = '';
    }
    el.setAttribute('data-font-weight', ws.fontWeight);
  };

  const [fontScope, setFontScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('paragraph');
  const [fontWeightScope, setFontWeightScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('paragraph');
  const [letterSpacingScope, setLetterSpacingScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('paragraph');
  const [wordSpacingScope, setWordSpacingScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('paragraph');
  const [fontSearchQuery, setFontSearchQuery] = useState<string>('');
  const [recentFonts, setRecentFonts] = useState<RecentFontEntry[]>(() => loadRecentFonts());
  const [activeCaretFontFamily, setActiveCaretFontFamily] = useState<string>(docState.fontFamily || "'Amiri', serif");
  const [activeCaretFontWeight, setActiveCaretFontWeight] = useState<string>(
    normalizeWeightValue(docState.fontWeight || (docState.isBold ? '700' : '400'))
  );
  const [activeCaretFontSize, setActiveCaretFontSize] = useState<number>(docState.fontSize || 14);
  const [activeCaretLetterSpacing, setActiveCaretLetterSpacing] = useState<{ value: number; unit: 'px' | 'em' }>({
    value: docState.letterSpacing ?? 0,
    unit: docState.letterSpacingUnit === 'em' ? 'em' : 'px',
  });
  const [activeCaretWordSpacing, setActiveCaretWordSpacing] = useState<{ value: number; unit: 'px' | 'em' | 'pt' }>({
    value: docState.wordSpacing ?? 0,
    unit: docState.wordSpacingUnit || ((docState.wordSpacing ?? 0) !== 0 ? 'pt' : 'px'),
  });
  const [lineFitMode, setLineFitMode] = useState<LineFitMode>('fit_stretch_shrink');
  const [lineFitStep, setLineFitStep] = useState<number>(0);
  const [lineFitUseKashida, setLineFitUseKashida] = useState<boolean>(true);
  const [lineFitKashidaChoice, setLineFitKashidaChoice] = useState<KashidaLevel>('auto');
  const [lineFitFeedback, setLineFitFeedback] = useState<string | null>(null);

  useEffect(() => {
    const handleSyncRecent = () => {
      setRecentFonts(loadRecentFonts());
    };
    const handleSyncDictionary = () => {
      setUserDictWords(getUserDictionaryWords());
    };
    window.addEventListener(RECENT_FONTS_UPDATED_EVENT, handleSyncRecent);
    window.addEventListener('custom-arabic-dictionary-updated', handleSyncDictionary);
    window.addEventListener('storage', handleSyncRecent);
    window.addEventListener('storage', handleSyncDictionary);
    return () => {
      window.removeEventListener(RECENT_FONTS_UPDATED_EVENT, handleSyncRecent);
      window.removeEventListener('custom-arabic-dictionary-updated', handleSyncDictionary);
      window.removeEventListener('storage', handleSyncRecent);
      window.removeEventListener('storage', handleSyncDictionary);
    };
  }, []);

  useEffect(() => {
    if (docState.fontFamily) {
      setActiveCaretFontFamily(docState.fontFamily);
    }
  }, [docState.fontFamily]);

  useEffect(() => {
    if (docState.fontSize) {
      setActiveCaretFontSize(docState.fontSize);
    }
  }, [docState.fontSize]);

  useEffect(() => {
    const resolvedDocWeight = normalizeWeightValue(
      docState.fontWeight || (docState.isBold ? '700' : '400')
    );
    setActiveCaretFontWeight(resolvedDocWeight);
  }, [docState.fontWeight, docState.isBold]);

  useEffect(() => {
    setActiveCaretLetterSpacing({
      value: Number.isFinite(Number(docState.letterSpacing)) ? Number(docState.letterSpacing) : 0,
      unit: docState.letterSpacingUnit === 'em' ? 'em' : 'px',
    });
  }, [docState.letterSpacing, docState.letterSpacingUnit]);

  useEffect(() => {
    const rawWs = Number.isFinite(Number(docState.wordSpacing)) ? Number(docState.wordSpacing) : 0;
    const unitWs: 'px' | 'em' | 'pt' =
      docState.wordSpacingUnit || (rawWs !== 0 ? 'pt' : 'px');
    setActiveCaretWordSpacing({ value: rawWs, unit: unitWs });
  }, [docState.wordSpacing, docState.wordSpacingUnit]);

  const findFontCatalogEntry = (familyValue: string, weightHint?: string) => {
    const targetKey = buildRecentFontKey(familyValue, weightHint);
    const targetPrimary = normalizeFontPrimaryName(familyValue);
    let primaryFallback: {
      name: string;
      shortName: string;
      value: string;
      sample?: string;
      weight?: string;
      tag?: string;
      isHandwriting?: boolean;
    } | null = null;

    for (const group of FONT_GROUPS) {
      const isHwGroup = Boolean((group as { isHandwritingSection?: boolean }).isHandwritingSection);
      for (const f of group.fonts) {
        const typed = f as {
          name: string;
          shortName: string;
          value: string;
          sample?: string;
          weight?: string;
          tag?: string;
        };
        const fKey = buildRecentFontKey(typed.value, typed.weight);
        if (fKey === targetKey) {
          return { ...typed, isHandwriting: isHwGroup || isHandwritingFontFamily(typed.value) };
        }
        if (!primaryFallback && normalizeFontPrimaryName(typed.value) === targetPrimary) {
          primaryFallback = { ...typed, isHandwriting: isHwGroup || isHandwritingFontFamily(typed.value) };
        }
      }
    }
    return primaryFallback;
  };

  const filteredFontGroups = useMemo(() => {
    const q = fontSearchQuery.trim().toLowerCase();
    const recentKeys = new Set(recentFonts.map((r) => r.key));

    const matchingRecent = recentFonts.filter((r) => {
      if (!q) return true;
      return (
        r.name.toLowerCase().includes(q) ||
        r.shortName.toLowerCase().includes(q) ||
        r.value.toLowerCase().includes(q) ||
        (r.tag && r.tag.toLowerCase().includes(q)) ||
        'مستخدم مؤخرا الأحدث استخدام'.includes(q)
      );
    });

    const remainingGroups = FONT_GROUPS.map((g) => {
      const fonts = g.fonts.filter((f) => {
        const fKey = buildRecentFontKey(f.value, (f as { weight?: string }).weight);
        if (recentKeys.has(fKey)) return false;
        if (!q) return true;
        return (
          f.name.toLowerCase().includes(q) ||
          f.shortName.toLowerCase().includes(q) ||
          g.category.toLowerCase().includes(q) ||
          f.value.toLowerCase().includes(q)
        );
      });
      return {
        ...g,
        isRecentSection: false as const,
        fonts,
      };
    }).filter((g) => g.fonts.length > 0);

    if (matchingRecent.length === 0) {
      return remainingGroups;
    }

    const recentSection = {
      category: '🕒 المستخدمة مؤخراً (الأحدث أولاً)',
      isHandwritingSection: false,
      isRecentSection: true as const,
      fonts: matchingRecent.map((r) => ({
        name: r.name,
        shortName: r.shortName,
        value: r.value,
        sample: r.sample || 'أبجد هوز',
        weight: r.weight,
        tag: r.tag,
        isHandwriting: r.isHandwriting,
      })),
    };

    return [recentSection, ...remainingGroups];
  }, [fontSearchQuery, recentFonts]);

  // Hovered font for non-destructive live typographic preview
  const [hoveredFont, setHoveredFont] = useState<string | null>(null);
  const hoverPreviewBackupRef = useRef<Array<{ el: HTMLElement; prevFont: string; prevWeight: string }>>([]);

  const restoreHoverPreview = () => {
    if (hoverPreviewBackupRef.current.length > 0) {
      hoverPreviewBackupRef.current.forEach(({ el, prevFont, prevWeight }) => {
        el.style.fontFamily = prevFont;
        el.style.fontWeight = prevWeight;
      });
      hoverPreviewBackupRef.current = [];
    }
  };

  const handleFontHover = (familyValue: string, fontWeightHint?: string) => {
    setHoveredFont(familyValue);
    restoreHoverPreview();

    const backups: Array<{ el: HTMLElement; prevFont: string; prevWeight: string }> = [];
    const numericHint = fontWeightHint ? parseInt(fontWeightHint, 10) : 0;
    const previewWeight = !isNaN(numericHint) && numericHint >= 700 ? String(numericHint) : '';

    if (fontScope === 'wholeDoc') {
      document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]').forEach((ed) => {
        backups.push({ el: ed, prevFont: ed.style.fontFamily, prevWeight: ed.style.fontWeight });
        ed.style.fontFamily = familyValue;
        if (previewWeight) ed.style.fontWeight = previewWeight;
      });
    } else if (fontScope === 'paragraph') {
      const range = savedSelectionRef.current;
      let node: Node | null = range?.startContainer || null;
      if (node && node.nodeType === Node.TEXT_NODE) node = node.parentElement;
      const block = (node as HTMLElement | null)?.closest('p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote') as HTMLElement | null;
      if (block) {
        backups.push({ el: block, prevFont: block.style.fontFamily, prevWeight: block.style.fontWeight });
        block.style.fontFamily = familyValue;
        if (previewWeight) block.style.fontWeight = previewWeight;
      }
    }
    hoverPreviewBackupRef.current = backups;
  };

  const handleFontHoverEnd = () => {
    setHoveredFont(null);
    restoreHoverPreview();
  };

  const handleFontSelect = (familyValue: string, fontWeightHint?: string) => {
    setHoveredFont(null);
    restoreHoverPreview();
    const numericHint = fontWeightHint ? parseInt(fontWeightHint, 10) : 0;
    const weightToApply = !isNaN(numericHint) && numericHint >= 700 ? String(numericHint) : undefined;
    applyFontFamily(familyValue, fontScope, weightToApply);
    setActiveDropdown(null);
  };

  const renderFontList = () => (
    <div className="max-h-[300px] overflow-y-auto w-[280px] p-2 space-y-1">
      {filteredFontGroups.map((group) => (
        <div key={group.category} className="space-y-1">
          <div className="text-[10px] font-bold text-slate-500 uppercase px-2">{group.category}</div>
          {group.fonts.map((f, fIdx) => (
            <button
              key={`${f.shortName}-${fIdx}`}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => handleFontSelect(f.value, (f as any).weight)}
              onMouseEnter={() => handleFontHover(f.value, (f as any).weight)}
              onMouseLeave={handleFontHoverEnd}
              className={`w-full flex items-center justify-between px-3 py-2 rounded-lg text-xs hover:bg-blue-50 transition cursor-pointer ${
                hoveredFont === f.value ? 'bg-blue-100' : ''
              }`}
            >
              <span
                className="font-medium text-slate-800"
                style={{ fontFamily: f.value, fontWeight: (f as any).weight || 'normal' }}
              >
                {f.shortName}
              </span>
              <span
                className="text-[11px] text-slate-500 truncate max-w-[125px]"
                style={{ fontFamily: f.value, fontWeight: (f as any).weight || 'normal' }}
              >
                {f.sample}
              </span>
            </button>
          ))}
        </div>
      ))}
    </div>
  );

  // Track selection in document across any page (debounced + RAF coalesced to keep typing instant)
  const savedSelectionRef = useRef<Range | null>(null);
  const lastInspectKeyRef = useRef<{ container: Node | null; collapsed: boolean } | null>(null);
  const selectionTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const selectionRafRef = useRef<number | null>(null);

  const isInsideEditor = (node: Node | null) => {
    if (!node) return false;
    const el = node.nodeType === 1 ? (node as HTMLElement) : node.parentElement;
    return Boolean(el?.closest('.editor-content, [data-doc-editor="true"], [data-word-target]'));
  };

  useEffect(() => {
    const inspectSelectionNow = () => {
      const sel = window.getSelection();
      if (!sel || sel.rangeCount === 0) return;
      const range = sel.getRangeAt(0);
      if (!isInsideEditor(range.commonAncestorContainer)) return;

      savedSelectionRef.current = range.cloneRange();

      // Skip expensive style/DOM probes if collapsed caret stayed inside the exact same node during continuous typing
      const prevInspect = lastInspectKeyRef.current;
      if (
        range.collapsed &&
        prevInspect &&
        prevInspect.collapsed &&
        prevInspect.container === range.startContainer
      ) {
        return;
      }
      lastInspectKeyRef.current = {
        container: range.startContainer,
        collapsed: range.collapsed,
      };

      // Check list state
      let listNode: Node | null = range.startContainer;
      if (listNode.nodeType === Node.TEXT_NODE) listNode = listNode.parentElement;
      const listHtmlEl = listNode as HTMLElement | null;
      const olEl = listHtmlEl?.closest('ol') as HTMLOListElement | null;
      const ulEl = listHtmlEl?.closest('ul') as HTMLUListElement | null;
      const nextOrdered = Boolean(olEl);
      const nextUnordered = Boolean(ulEl);
      setIsOrderedListActive((prev) => (prev === nextOrdered ? prev : nextOrdered));
      setIsUnorderedListActive((prev) => (prev === nextUnordered ? prev : nextUnordered));
      if (olEl) {
        const customType = olEl.getAttribute('data-numbering-style') || olEl.style.listStyleType || 'decimal';
        setActiveNumberingStyle((prev) => (prev === customType ? prev : customType));
      }

      const activeState = getActiveParagraphAlignment();
      setActiveAlign((prev) => (prev === activeState.alignment ? prev : activeState.alignment));
      setKashidaLevel((prev) => (prev === activeState.kashidaLevel ? prev : activeState.kashidaLevel));

      // Sync direction, fontFamily, fontSize & fontWeight from active caret/selection
      const caretEl = listHtmlEl;
      if (caretEl) {
        const customWeight =
          caretEl.getAttribute('data-font-weight') ||
          caretEl.closest('[data-font-weight]')?.getAttribute('data-font-weight');

        const inlineFamily = caretEl.style?.fontFamily;
        const inlineFontSize = caretEl.style?.fontSize;
        const inlineWeight = customWeight || caretEl.style?.fontWeight;

        const block = caretEl.closest('p, h1, h2, h3, h4, h5, h6, div, li, td, th, blockquote') as HTMLElement | null;
        const inlineDir = block?.getAttribute('dir') || block?.style?.direction;

        const needsComputedStyle = !inlineFamily || !inlineFontSize || !inlineWeight;
        const caretStyle = needsComputedStyle ? window.getComputedStyle(caretEl) : null;

        const nextFamily = inlineFamily || caretStyle?.fontFamily;
        if (nextFamily) {
          setActiveCaretFontFamily((prev) => (prev === nextFamily ? prev : nextFamily));
        }

        const resolvedWeight = inlineWeight || caretStyle?.fontWeight;
        if (resolvedWeight) {
          const normWeight = normalizeWeightValue(resolvedWeight);
          setActiveCaretFontWeight((prev) => (prev === normWeight ? prev : normWeight));
        }

        const rawSize = inlineFontSize || caretStyle?.fontSize;
        if (rawSize) {
          if (rawSize.endsWith('pt')) {
            const ptVal = Math.round(parseFloat(rawSize));
            if (ptVal > 0) setActiveCaretFontSize((prev) => (prev === ptVal ? prev : ptVal));
          } else if (rawSize.endsWith('px')) {
            const ptVal = Math.round(parseFloat(rawSize) * 0.75);
            if (ptVal > 0) setActiveCaretFontSize((prev) => (prev === ptVal ? prev : ptVal));
          }
        }

        if (block) {
          const dir = inlineDir || window.getComputedStyle(block).direction || 'rtl';
          if (dir === 'rtl' || dir === 'ltr') {
            setActiveDirection((prev) => (prev === dir ? prev : dir));
          }
        }

        // Sync inline letterSpacing & wordSpacing if explicitly styled on caret element or block
        const parseCssSpacing = (raw: string | undefined) => {
          if (!raw || raw === 'normal') return null;
          const m = raw.trim().match(/^(-?[\d.]+)\s*(px|em|pt)$/i);
          if (!m) return null;
          const num = parseFloat(m[1]);
          if (!Number.isFinite(num)) return null;
          return { value: num, unit: m[2].toLowerCase() as 'px' | 'em' | 'pt' };
        };
        const inlineLetterSp = parseCssSpacing(caretEl.style?.letterSpacing || block?.style?.letterSpacing);
        if (inlineLetterSp) {
          setActiveCaretLetterSpacing({
            value: inlineLetterSp.value,
            unit: inlineLetterSp.unit === 'em' ? 'em' : 'px',
          });
        }
        const inlineWordSp = parseCssSpacing(caretEl.style?.wordSpacing || block?.style?.wordSpacing);
        if (inlineWordSp) {
          setActiveCaretWordSpacing(inlineWordSp);
        }
        const fitState = getActiveBlockLineFitState();
        setLineFitMode((prev) => (prev === fitState.mode ? prev : fitState.mode));
        setLineFitStep((prev) => (prev === fitState.stepLevel ? prev : fitState.stepLevel));
      }
    };

    const scheduleDeferredInspect = () => {
      if (selectionTimerRef.current) clearTimeout(selectionTimerRef.current);
      selectionTimerRef.current = setTimeout(() => {
        selectionTimerRef.current = null;
        if (selectionRafRef.current !== null) cancelAnimationFrame(selectionRafRef.current);
        selectionRafRef.current = requestAnimationFrame(() => {
          selectionRafRef.current = null;
          inspectSelectionNow();
        });
      }, 90);
    };

    const handleMouseUpInspect = () => {
      lastInspectKeyRef.current = null;
      if (selectionTimerRef.current) {
        clearTimeout(selectionTimerRef.current);
        selectionTimerRef.current = null;
      }
      if (selectionRafRef.current !== null) cancelAnimationFrame(selectionRafRef.current);
      selectionRafRef.current = requestAnimationFrame(() => {
        selectionRafRef.current = null;
        inspectSelectionNow();
      });
    };

    document.addEventListener('selectionchange', scheduleDeferredInspect);
    document.addEventListener('mouseup', handleMouseUpInspect);
    return () => {
      if (selectionTimerRef.current) clearTimeout(selectionTimerRef.current);
      if (selectionRafRef.current !== null) cancelAnimationFrame(selectionRafRef.current);
      document.removeEventListener('selectionchange', scheduleDeferredInspect);
      document.removeEventListener('mouseup', handleMouseUpInspect);
    };
  }, []);

  const saveCurrentSelection = () => {
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const range = sel.getRangeAt(0);
      if (isInsideEditor(range.commonAncestorContainer)) {
        savedSelectionRef.current = range.cloneRange();
      }
    }
  };

  const restoreSelection = () => {
    const sel = window.getSelection();
    if (savedSelectionRef.current && sel) {
      try {
        const container = savedSelectionRef.current.commonAncestorContainer;
        const targetEl = container.nodeType === 1 ? (container as HTMLElement) : container.parentElement;
        const editableHost = targetEl?.closest('[contenteditable="true"]') as HTMLElement | null;
        if (editableHost && document.activeElement !== editableHost) {
          editableHost.focus({ preventScroll: true });
        }
        sel.removeAllRanges();
        sel.addRange(savedSelectionRef.current);
        return;
      } catch (e) {}
    }
    const defaultEditor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    defaultEditor?.focus({ preventScroll: true });
  };

  const handleBtnMouseDown = (e: React.MouseEvent) => {
    e.preventDefault();
    saveCurrentSelection();
  };

  const handleIndent = (type: 'indent' | 'outdent') => {
    restoreSelection();
    
    // First try standard command
    try {
      document.execCommand(type, false);
    } catch (e) {}

    // Also adjust current paragraph inline padding/margin for RTL/LTR accuracy
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      let node: Node | null = sel.anchorNode;
      while (node && !(node instanceof HTMLElement && node.hasAttribute('data-doc-editor'))) {
        if (node.nodeType === 1 && ['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'BLOCKQUOTE', 'LI', 'OL', 'UL'].includes((node as HTMLElement).tagName)) {
          const block = node as HTMLElement;
          const isList = block.tagName === 'OL' || block.tagName === 'UL' || block.tagName === 'LI';
          const targetEl = block.tagName === 'LI' ? (block.closest('ol, ul') as HTMLElement | null) || block : block;
          const docDir = docState.direction === 'ltr' ? 'ltr' : 'rtl';
          const currentIndent = parseFloat(
            (docDir === 'ltr' ? targetEl.style.paddingLeft || targetEl.style.marginLeft : targetEl.style.paddingRight || targetEl.style.marginRight) || '0'
          ) || 0;
          const delta = type === 'indent' ? 24 : -24;
          const minBase = isList ? 24 : 0;
          const nextIndent = Math.max(minBase, currentIndent + delta);
          if (docDir === 'ltr') {
            targetEl.style.paddingLeft = nextIndent > 0 ? `${nextIndent}px` : '';
            targetEl.style.paddingRight = '0';
          } else {
            targetEl.style.paddingRight = nextIndent > 0 ? `${nextIndent}px` : '';
            targetEl.style.paddingLeft = '0';
          }
          break;
        }
        node = node.parentNode;
      }
    }

    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (editor) {
      normalizeEditorListsDirection(editor, docState.direction || 'rtl');
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      editor.dispatchEvent(new Event('input', { bubbles: true }));
    } else {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    }
  };

  const handleFirstLineIndent = (indentCm: number) => {
    restoreSelection();
    onUpdateDoc({ firstLineIndent: indentCm });

    // Apply inline style to selected paragraph block
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      let node: Node | null = sel.anchorNode;
      while (node && !(node instanceof HTMLElement && node.hasAttribute('data-doc-editor'))) {
        if (node.nodeType === 1 && ['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'BLOCKQUOTE', 'LI'].includes((node as HTMLElement).tagName)) {
          const block = node as HTMLElement;
          block.style.textIndent = indentCm > 0 ? `${indentCm}cm` : '0cm';
          break;
        }
        node = node.parentNode;
      }
    }

    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (editor) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      editor.dispatchEvent(new Event('input', { bubbles: true }));
      dispatchReflow();
    }
    setActiveDropdown(null);
  };

  // Close dropdown on outside click without blocking user clicks
  useEffect(() => {
    if (!activeDropdown) return;
    const handlePointerDown = (e: PointerEvent) => {
      const target = e.target as HTMLElement;
      if (target.closest('.home-ribbon-popover, .home-ribbon-trigger')) {
        return;
      }
      setActiveDropdown(null);
      if (hoveredFont) {
        handleFontHoverEnd();
      }
    };
    document.addEventListener('pointerdown', handlePointerDown);
    return () => document.removeEventListener('pointerdown', handlePointerDown);
  }, [activeDropdown, hoveredFont]);

  // Open / Toggle dropdown with calculated fixed coordinates
  const toggleDropdown = (id: ActiveDropdownType, e: React.MouseEvent<HTMLElement>) => {
    e.preventDefault();
    e.stopPropagation();
    saveCurrentSelection();

    if (activeDropdown === id) {
      setActiveDropdown(null);
      return;
    }

    if (id === 'extraSpaces') {
      setSpaceCleanupScopeHint(hasActiveWordTextSelection() ? 'selection' : 'document');
    }

    // Smart scope auto-detection: all-selected -> 'wholeDoc', selected text -> 'selected', caret -> 'paragraph'
    if (
      id === 'fontFamily' ||
      id === 'fontWeight' ||
      id === 'fontSize' ||
      id === 'letterSpacing' ||
      id === 'wordSpacing'
    ) {
      const allSel = isAllDocSelected();
      const sel = window.getSelection();
      const hasSel = (sel && sel.rangeCount > 0 && !sel.isCollapsed) || (savedSelectionRef.current && !savedSelectionRef.current.collapsed);
      const detected = allSel ? 'wholeDoc' : (hasSel ? 'selected' : 'paragraph');
      if (id === 'fontFamily') {
        setFontScope(detected);
      } else if (id === 'fontWeight') {
        setFontWeightScope(detected);
      } else if (id === 'fontSize') {
        setFontSizeScope(detected);
      } else if (id === 'letterSpacing') {
        setLetterSpacingScope(detected);
      } else if (id === 'wordSpacing') {
        setWordSpacingScope(detected);
      }
    }

    const rect = e.currentTarget.getBoundingClientRect();
    const openUpward = rect.top > window.innerHeight * 0.55;
    let right = window.innerWidth - rect.right;
    if (right + 250 > window.innerWidth) {
      right = Math.max(8, window.innerWidth - 250);
    }
    if (right < 8) right = 8;
    setDropdownCoords(
      openUpward
        ? {
            bottom: Math.max(8, window.innerHeight - rect.top + 6),
            right,
            maxHeight: Math.max(180, rect.top - 16),
          }
        : {
            top: rect.bottom + 6,
            right,
            maxHeight: Math.max(180, window.innerHeight - rect.bottom - 16),
          }
    );
    setActiveDropdown(id);
  };

  // Helper to get full multi-page document HTML (stripping temporary spellcheck highlight wrappers)
  const getFullDocHtml = () => {
    const liveDoc = getLatestDocState ? getLatestDocState() : docState;
    const pages = Array.from(document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]'));
    if (pages.length === 0) {
      const single = document.getElementById('word-body-editable');
      return stripSpellcheckMarkupFromHtml(single ? single.innerHTML : liveDoc.contentHtml);
    }
    const metrics = calculateUnifiedPaperDimensionsAndScale(liveDoc);
    const currentMeta = calculateUnifiedDocumentPagesWithMeta(liveDoc.contentHtml, metrics);
    const mountedByIdx = new Map<number, string>();
    pages.forEach((p, domIdx) => {
      const clone = p.cloneNode(true) as HTMLElement;
      clone.querySelectorAll('[data-page-break="true"], .word-page-break').forEach((el) => el.remove());
      const attr = p.getAttribute('data-page-index');
      const idx = attr !== null ? parseInt(attr, 10) : domIdx;
      if (!Number.isNaN(idx)) {
        mountedByIdx.set(idx, stripSpellcheckMarkupFromHtml(clone.innerHTML));
      }
    });
    const total = Math.max(currentMeta.pages.length, pages.length);
    const chunks: string[] = [];
    for (let i = 0; i < total; i++) {
      chunks.push(mountedByIdx.get(i) ?? currentMeta.pages[i] ?? '<p><br></p>');
    }
    return stripSpellcheckMarkupFromHtml(
      reassembleLinkedDocumentHtml(chunks, currentMeta.manualBreakAfter, MANUAL_PAGE_BREAK_HTML)
    );
  };

  const isAllDocSelected = (): boolean =>
    Boolean(typeof document !== 'undefined' && document.querySelector('[data-doc-editor="true"][data-all-selected="true"]'));

  const dispatchReflow = () => {
    try {
      window.dispatchEvent(new CustomEvent('word-force-reflow-pagination', { detail: { pageIndex: 0 } }));
    } catch {}
  };

  const handleCleanupExtraSpaces = (cleanupMode: WhitespaceCleanupMode) => {
    restoreSelection();
    window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    const res = cleanupExtraWhitespaceInWord({ mode: cleanupMode, scope: 'auto' });
    setActiveDropdown(null);
    if (res.changed) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      window.dispatchEvent(new CustomEvent('word-force-reflow-pagination', { detail: { pageIndex: 0 } }));
      setSpaceCleanupStatus(
        cleanupMode === 'normalize'
          ? `تم توحيد المسافات (${res.scope === 'selection' ? 'النص المحدد' : 'كامل المستند'}) ✓`
          : `تم حذف المسافات (${res.scope === 'selection' ? 'النص المحدد' : 'كامل المستند'}) ✓`
      );
    } else {
      setSpaceCleanupStatus('لا توجد مسافات زائدة في النطاق المحدد');
    }
    setTimeout(() => setSpaceCleanupStatus(null), 2400);
  };

  // Execute standard formatting
  const handleFormat = (command: string, value: string = '') => {
    restoreSelection();
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (editor && document.activeElement !== editor) {
      editor.focus({ preventScroll: true });
      restoreSelection();
    }

    try {
      document.execCommand('styleWithCSS', false, 'true');
      document.execCommand(command, false, value);
    } catch (err) {}
    if (editor && (command === 'insertOrderedList' || command === 'insertUnorderedList' || command === 'indent' || command === 'outdent')) {
      const activeSel = window.getSelection();
      const activeNode = activeSel?.anchorNode;
      const activeEl = activeNode?.nodeType === 1 ? (activeNode as HTMLElement) : activeNode?.parentElement;
      normalizeEditorListsDirection(editor, docState.direction || 'rtl', { targetElement: activeEl || null });
    }
    saveCurrentSelection();

    if (editor) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      editor.dispatchEvent(new Event('input', { bubbles: true }));
    }
  };

  // دالة لإدراج أو تبديل التنقيط في السطر الحالي أو النص المحدد
  const handleToggleBullets = () => {
    restoreSelection();
    let selection = window.getSelection();

    // في حال لم يكن هناك تحديد نشط مسبقاً، نضع المؤشر داخل حاوية المحرر تلقائياً
    if (!selection || selection.rangeCount === 0) {
      const fallbackEditor =
        (document.querySelector('.editor-content[contenteditable="true"]') as HTMLElement | null) ||
        (document.querySelector('[data-doc-editor="true"]') as HTMLElement | null) ||
        document.getElementById('word-body-editable');
      if (fallbackEditor && selection) {
        fallbackEditor.focus({ preventScroll: true });
        const fallbackRange = document.createRange();
        fallbackRange.selectNodeContents(fallbackEditor);
        fallbackRange.collapse(false);
        selection.removeAllRanges();
        selection.addRange(fallbackRange);
      }
    }

    selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) return;

    const range = selection.getRangeAt(0);
    const container = range.commonAncestorContainer;

    // التأكد من أن التحديد داخل حاوية المحرر
    const editorElement =
      container.nodeType === 1
        ? ((container as HTMLElement).closest('.editor-content, [data-doc-editor="true"]') as HTMLElement | null)
        : (container.parentElement?.closest('.editor-content, [data-doc-editor="true"]') as HTMLElement | null);

    if (!editorElement) return;

    if (document.activeElement !== editorElement) {
      editorElement.focus({ preventScroll: true });
      selection.removeAllRanges();
      selection.addRange(range);
    }

    try {
      document.execCommand('insertUnorderedList', false, undefined);
      const updatedSel = window.getSelection();
      const anchorNode = updatedSel?.anchorNode;
      const anchorEl = anchorNode?.nodeType === 1 ? (anchorNode as HTMLElement) : anchorNode?.parentElement;
      const ul = anchorEl?.closest('ul');
      if (ul && editorElement.contains(ul)) {
        ul.style.listStyleType = 'disc';
      }
      normalizeEditorListsDirection(editorElement, docState.direction || 'rtl', { targetElement: anchorEl || null });
      setIsUnorderedListActive(Boolean(ul && editorElement.contains(ul)) || document.queryCommandState('insertUnorderedList'));
    } catch (err) {
      console.warn('Toggle bullets notice:', err);
    }

    saveCurrentSelection();
    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editorElement.dispatchEvent(new Event('input', { bubbles: true }));
  };

  // Apply custom paragraph numbering styles (decimal, arabic-indic, abjad, roman, alpha, legal-ordinal, restart, none)
  const applyNumberingStyle = (styleId: string) => {
    restoreSelection();
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (editor) editor.focus();
    restoreSelection();

    try {
      if (styleId === 'none') {
        if (document.queryCommandState('insertOrderedList')) {
          document.execCommand('insertOrderedList', false, '');
        }
        setIsOrderedListActive(false);
      } else if (styleId === 'restart') {
        const sel = window.getSelection();
        const node = sel?.anchorNode;
        const el = node?.nodeType === 1 ? (node as HTMLElement) : node?.parentElement;
        const ol = el?.closest('ol');
        if (ol) {
          ol.setAttribute('start', '1');
        } else {
          document.execCommand('insertOrderedList', false, '');
        }
      } else if (styleId === 'legal-ordinal') {
        // Insert or prefix formal Arabic legal ordinal items
        const ordinals = ['أولاً:', 'ثانياً:', 'ثالثاً:', 'رابعاً:', 'خامساً:', 'سادساً:'];
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0) {
          let node: Node | null = sel.anchorNode;
          if (node?.nodeType === Node.TEXT_NODE) node = node.parentElement;
          const block = (node as HTMLElement)?.closest('p, div, li');
          if (block && editor?.contains(block)) {
            const currentText = block.textContent?.trim() || '';
            const alreadyPrefixed = ordinals.some((o) => currentText.startsWith(o));
            if (!alreadyPrefixed) {
              // Count previous legal ordinal siblings
              let idx = 0;
              let prev = block.previousElementSibling;
              while (prev) {
                const t = prev.textContent?.trim() || '';
                if (ordinals.some((o) => t.startsWith(o))) idx++;
                prev = prev.previousElementSibling;
              }
              const prefix = ordinals[Math.min(idx, ordinals.length - 1)];
              block.innerHTML = `<strong style="color:#1e3a8a;">${prefix}</strong> ${block.innerHTML}`;
            }
          } else {
            const targetDir = docState.direction === 'ltr' ? 'ltr' : 'rtl';
            document.execCommand('insertHTML', false, `<p dir="${targetDir}" style="direction: ${targetDir}; text-align: ${targetDir === 'rtl' ? 'right' : 'left'};"><strong style="color:#1e3a8a;">أولاً:</strong> </p>`);
          }
        }
        setActiveNumberingStyle('legal-ordinal');
      } else {
        if (!document.queryCommandState('insertOrderedList')) {
          document.execCommand('insertOrderedList', false, '');
        }
        const sel = window.getSelection();
        const node = sel?.anchorNode;
        const el = node?.nodeType === 1 ? (node as HTMLElement) : node?.parentElement;
        const ol = el?.closest('ol') as HTMLOListElement | null;
        if (ol) {
          ol.setAttribute('data-numbering-style', styleId);
          const cssMap: Record<string, string> = {
            decimal: 'decimal',
            'decimal-leading-zero': 'decimal-leading-zero',
            'arabic-indic': 'arabic-indic',
            'arabic-abjad': 'arabic-indic',
            'upper-roman': 'upper-roman',
            'lower-roman': 'lower-roman',
            'upper-alpha': 'upper-alpha',
            'lower-alpha': 'lower-alpha',
          };
          ol.style.listStyleType = cssMap[styleId] || 'decimal';
          if (styleId === 'upper-alpha' || styleId === 'lower-alpha' || styleId === 'upper-roman' || styleId === 'lower-roman') {
            ol.setAttribute('type', styleId === 'upper-alpha' ? 'A' : styleId === 'lower-alpha' ? 'a' : styleId === 'upper-roman' ? 'I' : 'i');
          } else {
            ol.setAttribute('type', '1');
          }
          normalizeEditorListsDirection(editor || ol, docState.direction || 'rtl', { targetElement: ol });
        }
        setActiveNumberingStyle(styleId);
        setIsOrderedListActive(true);
      }
    } catch (err) {
      console.warn('Numbering style notice:', err);
    }

    saveCurrentSelection();
    if (editor) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      editor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    setActiveDropdown(null);
  };

  // Clear all formatting (إزالة التنسيق والتحويل إلى فقرة p عادية)
  const handleClearFormatting = () => {
    restoreSelection();
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (editor) editor.focus();
    restoreSelection();

    clearFormattingInParagraphs(docState.lineSpacing || 1.6);

    if (editor) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      editor.dispatchEvent(new Event('input', { bubbles: true }));
      dispatchReflow();
    }
    setActiveDropdown(null);
  };

  // Helper: collect all paragraph/block elements intersecting a range or containing caret
  const getIntersectingBlocks = (
    range: Range | null,
    editors: NodeListOf<HTMLElement>
  ): HTMLElement[] => {
    const blocks: HTMLElement[] = [];
    const seen = new Set<HTMLElement>();
    const BLOCK_SELECTOR = 'p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote';

    if (range) {
      if (!range.collapsed) {
        editors.forEach((ed) => {
          ed.querySelectorAll<HTMLElement>(BLOCK_SELECTOR).forEach((el) => {
            try {
              if (range.intersectsNode(el) && !seen.has(el)) {
                seen.add(el);
                blocks.push(el);
              }
            } catch {}
          });
        });
      }
      if (blocks.length === 0) {
        let node: Node | null = range.startContainer;
        while (node && !(node instanceof HTMLElement && node.hasAttribute('data-doc-editor'))) {
          if (
            node.nodeType === 1 &&
            ['P', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'DIV', 'LI', 'TD', 'TH', 'BLOCKQUOTE'].includes(
              (node as HTMLElement).tagName
            )
          ) {
            const el = node as HTMLElement;
            if (!seen.has(el)) {
              seen.add(el);
              blocks.push(el);
            }
            break;
          }
          node = node.parentNode;
        }
      }
    }
    return blocks;
  };

  // Helper: apply an inline CSS property cleanly across single-line OR multi-paragraph selections
  const applyInlineStyleToRange = (
    rawRange: Range,
    prop: 'fontFamily' | 'fontWeight' | 'fontSize' | 'letterSpacing' | 'wordSpacing',
    value: string
  ) => {
    // منع تقطيع الكلمة الواحدة إلى عناصر/وسوم منفصلة عند تطبيق تباعد الكلمات أو الأحرف
    const effectiveRange =
      (prop === 'letterSpacing' || prop === 'wordSpacing') && !rawRange.collapsed
        ? snapRangeToWholeWordBoundaries(rawRange)
        : rawRange;

    const sel = window.getSelection();
    if (sel) {
      sel.removeAllRanges();
      sel.addRange(effectiveRange);
    }

    const fragmentCheck = effectiveRange.cloneContents();
    const hasBlockNodes = Boolean(
      fragmentCheck.querySelector('p, h1, h2, h3, h4, h5, h6, div, li, td, th, blockquote, table')
    );

    if (!hasBlockNodes) {
      const fragText = fragmentCheck.textContent || '';
      const resolvedValue =
        prop === 'letterSpacing' && isArabicTextPresent(fragText) ? '0px' : value;

      // Single inline selection within one paragraph/block
      const extracted = effectiveRange.extractContents();
      extracted.querySelectorAll<HTMLElement>('*').forEach((child) => {
        if (prop === 'fontFamily') {
          child.style.fontFamily = '';
          if (child.tagName === 'FONT') child.removeAttribute('face');
        } else if (prop === 'fontSize') {
          child.style.fontSize = '';
          if (child.tagName === 'FONT') child.removeAttribute('size');
        } else if (prop === 'letterSpacing') {
          child.style.letterSpacing = '';
        } else if (prop === 'wordSpacing') {
          child.style.wordSpacing = '';
        } else {
          if (child.tagName === 'STRONG' || child.tagName === 'B') {
            child.style.fontWeight = 'inherit';
            child.style.fontVariationSettings = 'inherit';
          }
          if (child.style) {
            child.style.fontWeight = '';
            child.style.fontVariationSettings = '';
            child.style.removeProperty('-webkit-text-stroke');
            child.style.webkitTextStroke = '';
            child.removeAttribute('data-font-weight');
          }
        }
      });

      const span = document.createElement('span');
      span.setAttribute('data-inline-styled', 'true');
      if (prop === 'fontFamily') {
        span.style.fontFamily = value;
      } else if (prop === 'fontSize') {
        span.style.fontSize = value;
      } else if (prop === 'letterSpacing') {
        span.style.letterSpacing = resolvedValue;
      } else if (prop === 'wordSpacing') {
        span.style.wordSpacing = value;
      } else {
        applyWeightToElement(span, value);
      }
      span.appendChild(extracted);
      effectiveRange.insertNode(span);

      const newRange = document.createRange();
      newRange.selectNodeContents(span);
      sel?.removeAllRanges();
      sel?.addRange(newRange);
      savedSelectionRef.current = newRange.cloneRange();
      return;
    }

    // Multi-block selection: walk every text node inside range so block tags (<p>, <li>, etc.) stay intact
    const textNodes: Text[] = [];
    const walker = document.createTreeWalker(
      effectiveRange.commonAncestorContainer,
      NodeFilter.SHOW_TEXT,
      {
        acceptNode: (n) => {
          if (!n.nodeValue || !n.nodeValue.length) return NodeFilter.FILTER_SKIP;
          try {
            return effectiveRange.intersectsNode(n)
              ? NodeFilter.FILTER_ACCEPT
              : NodeFilter.FILTER_SKIP;
          } catch {
            return NodeFilter.FILTER_SKIP;
          }
        },
      }
    );
    let current = walker.nextNode() as Text | null;
    while (current) {
      textNodes.push(current);
      current = walker.nextNode() as Text | null;
    }

    const createdSpans: HTMLElement[] = [];
    const origStartContainer = effectiveRange.startContainer;
    const origStartOffset = effectiveRange.startOffset;
    const origEndContainer = effectiveRange.endContainer;
    const origEndOffset = effectiveRange.endOffset;

    textNodes.forEach((textNode) => {
      const len = textNode.nodeValue?.length || 0;
      if (len === 0) return;
      const startOff = textNode === origStartContainer ? origStartOffset : 0;
      const endOff = textNode === origEndContainer ? origEndOffset : len;
      if (endOff <= startOff) return;

      let targetText = textNode;
      if (endOff < targetText.length) {
        targetText.splitText(endOff);
      }
      if (startOff > 0) {
        targetText = targetText.splitText(startOff);
      }
      if (!targetText.nodeValue || !targetText.nodeValue.trim().length) {
        if (!targetText.nodeValue) return;
      }

      const nodeValueCss =
        prop === 'letterSpacing' && isArabicTextPresent(targetText.nodeValue || '') ? '0px' : value;

      const parent = targetText.parentElement;
      if (parent && (parent.tagName === 'STRONG' || parent.tagName === 'B')) {
        parent.style.fontWeight = 'inherit';
        parent.style.fontVariationSettings = 'inherit';
      }

      if (
        parent &&
        parent.tagName === 'SPAN' &&
        parent.childNodes.length === 1 &&
        parent.getAttribute('data-inline-styled') === 'true'
      ) {
        if (prop === 'fontFamily') parent.style.fontFamily = value;
        else if (prop === 'fontSize') parent.style.fontSize = value;
        else if (prop === 'letterSpacing') parent.style.letterSpacing = nodeValueCss;
        else if (prop === 'wordSpacing') parent.style.wordSpacing = value;
        else applyWeightToElement(parent, value);
        createdSpans.push(parent);
      } else {
        const span = document.createElement('span');
        span.setAttribute('data-inline-styled', 'true');
        if (prop === 'fontFamily') span.style.fontFamily = value;
        else if (prop === 'fontSize') span.style.fontSize = value;
        else if (prop === 'letterSpacing') span.style.letterSpacing = nodeValueCss;
        else if (prop === 'wordSpacing') span.style.wordSpacing = value;
        else applyWeightToElement(span, value);
        targetText.parentNode?.insertBefore(span, targetText);
        span.appendChild(targetText);
        createdSpans.push(span);
      }
    });

    if (createdSpans.length > 0 && sel) {
      const newRange = document.createRange();
      newRange.setStartBefore(createdSpans[0]);
      newRange.setEndAfter(createdSpans[createdSpans.length - 1]);
      sel.removeAllRanges();
      sel.addRange(newRange);
      savedSelectionRef.current = newRange.cloneRange();
    }
  };

  // Apply Font Family smoothly to selection, active paragraph(s), or whole document
  const applyFontFamily = (
    familyValue: string,
    explicitScope?: 'selected' | 'paragraph' | 'wholeDoc',
    optionalWeight?: string
  ) => {
    const allSelected = isAllDocSelected();
    let scope = explicitScope || (allSelected ? 'wholeDoc' : fontScope);
    restoreSelection();
    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0
        ? sel.getRangeAt(0)
        : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);

    // If user chose 'selected' with no highlighted text, smoothly apply to current paragraph instead of whole doc
    if (!explicitScope && allSelected) {
      scope = 'wholeDoc';
    } else if (scope === 'selected' && !hasSelection) {
      scope = 'paragraph';
    }

    const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');
    const isHandwriting = isHandwritingFontFamily(familyValue);
    ensureDocumentFontsLoaded([familyValue], 1200).catch(() => {});

    const catalogMeta = findFontCatalogEntry(familyValue, optionalWeight);
    setRecentFonts(
      recordRecentFontUsage({
        value: familyValue,
        weight: optionalWeight || catalogMeta?.weight,
        name: catalogMeta?.name,
        shortName: catalogMeta?.shortName,
        sample: catalogMeta?.sample,
        tag: catalogMeta?.tag,
        isHandwriting: isHandwriting || Boolean(catalogMeta?.isHandwriting),
      })
    );

    if (scope === 'wholeDoc') {
      allEditors.forEach((ed) => {
        ed.style.fontFamily = familyValue;
        if (optionalWeight) ed.style.fontWeight = optionalWeight;
        if (isHandwriting) {
          ed.setAttribute('data-handwriting-font', 'true');
        } else {
          ed.removeAttribute('data-handwriting-font');
        }
        ed.querySelectorAll<HTMLElement>('span, p, div, h1, h2, h3, h4, h5, h6, li, td, th, font, strong, b, em, i, u').forEach((htmlEl) => {
          if (htmlEl.style && htmlEl.style.fontFamily) {
            htmlEl.style.fontFamily = '';
          }
          if (htmlEl.hasAttribute('data-handwriting-font')) {
            htmlEl.removeAttribute('data-handwriting-font');
          }
          if (htmlEl.tagName === 'FONT') {
            htmlEl.removeAttribute('face');
          }
          if (optionalWeight && (htmlEl.style.fontWeight || htmlEl.tagName === 'STRONG' || htmlEl.tagName === 'B')) {
            htmlEl.style.fontWeight = optionalWeight;
          }
        });
      });
      setActiveCaretFontFamily(familyValue);
      if (optionalWeight) setActiveCaretFontWeight(normalizeWeightValue(optionalWeight));
      onUpdateDoc({
        fontFamily: familyValue,
        ...(optionalWeight
          ? {
              fontWeight: normalizeWeightValue(optionalWeight),
              isBold: Number(optionalWeight) >= 600,
            }
          : {}),
        contentHtml: getFullDocHtml(),
      });
    } else if (scope === 'paragraph') {
      const targetBlocks = getIntersectingBlocks(effectiveRange, allEditors);
      if (targetBlocks.length > 0) {
        targetBlocks.forEach((block) => {
          block.style.fontFamily = familyValue;
          if (optionalWeight) block.style.fontWeight = optionalWeight;
          if (isHandwriting) {
            block.setAttribute('data-handwriting-font', 'true');
          } else {
            block.removeAttribute('data-handwriting-font');
          }
          block.querySelectorAll<HTMLElement>('span, font, strong, b, em, i, u').forEach((child) => {
            child.style.fontFamily = '';
            if (child.hasAttribute('data-handwriting-font')) {
              child.removeAttribute('data-handwriting-font');
            }
            if (child.tagName === 'FONT') child.removeAttribute('face');
            if (optionalWeight && (child.style.fontWeight || child.tagName === 'STRONG' || child.tagName === 'B')) {
              child.style.fontWeight = optionalWeight;
            }
          });
        });
      } else {
        allEditors.forEach((ed) => {
          ed.style.fontFamily = familyValue;
          if (optionalWeight) ed.style.fontWeight = optionalWeight;
          if (isHandwriting) {
            ed.setAttribute('data-handwriting-font', 'true');
          } else {
            ed.removeAttribute('data-handwriting-font');
          }
        });
      }
      setActiveCaretFontFamily(familyValue);
      if (optionalWeight) setActiveCaretFontWeight(normalizeWeightValue(optionalWeight));
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    } else if (hasSelection && effectiveRange) {
      try {
        applyInlineStyleToRange(effectiveRange, 'fontFamily', familyValue);
        const updatedRange = window.getSelection()?.rangeCount ? window.getSelection()!.getRangeAt(0) : effectiveRange;
        if (optionalWeight && updatedRange) {
          applyInlineStyleToRange(updatedRange, 'fontWeight', optionalWeight);
        }
      } catch {
        try {
          document.execCommand('styleWithCSS', false, 'true');
          document.execCommand('fontName', false, familyValue);
        } catch {}
      }
      setActiveCaretFontFamily(familyValue);
      if (optionalWeight) setActiveCaretFontWeight(normalizeWeightValue(optionalWeight));
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    }

    const activeEditor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
      document.getElementById('word-body-editable');
    if (activeEditor) {
      activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    dispatchReflow();
  };

  // Apply Font Weight / Thickness smoothly to selection, active paragraph(s), or whole document
  const applyFontWeight = (
    weightValue: string,
    explicitScope?: 'selected' | 'paragraph' | 'wholeDoc'
  ) => {
    const normalizedWeight = normalizeWeightValue(weightValue);
    const allSelected = isAllDocSelected();
    let scope = explicitScope || (allSelected ? 'wholeDoc' : fontWeightScope);
    restoreSelection();
    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0
        ? sel.getRangeAt(0)
        : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);

    if (!explicitScope && allSelected) {
      scope = 'wholeDoc';
    } else if (scope === 'selected' && !hasSelection) {
      scope = 'paragraph';
    }

    const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');

    if (scope === 'wholeDoc') {
      allEditors.forEach((ed) => {
        applyWeightToElement(ed, normalizedWeight);
        ed.querySelectorAll<HTMLElement>('span, p, div, h1, h2, h3, h4, h5, h6, li, td, th, strong, b').forEach((el) => {
          if (el.tagName === 'STRONG' || el.tagName === 'B') {
            el.style.fontWeight = 'inherit';
            el.style.fontVariationSettings = 'inherit';
          }
          if (el.style && (el.style.fontWeight || el.getAttribute('data-font-weight'))) {
            el.style.fontWeight = '';
            el.style.fontVariationSettings = '';
            el.style.removeProperty('-webkit-text-stroke');
            el.style.webkitTextStroke = '';
            el.removeAttribute('data-font-weight');
          }
        });
      });
      setActiveCaretFontWeight(normalizedWeight);
      onUpdateDoc({
        fontWeight: normalizedWeight,
        isBold: Number(normalizedWeight) >= 600,
        contentHtml: getFullDocHtml(),
      });
    } else if (scope === 'paragraph') {
      const targetBlocks = getIntersectingBlocks(effectiveRange, allEditors);
      if (targetBlocks.length > 0) {
        targetBlocks.forEach((block) => {
          applyWeightToElement(block, normalizedWeight);
          block.querySelectorAll<HTMLElement>('span, strong, b').forEach((child) => {
            if (child.tagName === 'STRONG' || child.tagName === 'B') {
              child.style.fontWeight = 'inherit';
              child.style.fontVariationSettings = 'inherit';
            }
            if (child.style && (child.style.fontWeight || child.getAttribute('data-font-weight'))) {
              child.style.fontWeight = '';
              child.style.fontVariationSettings = '';
              child.style.removeProperty('-webkit-text-stroke');
              child.style.webkitTextStroke = '';
              child.removeAttribute('data-font-weight');
            }
          });
        });
      } else {
        const activeEd =
          (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
          (document.querySelector('[data-doc-editor="true"]') as HTMLElement) ||
          document.getElementById('word-body-editable');
        if (activeEd) {
          const firstBlock = activeEd.querySelector('p, div, h1, h2, h3, li');
          if (firstBlock) {
            applyWeightToElement(firstBlock as HTMLElement, normalizedWeight);
          } else {
            applyWeightToElement(activeEd, normalizedWeight);
          }
        }
      }
      setActiveCaretFontWeight(normalizedWeight);
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    } else if (hasSelection && effectiveRange) {
      try {
        applyInlineStyleToRange(effectiveRange, 'fontWeight', normalizedWeight);
      } catch {
        try {
          document.execCommand('styleWithCSS', false, 'true');
          document.execCommand('bold', false);
        } catch {}
      }
      setActiveCaretFontWeight(normalizedWeight);
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    }

    const activeEditor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
      (document.querySelector('[data-doc-editor="true"]') as HTMLElement) ||
      document.getElementById('word-body-editable');
    if (activeEditor) {
      activeEditor.focus({ preventScroll: true });
      if (savedSelectionRef.current && sel) {
        try {
          sel.removeAllRanges();
          sel.addRange(savedSelectionRef.current);
        } catch {}
      }
      activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    dispatchReflow();
  };

  const handleBoldToggle = () => {
    restoreSelection();
    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);
    const currentlyBold = Number(normalizeWeightValue(activeCaretFontWeight)) >= 600;
    const targetScope = (fontWeightScope === 'wholeDoc' || isAllDocSelected()) ? 'wholeDoc' : (hasSelection ? 'selected' : 'paragraph');
    applyFontWeight(currentlyBold ? '400' : '700', targetScope);
  };

  const stepFontWeight = (delta: 1 | -1) => {
    restoreSelection();
    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);

    const weights = FONT_WEIGHT_OPTIONS.map((w) => w.value);
    const currentNorm = normalizeWeightValue(activeCaretFontWeight);
    const nearestIdx = weights.reduce(
      (best, w, i) =>
        Math.abs(parseInt(w, 10) - parseInt(currentNorm, 10)) <
        Math.abs(parseInt(weights[best], 10) - parseInt(currentNorm, 10))
          ? i
          : best,
      0
    );
    const nextIdx = Math.max(0, Math.min(weights.length - 1, nearestIdx + delta));

    const targetScope = (fontWeightScope === 'wholeDoc' || isAllDocSelected()) ? 'wholeDoc' : (hasSelection ? 'selected' : 'paragraph');
    applyFontWeight(weights[nextIdx], targetScope);
  };

  // Apply Letter Spacing (تباعد الأحرف) or Word Spacing (تباعد الكلمات) to selection, paragraph, or whole document
  const applyTypographySpacing = (
    kind: 'letterSpacing' | 'wordSpacing',
    rawValue: number,
    unit: 'px' | 'em' | 'pt',
    explicitScope?: 'selected' | 'paragraph' | 'wholeDoc'
  ) => {
    const cleanVal = Math.round(rawValue * 100) / 100;
    const cssVal = cleanVal === 0 ? '0px' : `${cleanVal}${unit}`;
    const allSelected = isAllDocSelected();
    let scope =
      explicitScope ||
      (allSelected ? 'wholeDoc' : kind === 'letterSpacing' ? letterSpacingScope : wordSpacingScope);

    restoreSelection();
    window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));

    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);

    if (!explicitScope && allSelected) {
      scope = 'wholeDoc';
    } else if (scope === 'selected' && !hasSelection) {
      scope = 'paragraph';
    }

    const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');
    let arabicProtectedNotice = false;

    if (scope === 'wholeDoc') {
      allEditors.forEach((ed) => {
        if (kind === 'letterSpacing') {
          const edDir = (ed.getAttribute('dir') || docState.direction || 'rtl').toLowerCase();
          const hasArabic = isArabicTextPresent(ed.textContent || '');
          if ((edDir === 'rtl' || hasArabic) && cleanVal !== 0) {
            ed.style.letterSpacing = '0px';
            arabicProtectedNotice = true;
          } else {
            ed.style.letterSpacing = cssVal;
          }
        } else {
          ed.style.wordSpacing = cssVal;
        }
        ed.querySelectorAll<HTMLElement>('span, p, div, h1, h2, h3, h4, h5, h6, li, td, th, font, strong, b, em, i, u').forEach((el) => {
          if (el.style) {
            if (kind === 'letterSpacing') {
              const elDir = (el.getAttribute('dir') || el.closest('[dir]')?.getAttribute('dir') || docState.direction || 'rtl').toLowerCase();
              const hasArabic = isArabicTextPresent(el.textContent || '');
              if (elDir === 'rtl' || hasArabic) {
                if (el.style.letterSpacing) el.style.letterSpacing = '0px';
              } else if (cleanVal !== 0) {
                el.style.letterSpacing = cssVal;
              } else if (el.style.letterSpacing) {
                el.style.letterSpacing = '';
              }
            }
            if (kind === 'wordSpacing' && el.style.wordSpacing) el.style.wordSpacing = '';
          }
        });
      });

      if (kind === 'letterSpacing') {
        const lsUnit: 'px' | 'em' = unit === 'em' ? 'em' : 'px';
        const effectiveStored = arabicProtectedNotice ? 0 : cleanVal;
        setActiveCaretLetterSpacing({ value: effectiveStored, unit: lsUnit });
        onUpdateDoc({
          letterSpacing: effectiveStored,
          letterSpacingUnit: lsUnit,
          contentHtml: getFullDocHtml(),
        });
      } else {
        const wsUnit: 'px' | 'em' | 'pt' = unit === 'em' || unit === 'pt' ? unit : 'px';
        setActiveCaretWordSpacing({ value: cleanVal, unit: wsUnit });
        onUpdateDoc({
          wordSpacing: cleanVal,
          wordSpacingUnit: wsUnit,
          contentHtml: getFullDocHtml(),
        });
      }
    } else if (scope === 'paragraph') {
      const targetBlocks = getIntersectingBlocks(effectiveRange, allEditors);
      if (targetBlocks.length > 0) {
        targetBlocks.forEach((blk) => {
          if (kind === 'letterSpacing') {
            const blkDir = (blk.getAttribute('dir') || blk.style.direction || docState.direction || 'rtl').toLowerCase();
            const hasArabic = isArabicTextPresent(blk.textContent || '');
            if ((blkDir === 'rtl' || hasArabic) && cleanVal !== 0) {
              blk.style.letterSpacing = '0px';
              arabicProtectedNotice = true;
            } else {
              blk.style.letterSpacing = cssVal;
            }
          } else {
            blk.style.wordSpacing = cssVal;
          }
          blk.querySelectorAll<HTMLElement>('span, font, strong, b, em, i, u').forEach((child) => {
            if (child.style) {
              if (kind === 'letterSpacing' && child.style.letterSpacing) child.style.letterSpacing = '';
              if (kind === 'wordSpacing' && child.style.wordSpacing) child.style.wordSpacing = '';
            }
          });
        });
      } else {
        allEditors.forEach((ed) => {
          if (kind === 'letterSpacing') {
            const hasArabic = isArabicTextPresent(ed.textContent || '');
            if ((docState.direction !== 'ltr' || hasArabic) && cleanVal !== 0) {
              ed.style.letterSpacing = '0px';
              arabicProtectedNotice = true;
            } else {
              ed.style.letterSpacing = cssVal;
            }
          } else {
            ed.style.wordSpacing = cssVal;
          }
        });
      }
      if (kind === 'letterSpacing') {
        setActiveCaretLetterSpacing({
          value: arabicProtectedNotice ? 0 : cleanVal,
          unit: unit === 'em' ? 'em' : 'px',
        });
      } else {
        setActiveCaretWordSpacing({ value: cleanVal, unit });
      }
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    } else if (hasSelection && effectiveRange) {
      const hasArabicSel = isArabicTextPresent(effectiveRange.toString());
      if (kind === 'letterSpacing' && hasArabicSel && cleanVal !== 0) {
        arabicProtectedNotice = true;
      }
      applyInlineStyleToRange(effectiveRange, kind, cssVal);
      if (kind === 'letterSpacing') {
        setActiveCaretLetterSpacing({
          value: arabicProtectedNotice ? 0 : cleanVal,
          unit: unit === 'em' ? 'em' : 'px',
        });
      } else {
        setActiveCaretWordSpacing({ value: cleanVal, unit });
      }
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    }

    if (arabicProtectedNotice) {
      setLineFitFeedback('تظل الحروف العربية عند 0px لحفظ الاتصال؛ استخدم «احتواء ضمن الأسطر» أو «الكشيدة».');
      setTimeout(() => setLineFitFeedback(null), 3000);
    }

    const activeEditor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
      (document.querySelector('[data-doc-editor="true"]') as HTMLElement) ||
      document.getElementById('word-body-editable');
    if (activeEditor) {
      activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    dispatchReflow();
  };

  // تطبيق ميزة «احتواء ضمن الأسطر / السطر المحدد» المرتبطة بحدود A4 (210×297mm)
  const handleApplyLineFit = (params: {
    scope: LineFitScope;
    mode?: LineFitMode;
    stepDelta?: number;
    stepLevel?: number;
    preset?: LineFitPreset;
    kashidaLevelOverride?: KashidaLevel;
    useKashidaOverride?: boolean;
    reset?: boolean;
  }) => {
    restoreSelection();
    window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));

    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const allSelected = isAllDocSelected();
    const targetScope: LineFitScope = allSelected ? 'wholeDoc' : params.scope;
    const targetMode = params.mode || lineFitMode;
    const useK = params.useKashidaOverride ?? lineFitUseKashida;
    const kLevel = params.kashidaLevelOverride ?? lineFitKashidaChoice;

    const latestDoc = getLatestDocState ? getLatestDocState() : docState;
    const metrics = resolveWordDocumentMetrics(latestDoc);

    const res = applyA4LineFitToEditor({
      mode: targetMode,
      scope: targetScope,
      stepDelta: params.stepDelta,
      stepLevel: params.stepLevel,
      preset: params.preset,
      useSmartKashida: useK,
      kashidaLevel: kLevel,
      printableWidthPx: metrics.printableWidthPx,
      range: effectiveRange,
      reset: params.reset,
    });

    if (params.mode) setLineFitMode(params.mode);
    if (params.kashidaLevelOverride !== undefined) setLineFitKashidaChoice(params.kashidaLevelOverride);
    if (params.useKashidaOverride !== undefined) setLineFitUseKashida(params.useKashidaOverride);

    if (res.applied) {
      setLineFitStep(res.stepLevel);
      setActiveCaretWordSpacing({ value: res.wordSpacingPx, unit: 'px' });
      if (res.kashidaApplied !== 'none') {
        setKashidaLevel(res.kashidaApplied);
        setActiveAlign('justify');
      } else if (params.reset) {
        const st = getActiveParagraphAlignment();
        setActiveAlign(st.alignment);
        setKashidaLevel(st.kashidaLevel);
      }
      saveCurrentSelection();
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      dispatchReflow();
    }

    setLineFitFeedback(res.message);
    setTimeout(() => setLineFitFeedback(null), 2800);
  };

  const renderLineFitSection = (activeScope: 'selected' | 'paragraph' | 'wholeDoc') => (
    <div className="pt-2 border-t border-sky-200/80 space-y-1.5 bg-sky-50/55 -mx-1 px-2 py-1.5 rounded-lg border border-sky-100">
      <div className="flex items-center justify-between gap-1">
        <span className="font-black text-sky-900 text-[10.5px] flex items-center gap-1">
          <Sparkles className="w-3 h-3 text-amber-600 shrink-0" />
          <span>احتواء ضمن الأسطر (A4)</span>
        </span>
        <button
          type="button"
          onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
          onClick={() => handleApplyLineFit({ scope: activeScope, reset: true })}
          className="text-[9.5px] font-bold text-rose-600 hover:underline cursor-pointer"
        >
          إلغاء الاحتواء
        </button>
      </div>

      {/* اختيار الوضع: ضم وإعادة التدفق مقابل تمدد/انكماش الاحتواء */}
      <div className="grid grid-cols-2 gap-1 bg-white/90 p-0.5 rounded-lg border border-sky-200/80 text-[9.5px] font-bold">
        <button
          type="button"
          onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
          onClick={() => handleApplyLineFit({ scope: activeScope, mode: 'reflow_pull', preset: 'auto' })}
          className={`py-1 px-1 rounded text-center cursor-pointer transition ${
            lineFitMode === 'reflow_pull'
              ? 'bg-sky-700 text-white shadow-2xs'
              : 'text-slate-700 hover:bg-sky-50'
          }`}
          title="سحب الأسطر الناقصة وتقليص الفراغات المتبقية"
        >
          ضم وإعادة التدفق
        </button>
        <button
          type="button"
          onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
          onClick={() => handleApplyLineFit({ scope: activeScope, mode: 'fit_stretch_shrink', preset: 'auto' })}
          className={`py-1 px-1 rounded text-center cursor-pointer transition ${
            lineFitMode === 'fit_stretch_shrink'
              ? 'bg-amber-600 text-white shadow-2xs'
              : 'text-slate-700 hover:bg-amber-50'
          }`}
          title="تمدد بالكشيدة ومعايرة تباعد الكلمات لاستواء الحواف"
        >
          تمدد/انكماش الاحتواء
        </button>
      </div>

      {/* تحكم سلس بالخطوة +/- */}
      <div className="flex items-center justify-between gap-1">
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => handleApplyLineFit({ scope: activeScope, mode: lineFitMode, stepDelta: -1 })}
          className="px-2 py-1 rounded border border-slate-300 bg-white hover:bg-slate-100 text-[10px] font-black cursor-pointer"
          title="تقليص / انكماش خطوة (-)"
        >
          − انكماش
        </button>
        <span className="font-mono text-[10px] font-bold px-1.5 py-0.5 rounded bg-white border border-sky-200 text-sky-900">
          {lineFitStep > 0 ? `+${lineFitStep}` : lineFitStep}
        </span>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => handleApplyLineFit({ scope: activeScope, mode: lineFitMode, stepDelta: 1 })}
          className="px-2 py-1 rounded border border-slate-300 bg-white hover:bg-slate-100 text-[10px] font-black cursor-pointer"
          title="تمديد / توسيع خطوة (+)"
        >
          + تمدد
        </button>
      </div>

      {/* اختصارات سريعة */}
      <div className="grid grid-cols-4 gap-1 text-[9px] font-bold">
        {[
          { label: 'ضغط', preset: 'tight' as const, mode: 'reflow_pull' as const },
          { label: 'تلقائي', preset: 'auto' as const, mode: lineFitMode },
          { label: 'متوازن', preset: 'balanced' as const, mode: 'fit_stretch_shrink' as const },
          { label: 'ملء السطر', preset: 'full' as const, mode: 'fit_stretch_shrink' as const },
        ].map((item) => (
          <button
            key={item.label}
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() =>
              handleApplyLineFit({
                scope: activeScope,
                mode: item.mode,
                preset: item.preset,
              })
            }
            className="py-1 px-0.5 rounded border border-sky-200/90 bg-white hover:bg-sky-100/70 text-slate-800 cursor-pointer text-center"
          >
            {item.label}
          </button>
        ))}
      </div>

      {/* ربط الكشيدة الذكية */}
      <div className="pt-1 border-t border-sky-200/60 space-y-1">
        <label className="flex items-center justify-between text-[9.5px] font-bold text-slate-700 cursor-pointer">
          <span>دمج الكشيدة الذكية أولاً</span>
          <input
            type="checkbox"
            checked={lineFitUseKashida}
            onChange={(e) => {
              const checked = e.target.checked;
              setLineFitUseKashida(checked);
              handleApplyLineFit({
                scope: activeScope,
                mode: lineFitMode,
                useKashidaOverride: checked,
                kashidaLevelOverride: checked ? lineFitKashidaChoice : 'none',
                stepLevel: lineFitStep,
              });
            }}
            className="accent-amber-600 cursor-pointer"
          />
        </label>

        {lineFitUseKashida && (
          <div className="grid grid-cols-5 gap-0.5 text-[9px] font-bold">
            {(
              [
                { id: 'none', label: 'إيقاف' },
                { id: 'auto', label: 'تلقائي' },
                { id: 'low', label: 'خفيف' },
                { id: 'medium', label: 'متوسط' },
                { id: 'high', label: 'موسّع' },
              ] as const
            ).map((kl) => (
              <button
                key={kl.id}
                type="button"
                onMouseDown={handleBtnMouseDown}
                onClick={() => {
                  setLineFitKashidaChoice(kl.id);
                  handleApplyLineFit({
                    scope: activeScope,
                    mode: 'fit_stretch_shrink',
                    kashidaLevelOverride: kl.id,
                    useKashidaOverride: kl.id !== 'none',
                    stepLevel: Math.max(1, lineFitStep),
                  });
                }}
                className={`py-0.5 rounded border text-center cursor-pointer ${
                  lineFitKashidaChoice === kl.id
                    ? 'bg-amber-100 border-amber-400 text-amber-950'
                    : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                }`}
              >
                {kl.label}
              </button>
            ))}
          </div>
        )}
      </div>

      {lineFitFeedback && (
        <div className="text-[9.5px] font-bold text-emerald-800 bg-emerald-50 border border-emerald-200 rounded px-1.5 py-1 leading-snug">
          {lineFitFeedback}
        </div>
      )}
    </div>
  );

  const [fontSizeScope, setFontSizeScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('selected');

  // Apply Font Size cleanly according to scope: selected / paragraph / whole document
  const applyFontSize = (size: number, explicitScope?: 'selected' | 'paragraph' | 'wholeDoc') => {
    const allSelected = isAllDocSelected();
    let scope = explicitScope || (allSelected ? 'wholeDoc' : fontSizeScope);
    restoreSelection();
    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0
        ? sel.getRangeAt(0)
        : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);

    // If user chose 'selected' with no highlighted text, smoothly apply to current paragraph instead of whole doc
    if (!explicitScope && allSelected) {
      scope = 'wholeDoc';
    } else if (scope === 'selected' && !hasSelection) {
      scope = 'paragraph';
    }

    const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');

    if (scope === 'wholeDoc') {
      allEditors.forEach((ed) => {
        ed.style.fontSize = `${size}pt`;
        ed.querySelectorAll<HTMLElement>('span, p, div, h1, h2, h3, h4, h5, h6, li, td, th, font, strong, b, em, i, u, a').forEach((htmlEl) => {
          if (htmlEl.style && htmlEl.style.fontSize) {
            htmlEl.style.fontSize = '';
          }
          if (htmlEl.tagName === 'FONT') {
            htmlEl.removeAttribute('size');
          }
        });
      });
      setActiveCaretFontSize(size);
      onUpdateDoc({
        fontSize: size,
        contentHtml: getFullDocHtml(),
      });
    } else if (scope === 'paragraph') {
      const targetBlocks = getIntersectingBlocks(effectiveRange, allEditors);
      if (targetBlocks.length > 0) {
        targetBlocks.forEach((block) => {
          block.style.fontSize = `${size}pt`;
          block.querySelectorAll<HTMLElement>('span, font, strong, b, em, i, u, a').forEach((child) => {
            if (child.style && child.style.fontSize) {
              child.style.fontSize = '';
            }
            if (child.tagName === 'FONT') {
              child.removeAttribute('size');
            }
          });
        });
      } else {
        const activeEd =
          (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
          (document.querySelector('[data-doc-editor="true"]') as HTMLElement) ||
          document.getElementById('word-body-editable');
        if (activeEd) {
          const firstBlock = activeEd.querySelector('p, div, h1, h2, h3, li');
          if (firstBlock) {
            (firstBlock as HTMLElement).style.fontSize = `${size}pt`;
          } else {
            activeEd.style.fontSize = `${size}pt`;
          }
        }
      }
      setActiveCaretFontSize(size);
      // DO NOT pass fontSize: size to onUpdateDoc so whole document default is NOT changed!
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    } else if (hasSelection && effectiveRange) {
      try {
        applyInlineStyleToRange(effectiveRange, 'fontSize', `${size}pt`);
      } catch (e) {
        try {
          document.execCommand('fontSize', false, '4');
          const fontEls = document.querySelectorAll('font[size="4"]');
          fontEls.forEach((fel) => {
            fel.removeAttribute('size');
            (fel as HTMLElement).style.fontSize = `${size}pt`;
          });
        } catch {}
      }
      setActiveCaretFontSize(size);
      // DO NOT pass fontSize: size to onUpdateDoc so whole document default is NOT changed!
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    }

    const activeEditor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
      (document.querySelector('[data-doc-editor="true"]') as HTMLElement) ||
      document.getElementById('word-body-editable');
    if (activeEditor) {
      activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    dispatchReflow();
    setActiveDropdown(null);
  };

  const changeFontSize = (delta: number) => {
    restoreSelection();
    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);

    const current = activeCaretFontSize || docState.fontSize || 14;
    const next = Math.max(8, Math.min(72, current + delta));
    const targetScope = (fontSizeScope === 'wholeDoc' || isAllDocSelected()) ? 'wholeDoc' : (hasSelection ? 'selected' : 'paragraph');
    applyFontSize(next, targetScope);
  };

  // Apply Text Color
  const applyTextColor = (color: string) => {
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (!editor) return;

    // Add to recent colors
    setRecentColors((prev) => [color, ...prev.filter((c) => c.toLowerCase() !== color.toLowerCase())].slice(0, 8));
    try {
      localStorage.setItem('office_recent_colors', JSON.stringify([color, ...recentColors.filter((c) => c.toLowerCase() !== color.toLowerCase())].slice(0, 8)));
    } catch {}

    const allSelected = isAllDocSelected();
    if (!allSelected) {
      editor.focus();
      restoreSelection();
    }
    const sel = window.getSelection();
    const hasSelection = sel && sel.rangeCount > 0 && !sel.isCollapsed;

    if (allSelected || textColorScope === 'wholeDoc') {
      document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]').forEach((ed) => {
        ed.style.color = color;
        ed.querySelectorAll('*').forEach((el) => {
          (el as HTMLElement).style.color = color;
        });
      });
    } else if (textColorScope === 'paragraph') {
      let node: Node | null = sel?.anchorNode || editor;
      let targetBlock: HTMLElement | null = null;
      while (node && !(node instanceof HTMLElement && node.hasAttribute('data-doc-editor'))) {
        if (node.nodeType === 1 && ['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'LI', 'TD'].includes((node as HTMLElement).tagName)) {
          targetBlock = node as HTMLElement;
          break;
        }
        node = node.parentNode;
      }
      if (targetBlock) {
        targetBlock.style.color = color;
        targetBlock.querySelectorAll('*').forEach((el) => {
          (el as HTMLElement).style.color = color;
        });
      } else {
        editor.style.color = color;
      }
    } else {
      if (hasSelection && sel) {
        document.execCommand('styleWithCSS', false, 'true');
        const applied = document.execCommand('foreColor', false, color);
        if (!applied) {
          try {
            const range = sel.getRangeAt(0);
            const span = document.createElement('span');
            span.style.color = color;
            span.appendChild(range.extractContents());
            range.insertNode(span);
            const newRange = document.createRange();
            newRange.selectNodeContents(span);
            sel.removeAllRanges();
            sel.addRange(newRange);
          } catch (e) {}
        }
      } else {
        editor.style.color = color;
      }
    }

    saveCurrentSelection();
    onUpdateDoc({ textColor: color, contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveDropdown(null);
  };

  // Apply Highlight Color
  const applyHighlightColor = (color: string) => {
    const allSelected = isAllDocSelected();
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (!editor) return;
    if (!allSelected) {
      restoreSelection();
      editor.focus();
      restoreSelection();
    }

    const sel = window.getSelection();
    const hasSelection = sel && sel.rangeCount > 0 && !sel.isCollapsed;

    if (color === 'transparent' || !color) {
      if (!allSelected && hasSelection && sel) {
        document.execCommand('removeFormat', false);
      }
      document.querySelectorAll<HTMLElement>('[data-doc-editor="true"] mark').forEach((m) => {
        const parent = m.parentNode;
        while (m.firstChild) parent?.insertBefore(m.firstChild, m);
        parent?.removeChild(m);
      });
    } else if (allSelected) {
      document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]').forEach((ed) => {
        ed.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote').forEach((blk) => {
          if (!blk.textContent?.trim()) return;
          const mark = document.createElement('mark');
          mark.style.backgroundColor = color;
          mark.style.color = 'inherit';
          while (blk.firstChild) mark.appendChild(blk.firstChild);
          blk.appendChild(mark);
        });
      });
    } else {
      if (hasSelection && sel) {
        try {
          const range = sel.getRangeAt(0);
          const mark = document.createElement('mark');
          mark.style.backgroundColor = color;
          mark.style.color = 'inherit';
          mark.appendChild(range.extractContents());
          range.insertNode(mark);

          const newRange = document.createRange();
          newRange.selectNodeContents(mark);
          sel.removeAllRanges();
          sel.addRange(newRange);
          savedSelectionRef.current = newRange.cloneRange();
        } catch (e) {
          document.execCommand('hiliteColor', false, color);
        }
      }
    }

    onUpdateDoc({ highlightColor: color, contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveDropdown(null);
  };

  // Apply Tashkeel Diacritic
  const applyDiacritic = (char: string) => {
    restoreSelection();
    onExecCommand('insertText', char);
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (editor) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      editor.dispatchEvent(new Event('input', { bubbles: true }));
    }
  };

  // Remove All Tashkeel
  const handleRemoveAllTashkeel = () => {
    restoreSelection();
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (!editor) return;

    const sel = window.getSelection();
    const tashkeelRegex = /[\u064B-\u065F\u0670\u0640]/g;

    if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
      const range = sel.getRangeAt(0);
      const text = range.toString();
      const stripped = text.replace(tashkeelRegex, '');
      document.execCommand('insertText', false, stripped);
    } else {
      document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]').forEach((ed) => {
        ed.innerHTML = ed.innerHTML.replace(tashkeelRegex, '');
      });
    }

    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveDropdown(null);
  };

  // Apply Paragraph Shading
  const applyParagraphShading = (color: string) => {
    restoreSelection();
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (!editor) return;
    editor.focus();

    const sel = window.getSelection();
    let targetBlock: HTMLElement | null = null;
    if (sel && sel.rangeCount > 0) {
      let node: Node | null = sel.anchorNode;
      while (node && !(node instanceof HTMLElement && node.hasAttribute('data-doc-editor'))) {
        if (node.nodeType === 1 && ['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'BLOCKQUOTE', 'LI', 'TD'].includes((node as HTMLElement).tagName)) {
          targetBlock = node as HTMLElement;
          break;
        }
        node = node.parentNode;
      }
    }
    if (!targetBlock) {
      targetBlock = editor.querySelector('p, h1, h2, h3, div') as HTMLElement | null;
    }

    if (targetBlock) {
      if (color === 'transparent' || !color) {
        targetBlock.style.backgroundColor = '';
        targetBlock.style.padding = '';
        targetBlock.style.borderRadius = '';
      } else {
        targetBlock.style.backgroundColor = color;
        targetBlock.style.padding = '8px 14px';
        targetBlock.style.borderRadius = '6px';
      }
    }

    onUpdateDoc({ paragraphBgColor: color, contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveDropdown(null);
  };

  // Apply Paragraph Border
  const applyParagraphBorder = (borderType: 'all' | 'box' | 'bottom' | 'top' | 'right' | 'left' | 'double_bottom' | 'none') => {
    restoreSelection();
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (!editor) return;
    editor.focus();

    const sel = window.getSelection();
    let targetBlock: HTMLElement | null = null;
    if (sel && sel.rangeCount > 0) {
      let node: Node | null = sel.anchorNode;
      while (node && !(node instanceof HTMLElement && node.hasAttribute('data-doc-editor'))) {
        if (node.nodeType === 1 && ['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'BLOCKQUOTE', 'LI', 'TD'].includes((node as HTMLElement).tagName)) {
          targetBlock = node as HTMLElement;
          break;
        }
        node = node.parentNode;
      }
    }
    if (!targetBlock) {
      targetBlock = editor.querySelector('p, h1, h2, h3, div') as HTMLElement | null;
    }

    if (targetBlock) {
      targetBlock.style.border = '';
      targetBlock.style.borderTop = '';
      targetBlock.style.borderBottom = '';
      targetBlock.style.borderRight = '';
      targetBlock.style.borderLeft = '';
      targetBlock.style.padding = '';

      if (borderType === 'none') {
        // cleared
      } else if (borderType === 'all' || borderType === 'box') {
        targetBlock.style.border = '2px solid #1e3a8a';
        targetBlock.style.borderRadius = '6px';
        targetBlock.style.padding = '8px 12px';
      } else if (borderType === 'bottom') {
        targetBlock.style.borderBottom = '2px solid #3b82f6';
        targetBlock.style.paddingBottom = '6px';
      } else if (borderType === 'double_bottom') {
        targetBlock.style.borderBottom = '4px double #1e3a8a';
        targetBlock.style.paddingBottom = '6px';
      } else if (borderType === 'top') {
        targetBlock.style.borderTop = '2px solid #3b82f6';
        targetBlock.style.paddingTop = '6px';
      } else if (borderType === 'right') {
        targetBlock.style.borderRight = '4px solid #1e3a8a';
        targetBlock.style.paddingRight = '12px';
        targetBlock.style.paddingTop = '4px';
        targetBlock.style.paddingBottom = '4px';
        targetBlock.style.backgroundColor = 'rgba(239, 246, 255, 0.6)';
        targetBlock.style.borderRadius = '0 4px 4px 0';
      } else if (borderType === 'left') {
        targetBlock.style.borderLeft = '4px solid #1e3a8a';
        targetBlock.style.paddingLeft = '12px';
      }
    }

    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveDropdown(null);
  };



  // Apply Heading Style
  const applyHeadingStyle = (tag: 'h1' | 'h2' | 'h3' | 'p' | 'blockquote' | 'callout') => {
    restoreSelection();
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (!editor) return;
    editor.focus();

    if (tag === 'callout') {
      const calloutHtml = `
        <div style="background-color: #eff6ff; border-right: 4px solid #2563eb; border-radius: 6px; padding: 10px 14px; margin: 10px 0; color: #1e3a8a; font-weight: bold;">
          💡 ملاحظة هامة: أدخل تفاصيل التنبيه هنا...
        </div>
      `;
      document.execCommand('insertHTML', false, calloutHtml);
    } else if (tag === 'blockquote') {
      const quoteHtml = `
        <blockquote style="border-right: 3px solid #b45309; padding-right: 14px; margin: 12px 0; font-family: 'Amiri', serif; font-size: 16px; color: #78350f; font-style: italic;">
          «بسم الله الرحمن الرحيم - نص الاقتباس المعتمد»
        </blockquote>
      `;
      document.execCommand('insertHTML', false, quoteHtml);
    } else {
      document.execCommand('formatBlock', false, tag);
    }

    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    dispatchReflow();
    setActiveDropdown(null);
  };

  // Text Effects
  const textEffectsList = [
    { id: 'shadow_3d', name: 'ظل ثلاثي الأبعاد 3D', style: 'text-shadow: 2px 2px 0px #94a3b8, 3px 3px 0px #cbd5e1; font-weight: bold;' },
    { id: 'gold_glow', name: 'توهج ذهبي فاخر', style: 'text-shadow: 0 0 8px #f59e0b, 0 0 16px #fbbf24; color: #78350f; font-weight: bold;' },
    { id: 'neon_blue', name: 'توهج نيون أزرق', style: 'text-shadow: 0 0 8px #3b82f6, 0 0 16px #60a5fa; color: #1e3a8a; font-weight: bold;' },
    { id: 'bold_outline', name: 'تحديد خارجي داكن', style: '-webkit-text-stroke: 1px #0f172a; color: #ffffff; font-weight: 900;' },
    { id: 'soft_emboss', name: 'نقش محفور هادئ', style: 'text-shadow: 1px 1px 1px #ffffff, -1px -1px 1px #94a3b8; color: #475569; font-weight: bold;' },
    { id: 'grad_navy', name: 'تدرج كحلي ملكي', style: 'background: linear-gradient(90deg, #1e3a8a, #2563eb); -webkit-background-clip: text; -webkit-text-fill-color: transparent; font-weight: bold;' },
    { id: 'grad_gold', name: 'تدرج ذهبي ديواني', style: 'background: linear-gradient(90deg, #b45309, #d97706, #fbbf24); -webkit-background-clip: text; -webkit-text-fill-color: transparent; font-weight: bold;' },
  ];

  const applyTextEffect = (styleString: string) => {
    restoreSelection();
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (!editor) return;
    editor.focus();

    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && !sel.isCollapsed && editor.contains(sel.anchorNode)) {
      try {
        const range = sel.getRangeAt(0);
        const span = document.createElement('span');
        span.setAttribute('style', styleString);
        span.appendChild(range.extractContents());
        range.insertNode(span);
        const newRange = document.createRange();
        newRange.selectNodeContents(span);
        sel.removeAllRanges();
        sel.addRange(newRange);
        savedSelectionRef.current = newRange.cloneRange();
      } catch (err) {}
    } else {
      const html = `<span style="${styleString}">نص بتأثير مميز</span>`;
      document.execCommand('insertHTML', false, html);
    }
    onUpdateDoc({ contentHtml: editor.innerHTML });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveDropdown(null);
  };

  // Underline styles
  const applyUnderlineStyle = (style: 'single' | 'double' | 'dotted' | 'wavy' | 'none') => {
    restoreSelection();
    const editor = document.getElementById('word-body-editable');
    if (!editor) return;
    editor.focus();

    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && !sel.isCollapsed && editor.contains(sel.anchorNode)) {
      try {
        const range = sel.getRangeAt(0);
        const span = document.createElement('span');
        if (style === 'none') {
          span.style.textDecoration = 'none';
        } else if (style === 'double') {
          span.style.textDecoration = 'underline double';
        } else if (style === 'dotted') {
          span.style.textDecoration = 'underline dotted';
        } else if (style === 'wavy') {
          span.style.textDecoration = 'underline wavy';
        } else {
          span.style.textDecoration = 'underline';
        }
        span.appendChild(range.extractContents());
        range.insertNode(span);
      } catch (e) {}
    } else {
      handleFormat('underline');
    }

    onUpdateDoc({ contentHtml: editor.innerHTML });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveDropdown(null);
  };

  return (
    <div
      className="flex flex-col gap-1 w-full text-slate-800 text-[11px] py-0.5"
      dir="rtl"
      onMouseDown={(e) => {
        const t = e.target as HTMLElement;
        if (t.closest('button') && !t.closest('input, select, textarea, label')) {
          handleBtnMouseDown(e);
        }
      }}
    >
      {/* السطر الأول: التراجع والتقدم، الحافظة، الخطوط والطباعة، والتشكيل */}
      <div className="ribbon-scroll-row gap-1.5 px-1">
      {/* ================= 0. التراجع والتقدم (يظهر على الشاشات الأكبر لتفادي التكرار مع الشريط العلوي على الجوال) ================= */}
      <div className="hidden md:flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => (onUndo ? onUndo() : onExecCommand('undo'))}
          disabled={canUndo === false}
          className={`flex items-center gap-1 px-2 h-full rounded-md text-[11px] font-semibold border transition cursor-pointer ${
            canUndo === false
              ? 'opacity-40 cursor-not-allowed text-slate-400 border-transparent'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/75 hover:border-sky-300 active:scale-95'
          }`}
          title={canUndo ? `تراجع عن آخر إجراء (${Math.max(1, undoCount)}) • Ctrl+Z` : 'لا توجد خطوات للتراجع'}
        >
          <Undo2 className="w-3.5 h-3.5 text-sky-700" />
          <span>تراجع</span>
          {canUndo && undoCount > 0 && (
            <span className="text-[9.5px] font-mono bg-sky-200/70 text-sky-900 px-1 rounded-full leading-tight">
              {undoCount}
            </span>
          )}
        </button>

        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => (onRedo ? onRedo() : onExecCommand('redo'))}
          disabled={canRedo === false}
          className={`flex items-center gap-1 px-2 h-full rounded-md text-[11px] font-semibold border transition cursor-pointer ${
            canRedo === false
              ? 'opacity-40 cursor-not-allowed text-slate-400 border-transparent'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/75 hover:border-sky-300 active:scale-95'
          }`}
          title={canRedo ? `تقدم / إعادة الإجراء (${Math.max(1, redoCount)}) • Ctrl+Y` : 'لا توجد خطوات للتقدم'}
        >
          <Redo2 className="w-3.5 h-3.5 text-emerald-700" />
          <span>تقدم</span>
          {canRedo && redoCount > 0 && (
            <span className="text-[9.5px] font-mono bg-emerald-200/70 text-emerald-900 px-1 rounded-full leading-tight">
              {redoCount}
            </span>
          )}
        </button>
      </div>



      {/* ================= 1. الحافظة (CLIPBOARD GROUP) ================= */}
      <div className="flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
        {/* Paste */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={async () => {
            try {
              if (navigator.clipboard?.readText) {
                const text = await navigator.clipboard.readText();
                if (text) {
                  onExecCommand('insertText', text);
                  return;
                }
              }
            } catch {}
            onExecCommand('paste');
          }}
          className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-[11px] font-semibold text-slate-800 transition cursor-pointer"
          title="لصق المحتوى من الحافظة (Ctrl+V)"
        >
          <Clipboard className="w-3.5 h-3.5 text-sky-700" />
          <span>لصق</span>
        </button>

        {/* Cut */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => {
            try {
              const sel = window.getSelection();
              if (sel && sel.toString()) {
                navigator.clipboard?.writeText(sel.toString());
              }
              document.execCommand('cut');
            } catch {
              onExecCommand('cut');
            }
          }}
          className="px-1.5 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-slate-700 transition cursor-pointer flex items-center justify-center"
          title="قص النص المحدد (Ctrl+X)"
        >
          <Scissors className="w-3.5 h-3.5" />
        </button>

        {/* Copy */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={async () => {
            try {
              const sel = window.getSelection();
              const text = sel ? sel.toString() : '';
              if (text) {
                await navigator.clipboard?.writeText(text);
              } else {
                document.execCommand('copy');
              }
            } catch {
              onExecCommand('copy');
            }
          }}
          className="px-1.5 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-slate-700 transition cursor-pointer flex items-center justify-center"
          title="نسخ النص المحدد (Ctrl+C)"
        >
          <Copy className="w-3.5 h-3.5" />
        </button>

        {/* Select All Document Pages */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => {
            onExecCommand('selectAll');
          }}
          className="flex items-center gap-1 px-1.5 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 text-slate-800 hover:text-sky-900 rounded-md text-[11px] font-semibold transition cursor-pointer"
          title="تحديد كافة صفحات ومحتوى المستند (Ctrl+A)"
        >
          <CheckSquare className="w-3.5 h-3.5 text-sky-700" />
          <span className="hidden md:inline">تحديد الكل</span>
        </button>

        <div className="w-px h-3.5 bg-sky-300/55 mx-0.5" />

        {/* Format Painter */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={onToggleFormatPainter}
          className={`flex items-center gap-1 px-1.5 h-full rounded-md border text-[11px] font-semibold transition cursor-pointer ${
            formatPainterActive
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
          }`}
          title="نسخ التنسيق (Format Painter)"
        >
          <Paintbrush className="w-3.5 h-3.5 text-amber-600 shrink-0" />
          <span className="hidden sm:inline">نسخ التنسيق</span>
        </button>
        {formatPainterActive && (
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={onApplyFormatPainter}
            className="px-1.5 h-full bg-gradient-to-b from-amber-200 to-orange-200 hover:from-amber-300 hover:to-orange-300 text-amber-950 border border-amber-400 rounded-md text-[10.5px] font-bold"
          >
            تطبيق ✓
          </button>
        )}

        <div className="w-px h-3.5 bg-sky-300/55 mx-0.5" />

        {/* Clear All Formatting */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={handleClearFormatting}
          className="px-1.5 h-full bg-[#eef3f9] hover:bg-rose-50 border border-slate-300/70 rounded-md text-slate-700 transition cursor-pointer flex items-center justify-center"
          title="مسح كافة تنسيقات النص المحدد والعودة للوضع الافتراضي"
        >
          <Eraser className="w-3.5 h-3.5 text-rose-500" />
        </button>
      </div>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* ================= 2. الخط والطباعة (FONT & TYPOGRAPHY GROUP) ================= */}
      <div className="flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-1 shrink-0">
        
        {/* Font Family Selector Custom Trigger Button */}
        <div className="relative inline-block">
          <button
            type="button"
            onClick={(e) => toggleDropdown('fontFamily', e)}
            className={`home-ribbon-trigger flex items-center justify-between gap-1.5 px-2 h-[22px] rounded-md border text-[11px] font-semibold transition shadow-2xs cursor-pointer ${
              activeDropdown === 'fontFamily'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/75 hover:border-sky-300'
            }`}
            title="نوع الخط العربي واللاتيني"
          >
            <div className="flex items-center gap-1.5 truncate max-w-[125px] sm:max-w-[145px]">
              <Type className="w-3.5 h-3.5 text-sky-700 shrink-0" />
              <span className="truncate" style={{ fontFamily: activeCaretFontFamily || docState.fontFamily || "'Amiri', serif" }}>
                {getFontDisplayName(activeCaretFontFamily || docState.fontFamily)}
              </span>
            </div>
            <ChevronDown className={`w-3 h-3 text-slate-500 shrink-0 transition-transform ${activeDropdown === 'fontFamily' ? 'rotate-180 text-amber-700' : ''}`} />
          </button>

          {/* Translucent Glassmorphism Dropdown Menu (بحجم متناسق وخلفية بيضاء شبه شفافة مع معاينة حية بالخط الفعلي) */}
          {activeDropdown === 'fontFamily' && (
            <div
              style={{
                ...(dropdownCoords.top !== undefined
                  ? { top: dropdownCoords.top }
                  : { bottom: dropdownCoords.bottom, maxHeight: Math.min(340, dropdownCoords.maxHeight || 340) }),
                right: Math.min(Math.max(8, dropdownCoords.right), Math.max(8, window.innerWidth - 268)),
              }}
              className="fixed z-[9999] w-[260px] max-h-[340px] flex flex-col rounded-xl border border-sky-200/90 bg-white/92 dark:bg-slate-900/95 backdrop-blur-md shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] text-xs home-ribbon-popover animate-in fade-in zoom-in-95 ring-1 ring-sky-950/5 overflow-hidden"
              onMouseLeave={handleFontHoverEnd}
            >
              {/* Header */}
              <div className="px-2.5 py-1.5 border-b border-sky-100 bg-sky-50/50 dark:bg-slate-800/60 flex items-center justify-between shrink-0">
                <div className="flex items-center gap-1.5">
                  <Type className="w-3.5 h-3.5 text-blue-600" />
                  <span className="font-bold text-slate-800 dark:text-slate-100 text-[11px]">الخطوط والخط اليدوي (معاينة حية)</span>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    handleFontHoverEnd();
                    setActiveDropdown(null);
                  }}
                  className="p-0.5 rounded-md text-slate-400 hover:text-slate-700 hover:bg-slate-200/60 transition cursor-pointer"
                  title="إغلاق القائمة"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </div>

              {/* Scope Selector: Selected text vs Paragraph vs Whole Document */}
              <div className="p-1.5 border-b border-slate-200/50 bg-slate-100/40 dark:bg-slate-800/40 shrink-0">
                <div className="grid grid-cols-3 gap-1 bg-white/80 dark:bg-slate-800/80 p-0.5 rounded-lg border border-slate-200/60 text-[9.5px] font-bold">
                  <button
                    type="button"
                    onClick={() => setFontScope('selected')}
                    className={`py-0.5 rounded text-center transition cursor-pointer ${
                      fontScope === 'selected'
                        ? 'bg-blue-600 text-white shadow-2xs'
                        : 'text-slate-600 hover:text-blue-700'
                    }`}
                  >
                    المحدد
                  </button>
                  <button
                    type="button"
                    onClick={() => setFontScope('paragraph')}
                    className={`py-0.5 rounded text-center transition cursor-pointer ${
                      fontScope === 'paragraph'
                        ? 'bg-blue-600 text-white shadow-2xs'
                        : 'text-slate-600 hover:text-blue-700'
                    }`}
                  >
                    الفقرة
                  </button>
                  <button
                    type="button"
                    onClick={() => setFontScope('wholeDoc')}
                    className={`py-0.5 rounded text-center transition cursor-pointer ${
                      fontScope === 'wholeDoc'
                        ? 'bg-blue-600 text-white shadow-2xs'
                        : 'text-slate-600 hover:text-blue-700'
                    }`}
                  >
                    المستند
                  </button>
                </div>
              </div>

              {/* Quick Filter Search */}
              <div className="p-1.5 border-b border-slate-200/50 bg-white/40 dark:bg-slate-900/40 shrink-0">
                <div className="relative">
                  <Search className="w-3 h-3 absolute right-2 top-1.5 text-slate-400" />
                  <input
                    type="text"
                    value={fontSearchQuery}
                    onChange={(e) => setFontSearchQuery(e.target.value)}
                    placeholder="ابحث (يدوي، قلم، رقعة، نسخ...)"
                    className="w-full pl-2 pr-6 py-0.5 text-[10.5px] bg-white/80 dark:bg-slate-800/80 border border-slate-300/70 rounded-md focus:outline-none focus:ring-1 focus:ring-blue-500 placeholder:text-slate-400"
                  />
                  {fontSearchQuery && (
                    <button
                      type="button"
                      onClick={() => setFontSearchQuery('')}
                      className="absolute left-1.5 top-1 text-slate-400 hover:text-slate-600"
                    >
                      <X className="w-3 h-3" />
                    </button>
                  )}
                </div>
              </div>

              {/* Scrollable List of Font Categories & Items with Live Typographic Preview in Actual Font */}
              <div className="flex-1 overflow-y-auto p-1.5 space-y-2 scrollbar-thin">
                {filteredFontGroups.map((group, gIdx) => {
                  const isHandwritingGroup = Boolean((group as any).isHandwritingSection);
                  const isRecentGroup = Boolean((group as any).isRecentSection);
                  return (
                    <div key={isRecentGroup ? 'recent-fonts-group' : `font-group-${gIdx}`} className="space-y-0.5">
                      <div
                        className={`px-2 py-1 rounded-md text-[9.5px] font-black tracking-wide flex items-center gap-1 ${
                          isRecentGroup
                            ? 'bg-gradient-to-l from-indigo-50/95 via-sky-50/90 to-blue-50/90 text-indigo-900 border border-indigo-200/80'
                            : isHandwritingGroup
                            ? 'bg-gradient-to-l from-amber-50/90 to-sky-50/80 text-amber-900 border border-amber-200/70'
                            : 'text-slate-500'
                        }`}
                      >
                        {isRecentGroup && <Clock className="w-3 h-3 text-indigo-600 shrink-0" />}
                        <span>{group.category}</span>
                      </div>
                      {group.fonts.map((f, fIdx) => {
                        const primaryKey = f.value.split(',')[0].replace(/['"]/g, '').toLowerCase();
                        const activeRefFont = (activeCaretFontFamily || docState.fontFamily || '').replace(/['"]/g, '').toLowerCase();
                        const familyMatches = activeRefFont === f.value.replace(/['"]/g, '').toLowerCase() || activeRefFont.includes(primaryKey);
                        const variantWeight = (f as any).weight ? parseInt((f as any).weight, 10) : 0;
                        const activeWeightNum = parseInt(activeCaretFontWeight || '400', 10);
                        const isCurrent = familyMatches && (!variantWeight || variantWeight < 700 || activeWeightNum >= 700);
                        const isHovered = hoveredFont === f.value;
                        const fontTag = (f as any).tag as string | undefined;
                        const itemIsHandwriting = isHandwritingGroup || Boolean((f as any).isHandwriting);
                        return (
                          <button
                            key={`${isRecentGroup ? 'rec' : 'reg'}-${f.shortName}-${(f as any).weight || '400'}-${fIdx}`}
                            type="button"
                            onMouseDown={(e) => e.preventDefault()}
                            onMouseEnter={() => handleFontHover(f.value, (f as any).weight)}
                            onClick={() => handleFontSelect(f.value, (f as any).weight)}
                            className={`w-full text-right px-2 py-1.5 rounded-lg transition flex items-center justify-between group cursor-pointer ${
                              isCurrent || isHovered
                                ? 'bg-gradient-to-l from-amber-100/80 via-yellow-50/90 to-sky-50/80 text-slate-900 dark:text-blue-100 font-bold border border-amber-400/70 shadow-2xs'
                                : isRecentGroup
                                ? 'bg-indigo-50/35 hover:bg-indigo-50/80 dark:hover:bg-slate-800/70 text-slate-900 dark:text-slate-100 border border-indigo-100/80 hover:border-indigo-300/70'
                                : itemIsHandwriting
                                ? 'hover:bg-amber-50/60 dark:hover:bg-slate-800/70 text-slate-900 dark:text-slate-100 border border-transparent hover:border-amber-200/60'
                                : 'hover:bg-slate-100/75 dark:hover:bg-slate-800/70 text-slate-900 dark:text-slate-100'
                            }`}
                          >
                            <div className="flex flex-col text-right min-w-0 flex-1 gap-0.5">
                              <div className="flex items-center justify-between gap-1.5">
                                <span
                                  className="text-[12px] text-slate-900 dark:text-slate-100 leading-snug truncate"
                                  style={{
                                    fontFamily: f.value,
                                    fontWeight: (f as any).weight || 'normal',
                                    ...(itemIsHandwriting ? { lineHeight: 1.45, wordSpacing: '1.2pt' } : {}),
                                  }}
                                >
                                  {f.shortName}
                                </span>
                                <div className="flex items-center gap-1 shrink-0">
                                  {isRecentGroup && (
                                    <span
                                      className={`text-[8px] font-bold px-1.5 py-0.2 rounded-full border ${
                                        fIdx === 0
                                          ? 'bg-indigo-600 text-white border-indigo-700'
                                          : 'bg-indigo-100/85 text-indigo-800 border-indigo-200/80'
                                      }`}
                                    >
                                      {fIdx === 0 ? 'الأحدث' : 'مؤخراً'}
                                    </span>
                                  )}
                                  {fontTag && (
                                    <span className="shrink-0 text-[8.5px] font-bold px-1.5 py-0.2 rounded bg-sky-100/80 text-sky-900 border border-sky-200/70">
                                      {fontTag}
                                    </span>
                                  )}
                                </div>
                              </div>
                              <span
                                className="text-[12.5px] text-slate-700 dark:text-slate-300 leading-snug truncate"
                                style={{
                                  fontFamily: f.value,
                                  fontWeight: (f as any).weight || 'normal',
                                  ...(itemIsHandwriting ? { lineHeight: 1.55, wordSpacing: '1.6pt' } : {}),
                                }}
                              >
                                {f.sample || 'أبجد هوز'}
                              </span>
                            </div>
                            {isCurrent && (
                              <Check className="w-3.5 h-3.5 text-amber-700 shrink-0 mr-1.5" />
                            )}
                          </button>
                        );
                      })}
                    </div>
                  );
                })}
              </div>

              {/* Footer: Quick Gallery Button */}
              <div className="p-1 border-t border-slate-200/60 bg-slate-50/60 dark:bg-slate-800/60 flex items-center justify-between shrink-0">
                <span className="text-[9.5px] text-slate-500 truncate max-w-[120px]">
                  الخط: <strong className="text-blue-700">{getFontDisplayName(activeCaretFontFamily || docState.fontFamily)}</strong>
                </span>
                <button
                  type="button"
                  onClick={() => {
                    handleFontHoverEnd();
                    setActiveDropdown(null);
                    onOpenFontGallery?.();
                  }}
                  className="px-1.5 py-0.5 rounded bg-amber-500/15 hover:bg-amber-500/25 text-amber-800 text-[9.5px] font-bold flex items-center gap-0.5 transition cursor-pointer"
                >
                  <Sparkles className="w-2.5 h-2.5 text-amber-600" />
                  <span>معرض الخطوط</span>
                </button>
              </div>
            </div>
          )}

          {/* Quick Font Gallery Visual Button */}
          <button
            type="button"
            onClick={onOpenFontGallery}
            className="px-1.5 h-[22px] rounded-md bg-[#eef3f9] hover:bg-amber-50 border border-slate-300/70 text-amber-800 text-[10.5px] font-bold inline-flex items-center gap-1 transition cursor-pointer mr-1"
            title="معرض الخطوط العربية 🎨"
          >
            <Sparkles className="w-3 h-3 text-amber-600" />
            <span className="hidden md:inline">معرض الخطوط</span>
          </button>
        </div>

        <div className="w-px h-3.5 bg-sky-300/55" />

        {/* Font Size & Steppers */}
        <div className="flex items-center gap-0.5 relative">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('fontSize', e)}
            className={`flex items-center gap-1 px-2 h-[22px] border rounded-md text-[11px] font-bold transition cursor-pointer home-ribbon-trigger ${
              activeDropdown === 'fontSize'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 shadow-2xs'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/75 text-slate-800'
            }`}
            title="حجم الخط ونطاق التطبيق"
          >
            <span>{activeCaretFontSize || docState.fontSize || 14}</span>
            <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
          </button>

          {activeDropdown === 'fontSize' && (
            <div
              style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
              className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-0 z-[9999] w-[180px] home-ribbon-popover animate-in fade-in zoom-in duration-150 overflow-hidden ring-1 ring-sky-950/5"
            >
              <div className="p-2 border-b border-slate-100 bg-slate-50/50">
                <div className="text-[10px] font-bold text-slate-500 mb-2 px-1">نطاق تطبيق الحجم:</div>
                <div className="flex bg-slate-200 p-0.5 rounded-lg gap-0.5">
                  <button
                    type="button"
                    onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onClick={() => setFontSizeScope('selected')}
                    className={`flex-1 py-1 rounded-md text-[9.5px] font-bold transition cursor-pointer ${
                      fontSizeScope === 'selected' ? 'bg-white text-blue-700 shadow-sm' : 'text-slate-600 hover:bg-slate-100'
                    }`}
                  >
                    المحدد
                  </button>
                  <button
                    type="button"
                    onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onClick={() => setFontSizeScope('paragraph')}
                    className={`flex-1 py-1 rounded-md text-[9.5px] font-bold transition cursor-pointer ${
                      fontSizeScope === 'paragraph' ? 'bg-white text-blue-700 shadow-sm' : 'text-slate-600 hover:bg-slate-100'
                    }`}
                  >
                    الفقرة
                  </button>
                  <button
                    type="button"
                    onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onClick={() => setFontSizeScope('wholeDoc')}
                    className={`flex-1 py-1 rounded-md text-[9.5px] font-bold transition cursor-pointer ${
                      fontSizeScope === 'wholeDoc' ? 'bg-white text-blue-700 shadow-sm' : 'text-slate-600 hover:bg-slate-100'
                    }`}
                  >
                    الكل
                  </button>
                </div>
              </div>
              <div className="max-h-[200px] overflow-y-auto p-1 grid grid-cols-3 gap-1">
                {[8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72].map((sz) => (
                  <button
                    key={sz}
                    type="button"
                    onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onClick={() => applyFontSize(sz)}
                    className={`py-1.5 rounded text-[11px] font-semibold transition cursor-pointer ${
                      (activeCaretFontSize || docState.fontSize || 14) === sz
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 font-bold'
                        : 'hover:bg-sky-50 text-slate-700'
                    }`}
                  >
                    {sz}
                  </button>
                ))}
              </div>
            </div>
          )}

          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => changeFontSize(2)}
            className="px-1.5 h-[22px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-[11px] font-bold text-slate-800 transition cursor-pointer"
            title="تكبير حجم الخط (A+)"
          >
            A+
          </button>
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => changeFontSize(-2)}
            className="px-1.5 h-[22px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-[10.5px] font-bold text-slate-700 transition cursor-pointer"
            title="تصغير حجم الخط (A-)"
          >
            A-
          </button>
        </div>

        <div className="w-px h-3.5 bg-sky-300/55" />

        {/* Character Formatting Buttons: B + Font Weight Selector, I, U, S, X2, X^2 */}
        <div className="flex items-center gap-0.5">
          {/* Bold + Granular Font Weight / Thickness Dropdown (سماكة الخط) */}
          <div className="relative inline-flex items-center gap-0.5">
            <button
              type="button"
              onMouseDown={handleBtnMouseDown}
              onClick={handleBoldToggle}
              className={`px-1.5 h-[22px] rounded-md border flex items-center justify-center transition cursor-pointer ${
                Number(activeCaretFontWeight) >= 600
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
              }`}
              title={`عريض / تبديل السماكة (Ctrl+B) • الحالي: ${getWeightLabel(activeCaretFontWeight)} (${activeCaretFontWeight})`}
            >
              <Bold className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onMouseDown={handleBtnMouseDown}
              onClick={(e) => toggleDropdown('fontWeight', e)}
              className={`px-1.5 h-[22px] rounded-md border flex items-center gap-0.5 text-[10px] font-mono font-bold home-ribbon-trigger transition cursor-pointer ${
                activeDropdown === 'fontWeight'
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 shadow-2xs'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-700'
              }`}
              title="تنويع وتغيير سماكة الخط للفقرة والنص المحدد"
            >
              <span>{activeCaretFontWeight}</span>
              <ChevronDown className="w-2.5 h-2.5" />
            </button>
            <button
              type="button"
              onMouseDown={handleBtnMouseDown}
              onClick={() => stepFontWeight(1)}
              className="px-1 h-[22px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-[11px] font-black text-slate-800 transition cursor-pointer"
              title="زيادة سماكة الخط (أسمك +)"
            >
              +
            </button>
            <button
              type="button"
              onMouseDown={handleBtnMouseDown}
              onClick={() => stepFontWeight(-1)}
              className="px-1 h-[22px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-[11px] font-black text-slate-700 transition cursor-pointer"
              title="تقليل سماكة الخط (أرفع −)"
            >
              −
            </button>

            {activeDropdown === 'fontWeight' && (
              <div
                style={{
                  ...(dropdownCoords.top !== undefined
                    ? { top: dropdownCoords.top }
                    : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }),
                  right: Math.min(Math.max(8, dropdownCoords.right), Math.max(8, window.innerWidth - 235)),
                }}
                className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2 z-[9999] w-[225px] space-y-2 text-xs home-ribbon-popover animate-in fade-in zoom-in-95 ring-1 ring-sky-950/5"
              >
                <div className="flex items-center justify-between border-b border-slate-100 pb-1.5">
                  <span className="font-bold text-slate-800 text-[11px]">سماكة ووزن الخط</span>
                  <span className="text-[10px] font-bold text-blue-700 bg-blue-50 px-1.5 py-0.5 rounded border border-blue-200">
                    {getWeightLabel(activeCaretFontWeight)} ({activeCaretFontWeight})
                  </span>
                </div>

                {/* Scope Selector */}
                <div className="grid grid-cols-3 gap-1 bg-slate-100 p-0.5 rounded-lg text-[9.5px] font-bold">
                  <button
                    type="button"
                    onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onClick={() => setFontWeightScope('selected')}
                    className={`py-0.5 rounded text-center transition cursor-pointer ${
                      fontWeightScope === 'selected' ? 'bg-blue-600 text-white shadow-2xs' : 'text-slate-600 hover:text-blue-700'
                    }`}
                  >
                    المحدد
                  </button>
                  <button
                    type="button"
                    onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onClick={() => setFontWeightScope('paragraph')}
                    className={`py-0.5 rounded text-center transition cursor-pointer ${
                      fontWeightScope === 'paragraph' ? 'bg-blue-600 text-white shadow-2xs' : 'text-slate-600 hover:text-blue-700'
                    }`}
                  >
                    الفقرة
                  </button>
                  <button
                    type="button"
                    onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onClick={() => setFontWeightScope('wholeDoc')}
                    className={`py-0.5 rounded text-center transition cursor-pointer ${
                      fontWeightScope === 'wholeDoc' ? 'bg-blue-600 text-white shadow-2xs' : 'text-slate-600 hover:text-blue-700'
                    }`}
                  >
                    المستند
                  </button>
                </div>

                {/* Fine Granular Weight Slider & Numeric Stepper (300 - 900) */}
                <div className="bg-slate-50/90 border border-slate-200/80 rounded-lg p-1.5 space-y-1.5">
                  <div className="flex items-center justify-between gap-1.5">
                    <span className="text-[10px] font-bold text-slate-600">تدرج رقمي دقيق (300–900):</span>
                    <input
                      type="number"
                      min={300}
                      max={900}
                      step={50}
                      value={parseInt(activeCaretFontWeight, 10) || 400}
                      onChange={(e) => {
                        const val = parseInt(e.target.value, 10);
                        if (!Number.isNaN(val)) {
                          applyFontWeight(String(Math.max(300, Math.min(900, val))), fontWeightScope);
                        }
                      }}
                      className="w-14 text-center font-mono text-[10.5px] font-bold border border-slate-300 rounded px-1 py-0.5 bg-white text-slate-800"
                    />
                  </div>
                  <input
                    type="range"
                    min={300}
                    max={900}
                    step={50}
                    value={parseInt(activeCaretFontWeight, 10) || 400}
                    onChange={(e) => applyFontWeight(e.target.value, fontWeightScope)}
                    className="w-full h-1.5 accent-blue-600 cursor-pointer"
                  />
                  <div className="grid grid-cols-2 gap-1">
                    <button
                      type="button"
                      onMouseDown={handleBtnMouseDown}
                      onClick={() => stepFontWeight(-1)}
                      className="py-1 px-2 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 text-slate-700 text-[10px] font-bold transition cursor-pointer active:scale-95"
                      title="تقليل سماكة الخط (أرفع −)"
                    >
                      أرفع −
                    </button>
                    <button
                      type="button"
                      onMouseDown={handleBtnMouseDown}
                      onClick={() => stepFontWeight(1)}
                      className="py-1 px-2 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 text-slate-700 text-[10px] font-bold transition cursor-pointer active:scale-95"
                      title="زيادة سماكة الخط (أسمك +)"
                    >
                      أسمك +
                    </button>
                  </div>
                </div>

                {/* Weight Scale List with Live Preview */}
                <div className="space-y-0.5 max-h-[210px] overflow-y-auto">
                  {FONT_WEIGHT_OPTIONS.map((w) => {
                    const isSelected = normalizeWeightValue(activeCaretFontWeight) === w.value;
                    const ws = getWeightStyles(w.value);
                    return (
                      <button
                        key={w.value}
                        type="button"
                        onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onClick={() => {
                          applyFontWeight(w.value, fontWeightScope);
                          setActiveDropdown(null);
                        }}
                        className={`w-full text-right px-2 py-1.5 rounded-lg flex items-center justify-between transition cursor-pointer ${
                          isSelected
                            ? 'bg-gradient-to-b from-amber-50 to-orange-50 text-amber-950 border border-amber-300 font-bold'
                            : 'hover:bg-sky-50 text-slate-800'
                        }`}
                      >
                        <div className="flex items-center gap-2">
                          <span
                            className="text-[12.5px]"
                            style={{
                              fontFamily: activeCaretFontFamily || docState.fontFamily || "'Cairo', sans-serif",
                              fontWeight: ws.fontWeight,
                              fontVariationSettings: ws.fontVariationSettings,
                              WebkitTextStroke: ws.webkitTextStroke,
                            }}
                          >
                            أبجد هوز ({w.label})
                          </span>
                        </div>
                        <span className="text-[9.5px] font-mono text-slate-500">{w.badge}</span>
                      </button>
                    );
                  })}
                </div>
              </div>
            )}
          </div>
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => handleFormat('italic')}
            className={`px-1.5 h-[22px] rounded-md border flex items-center justify-center transition cursor-pointer ${
              docState.isItalic
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
            }`}
            title="مائل (Ctrl+I)"
          >
            <Italic className="w-3.5 h-3.5" />
          </button>

          {/* Underline with styles dropdown */}
          <div className="relative inline-flex items-center gap-0.5">
            <button
              type="button"
              onMouseDown={handleBtnMouseDown}
              onClick={() => handleFormat('underline')}
              className={`px-1.5 h-[22px] rounded-md border flex items-center justify-center transition cursor-pointer ${
                docState.isUnderline
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
              }`}
              title="تسطير (Ctrl+U)"
            >
              <Underline className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={(e) => toggleDropdown('underlineStyles', e)}
              className={`px-1 h-[22px] rounded-md border home-ribbon-trigger transition cursor-pointer flex items-center justify-center ${
                activeDropdown === 'underlineStyles'
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-600'
              }`}
              title="خيارات وأنماط التسطير"
            >
              <ChevronDown className="w-2.5 h-2.5" />
            </button>

            {/* Underline Styles Popover */}
            {activeDropdown === 'underlineStyles' && (
              <div
                style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
                className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2 z-[9999] w-48 space-y-1 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
              >
                <div className="font-bold text-slate-700 text-[11px] pb-1 border-b">أنماط التسطير:</div>
                <button
                  type="button"
                  onClick={() => applyUnderlineStyle('single')}
                  className="w-full text-right px-2 py-1 hover:bg-slate-100 rounded flex items-center justify-between"
                >
                  <span className="underline font-medium">خط مفرد عادي</span>
                  <span>⎯⎯⎯⎯</span>
                </button>
                <button
                  type="button"
                  onClick={() => applyUnderlineStyle('double')}
                  className="w-full text-right px-2 py-1 hover:bg-slate-100 rounded flex items-center justify-between"
                >
                  <span className="font-medium">خط مزدوج</span>
                  <span>════</span>
                </button>
                <button
                  type="button"
                  onClick={() => applyUnderlineStyle('dotted')}
                  className="w-full text-right px-2 py-1 hover:bg-slate-100 rounded flex items-center justify-between"
                >
                  <span className="font-medium">منقط</span>
                  <span>••••</span>
                </button>
                <button
                  type="button"
                  onClick={() => applyUnderlineStyle('wavy')}
                  className="w-full text-right px-2 py-1 hover:bg-slate-100 rounded flex items-center justify-between"
                >
                  <span className="font-medium">متموج</span>
                  <span>~~~~</span>
                </button>
                <button
                  type="button"
                  onClick={() => applyUnderlineStyle('none')}
                  className="w-full text-right px-2 py-1 hover:bg-rose-50 text-rose-600 rounded font-bold border-t pt-1"
                >
                  بلا تسطير ✕
                </button>
              </div>
            )}
          </div>

          {/* Strikethrough */}
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => handleFormat('strikeThrough')}
            className="px-1.5 h-[22px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-slate-700 transition cursor-pointer flex items-center justify-center"
            title="يتوسطه خط (Strikethrough)"
          >
            <Strikethrough className="w-3.5 h-3.5" />
          </button>

          {/* Subscript X2 */}
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => handleFormat('subscript')}
            className="px-1.5 h-[22px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-slate-700 transition cursor-pointer flex items-center justify-center"
            title="منخفض (Subscript - X₂)"
          >
            <Subscript className="w-3.5 h-3.5" />
          </button>

          {/* Superscript X^2 */}
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => handleFormat('superscript')}
            className="px-1.5 h-[22px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-slate-700 transition cursor-pointer flex items-center justify-center"
            title="مرتفع (Superscript - X²)"
          >
            <Superscript className="w-3.5 h-3.5" />
          </button>
        </div>

        <div className="w-px h-3.5 bg-sky-300/55" />

        {/* Text Effects Menu Trigger ✨ */}
        <div className="relative inline-flex items-center">
          <button
            type="button"
            onClick={(e) => toggleDropdown('textEffects', e)}
            className={`flex items-center gap-1 px-1.5 h-[22px] rounded-md border text-[11px] font-semibold home-ribbon-trigger transition cursor-pointer ${
              activeDropdown === 'textEffects'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
            }`}
            title="تأثيرات النصوص البصرية (توهج، ظل، تدرج)"
          >
            <Sparkles className="w-3.5 h-3.5 text-indigo-600" />
            <span className="hidden sm:inline">تأثيرات</span>
            <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
          </button>

          {/* Text Effects Popover */}
          {activeDropdown === 'textEffects' && (
            <div
              style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
              className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2.5 z-[9999] w-64 space-y-1.5 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
            >
              <div className="font-bold text-slate-800 text-[11px] pb-1 border-b flex items-center justify-between">
                <span>تأثيرات وتنسيقات النصوص:</span>
                <Sparkles className="w-3.5 h-3.5 text-indigo-600" />
              </div>
              <div className="space-y-1">
                {textEffectsList.map((eff) => (
                  <button
                    key={eff.id}
                    type="button"
                    onClick={() => applyTextEffect(eff.style)}
                    className="w-full text-right p-1.5 hover:bg-sky-50 border border-slate-100 rounded-lg flex items-center justify-between transition"
                  >
                    <span className="text-slate-800 font-semibold">{eff.name}</span>
                    <span style={{ ...parseInlineCss(eff.style) }} className="text-xs">أبجد</span>
                  </button>
                ))}
              </div>
            </div>
          )}
        </div>

        <div className="w-px h-3.5 bg-sky-300/55" />

        {/* Text Color Picker Trigger */}
        <div className="relative inline-flex items-center">
          <div className="flex items-center h-[22px] gap-0.5">
            <button
              type="button"
              onMouseDown={handleBtnMouseDown}
              onClick={() => applyTextColor(docState.textColor || '#000000')}
              className="px-1.5 h-full flex flex-col items-center justify-center bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md transition cursor-pointer"
              title={`تطبيق اللون الحالي (${docState.textColor || '#000000'})`}
            >
              <span className="font-black text-[11px] leading-none" style={{ color: docState.textColor || '#000000' }}>
                A
              </span>
              <div className="w-3.5 h-1 rounded-xs shadow-2xs mt-0.5" style={{ backgroundColor: docState.textColor || '#000000' }} />
            </button>
            <button
              type="button"
              onClick={(e) => toggleDropdown('textColor', e)}
              className={`px-1 h-full rounded-md border home-ribbon-trigger transition cursor-pointer flex items-center justify-center ${
                activeDropdown === 'textColor'
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-600'
              }`}
              title="لوحة ألوان النص"
            >
              <ChevronDown className="w-2.5 h-2.5" />
            </button>
          </div>

          {/* Text Color Popover */}
          {activeDropdown === 'textColor' && (
            <div
              style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
              className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-3 z-[9999] w-72 space-y-2.5 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
            >
              <div className="flex items-center justify-between pb-1.5 border-b">
                <span className="font-bold text-slate-800 text-xs">ألوان النص</span>
                <span className="text-[10px] bg-blue-50 text-blue-700 font-bold px-2 py-0.5 rounded">لوحة متكاملة</span>
              </div>

              {/* Scope */}
              <div className="flex items-center justify-between bg-slate-100 p-1 rounded-lg text-[10px] font-bold">
                <span className="text-slate-600 px-1">النطاق:</span>
                <div className="flex gap-1">
                  <button
                    type="button"
                    onClick={() => setTextColorScope('selected')}
                    className={`px-2 py-0.5 rounded ${textColorScope === 'selected' ? 'bg-blue-600 text-white' : 'text-slate-700'}`}
                  >
                    المحدد
                  </button>
                  <button
                    type="button"
                    onClick={() => setTextColorScope('paragraph')}
                    className={`px-2 py-0.5 rounded ${textColorScope === 'paragraph' ? 'bg-blue-600 text-white' : 'text-slate-700'}`}
                  >
                    الفقرة
                  </button>
                  <button
                    type="button"
                    onClick={() => setTextColorScope('wholeDoc')}
                    className={`px-2 py-0.5 rounded ${textColorScope === 'wholeDoc' ? 'bg-blue-600 text-white' : 'text-slate-700'}`}
                  >
                    المستند
                  </button>
                </div>
              </div>

              {/* Standard Colors Grid */}
              <div className="space-y-1">
                <span className="text-[10px] font-bold text-slate-600">الألوان القياسية:</span>
                <div className="grid grid-cols-7 gap-1.5">
                  {[
                    '#000000', '#1e293b', '#475569', '#64748b', '#94a3b8', '#cbd5e1', '#ffffff',
                    '#1e3a8a', '#2563eb', '#0284c7', '#0891b2', '#065f46', '#16a34a', '#84cc16',
                    '#b45309', '#ea580c', '#dc2626', '#991b1b', '#581c87', '#7c3aed', '#db2777'
                  ].map((hex) => (
                    <button
                      key={hex}
                      type="button"
                      onClick={() => applyTextColor(hex)}
                      className={`w-7 h-7 rounded-md border transition hover:scale-110 flex items-center justify-center ${
                        docState.textColor === hex ? 'ring-2 ring-blue-500 shadow-sm' : 'border-slate-300'
                      }`}
                      style={{ backgroundColor: hex }}
                      title={hex}
                    >
                      {docState.textColor === hex && (
                        <Check className={`w-3.5 h-3.5 ${hex === '#ffffff' || hex === '#cbd5e1' ? 'text-black' : 'text-white'}`} />
                      )}
                    </button>
                  ))}
                </div>
              </div>

              {/* Custom Color Picker */}
              <div className="pt-2 border-t flex items-center justify-between">
                <span className="text-[11px] font-bold text-slate-700">لون مخصص:</span>
                <input
                  type="color"
                  value={docState.textColor || '#000000'}
                  onChange={(e) => applyTextColor(e.target.value)}
                  className="w-8 h-7 rounded cursor-pointer border border-slate-300 p-0"
                  title="اختر أي لون مخصص"
                />
              </div>
            </div>
          )}
        </div>

        {/* Highlight Color Trigger 🖍️ */}
        <div className="relative inline-flex items-center">
          <div className="flex items-center h-[22px] gap-0.5">
            <button
              type="button"
              onMouseDown={handleBtnMouseDown}
              onClick={() => applyHighlightColor('#fef08a')}
              className="px-1.5 h-full flex items-center gap-1 bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-[11px] font-semibold text-slate-800 transition cursor-pointer"
              title="تمييز النص بالأصفر"
            >
              <Highlighter className="w-3.5 h-3.5 text-amber-600" />
            </button>
            <button
              type="button"
              onClick={(e) => toggleDropdown('highlight', e)}
              className={`px-1 h-full rounded-md border home-ribbon-trigger transition cursor-pointer flex items-center justify-center ${
                activeDropdown === 'highlight'
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-600'
              }`}
              title="ألوان تمييز النص (15 لوناً)"
            >
              <ChevronDown className="w-2.5 h-2.5" />
            </button>
          </div>

          {/* Highlight Color Popover */}
          {activeDropdown === 'highlight' && (
            <div
              style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
              className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2.5 z-[9999] w-64 space-y-2 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
            >
              <div className="font-bold text-slate-800 text-[11px] pb-1 border-b">ألوان تمييز النص (Highlighter):</div>
              <div className="grid grid-cols-5 gap-1.5">
                {[
                  { name: 'أصفر', hex: '#ffff00' },
                  { name: 'أخضر', hex: '#00ff00' },
                  { name: 'سماوي', hex: '#00ffff' },
                  { name: 'وردي', hex: '#ff00ff' },
                  { name: 'أزرق', hex: '#60a5fa' },
                  { name: 'أحمر', hex: '#f87171' },
                  { name: 'كحلي', hex: '#3b82f6' },
                  { name: 'بترولي', hex: '#14b8a6' },
                  { name: 'بنفسجي', hex: '#c084fc' },
                  { name: 'رمادي', hex: '#cbd5e1' },
                ].map((item) => (
                  <button
                    key={item.hex}
                    type="button"
                    onClick={() => applyHighlightColor(item.hex)}
                    style={{ backgroundColor: item.hex }}
                    className="h-7 rounded-md border border-slate-300 transition hover:scale-105"
                    title={item.name}
                  />
                ))}
              </div>
              <button
                type="button"
                onClick={() => applyHighlightColor('transparent')}
                className="w-full text-center py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-md font-bold text-xs"
              >
                بلا لون تمييز ✕
              </button>
            </div>
          )}
        </div>

      </div>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* ================= 3. التشكيل العربي والحركات (TASHKEEL GROUP) ================= */}
      <div className="relative inline-flex items-center shrink-0">
        <button
          type="button"
          onClick={(e) => toggleDropdown('tashkeel', e)}
          className={`flex items-center gap-1.5 px-2.5 h-[28px] border rounded-lg text-[11px] font-semibold home-ribbon-trigger shadow-2xs transition cursor-pointer ${
            activeDropdown === 'tashkeel'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
          }`}
          title="التشكيل والحركات العربية (فتحة، ضمة، كسرة، شدة، كشيدة)"
        >
          <span className="font-serif font-black text-amber-700 text-sm">َ ً ُ ّ</span>
          <span>التشكيل</span>
          <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
        </button>

        {/* Tashkeel Popover */}
        {activeDropdown === 'tashkeel' && (
          <div
            style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
            className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-3 z-[9999] w-72 space-y-2 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
          >
            <div className="flex items-center justify-between pb-1.5 border-b">
              <span className="font-bold text-slate-800 text-xs">حركات وتشكيل اللغة العربية:</span>
              <span className="text-[10px] text-amber-700 font-bold bg-amber-50 px-1.5 py-0.5 rounded">عربي أصيل</span>
            </div>

            <div className="grid grid-cols-4 gap-1.5">
              {[
                { label: 'فتحة', char: 'َ', symbol: 'ـَ' },
                { label: 'تنوين فتح', char: 'ً', symbol: 'ـً' },
                { label: 'ضمة', char: 'ُ', symbol: 'ـُ' },
                { label: 'تنوين ضم', char: 'ٌ', symbol: 'ـٌ' },
                { label: 'كسرة', char: 'ِ', symbol: 'ـِ' },
                { label: 'تنوين كسر', char: 'ٍ', symbol: 'ـٍ' },
                { label: 'سكون', char: 'ْ', symbol: 'ـْ' },
                { label: 'شدة', char: 'ّ', symbol: 'ـّ' },
                { label: 'شدة وفتحة', char: 'َّ', symbol: 'ـَّ' },
                { label: 'شدة وضمة', char: 'ُّ', symbol: 'ـُّ' },
                { label: 'شدة وكسرة', char: 'ِّ', symbol: 'ـِّ' },
                { label: 'تطويل (كشيدة)', char: 'ـ', symbol: 'ـــ' },
              ].map((item) => (
                <button
                  key={item.label}
                  type="button"
                  onClick={() => applyDiacritic(item.char)}
                  className="p-1.5 bg-slate-50 hover:bg-amber-100 hover:text-amber-900 border border-slate-200 rounded-lg flex flex-col items-center justify-center transition cursor-pointer"
                  title={item.label}
                >
                  <span className="text-base font-serif font-bold text-slate-900">{item.symbol}</span>
                  <span className="text-[9px] text-slate-500 font-medium">{item.label}</span>
                </button>
              ))}
            </div>

            <div className="pt-2 border-t">
              <button
                type="button"
                onClick={handleRemoveAllTashkeel}
                className="w-full py-1 bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 rounded-lg font-bold text-xs flex items-center justify-center gap-1 transition cursor-pointer"
              >
                <span>حذف كافة حركات التشكيل من النص ✕</span>
              </button>
            </div>
          </div>
        )}
      </div>

      </div>

      {/* السطر الثاني: الفقرة والمحاذاة، الأنماط السريعة، التحرير والبحث */}
      <div className="ribbon-scroll-row gap-1.5 px-1">
      {/* ================= 4. الفقرة والمحاذاة (PARAGRAPH & ALIGNMENT GROUP) ================= */}
      <div className="flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
        {/* Text Direction RTL / LTR Toggle */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => {
            const nextDir = activeDirection === 'ltr' ? 'rtl' : 'ltr';
            setActiveDirection(nextDir);
            onUpdateDoc({ direction: nextDir });
            const editors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');
            editors.forEach(editor => {
              editor.dir = nextDir;
              editor.style.direction = nextDir;
              editor.style.textAlign = nextDir === 'rtl' ? 'right' : 'left';
              normalizeEditorListsDirection(editor, nextDir, { forceDir: true });
            });
            onUpdateDoc({ direction: nextDir, textAlign: nextDir === 'rtl' ? 'right' : 'left', contentHtml: getFullDocHtml() });
          }}
          className={`px-2 h-full rounded-md border flex items-center gap-1 text-[11px] font-semibold transition cursor-pointer ${
            activeDirection === 'ltr'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
          }`}
          title={`اتجاه النص: ${activeDirection === 'ltr' ? 'يسار ليمين (LTR)' : 'يمين ليسار (RTL)'}`}
        >
          <ArrowRightLeft className="w-3.5 h-3.5 text-sky-700" />
          <span>{activeDirection === 'ltr' ? 'LTR' : 'RTL'}</span>
        </button>

        <div className="w-px h-3.5 bg-sky-300/55 mx-0.5" />

        {/* Indents */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => handleIndent('outdent')}
          className="px-1.5 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-slate-700 transition cursor-pointer flex items-center justify-center"
          title="تقليل المسافة البادئة (Outdent)"
        >
          <Outdent className="w-3.5 h-3.5" />
        </button>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => handleIndent('indent')}
          className="px-1.5 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-slate-700 transition cursor-pointer flex items-center justify-center"
          title="زيادة المسافة البادئة (Indent)"
        >
          <Indent className="w-3.5 h-3.5" />
        </button>

        <div className="w-px h-3.5 bg-sky-300/55 mx-0.5" />

        {/* Professional Smart Alignment & Arabic Kashida Toolbar (MS Word Style) */}
        <AlignmentRibbon
          activeAlignment={activeAlign}
          activeKashida={kashidaLevel}
          onBeforeAction={() => {
            window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
            restoreSelection();
          }}
          onAfterAction={saveCurrentSelection}
          onAlignmentChange={(align, kashida) => {
            setActiveAlign(align);
            setKashidaLevel(kashida);
            saveCurrentSelection();
            onUpdateDoc({
              ...(isAllDocSelected() ? { textAlign: align } : {}),
              contentHtml: getFullDocHtml(),
            });
            dispatchReflow();
          }}
        />

        {/* First Line Indent Dropdown Tool (المسافة البادئة للسطر الأول) */}
        <div className="relative inline-flex items-center h-full">
          <button
            type="button"
            onClick={(e) => toggleDropdown('firstLineIndent', e)}
            className={`flex items-center gap-1 px-2 h-full rounded-md border text-[11px] font-semibold transition cursor-pointer home-ribbon-trigger ${
              activeDropdown === 'firstLineIndent' || (docState.firstLineIndent ?? 0) > 0
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
            }`}
            title="تطبيق المسافة البادئة للسطر الأول للفقرة (First Line Indent)"
          >
            <Indent className="w-3.5 h-3.5 text-sky-700" />
            <span className="hidden md:inline">بداية السطر</span>
            <span className="text-[10px] text-sky-800 font-mono bg-white/80 px-1 rounded border border-sky-200">
              {docState.firstLineIndent ? `${docState.firstLineIndent}cm` : '0'}
            </span>
            <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
          </button>

          {activeDropdown === 'firstLineIndent' && (
            <div
              style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
              className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2.5 z-[9999] w-56 space-y-1.5 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
            >
              <div className="font-bold text-slate-800 text-[11px] pb-1 border-b flex items-center justify-between">
                <span>المسافة البادئة للسطر الأول:</span>
                <Indent className="w-3.5 h-3.5 text-blue-600" />
              </div>
              <div className="space-y-1">
                {[
                  { label: 'بدون مسافة (0 سم)', val: 0 },
                  { label: '0.5 سم (مسافة صغيرة)', val: 0.5 },
                  { label: '1.0 سم (مسافة معيارية)', val: 1.0 },
                  { label: '1.25 سم (المعيار الرسمي 0.5 بوصة)', val: 1.25 },
                  { label: '1.5 سم (مسافة واسعة)', val: 1.5 },
                  { label: '2.0 سم (مسافة كبيرة)', val: 2.0 },
                ].map((item) => (
                  <button
                    key={item.val}
                    type="button"
                    onClick={() => handleFirstLineIndent(item.val)}
                    className={`w-full text-right px-2.5 py-1 rounded-lg flex items-center justify-between font-medium cursor-pointer transition ${
                      (docState.firstLineIndent ?? 0) === item.val
                        ? 'bg-gradient-to-b from-amber-100 to-orange-100 text-amber-950 font-bold border border-amber-400 shadow-2xs'
                        : 'hover:bg-sky-50 text-slate-800'
                    }`}
                  >
                    <span>{item.label}</span>
                    {(docState.firstLineIndent ?? 0) === item.val && (
                      <Check className="w-3.5 h-3.5 text-amber-700" />
                    )}
                  </button>
                ))}
              </div>
            </div>
          )}
        </div>

        <div className="w-px h-3.5 bg-sky-300/55" />

        {/* Line Spacing Selector */}
        <div className="flex items-center gap-1 h-full">
          <button
            type="button"
            onClick={(e) => toggleDropdown('lineSpacing', e)}
            className={`px-2 h-full rounded-md border flex items-center gap-0.5 text-[11px] font-semibold transition cursor-pointer ${
              activeDropdown === 'lineSpacing'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
            }`}
            title="تباعد الأسطر والفقرات"
          >
            <span>تباعد</span>
            <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
          </button>

          {activeDropdown === 'lineSpacing' && (() => {
            const handleLineSpacingChange = (spacingValue: number) => {
              const allSelected = isAllDocSelected();
              restoreSelection();
              const sel = window.getSelection();
              const effectiveRange =
                sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
              const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);
              const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');

              if (!allSelected && hasSelection && effectiveRange) {
                const targetBlocks = getIntersectingBlocks(effectiveRange, allEditors);
                if (targetBlocks.length > 0) {
                  targetBlocks.forEach((blk) => {
                    blk.style.lineHeight = `${spacingValue}`;
                    blk.querySelectorAll<HTMLElement>('span, font, strong, b, em, i, u').forEach((child) => {
                      if (child.style && child.style.lineHeight) {
                        child.style.lineHeight = '';
                      }
                    });
                  });
                }
                onUpdateDoc({ contentHtml: getFullDocHtml() });
              } else {
                allEditors.forEach((ed) => {
                  ed.style.lineHeight = `${spacingValue}`;
                  ed.querySelectorAll<HTMLElement>('p, div, span, li, h1, h2, h3, h4, h5, h6, blockquote, td, th').forEach((el) => {
                    if (el.style && el.style.lineHeight) {
                      el.style.lineHeight = '';
                    }
                  });
                });
                onUpdateDoc({
                  lineSpacing: spacingValue,
                  contentHtml: getFullDocHtml(),
                });
              }

              dispatchReflow();
              setActiveDropdown(null);
            };

            return (
              <div
                style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
                className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2 z-[9999] w-48 space-y-0.5 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5 select-none"
                dir="rtl"
              >
                <div className="text-[11px] font-bold text-slate-700 pb-1 mb-1 border-b border-slate-200">
                  تباعد الأسطر:
                </div>
                <div className="space-y-0.5">
                  {[
                    { label: '1.0 سطر', val: 1.0 },
                    { label: '1.15 سطر (قياسي)', val: 1.15 },
                    { label: '1.5 سطر', val: 1.5 },
                    { label: '2.0 سطر (مزدوج)', val: 2.0 },
                    { label: '2.5 سطر', val: 2.5 },
                    { label: '3.0 سطر', val: 3.0 },
                  ].map((item) => {
                    const isSelected = docState?.lineSpacing === item.val;
                    return (
                      <button
                        key={item.val}
                        type="button"
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => handleLineSpacingChange(item.val)}
                        className={`w-full text-right px-2.5 py-1.5 rounded-lg text-xs font-bold transition flex items-center justify-between cursor-pointer ${
                          isSelected
                            ? 'bg-gradient-to-b from-amber-100 to-orange-100 text-amber-950 border border-amber-400 shadow-2xs'
                            : 'hover:bg-sky-50 text-slate-700 hover:text-sky-800'
                        }`}
                      >
                        <span>{item.label}</span>
                        <span className="font-mono text-[10px] opacity-80">{item.val}</span>
                      </button>
                    );
                  })}
                </div>
              </div>
            );
          })()}
        </div>

        <div className="w-px h-3.5 bg-sky-300/55" />

        {/* Word Spacing (تباعد الكلمات) */}
        <div className="relative inline-flex items-center h-full">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('wordSpacing', e)}
            className={`px-2 h-full rounded-md border flex items-center gap-1 text-[11px] font-semibold transition cursor-pointer home-ribbon-trigger whitespace-nowrap ${
              activeDropdown === 'wordSpacing' || activeCaretWordSpacing.value !== 0
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
            }`}
            title="تباعد الكلمات (Word Spacing)"
          >
            <span>تباعد الكلمات</span>
            <span className="font-mono text-[9.5px] bg-white/80 px-1 rounded border border-sky-200 text-sky-800">
              {activeCaretWordSpacing.value === 0 ? '0' : `${activeCaretWordSpacing.value}${activeCaretWordSpacing.unit}`}
            </span>
            <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
          </button>

          {activeDropdown === 'wordSpacing' && (
            <div
              style={{
                ...(dropdownCoords.top !== undefined
                  ? { top: dropdownCoords.top, maxHeight: '76vh', overflowY: 'auto' }
                  : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }),
                right: Math.min(Math.max(8, dropdownCoords.right), Math.max(8, window.innerWidth - 284)),
              }}
              className="fixed bg-white/95 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2.5 z-[9999] w-[274px] space-y-2 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
              dir="rtl"
            >
              <div className="flex items-center justify-between border-b border-slate-100 pb-1.5">
                <span className="font-bold text-slate-800 text-[11px]">تباعد الكلمات</span>
                <button
                  type="button"
                  onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                  onClick={() => applyTypographySpacing('wordSpacing', 0, activeCaretWordSpacing.unit, wordSpacingScope)}
                  className="text-[10px] font-bold text-sky-700 hover:underline cursor-pointer"
                >
                  إعادة تعيين (0)
                </button>
              </div>

              <div className="grid grid-cols-3 gap-1 bg-slate-100 p-0.5 rounded-lg text-[9.5px] font-bold">
                <button
                  type="button"
                  onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                  onClick={() => setWordSpacingScope('selected')}
                  className={`py-0.5 rounded text-center cursor-pointer ${wordSpacingScope === 'selected' ? 'bg-blue-600 text-white' : 'text-slate-600'}`}
                >
                  المحدد
                </button>
                <button
                  type="button"
                  onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                  onClick={() => setWordSpacingScope('paragraph')}
                  className={`py-0.5 rounded text-center cursor-pointer ${wordSpacingScope === 'paragraph' ? 'bg-blue-600 text-white' : 'text-slate-600'}`}
                >
                  الفقرة
                </button>
                <button
                  type="button"
                  onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                  onClick={() => setWordSpacingScope('wholeDoc')}
                  className={`py-0.5 rounded text-center cursor-pointer ${wordSpacingScope === 'wholeDoc' ? 'bg-blue-600 text-white' : 'text-slate-600'}`}
                >
                  المستند
                </button>
              </div>

              <div className="flex items-center gap-1">
                <button
                  type="button"
                  onMouseDown={handleBtnMouseDown}
                  onClick={() => {
                    const step = activeCaretWordSpacing.unit === 'em' ? 0.05 : 1;
                    applyTypographySpacing('wordSpacing', Math.max(-4, activeCaretWordSpacing.value - step), activeCaretWordSpacing.unit, wordSpacingScope);
                  }}
                  className="px-2 py-1 rounded border border-slate-300 bg-slate-50 hover:bg-slate-100 font-black cursor-pointer"
                >
                  −
                </button>
                <input
                  type="number"
                  step={activeCaretWordSpacing.unit === 'em' ? 0.05 : 0.5}
                  min={-4}
                  max={40}
                  value={activeCaretWordSpacing.value}
                  onChange={(e) => {
                    const n = parseFloat(e.target.value);
                    if (Number.isFinite(n)) {
                      applyTypographySpacing('wordSpacing', Math.max(-4, Math.min(40, n)), activeCaretWordSpacing.unit, wordSpacingScope);
                    }
                  }}
                  className="w-16 text-center font-mono text-[11px] font-bold border border-slate-300 rounded px-1 py-1 bg-white"
                />
                <button
                  type="button"
                  onMouseDown={handleBtnMouseDown}
                  onClick={() => {
                    const step = activeCaretWordSpacing.unit === 'em' ? 0.05 : 1;
                    applyTypographySpacing('wordSpacing', Math.min(40, activeCaretWordSpacing.value + step), activeCaretWordSpacing.unit, wordSpacingScope);
                  }}
                  className="px-2 py-1 rounded border border-slate-300 bg-slate-50 hover:bg-slate-100 font-black cursor-pointer"
                >
                  +
                </button>
                <select
                  value={activeCaretWordSpacing.unit}
                  onChange={(e) => {
                    const nextUnit = e.target.value as 'px' | 'em' | 'pt';
                    applyTypographySpacing('wordSpacing', activeCaretWordSpacing.value, nextUnit, wordSpacingScope);
                  }}
                  className="border border-slate-300 rounded px-1 py-1 text-[10.5px] font-bold bg-white cursor-pointer"
                >
                  <option value="px">px</option>
                  <option value="pt">pt</option>
                  <option value="em">em</option>
                </select>
              </div>

              <div className="grid grid-cols-3 gap-1 pt-1 border-t border-slate-100">
                {[
                  { label: 'عادي (0)', val: 0, unit: 'px' as const },
                  { label: 'متوسط (2px)', val: 2, unit: 'px' as const },
                  { label: 'مريح (4px)', val: 4, unit: 'px' as const },
                  { label: 'واسع (6px)', val: 6, unit: 'px' as const },
                  { label: '0.15em', val: 0.15, unit: 'em' as const },
                  { label: '0.3em', val: 0.3, unit: 'em' as const },
                ].map((preset) => (
                  <button
                    key={preset.label}
                    type="button"
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyTypographySpacing('wordSpacing', preset.val, preset.unit, wordSpacingScope)}
                    className={`py-1 px-1 rounded border text-[9.5px] font-bold cursor-pointer transition ${
                      activeCaretWordSpacing.value === preset.val && activeCaretWordSpacing.unit === preset.unit
                        ? 'bg-amber-100 border-amber-400 text-amber-950'
                        : 'bg-slate-50 border-slate-200 hover:bg-sky-50 text-slate-700'
                    }`}
                  >
                    {preset.label}
                  </button>
                ))}
              </div>

              {renderLineFitSection(wordSpacingScope)}
            </div>
          )}
        </div>

        {/* Letter Spacing (تباعد الأحرف) */}
        <div className="relative inline-flex items-center h-full">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('letterSpacing', e)}
            className={`px-2 h-full rounded-md border flex items-center gap-1 text-[11px] font-semibold transition cursor-pointer home-ribbon-trigger whitespace-nowrap ${
              activeDropdown === 'letterSpacing' || activeCaretLetterSpacing.value !== 0
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
            }`}
            title="تباعد الأحرف (Letter Spacing) — افتراضي 0 لحفظ اتصال الحروف العربية"
          >
            <span>تباعد الأحرف</span>
            <span className="font-mono text-[9.5px] bg-white/80 px-1 rounded border border-sky-200 text-sky-800">
              {activeCaretLetterSpacing.value === 0 ? '0' : `${activeCaretLetterSpacing.value}${activeCaretLetterSpacing.unit}`}
            </span>
            <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
          </button>

          {activeDropdown === 'letterSpacing' && (
            <div
              style={{
                ...(dropdownCoords.top !== undefined
                  ? { top: dropdownCoords.top, maxHeight: '76vh', overflowY: 'auto' }
                  : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }),
                right: Math.min(Math.max(8, dropdownCoords.right), Math.max(8, window.innerWidth - 284)),
              }}
              className="fixed bg-white/95 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2.5 z-[9999] w-[274px] space-y-2 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
              dir="rtl"
            >
              <div className="flex items-center justify-between border-b border-slate-100 pb-1.5">
                <span className="font-bold text-slate-800 text-[11px]">تباعد الأحرف</span>
                <button
                  type="button"
                  onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                  onClick={() => applyTypographySpacing('letterSpacing', 0, activeCaretLetterSpacing.unit, letterSpacingScope)}
                  className="text-[10px] font-bold text-sky-700 hover:underline cursor-pointer"
                >
                  افتراضي (0 متصل)
                </button>
              </div>

              <div className="grid grid-cols-3 gap-1 bg-slate-100 p-0.5 rounded-lg text-[9.5px] font-bold">
                <button
                  type="button"
                  onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                  onClick={() => setLetterSpacingScope('selected')}
                  className={`py-0.5 rounded text-center cursor-pointer ${letterSpacingScope === 'selected' ? 'bg-blue-600 text-white' : 'text-slate-600'}`}
                >
                  المحدد
                </button>
                <button
                  type="button"
                  onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                  onClick={() => setLetterSpacingScope('paragraph')}
                  className={`py-0.5 rounded text-center cursor-pointer ${letterSpacingScope === 'paragraph' ? 'bg-blue-600 text-white' : 'text-slate-600'}`}
                >
                  الفقرة
                </button>
                <button
                  type="button"
                  onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                  onClick={() => setLetterSpacingScope('wholeDoc')}
                  className={`py-0.5 rounded text-center cursor-pointer ${letterSpacingScope === 'wholeDoc' ? 'bg-blue-600 text-white' : 'text-slate-600'}`}
                >
                  المستند
                </button>
              </div>

              <div className="flex items-center gap-1">
                <button
                  type="button"
                  onMouseDown={handleBtnMouseDown}
                  onClick={() => {
                    const step = activeCaretLetterSpacing.unit === 'em' ? 0.02 : 0.5;
                    applyTypographySpacing('letterSpacing', Math.max(-2, activeCaretLetterSpacing.value - step), activeCaretLetterSpacing.unit, letterSpacingScope);
                  }}
                  className="px-2 py-1 rounded border border-slate-300 bg-slate-50 hover:bg-slate-100 font-black cursor-pointer"
                >
                  −
                </button>
                <input
                  type="number"
                  step={activeCaretLetterSpacing.unit === 'em' ? 0.02 : 0.25}
                  min={-2}
                  max={20}
                  value={activeCaretLetterSpacing.value}
                  onChange={(e) => {
                    const n = parseFloat(e.target.value);
                    if (Number.isFinite(n)) {
                      applyTypographySpacing('letterSpacing', Math.max(-2, Math.min(20, n)), activeCaretLetterSpacing.unit, letterSpacingScope);
                    }
                  }}
                  className="w-16 text-center font-mono text-[11px] font-bold border border-slate-300 rounded px-1 py-1 bg-white"
                />
                <button
                  type="button"
                  onMouseDown={handleBtnMouseDown}
                  onClick={() => {
                    const step = activeCaretLetterSpacing.unit === 'em' ? 0.02 : 0.5;
                    applyTypographySpacing('letterSpacing', Math.min(20, activeCaretLetterSpacing.value + step), activeCaretLetterSpacing.unit, letterSpacingScope);
                  }}
                  className="px-2 py-1 rounded border border-slate-300 bg-slate-50 hover:bg-slate-100 font-black cursor-pointer"
                >
                  +
                </button>
                <select
                  value={activeCaretLetterSpacing.unit}
                  onChange={(e) => {
                    const nextUnit = e.target.value === 'em' ? 'em' : 'px';
                    applyTypographySpacing('letterSpacing', activeCaretLetterSpacing.value, nextUnit, letterSpacingScope);
                  }}
                  className="border border-slate-300 rounded px-1 py-1 text-[10.5px] font-bold bg-white cursor-pointer"
                >
                  <option value="px">px</option>
                  <option value="em">em</option>
                </select>
              </div>

              <div className="text-[9.5px] text-amber-800 bg-amber-50/80 border border-amber-200/70 rounded px-1.5 py-1 leading-snug">
                القيمة 0 تحفظ اتصال الحروف العربية؛ التباعد الموجب يُنصح به للنصوص اللاتينية أو العناوين المتفرقة.
              </div>

              <div className="grid grid-cols-3 gap-1 pt-1 border-t border-slate-100">
                {[
                  { label: 'متصل (0)', val: 0, unit: 'px' as const },
                  { label: '0.5px', val: 0.5, unit: 'px' as const },
                  { label: '1px', val: 1, unit: 'px' as const },
                  { label: '2px', val: 2, unit: 'px' as const },
                  { label: '0.05em', val: 0.05, unit: 'em' as const },
                  { label: '0.1em', val: 0.1, unit: 'em' as const },
                ].map((preset) => (
                  <button
                    key={preset.label}
                    type="button"
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyTypographySpacing('letterSpacing', preset.val, preset.unit, letterSpacingScope)}
                    className={`py-1 px-1 rounded border text-[9.5px] font-bold cursor-pointer transition ${
                      activeCaretLetterSpacing.value === preset.val && activeCaretLetterSpacing.unit === preset.unit
                        ? 'bg-amber-100 border-amber-400 text-amber-950'
                        : 'bg-slate-50 border-slate-200 hover:bg-sky-50 text-slate-700'
                    }`}
                  >
                    {preset.label}
                  </button>
                ))}
              </div>

              {renderLineFitSection(letterSpacingScope)}
            </div>
          )}
        </div>

        <div className="w-px h-3.5 bg-sky-300/55" />

        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => {
            handleToggleBullets();
          }}
          aria-pressed={isBulletsActive}
          className={`px-1.5 h-full border rounded-md flex items-center justify-center cursor-pointer transition ${
            isBulletsActive
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 shadow-2xs'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
          }`}
          title="تعداد نقطي"
        >
          <List className="w-3.5 h-3.5" />
        </button>

        {/* Enhanced Paragraph Numbering Split Button + Library Popover */}
        <div className="relative inline-flex items-center h-full gap-0.5">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => {
              handleFormat('insertOrderedList');
              setIsOrderedListActive((prev) => !prev);
            }}
            className={`px-1.5 h-full rounded-md border transition cursor-pointer flex items-center justify-center ${
              isOrderedListActive
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 shadow-2xs'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
            }`}
            title="ترقيم الفقرات (قائمة رقمية)"
          >
            <ListOrdered className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('numberingStyles', e)}
            className={`px-1 h-full rounded-md border transition cursor-pointer flex items-center justify-center ${
              activeDropdown === 'numberingStyles' || isOrderedListActive
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-600'
            }`}
            title="مكتبة أنماط ترقيم الفقرات"
          >
            <ChevronDown className="w-2.5 h-2.5" />
          </button>

          {activeDropdown === 'numberingStyles' && (
            <div
              style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
              className="fixed bg-white/95 backdrop-blur-md rounded-2xl shadow-[0_16px_40px_-8px_rgba(15,23,42,0.22),0_4px_16px_-2px_rgba(2,132,199,0.14)] border border-sky-200/90 p-3 z-[9999] w-72 space-y-2.5 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5 text-right"
            >
              <div className="font-bold text-slate-900 text-[11.5px] pb-1.5 border-b border-slate-100 flex items-center justify-between">
                <span>مكتبة الترقيم (Numbering Library)</span>
                {isOrderedListActive && (
                  <span className="text-[9.5px] bg-amber-100 text-amber-900 px-1.5 py-0.5 rounded font-bold">نشط</span>
                )}
              </div>

              {/* Recently Used Section */}
              <div className="space-y-1">
                <div className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">التنسيقات الرقمية المستخدمة مؤخراً</div>
                <div className="grid grid-cols-3 gap-1">
                  {[
                    { id: 'decimal', title: '1. 2. 3.', preview: '1. 2. 3.' },
                    { id: 'arabic-indic', title: '١. ٢. ٣.', preview: '١. ٢. ٣.' },
                    { id: 'legal-ordinal', title: 'أولاً: ثانياً', preview: 'أولاً: ثانياً' },
                  ].map((opt) => (
                    <button
                      key={`recent-${opt.id}`}
                      type="button"
                      onMouseDown={handleBtnMouseDown}
                      onClick={() => applyNumberingStyle(opt.id)}
                      className="p-1 rounded-lg border border-slate-200 bg-slate-50 hover:bg-sky-50 text-slate-700 font-mono text-[10.5px] text-center cursor-pointer transition"
                    >
                      {opt.preview}
                    </button>
                  ))}
                </div>
              </div>

              <div className="text-[10px] font-bold text-slate-400 uppercase tracking-wider pt-1 border-t border-slate-100">مكتبة الترقيم الشاملة</div>
              <div className="grid grid-cols-3 gap-1.5">
                {[
                  { id: 'decimal', title: '1. 2. 3.', preview: '1. 2. 3.' },
                  { id: 'decimal-parentheses', title: '(1) (2) (3)', preview: '(1) (2) (3)' },
                  { id: 'decimal-comma', title: '1, 2, 3', preview: '1, 2, 3' },
                  { id: 'arabic-indic', title: '١. ٢. ٣.', preview: '١. ٢. ٣.' },
                  { id: 'arabic-abjad', title: 'أ، ب، ج', preview: 'أ، ب، ج' },
                  { id: 'upper-roman', title: 'I, II, III', preview: 'I. II. III.' },
                  { id: 'lower-roman', title: 'i, ii, iii', preview: 'i. ii. iii.' },
                  { id: 'upper-alpha', title: 'A. B. C.', preview: 'A. B. C.' },
                  { id: 'none', title: 'بلا ترقيم', preview: 'إزالة' },
                ].map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyNumberingStyle(opt.id)}
                    className={`p-1.5 rounded-xl border text-center transition flex flex-col gap-0.5 cursor-pointer ${
                      activeNumberingStyle === opt.id && isOrderedListActive
                        ? 'bg-amber-100 border-amber-400 text-amber-950 font-bold ring-1 ring-amber-300'
                        : 'bg-slate-50 border-slate-200 hover:bg-sky-50 hover:border-sky-300 text-slate-800'
                    }`}
                  >
                    <span className="font-mono text-[11px] font-bold text-sky-800">{opt.preview}</span>
                    <span className="text-[9.5px] text-slate-500 truncate">{opt.title}</span>
                  </button>
                ))}
              </div>

              <div className="pt-2 border-t border-slate-100 space-y-1.5">
                <button
                  type="button"
                  onMouseDown={handleBtnMouseDown}
                  onClick={() => {
                    try {
                      const activeEditor = document.querySelector('[data-word-target="body"]:focus') || document.querySelector('[data-word-target="body"]');
                      const table = activeEditor?.querySelector('table') || document.querySelector('table');
                      if (table) {
                        const rows = Array.from(table.querySelectorAll('tr'));
                        let count = 1;
                        for (const row of rows) {
                          const firstCell = row.querySelector('th, td');
                          if (firstCell) {
                            if (firstCell.tagName === 'TH' && count === 1) {
                              count++;
                              continue;
                            }
                            firstCell.textContent = String(count++);
                          }
                        }
                        setActiveDropdown(null);
                      }
                    } catch {}
                  }}
                  className="w-full py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl font-bold text-[11px] shadow-xs transition cursor-pointer text-center"
                >
                  🔢 ترقيم تلقائي لصفوف الجدول المدرج
                </button>
                <div className="flex items-center gap-1.5">
                  <button
                    type="button"
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyNumberingStyle('restart')}
                    className="flex-1 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg font-bold text-[10px] transition cursor-pointer"
                  >
                    إعادة الترقيم من 1
                  </button>
                  <button
                    type="button"
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyNumberingStyle('none')}
                    className="flex-1 py-1 bg-rose-50 hover:bg-rose-100 text-rose-700 rounded-lg font-bold text-[10px] transition cursor-pointer"
                  >
                    بلا ترقيم ✕
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => handleIndent('outdent')}
          className="px-1.5 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-slate-700 transition cursor-pointer flex items-center justify-center"
          title="إنقاص المسافة البادئة"
        >
          <Outdent className="w-3.5 h-3.5" />
        </button>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => handleIndent('indent')}
          className="px-1.5 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-slate-700 transition cursor-pointer flex items-center justify-center"
          title="زيادة المسافة البادئة"
        >
          <Indent className="w-3.5 h-3.5" />
        </button>

        <div className="w-px h-3.5 bg-sky-300/55" />

        {/* Paragraph Shading Trigger */}
        <div className="relative inline-flex items-center h-full">
          <button
            type="button"
            onClick={(e) => toggleDropdown('paragraphShading', e)}
            className={`px-1.5 h-full rounded-md border flex items-center gap-0.5 transition cursor-pointer ${
              activeDropdown === 'paragraphShading'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-700'
            }`}
            title="تظليل خلفية الفقرة"
          >
            <PaintBucket className="w-3.5 h-3.5 text-sky-700" />
            <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
          </button>

          {activeDropdown === 'paragraphShading' && (
            <div
              style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
              className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2.5 z-[9999] w-56 space-y-2 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
            >
              <div className="font-bold text-slate-800 text-[11px] pb-1 border-b">تظليل خلفية الفقرة:</div>
              <div className="grid grid-cols-5 gap-1.5">
                {[
                  '#f8fafc', '#eff6ff', '#fef3c7', '#f0fdf4', '#f5f3ff',
                  '#fee2e2', '#ccfbf1', '#fae8ff', '#fed7aa', '#e2e8f0',
                  '#1e3a8a', '#b45309', '#047857', '#6d28d9', '#be123c'
                ].map((hex) => (
                  <button
                    key={hex}
                    type="button"
                    onClick={() => applyParagraphShading(hex)}
                    style={{ backgroundColor: hex }}
                    className="h-7 rounded border border-slate-300 transition hover:scale-105 shadow-2xs"
                    title={hex}
                  />
                ))}
              </div>
              <button
                type="button"
                onClick={() => applyParagraphShading('transparent')}
                className="w-full py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded font-bold text-xs"
              >
                بلا تظليل ✕
              </button>
            </div>
          )}
        </div>

        {/* Paragraph Border Trigger */}
        <div className="relative inline-flex items-center h-full">
          <button
            type="button"
            onClick={(e) => toggleDropdown('paragraphBorders', e)}
            className={`px-1.5 h-full rounded-md border flex items-center gap-0.5 transition cursor-pointer ${
              activeDropdown === 'paragraphBorders'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-700'
            }`}
            title="حدود الإطار للفقرة"
          >
            <Square className="w-3.5 h-3.5 text-slate-700" />
            <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
          </button>

          {activeDropdown === 'paragraphBorders' && (
            <div
              style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
              className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2 z-[9999] w-48 space-y-1 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
            >
              <div className="font-bold text-slate-700 text-[11px] pb-1 border-b">إطار الحدود:</div>
              <button
                type="button"
                onClick={() => applyParagraphBorder('box')}
                className="w-full text-right px-2 py-1 hover:bg-slate-100 rounded font-medium flex items-center justify-between"
              >
                <span>إطار خارجي كامل</span>
                <span className="border border-slate-700 w-4 h-3 inline-block rounded-2xs" />
              </button>
              <button
                type="button"
                onClick={() => applyParagraphBorder('right')}
                className="w-full text-right px-2 py-1 hover:bg-slate-100 rounded font-medium flex items-center justify-between"
              >
                <span>شريط جانبي أيمن (رسمي)</span>
                <span className="border-r-2 border-blue-700 w-3 h-3 inline-block" />
              </button>
              <button
                type="button"
                onClick={() => applyParagraphBorder('bottom')}
                className="w-full text-right px-2 py-1 hover:bg-slate-100 rounded font-medium flex items-center justify-between"
              >
                <span>خط سفلي مفرد</span>
                <span className="border-b border-slate-700 w-4 h-3 inline-block" />
              </button>
              <button
                type="button"
                onClick={() => applyParagraphBorder('double_bottom')}
                className="w-full text-right px-2 py-1 hover:bg-slate-100 rounded font-medium flex items-center justify-between"
              >
                <span>خط سفلي مزدوج</span>
                <span className="border-b-2 border-double border-slate-700 w-4 h-3 inline-block" />
              </button>
              <button
                type="button"
                onClick={() => applyParagraphBorder('none')}
                className="w-full text-right px-2 py-1 hover:bg-rose-50 text-rose-600 rounded font-bold border-t pt-1"
              >
                إزالة الحدود ✕
              </button>
            </div>
          )}
        </div>

      </div>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* ================= 5. الأنماط السريعة (STYLES GROUP) ================= */}
      <div className="flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => applyHeadingStyle('p')}
          className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md font-semibold text-slate-800 text-[11px] transition cursor-pointer"
          title="عادي (Normal)"
        >
          عادي
        </button>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => applyHeadingStyle('h1')}
          className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md font-bold text-sky-900 text-[11px] transition cursor-pointer"
          title="عنوان رئيسي (Heading 1)"
        >
          عنوان 1
        </button>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => applyHeadingStyle('h2')}
          className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md font-bold text-indigo-800 text-[11px] transition cursor-pointer"
          title="عنوان فرعي (Heading 2)"
        >
          عنوان 2
        </button>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => applyHeadingStyle('h3')}
          className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md font-bold text-emerald-800 text-[11px] transition cursor-pointer"
          title="عنوان ثالث (Heading 3)"
        >
          عنوان 3
        </button>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => applyHeadingStyle('blockquote')}
          className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md font-serif font-semibold italic text-amber-900 text-[11px] transition cursor-pointer"
          title="اقتباس رسمي مميز"
        >
          اقتباس
        </button>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => applyHeadingStyle('callout')}
          className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 text-sky-900 rounded-md font-semibold text-[11px] transition cursor-pointer"
          title="صندوق تنبيه / ملحوظة"
        >
          💡 تنبيه
        </button>

        {customStyles.length > 0 && (
          <div className="relative inline-flex items-center h-full">
            <button
              type="button"
              onClick={(e) => toggleDropdown('stylesGallery', e)}
              className={`flex items-center gap-1 px-2 h-full rounded-md border text-[11px] font-semibold transition cursor-pointer ${
                activeDropdown === 'stylesGallery'
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
              }`}
              title="أنماطي المخصصة المحفوظة"
            >
              <Palette className="w-3.5 h-3.5 text-indigo-600" />
              <span>أنماطي ({customStyles.length})</span>
              <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
            </button>

            {activeDropdown === 'stylesGallery' && (
              <div
                style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
                className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2.5 z-[9999] w-60 space-y-1.5 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
              >
                <div className="font-bold text-slate-800 text-[11px] pb-1 border-b flex items-center justify-between">
                  <span>الأنماط المخصصة المحفوظة:</span>
                  <Palette className="w-3.5 h-3.5 text-indigo-600" />
                </div>
                <div className="space-y-1 max-h-48 overflow-y-auto">
                  {customStyles.map((st) => (
                    <button
                      key={st.id}
                      type="button"
                      onClick={() => {
                        onApplyCustomStyle?.(st);
                        setActiveDropdown(null);
                      }}
                      className={`w-full text-right p-2 rounded-lg border flex items-center justify-between transition cursor-pointer ${st.cardClass}`}
                    >
                      <span className="font-bold">{st.title}</span>
                      <span className="text-[10px] opacity-80">{st.preview}</span>
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>
        )}

        <button
          type="button"
          onClick={onOpenSaveStyle}
          className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-indigo-700 transition cursor-pointer flex items-center gap-1"
          title="حفظ التنسيق الحالي كنمط جديد مخصص"
        >
          <BookmarkPlus className="w-3.5 h-3.5" />
          <span className="hidden xl:inline text-[11px] font-semibold">حفظ النمط</span>
        </button>
      </div>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* ================= 6. التحرير والبحث (EDITING & TOOLS GROUP) ================= */}
      <div className="flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => onOpenFindReplace('find')}
          className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-[11px] font-semibold text-slate-800 transition cursor-pointer"
          title="بحث عن كلمة أو نص (Ctrl+F)"
        >
          <Search className="w-3.5 h-3.5 text-sky-700" />
          <span>بحث</span>
        </button>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => onOpenFindReplace('replace')}
          className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-slate-800 text-[11px] font-semibold transition cursor-pointer"
          title="استبدال الكلمات (Ctrl+H)"
        >
          استبدال
        </button>

        <button
          type="button"
          onClick={() => onExecCommand('selectAll')}
          className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 text-slate-800 rounded-md text-[11px] font-semibold transition cursor-pointer"
          title="تحديد كافة صفحات ومحتوى المستند بالكامل (Ctrl+A)"
        >
          <CheckSquare className="w-3.5 h-3.5 text-sky-700" />
          <span>تحديد الكل</span>
        </button>

        <button
          type="button"
          onClick={onRemoveManualPageBreaks}
          className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 text-slate-800 rounded-md text-[11px] font-semibold transition cursor-pointer"
          title="إزالة الفواصل اليدوية وتفعيل التدفق التلقائي الكامل بين الصفحات"
        >
          <span className="text-teal-700 font-bold">⚡</span>
          <span>تدفق تلقائي</span>
        </button>

        <button
          type="button"
          onClick={onToggleFormattingMarks}
          className={`flex items-center gap-1 px-2 h-full border rounded-md text-[11px] font-semibold transition cursor-pointer ${
            docState.showFormattingMarks
              ? 'bg-amber-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
          }`}
          title="إظهار/إخفاء علامات التنسيق ونهاية الفقرات (¶)"
        >
          <span className="font-mono font-bold text-sky-700">¶</span>
          <span>علامات (¶)</span>
        </button>

        <div className="relative inline-flex items-center h-full">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('extraSpaces', e)}
            className={`home-ribbon-trigger flex items-center gap-1 px-2 h-full rounded-md border text-[11px] font-semibold transition cursor-pointer whitespace-nowrap ${
              activeDropdown === 'extraSpaces'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
            }`}
            title="حذف المسافات الزائدة وتنظيف التباعد المتكرر (^w)"
          >
            <Eraser className="w-3.5 h-3.5 text-teal-700" />
            <span>حذف المسافات الزائدة</span>
            <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
          </button>

          {spaceCleanupStatus && (
            <div className="fixed bottom-16 left-1/2 -translate-x-1/2 bg-slate-900 text-white text-xs font-bold px-3.5 py-1.5 rounded-lg shadow-lg z-[10000] pointer-events-none">
              {spaceCleanupStatus}
            </div>
          )}

          {activeDropdown === 'extraSpaces' && (
            <div
              style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
              className="fixed bg-white/95 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2.5 z-[9999] w-72 space-y-2 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5 text-right"
            >
              <div className="flex items-center justify-between border-b border-slate-100 pb-1.5">
                <span className="font-bold text-slate-800 text-[11.5px]">تنظيف المسافات الزائدة (^w)</span>
                <span className="text-[10px] font-semibold text-sky-700">
                  النطاق: {spaceCleanupScopeHint === 'selection' ? 'النص المحدد' : 'كامل المستند'}
                </span>
              </div>

              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => handleCleanupExtraSpaces('normalize')}
                className="w-full text-right p-2 rounded-lg border border-emerald-200 bg-emerald-50/70 hover:bg-emerald-100/80 transition cursor-pointer space-y-0.5"
              >
                <div className="font-bold text-emerald-900 text-[11.5px]">توحيد المسافات (موصى به)</div>
                <div className="text-[10px] text-emerald-800/90 leading-snug">
                  تحويل المسافات المتكررة وعلامات الجدولة إلى مسافة واحدة طبيعية مع الحفاظ على الفقرات والتنسيق.
                </div>
              </button>

              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => handleCleanupExtraSpaces('stripAll')}
                className="w-full text-right p-2 rounded-lg border border-rose-200 bg-rose-50/60 hover:bg-rose-100/80 transition cursor-pointer space-y-0.5"
              >
                <div className="font-bold text-rose-900 text-[11.5px]">حذف المسافات بالكامل (وضع ^w)</div>
                <div className="text-[10px] text-rose-800/90 leading-snug">
                  إزالة جميع المسافات داخل النطاق المحدد دون مسافة بديلة.
                </div>
              </button>

              <div className="pt-1 border-t border-slate-100 flex justify-between items-center">
                <button
                  type="button"
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => {
                    restoreSelection();
                    setActiveDropdown(null);
                    onOpenFindReplace('replace', '^w');
                  }}
                  className="text-[10.5px] font-bold text-blue-700 hover:text-blue-900 hover:underline cursor-pointer"
                >
                  فتح نافذة البحث والاستبدال (^w)...
                </button>
              </div>
            </div>
          )}
        </div>

        <div className="w-px h-3.5 bg-sky-300/55" />

        {/* Live Spell Check Toggle & Custom Dictionary Manager */}
        <div className="relative inline-flex items-center h-full gap-0.5">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => onUpdateDoc({ spellCheckEnabled: docState.spellCheckEnabled === false })}
            aria-pressed={docState.spellCheckEnabled !== false}
            className={`flex items-center gap-1 px-2 h-full rounded-md border text-[11px] font-semibold transition cursor-pointer whitespace-nowrap ${
              docState.spellCheckEnabled !== false
                ? 'bg-gradient-to-b from-emerald-50 to-teal-100 text-emerald-950 border-emerald-400 font-bold shadow-2xs'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-700'
            }`}
            title={
              docState.spellCheckEnabled !== false
                ? 'إيقاف التدقيق الإملائي التلقائي المباشر'
                : 'تفعيل التدقيق الإملائي التلقائي المباشر'
            }
          >
            <SpellCheck className={`w-3.5 h-3.5 ${docState.spellCheckEnabled !== false ? 'text-emerald-700' : 'text-slate-500'}`} />
            <span>التدقيق الإملائي</span>
          </button>
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('spellCheckDict', e)}
            className={`home-ribbon-trigger px-1.5 h-full rounded-md border flex items-center gap-0.5 text-[10px] font-bold transition cursor-pointer ${
              activeDropdown === 'spellCheckDict'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-700'
            }`}
            title="إدارة القاموس المخصص للمستخدم"
          >
            <BookOpen className="w-3 h-3 text-sky-700" />
            {userDictWords.length > 0 && (
              <span className="font-mono text-[9.5px] text-sky-800">{userDictWords.length}</span>
            )}
            <ChevronDown className="w-2.5 h-2.5" />
          </button>

          {activeDropdown === 'spellCheckDict' && (
            <div
              style={{
                ...(dropdownCoords.top !== undefined
                  ? { top: dropdownCoords.top }
                  : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }),
                right: Math.min(Math.max(8, dropdownCoords.right), Math.max(8, window.innerWidth - 280)),
              }}
              className="fixed bg-white/95 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-2.5 z-[9999] w-[270px] space-y-2 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5 text-right"
              dir="rtl"
            >
              <div className="flex items-center justify-between border-b border-slate-100 pb-1.5">
                <span className="font-bold text-slate-800 text-[11px]">القاموس الشخصي ({userDictWords.length})</span>
                {userDictWords.length > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      clearUserDictionary();
                      setUserDictWords([]);
                    }}
                    className="text-[10px] font-bold text-rose-600 hover:underline cursor-pointer"
                  >
                    مسح الكل
                  </button>
                )}
              </div>

              <form
                onSubmit={(e) => {
                  e.preventDefault();
                  const w = newDictWord.trim();
                  if (w) {
                    addWordToDictionary(w);
                    setUserDictWords(getUserDictionaryWords());
                    setNewDictWord('');
                  }
                }}
                className="flex items-center gap-1"
              >
                <input
                  type="text"
                  value={newDictWord}
                  onChange={(e) => setNewDictWord(e.target.value)}
                  placeholder="أضف كلمة صحيحة للقاموس..."
                  className="flex-1 border border-slate-300 rounded-md px-2 py-1 text-[11px] bg-white focus:outline-none focus:ring-1 focus:ring-blue-500"
                />
                <button
                  type="submit"
                  className="px-2 py-1 rounded-md bg-blue-600 hover:bg-blue-700 text-white text-[10.5px] font-bold cursor-pointer"
                >
                  إضافة
                </button>
              </form>

              <div className="max-h-36 overflow-y-auto space-y-1">
                {userDictWords.length === 0 ? (
                  <div className="text-[10.5px] text-slate-400 text-center py-2">
                    لا توجد كلمات مضافة بعد. انقر على أي كلمة مسطّرة واختر «إضافة إلى القاموس».
                  </div>
                ) : (
                  userDictWords.map((w) => (
                    <div
                      key={w}
                      className="flex items-center justify-between px-2 py-1 rounded-md bg-slate-50 border border-slate-200/70"
                    >
                      <span className="text-[11px] font-medium text-slate-800 truncate">{w}</span>
                      <button
                        type="button"
                        onClick={() => {
                          removeWordFromDictionary(w);
                          setUserDictWords(getUserDictionaryWords());
                        }}
                        className="p-0.5 text-slate-400 hover:text-rose-600 cursor-pointer"
                        title="إزالة من القاموس"
                      >
                        <Trash2 className="w-3 h-3" />
                      </button>
                    </div>
                  ))
                )}
              </div>
            </div>
          )}
        </div>

        <div className="w-px h-3.5 bg-sky-300/55" />

        <div className="relative inline-flex items-center h-full">
          <button
            type="button"
            onClick={(e) => toggleDropdown('quickTable', e)}
            className={`flex items-center gap-1 px-2 h-full rounded-md border text-[11px] font-semibold transition cursor-pointer ${
              activeDropdown === 'quickTable'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/70 text-slate-800'
            }`}
            title="إدراج جدول ذكي"
          >
            <TableIcon className="w-3.5 h-3.5 text-emerald-600" />
            <span>جدول</span>
            <ChevronDown className="w-2.5 h-2.5 text-slate-500" />
          </button>

          {activeDropdown === 'quickTable' && (
            <div
              style={{ ...(dropdownCoords.top !== undefined ? { top: dropdownCoords.top } : { bottom: dropdownCoords.bottom, maxHeight: dropdownCoords.maxHeight, overflowY: 'auto' }), right: dropdownCoords.right }}
              className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-3 z-[9999] w-56 space-y-2.5 text-xs home-ribbon-popover animate-in fade-in ring-1 ring-sky-950/5"
            >
              <div className="font-bold text-slate-800 text-[11px] pb-1 border-b flex items-center justify-between">
                <span>إدراج جدول ذكي سداسي:</span>
                <span className="text-[10px] bg-emerald-50 text-emerald-700 font-bold px-1.5 py-0.5 rounded">{quickTableRows} × {quickTableCols}</span>
              </div>
              <div className="space-y-1">
                <div className="flex items-center justify-between text-[11px] font-bold text-slate-600">
                  <span>الصفوف:</span>
                  <input
                    type="number"
                    min={1}
                    max={10}
                    value={quickTableRows}
                    onChange={(e) => setQuickTableRows(parseInt(e.target.value) || 1)}
                    className="w-16 border rounded px-1.5 py-0.5 text-center"
                  />
                </div>
                <div className="flex items-center justify-between text-[11px] font-bold text-slate-600">
                  <span>الأعمدة:</span>
                  <input
                    type="number"
                    min={1}
                    max={10}
                    value={quickTableCols}
                    onChange={(e) => setQuickTableCols(parseInt(e.target.value) || 1)}
                    className="w-16 border rounded px-1.5 py-0.5 text-center"
                  />
                </div>
              </div>
              <button
                type="button"
                onClick={() => {
                  if (onInsertTable) {
                    onInsertTable(quickTableRows, quickTableCols);
                  }
                  setActiveDropdown(null);
                }}
                className="w-full bg-blue-600 hover:bg-blue-700 text-white py-1 rounded text-xs font-bold transition cursor-pointer"
              >
                إدراج ({quickTableRows} × {quickTableCols})
              </button>
            </div>
          )}
        </div>

        {onInsertPageBreak && (
          <button
            type="button"
            onClick={onInsertPageBreak}
            className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/70 rounded-md text-[11px] font-semibold text-slate-800 transition cursor-pointer"
            title="إدراج فاصل صفحات (Ctrl+Enter)"
          >
            <FilePlus className="w-3.5 h-3.5 text-sky-700" />
            <span className="hidden lg:inline">فاصل صفحات</span>
          </button>
        )}

        {onOpenWordAi && (
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={onOpenWordAi}
            className="flex items-center gap-1 px-2.5 h-full bg-gradient-to-r from-indigo-600 to-blue-600 hover:from-indigo-700 hover:to-blue-700 border border-indigo-700 rounded-md text-[11px] font-extrabold text-white shadow-2xs transition active:scale-95 cursor-pointer shrink-0 whitespace-nowrap"
            title="فتح مساعد الذكاء الاصطناعي للصياغة والتنسيق وتنظيف النصوص"
          >
            <Sparkles className="w-3.5 h-3.5 text-amber-300" />
            <span>الذكاء الاصطناعي</span>
          </button>
        )}
      </div>
      {extraRow2}
      </div>

    </div>
  );
};

export const WordHomeTab = React.memo(WordHomeTabComponent, (prev, next) => {
  if (
    prev.canUndo !== next.canUndo ||
    prev.canRedo !== next.canRedo ||
    prev.undoCount !== next.undoCount ||
    prev.redoCount !== next.redoCount ||
    prev.formatPainterActive !== next.formatPainterActive ||
    prev.customStyles !== next.customStyles ||
    prev.extraRow2 !== next.extraRow2
  ) {
    return false;
  }
  const p = prev.docState;
  const n = next.docState;
  if (p === n) return true;
  return (
    p.fontFamily === n.fontFamily &&
    p.fontSize === n.fontSize &&
    p.fontWeight === n.fontWeight &&
    p.isBold === n.isBold &&
    p.isItalic === n.isItalic &&
    p.isUnderline === n.isUnderline &&
    p.textColor === n.textColor &&
    p.paragraphBgColor === n.paragraphBgColor &&
    p.direction === n.direction &&
    p.firstLineIndent === n.firstLineIndent &&
    p.lineSpacing === n.lineSpacing &&
    p.wordSpacing === n.wordSpacing &&
    p.wordSpacingUnit === n.wordSpacingUnit &&
    p.letterSpacing === n.letterSpacing &&
    p.letterSpacingUnit === n.letterSpacingUnit &&
    p.spellCheckEnabled === n.spellCheckEnabled &&
    p.textAlign === n.textAlign &&
    p.showPageBreaks === n.showPageBreaks &&
    p.orientation === n.orientation
  );
});

function parseInlineCss(styleStr: string): React.CSSProperties {
  const styleObj: any = {};
  styleStr.split(';').forEach((rule) => {
    const [key, val] = rule.split(':');
    if (key && val) {
      const camelKey = key.trim().replace(/-([a-z])/g, (_, letter) => letter.toUpperCase());
      styleObj[camelKey] = val.trim();
    }
  });
  return styleObj;
}
