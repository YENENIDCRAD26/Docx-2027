import React, { useState, useRef, useEffect, useLayoutEffect, useCallback, useMemo } from 'react';
import { createPortal } from 'react-dom';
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
  Trash2,
  SlidersHorizontal,
  RotateCcw,
  ArrowUpDown,
  Hash,
  AlertTriangle,
  FileCheck2,
  Plus,
  Settings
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
  formatNumberingCounter,
  ARABIC_LEGAL_ORDINALS,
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
import {
  CUSTOM_FONTS_UPDATED_EVENT,
  type CustomFontRecord,
  getInstalledCustomFonts,
} from '../../utils/customFontsManager';
import { CustomFontsModal } from './CustomFontsModal';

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
  formatPainterMode?: 'off' | 'once' | 'locked';
  onToggleFormatPainter: (e: React.MouseEvent) => void;
  onApplyFormatPainter: () => void;
  extraRow2?: React.ReactNode;
  onOpenWordAi?: () => void;
  onRemoveManualPageBreaks?: () => void;
  onToggleFormattingMarks?: () => void;
}

const STANDARD_TEXT_COLORS: Array<{ hex: string; name: string }> = [
  // الصف 1: الألوان المحايدة والأساسية
  { hex: '#000000', name: 'أسود ناصع' },
  { hex: '#1e293b', name: 'فحمي داكن' },
  { hex: '#334155', name: 'أردوازي داكن' },
  { hex: '#475569', name: 'رمادي داكن' },
  { hex: '#64748b', name: 'رمادي متوسط' },
  { hex: '#94a3b8', name: 'رمادي فضي' },
  { hex: '#ffffff', name: 'أبيض ناصع' },
  // الصف 2: الأزرق والسماوي والبترولي
  { hex: '#0f172a', name: 'كحلي ليلي' },
  { hex: '#1e3a8a', name: 'أزرق ملكي داكن' },
  { hex: '#1d4ed8', name: 'أزرق رسمي' },
  { hex: '#2563eb', name: 'أزرق قياسي' },
  { hex: '#0284c7', name: 'أزرق سماوي' },
  { hex: '#0891b2', name: 'تركوازي داكن' },
  { hex: '#0d9488', name: 'بترولي' },
  // الصف 3: الأخضر والزيتوني والذهبي
  { hex: '#064e3b', name: 'أخضر غابات' },
  { hex: '#059669', name: 'زمردي' },
  { hex: '#16a34a', name: 'أخضر قياسي' },
  { hex: '#65a30d', name: 'أخضر زيتوني' },
  { hex: '#ca8a04', name: 'ذهبي داكن' },
  { hex: '#d97706', name: 'عنبري' },
  { hex: '#f59e0b', name: 'كهرماني' },
  // الصف 4: البني والبرتقالي والأحمر
  { hex: '#7c2d12', name: 'بني داكن' },
  { hex: '#9a3412', name: 'بني محروق' },
  { hex: '#ea580c', name: 'برتقالي ساطع' },
  { hex: '#991b1b', name: 'عنابي قاتم' },
  { hex: '#dc2626', name: 'أحمر قياسي' },
  { hex: '#e11d48', name: 'قرمزي' },
  { hex: '#be185d', name: 'توتي داكن' },
  // الصف 5: البنفسجي والأرجواني والوردي
  { hex: '#4c1d95', name: 'بنفسجي ملكي' },
  { hex: '#6d28d9', name: 'بنفسجي داكن' },
  { hex: '#7c3aed', name: 'بنفسجي قياسي' },
  { hex: '#9333ea', name: 'أرجواني' },
  { hex: '#c026d3', name: 'فوشيا' },
  { hex: '#db2777', name: 'وردي داكن' },
  { hex: '#3b82f6', name: 'أزرق ساطع' },
];

const HIGHLIGHT_COLORS: Array<{ name: string; hex: string }> = [
  { name: 'أصفر فاقع', hex: '#ffff00' },
  { name: 'أصفر ناعم', hex: '#fef08a' },
  { name: 'ذهبي فاتح', hex: '#fde047' },
  { name: 'برتقالي ناعم', hex: '#fed7aa' },
  { name: 'وردي ناعم', hex: '#fbcfe8' },
  { name: 'أخضر فاقع', hex: '#00ff00' },
  { name: 'نعناعي فاتح', hex: '#bbf7d0' },
  { name: 'زمردي ناعم', hex: '#a7f3d0' },
  { name: 'بترولي ناعم', hex: '#99f6e4' },
  { name: 'سماوي فاقع', hex: '#00ffff' },
  { name: 'أزرق سماوي', hex: '#bfdbfe' },
  { name: 'أزرق ساطع', hex: '#60a5fa' },
  { name: 'بنفسجي ناعم', hex: '#ddd6fe' },
  { name: 'أرجواني فاتح', hex: '#f5d0fe' },
  { name: 'رمادي فاتح', hex: '#e2e8f0' },
];

function normalizeCssColorToHex(raw?: string | null): string {
  if (!raw) return '';
  const trimmed = raw.trim().toLowerCase();
  if (!trimmed || trimmed === 'transparent' || trimmed === 'inherit' || trimmed === 'initial' || trimmed === 'none') {
    return trimmed === 'transparent' ? 'transparent' : '';
  }
  if (trimmed.startsWith('#')) {
    if (trimmed.length === 4) {
      return `#${trimmed[1]}${trimmed[1]}${trimmed[2]}${trimmed[2]}${trimmed[3]}${trimmed[3]}`;
    }
    if (trimmed.length === 7 || trimmed.length === 9) {
      return trimmed.slice(0, 7);
    }
    return trimmed;
  }
  const rgbaMatch = trimmed.match(/^rgba?\(\s*(\d{1,3})\s*[,\s]\s*(\d{1,3})\s*[,\s]\s*(\d{1,3})(?:\s*[,/]\s*([\d.]+))?\s*\)$/);
  if (rgbaMatch) {
    const alpha = rgbaMatch[4] !== undefined ? parseFloat(rgbaMatch[4]) : 1;
    if (alpha === 0) return 'transparent';
    const r = Math.max(0, Math.min(255, parseInt(rgbaMatch[1], 10)));
    const g = Math.max(0, Math.min(255, parseInt(rgbaMatch[2], 10)));
    const b = Math.max(0, Math.min(255, parseInt(rgbaMatch[3], 10)));
    return `#${[r, g, b].map((n) => n.toString(16).padStart(2, '0')).join('')}`;
  }
  return '';
}

function isLightSwatchHex(hex: string): boolean {
  const norm = normalizeCssColorToHex(hex);
  if (!norm || !norm.startsWith('#') || norm.length < 7) return false;
  const r = parseInt(norm.slice(1, 3), 16);
  const g = parseInt(norm.slice(3, 5), 16);
  const b = parseInt(norm.slice(5, 7), 16);
  const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
  return luminance > 0.68;
}

const ALL_FONT_SIZES: number[] = Array.from({ length: 72 - 8 + 1 }, (_, i) => 8 + i);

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
  customStyles = [],
  onApplyCustomStyle,
  formatPainterActive,
  formatPainterMode = 'off',
  onToggleFormatPainter,
  onApplyFormatPainter,
  extraRow2,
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
    | 'spacing'
    | 'firstLineIndent'
    | 'textEffects'
    | 'paragraphShading'
    | 'paragraphBorders'
    | 'stylesGallery'
    | 'pasteMenu'
    | 'underlineStyles'
    | 'bulletStyles'
    | 'numberingStyles'
    | 'extraSpaces'
    | 'spellCheckDict'
    | 'numeralUnify'
    | 'orphanCheck';

  const [activeDropdown, setActiveDropdown] = useState<ActiveDropdownType>(null);
  const isPortalDropdown = useCallback(
    (id: ActiveDropdownType): boolean =>
      id === 'textColor' ||
      id === 'highlight' ||
      id === 'fontSize' ||
      id === 'fontWeight' ||
      id === 'textEffects' ||
      id === 'spacing' ||
      id === 'bulletStyles' ||
      id === 'numberingStyles' ||
      id === 'paragraphShading' ||
      id === 'paragraphBorders' ||
      id === 'stylesGallery' ||
      id === 'numeralUnify' ||
      id === 'orphanCheck',
    []
  );
  const [dropdownCoords, setDropdownCoords] = useState<{ top?: number; bottom?: number; right: number; maxHeight?: number }>({ top: 0, right: 0 });
  const [spaceCleanupStatus, setSpaceCleanupStatus] = useState<string | null>(null);
  const [spaceCleanupScopeHint, setSpaceCleanupScopeHint] = useState<'selection' | 'document'>('document');
  const [userDictWords, setUserDictWords] = useState<string[]>(() => getUserDictionaryWords());
  const [newDictWord, setNewDictWord] = useState<string>('');
  const [arabicToolScope, setArabicToolScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('paragraph');
  const [arabicToolToast, setArabicToolToast] = useState<string | null>(null);
  const [orphanFindings, setOrphanFindings] = useState<Array<{
    id: string;
    pageNumber: number;
    text: string;
    el: HTMLElement;
    reason: string;
  }>>([]);
  const [orphanCheckedOnce, setOrphanCheckedOnce] = useState(false);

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
  const [numberingStartNumber, setNumberingStartNumber] = useState<number>(1);
  const [numberingStartInput, setNumberingStartInput] = useState<string>('1');
  const numberingStartAtomicPreparedRef = useRef<boolean>(false);
  const [activeBulletChar, setActiveBulletChar] = useState<string>('•');
  const [recentBullets, setRecentBullets] = useState<string[]>(() => {
    try {
      const saved = JSON.parse(localStorage.getItem('word_recent_bullets_v1') || '[]');
      if (Array.isArray(saved) && saved.length > 0) {
        return saved.filter((s) => typeof s === 'string' && s.trim().length > 0).slice(0, 7);
      }
    } catch {}
    return ['▪️', '🔹️', '✔️', '✅️', '■', '●', '•'];
  });
  const weightSliderDraggingRef = useRef<boolean>(false);
  const weightAtomicPreparedRef = useRef<boolean>(false);
  const weightPendingCommitRef = useRef<{
    scope: 'selected' | 'paragraph' | 'wholeDoc';
    weight: string;
  } | null>(null);

  // Text color scopes & recent colors
  const [textColorScope, setTextColorScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('selected');
  const [paragraphShadingScope, setParagraphShadingScope] = useState<'paragraph' | 'selected' | 'wholeDoc'>('paragraph');
  const [activeParagraphShading, setActiveParagraphShading] = useState<string>(
    docState.paragraphBgColor && docState.paragraphBgColor !== 'transparent'
      ? docState.paragraphBgColor
      : 'transparent'
  );
  const shadingCustomColorRef = useRef<HTMLInputElement | null>(null);
  const shadingAtomicPreparedRef = useRef<boolean>(false);
  const [borderScope, setBorderScope] = useState<'inline' | 'paragraph' | 'wholeDoc'>('paragraph');
  const [borderColor, setBorderColor] = useState<string>('#1e3a8a');
  const [borderWidth, setBorderWidth] = useState<number>(1.5);
  const [borderRadius, setBorderRadius] = useState<number>(4);
  const [inlineBorderPadX, setInlineBorderPadX] = useState<number>(4);
  const [inlineBorderPadY, setInlineBorderPadY] = useState<number>(1);
  const [activeBorderType, setActiveBorderType] = useState<string>('none');
  const borderCustomColorRef = useRef<HTMLInputElement | null>(null);
  const borderAtomicPreparedRef = useRef<boolean>(false);
  const [activeCaretTextColor, setActiveCaretTextColor] = useState<string>(docState.textColor || '#000000');
  const [activeCaretHighlightColor, setActiveCaretHighlightColor] = useState<string>(docState.highlightColor || 'transparent');
  const [lastPickedHighlightColor, setLastPickedHighlightColor] = useState<string>(
    docState.highlightColor && docState.highlightColor !== 'transparent' ? docState.highlightColor : '#fef08a'
  );
  const customColorInputRef = useRef<HTMLInputElement | null>(null);
  const colorInputAtomicPreparedRef = useRef<boolean>(false);
  const activeTriggerElRef = useRef<HTMLElement | null>(null);
  const portalPopoverRef = useRef<HTMLDivElement | null>(null);
  const [portalCoords, setPortalCoords] = useState<{
    top?: number;
    bottom?: number;
    left: number;
    maxHeight: number;
    placement: 'top' | 'bottom';
  }>({ bottom: 132, left: 8, maxHeight: 360, placement: 'top' });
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

  // Helper: compute weight styles with real font-variation-settings, graduated -webkit-text-stroke (0px..0.55px), and paint-order: stroke fill so even static fonts like Amiri show crisp step differences
  const getWeightStyles = (weight: string) => {
    const norm = normalizeWeightValue(weight);
    const num = parseInt(norm, 10) || 400;
    const variation = `'wght' ${num}`;
    const strokePx =
      num <= 400
        ? 0
        : Math.min(0.55, Math.round(((num - 400) / 500) * 0.55 * 100) / 100);
    const stroke = strokePx > 0 ? `${strokePx}px currentColor` : '';
    const paintOrder = strokePx > 0 ? 'stroke fill' : '';
    return {
      fontWeight: norm,
      fontVariationSettings: variation,
      webkitTextStroke: stroke,
      strokePx,
      paintOrder,
    };
  };

  const applyWeightToElement = (el: HTMLElement, weight: string) => {
    const ws = getWeightStyles(weight);
    el.style.setProperty('font-weight', ws.fontWeight, 'important');
    el.style.setProperty('font-variation-settings', ws.fontVariationSettings, 'important');
    if (ws.webkitTextStroke) {
      el.style.setProperty('-webkit-text-stroke', ws.webkitTextStroke, 'important');
      el.style.setProperty('paint-order', 'stroke fill', 'important');
    } else {
      el.style.removeProperty('-webkit-text-stroke');
      el.style.removeProperty('paint-order');
    }
    el.setAttribute('data-font-weight', ws.fontWeight);
  };

  const clearNestedWeightOverrides = (el: HTMLElement) => {
    if (el.tagName === 'STRONG' || el.tagName === 'B') {
      el.style.setProperty('font-weight', 'inherit', 'important');
      el.style.setProperty('font-variation-settings', 'inherit', 'important');
      el.style.removeProperty('-webkit-text-stroke');
      el.style.removeProperty('paint-order');
      el.removeAttribute('data-font-weight');
      return;
    }
    if (
      el.style &&
      (el.style.fontWeight ||
        el.style.fontVariationSettings ||
        el.style.getPropertyValue('-webkit-text-stroke') ||
        el.style.getPropertyValue('paint-order') ||
        el.getAttribute('data-font-weight'))
    ) {
      el.style.removeProperty('font-weight');
      el.style.removeProperty('font-variation-settings');
      el.style.removeProperty('-webkit-text-stroke');
      el.style.removeProperty('paint-order');
      el.removeAttribute('data-font-weight');
    }
  };

  const [fontScope, setFontScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('paragraph');
  const [fontWeightScope, setFontWeightScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('paragraph');
  const [spacingScope, setSpacingScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('paragraph');
  const [letterSpacingScope, setLetterSpacingScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('paragraph');
  const [wordSpacingScope, setWordSpacingScope] = useState<'selected' | 'paragraph' | 'wholeDoc'>('paragraph');
  const [showAdvancedSpacingSheet, setShowAdvancedSpacingSheet] = useState<boolean>(false);
  const isPopoverOpenRef = useRef<boolean>(false);
  useEffect(() => {
    isPopoverOpenRef.current = Boolean(activeDropdown || showAdvancedSpacingSheet);
  }, [activeDropdown, showAdvancedSpacingSheet]);
  const spacingSliderAtomicPreparedRef = useRef<boolean>(false);
  const spacingSliderPendingCommitRef = useRef<{
    docPatch?: Partial<WordDocumentState>;
    hasDomChange: boolean;
  } | null>(null);
  const spacingDragRafRef = useRef<number | null>(null);
  const pendingSpacingFrameRef = useRef<(() => void) | null>(null);
  const cachedSpacingTargetBlocksRef = useRef<HTMLElement[] | null>(null);
  const spacingDragStrippedKeyRef = useRef<string | null>(null);
  const spacingBidiGuardKeyRef = useRef<string | null>(null);
  const lastSpacingMutationMetaRef = useRef<{
    kind: 'letterSpacing' | 'wordSpacing' | 'lineSpacing' | 'paragraphAfter' | 'paragraphBefore';
    scope: 'selected' | 'paragraph' | 'wholeDoc';
    value: number;
    unit: 'px' | 'em' | 'pt';
    cssVal: string;
  } | null>(null);

  useEffect(() => {
    if (activeDropdown !== 'spacing' && !showAdvancedSpacingSheet) {
      cachedSpacingTargetBlocksRef.current = null;
      spacingDragStrippedKeyRef.current = null;
      spacingBidiGuardKeyRef.current = null;
    }
  }, [activeDropdown, showAdvancedSpacingSheet]);

  useEffect(() => {
    return () => {
      if (spacingDragRafRef.current !== null) {
        cancelAnimationFrame(spacingDragRafRef.current);
        spacingDragRafRef.current = null;
      }
      pendingSpacingFrameRef.current = null;
      cachedSpacingTargetBlocksRef.current = null;
      document.getElementById('word-spacing-drag-preview-style')?.remove();
    };
  }, []);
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
  const [activeCaretLineSpacing, setActiveCaretLineSpacing] = useState<number>(
    Number.isFinite(Number(docState.lineSpacing)) && Number(docState.lineSpacing) > 0 ? Number(docState.lineSpacing) : 1.15
  );
  const [activeCaretParagraphSpacingBefore, setActiveCaretParagraphSpacingBefore] = useState<number>(
    Number.isFinite(Number(docState.paragraphSpacingBefore)) ? Number(docState.paragraphSpacingBefore) : 0
  );
  const [activeCaretParagraphSpacingAfter, setActiveCaretParagraphSpacingAfter] = useState<number>(
    Number.isFinite(Number(docState.paragraphSpacingAfter)) ? Number(docState.paragraphSpacingAfter) : 6
  );
  const [lineFitMode, setLineFitMode] = useState<LineFitMode>('fit_stretch_shrink');
  const [lineFitStep, setLineFitStep] = useState<number>(0);
  const [lineFitUseKashida, setLineFitUseKashida] = useState<boolean>(true);
  const [lineFitKashidaChoice, setLineFitKashidaChoice] = useState<KashidaLevel>('auto');
  const [lineFitFeedback, setLineFitFeedback] = useState<string | null>(null);

  const [customFonts, setCustomFonts] = useState<CustomFontRecord[]>(() => getInstalledCustomFonts());
  const [customFontsModalState, setCustomFontsModalState] = useState<{ open: boolean; mode: 'add' | 'manage' }>({
    open: false,
    mode: 'manage',
  });

  useEffect(() => {
    const handleSyncRecent = () => {
      setRecentFonts(loadRecentFonts());
    };
    const handleSyncCustomFonts = () => {
      setCustomFonts(getInstalledCustomFonts());
    };
    const handleSyncDictionary = () => {
      setUserDictWords(getUserDictionaryWords());
    };
    window.addEventListener(RECENT_FONTS_UPDATED_EVENT, handleSyncRecent);
    window.addEventListener(CUSTOM_FONTS_UPDATED_EVENT, handleSyncCustomFonts);
    window.addEventListener('custom-arabic-dictionary-updated', handleSyncDictionary);
    window.addEventListener('storage', handleSyncRecent);
    window.addEventListener('storage', handleSyncCustomFonts);
    window.addEventListener('storage', handleSyncDictionary);
    return () => {
      window.removeEventListener(RECENT_FONTS_UPDATED_EVENT, handleSyncRecent);
      window.removeEventListener(CUSTOM_FONTS_UPDATED_EVENT, handleSyncCustomFonts);
      window.removeEventListener('custom-arabic-dictionary-updated', handleSyncDictionary);
      window.removeEventListener('storage', handleSyncRecent);
      window.removeEventListener('storage', handleSyncCustomFonts);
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
    if (weightSliderDraggingRef.current) return;
    const resolvedDocWeight = normalizeWeightValue(
      docState.fontWeight || (docState.isBold ? '700' : '400')
    );
    setActiveCaretFontWeight(resolvedDocWeight);
  }, [docState.fontWeight, docState.isBold]);

  useEffect(() => {
    if (docState.textColor) {
      setActiveCaretTextColor(normalizeCssColorToHex(docState.textColor) || docState.textColor);
    }
  }, [docState.textColor]);

  useEffect(() => {
    if (docState.highlightColor) {
      const norm = normalizeCssColorToHex(docState.highlightColor) || docState.highlightColor;
      setActiveCaretHighlightColor(norm);
      if (norm !== 'transparent') {
        setLastPickedHighlightColor(norm);
      }
    }
  }, [docState.highlightColor]);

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

  useEffect(() => {
    if (Number.isFinite(Number(docState.lineSpacing)) && Number(docState.lineSpacing) > 0) {
      setActiveCaretLineSpacing(Number(docState.lineSpacing));
    }
  }, [docState.lineSpacing]);

  useEffect(() => {
    if (Number.isFinite(Number(docState.paragraphSpacingBefore))) {
      setActiveCaretParagraphSpacingBefore(Number(docState.paragraphSpacingBefore));
    }
  }, [docState.paragraphSpacingBefore]);

  useEffect(() => {
    if (Number.isFinite(Number(docState.paragraphSpacingAfter))) {
      setActiveCaretParagraphSpacingAfter(Number(docState.paragraphSpacingAfter));
    }
  }, [docState.paragraphSpacingAfter]);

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

    const matchingCustom = customFonts.filter((cf) => {
      if (!q) return true;
      return (
        cf.displayName.toLowerCase().includes(q) ||
        cf.family.toLowerCase().includes(q) ||
        cf.format.toLowerCase().includes(q) ||
        'مخصص مثبت custom'.includes(q)
      );
    });

    const customSection =
      matchingCustom.length > 0
        ? [
            {
              category: '✨ الخطوط المخصصة المثبتة (.ttf / .otf / .woff2)',
              isHandwritingSection: false,
              isRecentSection: false as const,
              fonts: matchingCustom.map((cf) => ({
                name: `${cf.displayName} (${cf.format.toUpperCase()})`,
                shortName: cf.displayName,
                value: cf.cssStack,
                sample: 'أبجد هوز — 123,456',
                weight: cf.weights.includes('400') ? '400' : cf.weights[0],
                tag: 'مخصص',
                isHandwriting: false,
              })),
            },
          ]
        : [];

    if (matchingRecent.length === 0) {
      return [...customSection, ...remainingGroups];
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

    return [...customSection, recentSection, ...remainingGroups];
  }, [customFonts, fontSearchQuery, recentFonts]);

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

      // Never wipe a preserved non-collapsed selection when a toolbar popover/sheet is open
      const hasPreservedSelection = Boolean(
        savedSelectionRef.current &&
          !savedSelectionRef.current.collapsed &&
          savedSelectionRef.current.commonAncestorContainer.isConnected
      );
      if (!range.collapsed || !(isPopoverOpenRef.current && hasPreservedSelection)) {
        savedSelectionRef.current = range.cloneRange();
      }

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
      if (ulEl) {
        const customBullet =
          ulEl.getAttribute('data-bullet-char') ||
          (ulEl.style.listStyleType === 'square'
            ? '■'
            : ulEl.style.listStyleType === 'circle'
            ? '○'
            : '•');
        setActiveBulletChar((prev) => (prev === customBullet ? prev : customBullet));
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
        if (resolvedWeight && !weightSliderDraggingRef.current) {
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
          const rawBlockBg = (block.style?.backgroundColor || '').trim().toLowerCase();
          const normalizedBlockBg =
            !rawBlockBg || rawBlockBg === 'transparent' || rawBlockBg === 'rgba(0, 0, 0, 0)' || rawBlockBg === 'rgba(0,0,0,0)'
              ? 'transparent'
              : (normalizeCssColorToHex(rawBlockBg) || rawBlockBg);
          setActiveParagraphShading((prev) => (prev === normalizedBlockBg ? prev : normalizedBlockBg));
          const inlineBorderEl = caretEl.closest('span[data-inline-border="true"]') as HTMLElement | null;
          if (inlineBorderEl) {
            const bt = inlineBorderEl.getAttribute('data-border-type') || 'box';
            setActiveBorderType((prev) => (prev === bt ? prev : bt));
          } else {
            const bt =
              block.getAttribute('data-border-type') ||
              (block.style?.border && block.style.border !== 'none'
                ? 'box'
                : block.style?.borderRight && block.style.borderRight !== 'none'
                ? 'right'
                : block.style?.borderBottom?.includes('double')
                ? 'double_bottom'
                : block.style?.borderBottom && block.style.borderBottom !== 'none'
                ? 'bottom'
                : block.style?.borderTop && block.style.borderTop !== 'none'
                ? 'top'
                : block.style?.borderLeft && block.style.borderLeft !== 'none'
                ? 'left'
                : 'none');
            setActiveBorderType((prev) => (prev === bt ? prev : bt));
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
        if (!spacingSliderAtomicPreparedRef.current) {
          const customSpacingEl = caretEl.closest('span[data-custom-spacing="true"]') as HTMLElement | null;
          const inlineLetterSp = parseCssSpacing(
            customSpacingEl?.style?.letterSpacing || caretEl.style?.letterSpacing || block?.style?.letterSpacing
          );
          if (inlineLetterSp) {
            setActiveCaretLetterSpacing({
              value: inlineLetterSp.value,
              unit: inlineLetterSp.unit === 'em' ? 'em' : 'px',
            });
          }
          const inlineWordSp = parseCssSpacing(
            customSpacingEl?.style?.wordSpacing || caretEl.style?.wordSpacing || block?.style?.wordSpacing
          );
          if (inlineWordSp) {
            setActiveCaretWordSpacing(inlineWordSp);
          }
          const inlineLineHeight = block?.style?.lineHeight;
          if (inlineLineHeight && inlineLineHeight !== 'normal') {
            const lhNum = parseFloat(inlineLineHeight);
            if (Number.isFinite(lhNum) && lhNum >= 0.8 && lhNum <= 4) {
              setActiveCaretLineSpacing(Math.round(lhNum * 100) / 100);
            }
          }
          const inlineMb = parseCssSpacing(block?.style?.marginBottom);
          if (inlineMb) {
            const mbPt = inlineMb.unit === 'px' ? Math.round(inlineMb.value * 0.75 * 10) / 10 : inlineMb.value;
            if (Number.isFinite(mbPt) && mbPt >= 0 && mbPt <= 60) {
              setActiveCaretParagraphSpacingAfter(Math.round(mbPt * 10) / 10);
            }
          }
          const inlineMt = parseCssSpacing(block?.style?.marginTop);
          if (inlineMt) {
            const mtPt = inlineMt.unit === 'px' ? Math.round(inlineMt.value * 0.75 * 10) / 10 : inlineMt.value;
            if (Number.isFinite(mtPt) && mtPt >= 0 && mtPt <= 60) {
              setActiveCaretParagraphSpacingBefore(Math.round(mtPt * 10) / 10);
            }
          }
        }
        const fitState = getActiveBlockLineFitState();
        setLineFitMode((prev) => (prev === fitState.mode ? prev : fitState.mode));
        setLineFitStep((prev) => (prev === fitState.stepLevel ? prev : fitState.stepLevel));

        // Sync active text color & highlight color at caret / selection
        const resolvedColorHex = normalizeCssColorToHex(caretEl.style?.color || caretStyle?.color);
        if (resolvedColorHex && resolvedColorHex !== 'transparent') {
          setActiveCaretTextColor((prev) => (prev === resolvedColorHex ? prev : resolvedColorHex));
        }
        const markEl = caretEl.closest('mark') as HTMLElement | null;
        const rawHighlightBg = markEl?.style?.backgroundColor || caretEl.style?.backgroundColor || caretStyle?.backgroundColor || '';
        const resolvedHighlightHex = normalizeCssColorToHex(rawHighlightBg);
        const nextHighlight = !resolvedHighlightHex || resolvedHighlightHex === 'transparent' ? 'transparent' : resolvedHighlightHex;
        setActiveCaretHighlightColor((prev) => (prev === nextHighlight ? prev : nextHighlight));
      }
    };

    const scheduleDeferredInspect = () => {
      // Save non-collapsed selections immediately so fast toolbar taps always catch highlighted text
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
        const liveRange = sel.getRangeAt(0);
        if (isInsideEditor(liveRange.commonAncestorContainer)) {
          savedSelectionRef.current = liveRange.cloneRange();
        }
      }
      if (selectionTimerRef.current) clearTimeout(selectionTimerRef.current);
      selectionTimerRef.current = setTimeout(() => {
        selectionTimerRef.current = null;
        if (selectionRafRef.current !== null) cancelAnimationFrame(selectionRafRef.current);
        selectionRafRef.current = requestAnimationFrame(() => {
          selectionRafRef.current = null;
          inspectSelectionNow();
        });
      }, 140);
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

  // Smart 4-edge viewport collision computation for Portal popovers (textColor / highlight)
  const computePortalPopoverCoords = useCallback(
    (
      triggerEl: HTMLElement,
      menuId: ActiveDropdownType,
      measuredWidth?: number,
      measuredHeight?: number
    ) => {
      const vw = window.innerWidth;
      const vh = window.innerHeight;
      const margin = 8;
      const gap = 6;
      const triggerRect = triggerEl.getBoundingClientRect();

      let estWidth = 280;
      let estHeight = 260;

      if (measuredWidth && measuredWidth > 0 && measuredHeight && measuredHeight > 0) {
        estWidth = measuredWidth;
        estHeight = measuredHeight;
      } else if (menuId === 'textColor') {
        estWidth = Math.min(308, vw - margin * 2);
        estHeight = 360;
      } else if (menuId === 'highlight') {
        estWidth = Math.min(276, vw - margin * 2);
        estHeight = 235;
      } else if (menuId === 'fontSize') {
        estWidth = Math.min(300, vw - margin * 2);
        estHeight = 380;
      } else if (menuId === 'fontWeight') {
        estWidth = Math.min(324, vw - margin * 2);
        estHeight = 410;
      } else if (menuId === 'textEffects') {
        estWidth = Math.min(280, vw - margin * 2);
        estHeight = 280;
      } else if (menuId === 'spacing') {
        estWidth = Math.min(324, vw - margin * 2);
        estHeight = 450;
      } else if (menuId === 'bulletStyles') {
        estWidth = Math.min(316, vw - margin * 2);
        estHeight = 360;
      } else if (menuId === 'numberingStyles') {
        estWidth = Math.min(316, vw - margin * 2);
        estHeight = 485;
      } else if (menuId === 'paragraphShading') {
        estWidth = Math.min(296, vw - margin * 2);
        estHeight = 330;
      } else if (menuId === 'paragraphBorders') {
        estWidth = Math.min(316, vw - margin * 2);
        estHeight = 430;
      } else if (menuId === 'stylesGallery') {
        estWidth = Math.min(264, vw - margin * 2);
        estHeight = 380;
      } else if (menuId === 'numeralUnify') {
        estWidth = Math.min(280, vw - margin * 2);
        estHeight = 220;
      } else if (menuId === 'orphanCheck') {
        estWidth = Math.min(328, vw - margin * 2);
        estHeight = 340;
      }

      const effectiveWidth = Math.min(estWidth, Math.max(180, vw - margin * 2));

      // Horizontal RTL alignment with strict left & right viewport clamping
      const minLeft = margin;
      const maxLeft = Math.max(margin, vw - effectiveWidth - margin);
      const rightAlignedLeft = triggerRect.right - effectiveWidth;
      const rawLeft =
        rightAlignedLeft >= minLeft
          ? rightAlignedLeft
          : triggerRect.left >= minLeft
          ? triggerRect.left
          : minLeft;
      const left = Math.min(maxLeft, Math.max(minLeft, Math.round(rawLeft)));

      // Vertical placement: respect bottom ribbon container (including its tab strip) & status bar
      const ribbonRoot = triggerEl.closest('[data-bottom-ribbon-root="true"]') as HTMLElement | null;
      const statusBarEl = document.querySelector('[data-bottom-status-bar="true"], .bottom-status-bar, .bottom-ribbon-container') as HTMLElement | null;
      const statusBarTop = statusBarEl ? Math.min(vh, statusBarEl.getBoundingClientRect().top) : vh;

      if (ribbonRoot) {
        const ribbonRect = ribbonRoot.getBoundingClientRect();
        const ribbonTop = ribbonRect.top;
        const spaceAboveRibbon = ribbonTop - margin - gap;
        const spaceBelowTrigger = statusBarTop - triggerRect.bottom - gap - margin;

        if (spaceAboveRibbon >= Math.min(estHeight, 170) || spaceAboveRibbon >= spaceBelowTrigger) {
          const maxHeight = Math.max(150, Math.floor(spaceAboveRibbon));
          const bottom = Math.max(margin, Math.round(vh - ribbonTop + gap));
          return { bottom, left, maxHeight, placement: 'top' as const };
        }
        const top = Math.max(margin, Math.round(triggerRect.bottom + gap));
        const maxHeight = Math.max(140, Math.floor(statusBarTop - top - margin));
        return { top, left, maxHeight, placement: 'bottom' as const };
      }

      const spaceAbove = triggerRect.top - margin - gap;
      const spaceBelow = vh - triggerRect.bottom - margin - gap;
      if (spaceBelow >= estHeight || (spaceBelow >= spaceAbove && spaceAbove < estHeight)) {
        const top = Math.max(margin, Math.round(triggerRect.bottom + gap));
        const maxHeight = Math.max(140, Math.floor(vh - top - margin));
        return { top, left, maxHeight, placement: 'bottom' as const };
      }
      const bottom = Math.max(margin, Math.round(vh - triggerRect.top + gap));
      const maxHeight = Math.max(150, Math.floor(spaceAbove));
      return { bottom, left, maxHeight, placement: 'top' as const };
    },
    []
  );

  // Measure mounted Portal popover immediately so collision bounds use exact real DOM dimensions
  useLayoutEffect(() => {
    if (!isPortalDropdown(activeDropdown)) return;
    colorInputAtomicPreparedRef.current = false;
    const triggerEl = activeTriggerElRef.current;
    const popEl = portalPopoverRef.current;
    if (!triggerEl || !popEl) return;
    const popRect = popEl.getBoundingClientRect();
    if (popRect.width > 0 || popRect.height > 0) {
      setPortalCoords(computePortalPopoverCoords(triggerEl, activeDropdown, popRect.width, popRect.height));
    }
  }, [activeDropdown, computePortalPopoverCoords, isPortalDropdown]);

  // Close dropdown on outside click, Escape, scroll (outside popover), and re-clamp on resize
  useEffect(() => {
    if (!activeDropdown) return;
    const handlePointerDown = (e: PointerEvent) => {
      const target = e.target as HTMLElement | null;
      if (target?.closest('.home-ribbon-popover, .home-ribbon-trigger')) {
        return;
      }
      setActiveDropdown(null);
      if (hoveredFont) {
        handleFontHoverEnd();
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setActiveDropdown(null);
      }
    };
    const handleScrollClose = (e: Event) => {
      if (!isPortalDropdown(activeDropdown)) return;
      const target = e.target as Node | null;
      if (target && portalPopoverRef.current && portalPopoverRef.current.contains(target)) {
        return;
      }
      setActiveDropdown(null);
    };
    const handleResizeRecompute = () => {
      if (!isPortalDropdown(activeDropdown)) return;
      const triggerEl = activeTriggerElRef.current;
      const popEl = portalPopoverRef.current;
      if (!triggerEl) return;
      const popRect = popEl?.getBoundingClientRect();
      setPortalCoords(
        computePortalPopoverCoords(
          triggerEl,
          activeDropdown,
          popRect?.width,
          popRect?.height
        )
      );
    };

    document.addEventListener('pointerdown', handlePointerDown);
    document.addEventListener('keydown', handleKeyDown);
    window.addEventListener('scroll', handleScrollClose, { capture: true, passive: true });
    window.addEventListener('resize', handleResizeRecompute);
    window.visualViewport?.addEventListener('resize', handleResizeRecompute);
    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      document.removeEventListener('keydown', handleKeyDown);
      window.removeEventListener('scroll', handleScrollClose, { capture: true });
      window.removeEventListener('resize', handleResizeRecompute);
      window.visualViewport?.removeEventListener('resize', handleResizeRecompute);
    };
  }, [activeDropdown, hoveredFont, computePortalPopoverCoords, isPortalDropdown]);

  // Open / Toggle dropdown with calculated fixed coordinates
  const toggleDropdown = (id: ActiveDropdownType, e: React.MouseEvent<HTMLElement>) => {
    e.preventDefault();
    e.stopPropagation();
    saveCurrentSelection();

    if (activeDropdown === id) {
      setActiveDropdown(null);
      return;
    }

    const triggerEl = e.currentTarget as HTMLElement;
    activeTriggerElRef.current = triggerEl;

    if (id === 'extraSpaces') {
      setSpaceCleanupScopeHint(hasActiveWordTextSelection() ? 'selection' : 'document');
    }

    // Smart scope auto-detection: all-selected -> 'wholeDoc', selected text -> 'selected', caret -> 'paragraph'
    if (
      id === 'fontFamily' ||
      id === 'fontWeight' ||
      id === 'fontSize' ||
      id === 'spacing' ||
      id === 'textColor' ||
      id === 'paragraphShading' ||
      id === 'paragraphBorders'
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
      } else if (id === 'spacing') {
        setSpacingScope(detected);
        setLetterSpacingScope(detected);
        setWordSpacingScope(detected);
        spacingSliderAtomicPreparedRef.current = false;
      } else if (id === 'textColor') {
        setTextColorScope(detected);
      } else if (id === 'paragraphShading') {
        setParagraphShadingScope(detected);
        shadingAtomicPreparedRef.current = false;
      } else if (id === 'paragraphBorders') {
        const anchorNode = sel?.anchorNode || savedSelectionRef.current?.startContainer || null;
        const anchorEl = anchorNode ? (anchorNode.nodeType === 1 ? (anchorNode as HTMLElement) : anchorNode.parentElement) : null;
        const insideInlineBorder = Boolean(anchorEl?.closest('span[data-inline-border="true"]'));
        setBorderScope(allSel ? 'wholeDoc' : (hasSel || insideInlineBorder ? 'inline' : 'paragraph'));
        borderAtomicPreparedRef.current = false;
      }
    }
    if (id === 'numeralUnify') {
      const allSel = isAllDocSelected();
      const sel = window.getSelection();
      const hasSel = (sel && sel.rangeCount > 0 && !sel.isCollapsed) || (savedSelectionRef.current && !savedSelectionRef.current.collapsed);
      setArabicToolScope(allSel ? 'wholeDoc' : (hasSel ? 'selected' : 'paragraph'));
    }
    if (id === 'numberingStyles') {
      numberingStartAtomicPreparedRef.current = false;
      const detected = detectCurrentListStartNumber();
      setNumberingStartNumber(detected.startNumber);
      setNumberingStartInput(String(detected.startNumber));
      if (detected.styleId) {
        setActiveNumberingStyle(detected.styleId);
      }
    }

    if (isPortalDropdown(id)) {
      setPortalCoords(computePortalPopoverCoords(triggerEl, id));
    }

    const rect = triggerEl.getBoundingClientRect();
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

  const BULLET_STYLE_GROUPS: Array<{ title: string; items: Array<{ char: string; label: string }> }> = [
    {
      title: 'رموز ملونة وعلامات تأكيد',
      items: [
        { char: '▪️', label: 'مربع أسود صغير' },
        { char: '▫️', label: 'مربع أبيض صغير' },
        { char: '🔹️', label: 'معين أزرق صغير' },
        { char: '🔸️', label: 'معين برتقالي صغير' },
        { char: '✔️', label: 'علامة صح سميكة' },
        { char: '☑️', label: 'مربع اختيار ملون' },
        { char: '✅️', label: 'علامة صح خضراء' },
      ],
    },
    {
      title: 'أشكال هندسية',
      items: [
        { char: '■', label: 'مربع مصمت' },
        { char: '□', label: 'مربع مفرغ' },
        { char: '◆', label: 'معين مصمت' },
        { char: '◇', label: 'معين مفرغ' },
        { char: '●', label: 'دائرة مصمتة' },
        { char: '○', label: 'دائرة مفرغة' },
        { char: '•', label: 'نقطة قياسية' },
      ],
    },
    {
      title: 'علامات ونجوم',
      items: [
        { char: '▪', label: 'مربع مصغر' },
        { char: '▫', label: 'مربع مصغر مفرغ' },
        { char: '☑', label: 'مربع صح' },
        { char: '☆', label: 'نجمة مفرغة' },
        { char: '★', label: 'نجمة مصمتة' },
        { char: '✓', label: 'علامة صح' },
        { char: '✗', label: 'علامة خطأ' },
      ],
    },
  ];

  const getFallbackListStyleType = (bulletChar: string): string => {
    if (bulletChar === '■' || bulletChar === '▪' || bulletChar === '▪️' || bulletChar === '□' || bulletChar === '▫' || bulletChar === '▫️' || bulletChar === '☑' || bulletChar === '☑️') {
      return 'square';
    }
    if (bulletChar === '○' || bulletChar === '◇') {
      return 'circle';
    }
    return 'disc';
  };

  const applyBulletMetaToUl = (ul: HTMLUListElement, bulletChar: string, editorElement: HTMLElement) => {
    ul.setAttribute('data-bullet-char', bulletChar);
    ul.style.setProperty('--bullet-char', JSON.stringify(bulletChar));
    ul.style.listStyleType = getFallbackListStyleType(bulletChar);
    normalizeEditorListsDirection(editorElement, docState.direction || 'rtl', { targetElement: ul });
  };

  const resolveActiveEditorForList = (): { editorElement: HTMLElement; selection: Selection; range: Range } | null => {
    restoreSelection();
    let selection = window.getSelection();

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
    if (!selection || selection.rangeCount === 0) return null;

    const range = selection.getRangeAt(0);
    const container = range.commonAncestorContainer;
    const editorElement =
      container.nodeType === 1
        ? ((container as HTMLElement).closest('.editor-content, [data-doc-editor="true"]') as HTMLElement | null)
        : (container.parentElement?.closest('.editor-content, [data-doc-editor="true"]') as HTMLElement | null);

    if (!editorElement) return null;

    if (document.activeElement !== editorElement) {
      editorElement.focus({ preventScroll: true });
      selection.removeAllRanges();
      selection.addRange(range);
    }

    return { editorElement, selection, range };
  };

  // دالة لإدراج أو تبديل التنقيط في السطر الحالي أو النص المحدد
  const handleToggleBullets = () => {
    const resolved = resolveActiveEditorForList();
    if (!resolved) return;
    const { editorElement } = resolved;

    try {
      const prevSel = window.getSelection();
      const prevAnchor = prevSel?.anchorNode;
      const prevEl = prevAnchor?.nodeType === 1 ? (prevAnchor as HTMLElement) : prevAnchor?.parentElement;
      const wasInUl = Boolean(prevEl?.closest('ul') && editorElement.contains(prevEl.closest('ul')!));

      document.execCommand('insertUnorderedList', false, undefined);
      const updatedSel = window.getSelection();
      const anchorNode = updatedSel?.anchorNode;
      const anchorEl = anchorNode?.nodeType === 1 ? (anchorNode as HTMLElement) : anchorNode?.parentElement;
      const ul = anchorEl?.closest('ul') as HTMLUListElement | null;
      if (ul && editorElement.contains(ul)) {
        const chosen = activeBulletChar || '•';
        applyBulletMetaToUl(ul, chosen, editorElement);
        setIsUnorderedListActive(true);
        setIsOrderedListActive(false);
      } else {
        setIsUnorderedListActive(wasInUl ? false : Boolean(document.queryCommandState('insertUnorderedList')));
      }
    } catch (err) {
      console.warn('Toggle bullets notice:', err);
    }

    saveCurrentSelection();
    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editorElement.dispatchEvent(new Event('input', { bubbles: true }));
  };

  const applyBulletStyle = (bulletChar: string) => {
    const resolved = resolveActiveEditorForList();
    if (!resolved) {
      setActiveDropdown(null);
      return;
    }
    const { editorElement } = resolved;

    try {
      const sel = window.getSelection();
      const anchorNode = sel?.anchorNode;
      const anchorEl = anchorNode?.nodeType === 1 ? (anchorNode as HTMLElement) : anchorNode?.parentElement;
      const existingUl = anchorEl?.closest('ul') as HTMLUListElement | null;

      if (bulletChar === 'none') {
        if (existingUl && editorElement.contains(existingUl)) {
          existingUl.removeAttribute('data-bullet-char');
          existingUl.style.removeProperty('--bullet-char');
          document.execCommand('insertUnorderedList', false, undefined);
        } else if (document.queryCommandState('insertUnorderedList')) {
          document.execCommand('insertUnorderedList', false, undefined);
        }
        setIsUnorderedListActive(false);
      } else {
        if (existingUl && editorElement.contains(existingUl)) {
          applyBulletMetaToUl(existingUl, bulletChar, editorElement);
        } else {
          document.execCommand('insertUnorderedList', false, undefined);
          const updatedSel = window.getSelection();
          const newAnchor = updatedSel?.anchorNode;
          const newEl = newAnchor?.nodeType === 1 ? (newAnchor as HTMLElement) : newAnchor?.parentElement;
          const ul = newEl?.closest('ul') as HTMLUListElement | null;
          if (ul && editorElement.contains(ul)) {
            applyBulletMetaToUl(ul, bulletChar, editorElement);
          }
        }
        setActiveBulletChar(bulletChar);
        setIsUnorderedListActive(true);
        setIsOrderedListActive(false);
        setRecentBullets((prev) => {
          const next = [bulletChar, ...prev.filter((b) => b !== bulletChar)].slice(0, 7);
          try {
            localStorage.setItem('word_recent_bullets_v1', JSON.stringify(next));
          } catch {}
          return next;
        });
      }
    } catch (err) {
      console.warn('Bullet style notice:', err);
    }

    saveCurrentSelection();
    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editorElement.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveDropdown(null);
  };

  // Convert Arabic-Indic digits (٠-٩) to Western integer
  const parseAnyDigitInt = (raw: string): number => {
    const normalized = raw.replace(/[٠-٩]/g, (d) => String(d.charCodeAt(0) - 0x0660));
    return parseInt(normalized, 10);
  };

  // Detect active list's start number and style when opening Numbering Library
  const detectCurrentListStartNumber = (): { startNumber: number; styleId?: string } => {
    try {
      const sel = window.getSelection();
      const anchorNode = sel?.anchorNode || savedSelectionRef.current?.startContainer || null;
      const el = anchorNode
        ? (anchorNode.nodeType === 1 ? (anchorNode as HTMLElement) : anchorNode.parentElement)
        : null;
      const ol = el?.closest('ol') as HTMLOListElement | null;
      if (ol) {
        const startAttr = parseInt(ol.getAttribute('start') || '1', 10);
        const startNumber = Number.isFinite(startAttr) && startAttr >= 1 ? startAttr : 1;
        const styleId = ol.getAttribute('data-numbering-style') || undefined;
        return { startNumber, styleId };
      }
      const block = el?.closest('p, div, li, td, th') as HTMLElement | null;
      if (block) {
        const text = (block.textContent || '').trimStart();
        const ordIdx = ARABIC_LEGAL_ORDINALS.findIndex((o) => text.startsWith(o));
        if (ordIdx >= 0) {
          return { startNumber: ordIdx + 1, styleId: 'legal-ordinal' };
        }
        const numMatch = text.match(/^(?:\(([0-9٠-٩]+)\)|([0-9٠-٩]+)[.\-،,)])\s+/);
        if (numMatch) {
          const parsed = parseAnyDigitInt(numMatch[1] || numMatch[2]);
          if (Number.isFinite(parsed) && parsed >= 1 && parsed <= 9999) {
            return { startNumber: parsed };
          }
        }
      }
    } catch {}
    return { startNumber: 1 };
  };

  // Strip duplicate literal leading numbering/letter/ordinal prefixes inside a list item or block
  const stripLeadingNumberPrefixFromElement = (el: HTMLElement) => {
    const ORDINAL_PREFIX_RE = new RegExp(
      `^\\s*(?:${ARABIC_LEGAL_ORDINALS.map((o) => o.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|')}|البند\\s+[0-9٠-٩]+:)\\s*`
    );
    const DUP_PREFIX_RE =
      /^\s*(?:\([0-9٠-٩]+\)|[0-9٠-٩]+[.\-،,)]|[IVXLCDMivxlcdm]+\.|[A-Za-z][.\-)]|(?:هـ|[أبتثجحخدذرزسشصضطظعغفقكلمنوي])[.\-،,)])\s*/;

    const cleanLeadingNode = (container: HTMLElement): boolean => {
      for (const node of Array.from(container.childNodes)) {
        if (node.nodeType === Node.TEXT_NODE) {
          const raw = node.textContent || '';
          if (!raw.trim()) continue;
          if (ORDINAL_PREFIX_RE.test(raw)) {
            node.textContent = raw.replace(ORDINAL_PREFIX_RE, '');
            return true;
          }
          if (DUP_PREFIX_RE.test(raw)) {
            node.textContent = raw.replace(DUP_PREFIX_RE, '');
            return true;
          }
          return false;
        }
        if (node.nodeType === Node.ELEMENT_NODE) {
          const child = node as HTMLElement;
          if (/^(STRONG|B|SPAN|EM|I|FONT|P|DIV)$/i.test(child.tagName)) {
            if (child.hasAttribute('data-word-image-wrapper') || child.hasAttribute('data-word-shape')) {
              return false;
            }
            const txt = child.textContent || '';
            if (!txt.trim()) continue;
            if (ORDINAL_PREFIX_RE.test(txt) && txt.trim().length <= 22) {
              const stripped = txt.replace(ORDINAL_PREFIX_RE, '');
              if (!stripped.trim()) {
                child.remove();
              } else {
                child.textContent = stripped;
              }
              return true;
            }
            if (DUP_PREFIX_RE.test(txt) && /^\s*(?:\([0-9٠-٩]+\)|[0-9٠-٩]+[.\-،,)]|[IVXLCDMivxlcdm]+\.|[A-Za-z][.\-)]|(?:هـ|[أبتثجحخدذرزسشصضطظعغفقكلمنوي])[.\-،,)])\s*$/.test(txt)) {
              child.remove();
              return true;
            }
            return cleanLeadingNode(child);
          }
          return false;
        }
      }
      return false;
    };

    // Run up to 2 passes to clear stacked duplicates like "5. 5. " or "6. (6) "
    cleanLeadingNode(el);
    cleanLeadingNode(el);
  };

  // Apply style, start number, dynamic gutter, duplicate cleanup, and RTL/LTR alignment to an <ol>
  const configureOrderedListElement = (
    ol: HTMLOListElement,
    styleId: string,
    startNum: number,
    editorRoot: HTMLElement | null
  ) => {
    const safeStart = Math.max(1, Math.min(9999, Math.floor(startNum || 1)));
    const effectiveStyle = styleId && styleId !== 'none' && styleId !== 'restart' ? styleId : 'decimal';
    const customPseudoStyles = new Set(['decimal-parentheses', 'decimal-comma', 'arabic-abjad']);

    ol.setAttribute('start', String(safeStart));
    ol.setAttribute('data-numbering-style', effectiveStyle);
    ol.style.setProperty('--list-start-offset', String(Math.max(0, safeStart - 1)));

    const directItems = Array.from(ol.children).filter(
      (c): c is HTMLLIElement => c.tagName === 'LI'
    );
    const countedCount = directItems.filter((li) => li.getAttribute('data-flow-part') !== 'cont').length;
    const maxNum = safeStart + Math.max(0, countedCount - 1);
    const gutterPx =
      effectiveStyle === 'decimal-parentheses'
        ? (maxNum >= 100 ? 48 : maxNum >= 10 ? 40 : 34)
        : effectiveStyle === 'arabic-abjad'
        ? (maxNum >= 29 ? 40 : 34)
        : (maxNum >= 100 ? 42 : maxNum >= 10 ? 34 : 28);

    ol.style.setProperty('--list-gutter-px', `${gutterPx}px`);
    const listDir = (ol.getAttribute('data-explicit-dir') || ol.getAttribute('dir') || docState.direction || 'rtl').toLowerCase() === 'ltr'
      ? 'ltr'
      : 'rtl';
    if (listDir === 'rtl') {
      ol.style.paddingRight = `${gutterPx}px`;
      ol.style.paddingLeft = '0';
    } else {
      ol.style.paddingLeft = `${gutterPx}px`;
      ol.style.paddingRight = '0';
    }

    if (customPseudoStyles.has(effectiveStyle)) {
      ol.style.listStyleType = 'none';
      ol.removeAttribute('type');
    } else {
      const cssMap: Record<string, string> = {
        decimal: 'decimal',
        'decimal-leading-zero': 'decimal-leading-zero',
        'arabic-indic': 'arabic-indic',
        'upper-roman': 'upper-roman',
        'lower-roman': 'lower-roman',
        'upper-alpha': 'upper-alpha',
        'lower-alpha': 'lower-alpha',
      };
      ol.style.listStyleType = cssMap[effectiveStyle] || 'decimal';
      if (effectiveStyle === 'upper-alpha' || effectiveStyle === 'lower-alpha' || effectiveStyle === 'upper-roman' || effectiveStyle === 'lower-roman') {
        ol.setAttribute('type', effectiveStyle === 'upper-alpha' ? 'A' : effectiveStyle === 'lower-alpha' ? 'a' : effectiveStyle === 'upper-roman' ? 'I' : 'i');
      } else {
        ol.setAttribute('type', '1');
      }
    }

    let runningNum = safeStart;
    directItems.forEach((li) => {
      if (li.getAttribute('data-flow-part') === 'cont') {
        li.removeAttribute('data-list-marker');
        return;
      }
      li.removeAttribute('value');
      stripLeadingNumberPrefixFromElement(li);
      if (customPseudoStyles.has(effectiveStyle)) {
        li.setAttribute('data-list-marker', formatNumberingCounter(runningNum, effectiveStyle));
      } else {
        li.removeAttribute('data-list-marker');
      }
      runningNum += 1;
    });

    normalizeEditorListsDirection(editorRoot || ol, docState.direction || 'rtl', { targetElement: ol });
  };

  // Number table rows starting from startNum using the active style
  const applyTableRowNumbering = (
    table: HTMLTableElement,
    startNum: number,
    styleId: string,
    selectedRows?: HTMLTableRowElement[]
  ) => {
    const allRows = Array.from(table.querySelectorAll('tr'));
    const targetRows = selectedRows && selectedRows.length > 0 ? selectedRows : allRows;
    const effectiveStyle = styleId && styleId !== 'none' && styleId !== 'restart' ? styleId : 'decimal';
    let count = Math.max(1, Math.min(9999, Math.floor(startNum || 1)));
    for (const row of targetRows) {
      const firstCell = row.querySelector('th, td') as HTMLElement | null;
      if (!firstCell) continue;
      if (firstCell.tagName === 'TH' && (!selectedRows || selectedRows.length === 0)) {
        continue;
      }
      firstCell.textContent = formatNumberingCounter(count, effectiveStyle).replace(/[.,،]$/, (m) => (effectiveStyle === 'decimal-comma' ? m : ''));
      count += 1;
    }
  };

  // Apply custom Start Numbering At to selected <ol>(s), consecutive paragraphs, or table rows
  const applyNumberingStartValue = (
    rawStart: number,
    options?: { styleId?: string; closeDropdown?: boolean; recordAtomic?: boolean; forceTable?: boolean }
  ) => {
    const startNum = Math.max(1, Math.min(9999, Math.floor(Number.isFinite(rawStart) ? rawStart : 1)));
    const effectiveStyle =
      options?.styleId && options.styleId !== 'restart' && options.styleId !== 'none'
        ? options.styleId
        : activeNumberingStyle && activeNumberingStyle !== 'none'
        ? activeNumberingStyle
        : 'decimal';

    setNumberingStartNumber(startNum);
    setNumberingStartInput(String(startNum));

    restoreSelection();
    const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
      || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
      || document.getElementById('word-body-editable');
    if (!editor) return;

    const shouldPrepareAtomic = options?.recordAtomic !== false && !numberingStartAtomicPreparedRef.current;
    if (shouldPrepareAtomic) {
      window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
      numberingStartAtomicPreparedRef.current = true;
    }

    try {
      const sel = window.getSelection();
      const range = sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current;
      const anchorNode = range?.startContainer || null;
      const anchorEl = anchorNode
        ? (anchorNode.nodeType === 1 ? (anchorNode as HTMLElement) : anchorNode.parentElement)
        : null;

      // 1. Table row numbering (when explicitly requested or caret/selection is inside a table cell without an <ol>)
      const activeTable = (anchorEl?.closest('table') || (options?.forceTable ? editor.querySelector('table') : null)) as HTMLTableElement | null;
      const insideOl = anchorEl?.closest('ol') as HTMLOListElement | null;
      if (activeTable && (options?.forceTable || !insideOl)) {
        const selectedRows = range && !range.collapsed
          ? Array.from(activeTable.querySelectorAll('tr')).filter((tr) => {
              try {
                return range.intersectsNode(tr);
              } catch {
                return false;
              }
            })
          : [];
        applyTableRowNumbering(activeTable, startNum, effectiveStyle, selectedRows);
        setActiveNumberingStyle(effectiveStyle);
      } else if (effectiveStyle === 'legal-ordinal') {
        // 2. Formal Arabic legal ordinals (أولاً: ثانياً: ...) starting from startNum
        const blocks: HTMLElement[] = [];
        if (range && !range.collapsed) {
          editor.querySelectorAll<HTMLElement>('p, div, li').forEach((blk) => {
            if (blk.matches('[data-word-image-wrapper], [data-word-shape]')) return;
            try {
              if (range.intersectsNode(blk) && !blocks.some((b) => b.contains(blk))) {
                blocks.push(blk);
              }
            } catch {}
          });
        }
        if (blocks.length === 0) {
          const single = anchorEl?.closest('p, div, li') as HTMLElement | null;
          if (single && editor.contains(single)) {
            blocks.push(single);
          }
        }
        if (blocks.length > 0) {
          let running = startNum;
          blocks.forEach((blk) => {
            stripLeadingNumberPrefixFromElement(blk);
            const prefix = formatNumberingCounter(running++, 'legal-ordinal');
            blk.innerHTML = `<strong style="color:#1e3a8a;">${prefix}</strong> ${blk.innerHTML}`;
          });
        } else {
          const targetDir = docState.direction === 'ltr' ? 'ltr' : 'rtl';
          const prefix = formatNumberingCounter(startNum, 'legal-ordinal');
          editor.focus();
          document.execCommand(
            'insertHTML',
            false,
            `<p dir="${targetDir}" style="direction: ${targetDir}; text-align: ${targetDir === 'rtl' ? 'right' : 'left'};"><strong style="color:#1e3a8a;">${prefix}</strong> </p>`
          );
        }
        setActiveNumberingStyle('legal-ordinal');
      } else {
        // 3. One or more <ol> lists intersecting selection or containing caret
        const targetOls: HTMLOListElement[] = [];
        if (range && !range.collapsed) {
          editor.querySelectorAll<HTMLOListElement>('ol').forEach((ol) => {
            try {
              if (range.intersectsNode(ol)) {
                targetOls.push(ol);
              }
            } catch {}
          });
        }
        if (targetOls.length === 0 && insideOl && editor.contains(insideOl)) {
          targetOls.push(insideOl);
        }

        if (targetOls.length > 0) {
          let nextStart = startNum;
          targetOls.forEach((ol) => {
            configureOrderedListElement(ol, effectiveStyle, nextStart, editor);
            const itemsCount = Array.from(ol.children).filter(
              (c) => c.tagName === 'LI' && (c as HTMLElement).getAttribute('data-flow-part') !== 'cont'
            ).length;
            nextStart += Math.max(1, itemsCount);
          });
        } else {
          // 4. Plain consecutive paragraphs / caret: convert into an ordered list starting at startNum
          const editorEl = editor;
          if (document.activeElement !== editorEl) editorEl.focus();
          restoreSelection();
          if (!document.queryCommandState('insertOrderedList')) {
            document.execCommand('insertOrderedList', false, '');
          }
          const updatedSel = window.getSelection();
          const newAnchor = updatedSel?.anchorNode || null;
          const newEl = newAnchor
            ? (newAnchor.nodeType === 1 ? (newAnchor as HTMLElement) : newAnchor.parentElement)
            : null;
          const newOl = newEl?.closest('ol') as HTMLOListElement | null;
          if (newOl) {
            configureOrderedListElement(newOl, effectiveStyle, startNum, editorEl);
          }
        }
        setActiveNumberingStyle(effectiveStyle);
        setIsOrderedListActive(true);
      }
    } catch (err) {
      console.warn('Numbering start notice:', err);
    }

    saveCurrentSelection();
    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    dispatchReflow();
    if (options?.closeDropdown) {
      numberingStartAtomicPreparedRef.current = false;
      setActiveDropdown(null);
    }
  };

  // Apply custom paragraph numbering styles (decimal, parentheses, comma, arabic-indic, abjad, roman, alpha, legal-ordinal, restart, none)
  const applyNumberingStyle = (styleId: string) => {
    numberingStartAtomicPreparedRef.current = false;
    if (styleId === 'none') {
      restoreSelection();
      const editor = (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
        || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
        || document.getElementById('word-body-editable');
      if (editor) editor.focus();
      restoreSelection();
      window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
      try {
        const sel = window.getSelection();
        const node = sel?.anchorNode;
        const el = node?.nodeType === 1 ? (node as HTMLElement) : node?.parentElement;
        const ol = el?.closest('ol');
        if (ol) {
          Array.from(ol.children).forEach((child) => {
            if (child.tagName === 'LI') {
              (child as HTMLElement).removeAttribute('data-list-marker');
            }
          });
        }
        if (document.queryCommandState('insertOrderedList')) {
          document.execCommand('insertOrderedList', false, '');
        }
        setIsOrderedListActive(false);
      } catch (err) {
        console.warn('Numbering remove notice:', err);
      }
      saveCurrentSelection();
      if (editor) {
        onUpdateDoc({ contentHtml: getFullDocHtml() });
        editor.dispatchEvent(new Event('input', { bubbles: true }));
        dispatchReflow();
      }
      setActiveDropdown(null);
      return;
    }

    if (styleId === 'restart') {
      applyNumberingStartValue(1, {
        styleId: activeNumberingStyle && activeNumberingStyle !== 'none' ? activeNumberingStyle : 'decimal',
        closeDropdown: true,
        recordAtomic: true,
      });
      return;
    }

    applyNumberingStartValue(numberingStartNumber, {
      styleId,
      closeDropdown: true,
      recordAtomic: true,
    });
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

  // Helper: climb from any DOM node to the nearest real paragraph/block container inside the editor
  const findBlockContainer = (node: Node | null): HTMLElement | null => {
    let curr: Node | null = node;
    const BLOCK_TAGS = new Set([
      'P',
      'H1',
      'H2',
      'H3',
      'H4',
      'H5',
      'H6',
      'DIV',
      'LI',
      'TD',
      'TH',
      'BLOCKQUOTE',
    ]);
    while (curr && !(curr instanceof HTMLElement && curr.hasAttribute('data-doc-editor'))) {
      if (curr.nodeType === 1) {
        const el = curr as HTMLElement;
        if (BLOCK_TAGS.has(el.tagName)) {
          return el;
        }
      }
      curr = curr.parentNode;
    }
    return null;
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
        const startBlock = findBlockContainer(range.startContainer);
        if (startBlock && !seen.has(startBlock)) {
          seen.add(startBlock);
          blocks.push(startBlock);
        }
        const endBlock = !range.collapsed ? findBlockContainer(range.endContainer) : null;
        if (endBlock && !seen.has(endBlock)) {
          seen.add(endBlock);
          blocks.push(endBlock);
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
          clearNestedWeightOverrides(child);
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
      if (prop === 'fontWeight' && parent && (parent.tagName === 'STRONG' || parent.tagName === 'B')) {
        parent.style.setProperty('font-weight', 'inherit', 'important');
        parent.style.setProperty('font-variation-settings', 'inherit', 'important');
        parent.style.removeProperty('-webkit-text-stroke');
        parent.style.removeProperty('paint-order');
        parent.removeAttribute('data-font-weight');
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

  // Apply REAL Font Weight / Thickness directly to DOM (font-weight !important, graduated -webkit-text-stroke 0..0.55px, paint-order: stroke fill)
  const applyRealFontWeight = (
    weightValue: string,
    explicitScope?: 'selected' | 'paragraph' | 'wholeDoc',
    options?: { skipHistorySnapshot?: boolean; isDragging?: boolean }
  ) => {
    const isDragging = Boolean(options?.isDragging);
    const skipHistorySnapshot = Boolean(options?.skipHistorySnapshot);

    if (!skipHistorySnapshot && !weightAtomicPreparedRef.current) {
      window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
      if (isDragging) {
        weightAtomicPreparedRef.current = true;
      }
    }

    const normalizedWeight = normalizeWeightValue(weightValue);
    const allSelected = isAllDocSelected();
    let scope = explicitScope || (allSelected ? 'wholeDoc' : fontWeightScope);

    // Restore savedRange safely without stealing focus from range/number input while dragging
    const sel = window.getSelection();
    const savedValid =
      savedSelectionRef.current && savedSelectionRef.current.commonAncestorContainer.isConnected
        ? savedSelectionRef.current
        : null;
    if (!isDragging) {
      restoreSelection();
    } else if (savedValid && sel) {
      try {
        sel.removeAllRanges();
        sel.addRange(savedValid);
      } catch {}
    }

    const liveSel = window.getSelection();
    const liveRange =
      liveSel && liveSel.rangeCount > 0 && isInsideEditor(liveSel.getRangeAt(0).commonAncestorContainer)
        ? liveSel.getRangeAt(0)
        : null;
    const effectiveRange = savedValid || liveRange || null;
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
        ed.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li, blockquote, td, th').forEach((blk) => {
          applyWeightToElement(blk, normalizedWeight);
        });
        ed.querySelectorAll<HTMLElement>('span, div, strong, b, em, i, u, font').forEach((el) => {
          if (el.hasAttribute('data-word-shape') || el.hasAttribute('data-word-image-wrapper')) return;
          clearNestedWeightOverrides(el);
        });
      });
    } else if (scope === 'paragraph') {
      let targetBlocks = getIntersectingBlocks(effectiveRange, allEditors);
      if (targetBlocks.length === 0) {
        const nearestStart = findBlockContainer(effectiveRange?.startContainer ?? null);
        if (nearestStart) targetBlocks = [nearestStart];
      }
      if (targetBlocks.length > 0) {
        targetBlocks.forEach((block) => {
          applyWeightToElement(block, normalizedWeight);
          block.querySelectorAll<HTMLElement>('span, strong, b, em, i, u, font').forEach((child) => {
            clearNestedWeightOverrides(child);
          });
        });
      } else {
        const activeEd =
          (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
          (document.querySelector('[data-doc-editor="true"]') as HTMLElement) ||
          document.getElementById('word-body-editable');
        if (activeEd) {
          const allBlocks = activeEd.querySelectorAll<HTMLElement>('p, div, h1, h2, h3, h4, h5, h6, li');
          if (allBlocks.length > 0) {
            applyWeightToElement(allBlocks[0], normalizedWeight);
            allBlocks[0].querySelectorAll<HTMLElement>('span, strong, b, em, i, u, font').forEach((child) => {
              clearNestedWeightOverrides(child);
            });
          } else {
            applyWeightToElement(activeEd, normalizedWeight);
          }
        }
      }
    } else if (hasSelection && effectiveRange) {
      try {
        applyInlineStyleToRange(effectiveRange, 'fontWeight', normalizedWeight);
      } catch {
        try {
          document.execCommand('styleWithCSS', false, 'true');
          document.execCommand('bold', false);
        } catch {}
      }
    }

    setActiveCaretFontWeight(normalizedWeight);
    weightPendingCommitRef.current = { scope, weight: normalizedWeight };

    // Always sync linked document flow immediately so editor, preview, print, and PDF reflect live thickness
    dispatchReflow();

    if (!isDragging) {
      const pendingScope = scope;
      weightPendingCommitRef.current = null;
      weightAtomicPreparedRef.current = false;

      onUpdateDoc({
        ...(pendingScope === 'wholeDoc'
          ? { fontWeight: normalizedWeight, isBold: Number(normalizedWeight) >= 600 }
          : {}),
        contentHtml: getFullDocHtml(),
      });

      const activeEditor =
        (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
        (document.querySelector('[data-doc-editor="true"]') as HTMLElement) ||
        document.getElementById('word-body-editable');
      if (activeEditor) {
        if (savedSelectionRef.current && sel && savedSelectionRef.current.commonAncestorContainer.isConnected) {
          try {
            sel.removeAllRanges();
            sel.addRange(savedSelectionRef.current);
          } catch {}
        }
        activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
      }
      dispatchReflow();
    }
  };

  const commitPendingWeightDrag = () => {
    weightSliderDraggingRef.current = false;
    const pending = weightPendingCommitRef.current;
    if (!pending) {
      weightAtomicPreparedRef.current = false;
      return;
    }
    weightPendingCommitRef.current = null;
    weightAtomicPreparedRef.current = false;

    onUpdateDoc({
      ...(pending.scope === 'wholeDoc'
        ? { fontWeight: pending.weight, isBold: Number(pending.weight) >= 600 }
        : {}),
      contentHtml: getFullDocHtml(),
    });

    const activeEditor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
      (document.querySelector('[data-doc-editor="true"]') as HTMLElement) ||
      document.getElementById('word-body-editable');
    if (activeEditor) {
      const sel = window.getSelection();
      if (savedSelectionRef.current && sel && savedSelectionRef.current.commonAncestorContainer.isConnected) {
        try {
          sel.removeAllRanges();
          sel.addRange(savedSelectionRef.current);
        } catch {}
      }
      activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    dispatchReflow();
  };

  // Alias for backwards compatibility with any internal calls
  const applyFontWeight = (
    weightValue: string,
    explicitScope?: 'selected' | 'paragraph' | 'wholeDoc',
    skipHistorySnapshot: boolean = false
  ) => {
    applyRealFontWeight(weightValue, explicitScope, {
      skipHistorySnapshot,
      isDragging: skipHistorySnapshot,
    });
  };

  const handleBoldToggle = () => {
    restoreSelection();
    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);
    const currentlyBold = Number(normalizeWeightValue(activeCaretFontWeight)) >= 600;
    const targetScope = (fontWeightScope === 'wholeDoc' || isAllDocSelected()) ? 'wholeDoc' : (hasSelection ? 'selected' : 'paragraph');
    applyRealFontWeight(currentlyBold ? '400' : '700', targetScope);
  };

  const stepFontWeight = (delta: 1 | -1) => {
    const sel = window.getSelection();
    const savedValid =
      savedSelectionRef.current && savedSelectionRef.current.commonAncestorContainer.isConnected
        ? savedSelectionRef.current
        : null;
    const liveRange =
      sel && sel.rangeCount > 0 && isInsideEditor(sel.getRangeAt(0).commonAncestorContainer)
        ? sel.getRangeAt(0)
        : null;
    const effectiveRange = savedValid || liveRange;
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

    const targetScope: 'selected' | 'paragraph' | 'wholeDoc' =
      isAllDocSelected() || fontWeightScope === 'wholeDoc'
        ? 'wholeDoc'
        : fontWeightScope === 'paragraph'
        ? 'paragraph'
        : hasSelection
        ? 'selected'
        : 'paragraph';
    applyRealFontWeight(weights[nextIdx], targetScope);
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

  // Atomic live preview + commit helpers for the unified Spacing dropdown & Advanced Bottom Panel
  const prepareSpacingAtomicOnce = () => {
    if (!spacingSliderAtomicPreparedRef.current) {
      window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
      spacingSliderAtomicPreparedRef.current = true;
    }
  };

  const BIDI_ISOLATE_NUMERIC_SELECTOR =
    'bdi, [data-numeric="true"], [data-financial="true"], [data-bidi-isolate="true"], .bidi-isolate, .financial-amount, [data-currency="true"], [style*="unicode-bidi: isolate"], [style*="unicode-bidi:isolate"]';

  const protectBidiNumericSpansFromNegativeWordSpacing = (
    root: HTMLElement,
    numericVal: number
  ) => {
    const targets = root.querySelectorAll<HTMLElement>(BIDI_ISOLATE_NUMERIC_SELECTOR);
    if (targets.length === 0) return;
    targets.forEach((el) => {
      el.style.setProperty('unicode-bidi', 'isolate', 'important');
      if (numericVal < 0) {
        el.setAttribute('data-bidi-ws-guard', '1');
        el.style.setProperty('word-spacing', '0px', 'important');
      } else if (el.getAttribute('data-bidi-ws-guard') === '1') {
        el.removeAttribute('data-bidi-ws-guard');
        el.style.removeProperty('word-spacing');
      }
    });
  };

  const restoreSelectionIfNotTypingInput = () => {
    const active = document.activeElement as HTMLElement | null;
    if (
      active &&
      (active.tagName === 'SELECT' ||
        (active.tagName === 'INPUT' && (active as HTMLInputElement).type === 'number'))
    ) {
      return;
    }
    restoreSelection();
  };

  // Targeted inline spacing wrapper: reuses existing <span data-custom-spacing="true"> on the same selection to avoid tag stacking
  const applyTargetedSpacing = (
    kind: 'letterSpacing' | 'wordSpacing',
    cssVal: string,
    rawRange: Range
  ): { applied: boolean; spans: HTMLElement[] } => {
    const sel = window.getSelection();
    const cssProp = kind === 'letterSpacing' ? 'letter-spacing' : 'word-spacing';
    const numericVal = parseFloat(cssVal);

    const setSpacingOnSpan = (span: HTMLElement) => {
      span.setAttribute('data-custom-spacing', 'true');
      span.setAttribute('data-inline-styled', 'true');
      span.style.setProperty(cssProp, cssVal, 'important');
      if (kind === 'wordSpacing' && Number.isFinite(numericVal)) {
        protectBidiNumericSpansFromNegativeWordSpacing(span, numericVal);
      }
    };

    const flattenNestedSpacingProp = (root: ParentNode) => {
      root
        .querySelectorAll<HTMLElement>('span[data-custom-spacing="true"], span[data-inline-styled="true"]')
        .forEach((child) => {
          if (child.style) {
            if (cssProp === 'word-spacing' && child.getAttribute('data-bidi-ws-guard') === '1') {
              return;
            }
            child.style.removeProperty(cssProp);
          }
          if (
            child.getAttribute('data-custom-spacing') === 'true' &&
            !child.style.getPropertyValue('letter-spacing') &&
            !child.style.getPropertyValue('word-spacing') &&
            !child.style.getPropertyValue('line-height') &&
            !child.style.getPropertyValue('margin-bottom') &&
            !child.style.getPropertyValue('margin-top')
          ) {
            child.removeAttribute('data-custom-spacing');
          }
        });
    };

    const pinSelectionToElements = (spans: HTMLElement[]) => {
      if (spans.length === 0) return;
      const newRange = document.createRange();
      if (spans.length === 1) {
        newRange.selectNodeContents(spans[0]);
      } else {
        newRange.setStartBefore(spans[0]);
        newRange.setEndAfter(spans[spans.length - 1]);
      }
      savedSelectionRef.current = newRange.cloneRange();
      if (sel) {
        try {
          sel.removeAllRanges();
          sel.addRange(newRange);
        } catch {}
      }
    };

    // 1. Check if selection is inside an existing <span data-custom-spacing="true"> — reuse directly without wrapping again
    const anchorEl =
      rawRange.commonAncestorContainer.nodeType === 1
        ? (rawRange.commonAncestorContainer as HTMLElement)
        : rawRange.commonAncestorContainer.parentElement;
    const existingSpan = anchorEl?.closest('span[data-custom-spacing="true"]') as HTMLElement | null;

    if (
      existingSpan &&
      isInsideEditor(existingSpan) &&
      existingSpan.contains(rawRange.startContainer) &&
      existingSpan.contains(rawRange.endContainer)
    ) {
      const selectedNorm = rawRange.toString().replace(/\u200B|\uFEFF/g, '').trim();
      const spanNorm = (existingSpan.textContent || '').replace(/\u200B|\uFEFF/g, '').trim();
      if (!selectedNorm || selectedNorm === spanNorm) {
        setSpacingOnSpan(existingSpan);
        flattenNestedSpacingProp(existingSpan);
        pinSelectionToElements([existingSpan]);
        return { applied: true, spans: [existingSpan] };
      }
    }

    // 2. Single-block selection: try surroundContents first, then cleanly fallback to extractContents + insertNode
    const effectiveRange =
      !rawRange.collapsed ? snapRangeToWholeWordBoundaries(rawRange) : rawRange.cloneRange();
    if (effectiveRange.collapsed) {
      return { applied: false, spans: [] };
    }

    const fragmentCheck = effectiveRange.cloneContents();
    const hasBlockNodes = Boolean(
      fragmentCheck.querySelector('p, h1, h2, h3, h4, h5, h6, div, li, td, th, blockquote, table')
    );

    if (!hasBlockNodes) {
      const span = document.createElement('span');
      setSpacingOnSpan(span);
      let wrappedViaSurround = false;
      try {
        effectiveRange.surroundContents(span);
        wrappedViaSurround = true;
      } catch {
        // Range partially crosses an inline element boundary — fallback to extractContents / insertNode
        const extracted = effectiveRange.extractContents();
        flattenNestedSpacingProp(extracted);
        span.appendChild(extracted);
        effectiveRange.insertNode(span);
      }
      if (wrappedViaSurround) {
        flattenNestedSpacingProp(span);
      }
      pinSelectionToElements([span]);
      return { applied: true, spans: [span] };
    }

    // 3. Multi-block selection: wrap/reuse text nodes per block while keeping surrounding text outside selection untouched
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

    const touchedSpans: HTMLElement[] = [];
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
      if (!targetText.nodeValue) return;

      const parent = targetText.parentElement;
      if (
        parent &&
        parent.tagName === 'SPAN' &&
        parent.childNodes.length === 1 &&
        parent.getAttribute('data-custom-spacing') === 'true'
      ) {
        setSpacingOnSpan(parent);
        touchedSpans.push(parent);
      } else {
        const span = document.createElement('span');
        setSpacingOnSpan(span);
        targetText.parentNode?.insertBefore(span, targetText);
        span.appendChild(targetText);
        touchedSpans.push(span);
      }
    });

    pinSelectionToElements(touchedSpans);
    return { applied: touchedSpans.length > 0, spans: touchedSpans };
  };

  const flushPendingSpacingFrame = () => {
    if (spacingDragRafRef.current !== null) {
      cancelAnimationFrame(spacingDragRafRef.current);
      spacingDragRafRef.current = null;
    }
    const fn = pendingSpacingFrameRef.current;
    pendingSpacingFrameRef.current = null;
    if (fn) {
      fn();
    }
  };

  const applyUnifiedSpacing = (
    kind: 'letterSpacing' | 'wordSpacing' | 'lineSpacing' | 'paragraphAfter' | 'paragraphBefore',
    rawValue: number,
    options?: {
      unit?: 'px' | 'em' | 'pt';
      scope?: 'selected' | 'paragraph' | 'wholeDoc';
      commit?: boolean;
    }
  ) => {
    const commit = options?.commit ?? true;
    const allSelected = isAllDocSelected();
    let scope: 'selected' | 'paragraph' | 'wholeDoc' =
      options?.scope || (allSelected ? 'wholeDoc' : spacingScope);

    // Recover saved selection safely without stealing focus from range/number input while dragging
    const savedValid =
      savedSelectionRef.current && savedSelectionRef.current.commonAncestorContainer.isConnected
        ? savedSelectionRef.current
        : null;
    const liveSel = window.getSelection();
    const liveRange =
      liveSel && liveSel.rangeCount > 0 && isInsideEditor(liveSel.getRangeAt(0).commonAncestorContainer)
        ? liveSel.getRangeAt(0)
        : null;
    const effectiveRange = savedValid || liveRange || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);

    if (!options?.scope && allSelected) {
      scope = 'wholeDoc';
    }

    prepareSpacingAtomicOnce();

    if (scope === 'selected' && !hasSelection) {
      scope = 'paragraph';
    }

    let docPatch: Partial<WordDocumentState> = {};
    let cleanVal = rawValue;
    let unit: 'px' | 'em' | 'pt' = 'px';
    let cssVal = '';

    // Update UI slider/number state immediately for zero-lag thumb tracking
    if (kind === 'letterSpacing') {
      unit = options?.unit === 'em' ? 'em' : 'px';
      cleanVal = Math.round(Math.max(-2, Math.min(20, rawValue)) * 100) / 100;
      cssVal = cleanVal === 0 ? '0px' : `${cleanVal}${unit}`;
      setActiveCaretLetterSpacing({ value: cleanVal, unit });
      if (scope === 'wholeDoc') {
        docPatch = { letterSpacing: cleanVal, letterSpacingUnit: unit };
      }
    } else if (kind === 'wordSpacing') {
      unit = options?.unit || activeCaretWordSpacing.unit || 'px';
      cleanVal = Math.round(Math.max(-4, Math.min(40, rawValue)) * 100) / 100;
      cssVal = cleanVal === 0 ? '0px' : `${cleanVal}${unit}`;
      setActiveCaretWordSpacing({ value: cleanVal, unit });
      if (scope === 'wholeDoc') {
        docPatch = { wordSpacing: cleanVal, wordSpacingUnit: unit };
      }
    } else if (kind === 'lineSpacing') {
      cleanVal = Math.round(Math.max(0.9, Math.min(3.5, rawValue)) * 100) / 100;
      cssVal = `${cleanVal}`;
      setActiveCaretLineSpacing(cleanVal);
      if (scope === 'wholeDoc') {
        docPatch = { lineSpacing: cleanVal };
      }
    } else if (kind === 'paragraphAfter' || kind === 'paragraphBefore') {
      cleanVal = Math.round(Math.max(0, Math.min(48, rawValue)) * 10) / 10;
      cssVal = `${cleanVal}pt`;
      if (kind === 'paragraphAfter') {
        setActiveCaretParagraphSpacingAfter(cleanVal);
      } else {
        setActiveCaretParagraphSpacingBefore(cleanVal);
      }
      if (scope === 'wholeDoc') {
        docPatch =
          kind === 'paragraphAfter'
            ? { paragraphSpacingAfter: cleanVal }
            : { paragraphSpacingBefore: cleanVal };
      }
    }

    lastSpacingMutationMetaRef.current = { kind, scope, value: cleanVal, unit, cssVal };

    const performDomMutation = (isFinalPass: boolean) => {
      const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');
      const stripKey = `${kind}:${scope}`;
      const shouldStripChildren =
        isFinalPass || spacingDragStrippedKeyRef.current !== stripKey;

      const resolveTargetBlocksForRange = (): HTMLElement[] => {
        if (!isFinalPass && cachedSpacingTargetBlocksRef.current?.length) {
          const connected = cachedSpacingTargetBlocksRef.current.filter((b) => b.isConnected);
          if (connected.length > 0) return connected;
        }
        const blocks = getIntersectingBlocks(effectiveRange, allEditors);
        if (blocks.length > 0) {
          cachedSpacingTargetBlocksRef.current = blocks;
          return blocks;
        }
        const fallbackStart = findBlockContainer(effectiveRange?.startContainer ?? null);
        if (fallbackStart) {
          cachedSpacingTargetBlocksRef.current = [fallbackStart];
          return [fallbackStart];
        }
        const fallbackEnd = findBlockContainer(effectiveRange?.endContainer ?? null);
        if (fallbackEnd) {
          cachedSpacingTargetBlocksRef.current = [fallbackEnd];
          return [fallbackEnd];
        }
        const firstEditor = allEditors[0];
        if (firstEditor) {
          const firstBlock = firstEditor.querySelector<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li, blockquote');
          if (firstBlock) {
            cachedSpacingTargetBlocksRef.current = [firstBlock];
            return [firstBlock];
          }
        }
        return [];
      };

      if (kind === 'letterSpacing') {
        if (scope === 'wholeDoc') {
          allEditors.forEach((ed) => {
            ed.setAttribute('data-custom-spacing', 'true');
            ed.style.setProperty('letter-spacing', cssVal, 'important');
            if (shouldStripChildren) {
              ed.querySelectorAll<HTMLElement>('span, p, div, h1, h2, h3, h4, h5, h6, li, td, th, font, strong, b, em, i, u').forEach((el) => {
                if (el.style && el.style.letterSpacing) el.style.removeProperty('letter-spacing');
              });
            }
          });
          spacingDragStrippedKeyRef.current = stripKey;
        } else if (scope === 'paragraph') {
          const targetBlocks = resolveTargetBlocksForRange();
          if (targetBlocks.length > 0) {
            targetBlocks.forEach((blk) => {
              blk.setAttribute('data-custom-spacing', 'true');
              blk.style.setProperty('letter-spacing', cssVal, 'important');
              if (shouldStripChildren) {
                blk.querySelectorAll<HTMLElement>('span, font, strong, b, em, i, u').forEach((child) => {
                  if (child.style && child.style.letterSpacing) child.style.removeProperty('letter-spacing');
                });
              }
            });
            spacingDragStrippedKeyRef.current = stripKey;
          } else {
            allEditors.forEach((ed) => {
              ed.setAttribute('data-custom-spacing', 'true');
              ed.style.setProperty('letter-spacing', cssVal, 'important');
            });
          }
        } else if (hasSelection && effectiveRange) {
          applyTargetedSpacing('letterSpacing', cssVal, effectiveRange);
        }
      } else if (kind === 'wordSpacing') {
        const negKey = cleanVal < 0 ? `${scope}:neg` : `${scope}:pos`;
        const shouldSyncBidiGuard = isFinalPass || spacingBidiGuardKeyRef.current !== negKey;

        if (scope === 'wholeDoc') {
          allEditors.forEach((ed) => {
            ed.setAttribute('data-custom-spacing', 'true');
            ed.style.setProperty('word-spacing', cssVal, 'important');
            if (shouldStripChildren) {
              ed.querySelectorAll<HTMLElement>('span, p, div, h1, h2, h3, h4, h5, h6, li, td, th, font, strong, b, em, i, u').forEach((el) => {
                if (!el.style || !el.style.wordSpacing) return;
                if (el.getAttribute('data-bidi-ws-guard') === '1') return;
                el.style.removeProperty('word-spacing');
              });
            }
            if (shouldSyncBidiGuard) {
              protectBidiNumericSpansFromNegativeWordSpacing(ed, cleanVal);
            }
          });
          spacingDragStrippedKeyRef.current = stripKey;
          spacingBidiGuardKeyRef.current = negKey;
        } else if (scope === 'paragraph') {
          const targetBlocks = resolveTargetBlocksForRange();
          if (targetBlocks.length > 0) {
            targetBlocks.forEach((blk) => {
              blk.setAttribute('data-custom-spacing', 'true');
              blk.style.setProperty('word-spacing', cssVal, 'important');
              if (shouldStripChildren) {
                blk.querySelectorAll<HTMLElement>('span, font, strong, b, em, i, u').forEach((child) => {
                  if (!child.style || !child.style.wordSpacing) return;
                  if (child.getAttribute('data-bidi-ws-guard') === '1') return;
                  child.style.removeProperty('word-spacing');
                });
              }
              if (shouldSyncBidiGuard) {
                protectBidiNumericSpansFromNegativeWordSpacing(blk, cleanVal);
              }
            });
            spacingDragStrippedKeyRef.current = stripKey;
            spacingBidiGuardKeyRef.current = negKey;
          } else {
            allEditors.forEach((ed) => {
              ed.setAttribute('data-custom-spacing', 'true');
              ed.style.setProperty('word-spacing', cssVal, 'important');
              if (shouldSyncBidiGuard) {
                protectBidiNumericSpansFromNegativeWordSpacing(ed, cleanVal);
              }
            });
            spacingBidiGuardKeyRef.current = negKey;
          }
        } else if (hasSelection && effectiveRange) {
          applyTargetedSpacing('wordSpacing', cssVal, effectiveRange);
        }
      } else if (kind === 'lineSpacing') {
        if (scope === 'wholeDoc') {
          allEditors.forEach((ed) => {
            ed.setAttribute('data-custom-spacing', 'true');
            ed.style.setProperty('line-height', cssVal, 'important');
            if (shouldStripChildren) {
              ed.querySelectorAll<HTMLElement>('p, div, span, li, h1, h2, h3, h4, h5, h6, blockquote, td, th').forEach((el) => {
                if (el.style && el.style.lineHeight) {
                  el.style.removeProperty('line-height');
                }
              });
            }
          });
          spacingDragStrippedKeyRef.current = stripKey;
        } else {
          const targetBlocks = resolveTargetBlocksForRange();
          if (targetBlocks.length > 0) {
            targetBlocks.forEach((blk) => {
              blk.setAttribute('data-custom-spacing', 'true');
              blk.style.setProperty('line-height', cssVal, 'important');
              if (shouldStripChildren) {
                blk.querySelectorAll<HTMLElement>('span, font, strong, b, em, i, u').forEach((child) => {
                  if (child.style && child.style.lineHeight) child.style.removeProperty('line-height');
                });
              }
            });
            spacingDragStrippedKeyRef.current = stripKey;
          } else {
            allEditors.forEach((ed) => {
              ed.setAttribute('data-custom-spacing', 'true');
              ed.style.setProperty('line-height', cssVal, 'important');
            });
            spacingSliderPendingCommitRef.current = {
              docPatch: {
                ...(spacingSliderPendingCommitRef.current?.docPatch || {}),
                lineSpacing: cleanVal,
              },
              hasDomChange: true,
            };
          }
        }
      } else if (kind === 'paragraphAfter' || kind === 'paragraphBefore') {
        const cssProp = kind === 'paragraphAfter' ? 'margin-bottom' : 'margin-top';
        if (scope === 'wholeDoc') {
          if (shouldStripChildren) {
            allEditors.forEach((ed) => {
              ed.querySelectorAll<HTMLElement>('p, li, blockquote, h1, h2, h3, h4, h5, h6').forEach((el) => {
                if (el.style && el.style.getPropertyValue(cssProp)) {
                  el.style.removeProperty(cssProp);
                }
              });
            });
            spacingDragStrippedKeyRef.current = stripKey;
          }
          // Instant zero-loop visual preview across all pages via a single temporary stylesheet rule
          const styleId = 'word-spacing-drag-preview-style';
          if (isFinalPass) {
            document.getElementById(styleId)?.remove();
          } else {
            let previewStyle = document.getElementById(styleId) as HTMLStyleElement | null;
            if (!previewStyle) {
              previewStyle = document.createElement('style');
              previewStyle.id = styleId;
              document.head.appendChild(previewStyle);
            }
            const prop = kind === 'paragraphAfter' ? 'margin-bottom' : 'margin-top';
            previewStyle.textContent = `[data-doc-editor="true"] p, [data-doc-editor="true"] li, [data-doc-editor="true"] blockquote { ${prop}: ${cssVal} !important; }`;
          }
        } else {
          const targetBlocks = resolveTargetBlocksForRange();
          if (targetBlocks.length > 0) {
            targetBlocks.forEach((blk) => {
              blk.setAttribute('data-custom-spacing', 'true');
              blk.style.setProperty(cssProp, cssVal, 'important');
            });
          } else {
            spacingSliderPendingCommitRef.current = {
              docPatch: {
                ...(spacingSliderPendingCommitRef.current?.docPatch || {}),
                ...(kind === 'paragraphAfter'
                  ? { paragraphSpacingAfter: cleanVal }
                  : { paragraphSpacingBefore: cleanVal }),
              },
              hasDomChange: true,
            };
          }
        }
      }
    };

    spacingSliderPendingCommitRef.current = {
      docPatch: { ...(spacingSliderPendingCommitRef.current?.docPatch || {}), ...docPatch },
      hasDomChange: true,
    };

    if (commit) {
      flushPendingSpacingFrame();
      performDomMutation(true);

      const pendingPatch = spacingSliderPendingCommitRef.current?.docPatch || {};
      spacingSliderPendingCommitRef.current = null;
      spacingSliderAtomicPreparedRef.current = false;
      cachedSpacingTargetBlocksRef.current = null;
      spacingDragStrippedKeyRef.current = null;
      spacingBidiGuardKeyRef.current = null;

      // Ensure long interactions still collapse into exactly one undo/redo snapshot
      window.dispatchEvent(
        new CustomEvent('word-prepare-atomic-history', {
          detail: { suppressOnly: true, durationMs: 1200 },
        })
      );
      onUpdateDoc({ ...pendingPatch, contentHtml: getFullDocHtml() });
      dispatchReflow();
      restoreSelectionIfNotTypingInput();
      return;
    }

    // Smooth 60fps drag path: coalesce DOM style updates via requestAnimationFrame.
    // Defer syncLinkedDocumentFlow (dispatchReflow), onUpdateDoc, persistence, and Excel sync until pointerup/change.
    pendingSpacingFrameRef.current = () => performDomMutation(false);
    if (spacingDragRafRef.current === null) {
      spacingDragRafRef.current = requestAnimationFrame(() => {
        spacingDragRafRef.current = null;
        const fn = pendingSpacingFrameRef.current;
        pendingSpacingFrameRef.current = null;
        if (fn) {
          fn();
        }
      });
    }
  };

  const commitPendingSpacingDrag = () => {
    flushPendingSpacingFrame();
    const pending = spacingSliderPendingCommitRef.current;
    if (!pending?.hasDomChange) {
      spacingSliderAtomicPreparedRef.current = false;
      cachedSpacingTargetBlocksRef.current = null;
      spacingDragStrippedKeyRef.current = null;
      spacingBidiGuardKeyRef.current = null;
      return;
    }

    // Run final BiDi guard & cleanup pass once on drag end
    const meta = lastSpacingMutationMetaRef.current;
    document.getElementById('word-spacing-drag-preview-style')?.remove();
    if (meta) {
      const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');
      if (meta.scope === 'wholeDoc') {
        allEditors.forEach((ed) => {
          if (meta.kind === 'wordSpacing') {
            ed.querySelectorAll<HTMLElement>('span, p, div, h1, h2, h3, h4, h5, h6, li, td, th, font, strong, b, em, i, u').forEach((el) => {
              if (!el.style || !el.style.wordSpacing) return;
              if (el.getAttribute('data-bidi-ws-guard') === '1') return;
              el.style.removeProperty('word-spacing');
            });
            protectBidiNumericSpansFromNegativeWordSpacing(ed, meta.value);
          }
        });
      } else if (meta.scope === 'paragraph' && meta.kind === 'wordSpacing') {
        const blocks = cachedSpacingTargetBlocksRef.current || [];
        blocks.forEach((blk) => {
          if (blk.isConnected) {
            protectBidiNumericSpansFromNegativeWordSpacing(blk, meta.value);
          }
        });
      }
    }

    const patch = pending.docPatch || {};
    spacingSliderPendingCommitRef.current = null;
    spacingSliderAtomicPreparedRef.current = false;
    cachedSpacingTargetBlocksRef.current = null;
    spacingDragStrippedKeyRef.current = null;
    spacingBidiGuardKeyRef.current = null;

    // Guarantee the whole drag is recorded as ONE undo/redo snapshot even if drag > 900ms
    window.dispatchEvent(
      new CustomEvent('word-prepare-atomic-history', {
        detail: { suppressOnly: true, durationMs: 1200 },
      })
    );
    onUpdateDoc({ ...patch, contentHtml: getFullDocHtml() });
    dispatchReflow();
    restoreSelectionIfNotTypingInput();
  };

  const handleResetAllSpacing = (explicitScope?: 'selected' | 'paragraph' | 'wholeDoc') => {
    flushPendingSpacingFrame();
    document.getElementById('word-spacing-drag-preview-style')?.remove();
    cachedSpacingTargetBlocksRef.current = null;
    spacingDragStrippedKeyRef.current = null;
    spacingBidiGuardKeyRef.current = null;

    const allSelected = isAllDocSelected();
    const targetScope: 'selected' | 'paragraph' | 'wholeDoc' =
      explicitScope || (allSelected ? 'wholeDoc' : spacingScope);

    restoreSelection();
    window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    spacingSliderAtomicPreparedRef.current = false;
    spacingSliderPendingCommitRef.current = null;

    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');

    setActiveCaretLetterSpacing({ value: 0, unit: 'px' });
    setActiveCaretWordSpacing({ value: 0, unit: 'px' });
    setActiveCaretLineSpacing(1.15);
    setActiveCaretParagraphSpacingBefore(0);
    setActiveCaretParagraphSpacingAfter(6);

    if (targetScope === 'wholeDoc') {
      allEditors.forEach((ed) => {
        ed.style.letterSpacing = '0px';
        ed.style.wordSpacing = '0px';
        ed.style.setProperty('line-height', '1.15', 'important');
        ed.style.removeProperty('--doc-paragraph-after');
        ed.style.removeProperty('--doc-paragraph-before');
        ed.querySelectorAll<HTMLElement>('p, div, span, li, h1, h2, h3, h4, h5, h6, blockquote, td, th, font, strong, b, em, i, u, bdi').forEach((el) => {
          if (!el.style) return;
          if (el.getAttribute('data-bidi-ws-guard') === '1') {
            el.removeAttribute('data-bidi-ws-guard');
          }
          if (el.style.letterSpacing) el.style.removeProperty('letter-spacing');
          if (el.style.wordSpacing) el.style.removeProperty('word-spacing');
          if (el.style.lineHeight) el.style.removeProperty('line-height');
          if (el.style.getPropertyValue('margin-top')) el.style.removeProperty('margin-top');
          if (el.style.getPropertyValue('margin-bottom')) el.style.removeProperty('margin-bottom');
        });
        protectBidiNumericSpansFromNegativeWordSpacing(ed, 0);
      });
      onUpdateDoc({
        letterSpacing: 0,
        letterSpacingUnit: 'px',
        wordSpacing: 0,
        wordSpacingUnit: 'px',
        lineSpacing: 1.15,
        paragraphSpacingBefore: 0,
        paragraphSpacingAfter: 6,
        contentHtml: getFullDocHtml(),
      });
    } else {
      const targetBlocks = getIntersectingBlocks(effectiveRange, allEditors);
      targetBlocks.forEach((blk) => {
        blk.style.letterSpacing = '0px';
        blk.style.wordSpacing = '0px';
        blk.style.setProperty('line-height', '1.15', 'important');
        blk.style.setProperty('margin-top', '0pt', 'important');
        blk.style.setProperty('margin-bottom', '6pt', 'important');
        blk.querySelectorAll<HTMLElement>('span, font, strong, b, em, i, u, bdi').forEach((child) => {
          if (!child.style) return;
          if (child.getAttribute('data-bidi-ws-guard') === '1') {
            child.removeAttribute('data-bidi-ws-guard');
          }
          if (child.style.letterSpacing) child.style.removeProperty('letter-spacing');
          if (child.style.wordSpacing) child.style.removeProperty('word-spacing');
          if (child.style.lineHeight) child.style.removeProperty('line-height');
        });
        protectBidiNumericSpansFromNegativeWordSpacing(blk, 0);
      });
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    }

    dispatchReflow();
    restoreSelection();
    setLineFitFeedback('تمت إعادة ضبط التباعد للقيم القياسية.');
    setTimeout(() => setLineFitFeedback(null), 2200);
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
  const applyFontSize = (
    size: number,
    explicitScope?: 'selected' | 'paragraph' | 'wholeDoc',
    closePopover = false
  ) => {
    if (typeof window !== 'undefined') {
      window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    }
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
    if (closePopover) {
      setActiveDropdown(null);
    }
  };

  const stepFontSize = (delta: number) => {
    const current = activeCaretFontSize || docState.fontSize || 14;
    const next = Math.max(8, Math.min(72, current + delta));
    const targetScope = (fontSizeScope === 'wholeDoc' || isAllDocSelected()) ? 'wholeDoc' : (hasActiveWordTextSelection() ? 'selected' : 'paragraph');
    applyFontSize(next, targetScope, false);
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
    applyFontSize(next, targetScope, false);
  };

  // Helper: unwrap or split an enclosing <mark> so removing highlight never touches bold/italic/font formatting
  const unwrapHighlightInElement = (rootEl: HTMLElement) => {
    rootEl.querySelectorAll<HTMLElement>('mark, [data-inline-highlight="true"]').forEach((m) => {
      const parent = m.parentNode;
      if (!parent) return;
      while (m.firstChild) parent.insertBefore(m.firstChild, m);
      parent.removeChild(m);
    });
    rootEl.querySelectorAll<HTMLElement>('span, font').forEach((child) => {
      if (child.style && child.style.backgroundColor) {
        child.style.backgroundColor = '';
      }
    });
    if (rootEl.style && rootEl.style.backgroundColor && rootEl.tagName !== 'TABLE' && rootEl.tagName !== 'TD' && rootEl.tagName !== 'TH') {
      rootEl.style.backgroundColor = '';
    }
  };

  // Helper: split any ancestor <mark> around rawRange so partial selection clear/recolor works cleanly
  const splitAncestorMarkAroundRange = (rawRange: Range, editorHost: HTMLElement) => {
    const startEl =
      rawRange.startContainer.nodeType === 1
        ? (rawRange.startContainer as HTMLElement)
        : rawRange.startContainer.parentElement;
    const ancestorMark = startEl?.closest('mark') as HTMLElement | null;
    if (!ancestorMark || !editorHost.contains(ancestorMark)) return;

    const preservedBg = ancestorMark.style.backgroundColor || '';
    const beforeRange = document.createRange();
    beforeRange.setStart(ancestorMark, 0);
    beforeRange.setEnd(rawRange.startContainer, rawRange.startOffset);
    const beforeFrag = beforeRange.extractContents();

    const afterRange = document.createRange();
    afterRange.setStart(rawRange.endContainer, rawRange.endOffset);
    afterRange.setEnd(ancestorMark, ancestorMark.childNodes.length);
    const afterFrag = afterRange.extractContents();

    const parent = ancestorMark.parentNode;
    if (!parent) return;

    if (beforeFrag.textContent && beforeFrag.textContent.length > 0) {
      const beforeMark = document.createElement('mark');
      beforeMark.style.backgroundColor = preservedBg;
      beforeMark.style.color = 'inherit';
      beforeMark.appendChild(beforeFrag);
      parent.insertBefore(beforeMark, ancestorMark);
    }

    const middleNodes: Node[] = [];
    while (ancestorMark.firstChild) {
      const child = ancestorMark.firstChild;
      middleNodes.push(child);
      parent.insertBefore(child, ancestorMark);
    }

    if (afterFrag.textContent && afterFrag.textContent.length > 0) {
      const afterMark = document.createElement('mark');
      afterMark.style.backgroundColor = preservedBg;
      afterMark.style.color = 'inherit';
      afterMark.appendChild(afterFrag);
      parent.insertBefore(afterMark, ancestorMark);
    }

    parent.removeChild(ancestorMark);

    if (middleNodes.length > 0) {
      rawRange.setStartBefore(middleNodes[0]);
      rawRange.setEndAfter(middleNodes[middleNodes.length - 1]);
    }
  };

  // Helper: apply inline text color OR highlight cleanly across single-line & multi-block selections
  const applyInlineColorOrHighlightToRange = (
    rawRange: Range,
    kind: 'color' | 'highlight',
    value: string,
    editorHost: HTMLElement
  ) => {
    const sel = window.getSelection();
    if (sel) {
      sel.removeAllRanges();
      sel.addRange(rawRange);
    }

    if (kind === 'highlight') {
      splitAncestorMarkAroundRange(rawRange, editorHost);
    }

    const fragmentCheck = rawRange.cloneContents();
    const hasBlockNodes = Boolean(
      fragmentCheck.querySelector('p, h1, h2, h3, h4, h5, h6, div, li, td, th, blockquote, table')
    );

    if (!hasBlockNodes) {
      const extracted = rawRange.extractContents();
      extracted.querySelectorAll<HTMLElement>('*').forEach((child) => {
        if (kind === 'color') {
          if (child.style) child.style.color = '';
          if (child.tagName === 'FONT') child.removeAttribute('color');
        } else {
          if (child.style) child.style.backgroundColor = '';
        }
      });

      if (kind === 'highlight') {
        extracted.querySelectorAll('mark').forEach((m) => {
          const p = m.parentNode;
          while (m.firstChild) p?.insertBefore(m.firstChild, m);
          p?.removeChild(m);
        });
      }

      if (kind === 'highlight' && (value === 'transparent' || !value)) {
        const fragNodes = Array.from(extracted.childNodes);
        rawRange.insertNode(extracted);
        if (fragNodes.length > 0 && sel) {
          const newRange = document.createRange();
          newRange.setStartBefore(fragNodes[0]);
          newRange.setEndAfter(fragNodes[fragNodes.length - 1]);
          sel.removeAllRanges();
          sel.addRange(newRange);
          savedSelectionRef.current = newRange.cloneRange();
        }
        return;
      }

      const wrapper = document.createElement(kind === 'highlight' ? 'mark' : 'span');
      if (kind === 'highlight') {
        wrapper.setAttribute('data-inline-highlight', 'true');
        wrapper.style.backgroundColor = value;
        wrapper.style.color = 'inherit';
      } else {
        wrapper.setAttribute('data-inline-styled', 'true');
        wrapper.style.color = value;
      }
      wrapper.appendChild(extracted);
      rawRange.insertNode(wrapper);

      const newRange = document.createRange();
      newRange.selectNodeContents(wrapper);
      sel?.removeAllRanges();
      sel?.addRange(newRange);
      savedSelectionRef.current = newRange.cloneRange();
      return;
    }

    // Multi-block selection: style each text node safely without wrapping block elements
    const textNodes: Text[] = [];
    const walker = document.createTreeWalker(
      rawRange.commonAncestorContainer,
      NodeFilter.SHOW_TEXT,
      {
        acceptNode: (n) => {
          if (!n.nodeValue || !n.nodeValue.length) return NodeFilter.FILTER_SKIP;
          try {
            return rawRange.intersectsNode(n)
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

    const createdNodes: Node[] = [];
    const origStartContainer = rawRange.startContainer;
    const origStartOffset = rawRange.startOffset;
    const origEndContainer = rawRange.endContainer;
    const origEndOffset = rawRange.endOffset;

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
      if (!targetText.nodeValue) return;

      const parent = targetText.parentElement;

      if (kind === 'highlight' && (value === 'transparent' || !value)) {
        const markAncestor = parent?.closest('mark');
        if (markAncestor && editorHost.contains(markAncestor)) {
          const singleRange = document.createRange();
          singleRange.selectNodeContents(targetText);
          splitAncestorMarkAroundRange(singleRange, editorHost);
        }
        if (parent && parent.style?.backgroundColor) {
          parent.style.backgroundColor = '';
        }
        createdNodes.push(targetText);
        return;
      }

      if (kind === 'highlight') {
        if (parent && parent.tagName === 'MARK' && parent.childNodes.length === 1) {
          parent.style.backgroundColor = value;
          parent.style.color = 'inherit';
          createdNodes.push(parent);
        } else {
          const mark = document.createElement('mark');
          mark.setAttribute('data-inline-highlight', 'true');
          mark.style.backgroundColor = value;
          mark.style.color = 'inherit';
          targetText.parentNode?.insertBefore(mark, targetText);
          mark.appendChild(targetText);
          createdNodes.push(mark);
        }
      } else {
        if (
          parent &&
          parent.tagName === 'SPAN' &&
          parent.childNodes.length === 1 &&
          parent.getAttribute('data-inline-styled') === 'true'
        ) {
          parent.style.color = value;
          createdNodes.push(parent);
        } else {
          const span = document.createElement('span');
          span.setAttribute('data-inline-styled', 'true');
          span.style.color = value;
          targetText.parentNode?.insertBefore(span, targetText);
          span.appendChild(targetText);
          createdNodes.push(span);
        }
      }
    });

    if (createdNodes.length > 0 && sel) {
      const newRange = document.createRange();
      newRange.setStartBefore(createdNodes[0]);
      newRange.setEndAfter(createdNodes[createdNodes.length - 1]);
      sel.removeAllRanges();
      sel.addRange(newRange);
      savedSelectionRef.current = newRange.cloneRange();
    }
  };

  // Apply Text Color cleanly with scope, atomic undo/redo, caretAnchor preservation, and syncLinkedDocumentFlow
  const applyTextColor = (color: string, skipHistorySnapshot: boolean = false) => {
    const normalizedColor = normalizeCssColorToHex(color) || color;
    const editor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
      (document.querySelector('[data-doc-editor="true"]') as HTMLElement) ||
      document.getElementById('word-body-editable');
    if (!editor) return;

    if (!skipHistorySnapshot) {
      window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    }

    // Add to recent colors
    setRecentColors((prev) => {
      const next = [normalizedColor, ...prev.filter((c) => c.toLowerCase() !== normalizedColor.toLowerCase())].slice(0, 8);
      try {
        localStorage.setItem('office_recent_colors', JSON.stringify(next));
      } catch {}
      return next;
    });

    const allSelected = isAllDocSelected();
    let effectiveScope = allSelected ? 'wholeDoc' : textColorScope;
    if (!allSelected) {
      restoreSelection();
    }

    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);

    if (effectiveScope === 'selected' && !hasSelection) {
      effectiveScope = 'paragraph';
    }

    const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');

    if (effectiveScope === 'wholeDoc') {
      allEditors.forEach((ed) => {
        ed.style.color = normalizedColor;
        ed.querySelectorAll<HTMLElement>('*').forEach((el) => {
          if (el.tagName === 'FONT') el.removeAttribute('color');
          if (el.style && el.style.color) {
            el.style.color = '';
          }
        });
      });
      setActiveCaretTextColor(normalizedColor);
      onUpdateDoc({ textColor: normalizedColor, contentHtml: getFullDocHtml() });
    } else if (effectiveScope === 'paragraph') {
      const targetBlocks = getIntersectingBlocks(effectiveRange, allEditors);
      if (targetBlocks.length > 0) {
        targetBlocks.forEach((block) => {
          block.style.color = normalizedColor;
          block.querySelectorAll<HTMLElement>('span, font, strong, b, em, i, u, a, mark').forEach((el) => {
            if (el.tagName === 'FONT') el.removeAttribute('color');
            if (el.style && el.style.color && el.tagName !== 'MARK') {
              el.style.color = '';
            }
          });
        });
      } else {
        const firstBlock = editor.querySelector('p, h1, h2, h3, li, div') as HTMLElement | null;
        if (firstBlock) {
          firstBlock.style.color = normalizedColor;
        } else {
          editor.style.color = normalizedColor;
        }
      }
      setActiveCaretTextColor(normalizedColor);
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    } else if (hasSelection && effectiveRange) {
      try {
        applyInlineColorOrHighlightToRange(effectiveRange, 'color', normalizedColor, editor);
      } catch {
        try {
          document.execCommand('styleWithCSS', false, 'true');
          document.execCommand('foreColor', false, normalizedColor);
        } catch {}
      }
      setActiveCaretTextColor(normalizedColor);
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    }

    const activeEditor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
      editor;
    if (activeEditor) {
      activeEditor.focus({ preventScroll: true });
      if (savedSelectionRef.current && sel) {
        try {
          sel.removeAllRanges();
          sel.addRange(savedSelectionRef.current);
        } catch {}
      }
      saveCurrentSelection();
      activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    dispatchReflow();
    if (!skipHistorySnapshot) {
      setActiveDropdown(null);
    }
  };

  // Apply Highlight Color cleanly with atomic undo/redo, caretAnchor support, and syncLinkedDocumentFlow
  const applyHighlightColor = (color: string) => {
    const normalizedHighlight =
      color === 'transparent' || !color
        ? 'transparent'
        : normalizeCssColorToHex(color) || color;

    const allSelected = isAllDocSelected();
    const editor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
      (document.querySelector('[data-doc-editor="true"]') as HTMLElement) ||
      document.getElementById('word-body-editable');
    if (!editor) return;

    window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));

    if (!allSelected) {
      restoreSelection();
      editor.focus({ preventScroll: true });
      restoreSelection();
    }

    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);
    const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');

    if (normalizedHighlight === 'transparent') {
      if (allSelected) {
        allEditors.forEach((ed) => unwrapHighlightInElement(ed));
      } else if (hasSelection && effectiveRange) {
        applyInlineColorOrHighlightToRange(effectiveRange, 'highlight', 'transparent', editor);
      } else {
        // Collapsed caret: unwrap active <mark> under caret or clear marks in active block
        const startEl =
          effectiveRange?.startContainer.nodeType === 1
            ? (effectiveRange.startContainer as HTMLElement)
            : effectiveRange?.startContainer.parentElement || null;
        const activeMark = startEl?.closest('mark') as HTMLElement | null;
        if (activeMark && editor.contains(activeMark)) {
          const parent = activeMark.parentNode;
          const firstMoved = activeMark.firstChild;
          while (activeMark.firstChild) parent?.insertBefore(activeMark.firstChild, activeMark);
          parent?.removeChild(activeMark);
          if (firstMoved && sel) {
            try {
              const r = document.createRange();
              r.setStartBefore(firstMoved);
              r.collapse(true);
              sel.removeAllRanges();
              sel.addRange(r);
              savedSelectionRef.current = r.cloneRange();
            } catch {}
          }
        } else {
          const targetBlocks = getIntersectingBlocks(effectiveRange, allEditors);
          if (targetBlocks.length > 0) {
            targetBlocks.forEach((blk) => unwrapHighlightInElement(blk));
          } else {
            allEditors.forEach((ed) => unwrapHighlightInElement(ed));
          }
        }
      }
      setActiveCaretHighlightColor('transparent');
      onUpdateDoc({
        ...(allSelected ? { highlightColor: 'transparent' } : {}),
        contentHtml: getFullDocHtml(),
      });
    } else if (allSelected) {
      allEditors.forEach((ed) => {
        unwrapHighlightInElement(ed);
        ed.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote').forEach((blk) => {
          if (!blk.textContent?.trim()) return;
          const mark = document.createElement('mark');
          mark.setAttribute('data-inline-highlight', 'true');
          mark.style.backgroundColor = normalizedHighlight;
          mark.style.color = 'inherit';
          while (blk.firstChild) mark.appendChild(blk.firstChild);
          blk.appendChild(mark);
        });
      });
      setLastPickedHighlightColor(normalizedHighlight);
      setActiveCaretHighlightColor(normalizedHighlight);
      onUpdateDoc({ highlightColor: normalizedHighlight, contentHtml: getFullDocHtml() });
    } else if (hasSelection && effectiveRange) {
      try {
        applyInlineColorOrHighlightToRange(effectiveRange, 'highlight', normalizedHighlight, editor);
      } catch {
        try {
          document.execCommand('hiliteColor', false, normalizedHighlight);
        } catch {}
      }
      setLastPickedHighlightColor(normalizedHighlight);
      setActiveCaretHighlightColor(normalizedHighlight);
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    } else {
      // Collapsed caret (caretAnchor): highlight the active block or insert caret highlight anchor if block is empty
      const targetBlocks = getIntersectingBlocks(effectiveRange, allEditors);
      const blk = targetBlocks[0] || (editor.querySelector('p, h1, h2, h3, li, div') as HTMLElement | null);
      if (blk) {
        if (!blk.textContent?.trim()) {
          const mark = document.createElement('mark');
          mark.setAttribute('data-inline-highlight', 'true');
          mark.style.backgroundColor = normalizedHighlight;
          mark.style.color = 'inherit';
          const zwsp = document.createTextNode('\u200B');
          mark.appendChild(zwsp);
          blk.innerHTML = '';
          blk.appendChild(mark);
          if (sel) {
            const r = document.createRange();
            r.setStart(zwsp, 1);
            r.collapse(true);
            sel.removeAllRanges();
            sel.addRange(r);
            savedSelectionRef.current = r.cloneRange();
          }
        } else {
          unwrapHighlightInElement(blk);
          const mark = document.createElement('mark');
          mark.setAttribute('data-inline-highlight', 'true');
          mark.style.backgroundColor = normalizedHighlight;
          mark.style.color = 'inherit';
          while (blk.firstChild) mark.appendChild(blk.firstChild);
          blk.appendChild(mark);
        }
      }
      setLastPickedHighlightColor(normalizedHighlight);
      setActiveCaretHighlightColor(normalizedHighlight);
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    }

    const activeEditor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
      editor;
    if (activeEditor) {
      activeEditor.focus({ preventScroll: true });
      if (savedSelectionRef.current && sel) {
        try {
          sel.removeAllRanges();
          sel.addRange(savedSelectionRef.current);
        } catch {}
      }
      saveCurrentSelection();
      activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    dispatchReflow();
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

  // Detect active editing scope cleanly (wholeDoc / selected / paragraph)
  const detectActiveArabicScope = (): 'selected' | 'paragraph' | 'wholeDoc' => {
    if (isAllDocSelected()) return 'wholeDoc';
    const sel = window.getSelection();
    const hasLiveSel = Boolean(sel && sel.rangeCount > 0 && !sel.isCollapsed);
    const hasSavedSel = Boolean(savedSelectionRef.current && !savedSelectionRef.current.collapsed);
    return hasLiveSel || hasSavedSel ? 'selected' : 'paragraph';
  };

  const showArabicToolToast = (msg: string) => {
    setArabicToolToast(msg);
    setTimeout(() => {
      setArabicToolToast((prev) => (prev === msg ? null : prev));
    }, 2600);
  };

  // Walk Text nodes safely within the active scope without touching HTML tags, attributes, or list markers
  const transformArabicTextInScope = (
    requestedScope: 'selected' | 'paragraph' | 'wholeDoc',
    transformText: (txt: string) => string,
    options?: { clearKashidaAttrs?: boolean }
  ): { changed: boolean; scope: 'selected' | 'paragraph' | 'wholeDoc'; nodesChanged: number } => {
    const editor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
      (document.querySelector('[data-doc-editor="true"]') as HTMLElement) ||
      document.getElementById('word-body-editable');
    if (!editor) return { changed: false, scope: requestedScope, nodesChanged: 0 };

    const isSkippedNode = (node: Node): boolean => {
      const parent = node.parentElement;
      if (!parent) return false;
      if (parent.closest('script, style, noscript, [data-pdf-marker="true"], [data-list-marker="true"], [data-print-hide="true"]')) {
        return true;
      }
      return false;
    };

    const collectTextNodes = (root: HTMLElement): Text[] => {
      const nodes: Text[] = [];
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
        acceptNode: (n) => (isSkippedNode(n) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT),
      });
      let current = walker.nextNode();
      while (current) {
        nodes.push(current as Text);
        current = walker.nextNode();
      }
      return nodes;
    };

    const affectedBlocks = new Set<HTMLElement>();
    let nodesChanged = 0;

    if (requestedScope === 'wholeDoc') {
      const editors = Array.from(document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]'));
      const targets = editors.length > 0 ? editors : [editor];
      targets.forEach((ed) => {
        collectTextNodes(ed).forEach((tNode) => {
          const orig = tNode.nodeValue || '';
          const next = transformText(orig);
          if (next !== orig) {
            tNode.nodeValue = next;
            nodesChanged++;
            const blk = tNode.parentElement?.closest('p, div, li, h1, h2, h3, h4, h5, h6, blockquote, td, th') as HTMLElement | null;
            if (blk && ed.contains(blk)) affectedBlocks.add(blk);
          }
        });
        if (options?.clearKashidaAttrs) {
          ed.querySelectorAll<HTMLElement>('[data-kashida-active], [data-kashida-level], [data-kashida-applied], [data-kashida-original-text]').forEach((el) => {
            affectedBlocks.add(el);
          });
        }
      });
    } else if (requestedScope === 'selected') {
      restoreSelection();
      const sel = window.getSelection();
      const range = sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current;
      if (!range || range.collapsed) {
        return transformArabicTextInScope('paragraph', transformText, options);
      }

      const commonEl = range.commonAncestorContainer.nodeType === 1
        ? (range.commonAncestorContainer as HTMLElement)
        : range.commonAncestorContainer.parentElement;

      if (range.startContainer === range.endContainer && range.startContainer.nodeType === 3) {
        const tNode = range.startContainer as Text;
        if (!isSkippedNode(tNode)) {
          const orig = tNode.nodeValue || '';
          const before = orig.slice(0, range.startOffset);
          const middle = orig.slice(range.startOffset, range.endOffset);
          const after = orig.slice(range.endOffset);
          const nextMiddle = transformText(middle);
          if (nextMiddle !== middle) {
            tNode.nodeValue = before + nextMiddle + after;
            nodesChanged++;
            const newRange = document.createRange();
            newRange.setStart(tNode, range.startOffset);
            newRange.setEnd(tNode, range.startOffset + nextMiddle.length);
            if (sel) {
              sel.removeAllRanges();
              sel.addRange(newRange);
            }
            savedSelectionRef.current = newRange.cloneRange();
            const blk = tNode.parentElement?.closest('p, div, li, h1, h2, h3, h4, h5, h6, blockquote, td, th') as HTMLElement | null;
            if (blk) affectedBlocks.add(blk);
          }
        }
      } else if (commonEl) {
        const walker = document.createTreeWalker(commonEl, NodeFilter.SHOW_TEXT, {
          acceptNode: (n) => {
            if (isSkippedNode(n)) return NodeFilter.FILTER_REJECT;
            try {
              return range.intersectsNode(n) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT;
            } catch {
              return NodeFilter.FILTER_REJECT;
            }
          },
        });
        const list: Text[] = [];
        let cur = walker.nextNode();
        while (cur) {
          list.push(cur as Text);
          cur = walker.nextNode();
        }
        list.forEach((tNode) => {
          const orig = tNode.nodeValue || '';
          const start = tNode === range.startContainer ? range.startOffset : 0;
          const end = tNode === range.endContainer ? range.endOffset : orig.length;
          const before = orig.slice(0, start);
          const middle = orig.slice(start, end);
          const after = orig.slice(end);
          const nextMiddle = transformText(middle);
          if (nextMiddle !== middle) {
            tNode.nodeValue = before + nextMiddle + after;
            nodesChanged++;
            const blk = tNode.parentElement?.closest('p, div, li, h1, h2, h3, h4, h5, h6, blockquote, td, th') as HTMLElement | null;
            if (blk) affectedBlocks.add(blk);
          }
        });
      }
    } else {
      restoreSelection();
      const sel = window.getSelection();
      const anchorNode = sel?.anchorNode || savedSelectionRef.current?.startContainer || null;
      const anchorEl = anchorNode
        ? (anchorNode.nodeType === 1 ? (anchorNode as HTMLElement) : anchorNode.parentElement)
        : null;
      const block = anchorEl?.closest('p, div, li, h1, h2, h3, h4, h5, h6, blockquote, td, th') as HTMLElement | null;
      if (!block || !block.closest('[data-doc-editor="true"]')) {
        return transformArabicTextInScope('wholeDoc', transformText, options);
      }
      affectedBlocks.add(block);
      collectTextNodes(block).forEach((tNode) => {
        const orig = tNode.nodeValue || '';
        const next = transformText(orig);
        if (next !== orig) {
          tNode.nodeValue = next;
          nodesChanged++;
        }
      });
    }

    let kashidaAttrsRemoved = false;
    if (options?.clearKashidaAttrs) {
      affectedBlocks.forEach((blk) => {
        if (
          blk.hasAttribute('data-kashida-active') ||
          blk.hasAttribute('data-kashida-level') ||
          blk.hasAttribute('data-kashida-applied') ||
          blk.hasAttribute('data-kashida-original-text')
        ) {
          blk.removeAttribute('data-kashida-active');
          blk.removeAttribute('data-kashida-level');
          blk.removeAttribute('data-kashida-applied');
          blk.removeAttribute('data-kashida-original-text');
          kashidaAttrsRemoved = true;
        }
        blk.querySelectorAll<HTMLElement>('[data-kashida-span="true"]').forEach((sp) => {
          sp.remove();
          kashidaAttrsRemoved = true;
        });
      });
    }

    return {
      changed: nodesChanged > 0 || kashidaAttrsRemoved,
      scope: requestedScope,
      nodesChanged,
    };
  };

  const scopeLabelAr = (s: 'selected' | 'paragraph' | 'wholeDoc') =>
    s === 'selected' ? 'النص المحدد' : s === 'paragraph' ? 'الفقرة الحالية' : 'المستند بالكامل';

  const handleRemoveKashidaInScope = () => {
    const scope = detectActiveArabicScope();
    window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    const res = transformArabicTextInScope(
      scope,
      (txt) => txt.replace(new RegExp('\\u0640+', 'g'), ''),
      { clearKashidaAttrs: true }
    );
    if (res.changed) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      const activeEd =
        (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
        (document.querySelector('[data-doc-editor="true"]') as HTMLElement);
      activeEd?.dispatchEvent(new Event('input', { bubbles: true }));
      dispatchReflow();
      showArabicToolToast(`تمت إزالة الكشيدة (${scopeLabelAr(res.scope)}) ✓`);
    } else {
      showArabicToolToast(`لا توجد كشيدة في ${scopeLabelAr(res.scope)}`);
    }
  };

  const handleCleanTashkeelInScope = () => {
    const scope = detectActiveArabicScope();
    window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    const tashkeelCleanRe = new RegExp('[\\u064B-\\u065F\\u0670\\u06D6-\\u06ED]', 'g');
    const res = transformArabicTextInScope(scope, (txt) => txt.replace(tashkeelCleanRe, ''));
    if (res.changed) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      const activeEd =
        (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
        (document.querySelector('[data-doc-editor="true"]') as HTMLElement);
      activeEd?.dispatchEvent(new Event('input', { bubbles: true }));
      dispatchReflow();
      showArabicToolToast(`تم تنظيف التشكيل (${scopeLabelAr(res.scope)}) ✓`);
    } else {
      showArabicToolToast(`لا توجد حركات تشكيل في ${scopeLabelAr(res.scope)}`);
    }
  };

  const handleUnifyNumerals = (target: 'arabic' | 'western', scopeOverride?: 'selected' | 'paragraph' | 'wholeDoc') => {
    const scope = scopeOverride || arabicToolScope || detectActiveArabicScope();
    const arabicIndicMap = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
    const arIndicRe = new RegExp('[\\u0660-\\u0669]', 'g');
    const faIndicRe = new RegExp('[\\u06F0-\\u06F9]', 'g');
    window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    const res = transformArabicTextInScope(scope, (txt) => {
      if (target === 'arabic') {
        return txt
          .replace(/[0-9]/g, (d) => arabicIndicMap[d.charCodeAt(0) - 48])
          .replace(faIndicRe, (d) => arabicIndicMap[d.charCodeAt(0) - 0x06f0]);
      }
      return txt
        .replace(arIndicRe, (d) => String(d.charCodeAt(0) - 0x0660))
        .replace(faIndicRe, (d) => String(d.charCodeAt(0) - 0x06f0));
    });
    setActiveDropdown(null);
    if (res.changed) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      const activeEd =
        (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
        (document.querySelector('[data-doc-editor="true"]') as HTMLElement);
      activeEd?.dispatchEvent(new Event('input', { bubbles: true }));
      dispatchReflow();
      showArabicToolToast(
        `تم توحيد الأرقام إلى ${target === 'arabic' ? 'عربية (٠١٢٣)' : 'إنجليزية (0123)'} — ${scopeLabelAr(res.scope)} ✓`
      );
    } else {
      showArabicToolToast(`الأرقام موحّدة مسبقاً في ${scopeLabelAr(res.scope)}`);
    }
  };

  // Scan rendered A4 pages for orphan headings (e.g., ثانياً / ثالثاً / H1–H3 at page end without following body content)
  const scanOrphanHeadings = () => {
    const pages = Array.from(document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]'));
    const findings: Array<{ id: string; pageNumber: number; text: string; el: HTMLElement; reason: string }> = [];
    const ordinalPrefixes = [
      'أولاً', 'أولا', 'ثانياً', 'ثانيا', 'ثالثاً', 'ثالثا', 'رابعاً', 'رابعا',
      'خامساً', 'خامسا', 'سادساً', 'سادسا', 'سابعاً', 'سابعا', 'ثامناً', 'تاسعاً', 'عاشراً',
      'المادة', 'البند', 'الفصل', 'المبحث', 'الفرع', 'المطلب', 'تمهيد', 'مقدمة',
      'خاتمة', 'ملخص', 'النتائج', 'التوصيات', 'الوقائع', 'الأسباب', 'المنطوق',
      'القرار', 'الحكم', 'الطلبات', 'الدفوع',
    ];
    const leadPrefixRe = new RegExp('^[\\d\\u0660-\\u0669]+\\s*[-.)\\u0640:]\\s*');

    pages.forEach((pageEl, pageIdx) => {
      if (pageIdx >= pages.length - 1) return;
      const pageRect = pageEl.getBoundingClientRect();
      if (pageRect.height <= 0) return;
      const rawBlocks = Array.from(
        pageEl.querySelectorAll<HTMLElement>(':scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > h5, :scope > h6, :scope > p, :scope > div')
      ).filter((el) => {
        if (el.matches('[data-page-break="true"], .word-page-break, [data-word-shape="true"], [data-print-hide="true"]')) return false;
        const txt = (el.textContent || '').replace(/\s+/g, ' ').trim();
        return txt.length > 0;
      });
      if (rawBlocks.length === 0) return;

      const lastIdx = rawBlocks.length - 1;
      for (let i = Math.max(0, lastIdx - 1); i <= lastIdx; i++) {
        const el = rawBlocks[i];
        const txt = (el.textContent || '').replace(/\s+/g, ' ').trim();
        if (txt.length === 0 || txt.length > 130) continue;
        const strippedTxt = txt.replace(leadPrefixRe, '');
        const isHeadingTag = /^H[1-6]$/.test(el.tagName);
        const isOrdinal = ordinalPrefixes.some((kw) => strippedTxt === kw || strippedTxt.startsWith(`${kw} `) || strippedTxt.startsWith(`${kw}:`) || strippedTxt.startsWith(`${kw}：`) || strippedTxt.startsWith(`${kw}-`));
        const computed = window.getComputedStyle(el);
        const fontWeightNum = parseInt(computed.fontWeight, 10) || (computed.fontWeight === 'bold' ? 700 : 400);
        const isBoldSubhead = fontWeightNum >= 600 && txt.length <= 75 && (txt.endsWith(':') || txt.endsWith('：'));
        if (!isHeadingTag && !isOrdinal && !isBoldSubhead) continue;

        const followingBlocks = rawBlocks.slice(i + 1);
        const hasSubstantialFollow = followingBlocks.some((fb) => (fb.textContent || '').trim().length >= 28);
        const elRect = el.getBoundingClientRect();
        const distFromBottom = pageRect.bottom - elRect.bottom;
        const nearBottom = distFromBottom <= pageRect.height * 0.16;
        if (!hasSubstantialFollow || nearBottom) {
          findings.push({
            id: `orphan-${pageIdx}-${i}-${txt.slice(0, 12)}`,
            pageNumber: pageIdx + 1,
            text: txt.length > 58 ? `${txt.slice(0, 58)}…` : txt,
            el,
            reason: !hasSubstantialFollow ? 'عنوان في آخر الصفحة بدون فقرة تابعة' : 'قريب جداً من حافة أسفل الصفحة',
          });
        }
      }
    });

    setOrphanFindings(findings);
    setOrphanCheckedOnce(true);
    return findings;
  };

  const fixOrphanHeadingElements = (targets: HTMLElement[]) => {
    if (targets.length === 0) return;
    window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    targets.forEach((el) => {
      el.style.setProperty('break-before', 'page', 'important');
      el.style.setProperty('page-break-before', 'always', 'important');
      el.style.setProperty('break-after', 'avoid', 'important');
      el.setAttribute('data-orphan-fixed', 'true');
    });
    onUpdateDoc({ contentHtml: getFullDocHtml() });
    const activeEd =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement) ||
      (document.querySelector('[data-doc-editor="true"]') as HTMLElement);
    activeEd?.dispatchEvent(new Event('input', { bubbles: true }));
    dispatchReflow();
    setTimeout(() => {
      scanOrphanHeadings();
    }, 180);
    showArabicToolToast(`تم ضبط ${targets.length === 1 ? 'العنوان اليتيم' : `${targets.length} عناوين يتيمة`} ونقلها للصفحة التالية ✓`);
  };

  const handleOpenPdfParityPreview = async () => {
    setActiveDropdown(null);
    if (typeof document !== 'undefined' && document.fonts?.ready) {
      await document.fonts.ready.catch(() => {});
    }
    window.dispatchEvent(new CustomEvent('word-open-pdf-parity-preview'));
  };

  const PARAGRAPH_SHADING_SWATCHES: Array<{ hex: string; name: string }> = [
    { hex: '#f8fafc', name: 'أبيض رمادي ناعم' },
    { hex: '#eff6ff', name: 'أزرق ثلجي' },
    { hex: '#fef3c7', name: 'أصفر كريمي' },
    { hex: '#f0fdf4', name: 'أخضر نعناعي' },
    { hex: '#f5f3ff', name: 'بنفسجي هادئ' },
    { hex: '#fee2e2', name: 'وردي خفيف' },
    { hex: '#ccfbf1', name: 'فيروزي فاتح' },
    { hex: '#fae8ff', name: 'أرجواني ناعم' },
    { hex: '#fed7aa', name: 'خوخي فاتح' },
    { hex: '#e2e8f0', name: 'رمادي رسمي' },
    { hex: '#dbeafe', name: 'أزرق سماوي' },
    { hex: '#fde68a', name: 'ذهبي فاتح' },
    { hex: '#bbf7d0', name: 'أخضر ربيعي' },
    { hex: '#ddd6fe', name: 'خزامي متوسط' },
    { hex: '#fecdd3', name: 'وردي داكن' },
    { hex: '#1e3a8a', name: 'أزرق ملكي داكن' },
    { hex: '#b45309', name: 'عنبر داكن' },
    { hex: '#047857', name: 'زمردي داكن' },
    { hex: '#6d28d9', name: 'بنفسجي ملكي' },
    { hex: '#be123c', name: 'قرمزي داكن' },
  ];

  const isDarkShadeHex = (hex: string): boolean => {
    const clean = hex.replace('#', '').trim();
    if (clean.length !== 6) return false;
    const r = parseInt(clean.slice(0, 2), 16);
    const g = parseInt(clean.slice(2, 4), 16);
    const b = parseInt(clean.slice(4, 6), 16);
    if (!Number.isFinite(r) || !Number.isFinite(g) || !Number.isFinite(b)) return false;
    const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    return luminance < 0.48;
  };

  // Apply Paragraph Shading connected cleanly to multi-page editor container, atomic undo & reflow sync
  const applyParagraphShading = (color: string, skipHistorySnapshot: boolean = false) => {
    const isClear = !color || color === 'transparent';
    const normalizedColor = isClear ? 'transparent' : (normalizeCssColorToHex(color) || color);

    const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');
    const primaryEditor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement | null) ||
      (document.querySelector('[data-doc-editor="true"]') as HTMLElement | null) ||
      document.getElementById('word-body-editable');
    if (!primaryEditor && allEditors.length === 0) {
      setActiveDropdown(null);
      return;
    }

    if (!skipHistorySnapshot) {
      window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    }

    const allSelected = isAllDocSelected();
    if (!allSelected) {
      restoreSelection();
    }

    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);
    let effectiveScope: 'paragraph' | 'selected' | 'wholeDoc' = allSelected ? 'wholeDoc' : paragraphShadingScope;
    if (effectiveScope === 'selected' && !hasSelection) {
      effectiveScope = 'paragraph';
    }

    const applyToBlock = (block: HTMLElement) => {
      if (block.matches('[data-word-shape], .word-shape-wrapper, [data-word-image-wrapper], .word-image-wrapper, [data-manual]')) {
        return;
      }
      const isListOrCell = block.tagName === 'LI' || block.tagName === 'TD' || block.tagName === 'TH';
      if (isClear) {
        block.style.backgroundColor = '';
        block.removeAttribute('data-paragraph-shaded');
        if (block.getAttribute('data-shaded-pad') === '1') {
          block.style.paddingTop = '';
          block.style.paddingBottom = '';
          block.style.borderRadius = '';
          if (!isListOrCell) {
            block.style.paddingRight = '';
            block.style.paddingLeft = '';
          }
          block.removeAttribute('data-shaded-pad');
        }
        if (block.getAttribute('data-shaded-auto-text') === '1') {
          block.style.color = '';
          block.removeAttribute('data-shaded-auto-text');
        }
      } else {
        block.style.backgroundColor = normalizedColor;
        block.setAttribute('data-paragraph-shaded', 'true');
        if (!block.getAttribute('data-shaded-pad')) {
          block.setAttribute('data-shaded-pad', '1');
        }
        block.style.paddingTop = '6px';
        block.style.paddingBottom = '6px';
        block.style.borderRadius = '4px';
        if (!isListOrCell) {
          if (!block.style.paddingRight || parseFloat(block.style.paddingRight) < 10) {
            block.style.paddingRight = '10px';
          }
          if (!block.style.paddingLeft || parseFloat(block.style.paddingLeft) < 10) {
            block.style.paddingLeft = '10px';
          }
        }
        if (isDarkShadeHex(normalizedColor)) {
          if (!block.style.color || block.getAttribute('data-shaded-auto-text') === '1') {
            block.style.color = '#ffffff';
            block.setAttribute('data-shaded-auto-text', '1');
          }
        } else if (block.getAttribute('data-shaded-auto-text') === '1') {
          block.style.color = '';
          block.removeAttribute('data-shaded-auto-text');
        }
      }
    };

    const targets: HTMLElement[] = [];
    if (effectiveScope === 'wholeDoc') {
      allEditors.forEach((ed) => {
        ed.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, blockquote, li').forEach((blk) => {
          if (!blk.closest('[data-word-shape], .word-shape-wrapper')) {
            targets.push(blk);
          }
        });
      });
    } else {
      const intersecting = getIntersectingBlocks(effectiveRange, allEditors);
      if (intersecting.length > 0) {
        targets.push(...intersecting);
      } else if (effectiveRange) {
        let node: Node | null = effectiveRange.startContainer;
        while (node && !(node instanceof HTMLElement && node.hasAttribute('data-doc-editor'))) {
          if (
            node.nodeType === 1 &&
            ['P', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE', 'LI', 'TD', 'TH'].includes(
              (node as HTMLElement).tagName
            )
          ) {
            targets.push(node as HTMLElement);
            break;
          }
          node = node.parentNode;
        }
      }
      if (targets.length === 0 && primaryEditor) {
        const fallbackBlock = primaryEditor.querySelector('p, h1, h2, h3, h4, h5, h6, blockquote, li') as HTMLElement | null;
        if (fallbackBlock) targets.push(fallbackBlock);
      }
    }

    targets.forEach(applyToBlock);
    setActiveParagraphShading(normalizedColor);

    const activeEditor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement | null) ||
      primaryEditor;
    if (activeEditor) {
      activeEditor.focus({ preventScroll: true });
      if (!allSelected && savedSelectionRef.current && sel) {
        try {
          sel.removeAllRanges();
          sel.addRange(savedSelectionRef.current);
        } catch {}
      }
      saveCurrentSelection();
      onUpdateDoc({
        paragraphBgColor: isClear ? '' : normalizedColor,
        contentHtml: getFullDocHtml(),
      });
      activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    dispatchReflow();
    if (!skipHistorySnapshot) {
      setActiveDropdown(null);
    }
  };

  type WordBorderPreset = 'all' | 'box' | 'bottom' | 'top' | 'right' | 'left' | 'double_bottom' | 'top_bottom' | 'inner' | 'none';

  const BORDER_COLOR_SWATCHES: Array<{ hex: string; name: string }> = [
    { hex: '#1e3a8a', name: 'أزرق رسمي' },
    { hex: '#0f172a', name: 'أسود حبري' },
    { hex: '#2563eb', name: 'أزرق ساطع' },
    { hex: '#047857', name: 'زمردي' },
    { hex: '#b45309', name: 'عنبر ذهبي' },
    { hex: '#be123c', name: 'قرمزي' },
    { hex: '#6d28d9', name: 'بنفسجي ملكي' },
    { hex: '#64748b', name: 'رمادي هادئ' },
  ];

  const styleInlineBorderSpan = (
    span: HTMLElement,
    borderType: WordBorderPreset,
    opts: { color: string; width: number; radius: number; padX: number; padY: number }
  ) => {
    span.setAttribute('data-inline-border', 'true');
    span.setAttribute('data-border-type', borderType);
    span.style.border = '';
    span.style.borderTop = '';
    span.style.borderBottom = '';
    span.style.borderRight = '';
    span.style.borderLeft = '';
    span.style.borderRadius = '';
    span.style.padding = '';
    span.style.paddingTop = '';
    span.style.paddingBottom = '';
    span.style.paddingRight = '';
    span.style.paddingLeft = '';
    span.style.backgroundColor = '';
    span.style.letterSpacing = '0px';
    span.style.unicodeBidi = 'isolate';
    span.style.setProperty('box-decoration-break', 'clone');
    span.style.setProperty('-webkit-box-decoration-break', 'clone');
    span.style.display = 'inline';

    const edge = `${opts.width}px solid ${opts.color}`;
    const doubleEdge = `${Math.max(3, Math.round(opts.width + 2))}px double ${opts.color}`;

    if (borderType === 'box' || borderType === 'all' || borderType === 'inner') {
      span.style.border = edge;
      span.style.borderRadius = `${opts.radius}px`;
      span.style.padding = `${opts.padY}px ${opts.padX}px`;
    } else if (borderType === 'right') {
      span.style.borderRight = `${Math.max(2, opts.width + 1)}px solid ${opts.color}`;
      span.style.paddingRight = `${Math.max(4, opts.padX)}px`;
      span.style.paddingLeft = '2px';
      span.style.paddingTop = `${opts.padY}px`;
      span.style.paddingBottom = `${opts.padY}px`;
      span.style.borderRadius = opts.radius > 0 ? `0 ${opts.radius}px ${opts.radius}px 0` : '';
    } else if (borderType === 'left') {
      span.style.borderLeft = `${Math.max(2, opts.width + 1)}px solid ${opts.color}`;
      span.style.paddingLeft = `${Math.max(4, opts.padX)}px`;
      span.style.paddingRight = '2px';
      span.style.paddingTop = `${opts.padY}px`;
      span.style.paddingBottom = `${opts.padY}px`;
      span.style.borderRadius = opts.radius > 0 ? `${opts.radius}px 0 0 ${opts.radius}px` : '';
    } else if (borderType === 'bottom') {
      span.style.borderBottom = edge;
      span.style.paddingBottom = `${Math.max(1, opts.padY)}px`;
    } else if (borderType === 'double_bottom') {
      span.style.borderBottom = doubleEdge;
      span.style.paddingBottom = `${Math.max(1, opts.padY)}px`;
    } else if (borderType === 'top') {
      span.style.borderTop = edge;
      span.style.paddingTop = `${Math.max(1, opts.padY)}px`;
    } else if (borderType === 'top_bottom') {
      span.style.borderTop = edge;
      span.style.borderBottom = edge;
      span.style.paddingTop = `${opts.padY}px`;
      span.style.paddingBottom = `${opts.padY}px`;
    }
  };

  const unwrapInlineBorderSpan = (span: HTMLElement) => {
    const parent = span.parentNode;
    if (!parent) return;
    while (span.firstChild) {
      parent.insertBefore(span.firstChild, span);
    }
    parent.removeChild(span);
    parent.normalize();
  };

  const applyInlineBorderToRange = (
    rawRange: Range,
    borderType: WordBorderPreset,
    opts: { color: string; width: number; radius: number; padX: number; padY: number },
    editorHost: HTMLElement
  ) => {
    const sel = window.getSelection();
    if (borderType === 'none') {
      const toUnwrap: HTMLElement[] = [];
      if (rawRange.collapsed) {
        const anchorEl =
          rawRange.startContainer.nodeType === 1
            ? (rawRange.startContainer as HTMLElement)
            : rawRange.startContainer.parentElement;
        const enclosing = anchorEl?.closest('span[data-inline-border="true"]') as HTMLElement | null;
        if (enclosing && editorHost.contains(enclosing)) {
          toUnwrap.push(enclosing);
        }
      } else {
        editorHost.querySelectorAll<HTMLElement>('span[data-inline-border="true"]').forEach((sp) => {
          try {
            if (rawRange.intersectsNode(sp)) {
              toUnwrap.push(sp);
            }
          } catch {}
        });
      }
      toUnwrap.forEach(unwrapInlineBorderSpan);
      return;
    }

    // If collapsed inside an existing inline border span, update it in place
    if (rawRange.collapsed) {
      const anchorEl =
        rawRange.startContainer.nodeType === 1
          ? (rawRange.startContainer as HTMLElement)
          : rawRange.startContainer.parentElement;
      const enclosing = anchorEl?.closest('span[data-inline-border="true"]') as HTMLElement | null;
      if (enclosing && editorHost.contains(enclosing)) {
        styleInlineBorderSpan(enclosing, borderType, opts);
      }
      return;
    }

    // Detect single-block vs multi-block selection
    const BLOCK_TAGS = new Set(['P', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'DIV', 'LI', 'TD', 'TH', 'BLOCKQUOTE', 'PRE']);
    const startBlock = (
      rawRange.startContainer.nodeType === 1
        ? (rawRange.startContainer as HTMLElement)
        : rawRange.startContainer.parentElement
    )?.closest('p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote, pre');
    const endBlock = (
      rawRange.endContainer.nodeType === 1
        ? (rawRange.endContainer as HTMLElement)
        : rawRange.endContainer.parentElement
    )?.closest('p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote, pre');

    const isSameBlock = startBlock && endBlock && startBlock === endBlock;
    if (isSameBlock) {
      const ancestorEl =
        rawRange.commonAncestorContainer.nodeType === 1
          ? (rawRange.commonAncestorContainer as HTMLElement)
          : rawRange.commonAncestorContainer.parentElement;
      const existingSpan = ancestorEl?.closest('span[data-inline-border="true"]') as HTMLElement | null;
      if (
        existingSpan &&
        editorHost.contains(existingSpan) &&
        (existingSpan.textContent || '').trim() === rawRange.toString().trim()
      ) {
        styleInlineBorderSpan(existingSpan, borderType, opts);
        const nr = document.createRange();
        nr.selectNodeContents(existingSpan);
        sel?.removeAllRanges();
        sel?.addRange(nr);
        savedSelectionRef.current = nr.cloneRange();
        return;
      }

      const frag = rawRange.extractContents();
      // Remove any inner nested inline border wrappers to avoid double borders
      frag.querySelectorAll?.('span[data-inline-border="true"]').forEach((inner) => {
        unwrapInlineBorderSpan(inner as HTMLElement);
      });
      const wrap = document.createElement('span');
      styleInlineBorderSpan(wrap, borderType, opts);
      wrap.appendChild(frag);
      rawRange.insertNode(wrap);

      const nr = document.createRange();
      nr.selectNodeContents(wrap);
      sel?.removeAllRanges();
      sel?.addRange(nr);
      savedSelectionRef.current = nr.cloneRange();
      return;
    }

    // Multi-block safe wrapping: wrap only text nodes inside each block without breaking block structure
    const textNodes: Text[] = [];
    const walker = document.createTreeWalker(
      rawRange.commonAncestorContainer,
      NodeFilter.SHOW_TEXT,
      {
        acceptNode: (n) => {
          if (!n.nodeValue || !n.nodeValue.length) return NodeFilter.FILTER_SKIP;
          const pEl = n.parentElement;
          if (!pEl || pEl.closest('[data-word-shape], .word-shape-wrapper')) return NodeFilter.FILTER_SKIP;
          try {
            return rawRange.intersectsNode(n) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
          } catch {
            return NodeFilter.FILTER_SKIP;
          }
        },
      }
    );
    let cur: Text | null;
    while ((cur = walker.nextNode() as Text | null)) {
      if (cur.parentElement && !BLOCK_TAGS.has(cur.parentElement.tagName) || cur.nodeValue?.trim()) {
        textNodes.push(cur);
      }
    }

    const origStartC = rawRange.startContainer;
    const origStartO = rawRange.startOffset;
    const origEndC = rawRange.endContainer;
    const origEndO = rawRange.endOffset;
    const created: HTMLElement[] = [];

    textNodes.forEach((tn) => {
      const len = tn.nodeValue?.length || 0;
      if (len === 0) return;
      const sOff = tn === origStartC ? origStartO : 0;
      const eOff = tn === origEndC ? origEndO : len;
      if (eOff <= sOff) return;
      let target = tn;
      if (eOff < target.length) target.splitText(eOff);
      if (sOff > 0) target = target.splitText(sOff);
      if (!target.nodeValue) return;
      const existing = target.parentElement?.closest('span[data-inline-border="true"]') as HTMLElement | null;
      if (existing && editorHost.contains(existing) && existing.childNodes.length === 1) {
        styleInlineBorderSpan(existing, borderType, opts);
        created.push(existing);
      } else {
        const wrap = document.createElement('span');
        styleInlineBorderSpan(wrap, borderType, opts);
        target.parentNode?.insertBefore(wrap, target);
        wrap.appendChild(target);
        created.push(wrap);
      }
    });

    if (created.length > 0 && sel) {
      try {
        const nr = document.createRange();
        nr.setStartBefore(created[0]);
        nr.setEndAfter(created[created.length - 1]);
        sel.removeAllRanges();
        sel.addRange(nr);
        savedSelectionRef.current = nr.cloneRange();
      } catch {}
    }
  };

  // Apply Paragraph or Inline Span Border connected cleanly to editor, atomic undo, Preview & PDF
  const applyParagraphBorder = (
    borderType: WordBorderPreset,
    override?: {
      color?: string;
      width?: number;
      radius?: number;
      padX?: number;
      padY?: number;
      skipHistorySnapshot?: boolean;
      keepOpen?: boolean;
      scope?: 'inline' | 'paragraph' | 'wholeDoc';
    }
  ) => {
    const color = override?.color ?? borderColor;
    const width = override?.width ?? borderWidth;
    const radius = override?.radius ?? borderRadius;
    const padX = override?.padX ?? inlineBorderPadX;
    const padY = override?.padY ?? inlineBorderPadY;
    const skipHistorySnapshot = Boolean(override?.skipHistorySnapshot);

    const allEditors = document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]');
    const primaryEditor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement | null) ||
      (document.querySelector('[data-doc-editor="true"]') as HTMLElement | null) ||
      document.getElementById('word-body-editable');
    if (!primaryEditor && allEditors.length === 0) {
      if (!override?.keepOpen) setActiveDropdown(null);
      return;
    }

    if (!skipHistorySnapshot) {
      window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    }

    const allSelected = isAllDocSelected();
    if (!allSelected) {
      restoreSelection();
    }

    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);
    const anchorNode = effectiveRange?.startContainer || null;
    const anchorEl = anchorNode ? (anchorNode.nodeType === 1 ? (anchorNode as HTMLElement) : anchorNode.parentElement) : null;
    const insideInlineBorder = Boolean(anchorEl?.closest('span[data-inline-border="true"]'));

    let effectiveScope: 'inline' | 'paragraph' | 'wholeDoc' = override?.scope ?? (allSelected ? 'wholeDoc' : borderScope);
    if (effectiveScope === 'inline' && !hasSelection && !insideInlineBorder) {
      effectiveScope = 'paragraph';
    }

    const clearBlockBorder = (blk: HTMLElement) => {
      blk.style.border = '';
      blk.style.borderTop = '';
      blk.style.borderBottom = '';
      blk.style.borderRight = '';
      blk.style.borderLeft = '';
      blk.style.borderRadius = '';
      blk.removeAttribute('data-border-type');
      if (blk.getAttribute('data-border-pad') === '1') {
        const isListOrCell = blk.tagName === 'LI' || blk.tagName === 'TD' || blk.tagName === 'TH';
        blk.style.paddingTop = '';
        blk.style.paddingBottom = '';
        if (!isListOrCell) {
          blk.style.paddingRight = '';
          blk.style.paddingLeft = '';
        }
        blk.removeAttribute('data-border-pad');
      }
      if (blk.getAttribute('data-border-auto-bg') === '1') {
        blk.style.backgroundColor = '';
        blk.removeAttribute('data-border-auto-bg');
      }
    };

    const styleBlockBorder = (blk: HTMLElement, idx: number, total: number) => {
      if (blk.matches('[data-word-shape], .word-shape-wrapper, [data-word-image-wrapper], .word-image-wrapper, [data-manual]')) {
        return;
      }
      clearBlockBorder(blk);
      if (borderType === 'none') return;

      const edge = `${width}px solid ${color}`;
      const doubleEdge = `${Math.max(3, Math.round(width + 2))}px double ${color}`;
      const isListOrCell = blk.tagName === 'LI' || blk.tagName === 'TD' || blk.tagName === 'TH';

      blk.setAttribute('data-border-type', borderType);
      blk.setAttribute('data-border-pad', '1');

      if (borderType === 'all' || borderType === 'box') {
        blk.style.border = edge;
        blk.style.borderRadius = `${radius}px`;
        blk.style.paddingTop = '6px';
        blk.style.paddingBottom = '6px';
        if (!isListOrCell) {
          blk.style.paddingRight = '10px';
          blk.style.paddingLeft = '10px';
        }
      } else if (borderType === 'bottom') {
        blk.style.borderBottom = edge;
        blk.style.paddingBottom = '5px';
      } else if (borderType === 'double_bottom') {
        blk.style.borderBottom = doubleEdge;
        blk.style.paddingBottom = '5px';
      } else if (borderType === 'top') {
        blk.style.borderTop = edge;
        blk.style.paddingTop = '5px';
      } else if (borderType === 'top_bottom') {
        blk.style.borderTop = edge;
        blk.style.borderBottom = edge;
        blk.style.paddingTop = '5px';
        blk.style.paddingBottom = '5px';
      } else if (borderType === 'right') {
        blk.style.borderRight = `${Math.max(3, width + 1.5)}px solid ${color}`;
        blk.style.paddingRight = '12px';
        blk.style.paddingTop = '4px';
        blk.style.paddingBottom = '4px';
        blk.style.borderRadius = radius > 0 ? `0 ${radius}px ${radius}px 0` : '';
        if (!blk.style.backgroundColor) {
          blk.style.backgroundColor = 'rgba(239, 246, 255, 0.5)';
          blk.setAttribute('data-border-auto-bg', '1');
        }
      } else if (borderType === 'left') {
        blk.style.borderLeft = `${Math.max(3, width + 1.5)}px solid ${color}`;
        blk.style.paddingLeft = '12px';
        blk.style.paddingTop = '4px';
        blk.style.paddingBottom = '4px';
        blk.style.borderRadius = radius > 0 ? `${radius}px 0 0 ${radius}px` : '';
      } else if (borderType === 'inner') {
        if (idx < total - 1 || total === 1) {
          blk.style.borderBottom = edge;
          blk.style.paddingBottom = '5px';
        }
      }
    };

    if (effectiveScope === 'inline' && effectiveRange && primaryEditor) {
      const hostEditor = (anchorEl?.closest('[data-doc-editor="true"]') as HTMLElement | null) || primaryEditor;
      applyInlineBorderToRange(
        effectiveRange,
        borderType,
        { color, width, radius, padX, padY },
        hostEditor
      );
    } else {
      const targets: HTMLElement[] = [];
      if (effectiveScope === 'wholeDoc') {
        allEditors.forEach((ed) => {
          if (borderType === 'none') {
            ed.querySelectorAll<HTMLElement>('span[data-inline-border="true"]').forEach(unwrapInlineBorderSpan);
          }
          ed.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, blockquote, li').forEach((blk) => {
            if (!blk.closest('[data-word-shape], .word-shape-wrapper')) {
              targets.push(blk);
            }
          });
        });
      } else {
        const intersecting = getIntersectingBlocks(effectiveRange, allEditors);
        if (intersecting.length > 0) {
          targets.push(...intersecting);
        } else if (anchorEl) {
          const blk = anchorEl.closest('p, h1, h2, h3, h4, h5, h6, blockquote, li, td, th') as HTMLElement | null;
          if (blk) targets.push(blk);
        }
        if (targets.length === 0 && primaryEditor) {
          const fallbackBlock = primaryEditor.querySelector('p, h1, h2, h3, h4, h5, h6, blockquote, li') as HTMLElement | null;
          if (fallbackBlock) targets.push(fallbackBlock);
        }
      }
      targets.forEach((blk, idx) => styleBlockBorder(blk, idx, targets.length));
    }

    setActiveBorderType(borderType);

    const activeEditor =
      (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement | null) ||
      primaryEditor;
    if (activeEditor) {
      activeEditor.focus({ preventScroll: true });
      if (!allSelected && savedSelectionRef.current && sel) {
        try {
          sel.removeAllRanges();
          sel.addRange(savedSelectionRef.current);
        } catch {}
      }
      saveCurrentSelection();
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    dispatchReflow();
    if (!override?.keepOpen && !skipHistorySnapshot) {
      setActiveDropdown(null);
    }
  };



  // Apply Heading Style
  const applyHeadingStyle = (tag: 'h1' | 'h2' | 'h3' | 'p' | 'blockquote' | 'callout') => {
    if (typeof window !== 'undefined') {
      window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    }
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
    if (typeof window !== 'undefined') {
      window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    }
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
    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    dispatchReflow();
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
      data-word-home-grid="true"
      className="flex flex-col gap-1.5 w-full text-slate-800 text-[11.5px] py-0.5"
      dir="rtl"
      onMouseDown={(e) => {
        const t = e.target as HTMLElement;
        if (t.closest('button') && !t.closest('input, select, textarea, label')) {
          handleBtnMouseDown(e);
        }
      }}
    >
      {/* السطر الأول: الأساسية أولاً (الحافظة ثم الخط والحجم والأنماط الأساسية) ثم التشكيل ومعرض الخطوط */}
      <div className="ribbon-scroll-row gap-1.5 px-1">
      {/* ================= 1. الحافظة (CLIPBOARD GROUP) ================= */}
      <div data-home-unwrap="true" className="flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
        {/* Paste */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => onExecCommand('paste')}
          className="flex items-center gap-1.5 px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs"
          title="لصق المحتوى من الحافظة (Ctrl+V)"
        >
          <Clipboard className="w-4 h-4 text-sky-700 shrink-0" />
          <span>لصق</span>
        </button>

        {/* Copy */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => onExecCommand('copy')}
          className="flex items-center gap-1.5 px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs"
          title="نسخ النص المحدد (Ctrl+C)"
        >
          <Copy className="w-4 h-4 text-slate-700 shrink-0" />
          <span>نسخ</span>
        </button>

        {/* Cut */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => onExecCommand('cut')}
          className="flex items-center gap-1.5 px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs"
          title="قص النص المحدد (Ctrl+X)"
        >
          <Scissors className="w-4 h-4 text-slate-700 shrink-0" />
          <span>قص</span>
        </button>

        <div className="w-px h-4 bg-sky-300/55 mx-0.5 shrink-0" />

        {/* Format Painter */}
        <button
          type="button"
          onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
          onMouseDown={handleBtnMouseDown}
          onClick={onToggleFormatPainter}
          className={`flex items-center gap-1.5 px-2.5 h-[36px] rounded-lg border text-[11.5px] font-semibold transition cursor-pointer shrink-0 shadow-2xs ${
            formatPainterMode === 'locked'
              ? 'bg-gradient-to-b from-amber-200 via-orange-200 to-amber-300 text-amber-950 border-amber-500 font-bold ring-2 ring-amber-400/50 animate-pulse'
              : formatPainterMode === 'once'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
          }`}
          title="نسخ التنسيق: ضغطة واحدة للتطبيق مرة واحدة، أو ضغطة مزدوجة للقفل المستمر حتى ESC (Format Painter)"
        >
          <Paintbrush className="w-4 h-4 text-amber-600 shrink-0" />
          <span>نسخ التنسيق</span>
          {formatPainterMode === 'locked' && (
            <span className="px-1 py-0.5 rounded bg-amber-600 text-white font-mono text-[9px] leading-none">مقفول</span>
          )}
        </button>
        {formatPainterMode !== 'off' && (
          <button
            type="button"
            onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
            onMouseDown={handleBtnMouseDown}
            onClick={onApplyFormatPainter}
            className="px-2.5 h-[36px] bg-gradient-to-b from-amber-200 to-orange-200 hover:from-amber-300 hover:to-orange-300 text-amber-950 border border-amber-400 rounded-lg text-[11.5px] font-bold shrink-0 cursor-pointer shadow-2xs"
            title="تطبيق التنسيق المنسوخ على التحديد الحالي"
          >
            تطبيق ✓
          </button>
        )}

        <div className="w-px h-4 bg-sky-300/55 mx-0.5 shrink-0" />

        {/* Clear All Formatting */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={handleClearFormatting}
          className="flex items-center gap-1.5 px-2.5 h-[36px] bg-[#eef3f9] hover:bg-rose-50 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs"
          title="مسح كافة تنسيقات النص المحدد والعودة للوضع الافتراضي"
        >
          <Eraser className="w-4 h-4 text-rose-500 shrink-0" />
          <span>مسح التنسيق</span>
        </button>
      </div>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* ================= 2. الخط والطباعة (FONT & TYPOGRAPHY GROUP) ================= */}
      <div data-home-unwrap="true" className="flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-1 shrink-0">
        
        {/* Font Family Selector Custom Trigger Button */}
        <div data-home-unwrap="true" className="relative inline-flex items-center gap-1 shrink-0">
          <button
            type="button"
            onClick={(e) => toggleDropdown('fontFamily', e)}
            className={`home-ribbon-trigger flex items-center justify-between gap-1.5 px-2.5 h-[36px] rounded-lg border text-[11.5px] font-semibold transition shadow-2xs cursor-pointer ${
              activeDropdown === 'fontFamily'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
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

              {/* Footer: Custom Fonts Import / Manage + Quick Gallery Button */}
              <div className="p-1.5 border-t border-slate-200/60 bg-slate-50/80 dark:bg-slate-800/80 flex flex-col gap-1.5 shrink-0">
                <div className="grid grid-cols-2 gap-1">
                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      handleFontHoverEnd();
                      setActiveDropdown(null);
                      setCustomFontsModalState({ open: true, mode: 'add' });
                    }}
                    className="px-1.5 py-1 rounded bg-indigo-600 hover:bg-indigo-700 text-white text-[9.5px] font-bold flex items-center justify-center gap-1 transition cursor-pointer"
                  >
                    <Plus className="w-2.5 h-2.5 shrink-0" />
                    <span>إضافة خط مخصص</span>
                  </button>
                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      handleFontHoverEnd();
                      setActiveDropdown(null);
                      setCustomFontsModalState({ open: true, mode: 'manage' });
                    }}
                    className="px-1.5 py-1 rounded bg-white hover:bg-slate-100 text-slate-800 border border-slate-300 text-[9.5px] font-bold flex items-center justify-center gap-1 transition cursor-pointer"
                  >
                    <Settings className="w-2.5 h-2.5 shrink-0" />
                    <span>إدارة الخطوط المثبتة ({customFonts.length})</span>
                  </button>
                </div>
                <div className="flex items-center justify-between">
                  <span className="text-[9.5px] text-slate-500 truncate max-w-[140px]">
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
            </div>
          )}

        </div>

        <div className="w-px h-4 bg-sky-300/55 shrink-0" />

        {/* Font Size & Steppers */}
        <div data-home-unwrap="true" className="flex items-center gap-1 relative shrink-0">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('fontSize', e)}
            className={`flex items-center gap-1.5 px-2.5 h-[36px] border rounded-lg text-[11.5px] font-semibold transition cursor-pointer home-ribbon-trigger shrink-0 shadow-2xs ${
              activeDropdown === 'fontSize'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
            }`}
            title="حجم الخط ونطاق التطبيق"
          >
            <Type className="w-4 h-4 text-sky-700 shrink-0" />
            <span>الحجم: {activeCaretFontSize || docState.fontSize || 14}</span>
            <ChevronDown className={`w-3 h-3 text-slate-500 shrink-0 transition-transform ${activeDropdown === 'fontSize' ? 'rotate-180' : ''}`} />
          </button>

          {/* Font Size Popover (Portal + Fixed + 4-Edge Viewport Collision Detection) */}
          {activeDropdown === 'fontSize' && typeof document !== 'undefined' &&
            createPortal(
              <div
                ref={portalPopoverRef}
                dir="rtl"
                data-print-hide="true"
                onMouseDown={(e) => e.preventDefault()}
                style={{
                  ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                  left: portalCoords.left,
                  maxHeight: portalCoords.maxHeight,
                  overflowY: 'auto',
                }}
                className="fixed bg-white dark:bg-slate-900 rounded-xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 p-3 z-[99999] w-[min(304px,calc(100vw-16px))] space-y-2.5 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
              >
                {/* Header */}
                <div className="flex items-center justify-between gap-2 pb-1.5 border-b border-slate-200 dark:border-slate-700">
                  <div className="flex items-center gap-1.5 min-w-0">
                    <Type className="w-3.5 h-3.5 text-sky-600 shrink-0" />
                    <span className="font-bold text-slate-900 dark:text-slate-100 text-[11.5px] whitespace-nowrap">
                      حجم الخط (8–72)
                    </span>
                  </div>
                  <span className="text-[11px] font-bold font-mono text-sky-800 dark:text-sky-300 bg-sky-50 dark:bg-sky-950/50 px-2 py-0.5 rounded-md border border-sky-200 dark:border-sky-800 whitespace-nowrap shrink-0">
                    {activeCaretFontSize || docState.fontSize || 14} pt
                  </span>
                </div>

                {/* Scope Selector */}
                <div className="space-y-1">
                  <div className="text-[10px] font-bold text-slate-500 dark:text-slate-400 px-1">
                    نطاق تطبيق الحجم:
                  </div>
                  <div className="grid grid-cols-3 gap-1 bg-slate-100 dark:bg-slate-800 p-1 rounded-lg text-[10.5px] font-bold">
                    <button
                      type="button"
                      onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onClick={() => setFontSizeScope('selected')}
                      className={`py-1 rounded-md text-center whitespace-nowrap transition cursor-pointer ${
                        fontSizeScope === 'selected' ? 'bg-blue-600 text-white shadow-2xs' : 'text-slate-700 dark:text-slate-300 hover:text-blue-700'
                      }`}
                    >
                      المحدد
                    </button>
                    <button
                      type="button"
                      onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onClick={() => setFontSizeScope('paragraph')}
                      className={`py-1 rounded-md text-center whitespace-nowrap transition cursor-pointer ${
                        fontSizeScope === 'paragraph' ? 'bg-blue-600 text-white shadow-2xs' : 'text-slate-700 dark:text-slate-300 hover:text-blue-700'
                      }`}
                    >
                      الفقرة
                    </button>
                    <button
                      type="button"
                      onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onClick={() => setFontSizeScope('wholeDoc')}
                      className={`py-1 rounded-md text-center whitespace-nowrap transition cursor-pointer ${
                        fontSizeScope === 'wholeDoc' ? 'bg-blue-600 text-white shadow-2xs' : 'text-slate-700 dark:text-slate-300 hover:text-blue-700'
                      }`}
                    >
                      الكل
                    </button>
                  </div>
                </div>

                {/* Quick Control Toolbar (Direct input + -1 / +1 steppers) */}
                <div className="flex items-center justify-between gap-1.5 p-2 bg-slate-50 dark:bg-slate-800/80 rounded-lg border border-slate-200 dark:border-slate-700">
                  <span className="text-[11px] font-bold text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    تعديل سريع:
                  </span>
                  <div className="flex items-center gap-1">
                    <button
                      type="button"
                      onMouseDown={(e) => { e.preventDefault(); }}
                      onClick={() => stepFontSize(-1)}
                      className="w-7 h-7 flex items-center justify-center rounded-md border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 hover:bg-slate-100 text-slate-800 dark:text-slate-100 text-[12px] font-bold transition cursor-pointer active:scale-95"
                      title="إنقاص الحجم بمقدار 1 (-1)"
                    >
                      -1
                    </button>
                    <input
                      type="number"
                      min={8}
                      max={72}
                      step={1}
                      value={activeCaretFontSize || docState.fontSize || 14}
                      onChange={(e) => {
                        const val = parseInt(e.target.value, 10);
                        if (!Number.isNaN(val)) {
                          const clamped = Math.max(8, Math.min(72, val));
                          applyFontSize(clamped, fontSizeScope, false);
                        }
                      }}
                      className="w-13 text-center font-mono text-[11.5px] font-bold border border-slate-300 dark:border-slate-600 rounded-md px-1 py-1 bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 shrink-0"
                    />
                    <button
                      type="button"
                      onMouseDown={(e) => { e.preventDefault(); }}
                      onClick={() => stepFontSize(1)}
                      className="w-7 h-7 flex items-center justify-center rounded-md border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 hover:bg-slate-100 text-slate-800 dark:text-slate-100 text-[12px] font-bold transition cursor-pointer active:scale-95"
                      title="زيادة الحجم بمقدار 1 (+1)"
                    >
                      +1
                    </button>
                  </div>
                </div>

                {/* Full 8-72 Individual Sizes Grid (65 sizes) with Smooth Internal Scroll */}
                <div className="space-y-1">
                  <div className="text-[10px] font-bold text-slate-500 dark:text-slate-400 px-1">
                    جميع الأحجام بالتدرج الفردي (8 إلى 72):
                  </div>
                  <div className="max-h-[180px] overflow-y-auto p-1.5 bg-slate-50 dark:bg-slate-800/60 rounded-lg border border-slate-200 dark:border-slate-700 grid grid-cols-5 gap-1.5">
                    {ALL_FONT_SIZES.map((sz) => {
                      const currentSize = activeCaretFontSize || docState.fontSize || 14;
                      const isSelected = currentSize === sz;
                      return (
                        <button
                          key={sz}
                          type="button"
                          onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                          onClick={() => applyFontSize(sz, fontSizeScope, true)}
                          className={`h-8 rounded-md text-[11px] font-semibold transition cursor-pointer flex items-center justify-center ${
                            isSelected
                              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400 font-bold shadow-2xs scale-105 z-10'
                              : 'bg-white dark:bg-slate-900 hover:bg-sky-50 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 border border-slate-200/80 dark:border-slate-700'
                          }`}
                          title={`حجم الخط ${sz}pt`}
                        >
                          {sz}
                        </button>
                      );
                    })}
                  </div>
                </div>
              </div>,
              document.body
            )}

          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => changeFontSize(2)}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs"
            title="تكبير حجم الخط (A+)"
          >
            <span>تكبير +A</span>
          </button>
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => changeFontSize(-2)}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs"
            title="تصغير حجم الخط (A-)"
          >
            <span>تصغير -A</span>
          </button>
        </div>

        <div className="w-px h-4 bg-sky-300/55 shrink-0" />

        {/* Character Formatting Buttons: Primary (Bold, Italic, Underline, Text Color, Highlight) then Secondary (Font Weight, Effects, Strikethrough, Super/Sub, Tashkeel, Font Gallery) */}
        <div data-home-unwrap="true" className="flex items-center gap-1 shrink-0">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={handleBoldToggle}
            className={`px-2.5 h-[36px] rounded-lg border flex items-center justify-center gap-1.5 text-[11.5px] transition cursor-pointer shrink-0 shadow-2xs ${
              Number(activeCaretFontWeight) >= 600
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
            }`}
            title={`عريض / تبديل السماكة (Ctrl+B) • الحالي: ${getWeightLabel(activeCaretFontWeight)} (${activeCaretFontWeight})`}
          >
            <Bold className="w-4 h-4 shrink-0" />
            <span>عريض</span>
          </button>

          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => handleFormat('italic')}
            className={`px-2.5 h-[36px] rounded-lg border flex items-center justify-center gap-1.5 text-[11.5px] transition cursor-pointer shrink-0 shadow-2xs ${
              docState.isItalic
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
            }`}
            title="مائل (Ctrl+I)"
          >
            <Italic className="w-4 h-4 shrink-0" />
            <span>مائل</span>
          </button>

          {/* Underline with styles dropdown */}
          <div className="relative inline-flex items-center gap-0.5 shrink-0">
            <button
              type="button"
              onMouseDown={handleBtnMouseDown}
              onClick={() => handleFormat('underline')}
              className={`px-2.5 h-[36px] rounded-lg border flex items-center justify-center gap-1.5 text-[11.5px] transition cursor-pointer shrink-0 shadow-2xs ${
                docState.isUnderline
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800 font-semibold'
              }`}
              title="تسطير (Ctrl+U)"
            >
              <Underline className="w-4 h-4 shrink-0" />
              <span>تسطير</span>
            </button>
            <button
              type="button"
              data-ribbon-chevron-btn="true"
              onClick={(e) => toggleDropdown('underlineStyles', e)}
              className={`px-1.5 h-[36px] rounded-lg border home-ribbon-trigger transition cursor-pointer flex items-center justify-center shrink-0 shadow-2xs ${
                activeDropdown === 'underlineStyles'
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-700'
              }`}
              title="خيارات وأنماط التسطير"
            >
              <ChevronDown className="w-3 h-3 shrink-0" />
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

          {/* Text Color Picker Trigger */}
          <div className="relative inline-flex items-center shrink-0">
            <div className="flex items-center gap-0.5 shrink-0">
              <button
                type="button"
                onMouseDown={handleBtnMouseDown}
                onClick={() => applyTextColor(activeCaretTextColor || docState.textColor || '#000000')}
                className="px-2.5 h-[36px] flex items-center justify-center gap-1.5 bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs"
                title={`تطبيق اللون الحالي (${activeCaretTextColor || docState.textColor || '#000000'})`}
              >
                <span className="flex flex-col items-center justify-center leading-none">
                  <span
                    className="font-black text-[12px] leading-none"
                    style={{ color: activeCaretTextColor || docState.textColor || '#000000' }}
                  >
                    A
                  </span>
                  <span
                    className="w-3.5 h-1 rounded-xs mt-0.5 block border border-slate-300/60"
                    style={{ backgroundColor: activeCaretTextColor || docState.textColor || '#000000' }}
                  />
                </span>
                <span>لون النص</span>
              </button>
              <button
                type="button"
                data-ribbon-chevron-btn="true"
                onMouseDown={handleBtnMouseDown}
                onClick={(e) => toggleDropdown('textColor', e)}
                className={`px-1.5 h-[36px] rounded-lg border home-ribbon-trigger transition cursor-pointer flex items-center justify-center shrink-0 shadow-2xs ${
                  activeDropdown === 'textColor'
                    ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                    : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-700'
                }`}
                title="لوحة ألوان النص"
              >
                <ChevronDown className={`w-3 h-3 shrink-0 transition-transform ${activeDropdown === 'textColor' ? 'rotate-180' : ''}`} />
              </button>
            </div>

            {/* Text Color Popover (Portal + Fixed + 4-Edge Viewport Collision Detection) */}
            {activeDropdown === 'textColor' && typeof document !== 'undefined' &&
              createPortal(
                <div
                  ref={portalPopoverRef}
                  dir="rtl"
                  data-print-hide="true"
                  onMouseDown={(e) => {
                    if (!(e.target as HTMLElement).closest('input[type="color"]')) {
                      e.preventDefault();
                    }
                  }}
                  style={{
                    ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                    left: portalCoords.left,
                    maxHeight: portalCoords.maxHeight,
                    overflowY: 'auto',
                  }}
                  className="fixed bg-white dark:bg-slate-900 rounded-xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 p-3 z-[99999] w-[min(308px,calc(100vw-16px))] space-y-2.5 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
                >
                  <div className="flex items-center justify-between gap-2 pb-2 border-b border-slate-200 dark:border-slate-700">
                    <div className="flex items-center gap-1.5 min-w-0">
                      <Palette className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                      <span className="font-bold text-slate-900 dark:text-slate-100 text-[12px] whitespace-nowrap">
                        ألوان النص
                      </span>
                    </div>
                    <button
                      type="button"
                      onMouseDown={(e) => e.preventDefault()}
                      onClick={() => customColorInputRef.current?.click()}
                      className="text-[10.5px] bg-blue-50 hover:bg-blue-100 text-blue-800 border border-blue-200 font-bold px-2 py-0.5 rounded-md whitespace-nowrap shrink-0 cursor-pointer transition"
                      title="فتح لوحة الألوان المتكاملة لاختيار أي درجة لونية"
                    >
                      لوحة متكاملة
                    </button>
                  </div>

                  {/* Scope Selector */}
                  <div className="flex items-center justify-between gap-2 bg-slate-100 dark:bg-slate-800 p-1 rounded-lg text-[10.5px] font-bold">
                    <span className="text-slate-700 dark:text-slate-200 px-1.5 whitespace-nowrap shrink-0">النطاق:</span>
                    <div className="grid grid-cols-3 gap-1 flex-1">
                      <button
                        type="button"
                        onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onClick={() => setTextColorScope('selected')}
                        className={`py-1 px-1.5 rounded-md text-center whitespace-nowrap transition cursor-pointer ${
                          textColorScope === 'selected'
                            ? 'bg-blue-600 text-white shadow-2xs'
                            : 'text-slate-700 dark:text-slate-200 hover:bg-white/70'
                        }`}
                      >
                        المحدد
                      </button>
                      <button
                        type="button"
                        onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onClick={() => setTextColorScope('paragraph')}
                        className={`py-1 px-1.5 rounded-md text-center whitespace-nowrap transition cursor-pointer ${
                          textColorScope === 'paragraph'
                            ? 'bg-blue-600 text-white shadow-2xs'
                            : 'text-slate-700 dark:text-slate-200 hover:bg-white/70'
                        }`}
                      >
                        الفقرة
                      </button>
                      <button
                        type="button"
                        onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onClick={() => setTextColorScope('wholeDoc')}
                        className={`py-1 px-1.5 rounded-md text-center whitespace-nowrap transition cursor-pointer ${
                          textColorScope === 'wholeDoc'
                            ? 'bg-blue-600 text-white shadow-2xs'
                            : 'text-slate-700 dark:text-slate-200 hover:bg-white/70'
                        }`}
                      >
                        المستند
                      </button>
                    </div>
                  </div>

                  {/* Expanded Standard Colors Grid (Primary + Secondary Shades) */}
                  <div className="space-y-1.5">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[10.5px] font-bold text-slate-700 dark:text-slate-200 whitespace-nowrap">
                        الألوان القياسية:
                      </span>
                      <span className="text-[10px] font-mono font-bold text-slate-500 uppercase">
                        {activeCaretTextColor || docState.textColor || '#000000'}
                      </span>
                    </div>
                    <div className="grid grid-cols-7 gap-1.5 p-1.5 bg-slate-50 dark:bg-slate-800/70 rounded-lg border border-slate-200 dark:border-slate-700">
                      {STANDARD_TEXT_COLORS.map((item) => {
                        const activeHex = (activeCaretTextColor || docState.textColor || '#000000').toLowerCase();
                        const isSelected = activeHex === item.hex.toLowerCase();
                        const lightSwatch = isLightSwatchHex(item.hex);
                        return (
                          <button
                            key={item.hex}
                            type="button"
                            onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                            onClick={() => applyTextColor(item.hex)}
                            className={`w-full aspect-square rounded-md border transition hover:scale-110 flex items-center justify-center cursor-pointer ${
                              isSelected
                                ? 'ring-2 ring-blue-600 ring-offset-1 border-white shadow-sm scale-105 z-10'
                                : 'border-slate-300 dark:border-slate-600 hover:border-slate-400'
                            }`}
                            style={{ backgroundColor: item.hex }}
                            title={`${item.name} (${item.hex})`}
                          >
                            {isSelected && (
                              <Check className={`w-3.5 h-3.5 stroke-[2.75] ${lightSwatch ? 'text-slate-900' : 'text-white'}`} />
                            )}
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  {/* Custom Color Picker Row (Cleanly Aligned, Zero Crowding) */}
                  <div className="pt-2 border-t border-slate-200 dark:border-slate-700 flex items-center justify-between gap-2">
                    <span className="text-[11px] font-bold text-slate-800 dark:text-slate-100 whitespace-nowrap">
                      لون مخصص:
                    </span>
                    <div className="flex items-center gap-2 shrink-0">
                      <span className="text-[10.5px] font-mono font-bold px-2 py-0.5 rounded bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 border border-slate-200 dark:border-slate-700 uppercase">
                        {activeCaretTextColor || docState.textColor || '#000000'}
                      </span>
                      <input
                        ref={customColorInputRef}
                        type="color"
                        value={
                          /^#[0-9a-f]{6}$/i.test(activeCaretTextColor || docState.textColor || '')
                            ? (activeCaretTextColor || docState.textColor || '#000000')
                            : '#000000'
                        }
                        onPointerDown={() => {
                          saveCurrentSelection();
                        }}
                        onChange={(e) => {
                          const isFirstSnapshot = !colorInputAtomicPreparedRef.current;
                          colorInputAtomicPreparedRef.current = true;
                          applyTextColor(e.target.value, !isFirstSnapshot);
                        }}
                        onBlur={() => {
                          colorInputAtomicPreparedRef.current = false;
                        }}
                        className="w-9 h-7 rounded-md cursor-pointer border border-slate-300 dark:border-slate-600 p-0.5 bg-white shrink-0"
                        title="اختر أي لون مخصص"
                      />
                    </div>
                  </div>
                </div>,
                document.body
              )}
          </div>

          {/* Highlight Color Trigger 🖍️ */}
          <div className="relative inline-flex items-center shrink-0">
            <div className="flex items-center gap-0.5 shrink-0">
              <button
                type="button"
                onMouseDown={handleBtnMouseDown}
                onClick={() => applyHighlightColor(lastPickedHighlightColor || '#fef08a')}
                className="px-2.5 h-[36px] flex items-center gap-1.5 bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs"
                title={`تمييز النص (${lastPickedHighlightColor || '#fef08a'})`}
              >
                <span className="flex flex-col items-center justify-center leading-none">
                  <Highlighter className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                  <span
                    className="w-3.5 h-1 rounded-xs mt-0.5 block border border-slate-300/60"
                    style={{
                      backgroundColor:
                        activeCaretHighlightColor && activeCaretHighlightColor !== 'transparent'
                          ? activeCaretHighlightColor
                          : lastPickedHighlightColor || '#fef08a',
                    }}
                  />
                </span>
                <span>تمييز</span>
              </button>
              <button
                type="button"
                data-ribbon-chevron-btn="true"
                onMouseDown={handleBtnMouseDown}
                onClick={(e) => toggleDropdown('highlight', e)}
                className={`px-1.5 h-[36px] rounded-lg border home-ribbon-trigger transition cursor-pointer flex items-center justify-center shrink-0 shadow-2xs ${
                  activeDropdown === 'highlight'
                    ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                    : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-700'
                }`}
                title="ألوان تمييز النص (15 لوناً)"
              >
                <ChevronDown className={`w-3 h-3 shrink-0 transition-transform ${activeDropdown === 'highlight' ? 'rotate-180' : ''}`} />
              </button>
            </div>

            {/* Highlight Color Popover (Portal + Fixed + 4-Edge Viewport Collision Detection) */}
            {activeDropdown === 'highlight' && typeof document !== 'undefined' &&
              createPortal(
                <div
                  ref={portalPopoverRef}
                  dir="rtl"
                  data-print-hide="true"
                  onMouseDown={(e) => e.preventDefault()}
                  style={{
                    ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                    left: portalCoords.left,
                    maxHeight: portalCoords.maxHeight,
                    overflowY: 'auto',
                  }}
                  className="fixed bg-white dark:bg-slate-900 rounded-xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 p-3 z-[99999] w-[min(276px,calc(100vw-16px))] space-y-2.5 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
                >
                  <div className="flex items-center justify-between gap-2 pb-1.5 border-b border-slate-200 dark:border-slate-700">
                    <div className="flex items-center gap-1.5 min-w-0">
                      <Highlighter className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                      <span className="font-bold text-slate-900 dark:text-slate-100 text-[11.5px] whitespace-nowrap">
                        ألوان تمييز النص (Highlighter)
                      </span>
                    </div>
                  </div>

                  {/* Balanced Multi-Row Highlight Swatch Grid (5 x 3 = 15 colors) */}
                  <div className="grid grid-cols-5 gap-2 p-2 bg-slate-50 dark:bg-slate-800/70 rounded-lg border border-slate-200 dark:border-slate-700">
                    {HIGHLIGHT_COLORS.map((item) => {
                      const activeHighlight = (activeCaretHighlightColor || 'transparent').toLowerCase();
                      const isSelected = activeHighlight === item.hex.toLowerCase();
                      return (
                        <button
                          key={item.hex}
                          type="button"
                          onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                          onClick={() => applyHighlightColor(item.hex)}
                          style={{ backgroundColor: item.hex }}
                          className={`h-8 rounded-md border transition hover:scale-105 flex items-center justify-center cursor-pointer ${
                            isSelected
                              ? 'ring-2 ring-amber-600 ring-offset-1 border-white shadow-sm scale-105 z-10'
                              : 'border-slate-300 dark:border-slate-600 hover:border-slate-500'
                          }`}
                          title={item.name}
                        >
                          {isSelected && (
                            <Check className="w-4 h-4 text-slate-900 stroke-[2.75]" />
                          )}
                        </button>
                      );
                    })}
                  </div>

                  {/* Standalone Clear Highlight Row */}
                  <div className="pt-1 border-t border-slate-200 dark:border-slate-700">
                    <button
                      type="button"
                      onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onClick={() => applyHighlightColor('transparent')}
                      className={`w-full py-1.5 px-2.5 rounded-lg border font-bold text-[11.5px] flex items-center justify-center gap-1.5 transition cursor-pointer whitespace-nowrap ${
                        activeCaretHighlightColor === 'transparent'
                          ? 'bg-rose-50 border-rose-300 text-rose-700'
                          : 'bg-slate-100 hover:bg-slate-200 border-slate-200 text-slate-800'
                      }`}
                    >
                      <span>بلا لون تمييز</span>
                      <span aria-hidden="true">✕</span>
                    </button>
                  </div>
                </div>,
                document.body
              )}
          </div>

          <div className="w-px h-4 bg-sky-300/55 shrink-0" />

          {/* Secondary Typography: Granular Font Weight / Thickness Dropdown (سماكة الخط) */}
          <div className="relative inline-flex items-center gap-1 shrink-0">
            <button
              type="button"
              onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
              onMouseDown={handleBtnMouseDown}
              onClick={(e) => toggleDropdown('fontWeight', e)}
              className={`px-2.5 h-[36px] rounded-lg border flex items-center gap-1.5 text-[11.5px] font-semibold home-ribbon-trigger transition cursor-pointer shrink-0 shadow-2xs whitespace-nowrap ${
                activeDropdown === 'fontWeight'
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
              }`}
              title="تنويع وتغيير سماكة الخط للفقرة والنص المحدد"
            >
              <span>السماكة ({activeCaretFontWeight})</span>
              <ChevronDown className={`w-3 h-3 shrink-0 transition-transform ${activeDropdown === 'fontWeight' ? 'rotate-180' : ''}`} />
            </button>

            {/* Font Weight Popover (Portal + Fixed + 4-Edge Viewport Collision Detection) */}
            {activeDropdown === 'fontWeight' && typeof document !== 'undefined' &&
              createPortal(
                <div
                  ref={portalPopoverRef}
                  dir="rtl"
                  data-print-hide="true"
                  onPointerDown={(e) => {
                    const targetEl = e.target as HTMLElement | null;
                    saveCurrentSelection();
                    if (!targetEl || targetEl.tagName !== 'INPUT') {
                      e.preventDefault();
                    }
                    e.stopPropagation();
                  }}
                  onMouseDown={(e) => {
                    const targetEl = e.target as HTMLElement | null;
                    if (!targetEl || targetEl.tagName !== 'INPUT') {
                      e.preventDefault();
                    }
                    e.stopPropagation();
                  }}
                  style={{
                    ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                    left: portalCoords.left,
                    maxHeight: portalCoords.maxHeight,
                    overflowY: 'auto',
                  }}
                  className="fixed bg-white dark:bg-slate-900 rounded-xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 p-3 z-[99999] w-[min(324px,calc(100vw-16px))] space-y-2.5 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
                >
                  <div className="flex items-center justify-between gap-2 border-b border-slate-200 dark:border-slate-700 pb-2">
                    <span className="font-bold text-slate-900 dark:text-slate-100 text-[12px] whitespace-nowrap">
                      سماكة ووزن الخط
                    </span>
                    <span className="text-[11px] font-bold text-blue-800 dark:text-blue-300 bg-blue-50 dark:bg-blue-950/50 px-2 py-0.5 rounded-md border border-blue-200 dark:border-blue-800 whitespace-nowrap shrink-0">
                      {getWeightLabel(activeCaretFontWeight)} ({activeCaretFontWeight})
                    </span>
                  </div>

                  {/* Scope Selector */}
                  <div className="grid grid-cols-3 gap-1 bg-slate-100 dark:bg-slate-800 p-1 rounded-lg text-[10.5px] font-bold">
                    <button
                      type="button"
                      onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onClick={() => setFontWeightScope('selected')}
                      className={`py-1 rounded-md text-center whitespace-nowrap transition cursor-pointer ${
                        fontWeightScope === 'selected' ? 'bg-blue-600 text-white shadow-2xs' : 'text-slate-700 dark:text-slate-300 hover:text-blue-700'
                      }`}
                    >
                      المحدد
                    </button>
                    <button
                      type="button"
                      onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onClick={() => setFontWeightScope('paragraph')}
                      className={`py-1 rounded-md text-center whitespace-nowrap transition cursor-pointer ${
                        fontWeightScope === 'paragraph' ? 'bg-blue-600 text-white shadow-2xs' : 'text-slate-700 dark:text-slate-300 hover:text-blue-700'
                      }`}
                    >
                      الفقرة
                    </button>
                    <button
                      type="button"
                      onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onClick={() => setFontWeightScope('wholeDoc')}
                      className={`py-1 rounded-md text-center whitespace-nowrap transition cursor-pointer ${
                        fontWeightScope === 'wholeDoc' ? 'bg-blue-600 text-white shadow-2xs' : 'text-slate-700 dark:text-slate-300 hover:text-blue-700'
                      }`}
                    >
                      المستند
                    </button>
                  </div>

                  {/* Fine Granular Weight Slider & Numeric Stepper (300 - 900) */}
                  <div className="bg-slate-50 dark:bg-slate-800/80 border border-slate-200 dark:border-slate-700 rounded-lg p-2.5 space-y-2">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-bold text-slate-700 dark:text-slate-200 whitespace-nowrap">
                        تدرج رقمي دقيق (300–900):
                      </span>
                      <input
                        type="number"
                        min={300}
                        max={900}
                        step={50}
                        value={parseInt(activeCaretFontWeight, 10) || 400}
                        onPointerDown={() => saveCurrentSelection()}
                        onChange={(e) => {
                          const val = parseInt(e.target.value, 10);
                          if (!Number.isNaN(val)) {
                            applyRealFontWeight(String(Math.max(300, Math.min(900, val))), fontWeightScope);
                          }
                        }}
                        className="w-16 text-center font-mono text-[11px] font-bold border border-slate-300 dark:border-slate-600 rounded-md px-1.5 py-0.5 bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 shrink-0"
                      />
                    </div>
                    <input
                      type="range"
                      min={300}
                      max={900}
                      step={50}
                      value={parseInt(activeCaretFontWeight, 10) || 400}
                      onPointerDown={() => {
                        saveCurrentSelection();
                        if (!weightAtomicPreparedRef.current) {
                          window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
                          weightAtomicPreparedRef.current = true;
                        }
                        weightSliderDraggingRef.current = true;
                      }}
                      onChange={(e) =>
                        applyRealFontWeight(e.target.value, fontWeightScope, {
                          skipHistorySnapshot: true,
                          isDragging: true,
                        })
                      }
                      onPointerUp={commitPendingWeightDrag}
                      onTouchEnd={commitPendingWeightDrag}
                      onPointerCancel={commitPendingWeightDrag}
                      onBlur={commitPendingWeightDrag}
                      className="w-full h-2 accent-blue-600 cursor-pointer"
                    />
                    <div className="grid grid-cols-3 gap-1.5">
                      <button
                        type="button"
                        onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onMouseDown={handleBtnMouseDown}
                        onClick={() => stepFontWeight(-1)}
                        className="py-1.5 px-1.5 rounded-lg border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 hover:bg-slate-100 text-slate-800 dark:text-slate-100 text-[11px] font-bold whitespace-nowrap transition cursor-pointer active:scale-95"
                        title="تقليل سماكة الخط (أرفع −)"
                      >
                        أرفع −
                      </button>
                      <button
                        type="button"
                        onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onMouseDown={handleBtnMouseDown}
                        onClick={() => stepFontWeight(1)}
                        className="py-1.5 px-1.5 rounded-lg border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 hover:bg-slate-100 text-slate-800 dark:text-slate-100 text-[11px] font-bold whitespace-nowrap transition cursor-pointer active:scale-95"
                        title="زيادة سماكة الخط (أسمك +)"
                      >
                        أسمك +
                      </button>
                      <button
                        type="button"
                        onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onMouseDown={handleBtnMouseDown}
                        onClick={() => applyRealFontWeight('400', fontWeightScope)}
                        className="py-1.5 px-1.5 rounded-lg border border-slate-300 dark:border-slate-600 bg-slate-100 dark:bg-slate-800 hover:bg-amber-50 hover:border-amber-300 text-slate-700 dark:text-slate-200 text-[11px] font-bold whitespace-nowrap transition cursor-pointer active:scale-95"
                        title="إعادة ضبط سماكة الخط إلى الوزن العادي (400)"
                      >
                        إعادة ضبط
                      </button>
                    </div>
                  </div>

                  {/* Preset Weight List with Live Preview and Non-wrapping Row Layout */}
                  <div className="space-y-1 max-h-[180px] overflow-y-auto p-1 bg-slate-50 dark:bg-slate-800/70 rounded-lg border border-slate-200 dark:border-slate-700">
                    {FONT_WEIGHT_OPTIONS.map((w) => {
                      const isSelected = normalizeWeightValue(activeCaretFontWeight) === w.value;
                      const ws = getWeightStyles(w.value);
                      return (
                        <button
                          key={w.value}
                          type="button"
                          onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                          onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                          onClick={() => {
                            applyRealFontWeight(w.value, fontWeightScope);
                            setActiveDropdown(null);
                          }}
                          className={`w-full px-3 py-1.5 rounded-lg flex items-center justify-between gap-2 border transition cursor-pointer whitespace-nowrap ${
                            isSelected
                              ? 'bg-gradient-to-b from-amber-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                              : 'bg-white dark:bg-slate-900 hover:bg-sky-50 dark:hover:bg-slate-800 border-slate-200 dark:border-slate-700 text-slate-800 dark:text-slate-100'
                          }`}
                        >
                          <div className="flex items-center gap-2 min-w-0">
                            {isSelected ? (
                              <Check className="w-3.5 h-3.5 text-amber-700 shrink-0 stroke-[2.5]" />
                            ) : (
                              <span className="w-3.5 h-3.5 shrink-0 inline-block" />
                            )}
                            <span
                              className="text-[12px] whitespace-nowrap"
                              style={{
                                fontFamily: activeCaretFontFamily || docState.fontFamily || "'Amiri', serif",
                                fontWeight: ws.fontWeight,
                                fontVariationSettings: ws.fontVariationSettings,
                                WebkitTextStroke: ws.webkitTextStroke || undefined,
                                paintOrder: ws.paintOrder || undefined,
                              }}
                            >
                              {w.label}
                            </span>
                          </div>
                          <span className="text-[10.5px] font-mono font-bold text-slate-600 dark:text-slate-300 bg-slate-100 dark:bg-slate-800 px-2 py-0.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap shrink-0">
                            {w.badge}
                          </span>
                        </button>
                      );
                    })}
                  </div>
                </div>,
                document.body
              )}
          </div>

          {/* Text Effects Menu Trigger ✨ */}
          <div className="relative inline-flex items-center shrink-0">
            <button
              type="button"
              onClick={(e) => toggleDropdown('textEffects', e)}
              className={`flex items-center gap-1.5 px-2.5 h-[36px] rounded-lg border text-[11.5px] font-semibold home-ribbon-trigger transition cursor-pointer shrink-0 shadow-2xs ${
                activeDropdown === 'textEffects'
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
              }`}
              title="تأثيرات النصوص البصرية (توهج، ظل، تدرج)"
            >
              <Sparkles className="w-4 h-4 text-indigo-600 shrink-0" />
              <span>تأثيرات</span>
              <ChevronDown className={`w-3 h-3 text-slate-500 shrink-0 transition-transform ${activeDropdown === 'textEffects' ? 'rotate-180' : ''}`} />
            </button>

            {/* Text Effects Popover (Portal + Fixed + 4-Edge Viewport Collision Detection) */}
            {activeDropdown === 'textEffects' && typeof document !== 'undefined' &&
              createPortal(
                <div
                  ref={portalPopoverRef}
                  dir="rtl"
                  data-print-hide="true"
                  onMouseDown={(e) => e.preventDefault()}
                  style={{
                    ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                    left: portalCoords.left,
                    maxHeight: portalCoords.maxHeight,
                    overflowY: 'auto',
                  }}
                  className="fixed bg-white dark:bg-slate-900 rounded-xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 p-3 z-[99999] w-[min(280px,calc(100vw-16px))] space-y-2 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
                >
                  <div className="font-bold text-slate-900 dark:text-slate-100 text-[11.5px] pb-1.5 border-b border-slate-200 dark:border-slate-700 flex items-center justify-between">
                    <span className="whitespace-nowrap">تأثيرات وتنسيقات النصوص:</span>
                    <Sparkles className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
                  </div>
                  <div className="space-y-1 max-h-[220px] overflow-y-auto p-0.5">
                    {textEffectsList.map((eff) => (
                      <button
                        key={eff.id}
                        type="button"
                        onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onClick={() => {
                          applyTextEffect(eff.style);
                          setActiveDropdown(null);
                        }}
                        className="w-full text-right p-2 hover:bg-sky-50 dark:hover:bg-slate-800 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-lg flex items-center justify-between transition cursor-pointer"
                      >
                        <span className="text-slate-800 dark:text-slate-100 font-semibold text-[11.5px]">{eff.name}</span>
                        <span style={{ ...parseInlineCss(eff.style) }} className="text-xs px-1.5 py-0.5 rounded">أبجد</span>
                      </button>
                    ))}
                  </div>
                </div>,
                document.body
              )}
          </div>

          {/* Strikethrough */}
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => handleFormat('strikeThrough')}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer flex items-center justify-center gap-1.5 shrink-0 shadow-2xs"
            title="يتوسطه خط (Strikethrough)"
          >
            <Strikethrough className="w-4 h-4 shrink-0" />
            <span>يتوسطه خط</span>
          </button>

          {/* Superscript X^2 */}
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => handleFormat('superscript')}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer flex items-center justify-center gap-1.5 shrink-0 shadow-2xs"
            title="مرتفع (Superscript - X²)"
          >
            <Superscript className="w-4 h-4 shrink-0" />
            <span>مرتفع</span>
          </button>

          {/* Subscript X2 */}
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => handleFormat('subscript')}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer flex items-center justify-center gap-1.5 shrink-0 shadow-2xs"
            title="منخفض (Subscript - X₂)"
          >
            <Subscript className="w-4 h-4 shrink-0" />
            <span>منخفض</span>
          </button>
        </div>

      </div>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* ================= 3. التشكيل العربي ومعرض الخطوط (TASHKEEL & GALLERY) ================= */}
      <div className="relative inline-flex items-center shrink-0">
        <button
          type="button"
          onClick={(e) => toggleDropdown('tashkeel', e)}
          className={`flex items-center gap-1.5 px-2.5 h-[36px] border rounded-lg text-[11.5px] font-semibold home-ribbon-trigger shadow-2xs transition cursor-pointer shrink-0 ${
            activeDropdown === 'tashkeel'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
          }`}
          title="التشكيل والحركات العربية (فتحة، ضمة، كسرة، شدة، كشيدة)"
        >
          <span className="font-serif font-black text-amber-700 text-sm">َ ً ُ ّ</span>
          <span>التشكيل</span>
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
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

      {/* Quick Font Gallery Visual Button */}
      <button
        type="button"
        onClick={onOpenFontGallery}
        className="px-2.5 h-[36px] rounded-lg bg-[#eef3f9] hover:bg-amber-50 border border-slate-300/80 text-amber-800 text-[11.5px] font-semibold inline-flex items-center gap-1.5 transition cursor-pointer shrink-0 shadow-2xs"
        title="معرض الخطوط العربية 🎨"
      >
        <Sparkles className="w-4 h-4 text-amber-600 shrink-0" />
        <span>معرض الخطوط</span>
      </button>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* Arabic Quick Cleanup & Numeral Unification (Row 1 — الأساسية أولاً) */}
      <div data-home-unwrap="true" className="flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
        <button
          type="button"
          onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
          onMouseDown={handleBtnMouseDown}
          onClick={handleRemoveKashidaInScope}
          className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-rose-50 hover:border-rose-300 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs whitespace-nowrap"
          title="إزالة أحرف الكشيدة والتطويل (ـ) من النطاق النشط (المحدد / الفقرة / المستند)"
        >
          <span>إزالة الكشيدة</span>
        </button>

        <button
          type="button"
          onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
          onMouseDown={handleBtnMouseDown}
          onClick={handleCleanTashkeelInScope}
          className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-amber-50 hover:border-amber-300 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs whitespace-nowrap"
          title="تنظيف وإزالة حركات التشكيل فقط مع الحفاظ على النص والتنسيق"
        >
          <span>تنظيف التشكيل</span>
        </button>

        <div className="relative inline-flex items-center shrink-0">
          <button
            type="button"
            onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('numeralUnify', e)}
            className={`flex items-center gap-1 px-2.5 h-[36px] rounded-lg border text-[11.5px] font-semibold home-ribbon-trigger transition cursor-pointer shrink-0 shadow-2xs whitespace-nowrap ${
              activeDropdown === 'numeralUnify'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
            }`}
            title="توحيد الأرقام (عربية ٠١٢٣ أو إنجليزية 0123) مع الحفاظ على ترقيم البنود والمبالغ"
          >
            <Hash className="w-3.5 h-3.5 text-sky-700 shrink-0" />
            <span>توحيد الأرقام</span>
            <ChevronDown className={`w-3 h-3 shrink-0 transition-transform ${activeDropdown === 'numeralUnify' ? 'rotate-180' : ''}`} />
          </button>

          {activeDropdown === 'numeralUnify' && typeof document !== 'undefined' &&
            createPortal(
              <div
                ref={portalPopoverRef}
                dir="rtl"
                data-print-hide="true"
                onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); e.stopPropagation(); }}
                onMouseDown={(e) => { e.preventDefault(); e.stopPropagation(); }}
                style={{
                  ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                  left: portalCoords.left,
                  maxHeight: portalCoords.maxHeight,
                  overflowY: 'auto',
                }}
                className="fixed bg-white dark:bg-slate-900 rounded-xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 p-3 z-[99999] w-[min(280px,calc(100vw-16px))] space-y-2.5 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
              >
                <div className="font-bold text-slate-900 dark:text-slate-100 text-[12px] pb-1.5 border-b border-slate-200 dark:border-slate-700 flex items-center justify-between">
                  <span>توحيد الأرقام</span>
                  <span className="text-[10px] text-sky-700 bg-sky-50 px-1.5 py-0.5 rounded border border-sky-200">يحفظ المبالغ والبنود</span>
                </div>

                {/* Scope selector */}
                <div className="grid grid-cols-3 gap-1 bg-slate-100 dark:bg-slate-800 p-1 rounded-lg text-[10.5px] font-bold">
                  {(['selected', 'paragraph', 'wholeDoc'] as const).map((sc) => (
                    <button
                      key={sc}
                      type="button"
                      onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onMouseDown={handleBtnMouseDown}
                      onClick={() => setArabicToolScope(sc)}
                      className={`py-1 rounded-md text-center whitespace-nowrap transition cursor-pointer ${
                        arabicToolScope === sc ? 'bg-blue-600 text-white shadow-2xs' : 'text-slate-700 dark:text-slate-300 hover:text-blue-700'
                      }`}
                    >
                      {sc === 'selected' ? 'المحدد' : sc === 'paragraph' ? 'الفقرة' : 'المستند'}
                    </button>
                  ))}
                </div>

                <div className="grid grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => handleUnifyNumerals('arabic', arabicToolScope)}
                    className="py-2 px-2 rounded-lg border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-900 font-bold text-[11.5px] flex flex-col items-center gap-0.5 transition cursor-pointer"
                  >
                    <span>أرقام عربية</span>
                    <span className="font-mono text-[11px] opacity-85">٠١٢٣٤٥٦٧٨٩</span>
                  </button>
                  <button
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => handleUnifyNumerals('western', arabicToolScope)}
                    className="py-2 px-2 rounded-lg border border-sky-300 bg-sky-50 hover:bg-sky-100 text-sky-900 font-bold text-[11.5px] flex flex-col items-center gap-0.5 transition cursor-pointer"
                  >
                    <span>أرقام إنجليزية</span>
                    <span className="font-mono text-[11px] opacity-85">0123456789</span>
                  </button>
                </div>
              </div>,
              document.body
            )}
        </div>

        {arabicToolToast && (
          <span className="px-2 py-1 rounded-md bg-emerald-50 border border-emerald-300 text-emerald-900 text-[10.5px] font-bold whitespace-nowrap shrink-0">
            {arabicToolToast}
          </span>
        )}
      </div>

      </div>

      {/* السطر الثاني: الأساسية ثانياً (المحاذاة، التباعد الموحد، كشيدة عربي) ثم القوائم والتنسيقات */}
      <div className="ribbon-scroll-row gap-1.5 px-1">
      {/* ================= 4. الفقرة والمحاذاة (PARAGRAPH & ALIGNMENT GROUP) ================= */}
      <div data-home-unwrap="true" className="flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
        {/* Professional Smart Alignment, Unified Spacing Dropdown & Arabic Kashida Toolbar (MS Word Style) */}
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
          afterAlignSlot={
            <button
              type="button"
              onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
              onMouseDown={handleBtnMouseDown}
              onClick={(e) => toggleDropdown('spacing', e)}
              aria-expanded={activeDropdown === 'spacing'}
              aria-haspopup="dialog"
              className={`home-ribbon-trigger px-2.5 h-[36px] rounded-lg border flex items-center gap-1.5 text-[11.5px] font-semibold transition cursor-pointer whitespace-nowrap shrink-0 shadow-2xs ${
                activeDropdown === 'spacing' ||
                showAdvancedSpacingSheet ||
                activeCaretLetterSpacing.value !== 0 ||
                activeCaretWordSpacing.value !== 0 ||
                activeCaretLineSpacing !== 1.15 ||
                activeCaretParagraphSpacingAfter !== 6 ||
                activeCaretParagraphSpacingBefore !== 0
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                  : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
              }`}
              title="التباعد الموحد (الحروف، السطور، الفقرات والإعدادات المتقدمة)"
            >
              <ArrowUpDown className="w-4 h-4 text-sky-700 shrink-0" />
              <span>التباعد</span>
              <span className="font-mono text-[9.5px] bg-white/80 px-1 rounded border border-sky-200 text-sky-800">
                {activeCaretLineSpacing}
              </span>
              <ChevronDown
                className={`w-3 h-3 text-slate-500 shrink-0 transition-transform duration-150 ${
                  activeDropdown === 'spacing' ? 'rotate-180 text-amber-700' : ''
                }`}
              />
            </button>
          }
        />

        <div className="w-px h-4 bg-sky-300/55 mx-0.5 shrink-0" />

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
          className={`px-2.5 h-[36px] rounded-lg border flex items-center gap-1.5 text-[11.5px] font-semibold transition cursor-pointer shrink-0 shadow-2xs ${
            activeDirection === 'ltr'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
          }`}
          title={`اتجاه النص: ${activeDirection === 'ltr' ? 'يسار ليمين (LTR)' : 'يمين ليسار (RTL)'}`}
        >
          <ArrowRightLeft className="w-4 h-4 text-sky-700 shrink-0" />
          <span>اتجاه: {activeDirection === 'ltr' ? 'LTR' : 'RTL'}</span>
        </button>

        {/* Orphan Heading Checker (فحص العناوين اليتيمة) */}
        <div className="relative inline-flex items-center shrink-0">
          <button
            type="button"
            onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => {
              const findings = scanOrphanHeadings();
              if (activeDropdown === 'orphanCheck') {
                setActiveDropdown(null);
              } else {
                toggleDropdown('orphanCheck', e);
                if (findings.length === 0) {
                  showArabicToolToast('لا توجد عناوين يتيمة في نهاية الصفحات ✓');
                }
              }
            }}
            className={`flex items-center gap-1.5 px-2.5 h-[36px] rounded-lg border text-[11.5px] font-semibold home-ribbon-trigger transition cursor-pointer shrink-0 shadow-2xs whitespace-nowrap ${
              activeDropdown === 'orphanCheck'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : orphanCheckedOnce && orphanFindings.length > 0
                ? 'bg-amber-50 hover:bg-amber-100 border-amber-400 text-amber-950'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
            }`}
            title="فحص وضبط العناوين الفرعية اليتيمة (مثل ثانياً/ثالثاً) في نهاية صفحات A4"
          >
            <AlertTriangle className={`w-4 h-4 shrink-0 ${orphanCheckedOnce && orphanFindings.length > 0 ? 'text-amber-600' : 'text-sky-700'}`} />
            <span>فحص العناوين اليتيمة</span>
            {orphanCheckedOnce && orphanFindings.length > 0 && (
              <span className="px-1.5 py-0.5 rounded-full bg-amber-500 text-white text-[9.5px] font-mono font-bold leading-none">
                {orphanFindings.length}
              </span>
            )}
          </button>

          {activeDropdown === 'orphanCheck' && typeof document !== 'undefined' &&
            createPortal(
              <div
                ref={portalPopoverRef}
                dir="rtl"
                data-print-hide="true"
                onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); e.stopPropagation(); }}
                onMouseDown={(e) => { e.preventDefault(); e.stopPropagation(); }}
                style={{
                  ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                  left: portalCoords.left,
                  maxHeight: portalCoords.maxHeight,
                  overflowY: 'auto',
                }}
                className="fixed bg-white dark:bg-slate-900 rounded-xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-amber-300/95 p-3 z-[99999] w-[min(328px,calc(100vw-16px))] space-y-2.5 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-amber-950/10 text-right select-none"
              >
                <div className="flex items-center justify-between gap-2 pb-1.5 border-b border-slate-200 dark:border-slate-700">
                  <span className="font-bold text-slate-900 dark:text-slate-100 text-[12px]">
                    فحص العناوين اليتيمة
                  </span>
                  <div className="flex items-center gap-1">
                    <button
                      type="button"
                      onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onMouseDown={handleBtnMouseDown}
                      onClick={() => scanOrphanHeadings()}
                      className="px-2 py-0.5 rounded bg-slate-100 hover:bg-slate-200 text-slate-700 text-[10.5px] font-bold cursor-pointer"
                    >
                      إعادة الفحص
                    </button>
                    <button
                      type="button"
                      onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onClick={() => setActiveDropdown(null)}
                      className="p-0.5 rounded hover:bg-slate-100 text-slate-500 cursor-pointer"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>

                {orphanFindings.length === 0 ? (
                  <div className="py-4 text-center space-y-1">
                    <div className="text-emerald-700 font-bold text-[12px]">لا توجد عناوين يتيمة حالياً ✓</div>
                    <div className="text-[10.5px] text-slate-500">جميع العناوين الفرعية متبوعة بمحتوى مناسب داخل صفحات A4.</div>
                  </div>
                ) : (
                  <>
                    <div className="space-y-1.5 max-h-[210px] overflow-y-auto">
                      {orphanFindings.map((item) => (
                        <div
                          key={item.id}
                          className="p-2 rounded-lg border border-amber-200 bg-amber-50/70 space-y-1"
                        >
                          <div className="flex items-center justify-between gap-2">
                            <span className="font-bold text-amber-950 text-[11px] truncate">{item.text}</span>
                            <span className="text-[10px] font-bold text-amber-800 bg-white px-1.5 py-0.5 rounded border border-amber-200 shrink-0">
                              صفحة {item.pageNumber}
                            </span>
                          </div>
                          <div className="text-[10px] text-slate-600">{item.reason}</div>
                          <div className="flex items-center gap-1.5 pt-0.5">
                            <button
                              type="button"
                              onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                              onMouseDown={handleBtnMouseDown}
                              onClick={() => {
                                item.el.scrollIntoView({ behavior: 'smooth', block: 'center' });
                                const prevOutline = item.el.style.outline;
                                item.el.style.outline = '2px solid #f59e0b';
                                setTimeout(() => { item.el.style.outline = prevOutline; }, 1600);
                              }}
                              className="px-2 py-1 rounded bg-white border border-slate-300 hover:bg-slate-50 text-slate-800 text-[10.5px] font-bold cursor-pointer"
                            >
                              انتقال
                            </button>
                            <button
                              type="button"
                              onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                              onMouseDown={handleBtnMouseDown}
                              onClick={() => fixOrphanHeadingElements([item.el])}
                              className="px-2 py-1 rounded bg-blue-600 hover:bg-blue-700 text-white text-[10.5px] font-bold cursor-pointer"
                            >
                              نقل للصفحة التالية
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                    <button
                      type="button"
                      onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onMouseDown={handleBtnMouseDown}
                      onClick={() => fixOrphanHeadingElements(orphanFindings.map((f) => f.el))}
                      className="w-full py-2 rounded-lg bg-gradient-to-b from-amber-500 to-orange-500 hover:from-amber-600 hover:to-orange-600 text-white font-bold text-[11.5px] cursor-pointer shadow-2xs"
                    >
                      ضبط الكل تلقائياً ({orphanFindings.length})
                    </button>
                  </>
                )}
              </div>,
              document.body
            )}
        </div>

        {/* PDF Parity Preview Button (مطابقة PDF) */}
        <button
          type="button"
          onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
          onMouseDown={handleBtnMouseDown}
          onClick={() => void handleOpenPdfParityPreview()}
          className="px-2.5 h-[36px] bg-gradient-to-b from-sky-50 to-indigo-50 hover:from-sky-100 hover:to-indigo-100 border border-sky-300 rounded-lg text-[11.5px] font-bold text-sky-900 transition cursor-pointer flex items-center gap-1.5 shrink-0 shadow-2xs whitespace-nowrap"
          title="فتح معاينة مطابقة PDF المبنية على نفس العقدة المرجعية A4 (210mm × 297mm) بعد تحميل الخطوط"
        >
          <FileCheck2 className="w-4 h-4 text-sky-700 shrink-0" />
          <span>مطابقة PDF</span>
        </button>

        {/* Indents */}
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => handleIndent('indent')}
          className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer flex items-center justify-center gap-1.5 shrink-0 shadow-2xs"
          title="زيادة المسافة البادئة (Indent)"
        >
          <Indent className="w-4 h-4 shrink-0" />
          <span>زيادة البادئة</span>
        </button>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => handleIndent('outdent')}
          className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer flex items-center justify-center gap-1.5 shrink-0 shadow-2xs"
          title="تقليل المسافة البادئة (Outdent)"
        >
          <Outdent className="w-4 h-4 shrink-0" />
          <span>إنقاص البادئة</span>
        </button>

        <div className="w-px h-4 bg-sky-300/55 mx-0.5 shrink-0" />

        {/* First Line Indent Dropdown Tool (المسافة البادئة للسطر الأول) */}
        <div className="relative inline-flex items-center shrink-0">
          <button
            type="button"
            onClick={(e) => toggleDropdown('firstLineIndent', e)}
            className={`flex items-center gap-1.5 px-2.5 h-[36px] rounded-lg border text-[11.5px] font-semibold transition cursor-pointer home-ribbon-trigger shrink-0 shadow-2xs ${
              activeDropdown === 'firstLineIndent' || (docState.firstLineIndent ?? 0) > 0
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
            }`}
            title="تطبيق المسافة البادئة للسطر الأول للفقرة (First Line Indent)"
          >
            <Indent className="w-4 h-4 text-sky-700 shrink-0" />
            <span>بداية السطر</span>
            <span className="text-[10px] text-sky-800 font-mono bg-white/80 px-1 rounded border border-sky-200">
              {docState.firstLineIndent ? `${docState.firstLineIndent}cm` : '0'}
            </span>
            <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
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

        <div className="w-px h-4 bg-sky-300/55 shrink-0" />

        {/* Enhanced Multi-Bullet Split Button + Library Portal Popover */}
        <div className="relative inline-flex items-center gap-0.5 shrink-0">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => {
              handleToggleBullets();
            }}
            aria-pressed={isBulletsActive}
            className={`px-2.5 h-[36px] border rounded-lg flex items-center justify-center gap-1.5 text-[11.5px] font-semibold cursor-pointer transition shrink-0 shadow-2xs ${
              isBulletsActive
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
            }`}
            title="تعداد نقطي"
          >
            {isBulletsActive && activeBulletChar && activeBulletChar !== '•' ? (
              <span
                className="text-[13px] leading-none shrink-0"
                style={{ fontFamily: '"Segoe UI Symbol", "Apple Color Emoji", "Segoe UI Emoji", "Noto Color Emoji", sans-serif' }}
              >
                {activeBulletChar}
              </span>
            ) : (
              <List className="w-4 h-4 shrink-0" />
            )}
            <span>تعداد نقطي</span>
          </button>
          <button
            type="button"
            data-ribbon-chevron-btn="true"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('bulletStyles', e)}
            className={`px-1.5 h-[36px] rounded-lg border home-ribbon-trigger transition cursor-pointer flex items-center justify-center shrink-0 shadow-2xs ${
              activeDropdown === 'bulletStyles' || isBulletsActive
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-700'
            }`}
            title="مكتبة أنماط التعداد النقطي"
          >
            <ChevronDown className={`w-3 h-3 shrink-0 transition-transform ${activeDropdown === 'bulletStyles' ? 'rotate-180' : ''}`} />
          </button>

          {activeDropdown === 'bulletStyles' && typeof document !== 'undefined' &&
            createPortal(
              <div
                ref={portalPopoverRef}
                dir="rtl"
                data-print-hide="true"
                onMouseDown={(e) => e.preventDefault()}
                style={{
                  ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                  left: portalCoords.left,
                  maxHeight: portalCoords.maxHeight,
                  overflowY: 'auto',
                }}
                className="fixed bg-white dark:bg-slate-900 rounded-2xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 p-3 z-[99999] w-[min(316px,calc(100vw-16px))] space-y-2.5 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
              >
                <div className="font-bold text-slate-900 dark:text-slate-100 text-[11.5px] pb-1.5 border-b border-slate-200 dark:border-slate-700 flex items-center justify-between gap-2">
                  <div className="flex items-center gap-1.5 min-w-0">
                    <List className="w-3.5 h-3.5 text-sky-700 shrink-0" />
                    <span className="whitespace-nowrap">مكتبة التعداد النقطي</span>
                  </div>
                  {isBulletsActive && (
                    <span className="text-[9.5px] bg-amber-100 text-amber-900 px-1.5 py-0.5 rounded font-bold whitespace-nowrap">
                      نشط {activeBulletChar}
                    </span>
                  )}
                </div>

                {/* Recently Used Bullets Row */}
                <div className="space-y-1">
                  <div className="text-[10px] font-bold text-slate-500 whitespace-nowrap">المستخدمة مؤخراً</div>
                  <div className="grid grid-cols-7 gap-1">
                    {recentBullets.map((bChar) => {
                      const isActive = isBulletsActive && activeBulletChar === bChar;
                      return (
                        <button
                          key={`recent-bullet-${bChar}`}
                          type="button"
                          onMouseDown={handleBtnMouseDown}
                          onClick={() => applyBulletStyle(bChar)}
                          className={`h-8 rounded-lg border flex items-center justify-center text-[15px] leading-none transition cursor-pointer ${
                            isActive
                              ? 'bg-amber-100 border-amber-500 ring-2 ring-amber-400/70 scale-105'
                              : 'bg-slate-50 border-slate-200 hover:bg-sky-50 hover:border-sky-300'
                          }`}
                          style={{ fontFamily: '"Segoe UI Symbol", "Apple Color Emoji", "Segoe UI Emoji", "Noto Color Emoji", sans-serif' }}
                          title={bChar}
                        >
                          {bChar}
                        </button>
                      );
                    })}
                  </div>
                </div>

                {/* Complete 21-Bullet Categorized Library (3 rows x 7 cols) */}
                <div className="space-y-2 pt-1.5 border-t border-slate-200 dark:border-slate-700">
                  {BULLET_STYLE_GROUPS.map((group) => (
                    <div key={group.title} className="space-y-1">
                      <div className="text-[10px] font-bold text-slate-500 whitespace-nowrap">{group.title}</div>
                      <div className="grid grid-cols-7 gap-1.5 p-1.5 bg-slate-50 dark:bg-slate-800/70 rounded-xl border border-slate-200 dark:border-slate-700">
                        {group.items.map((opt) => {
                          const isActive = isBulletsActive && activeBulletChar === opt.char;
                          return (
                            <button
                              key={`bullet-${opt.char}-${opt.label}`}
                              type="button"
                              onMouseDown={handleBtnMouseDown}
                              onClick={() => applyBulletStyle(opt.char)}
                              className={`h-9 rounded-lg border flex items-center justify-center text-[16px] leading-none transition hover:scale-105 cursor-pointer ${
                                isActive
                                  ? 'bg-amber-100 border-amber-500 ring-2 ring-amber-400/80 shadow-xs scale-105 z-10'
                                  : 'bg-white border-slate-200 hover:bg-sky-50 hover:border-sky-400 text-slate-900'
                              }`}
                              style={{ fontFamily: '"Segoe UI Symbol", "Apple Color Emoji", "Segoe UI Emoji", "Noto Color Emoji", sans-serif' }}
                              title={opt.label}
                              aria-label={opt.label}
                            >
                              {opt.char}
                            </button>
                          );
                        })}
                      </div>
                    </div>
                  ))}
                </div>

                {/* Standalone Clear Bullet Row */}
                <div className="pt-1.5 border-t border-slate-200 dark:border-slate-700">
                  <button
                    type="button"
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyBulletStyle('none')}
                    className={`w-full py-1.5 px-2.5 rounded-lg border font-bold text-[11.5px] flex items-center justify-center gap-1.5 transition cursor-pointer whitespace-nowrap ${
                      !isBulletsActive
                        ? 'bg-slate-100 border-slate-200 text-slate-600'
                        : 'bg-rose-50 hover:bg-rose-100 border-rose-300 text-rose-700'
                    }`}
                  >
                    <span>بلا تنقيط</span>
                    <span aria-hidden="true">✕</span>
                  </button>
                </div>
              </div>,
              document.body
            )}
        </div>

        {/* Enhanced Paragraph Numbering Split Button + Library Portal Popover */}
        <div className="relative inline-flex items-center gap-0.5 shrink-0">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => {
              handleFormat('insertOrderedList');
              setIsOrderedListActive((prev) => !prev);
            }}
            className={`px-2.5 h-[36px] rounded-lg border text-[11.5px] font-semibold transition cursor-pointer flex items-center justify-center gap-1.5 shrink-0 shadow-2xs ${
              isOrderedListActive
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
            }`}
            title="ترقيم الفقرات (قائمة رقمية)"
          >
            <ListOrdered className="w-4 h-4 shrink-0" />
            <span>ترقيم</span>
          </button>
          <button
            type="button"
            data-ribbon-chevron-btn="true"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('numberingStyles', e)}
            className={`px-1.5 h-[36px] rounded-lg border home-ribbon-trigger transition cursor-pointer flex items-center justify-center shrink-0 shadow-2xs ${
              activeDropdown === 'numberingStyles' || isOrderedListActive
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-700'
            }`}
            title="مكتبة أنماط ترقيم الفقرات"
          >
            <ChevronDown className={`w-3 h-3 shrink-0 transition-transform ${activeDropdown === 'numberingStyles' ? 'rotate-180' : ''}`} />
          </button>

          {activeDropdown === 'numberingStyles' && typeof document !== 'undefined' &&
            createPortal(
              <div
                ref={portalPopoverRef}
                dir="rtl"
                data-print-hide="true"
                onMouseDown={(e) => e.preventDefault()}
                style={{
                  ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                  left: portalCoords.left,
                  maxHeight: portalCoords.maxHeight,
                  overflowY: 'auto',
                }}
                className="fixed bg-white dark:bg-slate-900 rounded-2xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 p-3 z-[99999] w-[min(308px,calc(100vw-16px))] space-y-2.5 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
              >
                <div className="font-bold text-slate-900 dark:text-slate-100 text-[11.5px] pb-1.5 border-b border-slate-200 flex items-center justify-between">
                  <span>مكتبة الترقيم (Numbering Library)</span>
                  {isOrderedListActive && (
                    <span className="text-[9.5px] bg-amber-100 text-amber-900 px-1.5 py-0.5 rounded font-bold">نشط</span>
                  )}
                </div>

                {/* Recently Used Section */}
                <div className="space-y-1">
                  <div className="text-[10px] font-bold text-slate-500">التنسيقات الرقمية المستخدمة مؤخراً</div>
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
                        className="p-1.5 rounded-lg border border-slate-200 bg-slate-50 hover:bg-sky-50 text-slate-700 font-mono text-[10.5px] text-center cursor-pointer transition whitespace-nowrap"
                      >
                        {opt.preview}
                      </button>
                    ))}
                  </div>
                </div>

                <div className="text-[10px] font-bold text-slate-500 pt-1 border-t border-slate-200">مكتبة الترقيم الشاملة</div>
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
                      <span className="font-mono text-[10.5px] font-bold text-sky-800 whitespace-nowrap">{opt.preview}</span>
                      <span className="text-[9.5px] text-slate-500 truncate">{opt.title}</span>
                    </button>
                  ))}
                </div>

                {/* Start Numbering At (بداية الترقيم) direct control */}
                <div className="pt-2 border-t border-slate-200 dark:border-slate-700 space-y-1.5">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[10.5px] font-bold text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      بداية الترقيم:
                    </span>
                    <span
                      dir={activeNumberingStyle === 'upper-alpha' || activeNumberingStyle === 'lower-alpha' || activeNumberingStyle === 'upper-roman' || activeNumberingStyle === 'lower-roman' ? 'ltr' : 'rtl'}
                      className="text-[9.5px] font-mono bg-sky-50 dark:bg-sky-950/60 text-sky-800 dark:text-sky-200 border border-sky-200/80 dark:border-sky-800 px-1.5 py-0.5 rounded font-bold truncate"
                      title="معاينة التسلسل التصاعدي"
                    >
                      {(() => {
                        const st = activeNumberingStyle && activeNumberingStyle !== 'none' ? activeNumberingStyle : 'decimal';
                        return `${formatNumberingCounter(numberingStartNumber, st)} ${formatNumberingCounter(numberingStartNumber + 1, st)} ${formatNumberingCounter(numberingStartNumber + 2, st)}`;
                      })()}
                    </span>
                  </div>
                  <div className="flex items-center gap-1">
                    <button
                      type="button"
                      onMouseDown={handleBtnMouseDown}
                      onClick={() => {
                        const next = Math.max(1, numberingStartNumber - 1);
                        applyNumberingStartValue(next, { closeDropdown: false });
                      }}
                      className="w-7 h-7 rounded-lg border border-slate-300 bg-slate-100 hover:bg-slate-200 text-slate-800 font-black text-sm flex items-center justify-center cursor-pointer transition shrink-0"
                      title="إنقاص رقم البداية"
                    >
                      −
                    </button>
                    <input
                      type="number"
                      min={1}
                      max={9999}
                      inputMode="numeric"
                      value={numberingStartInput}
                      onMouseDown={(e) => {
                        saveCurrentSelection();
                        e.stopPropagation();
                      }}
                      onClick={(e) => e.stopPropagation()}
                      onChange={(e) => {
                        const raw = e.target.value;
                        setNumberingStartInput(raw);
                        const parsed = parseAnyDigitInt(raw);
                        if (Number.isFinite(parsed) && parsed >= 1 && parsed <= 9999) {
                          applyNumberingStartValue(parsed, { closeDropdown: false });
                        }
                      }}
                      onKeyDown={(e) => {
                        e.stopPropagation();
                        if (e.key === 'Enter') {
                          e.preventDefault();
                          const parsed = parseAnyDigitInt(numberingStartInput);
                          const safe = Number.isFinite(parsed) && parsed >= 1 ? parsed : 1;
                          applyNumberingStartValue(safe, { closeDropdown: true, recordAtomic: true });
                        }
                      }}
                      aria-label="بداية الترقيم"
                      className="flex-1 min-w-0 h-7 px-2 rounded-lg border border-sky-300 bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100 font-mono font-bold text-xs text-center focus:outline-none focus:ring-2 focus:ring-sky-400"
                    />
                    <button
                      type="button"
                      onMouseDown={handleBtnMouseDown}
                      onClick={() => {
                        const next = Math.min(9999, numberingStartNumber + 1);
                        applyNumberingStartValue(next, { closeDropdown: false });
                      }}
                      className="w-7 h-7 rounded-lg border border-slate-300 bg-slate-100 hover:bg-slate-200 text-slate-800 font-black text-sm flex items-center justify-center cursor-pointer transition shrink-0"
                      title="زيادة رقم البداية"
                    >
                      +
                    </button>
                    <button
                      type="button"
                      onMouseDown={handleBtnMouseDown}
                      onClick={() => {
                        const parsed = parseAnyDigitInt(numberingStartInput);
                        const safe = Number.isFinite(parsed) && parsed >= 1 ? parsed : 1;
                        applyNumberingStartValue(safe, { closeDropdown: true, recordAtomic: true });
                      }}
                      className="h-7 px-2.5 rounded-lg bg-sky-600 hover:bg-sky-700 text-white font-bold text-[10.5px] cursor-pointer transition shrink-0 shadow-xs"
                      title="تطبيق رقم البداية على القائمة أو الفقرات المحددة"
                    >
                      تطبيق
                    </button>
                  </div>
                </div>

                <div className="pt-2 border-t border-slate-200 space-y-1.5">
                  <button
                    type="button"
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => {
                      numberingStartAtomicPreparedRef.current = false;
                      applyNumberingStartValue(numberingStartNumber, {
                        styleId: activeNumberingStyle && activeNumberingStyle !== 'none' ? activeNumberingStyle : 'decimal',
                        closeDropdown: true,
                        recordAtomic: true,
                        forceTable: true,
                      });
                    }}
                    className="w-full py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl font-bold text-[11px] shadow-xs transition cursor-pointer text-center"
                  >
                    🔢 ترقيم تلقائي لصفوف الجدول من {numberingStartNumber}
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
              </div>,
              document.body
            )}
        </div>

        <div className="w-px h-4 bg-sky-300/55 shrink-0" />

        {/* Paragraph Shading Trigger + Portal Popover */}
        <div className="relative inline-flex items-center shrink-0">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('paragraphShading', e)}
            className={`px-2.5 h-[36px] rounded-lg border home-ribbon-trigger flex items-center gap-1.5 text-[11.5px] font-semibold transition cursor-pointer shrink-0 shadow-2xs ${
              activeDropdown === 'paragraphShading' || activeParagraphShading !== 'transparent'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
            }`}
            title="تظليل خلفية الفقرة"
          >
            <span className="relative inline-flex flex-col items-center justify-center shrink-0">
              <PaintBucket className="w-4 h-4 text-sky-700 shrink-0" />
              <span
                className="w-3.5 h-[3px] rounded-full border border-slate-400/50 -mt-0.5"
                style={{
                  backgroundColor:
                    activeParagraphShading && activeParagraphShading !== 'transparent'
                      ? activeParagraphShading
                      : 'transparent',
                }}
              />
            </span>
            <span>تظليل</span>
            <ChevronDown className={`w-3 h-3 text-slate-500 shrink-0 transition-transform ${activeDropdown === 'paragraphShading' ? 'rotate-180' : ''}`} />
          </button>

          {activeDropdown === 'paragraphShading' && typeof document !== 'undefined' &&
            createPortal(
              <div
                ref={portalPopoverRef}
                dir="rtl"
                data-print-hide="true"
                onMouseDown={(e) => e.preventDefault()}
                style={{
                  ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                  left: portalCoords.left,
                  maxHeight: portalCoords.maxHeight,
                  overflowY: 'auto',
                }}
                className="fixed bg-white dark:bg-slate-900 rounded-2xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 p-3 z-[99999] w-[min(296px,calc(100vw-16px))] space-y-2.5 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
              >
                <div className="flex items-center justify-between gap-2 pb-1.5 border-b border-slate-200 dark:border-slate-700">
                  <div className="flex items-center gap-1.5 min-w-0">
                    <PaintBucket className="w-3.5 h-3.5 text-sky-700 shrink-0" />
                    <span className="font-bold text-slate-900 dark:text-slate-100 text-[11.5px] whitespace-nowrap">
                      تظليل خلفية الفقرة
                    </span>
                  </div>
                  <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-slate-100 border border-slate-200 text-[9.5px] font-mono text-slate-700 shrink-0">
                    <span
                      className="w-2.5 h-2.5 rounded-sm border border-slate-400/70"
                      style={{
                        backgroundColor:
                          activeParagraphShading && activeParagraphShading !== 'transparent'
                            ? activeParagraphShading
                            : '#ffffff',
                      }}
                    />
                    <span>
                      {activeParagraphShading && activeParagraphShading !== 'transparent'
                        ? activeParagraphShading.toUpperCase()
                        : 'بدون'}
                    </span>
                  </span>
                </div>

                {/* Scope Selector Row */}
                <div className="flex items-center gap-1 bg-slate-100 dark:bg-slate-800 p-1 rounded-xl border border-slate-200 dark:border-slate-700">
                  {(
                    [
                      { id: 'paragraph', label: 'الفقرة' },
                      { id: 'selected', label: 'المحددة' },
                      { id: 'wholeDoc', label: 'المستند' },
                    ] as const
                  ).map((sc) => (
                    <button
                      key={sc.id}
                      type="button"
                      onMouseDown={handleBtnMouseDown}
                      onClick={() => setParagraphShadingScope(sc.id)}
                      className={`flex-1 py-1 px-2 rounded-lg text-[10.5px] font-bold transition cursor-pointer whitespace-nowrap ${
                        paragraphShadingScope === sc.id
                          ? 'bg-sky-600 text-white shadow-xs'
                          : 'text-slate-600 hover:bg-white hover:text-slate-900'
                      }`}
                    >
                      {sc.label}
                    </button>
                  ))}
                </div>

                {/* Balanced 5x4 Color Swatch Grid */}
                <div className="grid grid-cols-5 gap-2 p-2 bg-slate-50 dark:bg-slate-800/70 rounded-xl border border-slate-200 dark:border-slate-700">
                  {PARAGRAPH_SHADING_SWATCHES.map((sw) => {
                    const activeLow = (activeParagraphShading || 'transparent').toLowerCase();
                    const isSelected = activeLow === sw.hex.toLowerCase();
                    const dark = isDarkShadeHex(sw.hex);
                    return (
                      <button
                        key={sw.hex}
                        type="button"
                        onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onClick={() => applyParagraphShading(sw.hex)}
                        style={{ backgroundColor: sw.hex }}
                        className={`h-8 rounded-lg border transition hover:scale-105 flex items-center justify-center cursor-pointer shadow-2xs ${
                          isSelected
                            ? 'ring-2 ring-amber-600 ring-offset-1 border-white scale-105 z-10'
                            : 'border-slate-300 dark:border-slate-600 hover:border-slate-500'
                        }`}
                        title={sw.name}
                        aria-label={sw.name}
                      >
                        {isSelected && (
                          <Check className={`w-4 h-4 stroke-[2.75] ${dark ? 'text-white' : 'text-slate-900'}`} />
                        )}
                      </button>
                    );
                  })}
                </div>

                {/* Custom Color Picker Row */}
                <div className="flex items-center justify-between gap-2 pt-1.5 border-t border-slate-200 dark:border-slate-700">
                  <button
                    type="button"
                    onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onClick={() => shadingCustomColorRef.current?.click()}
                    className="flex-1 py-1.5 px-2.5 rounded-lg border border-slate-300 bg-slate-50 hover:bg-sky-50 hover:border-sky-300 text-slate-800 font-bold text-[11px] flex items-center justify-center gap-1.5 transition cursor-pointer whitespace-nowrap"
                  >
                    <Palette className="w-3.5 h-3.5 text-sky-700 shrink-0" />
                    <span>لون مخصص</span>
                  </button>
                  <input
                    ref={shadingCustomColorRef}
                    type="color"
                    value={
                      activeParagraphShading && activeParagraphShading.startsWith('#')
                        ? activeParagraphShading
                        : '#fef3c7'
                    }
                    onChange={(e) => {
                      const isFirst = !shadingAtomicPreparedRef.current;
                      shadingAtomicPreparedRef.current = true;
                      applyParagraphShading(e.target.value, !isFirst);
                    }}
                    className="sr-only"
                    aria-label="اختيار لون تظليل مخصص"
                  />
                  <button
                    type="button"
                    onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onClick={() => applyParagraphShading('transparent')}
                    className={`flex-1 py-1.5 px-2.5 rounded-lg border font-bold text-[11px] flex items-center justify-center gap-1.5 transition cursor-pointer whitespace-nowrap ${
                      activeParagraphShading === 'transparent'
                        ? 'bg-slate-100 border-slate-200 text-slate-600'
                        : 'bg-rose-50 hover:bg-rose-100 border-rose-300 text-rose-700'
                    }`}
                  >
                    <span>بلا تظليل</span>
                    <span aria-hidden="true">✕</span>
                  </button>
                </div>
              </div>,
              document.body
            )}
        </div>

        {/* Paragraph & Inline Word Borders Trigger + Portal Popover */}
        <div className="relative inline-flex items-center shrink-0">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('paragraphBorders', e)}
            className={`px-2.5 h-[36px] rounded-lg border home-ribbon-trigger flex items-center gap-1.5 text-[11.5px] font-semibold transition cursor-pointer shrink-0 shadow-2xs ${
              activeDropdown === 'paragraphBorders' || activeBorderType !== 'none'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
            }`}
            title="حدود النص والفقرات"
          >
            <Square className="w-4 h-4 text-slate-700 shrink-0" />
            <span>حدود</span>
            <ChevronDown className={`w-3 h-3 text-slate-500 shrink-0 transition-transform ${activeDropdown === 'paragraphBorders' ? 'rotate-180' : ''}`} />
          </button>

          {activeDropdown === 'paragraphBorders' && typeof document !== 'undefined' &&
            createPortal(
              <div
                ref={portalPopoverRef}
                dir="rtl"
                data-print-hide="true"
                onMouseDown={(e) => e.preventDefault()}
                style={{
                  ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                  left: portalCoords.left,
                  maxHeight: portalCoords.maxHeight,
                  overflowY: 'auto',
                }}
                className="fixed bg-white dark:bg-slate-900 rounded-2xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 p-3 z-[99999] w-[min(316px,calc(100vw-16px))] space-y-2.5 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
              >
                <div className="flex items-center justify-between gap-2 pb-1.5 border-b border-slate-200 dark:border-slate-700">
                  <div className="flex items-center gap-1.5 min-w-0">
                    <Square className="w-3.5 h-3.5 text-sky-700 shrink-0" />
                    <span className="font-bold text-slate-900 dark:text-slate-100 text-[11.5px] whitespace-nowrap">
                      الحدود وإطارات النص
                    </span>
                  </div>
                  {activeBorderType !== 'none' && (
                    <span className="text-[9.5px] bg-amber-100 text-amber-900 px-1.5 py-0.5 rounded font-bold whitespace-nowrap">
                      نشط
                    </span>
                  )}
                </div>

                {/* Scope Selector Row */}
                <div className="flex items-center gap-1 bg-slate-100 dark:bg-slate-800 p-1 rounded-xl border border-slate-200 dark:border-slate-700">
                  {(
                    [
                      { id: 'inline', label: 'النص المحدد' },
                      { id: 'paragraph', label: 'الفقرة' },
                      { id: 'wholeDoc', label: 'الكل' },
                    ] as const
                  ).map((sc) => (
                    <button
                      key={sc.id}
                      type="button"
                      onMouseDown={handleBtnMouseDown}
                      onClick={() => setBorderScope(sc.id)}
                      className={`flex-1 py-1 px-1.5 rounded-lg text-[10.5px] font-bold transition cursor-pointer whitespace-nowrap ${
                        borderScope === sc.id
                          ? 'bg-sky-600 text-white shadow-xs'
                          : 'text-slate-600 hover:bg-white hover:text-slate-900'
                      }`}
                    >
                      {sc.label}
                    </button>
                  ))}
                </div>

                {/* Border Presets Grid (2 x 4) */}
                <div className="grid grid-cols-2 gap-1.5">
                  {(
                    [
                      { id: 'box', label: 'إطار خارجي كامل', preview: <span className="border-2 w-5 h-3.5 inline-block rounded-2xs" style={{ borderColor }} /> },
                      { id: 'right', label: 'شريط أيمن (RTL)', preview: <span className="border-r-[3px] bg-sky-50 w-5 h-3.5 inline-block" style={{ borderColor }} /> },
                      { id: 'bottom', label: 'خط سفلي مفرد', preview: <span className="border-b-2 w-5 h-3 inline-block" style={{ borderColor }} /> },
                      { id: 'double_bottom', label: 'خط سفلي مزدوج', preview: <span className="border-b-4 border-double w-5 h-3 inline-block" style={{ borderColor }} /> },
                      { id: 'top', label: 'حد علوي', preview: <span className="border-t-2 w-5 h-3 inline-block" style={{ borderColor }} /> },
                      { id: 'left', label: 'حد أيسر', preview: <span className="border-l-[3px] w-5 h-3.5 inline-block" style={{ borderColor }} /> },
                      { id: 'top_bottom', label: 'علوي وسفلي', preview: <span className="border-t-2 border-b-2 w-5 h-3.5 inline-block" style={{ borderColor }} /> },
                      { id: 'inner', label: 'حدود داخلية', preview: <span className="border-b border-dashed w-5 h-3 inline-block" style={{ borderColor }} /> },
                    ] as const
                  ).map((preset) => {
                    const isActive = activeBorderType === preset.id;
                    return (
                      <button
                        key={preset.id}
                        type="button"
                        onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onClick={() => applyParagraphBorder(preset.id)}
                        className={`px-2 py-1.5 rounded-xl border text-[10.5px] font-semibold flex items-center justify-between gap-1.5 transition cursor-pointer whitespace-nowrap ${
                          isActive
                            ? 'bg-amber-100 border-amber-500 text-amber-950 font-bold ring-1 ring-amber-400'
                            : 'bg-slate-50 border-slate-200 hover:bg-sky-50 hover:border-sky-300 text-slate-800'
                        }`}
                      >
                        <span className="truncate">{preset.label}</span>
                        {preset.preview}
                      </button>
                    );
                  })}
                </div>

                {/* Customization: Color, Width, Radius, Inline Padding */}
                <div className="space-y-2 pt-2 border-t border-slate-200 dark:border-slate-700">
                  {/* Border Color Row */}
                  <div className="flex items-center justify-between gap-1.5">
                    <span className="text-[10px] font-bold text-slate-600 whitespace-nowrap">اللون:</span>
                    <div className="flex items-center gap-1 flex-wrap justify-end">
                      {BORDER_COLOR_SWATCHES.map((sw) => (
                        <button
                          key={`bcol-${sw.hex}`}
                          type="button"
                          onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                          onClick={() => {
                            setBorderColor(sw.hex);
                            if (activeBorderType !== 'none') {
                              applyParagraphBorder(activeBorderType as WordBorderPreset, { color: sw.hex, keepOpen: true });
                            }
                          }}
                          style={{ backgroundColor: sw.hex }}
                          className={`w-5 h-5 rounded-full border transition cursor-pointer ${
                            borderColor.toLowerCase() === sw.hex.toLowerCase()
                              ? 'ring-2 ring-amber-500 ring-offset-1 border-white scale-110'
                              : 'border-slate-300 hover:scale-105'
                          }`}
                          title={sw.name}
                          aria-label={sw.name}
                        />
                      ))}
                      <button
                        type="button"
                        onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onClick={() => borderCustomColorRef.current?.click()}
                        className="w-5 h-5 rounded-full border border-slate-300 bg-slate-100 hover:bg-sky-50 flex items-center justify-center cursor-pointer"
                        title="لون حد مخصص"
                      >
                        <Palette className="w-3 h-3 text-slate-700" />
                      </button>
                      <input
                        ref={borderCustomColorRef}
                        type="color"
                        value={borderColor}
                        onChange={(e) => {
                          const c = e.target.value;
                          const isFirst = !borderAtomicPreparedRef.current;
                          borderAtomicPreparedRef.current = true;
                          setBorderColor(c);
                          if (activeBorderType !== 'none') {
                            applyParagraphBorder(activeBorderType as WordBorderPreset, {
                              color: c,
                              keepOpen: true,
                              skipHistorySnapshot: !isFirst,
                            });
                          }
                        }}
                        className="sr-only"
                        aria-label="اختيار لون حد مخصص"
                      />
                    </div>
                  </div>

                  {/* Width & Radius Rows */}
                  <div className="grid grid-cols-2 gap-2">
                    <div className="flex items-center gap-1">
                      <span className="text-[10px] font-bold text-slate-600 whitespace-nowrap">سماكة:</span>
                      <div className="flex-1 flex items-center gap-0.5 bg-slate-100 p-0.5 rounded-lg border border-slate-200">
                        {[1, 1.5, 2, 3].map((w) => (
                          <button
                            key={`bw-${w}`}
                            type="button"
                            onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                            onClick={() => {
                              setBorderWidth(w);
                              if (activeBorderType !== 'none') {
                                applyParagraphBorder(activeBorderType as WordBorderPreset, { width: w, keepOpen: true });
                              }
                            }}
                            className={`flex-1 py-0.5 rounded text-[9.5px] font-bold transition cursor-pointer ${
                              borderWidth === w ? 'bg-sky-600 text-white' : 'text-slate-600 hover:bg-white'
                            }`}
                          >
                            {w}
                          </button>
                        ))}
                      </div>
                    </div>

                    <div className="flex items-center gap-1">
                      <span className="text-[10px] font-bold text-slate-600 whitespace-nowrap">حواف:</span>
                      <div className="flex-1 flex items-center gap-0.5 bg-slate-100 p-0.5 rounded-lg border border-slate-200">
                        {[0, 4, 6, 10].map((r) => (
                          <button
                            key={`br-${r}`}
                            type="button"
                            onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                            onClick={() => {
                              setBorderRadius(r);
                              if (activeBorderType !== 'none') {
                                applyParagraphBorder(activeBorderType as WordBorderPreset, { radius: r, keepOpen: true });
                              }
                            }}
                            className={`flex-1 py-0.5 rounded text-[9.5px] font-bold transition cursor-pointer ${
                              borderRadius === r ? 'bg-sky-600 text-white' : 'text-slate-600 hover:bg-white'
                            }`}
                          >
                            {r}
                          </button>
                        ))}
                      </div>
                    </div>
                  </div>

                  {/* Inline Span Padding Controls */}
                  {borderScope === 'inline' && (
                    <div className="flex items-center justify-between gap-2 bg-sky-50/70 p-1.5 rounded-lg border border-sky-200/80">
                      <span className="text-[10px] font-bold text-sky-900 whitespace-nowrap">حشوة الكلمة:</span>
                      <div className="flex items-center gap-1">
                        <div className="flex items-center gap-0.5 bg-white p-0.5 rounded border border-sky-200">
                          {[2, 4, 6].map((px) => (
                            <button
                              key={`bpx-${px}`}
                              type="button"
                              onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                              onClick={() => {
                                setInlineBorderPadX(px);
                                if (activeBorderType !== 'none') {
                                  applyParagraphBorder(activeBorderType as WordBorderPreset, { padX: px, keepOpen: true });
                                }
                              }}
                              className={`px-1.5 py-0.5 rounded text-[9.5px] font-bold cursor-pointer ${
                                inlineBorderPadX === px ? 'bg-sky-600 text-white' : 'text-slate-600 hover:bg-slate-100'
                              }`}
                              title={`حشوة أفقية ${px}px`}
                            >
                              أفقي {px}
                            </button>
                          ))}
                        </div>
                        <div className="flex items-center gap-0.5 bg-white p-0.5 rounded border border-sky-200">
                          {[1, 2].map((py) => (
                            <button
                              key={`bpy-${py}`}
                              type="button"
                              onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                              onClick={() => {
                                setInlineBorderPadY(py);
                                if (activeBorderType !== 'none') {
                                  applyParagraphBorder(activeBorderType as WordBorderPreset, { padY: py, keepOpen: true });
                                }
                              }}
                              className={`px-1.5 py-0.5 rounded text-[9.5px] font-bold cursor-pointer ${
                                inlineBorderPadY === py ? 'bg-sky-600 text-white' : 'text-slate-600 hover:bg-slate-100'
                              }`}
                              title={`حشوة رأسية ${py}px`}
                            >
                              {py}
                            </button>
                          ))}
                        </div>
                      </div>
                    </div>
                  )}
                </div>

                {/* Standalone Remove Borders Row */}
                <div className="pt-1.5 border-t border-slate-200 dark:border-slate-700">
                  <button
                    type="button"
                    onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onClick={() => applyParagraphBorder('none')}
                    className={`w-full py-1.5 px-2.5 rounded-lg border font-bold text-[11.5px] flex items-center justify-center gap-1.5 transition cursor-pointer whitespace-nowrap ${
                      activeBorderType === 'none'
                        ? 'bg-slate-100 border-slate-200 text-slate-600'
                        : 'bg-rose-50 hover:bg-rose-100 border-rose-300 text-rose-700'
                    }`}
                  >
                    <span>إزالة الحدود</span>
                    <span aria-hidden="true">✕</span>
                  </button>
                </div>
              </div>,
              document.body
            )}
        </div>

      </div>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* ================= 5. الأنماط السريعة (STYLES GROUP) ================= */}
      <div data-home-unwrap="true" className="flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
        {/* Compact Unified Styles Dropdown (Always available; replaces inline chips below xl) */}
        <div className="relative inline-flex items-center shrink-0">
          <button
            type="button"
            onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('stylesGallery', e)}
            className={`flex items-center gap-1.5 px-2.5 h-[36px] rounded-lg border text-[11.5px] font-semibold home-ribbon-trigger transition cursor-pointer shrink-0 shadow-2xs whitespace-nowrap ${
              activeDropdown === 'stylesGallery'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
            }`}
            title="الأنماط الجاهزة والمخصصة (عادي، عناوين، اقتباس، تنبيه، حفظ النمط)"
          >
            <Palette className="w-4 h-4 text-indigo-600 shrink-0" />
            <span>الأنماط{customStyles.length > 0 ? ` (${customStyles.length})` : ''}</span>
            <ChevronDown className={`w-3 h-3 text-slate-500 shrink-0 transition-transform ${activeDropdown === 'stylesGallery' ? 'rotate-180' : ''}`} />
          </button>

          {activeDropdown === 'stylesGallery' && typeof document !== 'undefined' &&
            createPortal(
              <div
                ref={portalPopoverRef}
                dir="rtl"
                data-print-hide="true"
                onPointerDown={(e) => {
                  e.preventDefault();
                  saveCurrentSelection();
                  e.stopPropagation();
                }}
                onMouseDown={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                }}
                style={{
                  ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
                  left: portalCoords.left,
                  maxHeight: portalCoords.maxHeight,
                  overflowY: 'auto',
                }}
                className="fixed bg-white dark:bg-slate-900 rounded-xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 p-2.5 z-[99999] w-[min(264px,calc(100vw-16px))] space-y-2 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
              >
                <div className="font-bold text-slate-800 dark:text-slate-100 text-[11.5px] pb-1.5 border-b border-slate-200 dark:border-slate-700 flex items-center justify-between">
                  <span>الأنماط السريعة</span>
                  <Palette className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
                </div>

                <div className="grid grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyHeadingStyle('p')}
                    className="px-2.5 py-2 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 hover:bg-sky-50 hover:border-sky-300 text-slate-800 dark:text-slate-100 font-semibold text-[11.5px] text-right transition cursor-pointer"
                  >
                    عادي
                  </button>
                  <button
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyHeadingStyle('h1')}
                    className="px-2.5 py-2 rounded-lg border border-sky-200 dark:border-sky-800 bg-sky-50/70 dark:bg-sky-950/40 hover:bg-sky-100 text-sky-900 dark:text-sky-200 font-extrabold text-[12px] text-right transition cursor-pointer"
                  >
                    عنوان 1
                  </button>
                  <button
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyHeadingStyle('h2')}
                    className="px-2.5 py-2 rounded-lg border border-indigo-200 dark:border-indigo-800 bg-indigo-50/70 dark:bg-indigo-950/40 hover:bg-indigo-100 text-indigo-800 dark:text-indigo-200 font-bold text-[11.5px] text-right transition cursor-pointer"
                  >
                    عنوان 2
                  </button>
                  <button
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyHeadingStyle('h3')}
                    className="px-2.5 py-2 rounded-lg border border-emerald-200 dark:border-emerald-800 bg-emerald-50/70 dark:bg-emerald-950/40 hover:bg-emerald-100 text-emerald-800 dark:text-emerald-200 font-bold text-[11.5px] text-right transition cursor-pointer"
                  >
                    عنوان 3
                  </button>
                  <button
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyHeadingStyle('blockquote')}
                    className="px-2.5 py-2 rounded-lg border border-amber-200 dark:border-amber-800 bg-amber-50/70 dark:bg-amber-950/40 hover:bg-amber-100 text-amber-900 dark:text-amber-200 font-serif font-semibold italic text-[11.5px] text-right transition cursor-pointer"
                  >
                    اقتباس
                  </button>
                  <button
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => applyHeadingStyle('callout')}
                    className="px-2.5 py-2 rounded-lg border border-blue-200 dark:border-blue-800 bg-blue-50/70 dark:bg-blue-950/40 hover:bg-blue-100 text-sky-900 dark:text-sky-200 font-semibold text-[11.5px] text-right transition cursor-pointer"
                  >
                    💡 تنبيه
                  </button>
                </div>

                {customStyles.length > 0 && (
                  <div className="pt-1.5 border-t border-slate-200 dark:border-slate-700 space-y-1">
                    <div className="font-bold text-slate-700 dark:text-slate-300 text-[10.5px]">
                      الأنماط المخصصة المحفوظة ({customStyles.length}):
                    </div>
                    <div className="space-y-1 max-h-40 overflow-y-auto">
                      {customStyles.map((st) => (
                        <button
                          key={st.id}
                          type="button"
                          onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                          onMouseDown={handleBtnMouseDown}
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

                <div className="pt-1.5 border-t border-slate-200 dark:border-slate-700">
                  <button
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => {
                      setActiveDropdown(null);
                      onOpenSaveStyle?.();
                    }}
                    className="w-full px-2.5 py-2 rounded-lg border border-indigo-300 dark:border-indigo-700 bg-indigo-50/80 dark:bg-indigo-950/40 hover:bg-indigo-100 text-indigo-800 dark:text-indigo-200 text-[11.5px] font-bold flex items-center justify-center gap-1.5 transition cursor-pointer"
                    title="حفظ التنسيق الحالي كنمط جديد مخصص"
                  >
                    <BookmarkPlus className="w-3.5 h-3.5 shrink-0" />
                    <span>حفظ النمط الحالي</span>
                  </button>
                </div>
              </div>,
              document.body
            )}
        </div>

        {/* Inline quick style chips visible on wide screens only */}
        <div className="hidden xl:inline-flex items-center gap-0.5 shrink-0">
          <button
            type="button"
            onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
            onMouseDown={handleBtnMouseDown}
            onClick={() => applyHeadingStyle('p')}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg font-semibold text-slate-800 text-[11.5px] transition cursor-pointer shrink-0 shadow-2xs"
            title="عادي (Normal)"
          >
            عادي
          </button>
          <button
            type="button"
            onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
            onMouseDown={handleBtnMouseDown}
            onClick={() => applyHeadingStyle('h1')}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg font-semibold text-sky-900 text-[11.5px] transition cursor-pointer shrink-0 shadow-2xs"
            title="عنوان رئيسي (Heading 1)"
          >
            عنوان 1
          </button>
          <button
            type="button"
            onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
            onMouseDown={handleBtnMouseDown}
            onClick={() => applyHeadingStyle('h2')}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg font-semibold text-indigo-800 text-[11.5px] transition cursor-pointer shrink-0 shadow-2xs"
            title="عنوان فرعي (Heading 2)"
          >
            عنوان 2
          </button>
          <button
            type="button"
            onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
            onMouseDown={handleBtnMouseDown}
            onClick={() => applyHeadingStyle('h3')}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg font-semibold text-emerald-800 text-[11.5px] transition cursor-pointer shrink-0 shadow-2xs"
            title="عنوان ثالث (Heading 3)"
          >
            عنوان 3
          </button>
          <button
            type="button"
            onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
            onMouseDown={handleBtnMouseDown}
            onClick={() => applyHeadingStyle('blockquote')}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg font-serif font-semibold italic text-amber-900 text-[11.5px] transition cursor-pointer shrink-0 shadow-2xs"
            title="اقتباس رسمي مميز"
          >
            اقتباس
          </button>
          <button
            type="button"
            onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
            onMouseDown={handleBtnMouseDown}
            onClick={() => applyHeadingStyle('callout')}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-sky-900 rounded-lg font-semibold text-[11.5px] transition cursor-pointer shrink-0 shadow-2xs"
            title="صندوق تنبيه / ملحوظة"
          >
            💡 تنبيه
          </button>
          <button
            type="button"
            onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
            onMouseDown={handleBtnMouseDown}
            onClick={onOpenSaveStyle}
            className="px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-indigo-700 text-[11.5px] font-semibold transition cursor-pointer flex items-center gap-1.5 shrink-0 shadow-2xs"
            title="حفظ التنسيق الحالي كنمط جديد مخصص"
          >
            <BookmarkPlus className="w-4 h-4 shrink-0" />
            <span>حفظ النمط</span>
          </button>
        </div>
      </div>

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {/* ================= 6. التحرير والبحث (EDITING & TOOLS GROUP) ================= */}
      <div data-home-unwrap="true" className="flex items-center bg-sky-50/75 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => onOpenFindReplace('find')}
          className="flex items-center gap-1.5 px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs"
          title="بحث عن كلمة أو نص (Ctrl+F)"
        >
          <Search className="w-4 h-4 text-sky-700 shrink-0" />
          <span>بحث</span>
        </button>
        <button
          type="button"
          onMouseDown={handleBtnMouseDown}
          onClick={() => onOpenFindReplace('replace')}
          className="flex items-center gap-1.5 px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-slate-800 text-[11.5px] font-semibold transition cursor-pointer shrink-0 shadow-2xs"
          title="استبدال الكلمات (Ctrl+H)"
        >
          <span>استبدال</span>
        </button>

        <button
          type="button"
          onClick={() => onExecCommand('selectAll')}
          className="flex items-center gap-1.5 px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg text-[11.5px] font-semibold transition cursor-pointer shrink-0 shadow-2xs"
          title="تحديد كافة صفحات ومحتوى المستند بالكامل (Ctrl+A)"
        >
          <CheckSquare className="w-4 h-4 text-sky-700 shrink-0" />
          <span>تحديد الكل</span>
        </button>

        {/* Live Spell Check Toggle & Custom Dictionary Manager */}
        <div className="relative inline-flex items-center gap-0.5 shrink-0">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={() => onUpdateDoc({ spellCheckEnabled: docState.spellCheckEnabled === false })}
            aria-pressed={docState.spellCheckEnabled !== false}
            className={`flex items-center gap-1.5 px-2.5 h-[36px] rounded-lg border text-[11.5px] font-semibold transition cursor-pointer whitespace-nowrap shrink-0 shadow-2xs ${
              docState.spellCheckEnabled !== false
                ? 'bg-gradient-to-b from-emerald-50 to-teal-100 text-emerald-950 border-emerald-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
            }`}
            title={
              docState.spellCheckEnabled !== false
                ? 'إيقاف التدقيق الإملائي التلقائي المباشر'
                : 'تفعيل التدقيق الإملائي التلقائي المباشر'
            }
          >
            <SpellCheck className={`w-4 h-4 shrink-0 ${docState.spellCheckEnabled !== false ? 'text-emerald-700' : 'text-slate-500'}`} />
            <span>التدقيق الإملائي</span>
          </button>
          <button
            type="button"
            data-ribbon-chevron-btn="true"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('spellCheckDict', e)}
            className={`home-ribbon-trigger px-1.5 h-[36px] rounded-lg border flex items-center gap-0.5 text-[10.5px] font-bold transition cursor-pointer shrink-0 shadow-2xs ${
              activeDropdown === 'spellCheckDict'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-700'
            }`}
            title="إدارة القاموس المخصص للمستخدم"
          >
            <BookOpen className="w-3.5 h-3.5 text-sky-700 shrink-0" />
            {userDictWords.length > 0 && (
              <span className="font-mono text-[9.5px] text-sky-800">{userDictWords.length}</span>
            )}
            <ChevronDown className="w-3 h-3 shrink-0" />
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

        <div className="relative inline-flex items-center shrink-0">
          <button
            type="button"
            onMouseDown={handleBtnMouseDown}
            onClick={(e) => toggleDropdown('extraSpaces', e)}
            className={`home-ribbon-trigger flex items-center gap-1.5 px-2.5 h-[36px] rounded-lg border text-[11.5px] font-semibold transition cursor-pointer whitespace-nowrap shrink-0 shadow-2xs ${
              activeDropdown === 'extraSpaces'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
            }`}
            title="حذف المسافات الزائدة وتنظيف التباعد المتكرر (^w)"
          >
            <Eraser className="w-4 h-4 text-teal-700 shrink-0" />
            <span>حذف المسافات الزائدة</span>
            <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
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

        <button
          type="button"
          onClick={onToggleFormattingMarks}
          className={`flex items-center gap-1.5 px-2.5 h-[36px] border rounded-lg text-[11.5px] font-semibold transition cursor-pointer shrink-0 shadow-2xs ${
            docState.showFormattingMarks
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 border-slate-300/80 text-slate-800'
          }`}
          title="إظهار/إخفاء علامات التنسيق ونهاية الفقرات (¶)"
        >
          <span className="font-mono font-bold text-sky-700">¶</span>
          <span>علامات (¶)</span>
        </button>

        <button
          type="button"
          onClick={onRemoveManualPageBreaks}
          className="flex items-center gap-1.5 px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg text-[11.5px] font-semibold transition cursor-pointer shrink-0 shadow-2xs"
          title="إزالة الفواصل اليدوية وتفعيل التدفق التلقائي الكامل بين الصفحات"
        >
          <span className="text-teal-700 font-bold">⚡</span>
          <span>تدفق تلقائي</span>
        </button>

        {onInsertPageBreak && (
          <button
            type="button"
            onClick={onInsertPageBreak}
            className="flex items-center gap-1.5 px-2.5 h-[36px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 rounded-lg text-[11.5px] font-semibold text-slate-800 transition cursor-pointer shrink-0 shadow-2xs"
            title="إدراج فاصل صفحات (Ctrl+Enter)"
          >
            <FilePlus className="w-4 h-4 text-sky-700 shrink-0" />
            <span>فاصل صفحات</span>
          </button>
        )}
      </div>
      {extraRow2}
      </div>

      {/* القائمة المنسدلة الموحدة للتباعد (Portal بعرض متجاوب وبدون قص على الموبايل) */}
      {activeDropdown === 'spacing' && typeof document !== 'undefined' &&
        createPortal(
          <div
            ref={portalPopoverRef}
            dir="rtl"
            role="dialog"
            aria-label="إعدادات التباعد"
            data-print-hide="true"
            onPointerDown={(e) => {
              const targetEl = e.target as HTMLElement | null;
              saveCurrentSelection();
              if (!targetEl || !['INPUT', 'SELECT', 'LABEL', 'OPTION'].includes(targetEl.tagName)) {
                e.preventDefault();
              }
              e.stopPropagation();
            }}
            onMouseDown={(e) => {
              const targetEl = e.target as HTMLElement | null;
              if (!targetEl || !['INPUT', 'SELECT', 'LABEL', 'OPTION'].includes(targetEl.tagName)) {
                e.preventDefault();
              }
              e.stopPropagation();
            }}
            style={{
              ...(portalCoords.top !== undefined ? { top: portalCoords.top } : { bottom: portalCoords.bottom }),
              left: portalCoords.left,
              maxHeight: portalCoords.maxHeight,
              overflowY: 'auto',
            }}
            className="fixed bg-white/95 dark:bg-slate-900/95 backdrop-blur-md rounded-2xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.28),0_4px_14px_-2px_rgba(2,132,199,0.16)] border-2 border-sky-300/95 dark:border-slate-700 p-3 z-[99999] w-[min(324px,calc(100vw-16px))] space-y-2 text-xs home-ribbon-popover no-print animate-in fade-in ring-1 ring-sky-950/10 text-right select-none"
          >
            {/* Header + Reset */}
            <div className="flex items-center justify-between gap-2 pb-1.5 border-b border-slate-200 dark:border-slate-700">
              <div className="flex items-center gap-1.5 min-w-0">
                <ArrowUpDown className="w-4 h-4 text-sky-700 shrink-0" />
                <span className="font-bold text-slate-900 dark:text-slate-100 text-[12px]">التباعد</span>
              </div>
              <button
                type="button"
                onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                onMouseDown={handleBtnMouseDown}
                onClick={() => handleResetAllSpacing(spacingScope)}
                className="flex items-center gap-1 px-2 py-0.5 rounded-md bg-slate-100 hover:bg-rose-50 dark:bg-slate-800 dark:hover:bg-rose-950/40 text-slate-700 hover:text-rose-700 dark:text-slate-200 border border-slate-200 dark:border-slate-700 text-[10px] font-bold transition cursor-pointer"
                title="إعادة ضبط التباعد للقيم القياسية"
              >
                <RotateCcw className="w-3 h-3" />
                <span>إعادة ضبط</span>
              </button>
            </div>

            {/* Scope Selector */}
            <div className="grid grid-cols-3 gap-1 bg-slate-100 dark:bg-slate-800 p-0.5 rounded-lg text-[10px] font-bold">
              {(
                [
                  { id: 'selected', label: 'المحدد' },
                  { id: 'paragraph', label: 'الفقرة' },
                  { id: 'wholeDoc', label: 'المستند' },
                ] as const
              ).map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                  onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                  onClick={() => {
                    commitPendingSpacingDrag();
                    cachedSpacingTargetBlocksRef.current = null;
                    spacingDragStrippedKeyRef.current = null;
                    spacingBidiGuardKeyRef.current = null;
                    setSpacingScope(item.id);
                    setLetterSpacingScope(item.id);
                    setWordSpacingScope(item.id);
                    requestAnimationFrame(() => restoreSelection());
                  }}
                  className={`py-1 rounded-md text-center cursor-pointer transition ${
                    spacingScope === item.id
                      ? 'bg-blue-600 text-white shadow-2xs'
                      : 'text-slate-600 dark:text-slate-300 hover:bg-white/60'
                  }`}
                >
                  {item.label}
                </button>
              ))}
            </div>

            {/* 1. التباعد بين الكلمات (Word Spacing in px) */}
            <div className="space-y-1 p-2 rounded-xl bg-amber-50/55 dark:bg-slate-800/70 border border-amber-200/80 dark:border-slate-700">
              <div className="flex items-center justify-between gap-2">
                <span className="font-bold text-slate-800 dark:text-slate-100 text-[11px]">التباعد بين الكلمات</span>
                <div className="flex items-center gap-1" dir="ltr">
                  <input
                    type="number"
                    step={0.5}
                    min={-4}
                    max={40}
                    value={activeCaretWordSpacing.value}
                    onPointerDown={() => saveCurrentSelection()}
                    onChange={(e) => {
                      const n = parseFloat(e.target.value);
                      if (Number.isFinite(n)) {
                        applyUnifiedSpacing('wordSpacing', n, {
                          unit: 'px',
                          scope: spacingScope,
                          commit: true,
                        });
                      }
                    }}
                    className="w-14 text-center font-mono text-[10.5px] font-bold border border-slate-300 dark:border-slate-600 rounded px-1 py-0.5 bg-white dark:bg-slate-900"
                  />
                  <span className="text-[10px] font-mono text-slate-500">px</span>
                </div>
              </div>
              <input
                type="range"
                min={-4}
                max={24}
                step={0.5}
                value={Math.max(-4, Math.min(24, activeCaretWordSpacing.value))}
                onPointerDown={() => {
                  saveCurrentSelection();
                  prepareSpacingAtomicOnce();
                }}
                onChange={(e) => {
                  const n = parseFloat(e.target.value);
                  if (Number.isFinite(n)) {
                    applyUnifiedSpacing('wordSpacing', n, {
                      unit: 'px',
                      scope: spacingScope,
                      commit: false,
                    });
                  }
                }}
                onPointerUp={commitPendingSpacingDrag}
                onTouchEnd={commitPendingSpacingDrag}
                onPointerCancel={commitPendingSpacingDrag}
                onBlur={commitPendingSpacingDrag}
                className="w-full accent-amber-600 cursor-pointer"
                dir="ltr"
              />
            </div>

            {/* 2. التباعد بين الحروف (Letter Spacing) */}
            <div className="space-y-1 p-2 rounded-xl bg-slate-50/90 dark:bg-slate-800/70 border border-slate-200/80 dark:border-slate-700">
              <div className="flex items-center justify-between gap-2">
                <span className="font-bold text-slate-800 dark:text-slate-100 text-[11px]">التباعد بين الحروف</span>
                <div className="flex items-center gap-1" dir="ltr">
                  <input
                    type="number"
                    step={activeCaretLetterSpacing.unit === 'em' ? 0.02 : 0.25}
                    min={-2}
                    max={20}
                    value={activeCaretLetterSpacing.value}
                    onPointerDown={() => saveCurrentSelection()}
                    onChange={(e) => {
                      const n = parseFloat(e.target.value);
                      if (Number.isFinite(n)) {
                        applyUnifiedSpacing('letterSpacing', n, {
                          unit: activeCaretLetterSpacing.unit,
                          scope: spacingScope,
                          commit: true,
                        });
                      }
                    }}
                    className="w-14 text-center font-mono text-[10.5px] font-bold border border-slate-300 dark:border-slate-600 rounded px-1 py-0.5 bg-white dark:bg-slate-900"
                  />
                  <span className="text-[10px] font-mono text-slate-500">{activeCaretLetterSpacing.unit}</span>
                </div>
              </div>
              <input
                type="range"
                min={-2}
                max={activeCaretLetterSpacing.unit === 'em' ? 0.5 : 20}
                step={activeCaretLetterSpacing.unit === 'em' ? 0.02 : 0.25}
                value={activeCaretLetterSpacing.value}
                onPointerDown={() => {
                  saveCurrentSelection();
                  prepareSpacingAtomicOnce();
                }}
                onChange={(e) => {
                  const n = parseFloat(e.target.value);
                  if (Number.isFinite(n)) {
                    applyUnifiedSpacing('letterSpacing', n, {
                      unit: activeCaretLetterSpacing.unit,
                      scope: spacingScope,
                      commit: false,
                    });
                  }
                }}
                onPointerUp={commitPendingSpacingDrag}
                onTouchEnd={commitPendingSpacingDrag}
                onPointerCancel={commitPendingSpacingDrag}
                onBlur={commitPendingSpacingDrag}
                className="w-full accent-sky-600 cursor-pointer"
                dir="ltr"
              />
            </div>

            {/* 3. المسافة بين السطور (Line Spacing — works on selected/paragraph/wholeDoc) */}
            <div className="space-y-1 p-2 rounded-xl border bg-slate-50/90 dark:bg-slate-800/70 border-slate-200/80 dark:border-slate-700 transition">
              <div className="flex items-center justify-between gap-2">
                <span className="font-bold text-slate-800 dark:text-slate-100 text-[11px]">
                  المسافة بين السطور
                </span>
                <div className="flex items-center gap-1" dir="ltr">
                  <input
                    type="number"
                    step={0.05}
                    min={0.9}
                    max={3.5}
                    value={activeCaretLineSpacing}
                    onPointerDown={() => saveCurrentSelection()}
                    onChange={(e) => {
                      const n = parseFloat(e.target.value);
                      if (Number.isFinite(n)) {
                        applyUnifiedSpacing('lineSpacing', n, {
                          scope: spacingScope,
                          commit: true,
                        });
                      }
                    }}
                    className="w-14 text-center font-mono text-[10.5px] font-bold border border-slate-300 dark:border-slate-600 rounded px-1 py-0.5 bg-white dark:bg-slate-900"
                  />
                  <span className="text-[10px] text-slate-500">×</span>
                </div>
              </div>
              <input
                type="range"
                min={1.0}
                max={3.0}
                step={0.05}
                value={Math.max(1.0, Math.min(3.0, activeCaretLineSpacing))}
                onPointerDown={() => {
                  saveCurrentSelection();
                  prepareSpacingAtomicOnce();
                }}
                onChange={(e) => {
                  const n = parseFloat(e.target.value);
                  if (Number.isFinite(n)) {
                    applyUnifiedSpacing('lineSpacing', n, {
                      scope: spacingScope,
                      commit: false,
                    });
                  }
                }}
                onPointerUp={commitPendingSpacingDrag}
                onTouchEnd={commitPendingSpacingDrag}
                onPointerCancel={commitPendingSpacingDrag}
                onBlur={commitPendingSpacingDrag}
                className="w-full accent-indigo-600 cursor-pointer"
                dir="ltr"
              />
            </div>

            {/* 4. التباعد بين الفقرات (Paragraph Spacing — works on selected/paragraph/wholeDoc) */}
            <div className="space-y-1 p-2 rounded-xl border bg-slate-50/90 dark:bg-slate-800/70 border-slate-200/80 dark:border-slate-700 transition">
              <div className="flex items-center justify-between gap-2">
                <span className="font-bold text-slate-800 dark:text-slate-100 text-[11px]">
                  التباعد بين الفقرات
                </span>
                <div className="flex items-center gap-1" dir="ltr">
                  <input
                    type="number"
                    step={1}
                    min={0}
                    max={48}
                    value={activeCaretParagraphSpacingAfter}
                    onPointerDown={() => saveCurrentSelection()}
                    onChange={(e) => {
                      const n = parseFloat(e.target.value);
                      if (Number.isFinite(n)) {
                        applyUnifiedSpacing('paragraphAfter', n, {
                          scope: spacingScope,
                          commit: true,
                        });
                      }
                    }}
                    className="w-14 text-center font-mono text-[10.5px] font-bold border border-slate-300 dark:border-slate-600 rounded px-1 py-0.5 bg-white dark:bg-slate-900"
                  />
                  <span className="text-[10px] font-mono text-slate-500">pt</span>
                </div>
              </div>
              <input
                type="range"
                min={0}
                max={36}
                step={1}
                value={Math.max(0, Math.min(36, activeCaretParagraphSpacingAfter))}
                onPointerDown={() => {
                  saveCurrentSelection();
                  prepareSpacingAtomicOnce();
                }}
                onChange={(e) => {
                  const n = parseFloat(e.target.value);
                  if (Number.isFinite(n)) {
                    applyUnifiedSpacing('paragraphAfter', n, {
                      scope: spacingScope,
                      commit: false,
                    });
                  }
                }}
                onPointerUp={commitPendingSpacingDrag}
                onTouchEnd={commitPendingSpacingDrag}
                onPointerCancel={commitPendingSpacingDrag}
                onBlur={commitPendingSpacingDrag}
                className="w-full accent-teal-600 cursor-pointer"
                dir="ltr"
              />
            </div>

            {lineFitFeedback && (
              <div className="text-[9.5px] font-bold text-amber-900 bg-amber-50 border border-amber-200 rounded-lg px-2 py-1 leading-snug">
                {lineFitFeedback}
              </div>
            )}

            {/* Open Full Advanced Bottom Sheet Button */}
            <button
              type="button"
              onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
              onMouseDown={handleBtnMouseDown}
              onClick={() => {
                saveCurrentSelection();
                setActiveDropdown(null);
                setShowAdvancedSpacingSheet(true);
              }}
              className="w-full py-2 px-3 rounded-xl bg-gradient-to-l from-sky-600 to-blue-700 hover:from-sky-500 hover:to-blue-600 text-white font-bold text-[11.5px] flex items-center justify-center gap-1.5 shadow-sm transition cursor-pointer"
            >
              <SlidersHorizontal className="w-3.5 h-3.5 shrink-0" />
              <span>الإعدادات المتقدمة</span>
            </button>
          </div>,
          document.body
        )}

      {/* اللوحة السفلية الكاملة لإعدادات التباعد المتقدمة */}
      {showAdvancedSpacingSheet && typeof document !== 'undefined' &&
        createPortal(
          <div
            dir="rtl"
            data-print-hide="true"
            className="fixed inset-0 z-[100000] flex items-end justify-center bg-slate-950/35 backdrop-blur-[2px] no-print home-ribbon-popover"
            onClick={() => {
              commitPendingSpacingDrag();
              setShowAdvancedSpacingSheet(false);
              requestAnimationFrame(() => restoreSelection());
            }}
          >
            <div
              onClick={(e) => e.stopPropagation()}
              onPointerDown={(e) => {
                const targetEl = e.target as HTMLElement | null;
                saveCurrentSelection();
                if (!targetEl || !['INPUT', 'SELECT', 'LABEL', 'OPTION'].includes(targetEl.tagName)) {
                  e.preventDefault();
                }
                e.stopPropagation();
              }}
              onMouseDown={(e) => {
                const targetEl = e.target as HTMLElement | null;
                if (!targetEl || !['INPUT', 'SELECT', 'LABEL', 'OPTION'].includes(targetEl.tagName)) {
                  e.preventDefault();
                }
                e.stopPropagation();
              }}
              className="w-full max-w-[540px] max-h-[84vh] overflow-y-auto bg-white dark:bg-slate-900 rounded-t-3xl border-t-2 border-x border-sky-200 dark:border-slate-700 shadow-[0_-16px_48px_rgba(15,23,42,0.28)] px-4 pt-2.5 pb-6 space-y-3 text-xs select-none"
            >
              <div className="w-12 h-1.5 rounded-full bg-slate-300 dark:bg-slate-600 mx-auto" />

              {/* Header */}
              <div className="flex items-center justify-between gap-2 pb-2 border-b border-slate-200 dark:border-slate-700">
                <div className="flex items-center gap-2 min-w-0">
                  <SlidersHorizontal className="w-4 h-4 text-sky-700 shrink-0" />
                  <span className="font-black text-slate-900 dark:text-slate-100 text-[13px]">
                    الإعدادات المتقدمة للتباعد والاحتواء
                  </span>
                </div>
                <div className="flex items-center gap-1.5 shrink-0">
                  <button
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => handleResetAllSpacing(spacingScope)}
                    className="flex items-center gap-1 px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-rose-50 text-slate-700 hover:text-rose-700 border border-slate-200 text-[10.5px] font-bold transition cursor-pointer"
                  >
                    <RotateCcw className="w-3 h-3" />
                    <span>إعادة ضبط</span>
                  </button>
                  <button
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={handleBtnMouseDown}
                    onClick={() => {
                      commitPendingSpacingDrag();
                      setShowAdvancedSpacingSheet(false);
                      requestAnimationFrame(() => restoreSelection());
                    }}
                    className="p-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 transition cursor-pointer"
                    title="إغلاق"
                  >
                    <X className="w-4 h-4" />
                  </button>
                </div>
              </div>

              {/* Scope Selector */}
              <div className="grid grid-cols-3 gap-1.5 bg-slate-100 dark:bg-slate-800 p-1 rounded-xl text-[11px] font-bold">
                {(
                  [
                    { id: 'selected', label: 'المحدد' },
                    { id: 'paragraph', label: 'الفقرة' },
                    { id: 'wholeDoc', label: 'المستند' },
                  ] as const
                ).map((item) => (
                  <button
                    key={item.id}
                    type="button"
                    onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onMouseDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                    onClick={() => {
                      commitPendingSpacingDrag();
                      cachedSpacingTargetBlocksRef.current = null;
                      spacingDragStrippedKeyRef.current = null;
                      spacingBidiGuardKeyRef.current = null;
                      setSpacingScope(item.id);
                      setLetterSpacingScope(item.id);
                      setWordSpacingScope(item.id);
                      requestAnimationFrame(() => restoreSelection());
                    }}
                    className={`py-1.5 rounded-lg text-center cursor-pointer transition ${
                      spacingScope === item.id
                        ? 'bg-blue-600 text-white shadow-xs'
                        : 'text-slate-600 dark:text-slate-300 hover:bg-white/70'
                    }`}
                  >
                    {item.label}
                  </button>
                ))}
              </div>

              {/* Primary 3 Spacing Sliders + Paragraph Before */}
              <div className="space-y-2.5 p-3 rounded-2xl bg-slate-50/90 dark:bg-slate-800/60 border border-slate-200/80 dark:border-slate-700">
                {/* التباعد بين الحروف */}
                <div className="space-y-1">
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-bold text-slate-800 dark:text-slate-100">التباعد بين الحروف</span>
                    <div className="flex items-center gap-1" dir="ltr">
                      <input
                        type="number"
                        step={activeCaretLetterSpacing.unit === 'em' ? 0.02 : 0.25}
                        min={-2}
                        max={20}
                        value={activeCaretLetterSpacing.value}
                        onPointerDown={() => saveCurrentSelection()}
                        onChange={(e) => {
                          const n = parseFloat(e.target.value);
                          if (Number.isFinite(n)) {
                            applyUnifiedSpacing('letterSpacing', n, {
                              unit: activeCaretLetterSpacing.unit,
                              scope: spacingScope,
                              commit: true,
                            });
                          }
                        }}
                        className="w-16 text-center font-mono text-[11px] font-bold border border-slate-300 rounded-md px-1 py-0.5 bg-white"
                      />
                      <select
                        value={activeCaretLetterSpacing.unit}
                        onPointerDown={() => saveCurrentSelection()}
                        onChange={(e) => {
                          const nextUnit = e.target.value === 'em' ? 'em' : 'px';
                          applyUnifiedSpacing('letterSpacing', activeCaretLetterSpacing.value, {
                            unit: nextUnit,
                            scope: spacingScope,
                            commit: true,
                          });
                        }}
                        className="border border-slate-300 rounded-md px-1 py-0.5 text-[10.5px] font-bold bg-white cursor-pointer"
                      >
                        <option value="px">px</option>
                        <option value="em">em</option>
                      </select>
                    </div>
                  </div>
                  <input
                    type="range"
                    min={-2}
                    max={activeCaretLetterSpacing.unit === 'em' ? 0.5 : 20}
                    step={activeCaretLetterSpacing.unit === 'em' ? 0.02 : 0.25}
                    value={activeCaretLetterSpacing.value}
                    onPointerDown={() => {
                      saveCurrentSelection();
                      prepareSpacingAtomicOnce();
                    }}
                    onChange={(e) => {
                      const n = parseFloat(e.target.value);
                      if (Number.isFinite(n)) {
                        applyUnifiedSpacing('letterSpacing', n, {
                          unit: activeCaretLetterSpacing.unit,
                          scope: spacingScope,
                          commit: false,
                        });
                      }
                    }}
                    onPointerUp={commitPendingSpacingDrag}
                    onTouchEnd={commitPendingSpacingDrag}
                    onPointerCancel={commitPendingSpacingDrag}
                    onBlur={commitPendingSpacingDrag}
                    className="w-full accent-sky-600 cursor-pointer"
                    dir="ltr"
                  />
                  <p className="text-[9.5px] text-slate-500">
                    القيمة 0px تحفظ الاتصال القياسي للحروف العربية؛ يمكنك التعديل مباشرة بأي وحدة (px / em).
                  </p>
                </div>

                {/* المسافة بين السطور */}
                <div className="space-y-1 pt-2 border-t border-slate-200/80 dark:border-slate-700">
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-bold text-slate-800 dark:text-slate-100">المسافة بين السطور</span>
                    <input
                      type="number"
                      step={0.05}
                      min={0.9}
                      max={3.5}
                      value={activeCaretLineSpacing}
                      onPointerDown={() => saveCurrentSelection()}
                      onChange={(e) => {
                        const n = parseFloat(e.target.value);
                        if (Number.isFinite(n)) {
                          applyUnifiedSpacing('lineSpacing', n, { scope: spacingScope, commit: true });
                        }
                      }}
                      className="w-16 text-center font-mono text-[11px] font-bold border border-slate-300 rounded-md px-1 py-0.5 bg-white"
                      dir="ltr"
                    />
                  </div>
                  <input
                    type="range"
                    min={1.0}
                    max={3.0}
                    step={0.05}
                    value={Math.max(1.0, Math.min(3.0, activeCaretLineSpacing))}
                    onPointerDown={() => {
                      saveCurrentSelection();
                      prepareSpacingAtomicOnce();
                    }}
                    onChange={(e) => {
                      const n = parseFloat(e.target.value);
                      if (Number.isFinite(n)) {
                        applyUnifiedSpacing('lineSpacing', n, { scope: spacingScope, commit: false });
                      }
                    }}
                    onPointerUp={commitPendingSpacingDrag}
                    onTouchEnd={commitPendingSpacingDrag}
                    onPointerCancel={commitPendingSpacingDrag}
                    onBlur={commitPendingSpacingDrag}
                    className="w-full accent-indigo-600 cursor-pointer"
                    dir="ltr"
                  />
                  <div className="grid grid-cols-6 gap-1 pt-0.5">
                    {[1.0, 1.15, 1.5, 2.0, 2.5, 3.0].map((v) => (
                      <button
                        key={v}
                        type="button"
                        onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                        onMouseDown={handleBtnMouseDown}
                        onClick={() => applyUnifiedSpacing('lineSpacing', v, { scope: spacingScope, commit: true })}
                        className={`py-1 rounded border text-[10px] font-mono font-bold cursor-pointer transition ${
                          activeCaretLineSpacing === v
                            ? 'bg-indigo-100 border-indigo-400 text-indigo-900'
                            : 'bg-white border-slate-200 hover:bg-sky-50 text-slate-700'
                        }`}
                      >
                        {v}
                      </button>
                    ))}
                  </div>
                </div>

                {/* التباعد بين الفقرات (بعد وقبل) */}
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 pt-2 border-t border-slate-200/80 dark:border-slate-700">
                  <div className="space-y-1">
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-bold text-slate-800 dark:text-slate-100">بعد الفقرة (pt)</span>
                      <input
                        type="number"
                        step={1}
                        min={0}
                        max={48}
                        value={activeCaretParagraphSpacingAfter}
                        onPointerDown={() => saveCurrentSelection()}
                        onChange={(e) => {
                          const n = parseFloat(e.target.value);
                          if (Number.isFinite(n)) {
                            applyUnifiedSpacing('paragraphAfter', n, { scope: spacingScope, commit: true });
                          }
                        }}
                        className="w-14 text-center font-mono text-[11px] font-bold border border-slate-300 rounded-md px-1 py-0.5 bg-white"
                        dir="ltr"
                      />
                    </div>
                    <input
                      type="range"
                      min={0}
                      max={36}
                      step={1}
                      value={Math.max(0, Math.min(36, activeCaretParagraphSpacingAfter))}
                      onPointerDown={() => {
                        saveCurrentSelection();
                        prepareSpacingAtomicOnce();
                      }}
                      onChange={(e) => {
                        const n = parseFloat(e.target.value);
                        if (Number.isFinite(n)) {
                          applyUnifiedSpacing('paragraphAfter', n, { scope: spacingScope, commit: false });
                        }
                      }}
                      onPointerUp={commitPendingSpacingDrag}
                      onTouchEnd={commitPendingSpacingDrag}
                      onPointerCancel={commitPendingSpacingDrag}
                      onBlur={commitPendingSpacingDrag}
                      className="w-full accent-teal-600 cursor-pointer"
                      dir="ltr"
                    />
                  </div>
                  <div className="space-y-1">
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-bold text-slate-800 dark:text-slate-100">قبل الفقرة (pt)</span>
                      <input
                        type="number"
                        step={1}
                        min={0}
                        max={48}
                        value={activeCaretParagraphSpacingBefore}
                        onPointerDown={() => saveCurrentSelection()}
                        onChange={(e) => {
                          const n = parseFloat(e.target.value);
                          if (Number.isFinite(n)) {
                            applyUnifiedSpacing('paragraphBefore', n, { scope: spacingScope, commit: true });
                          }
                        }}
                        className="w-14 text-center font-mono text-[11px] font-bold border border-slate-300 rounded-md px-1 py-0.5 bg-white"
                        dir="ltr"
                      />
                    </div>
                    <input
                      type="range"
                      min={0}
                      max={36}
                      step={1}
                      value={Math.max(0, Math.min(36, activeCaretParagraphSpacingBefore))}
                      onPointerDown={() => {
                        saveCurrentSelection();
                        prepareSpacingAtomicOnce();
                      }}
                      onChange={(e) => {
                        const n = parseFloat(e.target.value);
                        if (Number.isFinite(n)) {
                          applyUnifiedSpacing('paragraphBefore', n, { scope: spacingScope, commit: false });
                        }
                      }}
                      onPointerUp={commitPendingSpacingDrag}
                      onTouchEnd={commitPendingSpacingDrag}
                      onPointerCancel={commitPendingSpacingDrag}
                      onBlur={commitPendingSpacingDrag}
                      className="w-full accent-teal-600 cursor-pointer"
                      dir="ltr"
                    />
                  </div>
                </div>
              </div>

              {/* Word Spacing Section */}
              <div className="space-y-2 p-3 rounded-2xl bg-slate-50/90 dark:bg-slate-800/60 border border-slate-200/80 dark:border-slate-700">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-bold text-slate-800 dark:text-slate-100">تباعد الكلمات (Word Spacing)</span>
                  <div className="flex items-center gap-1" dir="ltr">
                    <input
                      type="number"
                      step={activeCaretWordSpacing.unit === 'em' ? 0.05 : 0.5}
                      min={-4}
                      max={40}
                      value={activeCaretWordSpacing.value}
                      onPointerDown={() => saveCurrentSelection()}
                      onChange={(e) => {
                        const n = parseFloat(e.target.value);
                        if (Number.isFinite(n)) {
                          applyUnifiedSpacing('wordSpacing', n, {
                            unit: activeCaretWordSpacing.unit,
                            scope: spacingScope,
                            commit: true,
                          });
                        }
                      }}
                      className="w-16 text-center font-mono text-[11px] font-bold border border-slate-300 rounded-md px-1 py-0.5 bg-white"
                    />
                    <select
                      value={activeCaretWordSpacing.unit}
                      onPointerDown={() => saveCurrentSelection()}
                      onChange={(e) => {
                        const nextUnit = e.target.value as 'px' | 'em' | 'pt';
                        applyUnifiedSpacing('wordSpacing', activeCaretWordSpacing.value, {
                          unit: nextUnit,
                          scope: spacingScope,
                          commit: true,
                        });
                      }}
                      className="border border-slate-300 rounded-md px-1 py-0.5 text-[10.5px] font-bold bg-white cursor-pointer"
                    >
                      <option value="px">px</option>
                      <option value="pt">pt</option>
                      <option value="em">em</option>
                    </select>
                  </div>
                </div>
                <input
                  type="range"
                  min={activeCaretWordSpacing.unit === 'em' ? -0.3 : -4}
                  max={activeCaretWordSpacing.unit === 'em' ? 1 : 20}
                  step={activeCaretWordSpacing.unit === 'em' ? 0.05 : 0.5}
                  value={activeCaretWordSpacing.value}
                  onPointerDown={() => {
                    saveCurrentSelection();
                    prepareSpacingAtomicOnce();
                  }}
                  onChange={(e) => {
                    const n = parseFloat(e.target.value);
                    if (Number.isFinite(n)) {
                      applyUnifiedSpacing('wordSpacing', n, {
                        unit: activeCaretWordSpacing.unit,
                        scope: spacingScope,
                        commit: false,
                      });
                    }
                  }}
                  onPointerUp={commitPendingSpacingDrag}
                  onTouchEnd={commitPendingSpacingDrag}
                  onPointerCancel={commitPendingSpacingDrag}
                  onBlur={commitPendingSpacingDrag}
                  className="w-full accent-amber-600 cursor-pointer"
                  dir="ltr"
                />
                <div className="grid grid-cols-6 gap-1">
                  {[
                    { label: '0', val: 0, unit: 'px' as const },
                    { label: '2px', val: 2, unit: 'px' as const },
                    { label: '4px', val: 4, unit: 'px' as const },
                    { label: '6px', val: 6, unit: 'px' as const },
                    { label: '0.15em', val: 0.15, unit: 'em' as const },
                    { label: '0.3em', val: 0.3, unit: 'em' as const },
                  ].map((preset) => (
                    <button
                      key={preset.label}
                      type="button"
                      onPointerDown={(e) => { e.preventDefault(); saveCurrentSelection(); }}
                      onMouseDown={handleBtnMouseDown}
                      onClick={() =>
                        applyUnifiedSpacing('wordSpacing', preset.val, {
                          unit: preset.unit,
                          scope: spacingScope,
                          commit: true,
                        })
                      }
                      className={`py-1 px-1 rounded border text-[9.5px] font-bold cursor-pointer transition ${
                        activeCaretWordSpacing.value === preset.val && activeCaretWordSpacing.unit === preset.unit
                          ? 'bg-amber-100 border-amber-400 text-amber-950'
                          : 'bg-white border-slate-200 hover:bg-sky-50 text-slate-700'
                      }`}
                    >
                      {preset.label}
                    </button>
                  ))}
                </div>
              </div>

              {/* A4 Line Fit & Smart Kashida Merge */}
              {renderLineFitSection(spacingScope)}
            </div>
          </div>,
          document.body
        )}

      <CustomFontsModal
        isOpen={customFontsModalState.open}
        initialMode={customFontsModalState.mode}
        onClose={() => setCustomFontsModalState((prev) => ({ ...prev, open: false }))}
        onApplyFont={(cssStack, weight) => handleFontSelect(cssStack, weight)}
      />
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
    prev.formatPainterMode !== next.formatPainterMode ||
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
    p.highlightColor === n.highlightColor &&
    p.paragraphBgColor === n.paragraphBgColor &&
    p.direction === n.direction &&
    p.firstLineIndent === n.firstLineIndent &&
    p.lineSpacing === n.lineSpacing &&
    p.paragraphSpacingBefore === n.paragraphSpacingBefore &&
    p.paragraphSpacingAfter === n.paragraphSpacingAfter &&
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
