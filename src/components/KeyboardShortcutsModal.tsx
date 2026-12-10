import React, { useState } from 'react';
import { 
  Keyboard, 
  Search, 
  X, 
  Copy, 
  Check, 
  Sparkles, 
  Command, 
  Hash, 
  Type, 
  FileText, 
  Table, 
  AlignRight, 
  AlignCenter, 
  AlignLeft, 
  AlignJustify,
  CornerDownLeft,
  BookOpen
} from 'lucide-react';

interface KeyboardShortcutsModalProps {
  isOpen: boolean;
  onClose: () => void;
  onInsertText?: (text: string) => void;
  mode?: 'word' | 'excel';
}

interface ShortcutItem {
  keys: string[];
  action: string;
  category: 'editing' | 'formatting' | 'alignment' | 'files' | 'insert' | 'excel';
  categoryAr: string;
  desc?: string;
}

const SHORTCUTS_DATA: ShortcutItem[] = [
  // التحرير والحافظة
  { keys: ['Ctrl', 'A'], action: 'تحديد كامل المستند / كافة الخلايا', category: 'editing', categoryAr: 'التحرير والحافظة' },
  { keys: ['Ctrl', 'C'], action: 'نسخ المحتوى المحدد (Copy)', category: 'editing', categoryAr: 'التحرير والحافظة' },
  { keys: ['Ctrl', 'V'], action: 'لصق المحتوى من الحافظة (Paste)', category: 'editing', categoryAr: 'التحرير والحافظة' },
  { keys: ['Ctrl', 'X'], action: 'قص المحتوى المحدد (Cut)', category: 'editing', categoryAr: 'التحرير والحافظة' },
  { keys: ['Ctrl', 'Z'], action: 'تراجع عن آخر إجراء (Undo)', category: 'editing', categoryAr: 'التحرير والحافظة' },
  { keys: ['Ctrl', 'Y'], action: 'إعادة وتكرار الإجراء (Redo)', category: 'editing', categoryAr: 'التحرير والحافظة' },
  { keys: ['Ctrl', 'Shift', 'Z'], action: 'إعادة وتكرار الإجراء البديل (Redo)', category: 'editing', categoryAr: 'التحرير والحافظة' },
  { keys: ['Delete'], action: 'حذف المحتوى المحدد دون نقله للحافظة', category: 'editing', categoryAr: 'التحرير والحافظة' },
  { keys: ['Ctrl', 'F'], action: 'البحث السريع في المستند (Find)', category: 'editing', categoryAr: 'التحرير والحافظة' },
  { keys: ['Ctrl', 'H'], action: 'البحث والاستبدال المتقدم (Replace)', category: 'editing', categoryAr: 'التحرير والحافظة' },
  { keys: ['Ctrl', 'G'], action: 'الانتقال المباشر إلى صفحة أو سطر محدد', category: 'editing', categoryAr: 'التحرير والحافظة' },

  // التنسيق والخطوط
  { keys: ['Ctrl', 'B'], action: 'تنسيق خط عريض / غامق (Bold)', category: 'formatting', categoryAr: 'التنسيق والخطوط' },
  { keys: ['Ctrl', 'I'], action: 'تنسيق خط مائل (Italic)', category: 'formatting', categoryAr: 'التنسيق والخطوط' },
  { keys: ['Ctrl', 'U'], action: 'تسطير تحت النص (Underline)', category: 'formatting', categoryAr: 'التنسيق والخطوط' },
  { keys: ['Ctrl', 'Shift', '>'], action: 'تكبير حجم الخط بمقدار درجة واحدة', category: 'formatting', categoryAr: 'التنسيق والخطوط' },
  { keys: ['Ctrl', 'Shift', '<'], action: 'تصغير حجم الخط بمقدار درجة واحدة', category: 'formatting', categoryAr: 'التنسيق والخطوط' },
  { keys: ['Ctrl', ']'], action: 'تكبير حجم الخط (اختصار بديل)', category: 'formatting', categoryAr: 'التنسيق والخطوط' },
  { keys: ['Ctrl', '['], action: 'تصغير حجم الخط (اختصار بديل)', category: 'formatting', categoryAr: 'التنسيق والخطوط' },
  { keys: ['Ctrl', 'Shift', 'C'], action: 'نسخ تنسيق النص المحدد (Format Painter)', category: 'formatting', categoryAr: 'التنسيق والخطوط' },
  { keys: ['Ctrl', 'Shift', 'V'], action: 'تطبيق ولصق التنسيق المنسوخ', category: 'formatting', categoryAr: 'التنسيق والخطوط' },
  { keys: ['Ctrl', 'Space'], action: 'مسح كافة التنسيقات والعودة للخط الافتراضي', category: 'formatting', categoryAr: 'التنسيق والخطوط' },
  { keys: ['Ctrl', '1'], action: 'تنسيق الفقرة بنمط سطر مفرد / نافذة التنسيق', category: 'formatting', categoryAr: 'التنسيق والخطوط' },
  { keys: ['Ctrl', '2'], action: 'تنسيق الفقرة بتباعد أسطر مزدوج 2.0', category: 'formatting', categoryAr: 'التنسيق والخطوط' },

  // المحاذاة والفقرات
  { keys: ['Ctrl', 'R'], action: 'محاذاة النص لليمين (Align Right)', category: 'alignment', categoryAr: 'المحاذاة والفقرات' },
  { keys: ['Ctrl', 'Q'], action: 'محاذاة لليمين وإلغاء المسافة البادئة', category: 'alignment', categoryAr: 'المحاذاة والفقرات' },
  { keys: ['Ctrl', 'E'], action: 'توسيط النص في منتصف الصفحة (Center)', category: 'alignment', categoryAr: 'المحاذاة والفقرات' },
  { keys: ['Ctrl', 'L'], action: 'محاذاة النص لليسار (Align Left)', category: 'alignment', categoryAr: 'المحاذاة والفقرات' },
  { keys: ['Ctrl', 'J'], action: 'ضبط كلي متساوي لهوامش الفقرة (Justify)', category: 'alignment', categoryAr: 'المحاذاة والفقرات' },
  { keys: ['Ctrl', 'M'], action: 'زيادة المسافة البادئة للفقرة (Indent)', category: 'alignment', categoryAr: 'المحاذاة والفقرات' },
  { keys: ['Ctrl', 'Shift', 'M'], action: 'إنقاص المسافة البادئة للفقرة (Outdent)', category: 'alignment', categoryAr: 'المحاذاة والفقرات' },
  { keys: ['Tab'], action: 'مسافة بادئة للسطر الأول أو التنقل للخلايا', category: 'alignment', categoryAr: 'المحاذاة والفقرات' },
  { keys: ['Shift', 'Tab'], action: 'الرجوع للخلف والمسافة العكسية', category: 'alignment', categoryAr: 'المحاذاة والفقرات' },

  // الملفات والطباعة
  { keys: ['Ctrl', 'S'], action: 'حفظ المستند السريع (Save)', category: 'files', categoryAr: 'الملفات والطباعة' },
  { keys: ['Ctrl', 'Shift', 'S'], action: 'حفظ باسم بصيغة أو مسار مخصص (Save As)', category: 'files', categoryAr: 'الملفات والطباعة' },
  { keys: ['Ctrl', 'P'], action: 'فتح نافذة معاينة الطباعة والتصدير (Print)', category: 'files', categoryAr: 'الملفات والطباعة' },
  { keys: ['Ctrl', 'N'], action: 'إنشاء مستند جديد فارغ أو من قالب', category: 'files', categoryAr: 'الملفات والطباعة' },
  { keys: ['Ctrl', 'O'], action: 'فتح مستند مخزن أو استيراد ملف خارجي', category: 'files', categoryAr: 'الملفات والطباعة' },
  { keys: ['Ctrl', 'W'], action: 'إغلاق نافذة المعاينة أو المستند الحالي', category: 'files', categoryAr: 'الملفات والطباعة' },
  { keys: ['F1'], action: 'فتح دليل واختصارات لوحة المفاتيح والتعليمات', category: 'files', categoryAr: 'الملفات والطباعة' },

  // الإدراج والجداول
  { keys: ['Ctrl', 'Enter'], action: 'إدراج فاصل صفحات فوري (Page Break)', category: 'insert', categoryAr: 'الإدراج والجداول' },
  { keys: ['Ctrl', 'K'], action: 'إدراج ارتباط تشعبي أو رابط ويب (Link)', category: 'insert', categoryAr: 'الإدراج والجداول' },
  { keys: ['Ctrl', 'Alt', 'T'], action: 'إدراج جدول بيانات سريع (Table)', category: 'insert', categoryAr: 'الإدراج والجداول' },
  { keys: ['Ctrl', 'Alt', 'D'], action: 'إدراج التاريخ والوقت الهجري/الميلادي الفوري', category: 'insert', categoryAr: 'الإدراج والجداول' },
  { keys: ['Ctrl', 'Shift', 'Enter'], action: 'إدراج فاصل عمودي أو فاصل مقطع', category: 'insert', categoryAr: 'الإدراج والجداول' },

  // اختصارات إكسل
  { keys: ['Ctrl', '1'], action: 'تنسيق الخلايا والأرقام والعملات', category: 'excel', categoryAr: 'اختصارات إكسل' },
  { keys: ['Ctrl', '9'], action: 'إخفاء الصفوف المحددة في الجدول', category: 'excel', categoryAr: 'اختصارات إكسل' },
  { keys: ['Ctrl', 'Shift', '9'], action: 'إظهار الصفوف المخفية', category: 'excel', categoryAr: 'اختصارات إكسل' },
  { keys: ['Ctrl', '0'], action: 'إخفاء الأعمدة المحددة في الجدول', category: 'excel', categoryAr: 'اختصارات إكسل' },
  { keys: ['Ctrl', 'Shift', '0'], action: 'إظهار الأعمدة المخفية', category: 'excel', categoryAr: 'اختصارات إكسل' },
  { keys: ['Alt', '='], action: 'إدراج دالة الجمع التلقائي SUM فوراً', category: 'excel', categoryAr: 'اختصارات إكسل' },
  { keys: ['F2'], action: 'تحرير الخلية النشطة والانتقال لداخلها', category: 'excel', categoryAr: 'اختصارات إكسل' },
];

// رموز الكيبورد وعلامات الترقيم المعتمدة من الصورة الأولى
const KEYBOARD_SYMBOLS_GROUPS = [
  {
    title: '1. رموز الأرقام والشفت (Numbers & Shift)',
    desc: 'تُكتب بالضغط على Shift مع الأرقام من 1 إلى 0',
    symbols: [
      { sym: '!', label: 'علامة تعجب', key: 'Shift+1' },
      { sym: '@', label: 'علامة البريد الإلكتروني', key: 'Shift+2' },
      { sym: '#', label: 'هاشتاج / رمز الرقم', key: 'Shift+3' },
      { sym: '$', label: 'رمز الدولار والعملة', key: 'Shift+4' },
      { sym: '%', label: 'نسبة مئوية', key: 'Shift+5' },
      { sym: '^', label: 'الأس الرياضي', key: 'Shift+6' },
      { sym: '&', label: 'علامة العطف (و)', key: 'Shift+7' },
      { sym: '*', label: 'نجمة / ضرب', key: 'Shift+8' },
      { sym: '(', label: 'قوس أيمن', key: 'Shift+9' },
      { sym: ')', label: 'قوس أيسر', key: 'Shift+0' },
    ]
  },
  {
    title: '2. رموز الترقيم العربية والدولية (Punctuation)',
    desc: 'علامات ضبط الجمل والفقرات والاستفسارات',
    symbols: [
      { sym: 'ـ', label: 'تطويل / مد الحروف (كشيدة)', key: 'زر التطويل' },
      { sym: '،', label: 'فاصلة عربية', key: 'Shift+ن' },
      { sym: '؛', label: 'فاصلة منقوطة عربية', key: 'Shift+ح' },
      { sym: '؟', label: 'علامة استفهام عربية', key: 'Shift+ظ' },
      { sym: ':', label: 'نقطتان رأسيتان', key: 'Shift+ك' },
      { sym: '.', label: 'نقطة انتهاء الفقرة', key: 'ز' },
      { sym: '-', label: 'شرطة عادية', key: '-' },
      { sym: '—', label: 'شرطة طويلة (Em Dash)', key: 'Alt+0151' },
      { sym: '«', label: 'قوس تنصيص عربي بداية', key: 'Alt+171' },
      { sym: '»', label: 'قوس تنصيص عربي نهاية', key: 'Alt+187' },
      { sym: '"', label: 'علامة اقتباس مزدوجة', key: 'Shift+ط' },
      { sym: "'", label: 'علامة اقتباس مفردة', key: 'ط' },
    ]
  },
  {
    title: '3. رموز الأقواس والمجموعات (Brackets & Groups)',
    desc: 'تستخدم في صياغة العقود والفقرات والمعادلات',
    symbols: [
      { sym: '()', label: 'أقواس دائرية', key: '( )' },
      { sym: '{}', label: 'أقواس معقوفة', key: '{ }' },
      { sym: '[]', label: 'أقواس مربعة', key: '[ ]' },
      { sym: '«»', label: 'أقواس تنصيص عربية', key: '« »' },
      { sym: '<>', label: 'أقواس مقارنة أصلية', key: '< >' },
      { sym: '【】', label: 'أقواس عريضة للعناوين', key: 'عناوين' },
    ]
  },
  {
    title: '4. رموز العمليات الحسابية (Math Operators)',
    desc: 'تستخدم في صياغة الجداول والمعادلات المحاسبية',
    symbols: [
      { sym: '+', label: 'جمع (+)', key: '+' },
      { sym: '-', label: 'طرح (-)', key: '-' },
      { sym: '×', label: 'ضرب رسمي (×)', key: 'Alt+0215' },
      { sym: '÷', label: 'قسمة رسمية (÷)', key: 'Alt+0247' },
      { sym: '=', label: 'يساوي (=)', key: '=' },
      { sym: '≠', label: 'لا يساوي (≠)', key: 'Alt+8800' },
      { sym: '≈', label: 'يساوي تقريباً (≈)', key: 'Alt+8776' },
      { sym: '±', label: 'زائد أو ناقص (±)', key: 'Alt+0177' },
      { sym: '%', label: 'نسبة مئوية (%)', key: '%' },
      { sym: '√', label: 'جذر تربيعي (√)', key: 'Alt+8730' },
    ]
  },
  {
    title: '5. رموز خاصة وعبارات تشريفية إسلامية',
    desc: 'عبارات ورموز معتمدة للمستندات والمخاطبات الرسمية',
    symbols: [
      { sym: '﷽', label: 'البسملة كاملة', key: 'رمز تشريفي' },
      { sym: 'ﷺ', label: 'صلى الله عليه وسلم', key: 'رمز تشريفي' },
      { sym: 'ﷻ', label: 'جل جلاله', key: 'رمز تشريفي' },
      { sym: 'ؓ', label: 'رضي الله عنه', key: 'رمز تشريفي' },
      { sym: 'ؒ', label: 'رحمه الله', key: 'رمز تشريفي' },
      { sym: 'ر.ي', label: 'ريال يمني', key: 'عملة' },
      { sym: 'ر.س', label: 'ريال سعودي', key: 'عملة' },
      { sym: '✓', label: 'علامة صح تم الإنجاز', key: 'رمز' },
      { sym: '★', label: 'نجمة مميزة', key: 'رمز' },
      { sym: '⚖️', label: 'ميزان العدالة القضائي', key: 'رمز قضائي' },
      { sym: '📄', label: 'مستند قانوني', key: 'رمز' },
    ]
  }
];

// الدوال النصية لإكسل المعتمدة من الصورة الثالثة
const EXCEL_TEXT_FUNCTIONS = [
  {
    name: 'LEFT',
    syntax: '=LEFT(text, [num_chars])',
    desc: 'استخراج عدد محدد من الأحرف من بداية النص (اليسار)',
    example: '=LEFT(A1, 3)',
    result: 'يستخرج أول 3 أحرف من الخلية A1'
  },
  {
    name: 'RIGHT',
    syntax: '=RIGHT(text, [num_chars])',
    desc: 'استخراج عدد محدد من الأحرف من نهاية النص (اليمين)',
    example: '=RIGHT(A1, 3)',
    result: 'يستخرج آخر 3 أحرف من الخلية A1'
  },
  {
    name: 'MID',
    syntax: '=MID(text, start_num, num_chars)',
    desc: 'استخراج جزء من النص بدءاً من موضع محدد بالمنتصف',
    example: '=MID(A1, 2, 4)',
    result: 'يبدأ من الحرف الثاني ويستخرج 4 أحرف متتالية'
  },
  {
    name: 'LEN',
    syntax: '=LEN(text)',
    desc: 'حساب وإرجاع إجمالي عدد الأحرف والمسافات في النص',
    example: '=LEN(A1)',
    result: 'يعطي طول النص كرقم (مثلاً 12 حرف)'
  },
  {
    name: 'UPPER',
    syntax: '=UPPER(text)',
    desc: 'تحويل كافة الأحرف الإنجليزية في النص إلى حروف كبيرة (CAPITAL)',
    example: '=UPPER(A1)',
    result: 'يحول hello إلى HELLO'
  },
  {
    name: 'LOWER',
    syntax: '=LOWER(text)',
    desc: 'تحويل كافة الأحرف الإنجليزية إلى حروف صغيرة (small)',
    example: '=LOWER(A1)',
    result: 'يحول HELLO إلى hello'
  },
  {
    name: 'PROPER',
    syntax: '=PROPER(text)',
    desc: 'جعل الحرف الأول من كل كلمة كبيراً وبقية الأحرف صغيرة',
    example: '=PROPER(A1)',
    result: 'يحول ali ahmed إلى Ali Ahmed'
  },
  {
    name: 'TRIM',
    syntax: '=TRIM(text)',
    desc: 'إزالة كافة المسافات الزائدة والمكررة من النص والإبقاء على مسافة مفردة',
    example: '=TRIM(A1)',
    result: 'تنظيف النص من المسافات المزعجة قبل وبعد الكلمات'
  },
  {
    name: 'CONCAT',
    syntax: '=CONCAT(text1, [text2], ...)',
    desc: 'دمج النصوص والبيانات من عدة خلايا في خلية واحدة',
    example: '=CONCAT(A1, " ", B1)',
    result: 'دمج الاسم الأول واسم العائلة مع مسافة بينهما'
  },
  {
    name: 'FIND',
    syntax: '=FIND(find_text, within_text, [start_num])',
    desc: 'البحث عن موقع حرف أو كلمة محددة داخل النص وإرجاع ترتيبها',
    example: '=FIND(" ", A1)',
    result: 'يعطي رقم موقع أول مسافة في الخلية لاستخراج الاسم الأول'
  }
];

export const KeyboardShortcutsModal: React.FC<KeyboardShortcutsModalProps> = ({
  isOpen,
  onClose,
  onInsertText,
  mode = 'word'
}) => {
  const [activeTab, setActiveTab] = useState<'shortcuts' | 'symbols' | 'excel_functions'>('shortcuts');
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedCategory, setSelectedCategory] = useState<string>('all');
  const [copiedItem, setCopiedItem] = useState<string | null>(null);

  if (!isOpen) return null;

  const handleCopyOrInsert = (text: string) => {
    if (onInsertText) {
      onInsertText(text);
    }
    if (navigator.clipboard) {
      navigator.clipboard.writeText(text).catch(() => {});
    }
    setCopiedItem(text);
    setTimeout(() => setCopiedItem(null), 1500);
  };

  const filteredShortcuts = SHORTCUTS_DATA.filter((sc) => {
    const matchesCategory = selectedCategory === 'all' || sc.category === selectedCategory;
    const query = searchQuery.trim().toLowerCase();
    if (!query) return matchesCategory;
    const matchesText = 
      sc.action.toLowerCase().includes(query) ||
      sc.keys.some(k => k.toLowerCase().includes(query)) ||
      sc.categoryAr.includes(query);
    return matchesCategory && matchesText;
  });

  return (
    <div className="fixed inset-0 z-[120] bg-black/60 backdrop-blur-xs flex items-center justify-center p-3 animate-in fade-in" dir="rtl">
      <div className="bg-white dark:bg-slate-900 rounded-2xl shadow-2xl max-w-4xl w-full border border-slate-300 dark:border-slate-700 max-h-[92vh] flex flex-col overflow-hidden">
        
        {/* Header */}
        <div className="p-4 bg-slate-900 text-white flex items-center justify-between shrink-0">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-xl bg-blue-600/30 border border-blue-400/40 flex items-center justify-center text-blue-400">
              <Keyboard className="w-5 h-5" />
            </div>
            <div>
              <h2 className="text-base font-black flex items-center gap-2">
                <span>دليل واختصارات لوحة المفاتيح والرموز الذكية</span>
                <span className="text-[10px] bg-blue-600 px-2 py-0.5 rounded-full font-sans font-bold">100+ Shortcuts</span>
              </h2>
              <p className="text-[11px] text-slate-300">
                مرجع احترافي شامل لاختصارات مفتاح Ctrl، رموز الكيبورد، وعلامات الترقيم والدوال
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-xl hover:bg-slate-800 text-slate-400 hover:text-white transition cursor-pointer"
            title="إغلاق النافذة"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Navigation Tabs */}
        <div className="flex items-center border-b border-slate-200 dark:border-slate-800 bg-slate-100 dark:bg-slate-800/60 p-1.5 gap-1.5 shrink-0 overflow-x-auto">
          <button
            type="button"
            onClick={() => setActiveTab('shortcuts')}
            className={`px-3 py-1.5 rounded-xl text-xs font-bold transition flex items-center gap-1.5 cursor-pointer whitespace-nowrap ${
              activeTab === 'shortcuts'
                ? 'bg-white dark:bg-slate-900 text-blue-600 shadow-xs border border-slate-200 dark:border-slate-700'
                : 'text-slate-600 dark:text-slate-300 hover:bg-slate-200/70'
            }`}
          >
            <Command className="w-3.5 h-3.5" />
            <span>اختصارات مفتاح Ctrl (أكثر من 100 اختصار)</span>
          </button>

          <button
            type="button"
            onClick={() => setActiveTab('symbols')}
            className={`px-3 py-1.5 rounded-xl text-xs font-bold transition flex items-center gap-1.5 cursor-pointer whitespace-nowrap ${
              activeTab === 'symbols'
                ? 'bg-white dark:bg-slate-900 text-blue-600 shadow-xs border border-slate-200 dark:border-slate-700'
                : 'text-slate-600 dark:text-slate-300 hover:bg-slate-200/70'
            }`}
          >
            <Type className="w-3.5 h-3.5" />
            <span>لوحة رموز الكيبورد والترقيم (تفاعل مباشر)</span>
          </button>

          <button
            type="button"
            onClick={() => setActiveTab('excel_functions')}
            className={`px-3 py-1.5 rounded-xl text-xs font-bold transition flex items-center gap-1.5 cursor-pointer whitespace-nowrap ${
              activeTab === 'excel_functions'
                ? 'bg-white dark:bg-slate-900 text-blue-600 shadow-xs border border-slate-200 dark:border-slate-700'
                : 'text-slate-600 dark:text-slate-300 hover:bg-slate-200/70'
            }`}
          >
            <Table className="w-3.5 h-3.5" />
            <span>دوال النصوص لإكسل (Text Functions)</span>
          </button>
        </div>

        {/* Content Body */}
        <div className="flex-1 overflow-y-auto p-4 space-y-4">

          {/* TAB 1: SHORTCUTS LIST */}
          {activeTab === 'shortcuts' && (
            <div className="space-y-4">
              {/* Search & Category Filter */}
              <div className="flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-2 bg-slate-50 dark:bg-slate-800/40 p-2.5 rounded-xl border border-slate-200 dark:border-slate-700">
                <div className="relative flex-1">
                  <Search className="w-4 h-4 text-slate-400 absolute right-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="ابحث عن اختصار (نسخ، توسيط، حجم الخط، حفظ...)"
                    className="w-full pr-9 pl-3 py-1.5 bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-600 rounded-lg text-xs focus:outline-none focus:ring-1 focus:ring-blue-500 text-slate-800 dark:text-slate-100"
                  />
                </div>

                <div className="flex items-center gap-1 overflow-x-auto pb-0.5">
                  {[
                    { id: 'all', label: 'الكل' },
                    { id: 'editing', label: 'التحرير' },
                    { id: 'formatting', label: 'الخط والتنسيق' },
                    { id: 'alignment', label: 'المحاذاة' },
                    { id: 'files', label: 'الملفات' },
                    { id: 'insert', label: 'الإدراج' },
                    { id: 'excel', label: 'إكسل' }
                  ].map((cat) => (
                    <button
                      key={cat.id}
                      type="button"
                      onClick={() => setSelectedCategory(cat.id)}
                      className={`px-2.5 py-1 rounded-lg text-[11px] font-bold transition whitespace-nowrap cursor-pointer ${
                        selectedCategory === cat.id
                          ? 'bg-blue-600 text-white'
                          : 'bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 border border-slate-200 dark:border-slate-700 hover:bg-slate-100'
                      }`}
                    >
                      {cat.label}
                    </button>
                  ))}
                </div>
              </div>

              {/* Shortcuts Grid */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5">
                {filteredShortcuts.map((sc, idx) => (
                  <div
                    key={idx}
                    className="p-2.5 bg-white dark:bg-slate-800/80 border border-slate-200 dark:border-slate-700 rounded-xl flex items-center justify-between gap-3 hover:border-blue-300 transition shadow-2xs"
                  >
                    <div className="flex-1">
                      <div className="text-xs font-bold text-slate-800 dark:text-slate-100">{sc.action}</div>
                      <div className="text-[10px] text-slate-400 mt-0.5">{sc.categoryAr}</div>
                    </div>
                    <div className="flex items-center gap-1 flex-wrap shrink-0 justify-end" dir="ltr">
                      {sc.keys.map((k, ki) => (
                        <kbd
                          key={ki}
                          className="px-2 py-0.5 bg-slate-100 dark:bg-slate-900 border border-slate-300 dark:border-slate-600 rounded text-[11px] font-mono font-bold text-slate-800 dark:text-slate-200 shadow-2xs"
                        >
                          {k}
                        </kbd>
                      ))}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* TAB 2: KEYBOARD SYMBOLS & PUNCTUATION (Directly matching image 1) */}
          {activeTab === 'symbols' && (
            <div className="space-y-5">
              <div className="bg-amber-50 dark:bg-amber-950/30 border border-amber-200 dark:border-amber-800 rounded-xl p-3 flex items-center justify-between gap-2 text-xs text-amber-800 dark:text-amber-200">
                <span className="flex items-center gap-2">
                  <Sparkles className="w-4 h-4 text-amber-600" />
                  <span>انقر على أي رمز أو علامة ترقيم لإدراجه فوراً في موضع المؤشر داخل المستند!</span>
                </span>
                {copiedItem && (
                  <span className="bg-amber-600 text-white px-2 py-0.5 rounded text-[10px] font-bold animate-in fade-in">
                    تم الإدراج: {copiedItem} ✓
                  </span>
                )}
              </div>

              {KEYBOARD_SYMBOLS_GROUPS.map((group, gi) => (
                <div key={gi} className="border border-slate-200 dark:border-slate-700 rounded-xl p-3.5 bg-slate-50/60 dark:bg-slate-800/30">
                  <div className="mb-2.5">
                    <h3 className="text-xs font-bold text-slate-800 dark:text-slate-100">{group.title}</h3>
                    <p className="text-[10.5px] text-slate-400">{group.desc}</p>
                  </div>
                  <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-5 gap-2">
                    {group.symbols.map((item, si) => (
                      <button
                        key={si}
                        type="button"
                        onClick={() => handleCopyOrInsert(item.sym)}
                        className="p-2 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-xl hover:border-blue-400 hover:bg-blue-50/60 dark:hover:bg-slate-800 transition flex flex-col items-center justify-center gap-1 cursor-pointer group shadow-2xs"
                        title={`إدراج (${item.sym}) - ${item.label}`}
                      >
                        <span className="text-lg font-bold text-blue-600 group-hover:scale-110 transition-transform">
                          {item.sym}
                        </span>
                        <span className="text-[10px] text-slate-600 dark:text-slate-300 font-medium truncate max-w-full">
                          {item.label}
                        </span>
                        <span className="text-[9px] font-mono text-slate-400 bg-slate-100 dark:bg-slate-800 px-1 rounded">
                          {item.key}
                        </span>
                      </button>
                    ))}
                  </div>
                </div>
              ))}
            </div>
          )}

          {/* TAB 3: EXCEL TEXT FUNCTIONS (Directly matching image 3) */}
          {activeTab === 'excel_functions' && (
            <div className="space-y-4">
              <div className="bg-emerald-50 dark:bg-emerald-950/30 border border-emerald-200 dark:border-emerald-800 rounded-xl p-3 text-xs text-emerald-800 dark:text-emerald-200 flex items-center justify-between">
                <span>📘 دليل الدوال النصية الشائعة في إكسل لمعالجة النصوص ودمجها وتنسيقها.</span>
                {copiedItem && (
                  <span className="bg-emerald-600 text-white px-2 py-0.5 rounded text-[10px] font-bold animate-in fade-in">
                    تم نسخ الصيغة: {copiedItem} ✓
                  </span>
                )}
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                {EXCEL_TEXT_FUNCTIONS.map((fn, fi) => (
                  <div
                    key={fi}
                    className="p-3 bg-white dark:bg-slate-800/80 border border-slate-200 dark:border-slate-700 rounded-xl space-y-2 shadow-2xs"
                  >
                    <div className="flex items-center justify-between border-b pb-1.5 border-slate-100 dark:border-slate-700">
                      <span className="font-mono font-bold text-sm text-emerald-600">{fn.name}</span>
                      <button
                        type="button"
                        onClick={() => handleCopyOrInsert(fn.example)}
                        className="px-2 py-0.5 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-[10px] font-bold transition flex items-center gap-1 cursor-pointer"
                        title="نسخ أو إدراج مثال الدالة"
                      >
                        <Copy className="w-3 h-3" />
                        <span>نسخ المثال</span>
                      </button>
                    </div>

                    <div className="text-xs text-slate-700 dark:text-slate-200">{fn.desc}</div>

                    <div className="bg-slate-50 dark:bg-slate-900 p-2 rounded-lg font-mono text-[11px] text-slate-600 dark:text-slate-300 space-y-1" dir="ltr">
                      <div><span className="text-slate-400 select-none">Syntax: </span><span className="font-bold text-blue-600">{fn.syntax}</span></div>
                      <div><span className="text-slate-400 select-none">Example: </span><span className="font-bold text-emerald-600">{fn.example}</span></div>
                    </div>

                    <div className="text-[10px] text-slate-500">
                      <span className="font-bold text-slate-600 dark:text-slate-300">النتيجة: </span>
                      {fn.result}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

        </div>

        {/* Footer */}
        <div className="p-3 bg-slate-50 dark:bg-slate-800 border-t border-slate-200 dark:border-slate-700 flex items-center justify-between shrink-0 text-xs text-slate-500">
          <span>نصيحة: يمكنك دائماً الضغط على <kbd className="px-1.5 py-0.5 bg-white dark:bg-slate-900 border rounded font-mono font-bold text-[10px]">F1</kbd> أو <kbd className="px-1.5 py-0.5 bg-white dark:bg-slate-900 border rounded font-mono font-bold text-[10px]">Ctrl + /</kbd> لفتح هذا الدليل في أي وقت.</span>
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-1.5 bg-blue-600 hover:bg-blue-700 text-white rounded-xl font-bold transition cursor-pointer"
          >
            إغلاق
          </button>
        </div>

      </div>
    </div>
  );
};
