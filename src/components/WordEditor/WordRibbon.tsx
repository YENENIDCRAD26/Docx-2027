import React, { useState, useRef, useEffect, useMemo } from 'react';
import { WordDocumentState, WordRibbonTab } from '../../types';
import {
  clearFormattingInParagraphs,
  cleanupExtraWhitespaceInWord,
  findAndReplaceInWord,
  hasActiveWordTextSelection,
  captureWordSelectionSnapshot,
  type WordSelectionSnapshot,
} from '../../utils/formattingUtils';
import { PageBordersModal } from './PageBordersModal';
import { PageBackgroundMenuContent } from './PageBackgroundMenuContent';
import { PageFillEffectsModal } from './PageFillEffectsModal';
import { LayoutRibbonDispatcher as ActiveLayoutRibbon } from './LayoutRibbonDispatcher';
import { DesignToolbar } from './DesignToolbar';
import { ReviewToolbar } from './ReviewToolbar';
import { useSmartSpellChecker } from '../../hooks/useSmartSpellChecker';
import {
  calculateUnifiedPaperDimensionsAndScale,
  calculateUnifiedDocumentPagesWithMeta,
  getUnifiedMarginsCm,
  reassembleLinkedDocumentHtml,
  mergeLinkedFlowHtml,
  MANUAL_PAGE_BREAK_HTML,
  ensureDocumentFontsLoaded,
} from '../../utils/paperDimensions';
import { isHandwritingFontFamily } from '../../utils/excelCalculations';
import { normalizeEditorListsDirection } from '../../utils/wordHtmlNormalizer';
import {
  RecentFontEntry,
  RECENT_FONTS_UPDATED_EVENT,
  buildRecentFontKey,
  loadRecentFonts,
  normalizeFontPrimaryName,
  recordRecentFontUsage,
} from '../../utils/recentFonts';
import {
  CUSTOM_FONTS_UPDATED_EVENT,
  type CustomFontRecord,
  getInstalledCustomFonts,
} from '../../utils/customFontsManager';
import { CustomFontsModal } from './CustomFontsModal';
import { 
  COURT_APPEAL_MEMO_HTML, 
  SNIPPETS_LEGAL,
  generateCustomLegalSectionHtml
} from '../../data/initialData';
import { 
  exportWordAsDocx, 
  exportWordAsDoc, 
  exportWordAsTxt, 
  exportWordAsHtml, 
  exportWordAsRtf,
  exportWordAsDotx,
  exportWordAsDot,
  exportWordAsDocm,
  exportWordAsPdf
} from '../../utils/fileHandlers';
import { 
  Bold, 
  Italic, 
  Underline, 
  Strikethrough, 
  Subscript, 
  Superscript, 
  AlignRight, 
  AlignCenter, 
  AlignLeft, 
  AlignJustify, 
  List, 
  ListOrdered, 
  Plus, 
  Minus, 
  FolderOpen, 
  Save, 
  Download, 
  Printer, 
  Table as TableIcon, 
  Image as ImageIcon, 
  Shapes, 
  Minus as DividerIcon, 
  Link2, 
  Columns, 
  Palette, 
  Check, 
  FilePlus, 
  BookOpen, 
  Sliders, 
  ScrollText, 
  ChevronDown, 
  ChevronRight,
  ChevronLeft,
  Sparkles, 
  Layout, 
  Square,
  Stamp, 
  Tag, 
  Undo2,
  Redo2,
  Search,
  Sigma,
  Indent,
  Outdent,
  Type,
  FileCheck,
  ChevronUp,
  SlidersHorizontal,
  BookmarkPlus,
  Trash2,
  Eye,
  EyeOff,
  History,
  PaintBucket,
  Paintbrush,
  Scissors,
  FileText,
  Layers,
  Settings2,
  RotateCw,
  Hash,
  Share2,
  FileDown,
  FolderArchive,
  Smartphone,
  HardDrive,
  Copy,
  QrCode,
  Mail,
  Info,
  FileCode,
  Award,
  Scale,
  X,
  Eraser,
  Highlighter,
  ShieldCheck,
  Clock,
  ArrowUp,
  ArrowDown,
  Rows2,
  BookmarkCheck,
  ArrowLeftRight,
  FileSpreadsheet,
  Crop,
  Sun,
  Contrast,
  Move,
  Lock,
  Unlock,
  Circle,
  Triangle,
  Hexagon,
  Octagon,
  Diamond,
  Star,
  Heart,
  FlipHorizontal,
  FlipVertical,
  Wand2,
  Brush,
  WrapText,
  Merge,
  Split,
  Grid3X3,
  ArrowUpDown,
  Maximize2,
  Minimize2,
  MousePointerClick,
  ScanLine
} from 'lucide-react';
import {
  ActiveWordImageFormatState,
  DEFAULT_IMAGE_FORMAT_STATE,
  ImageShapeType,
} from '../../utils/imageProcessing';
import {
  ActiveWordTableFormatState,
  DEFAULT_TABLE_FORMAT_STATE,
  WORD_TABLE_STYLE_PRESETS,
  TableHAlign,
  TableVAlign,
} from '../../utils/tableProcessing';
import { TextColorPickerDropdown } from './TextColorPicker';
import { DocumentMenuModal } from '../DocumentMenuModal';
import { WordHomeTab } from './WordHomeTab';
import { TocStylePreset } from '../../utils/tableOfContents';
import { Office2026InsertRibbon, AiDesignAssetPatch } from './Office2026InsertRibbon';
import type { ShapeCatalogItem } from '../../utils/shapeCatalog';
import {
  EXTERNAL_AI_PLATFORMS,
  ExternalAiPlatformId,
  launchExternalAiPlatform,
} from '../../utils/externalAiPlatforms';

interface WordRibbonProps {
  activeTab: WordRibbonTab;
  onSelectTab: (tab: WordRibbonTab) => void;
  docState: WordDocumentState;
  getLatestDocState?: () => WordDocumentState;
  activeHomeMenu?: { id: any; rect: DOMRect } | null;
  setActiveHomeMenu?: (menu: { id: any; rect: DOMRect } | null) => void;
  onUpdateDoc: (partial: Partial<WordDocumentState>) => void;
  onExecCommand: (cmd: string, val?: string) => void;
  onInsertTable: (rows: number, cols: number) => void;
  onInsertImage: () => void;
  onInsertShape: (shape: string) => void;
  onInsertShapeHtml?: (html: string, item?: ShapeCatalogItem) => void;
  onBeforeOpenShapes?: () => void;
  onInsertSymbol?: (symbol: string) => void;
  onInsertLine: () => void;
  onInsertLink: () => void;
  onNewDocument: () => void;
  onOpenDocument: () => void;
  onSaveDocument: () => void;
  onSaveAsDocument?: () => void;
  onExportDoc: () => void;
  onExportPdf: () => void;
  onPrint: () => void;
  onAddNewPage?: (position?: 'end' | 'cursor') => void;
  onDeletePage?: () => void;
  onResetTo5Pages?: () => void;
  onInsertPageBreak?: () => void;
  onRemoveManualPageBreaks?: () => void;
  onToggleFormattingMarks?: () => void;
  onTableAction?: (action: string, value?: string) => void;
  onImageAction?: (action: string, value?: string) => void;
  onOpenProofreader?: () => void;
  onOpenRevisionHistory?: () => void;
  onOpenSimulator?: () => void;
  onTriggerHeaderEdit?: () => void;
  onTriggerFooterEdit?: () => void;
  onOpenTemplates?: () => void;
  onShareDocument?: () => void;
  onOpenPermissionsModal?: () => void;
  onInsertToc?: (stylePreset?: TocStylePreset) => void;
  onUpdateToc?: () => void;
  onOpenRecentDocsModal?: () => void;
  onSaveCurrentAsDefault?: () => void;
  onUndo?: () => void;
  onRedo?: () => void;
  canUndo?: boolean;
  canRedo?: boolean;
  undoCount?: number;
  redoCount?: number;
  isTableActive?: boolean;
  activeTableState?: ActiveWordTableFormatState | null;
  isImageActive?: boolean;
  activeImageState?: ActiveWordImageFormatState | null;
  onOpenWordExcelSync?: () => void;
  onQuickInsertSyncSummary?: () => void;
  onOpenXlsxDocument?: () => void;
  onOpenPdfDocument?: () => void;
  onOpenScanner?: () => void;
  onOpenLocalStorage?: () => void;
  onToggleUnifiedTopBar?: () => void;
  onBottomHeightChange?: (heightPx: number) => void;
  isBarsHidden?: boolean;
  onToggleBarsHidden?: () => void;
  keyboardHeight?: number;
  onApplyAiSuggestion?: (suggestion: string) => void;
  onOpenWordAi?: (initialTab?: 'rewrite' | 'draft' | 'chat' | 'extract' | 'external', initialAction?: string) => void;
  onQuickImportAiEnhancement?: () => void;
  onOpenPlatformMiniWindow?: (platform: ExternalAiPlatformId) => void;
  onClosePlatformMiniWindow?: (platform?: ExternalAiPlatformId) => void;
  openPlatformStudios?: Record<ExternalAiPlatformId, boolean>;
  isPlatformMiniWindowOpen?: boolean;
  platformMiniWindowId?: ExternalAiPlatformId;
}

export interface WordFontFamilyItem {
  name: string;
  shortName: string;
  value: string;
  primary: string;
  category:
    | 'الخطوط الأكثر استخداماً'
    | 'الخطوط اليدوية الحقيقية'
    | 'خطوط عريضة هندسية وحديثة'
    | 'خطوط كوفية سميكة'
    | 'خطوط عريضة رسمية وصحفية'
    | 'خطوط عريضة إبداعية وفنية'
    | 'الخطوط النصية'
    | 'الخطوط التراثية واليدوية والزخرفية'
    | 'خطوط العناوين'
    | 'خط النسخ'
    | 'خط الرقعة'
    | 'الخط الكوفي'
    | 'خط الثلث'
    | 'الخط الفارسي'
    | 'الخط الديواني'
    | 'الخط المغربي والإجازة'
    | 'الخطوط العصرية'
    | 'الخطوط القياسية'
    | 'custom_installed';
  scriptType: string;
  badge: string;
  preview: string;
  desc?: string;
  fontWeight?: string;
}

export const WORD_FONT_FAMILIES: WordFontFamilyItem[] = [
  // =========================================================================
  // 0. الخطوط الأكثر استخداماً والأساسية (الأكثر طلباً واحترافية في المستندات)
  // =========================================================================
  {
    name: 'Amiri (الأميري — الكلاسيكي الأكثر استخداماً في الأبحاث والكتب الرسمية)',
    shortName: 'Amiri',
    value: "'Amiri', 'Traditional Arabic', serif",
    primary: 'Amiri',
    category: 'الخطوط الأكثر استخداماً',
    scriptType: 'نسخ تقليدي أصيل',
    badge: 'الأكثر طلباً للأبحاث',
    preview: 'بِسْمِ اللَّهِ الرَّحْمَـٰنِ الرَّحِيمِ — خط الأميري الكلاسيكي المعتمد في الأبحاث والكتب الرسمية',
    desc: 'الخط العربي الكلاسيكي الأكثر استخداماً واعتماداً في الأبحاث العلمية والكتب والمستندات الرسمية',
    fontWeight: '400',
  },
  {
    name: 'Cairo (كايرو — الأكثر استخداماً في التقارير والعناوين الحديثة)',
    shortName: 'Cairo',
    value: "'Cairo', sans-serif",
    primary: 'Cairo',
    category: 'الخطوط الأكثر استخداماً',
    scriptType: 'هندسي عصري مريح',
    badge: 'الأشهر للتقارير',
    preview: 'أبجد هوز Cairo — الخط العصري الأكثر استخداماً في التقارير والعناوين والتصميم الحديث',
    desc: 'الخط العصري والأكثر مرونة في التقارير والعناوين والمستندات المهنية المعاصرة',
    fontWeight: '400',
  },
  {
    name: 'Tajawal (تجوال — الأكثر استخداماً للفقرات والواجهات المهنية)',
    shortName: 'Tajawal',
    value: "'Tajawal', sans-serif",
    primary: 'Tajawal',
    category: 'الخطوط الأكثر استخداماً',
    scriptType: 'هندسي ناعم مقروء',
    badge: 'الأفضل للفقرات',
    preview: 'أبجد هوز Tajawal — خط هندسي ناعم الحواف ممتاز للفقرات الطويلة والواجهات المهنية',
    desc: 'خط هندسي ناعم الحواف، ممتاز ومريح للفقرات الطويلة والمستندات المكتبية',
    fontWeight: '400',
  },
  {
    name: 'Vazirmatn (وزير — الأكثر استخداماً للنصوص الرقمية والمستندات)',
    shortName: 'Vazirmatn',
    value: "'Vazirmatn', 'Vazir', sans-serif",
    primary: 'Vazirmatn',
    category: 'الخطوط الأكثر استخداماً',
    scriptType: 'رقمي قياسي',
    badge: 'رقمي قياسي',
    preview: 'أبجد هوز Vazirmatn — نظيف ومريح للعين في النصوص الرقمية والمستندات السريعة',
    desc: 'خط رقمي قياسي نظيف ومريح للعين في القراءة المطولة على الشاشات والمستندات',
    fontWeight: '400',
  },
  {
    name: 'IBM Plex Sans Arabic (ضبط دقيق للحركات والتشكيل)',
    shortName: 'IBM Plex Sans',
    value: "'IBM Plex Sans Arabic', sans-serif",
    primary: 'IBM Plex Sans Arabic',
    category: 'الخطوط الأكثر استخداماً',
    scriptType: 'هندسي دقيق',
    badge: 'تشكيل دقيق',
    preview: 'أَبْجَدُ هَوَّزَ — ضبط دقيق للحركات والتشكيل هندسياً للنصوص الطويلة والمستندات',
    desc: 'الأفضل لضبط التشكيل بدقة هندسية متناهية في المستندات والفقرات الطويلة',
    fontWeight: '400',
  },
  {
    name: 'Aref Ruqaa (خط الرقعة العربي الحر — للعناوين والتوقيعات)',
    shortName: 'Aref Ruqaa',
    value: "'Aref Ruqaa', 'Caveat', cursive, serif",
    primary: 'Aref Ruqaa',
    category: 'الخطوط الأكثر استخداماً',
    scriptType: 'رقعة يدوية حرة',
    badge: 'رقعة شائعة',
    preview: 'كتابة عربية طبيعية بخط الرقعة اليدوي مع ميلان الحروف واتصالها الحر للمستندات',
    desc: 'يحاكي خط الرقعة اليدوي الأصيل بانحناءاته الحرة وانسيابيته الطبيعية على الورق',
    fontWeight: '400',
  },
  {
    name: 'Traditional Arabic (الخط التقليدي المعتمد في وورد)',
    shortName: 'Traditional Arabic',
    value: "'Traditional Arabic', 'Amiri', serif",
    primary: 'Traditional Arabic',
    category: 'الخطوط الأكثر استخداماً',
    scriptType: 'تقليدي مكتبي',
    badge: 'كلاسيكي وورد',
    preview: 'بِسْمِ اللَّهِ الرَّحْمَـٰنِ الرَّحِيمِ — الخط التقليدي المعتمد في مستندات وورد',
    desc: 'الخط التقليدي الكلاسيكي المعتمد افتراضياً في العديد من مستندات وورد والوثائق الرسمية',
    fontWeight: '400',
  },
  {
    name: 'Scheherazade New (شهرزاد الجديدة — نسخ تراثي أصيل)',
    shortName: 'Scheherazade New',
    value: "'Scheherazade New', 'Amiri', serif",
    primary: 'Scheherazade New',
    category: 'الخطوط الأكثر استخداماً',
    scriptType: 'نسخ تراثي',
    badge: 'تراثي أصيل',
    preview: 'بِسْمِ اللَّهِ الرَّحْمَـٰنِ الرَّحِيمِ — شهرزاد الجديدة لخطوط النسخ التراثية الأصيلة',
    desc: 'خط نسخ تراثي أصيل مصمم خصيصاً للنصوص والمستندات العربية والشرقية التقليدية',
    fontWeight: '400',
  },
  {
    name: 'Almarai (المراعي — واضح ومناسب للتقارير والعروض)',
    shortName: 'Almarai',
    value: "'Almarai', 'Cairo', sans-serif",
    primary: 'Almarai',
    category: 'الخطوط الأكثر استخداماً',
    scriptType: 'حديث وواضح',
    badge: 'تقارير رسمية',
    preview: 'أبجد هوز Almarai — خط المراعي الحديث للتقارير والعروض والمستندات المهنية',
    desc: 'خط حديث وواضح جداً، يناسب التقارير المهنية والعروض التقديمية',
    fontWeight: '400',
  },
  {
    name: 'Playpen Sans Arabic (خط القلم اليومي الطبيعي)',
    shortName: 'Playpen Sans',
    value: "'Playpen Sans Arabic', 'Caveat', cursive",
    primary: 'Playpen Sans Arabic',
    category: 'الخطوط الأكثر استخداماً',
    scriptType: 'يدوي طبيعي بالقلم',
    badge: 'ملاحظات يومية',
    preview: 'بِسْمِ اللَّهِ الرَّحْمَـٰنِ الرَّحِيمِ — ملاحظات وكتابة يدوية طبيعية بالقلم 2026',
    desc: 'خط يدوي حقيقي متغير يحاكي الكتابة اليومية الطبيعية بالقلم الجاف مع انحناءات حرة',
    fontWeight: '400',
  },
  // =========================================================================
  // 1. الخطوط اليدوية الحقيقية (تحاكي الكتابة اليدوية الطبيعية بالقلم والحبر)
  // =========================================================================
  {
    name: 'خط القلم اليومي الطبيعي (Playpen Sans Arabic — عادي)',
    shortName: 'قلم يومي حُر',
    value: "'Playpen Sans Arabic', 'Caveat', cursive",
    primary: 'Playpen Sans Arabic',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'يدوي طبيعي بالقلم',
    badge: 'قلم جاف',
    preview: 'بِسْمِ اللَّهِ الرَّحْمَـٰنِ الرَّحِيمِ — ملاحظات وكتابة يدوية طبيعية بالقلم 2026',
    desc: 'خط يدوي حقيقي متغير يحاكي الكتابة اليومية الطبيعية بالقلم الجاف مع انحناءات حرة وبدائل الرقعة',
    fontWeight: '400',
  },
  {
    name: 'خط القلم اليومي الطبيعي (Playpen Sans Arabic — متوسط)',
    shortName: 'قلم يومي متوسط',
    value: "'Playpen Sans Arabic', 'Caveat', cursive",
    primary: 'Playpen Sans Arabic',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'يدوي بقلم جل',
    badge: 'قلم جل',
    preview: 'ملاحظات يومية سريعة بخط اليد الحقيقي وتشكيل متوازن',
    desc: 'وزن متوسط يحاكي الكتابة بقلم جل أو حبر متوسط السماكة للمستندات الشخصية',
    fontWeight: '500',
  },
  {
    name: 'خط القلم اليومي الطبيعي (Playpen Sans Arabic — عريض)',
    shortName: 'قلم عريض حُر',
    value: "'Playpen Sans Arabic', 'Caveat', cursive",
    primary: 'Playpen Sans Arabic',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'يدوي عريض',
    badge: 'حبر عريض',
    preview: 'عناوين الملاحظات اليومية بخط يدوي عريض حُر',
    desc: 'وزن عريض يحاكي قلم التحبير والعناوين المكتوبة باليد',
    fontWeight: '700',
  },
  {
    name: 'خط الرقعة اليدوي الحر (Aref Ruqaa)',
    shortName: 'رقعة يدوية حرة',
    value: "'Aref Ruqaa', 'Caveat', cursive, serif",
    primary: 'Aref Ruqaa',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'رقعة يدوية حرة',
    badge: 'رقعة حرة',
    preview: 'كتابة عربية طبيعية بخط الرقعة اليدوي مع ميلان الحروف واتصالها الحر',
    desc: 'يحاكي خط الرقعة اليدوي الأصيل بانحناءاته الحرة وانسيابيته الطبيعية على الورق',
    fontWeight: '400',
  },
  {
    name: 'خط رقعة الحبر السائل (Aref Ruqaa Ink)',
    shortName: 'رقعة الحبر السائل',
    value: "'Aref Ruqaa Ink', 'Aref Ruqaa', 'Caveat', cursive, serif",
    primary: 'Aref Ruqaa Ink',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'رقعة بحبر القصبة',
    badge: 'حبر سائل',
    preview: 'توقيع ومخطوطة بتدرج الحبر السائل الأصيل على الورق',
    desc: 'يُظهر تبايناً عضوياً في سماكة الحبر يحاكي الكتابة بالقصبة والحبر السائل',
    fontWeight: '400',
  },
  {
    name: 'خط المفكرة السريعة (Harmattan Pen)',
    shortName: 'مفكرة يدوية',
    value: "'Harmattan', 'Playpen Sans Arabic', cursive",
    primary: 'Harmattan',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'ملاحظات سريعة',
    badge: 'ملاحظات',
    preview: 'تدوين الملاحظات السريعة والخواطر بلمسة قلم مائلة وواضحة',
    desc: 'خط عربي خفيف بلمسة كتابة يدوية متزنة وسريعة القراءة',
    fontWeight: '400',
  },
  {
    name: 'خط التوقيع الانسيابي الحر (Vibes Pen)',
    shortName: 'توقيع انسيابي حُر',
    value: "'Vibes', 'Playpen Sans Arabic', 'Caveat', cursive",
    primary: 'Vibes',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'توقيع انسيابي',
    badge: 'توقيع حُر',
    preview: 'توقيع شخصي حُر وعبارات إهداء انسيابية بخط اليد 2026',
    desc: 'خط انسيابي حُر للتوقيعات الشخصية والدعوات والهوامش الودية',
    fontWeight: '400',
  },
  {
    name: 'خط القلم الدائري العفوي (Lemonada Hand)',
    shortName: 'قلم عفوي ناعم',
    value: "'Lemonada', 'Playpen Sans Arabic', cursive",
    primary: 'Lemonada',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'قلم جل ناعم',
    badge: 'قلم ناعم',
    preview: 'ملاحظة ودية ورسالة شخصية بقلم جل مرن وناعم',
    desc: 'خط يدوي مرن ومستدير يحاكي الكتابة بقلم الحبر الناعم',
    fontWeight: '400',
  },
  {
    name: 'خط الكراسة اليومي (Caveat — عربي ولاتيني)',
    shortName: 'Caveat (كراسة)',
    value: "'Caveat', 'Playpen Sans Arabic', cursive",
    primary: 'Caveat',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'كراسة ملاحظات',
    badge: 'قلم جاف',
    preview: 'Daily Handwritten Notes — ملاحظات يومية طبيعية بالقلم 2026',
    desc: 'كتابة يدوية غير منتظمة هندسياً مع ميلان طبيعي وتباين حُر في الحروف',
    fontWeight: '400',
  },
  {
    name: 'خط القلم الجاف السريع (Reenie Beanie)',
    shortName: 'Reenie Beanie (سريع)',
    value: "'Reenie Beanie', 'Playpen Sans Arabic', cursive",
    primary: 'Reenie Beanie',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'قلم جاف سريع',
    badge: 'قلم جاف',
    preview: 'Quick Ballpoint Signature & Notes — ملاحظات سريعة 2026',
    desc: 'يحاكي الكتابة العفوية السريعة بالقلم الجاف للتوقيعات والهوامش',
    fontWeight: '400',
  },
  {
    name: 'خط التوقيع الشخصي بالحبر (Homemade Apple)',
    shortName: 'Homemade Apple (توقيع)',
    value: "'Homemade Apple', 'Playpen Sans Arabic', cursive",
    primary: 'Homemade Apple',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'توقيع متصل بالحبر',
    badge: 'توقيع شخصي',
    preview: 'Authentic Personal Ink Signature — توقيع شخصي بالحبر',
    desc: 'خط توقيع يدوي متصل يحاكي التوقيعات الشخصية الأصيلة بالحبر',
    fontWeight: '400',
  },
  {
    name: 'خط الحبر السائل السريع (Kalam)',
    shortName: 'Kalam (حبر سائل)',
    value: "'Kalam', 'Playpen Sans Arabic', cursive",
    primary: 'Kalam',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'حبر سائل يومي',
    badge: 'حبر سائل',
    preview: 'Fast Liquid Ink Handwriting — ملاحظات سريعة بالحبر',
    desc: 'خط يدوي سريع بانسيابية حرة وميلان خفيف للرسائل والمفكرات',
    fontWeight: '400',
  },
  {
    name: 'خط الدفتر الشخصي (Patrick Hand)',
    shortName: 'Patrick Hand (دفتر)',
    value: "'Patrick Hand', 'Playpen Sans Arabic', cursive",
    primary: 'Patrick Hand',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'دفتر يومي مرتب',
    badge: 'مفكرة',
    preview: 'Neat Personal Notebook Handwriting — مفكرة يومية',
    desc: 'خط يدوي واضح ومريح للقراءة مستوحى من الكتابة الشخصية الحقيقية',
    fontWeight: '400',
  },
  {
    name: 'خط القلم المائل الطبيعي (Shadows Into Light)',
    shortName: 'Shadows Into Light',
    value: "'Shadows Into Light', 'Playpen Sans Arabic', cursive",
    primary: 'Shadows Into Light',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'مائل عفوي',
    badge: 'مائل طبيعي',
    preview: 'Slanted Authentic Pen Notes — هوامش مائلة طبيعية',
    desc: 'خط يدوي رفيع بميلان تلقائي طبيعي للبطاقات والتعليقات',
    fontWeight: '400',
  },
  {
    name: 'خط المخطوطة الحرة المائلة (Bad Script)',
    shortName: 'Bad Script (مائل)',
    value: "'Bad Script', 'Playpen Sans Arabic', cursive",
    primary: 'Bad Script',
    category: 'الخطوط اليدوية الحقيقية',
    scriptType: 'مخطوطة مائلة',
    badge: 'مخطوطة',
    preview: 'Fluid Personal Lettering & Signatures 2026',
    desc: 'كتابة يدوية مائلة بانحناءات عضوية خالية من الرتابة المطبعية',
    fontWeight: '400',
  },
  // =========================================================================
  // 1. خطوط عريضة هندسية وحديثة (للإعلانات والعناوين الجذابة)
  // =========================================================================
  {
    name: 'Mango (عريض جداً وناعم الحواف)',
    shortName: 'Mango',
    value: "'Mango', 'Lalezar', 'Cairo', sans-serif",
    primary: 'Mango',
    category: 'خطوط عريضة هندسية وحديثة',
    scriptType: 'عريض ناعم الحواف',
    badge: 'عريض حديث',
    preview: 'أبجد هوز Mango — تصاميم السوشيال ميديا والشعارات العصرية',
    desc: 'عريض جداً وناعم الحواف، ممتاز لتصاميم السوشيال ميديا والشعارات العصرية',
    fontWeight: '800',
  },
  {
    name: 'Modhesh (ثقيل وممتلئ للعناوين القصيرة)',
    shortName: 'Modhesh',
    value: "'Modhesh', 'Lalezar', 'Changa', sans-serif",
    primary: 'Modhesh',
    category: 'خطوط عريضة هندسية وحديثة',
    scriptType: 'ثقيل وممتلئ',
    badge: 'ثقيل ممتلئ',
    preview: 'أبجد هوز Modhesh — حضور قوي للعناوين القصيرة والكلمات المفتاحية',
    desc: 'خط ثقيل وممتلئ، يعطي حضوراً قوياً للعناوين القصيرة والكلمات المفتاحية',
    fontWeight: '900',
  },
  {
    name: 'Makana (عريض وصلب للإعلانات التجارية)',
    shortName: 'Makana',
    value: "'Makana', 'Cairo', 'Changa', sans-serif",
    primary: 'Makana',
    category: 'خطوط عريضة هندسية وحديثة',
    scriptType: 'عريض صلب',
    badge: 'إعلاني صلب',
    preview: 'أبجد هوز Makana — الإعلانات التجارية والعروض الترويجية',
    desc: 'عريض وصلب، يناسب الإعلانات التجارية والعروض الترويجية',
    fontWeight: '900',
  },
  {
    name: 'Mostaqbali (عريض هندسي مستقبلي)',
    shortName: 'Mostaqbali',
    value: "'Mostaqbali', 'Kufam', 'Changa', sans-serif",
    primary: 'Mostaqbali',
    category: 'خطوط عريضة هندسية وحديثة',
    scriptType: 'هندسي مستقبلي',
    badge: 'تقني مستقبلي',
    preview: 'أبجد هوز Mostaqbali — المحتوى التقني والحديث',
    desc: 'خط عريض ذو طابع هندسي مستقبلي، مثالي للمحتوى التقني والحديث',
    fontWeight: '800',
  },
  {
    name: 'Cairo (Black / ExtraBold) — الأشهر للعناوين العريضة',
    shortName: 'Cairo Black',
    value: "'Cairo', sans-serif",
    primary: 'Cairo',
    category: 'خطوط عريضة هندسية وحديثة',
    scriptType: 'عريض مرن',
    badge: 'أكثر مرونة',
    preview: 'أبجد هوز Cairo Black — الخط الأشهر والأكثر مرونة في التصاميم الحديثة',
    desc: 'الخط الأشهر والأكثر مرونة في التصاميم الحديثة والعناوين العريضة',
    fontWeight: '900',
  },
  {
    name: 'Tajawal (Black / ExtraBold) — هندسي ناعم الحواف',
    shortName: 'Tajawal Black',
    value: "'Tajawal', sans-serif",
    primary: 'Tajawal',
    category: 'خطوط عريضة هندسية وحديثة',
    scriptType: 'هندسي ناعم',
    badge: 'ناعم وعريض',
    preview: 'أبجد هوز Tajawal Black — خط هندسي ناعم الحواف للعناوين الواضحة',
    desc: 'خط هندسي ناعم الحواف، ممتاز للعناوين العريضة والواضحة',
    fontWeight: '900',
  },
  {
    name: 'IBM Plex Sans Arabic (Bold) — احترافي شديد الوضوح',
    shortName: 'IBM Plex Bold',
    value: "'IBM Plex Sans Arabic', sans-serif",
    primary: 'IBM Plex Sans Arabic',
    category: 'خطوط عريضة هندسية وحديثة',
    scriptType: 'رسمي احترافي',
    badge: 'وضوح عالي',
    preview: 'أبجد هوز IBM Plex Bold — احترافي رسمي وشديد الوضوح في البيانات',
    desc: 'خط احترافي، رسمي، وشديد الوضوح في العناوين والبيانات',
    fontWeight: '700',
  },
  {
    name: 'Changa (ExtraBold) — عريض جداً ذو زوايا حادة',
    shortName: 'Changa ExtraBold',
    value: "'Changa', sans-serif",
    primary: 'Changa',
    category: 'خطوط عريضة هندسية وحديثة',
    scriptType: 'زوايا حادة مربعة',
    badge: 'جريء وبوسترات',
    preview: 'أبجد هوز Changa ExtraBold — مثالي للبوسترات والعناوين الجريئة',
    desc: 'خط عريض جداً ذو زوايا حادة ومربعة، مثالي للبوسترات والعناوين الجريئة',
    fontWeight: '800',
  },
  {
    name: '29LT Bukra (Bold) — هندسي متوازن للهويات البصرية',
    shortName: '29LT Bukra Bold',
    value: "'29LT Bukra', 'Readex Pro', 'Cairo', sans-serif",
    primary: '29LT Bukra',
    category: 'خطوط عريضة هندسية وحديثة',
    scriptType: 'هندسي متوازن',
    badge: 'هوية بصرية',
    preview: 'أبجد هوز 29LT Bukra Bold — هندسي متوازن وأنيق جداً للهويات البصرية',
    desc: 'خط هندسي متوازن وأنيق جداً للهويات البصرية',
    fontWeight: '700',
  },
  {
    name: 'Lalezar — سميك بلمسة ملصقات السينما العصرية',
    shortName: 'Lalezar',
    value: "'Lalezar', 'Cairo', sans-serif",
    primary: 'Lalezar',
    category: 'خطوط عريضة هندسية وحديثة',
    scriptType: 'سميك مرح',
    badge: 'ملصقات عصرية',
    preview: 'أبجد هوز Lalezar — خط سميك مستوحى من ملصقات السينما بلمسة عصرية',
    desc: 'خط سميك ومستوحى من ملصقات السينما القديمة بلمسة عصرية مرحة',
    fontWeight: '400',
  },

  // =========================================================================
  // 1ب. خطوط كوفية سميكة (للشعارات والعناوين الهندسية الثقيلة)
  // =========================================================================
  {
    name: 'Noto Kufi Arabic (Black / ExtraBold) — كوفي حديث متين',
    shortName: 'Noto Kufi Black',
    value: "'Noto Kufi Arabic', sans-serif",
    primary: 'Noto Kufi Arabic',
    category: 'خطوط كوفية سميكة',
    scriptType: 'كوفي هندسي ثقيل',
    badge: 'كوفي متين',
    preview: 'أبجد هوز Noto Kufi Black — كوفي حديث ومتين لللافتات والعناوين الرسمية',
    desc: 'كوفي حديث ومتين، مناسب جداً لللافتات والعناوين الرسمية',
    fontWeight: '900',
  },
  {
    name: 'Reem Kufi (Bold) — كوفي فاطمي سميك وأصيل',
    shortName: 'Reem Kufi Bold',
    value: "'Reem Kufi', 'Noto Kufi Arabic', sans-serif",
    primary: 'Reem Kufi',
    category: 'خطوط كوفية سميكة',
    scriptType: 'كوفي فاطمي سميك',
    badge: 'فاطمي سميك',
    preview: 'أبجد هوز Reem Kufi Bold — يجمع بين الأصالة والسماكة للشعارات',
    desc: 'خط مستوحى من الخط الكوفي الفاطمي، يجمع بين الأصالة والسماكة',
    fontWeight: '700',
  },
  {
    name: 'Kufam (Black) — كوفي عريض وعصري للشعارات الكبرى',
    shortName: 'Kufam Black',
    value: "'Kufam', 'Noto Kufi Arabic', sans-serif",
    primary: 'Kufam',
    category: 'خطوط كوفية سميكة',
    scriptType: 'كوفي عريض عصري',
    badge: 'شعارات كبرى',
    preview: 'أبجد هوز Kufam Black — خط كوفي عريض وعصري يناسب الشعارات والعناوين الكبرى',
    desc: 'خط كوفي عريض وعصري، يناسب الشعارات والعناوين الكبرى',
    fontWeight: '900',
  },

  // =========================================================================
  // 2. خطوط عريضة رسمية وصحفية (للعناوين الرئيسية والمانشيتات)
  // =========================================================================
  {
    name: 'HS Headline (كلاسيكي للعناوين الصحفية)',
    shortName: 'HS Headline',
    value: "'HS Headline', 'Changa', 'Cairo', sans-serif",
    primary: 'HS Headline',
    category: 'خطوط عريضة رسمية وصحفية',
    scriptType: 'صحفي بارز',
    badge: 'عناوين صحفية',
    preview: 'أبجد هوز HS Headline — العناوين الصحفية والرئيسية البارزة',
    desc: 'الخيار الكلاسيكي للعناوين الصحفية والرئيسية البارزة',
    fontWeight: '800',
  },
  {
    name: 'HS Gold (عريض فخم للشهادات والرسميات)',
    shortName: 'HS Gold',
    value: "'HS Gold', 'Kufam', 'Noto Kufi Arabic', sans-serif",
    primary: 'HS Gold',
    category: 'خطوط عريضة رسمية وصحفية',
    scriptType: 'رسمي فخم',
    badge: 'فخم رسمي',
    preview: 'أبجد هوز HS Gold — العناوين الرسمية والشهادات',
    desc: 'خط عريض بلمسة فخمة، مناسب للعناوين الرسمية والشهادات',
    fontWeight: '800',
  },
  {
    name: 'Manchette (مانشيتات وعناوين كبرى)',
    shortName: 'Manchette',
    value: "'Manchette', 'Changa', 'Noto Kufi Arabic', sans-serif",
    primary: 'Manchette',
    category: 'خطوط عريضة رسمية وصحفية',
    scriptType: 'مانشيت عالي الوضوح',
    badge: 'مانشيت كبرى',
    preview: 'أبجد هوز Manchette — المانشيتات والعناوين الكبرى الواضحة',
    desc: 'مصمم خصيصاً للمانشيتات والعناوين الكبرى التي تتطلب وضوحاً عالياً',
    fontWeight: '800',
  },
  {
    name: 'Miqdam (عريض حاد الزوايا رسمي ورياضي)',
    shortName: 'Miqdam',
    value: "'Miqdam', 'Kufam', 'Changa', sans-serif",
    primary: 'Miqdam',
    category: 'خطوط عريضة رسمية وصحفية',
    scriptType: 'عريض حاد الزوايا',
    badge: 'جاد وقوي',
    preview: 'أبجد هوز Miqdam — العناوين الرسمية والرياضية الجادة',
    desc: 'خط عريض وحاد الزوايا، يعطي طابعاً جاداً وقوياً (ممتاز للعناوين الرسمية أو الرياضية)',
    fontWeight: '800',
  },
  {
    name: 'Maharah (متوازن يجمع بين الوضوح والسماكة)',
    shortName: 'Maharah',
    value: "'Maharah', 'Readex Pro', 'Almarai', sans-serif",
    primary: 'Maharah',
    category: 'خطوط عريضة رسمية وصحفية',
    scriptType: 'متوازن سميك',
    badge: 'فرعي ورئيسي',
    preview: 'أبجد هوز Maharah — العناوين الفرعية والرئيسية المتوازنة',
    desc: 'خط متوازن يجمع بين الوضوح والسماكة، يصلح للعناوين الفرعية والرئيسية',
    fontWeight: '700',
  },
  {
    name: 'El Messiri (Bold) — نسخ ولمسة عصرية عريضة',
    shortName: 'El Messiri Bold',
    value: "'El Messiri', sans-serif",
    primary: 'El Messiri',
    category: 'خطوط عريضة رسمية وصحفية',
    scriptType: 'نسخ عصري عريض',
    badge: 'مقالات فاخرة',
    preview: 'أبجد هوز El Messiri Bold — يجمع بين لمسة خط النسخ واللمسة العصرية العريضة',
    desc: 'خط أنيق يجمع بين لمسة خط النسخ واللمسة العصرية العريضة للمجلات والمقالات',
    fontWeight: '700',
  },
  {
    name: 'Mada (Black) — سميك ومضغوط قليلاً للمساحات الضيقة',
    shortName: 'Mada Black',
    value: "'Mada', 'Cairo', sans-serif",
    primary: 'Mada',
    category: 'خطوط عريضة رسمية وصحفية',
    scriptType: 'عريض مضغوط',
    badge: 'مساحات ضيقة',
    preview: 'أبجد هوز Mada Black — خط عريض ومضغوط قليلاً للعناوين في المساحات الضيقة',
    desc: 'خط عريض ومضغوط قليلاً، رائع للعناوين في المساحات الضيقة',
    fontWeight: '900',
  },

  // =========================================================================
  // 3. خطوط عريضة إبداعية وفنية (للشعارات والتصاميم الخاصة)
  // =========================================================================
  {
    name: 'Mobtakar (عريض بتصميم غير تقليدي)',
    shortName: 'Mobtakar',
    value: "'Mobtakar', 'Lalezar', 'Reem Kufi', sans-serif",
    primary: 'Mobtakar',
    category: 'خطوط عريضة إبداعية وفنية',
    scriptType: 'إبداعي غير تقليدي',
    badge: 'هوية إبداعية',
    preview: 'أبجد هوز Mobtakar — الهويات البصرية الإبداعية والشعارات',
    desc: 'عريض بتصميم غير تقليدي، يناسب الهويات البصرية الإبداعية',
    fontWeight: '800',
  },
  {
    name: 'Wahaj (سميك بلمسة فنية مشرقة)',
    shortName: 'Wahaj',
    value: "'Wahaj', 'Lalezar', 'El Messiri', sans-serif",
    primary: 'Wahaj',
    category: 'خطوط عريضة إبداعية وفنية',
    scriptType: 'سميك مشرق',
    badge: 'بوسترات ولافتات',
    preview: 'أبجد هوز Wahaj — البوسترات واللافتات الفنية المشرقة',
    desc: 'خط سميك بلمسة فنية مشرقة، جيد للبوسترات واللافتات',
    fontWeight: '800',
  },
  {
    name: 'Greta Arabic Condensed (عريض ومضغوط طولي)',
    shortName: 'Greta Condensed',
    value: "'Greta Arabic Condensed', 'Changa', 'Noto Kufi Arabic', sans-serif",
    primary: 'Greta Arabic Condensed',
    category: 'خطوط عريضة إبداعية وفنية',
    scriptType: 'عريض مضغوط طولي',
    badge: 'مضغوط للعناوين',
    preview: 'أبجد هوز Greta Arabic Condensed — العناوين الطويلة في المساحات الضيقة',
    desc: 'خط عريض ومضغوط (طولي)، يُعد الحل الأمثل عندما يكون لديك عنوان طويل وتريد وضعه في مساحة عرضية ضيقة',
    fontWeight: '800',
  },

  // =========================================================================
  // 4. الخطوط النصية (للنصوص والفقرات الطويلة والمستندات)
  // =========================================================================
  {
    name: 'IBM Plex Sans Arabic (ضبط دقيق للحركات والتشكيل)',
    shortName: 'IBM Plex Sans',
    value: "'IBM Plex Sans Arabic', sans-serif",
    primary: 'IBM Plex Sans Arabic',
    category: 'الخطوط النصية',
    scriptType: 'هندسي دقيق',
    badge: 'تشكيل دقيق',
    preview: 'أَبْجَدُ هَوَّزَ — ضبط دقيق للحركات والتشكيل هندسياً للنصوص الطويلة',
    desc: 'الأفضل لضبط التشكيل بدقة هندسية متناهية في المستندات والفقرات الطويلة'
  },
  {
    name: 'Greta Text Arabic (الأفضل للنصوص الطويلة والمطبوعات)',
    shortName: 'Greta Text Arabic',
    value: "'Greta Text Arabic', 'Markazi Text', 'Amiri', serif",
    primary: 'Greta Text Arabic',
    category: 'الخطوط النصية',
    scriptType: 'نصي طباعي',
    badge: 'غريتا النصي',
    preview: 'أبجد هوز Greta text arabic — الأفضل للنصوص الطويلة والمطبوعات',
    desc: 'الأفضل للنصوص الطويلة والمطبوعات بوضوح حروفه وتباعده المتوازن'
  },
  {
    name: '29LT Bukra (عصري وواضح جداً في جميع الأحجام)',
    shortName: '29LT Bukra',
    value: "'29LT Bukra', 'Readex Pro', 'Cairo', sans-serif",
    primary: '29LT Bukra',
    category: 'الخطوط النصية',
    scriptType: 'عصري هندسي',
    badge: 'بوكرة 29LT',
    preview: 'أبجد هوز 29LT Bukra — عصري وواضح جداً في جميع الأحجام',
    desc: 'عصري وواضح جداً في جميع الأحجام، مثالي للمستندات والتقارير'
  },
  {
    name: 'Helvetica World (كلاسيكي رسمي وبسيط)',
    shortName: 'Helvetica World',
    value: "'Helvetica World', 'IBM Plex Sans Arabic', 'Arial', sans-serif",
    primary: 'Helvetica World',
    category: 'الخطوط النصية',
    scriptType: 'رسمي ثنائي اللغة',
    badge: 'هليفيتكا',
    preview: 'أبجد هوز Helvetica World — كلاسيكي رسمي وبسيط',
    desc: 'كلاسيكي رسمي وبسيط يدعم العربية واللاتينية بتناسق مطلق'
  },
  {
    name: 'Vazir (نظيف ومريح للعين في الفقرات المتراصة)',
    shortName: 'Vazir',
    value: "'Vazir', 'Vazirmatn', 'Cairo', sans-serif",
    primary: 'Vazir',
    category: 'الخطوط النصية',
    scriptType: 'رقمي مريح',
    badge: 'وزير الرقمي',
    preview: 'أبجد هوز Vazir — نظيف ومريح للعين في الفقرات المتراصة',
    desc: 'نظيف ومريح للعين في الفقرات المتراصة والشاشات الرقمية'
  },
  {
    name: 'Yasmin (ناعم ومناسب للكتب والمقالات)',
    shortName: 'Yasmin',
    value: "'Yasmin', 'Markazi Text', 'Amiri', serif",
    primary: 'Yasmin',
    category: 'الخطوط النصية',
    scriptType: 'ناعم أدبي',
    badge: 'ياسمين',
    preview: 'أبجد هوز Yasmin — ناعم ومناسب للكتب والمقالات',
    desc: 'ناعم ومناسب للكتب والمقالات والنصوص الأدبية الطويلة'
  },
  {
    name: '29LT Adir (أنيق ومقروء للنصوص المتوسطة)',
    shortName: '29LT Adir',
    value: "'29LT Adir', 'IBM Plex Sans Arabic', 'Cairo', sans-serif",
    primary: '29LT Adir',
    category: 'الخطوط النصية',
    scriptType: 'أنيق مقروء',
    badge: 'أدير 29LT',
    preview: 'أبجد هوز 29LT Adir — أنيق ومقروء للنصوص المتوسطة',
    desc: 'أنيق ومقروء للنصوص المتوسطة والهويات البصرية'
  },
  {
    name: '29LT Azer (حديث وواضح للفقرات)',
    shortName: '29LT Azer',
    value: "'29LT Azer', 'Tajawal', 'Cairo', sans-serif",
    primary: '29LT Azer',
    category: 'الخطوط النصية',
    scriptType: 'حديث انسيابي',
    badge: 'آذر 29LT',
    preview: 'أبجد هوز 29LT Azer — حديث وواضح للفقرات',
    desc: 'حديث وواضح للفقرات ومناسب للمجلات والمحتوى الإعلامي'
  },
  {
    name: 'Harir (رشيق وناعم للنصوص الأدبية والمقالات)',
    shortName: 'Harir',
    value: "'Harir', 'Tajawal', 'IBM Plex Sans Arabic', sans-serif",
    primary: 'Harir',
    category: 'الخطوط النصية',
    scriptType: 'رشيق ناعم',
    badge: 'حرير',
    preview: 'أبجد هوز Harir — رشيق وناعم للنصوص الأدبية والمقالات',
    desc: 'رشيق وناعم، يناسب النصوص الأدبية والمقالات والخواطر'
  },
  {
    name: 'Mizan (متوازن ومناسب للنصوص العامة)',
    shortName: 'Mizan',
    value: "'Mizan', 'IBM Plex Sans Arabic', 'Cairo', sans-serif",
    primary: 'Mizan',
    category: 'الخطوط النصية',
    scriptType: 'متوازن منضبط',
    badge: 'ميزان',
    preview: 'أبجد هوز Mizan — متوازن ومناسب للنصوص العامة',
    desc: 'متوازن ومناسب للنصوص العامة والجداول والبيانات الرسمية'
  },
  {
    name: 'XB Yas (قريب من خط النسخ المبسط للمستندات)',
    shortName: 'XB Yas',
    value: "'XB Yas', 'Scheherazade New', 'Amiri', serif",
    primary: 'XB Yas',
    category: 'الخطوط النصية',
    scriptType: 'نسخ مبسط',
    badge: 'إكس بي ياس',
    preview: 'أبجد هوز XB Yas — قريب من خط النسخ المبسط للمستندات',
    desc: 'قريب من خط النسخ المبسط، جيد للمستندات والأبحاث العلمية'
  },
  {
    name: 'XM Yekan (بسيط وواضح للنصوص الرقمية والمطبوعة)',
    shortName: 'XM Yekan',
    value: "'XM Yekan', 'Vazirmatn', 'IBM Plex Sans Arabic', sans-serif",
    primary: 'XM Yekan',
    category: 'الخطوط النصية',
    scriptType: 'رقمي ومطبوع',
    badge: 'إكس إم يكن',
    preview: 'أبجد هوز XM Yekan — بسيط وواضح للنصوص الرقمية والمطبوعة',
    desc: 'بسيط وواضح للنصوص الرقمية والمطبوعة وتطبيقات الشاشات'
  },

  // =========================================================================
  // 5. الخطوط التراثية واليدوية والزخرفية (للتصاميم الفنية والدعوات)
  // =========================================================================
  {
    name: 'Uthman (خط النسخ العثماني التقليدي)',
    shortName: 'Uthman',
    value: "'Uthman', 'Uthman Taha', 'Amiri Quran', 'Amiri', serif",
    primary: 'Uthman',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'نسخ عثماني',
    badge: 'مصحف عثماني',
    preview: 'أبجد هوز Uthman — خط النسخ العثماني التقليدي، يشبه خط المصحف',
    desc: 'خط النسخ العثماني التقليدي، يشبه خط المصحف الشريف'
  },
  {
    name: 'Gulzar (نستعليق أنيق للشعر والبطاقات)',
    shortName: 'Gulzar',
    value: "'Gulzar', 'Amiri', serif",
    primary: 'Gulzar',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'نستعليق أنيق',
    badge: 'كلزار',
    preview: 'أبجد هوز Gulzar — خط نستعليق أنيق، يناسب الشعر والبطاقات',
    desc: 'خط نستعليق أنيق، يناسب الشعر والبطاقات والدواوين'
  },
  {
    name: 'Handset Nastaliq Urdu (نستعليق كلاسيكي)',
    shortName: 'Handset Nastaliq Urdu',
    value: "'Handset Nastaliq Urdu', 'Noto Nastaliq Urdu', 'Gulzar', serif",
    primary: 'Handset Nastaliq Urdu',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'نستعليق كلاسيكي',
    badge: 'نستعليق أردو',
    preview: 'أبجد هوز Handset Nastaliq Urdu — خط نستعليق كلاسيكي',
    desc: 'خط نستعليق كلاسيكي تقليدي للمخطوطات والأدب'
  },
  {
    name: 'Wafir (نسخ فني بلمسة كلاسيكية)',
    shortName: 'Wafir',
    value: "'Wafir', 'Amiri', 'Scheherazade New', serif",
    primary: 'Wafir',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'نسخ فني',
    badge: 'وافر كلاسيكي',
    preview: 'أبجد هوز Wafir — خط نسخ فني بلمسة كلاسيكية',
    desc: 'خط نسخ فني بلمسة كلاسيكية رصينة'
  },
  {
    name: 'Wafir Meshed (نسخة متشابكة وزخرفية من Wafir)',
    shortName: 'Wafir Meshed',
    value: "'Wafir Meshed', 'Rakkas', 'Amiri', serif",
    primary: 'Wafir Meshed',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'تراثي زخرفي',
    badge: 'وافر مشهد',
    preview: 'أبجد هوز Wafir Meshed — نسخة متشابكة وزخرفية من خط Wafir',
    desc: 'نسخة متشابكة وزخرفية من خط Wafir للتصاميم التراثية'
  },
  {
    name: 'Adam Script (يدوي انسيابي للتوقيعات والدعوات)',
    shortName: 'Adam Script',
    value: "'Vibes', 'Playpen Sans Arabic', 'Caveat', cursive",
    primary: 'Vibes',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'يدوي انسيابي',
    badge: 'سكريبت انسيابي',
    preview: 'أبجد هوز Adam Script — ممتاز للتوقيعات والدعوات',
    desc: 'خط يدوي انسيابي، ممتاز للتوقيعات والدعوات واللافتات'
  },
  {
    name: 'Yadawi (يحاكي الكتابة اليدوية اليومية)',
    shortName: 'Yadawi',
    value: "'Playpen Sans Arabic', 'Aref Ruqaa', 'Vibes', cursive",
    primary: 'Playpen Sans Arabic',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'خط يدوي يومي',
    badge: 'خط اليد',
    preview: 'أبجد هوز Yadawi — يحاكي الكتابة اليدوية اليومية',
    desc: 'يحاكي الكتابة اليدوية اليومية والتوقيعات الشخصية'
  },
  {
    name: 'Hasan Enas (يدوي فني بلمسة عربية أصيلة)',
    shortName: 'Hasan Enas',
    value: "'Aref Ruqaa Ink', 'Aref Ruqaa', 'Playpen Sans Arabic', cursive",
    primary: 'Aref Ruqaa Ink',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'يدوي فني',
    badge: 'حسن إيناس',
    preview: 'أبجد هوز Hasan Enas — خط يدوي فني بلمسة عربية أصيلة',
    desc: 'خط يدوي فني بلمسة عربية أصيلة وتشكيل متوازن'
  },
  {
    name: 'Naghamah (انسيابي ناعم ذو طابع فني)',
    shortName: 'Naghamah',
    value: "'Naghamah', 'Vibes', 'El Messiri', sans-serif",
    primary: 'Naghamah',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'انسيابي فني',
    badge: 'نغمة',
    preview: 'أبجد هوز Naghamah — خط انسيابي ناعم ذو طابع فني',
    desc: 'خط انسيابي ناعم ذو طابع فني وإيقاع بصري متناغم'
  },
  {
    name: 'Afeesh (مرح وكرتوني للمحتوى الترفيهي)',
    shortName: 'Afeesh',
    value: "'Afeesh', 'Lemonada', 'Marhey', cursive",
    primary: 'Afeesh',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'مرح كرتوني',
    badge: 'عفيش مرح',
    preview: 'أبجد هوز Afeesh — خط مرح وكرتوني للمحتوى الترفيهي',
    desc: 'خط مرح وكرتوني للمحتوى الترفيهي والعناوين المرحة'
  },
  {
    name: 'BALABELOO (زخرفي مرح للأطفال والتصاميم الخفيفة)',
    shortName: 'BALABELOO',
    value: "'BALABELOO', 'Lemonada', 'Changa', sans-serif",
    primary: 'BALABELOO',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'زخرفي مرح',
    badge: 'بلابيلو',
    preview: 'أبجد هوز BALABELOO — زخرفي مرح للأطفال والتصاميم الخفيفة',
    desc: 'زخرفي مرح للأطفال والتصاميم الخفيفة والملونة'
  },
  {
    name: 'HILLARY (فني ذو تصميم هندسي غير تقليدي)',
    shortName: 'HILLARY',
    value: "'HILLARY', 'Kufam', 'Changa', sans-serif",
    primary: 'HILLARY',
    category: 'الخطوط التراثية واليدوية والزخرفية',
    scriptType: 'فني هندسي',
    badge: 'هيلاري',
    preview: 'أبجد هوز HILLARY — خط فني ذو تصميم هندسي غير تقليدي',
    desc: 'خط فني ذو تصميم هندسي غير تقليدي للشعارات والملصقات'
  },

  // 1. خط النسخ (Naskh)
  { 
    name: 'أميري (Amiri - خط النسخ الأصيل)', 
    shortName: 'خط النسخ (أميري)',
    value: "'Amiri', serif", 
    primary: 'Amiri',
    category: 'خط النسخ',
    scriptType: 'نسخ',
    badge: 'أميري أصيل',
    preview: 'الفوائد النحوية واللغوية الممتعة - خط النسخ الأصيل',
    desc: 'أشهر الخطوط للكتب والمصاحف والمطبوعات الرسمية ووضوح القراءة'
  },
  { 
    name: 'أميري العريض (Amiri Bold - لعناوين الكتب والتراث)', 
    shortName: 'أميري العريض',
    value: "'Amiri', serif", 
    primary: 'Amiri',
    category: 'خط النسخ',
    scriptType: 'نسخ عريض',
    badge: 'نسخ سميك',
    preview: 'أبجد هوز Amiri Bold — لعناوين الكتب والمقالات والتصاميم التراثية الفخمة',
    desc: 'نسخة سميكة من أميري لعناوين الكتب والمقالات والتصاميم التراثية الفخمة',
    fontWeight: '700'
  },
  { 
    name: 'نوتو نسخ (Noto Naskh - طباعي معتمد)', 
    shortName: 'خط النسخ (نوتو)',
    value: "'Noto Naskh Arabic', serif", 
    primary: 'Noto Naskh Arabic',
    category: 'خط النسخ',
    scriptType: 'نسخ',
    badge: 'طباعي حديث',
    preview: 'أحمد عبد الوهاب - خط النسخ الطباعي الواضح',
    desc: 'خط النسخ المعياري للنشر المكتبي والصحفي بدقة عالية'
  },
  { 
    name: 'نوتو نسخ العريض (Noto Naskh Bold - نسخ تقليدي عريض)', 
    shortName: 'نوتو نسخ العريض',
    value: "'Noto Naskh Arabic', serif", 
    primary: 'Noto Naskh Arabic',
    category: 'خط النسخ',
    scriptType: 'نسخ عريض',
    badge: 'نسخ واضح عريض',
    preview: 'أبجد هوز Noto Naskh Bold — خط نسخ تقليدي عريض لأقصى درجات الوضوح',
    desc: 'خط نسخ تقليدي عريض، يوفر أقصى درجات الوضوح والقراءة السريعة',
    fontWeight: '700'
  },

  // 2. خط الرقعة (Ruq'ah)
  { 
    name: 'خط الرقعة (Aref Ruqaa - خط اليد الأصيل)', 
    shortName: 'خط الرقعة',
    value: "'Aref Ruqaa', serif", 
    primary: 'Aref Ruqaa',
    category: 'خط الرقعة',
    scriptType: 'رقعة',
    badge: 'رقعة أصيل',
    preview: 'الفوائد النحوية واللغوية الممتعة - خط الرقعة الأصيل',
    desc: 'خط اليد اليومي السريع والموجز، يمتاز بجمال حركة الحروف والتشابك'
  },
  { 
    name: 'رقعة عريض (Aref Ruqaa Bold - للعناوين والاقتباسات)', 
    shortName: 'رقعة عريض',
    value: "'Aref Ruqaa', serif", 
    primary: 'Aref Ruqaa',
    category: 'خط الرقعة',
    scriptType: 'رقعة سميك',
    badge: 'رقعة حيوي',
    preview: 'أبجد هوز Aref Ruqaa Bold — خط رقعة سميك وحيوي للعناوين والاقتباسات',
    desc: 'خط رقعة سميك وحيوي، ممتاز للعناوين والاقتباسات الأدبية',
    fontWeight: '700'
  },
  { 
    name: 'قاهري (Qahiri - رقعة هندسي سميك جداً)', 
    shortName: 'قاهري (Qahiri)',
    value: "'Qahiri', 'Aref Ruqaa', sans-serif", 
    primary: 'Qahiri',
    category: 'خط الرقعة',
    scriptType: 'رقعة هندسي سميك',
    badge: 'رقعة فني سميك',
    preview: 'أبجد هوز قاهري Qahiri — خط رقعة هندسي سميك جداً للعناوين الفنية واللافتات',
    desc: 'خط رقعة هندسي سميك جداً، رائع للعناوين الفنية واللافتات',
    fontWeight: '400'
  },
  { 
    name: 'رقعة الحبر (Aref Ruqaa Ink - خط القصبة)', 
    shortName: 'رقعة الحبر',
    value: "'Aref Ruqaa Ink', 'Aref Ruqaa', serif", 
    primary: 'Aref Ruqaa Ink',
    category: 'خط الرقعة',
    scriptType: 'رقعة',
    badge: 'قصبة وحبر',
    preview: 'أحمد عبد الوهاب - خط الرقعة بريشة الخطاط',
    desc: 'محاكاة دقيقة لكتابة خط الرقعة بقصبة الخط العربي وحبر المخطوطات'
  },

  // 3. الخط الكوفي (Kufic)
  { 
    name: 'خط الكوفي (Noto Kufi - للعناوين واللافتات)', 
    shortName: 'خط الكوفي',
    value: "'Noto Kufi Arabic', sans-serif", 
    primary: 'Noto Kufi Arabic',
    category: 'الخط الكوفي',
    scriptType: 'كوفي',
    badge: 'كوفي بارز',
    preview: 'الفوائد النحوية واللغوية الممتعة - الخط الكوفي',
    desc: 'أقدم الخطوط العربية، ذو طابع هندسي راسخ وفخامة تليق بالعناوين'
  },
  { 
    name: 'الكوفي الفاطمي (Reem Kufi - أصالة وتراث)', 
    shortName: 'الكوفي الفاطمي',
    value: "'Reem Kufi', 'Noto Kufi Arabic', sans-serif", 
    primary: 'Reem Kufi',
    category: 'الخط الكوفي',
    scriptType: 'كوفي',
    badge: 'كوفي فاطمي',
    preview: 'أحمد عبد الوهاب - الخط الكوفي الفاطمي التراثي',
    desc: 'طراز كوفي مميز بزخارف الحروف الأنيقة المستوحاة من العصر الفاطمي'
  },
  { 
    name: 'الكوفي المربع والهندسي (Reem Kufi Ink)', 
    shortName: 'الكوفي المربع',
    value: "'Reem Kufi Ink', 'Reem Kufi', sans-serif", 
    primary: 'Reem Kufi Ink',
    category: 'الخط الكوفي',
    scriptType: 'كوفي',
    badge: 'كوفي هندسي',
    preview: 'الخط الكوفي المربع - هندسة الحروف والزخرفة',
    desc: 'خط هندسي بديع يعتمد على التربيع والاتزان المعماري'
  },

  // 4. خط الثلث والمصاحف (Thuluth)
  { 
    name: 'خط الثلث والمصاحف (Amiri Quran - أم الخطوط)', 
    shortName: 'خط الثلث',
    value: "'Amiri Quran', 'Amiri', serif", 
    primary: 'Amiri Quran',
    category: 'خط الثلث',
    scriptType: 'ثلث',
    badge: 'أم الخطوط',
    preview: 'الفوائد النحوية واللغوية الممتعة - خط الثلث الشريف',
    desc: 'أصعب الخطوط وأجملها وأعلاها رتبة، يُستخدم في ترويسات المصاحف والمحاريب'
  },
  { 
    name: 'شهرزاد المحقق (Scheherazade New - ثلث ومصاحف)', 
    shortName: 'شهرزاد المحقق',
    value: "'Scheherazade New', serif", 
    primary: 'Scheherazade New',
    category: 'خط الثلث',
    scriptType: 'ثلث',
    badge: 'محقق قرآني',
    preview: 'أحمد عبد الوهاب - خط الثلث والنسخ المحقق',
    desc: 'خط قرآني جليل مخصص للنصوص الكلاسيكية والمخطوطات التراثية'
  },

  // 5. الخط الفارسي / النستعليق (Farsi / Nastaliq)
  { 
    name: 'الخط الفارسي النستعليق (Noto Nastaliq Urdu)', 
    shortName: 'الخط الفارسي',
    value: "'Noto Nastaliq Urdu', serif", 
    primary: 'Noto Nastaliq Urdu',
    category: 'الخط الفارسي',
    scriptType: 'فارسي',
    badge: 'نستعليق شاعري',
    preview: 'الفوائد النحوية واللغوية الممتعة - الخط الفارسي والتعليق',
    desc: 'خط انسيابي رقيق يجمع بين النسخ والتعليق، مشهور في الدواوين الشعرية'
  },
  { 
    name: 'كلزار الفارسي (Gulzar - فارسي زخرفي)', 
    shortName: 'كلزار الفارسي',
    value: "'Gulzar', serif", 
    primary: 'Gulzar',
    category: 'الخط الفارسي',
    scriptType: 'فارسي',
    badge: 'فارسي مطور',
    preview: 'أحمد عبد الوهاب - جمال الخط الفارسي والنستعليق',
    desc: 'خط نستعليق متطور بجماليات شرقية للمتون الرفيعة والأدبيات'
  },

  // 6. الخط الديواني والديواني الجلي (Diwani)
  { 
    name: 'الخط الديواني (Lateef - للمراسلات الملكية)', 
    shortName: 'الخط الديواني',
    value: "'Lateef', cursive", 
    primary: 'Lateef',
    category: 'الخط الديواني',
    scriptType: 'ديواني',
    badge: 'ديواني رسمي',
    preview: 'الفوائد النحوية واللغوية الممتعة - الخط الديواني',
    desc: 'خط المراسلات والأوامر السلطانية والبراءات الملكية بأقواس رشيقة'
  },
  { 
    name: 'الديواني الجلي والرقاص (Rakkas - زخرفي مميز)', 
    shortName: 'الديواني الجلي',
    value: "'Rakkas', cursive", 
    primary: 'Rakkas',
    category: 'الخط الديواني',
    scriptType: 'ديواني',
    badge: 'ديواني جلي',
    preview: 'الخط الديواني الجلي - الفخامة والأناقة والزخرفة',
    desc: 'نسخة مكثفة ومزخرفة من الديواني تملأ الفراغات بالنقاط والحركات التزيينية'
  },
  { 
    name: 'مرحي الزخرفي (Marhey - خط فني)', 
    shortName: 'مرحي الزخرفي',
    value: "'Marhey', cursive", 
    primary: 'Marhey',
    category: 'الخط الديواني',
    scriptType: 'زخرفي',
    badge: 'فني حيوي',
    preview: 'أحمد عبد الوهاب - خط فني زخرفي عصري',
    desc: 'خط عربي حديث مفعم بالحيوية والانحناءات الفنية المعبرة'
  },

  // 7. الخط المغربي وخط الإجازة (Maghrebi & Ejaza)
  { 
    name: 'الخط المغربي والأندلسي (Maghrebi / Andalusi)', 
    shortName: 'الخط المغربي',
    value: "'Scheherazade New', 'Amiri', serif", 
    primary: 'Scheherazade New',
    category: 'الخط المغربي والإجازة',
    scriptType: 'مغربي',
    badge: 'مغربي أندلسي',
    preview: 'أحمد عبد الوهاب - الخط المغربي والأندلسي العريق',
    desc: 'طراز عربي أصيل تطور في بلاد المغرب والأندلس باستدارات ونقاط خاصة'
  },
  { 
    name: 'خط الإجازة والتوقيع (Ejaza Signature)', 
    shortName: 'خط الإجازة',
    value: "'Amiri', 'Aref Ruqaa', serif", 
    primary: 'Amiri',
    category: 'الخط المغربي والإجازة',
    scriptType: 'إجازة',
    badge: 'إجازة وتوقيع',
    preview: 'خط الإجازة - تزاوج جمال الثلث وسرعة النسخ للتواقيع',
    desc: 'الخط المعتمد في منح إجازات الخط العربي وتواقيع كبار العلماء والخطاطين'
  },

  // 8. الخطوط العصرية والرقمية (Modern Digital Fonts)
  { 
    name: 'القاهرة (Cairo - خط الشاشات الأوضح)', 
    shortName: 'القاهرة (Cairo)',
    value: "'Cairo', sans-serif", 
    primary: 'Cairo',
    category: 'الخطوط العصرية',
    scriptType: 'عصري',
    badge: 'عصري مقروء',
    preview: 'القاهرة - خط مقروء وواضح للتقارير والشاشات والمستندات',
    desc: 'الخط المكتبي الحديث الأكثر انتشاراً، متوازن ومريح جداً للقراءة'
  },
  { 
    name: 'تجوال (Tajawal - انسيابي عصري مريح)', 
    shortName: 'تجوال (Tajawal)',
    value: "'Tajawal', sans-serif", 
    primary: 'Tajawal',
    category: 'الخطوط العصرية',
    scriptType: 'عصري',
    badge: 'انسيابي ناعم',
    preview: 'تجوال - قراءة سلسة للبحوث والمقالات والمراسلات',
    desc: 'تصميم هندسي سلس بحواف ناعمة ممتاز للمستندات الطويلة'
  },
  { 
    name: 'المراعي (Almarai - متوازن واحترافي)', 
    shortName: 'المراعي (Almarai)',
    value: "'Almarai', sans-serif", 
    primary: 'Almarai',
    category: 'الخطوط العصرية',
    scriptType: 'عصري',
    badge: 'مكتبي معتمد',
    preview: 'المراعي - خط احترافي للأعمال والشركات والمراسلات',
    desc: 'خط عصري منضبط، تم تصميمه خصيصاً للتطبيقات المكتبية وبيئات العمل'
  },
  { 
    name: 'المسيري (El Messiri - كلاسيكي أدبي فاخر)', 
    shortName: 'المسيري (El Messiri)',
    value: "'El Messiri', sans-serif", 
    primary: 'El Messiri',
    category: 'الخطوط العصرية',
    scriptType: 'عصري',
    badge: 'أدبي كلاسيكي',
    preview: 'المسيري - رونق أدبي وفني للروايات والافتتاحيات الفاخرة',
    desc: 'يمزج روح النسخ الكلاسيكي مع التقنية الرقمية الحديثة'
  },
  { 
    name: 'العربي التقليدي (Traditional Arabic)', 
    shortName: 'العربي التقليدي',
    value: "'Traditional Arabic', serif", 
    primary: 'Traditional Arabic',
    category: 'الخطوط العصرية',
    scriptType: 'تقليدي',
    badge: 'معتمد رسمياً',
    preview: 'العربي التقليدي - وثائق ومراسلات الدوائر الرسمية',
    desc: 'الخط المعتمد في الوثائق الحكومية والمراسلات الرسمية عبر العقود'
  },

  // 9. الخطوط القياسية واللاتينية (Standard & Mono)
  { 
    name: 'Arial (عالمي قياسي)', 
    shortName: 'Arial',
    value: 'Arial, sans-serif', 
    primary: 'Arial',
    category: 'الخطوط القياسية',
    scriptType: 'لاتيني قياسي',
    badge: 'عالمي',
    preview: 'Arial Standard - ثنائي اللغة عربي وإنجليزي متطابق',
    desc: 'خط قياسي متوفر على كافة أنظمة التشغيل حول العالم'
  },
  { 
    name: 'Times New Roman (صحفي وقانوني)', 
    shortName: 'Times New Roman',
    value: "'Times New Roman', serif", 
    primary: 'Times New Roman',
    category: 'الخطوط القياسية',
    scriptType: 'قانوني وصحفي',
    badge: 'صحفي وقانوني',
    preview: 'Times New Roman Legal - مذكرات قضائية ومعاهدات دولية',
    desc: 'الخط الأشهر عالمياً للمستندات القانونية والمجلات الأكاديمية'
  },
  { 
    name: 'Courier New (رموز وأكواد)', 
    shortName: 'Courier New',
    value: "'Courier New', monospace", 
    primary: 'Courier New',
    category: 'الخطوط القياسية',
    scriptType: 'أحادي المسافة',
    badge: 'رموز وأرقام',
    preview: 'Courier New 1234567890 - جداول بيانات وأكواد',
    desc: 'خط أحادي المسافة مناسب للمحاذاة الحسابية والأكواد والشيفرات'
  },
];

const WordRibbonComponent: React.FC<WordRibbonProps> = ({
  activeTab,
  onSelectTab,
  docState,
  getLatestDocState,
  activeHomeMenu: propActiveHomeMenu,
  setActiveHomeMenu: propSetActiveHomeMenu,
  onUpdateDoc,
  onExecCommand,
  onUndo,
  onRedo,
  canUndo,
  canRedo,
  undoCount = 0,
  redoCount = 0,
  onInsertTable,
  onInsertImage,
  onInsertShape,
  onInsertShapeHtml,
  onBeforeOpenShapes,
  onInsertSymbol,
  onInsertLine,
  onInsertLink,
  onNewDocument,
  onOpenDocument,
  onSaveDocument,
  onSaveAsDocument,
  onExportDoc,
  onExportPdf,
  onPrint,
  onAddNewPage,
  onInsertPageBreak,
  onRemoveManualPageBreaks,
  onToggleFormattingMarks,
  onTableAction,
  onImageAction,
  onOpenProofreader,
  onOpenRevisionHistory,
  onOpenSimulator,
  onTriggerHeaderEdit,
  onTriggerFooterEdit,
  onOpenTemplates,
  onShareDocument,
  onOpenPermissionsModal,
  onInsertToc,
  onUpdateToc,
  onOpenRecentDocsModal,
  onSaveCurrentAsDefault,
  isTableActive = false,
  activeTableState,
  isImageActive = false,
  activeImageState,
  onOpenWordExcelSync,
  onQuickInsertSyncSummary,
  onOpenXlsxDocument,
  onOpenPdfDocument,
  onOpenScanner,
  onOpenLocalStorage,
  onToggleUnifiedTopBar,
  onBottomHeightChange,
  isBarsHidden,
  onToggleBarsHidden,
  keyboardHeight = 0,
  onApplyAiSuggestion,
  onOpenWordAi,
  onQuickImportAiEnhancement,
  onOpenPlatformMiniWindow,
  onClosePlatformMiniWindow,
  openPlatformStudios,
  isPlatformMiniWindowOpen = false,
  platformMiniWindowId = 'gemini',
}) => {
  const [isRibbonCollapsed, setIsRibbonCollapsed] = useState(false);
  const [isKeyboardVisible, setIsKeyboardVisible] = useState(false);
  const [pictureSubPanel, setPictureSubPanel] = useState<
    'none' | 'brightness' | 'contrast' | 'opacity' | 'perspective' | 'curves' | 'border' | 'shadow' | 'brush' | 'transform' | 'shapes'
  >('none');
  const [tableSubPanel, setTableSubPanel] = useState<
    'none' | 'shading' | 'borders' | 'styles' | 'split'
  >('none');
  const [tableSplitRows, setTableSplitRows] = useState<number>(1);
  const [tableSplitCols, setTableSplitCols] = useState<number>(2);
  const [tableShadingTarget, setTableShadingTarget] = useState<'cell' | 'header' | 'row' | 'evenRows' | 'table'>('cell');
  const ribbonContainerRef = useRef<HTMLDivElement>(null);
  const imgState = activeImageState || DEFAULT_IMAGE_FORMAT_STATE;
  const tableState = activeTableState || DEFAULT_TABLE_FORMAT_STATE;

  useEffect(() => {
    if (!isImageActive && activeTab !== 'picture') {
      setPictureSubPanel('none');
    }
  }, [isImageActive, activeTab]);

  useEffect(() => {
    if (!isTableActive && activeTab !== 'table') {
      setTableSubPanel('none');
    }
  }, [isTableActive, activeTab]);

  const effectiveBarsHidden = isBarsHidden !== undefined ? isBarsHidden : isKeyboardVisible;

  // الكشف التلقائي عن لوحة المفاتيح الافتراضية لإخفاء شريط الأدوات السفلي عند الكتابة
  useEffect(() => {
    if (isBarsHidden !== undefined) return;
    const handleResize = () => {
      if (window.visualViewport) {
        const heightDiff = window.innerHeight - window.visualViewport.height;
        setIsKeyboardVisible(heightDiff > 150);
      }
    };

    if (window.visualViewport) {
      window.visualViewport.addEventListener('resize', handleResize);
      window.visualViewport.addEventListener('scroll', handleResize);
      return () => {
        window.visualViewport?.removeEventListener('resize', handleResize);
        window.visualViewport?.removeEventListener('scroll', handleResize);
      };
    }

    const handleFocusIn = (e: FocusEvent) => {
      const target = e.target as HTMLElement | null;
      if (
        target &&
        (['INPUT', 'TEXTAREA'].includes(target.tagName) ||
          target.getAttribute('contenteditable') === 'true')
      ) {
        setIsKeyboardVisible(true);
      }
    };
    const handleFocusOut = () => {
      setIsKeyboardVisible(false);
    };
    window.addEventListener('focusin', handleFocusIn);
    window.addEventListener('focusout', handleFocusOut);
    return () => {
      window.removeEventListener('focusin', handleFocusIn);
      window.removeEventListener('focusout', handleFocusOut);
    };
  }, [isBarsHidden]);

  // إبلاغ المكون الأب بارتفاع الشريط السفلي لتجنب تداخله مع شريط الحالة أو نهاية المستند
  useEffect(() => {
    if (!onBottomHeightChange) return;
    if (effectiveBarsHidden) {
      onBottomHeightChange(0);
      return;
    }
    const el = ribbonContainerRef.current;
    if (!el) return;
    const reportHeight = () => {
      onBottomHeightChange(el.getBoundingClientRect().height || 0);
    };
    reportHeight();
    if (typeof ResizeObserver !== 'undefined') {
      const ro = new ResizeObserver(reportHeight);
      ro.observe(el);
      return () => {
        ro.disconnect();
        onBottomHeightChange(0);
      };
    }
    return () => onBottomHeightChange(0);
  }, [onBottomHeightChange, effectiveBarsHidden, isRibbonCollapsed, activeTab]);
  const [showTablePicker, setShowTablePicker] = useState(false);
  const [tableRows, setTableRows] = useState(3);
  const [tableCols, setTableCols] = useState(3);
  const [showColorPicker, setShowColorPicker] = useState(false);
  const [showHighlightPicker, setShowHighlightPicker] = useState(false);
  const [showParagraphShadingMenu, setShowParagraphShadingMenu] = useState(false);
  const [showPaperSizeMenu, setShowPaperSizeMenu] = useState(false);
  const [showCustomMarginsModal, setShowCustomMarginsModal] = useState(false);
  const [customMargins, setCustomMargins] = useState(() =>
    getUnifiedMarginsCm(docState.margins, docState.customMargins)
  );
  useEffect(() => {
    setCustomMargins(getUnifiedMarginsCm(docState.margins, docState.customMargins));
  }, [docState.margins, docState.customMargins]);
  const [highlightMode, setHighlightMode] = useState<'text' | 'paragraph'>('text');
  const [showThemeMenu, setShowThemeMenu] = useState(false);
  const [showSpacingMenu, setShowSpacingMenu] = useState(false);
  const [showParagraphSpacingMenu, setShowParagraphSpacingMenu] = useState(false);
  const [showTextEffectsMenu, setShowTextEffectsMenu] = useState(false);
  const [showArabicMarksMenu, setShowArabicMarksMenu] = useState(false);
  const [showDirectionMenu, setShowDirectionMenu] = useState(false);
  const [showMarginsMenu, setShowMarginsMenu] = useState(false);
  const [showOrientationMenu, setShowOrientationMenu] = useState(false);
  const [showColumnsMenu, setShowColumnsMenu] = useState(false);
  const [showBreaksMenu, setShowBreaksMenu] = useState(false);
  const [showHeaderFooterMenu, setShowHeaderFooterMenu] = useState(false);
  const [showPageNumberMenu, setShowPageNumberMenu] = useState(false);
  const [showBorderMenu, setShowBorderMenu] = useState(false);
  const [borderModalTab, setBorderModalTab] = useState<'borders' | 'lines'>('borders');
  const [showFillEffectsModal, setShowFillEffectsModal] = useState(false);
  const [fillEffectsTab, setFillEffectsTab] = useState<'gradient' | 'pattern' | 'picture'>('gradient');
  const [showWatermarkMenu, setShowWatermarkMenu] = useState(false);
  const [showStampsMenu, setShowStampsMenu] = useState(false);
  const [showDocumentListMenu, setShowDocumentListMenu] = useState(false);
  const [showShapesMenu, setShowShapesMenu] = useState(false);
  const [showSymbolsMenu, setShowSymbolsMenu] = useState(false);
  const [showThemesMenu, setShowThemesMenu] = useState(false);
  const [showFindModal, setShowFindModal] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [replaceQuery, setReplaceQuery] = useState('');
  const [findScope, setFindScope] = useState<'auto' | 'document'>('auto');
  const [findStatusMsg, setFindStatusMsg] = useState<string | null>(null);
  const findSelectionSnapshotRef = useRef<WordSelectionSnapshot | null>(null);
  const [findHasSavedSelection, setFindHasSavedSelection] = useState(false);

  const [isTemplatesModalOpen, setIsTemplatesModalOpen] = useState(false);
  const [isPageBordersModalOpen, setIsPageBordersModalOpen] = useState(false);
  const [isTextGradientModalOpen, setIsTextGradientModalOpen] = useState(false);
  const [isTextEffectsModalOpen, setIsTextEffectsModalOpen] = useState(false);
  const [isParagraphShadingModalOpen, setIsParagraphShadingModalOpen] = useState(false);
  const [isSpellCheckOpen, setIsSpellCheckOpen] = useState(false);
  const {
    isSpellCheckerActive: isSmartSpellActive,
    toggleSmartSpellCheck,
    detectedErrors: smartDetectedErrors,
    applySmartCorrection,
    applyAllSmartCorrections,
  } = useSmartSpellChecker();
  const [isSaveStyleOpen, setIsSaveStyleOpen] = useState(false);
  const [copiedFormat, setCopiedFormat] = useState<any>(null);

  // Table Border Customization State
  const [showTableBorderMenu, setShowTableBorderMenu] = useState(false);
  const [showTableFormatRibbonMenu, setShowTableFormatRibbonMenu] = useState(false);
  const [tableBorderColor, setTableBorderColor] = useState('#334155');
  const [tableBorderWidth, setTableBorderWidth] = useState('1px');
  const [tableBorderStyle, setTableBorderStyle] = useState<'solid' | 'dashed' | 'dotted' | 'double' | 'groove'>('solid');
  const [tableBorderSides, setTableBorderSides] = useState({
    top: true,
    bottom: true,
    left: true,
    right: true,
    insideH: true,
    insideV: true
  });
  const [tableBorderTarget, setTableBorderTarget] = useState<'table' | 'cell'>('table');

  const handleApplyCustomTableBorder = (preset?: 'all' | 'outside' | 'inside' | 'top' | 'bottom' | 'left' | 'right' | 'horizontal' | 'vertical' | 'none') => {
    let sides = { ...tableBorderSides };
    if (preset === 'all') {
      sides = { top: true, bottom: true, left: true, right: true, insideH: true, insideV: true };
    } else if (preset === 'outside') {
      sides = { top: true, bottom: true, left: true, right: true, insideH: false, insideV: false };
    } else if (preset === 'inside') {
      sides = { top: false, bottom: false, left: false, right: false, insideH: true, insideV: true };
    } else if (preset === 'none') {
      sides = { top: false, bottom: false, left: false, right: false, insideH: false, insideV: false };
    } else if (preset === 'top') {
      sides = { ...sides, top: !sides.top };
    } else if (preset === 'bottom') {
      sides = { ...sides, bottom: !sides.bottom };
    } else if (preset === 'right') {
      sides = { ...sides, right: !sides.right };
    } else if (preset === 'left') {
      sides = { ...sides, left: !sides.left };
    } else if (preset === 'horizontal') {
      sides = { ...sides, insideH: !sides.insideH };
    } else if (preset === 'vertical') {
      sides = { ...sides, insideV: !sides.insideV };
    }

    setTableBorderSides(sides);

    if (onTableAction) {
      onTableAction('customBorder', JSON.stringify({
        sides,
        color: tableBorderColor,
        width: tableBorderWidth,
        style: tableBorderStyle,
        target: tableBorderTarget
      }));
    }
  };

  const handleOpenDropdown = (name: string, e: React.MouseEvent) => {
    if (name === 'fontFamily') toggleHomeMenu('fontFamily', e);
    else if (name === 'fontSize') toggleHomeMenu('fontSize', e);
    else if (name === 'textColor' || name === 'color') toggleHomeMenu('color', e);
    else if (name === 'highlight') toggleHomeMenu('highlight', e);
    else if (name === 'shading') toggleHomeMenu('shading', e);
    else if (name === 'quickPageColor') toggleHomeMenu('themes', e);
    else if (name === 'quickMargins') toggleHomeMenu('spacing', e);
    else if (name === 'coverPages') toggleHomeMenu('symbols', e);
    else if (name === 'modelElements') toggleHomeMenu('legalElements', e);
    else if (name === 'caseChange') toggleHomeMenu('textEffects', e);
    else if (name === 'underlineStyle') toggleHomeMenu('textEffects', e);
    else if (name === 'justify') toggleHomeMenu('spacing', e);
    else if (name === 'bullets' || name === 'numbering') toggleHomeMenu('spacing', e);
    else if (name === 'paragraphBorders') toggleHomeMenu('borders', e);
    else if (name === 'lineSpacing') toggleHomeMenu('spacing', e);
    else if (name === 'theme') toggleHomeMenu('themes', e);
    else if (name === 'direction') toggleHomeMenu('direction', e);
    else if (name === 'borders') toggleHomeMenu('borders', e);
    else if (name === 'tashkeel') toggleHomeMenu('arabicMarks', e);
    else toggleHomeMenu(name as any, e);
  };



  const handleApplyCourtTemplate = () => {
    onUpdateDoc({ contentHtml: COURT_APPEAL_MEMO_HTML });
  };

  const fontFamilies = WORD_FONT_FAMILIES;

  // Layout & Design specific popup states
  const [showLayoutMarginsMenu, setShowLayoutMarginsMenu] = useState(false);
  const [showLayoutSpacingMenu, setShowLayoutSpacingMenu] = useState(false);
  const [showLayoutParagraphSpacingMenu, setShowLayoutParagraphSpacingMenu] = useState(false);
  const [showLayoutPaperSizeMenu, setShowLayoutPaperSizeMenu] = useState(false);
  const [showLayoutColumnsMenu, setShowLayoutColumnsMenu] = useState(false);
  const [showGradientMenu, setShowGradientMenu] = useState(false);
  const [showAllPaperSizesModal, setShowAllPaperSizesModal] = useState(false);

  // Fixed positioning anchor for dropdowns to eliminate toolbar jumping and misalignment
  const [activeLayoutMenu, setActiveLayoutMenu] = useState<{
    id: 'margins' | 'paperSize' | 'columns' | 'spacing' | 'paragraphSpacing' | 'borders';
    rect: DOMRect;
  } | null>(null);

  // Active Home Tab Popup Menu State (Dynamic Visual Popups floating in front of document)
  type HomeMenuId = 
    | 'fontFamily'
    | 'fontSize'
    | 'color' 
    | 'highlight' 
    | 'shading' 
    | 'textEffects' 
    | 'gradient' 
    | 'arabicMarks' 
    | 'spacing' 
    | 'borders' 
    | 'themes'
    | 'direction'
    | 'symbols'
    | 'legalElements';

  const [internalActiveHomeMenu, setInternalActiveHomeMenu] = useState<{
    id: HomeMenuId;
    rect: DOMRect;
  } | null>(null);

  const activeHomeMenu = propActiveHomeMenu !== undefined ? propActiveHomeMenu : internalActiveHomeMenu;
  const setActiveHomeMenu = propSetActiveHomeMenu !== undefined ? propSetActiveHomeMenu : setInternalActiveHomeMenu;

  const [bordersTab, setBordersTab] = useState<'page' | 'paragraph'>('page');
  const [formatPainterMode, setFormatPainterMode] = useState<'off' | 'once' | 'locked'>('off');
  const [copiedStyle, setCopiedStyle] = useState<{
    fontFamily?: string;
    fontSize?: string;
    color?: string;
    fontWeight?: string;
    fontStyle?: string;
    textDecoration?: string;
    webkitTextStroke?: string;
    backgroundColor?: string;
    letterSpacing?: string;
    wordSpacing?: string;
    direction?: string;
    textAlign?: string;
    lineHeight?: string;
  } | null>(null);

  const formatPainterClickTimerRef = useRef<any>(null);

  const captureFormatFromCaret = () => {
    restoreSelection();
    const sel = window.getSelection();
    const range = sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current;
    const container = range?.commonAncestorContainer || sel?.anchorNode || null;
    const el = container ? (container.nodeType === 1 ? (container as HTMLElement) : container.parentElement) : null;
    if (!el) return null;

    const computed = window.getComputedStyle(el);
    const blockEl = el.closest('p, div, h1, h2, h3, h4, h5, h6, blockquote, li, td, th') as HTMLElement | null;
    const blockComputed = blockEl ? window.getComputedStyle(blockEl) : computed;

    return {
      fontFamily: computed.fontFamily,
      fontSize: computed.fontSize,
      color: computed.color,
      fontWeight: computed.fontWeight,
      fontStyle: computed.fontStyle,
      textDecoration: computed.textDecoration,
      webkitTextStroke: (computed as any).webkitTextStroke || el.style.webkitTextStroke || '',
      backgroundColor: computed.backgroundColor !== 'rgba(0, 0, 0, 0)' && computed.backgroundColor !== 'transparent' ? computed.backgroundColor : '',
      letterSpacing: computed.letterSpacing,
      wordSpacing: computed.wordSpacing,
      direction: blockComputed.direction || 'rtl',
      textAlign: blockComputed.textAlign || 'right',
      lineHeight: blockComputed.lineHeight,
    };
  };

  const handleToggleFormatPainter = (e: React.MouseEvent) => {
    e.stopPropagation();
    e.preventDefault();

    if (formatPainterClickTimerRef.current) {
      clearTimeout(formatPainterClickTimerRef.current);
      formatPainterClickTimerRef.current = null;
      // Double click detected -> Locked mode (continuous until ESC or click)
      const captured = captureFormatFromCaret();
      if (captured) {
        setCopiedStyle(captured);
        setFormatPainterMode('locked');
      }
      return;
    }

    formatPainterClickTimerRef.current = setTimeout(() => {
      formatPainterClickTimerRef.current = null;
      if (formatPainterMode !== 'off') {
        setFormatPainterMode('off');
        setCopiedStyle(null);
      } else {
        const captured = captureFormatFromCaret();
        if (captured) {
          setCopiedStyle(captured);
          setFormatPainterMode('once');
        }
      }
    }, 280);
  };

  // ESC key listener to cancel locked format painter
  useEffect(() => {
    const onKeyDown = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape' && formatPainterMode !== 'off') {
        setFormatPainterMode('off');
        setCopiedStyle(null);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [formatPainterMode]);

  const applyFormatPainterToSelection = () => {
    if (formatPainterMode === 'off' || !copiedStyle) return;
    if (typeof window !== 'undefined') {
      window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    }
    restoreSelection();
    const sel = window.getSelection();
    const editor =
      (sel?.anchorNode ? findContainingEditor(sel.anchorNode) : null) ||
      findContainingEditor(savedSelectionRef.current?.startContainer || null) ||
      getAllDocEditors()[0] ||
      null;

    if (sel && sel.rangeCount > 0 && !sel.isCollapsed && editor && editor.contains(sel.anchorNode)) {
      try {
        const range = sel.getRangeAt(0);
        const span = document.createElement('span');
        span.setAttribute('data-format-painted', 'true');

        if (copiedStyle.fontFamily) span.style.fontFamily = copiedStyle.fontFamily;
        if (copiedStyle.fontSize) span.style.fontSize = copiedStyle.fontSize;
        if (copiedStyle.color) span.style.color = copiedStyle.color;
        if (copiedStyle.fontWeight) span.style.fontWeight = copiedStyle.fontWeight;
        if (copiedStyle.fontStyle) span.style.fontStyle = copiedStyle.fontStyle;
        if (copiedStyle.textDecoration) span.style.textDecoration = copiedStyle.textDecoration;
        if (copiedStyle.webkitTextStroke) span.style.setProperty('-webkit-text-stroke', copiedStyle.webkitTextStroke);
        if (copiedStyle.backgroundColor) span.style.backgroundColor = copiedStyle.backgroundColor;
        if (copiedStyle.letterSpacing && copiedStyle.letterSpacing !== 'normal') span.style.letterSpacing = copiedStyle.letterSpacing;
        if (copiedStyle.wordSpacing && copiedStyle.wordSpacing !== 'normal') span.style.wordSpacing = copiedStyle.wordSpacing;

        // Apply paragraph level formatting if block is selected
        const containerNode = range.commonAncestorContainer;
        const blockEl = (containerNode.nodeType === 1 ? (containerNode as HTMLElement) : containerNode.parentElement)?.closest('p, div, h1, h2, h3, h4, h5, h6, blockquote, li, td, th') as HTMLElement | null;
        if (blockEl && editor.contains(blockEl)) {
          if (copiedStyle.direction) blockEl.dir = copiedStyle.direction;
          if (copiedStyle.textAlign) blockEl.style.textAlign = copiedStyle.textAlign;
          if (copiedStyle.lineHeight) blockEl.style.lineHeight = copiedStyle.lineHeight;
        }

        span.appendChild(range.extractContents());
        range.insertNode(span);

        const newRange = document.createRange();
        newRange.selectNodeContents(span);
        sel.removeAllRanges();
        sel.addRange(newRange);
        savedSelectionRef.current = newRange.cloneRange();

        onUpdateDoc({ contentHtml: getFullDocHtml() });
        editor.dispatchEvent(new Event('input', { bubbles: true }));
        window.dispatchEvent(new CustomEvent('word-force-reflow-pagination', { detail: { pageIndex: 0 } }));
      } catch (e) {}

      if (formatPainterMode === 'once') {
        setFormatPainterMode('off');
        setCopiedStyle(null);
      }
    }
  };

  const [customTextColor, setCustomTextColor] = useState(docState.textColor || '#000000');

  useEffect(() => {
    if (docState.textColor) {
      setCustomTextColor(docState.textColor);
    }
  }, [docState.textColor]);
  const [customHighlightColor, setCustomHighlightColor] = useState('#fef08a');
  const [customShadingColor, setCustomShadingColor] = useState('#f0fdf4');
  const [customBorderColor, setCustomBorderColor] = useState(docState.borderColor || '#1e3a8a');
  const [customFontSizeInput, setCustomFontSizeInput] = useState(String(docState.fontSize || 14));
  const [fontApplyScope, setFontApplyScope] = useState<'wholeDoc' | 'selected' | 'paragraph'>('selected');
  const [textColorApplyScope, setTextColorApplyScope] = useState<'wholeDoc' | 'selected' | 'paragraph'>('selected');
  const [colorPopupTab, setColorPopupTab] = useState<'solid' | 'gradient'>('solid');
  const [recentColors, setRecentColors] = useState<string[]>(() => {
    try {
      const saved = localStorage.getItem('office_recent_colors');
      if (saved) return JSON.parse(saved);
    } catch {}
    return ['#1e3a8a', '#b91c1c', '#047857', '#d97706', '#6d28d9', '#0f172a', '#2563eb', '#059669'];
  });
  const [gradientColor1, setGradientColor1] = useState('#2563eb');
  const [gradientColor2, setGradientColor2] = useState('#9333ea');
  const [gradientDirection, setGradientDirection] = useState('135deg');
  const [favoriteGradients, setFavoriteGradients] = useState<Array<{ id: string; name: string; gradient: string }>>(() => {
    try {
      const saved = localStorage.getItem('office_favorite_gradients');
      if (saved) return JSON.parse(saved);
    } catch {}
    return [];
  });

  const handleSaveFavoriteGradient = () => {
    const customGrad = `linear-gradient(${gradientDirection}, ${gradientColor1}, ${gradientColor2})`;
    const newItem = {
      id: Date.now().toString(),
      name: `تدرج ${favoriteGradients.length + 1}`,
      gradient: customGrad,
    };
    const updated = [newItem, ...favoriteGradients].slice(0, 12);
    setFavoriteGradients(updated);
    try {
      localStorage.setItem('office_favorite_gradients', JSON.stringify(updated));
    } catch {}
  };

  const handleRemoveFavoriteGradient = (id: string, e: React.MouseEvent) => {
    e.stopPropagation();
    const updated = favoriteGradients.filter((g) => g.id !== id);
    setFavoriteGradients(updated);
    try {
      localStorage.setItem('office_favorite_gradients', JSON.stringify(updated));
    } catch {}
  };
  const [showShortcutsGuideModal, setShowShortcutsGuideModal] = useState(false);
  const [showFontGalleryModal, setShowFontGalleryModal] = useState(false);
  const [fontGalleryCategory, setFontGalleryCategory] = useState<string>('all');
  const [fontGalleryWeight, setFontGalleryWeight] = useState<string>('');
  const [fontTestText, setFontTestText] = useState('أبجد هوز — الفوائد النحوية واللغوية الممتعة');
  const [fontSearchQuery, setFontSearchQuery] = useState('');
  const [recentFonts, setRecentFonts] = useState<RecentFontEntry[]>(() => loadRecentFonts());
  const [customFonts, setCustomFonts] = useState<CustomFontRecord[]>(() => getInstalledCustomFonts());
  const [customFontsModalState, setCustomFontsModalState] = useState<{ open: boolean; mode: 'add' | 'manage' }>({
    open: false,
    mode: 'manage',
  });

  useEffect(() => {
    const syncRecentFonts = (e?: Event) => {
      const detail = (e as CustomEvent<RecentFontEntry[]>)?.detail;
      if (Array.isArray(detail)) {
        setRecentFonts(detail);
      } else {
        setRecentFonts(loadRecentFonts());
      }
    };
    const syncCustomFonts = () => {
      setCustomFonts(getInstalledCustomFonts());
    };
    window.addEventListener(RECENT_FONTS_UPDATED_EVENT, syncRecentFonts);
    window.addEventListener(CUSTOM_FONTS_UPDATED_EVENT, syncCustomFonts);
    window.addEventListener('storage', syncRecentFonts);
    window.addEventListener('storage', syncCustomFonts);
    return () => {
      window.removeEventListener(RECENT_FONTS_UPDATED_EVENT, syncRecentFonts);
      window.removeEventListener(CUSTOM_FONTS_UPDATED_EVENT, syncCustomFonts);
      window.removeEventListener('storage', syncRecentFonts);
      window.removeEventListener('storage', syncCustomFonts);
    };
  }, []);

  const findGalleryFontCatalogEntry = (familyValue: string, optionalWeight?: string) => {
    const targetKey = buildRecentFontKey(familyValue, optionalWeight);
    const targetPrimary = normalizeFontPrimaryName(familyValue);
    let primaryFallback: WordFontFamilyItem | undefined;
    for (const item of WORD_FONT_FAMILIES) {
      if (buildRecentFontKey(item.value, item.fontWeight) === targetKey) {
        return item;
      }
      if (!primaryFallback && normalizeFontPrimaryName(item.value) === targetPrimary) {
        primaryFallback = item;
      }
    }
    return primaryFallback;
  };
  const [legalElementsTab, setLegalElementsTab] = useState<'badges' | 'boxes' | 'custom' | 'frames'>('badges');
  const [customBadgeNumber, setCustomBadgeNumber] = useState('5');
  const [customBadgeTitle, setCustomBadgeTitle] = useState('خامساً: في شأن المرافعات والإجراءات:');
  const [customBadgeColor, setCustomBadgeColor] = useState('#15803d');

  const getFontFamilyDisplayName = (currentFont?: string) => {
    if (!currentFont) return 'أميري';
    const cleanCurrent = currentFont.replace(/['"]/g, '').toLowerCase().trim();
    const found = WORD_FONT_FAMILIES.find((f) => {
      const cleanVal = f.value.replace(/['"]/g, '').toLowerCase().trim();
      const primaryCurrent = cleanCurrent.split(',')[0].trim();
      const primaryVal = cleanVal.split(',')[0].trim();
      return (
        primaryCurrent === primaryVal ||
        cleanVal.includes(primaryCurrent) ||
        cleanCurrent.includes(primaryVal) ||
        f.primary.toLowerCase() === primaryCurrent
      );
    });
    if (found) {
      return found.shortName || found.name.split(' (')[0];
    }
    const fallback = currentFont.split(',')[0].replace(/['"]/g, '').trim();
    return fallback || 'أميري';
  };

  // Custom Styles storage & state
  const [customStyles, setCustomStyles] = useState<Array<{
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
  }>>(() => {
    try {
      const saved = localStorage.getItem('office_word_custom_styles');
      if (saved) return JSON.parse(saved);
    } catch {}
    return [];
  });

  const [showSaveStyleModal, setShowSaveStyleModal] = useState(false);
  const [newStyleName, setNewStyleName] = useState('');

  // Persistent selection range tracker across all multi-page [data-doc-editor="true"] surfaces
  const savedSelectionRef = useRef<Range | null>(null);

  const getAllDocEditors = (): HTMLElement[] => {
    const pages = Array.from(document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]'));
    if (pages.length > 0) return pages;
    const fallback = document.getElementById('word-body-editable');
    return fallback ? [fallback] : [];
  };

  const findContainingEditor = (node: Node | null): HTMLElement | null => {
    if (!node) return null;
    const el = node.nodeType === 1 ? (node as HTMLElement) : node.parentElement;
    if (!el) return null;
    return (
      (el.closest('[data-doc-editor="true"]') as HTMLElement | null) ||
      (el.closest('#word-body-editable') as HTMLElement | null)
    );
  };

  const getActiveDocEditor = (sel?: Selection | null): HTMLElement | null => {
    const s = sel ?? window.getSelection();
    if (s && s.rangeCount > 0) {
      const ed =
        findContainingEditor(s.anchorNode) ||
        findContainingEditor(s.getRangeAt(0).commonAncestorContainer);
      if (ed) return ed;
    }
    if (savedSelectionRef.current) {
      const savedEd = findContainingEditor(savedSelectionRef.current.startContainer);
      if (savedEd) return savedEd;
    }
    const activeEd = findContainingEditor(document.activeElement);
    if (activeEd) return activeEd;
    return getAllDocEditors()[0] || null;
  };

  const getFullDocHtml = (): string => {
    const liveDoc = getLatestDocState ? getLatestDocState() : docState;
    const pages = Array.from(document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]'));
    if (pages.length > 0) {
      const metrics = calculateUnifiedPaperDimensionsAndScale(liveDoc);
      const currentMeta = calculateUnifiedDocumentPagesWithMeta(liveDoc.contentHtml, metrics);
      const mountedByIdx = new Map<number, string>();
      pages.forEach((p, domIdx) => {
        const clone = p.cloneNode(true) as HTMLElement;
        clone.querySelectorAll('[data-page-break="true"], .word-page-break').forEach((el) => el.remove());
        const attr = p.getAttribute('data-page-index');
        const idx = attr !== null ? parseInt(attr, 10) : domIdx;
        if (!Number.isNaN(idx)) {
          mountedByIdx.set(idx, clone.innerHTML);
        }
      });
      const total = Math.max(currentMeta.pages.length, pages.length);
      const chunks: string[] = [];
      for (let i = 0; i < total; i++) {
        chunks.push(mountedByIdx.get(i) ?? currentMeta.pages[i] ?? '<p><br></p>');
      }
      return reassembleLinkedDocumentHtml(chunks, currentMeta.manualBreakAfter, MANUAL_PAGE_BREAK_HTML);
    }
    return document.getElementById('word-body-editable')?.innerHTML || liveDoc.contentHtml;
  };

  const selectionSyncRafRef = useRef<number | null>(null);
  useEffect(() => {
    const handleSelectionChange = () => {
      if (selectionSyncRafRef.current !== null) return;
      selectionSyncRafRef.current = requestAnimationFrame(() => {
        selectionSyncRafRef.current = null;
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0 && findContainingEditor(sel.anchorNode)) {
          savedSelectionRef.current = sel.getRangeAt(0).cloneRange();
        }
      });
    };
    document.addEventListener('selectionchange', handleSelectionChange);
    return () => {
      if (selectionSyncRafRef.current !== null) {
        cancelAnimationFrame(selectionSyncRafRef.current);
        selectionSyncRafRef.current = null;
      }
      document.removeEventListener('selectionchange', handleSelectionChange);
    };
  }, []);

  const saveCurrentSelection = () => {
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const range = sel.getRangeAt(0);
      if (findContainingEditor(range.commonAncestorContainer) || findContainingEditor(sel.anchorNode)) {
        savedSelectionRef.current = range.cloneRange();
      }
    }
  };

  const restoreSelection = () => {
    if (savedSelectionRef.current) {
      const sel = window.getSelection();
      if (sel) {
        try {
          sel.removeAllRanges();
          sel.addRange(savedSelectionRef.current);
          return;
        } catch {}
      }
    }
    const editors = getAllDocEditors();
    if (editors[0]) {
      editors[0].focus();
    }
  };

  const toggleHomeMenu = (id: HomeMenuId, e: React.MouseEvent<HTMLElement>) => {
    e.preventDefault();
    e.stopPropagation();
    saveCurrentSelection();
    if (activeHomeMenu?.id === id) {
      setActiveHomeMenu(null);
    } else {
      closeAllDropdowns();
      const rect = e.currentTarget.getBoundingClientRect();
      setActiveHomeMenu({ id, rect });
    }
  };

  const getIntersectingBlocks = (range: Range | null, editors: HTMLElement[]): HTMLElement[] => {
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
        while (
          node &&
          !(node instanceof HTMLElement && (node.hasAttribute('data-doc-editor') || node.id === 'word-body-editable'))
        ) {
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

  const applyInlineStyleToRange = (
    effectiveRange: Range,
    prop: 'fontFamily' | 'fontWeight',
    value: string
  ) => {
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
      const extracted = effectiveRange.extractContents();
      extracted.querySelectorAll<HTMLElement>('*').forEach((child) => {
        if (prop === 'fontFamily') {
          child.style.fontFamily = '';
          if (child.tagName === 'FONT') child.removeAttribute('face');
        } else if (child.tagName === 'STRONG' || child.tagName === 'B' || child.style.fontWeight) {
          child.style.fontWeight = value;
        }
      });

      const span = document.createElement('span');
      if (prop === 'fontFamily') span.style.fontFamily = value;
      else span.style.fontWeight = value;
      span.appendChild(extracted);
      effectiveRange.insertNode(span);

      const newRange = document.createRange();
      newRange.selectNodeContents(span);
      sel?.removeAllRanges();
      sel?.addRange(newRange);
      savedSelectionRef.current = newRange.cloneRange();
      return;
    }

    const textNodes: Text[] = [];
    const walker = document.createTreeWalker(effectiveRange.commonAncestorContainer, NodeFilter.SHOW_TEXT, {
      acceptNode: (n) => {
        if (!n.nodeValue || !n.nodeValue.length) return NodeFilter.FILTER_SKIP;
        try {
          return effectiveRange.intersectsNode(n) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
        } catch {
          return NodeFilter.FILTER_SKIP;
        }
      },
    });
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
      if (!targetText.nodeValue) return;

      const parent = targetText.parentElement;
      if (
        parent &&
        parent.tagName === 'SPAN' &&
        parent.childNodes.length === 1 &&
        parent.getAttribute('data-inline-styled') === 'true'
      ) {
        if (prop === 'fontFamily') parent.style.fontFamily = value;
        else parent.style.fontWeight = value;
        createdSpans.push(parent);
      } else {
        const span = document.createElement('span');
        span.setAttribute('data-inline-styled', 'true');
        if (prop === 'fontFamily') span.style.fontFamily = value;
        else span.style.fontWeight = value;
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

  const applyFontWeight = (
    weightValue: string,
    explicitScope?: 'selected' | 'paragraph' | 'wholeDoc'
  ) => {
    const normalizedWeight = String(Number(weightValue) || 400);
    let scope = explicitScope || fontApplyScope;
    restoreSelection();
    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);

    if (scope === 'selected' && !hasSelection) {
      scope = 'paragraph';
    }

    const editors = getAllDocEditors();
    if (editors.length === 0) return;

    if (scope === 'wholeDoc') {
      editors.forEach((ed) => {
        ed.style.fontWeight = normalizedWeight;
        ed.style.fontVariationSettings = `'wght' ${normalizedWeight}`;
        ed.querySelectorAll<HTMLElement>('span, p, div, h1, h2, h3, h4, h5, h6, li, td, th, strong, b').forEach((el) => {
          if (el.tagName === 'STRONG' || el.tagName === 'B' || el.style.fontWeight) {
            el.style.fontWeight = normalizedWeight;
            el.style.fontVariationSettings = `'wght' ${normalizedWeight}`;
          }
        });
      });
      onUpdateDoc({
        isBold: Number(normalizedWeight) >= 600,
        contentHtml: getFullDocHtml(),
      });
    } else if (scope === 'paragraph') {
      const targetBlocks = getIntersectingBlocks(effectiveRange, editors);
      if (targetBlocks.length > 0) {
        targetBlocks.forEach((block) => {
          block.style.fontWeight = normalizedWeight;
          block.style.fontVariationSettings = `'wght' ${normalizedWeight}`;
          block.querySelectorAll<HTMLElement>('span, strong, b').forEach((child) => {
            if (child.tagName === 'STRONG' || child.tagName === 'B' || child.style.fontWeight) {
              child.style.fontWeight = normalizedWeight;
              child.style.fontVariationSettings = `'wght' ${normalizedWeight}`;
            }
          });
        });
      } else {
        editors.forEach((ed) => {
          ed.style.fontWeight = normalizedWeight;
          ed.style.fontVariationSettings = `'wght' ${normalizedWeight}`;
        });
      }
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
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    }

    const activeEd =
      (effectiveRange && findContainingEditor(effectiveRange.startContainer)) ||
      editors[0];
    if (activeEd) {
      activeEd.focus({ preventScroll: true });
      if (savedSelectionRef.current && sel) {
        try {
          sel.removeAllRanges();
          sel.addRange(savedSelectionRef.current);
        } catch {}
      }
      activeEd.dispatchEvent(new Event('input', { bubbles: true }));
    }
  };

  const applyFontFamily = (
    familyValue: string,
    explicitScope?: 'selected' | 'paragraph' | 'wholeDoc',
    optionalWeight?: string
  ) => {
    let scope = explicitScope || fontApplyScope;
    restoreSelection();
    const sel = window.getSelection();
    const effectiveRange =
      sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : savedSelectionRef.current || null;
    const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);

    if (scope === 'selected' && !hasSelection) {
      scope = 'paragraph';
    }

    const editors = getAllDocEditors();
    if (editors.length === 0) return;
    const isHandwriting = isHandwritingFontFamily(familyValue);
    ensureDocumentFontsLoaded([familyValue], 1200).catch(() => {});

    const galleryMeta = findGalleryFontCatalogEntry(familyValue, optionalWeight);
    setRecentFonts(
      recordRecentFontUsage({
        value: familyValue,
        weight: optionalWeight || galleryMeta?.fontWeight,
        name: galleryMeta?.name,
        shortName: galleryMeta?.shortName,
        sample: galleryMeta?.preview,
        tag: galleryMeta?.badge,
        isHandwriting:
          isHandwriting || galleryMeta?.category === 'الخطوط اليدوية الحقيقية',
      })
    );

    if (scope === 'wholeDoc') {
      editors.forEach((ed) => {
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
      onUpdateDoc({
        fontFamily: familyValue,
        ...(optionalWeight ? { isBold: Number(optionalWeight) >= 600 } : {}),
        contentHtml: getFullDocHtml(),
      });
    } else if (scope === 'paragraph') {
      const targetBlocks = getIntersectingBlocks(effectiveRange, editors);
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
        editors.forEach((ed) => {
          ed.style.fontFamily = familyValue;
          if (optionalWeight) ed.style.fontWeight = optionalWeight;
          if (isHandwriting) {
            ed.setAttribute('data-handwriting-font', 'true');
          } else {
            ed.removeAttribute('data-handwriting-font');
          }
        });
      }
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
      onUpdateDoc({ contentHtml: getFullDocHtml() });
    }

    const activeEd =
      (effectiveRange && findContainingEditor(effectiveRange.startContainer)) ||
      editors[0];
    if (activeEd) {
      activeEd.dispatchEvent(new Event('input', { bubbles: true }));
    }
    setActiveHomeMenu(null);
  };

  const handleApplyCourtAppealTemplate = () => {
    restoreSelection();
    onUpdateDoc({
      title: 'عريضة_الرد_والمرافعة_الختامية_القضية_42.docx',
      fontFamily: "'Amiri', serif",
      fontSize: 14,
      textColor: '#000000',
      lineSpacing: 1.5,
      paragraphSpacingBefore: 0,
      paragraphSpacingAfter: 3,
      firstLineIndent: 0,
      textAlign: 'justify',
      direction: 'rtl',
      borderStyle: 'none',
      pageBorderStyle: 'none',
      showBorders: false,
      margins: 'narrow',
      showHeader: false,
      showFooter: false,
      contentHtml: COURT_APPEAL_MEMO_HTML,
    });
    const editor = document.getElementById('word-body-editable');
    if (editor) {
      editor.innerHTML = COURT_APPEAL_MEMO_HTML;
      editor.focus();
    }
    setActiveHomeMenu(null);
  };

  const handleInsertLegalSnippet = (html: string) => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (!editor) return;

    editor.focus({ preventScroll: true });
    restoreSelection();

    const sel = window.getSelection();
    let inserted = false;

    if (sel && sel.rangeCount > 0 && editor.contains(sel.anchorNode)) {
      try {
        inserted = document.execCommand('insertHTML', false, html);
      } catch (e) {
        inserted = false;
      }
    }

    if (!inserted) {
      // Clean fallback: append HTML block directly to editor
      const tempDiv = document.createElement('div');
      tempDiv.innerHTML = html;
      while (tempDiv.firstChild) {
        editor.appendChild(tempDiv.firstChild);
      }
    }

    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveHomeMenu(null);
  };

  const handleInsertPage2Continuation = () => {
    handleInsertLegalSnippet(SNIPPETS_LEGAL.page2FullContinuation);
  };

  const applyFontSize = (size: number) => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (editor) editor.focus({ preventScroll: true });
    restoreSelection();
    setCustomFontSizeInput(String(size));
    const sel = window.getSelection();
    let appliedToSelection = false;
    let appliedToParagraph = false;
    if (sel && sel.rangeCount > 0 && !sel.isCollapsed && editor && editor.contains(sel.anchorNode)) {
      appliedToSelection = true;
      const range = sel.getRangeAt(0);
      const walker = document.createTreeWalker(range.commonAncestorContainer, NodeFilter.SHOW_ELEMENT, {
        acceptNode: (node) => {
          if (range.intersectsNode(node)) {
            return NodeFilter.FILTER_ACCEPT;
          }
          return NodeFilter.FILTER_SKIP;
        }
      });

      const nodesToUpdate: Node[] = [];
      if (range.startContainer.nodeType === 1 && range.intersectsNode(range.startContainer)) {
        nodesToUpdate.push(range.startContainer);
      }
      
      let node = walker.nextNode();
      while (node) {
        if (['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'LI', 'TD'].includes((node as HTMLElement).tagName)) {
          nodesToUpdate.push(node);
        }
        node = walker.nextNode();
      }

      if (nodesToUpdate.length === 0) {
        const span = document.createElement('span');
        span.style.fontSize = `${size}pt`;
        span.appendChild(range.extractContents());
        range.insertNode(span);
      } else {
        nodesToUpdate.forEach(el => (el as HTMLElement).style.fontSize = `${size}pt`);
      }
      
      savedSelectionRef.current = range.cloneRange();
    } else if (editor) {
      let node: Node | null = sel?.anchorNode || editor;
      let target: HTMLElement | null = null;
      while (node && node !== editor) {
        if (node.nodeType === 1 && ['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'LI', 'TD'].includes(node.nodeName)) {
          target = node as HTMLElement;
          break;
        }
        node = node.parentNode;
      }
      if (target) {
        appliedToParagraph = true;
        target.style.fontSize = `${size}pt`;
      } else {
        getAllDocEditors().forEach((ed) => {
          ed.style.fontSize = `${size}pt`;
        });
      }
    }
    if (editor) {
      if (appliedToSelection || appliedToParagraph) {
        onUpdateDoc({ contentHtml: getFullDocHtml() });
      } else {
        onUpdateDoc({ fontSize: size, contentHtml: getFullDocHtml() });
      }
      editor.dispatchEvent(new Event('input', { bubbles: true }));
    } else {
      onUpdateDoc({ fontSize: size });
    }
    setActiveHomeMenu(null);
  };

  const changeFontSize = (delta: number) => {
    const current = docState.fontSize || 14;
    const next = Math.max(8, Math.min(72, current + delta));
    applyFontSize(next);
  };

  const handleClearFormatting = () => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (editor) editor.focus({ preventScroll: true });
    restoreSelection();

    clearFormattingInParagraphs(docState.lineSpacing || 1.6);

    if (editor) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      editor.dispatchEvent(new Event('input', { bubbles: true }));
    }
  };

  const handleFormat = (command: string, value: string = '') => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (editor) {
      editor.focus({ preventScroll: true });
    }
    restoreSelection();
    document.execCommand('styleWithCSS', false, 'true');
    document.execCommand(command, false, value);
    saveCurrentSelection();
    if (editor) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      editor.dispatchEvent(new Event('input', { bubbles: true }));
    }
  };

  const addRecentColor = (col: string) => {
    if (!col || col === 'inherit' || col === 'transparent') return;
    setRecentColors((prev) => {
      const next = [col, ...prev.filter((c) => c.toLowerCase() !== col.toLowerCase())].slice(0, 8);
      try {
        localStorage.setItem('office_recent_colors', JSON.stringify(next));
      } catch {}
      return next;
    });
  };

  const applyTextGradient = (gradientCss: string) => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (!editor) return;

    const sel = window.getSelection();
    const hasSelection = sel && sel.rangeCount > 0 && !sel.isCollapsed && editor.contains(sel.anchorNode);

    if (hasSelection && sel) {
      try {
        const range = sel.getRangeAt(0);
        if (!range.collapsed) {
          const span = document.createElement('span');
          span.style.backgroundImage = gradientCss;
          span.style.setProperty('-webkit-background-image', gradientCss);
          span.style.webkitBackgroundClip = 'text';
          span.style.backgroundClip = 'text';
          span.style.webkitTextFillColor = 'transparent';
          span.style.display = 'inline-block';
          span.setAttribute('data-text-gradient', gradientCss);
          span.appendChild(range.extractContents());
          range.insertNode(span);

          const newRange = document.createRange();
          newRange.selectNodeContents(span);
          sel.removeAllRanges();
          sel.addRange(newRange);
          savedSelectionRef.current = newRange.cloneRange();
        }
      } catch (err) {}
      saveCurrentSelection();
    } else {
      getAllDocEditors().forEach((ed) => {
        ed.style.backgroundImage = gradientCss;
        ed.style.setProperty('-webkit-background-image', gradientCss);
        ed.style.webkitBackgroundClip = 'text';
        ed.style.backgroundClip = 'text';
        ed.style.webkitTextFillColor = 'transparent';
      });
    }

    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveHomeMenu(null);
  };

  const applyTextColor = (color: string, explicitScope?: 'selected' | 'paragraph' | 'wholeDoc') => {
    const scope = explicitScope || textColorApplyScope;
    const editors = getAllDocEditors();
    const editor = getActiveDocEditor();
    if (!editor) return;

    addRecentColor(color);
    editor.focus({ preventScroll: true });
    restoreSelection();

    const sel = window.getSelection();
    let hasSelection = sel && sel.rangeCount > 0 && !sel.isCollapsed && editor.contains(sel.anchorNode);

    if (!hasSelection && sel && sel.rangeCount > 0 && editor.contains(sel.anchorNode)) {
      try {
        const range = sel.getRangeAt(0);
        const node = range.startContainer;
        if (node && node.nodeType === Node.TEXT_NODE && node.textContent) {
          const text = node.textContent;
          const offset = range.startOffset;
          let start = offset;
          while (start > 0 && !/\s/.test(text[start - 1])) start--;
          let end = offset;
          while (end < text.length && !/\s/.test(text[end])) end++;
          if (end > start) {
            const wordRange = document.createRange();
            wordRange.setStart(node, start);
            wordRange.setEnd(node, end);
            sel.removeAllRanges();
            sel.addRange(wordRange);
            hasSelection = true;
          }
        }
      } catch (e) {}
    }

    const isWrapperContainer = (node: Element | null) =>
      Boolean(
        node &&
        (node.classList.contains('court-memo-document') ||
          node.classList.contains('pdf-content') ||
          node.classList.contains('docx-content') ||
          node.classList.contains('html-imported-content'))
      );

    if (scope === 'wholeDoc') {
      editors.forEach((ed) => {
        ed.style.color = color;
        ed.querySelectorAll('*').forEach((el) => {
          const htmlEl = el as HTMLElement;
          if (!htmlEl.dataset.badge && !htmlEl.classList.contains('badge') && !htmlEl.closest('[data-badge]')) {
            htmlEl.style.color = color;
          }
        });
      });
    } else if (scope === 'paragraph') {
      let node: Node | null = sel?.anchorNode || editor;
      let targetBlock: HTMLElement | null = null;
      while (node && node !== editor) {
        if (node.nodeType === 1 && ['P', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'DIV', 'LI', 'TD', 'TH', 'BLOCKQUOTE'].includes(node.nodeName)) {
          if (!isWrapperContainer(node as HTMLElement)) {
            targetBlock = node as HTMLElement;
            break;
          }
        }
        node = node.parentNode;
      }
      if (!targetBlock || targetBlock === editor) {
        targetBlock = editor.querySelector('p, h1, h2, h3, div:not(.court-memo-document):not(.pdf-content):not(.docx-content):not(.html-imported-content)') as HTMLElement | null;
      }

      if (targetBlock && targetBlock !== editor) {
        targetBlock.style.color = color;
        targetBlock.querySelectorAll('*').forEach((el) => {
          const htmlEl = el as HTMLElement;
          if (!htmlEl.dataset.badge && !htmlEl.closest('[data-badge]')) {
            htmlEl.style.color = color;
          }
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
            if (!range.collapsed) {
              const span = document.createElement('span');
              span.style.color = color;
              span.setAttribute('data-text-color', color);
              span.appendChild(range.extractContents());
              range.insertNode(span);
              const newRange = document.createRange();
              newRange.selectNodeContents(span);
              sel.removeAllRanges();
              sel.addRange(newRange);
            }
          } catch (err) {}
        }
      } else {
        editor.style.color = color;
      }
    }

    saveCurrentSelection();
    onUpdateDoc({ textColor: color, contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveHomeMenu(null);
  };

  const applyHighlightColor = (color: string) => {
    restoreSelection();
    const editors = getAllDocEditors();
    const editor = getActiveDocEditor();
    if (editor) editor.focus({ preventScroll: true });
    restoreSelection();
    const sel = window.getSelection();
    const hasSelection = sel && sel.rangeCount > 0 && !sel.isCollapsed && editor && editor.contains(sel.anchorNode);

    if (color === 'transparent' || !color) {
      if (hasSelection && sel) {
        try {
          const range = sel.getRangeAt(0);
          const parentMark = range.commonAncestorContainer.parentElement?.closest('mark');
          if (parentMark) {
            const parent = parentMark.parentNode;
            while (parentMark.firstChild) parent?.insertBefore(parentMark.firstChild, parentMark);
            parent?.removeChild(parentMark);
          } else {
            document.execCommand('removeFormat', false);
          }
        } catch {
          document.execCommand('removeFormat', false);
        }
      } else {
        editors.forEach((ed) => {
          ed.querySelectorAll('mark').forEach((m) => {
            const parent = m.parentNode;
            while (m.firstChild) parent?.insertBefore(m.firstChild, m);
            parent?.removeChild(m);
          });
        });
      }
    } else {
      if (hasSelection && sel) {
        try {
          const range = sel.getRangeAt(0);
          if (!range.collapsed) {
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
          }
        } catch (e) {
          try {
            document.execCommand('styleWithCSS', false, 'true');
            document.execCommand('hiliteColor', false, color);
          } catch {}
        }
      } else if (editor) {
        let node: Node | null = sel?.anchorNode || editor;
        let targetBlock: HTMLElement | null = null;
        while (node && node !== editor) {
          if (node.nodeType === 1 && ['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'LI', 'TD'].includes(node.nodeName)) {
            const h = node as HTMLElement;
            if (!h.classList.contains('court-memo-document') && !h.classList.contains('pdf-content') && !h.classList.contains('docx-content') && !h.classList.contains('html-imported-content')) {
              targetBlock = h;
              break;
            }
          }
          node = node.parentNode;
        }
        if (!targetBlock || targetBlock === editor) {
          targetBlock = editor.querySelector('p, h1, h2, h3, div:not(.court-memo-document):not(.pdf-content):not(.docx-content):not(.html-imported-content)') as HTMLElement | null;
        }
        if (targetBlock && targetBlock !== editor) {
          const mark = document.createElement('mark');
          mark.style.backgroundColor = color;
          mark.style.color = 'inherit';
          mark.innerHTML = targetBlock.innerHTML;
          targetBlock.innerHTML = '';
          targetBlock.appendChild(mark);
        }
      }
    }
    if (editor) {
      onUpdateDoc({ highlightColor: color, contentHtml: getFullDocHtml() });
      editor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    setActiveHomeMenu(null);
  };

  const applyParagraphShading = (color: string) => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (!editor) return;
    editor.focus({ preventScroll: true });
    restoreSelection();

    const sel = window.getSelection();
    let targetBlock: HTMLElement | null = null;
    if (sel && sel.rangeCount > 0) {
      let node: Node | null = sel.anchorNode;
      while (node && node !== editor) {
        if (node.nodeType === 1 && ['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'BLOCKQUOTE', 'LI', 'TD'].includes(node.nodeName)) {
          const h = node as HTMLElement;
          if (!h.classList.contains('court-memo-document') && !h.classList.contains('pdf-content') && !h.classList.contains('docx-content') && !h.classList.contains('html-imported-content')) {
            targetBlock = h;
            break;
          }
        }
        node = node.parentNode;
      }
    }
    if (!targetBlock || targetBlock === editor) {
      targetBlock = editor.querySelector('p, h1, h2, h3, blockquote, li, .court-memo-document > div') as HTMLElement | null;
    }
    if (targetBlock && targetBlock !== editor) {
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
    setActiveHomeMenu(null);
  };

  const applyTextEffect = (styleString: string) => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (!editor) return;
    editor.focus({ preventScroll: true });
    restoreSelection();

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
      let node: Node | null = sel?.anchorNode || editor;
      let targetHeading: HTMLElement | null = null;
      while (node && node !== editor) {
        if (node.nodeType === 1 && ['H1', 'H2', 'H3', 'H4', 'P', 'STRONG', 'B'].includes(node.nodeName)) {
          targetHeading = node as HTMLElement;
          break;
        }
        node = node.parentNode;
      }
      if (!targetHeading || targetHeading === editor) {
        targetHeading = editor.querySelector('h1, h2, h3, p') as HTMLElement | null;
      }
      if (targetHeading && targetHeading !== editor) {
        const existingStyle = targetHeading.getAttribute('style') || '';
        targetHeading.setAttribute('style', `${existingStyle}; ${styleString}`);
      } else {
        const html = `<span style="${styleString}">نص بتأثير بصري مميز</span>`;
        document.execCommand('insertHTML', false, html);
      }
    }
    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    setActiveHomeMenu(null);
  };

  const applyDiacritic = (char: string) => {
    restoreSelection();
    onExecCommand('insertText', char);
    const editor = getActiveDocEditor();
    if (editor) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      editor.dispatchEvent(new Event('input', { bubbles: true }));
    }
  };

  const applyParagraphBorder = (borderType: 'all' | 'box' | 'bottom' | 'top' | 'right' | 'left' | 'double_bottom' | 'none') => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (!editor) return;
    editor.focus({ preventScroll: true });
    restoreSelection();

    const sel = window.getSelection();
    let targetBlock: HTMLElement | null = null;
    if (sel && sel.rangeCount > 0) {
      let node: Node | null = sel.anchorNode;
      while (node && node !== editor) {
        if (node.nodeType === 1 && ['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'BLOCKQUOTE', 'LI', 'TD'].includes(node.nodeName)) {
          if (!(node as HTMLElement).classList.contains('court-memo-document')) {
            targetBlock = node as HTMLElement;
            break;
          }
        }
        node = node.parentNode;
      }
    }
    if (!targetBlock || targetBlock === editor) {
      targetBlock = editor.querySelector('p, h1, h2, h3, blockquote, li, .court-memo-document > div') as HTMLElement | null;
    }
    if (targetBlock && targetBlock !== editor) {
      targetBlock.style.border = '';
      targetBlock.style.borderTop = '';
      targetBlock.style.borderBottom = '';
      targetBlock.style.borderRight = '';
      targetBlock.style.borderLeft = '';
      targetBlock.style.padding = '';

      if (borderType === 'none') {
        // already cleared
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
    setActiveHomeMenu(null);
  };

  const applyListCommand = (cmd: 'insertUnorderedList' | 'insertOrderedList' | 'outdent' | 'indent') => {
    restoreSelection();
    const sel = window.getSelection();
    const editor = getActiveDocEditor(sel);
    if (!editor) return;
    if (document.activeElement !== editor) {
      editor.focus({ preventScroll: true });
      restoreSelection();
    }
    document.execCommand(cmd, false, undefined);
    const updatedSel = window.getSelection();
    const node = updatedSel?.anchorNode;
    const el = node?.nodeType === 1 ? (node as HTMLElement) : node?.parentElement;
    if (cmd === 'insertUnorderedList') {
      const ul = el?.closest('ul');
      if (ul && editor.contains(ul)) {
        ul.style.listStyleType = 'disc';
      }
    }
    normalizeEditorListsDirection(editor, docState.direction || 'rtl', { targetElement: el || null });
    saveCurrentSelection();
    onUpdateDoc({ contentHtml: getFullDocHtml() });
    editor.dispatchEvent(new Event('input', { bubbles: true }));
  };

  const applyCustomStyle = (cs: {
    fontFamily?: string;
    fontSize?: number;
    isBold?: boolean;
    textColor?: string;
    backgroundColor?: string;
  }) => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (editor) editor.focus({ preventScroll: true });
    restoreSelection();
    
    if (cs.fontFamily) applyFontFamily(cs.fontFamily);
    if (cs.fontSize) applyFontSize(cs.fontSize);
    if (cs.textColor) applyTextColor(cs.textColor);
    if (cs.backgroundColor) applyParagraphShading(cs.backgroundColor);
    if (cs.isBold) {
      document.execCommand('bold', false);
    }
    if (editor) {
      onUpdateDoc({
        contentHtml: getFullDocHtml(),
        ...(cs.fontFamily ? { fontFamily: cs.fontFamily } : {}),
        ...(cs.fontSize ? { fontSize: cs.fontSize } : {}),
        ...(cs.textColor ? { textColor: cs.textColor } : {}),
        ...(cs.backgroundColor ? { paragraphBgColor: cs.backgroundColor } : {})
      });
      editor.dispatchEvent(new Event('input', { bubbles: true }));
    }
  };

  const handleSaveCurrentStyle = () => {
    const title = newStyleName.trim() || `نمط مخصص ${customStyles.length + 1}`;
    const newStyle = {
      id: `custom_${Date.now()}`,
      title,
      preview: 'Aa أب',
      cardClass: 'border-purple-500 bg-purple-50/70 text-purple-950 font-bold',
      fontFamily: docState.fontFamily,
      fontSize: docState.fontSize,
      isBold: docState.isBold,
      textColor: docState.textColor,
      backgroundColor: docState.paragraphBgColor,
    };
    const updated = [...customStyles, newStyle];
    setCustomStyles(updated);
    try {
      localStorage.setItem('office_word_custom_styles', JSON.stringify(updated));
    } catch {}
    setShowSaveStyleModal(false);
    setNewStyleName('');
  };

  const handleDeleteCustomStyle = (id: string) => {
    const updated = customStyles.filter((s) => s.id !== id);
    setCustomStyles(updated);
    try {
      localStorage.setItem('office_word_custom_styles', JSON.stringify(updated));
    } catch {}
  };

  const applyPageBorder = (
    style: 'none' | 'royal' | 'court' | 'islamic' | 'certificate' | 'double' | 'triple' | 'gold' | 'classic' | 'dashed' | 'shadow' | 'single' | any,
    color?: string,
    width?: number
  ) => {
    const isNone = style === 'none';
    const borderCol = color || (style === 'gold' ? '#b45309' : (style === 'islamic' || style === 'royal' || style === 'court' || style === 'double') ? '#1e3a8a' : '#334155');
    const borderW = width || (style === 'gold' || style === 'islamic' || style === 'royal' || style === 'court' ? 3 : 2);
    onUpdateDoc({
      showBorders: !isNone,
      borderStyle: style,
      borderColor: borderCol,
      borderWidth: borderW,
    });
    setActiveHomeMenu(null);
  };

  const applyTheme = (theme: {
    pageBgColor: string;
    textColor: string;
    fontFamily: string;
    showBorders: boolean;
    borderStyle: any;
    borderColor: string;
    borderWidth: number;
    lineSpacing: number;
  }) => {
    const editors = getAllDocEditors();
    if (editors.length > 0) {
      const pageSheet = document.getElementById('word-document-page');
      if (pageSheet) {
        pageSheet.style.backgroundColor = theme.pageBgColor;
      }
      editors.forEach((ed) => {
        ed.style.color = theme.textColor;
        ed.style.fontFamily = theme.fontFamily;
        ed.style.lineHeight = String(theme.lineSpacing);
        ed.querySelectorAll('p, h1, h2, h3, h4, li, .court-memo-document').forEach((el) => {
          const htmlEl = el as HTMLElement;
          if (!htmlEl.dataset.badge && !htmlEl.closest('[data-badge]')) {
            htmlEl.style.color = theme.textColor;
          }
        });
      });
      onUpdateDoc({
        ...theme,
        contentHtml: getFullDocHtml(),
      });
      editors[0].dispatchEvent(new Event('input', { bubbles: true }));
    } else {
      onUpdateDoc(theme);
    }
    setActiveHomeMenu(null);
  };

  const toggleLayoutMenu = (
    id: 'margins' | 'paperSize' | 'columns' | 'spacing' | 'paragraphSpacing' | 'borders' | 'breaks' | 'pageColor' | 'watermark',
    e: React.MouseEvent<HTMLElement>
  ) => {
    e.stopPropagation();
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && findContainingEditor(sel.anchorNode)) {
      try {
        savedSelectionRef.current = sel.getRangeAt(0).cloneRange();
      } catch {}
    }
    if (activeLayoutMenu?.id === id) {
      setActiveLayoutMenu(null);
    } else {
      closeAllDropdowns();
      const rect = e.currentTarget.getBoundingClientRect();
      setActiveLayoutMenu({ id, rect });
    }
  };

  const getDropdownFixedStyle = (rect: DOMRect | undefined, width: number = 360, zIndex: number = 250): React.CSSProperties => {
    if (!rect) return { display: 'none' };
    const openUpward = rect.top > window.innerHeight * 0.55;
    let right = window.innerWidth - rect.right;
    if (right < 8) right = 8;
    if (right + width > window.innerWidth - 8) {
      right = Math.max(8, window.innerWidth - width - 8);
    }
    return {
      position: 'fixed',
      ...(openUpward
        ? {
            bottom: `${Math.max(8, window.innerHeight - rect.top + 6)}px`,
            maxHeight: `${Math.max(160, rect.top - 16)}px`,
            overflowY: 'auto' as const,
          }
        : {
            top: `${rect.bottom + 6}px`,
            maxHeight: `${Math.max(160, window.innerHeight - rect.bottom - 16)}px`,
            overflowY: 'auto' as const,
          }),
      right: `${right}px`,
      width: `${Math.min(width, window.innerWidth - 16)}px`,
      maxWidth: 'calc(100vw - 16px)',
      zIndex,
      backgroundColor: '#ffffff',
      boxShadow: '0 25px 50px -12px rgba(0, 0, 0, 0.25)',
    };
  };

  // File Tab and Menu states (Matching User Screenshots 1 & 2)
  const [showFileMenuDrawer, setShowFileMenuDrawer] = useState(false);
  const [showDrawerOtherFormats, setShowDrawerOtherFormats] = useState(false);
  const [showOtherFormatsMenu, setShowOtherFormatsMenu] = useState(false);
  const [showShareModal, setShowShareModal] = useState(false);
  const [showDocInfoModal, setShowDocInfoModal] = useState(false);
  const [saveSuccessNotification, setSaveSuccessNotification] = useState(false);
  const [copiedLink, setCopiedLink] = useState(false);
  const [showTocDropdown, setShowTocDropdown] = useState(false);
  const [tocAnchorRect, setTocAnchorRect] = useState<DOMRect | null>(null);

  // Ribbon Drag & Scroll Handling (ميزة سحب وتمرير الأشرطة وعدم تجميدها)
  const toolbarScrollRef = useRef<HTMLDivElement>(null);
  const isDraggingRef = useRef(false);
  const startXRef = useRef(0);
  const scrollLeftRef = useRef(0);

  const handleScrollBy = (offset: number) => {
    if (toolbarScrollRef.current) {
      toolbarScrollRef.current.scrollBy({ left: offset, behavior: 'smooth' });
    }
  };

  const handleToolbarMouseDown = (e: React.MouseEvent) => {
    const target = e.target as HTMLElement;
    if (target.closest('button, select, input, a, [role="button"]')) {
      return;
    }
    const el = toolbarScrollRef.current;
    if (!el) return;
    isDraggingRef.current = true;
    startXRef.current = e.pageX - el.offsetLeft;
    scrollLeftRef.current = el.scrollLeft;
  };

  const handleToolbarMouseMove = (e: React.MouseEvent) => {
    if (!isDraggingRef.current || !toolbarScrollRef.current) return;
    e.preventDefault();
    const x = e.pageX - toolbarScrollRef.current.offsetLeft;
    const walk = (x - startXRef.current) * 1.5;
    toolbarScrollRef.current.scrollLeft = scrollLeftRef.current - walk;
  };

  const handleToolbarMouseUp = () => {
    isDraggingRef.current = false;
  };

  const handleToolbarWheel = (e: React.WheelEvent) => {
    if (toolbarScrollRef.current && (Math.abs(e.deltaX) > 0 || Math.abs(e.deltaY) > 0)) {
      toolbarScrollRef.current.scrollLeft += (e.deltaY || e.deltaX);
    }
  };

  const closeAllDropdowns = () => {
    setActiveHomeMenu(null);
    setActiveLayoutMenu(null);
    setShowMarginsMenu(false);
    setShowOrientationMenu(false);
    setShowPaperSizeMenu(false);
    setShowColumnsMenu(false);
    setShowBreaksMenu(false);
    setShowHeaderFooterMenu(false);
    setShowPageNumberMenu(false);
    setShowColorPicker(false);
    setShowHighlightPicker(false);
    setShowParagraphShadingMenu(false);
    setShowSpacingMenu(false);
    setShowParagraphSpacingMenu(false);
    setShowTextEffectsMenu(false);
    setShowArabicMarksMenu(false);
    setShowDirectionMenu(false);
    setShowBorderMenu(false);
    setShowWatermarkMenu(false);
    setShowStampsMenu(false);
    setShowTablePicker(false);
    setShowThemeMenu(false);
    setShowDocumentListMenu(false);
    setShowShapesMenu(false);
    setShowSymbolsMenu(false);
    setShowLayoutMarginsMenu(false);
    setShowLayoutSpacingMenu(false);
    setShowLayoutParagraphSpacingMenu(false);
    setShowLayoutPaperSizeMenu(false);
    setShowLayoutColumnsMenu(false);
    setShowGradientMenu(false);
    setShowAllPaperSizesModal(false);
    setShowFileMenuDrawer(false);
    setShowDrawerOtherFormats(false);
    setShowOtherFormatsMenu(false);
    setShowShareModal(false);
    setShowDocInfoModal(false);
    setShowTocDropdown(false);
    setTocAnchorRect(null);
  };

  const isAnyDropdownOpen = Boolean(
    activeHomeMenu !== null ||
    activeLayoutMenu !== null ||
    showMarginsMenu || showOrientationMenu || showPaperSizeMenu || showColumnsMenu || 
    showBreaksMenu || showHeaderFooterMenu || showPageNumberMenu || showColorPicker || 
    showHighlightPicker || showParagraphShadingMenu || showSpacingMenu || 
    showParagraphSpacingMenu || showTextEffectsMenu || showArabicMarksMenu || 
    showDirectionMenu || showBorderMenu || showWatermarkMenu || showStampsMenu || 
    showTablePicker || showThemeMenu || showDocumentListMenu || showShapesMenu || 
    showSymbolsMenu || showLayoutMarginsMenu || showLayoutSpacingMenu || 
    showLayoutParagraphSpacingMenu || showLayoutPaperSizeMenu || showLayoutColumnsMenu || 
    showGradientMenu || showAllPaperSizesModal || showFileMenuDrawer || showOtherFormatsMenu ||
    showTocDropdown
  );

  const getDocStats = () => {
    const liveDoc = getLatestDocState ? getLatestDocState() : docState;
    const cleanText = liveDoc.contentHtml.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
    const words = cleanText ? cleanText.split(/\s+/).length : 0;
    const charsWithSpaces = cleanText.length;
    const charsNoSpaces = cleanText.replace(/\s/g, '').length;
    const paragraphs = (liveDoc.contentHtml.match(/<(p|h[1-6]|li|div)[^>]*>/gi) || []).length || 1;
    const estimatedPages = Math.max(1, Math.ceil(words / 300));
    const readingTimeMin = Math.max(1, Math.ceil(words / 200));
    const approxSizeKb = Math.max(1, Math.round(new Blob([liveDoc.contentHtml]).size / 1024));

    return {
      words,
      charsWithSpaces,
      charsNoSpaces,
      paragraphs,
      estimatedPages,
      readingTimeMin,
      approxSizeKb,
    };
  };

  const handleExportMarkdown = () => {
    const liveDoc = getLatestDocState ? getLatestDocState() : docState;
    const text = liveDoc.contentHtml
      .replace(/<h1[^>]*>(.*?)<\/h1>/gi, '# $1\n\n')
      .replace(/<h2[^>]*>(.*?)<\/h2>/gi, '## $1\n\n')
      .replace(/<h3[^>]*>(.*?)<\/h3>/gi, '### $1\n\n')
      .replace(/<strong[^>]*>(.*?)<\/strong>/gi, '**$1**')
      .replace(/<b[^>]*>(.*?)<\/b>/gi, '**$1**')
      .replace(/<em[^>]*>(.*?)<\/em>/gi, '*$1*')
      .replace(/<i[^>]*>(.*?)<\/i>/gi, '*$1*')
      .replace(/<p[^>]*>(.*?)<\/p>/gi, '$1\n\n')
      .replace(/<br\s*[\/]?>/gi, '\n')
      .replace(/<li[^>]*>(.*?)<\/li>/gi, '- $1\n');
    const clean = text.replace(/<[^>]*>/g, '');
    const blob = new Blob(['\ufeff', clean], { type: 'text/markdown;charset=utf-8' });
    const rawTitle = liveDoc.title.replace(/\.(docx|doc|html|txt|md)$/i, '');
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${rawTitle}.md`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handlePerformSave = async () => {
    onSaveDocument();
    try {
      // 1. Update saved documents library
      const deviceDocs = JSON.parse(localStorage.getItem('office_saved_device_documents') || '[]');
      const cleanName = docState.title.replace(/\.(docx|doc|html|txt|pdf)$/i, '');
      const existingIdx = deviceDocs.findIndex((d: any) => d.title === docState.title || d.name === cleanName);
      const newEntry = {
        title: docState.title.endsWith('.docx') ? docState.title : `${docState.title}.docx`,
        name: cleanName,
        format: 'docx',
        folder: 'Documents',
        storage: 'مساحة تخزين الجهاز',
        date: new Date().toISOString(),
        mode: 'word',
      };
      if (existingIdx >= 0) {
        deviceDocs[existingIdx] = newEntry;
      } else {
        deviceDocs.unshift(newEntry);
      }
      localStorage.setItem('office_saved_device_documents', JSON.stringify(deviceDocs.slice(0, 50)));

      // 2. Download genuine .docx file directly to device
      await exportWordAsDocx(getLatestDocState ? getLatestDocState() : docState);
    } catch (e) {
      console.error('Save error:', e instanceof Error ? e.message : String(e));
    }
    setSaveSuccessNotification(true);
    setTimeout(() => setSaveSuccessNotification(false), 3500);
  };

  // Helper calculations for Margins and Spacing synchronized with paperDimensions
  const resolvedUnifiedMargins = getUnifiedMarginsCm(docState.margins, docState.customMargins);
  const currentVerticalMargin = resolvedUnifiedMargins.top;
  const currentSideMargin = resolvedUnifiedMargins.right;

  const triggerMarginsReflow = () => {
    requestAnimationFrame(() => {
      try {
        window.dispatchEvent(new CustomEvent('word-force-reflow-pagination'));
      } catch {}
    });
  };

  const handleUpdateVerticalMargin = (val: number) => {
    const clamped = Math.max(0.0, Math.min(5.0, Math.round(val * 100) / 100));
    onUpdateDoc({
      margins: 'custom',
      customMargins: {
        top: clamped,
        bottom: clamped,
        left: currentSideMargin,
        right: currentSideMargin,
      },
      marginTopBottom: undefined,
      marginLeftRight: undefined,
    });
    triggerMarginsReflow();
  };

  const handleUpdateSideMargin = (val: number) => {
    const clamped = Math.max(0.0, Math.min(5.0, Math.round(val * 100) / 100));
    onUpdateDoc({
      margins: 'custom',
      customMargins: {
        top: currentVerticalMargin,
        bottom: currentVerticalMargin,
        left: clamped,
        right: clamped,
      },
      marginTopBottom: undefined,
      marginLeftRight: undefined,
    });
    triggerMarginsReflow();
  };

  const currentLineSpacing = docState.lineSpacing || 1.05;

  const handleUpdateLineSpacing = (val: number) => {
    const clamped = Math.max(0.1, Math.min(3.0, Math.round(val * 100) / 100));
    onUpdateDoc({ lineSpacing: clamped });
  };

  // 1. Full Word Ribbon Tabs with all 9 MS Word Style Tabs
  const tabs: { id: WordRibbonTab; label: string; badge?: string }[] = [
    { id: 'file', label: 'ملف' },
    { id: 'home', label: 'الرئيسية' },
    { id: 'insert', label: 'إدراج' },
    ...(isTableActive || activeTab === 'table' ? [{ id: 'table' as const, label: 'أدوات الجدول', badge: 'جدول' }] : []),
    ...(isImageActive || activeTab === 'picture' ? [{ id: 'picture' as const, label: 'تنسيق الصورة 🖼️', badge: 'صورة' }] : []),
    { id: 'layout', label: 'تخطيط الصفحة' },
    { id: 'design', label: 'تصميم' },
    { id: 'references', label: 'مراجع' },
    { id: 'review', label: 'مراجعة' },
    { id: 'view', label: 'عرض' },
  ];

  // References and Review Tab states
  const [citationStyle, setCitationStyle] = useState<'APA' | 'MLA' | 'Chicago' | 'IEEE'>('APA');
  const [isTrackChangesEnabled, setIsTrackChangesEnabled] = useState(false);
  const [isDocumentProtected, setIsDocumentProtected] = useState(false);
  const [autoSaveEnabled, setAutoSaveEnabled] = useState(true);
  const [autoSaveInterval, setAutoSaveInterval] = useState(30);
  const [proofLanguage, setProofLanguage] = useState('العربية (اليمن)');

  // References Helper: Auto-Generate Table of Contents
  const handleGenerateTableOfContents = () => {
    restoreSelection();
    const editors = getAllDocEditors();
    const editor = getActiveDocEditor();
    if (!editor) return;

    let tocItemsHtml = '';
    const collectedHeadings: Array<{ el: Element; pageNum: number }> = [];
    editors.forEach((ed, pIdx) => {
      ed.querySelectorAll('h1, h2, h3').forEach((h) => {
        collectedHeadings.push({ el: h, pageNum: pIdx + 1 });
      });
    });

    if (collectedHeadings.length > 0) {
      collectedHeadings.forEach(({ el: h, pageNum }, idx) => {
        const text = h.textContent?.trim() || `عنوان ${idx + 1}`;
        const level = h.tagName.toLowerCase();
        const indent = level === 'h1' ? '0px' : level === 'h2' ? '16px' : '32px';
        const fontSize = level === 'h1' ? '13px' : '12px';
        const fontWeight = level === 'h1' ? 'bold' : 'normal';
        tocItemsHtml += `
          <div style="display: flex; justify-content: space-between; align-items: center; margin: 6px 0; padding-right: ${indent}; font-size: ${fontSize}; font-weight: ${fontWeight}; border-bottom: 1px dotted #cbd5e1; padding-bottom: 2px;">
            <span style="color: #1e3a8a;">${text}</span>
            <span style="color: #64748b; font-size: 11px; font-family: monospace;">صفحة ${pageNum}</span>
          </div>
        `;
      });
    } else {
      tocItemsHtml = `
        <div style="display: flex; justify-content: space-between; font-size: 12px; margin: 4px 0; border-bottom: 1px dotted #cbd5e1; padding-bottom: 2px;">
          <span>1. المقدمة والافتتاحية الرسمية</span><span style="color: #64748b; font-family: monospace;">صفحة 1</span>
        </div>
        <div style="display: flex; justify-content: space-between; font-size: 12px; margin: 4px 0; border-bottom: 1px dotted #cbd5e1; padding-bottom: 2px;">
          <span>2. الوقائع والطلبات الأصولية</span><span style="color: #64748b; font-family: monospace;">صفحة 1</span>
        </div>
        <div style="display: flex; justify-content: space-between; font-size: 12px; margin: 4px 0; border-bottom: 1px dotted #cbd5e1; padding-bottom: 2px;">
          <span>3. الأسباب والمأخذ الشرعية والقانونية</span><span style="color: #64748b; font-family: monospace;">صفحة 2</span>
        </div>
        <div style="display: flex; justify-content: space-between; font-size: 12px; margin: 4px 0; border-bottom: 1px dotted #cbd5e1; padding-bottom: 2px;">
          <span>4. الخاتمة والطلبات الختامية</span><span style="color: #64748b; font-family: monospace;">صفحة 2</span>
        </div>
      `;
    }

    const fullTocHtml = `
      <div class="word-toc-block my-5 p-4 border-2 border-blue-900 bg-slate-50/90 rounded-xl shadow-xs" contenteditable="false" data-toc="true">
        <div style="font-weight: 900; font-size: 15px; color: #1e3a8a; border-bottom: 2px solid #1e3a8a; padding-bottom: 6px; margin-bottom: 12px; display: flex; justify-content: space-between; align-items: center;">
          <span>📑 جدول المحتويات والفهارس الآلي</span>
          <span style="font-size: 10px; background: #dbeafe; color: #1e40af; padding: 2px 8px; border-radius: 10px;">توليد تلقائي ✓</span>
        </div>
        ${tocItemsHtml}
      </div>
      <p><br></p>
    `;

    onExecCommand('insertHTML', fullTocHtml);
    onUpdateDoc({ contentHtml: getFullDocHtml() });
  };

  // References Helper: Insert Footnote
  const handleInsertFootnote = () => {
    restoreSelection();
    const editors = getAllDocEditors();
    const editor = getActiveDocEditor();
    if (!editor) return;

    const footnotesCount =
      editors.reduce((sum, ed) => sum + ed.querySelectorAll('.word-footnote-ref').length, 0) + 1;
    const noteText = prompt(`أدخل نص الحاشية السفلية رقم [${footnotesCount}]:`, 'انظر المرجع المعتمد ص 45.');
    if (!noteText) return;

    const refHtml = `<sup class="word-footnote-ref font-bold text-blue-600 cursor-pointer" title="${noteText}">[${footnotesCount}]</sup>`;
    onExecCommand('insertHTML', refHtml);

    const footnoteBlockHtml = `
      <div class="word-footnote-item text-[11px] text-slate-600 border-t border-slate-300 mt-4 pt-1.5 font-serif">
        <span style="font-weight: bold; color: #1e3a8a;">[${footnotesCount}]</span> ${noteText}
      </div>
    `;
    onExecCommand('insertHTML', footnoteBlockHtml);
    onUpdateDoc({ contentHtml: getFullDocHtml() });
  };

  // References Helper: Insert Citation
  const handleInsertCitation = (style: string = citationStyle) => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (!editor) return;

    const author = prompt('اسم المؤلف أو المصدر:', 'عبد الوهاب، أحمد');
    const year = prompt('سنة النشر:', '2024');
    if (!author) return;

    let citationText = `(${author}، ${year})`;
    if (style === 'IEEE') citationText = `[1]`;
    else if (style === 'MLA') citationText = `(${author} 45)`;

    const citHtml = `<span class="word-citation bg-slate-100 text-blue-900 px-1.5 py-0.5 rounded text-[11px] font-bold border border-slate-300">${citationText}</span>`;
    onExecCommand('insertHTML', citHtml);
    onUpdateDoc({ contentHtml: getFullDocHtml() });
  };

  // References Helper: Insert Bibliography
  const handleInsertBibliography = (style: string = citationStyle) => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (!editor) return;

    const bibHtml = `
      <div class="word-bibliography-block my-6 p-4 border-t-2 border-blue-900 bg-slate-50/70 rounded-lg">
        <div style="font-size: 14px; font-weight: bold; color: #1e3a8a; margin-bottom: 10px; border-bottom: 1px solid #e2e8f0; padding-bottom: 4px;">📚 قائمة المراجع والمصادر (${style})</div>
        <div style="font-size: 11.5px; color: #334155; line-height: 1.8;">
          <p style="margin-bottom: 6px;">• عبد الوهاب، أحمد (2024). <i>موسوعة أحكام القضاء والتوثيق الشرعي</i>. دار الفكر العربي، الطبعة الأولى.</p>
          <p style="margin-bottom: 6px;">• وزارة العدل (1446هـ). <i>دليل المذكرات والدعاوى النموذجية</i>. مطابع القضاء، الجمهورية اليمنية.</p>
        </div>
      </div>
      <p><br></p>
    `;
    onExecCommand('insertHTML', bibHtml);
    onUpdateDoc({ contentHtml: getFullDocHtml() });
  };

  // Review Helper: Add Comment
  const handleAddComment = () => {
    restoreSelection();
    const editor = getActiveDocEditor();
    if (!editor) return;

    const commentText = prompt('أدخل نص التعليق أو الملاحظة للمراجع:', 'يرجى مراجعة الصياغة والتأكد من المواد القانونية.');
    if (!commentText) return;

    const commentHtml = `
      <mark style="background-color: #fef08a; padding: 2px 4px; border-radius: 3px; position: relative;" title="تعليق مراجع: ${commentText}">
        ${window.getSelection()?.toString() || 'ملاحظة مراجعة'}
        <span style="font-size: 9px; background: #ea580c; color: white; padding: 1px 4px; border-radius: 8px; margin-right: 3px; font-weight: bold;" contenteditable="false">💬 ${commentText}</span>
      </mark>
    `;
    onExecCommand('insertHTML', commentHtml);
    onUpdateDoc({ contentHtml: getFullDocHtml() });
  };

  // Official Borders List
  const borderStylesList = [
    { id: 'none', label: 'بدون إطار (صفحة ناصعة بدون حدود افتراضية 🚫)' },
    { id: 'single', label: 'إطار أحادي بسيط (Single Line 1pt)' },
    { id: 'double', label: 'إطار كحلي مزدوج (Double Navy 3pt)' },
    { id: 'court', label: 'إطار مذكرات المحاكم والدعاوى القضائية (Court Frame)' },
    { id: 'royal', label: 'إطار أندلسي ملكي مزخرف (Royal Frame)' },
    { id: 'islamic', label: 'إطار زخرفي إسلامي ديواني (❖)' },
    { id: 'certificate', label: 'إطار شهادات التقدير والوثائق المعتمدة' },
    { id: 'triple', label: 'إطار ثلاثي الخطوط فاخر (Triple Line)' },
    { id: 'gold', label: 'إطار ذهبي فاخر' },
    { id: 'classic', label: 'إطار رفيع كلاسيكي' },
    { id: 'dashed', label: 'إطار مقطع / منقط (Dashed Line)' },
    { id: 'shadow', label: 'إطار مجسم مع ظل (3D Shadow Box)' },
  ];

  const handleInsertOfficialStamp = (type: 'court' | 'approved' | 'signature') => {
    setShowStampsMenu(false);
    if (type === 'court') {
      const html = `
        <div style="display: inline-block; border: 2px double #1e3a8a; border-radius: 50%; width: 130px; height: 130px; text-align: center; padding: 12px; margin: 10px; color: #1e3a8a; font-family: 'Amiri', serif; vertical-align: middle; box-shadow: inset 0 0 0 1px #1e3a8a; transform: rotate(-5deg); background: rgba(239, 246, 255, 0.4);">
          <div style="font-size: 10px; font-weight: bold; border-bottom: 1px solid #1e3a8a; padding-bottom: 2px;">الجمهورية اليمنية</div>
          <div style="font-size: 11px; font-weight: bold; margin-top: 4px;">وزارة العدل</div>
          <div style="font-size: 12px; font-weight: 900; margin: 3px 0;">محكمة القفر</div>
          <div style="font-size: 9px; font-weight: bold; border-top: 1px solid #1e3a8a; padding-top: 2px;">قلم التوثيق الشرعي</div>
        </div>
      `;
      onExecCommand('insertHTML', html);
    } else if (type === 'approved') {
      const html = `
        <div style="display: inline-block; border: 2px solid #047857; border-radius: 8px; padding: 8px 16px; margin: 8px; color: #047857; font-weight: bold; text-align: center; transform: rotate(2deg); background: #ecfdf5;">
          <div style="font-size: 13px;">✓ صودق عليه بموجب الأصول</div>
          <div style="font-size: 10px; color: #065f46; margin-top: 2px;">سجل رسمي رقم: ${Math.floor(1000 + Math.random() * 9000)} / لسنة 1446هـ</div>
        </div>
      `;
      onExecCommand('insertHTML', html);
    } else if (type === 'signature') {
      const html = `
        <div style="display: flex; gap: 24px; margin: 20px 0; text-align: center; border-top: 1px dashed #cbd5e1; padding-top: 12px;">
          <div style="flex: 1;">
            <div style="font-weight: bold; font-size: 12px;">المقر بما فيه (الطرف الأول):</div>
            <div style="height: 50px; border: 1px dashed #cbd5e1; margin-top: 6px; border-radius: 4px; display: flex; align-items: center; justify-content: center; color: #94a3b8; font-size: 11px;">(البصمة والتوقيع)</div>
          </div>
          <div style="flex: 1;">
            <div style="font-weight: bold; font-size: 12px;">توقيع الكاتب والأمين الشرعي:</div>
            <div style="height: 50px; border: 1px dashed #cbd5e1; margin-top: 6px; border-radius: 4px; display: flex; align-items: center; justify-content: center; color: #94a3b8; font-size: 11px;">(المصادقة والتوقيع)</div>
          </div>
          <div style="flex: 1;">
            <div style="font-weight: bold; font-size: 12px;">خاتم وتوقيع رئيس المحكمة:</div>
            <div style="height: 50px; border: 1px dashed #cbd5e1; margin-top: 6px; border-radius: 4px; display: flex; align-items: center; justify-content: center; color: #94a3b8; font-size: 11px;">(الختم الرسمي)</div>
          </div>
        </div>
      `;
      onExecCommand('insertHTML', html);
    }
  };

  const handleFindReplace = () => {
    if (!searchQuery) return;
    window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    const capturedSnapshot = findScope === 'auto' ? findSelectionSnapshotRef.current : null;
    const res = findAndReplaceInWord({
      searchQuery,
      replaceQuery,
      scope: findScope,
      capturedSnapshot,
    });
    if (res.replacedCount > 0) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      window.dispatchEvent(new CustomEvent('word-force-reflow-pagination', { detail: { pageIndex: 0 } }));
      setFindStatusMsg(
        `تم استبدال ${res.replacedCount} موضع (${res.scope === 'selection' ? 'النص المحدد' : 'كامل المستند'}) ✓`
      );
      setTimeout(() => {
        setShowFindModal(false);
        setFindStatusMsg(null);
      }, 750);
    } else {
      setFindStatusMsg('لم يتم العثور على نتائج مطابقة في النطاق المحدد');
    }
  };

  const handleFindModalSpaceCleanup = (cleanupMode: 'normalize' | 'stripAll') => {
    window.dispatchEvent(new CustomEvent('word-prepare-atomic-history'));
    const capturedSnapshot = findScope === 'auto' ? findSelectionSnapshotRef.current : null;
    const res = cleanupExtraWhitespaceInWord({
      mode: cleanupMode,
      scope: findScope,
      capturedSnapshot,
    });
    if (res.changed) {
      onUpdateDoc({ contentHtml: getFullDocHtml() });
      window.dispatchEvent(new CustomEvent('word-force-reflow-pagination', { detail: { pageIndex: 0 } }));
      setFindStatusMsg(
        cleanupMode === 'normalize'
          ? `تم توحيد المسافات الزائدة (${res.scope === 'selection' ? 'النص المحدد' : 'كامل المستند'}) ✓`
          : `تم حذف المسافات بالكامل (${res.scope === 'selection' ? 'النص المحدد' : 'كامل المستند'}) ✓`
      );
    } else {
      setFindStatusMsg('لا توجد مسافات زائدة في النطاق المحدد');
    }
  };

  const handleOpenExternalAiPlatform = (platform: ExternalAiPlatformId) => {
    const liveDoc = getLatestDocState ? getLatestDocState() : docState;
    const plainDocText = (liveDoc.contentHtml || '')
      .replace(/<[^>]+>/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();

    launchExternalAiPlatform({
      platform,
      documentText: plainDocText,
      documentTitle: liveDoc.title || 'مستند وورد',
      style: 'legal',
      openNewTab: false,
    });

    if (onOpenPlatformMiniWindow) {
      onOpenPlatformMiniWindow(platform);
    } else {
      onOpenWordAi?.('external', platform);
    }
  };

  const insertDocumentContext = useMemo(() => {
    if (activeTab !== 'insert') return '';
    const liveDoc = getLatestDocState ? getLatestDocState() : docState;
    return `${liveDoc.title || ''} ${(liveDoc.contentHtml || '').slice(0, 1800).replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim()}`.slice(0, 600);
  }, [activeTab, docState.title]);

  const ribbonTabs: Array<{ id: WordRibbonTab; label: string; badge?: string }> = [
    { id: 'file', label: 'ملف' },
    { id: 'home', label: 'الرئيسية' },
    { id: 'insert', label: 'إدراج' },
    ...(isTableActive || activeTab === 'table' ? [{ id: 'table' as const, label: 'أدوات الجدول', badge: 'جدول' }] : []),
    ...(isImageActive || activeTab === 'picture' ? [{ id: 'picture' as const, label: 'تنسيق الصورة', badge: 'صورة' }] : []),
    { id: 'layout', label: 'تخطيط' },
    { id: 'design', label: 'تصميم' },
    { id: 'view', label: 'عرض' },
    { id: 'references', label: 'مراجع' },
    { id: 'review', label: 'مراجعة' },
    { id: 'ai', label: 'الذكاء الاصطناعي ✨', badge: 'Gemini' },

  ];

  const handleRibbonButtonMouseDown = (e: React.MouseEvent) => {
    const target = e.target as HTMLElement;
    if (target.closest('button') && !target.closest('input, select, textarea, label')) {
      e.preventDefault();
    }
  };

  return (
    <div
      ref={ribbonContainerRef}
      tabIndex={-1}
      data-bottom-ribbon-root="true"
      style={{ bottom: `calc(1.0cm + ${effectiveBarsHidden ? 0 : keyboardHeight}px)` }}
      className={`fixed left-0 right-0 z-40 bg-gradient-to-b from-sky-100 via-sky-50 to-blue-100 border-t-2 border-t-sky-300 border-b-[2.5px] border-b-sky-500 rounded-t-2xl select-none no-print shadow-[0_-8px_30px_-6px_rgba(2,132,199,0.25)] overflow-visible ribbon-touch-optimize text-slate-800 ${
        effectiveBarsHidden ? 'hidden pointer-events-none' : 'block'
      }`}
      dir="rtl"
    >
      {/* شريط التبويبات السفلي المدمج */}
      <div
        onMouseDown={handleRibbonButtonMouseDown}
        className="flex items-center bg-gradient-to-b from-blue-950/95 via-slate-900/90 to-blue-900/80 border-b border-blue-800/80 rounded-t-2xl px-2.5 h-[34px] min-h-[34px] overflow-x-auto overflow-y-hidden touch-pan-x scrollbar-none gap-1.5 text-[11.5px] font-bold"
      >
        {ribbonTabs.map((t) => {
          const isActive = activeTab === t.id;
          return (
            <button
              key={t.id}
              type="button"
              onClick={() => {
                if (isRibbonCollapsed) setIsRibbonCollapsed(false);
                onSelectTab(t.id);
              }}
              className={`flex items-center gap-1.5 px-3 h-[28px] rounded-t-xl text-[11.5px] transition-all cursor-pointer shrink-0 whitespace-nowrap ${
                isActive
                  ? (t.id === 'picture' || t.id === 'table')
                    ? 'bg-gradient-to-b from-amber-300 via-amber-200 to-orange-300 text-amber-950 border-t-2 border-t-amber-500 border-x border-amber-400 border-b-transparent font-extrabold shadow-[0_0_14px_rgba(245,158,11,0.6)] -mb-[1px] z-10'
                    : 'bg-gradient-to-b from-blue-600 via-blue-500 to-indigo-600 text-white border-t-2 border-t-amber-400 border-x border-blue-400 border-b-transparent font-extrabold shadow-[0_0_14px_rgba(59,130,246,0.6)] -mb-[1px] z-10'
                  : 'bg-slate-800/85 hover:bg-slate-750 text-slate-200 hover:text-white border border-slate-700/80 font-semibold'
              }`}
            >
              <span>{t.label}</span>
              {t.badge && (
                <span className={`text-[9.5px] px-1.5 py-0.2 rounded font-mono font-bold ${
                  isActive ? 'bg-amber-400/90 text-amber-950' : 'bg-slate-700 text-blue-300 border border-slate-600'
                }`}>
                  {t.badge}
                </span>
              )}
            </button>
          );
        })}

        {/* Ribbon Collapse/Expand, Manual Hide Bars & Unified Top Bar Toggle Buttons */}
        <div className="mr-auto flex items-center gap-1.5 shrink-0">
          {onToggleBarsHidden && (
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={onToggleBarsHidden}
              className="flex items-center gap-1 px-2.5 h-[26px] text-[10.5px] font-bold text-amber-200 bg-gradient-to-b from-amber-600/30 to-orange-600/30 hover:from-amber-600/50 hover:to-orange-600/50 border border-amber-500/60 rounded-lg transition cursor-pointer shrink-0 whitespace-nowrap shadow-xs"
              title="طَي شريط التبويبات وشريط الحالة السفلية مؤقتاً (مع بقاء مفاتيح CTRL/ALT/SHIFT نشطة)"
            >
              <ChevronDown className="w-3 h-3 text-amber-300" />
              <span>طَي الأشرطة</span>
            </button>
          )}
          {onToggleUnifiedTopBar && (
            <button
              type="button"
              onClick={onToggleUnifiedTopBar}
              className="flex items-center gap-1 px-2.5 h-[26px] text-[10.5px] font-semibold text-slate-200 bg-slate-800 hover:bg-slate-700 border border-slate-600 rounded-lg transition cursor-pointer shrink-0 whitespace-nowrap shadow-xs"
              title="التبديل إلى الشريط العلوي الموحد المدمج (1.0 سم)"
            >
              <span className="text-blue-300 font-mono font-bold">م / 772492559</span>
            </button>
          )}
          <div className="w-px h-4 bg-slate-700 mx-0.5 shrink-0" />
          <button
            type="button"
            onClick={() => setIsRibbonCollapsed(!isRibbonCollapsed)}
            className="w-[26px] h-[26px] flex items-center justify-center text-slate-200 hover:text-white bg-slate-800 hover:bg-slate-700 border border-slate-600 rounded-lg transition cursor-pointer shrink-0 shadow-xs"
            title={isRibbonCollapsed ? "إظهار شريط الأدوات" : "طَي شريط الأدوات"}
          >
            {isRibbonCollapsed ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
          </button>
        </div>
      </div>

      {/* شريط الأدوات المنبثق في سطرين أفقيين مع التمرير السلس */}
      {!isRibbonCollapsed && (
        <div
          data-ribbon-two-row-content="true"
          data-ribbon-active-tab={activeTab}
          onMouseDown={handleRibbonButtonMouseDown}
          onWheel={(e) => {
            const target = e.target as HTMLElement | null;
            const row = target?.closest('.ribbon-scroll-row') as HTMLElement | null;
            if (row && row.scrollWidth > row.clientWidth && Math.abs(e.deltaY) > Math.abs(e.deltaX)) {
              row.scrollLeft -= e.deltaY;
            }
          }}
          className="ribbon-two-row-panel relative bg-gradient-to-b from-sky-100 via-sky-50 to-blue-100 border-b border-sky-300/80 px-2 w-full overflow-y-auto overflow-x-hidden text-slate-800 text-[11.5px] shadow-xs"
        >
          {/* ================= FILE TAB (ملف) - سطرين ================= */}
          {activeTab === 'file' && (
            <div className="ribbon-tab-content-group w-full">
              {/* السطر الأول: إنشاء وفتح وحفظ */}
              <div className="ribbon-scroll-row">
                <button
                  type="button"
                  onClick={onNewDocument}
                  className="flex items-center gap-1.5 px-2.5 h-[28px] bg-blue-600 hover:bg-blue-700 text-white rounded-lg font-bold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                  title="إنشاء مستند جديد خالي تماماً من أي بيانات (Ctrl+N)"
                >
                  <FilePlus className="w-3.5 h-3.5" />
                  <span>جديد فارغ</span>
                </button>

                <button
                  type="button"
                  onClick={onOpenDocument}
                  className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                  title="فتح واستيراد مستند محلي (.docx, .doc, .pdf, .xlsx, .xls, .txt, .html)"
                >
                  <FolderOpen className="w-3.5 h-3.5 text-sky-700" />
                  <span>فتح مستند...</span>
                </button>

                {onOpenXlsxDocument && (
                  <button
                    type="button"
                    onClick={onOpenXlsxDocument}
                    className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-emerald-50 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                    title="فتح ملف إكسل (.xlsx, .xls, .csv) مباشرة"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                    <span>فتح XLSX</span>
                  </button>
                )}

                {onOpenPdfDocument && (
                  <button
                    type="button"
                    onClick={onOpenPdfDocument}
                    className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-rose-50 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                    title="فتح ملف PDF من الجهاز"
                  >
                    <FileText className="w-3.5 h-3.5 text-rose-600" />
                    <span>فتح PDF</span>
                  </button>
                )}

                {onOpenScanner && (
                  <button
                    type="button"
                    onClick={onOpenScanner}
                    className="flex items-center gap-1 px-2.5 h-[28px] bg-sky-600 hover:bg-sky-700 text-white rounded-lg font-bold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                    title="اسكنر ذكي / مسح ضوئي للأوراق واستخراج النص (يعمل بدون إنترنت وباتصال)"
                  >
                    <ScanLine className="w-3.5 h-3.5" />
                    <span>اسكنر ذكي</span>
                  </button>
                )}

                {onOpenLocalStorage && (
                  <button
                    type="button"
                    onClick={onOpenLocalStorage}
                    className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-purple-50 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                    title="استيراد المستندات من تخزين الجهاز المحلي أندرويد"
                  >
                    <Smartphone className="w-3.5 h-3.5 text-purple-700" />
                    <span>استيراد أندرويد</span>
                  </button>
                )}

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                <button
                  type="button"
                  onClick={handlePerformSave}
                  className="flex items-center gap-1 px-2.5 h-[28px] bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg font-bold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                  title="حفظ المستند في الذاكرة المحلية والهاتف (Ctrl+S)"
                >
                  <Save className="w-3.5 h-3.5" />
                  <span>حفظ (Ctrl+S)</span>
                </button>

                {onSaveAsDocument && (
                  <button
                    type="button"
                    onClick={onSaveAsDocument}
                    className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                    title="حفظ المستند باسم وتصديره بصيغ متعددة"
                  >
                    <FileDown className="w-3.5 h-3.5 text-indigo-600" />
                    <span>حفظ باسم...</span>
                  </button>
                )}

                <button
                  type="button"
                  onClick={() => exportWordAsDocx(getLatestDocState ? getLatestDocState() : docState)}
                  className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/80 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                  title="تصدير وحفظ المستند كملف Microsoft Word (.docx)"
                >
                  <FileText className="w-3.5 h-3.5 text-sky-700" />
                  <span>تصدير DOCX</span>
                </button>
              </div>

              {/* السطر الثاني: تصدير، طباعة، مشاركة، قوالب، إحصائيات */}
              <div className="ribbon-scroll-row">
                <button
                  type="button"
                  onClick={onExportPdf}
                  className="flex items-center gap-1 px-2.5 h-[28px] bg-rose-600 hover:bg-rose-700 text-white rounded-lg font-bold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                  title="تصدير المستند كملف PDF عالي الجودة"
                >
                  <FileDown className="w-3.5 h-3.5" />
                  <span>تصدير PDF</span>
                </button>

                <button
                  type="button"
                  onClick={onPrint}
                  className="flex items-center gap-1 px-2.5 h-[28px] bg-sky-700 hover:bg-sky-800 text-white rounded-lg font-bold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                  title="طباعة مباشرة أو معاينة الطباعة"
                >
                  <Printer className="w-3.5 h-3.5" />
                  <span>طباعة</span>
                </button>

                {onShareDocument && (
                  <button
                    type="button"
                    onClick={onShareDocument}
                    className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                    title="مشاركة المستند عبر الواتساب أو البلوتوث"
                  >
                    <Share2 className="w-3.5 h-3.5 text-sky-700" />
                    <span>مشاركة</span>
                  </button>
                )}

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                {onOpenRecentDocsModal && (
                  <button
                    type="button"
                    onClick={onOpenRecentDocsModal}
                    className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-amber-50 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                    title="عرض آخر المستندات المفتوحة وإعدادات الوضع الافتراضي الدائم للمحرر"
                  >
                    <Clock className="w-3.5 h-3.5 text-amber-600" />
                    <span>آخر المستندات</span>
                  </button>
                )}

                {onOpenTemplates && (
                  <button
                    type="button"
                    onClick={onOpenTemplates}
                    className="flex items-center gap-1 px-2.5 h-[28px] bg-gradient-to-r from-violet-600 to-indigo-600 hover:from-violet-700 hover:to-indigo-700 text-white rounded-lg font-bold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                    title="فتح مكتبة القوالب الجاهزة"
                  >
                    <Sparkles className="w-3.5 h-3.5 text-amber-300" />
                    <span>مكتبة القوالب</span>
                  </button>
                )}

                {onSaveCurrentAsDefault && (
                  <button
                    type="button"
                    onClick={onSaveCurrentAsDefault}
                    className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                    title="تثبيت كافة إعدادات المحرر الحالية كوضع افتراضي دائم"
                  >
                    <BookmarkCheck className="w-3.5 h-3.5 text-sky-700" />
                    <span>تثبيت كافتراضي</span>
                  </button>
                )}

                <button
                  type="button"
                  onClick={() => {
                    const stats = getDocStats();
                    alert(`📊 معلومات وإحصائيات المستند:\n• عنوان المستند: ${docState.title}\n• عدد الكلمات: ${stats.words} كلمة\n• عدد الأحرف مع الفواصل: ${stats.charsWithSpaces} حرف\n• عدد الأحرف بدون فواصل: ${stats.charsNoSpaces} حرف\n• عدد الفقرات: ${stats.paragraphs} فقرة\n• الصفحات التقريبية: ${stats.estimatedPages} صفحة\n• زمن القراءة المتوقع: ${stats.readingTimeMin} دقيقة`);
                  }}
                  className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition shrink-0 cursor-pointer"
                  title="عرض معلومات وإحصائيات الكلمات والأحرف وقراءة المستند"
                >
                  <Info className="w-3.5 h-3.5 text-sky-700" />
                  <span>إحصائيات المستند</span>
                </button>
              </div>
            </div>
          )}

          {/* ================= HOME TAB (الرئيسية) - سطرين عبر WordHomeTab ================= */}
          {activeTab === 'home' && (
            <WordHomeTab
              docState={docState}
              getLatestDocState={getLatestDocState}
              onUpdateDoc={onUpdateDoc}
              onExecCommand={onExecCommand}
              onUndo={onUndo}
              onRedo={onRedo}
              canUndo={canUndo}
              canRedo={canRedo}
              undoCount={undoCount}
              redoCount={redoCount}
              onOpenFontGallery={() => {
                saveCurrentSelection();
                const sel = window.getSelection();
                const hasSel =
                  Boolean(sel && sel.rangeCount > 0 && !sel.isCollapsed && findContainingEditor(sel.anchorNode)) ||
                  Boolean(savedSelectionRef.current && !savedSelectionRef.current.collapsed);
                setFontApplyScope(hasSel ? 'selected' : 'paragraph');
                setShowFontGalleryModal(true);
              }}
              onOpenFindReplace={(_mode, prefillSearch) => {
                const snap = captureWordSelectionSnapshot();
                findSelectionSnapshotRef.current = snap;
                setFindHasSavedSelection(hasActiveWordTextSelection(snap));
                setFindScope('auto');
                if (prefillSearch !== undefined) {
                  setSearchQuery(prefillSearch);
                  setReplaceQuery(prefillSearch === '^w' ? ' ' : '');
                }
                setFindStatusMsg(null);
                setShowFindModal(true);
              }}
              onOpenSaveStyle={() => setShowSaveStyleModal(true)}
              onAddNewPage={onAddNewPage}
              formatPainterActive={formatPainterMode !== 'off'} formatPainterMode={formatPainterMode}
              onToggleFormatPainter={handleToggleFormatPainter}
              onApplyFormatPainter={applyFormatPainterToSelection}
              extraRow2={
                <>
                  <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />
                  <div
                    data-ribbon-badge="true"
                    className="flex items-center gap-1 text-[11px] text-emerald-800 font-bold bg-emerald-50/95 px-2.5 h-[36px] rounded-lg border border-emerald-200/90 shrink-0 whitespace-nowrap"
                  >
                    <Check className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                    <span>محفوظ ✓</span>
                  </div>
                </>
              }
            />
          )}

          {/* ================= AI TAB (الذكاء الاصطناعي ✨) - سطرين أفقيين ================= */}
          {activeTab === 'ai' && (
            <div className="ribbon-tab-content-group w-full py-0.5">
              {/* السطر الأول: المساعد الشامل وأدوات الصياغة والتشكيل والتدقيق */}
              <div
                dir="rtl"
                className="ribbon-scroll-row flex flex-row flex-nowrap items-center whitespace-nowrap overflow-x-auto gap-1.5 px-1.5 w-full"
              >
                {/* زر المساعد الرئيسي البارز */}
                <button
                  type="button"
                  onClick={() => onOpenWordAi?.('rewrite')}
                  className="h-[28px] px-3 bg-gradient-to-r from-blue-600 via-indigo-600 to-purple-600 hover:from-blue-700 hover:to-purple-700 text-white rounded-lg font-black text-[11px] flex items-center gap-1.5 shadow-sm transition active:scale-95 cursor-pointer shrink-0 whitespace-nowrap border border-indigo-400"
                  title="فتح لوحة مساعد الذكاء الاصطناعي الشاملة داخل المحرر"
                >
                  <Sparkles className="w-3.5 h-3.5 text-amber-300 animate-spin-slow shrink-0" />
                  <span>فتح المساعد الشامل 🤖</span>
                </button>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                {/* مجموعة الصياغة والتحسين */}
                <div className="flex flex-row flex-nowrap items-center whitespace-nowrap bg-sky-50/80 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  <span className="text-[10.5px] font-bold text-slate-600 px-1.5 border-l border-sky-200/80 shrink-0 whitespace-nowrap">
                    الصياغة:
                  </span>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('rewrite', 'enhance_text')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-indigo-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="تحسين النص وضبط الصياغة وعلامات الترقيم فوراً"
                  >
                    <span>✨ تحسين النص</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('rewrite', 'format_paragraphs')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-cyan-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="تحسين وتنسيق الفقرات وتنظيم الفواصل والترقيم"
                  >
                    <span>📑 تنسيق الفقرات</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('rewrite', 'legal')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-blue-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="صياغة قضائية وقانونية رصينة للدعاوى والمرافعات"
                  >
                    <span>⚖️ قضائي وقانوني</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('rewrite', 'formal')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-slate-800 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="صياغة رسمية إدارية ومعاريض حكومية"
                  >
                    <span>🏛️ رسمي وإداري</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('rewrite', 'eloquent')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-purple-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="صياغة فصيحة وبليغة لغوياً"
                  >
                    <span>📜 فصيح وبليغ</span>
                  </button>
                </div>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                {/* مجموعة التشكيل والتدقيق */}
                <div className="flex flex-row flex-nowrap items-center whitespace-nowrap bg-sky-50/80 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => onOpenWordAi?.('rewrite', 'create_table')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-teal-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="إنشاء أو تنسيق جدول احترافي من بيانات المستند أو التحديد"
                  >
                    <span>📊 جدول ذكي</span>
                  </button>

                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => onOpenWordAi?.('rewrite', 'clean_spaces')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-emerald-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="تنظيف المسافات الزائدة بين الكلمات مع الحفاظ على الفقرات"
                  >
                    <span>🧹 تنظيف المسافات</span>
                  </button>

                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => onOpenWordAi?.('rewrite', 'proofread')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-emerald-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="تدقيق لغوي وإملائي ونحوي فوري للنص"
                  >
                    <span>🔍 تدقيق لغوي</span>
                  </button>

                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => onOpenWordAi?.('rewrite', 'restructure')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-indigo-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="إعادة هيكلة المستند وتقسيمه إلى محاور مرقمة"
                  >
                    <span>🗂️ إعادة هيكلة</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('rewrite', 'tashkeel')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-amber-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="تشكيل كامل ودقيق للحروف والحركات"
                  >
                    <span>🔤 تشكيل الحركات</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('rewrite', 'summarize')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-indigo-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="تلخيص تنفيذي للنص أو المستند"
                  >
                    <span>📋 تلخيص ذكي</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('rewrite', 'expand')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-emerald-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="توسيع الفقرة وتفصيل الأسباب والحجج"
                  >
                    <span>➕ توسيع وإسهاب</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('rewrite', 'continue')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-sky-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="إكمال النص ومتابعة الكتابة تلقائياً"
                  >
                    <span>⚡ إكمال الفقرة</span>
                  </button>
                </div>
              </div>

              {/* السطر الثاني: توليد المستندات، الاستخراج والمحادثة، والمنصات الخارجية */}
              <div
                dir="rtl"
                className="ribbon-scroll-row flex flex-row flex-nowrap items-center whitespace-nowrap overflow-x-auto gap-1.5 px-1.5 mt-1 w-full"
              >
                {/* مجموعة توليد المستندات */}
                <div className="flex flex-row flex-nowrap items-center whitespace-nowrap bg-sky-50/80 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  <span className="text-[10.5px] font-bold text-slate-600 px-1.5 border-l border-sky-200/80 shrink-0 whitespace-nowrap">
                    توليد مستند:
                  </span>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('draft', 'legal_petition')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-blue-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="توليد عريضة دعوى قضائية كاملة"
                  >
                    <span>⚖️ عريضة دعوى</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('draft', 'legal_memo')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-indigo-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="توليد مذكرة مرافعة ورد ختامي"
                  >
                    <span>🛡️ مذكرة مرافعة</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('draft', 'official_letter')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-slate-800 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="توليد خطاب رسمي أو معروض إداري"
                  >
                    <span>🏛️ خطاب رسمي</span>
                  </button>

                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => onOpenWordAi?.('draft', 'contract')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-purple-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="توليد عقد واتفاقية نظامية"
                  >
                    <span>📜 عقد واتفاقية</span>
                  </button>

                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => onOpenWordAi?.('draft', 'custom')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-fuchsia-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="توليد نصوص ومستندات ذكية حسب الطلب"
                  >
                    <span>✨ توليد نص</span>
                  </button>
                </div>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                {/* مجموعة الاستخراج والمحادثة */}
                <div className="flex flex-row flex-nowrap items-center whitespace-nowrap bg-sky-50/80 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('extract')}
                    className="flex items-center gap-1 px-2.5 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-emerald-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="استخراج الأطراف والخصوم والمطالبات المالية تلقائياً من المستند"
                  >
                    <span>💰 استخراج الأطراف والمطالبات</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onOpenWordAi?.('chat')}
                    className="flex items-center gap-1 px-2.5 h-full bg-[#eef3f9] hover:bg-sky-100/80 rounded-md text-[11px] font-semibold text-purple-900 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="محادثة تفاعلية وتحليل المستند بالذكاء الاصطناعي"
                  >
                    <span>💬 محادثة وتحليل المستند</span>
                  </button>
                </div>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                {/* مجموعة الارتباط الموحّد بالمنصات الخارجية (Gemini, ChatGPT, Canva) */}
                <div className="flex flex-row flex-nowrap items-center whitespace-nowrap bg-sky-50/80 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  <span className="text-[10.5px] font-bold text-slate-600 px-1.5 border-l border-sky-200/80 shrink-0 whitespace-nowrap">
                    المنصات:
                  </span>

                  {EXTERNAL_AI_PLATFORMS.map((platformCfg) => {
                    const isPlatOpen = Boolean(
                      openPlatformStudios
                        ? openPlatformStudios[platformCfg.id]
                        : isPlatformMiniWindowOpen && platformMiniWindowId === platformCfg.id
                    );
                    return (
                      <div key={platformCfg.id} className="flex items-center gap-0.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => handleOpenExternalAiPlatform(platformCfg.id)}
                          className={`flex items-center gap-1 px-2.5 h-full rounded-md text-[11px] border transition cursor-pointer shrink-0 whitespace-nowrap ${
                            isPlatOpen
                              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                              : `${platformCfg.ribbonBtnClass} border-slate-300/60 font-semibold`
                          }`}
                          title={`فتح استديو ${platformCfg.name} المستقل (${platformCfg.roleLabel})`}
                        >
                          <span>{platformCfg.badgeDot}</span>
                          <span>{platformCfg.name}</span>
                        </button>

                        {/* زر إغلاق مستقل يغلق نافذة هذا الاستديو فقط دون التأثير على بقية الاستديوهات */}
                        {isPlatOpen && (
                          <button
                            type="button"
                            onClick={() => {
                              onClosePlatformMiniWindow?.(platformCfg.id);
                            }}
                            className="h-full px-1.5 rounded-md bg-rose-600 hover:bg-rose-700 text-white text-[10px] font-bold flex items-center gap-0.5 cursor-pointer shrink-0 whitespace-nowrap transition shadow-2xs border border-rose-400"
                            title={
                              platformCfg.id === 'gemini'
                                ? 'إغلاق نافذة استديو Gemini فقط ❌'
                                : platformCfg.id === 'chatgpt'
                                ? 'إغلاق نافذة استديو ChatGPT فقط ❌'
                                : 'إغلاق نافذة استديو Canva فقط ❌'
                            }
                          >
                            <X className="w-2.5 h-2.5 stroke-[2.5]" />
                            <span>
                              {platformCfg.id === 'gemini'
                                ? 'إغلاق Gemini ❌'
                                : platformCfg.id === 'chatgpt'
                                ? 'إغلاق ChatGPT ❌'
                                : 'إغلاق Canva ❌'}
                            </span>
                          </button>
                        )}
                      </div>
                    );
                  })}

                  <button
                    type="button"
                    onClick={() => {
                      if (onQuickImportAiEnhancement) {
                        onQuickImportAiEnhancement();
                      } else {
                        onOpenWordAi?.('external', 'import_paste');
                      }
                    }}
                    className="flex items-center gap-1 px-2.5 h-full bg-gradient-to-b from-amber-50 to-orange-50 hover:from-amber-100 hover:to-orange-100 border border-amber-300/80 rounded-md text-[11px] font-bold text-amber-950 transition cursor-pointer shrink-0 whitespace-nowrap"
                    title="استيراد ولصق التحسين مباشرة عند المؤشر أو استبدال الفقرة المحددة"
                  >
                    <span>📥 استيراد/لصق التحسين</span>
                  </button>
                </div>
              </div>
            </div>
          )}

          {/* ================= INSERT TAB (إدراج) - سطرين عبر Office2026InsertRibbon ================= */}
          {activeTab === 'insert' && (
            <div className="w-full relative overflow-visible">
              <Office2026InsertRibbon 
                onOpenTableModal={() => onInsertTable(3, 3)} 
                onOpenImagePicker={onInsertImage} 
                onInsertNewPage={() => onAddNewPage?.('end')}
                onInsertPageBreak={onInsertPageBreak}
                onInsertContent={(html) => onExecCommand('insertHTML', html)}
                onInsertShapeHtml={onInsertShapeHtml}
                onBeforeOpenShapes={onBeforeOpenShapes}
                onOpenWordExcelSync={onOpenWordExcelSync}
                onQuickInsertSyncSummary={onQuickInsertSyncSummary}
                onInsertTOC={() => onInsertToc?.()}
                onOpenHyperlinkModal={onInsertLink}
                documentContext={insertDocumentContext}
                onApplyDesignAsset={(patch: AiDesignAssetPatch) => {
                  const updates: Partial<WordDocumentState> = {};

                  if (patch.pageBgColor) {
                    const color = patch.pageBgColor;
                    const clean = color.replace('#', '');
                    let isDark = color.toLowerCase() === '#0f172a' || color.toLowerCase() === '#1e293b';
                    if (!isDark && (clean.length === 6 || clean.length === 3)) {
                      const full = clean.length === 3 ? clean.split('').map((c) => c + c).join('') : clean;
                      const r = parseInt(full.slice(0, 2), 16);
                      const g = parseInt(full.slice(2, 4), 16);
                      const b = parseInt(full.slice(4, 6), 16);
                      isDark = (0.299 * r + 0.587 * g + 0.114 * b) / 255 < 0.42;
                    }
                    const prevText = (docState.textColor || '').toLowerCase();
                    const nextTextColor = isDark
                      ? '#f8fafc'
                      : (prevText === '#f8fafc' || prevText === '#ffffff' ? '#0f172a' : docState.textColor);
                    updates.pageBgColor = color;
                    if (nextTextColor) updates.textColor = nextTextColor;
                  }

                  if (patch.themeColor) {
                    updates.themeColor = patch.themeColor;
                  }

                  if (patch.watermarkText !== undefined) {
                    updates.watermarkText = patch.watermarkText;
                  }

                  if (patch.borderStyle) {
                    const trimmed = patch.borderStyle.trim();
                    if (!trimmed || trimmed === 'none') {
                      updates.showBorders = false;
                      updates.borderStyle = 'none';
                      updates.pageBorderStyle = 'none';
                    } else {
                      updates.showBorders = true;
                      updates.borderStyle = trimmed as any;
                      updates.pageBorderStyle = trimmed as any;
                      if (patch.themeColor) {
                        updates.borderColor = patch.themeColor;
                        updates.pageBorderColor = patch.themeColor;
                      }
                    }
                  }

                  if (patch.fontFamily) {
                    updates.fontFamily = patch.fontFamily;
                    const editors = getAllDocEditors();
                    if (editors.length > 0) {
                      editors.forEach((ed) => {
                        ed.style.fontFamily = patch.fontFamily!;
                        ed.querySelectorAll('.court-memo-document').forEach((el) => {
                          (el as HTMLElement).style.fontFamily = patch.fontFamily!;
                        });
                      });
                      updates.contentHtml = getFullDocHtml();
                    }
                  }

                  if (Object.keys(updates).length > 0) {
                    onUpdateDoc(updates);
                  }
                }}
              />
            </div>
          )}

          {/* ================= TABLE TOOLS TAB (أدوات الجدول) - مدمج بالكامل في الشريط السفلي بدون أي شريط عائم ================= */}
          {activeTab === 'table' && (
            <div className="ribbon-tab-content-group w-full flex flex-col gap-1">
              {/* السطر الأول: البنية والصفوف والأعمدة والدمج والتقسيم والحذف */}
              <div className="ribbon-scroll-row bg-gradient-to-b from-amber-200/80 via-amber-100/85 to-yellow-100/80 border border-amber-300/80 rounded-lg px-1.5 py-0.5">
                <div className="flex items-center bg-white/85 border border-amber-300/85 rounded-lg h-[26px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => onTableAction?.('insertRowAbove')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-amber-100 text-slate-800 rounded-md font-bold text-[11px] transition cursor-pointer"
                    title="إدراج صف للأعلى"
                  >
                    <Rows2 className="w-3.5 h-3.5 text-sky-700" />
                    <span>صف ↑</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('insertRowBelow')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-amber-100 text-slate-800 rounded-md font-bold text-[11px] transition cursor-pointer"
                    title="إدراج صف للأسفل"
                  >
                    <Rows2 className="w-3.5 h-3.5 text-sky-700 rotate-180" />
                    <span>صف ↓</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('insertColRight')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-amber-100 text-slate-800 rounded-md font-bold text-[11px] transition cursor-pointer"
                    title="إدراج عمود لليمين"
                  >
                    <Columns className="w-3.5 h-3.5 text-emerald-700" />
                    <span>عمود →</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('insertColLeft')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-amber-100 text-slate-800 rounded-md font-bold text-[11px] transition cursor-pointer"
                    title="إدراج عمود لليسار"
                  >
                    <Columns className="w-3.5 h-3.5 text-emerald-700" />
                    <span>عمود ←</span>
                  </button>
                </div>

                <div className="w-px h-4 bg-amber-400/70 mx-0.5 shrink-0" />

                <div className="flex items-center bg-white/85 border border-amber-300/85 rounded-lg h-[26px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => onTableAction?.('toggleCellSelectMode')}
                    className={`flex items-center gap-1 px-2 h-full rounded-md font-bold text-[11px] transition cursor-pointer ${
                      tableState.cellSelectionMode
                        ? 'bg-emerald-600 text-white shadow-2xs'
                        : 'bg-[#eef3f9] hover:bg-amber-100 text-slate-800'
                    }`}
                    title="تفعيل أو إيقاف وضع تحديد الخلايا المتعددة باللمس للدمج والتنسيق الجماعي"
                  >
                    <MousePointerClick className="w-3.5 h-3.5" />
                    <span>
                      تحديد خلايا{tableState.selectedCellCount > 1 ? ` (${tableState.selectedCellCount})` : ''}
                    </span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onTableAction?.('mergeCells')}
                    className={`flex items-center gap-1 px-2 h-full rounded-md font-bold text-[11px] transition cursor-pointer ${
                      tableState.selectedCellCount > 1
                        ? 'bg-amber-500 hover:bg-amber-600 text-white shadow-2xs'
                        : 'bg-[#eef3f9] hover:bg-amber-100 text-slate-800'
                    }`}
                    title="دمج الخلايا المحددة أو الخلية الحالية مع المجاورة"
                  >
                    <Merge className="w-3.5 h-3.5" />
                    <span>دمج الخلايا</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => setTableSubPanel((p) => (p === 'split' ? 'none' : 'split'))}
                    className={`flex items-center gap-1 px-2 h-full rounded-md font-bold text-[11px] transition cursor-pointer ${
                      tableSubPanel === 'split'
                        ? 'bg-amber-500 text-white shadow-2xs'
                        : 'bg-[#eef3f9] hover:bg-amber-100 text-slate-800'
                    }`}
                    title="تقسيم الخلية الحالية إلى عدة صفوف أو أعمدة"
                  >
                    <Split className="w-3.5 h-3.5" />
                    <span>تقسيم خلية</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onTableAction?.('splitTable')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-amber-100 text-slate-800 rounded-md font-bold text-[11px] transition cursor-pointer"
                    title="تقسيم الجدول إلى جدولين عند الصف الحالي"
                  >
                    <ArrowUpDown className="w-3.5 h-3.5 text-indigo-700" />
                    <span>تقسيم الجدول</span>
                  </button>
                </div>

                <div className="w-px h-4 bg-amber-400/70 mx-0.5 shrink-0" />

                <div className="flex items-center bg-white/85 border border-rose-200 rounded-lg h-[26px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => onTableAction?.('deleteRow')}
                    className="flex items-center gap-1 px-2 h-full bg-rose-50 hover:bg-rose-100 text-rose-700 rounded-md font-bold text-[11px] transition cursor-pointer"
                    title="حذف الصف الحالي"
                  >
                    <Trash2 className="w-3 h-3" />
                    <span>حذف صف</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('deleteCol')}
                    className="flex items-center gap-1 px-2 h-full bg-rose-50 hover:bg-rose-100 text-rose-700 rounded-md font-bold text-[11px] transition cursor-pointer"
                    title="حذف العمود الحالي"
                  >
                    <Trash2 className="w-3 h-3" />
                    <span>حذف عمود</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('deleteTable')}
                    className="flex items-center gap-1 px-2.5 h-full bg-rose-600 hover:bg-rose-700 text-white rounded-md font-extrabold text-[11px] shadow-2xs transition cursor-pointer"
                    title="حذف الجدول بالكامل من المستند"
                  >
                    <X className="w-3 h-3" />
                    <span>حذف الجدول</span>
                  </button>
                </div>
              </div>

              {/* السطر الثاني: محاذاة الخلايا التسع، اتجاه النص، الأبعاد، الاحتواء والتوزيع */}
              <div className="ribbon-scroll-row">
                {/* شبكة المحاذاة الـ 9 للخلايا */}
                <div className="flex items-center bg-white/90 border border-slate-300/80 rounded-lg h-[28px] px-1 gap-0.5 shrink-0 shadow-2xs">
                  <span className="text-[10px] font-bold text-slate-600 px-1">محاذاة:</span>
                  {(
                    [
                      { v: 'top' as TableVAlign, h: 'right' as TableHAlign, label: 'أعلى يمين', dot: 'top-0.5 right-0.5' },
                      { v: 'top' as TableVAlign, h: 'center' as TableHAlign, label: 'أعلى وسط', dot: 'top-0.5 left-1/2 -translate-x-1/2' },
                      { v: 'top' as TableVAlign, h: 'left' as TableHAlign, label: 'أعلى يسار', dot: 'top-0.5 left-0.5' },
                      { v: 'middle' as TableVAlign, h: 'right' as TableHAlign, label: 'وسط يمين', dot: 'top-1/2 -translate-y-1/2 right-0.5' },
                      { v: 'middle' as TableVAlign, h: 'center' as TableHAlign, label: 'توسيط تام', dot: 'top-1/2 -translate-y-1/2 left-1/2 -translate-x-1/2' },
                      { v: 'middle' as TableVAlign, h: 'left' as TableHAlign, label: 'وسط يسار', dot: 'top-1/2 -translate-y-1/2 left-0.5' },
                      { v: 'bottom' as TableVAlign, h: 'right' as TableHAlign, label: 'أسفل يمين', dot: 'bottom-0.5 right-0.5' },
                      { v: 'bottom' as TableVAlign, h: 'center' as TableHAlign, label: 'أسفل وسط', dot: 'bottom-0.5 left-1/2 -translate-x-1/2' },
                      { v: 'bottom' as TableVAlign, h: 'left' as TableHAlign, label: 'أسفل يسار', dot: 'bottom-0.5 left-0.5' },
                    ]
                  ).map((pos) => {
                    const isCurrent = tableState.vAlign === pos.v && tableState.hAlign === pos.h;
                    return (
                      <button
                        key={`${pos.v}-${pos.h}`}
                        type="button"
                        onClick={() =>
                          onTableAction?.(
                            'setCellAlignment',
                            JSON.stringify({ hAlign: pos.h, vAlign: pos.v })
                          )
                        }
                        className={`relative w-[20px] h-[20px] rounded border transition cursor-pointer shrink-0 ${
                          isCurrent
                            ? 'bg-amber-500 border-amber-600 shadow-2xs'
                            : 'bg-slate-50 hover:bg-amber-50 border-slate-300/80'
                        }`}
                        title={pos.label}
                      >
                        <span
                          className={`absolute w-1.5 h-1.5 rounded-full ${pos.dot} ${
                            isCurrent ? 'bg-white' : 'bg-slate-700'
                          }`}
                        />
                      </button>
                    );
                  })}
                </div>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                {/* اتجاه النص واتجاه الجدول RTL/LTR */}
                <div className="flex items-center bg-sky-50/85 border border-sky-200/85 rounded-lg h-[28px] p-0.5 gap-0.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => onTableAction?.('toggleTextDirection')}
                    className={`flex items-center gap-1 px-2 h-full rounded-md font-bold text-[11px] transition cursor-pointer ${
                      tableState.textDirection === 'vertical'
                        ? 'bg-amber-500 text-white'
                        : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800'
                    }`}
                    title="تبديل اتجاه النص داخل الخلية (أفقي / عمودي)"
                  >
                    <Type className="w-3.5 h-3.5" />
                    <span>{tableState.textDirection === 'vertical' ? 'نص عمودي' : 'اتجاه النص'}</span>
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      onTableAction?.(
                        'setTableDirection',
                        tableState.tableDirection === 'rtl' ? 'ltr' : 'rtl'
                      )
                    }
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 rounded-md font-bold text-[11px] transition cursor-pointer"
                    title="اتجاه أعمدة الجدول (يمين-يسار / يسار-يمين)"
                  >
                    <ArrowLeftRight className="w-3 h-3 text-sky-700" />
                    <span>{tableState.tableDirection === 'rtl' ? 'RTL' : 'LTR'}</span>
                  </button>
                </div>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                {/* أبعاد الخلايا والتوزيع والاحتواء التلقائي */}
                <div className="flex items-center bg-sky-50/85 border border-sky-200/85 rounded-lg h-[28px] p-0.5 gap-0.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => onTableAction?.('cellWidthPlus')}
                    className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100 text-blue-900 rounded-md font-bold text-[11px] cursor-pointer"
                    title="زيادة عرض العمود"
                  >
                    عرض +
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('cellWidthMinus')}
                    className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100 text-blue-900 rounded-md font-bold text-[11px] cursor-pointer"
                    title="إنقاص عرض العمود"
                  >
                    عرض -
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('cellHeightPlus')}
                    className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100 text-indigo-900 rounded-md font-bold text-[11px] cursor-pointer"
                    title="زيادة ارتفاع الصف"
                  >
                    ارتفاع +
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('cellHeightMinus')}
                    className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100 text-indigo-900 rounded-md font-bold text-[11px] cursor-pointer"
                    title="إنقاص ارتفاع الصف"
                  >
                    ارتفاع -
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('distributeRows')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100 text-slate-800 rounded-md font-semibold text-[11px] cursor-pointer"
                    title="توزيع ارتفاع الصفوف بالتساوي"
                  >
                    <span>توزيع الصفوف</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('distributeCols')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100 text-slate-800 rounded-md font-semibold text-[11px] cursor-pointer"
                    title="توزيع عرض الأعمدة بالتساوي"
                  >
                    <span>توزيع الأعمدة</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('autoFitContents')}
                    className={`flex items-center gap-1 px-2 h-full rounded-md font-bold text-[11px] cursor-pointer ${
                      tableState.autoFitMode === 'contents'
                        ? 'bg-amber-500 text-white'
                        : 'bg-[#eef3f9] hover:bg-sky-100 text-slate-800'
                    }`}
                    title="احتواء تلقائي حسب حجم المحتوى"
                  >
                    <Minimize2 className="w-3 h-3" />
                    <span>احتواء المحتوى</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('autoFitWindow')}
                    className={`flex items-center gap-1 px-2 h-full rounded-md font-bold text-[11px] cursor-pointer ${
                      tableState.autoFitMode === 'window'
                        ? 'bg-amber-500 text-white'
                        : 'bg-[#eef3f9] hover:bg-sky-100 text-slate-800'
                    }`}
                    title="تمديد الجدول لملء عرض الصفحة بالكامل"
                  >
                    <Maximize2 className="w-3 h-3" />
                    <span>ملء الصفحة</span>
                  </button>
                </div>
              </div>

              {/* السطر الثالث: التصميم والأنماط والتظليل والحدود السريعة */}
              <div className="ribbon-scroll-row">
                <button
                  type="button"
                  onClick={() => setTableSubPanel((p) => (p === 'styles' ? 'none' : 'styles'))}
                  className={`flex items-center gap-1 px-2.5 h-[26px] rounded-lg border text-[11px] font-bold cursor-pointer shrink-0 transition ${
                    tableSubPanel === 'styles'
                      ? 'bg-amber-500 text-white border-amber-600 shadow-2xs'
                      : 'bg-white/95 hover:bg-amber-50 text-slate-800 border-slate-300/80'
                  }`}
                >
                  <Palette className="w-3.5 h-3.5" />
                  <span>أنماط الجدول</span>
                </button>

                <button
                  type="button"
                  onClick={() => setTableSubPanel((p) => (p === 'shading' ? 'none' : 'shading'))}
                  className={`flex items-center gap-1 px-2.5 h-[26px] rounded-lg border text-[11px] font-bold cursor-pointer shrink-0 transition ${
                    tableSubPanel === 'shading'
                      ? 'bg-amber-500 text-white border-amber-600 shadow-2xs'
                      : 'bg-white/95 hover:bg-amber-50 text-slate-800 border-slate-300/80'
                  }`}
                >
                  <PaintBucket className="w-3.5 h-3.5" />
                  <span>تظليل وتعبئة</span>
                </button>

                <button
                  type="button"
                  onClick={() => setTableSubPanel((p) => (p === 'borders' ? 'none' : 'borders'))}
                  className={`flex items-center gap-1 px-2.5 h-[26px] rounded-lg border text-[11px] font-bold cursor-pointer shrink-0 transition ${
                    tableSubPanel === 'borders'
                      ? 'bg-amber-500 text-white border-amber-600 shadow-2xs'
                      : 'bg-white/95 hover:bg-amber-50 text-slate-800 border-slate-300/80'
                  }`}
                >
                  <Grid3X3 className="w-3.5 h-3.5" />
                  <span>الحدود والتخطيط</span>
                </button>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                <div className="flex items-center bg-sky-50/85 border border-sky-200/85 rounded-lg h-[26px] p-0.5 gap-0.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => onTableAction?.('setTableBorder', 'all')}
                    className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100 text-slate-800 rounded-md font-semibold text-[11px] cursor-pointer"
                    title="تطبيق كافة الحدود للجدول"
                  >
                    كافة الحدود
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('setTableBorder', 'outline')}
                    className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100 text-slate-800 rounded-md font-semibold text-[11px] cursor-pointer"
                    title="إطار خارجي فقط"
                  >
                    إطار خارجي
                  </button>
                  <button
                    type="button"
                    onClick={() => onTableAction?.('setTableBorder', 'none')}
                    className="px-2 h-full bg-[#eef3f9] hover:bg-rose-50 text-slate-700 hover:text-rose-700 rounded-md font-semibold text-[11px] cursor-pointer"
                    title="إزالة كافة حدود الجدول"
                  >
                    بلا حدود
                  </button>
                </div>

                {tableState.isSelected && (
                  <div className="flex items-center gap-1.5 px-2 h-[26px] bg-white/85 border border-slate-300/80 rounded-lg text-[10.5px] font-mono font-bold text-slate-700 shrink-0 mr-auto">
                    <span>{tableState.rowCount}×{tableState.colCount}</span>
                    {tableState.widthPx > 0 && (
                      <span className="text-amber-800">{tableState.widthPx}×{tableState.heightPx}px</span>
                    )}
                  </div>
                )}
              </div>

              {/* لوحة الخيارات الفرعية المدمجة أسفل التبويب (لا نوافذ عائمة مطلقاً) */}
              {tableSubPanel !== 'none' && (
                <div className="ribbon-scroll-row bg-amber-50/95 border border-amber-300 rounded-lg px-2 py-1 mt-0.5">
                  {tableSubPanel === 'split' && (
                    <div className="flex items-center gap-2 shrink-0">
                      <span className="font-bold text-amber-950">تقسيم الخلية:</span>
                      <div className="flex items-center gap-1 bg-white border border-amber-300 rounded-md px-1.5 h-[24px]">
                        <span className="text-[10.5px] font-bold text-slate-700">أعمدة:</span>
                        <button
                          type="button"
                          onClick={() => setTableSplitCols((c) => Math.max(1, c - 1))}
                          className="w-5 h-5 rounded bg-slate-100 hover:bg-amber-100 font-bold cursor-pointer"
                        >
                          -
                        </button>
                        <span className="font-mono font-bold w-4 text-center">{tableSplitCols}</span>
                        <button
                          type="button"
                          onClick={() => setTableSplitCols((c) => Math.min(6, c + 1))}
                          className="w-5 h-5 rounded bg-slate-100 hover:bg-amber-100 font-bold cursor-pointer"
                        >
                          +
                        </button>
                      </div>
                      <div className="flex items-center gap-1 bg-white border border-amber-300 rounded-md px-1.5 h-[24px]">
                        <span className="text-[10.5px] font-bold text-slate-700">صفوف:</span>
                        <button
                          type="button"
                          onClick={() => setTableSplitRows((r) => Math.max(1, r - 1))}
                          className="w-5 h-5 rounded bg-slate-100 hover:bg-amber-100 font-bold cursor-pointer"
                        >
                          -
                        </button>
                        <span className="font-mono font-bold w-4 text-center">{tableSplitRows}</span>
                        <button
                          type="button"
                          onClick={() => setTableSplitRows((r) => Math.min(6, r + 1))}
                          className="w-5 h-5 rounded bg-slate-100 hover:bg-amber-100 font-bold cursor-pointer"
                        >
                          +
                        </button>
                      </div>
                      <button
                        type="button"
                        onClick={() => {
                          onTableAction?.('splitCells', JSON.stringify({ rows: 1, cols: 2 }));
                          setTableSubPanel('none');
                        }}
                        className="px-2 h-[24px] rounded bg-white hover:bg-amber-100 border border-amber-300 font-bold cursor-pointer"
                      >
                        عمودين (1×2)
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          onTableAction?.('splitCells', JSON.stringify({ rows: 2, cols: 1 }));
                          setTableSubPanel('none');
                        }}
                        className="px-2 h-[24px] rounded bg-white hover:bg-amber-100 border border-amber-300 font-bold cursor-pointer"
                      >
                        صفين (2×1)
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          onTableAction?.('splitCells', JSON.stringify({ rows: tableSplitRows, cols: tableSplitCols }));
                          setTableSubPanel('none');
                        }}
                        className="flex items-center gap-1 px-2.5 h-[24px] rounded bg-emerald-600 hover:bg-emerald-700 text-white font-bold cursor-pointer"
                      >
                        <Check className="w-3 h-3" />
                        <span>تطبيق التقسيم</span>
                      </button>
                    </div>
                  )}

                  {tableSubPanel === 'styles' && (
                    <div className="flex items-center gap-1.5 shrink-0">
                      <span className="font-bold text-amber-950">نمط جاهز:</span>
                      {WORD_TABLE_STYLE_PRESETS.map((preset) => (
                        <button
                          key={preset.id}
                          type="button"
                          onClick={() => onTableAction?.('applyTableStyle', preset.id)}
                          className="flex items-center gap-1.5 px-2.5 h-[24px] rounded-md bg-white hover:bg-amber-100 border border-slate-300 font-bold text-[10.5px] text-slate-800 cursor-pointer shrink-0"
                        >
                          <span
                            className="w-3.5 h-3.5 rounded-xs border"
                            style={{ backgroundColor: preset.headerBg, borderColor: preset.borderColor }}
                          />
                          <span>{preset.label}</span>
                        </button>
                      ))}
                    </div>
                  )}

                  {tableSubPanel === 'shading' && (
                    <div className="flex items-center gap-1.5 shrink-0">
                      <span className="font-bold text-amber-950">تظليل:</span>
                      {(
                        [
                          { id: 'cell', label: 'الخلية' },
                          { id: 'header', label: 'صف الرأس' },
                          { id: 'row', label: 'الصف' },
                          { id: 'evenRows', label: 'الصفوف الزوجية' },
                          { id: 'table', label: 'كامل الجدول' },
                        ] as const
                      ).map((tgt) => (
                        <button
                          key={tgt.id}
                          type="button"
                          onClick={() => setTableShadingTarget(tgt.id)}
                          className={`px-2 h-[24px] rounded-md border text-[10.5px] font-bold cursor-pointer ${
                            tableShadingTarget === tgt.id
                              ? 'bg-amber-500 text-white border-amber-600'
                              : 'bg-white hover:bg-amber-100 text-slate-800 border-slate-300'
                          }`}
                        >
                          {tgt.label}
                        </button>
                      ))}
                      <div className="w-px h-4 bg-amber-300 mx-0.5" />
                      <button
                        type="button"
                        onClick={() =>
                          onTableAction?.(
                            'setShading',
                            JSON.stringify({ target: tableShadingTarget, color: 'transparent' })
                          )
                        }
                        className="px-2 h-[24px] rounded bg-white hover:bg-rose-50 border border-slate-300 text-[10.5px] font-bold cursor-pointer"
                      >
                        بلا لون
                      </button>
                      {[
                        '#ffffff',
                        '#f8fafc',
                        '#f1f5f9',
                        '#eff6ff',
                        '#dbeafe',
                        '#ecfdf5',
                        '#dcfce7',
                        '#fffbeb',
                        '#fef3c7',
                        '#fee2e2',
                        '#f3e8ff',
                        '#1e3a8a',
                        '#334155',
                        '#065f46',
                        '#b45309',
                        '#0f172a',
                      ].map((c) => (
                        <button
                          key={c}
                          type="button"
                          onClick={() =>
                            onTableAction?.(
                              'setShading',
                              JSON.stringify({ target: tableShadingTarget, color: c })
                            )
                          }
                          className="w-5 h-5 rounded border border-slate-400 hover:scale-110 transition cursor-pointer shrink-0"
                          style={{ backgroundColor: c }}
                          title={`لون تظليل ${c}`}
                        />
                      ))}
                      <input
                        type="color"
                        value={tableState.cellBgColor.startsWith('#') ? tableState.cellBgColor : '#ffffff'}
                        onChange={(e) =>
                          onTableAction?.(
                            'setShading',
                            JSON.stringify({ target: tableShadingTarget, color: e.target.value })
                          )
                        }
                        className="w-6 h-6 p-0 border border-slate-400 rounded cursor-pointer shrink-0"
                        title="اختيار لون تظليل مخصص"
                      />
                    </div>
                  )}

                  {tableSubPanel === 'borders' && (
                    <div className="flex items-center gap-1.5 shrink-0">
                      <span className="font-bold text-amber-950">النطاق:</span>
                      <button
                        type="button"
                        onClick={() => setTableBorderTarget('table')}
                        className={`px-2 h-[24px] rounded border text-[10.5px] font-bold cursor-pointer ${
                          tableBorderTarget === 'table'
                            ? 'bg-amber-500 text-white border-amber-600'
                            : 'bg-white text-slate-800 border-slate-300'
                        }`}
                      >
                        الجدول
                      </button>
                      <button
                        type="button"
                        onClick={() => setTableBorderTarget('cell')}
                        className={`px-2 h-[24px] rounded border text-[10.5px] font-bold cursor-pointer ${
                          tableBorderTarget === 'cell'
                            ? 'bg-amber-500 text-white border-amber-600'
                            : 'bg-white text-slate-800 border-slate-300'
                        }`}
                      >
                        الخلية
                      </button>

                      <select
                        value={tableBorderStyle}
                        onChange={(e) => setTableBorderStyle(e.target.value as any)}
                        className="h-[24px] px-1.5 rounded border border-slate-300 bg-white text-[10.5px] font-bold text-slate-800"
                        title="نمط الخط"
                      >
                        <option value="solid">متصل</option>
                        <option value="dashed">متقطع</option>
                        <option value="dotted">منقط</option>
                        <option value="double">مزدوج</option>
                        <option value="groove">بارز</option>
                      </select>

                      <select
                        value={tableBorderWidth}
                        onChange={(e) => setTableBorderWidth(e.target.value)}
                        className="h-[24px] px-1.5 rounded border border-slate-300 bg-white text-[10.5px] font-mono font-bold text-slate-800"
                        title="سمك الحدود"
                      >
                        <option value="1px">1px</option>
                        <option value="1.5px">1.5px</option>
                        <option value="2px">2px</option>
                        <option value="3px">3px</option>
                        <option value="4px">4px</option>
                      </select>

                      {['#0f172a', '#334155', '#1e3a8a', '#047857', '#b45309', '#dc2626', '#94a3b8'].map((bc) => (
                        <button
                          key={bc}
                          type="button"
                          onClick={() => setTableBorderColor(bc)}
                          className={`w-5 h-5 rounded border-2 hover:scale-110 transition cursor-pointer shrink-0 ${
                            tableBorderColor === bc ? 'border-amber-500 ring-1 ring-amber-400' : 'border-slate-300'
                          }`}
                          style={{ backgroundColor: bc }}
                          title={`لون الحد ${bc}`}
                        />
                      ))}
                      <input
                        type="color"
                        value={tableBorderColor}
                        onChange={(e) => setTableBorderColor(e.target.value)}
                        className="w-6 h-6 p-0 border border-slate-400 rounded cursor-pointer shrink-0"
                        title="لون حد مخصص"
                      />

                      <div className="w-px h-4 bg-amber-300 mx-0.5" />

                      {(
                        [
                          { key: 'all', label: 'الكل' },
                          { key: 'outside', label: 'خارجي' },
                          { key: 'inside', label: 'داخلي' },
                          { key: 'top', label: 'علوي' },
                          { key: 'bottom', label: 'سفلي' },
                          { key: 'right', label: 'يمين' },
                          { key: 'left', label: 'يسار' },
                          { key: 'none', label: 'بلا' },
                        ] as const
                      ).map((side) => (
                        <button
                          key={side.key}
                          type="button"
                          onClick={() => handleApplyCustomTableBorder(side.key)}
                          className="px-2 h-[24px] rounded bg-white hover:bg-amber-100 border border-slate-300 text-[10.5px] font-bold text-slate-800 cursor-pointer shrink-0"
                        >
                          {side.label}
                        </button>
                      ))}
                    </div>
                  )}
                </div>
              )}
            </div>
          )}

          {/* ================= PICTURE TOOLS TAB (تنسيق الصورة) - مدمج بالكامل تحت شريط التبويبات وفق ترتيب الأسطر الأربعة ================= */}
          {activeTab === 'picture' && (
            <div className="ribbon-tab-content-group w-full flex flex-col gap-1">
              {/* السطر الثاني: شريط أدوات القص والتشكيل الهندسي وقناع الصور */}
              <div className="ribbon-scroll-row bg-gradient-to-b from-amber-200/80 via-amber-100/85 to-yellow-100/80 border border-amber-300/80 rounded-lg px-1.5 py-0.5">
                {imgState.toolMode !== 'none' && (
                  <div className="flex items-center gap-1 bg-emerald-50 border border-emerald-300 rounded-lg px-1.5 h-[26px] shrink-0">
                    <button
                      type="button"
                      onClick={() => onImageAction?.('applyTool')}
                      className="flex items-center gap-1 px-2 py-0.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded text-[10.5px] font-bold cursor-pointer"
                    >
                      <Check className="w-3 h-3" />
                      <span>تطبيق</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => onImageAction?.('cancelTool')}
                      className="flex items-center gap-0.5 px-1.5 py-0.5 bg-white hover:bg-rose-50 text-rose-700 border border-rose-200 rounded text-[10.5px] font-bold cursor-pointer"
                    >
                      <X className="w-3 h-3" />
                      <span>إلغاء</span>
                    </button>
                  </div>
                )}

                <button
                  type="button"
                  onClick={() => onImageAction?.('toolMode', imgState.toolMode === 'crop-rect' ? 'none' : 'crop-rect')}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[11px] font-bold cursor-pointer shrink-0 transition ${
                    imgState.toolMode === 'crop-rect'
                      ? 'bg-amber-500 text-white border-amber-600 shadow-2xs'
                      : 'bg-white/95 hover:bg-amber-50 text-slate-800 border-amber-300/90'
                  }`}
                >
                  <Crop className="w-3.5 h-3.5" />
                  <span>قص مستطيل</span>
                </button>

                <button
                  type="button"
                  onClick={() => onImageAction?.('toolMode', imgState.toolMode === 'crop-free' ? 'none' : 'crop-free')}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[11px] font-bold cursor-pointer shrink-0 transition ${
                    imgState.toolMode === 'crop-free'
                      ? 'bg-amber-500 text-white border-amber-600 shadow-2xs'
                      : 'bg-white/95 hover:bg-amber-50 text-slate-800 border-amber-300/90'
                  }`}
                >
                  <Scissors className="w-3.5 h-3.5" />
                  <span>قص حر</span>
                </button>

                <button
                  type="button"
                  onClick={() => onImageAction?.('toolMode', imgState.toolMode === 'cutout-lasso' ? 'none' : 'cutout-lasso')}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[11px] font-bold cursor-pointer shrink-0 transition ${
                    imgState.toolMode === 'cutout-lasso'
                      ? 'bg-amber-500 text-white border-amber-600 shadow-2xs'
                      : 'bg-white/95 hover:bg-amber-50 text-amber-950 border-amber-300/90'
                  }`}
                >
                  <Wand2 className="w-3.5 h-3.5 text-amber-700" />
                  <span>تحديد حر</span>
                </button>

                <button
                  type="button"
                  onClick={() => setPictureSubPanel((p) => (p === 'shapes' ? 'none' : 'shapes'))}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[11px] font-bold cursor-pointer shrink-0 transition ${
                    pictureSubPanel === 'shapes' || imgState.shape !== 'none'
                      ? 'bg-amber-500 text-white border-amber-600 shadow-2xs'
                      : 'bg-white/95 hover:bg-amber-50 text-slate-800 border-amber-300/90'
                  }`}
                >
                  <Shapes className="w-3.5 h-3.5" />
                  <span>قص بالشكل</span>
                </button>

                {/* أزرار سريعة للأشكال الهندسية */}
                <div className="flex items-center gap-1 bg-white/90 border border-amber-300/80 rounded-lg px-1 h-[26px] shrink-0">
                  {[
                    { id: 'circle' as ImageShapeType, icon: Circle, label: 'دائرة' },
                    { id: 'square' as ImageShapeType, icon: Square, label: 'مربع مستدير' },
                    { id: 'triangle' as ImageShapeType, icon: Triangle, label: 'مثلث' },
                    { id: 'hexagon' as ImageShapeType, icon: Hexagon, label: 'سداسي' },
                    { id: 'diamond' as ImageShapeType, icon: Diamond, label: 'معين' },
                    { id: 'star' as ImageShapeType, icon: Star, label: 'نجمة' },
                  ].map((sh) => {
                    const IconC = sh.icon;
                    return (
                      <button
                        key={sh.id}
                        type="button"
                        onClick={() => onImageAction?.('shape', imgState.shape === sh.id ? 'none' : sh.id)}
                        className={`w-[22px] h-[22px] flex items-center justify-center rounded transition cursor-pointer ${
                          imgState.shape === sh.id ? 'bg-blue-600 text-white' : 'text-slate-700 hover:bg-amber-100'
                        }`}
                        title={sh.label}
                      >
                        <IconC className="w-3.5 h-3.5" />
                      </button>
                    );
                  })}
                </div>

                <div className="w-px h-4 bg-amber-300/80 mx-0.5 shrink-0" />

                <button
                  type="button"
                  onClick={() => onImageAction?.('imageUndo')}
                  disabled={!imgState.canUndo}
                  className={`p-1 h-[26px] w-[26px] flex items-center justify-center rounded-lg border cursor-pointer shrink-0 ${
                    imgState.canUndo ? 'bg-white text-slate-800 border-amber-300 hover:bg-amber-50' : 'bg-slate-100 text-slate-300 border-slate-200 cursor-not-allowed'
                  }`}
                  title="تراجع عن تعديل الصورة"
                >
                  <Undo2 className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  onClick={() => onImageAction?.('imageRedo')}
                  disabled={!imgState.canRedo}
                  className={`p-1 h-[26px] w-[26px] flex items-center justify-center rounded-lg border cursor-pointer shrink-0 ${
                    imgState.canRedo ? 'bg-white text-slate-800 border-amber-300 hover:bg-amber-50' : 'bg-slate-100 text-slate-300 border-slate-200 cursor-not-allowed'
                  }`}
                  title="إعادة تعديل الصورة"
                >
                  <Redo2 className="w-3.5 h-3.5" />
                </button>
              </div>

              {/* السطر الثالث: شريط أدوات القطع الذكي والتحسينات البصرية */}
              <div className="ribbon-scroll-row bg-gradient-to-b from-amber-100/85 via-yellow-50/90 to-amber-100/75 border border-amber-300/70 rounded-lg px-1.5 py-0.5">
                <button
                  type="button"
                  onClick={() => onImageAction?.('removeBg')}
                  className="flex items-center gap-1 px-2 h-[26px] bg-gradient-to-b from-blue-600 to-indigo-600 hover:from-blue-700 hover:to-indigo-700 text-white rounded-lg text-[10.5px] font-bold shadow-2xs cursor-pointer shrink-0"
                  title="عزل تلقائي ذكي للعناصر وإزالة الخلفية"
                >
                  <Sparkles className="w-3.5 h-3.5 text-amber-300" />
                  <span>تحديد تلقائي / عزل</span>
                </button>

                <button
                  type="button"
                  onClick={() => onImageAction?.('toggleBgPreview')}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[10.5px] font-bold cursor-pointer shrink-0 transition ${
                    imgState.hideBackgroundPreview
                      ? 'bg-emerald-600 text-white border-emerald-700'
                      : 'bg-white hover:bg-amber-50 text-slate-800 border-amber-300/80'
                  }`}
                  title="انقر لإخفاء أو معاينة خلفية الشفافية"
                >
                  <Eye className="w-3.5 h-3.5" />
                  <span>{imgState.hideBackgroundPreview ? 'معاينة الشفافية ✓' : 'إخفاء الخلفية'}</span>
                </button>

                <button
                  type="button"
                  onClick={() => {
                    setPictureSubPanel((p) => (p === 'brush' ? 'none' : 'brush'));
                    if (imgState.toolMode !== 'cutout-eraser' && imgState.toolMode !== 'cutout-brush') {
                      onImageAction?.('toolMode', 'cutout-eraser');
                    }
                  }}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[10.5px] font-bold cursor-pointer shrink-0 transition ${
                    pictureSubPanel === 'brush' || imgState.toolMode === 'cutout-eraser' || imgState.toolMode === 'cutout-brush'
                      ? 'bg-rose-100 text-rose-900 border-rose-300'
                      : 'bg-white hover:bg-amber-50 text-slate-800 border-amber-300/80'
                  }`}
                >
                  <Brush className="w-3.5 h-3.5 text-rose-600" />
                  <span>فرشاة وممحاة</span>
                </button>

                <button
                  type="button"
                  onClick={() => setPictureSubPanel((p) => (p === 'brightness' ? 'none' : 'brightness'))}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[10.5px] font-bold cursor-pointer shrink-0 ${
                    pictureSubPanel === 'brightness' ? 'bg-amber-300 text-amber-950 border-amber-500' : 'bg-white hover:bg-amber-50 text-slate-800 border-amber-300/80'
                  }`}
                >
                  <Sun className="w-3.5 h-3.5 text-amber-600" />
                  <span>السطوع</span>
                </button>

                <button
                  type="button"
                  onClick={() => setPictureSubPanel((p) => (p === 'contrast' ? 'none' : 'contrast'))}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[10.5px] font-bold cursor-pointer shrink-0 ${
                    pictureSubPanel === 'contrast' ? 'bg-amber-300 text-amber-950 border-amber-500' : 'bg-white hover:bg-amber-50 text-slate-800 border-amber-300/80'
                  }`}
                >
                  <Contrast className="w-3.5 h-3.5 text-slate-700" />
                  <span>التباين</span>
                </button>

                <button
                  type="button"
                  onClick={() => setPictureSubPanel((p) => (p === 'perspective' ? 'none' : 'perspective'))}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[10.5px] font-bold cursor-pointer shrink-0 ${
                    pictureSubPanel === 'perspective' ? 'bg-amber-300 text-amber-950 border-amber-500' : 'bg-white hover:bg-amber-50 text-slate-800 border-amber-300/80'
                  }`}
                >
                  <SlidersHorizontal className="w-3.5 h-3.5 text-indigo-600" />
                  <span>المنظور</span>
                </button>

                <button
                  type="button"
                  onClick={() => setPictureSubPanel((p) => (p === 'curves' ? 'none' : 'curves'))}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[10.5px] font-bold cursor-pointer shrink-0 ${
                    pictureSubPanel === 'curves' ? 'bg-amber-300 text-amber-950 border-amber-500' : 'bg-white hover:bg-amber-50 text-slate-800 border-amber-300/80'
                  }`}
                >
                  <Sparkles className="w-3.5 h-3.5 text-emerald-600" />
                  <span>التحسين</span>
                </button>

                <button
                  type="button"
                  onClick={() => setPictureSubPanel((p) => (p === 'opacity' ? 'none' : 'opacity'))}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[10.5px] font-bold cursor-pointer shrink-0 ${
                    pictureSubPanel === 'opacity' ? 'bg-amber-300 text-amber-950 border-amber-500' : 'bg-white hover:bg-amber-50 text-slate-800 border-amber-300/80'
                  }`}
                >
                  <Layers className="w-3.5 h-3.5 text-blue-600" />
                  <span>الشفافية</span>
                </button>

                <button
                  type="button"
                  onClick={() => setPictureSubPanel((p) => (p === 'transform' ? 'none' : 'transform'))}
                  className={`flex items-center gap-1 px-2 h-[26px] rounded-lg border text-[10.5px] font-bold cursor-pointer shrink-0 ${
                    pictureSubPanel === 'transform' ? 'bg-amber-300 text-amber-950 border-amber-500' : 'bg-white hover:bg-amber-50 text-slate-800 border-amber-300/80'
                  }`}
                >
                  <Sliders className="w-3.5 h-3.5 text-purple-600" />
                  <span>الحجم والقلب</span>
                </button>
              </div>

              {/* شريط الأدوات الفرعي التفاعلي المدمج داخل الشريط السفلي (السطوع، التباين، الشفافية، الظل، الإطار، المنظور، الفرشاة، الأشكال) */}
              {pictureSubPanel !== 'none' && (
                <div className="flex items-center gap-2 bg-amber-50/95 border border-amber-300/90 rounded-lg px-2.5 py-1 overflow-x-auto scrollbar-none">
                  {pictureSubPanel === 'brightness' && (
                    <>
                      <span className="font-bold text-amber-900 shrink-0">السطوع:</span>
                      <input
                        type="range"
                        min="40"
                        max="180"
                        value={imgState.brightness}
                        onChange={(e) => onImageAction?.('adjust', JSON.stringify({ brightness: Number(e.target.value) }))}
                        className="flex-1 min-w-[130px] max-w-[240px] accent-amber-600 cursor-pointer"
                      />
                      <span className="font-mono font-bold text-blue-700 w-10 text-center shrink-0">{imgState.brightness}%</span>
                      <button
                        type="button"
                        onClick={() => onImageAction?.('adjust', JSON.stringify({ brightness: 100 }))}
                        className="px-2 py-0.5 bg-white border border-amber-300 rounded text-[10px] font-bold text-slate-700 hover:bg-amber-100 cursor-pointer shrink-0"
                      >
                        إعادة
                      </button>
                    </>
                  )}

                  {pictureSubPanel === 'contrast' && (
                    <>
                      <span className="font-bold text-amber-900 shrink-0">التباين:</span>
                      <input
                        type="range"
                        min="40"
                        max="180"
                        value={imgState.contrast}
                        onChange={(e) => onImageAction?.('adjust', JSON.stringify({ contrast: Number(e.target.value) }))}
                        className="flex-1 min-w-[130px] max-w-[240px] accent-amber-600 cursor-pointer"
                      />
                      <span className="font-mono font-bold text-blue-700 w-10 text-center shrink-0">{imgState.contrast}%</span>
                      <span className="font-bold text-slate-700 shrink-0 mr-2">التشبع:</span>
                      <input
                        type="range"
                        min="0"
                        max="200"
                        value={imgState.saturation}
                        onChange={(e) => onImageAction?.('adjust', JSON.stringify({ saturation: Number(e.target.value) }))}
                        className="flex-1 min-w-[90px] max-w-[160px] accent-blue-600 cursor-pointer"
                      />
                      <span className="font-mono font-bold text-blue-700 w-10 text-center shrink-0">{imgState.saturation}%</span>
                    </>
                  )}

                  {pictureSubPanel === 'opacity' && (
                    <>
                      <span className="font-bold text-amber-900 shrink-0">الشفافية (Opacity):</span>
                      <input
                        type="range"
                        min="10"
                        max="100"
                        value={imgState.opacity}
                        onChange={(e) => onImageAction?.('adjust', JSON.stringify({ opacity: Number(e.target.value) }))}
                        className="flex-1 min-w-[140px] max-w-[260px] accent-blue-600 cursor-pointer"
                      />
                      <span className="font-mono font-bold text-blue-700 w-10 text-center shrink-0">{imgState.opacity}%</span>
                      <button
                        type="button"
                        onClick={() => onImageAction?.('adjust', JSON.stringify({ opacity: 100 }))}
                        className="px-2 py-0.5 bg-white border border-amber-300 rounded text-[10px] font-bold text-slate-700 hover:bg-amber-100 cursor-pointer shrink-0"
                      >
                        100%
                      </button>
                    </>
                  )}

                  {pictureSubPanel === 'perspective' && (
                    <>
                      <span className="font-bold text-amber-900 shrink-0">إمالة أفقية:</span>
                      <input
                        type="range"
                        min="-30"
                        max="30"
                        value={imgState.skewX}
                        onChange={(e) => onImageAction?.('adjust', JSON.stringify({ skewX: Number(e.target.value) }))}
                        className="w-28 accent-indigo-600 cursor-pointer"
                      />
                      <span className="font-mono font-bold text-indigo-700 w-9 text-center shrink-0">{imgState.skewX}°</span>
                      <span className="font-bold text-amber-900 shrink-0 mr-1">رأسية:</span>
                      <input
                        type="range"
                        min="-30"
                        max="30"
                        value={imgState.skewY}
                        onChange={(e) => onImageAction?.('adjust', JSON.stringify({ skewY: Number(e.target.value) }))}
                        className="w-28 accent-indigo-600 cursor-pointer"
                      />
                      <span className="font-mono font-bold text-indigo-700 w-9 text-center shrink-0">{imgState.skewY}°</span>
                      <button
                        type="button"
                        onClick={() => onImageAction?.('adjust', JSON.stringify({ skewX: 0, skewY: 0 }))}
                        className="px-2 py-0.5 bg-white border border-amber-300 rounded text-[10px] font-bold text-slate-700 hover:bg-amber-100 cursor-pointer shrink-0"
                      >
                        ضبط 0°
                      </button>
                    </>
                  )}

                  {pictureSubPanel === 'curves' && (
                    <>
                      <span className="font-bold text-amber-900 shrink-0">المنحنيات والفلتر:</span>
                      {[
                        { id: 'normal', label: 'طبيعي' },
                        { id: 'vivid', label: 'حيوي' },
                        { id: 'high-contrast', label: 'تباين عالٍ' },
                        { id: 'bw', label: 'أبيض وأسود' },
                        { id: 'sepia', label: 'سيبيا دافئ' },
                      ].map((c) => (
                        <button
                          key={c.id}
                          type="button"
                          onClick={() => onImageAction?.('adjust', JSON.stringify({ curvePreset: c.id }))}
                          className={`px-2 py-0.5 rounded text-[10.5px] font-bold border transition cursor-pointer shrink-0 ${
                            imgState.curvePreset === c.id
                              ? 'bg-blue-600 text-white border-blue-600'
                              : 'bg-white text-slate-700 border-slate-300 hover:bg-sky-50'
                          }`}
                        >
                          {c.label}
                        </button>
                      ))}
                      <button
                        type="button"
                        onClick={() => onImageAction?.('autoEnhance')}
                        className="px-2 py-0.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded text-[10.5px] font-bold cursor-pointer shrink-0"
                      >
                        تحسين تلقائي ✨
                      </button>
                    </>
                  )}

                  {pictureSubPanel === 'transform' && (
                    <>
                      <span className="font-bold text-amber-900 shrink-0">الحجم والقلب:</span>
                      {['25%', '50%', '75%', '100%'].map((pct) => (
                        <button
                          key={pct}
                          type="button"
                          onClick={() => onImageAction?.('resize', pct)}
                          className="px-2 py-0.5 bg-white hover:bg-sky-100 border border-slate-300 rounded font-mono text-[10.5px] font-bold text-slate-800 cursor-pointer shrink-0"
                        >
                          {pct}
                        </button>
                      ))}
                      <div className="w-px h-4 bg-amber-300 mx-0.5 shrink-0" />
                      <button
                        type="button"
                        onClick={() => onImageAction?.('flipH')}
                        className={`flex items-center gap-1 px-2 py-0.5 rounded text-[10.5px] font-bold border cursor-pointer shrink-0 ${
                          imgState.flipH ? 'bg-blue-600 text-white border-blue-600' : 'bg-white text-slate-700 border-slate-300'
                        }`}
                      >
                        <FlipHorizontal className="w-3 h-3" />
                        <span>قلب أفقي</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => onImageAction?.('flipV')}
                        className={`flex items-center gap-1 px-2 py-0.5 rounded text-[10.5px] font-bold border cursor-pointer shrink-0 ${
                          imgState.flipV ? 'bg-blue-600 text-white border-blue-600' : 'bg-white text-slate-700 border-slate-300'
                        }`}
                      >
                        <FlipVertical className="w-3 h-3" />
                        <span>قلب رأسي</span>
                      </button>
                    </>
                  )}

                  {pictureSubPanel === 'shadow' && (
                    <>
                      <span className="font-bold text-amber-900 shrink-0">الظل:</span>
                      {[
                        { id: 'none', label: 'بلا' },
                        { id: 'outer', label: 'خارجي' },
                        { id: 'inner', label: 'داخلي' },
                        { id: 'bottom', label: 'سفلي' },
                        { id: 'frame', label: 'إطار بارز' },
                      ].map((sh) => (
                        <button
                          key={sh.id}
                          type="button"
                          onClick={() => onImageAction?.('shadow', JSON.stringify({ shadowType: sh.id }))}
                          className={`px-2 py-0.5 rounded text-[10.5px] font-bold border cursor-pointer shrink-0 ${
                            imgState.shadowType === sh.id
                              ? 'bg-purple-600 text-white border-purple-600'
                              : 'bg-white text-slate-700 border-slate-300 hover:bg-purple-50'
                          }`}
                        >
                          {sh.label}
                        </button>
                      ))}
                      <span className="font-semibold text-slate-700 shrink-0 mr-1">الحجم:</span>
                      <input
                        type="range"
                        min="2"
                        max="32"
                        value={imgState.shadowSize}
                        onChange={(e) => onImageAction?.('shadow', JSON.stringify({ shadowSize: Number(e.target.value) }))}
                        className="w-20 accent-purple-600 cursor-pointer"
                      />
                      <span className="font-semibold text-slate-700 shrink-0">التمويه:</span>
                      <input
                        type="range"
                        min="0"
                        max="48"
                        value={imgState.shadowBlur}
                        onChange={(e) => onImageAction?.('shadow', JSON.stringify({ shadowBlur: Number(e.target.value) }))}
                        className="w-20 accent-purple-600 cursor-pointer"
                      />
                    </>
                  )}

                  {pictureSubPanel === 'border' && (
                    <>
                      <span className="font-bold text-amber-900 shrink-0">الإطار:</span>
                      {[
                        { id: 'none', label: 'بلا', w: 0 },
                        { id: 'solid', label: 'مصمت', w: 3 },
                        { id: 'dashed', label: 'متقطع', w: 3 },
                        { id: 'double', label: 'مزدوج', w: 5 },
                        { id: 'outline-only', label: 'مفرغ', w: 3 },
                      ].map((bd) => (
                        <button
                          key={bd.id}
                          type="button"
                          onClick={() =>
                            onImageAction?.(
                              'border',
                              JSON.stringify({
                                borderStyle: bd.id,
                                borderWidth: bd.id === 'none' ? 0 : Math.max(2, imgState.borderWidth || bd.w),
                              })
                            )
                          }
                          className={`px-2 py-0.5 rounded text-[10.5px] font-bold border cursor-pointer shrink-0 ${
                            imgState.borderStyle === bd.id
                              ? 'bg-slate-900 text-white border-slate-900'
                              : 'bg-white text-slate-700 border-slate-300'
                          }`}
                        >
                          {bd.label}
                        </button>
                      ))}
                      <span className="font-semibold text-slate-700 shrink-0">السمك:</span>
                      <input
                        type="range"
                        min="0"
                        max="14"
                        value={imgState.borderWidth}
                        onChange={(e) => {
                          const w = Number(e.target.value);
                          onImageAction?.(
                            'border',
                            JSON.stringify({
                              borderWidth: w,
                              borderStyle: w === 0 ? 'none' : imgState.borderStyle === 'none' ? 'solid' : imgState.borderStyle,
                            })
                          );
                        }}
                        className="w-20 accent-slate-800 cursor-pointer"
                      />
                      <div className="flex items-center gap-1 shrink-0">
                        {['#1e3a8a', '#d97706', '#059669', '#dc2626', '#0f172a', '#ffffff'].map((clr) => (
                          <button
                            key={clr}
                            type="button"
                            onClick={() =>
                              onImageAction?.(
                                'border',
                                JSON.stringify({
                                  borderColor: clr,
                                  borderStyle: imgState.borderStyle === 'none' ? 'solid' : imgState.borderStyle,
                                  borderWidth: Math.max(2, imgState.borderWidth || 3),
                                })
                              )
                            }
                            className="w-4 h-4 rounded-full border border-slate-400 cursor-pointer shrink-0"
                            style={{ backgroundColor: clr }}
                            title={`لون الحدود ${clr}`}
                          />
                        ))}
                      </div>
                      <span className="font-semibold text-slate-700 shrink-0 mr-1">تعبئة ونسيج:</span>
                      {[
                        { val: 'transparent', label: 'شفاف' },
                        { val: '#fef3c7', label: 'ذهبي فاتح' },
                        { val: 'linear-gradient(135deg,#e0f2fe,#fef3c7)', label: 'تدرج' },
                        { val: 'repeating-linear-gradient(45deg,#e2e8f0 0,#e2e8f0 4px,#ffffff 4px,#ffffff 10px)', label: 'نسيج خطوط' },
                        { val: 'radial-gradient(#cbd5e1 1.5px, #f8fafc 1.5px)', label: 'نسيج نقاط' },
                        { val: 'linear-gradient(135deg,#fde68a 0%,#fca5a5 50%,#c4b5fd 100%)', label: 'تدرج غروب' },
                      ].map((bg) => (
                        <button
                          key={bg.val}
                          type="button"
                          onClick={() => onImageAction?.('bgFill', bg.val)}
                          className={`px-1.5 py-0.5 rounded text-[10px] font-bold border cursor-pointer shrink-0 ${
                            imgState.bgFill === bg.val ? 'bg-blue-600 text-white border-blue-600' : 'bg-white text-slate-700 border-slate-300'
                          }`}
                        >
                          {bg.label}
                        </button>
                      ))}
                    </>
                  )}

                  {pictureSubPanel === 'brush' && (
                    <>
                      <span className="font-bold text-amber-900 shrink-0">الفرشاة والممحاة:</span>
                      <button
                        type="button"
                        onClick={() => onImageAction?.('toolMode', 'cutout-eraser')}
                        className={`flex items-center gap-1 px-2 py-0.5 rounded font-bold border cursor-pointer shrink-0 ${
                          imgState.toolMode === 'cutout-eraser' ? 'bg-rose-600 text-white border-rose-600' : 'bg-white text-slate-700 border-slate-300'
                        }`}
                      >
                        <Eraser className="w-3 h-3" />
                        <span>ممحاة</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => onImageAction?.('toolMode', 'cutout-brush')}
                        className={`flex items-center gap-1 px-2 py-0.5 rounded font-bold border cursor-pointer shrink-0 ${
                          imgState.toolMode === 'cutout-brush' ? 'bg-emerald-600 text-white border-emerald-600' : 'bg-white text-slate-700 border-slate-300'
                        }`}
                      >
                        <Brush className="w-3 h-3" />
                        <span>فرشاة استعادة</span>
                      </button>
                      <span className="font-semibold text-slate-700 shrink-0 mr-1">الحجم:</span>
                      <input
                        type="range"
                        min="6"
                        max="64"
                        value={imgState.brushSize}
                        onChange={(e) => onImageAction?.('brushConfig', JSON.stringify({ brushSize: Number(e.target.value) }))}
                        className="w-20 accent-rose-600 cursor-pointer"
                      />
                      <span className="font-mono text-[10px] w-7">{imgState.brushSize}</span>
                      <span className="font-semibold text-slate-700 shrink-0">الصلابة:</span>
                      <input
                        type="range"
                        min="10"
                        max="100"
                        value={imgState.brushHardness}
                        onChange={(e) => onImageAction?.('brushConfig', JSON.stringify({ brushHardness: Number(e.target.value) }))}
                        className="w-20 accent-blue-600 cursor-pointer"
                      />
                      <span className="font-mono text-[10px] w-8">{imgState.brushHardness}%</span>
                    </>
                  )}

                  {pictureSubPanel === 'shapes' && (
                    <>
                      <span className="font-bold text-amber-900 shrink-0">قناع الشكل:</span>
                      {(
                        [
                          { id: 'none', label: 'عادي', icon: Square },
                          { id: 'circle', label: 'دائرة', icon: Circle },
                          { id: 'square', label: 'مستدير', icon: Square },
                          { id: 'triangle', label: 'مثلث', icon: Triangle },
                          { id: 'hexagon', label: 'سداسي', icon: Hexagon },
                          { id: 'octagon', label: 'ثماني', icon: Octagon },
                          { id: 'diamond', label: 'معين', icon: Diamond },
                          { id: 'star', label: 'نجمة', icon: Star },
                          { id: 'heart', label: 'قلب', icon: Heart },
                        ] as Array<{ id: ImageShapeType; label: string; icon: any }>
                      ).map((sh) => {
                        const IconC = sh.icon;
                        return (
                          <button
                            key={sh.id}
                            type="button"
                            onClick={() => onImageAction?.('shape', sh.id)}
                            className={`flex items-center gap-1 px-2 py-0.5 rounded font-bold border cursor-pointer shrink-0 ${
                              imgState.shape === sh.id
                                ? 'bg-blue-600 text-white border-blue-600 shadow-2xs'
                                : 'bg-white text-slate-700 border-slate-300 hover:bg-sky-50'
                            }`}
                          >
                            <IconC className="w-3 h-3" />
                            <span>{sh.label}</span>
                          </button>
                        );
                      })}
                    </>
                  )}

                  <button
                    type="button"
                    onClick={() => setPictureSubPanel('none')}
                    className="mr-auto p-1 text-slate-500 hover:text-slate-900 cursor-pointer shrink-0"
                    title="إغلاق الشريط الفرعي"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                </div>
              )}

              {/* السطر الرابع (السفلي): شريط أدوات المحاذاة، التفاف النص، السحب الحر، إدارة الطبقات، وحذف الصورة */}
              <div className="ribbon-scroll-row">
                {/* المحاذاة */}
                <div className="flex items-center bg-sky-50/90 border border-sky-200/90 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => onImageAction?.('align', 'right')}
                    className="w-[26px] h-full flex items-center justify-center bg-[#eef3f9] hover:bg-sky-100 text-slate-800 rounded-md transition cursor-pointer"
                    title="محاذاة لليمين"
                  >
                    <AlignRight className="w-3.5 h-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => onImageAction?.('align', 'center')}
                    className="w-[26px] h-full flex items-center justify-center bg-[#eef3f9] hover:bg-sky-100 text-slate-800 rounded-md transition cursor-pointer"
                    title="توسيط"
                  >
                    <AlignCenter className="w-3.5 h-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => onImageAction?.('align', 'left')}
                    className="w-[26px] h-full flex items-center justify-center bg-[#eef3f9] hover:bg-sky-100 text-slate-800 rounded-md transition cursor-pointer"
                    title="محاذاة لليسار"
                  >
                    <AlignLeft className="w-3.5 h-3.5" />
                  </button>
                </div>

                {/* الظل والإطار */}
                <button
                  type="button"
                  onClick={() => setPictureSubPanel((p) => (p === 'shadow' ? 'none' : 'shadow'))}
                  className={`px-2.5 h-[28px] rounded-lg border text-[11px] font-bold transition cursor-pointer shrink-0 ${
                    pictureSubPanel === 'shadow' || imgState.shadowType !== 'none'
                      ? 'bg-gradient-to-b from-amber-100 to-orange-100 text-amber-950 border-amber-400 shadow-2xs'
                      : 'bg-[#eef3f9] hover:bg-sky-100 text-slate-800 border-slate-300/80'
                  }`}
                >
                  ظل
                </button>
                <button
                  type="button"
                  onClick={() => setPictureSubPanel((p) => (p === 'border' ? 'none' : 'border'))}
                  className={`px-2.5 h-[28px] rounded-lg border text-[11px] font-bold transition cursor-pointer shrink-0 ${
                    pictureSubPanel === 'border' || imgState.borderStyle !== 'none'
                      ? 'bg-gradient-to-b from-amber-100 to-orange-100 text-amber-950 border-amber-400 shadow-2xs'
                      : 'bg-[#eef3f9] hover:bg-sky-100 text-slate-800 border-slate-300/80'
                  }`}
                >
                  إطار
                </button>

                {/* التفاف النص */}
                <div className="flex items-center bg-sky-50/90 border border-sky-200/90 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  {[
                    { id: 'inline', label: 'مضمن' },
                    { id: 'float-right', label: 'يمين' },
                    { id: 'float-left', label: 'يسار' },
                    { id: 'behind', label: 'خلف النص' },
                    { id: 'in-front', label: 'أمام النص' },
                  ].map((w) => (
                    <button
                      key={w.id}
                      type="button"
                      onClick={() => onImageAction?.('wrap', w.id)}
                      className={`px-2 h-full rounded-md text-[10.5px] font-bold transition cursor-pointer shrink-0 ${
                        imgState.wrapMode === w.id
                          ? 'bg-blue-600 text-white shadow-2xs'
                          : 'bg-[#eef3f9] hover:bg-sky-100 text-slate-800'
                      }`}
                    >
                      {w.label}
                    </button>
                  ))}
                </div>

                {/* سحب حر + تدوير + قفل الأبعاد */}
                <button
                  type="button"
                  onClick={() => onImageAction?.('toggleFree')}
                  className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg border text-[11px] font-bold transition cursor-pointer shrink-0 ${
                    imgState.isFree
                      ? 'bg-gradient-to-b from-amber-200 via-yellow-100 to-orange-200 text-amber-950 border-amber-500 shadow-xs'
                      : 'bg-[#eef3f9] hover:bg-sky-100 text-slate-800 border-slate-300/80'
                  }`}
                  title="تفعيل السحب الحر بالإصبع في أي مكان داخل الصفحة"
                >
                  <Move className="w-3.5 h-3.5" />
                  <span>سحب حر</span>
                </button>

                <button
                  type="button"
                  onClick={() => onImageAction?.('rotate')}
                  className="flex items-center gap-1 px-2 h-[28px] bg-[#eef3f9] hover:bg-sky-100 text-slate-800 border border-slate-300/80 rounded-lg text-[11px] font-bold transition cursor-pointer shrink-0"
                  title="تدوير الصورة 90 درجة"
                >
                  <RotateCw className="w-3.5 h-3.5 text-blue-600" />
                </button>

                <button
                  type="button"
                  onClick={() => onImageAction?.('toggleAspectLock')}
                  className={`flex items-center gap-1 px-2 h-[28px] rounded-lg border text-[10.5px] font-bold transition cursor-pointer shrink-0 ${
                    imgState.aspectLocked
                      ? 'bg-emerald-700 text-white border-emerald-800'
                      : 'bg-[#eef3f9] text-slate-700 border-slate-300'
                  }`}
                  title="قفل أو إلغاء قفل نسبة الأبعاد"
                >
                  {imgState.aspectLocked ? <Lock className="w-3 h-3" /> : <Unlock className="w-3 h-3" />}
                  <span>قفل الأبعاد</span>
                </button>

                {/* الترتيب وإدارة الطبقات */}
                <div className="flex items-center bg-sky-50/90 border border-sky-200/90 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => onImageAction?.('moveUp')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100 text-indigo-800 rounded-md text-[11px] font-bold transition cursor-pointer"
                  >
                    <ArrowUp className="w-3.5 h-3.5" />
                    <span>لأعلى</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onImageAction?.('moveDown')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-sky-100 text-indigo-800 rounded-md text-[11px] font-bold transition cursor-pointer"
                  >
                    <ArrowDown className="w-3.5 h-3.5" />
                    <span>لأسفل</span>
                  </button>
                  <div className="w-px h-4 bg-sky-200 mx-0.5" />
                  <button
                    type="button"
                    onClick={() => onImageAction?.('layerUp')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-amber-100 text-amber-900 rounded-md text-[10.5px] font-bold transition cursor-pointer"
                    title="تقديم الصورة طبقة للأمام"
                  >
                    <Layers className="w-3 h-3" />
                    <span>أمام الطبقة</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onImageAction?.('layerDown')}
                    className="flex items-center gap-1 px-2 h-full bg-[#eef3f9] hover:bg-amber-100 text-amber-900 rounded-md text-[10.5px] font-bold transition cursor-pointer"
                    title="إرسال الصورة طبقة للخلف"
                  >
                    <Layers className="w-3 h-3" />
                    <span>خلف الطبقة</span>
                  </button>
                </div>

                {/* حذف الصورة */}
                <button
                  type="button"
                  onClick={() => onImageAction?.('delete')}
                  className="flex items-center gap-1 px-3 h-[28px] bg-rose-600 hover:bg-rose-700 text-white rounded-lg font-bold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  <span>حذف الصورة</span>
                </button>

                {/* نقل لصفحة */}
                <div className="flex items-center gap-1 bg-white/90 border border-slate-300 rounded-lg px-2 h-[28px] shrink-0">
                  <span className="text-[10.5px] font-bold text-slate-700">نقل لصفحة:</span>
                  {Array.from({ length: Math.max(1, imgState.pageCount || 1) }, (_, idx) => (
                    <button
                      key={`ribbon-move-page-${idx}`}
                      type="button"
                      onClick={() => onImageAction?.('moveToPage', String(idx))}
                      className={`w-5 h-5 flex items-center justify-center rounded text-[10.5px] font-mono font-bold cursor-pointer transition ${
                        imgState.currentPageIdx === idx
                          ? 'bg-blue-600 text-white'
                          : 'bg-slate-100 hover:bg-blue-100 text-slate-800'
                      }`}
                    >
                      {idx + 1}
                    </button>
                  ))}
                </div>
              </div>
            </div>
          )}

          {/* ================= LAYOUT & DESIGN TAB (تخطيط وتصميم) ================= */}
          {(activeTab === 'layout_design' || activeTab === 'layout') && (
            <ActiveLayoutRibbon
              docState={docState}
              onUpdateDoc={onUpdateDoc}
              onOpenPageBorders={() => {
                closeAllDropdowns();
                setBorderModalTab('borders');
                setShowBorderMenu(true);
              }}
              onOpenFillEffects={(tab) => {
                closeAllDropdowns();
                setFillEffectsTab(tab);
                setShowFillEffectsModal(true);
              }}
              onPrint={onPrint}
              onExecCommand={onExecCommand}
            />
          )}
          {false && (activeTab === 'layout_design' || activeTab === 'layout') && (
            <div className="flex items-center gap-2 flex-nowrap shrink-0 overflow-visible py-0.5 relative z-30">
              {/* 1. Margins Dropdown */}
              <div className="relative">
                <button
                  onClick={(e) => toggleLayoutMenu('margins', e)}
                  className={`flex items-center gap-1.5 px-2.5 h-[28px] border rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer ${
                    activeLayoutMenu?.id === 'margins'
                      ? 'bg-blue-50 border-blue-400 text-blue-800'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                  }`}
                  title="هوامش ومسافات الصفحة (Margins)"
                >
                  <Layout className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                  <span className="text-blue-700">هوامش:</span>
                  <span className="text-slate-600 font-normal">جانبي {currentSideMargin} سم</span>
                  <span className="text-slate-300">|</span>
                  <span className="text-slate-600 font-normal">علوي/سفلي {currentVerticalMargin} سم</span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400 shrink-0" />
                </button>

                {activeLayoutMenu?.id === 'margins' && (
                  <div
                    style={getDropdownFixedStyle(activeLayoutMenu?.rect, 380)}
                    className="bg-white rounded-2xl shadow-2xl border border-slate-300 p-3.5 z-[150] text-xs max-h-[85vh] overflow-y-auto space-y-3 animate-in fade-in slide-in-from-top-1 text-right ring-1 ring-black/5"
                    dir="rtl"
                  >
                    {/* Header */}
                    <div className="flex items-center justify-between border-b pb-2">
                      <div className="flex items-center gap-1.5 font-bold text-slate-800 text-xs">
                        <Layout className="w-4 h-4 text-blue-600" />
                        <span>هوامش ومسافات الصفحة (Margins)</span>
                      </div>
                      <div className="flex items-center gap-1.5" dir="ltr">
                        <span className="bg-emerald-50 text-emerald-700 border border-emerald-300 font-bold px-2 py-0.5 rounded-lg text-[10px]">
                          {currentVerticalMargin} ↕ سم
                        </span>
                        <span className="bg-blue-50 text-blue-700 border border-blue-300 font-bold px-2 py-0.5 rounded-lg text-[10px]">
                          {currentSideMargin} ↔ سم
                        </span>
                        <button
                          onClick={() => setActiveLayoutMenu(null)}
                          className="p-1 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100 transition cursor-pointer"
                          title="إغلاق القائمة"
                        >
                          <X className="w-4 h-4" />
                        </button>
                      </div>
                    </div>

                    {/* Section 1: Presets */}
                    <div className="border border-slate-200 bg-slate-50/60 rounded-xl p-2.5 space-y-1.5">
                      <div className="text-[11px] font-bold text-slate-700 mb-1">
                        النماذج القياسية الجاهزة:
                      </div>
                      <div className="grid grid-cols-2 gap-1.5">
                        <button
                          type="button"
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => {
                            onUpdateDoc({
                              margins: 'normal',
                              customMargins: { top: 2.54, bottom: 2.54, left: 2.54, right: 2.54 },
                              marginTopBottom: undefined,
                              marginLeftRight: undefined,
                            });
                            triggerMarginsReflow();
                          }}
                          className={`text-right p-2 rounded-lg border flex flex-col justify-between transition cursor-pointer ${
                            docState.margins === 'normal'
                              ? 'bg-blue-50/90 border-blue-400 text-blue-900 font-bold shadow-2xs'
                              : 'bg-white border-slate-200 hover:bg-slate-100 text-slate-700'
                          }`}
                        >
                          <div className="flex items-center justify-between">
                            <span className="font-bold text-[11px]">عادي (Normal)</span>
                            {docState.margins === 'normal' && <Check className="w-3.5 h-3.5 text-blue-600" />}
                          </div>
                          <span className="text-[9px] text-slate-500">2.54 سم من كل الجهات</span>
                        </button>

                        <button
                          type="button"
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => {
                            onUpdateDoc({
                              margins: 'narrow',
                              customMargins: { top: 1.27, bottom: 1.27, left: 1.27, right: 1.27 },
                              marginTopBottom: undefined,
                              marginLeftRight: undefined,
                            });
                            triggerMarginsReflow();
                          }}
                          className={`text-right p-2 rounded-lg border flex flex-col justify-between transition cursor-pointer ${
                            docState.margins === 'narrow'
                              ? 'bg-blue-50/90 border-blue-400 text-blue-900 font-bold shadow-2xs'
                              : 'bg-white border-slate-200 hover:bg-slate-100 text-slate-700'
                          }`}
                        >
                          <div className="flex items-center justify-between">
                            <span className="font-bold text-[11px]">ضيق (Narrow)</span>
                            {docState.margins === 'narrow' && <Check className="w-3.5 h-3.5 text-blue-600" />}
                          </div>
                          <span className="text-[9px] text-slate-500">1.27 سم من كل الجهات</span>
                        </button>

                        <button
                          type="button"
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => {
                            onUpdateDoc({
                              margins: 'moderate',
                              customMargins: { top: 2.54, bottom: 2.54, left: 1.9, right: 1.9 },
                              marginTopBottom: undefined,
                              marginLeftRight: undefined,
                            });
                            triggerMarginsReflow();
                          }}
                          className={`text-right p-2 rounded-lg border flex flex-col justify-between transition cursor-pointer ${
                            docState.margins === 'moderate'
                              ? 'bg-blue-50/90 border-blue-400 text-blue-900 font-bold shadow-2xs'
                              : 'bg-white border-slate-200 hover:bg-slate-100 text-slate-700'
                          }`}
                        >
                          <div className="flex items-center justify-between">
                            <span className="font-bold text-[11px]">متوسط (Moderate)</span>
                            {docState.margins === 'moderate' && <Check className="w-3.5 h-3.5 text-blue-600" />}
                          </div>
                          <span className="text-[9px] text-slate-500">علوي 2.54 | جانبي 1.9 سم</span>
                        </button>

                        <button
                          type="button"
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => {
                            onUpdateDoc({
                              margins: 'wide',
                              customMargins: { top: 2.54, bottom: 2.54, left: 3.81, right: 3.81 },
                              marginTopBottom: undefined,
                              marginLeftRight: undefined,
                            });
                            triggerMarginsReflow();
                          }}
                          className={`text-right p-2 rounded-lg border flex flex-col justify-between transition cursor-pointer ${
                            docState.margins === 'wide'
                              ? 'bg-blue-50/90 border-blue-400 text-blue-900 font-bold shadow-2xs'
                              : 'bg-white border-slate-200 hover:bg-slate-100 text-slate-700'
                          }`}
                        >
                          <div className="flex items-center justify-between">
                            <span className="font-bold text-[11px]">عريض (Wide)</span>
                            {docState.margins === 'wide' && <Check className="w-3.5 h-3.5 text-blue-600" />}
                          </div>
                          <span className="text-[9px] text-slate-500">علوي 2.54 | جانبي 3.81 سم</span>
                        </button>

                        <button
                          type="button"
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => {
                            onUpdateDoc({
                              margins: 'minimum',
                              customMargins: { top: 0.5, bottom: 0.5, left: 0.5, right: 0.5 },
                              marginTopBottom: undefined,
                              marginLeftRight: undefined,
                            });
                            triggerMarginsReflow();
                          }}
                          className={`text-right p-2 rounded-lg border flex flex-col justify-between transition cursor-pointer ${
                            docState.margins === 'minimum'
                              ? 'bg-blue-50/90 border-blue-400 text-blue-900 font-bold shadow-2xs'
                              : 'bg-white border-slate-200 hover:bg-slate-100 text-slate-700'
                          }`}
                        >
                          <div className="flex items-center justify-between">
                            <span className="font-bold text-[11px]">قياسي (0.5 سم) - الافتراضي</span>
                            {docState.margins === 'minimum' && <Check className="w-3.5 h-3.5 text-blue-600" />}
                          </div>
                          <span className="text-[9px] text-slate-500">0.5 سم لجميع الجهات</span>
                        </button>

                        <button
                          type="button"
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => {
                            onUpdateDoc({
                              margins: 'fine_02',
                              customMargins: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 },
                              marginTopBottom: undefined,
                              marginLeftRight: undefined,
                            });
                            triggerMarginsReflow();
                          }}
                          className={`text-right p-2 rounded-lg border flex flex-col justify-between transition cursor-pointer ${
                            docState.margins === 'fine_02'
                              ? 'bg-blue-50/90 border-blue-400 text-blue-900 font-bold shadow-2xs'
                              : 'bg-white border-slate-200 hover:bg-slate-100 text-slate-700'
                          }`}
                        >
                          <div className="flex items-center justify-between">
                            <span className="font-bold text-[11px]">الحد الأدنى (0.2 سم)</span>
                            {docState.margins === 'fine_02' && <Check className="w-3.5 h-3.5 text-blue-600" />}
                          </div>
                          <span className="text-[9px] text-slate-500">0.2 سم لجميع الجهات</span>
                        </button>
                      </div>
                    </div>

                    {/* Section 2: Vertical Margins */}
                    <div className="border border-emerald-200 bg-emerald-50/40 rounded-xl p-2.5 space-y-2">
                      <div className="flex items-center justify-between text-emerald-900 font-bold text-[11px]">
                        <span>↕ الهوامش العلوية والسفلية (أعلى وأسفل): 0.1 - 5.0 سم</span>
                      </div>

                      <div className="px-1">
                        <input
                          type="range"
                          min="0.1"
                          max="5.0"
                          step="0.05"
                          value={currentVerticalMargin}
                          onChange={(e) => handleUpdateVerticalMargin(parseFloat(e.target.value))}
                          className="w-full accent-emerald-600 cursor-pointer h-1.5 bg-emerald-200 rounded-lg"
                        />
                        <div className="flex justify-between text-[9px] text-emerald-700 mt-1 font-semibold" dir="ltr">
                          <span>0.1 سم</span>
                          <span>1.27 سم</span>
                          <span>2.54 سم</span>
                          <span>5.0 سم</span>
                        </div>
                      </div>

                      <div className="flex items-center justify-center gap-2 pt-1" dir="ltr">
                        <button
                          onClick={() => handleUpdateVerticalMargin(currentVerticalMargin - 0.1)}
                          className="px-2.5 py-1 bg-white hover:bg-emerald-100 border border-emerald-300 text-emerald-800 rounded font-bold text-xs shadow-2xs transition active:scale-95 cursor-pointer"
                        >
                          - 0.1 سم
                        </button>
                        <div className="px-3 py-1 bg-white border border-emerald-300 text-emerald-900 rounded font-bold text-xs min-w-[75px] text-center shadow-inner">
                          {currentVerticalMargin} سم
                        </div>
                        <button
                          onClick={() => handleUpdateVerticalMargin(currentVerticalMargin + 0.1)}
                          className="px-2.5 py-1 bg-white hover:bg-emerald-100 border border-emerald-300 text-emerald-800 rounded font-bold text-xs shadow-2xs transition active:scale-95 cursor-pointer"
                        >
                          + 0.1 سم
                        </button>
                      </div>

                      <div className="grid grid-cols-5 gap-1" dir="ltr">
                        {[0.1, 0.5, 1.0, 1.27, 1.5, 2.0, 2.54, 3.0, 4.0, 5.0].map((val) => (
                          <button
                            key={val}
                            onClick={() => handleUpdateVerticalMargin(val)}
                            className={`py-1 text-center font-bold text-[10px] rounded border transition cursor-pointer ${
                              Math.abs(currentVerticalMargin - val) < 0.05
                                ? 'bg-emerald-600 text-white border-emerald-600 shadow-2xs'
                                : 'bg-white text-emerald-800 border-emerald-200 hover:bg-emerald-100'
                            }`}
                          >
                            {val}
                          </button>
                        ))}
                      </div>
                    </div>

                    {/* Section 3: Side Margins */}
                    <div className="border border-blue-200 bg-blue-50/40 rounded-xl p-2.5 space-y-2">
                      <div className="flex items-center justify-between text-blue-900 font-bold text-[11px]">
                        <span>↔ الهوامش الجانبية (يمين ويسار): 0.1 - 5.0 سم</span>
                      </div>

                      <div className="px-1">
                        <input
                          type="range"
                          min="0.1"
                          max="5.0"
                          step="0.05"
                          value={currentSideMargin}
                          onChange={(e) => handleUpdateSideMargin(parseFloat(e.target.value))}
                          className="w-full accent-blue-600 cursor-pointer h-1.5 bg-blue-200 rounded-lg"
                        />
                        <div className="flex justify-between text-[9px] text-blue-700 mt-1 font-semibold" dir="ltr">
                          <span>0.1 سم</span>
                          <span>1.27 سم</span>
                          <span>2.54 سم</span>
                          <span>5.0 سم</span>
                        </div>
                      </div>

                      <div className="flex items-center justify-center gap-2 pt-1" dir="ltr">
                        <button
                          onClick={() => handleUpdateSideMargin(currentSideMargin - 0.1)}
                          className="px-2.5 py-1 bg-white hover:bg-blue-100 border border-blue-300 text-blue-800 rounded font-bold text-xs shadow-2xs transition active:scale-95 cursor-pointer"
                        >
                          - 0.1 سم
                        </button>
                        <div className="px-3 py-1 bg-white border border-blue-300 text-blue-900 rounded font-bold text-xs min-w-[75px] text-center shadow-inner">
                          {currentSideMargin} سم
                        </div>
                        <button
                          onClick={() => handleUpdateSideMargin(currentSideMargin + 0.1)}
                          className="px-2.5 py-1 bg-white hover:bg-blue-100 border border-blue-300 text-blue-800 rounded font-bold text-xs shadow-2xs transition active:scale-95 cursor-pointer"
                        >
                          + 0.1 سم
                        </button>
                      </div>

                      <div className="grid grid-cols-5 gap-1" dir="ltr">
                        {[0.1, 0.5, 1.0, 1.27, 1.5, 1.9, 2.54, 3.0, 3.81, 5.0].map((val) => (
                          <button
                            key={val}
                            onClick={() => handleUpdateSideMargin(val)}
                            className={`py-1 text-center font-bold text-[10px] rounded border transition cursor-pointer ${
                              Math.abs(currentSideMargin - val) < 0.05
                                ? 'bg-blue-600 text-white border-blue-600 shadow-2xs'
                                : 'bg-white text-blue-800 border-blue-200 hover:bg-blue-100'
                            }`}
                          >
                            {val}
                          </button>
                        ))}
                      </div>
                    </div>

                    {/* Footer Close Button */}
                    <div className="pt-2 border-t border-slate-200 text-center">
                      <button
                        onClick={() => setActiveLayoutMenu(null)}
                        className="w-full py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-xl text-xs font-bold transition shadow-xs cursor-pointer flex items-center justify-center gap-1.5"
                      >
                        <Check className="w-3.5 h-3.5" />
                        <span>تطبيق وإغلاق قائمة الهوامش</span>
                      </button>
                    </div>
                  </div>
                )}
              </div>

              {/* 2. Orientation Toggle */}
              <div className="flex items-center bg-white border border-slate-300 rounded-lg h-[28px] p-0.5 shadow-2xs">
                <button
                  onClick={() => onUpdateDoc({ orientation: 'portrait' })}
                  className={`px-2.5 h-full rounded-md text-[10px] font-bold flex items-center gap-1 transition cursor-pointer ${
                    docState.orientation === 'portrait'
                      ? 'bg-blue-600 text-white shadow-2xs'
                      : 'hover:bg-slate-100 text-slate-700'
                  }`}
                  title="اتجاه عمودي (Portrait)"
                >
                  <span>عمودي</span>
                  <span>↕</span>
                </button>
                <button
                  onClick={() => onUpdateDoc({ orientation: 'landscape' })}
                  className={`px-2.5 h-full rounded-md text-[10px] font-bold flex items-center gap-1 transition cursor-pointer ${
                    docState.orientation === 'landscape'
                      ? 'bg-blue-600 text-white shadow-2xs'
                      : 'hover:bg-slate-100 text-slate-700'
                  }`}
                  title="اتجاه أفقي (Landscape)"
                >
                  <span>أفقي</span>
                  <span>↔</span>
                </button>
              </div>

              {/* 3. Paper Size Dropdown */}
              <div className="relative">
                <button
                  onClick={(e) => toggleLayoutMenu('paperSize', e)}
                  className={`flex items-center gap-1 px-2.5 h-[28px] border rounded-lg text-[11px] font-bold shadow-2xs transition cursor-pointer ${
                    activeLayoutMenu?.id === 'paperSize'
                      ? 'bg-blue-50 border-blue-400 text-blue-800'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                  }`}
                  title="حجم ومقاس الورق (Paper Size)"
                >
                  <span className="text-slate-500 font-normal">حجم:</span>
                  <span className="text-blue-700">{docState.paperSize}</span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400 shrink-0" />
                </button>

                {activeLayoutMenu?.id === 'paperSize' && (
                  <div
                    style={getDropdownFixedStyle(activeLayoutMenu?.rect, 320)}
                    className="bg-white rounded-2xl shadow-2xl border border-slate-300 p-2.5 z-[150] text-xs max-h-[85vh] overflow-y-auto animate-in fade-in slide-in-from-top-1 text-right ring-1 ring-black/5"
                    dir="rtl"
                  >
                    <div className="px-3 py-1.5 font-bold text-slate-800 text-xs border-b border-slate-100 mb-1 flex items-center justify-between">
                      <span>حجم ومقاس الورق (Paper Size):</span>
                      <span className="text-[10px] font-bold text-blue-700 bg-blue-50 px-2 py-0.5 rounded border border-blue-200">
                        {docState.paperSize}
                      </span>
                    </div>
                    <div className="space-y-1">
                      {[
                        { id: 'A4', label: 'A4: 210 × 297 مم', desc: 'الحجم القياسي للمستندات والتقارير' },
                        { id: 'A3', label: 'A3: 297 × 420 مم', desc: 'للمخططات واللوحات والرسومات الكبيرة' },
                        { id: 'A2', label: 'A2: 420 × 594 مم', desc: 'للبوسترات والرسومات التقنية' },
                        { id: 'A1', label: 'A1: 594 × 841 مم', desc: 'للخرائط والمخططات الهندسية الضخمة' },
                        { id: 'A5', label: 'A5: 148 × 210 مم', desc: 'للكتيبات والدفاتر والبطاقات' },
                        { id: 'A6', label: 'A6: 105 × 148 مم', desc: 'للبطاقات البريدية والملاحظات' },
                        { id: 'Letter', label: 'Letter: 216 × 279 مم', desc: 'شائع في المستندات والخطابات الأمريكية' },
                        { id: 'Legal', label: 'Legal: 216 × 356 مم', desc: 'للعقود والمستندات القانونية الطويلة' },
                        { id: 'Executive', label: 'Executive: 184 × 267 مم', desc: 'تقارير تنفيذية ومذكرات رسمية' },
                        { id: 'B4', label: 'B4: 250 × 353 مم', desc: 'حجم متوسط بين A3 و A4' },
                        { id: 'B5', label: 'B5: 176 × 250 مم', desc: 'حجم للكتب والمذكرات' },
                      ].map((p) => (
                        <button
                          key={p.id}
                          type="button"
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => {
                            onUpdateDoc({ paperSize: p.id as any });
                            setActiveLayoutMenu(null);
                          }}
                          className={`w-full text-right p-2.5 rounded-xl border flex items-center justify-between transition cursor-pointer ${
                            docState.paperSize === p.id
                              ? 'bg-blue-50/90 border-blue-300 text-blue-900 font-bold shadow-2xs'
                              : 'border-transparent hover:bg-slate-50 text-slate-700'
                          }`}
                        >
                          <div>
                            <div className="font-bold text-xs">{p.label}</div>
                            <div className="text-[10px] text-slate-500 font-normal">{p.desc}</div>
                          </div>
                          {docState.paperSize === p.id && <Check className="w-4 h-4 text-blue-600 shrink-0" />}
                        </button>
                      ))}
                    </div>
                    <div className="pt-2 border-t mt-1.5 text-center">
                      <button
                        onClick={() => {
                          setActiveLayoutMenu(null);
                          setShowAllPaperSizesModal(true);
                        }}
                        className="w-full py-1.5 bg-blue-50 hover:bg-blue-100 text-blue-800 border border-blue-200 rounded-lg text-xs font-bold transition flex items-center justify-center gap-1 cursor-pointer"
                      >
                        <FileText className="w-3.5 h-3.5 text-blue-600" />
                        <span>عرض جميع أحجام الورق (A0 - A6 & B0 - B5)...</span>
                      </button>
                    </div>
                  </div>
                )}
              </div>

              {/* 4. Columns Dropdown */}
              <div className="relative">
                <button
                  type="button"
                  onMouseDown={(e) => {
                    e.preventDefault();
                    const sel = window.getSelection();
                    if (sel && sel.rangeCount > 0 && findContainingEditor(sel.anchorNode)) {
                      try {
                        savedSelectionRef.current = sel.getRangeAt(0).cloneRange();
                      } catch {}
                    }
                  }}
                  onClick={(e) => toggleLayoutMenu('columns', e)}
                  className={`flex items-center gap-1 px-2.5 h-[28px] border rounded-lg text-[11px] font-bold shadow-2xs transition cursor-pointer ${
                    activeLayoutMenu?.id === 'columns'
                      ? 'bg-blue-50 border-blue-400 text-blue-800'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                  }`}
                  title="عدد الأعمدة في الصفحة"
                >
                  <Columns className="w-3.5 h-3.5 text-slate-500 shrink-0" />
                  <span>أعمدة ({docState.columns})</span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400 shrink-0" />
                </button>

                {activeLayoutMenu?.id === 'columns' && (
                  <div
                    style={getDropdownFixedStyle(activeLayoutMenu?.rect, 230)}
                    className="bg-white rounded-xl shadow-2xl border border-slate-300 p-1.5 z-[150] text-xs animate-in fade-in text-right ring-1 ring-black/5"
                    dir="rtl"
                  >
                    {[
                      { col: 1 as const, label: 'عمود واحد (افتراضي)' },
                      { col: 2 as const, label: 'عمودان (تخطيط صحفي)' },
                      { col: 3 as const, label: 'ثلاثة أعمدة متوازية' },
                    ].map((item) => (
                      <button
                        key={item.col}
                        type="button"
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          const liveSel = window.getSelection();
                          let snapshotRange: Range | null = savedSelectionRef.current;
                          if (liveSel && liveSel.rangeCount > 0 && findContainingEditor(liveSel.anchorNode)) {
                            snapshotRange = liveSel.getRangeAt(0).cloneRange();
                            savedSelectionRef.current = snapshotRange;
                          }
                          onUpdateDoc({ columns: item.col as any });
                          window.dispatchEvent(
                            new CustomEvent('word-apply-newspaper-columns', {
                              detail: { columns: item.col, selectionRange: snapshotRange },
                            })
                          );
                          setActiveLayoutMenu(null);
                        }}
                        className={`w-full text-right p-2 rounded-lg flex items-center justify-between text-xs transition cursor-pointer ${
                          docState.columns === item.col ? 'bg-blue-50 text-blue-700 font-bold' : 'hover:bg-slate-50 text-slate-700'
                        }`}
                      >
                        <span>{item.label}</span>
                        {docState.columns === item.col && <Check className="w-4 h-4 text-blue-600 shrink-0" />}
                      </button>
                    ))}
                  </div>
                )}
              </div>

              {/* Page Borders Dropdown in Layout Tab (حدود وإطارات الصفحة) */}
              <div className="relative">
                <button
                  onClick={(e) => toggleLayoutMenu('borders', e)}
                  className={`flex items-center gap-1.5 px-2.5 h-[28px] border rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer ${
                    activeLayoutMenu?.id === 'borders' || (docState.showBorders && docState.borderStyle !== 'none')
                      ? 'bg-blue-50 border-blue-400 text-blue-900 shadow-2xs'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                  }`}
                  title="حدود وإطارات الصفحة الرسمية والزخرفية (Page Borders)"
                >
                  <Square className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                  <span className="text-blue-700">حدود الصفحة:</span>
                  <span className="text-slate-700 font-semibold truncate max-w-[90px]">
                    {docState.showBorders && docState.borderStyle && docState.borderStyle !== 'none'
                      ? borderStylesList.find(b => b.id === docState.borderStyle)?.label.split(' ')[0] || 'مفعل'
                      : 'بدون إطار'}
                  </span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400 shrink-0" />
                </button>

                {activeLayoutMenu?.id === 'borders' && (
                  <div
                    style={getDropdownFixedStyle(activeLayoutMenu?.rect, 360)}
                    className="bg-white rounded-2xl shadow-2xl border border-slate-300 p-4 z-[150] text-xs max-h-[85vh] overflow-y-auto space-y-4 animate-in fade-in slide-in-from-top-2 text-right ring-1 ring-black/5"
                    dir="rtl"
                  >
                    <div className="flex items-center justify-between pb-2 border-b border-slate-100">
                      <h3 className="font-bold text-slate-800 flex items-center gap-2">
                        <Palette className="w-4 h-4 text-blue-600" />
                        إطارات الصفحة (Page Frames)
                      </h3>
                      <button
                        onClick={() => setActiveLayoutMenu(null)}
                        className="p-1 text-slate-400 hover:text-slate-600 hover:bg-slate-100 rounded-lg"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    </div>

                    {/* Styles with full list */}
                    <div className="space-y-1.5 max-h-[300px] overflow-y-auto pr-1">
                      {borderStylesList.map((b) => {
                        const isSelected = docState.showBorders && docState.borderStyle === b.id;
                        return (
                          <button
                            key={b.id}
                            onClick={() => {
                              onUpdateDoc({
                                showBorders: b.id !== 'none',
                                borderStyle: b.id as any,
                                pageBorderStyle: b.id as any,
                              });
                            }}
                            className={`w-full text-right p-2.5 rounded-xl border flex items-center justify-between transition cursor-pointer ${
                              isSelected
                                ? 'bg-blue-50 border-blue-500 text-blue-900 font-bold shadow-xs'
                                : 'border-slate-200 hover:bg-slate-50 text-slate-700'
                            }`}
                          >
                            <div className="flex items-center gap-2.5">
                              <span className="w-6 h-6 rounded-lg border border-slate-300 flex items-center justify-center text-xs bg-slate-100 shrink-0 font-serif">
                                {b.id === 'royal' || b.id === 'islamic' ? '❖' : b.id === 'court' ? '⚖️' : b.id === 'certificate' ? '🎖️' : '▢'}
                              </span>
                              <span className="text-xs font-semibold">{b.label}</span>
                            </div>
                            {isSelected && <Check className="w-4 h-4 text-blue-600 shrink-0" />}
                          </button>
                        );
                      })}
                    </div>

                    <button
                      onClick={() => {
                        onUpdateDoc({ showBorders: false, borderStyle: 'none', pageBorderStyle: 'none', pageBorderArt: 'none', pageBorderPreset: 'none' });
                        setActiveLayoutMenu(null);
                      }}
                      className="w-full text-center py-2 text-xs text-rose-600 font-bold bg-rose-50 rounded-xl hover:bg-rose-100 transition"
                    >
                      إزالة الإطار الحالي (بدون إطار) ✕
                    </button>
                  </div>
                )}
              </div>

              {/* Section Break Button */}
              <button
                onClick={() => {
                  const sectionBreakHtml = `
                    <div class="word-section-break my-6 py-2.5 border-y-2 border-dashed border-emerald-500 bg-emerald-50/90 rounded-xl text-center text-xs text-emerald-900 font-bold select-none no-print flex items-center justify-between px-4 shadow-xs" contenteditable="false" data-section-break="true">
                      <span class="flex items-center gap-1">📑 بداية قسم جديد</span>
                      <span class="bg-emerald-600 text-white px-3 py-1 rounded-lg text-[10px] font-mono shadow-2xs">=== فاصل قسم (Section Break - ترويسة وتذييل مستقل) ===</span>
                      <span class="flex items-center gap-1">قسم مستقل 📑</span>
                    </div>
                    <div class="document-section-content" style="padding-top: 10px;" data-section-id="sec-${Date.now()}">
                      <p><br></p>
                    </div>
                  `;
                  onExecCommand('insertHTML', sectionBreakHtml);
                }}
                className="flex items-center gap-1.5 px-2.5 h-[28px] bg-white hover:bg-emerald-50 border border-slate-300 hover:border-emerald-400 rounded-lg text-[11px] font-bold text-slate-700 hover:text-emerald-800 shadow-2xs transition active:scale-95 cursor-pointer"
                title="إدراج فاصل قسم (Section Break) لتقسيم المستند وترويسة/تذييل مستقل لكل قسم"
              >
                <Layers className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                <span>فاصل قسم</span>
              </button>

              {/* 5. Line Spacing Dropdown */}
              <div className="relative">
                <button
                  onClick={(e) => toggleLayoutMenu('spacing', e)}
                  className={`flex items-center gap-1.5 px-2.5 h-[28px] border rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer ${
                    activeLayoutMenu?.id === 'spacing'
                      ? 'bg-blue-50 border-blue-400 text-blue-800'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                  }`}
                  title="تباعد الأسطر (Line Spacing)"
                >
                  <span className="text-blue-700 font-black text-xs">↑↓</span>
                  <span className="text-blue-700">تباعد:</span>
                  <span className="text-slate-700 font-semibold">{currentLineSpacing}</span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400 shrink-0" />
                </button>

                {activeLayoutMenu?.id === 'spacing' && (
                  <div
                    style={getDropdownFixedStyle(activeLayoutMenu?.rect, 360)}
                    className="bg-white rounded-2xl shadow-2xl border border-slate-300 p-3.5 z-[150] text-xs max-h-[85vh] overflow-y-auto space-y-3 animate-in fade-in slide-in-from-top-1 text-right ring-1 ring-black/5"
                    dir="rtl"
                  >
                    <div className="flex items-center justify-between border-b pb-2">
                      <div className="flex items-center gap-1.5 font-bold text-slate-800 text-xs">
                        <span className="text-blue-600 font-black">↑↓</span>
                        <span>تباعد الأسطر (Line Spacing)</span>
                      </div>
                      <span className="bg-blue-50 text-blue-700 border border-blue-300 font-bold px-2 py-0.5 rounded-lg text-[10px]" dir="ltr">
                        {currentLineSpacing}
                      </span>
                    </div>

                    {/* Presets Grid */}
                    <div className="border border-slate-200 bg-slate-50/50 rounded-xl p-2.5 space-y-1.5">
                      <div className="text-[11px] font-bold text-slate-700 mb-1">
                        المقاسات القياسية لتباعد الأسطر:
                      </div>
                      <div className="grid grid-cols-4 gap-1" dir="ltr">
                        {[
                          { val: 1.0, label: '1.0 مفرد' },
                          { val: 1.15, label: '1.15 قياسي' },
                          { val: 1.25, label: '1.25 متوازن' },
                          { val: 1.5, label: '1.5 سطر ونصف' },
                          { val: 1.8, label: '1.8 واسع' },
                          { val: 2.0, label: '2.0 مزدوج' },
                          { val: 2.5, label: '2.5 عريض' },
                          { val: 3.0, label: '3.0 ثلاثي' },
                        ].map((item) => (
                          <button
                            key={item.val}
                            type="button"
                            onMouseDown={(e) => e.preventDefault()}
                            onClick={() => {
                              handleUpdateLineSpacing(item.val);
                            }}
                            className={`py-1.5 text-center font-bold text-[10px] rounded-lg border transition cursor-pointer ${
                              Math.abs(currentLineSpacing - item.val) < 0.04
                                ? 'bg-blue-600 text-white border-blue-600 shadow-2xs'
                                : 'bg-white text-slate-700 border-slate-200 hover:bg-blue-50'
                            }`}
                          >
                            {item.label}
                          </button>
                        ))}
                      </div>
                    </div>

                    {/* Slider & Steppers */}
                    <div className="border border-blue-200 bg-blue-50/30 rounded-xl p-3 space-y-2">
                      <div className="text-slate-800 font-bold text-[11px]">
                        تدرج دقيق للتباعد: من 0.8 إلى 3.0
                      </div>

                      <div className="px-1">
                        <input
                          type="range"
                          min="0.8"
                          max="3.0"
                          step="0.05"
                          value={currentLineSpacing}
                          onChange={(e) => handleUpdateLineSpacing(parseFloat(e.target.value))}
                          className="w-full accent-blue-600 cursor-pointer h-1.5 bg-slate-200 rounded-lg"
                        />
                        <div className="flex justify-between text-[9px] text-slate-600 mt-1 font-semibold" dir="ltr">
                          <span>0.8</span>
                          <span>1.15</span>
                          <span>1.5</span>
                          <span>2.0</span>
                          <span>3.0</span>
                        </div>
                      </div>

                      <div className="flex items-center justify-center gap-2 pt-1" dir="ltr">
                        <button
                          onClick={() => handleUpdateLineSpacing(currentLineSpacing - 0.1)}
                          className="px-2.5 py-1 bg-white hover:bg-slate-100 border border-slate-300 text-slate-800 rounded font-bold text-xs shadow-2xs transition active:scale-95 cursor-pointer"
                        >
                          - 0.1
                        </button>
                        <div className="px-3 py-1 bg-white border border-slate-300 text-blue-900 rounded font-bold text-xs min-w-[75px] text-center shadow-inner">
                          {currentLineSpacing}
                        </div>
                        <button
                          onClick={() => handleUpdateLineSpacing(currentLineSpacing + 0.1)}
                          className="px-2.5 py-1 bg-white hover:bg-slate-100 border border-slate-300 text-slate-800 rounded font-bold text-xs shadow-2xs transition active:scale-95 cursor-pointer"
                        >
                          + 0.1
                        </button>
                      </div>
                    </div>
                  </div>
                )}
              </div>

              {/* 6. Paragraph Spacing & Indent Dropdown */}
              <div className="relative">
                <button
                  onClick={(e) => toggleLayoutMenu('paragraphSpacing', e)}
                  className={`flex items-center gap-1.5 px-2.5 h-[28px] border rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer ${
                    activeLayoutMenu?.id === 'paragraphSpacing'
                      ? 'bg-blue-50 border-blue-400 text-blue-800'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                  }`}
                  title="تباعد الفقرات والمسافة البادئة"
                >
                  <span className="text-slate-800">تباعد الفقرات</span>
                  <span className="text-blue-600 font-bold">⁞</span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400 shrink-0" />
                </button>

                {activeLayoutMenu?.id === 'paragraphSpacing' && (
                  <div
                    style={getDropdownFixedStyle(activeLayoutMenu?.rect, 340)}
                    className="bg-white rounded-2xl shadow-2xl border border-slate-300 p-3.5 z-[150] text-xs max-h-[85vh] overflow-y-auto animate-in fade-in slide-in-from-top-1 text-right ring-1 ring-black/5"
                    dir="rtl"
                  >
                    <div className="font-bold text-slate-800 text-xs border-b pb-2 mb-2.5 flex items-center justify-between">
                      <span>تباعد الفقرات والمسافة البادئة:</span>
                      <span className="text-[10px] text-blue-600 font-normal">
                        قبل: {docState.paragraphSpacingBefore ?? 0}pt | بعد: {docState.paragraphSpacingAfter ?? 6}pt
                      </span>
                    </div>

                    <div className="space-y-3">
                      {/* Before */}
                      <div className="space-y-1">
                        <div className="text-[11px] font-bold text-slate-700">تباعد قبل الفقرة (Before):</div>
                        <div className="flex items-center gap-1.5" dir="ltr">
                          {[0, 4, 6, 8, 12, 18, 24].map((pt) => (
                            <button
                              key={pt}
                              onClick={() => onUpdateDoc({ paragraphSpacingBefore: pt })}
                              className={`flex-1 py-1 px-1 rounded-md font-bold text-[10px] border transition cursor-pointer ${
                                (docState.paragraphSpacingBefore ?? 0) === pt
                                  ? 'bg-blue-600 text-white border-blue-600 shadow-2xs'
                                  : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                              }`}
                            >
                              {pt}pt
                            </button>
                          ))}
                        </div>
                      </div>

                      {/* After */}
                      <div className="space-y-1">
                        <div className="text-[11px] font-bold text-slate-700">تباعد بعد الفقرة (After):</div>
                        <div className="flex items-center gap-1.5" dir="ltr">
                          {[0, 4, 6, 8, 12, 18, 24].map((pt) => (
                            <button
                              key={pt}
                              onClick={() => onUpdateDoc({ paragraphSpacingAfter: pt })}
                              className={`flex-1 py-1 px-1 rounded-md font-bold text-[10px] border transition cursor-pointer ${
                                (docState.paragraphSpacingAfter ?? 6) === pt
                                  ? 'bg-blue-600 text-white border-blue-600 shadow-2xs'
                                  : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                              }`}
                            >
                              {pt}pt
                            </button>
                          ))}
                        </div>
                      </div>

                      {/* First Line Indent */}
                      <div className="space-y-1">
                        <div className="text-[11px] font-bold text-slate-700">مسافة السطر الأول (First Line Indent):</div>
                        <div className="grid grid-cols-4 gap-1.5" dir="ltr">
                          {[
                            { val: 0, label: 'بلا (0)' },
                            { val: 0.5, label: '0.5 سم' },
                            { val: 1.0, label: '1.0 سم' },
                            { val: 1.27, label: '1.27 سم' },
                            { val: 1.5, label: '1.5 سم' },
                            { val: 2.0, label: '2.0 سم' },
                            { val: 2.5, label: '2.5 سم' },
                            { val: 3.0, label: '3.0 سم' },
                          ].map((item) => (
                            <button
                              key={item.val}
                              onClick={() => onUpdateDoc({ firstLineIndent: item.val })}
                              className={`py-1 px-2 rounded-md font-bold text-[10px] border transition cursor-pointer ${
                                (docState.firstLineIndent ?? 0) === item.val
                                  ? 'bg-blue-600 text-white border-blue-600 shadow-2xs'
                                  : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                              }`}
                            >
                              {item.label}
                            </button>
                          ))}
                        </div>
                      </div>

                      {/* Word Spacing */}
                      <div className="space-y-1">
                        <div className="text-[11px] font-bold text-slate-700">تباعد الكلمات (Word Spacing):</div>
                        <div className="flex items-center gap-1.5" dir="ltr">
                          {[0, 1, 2, 3, 4, 6].map((pt) => (
                            <button
                              key={pt}
                              onClick={() => onUpdateDoc({ wordSpacing: pt, wordSpacingUnit: 'pt' })}
                              className={`flex-1 py-1 px-1 rounded-md font-bold text-[10px] border transition cursor-pointer ${
                                (docState.wordSpacing ?? 0) === pt
                                  ? 'bg-blue-600 text-white border-blue-600 shadow-2xs'
                                  : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                              }`}
                            >
                              {pt === 0 ? 'عادي' : `${pt}pt`}
                            </button>
                          ))}
                        </div>
                      </div>
                    </div>
                  </div>
                )}
              </div>

              {/* Separator */}
              <div className="w-px h-6 bg-slate-300 mx-1 shrink-0" />

              {/* 7. Page Breaks & Section Breaks Dropdown */}
              <div className="relative">
                <button
                  onClick={(e) => toggleLayoutMenu('breaks', e)}
                  className={`flex items-center gap-1.5 px-2.5 h-[28px] border rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer ${
                    activeLayoutMenu?.id === 'breaks'
                      ? 'bg-indigo-50 border-indigo-400 text-indigo-900 shadow-2xs'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                  }`}
                  title="إدراج فواصل الصفحات والأقسام (Breaks)"
                >
                  <Scissors className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
                  <span>الفواصل</span>
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400 shrink-0" />
                </button>

                {activeLayoutMenu?.id === 'breaks' && (
                  <div
                    style={getDropdownFixedStyle(activeLayoutMenu?.rect, 320)}
                    className="bg-white rounded-2xl shadow-2xl border border-slate-300 p-2.5 z-[150] text-xs max-h-[85vh] overflow-y-auto space-y-1.5 animate-in fade-in slide-in-from-top-1 text-right ring-1 ring-black/5"
                    dir="rtl"
                  >
                    <div className="px-3 py-1.5 font-bold text-slate-800 text-xs border-b border-slate-100 flex items-center justify-between">
                      <span>فواصل الأقسام (Section Breaks):</span>
                    </div>

                    {/* Next Page Section Break */}
                    <button
                      onClick={() => {
                        const sectionBreakHtml = `
                          <div class="word-section-break my-5 py-2 border-y-2 border-dashed border-emerald-500 bg-emerald-50/90 rounded-lg text-center text-xs text-emerald-900 font-bold select-none no-print flex items-center justify-between px-3" contenteditable="false" data-section-break="true">
                            <span>📑 بداية قسم جديد</span>
                            <span class="bg-emerald-600 text-white px-2 py-0.5 rounded text-[9.5px] font-mono">=== فاصل قسم (الصفحة التالية) ===</span>
                            <span>قسم مستقل</span>
                          </div>
                          <div class="document-section-content" style="padding-top: 8px;" data-section-id="sec-${Date.now()}">
                            <p><br></p>
                          </div>
                        `;
                        onExecCommand('insertHTML', sectionBreakHtml);
                        setActiveLayoutMenu(null);
                      }}
                      className="w-full text-right p-2 rounded-xl border border-emerald-100 hover:bg-emerald-50/80 transition flex flex-col gap-0.5 cursor-pointer"
                    >
                      <div className="font-bold text-emerald-900 flex items-center justify-between">
                        <span className="flex items-center gap-1.5">
                          <Layers className="w-3.5 h-3.5 text-emerald-600" />
                          <span>فاصل قسم: الصفحة التالية (Next Page)</span>
                        </span>
                      </div>
                      <span className="text-[10px] text-slate-500">
                        بدء قسم جديد بترويسة وهوامش وتذييل مستقل في الصفحة التالية
                      </span>
                    </button>

                    {/* Continuous Section Break */}
                    <button
                      onClick={() => {
                        const sectionBreakHtml = `
                          <div class="word-section-break my-4 py-1.5 border-y border-dashed border-teal-500 bg-teal-50/90 rounded text-center text-xs text-teal-900 font-bold select-none no-print flex items-center justify-between px-3" contenteditable="false" data-section-break="continuous">
                            <span>📑 فاصل قسم مستمر</span>
                            <span class="bg-teal-600 text-white px-2 py-0.5 rounded text-[9px] font-mono">=== فاصل قسم (مستمر في نفس الصفحة) ===</span>
                          </div>
                          <div class="document-section-content" style="padding-top: 6px;" data-section-id="sec-${Date.now()}">
                            <p><br></p>
                          </div>
                        `;
                        onExecCommand('insertHTML', sectionBreakHtml);
                        setActiveLayoutMenu(null);
                      }}
                      className="w-full text-right p-2 rounded-xl border border-teal-100 hover:bg-teal-50/80 transition flex flex-col gap-0.5 cursor-pointer"
                    >
                      <div className="font-bold text-teal-900 flex items-center justify-between">
                        <span className="flex items-center gap-1.5">
                          <Layers className="w-3.5 h-3.5 text-teal-600" />
                          <span>فاصل قسم: مستمر (Continuous)</span>
                        </span>
                      </div>
                      <span className="text-[10px] text-slate-500">
                        بدء قسم جديد في نفس الصفحة (مثال لتغيير عدد الأعمدة)
                      </span>
                    </button>
                  </div>
                )}
              </div>

              {/* 8. Page Background Color Dropdown */}
              <div className="relative">
                <button
                  onClick={(e) => toggleLayoutMenu('pageColor', e)}
                  className={`flex items-center gap-1.5 px-2.5 h-[28px] border rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer ${
                    activeLayoutMenu?.id === 'pageColor'
                      ? 'bg-amber-50 border-amber-400 text-amber-900'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                  }`}
                  title="لون خلفية صفحة المستند (Page Color)"
                >
                  <Palette className="w-3.5 h-3.5 text-amber-500 shrink-0" />
                  <span>لون الورقة</span>
                  <div
                    className="w-3 h-3 rounded-full border border-slate-400 shadow-2xs"
                    style={{ backgroundColor: docState.pageBgColor || '#ffffff' }}
                  />
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400 shrink-0" />
                </button>

                {activeLayoutMenu?.id === 'pageColor' && (
                  <div
                    style={getDropdownFixedStyle(activeLayoutMenu?.rect, 290)}
                    className="bg-white/95 backdrop-blur-md rounded-2xl shadow-2xl border border-sky-200/90 p-3 z-[150] text-xs max-h-[80vh] overflow-y-auto animate-in fade-in slide-in-from-top-1 text-right ring-1 ring-black/5"
                    dir="rtl"
                  >
                    <PageBackgroundMenuContent
                      docState={docState}
                      onUpdateDoc={onUpdateDoc}
                      onOpenFillEffects={(tab) => {
                        setActiveLayoutMenu(null);
                        setFillEffectsTab(tab);
                        setShowFillEffectsModal(true);
                      }}
                      onClose={() => setActiveLayoutMenu(null)}
                    />
                  </div>
                )}
              </div>

              {/* 9. Watermark Dropdown */}
              <div className="relative">
                <button
                  onClick={(e) => toggleLayoutMenu('watermark', e)}
                  className={`flex items-center gap-1.5 px-2.5 h-[28px] border rounded-lg text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer ${
                    activeLayoutMenu?.id === 'watermark' || docState.watermarkText
                      ? 'bg-blue-50 border-blue-400 text-blue-900'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                  }`}
                  title="العلامة المائية للمستند (Watermark)"
                >
                  <FileText className="w-3.5 h-3.5 text-blue-500 shrink-0" />
                  <span>علامة مائية</span>
                  {docState.watermarkText && (
                    <span className="text-[9px] bg-blue-100 text-blue-800 px-1 py-0.2 rounded font-bold">
                      مفعلة
                    </span>
                  )}
                  <ChevronDown className="w-2.5 h-2.5 text-slate-400 shrink-0" />
                </button>

                {activeLayoutMenu?.id === 'watermark' && (
                  <div
                    style={getDropdownFixedStyle(activeLayoutMenu?.rect, 280)}
                    className="bg-white rounded-2xl shadow-2xl border border-slate-300 p-3 z-[150] text-xs space-y-2 animate-in fade-in slide-in-from-top-1 text-right ring-1 ring-black/5"
                    dir="rtl"
                  >
                    <div className="font-bold text-slate-800 text-xs border-b pb-1.5 flex items-center justify-between">
                      <span>العلامة المائية (Watermark):</span>
                      {docState.watermarkText && (
                        <button
                          onClick={() => {
                            onUpdateDoc({ watermarkText: undefined });
                            setActiveLayoutMenu(null);
                          }}
                          className="text-[10px] text-rose-600 hover:underline font-bold"
                        >
                          إزالة ✕
                        </button>
                      )}
                    </div>

                    <div className="space-y-1">
                      {['مسودة', 'سري للغاية', 'نموذج', 'عاجل', 'معتمد'].map((wText) => (
                        <button
                          key={wText}
                          onClick={() => {
                            onUpdateDoc({ watermarkText: wText });
                            setActiveLayoutMenu(null);
                          }}
                          className={`w-full text-right p-2 rounded-lg border text-xs flex items-center justify-between transition cursor-pointer ${
                            docState.watermarkText === wText
                              ? 'bg-blue-50 border-blue-400 text-blue-900 font-bold'
                              : 'border-slate-100 hover:bg-slate-50 text-slate-700'
                          }`}
                        >
                          <span>{wText}</span>
                          {docState.watermarkText === wText && <Check className="w-3.5 h-3.5 text-blue-600" />}
                        </button>
                      ))}
                    </div>

                    <div className="pt-2 border-t">
                      <span className="text-[11px] font-bold text-slate-700 block mb-1">نص مخصص:</span>
                      <div className="flex gap-1.5">
                        <input
                          type="text"
                          placeholder="اكتب العلامة المائية..."
                          defaultValue={docState.watermarkText || ''}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') {
                              onUpdateDoc({ watermarkText: (e.target as HTMLInputElement).value });
                              setActiveLayoutMenu(null);
                            }
                          }}
                          className="flex-1 bg-slate-50 border border-slate-300 rounded px-2 py-1 text-xs"
                        />
                        <button
                          onClick={(e) => {
                            const input = (e.currentTarget.previousElementSibling as HTMLInputElement);
                            if (input) {
                              onUpdateDoc({ watermarkText: input.value });
                              setActiveLayoutMenu(null);
                            }
                          }}
                          className="px-2.5 py-1 bg-blue-600 hover:bg-blue-500 text-white font-bold rounded text-xs transition cursor-pointer"
                        >
                          تطبيق
                        </button>
                      </div>
                    </div>
                  </div>
                )}
              </div>

              {/* 10. Comprehensive Page Setup & Print Preview Button */}
              <button
                onClick={onPrint}
                className="flex items-center gap-1.5 px-3.5 h-[28px] bg-gradient-to-r from-blue-700 via-indigo-600 to-blue-800 hover:from-blue-600 hover:to-indigo-500 text-white rounded-lg text-[11px] font-black shadow-md shadow-blue-950/30 transition active:scale-95 cursor-pointer ml-auto shrink-0"
                title="إعداد وتخطيط الصفحة والمعاينة الشاملة قبل الطباعة والتصدير"
              >
                <Printer className="w-3.5 h-3.5 shrink-0" />
                <span>إعداد الصفحة والطباعة 🖨️</span>
              </button>
            </div>
          )}

          {/* ================= DESIGN TAB (تصميم) ================= */}
          {activeTab === 'design' && (
            <div className="w-full flex items-center relative z-30">
              <DesignToolbar
                design={{
                  pageColor: docState.pageBgColor || '#ffffff',
                  watermark: docState.watermarkText || '',
                  fontFamily: docState.fontFamily || 'Amiri',
                  pageBorder:
                    docState.showBorders && docState.borderStyle !== 'none'
                      ? (docState.borderStyle || 'court')
                      : 'none',
                  themeColor: docState.themeColor || '#2563eb',
                }}
                docState={docState}
                onUpdateDoc={onUpdateDoc}
                onUpdatePageColor={(color) => {
                  const clean = color.replace('#', '');
                  let isDark = color.toLowerCase() === '#0f172a' || color.toLowerCase() === '#1e293b';
                  if (!isDark && (clean.length === 6 || clean.length === 3)) {
                    const full = clean.length === 3 ? clean.split('').map((c) => c + c).join('') : clean;
                    const r = parseInt(full.slice(0, 2), 16);
                    const g = parseInt(full.slice(2, 4), 16);
                    const b = parseInt(full.slice(4, 6), 16);
                    isDark = (0.299 * r + 0.587 * g + 0.114 * b) / 255 < 0.42;
                  }
                  const prevText = (docState.textColor || '').toLowerCase();
                  const nextTextColor = isDark
                    ? '#f8fafc'
                    : (prevText === '#f8fafc' || prevText === '#ffffff' ? '#0f172a' : docState.textColor);
                  onUpdateDoc({
                    pageBgColor: color,
                    pageBackground: {
                      mode: color.toLowerCase() === '#ffffff' ? 'none' : 'solid',
                      color,
                      opacity: 100,
                    },
                    ...(nextTextColor ? { textColor: nextTextColor } : {}),
                  });
                }}
                onUpdateWatermark={(text) => onUpdateDoc({ watermarkText: text })}
                onUpdateFontFamily={(font) => {
                  const editors = getAllDocEditors();
                  if (editors.length > 0) {
                    editors.forEach((ed) => {
                      ed.style.fontFamily = font;
                      ed.querySelectorAll('.court-memo-document').forEach((el) => {
                        (el as HTMLElement).style.fontFamily = font;
                      });
                    });
                    onUpdateDoc({ fontFamily: font, contentHtml: getFullDocHtml() });
                  } else {
                    onUpdateDoc({ fontFamily: font });
                  }
                }}
                onUpdateBorder={(borderInput) => {
                  const trimmed = (borderInput || '').trim();
                  if (!trimmed || trimmed === 'none') {
                    onUpdateDoc({
                      showBorders: false,
                      borderStyle: 'none',
                      pageBorderStyle: 'none',
                      pageBorderPreset: 'none',
                      pageBorderArt: 'none',
                    });
                    return;
                  }
                  const allSidesOn = { top: true, bottom: true, right: true, left: true };
                  if (trimmed.includes(' ')) {
                    const colorMatch = trimmed.match(/#[0-9a-fA-F]{3,8}/);
                    const widthMatch = trimmed.match(/(\d+(?:\.\d+)?)px/);
                    const isDashed = trimmed.toLowerCase().includes('dashed');
                    const parsedStyle = isDashed ? 'dashed' : 'single';
                    onUpdateDoc({
                      showBorders: true,
                      borderStyle: parsedStyle,
                      pageBorderStyle: parsedStyle,
                      pageBorderPreset: 'box',
                      pageBorderSides: allSidesOn,
                      pageBorderArt: 'none',
                      ...(colorMatch ? { borderColor: colorMatch[0], pageBorderColor: colorMatch[0] } : {}),
                      ...(widthMatch ? { borderWidth: Math.max(1, Number(widthMatch[1])) } : {}),
                    });
                    return;
                  }
                  const isArt = ['royal', 'islamic', 'andalous', 'diwani', 'certificate', 'gold'].includes(trimmed);
                  onUpdateDoc({
                    showBorders: true,
                    borderStyle: trimmed as any,
                    pageBorderStyle: trimmed as any,
                    pageBorderPreset: trimmed === 'shadow' ? 'shadow' : 'box',
                    pageBorderSides: allSidesOn,
                    pageBorderArt: isArt ? trimmed : 'none',
                  });
                }}
                onOpenBordersModal={() => {
                  closeAllDropdowns();
                  setBorderModalTab('borders');
                  setShowBorderMenu(true);
                }}
                onOpenPageLinesModal={() => {
                  closeAllDropdowns();
                  setBorderModalTab('lines');
                  setShowBorderMenu(true);
                }}
                onOpenFillEffects={(tab) => {
                  closeAllDropdowns();
                  setFillEffectsTab(tab);
                  setShowFillEffectsModal(true);
                }}
                onInsertOfficialStamp={handleInsertOfficialStamp}
                onPrint={onPrint}
              />
            </div>
          )}



          {/* ================= REFERENCES TAB (مراجع) - سطرين ================= */}
          {activeTab === 'references' && (
            <div className="ribbon-tab-content-group w-full">
              {/* السطر الأول: جدول المحتويات والعناوين */}
              <div className="ribbon-scroll-row">
                <div className="flex items-center bg-sky-50/80 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-1 shrink-0">
                  <button
                    type="button"
                    onClick={(e) => {
                      const next = !showTocDropdown;
                      setShowTocDropdown(next);
                      setTocAnchorRect(next ? e.currentTarget.getBoundingClientRect() : null);
                    }}
                    className={`flex items-center gap-1.5 px-2.5 h-full rounded-md text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer ${
                      showTocDropdown
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border border-amber-400'
                        : 'bg-sky-700 hover:bg-sky-800 text-white'
                    }`}
                    title="إدراج جدول محتويات تلقائي بناءً على عناوين المستند H1, H2, H3"
                  >
                    <BookOpen className="w-3.5 h-3.5" />
                    <span>جدول المحتويات</span>
                    <ChevronDown className="w-2.5 h-2.5" />
                  </button>

                  {showTocDropdown && tocAnchorRect && (
                    <div
                      className="fixed bg-white/92 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 p-3 z-[9999] w-72 text-right ring-1 ring-sky-950/5 space-y-2"
                      dir="rtl"
                      style={{
                        bottom: Math.max(48, window.innerHeight - tocAnchorRect.top + 6),
                        right: Math.max(8, Math.min(window.innerWidth - 296, window.innerWidth - tocAnchorRect.right)),
                      }}
                    >
                      <div className="text-xs font-bold text-slate-800 border-b border-sky-100 pb-1.5 flex items-center justify-between">
                        <span>أنماط جدول المحتويات التلقائي:</span>
                        <button
                          type="button"
                          onClick={() => {
                            setShowTocDropdown(false);
                            setTocAnchorRect(null);
                          }}
                          className="text-slate-400 hover:text-slate-600 cursor-pointer"
                        >
                          ✕
                        </button>
                      </div>

                      <button
                        type="button"
                        onClick={() => {
                          if (onInsertToc) onInsertToc('classic_dots');
                          else handleGenerateTableOfContents();
                          setShowTocDropdown(false);
                          setTocAnchorRect(null);
                        }}
                        className="w-full text-right p-2 rounded-xl hover:bg-amber-50 border border-slate-200 hover:border-amber-300 transition flex flex-col gap-0.5 cursor-pointer"
                      >
                        <div className="font-bold text-xs text-slate-900">جدول كلاسيكي بنقاط متصلة</div>
                        <div className="text-[10px] text-slate-500 font-mono">عنوان رئيسي 1 ................... 1</div>
                      </button>

                      <button
                        type="button"
                        onClick={() => {
                          if (onInsertToc) onInsertToc('modern_clean');
                          else handleGenerateTableOfContents();
                          setShowTocDropdown(false);
                          setTocAnchorRect(null);
                        }}
                        className="w-full text-right p-2 rounded-xl hover:bg-amber-50 border border-slate-200 hover:border-amber-300 transition flex flex-col gap-0.5 cursor-pointer"
                      >
                        <div className="font-bold text-xs text-slate-900">جدول عصري بخط رفيع</div>
                        <div className="text-[10px] text-slate-500 font-mono">عنوان رئيسي 1 _________________ 1</div>
                      </button>

                      <button
                        type="button"
                        onClick={() => {
                          if (onInsertToc) onInsertToc('formal_lines');
                          else handleGenerateTableOfContents();
                          setShowTocDropdown(false);
                          setTocAnchorRect(null);
                        }}
                        className="w-full text-right p-2 rounded-xl hover:bg-amber-50 border border-slate-200 hover:border-amber-300 transition flex flex-col gap-0.5 cursor-pointer"
                      >
                        <div className="font-bold text-xs text-slate-800">جدول رسمي للمذكرات والكتب</div>
                        <div className="text-[10px] text-slate-500 font-mono">عنوان رئيسي 1 ................... صفحة 1</div>
                      </button>
                    </div>
                  )}

                  <button
                    type="button"
                    onClick={() => (onUpdateToc ? onUpdateToc() : handleGenerateTableOfContents())}
                    className="flex items-center gap-1 px-2 h-full rounded-md text-[11px] font-semibold bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/70 transition active:scale-95 cursor-pointer"
                    title="تحديث جدول المحتويات وأرقام الصفحات بناءً على أحدث التعديلات"
                  >
                    <RotateCw className="w-3.5 h-3.5 text-sky-700" />
                    <span>تحديث الجدول</span>
                  </button>
                </div>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                <div className="flex items-center bg-sky-50/80 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-0.5 shrink-0">
                  <span className="text-[10.5px] font-bold text-slate-600 px-1.5 border-l border-sky-200/80">الفهرس:</span>
                  <button
                    type="button"
                    onClick={() => onExecCommand?.('formatBlock', '<h1>')}
                    className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 rounded-md font-semibold text-[11px] transition cursor-pointer"
                    title="تنسيق النص كعنوان مستوى 1 (H1)"
                  >
                    H1
                  </button>
                  <button
                    type="button"
                    onClick={() => onExecCommand?.('formatBlock', '<h2>')}
                    className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 rounded-md font-semibold text-[11px] transition cursor-pointer"
                    title="تنسيق النص كعنوان مستوى 2 (H2)"
                  >
                    H2
                  </button>
                  <button
                    type="button"
                    onClick={() => onExecCommand?.('formatBlock', '<h3>')}
                    className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 rounded-md font-semibold text-[11px] transition cursor-pointer"
                    title="تنسيق النص كعنوان مستوى 3 (H3)"
                  >
                    H3
                  </button>
                </div>
              </div>

              {/* السطر الثاني: الحواشي والاقتباسات والمصادر */}
              <div className="ribbon-scroll-row">
                <button
                  type="button"
                  onClick={handleInsertFootnote}
                  className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                  title="إدراج حاشية سفلية برقم تسلسلي"
                >
                  <Type className="w-3.5 h-3.5 text-sky-700" />
                  <span>حاشية سفلية [1]</span>
                </button>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                <div className="flex items-center gap-0.5 bg-sky-50/80 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs shrink-0">
                  <span className="text-[10.5px] font-bold text-slate-600 px-1.5 border-l border-sky-200/80">الاقتباس:</span>
                  {(['APA', 'MLA', 'Chicago', 'IEEE'] as const).map((style) => (
                    <button
                      key={style}
                      type="button"
                      onClick={() => setCitationStyle(style)}
                      className={`px-2 h-full rounded-md text-[10.5px] border transition cursor-pointer ${
                        citationStyle === style
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                          : 'bg-[#eef3f9] text-slate-700 border-transparent hover:bg-sky-100/80 font-semibold'
                      }`}
                    >
                      {style}
                    </button>
                  ))}
                </div>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                <button
                  type="button"
                  onClick={() => handleInsertCitation(citationStyle)}
                  className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                  title="إدراج اقتباس مرجعي وفق النمط المحدد"
                >
                  <Tag className="w-3.5 h-3.5 text-emerald-700" />
                  <span>اقتباس ({citationStyle})</span>
                </button>

                <button
                  type="button"
                  onClick={() => handleInsertBibliography(citationStyle)}
                  className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-amber-50 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                  title="توليد وإدراج قائمة المراجع والمصادر التلقائية"
                >
                  <BookOpen className="w-3.5 h-3.5 text-amber-600" />
                  <span>قائمة المراجع</span>
                </button>

                {onOpenWordExcelSync && (
                  <button
                    type="button"
                    onClick={onOpenWordExcelSync}
                    className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-emerald-50 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
                    title="ربط ومزامنة المستندات وإنشاء خلاصة بنود إكسل داخل وورد"
                  >
                    <ArrowLeftRight className="w-3.5 h-3.5 text-emerald-700" />
                    <span>مزامنة إكسل</span>
                  </button>
                )}
              </div>
            </div>
          )}

          {/* ================= REVIEW TAB (مراجعة) - سطرين عبر ReviewToolbar ================= */}
          {activeTab === 'review' && (
            <ReviewToolbar
              isActive={isSmartSpellActive}
              onToggle={() => toggleSmartSpellCheck((getLatestDocState ? getLatestDocState() : docState).contentHtml)}
              detectedErrors={smartDetectedErrors}
              onApplyCorrection={applySmartCorrection}
              onApplyAllCorrections={applyAllSmartCorrections}
              onOpenProofreader={onOpenProofreader}
              onOpenRevisionHistory={onOpenRevisionHistory}
              onAddComment={handleAddComment}
              isTrackChangesEnabled={isTrackChangesEnabled}
              onToggleTrackChanges={() => setIsTrackChangesEnabled(!isTrackChangesEnabled)}
              isDocumentProtected={isDocumentProtected}
              onApplyAiSuggestion={onApplyAiSuggestion}
              onToggleProtectDocument={() => {
                const next = !isDocumentProtected;
                setIsDocumentProtected(next);
                onUpdateDoc({ isReadOnly: next });
              }}
            />
          )}

          {/* ================= OPTIONS TAB (خيارات) - سطرين ================= */}
          {activeTab === 'options' && (
            <div className="ribbon-tab-content-group w-full">
              <div className="ribbon-scroll-row">
                <div className="flex items-center bg-sky-50/80 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-1 shrink-0">
                  <span className="text-[10.5px] font-bold text-slate-600 px-1.5 border-l border-sky-200/80">الحفظ التلقائي:</span>
                  <button
                    type="button"
                    onClick={() => setAutoSaveEnabled(!autoSaveEnabled)}
                    className={`px-2 h-full rounded-md text-[10.5px] border transition cursor-pointer ${
                      autoSaveEnabled
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                        : 'bg-[#eef3f9] text-slate-700 border-slate-300/70 font-semibold'
                    }`}
                  >
                    {autoSaveEnabled ? 'مفعل ✓' : 'معطل ✕'}
                  </button>
                  {autoSaveEnabled && (
                    <select
                      value={autoSaveInterval}
                      onChange={(e) => setAutoSaveInterval(Number(e.target.value))}
                      className="text-[10.5px] font-semibold bg-[#eef3f9] border border-slate-300/80 rounded-md px-1.5 h-full text-slate-800 outline-none cursor-pointer"
                    >
                      <option value={15}>كل 15 ثانية</option>
                      <option value={30}>كل 30 ثانية</option>
                      <option value={60}>كل دقيقة</option>
                    </select>
                  )}
                </div>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                <div className="flex items-center bg-sky-50/80 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-1 shrink-0">
                  <span className="text-[10.5px] font-bold text-slate-600 px-1.5 border-l border-sky-200/80">لغة التدقيق:</span>
                  <select
                    value={proofLanguage}
                    onChange={(e) => setProofLanguage(e.target.value)}
                    className="text-[10.5px] font-semibold bg-[#eef3f9] border border-slate-300/80 rounded-md px-1.5 h-full text-slate-800 outline-none cursor-pointer"
                  >
                    <option value="العربية (اليمن)">العربية (اليمن)</option>
                    <option value="العربية (السعودية)">العربية (السعودية)</option>
                    <option value="العربية (مصر)">العربية (مصر)</option>
                    <option value="العربية (الإمارات)">العربية (الإمارات)</option>
                    <option value="English (US)">English (US)</option>
                  </select>
                </div>
              </div>

              <div className="ribbon-scroll-row">
                {onOpenPermissionsModal && (
                  <button
                    type="button"
                    onClick={onOpenPermissionsModal}
                    className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs shrink-0 cursor-pointer transition"
                    title="تخصيص وإدارة أذونات التطبيق والنظام"
                  >
                    <ShieldCheck className="w-3.5 h-3.5 text-purple-700" />
                    <span>إدارة الأذونات والتخزين</span>
                  </button>
                )}

                <button
                  type="button"
                  onClick={() => setShowShortcutsGuideModal(true)}
                  className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] shadow-2xs shrink-0 cursor-pointer transition"
                  title="عرض دليل اختصارات لوحة المفاتيح"
                >
                  <Info className="w-3.5 h-3.5 text-sky-700" />
                  <span>دليل الاختصارات</span>
                </button>
              </div>
            </div>
          )}

          {/* ================= VIEW TAB (عرض) - سطرين ================= */}
          {activeTab === 'view' && (
            <div className="ribbon-tab-content-group w-full">
              {/* السطر الأول: أوضاع العرض والتكبير */}
              <div className="ribbon-scroll-row">
                <button
                  type="button"
                  onClick={onPrint}
                  className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg text-[11px] font-semibold shadow-2xs shrink-0 cursor-pointer transition"
                >
                  <Printer className="w-3.5 h-3.5 text-sky-700" />
                  <span>معاينة الطباعة A4</span>
                </button>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                {/* مفتاح تبديل وضع «التدفق المستمر» لدمج كافة صفحات المستند في حاوية واحدة بدون فواصل */}
                <button
                  type="button"
                  role="switch"
                  aria-checked={docState.viewLayoutMode === 'continuous' || docState.showPageBreaks === false}
                  onClick={() => {
                    const isContinuous = docState.viewLayoutMode === 'continuous' || docState.showPageBreaks === false;
                    if (!isContinuous) {
                      const mergedHtml = mergeLinkedFlowHtml((getLatestDocState ? getLatestDocState() : docState).contentHtml || '');
                      onUpdateDoc({
                        viewLayoutMode: 'continuous',
                        showPageBreaks: false,
                        contentHtml: mergedHtml,
                        isReadingMode: false,
                      });
                    } else {
                      onUpdateDoc({
                        viewLayoutMode: 'paginated',
                        showPageBreaks: true,
                        isReadingMode: false,
                      });
                    }
                  }}
                  className={`flex items-center gap-1.5 px-2.5 h-[28px] rounded-lg text-[11px] border transition shrink-0 cursor-pointer shadow-2xs ${
                    docState.viewLayoutMode === 'continuous' || docState.showPageBreaks === false
                      ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                      : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
                  }`}
                  title="تفعيل وضع «التدفق المستمر» لدمج كافة صفحات المستند في حاوية واحدة قابلة للتمرير بدون فواصل صفحات"
                >
                  <ScrollText className="w-3.5 h-3.5" />
                  <span className={`w-5 h-3 rounded-full relative transition-colors shrink-0 ${
                    docState.viewLayoutMode === 'continuous' || docState.showPageBreaks === false ? 'bg-amber-600' : 'bg-slate-300'
                  }`}>
                    <span className={`absolute top-0.5 w-2 h-2 rounded-full bg-white shadow-2xs transition-all ${
                      docState.viewLayoutMode === 'continuous' || docState.showPageBreaks === false ? 'left-0.5' : 'right-0.5'
                    }`} />
                  </span>
                  <span>التدفق المستمر: {docState.viewLayoutMode === 'continuous' || docState.showPageBreaks === false ? 'مفعل' : 'معطل'}</span>
                </button>

                <button
                  type="button"
                  onClick={() => onUpdateDoc({ showRuler: !docState.showRuler })}
                  className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg text-[11px] border transition shrink-0 cursor-pointer shadow-2xs ${
                    docState.showRuler
                      ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                      : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
                  }`}
                >
                  <Sliders className="w-3.5 h-3.5" />
                  <span>المسطرة {docState.showRuler ? 'مفعلة ✓' : 'معطلة'}</span>
                </button>

                <button
                  type="button"
                  onClick={() => onUpdateDoc({ showMarginGuides: !(docState.showMarginGuides === true) })}
                  className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg text-[11px] border transition shrink-0 cursor-pointer shadow-2xs ${
                    docState.showMarginGuides === true
                      ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                      : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
                  }`}
                  title="إظهار أو إخفاء حدود الطباعة المتقطعة على الصفحة"
                >
                  {docState.showMarginGuides === true ? (
                    <Eye className="w-3.5 h-3.5 text-amber-800" />
                  ) : (
                    <EyeOff className="w-3.5 h-3.5 text-slate-500" />
                  )}
                  <span>حدود الطباعة {docState.showMarginGuides === true ? 'ظاهرة ✓' : 'مخفية'}</span>
                </button>

                <button
                  type="button"
                  onClick={() => onUpdateDoc({ isReadingMode: !docState.isReadingMode })}
                  className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg text-[11px] border transition shrink-0 cursor-pointer shadow-2xs ${
                    docState.isReadingMode
                      ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                      : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
                  }`}
                >
                  <BookOpen className="w-3.5 h-3.5" />
                  <span>وضع القراءة</span>
                </button>

                <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

                <div className="flex items-center bg-[#eef3f9] border border-slate-300/80 rounded-lg h-[28px] shadow-2xs shrink-0 overflow-hidden">
                  <button
                    type="button"
                    onClick={() => onUpdateDoc({ zoom: Math.max(docState.zoom - 10, 40) })}
                    className="px-2 h-full hover:bg-sky-100/80 text-slate-800 cursor-pointer transition"
                    title="تصغير"
                  >
                    <Minus className="w-3.5 h-3.5" />
                  </button>
                  <span className="px-2 text-[11px] font-bold text-slate-800 min-w-[42px] text-center border-x border-slate-300/60">
                    {docState.zoom}%
                  </span>
                  <button
                    type="button"
                    onClick={() => onUpdateDoc({ zoom: Math.min(docState.zoom + 10, 200) })}
                    className="px-2 h-full hover:bg-sky-100/80 text-slate-800 cursor-pointer transition"
                    title="تكبير"
                  >
                    <Plus className="w-3.5 h-3.5" />
                  </button>
                </div>

                <button
                  type="button"
                  onClick={() => window.dispatchEvent(new CustomEvent('word-fit-width'))}
                  className="px-2.5 h-[28px] rounded-lg text-[11px] bg-[#eef3f9] text-slate-800 border border-slate-300/80 hover:bg-sky-100/80 font-semibold transition shrink-0 cursor-pointer shadow-2xs"
                  title="ملاءمة العرض تلقائياً لحاوية الشاشة دون تغيير أبعاد A4 المرجعية"
                >
                  ملاءمة العرض
                </button>
              </div>

              {/* السطر الثاني: التحكم في الرأس والتذييل */}
              <div className="ribbon-scroll-row">
                <div className="flex items-center bg-sky-50/80 border border-sky-200/85 rounded-lg h-[28px] p-0.5 shadow-2xs gap-1 shrink-0">
                  <span className="text-[10.5px] font-bold text-slate-600 px-1.5 border-l border-sky-200/80">الرأس والتذييل:</span>
                  <button
                    type="button"
                    onClick={() => onUpdateDoc({ showHeader: !(docState.showHeader !== false) })}
                    className={`flex items-center gap-1 px-2 h-full rounded-md text-[10.5px] border transition cursor-pointer ${
                      docState.showHeader !== false
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                        : 'bg-[#eef3f9] text-rose-700 border-slate-300/70 hover:bg-rose-50 font-semibold'
                    }`}
                    title={docState.showHeader !== false ? 'إخفاء رأس الصفحة' : 'إظهار رأس الصفحة'}
                  >
                    {docState.showHeader !== false ? <Eye className="w-3.5 h-3.5 text-amber-800" /> : <EyeOff className="w-3.5 h-3.5 text-rose-500" />}
                    <span>الرأس: {docState.showHeader !== false ? 'ظاهر' : 'مخفي'}</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onUpdateDoc({ showFooter: !(docState.showFooter !== false) })}
                    className={`flex items-center gap-1 px-2 h-full rounded-md text-[10.5px] border transition cursor-pointer ${
                      docState.showFooter !== false
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                        : 'bg-[#eef3f9] text-rose-700 border-slate-300/70 hover:bg-rose-50 font-semibold'
                    }`}
                    title={docState.showFooter !== false ? 'إخفاء تذييل الصفحة' : 'إظهار تذييل الصفحة'}
                  >
                    {docState.showFooter !== false ? <Eye className="w-3.5 h-3.5 text-amber-800" /> : <EyeOff className="w-3.5 h-3.5 text-rose-500" />}
                    <span>التذييل: {docState.showFooter !== false ? 'ظاهر' : 'مخفي'}</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => {
                      const hideBoth = docState.showHeader !== false || docState.showFooter !== false;
                      onUpdateDoc({
                        showHeader: !hideBoth,
                        showFooter: !hideBoth,
                      });
                    }}
                    className="px-2 h-full bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border border-slate-300/70 rounded-md text-[10.5px] font-semibold cursor-pointer transition"
                    title="إخفاء أو إظهار الرأس والتذييل دفعة واحدة"
                  >
                    {docState.showHeader === false && docState.showFooter === false ? 'إظهار الكل' : 'إخفاء الكل'}
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Find and Replace Modal */}
      {showFindModal && (
        <div role="dialog" data-modal="true" className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl shadow-2xl border border-slate-200 p-4 w-[430px] max-w-[95vw] space-y-3" dir="rtl">
            <div className="flex justify-between items-center border-b pb-2">
              <h3 className="font-bold text-sm text-slate-800">البحث والاستبدال في المستند</h3>
              <button onClick={() => setShowFindModal(false)} className="text-slate-400 hover:text-slate-600 cursor-pointer">✕</button>
            </div>

            <div>
              <div className="flex items-center justify-between mb-1">
                <label className="text-xs text-slate-600 font-semibold">البحث عن (يدعم ^w للمسافات الزائدة):</label>
                <button
                  type="button"
                  onClick={() => {
                    setSearchQuery((prev) => (prev.includes('^w') ? prev : `${prev}^w`));
                  }}
                  className="px-2 py-0.5 rounded bg-sky-50 hover:bg-sky-100 text-sky-800 border border-sky-200 text-[10.5px] font-bold cursor-pointer"
                  title="إدراج الرمز ^w لمطابقة المسافات المتكررة وعلامات الجدولة"
                >
                  + رمز المسافات ^w
                </button>
              </div>
              <input
                type="text"
                autoFocus
                inputMode="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    handleFindReplace();
                  }
                }}
                placeholder="أدخل النص أو ^w ..."
                className="w-full border border-slate-300 rounded-lg px-3 py-1.5 text-xs focus:outline-blue-500"
              />
            </div>

            <div>
              <label className="block text-xs text-slate-600 font-semibold mb-1">استبدال بـ (اتركه فارغاً للحذف):</label>
              <input
                type="text"
                value={replaceQuery}
                onChange={(e) => setReplaceQuery(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    handleFindReplace();
                  }
                }}
                placeholder="النص البديل الجديد أو مسافة واحدة..."
                className="w-full border border-slate-300 rounded-lg px-3 py-1.5 text-xs focus:outline-blue-500"
              />
            </div>

            <div className="bg-slate-50 border border-slate-200 rounded-lg p-2 space-y-1.5">
              <div className="flex items-center justify-between text-[11px]">
                <span className="font-bold text-slate-700">نطاق التطبيق:</span>
                <div className="flex items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => setFindScope('auto')}
                    className={`px-2 py-0.5 rounded text-[10.5px] font-bold border cursor-pointer ${
                      findScope === 'auto'
                        ? 'bg-blue-600 text-white border-blue-600'
                        : 'bg-white text-slate-700 border-slate-300'
                    }`}
                  >
                    {findHasSavedSelection || hasActiveWordTextSelection(findSelectionSnapshotRef.current)
                      ? 'النص المحدد ✓'
                      : 'تلقائي (كامل المستند)'}
                  </button>
                  <button
                    type="button"
                    onClick={() => setFindScope('document')}
                    className={`px-2 py-0.5 rounded text-[10.5px] font-bold border cursor-pointer ${
                      findScope === 'document'
                        ? 'bg-blue-600 text-white border-blue-600'
                        : 'bg-white text-slate-700 border-slate-300'
                    }`}
                  >
                    كامل المستند
                  </button>
                </div>
              </div>

              <div className="pt-1.5 border-t border-slate-200/80 space-y-1">
                <div className="text-[11px] font-bold text-slate-700">أدوات حذف المسافات الزائدة السريعة:</div>
                <div className="grid grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    onClick={() => handleFindModalSpaceCleanup('normalize')}
                    className="px-2 py-1.5 rounded-lg bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 text-emerald-900 text-[11px] font-bold cursor-pointer text-center"
                  >
                    توحيد المسافات (موصى به)
                  </button>
                  <button
                    type="button"
                    onClick={() => handleFindModalSpaceCleanup('stripAll')}
                    className="px-2 py-1.5 rounded-lg bg-rose-50 hover:bg-rose-100 border border-rose-200 text-rose-900 text-[11px] font-bold cursor-pointer text-center"
                  >
                    حذف المسافات بالكامل (^w)
                  </button>
                </div>
              </div>
            </div>

            {findStatusMsg && (
              <div className="text-[11px] font-bold text-sky-900 bg-sky-50 border border-sky-200 rounded-lg px-2.5 py-1.5 text-center">
                {findStatusMsg}
              </div>
            )}

            <div className="flex justify-end gap-2 pt-2 border-t">
              <button
                onClick={() => setShowFindModal(false)}
                className="px-3 py-1.5 rounded-lg border border-slate-300 text-xs font-semibold hover:bg-slate-100 cursor-pointer"
              >
                إغلاق
              </button>
              <button
                onClick={handleFindReplace}
                className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold cursor-pointer"
              >
                استبدال الكل
              </button>
            </div>
          </div>
        </div>
      )}



      {/* Save Style Modal */}
      {showSaveStyleModal && (
        <div role="dialog" data-modal="true" className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 p-5 w-[460px] space-y-4 animate-in fade-in zoom-in-95" dir="rtl">
            <div className="flex justify-between items-center border-b pb-2.5">
              <div className="flex items-center gap-2">
                <BookmarkPlus className="w-5 h-5 text-purple-600" />
                <h3 className="font-bold text-sm text-slate-800">حفظ النمط الحالي في معرض الأنماط السريعة</h3>
              </div>
              <button 
                onClick={() => setShowSaveStyleModal(false)} 
                className="text-slate-400 hover:text-slate-600 w-6 h-6 rounded flex items-center justify-center hover:bg-slate-100"
              >
                ✕
              </button>
            </div>

            <p className="text-xs text-slate-500 leading-relaxed">
              قم بتسمية النمط الجديد ليتم إضافته إلى شريط الأنماط السريعة للوصول السريع وتطبيقه على أي فقرة بنقرة واحدة:
            </p>

            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">اسم النمط الجديد:</label>
              <input
                type="text"
                value={newStyleName}
                onChange={(e) => setNewStyleName(e.target.value)}
                placeholder="مثال: عنوان رئيسي مخصص، ملاحظة هامة..."
                className="w-full bg-slate-50 border border-slate-300 rounded-xl px-3 py-2 text-xs font-bold text-slate-800 focus:bg-white focus:ring-2 focus:ring-purple-500 outline-none"
                autoFocus
                onKeyDown={(e) => {
                  if (e.key === 'Enter') handleSaveCurrentStyle();
                }}
              />
            </div>

            {/* Captured Style Attributes Overview */}
            <div className="bg-slate-50 p-3 rounded-xl border border-slate-200 space-y-2 text-xs">
              <span className="font-bold text-slate-700 block text-[11px]">خصائص التنسيق الحالية المحفوظة:</span>
              <div className="grid grid-cols-2 gap-2 text-[11px]">
                <div className="flex items-center gap-1.5 text-slate-600">
                  <span className="font-semibold">نوع الخط:</span>
                  <span className="font-bold text-purple-900 truncate">{docState.fontFamily}</span>
                </div>
                <div className="flex items-center gap-1.5 text-slate-600">
                  <span className="font-semibold">الحجم:</span>
                  <span className="font-bold text-purple-900">{docState.fontSize || 14} pt</span>
                </div>
                <div className="flex items-center gap-1.5 text-slate-600">
                  <span className="font-semibold">لون النص:</span>
                  <div className="w-3.5 h-3.5 rounded-full border border-slate-300 shadow-2xs" style={{ backgroundColor: docState.textColor || '#000000' }} />
                  <span className="font-mono text-[10px]">{docState.textColor || '#000000'}</span>
                </div>
                <div className="flex items-center gap-1.5 text-slate-600">
                  <span className="font-semibold">لون الخلفية:</span>
                  <div className="w-3.5 h-3.5 rounded border border-slate-300 shadow-2xs" style={{ backgroundColor: docState.paragraphBgColor || 'transparent' }} />
                  <span className="text-[10px]">{docState.paragraphBgColor && docState.paragraphBgColor !== 'transparent' ? docState.paragraphBgColor : 'بدون'}</span>
                </div>
              </div>
            </div>

            {/* Live Preview Box */}
            <div>
              <span className="block text-[11px] font-bold text-slate-600 mb-1">معاينة شكل النمط:</span>
              <div 
                className="p-3 rounded-xl border border-dashed border-purple-300 bg-white text-center shadow-inner"
                style={{
                  fontFamily: docState.fontFamily,
                  fontSize: `${Math.min(20, Math.max(12, docState.fontSize || 14))}px`,
                  fontWeight: docState.isBold ? 'bold' : 'normal',
                  color: docState.textColor || '#000000',
                  backgroundColor: docState.paragraphBgColor && docState.paragraphBgColor !== 'transparent' ? docState.paragraphBgColor : '#fdf4ff',
                }}
              >
                بسم الله الرحمن الرحيم - معاينة شكل النمط الجديد
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-2 border-t">
              <button
                onClick={() => setShowSaveStyleModal(false)}
                className="px-4 py-2 rounded-xl border border-slate-300 text-xs font-semibold hover:bg-slate-100 transition"
              >
                إلغاء
              </button>
              <button
                onClick={handleSaveCurrentStyle}
                className="px-5 py-2 rounded-xl bg-purple-600 hover:bg-purple-700 text-white text-xs font-bold transition shadow-sm flex items-center gap-1.5"
              >
                <BookmarkPlus className="w-3.5 h-3.5" />
                <span>حفظ وإضافة إلى الشريط</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Custom Margins Modal */}
      {showCustomMarginsModal && (
        <div role="dialog" data-modal="true" className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 p-5 w-[460px] space-y-4 animate-in fade-in zoom-in-95" dir="rtl">
            <div className="flex justify-between items-center border-b pb-2.5">
              <div className="flex items-center gap-2">
                <SlidersHorizontal className="w-4 h-4 text-blue-600" />
                <h3 className="font-bold text-sm text-slate-800">إعداد الهوامش المخصصة للمستند</h3>
              </div>
              <button 
                onClick={() => setShowCustomMarginsModal(false)} 
                className="text-slate-400 hover:text-slate-600 w-6 h-6 rounded flex items-center justify-center hover:bg-slate-100"
              >
                ✕
              </button>
            </div>

            <p className="text-xs text-slate-500 leading-relaxed">
              قم بضبط مسافات الهوامش الأربعة بالسنتمتر بدقة. القيمة الافتراضية القياسية هي 0.5 سم ويمكنك ضبطها من 0.0 سم فما فوق:
            </p>

            {/* Inputs Grid */}
            <div className="grid grid-cols-2 gap-3 bg-slate-50 p-3.5 rounded-xl border border-slate-200">
              {([
                { key: 'top', label: 'الهامش العلوي (Top):' },
                { key: 'bottom', label: 'الهامش السفلي (Bottom):' },
                { key: 'right', label: 'الهامش الأيمن (Right):' },
                { key: 'left', label: 'الهامش الأيسر (Left):' },
              ] as const).map((item) => (
                <div key={item.key}>
                  <label className="block text-[11px] font-bold text-slate-700 mb-1">{item.label}</label>
                  <div className="flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() =>
                        setCustomMargins((prev) => ({
                          ...prev,
                          [item.key]: Math.max(0, Math.round(((Number(prev[item.key]) || 0) - 0.1) * 10) / 10),
                        }))
                      }
                      className="w-7 h-7 flex items-center justify-center bg-white border border-slate-300 rounded-lg hover:bg-slate-100 text-slate-700 font-bold cursor-pointer"
                    >
                      -
                    </button>
                    <input
                      type="number"
                      step="0.1"
                      min="0"
                      max="10"
                      value={customMargins[item.key]}
                      onChange={(e) => {
                        const parsed = parseFloat(e.target.value);
                        setCustomMargins({
                          ...customMargins,
                          [item.key]: Number.isFinite(parsed) ? Math.max(0, parsed) : 0,
                        });
                      }}
                      className="w-full bg-white border border-slate-300 rounded-lg px-2 py-1 text-xs font-bold text-slate-800 text-center focus:ring-2 focus:ring-blue-500 outline-none"
                    />
                    <button
                      type="button"
                      onClick={() =>
                        setCustomMargins((prev) => ({
                          ...prev,
                          [item.key]: Math.min(10, Math.round(((Number(prev[item.key]) || 0) + 0.1) * 10) / 10),
                        }))
                      }
                      className="w-7 h-7 flex items-center justify-center bg-white border border-slate-300 rounded-lg hover:bg-slate-100 text-slate-700 font-bold cursor-pointer"
                    >
                      +
                    </button>
                  </div>
                </div>
              ))}
            </div>

            {/* Quick Presets */}
            <div className="flex items-center gap-1.5 flex-wrap">
              <span className="text-[11px] font-bold text-slate-500">نماذج جاهزة:</span>
              <button
                type="button"
                onClick={() => setCustomMargins({ top: 0.5, bottom: 0.5, left: 0.5, right: 0.5 })}
                className="px-2 py-0.5 bg-emerald-100 hover:bg-emerald-200 text-emerald-800 rounded text-[10px] font-bold transition border border-emerald-300"
              >
                قياسي افتراضي (0.5 سم) ★
              </button>
              <button
                type="button"
                onClick={() => setCustomMargins({ top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 })}
                className="px-2 py-0.5 bg-blue-50 hover:bg-blue-100 text-blue-800 rounded text-[10px] font-bold transition border border-blue-200"
              >
                الحد الأدنى (0.2 سم)
              </button>
              <button
                type="button"
                onClick={() => setCustomMargins({ top: 1.27, bottom: 1.27, left: 1.27, right: 1.27 })}
                className="px-2 py-0.5 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-[10px] font-bold transition"
              >
                مكثف (1.27)
              </button>
              <button
                type="button"
                onClick={() => setCustomMargins({ top: 2.54, bottom: 2.54, left: 2.54, right: 2.54 })}
                className="px-2 py-0.5 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-[10px] font-bold transition"
              >
                كلاسيكي (2.54)
              </button>
              <button
                type="button"
                onClick={() => setCustomMargins({ top: 3.0, bottom: 3.0, left: 2.0, right: 2.0 })}
                className="px-2 py-0.5 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-[10px] font-bold transition"
              >
                ترويسة رسمية (3 سم)
              </button>
            </div>

            {/* Footer Buttons */}
            <div className="flex justify-end gap-2 pt-3 border-t">
              <button
                type="button"
                onClick={() => setShowCustomMarginsModal(false)}
                className="px-4 py-1.5 rounded-lg border border-slate-300 text-xs font-semibold text-slate-700 hover:bg-slate-100 transition"
              >
                إلغاء
              </button>
              <button
                type="button"
                onClick={() => {
                  const cleanVal = (v: unknown) => {
                    const n = Number(v);
                    return Number.isFinite(n) ? Math.max(0.0, Math.min(10, Math.round(n * 100) / 100)) : 0.5;
                  };
                  const sanitized = {
                    top: cleanVal(customMargins.top),
                    bottom: cleanVal(customMargins.bottom),
                    left: cleanVal(customMargins.left),
                    right: cleanVal(customMargins.right),
                  };
                  onUpdateDoc({
                    margins: 'custom',
                    customMargins: sanitized,
                    marginTopBottom: undefined,
                    marginLeftRight: undefined,
                  });
                  triggerMarginsReflow();
                  setShowCustomMarginsModal(false);
                }}
                className="px-5 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold shadow-md transition"
              >
                تطبيق الهوامش المخصصة ✓
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Comprehensive All Paper Sizes Modal (A0-A6 & B0-B5 & US Standards) */}
      {showAllPaperSizesModal && (
        <div role="dialog" data-modal="true" className="fixed inset-0 z-[120] bg-black/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl shadow-2xl max-w-2xl w-full p-5 space-y-4 animate-in fade-in zoom-in-95 border border-slate-300 max-h-[90vh] flex flex-col" dir="rtl">
            <div className="flex items-center justify-between border-b pb-3 shrink-0">
              <div className="flex items-center gap-2">
                <FileText className="w-5 h-5 text-blue-600" />
                <h3 className="font-black text-slate-900 text-base">دليل أحجام ومقاسات الورق العالمية (Paper Sizes)</h3>
              </div>
              <button
                onClick={() => setShowAllPaperSizesModal(false)}
                className="text-slate-400 hover:text-slate-600 text-lg font-bold p-1 rounded-lg hover:bg-slate-100 transition"
              >
                ✕
              </button>
            </div>

            <div className="overflow-y-auto space-y-4 pr-1 flex-1">
              {/* Category 1: A-Series */}
              <div>
                <div className="font-bold text-xs text-blue-800 bg-blue-50/70 px-3 py-1.5 rounded-lg mb-2 flex items-center justify-between">
                  <span>سلسلة A العالمية (ISO 216 A-Series)</span>
                  <span className="text-[10px] text-blue-600 font-normal">الأكثر استخداماً للمستندات والخطابات والطباعة</span>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  {[
                    { id: 'A4', name: 'A4 (210 × 297 مم)', desc: 'الحجم العادي القياسي للمستندات والفواتير والتقارير اليومية' },
                    { id: 'A3', name: 'A3 (297 × 420 مم)', desc: 'يُستخدم للمخططات والجداول العريضة واللوحات الهندسية' },
                    { id: 'A5', name: 'A5 (148 × 210 مم)', desc: 'يُستخدم للكتيبات والدفاتر الصغيرة وكتب الجيب' },
                    { id: 'A6', name: 'A6 (105 × 148 مم)', desc: 'يُستخدم للبطاقات البريدية والملاحظات السريعة' },
                    { id: 'A2', name: 'A2 (420 × 594 مم)', desc: 'يُستخدم للبوسترات والرسومات والتقاويم الجدارية' },
                    { id: 'A1', name: 'A1 (594 × 841 مم)', desc: 'خرائط ومشاريع هندسية وتصاميم معمارية كبرى' },
                    { id: 'A0', name: 'A0 (841 × 1189 مم)', desc: 'أكبر أحجام السلسلة، للوحات الإعلانية والخرائط الكبرى' },
                  ].map((p) => {
                    const isCurrent = docState.paperSize === p.id;
                    return (
                      <button
                        key={p.id}
                        onClick={() => {
                          onUpdateDoc({ paperSize: p.id as any });
                          setShowAllPaperSizesModal(false);
                        }}
                        className={`text-right p-2.5 rounded-xl border transition flex items-start justify-between ${
                          isCurrent
                            ? 'bg-blue-600 text-white border-blue-600 shadow-md'
                            : 'bg-slate-50/70 hover:bg-blue-50/50 border-slate-200 text-slate-800'
                        }`}
                      >
                        <div>
                          <div className="font-bold text-xs">{p.name}</div>
                          <div className={`text-[10px] mt-0.5 ${isCurrent ? 'text-blue-100' : 'text-slate-500'}`}>
                            {p.desc}
                          </div>
                        </div>
                        {isCurrent && <Check className="w-4 h-4 text-white shrink-0 mt-0.5" />}
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Category 2: B-Series */}
              <div>
                <div className="font-bold text-xs text-emerald-800 bg-emerald-50/70 px-3 py-1.5 rounded-lg mb-2 flex items-center justify-between">
                  <span>سلسلة B للمطابع ودور النشر (ISO 216 B-Series)</span>
                  <span className="text-[10px] text-emerald-600 font-normal">المقاسات المتوسطة للمجلات والكتب والملصقات</span>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  {[
                    { id: 'B5', name: 'B5 (176 × 250 مم)', desc: 'يُستخدم للكتب الجامعية والمذكرات والكتيبات الأكاديمية' },
                    { id: 'B4', name: 'B4 (250 × 353 مم)', desc: 'يُستخدم للمجلات الكبيرة والصحف الإقليمية وقوائم الطعام' },
                    { id: 'B3', name: 'B3 (353 × 500 مم)', desc: 'يُستخدم للمطبوعات الفنية والرسوم التوضيحية' },
                    { id: 'B2', name: 'B2 (500 × 707 مم)', desc: 'يُستخدم للملصقات الجدارية ولوحات العرض' },
                    { id: 'B1', name: 'B1 (707 × 1000 مم)', desc: 'خرائط جغرافية تفصيلية وبوسترات المعارض' },
                    { id: 'B0', name: 'B0 (1000 × 1414 مم)', desc: 'ملصقات تجارية وإعلانات الطرق الضخمة' },
                  ].map((p) => {
                    const isCurrent = docState.paperSize === p.id;
                    return (
                      <button
                        key={p.id}
                        onClick={() => {
                          onUpdateDoc({ paperSize: p.id as any });
                          setShowAllPaperSizesModal(false);
                        }}
                        className={`text-right p-2.5 rounded-xl border transition flex items-start justify-between ${
                          isCurrent
                            ? 'bg-emerald-600 text-white border-emerald-600 shadow-md'
                            : 'bg-slate-50/70 hover:bg-emerald-50/50 border-slate-200 text-slate-800'
                        }`}
                      >
                        <div>
                          <div className="font-bold text-xs">{p.name}</div>
                          <div className={`text-[10px] mt-0.5 ${isCurrent ? 'text-emerald-100' : 'text-slate-500'}`}>
                            {p.desc}
                          </div>
                        </div>
                        {isCurrent && <Check className="w-4 h-4 text-white shrink-0 mt-0.5" />}
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Category 3: North American Standards */}
              <div>
                <div className="font-bold text-xs text-amber-800 bg-amber-50/70 px-3 py-1.5 rounded-lg mb-2 flex items-center justify-between">
                  <span>المقاسات الأمريكية والقانونية (US Standards)</span>
                  <span className="text-[10px] text-amber-600 font-normal">المستندات القانونية والعقود الرسمية</span>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                  {[
                    { id: 'Letter', name: 'Letter (216 × 279 مم)', desc: 'شائع جداً في طابعات أمريكا الشمالية' },
                    { id: 'Legal', name: 'Legal (216 × 356 مم)', desc: 'للعقود والوثائق القضائية والمحاكم' },
                    { id: 'Executive', name: 'Executive (184 × 267 مم)', desc: 'تقارير تنفيذية ومذكرات مجالس الإدارة' },
                  ].map((p) => {
                    const isCurrent = docState.paperSize === p.id;
                    return (
                      <button
                        key={p.id}
                        onClick={() => {
                          onUpdateDoc({ paperSize: p.id as any });
                          setShowAllPaperSizesModal(false);
                        }}
                        className={`text-right p-2.5 rounded-xl border transition flex flex-col justify-between ${
                          isCurrent
                            ? 'bg-amber-600 text-white border-amber-600 shadow-md'
                            : 'bg-slate-50/70 hover:bg-amber-50/50 border-slate-200 text-slate-800'
                        }`}
                      >
                        <div className="flex items-center justify-between w-full">
                          <span className="font-bold text-xs">{p.name}</span>
                          {isCurrent && <Check className="w-3.5 h-3.5 text-white shrink-0" />}
                        </div>
                        <div className={`text-[10px] mt-1 ${isCurrent ? 'text-amber-100' : 'text-slate-500'}`}>
                          {p.desc}
                        </div>
                      </button>
                    );
                  })}
                </div>
              </div>
            </div>

            <div className="flex justify-between items-center pt-3 border-t shrink-0">
              <span className="text-xs text-slate-500">
                المقاس المختار حالياً: <span className="font-bold text-blue-600">{docState.paperSize}</span>
              </span>
              <button
                onClick={() => setShowAllPaperSizesModal(false)}
                className="px-5 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold transition"
              >
                إغلاق
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Arabic Calligraphy & Fonts Gallery Modal (معرض وأنواع الخطوط النصية العربية) */}
      {showFontGalleryModal && (
        <div role="dialog" data-modal="true" className="fixed inset-0 z-[130] bg-black/60 backdrop-blur-xs flex items-center justify-center p-3 sm:p-5">
          <div 
            className="bg-white rounded-2xl shadow-2xl max-w-4xl w-full p-4 sm:p-6 space-y-4 animate-in fade-in zoom-in-95 border border-slate-300 max-h-[90vh] flex flex-col font-sans" 
            dir="rtl"
          >
            {/* Modal Header */}
            <div className="flex items-center justify-between border-b pb-3.5 shrink-0">
              <div className="flex items-center gap-2.5">
                <div className="w-10 h-10 rounded-xl bg-gradient-to-br from-amber-500 to-amber-600 flex items-center justify-center text-white shadow-md">
                  <Sparkles className="w-5 h-5 text-amber-100" />
                </div>
                <div>
                  <h3 className="font-black text-slate-900 text-base sm:text-lg flex items-center gap-2">
                    <span>معرض وأنواع الخطوط النصية العربية</span>
                    <span className="text-[10px] font-bold bg-amber-100 text-amber-900 px-2 py-0.5 rounded-full border border-amber-300">
                      أصالة الخط العربي ✒️
                    </span>
                  </h3>
                  <p className="text-[11px] text-slate-500">
                    الخطوط العريضة (هندسية • رسمية • إبداعية) • الخطوط النصية • التراثية واليدوية • النسخ والرقعة والكوفي
                  </p>
                </div>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => setCustomFontsModalState({ open: true, mode: 'add' })}
                  className="px-2.5 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-[11px] font-bold transition cursor-pointer whitespace-nowrap"
                >
                  + إضافة خط مخصص (.ttf / .otf / .woff2)
                </button>
                <button
                  type="button"
                  onClick={() => setCustomFontsModalState({ open: true, mode: 'manage' })}
                  className="px-2.5 py-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-800 border border-slate-300 text-[11px] font-bold transition cursor-pointer whitespace-nowrap"
                >
                  إدارة الخطوط المثبتة ({customFonts.length})
                </button>
                <button
                  onClick={() => setShowFontGalleryModal(false)}
                  className="w-8 h-8 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-600 hover:text-slate-900 flex items-center justify-center transition font-bold cursor-pointer"
                  title="إغلاق المعرض"
                >
                  ✕
                </button>
              </div>
            </div>

            {/* Test Text, Weight & Scope Controls */}
            <div className="bg-slate-50 p-3 rounded-xl border border-slate-200 space-y-2.5 shrink-0">
              <div className="flex flex-col lg:flex-row items-stretch lg:items-end justify-between gap-2.5">
                <div className="flex-1 grid grid-cols-1 sm:grid-cols-2 gap-2">
                  <div>
                    <label className="text-[11px] font-bold text-slate-700 block mb-1">
                      جملة المعاينة الحية:
                    </label>
                    <input
                      type="text"
                      value={fontTestText}
                      onChange={(e) => setFontTestText(e.target.value)}
                      placeholder="أدخل نص المعاينة هنا..."
                      className="w-full bg-white border border-slate-300 rounded-lg px-3 py-1.5 text-xs text-slate-800 font-medium focus:outline-none focus:border-amber-500 shadow-2xs"
                    />
                  </div>
                  <div>
                    <label className="text-[11px] font-bold text-slate-700 block mb-1">
                      البحث عن خط:
                    </label>
                    <input
                      type="text"
                      value={fontSearchQuery}
                      onChange={(e) => setFontSearchQuery(e.target.value)}
                      placeholder="ابحث باسم الخط مثل: أميري، كايرو، تجوال..."
                      className="w-full bg-white border border-slate-300 rounded-lg px-3 py-1.5 text-xs text-slate-800 font-medium focus:outline-none focus:border-amber-500 shadow-2xs"
                    />
                  </div>
                </div>

                <div className="lg:w-64">
                  <label className="text-[11px] font-bold text-slate-700 block mb-1">
                    نطاق تطبيق الخط والسماكة:
                  </label>
                  <div className="grid grid-cols-3 gap-1 bg-white p-0.5 rounded-lg border border-slate-300">
                    <button
                      type="button"
                      onClick={() => setFontApplyScope('selected')}
                      className={`py-1 text-[10px] font-bold rounded transition cursor-pointer ${
                        fontApplyScope === 'selected'
                          ? 'bg-amber-600 text-white shadow-2xs'
                          : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      النص المحدد
                    </button>
                    <button
                      type="button"
                      onClick={() => setFontApplyScope('paragraph')}
                      className={`py-1 text-[10px] font-bold rounded transition cursor-pointer ${
                        fontApplyScope === 'paragraph'
                          ? 'bg-amber-600 text-white shadow-2xs'
                          : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      الفقرة
                    </button>
                    <button
                      type="button"
                      onClick={() => setFontApplyScope('wholeDoc')}
                      className={`py-1 text-[10px] font-bold rounded transition cursor-pointer ${
                        fontApplyScope === 'wholeDoc'
                          ? 'bg-amber-600 text-white shadow-2xs'
                          : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      المستند
                    </button>
                  </div>
                </div>
              </div>

              {/* Font Weight / Thickness Selector */}
              <div className="flex flex-wrap items-center justify-between gap-2 bg-white px-2.5 py-1.5 rounded-lg border border-slate-200">
                <span className="text-[11px] font-bold text-slate-700 shrink-0">سماكة الخط المطبقة:</span>
                <div className="flex items-center gap-1 overflow-x-auto scrollbar-none">
                  {[
                    { value: '', label: 'افتراضي' },
                    { value: '300', label: 'خفيف 300' },
                    { value: '400', label: 'عادي 400' },
                    { value: '500', label: 'متوسط 500' },
                    { value: '600', label: 'شبه عريض 600' },
                    { value: '700', label: 'عريض 700' },
                    { value: '800', label: 'سميك 800' },
                    { value: '900', label: 'فائق 900' },
                  ].map((w) => (
                    <button
                      key={w.value || 'auto'}
                      type="button"
                      onClick={() => {
                        setFontGalleryWeight(w.value);
                        if (w.value) {
                          applyFontWeight(w.value, fontApplyScope);
                        }
                      }}
                      className={`px-2 py-0.5 rounded-md text-[10px] font-bold whitespace-nowrap transition cursor-pointer ${
                        fontGalleryWeight === w.value
                          ? 'bg-slate-900 text-white shadow-2xs'
                          : 'bg-slate-100 text-slate-700 hover:bg-amber-50 hover:text-amber-800'
                      }`}
                    >
                      {w.label}
                    </button>
                  ))}
                </div>
              </div>

              {/* Category Filter Pills */}
              <div className="flex items-center gap-1.5 overflow-x-auto pb-1 scrollbar-none text-[11px]">
                {[
                  { id: 'all', label: '🌟 كافة الخطوط' },
                  { id: 'custom_installed', label: `✨ الخطوط المخصصة (${customFonts.length})` },
                  { id: 'bold_all', label: '🔥 كافة العريضة (السميكة)' },
                  { id: 'الخطوط الأكثر استخداماً', label: '⭐ الأكثر استخداماً' },
                  { id: 'الخطوط اليدوية الحقيقية', label: '✍️ الخطوط اليدوية الحقيقية' },
                  { id: 'خطوط عريضة هندسية وحديثة', label: '💪 عريضة هندسية وحديثة' },
                  { id: 'خطوط كوفية سميكة', label: '🏛️ كوفية سميكة' },
                  { id: 'خطوط عريضة رسمية وصحفية', label: '📰 عريضة رسمية وصحفية' },
                  { id: 'خطوط عريضة إبداعية وفنية', label: '✨ عريضة إبداعية وفنية' },
                  { id: 'الخطوط النصية', label: '📖 الخطوط النصية' },
                  { id: 'الخطوط التراثية واليدوية والزخرفية', label: '🎨 التراثية واليدوية' },
                  { id: 'خط النسخ', label: '📜 خط النسخ' },
                  { id: 'خط الرقعة', label: '🖋️ خط الرقعة' },
                  { id: 'الخط الكوفي', label: '🏛️ الخط الكوفي' },
                  { id: 'خط الثلث', label: '✒️ خط الثلث' },
                  { id: 'الخط الفارسي', label: '🎨 الخط الفارسي' },
                  { id: 'الخط الديواني', label: '📜 الخط الديواني' },
                  { id: 'الخطوط العصرية', label: '💻 العصرية' },
                  { id: 'الخطوط القياسية', label: '🌐 القياسية' },
                ].map((cat) => (
                  <button
                    key={cat.id}
                    type="button"
                    onClick={() => setFontGalleryCategory(cat.id)}
                    className={`px-2.5 py-1 rounded-full whitespace-nowrap font-bold transition cursor-pointer ${
                      fontGalleryCategory === cat.id
                        ? 'bg-amber-600 text-white shadow-2xs'
                        : 'bg-white text-slate-700 hover:bg-slate-200/80 border border-slate-200'
                    }`}
                  >
                    {cat.label}
                  </button>
                ))}
              </div>
            </div>

            {/* Font Cards Grid */}
            <div className="overflow-y-auto space-y-3 flex-1 pr-1">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                {(() => {
                  const customGalleryItems: WordFontFamilyItem[] = customFonts.map((cf) => ({
                    name: `${cf.displayName} (${cf.format.toUpperCase()})`,
                    shortName: cf.displayName,
                    value: cf.cssStack,
                    primary: cf.family,
                    category: 'custom_installed',
                    scriptType: cf.script === 'rtl' ? 'خط عربي مخصص' : cf.script === 'latin' ? 'Latin Custom' : 'عربي ولاتيني مخصص',
                    badge: 'خط مخصص مثبت',
                    preview: 'بِسْمِ اللَّهِ الرَّحْمَٰنِ الرَّحِيمِ — 3,750,000 ريال | Preview',
                    desc: `ملف محلي: ${cf.fileName} • الأوزان ${cf.weights[0]}–${cf.weights[cf.weights.length - 1]}`,
                    fontWeight: cf.weights.includes('400') ? '400' : cf.weights[0],
                  }));
                  const allGalleryFonts = [...customGalleryItems, ...WORD_FONT_FAMILIES];
                  const filtered = allGalleryFonts.filter((f) => {
                    if (fontGalleryCategory === 'custom_installed') {
                      if (f.category !== 'custom_installed') return false;
                    } else if (fontGalleryCategory === 'bold_all') {
                      const isBoldCat =
                        f.category === 'خطوط عريضة هندسية وحديثة' ||
                        f.category === 'خطوط كوفية سميكة' ||
                        f.category === 'خطوط عريضة رسمية وصحفية' ||
                        f.category === 'خطوط عريضة إبداعية وفنية' ||
                        Number(f.fontWeight || 400) >= 700 ||
                        f.primary === 'Qahiri' ||
                        f.primary === 'Lalezar';
                      if (!isBoldCat) return false;
                    } else if (fontGalleryCategory !== 'all' && f.category !== fontGalleryCategory) {
                      return false;
                    }
                    const q = fontSearchQuery.trim().toLowerCase();
                    if (q) {
                      return (
                        f.name.toLowerCase().includes(q) ||
                        f.primary.toLowerCase().includes(q) ||
                        (f.shortName || '').toLowerCase().includes(q) ||
                        (f.desc || '').toLowerCase().includes(q)
                      );
                    }
                    return true;
                  });

                  const recentRankByKey = new Map<string, number>();
                  const recentByPrimary = new Map<string, { rank: number; key: string }>();
                  recentFonts.forEach((entry, idx) => {
                    if (!recentRankByKey.has(entry.key)) {
                      recentRankByKey.set(entry.key, idx);
                    }
                    const p = normalizeFontPrimaryName(entry.value);
                    if (p && !recentByPrimary.has(p)) {
                      recentByPrimary.set(p, { rank: idx, key: entry.key });
                    }
                  });

                  const exactCatalogKeys = new Set(
                    filtered.map((f) => buildRecentFontKey(f.value, f.fontWeight))
                  );

                  const recentMatched: Array<{ font: WordFontFamilyItem; rank: number }> = [];
                  const matchedRecentKeys = new Set<string>();
                  const matchedFallbackPrimaries = new Set<string>();
                  const remainingFonts: WordFontFamilyItem[] = [];

                  filtered.forEach((font) => {
                    const fKey = buildRecentFontKey(font.value, font.fontWeight);
                    const pKey = normalizeFontPrimaryName(font.value);
                    const exactRank = recentRankByKey.get(fKey);
                    if (exactRank !== undefined) {
                      if (!matchedRecentKeys.has(fKey)) {
                        matchedRecentKeys.add(fKey);
                        recentMatched.push({ font, rank: exactRank });
                      }
                      return;
                    }
                    const primaryInfo = recentByPrimary.get(pKey);
                    if (primaryInfo && !exactCatalogKeys.has(primaryInfo.key)) {
                      if (!matchedFallbackPrimaries.has(pKey)) {
                        matchedFallbackPrimaries.add(pKey);
                        recentMatched.push({ font, rank: primaryInfo.rank });
                      }
                      return;
                    }
                    remainingFonts.push(font);
                  });

                  recentMatched.sort((a, b) => a.rank - b.rank);

                  const orderedFonts: Array<{ font: WordFontFamilyItem; recentRank: number | null }> = [
                    ...recentMatched.map((item) => ({ font: item.font, recentRank: item.rank })),
                    ...remainingFonts
                      .filter((font) => {
                        const fKey = buildRecentFontKey(font.value, font.fontWeight);
                        const pKey = normalizeFontPrimaryName(font.value);
                        return !matchedRecentKeys.has(fKey) && !matchedFallbackPrimaries.has(pKey);
                      })
                      .map((font) => ({ font, recentRank: null })),
                  ];

                  return orderedFonts.map(({ font, recentRank }, fontIdx) => {
                    const isBoldVariant = Number(font.fontWeight || 400) >= 700;
                    const familyMatches = (docState.fontFamily || "'Amiri', serif").includes(font.primary);
                    const hasVariantSibling = WORD_FONT_FAMILIES.some(
                      (other) => other !== font && other.primary === font.primary
                    );
                    const isSelected =
                      familyMatches &&
                      (!hasVariantSibling ||
                        (isBoldVariant ? Boolean(docState.isBold) : !docState.isBold));
                    const previewWeight = fontGalleryWeight || font.fontWeight || 'normal';
                    const isRecent = recentRank !== null;
                    return (
                      <div
                        key={`${font.primary}-${font.fontWeight || 'reg'}-${fontIdx}`}
                        className={`p-3.5 rounded-xl border transition-all flex flex-col justify-between gap-2.5 ${
                          isSelected
                            ? 'border-amber-500 bg-amber-50/40 shadow-sm ring-1 ring-amber-400'
                            : isRecent
                            ? 'border-indigo-200 bg-indigo-50/20 hover:border-indigo-400 hover:shadow-xs'
                            : 'border-slate-200 bg-white hover:border-amber-300 hover:shadow-xs'
                        }`}
                      >
                        <div>
                          <div className="flex items-center justify-between mb-1.5 gap-1.5">
                            <div className="flex items-center gap-1.5 min-w-0 flex-wrap">
                              <span className="font-black text-slate-900 text-xs">{font.name}</span>
                              <span className="text-[9px] bg-slate-100 text-slate-600 font-bold px-1.5 py-0.5 rounded">
                                {font.badge}
                              </span>
                              {isRecent && (
                                <span
                                  className={`text-[9px] font-bold px-1.5 py-0.5 rounded-full flex items-center gap-0.5 ${
                                    recentRank === 0
                                      ? 'bg-indigo-600 text-white'
                                      : 'bg-indigo-100 text-indigo-800 border border-indigo-200'
                                  }`}
                                >
                                  <Clock className="w-2.5 h-2.5" />
                                  <span>{recentRank === 0 ? 'الأحدث' : 'مؤخراً'}</span>
                                </span>
                              )}
                            </div>
                            <span className="text-[9px] font-bold text-amber-700 bg-amber-100 px-2 py-0.5 rounded-full shrink-0">
                              {font.category}
                            </span>
                          </div>

                          {font.desc && (
                            <p className="text-[10px] text-slate-500 mb-2 leading-tight">
                              {font.desc}
                            </p>
                          )}

                          {/* Live Typographic Calligraphy Preview */}
                          <div 
                            className="bg-slate-50 p-3 rounded-lg border border-slate-200/80 text-right leading-loose min-h-[56px] flex items-center justify-start text-slate-900"
                            style={{ 
                              fontFamily: font.value,
                              fontWeight: previewWeight,
                              fontSize: font.category === 'الخط الفارسي' || font.category === 'خط الثلث' || font.category === 'الخط الديواني' || font.category === 'الخطوط اليدوية الحقيقية' ? '19px' : '17px',
                              ...(font.category === 'الخطوط اليدوية الحقيقية' ? { lineHeight: 1.75, wordSpacing: '1.8pt' } : {}),
                            }}
                          >
                            {fontTestText || font.preview}
                          </div>
                        </div>

                        <div className="flex items-center justify-between pt-1 border-t border-slate-100">
                          <span className="text-[9.5px] font-mono text-slate-400">
                            {font.primary}
                          </span>
                          <button
                            type="button"
                            onMouseDown={(e) => e.preventDefault()}
                            onClick={() => {
                              const weightToApply =
                                fontGalleryWeight ||
                                (font.fontWeight ? String(font.fontWeight) : undefined);
                              applyFontFamily(font.value, fontApplyScope, weightToApply);
                              setShowFontGalleryModal(false);
                            }}
                            className={`px-3 py-1 rounded-lg text-xs font-bold transition flex items-center gap-1 cursor-pointer ${
                              isSelected
                                ? 'bg-emerald-600 hover:bg-emerald-700 text-white shadow-2xs'
                                : 'bg-slate-900 hover:bg-amber-600 text-white'
                            }`}
                          >
                            {isSelected ? (
                              <>
                                <Check className="w-3.5 h-3.5 text-white" />
                                <span>تطبيق هذا الخط ✓</span>
                              </>
                            ) : (
                              <span>تطبيق هذا الخط ✍️</span>
                            )}
                          </button>
                        </div>
                      </div>
                    );
                  });
                })()}
              </div>
            </div>

            {/* Modal Footer */}
            <div className="flex items-center justify-between pt-3 border-t shrink-0">
              <span className="text-xs text-slate-500">
                الخط النشط حالياً: <span className="font-bold text-amber-700">{getFontFamilyDisplayName(docState.fontFamily)}</span>
              </span>
              <button
                type="button"
                onClick={() => setShowFontGalleryModal(false)}
                className="px-5 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold transition"
              >
                إغلاق المعرض
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Global Borders, Shading & Page Lines Modal accessible from Design & Layout tabs */}
      {showBorderMenu && (
        <PageBordersModal
          isOpen={showBorderMenu}
          docState={docState}
          onUpdateDoc={onUpdateDoc}
          initialTab={borderModalTab}
          onClose={() => setShowBorderMenu(false)}
        />
      )}

      {/* Global Page Background Fill Effects Modal (Gradients, Patterns, Picture Background) */}
      {showFillEffectsModal && (
        <PageFillEffectsModal
          isOpen={showFillEffectsModal}
          initialTab={fillEffectsTab}
          docState={docState}
          onUpdateDoc={onUpdateDoc}
          onClose={() => setShowFillEffectsModal(false)}
        />
      )}

      {/* Click-away backdrop for dropdown menus across all tabs to allow seamless floating above document */}
      {isAnyDropdownOpen && (
        <div 
          className="fixed inset-0 z-[90] bg-transparent cursor-default" 
          onClick={closeAllDropdowns} 
        />
      )}

      <CustomFontsModal
        isOpen={customFontsModalState.open}
        initialMode={customFontsModalState.mode}
        onClose={() => setCustomFontsModalState((prev) => ({ ...prev, open: false }))}
        onApplyFont={(cssStack, weight) => {
          applyFontFamily(cssStack, fontApplyScope, fontGalleryWeight || weight);
          setShowFontGalleryModal(false);
        }}
      />

    </div>
  );
};

export const WordRibbon = React.memo(WordRibbonComponent, (prev, next) => {
  if (
    prev.activeTab !== next.activeTab ||
    prev.activeHomeMenu !== next.activeHomeMenu ||
    prev.canUndo !== next.canUndo ||
    prev.canRedo !== next.canRedo ||
    prev.undoCount !== next.undoCount ||
    prev.redoCount !== next.redoCount ||
    prev.isTableActive !== next.isTableActive ||
    prev.activeTableState !== next.activeTableState ||
    prev.isImageActive !== next.isImageActive ||
    prev.activeImageState !== next.activeImageState ||
    prev.isBarsHidden !== next.isBarsHidden ||
    prev.keyboardHeight !== next.keyboardHeight ||
    prev.openPlatformStudios !== next.openPlatformStudios ||
    prev.isPlatformMiniWindowOpen !== next.isPlatformMiniWindowOpen ||
    prev.platformMiniWindowId !== next.platformMiniWindowId
  ) {
    return false;
  }
  const p = prev.docState;
  const n = next.docState;
  if (p === n) return true;
  return (
    p.title === n.title &&
    p.paperSize === n.paperSize &&
    (p as any).pageSize === (n as any).pageSize &&
    p.orientation === n.orientation &&
    p.margins === n.margins &&
    p.customMargins === n.customMargins &&
    p.zoom === n.zoom &&
    p.fontFamily === n.fontFamily &&
    p.fontSize === n.fontSize &&
    p.isBold === n.isBold &&
    p.isItalic === n.isItalic &&
    p.isUnderline === n.isUnderline &&
    p.textColor === n.textColor &&
    p.pageBgColor === n.pageBgColor &&
    p.pageBackground === n.pageBackground &&
    p.paragraphBgColor === n.paragraphBgColor &&
    p.themeColor === n.themeColor &&
    p.watermarkText === n.watermarkText &&
    p.showBorders === n.showBorders &&
    p.borderStyle === n.borderStyle &&
    p.pageBorderStyle === n.pageBorderStyle &&
    p.borderColor === n.borderColor &&
    p.pageBorderColor === n.pageBorderColor &&
    p.borderWidth === n.borderWidth &&
    p.pageBorderWidth === n.pageBorderWidth &&
    p.pageBorderPreset === n.pageBorderPreset &&
    p.pageBorderSides === n.pageBorderSides &&
    p.pageBorderArt === n.pageBorderArt &&
    p.pageBorderApplyTo === n.pageBorderApplyTo &&
    p.pageBorderMeasureFrom === n.pageBorderMeasureFrom &&
    p.pageBorderMarginsPt === n.pageBorderMarginsPt &&
    p.pageBorderAlwaysInFront === n.pageBorderAlwaysInFront &&
    p.pageBorderSurroundHeader === n.pageBorderSurroundHeader &&
    p.pageBorderSurroundFooter === n.pageBorderSurroundFooter &&
    p.pageBorderAlignWithText === n.pageBorderAlignWithText &&
    p.pageLineStyle === n.pageLineStyle &&
    p.pageLineColor === n.pageLineColor &&
    p.pageLineSpacing === n.pageLineSpacing &&
    p.pageLineMarginRule === n.pageLineMarginRule &&
    p.pageLineOpacity === n.pageLineOpacity &&
    p.showHeader === n.showHeader &&
    p.showFooter === n.showFooter &&
    p.headerText === n.headerText &&
    p.footerText === n.footerText &&
    p.showRuler === n.showRuler &&
    p.showPageBreaks === n.showPageBreaks &&
    p.showPageBreakMarks === n.showPageBreakMarks &&
    p.showMarginGuides === n.showMarginGuides &&
    p.viewLayoutMode === n.viewLayoutMode &&
    p.columns === n.columns &&
    p.lineSpacing === n.lineSpacing &&
    p.paragraphSpacingBefore === n.paragraphSpacingBefore &&
    p.paragraphSpacingAfter === n.paragraphSpacingAfter &&
    p.firstLineIndent === n.firstLineIndent &&
    p.direction === n.direction &&
    p.textAlign === n.textAlign &&
    p.pageNumbering === n.pageNumbering
  );
});
