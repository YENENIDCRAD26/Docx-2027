import React, { useState, useMemo, useEffect } from 'react';
import { 
  Printer, 
  ChevronRight, 
  ChevronLeft, 
  ZoomIn, 
  ZoomOut, 
  X, 
  Maximize2,
  Minimize2,
  FileText,
  Settings2,
  Download,
  Check,
  Sliders,
  Eye,
  EyeOff,
  RotateCw,
  Palette,
  Layers,
  LayoutGrid,
  CheckCircle2,
  FileCheck,
  Sparkles,
  Table,
  Camera,
  Folder,
  Smartphone,
  HardDrive,
  Settings,
  Share2,
  MessageSquare,
  Bluetooth,
  Send,
  ChevronDown,
  Globe
} from 'lucide-react';
import { Capacitor } from '@capacitor/core';
import { ScreenshotPreviewModal } from './ScreenshotPreviewModal';
import { FolderManagerModal } from './FolderManagerModal';
import { 
  captureElementScreenshot300Dpi, 
  downloadBlob, 
  generateWordPdfBlob, 
  generateExcelPdfBlob, 
  shareDocument,
  printExcelDocument,
  paginateExcelRowsByHeight,
  blobToBase64
} from '../utils/fileHandlers';
import { fileSystemService, TARGET_ANDROID_DIRECTORY } from '../services/FileSystemService';
import { AppMode, WordDocumentState, ExcelSheet, PdfExportOptions, PageBackgroundConfig } from '../types';
import { customDocumentPrintHandler } from '../utils/printHandler';
import { 
  colIndexToLetter,
  getExcelPrintBounds,
  getExcelFormattedCellValue,
  getExcelMergesLookup,
  getExcelColumnWidthsPercent,
  resolveFontStack,
  normalizeHtmlFontFamilies,
  computeExcelColNumericStats,
  getExcelConditionalCellStyle,
  getExcelCellTextDecoration,
  getExcelCellDefaultAlign,
  getExcelScaledCellFontSizePt,
  getExcelScaledRowHeightPx
} from '../utils/excelCalculations';
import { 
  calculateUnifiedPaperDimensionsAndScale, 
  calculateUnifiedDocumentPages, 
  normalizePaperSize,
  formatPaperDimensionsLabel,
  UNIFIED_PAPER_SIZES,
  UnifiedPaperMetrics,
  resolveWordDocumentMetrics,
  resolveWordEffectiveHeaderFooter,
  buildUnifiedWordContentCss,
  computePageNumberMap,
  formatPageNumberLabel,
  ensureDocumentFontsLoaded,
  extractDocumentFontNames
} from '../utils/paperDimensions';
import { stripSpellcheckMarkupFromHtml } from '../utils/wordHtmlNormalizer';
import { PageBorderDecorator } from './WordEditor/PageBorderDecorator';
import { resolvePageBackground } from '../utils/pageBackgroundConfig';

function parsePageRangeString(rangeStr: string, totalPages: number): number[] {
  const result = new Set<number>();
  const parts = rangeStr.split(',');
  for (const part of parts) {
    const trimmed = part.trim();
    if (trimmed.includes('-')) {
      const [startStr, endStr] = trimmed.split('-');
      const start = parseInt(startStr, 10);
      const end = parseInt(endStr, 10);
      if (!isNaN(start) && !isNaN(end)) {
        for (let i = Math.min(start, end); i <= Math.max(start, end); i++) {
          if (i >= 1 && i <= totalPages) {
            result.add(i);
          }
        }
      }
    } else {
      const pageNum = parseInt(trimmed, 10);
      if (!isNaN(pageNum) && pageNum >= 1 && pageNum <= totalPages) {
        result.add(pageNum);
      }
    }
  }
  return Array.from(result).sort((a, b) => a - b);
}

export interface PaperSpecification {
  id: string;
  name: string;
  widthMm: number;
  heightMm: number;
  description: string;
  badge?: string;
}

export const PAPER_SIZES: PaperSpecification[] = [
  {
    id: 'A4',
    name: 'A4: 210 × 297 مم',
    widthMm: 210,
    heightMm: 297,
    description: 'الحجم العادي للمستندات والخطابات والتقارير اليومية',
    badge: 'القياسي'
  },
  {
    id: 'A3',
    name: 'A3: 297 × 420 مم',
    widthMm: 297,
    heightMm: 420,
    description: 'يُستخدم للمخططات والجداول الكبيرة واللوحات الرسمية',
    badge: 'كبير'
  },
  {
    id: 'A5',
    name: 'A5: 148 × 210 مم',
    widthMm: 148,
    heightMm: 210,
    description: 'يُستخدم للكتيبات والدفاتر والمذكرات الرسمية',
    badge: 'كتيب'
  },
  {
    id: 'A6',
    name: 'A6: 105 × 148 مم',
    widthMm: 105,
    heightMm: 148,
    description: 'يُستخدم للبطاقات البريدية والملاحظات الشخصية',
    badge: 'بطاقة'
  },
  {
    id: 'Letter',
    name: 'Letter (رسالة): 216 × 279 مم',
    widthMm: 216,
    heightMm: 279,
    description: 'شائع جداً في طابعات أمريكا الشمالية (8.5 × 11 بوصة)',
    badge: 'أمريكي'
  },
  {
    id: 'Legal',
    name: 'Legal (قانوني): 216 × 356 مم',
    widthMm: 216,
    heightMm: 356,
    description: 'يُستخدم للعقود والمستندات القانونية الطويلة',
    badge: 'عقود'
  },
  {
    id: 'Executive',
    name: 'Executive: 184 × 267 مم',
    widthMm: 184,
    heightMm: 267,
    description: 'يُستخدم للتقارير التنفيذية والمراسلات الرسمية',
  }
];

export interface MarginPreset {
  id: string;
  name: string;
  top: number;
  bottom: number;
  left: number;
  right: number;
  desc: string;
}

export const MARGIN_PRESETS: MarginPreset[] = [
  { id: 'fine_02', name: 'افتراضي (0.2 سم)', top: 0.2, bottom: 0.2, left: 0.2, right: 0.2, desc: '0.2 سم من كل الجهات' },
  { id: 'minimum', name: 'الحد الأدنى (0.5 سم)', top: 0.5, bottom: 0.5, left: 0.5, right: 0.5, desc: '0.5 سم لأقصى مساحة' },
  { id: 'narrow', name: 'ضيق (Narrow)', top: 1.27, bottom: 1.27, left: 1.27, right: 1.27, desc: '1.27 سم لمحتوى أكبر' },
  { id: 'normal', name: 'عادي (Normal)', top: 2.54, bottom: 2.54, left: 2.54, right: 2.54, desc: '2.54 سم من كل الجهات' },
  { id: 'moderate', name: 'متوسط (Moderate)', top: 2.54, bottom: 2.54, left: 1.9, right: 1.9, desc: 'علوي 2.54 | جانبي 1.9 سم' },
  { id: 'wide', name: 'عريض (Wide)', top: 2.54, bottom: 2.54, left: 3.81, right: 3.81, desc: 'علوي 2.54 | جانبي 3.81 سم' },
];

export interface PrinterDevice {
  id: string;
  name: string;
  type: 'system' | 'pdf' | 'network' | 'usb';
  status: string;
  isDefault?: boolean;
}

export interface ComprehensiveDestination {
  id: string;
  title: string;
  subtitle: string;
  badge: string;
  badgeColor: string;
  iconBg: string;
  shortName: string;
  actionType: 'pdf' | 'print' | 'whatsapp' | 'bluetooth' | 'download' | 'network' | 'scan';
}

export const COMPREHENSIVE_DESTINATIONS: ComprehensiveDestination[] = [
  {
    id: 'pdf_printer',
    title: 'حفظ بتنسيق PDF',
    subtitle: 'Android Save as PDF - حفظ وتصدير فوري',
    badge: 'PDF',
    badgeColor: 'bg-amber-500/20 text-amber-300 border-amber-500/40',
    iconBg: 'bg-amber-500/20 text-amber-300',
    shortName: 'حفظ بتنسيق PDF',
    actionType: 'pdf'
  },
  {
    id: 'system_default',
    title: 'طابعة أندرويد الرسمية',
    subtitle: 'Android Print Service - كافة الطابعات المتاحة',
    badge: 'طابعة',
    badgeColor: 'bg-blue-500/20 text-blue-300 border-blue-500/40',
    iconBg: 'bg-blue-500/20 text-blue-300',
    shortName: 'طابعة أندرويد الرسمية',
    actionType: 'print'
  },
  {
    id: 'share_dest',
    title: 'مشاركة فورية عبر واتساب',
    subtitle: 'إرسال مباشر لمحادثات وتطبيق WhatsApp',
    badge: 'واتساب',
    badgeColor: 'bg-emerald-500/20 text-emerald-300 border-emerald-500/40',
    iconBg: 'bg-emerald-500/20 text-emerald-300',
    shortName: 'مشاركة واتساب',
    actionType: 'whatsapp'
  },
  {
    id: 'bluetooth',
    title: 'مشاركة عبر بلوتوث وقريب',
    subtitle: 'نقل لاسلكي عبر Bluetooth & Quick Share',
    badge: 'بلوتوث',
    badgeColor: 'bg-indigo-500/20 text-indigo-300 border-indigo-500/40',
    iconBg: 'bg-indigo-500/20 text-indigo-300',
    shortName: 'مشاركة بلوتوث',
    actionType: 'bluetooth'
  },
  {
    id: 'download_folder',
    title: 'حفظ بمجلد أندرويد المعتمد',
    subtitle: 'تخزين مباشر في مجلد التنزيلات والمستندات',
    badge: 'تخزين',
    badgeColor: 'bg-teal-500/20 text-teal-300 border-teal-500/40',
    iconBg: 'bg-teal-500/20 text-teal-300',
    shortName: 'مجلد أندرويد',
    actionType: 'download'
  },
  {
    id: 'cloud_print',
    title: 'طباعة شبكية وسحابية',
    subtitle: 'Wi-Fi Direct / Cloud Print',
    badge: 'شبكة',
    badgeColor: 'bg-sky-500/20 text-sky-300 border-sky-500/40',
    iconBg: 'bg-sky-500/20 text-sky-300',
    shortName: 'طباعة Wi-Fi',
    actionType: 'network'
  },
  {
    id: 'scan_snapshot',
    title: 'لقطة مستند 300 DPI',
    subtitle: 'مسح ضوئي عالي الدقة مقصوص كصورة',
    badge: 'مسح',
    badgeColor: 'bg-purple-500/20 text-purple-300 border-purple-500/40',
    iconBg: 'bg-purple-500/20 text-purple-300',
    shortName: 'لقطة 300 DPI',
    actionType: 'scan'
  }
];

export const PRINTERS_LIST: PrinterDevice[] = [
  { id: 'pdf_printer', name: 'حفظ بتنسيق PDF (Android Save as PDF)', type: 'pdf', status: 'تصدير وحفظ فوري 📄', isDefault: true },
  { id: 'system_default', name: 'طابعة أندرويد الرسمية (Android Print Service)', type: 'system', status: 'لوحة طباعة أندرويد الرسمية 🟢' },
  { id: 'share_dest', name: 'مشاركة فورية عبر واتساب (WhatsApp Direct)', type: 'system', status: 'مشاركة فورية 📤' },
  { id: 'bluetooth', name: 'مشاركة عبر بلوتوث وقريب (Bluetooth & Quick Share)', type: 'system', status: 'نقل لاسلكي 📶' },
  { id: 'download_folder', name: 'حفظ في مجلد أندرويد المعتمد (Android Storage)', type: 'system', status: 'حفظ محلي في التخزين 📱' },
  { id: 'cloud_print', name: 'طباعة شبكية وسحابية (Wi-Fi / Network)', type: 'network', status: 'طابعات Wi-Fi والشبكة ☁️' },
  { id: 'scan_snapshot', name: 'لقطة مستند ممسوح ضوئياً (300 DPI Snapshot)', type: 'system', status: 'مسح ضوئي عالي الدقة 📸' },
];

interface PrintPreviewModalProps {
  isOpen: boolean;
  mode: AppMode;
  wordState?: WordDocumentState;
  onUpdateWordState?: (partial: Partial<WordDocumentState>) => void;
  activeSheet?: ExcelSheet;
  excelTitle?: string;
  onClose: () => void;
  onPrint?: () => void;
  onExportPdf?: (options: PdfExportOptions, filename: string, mergedDoc?: WordDocumentState) => Promise<void>;
  onShareDocument?: () => void;
  onToast?: (message: string, location?: 'local' | 'cloud' | 'both') => void;
}

export const PrintPreviewModal: React.FC<PrintPreviewModalProps> = ({
  isOpen,
  mode,
  wordState,
  onUpdateWordState,
  activeSheet,
  excelTitle = 'جدول بيانات إكسل',
  onClose,
  onPrint,
  onExportPdf,
  onShareDocument,
  onToast,
}) => {
  // Navigation tabs in sidebar
  const [activeSidebarTab, setActiveSidebarTab] = useState<'printer' | 'layout'>('printer');

  // View Mode: Continuous vertical scroll ('all') vs Single page ('single')
  const [viewMode, setViewMode] = useState<'single' | 'all'>('all');

  // Layout states editable directly inside preview
  const anyWordState = wordState as any;
  const initialWordMetrics = resolveWordDocumentMetrics(wordState);
  const initialHasEdgeMargins = Boolean(anyWordState?.marginTopBottom || anyWordState?.marginLeftRight);
  const [paperSizeId, setPaperSizeId] = useState<string>(anyWordState?.pageSize || wordState?.paperSize || 'A4');
  const [orientation, setOrientation] = useState<'portrait' | 'landscape'>(
    mode === 'excel' ? 'landscape' : (wordState?.orientation || 'portrait')
  );
  const [excelFitMode, setExcelFitMode] = useState<'fit-columns' | 'fit-sheet' | 'normal'>('fit-columns');
  const [showGridlines, setShowGridlines] = useState<boolean>(true);
  const [repeatHeaderRow, setRepeatHeaderRow] = useState<boolean>(true);
  const [includeEmptyCells, setIncludeEmptyCells] = useState<boolean>(false);
  const [marginPresetId, setMarginPresetId] = useState<string>(
    initialHasEdgeMargins || wordState?.margins === 'custom' ? 'custom' : (wordState?.margins || 'fine_02')
  );
  const [customMargins, setCustomMargins] = useState<{ top: number; bottom: number; left: number; right: number }>(
    initialWordMetrics.marginsCm
  );

  const [showHeader, setShowHeader] = useState<boolean>(
    mode === 'excel' ? false : resolveWordEffectiveHeaderFooter(wordState).showHeader
  );
  const [showFooter, setShowFooter] = useState<boolean>(
    mode === 'excel' ? false : resolveWordEffectiveHeaderFooter(wordState).showFooter
  );
  const [headerText, setHeaderText] = useState<string>(wordState?.headerText || '');
  const [footerText, setFooterText] = useState<string>(wordState?.footerText || '');
  const [pageBgColor, setPageBgColor] = useState<string>(wordState?.pageBgColor || '#ffffff');
  const [pageBackground, setPageBackground] = useState<PageBackgroundConfig | undefined>(wordState?.pageBackground);
  const [multiPageLayout, setMultiPageLayout] = useState<'normal' | 'booklet' | 'brochure' | 'two-up'>('normal');
  const [fontsVersion, setFontsVersion] = useState<number>(0);

  // Printer Settings ("تحديد الطابعة")
  const [selectedPrinterId, setSelectedPrinterId] = useState<string>('system_default');
  const [copies, setCopies] = useState<number>(1);
  const [pageRangeMode, setPageRangeMode] = useState<'all' | 'current' | 'custom'>('all');
  const [customPageRange, setCustomPageRange] = useState<string>('1');
  const [colorMode, setColorMode] = useState<'color' | 'grayscale'>('color');
  const [printQuality, setPrintQuality] = useState<'high' | 'normal' | 'draft'>('high');
  const [duplexMode, setDuplexMode] = useState<'single' | 'duplex'>('single');

  // Dynamic Translucent Dropdown State (القائمة المنسدلة الديناميكية الشفافة)
  const [isPrinterDropdownOpen, setIsPrinterDropdownOpen] = useState<boolean>(false);
  const printerDropdownRef = React.useRef<HTMLDivElement>(null);

  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (printerDropdownRef.current && !printerDropdownRef.current.contains(event.target as Node)) {
        setIsPrinterDropdownOpen(false);
      }
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        setIsPrinterDropdownOpen(false);
      }
    };
    if (isPrinterDropdownOpen) {
      document.addEventListener('mousedown', handleClickOutside);
      document.addEventListener('keydown', handleKeyDown);
    }
    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [isPrinterDropdownOpen]);

  // Preview viewing controls
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [zoom, setZoom] = useState<number>(85);
  const [hasUserAdjustedZoom, setHasUserAdjustedZoom] = useState<boolean>(false);
  const [canvasViewportWidth, setCanvasViewportWidth] = useState<number>(
    typeof window !== 'undefined' ? window.innerWidth : 900
  );
  const previewCanvasRef = React.useRef<HTMLElement>(null);
  const bottomDockRef = React.useRef<HTMLDivElement>(null);
  const [bottomDockHeight, setBottomDockHeight] = useState<number>(98);
  const continuousPageRefs = React.useRef<(HTMLDivElement | null)[]>([]);
  const isProgrammaticScrollRef = React.useRef<boolean>(false);
  const programmaticScrollTimerRef = React.useRef<number | null>(null);
  const touchSwipeRef = React.useRef<{
    x: number;
    y: number;
    scrollTop: number;
    scrollLeft: number;
    atTop: boolean;
    atBottom: boolean;
  } | null>(null);
  const [showMarginGuides, setShowMarginGuides] = useState<boolean>(() =>
    mode === 'word' ? wordState?.showMarginGuides !== false : false
  );
  const [showSettingsSidebar, setShowSettingsSidebar] = useState<boolean>(() =>
    typeof window !== 'undefined' ? window.innerWidth >= 1024 : true
  );
  const [isFullscreen, setIsFullscreen] = useState<boolean>(false);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [exportProgress, setExportProgress] = useState<{ current: number; total: number } | null>(null);
  const [appliedNotification, setAppliedNotification] = useState<boolean>(false);

  // Preview page screenshot states (لقطة شاشة الصفحة المعاينة بدقة 300 DPI)
  const [screenshotDataUrl, setScreenshotDataUrl] = useState<string | null>(null);
  const [screenshotBlob, setScreenshotBlob] = useState<Blob | null>(null);
  const [isScreenshotPreviewOpen, setIsScreenshotPreviewOpen] = useState(false);
  const [isCapturingScreenshot, setIsCapturingScreenshot] = useState(false);
  const [screenshotToast, setScreenshotToast] = useState<string | null>(null);

  // Storage Location & Folder Selection states (تحديد واختيار مجلد الحفظ في وحدة التخزين أو SD)
  const [storageType, setStorageType] = useState<'internal' | 'sd'>(() => {
    try {
      return (localStorage.getItem('office_save_storage_type') as 'internal' | 'sd') || 'internal';
    } catch {
      return 'internal';
    }
  });
  const [activeFolder, setActiveFolder] = useState<string>(() => {
    try {
      return localStorage.getItem('office_save_active_folder') || 'مجلد التنزيلات (Download)';
    } catch {
      return 'مجلد التنزيلات (Download)';
    }
  });
  const [isFolderManagerOpen, setIsFolderManagerOpen] = useState<boolean>(false);

  const handleSelectSaveDestination = (folderName: string, storage: 'internal' | 'sd') => {
    setActiveFolder(folderName);
    setStorageType(storage);
    try {
      localStorage.setItem('office_save_active_folder', folderName);
      localStorage.setItem('office_save_storage_type', storage);
    } catch {}
    setScreenshotToast(`تم تحديد مجلد الحفظ: ${folderName} (${storage === 'internal' ? 'وحدة التخزين الداخلية 📱' : 'بطاقة الذاكرة SD 💾'}) ✓`);
    setTimeout(() => setScreenshotToast(null), 3000);
  };

  // Capture current preview sheet cleanly at 300 DPI
  const handleCapturePreviewScreenshot = async () => {
    setIsCapturingScreenshot(true);
    setScreenshotToast('جاري التقاط لقطة شاشة الصفحة بدقة 300 نقطة في البوصة...');
    try {
      const target =
        document.querySelector<HTMLElement>(
          `#print-preview-export-source .print-preview-export-sheet[data-export-page-index="${currentPage - 1}"]`
        ) || document.getElementById('print-preview-rendered-sheet');
      if (!target) {
        throw new Error('Preview sheet element not found');
      }

      const res = await captureElementScreenshot300Dpi(target, { format: 'png' });
      setScreenshotDataUrl(res.dataUrl);
      setScreenshotBlob(res.blob);
      setIsScreenshotPreviewOpen(true);
      setScreenshotToast('تم التقاط لقطة الشاشة بدقة 300 DPI مقصوصة تماماً على مقاس الورقة بنجاح ✓');
    } catch (e) {
      console.error('Failed to capture preview sheet screenshot', e);
      setScreenshotToast('تعذر التقاط لقطة الشاشة، يرجى إعادة المحاولة');
    } finally {
      setIsCapturingScreenshot(false);
      setTimeout(() => setScreenshotToast(null), 3000);
    }
  };

  // Instant direct PNG download (300 DPI)
  const handleDirectPngSave = async () => {
    try {
      setScreenshotToast('جاري تنزيل صورة PNG فائقة النقاء (300 DPI)...');
      const target =
        document.querySelector<HTMLElement>(
          `#print-preview-export-source .print-preview-export-sheet[data-export-page-index="${currentPage - 1}"]`
        ) || document.getElementById('print-preview-rendered-sheet');
      if (target) {
        const res = await captureElementScreenshot300Dpi(target, { format: 'png' });
        const docTitle = (mode === 'word' ? wordState?.title : excelTitle) || 'مستند';
        const cleanName = docTitle.replace(/\.[^/.]+$/, '');
        downloadBlob(res.blob, `${cleanName}_صفحة_${currentPage}_300dpi.png`);
        setScreenshotToast('تم تنزيل صفحة المعاينة كصورة PNG فائقة النقاء بنجاح ✓');
      }
    } catch (e) {
      console.error(e);
      setScreenshotToast('حدث خطأ أثناء تنزيل PNG');
    } finally {
      setTimeout(() => setScreenshotToast(null), 3000);
    }
  };

  // Instant direct JPG download (Lightweight)
  const handleDirectJpgSave = async () => {
    try {
      setScreenshotToast('جاري تنزيل صورة JPG خفيفة وعالية الوضوح...');
      const target =
        document.querySelector<HTMLElement>(
          `#print-preview-export-source .print-preview-export-sheet[data-export-page-index="${currentPage - 1}"]`
        ) || document.getElementById('print-preview-rendered-sheet');
      if (target) {
        const res = await captureElementScreenshot300Dpi(target, { format: 'jpeg', quality: 0.95 });
        const docTitle = (mode === 'word' ? wordState?.title : excelTitle) || 'مستند';
        const cleanName = docTitle.replace(/\.[^/.]+$/, '');
        downloadBlob(res.blob, `${cleanName}_صفحة_${currentPage}.jpg`);
        setScreenshotToast('تم تنزيل صفحة المعاينة كصورة JPG خفيفة بنجاح ✓');
      }
    } catch (e) {
      console.error(e);
      setScreenshotToast('حدث خطأ أثناء تنزيل JPG');
    } finally {
      setTimeout(() => setScreenshotToast(null), 3000);
    }
  };

  // Reset viewport-aware state when modal opens or mode switches
  useEffect(() => {
    if (!isOpen) return;
    setCurrentPage(1);
    setHasUserAdjustedZoom(false);
    if (typeof window !== 'undefined') {
      setShowSettingsSidebar(window.innerWidth >= 1024);
    }
    if (mode === 'excel') {
      setPaperSizeId('A4');
      setOrientation('landscape');
      setMarginPresetId('narrow');
      setShowHeader(false);
      setShowFooter(false);
      setShowMarginGuides(false);
      setHeaderText('');
      setFooterText('');
      setPageBgColor('#ffffff');
    }
  }, [isOpen, mode, excelTitle]);

  // Synchronize Word document settings when in Word mode & ensure Arabic fonts are ready before measuring pages
  useEffect(() => {
    if (isOpen && mode === 'word' && wordState) {
      const anyDoc = wordState as any;
      const resolved = resolveWordDocumentMetrics(wordState);
      const { showHeader: effHeader, showFooter: effFooter } = resolveWordEffectiveHeaderFooter(wordState);
      const hasEdgeMargins = Boolean(anyDoc.marginTopBottom || anyDoc.marginLeftRight);
      setPaperSizeId(anyDoc.pageSize || wordState.paperSize || 'A4');
      setOrientation(wordState.orientation || 'portrait');
      setMarginPresetId(hasEdgeMargins || wordState.margins === 'custom' ? 'custom' : (wordState.margins || 'fine_02'));
      setCustomMargins(resolved.marginsCm);
      setShowHeader(effHeader);
      setShowFooter(effFooter);
      setHeaderText(wordState.headerText || '');
      setFooterText(wordState.footerText || '');
      setPageBgColor(wordState.pageBgColor || '#ffffff');
      setPageBackground(wordState.pageBackground);
      setShowMarginGuides(wordState.showMarginGuides !== false);

      let cancelled = false;
      ensureDocumentFontsLoaded(extractDocumentFontNames(wordState), 2200).then(() => {
        if (!cancelled) setFontsVersion((v) => v + 1);
      }).catch(() => {});
      return () => {
        cancelled = true;
      };
    }
  }, [isOpen, mode, wordState]);

  // Observe preview canvas width & bottom dock height so mobile & desktop viewports auto-fit without clipping
  useEffect(() => {
    if (!isOpen) return;
    const el = previewCanvasRef.current;
    const dockEl = bottomDockRef.current;
    const updateSizes = () => {
      if (el && el.clientWidth > 0) {
        setCanvasViewportWidth(el.clientWidth);
      }
      if (dockEl) {
        const h = Math.ceil(dockEl.getBoundingClientRect().height);
        if (h > 0) setBottomDockHeight(h);
      }
    };
    updateSizes();
    if (typeof ResizeObserver !== 'undefined') {
      const ro = new ResizeObserver(updateSizes);
      if (el) ro.observe(el);
      if (dockEl) ro.observe(dockEl);
      return () => ro.disconnect();
    }
    window.addEventListener('resize', updateSizes);
    return () => window.removeEventListener('resize', updateSizes);
  }, [isOpen, showSettingsSidebar]);

  // Unified mathematical calculation of dimensions, scale, margins, and capacity
  const unifiedPaperMetrics = useMemo(() => {
    if (mode === 'word') {
      return resolveWordDocumentMetrics(wordState, {
        paperSize: paperSizeId,
        orientation,
        zoom,
        margins: marginPresetId,
        customMargins: marginPresetId === 'custom' ? customMargins : undefined,
        showHeader,
        showFooter,
      });
    }
    return calculateUnifiedPaperDimensionsAndScale({
      paperSize: paperSizeId,
      orientation,
      zoom,
      margins: marginPresetId,
      customMargins,
      showHeader: false,
      showFooter: false,
    });
  }, [
    mode,
    wordState,
    paperSizeId,
    orientation,
    zoom,
    marginPresetId,
    customMargins,
    showHeader,
    showFooter,
  ]);

  const fitWidthZoom = useMemo(() => {
    const horizontalPadding = canvasViewportWidth < 640 ? 24 : 72;
    const usableW = Math.max(220, canvasViewportWidth - horizontalPadding);
    const ratio = (usableW / Math.max(1, unifiedPaperMetrics.widthPx)) * 100;
    return Math.max(25, Math.min(110, Math.floor(ratio)));
  }, [canvasViewportWidth, unifiedPaperMetrics.widthPx]);

  useEffect(() => {
    if (isOpen && !hasUserAdjustedZoom) {
      setZoom(fitWidthZoom);
    }
  }, [isOpen, hasUserAdjustedZoom, fitWidthZoom]);

  // Current active paper spec from unified system
  const currentPaper = useMemo(() => {
    return PAPER_SIZES.find((p) => p.id.toLowerCase() === paperSizeId.toLowerCase()) || PAPER_SIZES[0];
  }, [paperSizeId]);

  // Effective Margins in Centimeters from unified metrics
  const effectiveMargins = unifiedPaperMetrics.marginsCm;

  // Multi-page content slices for Word mode - uses unified calculation for 100% parity with WordEditor & PDF Export
  const pageContents = useMemo(() => {
    if (mode !== 'word' || !wordState) return [stripSpellcheckMarkupFromHtml(wordState?.contentHtml || '')];
    const normalizedHtml = normalizeHtmlFontFamilies(stripSpellcheckMarkupFromHtml(wordState.contentHtml || ''));
    return calculateUnifiedDocumentPages(normalizedHtml, unifiedPaperMetrics);
  }, [mode, wordState, unifiedPaperMetrics, fontsVersion]);

  const wordPageNumberMap = useMemo(() => {
    if (mode !== 'word' || !wordState) return {};
    return computePageNumberMap(pageContents, wordState);
  }, [mode, wordState, pageContents]);

  // Exact populated bounds, column widths, merges, and DOM-measured pagination for Excel mode
  const excelPreviewLayout = useMemo(() => {
    if (mode !== 'excel' || !activeSheet) return null;
    const { maxRow, maxCol } = getExcelPrintBounds(activeSheet, includeEmptyCells);
    const { masterMap, coveredSet } = getExcelMergesLookup(activeSheet);
    const colWidthPcts = getExcelColumnWidthsPercent(activeSheet, maxCol, maxRow);

    let fontSizePt = 10;
    let cellPadding = '5px 7px';
    if (maxCol > 16) {
      fontSizePt = 7;
      cellPadding = '3px 4px';
    } else if (maxCol > 12) {
      fontSizePt = 8;
      cellPadding = '4px 5px';
    } else if (maxCol > 8) {
      fontSizePt = 9;
      cellPadding = '4px 6px';
    }

    const marginTopPx = Math.max(14, unifiedPaperMetrics.marginsPx.top);
    const marginBottomPx = Math.max(14, unifiedPaperMetrics.marginsPx.bottom);
    const marginLeftPx = Math.max(14, unifiedPaperMetrics.marginsPx.left);
    const marginRightPx = Math.max(14, unifiedPaperMetrics.marginsPx.right);
    const printableWidthPx = Math.max(200, unifiedPaperMetrics.widthPx - marginLeftPx - marginRightPx);
    const availableBodyHeightPx = Math.max(
      180,
      unifiedPaperMetrics.heightPx - marginTopPx - marginBottomPx
    );

    const pageRowGroups = paginateExcelRowsByHeight(
      activeSheet,
      maxRow,
      maxCol,
      colWidthPcts,
      printableWidthPx,
      availableBodyHeightPx,
      fontSizePt,
      cellPadding,
      excelFitMode,
      repeatHeaderRow,
      showGridlines
    );

    return {
      maxRow,
      maxCol,
      masterMap,
      coveredSet,
      colWidthPcts,
      fontSizePt,
      cellPadding,
      pageRowGroups,
    };
  }, [
    mode,
    activeSheet,
    includeEmptyCells,
    unifiedPaperMetrics,
    showHeader,
    showFooter,
    excelFitMode,
    repeatHeaderRow,
    showGridlines,
  ]);

  // Compute total pages estimate
  const totalPages = useMemo(() => {
    if (mode === 'word') {
      return Math.max(1, pageContents.length);
    }
    if (mode === 'excel' && excelPreviewLayout) {
      return Math.max(1, excelPreviewLayout.pageRowGroups.length);
    }
    return 1;
  }, [mode, pageContents.length, excelPreviewLayout]);

  useEffect(() => {
    if (currentPage > totalPages) {
      setCurrentPage(Math.max(1, totalPages));
    }
  }, [currentPage, totalPages]);

  // Sync active page indicator (صفحة X من N) with the most visible page in viewport via IntersectionObserver
  useEffect(() => {
    if (!isOpen || viewMode !== 'all') return;
    const rootEl = previewCanvasRef.current;
    if (!rootEl || typeof IntersectionObserver === 'undefined') return;

    const visibleHeights = new Map<number, number>();
    const observer = new IntersectionObserver(
      (entries) => {
        if (isProgrammaticScrollRef.current) return;
        for (const entry of entries) {
          const attr = entry.target.getAttribute('data-preview-page');
          const pNum = attr ? parseInt(attr, 10) : NaN;
          if (!Number.isFinite(pNum)) continue;
          visibleHeights.set(pNum, entry.isIntersecting ? entry.intersectionRect.height : 0);
        }
        let bestPage = 1;
        let maxVisibleHeight = -1;
        visibleHeights.forEach((h, pNum) => {
          if (h > maxVisibleHeight && h > 0) {
            maxVisibleHeight = h;
            bestPage = pNum;
          }
        });
        if (maxVisibleHeight > 0) {
          setCurrentPage((prev) => (prev !== bestPage ? bestPage : prev));
        }
      },
      {
        root: rootEl,
        threshold: [0, 0.1, 0.25, 0.4, 0.55, 0.7, 0.85, 1],
      }
    );

    for (let i = 0; i < totalPages; i++) {
      const pageEl = continuousPageRefs.current[i];
      if (pageEl) observer.observe(pageEl);
    }

    return () => observer.disconnect();
  }, [isOpen, viewMode, totalPages, zoom, paperSizeId, orientation, fontsVersion]);

  const scrollToPreviewPage = React.useCallback(
    (targetPage: number) => {
      const clamped = Math.max(1, Math.min(totalPages, targetPage));
      setCurrentPage(clamped);
      const container = previewCanvasRef.current;
      if (viewMode === 'all') {
        const targetEl = continuousPageRefs.current[clamped - 1];
        if (targetEl && container) {
          isProgrammaticScrollRef.current = true;
          if (programmaticScrollTimerRef.current) {
            window.clearTimeout(programmaticScrollTimerRef.current);
          }
          const containerRect = container.getBoundingClientRect();
          const targetRect = targetEl.getBoundingClientRect();
          const nextTop = Math.max(0, targetRect.top - containerRect.top + container.scrollTop - 10);
          container.scrollTo({ top: nextTop, behavior: 'smooth' });
          programmaticScrollTimerRef.current = window.setTimeout(() => {
            isProgrammaticScrollRef.current = false;
            programmaticScrollTimerRef.current = null;
          }, 550);
        }
      } else if (container) {
        container.scrollTo({ top: 0, behavior: 'smooth' });
      }
    },
    [totalPages, viewMode]
  );

  // Clear pending programmatic scroll timer on unmount
  useEffect(() => {
    return () => {
      if (programmaticScrollTimerRef.current) {
        window.clearTimeout(programmaticScrollTimerRef.current);
        programmaticScrollTimerRef.current = null;
      }
    };
  }, []);

  // Keyboard navigation support (< / > / PageUp / PageDown) synchronized with active page
  useEffect(() => {
    if (!isOpen) return;
    const onKeyDown = (e: KeyboardEvent) => {
      const tag = (e.target as HTMLElement | null)?.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
      if (e.key === 'ArrowLeft' || e.key === 'PageDown') {
        e.preventDefault();
        scrollToPreviewPage(currentPage + 1);
      } else if (e.key === 'ArrowRight' || e.key === 'PageUp') {
        e.preventDefault();
        scrollToPreviewPage(currentPage - 1);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isOpen, currentPage, scrollToPreviewPage]);

  const effectivePreviewDocState = useMemo<WordDocumentState | undefined>(() => {
    if (!wordState) return undefined;
    return {
      ...wordState,
      paperSize: paperSizeId as any,
      orientation,
      margins: marginPresetId === 'custom' ? 'custom' : (marginPresetId as any),
      customMargins: effectiveMargins,
      showHeader,
      showFooter,
      headerText,
      footerText,
      pageBgColor,
      pageBackground,
      showMarginGuides,
    };
  }, [
    wordState,
    paperSizeId,
    orientation,
    marginPresetId,
    effectiveMargins,
    showHeader,
    showFooter,
    headerText,
    footerText,
    pageBgColor,
    pageBackground,
    showMarginGuides,
  ]);

  const effectivePreviewSheetBgColor = useMemo(
    () => (mode === 'word' ? resolvePageBackground({ pageBgColor, pageBackground }).baseColor : pageBgColor),
    [mode, pageBgColor, pageBackground]
  );

  const handlePreviewTouchStart = (e: React.TouchEvent<HTMLElement>) => {
    if (e.touches.length !== 1) {
      touchSwipeRef.current = null;
      return;
    }
    const container = previewCanvasRef.current;
    const touch = e.touches[0];
    const scrollTop = container?.scrollTop ?? 0;
    const scrollLeft = container?.scrollLeft ?? 0;
    const clientHeight = container?.clientHeight ?? 0;
    const scrollHeight = container?.scrollHeight ?? 0;
    touchSwipeRef.current = {
      x: touch.clientX,
      y: touch.clientY,
      scrollTop,
      scrollLeft,
      atTop: scrollTop <= 4,
      atBottom: scrollTop + clientHeight >= scrollHeight - 8,
    };
  };

  const handlePreviewTouchEnd = (e: React.TouchEvent<HTMLElement>) => {
    const start = touchSwipeRef.current;
    touchSwipeRef.current = null;
    if (!start || e.changedTouches.length !== 1) return;
    const container = previewCanvasRef.current;
    const touch = e.changedTouches[0];
    const dx = touch.clientX - start.x;
    const dy = touch.clientY - start.y;
    const movedHorizScroll = container ? Math.abs(container.scrollLeft - start.scrollLeft) : 0;

    // Horizontal swipe navigation (< / >) when not panning wide zoomed content
    if (Math.abs(dx) > 64 && Math.abs(dx) > Math.abs(dy) * 1.45 && movedHorizScroll < 14) {
      if (dx < 0 && currentPage < totalPages) {
        scrollToPreviewPage(currentPage + 1);
      } else if (dx > 0 && currentPage > 1) {
        scrollToPreviewPage(currentPage - 1);
      }
      return;
    }

    // In single-page mode, swiping/pulling up at bottom edge advances to next page
    if (viewMode === 'single') {
      if (start.atBottom && dy < -58 && Math.abs(dy) > Math.abs(dx) * 1.25 && currentPage < totalPages) {
        scrollToPreviewPage(currentPage + 1);
      } else if (start.atTop && dy > 58 && Math.abs(dy) > Math.abs(dx) * 1.25 && currentPage > 1) {
        scrollToPreviewPage(currentPage - 1);
      }
    }
  };

  const handlePreviewScroll = () => {
    if (viewMode !== 'all' || isProgrammaticScrollRef.current) return;
    if (typeof IntersectionObserver !== 'undefined') return;
    const container = previewCanvasRef.current;
    if (!container) return;

    const containerRect = container.getBoundingClientRect();
    const focalY = containerRect.top + containerRect.height * 0.35;

    let bestPage = currentPage;
    let smallestDist = Number.POSITIVE_INFINITY;

    for (let i = 0; i < totalPages; i++) {
      const pageEl = continuousPageRefs.current[i];
      if (!pageEl) continue;
      const rect = pageEl.getBoundingClientRect();
      if (rect.top <= focalY && rect.bottom >= focalY) {
        bestPage = i + 1;
        break;
      }
      const dist = Math.min(Math.abs(rect.top - focalY), Math.abs(rect.bottom - focalY));
      if (dist < smallestDist) {
        smallestDist = dist;
        bestPage = i + 1;
      }
    }

    if (bestPage !== currentPage) {
      setCurrentPage(bestPage);
    }
  };

  if (!isOpen) return null;

  const isPortrait = orientation === 'portrait';

  // Paper dimensions in millimeters from unified metrics
  const paperWidthMm = unifiedPaperMetrics.widthMm;
  const paperHeightMm = unifiedPaperMetrics.heightMm;
  const scaleRatio = zoom / 100;
  const scaledPaperWidthPx = Math.round(unifiedPaperMetrics.widthPx * scaleRatio);
  const scaledPaperHeightPx = Math.round(unifiedPaperMetrics.heightPx * scaleRatio);

  const buildPdfExportOptions = (): PdfExportOptions => ({
    orientation,
    margins: (marginPresetId === 'custom' ? 'custom' : marginPresetId) as any,
    customMargins: effectiveMargins,
    paperSize: paperSizeId.toLowerCase() as any,
    includeHeaderFooter: mode === 'excel' ? false : (showHeader || showFooter),
    showHeader: mode === 'excel' ? false : showHeader,
    showFooter: mode === 'excel' ? false : showFooter,
    headerText: mode === 'excel' ? '' : headerText,
    footerText: mode === 'excel' ? '' : footerText,
    pageBgColor,
    colorMode,
    includeEmptyCells,
    excelFitMode,
    showGridlines,
    repeatHeaderRow,
    multiPageLayout,
    pageRangeMode,
    customPageRange: pageRangeMode === 'custom' ? customPageRange : undefined,
    currentPage,
    onProgress: (current, total) => setExportProgress({ current, total }),
  });

  // Toggle print margin guides inside preview only (isolated from document state)
  const handleToggleMarginGuides = () => {
    const next = !showMarginGuides;
    setShowMarginGuides(next);
  };



  // Apply layout changes back to document
  const handleApplyToDocument = () => {
    if (onUpdateWordState && mode === 'word') {
      onUpdateWordState({
        paperSize: paperSizeId as any,
        orientation,
        margins: marginPresetId === 'custom' ? 'custom' : (marginPresetId as any),
        customMargins: effectiveMargins,
        showHeader,
        showFooter,
        headerText,
        footerText,
        pageBgColor,
        pageBackground,
        showMarginGuides,
      });
      setAppliedNotification(true);
      setTimeout(() => setAppliedNotification(false), 2500);
    }
  };

  const getMergedWordStateForExport = (): WordDocumentState | undefined => effectivePreviewDocState;

  // Save PDF directly to Android Storage (isolated from document state)
  const handleSaveToAndroidFolder = async () => {
    setIsExporting(true);
    setExportProgress(null);
    try {
      if (typeof document !== 'undefined' && document.fonts?.ready) {
        await document.fonts.ready.catch(() => {});
      }
      if (typeof window !== 'undefined' && typeof window.requestAnimationFrame === 'function') {
        await new Promise<void>((r) => window.requestAnimationFrame(() => r()));
      }
      const options = buildPdfExportOptions();
      const title = (mode === 'word' ? (wordState?.title || 'مستند') : excelTitle).replace(/\.[^/.]+$/, '');
      const filename = `${title}.pdf`;
      let blob: Blob;
      const mergedWord = getMergedWordStateForExport();
      if (mode === 'word' && mergedWord) {
        blob = await generateWordPdfBlob(mergedWord, options);
      } else {
        blob = await generateExcelPdfBlob(excelTitle, activeSheet, options);
      }

      const base64Data = await blobToBase64(blob);
      const res = await fileSystemService.saveDocumentFile(filename, base64Data);
      if (!Capacitor.isNativePlatform()) {
        await downloadBlob(blob, filename);
      }

      if (res.success) {
        onToast?.(`تم حفظ ملف PDF في مسار أندرويد المعتمد: ${TARGET_ANDROID_DIRECTORY}${filename} ✓`, 'both');
      } else {
        if (Capacitor.isNativePlatform()) {
          await downloadBlob(blob, filename);
        }
        onToast?.(`تم تنزيل مستند PDF بنجاح: ${filename} ✓`, 'local');
      }
    } catch (e: any) {
      console.error('Save to Android error:', e);
      onToast?.('تعذر الحفظ المباشر، تم تنزيل المستند احتياطياً', 'local');
    } finally {
      setIsExporting(false);
      setExportProgress(null);
    }
  };

  // Direct print action (isolated from document state)
  const handleExecutePrint = async () => {
    // If PDF printer selected, route directly to PDF export
    if (selectedPrinterId === 'pdf_printer') {
      handleExecuteExportPdf();
      return;
    }

    // If Share destination selected (WhatsApp)
    if (selectedPrinterId === 'share_dest') {
      handleSharePdfNow('whatsapp');
      return;
    }

    // If Bluetooth selected
    if (selectedPrinterId === 'bluetooth') {
      handleSharePdfNow('bluetooth');
      return;
    }

    // If Download folder selected
    if (selectedPrinterId === 'download_folder') {
      handleSaveToAndroidFolder();
      return;
    }

    // If Scan snapshot selected
    if (selectedPrinterId === 'scan_snapshot') {
      handleCapturePreviewScreenshot();
      return;
    }

    if (onPrint) {
      onPrint();
      return;
    }

    if (mode === 'word' && wordState) {
      await ensureDocumentFontsLoaded(extractDocumentFontNames(wordState), 2200);
      await customDocumentPrintHandler(
        {
          ...wordState,
          paperSize: paperSizeId as any,
          orientation,
          margins: (marginPresetId === 'custom' ? 'custom' : marginPresetId) as any,
          customMargins: effectiveMargins,
          showHeader,
          showFooter,
          headerText,
          footerText,
          pageBgColor,
          pageBackground,
        },
        {
          paperSize: paperSizeId,
          orientation,
          margins: marginPresetId,
          customMargins: effectiveMargins,
          colorMode,
          showHeader,
          showFooter,
          headerText,
          footerText,
          watermarkText: wordState.watermarkText,
          currentPage,
          totalPages,
          copies,
          pageRangeMode,
          customPageRange,
          duplexMode,
        }
      );
      return;
    }

    if (mode === 'excel' && activeSheet) {
      printExcelDocument(excelTitle, activeSheet, {
        orientation,
        paperSize: paperSizeId,
        margins: `${effectiveMargins.top}cm ${effectiveMargins.right}cm ${effectiveMargins.bottom}cm ${effectiveMargins.left}cm`,
        showGridlines,
        repeatHeaderRow,
        excelFitMode,
        colorMode,
        includeEmptyCells,
        showHeader: false,
        showFooter: false,
        headerText: '',
        footerText: '',
        copies,
      });
      return;
    }
  };

  // Direct PDF Export from Preview (isolated from document state)
  const handleExecuteExportPdf = async () => {
    setIsExporting(true);
    setExportProgress(null);
    try {
      if (typeof document !== 'undefined' && document.fonts?.ready) {
        await document.fonts.ready.catch(() => {});
      }
      if (typeof window !== 'undefined' && typeof window.requestAnimationFrame === 'function') {
        await new Promise<void>((r) => window.requestAnimationFrame(() => r()));
      }
      const options = buildPdfExportOptions();
      const title = (mode === 'word' ? (wordState?.title || 'مستند') : excelTitle).replace(/\.[^/.]+$/, '');
      const filename = `${title}.pdf`;
      const mergedWord = getMergedWordStateForExport();
      if (onExportPdf) {
        await onExportPdf(options, filename, mergedWord);
      } else {
        let blob: Blob;
        if (mode === 'word' && mergedWord) {
          blob = await generateWordPdfBlob(mergedWord, options);
        } else {
          blob = await generateExcelPdfBlob(excelTitle, activeSheet, options);
        }
        await downloadBlob(blob, filename);
      }
      onToast?.(`تم تصدير وحفظ مستند PDF بنجاح: ${filename} ✓`, 'local');
    } catch (err) {
      console.error('PDF export error:', err);
      onToast?.('تعذر تصدير ملف PDF المطابق للمعاينة — يرجى إعادة المحاولة', 'local');
    } finally {
      setIsExporting(false);
      setExportProgress(null);
    }
  };

  // Direct PDF Share Action (isolated from document state)
  const handleSharePdfNow = async (targetApp: 'system' | 'whatsapp' | 'bluetooth' = 'system') => {
    setIsExporting(true);
    setExportProgress(null);
    try {
      if (typeof document !== 'undefined' && document.fonts?.ready) {
        await document.fonts.ready.catch(() => {});
      }
      if (typeof window !== 'undefined' && typeof window.requestAnimationFrame === 'function') {
        await new Promise<void>((r) => window.requestAnimationFrame(() => r()));
      }
      const options = buildPdfExportOptions();
      const title = (mode === 'word' ? (wordState?.title || 'مستند') : excelTitle).replace(/\.[^/.]+$/, '');
      const filename = `${title}.pdf`;
      let blob: Blob;
      const mergedWord = getMergedWordStateForExport();
      if (mode === 'word' && mergedWord) {
        blob = await generateWordPdfBlob(mergedWord, options);
      } else {
        blob = await generateExcelPdfBlob(excelTitle, activeSheet, options);
      }
      const res = await shareDocument(blob, filename, `مشاركة مستند PDF: ${filename}`, targetApp);
      if (res.success) {
        onToast?.(
          `تمت مشاركة ${filename} بنجاح عبر ${
            targetApp === 'whatsapp' ? 'واتساب' : targetApp === 'bluetooth' ? 'البلوتوث' : 'تطبيقات النظام'
          } ✓`,
          'local'
        );
      }
    } catch (e: any) {
      if (e?.name !== 'AbortError') {
        console.error('Share PDF error:', e);
      }
    } finally {
      setIsExporting(false);
      setExportProgress(null);
    }
  };


  // Page number positioning helpers matching WordEditor 1:1
  const renderPreviewPageNumberPill = (pageIndex: number, isTop: boolean) => {
    if (mode !== 'word' || !wordState) return null;
    const label = formatPageNumberLabel(pageIndex, totalPages, wordState, wordPageNumberMap);
    if (!label) return null;
    const pos = wordState.pageNumbering?.position || 'bottom-center';
    if (isTop && !pos.startsWith('top')) return null;
    if (!isTop && pos.startsWith('top')) return null;

    const posClass = isTop
      ? (pos === 'top-center'
          ? 'absolute left-1/2 -translate-x-1/2'
          : pos === 'top-left'
          ? 'mr-auto ml-1'
          : 'mr-3')
      : (pos === 'bottom-center'
          ? 'absolute left-1/2 -translate-x-1/2'
          : pos === 'bottom-left'
          ? 'mr-auto ml-1'
          : 'mr-3');

    return (
      <div
        className={`flex items-center gap-1 font-bold text-slate-700 text-[11px] shrink-0 bg-slate-100/95 px-2.5 py-0.5 rounded-full border border-slate-300/90 select-none shadow-2xs z-20 ${posClass}`}
      >
        <span className="text-blue-700 font-bold font-sans">{label}</span>
      </div>
    );
  };

  const renderFloatingEdgePageNumber = (pageIndex: number, isTop: boolean) => {
    if (mode !== 'word' || !wordState || wordState.pageNumbering?.enabled !== true) return null;
    const label = formatPageNumberLabel(pageIndex, totalPages, wordState, wordPageNumberMap);
    if (!label) return null;
    const pos = wordState.pageNumbering?.position || 'bottom-center';
    if (isTop && !pos.startsWith('top')) return null;
    if (!isTop && pos.startsWith('top')) return null;

    const justify =
      pos.endsWith('right')
        ? 'flex-start'
        : pos.endsWith('left')
        ? 'flex-end'
        : 'center';

    return (
      <div
        dir={unifiedPaperMetrics.capacity.direction}
        style={{
          position: 'absolute',
          ...(isTop ? { top: '2px' } : { bottom: '2px' }),
          left: `${effectiveMargins.left}cm`,
          right: `${effectiveMargins.right}cm`,
          display: 'flex',
          alignItems: 'center',
          justifyContent: justify,
          pointerEvents: 'none',
          zIndex: 20,
        }}
      >
        <span
          style={{
            display: 'inline-flex',
            alignItems: 'center',
            fontWeight: 700,
            color: '#1d4ed8',
            fontSize: '9.5px',
            background: 'rgba(241, 245, 249, 0.95)',
            padding: '1px 8px',
            borderRadius: '9999px',
            border: '1px solid rgba(203, 213, 225, 0.9)',
            whiteSpace: 'nowrap',
            fontFamily: "'Cairo', sans-serif",
          }}
        >
          {label}
        </span>
      </div>
    );
  };

  // Render content of specific page
  const renderDocumentPageContent = (pageIdx: number) => {
    if (mode === 'word' && wordState) {
      const pageHtml = normalizeHtmlFontFamilies(
        stripSpellcheckMarkupFromHtml(pageContents[pageIdx] || pageContents[0] || wordState.contentHtml || '')
      );

      return (
        <>
          <style>{`
            ${buildUnifiedWordContentCss('.preview-word-content', unifiedPaperMetrics)}
            .preview-word-content table:not([style*="border: none"]):not([style*="border:none"]) { border: 1px solid #cbd5e1; }
            .preview-word-content td:not([style*="border"]), .preview-word-content th:not([style*="border"]) { border: 1px solid #cbd5e1; padding: 6px; }
            .preview-word-content tr { break-inside: avoid !important; page-break-inside: avoid !important; }
          `}</style>
          <div
            dir={unifiedPaperMetrics.capacity.direction}
            className="preview-word-content max-w-none break-words"
            style={{
              fontFamily: unifiedPaperMetrics.capacity.fontFamily,
              fontWeight: unifiedPaperMetrics.capacity.fontWeight,
              fontVariationSettings: `"wght" ${Math.min(900, Math.max(100, parseInt(unifiedPaperMetrics.capacity.fontWeight || '400', 10) || 400))}`,
              fontSize: `${unifiedPaperMetrics.capacity.fontSizePt}pt`,
              lineHeight: unifiedPaperMetrics.capacity.lineSpacing,
              direction: unifiedPaperMetrics.capacity.direction,
              unicodeBidi: 'isolate',
              textAlign: unifiedPaperMetrics.capacity.textAlign as any,
              wordSpacing: unifiedPaperMetrics.capacity.wordSpacingCss,
              letterSpacing: unifiedPaperMetrics.capacity.letterSpacingCss,
              fontVariantLigatures: 'normal common-ligatures contextual',
              fontFeatureSettings: '"kern" 1, "liga" 1, "calt" 1',
              color: wordState.textColor || '#000000',
              overflowWrap: 'break-word',
              wordBreak: 'normal',
              whiteSpace: 'normal',
            }}
            dangerouslySetInnerHTML={{ __html: pageHtml }}
          />
        </>
      );
    }

    if (mode === 'excel' && activeSheet && excelPreviewLayout) {
      const { maxCol, masterMap, coveredSet, colWidthPcts, fontSizePt, cellPadding, pageRowGroups } = excelPreviewLayout;
      const cols = Array.from({ length: maxCol }, (_, i) => colIndexToLetter(i));
      const rowNumbers = pageRowGroups[pageIdx] || pageRowGroups[0] || [1];
      const defaultBorderColor = showGridlines ? '#cbd5e1' : 'transparent';
      const colStats = computeExcelColNumericStats(activeSheet);

      const resolvePreviewCellBorder = (cell: any): React.CSSProperties => {
        const base = `1px solid ${defaultBorderColor}`;
        if (!cell?.borderStyle || cell.borderStyle === 'none') {
          return { border: base };
        }
        const c = cell.borderColor || '#334155';
        if (cell.borderStyle === 'double_bottom') {
          return { border: base, borderBottom: `3px double ${c}` };
        }
        if (cell.borderStyle === 'box') {
          return { border: `2px solid ${c}` };
        }
        if (cell.borderStyle === 'all') {
          return { border: `1px solid ${c}` };
        }
        if (cell.borderStyle === 'bottom') {
          return { border: base, borderBottom: `2px solid ${c}` };
        }
        return { border: base };
      };

      const fitScaleEst =
        excelFitMode === 'fit-sheet' && rowNumbers.length > 22
          ? Math.max(0.55, Math.min(1, 22 / rowNumbers.length))
          : 1;

      return (
        <div className="overflow-hidden flex flex-col h-full justify-start" dir="rtl">
          <div className="flex-1 overflow-hidden">
            <div
              style={{
                width: fitScaleEst < 1 ? `${Math.round(100 / fitScaleEst)}%` : '100%',
                transform: fitScaleEst < 1 ? `scale(${fitScaleEst})` : undefined,
                transformOrigin: 'top right',
              }}
            >
              <table
                className="w-full border-collapse text-right bg-white"
                style={{
                  fontFamily: resolveFontStack(undefined, 'excel'),
                  fontSize: `${fontSizePt}pt`,
                  tableLayout: 'fixed',
                  border: `1px solid ${defaultBorderColor}`,
                }}
              >
                <colgroup>
                  {colWidthPcts.map((pct, cIdx) => (
                    <col key={cIdx} style={{ width: `${pct}%` }} />
                  ))}
                </colgroup>
                <tbody>
                  {rowNumbers.map((rowNum) => {
                    const rowHeightPx = getExcelScaledRowHeightPx(activeSheet, rowNum);
                    const rowHasWrap = cols.some((col) => Boolean(activeSheet.data[`${col}${rowNum}`]?.wrapText));
                    return (
                      <tr
                        key={rowNum}
                        style={
                          rowHasWrap
                            ? { minHeight: `${rowHeightPx}px` }
                            : { height: `${rowHeightPx}px`, minHeight: `${rowHeightPx}px` }
                        }
                      >
                        {cols.map((col) => {
                          const addr = `${col}${rowNum}`;
                          if (coveredSet.has(addr)) return null;
                          const merge = masterMap.get(addr);
                          const cell = activeSheet.data[addr];
                          const val = getExcelFormattedCellValue(cell, activeSheet.data);
                          const condStyle = getExcelConditionalCellStyle(activeSheet, addr, cell, colStats);
                          const cellFontPt = getExcelScaledCellFontSizePt(cell, fontSizePt);
                          return (
                            <td
                              key={col}
                              colSpan={merge && merge.colspan > 1 ? merge.colspan : undefined}
                              rowSpan={merge && merge.rowspan > 1 ? merge.rowspan : undefined}
                              style={{
                                ...resolvePreviewCellBorder(cell),
                                padding: cellPadding,
                                paddingRight: cell?.indent && cell.indent > 0 ? `${cell.indent * 10 + 7}px` : undefined,
                                fontFamily: resolveFontStack(cell?.fontFamily, 'excel'),
                                fontSize: `${cellFontPt}pt`,
                                fontWeight: cell?.bold ? 'bold' : 'normal',
                                fontStyle: cell?.italic ? 'italic' : 'normal',
                                textDecoration: getExcelCellTextDecoration(cell),
                                backgroundColor: cell?.bg || condStyle.bg || (rowNum % 2 === 0 ? '#fafbfc' : '#ffffff'),
                                color: cell?.color || condStyle.color || '#0f172a',
                                textAlign: getExcelCellDefaultAlign(cell, val, Boolean(merge)),
                                verticalAlign: cell?.valign || 'middle',
                                direction: cell?.direction || undefined,
                                whiteSpace: 'pre-wrap',
                                wordBreak: 'break-word',
                                overflowWrap: 'anywhere',
                                lineHeight: 1.4,
                              }}
                            >
                              {val !== '' ? val : '\u00A0'}
                            </td>
                          );
                        })}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      );
    }
    return null;
  };

  const renderDestinationIcon = (id: string, className = "w-2.5 h-2.5") => {
    switch (id) {
      case 'pdf_printer':
        return <Download className={`${className} text-amber-300`} />;
      case 'system_default':
        return <Printer className={`${className} text-blue-300`} />;
      case 'share_dest':
        return <MessageSquare className={`${className} text-emerald-300`} />;
      case 'bluetooth':
        return <Bluetooth className={`${className} text-indigo-300`} />;
      case 'download_folder':
        return <HardDrive className={`${className} text-teal-300`} />;
      case 'cloud_print':
        return <Globe className={`${className} text-sky-300`} />;
      case 'scan_snapshot':
        return <Camera className={`${className} text-purple-300`} />;
      default:
        return <Printer className={`${className} text-slate-300`} />;
    }
  };

  return (
    <div 
      className={`fixed inset-0 h-[100dvh] z-50 flex flex-col bg-slate-950 text-slate-100 select-none animate-in fade-in overflow-hidden ${isFullscreen ? 'p-0' : ''}`}
      style={{ '--preview-dock-height': `${bottomDockHeight}px` } as React.CSSProperties}
      dir="rtl"
    >
      {/* شريط المعاينة السريع العلوي: معلومات الورقة ومؤشر الصفحة النشطة وزر إظهار/إخفاء حدود الطباعة */}
      <div
        className="print-preview-top-bar no-print bg-slate-900/95 border-b border-slate-800 px-3 py-1.5 flex items-center justify-between gap-2 text-[11px] shrink-0"
        dir="rtl"
      >
        <div className="flex items-center gap-2 text-slate-300 truncate min-w-0">
          <span className="font-bold text-slate-200 truncate">
            {paperSizeId} • {isPortrait ? 'عمودي' : 'أفقي'}
          </span>
          <span className="text-slate-600" aria-hidden="true">·</span>
          <span className="font-bold text-amber-300 shrink-0">
            صفحة {currentPage} من {totalPages}
          </span>
          <span className="text-slate-600 hidden sm:inline" aria-hidden="true">|</span>
          <span className="text-slate-400 hidden sm:inline">
            الهوامش: {effectiveMargins.top} / {effectiveMargins.right} / {effectiveMargins.bottom} / {effectiveMargins.left} سم
          </span>
        </div>

        <button
          type="button"
          id="print-preview-toggle-margin-guides"
          onClick={handleToggleMarginGuides}
          aria-pressed={showMarginGuides}
          className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg border text-[11px] font-bold transition cursor-pointer shrink-0 ${
            showMarginGuides
              ? 'bg-indigo-600/25 text-indigo-200 border-indigo-400/60 hover:bg-indigo-600/40'
              : 'bg-slate-800 text-slate-300 border-slate-700 hover:bg-slate-700'
          }`}
          title={showMarginGuides ? 'إخفاء حدود الطباعة المتقطعة' : 'إظهار حدود الطباعة المتقطعة'}
        >
          {showMarginGuides ? (
            <Eye className="w-3.5 h-3.5 text-indigo-300 shrink-0" />
          ) : (
            <EyeOff className="w-3.5 h-3.5 text-slate-400 shrink-0" />
          )}
          <span>{showMarginGuides ? 'إخفاء حدود الطباعة' : 'إظهار حدود الطباعة'}</span>
        </button>
      </div>

      {/* 2. Main Content Split: Settings Sidebar + Realistic WYSIWYG Canvas */}
      <div className="flex-1 min-h-0 flex overflow-hidden relative">
        {/* ================= SETTINGS SIDEBAR (Slide-over on mobile above bottom dock, docked on lg+) ================= */}
        {showSettingsSidebar && (
          <aside className="fixed lg:static top-0 max-lg:bottom-[var(--preview-dock-height,98px)] lg:inset-y-auto right-0 z-30 w-[86vw] max-w-sm lg:w-96 bg-slate-900 border-l border-slate-800 flex flex-col shrink-0 overflow-y-auto p-4 space-y-4 shadow-2xl text-xs">
            <div className="flex lg:hidden items-center justify-between pb-2 border-b border-slate-800">
              <span className="font-bold text-slate-200 flex items-center gap-1.5">
                <Sliders className="w-3.5 h-3.5 text-blue-400" />
                <span>إعدادات المعاينة والطباعة</span>
              </span>
              <button
                type="button"
                onClick={() => setShowSettingsSidebar(false)}
                className="p-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-300 cursor-pointer"
                title="إخفاء اللوحة الجانبية"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            {/* Sidebar Tabs Switcher: "تحديد الطابعة والطباعة" vs "تخطيط الصفحة والورق" */}
            <div className="flex items-center bg-slate-800/90 rounded-xl p-1 border border-slate-700 shrink-0">
              <button
                onClick={() => setActiveSidebarTab('printer')}
                className={`flex-1 py-1.5 rounded-lg font-bold flex items-center justify-center gap-1.5 transition ${
                  activeSidebarTab === 'printer'
                    ? 'bg-blue-600 text-white shadow-sm'
                    : 'text-slate-400 hover:text-slate-200'
                }`}
              >
                <Printer className="w-3.5 h-3.5" />
                <span>تحديد الطابعة</span>
              </button>
              <button
                onClick={() => setActiveSidebarTab('layout')}
                className={`flex-1 py-1.5 rounded-lg font-bold flex items-center justify-center gap-1.5 transition ${
                  activeSidebarTab === 'layout'
                    ? 'bg-blue-600 text-white shadow-sm'
                    : 'text-slate-400 hover:text-slate-200'
                }`}
              >
                <Sliders className="w-3.5 h-3.5" />
                <span>إعدادات الورق والتخطيط</span>
              </button>
            </div>

            {appliedNotification && (
              <div className="bg-emerald-950 border border-emerald-700 text-emerald-200 px-3 py-2 rounded-xl text-xs flex items-center gap-2 animate-in fade-in">
                <Check className="w-4 h-4 text-emerald-400" />
                <span>تم تحديث إعدادات المستند بنجاح!</span>
              </div>
            )}

            {/* TAB 1: PRINTER SELECTION & PRINT SETTINGS (تحديد الطابعة) */}
            {activeSidebarTab === 'printer' && (
              <div className="space-y-3.5 animate-in fade-in">
                {/* 1. Printer Device Selector matching "تحديد الطابعة.jpg" */}
                <div className="bg-slate-800/60 p-3 rounded-2xl border border-slate-700/60 space-y-2.5">
                  <div className="flex items-center justify-between">
                    <label className="font-bold text-slate-200 text-xs flex items-center gap-1.5">
                      <Printer className="w-4 h-4 text-blue-400" />
                      <span>تحديد الطابعة (Select Printer):</span>
                    </label>
                    <span className="text-[10px] text-emerald-400 font-bold bg-emerald-950/80 px-2 py-0.5 rounded border border-emerald-800">
                      جاهزة 🟢
                    </span>
                  </div>

                  <div className="space-y-1.5">
                    {PRINTERS_LIST.map((pr) => {
                      const isSelected = selectedPrinterId === pr.id;
                      return (
                        <button
                          key={pr.id}
                          onClick={() => setSelectedPrinterId(pr.id)}
                          className={`w-full text-right p-2.5 rounded-xl border transition text-xs flex items-center justify-between cursor-pointer ${
                            isSelected
                              ? 'bg-blue-600 text-white border-blue-400 shadow-md ring-1 ring-blue-300'
                              : 'bg-slate-800 hover:bg-slate-750 text-slate-300 border-slate-700'
                          }`}
                        >
                          <div className="flex items-center gap-2">
                            <div className={`w-7 h-7 rounded-lg flex items-center justify-center ${
                              isSelected ? 'bg-blue-700 text-white' : 'bg-slate-700 text-slate-300'
                            }`}>
                              {renderDestinationIcon(pr.id, "w-4 h-4")}
                            </div>
                            <div>
                              <div className="font-bold text-[11px]">{pr.name}</div>
                              <div className={`text-[9px] ${isSelected ? 'text-blue-100' : 'text-slate-400'}`}>
                                {pr.status}
                              </div>
                            </div>
                          </div>
                          {isSelected && <Check className="w-4 h-4 text-white shrink-0" />}
                        </button>
                      );
                    })}
                  </div>
                </div>

                {/* 2. Copies & Duplex */}
                <div className="bg-slate-800/60 p-3 rounded-2xl border border-slate-700/60 space-y-2.5">
                  <div className="flex items-center justify-between">
                    <span className="font-bold text-slate-200 text-xs">عدد النسخ (Copies):</span>
                    <div className="flex items-center gap-1.5 bg-slate-900 border border-slate-700 rounded-lg p-1">
                      <button
                        onClick={() => setCopies((c) => Math.max(1, c - 1))}
                        className="w-6 h-6 rounded bg-slate-800 hover:bg-slate-700 text-white flex items-center justify-center font-bold"
                      >
                        -
                      </button>
                      <input
                        type="number"
                        min="1"
                        max="99"
                        value={copies}
                        onChange={(e) => setCopies(Math.max(1, parseInt(e.target.value) || 1))}
                        className="w-10 text-center bg-transparent font-mono font-bold text-white text-xs focus:outline-none"
                      />
                      <button
                        onClick={() => setCopies((c) => Math.min(99, c + 1))}
                        className="w-6 h-6 rounded bg-slate-800 hover:bg-slate-700 text-white flex items-center justify-center font-bold"
                      >
                        +
                      </button>
                    </div>
                  </div>

                  {/* Duplex Printing */}
                  <div className="pt-2 border-t border-slate-700/60 flex items-center justify-between">
                    <span className="text-[11px] text-slate-300">الطباعة على الوجهين:</span>
                    <div className="flex items-center gap-1">
                      <button
                        onClick={() => setDuplexMode('single')}
                        className={`px-2 py-1 rounded text-[10px] font-bold transition ${
                          duplexMode === 'single'
                            ? 'bg-blue-600 text-white'
                            : 'bg-slate-800 text-slate-400 hover:text-white'
                        }`}
                      >
                        وجه واحد
                      </button>
                      <button
                        onClick={() => setDuplexMode('duplex')}
                        className={`px-2 py-1 rounded text-[10px] font-bold transition ${
                          duplexMode === 'duplex'
                            ? 'bg-blue-600 text-white'
                            : 'bg-slate-800 text-slate-400 hover:text-white'
                        }`}
                      >
                        على الوجهين
                      </button>
                    </div>
                  </div>
                </div>

                {/* 3. Page Range (نطاق الصفحات) */}
                <div className="bg-slate-800/60 p-3 rounded-2xl border border-slate-700/60 space-y-2">
                  <span className="font-bold text-slate-200 text-xs block">نطاق الصفحات المراد طباعتها:</span>
                  <div className="grid grid-cols-3 gap-1.5">
                    <button
                      onClick={() => setPageRangeMode('all')}
                      className={`p-2 rounded-xl border text-center transition font-bold text-[10px] ${
                        pageRangeMode === 'all'
                          ? 'bg-blue-600 text-white border-blue-400 shadow-2xs'
                          : 'bg-slate-800 text-slate-300 border-slate-700 hover:bg-slate-750'
                      }`}
                    >
                      كافة الصفحات
                      <div className="text-[8px] opacity-80">(1 إلى {totalPages})</div>
                    </button>
                    <button
                      onClick={() => setPageRangeMode('current')}
                      className={`p-2 rounded-xl border text-center transition font-bold text-[10px] ${
                        pageRangeMode === 'current'
                          ? 'bg-blue-600 text-white border-blue-400 shadow-2xs'
                          : 'bg-slate-800 text-slate-300 border-slate-700 hover:bg-slate-750'
                      }`}
                    >
                      الصفحة الحالية
                      <div className="text-[8px] opacity-80">(صفحة {currentPage})</div>
                    </button>
                    <button
                      onClick={() => setPageRangeMode('custom')}
                      className={`p-2 rounded-xl border text-center transition font-bold text-[10px] ${
                        pageRangeMode === 'custom'
                          ? 'bg-blue-600 text-white border-blue-400 shadow-2xs'
                          : 'bg-slate-800 text-slate-300 border-slate-700 hover:bg-slate-750'
                      }`}
                    >
                      نطاق مخصص
                      <div className="text-[8px] opacity-80">(مثال: 1-2)</div>
                    </button>
                  </div>

                  {pageRangeMode === 'custom' && (
                    <div className="pt-1">
                      <input
                        type="text"
                        value={customPageRange}
                        onChange={(e) => setCustomPageRange(e.target.value)}
                        placeholder="أدخل أرقام الصفحات (مثال: 1, 2-3)"
                        className="w-full bg-slate-900 border border-slate-700 rounded-lg px-2.5 py-1 text-slate-200 text-xs focus:outline-none focus:border-blue-500 text-left font-mono"
                        dir="ltr"
                      />
                    </div>
                  )}
                </div>

                {/* 4. Color Mode & Quality */}
                <div className="bg-slate-800/60 p-3 rounded-2xl border border-slate-700/60 space-y-2.5">
                  <div className="flex items-center justify-between">
                    <span className="font-bold text-slate-200 text-xs">نمط الألوان:</span>
                    <div className="flex items-center gap-1">
                      <button
                        onClick={() => setColorMode('color')}
                        className={`px-2.5 py-1 rounded-lg text-[10px] font-bold transition flex items-center gap-1 ${
                          colorMode === 'color'
                            ? 'bg-gradient-to-r from-blue-600 to-indigo-600 text-white shadow-2xs'
                            : 'bg-slate-800 text-slate-400 hover:text-white'
                        }`}
                      >
                        <span>🎨 ملون كامل</span>
                      </button>
                      <button
                        onClick={() => setColorMode('grayscale')}
                        className={`px-2.5 py-1 rounded-lg text-[10px] font-bold transition flex items-center gap-1 ${
                          colorMode === 'grayscale'
                            ? 'bg-slate-700 text-white shadow-2xs border border-slate-500'
                            : 'bg-slate-800 text-slate-400 hover:text-white'
                        }`}
                      >
                        <span>⚪ أسود وأبيض</span>
                      </button>
                    </div>
                  </div>

                  <div className="pt-2 border-t border-slate-700/60 flex items-center justify-between">
                    <span className="text-[11px] text-slate-300">دقة وجودة الطباعة:</span>
                    <select
                      value={printQuality}
                      onChange={(e) => setPrintQuality(e.target.value as any)}
                      className="bg-slate-900 border border-slate-700 rounded-lg px-2 py-1 text-[11px] text-slate-200 focus:outline-none cursor-pointer"
                    >
                      <option value="high">عالية الدقة (600 DPI)</option>
                      <option value="normal">قياسية (300 DPI)</option>
                      <option value="draft">مسودة سريعة (150 DPI)</option>
                    </select>
                  </div>
                </div>

                {/* 5. ميزة التقاط لقطة شاشة الصفحة المعاينة (لقطة الصفحة 📸) */}
                <div className="bg-gradient-to-r from-slate-900 via-slate-800/90 to-teal-950/60 border border-teal-800/60 rounded-2xl p-3 space-y-2.5">
                  <div className="flex items-center justify-between">
                    <div className="flex items-center gap-2">
                      <div className="w-7 h-7 rounded-lg bg-teal-600/30 flex items-center justify-center text-teal-300">
                        <Camera className="w-4 h-4" />
                      </div>
                      <div>
                        <h4 className="text-xs font-bold text-white flex items-center gap-1.5">
                          <span>لقطة شاشة الورقة المعاينة للطباعة 📸</span>
                        </h4>
                        <p className="text-[10px] text-teal-200/80">
                          بدقة 300 نقطة في البوصة مقصوصة تماماً على مقاس الورقة
                        </p>
                      </div>
                    </div>
                    <span className="text-[10px] bg-teal-500/20 text-teal-300 border border-teal-500/40 px-2 py-0.5 rounded-full font-mono font-bold">
                      300 DPI
                    </span>
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-2 pt-1">
                    <button
                      onClick={handleCapturePreviewScreenshot}
                      disabled={isCapturingScreenshot}
                      className="py-2 px-2.5 rounded-xl bg-teal-600 hover:bg-teal-500 text-white font-bold flex items-center justify-center gap-1.5 shadow-md transition active:scale-95 cursor-pointer text-xs disabled:opacity-50"
                      title="فتح نافذة المعاينة مع أدوات التنزيل والمشاركة والطباعة"
                    >
                      <Camera className="w-3.5 h-3.5" />
                      <span>{isCapturingScreenshot ? 'جاري الالتقاط...' : 'معاينة اللقطة 📸'}</span>
                    </button>

                    <button
                      onClick={handleDirectPngSave}
                      className="py-2 px-2.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 font-bold flex items-center justify-center gap-1.5 transition active:scale-95 cursor-pointer text-xs"
                      title="حفظ وتنزيل فوري بصيغة PNG فائقة النقاء 300 DPI"
                    >
                      <Download className="w-3.5 h-3.5 text-emerald-400" />
                      <span>تحميل PNG فوري 🖼️</span>
                    </button>

                    <button
                      onClick={handleDirectJpgSave}
                      className="py-2 px-2.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 font-bold flex items-center justify-center gap-1.5 transition active:scale-95 cursor-pointer text-xs"
                      title="حفظ وتنزيل فوري بصيغة JPG خفيفة"
                    >
                      <Download className="w-3.5 h-3.5 text-blue-400" />
                      <span>تحميل JPG فوري 📸</span>
                    </button>
                  </div>
                </div>

                {/* 6. تحديد واختيار مجلد الحفظ في وحدة التخزين أندرويد للهاتف الجوال أو SD */}
                <div className="bg-slate-800/80 border border-slate-700/80 rounded-2xl p-3 space-y-2.5">
                  <div className="flex items-center justify-between">
                    <span className="font-bold text-slate-200 text-xs flex items-center gap-1.5">
                      <Folder className="w-3.5 h-3.5 text-amber-400" />
                      <span>موقع ومجلد الحفظ والتصدير النشط:</span>
                    </span>
                    <button
                      type="button"
                      onClick={() => setIsFolderManagerOpen(true)}
                      className="flex items-center gap-1 text-[11px] font-bold text-blue-400 hover:text-blue-300 bg-blue-950/60 hover:bg-blue-900/80 border border-blue-700/60 px-2 py-1 rounded-lg transition cursor-pointer"
                      title="فتح نافذة مدير المجلدات لإنشاء وتحرير وحذف واختيار المجلدات"
                    >
                      <Settings className="w-3 h-3 text-amber-400" />
                      <span>تحديد المجلد ⚙️</span>
                    </button>
                  </div>

                  {/* Storage Type Quick Switches */}
                  <div className="grid grid-cols-2 gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        setStorageType('internal');
                        try {
                          localStorage.setItem('office_save_storage_type', 'internal');
                        } catch {}
                        setScreenshotToast('تم التبديل إلى وحدة التخزين الداخلية للهاتف الجوال 📱');
                        setTimeout(() => setScreenshotToast(null), 2500);
                      }}
                      className={`py-1.5 px-2 rounded-xl border flex items-center justify-center gap-1.5 font-bold transition cursor-pointer text-[11px] ${
                        storageType === 'internal'
                          ? 'bg-blue-600 text-white border-blue-400 shadow-md ring-1 ring-blue-400/50'
                          : 'bg-slate-900/90 border-slate-700 text-slate-300 hover:bg-slate-800'
                      }`}
                    >
                      <Smartphone className="w-3.5 h-3.5 text-emerald-400" />
                      <span>ذاكرة الجوال 📱</span>
                    </button>

                    <button
                      type="button"
                      onClick={() => {
                        setStorageType('sd');
                        try {
                          localStorage.setItem('office_save_storage_type', 'sd');
                        } catch {}
                        setScreenshotToast('تم التبديل إلى بطاقة الذاكرة SD 💾 (النسخ الاحتياطي للمكتب)');
                        setTimeout(() => setScreenshotToast(null), 2500);
                      }}
                      className={`py-1.5 px-2 rounded-xl border flex items-center justify-center gap-1.5 font-bold transition cursor-pointer text-[11px] ${
                        storageType === 'sd'
                          ? 'bg-amber-600 text-white border-amber-400 shadow-md ring-1 ring-amber-400/50'
                          : 'bg-slate-900/90 border-slate-700 text-slate-300 hover:bg-slate-800'
                      }`}
                    >
                      <HardDrive className="w-3.5 h-3.5 text-amber-300" />
                      <span>بطاقة الذاكرة SD 💾</span>
                    </button>
                  </div>

                  {/* Active Folder & Real Path Card */}
                  <div className="bg-slate-900/90 border border-slate-700 rounded-xl p-2.5 space-y-1.5">
                    <div className="flex items-center justify-between">
                      <div className="flex items-center gap-2 min-w-0">
                        <div className="w-6 h-6 rounded-md bg-amber-500/20 text-amber-400 flex items-center justify-center shrink-0">
                          <Folder className="w-3.5 h-3.5" />
                        </div>
                        <div className="min-w-0">
                          <span className="text-[10px] text-slate-400 block">المجلد المختار:</span>
                          <span className="font-bold text-white text-xs truncate block">{activeFolder}</span>
                        </div>
                      </div>
                      <span className="text-[9.5px] px-2 py-0.5 rounded-full bg-emerald-950 text-emerald-300 border border-emerald-800 font-mono font-bold shrink-0">
                        قراءة/كتابة ✓
                      </span>
                    </div>

                    <div className="bg-slate-950 border border-slate-800 rounded-lg px-2 py-1 flex items-center justify-between gap-1.5 text-[10px] font-mono text-slate-300">
                      <span className="truncate select-all text-slate-300" dir="ltr">
                        {storageType === 'internal'
                          ? `/storage/emulated/0/Download/${activeFolder}`
                          : `/storage/sdcard1/OfficeBackup/${activeFolder}`}
                      </span>
                      <span className="text-[9px] bg-slate-800 text-slate-300 px-1.5 py-0.2 rounded font-sans font-bold shrink-0">
                        {storageType === 'internal' ? 'داخلي 📱' : 'SD 💾'}
                      </span>
                    </div>
                  </div>
                </div>

                {/* Primary Action Buttons */}
                <div className="pt-2 space-y-2">
                  <button
                    onClick={handleExecutePrint}
                    className="w-full py-2.5 rounded-xl bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 text-white font-black text-xs shadow-lg shadow-blue-900/40 transition active:scale-95 flex items-center justify-center gap-2 cursor-pointer"
                  >
                    <Printer className="w-4 h-4" />
                    <span>إرسال أمر الطباعة إلى {PRINTERS_LIST.find(p => p.id === selectedPrinterId)?.name.split('(')[0]}</span>
                  </button>

                  <button
                    onClick={handleExecuteExportPdf}
                    disabled={isExporting}
                    className="w-full py-2.5 rounded-xl bg-gradient-to-r from-rose-700 to-rose-800 hover:from-rose-600 hover:to-rose-700 text-white font-black text-xs shadow-lg shadow-rose-950/40 transition active:scale-95 flex items-center justify-center gap-2 cursor-pointer disabled:opacity-50"
                  >
                    <Download className="w-4 h-4" />
                    <span>
                      {isExporting
                        ? exportProgress
                          ? `جاري حفظ PDF (${exportProgress.current}/${exportProgress.total})...`
                          : 'جاري حفظ وتصدير PDF...'
                        : 'حفظ وتصدير بتنسيق PDF الآن'}
                    </span>
                  </button>

                  <button
                    onClick={() => handleSharePdfNow('system')}
                    disabled={isExporting}
                    className="w-full py-2.5 rounded-xl bg-gradient-to-r from-emerald-600 via-teal-600 to-green-700 hover:from-emerald-500 hover:to-teal-500 text-white font-black text-xs shadow-lg shadow-emerald-950/40 transition active:scale-95 flex items-center justify-center gap-2 cursor-pointer disabled:opacity-50"
                  >
                    <Share2 className="w-4 h-4" />
                    <span>مشاركة PDF عبر واتساب وبلوتوث (Share) 📤</span>
                  </button>
                </div>
              </div>
            )}

            {/* TAB 2: PAGE LAYOUT & PAPER SETTINGS */}
            {activeSidebarTab === 'layout' && (
              <div className="space-y-3.5 animate-in fade-in">
                {/* Excel Specific Print & Fit Options */}
                {mode === 'excel' && (
                  <div className="space-y-2.5 bg-emerald-950/60 p-3 rounded-2xl border border-emerald-600/60 shadow-inner">
                    <div className="flex items-center justify-between border-b border-emerald-800/80 pb-1.5">
                      <span className="font-bold text-emerald-200 text-xs flex items-center gap-1.5">
                        <Table className="w-3.5 h-3.5 text-emerald-400" />
                        <span>خيارات تناسب وتخطيط جدول Excel:</span>
                      </span>
                      <span className="text-[9px] font-bold bg-emerald-900 text-emerald-300 px-1.5 py-0.5 rounded">
                        إكسل
                      </span>
                    </div>

                    {/* Column Fit Mode */}
                    <div className="space-y-1.5">
                      <span className="text-[11px] font-bold text-slate-200 block">
                        تناسب الصفحة والتحجيم (Scaling):
                      </span>
                      <div className="space-y-1">
                        <button
                          onClick={() => setExcelFitMode('fit-columns')}
                          className={`w-full text-right p-2 rounded-xl border text-xs flex items-center justify-between transition cursor-pointer ${
                            excelFitMode === 'fit-columns'
                              ? 'bg-emerald-600 text-white border-emerald-400 font-bold shadow-2xs'
                              : 'bg-slate-800/80 hover:bg-slate-750 text-slate-300 border-slate-700'
                          }`}
                        >
                          <div>
                            <div className="font-bold text-[11px]">تناسب الأعمدة مع الصفحة (Fit Columns) 🎯</div>
                            <div className={`text-[9px] ${excelFitMode === 'fit-columns' ? 'text-emerald-100' : 'text-slate-400'}`}>
                              ملاءمة كافة الأعمدة عرضياً على صفحة واحدة لمنع التشتت
                            </div>
                          </div>
                          {excelFitMode === 'fit-columns' && <Check className="w-3.5 h-3.5 text-white shrink-0" />}
                        </button>

                        <button
                          onClick={() => setExcelFitMode('fit-sheet')}
                          className={`w-full text-right p-2 rounded-xl border text-xs flex items-center justify-between transition cursor-pointer ${
                            excelFitMode === 'fit-sheet'
                              ? 'bg-emerald-600 text-white border-emerald-400 font-bold shadow-2xs'
                              : 'bg-slate-800/80 hover:bg-slate-750 text-slate-300 border-slate-700'
                          }`}
                        >
                          <div>
                            <div className="font-bold text-[11px]">ملاءمة الورقة على صفحة واحدة (Fit Sheet) 📄</div>
                            <div className={`text-[9px] ${excelFitMode === 'fit-sheet' ? 'text-emerald-100' : 'text-slate-400'}`}>
                              تصغير الأعمدة والصفوف لتناسب صفحة واحدة فقط
                            </div>
                          </div>
                          {excelFitMode === 'fit-sheet' && <Check className="w-3.5 h-3.5 text-white shrink-0" />}
                        </button>

                        <button
                          onClick={() => setExcelFitMode('normal')}
                          className={`w-full text-right p-2 rounded-xl border text-xs flex items-center justify-between transition cursor-pointer ${
                            excelFitMode === 'normal'
                              ? 'bg-emerald-600 text-white border-emerald-400 font-bold shadow-2xs'
                              : 'bg-slate-800/80 hover:bg-slate-750 text-slate-300 border-slate-700'
                          }`}
                        >
                          <div>
                            <div className="font-bold text-[11px]">الحجم الفعلي 100% (Actual Size) 📏</div>
                            <div className={`text-[9px] ${excelFitMode === 'normal' ? 'text-emerald-100' : 'text-slate-400'}`}>
                              الطباعة بالحجم الطبيعي بدون ضغط أو تحجيم
                            </div>
                          </div>
                          {excelFitMode === 'normal' && <Check className="w-3.5 h-3.5 text-white shrink-0" />}
                        </button>
                      </div>
                    </div>

                    {/* Gridlines & Header toggles */}
                    <div className="pt-2 border-t border-emerald-900/80 space-y-1.5">
                      <label className="flex items-center justify-between text-slate-200 cursor-pointer">
                        <span className="text-[11px] font-semibold">إظهار خطوط شبكة الجدول (Gridlines):</span>
                        <input
                          type="checkbox"
                          checked={showGridlines}
                          onChange={(e) => setShowGridlines(e.target.checked)}
                          className="accent-emerald-500 rounded cursor-pointer"
                        />
                      </label>
                      <label className="flex items-center justify-between text-slate-200 cursor-pointer">
                        <span className="text-[11px] font-semibold">تكرار صف رؤوس الأعمدة (Repeat Header):</span>
                        <input
                          type="checkbox"
                          checked={repeatHeaderRow}
                          onChange={(e) => setRepeatHeaderRow(e.target.checked)}
                          className="accent-emerald-500 rounded cursor-pointer"
                        />
                      </label>
                      <label className="flex items-center justify-between text-slate-200 cursor-pointer">
                        <span className="text-[11px] font-semibold">تضمين الخلايا والأعمدة الفارغة (Empty Grid):</span>
                        <input
                          type="checkbox"
                          checked={includeEmptyCells}
                          onChange={(e) => setIncludeEmptyCells(e.target.checked)}
                          className="accent-emerald-500 rounded cursor-pointer"
                        />
                      </label>
                    </div>
                  </div>
                )}

                {/* 1. Paper Size Selector */}
                <div className="space-y-2 bg-slate-800/60 p-3 rounded-2xl border border-slate-700/60">
                  <div className="flex items-center justify-between">
                    <label className="font-bold text-slate-200 text-xs flex items-center gap-1.5">
                      <FileText className="w-3.5 h-3.5 text-blue-400" />
                      <span>حجم الورق (Paper Size):</span>
                    </label>
                    <span className="text-[10px] font-mono text-blue-300 font-bold bg-blue-950 px-2 py-0.5 rounded border border-blue-900">
                      {paperSizeId}
                    </span>
                  </div>

                  <div className="space-y-1.5">
                    {PAPER_SIZES.map((paper) => {
                      const isSelected = paperSizeId.toLowerCase() === paper.id.toLowerCase();
                      return (
                        <button
                          key={paper.id}
                          onClick={() => setPaperSizeId(paper.id)}
                          className={`w-full text-right p-2.5 rounded-xl border transition text-xs flex flex-col gap-0.5 cursor-pointer ${
                            isSelected
                              ? 'bg-blue-600 text-white border-blue-400 shadow-md ring-1 ring-blue-300'
                              : 'bg-slate-800 hover:bg-slate-750 text-slate-300 border-slate-700'
                          }`}
                        >
                          <div className="flex items-center justify-between font-bold">
                            <span className="flex items-center gap-1.5">
                              <span>{paper.name}</span>
                              {paper.badge && (
                                <span className={`text-[9px] px-1.5 py-0.2 rounded font-semibold ${
                                  isSelected ? 'bg-blue-800 text-white' : 'bg-slate-700 text-slate-300'
                                }`}>
                                  {paper.badge}
                                </span>
                              )}
                            </span>
                            {isSelected && <Check className="w-3.5 h-3.5 text-white" />}
                          </div>
                          <p className={`text-[10px] leading-tight ${isSelected ? 'text-blue-100' : 'text-slate-400'}`}>
                            {paper.description}
                          </p>
                        </button>
                      );
                    })}
                  </div>
                </div>

                {/* 2. Orientation Toggle */}
                <div className="space-y-2 bg-slate-800/60 p-3 rounded-2xl border border-slate-700/60">
                  <label className="font-bold text-slate-200 text-xs flex items-center gap-1.5">
                    <RotateCw className="w-3.5 h-3.5 text-indigo-400" />
                    <span>اتجاه الورقة (Orientation):</span>
                  </label>

                  <div className="grid grid-cols-2 gap-2">
                    <button
                      onClick={() => setOrientation('portrait')}
                      className={`p-2.5 rounded-xl border flex flex-col items-center gap-1 transition cursor-pointer ${
                        isPortrait
                          ? 'bg-indigo-600 text-white border-indigo-400 shadow-md font-bold'
                          : 'bg-slate-800 hover:bg-slate-750 text-slate-300 border-slate-700'
                      }`}
                    >
                      <div className="w-5 h-7 border-2 border-current rounded-xs" />
                      <span className="text-xs">عمودي (Portrait)</span>
                      <span className="text-[9px] opacity-75">{paperWidthMm} × {paperHeightMm} مم</span>
                    </button>

                    <button
                      onClick={() => setOrientation('landscape')}
                      className={`p-2.5 rounded-xl border flex flex-col items-center gap-1 transition cursor-pointer ${
                        !isPortrait
                          ? 'bg-indigo-600 text-white border-indigo-400 shadow-md font-bold'
                          : 'bg-slate-800 hover:bg-slate-750 text-slate-300 border-slate-700'
                      }`}
                    >
                      <div className="w-7 h-5 border-2 border-current rounded-xs" />
                      <span className="text-xs">أفقي (Landscape)</span>
                      <span className="text-[9px] opacity-75">{paperHeightMm} × {paperWidthMm} مم</span>
                    </button>
                  </div>
                </div>

                {/* Multi-page Print Layout Option (تخطيط الطباعة المتعدد) */}
                <div className="space-y-2 bg-slate-800/60 p-3 rounded-2xl border border-slate-700/60">
                  <label className="font-bold text-slate-200 text-xs flex items-center gap-1.5">
                    <Layers className="w-3.5 h-3.5 text-amber-400" />
                    <span>تخطيط الطباعة المتعدد (Multi-Page Layout):</span>
                  </label>
                  <div className="grid grid-cols-2 gap-1.5">
                    {[
                      { id: 'normal', name: 'عادي (Normal)', desc: 'صفحة واحدة لكل ورقة' },
                      { id: 'booklet', name: 'كتيب (Booklet)', desc: 'صفحتان لكل ورقة مطوية' },
                      { id: 'brochure', name: 'مطوية (Brochure)', desc: 'تخطيط ثلاثي الطيات' },
                      { id: 'two-up', name: 'صفحتان معا (2-Up)', desc: 'صفحتان جانباً لجانب' },
                    ].map((item) => {
                      const isSelected = multiPageLayout === item.id;
                      return (
                        <button
                          key={item.id}
                          onClick={() => setMultiPageLayout(item.id as any)}
                          className={`text-right p-2 rounded-xl border transition flex flex-col justify-between cursor-pointer ${
                            isSelected
                              ? 'bg-amber-600 text-white border-amber-400 shadow-md font-bold'
                              : 'bg-slate-800 hover:bg-slate-750 text-slate-300 border-slate-700'
                          }`}
                        >
                          <div className="flex items-center justify-between">
                            <span className="text-[11px] font-bold">{item.name}</span>
                            {isSelected && <Check className="w-3 h-3 text-white" />}
                          </div>
                          <span className={`text-[9px] ${isSelected ? 'text-amber-100' : 'text-slate-400'}`}>
                            {item.desc}
                          </span>
                        </button>
                      );
                    })}
                  </div>
                </div>

                {/* 3. Margins Settings */}
                <div className="space-y-2 bg-slate-800/60 p-3 rounded-2xl border border-slate-700/60">
                  <div className="flex items-center justify-between">
                    <label className="font-bold text-slate-200 text-xs flex items-center gap-1.5">
                      <Sliders className="w-3.5 h-3.5 text-emerald-400" />
                      <span>هوامش الصفحة (Margins):</span>
                    </label>
                    <span className="text-[10px] text-emerald-400 font-mono">
                      علوي: {effectiveMargins.top} سم | جانبي: {effectiveMargins.right} سم
                    </span>
                  </div>

                  {/* Presets Grid */}
                  <div className="grid grid-cols-2 gap-1.5">
                    {MARGIN_PRESETS.map((preset) => {
                      const isSelected = marginPresetId === preset.id;
                      return (
                        <button
                          key={preset.id}
                          onClick={() => setMarginPresetId(preset.id)}
                          className={`text-right p-2 rounded-xl border transition flex flex-col justify-between cursor-pointer ${
                            isSelected
                              ? 'bg-emerald-600 text-white border-emerald-400 shadow-md font-bold'
                              : 'bg-slate-800 hover:bg-slate-750 text-slate-300 border-slate-700'
                          }`}
                        >
                          <div className="flex items-center justify-between">
                            <span className="text-[11px] font-bold">{preset.name}</span>
                            {isSelected && <Check className="w-3 h-3 text-white" />}
                          </div>
                          <span className={`text-[9px] ${isSelected ? 'text-emerald-100' : 'text-slate-400'}`}>
                            {preset.desc}
                          </span>
                        </button>
                      );
                    })}

                    <button
                      onClick={() => setMarginPresetId('custom')}
                      className={`text-right p-2 rounded-xl border transition flex flex-col justify-between cursor-pointer ${
                        marginPresetId === 'custom'
                          ? 'bg-emerald-600 text-white border-emerald-400 shadow-md font-bold'
                          : 'bg-slate-800 hover:bg-slate-750 text-slate-300 border-slate-700'
                      }`}
                    >
                      <div className="flex items-center justify-between">
                        <span className="text-[11px] font-bold">هوامش مخصصة</span>
                        {marginPresetId === 'custom' && <Check className="w-3 h-3 text-white" />}
                      </div>
                      <span className={`text-[9px] ${marginPresetId === 'custom' ? 'text-emerald-100' : 'text-slate-400'}`}>
                        تحكم دقيق بالأشرطة
                      </span>
                    </button>
                  </div>

                  {/* Custom Margins Sliders */}
                  {marginPresetId === 'custom' && (
                    <div className="pt-2 border-t border-slate-700 space-y-2 animate-in fade-in">
                      <div className="grid grid-cols-2 gap-2">
                        <div>
                          <div className="flex justify-between text-[10px] text-slate-300 mb-0.5">
                            <span>أعلى:</span>
                            <span className="font-mono text-emerald-400">{customMargins.top} سم</span>
                          </div>
                          <input
                            type="range"
                            min="0.2"
                            max="5.0"
                            step="0.1"
                            value={customMargins.top}
                            onChange={(e) => setCustomMargins({ ...customMargins, top: parseFloat(e.target.value) })}
                            className="w-full accent-emerald-500 h-1 bg-slate-700 rounded-lg cursor-pointer"
                          />
                        </div>
                        <div>
                          <div className="flex justify-between text-[10px] text-slate-300 mb-0.5">
                            <span>أسفل:</span>
                            <span className="font-mono text-emerald-400">{customMargins.bottom} سم</span>
                          </div>
                          <input
                            type="range"
                            min="0.2"
                            max="5.0"
                            step="0.1"
                            value={customMargins.bottom}
                            onChange={(e) => setCustomMargins({ ...customMargins, bottom: parseFloat(e.target.value) })}
                            className="w-full accent-emerald-500 h-1 bg-slate-700 rounded-lg cursor-pointer"
                          />
                        </div>
                      </div>

                      <div className="grid grid-cols-2 gap-2">
                        <div>
                          <div className="flex justify-between text-[10px] text-slate-300 mb-0.5">
                            <span>أيمن:</span>
                            <span className="font-mono text-emerald-400">{customMargins.right} سم</span>
                          </div>
                          <input
                            type="range"
                            min="0.2"
                            max="5.0"
                            step="0.1"
                            value={customMargins.right}
                            onChange={(e) => setCustomMargins({ ...customMargins, right: parseFloat(e.target.value) })}
                            className="w-full accent-emerald-500 h-1 bg-slate-700 rounded-lg cursor-pointer"
                          />
                        </div>
                        <div>
                          <div className="flex justify-between text-[10px] text-slate-300 mb-0.5">
                            <span>أيسر:</span>
                            <span className="font-mono text-emerald-400">{customMargins.left} سم</span>
                          </div>
                          <input
                            type="range"
                            min="0.2"
                            max="5.0"
                            step="0.1"
                            value={customMargins.left}
                            onChange={(e) => setCustomMargins({ ...customMargins, left: parseFloat(e.target.value) })}
                            className="w-full accent-emerald-500 h-1 bg-slate-700 rounded-lg cursor-pointer"
                          />
                        </div>
                      </div>
                    </div>
                  )}
                </div>

                {/* 3.5 Print Borders / Margin Guides Toggle (إظهار وإخفاء حدود الطباعة) */}
                <div className="bg-slate-800/60 p-3 rounded-2xl border border-slate-700/60">
                  <div className="flex items-center justify-between gap-2">
                    <div className="space-y-0.5">
                      <span className="font-bold text-slate-200 text-xs flex items-center gap-1.5">
                        {showMarginGuides ? (
                          <Eye className="w-3.5 h-3.5 text-indigo-400" />
                        ) : (
                          <EyeOff className="w-3.5 h-3.5 text-slate-400" />
                        )}
                        <span>حدود الطباعة (Margin Guides):</span>
                      </span>
                      <p className="text-[10px] text-slate-400">
                        إظهار أو إخفاء الإطار المتقطع لحدود الهوامش القابلة للطباعة
                      </p>
                    </div>
                    <button
                      type="button"
                      role="switch"
                      aria-checked={showMarginGuides}
                      onClick={handleToggleMarginGuides}
                      className={`px-2.5 py-1.5 rounded-xl border text-[11px] font-bold transition cursor-pointer shrink-0 flex items-center gap-1.5 ${
                        showMarginGuides
                          ? 'bg-indigo-600 text-white border-indigo-400 shadow-sm'
                          : 'bg-slate-900 text-slate-300 border-slate-700 hover:bg-slate-700'
                      }`}
                    >
                      {showMarginGuides ? <Eye className="w-3.5 h-3.5" /> : <EyeOff className="w-3.5 h-3.5" />}
                      <span>{showMarginGuides ? 'ظاهرة' : 'مخفية'}</span>
                    </button>
                  </div>
                </div>

                {/* 4. Header & Footer Settings (Word mode only) */}
                {mode === 'word' && (
                  <div className="space-y-2.5 bg-slate-800/60 p-3 rounded-2xl border border-slate-700/60">
                    <span className="font-bold text-slate-200 text-xs block">رأس وتذييل الصفحة:</span>

                    <div className="space-y-1">
                      <label className="flex items-center justify-between text-slate-300 cursor-pointer">
                        <span className="text-[11px] font-semibold">تضمين رأس الصفحة (Header):</span>
                        <input
                          type="checkbox"
                          checked={showHeader}
                          onChange={(e) => setShowHeader(e.target.checked)}
                          className="accent-blue-600 rounded cursor-pointer"
                        />
                      </label>
                      {showHeader && (
                        <input
                          type="text"
                          value={headerText}
                          onChange={(e) => setHeaderText(e.target.value)}
                          placeholder="نص رأس الصفحة..."
                          className="w-full bg-slate-900 border border-slate-700 rounded-lg px-2.5 py-1 text-slate-200 text-xs focus:outline-none focus:border-blue-500"
                        />
                      )}
                    </div>

                    <div className="space-y-1 pt-1 border-t border-slate-700/60">
                      <label className="flex items-center justify-between text-slate-300 cursor-pointer">
                        <span className="text-[11px] font-semibold">تضمين تذييل الصفحة (Footer):</span>
                        <input
                          type="checkbox"
                          checked={showFooter}
                          onChange={(e) => setShowFooter(e.target.checked)}
                          className="accent-blue-600 rounded cursor-pointer"
                        />
                      </label>
                      {showFooter && (
                        <input
                          type="text"
                          value={footerText}
                          onChange={(e) => setFooterText(e.target.value)}
                          placeholder="نص تذييل الصفحة..."
                          className="w-full bg-slate-900 border border-slate-700 rounded-lg px-2.5 py-1 text-slate-200 text-xs focus:outline-none focus:border-blue-500"
                        />
                      )}
                    </div>
                  </div>
                )}

                {/* 5. Page Background Color */}
                <div className="space-y-2 bg-slate-800/60 p-3 rounded-2xl border border-slate-700/60">
                  <label className="font-bold text-slate-200 text-xs flex items-center justify-between">
                    <span className="flex items-center gap-1.5">
                      <Palette className="w-3.5 h-3.5 text-amber-400" />
                      <span>لون خلفية الورقة:</span>
                    </span>
                    <span className="font-mono text-[10px] text-slate-400">{pageBgColor}</span>
                  </label>

                  <div className="flex items-center gap-2">
                    {[
                      { color: '#ffffff', label: 'أبيض قياسي' },
                      { color: '#fefce8', label: 'عاجي دافئ' },
                      { color: '#f8fafc', label: 'رمادي عصري' },
                      { color: '#f0f9ff', label: 'أزرق ثلجي' },
                      { color: '#fdf2f8', label: 'وردي ناعم' },
                    ].map((item) => (
                      <button
                        key={item.color}
                        onClick={() => {
                          setPageBgColor(item.color);
                          setPageBackground({
                            mode: item.color === '#ffffff' ? 'none' : 'solid',
                            color: item.color,
                            opacity: 100,
                          });
                        }}
                        style={{ backgroundColor: item.color }}
                        className={`w-7 h-7 rounded-lg border transition cursor-pointer ${
                          pageBgColor === item.color && (!pageBackground || pageBackground.mode === 'none' || pageBackground.mode === 'solid')
                            ? 'ring-2 ring-blue-500 scale-110 border-white'
                            : 'border-slate-600'
                        }`}
                        title={item.label}
                      />
                    ))}
                    <label className="cursor-pointer">
                      <input
                        type="color"
                        value={pageBgColor}
                        onChange={(e) => {
                          const c = e.target.value;
                          setPageBgColor(c);
                          setPageBackground({
                            mode: c.toLowerCase() === '#ffffff' ? 'none' : 'solid',
                            color: c,
                            opacity: 100,
                          });
                        }}
                        className="w-7 h-7 rounded-lg cursor-pointer border border-slate-600 bg-transparent p-0"
                        title="اختر لون مخصص"
                      />
                    </label>
                  </div>

                  {mode === 'word' && pageBackground && (pageBackground.mode === 'gradient' || pageBackground.mode === 'pattern' || pageBackground.mode === 'picture') && (
                    <div className="mt-1.5 flex items-center justify-between gap-2 bg-slate-900/70 px-2.5 py-1.5 rounded-xl border border-slate-700/80 text-[11px] text-slate-300">
                      <span>
                        تأثير مفعّل:{' '}
                        <strong className="text-amber-300">
                          {pageBackground.mode === 'gradient'
                            ? 'تدرج لوني'
                            : pageBackground.mode === 'pattern'
                            ? 'نقش وزخرفة'
                            : 'صورة خلفية'}
                        </strong>{' '}
                        ({pageBackground.opacity ?? 100}%)
                      </span>
                      <button
                        type="button"
                        onClick={() => {
                          setPageBgColor('#ffffff');
                          setPageBackground({ mode: 'none', color: '#ffffff', opacity: 100 });
                        }}
                        className="text-rose-300 hover:text-rose-200 underline cursor-pointer font-semibold"
                      >
                        بلا لون
                      </button>
                    </div>
                  )}
                </div>

                {/* Apply to Original Document */}
                <div className="pt-2">
                  <button
                    onClick={handleApplyToDocument}
                    className="w-full py-2.5 rounded-xl bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 text-white font-black text-xs shadow-lg transition active:scale-95 flex items-center justify-center gap-2 cursor-pointer"
                  >
                    <Check className="w-4 h-4" />
                    <span>تطبيق التخطيط على المستند الأصلي</span>
                  </button>
                </div>
              </div>
            )}
          </aside>
        )}

        {/* ================= REALISTIC WYSIWYG PREVIEW CANVAS ================= */}
        <main
          ref={previewCanvasRef}
          onScroll={handlePreviewScroll}
          onTouchStart={handlePreviewTouchStart}
          onTouchEnd={handlePreviewTouchEnd}
          className="preview-modal-container print-container flex-1 min-h-0 overflow-y-auto overflow-x-auto p-3 sm:p-6 md:p-10 relative"
          style={{
            scrollPaddingBottom: `${Math.max(24, bottomDockHeight + 16)}px`,
            paddingBottom: `calc(${Math.max(40, Math.round(bottomDockHeight * 0.4) + 24)}px + env(safe-area-inset-bottom, 0px))`,
          }}
        >
          {/* VIEW MODE 1: SINGLE PAGE PREVIEW */}
          {viewMode === 'single' ? (
            <div
              dir="ltr"
              style={{
                width: '100%',
                minHeight: `${scaledPaperHeightPx + 36}px`,
                display: 'flex',
                justifyContent: 'center',
                alignItems: 'flex-start',
                position: 'relative',
              }}
              className="my-2 sm:my-4"
            >
              <div
                style={{
                  width: `${scaledPaperWidthPx}px`,
                  height: mode === 'word' ? `${scaledPaperHeightPx}px` : undefined,
                  minHeight: `${scaledPaperHeightPx}px`,
                  position: 'relative',
                  flexShrink: 0,
                }}
              >
                <div
                  style={{
                    width: `${unifiedPaperMetrics.widthPx}px`,
                    minHeight: `${unifiedPaperMetrics.heightPx}px`,
                    height: mode === 'word' ? `${unifiedPaperMetrics.heightPx}px` : 'auto',
                    transform: `scale(${scaleRatio})`,
                    transformOrigin: 'top left',
                    transition: 'transform 0.1s ease-out',
                    filter: colorMode === 'grayscale' ? 'grayscale(100%)' : 'none',
                  }}
                >
                  {/* Single Physical Paper Sheet */}
                  <div
                    id="print-preview-rendered-sheet"
                    data-preview-sheet="true"
                    dir={mode === 'word' ? unifiedPaperMetrics.capacity.direction : 'rtl'}
                    style={{
                      width: `${unifiedPaperMetrics.widthCm}cm`,
                      minHeight: `${unifiedPaperMetrics.heightCm}cm`,
                      height: mode === 'word' ? `${unifiedPaperMetrics.heightCm}cm` : 'auto',
                      maxHeight: mode === 'word' ? `${unifiedPaperMetrics.heightCm}cm` : 'none',
                      boxSizing: 'border-box',
                      backgroundColor: effectivePreviewSheetBgColor,
                      padding: 0,
                      margin: 0,
                      overflow: mode === 'word' ? 'hidden' : 'visible',
                      boxShadow: '0 4px 15px rgba(0, 0, 0, 0.3)',
                    }}
                    className="preview-a4-page text-slate-900 rounded-xs relative flex flex-col justify-start transition-all duration-200"
                  >
                    {/* Authentic Page Border & Decorative Frame matching WordEditor */}
                    {mode === 'word' && effectivePreviewDocState && (
                      <PageBorderDecorator
                        docState={effectivePreviewDocState}
                        pageWidthCm={unifiedPaperMetrics.widthCm}
                        pageHeightCm={unifiedPaperMetrics.heightCm}
                        totalPages={totalPages}
                        pageNumber={wordPageNumberMap[currentPage - 1] || currentPage}
                      />
                    )}

                    {/* Watermark Overlay */}
                    {wordState?.watermarkText && (
                      <div className="absolute inset-0 flex items-center justify-center pointer-events-none select-none overflow-hidden z-0">
                        <span className="text-slate-300/40 text-7xl font-bold -rotate-45 font-serif uppercase tracking-widest whitespace-nowrap">
                          {wordState.watermarkText}
                        </span>
                      </div>
                    )}

                    {/* Optional Dashed Margin Guides (clean rectangle without text label) */}
                    {showMarginGuides && !isCapturingScreenshot && (
                      <div
                        data-preview-guide="true"
                        style={{
                          top: `${effectiveMargins.top}cm`,
                          bottom: `${effectiveMargins.bottom}cm`,
                          right: `${effectiveMargins.right}cm`,
                          left: `${effectiveMargins.left}cm`,
                        }}
                        className="absolute pointer-events-none border border-dashed border-indigo-400/50 z-20 no-print"
                      />
                    )}

                  {/* Page Header (Word mode only) */}
                  {mode === 'word' && showHeader && (
                    <div
                      style={{
                        width: '100%',
                        paddingLeft: `${effectiveMargins.left}cm`,
                        paddingRight: `${effectiveMargins.right}cm`,
                        paddingTop: `${unifiedPaperMetrics.showBorders ? '0.35cm' : '0.15cm'}`,
                        paddingBottom: '0.1cm',
                        height: `${unifiedPaperMetrics.headerHeightCm}cm`,
                        minHeight: `${unifiedPaperMetrics.headerHeightCm}cm`,
                        maxHeight: `${unifiedPaperMetrics.headerHeightCm}cm`,
                        boxSizing: 'border-box',
                      }}
                      className={`border-b flex items-center justify-between text-xs text-slate-500 shrink-0 relative z-10 ${
                        showMarginGuides && !isCapturingScreenshot
                          ? 'border-dashed border-slate-300'
                          : 'border-transparent'
                      }`}
                    >
                      <div className="w-full h-full relative flex items-center justify-between overflow-hidden px-1">
                        <div
                          className="flex-1 overflow-hidden leading-normal truncate"
                          style={{
                            fontFamily: unifiedPaperMetrics.capacity.fontFamily,
                            color: wordState?.textColor || '#1e293b',
                            fontSize: `${Math.max(10, unifiedPaperMetrics.capacity.fontSizePt - 2)}pt`,
                            textAlign: unifiedPaperMetrics.capacity.textAlign as any,
                            direction: unifiedPaperMetrics.capacity.direction,
                          }}
                        >
                          {headerText}
                        </div>
                        {renderPreviewPageNumberPill(currentPage - 1, true)}
                      </div>
                    </div>
                  )}
                  {mode === 'word' && !showHeader && renderFloatingEdgePageNumber(currentPage - 1, true)}

                  {/* Content View */}
                  <div
                    className={mode === 'word' ? 'shrink-0 overflow-hidden relative z-10' : 'flex-1 overflow-visible relative z-10'}
                    style={
                      mode === 'word'
                        ? {
                            width: '100%',
                            paddingLeft: `${effectiveMargins.left}cm`,
                            paddingRight: `${effectiveMargins.right}cm`,
                            paddingTop: `${unifiedPaperMetrics.bodyPaddingTopCm}cm`,
                            paddingBottom: `${unifiedPaperMetrics.bodyPaddingBottomCm}cm`,
                            height: `calc(${unifiedPaperMetrics.heightCm}cm - ${unifiedPaperMetrics.headerHeightCm + unifiedPaperMetrics.footerHeightCm}cm)`,
                            minHeight: `calc(${unifiedPaperMetrics.heightCm}cm - ${unifiedPaperMetrics.headerHeightCm + unifiedPaperMetrics.footerHeightCm}cm)`,
                            maxHeight: `calc(${unifiedPaperMetrics.heightCm}cm - ${unifiedPaperMetrics.headerHeightCm + unifiedPaperMetrics.footerHeightCm}cm)`,
                            boxSizing: 'border-box',
                          }
                        : {
                            paddingLeft: `${effectiveMargins.left}cm`,
                            paddingRight: `${effectiveMargins.right}cm`,
                            paddingTop: `${effectiveMargins.top}cm`,
                            paddingBottom: `${effectiveMargins.bottom}cm`,
                            boxSizing: 'border-box',
                          }
                    }
                  >
                    {renderDocumentPageContent(currentPage - 1)}
                  </div>

                  {/* Page Footer (Word mode only) */}
                  {mode === 'word' && showFooter && (
                    <div
                      style={{
                        width: '100%',
                        paddingLeft: `${effectiveMargins.left}cm`,
                        paddingRight: `${effectiveMargins.right}cm`,
                        height: `${unifiedPaperMetrics.footerHeightCm}cm`,
                        minHeight: `${unifiedPaperMetrics.footerHeightCm}cm`,
                        maxHeight: `${unifiedPaperMetrics.footerHeightCm}cm`,
                        boxSizing: 'border-box',
                      }}
                      className={`border-t flex items-center justify-between text-xs text-slate-500 shrink-0 relative z-10 ${
                        showMarginGuides && !isCapturingScreenshot
                          ? 'border-dashed border-slate-300'
                          : 'border-transparent'
                      }`}
                    >
                      <div className="w-full h-full relative flex items-center justify-between overflow-hidden px-3">
                        <div
                          className="flex-1 overflow-hidden leading-normal truncate"
                          style={{
                            fontFamily: unifiedPaperMetrics.capacity.fontFamily,
                            color: wordState?.textColor || '#475569',
                            fontSize: `${Math.max(10, unifiedPaperMetrics.capacity.fontSizePt - 3)}pt`,
                            textAlign: unifiedPaperMetrics.capacity.textAlign as any,
                            direction: unifiedPaperMetrics.capacity.direction,
                          }}
                        >
                          {footerText}
                        </div>
                        {renderPreviewPageNumberPill(currentPage - 1, false)}
                      </div>
                    </div>
                  )}
                  {mode === 'word' && !showFooter && renderFloatingEdgePageNumber(currentPage - 1, false)}
                </div>
              </div>
              </div>
            </div>
          ) : (
            /* VIEW MODE 2: CONTINUOUS VERTICAL MULTI-PAGE VIEW */
            <div
              className="my-2 sm:my-4 flex flex-col items-center gap-5 w-full"
              style={{
                filter: colorMode === 'grayscale' ? 'grayscale(100%)' : 'none',
              }}
            >
              {Array.from({ length: totalPages }).map((_, pIdx) => {
                const pageNumber = pIdx + 1;
                const isSelected = currentPage === pageNumber;
                const verticalScaleCompMargin = Math.round(unifiedPaperMetrics.heightPx * (scaleRatio - 1) + 24);
                return (
                  <div
                    key={pageNumber}
                    ref={(el) => {
                      continuousPageRefs.current[pIdx] = el;
                    }}
                    data-preview-page={pageNumber}
                    className="flex flex-col items-center gap-2 cursor-pointer group w-full scroll-mt-3"
                    onClick={() => setCurrentPage(pageNumber)}
                    onDoubleClick={() => {
                      setCurrentPage(pageNumber);
                      setViewMode('single');
                    }}
                  >
                    <div className="preview-page-badge flex items-center gap-2 text-xs text-slate-200 font-bold group-hover:text-blue-300 transition no-print">
                      <span>صفحة {pageNumber} من {totalPages}</span>
                      {isSelected && (
                        <span className="text-blue-400 font-bold">· الحالية</span>
                      )}
                    </div>

                    <div
                      dir="ltr"
                      style={{
                        width: `${scaledPaperWidthPx}px`,
                        height: mode === 'word' ? `${scaledPaperHeightPx}px` : undefined,
                        minHeight: `${scaledPaperHeightPx}px`,
                        position: 'relative',
                        flexShrink: 0,
                      }}
                    >
                      <div
                        style={{
                          width: `${unifiedPaperMetrics.widthPx}px`,
                          minHeight: `${unifiedPaperMetrics.heightPx}px`,
                          height: mode === 'word' ? `${unifiedPaperMetrics.heightPx}px` : 'auto',
                          transform: `scale(${scaleRatio})`,
                          transformOrigin: 'top left',
                          marginBottom: mode === 'excel' ? `${verticalScaleCompMargin}px` : '0px',
                          transition: 'transform 0.1s ease-out',
                        }}
                      >
                        <div
                          id={isSelected ? 'print-preview-rendered-sheet' : undefined}
                          data-preview-sheet={isSelected ? 'true' : undefined}
                          dir={mode === 'word' ? unifiedPaperMetrics.capacity.direction : 'rtl'}
                          style={{
                            width: `${unifiedPaperMetrics.widthCm}cm`,
                            minHeight: `${unifiedPaperMetrics.heightCm}cm`,
                            height: mode === 'word' ? `${unifiedPaperMetrics.heightCm}cm` : 'auto',
                            maxHeight: mode === 'word' ? `${unifiedPaperMetrics.heightCm}cm` : 'none',
                            boxSizing: 'border-box',
                            backgroundColor: effectivePreviewSheetBgColor,
                            padding: 0,
                            margin: 0,
                            overflow: mode === 'word' ? 'hidden' : 'visible',
                            boxShadow: isSelected
                              ? '0 0 0 3px #3b82f6, 0 4px 15px rgba(0, 0, 0, 0.35)'
                              : '0 4px 15px rgba(0, 0, 0, 0.3)',
                          }}
                          className="preview-a4-page text-slate-900 rounded-xs relative flex flex-col justify-start"
                        >
                          {mode === 'word' && effectivePreviewDocState && (
                            <PageBorderDecorator
                              docState={effectivePreviewDocState}
                              pageWidthCm={unifiedPaperMetrics.widthCm}
                              pageHeightCm={unifiedPaperMetrics.heightCm}
                              totalPages={totalPages}
                              pageNumber={wordPageNumberMap[pIdx] || pageNumber}
                            />
                          )}

                          {wordState?.watermarkText && (
                            <div className="absolute inset-0 flex items-center justify-center pointer-events-none select-none overflow-hidden z-0">
                              <span className="text-slate-300/40 text-7xl font-bold -rotate-45 font-serif uppercase tracking-widest whitespace-nowrap">
                                {wordState.watermarkText}
                              </span>
                            </div>
                          )}

                          {showMarginGuides && !isCapturingScreenshot && (
                            <div
                              data-preview-guide="true"
                              style={{
                                top: `${effectiveMargins.top}cm`,
                                bottom: `${effectiveMargins.bottom}cm`,
                                right: `${effectiveMargins.right}cm`,
                                left: `${effectiveMargins.left}cm`,
                              }}
                              className="absolute pointer-events-none border border-dashed border-indigo-400/50 z-20 no-print"
                            />
                          )}

                          {mode === 'word' && showHeader && (
                            <div
                              style={{
                                width: '100%',
                                paddingLeft: `${effectiveMargins.left}cm`,
                                paddingRight: `${effectiveMargins.right}cm`,
                                paddingTop: `${unifiedPaperMetrics.showBorders ? '0.35cm' : '0.15cm'}`,
                                paddingBottom: '0.1cm',
                                height: `${unifiedPaperMetrics.headerHeightCm}cm`,
                                minHeight: `${unifiedPaperMetrics.headerHeightCm}cm`,
                                maxHeight: `${unifiedPaperMetrics.headerHeightCm}cm`,
                                boxSizing: 'border-box',
                              }}
                              className={`border-b flex items-center justify-between text-xs text-slate-500 shrink-0 relative z-10 ${
                                showMarginGuides && !isCapturingScreenshot
                                  ? 'border-dashed border-slate-300'
                                  : 'border-transparent'
                              }`}
                            >
                              <div className="w-full h-full relative flex items-center justify-between overflow-hidden px-1">
                                <div
                                  className="flex-1 overflow-hidden leading-normal truncate"
                                  style={{
                                    fontFamily: unifiedPaperMetrics.capacity.fontFamily,
                                    color: wordState?.textColor || '#1e293b',
                                    fontSize: `${Math.max(10, unifiedPaperMetrics.capacity.fontSizePt - 2)}pt`,
                                    textAlign: unifiedPaperMetrics.capacity.textAlign as any,
                                    direction: unifiedPaperMetrics.capacity.direction,
                                  }}
                                >
                                  {headerText}
                                </div>
                                {renderPreviewPageNumberPill(pIdx, true)}
                              </div>
                            </div>
                          )}
                          {mode === 'word' && !showHeader && renderFloatingEdgePageNumber(pIdx, true)}

                          <div
                            className={mode === 'word' ? 'shrink-0 overflow-hidden relative z-10' : 'flex-1 overflow-visible relative z-10'}
                            style={
                              mode === 'word'
                                ? {
                                    width: '100%',
                                    paddingLeft: `${effectiveMargins.left}cm`,
                                    paddingRight: `${effectiveMargins.right}cm`,
                                    paddingTop: `${unifiedPaperMetrics.bodyPaddingTopCm}cm`,
                                    paddingBottom: `${unifiedPaperMetrics.bodyPaddingBottomCm}cm`,
                                    height: `calc(${unifiedPaperMetrics.heightCm}cm - ${unifiedPaperMetrics.headerHeightCm + unifiedPaperMetrics.footerHeightCm}cm)`,
                                    minHeight: `calc(${unifiedPaperMetrics.heightCm}cm - ${unifiedPaperMetrics.headerHeightCm + unifiedPaperMetrics.footerHeightCm}cm)`,
                                    maxHeight: `calc(${unifiedPaperMetrics.heightCm}cm - ${unifiedPaperMetrics.headerHeightCm + unifiedPaperMetrics.footerHeightCm}cm)`,
                                    boxSizing: 'border-box',
                                  }
                                : {
                                    paddingLeft: `${effectiveMargins.left}cm`,
                                    paddingRight: `${effectiveMargins.right}cm`,
                                    paddingTop: `${effectiveMargins.top}cm`,
                                    paddingBottom: `${effectiveMargins.bottom}cm`,
                                    boxSizing: 'border-box',
                                  }
                            }
                          >
                            {renderDocumentPageContent(pIdx)}
                          </div>

                          {mode === 'word' && showFooter && (
                            <div
                              style={{
                                width: '100%',
                                paddingLeft: `${effectiveMargins.left}cm`,
                                paddingRight: `${effectiveMargins.right}cm`,
                                height: `${unifiedPaperMetrics.footerHeightCm}cm`,
                                minHeight: `${unifiedPaperMetrics.footerHeightCm}cm`,
                                maxHeight: `${unifiedPaperMetrics.footerHeightCm}cm`,
                                boxSizing: 'border-box',
                              }}
                              className={`border-t flex items-center justify-between text-xs text-slate-500 shrink-0 relative z-10 ${
                                showMarginGuides && !isCapturingScreenshot
                                  ? 'border-dashed border-slate-300'
                                  : 'border-transparent'
                              }`}
                            >
                              <div className="w-full h-full relative flex items-center justify-between overflow-hidden px-3">
                                <div
                                  className="flex-1 overflow-hidden leading-normal truncate"
                                  style={{
                                    fontFamily: unifiedPaperMetrics.capacity.fontFamily,
                                    color: wordState?.textColor || '#475569',
                                    fontSize: `${Math.max(10, unifiedPaperMetrics.capacity.fontSizePt - 3)}pt`,
                                    textAlign: unifiedPaperMetrics.capacity.textAlign as any,
                                    direction: unifiedPaperMetrics.capacity.direction,
                                  }}
                                >
                                  {footerText}
                                </div>
                                {renderPreviewPageNumberPill(pIdx, false)}
                              </div>
                            </div>
                          )}
                          {mode === 'word' && !showFooter && renderFloatingEdgePageNumber(pIdx, false)}
                        </div>
                      </div>
                    </div>
                  </div>
                );
              })}
              <div className="h-6 sm:h-10 shrink-0 w-full no-print" aria-hidden="true" />
            </div>
          )}
        </main>
      </div>

      {/* الشريط السفلي الثابت (Sticky/Fixed Bottom Dock) بأزرار العمليات والتنقل والعرض مع دعم المساحة الآمنة للهاتف */}
      <div
        ref={bottomDockRef}
        className="print-preview-toolbar no-print sticky bottom-0 left-0 right-0 z-40 shrink-0"
        dir="rtl"
      >
        {/* السطر الأول: أزرار العمليات والتصدير */}
        <div className="grid grid-cols-5 gap-1.5 w-full">
          <button
            type="button"
            id="print-preview-execute-button"
            onClick={handleExecutePrint}
            className="toolbar-item-btn btn-cyan cursor-pointer"
            title="إرسال أمر الطباعة المباشر"
          >
            <Printer className="w-3.5 h-3.5 shrink-0" />
            <span>طباعة</span>
          </button>

          <button
            type="button"
            onClick={handleExecuteExportPdf}
            disabled={isExporting}
            className="toolbar-item-btn btn-red cursor-pointer disabled:opacity-50"
            title="تصدير وحفظ المستند بتنسيق PDF عالي الجودة"
          >
            <Download className="w-3.5 h-3.5 shrink-0" />
            <span>
              {isExporting
                ? exportProgress
                  ? `${exportProgress.current}/${exportProgress.total}`
                  : 'جاري...'
                : 'حفظ PDF'}
            </span>
          </button>

          <button
            type="button"
            onClick={() => handleSharePdfNow('system')}
            disabled={isExporting}
            className="toolbar-item-btn btn-green cursor-pointer disabled:opacity-50"
            title="مشاركة المستند عبر تطبيقات النظام"
          >
            <Share2 className="w-3.5 h-3.5 shrink-0" />
            <span>مشاركة</span>
          </button>

          <button
            type="button"
            onClick={handleCapturePreviewScreenshot}
            disabled={isCapturingScreenshot}
            className="toolbar-item-btn btn-light cursor-pointer disabled:opacity-50"
            title="التقاط وتصدير الصفحة كصورة عالية الدقة 300 DPI"
          >
            <Camera className="w-3.5 h-3.5 shrink-0 text-teal-300" />
            <span>{isCapturingScreenshot ? 'جاري...' : 'تصدير صورة'}</span>
          </button>

          <button
            type="button"
            onClick={() => setShowSettingsSidebar(!showSettingsSidebar)}
            className={`toolbar-item-btn btn-light cursor-pointer ${showSettingsSidebar ? 'ring-1 ring-blue-400 bg-slate-700' : ''}`}
            title="إظهار / إخفاء لوحة إعدادات الطباعة والتخطيط"
          >
            <Sliders className="w-3.5 h-3.5 shrink-0 text-blue-300" />
            <span>الإعدادات</span>
          </button>
        </div>

        {/* السطر الثاني: أزرار التنقل والعرض */}
        <div className="grid grid-cols-5 gap-1.5 w-full">
          {/* 1. أداة التنقل بين الصفحات */}
          <div className="inline-flex items-center justify-between bg-slate-900/70 border border-white/15 rounded-[7px] px-1 min-h-[36px] text-[11px]">
            <button
              type="button"
              onClick={() => scrollToPreviewPage(currentPage - 1)}
              disabled={currentPage <= 1}
              className="p-1 rounded hover:bg-slate-700 disabled:opacity-35 cursor-pointer shrink-0"
              title="الصفحة السابقة"
            >
              <ChevronRight className="w-3.5 h-3.5" />
            </button>
            <span className="font-mono font-bold text-amber-300 truncate text-center px-0.5">
              {currentPage}/{totalPages}
            </span>
            <button
              type="button"
              onClick={() => scrollToPreviewPage(currentPage + 1)}
              disabled={currentPage >= totalPages}
              className="p-1 rounded hover:bg-slate-700 disabled:opacity-35 cursor-pointer shrink-0"
              title="الصفحة التالية"
            >
              <ChevronLeft className="w-3.5 h-3.5" />
            </button>
          </div>

          {/* 2. أداة التحكم بنسبة التكبير والتصغير */}
          <div className="preview-zoom-controls w-full justify-between min-h-[36px]">
            <button
              type="button"
              className="toolbar-item-btn btn-light shrink-0"
              onClick={() => {
                setHasUserAdjustedZoom(true);
                setZoom((z) => Math.max(z - 10, 25));
              }}
              title="تصغير العرض"
            >
              -
            </button>
            <span
              className="zoom-percentage-display flex-1 min-w-0 truncate"
              onClick={() => {
                setHasUserAdjustedZoom(false);
                setZoom(fitWidthZoom);
              }}
              title="انقر لملاءمة الورقة مع عرض الشاشة"
            >
              {Math.round(zoom)}%
            </span>
            <button
              type="button"
              className="toolbar-item-btn btn-light shrink-0"
              onClick={() => {
                setHasUserAdjustedZoom(true);
                setZoom((z) => Math.min(z + 10, 200));
              }}
              title="تكبير العرض"
            >
              +
            </button>
          </div>

          {/* 3. زر ملاءمة عرض المستند للشاشة */}
          <button
            type="button"
            onClick={() => {
              setHasUserAdjustedZoom(false);
              setZoom(fitWidthZoom);
            }}
            className="toolbar-item-btn btn-light cursor-pointer"
            title="ملاءمة تلقائية لعرض الصفحة"
          >
            <Maximize2 className="w-3.5 h-3.5 shrink-0 text-sky-300" />
            <span>ملاءمة</span>
          </button>

          {/* 4. زر التبديل بين وضع العرض المتصل والفردي */}
          <button
            type="button"
            onClick={() => {
              const nextMode = viewMode === 'single' ? 'all' : 'single';
              setViewMode(nextMode);
              if (nextMode === 'all') {
                window.setTimeout(() => scrollToPreviewPage(currentPage), 60);
              }
            }}
            className={`toolbar-item-btn btn-light cursor-pointer ${viewMode === 'all' ? 'ring-1 ring-blue-400 bg-blue-700' : ''}`}
            title="التبديل بين العرض المتصل لكل الصفحات أو العرض الفردي"
          >
            <LayoutGrid className="w-3.5 h-3.5 shrink-0" />
            <span>{viewMode === 'all' ? 'متصل' : 'فردي'}</span>
          </button>

          {/* 5. زر الإغلاق في أقصى اليسار */}
          <button
            type="button"
            id="print-preview-close-button"
            onClick={onClose}
            className="toolbar-item-btn btn-light cursor-pointer hover:bg-rose-900/80 text-rose-200"
            title="إغلاق نافذة المعاينة"
          >
            <X className="w-3.5 h-3.5 shrink-0" />
            <span>إغلاق</span>
          </button>
        </div>
      </div>

      {/* Unscaled 1:1 Live DOM Export Source for 100% Parity with PDF / Print / Image Export */}
      <div
        id="print-preview-export-source"
        aria-hidden="true"
        className="no-print"
        style={{
          position: 'fixed',
          left: '0',
          top: '0',
          width: `${unifiedPaperMetrics.widthPx}px`,
          height: 'auto',
          overflow: 'visible',
          pointerEvents: 'none',
          opacity: 0,
          zIndex: -99999,
        }}
      >
            {Array.from({ length: totalPages }).map((_, pIdx) => {
              const pageNum = pIdx + 1;
              return (
                <div
                  key={`unscaled-export-page-${pIdx}`}
                  data-export-page-index={pIdx}
                  data-export-page-num={pageNum}
                  dir={mode === 'word' ? unifiedPaperMetrics.capacity.direction : 'rtl'}
                  style={{
                    width: `${unifiedPaperMetrics.widthPx}px`,
                    minHeight: `${unifiedPaperMetrics.heightPx}px`,
                    height: mode === 'word' ? `${unifiedPaperMetrics.heightPx}px` : 'auto',
                    maxHeight: mode === 'word' ? `${unifiedPaperMetrics.heightPx}px` : 'none',
                    boxSizing: 'border-box',
                    backgroundColor: effectivePreviewSheetBgColor,
                    padding: 0,
                    margin: 0,
                    display: 'flex',
                    flexDirection: 'column',
                    justifyContent: 'flex-start',
                    alignItems: 'stretch',
                    overflow: mode === 'word' ? 'hidden' : 'visible',
                    position: 'relative',
                    filter: colorMode === 'grayscale' ? 'grayscale(100%)' : 'none',
                  }}
                  className="print-preview-export-sheet print-page-sheet text-slate-900 relative flex flex-col justify-start"
                >
                  {/* Authentic Page Border & Decorative Frame matching WordEditor */}
                  {mode === 'word' && effectivePreviewDocState && (
                    <PageBorderDecorator
                      docState={effectivePreviewDocState}
                      pageWidthCm={unifiedPaperMetrics.widthCm}
                      pageHeightCm={unifiedPaperMetrics.heightCm}
                      totalPages={totalPages}
                      pageNumber={wordPageNumberMap[pIdx] || pageNum}
                    />
                  )}

                  {/* Watermark Overlay */}
                  {wordState?.watermarkText && (
                    <div
                      style={{ position: 'absolute', inset: 0, display: 'flex', alignItems: 'center', justifyContent: 'center', pointerEvents: 'none', userSelect: 'none', overflow: 'hidden', zIndex: 0 }}
                      className="absolute inset-0 flex items-center justify-center pointer-events-none select-none overflow-hidden z-0"
                    >
                      <span
                        style={{ transform: 'rotate(-45deg)', color: 'rgba(148, 163, 184, 0.35)', fontSize: '72px', fontWeight: 700, fontFamily: 'serif', textTransform: 'uppercase', letterSpacing: '0.1em', whiteSpace: 'nowrap' }}
                        className="text-slate-300/40 text-7xl font-bold -rotate-45 font-serif uppercase tracking-widest whitespace-nowrap"
                      >
                        {wordState.watermarkText}
                      </span>
                    </div>
                  )}

                  {/* Page Header (Word mode only) */}
                  {mode === 'word' && showHeader && (
                    <div
                      style={{
                        width: '100%',
                        paddingLeft: `${effectiveMargins.left}cm`,
                        paddingRight: `${effectiveMargins.right}cm`,
                        paddingTop: `${unifiedPaperMetrics.showBorders ? '0.35cm' : '0.15cm'}`,
                        paddingBottom: '0.1cm',
                        height: `${unifiedPaperMetrics.headerHeightCm}cm`,
                        minHeight: `${unifiedPaperMetrics.headerHeightCm}cm`,
                        maxHeight: `${unifiedPaperMetrics.headerHeightCm}cm`,
                        boxSizing: 'border-box',
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        flexShrink: 0,
                        position: 'relative',
                        zIndex: 10,
                      }}
                      className="border-b border-transparent flex items-center justify-between text-xs text-slate-500 shrink-0 relative z-10"
                    >
                      <div
                        style={{ width: '100%', height: '100%', position: 'relative', display: 'flex', alignItems: 'center', justifyContent: 'space-between', overflow: 'hidden', padding: '0 4px' }}
                        className="w-full h-full relative flex items-center justify-between overflow-hidden px-1"
                      >
                        <div
                          className="flex-1 overflow-hidden leading-normal truncate"
                          style={{
                            flex: 1,
                            overflow: 'hidden',
                            whiteSpace: 'nowrap',
                            textOverflow: 'ellipsis',
                            fontFamily: unifiedPaperMetrics.capacity.fontFamily,
                            color: wordState?.textColor || '#1e293b',
                            fontSize: `${Math.max(10, unifiedPaperMetrics.capacity.fontSizePt - 2)}pt`,
                            textAlign: unifiedPaperMetrics.capacity.textAlign as any,
                            direction: unifiedPaperMetrics.capacity.direction,
                          }}
                        >
                          {headerText}
                        </div>
                        {renderPreviewPageNumberPill(pIdx, true)}
                      </div>
                    </div>
                  )}
                  {mode === 'word' && !showHeader && renderFloatingEdgePageNumber(pIdx, true)}

                  {/* Content View */}
                  <div
                    className={mode === 'word' ? 'shrink-0 overflow-hidden relative z-10' : 'flex-1 overflow-visible relative z-10'}
                    style={
                      mode === 'word'
                        ? {
                            width: '100%',
                            paddingLeft: `${effectiveMargins.left}cm`,
                            paddingRight: `${effectiveMargins.right}cm`,
                            paddingTop: `${unifiedPaperMetrics.bodyPaddingTopCm}cm`,
                            paddingBottom: `${unifiedPaperMetrics.bodyPaddingBottomCm}cm`,
                            height: `calc(${unifiedPaperMetrics.heightCm}cm - ${unifiedPaperMetrics.headerHeightCm + unifiedPaperMetrics.footerHeightCm}cm)`,
                            minHeight: `calc(${unifiedPaperMetrics.heightCm}cm - ${unifiedPaperMetrics.headerHeightCm + unifiedPaperMetrics.footerHeightCm}cm)`,
                            maxHeight: `calc(${unifiedPaperMetrics.heightCm}cm - ${unifiedPaperMetrics.headerHeightCm + unifiedPaperMetrics.footerHeightCm}cm)`,
                            boxSizing: 'border-box',
                            flexShrink: 0,
                            overflow: 'hidden',
                            position: 'relative',
                            zIndex: 10,
                          }
                        : {
                            paddingLeft: `${effectiveMargins.left}cm`,
                            paddingRight: `${effectiveMargins.right}cm`,
                            paddingTop: `${effectiveMargins.top}cm`,
                            paddingBottom: `${effectiveMargins.bottom}cm`,
                            boxSizing: 'border-box',
                            flex: 1,
                            overflow: 'visible',
                            position: 'relative',
                            zIndex: 10,
                          }
                    }
                  >
                    {renderDocumentPageContent(pIdx)}
                  </div>

                  {/* Page Footer (Word mode only) */}
                  {mode === 'word' && showFooter && (
                    <div
                      style={{
                        width: '100%',
                        paddingLeft: `${effectiveMargins.left}cm`,
                        paddingRight: `${effectiveMargins.right}cm`,
                        height: `${unifiedPaperMetrics.footerHeightCm}cm`,
                        minHeight: `${unifiedPaperMetrics.footerHeightCm}cm`,
                        maxHeight: `${unifiedPaperMetrics.footerHeightCm}cm`,
                        boxSizing: 'border-box',
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        flexShrink: 0,
                        position: 'relative',
                        zIndex: 10,
                      }}
                      className="border-t border-transparent flex items-center justify-between text-xs text-slate-500 shrink-0 relative z-10"
                    >
                      <div
                        style={{ width: '100%', height: '100%', position: 'relative', display: 'flex', alignItems: 'center', justifyContent: 'space-between', overflow: 'hidden', padding: '0 12px' }}
                        className="w-full h-full relative flex items-center justify-between overflow-hidden px-3"
                      >
                        <div
                          className="flex-1 overflow-hidden leading-normal truncate"
                          style={{
                            flex: 1,
                            overflow: 'hidden',
                            whiteSpace: 'nowrap',
                            textOverflow: 'ellipsis',
                            fontFamily: unifiedPaperMetrics.capacity.fontFamily,
                            color: wordState?.textColor || '#475569',
                            fontSize: `${Math.max(10, unifiedPaperMetrics.capacity.fontSizePt - 3)}pt`,
                            textAlign: unifiedPaperMetrics.capacity.textAlign as any,
                            direction: unifiedPaperMetrics.capacity.direction,
                          }}
                        >
                          {footerText}
                        </div>
                        {renderPreviewPageNumberPill(pIdx, false)}
                      </div>
                    </div>
                  )}
                  {mode === 'word' && !showFooter && renderFloatingEdgePageNumber(pIdx, false)}
                </div>
              );
            })}
        </div>

      {/* Screenshot Preview Modal (نافذة معاينة لقطة الشاشة مع أدوات التحميل والطباعة والمشاركة) */}
      <ScreenshotPreviewModal
        isOpen={isScreenshotPreviewOpen}
        onClose={() => setIsScreenshotPreviewOpen(false)}
        screenshotDataUrl={screenshotDataUrl || ''}
        screenshotBlob={screenshotBlob}
        documentTitle={(mode === 'word' ? wordState?.title : excelTitle) || 'مستند'}
        pageNumber={currentPage}
      />

      {/* Folder Manager Modal (نافذة اختيار وإدارة مجلدات الحفظ في وحدة التخزين أو SD) */}
      <FolderManagerModal
        isOpen={isFolderManagerOpen}
        onClose={() => setIsFolderManagerOpen(false)}
        currentFolder={activeFolder}
        currentStorage={storageType}
        onSelectFolder={handleSelectSaveDestination}
      />

      {/* Toast notification banner (rendered above bottom dock) */}
      {screenshotToast && (
        <div
          style={{ bottom: `${bottomDockHeight + 14}px` }}
          className="fixed left-1/2 -translate-x-1/2 z-[300] bg-slate-900 border border-teal-500/80 text-white px-4 py-2.5 rounded-2xl shadow-2xl flex items-center gap-2.5 text-xs font-bold animate-in fade-in slide-in-from-bottom-2"
        >
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          <span>{screenshotToast}</span>
        </div>
      )}
    </div>
  );
};
