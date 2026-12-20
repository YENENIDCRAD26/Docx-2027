import React, { useState, useEffect, useRef } from 'react';
import {
  Keyboard,
  Smartphone,
  Check,
  ZoomIn,
  ZoomOut,
  FileText,
  Table,
  Globe,
  BookOpen,
  Folder,
  ChevronUp,
  ChevronDown,
  Plus,
  Sheet as SheetIcon,
  Zap,
  Pin,
  X,
  HelpCircle,
  Undo,
  Redo,
  Save,
  Copy,
  Clipboard,
  Scissors,
  Maximize2,
  Bold,
  Italic,
  Underline,
  Printer,
  Search,
  Sigma,
  Trash2,
  CornerDownLeft,
  Sparkles,
  ClipboardList,
  RefreshCw,
  Delete,
  Shapes,
  Volume2,
  VolumeX,
  GripHorizontal,
  RotateCcw,
  Minimize2,
  Move,
  Eye,
  EyeOff,
  Layers,
} from 'lucide-react';
import { ShapeGalleryPanel } from './WordEditor/ShapeGalleryPanel';
import type { ShapeCatalogItem } from '../utils/shapeCatalog';
import { AppMode, ExcelSheet } from '../types';
import { AndroidShortcutEngine } from '../utils/androidShortcutEngine';
import type { InputSurfaceMode } from '../hooks/useSmartInputSurfaceSwitcher';
import {
  getKeyboardSoundEnabled,
  setKeyboardSoundEnabled,
  playKeyClickSound,
  warmupKeyboardAudio,
} from '../utils/keyboardSound';
import {
  getContextualKeyboardSuggestions,
  extractTypingContext,
  extractDocumentContext,
  recordLearnedWord,
  TextSuggestion,
  DocumentContextCache,
} from '../utils/predictiveTextEngine';
import {
  ClipboardHistoryItem,
  CLIPBOARD_HISTORY_EVENT,
  getClipboardHistory,
  addClipboardHistoryItem,
  togglePinClipboardItem,
  removeClipboardHistoryItem,
  clearUnpinnedClipboardHistory,
  formatClipboardTimeAgo,
} from '../utils/clipboardHistory';

export interface BottomStatusBarProps {
  mode: AppMode;
  zoom: number;
  onZoomChange: (newZoom: number) => void;
  onExecuteShortcut: (action: string) => void;
  statusText?: string;
  wordCount?: number;
  charCount?: number;
  pageCount?: number;
  selectedCell?: string;
  sheets?: ExcelSheet[];
  activeSheetId?: string;
  onSelectSheet?: (id: string) => void;
  onAddSheet?: () => void;
  onRenameSheet?: (id: string, newName: string) => void;
  isKeyboardOpen?: boolean;
  onToggleKeyboard?: () => void;
  viewMode?: 'page' | 'web' | 'reading';
  onViewModeChange?: (newViewMode: 'page' | 'web' | 'reading') => void;
  isReadingMode?: boolean;
  onToggleReadingMode?: () => void;
  onOpenStorageManager?: () => void;
  isBarsHidden?: boolean;
  onToggleBarsHidden?: () => void;
  isCustomKeyboardOpen?: boolean;
  onToggleCustomKeyboard?: () => void;
  onActivateSystemKeyboard?: () => void;
  activeInputSurface?: InputSurfaceMode;
  keyboardHeight?: number;
  isDarkMode?: boolean;
  onInsertShapeHtml?: (html: string, item?: ShapeCatalogItem) => void;
  onBeforeOpenShapes?: () => void;
  onKeyboardLayoutModeChange?: (layoutMode: 'docked' | 'floating') => void;
}

const KEYBOARD_LAYOUT_MODE_KEY = 'office_keyboard_layout_mode_v1';
const KEYBOARD_FLOATING_POS_KEY = 'office_keyboard_floating_pos_v1';
const KEYBOARD_TOPBAR_HIDDEN_KEY = 'office_keyboard_topbar_hidden_v1';
const KEYBOARD_TRANSPARENT_GAPS_KEY = 'office_keyboard_transparent_gaps_v1';

const getEstimatedFloatingDims = (hasPredictionBar: boolean, isTopBarHidden: boolean = false) => {
  const vw = typeof window !== 'undefined' ? window.innerWidth : 400;
  const vh = typeof window !== 'undefined' ? window.innerHeight : 760;
  const width = Math.min(Math.max(296, Math.round(vw * 0.94)), 560);
  const rowsHeight = vw >= 640 ? 150 : 138;
  const bottomBarHeight = 49;
  const topBarHeight = isTopBarHidden ? 0 : 38;
  const predBarHeight = hasPredictionBar ? 28 : 0;
  const baseHeight = topBarHeight + predBarHeight + rowsHeight + bottomBarHeight + 6;
  const height = Math.min(baseHeight, Math.max(178, vh - 86));
  return { vw, vh, width, height };
};

const clampFloatingPos = (
  x: number,
  y: number,
  width: number,
  height: number,
  minTop: number = 8
): { x: number; y: number } => {
  const vw = typeof window !== 'undefined' ? window.innerWidth : 400;
  const vh = typeof window !== 'undefined' ? window.innerHeight : 760;
  const maxX = Math.max(8, vw - width - 8);
  const maxY = Math.max(minTop, vh - height - 54);
  return {
    x: Math.round(Math.max(8, Math.min(x, maxX))),
    y: Math.round(Math.max(minTop, Math.min(y, maxY))),
  };
};

const getDefaultFloatingPos = (hasPredictionBar: boolean, isTopBarHidden: boolean = false): { x: number; y: number } => {
  const { vw, vh, width, height } = getEstimatedFloatingDims(hasPredictionBar, isTopBarHidden);
  return clampFloatingPos(
    Math.round((vw - width) / 2),
    vh - height - 66,
    width,
    height,
    isTopBarHidden ? 28 : 8
  );
};

type KeyboardLayerId = 'letters' | 'arabic' | 'numbers' | 'math' | 'shapes' | 'punctuation';

const KEYBOARD_LAYER_ORDER: KeyboardLayerId[] = ['letters', 'arabic', 'numbers', 'math', 'shapes', 'punctuation'];

type ThreeRowLayerId = 'letters' | 'arabic' | 'numbers' | 'math' | 'shapes' | 'punctuation';

interface LayerRowSpec {
  dir: 'ltr' | 'rtl';
  keys: string[];
}

const THREE_ROW_LAYERS: Record<ThreeRowLayerId, { rows: LayerRowSpec[] }> = {
  arabic: {
    rows: [
      { dir: 'rtl', keys: ['د', 'ج', 'ح', 'خ', 'ه', 'ع', 'غ', 'ف', 'ق', 'ث', 'ص', 'ض', 'ذ'] },
      { dir: 'rtl', keys: ['ط', 'ك', 'م', 'ن', 'ت', 'ا', 'ل', 'ب', 'ي', 'س', 'ش'] },
      { dir: 'rtl', keys: ['ظ', 'ز', 'و', 'ة', 'ى', 'لا', 'ر', 'ؤ', 'ذ', 'ئ', 'ء', '\u0640'] },
    ],
  },
  letters: {
    rows: [
      { dir: 'ltr', keys: ['q', 'w', 'e', 'r', 't', 'y', 'u', 'i', 'o', 'p'] },
      { dir: 'ltr', keys: ['a', 's', 'd', 'f', 'g', 'h', 'j', 'k', 'l'] },
      { dir: 'ltr', keys: ['z', 'x', 'c', 'v', 'b', 'n', 'm'] },
    ],
  },
  numbers: {
    rows: [
      { dir: 'ltr', keys: ['1', '2', '3', '4', '5', '6', '7', '8', '9', '0'] },
      { dir: 'ltr', keys: ['١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩', '٠'] },
      { dir: 'ltr', keys: ['+', '-', '×', '÷', '=', '%', '.', '،', '/', ':', '(', ')', '$'] },
    ],
  },
  math: {
    rows: [
      { dir: 'ltr', keys: ['+', '-', '×', '÷', '=', '≠', '≈', '±', '<', '>', '≤', '≥'] },
      { dir: 'ltr', keys: ['√', '²', '³', '½', '¼', '¾', '°', '%', '‰', 'π', '∞', 'µ'] },
      { dir: 'ltr', keys: ['∑', '∫', '∆', '¬', '∈', '∉', '⊂', '⊃', '∀', '∃', '∩', '∪'] },
    ],
  },
  shapes: {
    rows: [
      { dir: 'ltr', keys: ['•', '◦', '·', '✓', '✗', '★', '☆', '☐', '☑', '☒', '§', '¶'] },
      { dir: 'ltr', keys: ['←', '→', '↑', '↓', '↔', '➔', '⬅', '➡', '▲', '▼', '◀', '▶'] },
      { dir: 'ltr', keys: ['■', '□', '◆', '◇', '●', '○', '▪', '▫', '─', '│', '┌', '┘'] },
    ],
  },
  punctuation: {
    rows: [
      { dir: 'ltr', keys: ['(', ')', '[', ']', '{', '}', '"', "'", '-', '_'] },
      { dir: 'ltr', keys: [':', ';', '!', '?', '@', '#', '&', '\\', '|', '/'] },
      { dir: 'rtl', keys: ['،', '؛', '؟', '.', '…', '«', '»', '“', '”', '—', '~', 'ـ'] },
    ],
  },
};

const KEYBOARD_LAYER_CONFIG: Record<
  KeyboardLayerId,
  {
    label: string;
    badgeClassDark: string;
    badgeClassLight: string;
    keys: string[];
  }
> = {
  letters: {
    label: 'EN ⇄',
    badgeClassDark: 'bg-indigo-900 hover:bg-indigo-800 text-indigo-100 border-indigo-600',
    badgeClassLight: 'bg-indigo-600 hover:bg-indigo-700 text-white border-indigo-700',
    keys: THREE_ROW_LAYERS.letters.rows.flatMap((r) => r.keys),
  },
  arabic: {
    label: 'AR ⇄',
    badgeClassDark: 'bg-teal-900 hover:bg-teal-800 text-teal-100 border-teal-600',
    badgeClassLight: 'bg-teal-600 hover:bg-teal-700 text-white border-teal-700',
    keys: THREE_ROW_LAYERS.arabic.rows.flatMap((r) => r.keys),
  },
  numbers: {
    label: '123 ⇄',
    badgeClassDark: 'bg-blue-900 hover:bg-blue-800 text-blue-100 border-blue-600',
    badgeClassLight: 'bg-blue-600 hover:bg-blue-700 text-white border-blue-700',
    keys: THREE_ROW_LAYERS.numbers.rows.flatMap((r) => r.keys),
  },
  math: {
    label: '∑ ⇄',
    badgeClassDark: 'bg-emerald-900 hover:bg-emerald-800 text-emerald-100 border-emerald-600',
    badgeClassLight: 'bg-emerald-600 hover:bg-emerald-700 text-white border-emerald-700',
    keys: THREE_ROW_LAYERS.math.rows.flatMap((r) => r.keys),
  },
  shapes: {
    label: '◆ ⇄',
    badgeClassDark: 'bg-purple-900 hover:bg-purple-800 text-purple-100 border-purple-600',
    badgeClassLight: 'bg-purple-600 hover:bg-purple-700 text-white border-purple-700',
    keys: THREE_ROW_LAYERS.shapes.rows.flatMap((r) => r.keys),
  },
  punctuation: {
    label: '؟! ⇄',
    badgeClassDark: 'bg-amber-900 hover:bg-amber-800 text-amber-100 border-amber-600',
    badgeClassLight: 'bg-amber-600 hover:bg-amber-700 text-white border-amber-700',
    keys: THREE_ROW_LAYERS.punctuation.rows.flatMap((r) => r.keys),
  },
};

const ARABIC_BASE_DIACRITICS = [
  '\u064E', // فتحة
  '\u064F', // ضمة
  '\u0650', // كسرة
  '\u0652', // سكون
  '\u0651', // شدة
  '\u064B', // تنوين فتح
  '\u064C', // تنوين ضم
  '\u064D', // تنوين كسر
  '\u0651\u064E', // شدة وفتحة
  '\u0651\u064F', // شدة وضمة
  '\u0651\u0650', // شدة وكسرة
];

const ARABIC_CUSTOM_LONG_PRESS_VARIANTS: Record<string, string[]> = {
  ا: ['ا', 'أ', 'إ', 'آ', 'أَ', 'إِ', 'أُ', 'اً', 'اٍ', 'اّ'],
  و: ['و', 'ؤ', 'وَ', 'وُ', 'وِ', 'وْ', 'وّ', 'وً', 'وٌ', 'وٍ'],
  ي: ['ي', 'ى', 'ئ', 'يَ', 'يُ', 'يِ', 'يْ', 'يّ', 'ياً', 'يٍ'],
  ى: ['ى', 'ي', 'ئ', 'ىً', 'ىَ', 'ىِ'],
  ة: ['ة', 'ه', 'ةً', 'ةٌ', 'ةٍ', 'ةَ', 'ةُ', 'ةِ'],
  ه: ['ه', 'ة', 'هَ', 'هُ', 'هِ', 'هْ', 'هّ', 'هً', 'هٌ', 'هٍ'],
  ت: ['ت', 'ة', 'تَ', 'تُ', 'تِ', 'تْ', 'تّ', 'تً', 'تٌ', 'تٍ', 'تَّ'],
  ك: ['ك', 'كَ', 'كُ', 'كِ', 'كْ', 'كّ', 'كً', 'كٌ', 'كٍ', 'كَّ', 'گ'],
  لا: ['لا', 'لأ', 'لإ', 'لآ', 'لَا', 'لَأ', 'لِإ'],
  ء: ['ء', 'أ', 'إ', 'آ', 'ؤ', 'ئ'],
  ؤ: ['ؤ', 'و', 'ؤَ', 'ؤُ', 'ؤِ', 'ؤْ'],
  ئ: ['ئ', 'ي', 'ى', 'ئَ', 'ئُ', 'ئِ', 'ئْ'],
  '\u0640': ['\u0640', '\u064E', '\u064F', '\u0650', '\u0652', '\u0651', '\u064B', '\u064C', '\u064D'],
};

const getArabicLongPressVariants = (ch: string): string[] | null => {
  if (ARABIC_CUSTOM_LONG_PRESS_VARIANTS[ch]) {
    return ARABIC_CUSTOM_LONG_PRESS_VARIANTS[ch];
  }
  if (/^[\u0621-\u064A]$/.test(ch)) {
    return [ch, ...ARABIC_BASE_DIACRITICS.map((d) => ch + d)];
  }
  return null;
};

// خريطة انعكاس الأحرف المقابلة بين لوحة المفاتيح العربية والإنجليزية (Standard 101 AR/EN)
const ARABIC_TO_ENGLISH_MIRROR_MAP: Record<string, string> = {
  ذ: '`',
  ض: 'Q',
  ص: 'W',
  ث: 'E',
  ق: 'R',
  ف: 'T',
  غ: 'Y',
  ع: 'U',
  ه: 'I',
  خ: 'O',
  ح: 'P',
  ج: '[',
  د: ']',
  ش: 'A',
  س: 'S',
  ي: 'D',
  ب: 'F',
  ل: 'G',
  ا: 'H',
  ت: 'J',
  ن: 'K',
  م: 'L',
  ك: ';',
  ط: "'",
  ئ: 'Z',
  ء: 'X',
  ؤ: 'C',
  ر: 'V',
  لا: 'B',
  ى: 'N',
  ة: 'M',
  و: ',',
  ز: '.',
  ظ: '/',
};

const ENGLISH_TO_ARABIC_MIRROR_MAP: Record<string, string> = {
  q: 'ض',
  w: 'ص',
  e: 'ث',
  r: 'ق',
  t: 'ف',
  y: 'غ',
  u: 'ع',
  i: 'ه',
  o: 'خ',
  p: 'ح',
  a: 'ش',
  s: 'س',
  d: 'ي',
  f: 'ب',
  g: 'ل',
  h: 'ا',
  j: 'ت',
  k: 'ن',
  l: 'م',
  z: 'ئ',
  x: 'ء',
  c: 'ؤ',
  v: 'ر',
  b: 'لا',
  n: 'ى',
  m: 'ة',
};

const getDualLanguageMirrorChar = (layer: KeyboardLayerId, rawChar: string): string | null => {
  if (layer === 'arabic') {
    return ARABIC_TO_ENGLISH_MIRROR_MAP[rawChar] || null;
  }
  if (layer === 'letters') {
    return ENGLISH_TO_ARABIC_MIRROR_MAP[rawChar.toLowerCase()] || null;
  }
  return null;
};

export const BottomStatusBarWithModifiers: React.FC<BottomStatusBarProps> = ({
  mode,
  zoom,
  onZoomChange,
  onExecuteShortcut,
  statusText = 'محفوظ ✓',
  wordCount,
  charCount,
  pageCount,
  selectedCell,
  sheets = [],
  activeSheetId,
  onSelectSheet,
  onAddSheet,
  onRenameSheet,
  isKeyboardOpen = false,
  onToggleKeyboard,
  viewMode = 'page',
  onViewModeChange,
  isReadingMode = false,
  onToggleReadingMode,
  onOpenStorageManager,
  isBarsHidden = false,
  onToggleBarsHidden,
  isCustomKeyboardOpen,
  onToggleCustomKeyboard,
  onActivateSystemKeyboard,
  activeInputSurface,
  keyboardHeight: propKeyboardHeight,
  isDarkMode: propIsDarkMode,
  onInsertShapeHtml,
  onBeforeOpenShapes,
  onKeyboardLayoutModeChange,
}) => {
  // حالات تفعيل أزرار الاختصار الافتراضية على شاشة اللمس
  const [ctrlActive, setCtrlActive] = useState(false);
  const [altActive, setAltActive] = useState(false);
  const [shiftActive, setShiftActive] = useState(false);
  const [internalKeyboardHeight, setInternalKeyboardHeight] = useState(0);

  // صوت النقر الميكانيكي السريع عبر Web Audio API وحالة الوضع العائم / المثبّت
  const [isSoundEnabled, setIsSoundEnabled] = useState<boolean>(() => getKeyboardSoundEnabled());
  const [keyboardLayoutMode, setKeyboardLayoutMode] = useState<'docked' | 'floating'>(() => {
    if (typeof window === 'undefined') return 'docked';
    try {
      const saved = localStorage.getItem(KEYBOARD_LAYOUT_MODE_KEY);
      return saved === 'floating' ? 'floating' : 'docked';
    } catch {
      return 'docked';
    }
  });
  const [isTopBarHidden, setIsTopBarHidden] = useState<boolean>(() => {
    if (typeof window === 'undefined') return false;
    try {
      return localStorage.getItem(KEYBOARD_TOPBAR_HIDDEN_KEY) === '1';
    } catch {
      return false;
    }
  });
  const [isTransparentGapsMode, setIsTransparentGapsMode] = useState<boolean>(() => {
    if (typeof window === 'undefined') return true;
    try {
      const saved = localStorage.getItem(KEYBOARD_TRANSPARENT_GAPS_KEY);
      return saved === null ? true : saved === '1';
    } catch {
      return true;
    }
  });
  const [floatingPos, setFloatingPos] = useState<{ x: number; y: number }>(() => {
    if (typeof window === 'undefined') return { x: 12, y: 360 };
    const hiddenTop = (() => {
      try {
        return localStorage.getItem(KEYBOARD_TOPBAR_HIDDEN_KEY) === '1';
      } catch {
        return false;
      }
    })();
    const { width, height } = getEstimatedFloatingDims(false, hiddenTop);
    try {
      const raw = localStorage.getItem(KEYBOARD_FLOATING_POS_KEY);
      if (raw) {
        const parsed = JSON.parse(raw) as { x?: number; y?: number };
        if (typeof parsed.x === 'number' && typeof parsed.y === 'number') {
          return clampFloatingPos(parsed.x, parsed.y, width, height, hiddenTop ? 28 : 8);
        }
      }
    } catch {}
    return getDefaultFloatingPos(false, hiddenTop);
  });
  const floatingPosRef = useRef(floatingPos);
  floatingPosRef.current = floatingPos;
  const floatingDragRef = useRef<{
    active: boolean;
    pointerId: number;
    startX: number;
    startY: number;
    originX: number;
    originY: number;
    width: number;
    height: number;
  } | null>(null);
  const [isDraggingFloatingKeyboard, setIsDraggingFloatingKeyboard] = useState(false);

  // وضع تثبيت الاختصارات (Sticky Mode) لتنفيذ عدة اختصارات متتالية
  const [isStickyMode, setIsStickyMode] = useState(false);
  // إشعار HUD فوري عند تنفيذ الاختصار
  const [executedShortcutToast, setExecutedShortcutToast] = useState<{ label: string; key: number } | null>(null);
  // كشف مفاتيح التعديل النشطة على لوحة المفاتيح الفيزيائية (Hardware Keyboard)
  const [isPhysicalModifierActive, setIsPhysicalModifierActive] = useState({ ctrl: false, alt: false, shift: false });
  // إمكانية توسيع لوحة الاختصارات السريعة يدوياً
  const [isShortcutsDeckExpanded, setIsShortcutsDeckExpanded] = useState(false);

  const showToastForAction = (action: string) => {
    const label = AndroidShortcutEngine.getActionLabel(action);
    setExecutedShortcutToast({ label, key: Date.now() });
    setTimeout(() => {
      setExecutedShortcutToast((prev) => (prev && Date.now() - prev.key >= 1700 ? null : prev));
    }, 1800);
  };

  const EDITOR_SCOPED_WORD_ACTIONS = new Set([
    'bold',
    'italic',
    'underline',
    'copy',
    'cut',
    'paste',
    'selectAll',
    'alignCenter',
    'alignRight',
    'alignLeft',
    'alignJustify',
    'pageBreak',
    'delete',
    'link',
  ]);

  const triggerShortcutAction = (action: string) => {
    playKeyClickSound('modifier', isSoundEnabled);
    if (mode === 'word' && (action === 'undo' || action === 'redo')) {
      const { targetEl } = resolveActiveEditableAndRange();
      if (targetEl && targetEl.isContentEditable) {
        dispatchWordVirtualSync(targetEl);
      }
    }
    if (mode === 'word' && EDITOR_SCOPED_WORD_ACTIONS.has(action)) {
      ensureEditableFocus();
    }
    onExecuteShortcut(action);
    showToastForAction(action);
    if (!isStickyMode) {
      setCtrlActive(false);
      setAltActive(false);
      setShiftActive(false);
      setIsShortcutsDeckExpanded(false);
    }
  };

  // استشعار مفاتيح لوحة المفاتيح الفيزيائية (Control / Alt / Shift)
  useEffect(() => {
    const handlePhysicalModifiers = (e: KeyboardEvent) => {
      setIsPhysicalModifierActive({
        ctrl: Boolean(e.ctrlKey || e.metaKey),
        alt: Boolean(e.altKey),
        shift: Boolean(e.shiftKey),
      });
    };
    window.addEventListener('keydown', handlePhysicalModifiers, true);
    window.addEventListener('keyup', handlePhysicalModifiers, true);
    return () => {
      window.removeEventListener('keydown', handlePhysicalModifiers, true);
      window.removeEventListener('keyup', handlePhysicalModifiers, true);
    };
  }, []);

  // حالات لوحة المفاتيح المدمجة التفاعلية (Keyboard Strip + 4 Layers)
  const [showBottomShapesMenu, setShowBottomShapesMenu] = useState(false);
  const [bottomShapesCoords, setBottomShapesCoords] = useState<{ bottom: number; right: number }>({ bottom: 48, right: 16 });
  const [internalShowKeyboardTab, setInternalShowKeyboardTab] = useState(false);
  const showKeyboardTab =
    isCustomKeyboardOpen !== undefined ? isCustomKeyboardOpen : internalShowKeyboardTab;

  const handleToggleCustomKeyboard = () => {
    if (onToggleCustomKeyboard) {
      onToggleCustomKeyboard();
    } else {
      setInternalShowKeyboardTab((prev) => !prev);
    }
  };

  const [isCapsLock, setIsCapsLock] = useState(false);
  const [keyboardLayer, setKeyboardLayer] = useState<KeyboardLayerId>('letters');

  interface LongPressDiacriticPopupState {
    baseChar: string;
    variants: string[];
    anchorRect: { left: number; top: number; width: number; height: number };
    activeIndex: number | null;
  }
  const [longPressPopup, setLongPressPopup] = useState<LongPressDiacriticPopupState | null>(null);
  const longPressTimerRef = useRef<number | null>(null);
  const longPressTriggeredRef = useRef(false);
  const longPressPointerStartRef = useRef<{ x: number; y: number; pointerId: number; char?: string } | null>(null);
  const arabicPointerHandledRef = useRef<{ pointerId: number; at: number } | null>(null);
  const directPointerHandledRef = useRef<{ pointerId: number; at: number } | null>(null);
  const longPressPopupRef = useRef<LongPressDiacriticPopupState | null>(null);
  longPressPopupRef.current = longPressPopup;
  const handleVirtualKeyClickRef = useRef<(char: string) => void>(() => {});
  const stopDeleteHoldRef = useRef<() => void>(() => {});

  const clearLongPressTimer = () => {
    if (longPressTimerRef.current !== null) {
      window.clearTimeout(longPressTimerRef.current);
      longPressTimerRef.current = null;
    }
  };

  useEffect(() => {
    setLongPressPopup(null);
    clearLongPressTimer();
    stopDeleteHoldRef.current();
    longPressPointerStartRef.current = null;
    longPressTriggeredRef.current = false;
  }, [keyboardLayer, showKeyboardTab]);

  useEffect(() => {
    const findVariantIdxAtPoint = (clientX: number, clientY: number): number | null => {
      if (typeof document === 'undefined' || !document.elementsFromPoint) return null;
      const els = document.elementsFromPoint(clientX, clientY);
      for (const el of els) {
        const attr = (el as HTMLElement).getAttribute?.('data-diacritic-idx');
        if (attr !== null && attr !== undefined) {
          const parsed = Number(attr);
          if (!Number.isNaN(parsed)) return parsed;
        }
      }
      return null;
    };

    const handleGlobalPointerMove = (e: PointerEvent) => {
      const start = longPressPointerStartRef.current;
      if (!start || e.pointerId !== start.pointerId) return;

      if (longPressTimerRef.current !== null) {
        if (Math.hypot(e.clientX - start.x, e.clientY - start.y) > 18) {
          clearLongPressTimer();
          longPressPointerStartRef.current = null;
        }
        return;
      }

      const popup = longPressPopupRef.current;
      if (popup) {
        const idx = findVariantIdxAtPoint(e.clientX, e.clientY);
        if (popup.activeIndex !== idx) {
          setLongPressPopup((prev) => (prev ? { ...prev, activeIndex: idx } : null));
        }
      }
    };

    const handleGlobalPointerUpOrCancel = (e: PointerEvent) => {
      stopDeleteHoldRef.current();
      clearLongPressTimer();
      const start = longPressPointerStartRef.current;
      if (start && e.pointerId === start.pointerId) {
        longPressPointerStartRef.current = null;
        const popup = longPressPopupRef.current;
        if (popup && longPressTriggeredRef.current) {
          const hoveredIdx = findVariantIdxAtPoint(e.clientX, e.clientY);
          const chosenIdx = hoveredIdx !== null ? hoveredIdx : popup.activeIndex;
          if (chosenIdx !== null && popup.variants[chosenIdx] !== undefined) {
            const chosenChar = popup.variants[chosenIdx];
            setLongPressPopup(null);
            arabicPointerHandledRef.current = { pointerId: e.pointerId, at: performance.now() };
            handleVirtualKeyClickRef.current(chosenChar);
          }
          window.setTimeout(() => {
            longPressTriggeredRef.current = false;
          }, 80);
        } else if (
          e.type === 'pointerup' &&
          !longPressTriggeredRef.current &&
          !popup &&
          start.char &&
          Math.hypot(e.clientX - start.x, e.clientY - start.y) <= 18
        ) {
          arabicPointerHandledRef.current = { pointerId: e.pointerId, at: performance.now() };
          handleVirtualKeyClickRef.current(start.char);
        }
      }
    };

    const handleGlobalBlur = () => {
      stopDeleteHoldRef.current();
      clearLongPressTimer();
    };

    const handleOutsidePointerDown = (e: PointerEvent) => {
      if (!longPressPopupRef.current) return;
      const target = e.target as HTMLElement | null;
      if (target?.closest?.('[data-diacritic-popup="true"]')) return;
      if (target?.closest?.('[data-arabic-longpress-key="true"]')) return;
      setLongPressPopup(null);
    };

    window.addEventListener('pointermove', handleGlobalPointerMove, true);
    window.addEventListener('pointerup', handleGlobalPointerUpOrCancel, true);
    window.addEventListener('pointercancel', handleGlobalPointerUpOrCancel, true);
    window.addEventListener('blur', handleGlobalBlur);
    window.addEventListener('pointerdown', handleOutsidePointerDown, true);
    return () => {
      stopDeleteHoldRef.current();
      clearLongPressTimer();
      window.removeEventListener('pointermove', handleGlobalPointerMove, true);
      window.removeEventListener('pointerup', handleGlobalPointerUpOrCancel, true);
      window.removeEventListener('pointercancel', handleGlobalPointerUpOrCancel, true);
      window.removeEventListener('blur', handleGlobalBlur);
      window.removeEventListener('pointerdown', handleOutsidePointerDown, true);
    };
  }, []);

  const [hasActiveSelection, setHasActiveSelection] = useState(false);

  // تتبع آخر موضع مؤشر صالح داخل المحرر أو خلايا إكسل لضمان الإدراج الدقيق دون فقدان المؤشر
  interface LogicalCaretBookmark {
    pageIndex: string | null;
    targetId: string | null;
    blockIdx: number;
    nestedBlockIdx?: number;
    offsetInBlock: number;
    totalCharOffset: number;
  }
  const lastEditorRangeRef = useRef<Range | null>(null);
  const lastEditableElRef = useRef<HTMLElement | null>(null);
  const lastLogicalCaretRef = useRef<LogicalCaretBookmark | null>(null);

  const unwrapBodyFlowRoot = (el: HTMLElement): HTMLElement => {
    const direct = Array.from(el.children).find(
      (c): c is HTMLElement =>
        c instanceof HTMLElement &&
        (c.classList.contains('word-page-flow') || c.getAttribute('data-flow-container') === 'true')
    );
    return direct || el;
  };

  const measureLogicalLenBefore = (root: Node, endNode: Node, endOffset?: number): number => {
    try {
      const r = document.createRange();
      r.selectNodeContents(root);
      if (typeof endOffset === 'number') {
        r.setEnd(endNode, endOffset);
      } else {
        r.setEndBefore(endNode);
      }
      const frag = r.cloneContents();
      let len = 0;
      const walker = document.createTreeWalker(frag, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, null);
      let node: Node | null;
      while ((node = walker.nextNode())) {
        if (node.nodeType === Node.TEXT_NODE) {
          len += (node.nodeValue || '').length;
        } else if (node.nodeType === Node.ELEMENT_NODE && (node as HTMLElement).tagName === 'BR') {
          len += 1;
        }
      }
      return len;
    } catch {
      return 0;
    }
  };

  const placeCaretAtLogicalPos = (
    container: HTMLElement,
    logicalOffset: number,
    sel: Selection
  ): HTMLElement | null => {
    try {
      if (logicalOffset <= 0) {
        const firstWalker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, null);
        let node: Node | null;
        while ((node = firstWalker.nextNode())) {
          if (node.nodeType === Node.TEXT_NODE && (node.nodeValue || '').length > 0) {
            const r = document.createRange();
            r.setStart(node, 0);
            r.collapse(true);
            sel.removeAllRanges();
            sel.addRange(r);
            return node.parentElement || container;
          }
          if (node.nodeType === Node.ELEMENT_NODE && (node as HTMLElement).tagName === 'BR') {
            const r = document.createRange();
            r.setStartBefore(node);
            r.collapse(true);
            sel.removeAllRanges();
            sel.addRange(r);
            return node.parentElement || container;
          }
        }
        const r = document.createRange();
        r.setStart(container, 0);
        r.collapse(true);
        sel.removeAllRanges();
        sel.addRange(r);
        return container;
      }

      let cur = 0;
      const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, null);
      let node: Node | null;
      let lastAfterBr: HTMLElement | null = null;

      while ((node = walker.nextNode())) {
        if (node.nodeType === Node.TEXT_NODE) {
          const len = node.nodeValue?.length || 0;
          if (cur + len >= logicalOffset) {
            const r = document.createRange();
            r.setStart(node, Math.max(0, Math.min(logicalOffset - cur, len)));
            r.collapse(true);
            sel.removeAllRanges();
            sel.addRange(r);
            return node.parentElement || container;
          }
          cur += len;
          lastAfterBr = null;
        } else if (node.nodeType === Node.ELEMENT_NODE && (node as HTMLElement).tagName === 'BR') {
          if (cur === logicalOffset) {
            const r = document.createRange();
            r.setStartBefore(node);
            r.collapse(true);
            sel.removeAllRanges();
            sel.addRange(r);
            return node.parentElement || container;
          }
          cur += 1;
          lastAfterBr = cur === logicalOffset ? (node as HTMLElement) : null;
        }
      }

      const r = document.createRange();
      if (lastAfterBr && lastAfterBr.parentNode) {
        r.setStartAfter(lastAfterBr);
        r.collapse(true);
        sel.removeAllRanges();
        sel.addRange(r);
        return lastAfterBr.parentElement || container;
      }
      r.selectNodeContents(container);
      r.collapse(false);
      sel.removeAllRanges();
      sel.addRange(r);
      return container;
    } catch {
      return null;
    }
  };

  const captureLogicalBookmark = (editableHost: HTMLElement, range: Range): LogicalCaretBookmark | null => {
    try {
      if (!editableHost.contains(range.startContainer)) return null;
      const root = unwrapBodyFlowRoot(editableHost);
      const children = Array.from(root.children) as HTMLElement[];
      const blockIdx = children.findIndex((c) => c === range.startContainer || c.contains(range.startContainer));
      let nestedBlockIdx: number | undefined;
      let offsetInBlock = 0;

      if (blockIdx >= 0) {
        let leaf: HTMLElement = children[blockIdx];
        if (leaf.tagName === 'UL' || leaf.tagName === 'OL') {
          const liChildren = Array.from(leaf.children) as HTMLElement[];
          const liIdx = liChildren.findIndex((li) => li === range.startContainer || li.contains(range.startContainer));
          if (liIdx >= 0) {
            nestedBlockIdx = liIdx;
            leaf = liChildren[liIdx];
          }
        }
        offsetInBlock = measureLogicalLenBefore(leaf, range.startContainer, range.startOffset);
      }

      return {
        pageIndex: editableHost.getAttribute('data-page-index'),
        targetId: editableHost.id || null,
        blockIdx,
        nestedBlockIdx,
        offsetInBlock,
        totalCharOffset: measureLogicalLenBefore(editableHost, range.endContainer, range.endOffset),
      };
    } catch {
      return null;
    }
  };

  const restoreCaretFromBookmark = (editableHost: HTMLElement, bookmark: LogicalCaretBookmark | null): boolean => {
    if (!bookmark) return false;
    const sel = window.getSelection();
    if (!sel) return false;
    try {
      const root = unwrapBodyFlowRoot(editableHost);
      if (bookmark.blockIdx >= 0) {
        const blk = (root.children[bookmark.blockIdx] || root.lastElementChild) as HTMLElement | undefined;
        if (blk) {
          let leaf: HTMLElement = blk;
          if (blk.tagName === 'UL' || blk.tagName === 'OL') {
            if (typeof bookmark.nestedBlockIdx === 'number' && blk.children[bookmark.nestedBlockIdx]) {
              leaf = blk.children[bookmark.nestedBlockIdx] as HTMLElement;
            } else if (blk.firstElementChild) {
              leaf = blk.firstElementChild as HTMLElement;
            }
          }
          if (placeCaretAtLogicalPos(leaf, bookmark.offsetInBlock, sel)) {
            if (sel.rangeCount > 0) {
              lastEditorRangeRef.current = sel.getRangeAt(0).cloneRange();
            }
            return true;
          }
        }
      }
      if (placeCaretAtLogicalPos(editableHost, bookmark.totalCharOffset, sel)) {
        if (sel.rangeCount > 0) {
          lastEditorRangeRef.current = sel.getRangeAt(0).cloneRange();
        }
        return true;
      }
    } catch {}
    return false;
  };

  const syncRangeAndBookmark = (fallbackHost?: HTMLElement | null, deferBookmark = false) => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    try {
      const range = sel.getRangeAt(0);
      const anchorEl =
        range.commonAncestorContainer.nodeType === Node.ELEMENT_NODE
          ? (range.commonAncestorContainer as HTMLElement)
          : range.commonAncestorContainer.parentElement;
      const host =
        (anchorEl?.closest('[contenteditable="true"]') as HTMLElement | null) ||
        (fallbackHost && fallbackHost.isContentEditable && fallbackHost.contains(range.startContainer)
          ? fallbackHost
          : null);
      if (
        host &&
        !host.closest('#unified-status-bar') &&
        !host.closest('[data-virtual-keyboard-strip="true"]') &&
        !host.closest('[role="dialog"], .modal-overlay, [data-modal="true"]')
      ) {
        const isDegenerateHostCaret =
          range.collapsed && range.startOffset === 0 && range.startContainer === host;
        const hasValidInnerSavedRange = Boolean(
          lastEditorRangeRef.current &&
            lastEditorRangeRef.current.startContainer !== host &&
            host.contains(lastEditorRangeRef.current.startContainer)
        );
        if (isDegenerateHostCaret && hasValidInnerSavedRange) {
          return;
        }
        lastEditableElRef.current = host;
        lastEditorRangeRef.current = range.cloneRange();
        if (deferBookmark) {
          scheduleBookmarkSync(host);
        } else {
          const bm = captureLogicalBookmark(host, range);
          if (bm) lastLogicalCaretRef.current = bm;
        }
      }
    } catch {}
  };

  // حالة شريط التنبؤ بالكلمات أثناء الكتابة (يظهر أثناء الكتابة ويختفي تلقائياً عند الانتهاء أو التجاهل)
  const [isPredictionBarEnabled, setIsPredictionBarEnabled] = useState(true);
  const [isActivelyTyping, setIsActivelyTyping] = useState(false);
  const typingIdleTimerRef = useRef<number | null>(null);
  const bookmarkSyncTimerRef = useRef<number | null>(null);
  const predictionRefreshRafRef = useRef<number | null>(null);
  const lastPredictionRefreshAtRef = useRef<number>(0);
  const [activeTypingPrefix, setActiveTypingPrefix] = useState('');
  const [typingSuggestions, setTypingSuggestions] = useState<TextSuggestion[]>([]);
  const [predictionDir, setPredictionDir] = useState<'rtl' | 'ltr'>('rtl');
  const dismissedPredictionSigRef = useRef<string | null>(null);
  const lastPredictionSigRef = useRef<string>('');
  const docContextCacheRef = useRef<{ textLen: number; updatedAt: number; cache: DocumentContextCache }>({
    textLen: -1,
    updatedAt: 0,
    cache: { words: [], bigrams: new Map() },
  });

  // حالة حافظة النصوص المنسوخة داخل لوحة المفاتيح
  const [isClipboardPanelOpen, setIsClipboardPanelOpen] = useState(false);
  const [clipboardItems, setClipboardItems] = useState<ClipboardHistoryItem[]>(() => getClipboardHistory());

  // مراجع قفل المنع الزمني والحذف المستمر بالضغط المطوّل لزر الحذف وزر الإدخال
  const deleteLockUntilRef = useRef<number>(0);
  const isDeletingRef = useRef<boolean>(false);
  const deleteHoldDelayTimerRef = useRef<number | null>(null);
  const deleteRepeatIntervalRef = useRef<number | null>(null);
  const deleteHoldActiveRef = useRef<boolean>(false);
  const deleteRepeatCountRef = useRef<number>(0);
  const deleteLastTargetElRef = useRef<HTMLElement | null>(null);
  const enterLockUntilRef = useRef<number>(0);
  const isEnteringRef = useRef<boolean>(false);
  const isRestoringFocusRef = useRef<boolean>(false);

  const dispatchWordVirtualSync = (
    targetEl: HTMLElement | null,
    opts?: { isDelete?: boolean; forceRepaginate?: boolean }
  ) => {
    if (!targetEl || !targetEl.isConnected || !targetEl.isContentEditable) return;
    try {
      targetEl.dispatchEvent(
        new CustomEvent('word-editor-virtual-action', {
          bubbles: false,
          cancelable: true,
          detail: {
            action: 'sync',
            isDelete: Boolean(opts?.isDelete),
            forceRepaginate: Boolean(opts?.forceRepaginate),
          },
        })
      );
    } catch {}
  };

  const clearDeleteHoldTimers = () => {
    if (deleteHoldDelayTimerRef.current !== null) {
      window.clearTimeout(deleteHoldDelayTimerRef.current);
      deleteHoldDelayTimerRef.current = null;
    }
    if (deleteRepeatIntervalRef.current !== null) {
      window.clearInterval(deleteRepeatIntervalRef.current);
      deleteRepeatIntervalRef.current = null;
    }
  };

  const scheduleBookmarkSync = (host?: HTMLElement | null) => {
    if (bookmarkSyncTimerRef.current !== null) {
      window.clearTimeout(bookmarkSyncTimerRef.current);
    }
    bookmarkSyncTimerRef.current = window.setTimeout(() => {
      bookmarkSyncTimerRef.current = null;
      const targetHost = host && host.isConnected ? host : lastEditableElRef.current;
      const savedRange = lastEditorRangeRef.current;
      if (!targetHost || !targetHost.isConnected || !savedRange) return;
      try {
        if (targetHost.contains(savedRange.startContainer)) {
          const bm = captureLogicalBookmark(targetHost, savedRange);
          if (bm) lastLogicalCaretRef.current = bm;
        }
      } catch {}
    }, 85);
  };

  const hidePredictionBarNow = (dismissCurrentContext = false) => {
    if (typingIdleTimerRef.current !== null) {
      window.clearTimeout(typingIdleTimerRef.current);
      typingIdleTimerRef.current = null;
    }
    if (dismissCurrentContext && lastPredictionSigRef.current) {
      dismissedPredictionSigRef.current = lastPredictionSigRef.current;
      setTypingSuggestions([]);
    }
    setIsActivelyTyping((prev) => (prev ? false : prev));
  };

  const markUserTypingActivity = (hideAfterMs = 2600) => {
    if (!isPredictionBarEnabled) return;
    dismissedPredictionSigRef.current = null;
    setIsActivelyTyping((prev) => (prev ? prev : true));
    if (typingIdleTimerRef.current !== null) {
      window.clearTimeout(typingIdleTimerRef.current);
    }
    typingIdleTimerRef.current = window.setTimeout(() => {
      setIsActivelyTyping(false);
      typingIdleTimerRef.current = null;
    }, hideAfterMs);
  };

  useEffect(() => {
    return () => {
      clearDeleteHoldTimers();
      if (typingIdleTimerRef.current !== null) {
        window.clearTimeout(typingIdleTimerRef.current);
      }
      if (bookmarkSyncTimerRef.current !== null) {
        window.clearTimeout(bookmarkSyncTimerRef.current);
      }
      if (predictionRefreshRafRef.current !== null) {
        cancelAnimationFrame(predictionRefreshRafRef.current);
      }
    };
  }, []);

  // الاستماع لأحداث النسخ والقص وتحديثات الحافظة لضمان تسجيل كل نص منسوخ تلقائياً
  useEffect(() => {
    const syncClipboardList = () => {
      setClipboardItems(getClipboardHistory());
    };

    const handleNativeCopyOrCut = (e: ClipboardEvent) => {
      let copiedText = '';
      const activeEl = document.activeElement as HTMLElement | null;
      if (activeEl && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA')) {
        const inputEl = activeEl as HTMLInputElement | HTMLTextAreaElement;
        const start = inputEl.selectionStart ?? 0;
        const end = inputEl.selectionEnd ?? 0;
        if (end > start) {
          copiedText = inputEl.value.slice(start, end);
        }
      }
      if (!copiedText) {
        copiedText = window.getSelection()?.toString() || '';
      }
      if (!copiedText && e.clipboardData) {
        try {
          copiedText = e.clipboardData.getData('text/plain') || '';
        } catch {}
      }
      if (copiedText && copiedText.trim()) {
        const next = addClipboardHistoryItem(copiedText, mode === 'excel' ? 'excel' : 'word');
        setClipboardItems(next);
      }
    };

    window.addEventListener(CLIPBOARD_HISTORY_EVENT, syncClipboardList);
    document.addEventListener('copy', handleNativeCopyOrCut, true);
    document.addEventListener('cut', handleNativeCopyOrCut, true);
    return () => {
      window.removeEventListener(CLIPBOARD_HISTORY_EVENT, syncClipboardList);
      document.removeEventListener('copy', handleNativeCopyOrCut, true);
      document.removeEventListener('cut', handleNativeCopyOrCut, true);
    };
  }, [mode]);

  const syncFromSystemClipboard = async () => {
    setClipboardItems(getClipboardHistory());
    try {
      if (typeof navigator !== 'undefined' && navigator.clipboard?.readText) {
        const clipText = await navigator.clipboard.readText();
        if (clipText && clipText.trim()) {
          const next = addClipboardHistoryItem(clipText, 'system');
          setClipboardItems(next);
        }
      }
    } catch {
      // ignore browser permission denials silently
    }
  };

  useEffect(() => {
    if (showKeyboardTab && isClipboardPanelOpen) {
      void syncFromSystemClipboard();
    }
  }, [showKeyboardTab, isClipboardPanelOpen]);

  useEffect(() => {
    if (!showKeyboardTab) {
      hidePredictionBarNow();
      setIsClipboardPanelOpen(false);
    }
  }, [showKeyboardTab]);

  const isDark =
    propIsDarkMode !== undefined
      ? propIsDarkMode
      : typeof document !== 'undefined' && document.documentElement.classList.contains('dark');

  const cycleKeyboardLayer = () => {
    playKeyClickSound('modifier', isSoundEnabled);
    setKeyboardLayer((prev) => {
      const idx = KEYBOARD_LAYER_ORDER.indexOf(prev);
      return KEYBOARD_LAYER_ORDER[(idx + 1) % KEYBOARD_LAYER_ORDER.length];
    });
  };

  const toggleSoundEnabled = () => {
    setIsSoundEnabled((prev) => {
      const next = !prev;
      setKeyboardSoundEnabled(next);
      if (next) {
        playKeyClickSound('modifier', true);
      }
      return next;
    });
  };

  const isTopBarHiddenRef = useRef(isTopBarHidden);
  isTopBarHiddenRef.current = isTopBarHidden;

  const toggleTopBarHidden = () => {
    playKeyClickSound('modifier', isSoundEnabled);
    setIsTopBarHidden((prev) => {
      const next = !prev;
      try {
        localStorage.setItem(KEYBOARD_TOPBAR_HIDDEN_KEY, next ? '1' : '0');
      } catch {}
      if (keyboardLayoutMode === 'floating') {
        const hasPred = !isClipboardPanelOpen && isPredictionBarEnabled && isActivelyTyping;
        const { width, height } = getEstimatedFloatingDims(hasPred, next);
        setFloatingPos((cur) => clampFloatingPos(cur.x, cur.y, width, height, next ? 28 : 8));
      }
      return next;
    });
  };

  const toggleTransparentGapsMode = () => {
    playKeyClickSound('modifier', isSoundEnabled);
    setIsTransparentGapsMode((prev) => {
      const next = !prev;
      try {
        localStorage.setItem(KEYBOARD_TRANSPARENT_GAPS_KEY, next ? '1' : '0');
      } catch {}
      return next;
    });
  };

  const toggleKeyboardLayoutMode = () => {
    playKeyClickSound('modifier', isSoundEnabled);
    setKeyboardLayoutMode((prev) => {
      const next: 'docked' | 'floating' = prev === 'docked' ? 'floating' : 'docked';
      try {
        localStorage.setItem(KEYBOARD_LAYOUT_MODE_KEY, next);
      } catch {}
      if (next === 'floating') {
        const { width, height } = getEstimatedFloatingDims(
          !isClipboardPanelOpen && isPredictionBarEnabled && isActivelyTyping,
          isTopBarHidden
        );
        setFloatingPos((cur) => clampFloatingPos(cur.x, cur.y, width, height, isTopBarHidden ? 28 : 8));
      }
      return next;
    });
  };

  const resetFloatingPosition = () => {
    playKeyClickSound('modifier', isSoundEnabled);
    const hasPred = !isClipboardPanelOpen && isPredictionBarEnabled && isActivelyTyping;
    const centered = getDefaultFloatingPos(hasPred, isTopBarHidden);
    setFloatingPos(centered);
    try {
      localStorage.setItem(KEYBOARD_FLOATING_POS_KEY, JSON.stringify(centered));
    } catch {}
  };

  useEffect(() => {
    onKeyboardLayoutModeChange?.(keyboardLayoutMode);
  }, [keyboardLayoutMode, onKeyboardLayoutModeChange]);

  useEffect(() => {
    const handleViewportClamp = () => {
      if (keyboardLayoutMode !== 'floating') return;
      const { width, height } = getEstimatedFloatingDims(
        !isClipboardPanelOpen && isPredictionBarEnabled && isActivelyTyping,
        isTopBarHidden
      );
      setFloatingPos((cur) => clampFloatingPos(cur.x, cur.y, width, height, isTopBarHidden ? 28 : 8));
    };
    window.addEventListener('resize', handleViewportClamp);
    return () => window.removeEventListener('resize', handleViewportClamp);
  }, [keyboardLayoutMode, isClipboardPanelOpen, isPredictionBarEnabled, isActivelyTyping, isTopBarHidden]);

  useEffect(() => {
    const handleFloatingMove = (e: PointerEvent) => {
      const drag = floatingDragRef.current;
      if (!drag || !drag.active || e.pointerId !== drag.pointerId) return;
      const dx = e.clientX - drag.startX;
      const dy = e.clientY - drag.startY;
      const next = clampFloatingPos(
        drag.originX + dx,
        drag.originY + dy,
        drag.width,
        drag.height,
        isTopBarHiddenRef.current ? 28 : 8
      );
      setFloatingPos(next);
    };

    const handleFloatingEnd = (e: PointerEvent) => {
      const drag = floatingDragRef.current;
      if (!drag || !drag.active || e.pointerId !== drag.pointerId) return;
      floatingDragRef.current = null;
      setIsDraggingFloatingKeyboard(false);
      try {
        localStorage.setItem(KEYBOARD_FLOATING_POS_KEY, JSON.stringify(floatingPosRef.current));
      } catch {}
    };

    window.addEventListener('pointermove', handleFloatingMove, true);
    window.addEventListener('pointerup', handleFloatingEnd, true);
    window.addEventListener('pointercancel', handleFloatingEnd, true);
    return () => {
      window.removeEventListener('pointermove', handleFloatingMove, true);
      window.removeEventListener('pointerup', handleFloatingEnd, true);
      window.removeEventListener('pointercancel', handleFloatingEnd, true);
    };
  }, []);

  useEffect(() => {
    const captureActiveSelection = (ev?: Event) => {
      if (isRestoringFocusRef.current) return;
      const isHighFreqTypingEvent = ev?.type === 'input' || ev?.type === 'selectionchange';
      const allSelected = Boolean(
        lastEditableElRef.current?.getAttribute?.('data-all-selected') === 'true' ||
        (!isHighFreqTypingEvent && document.querySelector('[data-word-target="body"][data-all-selected="true"]'))
      );
      if (allSelected) {
        setHasActiveSelection((prev) => (prev ? prev : true));
      }

      const activeEl = document.activeElement as HTMLElement | null;
      if (
        activeEl &&
        (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA') &&
        !activeEl.closest('#unified-status-bar') &&
        !activeEl.closest('[data-virtual-keyboard-strip="true"]') &&
        !activeEl.closest('[role="dialog"], .modal-overlay, [data-modal="true"]')
      ) {
        lastEditableElRef.current = activeEl;
        const inputEl = activeEl as HTMLInputElement | HTMLTextAreaElement;
        const start = inputEl.selectionStart ?? 0;
        const end = inputEl.selectionEnd ?? 0;
        if (!allSelected) {
          const nextSelected = start !== end;
          setHasActiveSelection((prev) => (prev === nextSelected ? prev : nextSelected));
        }
      } else {
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0) {
          const range = sel.getRangeAt(0);
          const anchorNode = range.commonAncestorContainer;
          const anchorEl =
            anchorNode.nodeType === Node.ELEMENT_NODE
              ? (anchorNode as HTMLElement)
              : anchorNode.parentElement;
          const editableHost = anchorEl?.closest('[contenteditable="true"]') as HTMLElement | null;
          if (
            editableHost &&
            !editableHost.closest('#unified-status-bar') &&
            !editableHost.closest('[data-virtual-keyboard-strip="true"]') &&
            !editableHost.closest('[role="dialog"], .modal-overlay, [data-modal="true"]')
          ) {
            const isDegenerateHostCaret =
              range.collapsed && range.startOffset === 0 && range.startContainer === editableHost;
            const hasValidInnerSavedRange = Boolean(
              lastEditorRangeRef.current &&
                lastEditorRangeRef.current.startContainer !== editableHost &&
                editableHost.contains(lastEditorRangeRef.current.startContainer)
            );
            lastEditableElRef.current = editableHost;
            if (!isDegenerateHostCaret || !hasValidInnerSavedRange) {
              try {
                lastEditorRangeRef.current = range.cloneRange();
                if (isHighFreqTypingEvent) {
                  scheduleBookmarkSync(editableHost);
                } else {
                  const bm = captureLogicalBookmark(editableHost, range);
                  if (bm) lastLogicalCaretRef.current = bm;
                }
              } catch {
                // ignore clone errors
              }
            }
            if (!allSelected) {
              const nextHasSelection = !sel.isCollapsed && sel.toString().length > 0;
              setHasActiveSelection((prev) => (prev === nextHasSelection ? prev : nextHasSelection));
            }
          } else if (!allSelected) {
            setHasActiveSelection((prev) => (prev ? false : prev));
          }
        } else if (!allSelected) {
          setHasActiveSelection((prev) => (prev ? false : prev));
        }
      }
    };

    const handleDomSynced = () => {
      syncRangeAndBookmark(lastEditableElRef.current, true);
    };

    document.addEventListener('selectionchange', captureActiveSelection);
    document.addEventListener('focusin', captureActiveSelection, true);
    document.addEventListener('keyup', captureActiveSelection);
    document.addEventListener('input', captureActiveSelection, true);
    document.addEventListener('pointerup', captureActiveSelection);
    document.addEventListener('touchend', captureActiveSelection, true);
    window.addEventListener('word-editor-dom-synced', handleDomSynced);
    return () => {
      document.removeEventListener('selectionchange', captureActiveSelection);
      document.removeEventListener('focusin', captureActiveSelection, true);
      document.removeEventListener('keyup', captureActiveSelection);
      document.removeEventListener('input', captureActiveSelection, true);
      document.removeEventListener('pointerup', captureActiveSelection);
      document.removeEventListener('touchend', captureActiveSelection, true);
      window.removeEventListener('word-editor-dom-synced', handleDomSynced);
    };
  }, []);

  const BLOCK_TAG_SET = new Set(['P', 'DIV', 'LI', 'TD', 'TH', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE', 'PRE']);

  const extractFragmentTextWithLineBreaks = (node: Node): string => {
    if (node.nodeType === Node.TEXT_NODE) {
      return node.textContent || '';
    }
    if (node.nodeType !== Node.ELEMENT_NODE && node.nodeType !== Node.DOCUMENT_FRAGMENT_NODE) {
      return '';
    }
    if (node.nodeType === Node.ELEMENT_NODE) {
      const tag = (node as HTMLElement).tagName;
      if (tag === 'BR') return '\n';
    }
    let out = '';
    const children = node.childNodes;
    for (let i = 0; i < children.length; i++) {
      const child = children[i];
      if (child.nodeType === Node.ELEMENT_NODE) {
        const tag = (child as HTMLElement).tagName;
        if (tag === 'BR') {
          out += '\n';
          continue;
        }
        const childText = extractFragmentTextWithLineBreaks(child);
        if (BLOCK_TAG_SET.has(tag)) {
          if (out.length > 0 && !out.endsWith('\n')) {
            out += '\n';
          }
          out += childText;
          if (!out.endsWith('\n')) {
            out += '\n';
          }
        } else {
          out += childText;
        }
      } else {
        out += extractFragmentTextWithLineBreaks(child);
      }
    }
    return out;
  };

  const getNearestEditableBlock = (startNode: Node, hostEl: HTMLElement): HTMLElement => {
    let curr: Node | null = startNode.nodeType === Node.ELEMENT_NODE ? startNode : startNode.parentElement;
    while (curr && curr !== hostEl) {
      if (curr.nodeType === Node.ELEMENT_NODE && BLOCK_TAG_SET.has((curr as HTMLElement).tagName)) {
        return curr as HTMLElement;
      }
      curr = curr.parentElement;
    }
    return hostEl;
  };

  const resolveActiveEditableAndRange = (): {
    targetEl: HTMLElement | null;
    range: Range | null;
  } => {
    const activeEl = document.activeElement as HTMLElement | null;
    if (
      activeEl &&
      (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA') &&
      !activeEl.closest('#unified-status-bar') &&
      !activeEl.closest('[data-virtual-keyboard-strip="true"]') &&
      !activeEl.closest('[role="dialog"], .modal-overlay, [data-modal="true"]')
    ) {
      return { targetEl: activeEl, range: null };
    }

    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const r = sel.getRangeAt(0);
      const anchorEl =
        r.startContainer.nodeType === Node.ELEMENT_NODE
          ? (r.startContainer as HTMLElement)
          : r.startContainer.parentElement;
      const host = anchorEl?.closest('[contenteditable="true"]') as HTMLElement | null;
      if (
        host &&
        !host.closest('#unified-status-bar') &&
        !host.closest('[data-virtual-keyboard-strip="true"]') &&
        !host.closest('[role="dialog"], .modal-overlay, [data-modal="true"]')
      ) {
        return { targetEl: host, range: r };
      }
    }

    const savedEl = lastEditableElRef.current;
    if (savedEl && savedEl.isConnected) {
      if (savedEl.tagName === 'INPUT' || savedEl.tagName === 'TEXTAREA') {
        return { targetEl: savedEl, range: null };
      }
      const savedRange = lastEditorRangeRef.current;
      if (savedRange && savedEl.contains(savedRange.startContainer)) {
        return { targetEl: savedEl, range: savedRange };
      }
      return { targetEl: savedEl, range: null };
    }

    const bodyEl = (document.getElementById('word-body-editable') ||
      document.querySelector('[data-word-target="body"]')) as HTMLElement | null;
    return { targetEl: bodyEl, range: null };
  };

  const getCaretTextSnapshot = (includeFullText = false): {
    targetEl: HTMLElement | null;
    range: Range | null;
    textBeforeCaret: string;
    activeParagraphText: string;
    charAfterCaret: string;
    fullText: string;
  } => {
    const { targetEl, range } = resolveActiveEditableAndRange();
    if (!targetEl) {
      return {
        targetEl: null,
        range: null,
        textBeforeCaret: '',
        activeParagraphText: '',
        charAfterCaret: '',
        fullText: '',
      };
    }

    if (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') {
      const inputEl = targetEl as HTMLInputElement | HTMLTextAreaElement;
      const pos = inputEl.selectionStart ?? inputEl.value.length;
      const end = inputEl.selectionEnd ?? pos;
      return {
        targetEl,
        range: null,
        textBeforeCaret: inputEl.value.slice(0, pos),
        activeParagraphText: inputEl.value,
        charAfterCaret: inputEl.value.slice(end, end + 1),
        fullText: inputEl.value,
      };
    }

    const fullText = includeFullText ? (targetEl.textContent || '') : '';
    if (!range || !targetEl.contains(range.startContainer)) {
      return {
        targetEl,
        range: null,
        textBeforeCaret: '',
        activeParagraphText: '',
        charAfterCaret: '',
        fullText,
      };
    }

    let textBeforeCaret = '';
    let activeParagraphText = '';
    try {
      const blockEl = getNearestEditableBlock(range.startContainer, targetEl);
      activeParagraphText = blockEl.textContent || '';
      if (
        range.startContainer.nodeType === Node.TEXT_NODE &&
        blockEl.childNodes.length === 1 &&
        blockEl.firstChild === range.startContainer
      ) {
        textBeforeCaret = (range.startContainer.textContent || '').slice(0, range.startOffset);
      } else {
        const preRange = document.createRange();
        preRange.setStart(blockEl, 0);
        preRange.setEnd(range.startContainer, range.startOffset);
        const frag = preRange.cloneContents();
        textBeforeCaret = extractFragmentTextWithLineBreaks(frag);
        const lastNewlineIdx = textBeforeCaret.lastIndexOf('\n');
        if (lastNewlineIdx !== -1 && lastNewlineIdx === textBeforeCaret.length - 1) {
          textBeforeCaret = '';
        } else if (lastNewlineIdx !== -1) {
          textBeforeCaret = textBeforeCaret.slice(lastNewlineIdx + 1);
        }
      }
    } catch {
      if (range.startContainer.nodeType === Node.TEXT_NODE) {
        textBeforeCaret = (range.startContainer.textContent || '').slice(0, range.startOffset);
        activeParagraphText = range.startContainer.parentElement?.textContent || textBeforeCaret;
      }
    }

    let charAfterCaret = '';
    if (range.endContainer.nodeType === Node.TEXT_NODE) {
      charAfterCaret = (range.endContainer.textContent || '').slice(range.endOffset, range.endOffset + 1);
    }

    return {
      targetEl,
      range,
      textBeforeCaret,
      activeParagraphText,
      charAfterCaret,
      fullText,
    };
  };

  const refreshPredictions = (forceDocRefresh = false) => {
    if (!showKeyboardTab || !isPredictionBarEnabled) return;
    const now = Date.now();
    const cacheMeta = docContextCacheRef.current;
    const shouldInspectFullDoc = forceDocRefresh || now - cacheMeta.updatedAt > 1500;
    const { textBeforeCaret, activeParagraphText, fullText } = getCaretTextSnapshot(shouldInspectFullDoc);
    if (shouldInspectFullDoc && (forceDocRefresh || Math.abs(fullText.length - cacheMeta.textLen) > 12 || now - cacheMeta.updatedAt > 1500)) {
      docContextCacheRef.current = {
        textLen: fullText.length,
        updatedAt: now,
        cache: extractDocumentContext(fullText.slice(0, 7000)),
      };
    }

    const preferredLang: 'ar' | 'en' = keyboardLayer === 'letters' ? 'en' : 'ar';
    const ctx = extractTypingContext(textBeforeCaret, preferredLang);
    const sig = `${ctx.detectedLang}:${ctx.prefix}:${ctx.prevWord}:${ctx.isAfterSpace ? '1' : '0'}`;
    if (lastPredictionSigRef.current && lastPredictionSigRef.current !== sig) {
      dismissedPredictionSigRef.current = null;
    }
    lastPredictionSigRef.current = sig;

    setActiveTypingPrefix((prev) => (prev === ctx.prefix ? prev : ctx.prefix));
    const nextDir: 'rtl' | 'ltr' = ctx.detectedLang === 'en' || ctx.prefix.startsWith('=') ? 'ltr' : 'rtl';
    setPredictionDir((prev) => (prev === nextDir ? prev : nextDir));

    if (dismissedPredictionSigRef.current === sig) {
      setTypingSuggestions([]);
      return;
    }

    const nextSuggestions = getContextualKeyboardSuggestions({
      textBeforeCaret,
      activeParagraphText,
      preferredLang,
      mode,
      docContext: docContextCacheRef.current.cache,
      limit: 8,
    });
    setTypingSuggestions(nextSuggestions);
  };

  const refreshPredictionsRef = useRef(refreshPredictions);
  refreshPredictionsRef.current = refreshPredictions;

  const schedulePredictionRefresh = (forceDocRefresh = false) => {
    if (!showKeyboardTab || !isPredictionBarEnabled) return;
    if (predictionRefreshRafRef.current !== null) return;
    predictionRefreshRafRef.current = requestAnimationFrame(() => {
      predictionRefreshRafRef.current = null;
      const now = performance.now();
      if (!forceDocRefresh && now - lastPredictionRefreshAtRef.current < 45) {
        return;
      }
      lastPredictionRefreshAtRef.current = now;
      refreshPredictionsRef.current(forceDocRefresh);
    });
  };

  useEffect(() => {
    if (!showKeyboardTab) return;
    if (isSoundEnabled) {
      warmupKeyboardAudio();
    }
    if (!isPredictionBarEnabled) return;
    refreshPredictionsRef.current(true);

    const syncHandler = () => {
      schedulePredictionRefresh(false);
    };

    const handleEditableInput = (e: Event) => {
      const target = e.target as HTMLElement | null;
      if (
        !target ||
        target.closest('#unified-status-bar') ||
        target.closest('[data-virtual-keyboard-strip="true"]') ||
        target.closest('[role="dialog"], .modal-overlay, [data-modal="true"]')
      ) {
        return;
      }
      if (e.isTrusted) {
        const inputEv = e as InputEvent;
        if (inputEv.inputType === 'insertParagraph' || inputEv.inputType === 'insertLineBreak') {
          hidePredictionBarNow();
        } else {
          markUserTypingActivity(2600);
        }
      }
      schedulePredictionRefresh(false);
    };

    const handleEditableKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (
        !target ||
        target.closest('#unified-status-bar') ||
        target.closest('[data-virtual-keyboard-strip="true"]') ||
        target.closest('[role="dialog"], .modal-overlay, [data-modal="true"]')
      ) {
        return;
      }
      if (e.isTrusted && isSoundEnabled && !e.repeat && !e.ctrlKey && !e.metaKey && !e.altKey) {
        if (e.key === 'Enter') {
          playKeyClickSound('enter', true);
        } else if (e.key === 'Backspace' || e.key === 'Delete') {
          playKeyClickSound('delete', true);
        } else if (e.key === ' ') {
          playKeyClickSound('space', true);
        } else if (e.key === 'Tab') {
          playKeyClickSound('modifier', true);
        } else if (e.key.length === 1) {
          playKeyClickSound('key', true);
        }
      }
      if (e.key === 'Enter' || e.key === 'Escape' || e.key === 'Tab') {
        hidePredictionBarNow();
      } else if (e.key === 'Backspace' || e.key === ' ' || e.key.length === 1) {
        if (!e.ctrlKey && !e.metaKey && !e.altKey) {
          markUserTypingActivity(2600);
        }
      }
    };

    const handlePointerOutsideTyping = (e: PointerEvent) => {
      const target = e.target as HTMLElement | null;
      if (!target) return;
      if (target.closest('[data-virtual-keyboard-strip="true"]')) return;
      if (
        !target.closest('[contenteditable="true"]') &&
        target.tagName !== 'INPUT' &&
        target.tagName !== 'TEXTAREA'
      ) {
        hidePredictionBarNow();
      }
    };

    document.addEventListener('selectionchange', syncHandler);
    document.addEventListener('keyup', syncHandler);
    document.addEventListener('input', handleEditableInput, true);
    document.addEventListener('keydown', handleEditableKeyDown, true);
    document.addEventListener('pointerup', syncHandler);
    document.addEventListener('pointerdown', handlePointerOutsideTyping, true);
    return () => {
      document.removeEventListener('selectionchange', syncHandler);
      document.removeEventListener('keyup', syncHandler);
      document.removeEventListener('input', handleEditableInput, true);
      document.removeEventListener('keydown', handleEditableKeyDown, true);
      document.removeEventListener('pointerup', syncHandler);
      document.removeEventListener('pointerdown', handlePointerOutsideTyping, true);
    };
  }, [showKeyboardTab, isPredictionBarEnabled, keyboardLayer, mode, isSoundEnabled]);

  const applyPredictedSuggestion = (suggestion: TextSuggestion) => {
    playKeyClickSound('key', isSoundEnabled);
    const targetEl = ensureEditableFocus();
    if (!targetEl) return;

    const snapshot = getCaretTextSnapshot();
    const preferredLang: 'ar' | 'en' = keyboardLayer === 'letters' ? 'en' : 'ar';
    const ctx = extractTypingContext(snapshot.textBeforeCaret, preferredLang);
    const prefix = suggestion.actionType === 'insert-next' || ctx.isNumericPrefix ? '' : ctx.prefix;
    const needsLeadingSpace =
      prefix.length === 0 &&
      snapshot.textBeforeCaret.length > 0 &&
      !/[\s\u00A0(\[{«"'ـ]$/.test(snapshot.textBeforeCaret);
    const needsTrailingSpace =
      !suggestion.text.endsWith('(') &&
      !suggestion.text.endsWith('ـ') &&
      !/^[\s\u00A0)\]}»"',،؛.؟!:]/.test(snapshot.charAfterCaret);
    const textToInsert =
      (needsLeadingSpace ? ' ' : '') + suggestion.text + (needsTrailingSpace ? ' ' : '');

    if (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') {
      const inputEl = targetEl as HTMLInputElement | HTMLTextAreaElement;
      const start = inputEl.selectionStart ?? inputEl.value.length;
      const end = inputEl.selectionEnd ?? start;
      let replaceStart = start;
      if (prefix.length > 0 && start >= prefix.length && inputEl.value.slice(start - prefix.length, start) === prefix) {
        replaceStart = start - prefix.length;
      }
      const nextVal = inputEl.value.slice(0, replaceStart) + textToInsert + inputEl.value.slice(end);
      const nativeSetter = Object.getOwnPropertyDescriptor(
        targetEl.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype,
        'value'
      )?.set;
      if (nativeSetter) {
        nativeSetter.call(inputEl, nextVal);
        inputEl.dispatchEvent(new Event('input', { bubbles: true }));
      } else {
        inputEl.value = nextVal;
      }
      const nextPos = replaceStart + textToInsert.length;
      inputEl.selectionStart = inputEl.selectionEnd = nextPos;
      lastEditableElRef.current = inputEl;
    } else {
      const sel = window.getSelection();
      if (!sel) return;
      let activeRange: Range;
      if (sel.rangeCount > 0 && targetEl.contains(sel.getRangeAt(0).startContainer)) {
        activeRange = sel.getRangeAt(0);
      } else if (lastEditorRangeRef.current && targetEl.contains(lastEditorRangeRef.current.startContainer)) {
        activeRange = lastEditorRangeRef.current.cloneRange();
        sel.removeAllRanges();
        sel.addRange(activeRange);
      } else {
        activeRange = document.createRange();
        activeRange.selectNodeContents(targetEl);
        activeRange.collapse(false);
        sel.removeAllRanges();
        sel.addRange(activeRange);
      }

      // Unwrap any partial spellcheck-error span enclosing the caret so Arabic words never split into separate elements
      const startAnchorEl =
        activeRange.startContainer.nodeType === Node.ELEMENT_NODE
          ? (activeRange.startContainer as HTMLElement)
          : activeRange.startContainer.parentElement;
      const spellSpan = startAnchorEl?.closest?.('.spellcheck-error') as HTMLElement | null;
      if (spellSpan && spellSpan.parentNode && targetEl.contains(spellSpan)) {
        const spanText = spellSpan.textContent || '';
        const spanCaretOffset = measureLogicalLenBefore(spellSpan, activeRange.startContainer, activeRange.startOffset);
        const replacementTextNode = document.createTextNode(spanText);
        spellSpan.parentNode.replaceChild(replacementTextNode, spellSpan);
        const fixedR = document.createRange();
        fixedR.setStart(replacementTextNode, Math.min(spanCaretOffset, replacementTextNode.length));
        fixedR.collapse(true);
        sel.removeAllRanges();
        sel.addRange(fixedR);
        activeRange = fixedR;
      }

      if (prefix.length > 0) {
        let rangePositioned = false;
        const sc = activeRange.startContainer;
        const so = activeRange.startOffset;

        if (sc.nodeType === Node.TEXT_NODE && so >= prefix.length) {
          const textSlice = (sc.textContent || '').slice(so - prefix.length, so);
          if (textSlice === prefix) {
            const replaceRange = document.createRange();
            replaceRange.setStart(sc, so - prefix.length);
            replaceRange.setEnd(activeRange.endContainer, activeRange.endOffset);
            sel.removeAllRanges();
            sel.addRange(replaceRange);
            activeRange = replaceRange;
            rangePositioned = true;
          }
        }

        if (!rangePositioned) {
          const blockEl = getNearestEditableBlock(sc, targetEl);
          const walker = document.createTreeWalker(blockEl, NodeFilter.SHOW_TEXT);
          const textNodes: Text[] = [];
          let cur: Node | null = walker.nextNode();
          while (cur) {
            textNodes.push(cur as Text);
            cur = walker.nextNode();
          }

          let caretNodeIdx = -1;
          let caretLocalOffset = 0;
          if (sc.nodeType === Node.TEXT_NODE) {
            caretNodeIdx = textNodes.indexOf(sc as Text);
            caretLocalOffset = so;
          } else {
            for (let i = textNodes.length - 1; i >= 0; i--) {
              const cmpRange = document.createRange();
              cmpRange.setStart(textNodes[i], textNodes[i].length);
              cmpRange.collapse(true);
              if (cmpRange.compareBoundaryPoints(Range.START_TO_START, activeRange) <= 0) {
                caretNodeIdx = i;
                caretLocalOffset = textNodes[i].length;
                break;
              }
            }
          }

          if (caretNodeIdx >= 0) {
            let remaining = prefix.length;
            let collected = '';
            let startNodeFound: Text | null = null;
            let startOffsetFound = 0;

            for (let i = caretNodeIdx; i >= 0 && remaining > 0; i--) {
              const tn = textNodes[i];
              const avail = i === caretNodeIdx ? caretLocalOffset : tn.length;
              if (avail <= 0) continue;
              const take = Math.min(avail, remaining);
              const slice = (tn.textContent || '').slice(avail - take, avail);
              collected = slice + collected;
              remaining -= take;
              startNodeFound = tn;
              startOffsetFound = avail - take;
            }

            if (remaining === 0 && collected === prefix && startNodeFound) {
              const replaceRange = document.createRange();
              replaceRange.setStart(startNodeFound, startOffsetFound);
              replaceRange.setEnd(activeRange.endContainer, activeRange.endOffset);
              sel.removeAllRanges();
              sel.addRange(replaceRange);
              activeRange = replaceRange;
            }
          }
        }
      }

      let inserted = false;
      try {
        if (document.execCommand) {
          inserted = document.execCommand('insertText', false, textToInsert);
        }
      } catch {
        inserted = false;
      }

      if (!inserted) {
        activeRange.deleteContents();
        const textNode = document.createTextNode(textToInsert);
        activeRange.insertNode(textNode);
        let mergedCaretNode: Text = textNode;
        let mergedCaretOffset = textToInsert.length;
        if (textNode.previousSibling && textNode.previousSibling.nodeType === Node.TEXT_NODE) {
          const prevText = textNode.previousSibling as Text;
          const prevLen = prevText.length;
          prevText.appendData(textNode.data);
          textNode.remove();
          mergedCaretNode = prevText;
          mergedCaretOffset = prevLen + textToInsert.length;
        }
        if (mergedCaretNode.nextSibling && mergedCaretNode.nextSibling.nodeType === Node.TEXT_NODE) {
          const nextText = mergedCaretNode.nextSibling as Text;
          mergedCaretNode.appendData(nextText.data);
          nextText.remove();
        }
        const nextRange = document.createRange();
        nextRange.setStart(mergedCaretNode, Math.min(mergedCaretOffset, mergedCaretNode.length));
        nextRange.collapse(true);
        sel.removeAllRanges();
        sel.addRange(nextRange);
        dispatchEditableInput(targetEl, 'insertReplacementText');
      }

      syncRangeAndBookmark(targetEl);
      dispatchWordVirtualSync(targetEl);
      scrollCaretIntoViewAboveKeyboard(targetEl);
    }

    dismissedPredictionSigRef.current = null;
    recordLearnedWord(suggestion.text);
    markUserTypingActivity(2600);
    refreshPredictionsRef.current(true);
  };

  const handlePasteClipboardItem = async (text: string) => {
    if (!text) return;
    if (mode === 'excel') {
      const activeEl = document.activeElement as HTMLElement | null;
      const isInlineEditing =
        activeEl &&
        (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA' || activeEl.isContentEditable) &&
        !activeEl.closest('#unified-status-bar') &&
        !activeEl.closest('[data-virtual-keyboard-strip="true"]');

      if (isInlineEditing) {
        insertCharacterAtCaret(text);
        return;
      }
      try {
        localStorage.setItem('excel_internal_clipboard', text);
      } catch {}
      try {
        if (navigator.clipboard?.writeText) {
          await navigator.clipboard.writeText(text);
        }
      } catch {}
      onExecuteShortcut('paste');
      return;
    }

    insertCharacterAtCaret(text);
    hidePredictionBarNow();
  };

  const ensureEditableFocus = (): HTMLElement | null => {
    const desiredInputMode = activeInputSurface === 'system_keyboard' ? 'text' : 'none';
    const applyDesiredInputMode = (el: HTMLElement) => {
      if (!el.closest('[role="dialog"], .modal-overlay, [data-modal="true"], [data-word-ai-docked-panel="true"]')) {
        if (el.getAttribute('inputmode') !== desiredInputMode) {
          el.setAttribute('inputmode', desiredInputMode);
        }
      }
    };

    const restoreIntoEditable = (host: HTMLElement) => {
      const sel = window.getSelection();
      if (!sel) return;
      const savedRange = lastEditorRangeRef.current;
      try {
        if (savedRange && host.contains(savedRange.startContainer) && host.contains(savedRange.endContainer)) {
          sel.removeAllRanges();
          sel.addRange(savedRange);
          return;
        }
      } catch {}

      const bm = lastLogicalCaretRef.current;
      const sameTarget =
        bm &&
        ((bm.pageIndex !== null && bm.pageIndex === host.getAttribute('data-page-index')) ||
          (bm.targetId !== null && bm.targetId === host.id) ||
          host === lastEditableElRef.current);
      if (sameTarget && restoreCaretFromBookmark(host, bm)) {
        return;
      }

      try {
        const fallbackRange = document.createRange();
        fallbackRange.selectNodeContents(host);
        fallbackRange.collapse(false);
        sel.removeAllRanges();
        sel.addRange(fallbackRange);
      } catch {}
    };

    const activeEl = document.activeElement as HTMLElement | null;
    if (
      activeEl &&
      (activeEl.isContentEditable || activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA') &&
      !activeEl.closest('#unified-status-bar') &&
      !activeEl.closest('[data-virtual-keyboard-strip="true"]')
    ) {
      applyDesiredInputMode(activeEl);
      if (activeEl.isContentEditable) {
        const sel = window.getSelection();
        const needsRestore =
          !sel ||
          sel.rangeCount === 0 ||
          !activeEl.contains(sel.getRangeAt(0).startContainer) ||
          (sel.getRangeAt(0).startContainer === activeEl &&
            Boolean(
              lastEditorRangeRef.current &&
                lastEditorRangeRef.current.startContainer !== activeEl &&
                activeEl.contains(lastEditorRangeRef.current.startContainer)
            ));
        if (needsRestore) {
          restoreIntoEditable(activeEl);
        }
      }
      return activeEl;
    }

    let savedEl = lastEditableElRef.current;
    if ((!savedEl || !savedEl.isConnected) && lastLogicalCaretRef.current?.pageIndex !== null && lastLogicalCaretRef.current?.pageIndex !== undefined) {
      const pageMatch = document.querySelector(
        `[data-word-target="body"][data-page-index="${lastLogicalCaretRef.current.pageIndex}"]`
      ) as HTMLElement | null;
      if (pageMatch) savedEl = pageMatch;
    }

    const focusEditableWithPreservedCaret = (host: HTMLElement): HTMLElement => {
      applyDesiredInputMode(host);
      if (host.tagName === 'INPUT' || host.tagName === 'TEXTAREA') {
        host.focus({ preventScroll: true });
        return host;
      }
      const wasAlreadyFocused = document.activeElement === host;
      isRestoringFocusRef.current = true;
      try {
        host.focus({ preventScroll: true });
        const sel = window.getSelection();
        const landedOnRawHost = Boolean(
          sel && sel.rangeCount > 0 && sel.getRangeAt(0).startContainer === host
        );
        if (
          !wasAlreadyFocused ||
          !sel ||
          sel.rangeCount === 0 ||
          !host.contains(sel.getRangeAt(0).startContainer) ||
          landedOnRawHost
        ) {
          restoreIntoEditable(host);
        }
      } finally {
        isRestoringFocusRef.current = false;
      }
      return host;
    };

    if (savedEl && savedEl.isConnected) {
      return focusEditableWithPreservedCaret(savedEl);
    }

    const bookmarkPageIdx = lastLogicalCaretRef.current?.pageIndex;
    const bodyEl = (
      (bookmarkPageIdx !== null && bookmarkPageIdx !== undefined
        ? document.querySelector(`[data-word-target="body"][data-page-index="${bookmarkPageIdx}"]`)
        : null) ||
      document.getElementById('word-body-editable') ||
      document.querySelector('[data-word-target="body"]')
    ) as HTMLElement | null;
    if (bodyEl) {
      return focusEditableWithPreservedCaret(bodyEl);
    }
    return null;
  };

  const scrollCaretIntoViewAboveKeyboard = (targetEl: HTMLElement | null) => {
    if (!targetEl || targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') return;
    requestAnimationFrame(() => {
      try {
        const sel = window.getSelection();
        if (!sel || sel.rangeCount === 0) return;
        const range = sel.getRangeAt(0);
        const rects = range.getClientRects();
        let rect: DOMRect | null = rects.length > 0 ? rects[0] : range.getBoundingClientRect();
        const anchorEl =
          range.startContainer.nodeType === Node.ELEMENT_NODE
            ? (range.startContainer as HTMLElement)
            : range.startContainer.parentElement;

        if (!rect || (rect.height === 0 && rect.top === 0)) {
          const innerBr = anchorEl?.querySelector('br');
          if (innerBr) rect = innerBr.getBoundingClientRect();
          if ((!rect || (rect.height === 0 && rect.top === 0)) && anchorEl) {
            rect = anchorEl.getBoundingClientRect();
          }
        }
        if (!rect || (rect.height === 0 && rect.top === 0)) return;

        const stripEl = document.querySelector('[data-virtual-keyboard-strip="true"]') as HTMLElement | null;
        const isDockedStrip =
          stripEl && stripEl.getAttribute('data-keyboard-layout-mode') !== 'floating';
        const statusEl = document.getElementById('unified-status-bar');
        const vvBottom = window.visualViewport
          ? window.visualViewport.offsetTop + window.visualViewport.height
          : window.innerHeight;
        const guardBottomEl = isDockedStrip ? stripEl : statusEl;
        const barTop = guardBottomEl ? guardBottomEl.getBoundingClientRect().top : vvBottom;

        const scrollHost = (targetEl.closest('#editor-main-container, [data-word-workspace="true"]') ||
          targetEl.closest('.overflow-y-auto')) as HTMLElement | null;
        const hostRect = scrollHost?.getBoundingClientRect();

        const safeTop = Math.max(hostRect ? hostRect.top + 24 : 56, 56);
        const safeBottom = Math.min(
          hostRect ? hostRect.bottom - 20 : vvBottom - 20,
          barTop - 14,
          vvBottom - 14
        );

        if (rect.bottom > safeBottom || rect.top < safeTop) {
          if (scrollHost) {
            const targetCenter = safeTop + Math.max(36, (safeBottom - safeTop) * 0.45);
            const caretCenter = (rect.top + rect.bottom) / 2;
            const delta = caretCenter - targetCenter;
            if (Math.abs(delta) > 12) {
              scrollHost.scrollBy({ top: delta, behavior: 'smooth' });
              return;
            }
          }
          anchorEl?.scrollIntoView({ block: 'nearest', inline: 'nearest', behavior: 'smooth' });
        }
      } catch {
        // ignore
      }
    });
  };

  const ensureEditableCaretIntegrity = (targetEl: HTMLElement) => {
    if (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') return;
    const sel = window.getSelection();
    if (!sel) return;

    if (
      targetEl.children.length === 0 &&
      !(targetEl.textContent || '').trim() &&
      !targetEl.querySelector('img, table, hr, br')
    ) {
      const p = document.createElement('p');
      p.setAttribute('dir', 'auto');
      p.innerHTML = '<br>';
      targetEl.appendChild(p);
      try {
        const r = document.createRange();
        r.setStart(p, 0);
        r.collapse(true);
        sel.removeAllRanges();
        sel.addRange(r);
      } catch {}
      return;
    }

    if (sel.rangeCount > 0) {
      const r = sel.getRangeAt(0);
      const startEl =
        r.startContainer.nodeType === Node.ELEMENT_NODE
          ? (r.startContainer as HTMLElement)
          : r.startContainer.parentElement;
      const block = startEl?.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, pre') as HTMLElement | null;
      if (
        block &&
        targetEl.contains(block) &&
        !(block.textContent || '').length &&
        !block.querySelector('img, table, hr, br')
      ) {
        block.innerHTML = '<br>';
        try {
          const fixedRange = document.createRange();
          fixedRange.setStart(block, 0);
          fixedRange.collapse(true);
          sel.removeAllRanges();
          sel.addRange(fixedRange);
        } catch {}
      }
    }
  };

  const performManualBackwardDelete = (targetEl: HTMLElement, sel: Selection): boolean => {
    if (!sel || sel.rangeCount === 0) return false;
    const r = sel.getRangeAt(0);
    if (!r.collapsed) {
      r.deleteContents();
      r.collapse(true);
      sel.removeAllRanges();
      sel.addRange(r);
      return true;
    }

    const getDeleteStepBefore = (txt: string, offset: number): number => {
      if (offset <= 0) return 0;
      const code = txt.charCodeAt(offset - 1);
      // Respect surrogate pairs (emoji / supplementary Unicode)
      if (offset >= 2 && code >= 0xdc00 && code <= 0xdfff) {
        const cp = txt.codePointAt(offset - 2) ?? 0;
        if (cp > 0xffff) return 2;
      }
      // Skip invisible zero-width joiners/BOM together with previous char so delete feels responsive without leaving orphan diacritics
      if ((code === 0x200b || code === 0xfeff) && offset >= 2) {
        return 2;
      }
      // Arabic diacritics (Tashkeel \u064B-\u065F, \u0670, \u06D6-\u06ED) are 1 BMP unit and deleted individually first
      return 1;
    };

    if (r.startContainer.nodeType === Node.TEXT_NODE && r.startOffset > 0) {
      const tn = r.startContainer as Text;
      const txt = tn.nodeValue || '';
      const step = getDeleteStepBefore(txt, r.startOffset);
      const delFrom = Math.max(0, r.startOffset - step);
      tn.deleteData(delFrom, r.startOffset - delFrom);
      const nextR = document.createRange();
      nextR.setStart(tn, delFrom);
      nextR.collapse(true);
      sel.removeAllRanges();
      sel.addRange(nextR);
      return true;
    }

    const startEl =
      r.startContainer.nodeType === Node.ELEMENT_NODE
        ? (r.startContainer as HTMLElement)
        : r.startContainer.parentElement;
    const enclosingBlock = startEl?.closest('p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote, pre') as HTMLElement | null;
    const scopeRoot = enclosingBlock && targetEl.contains(enclosingBlock) ? enclosingBlock : targetEl;

    // Walk backward inside current block to locate previous non-empty text node or <br>
    const nodesInScope: Node[] = [];
    const walker = document.createTreeWalker(scopeRoot, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, null);
    let n: Node | null;
    while ((n = walker.nextNode())) {
      if (n.nodeType === Node.TEXT_NODE && (n.nodeValue || '').length > 0) {
        nodesInScope.push(n);
      } else if (n.nodeType === Node.ELEMENT_NODE && (n as HTMLElement).tagName === 'BR') {
        nodesInScope.push(n);
      }
    }

    let prevCandidate: Node | null = null;
    for (let i = 0; i < nodesInScope.length; i++) {
      const candidate = nodesInScope[i];
      try {
        const cmpRange = document.createRange();
        cmpRange.setStartBefore(candidate);
        cmpRange.collapse(true);
        if (cmpRange.compareBoundaryPoints(Range.START_TO_START, r) < 0) {
          prevCandidate = candidate;
        } else {
          break;
        }
      } catch {}
    }

    if (prevCandidate) {
      if (prevCandidate.nodeType === Node.TEXT_NODE) {
        const tn = prevCandidate as Text;
        const txt = tn.nodeValue || '';
        const step = getDeleteStepBefore(txt, txt.length);
        const delFrom = Math.max(0, txt.length - step);
        tn.deleteData(delFrom, txt.length - delFrom);
        const nextR = document.createRange();
        nextR.setStart(tn, delFrom);
        nextR.collapse(true);
        sel.removeAllRanges();
        sel.addRange(nextR);
        return true;
      }
      if (prevCandidate.nodeType === Node.ELEMENT_NODE && (prevCandidate as HTMLElement).tagName === 'BR') {
        const parent = prevCandidate.parentNode;
        const idx = parent ? Array.from(parent.childNodes).indexOf(prevCandidate as ChildNode) : 0;
        prevCandidate.parentNode?.removeChild(prevCandidate);
        if (parent) {
          const nextR = document.createRange();
          nextR.setStart(parent, Math.max(0, Math.min(idx, parent.childNodes.length)));
          nextR.collapse(true);
          sel.removeAllRanges();
          sel.addRange(nextR);
        }
        return true;
      }
    }

    // Caret is at block start: merge with previous sibling block inside targetEl if available
    if (enclosingBlock && enclosingBlock.previousElementSibling) {
      const prevBlk = enclosingBlock.previousElementSibling as HTMLElement;
      if (prevBlk.tagName !== 'TABLE' && prevBlk.tagName !== 'HR' && !prevBlk.hasAttribute('data-manual')) {
        const prevLeaf =
          (prevBlk.tagName === 'UL' || prevBlk.tagName === 'OL') && prevBlk.lastElementChild
            ? (prevBlk.lastElementChild as HTMLElement)
            : prevBlk;
        if (!(prevLeaf.textContent || '').length) {
          prevLeaf.querySelectorAll('br').forEach((br) => br.remove());
        }
        const seamOffset = measureLogicalLenBefore(prevLeaf, prevLeaf, prevLeaf.childNodes.length);
        while (enclosingBlock.firstChild) {
          prevLeaf.appendChild(enclosingBlock.firstChild);
        }
        prevLeaf.normalize();
        if (!(prevLeaf.textContent || '').length && !prevLeaf.querySelector('img, table, br')) {
          prevLeaf.innerHTML = '<br>';
        }
        enclosingBlock.remove();
        placeCaretAtLogicalPos(prevLeaf, seamOffset, sel);
        return true;
      }
    }

    return false;
  };

  /**
   * Bracket-safe & Tashkeel-safe backward word deletion:
   * - Deletes one whole vocalized word cleanly (preserving diacritics on prior words).
   * - Isolates brackets ()[]{}«» and punctuation so deleting a word never swallows adjacent brackets.
   */
  const performSmartBackwardWordDelete = (targetEl: HTMLElement, sel: Selection): boolean => {
    if (!sel || sel.rangeCount === 0) return false;
    const r = sel.getRangeAt(0);
    if (!r.collapsed) {
      r.deleteContents();
      r.collapse(true);
      sel.removeAllRanges();
      sel.addRange(r);
      return true;
    }

    const startEl =
      r.startContainer.nodeType === Node.ELEMENT_NODE
        ? (r.startContainer as HTMLElement)
        : r.startContainer.parentElement;
    const enclosingBlock = startEl?.closest('p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote, pre') as HTMLElement | null;
    const scopeRoot = enclosingBlock && targetEl.contains(enclosingBlock) ? enclosingBlock : targetEl;

    const segments: Array<{ node: Text; availableLen: number }> = [];
    const walker = document.createTreeWalker(scopeRoot, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, null);
    let node: Node | null;
    let sawBrRightBeforeCaret = false;
    while ((node = walker.nextNode())) {
      if (node.nodeType === Node.TEXT_NODE) {
        const tn = node as Text;
        if (tn === r.startContainer) {
          if (r.startOffset > 0) {
            segments.push({ node: tn, availableLen: r.startOffset });
            sawBrRightBeforeCaret = false;
          }
          break;
        }
        try {
          const cmp = document.createRange();
          cmp.setStartBefore(tn);
          cmp.collapse(true);
          if (cmp.compareBoundaryPoints(Range.START_TO_START, r) < 0) {
            if ((tn.nodeValue || '').length > 0) {
              segments.push({ node: tn, availableLen: tn.length });
              sawBrRightBeforeCaret = false;
            }
          } else {
            break;
          }
        } catch {
          break;
        }
      } else if (node.nodeType === Node.ELEMENT_NODE && (node as HTMLElement).tagName === 'BR') {
        try {
          const cmp = document.createRange();
          cmp.setStartAfter(node);
          cmp.collapse(true);
          if (cmp.compareBoundaryPoints(Range.START_TO_START, r) <= 0) {
            sawBrRightBeforeCaret = true;
          } else {
            break;
          }
        } catch {}
      }
    }

    if (segments.length === 0 || sawBrRightBeforeCaret) {
      return performManualBackwardDelete(targetEl, sel);
    }

    const availableText = segments.map((s) => (s.node.nodeValue || '').slice(0, s.availableLen)).join('');
    if (!availableText.length) {
      return performManualBackwardDelete(targetEl, sel);
    }

    const BRACKET_OR_PUNCT_RE = /[()\[\]{}«»"'،؛.؟!:;+\-*/=%$#@~|\\<>]/;
    const DIGIT_RE = /[0-9\u0660-\u0669\u06F0-\u06F9]/;
    let idx = availableText.length;

    while (idx > 0 && /[ \t\u00A0\u200B\uFEFF]/.test(availableText[idx - 1])) {
      idx--;
    }
    if (idx > 0 && BRACKET_OR_PUNCT_RE.test(availableText[idx - 1])) {
      idx--;
    } else {
      while (idx > 0) {
        const ch = availableText[idx - 1];
        if (/[ \t\u00A0]/.test(ch)) break;
        if (BRACKET_OR_PUNCT_RE.test(ch)) {
          const keepNumericSeparator =
            (ch === '.' || ch === ',' || ch === '،' || ch === '٫' || ch === '٬') &&
            idx >= 2 &&
            DIGIT_RE.test(availableText[idx - 2]) &&
            idx < availableText.length &&
            DIGIT_RE.test(availableText[idx]);
          if (!keepNumericSeparator) break;
        }
        idx--;
      }
    }

    let remainingToDelete = availableText.length - idx;
    if (remainingToDelete <= 0) {
      return performManualBackwardDelete(targetEl, sel);
    }

    let caretNode: Node = scopeRoot;
    let caretOffset = 0;

    for (let i = segments.length - 1; i >= 0 && remainingToDelete > 0; i--) {
      const seg = segments[i];
      const delCount = Math.min(seg.availableLen, remainingToDelete);
      const delStart = seg.availableLen - delCount;
      seg.node.deleteData(delStart, delCount);
      remainingToDelete -= delCount;

      if (remainingToDelete === 0) {
        if (seg.node.length > 0) {
          caretNode = seg.node;
          caretOffset = delStart;
        } else {
          const parent = seg.node.parentNode;
          const nodeIdx = parent ? Array.from(parent.childNodes).indexOf(seg.node as ChildNode) : 0;
          seg.node.remove();
          if (parent && parent.nodeType === Node.ELEMENT_NODE) {
            caretNode = parent;
            caretOffset = Math.max(0, Math.min(nodeIdx, parent.childNodes.length));
          }
        }
      } else if (seg.node.length === 0) {
        seg.node.remove();
      }
    }

    try {
      const nextRange = document.createRange();
      nextRange.setStart(caretNode, caretOffset);
      nextRange.collapse(true);
      sel.removeAllRanges();
      sel.addRange(nextRange);
    } catch {}
    return true;
  };

  const insertCharacterAtCaret = (char: string): boolean => {
    const targetEl = ensureEditableFocus();
    if (!targetEl) return false;

    if (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') {
      const inputEl = targetEl as HTMLInputElement | HTMLTextAreaElement;
      const start = inputEl.selectionStart ?? inputEl.value.length;
      const end = inputEl.selectionEnd ?? inputEl.value.length;
      const nextVal = inputEl.value.substring(0, start) + char + inputEl.value.substring(end);
      const nativeSetter = Object.getOwnPropertyDescriptor(
        targetEl.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype,
        'value'
      )?.set;
      if (nativeSetter) {
        nativeSetter.call(inputEl, nextVal);
        inputEl.dispatchEvent(new Event('input', { bubbles: true }));
      } else {
        inputEl.value = nextVal;
      }
      const nextPos = start + char.length;
      inputEl.selectionStart = inputEl.selectionEnd = nextPos;
      lastEditableElRef.current = inputEl;
      return true;
    }

    const textToInsert = char === '\t' ? '\u00A0\u00A0\u00A0\u00A0' : char;
    let inserted = false;

    try {
      if (document.execCommand) {
        inserted = document.execCommand('insertText', false, textToInsert);
      }
    } catch {
      inserted = false;
    }

    if (!inserted) {
      const sel = window.getSelection();
      if (sel) {
        let range: Range;
        if (sel.rangeCount > 0) {
          range = sel.getRangeAt(0);
        } else {
          range = document.createRange();
          range.selectNodeContents(targetEl);
          range.collapse(false);
        }
        range.deleteContents();
        const textNode = document.createTextNode(textToInsert);
        range.insertNode(textNode);
        const nextRange = document.createRange();
        nextRange.setStartAfter(textNode);
        nextRange.collapse(true);
        sel.removeAllRanges();
        sel.addRange(nextRange);
        targetEl.dispatchEvent(new Event('input', { bubbles: true }));
        inserted = true;
      }
    }

    // تحديث مرجع المؤشر بسرعة دون حجب إطار الكتابة، مع جدولة المزامنة المرجعية
    syncRangeAndBookmark(targetEl, true);
    scrollCaretIntoViewAboveKeyboard(targetEl);

    return inserted;
  };

  const handleVirtualKeyClick = (char: string) => {
    const lowerChar = char.toLowerCase();

    if (ctrlActive || isPhysicalModifierActive.ctrl) {
      const mappedKey = AndroidShortcutEngine.getMappedKey(lowerChar);
      const ctrlMap: Record<string, string> = {
        b: 'bold',
        i: 'italic',
        u: 'underline',
        z: (shiftActive || isPhysicalModifierActive.shift) ? 'redo' : 'undo',
        y: 'redo',
        c: 'copy',
        v: 'paste',
        x: 'cut',
        a: 'selectAll',
        s: 'save',
        f: 'find',
        p: 'print',
        k: 'link',
        e: 'alignCenter',
        r: 'alignRight',
        l: 'alignLeft',
        j: 'alignJustify',
      };
      if (mappedKey in ctrlMap) {
        triggerShortcutAction(ctrlMap[mappedKey]);
        return;
      }
    }

    if (altActive || isPhysicalModifierActive.alt) {
      const mappedAlt = AndroidShortcutEngine.getMappedKey(lowerChar);
      if (mappedAlt === 's' || lowerChar === 'س') {
        triggerShortcutAction('save');
        return;
      }
      if (mode === 'excel' && (lowerChar === '=' || lowerChar === '+')) {
        triggerShortcutAction('excelAutoSum');
        return;
      }
    }

    playKeyClickSound('key', isSoundEnabled);
    insertCharacterAtCaret(char);
    markUserTypingActivity(2800);
    schedulePredictionRefresh(false);

    if (!isStickyMode) {
      if (shiftActive) setShiftActive(false);
      if (altActive) setAltActive(false);
    }
  };

  handleVirtualKeyClickRef.current = handleVirtualKeyClick;

  const dispatchEditableInput = (targetEl: HTMLElement, inputType: string) => {
    try {
      targetEl.dispatchEvent(new InputEvent('input', { bubbles: true, inputType }));
    } catch {
      targetEl.dispatchEvent(new Event('input', { bubbles: true }));
    }
  };

  const handleVirtualDeleteClick = (options?: { fromRepeat?: boolean; forceWordDelete?: boolean }) => {
    const fromRepeat = Boolean(options?.fromRepeat);
    const now = performance.now();
    if (isDeletingRef.current || (!fromRepeat && now < deleteLockUntilRef.current)) {
      return;
    }
    isDeletingRef.current = true;
    deleteLockUntilRef.current = now + (fromRepeat ? 30 : 45);
    playKeyClickSound('delete', isSoundEnabled);

    try {
      const isCtrlDelete = Boolean(options?.forceWordDelete) || ctrlActive || isPhysicalModifierActive.ctrl;

      if (mode === 'excel') {
        const activeEl = document.activeElement as HTMLElement | null;
        const isInlineEditing =
          activeEl &&
          (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA' || activeEl.isContentEditable) &&
          !activeEl.closest('#unified-status-bar') &&
          !activeEl.closest('[data-virtual-keyboard-strip="true"]');

        if (!isInlineEditing) {
          onExecuteShortcut('delete');
          return;
        }
      }

      // وضع المستند Word: في حال تحديد المستند/الصفحات بالكامل
      const allSelected = Boolean(document.querySelector('[data-word-target="body"][data-all-selected="true"]'));
      if (allSelected) {
        onExecuteShortcut('delete');
        setHasActiveSelection(false);
        hidePredictionBarNow();
        return;
      }

      const targetEl = ensureEditableFocus();
      if (!targetEl) {
        return;
      }
      deleteLastTargetElRef.current = targetEl;

      if (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') {
        const inputEl = targetEl as HTMLInputElement | HTMLTextAreaElement;
        const start = inputEl.selectionStart ?? inputEl.value.length;
        const end = inputEl.selectionEnd ?? inputEl.value.length;
        if (start === end && start === 0) {
          return;
        }

        let delStart = start;
        if (start === end) {
          if (isCtrlDelete) {
            let idx = start;
            while (idx > 0 && /\s/.test(inputEl.value[idx - 1])) idx--;
            if (idx > 0 && /[()\[\]{}«»"'،؛.؟!:;+\-*/=%$#@~|\\<>]/.test(inputEl.value[idx - 1])) {
              idx--;
            } else {
              while (idx > 0 && !/[\s()\[\]{}«»"'،؛.؟!:;+\-*/=%$#@~|\\<>]/.test(inputEl.value[idx - 1])) idx--;
            }
            delStart = idx;
          } else {
            const prevUnit = start >= 2 ? inputEl.value.codePointAt(start - 2) : undefined;
            const step = prevUnit !== undefined && prevUnit > 0xffff ? 2 : 1;
            delStart = Math.max(0, start - step);
          }
        }

        const nextVal = inputEl.value.substring(0, delStart) + inputEl.value.substring(end);
        const nativeSetter = Object.getOwnPropertyDescriptor(
          targetEl.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype,
          'value'
        )?.set;
        if (nativeSetter) {
          nativeSetter.call(inputEl, nextVal);
        } else {
          inputEl.value = nextVal;
        }
        dispatchEditableInput(inputEl, isCtrlDelete ? 'deleteWordBackward' : 'deleteContentBackward');
        inputEl.selectionStart = inputEl.selectionEnd = delStart;
        setHasActiveSelection(false);
        if (ctrlActive && !isStickyMode && !fromRepeat) setCtrlActive(false);
        markUserTypingActivity(2500);
        requestAnimationFrame(() => refreshPredictionsRef.current(false));
        return;
      }

      // في وضع التحرير contenteditable: حذف مباشر دون إطلاق keydown أو beforeinput أو execCommand
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && !sel.isCollapsed && sel.toString().length > 0) {
        const range = sel.getRangeAt(0);
        range.deleteContents();
        range.collapse(true);
        sel.removeAllRanges();
        sel.addRange(range);
        ensureEditableCaretIntegrity(targetEl);
        dispatchEditableInput(targetEl, 'deleteContentBackward');

        syncRangeAndBookmark(targetEl, true);
        setHasActiveSelection(false);
        markUserTypingActivity(2500);
        scrollCaretIntoViewAboveKeyboard(targetEl);
        schedulePredictionRefresh(false);
        return;
      }

      // حذف كلمة كاملة عند تفعيل CTRL أو تسارع الحذف المستمر مع الحفاظ على التشكيل والأقواس
      if (isCtrlDelete && sel && sel.rangeCount > 0) {
        try {
          let handledBoundary = false;
          try {
            const rCheck = sel.getRangeAt(0);
            const anchorEl =
              rCheck.startContainer.nodeType === Node.ELEMENT_NODE
                ? (rCheck.startContainer as HTMLElement)
                : rCheck.startContainer.parentElement;
            const blk = anchorEl?.closest('p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote, pre') as HTMLElement | null;
            if (blk && measureLogicalLenBefore(blk, rCheck.startContainer, rCheck.startOffset) === 0) {
              const virtualDelEv = new CustomEvent('word-editor-virtual-action', {
                bubbles: false,
                cancelable: true,
                detail: { action: 'delete' },
              });
              handledBoundary = !targetEl.dispatchEvent(virtualDelEv);
            }
          } catch {}

          if (!handledBoundary) {
            performSmartBackwardWordDelete(targetEl, sel);
            ensureEditableCaretIntegrity(targetEl);
            dispatchEditableInput(targetEl, 'deleteWordBackward');
          }
          syncRangeAndBookmark(targetEl, true);
        } catch {}
        if (ctrlActive && !isStickyMode && !fromRepeat) setCtrlActive(false);
        setHasActiveSelection(false);
        markUserTypingActivity(2500);
        scrollCaretIntoViewAboveKeyboard(targetEl);
        schedulePredictionRefresh(false);
        return;
      }

      // عند عدم وجود تحديد مسبق: تنفيذ الحذف البرمجي مباشرة عبر الجسر المخصص ثم البديل اليدوي
      syncRangeAndBookmark(targetEl, true);
      let handledByWordEditor = false;
      try {
        const virtualDelEv = new CustomEvent('word-editor-virtual-action', {
          bubbles: false,
          cancelable: true,
          detail: { action: 'delete' },
        });
        handledByWordEditor = !targetEl.dispatchEvent(virtualDelEv);
      } catch {
        handledByWordEditor = false;
      }

      if (!handledByWordEditor && sel) {
        performManualBackwardDelete(targetEl, sel);
        ensureEditableCaretIntegrity(targetEl);
        dispatchEditableInput(targetEl, 'deleteContentBackward');
      }

      syncRangeAndBookmark(targetEl, true);
      setHasActiveSelection(false);
      markUserTypingActivity(2500);
      scrollCaretIntoViewAboveKeyboard(targetEl);
      schedulePredictionRefresh(false);
    } finally {
      isDeletingRef.current = false;
    }
  };

  const stopDeleteHold = () => {
    const wasActive = deleteHoldActiveRef.current;
    deleteHoldActiveRef.current = false;
    deleteRepeatCountRef.current = 0;
    clearDeleteHoldTimers();
    if (wasActive) {
      const targetEl = deleteLastTargetElRef.current || resolveActiveEditableAndRange().targetEl;
      if (targetEl && targetEl.isContentEditable) {
        dispatchWordVirtualSync(targetEl, { isDelete: true });
      }
      deleteLastTargetElRef.current = null;
    }
  };
  stopDeleteHoldRef.current = stopDeleteHold;

  const startDeleteHold = () => {
    clearDeleteHoldTimers();
    deleteHoldActiveRef.current = true;
    deleteRepeatCountRef.current = 0;
    handleVirtualDeleteClick({ fromRepeat: false });

    deleteHoldDelayTimerRef.current = window.setTimeout(() => {
      deleteHoldDelayTimerRef.current = null;
      if (!deleteHoldActiveRef.current) return;
      deleteRepeatIntervalRef.current = window.setInterval(() => {
        if (!deleteHoldActiveRef.current) {
          clearDeleteHoldTimers();
          return;
        }
        deleteRepeatCountRef.current += 1;
        // Smooth char-by-char deletion initially, transitioning smoothly to word-by-word after sustained hold (every 2 ticks)
        const isAcceleratedWordPhase = deleteRepeatCountRef.current > 14;
        if (isAcceleratedWordPhase && deleteRepeatCountRef.current % 2 === 1) {
          return;
        }
        handleVirtualDeleteClick({
          fromRepeat: true,
          forceWordDelete: isAcceleratedWordPhase,
        });
      }, 72);
    }, 360);
  };

  const handleVirtualTabClick = () => {
    playKeyClickSound('modifier', isSoundEnabled);
    if (mode === 'excel') {
      onExecuteShortcut(shiftActive ? 'excelTabPrev' : 'excelTabNext');
      if (shiftActive) setShiftActive(false);
      hidePredictionBarNow();
      return;
    }

    const targetEl = ensureEditableFocus();
    if (targetEl) {
      const tabEvent = new KeyboardEvent('keydown', {
        key: 'Tab',
        code: 'Tab',
        bubbles: true,
        cancelable: true,
        shiftKey: shiftActive,
      });
      targetEl.dispatchEvent(tabEvent);
      if (!tabEvent.defaultPrevented) {
        insertCharacterAtCaret('\t');
      }
    } else {
      insertCharacterAtCaret('\t');
    }
    if (shiftActive) setShiftActive(false);
    hidePredictionBarNow();
    requestAnimationFrame(() => refreshPredictionsRef.current(false));
  };

  const handleVirtualEnterClick = () => {
    const now = performance.now();
    if (isEnteringRef.current || now < enterLockUntilRef.current) {
      return;
    }
    isEnteringRef.current = true;
    enterLockUntilRef.current = now + 80;
    playKeyClickSound('enter', isSoundEnabled);

    try {
      const isShift = shiftActive || isPhysicalModifierActive.shift;
      const isCtrl = ctrlActive || isPhysicalModifierActive.ctrl;
      const isAlt = altActive || isPhysicalModifierActive.alt;

      if (mode === 'excel') {
        const activeEl = document.activeElement as HTMLElement | null;
        const isInlineEditing =
          activeEl &&
          (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA') &&
          !activeEl.closest('#unified-status-bar') &&
          !activeEl.closest('[data-virtual-keyboard-strip="true"]');

        if (isInlineEditing) {
          if (isAlt && activeEl.tagName === 'TEXTAREA') {
            insertCharacterAtCaret('\n');
            if (altActive && !isStickyMode) setAltActive(false);
            hidePredictionBarNow();
            return;
          }
          const inlineEnterEvent = new KeyboardEvent('keydown', {
            key: 'Enter',
            code: 'Enter',
            bubbles: true,
            cancelable: true,
            shiftKey: isShift,
            altKey: isAlt,
          });
          activeEl.dispatchEvent(inlineEnterEvent);
          if (altActive && !isStickyMode) setAltActive(false);
          if (shiftActive && !isStickyMode) setShiftActive(false);
          hidePredictionBarNow();
          return;
        }

        if (isAlt) {
          onExecuteShortcut('excelNewLineInCell');
          if (!isStickyMode) setAltActive(false);
        } else if (isShift) {
          onExecuteShortcut('excelRowPrev');
          if (!isStickyMode) setShiftActive(false);
        } else {
          onExecuteShortcut('excelRowNext');
        }
        hidePredictionBarNow();
        return;
      }

      const targetEl = ensureEditableFocus();
      if (!targetEl) return;

      if (targetEl.tagName === 'TEXTAREA') {
        insertCharacterAtCaret('\n');
        if (shiftActive && !isStickyMode) setShiftActive(false);
        hidePredictionBarNow();
        requestAnimationFrame(() => refreshPredictionsRef.current(false));
        return;
      }

      if (targetEl.tagName === 'INPUT') {
        const inputEl = targetEl as HTMLInputElement;
        const enterKeyEv = new KeyboardEvent('keydown', {
          key: 'Enter',
          code: 'Enter',
          keyCode: 13,
          which: 13,
          bubbles: true,
          cancelable: true,
          shiftKey: isShift,
          ctrlKey: isCtrl,
        });
        inputEl.dispatchEvent(enterKeyEv);
        if (!enterKeyEv.defaultPrevented && inputEl.form) {
          try {
            inputEl.form.requestSubmit();
          } catch {}
        }
        inputEl.dispatchEvent(
          new KeyboardEvent('keyup', {
            key: 'Enter',
            code: 'Enter',
            keyCode: 13,
            which: 13,
            bubbles: true,
          })
        );
        if (shiftActive && !isStickyMode) setShiftActive(false);
        if (ctrlActive && !isStickyMode) setCtrlActive(false);
        hidePredictionBarNow();
        return;
      }

      // وضع التحرير الغني Word (contenteditable): تنفيذ مباشر دون إعادة إطلاق keydown أو beforeinput
      syncRangeAndBookmark(targetEl);
      const preSel = window.getSelection();
      const preRange = preSel && preSel.rangeCount > 0 ? preSel.getRangeAt(0).cloneRange() : null;

      if (isCtrl) {
        onExecuteShortcut('insertPageBreak');
      } else {
        const inputType = isShift ? 'insertLineBreak' : 'insertParagraph';
        let handledByWordEditor = false;
        try {
          const virtualEnterEv = new CustomEvent('word-editor-virtual-action', {
            bubbles: false,
            cancelable: true,
            detail: { action: 'enter', shift: isShift },
          });
          handledByWordEditor = !targetEl.dispatchEvent(virtualEnterEv);
        } catch {
          handledByWordEditor = false;
        }

        if (!handledByWordEditor) {
          const sel = window.getSelection();
          if (sel) {
            if ((sel.rangeCount === 0 || !targetEl.contains(sel.getRangeAt(0).startContainer)) && preRange) {
              try {
                sel.removeAllRanges();
                sel.addRange(preRange);
              } catch {}
            }
            if (sel.rangeCount > 0) {
              const range = sel.getRangeAt(0);
              range.deleteContents();
              if (isShift) {
                const br = document.createElement('br');
                range.insertNode(br);
                const parentBlock =
                  br.parentElement?.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, pre, td, th, div') ||
                  br.parentElement;
                let needsTrailingBr = false;
                if (parentBlock) {
                  const afterRange = document.createRange();
                  afterRange.setStartAfter(br);
                  afterRange.setEnd(parentBlock, parentBlock.childNodes.length);
                  const afterFrag = afterRange.cloneContents();
                  const afterTmp = document.createElement('div');
                  afterTmp.appendChild(afterFrag);
                  if (!(afterTmp.textContent || '').length && !afterTmp.querySelector('br, img, table')) {
                    needsTrailingBr = true;
                  }
                }
                if (needsTrailingBr) {
                  const trailingBr = document.createElement('br');
                  br.parentNode?.insertBefore(trailingBr, br.nextSibling);
                }
                range.setStartAfter(br);
                range.collapse(true);
                sel.removeAllRanges();
                sel.addRange(range);
              } else {
                const startEl =
                  range.startContainer.nodeType === Node.ELEMENT_NODE
                    ? (range.startContainer as HTMLElement)
                    : range.startContainer.parentElement;
                const currentBlock = startEl?.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, pre') as HTMLElement | null;
                const p = document.createElement(currentBlock?.tagName === 'LI' ? 'li' : 'p');
                p.setAttribute('dir', currentBlock?.getAttribute('dir') || 'auto');
                if (currentBlock && currentBlock.tagName === 'P') {
                  if (currentBlock.style?.textAlign) p.style.textAlign = currentBlock.style.textAlign;
                  if (currentBlock.style?.lineHeight) p.style.lineHeight = currentBlock.style.lineHeight;
                  if (currentBlock.style?.fontFamily) p.style.fontFamily = currentBlock.style.fontFamily;
                  if (currentBlock.style?.fontSize) p.style.fontSize = currentBlock.style.fontSize;
                }
                p.innerHTML = '<br>';

                if (currentBlock && targetEl.contains(currentBlock)) {
                  const afterRange = range.cloneRange();
                  afterRange.selectNodeContents(currentBlock);
                  afterRange.setStart(range.endContainer, range.endOffset);
                  const frag = afterRange.extractContents();
                  const tmp = document.createElement('div');
                  tmp.appendChild(frag);
                  const hasExtractedContent = Boolean((tmp.textContent || '').length > 0 || tmp.querySelector('img, table'));
                  if (hasExtractedContent || tmp.querySelector('br')) {
                    p.innerHTML = '';
                    while (tmp.firstChild) p.appendChild(tmp.firstChild);
                    if (!(p.textContent || '').length && !p.querySelector('img, table, br')) {
                      p.innerHTML = '<br>';
                    }
                  }
                  if (!hasExtractedContent) {
                    p.setAttribute('data-enter-line', '1');
                  }
                  if (!(currentBlock.textContent || '').length && !currentBlock.querySelector('img, table, br')) {
                    currentBlock.innerHTML = '<br>';
                    if (currentBlock.tagName === 'P' || currentBlock.tagName === 'LI') {
                      currentBlock.setAttribute('data-enter-line', '1');
                    }
                  }
                  currentBlock.parentNode?.insertBefore(p, currentBlock.nextSibling);
                } else {
                  p.setAttribute('data-enter-line', '1');
                  range.insertNode(p);
                }
                placeCaretAtLogicalPos(p, 0, sel);
              }
            }
          }
          dispatchEditableInput(targetEl, inputType);
        }
      }

      syncRangeAndBookmark(targetEl);

      if (shiftActive && !isStickyMode) setShiftActive(false);
      if (ctrlActive && !isStickyMode) setCtrlActive(false);
      hidePredictionBarNow();
      scrollCaretIntoViewAboveKeyboard(targetEl);
      requestAnimationFrame(() => {
        const activeHost = (() => {
          const s = window.getSelection();
          if (s && s.rangeCount > 0) {
            const n = s.getRangeAt(0).startContainer;
            const el = n.nodeType === Node.ELEMENT_NODE ? (n as HTMLElement) : n.parentElement;
            const ce = el?.closest('[contenteditable="true"]') as HTMLElement | null;
            if (ce && !ce.closest('[data-virtual-keyboard-strip="true"]')) return ce;
          }
          return lastEditableElRef.current || targetEl;
        })();
        syncRangeAndBookmark(activeHost);
        scrollCaretIntoViewAboveKeyboard(activeHost);
        refreshPredictionsRef.current(false);
      });
    } finally {
      isEnteringRef.current = false;
    }
  };

  const handleInsertSpace = (e?: React.SyntheticEvent) => {
    e?.preventDefault();
    playKeyClickSound('space', isSoundEnabled);
    insertCharacterAtCaret(' ');
    markUserTypingActivity(2400);
    schedulePredictionRefresh(false);
  };

  // حالة إعادة تسمية ورقة العمل داخل الشريط السفلي المدمج
  const [editingSheetId, setEditingSheetId] = useState<string | null>(null);
  const [tempSheetName, setTempSheetName] = useState('');

  // تتبع ارتفاع لوحة المفاتيح الافتراضية تلقائياً إذا لم يُمرّر من المكون الأب
  useEffect(() => {
    if (propKeyboardHeight !== undefined) return;
    const handleResize = () => {
      if (window.visualViewport) {
        const heightDiff = Math.max(
          0,
          window.innerHeight - (window.visualViewport.height + window.visualViewport.offsetTop)
        );
        setInternalKeyboardHeight(heightDiff > 150 ? heightDiff : 0);
      }
    };

    if (window.visualViewport) {
      window.visualViewport.addEventListener('resize', handleResize);
      window.visualViewport.addEventListener('scroll', handleResize);
    }
    return () => {
      if (window.visualViewport) {
        window.visualViewport.removeEventListener('resize', handleResize);
        window.visualViewport.removeEventListener('scroll', handleResize);
      }
    };
  }, [propKeyboardHeight]);

  const effectiveKeyboardHeight =
    propKeyboardHeight !== undefined ? propKeyboardHeight : internalKeyboardHeight;

  // مرجع لدعم التمرير بالسحب الأفقي (Touch & Drag Scroll)
  const scrollContainerRef = useRef<HTMLDivElement>(null);
  const isDragging = useRef(false);
  const startX = useRef(0);
  const scrollLeft = useRef(0);

  // الاستماع لأحداث لوحة المفاتيح (keydown + beforeinput) وربطها مع محرك الاختصارات
  useEffect(() => {
    const resetModifiers = () => {
      setCtrlActive(false);
      setAltActive(false);
      setShiftActive(false);
      setIsShortcutsDeckExpanded(false);
    };

    const handleGlobalKeyDown = (e: KeyboardEvent) => {
      const isShiftArrowSelection =
        (shiftActive || isPhysicalModifierActive.shift) &&
        !ctrlActive && !isPhysicalModifierActive.ctrl &&
        !altActive && !isPhysicalModifierActive.alt &&
        e.key.startsWith('Arrow');

      const handled = AndroidShortcutEngine.handleKeyDown(
        e,
        {
          ctrl: ctrlActive || isPhysicalModifierActive.ctrl,
          alt: altActive || isPhysicalModifierActive.alt,
          shift: shiftActive || isPhysicalModifierActive.shift,
        },
        (action) => {
          onExecuteShortcut(action);
          showToastForAction(action);
        },
        mode
      );

      if (handled) {
        if (!isShiftArrowSelection && !isStickyMode) {
          resetModifiers();
        }
      }
    };

    const handleGlobalBeforeInput = (e: InputEvent) => {
      const handled = AndroidShortcutEngine.handleBeforeInput(
        e,
        {
          ctrl: ctrlActive || isPhysicalModifierActive.ctrl,
          alt: altActive || isPhysicalModifierActive.alt,
          shift: shiftActive || isPhysicalModifierActive.shift,
        },
        (action) => {
          onExecuteShortcut(action);
          showToastForAction(action);
        },
        mode
      );

      if (handled) {
        if (!isStickyMode) {
          resetModifiers();
        }
      }
    };

    // الالتقاط في مرحلة Capture لضمان اعتراض الحرف قبل كتابته في المحرر أو الخلية
    window.addEventListener('keydown', handleGlobalKeyDown, true);
    window.addEventListener('beforeinput', handleGlobalBeforeInput as EventListener, true);
    return () => {
      window.removeEventListener('keydown', handleGlobalKeyDown, true);
      window.removeEventListener('beforeinput', handleGlobalBeforeInput as EventListener, true);
    };
  }, [ctrlActive, altActive, shiftActive, isPhysicalModifierActive, isStickyMode, mode, onExecuteShortcut]);

  // دوال التمرير بالسحب الأفقي مع حماية تركيز المحرر عند النقر على الأزرار
  const handleMouseDown = (e: React.MouseEvent) => {
    const target = e.target as HTMLElement;
    if (target.closest('input, select, textarea, label')) return;
    if (target.closest('button')) {
      e.preventDefault();
    }
    if (!scrollContainerRef.current) return;
    isDragging.current = true;
    startX.current = e.pageX - scrollContainerRef.current.offsetLeft;
    scrollLeft.current = scrollContainerRef.current.scrollLeft;
  };

  const handleMouseMove = (e: React.MouseEvent) => {
    if (!isDragging.current || !scrollContainerRef.current) return;
    const x = e.pageX - scrollContainerRef.current.offsetLeft;
    if (Math.abs(x - startX.current) < 4) return;
    e.preventDefault();
    const walk = (x - startX.current) * 1.5;
    scrollContainerRef.current.scrollLeft = scrollLeft.current - walk;
  };

  const handleMouseUp = () => {
    isDragging.current = false;
  };

  // شريط أوراق العمل المدمج لإكسل (+ وأسماء الشيتات)
  const renderExcelSheetSwitcher = () => {
    if (mode !== 'excel' || !sheets || sheets.length === 0) return null;
    return (
      <div className="flex items-center gap-1 shrink-0 border-r border-slate-600 pr-2">
        {sheets.map((s) => {
          const isActive = s.id === activeSheetId;
          return (
            <div
              key={s.id}
              onMouseDown={(e) => {
                if ((e.target as HTMLElement).tagName !== 'INPUT') {
                  e.preventDefault();
                }
              }}
              onClick={() => onSelectSheet?.(s.id)}
              onDoubleClick={() => {
                if (!onRenameSheet) return;
                setEditingSheetId(s.id);
                setTempSheetName(s.name);
              }}
              className={`shrink-0 flex items-center gap-1 px-2 h-[26px] rounded border cursor-pointer transition font-bold text-[10.5px] whitespace-nowrap ${
                isActive
                  ? 'bg-emerald-600 text-white border-emerald-400 shadow-xs'
                  : 'bg-slate-800/90 text-slate-300 hover:bg-slate-700 border-slate-600'
              }`}
              title="انقر للتبديل أو انقر مرتين لإعادة التسمية"
            >
              <SheetIcon className={`w-3 h-3 shrink-0 ${isActive ? 'text-emerald-100' : 'text-emerald-400'}`} />
              {editingSheetId === s.id ? (
                <input
                  type="text"
                  autoFocus
                  value={tempSheetName}
                  onChange={(e) => setTempSheetName(e.target.value)}
                  onBlur={() => {
                    if (tempSheetName.trim()) {
                      onRenameSheet?.(s.id, tempSheetName.trim());
                    }
                    setEditingSheetId(null);
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      if (tempSheetName.trim()) {
                        onRenameSheet?.(s.id, tempSheetName.trim());
                      }
                      setEditingSheetId(null);
                    } else if (e.key === 'Escape') {
                      setEditingSheetId(null);
                    }
                  }}
                  className="w-20 px-1 text-[10.5px] rounded bg-white text-slate-900 outline-none h-[20px]"
                />
              ) : (
                <span className="max-w-[110px] truncate">{s.name}</span>
              )}
            </div>
          );
        })}

        {onAddSheet && (
          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={onAddSheet}
            className="shrink-0 w-[26px] h-[26px] flex items-center justify-center rounded bg-emerald-700/80 hover:bg-emerald-600 text-white border border-emerald-500 transition cursor-pointer"
            title="إضافة ورقة عمل جديدة (+)"
          >
            <Plus className="w-3.5 h-3.5" />
          </button>
        )}
      </div>
    );
  };

  const renderCustomKeyboardStrip = () => {
    if (!showKeyboardTab) return null;
    const activeLayerMeta = KEYBOARD_LAYER_CONFIG[keyboardLayer];
    const controlBtnBase = isDark
      ? 'bg-slate-900 hover:bg-slate-800 active:bg-slate-700 text-white border-slate-500 border-b-[3px] border-b-black shadow-[0_2px_6px_rgba(0,0,0,0.6)]'
      : 'bg-white hover:bg-sky-50 active:bg-slate-200 text-slate-950 border-slate-400 border-b-[3px] border-b-slate-500 shadow-[0_2px_5px_rgba(15,23,42,0.18)]';

    const isPredictionBarVisible =
      !isClipboardPanelOpen && isPredictionBarEnabled && isActivelyTyping;
    const isLettersOrArabicLayer = keyboardLayer === 'letters' || keyboardLayer === 'arabic';
    const threeRowLayerSpec = THREE_ROW_LAYERS[keyboardLayer as ThreeRowLayerId];
    const keyHeightClass = isPredictionBarVisible
      ? 'h-[39px] sm:h-[43px]'
      : 'h-[44px] sm:h-[48px]';
    const letterKeyButtonClass = isDark
      ? `flex-1 min-w-0 ${keyHeightClass} px-0.5 sm:px-2 bg-slate-900 hover:bg-slate-800 active:bg-blue-600 active:text-white active:scale-95 text-white rounded-lg font-extrabold text-[18px] sm:text-[21px] leading-none shadow-[0_2px_6px_rgba(0,0,0,0.65)] transition-all duration-75 cursor-pointer flex items-center justify-center border border-slate-500 border-b-[3px] border-b-black`
      : `flex-1 min-w-0 ${keyHeightClass} px-0.5 sm:px-2 bg-white hover:bg-sky-50 active:bg-blue-600 active:text-white active:scale-95 text-slate-950 rounded-lg font-extrabold text-[18px] sm:text-[21px] leading-none shadow-[0_2px_6px_rgba(15,23,42,0.22)] transition-all duration-75 cursor-pointer flex items-center justify-center border border-slate-400 border-b-[3px] border-b-slate-500`;
    const symbolThreeRowKeyClass = isDark
      ? `w-full min-w-0 ${keyHeightClass} px-0.5 bg-slate-900 hover:bg-slate-800 active:bg-blue-600 active:text-white active:scale-95 text-white rounded-lg font-extrabold text-[16px] sm:text-[19px] leading-none shadow-[0_2px_6px_rgba(0,0,0,0.65)] transition-all duration-75 cursor-pointer flex items-center justify-center border border-slate-500 border-b-[3px] border-b-black`
      : `w-full min-w-0 ${keyHeightClass} px-0.5 bg-white hover:bg-sky-50 active:bg-blue-600 active:text-white active:scale-95 text-slate-950 rounded-lg font-extrabold text-[16px] sm:text-[19px] leading-none shadow-[0_2px_6px_rgba(15,23,42,0.22)] transition-all duration-75 cursor-pointer flex items-center justify-center border border-slate-400 border-b-[3px] border-b-slate-500`;

    const isFloating = keyboardLayoutMode === 'floating';
    const floatingDims = getEstimatedFloatingDims(isPredictionBarVisible, isTopBarHidden);
    const clampedFloating = clampFloatingPos(
      floatingPos.x,
      floatingPos.y,
      floatingDims.width,
      floatingDims.height,
      isTopBarHidden ? 28 : 8
    );

    // ثبات ارتفاع اللوحة المثبتة عند 6.75cm (أو 5.75cm عند إخفاء الشريط العلوي) كي لا تتعدى على صفحات A4
    const dockedStripHeight = isTopBarHidden
      ? 'min(5.75cm, calc(100dvh - 1.0cm - 32px))'
      : 'min(6.75cm, calc(100dvh - 1.0cm - 32px))';

    const effectiveCtrl = ctrlActive || isPhysicalModifierActive.ctrl;
    const effectiveAlt = altActive || isPhysicalModifierActive.alt;
    const effectiveShift = shiftActive || isPhysicalModifierActive.shift;
    const activeLayerHumanLabel =
      keyboardLayer === 'arabic'
        ? 'عربي'
        : keyboardLayer === 'letters'
        ? 'EN'
        : keyboardLayer === 'numbers'
        ? '123'
        : keyboardLayer === 'math'
        ? '∑'
        : keyboardLayer === 'shapes'
        ? '◆'
        : '؟!';

    return (
      <>
      <div
        dir="ltr"
        data-virtual-keyboard-strip="true"
        data-keyboard-layout-mode={keyboardLayoutMode}
        data-keyboard-topbar-hidden={isTopBarHidden ? 'true' : 'false'}
        data-keyboard-transparent-gaps={isTransparentGapsMode ? 'true' : 'false'}
        className={
          isTransparentGapsMode
            ? isFloating
              ? `fixed z-[65] flex flex-col select-none no-print overflow-visible bg-transparent border-0 shadow-none ${
                  isDraggingFloatingKeyboard ? 'ring-2 ring-sky-400/70 rounded-2xl' : ''
                }`
              : 'fixed left-0 right-0 z-[60] flex flex-col select-none no-print overflow-visible bg-transparent border-0 shadow-none transition-[height] duration-150'
            : isFloating
            ? `fixed z-[65] rounded-2xl border-2 backdrop-blur-xl flex flex-col select-none no-print overflow-visible ${
                isDraggingFloatingKeyboard ? 'shadow-[0_24px_60px_rgba(15,23,42,0.55)] ring-2 ring-sky-400/70' : 'shadow-[0_18px_48px_rgba(15,23,42,0.45)]'
              } ${
                isDark
                  ? 'bg-[#0f172a]/98 border-slate-500/80 text-slate-100'
                  : 'bg-gradient-to-b from-sky-50/98 via-slate-100/98 to-sky-100/98 border-sky-400/80 text-slate-900'
              }`
            : `fixed left-0 right-0 z-[60] backdrop-blur-md border-t flex flex-col select-none no-print overflow-visible transition-[height] duration-150 ${
                isDark
                  ? 'bg-[#0f172a]/98 border-slate-700 text-slate-100 shadow-2xl'
                  : 'bg-gradient-to-b from-sky-50/98 via-slate-100/98 to-sky-100/95 border-sky-200/90 text-slate-900 shadow-xl'
              }`
        }
        style={
          isFloating
            ? {
                left: `${clampedFloating.x}px`,
                top: `${clampedFloating.y}px`,
                width: `${floatingDims.width}px`,
                height: isClipboardPanelOpen ? `${floatingDims.height}px` : 'auto',
                maxWidth: 'calc(100vw - 16px)',
                maxHeight: 'calc(100dvh - 68px)',
                ...(isTransparentGapsMode ? { backgroundColor: 'transparent' } : {}),
              }
            : {
                height: dockedStripHeight,
                minHeight: dockedStripHeight,
                maxHeight: dockedStripHeight,
                bottom: `calc(1.0cm + ${effectiveKeyboardHeight}px)`,
                ...(isTransparentGapsMode ? { backgroundColor: 'transparent' } : {}),
              }
        }
        onMouseDown={(e) => e.preventDefault()}
      >
        {/* زر ومؤشر صغير غير معيق لإعادة إظهار الشريط العلوي عند إخفائه (لا يستهلك ارتفاعاً فوق صفوف الأحرف) */}
        {isTopBarHidden && (
          <div
            dir="rtl"
            data-keyboard-topbar-restore="true"
            className="absolute -top-[22px] right-2 z-30 flex items-center gap-1 select-none"
          >
            {isFloating && (
              <span
                data-keyboard-drag-grip="true"
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  floatingDragRef.current = {
                    active: true,
                    pointerId: e.pointerId,
                    startX: e.clientX,
                    startY: e.clientY,
                    originX: clampedFloating.x,
                    originY: clampedFloating.y,
                    width: floatingDims.width,
                    height: floatingDims.height,
                  };
                  setIsDraggingFloatingKeyboard(true);
                }}
                title="اسحب لتحريك لوحة المفاتيح العائمة"
                className={`h-[20px] px-1.5 rounded-t-lg border border-b-0 flex items-center gap-0.5 text-[9.5px] font-extrabold cursor-grab active:cursor-grabbing touch-none shadow-sm ${
                  isDark
                    ? 'bg-slate-900 border-slate-500 text-sky-300'
                    : 'bg-white border-slate-400 text-sky-800'
                }`}
              >
                <GripHorizontal className="w-3 h-3 shrink-0" />
              </span>
            )}
            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onClick={toggleTopBarHidden}
              aria-label="إظهار الشريط العلوي للكيبورد"
              title="إظهار الشريط العلوي للكيبورد (الصوت، TAB، الحافظة، التثبيت/التعويم)"
              className={`h-[20px] px-2 rounded-t-lg border border-b-0 flex items-center gap-1 text-[9.5px] font-extrabold transition cursor-pointer touch-manipulation shadow-sm ${
                isDark
                  ? 'bg-slate-900 hover:bg-slate-800 border-slate-500 text-sky-300'
                  : 'bg-white hover:bg-sky-50 border-slate-400 text-slate-900'
              }`}
            >
              <Eye className="w-3 h-3 shrink-0" />
              <span>الشريط</span>
            </button>
          </div>
        )}

        {/* شريط التحكم العلوي للوحة المفاتيح (يختفي بالكامل عند تفعيل الإخفاء دون حجز أي ارتفاع) */}
        {!isTopBarHidden && (
        <div
          dir="rtl"
          data-keyboard-drag-handle={isFloating ? 'true' : undefined}
          onMouseDown={(e) => e.preventDefault()}
          onPointerDown={(e) => {
            if (!isFloating) return;
            const targetEl = e.target as HTMLElement;
            if (targetEl.closest('button')) return;
            const scrollStrip = targetEl.closest('[data-keyboard-topbar-scroll="true"]') as HTMLElement | null;
            if (
              scrollStrip &&
              !targetEl.closest('[data-keyboard-drag-grip="true"]') &&
              scrollStrip.scrollWidth > scrollStrip.clientWidth + 2
            ) {
              return;
            }
            if (e.pointerType === 'mouse' && e.button !== 0) return;
            e.preventDefault();
            floatingDragRef.current = {
              active: true,
              pointerId: e.pointerId,
              startX: e.clientX,
              startY: e.clientY,
              originX: clampedFloating.x,
              originY: clampedFloating.y,
              width: floatingDims.width,
              height: floatingDims.height,
            };
            setIsDraggingFloatingKeyboard(true);
          }}
          className={`w-full h-[38px] min-h-[38px] px-2 flex items-center justify-between gap-2 shrink-0 ${
            isFloating ? 'touch-none cursor-grab active:cursor-grabbing' : ''
          } ${
            isTransparentGapsMode
              ? 'bg-transparent border-0'
              : isDark
              ? 'bg-slate-950/90 border-b border-slate-700/90 text-slate-100'
              : 'bg-white/95 border-b border-sky-200/95 text-slate-800'
          }`}
          style={isTransparentGapsMode ? { backgroundColor: 'transparent' } : undefined}
          title={isFloating ? 'اسحب هذا الشريط لتحريك لوحة المفاتيح العائمة' : 'شريط تحكم لوحة المفاتيح المخصصة'}
        >
          {/* يمين الشريط: مقبض السحب + اللغة + TAB + الحافظة + الصوت + وضع الفواصل الشفافة + مؤشرات الحالة */}
          <div
            data-keyboard-topbar-scroll="true"
            className="flex-1 min-w-0 flex items-center justify-start gap-1.5 overflow-x-auto scrollbar-none touch-pan-x py-0.5"
          >
            <span
              data-keyboard-drag-grip="true"
              className={`inline-flex items-center gap-1 px-1.5 h-[26px] rounded-md text-[10px] font-extrabold shrink-0 border shadow-xs ${
                isFloating
                  ? isDark
                    ? 'bg-sky-900 border-sky-500 text-sky-100'
                    : 'bg-sky-100 border-sky-400 text-sky-950'
                  : isDark
                  ? 'bg-slate-900 border-slate-500 text-slate-100'
                  : 'bg-white border-slate-400 text-slate-900'
              }`}
            >
              <GripHorizontal className="w-3.5 h-3.5 shrink-0" />
              <span>{isFloating ? 'عائمة' : 'مُثبّتة'}</span>
            </span>

            {/* زر تبديل اللغة EN/AR مباشرة إلى يمين زر TAB في اتجاه RTL */}
            <button
              type="button"
              tabIndex={-1}
              data-keyboard-lang-toggle="true"
              onMouseDown={(e) => e.preventDefault()}
              onPointerDown={(e) => {
                if (e.pointerType === 'mouse' && e.button !== 0) return;
                e.preventDefault();
                e.stopPropagation();
                setIsClipboardPanelOpen(false);
                cycleKeyboardLayer();
                requestAnimationFrame(() => refreshPredictionsRef.current(false));
              }}
              onClick={(e) => {
                if (e.detail !== 0) return;
                setIsClipboardPanelOpen(false);
                cycleKeyboardLayer();
                requestAnimationFrame(() => refreshPredictionsRef.current(false));
              }}
              aria-label="EN/AR"
              title="تبديل اللغة وتخطيط الحروف والتشكيل (عربي / EN / أرقام / رياضيات / رموز)"
              className={`h-[28px] min-w-[66px] px-2 rounded-md border flex items-center justify-center gap-1 text-[10.5px] font-black transition active:scale-95 cursor-pointer shrink-0 whitespace-nowrap touch-manipulation select-none shadow-xs ${
                isDark ? activeLayerMeta.badgeClassDark : activeLayerMeta.badgeClassLight
              }`}
            >
              <span>EN/AR</span>
              <span className="px-1 py-0.2 rounded bg-black/20 text-[9.5px] font-extrabold leading-tight">
                {activeLayerHumanLabel}
              </span>
            </button>

            {/* زر TAB يقع مباشرة إلى يسار زر EN/AR (أي EN/AR يمين TAB) */}
            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onPointerDown={(e) => {
                if (e.pointerType === 'mouse' && e.button !== 0) return;
                e.preventDefault();
                e.stopPropagation();
                handleVirtualTabClick();
              }}
              onClick={(e) => {
                if (e.detail !== 0) return;
                handleVirtualTabClick();
              }}
              aria-label="TAB"
              title={
                mode === 'excel'
                  ? shiftActive
                    ? 'الانتقال للخلية السابقة (Shift+Tab)'
                    : 'الانتقال للخلية التالية (Tab)'
                  : 'إدراج مسافة جدولة (Tab)'
              }
              className={`h-[28px] min-w-[44px] px-2 rounded-md border flex items-center justify-center text-[11px] font-extrabold transition active:scale-95 cursor-pointer shrink-0 whitespace-nowrap touch-manipulation select-none ${controlBtnBase}`}
            >
              TAB
            </button>

            {/* زر Caps Lock المختصر (CAPL) */}
            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onPointerDown={(e) => {
                if (e.pointerType === 'mouse' && e.button !== 0) return;
                e.preventDefault();
                e.stopPropagation();
                playKeyClickSound('modifier', isSoundEnabled);
                setIsCapsLock((prev) => !prev);
              }}
              onClick={(e) => {
                if (e.detail !== 0) return;
                playKeyClickSound('modifier', isSoundEnabled);
                setIsCapsLock((prev) => !prev);
              }}
              aria-label="Caps Lock"
              aria-pressed={isCapsLock}
              title="تبديل الأحرف الكبيرة (Caps Lock)"
              className={`h-[28px] min-w-[46px] px-2 rounded-md border flex items-center justify-center text-[11px] font-extrabold transition active:scale-95 cursor-pointer shrink-0 whitespace-nowrap touch-manipulation select-none ${
                isCapsLock
                  ? 'bg-indigo-600 text-white border-indigo-400 ring-2 ring-indigo-300/80 shadow-xs font-black'
                  : controlBtnBase
              }`}
            >
              CAPL
            </button>

            {/* أيقونة حافظة النسخ بجانب TAB والصوت */}
            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                playKeyClickSound('modifier', isSoundEnabled);
                setIsClipboardPanelOpen((prev) => {
                  const next = !prev;
                  if (next) hidePredictionBarNow();
                  return next;
                });
              }}
              aria-label="حافظة النسخ"
              aria-pressed={isClipboardPanelOpen}
              title="فتح حافظة النصوص المنسوخة للصق الفوري"
              className={`h-[28px] min-w-[34px] px-2 rounded-md border flex items-center justify-center gap-1 text-[10.5px] font-extrabold transition active:scale-95 cursor-pointer shrink-0 whitespace-nowrap touch-manipulation select-none ${
                isClipboardPanelOpen
                  ? 'bg-gradient-to-b from-amber-300 to-amber-400 text-slate-950 border-amber-500 ring-2 ring-amber-300 shadow-xs font-black'
                  : controlBtnBase
              }`}
            >
              <ClipboardList className="w-3.5 h-3.5 shrink-0" />
              <span className="hidden lg:inline">الحافظة</span>
              {clipboardItems.length > 0 && (
                <span
                  className={`px-1 rounded-full text-[9.5px] font-black leading-tight ${
                    isClipboardPanelOpen
                      ? 'bg-slate-900 text-amber-300'
                      : isDark
                      ? 'bg-sky-800 text-sky-100'
                      : 'bg-sky-100 text-sky-900'
                  }`}
                >
                  {clipboardItems.length}
                </span>
              )}
            </button>

            {/* أيقونة الصوت بجانب TAB والحافظة */}
            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onClick={toggleSoundEnabled}
              aria-label={isSoundEnabled ? 'كتم صوت المفاتيح' : 'تفعيل صوت المفاتيح'}
              title={isSoundEnabled ? 'كتم صوت المفاتيح' : 'تفعيل صوت المفاتيح'}
              className={`h-[28px] min-w-[34px] px-2 rounded-md border flex items-center justify-center gap-1 text-[10.5px] font-bold transition active:scale-95 cursor-pointer shrink-0 whitespace-nowrap touch-manipulation select-none shadow-xs ${
                isSoundEnabled
                  ? isDark
                    ? 'bg-emerald-900 border-emerald-500 text-emerald-100 hover:bg-emerald-800'
                    : 'bg-emerald-50 border-emerald-400 text-emerald-900 hover:bg-emerald-100'
                  : isDark
                  ? 'bg-slate-900 border-slate-500 text-slate-300 hover:bg-slate-800'
                  : 'bg-slate-100 border-slate-400 text-slate-700 hover:bg-slate-200'
              }`}
            >
              {isSoundEnabled ? <Volume2 className="w-3.5 h-3.5 shrink-0" /> : <VolumeX className="w-3.5 h-3.5 shrink-0" />}
              <span className="hidden lg:inline">{isSoundEnabled ? 'صوت' : 'مكتوم'}</span>
            </button>

            {/* زر التبديل السلس بين الفواصل الشفافة والوضع العادي */}
            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onClick={toggleTransparentGapsMode}
              aria-pressed={isTransparentGapsMode}
              aria-label="تبديل الفواصل الشفافة"
              title={isTransparentGapsMode ? 'التبديل إلى الخلفية العادية للكيبورد' : 'تفعيل الفواصل الشفافة مع أزرار عالية الوضوح'}
              className={`h-[28px] px-2 rounded-md border flex items-center justify-center gap-1 text-[10px] font-extrabold transition active:scale-95 cursor-pointer shrink-0 whitespace-nowrap touch-manipulation select-none shadow-xs ${
                isTransparentGapsMode
                  ? isDark
                    ? 'bg-sky-700 border-sky-400 text-white hover:bg-sky-600'
                    : 'bg-sky-600 border-sky-700 text-white hover:bg-sky-700'
                  : controlBtnBase
              }`}
            >
              <Layers className="w-3 h-3 shrink-0" />
              <span>{isTransparentGapsMode ? 'شفاف' : 'عادي'}</span>
            </button>

            {effectiveCtrl && (
              <span className="px-1.5 h-[22px] inline-flex items-center rounded bg-amber-500 text-slate-950 text-[9.5px] font-black shrink-0 shadow-2xs">
                CTRL
              </span>
            )}
            {effectiveAlt && (
              <span className="px-1.5 h-[22px] inline-flex items-center rounded bg-sky-500 text-slate-950 text-[9.5px] font-black shrink-0 shadow-2xs">
                ALT
              </span>
            )}
            {effectiveShift && (
              <span className="px-1.5 h-[22px] inline-flex items-center rounded bg-emerald-500 text-slate-950 text-[9.5px] font-black shrink-0 shadow-2xs">
                SHIFT
              </span>
            )}
          </div>

          {/* يسار الشريط: إخفاء الشريط العلوي + إعادة التمركز + تعويم/تثبيت + إغلاق */}
          <div className="flex items-center gap-1 shrink-0 pr-1.5">
            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onClick={toggleTopBarHidden}
              aria-label="إخفاء الشريط العلوي للكيبورد"
              title="إخفاء الشريط العلوي (الصوت، TAB، الحافظة) لتوفير المساحة"
              className={`h-[28px] px-2 rounded-md border flex items-center gap-1 text-[10px] font-bold transition cursor-pointer shrink-0 touch-manipulation shadow-xs ${controlBtnBase}`}
            >
              <EyeOff className="w-3.5 h-3.5 shrink-0" />
            </button>

            {isFloating && (
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onClick={resetFloatingPosition}
                title="إعادة تمركز لوحة المفاتيح العائمة"
                className={`h-[28px] px-2 rounded-md border flex items-center gap-1 text-[10.5px] font-bold transition cursor-pointer shrink-0 touch-manipulation shadow-xs ${
                  isDark
                    ? 'bg-slate-900 border-slate-500 text-sky-300 hover:bg-slate-800'
                    : 'bg-white border-sky-400 text-sky-900 hover:bg-sky-50'
                }`}
              >
                <RotateCcw className="w-3 h-3 shrink-0" />
                <span className="hidden sm:inline">توسط</span>
              </button>
            )}

            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onClick={toggleKeyboardLayoutMode}
              title={isFloating ? 'تثبيت لوحة المفاتيح في أسفل الشاشة' : 'تحويل إلى لوحة مفاتيح عائمة قابلة للسحب'}
              className={`h-[28px] px-2 rounded-md border flex items-center gap-1 text-[10.5px] font-extrabold transition cursor-pointer shrink-0 touch-manipulation shadow-xs ${
                isFloating
                  ? isDark
                    ? 'bg-indigo-600 border-indigo-400 text-white hover:bg-indigo-500'
                    : 'bg-indigo-600 border-indigo-700 text-white hover:bg-indigo-700'
                  : isDark
                  ? 'bg-slate-900 border-amber-500 text-amber-300 hover:bg-slate-800'
                  : 'bg-amber-50 border-amber-400 text-amber-950 hover:bg-amber-100'
              }`}
            >
              {isFloating ? <Minimize2 className="w-3 h-3 shrink-0" /> : <Move className="w-3 h-3 shrink-0" />}
              <span>{isFloating ? 'تثبيت' : 'تعويم'}</span>
            </button>

            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                playKeyClickSound('modifier', isSoundEnabled);
                handleToggleCustomKeyboard();
              }}
              title="إخفاء لوحة المفاتيح"
              className={`h-[28px] w-[28px] rounded-md border flex items-center justify-center transition cursor-pointer shrink-0 touch-manipulation shadow-xs ${
                isDark
                  ? 'bg-slate-900 border-rose-500 text-rose-300 hover:bg-rose-950'
                  : 'bg-rose-50 border-rose-300 text-rose-700 hover:bg-rose-100'
              }`}
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>
        )}

        {/* شريط التنبؤ بالكلمات والاقتراحات الفورية الخفيف دون تعدي على صفحة A4 */}
        {isPredictionBarVisible && (
          <div
            dir={predictionDir}
            data-keyboard-prediction-bar="true"
            className={`w-full flex items-center gap-1 px-1.5 shrink-0 ${
              isTransparentGapsMode
                ? 'bg-transparent border-0'
                : isDark
                ? 'bg-slate-900/95 border-b border-slate-700/90'
                : 'bg-gradient-to-b from-sky-50 via-sky-100/85 to-blue-100/75 border-b border-sky-200/90'
            }`}
            style={{
              height: '28px',
              minHeight: '28px',
              maxHeight: '28px',
              ...(isTransparentGapsMode ? { backgroundColor: 'transparent' } : {}),
            }}
          >
            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onPointerDown={(e) => {
                if (e.pointerType === 'mouse' && e.button !== 0) return;
                e.preventDefault();
                e.stopPropagation();
                hidePredictionBarNow(true);
              }}
              onClick={(e) => {
                if (e.detail !== 0) return;
                hidePredictionBarNow(true);
              }}
              title="تجاهل اقتراحات هذه الكلمة"
              className={`shrink-0 h-[21px] px-1.5 rounded-md border flex items-center gap-1 text-[10px] font-bold transition cursor-pointer shadow-xs touch-manipulation select-none ${
                isDark
                  ? 'bg-amber-900/90 border-amber-500 text-amber-100'
                  : 'bg-amber-100 border-amber-400 text-amber-950'
              }`}
              style={{ letterSpacing: '0px' }}
            >
              <Sparkles className="w-2.5 h-2.5 shrink-0" />
              <span className="whitespace-nowrap max-w-[78px] truncate">
                {activeTypingPrefix ? activeTypingPrefix : 'تنبؤ'}
              </span>
            </button>

            <div className="flex-1 min-w-0 flex items-center gap-1 overflow-x-auto scrollbar-none touch-pan-x">
              {typingSuggestions.length > 0 ? (
                typingSuggestions.map((s, idx) => {
                  const isTop = idx === 0;
                  const isFormula = s.source === 'formula';
                  return (
                    <React.Fragment key={`${s.text}-${idx}`}>
                      {idx > 0 && !isTransparentGapsMode && (
                        <span
                          aria-hidden="true"
                          className={`w-px h-3 shrink-0 ${isDark ? 'bg-slate-700' : 'bg-sky-300/70'}`}
                        />
                      )}
                      <button
                        type="button"
                        tabIndex={-1}
                        dir={isFormula ? 'ltr' : predictionDir}
                        onMouseDown={(e) => e.preventDefault()}
                        onPointerDown={(e) => {
                          if (e.pointerType === 'mouse' && e.button !== 0) return;
                          e.preventDefault();
                          e.stopPropagation();
                          applyPredictedSuggestion(s);
                        }}
                        onClick={(e) => {
                          if (e.detail !== 0) return;
                          applyPredictedSuggestion(s);
                        }}
                        style={{ letterSpacing: '0px', unicodeBidi: 'plaintext' }}
                        className={`shrink-0 h-[22px] px-2 rounded-md border text-[11.5px] leading-none flex items-center justify-center whitespace-nowrap transition-all duration-75 cursor-pointer active:scale-95 touch-manipulation select-none shadow-xs ${
                          isFormula
                            ? isDark
                              ? 'font-mono bg-emerald-950 border-emerald-500 text-emerald-100 font-bold'
                              : 'font-mono bg-emerald-50 border-emerald-400 hover:bg-emerald-100 text-emerald-950 font-bold'
                            : isTop
                            ? isDark
                              ? 'bg-amber-900 border-amber-400 text-amber-50 font-extrabold'
                              : 'bg-amber-100 border-amber-500 text-amber-950 font-extrabold'
                            : isDark
                            ? 'bg-slate-900 hover:bg-slate-800 border-slate-500 text-white font-semibold'
                            : 'bg-white hover:bg-sky-50 active:bg-blue-600 active:text-white border-slate-400 text-slate-950 font-semibold'
                        }`}
                      >
                        {s.displayText || s.text}
                      </button>
                    </React.Fragment>
                  );
                })
              ) : (
                <span
                  className={`text-[10.5px] px-2 py-0.5 rounded-md whitespace-nowrap ${
                    isTransparentGapsMode
                      ? isDark
                        ? 'bg-slate-900 border border-slate-600 text-slate-200'
                        : 'bg-white border border-slate-300 text-slate-700'
                      : isDark
                      ? 'text-slate-400'
                      : 'text-slate-500'
                  }`}
                >
                  اقتراحات تلقائية فورية...
                </span>
              )}
            </div>

            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onPointerDown={(e) => {
                if (e.pointerType === 'mouse' && e.button !== 0) return;
                e.preventDefault();
                e.stopPropagation();
                hidePredictionBarNow(true);
              }}
              onClick={(e) => {
                if (e.detail !== 0) return;
                hidePredictionBarNow(true);
              }}
              aria-label="إغلاق شريط التنبؤ"
              title="إغلاق شريط التنبؤ للسياق الحالي"
              className={`shrink-0 w-[21px] h-[21px] rounded-md border flex items-center justify-center transition cursor-pointer touch-manipulation select-none ${
                isDark
                  ? 'bg-slate-800 hover:bg-slate-700 border-slate-600 text-slate-300'
                  : 'bg-white/90 hover:bg-slate-100 border-slate-300 text-slate-600'
              }`}
            >
              <X className="w-3 h-3" />
            </button>
          </div>
        )}

        {isClipboardPanelOpen ? (
          <div
            dir="rtl"
            data-keyboard-clipboard-panel="true"
            className={`w-full flex-1 min-h-0 flex flex-col overflow-hidden ${
              isTransparentGapsMode ? 'rounded-2xl border shadow-2xl mx-auto' : ''
            } ${
              isDark
                ? 'bg-slate-900 border-slate-600 text-slate-100'
                : 'bg-white border-sky-300 text-slate-900'
            }`}
          >
            {/* شريط رأس حافظة النصوص المنسوخة */}
            <div
              className={`w-full flex items-center justify-between gap-2 px-2.5 h-[28px] shrink-0 border-b ${
                isDark ? 'border-slate-700/90 bg-slate-950/60' : 'border-sky-200/90 bg-white/75'
              }`}
            >
              <div className="flex items-center gap-1.5 min-w-0">
                <ClipboardList className={`w-3.5 h-3.5 shrink-0 ${isDark ? 'text-amber-400' : 'text-sky-600'}`} />
                <span className="text-[11px] font-extrabold truncate">حافظة النصوص المنسوخة</span>
                <span
                  className={`px-1.5 py-0.2 rounded-full text-[9.5px] font-black ${
                    isDark ? 'bg-slate-800 text-sky-300' : 'bg-sky-100 text-sky-800 border border-sky-200'
                  }`}
                >
                  {clipboardItems.length}
                </span>
              </div>

              <div className="flex items-center gap-1 shrink-0">
                <button
                  type="button"
                  tabIndex={-1}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => void syncFromSystemClipboard()}
                  title="جلب آخر نص منسوخ من النظام"
                  className={`h-[20px] px-2 rounded-md border flex items-center gap-1 text-[10px] font-bold transition cursor-pointer ${
                    isDark
                      ? 'bg-slate-800 hover:bg-slate-700 border-slate-600 text-sky-300'
                      : 'bg-[#eef3f9] hover:bg-sky-100 border-slate-300 text-sky-800'
                  }`}
                >
                  <RefreshCw className="w-2.5 h-2.5 shrink-0" />
                  <span>تحديث</span>
                </button>

                {clipboardItems.some((item) => !item.pinned) && (
                  <button
                    type="button"
                    tabIndex={-1}
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => setClipboardItems(clearUnpinnedClipboardHistory())}
                    title="مسح العناصر غير المثبّتة"
                    className={`h-[20px] px-2 rounded-md border flex items-center gap-1 text-[10px] font-bold transition cursor-pointer ${
                      isDark
                        ? 'bg-rose-950/70 hover:bg-rose-900 border-rose-800 text-rose-300'
                        : 'bg-rose-50 hover:bg-rose-100 border-rose-200 text-rose-700'
                    }`}
                  >
                    <Trash2 className="w-2.5 h-2.5 shrink-0" />
                    <span>مسح</span>
                  </button>
                )}

                <button
                  type="button"
                  tabIndex={-1}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => setIsClipboardPanelOpen(false)}
                  title="العودة إلى أزرار لوحة المفاتيح"
                  className={`h-[20px] px-2 rounded-md border flex items-center gap-1 text-[10px] font-bold transition cursor-pointer ${
                    isDark
                      ? 'bg-slate-800 hover:bg-slate-700 border-slate-600 text-slate-200'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                  }`}
                >
                  <X className="w-3 h-3 shrink-0" />
                  <span>المفاتيح</span>
                </button>
              </div>
            </div>

            {/* قائمة النصوص المنسوخة للصق الفوري */}
            <div className="flex-1 overflow-y-auto px-2 py-1">
              {clipboardItems.length > 0 ? (
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-1">
                  {clipboardItems.map((item) => (
                    <div
                      key={item.id}
                      className={`group flex items-center justify-between gap-1.5 px-2 py-1 rounded-lg border transition ${
                        item.pinned
                          ? isDark
                            ? 'bg-amber-950/35 border-amber-500/60'
                            : 'bg-gradient-to-l from-amber-50/90 to-white border-amber-300/90 shadow-2xs'
                          : isDark
                          ? 'bg-slate-800/90 hover:bg-slate-700/90 border-slate-700'
                          : 'bg-white hover:bg-sky-50 border-slate-300/80 shadow-2xs'
                      }`}
                    >
                      <button
                        type="button"
                        tabIndex={-1}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => handlePasteClipboardItem(item.text)}
                        title="اضغط للصق النص مباشرة عند موضع المؤشر"
                        className="flex-1 min-w-0 text-right cursor-pointer"
                      >
                        <div
                          dir="auto"
                          className={`text-[11px] font-semibold leading-tight truncate ${
                            isDark ? 'text-slate-100' : 'text-slate-800'
                          }`}
                        >
                          {item.text.replace(/\s+/g, ' ').trim()}
                        </div>
                        <div className={`text-[9px] mt-0.5 flex items-center gap-1.5 ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                          <span>{formatClipboardTimeAgo(item.createdAt)}</span>
                          {item.pinned && <span className="text-amber-600 dark:text-amber-400 font-bold">مثبّت</span>}
                        </div>
                      </button>

                      <div className="flex items-center gap-0.5 shrink-0">
                        <button
                          type="button"
                          tabIndex={-1}
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => setClipboardItems(togglePinClipboardItem(item.id))}
                          title={item.pinned ? 'إلغاء التثبيت' : 'تثبيت النص في الحافظة'}
                          className={`p-1 rounded transition cursor-pointer ${
                            item.pinned
                              ? 'text-amber-500 bg-amber-500/15'
                              : isDark
                              ? 'text-slate-400 hover:text-amber-300 hover:bg-slate-700'
                              : 'text-slate-400 hover:text-amber-600 hover:bg-amber-50'
                          }`}
                        >
                          <Pin className={`w-3 h-3 ${item.pinned ? 'fill-current' : ''}`} />
                        </button>
                        <button
                          type="button"
                          tabIndex={-1}
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => setClipboardItems(removeClipboardHistoryItem(item.id))}
                          title="حذف من الحافظة"
                          className={`p-1 rounded transition cursor-pointer ${
                            isDark
                              ? 'text-slate-400 hover:text-rose-300 hover:bg-rose-950/60'
                              : 'text-slate-400 hover:text-rose-600 hover:bg-rose-50'
                          }`}
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              ) : (
                <div className="h-full flex flex-col items-center justify-center gap-1 text-center py-1">
                  <span className={`text-[11px] font-bold ${isDark ? 'text-slate-400' : 'text-slate-600'}`}>
                    لا توجد نصوص منسوخة في الحافظة حتى الآن
                  </span>
                  <button
                    type="button"
                    tabIndex={-1}
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => void syncFromSystemClipboard()}
                    className={`px-2.5 py-0.5 rounded-md border text-[10px] font-bold cursor-pointer ${
                      isDark
                        ? 'bg-slate-800 border-slate-600 text-sky-300 hover:bg-slate-700'
                        : 'bg-white border-sky-300 text-sky-700 hover:bg-sky-50'
                    }`}
                  >
                    جلب النص المنسوخ من حافظة الجهاز
                  </button>
                </div>
              )}
            </div>
          </div>
        ) : (
          <>
          <div
            data-keyboard-rows-container="true"
            className={`w-full min-h-0 flex flex-col justify-evenly m-0 overscroll-contain bg-transparent ${
              isFloating ? 'flex-initial pt-[3px] pb-0 gap-[3px]' : 'flex-1 py-0.5 gap-[3px]'
            }`}
            style={{
              overflowY: 'hidden',
              overflowX: 'hidden',
              backgroundColor: 'transparent',
            }}
          >
            {threeRowLayerSpec.rows.map((rowSpec, rowIdx) => {
              const englishStaggerPadding =
                keyboardLayer === 'letters'
                  ? rowIdx === 1
                    ? 'px-4 sm:px-7'
                    : rowIdx === 2
                    ? 'px-8 sm:px-14'
                    : 'px-1'
                  : isTransparentGapsMode
                  ? 'px-1.5'
                  : 'px-1';
              return (
              <div
                key={`${keyboardLayer}-row-${rowIdx}`}
                dir={rowSpec.dir}
                className={
                  isLettersOrArabicLayer
                    ? `w-full flex items-center justify-center flex-nowrap shrink-0 m-0 ${
                        isFloating ? 'py-0' : 'py-0'
                      } ${isTransparentGapsMode ? 'gap-1 sm:gap-1.5' : 'gap-[3px] sm:gap-1'} ${englishStaggerPadding} bg-transparent`
                    : `w-full grid items-center shrink-0 m-0 ${
                        isFloating ? 'py-0' : 'py-0'
                      } ${isTransparentGapsMode ? 'gap-1 sm:gap-1.5 px-1.5' : 'gap-[3px] sm:gap-1 px-1'} bg-transparent`
                }
                style={{
                  ...(isLettersOrArabicLayer
                    ? {}
                    : { gridTemplateColumns: `repeat(${rowSpec.keys.length}, minmax(0, 1fr))` }),
                  boxSizing: 'border-box',
                  backgroundColor: 'transparent',
                }}
              >
                {rowSpec.keys.map((ch, idx) => {
                  const isTatweelKey = ch === '\u0640';
                  const displayChar =
                    keyboardLayer === 'letters'
                      ? (shiftActive || isCapsLock ? ch.toUpperCase() : ch.toLowerCase())
                      : ch;
                  const longPressVariants =
                    keyboardLayer === 'arabic' ? getArabicLongPressVariants(displayChar) : null;
                  const shortcutHint = effectiveCtrl
                    ? AndroidShortcutEngine.getShortcutHintForChar(displayChar)
                    : null;
                  const dualLangHint = getDualLanguageMirrorChar(keyboardLayer, ch);
                  return (
                    <button
                      key={`${keyboardLayer}-r${rowIdx}-${idx}-${ch}`}
                      type="button"
                      tabIndex={-1}
                      data-arabic-longpress-key={longPressVariants ? 'true' : undefined}
                      onMouseDown={(e) => e.preventDefault()}
                      onContextMenu={(e) => e.preventDefault()}
                      onPointerDown={(e) => {
                        if (e.pointerType === 'mouse' && e.button !== 0) return;
                        e.preventDefault();
                        e.stopPropagation();
                        if (!longPressVariants || effectiveCtrl) {
                          directPointerHandledRef.current = { pointerId: e.pointerId, at: performance.now() };
                          if (longPressPopup) setLongPressPopup(null);
                          handleVirtualKeyClick(displayChar);
                          return;
                        }
                        longPressTriggeredRef.current = false;
                        const rect = (e.currentTarget as HTMLButtonElement).getBoundingClientRect();
                        longPressPointerStartRef.current = {
                          x: e.clientX,
                          y: e.clientY,
                          pointerId: e.pointerId,
                          char: displayChar,
                        };
                        clearLongPressTimer();
                        longPressTimerRef.current = window.setTimeout(() => {
                          longPressTimerRef.current = null;
                          longPressTriggeredRef.current = true;
                          try {
                            navigator.vibrate?.(12);
                          } catch {}
                          setLongPressPopup({
                            baseChar: displayChar,
                            variants: longPressVariants,
                            anchorRect: {
                              left: rect.left,
                              top: rect.top,
                              width: rect.width,
                              height: rect.height,
                            },
                            activeIndex: null,
                          });
                        }, 340);
                      }}
                      onClick={(e) => {
                        if (longPressTriggeredRef.current) {
                          longPressTriggeredRef.current = false;
                          return;
                        }
                        const now = performance.now();
                        if (
                          e.detail !== 0 &&
                          ((arabicPointerHandledRef.current && now - arabicPointerHandledRef.current.at < 450) ||
                            (directPointerHandledRef.current && now - directPointerHandledRef.current.at < 450))
                        ) {
                          return;
                        }
                        if (longPressPopup) {
                          setLongPressPopup(null);
                        }
                        handleVirtualKeyClick(displayChar);
                      }}
                      aria-label={isTatweelKey ? 'تطويل الحرف' : undefined}
                      style={{ letterSpacing: '0px' }}
                      className={`${isLettersOrArabicLayer ? letterKeyButtonClass : symbolThreeRowKeyClass} select-none touch-manipulation ${
                        shortcutHint
                          ? 'ring-2 ring-amber-400 bg-amber-950 text-amber-200 border-amber-400 shadow-sm'
                          : ''
                      }`}
                      title={
                        shortcutHint
                          ? `اختصار: ${shortcutHint}`
                          : isTatweelKey
                          ? 'تطويل الحرف (اضغط مطولاً للتشكيل المنفرد)'
                          : longPressVariants
                          ? 'اضغط مطولاً لإظهار التشكيل'
                          : undefined
                      }
                    >
                      <div className="relative flex flex-col items-center justify-center w-full h-full">
                        {longPressVariants && !shortcutHint && (
                          <span
                            className={`hidden sm:block absolute top-1 left-1 w-1 h-1 rounded-full ${
                              isDark ? 'bg-slate-400' : 'bg-slate-400'
                            }`}
                          />
                        )}
                        {dualLangHint && !shortcutHint && !isTatweelKey && (
                          <span
                            aria-hidden="true"
                            data-dual-lang-hint={dualLangHint}
                            className={`hidden sm:inline absolute top-[2px] right-[3px] text-[9px] font-bold leading-none pointer-events-none select-none ${
                              isDark ? 'text-slate-400/85' : 'text-slate-500/90'
                            }`}
                          >
                            {dualLangHint}
                          </span>
                        )}
                        {isTatweelKey ? (
                          <div className="flex flex-col items-center justify-center leading-none">
                            <span className="text-[17px] sm:text-[20px] font-extrabold leading-none inline-block scale-x-125">
                              ـ
                            </span>
                            <span className="text-[7.5px] sm:text-[8.5px] font-bold opacity-80 leading-none mt-0.5">
                              تطويل
                            </span>
                          </div>
                        ) : (
                          <span
                            style={{ letterSpacing: '0px' }}
                            className={`${isLettersOrArabicLayer ? 'text-[18px] sm:text-[21px]' : 'text-[15px] sm:text-[19px]'} font-extrabold leading-none`}
                          >
                            {displayChar}
                          </span>
                        )}
                        {shortcutHint && (
                          <span className="absolute top-0.5 px-1 bg-amber-500 text-slate-950 text-[8px] font-black rounded-full leading-none scale-90 whitespace-nowrap shadow-xs select-none">
                            {shortcutHint.split(' ')[0]}
                          </span>
                        )}
                      </div>
                    </button>
                  );
                })}
              </div>
              );
            })}

          </div>

            {/* الشريط السفلي للكيبورد من اليسار إلى اليمين: [SHIFT] ← [ENTER] ← [مسافة / SPACE] ← [ALT] ← [CTRL] ← [DELETE] */}
            <div
              dir="ltr"
              data-keyboard-bottom-bar="true"
              className={`w-full flex items-center justify-between flex-nowrap ${
                isFloating
                  ? `h-[46px] min-h-[46px] pt-[3px] pb-[3px] bg-transparent border-0 ${
                      isTransparentGapsMode ? 'gap-1.5 px-1.5' : 'gap-1 px-1.5'
                    }`
                  : `h-[48px] min-h-[48px] py-1 ${
                      isTransparentGapsMode
                        ? 'gap-1.5 px-1.5 bg-transparent border-0'
                        : isDark
                        ? 'gap-1 sm:gap-1.5 px-1.5 sm:px-2 border-t border-slate-700/80 bg-slate-950/45'
                        : 'gap-1 sm:gap-1.5 px-1.5 sm:px-2 border-t border-sky-200/90 bg-white/55'
                    }`
              } shrink-0 overflow-hidden`}
              style={{
                boxSizing: 'border-box',
                ...(isTransparentGapsMode || isFloating ? { backgroundColor: 'transparent' } : {}),
              }}
            >
              {/* 1- SHIFT */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  playKeyClickSound('modifier', isSoundEnabled);
                  setShiftActive((prev) => !prev);
                }}
                onClick={(e) => {
                  if (e.detail !== 0) return;
                  playKeyClickSound('modifier', isSoundEnabled);
                  setShiftActive((prev) => !prev);
                }}
                aria-pressed={effectiveShift}
                aria-label="SHIFT"
                className={`min-w-[46px] sm:min-w-[66px] flex items-center justify-center whitespace-nowrap px-1.5 sm:px-2.5 h-full rounded-lg font-extrabold text-[11px] sm:text-[12.5px] transition-all duration-75 active:scale-95 cursor-pointer shrink-0 border touch-manipulation select-none ${
                  effectiveShift
                    ? 'bg-emerald-500 text-slate-950 border-emerald-300 ring-2 ring-emerald-300/80 shadow-md font-black'
                    : controlBtnBase
                }`}
              >
                SHIFT
              </button>

              {/* 2- ENTER */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  handleVirtualEnterClick();
                }}
                onClick={(e) => {
                  if (e.detail !== 0) return;
                  handleVirtualEnterClick();
                }}
                aria-label="ENTER"
                title={
                  mode === 'excel'
                    ? altActive
                      ? 'سطر جديد داخل الخلية (Alt+Enter)'
                      : shiftActive
                      ? 'الانتقال للصف الأعلى (Shift+Enter)'
                      : 'الانتقال للصف الأسفل (Enter)'
                    : effectiveCtrl
                    ? 'إدراج فاصل صفحات جديد (Ctrl+Enter)'
                    : effectiveShift
                    ? 'فاصل أسطر مرن (Shift+Enter)'
                    : 'فقرة جديدة (Enter)'
                }
                className={`min-w-[58px] sm:min-w-[82px] flex items-center justify-center gap-1 whitespace-nowrap px-2 sm:px-3 h-full border rounded-lg font-extrabold text-[11px] sm:text-[12.5px] transition-all duration-75 cursor-pointer shrink-0 active:scale-95 touch-manipulation select-none ${
                  effectiveCtrl && mode === 'word'
                    ? 'bg-amber-500 hover:bg-amber-600 active:bg-amber-700 text-slate-950 border-amber-400 font-black shadow-sm'
                    : 'bg-blue-600 hover:bg-blue-700 active:bg-blue-800 text-white border-blue-500 border-b-2 border-b-blue-900 shadow-sm'
                }`}
              >
                <CornerDownLeft className="w-3.5 h-3.5 sm:w-4 sm:h-4 shrink-0" />
                <span>
                  {effectiveCtrl && mode === 'word'
                    ? 'فاصل'
                    : effectiveShift && mode === 'word'
                    ? 'مرن'
                    : 'ENTER'}
                </span>
              </button>

              {/* 3- مسافة / SPACE (الأعرض والأسهل للمس) */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  handleInsertSpace(e);
                }}
                onClick={(e) => {
                  if (e.detail !== 0) return;
                  handleInsertSpace(e);
                }}
                aria-label="مسافة"
                title="إدراج مسافة (Space)"
                className={`flex-1 min-w-[88px] sm:min-w-[156px] px-3 sm:px-5 h-full flex items-center justify-center whitespace-nowrap cursor-pointer rounded-lg text-[12.5px] sm:text-[13.5px] font-extrabold border transition-all duration-75 active:scale-95 touch-manipulation select-none shadow-xs ${
                  isDark
                    ? 'bg-slate-700 hover:bg-slate-600 active:bg-slate-500 text-white border-slate-500 border-b-2 border-b-black'
                    : 'bg-white hover:bg-sky-50 active:bg-slate-200 text-slate-900 border-slate-300 border-b-2 border-b-slate-400'
                }`}
              >
                مسافة ␣
              </button>

              {/* 4- ALT */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  playKeyClickSound('modifier', isSoundEnabled);
                  setAltActive((prev) => !prev);
                }}
                onClick={(e) => {
                  if (e.detail !== 0) return;
                  playKeyClickSound('modifier', isSoundEnabled);
                  setAltActive((prev) => !prev);
                }}
                aria-pressed={effectiveAlt}
                aria-label="ALT"
                className={`min-w-[40px] sm:min-w-[56px] flex items-center justify-center whitespace-nowrap px-1.5 sm:px-2.5 h-full rounded-lg font-extrabold text-[11px] sm:text-[12.5px] transition-all duration-75 active:scale-95 cursor-pointer shrink-0 border touch-manipulation select-none ${
                  effectiveAlt
                    ? 'bg-sky-500 text-slate-950 border-sky-300 ring-2 ring-sky-300/80 shadow-md font-black'
                    : controlBtnBase
                }`}
              >
                ALT
              </button>

              {/* 5- CTRL */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  playKeyClickSound('modifier', isSoundEnabled);
                  setCtrlActive((prev) => !prev);
                }}
                onClick={(e) => {
                  if (e.detail !== 0) return;
                  playKeyClickSound('modifier', isSoundEnabled);
                  setCtrlActive((prev) => !prev);
                }}
                aria-pressed={effectiveCtrl}
                aria-label="CTRL"
                className={`min-w-[44px] sm:min-w-[62px] flex items-center justify-center whitespace-nowrap px-1.5 sm:px-2.5 h-full rounded-lg font-extrabold text-[11px] sm:text-[12.5px] transition-all duration-75 active:scale-95 cursor-pointer shrink-0 border touch-manipulation select-none ${
                  effectiveCtrl
                    ? 'bg-amber-500 text-slate-950 border-amber-300 ring-2 ring-amber-300/80 shadow-md font-black'
                    : controlBtnBase
                }`}
              >
                CTRL
              </button>

              {/* 6- DELETE (دعم الضغط المفرد والضغط المطوّل المستمر السلس مع حفظ نقطة تراجع واحدة) */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  startDeleteHold();
                }}
                onPointerUp={() => stopDeleteHold()}
                onPointerCancel={() => stopDeleteHold()}
                onPointerLeave={() => stopDeleteHold()}
                onClick={(e) => {
                  if (e.detail !== 0) return;
                  handleVirtualDeleteClick({ fromRepeat: false });
                }}
                aria-label="DELETE"
                title={
                  mode === 'excel'
                    ? `مسح محتوى الخلية أو النطاق المحدد (${selectedCell || 'الخلية النشطة'})`
                    : effectiveCtrl
                    ? 'حذف الكلمة السابقة بالكامل (Ctrl+Backspace)'
                    : hasActiveSelection
                    ? 'حذف النص أو النطاق المحدد بالكامل'
                    : 'حذف الحرف السابق أو الحذف المستمر بالضغط المطوّل'
                }
                className={`min-w-[64px] sm:min-w-[84px] flex items-center justify-center gap-1 whitespace-nowrap px-1.5 sm:px-2.5 h-full rounded-lg text-[11px] sm:text-[12.5px] transition-all duration-75 cursor-pointer shrink-0 border active:scale-95 touch-manipulation select-none shadow-xs ${
                  (mode === 'excel' ? Boolean(selectedCell) : hasActiveSelection)
                    ? 'bg-rose-600 hover:bg-rose-700 text-white border-rose-400 font-black shadow-md ring-2 ring-rose-400'
                    : isDark
                    ? 'bg-rose-950 hover:bg-rose-900 active:bg-rose-800 text-rose-100 border-rose-700 border-b-[3px] border-b-black font-bold'
                    : 'bg-rose-100 hover:bg-rose-200 active:bg-rose-300 text-rose-900 border-rose-400 border-b-[3px] border-b-rose-500 font-bold'
                }`}
              >
                <Delete className="w-3.5 h-3.5 sm:w-4 sm:h-4 shrink-0" />
                <span>
                  {effectiveCtrl && mode === 'word' ? 'حذف كلمة' : 'DELETE'}
                </span>
              </button>
            </div>
          </>
        )}
      </div>
      {longPressPopup && (() => {
        const vw = typeof window !== 'undefined' ? window.innerWidth : 360;
        const vh = typeof window !== 'undefined' ? window.innerHeight : 740;
        const maxPopupWidth = Math.max(200, vw - 16);
        const estimatedWidth = Math.min(maxPopupWidth, Math.min(340, longPressPopup.variants.length * 38 + 18));
        const anchorCenterX = longPressPopup.anchorRect.left + longPressPopup.anchorRect.width / 2;
        const clampedLeft = Math.max(8, Math.min(vw - estimatedWidth - 8, anchorCenterX - estimatedWidth / 2));
        const bottomOffset = Math.max(68, vh - longPressPopup.anchorRect.top + 8);
        return (
          <div
            dir="rtl"
            data-diacritic-popup="true"
            onMouseDown={(e) => e.preventDefault()}
            onContextMenu={(e) => e.preventDefault()}
            className={`fixed z-[95] flex flex-wrap items-center justify-center gap-1 p-1.5 rounded-xl border shadow-2xl select-none no-print ${
              isDark
                ? 'bg-slate-900/98 border-slate-600 text-slate-100'
                : 'bg-white/98 border-sky-300 text-slate-900'
            }`}
            style={{
              bottom: `${bottomOffset}px`,
              left: `${clampedLeft}px`,
              maxWidth: `${maxPopupWidth}px`,
            }}
          >
            {longPressPopup.variants.map((variant, vIdx) => {
              const isStandaloneDiacritic = /^[\u064B-\u0652]$/.test(variant);
              const variantLabel = isStandaloneDiacritic ? `\u0640${variant}` : variant;
              const isActive = longPressPopup.activeIndex === vIdx;
              return (
                <button
                  key={`lp-${vIdx}-${variant}`}
                  type="button"
                  tabIndex={-1}
                  data-diacritic-idx={vIdx}
                  onMouseDown={(e) => e.preventDefault()}
                  onPointerDown={(e) => {
                    if (e.pointerType === 'mouse' && e.button !== 0) return;
                    e.preventDefault();
                    e.stopPropagation();
                    directPointerHandledRef.current = { pointerId: e.pointerId, at: performance.now() };
                    setLongPressPopup(null);
                    handleVirtualKeyClick(variant);
                  }}
                  onClick={(e) => {
                    if (e.detail !== 0) return;
                    e.preventDefault();
                    e.stopPropagation();
                    setLongPressPopup(null);
                    handleVirtualKeyClick(variant);
                  }}
                  style={{ letterSpacing: '0px' }}
                  className={`min-w-[36px] h-[42px] px-1.5 rounded-lg font-extrabold text-[19px] leading-none flex items-center justify-center cursor-pointer select-none touch-manipulation transition-transform duration-75 border ${
                    isActive
                      ? 'bg-blue-600 text-white border-blue-400 scale-110 shadow-md'
                      : isDark
                      ? 'bg-slate-800 hover:bg-blue-600 text-slate-100 border-slate-600'
                      : 'bg-sky-50 hover:bg-blue-600 hover:text-white text-slate-900 border-sky-200'
                  }`}
                >
                  {variantLabel}
                </button>
              );
            })}
          </div>
        );
      })()}
      </>
    );
  };

  const isShortcutsModeActive =
    ctrlActive ||
    altActive ||
    shiftActive ||
    isPhysicalModifierActive.ctrl ||
    isPhysicalModifierActive.alt ||
    isShortcutsDeckExpanded;

  const renderShortcutsModeDeck = () => {
    if (!isShortcutsModeActive) return null;

    const keyboardStripOffset =
      showKeyboardTab && keyboardLayoutMode === 'docked'
        ? isTopBarHidden
          ? 'min(5.75cm, calc(100dvh - 1.0cm - 32px))'
          : 'min(6.75cm, calc(100dvh - 1.0cm - 32px))'
        : '0cm';

    return (
      <div
        dir="rtl"
        style={{ bottom: `calc(1.0cm + ${keyboardStripOffset} + ${effectiveKeyboardHeight}px)` }}
        className="fixed left-0 right-0 z-[55] bg-slate-900/98 backdrop-blur-md border-t border-b border-amber-500/60 shadow-2xl px-2.5 py-1.5 flex items-center justify-between gap-2 overflow-x-auto scrollbar-none select-none no-print transition-all duration-150 animate-in fade-in slide-in-from-bottom-2"
      >
        {/* مؤشر حالة الوضع النشط */}
        <div className="flex items-center gap-1.5 shrink-0">
          <div className="flex items-center gap-1.5 px-2 py-0.5 rounded-md bg-amber-500/20 border border-amber-500/50 text-amber-300 font-bold text-[10.5px]">
            <Zap className="w-3.5 h-3.5 text-amber-400 animate-pulse shrink-0" />
            <span className="hidden sm:inline">وضع الاختصارات:</span>
            <div className="flex items-center gap-1" dir="ltr">
              {(ctrlActive || isPhysicalModifierActive.ctrl) && (
                <span className="px-1.5 py-0.2 rounded bg-amber-500 text-slate-950 font-black text-[9.5px] shadow-xs">
                  CTRL {isPhysicalModifierActive.ctrl && '⌨'}
                </span>
              )}
              {(altActive || isPhysicalModifierActive.alt) && (
                <span className="px-1.5 py-0.2 rounded bg-sky-500 text-slate-950 font-black text-[9.5px] shadow-xs">
                  ALT {isPhysicalModifierActive.alt && '⌨'}
                </span>
              )}
              {(shiftActive || isPhysicalModifierActive.shift) && (
                <span className="px-1.5 py-0.2 rounded bg-emerald-500 text-slate-950 font-black text-[9.5px] shadow-xs">
                  SHIFT
                </span>
              )}
            </div>
          </div>

          {/* زر تثبيت الوضع (Sticky Mode) */}
          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => setIsStickyMode((prev) => !prev)}
            className={`flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold border transition cursor-pointer shrink-0 ${
              isStickyMode
                ? 'bg-amber-500 text-slate-950 border-amber-300 shadow-sm font-black'
                : 'bg-slate-800 text-slate-300 hover:bg-slate-700 border-slate-600'
            }`}
            title="تثبيت وضع الاختصارات لتنفيذ أكثر من اختصار متتالي دون إغلاق الوضع تلقائياً"
          >
            <Pin className={`w-3 h-3 ${isStickyMode ? 'rotate-45' : ''}`} />
            <span>{isStickyMode ? 'مثبّت 📌' : 'تثبيت'}</span>
          </button>
        </div>

        {/* أزرار الإجراءات السريعة الفورية */}
        <div className="flex items-center gap-1 shrink-0 overflow-x-auto">
          {mode === 'word' ? (
            <>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('undo')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-amber-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="تراجع (Ctrl + Z)"
              >
                <Undo className="w-3 h-3 text-amber-400" />
                <span>تراجع</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('redo')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-amber-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="إعادة (Ctrl + Y)"
              >
                <Redo className="w-3 h-3 text-amber-400" />
                <span>إعادة</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('save')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-emerald-950/80 hover:bg-emerald-900 text-emerald-300 border border-emerald-600 transition cursor-pointer shrink-0"
                title="حفظ المستند (Ctrl + S)"
              >
                <Save className="w-3 h-3 text-emerald-400" />
                <span>حفظ</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('copy')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-sky-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="نسخ (Ctrl + C)"
              >
                <Copy className="w-3 h-3 text-sky-400" />
                <span>نسخ</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('paste')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-sky-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="لصق (Ctrl + V)"
              >
                <Clipboard className="w-3 h-3 text-sky-400" />
                <span>لصق</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('cut')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-rose-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="قص (Ctrl + X)"
              >
                <Scissors className="w-3 h-3 text-rose-400" />
                <span>قص</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('selectAll')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-purple-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="تحديد الكل (Ctrl + A)"
              >
                <Maximize2 className="w-3 h-3 text-purple-400" />
                <span>الكل</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('bold')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-black bg-slate-800 hover:bg-slate-700 text-indigo-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="عريض (Ctrl + B)"
              >
                <Bold className="w-3 h-3 text-indigo-400" />
                <span>عريض</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('italic')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-indigo-300 border border-slate-600 transition cursor-pointer shrink-0 italic"
                title="مائل (Ctrl + I)"
              >
                <Italic className="w-3 h-3 text-indigo-400" />
                <span>مائل</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('underline')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-indigo-300 border border-slate-600 transition cursor-pointer shrink-0 underline"
                title="تسطير (Ctrl + U)"
              >
                <Underline className="w-3 h-3 text-indigo-400" />
                <span>تسطير</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('pageBreak')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-teal-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="فاصل صفحات فوري (Ctrl + Enter)"
              >
                <FileText className="w-3 h-3 text-teal-400" />
                <span>فاصل صفحات</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('print')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-slate-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="طباعة ومعاينة (Ctrl + P)"
              >
                <Printer className="w-3 h-3" />
                <span>طباعة</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('find')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-slate-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="بحث في المستند (Ctrl + F)"
              >
                <Search className="w-3 h-3" />
                <span>بحث</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={(e) => {
                  const rect = e.currentTarget.getBoundingClientRect();
                  setBottomShapesCoords({
                    bottom: Math.max(44, window.innerHeight - rect.top + 8),
                    right: Math.max(8, Math.min(window.innerWidth - 390, window.innerWidth - rect.right)),
                  });
                  if (!showBottomShapesMenu) {
                    onBeforeOpenShapes?.();
                  }
                  setShowBottomShapesMenu((prev) => !prev);
                }}
                className={`flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold border transition cursor-pointer shrink-0 ${
                  showBottomShapesMenu
                    ? 'bg-indigo-600 text-white border-indigo-400'
                    : 'bg-slate-800 hover:bg-slate-700 text-indigo-300 border-slate-600'
                }`}
                title="إدراج أشكال وإطارات ومربعات نص"
              >
                <Shapes className="w-3 h-3 text-indigo-400" />
                <span>أشكال</span>
              </button>
              {showBottomShapesMenu && (
                <ShapeGalleryPanel
                  style={{ bottom: `${bottomShapesCoords.bottom}px`, right: `${bottomShapesCoords.right}px` }}
                  onSelectShape={(shapeHtml, item) => {
                    onInsertShapeHtml?.(shapeHtml, item);
                    setShowBottomShapesMenu(false);
                  }}
                  onClose={() => setShowBottomShapesMenu(false)}
                />
              )}
            </>
          ) : (
            <>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('excelAutoSum')}
                className="flex items-center gap-1 px-2.5 h-[24px] rounded text-[10px] font-bold bg-emerald-900/90 hover:bg-emerald-800 text-emerald-200 border border-emerald-500 transition cursor-pointer shrink-0"
                title="دالة الجمع التلقائي (Alt + =)"
              >
                <Sigma className="w-3.5 h-3.5 text-emerald-400" />
                <span>AutoSum</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('undo')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-amber-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="تراجع (Ctrl + Z)"
              >
                <Undo className="w-3 h-3 text-amber-400" />
                <span>تراجع</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('redo')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-amber-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="إعادة (Ctrl + Y)"
              >
                <Redo className="w-3 h-3 text-amber-400" />
                <span>إعادة</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('save')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-emerald-950/80 hover:bg-emerald-900 text-emerald-300 border border-emerald-600 transition cursor-pointer shrink-0"
                title="حفظ المصنف (Ctrl + S)"
              >
                <Save className="w-3 h-3 text-emerald-400" />
                <span>حفظ</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('copy')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-sky-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="نسخ (Ctrl + C)"
              >
                <Copy className="w-3 h-3 text-sky-400" />
                <span>نسخ</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('paste')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-sky-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="لصق (Ctrl + V)"
              >
                <Clipboard className="w-3 h-3 text-sky-400" />
                <span>لصق</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('clearCell')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-rose-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="مسح محتوى الخلية (Delete)"
              >
                <Trash2 className="w-3 h-3 text-rose-400" />
                <span>مسح</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('excelFormatCells')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-indigo-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="تنسيق الخلايا والأرقام (Ctrl + 1)"
              >
                <Table className="w-3 h-3 text-indigo-400" />
                <span>تنسيق الخلايا</span>
              </button>
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => triggerShortcutAction('excelNewLineInCell')}
                className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-teal-300 border border-slate-600 transition cursor-pointer shrink-0"
                title="سطر جديد داخل الخلية (Alt + Enter)"
              >
                <CornerDownLeft className="w-3 h-3 text-teal-400" />
                <span>سطر جديد</span>
              </button>
            </>
          )}
        </div>

        {/* أدوات الإغلاق ودليل الاختصارات */}
        <div className="flex items-center gap-1 shrink-0">
          {onToggleKeyboard && (
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={onToggleKeyboard}
              className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-teal-300 border border-slate-600 transition cursor-pointer shrink-0"
              title="دليل واختصارات لوحة المفاتيح الكامل (F1)"
            >
              <HelpCircle className="w-3 h-3" />
              <span className="hidden sm:inline">الدليل</span>
            </button>
          )}
          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => {
              setCtrlActive(false);
              setAltActive(false);
              setShiftActive(false);
              setIsShortcutsDeckExpanded(false);
            }}
            className="p-1 rounded hover:bg-rose-950/80 text-slate-400 hover:text-rose-300 transition cursor-pointer shrink-0 border border-transparent hover:border-rose-800"
            title="إلغاء وضع الاختصارات والخروج (Esc)"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>
    );
  };

  // الوضع المضغوط عند إخفاء الأشرطة: يبقي زر إظهار الأشرطة ومفتاح لوحة المفاتيح ومفتاح كيبورد النظام عند الحاجة بارتفاع 1.0cm
  if (isBarsHidden) {
    return (
      <>
        {renderShortcutsModeDeck()}
        {executedShortcutToast && (
          <div
            dir="rtl"
            className="fixed top-14 left-1/2 -translate-x-1/2 z-[160] px-4 py-2 bg-slate-900/95 text-white border border-amber-400/90 rounded-full shadow-2xl flex items-center gap-2 text-xs font-bold animate-in fade-in zoom-in-95 pointer-events-none select-none backdrop-blur-sm"
          >
            <span className="w-2 h-2 rounded-full bg-emerald-400 animate-ping" />
            <span>تم تنفيذ الاختصار:</span>
            <span className="text-amber-300">{executedShortcutToast.label}</span>
            <Check className="w-3.5 h-3.5 text-emerald-400" />
          </div>
        )}
        <div
          id="unified-status-bar"
          ref={scrollContainerRef}
          dir="rtl"
          style={{
            height: '1.0cm',
            minHeight: '1.0cm',
            maxHeight: '1.0cm',
            bottom: `${effectiveKeyboardHeight}px`,
          }}
          onMouseDown={handleMouseDown}
          onMouseMove={handleMouseMove}
          onMouseUp={handleMouseUp}
          onMouseLeave={handleMouseUp}
          className="bottom-ribbon-container fixed left-0 right-0 z-50 bg-gradient-to-r from-sky-50 via-blue-50 to-sky-100 dark:from-slate-900 dark:via-blue-950 dark:to-slate-900 text-slate-800 dark:text-slate-100 border-t border-sky-200 dark:border-sky-900 border-b-2 border-b-sky-600 rounded-t-2xl flex items-center justify-between flex-nowrap overflow-x-auto scrollbar-none px-3.5 gap-2 select-none shadow-2xl touch-pan-x transition-colors duration-150 no-print"
        >
          <div className="flex items-center gap-1.5 shrink-0">
            {onToggleBarsHidden && (
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={onToggleBarsHidden}
                className="flex items-center gap-1 px-2.5 h-[26px] rounded bg-amber-500 hover:bg-amber-400 text-slate-950 font-black text-[11px] shadow transition-colors duration-100 active:scale-95 cursor-pointer shrink-0 whitespace-nowrap"
                title="إظهار شريط التبويبات والأدوات السفلية وإخفاء لوحات المفاتيح"
              >
                <ChevronUp className="w-3.5 h-3.5" />
                <span>إظهار الأشرطة</span>
              </button>
            )}
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={handleToggleCustomKeyboard}
              className={`flex items-center gap-1 px-2.5 h-[26px] rounded text-[10.5px] font-bold border transition-colors duration-100 cursor-pointer shrink-0 whitespace-nowrap ${
                showKeyboardTab
                  ? 'bg-indigo-600 text-white border-indigo-400 shadow-md'
                  : 'bg-slate-800 hover:bg-slate-700 text-indigo-300 border-slate-600'
              }`}
              title={
                showKeyboardTab
                  ? 'إغلاق الكيبورد الملحق واستعادة لوحة النظام/الأشرطة'
                  : 'تفعيل الكيبورد الملحق وإخفاء لوحة مفاتيح أندرويد الافتراضية'
              }
            >
              <Keyboard className="w-3.5 h-3.5 text-indigo-300" />
              <span>لوحة المفاتيح</span>
            </button>
            {onActivateSystemKeyboard && activeInputSurface !== 'system_keyboard' && (
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onActivateSystemKeyboard()}
                className="flex items-center gap-1 px-2 h-[26px] rounded text-[10px] font-bold border bg-slate-800 hover:bg-slate-700 text-emerald-300 border-slate-600 transition-colors duration-100 cursor-pointer shrink-0 whitespace-nowrap"
                title="التبديل المباشر إلى لوحة مفاتيح أندرويد الافتراضية"
              >
                <Smartphone className="w-3 h-3 text-emerald-400" />
                <span>لوحة النظام</span>
              </button>
            )}
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {mode === 'excel' && selectedCell && (
              <span className="px-2 h-[24px] inline-flex items-center rounded bg-emerald-950/90 border border-emerald-700 text-[10.5px] font-mono font-bold text-emerald-300 shrink-0">
                {selectedCell}
              </span>
            )}
            <span className="flex items-center gap-1 px-2 h-[24px] rounded bg-slate-800 border border-slate-600 text-[10px] font-bold text-slate-300 whitespace-nowrap shrink-0">
              {mode === 'word' ? <FileText className="w-3 h-3 text-sky-400" /> : <Table className="w-3 h-3 text-emerald-400" />}
              <span>{mode === 'word' ? 'Word' : 'Excel'}</span>
            </span>
          </div>
        </div>
        {renderCustomKeyboardStrip()}
      </>
    );
  }

  const hasRightSection = Boolean(onToggleBarsHidden) || (mode === 'excel' && sheets && sheets.length > 0);

  return (
    <>
      {renderShortcutsModeDeck()}
      {executedShortcutToast && (
        <div
          dir="rtl"
          className="fixed top-14 left-1/2 -translate-x-1/2 z-[160] px-4 py-2 bg-slate-900/95 text-white border border-amber-400/90 rounded-full shadow-2xl flex items-center gap-2 text-xs font-bold animate-in fade-in zoom-in-95 pointer-events-none select-none backdrop-blur-sm"
        >
          <span className="w-2 h-2 rounded-full bg-emerald-400 animate-ping" />
          <span>تم تنفيذ الاختصار:</span>
          <span className="text-amber-300">{executedShortcutToast.label}</span>
          <Check className="w-3.5 h-3.5 text-emerald-400" />
        </div>
      )}
      <div
        id="unified-status-bar"
        ref={scrollContainerRef}
        dir="rtl"
        style={{
          height: '1.0cm',
          minHeight: '1.0cm',
          maxHeight: '1.0cm',
          bottom: `${effectiveKeyboardHeight}px`,
        }}
        onMouseDown={handleMouseDown}
        onMouseMove={handleMouseMove}
        onMouseUp={handleMouseUp}
        onMouseLeave={handleMouseUp}
        className="bottom-ribbon-container fixed left-0 right-0 z-50 bg-gradient-to-r from-blue-900 via-indigo-950 to-sky-900 backdrop-blur-md text-white border-t border-sky-400/40 rounded-t-xl flex items-center justify-between flex-nowrap overflow-x-auto scrollbar-none px-3.5 gap-2.5 select-none shadow-2xl touch-pan-x cursor-grab active:cursor-grabbing transition-colors duration-150 no-print"
      >
      {/* القسم الأيمن: زر الطي اليدوي + أوراق إكسل (+ وأسماء الشيتات) */}
      {hasRightSection && (
        <div className="flex items-center gap-2 shrink-0">
          {onToggleBarsHidden && (
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={onToggleBarsHidden}
              className="flex items-center gap-1 px-2.5 h-[26px] rounded bg-slate-800 hover:bg-slate-700 text-amber-300 border border-slate-600 text-[10.5px] font-bold transition cursor-pointer shrink-0"
              title="طَي شريط التبويبات وشريط الحالة مؤقتاً لتوسيع مساحة الكتابة"
            >
              <ChevronDown className="w-3.5 h-3.5" />
              <span>طَي الأشرطة</span>
            </button>
          )}

          {renderExcelSheetSwitcher()}
        </div>
      )}

      {/* القسم الأوسط: مؤشر الخلية النشطة والصفحات والكلمات وحالة الحفظ ووضع العرض وأدوات التحكم */}
      <div className="flex items-center gap-2 shrink-0">
        {mode === 'excel' && selectedCell && (
          <span
            className="inline-flex items-center gap-1 px-2 h-[24px] rounded bg-emerald-950/90 border border-emerald-600 text-[10.5px] font-mono font-bold text-emerald-300 whitespace-nowrap shrink-0"
            title="مؤشر الخلية النشطة"
          >
            <span className="text-[9.5px] font-sans text-emerald-400">خلية:</span>
            <span>{selectedCell}</span>
          </span>
        )}

        <span className="flex items-center gap-1 px-2 h-[24px] rounded bg-blue-900/60 border border-blue-700 text-[10px] font-bold text-blue-200 whitespace-nowrap shrink-0">
          {mode === 'word' ? <FileText className="w-3 h-3" /> : <Table className="w-3 h-3" />}
          <span>{mode === 'word' ? 'Word' : 'Excel'}</span>
        </span>

        {mode === 'word' && pageCount !== undefined && (
          <span className="inline-flex items-center gap-1 px-2 h-[24px] rounded bg-indigo-950/70 border border-indigo-700/60 text-[10px] font-bold text-indigo-200 whitespace-nowrap shrink-0">
            <span>صفحة {Math.max(1, pageCount)}</span>
            {wordCount !== undefined && <span>• {wordCount} كلمة</span>}
            {charCount !== undefined && <span className="hidden sm:inline">• {charCount} حرف</span>}
          </span>
        )}

        <span className="flex items-center gap-1 px-2 h-[24px] rounded bg-emerald-950/80 border border-emerald-700 text-[10px] font-bold text-emerald-300 whitespace-nowrap shrink-0">
          <Check className="w-3 h-3" />
          <span>{statusText}</span>
        </span>

        {mode === 'word' && onViewModeChange && (
          <div className="flex items-center bg-slate-900/90 rounded border border-slate-700 p-0.5 gap-0.5 shrink-0">
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                onViewModeChange('page');
                if (isReadingMode) onToggleReadingMode?.();
              }}
              className={`flex items-center gap-0.5 px-1.5 h-[22px] rounded text-[9.5px] font-bold transition cursor-pointer shrink-0 ${
                viewMode === 'page' && !isReadingMode ? 'bg-blue-600 text-white' : 'text-slate-400 hover:text-slate-200'
              }`}
              title="وضع الصفحة"
            >
              <FileText className="w-2.5 h-2.5" />
              <span>صفحة</span>
            </button>
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                onViewModeChange('web');
                if (isReadingMode) onToggleReadingMode?.();
              }}
              className={`flex items-center gap-0.5 px-1.5 h-[22px] rounded text-[9.5px] font-bold transition cursor-pointer shrink-0 ${
                viewMode === 'web' && !isReadingMode ? 'bg-indigo-600 text-white' : 'text-slate-400 hover:text-slate-200'
              }`}
              title="وضع الويب المتصل"
            >
              <Globe className="w-2.5 h-2.5" />
              <span>ويب</span>
            </button>
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                onViewModeChange('reading');
                if (!isReadingMode) onToggleReadingMode?.();
              }}
              className={`flex items-center gap-0.5 px-1.5 h-[22px] rounded text-[9.5px] font-bold transition cursor-pointer shrink-0 ${
                viewMode === 'reading' || isReadingMode ? 'bg-amber-600 text-white' : 'text-slate-400 hover:text-slate-200'
              }`}
              title="وضع القراءة"
            >
              <BookOpen className="w-2.5 h-2.5" />
              <span>قراءة</span>
            </button>
          </div>
        )}

        {/* زر فتح مساعد الذكاء الاصطناعي السريع */}
        {mode === 'word' && (
          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => triggerShortcutAction('openWordAi')}
            className="flex items-center gap-1 px-2.5 h-[24px] rounded text-[10.5px] font-extrabold border bg-gradient-to-r from-indigo-600 to-blue-600 hover:from-indigo-700 hover:to-blue-700 text-white border-indigo-400 shadow-2xs transition cursor-pointer shrink-0 whitespace-nowrap"
            title="فتح مساعد الذكاء الاصطناعي لتحسين وصياغة وتنسيق المستند"
          >
            <Sparkles className="w-3 h-3 text-amber-300" />
            <span>الذكاء الاصطناعي</span>
          </button>
        )}

        {/* زر تبويب لوحة المفاتيح المدمجة */}
        <button
          type="button"
          onMouseDown={(e) => e.preventDefault()}
          onClick={handleToggleCustomKeyboard}
          className={`flex items-center gap-1 px-2.5 h-[24px] rounded text-[10.5px] font-bold border transition-colors duration-100 cursor-pointer shrink-0 ${
            showKeyboardTab
              ? 'bg-indigo-600 text-white border-indigo-400 shadow-md'
              : 'bg-slate-800 hover:bg-slate-700 text-indigo-300 border-slate-600'
          }`}
          title="تفعيل لوحة المفاتيح المدمجة وإخفاء الأشرطة ولوحة النظام تلقائياً"
        >
          <Keyboard className="w-3.5 h-3.5 text-indigo-300" />
          <span>لوحة المفاتيح</span>
        </button>

        {onActivateSystemKeyboard && activeInputSurface !== 'system_keyboard' && (
          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => onActivateSystemKeyboard()}
            className="flex items-center gap-1 px-2.5 h-[24px] rounded text-[10.5px] font-bold border bg-slate-800 hover:bg-slate-700 text-emerald-300 border-slate-600 transition-colors duration-100 cursor-pointer shrink-0 whitespace-nowrap"
            title="تفعيل لوحة مفاتيح أندرويد الافتراضية (لوحة النظام)"
          >
            <Smartphone className="w-3.5 h-3.5 text-emerald-400" />
            <span>لوحة النظام</span>
          </button>
        )}

        {onToggleKeyboard && (
          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={onToggleKeyboard}
            className={`flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold border transition cursor-pointer shrink-0 ${
              isKeyboardOpen
                ? 'bg-teal-600 text-white border-teal-400'
                : 'bg-slate-800 hover:bg-slate-700 text-teal-300 border-slate-600'
            }`}
            title="دليل الاختصارات"
          >
            <Keyboard className="w-3 h-3" />
            <span>اختصارات</span>
          </button>
        )}

        {onOpenStorageManager && (
          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={onOpenStorageManager}
            className="flex items-center gap-1 px-2 h-[24px] rounded text-[10px] font-bold bg-slate-800 hover:bg-slate-700 text-blue-300 border border-slate-600 transition cursor-pointer shrink-0"
            title="إدارة مجلدات الذاكرة المحلية"
          >
            <Folder className="w-3 h-3" />
            <span>الذاكرة</span>
          </button>
        )}
      </div>

      {/* القسم الأيسر: شريط التكبير والتصغير (Zoom) */}
      <div className="flex items-center gap-1.5 shrink-0" dir="ltr">
        <button
          type="button"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => onZoomChange(Math.max(40, zoom - 10))}
          className="p-1 hover:bg-slate-700 rounded text-slate-300 transition cursor-pointer shrink-0"
          title="تصغير"
        >
          <ZoomOut className="w-3.5 h-3.5" />
        </button>
        <input
          type="range"
          min="40"
          max="200"
          step="10"
          value={zoom}
          onChange={(e) => onZoomChange(Number(e.target.value))}
          className="w-20 accent-sky-400 cursor-pointer h-1 bg-slate-600 rounded-lg shrink-0"
        />
        <button
          type="button"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => onZoomChange(Math.min(200, zoom + 10))}
          className="p-1 hover:bg-slate-700 rounded text-slate-300 transition cursor-pointer shrink-0"
          title="تكبير"
        >
          <ZoomIn className="w-3.5 h-3.5" />
        </button>
        <button
          type="button"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => onZoomChange(100)}
          className="text-[11px] font-bold text-slate-200 min-w-[36px] text-center cursor-pointer hover:text-sky-300 shrink-0"
          title="إعادة ضبط إلى 100%"
        >
          {zoom}%
        </button>
      </div>
    </div>
    {renderCustomKeyboardStrip()}
  </>
  );
};

