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
  ChevronLeft,
  ChevronRight,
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
  AlignRight,
  AlignCenter,
  AlignJustify,
  Type,
  ArrowLeftRight,
  Replace,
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
  queueLearnedWord,
  flushLearnedWords,
  getLearnedWordsList,
  removeLearnedWord,
  clearAllLearnedWords,
  LearnedWordEntry,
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
  onKeyboardStripHeightChange?: (heightPx: number) => void;
}

const KEYBOARD_LAYOUT_MODE_KEY = 'office_keyboard_layout_mode_v1';
const KEYBOARD_FLOATING_POS_KEY = 'office_keyboard_floating_pos_v1';
const KEYBOARD_TOPBAR_HIDDEN_KEY = 'office_keyboard_topbar_hidden_v1';
const KEYBOARD_TRANSPARENT_GAPS_KEY = 'office_keyboard_transparent_gaps_v1';
const KEYBOARD_DUAL_LANG_HINTS_KEY = 'office_keyboard_dual_lang_hints_v1';
const KEYBOARD_PREDICTION_ENABLED_KEY = 'office_keyboard_prediction_enabled_v1';

const getEstimatedFloatingDims = (hasPredictionBar: boolean, isTopBarHidden: boolean = false) => {
  const vw = typeof window !== 'undefined' ? window.innerWidth : 400;
  const vh = typeof window !== 'undefined' ? window.innerHeight : 760;
  const width = Math.min(Math.max(308, Math.round(vw * 0.96)), 600);
  const singleRowHeight = vw >= 640 ? 64 : 60;
  const rowsHeight = singleRowHeight * 3 + 22;
  const bottomBarHeight = 54;
  const topBarHeight = isTopBarHidden ? 0 : 38;
  const predBarHeight = hasPredictionBar ? 28 : 0;
  const baseHeight = topBarHeight + predBarHeight + rowsHeight + bottomBarHeight + 8;
  const height = Math.min(baseHeight, Math.max(226, vh - 82));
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
      { dir: 'rtl', keys: ['د', 'ج', 'ح', 'خ', 'ه', 'ع', 'غ', 'ف', 'ق', 'ث', 'ص', 'ض'] },
      { dir: 'rtl', keys: ['ط', 'ك', 'م', 'ن', 'ت', 'ا', 'ل', 'ب', 'ي', 'س', 'ش'] },
      { dir: 'rtl', keys: ['ذ', 'ظ', 'ز', 'و', 'ة', 'ى', 'لا', 'ر', 'ؤ', 'ئ', 'ء', '\u0640'] },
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

// دالة عكس الأحرف بين العربية والإنجليزية مع حماية الأرقام والأقواس وعلامات الترقيم والمسافات
const MIRROR_PROTECTED_TOKEN_RE = /([0-9\u0660-\u0669\u06F0-\u06F9]+|[()\[\]{}«»<>])/g;
const ARABIC_LETTER_TEST_RE = /[\u0621-\u064A]/;
const LATIN_LETTER_TEST_RE = /[A-Za-z]/;

const mirrorArabicEnglishText = (input: string): { text: string; targetDir: 'rtl' | 'ltr' } | null => {
  if (!input) return null;
  const arabicCount = (input.match(/[\u0621-\u064A]/g) || []).length;
  const latinCount = (input.match(/[A-Za-z]/g) || []).length;
  if (arabicCount === 0 && latinCount === 0) return null;

  const toEnglish = arabicCount >= latinCount;
  const arabicToEnLower: Record<string, string> = {};
  Object.entries(ARABIC_TO_ENGLISH_MIRROR_MAP).forEach(([ar, en]) => {
    arabicToEnLower[ar] = en.toLowerCase();
  });

  const parts = input.split(MIRROR_PROTECTED_TOKEN_RE);
  const transformed = parts
    .map((part) => {
      if (!part) return part;
      // حماية الأرقام والأقواس كما هي دون أي تحويل
      if (MIRROR_PROTECTED_TOKEN_RE.test(part)) {
        MIRROR_PROTECTED_TOKEN_RE.lastIndex = 0;
        return part;
      }
      MIRROR_PROTECTED_TOKEN_RE.lastIndex = 0;

      if (toEnglish) {
        let out = '';
        for (let i = 0; i < part.length; i++) {
          const two = part.slice(i, i + 2);
          if (two === 'لا' || two === 'لأ' || two === 'لإ' || two === 'لآ') {
            out += two === 'لا' ? 'b' : two === 'لأ' ? 'G' : two === 'لإ' ? 'T' : 'B';
            i++;
            continue;
          }
          const ch = part[i];
          if (ch === 'أ') out += 'H';
          else if (ch === 'إ') out += 'Y';
          else if (ch === 'آ') out += 'N';
          else if (ch === 'ة') out += 'm';
          else if (arabicToEnLower[ch]) out += arabicToEnLower[ch];
          else out += ch;
        }
        return out;
      } else {
        let out = '';
        for (let i = 0; i < part.length; i++) {
          const ch = part[i];
          if (ch === 'G') out += 'لأ';
          else if (ch === 'T') out += 'لإ';
          else if (ch === 'B') out += 'لآ';
          else if (ch === 'H') out += 'أ';
          else if (ch === 'Y') out += 'إ';
          else if (ch === 'N') out += 'آ';
          else if (ENGLISH_TO_ARABIC_MIRROR_MAP[ch.toLowerCase()]) {
            out += ENGLISH_TO_ARABIC_MIRROR_MAP[ch.toLowerCase()];
          } else if (ch === ';') out += 'ك';
          else if (ch === "'") out += 'ط';
          else if (ch === '[') out += 'ج';
          else if (ch === ']') out += 'د';
          else if (ch === '`') out += 'ذ';
          else if (ch === ',') out += 'و';
          else if (ch === '.') out += 'ز';
          else if (ch === '/') out += 'ظ';
          else out += ch;
        }
        return out;
      }
    })
    .join('');

  if (transformed === input) return null;
  if (!ARABIC_LETTER_TEST_RE.test(transformed) && !LATIN_LETTER_TEST_RE.test(transformed)) return null;
  return {
    text: transformed,
    targetDir: toEnglish ? 'ltr' : 'rtl',
  };
};

const escapeHtmlForMirrorSpan = (raw: string): string =>
  raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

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
  onKeyboardStripHeightChange,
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
  const [showDualLangHints, setShowDualLangHints] = useState<boolean>(() => {
    if (typeof window === 'undefined') return true;
    try {
      const saved = localStorage.getItem(KEYBOARD_DUAL_LANG_HINTS_KEY);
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
    'replace',
    'toggleDirection',
    'nextBlock',
    'prevBlock',
  ]);

  // حماية موحّدة لمنع تكرر اللمس (Touch Bounce / Ghost Click / Double-fire) مع الحفاظ على سرعة الكتابة المتتالية
  const lastControlActionRef = useRef<Map<string, number>>(new Map());
  const lastPointerByControlRef = useRef<Map<string, number>>(new Map());
  const lastKeyTouchRef = useRef<{ key: string; at: number; pointerId?: number }>({ key: '', at: 0 });
  const lastDispatchedVirtualKeyRef = useRef<{ key: string; at: number }>({ key: '', at: 0 });

  const markPointerHandled = (id: string) => {
    lastPointerByControlRef.current.set(id, performance.now());
  };

  const shouldIgnoreFollowUpClick = (id: string, e: React.MouseEvent): boolean => {
    if (e.detail !== 0) return true;
    const at = lastPointerByControlRef.current.get(id);
    return at !== undefined && performance.now() - at < 500;
  };

  const shouldAllowControlAction = (id: string, windowMs = 180): boolean => {
    const now = performance.now();
    const last = lastControlActionRef.current.get(id);
    if (last !== undefined && now - last < windowMs) return false;
    lastControlActionRef.current.set(id, now);
    return true;
  };

  const shouldAllowKeyTouch = (key: string, pointerId?: number, windowMs = 42): boolean => {
    const now = performance.now();
    const prev = lastKeyTouchRef.current;
    if (prev.key === key && now - prev.at < windowMs) {
      return false;
    }
    if (pointerId !== undefined && prev.pointerId === pointerId && prev.key === key && now - prev.at < 140) {
      return false;
    }
    lastKeyTouchRef.current = { key, at: now, pointerId };
    return true;
  };

  const triggerShortcutAction = (action: string) => {
    if (!shouldAllowControlAction(`shortcut:${action}`, 180)) {
      return;
    }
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

  // استشعار مفاتيح لوحة المفاتيح الفيزيائية (Control / Alt / Shift) وإلغاء وضع الاختصارات عبر Escape
  useEffect(() => {
    const handlePhysicalModifiers = (e: KeyboardEvent) => {
      if (e.type === 'keydown' && e.key === 'Escape') {
        setCtrlActive(false);
        setAltActive(false);
        setShiftActive(false);
        setIsShortcutsDeckExpanded(false);
      }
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
  // مراجع DOM مباشرة لشريط حالة المؤشر لمنع إعادة تصيير لوحة المفاتيح بالكامل عند كل ضغطة حرف
  const caretPageDomRef = useRef<HTMLSpanElement | null>(null);
  const caretDirDomRef = useRef<HTMLSpanElement | null>(null);
  const caretPosDomRef = useRef<HTMLSpanElement | null>(null);
  const caretStatusRafRef = useRef<number | null>(null);

  interface LongPressDiacriticPopupState {
    baseChar: string;
    variants: string[];
    anchorRect: { left: number; top: number; width: number; height: number };
    activeIndex: number | null;
  }
  interface KeyPopupBubbleState {
    char: string;
    anchorRect: { left: number; top: number; width: number; height: number };
    pointerId: number;
  }
  const KEY_DRAG_CANCEL_THRESHOLD_PX = 10;
  const [longPressPopup, setLongPressPopup] = useState<LongPressDiacriticPopupState | null>(null);
  const keyPopupBubbleDomRef = useRef<HTMLDivElement | null>(null);
  const keyPopupBubblePointerIdRef = useRef<number | null>(null);
  const showKeyPopupBubble = (char: string, rect: DOMRect, pointerId: number) => {
    const el = keyPopupBubbleDomRef.current;
    if (!el) return;
    keyPopupBubblePointerIdRef.current = pointerId;
    const vw = window.innerWidth || 360;
    const bubbleW = Math.max(46, rect.width + 12);
    const anchorCenterX = rect.left + rect.width / 2;
    const clampedLeft = Math.max(6, Math.min(vw - bubbleW - 6, anchorCenterX - bubbleW / 2));
    const topPos = Math.max(8, rect.top - 58);
    el.textContent = char === '\u0640' ? 'ـ' : char;
    el.style.width = `${bubbleW}px`;
    el.style.transform = `translate3d(${Math.round(clampedLeft)}px, ${Math.round(topPos)}px, 0)`;
    el.style.opacity = '1';
  };
  const hideKeyPopupBubble = (pointerId?: number) => {
    if (pointerId !== undefined && keyPopupBubblePointerIdRef.current !== pointerId) return;
    keyPopupBubblePointerIdRef.current = null;
    const el = keyPopupBubbleDomRef.current;
    if (!el) return;
    el.style.opacity = '0';
  };
  const longPressTimerRef = useRef<number | null>(null);
  const longPressTriggeredRef = useRef(false);
  const longPressPointerStartRef = useRef<{
    x: number;
    y: number;
    pointerId: number;
    char?: string;
    isDirectCommit?: boolean;
    committedOnDown?: boolean;
    cancelled?: boolean;
  } | null>(null);
  const arabicPointerHandledRef = useRef<{ pointerId: number; at: number } | null>(null);
  const directPointerHandledRef = useRef<{ pointerId: number; at: number } | null>(null);
  const longPressPopupRef = useRef<LongPressDiacriticPopupState | null>(null);
  longPressPopupRef.current = longPressPopup;
  const handleVirtualKeyClickRef = useRef<(char: string) => void>(() => {});
  const stopDeleteHoldRef = useRef<(pointerId?: number) => void>(() => {});
  const stopUnifiedHoldRef = useRef<(pointerId?: number) => void>(() => {});
  const unifiedHoldRef = useRef<{
    kind: 'delete' | 'space' | 'enter' | 'tatweel' | 'arrowLeft' | 'arrowRight' | 'char';
    pointerId: number;
    startX: number;
    startY: number;
    delayTimer: number | null;
    intervalTimer: number | null;
    repeatCount: number;
    targetEl: HTMLElement | null;
    char?: string;
  } | null>(null);
  const autoScrollCaretTimerRef = useRef<number | null>(null);
  const lastPhysicalRepeatKeyAtRef = useRef<number>(0);
  const keyboardStripRef = useRef<HTMLDivElement | null>(null);
  const [measuredDockedStripHeight, setMeasuredDockedStripHeight] = useState<number>(268);

  const clearLongPressTimer = () => {
    if (longPressTimerRef.current !== null) {
      window.clearTimeout(longPressTimerRef.current);
      longPressTimerRef.current = null;
    }
  };

  useEffect(() => {
    setLongPressPopup(null);
    hideKeyPopupBubble();
    clearLongPressTimer();
    stopUnifiedHoldRef.current();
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
      // Cancel unified hold (DELETE / SPACE / TATWEEL) if pointer drifts beyond 9px
      const activeHold = unifiedHoldRef.current;
      if (activeHold && e.pointerId === activeHold.pointerId) {
        if (Math.hypot(e.clientX - activeHold.startX, e.clientY - activeHold.startY) > KEY_DRAG_CANCEL_THRESHOLD_PX) {
          stopUnifiedHoldRef.current(e.pointerId);
        }
      }

      const start = longPressPointerStartRef.current;
      if (!start || e.pointerId !== start.pointerId) return;

      const popup = longPressPopupRef.current;
      if (!popup) {
        // Strict 10px drag drift cancellation for all key touches to prevent accidental presses
        if (Math.hypot(e.clientX - start.x, e.clientY - start.y) > KEY_DRAG_CANCEL_THRESHOLD_PX) {
          clearLongPressTimer();
          start.cancelled = true;
          longPressPointerStartRef.current = null;
          hideKeyPopupBubble(e.pointerId);
          return;
        }
        return;
      }

      // Diacritic popup is open: highlight hovered variant smoothly with safe dead-zone gap
      const idx = findVariantIdxAtPoint(e.clientX, e.clientY);
      if (idx !== null) {
        if (popup.activeIndex !== idx) {
          setLongPressPopup((prev) => (prev ? { ...prev, activeIndex: idx } : null));
        }
      } else {
        // Keep activeIndex cleared inside dead-zone gap so releasing in empty gap won't misfire
        const isNearPopup =
          e.clientY >= popup.anchorRect.top - 96 &&
          e.clientY <= popup.anchorRect.top + popup.anchorRect.height + 24 &&
          e.clientX >= popup.anchorRect.left - 180 &&
          e.clientX <= popup.anchorRect.left + popup.anchorRect.width + 180;
        if (isNearPopup && popup.activeIndex !== null) {
          setLongPressPopup((prev) => (prev ? { ...prev, activeIndex: null } : null));
        }
      }
    };

    const handleGlobalPointerUpOrCancel = (e: PointerEvent) => {
      // Strictly cancel unified hold matching pointerId (or on pointercancel)
      if (e.type === 'pointercancel') {
        stopUnifiedHoldRef.current();
      } else {
        stopUnifiedHoldRef.current(e.pointerId);
      }

      if (e.type === 'pointercancel') {
        hideKeyPopupBubble();
      } else {
        hideKeyPopupBubble(e.pointerId);
      }

      const start = longPressPointerStartRef.current;
      if (start && e.pointerId === start.pointerId) {
        clearLongPressTimer();
        longPressPointerStartRef.current = null;
        if (e.type === 'pointercancel' || start.cancelled) {
          if (longPressPopupRef.current) setLongPressPopup(null);
          longPressTriggeredRef.current = false;
          return;
        }
        if (start.committedOnDown) {
          return;
        }
        const popup = longPressPopupRef.current;
        if (popup && longPressTriggeredRef.current) {
          const hoveredIdx = findVariantIdxAtPoint(e.clientX, e.clientY);
          const chosenIdx = hoveredIdx !== null ? hoveredIdx : popup.activeIndex;
          if (chosenIdx !== null && popup.variants[chosenIdx] !== undefined) {
            const chosenChar = popup.variants[chosenIdx];
            setLongPressPopup(null);
            arabicPointerHandledRef.current = { pointerId: e.pointerId, at: performance.now() };
            markPointerHandled(`key:${start.char || chosenChar}`);
            markPointerHandled(`diacritic:${chosenChar}`);
            if (shouldAllowKeyTouch(chosenChar, e.pointerId, 48)) {
              handleVirtualKeyClickRef.current(chosenChar);
            }
          }
          window.setTimeout(() => {
            longPressTriggeredRef.current = false;
          }, 90);
        } else if (
          e.type === 'pointerup' &&
          !longPressTriggeredRef.current &&
          !popup &&
          start.char &&
          Math.hypot(e.clientX - start.x, e.clientY - start.y) <= KEY_DRAG_CANCEL_THRESHOLD_PX
        ) {
          if (start.isDirectCommit) {
            directPointerHandledRef.current = { pointerId: e.pointerId, at: performance.now() };
          } else {
            arabicPointerHandledRef.current = { pointerId: e.pointerId, at: performance.now() };
          }
          markPointerHandled(`key:${start.char}`);
          if (shouldAllowKeyTouch(start.char, e.pointerId, 42)) {
            handleVirtualKeyClickRef.current(start.char);
          }
        }
      }
    };

    const handleGlobalBlur = () => {
      stopUnifiedHoldRef.current();
      stopDeleteHoldRef.current();
      clearLongPressTimer();
      hideKeyPopupBubble();
      hidePredictionBarNow();
      longPressPointerStartRef.current = null;
      longPressTriggeredRef.current = false;
    };

    const handleVisibilityChange = () => {
      if (document.hidden) {
        handleGlobalBlur();
      }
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
    document.addEventListener('visibilitychange', handleVisibilityChange);
    window.addEventListener('pointerdown', handleOutsidePointerDown, true);
    return () => {
      stopUnifiedHoldRef.current();
      stopDeleteHoldRef.current();
      clearLongPressTimer();
      window.removeEventListener('pointermove', handleGlobalPointerMove, true);
      window.removeEventListener('pointerup', handleGlobalPointerUpOrCancel, true);
      window.removeEventListener('pointercancel', handleGlobalPointerUpOrCancel, true);
      window.removeEventListener('blur', handleGlobalBlur);
      document.removeEventListener('visibilitychange', handleVisibilityChange);
      window.removeEventListener('pointerdown', handleOutsidePointerDown, true);
    };
  }, []);

  const [hasActiveSelection, setHasActiveSelection] = useState(false);
  const [isInTableContext, setIsInTableContext] = useState(false);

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

  // حالة شريط التنبؤ بالكلمات أثناء الكتابة (قابلة للإخفاء بالكامل مع حفظ التفضيل لتسريع الكتابة وتوسيع مساحة الرؤية)
  const [isPredictionBarEnabled, setIsPredictionBarEnabled] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem(KEYBOARD_PREDICTION_ENABLED_KEY);
      return saved === null ? true : saved === '1';
    } catch {
      return true;
    }
  });
  const [isActivelyTyping, setIsActivelyTyping] = useState(false);
  const typingIdleTimerRef = useRef<number | null>(null);
  const bookmarkSyncTimerRef = useRef<number | null>(null);
  const deferredCaretUiTimerRef = useRef<number | null>(null);
  const tatweelLockUntilRef = useRef<number>(0);
  const lastDeleteSoundAtRef = useRef<number>(0);
  const lastTatweelSoundAtRef = useRef<number>(0);
  const lastScrollCaretAtRef = useRef<number>(0);
  const predictionRefreshRafRef = useRef<number | null>(null);
  const predictionTrailingTimerRef = useRef<number | null>(null);
  const lastPredictionRefreshAtRef = useRef<number>(0);
  const lastSuggestionListSigRef = useRef<string>('');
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

  // حالة لوحة إدارة قاموس الكلمات المتعلّمة داخل التنبؤ
  const [isLearnedDictOpen, setIsLearnedDictOpen] = useState(false);
  const [learnedWordsList, setLearnedWordsList] = useState<LearnedWordEntry[]>(() => getLearnedWordsList());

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
    const active = unifiedHoldRef.current;
    if (active) {
      if (active.delayTimer !== null) {
        window.clearTimeout(active.delayTimer);
        active.delayTimer = null;
      }
      if (active.intervalTimer !== null) {
        window.clearInterval(active.intervalTimer);
        active.intervalTimer = null;
      }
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
    }, 180);
  };

  const hidePredictionBarNow = (dismissCurrentContext = false) => {
    if (typingIdleTimerRef.current !== null) {
      window.clearTimeout(typingIdleTimerRef.current);
      typingIdleTimerRef.current = null;
    }
    if (predictionTrailingTimerRef.current !== null) {
      window.clearTimeout(predictionTrailingTimerRef.current);
      predictionTrailingTimerRef.current = null;
    }
    if (dismissCurrentContext && lastPredictionSigRef.current) {
      dismissedPredictionSigRef.current = lastPredictionSigRef.current;
      lastSuggestionListSigRef.current = '';
      setTypingSuggestions([]);
    }
    setIsActivelyTyping((prev) => (prev ? false : prev));
  };

  const markUserTypingActivity = (hideAfterMs = 2000) => {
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

  const scheduleDeferredUiAfterInput = (targetEl?: HTMLElement | null) => {
    if (deferredCaretUiTimerRef.current !== null) {
      window.clearTimeout(deferredCaretUiTimerRef.current);
    }
    deferredCaretUiTimerRef.current = window.setTimeout(() => {
      deferredCaretUiTimerRef.current = null;
      const host =
        targetEl && targetEl.isConnected
          ? targetEl
          : lastEditableElRef.current && lastEditableElRef.current.isConnected
          ? lastEditableElRef.current
          : null;
      if (!host) return;
      scheduleCaretStatusUpdate();
      syncRangeAndBookmark(host, true);
      scrollCaretIntoViewAboveKeyboard(host);
    }, 280);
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
      if (deferredCaretUiTimerRef.current !== null) {
        window.clearTimeout(deferredCaretUiTimerRef.current);
      }
      if (predictionRefreshRafRef.current !== null) {
        cancelAnimationFrame(predictionRefreshRafRef.current);
      }
      if (predictionTrailingTimerRef.current !== null) {
        window.clearTimeout(predictionTrailingTimerRef.current);
      }
      if (caretStatusRafRef.current !== null) {
        cancelAnimationFrame(caretStatusRafRef.current);
      }
      if (autoScrollCaretTimerRef.current !== null) {
        window.clearTimeout(autoScrollCaretTimerRef.current);
      }
      flushLearnedWords();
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
        if (
          mode === 'word' &&
          activeEl &&
          (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA')
        ) {
          try {
            const normalized = copiedText.replace(/\r\n?/g, '\n').replace(/[\u200B\uFEFF]/g, '');
            localStorage.setItem('word_internal_clipboard', normalized);
            localStorage.removeItem('word_internal_clipboard_html');
          } catch {}
        }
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
    if (!shouldAllowControlAction('cycle-layer', 200)) return;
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

  const toggleDualLangHints = () => {
    playKeyClickSound('modifier', isSoundEnabled);
    setShowDualLangHints((prev) => {
      const next = !prev;
      try {
        localStorage.setItem(KEYBOARD_DUAL_LANG_HINTS_KEY, next ? '1' : '0');
      } catch {}
      return next;
    });
  };

  const togglePredictionBarEnabled = () => {
    playKeyClickSound('modifier', isSoundEnabled);
    setIsPredictionBarEnabled((prev) => {
      const next = !prev;
      try {
        localStorage.setItem(KEYBOARD_PREDICTION_ENABLED_KEY, next ? '1' : '0');
      } catch {}
      if (!next) {
        if (typingIdleTimerRef.current !== null) {
          window.clearTimeout(typingIdleTimerRef.current);
          typingIdleTimerRef.current = null;
        }
        if (predictionRefreshRafRef.current !== null) {
          cancelAnimationFrame(predictionRefreshRafRef.current);
          predictionRefreshRafRef.current = null;
        }
        if (predictionTrailingTimerRef.current !== null) {
          window.clearTimeout(predictionTrailingTimerRef.current);
          predictionTrailingTimerRef.current = null;
        }
        lastSuggestionListSigRef.current = '';
        setIsActivelyTyping(false);
        setTypingSuggestions([]);
      } else {
        setIsActivelyTyping(true);
        requestAnimationFrame(() => refreshPredictionsRef.current(false));
      }
      if (keyboardLayoutMode === 'floating') {
        const hasPred = !isClipboardPanelOpen && next;
        const { width, height } = getEstimatedFloatingDims(hasPred, isTopBarHiddenRef.current);
        setFloatingPos((cur) => clampFloatingPos(cur.x, cur.y, width, height, isTopBarHiddenRef.current ? 28 : 8));
      }
      return next;
    });
  };

  // انعكاس أحرف التحديد أو المقطع النشط بين العربية والإنجليزية مع عزل Bidi وحماية الأرقام والأقواس
  const handleMirrorActiveOrSelectedText = () => {
    if (!shouldAllowControlAction('mirror-ar-en', 200)) return;
    playKeyClickSound('modifier', isSoundEnabled);
    const targetEl = ensureEditableFocus();
    if (!targetEl) return;

    if (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') {
      const inputEl = targetEl as HTMLInputElement | HTMLTextAreaElement;
      const val = inputEl.value || '';
      let start = inputEl.selectionStart ?? val.length;
      let end = inputEl.selectionEnd ?? start;
      if (start === end) {
        let s = start;
        while (s > 0 && /[\s\u00A0]/.test(val[s - 1])) s--;
        while (s > 0 && !/[\s\u00A0]/.test(val[s - 1])) s--;
        let eIdx = start;
        while (eIdx < val.length && !/[\s\u00A0]/.test(val[eIdx])) eIdx++;
        start = s;
        end = Math.max(start, eIdx);
      }
      const segment = val.slice(start, end);
      const mirrored = mirrorArabicEnglishText(segment);
      if (!mirrored) return;
      const nextVal = val.slice(0, start) + mirrored.text + val.slice(end);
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
      inputEl.selectionStart = start;
      inputEl.selectionEnd = start + mirrored.text.length;
      lastEditableElRef.current = inputEl;
      requestAnimationFrame(() => refreshPredictionsRef.current(false));
      return;
    }

    const sel = window.getSelection();
    if (!sel) return;
    let activeRange: Range;
    if (sel.rangeCount > 0 && targetEl.contains(sel.getRangeAt(0).startContainer)) {
      activeRange = sel.getRangeAt(0).cloneRange();
    } else if (lastEditorRangeRef.current && targetEl.contains(lastEditorRangeRef.current.startContainer)) {
      activeRange = lastEditorRangeRef.current.cloneRange();
      sel.removeAllRanges();
      sel.addRange(activeRange);
    } else {
      return;
    }

    if (activeRange.collapsed) {
      // تحديد الكلمة/المقطع النشط قبل المؤشر تلقائياً عند عدم وجود تحديد نصي
      const sc = activeRange.startContainer;
      const so = activeRange.startOffset;
      if (sc.nodeType === Node.TEXT_NODE) {
        const text = sc.textContent || '';
        let s = so;
        while (s > 0 && /[\s\u00A0]/.test(text[s - 1])) s--;
        while (s > 0 && !/[\s\u00A0]/.test(text[s - 1])) s--;
        let eIdx = so;
        if (s === so) {
          while (eIdx < text.length && !/[\s\u00A0]/.test(text[eIdx])) eIdx++;
        }
        if (eIdx <= s) return;
        activeRange.setStart(sc, s);
        activeRange.setEnd(sc, eIdx);
        sel.removeAllRanges();
        sel.addRange(activeRange);
      } else {
        return;
      }
    }

    const selectedText = activeRange.toString();
    const mirrored = mirrorArabicEnglishText(selectedText);
    if (!mirrored) return;

    const isolatedHtml = `<span data-bidi-mirror="true" dir="${mirrored.targetDir}" style="unicode-bidi: isolate; letter-spacing: 0px;">${escapeHtmlForMirrorSpan(mirrored.text)}</span>`;
    let inserted = false;
    try {
      if (document.execCommand) {
        inserted = document.execCommand('insertHTML', false, isolatedHtml);
      }
    } catch {
      inserted = false;
    }

    if (!inserted) {
      activeRange.deleteContents();
      const span = document.createElement('span');
      span.setAttribute('data-bidi-mirror', 'true');
      span.setAttribute('dir', mirrored.targetDir);
      span.style.unicodeBidi = 'isolate';
      span.style.letterSpacing = '0px';
      span.textContent = mirrored.text;
      activeRange.insertNode(span);
      const afterRange = document.createRange();
      afterRange.setStartAfter(span);
      afterRange.collapse(true);
      sel.removeAllRanges();
      sel.addRange(afterRange);
      dispatchEditableInput(targetEl, 'insertReplacementText');
    }

    syncRangeAndBookmark(targetEl);
    dispatchWordVirtualSync(targetEl);
    scrollCaretIntoViewAboveKeyboard(targetEl);
    markUserTypingActivity(2400);
    schedulePredictionRefresh(false);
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
    if (!showKeyboardTab || keyboardLayoutMode !== 'docked') {
      onKeyboardStripHeightChange?.(0);
      return;
    }
    const el = keyboardStripRef.current;
    if (!el) return;
    const reportHeight = () => {
      const h = Math.round(el.getBoundingClientRect().height);
      if (h > 0) {
        setMeasuredDockedStripHeight((prev) => (prev === h ? prev : h));
        onKeyboardStripHeightChange?.(h);
      }
    };
    reportHeight();
    let ro: ResizeObserver | null = null;
    if (typeof ResizeObserver !== 'undefined') {
      ro = new ResizeObserver(reportHeight);
      ro.observe(el);
    }
    window.addEventListener('resize', reportHeight);
    return () => {
      ro?.disconnect();
      window.removeEventListener('resize', reportHeight);
    };
  }, [showKeyboardTab, keyboardLayoutMode, onKeyboardStripHeightChange]);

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
        setIsInTableContext((prev) => (prev ? false : prev));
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
            const nextInTable = Boolean(anchorEl?.closest('table'));
            setIsInTableContext((prev) => (prev === nextInTable ? prev : nextInTable));
          } else {
            if (!allSelected) {
              setHasActiveSelection((prev) => (prev ? false : prev));
            }
            setIsInTableContext((prev) => (prev ? false : prev));
          }
        } else {
          if (!allSelected) {
            setHasActiveSelection((prev) => (prev ? false : prev));
          }
          setIsInTableContext((prev) => (prev ? false : prev));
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

    // إخفاء شريط التنبؤ فوراً عند انتهاء الكلمة أو عدم وجود بادئة نشطة قيد الإكمال
    if (
      dismissedPredictionSigRef.current === sig ||
      ctx.isAfterSpace ||
      ctx.prefix.trim().length === 0
    ) {
      if (lastSuggestionListSigRef.current !== '') {
        lastSuggestionListSigRef.current = '';
        setTypingSuggestions((prev) => (prev.length === 0 ? prev : []));
      }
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
    const nextListSig = nextSuggestions
      .map((item) => `${item.source || ''}:${item.text}`)
      .join('\x1f');
    if (nextListSig !== lastSuggestionListSigRef.current) {
      lastSuggestionListSigRef.current = nextListSig;
      setTypingSuggestions(nextSuggestions);
    }
  };

  const refreshPredictionsRef = useRef(refreshPredictions);
  refreshPredictionsRef.current = refreshPredictions;

  const scheduleCaretStatusUpdate = () => {
    if (caretStatusRafRef.current !== null) return;
    caretStatusRafRef.current = requestAnimationFrame(() => {
      caretStatusRafRef.current = null;
      try {
        const sel = window.getSelection();
        if (!sel || sel.rangeCount === 0) return;
        const range = sel.getRangeAt(0);
        const container = range.startContainer;
        const hostEl =
          container.nodeType === Node.ELEMENT_NODE
            ? (container as HTMLElement)
            : container.parentElement;
        if (!hostEl || hostEl.closest('[data-virtual-keyboard-strip="true"]')) return;
        const pageEl = hostEl.closest('[data-doc-editor="true"]') as HTMLElement | null;
        const pageIdx = pageEl
          ? parseInt(pageEl.getAttribute('data-page-index') || '0', 10) + 1
          : 1;
        const blockEl = hostEl.closest('p, div, li, h1, h2, h3, h4, h5, h6, td, th') as HTMLElement | null;
        let dirLabel = 'RTL';
        try {
          const explicitDir = (blockEl?.getAttribute('dir') || '').toLowerCase();
          if (explicitDir === 'ltr') dirLabel = 'LTR';
          else if (explicitDir === 'rtl') dirLabel = 'RTL';
          else if (blockEl) {
            dirLabel = getComputedStyle(blockEl).direction === 'ltr' ? 'LTR' : 'RTL';
          }
        } catch {}
        // قياس موضع الحرف من بداية الفقرة الحالية عبر TreeWalker لمنع قفز العداد إلى الصفر عبر الوسوم المضمنة
        let blockOffset = 0;
        if (blockEl && blockEl.contains(container)) {
          const walker = document.createTreeWalker(blockEl, NodeFilter.SHOW_TEXT);
          let scanned = 0;
          let current = walker.nextNode();
          while (current && scanned < 150) {
            scanned += 1;
            if (current === container) {
              blockOffset += range.startOffset;
              break;
            }
            blockOffset += (current.textContent || '').length;
            current = walker.nextNode();
          }
        } else if (container.nodeType === Node.TEXT_NODE) {
          blockOffset = range.startOffset;
        }
        if (caretPageDomRef.current) caretPageDomRef.current.textContent = String(pageIdx);
        if (caretDirDomRef.current) caretDirDomRef.current.textContent = dirLabel;
        if (caretPosDomRef.current) caretPosDomRef.current.textContent = String(blockOffset);
      } catch {}
    });
  };

  const schedulePredictionRefresh = (forceDocRefresh = false) => {
    if (!showKeyboardTab || !isPredictionBarEnabled) return;
    if (predictionTrailingTimerRef.current !== null) {
      window.clearTimeout(predictionTrailingTimerRef.current);
      predictionTrailingTimerRef.current = null;
    }
    if (predictionRefreshRafRef.current !== null && !forceDocRefresh) return;
    if (predictionRefreshRafRef.current !== null) {
      cancelAnimationFrame(predictionRefreshRafRef.current);
    }
    predictionRefreshRafRef.current = requestAnimationFrame(() => {
      predictionRefreshRafRef.current = null;
      const now = performance.now();
      const elapsed = now - lastPredictionRefreshAtRef.current;
      if (!forceDocRefresh && elapsed < 55) {
        // جدولة تحديث لاحق مضمون بدلاً من تجاهل الحرف المكتوب حتى لا تتوقف الكلمة أو تومض
        const waitMs = Math.max(20, Math.ceil(55 - elapsed));
        predictionTrailingTimerRef.current = window.setTimeout(() => {
          predictionTrailingTimerRef.current = null;
          lastPredictionRefreshAtRef.current = performance.now();
          refreshPredictionsRef.current(false);
        }, waitMs);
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
      if (e.isTrusted) {
        // Guard against physical key + virtual pointer hold double-firing
        lastPhysicalRepeatKeyAtRef.current = performance.now();
        stopUnifiedHoldRef.current();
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
      if (e.key === 'Enter' || e.key === ' ') {
        if (e.isTrusted && !e.ctrlKey && !e.metaKey && !e.altKey) {
          learnWordRightBeforeCaret();
        }
        hidePredictionBarNow();
      } else if (e.key === 'Escape' || e.key === 'Tab') {
        hidePredictionBarNow();
      } else if (e.key === 'Backspace' || e.key.length === 1) {
        if (!e.ctrlKey && !e.metaKey && !e.altKey) {
          markUserTypingActivity(2000);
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
    if (!shouldAllowControlAction(`suggestion:${suggestion.text}`, 190)) return;
    playKeyClickSound('key', isSoundEnabled);
    const targetEl = ensureEditableFocus();
    if (!targetEl) return;

    const snapshot = getCaretTextSnapshot();
    const preferredLang: 'ar' | 'en' = keyboardLayer === 'letters' ? 'en' : 'ar';
    const ctx = extractTypingContext(snapshot.textBeforeCaret, preferredLang);
    const activePrefix = suggestion.actionType === 'insert-next' || ctx.isNumericPrefix ? '' : ctx.prefix;

    // تحديد الوضع الذكي لمنع تكرار الأحرف:
    // 1) وضع «استكمال الباقي»: عند التطابق التام لبداية المقترح مع الكلمة النشطة قبل المؤشر
    // 2) وضع «استبدال كامل»: عند اختلاف الهمزات/حالة الأحرف أو التصحيح الإملائي
    const isExactPrefixMatch =
      activePrefix.length > 0 &&
      suggestion.text.length >= activePrefix.length &&
      suggestion.text.startsWith(activePrefix);
    const modeKind: 'complete-remainder' | 'full-replace' | 'insert-next' =
      activePrefix.length === 0
        ? 'insert-next'
        : isExactPrefixMatch
        ? 'complete-remainder'
        : 'full-replace';

    const coreText =
      modeKind === 'complete-remainder'
        ? suggestion.text.slice(activePrefix.length)
        : suggestion.text;
    const prefixToReplace = modeKind === 'full-replace' ? activePrefix : '';

    const needsLeadingSpace =
      modeKind === 'insert-next' &&
      snapshot.textBeforeCaret.length > 0 &&
      !/[\s\u00A0(\[{«"'ـ]$/.test(snapshot.textBeforeCaret);
    const needsTrailingSpace =
      !suggestion.text.endsWith('(') &&
      !suggestion.text.endsWith('ـ') &&
      !/^[\s\u00A0)\]}»"',،؛.؟!:]/.test(snapshot.charAfterCaret);
    const textToInsert =
      (needsLeadingSpace ? ' ' : '') + coreText + (needsTrailingSpace ? ' ' : '');

    if (!textToInsert) return;

    if (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') {
      const inputEl = targetEl as HTMLInputElement | HTMLTextAreaElement;
      const start = inputEl.selectionStart ?? inputEl.value.length;
      const end = inputEl.selectionEnd ?? start;
      let replaceStart = start;
      if (
        prefixToReplace.length > 0 &&
        start >= prefixToReplace.length &&
        inputEl.value.slice(start - prefixToReplace.length, start) === prefixToReplace
      ) {
        replaceStart = start - prefixToReplace.length;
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

      if (prefixToReplace.length > 0) {
        let rangePositioned = false;
        const sc = activeRange.startContainer;
        const so = activeRange.startOffset;

        if (sc.nodeType === Node.TEXT_NODE && so >= prefixToReplace.length) {
          const textSlice = (sc.textContent || '').slice(so - prefixToReplace.length, so);
          if (textSlice === prefixToReplace) {
            const replaceRange = document.createRange();
            replaceRange.setStart(sc, so - prefixToReplace.length);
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
            let remaining = prefixToReplace.length;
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

            if (remaining === 0 && collected === prefixToReplace && startNodeFound) {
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
    queueLearnedWord(suggestion.text, 600);
    if (isLearnedDictOpen) {
      setLearnedWordsList(getLearnedWordsList());
    }
    markUserTypingActivity(2600);
    refreshPredictionsRef.current(true);
  };

  const handlePasteClipboardItem = async (text: string) => {
    if (!text) return;
    if (!shouldAllowControlAction('paste-clip-item', 320)) return;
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

    const normalizedText = text.replace(/\r\n?/g, '\n').replace(/[\u200B\uFEFF]/g, '');
    const targetEl = ensureEditableFocus();
    const isInputField = targetEl && (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA');
    const isHeaderOrFooter =
      targetEl?.id === 'word-header-editable' ||
      targetEl?.id === 'word-footer-editable' ||
      Boolean(targetEl?.closest('[data-word-target="header"], [data-word-target="footer"]'));
    const wordPageEl =
      !isInputField && !isHeaderOrFooter && targetEl
        ? ((targetEl.matches('[data-word-target="body"]')
            ? targetEl
            : targetEl.closest('[data-word-target="body"]')) as HTMLElement | null)
        : null;

    let handledByWordEditor = false;
    if (wordPageEl) {
      try {
        const virtualPasteEv = new CustomEvent('word-editor-virtual-action', {
          bubbles: false,
          cancelable: true,
          detail: { action: 'paste', text: normalizedText },
        });
        handledByWordEditor = !wordPageEl.dispatchEvent(virtualPasteEv);
      } catch {
        handledByWordEditor = false;
      }
    }

    if (!handledByWordEditor) {
      insertCharacterAtCaret(normalizedText);
    } else {
      syncRangeAndBookmark(wordPageEl!, true);
      scrollCaretIntoViewAboveKeyboard(wordPageEl!);
    }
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

  const learnWordRightBeforeCaret = () => {
    try {
      const sel = window.getSelection();
      let snippet = '';
      if (sel && sel.rangeCount > 0) {
        const range = sel.getRangeAt(0);
        if (range.startContainer.nodeType === Node.TEXT_NODE) {
          const text = range.startContainer.textContent || '';
          const before = text.slice(Math.max(0, range.startOffset - 48), range.startOffset);
          const match = before.match(/([\u0600-\u06FF\u0750-\u077F\u08A0-\u08FFa-zA-Z\u064B-\u065F\u0670]{2,42})$/);
          if (match) snippet = match[1];
        }
      } else {
        const activeEl = document.activeElement as HTMLInputElement | HTMLTextAreaElement | null;
        if (activeEl && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA')) {
          const pos = activeEl.selectionStart ?? activeEl.value.length;
          const before = activeEl.value.slice(Math.max(0, pos - 48), pos);
          const match = before.match(/([\u0600-\u06FF\u0750-\u077F\u08A0-\u08FFa-zA-Z\u064B-\u065F\u0670]{2,42})$/);
          if (match) snippet = match[1];
        }
      }
      if (snippet) {
        queueLearnedWord(snippet, 900);
      }
    } catch {}
  };

  const scrollCaretIntoViewAboveKeyboard = (
    targetEl: HTMLElement | null,
    opts?: { resumeAutoScroll?: boolean }
  ) => {
    // توقف فوري أثناء سحب المستخدم للشاشة يدوياً باللمس، واستئناف تلقائي عند عودة الكتابة أو انتقال المؤشر
    if ((window as any).__officeUserIsTouchDragging) return;
    if ((window as any).__officeUserIsScrolling) {
      if (opts?.resumeAutoScroll) {
        (window as any).__officeUserIsScrolling = false;
        if ((window as any).__officeUserScrollTimer) {
          window.clearTimeout((window as any).__officeUserScrollTimer);
          (window as any).__officeUserScrollTimer = null;
        }
      } else {
        return;
      }
    }
    if (!targetEl || targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') return;
    const now = performance.now();
    if (!opts?.resumeAutoScroll && now - lastScrollCaretAtRef.current < 120) return;
    lastScrollCaretAtRef.current = now;
    requestAnimationFrame(() => {
      try {
        if ((window as any).__officeUserIsTouchDragging) return;
        const sel = window.getSelection();
        if (!sel || sel.rangeCount === 0) return;
        const range = sel.getRangeAt(0);
        const rects = range.getClientRects();
        // اختيار آخر مستطيل غير فارغ لدعم الأسطر الملتفة والتشكيل العربي واتجاه RTL بدقة
        let rect: DOMRect | null = null;
        for (let i = rects.length - 1; i >= 0; i--) {
          const cand = rects[i];
          if (cand && (cand.height > 0 || cand.width > 0 || cand.top > 0)) {
            rect = cand;
            break;
          }
        }
        if (!rect) {
          rect = range.getBoundingClientRect();
        }
        const anchorEl =
          range.startContainer.nodeType === Node.ELEMENT_NODE
            ? (range.startContainer as HTMLElement)
            : range.startContainer.parentElement;

        // فحص مجاور مؤقت عند بداية سطر جديد أو تشكيل عربي بلا مستطيل عرضي
        if ((!rect || (rect.height === 0 && rect.top === 0)) && range.startContainer.nodeType === Node.TEXT_NODE) {
          const tn = range.startContainer as Text;
          const len = tn.length;
          if (len > 0) {
            const probe = document.createRange();
            const probeStart = Math.max(0, Math.min(range.startOffset > 0 ? range.startOffset - 1 : 0, len - 1));
            probe.setStart(tn, probeStart);
            probe.setEnd(tn, Math.min(len, probeStart + 1));
            const pRect = probe.getBoundingClientRect();
            if (pRect && (pRect.height > 0 || pRect.top > 0)) {
              rect = pRect;
            }
          }
        }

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

        const safeTop = Math.max(hostRect ? hostRect.top + 22 : 56, 56);
        const safeBottom = Math.min(
          hostRect ? hostRect.bottom - 18 : vvBottom - 18,
          barTop - 18,
          vvBottom - 18
        );

        let deltaY = 0;
        let deltaX = 0;
        if (rect.bottom > safeBottom || rect.top < safeTop) {
          const targetCenter = safeTop + Math.max(36, (safeBottom - safeTop) * 0.45);
          const caretCenter = (rect.top + rect.bottom) / 2;
          const candidateY = caretCenter - targetCenter;
          if (Math.abs(candidateY) > 18) {
            deltaY = candidateY;
          }
        }

        // عدم التمرير أفقياً إلا عند وجود فيض أفقي فعلي وقصّ واضح للمؤشر قرب الحافة
        if (scrollHost && hostRect && scrollHost.scrollWidth > scrollHost.clientWidth + 6) {
          if (rect.left < hostRect.left + 8) {
            const candidateX = rect.left - (hostRect.left + 28);
            if (Math.abs(candidateX) > 20) deltaX = candidateX;
          } else if (rect.right > hostRect.right - 8) {
            const candidateX = rect.right - (hostRect.right - 28);
            if (Math.abs(candidateX) > 20) deltaX = candidateX;
          }
        }

        if (deltaY !== 0 || deltaX !== 0) {
          if (scrollHost) {
            (window as any).__officeAutoScrollingCaret = true;
            if ((window as any).__officeAutoScrollTimer) {
              window.clearTimeout((window as any).__officeAutoScrollTimer);
            }
            if (autoScrollCaretTimerRef.current !== null) {
              window.clearTimeout(autoScrollCaretTimerRef.current);
            }
            scrollHost.scrollBy({
              top: deltaY,
              left: deltaX,
              behavior: 'auto',
            });
            const timerId = window.setTimeout(() => {
              (window as any).__officeAutoScrollingCaret = false;
              (window as any).__officeAutoScrollTimer = null;
              autoScrollCaretTimerRef.current = null;
            }, 120);
            (window as any).__officeAutoScrollTimer = timerId;
            autoScrollCaretTimerRef.current = timerId;
            return;
          }
          anchorEl?.scrollIntoView({ block: 'nearest', inline: 'nearest', behavior: 'auto' });
        }
      } catch {
        // ignore
      }
    });
  };

  const moveCaretHorizontally = (dir: 'left' | 'right') => {
    try {
      const targetEl = ensureEditableFocus();
      if (!targetEl) return;
      playKeyClickSound('modifier', isSoundEnabled);

      if (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') {
        const inputEl = targetEl as HTMLInputElement | HTMLTextAreaElement;
        const pos = inputEl.selectionStart ?? inputEl.value.length;
        const isRtlInput = getComputedStyle(inputEl).direction === 'rtl';
        const step = dir === 'right' ? (isRtlInput ? -1 : 1) : isRtlInput ? 1 : -1;
        const nextPos = Math.max(0, Math.min(inputEl.value.length, pos + step));
        inputEl.selectionStart = inputEl.selectionEnd = nextPos;
        scheduleCaretStatusUpdate();
        return;
      }

      const sel = window.getSelection();
      if (!sel || sel.rangeCount === 0) return;
      const extend = shiftActive || isPhysicalModifierActive.shift;
      const anySel = sel as Selection & {
        modify?: (alter: string, direction: string, granularity: string) => void;
      };
      if (typeof anySel.modify === 'function') {
        anySel.modify(
          extend ? 'extend' : 'move',
          dir === 'left' ? 'left' : 'right',
          ctrlActive || isPhysicalModifierActive.ctrl ? 'word' : 'character'
        );
      }
      scheduleCaretStatusUpdate();
      scheduleBookmarkSync(targetEl);
      scrollCaretIntoViewAboveKeyboard(targetEl, { resumeAutoScroll: true });
    } catch {}
  };

  const ensureEditableCaretIntegrity = (targetEl: HTMLElement) => {
    if (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') return;
    const sel = window.getSelection();
    if (!sel) return;

    const stripZW = (s: string | null | undefined) => (s || '').replace(/[\u200B\uFEFF]/g, '');

    if (
      targetEl.children.length === 0 &&
      !stripZW(targetEl.textContent).trim() &&
      !targetEl.querySelector('img, table, hr, br, svg, [data-word-shape]')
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
        !stripZW(block.textContent).length &&
        !block.querySelector('img, table, hr, br, svg, [data-word-shape]')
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

  const stabilizeCaretAfterTextEmptied = (
    targetEl: HTMLElement,
    emptyTextNode: Text,
    sel: Selection
  ) => {
    const parentEl = emptyTextNode.parentElement;
    const enclosingBlock = (parentEl?.closest('p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote, pre') as HTMLElement | null);
    const scopeRoot = enclosingBlock && targetEl.contains(enclosingBlock) ? enclosingBlock : targetEl;
    const stripZW = (s: string | null | undefined) => (s || '').replace(/[\u200B\uFEFF]/g, '');

    // If the entire enclosing block now has no visible text or media, replace dead inline wrappers with a clean <br>
    if (
      enclosingBlock &&
      targetEl.contains(enclosingBlock) &&
      !stripZW(enclosingBlock.textContent).length &&
      !enclosingBlock.querySelector('img, table, hr, svg, [data-word-shape], .word-shape-wrapper')
    ) {
      enclosingBlock.innerHTML = '<br>';
      try {
        const nextR = document.createRange();
        nextR.setStart(enclosingBlock, 0);
        nextR.collapse(true);
        sel.removeAllRanges();
        sel.addRange(nextR);
      } catch {}
      return;
    }

    // Locate closest preceding and following non-empty text nodes inside scopeRoot before removing the dead node
    let prevText: Text | null = null;
    let nextText: Text | null = null;
    let seenTarget = false;
    try {
      const walker = document.createTreeWalker(scopeRoot, NodeFilter.SHOW_TEXT, null);
      let node: Node | null;
      while ((node = walker.nextNode())) {
        if (node === emptyTextNode) {
          seenTarget = true;
          continue;
        }
        const t = node as Text;
        if ((t.nodeValue || '').length === 0) continue;
        if (!seenTarget) {
          prevText = t;
        } else if (!nextText) {
          nextText = t;
          break;
        }
      }
    } catch {}

    const fallbackParent = emptyTextNode.parentNode;
    const fallbackIdx = fallbackParent
      ? Array.from(fallbackParent.childNodes).indexOf(emptyTextNode)
      : 0;

    // Remove the empty text node and prune any now-empty inline formatting wrapper around it
    try {
      let pruneNode: Node | null = emptyTextNode;
      while (pruneNode && pruneNode !== scopeRoot) {
        const parent = pruneNode.parentNode;
        if (!parent) break;
        if (pruneNode.nodeType === Node.TEXT_NODE) {
          if ((pruneNode.nodeValue || '').length === 0) {
            parent.removeChild(pruneNode);
            pruneNode = parent;
            continue;
          }
          break;
        }
        const el = pruneNode as HTMLElement;
        const isInlineWrapper = /^(SPAN|B|STRONG|I|EM|U|S|STRIKE|MARK|FONT|SUB|SUP|SMALL)$/.test(el.tagName);
        if (
          isInlineWrapper &&
          !el.hasAttribute('data-word-shape') &&
          !el.querySelector('br, img, svg, input, [data-word-shape]') &&
          !(el.textContent || '').length
        ) {
          parent.removeChild(el);
          pruneNode = parent;
          continue;
        }
        break;
      }
    } catch {}

    try {
      const nextR = document.createRange();
      if (prevText && scopeRoot.contains(prevText)) {
        nextR.setStart(prevText, (prevText.nodeValue || '').length);
        nextR.collapse(true);
      } else if (nextText && scopeRoot.contains(nextText)) {
        nextR.setStart(nextText, 0);
        nextR.collapse(true);
      } else if (fallbackParent && scopeRoot.contains(fallbackParent)) {
        nextR.setStart(fallbackParent, Math.max(0, Math.min(fallbackIdx, fallbackParent.childNodes.length)));
        nextR.collapse(true);
      } else {
        nextR.setStart(scopeRoot, 0);
        nextR.collapse(true);
      }
      sel.removeAllRanges();
      sel.addRange(nextR);
    } catch {}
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
      let cursor = offset;
      // Skip ALL consecutive invisible zero-width joiners/BOM so one tap never feels stuck
      while (cursor > 0) {
        const c = txt.charCodeAt(cursor - 1);
        if (c === 0x200b || c === 0xfeff) {
          cursor--;
        } else {
          break;
        }
      }
      if (cursor === 0) {
        return offset;
      }
      const isCombiningOrTashkeel = (chCode: number): boolean =>
        (chCode >= 0x0610 && chCode <= 0x061a) ||
        (chCode >= 0x064b && chCode <= 0x065f) ||
        chCode === 0x0670 ||
        (chCode >= 0x06d6 && chCode <= 0x06dc) ||
        (chCode >= 0x06df && chCode <= 0x06e4) ||
        (chCode >= 0x06e7 && chCode <= 0x06e8) ||
        (chCode >= 0x06ea && chCode <= 0x06ed) ||
        (chCode >= 0x0300 && chCode <= 0x036f) ||
        (chCode >= 0xfe00 && chCode <= 0xfe0f) ||
        chCode === 0x200d;

      // Consume ALL consecutive Arabic combining diacritics (Tashkeel) attached to the base character
      while (cursor > 0 && isCombiningOrTashkeel(txt.charCodeAt(cursor - 1))) {
        cursor -= 1;
      }
      if (cursor === 0) {
        return offset;
      }
      const code = txt.charCodeAt(cursor - 1);
      // Respect surrogate pairs (emoji / supplementary Unicode)
      if (cursor >= 2 && code >= 0xdc00 && code <= 0xdfff) {
        const cp = txt.codePointAt(cursor - 2) ?? 0;
        if (cp > 0xffff) {
          cursor -= 2;
          return offset - cursor;
        }
      }
      cursor -= 1;
      return offset - cursor;
    };

    if (r.startContainer.nodeType === Node.TEXT_NODE && r.startOffset > 0) {
      const tn = r.startContainer as Text;
      const txt = tn.nodeValue || '';
      const step = getDeleteStepBefore(txt, r.startOffset);
      const delFrom = Math.max(0, r.startOffset - step);
      tn.deleteData(delFrom, r.startOffset - delFrom);
      if ((tn.nodeValue || '').replace(/[\u200B\uFEFF]/g, '').length === 0 && (tn.nodeValue || '').length === 0) {
        stabilizeCaretAfterTextEmptied(targetEl, tn, sel);
      } else {
        const nextR = document.createRange();
        nextR.setStart(tn, Math.min(delFrom, (tn.nodeValue || '').length));
        nextR.collapse(true);
        sel.removeAllRanges();
        sel.addRange(nextR);
      }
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
        if ((tn.nodeValue || '').length === 0) {
          stabilizeCaretAfterTextEmptied(targetEl, tn, sel);
        } else {
          const nextR = document.createRange();
          nextR.setStart(tn, Math.min(delFrom, (tn.nodeValue || '').length));
          nextR.collapse(true);
          sel.removeAllRanges();
          sel.addRange(nextR);
        }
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
      if (
        prevBlk.tagName !== 'TABLE' &&
        prevBlk.tagName !== 'HR' &&
        !prevBlk.hasAttribute('data-manual') &&
        !prevBlk.hasAttribute('data-word-shape') &&
        !prevBlk.classList.contains('word-shape-wrapper') &&
        !prevBlk.classList.contains('word-image-wrapper')
      ) {
        const prevLeaf =
          (prevBlk.tagName === 'UL' || prevBlk.tagName === 'OL') && prevBlk.lastElementChild
            ? (prevBlk.lastElementChild as HTMLElement)
            : prevBlk;
        if (!(prevLeaf.textContent || '').replace(/[\u200B\uFEFF]/g, '').length) {
          prevLeaf.querySelectorAll('br').forEach((br) => br.remove());
        }
        const seamOffset = measureLogicalLenBefore(prevLeaf, prevLeaf, prevLeaf.childNodes.length);
        while (enclosingBlock.firstChild) {
          prevLeaf.appendChild(enclosingBlock.firstChild);
        }
        prevLeaf.normalize();
        if (!(prevLeaf.textContent || '').replace(/[\u200B\uFEFF]/g, '').length && !prevLeaf.querySelector('img, table, br')) {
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
    // مسار سريع مباشر: إذا كان المؤشر الحي جاهزاً داخل عنصر تحرير نشط نتجنب استعادة التركيز أو قراءة النطاقات القديمة
    let targetEl: HTMLElement | null = null;
    const activeEl = document.activeElement as HTMLElement | null;
    if (
      activeEl &&
      activeEl.isConnected &&
      (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA') &&
      !activeEl.closest('#unified-status-bar') &&
      !activeEl.closest('[data-virtual-keyboard-strip="true"]')
    ) {
      targetEl = activeEl;
    } else if (
      activeEl &&
      activeEl.isConnected &&
      activeEl.isContentEditable &&
      !activeEl.closest('#unified-status-bar') &&
      !activeEl.closest('[data-virtual-keyboard-strip="true"]')
    ) {
      const liveSel = window.getSelection();
      if (liveSel && liveSel.rangeCount > 0 && activeEl.contains(liveSel.getRangeAt(0).startContainer)) {
        targetEl = activeEl;
      }
    }
    if (!targetEl) {
      targetEl = ensureEditableFocus();
    }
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

    // مسار إدخال مباشر وخفيف عبر TextNode/Range دون استدعاء execCommand البطيء أو إعادة رسم الصفحات الأخرى
    const sel = window.getSelection();
    if (sel) {
      let range: Range;
      if (sel.rangeCount > 0 && targetEl.contains(sel.getRangeAt(0).startContainer)) {
        range = sel.getRangeAt(0);
      } else {
        range = document.createRange();
        range.selectNodeContents(targetEl);
        range.collapse(false);
      }

      if (range.collapsed && range.startContainer.nodeType === Node.TEXT_NODE) {
        const tn = range.startContainer as Text;
        const off = Math.max(0, Math.min(range.startOffset, tn.length));
        tn.insertData(off, textToInsert);
        range.setStart(tn, off + textToInsert.length);
        range.collapse(true);
        sel.removeAllRanges();
        sel.addRange(range);
        inserted = true;
      } else {
        if (!range.collapsed) {
          range.deleteContents();
        }
        const textNode = document.createTextNode(textToInsert);
        range.insertNode(textNode);
        range.setStartAfter(textNode);
        range.collapse(true);
        sel.removeAllRanges();
        sel.addRange(range);
        inserted = true;
      }

      if (inserted) {
        try {
          targetEl.dispatchEvent(
            new InputEvent('input', {
              bubbles: true,
              inputType: 'insertText',
              data: textToInsert,
            })
          );
        } catch {
          targetEl.dispatchEvent(new Event('input', { bubbles: true }));
        }
      }
    }

    // تأجيل تحديث شريط «موضع» والمؤشر المرجعي والتمرير لما بعد توقف الكتابة (debounce) لمنع إعادة حساب التخطيط على كل ضغطة
    scheduleDeferredUiAfterInput(targetEl);

    return inserted;
  };

  const insertTatweelFast = (fromRepeat = false): boolean => {
    const now = performance.now();
    if (!fromRepeat && now < tatweelLockUntilRef.current) {
      return false;
    }
    tatweelLockUntilRef.current = now + (fromRepeat ? 28 : 42);

    // تشغيل الصوت بشكل مستقل وغير حاجب، وبمعدل مخفف أثناء الضغط المطوّل
    if (!fromRepeat || now - lastTatweelSoundAtRef.current >= 95) {
      lastTatweelSoundAtRef.current = now;
      playKeyClickSound('key', isSoundEnabled);
    }

    let targetEl: HTMLElement | null = null;
    const activeEl = document.activeElement as HTMLElement | null;
    if (
      activeEl &&
      activeEl.isConnected &&
      activeEl.isContentEditable &&
      !activeEl.closest('#unified-status-bar') &&
      !activeEl.closest('[data-virtual-keyboard-strip="true"]')
    ) {
      targetEl = activeEl;
    } else if (
      activeEl &&
      activeEl.isConnected &&
      (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA') &&
      !activeEl.closest('#unified-status-bar') &&
      !activeEl.closest('[data-virtual-keyboard-strip="true"]')
    ) {
      targetEl = activeEl;
    } else {
      targetEl = lastEditableElRef.current?.isConnected ? lastEditableElRef.current : ensureEditableFocus();
    }
    if (!targetEl) return false;

    if (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') {
      return insertCharacterAtCaret('\u0640');
    }

    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) {
      return insertCharacterAtCaret('\u0640');
    }
    const range = sel.getRangeAt(0);
    if (!targetEl.contains(range.startContainer)) {
      return insertCharacterAtCaret('\u0640');
    }

    if (range.collapsed && range.startContainer.nodeType === Node.TEXT_NODE) {
      const tn = range.startContainer as Text;
      const off = Math.max(0, Math.min(range.startOffset, tn.length));
      tn.insertData(off, '\u0640');
      range.setStart(tn, off + 1);
      range.collapse(true);
      sel.removeAllRanges();
      sel.addRange(range);
    } else {
      if (!range.collapsed) {
        range.deleteContents();
      }
      const tn = document.createTextNode('\u0640');
      range.insertNode(tn);
      range.setStartAfter(tn);
      range.collapse(true);
      sel.removeAllRanges();
      sel.addRange(range);
    }

    try {
      targetEl.dispatchEvent(
        new InputEvent('input', {
          bubbles: true,
          inputType: 'insertText',
          data: '\u0640',
        })
      );
    } catch {
      targetEl.dispatchEvent(new Event('input', { bubbles: true }));
    }

    scheduleDeferredUiAfterInput(targetEl);
    return true;
  };

  const handleVirtualKeyClick = (char: string) => {
    const nowTs = performance.now();
    const lastKey = lastDispatchedVirtualKeyRef.current;
    if (lastKey.key === char && nowTs - lastKey.at < 40) {
      return;
    }
    lastDispatchedVirtualKeyRef.current = { key: char, at: nowTs };

    const lowerChar = char.toLowerCase();

    if (ctrlActive || isPhysicalModifierActive.ctrl) {
      if (lowerChar === '1' || lowerChar === '١') {
        triggerShortcutAction(mode === 'excel' ? 'excelFormatCells' : 'lineSpacing_1');
        return;
      }
      if ((lowerChar === '2' || lowerChar === '٢') && mode === 'word') {
        triggerShortcutAction('lineSpacing_2');
        return;
      }
      if (lowerChar === '0' || lowerChar === '٠') {
        triggerShortcutAction('zoomReset');
        return;
      }
      if (lowerChar === '+' || lowerChar === '=') {
        triggerShortcutAction(mode === 'excel' && (altActive || isPhysicalModifierActive.alt) ? 'excelAutoSum' : 'zoomIn');
        return;
      }
      if (lowerChar === '-') {
        triggerShortcutAction('zoomOut');
        return;
      }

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
        h: 'replace',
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
      if (mode === 'word') {
        if (mappedAlt === 'd' || lowerChar === 'ي') {
          triggerShortcutAction('toggleDirection');
          return;
        }
        if (mappedAlt === 'q' || lowerChar === 'ض') {
          triggerShortcutAction('quickMenu');
          return;
        }
      }
      if (mode === 'excel') {
        if (lowerChar === '=' || lowerChar === '+') {
          triggerShortcutAction('excelAutoSum');
          return;
        }
        const excelAltMap: Record<string, string> = {
          h: 'excelTab_home',
          ا: 'excelTab_home',
          n: 'excelTab_insert',
          ى: 'excelTab_insert',
          m: 'excelTab_formulas',
          ة: 'excelTab_formulas',
          a: 'excelTab_data',
          ش: 'excelTab_data',
          w: 'excelTab_view',
          ص: 'excelTab_view',
          p: 'excelTab_layout',
          ح: 'excelTab_layout',
          f: 'excelTab_file',
          ب: 'excelTab_file',
        };
        const excelTabAction = excelAltMap[lowerChar] || excelAltMap[mappedAlt];
        if (excelTabAction) {
          triggerShortcutAction(excelTabAction);
          return;
        }
      }
    }

    playKeyClickSound('key', isSoundEnabled);
    insertCharacterAtCaret(char);
    if (isPredictionBarEnabled) {
      if (char === ' ' || char === '\n') {
        hidePredictionBarNow();
      } else {
        markUserTypingActivity(2000);
        schedulePredictionRefresh(false);
      }
    }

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
    deleteLockUntilRef.current = now + (fromRepeat ? 35 : 90);
    // عزل صوت Web Audio API عن مؤقت الضغط المطوّل لتجنّب تراكم المهام الدقيقة أثناء الحذف السريع
    if (!fromRepeat || now - lastDeleteSoundAtRef.current >= 95) {
      lastDeleteSoundAtRef.current = now;
      playKeyClickSound('delete', isSoundEnabled);
    }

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

      // الاعتماد حصرياً على المؤشر الحي اللحظي (window.getSelection().getRangeAt(0)) دون أي استعادة لـ savedRange أو تعديل على Selection
      const liveSelBefore = window.getSelection();
      let targetEl: HTMLElement | null = null;
      if (liveSelBefore && liveSelBefore.rangeCount > 0) {
        const startNode = liveSelBefore.getRangeAt(0).startContainer;
        const startEl =
          startNode.nodeType === Node.ELEMENT_NODE
            ? (startNode as HTMLElement)
            : startNode.parentElement;
        const ceHost = startEl?.closest('[contenteditable="true"]') as HTMLElement | null;
        if (
          ceHost &&
          !ceHost.closest('#unified-status-bar') &&
          !ceHost.closest('[data-virtual-keyboard-strip="true"]')
        ) {
          targetEl = ceHost;
        }
      }
      if (!targetEl) {
        const activeEl = document.activeElement as HTMLElement | null;
        if (
          activeEl &&
          (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA') &&
          !activeEl.closest('#unified-status-bar') &&
          !activeEl.closest('[data-virtual-keyboard-strip="true"]')
        ) {
          targetEl = activeEl;
        }
      }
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
        if (isPredictionBarEnabled) {
          markUserTypingActivity(2500);
          requestAnimationFrame(() => refreshPredictionsRef.current(false));
        }
        return;
      }

      // في وضع التحرير contenteditable: تمرير الحذف مباشرة إلى deleteAtLiveCaret دون لمس Selection مسبقاً
      let handledByWordEditor = false;
      try {
        const virtualDelEv = new CustomEvent('word-editor-virtual-action', {
          bubbles: false,
          cancelable: true,
          detail: {
            action: 'delete',
            fromRepeat,
            forceWordDelete: isCtrlDelete,
          },
        });
        handledByWordEditor = !targetEl.dispatchEvent(virtualDelEv);
      } catch {
        handledByWordEditor = false;
      }

      if (!handledByWordEditor) {
        const freshSel = window.getSelection();
        if (freshSel && freshSel.rangeCount > 0 && !freshSel.isCollapsed && freshSel.toString().length > 0) {
          const range = freshSel.getRangeAt(0);
          range.deleteContents();
          range.collapse(true);
          freshSel.removeAllRanges();
          freshSel.addRange(range);
          ensureEditableCaretIntegrity(targetEl);
          dispatchEditableInput(targetEl, 'deleteContentBackward');
        } else if (isCtrlDelete && freshSel && freshSel.rangeCount > 0) {
          try {
            performSmartBackwardWordDelete(targetEl, freshSel);
            ensureEditableCaretIntegrity(targetEl);
            dispatchEditableInput(targetEl, 'deleteWordBackward');
          } catch {}
        } else if (freshSel) {
          performManualBackwardDelete(targetEl, freshSel);
          ensureEditableCaretIntegrity(targetEl);
          dispatchEditableInput(targetEl, 'deleteContentBackward');
        }
      }

      if (ctrlActive && !isStickyMode && !fromRepeat) setCtrlActive(false);
      if (!fromRepeat && hasActiveSelection) {
        setHasActiveSelection(false);
      }
      scheduleDeferredUiAfterInput(targetEl);
      if (isPredictionBarEnabled && !fromRepeat) {
        markUserTypingActivity(1800);
        schedulePredictionRefresh(false);
      }
    } finally {
      isDeletingRef.current = false;
    }
  };

  const stopUnifiedHold = (pointerId?: number) => {
    const active = unifiedHoldRef.current;
    if (!active) return;
    if (pointerId !== undefined && active.pointerId !== pointerId) return;

    if (active.delayTimer !== null) {
      window.clearTimeout(active.delayTimer);
      active.delayTimer = null;
    }
    if (active.intervalTimer !== null) {
      window.clearInterval(active.intervalTimer);
      active.intervalTimer = null;
    }

    const { kind, targetEl } = active;
    unifiedHoldRef.current = null;
    deleteHoldActiveRef.current = false;
    deleteRepeatCountRef.current = 0;
    clearDeleteHoldTimers();

    const resolvedTarget =
      (targetEl && targetEl.isConnected ? targetEl : null) ||
      deleteLastTargetElRef.current ||
      lastEditableElRef.current;
    // عدم إطلاق syncLinkedDocumentFlow المتزامن عند رفع الإصبع عن كل حرف/مسافة/تطويل/حذف؛
    // يتكفّل مسار handleInput المؤجّل (450ms) في WordEditor بالمزامنة الكاملة بعد توقف الكتابة.
    if (resolvedTarget && resolvedTarget.isConnected) {
      scheduleDeferredUiAfterInput(resolvedTarget);
    }
    deleteLastTargetElRef.current = null;
  };
  stopUnifiedHoldRef.current = stopUnifiedHold;

  const startUnifiedHold = (
    kind: 'delete' | 'space' | 'enter' | 'tatweel' | 'arrowLeft' | 'arrowRight' | 'char',
    pointerId: number,
    startX: number,
    startY: number,
    char?: string
  ) => {
    // Strictly cancel any previously running hold so two intervals can never overlap
    stopUnifiedHold();
    // Guard against double-firing right after a physical key repeat
    if (performance.now() - lastPhysicalRepeatKeyAtRef.current < 45) return;

    const runStep = (isRepeat: boolean) => {
      if (longPressPopupRef.current) {
        stopUnifiedHold();
        return;
      }
      if (kind === 'delete') {
        const repeatCount = unifiedHoldRef.current?.repeatCount ?? 0;
        const isAcceleratedWordPhase = isRepeat && repeatCount > 14;
        if (isAcceleratedWordPhase && repeatCount % 2 === 1) {
          return;
        }
        handleVirtualDeleteClick({
          fromRepeat: isRepeat,
          forceWordDelete: isAcceleratedWordPhase,
        });
      } else if (kind === 'space') {
        if (!isRepeat) {
          learnWordRightBeforeCaret();
        }
        playKeyClickSound('space', isSoundEnabled);
        insertCharacterAtCaret(' ');
        if (isPredictionBarEnabled) {
          hidePredictionBarNow();
        }
      } else if (kind === 'enter') {
        handleVirtualEnterClick();
      } else if (kind === 'arrowLeft') {
        moveCaretHorizontally('left');
      } else if (kind === 'arrowRight') {
        moveCaretHorizontally('right');
      } else if (kind === 'char' && char) {
        playKeyClickSound('key', isSoundEnabled);
        insertCharacterAtCaret(char);
        if (isPredictionBarEnabled) {
          if (char === ' ' || char === '\n') {
            hidePredictionBarNow();
          } else {
            markUserTypingActivity(2000);
            schedulePredictionRefresh(false);
          }
        }
      } else {
        insertTatweelFast(isRepeat);
      }
    };

    const delayMs =
      kind === 'delete'
        ? 340
        : kind === 'enter'
        ? 360
        : kind === 'arrowLeft' || kind === 'arrowRight'
        ? 320
        : kind === 'char'
        ? 390
        : 350;
    const intervalMs =
      kind === 'delete'
        ? 68
        : kind === 'enter'
        ? 115
        : kind === 'arrowLeft' || kind === 'arrowRight'
        ? 62
        : kind === 'space'
        ? 88
        : kind === 'char'
        ? 76
        : 78;

    const targetEl = resolveActiveEditableAndRange().targetEl;
    unifiedHoldRef.current = {
      kind,
      pointerId,
      startX,
      startY,
      delayTimer: null,
      intervalTimer: null,
      repeatCount: 0,
      targetEl,
      char,
    };
    if (kind === 'delete') {
      deleteHoldActiveRef.current = true;
      deleteRepeatCountRef.current = 0;
      deleteLastTargetElRef.current = targetEl;
    }

    runStep(false);

    if (!unifiedHoldRef.current || unifiedHoldRef.current.pointerId !== pointerId) return;
    unifiedHoldRef.current.delayTimer = window.setTimeout(() => {
      const current = unifiedHoldRef.current;
      if (!current || current.pointerId !== pointerId || longPressPopupRef.current) return;
      current.delayTimer = null;
      current.intervalTimer = window.setInterval(() => {
        const cur = unifiedHoldRef.current;
        if (!cur || cur.pointerId !== pointerId || longPressPopupRef.current) {
          stopUnifiedHold();
          return;
        }
        cur.repeatCount += 1;
        if (kind === 'delete') {
          deleteRepeatCountRef.current = cur.repeatCount;
        }
        runStep(true);
      }, intervalMs);
    }, delayMs);
  };

  const stopDeleteHold = (pointerId?: number) => {
    stopUnifiedHold(pointerId);
  };
  stopDeleteHoldRef.current = stopDeleteHold;

  const startDeleteHold = (pointerId = -1, startX = 0, startY = 0) => {
    const now = performance.now();
    if (deleteHoldActiveRef.current || now < deleteLockUntilRef.current) {
      return;
    }
    startUnifiedHold('delete', pointerId, startX, startY);
  };

  const handleVirtualTabClick = () => {
    if (!shouldAllowControlAction('tab', 160)) return;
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
    enterLockUntilRef.current = now + 110;
    learnWordRightBeforeCaret();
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
        scheduleCaretStatusUpdate();
      });
    } finally {
      isEnteringRef.current = false;
    }
  };

  const handleInsertSpace = (e?: React.SyntheticEvent) => {
    e?.preventDefault();
    if (!shouldAllowControlAction('space', 55)) return;
    learnWordRightBeforeCaret();
    playKeyClickSound('space', isSoundEnabled);
    insertCharacterAtCaret(' ');
    if (isPredictionBarEnabled) {
      hidePredictionBarNow();
    }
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
    const effectiveCtrl = ctrlActive || isPhysicalModifierActive.ctrl;
    const effectiveAlt = altActive || isPhysicalModifierActive.alt;
    const effectiveShift = shiftActive || isPhysicalModifierActive.shift;
    const shouldAutoSwitchQwerty =
      keyboardLayer === 'arabic' && (effectiveCtrl || effectiveAlt || effectiveShift);
    const displayLayer: KeyboardLayerId = shouldAutoSwitchQwerty ? 'letters' : keyboardLayer;

    const controlBtnBase = isDark
      ? 'bg-gradient-to-b from-slate-700/95 via-slate-800/98 to-slate-900 hover:from-slate-600 hover:to-slate-800 active:from-slate-800 active:to-slate-900 text-slate-100 border-slate-600/90 border-b-[3.5px] sm:border-b-[4px] border-b-[#020617] shadow-[inset_0_1.5px_0_rgba(255,255,255,0.14),0_2px_0_rgba(2,6,23,0.68)] transition-transform duration-[40ms] will-change-transform active:translate-y-[2px]'
      : 'bg-gradient-to-b from-white via-[#f1f5f9] to-[#dce4ee] hover:from-white hover:to-[#e2e8f0] active:from-[#e2e8f0] active:to-[#cbd5e1] text-slate-900 border-slate-300 border-b-[3.5px] sm:border-b-[4px] border-b-slate-400 shadow-[inset_0_1.5px_0_rgba(255,255,255,1),0_2px_0_rgba(100,116,139,0.25)] transition-transform duration-[40ms] will-change-transform active:translate-y-[2px]';

    const hasActivePredictionContent =
      isActivelyTyping &&
      activeTypingPrefix.trim().length > 0 &&
      typingSuggestions.length > 0;
    const isPredictionBarVisible =
      !isClipboardPanelOpen && !isLearnedDictOpen && isPredictionBarEnabled && hasActivePredictionContent;
    const isLettersOrArabicLayer = displayLayer === 'letters' || displayLayer === 'arabic';
    const threeRowLayerSpec = THREE_ROW_LAYERS[displayLayer as ThreeRowLayerId];
    // ارتفاع مريح وزوايا موحّدة وتباين واضح بين المفاتيح العربية والحروف الإنجليزية المصغّرة
    const keyHeightClass = 'h-[58px] sm:h-[62px]';
    const letterKeyButtonClass = isDark
      ? `flex-1 min-w-0 ${keyHeightClass} px-[2px] sm:px-2 bg-gradient-to-b from-slate-600/95 via-slate-800/98 to-slate-900 active:from-blue-600 active:to-blue-700 active:text-white active:border-blue-400 active:translate-y-[2px] active:scale-[0.97] text-slate-50 rounded-[10px] font-bold text-[22px] sm:text-[24px] leading-none antialiased shadow-[inset_0_1px_0_rgba(255,255,255,0.22),0_2px_0_rgba(2,6,23,0.72)] transition-transform duration-[40ms] will-change-transform cursor-pointer flex items-center justify-center border border-slate-500/80 border-b-[3px] border-b-[#020617]`
      : `flex-1 min-w-0 ${keyHeightClass} px-[2px] sm:px-2 bg-gradient-to-b from-white via-[#fcfdff] to-[#e6eef8] active:from-blue-600 active:to-blue-700 active:text-white active:border-blue-500 active:translate-y-[2px] active:scale-[0.97] text-slate-950 rounded-[10px] font-bold text-[22px] sm:text-[24px] leading-none antialiased shadow-[inset_0_1px_0_rgba(255,255,255,1),0_2px_0_rgba(100,116,139,0.22)] transition-transform duration-[40ms] will-change-transform cursor-pointer flex items-center justify-center border border-slate-300/90 border-b-[3px] border-b-slate-400/90`;
    const symbolThreeRowKeyClass = isDark
      ? `w-full min-w-0 ${keyHeightClass} px-[2px] bg-gradient-to-b from-slate-600/95 via-slate-800/98 to-slate-900 active:from-blue-600 active:to-blue-700 active:text-white active:border-blue-400 active:translate-y-[2px] active:scale-[0.97] text-slate-50 rounded-[10px] font-bold text-[18px] sm:text-[21px] leading-none antialiased shadow-[inset_0_1px_0_rgba(255,255,255,0.22),0_2px_0_rgba(2,6,23,0.72)] transition-transform duration-[40ms] will-change-transform cursor-pointer flex items-center justify-center border border-slate-500/80 border-b-[3px] border-b-[#020617]`
      : `w-full min-w-0 ${keyHeightClass} px-[2px] bg-gradient-to-b from-white via-[#fcfdff] to-[#e6eef8] active:from-blue-600 active:to-blue-700 active:text-white active:border-blue-500 active:translate-y-[2px] active:scale-[0.97] text-slate-950 rounded-[10px] font-bold text-[18px] sm:text-[21px] leading-none antialiased shadow-[inset_0_1px_0_rgba(255,255,255,1),0_2px_0_rgba(100,116,139,0.22)] transition-transform duration-[40ms] will-change-transform cursor-pointer flex items-center justify-center border border-slate-300/90 border-b-[3px] border-b-slate-400/90`;

    const isFloating = keyboardLayoutMode === 'floating';
    const floatingDims = getEstimatedFloatingDims(isPredictionBarVisible, isTopBarHidden);
    const clampedFloating = clampFloatingPos(
      floatingPos.x,
      floatingPos.y,
      floatingDims.width,
      floatingDims.height,
      isTopBarHidden ? 28 : 8
    );

    // ارتفاع تلقائي للوحة المثبتة يستوعب صفوف الأحرف المرتفعة بسلاسة مع حد أقصى يحمي صفحة A4 وشريط الحالة السفلي
    const dockedClipboardHeight = isTopBarHidden
      ? 'min(6.4cm, calc(100dvh - 1.0cm - 44px))'
      : 'min(7.5cm, calc(100dvh - 1.0cm - 44px))';
    const dockedMaxHeight = 'calc(100dvh - 1.0cm - 44px)';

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
        ref={keyboardStripRef}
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
              : 'fixed left-0 right-0 z-[60] flex flex-col select-none no-print overflow-visible bg-transparent border-0 shadow-none'
            : isFloating
            ? `fixed z-[65] rounded-[18px] border flex flex-col select-none no-print overflow-hidden ${
                isDraggingFloatingKeyboard ? 'shadow-[0_24px_60px_rgba(15,23,42,0.52)] ring-2 ring-sky-400/75' : 'shadow-[0_18px_46px_rgba(15,23,42,0.36)]'
              } ${
                isDark
                  ? 'bg-[#0b1120]/[0.98] border-slate-600/80 text-slate-100'
                  : 'bg-slate-200/[0.98] border-slate-300/95 text-slate-900'
              }`
            : `fixed left-0 right-0 z-[60] border-t flex flex-col select-none no-print overflow-visible ${
                isDark
                  ? 'bg-[#0b1120]/[0.98] border-slate-700/90 text-slate-100 shadow-[0_-6px_22px_rgba(0,0,0,0.42)]'
                  : 'bg-slate-200/[0.98] border-slate-300/95 text-slate-900 shadow-[0_-4px_16px_rgba(15,23,42,0.12)]'
              }`
        }
        style={
          isFloating
            ? {
                left: `${clampedFloating.x}px`,
                top: `${clampedFloating.y}px`,
                width: `${floatingDims.width}px`,
                height: isClipboardPanelOpen ? `${floatingDims.height}px` : `${floatingDims.height}px`,
                maxWidth: 'calc(100vw - 16px)',
                maxHeight: 'calc(100dvh - 68px)',
                contain: 'layout style',
                ...(isTransparentGapsMode ? { backgroundColor: 'transparent' } : {}),
              }
            : {
                height: isClipboardPanelOpen || isLearnedDictOpen ? dockedClipboardHeight : 'auto',
                maxHeight: dockedMaxHeight,
                bottom: `calc(1.0cm + ${effectiveKeyboardHeight}px)`,
                contain: 'layout style',
                ...(isTransparentGapsMode ? { backgroundColor: 'transparent' } : {}),
              }
        }
        onMouseDown={(e) => e.preventDefault()}
      >
        {/* مؤشر تتبع مدمج ونظيف للمؤشر (يُحدّث مباشرة عبر refs دون إعادة تصيير React) */}
        <div
          className={`flex items-center justify-between h-[20px] px-2.5 text-[10px] font-mono select-none shrink-0 border-b ${
            isTransparentGapsMode
              ? 'bg-transparent border-0 text-slate-700 dark:text-slate-200'
              : isDark
              ? 'bg-slate-900/95 border-slate-800 text-slate-300'
              : 'bg-slate-100/95 border-slate-300/80 text-slate-600'
          }`}
          dir="rtl"
        >
          <div className="flex items-center gap-2">
            <span>ص <strong ref={caretPageDomRef} className="font-bold">1</strong></span>
            <span className="opacity-40">|</span>
            <span ref={caretDirDomRef} className="font-bold tracking-wide">RTL</span>
          </div>
          <div className="flex items-center gap-1.5">
            <span>موضع <strong ref={caretPosDomRef} className="font-bold">0</strong></span>
          </div>
        </div>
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
              data-keyboard-prediction-quick-toggle="true"
              onMouseDown={(e) => e.preventDefault()}
              onClick={togglePredictionBarEnabled}
              aria-pressed={isPredictionBarEnabled}
              aria-label={isPredictionBarEnabled ? 'إخفاء شريط التنبؤ' : 'إظهار شريط التنبؤ'}
              title={isPredictionBarEnabled ? 'إخفاء شريط التنبؤ واقتراح الكلمات' : 'إظهار شريط التنبؤ واقتراح الكلمات'}
              className={`h-[20px] px-1.5 rounded-t-lg border border-b-0 flex items-center gap-0.5 text-[9.5px] font-extrabold transition cursor-pointer touch-manipulation shadow-sm ${
                isPredictionBarEnabled
                  ? isDark
                    ? 'bg-amber-900 border-amber-500 text-amber-100'
                    : 'bg-amber-100 border-amber-400 text-amber-950'
                  : isDark
                  ? 'bg-slate-900 hover:bg-slate-800 border-slate-500 text-slate-300'
                  : 'bg-white hover:bg-sky-50 border-slate-400 text-slate-700'
              }`}
            >
              <Sparkles className="w-2.5 h-2.5 shrink-0" />
              <span>{isPredictionBarEnabled ? 'تنبؤ' : 'بدون تنبؤ'}</span>
            </button>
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
              onClick={() => {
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
              onClick={() => {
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
              onClick={() => {
                if (!shouldAllowControlAction('capslock', 200)) return;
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
                setIsLearnedDictOpen(false);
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

            {/* زر تشغيل/إيقاف تلميح الحرف المقابل في زاوية المفاتيح */}
            <button
              type="button"
              tabIndex={-1}
              data-keyboard-dual-hint-toggle="true"
              onMouseDown={(e) => e.preventDefault()}
              onClick={toggleDualLangHints}
              aria-pressed={showDualLangHints}
              aria-label="تلميح اللغة المقابلة"
              title={showDualLangHints ? 'إخفاء تلميح الحرف المقابل في زاوية المفاتيح' : 'إظهار تلميح الحرف المقابل في زاوية المفاتيح'}
              className={`h-[28px] px-2 rounded-md border flex items-center justify-center gap-1 text-[10px] font-extrabold transition active:scale-95 cursor-pointer shrink-0 whitespace-nowrap touch-manipulation select-none shadow-xs ${
                showDualLangHints
                  ? isDark
                    ? 'bg-indigo-700 border-indigo-400 text-white hover:bg-indigo-600'
                    : 'bg-indigo-600 border-indigo-700 text-white hover:bg-indigo-700'
                  : controlBtnBase
              }`}
            >
              <Type className="w-3 h-3 shrink-0" />
              <span>تلميح</span>
            </button>

            {/* زر إظهار/إخفاء شريط التنبؤ واقتراح الكلمات */}
            <button
              type="button"
              tabIndex={-1}
              data-keyboard-prediction-toggle="true"
              onMouseDown={(e) => e.preventDefault()}
              onClick={togglePredictionBarEnabled}
              aria-pressed={isPredictionBarEnabled}
              aria-label="إظهار أو إخفاء شريط التنبؤ"
              title={isPredictionBarEnabled ? 'إخفاء شريط التنبؤ واقتراح الكلمات لتسريع الكتابة وتوسيع المساحة' : 'إظهار شريط التنبؤ واقتراح الكلمات'}
              className={`h-[28px] px-2 rounded-md border flex items-center justify-center gap-1 text-[10px] font-extrabold transition active:scale-95 cursor-pointer shrink-0 whitespace-nowrap touch-manipulation select-none shadow-xs ${
                isPredictionBarEnabled
                  ? isDark
                    ? 'bg-amber-800 border-amber-400 text-amber-50 hover:bg-amber-700'
                    : 'bg-amber-400 border-amber-600 text-slate-950 hover:bg-amber-500'
                  : controlBtnBase
              }`}
            >
              <Sparkles className="w-3 h-3 shrink-0" />
              <span>تنبؤ</span>
            </button>

            {/* زر إدارة قاموس الكلمات المتعلّمة (يظهر فقط عند تفعيل التنبؤ) */}
            {isPredictionBarEnabled && (
              <button
                type="button"
                tabIndex={-1}
                data-keyboard-learned-dict-toggle="true"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => {
                  playKeyClickSound('modifier', isSoundEnabled);
                  setIsClipboardPanelOpen(false);
                  setIsLearnedDictOpen((prev) => {
                    const next = !prev;
                    if (next) {
                      flushLearnedWords();
                      setLearnedWordsList(getLearnedWordsList());
                      hidePredictionBarNow();
                    }
                    return next;
                  });
                }}
                aria-pressed={isLearnedDictOpen}
                aria-label="إدارة قاموس الكلمات المتعلّمة"
                title="عرض وإدارة الكلمات المستخدمة باستمرار في التنبؤ"
                className={`h-[28px] w-[28px] rounded-md border flex items-center justify-center transition active:scale-95 cursor-pointer shrink-0 touch-manipulation select-none shadow-xs ${
                  isLearnedDictOpen
                    ? 'bg-gradient-to-b from-amber-300 to-amber-400 text-slate-950 border-amber-500 ring-2 ring-amber-300'
                    : controlBtnBase
                }`}
              >
                <BookOpen className="w-3.5 h-3.5 shrink-0" />
              </button>
            )}

            {/* أسهم تحريك المؤشر أفقياً بدعم الضغط المطوّل السلس */}
            <div className="flex items-center gap-0.5 shrink-0" dir="ltr">
              <button
                type="button"
                tabIndex={-1}
                aria-label="تحريك المؤشر يساراً"
                title="تحريك المؤشر لليسار (اضغط مطولاً للتحريك المستمر)"
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  markPointerHandled('arrowLeft');
                  startUnifiedHold('arrowLeft', e.pointerId, e.clientX, e.clientY);
                }}
                onPointerUp={(e) => stopUnifiedHold(e.pointerId)}
                onPointerCancel={(e) => stopUnifiedHold(e.pointerId)}
                onPointerLeave={(e) => {
                  if (e.pointerType === 'mouse' || e.pointerType === 'touch') stopUnifiedHold(e.pointerId);
                }}
                onClick={(e) => {
                  if (shouldIgnoreFollowUpClick('arrowLeft', e)) return;
                  moveCaretHorizontally('left');
                }}
                className={`h-[28px] w-[26px] rounded-md border flex items-center justify-center transition active:scale-95 cursor-pointer shrink-0 touch-manipulation select-none shadow-xs ${controlBtnBase}`}
              >
                <ChevronLeft className="w-3.5 h-3.5 shrink-0" />
              </button>
              <button
                type="button"
                tabIndex={-1}
                aria-label="تحريك المؤشر يميناً"
                title="تحريك المؤشر لليمين (اضغط مطولاً للتحريك المستمر)"
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  markPointerHandled('arrowRight');
                  startUnifiedHold('arrowRight', e.pointerId, e.clientX, e.clientY);
                }}
                onPointerUp={(e) => stopUnifiedHold(e.pointerId)}
                onPointerCancel={(e) => stopUnifiedHold(e.pointerId)}
                onPointerLeave={(e) => {
                  if (e.pointerType === 'mouse' || e.pointerType === 'touch') stopUnifiedHold(e.pointerId);
                }}
                onClick={(e) => {
                  if (shouldIgnoreFollowUpClick('arrowRight', e)) return;
                  moveCaretHorizontally('right');
                }}
                className={`h-[28px] w-[26px] rounded-md border flex items-center justify-center transition active:scale-95 cursor-pointer shrink-0 touch-manipulation select-none shadow-xs ${controlBtnBase}`}
              >
                <ChevronRight className="w-3.5 h-3.5 shrink-0" />
              </button>
            </div>

            {/* زر عكس أحرف التحديد أو المقطع النشط بين العربية والإنجليزية مع عزل Bidi */}
            <button
              type="button"
              tabIndex={-1}
              data-keyboard-mirror-toggle="true"
              onMouseDown={(e) => e.preventDefault()}
              onClick={handleMirrorActiveOrSelectedText}
              aria-label="انعكاس الأحرف"
              title="انعكاس أحرف التحديد أو الكلمة النشطة بين العربية والإنجليزية (مع حماية الأرقام والأقواس بعزل Bidi)"
              className={`h-[28px] px-2 rounded-md border flex items-center justify-center gap-1 text-[10px] font-extrabold transition active:scale-95 cursor-pointer shrink-0 whitespace-nowrap touch-manipulation select-none shadow-xs ${controlBtnBase}`}
            >
              <ArrowLeftRight className="w-3 h-3 shrink-0" />
              <span>عكس</span>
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

        {/* شريط التنبؤ بالكلمات: مخفي تماماً بارتفاع صفر عند عدم الكتابة أو عدم وجود اقتراحات فعلية */}
        {isPredictionBarVisible && (
          <div
            dir={predictionDir}
            data-keyboard-prediction-bar="true"
            className={`w-full flex items-center gap-1.5 px-2 shrink-0 ${
              isTransparentGapsMode
                ? 'bg-transparent border-0'
                : isDark
                ? 'bg-slate-900/95 border-b border-slate-700/90'
                : 'bg-gradient-to-b from-sky-50 via-sky-100/80 to-blue-50/75 border-b border-sky-200/90'
            }`}
            style={{
              height: '28px',
              minHeight: '28px',
              maxHeight: '28px',
              contain: 'layout style',
              overflow: 'hidden',
              letterSpacing: '0px',
              ...(isTransparentGapsMode ? { backgroundColor: 'transparent' } : {}),
            }}
          >
            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                if (!shouldAllowControlAction('pred-dismiss', 220)) return;
                hidePredictionBarNow(true);
              }}
              title="إخفاء اقتراحات هذه الكلمة"
              className={`shrink-0 h-[21px] px-1.5 rounded-[7px] border flex items-center gap-1 text-[10px] font-bold transition cursor-pointer shadow-xs touch-manipulation select-none ${
                isDark
                  ? 'bg-amber-900/90 border-amber-500 text-amber-100'
                  : 'bg-amber-100 border-amber-400 text-amber-950'
              }`}
              style={{ letterSpacing: '0px' }}
            >
              <Sparkles className="w-2.5 h-2.5 shrink-0" />
              <span
                dir={predictionDir}
                className="whitespace-nowrap min-w-[64px] max-w-[128px] truncate text-start"
                style={{ unicodeBidi: 'plaintext' }}
              >
                {activeTypingPrefix}
              </span>
            </button>

            <div className="flex-1 min-w-0 flex items-center gap-1 overflow-x-auto scrollbar-none touch-pan-x">
              {typingSuggestions.map((s, idx) => {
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
                        applyPredictedSuggestion(s);
                      }}
                      style={{ letterSpacing: '0px', unicodeBidi: 'plaintext' }}
                      className={`shrink-0 h-[22px] px-2.5 rounded-[7px] border text-[11.5px] leading-none flex items-center justify-center whitespace-nowrap transition-transform duration-75 cursor-pointer active:scale-95 touch-manipulation select-none shadow-xs ${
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
                          : 'bg-white hover:bg-sky-50 active:bg-blue-600 active:text-white border-slate-300 text-slate-950 font-semibold'
                      }`}
                    >
                      {s.displayText || s.text}
                    </button>
                  </React.Fragment>
                );
              })}
            </div>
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
            <div className="flex-1 overflow-y-auto overflow-x-hidden touch-pan-y overscroll-contain px-2 py-1">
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
        ) : isLearnedDictOpen ? (
          <div
            dir="rtl"
            data-keyboard-learned-dict-panel="true"
            className={`w-full flex-1 min-h-0 flex flex-col overflow-hidden ${
              isTransparentGapsMode ? 'rounded-2xl border shadow-2xl mx-auto' : ''
            } ${
              isDark
                ? 'bg-slate-900 border-slate-600 text-slate-100'
                : 'bg-white border-amber-300 text-slate-900'
            }`}
          >
            <div
              className={`w-full flex items-center justify-between gap-2 px-2.5 h-[30px] shrink-0 border-b ${
                isDark ? 'border-slate-700/90 bg-slate-950/60' : 'border-amber-200/90 bg-amber-50/75'
              }`}
            >
              <div className="flex items-center gap-1.5 min-w-0">
                <BookOpen className={`w-3.5 h-3.5 shrink-0 ${isDark ? 'text-amber-400' : 'text-amber-700'}`} />
                <span className="text-[11px] font-extrabold truncate">قاموس الكلمات المتعلّمة</span>
                <span
                  className={`px-1.5 rounded-full text-[9.5px] font-black ${
                    isDark ? 'bg-slate-800 text-amber-300' : 'bg-amber-100 text-amber-900 border border-amber-300'
                  }`}
                >
                  {learnedWordsList.length}
                </span>
              </div>
              <div className="flex items-center gap-1 shrink-0">
                {learnedWordsList.length > 0 && (
                  <button
                    type="button"
                    tabIndex={-1}
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      playKeyClickSound('delete', isSoundEnabled);
                      clearAllLearnedWords();
                      setLearnedWordsList([]);
                    }}
                    className={`h-[21px] px-2 rounded-md border flex items-center gap-1 text-[10px] font-bold transition cursor-pointer ${
                      isDark
                        ? 'bg-rose-950/70 hover:bg-rose-900 border-rose-700 text-rose-200'
                        : 'bg-rose-50 hover:bg-rose-100 border-rose-300 text-rose-800'
                    }`}
                  >
                    <Trash2 className="w-2.5 h-2.5 shrink-0" />
                    <span>مسح الكل</span>
                  </button>
                )}
                <button
                  type="button"
                  tabIndex={-1}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => setIsLearnedDictOpen(false)}
                  aria-label="إغلاق قاموس الكلمات المتعلّمة"
                  className={`h-[21px] w-[21px] rounded-md border flex items-center justify-center transition cursor-pointer ${
                    isDark
                      ? 'bg-slate-800 hover:bg-slate-700 border-slate-600 text-slate-200'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                  }`}
                >
                  <X className="w-3 h-3" />
                </button>
              </div>
            </div>
            <div className="flex-1 min-h-0 overflow-y-auto p-2">
              {learnedWordsList.length > 0 ? (
                <div className="flex flex-wrap items-center gap-1.5">
                  {learnedWordsList.map((entry) => (
                    <div
                      key={entry.word}
                      className={`inline-flex items-center gap-1 h-[28px] pl-1 pr-2.5 rounded-lg border text-[11.5px] font-bold ${
                        isDark
                          ? 'bg-slate-800 border-slate-600 text-slate-100'
                          : 'bg-amber-50/70 border-amber-200 text-slate-900'
                      }`}
                    >
                      <button
                        type="button"
                        tabIndex={-1}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          applyPredictedSuggestion({
                            text: entry.word,
                            source: 'history',
                            actionType: 'insert-next',
                          });
                        }}
                        className="cursor-pointer hover:underline truncate max-w-[140px]"
                        title={`إدراج «${entry.word}»`}
                      >
                        {entry.word}
                      </button>
                      <span
                        className={`px-1 rounded text-[9px] font-black leading-tight ${
                          isDark ? 'bg-slate-700 text-amber-300' : 'bg-white text-amber-800 border border-amber-200'
                        }`}
                      >
                        {entry.count}
                      </span>
                      <button
                        type="button"
                        tabIndex={-1}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          playKeyClickSound('delete', isSoundEnabled);
                          setLearnedWordsList(removeLearnedWord(entry.word));
                        }}
                        aria-label={`حذف ${entry.word}`}
                        className={`w-[18px] h-[18px] rounded flex items-center justify-center cursor-pointer transition ${
                          isDark ? 'hover:bg-rose-900 text-slate-400 hover:text-rose-200' : 'hover:bg-rose-100 text-slate-500 hover:text-rose-700'
                        }`}
                      >
                        <X className="w-2.5 h-2.5" />
                      </button>
                    </div>
                  ))}
                </div>
              ) : (
                <div className="h-full flex flex-col items-center justify-center gap-1 text-center py-2">
                  <span className={`text-[11px] font-bold ${isDark ? 'text-slate-400' : 'text-slate-600'}`}>
                    لا توجد كلمات متعلّمة بعد — ستُحفظ تلقائياً عند الكتابة واختيار الاقتراحات
                  </span>
                </div>
              )}
            </div>
          </div>
        ) : (
          <>
          <div
            data-keyboard-rows-container="true"
            data-auto-qwerty-layer={shouldAutoSwitchQwerty ? 'true' : undefined}
            className={`w-full min-h-0 flex flex-col justify-evenly m-0 overscroll-contain bg-transparent ${
              isFloating ? 'flex-initial pt-[6px] pb-[4px] gap-[6px]' : 'flex-1 py-[6px] gap-[6px]'
            }`}
            style={{
              overflowY: 'auto',
              overflowX: 'hidden',
              backgroundColor: 'transparent',
              contain: 'layout style paint',
              transform: 'translateZ(0)',
            }}
          >
            {threeRowLayerSpec.rows.map((rowSpec, rowIdx) => {
              const englishStaggerPadding =
                displayLayer === 'letters'
                  ? rowIdx === 1
                    ? 'px-2.5 sm:px-6'
                    : rowIdx === 2
                    ? 'px-5 sm:px-12'
                    : 'px-[4px] sm:px-2'
                  : isTransparentGapsMode
                  ? 'px-1'
                  : 'px-[4px] sm:px-2';
              return (
              <div
                key={`${displayLayer}-row-${rowIdx}`}
                dir={rowSpec.dir}
                className={
                  isLettersOrArabicLayer
                    ? `w-full flex items-center justify-center flex-nowrap shrink-0 m-0 py-0 gap-[4px] sm:gap-[5px] ${englishStaggerPadding} bg-transparent`
                    : `w-full grid items-center shrink-0 m-0 py-0 gap-[4px] sm:gap-[5px] ${
                        isTransparentGapsMode ? 'px-1' : 'px-[4px] sm:px-2'
                      } bg-transparent`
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
                    displayLayer === 'letters'
                      ? (effectiveShift || effectiveCtrl || effectiveAlt || isCapsLock ? ch.toUpperCase() : ch.toLowerCase())
                      : ch;
                  const longPressVariants =
                    displayLayer === 'arabic' ? getArabicLongPressVariants(displayChar) : null;
                  const ctrlShortcutHint = effectiveCtrl
                    ? AndroidShortcutEngine.getShortcutHintForChar(displayChar, mode)
                    : null;
                  const altShortcutHint = !ctrlShortcutHint && effectiveAlt
                    ? AndroidShortcutEngine.getAltShortcutHintForChar(displayChar, mode)
                    : null;
                  const shortcutHint = ctrlShortcutHint || altShortcutHint;
                  const isAltHint = !ctrlShortcutHint && Boolean(altShortcutHint);
                  const dualLangHint = getDualLanguageMirrorChar(displayLayer, ch);
                  return (
                    <button
                      key={`${displayLayer}-r${rowIdx}-${idx}-${ch}`}
                      type="button"
                      tabIndex={-1}
                      data-arabic-longpress-key={longPressVariants ? 'true' : undefined}
                      onMouseDown={(e) => e.preventDefault()}
                      onContextMenu={(e) => e.preventDefault()}
                      onPointerDown={(e) => {
                        if (e.pointerType === 'mouse' && e.button !== 0) return;
                        e.preventDefault();
                        e.stopPropagation();

                        // زر التطويل يستخدم منطق hold الموحد لتكرار التطويل بسلاسة مع إلغاء صارم
                        if (isTatweelKey && !effectiveCtrl && !effectiveAlt) {
                          markPointerHandled(`key:${displayChar}`);
                          const rect = (e.currentTarget as HTMLButtonElement).getBoundingClientRect();
                          showKeyPopupBubble('ـ', rect, e.pointerId);
                          startUnifiedHold('tatweel', e.pointerId, e.clientX, e.clientY);
                          return;
                        }

                        // إتمام اللمسة السابقة عند الكتابة السريعة بإصبعين (two-thumb rollover)
                        if (longPressPointerStartRef.current && longPressPointerStartRef.current.pointerId !== e.pointerId) {
                          clearLongPressTimer();
                          const pending = longPressPointerStartRef.current;
                          longPressPointerStartRef.current = null;
                          if (!pending.committedOnDown && !pending.cancelled && !longPressTriggeredRef.current && pending.char && shouldAllowKeyTouch(pending.char, pending.pointerId, 42)) {
                            if (pending.isDirectCommit) {
                              directPointerHandledRef.current = { pointerId: pending.pointerId, at: performance.now() };
                            } else {
                              arabicPointerHandledRef.current = { pointerId: pending.pointerId, at: performance.now() };
                            }
                            markPointerHandled(`key:${pending.char}`);
                            handleVirtualKeyClick(pending.char);
                          }
                        }

                        const rect = (e.currentTarget as HTMLButtonElement).getBoundingClientRect();
                        if (longPressPopup) setLongPressPopup(null);
                        longPressTriggeredRef.current = false;

                        // إظهار فقاعة الانبثاق مباشرةً في DOM بدون أي إعادة تصيير React
                        showKeyPopupBubble(displayChar, rect, e.pointerId);

                        const isDirectKey = !longPressVariants || effectiveCtrl || effectiveAlt;
                        if (isDirectKey) {
                          // إدراج فوري لحظة اللمس مع دعم التكرار المستمر الآمن عند الضغط المطوّل على الأحرف والرموز
                          directPointerHandledRef.current = { pointerId: e.pointerId, at: performance.now() };
                          markPointerHandled(`key:${displayChar}`);
                          longPressPointerStartRef.current = {
                            x: e.clientX,
                            y: e.clientY,
                            pointerId: e.pointerId,
                            char: displayChar,
                            isDirectCommit: true,
                            committedOnDown: true,
                            cancelled: false,
                          };
                          clearLongPressTimer();
                          if (!effectiveCtrl && !effectiveAlt && displayChar.length === 1) {
                            startUnifiedHold('char', e.pointerId, e.clientX, e.clientY, displayChar);
                          } else if (shouldAllowKeyTouch(displayChar, e.pointerId, 42)) {
                            handleVirtualKeyClick(displayChar);
                          }
                          return;
                        }

                        longPressPointerStartRef.current = {
                          x: e.clientX,
                          y: e.clientY,
                          pointerId: e.pointerId,
                          char: displayChar,
                          isDirectCommit: false,
                          committedOnDown: false,
                          cancelled: false,
                        };

                        clearLongPressTimer();
                        if (longPressVariants) {
                          longPressTimerRef.current = window.setTimeout(() => {
                            longPressTimerRef.current = null;
                            longPressTriggeredRef.current = true;
                            stopUnifiedHold();
                            hideKeyPopupBubble();
                            try {
                              navigator.vibrate?.(10);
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
                          }, 290);
                        }
                      }}
                      onPointerUp={(e) => {
                        stopUnifiedHold(e.pointerId);
                      }}
                      onPointerCancel={(e) => {
                        stopUnifiedHold(e.pointerId);
                      }}
                      onPointerLeave={(e) => {
                        if (e.pointerType === 'mouse' || e.pointerType === 'touch') {
                          stopUnifiedHold(e.pointerId);
                        }
                      }}
                      onClick={(e) => {
                        if (longPressTriggeredRef.current) {
                          longPressTriggeredRef.current = false;
                          return;
                        }
                        const now = performance.now();
                        if (
                          shouldIgnoreFollowUpClick(`key:${displayChar}`, e) ||
                          (arabicPointerHandledRef.current && now - arabicPointerHandledRef.current.at < 500) ||
                          (directPointerHandledRef.current && now - directPointerHandledRef.current.at < 500)
                        ) {
                          return;
                        }
                        if (!shouldAllowKeyTouch(displayChar, undefined, 95)) {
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
                          ? isAltHint
                            ? isDark
                              ? '!from-sky-900 !via-sky-950 !to-slate-950 !text-sky-100 !border-sky-400 !border-b-sky-700 ring-1 ring-sky-400/90'
                              : '!from-sky-50 !via-sky-100 !to-sky-200/80 !text-sky-950 !border-sky-500 !border-b-sky-600 ring-1 ring-sky-400/90'
                            : isDark
                            ? '!from-amber-900 !via-amber-950 !to-slate-950 !text-amber-100 !border-amber-400 !border-b-amber-700 ring-1 ring-amber-400/90'
                            : '!from-amber-50 !via-amber-100 !to-amber-200/80 !text-amber-950 !border-amber-500 !border-b-amber-600 ring-1 ring-amber-400/90'
                          : ''
                      }`}
                      title={
                        shortcutHint
                          ? `اختصار: ${isAltHint ? 'Alt + ' : 'Ctrl + '}${shortcutHint}`
                          : isTatweelKey
                          ? 'تطويل الحرف (ضغط مطوّل للتكرار السلس)'
                          : longPressVariants
                          ? 'اضغط مطولاً لإظهار التشكيل'
                          : undefined
                      }
                    >
                      <div className="relative flex flex-col items-center justify-center w-full h-full">
                        {longPressVariants && !shortcutHint && !isTatweelKey && (
                          <span
                            className={`absolute bottom-[3px] right-[4px] w-[3px] h-[3px] rounded-full opacity-55 pointer-events-none ${
                              isDark ? 'bg-slate-400' : 'bg-slate-500'
                            }`}
                          />
                        )}
                        {showDualLangHints && dualLangHint && !shortcutHint && !isTatweelKey && (
                          <span
                            aria-hidden="true"
                            data-dual-lang-hint={dualLangHint}
                            style={{
                              position: 'absolute',
                              top: '3px',
                              ...(displayLayer === 'arabic' ? { left: '4px' } : { right: '4px' }),
                              fontSize: '9.5px',
                              opacity: 0.64,
                              pointerEvents: 'none',
                              userSelect: 'none',
                              unicodeBidi: 'isolate',
                              letterSpacing: '0px',
                              lineHeight: 1,
                              fontWeight: 800,
                            }}
                            className={isDark ? 'text-sky-200' : 'text-slate-600'}
                          >
                            {dualLangHint}
                          </span>
                        )}
                        {isTatweelKey ? (
                          <div className="flex flex-col items-center justify-center leading-none">
                            <span
                              style={{ letterSpacing: '0px' }}
                              className="text-[20px] sm:text-[23px] font-bold leading-none inline-block scale-x-125"
                            >
                              ـ
                            </span>
                            <span
                              style={{ letterSpacing: '0px' }}
                              className="text-[8px] sm:text-[9px] font-bold opacity-85 leading-none mt-1"
                            >
                              تطويل
                            </span>
                          </div>
                        ) : (
                          <span
                            style={{ letterSpacing: '0px' }}
                            className={`${isLettersOrArabicLayer ? 'text-[22px] sm:text-[24px]' : 'text-[18px] sm:text-[21px]'} font-bold leading-none antialiased ${shortcutHint ? 'translate-y-[4px]' : ''}`}
                          >
                            {displayChar}
                          </span>
                        )}
                        {shortcutHint && (
                          <span
                            style={{ letterSpacing: '0px' }}
                            className={`absolute top-[2px] px-1 text-[8px] font-black rounded-[4px] leading-[1.2] whitespace-nowrap select-none ${
                              isAltHint
                                ? 'bg-sky-500 text-slate-950'
                                : 'bg-amber-400 text-slate-950'
                            }`}
                          >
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

            {/* الشريط السفلي للكيبورد من اليسار إلى اليمين: [DELETE] [CTRL] [ALT] [SHIFT] [مسافة (عريض)] [انتر (يمين الإبهام)] */}
            <div
              dir="ltr"
              data-keyboard-bottom-bar="true"
              className={`w-full flex items-center justify-between flex-nowrap ${
                isFloating
                  ? `h-[56px] min-h-[56px] pt-[3px] pb-[4px] bg-transparent border-0 ${
                      isTransparentGapsMode ? 'gap-1 sm:gap-1.5 px-1 sm:px-1.5' : 'gap-1 px-1 sm:px-1.5'
                    }`
                  : `h-[56px] min-h-[56px] py-[4px] ${
                      isTransparentGapsMode
                        ? 'gap-1 sm:gap-1.5 px-1 sm:px-1.5 bg-transparent border-0'
                        : isDark
                        ? 'gap-1 sm:gap-1.5 px-1 sm:px-2 border-t border-slate-700/80 bg-[#0b1120]/90'
                        : 'gap-1 sm:gap-1.5 px-1 sm:px-2 border-t border-slate-300/90 bg-slate-200/80'
                    }`
              } shrink-0 overflow-hidden`}
              style={{
                boxSizing: 'border-box',
                ...(isTransparentGapsMode || isFloating ? { backgroundColor: 'transparent' } : {}),
              }}
            >
              {/* 1- DELETE (أقصى اليسار — حذف سريع مع دعم الضغط المطوّل) */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  markPointerHandled('delete');
                  startDeleteHold(e.pointerId, e.clientX, e.clientY);
                }}
                onPointerUp={(e) => stopDeleteHold(e.pointerId)}
                onPointerCancel={(e) => stopDeleteHold(e.pointerId)}
                onPointerLeave={(e) => {
                  if (e.pointerType === 'mouse' || e.pointerType === 'touch') stopDeleteHold(e.pointerId);
                }}
                onClick={(e) => {
                  if (shouldIgnoreFollowUpClick('delete', e)) return;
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
                style={{ letterSpacing: '0px' }}
                className={`min-w-[48px] sm:min-w-[78px] flex items-center justify-center gap-0.5 sm:gap-1 whitespace-nowrap px-1.5 sm:px-2.5 h-full rounded-[10px] text-[10px] sm:text-[12.5px] transition-[transform,box-shadow,background-color] duration-75 cursor-pointer shrink-0 border active:translate-y-[2.5px] active:border-b-[1px] touch-manipulation select-none ${
                  (mode === 'excel' ? Boolean(selectedCell) : hasActiveSelection)
                    ? 'bg-gradient-to-b from-rose-500 via-rose-600 to-rose-700 hover:from-rose-500 hover:to-rose-800 text-white border-rose-400 border-b-[3.5px] sm:border-b-[4px] border-b-rose-950 font-black shadow-[inset_0_1.5px_0_rgba(255,255,255,0.28),0_2.5px_0_rgba(136,19,55,0.55),0_3px_7px_rgba(225,29,72,0.3)]'
                    : isDark
                    ? 'bg-gradient-to-b from-rose-900/95 via-rose-950 to-[#2b0b14] hover:from-rose-800 hover:to-rose-950 text-rose-100 border-rose-700/90 border-b-[3.5px] sm:border-b-[4px] border-b-[#020617] font-bold shadow-[inset_0_1.5px_0_rgba(255,255,255,0.12),0_2.5px_0_rgba(2,6,23,0.72),0_3px_6px_rgba(0,0,0,0.45)]'
                    : 'bg-gradient-to-b from-rose-50 via-rose-100/90 to-rose-200/80 hover:from-white hover:to-rose-200 text-rose-950 border-rose-300 border-b-[3.5px] sm:border-b-[4px] border-b-rose-400 font-bold shadow-[inset_0_1.5px_0_rgba(255,255,255,0.95),0_2px_0_rgba(225,29,72,0.2),0_3px_6px_rgba(15,23,42,0.14)]'
                }`}
              >
                <Delete className="w-3.5 h-3.5 sm:w-4 sm:h-4 shrink-0" />
                <span className="sm:hidden">
                  {effectiveCtrl && mode === 'word' ? 'كلمة' : 'حذف'}
                </span>
                <span className="hidden sm:inline">
                  {effectiveCtrl && mode === 'word' ? 'حذف كلمة' : 'DELETE'}
                </span>
              </button>

              {/* 2- CTRL (مجمّع مع مفاتيح التحكم على اليسار لتوسيع المسافة) */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  markPointerHandled('ctrl');
                  if (!shouldAllowControlAction('ctrl', 200)) return;
                  playKeyClickSound('modifier', isSoundEnabled);
                  setCtrlActive((prev) => !prev);
                }}
                onClick={(e) => {
                  if (shouldIgnoreFollowUpClick('ctrl', e)) return;
                  if (!shouldAllowControlAction('ctrl', 200)) return;
                  playKeyClickSound('modifier', isSoundEnabled);
                  setCtrlActive((prev) => !prev);
                }}
                aria-pressed={effectiveCtrl}
                aria-label="CTRL"
                style={{ letterSpacing: '0px' }}
                className={`min-w-[34px] sm:min-w-[56px] flex items-center justify-center whitespace-nowrap px-1 sm:px-2.5 h-full rounded-[10px] font-bold text-[9.5px] sm:text-[12px] transition-[transform,box-shadow,background-color] duration-75 active:translate-y-[2.5px] active:border-b-[1px] cursor-pointer shrink-0 border touch-manipulation select-none ${
                  effectiveCtrl
                    ? 'bg-gradient-to-b from-amber-300 via-amber-400 to-amber-500 text-slate-950 border-amber-300 border-b-[3.5px] sm:border-b-[4px] border-b-amber-800 shadow-[inset_0_1.5px_0_rgba(255,255,255,0.6),0_2.5px_0_rgba(146,64,14,0.45),0_3px_8px_rgba(245,158,11,0.3)] font-black'
                    : controlBtnBase
                }`}
              >
                CTRL
              </button>

              {/* 3- ALT */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  markPointerHandled('alt');
                  if (!shouldAllowControlAction('alt', 200)) return;
                  playKeyClickSound('modifier', isSoundEnabled);
                  setAltActive((prev) => !prev);
                }}
                onClick={(e) => {
                  if (shouldIgnoreFollowUpClick('alt', e)) return;
                  if (!shouldAllowControlAction('alt', 200)) return;
                  playKeyClickSound('modifier', isSoundEnabled);
                  setAltActive((prev) => !prev);
                }}
                aria-pressed={effectiveAlt}
                aria-label="ALT"
                style={{ letterSpacing: '0px' }}
                className={`min-w-[32px] sm:min-w-[52px] flex items-center justify-center whitespace-nowrap px-1 sm:px-2.5 h-full rounded-[10px] font-bold text-[9.5px] sm:text-[12px] transition-[transform,box-shadow,background-color] duration-75 active:translate-y-[2.5px] active:border-b-[1px] cursor-pointer shrink-0 border touch-manipulation select-none ${
                  effectiveAlt
                    ? 'bg-gradient-to-b from-sky-300 via-sky-400 to-sky-500 text-slate-950 border-sky-300 border-b-[3.5px] sm:border-b-[4px] border-b-sky-800 shadow-[inset_0_1.5px_0_rgba(255,255,255,0.55),0_2.5px_0_rgba(7,89,133,0.45),0_3px_8px_rgba(14,165,233,0.3)] font-black'
                    : controlBtnBase
                }`}
              >
                ALT
              </button>

              {/* 4- SHIFT */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  markPointerHandled('shift');
                  if (!shouldAllowControlAction('shift', 200)) return;
                  playKeyClickSound('modifier', isSoundEnabled);
                  setShiftActive((prev) => !prev);
                }}
                onClick={(e) => {
                  if (shouldIgnoreFollowUpClick('shift', e)) return;
                  if (!shouldAllowControlAction('shift', 200)) return;
                  playKeyClickSound('modifier', isSoundEnabled);
                  setShiftActive((prev) => !prev);
                }}
                aria-pressed={effectiveShift}
                aria-label="SHIFT"
                style={{ letterSpacing: '0px' }}
                className={`min-w-[38px] sm:min-w-[60px] flex items-center justify-center whitespace-nowrap px-1 sm:px-2.5 h-full rounded-[10px] font-bold text-[9.5px] sm:text-[12px] transition-[transform,box-shadow,background-color] duration-75 active:translate-y-[2.5px] active:border-b-[1px] cursor-pointer shrink-0 border touch-manipulation select-none ${
                  effectiveShift
                    ? 'bg-gradient-to-b from-emerald-300 via-emerald-400 to-emerald-500 text-slate-950 border-emerald-300 border-b-[3.5px] sm:border-b-[4px] border-b-emerald-800 shadow-[inset_0_1.5px_0_rgba(255,255,255,0.55),0_2.5px_0_rgba(6,95,70,0.45),0_3px_8px_rgba(16,185,129,0.3)] font-black'
                    : controlBtnBase
                }`}
              >
                SHIFT
              </button>

              {/* 5- مسافة / SPACE (أعرض مساحة مريحة في الوسط وبمتناول الإبهامين) */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  markPointerHandled('space');
                  startUnifiedHold('space', e.pointerId, e.clientX, e.clientY);
                }}
                onPointerUp={(e) => stopUnifiedHold(e.pointerId)}
                onPointerCancel={(e) => stopUnifiedHold(e.pointerId)}
                onPointerLeave={(e) => {
                  if (e.pointerType === 'mouse' || e.pointerType === 'touch') stopUnifiedHold(e.pointerId);
                }}
                onClick={(e) => {
                  if (shouldIgnoreFollowUpClick('space', e)) return;
                  handleInsertSpace(e);
                }}
                aria-label="مسافة"
                title="إدراج مسافة (Space) — اضغط مطولاً للتكرار السلس"
                style={{ letterSpacing: '0px' }}
                className={`flex-1 min-w-[104px] sm:min-w-[190px] px-3 sm:px-6 h-full flex flex-col items-center justify-center gap-0.5 whitespace-nowrap cursor-pointer rounded-[10px] text-[13.5px] sm:text-[14.5px] font-bold border transition-[transform,box-shadow,background-color] duration-75 active:translate-y-[2.5px] active:border-b-[1px] touch-manipulation select-none ${
                  isDark
                    ? 'bg-gradient-to-b from-slate-600/95 via-slate-700/98 to-slate-800 hover:from-slate-500 hover:to-slate-700 active:from-blue-600 active:to-blue-700 text-slate-50 border-slate-500/90 border-b-[3.5px] sm:border-b-[4px] border-b-[#020617] shadow-[inset_0_1.5px_0_rgba(255,255,255,0.2),0_2.5px_0_rgba(2,6,23,0.75),0_4px_7px_rgba(0,0,0,0.45)]'
                    : 'bg-gradient-to-b from-white via-[#fcfdff] to-[#e4ebf4] hover:from-white hover:to-sky-100/90 active:from-sky-100 active:to-sky-200 text-slate-900 border-slate-300/95 border-b-[3.5px] sm:border-b-[4px] border-b-slate-400 shadow-[inset_0_1.5px_0_rgba(255,255,255,1),0_2px_0_rgba(100,116,139,0.28),0_3px_6px_rgba(15,23,42,0.14)]'
                }`}
              >
                <span className="leading-none">مسافة</span>
                <span
                  aria-hidden="true"
                  className={`w-9 sm:w-12 h-[3px] rounded-full ${
                    isDark ? 'bg-slate-400/70' : 'bg-slate-400/65'
                  }`}
                />
              </button>

              {/* 6- انتر / ENTER (أقصى اليمين — موضع الإبهام الطبيعي في الكتابة العربية) */}
              <button
                type="button"
                tabIndex={-1}
                onMouseDown={(e) => e.preventDefault()}
                onPointerDown={(e) => {
                  if (e.pointerType === 'mouse' && e.button !== 0) return;
                  e.preventDefault();
                  e.stopPropagation();
                  markPointerHandled('enter');
                  startUnifiedHold('enter', e.pointerId, e.clientX, e.clientY);
                }}
                onPointerUp={(e) => {
                  stopUnifiedHold(e.pointerId);
                }}
                onPointerCancel={(e) => {
                  stopUnifiedHold(e.pointerId);
                }}
                onPointerLeave={(e) => {
                  if (e.pointerType === 'mouse' || e.pointerType === 'touch') stopUnifiedHold(e.pointerId);
                }}
                onClick={(e) => {
                  if (shouldIgnoreFollowUpClick('enter', e)) return;
                  handleVirtualEnterClick();
                }}
                aria-label="ENTER"
                title={
                  mode === 'excel'
                    ? effectiveAlt
                      ? 'سطر جديد داخل الخلية (Alt+Enter)'
                      : effectiveShift
                      ? 'الانتقال للصف الأعلى (Shift+Enter)'
                      : 'الانتقال للصف الأسفل (Enter)'
                    : effectiveCtrl
                    ? 'إدراج فاصل صفحات جديد (Ctrl+Enter)'
                    : effectiveShift
                    ? 'فاصل أسطر مرن (Shift+Enter)'
                    : 'فقرة جديدة (Enter)'
                }
                style={{ letterSpacing: '0px' }}
                className={`min-w-[60px] sm:min-w-[88px] flex items-center justify-center gap-1 whitespace-nowrap px-2 sm:px-3.5 h-full border rounded-[10px] font-bold text-[12px] sm:text-[13.5px] transition-[transform,box-shadow,background-color] duration-75 cursor-pointer shrink-0 active:translate-y-[2.5px] active:border-b-[1px] touch-manipulation select-none ${
                  effectiveCtrl && mode === 'word'
                    ? 'bg-gradient-to-b from-amber-300 via-amber-400 to-amber-500 hover:from-amber-300 hover:to-amber-600 text-slate-950 border-amber-300 border-b-[3.5px] sm:border-b-[4px] border-b-amber-800 font-black shadow-[inset_0_1.5px_0_rgba(255,255,255,0.6),0_2.5px_0_rgba(146,64,14,0.45),0_3px_8px_rgba(245,158,11,0.3)]'
                    : effectiveAlt && mode === 'excel'
                    ? 'bg-gradient-to-b from-sky-400 via-sky-500 to-sky-600 hover:from-sky-400 hover:to-sky-700 text-white border-sky-300 border-b-[3.5px] sm:border-b-[4px] border-b-sky-900 font-black shadow-[inset_0_1.5px_0_rgba(255,255,255,0.4),0_2.5px_0_rgba(7,89,133,0.5),0_3px_8px_rgba(14,165,233,0.3)]'
                    : 'bg-gradient-to-b from-blue-500 via-blue-600 to-blue-700 hover:from-blue-500 hover:to-blue-800 text-white border-blue-400 border-b-[3.5px] sm:border-b-[4px] border-b-blue-950 shadow-[inset_0_1.5px_0_rgba(255,255,255,0.3),0_2.5px_0_rgba(23,37,84,0.55),0_3px_8px_rgba(37,99,235,0.3)]'
                }`}
              >
                <CornerDownLeft className="w-3.5 h-3.5 sm:w-4 sm:h-4 shrink-0" />
                <span>
                  {mode === 'excel' && effectiveAlt
                    ? 'سطر'
                    : effectiveCtrl && mode === 'word'
                    ? 'فاصل'
                    : effectiveShift && mode === 'word'
                    ? 'مرن'
                    : 'انتر'}
                </span>
              </button>
            </div>
          </>
        )}
      </div>
      <div
        ref={keyPopupBubbleDomRef}
        aria-hidden="true"
        data-key-popup-bubble="true"
        style={{
          position: 'fixed',
          left: '0px',
          top: '0px',
          width: '52px',
          height: '52px',
          opacity: 0,
          transform: 'translate3d(-9999px, -9999px, 0)',
          pointerEvents: 'none',
          userSelect: 'none',
          unicodeBidi: 'isolate',
          letterSpacing: '0px',
          zIndex: 96,
          willChange: 'transform, opacity',
          contain: 'layout style',
        }}
        className={`rounded-xl border shadow-xl flex items-center justify-center font-extrabold text-[26px] leading-none no-print ${
          isDark
            ? 'bg-slate-900 text-white border-sky-400/90'
            : 'bg-white text-slate-950 border-sky-400'
        }`}
      />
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
                    markPointerHandled(`diacritic:${variant}`);
                    directPointerHandledRef.current = { pointerId: e.pointerId, at: performance.now() };
                    setLongPressPopup(null);
                    if (!shouldAllowKeyTouch(variant, e.pointerId, 110)) return;
                    handleVirtualKeyClick(variant);
                  }}
                  onClick={(e) => {
                    if (shouldIgnoreFollowUpClick(`diacritic:${variant}`, e)) return;
                    e.preventDefault();
                    e.stopPropagation();
                    setLongPressPopup(null);
                    if (!shouldAllowKeyTouch(variant, undefined, 110)) return;
                    handleVirtualKeyClick(variant);
                  }}
                  style={{ letterSpacing: '0px' }}
                  className={`min-w-[42px] h-[50px] px-1.5 rounded-[10px] font-bold text-[22px] leading-none flex items-center justify-center cursor-pointer select-none touch-manipulation transition-colors duration-75 border ${
                    isActive
                      ? 'bg-blue-600 text-white border-blue-400 scale-105 shadow-md'
                      : isDark
                      ? 'bg-slate-800 hover:bg-blue-600 text-slate-100 border-slate-600 border-b-[2.5px] border-b-slate-950'
                      : 'bg-white hover:bg-blue-600 hover:text-white text-slate-900 border-slate-300 border-b-[2.5px] border-b-slate-400 shadow-xs'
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
        ? `${measuredDockedStripHeight}px`
        : '0px';

    const isAutoQwertyActive =
      keyboardLayer === 'arabic' &&
      (ctrlActive ||
        altActive ||
        shiftActive ||
        isPhysicalModifierActive.ctrl ||
        isPhysicalModifierActive.alt ||
        isPhysicalModifierActive.shift);

    const deckBtnClass = (
      accent: 'neutral' | 'emerald' | 'sky' | 'rose' | 'indigo' | 'teal' = 'neutral',
      recommended = false
    ) => {
      const base =
        'flex items-center gap-1 px-2.5 h-[33px] rounded-[9px] text-[11px] font-bold border border-b-[3px] transition-[transform,box-shadow,background-color] duration-75 cursor-pointer shrink-0 whitespace-nowrap touch-manipulation select-none active:translate-y-[1.5px] active:border-b-[1px]';
      const recRing = recommended
        ? isDark
          ? ' ring-2 ring-amber-400/90 shadow-[0_0_8px_rgba(251,191,36,0.35)]'
          : ' ring-2 ring-amber-500/85 shadow-[0_0_8px_rgba(245,158,11,0.3)]'
        : '';
      if (accent === 'emerald') {
        return isDark
          ? `${base} bg-gradient-to-b from-emerald-900 to-emerald-950 hover:from-emerald-800 text-emerald-100 border-emerald-600 border-b-[#022c22] shadow-[inset_0_1px_0_rgba(255,255,255,0.14)]${recRing}`
          : `${base} bg-gradient-to-b from-emerald-50 to-emerald-100 hover:from-white hover:to-emerald-200/70 text-emerald-950 border-emerald-300 border-b-emerald-500 shadow-[inset_0_1px_0_rgba(255,255,255,0.95)]${recRing}`;
      }
      if (accent === 'sky') {
        return isDark
          ? `${base} bg-gradient-to-b from-slate-700 to-slate-800 hover:from-slate-600 text-sky-200 border-slate-500 border-b-[#020617] shadow-[inset_0_1px_0_rgba(255,255,255,0.14)]${recRing}`
          : `${base} bg-gradient-to-b from-white to-sky-100/90 hover:to-sky-200/70 text-sky-950 border-sky-300 border-b-sky-400 shadow-[inset_0_1px_0_rgba(255,255,255,1)]${recRing}`;
      }
      if (accent === 'rose') {
        return isDark
          ? `${base} bg-gradient-to-b from-slate-700 to-slate-800 hover:from-rose-900 hover:to-rose-950 text-rose-200 border-slate-500 border-b-[#020617] shadow-[inset_0_1px_0_rgba(255,255,255,0.14)]${recRing}`
          : `${base} bg-gradient-to-b from-white to-rose-100/80 hover:to-rose-200/70 text-rose-900 border-rose-300 border-b-rose-400 shadow-[inset_0_1px_0_rgba(255,255,255,1)]${recRing}`;
      }
      if (accent === 'indigo') {
        return isDark
          ? `${base} bg-gradient-to-b from-slate-700 to-slate-800 hover:from-slate-600 text-indigo-200 border-slate-500 border-b-[#020617] shadow-[inset_0_1px_0_rgba(255,255,255,0.14)]${recRing}`
          : `${base} bg-gradient-to-b from-white to-indigo-100/80 hover:to-indigo-200/70 text-indigo-950 border-indigo-300 border-b-indigo-400 shadow-[inset_0_1px_0_rgba(255,255,255,1)]${recRing}`;
      }
      if (accent === 'teal') {
        return isDark
          ? `${base} bg-gradient-to-b from-slate-700 to-slate-800 hover:from-slate-600 text-teal-200 border-slate-500 border-b-[#020617] shadow-[inset_0_1px_0_rgba(255,255,255,0.14)]${recRing}`
          : `${base} bg-gradient-to-b from-white to-teal-100/80 hover:to-teal-200/70 text-teal-950 border-teal-300 border-b-teal-400 shadow-[inset_0_1px_0_rgba(255,255,255,1)]${recRing}`;
      }
      return isDark
        ? `${base} bg-gradient-to-b from-slate-700 to-slate-800 hover:from-slate-600 text-slate-100 border-slate-500 border-b-[#020617] shadow-[inset_0_1px_0_rgba(255,255,255,0.14)]${recRing}`
        : `${base} bg-gradient-to-b from-white to-[#e6edf5] hover:to-slate-200 text-slate-900 border-slate-300 border-b-slate-400 shadow-[inset_0_1px_0_rgba(255,255,255,1)]${recRing}`;
    };

    const makeActionButton = (
      key: string,
      action: string,
      label: string,
      shortcutKey: string,
      title: string,
      icon: React.ReactNode,
      accent: 'neutral' | 'emerald' | 'sky' | 'rose' | 'indigo' | 'teal' = 'neutral',
      recommended = false
    ) => (
      <button
        key={key}
        type="button"
        tabIndex={-1}
        data-shortcut-recommended={recommended ? 'true' : undefined}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          triggerShortcutAction(action);
        }}
        className={deckBtnClass(accent, recommended)}
        title={title}
        style={{ letterSpacing: '0px' }}
      >
        {icon}
        <span>{label}</span>
        {shortcutKey && (
          <span
            dir="ltr"
            className={`text-[9.5px] font-black opacity-80 px-1 rounded ${
              isDark ? 'bg-slate-950/70' : 'bg-slate-200/80'
            }`}
          >
            {shortcutKey}
          </span>
        )}
      </button>
    );

    const selectionSuggestsFormat = mode === 'word' && hasActiveSelection;
    const tableSuggestsAlign = mode === 'word' && isInTableContext;

    return (
      <div
        dir="rtl"
        data-shortcuts-deck="true"
        style={{ bottom: `calc(1.0cm + ${keyboardStripOffset} + ${effectiveKeyboardHeight}px)` }}
        className={`fixed left-0 right-0 z-[55] border-t px-2 py-1.5 flex items-center justify-between gap-2 overflow-x-auto overflow-y-hidden touch-pan-x scrollbar-none select-none no-print ${
          isDark
            ? 'bg-slate-900/97 border-slate-700 text-slate-100 shadow-[0_-6px_22px_rgba(0,0,0,0.45)]'
            : 'bg-slate-200/95 border-slate-300 text-slate-900 shadow-[0_-4px_16px_rgba(15,23,42,0.14)]'
        }`}
      >
        {/* مستشعر الاختصارات: حالة المفاتيح النشطة + شارات السياق + زر التثبيت */}
        <div className="flex items-center gap-1.5 shrink-0">
          <div className={`flex items-center gap-1.5 px-2 h-[33px] rounded-[9px] border border-b-[2.5px] text-[10.5px] font-bold ${
            isDark ? 'bg-slate-800 border-slate-600 border-b-slate-950 text-amber-300' : 'bg-white border-slate-300 border-b-slate-400 text-slate-800'
          }`}>
            <Zap className="w-3.5 h-3.5 text-amber-500 shrink-0" />
            <span className="hidden md:inline whitespace-nowrap">مستشعر الاختصارات</span>
            <div className="flex items-center gap-1" dir="ltr">
              {(ctrlActive || isPhysicalModifierActive.ctrl) && (
                <span className="px-1.5 py-0.5 rounded-[5px] bg-amber-400 text-slate-950 font-black text-[9.5px] leading-none">
                  CTRL
                </span>
              )}
              {(altActive || isPhysicalModifierActive.alt) && (
                <span className="px-1.5 py-0.5 rounded-[5px] bg-sky-500 text-slate-950 font-black text-[9.5px] leading-none">
                  ALT
                </span>
              )}
              {(shiftActive || isPhysicalModifierActive.shift) && (
                <span className="px-1.5 py-0.5 rounded-[5px] bg-emerald-500 text-slate-950 font-black text-[9.5px] leading-none">
                  SHIFT
                </span>
              )}
            </div>
            {isAutoQwertyActive && (
              <span
                data-auto-qwerty-badge="true"
                className={`px-1.5 py-0.5 rounded-[5px] text-[9.5px] font-black leading-none whitespace-nowrap ${
                  isDark ? 'bg-sky-900 text-sky-200 border border-sky-600/80' : 'bg-sky-100 text-sky-900 border border-sky-300'
                }`}
              >
                EN تلقائي
              </span>
            )}
            {tableSuggestsAlign && (
              <span
                className={`px-1.5 py-0.5 rounded-[5px] text-[9.5px] font-black leading-none whitespace-nowrap ${
                  isDark ? 'bg-teal-900 text-teal-200 border border-teal-600/80' : 'bg-teal-100 text-teal-900 border border-teal-300'
                }`}
              >
                داخل جدول
              </span>
            )}
            {selectionSuggestsFormat && (
              <span
                className={`px-1.5 py-0.5 rounded-[5px] text-[9.5px] font-black leading-none whitespace-nowrap ${
                  isDark ? 'bg-indigo-900 text-indigo-200 border border-indigo-600/80' : 'bg-indigo-100 text-indigo-900 border border-indigo-300'
                }`}
              >
                نص محدد
              </span>
            )}
          </div>

          <button
            type="button"
            tabIndex={-1}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => {
              if (!shouldAllowControlAction('sticky', 200)) return;
              setIsStickyMode((prev) => !prev);
            }}
            className={`flex items-center gap-1 px-2.5 h-[33px] rounded-[9px] text-[11px] font-bold border border-b-[3px] transition-[transform,box-shadow,background-color] duration-75 active:translate-y-[1.5px] active:border-b-[1px] cursor-pointer shrink-0 touch-manipulation select-none ${
              isStickyMode
                ? 'bg-gradient-to-b from-amber-300 to-amber-500 text-slate-950 border-amber-400 border-b-amber-800 font-black'
                : isDark
                ? 'bg-gradient-to-b from-slate-700 to-slate-800 text-slate-200 hover:from-slate-600 border-slate-500 border-b-slate-950'
                : 'bg-gradient-to-b from-white to-[#e6edf5] text-slate-800 hover:to-slate-200 border-slate-300 border-b-slate-400'
            }`}
            title="تثبيت وضع الاختصارات لتنفيذ أكثر من اختصار متتالي"
          >
            <Pin className={`w-3.5 h-3.5 ${isStickyMode ? 'rotate-45' : ''}`} />
            <span>{isStickyMode ? 'مثبّت' : 'تثبيت'}</span>
          </button>
        </div>

        {/* أزرار الإجراءات السريعة الفورية (مع إبراز تلقائي حسب السياق) */}
        <div className="flex items-center gap-1.5 shrink-0 overflow-x-auto scrollbar-none py-0.5">
          {mode === 'word' ? (
            <>
              {makeActionButton('undo', 'undo', 'تراجع', 'Z', 'تراجع (Ctrl + Z)', <Undo className="w-3.5 h-3.5" />, 'neutral')}
              {makeActionButton('redo', 'redo', 'إعادة', 'Y', 'إعادة (Ctrl + Y)', <Redo className="w-3.5 h-3.5" />, 'neutral')}
              {makeActionButton('save', 'save', 'حفظ', 'S', 'حفظ المستند (Ctrl + S)', <Save className="w-3.5 h-3.5" />, 'emerald')}
              {makeActionButton('copy', 'copy', 'نسخ', 'C', 'نسخ (Ctrl + C)', <Copy className="w-3.5 h-3.5" />, 'sky', selectionSuggestsFormat || tableSuggestsAlign)}
              {makeActionButton('paste', 'paste', 'لصق', 'V', 'لصق (Ctrl + V)', <Clipboard className="w-3.5 h-3.5" />, 'sky', tableSuggestsAlign)}
              {makeActionButton('cut', 'cut', 'قص', 'X', 'قص (Ctrl + X)', <Scissors className="w-3.5 h-3.5" />, 'rose', selectionSuggestsFormat)}
              {makeActionButton('selectAll', 'selectAll', 'الكل', 'A', 'تحديد الكل (Ctrl + A)', <Maximize2 className="w-3.5 h-3.5" />, 'indigo')}
              {makeActionButton('bold', 'bold', 'عريض', 'B', 'عريض (Ctrl + B)', <Bold className="w-3.5 h-3.5" />, 'indigo', selectionSuggestsFormat)}
              {makeActionButton('italic', 'italic', 'مائل', 'I', 'مائل (Ctrl + I)', <Italic className="w-3.5 h-3.5" />, 'indigo', selectionSuggestsFormat)}
              {makeActionButton('underline', 'underline', 'تسطير', 'U', 'تسطير (Ctrl + U)', <Underline className="w-3.5 h-3.5" />, 'indigo', selectionSuggestsFormat)}
              {makeActionButton('alignRight', 'alignRight', 'يمين', 'R', 'محاذاة لليمين (Ctrl + R)', <AlignRight className="w-3.5 h-3.5" />, 'neutral', tableSuggestsAlign)}
              {makeActionButton('alignCenter', 'alignCenter', 'توسيط', 'E', 'توسيط (Ctrl + E)', <AlignCenter className="w-3.5 h-3.5" />, 'neutral', selectionSuggestsFormat || tableSuggestsAlign)}
              {makeActionButton('alignJustify', 'alignJustify', 'ضبط', 'J', 'ضبط كلي (Ctrl + J)', <AlignJustify className="w-3.5 h-3.5" />, 'neutral', tableSuggestsAlign)}
              {makeActionButton('toggleDirection', 'toggleDirection', 'اتجاه', 'Alt+D', 'تبديل اتجاه النص RTL/LTR (Alt + D)', <ArrowLeftRight className="w-3.5 h-3.5" />, 'teal', tableSuggestsAlign)}
              {makeActionButton('replace', 'replace', 'استبدال', 'H', 'بحث واستبدال (Ctrl + H)', <Replace className="w-3.5 h-3.5" />, 'neutral')}
              {makeActionButton('pageBreak', 'pageBreak', 'فاصل', '↵', 'فاصل صفحات فوري (Ctrl + Enter)', <FileText className="w-3.5 h-3.5" />, 'teal')}
              {makeActionButton('print', 'print', 'طباعة', 'P', 'طباعة ومعاينة (Ctrl + P)', <Printer className="w-3.5 h-3.5" />, 'neutral')}
              {makeActionButton('find', 'find', 'بحث', 'F', 'بحث في المستند (Ctrl + F)', <Search className="w-3.5 h-3.5" />, 'neutral')}
              <button
                type="button"
                tabIndex={-1}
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
                className={showBottomShapesMenu ? 'flex items-center gap-1 px-2.5 h-[33px] rounded-[9px] text-[11px] font-bold border border-b-[3px] transition-colors cursor-pointer shrink-0 bg-indigo-600 text-white border-indigo-500 border-b-indigo-900 touch-manipulation select-none' : deckBtnClass('indigo')}
                title="إدراج أشكال وإطارات ومربعات نص"
              >
                <Shapes className="w-3.5 h-3.5" />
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
              {makeActionButton('excelAutoSum', 'excelAutoSum', 'جمع تلقائي', '=', 'دالة الجمع التلقائي (Alt + =)', <Sigma className="w-3.5 h-3.5" />, 'emerald', true)}
              {makeActionButton('undo', 'undo', 'تراجع', 'Z', 'تراجع (Ctrl + Z)', <Undo className="w-3.5 h-3.5" />, 'neutral')}
              {makeActionButton('redo', 'redo', 'إعادة', 'Y', 'إعادة (Ctrl + Y)', <Redo className="w-3.5 h-3.5" />, 'neutral')}
              {makeActionButton('save', 'save', 'حفظ', 'S', 'حفظ المصنف (Ctrl + S)', <Save className="w-3.5 h-3.5" />, 'emerald')}
              {makeActionButton('copy', 'copy', 'نسخ', 'C', 'نسخ (Ctrl + C)', <Copy className="w-3.5 h-3.5" />, 'sky')}
              {makeActionButton('paste', 'paste', 'لصق', 'V', 'لصق (Ctrl + V)', <Clipboard className="w-3.5 h-3.5" />, 'sky')}
              {makeActionButton('clearCell', 'clearCell', 'مسح', '', 'مسح محتوى الخلية (Delete)', <Trash2 className="w-3.5 h-3.5" />, 'rose')}
              {makeActionButton('excelFormatCells', 'excelFormatCells', 'تنسيق الخلايا', '1', 'تنسيق الخلايا والأرقام (Ctrl + 1)', <Table className="w-3.5 h-3.5" />, 'indigo')}
              {makeActionButton('excelEditCell', 'excelEditCell', 'تحرير', 'F2', 'تحرير الخلية (F2)', <Type className="w-3.5 h-3.5" />, 'neutral')}
              {makeActionButton('excelNewLineInCell', 'excelNewLineInCell', 'سطر جديد', '↵', 'سطر جديد داخل الخلية (Alt + Enter)', <CornerDownLeft className="w-3.5 h-3.5" />, 'teal')}
            </>
          )}
        </div>

        {/* أدوات الإغلاق ودليل الاختصارات */}
        <div className="flex items-center gap-1 shrink-0">
          {onToggleKeyboard && (
            <button
              type="button"
              tabIndex={-1}
              onMouseDown={(e) => e.preventDefault()}
              onClick={onToggleKeyboard}
              className={deckBtnClass('teal')}
              title="دليل واختصارات لوحة المفاتيح الكامل (F1)"
            >
              <HelpCircle className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">الدليل</span>
            </button>
          )}
          <button
            type="button"
            tabIndex={-1}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => {
              if (!shouldAllowControlAction('shortcuts-close', 200)) return;
              setCtrlActive(false);
              setAltActive(false);
              setShiftActive(false);
              setIsShortcutsDeckExpanded(false);
            }}
            className={`w-[33px] h-[33px] flex items-center justify-center rounded-[9px] border border-b-[3px] active:translate-y-[1.5px] active:border-b-[1px] transition-colors cursor-pointer shrink-0 touch-manipulation select-none ${
              isDark
                ? 'bg-gradient-to-b from-slate-700 to-slate-800 hover:from-rose-900 hover:to-rose-950 text-slate-200 hover:text-rose-100 border-slate-500 border-b-slate-950'
                : 'bg-gradient-to-b from-white to-[#e6edf5] hover:to-rose-100 text-slate-700 hover:text-rose-800 border-slate-300 border-b-slate-400'
            }`}
            title="إلغاء وضع الاختصارات والخروج (Esc)"
          >
            <X className="w-4 h-4" />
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
            className="fixed top-14 left-1/2 -translate-x-1/2 z-[160] px-3.5 py-2 bg-slate-900/95 text-white border border-slate-600 rounded-[10px] shadow-xl flex items-center gap-2 text-xs font-bold pointer-events-none select-none backdrop-blur-sm"
          >
            <Check className="w-3.5 h-3.5 text-emerald-400 shrink-0" />
            <span>{executedShortcutToast.label}</span>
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
          className="fixed top-14 left-1/2 -translate-x-1/2 z-[160] px-3.5 py-2 bg-slate-900/95 text-white border border-slate-600 rounded-[10px] shadow-xl flex items-center gap-2 text-xs font-bold pointer-events-none select-none backdrop-blur-sm"
        >
          <Check className="w-3.5 h-3.5 text-emerald-400 shrink-0" />
          <span>{executedShortcutToast.label}</span>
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
        className="bottom-ribbon-container fixed left-0 right-0 z-50 bg-gradient-to-r from-blue-900 via-indigo-950 to-sky-900 text-white border-t border-sky-400/40 rounded-t-xl flex items-center justify-between flex-nowrap overflow-x-auto scrollbar-none px-3.5 gap-2.5 select-none shadow-2xl touch-pan-x cursor-grab active:cursor-grabbing no-print"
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

