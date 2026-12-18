import React, { useState, useEffect, useRef, useCallback } from 'react';
import {
  X,
  Minimize2,
  Maximize2,
  RotateCcw,
  Sparkles,
  Copy,
  Check,
  RefreshCw,
  Loader2,
  ClipboardPaste,
  PlusCircle,
  Wand2,
  Move,
  ChevronDown,
  ChevronUp,
  Replace,
  Eye,
  Edit3,
  AlertCircle,
  BookmarkPlus,
  Bookmark,
  Trash2,
  WifiOff,
  Coins,
  Mail,
  AlertTriangle,
  Scale,
  SpellCheck,
  FileText,
  Expand,
  Hash,
  AlignJustify,
  ListOrdered,
  Heading2,
  Table2,
  LayoutTemplate,
  CheckCircle2,
  Columns2,
  Eraser,
  PenTool,
  Sigma,
  BarChart3,
  DollarSign,
  Send,
  FileSpreadsheet,
  SlidersHorizontal,
} from 'lucide-react';
import {
  ExternalAiPlatformId,
  STUDIO_TARGET_SCOPES,
  SavedStudioFormat,
  StudioQuotaState,
  StudioTargetScope,
  activateStudioQuotaTimer,
  applyOfflineStudioFormatting,
  consumeStudioCredit,
  deleteStudioFormat,
  formatTimeUntilNextRenewal,
  getExternalAiPlatformConfig,
  hasSavedStudioTargetScope,
  isPreparedExternalPromptWrapper,
  isStudioQuotaExhausted,
  loadStudioQuotaState,
  loadStudioSavedFormats,
  loadStudioTargetScope,
  pauseStudioQuotaTimer,
  prepareExternalAiPayload,
  saveStudioFormat,
  saveStudioTargetScope,
  switchStudioGmailAndResetQuota,
} from '../../utils/externalAiPlatforms';
import { callWordAiChunked, type WordAiChunkProgress } from '../../services/wordAiClient';
import { plainTextToPrintHtml, sanitizeAiPrintHtml } from '../../utils/aiHtmlSanitizer';
import {
  DEFAULT_ADAPTIVE_KASHIDA_CONFIG,
  STUDIO_SINGLE_ROW_HEIGHT_CSS,
  correctArabicNumbersAndAmounts,
  extractStructuredRtlSelection,
  formatHtmlWithPaperLayout,
  loadAdaptiveKashidaConfig,
  normalizeCanvaImportedHtml,
  normalizePaperSize,
  saveAdaptiveKashidaConfig,
  stripRandomKashidaAndNormalizeArabic,
  suggestPageLayoutForPaper,
  type AdaptiveKashidaConfig,
  type CanvaKashidaLevel,
  type SupportedPaperKey,
} from '../../utils/paperDimensions';
import {
  EXCEL_TARGET_SCOPES,
  executeLocalExcelAiAction,
  extractScopedExcelData,
  type ExcelAiAction,
  type ExcelAiExecutionResult,
  type ExcelAiScope,
} from '../../utils/excelAiEngine';
import type { CellData, ExcelSheet } from '../../types';
import type { WordAiApplyMode } from './WordAiDockedPanel';

export interface PlatformMiniWindowProps {
  isOpen: boolean;
  platform: ExternalAiPlatformId;
  editorMode?: 'word' | 'excel';
  onSelectPlatform?: (platform: ExternalAiPlatformId) => void;
  onClose: () => void;
  isFocused?: boolean;
  onFocus?: () => void;
  sourceText: string;
  activePageText?: string;
  documentText: string;
  documentTitle?: string;
  hasActiveSelectionOrParagraph?: boolean;
  activePageIndex?: number;
  totalPagesCount?: number;
  paperSize?: string;
  orientation?: 'portrait' | 'landscape';
  margins?: string;
  customMargins?: { top?: number; bottom?: number; left?: number; right?: number };
  fontSize?: number;
  fontFamily?: string;
  lineSpacing?: number;
  getScopedEditorData?: (scope: StudioTargetScope) => {
    text: string;
    pageIndex: number;
    totalPages: number;
    hasSelection: boolean;
  };
  onApplyText: (text: string, mode: WordAiApplyMode, isHtml?: boolean, targetPageIndex?: number) => void;
  // Excel mode props
  excelSheet?: ExcelSheet;
  selectedCell?: string;
  selectedRange?: { start: string; end: string } | null;
  onApplyExcelResult?: (payload: {
    cellUpdates?: Record<string, Partial<CellData>>;
    suggestedChart?: { type: 'column' | 'pie' | 'line'; range: string; title: string };
    mode: 'cell' | 'batch' | 'chart';
  }) => void;
  onUndo?: () => void;
  canUndo?: boolean;
  onRestoreCaret?: () => void;
  onSyncStatus?: (msg: string) => void;
  resultText: string;
  onResultTextChange: (text: string) => void;
  containerRef?: React.RefObject<HTMLDivElement | null>;
  isDark?: boolean;
}

const getDefaultStudioOffset = (platform: ExternalAiPlatformId): { x: number; y: number } => {
  if (typeof window !== 'undefined' && window.innerWidth < 640) {
    return { x: 0, y: 0 };
  }
  if (platform === 'chatgpt') return { x: -56, y: 20 };
  if (platform === 'canva') return { x: 56, y: 38 };
  return { x: 0, y: 0 };
};

type MiniActionKind =
  | 'enhance_text'
  | 'rewrite_legal'
  | 'rewrite_formal'
  | 'proofread'
  | 'summarize'
  | 'expand'
  | 'draft'
  | 'correct_numbers'
  | 'clean_spaces'
  | 'format_paragraphs'
  | 'kashida_fill'
  | 'create_table'
  | 'columns'
  | 'restructure'
  | 'custom_command'
  | ExcelAiAction;

const isExcelAiAction = (act: MiniActionKind): act is ExcelAiAction =>
  act.startsWith('excel_');

export const PlatformMiniWindow: React.FC<PlatformMiniWindowProps> = React.memo(({
  isOpen,
  platform,
  editorMode = 'word',
  onClose,
  isFocused = true,
  onFocus,
  sourceText,
  activePageText = '',
  documentText,
  documentTitle = '',
  activePageIndex = 0,
  totalPagesCount = 1,
  paperSize = 'A4',
  orientation = 'portrait',
  margins = 'minimum',
  customMargins,
  fontSize,
  fontFamily,
  lineSpacing = 1.6,
  getScopedEditorData,
  onApplyText,
  excelSheet,
  selectedCell = 'A1',
  selectedRange = null,
  onApplyExcelResult,
  onUndo,
  canUndo = false,
  onRestoreCaret,
  onSyncStatus,
  resultText,
  onResultTextChange,
  containerRef,
  isDark = false,
}) => {
  const isExcel = editorMode === 'excel';
  const [isMinimized, setIsMinimized] = useState(false);
  const [isExpanded, setIsExpanded] = useState(false);
  const [miniInput, setMiniInput] = useState('');
  const [freeformPrompt, setFreeformPrompt] = useState('');
  const [activeAction, setActiveAction] = useState<MiniActionKind>(
    isExcel
      ? 'excel_analyze'
      : platform === 'canva'
      ? 'format_paragraphs'
      : platform === 'chatgpt'
      ? 'restructure'
      : 'rewrite_legal'
  );
  const [isProcessing, setIsProcessing] = useState(false);
  const [chunkProgress, setChunkProgress] = useState<WordAiChunkProgress | null>(null);
  const [statusMessage, setStatusMessage] = useState('');
  const [isErrorStatus, setIsErrorStatus] = useState(false);
  const [miniResultHtml, setMiniResultHtml] = useState('');
  const [resultViewMode, setResultViewMode] = useState<'preview' | 'raw'>('preview');
  const [copiedPrompt, setCopiedPrompt] = useState(false);
  const [copiedResult, setCopiedResult] = useState(false);
  const [appliedFlash, setAppliedFlash] = useState<string | null>(null);
  const [savedFormats, setSavedFormats] = useState<SavedStudioFormat[]>(() => loadStudioSavedFormats(platform));
  const [showSavedFormats, setShowSavedFormats] = useState(false);
  const [showSaveTitleBox, setShowSaveTitleBox] = useState(false);
  const [saveTitleInput, setSaveTitleInput] = useState('');
  const [isOfflineMode, setIsOfflineMode] = useState<boolean>(
    typeof navigator !== 'undefined' ? navigator.onLine === false : false
  );
  const [quotaState, setQuotaState] = useState<StudioQuotaState>(() => loadStudioQuotaState(platform));
  const quotaRef = useRef<StudioQuotaState>(quotaState);
  quotaRef.current = quotaState;
  const [showGmailSwitcher, setShowGmailSwitcher] = useState(false);
  const [gmailInput, setGmailInput] = useState(() => loadStudioQuotaState(platform).gmailAccount);
  const [gmailError, setGmailError] = useState('');

  // Word scope vs Excel scope
  const [targetScope, setTargetScope] = useState<StudioTargetScope>(() =>
    loadStudioTargetScope(platform, 'paragraph')
  );
  const [excelScope, setExcelScope] = useState<ExcelAiScope>('range');
  const [excelExecResult, setExcelExecResult] = useState<ExcelAiExecutionResult | null>(null);
  const [numberingToggle, setNumberingToggle] = useState<'ordered' | 'bullet'>('ordered');
  const [canvaKashidaLevel, setCanvaKashidaLevel] = useState<CanvaKashidaLevel>(() => {
    try {
      const saved = typeof window !== 'undefined' ? window.localStorage?.getItem('office_canva_kashida_level_v1') : null;
      if (saved === 'low' || saved === 'medium' || saved === 'high') return saved;
    } catch {}
    return 'medium';
  });
  const [adaptiveKashidaConfig, setAdaptiveKashidaConfig] = useState<AdaptiveKashidaConfig>(() =>
    loadAdaptiveKashidaConfig()
  );
  const [showKashidaSettings, setShowKashidaSettings] = useState(false);
  const scopedPageIndexRef = useRef<number>(activePageIndex);
  scopedPageIndexRef.current = activePageIndex;

  // Drag & manual resize offsets
  const [dragOffset, setDragOffset] = useState<{ x: number; y: number }>(() => getDefaultStudioOffset(platform));
  const [customSize, setCustomSize] = useState<{ width: number; height: number } | null>(null);

  const dragStartRef = useRef<{
    pointerX: number;
    pointerY: number;
    origX: number;
    origY: number;
  } | null>(null);

  const resizeStartRef = useRef<{
    pointerX: number;
    pointerY: number;
    origW: number;
    origH: number;
  } | null>(null);

  const windowBoxRef = useRef<HTMLDivElement | null>(null);
  const config = getExternalAiPlatformConfig(platform);
  const normalizedPaper: SupportedPaperKey = normalizePaperSize(paperSize);

  const emitQuotaUpdated = useCallback(() => {
    if (typeof window !== 'undefined') {
      window.dispatchEvent(new CustomEvent('word-studio-quota-updated', { detail: { platform } }));
    }
  }, [platform]);

  const fetchScopeSnapshot = useCallback(
    (scope: StudioTargetScope) => {
      if (getScopedEditorData) {
        return getScopedEditorData(scope);
      }
      const liveSel = extractStructuredRtlSelection();
      const fallbackText =
        scope === 'paragraph'
          ? liveSel || sourceText.trim() || activePageText.trim().split('\n')[0] || ''
          : scope === 'selection'
          ? liveSel || sourceText.trim()
          : scope === 'currentPage'
          ? activePageText.trim()
          : documentText.trim();
      return {
        text: fallbackText,
        pageIndex: activePageIndex,
        totalPages: totalPagesCount,
        hasSelection: Boolean(liveSel || sourceText.trim()),
      };
    },
    [activePageIndex, activePageText, documentText, getScopedEditorData, sourceText, totalPagesCount]
  );

  const fetchExcelSnapshot = useCallback(
    (scope: ExcelAiScope) => {
      return extractScopedExcelData(excelSheet, selectedCell, selectedRange, scope);
    },
    [excelSheet, selectedCell, selectedRange]
  );

  const resolveApplyModeForScope = useCallback(
    (scope: StudioTargetScope): WordAiApplyMode => {
      if (scope === 'allPages') return 'replaceDocument';
      if (scope === 'currentPage') return 'replacePage';
      if (scope === 'paragraph') return 'replaceParagraph';
      return 'replace';
    },
    []
  );

  useEffect(() => {
    const syncNet = () => setIsOfflineMode(typeof navigator !== 'undefined' ? navigator.onLine === false : false);
    window.addEventListener('online', syncNet);
    window.addEventListener('offline', syncNet);
    return () => {
      window.removeEventListener('online', syncNet);
      window.removeEventListener('offline', syncNet);
    };
  }, []);

  // Sync incoming selection/paragraph/page/document OR Excel sheet/cell on open
  useEffect(() => {
    if (!isOpen) return;
    setIsMinimized(false);
    setIsErrorStatus(false);
    setSavedFormats(loadStudioSavedFormats(platform));
    const resumed = activateStudioQuotaTimer(platform);
    setQuotaState(resumed);
    quotaRef.current = resumed;
    setGmailInput(resumed.gmailAccount);
    emitQuotaUpdated();

    if (isExcel) {
      const nextExcelScope: ExcelAiScope =
        selectedRange && selectedRange.start !== selectedRange.end ? 'range' : 'sheet';
      setExcelScope(nextExcelScope);
      const snap = fetchExcelSnapshot(nextExcelScope);
      setMiniInput(snap.text);
      setActiveAction('excel_analyze');
      setStatusMessage(
        `استديو ${config.name} جاهز في وضع Excel (${snap.activeRangeStr} — ${snap.nonEmptyCount} خلية نشطة) — الرصيد: ${resumed.remainingCredits}/${resumed.totalCredits}`
      );
      return;
    }

    const selSnap = fetchScopeSnapshot('selection');
    const resolvedScope: StudioTargetScope = hasSavedStudioTargetScope(platform)
      ? loadStudioTargetScope(platform, 'paragraph')
      : selSnap.hasSelection
      ? 'selection'
      : 'paragraph';
    setTargetScope(resolvedScope);
    const scopedSnap = fetchScopeSnapshot(resolvedScope);
    scopedPageIndexRef.current = scopedSnap.pageIndex;
    setMiniInput(scopedSnap.text);

    if (platform === 'canva') {
      setActiveAction('format_paragraphs');
    } else if (platform === 'chatgpt') {
      setActiveAction('restructure');
    } else {
      setActiveAction('rewrite_legal');
    }
    setStatusMessage(
      `استديو ${config.name} جاهز — الرصيد يُحتسب بالإنتاج الفعلي المنجز فقط (${resumed.remainingCredits}/${resumed.totalCredits}).`
    );
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isOpen, platform, editorMode]);

  const isQuotaExhausted = isStudioQuotaExhausted(quotaState);

  useEffect(() => {
    if (!isOpen || isMinimized) {
      const paused = pauseStudioQuotaTimer(platform);
      setQuotaState(paused);
      quotaRef.current = paused;
      emitQuotaUpdated();
      return;
    }

    const active = activateStudioQuotaTimer(platform);
    setQuotaState(active);
    quotaRef.current = active;
    emitQuotaUpdated();
  }, [emitQuotaUpdated, isMinimized, isOpen, platform]);

  // Drag & resize pointer listeners
  useEffect(() => {
    const onPointerMove = (e: PointerEvent) => {
      if (dragStartRef.current) {
        const dx = e.clientX - dragStartRef.current.pointerX;
        const dy = e.clientY - dragStartRef.current.pointerY;
        const bounds = containerRef?.current?.getBoundingClientRect();
        const maxShiftX = bounds ? Math.max(120, bounds.width * 0.42) : 280;
        const maxShiftY = bounds ? Math.max(100, bounds.height * 0.4) : 250;
        setDragOffset({
          x: Math.max(-maxShiftX, Math.min(maxShiftX, dragStartRef.current.origX + dx)),
          y: Math.max(-maxShiftY, Math.min(maxShiftY, dragStartRef.current.origY + dy)),
        });
      } else if (resizeStartRef.current) {
        const dx = resizeStartRef.current.pointerX - e.clientX;
        const dy = e.clientY - resizeStartRef.current.pointerY;
        const bounds = containerRef?.current?.getBoundingClientRect();
        const maxW = bounds ? Math.max(340, bounds.width - 20) : 920;
        const maxH = bounds ? Math.max(290, bounds.height - 20) : 720;
        setCustomSize({
          width: Math.max(330, Math.min(maxW, resizeStartRef.current.origW + dx)),
          height: Math.max(290, Math.min(maxH, resizeStartRef.current.origH + dy)),
        });
      }
    };

    const onPointerUp = () => {
      dragStartRef.current = null;
      resizeStartRef.current = null;
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    window.addEventListener('pointercancel', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
      window.removeEventListener('pointercancel', onPointerUp);
    };
  }, [containerRef]);

  const handleResetSizeAndPosition = useCallback(() => {
    setIsMinimized(false);
    setIsExpanded(false);
    setCustomSize(null);
    setDragOffset(getDefaultStudioOffset(platform));
    setStatusMessage(`تمت إعادة ضبط حجم وموضع نافذة ${config.name} ✓`);
  }, [config.name, platform]);

  const handleNonInputMouseDown = (e: React.MouseEvent) => {
    onFocus?.();
    const target = e.target as HTMLElement;
    if (!target.closest('textarea, input, select')) {
      e.preventDefault();
    }
  };

  const commitProductionCredit = useCallback(
    (producedText: string) => {
      const words = Math.max(1, (producedText || '').trim().split(/\s+/).filter(Boolean).length);
      if (!(producedText || '').trim()) return;
      const creditCheck = consumeStudioCredit(platform, words);
      setQuotaState(creditCheck.state);
      quotaRef.current = creditCheck.state;
      emitQuotaUpdated();
    },
    [emitQuotaUpdated, platform]
  );

  const applyLocalOfflineFallback = useCallback(
    (
      textToProcess: string,
      actionToRun: MiniActionKind,
      overrideKashidaLevel?: CanvaKashidaLevel,
      overrideAdaptiveConfig?: AdaptiveKashidaConfig
    ) => {
      const effectiveLevel = overrideKashidaLevel ?? canvaKashidaLevel;
      const effectiveConfig = overrideAdaptiveConfig ?? adaptiveKashidaConfig;
      const offline = applyOfflineStudioFormatting(platform, textToProcess, actionToRun, {
        kashidaLevel: effectiveLevel,
        paperSize: normalizedPaper,
        orientation: orientation === 'landscape' ? 'landscape' : 'portrait',
        margins,
        customMargins,
        fontSize,
        fontFamily,
        lineSpacing,
        adaptiveConfig: effectiveConfig,
      });
      const keepIntentionalKashida =
        actionToRun === 'kashida_fill' ||
        /data-canva-kashida=["']true["']|data-kashida=/.test(offline.resultHtml || '');
      const cleanText = keepIntentionalKashida
        ? offline.resultText
        : stripRandomKashidaAndNormalizeArabic(offline.resultText);
      const rawNormalized = normalizeCanvaImportedHtml(sanitizeAiPrintHtml(offline.resultHtml), lineSpacing) || offline.resultHtml;
      const normalized = keepIntentionalKashida
        ? rawNormalized
        : stripRandomKashidaAndNormalizeArabic(rawNormalized);
      setMiniResultHtml(normalized);
      setResultViewMode('preview');
      onResultTextChange(cleanText);
      commitProductionCredit(cleanText);
      setIsErrorStatus(false);
      setStatusMessage(offline.note);
      onSyncStatus?.(offline.note);
    },
    [
      adaptiveKashidaConfig,
      canvaKashidaLevel,
      commitProductionCredit,
      customMargins,
      fontFamily,
      fontSize,
      lineSpacing,
      margins,
      normalizedPaper,
      onResultTextChange,
      onSyncStatus,
      orientation,
      platform,
    ]
  );

  const handleSelectTargetScope = useCallback(
    (nextScope: StudioTargetScope, persist: boolean = true) => {
      setTargetScope(nextScope);
      if (persist) {
        saveStudioTargetScope(platform, nextScope);
      }
      const snap = fetchScopeSnapshot(nextScope);
      scopedPageIndexRef.current = snap.pageIndex;
      setMiniInput(snap.text);
      const wordCount = snap.text.split(/\s+/).filter(Boolean).length;

      setIsErrorStatus(false);
      if (nextScope === 'paragraph') {
        setStatusMessage(
          snap.text.trim()
            ? `تم جلب «الفقرات المحددة» من حاوية المحرر (${wordCount} كلمة) ✓`
            : 'ضع المؤشر داخل فقرة في صفحة المحرر ليتم جلبها تلقائياً.'
        );
      } else if (nextScope === 'selection') {
        setStatusMessage(
          snap.text.trim()
            ? `تم جلب «النص المحدد» من حاوية المحرر (${wordCount} كلمة) ✓`
            : 'لا يوجد نص مظلل حالياً في المحرر — حدد نصاً أو اختر «الفقرات المحددة» / «الصفحة الحالية».'
        );
      } else if (nextScope === 'currentPage') {
        setStatusMessage(
          `تم جلب «الصفحة الحالية» (صفحة ${snap.pageIndex + 1} من ${snap.totalPages} — ${wordCount} كلمة) ✓`
        );
      } else {
        setStatusMessage(
          `تم جلب «كل المستند» بالترتيب (${snap.totalPages} صفحة — ${wordCount} كلمة) ✓`
        );
      }
    },
    [fetchScopeSnapshot, platform]
  );

  const handleSelectExcelScope = useCallback(
    (nextScope: ExcelAiScope) => {
      setExcelScope(nextScope);
      const snap = fetchExcelSnapshot(nextScope);
      setMiniInput(snap.text);
      setIsErrorStatus(false);
      const scopeLabel =
        nextScope === 'cell' ? `الخلية النشطة (${selectedCell})` : nextScope === 'range' ? `النطاق (${snap.activeRangeStr})` : `الورقة كاملة (${snap.activeRangeStr})`;
      setStatusMessage(`تم جلب ${scopeLabel} — ${snap.nonEmptyCount} خلية معبأة ✓`);
    },
    [fetchExcelSnapshot, selectedCell]
  );

  const handleRunExcelAi = useCallback(
    async (actionToRun: ExcelAiAction, overridePrompt?: string) => {
      if (!excelSheet) {
        setIsErrorStatus(true);
        setStatusMessage('لا توجد ورقة Excel نشطة حالياً.');
        return;
      }

      const latestQuota = loadStudioQuotaState(platform);
      if (isStudioQuotaExhausted(latestQuota)) {
        setQuotaState(latestQuota);
        quotaRef.current = latestQuota;
        emitQuotaUpdated();
        setIsErrorStatus(true);
        setStatusMessage(`نفد رصيد الإنتاج المنجز (${latestQuota.totalCredits}) الخاص باستديو ${config.name}.`);
        setShowGmailSwitcher(true);
        return;
      }

      const snap = fetchExcelSnapshot(excelScope);
      if (!miniInput.trim() && snap.text) {
        setMiniInput(snap.text);
      }

      setActiveAction(actionToRun);
      setIsProcessing(true);
      setIsErrorStatus(false);
      setStatusMessage('');

      try {
        const effectivePrompt = (overridePrompt ?? freeformPrompt).trim();
        const localExec = executeLocalExcelAiAction({
          action: actionToRun,
          sheet: excelSheet,
          selectedCell,
          selectedRange,
          scope: excelScope,
          prompt: effectivePrompt,
          customInputText: miniInput,
        });

        setExcelExecResult(localExec);
        setMiniResultHtml(sanitizeAiPrintHtml(localExec.resultHtml));
        setResultViewMode('preview');
        onResultTextChange(localExec.summaryText);

        // If user entered a natural-language formula or complex analysis question and we're online, enrich via AI
        if (
          effectivePrompt &&
          !effectivePrompt.startsWith('=') &&
          !isOfflineMode &&
          (actionToRun === 'excel_formula' || actionToRun === 'excel_explain_formula' || actionToRun === 'excel_analyze')
        ) {
          const serverAction =
            actionToRun === 'excel_formula'
              ? 'excel_formula'
              : actionToRun === 'excel_explain_formula'
              ? 'excel_explain_formula'
              : 'excel_analyze';
          const aiRes = await callWordAiChunked({
            action: serverAction,
            text: miniInput.trim() || snap.text,
            prompt: `الخلية النشطة: ${selectedCell} | النطاق: ${snap.activeRangeStr}\nالطلب: ${effectivePrompt}`,
            documentContext: `ورقة: ${excelSheet.name} | النطاق: ${snap.activeRangeStr}`,
          });
          if (!aiRes.error && aiRes.result.trim()) {
            const formulaMatch = aiRes.result.match(/=[A-Z0-9_]+\([^)\n]*\)/i);
            const enrichedUpdates =
              actionToRun === 'excel_formula' && formulaMatch
                ? { [selectedCell]: { formula: formulaMatch[0], value: '' } }
                : localExec.cellUpdates;
            setExcelExecResult({
              ...localExec,
              cellUpdates: enrichedUpdates,
              summaryText: aiRes.result,
              resultHtml: aiRes.resultHtml || plainTextToPrintHtml(aiRes.result, 1.5),
            });
            setMiniResultHtml(sanitizeAiPrintHtml(aiRes.resultHtml || plainTextToPrintHtml(aiRes.result, 1.5)));
            onResultTextChange(aiRes.result);
            commitProductionCredit(aiRes.result);
            setStatusMessage(aiRes.metadata?.summaryNote || localExec.note);
            onSyncStatus?.(aiRes.metadata?.summaryNote || localExec.note);
            return;
          }
        }

        commitProductionCredit(localExec.summaryText);
        setStatusMessage(localExec.note);
        onSyncStatus?.(localExec.note);
      } catch {
        setIsErrorStatus(true);
        setStatusMessage('تعذّر تنفيذ مهمة Excel حالياً.');
      } finally {
        setIsProcessing(false);
      }
    },
    [
      commitProductionCredit,
      config.name,
      emitQuotaUpdated,
      excelScope,
      excelSheet,
      fetchExcelSnapshot,
      freeformPrompt,
      isOfflineMode,
      miniInput,
      onResultTextChange,
      onSyncStatus,
      platform,
      selectedCell,
      selectedRange,
    ]
  );

  const handleRunMiniAi = useCallback(
    async (
      actionToRun: MiniActionKind = activeAction,
      overridePrompt?: string,
      overrideKashidaLevel?: CanvaKashidaLevel,
      overrideAdaptiveConfig?: AdaptiveKashidaConfig
    ) => {
      if (isExcel) {
        const targetExcelAction: ExcelAiAction = isExcelAiAction(actionToRun)
          ? actionToRun
          : 'excel_analyze';
        await handleRunExcelAi(targetExcelAction, overridePrompt);
        return;
      }

      if (isExcelAiAction(actionToRun)) {
        return;
      }

      const latestQuota = loadStudioQuotaState(platform);
      if (isStudioQuotaExhausted(latestQuota)) {
        setQuotaState(latestQuota);
        quotaRef.current = latestQuota;
        emitQuotaUpdated();
        setIsErrorStatus(true);
        setStatusMessage(
          `نفد رصيد الإنتاج المنجز (${latestQuota.totalCredits}) الخاص باستديو ${config.name} — بدّل حساب Gmail لإعادة الضبط.`
        );
        setShowGmailSwitcher(true);
        return;
      }

      const freshSnap = fetchScopeSnapshot(targetScope);
      if (freshSnap.pageIndex >= 0) {
        scopedPageIndexRef.current = freshSnap.pageIndex;
      }
      const promptToUse = (overridePrompt ?? freeformPrompt).trim();
      const textToProcess = miniInput.trim() || freshSnap.text.trim();
      if (!textToProcess && actionToRun !== 'draft' && actionToRun !== 'custom_command') {
        setIsErrorStatus(true);
        setStatusMessage(
          targetScope === 'selection'
            ? 'لا يوجد نص محدد — ظلل نصاً في الصفحة أو اختر «الفقرات المحددة» / «الصفحة الحالية».'
            : 'اكتب نصاً أو انقر «جلب» من حاوية المحرر أولاً.'
        );
        return;
      }
      if (!miniInput.trim() && textToProcess) {
        setMiniInput(textToProcess);
      }

      setActiveAction(actionToRun);
      setIsProcessing(true);
      setChunkProgress(null);
      setIsErrorStatus(false);
      setStatusMessage('');

      // Canva Smart Line-Fill Kashida (منخفض / متوسط / ممتلئ) — تنفيذ فوري مع قياس فراغ السطر الأخير وعزل الفقرات
      if (actionToRun === 'kashida_fill') {
        const effectiveLevel = overrideKashidaLevel ?? canvaKashidaLevel;
        applyLocalOfflineFallback(textToProcess, 'kashida_fill', effectiveLevel, overrideAdaptiveConfig);
        setIsProcessing(false);
        return;
      }

      // Fast deterministic numeric/amount repair (<10ms)
      if (actionToRun === 'correct_numbers') {
        const corr = correctArabicNumbersAndAmounts(textToProcess);
        const cleanText = stripRandomKashidaAndNormalizeArabic(corr.text);
        const normalizedHtml = stripRandomKashidaAndNormalizeArabic(
          normalizeCanvaImportedHtml(sanitizeAiPrintHtml(corr.html), lineSpacing) || corr.html
        );
        setMiniResultHtml(normalizedHtml);
        setResultViewMode('preview');
        onResultTextChange(cleanText);
        commitProductionCredit(cleanText);
        const msg = `تم تصحيح الأرقام والمبالغ وفواصل الآلاف وحماية تسلسل «لا» (${corr.correctionsCount} تعديل) ✓`;
        setStatusMessage(msg);
        onSyncStatus?.(msg);
        setIsProcessing(false);
        return;
      }

      // Fast deterministic multi-column formatting
      if (actionToRun === 'columns') {
        const colFormatted = formatHtmlWithPaperLayout(textToProcess, {
          alignment: 'justify',
          paperSize: normalizedPaper,
          lineSpacing,
          columnCount: 2,
          applyUnifiedPreset: true,
        });
        const cleanHtml = stripRandomKashidaAndNormalizeArabic(
          normalizeCanvaImportedHtml(sanitizeAiPrintHtml(colFormatted.html), lineSpacing) ||
            colFormatted.html
        );
        setMiniResultHtml(cleanHtml);
        setResultViewMode('preview');
        onResultTextChange(colFormatted.text);
        commitProductionCredit(colFormatted.text);
        const msg = `تم تنسيق المحتوى بنظام الأعمدة المتناسقة مع ورقة ${normalizedPaper} ✓`;
        setStatusMessage(msg);
        onSyncStatus?.(msg);
        setIsProcessing(false);
        return;
      }

      try {
        const mappedAction =
          actionToRun === 'rewrite_legal' || actionToRun === 'rewrite_formal'
            ? 'rewrite'
            : actionToRun;
        const mappedStyle =
          actionToRun === 'rewrite_legal'
            ? 'legal'
            : actionToRun === 'rewrite_formal'
            ? 'formal'
            : platform === 'gemini'
            ? 'legal'
            : 'formal';

        const res = await callWordAiChunked(
          {
            action: mappedAction,
            text: textToProcess || promptToUse,
            prompt: promptToUse || undefined,
            style: mappedStyle,
            documentContext: documentText.slice(0, 6000),
          },
          (prog) => {
            setChunkProgress(prog);
            const partialNormalized = stripRandomKashidaAndNormalizeArabic(
              normalizeCanvaImportedHtml(sanitizeAiPrintHtml(prog.partialHtml), lineSpacing) ||
                prog.partialHtml
            );
            setMiniResultHtml(partialNormalized);
            setResultViewMode('preview');
            onResultTextChange(stripRandomKashidaAndNormalizeArabic(prog.partialText));
          }
        );

        if (res.error || !res.result.trim()) {
          applyLocalOfflineFallback(textToProcess || promptToUse, actionToRun);
          return;
        }

        const cleanResultText = stripRandomKashidaAndNormalizeArabic(res.result);
        const rawHtml = res.resultHtml
          ? sanitizeAiPrintHtml(res.resultHtml)
          : plainTextToPrintHtml(cleanResultText, lineSpacing);
        const formattedHtml = stripRandomKashidaAndNormalizeArabic(
          normalizeCanvaImportedHtml(rawHtml, lineSpacing) || rawHtml
        );
        setMiniResultHtml(formattedHtml);
        setResultViewMode('preview');
        onResultTextChange(cleanResultText);
        commitProductionCredit(cleanResultText);
        setIsErrorStatus(false);
        const msg =
          res.metadata?.summaryNote ||
          `تم الإنتاج عبر استديو ${config.name} بصيغة RTL متوافقة مع الورقة (${normalizedPaper}) ✓`;
        setStatusMessage(msg);
        onSyncStatus?.(msg);
      } catch {
        applyLocalOfflineFallback(textToProcess || promptToUse, actionToRun);
      } finally {
        setIsProcessing(false);
        setChunkProgress(null);
      }
    },
    [
      activeAction,
      applyLocalOfflineFallback,
      canvaKashidaLevel,
      commitProductionCredit,
      config.name,
      documentText,
      emitQuotaUpdated,
      fetchScopeSnapshot,
      freeformPrompt,
      handleRunExcelAi,
      isExcel,
      lineSpacing,
      miniInput,
      normalizedPaper,
      onResultTextChange,
      onSyncStatus,
      platform,
      targetScope,
    ]
  );

  // Instant formatting & paper layout actions (zero wait, bound to paperDimensions.ts)
  const handleInstantLayoutFormat = useCallback(
    (
      kind: 'justify' | 'numbering' | 'headings' | 'table' | 'columns' | 'paperLayout',
      overrideNumbering?: 'ordered' | 'bullet'
    ) => {
      const sourceToFormat =
        resultText.trim() || miniInput.trim() || fetchScopeSnapshot(targetScope).text.trim();
      if (!sourceToFormat) {
        setIsErrorStatus(true);
        setStatusMessage('يرجى جلب نص من المحرر أو كتابته أولاً لتنسيقه.');
        return;
      }

      if (!miniInput.trim()) {
        setMiniInput(sourceToFormat);
      }

      if (kind === 'headings') {
        void handleRunMiniAi('restructure');
        return;
      }
      if (kind === 'table') {
        void handleRunMiniAi('create_table');
        return;
      }
      if (kind === 'columns') {
        void handleRunMiniAi('columns');
        return;
      }

      if (kind === 'paperLayout') {
        const layout = suggestPageLayoutForPaper(normalizedPaper, sourceToFormat);
        const normalized = stripRandomKashidaAndNormalizeArabic(
          normalizeCanvaImportedHtml(sanitizeAiPrintHtml(layout.html), lineSpacing) || layout.html
        );
        setMiniResultHtml(normalized);
        setResultViewMode('preview');
        onResultTextChange(layout.text);
        setIsErrorStatus(false);
        setStatusMessage(layout.summaryNote);
        onSyncStatus?.(layout.summaryNote);
        return;
      }

      const nextNumStyle = overrideNumbering ?? numberingToggle;
      const formatted = formatHtmlWithPaperLayout(sourceToFormat, {
        alignment: 'justify',
        numberingStyle: kind === 'numbering' ? nextNumStyle : 'none',
        paperSize: normalizedPaper,
        lineSpacing,
      });

      const normalized = stripRandomKashidaAndNormalizeArabic(
        normalizeCanvaImportedHtml(sanitizeAiPrintHtml(formatted.html), lineSpacing) || formatted.html
      );
      setMiniResultHtml(normalized);
      setResultViewMode('preview');
      onResultTextChange(stripRandomKashidaAndNormalizeArabic(formatted.text));
      setIsErrorStatus(false);
      const labelMsg =
        kind === 'justify'
          ? `تم ضبط الفقرات ومحاذاة RTL بنجاح ✓`
          : `تم تطبيق ${nextNumStyle === 'ordered' ? 'ترقيم البنود (1، 2، 3)' : 'التعداد النقطي'} بنجاح ✓`;
      setStatusMessage(labelMsg);
      onSyncStatus?.(labelMsg);
    },
    [
      fetchScopeSnapshot,
      handleRunMiniAi,
      lineSpacing,
      miniInput,
      normalizedPaper,
      numberingToggle,
      onResultTextChange,
      onSyncStatus,
      resultText,
      targetScope,
    ]
  );

  const handleSwitchStudioGmail = useCallback(
    (candidateGmail?: string) => {
      const targetEmail = (candidateGmail ?? gmailInput).trim();
      const res = switchStudioGmailAndResetQuota(platform, targetEmail);
      if (!res.ok) {
        setGmailError(res.error || 'يرجى إدخال بريد Gmail صالح.');
        return;
      }
      setGmailError('');
      setQuotaState(res.state);
      quotaRef.current = res.state;
      setGmailInput(res.state.gmailAccount);
      setShowGmailSwitcher(false);
      setIsErrorStatus(false);
      emitQuotaUpdated();
      const msg = `تم تبديل حساب استديو ${config.name} إلى (${res.state.gmailAccount}) وإعادة ضبط رصيد الإنتاج (${res.state.totalCredits}) ✓`;
      setStatusMessage(msg);
      onSyncStatus?.(msg);
    },
    [config.name, emitQuotaUpdated, gmailInput, onSyncStatus, platform]
  );

  const handleSaveCurrentFormatOffline = useCallback(() => {
    const htmlOut = miniResultHtml.trim();
    const textOut = resultText.trim() || miniInput.trim();
    if (!htmlOut && !textOut) {
      setIsErrorStatus(true);
      setStatusMessage('لا يوجد تنسيق أو نص لحفظه — نفّذ المعالجة أو الصق النص أولاً.');
      return;
    }
    const cleanHtml = htmlOut
      ? normalizeCanvaImportedHtml(sanitizeAiPrintHtml(htmlOut), lineSpacing) || htmlOut
      : normalizeCanvaImportedHtml(plainTextToPrintHtml(textOut, lineSpacing), lineSpacing) ||
        plainTextToPrintHtml(textOut, lineSpacing);
    const fallbackTitle = `تنسيق ${config.name} — ${new Date().toLocaleTimeString('ar-SA', {
      hour: '2-digit',
      minute: '2-digit',
    })}`;
    const title = saveTitleInput.trim() || fallbackTitle;
    const nextList = saveStudioFormat(platform, {
      title,
      action: activeAction,
      html: cleanHtml,
      text: textOut || cleanHtml.replace(/<[^>]+>/g, ' ').trim(),
    });
    setSavedFormats(nextList);
    setSaveTitleInput('');
    setShowSaveTitleBox(false);
    setIsErrorStatus(false);
    const msg = `تم حفظ التنسيق «${title}» محلياً لاستديو ${config.name} ✓`;
    setStatusMessage(msg);
    onSyncStatus?.(msg);
  }, [
    activeAction,
    config.name,
    lineSpacing,
    miniInput,
    miniResultHtml,
    onSyncStatus,
    platform,
    resultText,
    saveTitleInput,
  ]);

  const handleLoadSavedFormat = useCallback(
    (item: SavedStudioFormat, autoApplyToEditor: boolean = false) => {
      const keepKashida = /data-canva-kashida=["']true["']|data-kashida=/.test(item.html || '');
      const normalizedHtml = normalizeCanvaImportedHtml(sanitizeAiPrintHtml(item.html), lineSpacing) || item.html;
      const cleanHtml = keepKashida ? normalizedHtml : stripRandomKashidaAndNormalizeArabic(normalizedHtml);
      setMiniResultHtml(cleanHtml);
      setResultViewMode('preview');
      onResultTextChange(keepKashida ? item.text : stripRandomKashidaAndNormalizeArabic(item.text));
      setIsErrorStatus(false);
      if (autoApplyToEditor && !isExcel) {
        const scopedMode = resolveApplyModeForScope(targetScope);
        onApplyText(cleanHtml || item.text, scopedMode, true, scopedPageIndexRef.current);
        setAppliedFlash('saved');
        const msg = `تم تطبيق التنسيق المحفوظ «${item.title}» من استديو ${config.name} ✓`;
        setStatusMessage(msg);
        onSyncStatus?.(msg);
        setTimeout(() => setAppliedFlash(null), 2000);
      } else {
        setStatusMessage(`تم استدعاء التنسيق «${item.title}» في منطقة النقل المباشر ✓`);
      }
    },
    [
      config.name,
      isExcel,
      lineSpacing,
      onApplyText,
      onResultTextChange,
      onSyncStatus,
      resolveApplyModeForScope,
      targetScope,
    ]
  );

  const handleDeleteSavedFormat = useCallback(
    (id: string) => {
      const next = deleteStudioFormat(platform, id);
      setSavedFormats(next);
      setStatusMessage('تم حذف التنسيق المحفوظ من هذا الاستديو.');
    },
    [platform]
  );

  const handleCopyPreparedPrompt = () => {
    const payload = prepareExternalAiPayload({
      platform,
      selectedText: sourceText,
      inputText: miniInput,
      documentText,
      documentTitle,
      style: activeAction === 'rewrite_legal' ? 'legal' : 'formal',
    });
    navigator.clipboard?.writeText(payload.formattedPrompt).catch(() => {});
    setCopiedPrompt(true);
    setIsErrorStatus(false);
    setStatusMessage(`تم نسخ أمر الربط المجهّز لـ ${config.name} إلى الحافظة ✓`);
    setTimeout(() => setCopiedPrompt(false), 2200);
  };

  const handleReadClipboardIntoResult = async () => {
    try {
      let clipHtml = '';
      let clipText = '';
      if (typeof navigator.clipboard?.read === 'function') {
        try {
          const items = await navigator.clipboard.read();
          for (const item of items) {
            if (item.types.includes('text/html') && !clipHtml) {
              const b = await item.getType('text/html');
              clipHtml = (await b.text()).trim();
            }
            if (item.types.includes('text/plain') && !clipText) {
              const b = await item.getType('text/plain');
              clipText = (await b.text()).trim();
            }
          }
        } catch {
          // Fallback to readText
        }
      }
      if (!clipHtml && !clipText) {
        clipText = (await navigator.clipboard?.readText())?.trim() || '';
      }
      if (!clipHtml && !clipText) {
        setStatusMessage('الحافظة فارغة حالياً.');
        return;
      }
      if (isPreparedExternalPromptWrapper(clipText || clipHtml)) {
        setStatusMessage('الحافظة تحتوي على نص الأمر المجهّز — نفّذ المعالجة أو الصق نصاً محسناً.');
        return;
      }
      if (clipHtml) {
        const keepKashida = /data-canva-kashida=["']true["']|data-kashida=/.test(clipHtml);
        const rawNorm = normalizeCanvaImportedHtml(sanitizeAiPrintHtml(clipHtml), lineSpacing);
        const normalizedHtml = keepKashida ? rawNorm : stripRandomKashidaAndNormalizeArabic(rawNorm);
        setMiniResultHtml(normalizedHtml);
        setResultViewMode('preview');
      } else {
        setMiniResultHtml(plainTextToPrintHtml(stripRandomKashidaAndNormalizeArabic(clipText), lineSpacing));
      }
      if (clipText) {
        onResultTextChange(stripRandomKashidaAndNormalizeArabic(clipText));
      }
      setIsErrorStatus(false);
      setStatusMessage(`تم استيراد المحتوى وتنسيقه من الحافظة إلى صندوق ${config.name} ✓`);
    } catch {
      setStatusMessage('استخدم اللصق المباشر داخل مربع النتيجة أدناه.');
    }
  };

  const handleTransferToEditor = (mode: WordAiApplyMode) => {
    const htmlOut = miniResultHtml.trim();
    const textOut = resultText.trim() || miniInput.trim();
    const rawOut = htmlOut || textOut;
    if (!rawOut) {
      setIsErrorStatus(true);
      setStatusMessage('لا يوجد نص جاهز للنقل — شغّل المعالجة أو الصق النص أولاً.');
      return;
    }
    const isHtml = Boolean(htmlOut) || /<\s*(?:p|h[1-6]|ol|ul|table|div)\b/i.test(rawOut);
    const keepIntentionalKashida =
      activeAction === 'kashida_fill' ||
      /data-canva-kashida=["']true["']|data-kashida=["'](?:low|medium|high)["']/.test(rawOut);
    const cleanedOut = keepIntentionalKashida ? rawOut : stripRandomKashidaAndNormalizeArabic(rawOut);
    const out = isHtml ? normalizeCanvaImportedHtml(cleanedOut, lineSpacing) || cleanedOut : cleanedOut;
    const latestSnap = fetchScopeSnapshot(targetScope);
    const targetIdx =
      latestSnap.pageIndex >= 0 ? latestSnap.pageIndex : scopedPageIndexRef.current;
    onApplyText(out, mode, isHtml, targetIdx);
    setAppliedFlash(mode);
    setIsErrorStatus(false);
    const msg =
      mode === 'replaceParagraph'
        ? 'تم استبدال الفقرة النشطة داخل الصفحة فوراً مع حفظ نقطة التراجع ✓'
        : mode === 'replace'
        ? 'تم استبدال النص المحدد داخل الصفحة بدقة ✓'
        : mode === 'replacePage'
        ? `تم التطبيق على الصفحة الحالية (صفحة ${targetIdx + 1}) وتحديث التدفق ✓`
        : mode === 'replaceDocument'
        ? 'تم التطبيق على كل صفحات المستند وإعادة توزيع الصفحات ✓'
        : mode === 'newPage'
        ? 'تمت إضافة النتيجة في صفحة جديدة ✓'
        : 'تم الإدراج عند موضع المؤشر في الصفحة النشطة بنجاح ✓';
    setStatusMessage(msg);
    onSyncStatus?.(msg);
    setTimeout(() => setAppliedFlash(null), 2200);
  };

  const handleTransferToExcel = (applyKind: 'direct' | 'cell' | 'batch' | 'chart') => {
    if (!onApplyExcelResult) return;

    if (applyKind === 'chart') {
      const chartCfg = excelExecResult?.suggestedChart || {
        type: 'column' as const,
        range: selectedRange ? `${selectedRange.start}:${selectedRange.end}` : 'A1:B6',
        title: `تحليل ${excelSheet?.name || 'البيانات'}`,
      };
      onApplyExcelResult({ suggestedChart: chartCfg, mode: 'chart' });
      setAppliedFlash('chart');
      setIsErrorStatus(false);
      setStatusMessage(`تم إدراج الرسم البياني (${chartCfg.range}) داخل ورقة Excel بنجاح 📊`);
      setTimeout(() => setAppliedFlash(null), 2200);
      return;
    }

    const rawText = stripRandomKashidaAndNormalizeArabic(resultText.trim() || miniInput.trim());
    const hasUpdates = excelExecResult && Object.keys(excelExecResult.cellUpdates || {}).length > 0;

    if (applyKind === 'cell' || (applyKind === 'direct' && excelScope === 'cell')) {
      const firstLine = rawText.split('\n')[0]?.trim() || '';
      const formulaMatch = firstLine.match(/^=.*/);
      const cellPatch: Partial<CellData> = formulaMatch
        ? { formula: formulaMatch[0], value: '' }
        : hasUpdates && excelExecResult?.cellUpdates[selectedCell]
        ? excelExecResult.cellUpdates[selectedCell]
        : { value: firstLine, formula: undefined };
      onApplyExcelResult({
        cellUpdates: { [selectedCell]: cellPatch },
        mode: 'cell',
      });
      setAppliedFlash('cell');
      setIsErrorStatus(false);
      setStatusMessage(`تم التطبيق المباشر على الخلية ${selectedCell} مع حفظ نقطة التراجع ✓`);
      setTimeout(() => setAppliedFlash(null), 2200);
      return;
    }

    if (hasUpdates && excelExecResult) {
      onApplyExcelResult({
        cellUpdates: excelExecResult.cellUpdates,
        mode: 'batch',
      });
      setAppliedFlash('batch');
      setIsErrorStatus(false);
      setStatusMessage(
        `تم تطبيق التعديلات (${Object.keys(excelExecResult.cellUpdates).length} خلية) على الورقة مع حفظ نقطة التراجع ✓`
      );
      setTimeout(() => setAppliedFlash(null), 2200);
      return;
    }

    if (rawText) {
      const firstVal = rawText.split('\n')[0]?.trim() || '';
      const isFormula = firstVal.startsWith('=');
      onApplyExcelResult({
        cellUpdates: {
          [selectedCell]: isFormula ? { formula: firstVal, value: '' } : { value: firstVal, formula: undefined },
        },
        mode: 'cell',
      });
      setAppliedFlash('direct');
      setIsErrorStatus(false);
      setStatusMessage(`تم إدراج النتيجة في الخلية ${selectedCell} ✓`);
      setTimeout(() => setAppliedFlash(null), 2200);
      return;
    }

    setIsErrorStatus(true);
    setStatusMessage('نفّذ إحدى أدوات Excel أولاً لتوليد صيغة أو تنظيف بيانات قبل التطبيق.');
  };

  const handleCloseMiniWindow = () => {
    const paused = pauseStudioQuotaTimer(platform);
    setQuotaState(paused);
    quotaRef.current = paused;
    emitQuotaUpdated();
    onClose();
    requestAnimationFrame(() => {
      onRestoreCaret?.();
    });
  };

  if (!isOpen) return null;

  const renewalInfo = formatTimeUntilNextRenewal(quotaState.nextRenewalAt);
  const inputWordCount = miniInput.trim() ? miniInput.trim().split(/\s+/).filter(Boolean).length : 0;
  const liveExcelSnap = isExcel ? fetchExcelSnapshot(excelScope) : null;

  const headerGradient =
    platform === 'gemini'
      ? 'from-blue-700 via-indigo-700 to-blue-800'
      : platform === 'chatgpt'
      ? 'from-emerald-700 via-teal-700 to-emerald-800'
      : 'from-purple-700 via-fuchsia-700 to-purple-800';

  const defaultWidthClass = isExpanded
    ? 'w-[calc(100%-10px)] sm:w-[780px] md:w-[880px]'
    : 'w-[calc(100%-10px)] sm:w-[640px] md:w-[740px]';

  const boxStyle: React.CSSProperties = isMinimized
    ? {
        transform: `translate3d(${dragOffset.x}px, ${dragOffset.y}px, 0)`,
      }
    : {
        transform: `translate3d(${dragOffset.x}px, ${dragOffset.y}px, 0)`,
        ...(customSize
          ? {
              width: `${customSize.width}px`,
              height: `${customSize.height}px`,
              maxWidth: 'calc(100% - 12px)',
              maxHeight: 'calc(100% - 12px)',
            }
          : {}),
      };

  const toolbarBtnClass = (active: boolean, activeBg: string = 'bg-white text-slate-900 border-white') =>
    `h-[26px] px-2 rounded-lg text-[10px] font-extrabold border flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition disabled:opacity-45 ${
      active
        ? `${activeBg} shadow-2xs`
        : 'bg-white/15 hover:bg-white/25 text-white border-white/25'
    }`;

  const bottomBtnClass = (bgClass: string) =>
    `h-[26px] px-2.5 rounded-lg ${bgClass} text-white font-extrabold text-[10.5px] flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap shadow-2xs transition active:scale-95 disabled:opacity-45`;

  return (
    <div
      dir="rtl"
      data-word-platform-mini-window="true"
      data-studio-id={platform}
      onMouseDown={handleNonInputMouseDown}
      className={`no-print absolute inset-0 ${
        isFocused ? 'z-50' : 'z-40'
      } pointer-events-none flex items-start justify-center p-1.5 sm:p-3 overflow-hidden`}
    >
      <div
        ref={windowBoxRef}
        style={boxStyle}
        className={`pointer-events-auto relative flex flex-col rounded-2xl border shadow-2xl overflow-hidden transition-[box-shadow] ${
          isDark
            ? 'bg-slate-900/98 border-slate-700 text-slate-100'
            : 'bg-white/98 border-slate-300 text-slate-900'
        } ${
          isFocused
            ? platform === 'gemini'
              ? 'ring-2 ring-blue-500/70'
              : platform === 'chatgpt'
              ? 'ring-2 ring-emerald-500/70'
              : 'ring-2 ring-purple-500/70'
            : 'opacity-95'
        } ${
          isMinimized
            ? 'w-[calc(100%-16px)] sm:w-[520px] h-auto'
            : customSize
            ? ''
            : `${defaultWidthClass} max-h-[calc(100%-10px)]`
        }`}
      >
        {/* === TOP EDGE TOOLBAR: Single-Row 1.0cm Scrollable Bar === */}
        <div
          dir="rtl"
          data-studio-unified-toolbar={platform}
          style={{
            height: STUDIO_SINGLE_ROW_HEIGHT_CSS,
            minHeight: STUDIO_SINGLE_ROW_HEIGHT_CSS,
            maxHeight: STUDIO_SINGLE_ROW_HEIGHT_CSS,
          }}
          onPointerDown={(e) => {
            const t = e.target as HTMLElement;
            if (t.closest('button, input, select, [data-toolbar-scroll="true"]')) return;
            dragStartRef.current = {
              pointerX: e.clientX,
              pointerY: e.clientY,
              origX: dragOffset.x,
              origY: dragOffset.y,
            };
          }}
          className={`sticky top-0 z-20 flex flex-row flex-nowrap items-center gap-1.5 px-2 bg-gradient-to-l ${headerGradient} text-white shrink-0 select-none border-b border-white/15 overflow-hidden`}
        >
          {/* Fixed Drag Handle + Studio Name */}
          <div
            onPointerDown={(e) => {
              dragStartRef.current = {
                pointerX: e.clientX,
                pointerY: e.clientY,
                origX: dragOffset.x,
                origY: dragOffset.y,
              };
            }}
            title={`اسحب لتحريك نافذة استديو ${config.name}`}
            className="flex items-center gap-1 shrink-0 cursor-move touch-none pl-1.5 border-l border-white/20"
          >
            <Move className="w-3.5 h-3.5 opacity-85 shrink-0" />
            <span className="text-xs shrink-0">{config.badgeDot}</span>
            <span className="text-[11px] font-extrabold whitespace-nowrap">
              {config.name}
            </span>
          </div>

          {/* Continuous Single-Row Scrollable Controls Strip */}
          <div
            data-toolbar-scroll="true"
            className="flex-1 min-w-0 flex flex-row flex-nowrap items-center gap-1 overflow-x-auto scroll-smooth whitespace-nowrap scrollbar-none touch-pan-x"
          >
            {/* Production Quota Badge */}
            <span
              className={`inline-flex items-center gap-1 h-[26px] px-2 rounded-lg text-[10px] font-extrabold shrink-0 border whitespace-nowrap ${
                isQuotaExhausted
                  ? 'bg-rose-600 text-white border-rose-300'
                  : 'bg-black/20 text-white border-white/25'
              }`}
              title={`رصيد الإنتاج الفعلي المتبقي: ${quotaState.remainingCredits}/${quotaState.totalCredits} | المنجز: ${quotaState.completedTasks || 0} عملية (${quotaState.producedWords || 0} كلمة)`}
            >
              <Coins className="w-3 h-3 text-amber-300 shrink-0" />
              <span className="font-mono">{quotaState.remainingCredits}/{quotaState.totalCredits}</span>
              <span className="opacity-70">•</span>
              <span>منجز {quotaState.completedTasks || 0}</span>
            </span>

            {/* Word/Cell Count & Paper/Active Cell */}
            <span className="inline-flex items-center gap-1 h-[26px] px-2 rounded-lg bg-black/20 border border-white/20 text-[10px] font-bold text-white/95 shrink-0 whitespace-nowrap">
              {isExcel ? (
                <>
                  <FileSpreadsheet className="w-3 h-3 text-emerald-300 shrink-0" />
                  <span>{selectedCell} • {liveExcelSnap?.nonEmptyCount || 0} خلية</span>
                </>
              ) : (
                <>
                  <LayoutTemplate className="w-3 h-3 text-sky-200 shrink-0" />
                  <span>{inputWordCount} كلمة • {normalizedPaper}</span>
                </>
              )}
            </span>

            {isOfflineMode && (
              <span className="inline-flex items-center gap-1 h-[26px] px-2 rounded-lg bg-amber-400 text-amber-950 text-[10px] font-extrabold shrink-0 whitespace-nowrap">
                <WifiOff className="w-3 h-3" />
                <span>محلي</span>
              </span>
            )}

            {!isMinimized && (
              <>
                <div className="w-px h-4 bg-white/25 mx-0.5 shrink-0" />

                {/* Scope Buttons + Fetch */}
                {isExcel ? (
                  <>
                    {EXCEL_TARGET_SCOPES.map((sc) => (
                      <button
                        key={sc.id}
                        type="button"
                        onClick={() => handleSelectExcelScope(sc.id)}
                        title={sc.description}
                        className={toolbarBtnClass(excelScope === sc.id, 'bg-amber-300 text-slate-950 border-amber-200')}
                      >
                        {sc.label}
                      </button>
                    ))}
                    <button
                      type="button"
                      onClick={() => handleSelectExcelScope(excelScope)}
                      className="h-[26px] px-2 rounded-lg bg-sky-500 hover:bg-sky-400 text-white text-[10px] font-extrabold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap border border-sky-300"
                      title="جلب الخلايا مباشرة من الورقة النشطة"
                    >
                      <RefreshCw className="w-3 h-3" />
                      <span>جلب</span>
                    </button>
                  </>
                ) : (
                  <>
                    {STUDIO_TARGET_SCOPES.map((scopeOpt) => {
                      const label =
                        scopeOpt.id === 'paragraph'
                          ? 'الفقرات المحددة'
                          : scopeOpt.id === 'currentPage'
                          ? `الصفحة (${scopedPageIndexRef.current + 1}/${totalPagesCount})`
                          : scopeOpt.label;
                      return (
                        <button
                          key={scopeOpt.id}
                          type="button"
                          onClick={() => handleSelectTargetScope(scopeOpt.id, true)}
                          title={scopeOpt.description}
                          className={toolbarBtnClass(targetScope === scopeOpt.id, 'bg-amber-300 text-slate-950 border-amber-200')}
                        >
                          {label}
                        </button>
                      );
                    })}
                    <button
                      type="button"
                      onClick={() => handleSelectTargetScope(targetScope, false)}
                      className="h-[26px] px-2 rounded-lg bg-sky-500 hover:bg-sky-400 text-white text-[10px] font-extrabold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap border border-sky-300"
                      title="جلب النص مباشرة من حاوية المحرر وفق النطاق"
                    >
                      <RefreshCw className="w-3 h-3" />
                      <span>جلب</span>
                    </button>
                  </>
                )}

                <div className="w-px h-4 bg-white/25 mx-0.5 shrink-0" />

                {/* Word AI OR Excel AI Action Buttons inside the Single 1cm Top Bar */}
                {isExcel ? (
                  <>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunExcelAi('excel_formula')}
                      className={toolbarBtnClass(activeAction === 'excel_formula')}
                    >
                      <Sigma className="w-3 h-3" />
                      <span>توليد صيغة</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunExcelAi('excel_explain_formula')}
                      className={toolbarBtnClass(activeAction === 'excel_explain_formula')}
                    >
                      <AlertCircle className="w-3 h-3" />
                      <span>شرح وفحص الأخطاء</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunExcelAi('excel_clean_data')}
                      className={toolbarBtnClass(activeAction === 'excel_clean_data')}
                    >
                      <Eraser className="w-3 h-3" />
                      <span>تنظيف البيانات</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunExcelAi('excel_dedupe')}
                      className={toolbarBtnClass(activeAction === 'excel_dedupe')}
                    >
                      <Trash2 className="w-3 h-3" />
                      <span>حذف المكرر</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunExcelAi('excel_currency')}
                      className={toolbarBtnClass(activeAction === 'excel_currency')}
                    >
                      <DollarSign className="w-3 h-3" />
                      <span>تنسيق العملات</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunExcelAi('excel_smart_fill')}
                      className={toolbarBtnClass(activeAction === 'excel_smart_fill')}
                    >
                      <Wand2 className="w-3 h-3" />
                      <span>تعبئة ذكية</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunExcelAi('excel_analyze')}
                      className={toolbarBtnClass(activeAction === 'excel_analyze')}
                    >
                      <Table2 className="w-3 h-3" />
                      <span>تحليل وتلخيص</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunExcelAi('excel_chart')}
                      className={toolbarBtnClass(activeAction === 'excel_chart')}
                    >
                      <BarChart3 className="w-3 h-3" />
                      <span>اقتراح رسم بياني</span>
                    </button>
                  </>
                ) : (
                  <>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunMiniAi(platform === 'chatgpt' ? 'rewrite_formal' : 'rewrite_legal')}
                      className={toolbarBtnClass(activeAction === 'rewrite_legal' || activeAction === 'rewrite_formal')}
                    >
                      <Scale className="w-3 h-3" />
                      <span>إعادة الصياغة</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunMiniAi('enhance_text')}
                      className={toolbarBtnClass(activeAction === 'enhance_text')}
                    >
                      <Wand2 className="w-3 h-3" />
                      <span>تحسين النص</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunMiniAi('proofread')}
                      className={toolbarBtnClass(activeAction === 'proofread')}
                    >
                      <SpellCheck className="w-3 h-3" />
                      <span>التدقيق اللغوي والقانوني</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunMiniAi('format_paragraphs')}
                      className={toolbarBtnClass(activeAction === 'format_paragraphs')}
                    >
                      <AlignJustify className="w-3 h-3" />
                      <span>تحسين الفقرات</span>
                    </button>
                    {platform === 'canva' && (
                      <div className="inline-flex items-center h-[26px] rounded-lg bg-white/15 border border-white/25 overflow-hidden shrink-0">
                        <button
                          type="button"
                          disabled={isProcessing || isQuotaExhausted}
                          onClick={() => void handleRunMiniAi('kashida_fill', undefined, canvaKashidaLevel)}
                          title="تطبيق كشيدة تكيفية لملء السطر مع حساب نسبة الفراغ الأخير (70%/50%) وعزل الفقرات"
                          className={`h-full px-2 text-[10px] font-extrabold flex items-center gap-1 cursor-pointer transition whitespace-nowrap ${
                            activeAction === 'kashida_fill'
                              ? 'bg-amber-300 text-slate-950'
                              : 'text-white hover:bg-white/20'
                          }`}
                        >
                          <Sparkles className="w-3 h-3" />
                          <span>كشيدة لملء السطر</span>
                        </button>
                        {(['low', 'medium', 'high'] as CanvaKashidaLevel[]).map((lvl) => (
                          <button
                            key={lvl}
                            type="button"
                            disabled={isProcessing || isQuotaExhausted}
                            onClick={() => {
                              setCanvaKashidaLevel(lvl);
                              try {
                                window.localStorage?.setItem('office_canva_kashida_level_v1', lvl);
                              } catch {}
                              void handleRunMiniAi('kashida_fill', undefined, lvl);
                            }}
                            className={`h-full px-1.5 text-[9.5px] font-extrabold border-r border-white/20 cursor-pointer transition whitespace-nowrap ${
                              canvaKashidaLevel === lvl
                                ? 'bg-white text-purple-900'
                                : 'text-white/90 hover:bg-white/20'
                            }`}
                          >
                            {lvl === 'low' ? 'منخفض' : lvl === 'medium' ? 'متوسط' : 'ممتلئ'}
                          </button>
                        ))}
                        <button
                          type="button"
                          onClick={() => setShowKashidaSettings((v) => !v)}
                          title="ضبط عتبات نسبة فراغ السطر الأخير (70% / 50% / عكس العتبات للاختبار)"
                          className={`h-full px-1.5 border-r border-white/20 flex items-center justify-center cursor-pointer transition ${
                            showKashidaSettings || adaptiveKashidaConfig.invertThresholds
                              ? 'bg-amber-300 text-slate-950'
                              : 'text-white/90 hover:bg-white/20'
                          }`}
                        >
                          <SlidersHorizontal className="w-3 h-3" />
                        </button>
                      </div>
                    )}
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunMiniAi('summarize')}
                      className={toolbarBtnClass(activeAction === 'summarize')}
                    >
                      <FileText className="w-3 h-3" />
                      <span>التلخيص</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunMiniAi('expand')}
                      className={toolbarBtnClass(activeAction === 'expand')}
                    >
                      <Expand className="w-3 h-3" />
                      <span>التوسيع</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunMiniAi('draft')}
                      className={toolbarBtnClass(activeAction === 'draft')}
                    >
                      <PenTool className="w-3 h-3" />
                      <span>توليد محتوى</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => void handleRunMiniAi('correct_numbers')}
                      className={toolbarBtnClass(activeAction === 'correct_numbers')}
                    >
                      <Hash className="w-3 h-3" />
                      <span>تصحيح الأرقام والمبالغ</span>
                    </button>

                    <div className="w-px h-4 bg-white/25 mx-0.5 shrink-0" />

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => handleInstantLayoutFormat('justify')}
                      className={toolbarBtnClass(false)}
                    >
                      <AlignJustify className="w-3 h-3" />
                      <span>ضبط الفقرات</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => {
                        const nextMode = numberingToggle === 'ordered' ? 'bullet' : 'ordered';
                        setNumberingToggle(nextMode);
                        handleInstantLayoutFormat('numbering', numberingToggle);
                      }}
                      className={toolbarBtnClass(false)}
                    >
                      <ListOrdered className="w-3 h-3" />
                      <span>ترقيم البنود</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => void handleRunMiniAi('clean_spaces')}
                      className={toolbarBtnClass(activeAction === 'clean_spaces')}
                    >
                      <Eraser className="w-3 h-3" />
                      <span>توحيد المسافات</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => handleInstantLayoutFormat('headings')}
                      className={toolbarBtnClass(activeAction === 'restructure')}
                    >
                      <Heading2 className="w-3 h-3" />
                      <span>هيكلة العناوين</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing || isQuotaExhausted}
                      onClick={() => handleInstantLayoutFormat('table')}
                      className={toolbarBtnClass(activeAction === 'create_table')}
                    >
                      <Table2 className="w-3 h-3" />
                      <span>الجداول</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => handleInstantLayoutFormat('columns')}
                      className={toolbarBtnClass(activeAction === 'columns')}
                    >
                      <Columns2 className="w-3 h-3" />
                      <span>الأعمدة</span>
                    </button>
                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => handleInstantLayoutFormat('paperLayout')}
                      className={toolbarBtnClass(false)}
                    >
                      <LayoutTemplate className="w-3 h-3" />
                      <span>تخطيط ({normalizedPaper})</span>
                    </button>
                  </>
                )}

                <div className="w-px h-4 bg-white/25 mx-0.5 shrink-0" />

                <button
                  type="button"
                  onClick={() => setShowSavedFormats((v) => !v)}
                  className={toolbarBtnClass(showSavedFormats)}
                  title="عرض التنسيقات المحفوظة"
                >
                  <Bookmark className="w-3 h-3" />
                  <span>المحفوظات ({savedFormats.length})</span>
                </button>

                <button
                  type="button"
                  onClick={() => {
                    setShowGmailSwitcher((v) => !v);
                    setGmailError('');
                  }}
                  className={toolbarBtnClass(showGmailSwitcher)}
                  title="تبديل حساب Gmail وإعادة ضبط الرصيد"
                >
                  <Mail className="w-3 h-3" />
                  <span className="max-w-[95px] truncate" dir="ltr">
                    {quotaState.gmailAccount || 'Gmail'}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={handleCopyPreparedPrompt}
                  className={toolbarBtnClass(copiedPrompt)}
                  title={`نسخ الأمر المجهز لـ ${config.name}`}
                >
                  {copiedPrompt ? <Check className="w-3 h-3 text-emerald-300" /> : <Copy className="w-3 h-3" />}
                  <span>{copiedPrompt ? 'نُسخ ✓' : 'نسخ الأمر'}</span>
                </button>
              </>
            )}
          </div>

          {/* Fixed Window Controls inside 1cm Top Bar */}
          <div className="flex items-center gap-1 shrink-0 pr-1 border-r border-white/20">
            <button
              type="button"
              onClick={() => setIsMinimized((prev) => !prev)}
              className="h-[26px] w-[26px] rounded-lg bg-white/15 hover:bg-white/25 text-white flex items-center justify-center cursor-pointer transition"
              title={isMinimized ? 'توسيع الاستديو' : 'طي الاستديو'}
            >
              {isMinimized ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronUp className="w-3.5 h-3.5" />}
            </button>

            {!isMinimized && (
              <button
                type="button"
                onClick={() => {
                  setCustomSize(null);
                  setIsExpanded((prev) => !prev);
                }}
                className="h-[26px] w-[26px] flex items-center justify-center rounded-lg bg-white/15 hover:bg-white/25 text-white cursor-pointer transition"
                title={isExpanded ? 'الحجم القياسي' : 'تكبير نافذة الاستديو'}
              >
                {isExpanded ? <Minimize2 className="w-3.5 h-3.5" /> : <Maximize2 className="w-3.5 h-3.5" />}
              </button>
            )}

            <button
              type="button"
              onClick={handleResetSizeAndPosition}
              className="h-[26px] w-[26px] hidden sm:flex items-center justify-center rounded-lg bg-white/15 hover:bg-white/25 text-white cursor-pointer transition"
              title="إعادة ضبط الموضع والحجم"
            >
              <RefreshCw className="w-3 h-3" />
            </button>

            <button
              type="button"
              onClick={handleCloseMiniWindow}
              className="h-[26px] px-2 rounded-lg bg-rose-600 hover:bg-rose-700 active:scale-95 text-white font-black text-[10px] flex items-center gap-1 cursor-pointer transition shadow-xs border border-rose-400 whitespace-nowrap"
              title={`إغلاق نافذة استديو ${config.name} فقط`}
            >
              <X className="w-3.5 h-3.5 shrink-0 stroke-[2.5]" />
              <span className="hidden sm:inline">إغلاق</span>
            </button>
          </div>
        </div>

        {/* === CENTRAL CLEAN WORKSPACE (No multi-row cluttered toolbars) === */}
        {!isMinimized && (
          <div className="flex-1 flex flex-col min-h-0 overflow-y-auto p-2.5 space-y-2">
            {(showGmailSwitcher || isQuotaExhausted) && (
              <div
                dir="rtl"
                className={`px-2.5 py-2 rounded-xl border space-y-1.5 shrink-0 ${
                  isQuotaExhausted
                    ? 'bg-rose-50 dark:bg-rose-950/40 border-rose-300 dark:border-rose-800 text-rose-900 dark:text-rose-200'
                    : 'bg-slate-50/95 dark:bg-slate-800/75 border-slate-200 dark:border-slate-700'
                }`}
              >
                {isQuotaExhausted && (
                  <div className="flex items-start gap-1.5 text-[11px] font-extrabold">
                    <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                    <span>
                      نفد رصيد الإنتاج المنجز ({quotaState.totalCredits}/{quotaState.totalCredits}) لاستديو {config.name}. يتجدد تلقائياً خلال {renewalInfo.fullLabel}، أو بدّل حساب Gmail.
                    </span>
                  </div>
                )}

                <div className="flex items-center gap-1.5">
                  <input
                    dir="ltr"
                    type="email"
                    value={gmailInput}
                    onChange={(e) => {
                      setGmailInput(e.target.value);
                      if (gmailError) setGmailError('');
                    }}
                    placeholder={`بريد Gmail لاستديو ${config.name} (example@gmail.com)`}
                    className="flex-1 min-w-0 px-2 py-1 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px] text-left font-mono focus:ring-2 focus:ring-blue-500 focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={() => handleSwitchStudioGmail()}
                    className="px-2.5 py-1 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-[10.5px] font-extrabold cursor-pointer shrink-0 whitespace-nowrap"
                  >
                    تبديل وإعادة الضبط
                  </button>
                  {!isQuotaExhausted && (
                    <button
                      type="button"
                      onClick={() => setShowGmailSwitcher(false)}
                      className="px-1.5 py-1 rounded-lg text-slate-500 hover:text-slate-800 dark:hover:text-slate-200 text-xs font-bold cursor-pointer"
                    >
                      ✕
                    </button>
                  )}
                </div>
                {gmailError && <p className="text-[10px] font-bold text-rose-600 dark:text-rose-400">{gmailError}</p>}
              </div>
            )}

            {showSaveTitleBox && (
              <div className="flex items-center gap-1.5 p-2 rounded-xl bg-amber-50/90 dark:bg-amber-950/30 border border-amber-300 dark:border-amber-800 shrink-0">
                <input
                  dir="rtl"
                  type="text"
                  value={saveTitleInput}
                  onChange={(e) => setSaveTitleInput(e.target.value)}
                  placeholder={`اسم التنسيق المحفوظ لاستديو ${config.name}...`}
                  className="flex-1 min-w-0 px-2 py-1 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px] focus:ring-2 focus:ring-amber-500 focus:outline-none"
                />
                <button
                  type="button"
                  onClick={handleSaveCurrentFormatOffline}
                  className="px-2.5 py-1 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-[10.5px] font-bold cursor-pointer shrink-0"
                >
                  حفظ الآن
                </button>
                <button
                  type="button"
                  onClick={() => setShowSaveTitleBox(false)}
                  className="px-1.5 py-1 text-slate-500 text-xs cursor-pointer"
                >
                  ✕
                </button>
              </div>
            )}

            {showSavedFormats && (
              <div className="p-2 rounded-xl bg-slate-50 dark:bg-slate-800/70 border border-slate-200 dark:border-slate-700 flex flex-row flex-nowrap items-center gap-1.5 overflow-x-auto scrollbar-none shrink-0">
                {savedFormats.map((fmt) => (
                  <div
                    key={fmt.id}
                    className="flex items-center gap-1 px-2 py-1 rounded-lg bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 shrink-0"
                  >
                    <button
                      type="button"
                      onClick={() => handleLoadSavedFormat(fmt, false)}
                      className="text-[10px] font-bold text-slate-800 dark:text-slate-200 hover:text-blue-600 cursor-pointer whitespace-nowrap"
                    >
                      {fmt.title}
                    </button>
                    <button
                      type="button"
                      onClick={() => handleLoadSavedFormat(fmt, true)}
                      className="px-1.5 py-0.5 rounded bg-emerald-600 hover:bg-emerald-700 text-white text-[9.5px] font-extrabold cursor-pointer whitespace-nowrap"
                    >
                      {appliedFlash === 'saved' ? '✓' : 'تطبيق'}
                    </button>
                    <button
                      type="button"
                      onClick={() => handleDeleteSavedFormat(fmt.id)}
                      className="p-0.5 text-slate-400 hover:text-rose-600 cursor-pointer"
                    >
                      <Trash2 className="w-3 h-3" />
                    </button>
                  </div>
                ))}
              </div>
            )}

            {platform === 'canva' && showKashidaSettings && (
              <div
                dir="rtl"
                className="px-2.5 py-2 rounded-xl bg-purple-50/90 dark:bg-purple-950/35 border border-purple-200 dark:border-purple-800 flex flex-wrap items-center justify-between gap-2 text-[10.5px] shrink-0"
              >
                <div className="flex flex-wrap items-center gap-2.5">
                  <label className="flex items-center gap-1 font-bold text-purple-950 dark:text-purple-100">
                    <span>فراغ كبير ≥</span>
                    <input
                      type="number"
                      min={45}
                      max={92}
                      value={Math.round(adaptiveKashidaConfig.largeGapThreshold * 100)}
                      onChange={(e) => {
                        const pct = Math.min(92, Math.max(45, Number(e.target.value) || 70));
                        const next = saveAdaptiveKashidaConfig({ largeGapThreshold: pct / 100 });
                        setAdaptiveKashidaConfig(next);
                        if (activeAction === 'kashida_fill' && (miniInput.trim() || resultText.trim())) {
                          void handleRunMiniAi('kashida_fill', undefined, canvaKashidaLevel, next);
                        }
                      }}
                      className="w-12 px-1.5 py-0.5 rounded border border-purple-300 dark:border-purple-700 bg-white dark:bg-slate-900 text-center font-mono font-bold"
                    />
                    <span>% (تقليص)</span>
                  </label>
                  <label className="flex items-center gap-1 font-bold text-purple-950 dark:text-purple-100">
                    <span>فراغ متوسط ≥</span>
                    <input
                      type="number"
                      min={20}
                      max={Math.round(adaptiveKashidaConfig.largeGapThreshold * 100) - 5}
                      value={Math.round(adaptiveKashidaConfig.mediumGapThreshold * 100)}
                      onChange={(e) => {
                        const pct = Math.min(85, Math.max(20, Number(e.target.value) || 50));
                        const next = saveAdaptiveKashidaConfig({ mediumGapThreshold: pct / 100 });
                        setAdaptiveKashidaConfig(next);
                        if (activeAction === 'kashida_fill' && (miniInput.trim() || resultText.trim())) {
                          void handleRunMiniAi('kashida_fill', undefined, canvaKashidaLevel, next);
                        }
                      }}
                      className="w-12 px-1.5 py-0.5 rounded border border-purple-300 dark:border-purple-700 bg-white dark:bg-slate-900 text-center font-mono font-bold"
                    />
                    <span>% (توازن)</span>
                  </label>
                  <button
                    type="button"
                    onClick={() => {
                      const next = saveAdaptiveKashidaConfig({
                        invertThresholds: !adaptiveKashidaConfig.invertThresholds,
                      });
                      setAdaptiveKashidaConfig(next);
                      if (miniInput.trim() || resultText.trim()) {
                        void handleRunMiniAi('kashida_fill', undefined, canvaKashidaLevel, next);
                      }
                    }}
                    className={`px-2 py-0.5 rounded-lg font-extrabold border cursor-pointer transition ${
                      adaptiveKashidaConfig.invertThresholds
                        ? 'bg-amber-400 text-slate-950 border-amber-500'
                        : 'bg-white dark:bg-slate-900 text-purple-900 dark:text-purple-200 border-purple-300 dark:border-purple-700 hover:bg-purple-100'
                    }`}
                    title="عكس سلوك العتبات للاختبار بين الفراغ الكبير والفراغ المتوسط"
                  >
                    {adaptiveKashidaConfig.invertThresholds ? '✓ عكس العتبات مفعّل' : 'عكس العتبات (اختبار)'}
                  </button>
                </div>
                <div className="flex items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => {
                      const next = saveAdaptiveKashidaConfig(DEFAULT_ADAPTIVE_KASHIDA_CONFIG);
                      setAdaptiveKashidaConfig(next);
                      if (miniInput.trim() || resultText.trim()) {
                        void handleRunMiniAi('kashida_fill', undefined, canvaKashidaLevel, next);
                      }
                    }}
                    className="px-2 py-0.5 rounded-lg bg-slate-200 dark:bg-slate-700 hover:bg-slate-300 text-slate-800 dark:text-slate-100 font-bold cursor-pointer"
                  >
                    افتراضي (70/50)
                  </button>
                  <button
                    type="button"
                    onClick={() => setShowKashidaSettings(false)}
                    className="px-1.5 py-0.5 text-purple-700 dark:text-purple-300 font-bold cursor-pointer"
                  >
                    ✕
                  </button>
                </div>
              </div>
            )}

            {statusMessage && (
              <div
                className={`px-2.5 py-1 rounded-lg border text-[11px] font-bold flex items-center justify-between gap-2 shrink-0 ${
                  isErrorStatus
                    ? 'bg-rose-50 dark:bg-rose-950/40 border-rose-200 dark:border-rose-800 text-rose-800 dark:text-rose-200'
                    : 'bg-emerald-50 dark:bg-emerald-950/40 border-emerald-200 dark:border-emerald-800 text-emerald-800 dark:text-emerald-200'
                }`}
              >
                <span className="flex items-center gap-1.5 min-w-0">
                  {isErrorStatus ? (
                    <AlertCircle className="w-3.5 h-3.5 shrink-0 text-rose-600" />
                  ) : (
                    <CheckCircle2 className="w-3.5 h-3.5 shrink-0 text-emerald-600" />
                  )}
                  <span className="break-words">{statusMessage}</span>
                </span>
                <button
                  type="button"
                  onClick={() => {
                    setStatusMessage('');
                    setIsErrorStatus(false);
                  }}
                  className="shrink-0 cursor-pointer opacity-70 hover:opacity-100"
                >
                  ✕
                </button>
              </div>
            )}

            {/* Freeform Prompt + Immediate Execute */}
            <div className="flex items-center gap-1.5 shrink-0">
              <input
                dir="rtl"
                type="text"
                value={freeformPrompt}
                onChange={(e) => setFreeformPrompt(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && !e.shiftKey) {
                    e.preventDefault();
                    void handleRunMiniAi(
                      isExcel ? (isExcelAiAction(activeAction) ? activeAction : 'excel_formula') : 'custom_command',
                      freeformPrompt
                    );
                  }
                }}
                placeholder={
                  isExcel
                    ? `اطلب معادلة أو تحليلاً (مثال: احسب متوسط العمود أو صيغة IF، أو أنشئ رسماً بيانياً)...`
                    : `أمر مباشر لاستديو ${config.name} (أو اتركه فارغاً لتشغيل المهمة المختارة أعلاه)...`
                }
                className="flex-1 min-w-0 px-2.5 py-1.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-sans focus:ring-2 focus:ring-blue-500 focus:outline-none select-text"
              />
              <button
                type="button"
                onClick={() =>
                  void handleRunMiniAi(
                    freeformPrompt.trim() && !isExcel ? 'custom_command' : activeAction,
                    freeformPrompt
                  )
                }
                disabled={isProcessing || isQuotaExhausted}
                className={`h-[32px] px-3 rounded-xl bg-gradient-to-r ${headerGradient} text-white font-extrabold text-[11px] shadow-xs transition flex items-center gap-1.5 cursor-pointer shrink-0 whitespace-nowrap disabled:opacity-55`}
              >
                {isProcessing ? (
                  <>
                    <Loader2 className="w-3.5 h-3.5 animate-spin text-amber-300" />
                    <span>{chunkProgress ? `${chunkProgress.percent}%` : 'جاري التنفيذ...'}</span>
                  </>
                ) : (
                  <>
                    <Send className="w-3.5 h-3.5 rotate-180 text-amber-300" />
                    <span>تنفيذ</span>
                  </>
                )}
              </button>
            </div>

            {isProcessing && chunkProgress && chunkProgress.totalChunks > 1 && (
              <div className="w-full h-1.5 bg-slate-200 dark:bg-slate-700 rounded-full overflow-hidden shrink-0">
                <div
                  className="h-full bg-emerald-500 transition-all duration-150"
                  style={{ width: `${chunkProgress.percent}%` }}
                />
              </div>
            )}

            {/* Source Text / Scoped Excel Data */}
            <textarea
              dir="rtl"
              value={miniInput}
              onChange={(e) => setMiniInput(e.target.value)}
              rows={3}
              placeholder={
                isExcel
                  ? `بيانات النطاق المجلوبة (${liveExcelSnap?.activeRangeStr || selectedCell})...`
                  : `النص المجلوب من حاوية المحرر عبر استديو ${config.name}...`
              }
              className="w-full p-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-800/80 text-xs font-sans leading-relaxed focus:ring-2 focus:ring-blue-500 focus:outline-none resize-y select-text min-h-[76px] max-h-[160px] shrink-0"
            />

            {/* Result Preview / Editable Output Box */}
            <div className="flex-1 min-h-[130px] flex flex-col space-y-1.5 p-2 rounded-xl bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-700">
              <div className="flex items-center justify-between gap-2 shrink-0">
                <span className="text-[11px] font-extrabold text-slate-800 dark:text-slate-200 flex items-center gap-1">
                  <Sparkles className="w-3.5 h-3.5 text-amber-500 shrink-0" />
                  <span>{isExcel ? 'معاينة الناتج والمعادلات لجدول Excel:' : 'النتيجة والمعاينة المنسقة (RTL):'}</span>
                </span>
                {miniResultHtml && (
                  <button
                    type="button"
                    onClick={() => setResultViewMode((m) => (m === 'preview' ? 'raw' : 'preview'))}
                    className="px-2 py-0.5 rounded bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 text-[10px] font-bold text-blue-700 dark:text-blue-300 flex items-center gap-1 cursor-pointer whitespace-nowrap"
                  >
                    {resultViewMode === 'preview' ? (
                      <>
                        <Edit3 className="w-3 h-3" />
                        <span>تعديل النص</span>
                      </>
                    ) : (
                      <>
                        <Eye className="w-3 h-3" />
                        <span>معاينة</span>
                      </>
                    )}
                  </button>
                )}
              </div>

              {resultViewMode === 'preview' && miniResultHtml ? (
                <div
                  dir="rtl"
                  className="flex-1 w-full p-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm font-sans leading-relaxed min-h-[100px] max-h-[250px] overflow-y-auto select-text [&_h1]:text-base [&_h1]:font-extrabold [&_h1]:mb-2 [&_h2]:text-sm [&_h2]:font-bold [&_h2]:mb-1.5 [&_h3]:text-xs [&_h3]:font-bold [&_h3]:mb-1 [&_p]:mb-1.5 [&_p[data-kashida]]:[text-justify:kashida] [&_p[data-kashida]]:[text-align-last:right] [&_ol]:list-decimal [&_ol]:pr-5 [&_ol]:mb-1.5 [&_ul]:list-disc [&_ul]:pr-5 [&_ul]:mb-1.5 [&_table]:w-full [&_table]:border-collapse [&_table]:my-1.5 [&_th]:border [&_th]:border-slate-500 [&_th]:bg-slate-100 [&_th]:dark:bg-slate-800 [&_th]:px-2 [&_th]:py-1 [&_td]:border [&_td]:border-slate-400 [&_td]:px-2 [&_td]:py-1"
                  dangerouslySetInnerHTML={{ __html: sanitizeAiPrintHtml(miniResultHtml) }}
                />
              ) : (
                <textarea
                  dir="rtl"
                  value={resultText}
                  onChange={(e) => {
                    const nextVal = stripRandomKashidaAndNormalizeArabic(e.target.value);
                    onResultTextChange(nextVal);
                    setMiniResultHtml(nextVal.trim() ? plainTextToPrintHtml(nextVal, lineSpacing) : '');
                  }}
                  onPaste={(e) => {
                    const clipHtml = e.clipboardData?.getData('text/html')?.trim() || '';
                    if (clipHtml) {
                      const normalized = stripRandomKashidaAndNormalizeArabic(
                        normalizeCanvaImportedHtml(sanitizeAiPrintHtml(clipHtml), lineSpacing)
                      );
                      if (normalized) {
                        setMiniResultHtml(normalized);
                        setStatusMessage(`تم التقاط تنسيق ${config.name} المتوافق مع RTL والصفحة ✓`);
                      }
                    }
                  }}
                  rows={4}
                  placeholder={
                    isExcel
                      ? `تظهر الصيغ أو نتائج التحليل وتنظيف البيانات هنا لتطبيقها بنقرة واحدة...`
                      : `تظهر النتيجة المنسقة هنا أولاً بأول — أو الصق أي نص لتطبيقه مباشرة في محرر Word...`
                  }
                  className="flex-1 w-full p-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm font-sans leading-relaxed focus:ring-2 focus:ring-blue-500 focus:outline-none resize-y select-text min-h-[100px] max-h-[250px]"
                />
              )}
            </div>
          </div>
        )}

        {/* === BOTTOM EDGE TOOLBAR: Single-Row 1.0cm Direct Execution Bar === */}
        {!isMinimized && (
          <div
            dir="rtl"
            data-studio-transfer-bar={platform}
            style={{
              height: STUDIO_SINGLE_ROW_HEIGHT_CSS,
              minHeight: STUDIO_SINGLE_ROW_HEIGHT_CSS,
              maxHeight: STUDIO_SINGLE_ROW_HEIGHT_CSS,
            }}
            className="flex flex-row flex-nowrap items-center gap-1.5 px-2 bg-slate-100/95 dark:bg-slate-800/95 border-t border-slate-300 dark:border-slate-700 overflow-x-auto scroll-smooth whitespace-nowrap scrollbar-none touch-pan-x shrink-0 select-none"
          >
            {isExcel ? (
              <>
                <button
                  type="button"
                  onClick={() => handleTransferToExcel('direct')}
                  className={bottomBtnClass('bg-amber-600 hover:bg-amber-700')}
                >
                  <ClipboardPaste className="w-3.5 h-3.5 shrink-0" />
                  <span>{appliedFlash === 'direct' ? 'طُبّق ✓' : 'تطبيق مباشر'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => handleTransferToExcel('cell')}
                  className={bottomBtnClass('bg-blue-600 hover:bg-blue-700')}
                >
                  <Sigma className="w-3.5 h-3.5 shrink-0" />
                  <span>{appliedFlash === 'cell' ? 'أُدرجت ✓' : `تطبيق على ${selectedCell}`}</span>
                </button>
                <button
                  type="button"
                  onClick={() => handleTransferToExcel('batch')}
                  className={bottomBtnClass('bg-emerald-600 hover:bg-emerald-700')}
                >
                  <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                  <span>{appliedFlash === 'batch' ? 'طُبّق ✓' : 'تطبيق على الورقة'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => handleTransferToExcel('chart')}
                  className={bottomBtnClass('bg-indigo-600 hover:bg-indigo-700')}
                >
                  <BarChart3 className="w-3.5 h-3.5 shrink-0" />
                  <span>{appliedFlash === 'chart' ? 'أُدرج ✓' : 'إدراج رسم بياني'}</span>
                </button>
              </>
            ) : (
              <>
                <button
                  type="button"
                  onClick={() => handleTransferToEditor(resolveApplyModeForScope(targetScope))}
                  className={bottomBtnClass('bg-amber-600 hover:bg-amber-700')}
                  title="تطبيق مباشر على النطاق المختار حالياً في حاوية المحرر"
                >
                  <ClipboardPaste className="w-3.5 h-3.5 shrink-0" />
                  <span>
                    {appliedFlash === resolveApplyModeForScope(targetScope) ? 'تم التطبيق ✓' : 'تطبيق مباشر'}
                  </span>
                </button>
                <button
                  type="button"
                  onClick={() => handleTransferToEditor('insert')}
                  className={bottomBtnClass('bg-blue-600 hover:bg-blue-700')}
                >
                  <PlusCircle className="w-3.5 h-3.5 shrink-0" />
                  <span>{appliedFlash === 'insert' ? 'أُدرج ✓' : 'إدراج عند المؤشر'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => handleTransferToEditor('replaceParagraph')}
                  className={bottomBtnClass('bg-emerald-600 hover:bg-emerald-700')}
                >
                  <Replace className="w-3.5 h-3.5 shrink-0" />
                  <span>{appliedFlash === 'replaceParagraph' ? 'استُبدلت ✓' : 'استبدال الفقرة'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => handleTransferToEditor('replacePage')}
                  className={bottomBtnClass('bg-indigo-600 hover:bg-indigo-700')}
                >
                  <Check className="w-3.5 h-3.5 shrink-0" />
                  <span>{appliedFlash === 'replacePage' ? 'طُبّق ✓' : 'تطبيق على الصفحة'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => handleTransferToEditor('replaceDocument')}
                  className={bottomBtnClass('bg-slate-700 hover:bg-slate-800')}
                >
                  <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                  <span>{appliedFlash === 'replaceDocument' ? 'طُبّق ✓' : 'تطبيق على الكل'}</span>
                </button>
              </>
            )}

            <div className="w-px h-4 bg-slate-300 dark:bg-slate-600 mx-0.5 shrink-0" />

            <button
              type="button"
              onClick={() => void handleReadClipboardIntoResult()}
              className={bottomBtnClass('bg-teal-600 hover:bg-teal-700')}
            >
              <ClipboardPaste className="w-3.5 h-3.5 shrink-0" />
              <span>استيراد/لصق</span>
            </button>

            <button
              type="button"
              onClick={() => setShowSaveTitleBox((v) => !v)}
              className={bottomBtnClass('bg-purple-600 hover:bg-purple-700')}
            >
              <BookmarkPlus className="w-3.5 h-3.5 shrink-0" />
              <span>حفظ</span>
            </button>

            <button
              type="button"
              disabled={!resultText.trim()}
              onClick={() => {
                navigator.clipboard?.writeText(resultText).catch(() => {});
                setCopiedResult(true);
                setTimeout(() => setCopiedResult(false), 1800);
              }}
              className={bottomBtnClass('bg-sky-600 hover:bg-sky-700')}
            >
              {copiedResult ? <Check className="w-3.5 h-3.5 shrink-0" /> : <Copy className="w-3.5 h-3.5 shrink-0" />}
              <span>{copiedResult ? 'نُسخ ✓' : 'نسخ'}</span>
            </button>

            {onUndo && (
              <button
                type="button"
                onClick={onUndo}
                disabled={!canUndo}
                className={bottomBtnClass('bg-rose-600 hover:bg-rose-700')}
                title="تراجع فوري عن آخر تعديل (Ctrl + Z)"
              >
                <RotateCcw className="w-3.5 h-3.5 shrink-0" />
                <span>تراجع</span>
              </button>
            )}
          </div>
        )}

        {/* Resize Handle */}
        {!isMinimized && (
          <div
            onPointerDown={(e) => {
              e.stopPropagation();
              const rect = windowBoxRef.current?.getBoundingClientRect();
              resizeStartRef.current = {
                pointerX: e.clientX,
                pointerY: e.clientY,
                origW: rect?.width || 620,
                origH: rect?.height || 480,
              };
            }}
            title="اسحب لتغيير حجم النافذة"
            className="hidden sm:flex items-center justify-center w-4 h-4 absolute bottom-0.5 left-0.5 cursor-nesw-resize text-slate-400 hover:text-blue-600 select-none touch-none z-30"
          >
            <svg viewBox="0 0 12 12" className="w-3 h-3">
              <path d="M2 10 L10 2 M6 10 L10 6" stroke="currentColor" strokeWidth="1.5" fill="none" />
            </svg>
          </div>
        )}
      </div>
    </div>
  );
});
