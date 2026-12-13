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
  Clock,
  Coins,
  Mail,
  PauseCircle,
  PlayCircle,
  AlertTriangle,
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
  formatStudioCountdown,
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
  tickStudioQuotaTimer,
} from '../../utils/externalAiPlatforms';
import { callWordAi } from '../../services/wordAiClient';
import { plainTextToPrintHtml, sanitizeAiPrintHtml } from '../../utils/aiHtmlSanitizer';
import {
  extractStructuredRtlSelection,
  normalizeCanvaImportedHtml,
} from '../../utils/paperDimensions';
import type { WordAiApplyMode } from './WordAiDockedPanel';

export interface PlatformMiniWindowProps {
  isOpen: boolean;
  platform: ExternalAiPlatformId;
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
  getScopedEditorData?: (scope: StudioTargetScope) => {
    text: string;
    pageIndex: number;
    totalPages: number;
    hasSelection: boolean;
  };
  onApplyText: (text: string, mode: WordAiApplyMode, isHtml?: boolean, targetPageIndex?: number) => void;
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
  if (platform === 'chatgpt') return { x: -72, y: 24 };
  if (platform === 'canva') return { x: 72, y: 48 };
  return { x: 0, y: 0 };
};

type MiniActionKind =
  | 'enhance_text'
  | 'format_paragraphs'
  | 'create_table'
  | 'rewrite_legal'
  | 'rewrite_formal'
  | 'summarize'
  | 'proofread'
  | 'restructure';

export const PlatformMiniWindow: React.FC<PlatformMiniWindowProps> = React.memo(({
  isOpen,
  platform,
  onClose,
  isFocused = true,
  onFocus,
  sourceText,
  activePageText = '',
  documentText,
  documentTitle = '',
  hasActiveSelectionOrParagraph = false,
  activePageIndex = 0,
  totalPagesCount = 1,
  getScopedEditorData,
  onApplyText,
  onRestoreCaret,
  onSyncStatus,
  resultText,
  onResultTextChange,
  containerRef,
  isDark = false,
}) => {
  const [isMinimized, setIsMinimized] = useState(false);
  const [isExpanded, setIsExpanded] = useState(false);
  const [miniInput, setMiniInput] = useState('');
  const [activeAction, setActiveAction] = useState<MiniActionKind>(
    platform === 'canva' ? 'format_paragraphs' : platform === 'chatgpt' ? 'restructure' : 'enhance_text'
  );
  const [isProcessing, setIsProcessing] = useState(false);
  const [statusMessage, setStatusMessage] = useState('');
  const [isErrorStatus, setIsErrorStatus] = useState(false);
  const [miniResultHtml, setMiniResultHtml] = useState('');
  const [resultViewMode, setResultViewMode] = useState<'preview' | 'raw'>('preview');
  const [copiedPrompt, setCopiedPrompt] = useState(false);
  const [copiedResult, setCopiedResult] = useState(false);
  const [appliedFlash, setAppliedFlash] = useState<string | null>(null);
  const [savedFormats, setSavedFormats] = useState<SavedStudioFormat[]>(() => loadStudioSavedFormats(platform));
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
  const [targetScope, setTargetScope] = useState<StudioTargetScope>(() =>
    loadStudioTargetScope(platform, 'selection')
  );
  const scopedPageIndexRef = useRef<number>(activePageIndex);
  scopedPageIndexRef.current = activePageIndex;

  // Drag & manual resize offsets (staggered per studio so open windows don't overlap identically)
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
        scope === 'selection'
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

  const resolveApplyModeForScope = useCallback(
    (scope: StudioTargetScope): WordAiApplyMode => {
      if (scope === 'allPages') return 'replaceDocument';
      if (scope === 'currentPage') return 'replacePage';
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

  // Sync incoming selection/page/document text when opened (isolated per studio instance)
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

    const selSnap = fetchScopeSnapshot('selection');
    const resolvedScope: StudioTargetScope = hasSavedStudioTargetScope(platform)
      ? loadStudioTargetScope(platform, 'selection')
      : selSnap.hasSelection
      ? 'selection'
      : 'currentPage';
    setTargetScope(resolvedScope);
    const scopedSnap = fetchScopeSnapshot(resolvedScope);
    scopedPageIndexRef.current = scopedSnap.pageIndex;
    setMiniInput(scopedSnap.text);

    if (platform === 'canva') {
      setActiveAction('format_paragraphs');
    } else if (platform === 'chatgpt') {
      setActiveAction('restructure');
    } else {
      setActiveAction('enhance_text');
    }
    setStatusMessage(
      platform === 'canva'
        ? `استديو ${config.name} المستقل جاهز (تنسيق RTL وأبعاد A4 دون تعطيل المحرر).`
        : `استديو ${config.name} المستقل نشط ومعزول عن بقية الاستديوهات (${config.roleLabel}).`
    );
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isOpen, platform]);

  // Independent countdown interval + immediate pause on minimize/close/unmount/tab-hide
  const isQuotaExhausted = isStudioQuotaExhausted(quotaState);

  useEffect(() => {
    if (!isOpen || isMinimized || isQuotaExhausted) {
      const paused = pauseStudioQuotaTimer(platform, quotaRef.current.remainingSeconds);
      setQuotaState(paused);
      quotaRef.current = paused;
      emitQuotaUpdated();
      return;
    }

    const active = activateStudioQuotaTimer(platform);
    setQuotaState(active);
    quotaRef.current = active;
    emitQuotaUpdated();

    const intervalId = window.setInterval(() => {
      const next = tickStudioQuotaTimer(platform);
      setQuotaState(next);
      quotaRef.current = next;
      emitQuotaUpdated();
    }, 1000);

    const handleVisibilityOrUnload = () => {
      if (document.visibilityState === 'hidden') {
        const paused = pauseStudioQuotaTimer(platform, quotaRef.current.remainingSeconds);
        setQuotaState(paused);
        quotaRef.current = paused;
        emitQuotaUpdated();
      } else if (document.visibilityState === 'visible' && isOpen && !isMinimized) {
        const resumed = activateStudioQuotaTimer(platform);
        setQuotaState(resumed);
        quotaRef.current = resumed;
        emitQuotaUpdated();
      }
    };

    const handlePageHide = () => {
      pauseStudioQuotaTimer(platform, quotaRef.current.remainingSeconds);
    };

    document.addEventListener('visibilitychange', handleVisibilityOrUnload);
    window.addEventListener('pagehide', handlePageHide);

    return () => {
      window.clearInterval(intervalId);
      document.removeEventListener('visibilitychange', handleVisibilityOrUnload);
      window.removeEventListener('pagehide', handlePageHide);
      pauseStudioQuotaTimer(platform, quotaRef.current.remainingSeconds);
      emitQuotaUpdated();
    };
  }, [emitQuotaUpdated, isMinimized, isOpen, isQuotaExhausted, platform]);

  // Drag handlers
  useEffect(() => {
    const onPointerMove = (e: PointerEvent) => {
      if (dragStartRef.current) {
        const dx = e.clientX - dragStartRef.current.pointerX;
        const dy = e.clientY - dragStartRef.current.pointerY;
        const bounds = containerRef?.current?.getBoundingClientRect();
        const maxShiftX = bounds ? Math.max(120, bounds.width * 0.42) : 260;
        const maxShiftY = bounds ? Math.max(100, bounds.height * 0.4) : 240;
        setDragOffset({
          x: Math.max(-maxShiftX, Math.min(maxShiftX, dragStartRef.current.origX + dx)),
          y: Math.max(-maxShiftY, Math.min(maxShiftY, dragStartRef.current.origY + dy)),
        });
      } else if (resizeStartRef.current) {
        const dx = resizeStartRef.current.pointerX - e.clientX; // RTL left edge resize
        const dy = e.clientY - resizeStartRef.current.pointerY;
        const bounds = containerRef?.current?.getBoundingClientRect();
        const maxW = bounds ? Math.max(300, bounds.width - 20) : 680;
        const maxH = bounds ? Math.max(260, bounds.height - 20) : 560;
        setCustomSize({
          width: Math.max(290, Math.min(maxW, resizeStartRef.current.origW + dx)),
          height: Math.max(250, Math.min(maxH, resizeStartRef.current.origH + dy)),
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

  const applyLocalOfflineFallback = useCallback(
    (textToProcess: string, actionToRun: MiniActionKind) => {
      const offline = applyOfflineStudioFormatting(platform, textToProcess, actionToRun);
      const normalized = normalizeCanvaImportedHtml(sanitizeAiPrintHtml(offline.resultHtml)) || offline.resultHtml;
      setMiniResultHtml(normalized);
      setResultViewMode('preview');
      onResultTextChange(offline.resultText);
      setIsErrorStatus(false);
      setStatusMessage(offline.note);
      onSyncStatus?.(offline.note);
    },
    [onResultTextChange, onSyncStatus, platform]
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
      if (nextScope === 'selection') {
        if (!snap.text.trim()) {
          setIsErrorStatus(false);
          setStatusMessage('لا يوجد نص محدد حالياً داخل صفحة المحرر — ظلل النص المطلوب أو اختر «الصفحة الحالية».');
        } else {
          setIsErrorStatus(false);
          setStatusMessage(`تم جلب النص المحدد داخل صفحة المحرر (${wordCount} كلمة) ✓`);
        }
      } else if (nextScope === 'currentPage') {
        setIsErrorStatus(false);
        setStatusMessage(
          `تم جلب محتوى الصفحة الحالية (صفحة ${snap.pageIndex + 1} من ${snap.totalPages} — ${wordCount} كلمة) ✓`
        );
      } else {
        setIsErrorStatus(false);
        setStatusMessage(
          `تم جلب كل صفحات المستند بالترتيب (${snap.totalPages} صفحة — ${wordCount} كلمة) ✓`
        );
      }
    },
    [fetchScopeSnapshot, platform]
  );

  const handleRunMiniAi = useCallback(
    async (actionToRun: MiniActionKind = activeAction) => {
      const latestQuota = loadStudioQuotaState(platform);
      if (isStudioQuotaExhausted(latestQuota)) {
        const paused = pauseStudioQuotaTimer(platform, latestQuota.remainingSeconds);
        setQuotaState(paused);
        quotaRef.current = paused;
        emitQuotaUpdated();
        setIsErrorStatus(true);
        const reason =
          paused.remainingSeconds <= 0
            ? `انتهى المؤقت الزمني الخاص باستديو ${config.name}`
            : `نفد رصيد الطلبات (${paused.totalCredits}) الخاص باستديو ${config.name}`;
        setStatusMessage(`${reason} — يرجى تبديل حساب Gmail لإعادة الضبط دون التأثير على بقية الاستديوهات.`);
        setShowGmailSwitcher(true);
        return;
      }

      const freshSnap = fetchScopeSnapshot(targetScope);
      if (freshSnap.pageIndex >= 0) {
        scopedPageIndexRef.current = freshSnap.pageIndex;
      }
      const textToProcess = miniInput.trim() || freshSnap.text.trim();
      if (!textToProcess) {
        setIsErrorStatus(true);
        setStatusMessage(
          targetScope === 'selection'
            ? 'لا يوجد نص محدد داخل صفحة المحرر — ظلل النص أولاً أو اختر «الصفحة الحالية» / «كل صفحات المستند».'
            : 'اكتب نصاً أو حدده في صفحة المستند ليتم تحسينه داخل هذا الاستديو.'
        );
        return;
      }
      if (!miniInput.trim()) {
        setMiniInput(textToProcess);
      }

      const creditCheck = consumeStudioCredit(platform);
      setQuotaState(creditCheck.state);
      quotaRef.current = creditCheck.state;
      emitQuotaUpdated();

      if (!creditCheck.allowed) {
        setIsErrorStatus(true);
        const reason =
          creditCheck.state.remainingSeconds <= 0
            ? `انتهى المؤقت الزمني الخاص باستديو ${config.name}`
            : `نفد رصيد الطلبات (${creditCheck.state.totalCredits}) الخاص باستديو ${config.name}`;
        setStatusMessage(`${reason} — يرجى تبديل حساب Gmail لإعادة الضبط دون التأثير على بقية الاستديوهات.`);
        setShowGmailSwitcher(true);
        return;
      }

      setActiveAction(actionToRun);
      setIsProcessing(true);
      setIsErrorStatus(false);
      setStatusMessage('');

      if (typeof navigator !== 'undefined' && navigator.onLine === false) {
        try {
          applyLocalOfflineFallback(textToProcess, actionToRun);
        } finally {
          setIsProcessing(false);
        }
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

        const res = await callWordAi({
          action: mappedAction,
          text: textToProcess,
          style: mappedStyle,
          documentContext: documentText,
        });

        if (res.error) {
          applyLocalOfflineFallback(textToProcess, actionToRun);
          return;
        }

        const rawHtml = res.resultHtml
          ? sanitizeAiPrintHtml(res.resultHtml)
          : plainTextToPrintHtml(res.result);
        const formattedHtml = normalizeCanvaImportedHtml(rawHtml) || rawHtml;
        setMiniResultHtml(formattedHtml);
        setResultViewMode('preview');
        onResultTextChange(res.result);
        setIsErrorStatus(false);
        const msg =
          res.metadata?.summaryNote ||
          `تمت المعالجة عبر استديو ${config.name} بصيغة RTL متوافقة مع الصفحة ✓`;
        setStatusMessage(msg);
        onSyncStatus?.(msg);
      } catch {
        applyLocalOfflineFallback(textToProcess, actionToRun);
      } finally {
        setIsProcessing(false);
      }
    },
    [
      activeAction,
      applyLocalOfflineFallback,
      config.name,
      documentText,
      emitQuotaUpdated,
      fetchScopeSnapshot,
      miniInput,
      onResultTextChange,
      onSyncStatus,
      platform,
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
      const msg = `تم تبديل حساب استديو ${config.name} إلى (${res.state.gmailAccount}) وإعادة ضبط ${res.state.totalCredits} طلباً و${Math.round(res.state.totalSeconds / 60)} دقيقة ✓`;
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
      setStatusMessage('لا يوجد تنسيق أو نص لحفظه — نفّذ التحسين أو الصق النص أولاً.');
      return;
    }
    const cleanHtml = htmlOut
      ? normalizeCanvaImportedHtml(sanitizeAiPrintHtml(htmlOut)) || htmlOut
      : normalizeCanvaImportedHtml(plainTextToPrintHtml(textOut)) || plainTextToPrintHtml(textOut);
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
    const msg = `تم حفظ التنسيق «${title}» محلياً لاستديو ${config.name} (متاح دون إنترنت) ✓`;
    setStatusMessage(msg);
    onSyncStatus?.(msg);
  }, [activeAction, config.name, miniInput, miniResultHtml, onSyncStatus, platform, resultText, saveTitleInput]);

  const handleLoadSavedFormat = useCallback(
    (item: SavedStudioFormat, autoApplyToEditor: boolean = false) => {
      const cleanHtml = normalizeCanvaImportedHtml(sanitizeAiPrintHtml(item.html)) || item.html;
      setMiniResultHtml(cleanHtml);
      setResultViewMode('preview');
      onResultTextChange(item.text);
      setIsErrorStatus(false);
      if (autoApplyToEditor) {
        const scopedMode = resolveApplyModeForScope(targetScope);
        onApplyText(cleanHtml || item.text, scopedMode, true, scopedPageIndexRef.current);
        setAppliedFlash('saved');
        const msg = `تم تطبيق التنسيق المحفوظ «${item.title}» من استديو ${config.name} ✓`;
        setStatusMessage(msg);
        onSyncStatus?.(msg);
        setTimeout(() => setAppliedFlash(null), 2000);
      } else {
        setStatusMessage(`تم استدعاء التنسيق «${item.title}» في صندوق ${config.name} ✓`);
      }
    },
    [config.name, onApplyText, onResultTextChange, onSyncStatus, resolveApplyModeForScope, targetScope]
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
        setStatusMessage('الحافظة تحتوي على نص الأمر المنسوخ — نفّذ المعالجة أو الصق نصاً محسناً.');
        return;
      }
      if (clipHtml) {
        const normalizedHtml = normalizeCanvaImportedHtml(sanitizeAiPrintHtml(clipHtml));
        setMiniResultHtml(normalizedHtml);
        setResultViewMode('preview');
      } else {
        setMiniResultHtml(plainTextToPrintHtml(clipText));
      }
      if (clipText) {
        onResultTextChange(clipText);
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
      setStatusMessage('لا يوجد نص جاهز للنقل — شغّل التحسين أو الصق النص أولاً.');
      return;
    }
    const isHtml = Boolean(htmlOut) || /<\s*(?:p|h[1-6]|ol|ul|table|div)\b/i.test(rawOut);
    const out = isHtml ? normalizeCanvaImportedHtml(rawOut) || rawOut : rawOut;
    const latestSnap = fetchScopeSnapshot(targetScope);
    const targetIdx =
      latestSnap.pageIndex >= 0 ? latestSnap.pageIndex : scopedPageIndexRef.current;
    onApplyText(out, mode, isHtml, targetIdx);
    setAppliedFlash(mode);
    setIsErrorStatus(false);
    const msg =
      mode === 'replace'
        ? 'تم استبدال/تنسيق الجزء المحدد داخل الصفحة بدقة ✓'
        : mode === 'replacePage'
        ? `تم تطبيق التنسيق على الصفحة الحالية (صفحة ${targetIdx + 1}) فقط ✓`
        : mode === 'replaceDocument'
        ? 'تم تطبيق النتيجة على كل صفحات المستند وإعادة توزيع الصفحات ✓'
        : mode === 'newPage'
        ? 'تمت إضافة النص في صفحة جديدة ✓'
        : 'تم إدراج النص عند موضع المؤشر بنجاح ✓';
    setStatusMessage(msg);
    onSyncStatus?.(msg);
    setTimeout(() => setAppliedFlash(null), 2200);
  };

  const handleCloseMiniWindow = () => {
    const paused = pauseStudioQuotaTimer(platform, quotaRef.current.remainingSeconds);
    setQuotaState(paused);
    quotaRef.current = paused;
    emitQuotaUpdated();
    onClose();
    requestAnimationFrame(() => {
      onRestoreCaret?.();
    });
  };

  if (!isOpen) return null;

  const countdown = formatStudioCountdown(quotaState.remainingSeconds);

  const headerGradient =
    platform === 'gemini'
      ? 'from-blue-700 via-indigo-700 to-blue-800'
      : platform === 'chatgpt'
      ? 'from-emerald-700 via-teal-700 to-emerald-800'
      : 'from-purple-700 via-fuchsia-700 to-purple-800';

  const defaultWidthClass = isExpanded
    ? 'w-[calc(100%-16px)] sm:w-[560px] md:w-[620px]'
    : 'w-[calc(100%-16px)] sm:w-[440px] md:w-[480px]';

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

  return (
    <div
      dir="rtl"
      data-word-platform-mini-window="true"
      data-studio-id={platform}
      onMouseDown={handleNonInputMouseDown}
      className={`no-print absolute inset-0 ${
        isFocused ? 'z-50' : 'z-40'
      } pointer-events-none flex items-start justify-center p-2 sm:p-3 overflow-hidden`}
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
            ? 'w-[calc(100%-16px)] sm:w-[390px] h-auto'
            : customSize
            ? ''
            : `${defaultWidthClass} max-h-[calc(100%-10px)]`
        }`}
      >
        {/* Header Bar with Drag + Window Controls (تصغير/طي، إعادة ضبط الحجم، إغلاق ×) */}
        <div
          onPointerDown={(e) => {
            const t = e.target as HTMLElement;
            if (t.closest('button')) return;
            dragStartRef.current = {
              pointerX: e.clientX,
              pointerY: e.clientY,
              origX: dragOffset.x,
              origY: dragOffset.y,
            };
          }}
          className={`flex items-center justify-between gap-1.5 px-2.5 py-2 bg-gradient-to-l ${headerGradient} text-white shrink-0 cursor-move select-none touch-none`}
        >
          <div className="flex items-center gap-1.5 min-w-0">
            <Move className="w-3.5 h-3.5 opacity-80 shrink-0" />
            <span className="text-sm shrink-0">{config.badgeDot}</span>
            <span className="text-xs font-extrabold truncate">
              استديو {config.name} المستقل
            </span>
            <span
              className={`inline-flex items-center gap-1 text-[10px] px-1.5 py-0.5 rounded-full font-extrabold shrink-0 font-mono ${
                isQuotaExhausted ? 'bg-rose-600 text-white' : 'bg-white/20 text-white'
              }`}
              title={`الطلبات المتبقية: ${quotaState.remainingCredits}/${quotaState.totalCredits} | الوقت المتبقي: ${countdown.formatted}`}
            >
              <span>{quotaState.remainingCredits}/{quotaState.totalCredits}</span>
              <span>•</span>
              <span dir="ltr">{countdown.formatted}</span>
            </span>
          </div>

          <div className="flex items-center gap-1 shrink-0">
            {/* تصغير / طي (يوقف العداد فوراً ويحفظ الثواني المتبقية) */}
            <button
              type="button"
              onClick={() => setIsMinimized((prev) => !prev)}
              className="px-2 py-1 rounded-md bg-white/15 hover:bg-white/25 text-white text-[10px] font-bold flex items-center gap-0.5 cursor-pointer transition"
              title={isMinimized ? 'توسيع الاستديو واستئناف المؤقت' : 'طي الاستديو وإيقاف المؤقت مؤقتاً'}
            >
              {isMinimized ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronUp className="w-3.5 h-3.5" />}
              <span>{isMinimized ? 'توسيع' : 'طي'}</span>
            </button>

            {/* توسيع / تقليص قياسي */}
            {!isMinimized && (
              <button
                type="button"
                onClick={() => {
                  setCustomSize(null);
                  setIsExpanded((prev) => !prev);
                }}
                className="p-1 rounded-md bg-white/15 hover:bg-white/25 text-white cursor-pointer transition"
                title={isExpanded ? 'تصغير الحجم' : 'تكبير نافذة الاستديو'}
              >
                {isExpanded ? <Minimize2 className="w-3.5 h-3.5" /> : <Maximize2 className="w-3.5 h-3.5" />}
              </button>
            )}

            {/* إعادة ضبط الحجم */}
            <button
              type="button"
              onClick={handleResetSizeAndPosition}
              className="px-1.5 py-1 rounded-md bg-white/15 hover:bg-white/25 text-white text-[10px] font-bold flex items-center gap-0.5 cursor-pointer transition"
              title="إعادة ضبط الحجم والموضع الافتراضي"
            >
              <RotateCcw className="w-3 h-3" />
              <span className="hidden sm:inline">إعادة الضبط</span>
            </button>

            {/* زر إغلاق مستقل يغلق هذه النافذة فقط */}
            <button
              type="button"
              onClick={handleCloseMiniWindow}
              className="h-[28px] px-2.5 rounded-lg bg-rose-600 hover:bg-rose-700 active:scale-95 text-white font-black text-[11px] flex items-center gap-1 cursor-pointer transition shadow-xs border border-rose-400"
              title={`إغلاق نافذة استديو ${config.name} فقط ❌`}
            >
              <X className="w-3.5 h-3.5 shrink-0 stroke-[2.5]" />
              <span className="whitespace-nowrap font-extrabold">إغلاق {config.name} ❌</span>
            </button>
          </div>
        </div>

        {/* Body (hidden when minimized) */}
        {!isMinimized && (
          <div className="flex-1 flex flex-col min-h-0 overflow-y-auto p-2.5 space-y-2">
            {/* Compact Independent Dual Quota + Countdown + Gmail Bar */}
            <div
              dir="rtl"
              className={`px-2.5 py-1.5 rounded-xl border space-y-1.5 shrink-0 ${
                isQuotaExhausted
                  ? 'bg-rose-50 dark:bg-rose-950/40 border-rose-300 dark:border-rose-800'
                  : 'bg-slate-50/95 dark:bg-slate-800/75 border-slate-200 dark:border-slate-700'
              }`}
            >
              <div className="flex flex-wrap items-center justify-between gap-1.5 text-[10.5px]">
                <div className="flex items-center gap-1.5 flex-wrap">
                  <span
                    className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md font-extrabold border ${
                      quotaState.remainingCredits <= 0
                        ? 'bg-rose-600 text-white border-rose-700'
                        : quotaState.remainingCredits <= 3
                        ? 'bg-amber-100 text-amber-900 border-amber-300'
                        : 'bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700'
                    }`}
                    title={`رصيد الطلبات المستقل لاستديو ${config.name}`}
                  >
                    <Coins className="w-3 h-3 text-amber-500 shrink-0" />
                    <span>الطلبات:</span>
                    <span className="font-mono">{quotaState.remainingCredits}/{quotaState.totalCredits}</span>
                  </span>

                  <span
                    className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md font-extrabold border ${
                      quotaState.remainingSeconds <= 0
                        ? 'bg-rose-600 text-white border-rose-700'
                        : quotaState.isPaused
                        ? 'bg-slate-200 dark:bg-slate-700 text-slate-800 dark:text-slate-200 border-slate-300'
                        : 'bg-emerald-50 dark:bg-emerald-950/40 text-emerald-800 dark:text-emerald-200 border-emerald-300 dark:border-emerald-700'
                    }`}
                    title="المؤقت الزمني المستقل (دقائق:ثواني) — يتوقف تلقائياً عند الخروج ويستأنف عند العودة"
                  >
                    {quotaState.isPaused ? (
                      <PauseCircle className="w-3 h-3 shrink-0 text-slate-500" />
                    ) : (
                      <PlayCircle className="w-3 h-3 shrink-0 text-emerald-600" />
                    )}
                    <Clock className="w-3 h-3 shrink-0" />
                    <span dir="ltr" className="font-mono">
                      {countdown.minutes}:{countdown.seconds}
                    </span>
                    <span className="text-[9.5px] font-bold opacity-80">
                      {quotaState.remainingSeconds <= 0 ? 'انتهى' : quotaState.isPaused ? 'متوقف' : 'نشط'}
                    </span>
                  </span>

                  {isOfflineMode && (
                    <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-md bg-amber-100 text-amber-900 border border-amber-300 text-[9.5px] font-extrabold">
                      <WifiOff className="w-3 h-3" />
                      <span>محلي</span>
                    </span>
                  )}
                </div>

                <button
                  type="button"
                  onClick={() => {
                    setShowGmailSwitcher((v) => !v);
                    setGmailError('');
                  }}
                  className="px-2 py-0.5 rounded-md bg-white dark:bg-slate-900 hover:bg-slate-100 dark:hover:bg-slate-800 border border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 font-bold text-[10px] flex items-center gap-1 cursor-pointer transition"
                  title="ربط أو تبديل حساب Gmail لهذا الاستديو وإعادة ضبط الرصيد والوقت"
                >
                  <Mail className="w-3 h-3 text-blue-600 shrink-0" />
                  <span className="truncate max-w-[130px]" dir="ltr">
                    {quotaState.gmailAccount || 'تبديل Gmail'}
                  </span>
                </button>
              </div>

              {/* Exhaustion Alert Banner (Isolated strictly to this studio) */}
              {isQuotaExhausted && (
                <div className="p-2 rounded-lg bg-rose-600/10 border border-rose-400/70 text-rose-900 dark:text-rose-200 space-y-1.5">
                  <div className="flex items-start gap-1.5 text-[11px] font-extrabold">
                    <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                    <span>
                      {quotaState.remainingCredits <= 0 && quotaState.remainingSeconds <= 0
                        ? `نفد رصيد الطلبات وانتهى الوقت المحدد لاستديو ${config.name}.`
                        : quotaState.remainingCredits <= 0
                        ? `نفد رصيد الطلبات (${quotaState.totalCredits}/${quotaState.totalCredits}) لاستديو ${config.name} وتوقف التنفيذ التلقائي لهذا الاستديو فقط.`
                        : `انتهى المؤقّت الزمني لاستديو ${config.name} وتوقف التنفيذ التلقائي لهذا الاستديو فقط.`}
                      {' '}بدّل حساب Gmail لإعادة الضبط الفوري (بقية الاستديوهات تعمل بشكل طبيعي).
                    </span>
                  </div>
                </div>
              )}

              {/* Per-Studio Gmail Switcher & Quota Reset Form */}
              {(showGmailSwitcher || isQuotaExhausted) && (
                <div className="space-y-1.5 pt-1 border-t border-slate-200/80 dark:border-slate-700/80">
                  <div className="flex items-center gap-1.5">
                    <input
                      dir="ltr"
                      type="email"
                      value={gmailInput}
                      onChange={(e) => {
                        setGmailInput(e.target.value);
                        if (gmailError) setGmailError('');
                      }}
                      placeholder={`أدخل بريد Gmail لاستديو ${config.name} (example@gmail.com)`}
                      className="flex-1 min-w-0 px-2 py-1 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px] text-left font-mono focus:ring-2 focus:ring-blue-500 focus:outline-none"
                    />
                    <button
                      type="button"
                      onClick={() => handleSwitchStudioGmail()}
                      className="px-2.5 py-1 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-[10.5px] font-extrabold cursor-pointer shrink-0 whitespace-nowrap"
                    >
                      تبديل وإعادة الضبط
                    </button>
                  </div>
                  {gmailError && (
                    <p className="text-[10px] font-bold text-rose-600 dark:text-rose-400">{gmailError}</p>
                  )}
                  {quotaState.recentGmails.length > 0 && (
                    <div className="flex items-center gap-1 overflow-x-auto scrollbar-none pb-0.5">
                      <span className="text-[9.5px] font-bold text-slate-500 shrink-0">حسابات سابقة:</span>
                      {quotaState.recentGmails.map((email) => (
                        <button
                          key={email}
                          type="button"
                          onClick={() => handleSwitchStudioGmail(email)}
                          className="px-2 py-0.5 rounded bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 text-[10px] font-mono text-slate-700 dark:text-slate-200 hover:border-blue-500 cursor-pointer shrink-0"
                        >
                          {email}
                        </button>
                      ))}
                    </div>
                  )}
                </div>
              )}
            </div>

            {/* Platform Linked URL Badge (shows canva.link / platform endpoint inside mini-window) */}
            <div
              dir="rtl"
              className={`flex items-center justify-between gap-2 px-2.5 py-1 rounded-lg border text-[10.5px] shrink-0 ${
                platform === 'canva'
                  ? 'bg-purple-50/90 dark:bg-purple-950/35 border-purple-200 dark:border-purple-800 text-purple-900 dark:text-purple-200'
                  : 'bg-slate-50 dark:bg-slate-800/70 border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300'
              }`}
            >
              <div className="flex items-center gap-1.5 min-w-0">
                <span className="font-bold shrink-0">رابط المنصة:</span>
                <span dir="ltr" className="font-mono text-[10px] truncate select-text opacity-90">
                  {config.url}
                </span>
              </div>
              <button
                type="button"
                onClick={() => {
                  navigator.clipboard?.writeText(config.url).catch(() => {});
                  setIsErrorStatus(false);
                  setStatusMessage(`تم نسخ رابط ${config.name}: ${config.url} ✓`);
                }}
                className="px-2 py-0.5 rounded bg-white/90 dark:bg-slate-900 border border-current/20 font-bold text-[10px] hover:opacity-90 cursor-pointer shrink-0 flex items-center gap-1"
              >
                <Copy className="w-3 h-3" />
                <span>نسخ الرابط</span>
              </button>
            </div>

            {/* Action Tools Strip inside Mini-Window (Single-row RTL) */}
            <div
              dir="rtl"
              className="flex flex-row flex-nowrap items-center whitespace-nowrap overflow-x-auto gap-1.5 pb-0.5 shrink-0 scrollbar-none"
            >
              {(
                [
                  { id: 'enhance_text', label: '✨ تحسين النص' },
                  { id: 'format_paragraphs', label: '📑 تحسين وتنسيق الفقرات' },
                  { id: 'create_table', label: '📊 إنشاء/تنسيق جدول' },
                  { id: 'rewrite_legal', label: '⚖️ صياغة قانونية' },
                  { id: 'rewrite_formal', label: '🏛️ صياغة رسمية' },
                  { id: 'summarize', label: '📋 تلخيص' },
                  { id: 'proofread', label: '🔍 تدقيق لغوي' },
                  { id: 'restructure', label: '🗂️ هيكلة وعناوين' },
                ] as const
              ).map((item) => (
                <button
                  key={item.id}
                  type="button"
                  disabled={isProcessing || isQuotaExhausted}
                  onClick={() => void handleRunMiniAi(item.id)}
                  className={`h-[27px] px-2.5 rounded-lg text-[10.5px] font-bold border transition cursor-pointer shrink-0 whitespace-nowrap disabled:opacity-45 disabled:cursor-not-allowed ${
                    activeAction === item.id
                      ? 'bg-blue-600 text-white border-blue-700 shadow-2xs'
                      : 'bg-slate-50 dark:bg-slate-800 text-slate-700 dark:text-slate-200 border-slate-300 dark:border-slate-700 hover:bg-blue-50'
                  }`}
                >
                  {item.label}
                </button>
              ))}
            </div>

            {statusMessage && (
              <div
                className={`px-2.5 py-1.5 rounded-lg border text-[10.5px] font-bold flex items-center justify-between gap-2 shrink-0 ${
                  isErrorStatus
                    ? 'bg-rose-50 dark:bg-rose-950/40 border-rose-200 dark:border-rose-800 text-rose-800 dark:text-rose-200'
                    : 'bg-emerald-50 dark:bg-emerald-950/40 border-emerald-200 dark:border-emerald-800 text-emerald-800 dark:text-emerald-200'
                }`}
              >
                <span className="flex items-center gap-1 min-w-0">
                  {isErrorStatus && <AlertCircle className="w-3.5 h-3.5 shrink-0 text-rose-600" />}
                  <span className="break-words">{statusMessage}</span>
                </span>
                <button
                  type="button"
                  onClick={() => {
                    setStatusMessage('');
                    setIsErrorStatus(false);
                  }}
                  className={`${isErrorStatus ? 'text-rose-700 hover:text-rose-900' : 'text-emerald-700 hover:text-emerald-900'} shrink-0 cursor-pointer`}
                >
                  ✕
                </button>
              </div>
            )}

            {/* Source Text Area */}
            <div className="space-y-1 shrink-0">
              <div className="flex items-center justify-between gap-2">
                <label className="text-[11px] font-bold text-slate-700 dark:text-slate-300">
                  النص المرتبط من المحرر ({miniInput.split(/\s+/).filter(Boolean).length} كلمة):
                </label>
                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={() => handleSelectTargetScope(targetScope, false)}
                    className="text-[10px] font-bold text-blue-600 dark:text-blue-400 hover:underline flex items-center gap-1 cursor-pointer"
                    title="تحديث النص المرتبط من المحرر وفق النطاق المحدد حالياً"
                  >
                    <RefreshCw className="w-3 h-3" />
                    <span>جلب</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleCopyPreparedPrompt}
                    className="text-[10px] font-bold text-slate-600 dark:text-slate-300 hover:underline flex items-center gap-1 cursor-pointer"
                  >
                    {copiedPrompt ? <Check className="w-3 h-3 text-emerald-600" /> : <Copy className="w-3 h-3" />}
                    <span>{copiedPrompt ? 'نُسخ الأمر ✓' : 'نسخ الأمر'}</span>
                  </button>
                </div>
              </div>

              {/* Compact Single-Row Target Scope Bar (isolated per studio) */}
              <div
                dir="rtl"
                data-studio-scope-bar={platform}
                className="flex flex-row flex-nowrap items-center gap-1 overflow-x-auto scrollbar-none py-0.5"
              >
                {STUDIO_TARGET_SCOPES.map((scopeOpt) => {
                  const isActiveScope = targetScope === scopeOpt.id;
                  return (
                    <button
                      key={scopeOpt.id}
                      type="button"
                      onClick={() => handleSelectTargetScope(scopeOpt.id, true)}
                      title={scopeOpt.description}
                      className={`h-[23px] px-2 rounded-md text-[10px] font-bold border transition cursor-pointer shrink-0 whitespace-nowrap flex items-center gap-1 ${
                        isActiveScope
                          ? 'bg-blue-600 text-white border-blue-700 shadow-2xs'
                          : 'bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-200 border-slate-300 dark:border-slate-700 hover:bg-blue-50 dark:hover:bg-slate-800'
                      }`}
                    >
                      <span>{scopeOpt.label}</span>
                      {scopeOpt.id === 'currentPage' && (
                        <span className={`text-[9px] font-mono ${isActiveScope ? 'text-blue-100' : 'text-slate-400'}`}>
                          ({scopedPageIndexRef.current + 1}/{totalPagesCount})
                        </span>
                      )}
                    </button>
                  );
                })}
              </div>

              <textarea
                dir="rtl"
                value={miniInput}
                onChange={(e) => setMiniInput(e.target.value)}
                rows={2}
                placeholder={`اكتب هنا أو اختر النطاق أعلاه لجلبه من المحرر عبر استديو ${config.name}...`}
                className="w-full p-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-800/80 text-xs sm:text-sm font-sans leading-relaxed focus:ring-2 focus:ring-blue-500 focus:outline-none resize-y select-text min-h-[68px] max-h-[140px]"
              />
            </div>

            {/* Process Button */}
            <button
              type="button"
              onClick={() => void handleRunMiniAi(activeAction)}
              disabled={isProcessing || isQuotaExhausted}
              className={`w-full py-2 px-3 rounded-xl bg-gradient-to-r ${headerGradient} text-white font-extrabold text-xs shadow-sm transition flex items-center justify-center gap-1.5 cursor-pointer disabled:opacity-55 disabled:cursor-not-allowed shrink-0`}
            >
              {isProcessing ? (
                <>
                  <Loader2 className="w-4 h-4 animate-spin text-amber-300" />
                  <span>جاري تنسيق وتحسين المحتوى...</span>
                </>
              ) : isQuotaExhausted ? (
                <>
                  <AlertTriangle className="w-4 h-4 text-amber-300" />
                  <span>نفد الرصيد/الوقت — بدّل Gmail للمتابعة</span>
                </>
              ) : (
                <>
                  <Wand2 className="w-4 h-4 text-amber-300" />
                  <span>تطبيق وتحسين مباشر عبر {config.name}</span>
                </>
              )}
            </button>

            {/* Offline Saved Formats Strip (Per-Studio LocalStorage) */}
            <div
              dir="rtl"
              className="p-2 rounded-xl bg-slate-50/90 dark:bg-slate-800/50 border border-slate-200 dark:border-slate-700 space-y-1.5 shrink-0"
            >
              <div className="flex items-center justify-between gap-2">
                <span className="text-[10.5px] font-extrabold text-slate-700 dark:text-slate-200 flex items-center gap-1">
                  <Bookmark className="w-3.5 h-3.5 text-amber-500 shrink-0" />
                  <span>التنسيقات المحفوظة محلياً ({savedFormats.length})</span>
                </span>
                <button
                  type="button"
                  onClick={() => setShowSaveTitleBox((v) => !v)}
                  className="px-2 py-0.5 rounded-md bg-amber-500/15 hover:bg-amber-500/25 border border-amber-400/50 text-amber-900 dark:text-amber-200 text-[10px] font-bold flex items-center gap-1 cursor-pointer transition"
                >
                  <BookmarkPlus className="w-3 h-3" />
                  <span>حفظ التنسيق الحالي</span>
                </button>
              </div>

              {showSaveTitleBox && (
                <div className="flex items-center gap-1.5">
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
                    حفظ
                  </button>
                </div>
              )}

              <div className="flex flex-row flex-nowrap items-center gap-1.5 overflow-x-auto scrollbar-none pb-0.5">
                {savedFormats.map((fmt) => (
                  <div
                    key={fmt.id}
                    className="flex items-center gap-1 px-2 py-1 rounded-lg bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 shrink-0"
                  >
                    <button
                      type="button"
                      onClick={() => handleLoadSavedFormat(fmt, false)}
                      className="text-[10px] font-bold text-slate-800 dark:text-slate-200 hover:text-blue-600 cursor-pointer whitespace-nowrap"
                      title="استعراض التنسيق المحفوظ داخل الاستديو"
                    >
                      {fmt.title}
                    </button>
                    <button
                      type="button"
                      onClick={() => handleLoadSavedFormat(fmt, true)}
                      className="px-1.5 py-0.5 rounded bg-emerald-600 hover:bg-emerald-700 text-white text-[9.5px] font-extrabold cursor-pointer whitespace-nowrap"
                      title="تطبيق فوري داخل صفحة المحرر (يعمل دون إنترنت)"
                    >
                      {appliedFlash === 'saved' ? '✓' : 'تطبيق'}
                    </button>
                    <button
                      type="button"
                      onClick={() => handleDeleteSavedFormat(fmt.id)}
                      className="p-0.5 text-slate-400 hover:text-rose-600 cursor-pointer"
                      title="حذف التنسيق المحفوظ"
                    >
                      <Trash2 className="w-3 h-3" />
                    </button>
                  </div>
                ))}
              </div>
            </div>

            {/* Result & Direct Editor Transfer */}
            <div className="space-y-1.5 p-2 rounded-xl bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-700 shrink-0">
              <div className="flex items-center justify-between gap-2">
                <label className="text-[11px] font-extrabold text-slate-800 dark:text-slate-200 flex items-center gap-1">
                  <Sparkles className="w-3.5 h-3.5 text-amber-500 shrink-0" />
                  <span>النتيجة / منطقة النقل المباشر للمحرر:</span>
                </label>
                <div className="flex items-center gap-2 shrink-0">
                  {miniResultHtml && (
                    <button
                      type="button"
                      onClick={() => setResultViewMode((m) => (m === 'preview' ? 'raw' : 'preview'))}
                      className="px-1.5 py-0.5 rounded bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 text-[10px] font-bold text-blue-700 dark:text-blue-300 flex items-center gap-0.5 cursor-pointer"
                    >
                      {resultViewMode === 'preview' ? (
                        <>
                          <Edit3 className="w-3 h-3" />
                          <span>تعديل</span>
                        </>
                      ) : (
                        <>
                          <Eye className="w-3 h-3" />
                          <span>معاينة</span>
                        </>
                      )}
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() => void handleReadClipboardIntoResult()}
                    className="text-[10px] font-bold text-amber-700 dark:text-amber-400 hover:underline flex items-center gap-0.5 cursor-pointer"
                  >
                    <ClipboardPaste className="w-3 h-3" />
                    <span>لصق من الحافظة</span>
                  </button>
                  {resultText.trim() && (
                    <button
                      type="button"
                      onClick={() => {
                        navigator.clipboard?.writeText(resultText).catch(() => {});
                        setCopiedResult(true);
                        setTimeout(() => setCopiedResult(false), 1800);
                      }}
                      className="text-[10px] font-bold text-blue-600 dark:text-blue-400 hover:underline flex items-center gap-0.5 cursor-pointer"
                    >
                      {copiedResult ? <Check className="w-3 h-3 text-emerald-600" /> : <Copy className="w-3 h-3" />}
                      <span>{copiedResult ? 'نُسخ ✓' : 'نسخ'}</span>
                    </button>
                  )}
                </div>
              </div>

              {resultViewMode === 'preview' && miniResultHtml ? (
                <div
                  dir="rtl"
                  className="w-full p-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm font-sans leading-relaxed max-h-[185px] overflow-y-auto select-text [&_h2]:text-sm [&_h2]:font-bold [&_h2]:mb-1.5 [&_h3]:text-xs [&_h3]:font-bold [&_h3]:mb-1 [&_p]:mb-1.5 [&_ol]:list-decimal [&_ol]:pr-5 [&_ol]:mb-1.5 [&_ul]:list-disc [&_ul]:pr-5 [&_ul]:mb-1.5 [&_table]:w-full [&_table]:border-collapse [&_table]:my-1.5 [&_th]:border [&_th]:border-slate-500 [&_th]:bg-slate-100 [&_th]:dark:bg-slate-800 [&_th]:px-2 [&_th]:py-1 [&_td]:border [&_td]:border-slate-400 [&_td]:px-2 [&_td]:py-1"
                  dangerouslySetInnerHTML={{ __html: sanitizeAiPrintHtml(miniResultHtml) }}
                />
              ) : (
                <textarea
                  dir="rtl"
                  value={resultText}
                  onChange={(e) => {
                    const nextVal = e.target.value;
                    onResultTextChange(nextVal);
                    setMiniResultHtml(nextVal.trim() ? plainTextToPrintHtml(nextVal) : '');
                  }}
                  onPaste={(e) => {
                    const clipHtml = e.clipboardData?.getData('text/html')?.trim() || '';
                    if (clipHtml) {
                      const normalized = normalizeCanvaImportedHtml(sanitizeAiPrintHtml(clipHtml));
                      if (normalized) {
                        setMiniResultHtml(normalized);
                        setStatusMessage(`تم التقاط تنسيق ${config.name} المتوافق مع RTL والصفحة ✓`);
                      }
                    }
                  }}
                  rows={3}
                  placeholder={`ستظهر النتيجة المحسنة عبر استديو ${config.name} هنا — أو الصق أي نص لتطبيقه مباشرة في محرر Word...`}
                  className="w-full p-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm font-sans leading-relaxed focus:ring-2 focus:ring-blue-500 focus:outline-none resize-y select-text min-h-[84px] max-h-[185px]"
                />
              )}

              <div
                dir="rtl"
                className="flex flex-row flex-nowrap items-center gap-1.5 overflow-x-auto scrollbar-none pt-0.5"
              >
                <button
                  type="button"
                  onClick={() => handleTransferToEditor(resolveApplyModeForScope(targetScope))}
                  className="h-[30px] px-2.5 rounded-lg bg-amber-600 hover:bg-amber-700 text-white font-extrabold text-[11px] flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap shadow-2xs transition"
                  title={
                    targetScope === 'selection'
                      ? 'تطبيق مباشر على النص المحدد داخل الصفحة'
                      : targetScope === 'currentPage'
                      ? 'تطبيق مباشر على الصفحة الحالية فقط'
                      : 'تطبيق مباشر على كل صفحات المستند مع إعادة التوزيع'
                  }
                >
                  <ClipboardPaste className="w-3.5 h-3.5 shrink-0" />
                  <span>
                    {appliedFlash === resolveApplyModeForScope(targetScope)
                      ? 'تم التطبيق ✓'
                      : targetScope === 'selection'
                      ? 'تطبيق مباشر (التحديد)'
                      : targetScope === 'currentPage'
                      ? 'تطبيق مباشر (الصفحة الحالية)'
                      : 'تطبيق مباشر (كل المستند)'}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={() => handleTransferToEditor('insert')}
                  className="h-[30px] px-2.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white font-bold text-[11px] flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition"
                >
                  <PlusCircle className="w-3.5 h-3.5 shrink-0" />
                  <span>إدراج عند المؤشر</span>
                </button>

                <button
                  type="button"
                  onClick={() => handleTransferToEditor('replace')}
                  className="h-[30px] px-2.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-[11px] flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition"
                >
                  <Replace className="w-3.5 h-3.5 shrink-0" />
                  <span>{hasActiveSelectionOrParagraph ? 'استبدال التحديد' : 'استبدال الفقرة'}</span>
                </button>

                <button
                  type="button"
                  onClick={() => handleTransferToEditor('replacePage')}
                  className="h-[30px] px-2.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white font-bold text-[11px] flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition"
                  title="تطبيق النتيجة على الصفحة الحالية فقط دون بقية الصفحات"
                >
                  <Check className="w-3.5 h-3.5 shrink-0" />
                  <span>تطبيق على الصفحة</span>
                </button>

                <button
                  type="button"
                  onClick={() => handleTransferToEditor('replaceDocument')}
                  className="h-[30px] px-2.5 rounded-lg bg-slate-700 hover:bg-slate-800 text-white font-bold text-[11px] flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition"
                >
                  <Check className="w-3.5 h-3.5 shrink-0" />
                  <span>تطبيق على المستند</span>
                </button>

                <button
                  type="button"
                  onClick={handleCloseMiniWindow}
                  className="h-[30px] px-3 rounded-lg bg-rose-600 hover:bg-rose-700 text-white font-black text-[11px] flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap shadow-xs transition border border-rose-500"
                  title={`إغلاق نافذة استديو ${config.name} فقط ❌`}
                >
                  <X className="w-3.5 h-3.5 shrink-0 stroke-[2.5]" />
                  <span>إغلاق {config.name} ❌</span>
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Resize Handle (bottom-left for RTL) */}
        {!isMinimized && (
          <div
            onPointerDown={(e) => {
              e.stopPropagation();
              const rect = windowBoxRef.current?.getBoundingClientRect();
              resizeStartRef.current = {
                pointerX: e.clientX,
                pointerY: e.clientY,
                origW: rect?.width || 440,
                origH: rect?.height || 420,
              };
            }}
            title="اسحب لتغيير حجم النافذة المصغرة"
            className="hidden sm:flex items-center justify-center w-4 h-4 absolute bottom-0.5 left-0.5 cursor-nesw-resize text-slate-400 hover:text-blue-600 select-none touch-none"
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
