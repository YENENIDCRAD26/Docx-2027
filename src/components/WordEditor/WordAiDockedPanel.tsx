import React, { useState, useEffect, useRef, useCallback } from 'react';
import {
  Sparkles,
  X,
  Wand2,
  Scale,
  Building2,
  BookOpen,
  CheckCircle2,
  FileText,
  Copy,
  Send,
  Loader2,
  RefreshCw,
  PlusCircle,
  FileCheck2,
  ListPlus,
  Coins,
  ShieldCheck,
  Check,
  Globe,
  Maximize2,
  Minimize2,
  ChevronUp,
  ChevronDown,
  ClipboardPaste,
  SpellCheck,
  LayoutList,
  Replace,
  AppWindow,
  Table2,
  Eye,
  Edit3,
  AlertCircle,
  Eraser,
  RotateCcw,
  Hash,
  AlignJustify,
  ListOrdered,
  Heading2,
  LayoutTemplate,
  Expand,
  Columns2,
} from 'lucide-react';
import { callWordAi, callWordAiChunked, type WordAiChunkProgress } from '../../services/wordAiClient';
import { plainTextToPrintHtml, sanitizeAiPrintHtml } from '../../utils/aiHtmlSanitizer';
import {
  EXTERNAL_AI_PLATFORMS,
  ExternalAiPlatformId,
  StudioTargetScope,
  getExternalAiPlatformConfig,
  isExternalAiPlatformId,
  launchExternalAiPlatform,
  isPreparedExternalPromptWrapper,
} from '../../utils/externalAiPlatforms';
import {
  STUDIO_SINGLE_ROW_HEIGHT_CSS,
  correctArabicNumbersAndAmounts,
  extractStructuredRtlSelection,
  formatHtmlWithPaperLayout,
  normalizeCanvaImportedHtml,
  normalizePaperSize,
  stripRandomKashidaAndNormalizeArabic,
  suggestPageLayoutForPaper,
  type SupportedPaperKey,
} from '../../utils/paperDimensions';

export type WordAiPanelTab = 'rewrite' | 'draft' | 'chat' | 'extract' | 'external';
export type WordAiApplyMode = 'replaceDocument' | 'replacePage' | 'replaceParagraph' | 'replace' | 'insert' | 'newPage';
export type WordAiTargetScope = 'paragraph' | 'selection' | 'page' | 'document';

export interface WordAiDockedPanelProps {
  isOpen: boolean;
  onClose: () => void;
  initialTab?: WordAiPanelTab;
  initialPreset?: string;
  triggerSeq?: number;
  selectedText?: string;
  activePageText?: string;
  documentText?: string;
  documentTitle?: string;
  hasActiveSelectionOrParagraph?: boolean;
  activePageIndex?: number;
  totalPagesCount?: number;
  paperSize?: string;
  lineSpacing?: number;
  getScopedEditorData?: (scope: StudioTargetScope) => {
    text: string;
    pageIndex: number;
    totalPages: number;
    hasSelection: boolean;
  };
  onApplyText: (text: string, mode: WordAiApplyMode, isHtml?: boolean, targetPageIndex?: number) => void;
  onUndo?: () => void;
  canUndo?: boolean;
  onNewDocumentWithContent?: (title: string, contentHtml: string) => void;
  onSyncExternalStatus?: (msg: string) => void;
  onOpenPlatformMiniWindow?: (platform: ExternalAiPlatformId) => void;
  onClosePlatformMiniWindow?: (platform?: ExternalAiPlatformId) => void;
  openPlatformStudios?: Record<ExternalAiPlatformId, boolean>;
  isPlatformMiniWindowOpen?: boolean;
  platformMiniWindowId?: ExternalAiPlatformId;
  externalResultValue?: string;
  onExternalResultChange?: (text: string) => void;
  onLatestEnhancementChange?: (text: string) => void;
  isDark?: boolean;
}

interface AutoExpandTextareaProps extends React.TextareaHTMLAttributes<HTMLTextAreaElement> {
  minHeightPx?: number;
  maxHeightPx?: number;
}

const AutoExpandTextarea: React.FC<AutoExpandTextareaProps> = ({
  value,
  minHeightPx = 110,
  maxHeightPx = 280,
  className = '',
  style,
  ...rest
}) => {
  const textareaRef = useRef<HTMLTextAreaElement | null>(null);

  const syncHeight = useCallback(() => {
    const el = textareaRef.current;
    if (!el) return;
    el.style.height = 'auto';
    const nextHeight = Math.min(Math.max(el.scrollHeight + 4, minHeightPx), maxHeightPx);
    el.style.height = `${nextHeight}px`;
  }, [minHeightPx, maxHeightPx]);

  useEffect(() => {
    syncHeight();
  }, [value, syncHeight]);

  return (
    <textarea
      ref={textareaRef}
      value={value}
      style={{
        minHeight: `${minHeightPx}px`,
        maxHeight: `${maxHeightPx}px`,
        ...style,
      }}
      className={className}
      {...rest}
    />
  );
};

export const WordAiDockedPanel: React.FC<WordAiDockedPanelProps> = React.memo(({
  isOpen,
  onClose,
  initialTab = 'rewrite',
  initialPreset,
  triggerSeq = 0,
  selectedText = '',
  activePageText = '',
  documentText = '',
  documentTitle = '',
  hasActiveSelectionOrParagraph = false,
  activePageIndex = 0,
  totalPagesCount = 1,
  paperSize = 'A4',
  lineSpacing = 1.6,
  getScopedEditorData,
  onApplyText,
  onUndo,
  canUndo = false,
  onNewDocumentWithContent,
  onSyncExternalStatus,
  onOpenPlatformMiniWindow,
  onClosePlatformMiniWindow,
  openPlatformStudios,
  isPlatformMiniWindowOpen = false,
  platformMiniWindowId = 'gemini',
  externalResultValue,
  onExternalResultChange,
  onLatestEnhancementChange,
  isDark = false,
}) => {
  const [activeTab, setActiveTab] = useState<WordAiPanelTab>(initialTab);
  const [isCollapsed, setIsCollapsed] = useState(false);
  const [isExpandedSize, setIsExpandedSize] = useState(false);
  const normalizedPaper: SupportedPaperKey = normalizePaperSize(paperSize);

  // Rewrite, Command & Cleanup State
  const [targetScope, setTargetScope] = useState<WordAiTargetScope>('paragraph');
  const [freeformCommand, setFreeformCommand] = useState('');
  const [inputText, setInputText] = useState('');
  const [selectedStyle, setSelectedStyle] = useState<'legal' | 'formal' | 'eloquent' | 'simplified' | 'concise'>('legal');
  const [activeAction, setActiveAction] = useState<
    | 'enhance_text'
    | 'format_paragraphs'
    | 'create_table'
    | 'clean_spaces'
    | 'correct_numbers'
    | 'custom_command'
    | 'rewrite'
    | 'proofread'
    | 'restructure'
    | 'tashkeel'
    | 'summarize'
    | 'expand'
    | 'continue'
  >('enhance_text');
  const [isProcessing, setIsProcessing] = useState(false);
  const [chunkProgress, setChunkProgress] = useState<WordAiChunkProgress | null>(null);
  const [numberingToggle, setNumberingToggle] = useState<'ordered' | 'bullet'>('ordered');
  const [aiResult, setAiResult] = useState('');
  const [aiResultHtml, setAiResultHtml] = useState('');
  const [resultViewMode, setResultViewMode] = useState<'preview' | 'raw'>('preview');
  const [statusNote, setStatusNote] = useState('');
  const [isErrorNote, setIsErrorNote] = useState(false);
  const [copied, setCopied] = useState(false);
  const [appliedMode, setAppliedMode] = useState<string | null>(null);
  const scopedPageIndexRef = useRef<number>(activePageIndex);
  scopedPageIndexRef.current = activePageIndex;

  // Smart Drafter State
  const [draftCategory, setDraftCategory] = useState<
    'legal_petition' | 'legal_memo' | 'official_letter' | 'contract' | 'report' | 'custom'
  >('legal_petition');
  const [draftPrompt, setDraftPrompt] = useState('');
  const [draftResult, setDraftResult] = useState('');
  const [draftResultHtml, setDraftResultHtml] = useState('');
  const [draftViewMode, setDraftViewMode] = useState<'preview' | 'raw'>('preview');
  const [isDrafting, setIsDrafting] = useState(false);

  // Copilot Chat State
  const [chatMessages, setChatMessages] = useState<Array<{ role: 'user' | 'model'; content: string; html?: string }>>([
    {
      role: 'model',
      content:
        'مرحباً بك! أنا مساعد الذكاء الاصطناعي المدمج داخل محرر Word. تبقى صفحة المستند مرئية وقابلة للتعديل المباشر أمامك بينما نقوم بتحسين الصياغة أو إنشاء الجداول أو التدقيق اللغوي وتطبيقها فوراً.',
    },
  ]);
  const [chatInput, setChatInput] = useState('');
  const [isChatting, setIsChatting] = useState(false);

  // Extraction State
  const [extractResult, setExtractResult] = useState('');
  const [extractResultHtml, setExtractResultHtml] = useState('');
  const [isExtracting, setIsExtracting] = useState(false);

  // Unified External Platforms State (Gemini, ChatGPT, Canva)
  const [activeExternalPlatform, setActiveExternalPlatform] = useState<ExternalAiPlatformId>('gemini');
  const [copiedPlatform, setCopiedPlatform] = useState<ExternalAiPlatformId | null>(null);
  const [preparedExternalPrompt, setPreparedExternalPrompt] = useState('');
  const [localExternalResultInput, setLocalExternalResultInput] = useState('');
  const externalResultInput = externalResultValue !== undefined ? externalResultValue : localExternalResultInput;
  const setExternalResultInput = useCallback(
    (val: string) => {
      setLocalExternalResultInput(val);
      onExternalResultChange?.(val);
    },
    [onExternalResultChange]
  );
  const [externalResultHtml, setExternalResultHtml] = useState('');
  const [importFeedback, setImportFeedback] = useState('');
  const copiedTimerRef = useRef<number | null>(null);

  type RewriteActionType =
    | 'enhance_text'
    | 'format_paragraphs'
    | 'create_table'
    | 'clean_spaces'
    | 'correct_numbers'
    | 'custom_command'
    | 'rewrite'
    | 'proofread'
    | 'restructure'
    | 'tashkeel'
    | 'summarize'
    | 'expand'
    | 'continue';

  const toStudioScope = (scope: WordAiTargetScope): StudioTargetScope => {
    if (scope === 'page') return 'currentPage';
    if (scope === 'document') return 'allPages';
    return scope;
  };

  const resolveApplyModeForScope = (scope: WordAiTargetScope): WordAiApplyMode => {
    if (scope === 'document') return 'replaceDocument';
    if (scope === 'page') return 'replacePage';
    if (scope === 'paragraph') return 'replaceParagraph';
    return 'replace';
  };

  const fetchScopeSnapshot = useCallback(
    (scope: WordAiTargetScope) => {
      if (getScopedEditorData) {
        return getScopedEditorData(toStudioScope(scope));
      }
      const liveSel =
        extractStructuredRtlSelection() ||
        window.getSelection()?.toString()?.trim() ||
        selectedText.trim();
      const text =
        scope === 'selection'
          ? liveSel
          : scope === 'paragraph'
          ? liveSel || activePageText.trim().split('\n')[0] || ''
          : scope === 'page'
          ? activePageText.trim() || documentText.slice(0, 18000).trim()
          : documentText.slice(0, 36000).trim();
      return {
        text,
        pageIndex: activePageIndex,
        totalPages: totalPagesCount,
        hasSelection: Boolean(liveSel),
      };
    },
    [activePageIndex, activePageText, documentText, getScopedEditorData, selectedText, totalPagesCount]
  );

  const resolveScopeText = useCallback(
    (scope: WordAiTargetScope): string => {
      const snap = fetchScopeSnapshot(scope);
      scopedPageIndexRef.current = snap.pageIndex;
      return snap.text;
    },
    [fetchScopeSnapshot]
  );

  const runAiActionInternal = useCallback(
    async (
      sourceText: string,
      actionToRun: RewriteActionType,
      styleToUse: 'legal' | 'formal' | 'eloquent' | 'simplified' | 'concise',
      customPrompt?: string,
      explicitScope?: WordAiTargetScope
    ) => {
      const scopeToUse = explicitScope || targetScope;
      const scopeSnap = fetchScopeSnapshot(scopeToUse);
      if (scopeSnap.pageIndex >= 0) {
        scopedPageIndexRef.current = scopeSnap.pageIndex;
      }

      const effectiveText =
        sourceText.trim() ||
        scopeSnap.text.trim() ||
        (actionToRun === 'custom_command' ? '' : selectedText.trim() || activePageText.trim() || documentText.trim());

      if (!effectiveText && actionToRun !== 'custom_command') {
        setIsErrorNote(true);
        setStatusNote(
          scopeToUse === 'selection'
            ? 'لم يتم تحديد نص في المستند حالياً — حدد نصاً في الصفحة أو اختر «الفقرة المحددة» / «الصفحة الحالية».'
            : 'اكتب أو اجلب نصاً من حاوية المحرر أولاً ليتم معالجته.'
        );
        return;
      }

      if (actionToRun === 'custom_command' && !(customPrompt ?? freeformCommand).trim()) {
        setIsErrorNote(true);
        setStatusNote('اكتب الأمر المطلوب تنفيذه في حقل «أمر حر للمساعد» أولاً.');
        return;
      }

      if (!sourceText.trim() && effectiveText) {
        setInputText(effectiveText);
      }

      setIsProcessing(true);
      setChunkProgress(null);
      setIsErrorNote(false);
      setStatusNote('');
      setAppliedMode(null);

      // Instant deterministic numeric/amount correction (<10ms)
      if (actionToRun === 'correct_numbers') {
        const corr = correctArabicNumbersAndAmounts(effectiveText);
        const cleanText = stripRandomKashidaAndNormalizeArabic(corr.text);
        const normalizedHtml = stripRandomKashidaAndNormalizeArabic(
          normalizeCanvaImportedHtml(sanitizeAiPrintHtml(corr.html), lineSpacing) || corr.html
        );
        setAiResult(cleanText);
        setAiResultHtml(normalizedHtml);
        setResultViewMode('preview');
        onLatestEnhancementChange?.(normalizedHtml);
        setIsErrorNote(false);
        setStatusNote(
          `تم تصحيح الأرقام والمبالغ وفواصل الآلاف وحماية تسلسل «لا» (${corr.correctionsCount} تعديل) ✓`
        );
        setIsProcessing(false);
        return;
      }

      try {
        const res = await callWordAiChunked(
          {
            action: actionToRun,
            text: effectiveText,
            style: styleToUse,
            prompt: actionToRun === 'custom_command' ? (customPrompt ?? freeformCommand).trim() : undefined,
            documentContext: documentText.slice(0, 6000),
          },
          (prog) => {
            setChunkProgress(prog);
            const partialNormalized = stripRandomKashidaAndNormalizeArabic(
              normalizeCanvaImportedHtml(sanitizeAiPrintHtml(prog.partialHtml), lineSpacing) ||
                prog.partialHtml
            );
            setAiResult(stripRandomKashidaAndNormalizeArabic(prog.partialText));
            setAiResultHtml(partialNormalized);
            setResultViewMode('preview');
          }
        );

        if (res.error) {
          setIsErrorNote(true);
          setStatusNote(res.error);
          return;
        }

        const cleanResult = stripRandomKashidaAndNormalizeArabic(res.result);
        const rawHtml = res.resultHtml
          ? sanitizeAiPrintHtml(res.resultHtml)
          : plainTextToPrintHtml(cleanResult, lineSpacing);
        const formattedHtml = stripRandomKashidaAndNormalizeArabic(
          normalizeCanvaImportedHtml(rawHtml, lineSpacing) || rawHtml
        );
        setAiResult(cleanResult);
        setAiResultHtml(formattedHtml);
        setResultViewMode('preview');
        onLatestEnhancementChange?.(formattedHtml);
        setIsErrorNote(false);
        if (res.metadata?.summaryNote) {
          setStatusNote(res.metadata.summaryNote);
        } else {
          setStatusNote(`تمت المعالجة السريعة بصيغة RTL متوافقة مع ورقة ${normalizedPaper} ✓`);
        }
      } catch (err: any) {
        setIsErrorNote(true);
        setStatusNote(err?.message || 'تعذّر إتمام المعالجة، يرجى المحاولة مجدداً.');
      } finally {
        setIsProcessing(false);
        setChunkProgress(null);
      }
    },
    [
      activePageText,
      documentText,
      fetchScopeSnapshot,
      freeformCommand,
      lineSpacing,
      normalizedPaper,
      onLatestEnhancementChange,
      selectedText,
      targetScope,
    ]
  );

  // Sync on open or new trigger from ribbon/top bar
  useEffect(() => {
    if (!isOpen) return;

    setIsCollapsed(false);
    setIsErrorNote(false);
    const selSnap = fetchScopeSnapshot('selection');
    const initialScope: WordAiTargetScope = selSnap.hasSelection
      ? 'selection'
      : fetchScopeSnapshot('paragraph').text.trim()
      ? 'paragraph'
      : activePageText.trim()
      ? 'page'
      : 'document';
    setTargetScope(initialScope);
    const scopedSnap = fetchScopeSnapshot(initialScope);
    scopedPageIndexRef.current = scopedSnap.pageIndex;
    const initial = scopedSnap.text || activePageText.trim() || documentText.slice(0, 18000).trim();
    setInputText(initial);

    if (initialTab) {
      setActiveTab(initialTab);
    }

    if (initialTab === 'draft' && initialPreset) {
      if (['legal_petition', 'legal_memo', 'official_letter', 'contract', 'report', 'custom'].includes(initialPreset)) {
        setDraftCategory(initialPreset as any);
      }
    } else if (initialTab === 'extract') {
      void (async () => {
        setIsExtracting(true);
        try {
          const res = await callWordAi({
            action: 'extract',
            text: initial || documentText,
            documentContext: documentText,
          });
          if (res.error) {
            setIsErrorNote(true);
            setStatusNote(res.error);
          } else {
            setExtractResult(res.result);
            setExtractResultHtml(res.resultHtml ? sanitizeAiPrintHtml(res.resultHtml) : plainTextToPrintHtml(res.result));
          }
        } finally {
          setIsExtracting(false);
        }
      })();
    } else if (initialTab === 'rewrite' && initialPreset) {
      if (['legal', 'formal', 'eloquent', 'simplified', 'concise'].includes(initialPreset)) {
        const styleVal = initialPreset as 'legal' | 'formal' | 'eloquent' | 'simplified' | 'concise';
        setActiveAction('rewrite');
        setSelectedStyle(styleVal);
        if (initial) void runAiActionInternal(initial, 'rewrite', styleVal, undefined, initialScope);
      } else if (
        [
          'enhance_text',
          'format_paragraphs',
          'create_table',
          'clean_spaces',
          'correct_numbers',
          'proofread',
          'restructure',
          'tashkeel',
          'summarize',
          'expand',
          'continue',
        ].includes(initialPreset)
      ) {
        const actVal = initialPreset as RewriteActionType;
        setActiveAction(actVal);
        if (initial) void runAiActionInternal(initial, actVal, selectedStyle, undefined, initialScope);
      }
    } else if (initialTab === 'external') {
      const targetPlatform: ExternalAiPlatformId = isExternalAiPlatformId(initialPreset)
        ? initialPreset
        : activeExternalPlatform;
      const payload = launchExternalAiPlatform({
        platform: targetPlatform,
        selectedText: selSnap.text,
        inputText: initial,
        documentText,
        documentTitle,
        style: selectedStyle,
        openNewTab: false,
      });
      setActiveExternalPlatform(targetPlatform);
      setPreparedExternalPrompt(payload.formattedPrompt);
      if (isExternalAiPlatformId(initialPreset)) {
        setCopiedPlatform(targetPlatform);
        setStatusNote(payload.statusMessage);
        setImportFeedback(payload.statusMessage);
        onSyncExternalStatus?.(payload.statusMessage);
        onOpenPlatformMiniWindow?.(targetPlatform);
        if (copiedTimerRef.current) window.clearTimeout(copiedTimerRef.current);
        copiedTimerRef.current = window.setTimeout(() => setCopiedPlatform(null), 3500);
      }
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isOpen, triggerSeq]);

  if (!isOpen) return null;

  const handleScopeChange = (nextScope: WordAiTargetScope) => {
    setTargetScope(nextScope);
    const snap = fetchScopeSnapshot(nextScope);
    scopedPageIndexRef.current = snap.pageIndex;
    const scoped = snap.text;
    const wc = scoped.split(/\s+/).filter(Boolean).length;
    setIsErrorNote(false);
    if (scoped) {
      setInputText(scoped);
      setStatusNote(
        nextScope === 'paragraph'
          ? `تم جلب «الفقرة المحددة» مباشرة من حاوية المحرر (${wc} كلمة) ✓`
          : nextScope === 'selection'
          ? `تم جلب «النص المحدد» من حاوية المحرر (${wc} كلمة) ✓`
          : nextScope === 'page'
          ? `تم جلب «الصفحة الحالية» (صفحة ${snap.pageIndex + 1} من ${snap.totalPages} — ${wc} كلمة) ✓`
          : `تم جلب «كل المستند» بالترتيب (${snap.totalPages} صفحة — ${wc} كلمة) ✓`
      );
    } else if (nextScope === 'selection') {
      setInputText('');
      setStatusNote('لا يوجد نص محدد في الصفحة حالياً — حدد نصاً أو اختر «الفقرة المحددة» / «الصفحة الحالية».');
    } else if (nextScope === 'paragraph') {
      setInputText('');
      setStatusNote('ضع المؤشر داخل فقرة في صفحة المحرر ليتم جلبها مباشرة.');
    }
  };

  const handleRunAiAction = async (
    actionToRun: RewriteActionType = activeAction,
    styleToUse = selectedStyle,
    customPrompt?: string
  ) => {
    setActiveTab('rewrite');
    setIsCollapsed(false);
    await runAiActionInternal(inputText, actionToRun, styleToUse, customPrompt, targetScope);
  };

  const handleRunFreeformCommand = async (overridePrompt?: string) => {
    const cmd = (overridePrompt ?? freeformCommand).trim();
    if (!cmd) {
      setIsErrorNote(true);
      setStatusNote('اكتب الأمر المطلوب تنفيذه في حقل «أمر حر للمساعد» أولاً.');
      return;
    }
    if (overridePrompt) setFreeformCommand(overridePrompt);
    setActiveAction('custom_command');
    setActiveTab('rewrite');
    setIsCollapsed(false);
    await runAiActionInternal(inputText, 'custom_command', selectedStyle, cmd, targetScope);
  };

  const handleRunDraft = async () => {
    if (!draftPrompt.trim()) {
      setIsErrorNote(true);
      setStatusNote('يرجى كتابة موضوع أو بيانات المستند المراد توليده.');
      return;
    }
    setIsDrafting(true);
    setIsErrorNote(false);
    setStatusNote('');
    setDraftResult('');
    setDraftResultHtml('');

    try {
      const res = await callWordAi({
        action: 'draft',
        prompt: draftPrompt,
        category: draftCategory,
        documentContext: documentText,
      });
      if (res.error) {
        setIsErrorNote(true);
        setStatusNote(res.error);
        return;
      }
      const htmlOut = res.resultHtml ? sanitizeAiPrintHtml(res.resultHtml) : plainTextToPrintHtml(res.result);
      setDraftResult(res.result);
      setDraftResultHtml(htmlOut);
      setDraftViewMode('preview');
      if (res.metadata?.summaryNote) setStatusNote(res.metadata.summaryNote);
    } finally {
      setIsDrafting(false);
    }
  };

  const handleSendChatMessage = async (presetPrompt?: string) => {
    const textToSend = (presetPrompt || chatInput).trim();
    if (!textToSend || isChatting) return;

    const newHistory = [...chatMessages, { role: 'user' as const, content: textToSend }];
    setChatMessages(newHistory);
    if (!presetPrompt) setChatInput('');
    setIsChatting(true);
    setIsErrorNote(false);

    try {
      const res = await callWordAi({
        action: 'chat',
        prompt: textToSend,
        documentContext: documentText,
        messages: newHistory.slice(-6).map(({ role, content }) => ({ role, content })),
      });
      if (res.error) {
        setIsErrorNote(true);
        setStatusNote(res.error);
        setChatMessages((prev) => [...prev, { role: 'model', content: `⚠️ ${res.error}` }]);
        return;
      }
      const htmlOut = res.resultHtml ? sanitizeAiPrintHtml(res.resultHtml) : plainTextToPrintHtml(res.result);
      setChatMessages((prev) => [...prev, { role: 'model', content: res.result, html: htmlOut }]);
    } finally {
      setIsChatting(false);
    }
  };

  const handleRunExtract = async () => {
    setIsExtracting(true);
    setIsErrorNote(false);
    setStatusNote('');
    setExtractResult('');
    setExtractResultHtml('');

    try {
      const res = await callWordAi({
        action: 'extract',
        text: selectedText || activePageText || documentText,
        documentContext: documentText,
      });
      if (res.error) {
        setIsErrorNote(true);
        setStatusNote(res.error);
        return;
      }
      setExtractResult(res.result);
      setExtractResultHtml(res.resultHtml ? sanitizeAiPrintHtml(res.resultHtml) : plainTextToPrintHtml(res.result));
    } finally {
      setIsExtracting(false);
    }
  };

  const readClipboardRichOrPlain = async (): Promise<{ html: string; text: string }> => {
    try {
      if (typeof navigator !== 'undefined' && navigator.clipboard && typeof navigator.clipboard.read === 'function') {
        const items = await navigator.clipboard.read();
        let clipHtml = '';
        let clipText = '';
        for (const item of items) {
          if (item.types.includes('text/html') && !clipHtml) {
            const blob = await item.getType('text/html');
            clipHtml = (await blob.text()).trim();
          }
          if (item.types.includes('text/plain') && !clipText) {
            const blob = await item.getType('text/plain');
            clipText = (await blob.text()).trim();
          }
        }
        if (clipHtml || clipText) {
          return { html: clipHtml, text: clipText };
        }
      }
    } catch {
      // Fall back to readText when navigator.clipboard.read is unavailable or denied
    }
    try {
      const clipText = (await navigator.clipboard?.readText())?.trim() || '';
      return { html: '', text: clipText };
    } catch {
      return { html: '', text: '' };
    }
  };

  const handleOpenExternalPlatform = (platform: ExternalAiPlatformId) => {
    const structuredSelection =
      extractStructuredRtlSelection() ||
      selectedText.trim() ||
      activePageText.trim();
    const payload = launchExternalAiPlatform({
      platform,
      selectedText: structuredSelection,
      inputText: inputText.trim() || activePageText.trim(),
      documentText: activePageText.trim() || documentText,
      documentTitle,
      style: selectedStyle,
      openNewTab: false,
    });

    setActiveExternalPlatform(platform);
    setActiveTab('external');
    setCopiedPlatform(platform);
    setPreparedExternalPrompt(payload.formattedPrompt);
    setStatusNote(payload.statusMessage);
    setImportFeedback(payload.statusMessage);
    onSyncExternalStatus?.(payload.statusMessage);
    onOpenPlatformMiniWindow?.(platform);

    if (copiedTimerRef.current) window.clearTimeout(copiedTimerRef.current);
    copiedTimerRef.current = window.setTimeout(() => setCopiedPlatform(null), 3500);
  };

  const handleInstantLayoutFormat = (
    kind: 'justify' | 'numbering' | 'headings' | 'table' | 'columns' | 'paperLayout',
    overrideNumbering?: 'ordered' | 'bullet'
  ) => {
    const sourceToFormat =
      aiResult.trim() || inputText.trim() || resolveScopeText(targetScope);
    if (!sourceToFormat) {
      setIsErrorNote(true);
      setStatusNote('يرجى جلب نص من المحرر أو كتابته أولاً لتنسيقه.');
      return;
    }

    if (!inputText.trim()) {
      setInputText(sourceToFormat);
    }

    if (kind === 'headings') {
      setActiveAction('restructure');
      void runAiActionInternal(sourceToFormat, 'restructure', selectedStyle, undefined, targetScope);
      return;
    }
    if (kind === 'table') {
      setActiveAction('create_table');
      void runAiActionInternal(sourceToFormat, 'create_table', selectedStyle, undefined, targetScope);
      return;
    }
    if (kind === 'columns') {
      const colFormatted = formatHtmlWithPaperLayout(sourceToFormat, {
        alignment: 'justify',
        paperSize: normalizedPaper,
        lineSpacing,
        columnCount: 2,
      });
      const colNormalized = stripRandomKashidaAndNormalizeArabic(
        normalizeCanvaImportedHtml(sanitizeAiPrintHtml(colFormatted.html), lineSpacing) ||
          colFormatted.html
      );
      setAiResult(colFormatted.text);
      setAiResultHtml(colNormalized);
      setResultViewMode('preview');
      onLatestEnhancementChange?.(colNormalized);
      setIsErrorNote(false);
      setStatusNote(`تم تنسيق المحتوى بنظام الأعمدة المتوازنة مع ورقة ${normalizedPaper} ✓`);
      return;
    }
    if (kind === 'paperLayout') {
      const layout = suggestPageLayoutForPaper(normalizedPaper, sourceToFormat);
      const normalized = stripRandomKashidaAndNormalizeArabic(
        normalizeCanvaImportedHtml(sanitizeAiPrintHtml(layout.html), lineSpacing) || layout.html
      );
      setAiResult(layout.text);
      setAiResultHtml(normalized);
      setResultViewMode('preview');
      onLatestEnhancementChange?.(normalized);
      setIsErrorNote(false);
      setStatusNote(layout.summaryNote);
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
    setAiResult(stripRandomKashidaAndNormalizeArabic(formatted.text));
    setAiResultHtml(normalized);
    setResultViewMode('preview');
    onLatestEnhancementChange?.(normalized);
    setIsErrorNote(false);
    setStatusNote(
      kind === 'justify'
        ? 'تم ضبط الفقرات ومحاذاة RTL بنجاح ✓'
        : `تم تطبيق ${nextNumStyle === 'ordered' ? 'ترقيم البنود (1، 2، 3)' : 'التعداد النقطي'} بنجاح ✓`
    );
  };

  const handleImportOrPasteEnhancement = async (applyMode?: WordAiApplyMode) => {
    const activePlatformCfg = getExternalAiPlatformConfig(activeExternalPlatform);
    const resolvedMode: WordAiApplyMode =
      applyMode ?? (hasActiveSelectionOrParagraph ? 'replace' : 'insert');

    let textToApply = externalResultHtml.trim() || externalResultInput.trim();
    let isHtmlContent = Boolean(externalResultHtml.trim());
    if (!textToApply && activeTab !== 'external') {
      if (aiResultHtml.trim()) {
        textToApply = aiResultHtml.trim();
        isHtmlContent = true;
      } else if (draftResultHtml.trim()) {
        textToApply = draftResultHtml.trim();
        isHtmlContent = true;
      } else {
        textToApply = aiResult.trim() || draftResult.trim();
      }
    }

    if (!textToApply) {
      const { html: clipHtml, text: clipText } = await readClipboardRichOrPlain();
      const candidateRaw = clipHtml || clipText;
      if (candidateRaw && !isPreparedExternalPromptWrapper(clipText || candidateRaw)) {
        if (clipHtml) {
          const normalizedHtml = normalizeCanvaImportedHtml(clipHtml, lineSpacing);
          if (normalizedHtml) {
            setExternalResultHtml(normalizedHtml);
            textToApply = normalizedHtml;
            isHtmlContent = true;
          }
        }
        if (clipText) {
          setExternalResultInput(clipText);
          if (!textToApply) {
            textToApply = clipText;
          }
        }
      }
    }

    if (!textToApply) {
      if (aiResultHtml.trim()) {
        textToApply = aiResultHtml.trim();
        isHtmlContent = true;
      } else if (draftResultHtml.trim()) {
        textToApply = draftResultHtml.trim();
        isHtmlContent = true;
      } else {
        textToApply = aiResult.trim() || draftResult.trim();
      }
    }

    if (!textToApply) {
      setActiveTab('external');
      setIsCollapsed(false);
      setImportFeedback(`الصق النتيجة المحسنة في المربع أدناه أو شغّل «معالجة وتحسين النص الآن» ثم انقر «تطبيق مباشر».`);
      return;
    }

    const finalIsHtml = isHtmlContent || /<\s*(?:p|h[1-6]|ol|ul|table|div)\b/i.test(textToApply);
    const cleanedApply = stripRandomKashidaAndNormalizeArabic(textToApply);
    const payloadToApply = finalIsHtml ? normalizeCanvaImportedHtml(cleanedApply, lineSpacing) || cleanedApply : cleanedApply;
    const snap = fetchScopeSnapshot(targetScope);
    const targetIdx = snap.pageIndex >= 0 ? snap.pageIndex : scopedPageIndexRef.current;
    onApplyText(payloadToApply, resolvedMode, finalIsHtml, targetIdx);
    setIsErrorNote(false);
    const doneMsg =
      resolvedMode === 'replaceDocument'
        ? `تم تطبيق تنسيق ${activePlatformCfg.name} على كل المستند بنجاح ✓`
        : resolvedMode === 'replacePage'
        ? `تم تطبيق تنسيق ${activePlatformCfg.name} على الصفحة ${targetIdx + 1} بنجاح ✓`
        : resolvedMode === 'replaceParagraph'
        ? `تم استبدال الفقرة النشطة بتنسيق ${activePlatformCfg.name} مع حفظ نقطة التراجع ✓`
        : resolvedMode === 'replace'
        ? `تم استبدال التحديد بتنسيق ${activePlatformCfg.name} مع الحفاظ على RTL والترقيم ✓`
        : resolvedMode === 'newPage'
        ? `تمت إضافة نتيجة ${activePlatformCfg.name} في صفحة جديدة ✓`
        : `تم إدراج تنسيق ${activePlatformCfg.name} مباشرة عند المؤشر ✓`;
    setImportFeedback(doneMsg);
    setStatusNote(doneMsg);
    onSyncExternalStatus?.(doneMsg);
    setTimeout(() => setImportFeedback(''), 3200);
  };

  const handleCopy = (text: string) => {
    navigator.clipboard?.writeText(text).catch(() => {});
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  const handleApply = (text: string, mode: WordAiApplyMode, isHtml: boolean = false) => {
    if (!text.trim()) return;
    const snap = fetchScopeSnapshot(targetScope);
    const targetIdx = snap.pageIndex >= 0 ? snap.pageIndex : scopedPageIndexRef.current;
    const cleaned = stripRandomKashidaAndNormalizeArabic(text);
    const normalizedPayload = isHtml ? normalizeCanvaImportedHtml(cleaned, lineSpacing) || cleaned : cleaned;
    onApplyText(normalizedPayload, mode, isHtml, targetIdx);
    setAppliedMode(mode);
    setIsErrorNote(false);
    setStatusNote(
      mode === 'replaceDocument'
        ? '✓ تم التطبيق على كل المستند مع إعادة توزيع الصفحات وحفظ نقطة التراجع.'
        : mode === 'replacePage'
        ? `✓ تم التطبيق على الصفحة الحالية (صفحة ${targetIdx + 1}) وتحديث تدفق الصفحات.`
        : mode === 'replaceParagraph'
        ? '✓ تم استبدال الفقرة النشطة مباشرة مع الحفاظ على RTL والترقيم.'
        : mode === 'replace'
        ? '✓ تم استبدال التحديد مباشرة مع الحفاظ على التنسيق واتجاه RTL.'
        : '✓ تم الإدراج عند موضع المؤشر مع تحديث الترقيم والمسطرة.'
    );
    setTimeout(() => {
      setAppliedMode(null);
    }, 2200);
  };

  const refreshFromDocument = () => {
    const snap = fetchScopeSnapshot(targetScope);
    scopedPageIndexRef.current = snap.pageIndex;
    const fetched = snap.text;
    if (fetched) {
      setInputText(fetched);
      setIsErrorNote(false);
      const wc = fetched.split(/\s+/).filter(Boolean).length;
      setStatusNote(
        targetScope === 'paragraph'
          ? `تم جلب «الفقرة المحددة» من حاوية المحرر (${wc} كلمة) ✓`
          : targetScope === 'selection'
          ? `تم جلب «النص المحدد» من حاوية المحرر (${wc} كلمة) ✓`
          : targetScope === 'page'
          ? `تم جلب «الصفحة الحالية» (${snap.pageIndex + 1}/${snap.totalPages} — ${wc} كلمة) ✓`
          : `تم جلب «كل المستند» (${snap.totalPages} صفحة — ${wc} كلمة) ✓`
      );
    } else if (activePageText.trim()) {
      setInputText(activePageText.trim());
      setIsErrorNote(false);
      setStatusNote(`تم جلب محتوى الصفحة النشطة (${activePageText.trim().split(/\s+/).filter(Boolean).length} كلمة) ✓`);
    } else if (documentText) {
      setInputText(documentText.slice(0, 36000).trim());
      setIsErrorNote(false);
      setStatusNote(`تم جلب نص المستند النشط (${documentText.split(/\s+/).filter(Boolean).length} كلمة) ✓`);
    }
  };

  const handlePanelMouseDown = (e: React.MouseEvent) => {
    const target = e.target as HTMLElement;
    if (!target.closest('textarea, input, select, [contenteditable="true"]')) {
      e.preventDefault();
    }
  };

  return (
    <aside
      dir="rtl"
      data-word-ai-docked-panel="true"
      onMouseDown={handlePanelMouseDown}
      className={`no-print shrink-0 flex flex-col z-30 transition-all duration-150 select-none ${
        isDark
          ? 'bg-slate-900 border-slate-700 text-slate-100'
          : 'bg-white border-slate-300 text-slate-900'
      } ${
        isCollapsed
          ? 'w-full lg:w-[270px] border-b lg:border-b-0 lg:border-r shadow-md'
          : isExpandedSize
          ? 'w-full h-[64dvh] lg:h-full lg:w-[500px] xl:w-[540px] border-b lg:border-b-0 lg:border-r shadow-xl'
          : 'w-full h-[43dvh] min-h-[290px] max-h-[440px] lg:max-h-none lg:h-full lg:w-[390px] xl:w-[425px] border-b lg:border-b-0 lg:border-r shadow-xl'
      }`}
    >
      {/* Docked Panel Header: Single-Row 1.0cm Scrollable Top Edge */}
      <div
        dir="rtl"
        style={{
          height: STUDIO_SINGLE_ROW_HEIGHT_CSS,
          minHeight: STUDIO_SINGLE_ROW_HEIGHT_CSS,
          maxHeight: STUDIO_SINGLE_ROW_HEIGHT_CSS,
        }}
        className="flex flex-row flex-nowrap items-center justify-between px-2 bg-gradient-to-l from-blue-700 via-indigo-700 to-purple-800 text-white shrink-0 gap-1.5 overflow-hidden"
      >
        <div className="flex flex-row flex-nowrap items-center gap-1.5 min-w-0 overflow-x-auto scrollbar-none whitespace-nowrap touch-pan-x flex-1">
          <div className="w-6 h-6 rounded-lg bg-white/20 flex items-center justify-center shrink-0">
            <Sparkles className="w-3.5 h-3.5 text-amber-300" />
          </div>
          <h2 className="text-[11px] font-extrabold whitespace-nowrap shrink-0">مساعد تحسين المستند</h2>
          <span className="inline-flex items-center gap-1 text-[9.5px] bg-emerald-400/20 text-emerald-100 border border-emerald-300/40 px-1.5 py-0.2 rounded-full font-bold shrink-0 whitespace-nowrap">
            <span className="w-1.5 h-1.5 rounded-full bg-emerald-300" />
            جاهز
          </span>
        </div>

        <div className="flex items-center gap-1 shrink-0">
          {onUndo && (
            <button
              type="button"
              onClick={onUndo}
              disabled={!canUndo}
              className="h-[26px] px-1.5 rounded-md bg-white/15 hover:bg-white/25 disabled:opacity-40 text-white text-[10px] font-bold flex items-center gap-0.5 cursor-pointer disabled:cursor-not-allowed transition whitespace-nowrap"
              title="تراجع فوري عن آخر تعديل (Ctrl + Z)"
            >
              <RotateCcw className="w-3 h-3" />
              <span>تراجع</span>
            </button>
          )}
          <button
            type="button"
            onClick={() => setIsCollapsed((prev) => !prev)}
            className="h-[26px] px-1.5 rounded-md bg-white/15 hover:bg-white/25 text-white text-[10px] font-bold flex items-center gap-0.5 cursor-pointer transition whitespace-nowrap"
            title={isCollapsed ? 'توسيع لوحة الذكاء الاصطناعي' : 'طي اللوحة لإتاحة كامل المساحة للصفحة'}
          >
            {isCollapsed ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronUp className="w-3.5 h-3.5" />}
            <span>{isCollapsed ? 'توسيع' : 'طي'}</span>
          </button>

          {!isCollapsed && (
            <button
              type="button"
              onClick={() => setIsExpandedSize((prev) => !prev)}
              className="h-[26px] w-[26px] flex items-center justify-center rounded-md hover:bg-white/20 text-white cursor-pointer transition"
              title={isExpandedSize ? 'حجم قياسي مدمج' : 'توسيع مساحة اللوحة الجانبية'}
            >
              {isExpandedSize ? <Minimize2 className="w-3.5 h-3.5" /> : <Maximize2 className="w-3.5 h-3.5" />}
            </button>
          )}

          <button
            type="button"
            onClick={onClose}
            className="h-[26px] w-[26px] flex items-center justify-center rounded-md hover:bg-rose-500/80 text-white cursor-pointer transition"
            title="إغلاق لوحة المساعد"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      </div>

      {/* Collapsed Quick Bar Mode (Single-Row RTL scrollable strip) */}
      {isCollapsed ? (
        <div
          dir="rtl"
          className="p-2 flex flex-row flex-nowrap items-center whitespace-nowrap overflow-x-auto gap-1.5 bg-slate-50/90 dark:bg-slate-900 scrollbar-none"
        >
          <button
            type="button"
            onClick={() => void handleRunAiAction('enhance_text', 'formal')}
            className="h-[28px] px-2.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition"
          >
            <Wand2 className="w-3 h-3 shrink-0" />
            <span>تحسين النص</span>
          </button>
          <button
            type="button"
            onClick={() => void handleRunAiAction('format_paragraphs', 'formal')}
            className="h-[28px] px-2.5 rounded-lg bg-cyan-600 hover:bg-cyan-700 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition"
          >
            <LayoutList className="w-3 h-3 shrink-0" />
            <span>تحسين وتنسيق الفقرات</span>
          </button>
          <button
            type="button"
            onClick={() => void handleRunAiAction('rewrite', 'legal')}
            className="h-[28px] px-2.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition"
          >
            <Scale className="w-3 h-3 shrink-0" />
            <span>صياغة قانونية</span>
          </button>
          <button
            type="button"
            onClick={() => void handleRunAiAction('create_table', 'formal')}
            className="h-[28px] px-2.5 rounded-lg bg-teal-600 hover:bg-teal-700 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition"
          >
            <Table2 className="w-3 h-3 shrink-0" />
            <span>إنشاء/تنسيق جدول</span>
          </button>
          <button
            type="button"
            onClick={() => void handleRunAiAction('proofread', 'formal')}
            className="h-[28px] px-2.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition"
          >
            <SpellCheck className="w-3 h-3 shrink-0" />
            <span>تدقيق لغوي</span>
          </button>

          <div className="w-px h-5 bg-slate-300 dark:bg-slate-700 mx-0.5 shrink-0" />

          {EXTERNAL_AI_PLATFORMS.map((platformCfg) => {
            const isPlatOpen = Boolean(
              openPlatformStudios
                ? openPlatformStudios[platformCfg.id]
                : isPlatformMiniWindowOpen && platformMiniWindowId === platformCfg.id
            );
            const isCopiedPlat = copiedPlatform === platformCfg.id;
            return (
              <div key={platformCfg.id} className="flex items-center gap-1 shrink-0">
                <button
                  type="button"
                  onClick={() => handleOpenExternalPlatform(platformCfg.id)}
                  className={`h-[28px] px-2.5 rounded-lg text-[10.5px] font-bold border flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition ${
                    platformCfg.stripBtnClass
                  } ${isPlatOpen ? platformCfg.stripActiveClass : ''}`}
                  title={`فتح استديو ${platformCfg.name} المستقل (${platformCfg.roleLabel})`}
                >
                  <span>{platformCfg.badgeDot}</span>
                  <span>{isCopiedPlat ? 'نُسخ ✓' : platformCfg.name}</span>
                </button>
                {isPlatOpen && (
                  <button
                    type="button"
                    onClick={() => onClosePlatformMiniWindow?.(platformCfg.id)}
                    className="h-[28px] px-2 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-[10px] font-extrabold flex items-center gap-0.5 cursor-pointer shrink-0 whitespace-nowrap transition"
                    title={`إغلاق استديو ${platformCfg.name} فقط`}
                  >
                    <X className="w-3 h-3" />
                    <span>إغلاق</span>
                  </button>
                )}
              </div>
            );
          })}

          <button
            type="button"
            onClick={() => void handleImportOrPasteEnhancement()}
            className="h-[28px] px-2.5 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition"
          >
            <ClipboardPaste className="w-3 h-3 shrink-0" />
            <span>استيراد/لصق التحسين</span>
          </button>
        </div>
      ) : (
        <>
          {/* Quick External Platforms Single-Row Strip */}
          <div
            dir="rtl"
            className="px-2.5 py-1.5 bg-slate-50 dark:bg-slate-800/70 border-b border-slate-200 dark:border-slate-800 flex flex-row flex-nowrap items-center whitespace-nowrap overflow-x-auto gap-1.5 scrollbar-none shrink-0"
          >
            <span className="text-[10px] font-bold text-slate-500 dark:text-slate-400 shrink-0 whitespace-nowrap">
              الاستديوهات:
            </span>
            {EXTERNAL_AI_PLATFORMS.map((platformCfg) => {
              const isCopiedPlat = copiedPlatform === platformCfg.id;
              const isPlatWindowOpen = Boolean(
                openPlatformStudios
                  ? openPlatformStudios[platformCfg.id]
                  : isPlatformMiniWindowOpen && platformMiniWindowId === platformCfg.id
              );
              return (
                <div key={platformCfg.id} className="flex items-center gap-1 shrink-0">
                  <button
                    type="button"
                    onClick={() => handleOpenExternalPlatform(platformCfg.id)}
                    className={`h-[26px] px-2.5 rounded-md border text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition ${
                      platformCfg.stripBtnClass
                    } ${isPlatWindowOpen ? platformCfg.stripActiveClass : ''}`}
                    title={`فتح استديو ${platformCfg.name} المستقل (${platformCfg.roleLabel})`}
                  >
                    <span>{platformCfg.badgeDot}</span>
                    <span>{isCopiedPlat ? 'مفتوح ✓' : platformCfg.name}</span>
                    <AppWindow className="w-2.5 h-2.5 shrink-0" />
                  </button>

                  {/* زر إغلاق مستقل لكل استديو */}
                  {isPlatWindowOpen && (
                    <button
                      type="button"
                      onClick={() => {
                        onClosePlatformMiniWindow?.(platformCfg.id);
                        const closeMsg = `تم إغلاق نافذة استديو ${platformCfg.name} فقط ❌`;
                        setStatusNote(closeMsg);
                        onSyncExternalStatus?.(closeMsg);
                      }}
                      className="h-[26px] px-2 rounded-md bg-rose-600 hover:bg-rose-700 text-white text-[10px] font-extrabold flex items-center gap-0.5 cursor-pointer shrink-0 whitespace-nowrap transition shadow-2xs border border-rose-400"
                      title={`إغلاق استديو ${platformCfg.name} فقط ❌`}
                    >
                      <X className="w-2.5 h-2.5 stroke-[2.5]" />
                      <span>إغلاق {platformCfg.name} ❌</span>
                    </button>
                  )}
                </div>
              );
            })}

            <button
              type="button"
              onClick={() => void handleImportOrPasteEnhancement()}
              className="h-[26px] px-2.5 rounded-md bg-amber-600 hover:bg-amber-700 text-white text-[10.5px] font-extrabold flex items-center gap-1 shrink-0 whitespace-nowrap cursor-pointer transition shadow-2xs"
              title="استيراد النتيجة المحسنة وإدراجها عند المؤشر أو استبدال الفقرة المحددة"
            >
              <ClipboardPaste className="w-3 h-3 shrink-0" />
              <span>استيراد/لصق التحسين</span>
            </button>
          </div>

          {/* Docked Panel Tabs (Single-Row RTL) */}
          <div
            dir="rtl"
            className="flex flex-row flex-nowrap items-center whitespace-nowrap overflow-x-auto border-b border-slate-200 dark:border-slate-800 bg-slate-100/80 dark:bg-slate-800/50 px-2 shrink-0 gap-1 scrollbar-none"
          >
            <button
              type="button"
              onClick={() => setActiveTab('rewrite')}
              className={`flex items-center gap-1 py-2 px-2.5 text-[11px] font-bold border-b-2 transition cursor-pointer shrink-0 whitespace-nowrap ${
                activeTab === 'rewrite'
                  ? 'border-blue-600 text-blue-600 dark:text-blue-400 bg-white dark:bg-slate-900 rounded-t-md'
                  : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900'
              }`}
            >
              <Wand2 className="w-3.5 h-3.5 text-blue-500 shrink-0" />
              <span>تحسين وصياغة</span>
            </button>

            <button
              type="button"
              onClick={() => setActiveTab('draft')}
              className={`flex items-center gap-1 py-2 px-2.5 text-[11px] font-bold border-b-2 transition cursor-pointer shrink-0 whitespace-nowrap ${
                activeTab === 'draft'
                  ? 'border-indigo-600 text-indigo-600 dark:text-indigo-400 bg-white dark:bg-slate-900 rounded-t-md'
                  : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900'
              }`}
            >
              <FileText className="w-3.5 h-3.5 text-indigo-500 shrink-0" />
              <span>توليد</span>
            </button>

            <button
              type="button"
              onClick={() => setActiveTab('chat')}
              className={`flex items-center gap-1 py-2 px-2.5 text-[11px] font-bold border-b-2 transition cursor-pointer shrink-0 whitespace-nowrap ${
                activeTab === 'chat'
                  ? 'border-purple-600 text-purple-600 dark:text-purple-400 bg-white dark:bg-slate-900 rounded-t-md'
                  : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900'
              }`}
            >
              <Sparkles className="w-3.5 h-3.5 text-purple-500 shrink-0" />
              <span>محادثة</span>
            </button>

            <button
              type="button"
              onClick={() => {
                setActiveTab('extract');
                if (!extractResult) void handleRunExtract();
              }}
              className={`flex items-center gap-1 py-2 px-2.5 text-[11px] font-bold border-b-2 transition cursor-pointer shrink-0 whitespace-nowrap ${
                activeTab === 'extract'
                  ? 'border-emerald-600 text-emerald-600 dark:text-emerald-400 bg-white dark:bg-slate-900 rounded-t-md'
                  : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900'
              }`}
            >
              <Coins className="w-3.5 h-3.5 text-emerald-500 shrink-0" />
              <span>استخراج</span>
            </button>

            <button
              type="button"
              onClick={() => setActiveTab('external')}
              className={`flex items-center gap-1 py-2 px-2.5 text-[11px] font-bold border-b-2 transition cursor-pointer shrink-0 whitespace-nowrap ${
                activeTab === 'external'
                  ? 'border-amber-600 text-amber-600 dark:text-amber-400 bg-white dark:bg-slate-900 rounded-t-md'
                  : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900'
              }`}
            >
              <Globe className="w-3.5 h-3.5 text-amber-500 shrink-0" />
              <span>المنصات واللصق</span>
            </button>
          </div>

          {/* Panel Scrollable Body */}
          <div className="flex-1 overflow-y-auto p-2.5 sm:p-3 space-y-3 min-h-0">
            {statusNote && (
              <div
                className={`px-2.5 py-1.5 rounded-lg border text-[11px] font-bold flex items-center justify-between gap-2 ${
                  isErrorNote
                    ? 'bg-rose-50 dark:bg-rose-950/40 border-rose-200 dark:border-rose-800 text-rose-800 dark:text-rose-200'
                    : 'bg-emerald-50 dark:bg-emerald-950/40 border-emerald-200 dark:border-emerald-800 text-emerald-800 dark:text-emerald-200'
                }`}
              >
                <span className="flex items-center gap-1.5 min-w-0">
                  {isErrorNote && <AlertCircle className="w-3.5 h-3.5 shrink-0 text-rose-600" />}
                  <span className="break-words">{statusNote}</span>
                </span>
                <button
                  type="button"
                  onClick={() => {
                    setStatusNote('');
                    setIsErrorNote(false);
                  }}
                  className={`${isErrorNote ? 'text-rose-600 hover:text-rose-800' : 'text-emerald-600 hover:text-emerald-800'} shrink-0 cursor-pointer`}
                >
                  ✕
                </button>
              </div>
            )}

            {/* TAB 1: REWRITE, FREEFORM COMMANDS, PARAGRAPHS, TABLES & LAYOUT */}
            {activeTab === 'rewrite' && (
              <div className="space-y-2.5">
                {/* 1. شريط النطاق والمصدر (الفقرة المحددة / النص المحدد / الصفحة الحالية / كل المستند + جلب) */}
                <div
                  dir="rtl"
                  className="p-2 rounded-xl bg-slate-100/90 dark:bg-slate-800/80 border border-slate-200 dark:border-slate-700 space-y-1.5"
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[11px] font-extrabold text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      1. النطاق والمصدر:
                    </span>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <span className="px-2 py-0.5 rounded-md bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 text-[10px] font-extrabold text-slate-700 dark:text-slate-200 whitespace-nowrap">
                        {inputText.trim() ? inputText.trim().split(/\s+/).filter(Boolean).length : 0} كلمة
                      </span>
                      <button
                        type="button"
                        onClick={refreshFromDocument}
                        className="h-[26px] px-2.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-[10.5px] font-extrabold flex items-center gap-1 cursor-pointer whitespace-nowrap shadow-2xs transition"
                        title="جلب النص مباشرة من حاوية المحرر وفق النطاق المحدد"
                      >
                        <RefreshCw className="w-3 h-3 shrink-0" />
                        <span>جلب</span>
                      </button>
                    </div>
                  </div>
                  <div className="flex flex-row flex-nowrap items-center gap-1.5 overflow-x-auto scrollbar-none pb-0.5 touch-pan-x">
                    {[
                      { id: 'paragraph' as const, label: 'الفقرات المحددة' },
                      { id: 'selection' as const, label: 'النص المحدد' },
                      {
                        id: 'page' as const,
                        label: `الصفحة الحالية (${scopedPageIndexRef.current + 1}/${totalPagesCount})`,
                      },
                      { id: 'document' as const, label: 'كل المستند' },
                    ].map((scopeOpt) => (
                      <button
                        key={scopeOpt.id}
                        type="button"
                        onClick={() => handleScopeChange(scopeOpt.id)}
                        className={`h-[28px] px-2.5 rounded-lg text-[10.5px] font-extrabold border transition cursor-pointer shrink-0 whitespace-nowrap ${
                          targetScope === scopeOpt.id
                            ? 'bg-blue-600 text-white border-blue-700 shadow-2xs'
                            : 'bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-200 hover:bg-blue-50 border-slate-300 dark:border-slate-700'
                        }`}
                      >
                        {scopeOpt.label}
                      </button>
                    ))}
                  </div>
                </div>

                {/* 2. شريط أوامر التحسين والتحرير */}
                <div
                  dir="rtl"
                  className="p-2 rounded-xl bg-indigo-50/70 dark:bg-indigo-950/30 border border-indigo-200/80 dark:border-indigo-800/70 space-y-1.5"
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[11px] font-extrabold text-indigo-900 dark:text-indigo-200 whitespace-nowrap">
                      2. أوامر التحسين والتحرير:
                    </span>
                    <span className="text-[10px] font-bold text-indigo-600 dark:text-indigo-300 whitespace-nowrap">
                      {targetScope === 'paragraph'
                        ? 'الفقرة النشطة'
                        : targetScope === 'selection'
                        ? 'النص المحدد'
                        : targetScope === 'page'
                        ? `صفحة ${scopedPageIndexRef.current + 1}`
                        : 'كل المستند'}
                    </span>
                  </div>

                  <div className="flex flex-row flex-wrap sm:flex-nowrap items-center gap-1.5 overflow-x-auto scrollbar-none pb-0.5">
                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => {
                        setActiveAction('rewrite');
                        void handleRunAiAction('rewrite', selectedStyle);
                      }}
                      className={`h-[29px] px-2.5 rounded-lg text-[11px] font-extrabold border flex items-center gap-1.5 transition cursor-pointer shrink-0 whitespace-nowrap disabled:opacity-50 ${
                        activeAction === 'rewrite'
                          ? 'bg-blue-600 text-white border-blue-700 shadow-2xs'
                          : 'bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-blue-50'
                      }`}
                    >
                      <Scale className="w-3.5 h-3.5 shrink-0" />
                      <span>إعادة الصياغة</span>
                    </button>

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => {
                        setActiveAction('proofread');
                        void handleRunAiAction('proofread', selectedStyle);
                      }}
                      className={`h-[29px] px-2.5 rounded-lg text-[11px] font-extrabold border flex items-center gap-1.5 transition cursor-pointer shrink-0 whitespace-nowrap disabled:opacity-50 ${
                        activeAction === 'proofread'
                          ? 'bg-emerald-600 text-white border-emerald-700 shadow-2xs'
                          : 'bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-emerald-50'
                      }`}
                    >
                      <SpellCheck className="w-3.5 h-3.5 shrink-0" />
                      <span>التدقيق اللغوي والقانوني</span>
                    </button>

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => {
                        setActiveAction('summarize');
                        void handleRunAiAction('summarize', selectedStyle);
                      }}
                      className={`h-[29px] px-2.5 rounded-lg text-[11px] font-extrabold border flex items-center gap-1.5 transition cursor-pointer shrink-0 whitespace-nowrap disabled:opacity-50 ${
                        activeAction === 'summarize'
                          ? 'bg-purple-600 text-white border-purple-700 shadow-2xs'
                          : 'bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-purple-50'
                      }`}
                    >
                      <FileText className="w-3.5 h-3.5 shrink-0" />
                      <span>التلخيص</span>
                    </button>

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => {
                        setActiveAction('expand');
                        void handleRunAiAction('expand', selectedStyle);
                      }}
                      className={`h-[29px] px-2.5 rounded-lg text-[11px] font-extrabold border flex items-center gap-1.5 transition cursor-pointer shrink-0 whitespace-nowrap disabled:opacity-50 ${
                        activeAction === 'expand'
                          ? 'bg-teal-600 text-white border-teal-700 shadow-2xs'
                          : 'bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-teal-50'
                      }`}
                    >
                      <Expand className="w-3.5 h-3.5 shrink-0" />
                      <span>التوسيع</span>
                    </button>

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => {
                        setActiveAction('correct_numbers');
                        void handleRunAiAction('correct_numbers', selectedStyle);
                      }}
                      className={`h-[29px] px-2.5 rounded-lg text-[11px] font-extrabold border flex items-center gap-1.5 transition cursor-pointer shrink-0 whitespace-nowrap disabled:opacity-50 ${
                        activeAction === 'correct_numbers'
                          ? 'bg-amber-600 text-white border-amber-700 shadow-2xs'
                          : 'bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-amber-50'
                      }`}
                    >
                      <Hash className="w-3.5 h-3.5 shrink-0" />
                      <span>تصحيح الأرقام والمبالغ</span>
                    </button>

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => {
                        setActiveAction('enhance_text');
                        void handleRunAiAction('enhance_text', selectedStyle);
                      }}
                      className={`h-[29px] px-2.5 rounded-lg text-[11px] font-bold border flex items-center gap-1.5 transition cursor-pointer shrink-0 whitespace-nowrap disabled:opacity-50 ${
                        activeAction === 'enhance_text'
                          ? 'bg-indigo-600 text-white border-indigo-700 shadow-2xs'
                          : 'bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-indigo-50'
                      }`}
                    >
                      <Wand2 className="w-3.5 h-3.5 shrink-0" />
                      <span>تحسين الأسلوب</span>
                    </button>

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => {
                        setActiveAction('tashkeel');
                        void handleRunAiAction('tashkeel', selectedStyle);
                      }}
                      className={`h-[29px] px-2.5 rounded-lg text-[11px] font-bold border transition cursor-pointer shrink-0 whitespace-nowrap disabled:opacity-50 ${
                        activeAction === 'tashkeel'
                          ? 'bg-amber-600 text-white border-amber-700 shadow-2xs'
                          : 'bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-amber-50'
                      }`}
                    >
                      <span>🔤 تشكيل</span>
                    </button>

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => {
                        setActiveAction('clean_spaces');
                        void handleRunAiAction('clean_spaces', selectedStyle);
                      }}
                      className={`h-[29px] px-2.5 rounded-lg text-[11px] font-bold border flex items-center gap-1 transition cursor-pointer shrink-0 whitespace-nowrap disabled:opacity-50 ${
                        activeAction === 'clean_spaces'
                          ? 'bg-emerald-700 text-white border-emerald-800 shadow-2xs'
                          : 'bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-emerald-50'
                      }`}
                    >
                      <Eraser className="w-3 h-3 shrink-0" />
                      <span>تنظيف المسافات</span>
                    </button>
                  </div>

                  {/* Style Selector */}
                  <div className="flex items-center gap-1 overflow-x-auto scrollbar-none pt-0.5">
                    <span className="text-[10px] font-bold text-slate-600 dark:text-slate-300 shrink-0">الأسلوب:</span>
                    {[
                      { id: 'legal' as const, label: 'قضائي وقانوني' },
                      { id: 'formal' as const, label: 'رسمي وإداري' },
                      { id: 'eloquent' as const, label: 'فصيح وبليغ' },
                      { id: 'simplified' as const, label: 'مبسط وواضح' },
                      { id: 'concise' as const, label: 'مكثف ومختصر' },
                    ].map((st) => (
                      <button
                        key={st.id}
                        type="button"
                        onClick={() => {
                          setSelectedStyle(st.id);
                          setActiveAction('rewrite');
                        }}
                        className={`px-2 py-0.5 rounded-md text-[10px] font-bold border transition cursor-pointer shrink-0 whitespace-nowrap ${
                          selectedStyle === st.id
                            ? 'bg-blue-600 text-white border-blue-700'
                            : 'bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 border-slate-200 dark:border-slate-700 hover:bg-slate-50'
                        }`}
                      >
                        {st.label}
                      </button>
                    ))}
                  </div>
                </div>

                {/* 3. شريط التنسيق والتصميم وتخطيط الصفحة */}
                <div
                  dir="rtl"
                  className="p-2 rounded-xl bg-cyan-50/70 dark:bg-cyan-950/25 border border-cyan-200 dark:border-cyan-800/70 space-y-1.5"
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[11px] font-extrabold text-cyan-900 dark:text-cyan-200 whitespace-nowrap">
                      3. التنسيق والتصميم وتخطيط الصفحة ({normalizedPaper}):
                    </span>
                  </div>
                  <div className="flex flex-row flex-wrap sm:flex-nowrap items-center gap-1.5 overflow-x-auto scrollbar-none pb-0.5">
                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => handleInstantLayoutFormat('justify')}
                      className="h-[29px] px-2.5 rounded-lg text-[11px] font-bold border bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-cyan-100 flex items-center gap-1.5 cursor-pointer shrink-0 whitespace-nowrap transition"
                    >
                      <AlignJustify className="w-3.5 h-3.5 text-cyan-600 shrink-0" />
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
                      className="h-[29px] px-2.5 rounded-lg text-[11px] font-bold border bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-cyan-100 flex items-center gap-1.5 cursor-pointer shrink-0 whitespace-nowrap transition"
                    >
                      <ListOrdered className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                      <span>ترقيم البنود والنقاط</span>
                    </button>

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => handleInstantLayoutFormat('headings')}
                      className={`h-[29px] px-2.5 rounded-lg text-[11px] font-bold border flex items-center gap-1.5 transition cursor-pointer shrink-0 whitespace-nowrap ${
                        activeAction === 'restructure'
                          ? 'bg-cyan-700 text-white border-cyan-800'
                          : 'bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-cyan-100'
                      }`}
                    >
                      <Heading2 className="w-3.5 h-3.5 shrink-0" />
                      <span>هيكلة العناوين</span>
                    </button>

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => handleInstantLayoutFormat('table')}
                      className={`h-[29px] px-2.5 rounded-lg text-[11px] font-bold border flex items-center gap-1.5 transition cursor-pointer shrink-0 whitespace-nowrap ${
                        activeAction === 'create_table'
                          ? 'bg-teal-700 text-white border-teal-800'
                          : 'bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-teal-50'
                      }`}
                    >
                      <Table2 className="w-3.5 h-3.5 shrink-0" />
                      <span>تنسيق الجداول والقوائم</span>
                    </button>

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => handleInstantLayoutFormat('columns')}
                      className="h-[29px] px-2.5 rounded-lg text-[11px] font-bold border bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-cyan-50 flex items-center gap-1.5 cursor-pointer shrink-0 whitespace-nowrap transition"
                    >
                      <Columns2 className="w-3.5 h-3.5 text-cyan-600 shrink-0" />
                      <span>الأعمدة المتناسقة</span>
                    </button>

                    <button
                      type="button"
                      disabled={isProcessing}
                      onClick={() => handleInstantLayoutFormat('paperLayout')}
                      className="h-[29px] px-2.5 rounded-lg text-[11px] font-bold border bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300 dark:border-slate-700 hover:bg-purple-50 flex items-center gap-1.5 cursor-pointer shrink-0 whitespace-nowrap transition"
                    >
                      <LayoutTemplate className="w-3.5 h-3.5 text-purple-600 shrink-0" />
                      <span>تخطيط الصفحة ({normalizedPaper})</span>
                    </button>
                  </div>
                </div>

                {/* Freeform Command Input */}
                <div className="p-2 rounded-xl bg-slate-50/90 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-700 flex items-center gap-1.5">
                  <input
                    type="text"
                    value={freeformCommand}
                    onChange={(e) => setFreeformCommand(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && !e.shiftKey) {
                        e.preventDefault();
                        void handleRunFreeformCommand();
                      }
                    }}
                    placeholder="أمر حر للمساعد: مثلاً اختصر الفقرة مع إبقاء المبالغ والتواريخ..."
                    className="flex-1 min-w-0 px-2.5 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-sans text-slate-900 dark:text-slate-100 focus:ring-2 focus:ring-indigo-500 focus:outline-none select-text"
                  />
                  <button
                    type="button"
                    onClick={() => void handleRunFreeformCommand()}
                    disabled={isProcessing || !freeformCommand.trim()}
                    className="px-3 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-[11px] font-extrabold flex items-center gap-1 cursor-pointer disabled:opacity-50 shrink-0 transition"
                  >
                    <Send className="w-3 h-3 rotate-180" />
                    <span>تنفيذ</span>
                  </button>
                </div>

                {/* Source Text */}
                <AutoExpandTextarea
                  value={inputText}
                  onChange={(e) => setInputText(e.target.value)}
                  placeholder="النص المجلوب من حاوية المحرر (اكتب أو اختر النطاق أعلاه ثم انقر «جلب»)..."
                  minHeightPx={isExpandedSize ? 140 : 96}
                  maxHeightPx={isExpandedSize ? 300 : 210}
                  className="w-full p-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-slate-50/80 dark:bg-slate-800/80 text-slate-900 dark:text-slate-100 text-xs sm:text-sm font-sans leading-relaxed focus:ring-2 focus:ring-blue-500 focus:outline-none resize-y select-text overflow-y-auto"
                />

                <div className="space-y-1">
                  <button
                    type="button"
                    onClick={() => void handleRunAiAction(activeAction, selectedStyle)}
                    disabled={isProcessing}
                    className="w-full py-2 px-4 rounded-xl bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-700 hover:to-indigo-700 text-white font-extrabold text-xs shadow-sm transition flex items-center justify-center gap-2 cursor-pointer disabled:opacity-60"
                  >
                    {isProcessing ? (
                      <>
                        <Loader2 className="w-4 h-4 animate-spin text-amber-300" />
                        <span>
                          {chunkProgress
                            ? `جاري المعالجة الذكية (${chunkProgress.completedChunks}/${chunkProgress.totalChunks} — ${chunkProgress.percent}%)...`
                            : 'جاري تنفيذ الأمر والمعالجة...'}
                        </span>
                      </>
                    ) : (
                      <>
                        <Sparkles className="w-4 h-4 text-amber-300" />
                        <span>معالجة وتحسين النص الآن</span>
                      </>
                    )}
                  </button>

                  {isProcessing && chunkProgress && chunkProgress.totalChunks > 1 && (
                    <div className="w-full h-1.5 bg-slate-200 dark:bg-slate-700 rounded-full overflow-hidden">
                      <div
                        className="h-full bg-emerald-500 transition-all duration-150"
                        style={{ width: `${chunkProgress.percent}%` }}
                      />
                    </div>
                  )}
                </div>

                {(aiResult || aiResultHtml) && (
                  <div className="p-2.5 rounded-xl bg-blue-50/90 dark:bg-blue-950/40 border border-blue-200 dark:border-blue-900/60 space-y-2">
                    <div className="flex items-center justify-between gap-2 pb-1 border-b border-blue-200/60 dark:border-blue-900/60">
                      <span className="font-extrabold text-[11px] text-blue-900 dark:text-blue-300 flex items-center gap-1 truncate">
                        <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                        <span>النتيجة / منطقة النقل المباشر للمحرر:</span>
                      </span>
                      <div className="flex items-center gap-1.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => setResultViewMode((m) => (m === 'preview' ? 'raw' : 'preview'))}
                          className="px-2 py-0.5 rounded-md bg-white dark:bg-slate-800 border border-blue-300 dark:border-blue-700 text-[10px] font-bold text-blue-700 dark:text-blue-300 flex items-center gap-1 cursor-pointer whitespace-nowrap"
                        >
                          {resultViewMode === 'preview' ? (
                            <>
                              <Edit3 className="w-3 h-3" />
                              <span>تعديل النص</span>
                            </>
                          ) : (
                            <>
                              <Eye className="w-3 h-3" />
                              <span>معاينة منسقة</span>
                            </>
                          )}
                        </button>
                        <button
                          type="button"
                          onClick={() => handleCopy(aiResult)}
                          className="text-[10.5px] font-bold text-blue-700 dark:text-blue-300 hover:underline flex items-center gap-1 cursor-pointer whitespace-nowrap"
                        >
                          {copied ? <Check className="w-3 h-3 text-emerald-600" /> : <Copy className="w-3 h-3" />}
                          <span>{copied ? 'تم النسخ ✓' : 'نسخ'}</span>
                        </button>
                      </div>
                    </div>

                    {resultViewMode === 'preview' && aiResultHtml ? (
                      <div
                        dir="rtl"
                        className="w-full p-3 bg-white dark:bg-slate-900 rounded-lg border border-blue-200 dark:border-blue-900 text-slate-900 dark:text-slate-100 text-xs sm:text-sm font-sans leading-relaxed max-h-[320px] overflow-y-auto select-text [&_h2]:text-sm [&_h2]:sm:text-base [&_h2]:font-extrabold [&_h2]:mb-2 [&_h3]:text-xs [&_h3]:sm:text-sm [&_h3]:font-bold [&_h3]:mb-1.5 [&_p]:mb-2 [&_ol]:list-decimal [&_ol]:pr-5 [&_ol]:mb-2 [&_ul]:list-disc [&_ul]:pr-5 [&_ul]:mb-2 [&_table]:w-full [&_table]:border-collapse [&_table]:my-2 [&_th]:border [&_th]:border-slate-500 [&_th]:bg-slate-100 [&_th]:dark:bg-slate-800 [&_th]:px-2 [&_th]:py-1 [&_td]:border [&_td]:border-slate-400 [&_td]:px-2 [&_td]:py-1"
                        dangerouslySetInnerHTML={{ __html: sanitizeAiPrintHtml(aiResultHtml) }}
                      />
                    ) : (
                      <AutoExpandTextarea
                        value={aiResult}
                        onChange={(e) => {
                          const nextVal = e.target.value;
                          setAiResult(nextVal);
                          setAiResultHtml(plainTextToPrintHtml(nextVal, lineSpacing));
                        }}
                        minHeightPx={isExpandedSize ? 180 : 120}
                        maxHeightPx={isExpandedSize ? 380 : 260}
                        className="w-full p-2.5 bg-white dark:bg-slate-900 rounded-lg border border-blue-200 dark:border-blue-900 text-slate-900 dark:text-slate-100 text-xs sm:text-sm font-sans leading-relaxed focus:ring-2 focus:ring-blue-500 focus:outline-none resize-y select-text overflow-y-auto"
                      />
                    )}

                    {/* 4. شريط النقل والتطبيق المباشر */}
                    <div className="space-y-1 pt-0.5">
                      <span className="text-[10.5px] font-extrabold text-slate-700 dark:text-slate-200 block">
                        4. النقل والتطبيق المباشر:
                      </span>
                      <div className="flex flex-row flex-wrap sm:flex-nowrap items-center gap-1.5 overflow-x-auto scrollbar-none pb-0.5">
                        <button
                          type="button"
                          onClick={() =>
                            handleApply(
                              aiResultHtml || aiResult,
                              resolveApplyModeForScope(targetScope),
                              Boolean(aiResultHtml)
                            )
                          }
                          className="h-[30px] px-3 rounded-lg bg-amber-600 hover:bg-amber-700 text-white font-extrabold text-[11px] transition flex items-center gap-1 shadow-2xs cursor-pointer shrink-0 whitespace-nowrap"
                        >
                          <ClipboardPaste className="w-3.5 h-3.5 shrink-0" />
                          <span>
                            {appliedMode === resolveApplyModeForScope(targetScope) ? 'تم التطبيق ✓' : 'تطبيق مباشر'}
                          </span>
                        </button>

                        <button
                          type="button"
                          onClick={() => handleApply(aiResultHtml || aiResult, 'insert', Boolean(aiResultHtml))}
                          className="h-[30px] px-3 rounded-lg bg-blue-600 hover:bg-blue-700 text-white font-bold text-[11px] transition flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap"
                        >
                          <PlusCircle className="w-3.5 h-3.5 shrink-0" />
                          <span>{appliedMode === 'insert' ? 'أُدرج ✓' : 'إدراج عند المؤشر'}</span>
                        </button>

                        <button
                          type="button"
                          onClick={() => handleApply(aiResultHtml || aiResult, 'replaceParagraph', Boolean(aiResultHtml))}
                          className="h-[30px] px-3 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-[11px] transition flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap"
                        >
                          <Replace className="w-3.5 h-3.5 shrink-0" />
                          <span>{appliedMode === 'replaceParagraph' ? 'استُبدلت ✓' : 'استبدال الفقرة'}</span>
                        </button>

                        <button
                          type="button"
                          onClick={() => handleApply(aiResultHtml || aiResult, 'replacePage', Boolean(aiResultHtml))}
                          className="h-[30px] px-3 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white font-bold text-[11px] transition flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap"
                        >
                          <Check className="w-3.5 h-3.5 shrink-0" />
                          <span>{appliedMode === 'replacePage' ? 'طُبّق ✓' : 'تطبيق على الصفحة'}</span>
                        </button>

                        <button
                          type="button"
                          onClick={() => handleApply(aiResultHtml || aiResult, 'replaceDocument', Boolean(aiResultHtml))}
                          className="h-[30px] px-3 rounded-lg bg-slate-700 hover:bg-slate-800 text-white font-bold text-[11px] transition flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap"
                        >
                          <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                          <span>{appliedMode === 'replaceDocument' ? 'طُبّق ✓' : 'تطبيق على الكل'}</span>
                        </button>
                      </div>
                    </div>
                  </div>
                )}
              </div>
            )}

            {/* TAB 2: SMART DOCUMENT DRAFTER */}
            {activeTab === 'draft' && (
              <div className="space-y-2.5">
                <div className="grid grid-cols-2 gap-1.5">
                  {[
                    { id: 'legal_petition', label: 'عريضة دعوى قضائية', icon: Scale },
                    { id: 'legal_memo', label: 'مذكرة مرافعة / رد', icon: ShieldCheck },
                    { id: 'official_letter', label: 'خطاب رسمي إداري', icon: Building2 },
                    { id: 'contract', label: 'عقد واتفاقية رسمية', icon: BookOpen },
                    { id: 'report', label: 'تقرير إداري مهني', icon: FileText },
                    { id: 'custom', label: 'صياغة مخصصة', icon: Sparkles },
                  ].map((cat) => {
                    const Icon = cat.icon;
                    return (
                      <button
                        key={cat.id}
                        type="button"
                        onClick={() => setDraftCategory(cat.id as any)}
                        className={`p-2 rounded-lg border text-[11px] font-bold transition flex items-center gap-1.5 cursor-pointer ${
                          draftCategory === cat.id
                            ? 'bg-indigo-600 text-white border-indigo-700 shadow-2xs'
                            : 'bg-slate-50 dark:bg-slate-800 text-slate-700 dark:text-slate-200 border-slate-200 dark:border-slate-700 hover:bg-indigo-50'
                        }`}
                      >
                        <Icon className="w-3.5 h-3.5 shrink-0" />
                        <span className="truncate">{cat.label}</span>
                      </button>
                    );
                  })}
                </div>

                <AutoExpandTextarea
                  value={draftPrompt}
                  onChange={(e) => setDraftPrompt(e.target.value)}
                  placeholder="اكتب موضوع المستند وتفاصيله (الأطراف، الوقائع، الطلبات)..."
                  minHeightPx={110}
                  maxHeightPx={250}
                  className="w-full p-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-slate-50/80 dark:bg-slate-800/80 text-slate-900 dark:text-slate-100 text-xs sm:text-sm font-sans leading-relaxed focus:ring-2 focus:ring-indigo-500 focus:outline-none resize-y select-text overflow-y-auto"
                />

                <button
                  type="button"
                  onClick={() => void handleRunDraft()}
                  disabled={isDrafting}
                  className="w-full py-2 px-4 rounded-xl bg-gradient-to-r from-indigo-600 to-purple-600 hover:from-indigo-700 hover:to-purple-700 text-white font-extrabold text-xs shadow-sm transition flex items-center justify-center gap-2 cursor-pointer disabled:opacity-60"
                >
                  {isDrafting ? <Loader2 className="w-4 h-4 animate-spin" /> : <Wand2 className="w-4 h-4 text-amber-300" />}
                  <span>توليد المسودة الفورية</span>
                </button>

                {(draftResult || draftResultHtml) && (
                  <div className="p-2.5 rounded-xl bg-indigo-50/90 dark:bg-indigo-950/40 border border-indigo-200 dark:border-indigo-900/60 space-y-2">
                    <div className="flex items-center justify-between gap-2 pb-1 border-b border-indigo-200/60 dark:border-indigo-900/60">
                      <span className="font-extrabold text-[11px] text-indigo-900 dark:text-indigo-300 flex items-center gap-1">
                        <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                        <span>المسودة المنسقة:</span>
                      </span>
                      <button
                        type="button"
                        onClick={() => setDraftViewMode((m) => (m === 'preview' ? 'raw' : 'preview'))}
                        className="px-2 py-0.5 rounded-md bg-white dark:bg-slate-800 border border-indigo-300 dark:border-indigo-700 text-[10px] font-bold text-indigo-700 dark:text-indigo-300 flex items-center gap-1 cursor-pointer"
                      >
                        {draftViewMode === 'preview' ? (
                          <>
                            <Edit3 className="w-3 h-3" />
                            <span>تعديل النص</span>
                          </>
                        ) : (
                          <>
                            <Eye className="w-3 h-3" />
                            <span>معاينة منسقة</span>
                          </>
                        )}
                      </button>
                    </div>

                    {draftViewMode === 'preview' && draftResultHtml ? (
                      <div
                        dir="rtl"
                        className="w-full p-3 bg-white dark:bg-slate-900 rounded-lg border border-indigo-200 dark:border-indigo-900 text-slate-900 dark:text-slate-100 text-xs sm:text-sm font-sans leading-relaxed max-h-[340px] overflow-y-auto select-text [&_h2]:text-sm [&_h2]:sm:text-base [&_h2]:font-extrabold [&_h2]:mb-2 [&_h3]:text-xs [&_h3]:sm:text-sm [&_h3]:font-bold [&_h3]:mb-1.5 [&_p]:mb-2 [&_ol]:list-decimal [&_ol]:pr-5 [&_ol]:mb-2 [&_ul]:list-disc [&_ul]:pr-5 [&_ul]:mb-2 [&_table]:w-full [&_table]:border-collapse [&_table]:my-2 [&_th]:border [&_th]:border-slate-500 [&_th]:bg-slate-100 [&_th]:dark:bg-slate-800 [&_th]:px-2 [&_th]:py-1 [&_td]:border [&_td]:border-slate-400 [&_td]:px-2 [&_td]:py-1"
                        dangerouslySetInnerHTML={{ __html: sanitizeAiPrintHtml(draftResultHtml) }}
                      />
                    ) : (
                      <AutoExpandTextarea
                        value={draftResult}
                        onChange={(e) => {
                          const nextVal = e.target.value;
                          setDraftResult(nextVal);
                          setDraftResultHtml(plainTextToPrintHtml(nextVal));
                        }}
                        minHeightPx={150}
                        maxHeightPx={320}
                        className="w-full p-2.5 bg-white dark:bg-slate-900 rounded-lg border border-indigo-200 dark:border-indigo-900 text-slate-900 dark:text-slate-100 text-xs sm:text-sm font-sans leading-relaxed focus:ring-2 focus:ring-indigo-500 focus:outline-none resize-y select-text overflow-y-auto"
                      />
                    )}

                    <div className="flex flex-wrap items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => handleApply(draftResultHtml || draftResult, 'replaceDocument', Boolean(draftResultHtml))}
                        className="flex-1 py-2 px-3 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white font-extrabold text-xs transition flex items-center justify-center gap-1 cursor-pointer"
                      >
                        <Check className="w-3.5 h-3.5" />
                        <span>تطبيق على المستند</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => handleApply(draftResultHtml || draftResult, 'insert', Boolean(draftResultHtml))}
                        className="py-2 px-3 rounded-xl bg-white dark:bg-slate-800 border border-slate-300 dark:border-slate-700 text-slate-800 dark:text-slate-200 font-bold text-xs cursor-pointer"
                      >
                        إدراج عند المؤشر
                      </button>
                      {onNewDocumentWithContent && (
                        <button
                          type="button"
                          onClick={() => {
                            const title = draftCategory === 'legal_petition' ? 'عريضة_دعوى_جديدة' : 'مستند_جديد';
                            const formatted =
                              draftResultHtml ||
                              plainTextToPrintHtml(draftResult);
                            onNewDocumentWithContent(title, formatted);
                          }}
                          className="py-2 px-3 rounded-xl bg-purple-700 hover:bg-purple-800 text-white font-bold text-xs flex items-center gap-1 cursor-pointer"
                        >
                          <FileCheck2 className="w-3.5 h-3.5" />
                          <span>مستند جديد</span>
                        </button>
                      )}
                    </div>
                  </div>
                )}
              </div>
            )}

            {/* TAB 3: DOCUMENT COPILOT CHAT */}
            {activeTab === 'chat' && (
              <div className="flex flex-col h-[320px] lg:h-[calc(100vh-270px)] min-h-[260px] space-y-2">
                <div className="flex items-center gap-1 overflow-x-auto scrollbar-none pb-0.5 shrink-0">
                  {[
                    'استخرج أطراف الدعوى والمبالغ',
                    'هل توجد ثغرات أو أخطاء؟',
                    'لخص المستند في نقاط',
                    'صغ خاتمة قانونية رصينة',
                  ].map((preset, idx) => (
                    <button
                      key={idx}
                      type="button"
                      onClick={() => void handleSendChatMessage(preset)}
                      className="px-2 py-1 rounded-full bg-slate-100 dark:bg-slate-800 hover:bg-purple-100 text-slate-700 dark:text-slate-300 text-[10.5px] font-bold border border-slate-200 dark:border-slate-700 transition cursor-pointer shrink-0 whitespace-nowrap"
                    >
                      {preset}
                    </button>
                  ))}
                </div>

                <div className="flex-1 overflow-y-auto p-2.5 rounded-xl bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-700 space-y-2 min-h-0">
                  {chatMessages.map((msg, idx) => (
                    <div key={idx} className={`flex flex-col ${msg.role === 'user' ? 'items-start' : 'items-end'}`}>
                      <div
                        className={`max-w-[92%] p-2.5 rounded-2xl text-xs font-sans leading-relaxed whitespace-pre-wrap shadow-2xs ${
                          msg.role === 'user'
                            ? 'bg-blue-600 text-white rounded-tr-none'
                            : 'bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 text-slate-900 dark:text-slate-100 rounded-tl-none'
                        }`}
                      >
                        {msg.content}

                        {msg.role === 'model' && idx > 0 && (
                          <div className="mt-1.5 pt-1 border-t border-slate-100 dark:border-slate-800 flex items-center justify-end gap-2">
                            <button
                              type="button"
                              onClick={() => handleCopy(msg.content)}
                              className="text-[10px] text-slate-500 hover:text-blue-600 font-bold flex items-center gap-0.5 cursor-pointer"
                            >
                              <Copy className="w-3 h-3" />
                              <span>نسخ</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => handleApply(msg.html || msg.content, 'insert', Boolean(msg.html))}
                              className="text-[10px] text-blue-600 dark:text-blue-400 hover:underline font-bold flex items-center gap-0.5 cursor-pointer"
                            >
                              <PlusCircle className="w-3 h-3" />
                              <span>إدراج عند المؤشر</span>
                            </button>
                          </div>
                        )}
                      </div>
                    </div>
                  ))}
                  {isChatting && (
                    <div className="flex items-center gap-1.5 text-xs text-purple-600 font-bold p-1">
                      <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      <span>جاري تحليل المستند...</span>
                    </div>
                  )}
                </div>

                <form
                  onSubmit={(e) => {
                    e.preventDefault();
                    void handleSendChatMessage();
                  }}
                  className="flex items-center gap-1.5 shrink-0"
                >
                  <input
                    type="text"
                    value={chatInput}
                    onChange={(e) => setChatInput(e.target.value)}
                    placeholder="اكتب سؤالك أو اطلب تعديلاً على المستند..."
                    className="flex-1 px-3 py-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-sans focus:ring-2 focus:ring-purple-500 focus:outline-none select-text"
                  />
                  <button
                    type="submit"
                    disabled={!chatInput.trim() || isChatting}
                    className="px-3.5 py-2 rounded-xl bg-purple-600 hover:bg-purple-700 text-white font-bold text-xs flex items-center gap-1 cursor-pointer disabled:opacity-50"
                  >
                    <Send className="w-3.5 h-3.5 rotate-180" />
                    <span>إرسال</span>
                  </button>
                </form>
              </div>
            )}

            {/* TAB 4: ENTITY & CLAIMS EXTRACTOR */}
            {activeTab === 'extract' && (
              <div className="space-y-2.5">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-[11px] font-bold text-slate-700 dark:text-slate-300">
                    الأطراف والمبالغ والتواريخ والطلبات المستخلصة:
                  </span>
                  <button
                    type="button"
                    onClick={() => void handleRunExtract()}
                    disabled={isExtracting}
                    className="px-2.5 py-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-[11px] font-bold flex items-center gap-1 cursor-pointer disabled:opacity-50"
                  >
                    {isExtracting ? <Loader2 className="w-3 h-3 animate-spin" /> : <RefreshCw className="w-3 h-3" />}
                    <span>تحديث</span>
                  </button>
                </div>

                {isExtracting ? (
                  <div className="p-6 text-center text-slate-500 font-bold text-xs flex items-center justify-center gap-2">
                    <Loader2 className="w-4 h-4 text-emerald-600 animate-spin" />
                    <span>جاري استخراج بيانات المستند...</span>
                  </div>
                ) : (
                  <div className="p-2.5 rounded-xl bg-emerald-50/80 dark:bg-emerald-950/40 border border-emerald-200 dark:border-emerald-900 space-y-2">
                    <AutoExpandTextarea
                      value={extractResult}
                      onChange={(e) => setExtractResult(e.target.value)}
                      minHeightPx={170}
                      maxHeightPx={360}
                      className="w-full p-2.5 bg-white dark:bg-slate-900 rounded-lg border border-emerald-200 dark:border-emerald-900 text-slate-900 dark:text-slate-100 text-xs sm:text-sm font-sans leading-relaxed focus:ring-2 focus:ring-emerald-500 focus:outline-none resize-y select-text overflow-y-auto"
                    />
                    <button
                      type="button"
                      onClick={() => handleApply(extractResultHtml || extractResult, 'insert', Boolean(extractResultHtml))}
                      disabled={!extractResult.trim()}
                      className="w-full py-2 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl font-bold text-xs flex items-center justify-center gap-1.5 shadow-sm cursor-pointer disabled:opacity-50"
                    >
                      <ListPlus className="w-4 h-4" />
                      <span>إدراج ملخص الأطراف والمطالبات عند المؤشر</span>
                    </button>
                  </div>
                )}
              </div>
            )}

            {/* TAB 5: UNIFIED EXTERNAL PLATFORMS (Gemini, ChatGPT, Canva) + IMPORT/PASTE BACK */}
            {activeTab === 'external' && (() => {
              const activePlatformCfg = getExternalAiPlatformConfig(activeExternalPlatform);
              return (
                <div className="space-y-3">
                  <div className="grid grid-cols-3 gap-1.5">
                    {EXTERNAL_AI_PLATFORMS.map((platformCfg) => {
                      const isCopiedPlat = copiedPlatform === platformCfg.id;
                      const isPlatOpen = Boolean(
                        openPlatformStudios
                          ? openPlatformStudios[platformCfg.id]
                          : isPlatformMiniWindowOpen && platformMiniWindowId === platformCfg.id
                      );
                      return (
                        <div
                          key={platformCfg.id}
                          className={`p-2 rounded-xl border flex flex-col items-center gap-1.5 text-[11px] font-black transition text-center ${
                            platformCfg.cardContainerClass
                          } ${isPlatOpen ? platformCfg.cardActiveClass : ''}`}
                        >
                          <button
                            type="button"
                            onClick={() => handleOpenExternalPlatform(platformCfg.id)}
                            className="w-full flex flex-col items-center gap-1 cursor-pointer"
                          >
                            <span className="flex items-center gap-1 whitespace-nowrap">
                              <span>{platformCfg.badgeDot}</span>
                              <span>{platformCfg.name}</span>
                            </span>
                            <span className="text-[9px] font-bold opacity-80 leading-tight line-clamp-1">
                              {platformCfg.roleLabel}
                            </span>
                            <span
                              className={`text-[9.5px] font-bold flex items-center gap-0.5 px-1.5 py-0.5 rounded-full border ${platformCfg.badgePillClass}`}
                            >
                              <span>{isCopiedPlat ? 'نُسخ وفُتح ✓' : isPlatOpen ? 'نافذة مفتوحة' : 'فتح مستقل'}</span>
                              <AppWindow className="w-2.5 h-2.5 shrink-0" />
                            </span>
                          </button>

                          {isPlatOpen && (
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                onClosePlatformMiniWindow?.(platformCfg.id);
                                const closeMsg = `تم إغلاق نافذة استديو ${platformCfg.name} فقط ❌`;
                                setStatusNote(closeMsg);
                                onSyncExternalStatus?.(closeMsg);
                              }}
                              className="w-full py-1 px-1.5 rounded-lg bg-rose-600 hover:bg-rose-700 active:scale-95 text-white text-[9.5px] font-black flex items-center justify-center gap-0.5 cursor-pointer shadow-2xs border border-rose-400 transition"
                              title={`إغلاق استديو ${platformCfg.name} فقط ❌`}
                            >
                              <X className="w-2.5 h-2.5 shrink-0 stroke-[2.5]" />
                              <span className="truncate">إغلاق {platformCfg.name} ❌</span>
                            </button>
                          )}
                        </div>
                      );
                    })}
                  </div>

                  {/* Unified Active Platform Status & Prepared Prompt Preview */}
                  <div className="p-2.5 rounded-xl bg-slate-50 dark:bg-slate-800/70 border border-slate-200 dark:border-slate-700 space-y-1.5">
                    <div className="flex items-center justify-between gap-2">
                      <div className="flex items-center gap-1.5 min-w-0">
                        <span className="text-xs">{activePlatformCfg.badgeDot}</span>
                        <span className="text-[11px] font-extrabold text-slate-800 dark:text-slate-100 truncate">
                          المنصة النشطة: {activePlatformCfg.name} ({activePlatformCfg.roleLabel})
                        </span>
                      </div>
                      <div className="flex items-center gap-1.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => handleOpenExternalPlatform(activeExternalPlatform)}
                          className="text-[10px] font-bold text-blue-600 dark:text-blue-400 hover:underline flex items-center gap-0.5 cursor-pointer"
                        >
                          <AppWindow className="w-3 h-3" />
                          <span>فتح النافذة</span>
                        </button>

                        {/* زر إغلاق خاص بالمنصة النشطة */}
                        <button
                          type="button"
                          onClick={() => {
                            onClosePlatformMiniWindow?.(activeExternalPlatform);
                            const closeMsg =
                              activeExternalPlatform === 'gemini'
                                ? 'تم إغلاق نافذة الذكاء الاصطناعي جيمني ❌'
                                : activeExternalPlatform === 'chatgpt'
                                ? 'تم إغلاق نافذة الذكاء الاصطناعي جي بي شات ❌'
                                : 'تم إغلاق نافذة الذكاء الاصطناعي canva ❌';
                            setStatusNote(closeMsg);
                            onSyncExternalStatus?.(closeMsg);
                          }}
                          className="px-2 py-0.5 rounded bg-rose-600 hover:bg-rose-700 text-white text-[10px] font-extrabold flex items-center gap-0.5 cursor-pointer shadow-2xs"
                          title={
                            activeExternalPlatform === 'gemini'
                              ? 'إغلاق نافذة الذكاء الاصطناعي جيمني ❌'
                              : activeExternalPlatform === 'chatgpt'
                              ? 'إغلاق نافذة الذكاء الاصطناعي جي بي شات ❌'
                              : 'إغلاق نافذة الذكاء الاصطناعي canva ❌'
                          }
                        >
                          <X className="w-2.5 h-2.5 stroke-[2.5]" />
                          <span>
                            {activeExternalPlatform === 'gemini'
                              ? 'إغلاق جيمني ❌'
                              : activeExternalPlatform === 'chatgpt'
                              ? 'إغلاق جي بي شات ❌'
                              : 'إغلاق canva ❌'}
                          </span>
                        </button>
                      </div>
                    </div>
                    <p className="text-[10.5px] text-slate-600 dark:text-slate-400 leading-relaxed">
                      {activePlatformCfg.cardDescription}
                    </p>
                    {preparedExternalPrompt && (
                      <div className="p-2 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-[10px] font-mono text-slate-700 dark:text-slate-300 max-h-20 overflow-y-auto whitespace-pre-wrap select-text">
                        {preparedExternalPrompt}
                      </div>
                    )}
                  </div>

                  {/* Unified Paste & Apply Box for All 3 Platforms */}
                  <div className="p-2.5 rounded-xl bg-slate-100 dark:bg-slate-800/80 border border-slate-300 dark:border-slate-700 space-y-2">
                    <div className="flex items-center justify-between gap-2">
                      <label className="text-[11px] font-bold text-slate-800 dark:text-slate-200 flex items-center gap-1">
                        <ClipboardPaste className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                        <span>لصق واستيراد النتيجة من {activePlatformCfg.name}:</span>
                      </label>
                      <button
                        type="button"
                        onClick={async () => {
                          const { html: clipHtml, text: clipText } = await readClipboardRichOrPlain();
                          if (clipHtml && !isPreparedExternalPromptWrapper(clipText || clipHtml)) {
                            const normalizedHtml = normalizeCanvaImportedHtml(clipHtml);
                            setExternalResultHtml(normalizedHtml);
                            if (clipText) setExternalResultInput(clipText);
                            setImportFeedback(`تم استيراد التنسيق والمحتوى من الحافظة لـ ${activePlatformCfg.name} بنجاح ✓`);
                          } else if (clipText && !isPreparedExternalPromptWrapper(clipText)) {
                            setExternalResultHtml('');
                            setExternalResultInput(clipText);
                            setImportFeedback(`تم استيراد النص من الحافظة لـ ${activePlatformCfg.name} بنجاح ✓`);
                          } else if (clipText) {
                            setImportFeedback('الحافظة تحتوي على نص الأمر المجهز — الصق النتيجة المحسنة.');
                          } else {
                            setImportFeedback('استخدم Ctrl+V أو اللصق المطوّل داخل المربع أدناه.');
                          }
                        }}
                        className="text-[10.5px] font-bold text-amber-700 dark:text-amber-400 hover:underline cursor-pointer shrink-0"
                      >
                        قراءة الحافظة
                      </button>
                    </div>

                    {importFeedback && (
                      <div className="text-[10.5px] font-bold text-amber-800 dark:text-amber-300 bg-amber-50 dark:bg-amber-950/40 px-2 py-1 rounded border border-amber-200 dark:border-amber-800">
                        {importFeedback}
                      </div>
                    )}

                    <AutoExpandTextarea
                      value={externalResultInput}
                      onChange={(e) => {
                        setExternalResultHtml('');
                        setExternalResultInput(e.target.value);
                      }}
                      onPaste={(e) => {
                        const clipHtml = e.clipboardData?.getData('text/html')?.trim() || '';
                        if (clipHtml) {
                          const normalized = normalizeCanvaImportedHtml(clipHtml);
                          if (normalized) {
                            setExternalResultHtml(normalized);
                            setImportFeedback(`تم التقاط تنسيق ${activePlatformCfg.name} مع الحفاظ على RTL والترقيم ✓`);
                          }
                        }
                      }}
                      placeholder={`الصق هنا النتيجة العائدة من ${activePlatformCfg.name} (أو Gemini / ChatGPT / Canva) ثم طبّقها مباشرة على صفحة Word...`}
                      minHeightPx={140}
                      maxHeightPx={300}
                      className="w-full p-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm font-sans leading-relaxed focus:ring-2 focus:ring-amber-500 focus:outline-none resize-y select-text overflow-y-auto"
                    />

                    <div className="flex flex-row flex-wrap sm:flex-nowrap items-center gap-1.5 overflow-x-auto scrollbar-none pb-0.5">
                      <button
                        type="button"
                        onClick={() => void handleImportOrPasteEnhancement(resolveApplyModeForScope(targetScope))}
                        className="h-[30px] px-3 bg-amber-600 hover:bg-amber-700 text-white rounded-lg font-extrabold text-[11px] transition flex items-center justify-center gap-1 shadow-xs cursor-pointer shrink-0 whitespace-nowrap"
                      >
                        <ClipboardPaste className="w-3.5 h-3.5 shrink-0" />
                        <span>تطبيق مباشر</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => void handleImportOrPasteEnhancement('insert')}
                        className="h-[30px] px-3 bg-blue-600 hover:bg-blue-700 text-white rounded-lg font-bold text-[11px] transition flex items-center justify-center gap-1 shadow-xs cursor-pointer shrink-0 whitespace-nowrap"
                      >
                        <PlusCircle className="w-3.5 h-3.5 shrink-0" />
                        <span>إدراج عند المؤشر</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => void handleImportOrPasteEnhancement('replaceParagraph')}
                        className="h-[30px] px-3 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg font-bold text-[11px] transition flex items-center justify-center gap-1 shadow-xs cursor-pointer shrink-0 whitespace-nowrap"
                      >
                        <Replace className="w-3.5 h-3.5 shrink-0" />
                        <span>استبدال الفقرة</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => void handleImportOrPasteEnhancement('replacePage')}
                        className="h-[30px] px-3 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg font-bold text-[11px] transition flex items-center justify-center gap-1 shadow-xs cursor-pointer shrink-0 whitespace-nowrap"
                      >
                        <Check className="w-3.5 h-3.5 shrink-0" />
                        <span>تطبيق على الصفحة</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => void handleImportOrPasteEnhancement('replaceDocument')}
                        className="h-[30px] px-3 bg-slate-700 hover:bg-slate-800 text-white rounded-lg font-bold text-[11px] transition flex items-center justify-center gap-1 shadow-xs cursor-pointer shrink-0 whitespace-nowrap"
                      >
                        <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                        <span>تطبيق على الكل</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => void handleImportOrPasteEnhancement('newPage')}
                        className="h-[30px] px-3 bg-purple-600 hover:bg-purple-700 text-white rounded-lg font-bold text-[11px] transition flex items-center justify-center gap-1 shadow-xs cursor-pointer shrink-0 whitespace-nowrap"
                      >
                        <FileCheck2 className="w-3.5 h-3.5 shrink-0" />
                        <span>صفحة جديدة</span>
                      </button>
                    </div>
                  </div>
                </div>
              );
            })()}
          </div>

          {/* Single-Row 1.0cm Bottom Direct Execution Bar */}
          <div
            dir="rtl"
            style={{
              height: STUDIO_SINGLE_ROW_HEIGHT_CSS,
              minHeight: STUDIO_SINGLE_ROW_HEIGHT_CSS,
              maxHeight: STUDIO_SINGLE_ROW_HEIGHT_CSS,
            }}
            className="px-2 border-t border-slate-300 dark:border-slate-700 bg-slate-100/95 dark:bg-slate-800/95 flex flex-row flex-nowrap items-center gap-1.5 overflow-x-auto scroll-smooth whitespace-nowrap scrollbar-none touch-pan-x shrink-0 select-none"
          >
            <button
              type="button"
              onClick={() => void handleImportOrPasteEnhancement(resolveApplyModeForScope(targetScope))}
              className="h-[26px] px-2.5 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-[10.5px] font-extrabold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap"
            >
              <ClipboardPaste className="w-3 h-3 shrink-0" />
              <span>تطبيق مباشر</span>
            </button>
            <button
              type="button"
              onClick={() => void handleImportOrPasteEnhancement('insert')}
              className="h-[26px] px-2.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap"
            >
              <PlusCircle className="w-3 h-3 shrink-0" />
              <span>إدراج عند المؤشر</span>
            </button>
            <button
              type="button"
              onClick={() => void handleImportOrPasteEnhancement('replaceParagraph')}
              className="h-[26px] px-2.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap"
            >
              <Replace className="w-3 h-3 shrink-0" />
              <span>استبدال الفقرة</span>
            </button>
            <button
              type="button"
              onClick={() => void handleImportOrPasteEnhancement('replacePage')}
              className="h-[26px] px-2.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap"
            >
              <Check className="w-3 h-3 shrink-0" />
              <span>تطبيق على الصفحة</span>
            </button>
            <button
              type="button"
              onClick={() => void handleImportOrPasteEnhancement('replaceDocument')}
              className="h-[26px] px-2.5 rounded-lg bg-slate-700 hover:bg-slate-800 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap"
            >
              <CheckCircle2 className="w-3 h-3 shrink-0" />
              <span>تطبيق على الكل</span>
            </button>
            <button
              type="button"
              onClick={() => void handleImportOrPasteEnhancement()}
              className="h-[26px] px-2.5 rounded-lg bg-teal-600 hover:bg-teal-700 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap"
            >
              <ClipboardPaste className="w-3 h-3 shrink-0" />
              <span>استيراد/لصق</span>
            </button>
            {onUndo && (
              <button
                type="button"
                onClick={onUndo}
                disabled={!canUndo}
                className="h-[26px] px-2 rounded-lg bg-rose-600 hover:bg-rose-700 disabled:opacity-40 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer disabled:cursor-not-allowed shrink-0 whitespace-nowrap"
                title="تراجع فوري عن آخر تعديل (Ctrl + Z)"
              >
                <RotateCcw className="w-3 h-3 shrink-0" />
                <span>تراجع</span>
              </button>
            )}
          </div>
        </>
      )}
    </aside>
  );
});
