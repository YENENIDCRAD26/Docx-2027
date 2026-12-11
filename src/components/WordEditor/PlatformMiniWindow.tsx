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
} from 'lucide-react';
import {
  EXTERNAL_AI_PLATFORMS,
  ExternalAiPlatformId,
  getExternalAiPlatformConfig,
  isPreparedExternalPromptWrapper,
  prepareExternalAiPayload,
} from '../../utils/externalAiPlatforms';
import { callWordAi } from '../../services/wordAiClient';
import { plainTextToPrintHtml, sanitizeAiPrintHtml } from '../../utils/aiHtmlSanitizer';
import type { WordAiApplyMode } from './WordAiDockedPanel';

export interface PlatformMiniWindowProps {
  isOpen: boolean;
  platform: ExternalAiPlatformId;
  onSelectPlatform: (platform: ExternalAiPlatformId) => void;
  onClose: () => void;
  sourceText: string;
  activePageText?: string;
  documentText: string;
  documentTitle?: string;
  hasActiveSelectionOrParagraph?: boolean;
  onApplyText: (text: string, mode: WordAiApplyMode, isHtml?: boolean) => void;
  onRestoreCaret?: () => void;
  onSyncStatus?: (msg: string) => void;
  resultText: string;
  onResultTextChange: (text: string) => void;
  containerRef?: React.RefObject<HTMLDivElement | null>;
  isDark?: boolean;
}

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
  onSelectPlatform,
  onClose,
  sourceText,
  activePageText = '',
  documentText,
  documentTitle = '',
  hasActiveSelectionOrParagraph = false,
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
  const [activeAction, setActiveAction] = useState<MiniActionKind>('enhance_text');
  const [isProcessing, setIsProcessing] = useState(false);
  const [statusMessage, setStatusMessage] = useState('');
  const [isErrorStatus, setIsErrorStatus] = useState(false);
  const [miniResultHtml, setMiniResultHtml] = useState('');
  const [resultViewMode, setResultViewMode] = useState<'preview' | 'raw'>('preview');
  const [copiedPrompt, setCopiedPrompt] = useState(false);
  const [copiedResult, setCopiedResult] = useState(false);
  const [appliedFlash, setAppliedFlash] = useState<string | null>(null);

  // Drag & manual resize offsets (resettable via إعادة ضبط الحجم)
  const [dragOffset, setDragOffset] = useState<{ x: number; y: number }>({ x: 0, y: 0 });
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

  // Sync incoming selection/page/document text when opened or platform switches
  useEffect(() => {
    if (!isOpen) return;
    setIsMinimized(false);
    setIsErrorStatus(false);
    const live = sourceText.trim() || activePageText.trim() || documentText.slice(0, 12000).trim();
    if (live && !miniInput.trim()) {
      setMiniInput(live);
    } else if (sourceText.trim()) {
      setMiniInput(sourceText.trim());
    }
    if (platform === 'canva') {
      setActiveAction('format_paragraphs');
    } else if (platform === 'gemini') {
      setActiveAction('enhance_text');
    } else {
      setActiveAction('enhance_text');
    }
    setStatusMessage(`نافذة ${config.name} المصغرة نشطة داخل المحرر (${config.roleLabel}).`);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isOpen, platform]);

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
    setDragOffset({ x: 0, y: 0 });
    setStatusMessage('تمت إعادة ضبط حجم وموضع النافذة المصغرة ✓');
  }, []);

  const handleNonInputMouseDown = (e: React.MouseEvent) => {
    const target = e.target as HTMLElement;
    if (!target.closest('textarea, input, select')) {
      e.preventDefault();
    }
  };

  const handleRunMiniAi = useCallback(
    async (actionToRun: MiniActionKind = activeAction) => {
      const textToProcess =
        miniInput.trim() || sourceText.trim() || activePageText.trim() || documentText.trim();
      if (!textToProcess) {
        setIsErrorStatus(true);
        setStatusMessage('اكتب نصاً أو حدده في صفحة المستند ليتم تحسينه داخل النافذة المصغرة.');
        return;
      }
      if (!miniInput.trim()) {
        setMiniInput(textToProcess);
      }

      setActiveAction(actionToRun);
      setIsProcessing(true);
      setIsErrorStatus(false);
      setStatusMessage('');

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
          setIsErrorStatus(true);
          setStatusMessage(res.error);
          return;
        }

        const formattedHtml = res.resultHtml
          ? sanitizeAiPrintHtml(res.resultHtml)
          : plainTextToPrintHtml(res.result);
        setMiniResultHtml(formattedHtml);
        setResultViewMode('preview');
        onResultTextChange(res.result);
        setIsErrorStatus(false);
        const msg =
          res.metadata?.summaryNote ||
          `تمت المعالجة عبر ${config.name} بصيغة جاهزة للطباعة — يمكنك نقل النتيجة مباشرة للمحرر ✓`;
        setStatusMessage(msg);
        onSyncStatus?.(msg);
      } finally {
        setIsProcessing(false);
      }
    },
    [
      activeAction,
      activePageText,
      config.name,
      documentText,
      miniInput,
      onResultTextChange,
      onSyncStatus,
      platform,
      sourceText,
    ]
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
      const clip = await navigator.clipboard?.readText();
      if (!clip || !clip.trim()) {
        setStatusMessage('الحافظة فارغة حالياً.');
        return;
      }
      if (isPreparedExternalPromptWrapper(clip)) {
        setStatusMessage('الحافظة تحتوي على نص الأمر المنسوخ — نفّذ المعالجة أو الصق نصاً محسناً.');
        return;
      }
      const trimmed = clip.trim();
      setMiniResultHtml(plainTextToPrintHtml(trimmed));
      onResultTextChange(trimmed);
      setIsErrorStatus(false);
      setStatusMessage(`تم استيراد النص من الحافظة إلى صندوق ${config.name} ✓`);
    } catch {
      setStatusMessage('استخدم اللصق المباشر داخل مربع النتيجة أدناه.');
    }
  };

  const handleTransferToEditor = (mode: WordAiApplyMode) => {
    const htmlOut = miniResultHtml.trim();
    const textOut = resultText.trim() || miniInput.trim();
    const out = htmlOut || textOut;
    if (!out) {
      setIsErrorStatus(true);
      setStatusMessage('لا يوجد نص جاهز للنقل — شغّل التحسين أو الصق النص أولاً.');
      return;
    }
    const isHtml = Boolean(htmlOut) || /<\s*(?:p|h[1-6]|ol|ul|table|div)\b/i.test(out);
    onApplyText(out, mode, isHtml);
    setAppliedFlash(mode);
    setIsErrorStatus(false);
    const msg =
      mode === 'replace'
        ? 'تم استبدال الفقرة/التحديد داخل المحرر بنجاح ✓'
        : mode === 'replaceDocument'
        ? 'تم تطبيق النص المحسن على المستند بنجاح ✓'
        : mode === 'newPage'
        ? 'تمت إضافة النص في صفحة جديدة ✓'
        : 'تم إدراج النص عند موضع المؤشر بنجاح ✓';
    setStatusMessage(msg);
    onSyncStatus?.(msg);
    setTimeout(() => setAppliedFlash(null), 2200);
  };

  const handleCloseMiniWindow = () => {
    onClose();
    requestAnimationFrame(() => {
      onRestoreCaret?.();
    });
  };

  if (!isOpen) return null;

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
      onMouseDown={handleNonInputMouseDown}
      className="no-print absolute inset-0 z-40 pointer-events-none flex items-start justify-center p-2 sm:p-3 overflow-hidden"
    >
      <div
        ref={windowBoxRef}
        style={boxStyle}
        className={`pointer-events-auto relative flex flex-col rounded-2xl border shadow-2xl overflow-hidden transition-[box-shadow] ${
          isDark
            ? 'bg-slate-900/98 border-slate-700 text-slate-100'
            : 'bg-white/98 border-slate-300 text-slate-900'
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
              {config.name} ({config.arabicName}) — نافذة مصغرة
            </span>
            <span className="hidden sm:inline-flex items-center gap-1 text-[9.5px] bg-white/20 px-1.5 py-0.5 rounded-full font-bold shrink-0">
              داخل التطبيق
            </span>
          </div>

          <div className="flex items-center gap-1 shrink-0">
            {/* تصغير / طي */}
            <button
              type="button"
              onClick={() => setIsMinimized((prev) => !prev)}
              className="px-2 py-1 rounded-md bg-white/15 hover:bg-white/25 text-white text-[10px] font-bold flex items-center gap-0.5 cursor-pointer transition"
              title={isMinimized ? 'توسيع النافذة المصغرة' : 'تصغير / طي النافذة المصغرة'}
            >
              {isMinimized ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronUp className="w-3.5 h-3.5" />}
              <span>{isMinimized ? 'توسيع' : 'تصغير/طي'}</span>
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
                title={isExpanded ? 'تصغير الحجم' : 'تكبير النافذة المصغرة'}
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
              <span className="hidden sm:inline">إعادة ضبط الحجم</span>
            </button>

            {/* زر إغلاق خاص لنافذة المنصة الحالية */}
            <button
              type="button"
              onClick={handleCloseMiniWindow}
              className="h-[28px] px-2.5 rounded-lg bg-rose-600 hover:bg-rose-700 active:scale-95 text-white font-black text-[11px] flex items-center gap-1 cursor-pointer transition shadow-xs border border-rose-400"
              title={
                platform === 'gemini'
                  ? 'إغلاق نافذة الذكاء الاصطناعي جيمني ❌'
                  : platform === 'chatgpt'
                  ? 'إغلاق نافذة الذكاء الاصطناعي جي بي شات ❌'
                  : 'إغلاق نافذة الذكاء الاصطناعي canva ❌'
              }
            >
              <X className="w-3.5 h-3.5 shrink-0 stroke-[2.5]" />
              <span className="whitespace-nowrap font-extrabold">
                {platform === 'gemini'
                  ? 'إغلاق نافذة جيمني ❌'
                  : platform === 'chatgpt'
                  ? 'إغلاق نافذة جي بي شات ❌'
                  : 'إغلاق نافذة canva ❌'}
              </span>
            </button>
          </div>
        </div>

        {/* Body (hidden when minimized) */}
        {!isMinimized && (
          <div className="flex-1 flex flex-col min-h-0 overflow-y-auto p-2.5 space-y-2.5">
            {/* Platform Switcher & Role Banner */}
            <div
              dir="rtl"
              className="flex flex-row flex-nowrap items-center whitespace-nowrap overflow-x-auto gap-1.5 pb-0.5 shrink-0 scrollbar-none"
            >
              {EXTERNAL_AI_PLATFORMS.map((plat) => {
                const isCurr = plat.id === platform;
                return (
                  <div key={plat.id} className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      onClick={() => onSelectPlatform(plat.id)}
                      className={`h-[28px] px-2.5 rounded-lg text-[10.5px] font-extrabold border flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap transition ${
                        isCurr
                          ? `${plat.stripBtnClass} ${plat.stripActiveClass}`
                          : 'bg-slate-100 dark:bg-slate-800 border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-200'
                      }`}
                    >
                      <span>{plat.badgeDot}</span>
                      <span>{plat.name}</span>
                    </button>
                    {isCurr && (
                      <button
                        type="button"
                        onClick={handleCloseMiniWindow}
                        className="h-[28px] px-2 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-[10.5px] font-extrabold flex items-center gap-0.5 cursor-pointer shrink-0 whitespace-nowrap transition shadow-2xs border border-rose-400"
                        title={
                          plat.id === 'gemini'
                            ? 'إغلاق نافذة الذكاء الاصطناعي جيمني ❌'
                            : plat.id === 'chatgpt'
                            ? 'إغلاق نافذة الذكاء الاصطناعي جي بي شات ❌'
                            : 'إغلاق نافذة الذكاء الاصطناعي canva ❌'
                        }
                      >
                        <X className="w-3 h-3 stroke-[2.5]" />
                        <span>
                          {plat.id === 'gemini'
                            ? 'إغلاق نافذة جيمني ❌'
                            : plat.id === 'chatgpt'
                            ? 'إغلاق نافذة جي بي شات ❌'
                            : 'إغلاق نافذة canva ❌'}
                        </span>
                      </button>
                    )}
                  </div>
                );
              })}
              <span className="text-[10px] font-bold text-slate-500 dark:text-slate-400 px-1 shrink-0 whitespace-nowrap">
                • {config.roleLabel}
              </span>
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
                  onClick={() => void handleRunMiniAi(item.id)}
                  className={`h-[27px] px-2.5 rounded-lg text-[10.5px] font-bold border transition cursor-pointer shrink-0 whitespace-nowrap ${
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
                    onClick={() => {
                      const refreshed =
                        sourceText.trim() || activePageText.trim() || documentText.slice(0, 12000).trim();
                      setMiniInput(refreshed);
                      setIsErrorStatus(false);
                      setStatusMessage('تم تحديث النص من موضع التحديد/الصفحة النشطة ✓');
                    }}
                    className="text-[10px] font-bold text-blue-600 dark:text-blue-400 hover:underline flex items-center gap-1 cursor-pointer"
                  >
                    <RefreshCw className="w-3 h-3" />
                    <span>جلب من المحرر</span>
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
              <textarea
                dir="rtl"
                value={miniInput}
                onChange={(e) => setMiniInput(e.target.value)}
                rows={3}
                placeholder="اكتب هنا أو حدد فقرة في المحرر لمعالجتها داخل النافذة المصغرة..."
                className="w-full p-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-800/80 text-xs sm:text-sm font-sans leading-relaxed focus:ring-2 focus:ring-blue-500 focus:outline-none resize-y select-text min-h-[78px] max-h-[160px]"
              />
            </div>

            {/* Process Button */}
            <button
              type="button"
              onClick={() => void handleRunMiniAi(activeAction)}
              disabled={isProcessing}
              className={`w-full py-2 px-3 rounded-xl bg-gradient-to-r ${headerGradient} text-white font-extrabold text-xs shadow-sm transition flex items-center justify-center gap-1.5 cursor-pointer disabled:opacity-60 shrink-0`}
            >
              {isProcessing ? (
                <>
                  <Loader2 className="w-4 h-4 animate-spin text-amber-300" />
                  <span>جاري تحسين وتنسيق النص...</span>
                </>
              ) : (
                <>
                  <Wand2 className="w-4 h-4 text-amber-300" />
                  <span>معالجة وتحسين النص الآن ({config.name})</span>
                </>
              )}
            </button>

            {/* Result & Direct Editor Transfer */}
            <div className="space-y-1.5 p-2 rounded-xl bg-slate-50 dark:bg-slate-800/60 border border-slate-200 dark:border-slate-700 shrink-0">
              <div className="flex items-center justify-between gap-2">
                <label className="text-[11px] font-extrabold text-slate-800 dark:text-slate-200 flex items-center gap-1">
                  <Sparkles className="w-3.5 h-3.5 text-amber-500 shrink-0" />
                  <span>النتيجة / منطقة نقل النص للمحرر:</span>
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
                  className="w-full p-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm font-sans leading-relaxed max-h-[210px] overflow-y-auto select-text [&_h2]:text-sm [&_h2]:font-bold [&_h2]:mb-1.5 [&_h3]:text-xs [&_h3]:font-bold [&_h3]:mb-1 [&_p]:mb-1.5 [&_ol]:list-decimal [&_ol]:pr-5 [&_ol]:mb-1.5 [&_ul]:list-disc [&_ul]:pr-5 [&_ul]:mb-1.5 [&_table]:w-full [&_table]:border-collapse [&_table]:my-1.5 [&_th]:border [&_th]:border-slate-500 [&_th]:bg-slate-100 [&_th]:dark:bg-slate-800 [&_th]:px-2 [&_th]:py-1 [&_td]:border [&_td]:border-slate-400 [&_td]:px-2 [&_td]:py-1"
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
                  rows={4}
                  placeholder={`ستظهر النتيجة المحسنة عبر ${config.name} هنا — أو الصق أي نص لتطبيقه مباشرة في محرر Word...`}
                  className="w-full p-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm font-sans leading-relaxed focus:ring-2 focus:ring-blue-500 focus:outline-none resize-y select-text min-h-[96px] max-h-[210px]"
                />
              )}

              <div
                dir="rtl"
                className="flex flex-row flex-nowrap items-center gap-1.5 overflow-x-auto scrollbar-none pt-0.5"
              >
                <button
                  type="button"
                  onClick={() =>
                    handleTransferToEditor(hasActiveSelectionOrParagraph ? 'replace' : 'insert')
                  }
                  className="h-[30px] px-2.5 rounded-lg bg-amber-600 hover:bg-amber-700 text-white font-extrabold text-[11px] flex items-center gap-1 cursor-pointer shrink-0 whitespace-nowrap shadow-2xs transition"
                >
                  <ClipboardPaste className="w-3.5 h-3.5 shrink-0" />
                  <span>{appliedFlash === 'insert' || appliedFlash === 'replace' ? 'تم التطبيق ✓' : 'استيراد/لصق التحسين'}</span>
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
                  <span>استبدال الفقرة المحددة</span>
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
                  className="h-[30px] px-3 rounded-lg bg-rose-600 hover:bg-rose-700 text-white font-black text-[11px] flex items-center gap-1.5 cursor-pointer shrink-0 whitespace-nowrap shadow-xs transition border border-rose-500"
                  title={
                    platform === 'gemini'
                      ? 'إغلاق نافذة الذكاء الاصطناعي جيمني ❌'
                      : platform === 'chatgpt'
                      ? 'إغلاق نافذة الذكاء الاصطناعي جي بي شات ❌'
                      : 'إغلاق نافذة الذكاء الاصطناعي canva ❌'
                  }
                >
                  <X className="w-3.5 h-3.5 shrink-0 stroke-[2.5]" />
                  <span>
                    {platform === 'gemini'
                      ? 'إغلاق نافذة جيمني ❌'
                      : platform === 'chatgpt'
                      ? 'إغلاق نافذة جي بي شات ❌'
                      : 'إغلاق نافذة canva ❌'}
                  </span>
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
