import React, { useEffect, useLayoutEffect, useRef, useState, useCallback, useMemo } from 'react';
import { WordDocumentState } from '../../types';
import { PageBorderDecorator } from './PageBorderDecorator';
import { resolvePageBackground } from '../../utils/pageBackgroundConfig';
import { WorkspaceScrollbars } from './WorkspaceScrollbars';
import {
  checkTextSpelling,
  ignoreWordLocally,
  addWordToDictionary,
  isWordIgnoredOrInDictionary,
  unwrapMatchingSpellcheckWordsInDom,
  ARABIC_FULL_LETTER_CLASS,
  ARABIC_DIACRITIC_CLASS,
  ARABIC_ZW_CLASS,
  findSplitArabicWordsInText,
  fixSplitArabicWordsInText,
  stripInternalZeroWidthArabic,
} from '../../utils/spellChecker';
import { clearFormattingInParagraphs } from '../../utils/formattingUtils';
import { memoryManager } from '../../utils/memoryManager';
import { addClipboardHistoryItem } from '../../utils/clipboardHistory';
import { 
  resolveWordDocumentMetrics,
  buildUnifiedWordContentCss,
  calculateUnifiedDocumentPagesWithMeta,
  reassembleLinkedDocumentHtml,
  MANUAL_PAGE_BREAK_HTML,
  deduplicateConsecutiveHtmlBlocks,
  CSS_PX_PER_CM,
  getUnifiedPageLayout,
  getUsablePageContentHeightPx,
  toPaperMetrics,
  syncPagesReflow,
  mergeLinkedFlowHtml,
  clearUnifiedPaginationCache,
  computePageNumberMap,
  formatPageNumberLabel,
  applyNewspaperColumnsToEditorDom,
  extractStructuredRtlTextFromHtml,
  extractStructuredRtlTextFromPages,
  extractStructuredRtlSelection,
  extractScopedEditorRtlText,
  normalizeCanvaImportedHtml,
  type WordHyperlinkData,
  applyHyperlinkAttributesToElement,
  buildHyperlinkAnchorHtml,
  extractHyperlinkDataFromElement,
  getHyperlinkSyncLabelAr,
  getHyperlinkTypeLabelAr,
  sanitizeHyperlinkUrl,
} from '../../utils/paperDimensions';
import {
  unwrapPageFlowContainer,
  isFlowWrapperClass,
  normalizeEditorListsDirection,
  unwrapSpellcheckSpansInContainer,
  stripSpellcheckMarkupFromHtml,
} from '../../utils/wordHtmlNormalizer';
import { recalculateActiveKashidaBlocks } from '../../utils/paragraphAlignmentEngine';
import {
  pdfImportSessionManager,
  PdfRecoverySession
} from '../../utils/pdfTextExtractor';
import { 
  Plus, 
  Trash2, 
  Columns, 
  Palette, 
  Check, 
  AlignRight, 
  AlignCenter, 
  AlignLeft,
  AlignJustify,
  ChevronDown,
  Table as TableIcon,
  X,
  ArrowUp,
  ArrowDown,
  ArrowLeftRight,
  Move,
  WrapText,
  Crop,
  RotateCw,
  RotateCcw,
  Type,
  Layers,
  FileText,
  Sparkles,
  Pause,
  Image as ImageIcon,
  Loader2,
  Sliders,
  Link2,
  ExternalLink,
  Copy,
  Edit3
} from 'lucide-react';
import { getShapeCatalogItem, createShapeUid } from '../../utils/shapeCatalog';
import { InlineImageCanvasOverlay } from './InlineImageCanvasOverlay';
import {
  ActiveWordImageFormatState,
  ImageInteractiveToolMode,
  ImageShapeType,
  applyImageFormatStylesToElement,
  readImageFormatStateFromElement,
  smartRemoveImageBackground,
  cropImageByRectPercent,
  cropImageByPolygon,
  applyEraserMaskToImage,
} from '../../utils/imageProcessing';
import {
  WordAiDockedPanel,
  WordAiPanelTab,
  WordAiApplyMode,
} from './WordAiDockedPanel';
import { PlatformMiniWindow } from './PlatformMiniWindow';
import {
  type ExternalAiPlatformId,
  type StudioQuotaState,
  type StudioTargetScope,
  loadStudioQuotaState,
  pauseStudioQuotaTimer,
} from '../../utils/externalAiPlatforms';
import {
  ActiveWordTableFormatState,
  TableHAlign,
  TableVAlign,
  buildTableCellMatrix,
  getSelectedCellsInTable,
  readTableFormatStateFromElements,
  mergeTableCells,
  splitTableCell,
  splitTableAtRow,
  applyTableStylePreset,
  applyTableShading,
  applyTableCellAlignment,
  applyTableTextDirection,
  applyTableAutoFit,
  resizeTableBoxProportionally,
  adjustTableColumnDivider,
  adjustTableRowDivider,
} from '../../utils/tableProcessing';

export interface WordEditorAction {
  id: number;
  type: 'table' | 'image' | 'shape' | 'selectAll' | 'clipboard' | string;
  action: string;
  value?: string;
}

interface WordEditorProps {
  docState: WordDocumentState;
  onUpdateContent: (html: string) => void;
  editorRef: React.RefObject<HTMLDivElement | null>;
  onSelectTable?: (inTable: boolean) => void;
  onUpdateDoc?: (partial: Partial<WordDocumentState>) => void;
  lastAction?: WordEditorAction | null;
  activeTarget?: 'body' | 'header' | 'footer';
  onTargetFocus?: (target: 'body' | 'header' | 'footer') => void;
  isDarkMode?: boolean;
  isReadMode?: boolean;
  suppressSystemKeyboard?: boolean;
  onAddNewPage?: (position?: 'end' | 'cursor') => void;
  onInsertPageBreak?: () => void;
  onDeletePage?: (pageIndex?: number) => void;
  onSelectImage?: (inImage: boolean) => void;
  onActiveImageStateChange?: (state: ActiveWordImageFormatState | null) => void;
  onActiveTableStateChange?: (state: ActiveWordTableFormatState | null) => void;
  onUndo?: () => void;
  onRedo?: () => void;
  canUndo?: boolean;
  canRedo?: boolean;
  onExecCommand?: (command: string, value?: string) => void;
  activePdfSessionId?: string | null;
  onAppendPdfRecoveredHtml?: (html: string) => void;
  onDismissPdfSession?: () => void;
  isAiPanelOpen?: boolean;
  aiPanelTab?: WordAiPanelTab;
  aiPanelPreset?: string;
  aiPanelTriggerSeq?: number;
  onCloseAiPanel?: () => void;
  onApplyAiText?: (text: string, mode: WordAiApplyMode, isHtml?: boolean, targetPageIndex?: number) => void;
  onNewDocumentWithContent?: (title: string, contentHtml: string) => void;
  onSyncExternalAiStatus?: (msg: string) => void;
  savedSelectedText?: string;
  hasActiveSelectionOrParagraph?: boolean;
  onRestoreWordCaret?: () => void;
  openPlatformStudios?: Record<ExternalAiPlatformId, boolean>;
  focusedPlatformStudio?: ExternalAiPlatformId | null;
  studioResults?: Record<ExternalAiPlatformId, string>;
  onFocusPlatformStudio?: (platform: ExternalAiPlatformId) => void;
  onStudioResultChange?: (platform: ExternalAiPlatformId, text: string) => void;
  isPlatformMiniWindowOpen?: boolean;
  platformMiniWindowId?: ExternalAiPlatformId;
  onOpenPlatformMiniWindow?: (platform: ExternalAiPlatformId) => void;
  onClosePlatformMiniWindow?: (platform?: ExternalAiPlatformId) => void;
  sharedExternalAiResult?: string;
  onSharedExternalAiResultChange?: (text: string) => void;
  onLatestAiEnhancementChange?: (text: string) => void;
  onOpenHyperlinkModal?: (data: Partial<WordHyperlinkData> & { isEditing?: boolean }) => void;
  onNavigateHyperlink?: (data: WordHyperlinkData) => void;
  onBeforeWordMutate?: () => void;
}

export interface WordPageFooterProps {
  pageNumber: number;
  totalPages: number;
  formattedLabel?: string;
  position?: string;
  printable?: boolean;
  className?: string;
}

export const WordPageFooter: React.FC<WordPageFooterProps> = React.memo(({
  pageNumber,
  totalPages,
  formattedLabel,
  position = 'bottom-center',
  printable = false,
  className = '',
}) => {
  const justifyClass =
    position === 'bottom-right'
      ? 'justify-start'
      : position === 'bottom-left'
      ? 'justify-end'
      : 'justify-center';
  const labelText = formattedLabel && formattedLabel.trim()
    ? formattedLabel
    : `صفحة ${pageNumber} من ${totalPages}`;
  return (
    <div
      className={`absolute bottom-[2px] left-0 right-0 px-4 flex ${justifyClass} items-center text-[9.5px] leading-none text-slate-500 select-none ${printable ? '' : 'no-print'} pointer-events-none z-20 ${className}`}
      dir="rtl"
    >
      <span className={`font-bold px-2 py-0.5 rounded-full border shadow-2xs ${
        printable
          ? 'font-sans text-blue-700 bg-slate-100/95 border-slate-300/90'
          : 'font-mono text-slate-500 bg-slate-100/80 border-slate-200/80'
      }`}>
        {labelText}
      </span>
    </div>
  );
});

export const WordEditor: React.FC<WordEditorProps> = React.memo(({
  docState,
  onUpdateContent,
  editorRef,
  onSelectTable,
  onUpdateDoc,
  lastAction,
  activeTarget = 'body',
  onTargetFocus,
  isDarkMode = false,
  isReadMode = false,
  suppressSystemKeyboard = true,
  onAddNewPage,
  onInsertPageBreak,
  onDeletePage,
  onSelectImage,
  onActiveImageStateChange,
  onActiveTableStateChange,
  onUndo,
  canUndo = false,
  onExecCommand,
  activePdfSessionId,
  onAppendPdfRecoveredHtml,
  onDismissPdfSession,
  isAiPanelOpen = false,
  aiPanelTab = 'rewrite',
  aiPanelPreset,
  aiPanelTriggerSeq = 0,
  onCloseAiPanel,
  onApplyAiText,
  onNewDocumentWithContent,
  onSyncExternalAiStatus,
  savedSelectedText,
  hasActiveSelectionOrParagraph = false,
  onRestoreWordCaret,
  openPlatformStudios,
  focusedPlatformStudio = null,
  studioResults,
  onFocusPlatformStudio,
  onStudioResultChange,
  isPlatformMiniWindowOpen = false,
  platformMiniWindowId = 'gemini',
  onOpenPlatformMiniWindow,
  onClosePlatformMiniWindow,
  sharedExternalAiResult = '',
  onSharedExternalAiResultChange,
  onLatestAiEnhancementChange,
  onOpenHyperlinkModal,
  onNavigateHyperlink,
  onBeforeWordMutate,
}) => {
  const isUpdatingFromState = useRef(false);
  const lastSyncedHtmlRef = useRef<string>(docState.contentHtml || '');

  // Progressive PDF Recovery Session tracking
  const [pdfSessionTick, setPdfSessionTick] = useState(0);
  const [isAutoRecoveringPdf, setIsAutoRecoveringPdf] = useState(false);
  const pdfAutoStopRef = useRef(false);

  useEffect(() => {
    const unsub = pdfImportSessionManager.subscribe(() => {
      setPdfSessionTick((t) => t + 1);
    });
    return unsub;
  }, []);

  useEffect(() => {
    pdfAutoStopRef.current = true;
    setIsAutoRecoveringPdf(false);
  }, [activePdfSessionId]);

  const activePdfSession: PdfRecoverySession | null = useMemo(
    () => pdfImportSessionManager.getSession(activePdfSessionId),
    [activePdfSessionId, pdfSessionTick]
  );

  const handleRecoverNextPdfBatch = useCallback(async () => {
    if (!activePdfSessionId || !onAppendPdfRecoveredHtml) return;
    const res = await pdfImportSessionManager.processNextOcrBatch(activePdfSessionId, 6);
    if (res.html) {
      onAppendPdfRecoveredHtml(res.html);
    }
  }, [activePdfSessionId, onAppendPdfRecoveredHtml]);

  const handleToggleAutoRecoverAllPdf = useCallback(async () => {
    if (!activePdfSessionId || !onAppendPdfRecoveredHtml) return;
    if (isAutoRecoveringPdf) {
      pdfAutoStopRef.current = true;
      setIsAutoRecoveringPdf(false);
      return;
    }
    pdfAutoStopRef.current = false;
    setIsAutoRecoveringPdf(true);
    try {
      while (!pdfAutoStopRef.current) {
        const curr = pdfImportSessionManager.getSession(activePdfSessionId);
        if (!curr || curr.pendingPageNumbers.length === 0) break;
        const res = await pdfImportSessionManager.processNextOcrBatch(activePdfSessionId, 6);
        if (res.html) {
          onAppendPdfRecoveredHtml(res.html);
        }
        if (res.error || res.processedCount === 0) break;
      }
    } finally {
      setIsAutoRecoveringPdf(false);
    }
  }, [activePdfSessionId, isAutoRecoveringPdf, onAppendPdfRecoveredHtml]);

  const handleRenderRemainingPdfImages = useCallback(async () => {
    if (!activePdfSessionId || !onAppendPdfRecoveredHtml) return;
    const res = await pdfImportSessionManager.renderRemainingBatchAsImages(activePdfSessionId, 10);
    if (res.html) {
      onAppendPdfRecoveredHtml(res.html);
    }
  }, [activePdfSessionId, onAppendPdfRecoveredHtml]);

  // Page Deletion state
  const [pageToDelete, setPageToDelete] = useState<number | null>(null);
  const showPageBreaks = docState.showPageBreaks !== false && docState.viewLayoutMode !== 'continuous' && !isReadMode;

  

  // Direct In-place Header and Footer Editable Refs
  const headerRef = useRef<HTMLDivElement>(null);
  const footerRef = useRef<HTMLDivElement>(null);

  // Integrated Table Selection, Multi-Cell Range, Bottom-Left Resize Handle & Border Divider Drag State (Zero Floating Toolbar)
  const [activeTableNode, setActiveTableNode] = useState<HTMLTableElement | null>(null);
  const [activeCellNode, setActiveCellNode] = useState<HTMLTableCellElement | null>(null);
  const [selectedTableCells, setSelectedTableCells] = useState<HTMLTableCellElement[]>([]);
  const [cellSelectionMode, setCellSelectionMode] = useState<boolean>(false);
  const cellSelectionAnchorRef = useRef<HTMLTableCellElement | null>(null);
  const miniWindowContainerRef = useRef<HTMLDivElement | null>(null);
  const [activeTableBox, setActiveTableBox] = useState<{
    top: number;
    left: number;
    width: number;
    height: number;
    isRtl: boolean;
    colDividers: Array<{ colIndex: number; x: number }>;
    rowDividers: Array<{ rowIndex: number; y: number }>;
    selectedCellRects: Array<{ top: number; left: number; width: number; height: number }>;
  } | null>(null);
  const [tableDragReadout, setTableDragReadout] = useState<{ width: number; height: number } | null>(null);
  const tableDragSessionRef = useRef<{
    type: 'resize-table' | 'col-divider' | 'row-divider';
    table: HTMLTableElement;
    startX: number;
    startY: number;
    lastClientX: number;
    origWidth: number;
    origHeight: number;
    origRowHeight: number;
    colIndex: number;
    rowIndex: number;
    isRtl: boolean;
    maxWidthPx: number;
    maxHeightPx: number;
    zoomScale: number;
    hasMoved: boolean;
  } | null>(null);

  // Image Integrated Controls, Interactive Drag/Resize, Smart Snap Lines & Canvas Editing
  const [activeImageNode, setActiveImageNode] = useState<HTMLImageElement | null>(null);
  // Desktop-Word Hyperlink floating popover & active link tracking
  const [activeLinkNode, setActiveLinkNode] = useState<HTMLAnchorElement | null>(null);
  const activeLinkNodeRef = useRef<HTMLAnchorElement | null>(null);
  activeLinkNodeRef.current = activeLinkNode;
  const [activeLinkData, setActiveLinkData] = useState<WordHyperlinkData | null>(null);
  const [activeLinkBox, setActiveLinkBox] = useState<{ top: number; left: number; width: number } | null>(null);
  const [linkCopiedFeedback, setLinkCopiedFeedback] = useState(false);

  const updateActiveLinkPopover = useCallback((anchor: HTMLAnchorElement | null) => {
    if (!anchor || !anchor.isConnected) {
      setActiveLinkNode(null);
      setActiveLinkData(null);
      setActiveLinkBox(null);
      return;
    }
    const rect = anchor.getBoundingClientRect();
    const popWidth = Math.min(340, Math.max(220, window.innerWidth - 24));
    const centeredLeft = rect.left + rect.width / 2 - popWidth / 2;
    const clampedLeft = Math.max(12, Math.min(window.innerWidth - popWidth - 12, centeredLeft));
    const preferBelow = rect.bottom + 54 < window.innerHeight;
    const top = preferBelow ? rect.bottom + 6 : Math.max(12, rect.top - 50);

    setActiveLinkNode(anchor);
    setActiveLinkData(extractHyperlinkDataFromElement(anchor));
    setActiveLinkBox({ top, left: clampedLeft, width: popWidth });
  }, []);

  const findAnchorAtSelectionOrTarget = useCallback((target?: EventTarget | null): HTMLAnchorElement | null => {
    const el = target instanceof HTMLElement ? target : (target instanceof Node ? target.parentElement : null);
    const fromTarget = el?.closest?.('a[href], a[data-word-hyperlink="true"]') as HTMLAnchorElement | null;
    if (fromTarget && fromTarget.closest('[data-word-target="body"]')) {
      return fromTarget;
    }
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && sel.anchorNode) {
      const anchorEl =
        sel.anchorNode.nodeType === Node.ELEMENT_NODE
          ? (sel.anchorNode as HTMLElement)
          : sel.anchorNode.parentElement;
      const fromSel = anchorEl?.closest?.('a[href], a[data-word-hyperlink="true"]') as HTMLAnchorElement | null;
      if (fromSel && fromSel.closest('[data-word-target="body"]')) {
        return fromSel;
      }
    }
    return null;
  }, []);

  const handleOpenHyperlinkTarget = useCallback((data: WordHyperlinkData) => {
    if (onNavigateHyperlink) {
      onNavigateHyperlink(data);
      return;
    }
    const checked = sanitizeHyperlinkUrl(data.url);
    if (!checked.isSafe || !checked.safeUrl) return;
    if (checked.safeUrl.startsWith('#')) {
      const id = checked.safeUrl.slice(1);
      const targetPageMatch = id.match(/^word-page-(\d+)$/i);
      if (targetPageMatch) {
        const idx = Math.max(0, Number(targetPageMatch[1]) - 1);
        const pageEl = pageRefs.current[idx];
        pageEl?.scrollIntoView({ behavior: 'smooth', block: 'center' });
        return;
      }
      const el = document.getElementById(id);
      if (el) {
        el.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
      return;
    }
    if (/^https?:|^mailto:|^tel:/i.test(checked.safeUrl)) {
      const tempA = document.createElement('a');
      tempA.href = checked.safeUrl;
      tempA.target = '_blank';
      tempA.rel = 'noopener noreferrer';
      document.body.appendChild(tempA);
      tempA.click();
      tempA.remove();
    }
  }, [onNavigateHyperlink]);

  const handleRemoveActiveHyperlink = useCallback((targetAnchor?: HTMLAnchorElement | null) => {
    const anchor = targetAnchor || activeLinkNodeRef.current;
    if (!anchor || !anchor.isConnected || !anchor.parentNode) return;
    const hostBody = anchor.closest('[data-word-target="body"]') as HTMLElement | null;
    const pageIdx = hostBody ? pageRefs.current.findIndex((el) => el === hostBody) : activeFocusedPageIdxRef.current;
    const parent = anchor.parentNode;
    const firstChild = anchor.firstChild;
    while (anchor.firstChild) {
      parent.insertBefore(anchor.firstChild, anchor);
    }
    parent.removeChild(anchor);
    if (parent instanceof HTMLElement) {
      parent.normalize();
    }
    if (firstChild) {
      try {
        const sel = window.getSelection();
        if (sel) {
          const r = document.createRange();
          r.selectNodeContents(firstChild);
          r.collapse(false);
          sel.removeAllRanges();
          sel.addRange(r);
        }
      } catch {}
    }
    setActiveLinkNode(null);
    setActiveLinkData(null);
    setActiveLinkBox(null);
    syncLinkedDocumentFlow(pageIdx >= 0 ? pageIdx : 0, true);
  }, []);

  useEffect(() => {
    if (!activeLinkNode) return;
    const reposition = () => {
      if (!activeLinkNode.isConnected) {
        setActiveLinkNode(null);
        setActiveLinkData(null);
        setActiveLinkBox(null);
        return;
      }
      updateActiveLinkPopover(activeLinkNode);
    };
    window.addEventListener('resize', reposition);
    window.addEventListener('scroll', reposition, true);
    return () => {
      window.removeEventListener('resize', reposition);
      window.removeEventListener('scroll', reposition, true);
    };
  }, [activeLinkNode, updateActiveLinkPopover]);
  const [imageToolMode, setImageToolMode] = useState<ImageInteractiveToolMode>('none');
  const [cropBounds, setCropBounds] = useState<{ top: number; right: number; bottom: number; left: number }>({
    top: 6,
    right: 6,
    bottom: 6,
    left: 6,
  });
  const [polygonPoints, setPolygonPoints] = useState<Array<{ x: number; y: number }>>([]);
  const [brushSize, setBrushSize] = useState<number>(22);
  const [brushHardness, setBrushHardness] = useState<number>(80);
  const imageStrokeCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const imageHistoryMapRef = useRef<
    WeakMap<
      HTMLImageElement,
      {
        past: Array<{ src: string; style: string; attrs: Record<string, string> }>;
        future: Array<{ src: string; style: string; attrs: Record<string, string> }>;
        originalSrc: string;
      }
    >
  >(new WeakMap());

  const [activeImageBox, setActiveImageBox] = useState<{
    top: number;
    left: number;
    width: number;
    height: number;
    isFree: boolean;
    rotationDeg: number;
    aspectLocked: boolean;
    hideBgPreview: boolean;
  } | null>(null);
  const [snapLines, setSnapLines] = useState<{
    verticalX: number | null;
    horizontalY: number | null;
    pageTop: number;
    pageLeft: number;
    pageWidth: number;
    pageHeight: number;
  } | null>(null);
  const [dropIndicatorRect, setDropIndicatorRect] = useState<{
    top: number;
    left: number;
    width: number;
  } | null>(null);
  const imageDragSessionRef = useRef<{
    type: 'move-free' | 'move-flow' | 'resize';
    handle?: 'nw' | 'ne' | 'sw' | 'se' | 'n' | 's' | 'w' | 'e';
    img: HTMLImageElement;
    startX: number;
    startY: number;
    startWidth: number;
    startHeight: number;
    aspectRatio: number;
    aspectLocked: boolean;
    startLeft: number;
    startTop: number;
    pageEl: HTMLElement;
    zoomScale: number;
    hasMoved: boolean;
    dropTargetBlock: HTMLElement | null;
    dropPosition: 'before' | 'after';
    lastLiveBlock?: HTMLElement | null;
    lastLivePos?: 'before' | 'after';
  } | null>(null);

  // Interactive Word Shapes & Text Boxes Selection, Drag, Resize, Rotate & Contextual Controls
  const [activeShapeNode, setActiveShapeNode] = useState<HTMLDivElement | null>(null);
  const [activeShapeBox, setActiveShapeBox] = useState<{
    top: number;
    left: number;
    width: number;
    height: number;
    rotationDeg: number;
    isFree: boolean;
    hasText: boolean;
    canEditText: boolean;
    fillColor: string;
    strokeColor: string;
    wrapMode: string;
  } | null>(null);
  const [shapeRotateReadout, setShapeRotateReadout] = useState<number | null>(null);
  const shapeDragSessionRef = useRef<{
    type: 'move-free' | 'move-flow' | 'resize' | 'rotate';
    handle?: 'nw' | 'ne' | 'sw' | 'se' | 'n' | 's' | 'w' | 'e';
    shapeEl: HTMLDivElement;
    visualEl: HTMLElement | null;
    startX: number;
    startY: number;
    startWidth: number;
    startHeight: number;
    startVisualHeight: number;
    startLeft: number;
    startTop: number;
    centerX?: number;
    centerY?: number;
    startAngleDeg?: number;
    startRotateDeg?: number;
    pageEl: HTMLElement;
    zoomScale: number;
    hasMoved: boolean;
    dropTargetBlock: HTMLElement | null;
    dropPosition: 'before' | 'after';
    lastLiveBlock?: HTMLElement | null;
    lastLivePos?: 'before' | 'after';
  } | null>(null);

  const pageCountRef = useRef<number>(1);
  const emitActiveImageState = useCallback(
    (
      img: HTMLImageElement | null,
      overrideToolMode?: ImageInteractiveToolMode,
      overrideBrushSize?: number,
      overrideBrushHardness?: number
    ) => {
      if (!onActiveImageStateChange) return;
      if (!img || !img.isConnected) {
        onActiveImageStateChange(null);
        return;
      }
      const hist = imageHistoryMapRef.current.get(img);
      const pageEl = img.closest('[data-doc-editor="true"]');
      const currentPageIdx = Math.max(
        0,
        pageRefs.current.findIndex((p) => p === pageEl)
      );
      const st = readImageFormatStateFromElement(img, {
        toolMode: overrideToolMode ?? imageToolMode,
        brushSize: overrideBrushSize ?? brushSize,
        brushHardness: overrideBrushHardness ?? brushHardness,
        canUndo: Boolean(hist && hist.past.length > 0),
        canRedo: Boolean(hist && hist.future.length > 0),
        pageCount: pageCountRef.current,
        currentPageIdx,
      });
      onActiveImageStateChange(st);
    },
    [onActiveImageStateChange, imageToolMode, brushSize, brushHardness]
  );

  useEffect(() => {
    if (onSelectImage) {
      onSelectImage(Boolean(activeImageNode));
    }
    if (!activeImageNode) {
      setImageToolMode('none');
      setPolygonPoints([]);
      onActiveImageStateChange?.(null);
    } else {
      emitActiveImageState(activeImageNode);
    }
  }, [activeImageNode, onSelectImage, onActiveImageStateChange, emitActiveImageState]);

  // Spell Checker state & handlers
  const isSpellCheckActive = docState.spellCheckEnabled !== false;
  const [spellCheckTick, setSpellCheckTick] = useState<number>(0);
  const [spellMenu, setSpellMenu] = useState<{
    show: boolean;
    x: number;
    y: number;
    word: string;
    suggestions: string[];
    explanation?: string;
    type?: string;
    targetNode?: HTMLElement;
  }>({ show: false, x: 0, y: 0, word: '', suggestions: [] });

  useEffect(() => {
    const handleDictUpdate = (ev: Event) => {
      const detail = (ev as CustomEvent<{ word?: string; action?: string }>).detail;
      if (detail?.word && (detail.action === 'add' || detail.action === 'ignore')) {
        unwrapMatchingSpellcheckWordsInDom(detail.word);
      }
      setSpellCheckTick((v) => v + 1);
    };
    window.addEventListener('custom-arabic-dictionary-updated', handleDictUpdate);
    return () => window.removeEventListener('custom-arabic-dictionary-updated', handleDictUpdate);
  }, []);

  useEffect(() => {
    if (isSpellCheckActive) return;
    setSpellMenu((prev) => (prev.show ? { ...prev, show: false } : prev));
    const containers = new Set<HTMLElement>();
    if (editorRef.current) containers.add(editorRef.current);
    pageRefs.current.forEach((el) => {
      if (el) containers.add(el);
    });
    containers.forEach((el) => {
      unwrapSpellcheckSpansInContainer(el);
    });
  }, [isSpellCheckActive, editorRef]);

  const handleApplySpellSuggestion = (suggestion: string) => {
    if (spellMenu.targetNode && spellMenu.targetNode.parentNode) {
      const parent = spellMenu.targetNode.parentNode;
      const hostPage = spellMenu.targetNode.closest('[data-word-target="body"]') as HTMLElement | null;
      const pageIdx = hostPage ? pageRefs.current.findIndex((el) => el === hostPage) : activeFocusedPageIdxRef.current;
      const cleanSuggestion = stripInternalZeroWidthArabic(suggestion);
      onBeforeWordMutate?.();
      const textNode = document.createTextNode(cleanSuggestion);
      parent.replaceChild(textNode, spellMenu.targetNode);
      parent.normalize();
      syncLinkedDocumentFlow(pageIdx >= 0 ? pageIdx : activeFocusedPageIdxRef.current, true);
      setSpellCheckTick((v) => v + 1);
    }
    setSpellMenu({ show: false, x: 0, y: 0, word: '', suggestions: [] });
  };

  const handleFixAllSplitArabicWords = () => {
    const containers = new Set<HTMLElement>();
    pageRefs.current.forEach((el) => {
      if (el) containers.add(el);
    });
    if (containers.size === 0 && editorRef.current) {
      containers.add(editorRef.current);
    }
    if (containers.size === 0) {
      setSpellMenu({ show: false, x: 0, y: 0, word: '', suggestions: [] });
      return;
    }

    onBeforeWordMutate?.();
    let totalFixed = 0;

    containers.forEach((container) => {
      unwrapSpellcheckSpansInContainer(container);

      // Reset any non-zero inline letter-spacing on RTL/Arabic blocks inside document pages
      if (container.style.letterSpacing && container.style.letterSpacing !== '0px' && container.style.letterSpacing !== 'normal') {
        const containerDir = container.getAttribute('dir') || docState.direction || 'rtl';
        if (containerDir !== 'ltr') {
          container.style.letterSpacing = '0px';
        }
      }
      const styledEls = container.querySelectorAll('[style*="letter-spacing"]') as NodeListOf<HTMLElement>;
      styledEls.forEach((el) => {
        const elDir = el.getAttribute('dir') || el.closest('[dir]')?.getAttribute('dir') || docState.direction || 'rtl';
        const txt = el.textContent || '';
        const hasArabic = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/.test(txt);
        if (elDir === 'rtl' || hasArabic) {
          el.style.letterSpacing = '0px';
          el.style.fontVariantLigatures = 'normal common-ligatures contextual';
          el.style.fontFeatureSettings = '"kern" 1, "liga" 1, "calt" 1';
        }
      });

      const textNodes: Text[] = [];
      const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT, null);
      let n: Node | null;
      while ((n = walker.nextNode())) {
        if (n.nodeType !== Node.TEXT_NODE || !n.nodeValue) continue;
        const parent = n.parentElement;
        if (!parent) continue;
        if (parent.closest('a, code, pre, svg, [data-word-caret], [data-page-break]')) continue;
        textNodes.push(n as Text);
      }

      for (const tn of textNodes) {
        const original = tn.nodeValue || '';
        const zwCleaned = stripInternalZeroWidthArabic(original);
        const splitFixed = fixSplitArabicWordsInText(zwCleaned);
        if (splitFixed.text !== original) {
          tn.nodeValue = splitFixed.text;
          totalFixed += Math.max(1, splitFixed.fixedCount);
        }
      }

      container.normalize();
    });

    if (totalFixed > 0 || containers.size > 0) {
      syncLinkedDocumentFlow(activeFocusedPageIdxRef.current, true);
    }
    setSpellMenu({ show: false, x: 0, y: 0, word: '', suggestions: [] });
    setSpellCheckTick((v) => v + 1);
  };

  const handleAddToDictionary = (wordToAdd: string) => {
    addWordToDictionary(wordToAdd);
    if (spellMenu.targetNode && spellMenu.targetNode.parentNode && spellMenu.targetNode.classList.contains('spellcheck-error')) {
      const textNode = document.createTextNode(spellMenu.targetNode.textContent || wordToAdd);
      spellMenu.targetNode.parentNode.replaceChild(textNode, spellMenu.targetNode);
    }
    setSpellMenu({ show: false, x: 0, y: 0, word: '', suggestions: [] });
    setSpellCheckTick((v) => v + 1);
  };

  const handleIgnoreWord = (wordToIgnore: string) => {
    ignoreWordLocally(wordToIgnore);
    if (spellMenu.targetNode && spellMenu.targetNode.parentNode && spellMenu.targetNode.classList.contains('spellcheck-error')) {
      const textNode = document.createTextNode(spellMenu.targetNode.textContent || wordToIgnore);
      spellMenu.targetNode.parentNode.replaceChild(textNode, spellMenu.targetNode);
    }
    setSpellMenu({ show: false, x: 0, y: 0, word: '', suggestions: [] });
    setSpellCheckTick((v) => v + 1);
  };

  const handleEditorClick = (e: React.MouseEvent) => {
    handleSelectionOrClick(e);
    const linkTarget = (e.target as HTMLElement)?.closest?.('a[href], a[data-word-hyperlink="true"]') as HTMLAnchorElement | null;
    if (linkTarget && linkTarget.closest('[data-word-target="body"]')) {
      const linkData = extractHyperlinkDataFromElement(linkTarget);
      if (e.ctrlKey || e.metaKey || isReadMode) {
        e.preventDefault();
        e.stopPropagation();
        handleOpenHyperlinkTarget(linkData);
        return;
      }
      // Keep normal editing intact — just surface the Word-style floating link bar
      updateActiveLinkPopover(linkTarget);
    } else if (!(e.target as HTMLElement)?.closest?.('.word-hyperlink-popover')) {
      if (activeLinkNode) {
        setActiveLinkNode(null);
        setActiveLinkData(null);
        setActiveLinkBox(null);
      }
    }
    const target = (e.target as HTMLElement).closest('.spellcheck-error') as HTMLElement;
    if (target) {
      e.stopPropagation();
      const word = target.getAttribute('data-word') || target.textContent || '';
      const suggestionsStr = target.getAttribute('data-suggestions') || '';
      const explanation = target.getAttribute('data-explanation') || '';
      const type = target.getAttribute('data-type') || 'spelling';
      const suggestions = suggestionsStr ? suggestionsStr.split('|') : ['تصحيح إملائي'];
      const rect = target.getBoundingClientRect();
      setSpellMenu({
        show: true,
        x: rect.left,
        y: rect.bottom + 6,
        word,
        suggestions,
        explanation,
        type,
        targetNode: target,
      });
    } else {
      if (spellMenu.show) {
        setSpellMenu(prev => ({ ...prev, show: false }));
      }
    }
  };

  // Idle-debounced spell check highlight pass (never blocks active typing or mutates the caret text node)
  useEffect(() => {
    if (!isSpellCheckActive || isUpdatingFromState.current) return;
    if ((docState.contentHtml?.length || 0) > 250_000) return;

    let cancelled = false;
    const runSpellPass = () => {
      if (cancelled || !isSpellCheckActive || isUpdatingFromState.current) return;
      const sel = window.getSelection();
      const activeCaretNode = sel && sel.rangeCount > 0 ? sel.getRangeAt(0).startContainer : null;

      const containers = new Set<HTMLElement>();
      if (editorRef.current) containers.add(editorRef.current);
      pageRefs.current.forEach((el) => {
        if (el) containers.add(el);
      });
      if (containers.size === 0) return;

      const textNodes: Text[] = [];
      containers.forEach((container) => {
        const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT, null);
        let n: Node | null;
        while ((n = walker.nextNode()) && textNodes.length < 320) {
          if (n.nodeType !== Node.TEXT_NODE || !n.nodeValue?.trim()) continue;
          if (n === activeCaretNode) continue;
          const parent = n.parentElement;
          if (!parent) continue;
          if (
            parent.closest(
              'a, code, pre, svg, .spellcheck-error, .arabic-spell-error, .grammar-error, [data-word-caret], [data-page-break]'
            )
          ) {
            continue;
          }
          textNodes.push(n as Text);
        }
      });

      const tokenRegex = new RegExp(
        `[${ARABIC_FULL_LETTER_CLASS}${ARABIC_DIACRITIC_CLASS}${ARABIC_ZW_CLASS}]+|[A-Za-z]+`,
        'g'
      );

      for (const textNode of textNodes) {
        if (cancelled) break;
        const text = textNode.nodeValue || '';
        if (!text.trim() || !textNode.parentNode) continue;

        type SpellHighlightRange = {
          start: number;
          end: number;
          token: string;
          suggestions: string[];
          explanation: string;
          type: string;
          title: string;
        };

        const ranges: SpellHighlightRange[] = [];
        const isOverlapping = (s: number, e: number) => ranges.some((r) => s < r.end && e > r.start);

        // 1) Detect split / disconnected Arabic words first (including zero-width breaks)
        const splitMatches = findSplitArabicWordsInText(text);
        for (const sm of splitMatches) {
          if (isWordIgnoredOrInDictionary(sm.original) || isOverlapping(sm.start, sm.end)) continue;
          ranges.push({
            start: sm.start,
            end: sm.end,
            token: sm.original,
            suggestions: [sm.suggestion],
            explanation: sm.explanation,
            type: 'split-word',
            title: `كلمة عربية مقطّعة — انقر للدمج الفوري: ${sm.suggestion}`,
          });
        }

        // 2) Full-word spelling/grammar check (never slicing an Arabic word mid-word)
        tokenRegex.lastIndex = 0;
        let match: RegExpExecArray | null;
        while ((match = tokenRegex.exec(text)) !== null) {
          const token = match[0];
          const startIdx = match.index;
          const endIdx = startIdx + token.length;
          if (isOverlapping(startIdx, endIdx)) continue;
          if (token.length <= 1 || isWordIgnoredOrInDictionary(token)) continue;
          const errors = checkTextSpelling(token);
          if (errors.length === 0) continue;

          ranges.push({
            start: startIdx,
            end: endIdx,
            token,
            suggestions: errors[0].suggestions,
            explanation: errors[0].explanation || '',
            type: errors[0].type || 'spelling',
            title:
              errors[0].type === 'split-word'
                ? `كلمة عربية مقطّعة — انقر للدمج الفوري: ${errors[0].suggestions[0] || ''}`
                : 'خطأ إملائي/لغوي: انقر للتصحيح والاقتراحات',
          });
        }

        if (ranges.length === 0 || !textNode.parentNode) continue;
        ranges.sort((a, b) => a.start - b.start);

        let lastIndex = 0;
        const frag = document.createDocumentFragment();
        for (const r of ranges) {
          if (r.start < lastIndex) continue;
          if (r.start > lastIndex) {
            frag.appendChild(document.createTextNode(text.slice(lastIndex, r.start)));
          }
          const errSpan = document.createElement('span');
          errSpan.className = 'spellcheck-error';
          errSpan.setAttribute('data-word', r.token);
          errSpan.setAttribute('data-suggestions', r.suggestions.join('|'));
          errSpan.setAttribute('data-explanation', r.explanation);
          errSpan.setAttribute('data-type', r.type);
          errSpan.title = r.title;
          errSpan.textContent = r.token;
          frag.appendChild(errSpan);
          lastIndex = r.end;
        }

        if (lastIndex < text.length) {
          frag.appendChild(document.createTextNode(text.slice(lastIndex)));
        }
        textNode.parentNode.replaceChild(frag, textNode);
      }
    };

    let idleHandle: number | null = null;
    const timer = setTimeout(() => {
      if (typeof window !== 'undefined' && 'requestIdleCallback' in window) {
        idleHandle = window.requestIdleCallback(runSpellPass, { timeout: 600 });
      } else {
        runSpellPass();
      }
    }, 900);

    return () => {
      cancelled = true;
      clearTimeout(timer);
      if (idleHandle !== null && typeof window !== 'undefined' && 'cancelIdleCallback' in window) {
        window.cancelIdleCallback(idleHandle);
      }
    };
  }, [docState.contentHtml, isSpellCheckActive, spellCheckTick, editorRef]);

  // Multi-Page Full Document Selection State
  const [isAllPagesSelected, setIsAllPagesSelected] = useState<boolean>(false);
  const longPressTimerRef = useRef<any>(null);

  const pageRefs = useRef<(HTMLDivElement | null)[]>([]);
  const pageShellRefs = useRef<(HTMLDivElement | null)[]>([]);
  const [visiblePageIndices, setVisiblePageIndices] = useState<Set<number>>(() => new Set([0, 1, 2]));
  const [activeFocusedPageIdx, setActiveFocusedPageIdx] = useState<number>(0);
  const [fontsVersion, setFontsVersion] = useState(0);

  useEffect(() => {
    if (typeof document === 'undefined' || !('fonts' in document)) return;
    let cancelled = false;
    const bumpFonts = () => {
      if (!cancelled) {
        clearUnifiedPaginationCache();
        setFontsVersion((v) => v + 1);
      }
    };
    document.fonts.ready.then(bumpFonts).catch(() => {});
    document.fonts.addEventListener?.('loadingdone', bumpFonts);
    return () => {
      cancelled = true;
      document.fonts.removeEventListener?.('loadingdone', bumpFonts);
    };
  }, []);

  // Unified mathematical dimensions, scale, margins and capacity
  const effectivePaperSize = (docState as any).pageSize || docState.paperSize || 'A4';
  const effectiveCustomMargins = useMemo(() => {
    const custom = docState.customMargins;
    const mtb = (docState as any).marginTopBottom !== undefined ? parseFloat(String((docState as any).marginTopBottom)) : undefined;
    const mlr = (docState as any).marginLeftRight !== undefined ? parseFloat(String((docState as any).marginLeftRight)) : undefined;

    if (mtb !== undefined || mlr !== undefined) {
      return {
        top: mtb !== undefined && !isNaN(mtb) ? mtb : (custom?.top ?? 0.5),
        bottom: mtb !== undefined && !isNaN(mtb) ? mtb : (custom?.bottom ?? 0.5),
        left: mlr !== undefined && !isNaN(mlr) ? mlr : (custom?.left ?? 0.5),
        right: mlr !== undefined && !isNaN(mlr) ? mlr : (custom?.right ?? 0.5),
      };
    }
    return custom;
  }, [(docState as any).marginTopBottom, (docState as any).marginLeftRight, docState.customMargins]);

  const effectiveMargins = ((docState as any).marginTopBottom !== undefined || (docState as any).marginLeftRight !== undefined)
    ? 'custom'
    : docState.margins;

  const effectiveShowHeader = docState.showHeader !== false;

  const effectiveShowFooter = docState.showFooter !== false;

  const paperMetrics = useMemo(() => {
    return resolveWordDocumentMetrics(docState, {
      paperSize: effectivePaperSize,
      orientation: docState.orientation,
      zoom: docState.zoom,
      margins: effectiveMargins,
      customMargins: effectiveCustomMargins,
      showHeader: effectiveShowHeader,
      showFooter: effectiveShowFooter,
    });
  }, [
    effectivePaperSize,
    docState.orientation,
    docState.zoom,
    effectiveMargins,
    effectiveCustomMargins,
    effectiveShowHeader,
    effectiveShowFooter,
    docState.showBorders,
    docState.borderStyle,
    docState.fontSize,
    docState.lineSpacing,
    docState.linesPerPage,
    docState.fontFamily,
    docState.fontWeight,
    docState.wordSpacing,
    docState.wordSpacingUnit,
    docState.letterSpacing,
    docState.letterSpacingUnit,
    docState.paragraphSpacingBefore,
    docState.paragraphSpacingAfter,
    docState.firstLineIndent,
    docState.textAlign,
    docState.direction,
  ]);

  const isLandscape = paperMetrics.isLandscape;
  const pageWidthCm = paperMetrics.widthCm;
  const pageHeightCm = paperMetrics.heightCm;

  const unifiedLayout = useMemo(() => {
    return getUnifiedPageLayout(toPaperMetrics(paperMetrics));
  }, [paperMetrics]);

  const isWebMode = docState.viewLayoutMode === 'continuous' || docState.showPageBreaks === false;

  // Incremental Pagination Cache for O(1) mid-page typing updates (zero sandbox re-measurement when boundaries don't move)
  const incrementalPaginationRef = useRef<{
    contentHtml: string;
    metricsSig: string;
    pages: string[];
    manualBreakAfter: boolean[];
  } | null>(null);
  const paperMetricsSig = useMemo(
    () =>
      [
        paperMetrics.paperSize,
        paperMetrics.isLandscape ? 'L' : 'P',
        paperMetrics.printableWidthPx,
        paperMetrics.printableHeightPx,
        paperMetrics.marginsCm.top,
        paperMetrics.marginsCm.bottom,
        paperMetrics.marginsCm.left,
        paperMetrics.marginsCm.right,
        paperMetrics.headerHeightCm,
        paperMetrics.footerHeightCm,
        paperMetrics.capacity.fontFamily,
        paperMetrics.capacity.fontWeight,
        paperMetrics.capacity.fontSizePt,
        paperMetrics.capacity.lineSpacing,
        paperMetrics.capacity.wordSpacingCss,
        paperMetrics.capacity.letterSpacingCss,
        paperMetrics.capacity.paragraphSpacingBeforePt,
        paperMetrics.capacity.paragraphSpacingAfterPt,
        paperMetrics.capacity.firstLineIndentCss,
        paperMetrics.capacity.textAlign,
        paperMetrics.capacity.direction,
        fontsVersion,
      ].join('|'),
    [paperMetrics, fontsVersion]
  );

  // Unified Document Pages + Manual Break Metadata
  const paginationMeta = useMemo(() => {
    if (isWebMode) {
      const mergedHtml = mergeLinkedFlowHtml(docState.contentHtml || '');
      return {
        pages: [mergedHtml || '<p><br></p>'],
        manualBreakAfter: [false],
      };
    }
    const inc = incrementalPaginationRef.current;
    if (inc && inc.metricsSig === paperMetricsSig && inc.contentHtml === (docState.contentHtml || '')) {
      return {
        pages: inc.pages,
        manualBreakAfter: inc.manualBreakAfter,
      };
    }
    return calculateUnifiedDocumentPagesWithMeta(docState.contentHtml, paperMetrics);
  }, [docState.contentHtml, paperMetrics, paperMetricsSig, fontsVersion, isWebMode]);

  const unifiedPages = paginationMeta.pages;
  const manualBreakAfter = paginationMeta.manualBreakAfter;
  pageCountRef.current = Math.max(1, unifiedPages.length);

  const handleContextMenuEvent = (e: React.MouseEvent) => {
    const target = (e.target as HTMLElement).closest('.spellcheck-error') as HTMLElement;
    if (target) {
      e.preventDefault();
      e.stopPropagation();
      const word = target.getAttribute('data-word') || target.textContent || '';
      const suggestionsStr = target.getAttribute('data-suggestions') || '';
      const explanation = target.getAttribute('data-explanation') || '';
      const type = target.getAttribute('data-type') || 'spelling';
      const suggestions = suggestionsStr ? suggestionsStr.split('|') : ['تصحيح إملائي'];
      setSpellMenu({
        show: true,
        x: e.clientX,
        y: e.clientY + 6,
        word,
        suggestions,
        explanation,
        type,
        targetNode: target,
      });
      return;
    }
  };

  const handleDeselectAll = useCallback(() => {
    setIsAllPagesSelected(false);
    pageRefs.current.forEach((el) => {
      if (el) {
        el.removeAttribute('data-all-selected');
        el.classList.remove('word-page-selected-all');
      }
    });
    if (editorRef.current) {
      editorRef.current.removeAttribute('data-all-selected');
      editorRef.current.classList.remove('word-page-selected-all');
    }
  }, [editorRef]);

  const buildFullDocumentCopyPayload = useCallback(() => {
    const chunks = unifiedPages.map((slice, idx) => {
      const el = pageRefs.current[idx] || (idx === 0 ? editorRef.current : null);
      return el ? el.innerHTML : slice;
    });
    const fullHtml = reassembleLinkedDocumentHtml(chunks, manualBreakAfter, MANUAL_PAGE_BREAK_HTML);
    const temp = document.createElement('div');
    temp.innerHTML = fullHtml;
    temp.querySelectorAll('[data-word-caret="1"]').forEach((n) => n.remove());
    unwrapSpellcheckSpansInContainer(temp);
    const text = (temp.innerText || temp.textContent || '').replace(/[\u200B\uFEFF]/g, '');
    return { fullHtml: temp.innerHTML, text };
  }, [unifiedPages, manualBreakAfter, editorRef]);

  const writeRichClipboardPayload = async (htmlText: string, plainText: string) => {
    try {
      if (plainText) {
        localStorage.setItem('word_internal_clipboard', plainText);
        addClipboardHistoryItem(plainText, 'word');
      }
      if (htmlText) {
        localStorage.setItem('word_internal_clipboard_html', htmlText);
      } else {
        localStorage.removeItem('word_internal_clipboard_html');
      }
    } catch {}

    try {
      if (htmlText && navigator.clipboard?.write && typeof ClipboardItem !== 'undefined') {
        await navigator.clipboard.write([
          new ClipboardItem({
            'text/html': new Blob([htmlText], { type: 'text/html' }),
            'text/plain': new Blob([plainText || ''], { type: 'text/plain' }),
          }),
        ]);
        return;
      }
    } catch {}

    try {
      if (plainText && navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(plainText);
      }
    } catch {}
  };

  const restoreNonCollapsedSelectionIfNeeded = (): { selection: Selection | null; range: Range | null } => {
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
      return { selection: sel, range: sel.getRangeAt(0) };
    }
    const saved = savedSelectionRef.current;
    if (saved && !saved.collapsed && sel) {
      const startEl =
        saved.startContainer.nodeType === Node.ELEMENT_NODE
          ? (saved.startContainer as HTMLElement)
          : saved.startContainer.parentElement;
      const hostPage = startEl?.closest('[data-word-target="body"]') as HTMLElement | null;
      if (hostPage && hostPage.isConnected) {
        try {
          hostPage.focus({ preventScroll: true });
          sel.removeAllRanges();
          sel.addRange(saved);
          return { selection: sel, range: saved };
        } catch {}
      }
    }
    return { selection: sel, range: sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : null };
  };

  const handleCopySelection = async () => {
    try {
      if (isAllPagesSelected) {
        const { fullHtml, text } = buildFullDocumentCopyPayload();
        await writeRichClipboardPayload(fullHtml, text);
      } else {
        const { selection, range } = restoreNonCollapsedSelectionIfNeeded();
        const text = selection ? selection.toString() : '';
        let htmlPayload = '';
        if (range && !range.collapsed) {
          const wrap = document.createElement('div');
          wrap.appendChild(range.cloneContents());
          htmlPayload = wrap.innerHTML;
        }
        try {
          document.execCommand('copy');
        } catch {}
        if (text || htmlPayload) {
          await writeRichClipboardPayload(htmlPayload, text);
        }
      }
    } catch (e) {
      console.error(e);
    }
  };

  const handleCutSelection = async () => {
    try {
      if (isAllPagesSelected) {
        const { fullHtml, text } = buildFullDocumentCopyPayload();
        await writeRichClipboardPayload(fullHtml, text);

        handleDeselectAll();
        isUpdatingFromState.current = true;
        lastSyncedHtmlRef.current = '<p><br></p>';
        pageRefs.current.forEach((el, idx) => {
          if (el) el.innerHTML = idx === 0 ? '<p><br></p>' : '';
        });
        onUpdateContent('<p><br></p>');
        if (editorRef.current) {
          editorRef.current.innerHTML = '<p><br></p>';
        }
        focusPageAtStart(0);
        setTimeout(() => {
          isUpdatingFromState.current = false;
        }, 70);
      } else {
        const { selection, range } = restoreNonCollapsedSelectionIfNeeded();
        const selText = selection ? selection.toString() : '';
        let htmlPayload = '';
        if (range && !range.collapsed) {
          const wrap = document.createElement('div');
          wrap.appendChild(range.cloneContents());
          htmlPayload = wrap.innerHTML;
        }
        if (selText || htmlPayload) {
          await writeRichClipboardPayload(htmlPayload, selText);
        }
        let execCutOk = false;
        try {
          execCutOk = document.execCommand('cut');
        } catch {
          execCutOk = false;
        }
        if (!execCutOk && range && !range.collapsed && selection) {
          range.deleteContents();
          range.collapse(true);
          selection.removeAllRanges();
          selection.addRange(range);
        }
        handleInput();
      }
    } catch (e) {
      console.error(e);
    }
  };

  const sanitizeAndFormatPastedNodes = useCallback((htmlData: string, textData: string): { nodes: Node[]; hasBlocks: boolean } => {
    const cleanPastedText = (str: string): string =>
      str
        .replace(/[\u200B\uFEFF\u200E\u200F]/g, '')
        .replace(/\u00A0/g, ' ');

    const createEditableParagraph = (): HTMLParagraphElement => {
      const p = document.createElement('p');
      p.setAttribute('dir', 'auto');
      return p;
    };

    const normalizePlainLinesToParagraphs = (raw: string): Node[] => {
      const normalized = cleanPastedText(raw).replace(/\r\n?/g, '\n');
      const lines = normalized.split('\n');
      if (lines.length === 1) {
        return lines[0] ? [document.createTextNode(lines[0])] : [];
      }
      return lines.map((line) => {
        const p = createEditableParagraph();
        if (line.length > 0) {
          p.textContent = line;
        } else {
          p.innerHTML = '<br>';
        }
        return p;
      });
    };

    if (htmlData && htmlData.trim()) {
      try {
        const cleanedHtml = htmlData
          .replace(/<!--[\s\S]*?-->/g, '')
          .replace(/<o:p>\s*<\/o:p>/gi, '');
        const host = document.createElement('div');
        host.innerHTML = cleanedHtml;
        unwrapSpellcheckSpansInContainer(host);

        host.querySelectorAll('script, style, meta, link, title, xml, head, noscript, iframe, object, embed, button, input, select, textarea, svg').forEach((n) => {
          if (n.tagName.toLowerCase() === 'svg' && n.closest('[data-editor-shape="true"], [data-word-shape="true"], .word-shape-wrapper')) {
            return;
          }
          n.remove();
        });

        // Replace deprecated <font> tags with editable <span> elements
        host.querySelectorAll('font').forEach((fontEl) => {
          const span = document.createElement('span');
          const face = fontEl.getAttribute('face');
          const color = fontEl.getAttribute('color');
          if (face) span.style.fontFamily = face;
          if (color && !/^#?f{3,6}$/i.test(color.trim())) span.style.color = color;
          while (fontEl.firstChild) span.appendChild(fontEl.firstChild);
          fontEl.parentNode?.replaceChild(span, fontEl);
        });

        host.querySelectorAll<HTMLElement>('*').forEach((el) => {
          const isInsideShape = Boolean(
            el.hasAttribute('data-editor-shape') ||
            el.hasAttribute('data-word-shape') ||
            el.closest('[data-editor-shape="true"], [data-word-shape="true"], .word-shape-wrapper')
          );
          if (!isInsideShape) {
            el.removeAttribute('contenteditable');
          }
          el.removeAttribute('unselectable');
          el.removeAttribute('draggable');
          el.removeAttribute('aria-hidden');
          el.removeAttribute('tabindex');
          el.removeAttribute('readonly');
          el.removeAttribute('disabled');
          el.removeAttribute('data-flow-id');
          el.removeAttribute('data-flow-part');
          el.removeAttribute('data-flow-item-id');
          el.removeAttribute('data-word-caret');
          el.removeAttribute('data-manual');
          el.removeAttribute('data-page-break');
          el.removeAttribute('data-doc-editor');
          el.removeAttribute('data-word-target');
          el.classList.remove('page-container', 'word-page-editor', 'word-page-break', 'page-break', 'court-memo-document', 'pdf-content', 'docx-content', 'html-imported-content', 'spellcheck-error', 'arabic-spell-error', 'grammar-error');

          if (isInsideShape) {
            return;
          }

          if (el.style) {
            const tag = el.tagName.toLowerCase();
            el.style.minHeight = '';
            el.style.maxHeight = '';
            el.style.userSelect = '';
            (el.style as any).webkitUserSelect = '';
            (el.style as any).webkitUserModify = '';
            el.style.pointerEvents = '';
            el.style.touchAction = '';
            el.style.resize = '';
            el.style.clip = '';
            el.style.clipPath = '';

            if (tag !== 'img' && tag !== 'table' && tag !== 'td' && tag !== 'th' && tag !== 'tr') {
              el.style.height = '';
              el.style.width = '';
              el.style.minWidth = '';
              el.style.maxWidth = '';
              el.style.lineHeight = '';
              el.style.float = '';
            }
            if (tag === 'table') {
              el.style.width = '100%';
              el.style.maxWidth = '100%';
              el.style.borderCollapse = 'collapse';
            }
            if (tag === 'p' || tag === 'li' || tag === 'div' || tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4' || tag === 'h5' || tag === 'h6' || tag === 'blockquote' || tag === 'pre') {
              const keepKashida =
                el.hasAttribute('data-canva-kashida') ||
                el.hasAttribute('data-kashida') ||
                (el.style?.getPropertyValue?.('text-justify') || '').toLowerCase() === 'kashida';
              if (!keepKashida) {
                el.style.lineHeight = '';
              }
              el.style.marginLeft = '';
              el.style.marginRight = '';
              el.style.paddingLeft = '';
              el.style.paddingRight = '';
              el.style.textIndent = '';
              el.style.maxWidth = '100%';
              el.style.boxSizing = 'border-box';
              el.style.wordBreak = 'normal';
              el.style.overflowWrap = 'break-word';
              if (keepKashida && tag === 'p') {
                el.setAttribute('data-canva-kashida', 'true');
                el.setAttribute('data-kashida-isolated', 'true');
                el.style.display = 'block';
                el.style.clear = 'both';
                el.style.unicodeBidi = 'isolate';
                el.style.textAlign = 'justify';
                el.style.setProperty('text-justify', 'kashida');
                el.style.setProperty('text-align-last', 'right');
              } else {
                el.style.wordSpacing = '';
                el.style.letterSpacing = '';
              }
              if (el.style.marginTop && parseFloat(el.style.marginTop) > 12) {
                el.style.marginTop = '';
              }
              if (el.style.marginBottom && parseFloat(el.style.marginBottom) > 12) {
                el.style.marginBottom = '';
              }
              if (['flex', 'grid', 'inline-block', 'inline-flex', 'inline-grid'].includes(el.style.display)) {
                el.style.display = '';
              }
            }
            if (tag === 'ol' || tag === 'ul') {
              const hasArabic = /[\u0600-\u06FF]/.test(el.textContent || '');
              const isRtlList = hasArabic || el.getAttribute('dir') === 'rtl' || el.style.direction === 'rtl';
              el.setAttribute('dir', isRtlList ? 'rtl' : 'ltr');
              el.style.direction = isRtlList ? 'rtl' : 'ltr';
              el.style.textAlign = isRtlList ? 'right' : 'left';
              el.style.listStylePosition = 'inside';
              el.style.paddingRight = isRtlList ? '0.9em' : '0';
              el.style.paddingLeft = isRtlList ? '0' : '1.1em';
              el.style.maxWidth = '100%';
              el.style.boxSizing = 'border-box';
            }
            if (tag !== 'td' && tag !== 'th') {
              el.style.background = '';
              el.style.backgroundColor = '';
            }
            // Prevent invisible white-on-white pasted text
            const c = (el.style.color || '').replace(/\s+/g, '').toLowerCase();
            if (c === '#fff' || c === '#ffffff' || c === 'white' || c === 'rgb(255,255,255)') {
              el.style.color = '';
            }
            if (el.style.overflow === 'hidden' || el.style.overflowY === 'hidden' || el.style.overflowX === 'hidden') {
              el.style.overflow = '';
              el.style.overflowY = '';
              el.style.overflowX = '';
            }
            if (el.style.position === 'fixed' || el.style.position === 'absolute' || el.style.position === 'sticky') {
              el.style.position = '';
            }
            if (el.style.whiteSpace === 'nowrap' || el.style.whiteSpace === 'pre' || el.style.whiteSpace === 'pre-wrap') {
              el.style.whiteSpace = '';
            }
            if (el.style.wordBreak === 'keep-all') {
              el.style.wordBreak = '';
            }
          }
        });

        // Clean invisible zero-width & non-breaking spaces in text nodes so Arabic wrapping, Backspace, and Delete work smoothly
        const textWalker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT, null);
        let tNode: Text | null;
        while ((tNode = textWalker.nextNode() as Text | null)) {
          if (tNode.nodeValue) {
            tNode.nodeValue = cleanPastedText(tNode.nodeValue);
          }
        }

        // Unwrap structural/web container wrappers (section, article, main, div wrappers with block children)
        let unwrapped = true;
        let unwrapPasses = 0;
        while (unwrapped && unwrapPasses < 6) {
          unwrapped = false;
          unwrapPasses++;
          const containers = Array.from(host.querySelectorAll('section, article, main, aside, header, footer, figure, form, fieldset, center, div'));
          for (const container of containers) {
            if (!container.parentNode) continue;
            if (
              container.hasAttribute('data-newspaper-columns') ||
              container.hasAttribute('data-word-shape') ||
              container.closest('[data-word-shape="true"], .word-shape-wrapper')
            ) {
              continue;
            }
            const tag = container.tagName;
            const hasBlockChildren = Array.from(container.children).some((ch) =>
              ['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'TABLE', 'BLOCKQUOTE', 'PRE', 'HR', 'SECTION', 'ARTICLE'].includes(ch.tagName)
            );
            if (tag !== 'DIV' || hasBlockChildren) {
              while (container.firstChild) {
                container.parentNode.insertBefore(container.firstChild, container);
              }
              container.remove();
              unwrapped = true;
            }
          }
        }

        // Convert plain leaf <div> and <pre> blocks into uniform editable <p> blocks
        host.querySelectorAll<HTMLElement>('div, pre').forEach((blk) => {
          if (!blk.parentNode) return;
          if (
            blk.hasAttribute('data-newspaper-columns') ||
            blk.hasAttribute('data-word-shape') ||
            blk.closest('[data-word-shape="true"], .word-shape-wrapper')
          ) {
            return;
          }
          const p = createEditableParagraph();
          const dir = blk.getAttribute('dir');
          if (dir) p.setAttribute('dir', dir);
          if (blk.style?.textAlign) p.style.textAlign = blk.style.textAlign;
          while (blk.firstChild) p.appendChild(blk.firstChild);
          if (!p.textContent?.trim() && !p.querySelector('img, table, br, svg, [data-word-shape]')) {
            p.innerHTML = '<br>';
          }
          blk.parentNode.replaceChild(p, blk);
        });

        // Split <p> blocks containing multiple <br>-separated text lines into separate editable <p> blocks
        Array.from(host.querySelectorAll('p')).forEach((pEl) => {
          const innerBrs = pEl.querySelectorAll('br');
          if (innerBrs.length === 0) return;
          const hasText = Boolean(pEl.textContent?.trim());
          if (!hasText && innerBrs.length <= 1) return;

          const partsHtml = pEl.innerHTML.split(/<br\s*\/?>/gi);
          if (partsHtml.length <= 1) return;

          // Ignore trailing single empty split caused by placeholder <br>
          const trimmedParts = partsHtml.length === 2 && !partsHtml[1].replace(/<[^>]*>/g, '').trim()
            ? [partsHtml[0]]
            : partsHtml;
          if (trimmedParts.length <= 1) return;

          const frag = document.createDocumentFragment();
          trimmedParts.forEach((partHtml) => {
            const np = createEditableParagraph();
            const dir = pEl.getAttribute('dir');
            if (dir) np.setAttribute('dir', dir);
            if (pEl.style.textAlign) np.style.textAlign = pEl.style.textAlign;
            np.innerHTML = partHtml.trim() ? partHtml : '<br>';
            frag.appendChild(np);
          });
          pEl.parentNode?.replaceChild(frag, pEl);
        });

        // Ensure pasted table cells are never trapped empty/unclickable
        host.querySelectorAll('td, th').forEach((cell) => {
          if (!cell.textContent?.trim() && !cell.querySelector('img, br, p')) {
            cell.innerHTML = '<br>';
          }
        });

        const brCount = host.querySelectorAll('br').length;
        if (brCount >= 3 && host.querySelectorAll('p, li, h1, h2, h3, h4, h5, h6, table').length <= 1) {
          const plainFallback = (host.innerText || textData || '').replace(/\r\n?/g, '\n');
          if (plainFallback.includes('\n')) {
            const paraNodes = normalizePlainLinesToParagraphs(plainFallback);
            return { nodes: paraNodes, hasBlocks: paraNodes.some((n) => n.nodeType === Node.ELEMENT_NODE) };
          }
        }

        const extracted = Array.from(host.childNodes).filter((n) => {
          if (n.nodeType === Node.TEXT_NODE) return (n.nodeValue || '').length > 0;
          return n.nodeType === Node.ELEMENT_NODE;
        });

        if (extracted.length > 0) {
          const blockTags = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'TABLE', 'BLOCKQUOTE', 'PRE', 'HR', 'SECTION', 'ARTICLE']);
          const hasBlocks = extracted.some((n) => n.nodeType === Node.ELEMENT_NODE && blockTags.has((n as HTMLElement).tagName));
          return { nodes: extracted, hasBlocks };
        }
      } catch (err) {
        console.warn('Paste HTML sanitize notice:', err);
      }
    }

    if (textData) {
      const nodes = normalizePlainLinesToParagraphs(textData);
      const hasBlocks = nodes.some((n) => n.nodeType === Node.ELEMENT_NODE);
      return { nodes, hasBlocks };
    }

    return { nodes: [], hasBlocks: false };
  }, [docState.lineSpacing]);

  const handleSelectAllText = useCallback(() => {
    try {
      setIsAllPagesSelected(true);
      const sel = window.getSelection();
      if (sel) sel.removeAllRanges();

      pageRefs.current.forEach((el) => {
        if (el) {
          el.setAttribute('data-all-selected', 'true');
          el.classList.add('word-page-selected-all');
        }
      });
      if (editorRef.current) {
        editorRef.current.setAttribute('data-all-selected', 'true');
        editorRef.current.classList.add('word-page-selected-all');
      }

      const bodyEls = Array.from(document.querySelectorAll<HTMLElement>('[data-word-target="body"]'));
      if (bodyEls.length > 0 && sel) {
        const firstPage = bodyEls[0];
        const lastPage = bodyEls[bodyEls.length - 1];
        const activeBody =
          bodyEls.find((el) => el === document.activeElement || el.contains(document.activeElement)) ||
          pageRefs.current[activeFocusedPageIdx] ||
          firstPage;
        activeBody.focus({ preventScroll: true });

        // Select the active page first so Android Chromium always holds a valid native selection for context-menu Copy/Cut,
        // then extend across all pages where desktop Chromium allows multi-host selection.
        const activeRange = document.createRange();
        activeRange.selectNodeContents(activeBody);
        sel.addRange(activeRange);

        if (bodyEls.length > 1) {
          try {
            const crossRange = document.createRange();
            crossRange.setStart(firstPage, 0);
            crossRange.setEndAfter(lastPage.lastChild || lastPage);
            if (!crossRange.collapsed && crossRange.toString().length >= activeRange.toString().length) {
              sel.removeAllRanges();
              sel.addRange(crossRange);
            }
          } catch {}
        }
      }
    } catch (e) {
      console.warn('Select All failed:', e);
    }
  }, [editorRef, activeFocusedPageIdx]);

  const handleDeleteSelection = () => {
    handleDeselectAll();
    const emptyContent = '<p><br></p>';
    isUpdatingFromState.current = true;
    lastSyncedHtmlRef.current = emptyContent;
    pageRefs.current.forEach((el, idx) => {
      if (el) el.innerHTML = idx === 0 ? emptyContent : '';
    });
    if (editorRef.current) {
      editorRef.current.innerHTML = emptyContent;
    }
    onUpdateContent(emptyContent);
    focusPageAtStart(0);
    setTimeout(() => {
      isUpdatingFromState.current = false;
    }, 70);
  };

  const handleReplaceSelection = (char: string) => {
    handleDeselectAll();
    const escaped = char.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const newContent = `<p>${escaped}</p>`;
    isUpdatingFromState.current = true;
    lastSyncedHtmlRef.current = newContent;
    pageRefs.current.forEach((el, idx) => {
      if (el) el.innerHTML = idx === 0 ? newContent : '';
    });
    if (editorRef.current) {
      editorRef.current.innerHTML = newContent;
    }
    onUpdateContent(newContent);
    setTimeout(() => {
      const targetEl = pageRefs.current[0] || editorRef.current;
      if (targetEl) {
        targetEl.focus();
        try {
          const sel = window.getSelection();
          const range = document.createRange();
          range.selectNodeContents(targetEl);
          range.collapse(false);
          sel?.removeAllRanges();
          sel?.addRange(range);
        } catch {}
      }
      isUpdatingFromState.current = false;
    }, 20);
  };

  const executeDeletePage = (targetIdx: number) => {
    if (unifiedPages.length <= 1) {
      handleDeselectAll();
      lastSyncedHtmlRef.current = '<p><br></p>';
      onUpdateContent('<p><br></p>');
      if (editorRef.current) {
        editorRef.current.innerHTML = '<p><br></p>';
      }
      setPageToDelete(null);
      return;
    }
    const remainingChunks: string[] = [];
    const remainingManualBreaks: boolean[] = [];
    for (let i = 0; i < unifiedPages.length; i++) {
      if (i === targetIdx) continue;
      const el = pageRefs.current[i] || (i === 0 ? editorRef.current : null);
      remainingChunks.push(el ? el.innerHTML : (unifiedPages[i] || ''));
      remainingManualBreaks.push(Boolean(manualBreakAfter[i]));
    }
    const combined = reassembleLinkedDocumentHtml(remainingChunks, remainingManualBreaks, MANUAL_PAGE_BREAK_HTML);
    isUpdatingFromState.current = true;
    lastSyncedHtmlRef.current = combined;
    onUpdateContent(combined.trim() ? combined : '<p><br></p>');
    setPageToDelete(null);
    onDeletePage?.(targetIdx);
    setTimeout(() => {
      isUpdatingFromState.current = false;
    }, 100);
  };

  const pages = useMemo(() => {
    return unifiedPages.map((html, idx) => ({
      id: `page-${idx}`,
      html,
    }));
  }, [unifiedPages]);

  useEffect(() => {
    pageRefs.current.length = unifiedPages.length;
    pageShellRefs.current.length = unifiedPages.length;
  }, [unifiedPages.length]);

  useEffect(() => {
    const ws = workspaceRef.current;
    if (!ws || typeof IntersectionObserver === 'undefined' || unifiedPages.length <= 30) {
      return;
    }

    const io = new IntersectionObserver(
      (entries) => {
        setVisiblePageIndices((prev) => {
          const next = new Set(prev);
          let changed = false;
          entries.forEach((entry) => {
            const idxAttr = entry.target.getAttribute('data-shell-page-idx');
            if (idxAttr === null) return;
            const idx = parseInt(idxAttr, 10);
            if (Number.isNaN(idx)) return;
            if (entry.isIntersecting) {
              if (!next.has(idx)) {
                next.add(idx);
                changed = true;
              }
            } else if (next.has(idx) && idx !== 0 && idx !== activeFocusedPageIdx) {
              next.delete(idx);
              changed = true;
            }
          });
          return changed ? next : prev;
        });
      },
      { root: ws, rootMargin: '950px 0px', threshold: 0.01 }
    );

    pageShellRefs.current.forEach((shellEl) => {
      if (shellEl) io.observe(shellEl);
    });

    return () => {
      io.disconnect();
    };
  }, [unifiedPages.length, activeFocusedPageIdx]);

  useEffect(() => {
    if (unifiedPages.length <= 30) return;
    unifiedPages.forEach((sliceHtml, idx) => {
      const el = pageRefs.current[idx] || (idx === 0 ? editorRef.current : null);
      if (el && (!el.innerHTML || el.innerHTML.trim() === '')) {
        el.innerHTML = sliceHtml || '<p><br></p>';
      }
    });
  }, [visiblePageIndices, unifiedPages, editorRef]);

  useEffect(() => {
    return () => {
      pageRefs.current = [];
      pageShellRefs.current = [];
      memoryManager.cleanAll();
    };
  }, []);

  const measureLogicalLengthBefore = useCallback((root: Node, endNode: Node, endOffset?: number): number => {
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
  }, []);

  const placeCaretAtLogicalOffset = useCallback((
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
          if (cur === logicalOffset) {
            lastAfterBr = node as HTMLElement;
          } else {
            lastAfterBr = null;
          }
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
  }, []);

  const setCaretPosition = useCallback((element: HTMLElement, offset: number) => {
    const sel = window.getSelection();
    if (!sel) return;
    const placed = placeCaretAtLogicalOffset(element, offset, sel);
    if (!placed) {
      element.focus();
    }
  }, [placeCaretAtLogicalOffset]);

  const savedSelectionRef = useRef<Range | null>(null);

  const saveExactRange = useCallback(() => {
    if (isComposingRef.current) return;
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      try {
        const range = sel.getRangeAt(0);
        const anchorEl =
          range.startContainer.nodeType === Node.ELEMENT_NODE
            ? (range.startContainer as HTMLElement)
            : range.startContainer.parentElement;
        if (anchorEl?.closest?.('[data-word-target="body"]')) {
          savedSelectionRef.current = range.cloneRange();
        }
      } catch {
        // ignore invalid range
      }
    }
  }, []);

  useEffect(() => {
    if (typeof document === 'undefined' || isReadMode) return;
    const onSelectionChange = () => {
      if (isComposingRef.current) return;
      saveExactRange();
    };
    document.addEventListener('selectionchange', onSelectionChange);
    return () => {
      document.removeEventListener('selectionchange', onSelectionChange);
    };
  }, [isReadMode, saveExactRange]);

  const saveCaretPosition = useCallback((context: HTMLElement) => {
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) return null;
    const range = selection.getRangeAt(0);

    const charOffset = measureLogicalLengthBefore(context, range.endContainer, range.endOffset);

    let blockIdx = -1;
    let nestedBlockIdx: number | undefined = undefined;
    let offsetInBlock = 0;
    try {
      const root = unwrapPageFlowContainer(context);
      const children = Array.from(root.children) as HTMLElement[];
      blockIdx = children.findIndex((c) => c === range.startContainer || c.contains(range.startContainer));
      if (blockIdx >= 0) {
        let leafContainer: HTMLElement = children[blockIdx];
        if (leafContainer.tagName === 'UL' || leafContainer.tagName === 'OL') {
          const liChildren = Array.from(leafContainer.children) as HTMLElement[];
          const liIdx = liChildren.findIndex((li) => li === range.startContainer || li.contains(range.startContainer));
          if (liIdx >= 0) {
            nestedBlockIdx = liIdx;
            leafContainer = liChildren[liIdx];
          }
        }
        offsetInBlock = measureLogicalLengthBefore(leafContainer, range.startContainer, range.startOffset);
      }
    } catch {
      blockIdx = -1;
    }

    return {
      startContainer: range.startContainer,
      startOffset: range.startOffset,
      endContainer: range.endContainer,
      endOffset: range.endOffset,
      charOffset,
      blockIdx,
      nestedBlockIdx,
      offsetInBlock,
      context,
    };
  }, [measureLogicalLengthBefore]);

  const restoreCaretPosition = useCallback((savedPosition: any, fallbackContext?: HTMLElement) => {
    if (!savedPosition) return;
    const selection = window.getSelection();
    if (!selection) return;

    try {
      if (
        savedPosition.startContainer &&
        document.contains(savedPosition.startContainer) &&
        savedPosition.endContainer &&
        document.contains(savedPosition.endContainer)
      ) {
        const range = document.createRange();
        range.setStart(savedPosition.startContainer, savedPosition.startOffset);
        range.setEnd(savedPosition.endContainer, savedPosition.endOffset);
        selection.removeAllRanges();
        selection.addRange(range);
        return;
      }
    } catch {}

    const targetContext = fallbackContext || savedPosition.context;
    if (targetContext && typeof savedPosition.blockIdx === 'number' && savedPosition.blockIdx >= 0) {
      try {
        const root = unwrapPageFlowContainer(targetContext);
        const blk = root.children[savedPosition.blockIdx] as HTMLElement | undefined;
        if (blk) {
          let leaf: HTMLElement = blk;
          if (blk.tagName === 'UL' || blk.tagName === 'OL') {
            if (typeof savedPosition.nestedBlockIdx === 'number' && blk.children[savedPosition.nestedBlockIdx]) {
              leaf = blk.children[savedPosition.nestedBlockIdx] as HTMLElement;
            } else if (blk.firstElementChild) {
              leaf = blk.firstElementChild as HTMLElement;
            }
          }
          if (placeCaretAtLogicalOffset(leaf, savedPosition.offsetInBlock || 0, selection)) {
            return;
          }
        }
      } catch {}
    }

    if (targetContext && typeof savedPosition.charOffset === 'number') {
      setCaretPosition(targetContext, savedPosition.charOffset);
    }
  }, [placeCaretAtLogicalOffset, setCaretPosition]);

  const isCaretAtAbsolutePageStart = useCallback((pageEl: HTMLElement): boolean => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !sel.isCollapsed) return false;
    try {
      const range = sel.getRangeAt(0);
      const root = unwrapPageFlowContainer(pageEl);

      const topBlocks = Array.from(root.children) as HTMLElement[];
      if (topBlocks.length > 0) {
        const firstBlock = topBlocks[0];
        if (range.startContainer !== root && range.startContainer !== pageEl && !firstBlock.contains(range.startContainer)) {
          return false;
        }
        if ((range.startContainer === root || range.startContainer === pageEl) && range.startOffset > 0) {
          return false;
        }
        let firstLeaf: HTMLElement = firstBlock;
        if (firstBlock.tagName === 'UL' || firstBlock.tagName === 'OL') {
          firstLeaf = (firstBlock.firstElementChild as HTMLElement) || firstBlock;
        } else if (firstBlock.tagName === 'DIV') {
          const nestedFirst = firstBlock.querySelector('p, li, h1, h2, h3, h4, h5, h6, blockquote, pre') as HTMLElement | null;
          if (nestedFirst) firstLeaf = nestedFirst;
        }
        if (firstBlock !== firstLeaf && !firstLeaf.contains(range.startContainer) && range.startContainer !== firstBlock) {
          return false;
        }
        const preRange = document.createRange();
        preRange.selectNodeContents(firstLeaf);
        if (firstLeaf.contains(range.startContainer) || firstLeaf === range.startContainer) {
          preRange.setEnd(range.startContainer, range.startOffset);
        } else {
          preRange.collapse(true);
        }
        const preText = preRange.toString().replace(/[\u200B\uFEFF\s]/g, '');
        if (preText.length > 0) return false;
        const preFrag = preRange.cloneContents();
        if (preFrag.querySelector('img, table, hr, svg, [data-word-shape], .word-shape-wrapper')) return false;
        const preBrs = preFrag.querySelectorAll('br').length;
        if (preBrs > 0) {
          const leafHasRealContent = Boolean(
            firstLeaf.hasAttribute('data-word-shape') ||
            firstLeaf.classList.contains('word-shape-wrapper') ||
            firstLeaf.textContent?.trim() ||
            firstLeaf.querySelector('img, table, hr, svg, [data-word-shape], .word-shape-wrapper')
          );
          if (leafHasRealContent || preBrs > 1) return false;
        }
        return true;
      }

      const preRange = document.createRange();
      preRange.selectNodeContents(root);
      preRange.setEnd(range.startContainer, range.startOffset);
      return preRange.toString().replace(/[\u200B\uFEFF\s]/g, '').length === 0;
    } catch {
      return false;
    }
  }, []);

  const isCaretAtAbsolutePageEnd = useCallback((pageEl: HTMLElement): boolean => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !sel.isCollapsed) return false;
    try {
      const range = sel.getRangeAt(0);
      const root = unwrapPageFlowContainer(pageEl);

      const topBlocks = Array.from(root.children) as HTMLElement[];
      if (topBlocks.length > 0) {
        const lastBlock = topBlocks[topBlocks.length - 1];
        if (range.endContainer !== root && range.endContainer !== pageEl && !lastBlock.contains(range.endContainer)) {
          return false;
        }
        if ((range.endContainer === root || range.endContainer === pageEl) && range.endOffset < root.childNodes.length) {
          return false;
        }
        let lastLeaf: HTMLElement = lastBlock;
        if (lastBlock.tagName === 'UL' || lastBlock.tagName === 'OL') {
          lastLeaf = (lastBlock.lastElementChild as HTMLElement) || lastBlock;
        } else if (lastBlock.tagName === 'DIV') {
          const nestedAll = lastBlock.querySelectorAll<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6, blockquote, pre');
          if (nestedAll.length > 0) lastLeaf = nestedAll[nestedAll.length - 1];
        }
        if (lastBlock !== lastLeaf && !lastLeaf.contains(range.endContainer) && range.endContainer !== lastBlock) {
          return false;
        }
        const postRange = document.createRange();
        postRange.selectNodeContents(lastLeaf);
        if (lastLeaf.contains(range.endContainer) || lastLeaf === range.endContainer) {
          postRange.setStart(range.endContainer, range.endOffset);
        } else {
          postRange.collapse(false);
        }
        const postText = postRange.toString().replace(/[\u200B\uFEFF\s]/g, '');
        if (postText.length > 0) return false;
        const postFrag = postRange.cloneContents();
        if (postFrag.querySelector('img, table, hr, svg, [data-word-shape], .word-shape-wrapper')) return false;
        const postBrs = postFrag.querySelectorAll('br').length;
        if (postBrs > 1) return false;
        return true;
      }

      const postRange = document.createRange();
      postRange.selectNodeContents(root);
      postRange.setStart(range.endContainer, range.endOffset);
      return postRange.toString().replace(/[\u200B\uFEFF\s]/g, '').length === 0;
    } catch {
      return false;
    }
  }, []);

  interface PendingCaretTarget {
    pageIdx: number;
    blockIdx: number;
    nestedBlockIdx?: number;
    nestedSubBlockIdx?: number;
    offsetInBlock: number;
    totalCharOffset: number;
  }

  const pendingCaretRestoreRef = useRef<PendingCaretTarget | null>(null);
  const forceDomReflowSyncRef = useRef<boolean>(false);
  const prevLayoutSigRef = useRef<string>('');
  const isComposingRef = useRef<boolean>(false);
  const lastInputTypeRef = useRef<string>('');
  const pendingIsDeleteOpRef = useRef<boolean>(false);
  const lastAlignCaretAtRef = useRef<number>(0);

  const restoreCaretToTarget = useCallback((target: PendingCaretTarget, attempt = 0) => {
    const el = pageRefs.current[target.pageIdx] || (target.pageIdx === 0 ? editorRef.current : null);
    if (!el) {
      if (attempt < 15) {
        setTimeout(() => restoreCaretToTarget(target, attempt + 1), 25);
      }
      return;
    }

    el.focus({ preventScroll: true });
    const sel = window.getSelection();
    if (!sel) return;

    try {
      const container = unwrapPageFlowContainer(el);
      const targetBlock = container.children[target.blockIdx] as HTMLElement | undefined;
      if (targetBlock) {
        let leafTarget: HTMLElement = targetBlock;
        if (targetBlock.hasAttribute('data-newspaper-columns')) {
          if (typeof target.nestedBlockIdx === 'number' && targetBlock.children[target.nestedBlockIdx]) {
            leafTarget = targetBlock.children[target.nestedBlockIdx] as HTMLElement;
          } else if (targetBlock.firstElementChild) {
            leafTarget = targetBlock.firstElementChild as HTMLElement;
          }
          if (leafTarget.tagName === 'UL' || leafTarget.tagName === 'OL') {
            if (typeof target.nestedSubBlockIdx === 'number' && leafTarget.children[target.nestedSubBlockIdx]) {
              leafTarget = leafTarget.children[target.nestedSubBlockIdx] as HTMLElement;
            } else if (leafTarget.firstElementChild) {
              leafTarget = leafTarget.firstElementChild as HTMLElement;
            }
          }
        } else if (targetBlock.tagName === 'UL' || targetBlock.tagName === 'OL') {
          if (typeof target.nestedBlockIdx === 'number' && targetBlock.children[target.nestedBlockIdx]) {
            leafTarget = targetBlock.children[target.nestedBlockIdx] as HTMLElement;
          } else if (targetBlock.firstElementChild) {
            leafTarget = targetBlock.firstElementChild as HTMLElement;
          }
        }
          const placedNode = placeCaretAtLogicalOffset(leafTarget, target.offsetInBlock, sel);
          if (placedNode) {
            try {
              const ws = workspaceRef.current;
              if (ws) {
                const nodeRect = placedNode.getBoundingClientRect();
                const wsRect = ws.getBoundingClientRect();
                const stripEl = document.querySelector('[data-virtual-keyboard-strip="true"]') as HTMLElement | null;
                const vvBottom = window.visualViewport ? (window.visualViewport.offsetTop + window.visualViewport.height) : window.innerHeight;
                const barTop = stripEl ? stripEl.getBoundingClientRect().top : vvBottom;
                const safeBottom = Math.min(wsRect.bottom - 24, barTop - 16, vvBottom - 16);
                if (nodeRect.top < wsRect.top + 30 || nodeRect.bottom > safeBottom) {
                  placedNode.scrollIntoView({ block: 'nearest', inline: 'nearest', behavior: 'auto' });
                }
              }
            } catch {}
            saveExactRange();
            return;
          }
        }
      } catch {}

      setCaretPosition(el, target.totalCharOffset);
      saveExactRange();
    }, [editorRef, placeCaretAtLogicalOffset, saveExactRange, setCaretPosition]);

  const pendingFocusClickRef = useRef<{ pageIdx: number; clientX?: number; clientY?: number } | null>(null);

  const ensureEditableBodyHasParagraph = useCallback((container: HTMLElement): HTMLElement => {
    const root = unwrapPageFlowContainer(container);
    if (root.children.length === 0) {
      const existingText = root.textContent?.trim();
      if (existingText) {
        const p = document.createElement('p');
        p.textContent = existingText;
        root.innerHTML = '';
        root.appendChild(p);
      } else {
        root.innerHTML = '<p><br></p>';
      }
    }
    return root;
  }, []);

  const placeCaretInEditableBody = useCallback((bodyEl: HTMLElement, clientX?: number, clientY?: number) => {
    if (isReadMode) return;
    const root = ensureEditableBodyHasParagraph(bodyEl);
    bodyEl.focus({ preventScroll: true });

    const sel = window.getSelection();
    if (!sel) return;

    const leafSelector = 'p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote, pre';
    const isInsideLeafOrText = (node: Node | null): boolean => {
      if (!node || !bodyEl.contains(node)) return false;
      if (node.nodeType === Node.TEXT_NODE) return true;
      if (node.nodeType === Node.ELEMENT_NODE) {
        const el = node as HTMLElement;
        if (el === bodyEl || el === root || isFlowWrapperClass(el)) return false;
        return Boolean(el.closest(leafSelector));
      }
      return false;
    };

    try {
      if (typeof clientX === 'number' && typeof clientY === 'number' && (clientX > 0 || clientY > 0)) {
        let hitRange: Range | null = null;
        if (document.caretRangeFromPoint) {
          hitRange = document.caretRangeFromPoint(clientX, clientY);
        } else if ((document as any).caretPositionFromPoint) {
          const pos = (document as any).caretPositionFromPoint(clientX, clientY);
          if (pos && pos.offsetNode) {
            hitRange = document.createRange();
            hitRange.setStart(pos.offsetNode, pos.offset);
            hitRange.collapse(true);
          }
        }
        if (hitRange && isInsideLeafOrText(hitRange.startContainer)) {
          sel.removeAllRanges();
          sel.addRange(hitRange);
          saveExactRange();
          return;
        }
      }

      const blocks: HTMLElement[] = Array.from(root.querySelectorAll(leafSelector)) as HTMLElement[];
      const candidates: HTMLElement[] =
        blocks.length > 0
          ? blocks
          : Array.from(root.children).filter((c): c is HTMLElement => c instanceof HTMLElement);
      if (candidates.length > 0) {
        let targetBlock = candidates[candidates.length - 1];
        let collapseToStart = false;

        if (typeof clientY === 'number' && clientY > 0) {
          const firstRect = candidates[0].getBoundingClientRect();
          if (clientY < firstRect.top) {
            targetBlock = candidates[0];
            collapseToStart = true;
          } else {
            for (const blk of candidates) {
              const r = blk.getBoundingClientRect();
              if (clientY >= r.top && clientY <= r.bottom) {
                targetBlock = blk;
                break;
              }
            }
          }
        }

        const walker = document.createTreeWalker(targetBlock, NodeFilter.SHOW_TEXT, null);
        let textNode: Text | null = null;
        let n: Text | null;
        while ((n = walker.nextNode() as Text | null)) {
          if ((n.nodeValue || '').length > 0) {
            textNode = n;
            if (collapseToStart) break;
          }
        }

        const fallbackRange = document.createRange();
        if (textNode) {
          fallbackRange.setStart(textNode, collapseToStart ? 0 : (textNode.nodeValue?.length || 0));
          fallbackRange.collapse(true);
        } else if (!targetBlock.textContent?.trim()) {
          fallbackRange.setStart(targetBlock, 0);
          fallbackRange.collapse(true);
        } else {
          fallbackRange.selectNodeContents(targetBlock);
          fallbackRange.collapse(collapseToStart);
        }
        sel.removeAllRanges();
        sel.addRange(fallbackRange);
        saveExactRange();
      }
    } catch {}
  }, [ensureEditableBodyHasParagraph, isReadMode, saveExactRange]);

  const focusAndActivatePage = useCallback((pageIdx: number, clientX?: number, clientY?: number) => {
    if (isReadMode) return;
    setActiveFocusedPageIdx(pageIdx);
    onTargetFocus?.('body');
    const el = pageRefs.current[pageIdx] || (pageIdx === 0 ? editorRef.current : null);
    if (el) {
      placeCaretInEditableBody(el, clientX, clientY);
    } else {
      pendingFocusClickRef.current = { pageIdx, clientX, clientY };
    }
  }, [editorRef, isReadMode, onTargetFocus, placeCaretInEditableBody]);

  // Synchronize DOM elements synchronously before paint so virtual keyboard & caret tracking never read stale detached nodes
  useLayoutEffect(() => {
    const layoutSig = `${paperMetrics.printableWidthPx}|${paperMetrics.printableHeightPx}|${paperMetrics.marginsCm.top}|${paperMetrics.marginsCm.bottom}|${paperMetrics.marginsCm.left}|${paperMetrics.marginsCm.right}|${paperMetrics.headerHeightCm}|${paperMetrics.footerHeightCm}|${paperMetrics.bodyPaddingTopCm}|${paperMetrics.bodyPaddingBottomCm}`;
    const layoutChanged = Boolean(prevLayoutSigRef.current && prevLayoutSigRef.current !== layoutSig);
    prevLayoutSigRef.current = layoutSig;

    const pendingCaret = pendingCaretRestoreRef.current;
    const forceReflowSync = Boolean(pendingCaret) || forceDomReflowSyncRef.current || layoutChanged;
    forceDomReflowSyncRef.current = false;
    const normalizedIncoming = docState.contentHtml || '';
    const isExternalChange = lastSyncedHtmlRef.current !== normalizedIncoming;

    if (isExternalChange || forceReflowSync) {
      isUpdatingFromState.current = false;
      lastSyncedHtmlRef.current = normalizedIncoming;
      cleanedPageCacheRef.current.clear();
    } else if (
      incrementalPaginationRef.current &&
      incrementalPaginationRef.current.contentHtml === normalizedIncoming
    ) {
      // Incremental mid-page typing sync: active DOM already matches state, skip full multi-page DOM inspection
      if (pendingFocusClickRef.current) {
        const pending = pendingFocusClickRef.current;
        const targetEl = pageRefs.current[pending.pageIdx] || (pending.pageIdx === 0 ? editorRef.current : null);
        if (targetEl) {
          pendingFocusClickRef.current = null;
          requestAnimationFrame(() => {
            placeCaretInEditableBody(targetEl, pending.clientX, pending.clientY);
          });
        }
      }
      return;
    }

    let fallbackSavedPosition: ReturnType<typeof saveCaretPosition> = null;
    let fallbackSavedEl: HTMLElement | null = null;

    unifiedPages.forEach((sliceHtml, idx) => {
      const el = pageRefs.current[idx] || (idx === 0 ? editorRef.current : null);
      if (!el) return;

      // الحفاظ على فقرات الأسطر الجديدة (Enter) عند نهاية الصفحة دون اقتطاعها
      let sanitizedSlice = sliceHtml || '<p><br></p>';
      if (!sanitizedSlice.trim()) sanitizedSlice = '<p><br></p>';

      const sel = window.getSelection();
      const hasSelectionInEl = sel && sel.anchorNode && (el === sel.anchorNode || el.contains(sel.anchorNode));
      const hasSavedRangeInEl = Boolean(
        !hasSelectionInEl &&
        savedSelectionRef.current &&
        document.contains(savedSelectionRef.current.startContainer) &&
        el.contains(savedSelectionRef.current.startContainer)
      );
      const isCurrentActive =
        document.activeElement === el ||
        el.contains(document.activeElement) ||
        Boolean(hasSelectionInEl) ||
        hasSavedRangeInEl;

      if (forceReflowSync || isExternalChange || !isCurrentActive) {
        if (stripSpellcheckMarkupFromHtml(el.innerHTML).trim() !== stripSpellcheckMarkupFromHtml(sanitizedSlice).trim()) {
          let savedPosition: ReturnType<typeof saveCaretPosition> = null;
          if (!pendingCaret && isCurrentActive) {
            if (hasSelectionInEl) {
              savedPosition = saveCaretPosition(el);
            } else if (hasSavedRangeInEl && sel && savedSelectionRef.current) {
              try {
                sel.removeAllRanges();
                sel.addRange(savedSelectionRef.current.cloneRange());
                savedPosition = saveCaretPosition(el);
              } catch {}
            }
          }

          el.innerHTML = sanitizedSlice;
          el.dataset.hydratedPage = String(idx);
          memoryManager.optimizeContainerImages(el);

          if (savedPosition) {
            fallbackSavedPosition = savedPosition;
            fallbackSavedEl = el;
          }
        }
      }
    });

    if (pendingCaret) {
      setActiveFocusedPageIdx(pendingCaret.pageIdx);
      pendingCaretRestoreRef.current = null;
      restoreCaretToTarget(pendingCaret);
    } else if (fallbackSavedPosition && fallbackSavedEl) {
      restoreCaretPosition(fallbackSavedPosition, fallbackSavedEl);
      saveExactRange();
    } else if (pendingFocusClickRef.current) {
      const pending = pendingFocusClickRef.current;
      const targetEl = pageRefs.current[pending.pageIdx] || (pending.pageIdx === 0 ? editorRef.current : null);
      if (targetEl) {
        pendingFocusClickRef.current = null;
        requestAnimationFrame(() => {
          placeCaretInEditableBody(targetEl, pending.clientX, pending.clientY);
        });
      }
    }

    try {
      window.dispatchEvent(new CustomEvent('word-editor-dom-synced', { detail: { pageCount: unifiedPages.length } }));
    } catch {}
  }, [unifiedPages, docState.contentHtml, saveCaretPosition, restoreCaretPosition, restoreCaretToTarget, placeCaretInEditableBody, saveExactRange, editorRef]);

  useEffect(() => {
    try {
      document.execCommand('defaultParagraphSeparator', false, 'p');
    } catch {}
    unifiedPages.forEach((sliceHtml, idx) => {
      const el = pageRefs.current[idx] || (idx === 0 ? editorRef.current : null);
      if (el && (!el.innerHTML || el.innerHTML.trim() === '')) {
        el.innerHTML = sliceHtml || '<p><br></p>';
      }
    });
  }, []);

  const resetInternalScroll = useCallback(() => {
    const activeEl = pageRefs.current[activeFocusedPageIdx] || editorRef.current;
    if (activeEl) {
      if (activeEl.scrollTop !== 0) activeEl.scrollTop = 0;
      if (activeEl.scrollLeft !== 0) activeEl.scrollLeft = 0;
    }
  }, [activeFocusedPageIdx, editorRef]);

  useEffect(() => {
    resetInternalScroll();
  }, [docState.contentHtml, resetInternalScroll]);

  useEffect(() => {
    if (headerRef.current && document.activeElement !== headerRef.current) {
      if (headerRef.current.innerText !== docState.headerText) {
        headerRef.current.innerText = docState.headerText;
      }
    }
  }, [docState.headerText]);

  useEffect(() => {
    if (footerRef.current && document.activeElement !== footerRef.current) {
      if (footerRef.current.innerText !== docState.footerText) {
        footerRef.current.innerText = docState.footerText;
      }
    }
  }, [docState.footerText]);

  const focusPageAtStart = useCallback((pageIndex: number, attempts = 0) => {
    const el = pageRefs.current[pageIndex] || (pageIndex === 0 ? editorRef.current : null);
    if (el) {
      el.focus({ preventScroll: true });
      try {
        const root = unwrapPageFlowContainer(el);
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
        let firstText: Text | null = null;
        let node: Text | null;
        while ((node = walker.nextNode() as Text | null)) {
          if ((node.nodeValue || '').length > 0) {
            firstText = node;
            break;
          }
        }
        const sel = window.getSelection();
        const range = document.createRange();
        if (firstText) {
          range.setStart(firstText, 0);
        } else {
          let leaf: HTMLElement = (root.firstElementChild as HTMLElement) || root;
          if ((leaf.tagName === 'UL' || leaf.tagName === 'OL') && leaf.firstElementChild) {
            leaf = leaf.firstElementChild as HTMLElement;
          }
          range.setStart(leaf, 0);
        }
        range.collapse(true);
        sel?.removeAllRanges();
        sel?.addRange(range);
      } catch (e) {
        console.warn('Focus page range notice:', e);
      }
    } else if (attempts < 15) {
      setTimeout(() => focusPageAtStart(pageIndex, attempts + 1), 30);
    }
  }, [editorRef]);

  const stripCaretMarkerFromHtml = useCallback((html: string): string => {
    if (!html || !html.includes('data-word-caret')) return html || '';
    return html.replace(/<span\b[^>]*data-word-caret=["']?1["']?[^>]*>[\s\S]*?<\/span>/gi, '');
  }, []);

  const getPageFlowSignature = useCallback((html: string): string => {
    return stripSpellcheckMarkupFromHtml(html || '')
      .replace(/<span[^>]*data-word-caret="1"[^>]*>[\s\S]*?<\/span>/gi, '')
      .replace(/<(p|div|li|h[1-6]|tr)[^>]*>/gi, '|$1:')
      .replace(/<br\s*\/?>/gi, '<br>')
      .replace(/<[^>]*>/g, '')
      .replace(/&nbsp;/gi, ' ')
      .replace(/[\u200B\uFEFF]/g, '')
      .replace(/\s+/g, ' ')
      .trim();
  }, []);

  const findCaretTargetInPages = useCallback((markedPages: string[]): PendingCaretTarget | null => {
    for (let pIdx = 0; pIdx < markedPages.length; pIdx++) {
      const pageHtml = markedPages[pIdx] || '';
      if (!pageHtml.includes('data-word-caret="1"')) continue;

      const probe = document.createElement('div');
      probe.innerHTML = pageHtml;
      const marker = probe.querySelector('[data-word-caret="1"]');
      if (!marker) continue;

      const totalCharOffset = measureLogicalLengthBefore(probe, marker);

      const root = unwrapPageFlowContainer(probe);
      const rootChildren = Array.from(root.children) as HTMLElement[];
      let blockIdx = rootChildren.findIndex((child) => child === marker || child.contains(marker));
      if (blockIdx < 0) blockIdx = 0;

      let nestedBlockIdx: number | undefined = undefined;
      let nestedSubBlockIdx: number | undefined = undefined;
      let offsetInBlock = 0;
      const targetBlock = rootChildren[blockIdx];
      if (targetBlock) {
        let leafContainer: HTMLElement = targetBlock;
        if (targetBlock.hasAttribute('data-newspaper-columns')) {
          const colChildren = Array.from(targetBlock.children) as HTMLElement[];
          const colIdx = colChildren.findIndex((ch) => ch === marker || ch.contains(marker));
          if (colIdx >= 0) {
            nestedBlockIdx = colIdx;
            leafContainer = colChildren[colIdx];
            if (leafContainer.tagName === 'UL' || leafContainer.tagName === 'OL') {
              const liChildren = Array.from(leafContainer.children) as HTMLElement[];
              const liIdx = liChildren.findIndex((li) => li === marker || li.contains(marker));
              if (liIdx >= 0) {
                nestedSubBlockIdx = liIdx;
                leafContainer = liChildren[liIdx];
              }
            }
          }
        } else if (targetBlock.tagName === 'UL' || targetBlock.tagName === 'OL') {
          const liChildren = Array.from(targetBlock.children) as HTMLElement[];
          const liIdx = liChildren.findIndex((li) => li === marker || li.contains(marker));
          if (liIdx >= 0) {
            nestedBlockIdx = liIdx;
            leafContainer = liChildren[liIdx];
          }
        }
        offsetInBlock = measureLogicalLengthBefore(leafContainer, marker);
      }

      return { pageIdx: pIdx, blockIdx, nestedBlockIdx, nestedSubBlockIdx, offsetInBlock, totalCharOffset };
    }
    return null;
  }, [measureLogicalLengthBefore]);

  // Measure actual rendered content height inside a page editor ignoring trailing blank lines (O(1) tail scan)
  const measureUnscaledContentHeightPx = useCallback((el: HTMLElement): number => {
    try {
      const zoomScale = Math.max(0.1, (docState.zoom || 100) / 100);
      const isBodyTarget = el.getAttribute('data-word-target') === 'body';
      const padTop = isBodyTarget
        ? (paperMetrics.bodyPaddingTopCm || 0) * CSS_PX_PER_CM
        : parseFloat(window.getComputedStyle(el).paddingTop) || 0;
      const elRect = el.getBoundingClientRect();
      const contentStartTop = elRect.top + padTop * zoomScale;

      const container = unwrapPageFlowContainer(el);
      const sel = typeof window !== 'undefined' ? window.getSelection() : null;
      const activeRangeNode = sel && sel.rangeCount > 0 ? sel.getRangeAt(0).startContainer : null;

      let maxChildBottom = contentStartTop;
      const children = container.children;
      const childCount = children.length;
      const isBlankElement = (node: HTMLElement) =>
        (node.tagName === 'P' || node.tagName === 'DIV') &&
        !node.hasAttribute('data-word-shape') &&
        !node.classList.contains('word-shape-wrapper') &&
        !node.textContent?.trim() &&
        !node.querySelector('img, table, hr, svg, [data-word-shape], .word-shape-wrapper');

      // Find last meaningful non-blank child index (still include trailing blank block if it holds the user's caret)
      let lastEffectiveIdx = childCount - 1;
      while (lastEffectiveIdx >= 0) {
        const tail = children[lastEffectiveIdx] as HTMLElement;
        if (
          tail.getAttribute('data-page-break') === 'true' ||
          tail.classList.contains('word-page-break')
        ) {
          lastEffectiveIdx--;
          continue;
        }
        const hasCaretInside = Boolean(activeRangeNode && tail.contains(activeRangeNode));
        if (isBlankElement(tail) && !hasCaretInside && lastEffectiveIdx > 0) {
          lastEffectiveIdx--;
          continue;
        }
        break;
      }

      // Scan only the tail meaningful blocks (max 6) instead of measuring every block in the page on every keystroke
      const startScanIdx = Math.max(0, lastEffectiveIdx - 5);
      for (let i = lastEffectiveIdx; i >= startScanIdx; i--) {
        const child = children[i] as HTMLElement;
        if (
          child.getAttribute('data-page-break') === 'true' ||
          child.classList.contains('word-page-break')
        ) {
          continue;
        }
        if (isBlankElement(child) && childCount <= 1) continue;

        const rect = child.getBoundingClientRect();
        if (rect.bottom > maxChildBottom) {
          maxChildBottom = rect.bottom;
        }
      }

      if (childCount === 0 && (el.textContent || '').trim().length > 0) {
        const range = document.createRange();
        range.selectNodeContents(el);
        const rect = range.getBoundingClientRect();
        if (rect.bottom > maxChildBottom) {
          maxChildBottom = rect.bottom;
        }
      }

      return Math.max(0, (maxChildBottom - contentStartTop) / zoomScale);
    } catch {
      return 0;
    }
  }, [docState.zoom, paperMetrics.bodyPaddingTopCm]);

  const cleanedPageCacheRef = useRef<Map<number, { raw: string; cleaned: string }>>(new Map());
  const unifiedPagesRef = useRef<string[]>(unifiedPages);
  unifiedPagesRef.current = unifiedPages;
  const activeFocusedPageIdxRef = useRef<number>(activeFocusedPageIdx);
  activeFocusedPageIdxRef.current = activeFocusedPageIdx;
  const hasTempCaretMarkerRef = useRef<boolean>(false);
  const lastSyncedByTypingRef = useRef<boolean>(false);
  const updatingStateResetTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  const syncLinkedDocumentFlow = useCallback((activePageIndex?: number, forceRepaginate = false, overrideManualBreakAfter?: boolean[]) => {
    isUpdatingFromState.current = true;
    if (updatingStateResetTimerRef.current) {
      clearTimeout(updatingStateResetTimerRef.current);
      updatingStateResetTimerRef.current = null;
    }
    const currentPages = unifiedPagesRef.current;
    const currentFocusedPageIdx = activeFocusedPageIdxRef.current;
    const effectiveManualBreaks = overrideManualBreakAfter || manualBreakAfter;

    const cleanIntraPageDuplicateFlowAttrs = (chunkHtml: string): string => {
      if (!chunkHtml) return '';
      try {
        const cleaned = chunkHtml;
        if (!cleaned.includes('data-flow-') && !cleaned.includes('data-enter-line')) {
          return cleaned;
        }

        const probe = document.createElement('div');
        probe.innerHTML = cleaned;
        probe.querySelectorAll<HTMLElement>('[data-enter-line]').forEach((node) => {
          const hasRealContent =
            (node.textContent || '').replace(/\u00A0/g, ' ').trim().length > 0 ||
            Boolean(node.querySelector('img, table, canvas, svg, iframe, [data-word-shape], .word-shape-wrapper'));
          if (hasRealContent) {
            node.removeAttribute('data-enter-line');
          }
        });
        ['data-flow-id', 'data-flow-item-id'].forEach((attrName) => {
          const seen = new Map<string, HTMLElement[]>();
          probe.querySelectorAll<HTMLElement>(`[${attrName}]`).forEach((node) => {
            const val = node.getAttribute(attrName);
            if (!val) return;
            const list = seen.get(val) || [];
            list.push(node);
            seen.set(val, list);
          });
          seen.forEach((nodes) => {
            if (nodes.length <= 1) return;
            for (let k = 0; k < nodes.length - 1; k++) {
              nodes[k].removeAttribute(attrName);
              nodes[k].removeAttribute('data-flow-part');
            }
          });
        });
        return probe.innerHTML;
      } catch {
        return chunkHtml;
      }
    };

    const cleanChunks: string[] = [];
    const pageCache = cleanedPageCacheRef.current;
    for (let i = 0; i < currentPages.length; i++) {
      const el = pageRefs.current[i] || (i === 0 ? editorRef.current : null);
      const inner = el ? el.innerHTML : (currentPages[i] || '');
      const cached = pageCache.get(i);
      if (cached && cached.raw === inner) {
        cleanChunks.push(cached.cleaned);
        continue;
      }
      const normalized = cleanIntraPageDuplicateFlowAttrs(
        stripSpellcheckMarkupFromHtml(stripCaretMarkerFromHtml(inner)).replace(/<(p|div)([^>]*)>\s*<\/\1>/gi, '<$1$2><br></$1>')
      );
      pageCache.set(i, { raw: inner, cleaned: normalized });
      cleanChunks.push(normalized);
    }
    if (pageCache.size > currentPages.length) {
      for (const k of pageCache.keys()) {
        if (k >= currentPages.length) pageCache.delete(k);
      }
    }

    const maxAllowedH = getUsablePageContentHeightPx(paperMetrics);

    // إذا فاضت الصفحة الحالية وكان الفاصل بعدها يدوياً نحو صفحة تالية فارغة، افتح الفاصل ليتدفق النص بسلاسة للصفحة التالية
    let workingManualBreaks = [...effectiveManualBreaks];
    const activeProbeEl =
      activePageIndex !== undefined
        ? (pageRefs.current[activePageIndex] || (activePageIndex === 0 ? editorRef.current : null))
        : (pageRefs.current[currentFocusedPageIdx] || editorRef.current);
    const activeProbeIdx = activePageIndex ?? currentFocusedPageIdx;
    if (
      !isWebMode &&
      activeProbeEl &&
      activeProbeIdx >= 0 &&
      activeProbeIdx < cleanChunks.length - 1 &&
      workingManualBreaks[activeProbeIdx]
    ) {
      const probeH = measureUnscaledContentHeightPx(activeProbeEl);
      if (probeH > maxAllowedH + 1) {
        const nextRaw = cleanChunks[activeProbeIdx + 1] || '';
        const nextText = nextRaw.replace(/<[^>]*>/g, '').replace(/&nbsp;/g, ' ').trim();
        const nextHasMedia = /<(?:img|table|canvas|svg|iframe)\b|data-word-shape=|word-shape-wrapper/i.test(nextRaw);
        if (!nextText && !nextHasMedia) {
          workingManualBreaks[activeProbeIdx] = false;
        }
      }
    }

    const rawCombined = reassembleLinkedDocumentHtml(cleanChunks, workingManualBreaks, MANUAL_PAGE_BREAK_HTML);
    const cleanCombined =
      forceRepaginate && rawCombined.length < 32_000
        ? deduplicateConsecutiveHtmlBlocks(rawCombined)
        : rawCombined;

    const resolveActivePageIdx = (): number => {
      if (activePageIndex !== undefined) return activePageIndex;
      try {
        const activeNode =
          (document.activeElement as HTMLElement | null) ||
          (window.getSelection()?.anchorNode as HTMLElement | null);
        const anchorEl =
          activeNode && activeNode.nodeType === Node.TEXT_NODE
            ? activeNode.parentElement
            : (activeNode as HTMLElement | null);
        const pageHost = anchorEl?.closest?.('[data-page-index]') as HTMLElement | null;
        if (pageHost) {
          const parsed = parseInt(pageHost.getAttribute('data-page-index') || '0', 10);
          if (!Number.isNaN(parsed)) return parsed;
        }
      } catch {}
      return Math.max(0, Math.min(currentFocusedPageIdx, currentPages.length - 1));
    };

    const activeIdx = resolveActivePageIdx();
    const activeEl = pageRefs.current[activeIdx] || (activeIdx === 0 ? editorRef.current : null);
    const currentInputType = lastInputTypeRef.current || '';
    const isDeleteOp = currentInputType.startsWith('delete') || pendingIsDeleteOpRef.current || forceRepaginate;
    lastInputTypeRef.current = '';
    pendingIsDeleteOpRef.current = false;

    if (isWebMode) {
      if (cleanCombined !== lastSyncedHtmlRef.current) {
        lastSyncedByTypingRef.current = !forceRepaginate;
        lastSyncedHtmlRef.current = cleanCombined;
        onUpdateContent(cleanCombined);
      }
      updatingStateResetTimerRef.current = setTimeout(() => {
        updatingStateResetTimerRef.current = null;
        isUpdatingFromState.current = false;
      }, 40);
      return;
    }

    let shouldCheckReflow = forceRepaginate;
    const activeSelForReflow = typeof window !== 'undefined' ? window.getSelection() : null;
    const reflowSelNode = activeSelForReflow?.anchorNode || document.activeElement;
    const reflowSelEl = reflowSelNode
      ? (reflowSelNode.nodeType === Node.ELEMENT_NODE ? (reflowSelNode as HTMLElement) : reflowSelNode.parentElement)
      : null;
    const editingInsideShapeText = Boolean(
      reflowSelEl?.closest('.word-shape-text, [data-editor-shape="true"], [data-word-shape="true"], .word-shape-wrapper')
    );
    if (!shouldCheckReflow && activeEl) {
      const activeContentH = measureUnscaledContentHeightPx(activeEl);
      const isOverflowing = activeContentH > maxAllowedH + 1;

      const lineHeightPx = Math.max(14, paperMetrics.capacity.lineHeightPx || 20);
      const hasSpaceForMore = isDeleteOp
        ? activeContentH <= maxAllowedH - lineHeightPx * 0.65
        : activeContentH <= maxAllowedH - lineHeightPx * 0.95;

      // Bidirectional reflow: pull from next page whenever space opens (disabled while editing text inside a shape)
      const canPullFromNext =
        !editingInsideShapeText &&
        activeIdx < currentPages.length - 1 &&
        !workingManualBreaks[activeIdx] &&
        hasSpaceForMore;

      let canPullIntoPrevPage = false;
      if (!editingInsideShapeText && isDeleteOp && activeIdx > 0 && !workingManualBreaks[activeIdx - 1]) {
        const prevEl = pageRefs.current[activeIdx - 1] || (activeIdx - 1 === 0 ? editorRef.current : null);
        if (prevEl) {
          const prevContentH = measureUnscaledContentHeightPx(prevEl);
          if (prevContentH <= maxAllowedH - lineHeightPx * 0.65) {
            canPullIntoPrevPage = true;
          }
        }
      }

      if (isOverflowing || canPullFromNext || canPullIntoPrevPage) {
        shouldCheckReflow = true;
      }
    }

    const manualBreaksChanged = workingManualBreaks.some((v, idx) => v !== effectiveManualBreaks[idx]);
    if (shouldCheckReflow) {
      const testMeta = calculateUnifiedDocumentPagesWithMeta(cleanCombined, paperMetrics);
      const pageCountChanged = testMeta.pages.length !== currentPages.length;
      const boundaryShifted =
        pageCountChanged ||
        testMeta.pages.some((p, i) => getPageFlowSignature(p) !== getPageFlowSignature(cleanChunks[i] || ''));

      if (boundaryShifted || Boolean(overrideManualBreakAfter) || manualBreaksChanged) {
        let insertedMarker: HTMLSpanElement | null = null;
        let injectedTempBr: HTMLBRElement | null = null;
        const sel = window.getSelection();
        const activeRange =
          sel && sel.rangeCount > 0
            ? sel.getRangeAt(0)
            : (savedSelectionRef.current && document.contains(savedSelectionRef.current.startContainer)
                ? savedSelectionRef.current
                : null);
        const selectionOwnerEl = activeRange
          ? (pageRefs.current.find((p) => p && p.contains(activeRange.startContainer)) ||
              (activeEl && activeEl.contains(activeRange.startContainer) ? activeEl : null))
          : null;
        const rangeStartEl = activeRange
          ? (activeRange.startContainer.nodeType === Node.ELEMENT_NODE
              ? (activeRange.startContainer as HTMLElement)
              : activeRange.startContainer.parentElement)
          : null;
        const caretIsInsideShape = Boolean(
          rangeStartEl?.closest('[data-editor-shape="true"], [data-word-shape="true"], .word-shape-wrapper')
        );
        if (activeRange && selectionOwnerEl && !caretIsInsideShape) {
          try {
            selectionOwnerEl.querySelectorAll('[data-word-caret="1"]').forEach((m) => m.remove());
            const range = activeRange.cloneRange();
            range.collapse(true);
            insertedMarker = document.createElement('span');
            insertedMarker.setAttribute('data-word-caret', '1');
            insertedMarker.setAttribute(
              'style',
              'display:inline-block;width:0px;height:0px;overflow:hidden;font-size:0;line-height:0;padding:0;margin:0;border:0;'
            );
            range.insertNode(insertedMarker);

            const parentBlock = insertedMarker.parentElement;
            if (
              parentBlock &&
              (parentBlock.tagName === 'P' || parentBlock.tagName === 'DIV') &&
              !parentBlock.hasAttribute('data-newspaper-columns') &&
              !parentBlock.hasAttribute('data-word-shape') &&
              !parentBlock.hasAttribute('data-editor-shape') &&
              !parentBlock.classList.contains('word-shape-visual') &&
              !parentBlock.classList.contains('word-shape-text') &&
              !parentBlock.textContent?.trim() &&
              !parentBlock.querySelector('br, img, table, svg, [data-word-shape], .word-shape-wrapper')
            ) {
              injectedTempBr = document.createElement('br');
              parentBlock.appendChild(injectedTempBr);
            }
          } catch {
            insertedMarker = null;
          }
        }

        if (insertedMarker) {
          hasTempCaretMarkerRef.current = true;
          const markedChunks: string[] = [];
          for (let i = 0; i < currentPages.length; i++) {
            const el = pageRefs.current[i] || (i === 0 ? editorRef.current : null);
            const rawChunk = el ? el.innerHTML : (currentPages[i] || '');
            markedChunks.push(
              cleanIntraPageDuplicateFlowAttrs(
                stripSpellcheckMarkupFromHtml(rawChunk).replace(/<(p|div)([^>]*)>\s*<\/\1>/gi, '<$1$2><br></$1>')
              )
            );
          }
          if (insertedMarker.parentNode) {
            insertedMarker.parentNode.removeChild(insertedMarker);
          }
          if (injectedTempBr && injectedTempBr.parentNode) {
            injectedTempBr.parentNode.removeChild(injectedTempBr);
          }
          hasTempCaretMarkerRef.current = false;

          const markedCombined = deduplicateConsecutiveHtmlBlocks(
            reassembleLinkedDocumentHtml(markedChunks, workingManualBreaks, MANUAL_PAGE_BREAK_HTML)
          );
          const markedMeta = calculateUnifiedDocumentPagesWithMeta(markedCombined, paperMetrics);
          const caretTarget = findCaretTargetInPages(markedMeta.pages);
          if (caretTarget) {
            pendingCaretRestoreRef.current = caretTarget;
          }
        }

        incrementalPaginationRef.current = null;
        forceDomReflowSyncRef.current = true;
        cleanedPageCacheRef.current.clear();
        lastSyncedByTypingRef.current = false;
        lastSyncedHtmlRef.current = cleanCombined;
        onUpdateContent(cleanCombined);
        updatingStateResetTimerRef.current = setTimeout(() => {
          updatingStateResetTimerRef.current = null;
          isUpdatingFromState.current = false;
        }, 70);
        return;
      }
    }

    saveExactRange();

    if (cleanCombined === lastSyncedHtmlRef.current) {
      isUpdatingFromState.current = false;
      return;
    }

    incrementalPaginationRef.current = {
      contentHtml: cleanCombined,
      metricsSig: paperMetricsSig,
      pages: cleanChunks.map((c) => (c && c.trim() ? c : '<p><br></p>')),
      manualBreakAfter: workingManualBreaks,
    };
    lastSyncedByTypingRef.current = !forceRepaginate;
    lastSyncedHtmlRef.current = cleanCombined;
    onUpdateContent(cleanCombined);
    updatingStateResetTimerRef.current = setTimeout(() => {
      updatingStateResetTimerRef.current = null;
      isUpdatingFromState.current = false;
    }, 70);
  }, [
    manualBreakAfter,
    showPageBreaks,
    paperMetrics,
    paperMetricsSig,
    measureUnscaledContentHeightPx,
    stripCaretMarkerFromHtml,
    getPageFlowSignature,
    findCaretTargetInPages,
    onUpdateContent,
    editorRef,
    isWebMode,
  ]);

  const autoOverflowGuardRef = useRef<{ sig: string; count: number }>({ sig: '', count: 0 });
  useEffect(() => {
    if (isReadMode || isWebMode) return;
    if (lastSyncedByTypingRef.current) {
      lastSyncedByTypingRef.current = false;
      return;
    }
    const sig = `${paperMetrics.heightCm}|${paperMetrics.printableWidthPx}|${paperMetrics.printableHeightPx}|${paperMetrics.marginsCm.top}|${paperMetrics.marginsCm.bottom}|${paperMetrics.marginsCm.left}|${paperMetrics.marginsCm.right}|${paperMetrics.headerHeightCm}|${paperMetrics.footerHeightCm}|${paperMetrics.capacity.fontSizePt}|${paperMetrics.capacity.lineSpacing}|${paperMetrics.capacity.fontWeight}|${paperMetrics.capacity.wordSpacingCss}|${paperMetrics.capacity.letterSpacingCss}|${fontsVersion}|${unifiedPages.length}`;
    if (autoOverflowGuardRef.current.sig !== sig) {
      autoOverflowGuardRef.current = { sig, count: 0 };
    }
    if (autoOverflowGuardRef.current.count >= 2) return;

    const rafId = requestAnimationFrame(() => {
      if (isUpdatingFromState.current || isComposingRef.current) return;
      const maxPrintable = getUsablePageContentHeightPx(paperMetrics);
      const lineHeightPx = Math.max(14, paperMetrics.capacity.lineHeightPx || 22);
      for (let i = 0; i < unifiedPages.length; i++) {
        const el = pageRefs.current[i] || (i === 0 ? editorRef.current : null);
        if (!el) continue;
        const contentH = measureUnscaledContentHeightPx(el);
        const isPageOverflow = contentH > maxPrintable + 2;
        const nextRaw = i < unifiedPages.length - 1 ? (unifiedPages[i + 1] || '') : '';
        const nextHasMeaningfulContent =
          nextRaw.replace(/<[^>]*>/g, '').replace(/&nbsp;/g, ' ').trim().length > 0 ||
          /<(?:img|table|canvas|svg|iframe)\b|data-word-shape=|word-shape-wrapper/i.test(nextRaw);
        const isPageUnderflow =
          i < unifiedPages.length - 1 &&
          !manualBreakAfter[i] &&
          nextHasMeaningfulContent &&
          contentH <= maxPrintable - lineHeightPx * 1.02;
        if (isPageOverflow || isPageUnderflow) {
          autoOverflowGuardRef.current.count += 1;
          syncLinkedDocumentFlow(i, true);
          break;
        }
      }
    });
    return () => cancelAnimationFrame(rafId);
  }, [unifiedPages, manualBreakAfter, paperMetrics, showPageBreaks, fontsVersion, isReadMode, isWebMode, measureUnscaledContentHeightPx, syncLinkedDocumentFlow, editorRef]);

  const handleUnlockPageBreak = useCallback((boundaryPageIdx: number, caretOwnerPageIdx?: number) => {
    const updatedBreaks = [...manualBreakAfter];
    updatedBreaks[boundaryPageIdx] = false;
    syncLinkedDocumentFlow(caretOwnerPageIdx ?? boundaryPageIdx, true, updatedBreaks);
  }, [manualBreakAfter, syncLinkedDocumentFlow]);

  const focusPageAtEnd = useCallback((pageIndex: number) => {
    const targetPage = pageRefs.current[pageIndex] || (pageIndex === 0 ? editorRef.current : null);
    if (!targetPage) return;
    targetPage.focus({ preventScroll: true });
    try {
      const root = unwrapPageFlowContainer(targetPage);
      let lastBlock = root.lastElementChild as HTMLElement | null;
      if (lastBlock && (lastBlock.tagName === 'UL' || lastBlock.tagName === 'OL') && lastBlock.lastElementChild) {
        lastBlock = lastBlock.lastElementChild as HTMLElement;
      }
      const range = document.createRange();
      if (lastBlock) {
        const blockText = (lastBlock.textContent || '').replace(/[\u200B\uFEFF]/g, '');
        const hasMedia = Boolean(
          lastBlock.hasAttribute('data-word-shape') ||
          lastBlock.classList.contains('word-shape-wrapper') ||
          lastBlock.querySelector('img, table, hr, svg, [data-word-shape], .word-shape-wrapper')
        );
        if (!blockText.length && !hasMedia) {
          range.setStart(lastBlock, 0);
          range.collapse(true);
        } else if (lastBlock.hasAttribute('data-word-shape') || lastBlock.classList.contains('word-shape-wrapper')) {
          const shapeTextEl = lastBlock.querySelector('.word-shape-text') as HTMLElement | null;
          if (shapeTextEl) {
            range.selectNodeContents(shapeTextEl);
            range.collapse(false);
          } else {
            range.setStartAfter(lastBlock);
            range.collapse(true);
          }
        } else {
          const walker = document.createTreeWalker(lastBlock, NodeFilter.SHOW_TEXT, null);
          let lastText: Text | null = null;
          let node: Text | null;
          while ((node = walker.nextNode() as Text | null)) {
            if ((node.nodeValue || '').length > 0) lastText = node;
          }
          if (lastText) {
            range.setStart(lastText, lastText.nodeValue?.length || 0);
            range.collapse(true);
          } else {
            range.selectNodeContents(lastBlock);
            range.collapse(false);
          }
        }
      } else {
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
        let lastText: Text | null = null;
        let node: Text | null;
        while ((node = walker.nextNode() as Text | null)) {
          if ((node.nodeValue || '').length > 0) lastText = node;
        }
        if (lastText) {
          range.setStart(lastText, lastText.nodeValue?.length || 0);
          range.collapse(true);
        } else {
          range.selectNodeContents(root);
          range.collapse(false);
        }
      }
      const sel = window.getSelection();
      sel?.removeAllRanges();
      sel?.addRange(range);
      saveExactRange();
    } catch {}
  }, [editorRef, saveExactRange]);

  const handleCrossPageBoundaryEdit = useCallback((direction: 'backspace' | 'delete', pageIdx: number): boolean => {
    const createCaretMarker = (): HTMLSpanElement => {
      const m = document.createElement('span');
      m.setAttribute('data-word-caret', '1');
      m.setAttribute(
        'style',
        'display:inline-block;width:0px;height:0px;overflow:hidden;font-size:0;line-height:0;padding:0;margin:0;border:0;'
      );
      return m;
    };

    const isAtomicShapeEl = (el: HTMLElement | null): boolean =>
      Boolean(
        el &&
        (el.hasAttribute('data-word-shape') ||
          el.classList.contains('word-shape-wrapper') ||
          el.classList.contains('word-image-wrapper'))
      );

    const isBlockEmpty = (el: HTMLElement | null): boolean =>
      !el ||
      (!isAtomicShapeEl(el) &&
        !(el.textContent || '').replace(/[\u200B\uFEFF]/g, '').trim() &&
        !el.querySelector('img, table, hr, svg, [data-word-shape], .word-shape-wrapper'));

    const deleteLastCharInNode = (block: HTMLElement): boolean => {
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT, null);
      let lastText: Text | null = null;
      let n: Text | null;
      while ((n = walker.nextNode() as Text | null)) {
        if ((n.nodeValue || '').length > 0) lastText = n;
      }
      if (lastText && lastText.nodeValue) {
        const val = lastText.nodeValue;
        const step = val.length >= 2 && (val.codePointAt(val.length - 2) ?? 0) > 0xffff ? 2 : 1;
        lastText.nodeValue = val.slice(0, val.length - step);
        return true;
      }
      return false;
    };

    const deleteFirstCharInNode = (block: HTMLElement): boolean => {
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT, null);
      let firstText: Text | null = null;
      let n: Text | null;
      while ((n = walker.nextNode() as Text | null)) {
        if ((n.nodeValue || '').length > 0) {
          firstText = n;
          break;
        }
      }
      if (firstText && firstText.nodeValue) {
        const val = firstText.nodeValue;
        const step = (val.codePointAt(0) ?? 0) > 0xffff ? 2 : 1;
        firstText.nodeValue = val.slice(step);
        return true;
      }
      return false;
    };

    const placeMarkerAtEndOfBlock = (block: HTMLElement, marker: HTMLSpanElement) => {
      const lastChild = block.lastChild;
      if (lastChild && lastChild.nodeType === Node.ELEMENT_NODE && (lastChild as HTMLElement).tagName === 'BR') {
        block.insertBefore(marker, lastChild);
      } else {
        block.appendChild(marker);
      }
    };

    const placeMarkerAtStartOfBlock = (block: HTMLElement, marker: HTMLSpanElement) => {
      block.insertBefore(marker, block.firstChild);
    };

    const mergeIntoBlockWithMarker = (
      targetBlock: HTMLElement,
      sourceBlock: HTMLElement,
      marker: HTMLSpanElement,
      parentListToCleanup: HTMLElement | null,
      preserveSpaceOnSoftSeam: boolean
    ) => {
      targetBlock.removeAttribute('data-flow-id');
      targetBlock.removeAttribute('data-flow-part');
      targetBlock.removeAttribute('data-flow-item-id');

      if (isBlockEmpty(targetBlock)) {
        targetBlock.querySelectorAll('br').forEach((br) => br.remove());
      } else {
        const tailBr = targetBlock.lastChild;
        if (tailBr && tailBr.nodeType === Node.ELEMENT_NODE && (tailBr as HTMLElement).tagName === 'BR') {
          tailBr.remove();
        }
      }

      if (preserveSpaceOnSoftSeam) {
        const leftText = (targetBlock.textContent || '').replace(/[\u200B\uFEFF]/g, '');
        const rightText = (sourceBlock.textContent || '').replace(/[\u200B\uFEFF]/g, '');
        if (leftText.length > 0 && rightText.length > 0 && !/\s$/.test(leftText) && !/^\s/.test(rightText)) {
          targetBlock.appendChild(document.createTextNode(' '));
        }
      }

      targetBlock.appendChild(marker);

      if (!isBlockEmpty(sourceBlock)) {
        while (sourceBlock.firstChild) {
          targetBlock.appendChild(sourceBlock.firstChild);
        }
      }
      if (!(targetBlock.textContent || '').length && !targetBlock.querySelector('img, table, br, svg, [data-word-shape], .word-shape-wrapper')) {
        targetBlock.appendChild(document.createElement('br'));
      }
      sourceBlock.remove();
      if (parentListToCleanup && parentListToCleanup !== sourceBlock && parentListToCleanup.children.length === 0) {
        parentListToCleanup.remove();
      }
    };

    const commitOffscreenCrossPageEdit = (
      editedIndices: Map<number, string>,
      workingManualBreaks: boolean[]
    ) => {
      const markedChunks: string[] = [];
      const cleanChunks: string[] = [];

      for (let i = 0; i < unifiedPages.length; i++) {
        const rawHtml = editedIndices.has(i)
          ? editedIndices.get(i)!
          : ((pageRefs.current[i] || (i === 0 ? editorRef.current : null))?.innerHTML || unifiedPages[i] || '');
        const normalizedMarked = rawHtml.replace(/<(p|div)([^>]*)>\s*<\/\1>/gi, '<$1$2><br></$1>');
        markedChunks.push(normalizedMarked);
        cleanChunks.push(
          stripCaretMarkerFromHtml(normalizedMarked).replace(/<(p|div)([^>]*)>\s*<\/\1>/gi, '<$1$2><br></$1>')
        );
      }

      const markedCombined = deduplicateConsecutiveHtmlBlocks(
        reassembleLinkedDocumentHtml(markedChunks, workingManualBreaks, MANUAL_PAGE_BREAK_HTML)
      );
      const cleanCombined = deduplicateConsecutiveHtmlBlocks(
        reassembleLinkedDocumentHtml(cleanChunks, workingManualBreaks, MANUAL_PAGE_BREAK_HTML)
      );

      const markedMeta = calculateUnifiedDocumentPagesWithMeta(markedCombined, paperMetrics);
      const caretTarget = findCaretTargetInPages(markedMeta.pages);
      if (caretTarget) {
        pendingCaretRestoreRef.current = caretTarget;
      }

      isUpdatingFromState.current = true;
      pendingIsDeleteOpRef.current = true;
      lastInputTypeRef.current = direction === 'backspace' ? 'deleteContentBackward' : 'deleteContentForward';
      forceDomReflowSyncRef.current = true;
      cleanedPageCacheRef.current.clear();
      lastSyncedHtmlRef.current = cleanCombined;
      onUpdateContent(cleanCombined);
      setTimeout(() => {
        isUpdatingFromState.current = false;
      }, 70);
    };

    if (direction === 'backspace' && pageIdx > 0) {
      const prevRaw = (pageRefs.current[pageIdx - 1] || (pageIdx - 1 === 0 ? editorRef.current : null))?.innerHTML ?? unifiedPages[pageIdx - 1];
      const currRaw = pageRefs.current[pageIdx]?.innerHTML ?? unifiedPages[pageIdx];
      if (prevRaw === undefined || currRaw === undefined) return false;

      const prevSandbox = document.createElement('div');
      prevSandbox.innerHTML = prevRaw || '<p><br></p>';
      const currSandbox = document.createElement('div');
      currSandbox.innerHTML = currRaw || '<p><br></p>';

      const prevRoot = unwrapPageFlowContainer(prevSandbox);
      const currRoot = unwrapPageFlowContainer(currSandbox);
      const lastBlock = prevRoot.lastElementChild as HTMLElement | null;
      const firstBlock = currRoot.firstElementChild as HTMLElement | null;
      const workingBreaks = [...manualBreakAfter];
      const marker = createCaretMarker();

      if (workingBreaks[pageIdx - 1]) {
        workingBreaks[pageIdx - 1] = false;
        const currHasContent = Boolean(
          currRoot.textContent?.trim() || currRoot.querySelector('img, table, hr, svg, [data-word-shape], .word-shape-wrapper')
        );
        if (!currHasContent) {
          currRoot.innerHTML = '';
          if (lastBlock) {
            placeMarkerAtEndOfBlock(lastBlock, marker);
          } else {
            prevRoot.appendChild(marker);
          }
        } else {
          if (lastBlock && isBlockEmpty(lastBlock)) {
            lastBlock.remove();
          }
          if (firstBlock) {
            const firstLeaf =
              (firstBlock.tagName === 'UL' || firstBlock.tagName === 'OL') && firstBlock.firstElementChild
                ? (firstBlock.firstElementChild as HTMLElement)
                : firstBlock;
            placeMarkerAtStartOfBlock(firstLeaf, marker);
          } else {
            currRoot.appendChild(marker);
          }
        }
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx - 1, prevSandbox.innerHTML],
            [pageIdx, currSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      if (firstBlock && isBlockEmpty(firstBlock)) {
        firstBlock.remove();
        if (lastBlock) {
          const lastLeaf =
            (lastBlock.tagName === 'UL' || lastBlock.tagName === 'OL') && lastBlock.lastElementChild
              ? (lastBlock.lastElementChild as HTMLElement)
              : lastBlock;
          placeMarkerAtEndOfBlock(lastLeaf, marker);
        } else {
          prevRoot.appendChild(marker);
        }
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx - 1, prevSandbox.innerHTML],
            [pageIdx, currSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      if (lastBlock && isBlockEmpty(lastBlock) && firstBlock) {
        lastBlock.innerHTML = '';
        placeMarkerAtStartOfBlock(lastBlock, marker);
        const firstLeaf =
          (firstBlock.tagName === 'UL' || firstBlock.tagName === 'OL') && firstBlock.firstElementChild
            ? (firstBlock.firstElementChild as HTMLElement)
            : firstBlock;
        while (firstLeaf.firstChild) {
          lastBlock.appendChild(firstLeaf.firstChild);
        }
        if (!(lastBlock.textContent || '').length && !lastBlock.querySelector('img, table, br, svg, [data-word-shape], .word-shape-wrapper')) {
          lastBlock.appendChild(document.createElement('br'));
        }
        firstLeaf.remove();
        if (firstBlock !== firstLeaf && firstBlock.children.length === 0) firstBlock.remove();
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx - 1, prevSandbox.innerHTML],
            [pageIdx, currSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      const isListSeam = Boolean(
        lastBlock && firstBlock &&
        (lastBlock.tagName === 'UL' || lastBlock.tagName === 'OL') &&
        (firstBlock.tagName === 'UL' || firstBlock.tagName === 'OL')
      );
      const lastLiSeam = isListSeam ? (lastBlock!.lastElementChild as HTMLElement | null) : null;
      const firstLiSeam = isListSeam ? (firstBlock!.firstElementChild as HTMLElement | null) : null;
      const hasSplitItemSeam = Boolean(
        lastLiSeam && firstLiSeam &&
        lastLiSeam.getAttribute('data-flow-item-id') &&
        lastLiSeam.getAttribute('data-flow-item-id') === firstLiSeam.getAttribute('data-flow-item-id')
      );

      if (
        lastBlock && firstBlock && !isListSeam &&
        lastBlock.getAttribute('data-flow-id') &&
        lastBlock.getAttribute('data-flow-id') === firstBlock.getAttribute('data-flow-id')
      ) {
        deleteLastCharInNode(lastBlock);
        mergeIntoBlockWithMarker(lastBlock, firstBlock, marker, null, true);
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx - 1, prevSandbox.innerHTML],
            [pageIdx, currSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      if (hasSplitItemSeam && lastLiSeam && firstLiSeam) {
        deleteLastCharInNode(lastLiSeam);
        mergeIntoBlockWithMarker(lastLiSeam, firstLiSeam, marker, firstBlock, true);
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx - 1, prevSandbox.innerHTML],
            [pageIdx, currSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      if (lastBlock && firstBlock) {
        if (
          isAtomicShapeEl(lastBlock) ||
          isAtomicShapeEl(firstBlock) ||
          lastBlock.tagName === 'TABLE' ||
          lastBlock.tagName === 'HR' ||
          firstBlock.tagName === 'TABLE' ||
          firstBlock.tagName === 'HR'
        ) {
          placeMarkerAtStartOfBlock(firstBlock, marker);
          commitOffscreenCrossPageEdit(
            new Map([
              [pageIdx - 1, prevSandbox.innerHTML],
              [pageIdx, currSandbox.innerHTML],
            ]),
            workingBreaks
          );
          return true;
        }
        const mergeTarget =
          (lastBlock.tagName === 'UL' || lastBlock.tagName === 'OL') && lastBlock.lastElementChild
            ? (lastBlock.lastElementChild as HTMLElement)
            : lastBlock;
        const mergeSource =
          (firstBlock.tagName === 'UL' || firstBlock.tagName === 'OL') && firstBlock.firstElementChild
            ? (firstBlock.firstElementChild as HTMLElement)
            : firstBlock;

        mergeIntoBlockWithMarker(mergeTarget, mergeSource, marker, firstBlock, false);
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx - 1, prevSandbox.innerHTML],
            [pageIdx, currSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      if (lastBlock) {
        placeMarkerAtEndOfBlock(lastBlock, marker);
      } else {
        prevRoot.appendChild(marker);
      }
      commitOffscreenCrossPageEdit(
        new Map([
          [pageIdx - 1, prevSandbox.innerHTML],
          [pageIdx, currSandbox.innerHTML],
        ]),
        workingBreaks
      );
      return true;
    }

    if (direction === 'delete' && pageIdx < unifiedPages.length - 1) {
      const currRaw = (pageRefs.current[pageIdx] || (pageIdx === 0 ? editorRef.current : null))?.innerHTML ?? unifiedPages[pageIdx];
      const nextRaw = pageRefs.current[pageIdx + 1]?.innerHTML ?? unifiedPages[pageIdx + 1];
      if (currRaw === undefined || nextRaw === undefined) return false;

      const currSandbox = document.createElement('div');
      currSandbox.innerHTML = currRaw || '<p><br></p>';
      const nextSandbox = document.createElement('div');
      nextSandbox.innerHTML = nextRaw || '<p><br></p>';

      const currRoot = unwrapPageFlowContainer(currSandbox);
      const nextRoot = unwrapPageFlowContainer(nextSandbox);
      const lastBlock = currRoot.lastElementChild as HTMLElement | null;
      const firstBlock = nextRoot.firstElementChild as HTMLElement | null;

      const workingBreaks = [...manualBreakAfter];
      const hadManualBreak = Boolean(workingBreaks[pageIdx]);
      if (hadManualBreak) workingBreaks[pageIdx] = false;
      const marker = createCaretMarker();

      if (firstBlock && isBlockEmpty(firstBlock)) {
        firstBlock.remove();
        if (lastBlock) {
          placeMarkerAtEndOfBlock(lastBlock, marker);
        } else {
          currRoot.appendChild(marker);
        }
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx, currSandbox.innerHTML],
            [pageIdx + 1, nextSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      if (lastBlock && isBlockEmpty(lastBlock)) {
        if (firstBlock) {
          lastBlock.innerHTML = '';
          placeMarkerAtStartOfBlock(lastBlock, marker);
          const firstLeaf =
            (firstBlock.tagName === 'UL' || firstBlock.tagName === 'OL') && firstBlock.firstElementChild
              ? (firstBlock.firstElementChild as HTMLElement)
              : firstBlock;
          while (firstLeaf.firstChild) lastBlock.appendChild(firstLeaf.firstChild);
          if (!(lastBlock.textContent || '').length && !lastBlock.querySelector('img, table, br, svg, [data-word-shape], .word-shape-wrapper')) {
            lastBlock.appendChild(document.createElement('br'));
          }
          firstLeaf.remove();
          if (firstBlock !== firstLeaf && firstBlock.children.length === 0) firstBlock.remove();
        } else {
          lastBlock.remove();
          currRoot.appendChild(marker);
        }
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx, currSandbox.innerHTML],
            [pageIdx + 1, nextSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      if (hadManualBreak) {
        if (lastBlock) {
          placeMarkerAtEndOfBlock(lastBlock, marker);
        } else {
          currRoot.appendChild(marker);
        }
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx, currSandbox.innerHTML],
            [pageIdx + 1, nextSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      const isListSeam = Boolean(
        lastBlock && firstBlock &&
        (lastBlock.tagName === 'UL' || lastBlock.tagName === 'OL') &&
        (firstBlock.tagName === 'UL' || firstBlock.tagName === 'OL')
      );
      const lastLiSeam = isListSeam ? (lastBlock!.lastElementChild as HTMLElement | null) : null;
      const firstLiSeam = isListSeam ? (firstBlock!.firstElementChild as HTMLElement | null) : null;
      const hasSplitItemSeam = Boolean(
        lastLiSeam && firstLiSeam &&
        lastLiSeam.getAttribute('data-flow-item-id') &&
        lastLiSeam.getAttribute('data-flow-item-id') === firstLiSeam.getAttribute('data-flow-item-id')
      );

      if (
        lastBlock && firstBlock && !isListSeam &&
        lastBlock.getAttribute('data-flow-id') &&
        lastBlock.getAttribute('data-flow-id') === firstBlock.getAttribute('data-flow-id')
      ) {
        deleteFirstCharInNode(firstBlock);
        mergeIntoBlockWithMarker(lastBlock, firstBlock, marker, null, true);
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx, currSandbox.innerHTML],
            [pageIdx + 1, nextSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      if (hasSplitItemSeam && lastLiSeam && firstLiSeam) {
        deleteFirstCharInNode(firstLiSeam);
        mergeIntoBlockWithMarker(lastLiSeam, firstLiSeam, marker, firstBlock, true);
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx, currSandbox.innerHTML],
            [pageIdx + 1, nextSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      if (lastBlock && firstBlock) {
        if (
          isAtomicShapeEl(lastBlock) ||
          isAtomicShapeEl(firstBlock) ||
          lastBlock.tagName === 'TABLE' ||
          lastBlock.tagName === 'HR' ||
          firstBlock.tagName === 'TABLE' ||
          firstBlock.tagName === 'HR'
        ) {
          placeMarkerAtEndOfBlock(lastBlock, marker);
          commitOffscreenCrossPageEdit(
            new Map([
              [pageIdx, currSandbox.innerHTML],
              [pageIdx + 1, nextSandbox.innerHTML],
            ]),
            workingBreaks
          );
          return true;
        }
        const mergeTarget =
          (lastBlock.tagName === 'UL' || lastBlock.tagName === 'OL') && lastBlock.lastElementChild
            ? (lastBlock.lastElementChild as HTMLElement)
            : lastBlock;
        const mergeSource =
          (firstBlock.tagName === 'UL' || firstBlock.tagName === 'OL') && firstBlock.firstElementChild
            ? (firstBlock.firstElementChild as HTMLElement)
            : firstBlock;

        mergeIntoBlockWithMarker(mergeTarget, mergeSource, marker, firstBlock, false);
        commitOffscreenCrossPageEdit(
          new Map([
            [pageIdx, currSandbox.innerHTML],
            [pageIdx + 1, nextSandbox.innerHTML],
          ]),
          workingBreaks
        );
        return true;
      }

      return false;
    }

    return false;
  }, [
    manualBreakAfter,
    unifiedPages,
    paperMetrics,
    stripCaretMarkerFromHtml,
    findCaretTargetInPages,
    onUpdateContent,
    editorRef,
  ]);

  const typingSyncTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const typingSyncRafRef = useRef<number | null>(null);
  const overflowCheckRafRef = useRef<number | null>(null);
  const lastOverflowCheckAtRef = useRef<number>(0);
  const pendingTypingPageIdxRef = useRef<number | undefined>(undefined);
  const alignCaretRafRef = useRef<number | null>(null);
  const lastPasteGuardRef = useRef<{ signature: string; at: number; handling: boolean }>({
    signature: '',
    at: 0,
    handling: false,
  });
  const suppressInputAfterPasteUntilRef = useRef<number>(0);
  const lastHandledActionIdRef = useRef<number>(0);

  const flushPendingTypingSync = useCallback((fallbackPageIdx?: number) => {
    if (overflowCheckRafRef.current !== null) {
      cancelAnimationFrame(overflowCheckRafRef.current);
      overflowCheckRafRef.current = null;
    }
    const hadPendingRaf = typingSyncRafRef.current !== null;
    if (typingSyncRafRef.current !== null) {
      cancelAnimationFrame(typingSyncRafRef.current);
      typingSyncRafRef.current = null;
    }
    if (typingSyncTimerRef.current || hadPendingRaf) {
      if (typingSyncTimerRef.current) {
        clearTimeout(typingSyncTimerRef.current);
        typingSyncTimerRef.current = null;
      }
      const idx = pendingTypingPageIdxRef.current ?? fallbackPageIdx;
      pendingTypingPageIdxRef.current = undefined;
      syncLinkedDocumentFlow(idx, false);
    }
  }, [syncLinkedDocumentFlow]);

  useEffect(() => {
    return () => {
      if (typingSyncTimerRef.current) {
        clearTimeout(typingSyncTimerRef.current);
      }
      if (typingSyncRafRef.current !== null) {
        cancelAnimationFrame(typingSyncRafRef.current);
      }
      if (overflowCheckRafRef.current !== null) {
        cancelAnimationFrame(overflowCheckRafRef.current);
      }
      if (alignCaretRafRef.current !== null) {
        cancelAnimationFrame(alignCaretRafRef.current);
      }
      if (updatingStateResetTimerRef.current) {
        clearTimeout(updatingStateResetTimerRef.current);
      }
    };
  }, []);

  const handleInput = useCallback((activePageIndex?: number, forceRepaginate = false, checkOverflowSoon = false) => {
    const curInput = lastInputTypeRef.current || '';
    if (Date.now() < suppressInputAfterPasteUntilRef.current && (!forceRepaginate || curInput === 'insertFromPaste')) {
      return;
    }
    if (curInput.startsWith('delete') || curInput === 'historyUndo' || curInput === 'historyRedo') {
      pendingIsDeleteOpRef.current = true;
    }

    const targetIdx = activePageIndex ?? activeFocusedPageIdxRef.current;
    const activeEl = pageRefs.current[targetIdx] || (targetIdx === 0 ? editorRef.current : null);
    if (activeEl && hasTempCaretMarkerRef.current) {
      activeEl.querySelectorAll('[data-word-caret="1"]').forEach((m) => m.remove());
      hasTempCaretMarkerRef.current = false;
    }

    if (forceRepaginate) {
      if (overflowCheckRafRef.current !== null) {
        cancelAnimationFrame(overflowCheckRafRef.current);
        overflowCheckRafRef.current = null;
      }
      if (typingSyncRafRef.current !== null) {
        cancelAnimationFrame(typingSyncRafRef.current);
        typingSyncRafRef.current = null;
      }
      if (typingSyncTimerRef.current) {
        clearTimeout(typingSyncTimerRef.current);
        typingSyncTimerRef.current = null;
      }
      pendingTypingPageIdxRef.current = undefined;
      syncLinkedDocumentFlow(activePageIndex, true);
      return;
    }

    if (typingSyncRafRef.current !== null) {
      cancelAnimationFrame(typingSyncRafRef.current);
      typingSyncRafRef.current = null;
    }

    // Coalesce page overflow measurement into requestAnimationFrame (throttled ~240ms during rapid bursts, immediate next-frame on Enter/IME commit)
    if (!isWebMode && activeEl && !isComposingRef.current) {
      const now = typeof performance !== 'undefined' ? performance.now() : Date.now();
      if ((checkOverflowSoon || now - lastOverflowCheckAtRef.current >= 240) && overflowCheckRafRef.current === null) {
        overflowCheckRafRef.current = requestAnimationFrame(() => {
          overflowCheckRafRef.current = null;
          lastOverflowCheckAtRef.current = typeof performance !== 'undefined' ? performance.now() : Date.now();
          if (isComposingRef.current || isUpdatingFromState.current) return;
          const checkEl = pageRefs.current[targetIdx] || (targetIdx === 0 ? editorRef.current : null);
          if (!checkEl) return;
          const currentH = measureUnscaledContentHeightPx(checkEl);
          const maxAllowedH = getUsablePageContentHeightPx(paperMetrics);
          if (currentH > maxAllowedH + 1) {
            if (typingSyncTimerRef.current) {
              clearTimeout(typingSyncTimerRef.current);
              typingSyncTimerRef.current = null;
            }
            if (typingSyncRafRef.current !== null) {
              cancelAnimationFrame(typingSyncRafRef.current);
              typingSyncRafRef.current = null;
            }
            pendingTypingPageIdxRef.current = undefined;
            syncLinkedDocumentFlow(activePageIndex, true);
          }
        });
      }
    }

    pendingTypingPageIdxRef.current = activePageIndex;
    if (typingSyncTimerRef.current) {
      clearTimeout(typingSyncTimerRef.current);
    }
    const scheduleTypingFlush = () => {
      typingSyncTimerRef.current = setTimeout(() => {
        if (isComposingRef.current) {
          scheduleTypingFlush();
          return;
        }
        typingSyncTimerRef.current = null;
        if (typingSyncRafRef.current !== null) {
          cancelAnimationFrame(typingSyncRafRef.current);
        }
        typingSyncRafRef.current = requestAnimationFrame(() => {
          typingSyncRafRef.current = null;
          const idx = pendingTypingPageIdxRef.current;
          pendingTypingPageIdxRef.current = undefined;
          syncLinkedDocumentFlow(idx, false);
        });
      }, 360);
    };
    scheduleTypingFlush();
  }, [editorRef, isWebMode, measureUnscaledContentHeightPx, paperMetrics, syncLinkedDocumentFlow]);

  const alignCaretToViewportCenter = useCallback((isImmediate = false) => {
    const now = typeof performance !== 'undefined' ? performance.now() : Date.now();
    if (!isImmediate && now - lastAlignCaretAtRef.current < 90) {
      return;
    }
    lastAlignCaretAtRef.current = now;

    if (alignCaretRafRef.current !== null) {
      cancelAnimationFrame(alignCaretRafRef.current);
    }
    alignCaretRafRef.current = requestAnimationFrame(() => {
      alignCaretRafRef.current = null;
      try {
        const sel = window.getSelection();
        if (!sel || sel.rangeCount === 0) return;
        const range = sel.getRangeAt(0);
        const container = (workspaceRef.current || document.getElementById('editor-main-container')) as HTMLElement | null;
        if (!container) return;

        const clientRects = range.getClientRects();
        let rect: DOMRect | null = clientRects.length > 0 ? clientRects[0] : range.getBoundingClientRect();

        if (!rect || (rect.top === 0 && rect.height === 0)) {
          const fallbackEl = range.startContainer.nodeType === Node.ELEMENT_NODE
            ? (range.startContainer as HTMLElement)
            : range.startContainer.parentElement;
          const innerBr = fallbackEl?.querySelector('br');
          if (innerBr) {
            rect = innerBr.getBoundingClientRect();
          }
          if (!rect || (rect.top === 0 && rect.height === 0)) {
            rect = fallbackEl ? fallbackEl.getBoundingClientRect() : null;
          }
        }

        if (rect && (rect.top !== 0 || rect.height > 0)) {
          const containerRect = container.getBoundingClientRect();
          const stripEl = document.querySelector('[data-virtual-keyboard-strip="true"]') as HTMLElement | null;
          const statusEl = document.getElementById('unified-status-bar');
          const vvBottom = window.visualViewport
            ? window.visualViewport.offsetTop + window.visualViewport.height
            : window.innerHeight;
          const guardBottomEl = stripEl || statusEl;
          const barTop = guardBottomEl ? guardBottomEl.getBoundingClientRect().top : vvBottom;
          const safeTop = Math.max(containerRect.top + 28, 56);
          const safeBottom = Math.min(containerRect.bottom - 24, barTop - 14, vvBottom - 14);

          if (rect.top < safeTop || rect.bottom > safeBottom) {
            const targetBandCenter = safeTop + Math.max(40, (safeBottom - safeTop) * 0.45);
            const caretY = (rect.top + rect.bottom) / 2;
            const deltaY = caretY - targetBandCenter;
            if (Math.abs(deltaY) > 16) {
              container.scrollBy({
                top: deltaY,
                behavior: 'auto',
              });
            }
          }
        }
      } catch {}
    });
  }, []);

  const insertPastedNodesAtSelection = useCallback((nodes: Node[], hasBlocks: boolean, pageIdx: number) => {
    if (nodes.length === 0) return;

    if (typingSyncTimerRef.current) {
      clearTimeout(typingSyncTimerRef.current);
      typingSyncTimerRef.current = null;
      pendingTypingPageIdxRef.current = undefined;
    }

    let resolvedPageIdx = pageIdx;
    if (isAllPagesSelected) {
      handleDeselectAll();
      resolvedPageIdx = 0;
      pageRefs.current.forEach((el, idx) => {
        if (el) el.innerHTML = idx === 0 ? '<p><br></p>' : '';
      });
      if (editorRef.current) {
        editorRef.current.innerHTML = '<p><br></p>';
      }
    }

    const targetPage =
      pageRefs.current[resolvedPageIdx] ||
      (resolvedPageIdx === 0 ? editorRef.current : null) ||
      (document.querySelector('[data-word-target="body"]:focus') as HTMLElement | null) ||
      editorRef.current;
    if (!targetPage) return;

    const flowRoot = ensureEditableBodyHasParagraph(targetPage);
    const sel = window.getSelection();
    if (!sel) return;

    let range: Range;
    if (sel.rangeCount > 0 && targetPage.contains(sel.getRangeAt(0).startContainer)) {
      range = sel.getRangeAt(0).cloneRange();
    } else if (
      savedSelectionRef.current &&
      document.contains(savedSelectionRef.current.startContainer) &&
      targetPage.contains(savedSelectionRef.current.startContainer)
    ) {
      range = savedSelectionRef.current.cloneRange();
    } else {
      const lastChild = flowRoot.lastElementChild || flowRoot;
      range = document.createRange();
      range.selectNodeContents(lastChild);
      range.collapse(false);
    }

    targetPage.focus({ preventScroll: true });
    try {
      sel.removeAllRanges();
      sel.addRange(range);
      savedSelectionRef.current = range.cloneRange();
    } catch {}

    range.deleteContents();

    const blockTags = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'TABLE', 'BLOCKQUOTE', 'PRE', 'HR']);
    let anchorEl: HTMLElement | null =
      range.startContainer.nodeType === Node.ELEMENT_NODE
        ? (range.startContainer as HTMLElement)
        : range.startContainer.parentElement;
    const currentBlock = anchorEl?.closest('p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote, pre, div') as HTMLElement | null;
    const isEditableBlock = Boolean(
      currentBlock &&
      currentBlock !== targetPage &&
      currentBlock !== flowRoot &&
      !currentBlock.hasAttribute('data-doc-editor') &&
      !isFlowWrapperClass(currentBlock)
    );

    const removeEmptyPlaceholderBrs = (blk: HTMLElement) => {
      if (!blk.textContent?.trim() && !blk.querySelector('img, table, svg, [data-word-shape], .word-shape-wrapper')) {
        blk.querySelectorAll('br').forEach((br) => br.remove());
      }
    };

    let lastInserted: Node = nodes[nodes.length - 1];
    let caretAnchorNode: Node | null = null;
    let caretAnchorOffset: number | null = null;

    if (hasBlocks && isEditableBlock && currentBlock && currentBlock.parentNode) {
      const isCurrentEmpty = !currentBlock.textContent?.trim() && !currentBlock.querySelector('img, table, svg, [data-word-shape], .word-shape-wrapper');
      if (isCurrentEmpty) {
        const parent = currentBlock.parentNode;
        const refNext = currentBlock.nextSibling;
        currentBlock.remove();
        for (const n of nodes) {
          parent.insertBefore(n, refNext);
        }
      } else if (currentBlock.tagName === 'LI') {
        const parentList = currentBlock.parentElement;
        const afterRange = range.cloneRange();
        afterRange.selectNodeContents(currentBlock);
        afterRange.setStart(range.endContainer, range.endOffset);
        const tailFrag = afterRange.extractContents();
        const insertPointParent = parentList?.parentNode || currentBlock.parentNode;
        const refAfterList = parentList ? parentList.nextSibling : currentBlock.nextSibling;
        for (const n of nodes) {
          if (n.nodeType === Node.ELEMENT_NODE && !blockTags.has((n as HTMLElement).tagName)) {
            const p = document.createElement('p');
            p.setAttribute('dir', 'auto');
            p.appendChild(n);
            insertPointParent.insertBefore(p, refAfterList);
            lastInserted = p;
          } else {
            insertPointParent.insertBefore(n, refAfterList);
          }
        }
        if (tailFrag.textContent?.trim()) {
          const tailP = document.createElement('p');
          tailP.setAttribute('dir', 'auto');
          tailP.appendChild(tailFrag);
          insertPointParent.insertBefore(tailP, refAfterList);
        }
      } else {
        const afterRange = range.cloneRange();
        afterRange.selectNodeContents(currentBlock);
        afterRange.setStart(range.endContainer, range.endOffset);
        const tailFrag = afterRange.extractContents();
        const hasTailText = Boolean(tailFrag.textContent?.trim() || tailFrag.querySelector('img, table, svg, [data-word-shape], .word-shape-wrapper'));
        removeEmptyPlaceholderBrs(currentBlock);

        const firstNode = nodes[0];
        let startIdx = 0;
        const firstIsShape =
          firstNode.nodeType === Node.ELEMENT_NODE &&
          ((firstNode as HTMLElement).hasAttribute('data-word-shape') ||
            (firstNode as HTMLElement).classList.contains('word-shape-wrapper'));
        if (firstNode.nodeType === Node.TEXT_NODE) {
          const fragRange = document.createRange();
          fragRange.selectNodeContents(currentBlock);
          fragRange.collapse(false);
          fragRange.insertNode(firstNode);
          lastInserted = firstNode;
          startIdx = 1;
        } else if (
          firstNode.nodeType === Node.ELEMENT_NODE &&
          !firstIsShape &&
          ['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6'].includes((firstNode as HTMLElement).tagName)
        ) {
          while (firstNode.firstChild) {
            const moved = firstNode.firstChild;
            currentBlock.appendChild(moved);
            if (nodes.length === 1) lastInserted = moved;
          }
          startIdx = 1;
          if (nodes.length === 1 && !currentBlock.firstChild) {
            lastInserted = currentBlock;
          } else if (nodes.length > 1) {
            lastInserted = nodes[nodes.length - 1];
          }
        }

        const parent = currentBlock.parentNode;
        const refNext = currentBlock.nextSibling;
        for (let k = startIdx; k < nodes.length; k++) {
          const n = nodes[k];
          if (n.nodeType === Node.TEXT_NODE) {
            const p = document.createElement('p');
            p.setAttribute('dir', 'auto');
            p.appendChild(n);
            parent.insertBefore(p, refNext);
            lastInserted = p;
          } else {
            parent.insertBefore(n, refNext);
            lastInserted = n;
          }
        }

        // Capture caret position right after pasted content BEFORE appending trailing text
        if (lastInserted.nodeType === Node.TEXT_NODE) {
          caretAnchorNode = lastInserted;
          caretAnchorOffset = (lastInserted as Text).nodeValue?.length || 0;
        } else {
          const walker = document.createTreeWalker(lastInserted, NodeFilter.SHOW_TEXT, null);
          let deepest: Text | null = null;
          let t: Text | null;
          while ((t = walker.nextNode() as Text | null)) {
            if ((t.nodeValue || '').length > 0) deepest = t;
          }
          if (deepest) {
            caretAnchorNode = deepest;
            caretAnchorOffset = deepest.nodeValue?.length || 0;
          }
        }

        if (hasTailText) {
          const lastIsShape =
            lastInserted.nodeType === Node.ELEMENT_NODE &&
            ((lastInserted as HTMLElement).hasAttribute('data-word-shape') ||
              (lastInserted as HTMLElement).classList.contains('word-shape-wrapper'));
          if (
            lastInserted.nodeType === Node.ELEMENT_NODE &&
            !lastIsShape &&
            ['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6'].includes((lastInserted as HTMLElement).tagName)
          ) {
            lastInserted.appendChild(tailFrag);
          } else if (nodes.length === 1 && lastInserted.parentNode === currentBlock) {
            currentBlock.appendChild(tailFrag);
          } else {
            const tailP = document.createElement('p');
            tailP.setAttribute('dir', 'auto');
            tailP.appendChild(tailFrag);
            parent.insertBefore(tailP, refNext);
          }
        }
      }
    } else if (!hasBlocks && isEditableBlock && currentBlock) {
      removeEmptyPlaceholderBrs(currentBlock);
      const frag = document.createDocumentFragment();
      for (const n of nodes) {
        frag.appendChild(n);
      }
      range.insertNode(frag);
    } else {
      // Cursor was directly on page container / flowRoot: keep all pasted content inside structured editable <p> blocks
      let activeInlinePara: HTMLParagraphElement | null = null;
      const insertedTopNodes: Node[] = [];
      for (const n of nodes) {
        const isBlockEl = n.nodeType === Node.ELEMENT_NODE && blockTags.has((n as HTMLElement).tagName);
        if (isBlockEl) {
          activeInlinePara = null;
          flowRoot.appendChild(n);
          insertedTopNodes.push(n);
        } else {
          if (!activeInlinePara) {
            activeInlinePara = document.createElement('p');
            activeInlinePara.setAttribute('dir', 'auto');
            flowRoot.appendChild(activeInlinePara);
            insertedTopNodes.push(activeInlinePara);
          }
          activeInlinePara.appendChild(n);
        }
      }
      if (insertedTopNodes.length > 0) {
        lastInserted = insertedTopNodes[insertedTopNodes.length - 1];
      }
    }

    // Ensure non-paragraph trailing blocks (table/list/hr/shape) always have a trailing editable paragraph below
    if (
      lastInserted.nodeType === Node.ELEMENT_NODE &&
      (['TABLE', 'UL', 'OL', 'HR'].includes((lastInserted as HTMLElement).tagName) ||
        (lastInserted as HTMLElement).hasAttribute('data-word-shape') ||
        (lastInserted as HTMLElement).classList.contains('word-shape-wrapper')) &&
      lastInserted.parentNode &&
      !lastInserted.nextSibling
    ) {
      const trailingP = document.createElement('p');
      trailingP.setAttribute('dir', 'auto');
      trailingP.innerHTML = '<br>';
      lastInserted.parentNode.appendChild(trailingP);
    }

    try {
      const nextRange = document.createRange();
      if (caretAnchorNode && document.contains(caretAnchorNode) && caretAnchorOffset !== null) {
        nextRange.setStart(caretAnchorNode, Math.min(caretAnchorOffset, (caretAnchorNode as Text).nodeValue?.length || 0));
        nextRange.collapse(true);
      } else if (lastInserted.nodeType === Node.TEXT_NODE && document.contains(lastInserted)) {
        nextRange.setStart(lastInserted, (lastInserted as Text).nodeValue?.length || 0);
        nextRange.collapse(true);
      } else if (document.contains(lastInserted)) {
        const walker = document.createTreeWalker(lastInserted, NodeFilter.SHOW_TEXT, null);
        let deepestText: Text | null = null;
        let t: Text | null;
        while ((t = walker.nextNode() as Text | null)) {
          if ((t.nodeValue || '').length > 0) deepestText = t;
        }
        if (deepestText) {
          nextRange.setStart(deepestText, deepestText.nodeValue?.length || 0);
          nextRange.collapse(true);
        } else {
          nextRange.selectNodeContents(lastInserted);
          nextRange.collapse(false);
        }
      }
      sel.removeAllRanges();
      sel.addRange(nextRange);
      savedSelectionRef.current = nextRange.cloneRange();
    } catch {}

    cleanedPageCacheRef.current.delete(resolvedPageIdx);
    lastInputTypeRef.current = 'insertFromPaste';
    suppressInputAfterPasteUntilRef.current = Date.now() + 220;
    syncLinkedDocumentFlow(resolvedPageIdx, true);
    alignCaretToViewportCenter(false);
  }, [editorRef, docState.lineSpacing, isAllPagesSelected, handleDeselectAll, ensureEditableBodyHasParagraph, syncLinkedDocumentFlow, alignCaretToViewportCenter]);

  const runDeduplicatedPaste = useCallback((htmlData: string, textData: string, pageIdx: number): boolean => {
    const now = Date.now();
    if (lastPasteGuardRef.current.handling) {
      return false;
    }

    const cleanSigText = (textData || '').replace(/\r\n?/g, '\n').trim();
    const cleanSigHtml = (htmlData || '').trim();
    const signature = `${cleanSigText.slice(0, 300)}|${cleanSigText.length}|${cleanSigHtml.length}`;

    if (
      signature !== '|0|0' &&
      lastPasteGuardRef.current.signature === signature &&
      now - lastPasteGuardRef.current.at < 260
    ) {
      return false;
    }

    lastPasteGuardRef.current = { signature, at: now, handling: true };
    try {
      const { nodes, hasBlocks } = sanitizeAndFormatPastedNodes(htmlData, textData);
      if (nodes.length > 0) {
        insertPastedNodesAtSelection(nodes, hasBlocks, pageIdx);
        return true;
      }
      return false;
    } finally {
      lastPasteGuardRef.current = {
        signature,
        at: Date.now(),
        handling: false,
      };
    }
  }, [sanitizeAndFormatPastedNodes, insertPastedNodesAtSelection]);

  const handlePasteClipboard = async () => {
    const activeNode = document.activeElement as HTMLElement | null;
    const savedAnchor = savedSelectionRef.current?.startContainer;
    const savedAnchorEl = savedAnchor
      ? (savedAnchor.nodeType === Node.ELEMENT_NODE ? (savedAnchor as HTMLElement) : savedAnchor.parentElement)
      : null;
    const pageEl =
      (activeNode?.closest('[data-page-index]') as HTMLElement | null) ||
      (savedAnchorEl?.closest('[data-page-index]') as HTMLElement | null);
    const pageIdxAttr = pageEl?.getAttribute('data-page-index');
    const resolvedPageIdx = pageIdxAttr !== null && pageIdxAttr !== undefined ? Math.max(0, parseInt(pageIdxAttr, 10) || 0) : activeFocusedPageIdx;

    let htmlText = '';
    let plainText = '';
    try {
      if (navigator.clipboard?.read) {
        const clipboardItems = await navigator.clipboard.read();
        for (const item of clipboardItems) {
          if (!htmlText && item.types.includes('text/html')) {
            const blob = await item.getType('text/html');
            htmlText = await blob.text();
          }
          if (!plainText && item.types.includes('text/plain')) {
            const blob = await item.getType('text/plain');
            plainText = await blob.text();
          }
        }
      } else if (navigator.clipboard?.readText) {
        plainText = await navigator.clipboard.readText();
      }
    } catch {
      try {
        if (navigator.clipboard?.readText) {
          plainText = await navigator.clipboard.readText();
        }
      } catch {}
    }

    if (htmlText || plainText) {
      runDeduplicatedPaste(htmlText, plainText, resolvedPageIdx);
      return;
    }

    const beforePasteAt = lastPasteGuardRef.current.at;
    let execOk = false;
    try {
      execOk = document.execCommand('paste');
    } catch {
      execOk = false;
    }
    const handledByPasteEvent = lastPasteGuardRef.current.at > beforePasteAt;
    if (execOk) {
      if (!handledByPasteEvent) {
        handleInput(resolvedPageIdx, true);
      }
      return;
    }

    try {
      const internalHtml = localStorage.getItem('word_internal_clipboard_html') || '';
      const internalText = localStorage.getItem('word_internal_clipboard') || '';
      if (internalHtml || internalText) {
        runDeduplicatedPaste(internalHtml, internalText, resolvedPageIdx);
      }
    } catch {}
  };

  const handlePasteEvent = (e: React.ClipboardEvent<HTMLDivElement>, pageIdx: number) => {
    e.preventDefault();
    e.stopPropagation();
    const clipboardData = e.clipboardData;
    if (!clipboardData) return;

    const htmlData = clipboardData.getData('text/html');
    const textData = clipboardData.getData('text/plain');
    runDeduplicatedPaste(htmlData, textData, pageIdx);
  };

  // Caret centering is triggered directly by React input/keyup/focus handlers without attaching hundreds of duplicate DOM listeners.

  const getActiveCaretRect = useCallback((): DOMRect | null => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return null;
    try {
      const range = sel.getRangeAt(0).cloneRange();
      const directRect = range.getBoundingClientRect();
      if (directRect && (directRect.height > 0 || directRect.top !== 0)) {
        return directRect;
      }
      const probe = document.createElement('span');
      probe.innerHTML = '&#8203;';
      range.collapse(true);
      range.insertNode(probe);
      const rect = probe.getBoundingClientRect();
      probe.parentNode?.removeChild(probe);
      return rect;
    } catch {
      return null;
    }
  }, []);

  const isCaretOnFirstVisualLine = useCallback((pageEl: HTMLElement): boolean => {
    if (isCaretAtAbsolutePageStart(pageEl)) return true;
    const caretRect = getActiveCaretRect();
    if (!caretRect) return false;
    try {
      const walker = document.createTreeWalker(pageEl, NodeFilter.SHOW_TEXT, null);
      let firstText: Text | null = null;
      while ((firstText = walker.nextNode() as Text | null)) {
        if ((firstText.nodeValue || '').trim().length > 0) break;
      }
      if (!firstText) return true;
      const r = document.createRange();
      r.setStart(firstText, 0);
      r.setEnd(firstText, 1);
      const firstRect = r.getBoundingClientRect();
      const lineH = paperMetrics.capacity.lineHeightPx || 22;
      return caretRect.top <= firstRect.top + lineH * 0.65;
    } catch {
      return false;
    }
  }, [getActiveCaretRect, isCaretAtAbsolutePageStart, paperMetrics.capacity.lineHeightPx]);

  const isCaretOnLastVisualLine = useCallback((pageEl: HTMLElement): boolean => {
    if (isCaretAtAbsolutePageEnd(pageEl)) return true;
    const caretRect = getActiveCaretRect();
    if (!caretRect) return false;
    try {
      const walker = document.createTreeWalker(pageEl, NodeFilter.SHOW_TEXT, null);
      let node: Text | null;
      let lastText: Text | null = null;
      while ((node = walker.nextNode() as Text | null)) {
        if ((node.nodeValue || '').trim().length > 0) lastText = node;
      }
      if (!lastText) return true;
      const len = lastText.nodeValue?.length || 1;
      const r = document.createRange();
      r.setStart(lastText, Math.max(0, len - 1));
      r.setEnd(lastText, len);
      const lastRect = r.getBoundingClientRect();
      const lineH = paperMetrics.capacity.lineHeightPx || 22;
      return caretRect.bottom >= lastRect.bottom - lineH * 0.65;
    } catch {
      return false;
    }
  }, [getActiveCaretRect, isCaretAtAbsolutePageEnd, paperMetrics.capacity.lineHeightPx]);

  const performSmartEnterSplit = useCallback((pageIdx: number, isShiftEnter: boolean): boolean => {
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) return false;
    const range = selection.getRangeAt(0);

    let parentElement = range.commonAncestorContainer as HTMLElement;
    if (parentElement.nodeType === Node.TEXT_NODE) {
      parentElement = parentElement.parentElement!;
    }
    if (!parentElement) return false;
    if (parentElement.closest('[data-word-shape="true"], .word-shape-wrapper')) return false;

    const activeLi = parentElement.closest('li');
    const defaultDocDir: 'rtl' | 'ltr' = docState.direction === 'ltr' ? 'ltr' : 'rtl';

    if (activeLi && !isShiftEnter) {
      if (activeLi.textContent?.trim() === '' || activeLi.innerHTML === '<br>') {
        const parentList = activeLi.parentElement;
        activeLi.remove();

        const p = document.createElement('p');
        p.setAttribute('dir', defaultDocDir);
        p.style.direction = defaultDocDir;
        p.style.textAlign = defaultDocDir === 'rtl' ? 'right' : 'left';
        p.setAttribute('data-enter-line', '1');
        p.innerHTML = '<br>';

        if (parentList) {
          parentList.parentNode?.insertBefore(p, parentList.nextSibling);
          if (parentList.children.length === 0) parentList.remove();
        } else {
          range.insertNode(p);
        }

        placeCaretAtLogicalOffset(p, 0, selection);
      } else {
        const parentList = activeLi.closest('ol, ul') as HTMLElement | null;
        const itemDir: 'rtl' | 'ltr' =
          (parentList?.getAttribute('data-explicit-dir') || parentList?.getAttribute('dir') || activeLi.getAttribute('dir') || defaultDocDir).toLowerCase() === 'ltr'
            ? 'ltr'
            : 'rtl';
        const newLi = document.createElement('li');
        newLi.setAttribute('dir', itemDir);
        newLi.style.direction = itemDir;
        newLi.style.unicodeBidi = 'isolate';
        newLi.style.listStylePosition = 'outside';
        newLi.style.textAlign = activeLi.style.textAlign || (itemDir === 'rtl' ? 'right' : 'left');
        newLi.innerHTML = '<br>';

        const itemFlowId = activeLi.getAttribute('data-flow-item-id');
        const itemFlowPart = activeLi.getAttribute('data-flow-part');
        if (itemFlowId) {
          newLi.setAttribute('data-flow-item-id', itemFlowId);
          if (itemFlowPart) newLi.setAttribute('data-flow-part', itemFlowPart);
          activeLi.removeAttribute('data-flow-item-id');
          activeLi.removeAttribute('data-flow-part');
        }

        range.deleteContents();
        const rangeAfter = range.cloneRange();
        rangeAfter.selectNodeContents(activeLi);
        rangeAfter.setStart(range.endContainer, range.endOffset);
        const frag = rangeAfter.extractContents();
        const tmp = document.createElement('div');
        tmp.appendChild(frag);
        const hasNewLiContent = Boolean(tmp.textContent?.trim() || tmp.querySelector('img, table'));
        if (hasNewLiContent || tmp.querySelector('br')) {
          newLi.innerHTML = '';
          while (tmp.firstChild) newLi.appendChild(tmp.firstChild);
        }
        if (!hasNewLiContent) {
          newLi.setAttribute('data-enter-line', '1');
        }
        if (!activeLi.textContent?.trim() && !activeLi.querySelector('img, table, br')) {
          activeLi.innerHTML = '<br>';
          activeLi.setAttribute('data-enter-line', '1');
        }

        activeLi.insertAdjacentElement('afterend', newLi);
        placeCaretAtLogicalOffset(newLi, 0, selection);
      }

      lastInputTypeRef.current = 'insertParagraph';
      saveExactRange();
      handleInput(pageIdx, false, true);
      requestAnimationFrame(() => alignCaretToViewportCenter(false));
      return true;
    }

    if (isShiftEnter) {
      const br = document.createElement('br');
      range.deleteContents();
      range.insertNode(br);
      // At the end of a block, browsers require a trailing sentinel <br> for the new line to become visually selectable
      const parentBlock =
        br.parentElement?.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, pre, td, th, div') || br.parentElement;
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
      selection.removeAllRanges();
      selection.addRange(range);
    } else {
      const activeCell = parentElement.closest('td, th') as HTMLTableCellElement | null;
      const listDetectBlock = parentElement.closest('p, h1, h2, h3, h4, h5, h6');
      const textContent = listDetectBlock?.textContent || '';

      const bulletMarker = textContent.match(/^[\*\-]\s/);
      const numberMarker = textContent.match(/^[\d\u0660-\u0669]+[\.\-\)]\s/);
      const arabicMarker = textContent.match(/^[أ-ي][\.\-]\s/);

      if (listDetectBlock && !activeCell && (bulletMarker || numberMarker || arabicMarker)) {
        const isOrdered = !!(numberMarker || arabicMarker);
        const listType = isOrdered ? 'ol' : 'ul';
        const markerStr = bulletMarker?.[0] || numberMarker?.[0] || arabicMarker?.[0] || '';

        const list = document.createElement(listType);
        if (arabicMarker) list.setAttribute('type', 'a');

        const li = document.createElement('li');
        li.innerHTML = textContent.replace(markerStr, '').trim() || '<br>';

        list.appendChild(li);
        listDetectBlock.parentNode?.replaceChild(list, listDetectBlock);

        const nextLi = document.createElement('li');
        nextLi.setAttribute('data-enter-line', '1');
        nextLi.innerHTML = '<br>';
        list.appendChild(nextLi);

        normalizeEditorListsDirection(list, defaultDocDir, { forceDir: true });
        placeCaretAtLogicalOffset(nextLi, 0, selection);
      } else {
        const rawBlock = parentElement.closest('p, h1, h2, h3, h4, h5, h6, blockquote, pre, div');
        const currentBlock =
          activeCell && rawBlock && !activeCell.contains(rawBlock)
            ? null
            : rawBlock;
        const canSplitBlock =
          currentBlock &&
          !currentBlock.hasAttribute('data-doc-editor') &&
          !currentBlock.hasAttribute('data-newspaper-columns') &&
          !isFlowWrapperClass(currentBlock) &&
          ['P', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE', 'PRE', 'DIV'].includes(currentBlock.tagName);

        const p = document.createElement('p');
        const currentBlockDir = currentBlock?.getAttribute('dir');
        const resolvedBlockDir = currentBlockDir && currentBlockDir !== 'auto' ? currentBlockDir : defaultDocDir;
        p.setAttribute('dir', resolvedBlockDir);
        p.style.direction = resolvedBlockDir;
        const blockHadAutoKashida =
          currentBlock instanceof HTMLElement &&
          (currentBlock.getAttribute('data-kashida-auto') === 'true' ||
            currentBlock.getAttribute('data-canva-kashida') === 'true' ||
            currentBlock.hasAttribute('data-kashida'));
        if (currentBlock instanceof HTMLElement) {
          if (currentBlock.style?.textAlign) p.style.textAlign = currentBlock.style.textAlign;
          if (currentBlock.tagName === 'P') {
            if (currentBlock.style?.lineHeight) p.style.lineHeight = currentBlock.style.lineHeight;
            if (currentBlock.style?.fontFamily) p.style.fontFamily = currentBlock.style.fontFamily;
            if (currentBlock.style?.fontSize) p.style.fontSize = currentBlock.style.fontSize;
          }
        }
        p.innerHTML = '<br>';

        let shouldRecalcSplitKashida = false;
        if (canSplitBlock && currentBlock) {
          const flowId = currentBlock.getAttribute('data-flow-id');
          const flowPart = currentBlock.getAttribute('data-flow-part');

          range.deleteContents();
          const rangeAfter = range.cloneRange();
          rangeAfter.selectNodeContents(currentBlock);
          rangeAfter.setStart(range.endContainer, range.endOffset);
          const frag = rangeAfter.extractContents();
          const tmp = document.createElement('div');
          tmp.appendChild(frag);
          const hasExtractedContent = Boolean((tmp.textContent || '').length > 0 || tmp.querySelector('img, table, svg, [data-word-shape]'));
          if (hasExtractedContent || tmp.querySelector('br')) {
            p.innerHTML = '';
            while (tmp.firstChild) p.appendChild(tmp.firstChild);
            if (!(p.textContent || '').length && !p.querySelector('img, table, br, svg, [data-word-shape]')) {
              p.innerHTML = '<br>';
            }
          }
          if (!hasExtractedContent) {
            p.setAttribute('data-enter-line', '1');
            // عزل الفقرة الجديدة الفارغة عن كشيدة الفقرة السابقة ومنع تمددها التلقائي
            if (blockHadAutoKashida && currentBlock instanceof HTMLElement) {
              const prevAlign = currentBlock.getAttribute('data-prev-align') || (resolvedBlockDir === 'ltr' ? 'left' : 'right');
              p.style.textAlign = prevAlign;
              p.style.display = 'block';
              p.style.clear = 'both';
              p.style.unicodeBidi = 'isolate';
              p.setAttribute('data-kashida-isolated', 'true');
            }
          } else if (blockHadAutoKashida && currentBlock instanceof HTMLElement) {
            // عند تقسيم فقرة مفعّل عليها الكشيدة في المنتصف: عزل كلا الفقرتين وإعادة حساب الكشيدة التكيفية
            const prevKashidaLevel = currentBlock.getAttribute('data-kashida') || 'medium';
            const prevAlignAttr = currentBlock.getAttribute('data-prev-align');
            currentBlock.style.display = 'block';
            currentBlock.style.clear = 'both';
            currentBlock.style.unicodeBidi = 'isolate';
            currentBlock.setAttribute('data-kashida-isolated', 'true');
            p.style.display = 'block';
            p.style.clear = 'both';
            p.style.unicodeBidi = 'isolate';
            p.setAttribute('data-kashida-isolated', 'true');
            p.setAttribute('data-kashida', prevKashidaLevel);
            p.setAttribute('data-kashida-auto', 'true');
            if (prevAlignAttr) p.setAttribute('data-prev-align', prevAlignAttr);
            shouldRecalcSplitKashida = true;
          }
          if (!(currentBlock.textContent || '').length && !currentBlock.querySelector('img, table, br, svg, [data-word-shape]')) {
            currentBlock.innerHTML = '<br>';
            if (currentBlock.tagName === 'P' || currentBlock.tagName === 'LI') {
              currentBlock.setAttribute('data-enter-line', '1');
            }
          }
          if (flowId) {
            currentBlock.removeAttribute('data-flow-id');
            currentBlock.removeAttribute('data-flow-part');
            if (hasExtractedContent) {
              p.setAttribute('data-flow-id', flowId);
              if (flowPart) p.setAttribute('data-flow-part', flowPart);
            } else {
              const nextPageEl = pageRefs.current[pageIdx + 1];
              if (nextPageEl) {
                nextPageEl.querySelectorAll<HTMLElement>(`[data-flow-id="${flowId}"]`).forEach((n) => {
                  n.removeAttribute('data-flow-id');
                  n.removeAttribute('data-flow-part');
                });
              }
            }
          }
          currentBlock.parentNode?.insertBefore(p, currentBlock.nextSibling);
          placeCaretAtLogicalOffset(p, 0, selection);
        } else if (activeCell) {
          // Inside a table cell without paragraph wrappers: split inline content safely with a clean <br> line break
          const br = document.createElement('br');
          range.deleteContents();
          range.insertNode(br);
          const afterCellRange = document.createRange();
          afterCellRange.setStartAfter(br);
          afterCellRange.setEnd(activeCell, activeCell.childNodes.length);
          const afterCellFrag = afterCellRange.cloneContents();
          const afterCellTmp = document.createElement('div');
          afterCellTmp.appendChild(afterCellFrag);
          if (!(afterCellTmp.textContent || '').length && !afterCellTmp.querySelector('br, img, table')) {
            const trailingBr = document.createElement('br');
            br.parentNode?.insertBefore(trailingBr, br.nextSibling);
          }
          range.setStartAfter(br);
          range.collapse(true);
          selection.removeAllRanges();
          selection.addRange(range);
        } else {
          p.setAttribute('data-enter-line', '1');
          range.deleteContents();
          range.insertNode(p);
          placeCaretAtLogicalOffset(p, 0, selection);
        }

        if (shouldRecalcSplitKashida) {
          requestAnimationFrame(() => {
            recalculateActiveKashidaBlocks();
          });
        }
      }
    }

    lastInputTypeRef.current = 'insertParagraph';
    saveExactRange();
    handleInput(pageIdx, false, true);
    requestAnimationFrame(() => {
      alignCaretToViewportCenter(false);
    });
    return true;
  }, [alignCaretToViewportCenter, handleInput, placeCaretAtLogicalOffset, saveExactRange]);

  const performIntraPageBackspace = useCallback((pageIdx: number): boolean => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !sel.isCollapsed) return false;
    const pageEl = pageRefs.current[pageIdx] || (pageIdx === 0 ? editorRef.current : null);
    if (!pageEl) return false;

    const range = sel.getRangeAt(0);
    const startEl =
      range.startContainer.nodeType === Node.ELEMENT_NODE
        ? (range.startContainer as HTMLElement)
        : range.startContainer.parentElement;
    if (!startEl) return false;
    if (startEl.closest('[data-word-shape="true"], .word-shape-wrapper')) return false;

    const currentBlock = startEl.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, pre') as HTMLElement | null;
    if (!currentBlock || !pageEl.contains(currentBlock)) return false;

    // Only intercept when caret is at logical offset 0 of the current block
    const offsetInCurrent = measureLogicalLengthBefore(currentBlock, range.startContainer, range.startOffset);
    if (offsetInCurrent > 0) {
      // Allow single-empty-line deletion even if caret sits after placeholder <br>
      const isEmptyBlock = !(currentBlock.textContent || '').length && !currentBlock.querySelector('img, table, hr, svg, [data-word-shape]');
      if (!isEmptyBlock) return false;
    }

    const root = unwrapPageFlowContainer(pageEl);
    if (currentBlock.tagName === 'LI') {
      const prevLi = currentBlock.previousElementSibling as HTMLElement | null;
      const parentList = currentBlock.parentElement;
      if (!prevLi) {
        // First item of a list: convert cleanly to editable <p> if previous sibling exists or list is intra-page
        if (!parentList || parentList === root) return false;
        const p = document.createElement('p');
        p.setAttribute('dir', 'auto');
        while (currentBlock.firstChild) p.appendChild(currentBlock.firstChild);
        if (!(p.textContent || '').length && !p.querySelector('img, table, br')) {
          p.innerHTML = '<br>';
        }
        currentBlock.remove();
        parentList.parentNode?.insertBefore(p, parentList);
        if (parentList.children.length === 0) parentList.remove();
        placeCaretAtLogicalOffset(p, 0, sel);
        saveExactRange();
        pendingIsDeleteOpRef.current = true;
        lastInputTypeRef.current = 'deleteContentBackward';
        syncLinkedDocumentFlow(pageIdx, true);
        requestAnimationFrame(() => alignCaretToViewportCenter(false));
        return true;
      }

      const prevIsEmpty = !(prevLi.textContent || '').length && !prevLi.querySelector('img, table, hr');
      const curIsEmpty = !(currentBlock.textContent || '').length && !currentBlock.querySelector('img, table, hr');
      const seamOffset = prevIsEmpty ? 0 : measureLogicalLengthBefore(prevLi, prevLi, prevLi.childNodes.length);
      if (prevIsEmpty) {
        prevLi.innerHTML = '';
      }
      if (!curIsEmpty) {
        while (currentBlock.firstChild) prevLi.appendChild(currentBlock.firstChild);
        prevLi.normalize();
      } else if (prevIsEmpty) {
        prevLi.innerHTML = '<br>';
      }
      currentBlock.remove();
      prevLi.removeAttribute('data-flow-item-id');
      prevLi.removeAttribute('data-flow-part');
      placeCaretAtLogicalOffset(prevLi, seamOffset, sel);
      saveExactRange();
      pendingIsDeleteOpRef.current = true;
      lastInputTypeRef.current = 'deleteContentBackward';
      syncLinkedDocumentFlow(pageIdx, true);
      requestAnimationFrame(() => alignCaretToViewportCenter(false));
      return true;
    }

    const prevBlock = currentBlock.previousElementSibling as HTMLElement | null;
    if (!prevBlock) return false;
    if (
      prevBlock.tagName === 'TABLE' ||
      prevBlock.tagName === 'HR' ||
      prevBlock.hasAttribute('data-manual') ||
      prevBlock.hasAttribute('data-word-shape') ||
      prevBlock.classList.contains('word-shape-wrapper') ||
      prevBlock.classList.contains('word-image-wrapper')
    ) {
      return false;
    }

    const prevLeaf: HTMLElement =
      (prevBlock.tagName === 'UL' || prevBlock.tagName === 'OL') && prevBlock.lastElementChild
        ? (prevBlock.lastElementChild as HTMLElement)
        : prevBlock;

    const prevIsEmpty = !(prevLeaf.textContent || '').length && !prevLeaf.querySelector('img, table, hr, svg, [data-word-shape]');
    const curIsEmpty = !(currentBlock.textContent || '').length && !currentBlock.querySelector('img, table, hr, svg, [data-word-shape]');

    if (prevIsEmpty) {
      // Remove trailing placeholder <br> inside empty previous line so moved content replaces cleanly
      prevLeaf.querySelectorAll('br').forEach((br) => br.remove());
    } else {
      // Trim a single trailing <br> in prevLeaf if present
      const lastChild = prevLeaf.lastChild;
      if (lastChild && lastChild.nodeType === Node.ELEMENT_NODE && (lastChild as HTMLElement).tagName === 'BR') {
        lastChild.remove();
      }
    }

    const seamOffset = measureLogicalLengthBefore(prevLeaf, prevLeaf, prevLeaf.childNodes.length);

    if (!curIsEmpty) {
      while (currentBlock.firstChild) {
        prevLeaf.appendChild(currentBlock.firstChild);
      }
      prevLeaf.normalize();
    }
    if (!(prevLeaf.textContent || '').length && !prevLeaf.querySelector('img, table, br')) {
      prevLeaf.innerHTML = '<br>';
    }

    currentBlock.remove();
    prevLeaf.removeAttribute('data-flow-id');
    prevLeaf.removeAttribute('data-flow-part');

    placeCaretAtLogicalOffset(prevLeaf, seamOffset, sel);
    saveExactRange();
    pendingIsDeleteOpRef.current = true;
    lastInputTypeRef.current = 'deleteContentBackward';
    handleInput(pageIdx, false, pageIdx < unifiedPages.length - 1);
    requestAnimationFrame(() => {
      alignCaretToViewportCenter(false);
    });
    return true;
  }, [alignCaretToViewportCenter, editorRef, handleInput, measureLogicalLengthBefore, placeCaretAtLogicalOffset, saveExactRange, unifiedPages.length]);

  const performIntraPageForwardDelete = useCallback((pageIdx: number): boolean => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !sel.isCollapsed) return false;
    const pageEl = pageRefs.current[pageIdx] || (pageIdx === 0 ? editorRef.current : null);
    if (!pageEl) return false;

    const range = sel.getRangeAt(0);
    const startEl =
      range.startContainer.nodeType === Node.ELEMENT_NODE
        ? (range.startContainer as HTMLElement)
        : range.startContainer.parentElement;
    if (!startEl) return false;
    if (startEl.closest('[data-word-shape="true"], .word-shape-wrapper')) return false;

    const currentBlock = startEl.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, pre') as HTMLElement | null;
    if (!currentBlock || !pageEl.contains(currentBlock)) return false;

    const totalLen = measureLogicalLengthBefore(currentBlock, currentBlock, currentBlock.childNodes.length);
    const offsetInCurrent = measureLogicalLengthBefore(currentBlock, range.startContainer, range.startOffset);
    const curIsEmpty = !(currentBlock.textContent || '').length && !currentBlock.querySelector('img, table, hr, svg, [data-word-shape]');
    if (!curIsEmpty && offsetInCurrent < totalLen) {
      return false;
    }

    const nextBlock = currentBlock.nextElementSibling as HTMLElement | null;
    if (!nextBlock) return false;
    if (
      nextBlock.tagName === 'TABLE' ||
      nextBlock.tagName === 'HR' ||
      nextBlock.hasAttribute('data-manual') ||
      nextBlock.hasAttribute('data-word-shape') ||
      nextBlock.classList.contains('word-shape-wrapper') ||
      nextBlock.classList.contains('word-image-wrapper')
    ) {
      return false;
    }

    const nextLeaf: HTMLElement =
      (nextBlock.tagName === 'UL' || nextBlock.tagName === 'OL') && nextBlock.firstElementChild
        ? (nextBlock.firstElementChild as HTMLElement)
        : nextBlock;

    if (curIsEmpty) {
      currentBlock.querySelectorAll('br').forEach((br) => br.remove());
    } else {
      const lastChild = currentBlock.lastChild;
      if (lastChild && lastChild.nodeType === Node.ELEMENT_NODE && (lastChild as HTMLElement).tagName === 'BR') {
        lastChild.remove();
      }
    }

    const seamOffset = curIsEmpty ? 0 : measureLogicalLengthBefore(currentBlock, currentBlock, currentBlock.childNodes.length);
    const nextIsEmpty = !(nextLeaf.textContent || '').length && !nextLeaf.querySelector('img, table, hr');
    if (!nextIsEmpty) {
      while (nextLeaf.firstChild) {
        currentBlock.appendChild(nextLeaf.firstChild);
      }
      currentBlock.normalize();
    }
    if (!(currentBlock.textContent || '').length && !currentBlock.querySelector('img, table, br')) {
      currentBlock.innerHTML = '<br>';
    }

    if (nextLeaf !== nextBlock) {
      nextLeaf.remove();
      if (nextBlock.children.length === 0) nextBlock.remove();
    } else {
      nextBlock.remove();
    }
    currentBlock.removeAttribute('data-flow-id');
    currentBlock.removeAttribute('data-flow-part');

    placeCaretAtLogicalOffset(currentBlock, seamOffset, sel);
    saveExactRange();
    pendingIsDeleteOpRef.current = true;
    lastInputTypeRef.current = 'deleteContentForward';
    handleInput(pageIdx, false, pageIdx < unifiedPages.length - 1);
    requestAnimationFrame(() => alignCaretToViewportCenter(false));
    return true;
  }, [alignCaretToViewportCenter, editorRef, handleInput, measureLogicalLengthBefore, placeCaretAtLogicalOffset, saveExactRange, unifiedPages.length]);

  const virtualActionHandlerRef = useRef<
    (pageIdx: number, detail: { action: 'enter' | 'delete' | 'sync'; shift?: boolean; isDelete?: boolean; forceRepaginate?: boolean }) => boolean
  >(() => false);
  virtualActionHandlerRef.current = (pageIdx, detail) => {
    const pageEl = pageRefs.current[pageIdx] || (pageIdx === 0 ? editorRef.current : null);
    if (!pageEl || isReadMode) return false;
    if (detail.action === 'sync') {
      if (typingSyncTimerRef.current) {
        clearTimeout(typingSyncTimerRef.current);
        typingSyncTimerRef.current = null;
      }
      if (typingSyncRafRef.current !== null) {
        cancelAnimationFrame(typingSyncRafRef.current);
        typingSyncRafRef.current = null;
      }
      if (overflowCheckRafRef.current !== null) {
        cancelAnimationFrame(overflowCheckRafRef.current);
        overflowCheckRafRef.current = null;
      }
      pendingTypingPageIdxRef.current = undefined;
      if (detail.isDelete) {
        pendingIsDeleteOpRef.current = true;
      }
      syncLinkedDocumentFlow(pageIdx, Boolean(detail.forceRepaginate));
      return true;
    }
    if (detail.action === 'enter') {
      return performSmartEnterSplit(pageIdx, Boolean(detail.shift));
    }
    if (detail.action === 'delete') {
      if (pageIdx > 0 && isCaretAtAbsolutePageStart(pageEl)) {
        return handleCrossPageBoundaryEdit('backspace', pageIdx);
      }
      return performIntraPageBackspace(pageIdx);
    }
    return false;
  };

  useEffect(() => {
    const cleanups: Array<() => void> = [];
    pageRefs.current.forEach((pageEl, idx) => {
      if (!pageEl) return;
      const listener = (ev: Event) => {
        const customEv = ev as CustomEvent<{ action: 'enter' | 'delete' | 'sync'; shift?: boolean; isDelete?: boolean; forceRepaginate?: boolean }>;
        if (!customEv?.detail) return;
        if (virtualActionHandlerRef.current(idx, customEv.detail)) {
          customEv.preventDefault();
        }
      };
      pageEl.addEventListener('word-editor-virtual-action', listener);
      cleanups.push(() => pageEl.removeEventListener('word-editor-virtual-action', listener));
    });
    return () => {
      cleanups.forEach((fn) => fn());
    };
  }, [unifiedPages.length]);

  const handleKeyDown = (e: React.KeyboardEvent<HTMLDivElement>, pageIdx: number) => {
    if (e.repeat && e.key === 'Enter') {
      e.preventDefault();
      return;
    }
    if (isAllPagesSelected) {
      if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === 'c' || e.code === 'KeyC' || e.key === 'ؤ')) {
        e.preventDefault();
        handleCopySelection();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === 'x' || e.code === 'KeyX' || e.key === 'ء')) {
        e.preventDefault();
        handleCutSelection();
        return;
      }
      if (e.key === 'Backspace' || e.key === 'Delete' || e.key === 'Enter') {
        e.preventDefault();
        handleDeleteSelection();
        return;
      }
      if (!e.ctrlKey && !e.metaKey && !e.altKey && e.key.length === 1) {
        e.preventDefault();
        handleReplaceSelection(e.key);
        return;
      }
      if (['Escape', 'ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(e.key)) {
        handleDeselectAll();
        return;
      }
    }

    if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey) {
      if (performSmartEnterSplit(pageIdx, e.shiftKey)) {
        e.preventDefault();
      }
      return;
    }

    if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === 'a' || e.code === 'KeyA' || e.key === 'ش')) {
      e.preventDefault();
      handleSelectAllText();
      return;
    }

    if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === 'k' || e.code === 'KeyK' || e.key === 'ن')) {
      e.preventDefault();
      const foundLink = findAnchorAtSelectionOrTarget(e.target);
      if (foundLink) {
        updateActiveLinkPopover(foundLink);
        const extracted = extractHyperlinkDataFromElement(foundLink);
        onOpenHyperlinkModal?.({ ...extracted, isEditing: true });
      } else {
        const selected = window.getSelection()?.toString().trim() || '';
        onOpenHyperlinkModal?.({ displayText: selected, isEditing: false });
      }
      return;
    }

    if (e.key === 'Escape' && activeLinkNode) {
      setActiveLinkNode(null);
      setActiveLinkData(null);
      setActiveLinkBox(null);
    }

    if (e.ctrlKey || e.metaKey) {
      const key = e.key.toLowerCase();
      if (key === 'r' || key === 'ق') {
        e.preventDefault();
        onExecCommand?.('justifyRight');
        onUpdateDoc?.({ textAlign: 'right' });
        handleInput(pageIdx);
        return;
      }
      if (key === 'e' || key === 'ث') {
        e.preventDefault();
        onExecCommand?.('justifyCenter');
        onUpdateDoc?.({ textAlign: 'center' });
        handleInput(pageIdx);
        return;
      }
      if (key === 'l' || key === 'م') {
        e.preventDefault();
        onExecCommand?.('justifyLeft');
        onUpdateDoc?.({ textAlign: 'left' });
        handleInput(pageIdx);
        return;
      }
      if (key === 'j' || key === 'ت') {
        e.preventDefault();
        onExecCommand?.('justifyFull');
        onUpdateDoc?.({ textAlign: 'justify' });
        handleInput(pageIdx);
        return;
      }
    }

    const activePageEl = e.currentTarget;
    if (activePageEl) {
      const selAnchor = window.getSelection()?.anchorNode;
      const selAnchorEl = selAnchor
        ? (selAnchor.nodeType === Node.ELEMENT_NODE ? (selAnchor as HTMLElement) : selAnchor.parentElement)
        : null;
      const isInsideShapeText = Boolean(selAnchorEl?.closest('[data-word-shape="true"], .word-shape-wrapper'));

      if (!isInsideShapeText) {
        const isAtPageStart = isCaretAtAbsolutePageStart(activePageEl);
        const isAtPageEnd = isCaretAtAbsolutePageEnd(activePageEl);
        const isRtl = docState.direction !== 'ltr';

        if (e.key === 'ArrowDown' && pageIdx < unifiedPages.length - 1 && isCaretOnLastVisualLine(activePageEl)) {
          e.preventDefault();
          focusPageAtStart(pageIdx + 1);
        } else if (e.key === 'ArrowUp' && pageIdx > 0 && isCaretOnFirstVisualLine(activePageEl)) {
          e.preventDefault();
          focusPageAtEnd(pageIdx - 1);
        } else if (
          ((isRtl && e.key === 'ArrowLeft') || (!isRtl && e.key === 'ArrowRight')) &&
          isAtPageEnd &&
          pageIdx < unifiedPages.length - 1
        ) {
          e.preventDefault();
          focusPageAtStart(pageIdx + 1);
        } else if (
          ((isRtl && e.key === 'ArrowRight') || (!isRtl && e.key === 'ArrowLeft')) &&
          isAtPageStart &&
          pageIdx > 0
        ) {
          e.preventDefault();
          focusPageAtEnd(pageIdx - 1);
        } else if (e.key === 'Backspace') {
          if (isAtPageStart && pageIdx > 0) {
            if (e.repeat || handleCrossPageBoundaryEdit('backspace', pageIdx)) {
              e.preventDefault();
            }
          } else if (performIntraPageBackspace(pageIdx)) {
            e.preventDefault();
          }
        } else if (e.key === 'Delete') {
          if (isAtPageEnd && pageIdx < unifiedPages.length - 1) {
            if (e.repeat || handleCrossPageBoundaryEdit('delete', pageIdx)) {
              e.preventDefault();
            }
          } else if (performIntraPageForwardDelete(pageIdx)) {
            e.preventDefault();
          }
        }
      }
    }

    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
      e.preventDefault();
      if (onInsertPageBreak) onInsertPageBreak();
      else if (onAddNewPage) onAddNewPage('cursor');
    }
  };

  const lastTableStateRef = useRef<{ table: HTMLTableElement | null; cell: HTMLTableCellElement | null; inTable: boolean }>({
    table: null,
    cell: null,
    inTable: false,
  });
  const touchStartPos = useRef<{ x: number; y: number; time: number } | null>(null);
  const touchMovedRef = useRef<boolean>(false);

  const handleTouchStartCapture = (e: React.TouchEvent) => {
    if (e.touches.length > 0) {
      const touch = e.touches[0];
      const clientX = touch.clientX;
      const clientY = touch.clientY;
      touchStartPos.current = { x: clientX, y: clientY, time: Date.now() };
      touchMovedRef.current = false;

      if (longPressTimerRef.current) {
        clearTimeout(longPressTimerRef.current);
        longPressTimerRef.current = null;
      }

      const target = e.target as HTMLElement | null;
      const editableContainer = target?.closest('[contenteditable="true"]') as HTMLElement | null;
      const currentSel = window.getSelection();
      const hasActiveSelection = Boolean(currentSel && !currentSel.isCollapsed && currentSel.toString().length > 0);
      if (
        editableContainer &&
        (target === editableContainer || isFlowWrapperClass(target)) &&
        !hasActiveSelection
      ) {
        placeCaretInEditableBody(editableContainer, clientX, clientY);
      }
    }
  };

  const handleTouchMoveCapture = (e: React.TouchEvent) => {
    if (longPressTimerRef.current) {
      clearTimeout(longPressTimerRef.current);
      longPressTimerRef.current = null;
    }
    if (!touchMovedRef.current && touchStartPos.current && e.touches.length > 0) {
      const dx = Math.abs(e.touches[0].clientX - touchStartPos.current.x);
      const dy = Math.abs(e.touches[0].clientY - touchStartPos.current.y);
      if (dx > 10 || dy > 10) {
        touchMovedRef.current = true;
      }
    }
  };

  const handleTouchEndCapture = (e: React.TouchEvent) => {
    if (longPressTimerRef.current) {
      clearTimeout(longPressTimerRef.current);
      longPressTimerRef.current = null;
    }
    if (touchMovedRef.current) {
      touchMovedRef.current = false;
      return;
    }
    requestAnimationFrame(() => {
      saveExactRange();
      handleSelectionOrClick(e);
    });
  };

  const handleContextMenuOnBody = (e: React.MouseEvent) => {
    const spellTarget = (e.target as HTMLElement).closest('.spellcheck-error');
    if (spellTarget) {
      handleContextMenuEvent(e);
    }
  };

  useEffect(() => {
    if (docState.contentHtml && (docState.contentHtml.includes('";') || docState.contentHtml.includes('<";'))) {
      const scrubbed = docState.contentHtml
        .replace(/<";[^>]*\. ;/g, ' ')
        .replace(/<";[^>]*\. /g, ' ')
        .replace(/";font-weight: bold ;\./g, '')
        .replace(/";3px \./g, '')
        .replace(/";4px \./g, '')
        .replace(/";6px \./g, '')
        .replace(/";8px \./g, '')
        .replace(/;000000\./g, '');
      
      if (scrubbed !== docState.contentHtml) {
        onUpdateContent(scrubbed);
      }
    }
  }, []);

  const handleSelectionOrClick = (e?: React.SyntheticEvent) => {
    const target = e?.target as HTMLElement | null;
    const sel = window.getSelection();

    if (isAllPagesSelected) {
      const isFromToolbar = Boolean(
        target?.closest('[data-bottom-ribbon-root="true"], [data-virtual-keyboard-strip="true"]')
      );
      if (!isFromToolbar && (e?.type === 'click' || e?.type === 'mousedown' || (e?.type === 'touchend' && (!sel || sel.isCollapsed)))) {
        handleDeselectAll();
      }
    }
    
    const clickedShapeEl = target?.closest?.('[data-editor-shape="true"], [data-word-shape="true"], .word-shape-wrapper') as HTMLDivElement | null;
    if (clickedShapeEl) {
      setActiveShapeNode(clickedShapeEl);
      setActiveImageNode(null);
    } else if (
      activeShapeNode &&
      target &&
      !target.closest('.shape-selection-overlay') &&
      !target.closest('[data-bottom-ribbon-root="true"]')
    ) {
      setActiveShapeNode(null);
    }

    if (target && target.tagName === 'IMG') {
      setActiveImageNode(target as HTMLImageElement);
      setActiveShapeNode(null);
    } else if (
      activeImageNode &&
      target &&
      !target.closest('.image-selection-overlay') &&
      !target.closest('[data-bottom-ribbon-root="true"]')
    ) {
      setActiveImageNode(null);
    }

    const foundLink = findAnchorAtSelectionOrTarget(target);
    if (foundLink) {
      updateActiveLinkPopover(foundLink);
    } else if (activeLinkNode && target && !target.closest('.word-hyperlink-popover')) {
      setActiveLinkNode(null);
      setActiveLinkData(null);
      setActiveLinkBox(null);
    }

    if (!sel || !sel.anchorNode) return;
    
    let node: Node | null = sel.anchorNode;
    let foundTable: HTMLTableElement | null = null;
    let foundCell: HTMLTableCellElement | null = null;

    while (node && node !== editorRef.current) {
      if (node.nodeName === 'TD' || node.nodeName === 'TH') {
        foundCell = node as HTMLTableCellElement;
      }
      if (node.nodeName === 'TABLE') {
        foundTable = node as HTMLTableElement;
        break;
      }
      node = node.parentNode;
    }

    const inTable = Boolean(foundTable);
    const prev = lastTableStateRef.current;
    if (prev.table !== foundTable) {
      prev.table = foundTable;
      setActiveTableNode(foundTable);
      if (!foundTable) {
        setSelectedTableCells([]);
        setCellSelectionMode(false);
        cellSelectionAnchorRef.current = null;
      }
    }
    if (prev.cell !== foundCell) {
      prev.cell = foundCell;
      setActiveCellNode(foundCell);
    }
    if (prev.inTable !== inTable) {
      prev.inTable = inTable;
      onSelectTable?.(inTable);
    }

    if (foundTable && foundCell) {
      const mouseEv = e as React.MouseEvent | undefined;
      const isRangePick = Boolean(mouseEv?.shiftKey) || cellSelectionMode;
      if (isRangePick && cellSelectionAnchorRef.current && foundTable.contains(cellSelectionAnchorRef.current)) {
        const { grid, coords } = buildTableCellMatrix(foundTable);
        const aInfo = coords.get(cellSelectionAnchorRef.current);
        const bInfo = coords.get(foundCell);
        if (aInfo && bInfo) {
          const minR = Math.min(aInfo.r1, bInfo.r1);
          const maxR = Math.max(aInfo.r2, bInfo.r2);
          const minC = Math.min(aInfo.c1, bInfo.c1);
          const maxC = Math.max(aInfo.c2, bInfo.c2);
          const picked: HTMLTableCellElement[] = [];
          const seen = new Set<HTMLTableCellElement>();
          for (let r = minR; r <= maxR; r++) {
            for (let c = minC; c <= maxC; c++) {
              const gc = grid[r]?.[c];
              if (gc && !seen.has(gc)) {
                seen.add(gc);
                picked.push(gc);
              }
            }
          }
          setSelectedTableCells(picked);
        }
      } else {
        cellSelectionAnchorRef.current = foundCell;
        if (selectedTableCells.length > 0 && !cellSelectionMode) {
          setSelectedTableCells([]);
        }
      }
    }
  };

  const getBorderInlineStyles = () => ({ border: 'none', outline: 'none' });

  // Table Manipulation Functions
  const emitActiveTableState = useCallback(
    (
      tableOverride?: HTMLTableElement | null,
      cellOverride?: HTMLTableCellElement | null,
      selectedOverride?: HTMLTableCellElement[],
      modeOverride?: boolean
    ) => {
      if (!onActiveTableStateChange) return;
      const t = tableOverride !== undefined ? tableOverride : activeTableNode;
      const c = cellOverride !== undefined ? cellOverride : activeCellNode;
      const selCells = selectedOverride !== undefined ? selectedOverride : selectedTableCells;
      const selMode = modeOverride !== undefined ? modeOverride : cellSelectionMode;
      if (!t || !t.isConnected) {
        onActiveTableStateChange(null);
        return;
      }
      onActiveTableStateChange(readTableFormatStateFromElements(t, c, selCells, selMode));
    },
    [activeTableNode, activeCellNode, selectedTableCells, cellSelectionMode, onActiveTableStateChange]
  );

  const updateActiveTableBox = useCallback(
    (explicitCellsOverride?: HTMLTableCellElement[]) => {
      const ws = workspaceRef.current;
      const tbl = activeTableNode;
      if (!ws || !tbl || !tbl.isConnected) {
        setActiveTableBox(null);
        return;
      }
      const wsRect = ws.getBoundingClientRect();
      const tRect = tbl.getBoundingClientRect();
      const isRtl = window.getComputedStyle(tbl).direction === 'rtl';

      const colDividers: Array<{ colIndex: number; x: number }> = [];
      const firstRow = tbl.rows[0];
      if (firstRow && firstRow.cells.length > 1) {
        const len = firstRow.cells.length;
        for (let c = 0; c < len - 1; c++) {
          const cRect = firstRow.cells[c].getBoundingClientRect();
          const x = isRtl ? cRect.left - tRect.left : cRect.right - tRect.left;
          colDividers.push({ colIndex: c, x });
        }
      }

      const rowDividers: Array<{ rowIndex: number; y: number }> = [];
      const rows = Array.from(tbl.rows) as HTMLTableRowElement[];
      for (let r = 0; r < rows.length; r++) {
        const rRect = rows[r].getBoundingClientRect();
        rowDividers.push({ rowIndex: r, y: rRect.bottom - tRect.top });
      }

      const cellsList =
        explicitCellsOverride !== undefined
          ? explicitCellsOverride
          : selectedTableCells.length > 0
          ? selectedTableCells
          : cellSelectionMode && activeCellNode
          ? [activeCellNode]
          : [];
      const selectedCellRects = cellsList
        .filter((cell) => tbl.contains(cell))
        .map((cell) => {
          const cr = cell.getBoundingClientRect();
          return {
            top: cr.top - tRect.top,
            left: cr.left - tRect.left,
            width: cr.width,
            height: cr.height,
          };
        });

      setActiveTableBox({
        top: tRect.top - wsRect.top + ws.scrollTop,
        left: tRect.left - wsRect.left + ws.scrollLeft,
        width: tRect.width,
        height: tRect.height,
        isRtl,
        colDividers,
        rowDividers,
        selectedCellRects,
      });
    },
    [activeTableNode, activeCellNode, selectedTableCells, cellSelectionMode]
  );

  useEffect(() => {
    updateActiveTableBox();
    emitActiveTableState();
    if (!activeTableNode) return;
    const handleRefresh = () => updateActiveTableBox();
    window.addEventListener('resize', handleRefresh);
    return () => window.removeEventListener('resize', handleRefresh);
  }, [activeTableNode, activeCellNode, selectedTableCells, cellSelectionMode, docState.zoom, docState.contentHtml, updateActiveTableBox, emitActiveTableState]);

  const syncTableMutation = useCallback(
    (table: HTMLTableElement, nextActiveCell?: HTMLTableCellElement | null) => {
      const pageEl = table.closest('[data-doc-editor="true"]');
      const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === pageEl));
      syncLinkedDocumentFlow(pIdx, false);
      setTimeout(() => {
        updateActiveTableBox();
        emitActiveTableState(table, nextActiveCell !== undefined ? nextActiveCell : activeCellNode);
      }, 25);
    },
    [activeCellNode, emitActiveTableState, updateActiveTableBox]
  );

  const startTableResizeOrDividerDrag = useCallback(
    (
      e: React.PointerEvent,
      type: 'resize-table' | 'col-divider' | 'row-divider',
      table: HTMLTableElement,
      colIndex = 0,
      rowIndex = 0
    ) => {
      if (isReadMode) return;
      e.preventDefault();
      e.stopPropagation();
      try {
        (e.currentTarget as HTMLElement)?.setPointerCapture?.(e.pointerId);
      } catch {}

      const pageEl = (table.closest('[data-doc-editor="true"]') as HTMLElement) || editorRef.current;
      const csPage = pageEl ? window.getComputedStyle(pageEl) : null;
      const padX = csPage ? (parseFloat(csPage.paddingLeft) || 0) + (parseFloat(csPage.paddingRight) || 0) : 0;
      const padY = csPage ? (parseFloat(csPage.paddingTop) || 0) + (parseFloat(csPage.paddingBottom) || 0) : 0;
      const maxWidthPx = pageEl ? Math.max(180, pageEl.clientWidth - padX) : 700;
      const maxHeightPx = pageEl ? Math.max(120, pageEl.clientHeight - padY) : 920;

      const zoomScale = Math.max(0.25, (docState.zoom || 100) / 100);
      const tRect = table.getBoundingClientRect();
      const origWidth = Math.max(120, tRect.width / zoomScale);
      const origHeight = Math.max(40, tRect.height / zoomScale);
      const rowRect = table.rows[rowIndex]?.getBoundingClientRect();
      const origRowHeight = rowRect ? Math.max(26, rowRect.height / zoomScale) : 34;
      const isRtl = window.getComputedStyle(table).direction === 'rtl';

      tableDragSessionRef.current = {
        type,
        table,
        startX: e.clientX,
        startY: e.clientY,
        lastClientX: e.clientX,
        origWidth,
        origHeight,
        origRowHeight,
        colIndex,
        rowIndex,
        isRtl,
        maxWidthPx,
        maxHeightPx,
        zoomScale,
        hasMoved: false,
      };
    },
    [docState.zoom, editorRef, isReadMode]
  );

  useEffect(() => {
    const onPointerMove = (e: PointerEvent) => {
      const s = tableDragSessionRef.current;
      if (!s) return;
      const rawDx = e.clientX - s.startX;
      const rawDy = e.clientY - s.startY;
      if (!s.hasMoved && Math.hypot(rawDx, rawDy) < 3) return;
      s.hasMoved = true;

      if (s.type === 'resize-table') {
        const dx = rawDx / s.zoomScale;
        const dy = rawDy / s.zoomScale;
        const nextW = Math.max(140, Math.min(s.maxWidthPx, s.origWidth - dx));
        const nextH = Math.max(s.table.rows.length * 26, Math.min(s.maxHeightPx, s.origHeight + dy));
        resizeTableBoxProportionally(s.table, nextW, nextH);
        setTableDragReadout({ width: Math.round(nextW), height: Math.round(nextH) });
        updateActiveTableBox();
      } else if (s.type === 'col-divider') {
        const stepDx = (e.clientX - s.lastClientX) / s.zoomScale;
        s.lastClientX = e.clientX;
        if (Math.abs(stepDx) >= 0.5) {
          adjustTableColumnDivider(s.table, s.colIndex, stepDx, s.isRtl);
          updateActiveTableBox();
        }
      } else if (s.type === 'row-divider') {
        const dy = rawDy / s.zoomScale;
        adjustTableRowDivider(s.table, s.rowIndex, s.origRowHeight + dy);
        updateActiveTableBox();
      }
    };

    const onPointerUp = () => {
      const s = tableDragSessionRef.current;
      if (!s) return;
      tableDragSessionRef.current = null;
      setTableDragReadout(null);
      if (s.hasMoved) {
        syncTableMutation(s.table);
      }
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    window.addEventListener('pointercancel', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
      window.removeEventListener('pointercancel', onPointerUp);
    };
  }, [syncTableMutation, updateActiveTableBox]);

  const handleAddRow = (position: 'above' | 'below') => {
    if (!activeTableNode || !activeCellNode) return;
    const currentRow = activeCellNode.parentElement as HTMLTableRowElement | null;
    if (!currentRow) return;

    const colCount = currentRow.cells.length;
    const newRow = document.createElement('tr');
    newRow.style.pageBreakInside = 'avoid';
    newRow.style.breakInside = 'avoid';
    for (let i = 0; i < colCount; i++) {
      const refCell = currentRow.cells[i];
      const td = document.createElement('td');
      td.style.border = refCell?.style.border || '1px solid #cbd5e1';
      td.style.padding = refCell?.style.padding || '8px';
      td.style.textAlign = refCell?.style.textAlign || 'right';
      td.style.verticalAlign = refCell?.style.verticalAlign || 'middle';
      td.innerHTML = '<br>';
      newRow.appendChild(td);
    }

    if (position === 'above') {
      currentRow.parentNode?.insertBefore(newRow, currentRow);
    } else {
      currentRow.parentNode?.insertBefore(newRow, currentRow.nextSibling);
    }
    syncTableMutation(activeTableNode);
  };

  const handleDeleteRow = () => {
    if (!activeTableNode || !activeCellNode) return;
    const currentRow = activeCellNode.parentElement as HTMLTableRowElement | null;
    if (!currentRow) return;
    const tbl = activeTableNode;
    if (tbl.rows.length <= 1) {
      handleDeleteTable();
      return;
    }
    const nextRow = (currentRow.nextElementSibling || currentRow.previousElementSibling) as HTMLTableRowElement | null;
    const nextCell = (nextRow?.cells[Math.min(activeCellNode.cellIndex, Math.max(0, (nextRow?.cells.length || 1) - 1))] as HTMLTableCellElement | undefined) || null;
    currentRow.remove();
    setActiveCellNode(nextCell);
    setSelectedTableCells([]);
    syncTableMutation(tbl, nextCell);
  };

  const handleAddColumn = (position: 'left' | 'right') => {
    if (!activeTableNode || !activeCellNode) return;
    const colIndex = activeCellNode.cellIndex;
    const rows = activeTableNode.rows;
    const isRtl = window.getComputedStyle(activeTableNode).direction === 'rtl';
    const insertBefore = isRtl ? position === 'right' : position === 'left';
    const insertIndex = insertBefore ? colIndex : colIndex + 1;

    for (let i = 0; i < rows.length; i++) {
      const refCell = rows[i].cells[Math.min(colIndex, Math.max(0, rows[i].cells.length - 1))];
      const newCell = rows[i].insertCell(Math.min(insertIndex, rows[i].cells.length));
      newCell.style.border = refCell?.style.border || '1px solid #cbd5e1';
      newCell.style.padding = refCell?.style.padding || '8px';
      newCell.style.textAlign = refCell?.style.textAlign || 'right';
      newCell.style.verticalAlign = refCell?.style.verticalAlign || 'middle';
      newCell.innerHTML = i === 0 ? 'عمود جديد' : '<br>';
      if (i === 0) newCell.style.fontWeight = 'bold';
    }
    syncTableMutation(activeTableNode);
  };

  const handleDeleteColumn = () => {
    if (!activeTableNode || !activeCellNode) return;
    const colIndex = activeCellNode.cellIndex;
    const tbl = activeTableNode;
    const rows = tbl.rows;
    if ((rows[0]?.cells.length || 0) <= 1) {
      handleDeleteTable();
      return;
    }

    for (let i = 0; i < rows.length; i++) {
      if (rows[i].cells.length > colIndex) {
        rows[i].deleteCell(colIndex);
      }
    }
    const nextCell = (rows[0]?.cells[Math.min(colIndex, Math.max(0, (rows[0]?.cells.length || 1) - 1))] as HTMLTableCellElement | undefined) || null;
    setActiveCellNode(nextCell);
    setSelectedTableCells([]);
    syncTableMutation(tbl, nextCell);
  };

  const handleSetCellBg = (color: string) => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    if (!table) return;
    applyTableShading(table, activeCellNode, selectedTableCells, 'cell', color);
    syncTableMutation(table);
  };

  const handleSetTableBorderColor = (color: string) => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    if (!table) return;
    table.style.borderCollapse = 'collapse';
    table.style.borderColor = color;
    for (let r = 0; r < table.rows.length; r++) {
      for (let c = 0; c < table.rows[r].cells.length; c++) {
        table.rows[r].cells[c].style.borderColor = color;
      }
    }
    syncTableMutation(table);
  };

  const handleSetEvenRowBgColor = (color: string) => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    if (!table) return;
    applyTableShading(table, activeCellNode, selectedTableCells, 'evenRows', color);
    syncTableMutation(table);
  };

  const handleSetTableCellAlignment = (align: 'right' | 'center' | 'left' | 'justify') => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    if (!table) return;
    applyTableCellAlignment(table, activeCellNode, selectedTableCells, align);
    syncTableMutation(table);
  };

  const handleDeleteTable = () => {
    if (activeTableNode) {
      const pageEl = activeTableNode.closest('[data-doc-editor="true"]');
      const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === pageEl));
      activeTableNode.remove();
      setActiveTableNode(null);
      setActiveCellNode(null);
      setSelectedTableCells([]);
      setCellSelectionMode(false);
      setActiveTableBox(null);
      onSelectTable?.(false);
      onActiveTableStateChange?.(null);
      syncLinkedDocumentFlow(pIdx, false);
    }
  };

  const handleAdjustCellWidth = (deltaPx: number) => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    const cell = activeCellNode || (table?.querySelector('td, th') as HTMLTableCellElement | null);
    if (!cell || !table) return;

    const colIndex = cell.cellIndex;
    const isRtl = window.getComputedStyle(table).direction === 'rtl';
    adjustTableColumnDivider(table, colIndex, isRtl ? -deltaPx : deltaPx, isRtl);
    syncTableMutation(table);
  };

  const handleAdjustCellHeight = (deltaPx: number) => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    const cell = activeCellNode || (table?.querySelector('td, th') as HTMLTableCellElement | null);
    if (!cell || !table) return;

    const row = cell.parentElement as HTMLTableRowElement | null;
    if (!row) return;

    const rowIdx = Array.from(table.rows).indexOf(row);
    const currentH = row.getBoundingClientRect().height;
    adjustTableRowDivider(table, rowIdx, currentH + deltaPx);
    syncTableMutation(table);
  };

  const handleDistributeCols = () => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    if (!table || table.rows.length === 0) return;
    const colsCount = table.rows[0].cells.length;
    if (colsCount === 0) return;
    const pct = (100 / colsCount).toFixed(2);
    for (let i = 0; i < table.rows.length; i++) {
      for (let j = 0; j < table.rows[i].cells.length; j++) {
        if ((table.rows[i].cells[j].colSpan || 1) === 1) {
          table.rows[i].cells[j].style.width = `${pct}%`;
          table.rows[i].cells[j].style.minWidth = '';
        }
      }
    }
    syncTableMutation(table);
  };

  const handleDistributeRows = () => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    if (!table || table.rows.length === 0) return;
    const heights = (Array.from(table.rows) as HTMLTableRowElement[]).map((r) => r.getBoundingClientRect().height || 36);
    const avgH = Math.max(28, Math.round(heights.reduce((a, b) => a + b, 0) / heights.length));
    for (let i = 0; i < table.rows.length; i++) {
      adjustTableRowDivider(table, i, avgH);
    }
    syncTableMutation(table);
  };

  const handleSetTableBorder = (style: 'all' | 'outline' | 'none') => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    if (!table) return;
    if (style === 'none') {
      table.style.border = 'none';
      for (let i = 0; i < table.rows.length; i++) {
        for (let j = 0; j < table.rows[i].cells.length; j++) {
          table.rows[i].cells[j].style.border = 'none';
        }
      }
    } else if (style === 'outline') {
      table.style.border = '2px solid #0f172a';
      for (let i = 0; i < table.rows.length; i++) {
        for (let j = 0; j < table.rows[i].cells.length; j++) {
          table.rows[i].cells[j].style.border = 'none';
        }
      }
    } else {
      table.style.border = '1px solid #94a3b8';
      for (let i = 0; i < table.rows.length; i++) {
        for (let j = 0; j < table.rows[i].cells.length; j++) {
          table.rows[i].cells[j].style.border = '1px solid #cbd5e1';
        }
      }
    }
    syncTableMutation(table);
  };

  const handleCustomTableBorder = (configStr?: string) => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    if (!table) return;

    let config: any = {
      sides: { top: true, bottom: true, left: true, right: true, insideH: true, insideV: true },
      color: '#334155',
      width: '1px',
      style: 'solid',
      target: 'table'
    };

    if (configStr) {
      try {
        config = { ...config, ...JSON.parse(configStr) };
      } catch {}
    }

    const { sides, color, width, style: bStyle, target } = config;
    const borderCss = bStyle === 'none' ? 'none' : `${width} ${bStyle} ${color}`;
    const noneCss = 'none';
    const isRtl = window.getComputedStyle(table).direction === 'rtl';

    if (target === 'cell') {
      const targets =
        selectedTableCells.length > 0
          ? selectedTableCells
          : activeCellNode
          ? [activeCellNode]
          : [];
      targets.forEach((cell) => {
        if (sides.top !== undefined) cell.style.borderTop = sides.top ? borderCss : noneCss;
        if (sides.bottom !== undefined) cell.style.borderBottom = sides.bottom ? borderCss : noneCss;
        if (sides.right !== undefined) cell.style.borderRight = sides.right ? borderCss : noneCss;
        if (sides.left !== undefined) cell.style.borderLeft = sides.left ? borderCss : noneCss;
      });
    } else {
      table.style.borderCollapse = 'collapse';
      if (sides.top !== undefined) table.style.borderTop = sides.top ? borderCss : noneCss;
      if (sides.bottom !== undefined) table.style.borderBottom = sides.bottom ? borderCss : noneCss;
      if (sides.right !== undefined) table.style.borderRight = sides.right ? borderCss : noneCss;
      if (sides.left !== undefined) table.style.borderLeft = sides.left ? borderCss : noneCss;

      const totalRows = table.rows.length;
      for (let r = 0; r < totalRows; r++) {
        const row = table.rows[r];
        const isFirstRow = r === 0;
        const isLastRow = r === totalRows - 1;
        const totalCols = row.cells.length;

        for (let c = 0; c < totalCols; c++) {
          const cell = row.cells[c];
          const isVisualRightCol = isRtl ? c === 0 : c === totalCols - 1;
          const isVisualLeftCol = isRtl ? c === totalCols - 1 : c === 0;

          if (isFirstRow) {
            if (sides.top !== undefined) cell.style.borderTop = sides.top ? borderCss : noneCss;
          } else {
            if (sides.insideH !== undefined) cell.style.borderTop = sides.insideH ? borderCss : noneCss;
          }

          if (isLastRow) {
            if (sides.bottom !== undefined) cell.style.borderBottom = sides.bottom ? borderCss : noneCss;
          } else {
            if (sides.insideH !== undefined) cell.style.borderBottom = sides.insideH ? borderCss : noneCss;
          }

          if (isVisualRightCol) {
            if (sides.right !== undefined) cell.style.borderRight = sides.right ? borderCss : noneCss;
          } else {
            if (sides.insideV !== undefined) cell.style.borderRight = sides.insideV ? borderCss : noneCss;
          }

          if (isVisualLeftCol) {
            if (sides.left !== undefined) cell.style.borderLeft = sides.left ? borderCss : noneCss;
          } else {
            if (sides.insideV !== undefined) cell.style.borderLeft = sides.insideV ? borderCss : noneCss;
          }
        }
      }
    }
    syncTableMutation(table);
  };

  // Image manipulation, wrap modes, rotation, cropping, smart bg removal, brush/eraser, snap lines & smooth dragging
  const captureImageAttrs = (img: HTMLImageElement): Record<string, string> => {
    const out: Record<string, string> = {};
    Array.from(img.attributes).forEach((attr) => {
      if (attr.name !== 'src' && attr.name !== 'style') {
        out[attr.name] = attr.value;
      }
    });
    return out;
  };

  const restoreImageSnapshot = (
    img: HTMLImageElement,
    snap: { src: string; style: string; attrs: Record<string, string> }
  ) => {
    img.src = snap.src;
    img.setAttribute('style', snap.style);
    Array.from(img.attributes).forEach((a) => {
      if (a.name !== 'src' && a.name !== 'style' && !(a.name in snap.attrs)) {
        img.removeAttribute(a.name);
      }
    });
    Object.entries(snap.attrs).forEach(([k, v]) => img.setAttribute(k, v));
  };

  const pushImageHistory = (img: HTMLImageElement) => {
    let entry = imageHistoryMapRef.current.get(img);
    if (!entry) {
      entry = { past: [], future: [], originalSrc: img.src };
      imageHistoryMapRef.current.set(img, entry);
    }
    entry.past.push({
      src: img.src,
      style: img.getAttribute('style') || '',
      attrs: captureImageAttrs(img),
    });
    if (entry.past.length > 25) entry.past.shift();
    entry.future = [];
  };

  const handleImageUndo = () => {
    const img = activeImageNode;
    if (!img) return;
    const entry = imageHistoryMapRef.current.get(img);
    if (!entry || entry.past.length === 0) return;
    const currentSnap = {
      src: img.src,
      style: img.getAttribute('style') || '',
      attrs: captureImageAttrs(img),
    };
    const prev = entry.past.pop()!;
    entry.future.push(currentSnap);
    restoreImageSnapshot(img, prev);
    handleInput();
    setTimeout(() => {
      updateActiveImageBox();
      emitActiveImageState(img);
    }, 25);
  };

  const handleImageRedo = () => {
    const img = activeImageNode;
    if (!img) return;
    const entry = imageHistoryMapRef.current.get(img);
    if (!entry || entry.future.length === 0) return;
    const currentSnap = {
      src: img.src,
      style: img.getAttribute('style') || '',
      attrs: captureImageAttrs(img),
    };
    const next = entry.future.pop()!;
    entry.past.push(currentSnap);
    restoreImageSnapshot(img, next);
    handleInput();
    setTimeout(() => {
      updateActiveImageBox();
      emitActiveImageState(img);
    }, 25);
  };

  const updateActiveImageBox = useCallback(() => {
    const ws = workspaceRef.current;
    const img = activeImageNode;
    if (!ws || !img || !img.isConnected) {
      setActiveImageBox(null);
      return;
    }
    const wsRect = ws.getBoundingClientRect();
    const imgRect = img.getBoundingClientRect();
    const cs = window.getComputedStyle(img);
    const isFree = cs.position === 'absolute' || img.getAttribute('data-free-position') === 'true';
    const rotMatch = (img.style.transform || '').match(/rotate\((-?\d+)deg\)/);
    setActiveImageBox({
      top: imgRect.top - wsRect.top + ws.scrollTop,
      left: imgRect.left - wsRect.left + ws.scrollLeft,
      width: imgRect.width,
      height: imgRect.height,
      isFree,
      rotationDeg: rotMatch ? parseInt(rotMatch[1], 10) : 0,
      aspectLocked: img.getAttribute('data-aspect-locked') !== 'false',
      hideBgPreview: img.getAttribute('data-hide-bg-preview') === 'true',
    });
  }, [activeImageNode]);

  useEffect(() => {
    updateActiveImageBox();
    if (!activeImageNode) return;
    const handleRefresh = () => updateActiveImageBox();
    window.addEventListener('resize', handleRefresh);
    return () => window.removeEventListener('resize', handleRefresh);
  }, [activeImageNode, docState.zoom, docState.contentHtml, updateActiveImageBox]);

  const handleResizeImage = (widthPercent: string) => {
    const img = activeImageNode || editorRef.current?.querySelector('img');
    if (img) {
      pushImageHistory(img);
      img.style.width = widthPercent;
      img.style.maxWidth = '100%';
      img.style.height = 'auto';
      handleInput();
      setTimeout(() => {
        updateActiveImageBox();
        emitActiveImageState(img);
      }, 20);
    }
  };

  const handleAlignImage = (alignment: 'right' | 'center' | 'left') => {
    const img = activeImageNode || editorRef.current?.querySelector('img');
    if (img) {
      pushImageHistory(img);
      const parent = img.parentElement;
      if (parent && parent.classList.contains('word-image-wrapper')) {
        parent.style.textAlign = alignment;
      }
      if (img.style.position === 'absolute') {
        const pageEl = img.closest('[data-doc-editor="true"]') as HTMLElement | null;
        if (pageEl) {
          const maxLeft = Math.max(0, pageEl.clientWidth - img.offsetWidth - 16);
          if (alignment === 'left') img.style.left = '16px';
          else if (alignment === 'center') img.style.left = `${Math.round(maxLeft / 2)}px`;
          else img.style.left = `${maxLeft}px`;
        }
      } else {
        img.style.margin = alignment === 'center' ? '8px auto' : alignment === 'right' ? '8px 0 8px auto' : '8px auto 8px 0';
      }
      handleInput();
      setTimeout(() => {
        updateActiveImageBox();
        emitActiveImageState(img);
      }, 20);
    }
  };

  const handleWrapImage = (wrap: 'inline' | 'float-right' | 'float-left' | 'in-front' | 'behind') => {
    const img = activeImageNode || editorRef.current?.querySelector('img');
    if (!img) return;
    pushImageHistory(img);
    const pageEl = (img.closest('[data-doc-editor="true"]') as HTMLElement) || editorRef.current;

    if (wrap === 'in-front' || wrap === 'behind') {
      const wrapper = img.closest('.word-image-wrapper');
      let targetLeft = img.offsetLeft || 40;
      let targetTop = img.offsetTop || 40;
      if (wrapper && pageEl && wrapper.parentElement === pageEl) {
        targetLeft = (wrapper as HTMLElement).offsetLeft || 40;
        targetTop = (wrapper as HTMLElement).offsetTop || 40;
        pageEl.insertBefore(img, wrapper);
        wrapper.remove();
      }
      img.setAttribute('data-free-position', 'true');
      img.setAttribute('data-wrap-mode', wrap);
      img.style.position = 'absolute';
      img.style.float = 'none';
      img.style.margin = '0';
      img.style.touchAction = 'none';
      img.style.left = `${Math.max(8, targetLeft)}px`;
      img.style.top = `${Math.max(8, targetTop)}px`;
      img.style.zIndex = wrap === 'in-front' ? '25' : '5';
      if (wrap === 'behind') {
        img.style.opacity = '0.72';
        img.setAttribute('data-opacity', '72');
      } else {
        img.style.opacity = '1';
        img.setAttribute('data-opacity', '100');
      }
      img.style.cursor = 'grab';
    } else {
      img.removeAttribute('data-free-position');
      img.setAttribute('data-wrap-mode', wrap);
      img.style.position = 'relative';
      img.style.left = '';
      img.style.top = '';
      img.style.zIndex = '';
      img.style.touchAction = '';
      if (wrap === 'float-right') {
        img.style.float = 'right';
        img.style.margin = '0 0 12px 16px';
        img.style.display = 'inline-block';
      } else if (wrap === 'float-left') {
        img.style.float = 'left';
        img.style.margin = '0 16px 12px 0';
        img.style.display = 'inline-block';
      } else {
        img.style.float = 'none';
        img.style.margin = '8px auto';
        img.style.display = 'block';
      }
    }
    handleInput();
    setTimeout(() => {
      updateActiveImageBox();
      emitActiveImageState(img);
    }, 25);
  };

  const handleApplyInteractiveTool = async () => {
    const img = activeImageNode;
    if (!img || imageToolMode === 'none') return;
    pushImageHistory(img);
    const entry = imageHistoryMapRef.current.get(img);
    try {
      if (imageToolMode === 'crop-rect') {
        const nextUrl = await cropImageByRectPercent(img.src, cropBounds);
        img.src = nextUrl;
        img.style.height = 'auto';
      } else if (imageToolMode === 'crop-free') {
        if (polygonPoints.length >= 3) {
          const nextUrl = await cropImageByPolygon(img.src, polygonPoints, 'keep-inside');
          img.src = nextUrl;
          img.style.height = 'auto';
        }
      } else if (imageToolMode === 'cutout-lasso') {
        if (polygonPoints.length >= 3) {
          const nextUrl = await cropImageByPolygon(img.src, polygonPoints, 'keep-inside');
          img.src = nextUrl;
        }
      } else if (imageToolMode === 'cutout-eraser' || imageToolMode === 'cutout-brush') {
        const maskCanvas = imageStrokeCanvasRef.current;
        if (maskCanvas) {
          const nextUrl = await applyEraserMaskToImage(
            img.src,
            maskCanvas,
            imageToolMode === 'cutout-eraser' ? 'erase' : 'restore',
            entry?.originalSrc
          );
          img.src = nextUrl;
        }
      }
    } catch (err) {
      console.warn('Interactive image edit failed:', err);
    }
    setImageToolMode('none');
    setPolygonPoints([]);
    setCropBounds({ top: 6, right: 6, bottom: 6, left: 6 });
    const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === img.closest('[data-doc-editor="true"]')));
    syncLinkedDocumentFlow(pIdx, false);
    setTimeout(() => {
      updateActiveImageBox();
      emitActiveImageState(img, 'none');
    }, 30);
  };

  const handleSmartRemoveBg = async () => {
    const img = activeImageNode;
    if (!img) return;
    pushImageHistory(img);
    try {
      const transparentPng = await smartRemoveImageBackground(img.src, 42);
      img.src = transparentPng;
      img.setAttribute('data-hide-bg-preview', 'true');
      const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === img.closest('[data-doc-editor="true"]')));
      syncLinkedDocumentFlow(pIdx, false);
      setTimeout(() => {
        updateActiveImageBox();
        emitActiveImageState(img);
      }, 30);
    } catch (err) {
      console.warn('Background removal failed:', err);
    }
  };

  const handleMoveImageToPage = (targetPageIndex: number) => {
    const img = activeImageNode;
    if (!img) return;
    pushImageHistory(img);
    const targetPageEl = pageRefs.current[targetPageIndex];
    if (!targetPageEl) return;

    const wrapper = img.closest('.word-image-wrapper');
    const nodeToMove = wrapper || img;
    nodeToMove.remove();

    targetPageEl.appendChild(nodeToMove);
    handleInput();
    setTimeout(() => {
      updateActiveImageBox();
      emitActiveImageState(img);
    }, 50);
  };

  const startImageDragOrResize = useCallback((
    e: React.PointerEvent,
    type: 'move-free' | 'move-flow' | 'resize',
    img: HTMLImageElement,
    handle?: 'nw' | 'ne' | 'sw' | 'se' | 'n' | 's' | 'w' | 'e'
  ) => {
    if (isReadMode) return;
    if (type !== 'resize' && imageToolMode !== 'none') return;
    e.preventDefault();
    e.stopPropagation();
    try {
      (e.currentTarget as HTMLElement)?.setPointerCapture?.(e.pointerId);
    } catch {}

    const pageEl = (img.closest('[data-doc-editor="true"]') as HTMLElement) || editorRef.current;
    if (!pageEl) return;

    const zoomScale = Math.max(0.25, (docState.zoom || 100) / 100);
    const cs = window.getComputedStyle(img);
    const isActuallyFree = cs.position === 'absolute' || img.getAttribute('data-free-position') === 'true';
    const effectiveType = type === 'resize' ? 'resize' : (isActuallyFree ? 'move-free' : 'move-flow');
    const rect = img.getBoundingClientRect();
    const startW = Math.max(24, rect.width / zoomScale);
    const startH = Math.max(24, rect.height / zoomScale);

    setActiveImageNode(img);
    pushImageHistory(img);

    imageDragSessionRef.current = {
      type: effectiveType,
      handle,
      img,
      startX: e.clientX,
      startY: e.clientY,
      startWidth: startW,
      startHeight: startH,
      aspectRatio: startW / Math.max(1, startH),
      aspectLocked: img.getAttribute('data-aspect-locked') !== 'false',
      startLeft: parseFloat(img.style.left) || img.offsetLeft || 0,
      startTop: parseFloat(img.style.top) || img.offsetTop || 0,
      pageEl,
      zoomScale,
      hasMoved: false,
      dropTargetBlock: null,
      dropPosition: 'after',
    };
  }, [docState.zoom, editorRef, isReadMode, imageToolMode]);

  useEffect(() => {
    const onPointerMove = (e: PointerEvent) => {
      const session = imageDragSessionRef.current;
      if (!session) return;

      const rawDx = e.clientX - session.startX;
      const rawDy = e.clientY - session.startY;
      if (!session.hasMoved && Math.hypot(rawDx, rawDy) < 4) return;
      session.hasMoved = true;

      const dx = rawDx / session.zoomScale;
      const dy = rawDy / session.zoomScale;
      const { img, pageEl } = session;

      if (session.type === 'resize') {
        const h = session.handle || 'se';
        const maxWidth = Math.max(80, pageEl.clientWidth - 16);
        const maxHeight = Math.max(80, pageEl.clientHeight - 16);
        let nextW = session.startWidth;
        let nextH = session.startHeight;

        if (h.includes('e')) nextW = session.startWidth + dx;
        if (h.includes('w')) nextW = session.startWidth - dx;
        if (h.includes('s')) nextH = session.startHeight + dy;
        if (h.includes('n')) nextH = session.startHeight - dy;

        nextW = Math.max(36, Math.min(maxWidth, nextW));
        nextH = Math.max(36, Math.min(maxHeight, nextH));

        const isCorner = h.length === 2;
        if (isCorner && session.aspectLocked) {
          nextH = Math.max(36, nextW / Math.max(0.1, session.aspectRatio));
          img.style.width = `${Math.round(nextW)}px`;
          img.style.height = `${Math.round(nextH)}px`;
        } else if (h === 'n' || h === 's') {
          img.style.height = `${Math.round(nextH)}px`;
        } else if (h === 'e' || h === 'w') {
          img.style.width = `${Math.round(nextW)}px`;
          if (session.aspectLocked) img.style.height = 'auto';
        } else {
          img.style.width = `${Math.round(nextW)}px`;
          img.style.height = `${Math.round(nextH)}px`;
        }
        img.style.maxWidth = '100%';
        updateActiveImageBox();
        return;
      }

      if (session.type === 'move-free') {
        const imgW = img.offsetWidth || 100;
        const imgH = img.offsetHeight || 100;
        const maxLeft = Math.max(0, pageEl.clientWidth - imgW);
        const maxTop = Math.max(0, pageEl.clientHeight - imgH);
        let nextLeft = Math.max(0, Math.min(maxLeft, session.startLeft + dx));
        let nextTop = Math.max(0, Math.min(maxTop, session.startTop + dy));

        // Smart Snap Lines to margins, page center & surrounding paragraphs (within 7px)
        const cs = window.getComputedStyle(pageEl);
        const padL = parseFloat(cs.paddingLeft) || 40;
        const padR = parseFloat(cs.paddingRight) || 40;
        const padT = parseFloat(cs.paddingTop) || 24;
        const padB = parseFloat(cs.paddingBottom) || 24;
        const pageCenterX = pageEl.clientWidth / 2;
        const pageCenterY = pageEl.clientHeight / 2;
        const snapThreshold = 7;

        let snappedVert: number | null = null;
        let snappedHoriz: number | null = null;

        const imgCenterX = nextLeft + imgW / 2;
        const imgCenterY = nextTop + imgH / 2;
        const rightEdgeLimit = pageEl.clientWidth - padR - imgW;

        if (Math.abs(imgCenterX - pageCenterX) <= snapThreshold) {
          nextLeft = pageCenterX - imgW / 2;
          snappedVert = pageCenterX;
        } else if (Math.abs(nextLeft - padL) <= snapThreshold) {
          nextLeft = padL;
          snappedVert = padL;
        } else if (Math.abs(nextLeft - rightEdgeLimit) <= snapThreshold) {
          nextLeft = rightEdgeLimit;
          snappedVert = pageEl.clientWidth - padR;
        }

        if (Math.abs(imgCenterY - pageCenterY) <= snapThreshold) {
          nextTop = pageCenterY - imgH / 2;
          snappedHoriz = pageCenterY;
        } else if (Math.abs(nextTop - padT) <= snapThreshold) {
          nextTop = padT;
          snappedHoriz = padT;
        } else if (Math.abs(nextTop + imgH - (pageEl.clientHeight - padB)) <= snapThreshold) {
          nextTop = pageEl.clientHeight - padB - imgH;
          snappedHoriz = pageEl.clientHeight - padB;
        }

        // Also snap to surrounding paragraphs/blocks inside the active page
        const pgRect = pageEl.getBoundingClientRect();
        const blockNodes = Array.from(
          pageEl.querySelectorAll('p, h1, h2, h3, h4, h5, h6, blockquote, table, div.word-para, .word-image-wrapper')
        ) as HTMLElement[];
        for (const blk of blockNodes) {
          if (blk === img || blk.contains(img)) continue;
          const bRect = blk.getBoundingClientRect();
          if (bRect.width < 8 || bRect.height < 6) continue;
          const blkLeft = (bRect.left - pgRect.left) / session.zoomScale;
          const blkRight = (bRect.right - pgRect.left) / session.zoomScale;
          const blkCenterX = (blkLeft + blkRight) / 2;
          const blkTop = (bRect.top - pgRect.top) / session.zoomScale;
          const blkBottom = (bRect.bottom - pgRect.top) / session.zoomScale;

          if (snappedVert === null) {
            if (Math.abs(nextLeft - blkLeft) <= snapThreshold) {
              nextLeft = blkLeft;
              snappedVert = blkLeft;
            } else if (Math.abs(nextLeft + imgW - blkRight) <= snapThreshold) {
              nextLeft = blkRight - imgW;
              snappedVert = blkRight;
            } else if (Math.abs(nextLeft + imgW / 2 - blkCenterX) <= snapThreshold) {
              nextLeft = blkCenterX - imgW / 2;
              snappedVert = blkCenterX;
            }
          }
          if (snappedHoriz === null) {
            if (Math.abs(nextTop - blkTop) <= snapThreshold) {
              nextTop = blkTop;
              snappedHoriz = blkTop;
            } else if (Math.abs(nextTop - blkBottom) <= snapThreshold) {
              nextTop = blkBottom;
              snappedHoriz = blkBottom;
            } else if (Math.abs(nextTop + imgH - blkTop) <= snapThreshold) {
              nextTop = blkTop - imgH;
              snappedHoriz = blkTop;
            }
          }
          if (snappedVert !== null && snappedHoriz !== null) break;
        }

        img.style.left = `${Math.round(nextLeft)}px`;
        img.style.top = `${Math.round(nextTop)}px`;
        img.style.cursor = 'grabbing';

        const ws = workspaceRef.current;
        if (ws && (snappedVert !== null || snappedHoriz !== null)) {
          const wsRect = ws.getBoundingClientRect();
          setSnapLines({
            verticalX: snappedVert !== null ? snappedVert * session.zoomScale : null,
            horizontalY: snappedHoriz !== null ? snappedHoriz * session.zoomScale : null,
            pageTop: pgRect.top - wsRect.top + ws.scrollTop,
            pageLeft: pgRect.left - wsRect.left + ws.scrollLeft,
            pageWidth: pgRect.width,
            pageHeight: pgRect.height,
          });
        } else {
          setSnapLines(null);
        }

        updateActiveImageBox();
        return;
      }

      if (session.type === 'move-flow') {
        const elements = document.elementsFromPoint(e.clientX, e.clientY);
        const hoveredEditor = elements.find((el) => el.getAttribute?.('data-doc-editor') === 'true') as HTMLElement | undefined;
        const targetEditor = hoveredEditor || pageEl;
        const candidateBlocks = (Array.from(targetEditor.children) as HTMLElement[]).filter(
          (child) => child !== img && !child.contains(img)
        );

        let closest: HTMLElement | null = null;
        let minDist = Infinity;
        let pos: 'before' | 'after' = 'after';

        for (const blk of candidateBlocks) {
          const rect = blk.getBoundingClientRect();
          const midY = rect.top + rect.height / 2;
          const dist = Math.abs(e.clientY - midY);
          if (dist < minDist) {
            minDist = dist;
            closest = blk;
            pos = e.clientY < midY ? 'before' : 'after';
          }
        }

        // Dynamic live text-wrapping reflow while dragging
        const movingEl = (img.closest('.word-image-wrapper') as HTMLElement) || img;
        if (closest && (closest !== session.lastLiveBlock || pos !== session.lastLivePos)) {
          session.lastLiveBlock = closest;
          session.lastLivePos = pos;
          if (closest.parentElement) {
            if (pos === 'before') {
              closest.parentElement.insertBefore(movingEl, closest);
            } else {
              closest.parentElement.insertBefore(movingEl, closest.nextSibling);
            }
            updateActiveImageBox();
          }
        } else if (!closest && hoveredEditor && hoveredEditor !== session.lastLiveBlock) {
          session.lastLiveBlock = hoveredEditor;
          session.lastLivePos = 'after';
          hoveredEditor.appendChild(movingEl);
          updateActiveImageBox();
        }

        const ws = workspaceRef.current;
        if (closest && ws) {
          const blkRect = closest.getBoundingClientRect();
          const wsRect = ws.getBoundingClientRect();
          session.dropTargetBlock = closest;
          session.dropPosition = pos;
          setDropIndicatorRect({
            top: (pos === 'before' ? blkRect.top : blkRect.bottom) - wsRect.top + ws.scrollTop,
            left: blkRect.left - wsRect.left + ws.scrollLeft,
            width: blkRect.width,
          });
        } else if (ws && hoveredEditor) {
          const edRect = hoveredEditor.getBoundingClientRect();
          const wsRect = ws.getBoundingClientRect();
          session.dropTargetBlock = hoveredEditor;
          session.dropPosition = 'after';
          setDropIndicatorRect({
            top: edRect.top - wsRect.top + ws.scrollTop + 20,
            left: edRect.left - wsRect.left + ws.scrollLeft + 20,
            width: Math.max(120, edRect.width - 40),
          });
        }
      }
    };
    const onPointerUp = () => {
      const session = imageDragSessionRef.current;
      if (!session) return;
      imageDragSessionRef.current = null;
      setDropIndicatorRect(null);
      setSnapLines(null);

      session.img.style.cursor = 'grab';

      if (session.hasMoved) {
        if (session.type === 'move-flow' && session.dropTargetBlock) {
          const movingEl = (session.img.closest('.word-image-wrapper') as HTMLElement) || session.img;
          if (session.dropTargetBlock.getAttribute('data-doc-editor') === 'true') {
            session.dropTargetBlock.appendChild(movingEl);
          } else if (session.dropTargetBlock.parentElement) {
            if (session.dropPosition === 'before') {
              session.dropTargetBlock.parentElement.insertBefore(movingEl, session.dropTargetBlock);
            } else {
              session.dropTargetBlock.parentElement.insertBefore(movingEl, session.dropTargetBlock.nextSibling);
            }
          }
        }
        const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === session.img.closest('[data-doc-editor="true"]')));
        syncLinkedDocumentFlow(pIdx, false);
        setTimeout(() => {
          updateActiveImageBox();
          emitActiveImageState(session.img);
        }, 30);
      }
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
    };
  }, [updateActiveImageBox, emitActiveImageState]);

  const handleMoveImage = (direction: 'up' | 'down') => {
    const img = activeImageNode || editorRef.current?.querySelector('img');
    if (!img) return;
    pushImageHistory(img);
    if (img.style.position === 'absolute') {
      const pageEl = img.closest('[data-doc-editor="true"]') as HTMLElement | null;
      const maxTop = pageEl ? Math.max(0, pageEl.clientHeight - img.offsetHeight) : 900;
      const curTop = parseFloat(img.style.top) || img.offsetTop || 0;
      img.style.top = `${Math.max(0, Math.min(maxTop, curTop + (direction === 'up' ? -25 : 25)))}px`;
      handleInput();
      setTimeout(() => {
        updateActiveImageBox();
        emitActiveImageState(img);
      }, 20);
      return;
    }
    const pageEditor = img.closest('[data-doc-editor="true"]') || editorRef.current;
    const parent = (img.parentElement && img.parentElement !== pageEditor) ? img.parentElement : img;
    if (direction === 'up' && parent.previousElementSibling) {
      parent.parentElement?.insertBefore(parent, parent.previousElementSibling);
    } else if (direction === 'down' && parent.nextElementSibling) {
      parent.parentElement?.insertBefore(parent.nextElementSibling, parent);
    }
    handleInput();
    setTimeout(() => {
      updateActiveImageBox();
      emitActiveImageState(img);
    }, 20);
  };

  const handleDeleteImage = () => {
    const img = activeImageNode || editorRef.current?.querySelector('img');
    if (img) {
      const parent = img.parentElement;
      img.remove();
      if (parent && parent.classList.contains('word-image-wrapper') && parent.childNodes.length === 0) {
        parent.remove();
      }
      handleInput();
      setActiveImageNode(null);
      setActiveImageBox(null);
      setImageToolMode('none');
      onActiveImageStateChange?.(null);
    }
  };

  // ===================== Interactive Shape Controls, Rotation, Bounds & Inline Text =====================
  const NON_TEXT_SHAPE_IDS = useMemo(
    () => new Set(['line-solid', 'arrow-left', 'arrow-right', 'arrow-double', 'connector-elbow', 'connector-curved', 'line-dashed']),
    []
  );

  const canShapeHoldText = useCallback((shapeEl: HTMLElement | null): boolean => {
    if (!shapeEl) return false;
    const shapeId = shapeEl.getAttribute('data-shape-type') || shapeEl.getAttribute('data-shape-id') || '';
    return !NON_TEXT_SHAPE_IDS.has(shapeId);
  }, [NON_TEXT_SHAPE_IDS]);

  const parseShapeRotationDeg = useCallback((shapeEl: HTMLElement | null): number => {
    if (!shapeEl) return 0;
    const attrVal = parseFloat(shapeEl.getAttribute('data-shape-rotate') || '');
    if (Number.isFinite(attrVal)) return Math.round(attrVal);
    const tr = shapeEl.style.transform || '';
    const match = tr.match(/rotate\(\s*(-?[\d.]+)deg\s*\)/i);
    if (match) {
      const parsed = parseFloat(match[1]);
      if (Number.isFinite(parsed)) return Math.round(parsed);
    }
    return 0;
  }, []);

  const applyShapeRotationDeg = useCallback((shapeEl: HTMLElement, rawDeg: number): number => {
    let norm = Math.round(rawDeg) % 360;
    if (norm > 180) norm -= 360;
    if (norm <= -180) norm += 360;
    if (Object.is(norm, -0)) norm = 0;
    shapeEl.setAttribute('data-shape-rotate', String(norm));
    shapeEl.style.transformOrigin = 'center center';
    shapeEl.style.transform = norm === 0 ? '' : `rotate(${norm}deg)`;
    return norm;
  }, []);

  const getShapePrintableBounds = useCallback((pageEl: HTMLElement) => {
    const cs = window.getComputedStyle(pageEl);
    const padLeft = Math.max(0, parseFloat(cs.paddingLeft) || paperMetrics.marginsPx.left || 0);
    const padRight = Math.max(0, parseFloat(cs.paddingRight) || paperMetrics.marginsPx.right || 0);
    const padTop = Math.max(0, parseFloat(cs.paddingTop) || Math.round(paperMetrics.bodyPaddingTopCm * CSS_PX_PER_CM) || 0);
    const padBottom = Math.max(0, parseFloat(cs.paddingBottom) || Math.round(paperMetrics.bodyPaddingBottomCm * CSS_PX_PER_CM) || 0);
    const pageW = Math.max(200, pageEl.clientWidth || paperMetrics.widthPx);
    const minLeft = padLeft;
    const maxRight = Math.max(minLeft + 80, pageW - padRight);
    const printableWidth = Math.max(80, maxRight - minLeft);
    const usableH = isWebMode
      ? Math.max(240, pageEl.clientHeight - padTop - padBottom)
      : Math.max(120, getUsablePageContentHeightPx(paperMetrics));
    const minTop = padTop;
    const maxBottom = minTop + usableH;
    return { minLeft, maxRight, printableWidth, minTop, maxBottom, usableH };
  }, [isWebMode, paperMetrics]);

  const clampFreeShapeToPrintableBounds = useCallback((shapeEl: HTMLElement, pageEl: HTMLElement, rawLeft: number, rawTop: number) => {
    const bounds = getShapePrintableBounds(pageEl);
    const sW = shapeEl.offsetWidth || 120;
    const sH = shapeEl.offsetHeight || 60;
    const deg = parseShapeRotationDeg(shapeEl);
    const rad = (deg * Math.PI) / 180;
    const aabbW = Math.abs(sW * Math.cos(rad)) + Math.abs(sH * Math.sin(rad));
    const aabbH = Math.abs(sW * Math.sin(rad)) + Math.abs(sH * Math.cos(rad));
    const halfExpandX = Math.max(0, (aabbW - sW) / 2);
    const halfExpandY = Math.max(0, (aabbH - sH) / 2);

    const minLeft = bounds.minLeft + halfExpandX;
    const maxLeft = Math.max(minLeft, bounds.maxRight - sW - halfExpandX);
    const minTop = bounds.minTop + halfExpandY;
    const maxTop = Math.max(minTop, bounds.maxBottom - sH - halfExpandY);

    return {
      left: Math.max(minLeft, Math.min(maxLeft, rawLeft)),
      top: Math.max(minTop, Math.min(maxTop, rawTop)),
      bounds,
    };
  }, [getShapePrintableBounds, parseShapeRotationDeg]);

  const updateActiveShapeBox = useCallback(() => {
    const ws = workspaceRef.current;
    const shapeEl = activeShapeNode;
    if (!ws || !shapeEl || !shapeEl.isConnected) {
      setActiveShapeBox(null);
      return;
    }
    const wsRect = ws.getBoundingClientRect();
    const sRect = shapeEl.getBoundingClientRect();
    const cs = window.getComputedStyle(shapeEl);
    const isFree = cs.position === 'absolute' || shapeEl.getAttribute('data-free-position') === 'true';
    const rotationDeg = parseShapeRotationDeg(shapeEl);
    const zoomScale = Math.max(0.25, (docState.zoom || 100) / 100);
    const unrotatedW = shapeEl.offsetWidth ? shapeEl.offsetWidth * zoomScale : sRect.width;
    const unrotatedH = shapeEl.offsetHeight ? shapeEl.offsetHeight * zoomScale : sRect.height;
    const centerX = sRect.left + sRect.width / 2 - wsRect.left + ws.scrollLeft;
    const centerY = sRect.top + sRect.height / 2 - wsRect.top + ws.scrollTop;

    setActiveShapeBox({
      top: centerY - unrotatedH / 2,
      left: centerX - unrotatedW / 2,
      width: unrotatedW,
      height: unrotatedH,
      rotationDeg,
      isFree,
      hasText: Boolean(shapeEl.querySelector('.word-shape-text')),
      canEditText: canShapeHoldText(shapeEl),
      fillColor: shapeEl.getAttribute('data-shape-fill') || '#eff6ff',
      strokeColor: shapeEl.getAttribute('data-shape-stroke') || '#2563eb',
      wrapMode: shapeEl.getAttribute('data-wrap-mode') || (isFree ? 'in-front' : 'inline'),
    });
  }, [activeShapeNode, canShapeHoldText, docState.zoom, parseShapeRotationDeg]);

  useEffect(() => {
    updateActiveShapeBox();
    if (!activeShapeNode) return;
    const handleRefresh = () => updateActiveShapeBox();
    window.addEventListener('resize', handleRefresh);
    return () => window.removeEventListener('resize', handleRefresh);
  }, [activeShapeNode, docState.zoom, docState.contentHtml, updateActiveShapeBox]);

  const activateShapeTextEditing = useCallback((shapeEl: HTMLDivElement | null) => {
    if (!shapeEl || isReadMode || !canShapeHoldText(shapeEl)) return;
    const visualEl = (shapeEl.querySelector('.word-shape-visual') as HTMLElement | null) || shapeEl;
    let textEl = shapeEl.querySelector('.word-shape-text') as HTMLElement | null;
    let insertedNew = false;

    if (!textEl) {
      insertedNew = true;
      const stroke = shapeEl.getAttribute('data-shape-stroke') || '#0f172a';
      const hasSvg = Boolean(visualEl.querySelector('svg'));
      visualEl.style.boxSizing = 'border-box';
      visualEl.style.overflow = 'hidden';

      textEl = document.createElement('div');
      textEl.className = 'word-shape-text';
      textEl.setAttribute('contenteditable', 'true');
      textEl.setAttribute('dir', 'rtl');

      if (hasSvg) {
        visualEl.style.position = 'relative';
        textEl.setAttribute(
          'style',
          `position:absolute;inset:14% 16%;display:flex;flex-direction:column;align-items:center;justify-content:center;width:68%;height:72%;max-width:100%;max-height:100%;margin:auto;outline:none;overflow:hidden;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;text-align:center;color:${stroke};font-weight:600;line-height:1.45;`
        );
      } else {
        if (!visualEl.style.display) {
          visualEl.style.display = 'flex';
          visualEl.style.alignItems = 'center';
          visualEl.style.justifyContent = 'center';
        }
        if (!visualEl.style.padding) {
          visualEl.style.padding = '8px 12px';
        }
        textEl.setAttribute(
          'style',
          `width:100%;max-width:100%;max-height:100%;outline:none;overflow:hidden;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;text-align:center;color:${stroke};font-weight:600;line-height:1.5;`
        );
      }
      textEl.textContent = 'اكتب النص...';
      visualEl.appendChild(textEl);
    } else {
      textEl.setAttribute('contenteditable', 'true');
      textEl.setAttribute('dir', textEl.getAttribute('dir') || 'rtl');
      textEl.style.boxSizing = 'border-box';
      textEl.style.overflowWrap = 'break-word';
      textEl.style.wordBreak = 'normal';
      textEl.style.maxWidth = '100%';
      textEl.style.unicodeBidi = 'isolate';
    }

    setActiveShapeNode(shapeEl);
    requestAnimationFrame(() => {
      if (!textEl || !textEl.isConnected) return;
      try {
        textEl.focus({ preventScroll: true });
        const sel = window.getSelection();
        if (sel) {
          const range = document.createRange();
          range.selectNodeContents(textEl);
          if (!insertedNew && textEl.textContent?.trim() !== 'اكتب النص...') {
            range.collapse(false);
          }
          sel.removeAllRanges();
          sel.addRange(range);
          saveExactRange();
        }
      } catch {}
      updateActiveShapeBox();
      if (insertedNew) {
        const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === shapeEl.closest('[data-doc-editor="true"]')));
        syncLinkedDocumentFlow(pIdx, false);
      }
    });
  }, [canShapeHoldText, isReadMode, saveExactRange, syncLinkedDocumentFlow, updateActiveShapeBox]);

  const handleRotateShape = useCallback((deg: number) => {
    const shapeEl = activeShapeNode;
    if (!shapeEl) return;
    applyShapeRotationDeg(shapeEl, deg);
    const isFree = window.getComputedStyle(shapeEl).position === 'absolute' || shapeEl.getAttribute('data-free-position') === 'true';
    if (isFree) {
      const pageEl = shapeEl.closest('[data-doc-editor="true"]') as HTMLElement | null;
      if (pageEl) {
        const clamped = clampFreeShapeToPrintableBounds(
          shapeEl,
          pageEl,
          parseFloat(shapeEl.style.left) || shapeEl.offsetLeft || 0,
          parseFloat(shapeEl.style.top) || shapeEl.offsetTop || 0
        );
        shapeEl.style.left = `${Math.round(clamped.left)}px`;
        shapeEl.style.top = `${Math.round(clamped.top)}px`;
      }
    }
    const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === shapeEl.closest('[data-doc-editor="true"]')));
    syncLinkedDocumentFlow(pIdx, false);
    setTimeout(() => updateActiveShapeBox(), 20);
  }, [activeShapeNode, applyShapeRotationDeg, clampFreeShapeToPrintableBounds, syncLinkedDocumentFlow, updateActiveShapeBox]);

  const handleAlignShape = useCallback((alignment: 'right' | 'center' | 'left') => {
    const shapeEl = activeShapeNode;
    if (!shapeEl) return;
    const isFree = window.getComputedStyle(shapeEl).position === 'absolute' || shapeEl.getAttribute('data-free-position') === 'true';
    if (isFree) {
      const pageEl = shapeEl.closest('[data-doc-editor="true"]') as HTMLElement | null;
      if (pageEl) {
        const bounds = getShapePrintableBounds(pageEl);
        const sW = shapeEl.offsetWidth || 120;
        const targetLeft =
          alignment === 'left'
            ? bounds.minLeft
            : alignment === 'center'
            ? bounds.minLeft + Math.max(0, (bounds.printableWidth - sW) / 2)
            : Math.max(bounds.minLeft, bounds.maxRight - sW);
        const clamped = clampFreeShapeToPrintableBounds(
          shapeEl,
          pageEl,
          targetLeft,
          parseFloat(shapeEl.style.top) || shapeEl.offsetTop || bounds.minTop
        );
        shapeEl.style.left = `${Math.round(clamped.left)}px`;
      }
    } else {
      shapeEl.style.margin = alignment === 'center' ? '12px auto' : alignment === 'right' ? '12px 0 12px auto' : '12px auto 12px 0';
    }
    const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === shapeEl.closest('[data-doc-editor="true"]')));
    syncLinkedDocumentFlow(pIdx, false);
    setTimeout(() => updateActiveShapeBox(), 20);
  }, [activeShapeNode, clampFreeShapeToPrintableBounds, getShapePrintableBounds, syncLinkedDocumentFlow, updateActiveShapeBox]);

  const handleWrapShape = useCallback((wrap: 'inline' | 'in-front') => {
    const shapeEl = activeShapeNode;
    if (!shapeEl) return;
    if (wrap === 'in-front') {
      const pageEl = shapeEl.closest('[data-doc-editor="true"]') as HTMLElement | null;
      const rawLeft = shapeEl.offsetLeft || 40;
      const rawTop = shapeEl.offsetTop || 40;
      shapeEl.setAttribute('data-free-position', 'true');
      shapeEl.setAttribute('data-wrap-mode', 'in-front');
      shapeEl.style.position = 'absolute';
      shapeEl.style.margin = '0';
      shapeEl.style.zIndex = '24';
      if (pageEl) {
        const clamped = clampFreeShapeToPrintableBounds(shapeEl, pageEl, rawLeft, rawTop);
        shapeEl.style.left = `${Math.round(clamped.left)}px`;
        shapeEl.style.top = `${Math.round(clamped.top)}px`;
      } else {
        shapeEl.style.left = `${Math.max(8, rawLeft)}px`;
        shapeEl.style.top = `${Math.max(8, rawTop)}px`;
      }
    } else {
      shapeEl.removeAttribute('data-free-position');
      shapeEl.setAttribute('data-wrap-mode', 'inline');
      shapeEl.style.position = 'relative';
      shapeEl.style.left = '';
      shapeEl.style.top = '';
      shapeEl.style.zIndex = '';
      shapeEl.style.margin = '12px auto';
    }
    const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === shapeEl.closest('[data-doc-editor="true"]')));
    syncLinkedDocumentFlow(pIdx, true);
    setTimeout(() => updateActiveShapeBox(), 25);
  }, [activeShapeNode, clampFreeShapeToPrintableBounds, syncLinkedDocumentFlow, updateActiveShapeBox]);

  const handleStyleShapeColor = useCallback((fill: string, stroke: string, textColor: string) => {
    const shapeEl = activeShapeNode;
    if (!shapeEl) return;
    const oldStroke = (shapeEl.getAttribute('data-shape-stroke') || '').toLowerCase();
    shapeEl.setAttribute('data-shape-fill', fill);
    shapeEl.setAttribute('data-shape-stroke', stroke);

    const visual = shapeEl.querySelector('.word-shape-visual') as HTMLElement | null;
    const svg = shapeEl.querySelector('svg');
    if (svg) {
      svg.querySelectorAll<SVGElement>('rect, circle, ellipse, polygon, polyline, line, path').forEach((node) => {
        const curStroke = (node.getAttribute('stroke') || '').toLowerCase();
        const curFill = (node.getAttribute('fill') || '').toLowerCase();
        if (curStroke && curStroke !== 'none') {
          node.setAttribute('stroke', stroke);
        }
        if (curFill && curFill !== 'none') {
          if (oldStroke && curFill === oldStroke) {
            node.setAttribute('fill', stroke);
          } else {
            node.setAttribute('fill', fill);
          }
        }
      });
    } else if (visual) {
      if (visual.style.background && visual.style.background.includes('gradient')) {
        visual.style.background = `linear-gradient(180deg, ${fill} 0%, ${fill} 100%)`;
      } else {
        visual.style.backgroundColor = fill;
      }
      if (visual.style.borderColor || visual.style.border) {
        visual.style.borderColor = stroke;
      }
      if (visual.style.borderRightColor) {
        visual.style.borderRightColor = stroke;
      }
      if (visual.style.boxShadow && visual.style.boxShadow.includes('inset')) {
        visual.style.boxShadow = `inset 0 0 0 4px ${fill}, inset 0 0 0 5.5px ${stroke}`;
      }
      const innerFrame = visual.firstElementChild as HTMLElement | null;
      if (innerFrame && !innerFrame.classList.contains('word-shape-text') && innerFrame.style.borderColor) {
        innerFrame.style.borderColor = stroke;
      }
    }
    const textEl = shapeEl.querySelector('.word-shape-text') as HTMLElement | null;
    if (textEl) {
      textEl.style.color = textColor;
    }
    const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === shapeEl.closest('[data-doc-editor="true"]')));
    syncLinkedDocumentFlow(pIdx, false);
    setTimeout(() => updateActiveShapeBox(), 20);
  }, [activeShapeNode, syncLinkedDocumentFlow, updateActiveShapeBox]);

  const handleMoveShape = useCallback((direction: 'up' | 'down') => {
    const shapeEl = activeShapeNode;
    if (!shapeEl) return;
    const isFree = window.getComputedStyle(shapeEl).position === 'absolute' || shapeEl.getAttribute('data-free-position') === 'true';
    if (isFree) {
      const pageEl = shapeEl.closest('[data-doc-editor="true"]') as HTMLElement | null;
      const curTop = parseFloat(shapeEl.style.top) || shapeEl.offsetTop || 0;
      const nextTop = curTop + (direction === 'up' ? -24 : 24);
      if (pageEl) {
        const clamped = clampFreeShapeToPrintableBounds(
          shapeEl,
          pageEl,
          parseFloat(shapeEl.style.left) || shapeEl.offsetLeft || 0,
          nextTop
        );
        shapeEl.style.top = `${Math.round(clamped.top)}px`;
      } else {
        shapeEl.style.top = `${Math.max(0, nextTop)}px`;
      }
    } else if (direction === 'up' && shapeEl.previousElementSibling) {
      shapeEl.parentElement?.insertBefore(shapeEl, shapeEl.previousElementSibling);
    } else if (direction === 'down' && shapeEl.nextElementSibling) {
      shapeEl.parentElement?.insertBefore(shapeEl.nextElementSibling, shapeEl);
    }
    const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === shapeEl.closest('[data-doc-editor="true"]')));
    syncLinkedDocumentFlow(pIdx, true);
    setTimeout(() => updateActiveShapeBox(), 25);
  }, [activeShapeNode, clampFreeShapeToPrintableBounds, syncLinkedDocumentFlow, updateActiveShapeBox]);

  const handleDeleteShape = useCallback(() => {
    const shapeEl = activeShapeNode;
    if (!shapeEl) return;
    const pageEditor = shapeEl.closest('[data-doc-editor="true"]') as HTMLElement | null;
    const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === pageEditor));
    const fallbackTarget = (shapeEl.nextElementSibling || shapeEl.previousElementSibling) as HTMLElement | null;
    shapeEl.remove();
    setActiveShapeNode(null);
    setActiveShapeBox(null);
    setShapeRotateReadout(null);

    if (pageEditor && pageEditor.children.length === 0) {
      const p = document.createElement('p');
      p.setAttribute('dir', 'rtl');
      p.innerHTML = '<br>';
      pageEditor.appendChild(p);
    }
    const caretTarget = fallbackTarget || (pageEditor?.firstElementChild as HTMLElement | null);
    if (caretTarget && document.contains(caretTarget)) {
      try {
        const sel = window.getSelection();
        const r = document.createRange();
        r.setStart(caretTarget, 0);
        r.collapse(true);
        sel?.removeAllRanges();
        sel?.addRange(r);
      } catch {}
    }
    syncLinkedDocumentFlow(pIdx, true);
  }, [activeShapeNode, syncLinkedDocumentFlow]);

  const insertShapeElement = useCallback((shapeHtmlOrId: string, pageIndex?: number) => {
    if (isReadMode) return null;
    const targetPageIdx = pageIndex ?? activeFocusedPageIdx;
    const targetPage = pageRefs.current[targetPageIdx] || editorRef.current;
    if (!targetPage) return null;
    const catalogItem = !shapeHtmlOrId.includes('<') ? getShapeCatalogItem(shapeHtmlOrId) : undefined;
    const uid = createShapeUid();
    const rawHtml = catalogItem ? catalogItem.generateHtml(uid) : shapeHtmlOrId;
    const host = document.createElement('div');
    host.innerHTML = rawHtml.trim();
    const shapeNode = host.querySelector('[data-editor-shape="true"], [data-word-shape="true"], .word-shape-wrapper') as HTMLDivElement | null;
    if (!shapeNode) return null;
    shapeNode.setAttribute('data-editor-shape', 'true');
    if (!shapeNode.getAttribute('data-shape-rotate')) {
      shapeNode.setAttribute('data-shape-rotate', '0');
    }

    const flowRoot = unwrapPageFlowContainer(targetPage);
    flowRoot.appendChild(shapeNode);
    const trailingP = document.createElement('p');
    trailingP.setAttribute('dir', 'rtl');
    trailingP.innerHTML = '<br>';
    flowRoot.appendChild(trailingP);

    setActiveImageNode(null);
    setActiveShapeNode(shapeNode);
    setActiveFocusedPageIdx(targetPageIdx);
    syncLinkedDocumentFlow(targetPageIdx, true);
    requestAnimationFrame(() => updateActiveShapeBox());
    return shapeNode;
  }, [activeFocusedPageIdx, editorRef, isReadMode, syncLinkedDocumentFlow, updateActiveShapeBox]);

  useEffect(() => {
    if (!activeShapeNode || isReadMode) return;
    const onKeyDownGlobal = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setActiveShapeNode(null);
        return;
      }
      if (e.key === 'Delete' || e.key === 'Backspace') {
        const activeEl = document.activeElement as HTMLElement | null;
        const selNode = window.getSelection()?.anchorNode;
        const selEl = selNode ? (selNode.nodeType === Node.ELEMENT_NODE ? (selNode as HTMLElement) : selNode.parentElement) : null;
        const textBoxEl = activeShapeNode.querySelector('.word-shape-text');
        const editingShapeText = Boolean(
          textBoxEl && ((activeEl && textBoxEl.contains(activeEl)) || (selEl && textBoxEl.contains(selEl)))
        );
        if (!editingShapeText && (!activeEl || activeEl === document.body || activeEl.closest('[data-doc-editor="true"]'))) {
          const isEditingOtherText = Boolean(
            selEl &&
            !activeShapeNode.contains(selEl) &&
            selEl.closest('p, li, td, th, h1, h2, h3, h4, h5, h6')
          );
          if (!isEditingOtherText) {
            e.preventDefault();
            handleDeleteShape();
          }
        }
      }
    };
    window.addEventListener('keydown', onKeyDownGlobal);
    return () => window.removeEventListener('keydown', onKeyDownGlobal);
  }, [activeShapeNode, isReadMode, handleDeleteShape]);

  const startShapeDragOrResize = useCallback((
    e: React.PointerEvent,
    type: 'move-free' | 'move-flow' | 'resize' | 'rotate',
    shapeEl: HTMLDivElement,
    handle?: 'nw' | 'ne' | 'sw' | 'se' | 'n' | 's' | 'w' | 'e'
  ) => {
    if (isReadMode) return;
    e.preventDefault();
    e.stopPropagation();
    try {
      (e.currentTarget as HTMLElement)?.setPointerCapture?.(e.pointerId);
    } catch {}

    const pageEl = (shapeEl.closest('[data-doc-editor="true"]') as HTMLElement) || editorRef.current;
    if (!pageEl) return;

    const zoomScale = Math.max(0.25, (docState.zoom || 100) / 100);
    const cs = window.getComputedStyle(shapeEl);
    const isActuallyFree = cs.position === 'absolute' || shapeEl.getAttribute('data-free-position') === 'true';
    const effectiveType =
      type === 'rotate'
        ? 'rotate'
        : type === 'resize'
        ? 'resize'
        : (isActuallyFree ? 'move-free' : 'move-flow');
    const rect = shapeEl.getBoundingClientRect();
    const visualEl = shapeEl.querySelector('.word-shape-visual') as HTMLElement | null;
    const visualRect = visualEl?.getBoundingClientRect();
    const unrotatedW = shapeEl.offsetWidth || Math.max(48, rect.width / zoomScale);
    const unrotatedH = shapeEl.offsetHeight || Math.max(18, rect.height / zoomScale);
    const unrotatedVisualH = visualEl?.offsetHeight || Math.max(18, (visualRect?.height || rect.height) / zoomScale);
    const centerX = rect.left + rect.width / 2;
    const centerY = rect.top + rect.height / 2;
    const startAngleDeg = (Math.atan2(e.clientY - centerY, e.clientX - centerX) * 180) / Math.PI;
    const startRotateDeg = parseShapeRotationDeg(shapeEl);

    setActiveShapeNode(shapeEl);
    setActiveImageNode(null);

    shapeDragSessionRef.current = {
      type: effectiveType,
      handle,
      shapeEl,
      visualEl,
      startX: e.clientX,
      startY: e.clientY,
      startWidth: Math.max(48, unrotatedW),
      startHeight: Math.max(18, unrotatedH),
      startVisualHeight: Math.max(18, unrotatedVisualH),
      startLeft: parseFloat(shapeEl.style.left) || shapeEl.offsetLeft || 0,
      startTop: parseFloat(shapeEl.style.top) || shapeEl.offsetTop || 0,
      centerX,
      centerY,
      startAngleDeg,
      startRotateDeg,
      pageEl,
      zoomScale,
      hasMoved: false,
      dropTargetBlock: null,
      dropPosition: 'after',
    };
  }, [docState.zoom, editorRef, isReadMode, parseShapeRotationDeg]);

  useEffect(() => {
    const onPointerMove = (e: PointerEvent) => {
      const session = shapeDragSessionRef.current;
      if (!session) return;

      const rawDx = e.clientX - session.startX;
      const rawDy = e.clientY - session.startY;
      if (!session.hasMoved && Math.hypot(rawDx, rawDy) < 4) return;
      session.hasMoved = true;

      const dx = rawDx / session.zoomScale;
      const dy = rawDy / session.zoomScale;
      const { shapeEl, visualEl, pageEl } = session;

      if (session.type === 'rotate') {
        const cX = session.centerX ?? session.startX;
        const cY = session.centerY ?? session.startY;
        const currentAngle = (Math.atan2(e.clientY - cY, e.clientX - cX) * 180) / Math.PI;
        let nextDeg = (session.startRotateDeg ?? 0) + (currentAngle - (session.startAngleDeg ?? 0));
        if (e.shiftKey) {
          nextDeg = Math.round(nextDeg / 15) * 15;
        }
        const appliedDeg = applyShapeRotationDeg(shapeEl, nextDeg);
        const isFree = window.getComputedStyle(shapeEl).position === 'absolute' || shapeEl.getAttribute('data-free-position') === 'true';
        if (isFree) {
          const clamped = clampFreeShapeToPrintableBounds(
            shapeEl,
            pageEl,
            parseFloat(shapeEl.style.left) || shapeEl.offsetLeft || 0,
            parseFloat(shapeEl.style.top) || shapeEl.offsetTop || 0
          );
          shapeEl.style.left = `${Math.round(clamped.left)}px`;
          shapeEl.style.top = `${Math.round(clamped.top)}px`;
        }
        setShapeRotateReadout(appliedDeg);
        updateActiveShapeBox();
        return;
      }

      if (session.type === 'resize') {
        const h = session.handle || 'se';
        const bounds = getShapePrintableBounds(pageEl);
        const isFree = window.getComputedStyle(shapeEl).position === 'absolute' || shapeEl.getAttribute('data-free-position') === 'true';
        const maxWidth = Math.max(80, bounds.printableWidth);
        const maxHeight = Math.max(60, bounds.usableH);
        let nextW = session.startWidth;
        let nextH = session.startVisualHeight;

        if (h.includes('e')) nextW = session.startWidth + dx;
        if (h.includes('w')) nextW = session.startWidth - dx;
        if (h.includes('s')) nextH = session.startVisualHeight + dy;
        if (h.includes('n')) nextH = session.startVisualHeight - dy;

        nextW = Math.max(48, Math.min(maxWidth, nextW));
        nextH = Math.max(16, Math.min(maxHeight, nextH));

        if (h.includes('e') || h.includes('w')) {
          shapeEl.style.width = `${Math.round(nextW)}px`;
          shapeEl.style.maxWidth = '100%';
          if (isFree && h.includes('w')) {
            const nextLeft = session.startLeft + (session.startWidth - nextW);
            const clamped = clampFreeShapeToPrintableBounds(shapeEl, pageEl, nextLeft, parseFloat(shapeEl.style.top) || session.startTop);
            shapeEl.style.left = `${Math.round(clamped.left)}px`;
          }
        }
        if (h.includes('n') || h.includes('s')) {
          const svg = shapeEl.querySelector('svg');
          const hasText = Boolean(shapeEl.querySelector('.word-shape-text'));
          if (svg) {
            svg.style.height = `${Math.round(nextH)}px`;
            svg.style.width = '100%';
            svg.setAttribute('preserveAspectRatio', 'none');
          } else if (visualEl) {
            if (hasText) {
              visualEl.style.minHeight = `${Math.round(nextH)}px`;
            } else {
              visualEl.style.height = `${Math.round(nextH)}px`;
            }
          }
          if (isFree && h.includes('n')) {
            const nextTop = session.startTop + (session.startVisualHeight - nextH);
            const clamped = clampFreeShapeToPrintableBounds(shapeEl, pageEl, parseFloat(shapeEl.style.left) || session.startLeft, nextTop);
            shapeEl.style.top = `${Math.round(clamped.top)}px`;
          }
        }
        if (isFree) {
          const clamped = clampFreeShapeToPrintableBounds(
            shapeEl,
            pageEl,
            parseFloat(shapeEl.style.left) || session.startLeft,
            parseFloat(shapeEl.style.top) || session.startTop
          );
          shapeEl.style.left = `${Math.round(clamped.left)}px`;
          shapeEl.style.top = `${Math.round(clamped.top)}px`;
        }
        updateActiveShapeBox();
        return;
      }

      if (session.type === 'move-free') {
        const sW = shapeEl.offsetWidth || 120;
        const clamped = clampFreeShapeToPrintableBounds(
          shapeEl,
          pageEl,
          session.startLeft + dx,
          session.startTop + dy
        );
        let nextLeft = clamped.left;
        const nextTop = clamped.top;

        const pageCenterX = clamped.bounds.minLeft + clamped.bounds.printableWidth / 2;
        const snapThreshold = 7;
        let snappedVert: number | null = null;
        if (Math.abs(nextLeft + sW / 2 - pageCenterX) <= snapThreshold) {
          const snappedClamped = clampFreeShapeToPrintableBounds(shapeEl, pageEl, pageCenterX - sW / 2, nextTop);
          nextLeft = snappedClamped.left;
          snappedVert = pageCenterX;
        }
        shapeEl.style.left = `${Math.round(nextLeft)}px`;
        shapeEl.style.top = `${Math.round(nextTop)}px`;

        const ws = workspaceRef.current;
        const pgRect = pageEl.getBoundingClientRect();
        if (ws && snappedVert !== null) {
          const wsRect = ws.getBoundingClientRect();
          setSnapLines({
            verticalX: snappedVert * session.zoomScale,
            horizontalY: null,
            pageTop: pgRect.top - wsRect.top + ws.scrollTop,
            pageLeft: pgRect.left - wsRect.left + ws.scrollLeft,
            pageWidth: pgRect.width,
            pageHeight: pgRect.height,
          });
        } else {
          setSnapLines(null);
        }
        updateActiveShapeBox();
        return;
      }

      if (session.type === 'move-flow') {
        const elements = document.elementsFromPoint(e.clientX, e.clientY);
        const hoveredEditor = elements.find((el) => el.getAttribute?.('data-doc-editor') === 'true') as HTMLElement | undefined;
        const targetEditor = hoveredEditor || pageEl;
        const targetRoot = unwrapPageFlowContainer(targetEditor);
        const candidateBlocks = (Array.from(targetRoot.children) as HTMLElement[]).filter(
          (child) => child !== shapeEl && !child.contains(shapeEl)
        );

        let closest: HTMLElement | null = null;
        let minDist = Infinity;
        let pos: 'before' | 'after' = 'after';

        for (const blk of candidateBlocks) {
          const rect = blk.getBoundingClientRect();
          const midY = rect.top + rect.height / 2;
          const dist = Math.abs(e.clientY - midY);
          if (dist < minDist) {
            minDist = dist;
            closest = blk;
            pos = e.clientY < midY ? 'before' : 'after';
          }
        }

        if (closest && (closest !== session.lastLiveBlock || pos !== session.lastLivePos)) {
          session.lastLiveBlock = closest;
          session.lastLivePos = pos;
          if (closest.parentElement) {
            if (pos === 'before') {
              closest.parentElement.insertBefore(shapeEl, closest);
            } else {
              closest.parentElement.insertBefore(shapeEl, closest.nextSibling);
            }
            updateActiveShapeBox();
          }
        } else if (!closest && targetRoot && targetRoot !== session.lastLiveBlock) {
          session.lastLiveBlock = targetRoot;
          session.lastLivePos = 'after';
          targetRoot.appendChild(shapeEl);
          updateActiveShapeBox();
        }

        const ws = workspaceRef.current;
        if (closest && ws) {
          const blkRect = closest.getBoundingClientRect();
          const wsRect = ws.getBoundingClientRect();
          session.dropTargetBlock = closest;
          session.dropPosition = pos;
          setDropIndicatorRect({
            top: (pos === 'before' ? blkRect.top : blkRect.bottom) - wsRect.top + ws.scrollTop,
            left: blkRect.left - wsRect.left + ws.scrollLeft,
            width: blkRect.width,
          });
        }
      }
    };

    const onPointerUp = () => {
      const session = shapeDragSessionRef.current;
      if (!session) return;
      shapeDragSessionRef.current = null;
      setDropIndicatorRect(null);
      setSnapLines(null);
      setShapeRotateReadout(null);
      if (session.hasMoved) {
        const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === session.shapeEl.closest('[data-doc-editor="true"]')));
        syncLinkedDocumentFlow(pIdx, session.type !== 'rotate');
        setTimeout(() => updateActiveShapeBox(), 30);
      }
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
    };
  }, [applyShapeRotationDeg, clampFreeShapeToPrintableBounds, getShapePrintableBounds, syncLinkedDocumentFlow, updateActiveShapeBox]);

  // Listen to remote actions from WordRibbon (Insert / Table / Picture Tabs)
  useEffect(() => {
    if (!lastAction) return;
    if (lastAction.id && lastHandledActionIdRef.current === lastAction.id) return;
    if (lastAction.id) lastHandledActionIdRef.current = lastAction.id;
    const { type, action, value } = lastAction;

    if (type === 'table') {
      const tbl = activeTableNode || (editorRef.current?.querySelector('table') as HTMLTableElement | null);
      switch (action) {
        case 'insertRowAbove': handleAddRow('above'); break;
        case 'insertRowBelow': handleAddRow('below'); break;
        case 'insertColRight': handleAddColumn('right'); break;
        case 'insertColLeft': handleAddColumn('left'); break;
        case 'deleteRow': handleDeleteRow(); break;
        case 'deleteCol': handleDeleteColumn(); break;
        case 'deleteTable': handleDeleteTable(); break;
        case 'cellWidthPlus': handleAdjustCellWidth(25); break;
        case 'cellWidthMinus': handleAdjustCellWidth(-25); break;
        case 'cellHeightPlus': handleAdjustCellHeight(10); break;
        case 'cellHeightMinus': handleAdjustCellHeight(-10); break;
        case 'distributeCols': handleDistributeCols(); break;
        case 'distributeRows': handleDistributeRows(); break;
        case 'setCellBg': handleSetCellBg(value || '#f1f5f9'); break;
        case 'setTableBorder': handleSetTableBorder((value as any) || 'all'); break;
        case 'customBorder': handleCustomTableBorder(value); break;
        case 'setTableBorderColor': handleSetTableBorderColor(value || '#334155'); break;
        case 'setEvenRowBg': handleSetEvenRowBgColor(value || '#f8fafc'); break;
        case 'setTableCellAlign': handleSetTableCellAlignment((value as any) || 'right'); break;
        case 'toggleCellSelectMode': {
          const nextMode = !cellSelectionMode;
          setCellSelectionMode(nextMode);
          if (!nextMode) {
            setSelectedTableCells([]);
          } else if (activeCellNode) {
            cellSelectionAnchorRef.current = activeCellNode;
            setSelectedTableCells([activeCellNode]);
          }
          break;
        }
        case 'mergeCells': {
          if (!tbl) break;
          let cells = getSelectedCellsInTable(tbl, activeCellNode, selectedTableCells);
          if (cells.length < 2 && activeCellNode) {
            const nextSib = activeCellNode.nextElementSibling as HTMLTableCellElement | null;
            if (nextSib) {
              cells = [activeCellNode, nextSib];
            } else {
              const row = activeCellNode.parentElement as HTMLTableRowElement | null;
              const nextRow = row?.nextElementSibling as HTMLTableRowElement | null;
              const below = nextRow?.cells[Math.min(activeCellNode.cellIndex, Math.max(0, (nextRow?.cells.length || 1) - 1))] as HTMLTableCellElement | undefined;
              if (below) cells = [activeCellNode, below];
            }
          }
          if (cells.length >= 2) {
            const master = mergeTableCells(tbl, cells);
            if (master) {
              setActiveCellNode(master);
              setSelectedTableCells([master]);
              setCellSelectionMode(false);
              syncTableMutation(tbl, master);
            }
          }
          break;
        }
        case 'splitCells': {
          if (!tbl || !activeCellNode) break;
          let rows = 1;
          let cols = 2;
          if (value) {
            try {
              const parsed = JSON.parse(value);
              if (parsed.rows) rows = Number(parsed.rows);
              if (parsed.cols) cols = Number(parsed.cols);
            } catch {}
          }
          const resCell = splitTableCell(tbl, activeCellNode, rows, cols);
          if (resCell) {
            setActiveCellNode(resCell);
            setSelectedTableCells([]);
            syncTableMutation(tbl, resCell);
          }
          break;
        }
        case 'splitTable': {
          if (!tbl) break;
          const row = (activeCellNode?.parentElement as HTMLTableRowElement | null) || tbl.rows[tbl.rows.length - 1];
          if (row) {
            const splitRes = splitTableAtRow(tbl, row);
            if (splitRes) {
              syncTableMutation(tbl);
            }
          }
          break;
        }
        case 'setCellAlignment': {
          if (!tbl || !value) break;
          try {
            const parsed = JSON.parse(value) as { hAlign?: TableHAlign; vAlign?: TableVAlign };
            applyTableCellAlignment(tbl, activeCellNode, selectedTableCells, parsed.hAlign, parsed.vAlign);
            syncTableMutation(tbl);
          } catch {}
          break;
        }
        case 'toggleTextDirection': {
          if (!tbl) break;
          applyTableTextDirection(tbl, activeCellNode, selectedTableCells, 'toggle');
          syncTableMutation(tbl);
          break;
        }
        case 'setTableDirection': {
          if (!tbl) break;
          const dir = value === 'ltr' ? 'ltr' : 'rtl';
          tbl.setAttribute('dir', dir);
          tbl.style.direction = dir;
          syncTableMutation(tbl);
          break;
        }
        case 'applyTableStyle': {
          if (!tbl || !value) break;
          applyTableStylePreset(tbl, value);
          syncTableMutation(tbl);
          break;
        }
        case 'setShading': {
          if (!tbl || !value) break;
          try {
            const parsed = JSON.parse(value) as {
              target: 'cell' | 'row' | 'header' | 'table' | 'evenRows';
              color: string;
            };
            applyTableShading(tbl, activeCellNode, selectedTableCells, parsed.target, parsed.color);
            syncTableMutation(tbl);
          } catch {}
          break;
        }
        case 'autoFitContents': {
          if (!tbl) break;
          applyTableAutoFit(tbl, 'contents');
          syncTableMutation(tbl);
          break;
        }
        case 'autoFitWindow': {
          if (!tbl) break;
          applyTableAutoFit(tbl, 'window');
          syncTableMutation(tbl);
          break;
        }
      }
    } else if (type === 'image') {
      const img = activeImageNode || editorRef.current?.querySelector('img');
      switch (action) {
        case 'resize': handleResizeImage(value || '50%'); break;
        case 'align': handleAlignImage((value as any) || 'center'); break;
        case 'wrap': handleWrapImage((value as any) || 'inline'); break;
        case 'toggleFree': {
          if (img) {
            const isCurrentlyFree = window.getComputedStyle(img).position === 'absolute' || img.getAttribute('data-free-position') === 'true';
            handleWrapImage(isCurrentlyFree ? 'inline' : 'in-front');
          }
          break;
        }
        case 'rotate': {
          if (img) {
            pushImageHistory(img);
            const cur = Number(img.getAttribute('data-rotation') || 0);
            const next = (cur + 90) % 360;
            applyImageFormatStylesToElement(img, { rotation: next });
            handleInput();
            setTimeout(() => {
              updateActiveImageBox();
              emitActiveImageState(img);
            }, 25);
          }
          break;
        }
        case 'flipH': {
          if (img) {
            pushImageHistory(img);
            const next = img.getAttribute('data-flip-h') !== 'true';
            applyImageFormatStylesToElement(img, { flipH: next });
            handleInput();
            setTimeout(() => {
              updateActiveImageBox();
              emitActiveImageState(img);
            }, 20);
          }
          break;
        }
        case 'flipV': {
          if (img) {
            pushImageHistory(img);
            const next = img.getAttribute('data-flip-v') !== 'true';
            applyImageFormatStylesToElement(img, { flipV: next });
            handleInput();
            setTimeout(() => {
              updateActiveImageBox();
              emitActiveImageState(img);
            }, 20);
          }
          break;
        }
        case 'toggleAspectLock': {
          if (img) {
            const locked = img.getAttribute('data-aspect-locked') !== 'false';
            img.setAttribute('data-aspect-locked', locked ? 'false' : 'true');
            updateActiveImageBox();
            emitActiveImageState(img);
          }
          break;
        }
        case 'shape': {
          if (img) {
            pushImageHistory(img);
            const sh = (value as ImageShapeType) || 'none';
            applyImageFormatStylesToElement(img, { shape: sh });
            handleInput();
            setTimeout(() => {
              updateActiveImageBox();
              emitActiveImageState(img);
            }, 20);
          }
          break;
        }
        case 'adjust': {
          if (img && value) {
            try {
              const patch = JSON.parse(value);
              applyImageFormatStylesToElement(img, patch);
              handleInput();
              emitActiveImageState(img);
            } catch {}
          }
          break;
        }
        case 'autoEnhance': {
          if (img) {
            pushImageHistory(img);
            applyImageFormatStylesToElement(img, {
              brightness: 112,
              contrast: 116,
              saturation: 114,
              curvePreset: 'vivid',
            });
            handleInput();
            emitActiveImageState(img);
          }
          break;
        }
        case 'shadow': {
          if (img && value) {
            try {
              const patch = JSON.parse(value);
              applyImageFormatStylesToElement(img, patch);
              handleInput();
              emitActiveImageState(img);
            } catch {}
          }
          break;
        }
        case 'border': {
          if (img && value) {
            try {
              const patch = JSON.parse(value);
              applyImageFormatStylesToElement(img, patch);
              handleInput();
              emitActiveImageState(img);
            } catch {}
          }
          break;
        }
        case 'bgFill': {
          if (img) {
            applyImageFormatStylesToElement(img, { bgFill: value || 'transparent' });
            handleInput();
            emitActiveImageState(img);
          }
          break;
        }
        case 'removeBg': {
          void handleSmartRemoveBg();
          break;
        }
        case 'toggleBgPreview': {
          if (img) {
            const next = img.getAttribute('data-hide-bg-preview') !== 'true';
            img.setAttribute('data-hide-bg-preview', next ? 'true' : 'false');
            updateActiveImageBox();
            emitActiveImageState(img);
          }
          break;
        }
        case 'toolMode': {
          const nextMode = (value as ImageInteractiveToolMode) || 'none';
          setImageToolMode(nextMode);
          setPolygonPoints([]);
          setCropBounds({ top: 6, right: 6, bottom: 6, left: 6 });
          if (img) emitActiveImageState(img, nextMode);
          break;
        }
        case 'brushConfig': {
          if (value) {
            try {
              const cfg = JSON.parse(value);
              const nextSize = cfg.brushSize ?? brushSize;
              const nextHard = cfg.brushHardness ?? brushHardness;
              if (cfg.brushSize !== undefined) setBrushSize(nextSize);
              if (cfg.brushHardness !== undefined) setBrushHardness(nextHard);
              if (img) emitActiveImageState(img, imageToolMode, nextSize, nextHard);
            } catch {}
          }
          break;
        }
        case 'applyTool': {
          void handleApplyInteractiveTool();
          break;
        }
        case 'cancelTool': {
          setImageToolMode('none');
          setPolygonPoints([]);
          if (img) emitActiveImageState(img, 'none');
          break;
        }
        case 'imageUndo': handleImageUndo(); break;
        case 'imageRedo': handleImageRedo(); break;
        case 'moveUp': handleMoveImage('up'); break;
        case 'moveDown': handleMoveImage('down'); break;
        case 'layerUp':
        case 'layerDown': {
          if (img) {
            pushImageHistory(img);
            const curZ = Number(img.style.zIndex || img.getAttribute('data-z-index') || (img.style.position === 'absolute' ? 25 : 10));
            const nextZ = action === 'layerUp' ? Math.min(80, curZ + 5) : Math.max(1, curZ - 5);
            if (!img.style.position || img.style.position === 'static') {
              img.style.position = 'relative';
            }
            img.style.zIndex = String(nextZ);
            img.setAttribute('data-z-index', String(nextZ));
            const pIdx = Math.max(0, pageRefs.current.findIndex((p) => p === img.closest('[data-doc-editor="true"]')));
            syncLinkedDocumentFlow(pIdx, false);
            setTimeout(() => {
              updateActiveImageBox();
              emitActiveImageState(img);
            }, 20);
          }
          break;
        }
        case 'moveToPage': {
          const idx = parseInt(value || '0', 10);
          if (!isNaN(idx)) handleMoveImageToPage(idx);
          break;
        }
        case 'delete': handleDeleteImage(); break;
      }
    } else if (type === 'shape') {
      switch (action) {
        case 'insertElement': {
          if (value) insertShapeElement(value);
          break;
        }
        case 'inserted': {
          if (value) {
            setTimeout(() => {
              for (let i = 0; i < pageRefs.current.length; i++) {
                const pEl = pageRefs.current[i];
                const insertedEl = pEl?.querySelector(`[data-shape-uid="${value}"]`) as HTMLDivElement | null;
                if (insertedEl) {
                  setActiveImageNode(null);
                  setActiveShapeNode(insertedEl);
                  setActiveFocusedPageIdx(i);
                  syncLinkedDocumentFlow(i, false);
                  try {
                    insertedEl.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
                  } catch {}
                  const shapeText = insertedEl.querySelector('.word-shape-text') as HTMLElement | null;
                  if (shapeText) {
                    try {
                      shapeText.focus({ preventScroll: true });
                      const sel = window.getSelection();
                      const r = document.createRange();
                      r.selectNodeContents(shapeText);
                      r.collapse(false);
                      sel?.removeAllRanges();
                      sel?.addRange(r);
                    } catch {}
                  }
                  break;
                }
              }
            }, 45);
          }
          break;
        }
        case 'editText': activateShapeTextEditing(activeShapeNode); break;
        case 'rotate': {
          const deg = parseFloat(value || '0');
          if (!Number.isNaN(deg)) handleRotateShape(deg);
          break;
        }
        case 'align': handleAlignShape((value as 'right' | 'center' | 'left') || 'center'); break;
        case 'wrap': handleWrapShape((value as 'inline' | 'in-front') || 'inline'); break;
        case 'moveUp': handleMoveShape('up'); break;
        case 'moveDown': handleMoveShape('down'); break;
        case 'delete': handleDeleteShape(); break;
      }
    } else if (type === 'selectAll' || action === 'selectAll') {
      handleSelectAllText();
    } else if (action === 'copy') {
      handleCopySelection();
    } else if (action === 'cut') {
      handleCutSelection();
    } else if (action === 'paste') {
      handlePasteClipboard();
    } else if (action === 'deleteSelection') {
      handleDeleteSelection();
    } else if (action === 'clearFormatting' || action === 'removeFormat') {
      clearFormattingInParagraphs(docState.lineSpacing || 1.6);
      handleInput();
    } else if (type === 'hyperlink') {
      if (action === 'save' && value) {
        try {
          const parsed = JSON.parse(value) as { data: WordHyperlinkData; isEditing?: boolean };
          const linkData = parsed?.data;
          if (!linkData) return;

          const existingAnchor = parsed.isEditing
            ? (activeLinkNodeRef.current?.isConnected ? activeLinkNodeRef.current : findAnchorAtSelectionOrTarget())
            : null;

          if (existingAnchor) {
            const ok = applyHyperlinkAttributesToElement(existingAnchor, linkData);
            if (ok) {
              const hostBody = existingAnchor.closest('[data-word-target="body"]') as HTMLElement | null;
              const pageIdx = hostBody ? pageRefs.current.findIndex((el) => el === hostBody) : activeFocusedPageIdxRef.current;
              updateActiveLinkPopover(existingAnchor);
              syncLinkedDocumentFlow(pageIdx >= 0 ? pageIdx : 0, true);
            }
            return;
          }

          const anchorHtml = buildHyperlinkAnchorHtml(linkData);
          if (!anchorHtml) return;

          const targetPageIdx = Math.max(0, Math.min(activeFocusedPageIdxRef.current, Math.max(0, unifiedPagesRef.current.length - 1)));
          const pageEl = pageRefs.current[targetPageIdx] || editorRef.current;
          if (!pageEl) return;

          pageEl.focus({ preventScroll: true });
          const sel = window.getSelection();
          let range: Range | null = null;
          if (savedSelectionRef.current && pageEl.contains(savedSelectionRef.current.startContainer)) {
            range = savedSelectionRef.current.cloneRange();
          } else if (sel && sel.rangeCount > 0 && pageEl.contains(sel.getRangeAt(0).startContainer)) {
            range = sel.getRangeAt(0).cloneRange();
          }

          const temp = document.createElement('div');
          temp.innerHTML = anchorHtml;
          const newAnchor = temp.firstElementChild as HTMLAnchorElement | null;
          if (!newAnchor) return;

          if (range) {
            range.deleteContents();
            range.insertNode(newAnchor);
            const afterSpace = document.createTextNode(' ');
            newAnchor.after(afterSpace);
            if (sel) {
              const nextR = document.createRange();
              nextR.setStartAfter(afterSpace);
              nextR.collapse(true);
              sel.removeAllRanges();
              sel.addRange(nextR);
            }
          } else {
            const p = document.createElement('p');
            p.setAttribute('dir', docState.direction === 'ltr' ? 'ltr' : 'rtl');
            p.appendChild(newAnchor);
            pageEl.appendChild(p);
          }

          saveExactRange();
          updateActiveLinkPopover(newAnchor);
          syncLinkedDocumentFlow(targetPageIdx, true);
        } catch (err) {
          console.warn('Hyperlink save action failed:', err);
        }
      } else if (action === 'remove') {
        handleRemoveActiveHyperlink();
      } else if (action === 'navigateInternal' && value) {
        const cleanId = value.replace(/^#/, '');
        const pageMatch = cleanId.match(/^word-page-(\d+)$/i);
        if (pageMatch) {
          const idx = Math.max(0, Math.min(pageRefs.current.length - 1, Number(pageMatch[1]) - 1));
          const pageEl = pageRefs.current[idx];
          if (pageEl) {
            pageEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
            pageEl.focus({ preventScroll: true });
          }
          return;
        }
        const byId = document.getElementById(cleanId);
        if (byId) {
          byId.scrollIntoView({ behavior: 'smooth', block: 'center' });
          const origBg = byId.style.backgroundColor;
          byId.style.transition = 'background-color 250ms ease';
          byId.style.backgroundColor = 'rgba(251, 191, 36, 0.35)';
          setTimeout(() => {
            byId.style.backgroundColor = origBg;
          }, 1400);
          return;
        }
        // Fallback: search headings/paragraphs matching the slug text inside document pages
        const slugText = cleanId.replace(/^(heading|para|bookmark)-\d+-/i, '').replace(/-/g, ' ').trim();
        if (slugText) {
          for (const pageEl of pageRefs.current) {
            if (!pageEl) continue;
            const matchEl = Array.from(pageEl.querySelectorAll('h1,h2,h3,h4,h5,h6,p') as NodeListOf<HTMLElement>).find((node) =>
              (node.textContent || '').replace(/\s+/g, ' ').includes(slugText.slice(0, 12))
            );
            if (matchEl) {
              matchEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
              const origBg = matchEl.style.backgroundColor;
              matchEl.style.transition = 'background-color 250ms ease';
              matchEl.style.backgroundColor = 'rgba(251, 191, 36, 0.35)';
              setTimeout(() => {
                matchEl.style.backgroundColor = origBg;
              }, 1400);
              break;
            }
          }
        }
      }
    } else if (type === 'proofread' && action === 'fixSplitWords') {
      handleFixAllSplitArabicWords();
    } else if (type === 'aiApply' && value) {
      let parsedPayload: { html?: string; rawText?: string; targetPageIndex?: number } = {};
      try {
        parsedPayload = JSON.parse(value);
      } catch {
        parsedPayload = { html: value, rawText: value };
      }
      const lineSpacingVal = docState.lineSpacing || 1.6;
      const fallbackDir: 'rtl' | 'ltr' = docState.direction === 'ltr' ? 'ltr' : 'rtl';
      const normalizedHtml =
        normalizeCanvaImportedHtml(parsedPayload.html || '', lineSpacingVal) ||
        parsedPayload.html ||
        '';
      const rawText = parsedPayload.rawText || '';
      const { nodes, hasBlocks } = sanitizeAndFormatPastedNodes(normalizedHtml, rawText);

      if (action === 'replaceDocument') {
        const page0 = pageRefs.current[0] || editorRef.current;
        if (page0) {
          handleDeselectAll();
          page0.innerHTML = normalizedHtml || '<p dir="rtl"><br></p>';
          for (let i = 1; i < pageRefs.current.length; i++) {
            const p = pageRefs.current[i];
            if (p) p.innerHTML = '';
          }
          normalizeEditorListsDirection(page0, fallbackDir);
          page0.focus({ preventScroll: true });
          const sel = window.getSelection();
          if (sel) {
            try {
              const r = document.createRange();
              r.selectNodeContents(page0);
              r.collapse(false);
              sel.removeAllRanges();
              sel.addRange(r);
              savedSelectionRef.current = r.cloneRange();
            } catch {}
          }
          cleanedPageCacheRef.current.clear();
          forceDomReflowSyncRef.current = true;
          syncLinkedDocumentFlow(0, true, []);
          requestAnimationFrame(() => {
            window.dispatchEvent(new CustomEvent('word-force-reflow-pagination', { detail: { pageIndex: 0 } }));
          });
        }
      } else if (action === 'replacePage') {
        const safeTotalPages = Math.max(1, unifiedPages.length);
        const requestedIdx =
          typeof parsedPayload.targetPageIndex === 'number' && Number.isFinite(parsedPayload.targetPageIndex)
            ? parsedPayload.targetPageIndex
            : activeFocusedPageIdx;
        const targetPageIdx = Math.max(0, Math.min(Math.floor(requestedIdx), safeTotalPages - 1));
        const targetPage =
          pageRefs.current[targetPageIdx] ||
          (targetPageIdx === 0 ? editorRef.current : null) ||
          editorRef.current;

        if (targetPage) {
          handleDeselectAll();
          targetPage.innerHTML = normalizedHtml || '<p dir="rtl"><br></p>';
          normalizeEditorListsDirection(targetPage, fallbackDir);
          targetPage.focus({ preventScroll: true });
          const sel = window.getSelection();
          if (sel) {
            try {
              const r = document.createRange();
              r.selectNodeContents(targetPage);
              r.collapse(false);
              sel.removeAllRanges();
              sel.addRange(r);
              savedSelectionRef.current = r.cloneRange();
            } catch {}
          }
          setActiveFocusedPageIdx(targetPageIdx);
          cleanedPageCacheRef.current.delete(targetPageIdx);
          forceDomReflowSyncRef.current = true;
          if (safeTotalPages > 1) {
            const isolatedBreaks = Array.from({ length: safeTotalPages }, (_, i) => Boolean(manualBreakAfter[i]));
            if (targetPageIdx > 0) isolatedBreaks[targetPageIdx - 1] = true;
            if (targetPageIdx < safeTotalPages - 1) isolatedBreaks[targetPageIdx] = true;
            syncLinkedDocumentFlow(targetPageIdx, true, isolatedBreaks);
          } else {
            syncLinkedDocumentFlow(0, true);
          }
          requestAnimationFrame(() => {
            window.dispatchEvent(new CustomEvent('word-force-reflow-pagination', { detail: { pageIndex: targetPageIdx } }));
          });
        }
      } else if (action === 'newPage') {
        const lastIdx = Math.max(0, unifiedPages.length - 1);
        const lastPage = pageRefs.current[lastIdx] || editorRef.current;
        if (lastPage && nodes.length > 0) {
          const flowRoot = ensureEditableBodyHasParagraph(lastPage);
          const breakDiv = document.createElement('div');
          breakDiv.setAttribute('style', 'page-break-after: always; break-after: page; height: 0px; margin: 0; padding: 0;');
          breakDiv.className = 'manual-page-break';
          breakDiv.setAttribute('data-manual-page-break', 'true');
          flowRoot.appendChild(breakDiv);
          let lastInserted: Node = breakDiv;
          for (const n of nodes) {
            if (n.nodeType === Node.TEXT_NODE) {
              const p = document.createElement('p');
              p.setAttribute('dir', fallbackDir);
              p.appendChild(n);
              flowRoot.appendChild(p);
              lastInserted = p;
            } else {
              flowRoot.appendChild(n);
              lastInserted = n;
            }
          }
          normalizeEditorListsDirection(lastPage, fallbackDir);
          const sel = window.getSelection();
          if (sel && lastPage.contains(lastInserted)) {
            try {
              const r = document.createRange();
              r.selectNodeContents(lastInserted);
              r.collapse(false);
              sel.removeAllRanges();
              sel.addRange(r);
              savedSelectionRef.current = r.cloneRange();
            } catch {}
          }
          cleanedPageCacheRef.current.delete(lastIdx);
          forceDomReflowSyncRef.current = true;
          syncLinkedDocumentFlow(lastIdx, true);
          requestAnimationFrame(() => {
            window.dispatchEvent(new CustomEvent('word-force-reflow-pagination', { detail: { pageIndex: lastIdx } }));
          });
        }
      } else if (nodes.length > 0) {
        // 'insert' or 'replace' directly inside the active page container
        let targetPageIdx = activeFocusedPageIdx;
        const liveSel = window.getSelection();
        const liveRange = liveSel && liveSel.rangeCount > 0 ? liveSel.getRangeAt(0) : null;
        const liveAnchorCheck = liveRange
          ? liveRange.startContainer.nodeType === Node.ELEMENT_NODE
            ? (liveRange.startContainer as HTMLElement)
            : liveRange.startContainer.parentElement
          : null;
        const isLiveInEditor = Boolean(liveAnchorCheck?.closest?.('[data-word-target="body"]'));
        const candidateRange =
          isLiveInEditor && liveRange
            ? liveRange
            : savedSelectionRef.current && document.contains(savedSelectionRef.current.startContainer)
            ? savedSelectionRef.current
            : null;

        if (candidateRange && document.contains(candidateRange.startContainer)) {
          const anchorEl =
            candidateRange.startContainer.nodeType === Node.ELEMENT_NODE
              ? (candidateRange.startContainer as HTMLElement)
              : candidateRange.startContainer.parentElement;
          const ownerPage = anchorEl?.closest('[data-doc-editor="true"]') as HTMLElement | null;
          if (ownerPage) {
            const idxAttr = parseInt(ownerPage.getAttribute('data-page-index') || '', 10);
            if (!Number.isNaN(idxAttr)) targetPageIdx = Math.max(0, idxAttr);
          }
        }

        const targetPage =
          pageRefs.current[targetPageIdx] ||
          (targetPageIdx === 0 ? editorRef.current : null) ||
          editorRef.current;

        if (targetPage) {
          const isCollapsedRange = !candidateRange || candidateRange.collapsed;
          const anchorEl = candidateRange
            ? candidateRange.startContainer.nodeType === Node.ELEMENT_NODE
              ? (candidateRange.startContainer as HTMLElement)
              : candidateRange.startContainer.parentElement
            : null;
          const activePara =
            (anchorEl?.closest('p, h1, h2, h3, h4, h5, h6, blockquote, li') as HTMLElement | null) ||
            (action === 'replaceParagraph'
              ? (targetPage.querySelector('p, h1, h2, h3, h4, h5, h6, blockquote, li') as HTMLElement | null)
              : null);

          if (
            (action === 'replaceParagraph' || (action === 'replace' && isCollapsedRange)) &&
            activePara &&
            targetPage.contains(activePara) &&
            activePara !== targetPage &&
            activePara.parentNode
          ) {
            const parent = activePara.parentNode;
            const frag = document.createDocumentFragment();
            let lastNode: Node | null = null;
            for (const n of nodes) {
              if (n.nodeType === Node.TEXT_NODE) {
                const p = document.createElement('p');
                p.setAttribute('dir', fallbackDir);
                p.appendChild(n);
                frag.appendChild(p);
                lastNode = p;
              } else {
                frag.appendChild(n);
                lastNode = n;
              }
            }
            parent.replaceChild(frag, activePara);
            normalizeEditorListsDirection(targetPage, fallbackDir);
            targetPage.focus({ preventScroll: true });
            const sel = window.getSelection();
            if (sel && lastNode && targetPage.contains(lastNode)) {
              try {
                const r = document.createRange();
                r.selectNodeContents(lastNode);
                r.collapse(false);
                sel.removeAllRanges();
                sel.addRange(r);
                savedSelectionRef.current = r.cloneRange();
              } catch {}
            }
            cleanedPageCacheRef.current.delete(targetPageIdx);
            forceDomReflowSyncRef.current = true;
            syncLinkedDocumentFlow(targetPageIdx, true);
            requestAnimationFrame(() => {
              window.dispatchEvent(new CustomEvent('word-force-reflow-pagination', { detail: { pageIndex: targetPageIdx } }));
            });
          } else {
            const restoredRange =
              candidateRange && targetPage.contains(candidateRange.startContainer)
                ? candidateRange.cloneRange()
                : null;
            if (restoredRange) {
              savedSelectionRef.current = restoredRange;
            }
            insertPastedNodesAtSelection(nodes, hasBlocks, targetPageIdx);
            normalizeEditorListsDirection(targetPage, fallbackDir);
            requestAnimationFrame(() => {
              window.dispatchEvent(new CustomEvent('word-force-reflow-pagination', { detail: { pageIndex: targetPageIdx } }));
            });
          }
        }
      }
    }
  }, [lastAction]);

  // Exact Dynamic Synchronization between Paper Page and Rulers
  const workspaceRef = useRef<HTMLDivElement>(null);
  const horizontalRulerRef = useRef<HTMLDivElement>(null);
  const cursorYRefs = useRef<Record<number, HTMLDivElement | null>>({});
  const cursorYLabelRefs = useRef<Record<number, HTMLSpanElement | null>>({});
  const activeCursorYPageRef = useRef<number | null>(null);
  const cursorXRef = useRef<HTMLDivElement | null>(null);
  const cursorXLabelRef = useRef<HTMLSpanElement | null>(null);
  const [pageRulerBoxes, setPageRulerBoxes] = useState<Array<{ topPx: number; heightPx: number }>>([]);
  
  const [pageBounds, setPageBounds] = useState<{
    top: number;
    right: number;
    left: number;
    width: number;
    height: number;
  }>({
    top: 0,
    right: 0,
    left: 0,
    width: 0,
    height: 0,
  });

  const scrollRafRef = useRef<number | null>(null);
  const mouseMoveRafRef = useRef<number | null>(null);

  const updateRulerAlignment = useCallback((scrollOnly = false) => {
    if (!docState.showRuler) return;
    const pageEl = document.getElementById('word-document-page');
    const ws = workspaceRef.current;
    const rulerEl = horizontalRulerRef.current;
    if (!pageEl || !ws) return;

    const pageRect = pageEl.getBoundingClientRect();
    const wsRect = ws.getBoundingClientRect();
    const rulerRect = rulerEl ? rulerEl.getBoundingClientRect() : wsRect;

    const computedRight = rulerEl 
      ? Math.round(rulerRect.right - pageRect.right) 
      : Math.max(0, Math.round(wsRect.right - pageRect.right));

    const nextTop = Math.round(pageRect.top - wsRect.top);
    const nextLeft = Math.max(0, Math.round(pageRect.left - wsRect.left));
    const nextWidth = Math.round(pageRect.width);
    const nextHeight = Math.round(pageRect.height);

    setPageBounds((prev) =>
      prev.top === nextTop &&
      prev.right === computedRight &&
      prev.left === nextLeft &&
      prev.width === nextWidth &&
      prev.height === nextHeight
        ? prev
        : {
            top: nextTop,
            right: computedRight,
            left: nextLeft,
            width: nextWidth,
            height: nextHeight,
          }
    );

    if (scrollOnly) return;

    const totalPagesCount = Math.max(1, unifiedPages.length);
    const nextBoxes: Array<{ topPx: number; heightPx: number }> = [];
    const fallbackH = pageHeightCm * CSS_PX_PER_CM * (docState.zoom / 100);
    const fallbackGap = showPageBreaks ? 0.2 * CSS_PX_PER_CM * (docState.zoom / 100) : 0;

    for (let i = 0; i < totalPagesCount; i++) {
      const targetEl = i === 0 ? pageEl : pageShellRefs.current[i] || document.getElementById(`word-document-page-${i}`);
      if (targetEl) {
        const r = targetEl.getBoundingClientRect();
        nextBoxes.push({
          topPx: Math.round((r.top - pageRect.top) * 10) / 10,
          heightPx: Math.round(r.height * 10) / 10,
        });
      } else {
        const prev = nextBoxes[i - 1];
        nextBoxes.push({
          topPx: Math.round((prev ? prev.topPx + prev.heightPx + fallbackGap : i * (fallbackH + fallbackGap)) * 10) / 10,
          heightPx: Math.round(fallbackH * 10) / 10,
        });
      }
    }

    setPageRulerBoxes((prev) => {
      if (
        prev.length === nextBoxes.length &&
        prev.every((b, idx) => b.topPx === nextBoxes[idx].topPx && b.heightPx === nextBoxes[idx].heightPx)
      ) {
        return prev;
      }
      return nextBoxes;
    });
  }, [docState.showRuler, unifiedPages.length, pageHeightCm, docState.zoom, showPageBreaks]);

  useEffect(() => {
    if (!docState.showRuler) return;
    updateRulerAlignment(false);
    let id2 = 0;
    const id1 = requestAnimationFrame(() => {
      updateRulerAlignment(false);
      id2 = requestAnimationFrame(() => {
        updateRulerAlignment(false);
      });
    });
    let lastWinW = typeof window !== 'undefined' ? window.innerWidth : 0;
    let resizeRaf: number | null = null;
    const handleResize = () => {
      // Ignore vertical-only viewport shrinks (e.g. mobile/virtual keyboard open/close) so rulers & margins never remeasure during typing
      const nextWinW = window.innerWidth;
      if (Math.abs(nextWinW - lastWinW) < 2) return;
      lastWinW = nextWinW;
      if (resizeRaf !== null) cancelAnimationFrame(resizeRaf);
      resizeRaf = requestAnimationFrame(() => {
        resizeRaf = null;
        updateRulerAlignment(false);
      });
    };
    window.addEventListener('resize', handleResize);
    return () => {
      cancelAnimationFrame(id1);
      if (id2) cancelAnimationFrame(id2);
      if (resizeRaf !== null) cancelAnimationFrame(resizeRaf);
      if (scrollRafRef.current !== null) cancelAnimationFrame(scrollRafRef.current);
      if (mouseMoveRafRef.current !== null) cancelAnimationFrame(mouseMoveRafRef.current);
      window.removeEventListener('resize', handleResize);
    };
  }, [
    updateRulerAlignment,
    docState.zoom,
    docState.paperSize,
    docState.orientation,
    docState.margins,
    docState.customMargins,
    (docState as any).marginTopBottom,
    (docState as any).marginLeftRight,
    paperMetrics.marginsCm.top,
    paperMetrics.marginsCm.bottom,
    paperMetrics.marginsCm.left,
    paperMetrics.marginsCm.right,
    paperMetrics.headerHeightCm,
    paperMetrics.footerHeightCm,
    docState.showRuler,
    showPageBreaks,
    pageWidthCm,
    pageHeightCm,
    unifiedPages.length,
    fontsVersion,
  ]);

  useEffect(() => {
    if (!docState.showRuler) return;
    const ws = workspaceRef.current;
    const pageEl = document.getElementById('word-document-page');
    const pagesWrapperEl = document.getElementById('pages-wrapper');
    if (!ws || !pageEl || typeof ResizeObserver === 'undefined') return;

    let lastWsWidth = Math.round(ws.clientWidth);
    let lastPageW = Math.round(pageEl.clientWidth);
    let lastPageH = Math.round(pageEl.clientHeight);
    let roRaf: number | null = null;

    const ro = new ResizeObserver(() => {
      const curWsW = Math.round(ws.clientWidth);
      const curPageW = Math.round(pageEl.clientWidth);
      const curPageH = Math.round(pageEl.clientHeight);
      // Ignore pure vertical height shifts of workspace (virtual keyboard open/close) when horizontal width & page dimensions are unchanged
      if (curWsW === lastWsWidth && curPageW === lastPageW && curPageH === lastPageH) {
        return;
      }
      lastWsWidth = curWsW;
      lastPageW = curPageW;
      lastPageH = curPageH;
      if (roRaf !== null) cancelAnimationFrame(roRaf);
      roRaf = requestAnimationFrame(() => {
        roRaf = null;
        updateRulerAlignment(false);
      });
    });
    ro.observe(ws);
    ro.observe(pageEl);
    if (pagesWrapperEl) ro.observe(pagesWrapperEl);
    return () => {
      if (roRaf !== null) cancelAnimationFrame(roRaf);
      ro.disconnect();
    };
  }, [docState.showRuler, updateRulerAlignment, unifiedPages.length]);

  useEffect(() => {
    const onForceReflow = (ev: Event) => {
      const customEv = ev as CustomEvent<{ pageIndex?: number }>;
      const targetIdx =
        typeof customEv?.detail?.pageIndex === 'number'
          ? customEv.detail.pageIndex
          : activeFocusedPageIdx;
      autoOverflowGuardRef.current.count = 0;
      forceDomReflowSyncRef.current = true;
      cleanedPageCacheRef.current.clear();
      requestAnimationFrame(() => {
        syncLinkedDocumentFlow(targetIdx, true);
        requestAnimationFrame(() => {
          updateRulerAlignment(false);
        });
      });
    };
    window.addEventListener('word-force-reflow-pagination', onForceReflow);
    return () => window.removeEventListener('word-force-reflow-pagination', onForceReflow);
  }, [activeFocusedPageIdx, syncLinkedDocumentFlow, updateRulerAlignment]);

  useEffect(() => {
    const onApplyNewspaperColumns = (ev: Event) => {
      if (isReadMode) return;
      const customEv = ev as CustomEvent<{ columns?: 1 | 2 | 3; selectionRange?: Range | null }>;
      const requestedCols = customEv?.detail?.columns;
      const columns: 1 | 2 | 3 = requestedCols === 3 ? 3 : requestedCols === 2 ? 2 : 1;

      const liveSel = window.getSelection();
      const liveRange = liveSel && liveSel.rangeCount > 0 ? liveSel.getRangeAt(0) : null;
      const detailRange = customEv?.detail?.selectionRange || null;
      const candidateRanges = [liveRange, detailRange, savedSelectionRef.current];

      let targetPageIdx = activeFocusedPageIdx;
      let matchedRange: Range | null = null;
      for (const cand of candidateRanges) {
        if (!cand) continue;
        try {
          const anchorEl =
            cand.commonAncestorContainer.nodeType === Node.ELEMENT_NODE
              ? (cand.commonAncestorContainer as HTMLElement)
              : cand.commonAncestorContainer.parentElement;
          const ownerPageEl = anchorEl?.closest('[data-doc-editor="true"]') as HTMLElement | null;
          if (ownerPageEl && document.contains(ownerPageEl)) {
            const idxAttr = ownerPageEl.getAttribute('data-page-index');
            const parsedIdx = idxAttr !== null ? parseInt(idxAttr, 10) : NaN;
            if (!Number.isNaN(parsedIdx)) {
              targetPageIdx = Math.max(0, parsedIdx);
            } else {
              const refIdx = pageRefs.current.indexOf(ownerPageEl);
              targetPageIdx = refIdx >= 0 ? refIdx : activeFocusedPageIdx;
            }
            matchedRange = cand.cloneRange();
            break;
          }
        } catch {}
      }

      const pageEl =
        pageRefs.current[targetPageIdx] ||
        (targetPageIdx === 0 ? editorRef.current : null) ||
        (document.querySelector('[data-doc-editor="true"]') as HTMLElement | null);
      if (!pageEl) return;

      // Clear any leftover transient caret markers across all mounted pages
      pageRefs.current.forEach((p) => {
        p?.querySelectorAll('[data-word-caret="1"]').forEach((m) => m.remove());
      });

      const savedRangeEdges = matchedRange
        ? {
            sc: matchedRange.startContainer,
            so: matchedRange.startOffset,
            ec: matchedRange.endContainer,
            eo: matchedRange.endOffset,
            collapsed: matchedRange.collapsed,
          }
        : null;

      const fallbackDir: 'rtl' | 'ltr' = docState.direction === 'ltr' ? 'ltr' : 'rtl';
      const result = applyNewspaperColumnsToEditorDom({
        pageEl,
        selectionRange: matchedRange,
        columns,
        fallbackDirection: fallbackDir,
      });

      if (!result.applied) return;

      normalizeEditorListsDirection(pageEl, fallbackDir);

      try {
        pageEl.focus({ preventScroll: true });
        const sel = window.getSelection();
        if (sel) {
          let restored = false;
          if (
            savedRangeEdges &&
            pageEl.contains(savedRangeEdges.sc) &&
            pageEl.contains(savedRangeEdges.ec)
          ) {
            try {
              const r = document.createRange();
              r.setStart(savedRangeEdges.sc, savedRangeEdges.so);
              r.setEnd(savedRangeEdges.ec, savedRangeEdges.eo);
              sel.removeAllRanges();
              sel.addRange(r);
              restored = true;
            } catch {}
          }
          if (!restored && (result.focusBlock || result.targetWrapper)) {
            const targetFocus = result.focusBlock || result.targetWrapper!;
            placeCaretAtLogicalOffset(targetFocus, 0, sel);
          }
        }
      } catch {}

      saveExactRange();
      autoOverflowGuardRef.current.count = 0;
      forceDomReflowSyncRef.current = true;
      cleanedPageCacheRef.current.clear();

      requestAnimationFrame(() => {
        syncLinkedDocumentFlow(targetPageIdx, true);
        requestAnimationFrame(() => {
          updateRulerAlignment(false);
        });
      });
    };

    window.addEventListener('word-apply-newspaper-columns', onApplyNewspaperColumns);
    return () => window.removeEventListener('word-apply-newspaper-columns', onApplyNewspaperColumns);
  }, [
    activeFocusedPageIdx,
    docState.direction,
    editorRef,
    isReadMode,
    placeCaretAtLogicalOffset,
    saveExactRange,
    syncLinkedDocumentFlow,
    updateRulerAlignment,
  ]);

  const hideRulerCursorIndicators = useCallback(() => {
    if (activeCursorYPageRef.current !== null) {
      const prevEl = cursorYRefs.current[activeCursorYPageRef.current];
      if (prevEl) prevEl.style.display = 'none';
      activeCursorYPageRef.current = null;
    }
    if (cursorXRef.current) {
      cursorXRef.current.style.display = 'none';
    }
  }, []);

  const handleWorkspaceMouseMove = useCallback((e: React.MouseEvent<HTMLDivElement>) => {
    if (!docState.showRuler) return;
    const clientX = e.clientX;
    const clientY = e.clientY;
    if (mouseMoveRafRef.current !== null) return;
    mouseMoveRafRef.current = requestAnimationFrame(() => {
      mouseMoveRafRef.current = null;
      const pageEl = document.getElementById('word-document-page');
      if (!pageEl) return;
      const totalPagesCount = Math.max(1, unifiedPages.length || 1);
      let matchedY: { pageIdx: number; cm: number } | null = null;
      let activeRect: DOMRect | null = null;

      for (let i = 0; i < totalPagesCount; i++) {
        const el = i === 0 ? pageEl : pageShellRefs.current[i];
        if (!el) continue;
        const r = el.getBoundingClientRect();
        if (!activeRect) activeRect = r;
        if (clientY >= r.top && clientY <= r.bottom && r.height > 0) {
          const pageRelativeCm = ((clientY - r.top) / r.height) * pageHeightCm;
          matchedY = { pageIdx: i, cm: Math.round(pageRelativeCm * 10) / 10 };
          activeRect = r;
          break;
        }
      }

      if (matchedY) {
        if (activeCursorYPageRef.current !== null && activeCursorYPageRef.current !== matchedY.pageIdx) {
          const oldEl = cursorYRefs.current[activeCursorYPageRef.current];
          if (oldEl) oldEl.style.display = 'none';
        }
        const curYEl = cursorYRefs.current[matchedY.pageIdx];
        const curYLabel = cursorYLabelRefs.current[matchedY.pageIdx];
        if (curYEl) {
          curYEl.style.display = 'flex';
          curYEl.style.top = `${(matchedY.cm / pageHeightCm) * 100}%`;
        }
        if (curYLabel) {
          curYLabel.textContent = matchedY.cm.toFixed(1);
        }
        activeCursorYPageRef.current = matchedY.pageIdx;
      } else if (activeCursorYPageRef.current !== null) {
        const oldEl = cursorYRefs.current[activeCursorYPageRef.current];
        if (oldEl) oldEl.style.display = 'none';
        activeCursorYPageRef.current = null;
      }

      if (activeRect && activeRect.width > 0 && cursorXRef.current) {
        const relXPx = activeRect.right - clientX;
        const cmX = (relXPx / activeRect.width) * pageWidthCm;
        if (cmX >= 0 && cmX <= pageWidthCm) {
          const roundedX = Math.round(cmX * 10) / 10;
          cursorXRef.current.style.display = 'flex';
          cursorXRef.current.style.right = `${(roundedX / pageWidthCm) * 100}%`;
          if (cursorXLabelRef.current) {
            cursorXLabelRef.current.textContent = roundedX.toFixed(1);
          }
        } else {
          cursorXRef.current.style.display = 'none';
        }
      }
    });
  }, [docState.showRuler, unifiedPages.length, pageHeightCm, pageWidthCm]);

  // Dynamic Paper Dimensions based on unified paperMetrics
  const getPageDimensions = () => {
    return { 
      width: `${paperMetrics.widthCm}cm`, 
      minWidth: `${paperMetrics.widthCm}cm`,
      minHeight: `${paperMetrics.heightCm}cm`,
      flexShrink: 0
    };
  };

  const getPageBorderCSS = () => {
    return { border: 'none', outline: 'none' };
  };

  const activeMargins = paperMetrics.marginsCm;
  const headerHeight = paperMetrics.headerHeightCm;
  const footerHeight = paperMetrics.footerHeightCm;


  const computedTotalPages = Math.max(1, unifiedPages.length);

  // حساب خريطة أرقام الصفحات بدقة عبر الدالة الموحدة المشتركة مع المعاينة والطباعة و PDF
  const pageNumberMap = useMemo(() => {
    return computePageNumberMap(
      pages.map((p) => p.html || ''),
      docState
    );
  }, [pages, docState.pageNumbering?.numberingMode, docState.pageNumbering?.startAt]);

  const getFormattedPageNumber = (pageIndex: number = 0) => {
    return formatPageNumberLabel(pageIndex, computedTotalPages, docState, pageNumberMap);
  };

  const formattedPageNumber = getFormattedPageNumber(0);

  const handleJumpToCaret = () => {
    const sel = window.getSelection();
    const ws = workspaceRef.current;
    if (sel && sel.rangeCount > 0 && ws) {
      try {
        const range = sel.getRangeAt(0);
        const rect = range.getBoundingClientRect();
        if (rect && rect.top !== 0) {
          ws.scrollBy({ top: rect.top - ws.clientHeight / 2, behavior: 'smooth' });
          return;
        }
      } catch {}
    }
    const editor = document.getElementById('word-body-editable');
    if (editor && ws) {
      ws.scrollTo({ top: editor.offsetTop - 50, behavior: 'smooth' });
    }
  };

  // Sync computedTotalPages with docState
  useEffect(() => {
    if (onUpdateDoc && docState.totalPages !== computedTotalPages) {
      onUpdateDoc({ totalPages: computedTotalPages });
    }
  }, [computedTotalPages, docState.totalPages, onUpdateDoc]);

  const studioQuotasRef = useRef<Record<ExternalAiPlatformId, StudioQuotaState>>({
    gemini: loadStudioQuotaState('gemini'),
    chatgpt: loadStudioQuotaState('chatgpt'),
    canva: loadStudioQuotaState('canva'),
  });
  const [studioQuotas, setStudioQuotas] = useState<Record<ExternalAiPlatformId, StudioQuotaState>>(
    () => studioQuotasRef.current
  );

  useEffect(() => {
    const syncAllOrOne = (targetPlat?: ExternalAiPlatformId) => {
      const platforms: ExternalAiPlatformId[] = targetPlat ? [targetPlat] : ['gemini', 'chatgpt', 'canva'];
      let structuralChanged = false;
      const nextMap = { ...studioQuotasRef.current };
      for (const plat of platforms) {
        const prev = nextMap[plat];
        const fresh = loadStudioQuotaState(plat);
        nextMap[plat] = fresh;
        if (
          prev.remainingCredits !== fresh.remainingCredits ||
          prev.totalCredits !== fresh.totalCredits ||
          prev.isPaused !== fresh.isPaused ||
          prev.gmailAccount !== fresh.gmailAccount ||
          prev.lastRenewalDate !== fresh.lastRenewalDate ||
          prev.nextRenewalAt !== fresh.nextRenewalAt ||
          (prev.remainingSeconds <= 0) !== (fresh.remainingSeconds <= 0)
        ) {
          structuralChanged = true;
        }
      }
      studioQuotasRef.current = nextMap;
      if (structuralChanged) {
        setStudioQuotas(nextMap);
      }
    };

    const onQuotaEvent = (e: Event) => {
      const plat = (e as CustomEvent<{ platform?: ExternalAiPlatformId }>)?.detail?.platform;
      syncAllOrOne(plat);
    };

    const onStorageEvent = (e: StorageEvent) => {
      if (!e.key || e.key.startsWith('office_studio_quota_v1_')) {
        syncAllOrOne();
      }
    };

    window.addEventListener('word-studio-quota-updated', onQuotaEvent);
    window.addEventListener('storage', onStorageEvent);
    return () => {
      window.removeEventListener('word-studio-quota-updated', onQuotaEvent);
      window.removeEventListener('storage', onStorageEvent);
      (['gemini', 'chatgpt', 'canva'] as ExternalAiPlatformId[]).forEach((plat) => {
        const latest = loadStudioQuotaState(plat);
        if (!latest.isPaused) {
          pauseStudioQuotaTimer(plat, latest.remainingSeconds);
        }
      });
    };
  }, []);

  const activeOpenStudiosList = useMemo(
    () =>
      (['gemini', 'chatgpt', 'canva'] as ExternalAiPlatformId[]).filter((plat) =>
        openPlatformStudios ? Boolean(openPlatformStudios[plat]) : isPlatformMiniWindowOpen && platformMiniWindowId === plat
      ),
    [isPlatformMiniWindowOpen, openPlatformStudios, platformMiniWindowId]
  );

  const isAnyAiSurfaceOpen = Boolean(isAiPanelOpen || activeOpenStudiosList.length > 0);

  const plainAiDocumentText = useMemo(() => {
    if (!isAnyAiSurfaceOpen) return '';
    return (
      extractStructuredRtlTextFromPages(unifiedPages) ||
      extractStructuredRtlTextFromHtml(docState.contentHtml || '')
    );
  }, [docState.contentHtml, isAnyAiSurfaceOpen, unifiedPages]);

  const activePageAiText = useMemo(() => {
    if (!isAnyAiSurfaceOpen) return '';
    const safeIdx = Math.max(0, Math.min(activeFocusedPageIdx, Math.max(0, unifiedPages.length - 1)));
    const pageHtml = unifiedPages[safeIdx] || '';
    return extractStructuredRtlTextFromHtml(pageHtml);
  }, [activeFocusedPageIdx, unifiedPages, isAnyAiSurfaceOpen]);

  const effectiveAiSelectedText = isAnyAiSurfaceOpen
    ? extractStructuredRtlSelection() ||
      (savedSelectionRef.current &&
      !savedSelectionRef.current.collapsed &&
      document.contains(savedSelectionRef.current.startContainer)
        ? extractStructuredRtlSelection(savedSelectionRef.current)
        : '') ||
      (typeof window !== 'undefined' ? window.getSelection()?.toString()?.trim() : '') ||
      savedSelectedText ||
      ''
    : '';

  const getScopedEditorData = useCallback(
    (scope: StudioTargetScope): {
      text: string;
      pageIndex: number;
      totalPages: number;
      hasSelection: boolean;
    } => {
      const totalPages = Math.max(1, unifiedPages.length);
      const liveSel = typeof window !== 'undefined' ? window.getSelection() : null;
      const liveRange = liveSel && liveSel.rangeCount > 0 ? liveSel.getRangeAt(0) : null;
      const liveAnchor = liveRange
        ? liveRange.startContainer.nodeType === Node.ELEMENT_NODE
          ? (liveRange.startContainer as HTMLElement)
          : liveRange.startContainer.parentElement
        : null;
      const isLiveInEditor = Boolean(liveAnchor?.closest?.('[data-word-target="body"]'));

      const effectiveRange =
        isLiveInEditor && liveRange
          ? liveRange
          : savedSelectionRef.current && document.contains(savedSelectionRef.current.startContainer)
          ? savedSelectionRef.current
          : null;

      let resolvedPageIdx = activeFocusedPageIdx;
      if (effectiveRange) {
        const anchorEl =
          effectiveRange.startContainer.nodeType === Node.ELEMENT_NODE
            ? (effectiveRange.startContainer as HTMLElement)
            : effectiveRange.startContainer.parentElement;
        const pageHost = anchorEl?.closest?.('[data-page-index]') as HTMLElement | null;
        if (pageHost) {
          const parsed = parseInt(pageHost.getAttribute('data-page-index') || '', 10);
          if (!Number.isNaN(parsed)) resolvedPageIdx = parsed;
        }
      }
      resolvedPageIdx = Math.max(0, Math.min(resolvedPageIdx, totalPages - 1));

      const pageHtmls = Array.from({ length: totalPages }, (_, idx) => {
        const el = pageRefs.current[idx] || (idx === 0 ? editorRef.current : null);
        return el ? el.innerHTML : (unifiedPages[idx] || '');
      });
      const activePageHtml = pageHtmls[resolvedPageIdx] || '';

      const hasSelection = Boolean(effectiveRange && !effectiveRange.collapsed);
      const text = extractScopedEditorRtlText({
        scope,
        savedSelectionRange: effectiveRange,
        activePageHtml,
        pageHtmls,
        fullDocumentHtml: docState.contentHtml || '',
      });

      return {
        text,
        pageIndex: resolvedPageIdx,
        totalPages,
        hasSelection,
      };
    },
    [activeFocusedPageIdx, docState.contentHtml, editorRef, unifiedPages]
  );

  return (
    <div className={`flex-1 flex flex-col lg:flex-row overflow-hidden relative min-w-0 min-h-0 ${isDarkMode ? 'bg-[#0f172a]' : 'bg-[#e2e8f0]'}`} dir="rtl">
      {isAiPanelOpen && onApplyAiText && onCloseAiPanel && (
        <div className="order-first lg:order-last shrink-0 flex flex-col">
          <WordAiDockedPanel
            isOpen={isAiPanelOpen}
            onClose={() => {
              onCloseAiPanel();
              requestAnimationFrame(() => onRestoreWordCaret?.());
            }}
            initialTab={aiPanelTab}
            initialPreset={aiPanelPreset}
            triggerSeq={aiPanelTriggerSeq}
            selectedText={effectiveAiSelectedText}
            activePageText={activePageAiText}
            documentText={plainAiDocumentText}
            documentTitle={docState.title}
            hasActiveSelectionOrParagraph={hasActiveSelectionOrParagraph}
            activePageIndex={activeFocusedPageIdx}
            totalPagesCount={unifiedPages.length}
            paperSize={docState.paperSize}
            lineSpacing={docState.lineSpacing}
            getScopedEditorData={getScopedEditorData}
            onUndo={onUndo}
            canUndo={canUndo}
            onApplyText={onApplyAiText}
            onNewDocumentWithContent={onNewDocumentWithContent}
            onSyncExternalStatus={onSyncExternalAiStatus}
            onOpenPlatformMiniWindow={onOpenPlatformMiniWindow}
            onClosePlatformMiniWindow={onClosePlatformMiniWindow}
            openPlatformStudios={openPlatformStudios}
            isPlatformMiniWindowOpen={activeOpenStudiosList.length > 0}
            platformMiniWindowId={platformMiniWindowId}
            externalResultValue={sharedExternalAiResult}
            onExternalResultChange={onSharedExternalAiResultChange}
            onLatestEnhancementChange={onLatestAiEnhancementChange}
            isDark={isDarkMode}
          />
        </div>
      )}
      <div
        ref={miniWindowContainerRef}
        data-gemini-credits={studioQuotas.gemini.remainingCredits}
        data-chatgpt-credits={studioQuotas.chatgpt.remainingCredits}
        data-canva-credits={studioQuotas.canva.remainingCredits}
        className={`flex-1 flex flex-col overflow-hidden relative min-w-0 min-h-0 ${isDarkMode ? 'bg-[#0f172a]' : 'bg-[#e2e8f0]'}`}
        dir="rtl"
      >
      {onApplyAiText &&
        onClosePlatformMiniWindow &&
        activeOpenStudiosList.map((plat) => (
          <PlatformMiniWindow
            key={plat}
            isOpen={true}
            platform={plat}
            isFocused={focusedPlatformStudio === plat || (!focusedPlatformStudio && activeOpenStudiosList[0] === plat)}
            onFocus={() => onFocusPlatformStudio?.(plat)}
            onClose={() => onClosePlatformMiniWindow(plat)}
            sourceText={effectiveAiSelectedText}
            activePageText={activePageAiText}
            documentText={plainAiDocumentText}
            documentTitle={docState.title}
            hasActiveSelectionOrParagraph={hasActiveSelectionOrParagraph}
            activePageIndex={activeFocusedPageIdx}
            totalPagesCount={unifiedPages.length}
            paperSize={docState.paperSize}
            orientation={docState.orientation}
            margins={docState.margins}
            customMargins={docState.customMargins}
            fontSize={docState.fontSize}
            fontFamily={docState.fontFamily}
            lineSpacing={docState.lineSpacing}
            getScopedEditorData={getScopedEditorData}
            onApplyText={onApplyAiText}
            onUndo={onUndo}
            canUndo={canUndo}
            onRestoreCaret={onRestoreWordCaret}
            onSyncStatus={onSyncExternalAiStatus}
            resultText={studioResults?.[plat] ?? (platformMiniWindowId === plat ? sharedExternalAiResult : '')}
            onResultTextChange={(val) => {
              onStudioResultChange?.(plat, val);
              if (platformMiniWindowId === plat) {
                onSharedExternalAiResultChange?.(val);
              }
              onLatestAiEnhancementChange?.(val);
            }}
            containerRef={miniWindowContainerRef}
            isDark={isDarkMode}
          />
        ))}
      {/* Top-Right Corner Junction Box (0.0 cm) */}
      {docState.showRuler && (
        <div 
          onClick={() => {
            if (workspaceRef.current) {
              workspaceRef.current.scrollTo({ top: 0, left: 0, behavior: 'smooth' });
            }
          }}
          className={`absolute top-0 right-0 w-[24px] border-b border-l z-40 flex items-center justify-center font-mono text-[8px] font-bold shadow-2xs select-none no-print cursor-pointer transition-colors ${
            isDarkMode
              ? 'bg-slate-800 border-slate-700 text-slate-200 hover:bg-slate-700'
              : 'bg-slate-100 border-slate-300 text-slate-700 hover:bg-slate-200'
          }`}
          style={{ height: 'calc(28px + 0.3cm)' }}
          title="نقطة الصفر الموحدة للزاوية العليا اليمنى (0.0 سم) - انقر للعودة لبداية المستند"
        >
          0.0
        </div>
      )}

      {/* Interactive Vertical Ruler (المسطرة القياسية التفاعلية العمودية في الحافة الجانبية اليمنى) */}
      {docState.showRuler ? (
        <div 
          className={`absolute bottom-0 right-0 w-[24px] border-l select-none shadow-2xs z-30 overflow-hidden no-print flex flex-col items-center ${
            isDarkMode ? 'bg-slate-800 border-slate-700' : 'bg-slate-100 border-slate-300'
          }`}
          style={{ top: 'calc(28px + 0.3cm)' }}
          title="المسطرة العمودية التفاعلية بالسنتيمتر (تتزامن تلقائياً مع مقاس واتجاه وموضع الصفحة)"
        >
          {/* Synchronized Vertical Ruler Track */}
          {(() => {
            const fallbackSinglePagePx = pageHeightCm * CSS_PX_PER_CM * (docState.zoom / 100);
            const fallbackGapPx = showPageBreaks ? 0.2 * CSS_PX_PER_CM * (docState.zoom / 100) : 0;
            const lastBox = pageRulerBoxes[computedTotalPages - 1];
            const totalTrackHeightPx = lastBox
              ? lastBox.topPx + lastBox.heightPx
              : computedTotalPages * fallbackSinglePagePx + Math.max(0, computedTotalPages - 1) * fallbackGapPx;

            return (
              <div
                className="w-full relative shrink-0 cursor-default transition-transform duration-75"
                style={{
                  height: `${Math.max(fallbackSinglePagePx, totalTrackHeightPx)}px`,
                  transform: `translateY(${pageBounds.top}px)`,
                  transformOrigin: 'top right',
                }}
                title="المسطرة العمودية القياسية بالسنتيمتر (دليل القياس وموقع المؤشر)"
              >
                {/* Render Vertical Track for each page aligned 1:1 with real page top & height */}
                {Array.from({ length: computedTotalPages }).map((_, pageIdx) => {
                  const box = pageRulerBoxes[pageIdx];
                  const trackTopPx = box ? box.topPx : pageIdx * (fallbackSinglePagePx + fallbackGapPx);
                  const trackHeightPx = box ? box.heightPx : fallbackSinglePagePx;

                  return (
                    <div
                      key={pageIdx}
                      className="w-full bg-white border-y border-slate-300 shadow-xs"
                      style={{
                        position: 'absolute',
                        top: `${trackTopPx}px`,
                        left: 0,
                        right: 0,
                        height: `${trackHeightPx}px`,
                        minHeight: `${trackHeightPx}px`,
                      }}
                    >
                      {/* Live Cursor Indicator Line on Active Hovered Page (direct ref updated, zero re-renders) */}
                      <div
                        ref={(el) => {
                          cursorYRefs.current[pageIdx] = el;
                        }}
                        className="absolute right-0 left-0 z-40 pointer-events-none items-center justify-between"
                        style={{ display: 'none', top: '0%' }}
                      >
                        <div className="w-full h-px bg-rose-500 shadow-xs" />
                        <span
                          ref={(el) => {
                            cursorYLabelRefs.current[pageIdx] = el;
                          }}
                          className="absolute left-0.5 -top-2 bg-rose-600 text-white font-mono text-[7px] px-0.5 rounded-xs leading-none shadow-xs"
                        >
                          0.0
                        </span>
                      </div>

                      {/* Top Margin Guide Zone */}
                      <div 
                        className="absolute top-0 right-0 left-0 bg-slate-200/80 border-b border-slate-400/80 z-10 hover:bg-blue-100/90 transition-colors pointer-events-none"
                        style={{ height: `${(activeMargins.top / pageHeightCm) * 100}%` }}
                        title={`الهامش العلوي (صفحة ${pageIdx + 1}): ${activeMargins.top} سم`}
                      >
                        <div className="absolute bottom-0 right-0 left-0 h-1 bg-blue-500/40" />
                      </div>

                      {/* Bottom Margin Guide Zone */}
                      <div 
                        className="absolute bottom-0 right-0 left-0 bg-slate-200/80 border-t border-slate-400/80 z-10 hover:bg-blue-100/90 transition-colors pointer-events-none"
                        style={{ height: `${(activeMargins.bottom / pageHeightCm) * 100}%` }}
                        title={`الهامش السفلي (صفحة ${pageIdx + 1}): ${activeMargins.bottom} سم`}
                      >
                        <div className="absolute top-0 right-0 left-0 h-1 bg-blue-500/40" />
                      </div>

                      {/* Millimeter Sub-ticks (every 0.1cm) */}
                      {Array.from({ length: Math.floor(pageHeightCm) * 10 }).map((_, mi) => {
                        const mm = (mi + 1) / 10;
                        if (mm % 0.5 === 0 || mm >= pageHeightCm) return null;
                        const pct = (mm / pageHeightCm) * 100;
                        return (
                          <div
                            key={`v-mm-${mi}`}
                            className="absolute left-0 select-none pointer-events-none opacity-30"
                            style={{
                              top: `${pct}%`,
                              transform: 'translateY(-50%)',
                            }}
                          >
                            <div className="h-[0.5px] w-1 bg-slate-400" />
                          </div>
                        );
                      })}

                      {/* Vertical Half-Centimeters */}
                      {Array.from({ length: Math.floor(pageHeightCm) }).map((_, i) => {
                        const halfCm = i + 0.5;
                        if (halfCm >= pageHeightCm) return null;
                        const pct = (halfCm / pageHeightCm) * 100;
                        return (
                          <div
                            key={`vh-${i}`}
                            className="absolute left-0 select-none pointer-events-none"
                            style={{
                              top: `${pct}%`,
                              transform: 'translateY(-50%)',
                            }}
                          >
                            <div className="h-[1px] w-1.5 bg-slate-400" />
                          </div>
                        );
                      })}

                      {/* Vertical Full Centimeters (All numbers 0.0, 1, 2, ... maxIntCm, and end mark) */}
                      {(() => {
                        const maxIntCm = Math.floor(pageHeightCm);
                        const items = [];
                        for (let cm = 0; cm <= maxIntCm; cm++) {
                          items.push(cm);
                        }
                        const hasDecimal = Math.abs(pageHeightCm - maxIntCm) > 0.15;

                        return (
                          <>
                            {items.map((cm) => {
                              const pct = (cm / pageHeightCm) * 100;
                              const isZero = cm === 0;

                              return (
                                <div
                                  key={`v-cm-${cm}`}
                                  className="absolute right-0 left-0 flex items-center justify-between select-none pointer-events-none px-0.5"
                                  style={{
                                    top: isZero ? '1.5px' : `${pct}%`,
                                    transform: isZero ? 'none' : 'translateY(-50%)',
                                  }}
                                >
                                  <span className="text-[7px] font-mono font-medium text-slate-700 leading-none">
                                    {isZero ? '0.0' : cm}
                                  </span>
                                  <div
                                    className={`h-[1px] bg-slate-600 ${
                                      cm % 5 === 0 ? 'w-2 bg-slate-900 font-bold' : 'w-1.5 bg-slate-500'
                                    }`}
                                  />
                                </div>
                              );
                            })}

                            {/* Bottom End Mark matching exact paper height */}
                            <div
                              className="absolute right-0 left-0 flex items-center justify-between select-none pointer-events-none px-0.5"
                              style={{
                                bottom: '1.5px',
                              }}
                            >
                              <span className="text-[7px] font-mono font-semibold text-slate-700 leading-none">
                                {hasDecimal ? pageHeightCm.toFixed(1) : `${maxIntCm}.0`}
                              </span>
                              <div className="h-[1.5px] w-2 bg-slate-800" />
                            </div>
                          </>
                        );
                      })()}
                    </div>
                  );
                })}
              </div>
            );
          })()}
        </div>
      ) : null}

      {/* Lateral Peripheral Spaces (المساحة الجانبية المحيطية: 2 سم بالجنب الأيسر و 2 سم بالجنب الأيمن) */}
      {/* Left Lateral Peripheral Space (2.0 cm) */}
      <div 
        className="absolute top-0 bottom-0 left-0 w-[2.0cm] bg-transparent pointer-events-none z-20 no-print"
        style={{ width: '2.0cm' }}
        title="المساحة المحيطية الجانبية اليسرى (2.0 سم)" 
      />

      {/* Right Lateral Peripheral Space (2.0 cm) */}
      <div 
        className="absolute top-0 bottom-0 bg-transparent pointer-events-none z-20 no-print"
        style={{ right: docState.showRuler ? '24px' : '0px', width: '2.0cm' }}
        title="المساحة المحيطية الجانبية اليمنى (2.0 سم)" 
      />

      {/* Horizontal Ruler (المسطرة الأفقية القياسية المتزامنة تلقائياً) */}
      {docState.showRuler && (
        <div 
          ref={horizontalRulerRef}
          className="bg-slate-100 border-b border-slate-300 h-7 select-none shadow-2xs overflow-hidden no-print shrink-0 relative"
          style={{
            marginRight: '24px',
            marginLeft: '24px',
          }}
        >
          {(() => {
            const effectivePageWidthPx = pageBounds.width > 0 
              ? pageBounds.width 
              : pageWidthCm * 37.79527559 * (docState.zoom / 100);

            return (
              <div 
                className="flex items-end h-full text-[9px] font-mono text-slate-500 border-x border-slate-300 absolute top-0 bg-white shrink-0 cursor-default transition-all duration-75"
                style={{ 
                  width: `${effectivePageWidthPx}px`, 
                  minWidth: `${effectivePageWidthPx}px`,
                  right: pageBounds.width > 0 ? `${pageBounds.right}px` : `max(0px, calc(50% - (${effectivePageWidthPx}px / 2)))`,
                }}
                title="المسطرة الأفقية القياسية بالسنتيمتر (دليل القياس وموقع المؤشر)"
              >
                {/* Margin Guides */}
                <div 
                  className="absolute top-0 bottom-0 left-0 bg-slate-200/80 border-r border-slate-400/80 hover:bg-blue-100/90 transition-colors z-20 pointer-events-none" 
                  style={{ width: `${(activeMargins.left / pageWidthCm) * 100}%` }}
                  title={`الهامش الأيسر: ${activeMargins.left} سم (انقر للتعديل)`}
                >
                  <div className="absolute right-0 top-0 bottom-0 w-1 bg-blue-500/40" />
                  {/* Downward triangle marker indicator */}
                  <div className="absolute right-0 bottom-0 translate-x-1/2 flex flex-col items-center">
                    <div className="w-2.5 h-2 bg-slate-600 border border-slate-800 rounded-t-xs shadow-xs" />
                    <div className="w-0 h-0 border-x-[4px] border-x-transparent border-t-[5px] border-t-slate-800" />
                  </div>
                </div>

                <div 
                  className="absolute top-0 bottom-0 right-0 bg-slate-200/80 border-l border-slate-400/80 hover:bg-blue-100/90 transition-colors z-20 pointer-events-none" 
                  style={{ width: `${(activeMargins.right / pageWidthCm) * 100}%` }}
                  title={`الهامش الأيمن: ${activeMargins.right} سم (انقر للتعديل)`}
                >
                  <div className="absolute left-0 top-0 bottom-0 w-1 bg-blue-500/40" />
                  {/* Upward triangle marker indicator */}
                  <div className="absolute left-0 bottom-0 -translate-x-1/2 flex flex-col items-center">
                    <div className="w-2.5 h-2 bg-slate-600 border border-slate-800 rounded-t-xs shadow-xs" />
                    <div className="w-0 h-0 border-x-[4px] border-x-transparent border-t-[5px] border-t-slate-800" />
                  </div>
                </div>

                {/* Live Cursor Indicator Line on Horizontal Ruler (direct ref updated, zero re-renders) */}
                <div
                  ref={cursorXRef}
                  className="absolute top-0 bottom-0 z-30 pointer-events-none flex-col items-center"
                  style={{ display: 'none', right: '0%', transform: 'translateX(50%)' }}
                >
                  <div className="w-px h-full bg-rose-500 shadow-xs" />
                  <span
                    ref={cursorXLabelRef}
                    className="absolute -top-1 bg-rose-600 text-white font-mono text-[7px] px-0.5 rounded-xs leading-none shadow-xs"
                  >
                    0.0
                  </span>
                </div>

                {/* Millimeter Sub-ticks (0.1, 0.2, 0.3...) */}
                {Array.from({ length: Math.floor(pageWidthCm) * 10 }).map((_, mi) => {
                  const mm = (mi + 1) / 10;
                  if (mm % 0.5 === 0 || mm >= pageWidthCm) return null;
                  const pct = (mm / pageWidthCm) * 100;
                  return (
                    <div
                      key={`mm-${mi}`}
                      className="absolute bottom-0 select-none pointer-events-none opacity-30"
                      style={{
                        right: `${pct}%`,
                        transform: 'translateX(50%)',
                      }}
                    >
                      <div className="w-[1px] h-1 bg-slate-500" />
                    </div>
                  );
                })}

                {/* Half-Centimeter Ticks (0.5, 1.5, 2.5...) */}
                {Array.from({ length: Math.floor(pageWidthCm) }).map((_, i) => {
                  const halfCm = i + 0.5;
                  if (halfCm >= pageWidthCm) return null;
                  const pct = (halfCm / pageWidthCm) * 100;
                  return (
                    <div
                      key={`half-${i}`}
                      className="absolute bottom-0 select-none pointer-events-none"
                      style={{
                        right: `${pct}%`,
                        transform: 'translateX(50%)',
                      }}
                    >
                      <div className="w-[1px] h-1.5 bg-slate-600" />
                    </div>
                  );
                })}

                {/* Full Centimeter Ticks & Numbers (0, 1, 2, ... maxIntCm, and end mark) */}
                {(() => {
                  const maxIntCm = Math.floor(pageWidthCm);
                  const items = [];
                  for (let cm = 0; cm <= maxIntCm; cm++) {
                    items.push(cm);
                  }
                  const hasDecimal = Math.abs(pageWidthCm - maxIntCm) > 0.15;

                  return (
                    <>
                      {items.map((cm) => {
                        const pct = (cm / pageWidthCm) * 100;
                        return (
                          <div
                            key={`h-cm-${cm}`}
                            className="absolute top-0 bottom-0 flex flex-col items-center select-none pointer-events-none"
                            style={{
                              right: `${pct}%`,
                              transform: 'translateX(50%)',
                            }}
                          >
                            <span className="text-[7.5px] font-mono font-medium text-slate-700 leading-none mt-1">
                              {cm}
                            </span>
                            <div
                              className={`w-[1px] mt-auto bg-slate-600 ${
                                cm % 5 === 0 ? 'h-3 bg-slate-900 font-bold' : 'h-2 bg-slate-600'
                              }`}
                            />
                          </div>
                        );
                      })}

                      {/* Final edge mark if non-integer width */}
                      {hasDecimal && (
                        <div
                          className="absolute top-0 bottom-0 flex flex-col items-center select-none pointer-events-none"
                          style={{
                            right: '100%',
                            transform: 'translateX(50%)',
                          }}
                        >
                          <span className="text-[7.5px] font-mono font-bold text-slate-800 leading-none mt-1">
                            {pageWidthCm.toFixed(1)}
                          </span>
                          <div className="w-[1.5px] mt-auto h-3 bg-slate-900" />
                        </div>
                      )}
                    </>
                  );
                })()}
              </div>
            );
          })()}
        </div>
      )}

      {/* Top Peripheral Separating Space Line between Horizontal Ruler and Editor Container Box (سطر المساحة المحيطة الفاصلة = 0.3 cm) */}
      <div 
        className="top-peripheral-separator-strip w-full shrink-0 select-none no-print border-b border-slate-300/80 shadow-2xs z-20 transition-colors"
        style={{
          height: '0.3cm',
          minHeight: '0.3cm',
          maxHeight: '0.3cm',
          backgroundColor: isDarkMode ? '#1e293b' : '#cbd5e1',
          marginRight: docState.showRuler ? '24px' : '0px',
          marginLeft: docState.showRuler ? '24px' : '0px',
        }}
        title="سطر المساحة المحيطة الفاصلة بين شريط المسطرة الأفقية في الأعلى وصفحة حاوية المحرر (0.3 سم)"
      />

      {activePdfSession && (activePdfSession.pendingPageNumbers.length > 0 || activePdfSession.lastError) && !isReadMode && (
        <div
          dir="rtl"
          className="no-print shrink-0 px-3 py-2 bg-amber-50 dark:bg-slate-800/95 border-b border-amber-200 dark:border-slate-700 flex flex-wrap items-center justify-between gap-2 text-xs z-30"
        >
          <div className="flex items-center gap-2 min-w-0">
            <FileText className="w-4 h-4 text-amber-600 dark:text-amber-400 shrink-0" />
            <div className="min-w-0">
              <div className="font-bold text-slate-800 dark:text-slate-100 truncate">
                تحسين استيراد PDF: تمت قراءة {activePdfSession.cleanPageCount + activePdfSession.completedPageNumbers.length} من {activePdfSession.totalPages} صفحة
                {activePdfSession.pendingPageNumbers.length > 0 && (
                  <span className="text-amber-700 dark:text-amber-300 font-semibold mr-1">
                    (متبقي {activePdfSession.pendingPageNumbers.length} صفحة)
                  </span>
                )}
              </div>
              {activePdfSession.lastError && (
                <div className="text-[11px] text-rose-600 dark:text-rose-400 truncate">
                  {activePdfSession.lastError}
                </div>
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-1.5">
            {activePdfSession.pendingPageNumbers.length > 0 && (
              <>
                <button
                  type="button"
                  disabled={activePdfSession.isProcessing && !isAutoRecoveringPdf}
                  onClick={handleRecoverNextPdfBatch}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-blue-600 hover:bg-blue-700 disabled:opacity-50 text-white font-bold transition cursor-pointer"
                >
                  {activePdfSession.isProcessing && !isAutoRecoveringPdf ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Sparkles className="w-3.5 h-3.5" />
                  )}
                  <span>استخراج +{Math.min(6, activePdfSession.pendingPageNumbers.length)} صفحات</span>
                </button>

                <button
                  type="button"
                  onClick={handleToggleAutoRecoverAllPdf}
                  className={`inline-flex items-center gap-1 px-2.5 py-1 rounded font-bold transition cursor-pointer ${
                    isAutoRecoveringPdf
                      ? 'bg-rose-600 hover:bg-rose-700 text-white'
                      : 'bg-emerald-600 hover:bg-emerald-700 text-white'
                  }`}
                >
                  {isAutoRecoveringPdf ? (
                    <>
                      <Pause className="w-3.5 h-3.5" />
                      <span>إيقاف الاستخراج</span>
                    </>
                  ) : (
                    <>
                      <Sparkles className="w-3.5 h-3.5" />
                      <span>استخراج الكل تلقائياً</span>
                    </>
                  )}
                </button>

                <button
                  type="button"
                  disabled={activePdfSession.isProcessing}
                  onClick={handleRenderRemainingPdfImages}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-white dark:bg-slate-700 hover:bg-slate-100 dark:hover:bg-slate-600 text-slate-700 dark:text-slate-100 border border-slate-300 dark:border-slate-600 font-bold disabled:opacity-50 transition cursor-pointer"
                  title="إدراج الدفعة التالية كصور صفحات واضحة"
                >
                  <ImageIcon className="w-3.5 h-3.5" />
                  <span>إدراج كصور (+{Math.min(10, activePdfSession.pendingPageNumbers.length)})</span>
                </button>
              </>
            )}

            <button
              type="button"
              onClick={() => {
                pdfAutoStopRef.current = true;
                setIsAutoRecoveringPdf(false);
                if (activePdfSessionId) pdfImportSessionManager.dismissSession(activePdfSessionId);
                onDismissPdfSession?.();
              }}
              className="p-1 rounded hover:bg-amber-200/70 dark:hover:bg-slate-700 text-slate-600 dark:text-slate-300 transition cursor-pointer"
              title="إخفاء الشريط"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>
      )}

      <div 
        ref={workspaceRef}
        id="editor-main-container"
        className={`document-editor-container editor-container flex-1 transition-colors relative pl-[1cm] ${
          docState.showRuler ? 'with-right-ruler' : ''
        } ${
          isDarkMode ? 'bg-[#0f172a]' : 'bg-[#5d6d7e]'
        }`}
        style={{ touchAction: 'pan-x pan-y' }}
        data-view-mode={isWebMode ? 'web' : 'document'}
        data-show-page-breaks={!isWebMode && showPageBreaks ? "true" : "false"}
        onScroll={() => {
          if (scrollRafRef.current === null) {
            scrollRafRef.current = requestAnimationFrame(() => {
              scrollRafRef.current = null;
              updateRulerAlignment(true);
              if (activeImageNode) updateActiveImageBox();
              if (activeShapeNode) updateActiveShapeBox();
              if (activeTableNode) updateActiveTableBox();
            });
          }
        }}
        onMouseMove={handleWorkspaceMouseMove}
        onMouseLeave={hideRulerCursorIndicators}
        onClick={handleEditorClick}
      >
        {/* حاوية المستند مع تطبيق نسبة العرض ديناميكياً (Zoom Wrapper) */}
        <div 
          id="pages-wrapper"
          className={`pages-wrapper document-editor ${!showPageBreaks || isWebMode ? 'no-page-breaks continuous-flow-mode' : ''}`}
          data-view-mode={isWebMode ? 'web' : 'document'}
          data-show-page-breaks={!isWebMode && showPageBreaks ? "true" : "false"}
          style={{ 
            '--page-width-px': `${paperMetrics.widthPx}px`,
            '--page-height-px': `${paperMetrics.heightPx}px`,
            '--page-padding-top-px': '0px',
            '--page-padding-bottom-px': '0px',
            '--page-width': `${paperMetrics.widthCm}cm`,
            '--page-height': `${pageHeightCm}cm`,
            '--header-height': `${paperMetrics.headerHeightCm}cm`,
            '--footer-height': `${paperMetrics.footerHeightCm}cm`,
            '--content-height': `calc(${pageHeightCm}cm - ${paperMetrics.headerHeightCm + paperMetrics.footerHeightCm}cm)`,
            '--content-padding-top': `${paperMetrics.bodyPaddingTopCm}cm`,
            '--content-padding-bottom': `${paperMetrics.bodyPaddingBottomCm}cm`,
            '--content-margin-left': `${activeMargins.left}cm`,
            '--content-margin-right': `${activeMargins.right}cm`,
            '--line-spacing': paperMetrics.capacity.lineSpacing,
            '--font-size': `${paperMetrics.capacity.fontSizePt}pt`,
            '--font-family': paperMetrics.capacity.fontFamily,
            '--font-weight': paperMetrics.capacity.fontWeight,
            '--word-spacing': paperMetrics.capacity.wordSpacingCss,
            '--letter-spacing': paperMetrics.capacity.letterSpacingCss,
            transform: `scale(${docState.zoom / 100})`,
            transformOrigin: 'top center',
            marginTop: '20px',
          } as React.CSSProperties}
        >

          {pages.map((page, pageIndex) => {
            const pageHtml = page.html;
            const pageIdx = pageIndex;
            const isFirst = pageIdx === 0;
            const isLast = pageIdx === pages.length - 1;
            const pageNum = pageNumberMap[pageIdx] || (pageIdx + 1);
            const pageFormattedNum = getFormattedPageNumber(pageIdx);

            // Mount up to 30 pages directly in DOM, and keep neighbors around activeFocusedPageIdx mounted for cross-page editing
            let isNearViewport =
              pages.length <= 30 ||
              !showPageBreaks ||
              isAllPagesSelected ||
              isFirst ||
              Math.abs(pageIdx - activeFocusedPageIdx) <= 2;
            if (!isNearViewport) {
              if (visiblePageIndices.has(pageIdx) || visiblePageIndices.has(pageIdx - 1) || visiblePageIndices.has(pageIdx + 1) || visiblePageIndices.has(pageIdx - 2) || visiblePageIndices.has(pageIdx + 2)) {
                isNearViewport = true;
              }
            }

            if (!isNearViewport) {
              pageRefs.current[pageIdx] = null;
            }

            return (
              <div 
                key={page.id || `page-${pageIndex}`} 
                ref={(el) => {
                  pageShellRefs.current[pageIdx] = el;
                }}
                data-shell-page-idx={pageIdx}
                className={`relative group/page ${!showPageBreaks ? 'no-page-breaks-group' : ''}`}
                style={{
                  marginBottom: '0px',
                  width: `${paperMetrics.widthCm}cm`,
                  minWidth: `${paperMetrics.widthCm}cm`,
                }}
              >
                {/* Delete Page Quick Button on Page Corner (Available for subsequent pages) */}
                {!isReadMode && pageIdx > 0 && showPageBreaks && (
                  <div className="absolute top-2 left-[-100px] z-30 opacity-70 group-hover/page:opacity-100 transition-opacity no-print">
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        setPageToDelete(pageIdx);
                      }}
                      className="flex items-center gap-1 px-2 py-0.5 rounded-full bg-white dark:bg-slate-800 hover:bg-rose-50 dark:hover:bg-rose-950 text-slate-500 hover:text-rose-600 border border-slate-300 dark:border-slate-700 shadow-md text-[10px] font-bold transition-all active:scale-95 cursor-pointer"
                      title={`حذف الصفحة رقم ${pageNum}`}
                    >
                      <Trash2 className="w-3 h-3 text-rose-500" />
                      <span>حذف صفحة {pageNum}</span>
                    </button>
                  </div>
                )}

                {!isNearViewport ? (
                  <div
                    id={`word-document-page-${pageIdx}`}
                    data-virtualized-page={pageIdx}
                    onClick={(e) => focusAndActivatePage(pageIdx, e.clientX, e.clientY)}
                    className="page-container relative flex flex-col items-center justify-center cursor-text select-none"
                    style={{
                      ...getPageDimensions(),
                      width: `${paperMetrics.widthCm}cm`,
                      minWidth: `${paperMetrics.widthCm}cm`,
                      maxWidth: `${paperMetrics.widthCm}cm`,
                      height: `${pageHeightCm}cm`,
                      minHeight: `${pageHeightCm}cm`,
                      maxHeight: `${pageHeightCm}cm`,
                      backgroundColor: isDarkMode ? '#1e293b' : resolvePageBackground(docState).baseColor,
                      color: isDarkMode ? '#94a3b8' : '#64748b',
                      boxSizing: 'border-box',
                      flexShrink: 0,
                    }}
                  >
                    <div className="text-xs font-bold opacity-75">صفحة {pageNum} من {computedTotalPages}</div>
                    <div className="text-[10px] opacity-50 mt-1">انقر للتنشيط والتحرير الفوري</div>
                  </div>
                ) : (


                  <div
                    id={isFirst ? "word-document-page" : `word-document-page-${pageIdx}`}
                    onClick={(e) => {
                      if (isReadMode) return;
                      const target = e.target as HTMLElement | null;
                      if (!target) return;
                      if (
                        target.closest('[data-header-area="true"]') ||
                        target.closest('[data-footer-area="true"]') ||
                        target.closest('[data-word-target="body"]') ||
                        target.closest('button')
                      ) {
                        return;
                      }
                      focusAndActivatePage(pageIdx, e.clientX, e.clientY);
                    }}
                    className={`page-container word-page-editor editor-page relative flex flex-col items-stretch justify-between ${
                      !isReadMode ? 'cursor-text' : ''
                    } ${
                      isDarkMode ? 'text-slate-100' : 'text-slate-900'
                    } ${isAllPagesSelected ? 'word-page-sheet-selected' : ''}`}
                    style={{
                      ...getPageDimensions(),
                      ...getPageBorderCSS(),
                      width: `var(--page-width, ${paperMetrics.widthCm}cm)`,
                      minWidth: `var(--page-width, ${paperMetrics.widthCm}cm)`,
                      maxWidth: `var(--page-width, ${paperMetrics.widthCm}cm)`,
                      height: 'auto',
                      minHeight: isWebMode ? '100%' : `var(--page-height, ${pageHeightCm}cm)`,
                      maxHeight: 'none',
                      padding: 0,
                      boxSizing: 'border-box',
                      backgroundColor: isDarkMode ? '#1e293b' : resolvePageBackground(docState).baseColor,
                      color: isDarkMode ? '#f8fafc' : (docState.textColor || '#0f172a'),
                      borderColor: docState.themeColor || '#2563eb',
                      fontFamily: 'var(--font-family, inherit)',
                      fontWeight: 'var(--font-weight, 400)' as any,
                      fontSize: 'var(--font-size, 14pt)',
                      lineHeight: 'var(--line-spacing, 1.6)',
                      textAlign: docState.textAlign,
                      direction: docState.direction,
                      overflow: 'visible',
                      flexShrink: 0,
                      marginBottom: '0px',
                      WebkitPrintColorAdjust: 'exact',
                      printColorAdjust: 'exact',
                      ...getBorderInlineStyles(),
                    }}
                  >
                  {/* Authentic Page Border & Decorative Frame */}
                  <PageBorderDecorator 
                    docState={docState} 
                    pageWidthCm={pageWidthCm} 
                    pageHeightCm={pageHeightCm} 
                    totalPages={computedTotalPages}
                    pageNumber={pageNum}
                  />

                  {/* Watermark */}
                  {docState.watermarkText && (
                    <div className="absolute inset-0 flex items-center justify-center pointer-events-none select-none overflow-hidden z-0">
                      <span className="text-slate-300/40 text-7xl font-bold -rotate-45 font-serif uppercase tracking-widest">
                        {docState.watermarkText}
                      </span>
                    </div>
                  )}

                  {/* Optional Dashed Print Margin Guides (حدود الطباعة) */}
                  {docState.showMarginGuides === true && !isWebMode && (
                    <div
                      data-print-margin-guide="true"
                      style={{
                        top: `${activeMargins.top}cm`,
                        bottom: `${activeMargins.bottom}cm`,
                        right: `${activeMargins.right}cm`,
                        left: `${activeMargins.left}cm`,
                      }}
                      className="absolute pointer-events-none border border-dashed border-indigo-400/60 z-20 no-print"
                    />
                  )}

                  {/* Header Area (يظهر فقط عند تفعيل الرأس، مع بقاء الترقيم العلوي متاحاً خارج منطقة النص عند إخفائه) */}
                  {effectiveShowHeader && (
                    <div 
                      data-header-area="true"
                      className={`border-b border-dashed transition-all select-text relative rounded-t-xs group mx-auto ${
                        activeTarget === 'header'
                          ? 'border-blue-500 ring-2 ring-blue-400/40 bg-blue-50/25'
                          : 'border-slate-300 hover:border-blue-400 focus-within:border-blue-500'
                      }`}
                      style={{
                        width: '100%',
                        paddingLeft: `${activeMargins.left}cm`,
                        paddingRight: `${activeMargins.right}cm`,
                        paddingTop: `${docState.showBorders ? '0.35cm' : '0.15cm'}`,
                        paddingBottom: '0.1cm',
                        height: `${headerHeight}cm`,
                        minHeight: `${headerHeight}cm`,
                        maxHeight: `${headerHeight}cm`,
                        boxSizing: 'border-box',
                      }}
                    >
                      <div className="w-full h-full flex items-center justify-between overflow-hidden px-1">
                        <div
                          ref={isFirst ? headerRef : undefined}
                          id={isFirst ? "word-header-editable" : undefined}
                          data-word-target="header"
                          contentEditable={isFirst && !isReadMode}
                          inputMode={suppressSystemKeyboard ? 'none' : 'text'}
                          suppressContentEditableWarning
                          onFocus={() => onTargetFocus?.('header')}
                          onClick={() => onTargetFocus?.('header')}
                          onTouchStart={handleTouchStartCapture}
                          onTouchEnd={handleTouchEndCapture}
                          onInput={() => {
                            if (headerRef.current && onUpdateDoc) {
                              onUpdateDoc({ headerText: headerRef.current.innerText });
                            }
                          }}
                          onKeyUp={handleSelectionOrClick}
                          onMouseUp={handleSelectionOrClick}
                          className="flex-1 focus:outline-none transition-colors overflow-hidden leading-normal"
                          style={{
                            fontFamily: docState.fontFamily,
                            color: docState.textColor || '#1e293b',
                            fontSize: `${Math.max(10, (docState.fontSize || 14) - 2)}pt`,
                            textAlign: docState.textAlign || 'right',
                            direction: docState.direction || 'rtl',
                          }}
                        >
                          {isFirst ? (docState.headerText || '') : (docState.headerText || '')}
                        </div>

                        {pageFormattedNum && docState.pageNumbering?.position?.startsWith('top') && (
                          <div 
                            className={`flex items-center gap-1 font-bold text-slate-600 text-[11px] shrink-0 bg-slate-100/95 px-2.5 py-0.5 rounded-full border border-slate-300 select-none shadow-2xs z-20 ${
                              (docState.pageNumbering?.position || 'top-center') === 'top-center'
                                ? 'absolute left-1/2 -translate-x-1/2'
                                : docState.pageNumbering?.position === 'top-left'
                                ? 'mr-auto ml-1'
                                : 'mr-3'
                            }`}
                            title={`ترقيم الصفحات في الرأس: ${pageFormattedNum}`}
                          >
                            <span className="text-blue-700 font-bold font-sans">{pageFormattedNum}</span>
                          </div>
                        )}
                      </div>
                    </div>
                  )}

                  {!effectiveShowHeader && pageFormattedNum && docState.pageNumbering?.position?.startsWith('top') && (
                    <div
                      className={`absolute top-[2px] left-0 right-0 px-4 flex items-center text-[9.5px] leading-none pointer-events-none select-none z-20 ${
                        docState.pageNumbering?.position === 'top-right'
                          ? 'justify-start'
                          : docState.pageNumbering?.position === 'top-left'
                          ? 'justify-end'
                          : 'justify-center'
                      }`}
                      dir="rtl"
                    >
                      <span className="font-sans font-bold text-blue-700 bg-slate-100/95 px-2 py-0.5 rounded-full border border-slate-300/90 shadow-2xs">
                        {pageFormattedNum}
                      </span>
                    </div>
                  )}

                  {/* Document Body Content (Editable across all pages) */}
                  <div
                    ref={(el) => {
                      if (isFirst) {
                        (editorRef as React.MutableRefObject<HTMLDivElement | null>).current = el;
                      }
                      pageRefs.current[pageIdx] = el;
                      if (el) {
                        const sel = window.getSelection();
                        const hasSelectionInEl = sel && sel.anchorNode && (el === sel.anchorNode || el.contains(sel.anchorNode));
                        const isCurrentActive = document.activeElement === el || el.contains(document.activeElement) || Boolean(hasSelectionInEl);
                        const needsInitialHydration = el.dataset.hydratedPage !== String(pageIdx);
                        if ((!isCurrentActive && needsInitialHydration) || !el.innerHTML || el.innerHTML.trim() === '') {
                          el.innerHTML = pageHtml || '<p><br></p>';
                          if (el.querySelector('ol, ul')) {
                            normalizeEditorListsDirection(el, docState.direction || 'rtl');
                          }
                          el.dataset.hydratedPage = String(pageIdx);
                        }
                      }
                    }}
                    id={isFirst ? "word-body-editable" : `word-body-editable-${pageIdx}`}
                    data-word-target="body"
                    data-page-index={pageIdx}
                    data-all-selected={isAllPagesSelected ? "true" : undefined}
                    dir={docState.direction || 'rtl'}
                    contentEditable={!isReadMode}
                    inputMode={suppressSystemKeyboard ? 'none' : 'text'}
                    suppressContentEditableWarning
                    onScroll={(e) => {
                      if (e.currentTarget.scrollTop !== 0) {
                        e.currentTarget.scrollTop = 0;
                      }
                      if (e.currentTarget.scrollLeft !== 0) {
                        e.currentTarget.scrollLeft = 0;
                      }
                    }}
                    onFocus={(e) => {
                      setActiveFocusedPageIdx(pageIdx);
                      resetInternalScroll();
                      onTargetFocus?.('body');
                      const container = e.currentTarget;
                      const sel = window.getSelection();
                      const curNode = sel && sel.rangeCount > 0 ? sel.getRangeAt(0).startContainer : null;
                      const isDegenerateHostCaret =
                        !sel ||
                        sel.rangeCount === 0 ||
                        !container.contains(curNode) ||
                        (sel.isCollapsed &&
                          sel.getRangeAt(0).startOffset === 0 &&
                          (curNode === container ||
                            (curNode instanceof HTMLElement && isFlowWrapperClass(curNode))));
                      if (
                        isDegenerateHostCaret &&
                        savedSelectionRef.current &&
                        document.contains(savedSelectionRef.current.startContainer) &&
                        container.contains(savedSelectionRef.current.startContainer) &&
                        savedSelectionRef.current.startContainer !== container
                      ) {
                        try {
                          sel?.removeAllRanges();
                          sel?.addRange(savedSelectionRef.current.cloneRange());
                        } catch {}
                      }
                    }}
                    onClick={(e) => {
                      if (isReadMode) return;
                      setActiveFocusedPageIdx(pageIdx);
                      resetInternalScroll();
                      onTargetFocus?.('body');
                      const container = e.currentTarget;
                      const clickTarget = e.target as HTMLElement | null;
                      const insideShape = Boolean(clickTarget?.closest('[data-editor-shape="true"], [data-word-shape="true"], .word-shape-wrapper'));
                      if (insideShape) return;
                      const sel = window.getSelection();
                      const hasExpandedSel = Boolean(sel && !sel.isCollapsed && sel.toString().length > 0);
                      const clickedBlankHost =
                        clickTarget === container ||
                        isFlowWrapperClass(clickTarget);
                      const caretOnHostOnly = Boolean(
                        sel &&
                        sel.isCollapsed &&
                        (sel.anchorNode === container ||
                          (sel.anchorNode instanceof HTMLElement && isFlowWrapperClass(sel.anchorNode)))
                      );
                      if (!hasExpandedSel && (clickedBlankHost || caretOnHostOnly || !sel || sel.rangeCount === 0)) {
                        placeCaretInEditableBody(container, e.clientX, e.clientY);
                      }
                    }}
                    onDoubleClick={(e) => {
                      if (isReadMode) return;
                      const targetEl = e.target as HTMLElement | null;
                      const shapeEl = targetEl?.closest('[data-editor-shape="true"], [data-word-shape="true"], .word-shape-wrapper') as HTMLDivElement | null;
                      if (shapeEl) {
                        e.stopPropagation();
                        activateShapeTextEditing(shapeEl);
                      }
                    }}
                    onTouchStart={handleTouchStartCapture}
                    onTouchMove={handleTouchMoveCapture}
                    onTouchEnd={handleTouchEndCapture}
                    onContextMenu={handleContextMenuOnBody}
                    onCompositionStart={() => {
                      isComposingRef.current = true;
                    }}
                    onCompositionEnd={() => {
                      isComposingRef.current = false;
                      handleInput(pageIdx, false, true);
                      alignCaretToViewportCenter(false);
                    }}
                    onBeforeInput={(e) => {
                      const nativeEvt = e.nativeEvent as InputEvent;
                      const inputType = nativeEvt?.inputType || '';
                      lastInputTypeRef.current = inputType;
                      if (inputType.startsWith('delete')) {
                        pendingIsDeleteOpRef.current = true;
                      }
                      if (
                        inputType === 'insertParagraph' ||
                        inputType === 'insertLineBreak' ||
                        inputType === 'insertFromPaste' ||
                        inputType.startsWith('delete')
                      ) {
                        isComposingRef.current = false;
                      }
                      if (inputType === 'insertFromPaste') {
                        if (lastPasteGuardRef.current.handling || Date.now() - lastPasteGuardRef.current.at < 350) {
                          e.preventDefault();
                          e.stopPropagation();
                          return;
                        }
                        const dt = (nativeEvt as any)?.dataTransfer as DataTransfer | null | undefined;
                        if (dt) {
                          e.preventDefault();
                          e.stopPropagation();
                          runDeduplicatedPaste(dt.getData('text/html') || '', dt.getData('text/plain') || nativeEvt.data || '', pageIdx);
                          return;
                        }
                        if (nativeEvt?.data) {
                          e.preventDefault();
                          e.stopPropagation();
                          runDeduplicatedPaste('', nativeEvt.data, pageIdx);
                          return;
                        }
                      }
                      if (isAllPagesSelected) {
                        if (inputType.startsWith('delete') || inputType === 'insertParagraph' || inputType === 'insertLineBreak') {
                          e.preventDefault();
                          handleDeleteSelection();
                        } else if (inputType === 'insertText' && nativeEvt?.data) {
                          e.preventDefault();
                          handleReplaceSelection(nativeEvt.data);
                        }
                        return;
                      }
                      // Deterministic Enter & Backspace support for Android IME virtual keyboards
                      if (inputType === 'insertParagraph' || (inputType === 'insertText' && nativeEvt?.data === '\n')) {
                        if (performSmartEnterSplit(pageIdx, false)) {
                          e.preventDefault();
                        }
                        return;
                      }
                      if (inputType === 'insertLineBreak') {
                        if (performSmartEnterSplit(pageIdx, true)) {
                          e.preventDefault();
                        }
                        return;
                      }
                      const selAnchorBefore = window.getSelection()?.anchorNode;
                      const selAnchorElBefore = selAnchorBefore
                        ? (selAnchorBefore.nodeType === Node.ELEMENT_NODE ? (selAnchorBefore as HTMLElement) : selAnchorBefore.parentElement)
                        : null;
                      const isInsideShapeBefore = Boolean(selAnchorElBefore?.closest('[data-word-shape="true"], .word-shape-wrapper'));
                      if (
                        !isInsideShapeBefore &&
                        (inputType === 'deleteContentBackward' ||
                          inputType === 'deleteWordBackward' ||
                          inputType === 'deleteSoftLineBackward' ||
                          inputType === 'deleteHardLineBackward')
                      ) {
                        if (pageIdx > 0 && isCaretAtAbsolutePageStart(e.currentTarget)) {
                          if (handleCrossPageBoundaryEdit('backspace', pageIdx)) {
                            e.preventDefault();
                          }
                        } else if (inputType === 'deleteContentBackward' && performIntraPageBackspace(pageIdx)) {
                          e.preventDefault();
                        }
                        return;
                      }
                      if (!isInsideShapeBefore && (inputType === 'deleteContentForward' || inputType === 'deleteWordForward')) {
                        if (pageIdx < unifiedPages.length - 1 && isCaretAtAbsolutePageEnd(e.currentTarget)) {
                          if (handleCrossPageBoundaryEdit('delete', pageIdx)) {
                            e.preventDefault();
                          }
                        } else if (inputType === 'deleteContentForward' && performIntraPageForwardDelete(pageIdx)) {
                          e.preventDefault();
                        }
                      }
                    }}
                    onInput={(e) => {
                      const bodyEl = e.currentTarget;
                      if (
                        bodyEl.children.length === 0 &&
                        !(bodyEl.textContent || '').trim() &&
                        !bodyEl.querySelector('img, table, hr, svg, [data-word-shape], .word-shape-wrapper')
                      ) {
                        bodyEl.innerHTML = '<p><br></p>';
                        const p = bodyEl.firstElementChild as HTMLElement | null;
                        if (p) {
                          try {
                            const sel = window.getSelection();
                            const r = document.createRange();
                            r.setStart(p, 0);
                            r.collapse(true);
                            sel?.removeAllRanges();
                            sel?.addRange(r);
                          } catch {}
                        }
                      }
                      saveExactRange();
                      const nativeEvt = e.nativeEvent as InputEvent;
                      const inputType = nativeEvt?.inputType || lastInputTypeRef.current || '';
                      lastInputTypeRef.current = inputType;
                      const isImmediateBatchInput =
                        inputType === 'deleteByCut' ||
                        inputType === 'insertFromPaste' ||
                        inputType === 'historyUndo' ||
                        inputType === 'historyRedo';
                      const isStructuralTypingInput =
                        inputType === 'insertParagraph' ||
                        inputType === 'insertLineBreak' ||
                        inputType === 'deleteWordBackward' ||
                        inputType === 'deleteWordForward' ||
                        inputType === 'deleteSoftLineBackward' ||
                        inputType === 'deleteHardLineBackward';
                      const isDiscreteDeleteInput =
                        inputType === 'deleteContentBackward' ||
                        inputType === 'deleteContentForward';
                      const selAfterInput = window.getSelection()?.anchorNode;
                      const selAfterEl = selAfterInput
                        ? (selAfterInput.nodeType === Node.ELEMENT_NODE ? (selAfterInput as HTMLElement) : selAfterInput.parentElement)
                        : null;
                      const isInsideShapeInput = Boolean(
                        selAfterEl?.closest('[data-editor-shape="true"], [data-word-shape="true"], .word-shape-wrapper')
                      );
                      if (isImmediateBatchInput && !isInsideShapeInput) {
                        handleInput(pageIdx, true);
                      } else if (isDiscreteDeleteInput && !isComposingRef.current) {
                        pendingIsDeleteOpRef.current = !isInsideShapeInput;
                        const forceUp = !isInsideShapeInput && pageIdx > 0 && isCaretOnFirstVisualLine(bodyEl);
                        if (forceUp) {
                          if (typingSyncTimerRef.current) {
                            clearTimeout(typingSyncTimerRef.current);
                            typingSyncTimerRef.current = null;
                          }
                          pendingTypingPageIdxRef.current = undefined;
                          requestAnimationFrame(() => syncLinkedDocumentFlow(pageIdx, true));
                        } else {
                          handleInput(pageIdx, false, pageIdx < unifiedPages.length - 1);
                        }
                      } else if (isStructuralTypingInput && !isInsideShapeInput) {
                        if (inputType.startsWith('delete')) {
                          pendingIsDeleteOpRef.current = true;
                        }
                        handleInput(pageIdx, false, true);
                      } else {
                        handleInput(pageIdx, false);
                      }
                      alignCaretToViewportCenter(false);
                    }}
                    onKeyDown={(e) => handleKeyDown(e, pageIdx)}
                    onBlur={() => flushPendingTypingSync(pageIdx)}
                    onKeyUp={(e) => {
                      if (lastTableStateRef.current.inTable || ['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Enter', 'Backspace', 'Delete', 'Tab'].includes(e.key)) {
                        handleSelectionOrClick();
                      }
                      if (['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Home', 'End', 'PageUp', 'PageDown', 'Enter'].includes(e.key)) {
                        alignCaretToViewportCenter(false);
                      }
                    }}
                    onMouseUp={handleSelectionOrClick}
                    onPointerDown={(e) => {
                      const targetEl = e.target as HTMLElement | null;
                      const shapeEl = targetEl?.closest('[data-editor-shape="true"], [data-word-shape="true"], .word-shape-wrapper') as HTMLDivElement | null;
                      if (shapeEl && !isReadMode) {
                        setActiveShapeNode(shapeEl);
                        setActiveImageNode(null);
                        if (!targetEl?.closest('.word-shape-text')) {
                          const isFree = window.getComputedStyle(shapeEl).position === 'absolute' || shapeEl.getAttribute('data-free-position') === 'true';
                          startShapeDragOrResize(e, isFree ? 'move-free' : 'move-flow', shapeEl);
                        }
                        return;
                      }
                      const imgEl = targetEl?.closest('img') as HTMLImageElement | null;
                      if (imgEl && !isReadMode) {
                        startImageDragOrResize(e, 'move-flow', imgEl);
                      }
                    }}
                    onCopy={(e) => {
                      if (isAllPagesSelected) {
                        e.preventDefault();
                        const { fullHtml, text } = buildFullDocumentCopyPayload();
                        try {
                          e.clipboardData.setData('text/plain', text);
                          e.clipboardData.setData('text/html', fullHtml);
                        } catch {}
                        try {
                          localStorage.setItem('word_internal_clipboard', text);
                          addClipboardHistoryItem(text, 'word');
                        } catch {}
                      }
                    }}
                    onCut={(e) => {
                      if (isAllPagesSelected) {
                        e.preventDefault();
                        const { fullHtml, text } = buildFullDocumentCopyPayload();
                        try {
                          e.clipboardData.setData('text/plain', text);
                          e.clipboardData.setData('text/html', fullHtml);
                        } catch {}
                        try {
                          localStorage.setItem('word_internal_clipboard', text);
                          addClipboardHistoryItem(text, 'word');
                        } catch {}
                        handleDeleteSelection();
                      }
                    }}
                    onPaste={(e) => handlePasteEvent(e, pageIdx)}
                    data-doc-editor="true"
                    placeholder="ابدأ الكتابة هنا..."
                    spellCheck={false}
                    className={`flex-1 w-full focus:outline-none max-w-none z-10 word-page-editor editable-content-stream ${
                      isAllPagesSelected ? 'word-page-selected-all' : ''
                    } ${
                      activeTarget === 'body' ? 'ring-1 ring-transparent' : ''
                    }`}
                    style={{
                      fontFamily: 'var(--font-family, inherit)',
                      fontWeight: 'var(--font-weight, 400)' as any,
                      fontVariationSettings: `"wght" ${Math.min(900, Math.max(100, parseInt(paperMetrics.capacity.fontWeight || '400', 10) || 400))}`,
                      color: docState.textColor,
                      fontSize: 'var(--font-size, 14pt)',
                      lineHeight: 'var(--line-spacing, 1.6)',
                      direction: docState.direction || 'rtl',
                      unicodeBidi: 'isolate',
                      textAlign: docState.textAlign || (docState.direction === 'ltr' ? 'left' : 'right'),
                      wordSpacing: 'var(--word-spacing, 0px)',
                      letterSpacing: 'var(--letter-spacing, 0px)',
                      fontVariantLigatures: 'normal common-ligatures contextual',
                      fontFeatureSettings: '"kern" 1, "liga" 1, "calt" 1',
                      width: '100%',
                      minWidth: '100%',
                      maxWidth: '100%',
                      alignSelf: 'stretch',
                      paddingLeft: `var(--content-margin-left, ${activeMargins.left}cm)`,
                      paddingRight: `var(--content-margin-right, ${activeMargins.right}cm)`,
                      paddingTop: `var(--content-padding-top, ${paperMetrics.bodyPaddingTopCm}cm)`,
                      paddingBottom: `var(--content-padding-bottom, ${paperMetrics.bodyPaddingBottomCm}cm)`,
                      height: 'auto',
                      minHeight: isWebMode ? '100%' : `var(--content-height, calc(${pageHeightCm}cm - ${paperMetrics.headerHeightCm + paperMetrics.footerHeightCm}cm))`,
                      maxHeight: 'none',
                      overflow: 'visible',
                      position: 'relative',
                      zIndex: 10,
                      boxSizing: 'border-box',
                      flexShrink: 0,
                      touchAction: 'manipulation',
                    }}
                  />

                  {/* Footer Area (Real-Time Footer per page, only when Footer is visible) */}
                  {effectiveShowFooter && (
                    <div 
                      data-footer-area="true"
                      className={`border-t border-dashed transition-all select-text relative text-xs rounded-b-xs group mx-auto ${
                        activeTarget === 'footer'
                          ? 'border-blue-500 ring-2 ring-blue-400/40 bg-blue-50/25'
                          : 'border-slate-300 hover:border-blue-400 focus-within:border-blue-500'
                      }`}
                      style={{
                        width: '100%',
                        paddingLeft: `${activeMargins.left}cm`,
                        paddingRight: `${activeMargins.right}cm`,
                        height: `${footerHeight}cm`,
                        minHeight: `${footerHeight}cm`,
                        maxHeight: `${footerHeight}cm`,
                        boxSizing: 'border-box',
                      }}
                    >
                      <div className="w-full h-full relative flex items-center justify-between overflow-hidden px-3">
                        <div
                          ref={isFirst ? footerRef : undefined}
                          id={isFirst ? "word-footer-editable" : undefined}
                          data-word-target="footer"
                          contentEditable={isFirst && !isReadMode}
                          inputMode={suppressSystemKeyboard ? 'none' : 'text'}
                          suppressContentEditableWarning
                          onFocus={() => onTargetFocus?.('footer')}
                          onClick={() => onTargetFocus?.('footer')}
                          onTouchStart={handleTouchStartCapture}
                          onTouchEnd={handleTouchEndCapture}
                          onInput={() => {
                            if (footerRef.current && onUpdateDoc) {
                              onUpdateDoc({ footerText: footerRef.current.innerText });
                            }
                          }}
                          onKeyUp={handleSelectionOrClick}
                          onMouseUp={handleSelectionOrClick}
                          className="flex-1 focus:outline-none leading-normal transition-colors z-10"
                          style={{
                            fontFamily: docState.fontFamily,
                            color: docState.textColor || '#475569',
                            fontSize: `${Math.max(10, (docState.fontSize || 14) - 3)}pt`,
                            textAlign: docState.textAlign || 'right',
                            direction: docState.direction || 'rtl',
                          }}
                        >
                          {docState.footerText || ''}
                        </div>

                        {pageFormattedNum && (!docState.pageNumbering?.position || !docState.pageNumbering.position.startsWith('top')) && (
                          <div 
                            className={`flex items-center gap-1 font-bold text-slate-700 text-[11px] shrink-0 bg-slate-100/95 px-2.5 py-0.5 rounded-full border border-slate-300/90 select-none shadow-2xs z-20 ${
                              (docState.pageNumbering?.position || 'bottom-center') === 'bottom-center'
                                ? 'absolute left-1/2 -translate-x-1/2'
                                : docState.pageNumbering?.position === 'bottom-left'
                                ? 'mr-auto ml-1'
                                : 'mr-3'
                            }`}
                            title={`ترقيم الصفحات الرسمي في الحاشية السفلية: ${pageFormattedNum}`}
                          >
                            <span className="text-blue-700 font-bold font-sans">{pageFormattedNum}</span>
                          </div>
                        )}
                      </div>
                    </div>
                  )}

                  {/* Dynamic Official Page Numbering Footer (Outside text area when footer is hidden, zero reserved height) */}
                  {showPageBreaks && !effectiveShowFooter && docState.pageNumbering?.enabled !== false && !(docState.pageNumbering?.position || '').startsWith('top') && (
                    <WordPageFooter
                      pageNumber={pageNum}
                      totalPages={computedTotalPages || pages.length}
                      formattedLabel={docState.pageNumbering?.enabled === true ? pageFormattedNum : undefined}
                      position={docState.pageNumbering?.position || 'bottom-center'}
                      printable={docState.pageNumbering?.enabled === true}
                    />
                  )}
                  </div>
                )}
                {/* (Shared dynamic style moved once outside pages loop for RAM efficiency) */}

                {/* Clean Translucent Page Break Strip with Optional Visual Indicators */}
                {!isLast && (
                  <div
                    className={`page-break-divider page-break-indicator group/divider ${showPageBreaks ? '' : 'compact-continuous-divider'} ${
                      manualBreakAfter[pageIdx] ? 'manual-locked-divider' : ''
                    }`}
                    style={{
                      width: `${paperMetrics.widthCm}cm`,
                      maxWidth: `${paperMetrics.widthCm}cm`,
                      height: showPageBreaks ? (docState.showPageBreakMarks !== false ? '0.4cm' : '0.2cm') : '0px',
                      minHeight: showPageBreaks ? (docState.showPageBreakMarks !== false ? '0.4cm' : '0.2cm') : '0px',
                      maxHeight: showPageBreaks ? (docState.showPageBreakMarks !== false ? '0.4cm' : '0.2cm') : '0px',
                    }}
                    onClick={() => {
                      if (isReadMode) return;
                      if (manualBreakAfter[pageIdx]) {
                        handleUnlockPageBreak(pageIdx, pageIdx);
                        return;
                      }
                      if (showPageBreaks) {
                        focusPageAtStart(pageIdx + 1);
                      }
                    }}
                    onDoubleClick={() => {
                      if (manualBreakAfter[pageIdx]) {
                        handleUnlockPageBreak(pageIdx, pageIdx);
                        return;
                      }
                      if (onUpdateDoc) {
                        const nextShow = !showPageBreaks;
                        if (!nextShow) {
                          const mergedHtml = mergeLinkedFlowHtml(docState?.contentHtml || '');
                          onUpdateDoc({
                            showPageBreaks: false,
                            viewLayoutMode: 'continuous',
                            contentHtml: mergedHtml,
                          });
                        } else {
                          onUpdateDoc({
                            showPageBreaks: true,
                            viewLayoutMode: 'paginated',
                          });
                        }
                      }
                    }}
                    title={
                      manualBreakAfter[pageIdx]
                        ? 'فاصل يدوي مقيد - انقر لفتحه والسماح بالتدفق العكسي والمتصل بين الصفحتين'
                        : showPageBreaks
                        ? 'فاصل صفحات متصل وخفيف - انقر لنقل التركيز أو التبديل'
                        : 'فاصل صفحات مخفي - انقر نقراً مزدوجاً لإظهار فواصل الصفحات'
                    }
                  >
                    {showPageBreaks && docState.showPageBreakMarks !== false && !manualBreakAfter[pageIdx] && (
                      <span className="absolute right-3 top-1/2 -translate-y-1/2 z-10 px-2 py-0.5 rounded-full bg-slate-200/90 text-slate-700 text-[9px] font-bold border border-slate-300 select-none shadow-2xs no-print pointer-events-none">
                        📄 فاصل صفحات ({pageNum} ← {pageNum + 1})
                      </span>
                    )}

                    {showPageBreaks && manualBreakAfter[pageIdx] && !isReadMode && (
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          handleUnlockPageBreak(pageIdx, pageIdx);
                        }}
                        className="absolute left-1/2 -translate-x-1/2 top-1/2 -translate-y-1/2 z-20 px-2.5 py-0.5 rounded-full bg-blue-50/95 hover:bg-blue-600 text-blue-700 hover:text-white border border-blue-300 shadow-xs text-[9.5px] font-bold transition-all whitespace-nowrap cursor-pointer no-print"
                        title="إلغاء عزل هذه الصفحة والسماح بالتدفق العكسي للنصوص بين الصفحات بحرية"
                      >
                        🔗 فتح الفاصل للتدفق العكسي
                      </button>
                    )}
                  </div>
                )}
              </div>
            );
          })}

          {/* Single Shared Dynamic Styles for Line Spacing, Paragraph Spacing, Word Spacing, Indent & Page Breaks */}
          <style>{`
            @media print {
              @page {
                size: ${pageWidthCm}cm ${pageHeightCm}cm ${isLandscape ? 'landscape' : 'portrait'};
                margin: 0;
              }
              body {
                margin: 0 !important;
                padding: 0 !important;
                background: white !important;
              }
              .no-print, button:not(.page-container *), [contenteditable="false"]:not(.page-container *) {
                display: none !important;
              }
              .page-container.word-page-editor {
                width: ${pageWidthCm}cm !important;
                min-width: ${pageWidthCm}cm !important;
                max-width: ${pageWidthCm}cm !important;
                height: ${pageHeightCm}cm !important;
                min-height: ${pageHeightCm}cm !important;
                max-height: ${pageHeightCm}cm !important;
                box-shadow: none !important;
                border: none !important;
                margin: 0 auto !important;
                padding: 0 !important;
                page-break-after: always !important;
                break-after: page !important;
                overflow: hidden !important;
                -webkit-print-color-adjust: exact !important;
                print-color-adjust: exact !important;
              }
              .page-container.word-page-editor:last-of-type {
                page-break-after: avoid !important;
                break-after: avoid !important;
              }
            }
            :root {
              --page-width: ${pageWidthCm}cm;
              --page-height: ${pageHeightCm}cm;
              --header-height: ${paperMetrics.headerHeightCm}cm;
              --footer-height: ${paperMetrics.footerHeightCm}cm;
              --content-height: calc(${pageHeightCm}cm - ${paperMetrics.headerHeightCm + paperMetrics.footerHeightCm}cm);
              --content-padding-top: ${paperMetrics.bodyPaddingTopCm}cm;
              --content-padding-bottom: ${paperMetrics.bodyPaddingBottomCm}cm;
              --content-margin-left: ${activeMargins.left}cm;
              --content-margin-right: ${activeMargins.right}cm;
              --line-spacing: ${paperMetrics.capacity.lineSpacing};
              --font-size: ${paperMetrics.capacity.fontSizePt}pt;
              --font-family: ${paperMetrics.capacity.fontFamily};
              --font-weight: ${paperMetrics.capacity.fontWeight};
              --word-spacing: ${paperMetrics.capacity.wordSpacingCss};
              --letter-spacing: ${paperMetrics.capacity.letterSpacingCss};
            }
            .page-container.word-page-editor {
              width: var(--page-width, ${pageWidthCm}cm) !important;
              min-width: var(--page-width, ${pageWidthCm}cm) !important;
              max-width: var(--page-width, ${pageWidthCm}cm) !important;
              height: auto !important;
              min-height: var(--page-height, ${pageHeightCm}cm) !important;
              max-height: none !important;
              overflow: visible !important;
              box-sizing: border-box !important;
            }
            .editor-container[data-view-mode="web"] {
              padding: 2rem;
            }
            .editor-page {
              width: var(--page-width-px, var(--page-width, ${pageWidthCm}cm));
              min-height: var(--page-height-px, var(--page-height, ${pageHeightCm}cm));
              height: auto;
              max-height: none;
              overflow: visible;
              padding-top: var(--page-padding-top-px, 0);
              padding-bottom: var(--page-padding-bottom-px, 0);
              box-sizing: border-box;
              position: relative;
            }

            /* في وضع الويب: حاوية المحتوى height: auto; min-height: 100%; overflow: visible; */
            .editor-container[data-view-mode="web"] .editor-page,
            .editor-container[data-view-mode="web"] .page-container,
            .editor-container[data-view-mode="web"] .word-page-editor {
              height: auto !important;
              min-height: 100% !important;
              max-height: none !important;
              overflow: visible !important;
              box-shadow: none !important;
              border-radius: 0 !important;
            }

            .editor-container[data-view-mode="web"] [data-doc-editor="true"] {
              height: auto !important;
              min-height: 100% !important;
              max-height: none !important;
              overflow: visible !important;
            }

            /* إظهار أو إخفاء فواصل الصفحات بصرياً فقط دون أي فراغ إضافي */
            .editor-container[data-show-page-breaks="false"] .page-break-indicator,
            .editor-container[data-show-page-breaks="false"] .page-break-divider,
            .editor-container[data-view-mode="web"] .page-break-indicator,
            .editor-container[data-view-mode="web"] .page-break-divider {
              display: none !important;
              height: 0 !important;
              min-height: 0 !important;
              max-height: 0 !important;
              margin: 0 !important;
              padding: 0 !important;
            }
            ${buildUnifiedWordContentCss('[data-doc-editor="true"]', paperMetrics)}
            [data-doc-editor="true"] {
              width: 100% !important;
              min-width: 100% !important;
              max-width: 100% !important;
              height: auto !important;
              min-height: var(--content-height, calc(${pageHeightCm}cm - ${paperMetrics.headerHeightCm + paperMetrics.footerHeightCm}cm)) !important;
              max-height: none !important;
              overflow: visible !important;
              line-height: var(--line-spacing, ${paperMetrics.capacity.lineSpacing}) !important;
              font-size: var(--font-size, ${paperMetrics.capacity.fontSizePt}pt) !important;
              color: ${docState.textColor || '#000000'};
              -webkit-font-smoothing: antialiased;
              -webkit-text-size-adjust: 100% !important;
              text-size-adjust: 100% !important;
              caret-color: ${isDarkMode ? '#60a5fa' : '#2563eb'} !important;
              outline: none !important;
              word-wrap: break-word !important;
              overflow-wrap: break-word !important;
              word-break: normal !important;
              box-sizing: border-box !important;
            }
            [data-doc-editor="true"] td, [data-doc-editor="true"] th {
              max-width: 100% !important;
            }
            [data-doc-editor="true"] p {
              position: relative;
            }
            [data-doc-editor="true"] p:empty::before {
              content: '\\FEFF' !important;
            }
            [data-doc-editor="true"]:empty:before {
              content: "ابدأ الكتابة هنا... أو الصق محتوى المستند";
              color: #94a3b8;
              pointer-events: none;
              display: block;
              font-style: italic;
            }
            /* وضع الويب والتدفق المستمر: إلغاء تقييد الارتفاع وجعله تلقائياً وسلساً */
            .editor-container[data-view-mode="web"] .editor-page,
            .editor-container[data-view-mode="web"] .page-container,
            .editor-container[data-view-mode="web"] .word-page-editor,
            .editor-container[data-view-mode="web"] [data-doc-editor="true"],
            .pages-wrapper.no-page-breaks .editor-page,
            .pages-wrapper.no-page-breaks .page-container,
            .pages-wrapper.no-page-breaks .word-page-editor,
            .pages-wrapper.no-page-breaks [data-doc-editor="true"],
            .pages-wrapper.continuous-flow-mode .editor-page,
            .pages-wrapper.continuous-flow-mode .page-container,
            .pages-wrapper.continuous-flow-mode .word-page-editor,
            .pages-wrapper.continuous-flow-mode [data-doc-editor="true"] {
              height: auto !important;
              min-height: 100% !important;
              max-height: none !important;
              overflow: visible !important;
              box-shadow: none !important;
              border-radius: 0 !important;
            }
            .page-container {
              box-shadow: 0 16px 40px -8px rgba(15, 23, 42, 0.16), 0 0 1px 1px rgba(15, 23, 42, 0.08);
              transition: box-shadow 0.25s ease, border-color 0.25s ease;
              border-radius: 6px;
              border: 1px solid rgba(203, 213, 225, 0.9);
              box-sizing: border-box !important;
              background-color: #ffffff;
            }
            .editor-page {
              transition: box-shadow 0.2s ease, border-color 0.2s ease;
            }
            .editor-container:not([data-view-mode="web"]) .editor-page:hover {
              border-color: rgba(59, 130, 246, 0.55);
              box-shadow: 0 22px 50px -8px rgba(37, 99, 235, 0.2), 0 0 0 1px rgba(59, 130, 246, 0.35);
            }
            .page-container:hover {
              box-shadow: 0 20px 48px -6px rgba(15, 23, 42, 0.2), 0 0 1px 1px rgba(15, 23, 42, 0.12);
              border-color: rgba(148, 163, 184, 0.9);
            }
            .page-container:focus-within {
              box-shadow: 0 22px 52px -6px rgba(37, 99, 235, 0.18), 0 0 0 2px rgba(37, 99, 235, 0.35);
              border-color: rgba(37, 99, 235, 0.8);
            }
            .page-break {
              height: 0.2cm !important;
            }
            .word-page-break {
              display: block !important;
              page-break-after: always !important;
              break-after: page !important;
              clear: both !important;
              position: relative !important;
              z-index: 0 !important;
              height: 0.2cm !important;
              min-height: 0.2cm !important;
              max-height: 0.2cm !important;
              line-height: 0.2cm !important;
              margin: 0 !important;
              padding: 0 !important;
              background: rgba(59, 130, 246, 0.08) !important;
              border-top: 1px dashed rgba(59, 130, 246, 0.28) !important;
              border-bottom: none !important;
              border-radius: 0 !important;
              user-select: none !important;
              pointer-events: none !important;
              overflow: hidden !important;
              outline: none !important;
              -webkit-user-modify: read-only !important;
            }
            .word-page-break::before {
              content: '' !important;
              position: absolute !important;
              top: 50% !important;
              left: 0 !important;
              right: 0 !important;
              height: 1px !important;
              border-bottom: 1px dashed rgba(59, 130, 246, 0.3) !important;
              opacity: 0.55 !important;
              transform: translateY(-50%) !important;
            }
            .word-page-break::after {
              content: none !important;
              display: none !important;
            }
            .word-section-break {
              page-break-before: always;
              break-before: page;
              clear: both;
              margin: 0 !important;
              height: 0.2cm !important;
            }
            .document-section-content {
              position: relative;
              margin-top: 12px;
            }
            @media print {
              .word-page-break {
                page-break-after: always !important;
                break-after: page !important;
                display: block !important;
                visibility: hidden !important;
                height: 0 !important;
                margin: 0 !important;
                padding: 0 !important;
                border: none !important;
              }
              .word-page-break::before {
                display: none !important;
              }
              .no-print {
                display: none !important;
              }
            }
          `}</style>

          {/* Add New Page Quick Action Button at Document Bottom */}
          {!isReadMode && (
            <div className="no-print flex flex-col items-center justify-center py-6 gap-2 w-full">
              <button
                type="button"
                onClick={() => onAddNewPage ? onAddNewPage('end') : onInsertPageBreak?.()}
                className="group flex items-center gap-2.5 px-6 py-2.5 bg-white hover:bg-blue-50 text-blue-700 hover:text-blue-800 border-2 border-dashed border-blue-300 hover:border-blue-500 rounded-xl font-bold text-xs shadow-xs hover:shadow-md transition-all active:scale-98 cursor-pointer"
                title="إضافة صفحة جديدة فارغة إلى نهاية المستند مع فاصل صفحات تلقائي"
              >
                <span className="w-5 h-5 rounded-full bg-blue-100 group-hover:bg-blue-600 text-blue-600 group-hover:text-white flex items-center justify-center font-bold text-xs transition-colors">
                  +
                </span>
                <span>إضافة صفحة جديدة ضمن المستند (مع فاصل صفحات تلقائي)</span>
                <span className="text-[10px] bg-blue-100/80 text-blue-800 px-2.5 py-0.5 rounded-full font-sans">
                  صفحة {unifiedPages.length + 1}
                </span>
              </button>
              <div className="text-[11px] text-slate-400 flex items-center gap-2 select-none">
                <span>💡 تلميح: يمكنك أيضاً الضغط على</span>
                <kbd className="px-1.5 py-0.5 bg-slate-200 text-slate-700 rounded font-mono text-[10px] font-bold">Ctrl + Enter</kbd>
                <span>لإدراج فاصل صفحات فوري</span>
              </div>
            </div>
          )}
        </div>

        {/* Live Paragraph Drop Indicator when Dragging Inline/Float Image */}
        {dropIndicatorRect && (
          <div
            className="no-print pointer-events-none absolute z-50 h-1 bg-blue-500 rounded-full shadow-md transition-all"
            style={{
              top: `${dropIndicatorRect.top}px`,
              left: `${dropIndicatorRect.left}px`,
              width: `${dropIndicatorRect.width}px`,
            }}
          >
            <span className="absolute -top-2.5 right-2 bg-blue-600 text-white text-[9px] font-bold px-1.5 py-0.2 rounded-full">
              إفلات الصورة هنا
            </span>
          </div>
        )}

        {/* Smart Snap Lines when Dragging Image Freely */}
        {snapLines && (
          <div
            className="no-print pointer-events-none absolute z-35"
            style={{
              top: `${snapLines.pageTop}px`,
              left: `${snapLines.pageLeft}px`,
              width: `${snapLines.pageWidth}px`,
              height: `${snapLines.pageHeight}px`,
            }}
          >
            {snapLines.verticalX !== null && (
              <div
                className="absolute top-0 bottom-0 border-l-2 border-dashed border-sky-500/85"
                style={{ left: `${snapLines.verticalX}px` }}
              />
            )}
            {snapLines.horizontalY !== null && (
              <div
                className="absolute left-0 right-0 border-t-2 border-dashed border-sky-500/85"
                style={{ top: `${snapLines.horizontalY}px` }}
              />
            )}
          </div>
        )}

        {/* Clean Interactive Image Selection Box (Zero Floating Toolbars — Controlled Exclusively from Bottom Ribbon) */}
        {activeImageNode && activeImageBox && !isReadMode && (
          <div
            className="image-selection-overlay no-print pointer-events-none absolute z-30 border-2 border-emerald-600 rounded-xs shadow-sm"
            style={{
              top: `${activeImageBox.top}px`,
              left: `${activeImageBox.left}px`,
              width: `${activeImageBox.width}px`,
              height: `${activeImageBox.height}px`,
              backgroundImage: activeImageBox.hideBgPreview
                ? 'linear-gradient(45deg, rgba(148,163,184,0.22) 25%, transparent 25%), linear-gradient(-45deg, rgba(148,163,184,0.22) 25%, transparent 25%), linear-gradient(45deg, transparent 75%, rgba(148,163,184,0.22) 75%), linear-gradient(-45deg, transparent 75%, rgba(148,163,184,0.22) 75%)'
                : undefined,
              backgroundSize: activeImageBox.hideBgPreview ? '14px 14px' : undefined,
              backgroundPosition: activeImageBox.hideBgPreview ? '0 0, 0 7px, 7px -7px, -7px 0' : undefined,
            }}
          >
            {/* Touch/Drag Capture Surface inside Selection Box when No Canvas Tool Active */}
            {imageToolMode === 'none' && (
              <div
                onPointerDown={(e) =>
                  startImageDragOrResize(e, activeImageBox.isFree ? 'move-free' : 'move-flow', activeImageNode)
                }
                className="pointer-events-auto absolute inset-0 cursor-grab active:cursor-grabbing touch-none"
                title={
                  activeImageBox.isFree
                    ? 'اسحب بإصبع واحد لتحريك الصورة بحرية'
                    : 'اسحب بإصبع واحد لتحريك الصورة مع التفاف النص الديناميكي'
                }
              />
            )}

            {/* Inline Interactive Canvas Overlay for Crop, Freehand Crop, Lasso Cutout & Brush/Eraser */}
            {imageToolMode !== 'none' && (
              <InlineImageCanvasOverlay
                toolMode={imageToolMode}
                width={activeImageBox.width}
                height={activeImageBox.height}
                brushSize={brushSize}
                brushHardness={brushHardness}
                cropBounds={cropBounds}
                onChangeCropBounds={setCropBounds}
                polygonPoints={polygonPoints}
                onChangePolygonPoints={setPolygonPoints}
                strokeCanvasRef={imageStrokeCanvasRef}
              />
            )}

            {/* 8 Edge & Corner Resize Handles (Touch Friendly) */}
            {(['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const).map((handle) => (
              <div
                key={handle}
                onPointerDown={(e) => startImageDragOrResize(e, 'resize', activeImageNode, handle)}
                className={`pointer-events-auto absolute w-3.5 h-3.5 bg-white border-2 border-emerald-600 rounded-full shadow-md touch-none z-40 ${
                  handle === 'nw'
                    ? '-top-2 -left-2 cursor-nwse-resize'
                    : handle === 'ne'
                    ? '-top-2 -right-2 cursor-nesw-resize'
                    : handle === 'sw'
                    ? '-bottom-2 -left-2 cursor-nesw-resize'
                    : handle === 'se'
                    ? '-bottom-2 -right-2 cursor-nwse-resize'
                    : handle === 'n'
                    ? '-top-2 left-1/2 -translate-x-1/2 cursor-ns-resize'
                    : handle === 's'
                    ? '-bottom-2 left-1/2 -translate-x-1/2 cursor-ns-resize'
                    : handle === 'w'
                    ? 'top-1/2 -translate-y-1/2 -left-2 cursor-ew-resize'
                    : 'top-1/2 -translate-y-1/2 -right-2 cursor-ew-resize'
                }`}
                title="اسحب لتغيير حجم الصورة"
              />
            ))}
          </div>
        )}

        {/* Interactive Table Selection Overlay: Bottom-Left Touch Resize Handle, Row/Column Border Drag Dividers & Multi-Cell Range Highlight (Zero Floating Toolbar) */}
        {activeTableNode && activeTableBox && !isReadMode && (
          <div
            className="table-selection-overlay no-print pointer-events-none absolute z-25 border border-amber-500/75 rounded-xs"
            style={{
              top: `${activeTableBox.top}px`,
              left: `${activeTableBox.left}px`,
              width: `${activeTableBox.width}px`,
              height: `${activeTableBox.height}px`,
            }}
          >
            {activeTableBox.selectedCellRects.map((cr, idx) => (
              <div
                key={`sel-cell-${idx}`}
                className="pointer-events-none absolute bg-amber-400/20 border-2 border-amber-500/80"
                style={{
                  top: `${cr.top}px`,
                  left: `${cr.left}px`,
                  width: `${cr.width}px`,
                  height: `${cr.height}px`,
                }}
              />
            ))}

            {activeTableBox.colDividers.map((div) => (
              <div
                key={`col-div-${div.colIndex}`}
                onPointerDown={(e) =>
                  startTableResizeOrDividerDrag(e, 'col-divider', activeTableNode, div.colIndex, 0)
                }
                className="pointer-events-auto absolute top-0 bottom-0 w-2.5 -translate-x-1/2 cursor-col-resize touch-none hover:bg-amber-400/35 transition-colors z-30"
                style={{ left: `${div.x}px` }}
                title="اسحب لضبط عرض العمود مباشرة"
              />
            ))}

            {activeTableBox.rowDividers.map((div) => (
              <div
                key={`row-div-${div.rowIndex}`}
                onPointerDown={(e) =>
                  startTableResizeOrDividerDrag(e, 'row-divider', activeTableNode, 0, div.rowIndex)
                }
                className="pointer-events-auto absolute left-0 right-0 h-2.5 -translate-y-1/2 cursor-row-resize touch-none hover:bg-amber-400/35 transition-colors z-30"
                style={{ top: `${div.y}px` }}
                title="اسحب لضبط ارتفاع الصف مباشرة"
              />
            ))}

            <div
              onPointerDown={(e) =>
                startTableResizeOrDividerDrag(e, 'resize-table', activeTableNode, 0, 0)
              }
              className="pointer-events-auto absolute -bottom-3 -left-3 w-6 h-6 rounded-full bg-gradient-to-br from-amber-400 to-orange-500 border-2 border-white shadow-lg flex items-center justify-center cursor-nesw-resize touch-none z-40 active:scale-110 transition-transform"
              title="اسحب بإصبع واحد لتغيير أبعاد الجدول (العرض والارتفاع) بدقة"
            >
              <Move className="w-3 h-3 text-white" />
            </div>

            {tableDragReadout && (
              <div className="pointer-events-none absolute -bottom-9 left-0 bg-slate-900/90 text-white text-[10px] font-mono font-bold px-2 py-0.5 rounded shadow-md whitespace-nowrap z-40">
                {tableDragReadout.width} × {tableDragReadout.height} px
              </div>
            )}
          </div>
        )}

        {/* Interactive Shape Selection Box, 8 Resize Handles, Rotation Handle & Flat Contextual Controls */}
        {activeShapeNode && activeShapeBox && !isReadMode && (
          <div
            className="shape-selection-overlay no-print pointer-events-none absolute z-35 border-2 border-indigo-600 rounded-xs shadow-sm"
            style={{
              top: `${activeShapeBox.top}px`,
              left: `${activeShapeBox.left}px`,
              width: `${activeShapeBox.width}px`,
              height: `${activeShapeBox.height}px`,
              transform: activeShapeBox.rotationDeg ? `rotate(${activeShapeBox.rotationDeg}deg)` : undefined,
              transformOrigin: 'center center',
            }}
          >
            {/* Drag & Double-Click-to-Edit surface for closed shapes without active text */}
            {!activeShapeBox.hasText && (
              <div
                onPointerDown={(e) =>
                  startShapeDragOrResize(e, activeShapeBox.isFree ? 'move-free' : 'move-flow', activeShapeNode)
                }
                onDoubleClick={(e) => {
                  e.stopPropagation();
                  activateShapeTextEditing(activeShapeNode);
                }}
                className="pointer-events-auto absolute inset-0 cursor-grab active:cursor-grabbing touch-none"
                title={activeShapeBox.canEditText ? 'اسحب للتحريك أو انقر مرتين لإضافة نص داخل الشكل' : 'اسحب لتحريك الشكل'}
              />
            )}

            {/* Contextual Flat Control Bar Above Shape */}
            <div
              dir="rtl"
              onMouseDown={(e) => e.preventDefault()}
              className="pointer-events-auto absolute -top-10 right-0 flex items-center gap-1 bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-lg shadow-lg px-1.5 py-1 whitespace-nowrap z-50"
            >
              <button
                type="button"
                onPointerDown={(e) =>
                  startShapeDragOrResize(e, activeShapeBox.isFree ? 'move-free' : 'move-flow', activeShapeNode)
                }
                className="flex items-center gap-1 px-1.5 h-6 rounded bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-[10px] font-bold cursor-grab active:cursor-grabbing touch-none"
                title="اسحب لتحريك الشكل أو مربع النص"
              >
                <Move className="w-3 h-3" />
                <span>تحريك</span>
              </button>

              {activeShapeBox.canEditText && (
                <button
                  type="button"
                  onClick={() => activateShapeTextEditing(activeShapeNode)}
                  className="flex items-center gap-1 px-1.5 h-6 rounded bg-slate-100 hover:bg-slate-200 text-slate-700 text-[10px] font-bold cursor-pointer"
                  title="تحرير النص داخل الشكل"
                >
                  <Type className="w-3 h-3" />
                  <span>نص</span>
                </button>
              )}

              <div className="w-px h-4 bg-slate-200 dark:bg-slate-700" />

              {/* Quick Theme Color Swatches */}
              {[
                { id: 'blue', fill: '#eff6ff', stroke: '#2563eb', text: '#1e3a8a', label: 'أزرق' },
                { id: 'emerald', fill: '#f0fdf4', stroke: '#16a34a', text: '#14532d', label: 'أخضر' },
                { id: 'amber', fill: '#fffbeb', stroke: '#d97706', text: '#78350f', label: 'ذهبي' },
                { id: 'rose', fill: '#fef2f2', stroke: '#dc2626', text: '#7f1d1d', label: 'أحمر' },
                { id: 'slate', fill: '#f8fafc', stroke: '#334155', text: '#0f172a', label: 'رمادي' },
              ].map((sw) => (
                <button
                  key={sw.id}
                  type="button"
                  onClick={() => handleStyleShapeColor(sw.fill, sw.stroke, sw.text)}
                  className="w-4 h-4 rounded-sm border border-slate-300 hover:scale-110 transition-transform cursor-pointer"
                  style={{ backgroundColor: sw.stroke }}
                  title={`تطبيق لون ${sw.label}`}
                />
              ))}

              <div className="w-px h-4 bg-slate-200 dark:bg-slate-700" />

              <button
                type="button"
                onClick={() => handleAlignShape('right')}
                className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 cursor-pointer"
                title="محاذاة لليمين"
              >
                <AlignRight className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onClick={() => handleAlignShape('center')}
                className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 cursor-pointer"
                title="توسيط"
              >
                <AlignCenter className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onClick={() => handleAlignShape('left')}
                className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 cursor-pointer"
                title="محاذاة لليسار"
              >
                <AlignLeft className="w-3.5 h-3.5" />
              </button>

              <div className="w-px h-4 bg-slate-200 dark:bg-slate-700" />

              <button
                type="button"
                onClick={() => handleWrapShape(activeShapeBox.isFree ? 'inline' : 'in-front')}
                className={`px-1.5 h-6 rounded text-[10px] font-semibold cursor-pointer ${
                  activeShapeBox.isFree
                    ? 'bg-amber-100 text-amber-900 border border-amber-300'
                    : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
                }`}
                title={activeShapeBox.isFree ? 'تبديل إلى ضمن السطر' : 'تبديل إلى تحريك حر فوق الصفحة'}
              >
                {activeShapeBox.isFree ? 'حر' : 'ضمن السطر'}
              </button>

              {activeShapeBox.rotationDeg !== 0 && (
                <button
                  type="button"
                  onClick={() => handleRotateShape(0)}
                  className="flex items-center gap-0.5 px-1.5 h-6 rounded bg-slate-100 hover:bg-slate-200 text-slate-700 text-[10px] font-mono font-bold cursor-pointer"
                  title="إعادة التدوير إلى 0°"
                >
                  <RotateCcw className="w-3 h-3" />
                  <span>{activeShapeBox.rotationDeg}°</span>
                </button>
              )}

              <button
                type="button"
                onClick={() => handleMoveShape('up')}
                className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 cursor-pointer"
                title="تحريك للأعلى"
              >
                <ArrowUp className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onClick={() => handleMoveShape('down')}
                className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 cursor-pointer"
                title="تحريك للأسفل"
              >
                <ArrowDown className="w-3.5 h-3.5" />
              </button>

              <button
                type="button"
                onClick={handleDeleteShape}
                className="p-1 rounded bg-rose-50 hover:bg-rose-100 text-rose-600 cursor-pointer"
                title="حذف الشكل"
              >
                <Trash2 className="w-3.5 h-3.5" />
              </button>
            </div>

            {/* 8 Edge & Corner Resize Handles */}
            {(['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const).map((handle) => (
              <div
                key={`shape-handle-${handle}`}
                onPointerDown={(e) => startShapeDragOrResize(e, 'resize', activeShapeNode, handle)}
                className={`pointer-events-auto absolute w-3 h-3 bg-white border-2 border-indigo-600 rounded-sm shadow-md touch-none z-40 ${
                  handle === 'nw'
                    ? '-top-1.5 -left-1.5 cursor-nwse-resize'
                    : handle === 'ne'
                    ? '-top-1.5 -right-1.5 cursor-nesw-resize'
                    : handle === 'sw'
                    ? '-bottom-1.5 -left-1.5 cursor-nesw-resize'
                    : handle === 'se'
                    ? '-bottom-1.5 -right-1.5 cursor-nwse-resize'
                    : handle === 'n'
                    ? '-top-1.5 left-1/2 -translate-x-1/2 cursor-ns-resize'
                    : handle === 's'
                    ? '-bottom-1.5 left-1/2 -translate-x-1/2 cursor-ns-resize'
                    : handle === 'w'
                    ? 'top-1/2 -translate-y-1/2 -left-1.5 cursor-ew-resize'
                    : 'top-1/2 -translate-y-1/2 -right-1.5 cursor-ew-resize'
                }`}
                title="اسحب لتغيير حجم الشكل"
              />
            ))}

            {/* Bottom-Center Rotation Stem & Interactive Handle */}
            <div className="pointer-events-none absolute -bottom-7 left-1/2 -translate-x-1/2 flex flex-col items-center z-40">
              <div className="w-px h-3 bg-indigo-500" />
              <button
                type="button"
                onPointerDown={(e) => startShapeDragOrResize(e, 'rotate', activeShapeNode)}
                className="pointer-events-auto w-5 h-5 rounded-full bg-white border-2 border-indigo-600 shadow-md flex items-center justify-center text-indigo-600 hover:bg-indigo-50 cursor-grab active:cursor-grabbing touch-none"
                title="اسحب لتدوير الشكل (مع Shift للتثبيت كل 15°)"
              >
                <RotateCw className="w-2.5 h-2.5" />
              </button>
              {shapeRotateReadout !== null && (
                <div className="mt-1 bg-slate-900/90 text-white text-[10px] font-mono font-bold px-1.5 py-0.5 rounded shadow-md whitespace-nowrap">
                  {shapeRotateReadout}°
                </div>
              )}
            </div>
          </div>
        )}
      </div>



      {/* Spell Check Suggestions Context Menu */}
      {spellMenu.show && (
        <div 
          className="fixed z-50 bg-white text-slate-900 shadow-2xl rounded-xl border border-slate-200 py-2.5 px-3 flex flex-col gap-2 animate-in fade-in zoom-in-95 duration-150 min-w-[220px] max-w-[280px]"
          style={{ 
            top: `${Math.min(window.innerHeight - 260, Math.max(10, spellMenu.y))}px`, 
            left: `${Math.min(window.innerWidth - 290, Math.max(10, spellMenu.x - 50))}px` 
          }}
          dir="rtl"
        >
          <div className="flex items-center justify-between pb-1.5 border-b border-slate-100 text-xs">
            <span className={`font-bold flex items-center gap-1.5 truncate max-w-[190px] ${spellMenu.type === 'split-word' ? 'text-amber-700' : 'text-rose-600'}`}>
              <span className={`w-2 h-2 rounded-full animate-pulse shrink-0 ${spellMenu.type === 'split-word' ? 'bg-amber-500' : 'bg-rose-500'}`}></span>
              <span className="truncate">
                {spellMenu.type === 'split-word' ? `كلمة مقطّعة: "${spellMenu.word}"` : `تنبيه لغوي: "${spellMenu.word}"`}
              </span>
            </span>
            <button
              onClick={() => setSpellMenu(prev => ({ ...prev, show: false }))}
              className="p-1 hover:bg-slate-100 rounded text-slate-400 hover:text-slate-600 transition cursor-pointer"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>

          {spellMenu.explanation && (
            <div className="text-[11px] text-amber-900 bg-amber-50 border border-amber-200/80 rounded-lg p-2 leading-relaxed font-medium">
              💡 {spellMenu.explanation}
            </div>
          )}

          <div className="text-[11px] text-slate-500 font-semibold px-0.5">
            {spellMenu.type === 'split-word' ? 'اقتراح الدمج المتصل:' : 'اقتراحات التصحيح:'}
          </div>
          <div className="flex flex-col gap-1 max-h-[160px] overflow-y-auto">
            {spellMenu.suggestions.map((sugg, idx) => (
              <button
                key={`sugg-${idx}`}
                onClick={() => handleApplySpellSuggestion(sugg)}
                className="w-full text-right px-2.5 py-1.5 text-xs font-bold bg-emerald-50 hover:bg-emerald-100 text-emerald-900 rounded-lg transition flex items-center justify-between group cursor-pointer border border-emerald-200/60"
              >
                <span>{sugg}</span>
                <Check className="w-3.5 h-3.5 text-emerald-600 opacity-0 group-hover:opacity-100 transition-opacity" />
              </button>
            ))}
          </div>

          <button
            type="button"
            onClick={handleFixAllSplitArabicWords}
            className={`w-full py-1.5 px-2.5 rounded-lg text-[11px] font-bold transition text-center cursor-pointer border flex items-center justify-center gap-1.5 ${
              spellMenu.type === 'split-word'
                ? 'bg-amber-500 hover:bg-amber-600 text-white border-amber-600 shadow-xs'
                : 'bg-amber-50 hover:bg-amber-100 text-amber-800 border-amber-200'
            }`}
            title="دمج كافة الكلمات العربية المقطّعة وإزالة المحارف الخفية وضبط تباعد الحروف على 0px عبر المستند بالكامل"
          >
            <span>إصلاح كافة الكلمات المقطّعة في المستند</span>
          </button>

          <div className="pt-1.5 border-t border-slate-100 flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => handleAddToDictionary(spellMenu.word)}
              className="flex-1 py-1.5 px-2 bg-indigo-50 hover:bg-indigo-100 text-indigo-800 border border-indigo-200 rounded-md text-[10.5px] font-bold transition text-center cursor-pointer flex items-center justify-center gap-1"
              title="حفظ الكلمة في القاموس الشخصي الدائم وعدم تمييزها كخطأ مستقبلاً"
            >
              <span>إضافة إلى القاموس</span>
            </button>
            <button
              type="button"
              onClick={() => handleIgnoreWord(spellMenu.word)}
              className="flex-1 py-1.5 px-2 bg-slate-100 hover:bg-slate-200 text-slate-700 border border-slate-200 rounded-md text-[10.5px] font-bold transition text-center cursor-pointer flex items-center justify-center gap-1"
              title="تجاهل التنبيه في جلسة العمل الحالية فقط"
            >
              <span>تجاهل</span>
            </button>
          </div>
        </div>
      )}

      {/* Delete Page Confirmation Modal */}
      {pageToDelete !== null && (
        <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-4 animate-in fade-in" dir="rtl">
          <div className="bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-2xl p-5 max-w-sm w-full shadow-2xl text-right">
            <div className="w-10 h-10 rounded-xl bg-rose-100 text-rose-600 flex items-center justify-center mb-3">
              <Trash2 className="w-5 h-5" />
            </div>
            <h3 className="text-sm font-bold text-slate-800 dark:text-slate-100 mb-1">
              تأكيد حذف الصفحة رقم {pageToDelete + 1}
            </h3>
            <p className="text-xs text-slate-600 dark:text-slate-400 mb-4 leading-relaxed">
              {unifiedPages.length <= 1 
                ? 'هذه هي الصفحة الوحيدة في المستند. حذفها سيؤدي إلى تفريغ محتواها بالكامل والبدء من جديد.' 
                : `هل أنت متأكد من رغبتك في حذف الصفحة رقم (${pageToDelete + 1}) من المستند؟ سيتم إزالة كافة محتويات هذه الصفحة وفواصلها.`}
            </p>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => executeDeletePage(pageToDelete)}
                className="flex-1 py-2 bg-rose-600 hover:bg-rose-700 text-white rounded-xl text-xs font-bold transition shadow-xs cursor-pointer"
              >
                تأكيد الحذف
              </button>
              <button
                type="button"
                onClick={() => setPageToDelete(null)}
                className="flex-1 py-2 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-300 rounded-xl text-xs font-bold transition cursor-pointer"
              >
                إلغاء
              </button>
            </div>
          </div>
        </div>
      )}








      {/* Desktop-Word Floating Hyperlink Action Bar (Strictly hidden in Print & PDF Export) */}
      {!isReadMode && activeLinkNode && activeLinkData && activeLinkBox && (
        <div
          className="word-hyperlink-popover no-print fixed z-[99950] bg-white/95 backdrop-blur-md border border-slate-300 shadow-2xl rounded-xl p-2 flex flex-col gap-1.5 text-right"
          style={{
            top: activeLinkBox.top,
            left: activeLinkBox.left,
            width: activeLinkBox.width,
          }}
          dir="rtl"
          data-hyperlink-ui="true"
          data-print-hide="true"
          onMouseDown={(e) => e.preventDefault()}
        >
          <div className="flex items-center justify-between gap-2 text-[10.5px]">
            <div className="flex items-center gap-1.5 min-w-0">
              <Link2 className="w-3.5 h-3.5 text-blue-600 shrink-0" />
              <span className="font-extrabold text-slate-800 truncate">{getHyperlinkTypeLabelAr(activeLinkData.type)}</span>
              <span
                className={`px-1.5 py-0.5 rounded font-bold text-[9px] shrink-0 ${
                  activeLinkData.syncState === 'synced'
                    ? 'bg-emerald-100 text-emerald-800 border border-emerald-200'
                    : activeLinkData.syncState === 'internal'
                    ? 'bg-amber-100 text-amber-800 border border-amber-200'
                    : activeLinkData.syncState === 'linked'
                    ? 'bg-blue-100 text-blue-800 border border-blue-200'
                    : 'bg-slate-100 text-slate-700 border border-slate-200'
                }`}
              >
                {getHyperlinkSyncLabelAr(activeLinkData.syncState)}
              </span>
            </div>
            <button
              type="button"
              onClick={() => {
                setActiveLinkNode(null);
                setActiveLinkData(null);
                setActiveLinkBox(null);
              }}
              className="p-0.5 rounded hover:bg-slate-200 text-slate-500 cursor-pointer"
              aria-label="إخفاء شريط الارتباط"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
          <div className="text-[10px] font-mono text-slate-500 truncate bg-slate-50 border border-slate-200 rounded px-2 py-0.5" dir="ltr">
            {activeLinkData.url}
          </div>
          <div className="flex items-center gap-1">
            <button
              type="button"
              onClick={() => handleOpenHyperlinkTarget(activeLinkData)}
              className="flex-1 flex items-center justify-center gap-1 py-1 px-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-[10.5px] font-bold transition cursor-pointer"
              title="فتح الرابط مباشرة (أو Ctrl+نقر فوق الرابط)"
            >
              <ExternalLink className="w-3 h-3" />
              <span>فتح</span>
            </button>
            <button
              type="button"
              onClick={() => {
                onOpenHyperlinkModal?.({ ...activeLinkData, isEditing: true });
              }}
              className="flex-1 flex items-center justify-center gap-1 py-1 px-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-800 text-[10.5px] font-bold transition cursor-pointer"
              title="تحرير بيانات الارتباط التشعبي"
            >
              <Edit3 className="w-3 h-3" />
              <span>تعديل</span>
            </button>
            <button
              type="button"
              onClick={() => {
                navigator.clipboard?.writeText(activeLinkData.url).catch(() => {});
                setLinkCopiedFeedback(true);
                setTimeout(() => setLinkCopiedFeedback(false), 1400);
              }}
              className="flex-1 flex items-center justify-center gap-1 py-1 px-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-800 text-[10.5px] font-bold transition cursor-pointer"
              title="نسخ عنوان الرابط"
            >
              {linkCopiedFeedback ? <Check className="w-3 h-3 text-emerald-600" /> : <Copy className="w-3 h-3" />}
              <span>{linkCopiedFeedback ? 'نُسخ' : 'نسخ'}</span>
            </button>
            <button
              type="button"
              onClick={() => handleRemoveActiveHyperlink(activeLinkNode)}
              className="flex-1 flex items-center justify-center gap-1 py-1 px-1.5 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 text-[10.5px] font-bold transition cursor-pointer"
              title="إزالة الارتباط مع الإبقاء على النص"
            >
              <Trash2 className="w-3 h-3" />
              <span>إزالة</span>
            </button>
          </div>
        </div>
      )}

      {/* Interactive Horizontal and Vertical Scrollbars matching the attached screenshot */}
      <WorkspaceScrollbars workspaceRef={workspaceRef} showRuler={docState.showRuler} />

      </div>
    </div>
  );
});