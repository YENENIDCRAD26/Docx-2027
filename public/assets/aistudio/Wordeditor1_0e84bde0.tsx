import React, { useEffect, useRef, useState, useCallback, useMemo } from 'react';
import { WordDocumentState } from '../../types';
import { PageBorderDecorator } from './PageBorderDecorator';
import { WorkspaceScrollbars } from './WorkspaceScrollbars';
import { checkTextSpelling, ignoreWordLocally } from '../../utils/spellChecker';
import { clearFormattingInParagraphs } from '../../utils/formattingUtils';
import { memoryManager } from '../../utils/memoryManager';
import {
  resolveWordDocumentMetrics,
  buildUnifiedWordContentCss,
  calculateUnifiedDocumentPagesWithMeta,
  reassembleLinkedDocumentHtml,
  MANUAL_PAGE_BREAK_HTML,
  deduplicateConsecutiveHtmlBlocks,
  CSS_PX_PER_CM
} from '../../utils/paperDimensions';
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
  Layers
} from 'lucide-react';
import { ImageCropModal } from './ImageInsertModal';

export interface WordEditorAction {
  id: number;
  type: 'table' | 'image' | 'selectAll' | 'clipboard' | string;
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
  onUndo?: () => void;
  onRedo?: () => void;
  canUndo?: boolean;
  canRedo?: boolean;
  onExecCommand?: (command: string, value?: string) => void;
}

export interface WordPageFooterProps {
  pageNumber: number;
  totalPages: number;
  className?: string;
}

export const WordPageFooter: React.FC<WordPageFooterProps> = ({ pageNumber, totalPages, className = '' }) => (
  <div
    className={`absolute bottom-2.5 left-0 right-0 px-8 flex justify-center items-center text-[10px] text-slate-400 select-none pt-1 no-print pointer-events-none z-20 ${className}`}
    dir="rtl"
  >
    <span className="font-mono font-bold text-slate-500 bg-slate-100/80 px-2.5 py-0.5 rounded-full border border-slate-200/80">
      صفحة {pageNumber} من {totalPages}
    </span>
  </div>
);

export const WordEditor: React.FC<WordEditorProps> = ({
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
  suppressSystemKeyboard = false,
  onAddNewPage,
  onInsertPageBreak,
  onDeletePage,
  onSelectImage,
  onExecCommand
}) => {
  const isUpdatingFromState = useRef(false);
  const lastSyncedHtmlRef = useRef<string>(docState.contentHtml || '');

  // إظهار فواصل الصفحات بصرياً فقط دون تغيير ارتفاع الورقة أو منطق التدفق
  const showPageBreaks = docState.showPageBreaks !== false && docState.viewLayoutMode !== 'continuous' && !isReadMode;

  const pageRefs = useRef<(HTMLDivElement | null)[]>([]);
  const pageShellRefs = useRef<(HTMLDivElement | null)[]>([]);
  const workspaceRef = useRef<HTMLDivElement>(null);
  const horizontalRulerRef = useRef<HTMLDivElement>(null);

  const [pageToDelete, setPageToDelete] = useState<number | null>(null);
  const [visiblePageIndices, setVisiblePageIndices] = useState<Set<number>>(() => new Set([0, 1, 2]));
  const [activeFocusedPageIdx, setActiveFocusedPageIdx] = useState<number>(0);
  const [fontsVersion, setFontsVersion] = useState(0);

  // Direct In-place Header and Footer Editable Refs
  const headerRef = useRef<HTMLDivElement>(null);
  const footerRef = useRef<HTMLDivElement>(null);

  // Table Floating Controls & Draggable Toolbar State
  const [activeTableNode, setActiveTableNode] = useState<HTMLTableElement | null>(null);
  const [activeCellNode, setActiveCellNode] = useState<HTMLTableCellElement | null>(null);
  const [showTableColorMenu, setShowTableColorMenu] = useState(false);
  const [showTableFormatMenu, setShowTableFormatMenu] = useState(false);
  const [tableToolbarPos, setTableToolbarPos] = useState<{ x: number; y: number } | null>(null);
  const tableToolbarDragRef = useRef<{
    startX: number;
    startY: number;
    origX: number;
    origY: number;
  } | null>(null);

  // Image Floating Controls, Interactive Drag/Resize & Cropping
  const [activeImageNode, setActiveImageNode] = useState<HTMLImageElement | null>(null);
  const [isImageCropOpen, setIsImageCropOpen] = useState(false);
  const [activeImageBox, setActiveImageBox] = useState<{
    top: number;
    left: number;
    width: number;
    height: number;
    isFree: boolean;
    rotationDeg: number;
  } | null>(null);
  const [dropIndicatorRect, setDropIndicatorRect] = useState<{
    top: number;
    left: number;
    width: number;
  } | null>(null);
  const imageDragSessionRef = useRef<{
    type: 'move-free' | 'move-flow' | 'resize';
    handle?: 'nw' | 'ne' | 'sw' | 'se';
    img: HTMLImageElement;
    startX: number;
    startY: number;
    startWidth: number;
    startLeft: number;
    startTop: number;
    pageEl: HTMLElement;
    zoomScale: number;
    hasMoved: boolean;
    dropTargetBlock: HTMLElement | null;
    dropPosition: 'before' | 'after';
  } | null>(null);

  // Spell Checker state
  const [isSpellCheckActive] = useState<boolean>(true);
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

  // Multi-Page Full Document Selection State
  const [isAllPagesSelected, setIsAllPagesSelected] = useState<boolean>(false);
  const longPressTimerRef = useRef<any>(null);
  const touchStartPos = useRef<{ x: number; y: number; time: number } | null>(null);
  const savedSelectionRef = useRef<Range | null>(null);
  const pendingFocusClickRef = useRef<{ pageIdx: number; clientX?: number; clientY?: number } | null>(null);
  const pendingCaretRestoreRef = useRef<{
    pageIdx: number;
    blockIdx: number;
    offsetInBlock: number;
    totalCharOffset: number;
  } | null>(null);
  const forceDomReflowSyncRef = useRef<boolean>(false);
  const isComposingRef = useRef<boolean>(false);
  const lastInputTypeRef = useRef<string>('');

  // Ruler & Cursor state
  const [cursorYCm, setCursorYCm] = useState<{ pageIdx: number; cm: number } | null>(null);
  const [cursorXCm, setCursorXCm] = useState<number | null>(null);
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

  useEffect(() => {
    if (typeof document === 'undefined' || !('fonts' in document)) return;
    let cancelled = false;
    const bumpFonts = () => {
      if (!cancelled) setFontsVersion((v) => v + 1);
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
        top: mtb !== undefined && !isNaN(mtb) ? mtb : (custom?.top ?? 1.8),
        bottom: mtb !== undefined && !isNaN(mtb) ? mtb : (custom?.bottom ?? 1.8),
        left: mlr !== undefined && !isNaN(mlr) ? mlr : (custom?.left ?? 1.8),
        right: mlr !== undefined && !isNaN(mlr) ? mlr : (custom?.right ?? 1.8),
      };
    }
    return custom;
  }, [(docState as any).marginTopBottom, (docState as any).marginLeftRight, docState.customMargins]);

  const effectiveMargins = ((docState as any).marginTopBottom !== undefined || (docState as any).marginLeftRight !== undefined)
    ? 'custom'
    : docState.margins;

  const paperMetrics = useMemo(() => {
    return resolveWordDocumentMetrics(docState, {
      paperSize: effectivePaperSize,
      orientation: docState.orientation,
      zoom: docState.zoom,
      margins: effectiveMargins,
      customMargins: effectiveCustomMargins,
    });
  }, [
    effectivePaperSize,
    docState.orientation,
    docState.zoom,
    effectiveMargins,
    effectiveCustomMargins,
    docState.showHeader,
    docState.showFooter,
    docState.showBorders,
    docState.borderStyle,
    docState.fontSize,
    docState.lineSpacing,
    docState.fontFamily,
    docState.wordSpacing,
    docState.paragraphSpacingBefore,
    docState.paragraphSpacingAfter,
    docState.firstLineIndent,
    docState.textAlign,
    docState.direction,
  ]);

  const isLandscape = paperMetrics.isLandscape;
  const pageWidthCm = paperMetrics.widthCm;
  const pageHeightCm = paperMetrics.heightCm;

  // Unified Document Pages + Manual Break Metadata
  const paginationMeta = useMemo(() => {
    return calculateUnifiedDocumentPagesWithMeta(docState.contentHtml, paperMetrics);
  }, [docState.contentHtml, paperMetrics, fontsVersion]);

  const unifiedPages = paginationMeta.pages;
  const manualBreakAfter = paginationMeta.manualBreakAfter;

  const pages = useMemo(() => {
    return unifiedPages.map((html, idx) => ({
      id: `page-${idx}`,
      html,
    }));
  }, [unifiedPages]);

  const computedTotalPages = Math.max(1, unifiedPages.length);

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

  const focusPageAtStart = useCallback((pageIndex: number, attempts = 0) => {
    const el = pageRefs.current[pageIndex] || (pageIndex === 0 ? editorRef.current : null);
    if (el) {
      el.focus({ preventScroll: true });
      try {
        let root: HTMLElement = el;
        if (el.children.length === 1 && el.firstElementChild?.classList.contains('court-memo-document')) {
          root = el.firstElementChild as HTMLElement;
        }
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

  const executeDeletePage = useCallback((targetIdx: number) => {
    if (unifiedPages.length <= 1) {
      if (typeof window !== 'undefined' && window.confirm ? confirm('المستند يحتوي على صفحة واحدة فقط. هل تريد إفراغ محتوى هذه الصفحة بالكامل؟') : true) {
        handleDeselectAll();
        lastSyncedHtmlRef.current = '<p><br></p>';
        onUpdateContent('<p><br></p>');
        if (editorRef.current) {
          editorRef.current.innerHTML = '<p><br></p>';
        }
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
  }, [unifiedPages, manualBreakAfter, handleDeselectAll, onUpdateContent, onDeletePage, editorRef]);

  useEffect(() => {
    const handleMouseMove = (e: MouseEvent) => {
      if (!tableToolbarDragRef.current) return;
      const dx = e.clientX - tableToolbarDragRef.current.startX;
      const dy = e.clientY - tableToolbarDragRef.current.startY;
      setTableToolbarPos({
        x: tableToolbarDragRef.current.origX + dx,
        y: tableToolbarDragRef.current.origY + dy,
      });
    };
    const handleMouseUp = () => {
      tableToolbarDragRef.current = null;
    };
    const handleTouchMove = (e: TouchEvent) => {
      if (!tableToolbarDragRef.current || !e.touches[0]) return;
      const dx = e.touches[0].clientX - tableToolbarDragRef.current.startX;
      const dy = e.touches[0].clientY - tableToolbarDragRef.current.startY;
      setTableToolbarPos({
        x: tableToolbarDragRef.current.origX + dx,
        y: tableToolbarDragRef.current.origY + dy,
      });
    };
    const handleTouchEnd = () => {
      tableToolbarDragRef.current = null;
    };

    window.addEventListener('mousemove', handleMouseMove);
    window.addEventListener('mouseup', handleMouseUp);
    window.addEventListener('touchmove', handleTouchMove);
    window.addEventListener('touchend', handleTouchEnd);
    return () => {
      window.removeEventListener('mousemove', handleMouseMove);
      window.removeEventListener('mouseup', handleMouseUp);
      window.removeEventListener('touchmove', handleTouchMove);
      window.removeEventListener('touchend', handleTouchEnd);
    };
  }, []);

  const handleTableToolbarDragStart = (e: React.MouseEvent | React.TouchEvent) => {
    e.stopPropagation();
    const clientX = 'touches' in e ? e.touches[0].clientX : e.clientX;
    const clientY = 'touches' in e ? e.touches[0].clientY : e.clientY;
    const toolbarEl = (e.currentTarget as HTMLElement).closest('.table-floating-toolbar') as HTMLElement;
    const rect = toolbarEl ? toolbarEl.getBoundingClientRect() : { left: 100, top: 100 };

    tableToolbarDragRef.current = {
      startX: clientX,
      startY: clientY,
      origX: tableToolbarPos ? tableToolbarPos.x : rect.left,
      origY: tableToolbarPos ? tableToolbarPos.y : rect.top,
    };
  };

  useEffect(() => {
    if (onSelectImage) {
      onSelectImage(Boolean(activeImageNode));
    }
  }, [activeImageNode, onSelectImage]);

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

  const setCaretPosition = useCallback((element: HTMLElement, offset: number) => {
    const sel = window.getSelection();
    if (!sel) return;
    try {
      let currentOffset = 0;
      const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT, null);
      let node: Text | null;
      while ((node = walker.nextNode() as Text | null)) {
        const nodeLength = node.nodeValue?.length || 0;
        if (currentOffset + nodeLength >= offset) {
          const range = document.createRange();
          range.setStart(node, Math.max(0, Math.min(offset - currentOffset, nodeLength)));
          range.collapse(true);
          sel.removeAllRanges();
          sel.addRange(range);
          return;
        }
        currentOffset += nodeLength;
      }
      const range = document.createRange();
      range.selectNodeContents(element);
      range.collapse(false);
      sel.removeAllRanges();
      sel.addRange(range);
    } catch {
      element.focus();
    }
  }, []);

  const saveExactRange = useCallback(() => {
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      try {
        savedSelectionRef.current = sel.getRangeAt(0).cloneRange();
      } catch {
        savedSelectionRef.current = null;
      }
    }
  }, []);

  const saveCaretPosition = useCallback((context: HTMLElement) => {
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) return null;
    const range = selection.getRangeAt(0);

    let charOffset = 0;
    try {
      const preCaretRange = range.cloneRange();
      preCaretRange.selectNodeContents(context);
      preCaretRange.setEnd(range.endContainer, range.endOffset);
      charOffset = preCaretRange.toString().length;
    } catch {
      charOffset = 0;
    }

    let blockIdx = -1;
    let offsetInBlock = 0;
    try {
      let root: HTMLElement = context;
      if (context.children.length === 1 && context.firstElementChild?.classList.contains('court-memo-document')) {
        root = context.firstElementChild as HTMLElement;
      }
      const children = Array.from(root.children) as HTMLElement[];
      blockIdx = children.findIndex((c) => c === range.startContainer || c.contains(range.startContainer));
      if (blockIdx >= 0) {
        const blockRange = document.createRange();
        blockRange.selectNodeContents(children[blockIdx]);
        blockRange.setEnd(range.startContainer, range.startOffset);
        offsetInBlock = blockRange.toString().length;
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
      offsetInBlock,
      context,
    };
  }, []);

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
        let root: HTMLElement = targetContext;
        if (targetContext.children.length === 1 && targetContext.firstElementChild?.classList.contains('court-memo-document')) {
          root = targetContext.firstElementChild as HTMLElement;
        }
        const blk = root.children[savedPosition.blockIdx] as HTMLElement | undefined;
        if (blk) {
          let cur = 0;
          const walker = document.createTreeWalker(blk, NodeFilter.SHOW_TEXT, null);
          let node: Text | null;
          while ((node = walker.nextNode() as Text | null)) {
            const len = node.nodeValue?.length || 0;
            if (cur + len >= savedPosition.offsetInBlock) {
              const r = document.createRange();
              r.setStart(node, Math.max(0, Math.min(savedPosition.offsetInBlock - cur, len)));
              r.collapse(true);
              selection.removeAllRanges();
              selection.addRange(r);
              return;
            }
            cur += len;
          }
          const leaf = (blk.tagName === 'UL' || blk.tagName === 'OL') && blk.firstElementChild
            ? (blk.firstElementChild as HTMLElement)
            : blk;
          const r = document.createRange();
          if (savedPosition.offsetInBlock === 0) {
            r.setStart(leaf, 0);
          } else {
            r.selectNodeContents(leaf);
          }
          r.collapse(savedPosition.offsetInBlock === 0);
          selection.removeAllRanges();
          selection.addRange(r);
          return;
        }
      } catch {}
    }

    if (targetContext && typeof savedPosition.charOffset === 'number') {
      setCaretPosition(targetContext, savedPosition.charOffset);
    }
  }, [setCaretPosition]);

  const isCaretAtAbsolutePageStart = useCallback((pageEl: HTMLElement): boolean => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !sel.isCollapsed) return false;
    try {
      const range = sel.getRangeAt(0);
      let root: HTMLElement = pageEl;
      if (pageEl.children.length === 1 && pageEl.firstElementChild?.classList.contains('court-memo-document')) {
        root = pageEl.firstElementChild as HTMLElement;
      }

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
        if (preFrag.querySelector('br, img, table, hr')) return false;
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
      let root: HTMLElement = pageEl;
      if (pageEl.children.length === 1 && pageEl.firstElementChild?.classList.contains('court-memo-document')) {
        root = pageEl.firstElementChild as HTMLElement;
      }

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
        if (postFrag.querySelector('br, img, table, hr')) return false;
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

  const restoreCaretToTarget = useCallback((target: {
    pageIdx: number;
    blockIdx: number;
    offsetInBlock: number;
    totalCharOffset: number;
  }, attempt = 0) => {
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
      let container: HTMLElement = el;
      if (el.children.length === 1 && el.firstElementChild?.classList.contains('court-memo-document')) {
        container = el.firstElementChild as HTMLElement;
      }

      const targetBlock = container.children[target.blockIdx] as HTMLElement | undefined;
      if (targetBlock) {
        let currentOffset = 0;
        const walker = document.createTreeWalker(targetBlock, NodeFilter.SHOW_TEXT, null);
        let node: Text | null;
        while ((node = walker.nextNode() as Text | null)) {
          const len = node.nodeValue?.length || 0;
          if (currentOffset + len >= target.offsetInBlock) {
            const range = document.createRange();
            range.setStart(node, Math.max(0, Math.min(target.offsetInBlock - currentOffset, len)));
            range.collapse(true);
            sel.removeAllRanges();
            sel.addRange(range);
            return;
          }
          currentOffset += len;
        }
        const leafTarget =
          (targetBlock.tagName === 'UL' || targetBlock.tagName === 'OL') && targetBlock.firstElementChild
            ? (targetBlock.firstElementChild as HTMLElement)
            : targetBlock;
        const range = document.createRange();
        if (target.offsetInBlock === 0) {
          range.setStart(leafTarget, 0);
        } else {
          range.selectNodeContents(leafTarget);
        }
        range.collapse(target.offsetInBlock === 0);
        sel.removeAllRanges();
        sel.addRange(range);
        return;
      }
    } catch {}

    setCaretPosition(el, target.totalCharOffset);
  }, [editorRef, setCaretPosition]);

  const ensureEditableBodyHasParagraph = useCallback((container: HTMLElement): HTMLElement => {
    let root: HTMLElement = container;
    if (container.children.length === 1 && container.firstElementChild?.classList.contains('court-memo-document')) {
      root = container.firstElementChild as HTMLElement;
    }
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
        if (el === bodyEl || el.classList.contains('court-memo-document')) return false;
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

  // Synchronize DOM elements for ALL pages when unifiedPages or docState.contentHtml changes
  useEffect(() => {
    const pendingCaret = pendingCaretRestoreRef.current;
    const forceReflowSync = Boolean(pendingCaret) || forceDomReflowSyncRef.current;
    forceDomReflowSyncRef.current = false;
    const normalizedIncoming = docState.contentHtml || '';
    const isExternalChange = lastSyncedHtmlRef.current !== normalizedIncoming;

    if (isExternalChange || forceReflowSync) {
      isUpdatingFromState.current = false;
      lastSyncedHtmlRef.current = normalizedIncoming;
    }

    unifiedPages.forEach((sliceHtml, idx) => {
      const el = pageRefs.current[idx] || (idx === 0 ? editorRef.current : null);
      if (!el) return;

      let sanitizedSlice = sliceHtml || '<p><br></p>';
      sanitizedSlice = sanitizedSlice.replace(/(<p[^>]*>\s*(?:<br\s*\/?>)?\s*<\/p>\s*)+$/gi, '');
      if (!sanitizedSlice.trim()) sanitizedSlice = '<p><br></p>';

      const sel = window.getSelection();
      const hasSelectionInEl = sel && sel.anchorNode && (el === sel.anchorNode || el.contains(sel.anchorNode));
      const isCurrentActive = document.activeElement === el || el.contains(document.activeElement) || Boolean(hasSelectionInEl);

      if (forceReflowSync || isExternalChange || !isCurrentActive) {
        if (el.innerHTML.trim() !== sanitizedSlice.trim()) {
          const savedPosition = !forceReflowSync && isCurrentActive ? saveCaretPosition(el) : null;
          el.innerHTML = sanitizedSlice;
          el.dataset.hydratedPage = String(idx);
          memoryManager.optimizeContainerImages(el);
          if (!forceReflowSync && isCurrentActive && savedPosition) {
            restoreCaretPosition(savedPosition, el);
          }
        }
      }
    });

    if (pendingCaret) {
      setActiveFocusedPageIdx(pendingCaret.pageIdx);
      pendingCaretRestoreRef.current = null;
      requestAnimationFrame(() => {
        restoreCaretToTarget(pendingCaret);
      });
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
  }, [unifiedPages, docState.contentHtml, saveCaretPosition, restoreCaretPosition, restoreCaretToTarget, placeCaretInEditableBody, editorRef]);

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
    pageRefs.current.forEach((el) => {
      if (el) {
        if (el.scrollTop !== 0) el.scrollTop = 0;
        if (el.scrollLeft !== 0) el.scrollLeft = 0;
      }
    });
    if (editorRef.current) {
      if (editorRef.current.scrollTop !== 0) editorRef.current.scrollTop = 0;
      if (editorRef.current.scrollLeft !== 0) editorRef.current.scrollLeft = 0;
    }
  }, [editorRef]);

  useEffect(() => {
    resetInternalScroll();
    const timer = setTimeout(resetInternalScroll, 30);
    return () => clearTimeout(timer);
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

  const stripCaretMarkerFromHtml = useCallback((html: string): string => {
    return (html || '').replace(/<span[^>]*data-word-caret="1"[^>]*>[\s\S]*?<\/span>/gi, '');
  }, []);

  const getPageFlowSignature = useCallback((html: string): string => {
    return (html || '')
      .replace(/<span[^>]*data-word-caret="1"[^>]*>[\s\S]*?<\/span>/gi, '')
      .replace(/<span[^>]*class="[^"]*spellcheck-error[^"]*"[^>]*>([\s\S]*?)<\/span>/gi, '$1')
      .replace(/<(p|div|li|h[1-6]|tr)[^>]*>/gi, '|$1:')
      .replace(/<br\s*\/?>/gi, '<br>')
      .replace(/<[^>]*>/g, '')
      .replace(/&nbsp;/gi, ' ')
      .replace(/[\u200B\uFEFF]/g, '')
      .replace(/\s+/g, ' ')
      .trim();
  }, []);

  const findCaretTargetInPages = useCallback((markedPages: string[]) => {
    for (let pIdx = 0; pIdx < markedPages.length; pIdx++) {
      const pageHtml = markedPages[pIdx] || '';
      if (!pageHtml.includes('data-word-caret="1"')) continue;

      const probe = document.createElement('div');
      probe.innerHTML = pageHtml;
      const marker = probe.querySelector('[data-word-caret="1"]');
      if (!marker) continue;

      let totalCharOffset = 0;
      try {
        const pre = document.createRange();
        pre.selectNodeContents(probe);
        pre.setEndBefore(marker);
        totalCharOffset = pre.toString().length;
      } catch {
        totalCharOffset = 0;
      }

      let root: HTMLElement = probe;
      if (probe.children.length === 1 && probe.firstElementChild?.classList.contains('court-memo-document')) {
        root = probe.firstElementChild as HTMLElement;
      }

      const rootChildren = Array.from(root.children) as HTMLElement[];
      let blockIdx = rootChildren.findIndex((child) => child === marker || child.contains(marker));
      if (blockIdx < 0) blockIdx = 0;

      let offsetInBlock = 0;
      const targetBlock = rootChildren[blockIdx];
      if (targetBlock) {
        try {
          const blockRange = document.createRange();
          blockRange.selectNodeContents(targetBlock);
          blockRange.setEndBefore(marker);
          offsetInBlock = blockRange.toString().length;
        } catch {
          offsetInBlock = 0;
        }
      }

      return { pageIdx: pIdx, blockIdx, offsetInBlock, totalCharOffset };
    }
    return null;
  }, []);

  // Measure actual rendered content height inside a page editor ignoring trailing blank lines
  const measureUnscaledContentHeightPx = useCallback((el: HTMLElement): number => {
    try {
      const zoomScale = Math.max(0.1, (docState.zoom || 100) / 100);
      const cs = window.getComputedStyle(el);
      const padTop = parseFloat(cs.paddingTop) || 0;
      const elRect = el.getBoundingClientRect();
      const contentStartTop = elRect.top + padTop * zoomScale;

      let container: HTMLElement = el;
      if (el.children.length === 1 && el.firstElementChild?.classList.contains('court-memo-document')) {
        container = el.firstElementChild as HTMLElement;
      }

      let maxChildBottom = contentStartTop;
      const children = Array.from(container.children) as HTMLElement[];
      for (const child of children) {
        if (
          child.getAttribute('data-page-break') === 'true' ||
          child.classList.contains('word-page-break')
        ) {
          continue;
        }
        const isBlankPara =
          (child.tagName === 'P' || child.tagName === 'DIV') &&
          !child.textContent?.trim() &&
          !child.querySelector('img, table, hr');
        if (isBlankPara) continue;

        const rect = child.getBoundingClientRect();
        if (rect.bottom > maxChildBottom) {
          maxChildBottom = rect.bottom;
        }
      }

      if (children.length === 0 && (el.textContent || '').trim().length > 0) {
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
  }, [docState.zoom]);

  // تدفق أمامي وعكسي متطابق وثابت في وضع المستند ووضع الويب
  const syncLinkedDocumentFlow = useCallback((activePageIndex?: number, forceRepaginate = false, overrideManualBreakAfter?: boolean[]) => {
    isUpdatingFromState.current = true;
    const effectiveManualBreaks = overrideManualBreakAfter || manualBreakAfter;

    const cleanIntraPageDuplicateFlowAttrs = (chunkHtml: string): string => {
      if (!chunkHtml) return '';
      try {
        let cleaned = chunkHtml;
        cleaned = cleaned.replace(/(<p[^>]*>\s*(?:<br\s*\/?>)?\s*<\/p>\s*){2,}/gi, '<p><br></p>');

        const probe = document.createElement('div');
        probe.innerHTML = cleaned;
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
    for (let i = 0; i < unifiedPages.length; i++) {
      const el = pageRefs.current[i] || (i === 0 ? editorRef.current : null);
      const inner = el ? el.innerHTML : (unifiedPages[i] || '');
      const normalized = cleanIntraPageDuplicateFlowAttrs(
        stripCaretMarkerFromHtml(inner).replace(/<(p|div)([^>]*)>\s*<\/\1>/gi, '<$1$2><br></$1>')
      );
      cleanChunks.push(normalized);
    }

    const rawCombined = reassembleLinkedDocumentHtml(cleanChunks, effectiveManualBreaks, MANUAL_PAGE_BREAK_HTML);
    const cleanCombined = deduplicateConsecutiveHtmlBlocks(rawCombined);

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
      return Math.max(0, Math.min(activeFocusedPageIdx, unifiedPages.length - 1));
    };

    const activeIdx = resolveActivePageIdx();
    const activeEl = pageRefs.current[activeIdx] || (activeIdx === 0 ? editorRef.current : null);
    const currentInputType = lastInputTypeRef.current || '';
    const isDeleteOp = currentInputType.startsWith('delete') || forceRepaginate;
    lastInputTypeRef.current = '';

    if (isComposingRef.current && !forceRepaginate && !isDeleteOp) {
      const testMetaWhileComposing = calculateUnifiedDocumentPagesWithMeta(cleanCombined, paperMetrics);
      const wouldShiftBoundary =
        testMetaWhileComposing.pages.length !== unifiedPages.length ||
        testMetaWhileComposing.pages.some((p, i) => getPageFlowSignature(p) !== getPageFlowSignature(cleanChunks[i] || ''));

      if (!wouldShiftBoundary && cleanCombined !== lastSyncedHtmlRef.current) {
        lastSyncedHtmlRef.current = cleanCombined;
        onUpdateContent(cleanCombined);
      }
      setTimeout(() => {
        isUpdatingFromState.current = false;
      }, 40);
      return;
    }

    let shouldCheckReflow = forceRepaginate;
    if (!shouldCheckReflow && activeEl) {
      const activeContentH = measureUnscaledContentHeightPx(activeEl);
      const maxAllowedH = Math.max(100, Math.floor(paperMetrics.printableHeightPx));
      const isOverflowing = activeContentH > maxAllowedH + 2;

      const lineHeightPx = paperMetrics.capacity.lineHeightPx || 20;
      const hasSpaceForMore = activeContentH <= maxAllowedH - lineHeightPx * 0.75;

      const canPullFromNext =
        activeIdx < unifiedPages.length - 1 &&
        !effectiveManualBreaks[activeIdx] &&
        (hasSpaceForMore || isDeleteOp);

      let canPullIntoPrevPage = false;
      if (activeIdx > 0 && !effectiveManualBreaks[activeIdx - 1]) {
        const prevEl = pageRefs.current[activeIdx - 1] || (activeIdx - 1 === 0 ? editorRef.current : null);
        if (prevEl) {
          const prevContentH = measureUnscaledContentHeightPx(prevEl);
          if (prevContentH <= maxAllowedH - lineHeightPx * 0.75 || isDeleteOp) {
            canPullIntoPrevPage = true;
          }
        }
      }

      if (isOverflowing || canPullFromNext || canPullIntoPrevPage) {
        shouldCheckReflow = true;
      }
    }

    if (shouldCheckReflow) {
      const testMeta = calculateUnifiedDocumentPagesWithMeta(cleanCombined, paperMetrics);
      const pageCountChanged = testMeta.pages.length !== unifiedPages.length;
      const boundaryShifted =
        pageCountChanged ||
        testMeta.pages.some((p, i) => getPageFlowSignature(p) !== getPageFlowSignature(cleanChunks[i] || ''));

      if (boundaryShifted || Boolean(overrideManualBreakAfter)) {
        let insertedMarker: HTMLSpanElement | null = null;
        let injectedTempBr: HTMLBRElement | null = null;
        const sel = window.getSelection();
        const selectionOwnerEl =
          sel && sel.rangeCount > 0
            ? (pageRefs.current.find((p) => p && p.contains(sel.getRangeAt(0).startContainer)) ||
                (activeEl && activeEl.contains(sel.getRangeAt(0).startContainer) ? activeEl : null))
            : null;
        if (sel && sel.rangeCount > 0 && selectionOwnerEl) {
          try {
            const range = sel.getRangeAt(0).cloneRange();
            range.collapse(true);
            insertedMarker = document.createElement('span');
            insertedMarker.setAttribute('data-word-caret', '1');
            insertedMarker.setAttribute('style', 'display:inline;font-size:0;line-height:0;');
            range.insertNode(insertedMarker);

            const parentBlock = insertedMarker.parentElement;
            if (
              parentBlock &&
              (parentBlock.tagName === 'P' || parentBlock.tagName === 'DIV') &&
              !parentBlock.textContent?.trim() &&
              !parentBlock.querySelector('br, img, table')
            ) {
              injectedTempBr = document.createElement('br');
              parentBlock.appendChild(injectedTempBr);
            }
          } catch {
            insertedMarker = null;
          }
        }

        if (insertedMarker) {
          const markedChunks: string[] = [];
          for (let i = 0; i < unifiedPages.length; i++) {
            const el = pageRefs.current[i] || (i === 0 ? editorRef.current : null);
            const rawChunk = el ? el.innerHTML : (unifiedPages[i] || '');
            markedChunks.push(
              cleanIntraPageDuplicateFlowAttrs(
                rawChunk.replace(/<(p|div)([^>]*)>\s*<\/\1>/gi, '<$1$2><br></$1>')
              )
            );
          }
          if (insertedMarker.parentNode) {
            insertedMarker.parentNode.removeChild(insertedMarker);
          }
          if (injectedTempBr && injectedTempBr.parentNode) {
            injectedTempBr.parentNode.removeChild(injectedTempBr);
          }

          const markedCombined = deduplicateConsecutiveHtmlBlocks(
            reassembleLinkedDocumentHtml(markedChunks, effectiveManualBreaks, MANUAL_PAGE_BREAK_HTML)
          );
          const markedMeta = calculateUnifiedDocumentPagesWithMeta(markedCombined, paperMetrics);
          const caretTarget = findCaretTargetInPages(markedMeta.pages);
          if (caretTarget) {
            pendingCaretRestoreRef.current = caretTarget;
          }
        }

        forceDomReflowSyncRef.current = true;
        lastSyncedHtmlRef.current = cleanCombined;
        onUpdateContent(cleanCombined);
        setTimeout(() => {
          isUpdatingFromState.current = false;
        }, 70);
        return;
      }
    }

    if (cleanCombined === lastSyncedHtmlRef.current) {
      isUpdatingFromState.current = false;
      return;
    }

    lastSyncedHtmlRef.current = cleanCombined;
    onUpdateContent(cleanCombined);
    setTimeout(() => {
      isUpdatingFromState.current = false;
    }, 70);
  }, [
    unifiedPages,
    manualBreakAfter,
    paperMetrics,
    activeFocusedPageIdx,
    measureUnscaledContentHeightPx,
    stripCaretMarkerFromHtml,
    getPageFlowSignature,
    findCaretTargetInPages,
    onUpdateContent,
    editorRef,
  ]);

  const autoOverflowGuardRef = useRef<{ sig: string; count: number }>({ sig: '', count: 0 });
  useEffect(() => {
    if (isReadMode) return;
    const sig = `${paperMetrics.heightCm}|${paperMetrics.printableHeightPx}|${fontsVersion}|${unifiedPages.length}`;
    if (autoOverflowGuardRef.current.sig !== sig) {
      autoOverflowGuardRef.current = { sig, count: 0 };
    }
    if (autoOverflowGuardRef.current.count >= 2) return;

    const rafId = requestAnimationFrame(() => {
      if (isUpdatingFromState.current || isComposingRef.current) return;
      const maxPrintable = Math.max(120, Math.floor(paperMetrics.printableHeightPx));
      for (let i = 0; i < unifiedPages.length; i++) {
        const el = pageRefs.current[i] || (i === 0 ? editorRef.current : null);
        if (!el) continue;
        const contentH = measureUnscaledContentHeightPx(el);
        if (contentH > maxPrintable + 4) {
          autoOverflowGuardRef.current.count += 1;
          syncLinkedDocumentFlow(i, true);
          break;
        }
      }
    });
    return () => cancelAnimationFrame(rafId);
  }, [unifiedPages, paperMetrics, fontsVersion, isReadMode, measureUnscaledContentHeightPx, syncLinkedDocumentFlow, editorRef]);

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
      let root: HTMLElement = targetPage;
      if (targetPage.children.length === 1 && targetPage.firstElementChild?.classList.contains('court-memo-document')) {
        root = targetPage.firstElementChild as HTMLElement;
      }
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
      let lastText: Text | null = null;
      let node: Text | null;
      while ((node = walker.nextNode() as Text | null)) {
        if ((node.nodeValue || '').length > 0) lastText = node;
      }
      const range = document.createRange();
      if (lastText) {
        range.setStart(lastText, lastText.nodeValue?.length || 0);
        range.collapse(true);
      } else {
        let leaf: HTMLElement = (root.lastElementChild as HTMLElement) || root;
        if ((leaf.tagName === 'UL' || leaf.tagName === 'OL') && leaf.lastElementChild) {
          leaf = leaf.lastElementChild as HTMLElement;
        }
        range.selectNodeContents(leaf);
        range.collapse(false);
      }
      const sel = window.getSelection();
      sel?.removeAllRanges();
      sel?.addRange(range);
    } catch {}
  }, [editorRef]);

  const handleCrossPageBoundaryEdit = useCallback((direction: 'backspace' | 'delete', pageIdx: number): boolean => {
    const unwrapFlowRoot = (pageEl: HTMLElement): HTMLElement => {
      if (pageEl.children.length === 1 && pageEl.firstElementChild?.classList.contains('court-memo-document')) {
        return pageEl.firstElementChild as HTMLElement;
      }
      return pageEl;
    };

    const deleteLastCharInNode = (block: HTMLElement): boolean => {
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT, null);
      let lastText: Text | null = null;
      let n: Text | null;
      while ((n = walker.nextNode() as Text | null)) {
        if ((n.nodeValue || '').length > 0) lastText = n;
      }
      if (lastText && lastText.nodeValue) {
        lastText.nodeValue = lastText.nodeValue.slice(0, -1);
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
        firstText.nodeValue = firstText.nodeValue.slice(1);
        return true;
      }
      return false;
    };

    if (direction === 'backspace' && pageIdx > 0) {
      if (manualBreakAfter[pageIdx - 1]) {
        handleUnlockPageBreak(pageIdx - 1, pageIdx);
        return true;
      }

      const prevPage = pageRefs.current[pageIdx - 1] || (pageIdx - 1 === 0 ? editorRef.current : null);
      const currPage = pageRefs.current[pageIdx];
      if (!prevPage || !currPage) return false;

      const prevRoot = unwrapFlowRoot(prevPage);
      const currRoot = unwrapFlowRoot(currPage);
      const lastBlock = prevRoot.lastElementChild as HTMLElement | null;
      const firstBlock = currRoot.firstElementChild as HTMLElement | null;

      if (firstBlock && !firstBlock.textContent?.trim() && !firstBlock.querySelector('img, table')) {
        firstBlock.remove();
        focusPageAtEnd(pageIdx - 1);
        syncLinkedDocumentFlow(pageIdx - 1, true);
        return true;
      }

      if (lastBlock && !lastBlock.textContent?.trim() && !lastBlock.querySelector('img, table')) {
        lastBlock.remove();
        syncLinkedDocumentFlow(pageIdx, true);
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
        lastBlock.removeAttribute('data-flow-id');
        lastBlock.removeAttribute('data-flow-part');

        prevPage.focus({ preventScroll: true });
        try {
          const sel = window.getSelection();
          const r = document.createRange();
          const walker = document.createTreeWalker(lastBlock, NodeFilter.SHOW_TEXT, null);
          let lastT: Text | null = null;
          let tn: Text | null;
          while ((tn = walker.nextNode() as Text | null)) {
            if ((tn.nodeValue || '').length > 0) lastT = tn;
          }
          if (lastT) r.setStart(lastT, lastT.nodeValue?.length || 0);
          else r.selectNodeContents(lastBlock);
          r.collapse(false);
          sel?.removeAllRanges();
          sel?.addRange(r);
        } catch {}

        while (firstBlock.firstChild) lastBlock.appendChild(firstBlock.firstChild);
        firstBlock.remove();
        syncLinkedDocumentFlow(pageIdx - 1, true);
        return true;
      }

      if (hasSplitItemSeam && lastLiSeam && firstLiSeam) {
        deleteLastCharInNode(lastLiSeam);
        lastLiSeam.removeAttribute('data-flow-item-id');
        lastLiSeam.removeAttribute('data-flow-part');

        prevPage.focus({ preventScroll: true });
        try {
          const sel = window.getSelection();
          const r = document.createRange();
          const walker = document.createTreeWalker(lastLiSeam, NodeFilter.SHOW_TEXT, null);
          let lastT: Text | null = null;
          let tn: Text | null;
          while ((tn = walker.nextNode() as Text | null)) {
            if ((tn.nodeValue || '').length > 0) lastT = tn;
          }
          if (lastT) r.setStart(lastT, lastT.nodeValue?.length || 0);
          else r.selectNodeContents(lastLiSeam);
          r.collapse(false);
          sel?.removeAllRanges();
          sel?.addRange(r);
        } catch {}

        while (firstLiSeam.firstChild) lastLiSeam.appendChild(firstLiSeam.firstChild);
        firstLiSeam.remove();
        if (firstBlock && firstBlock.children.length === 0) firstBlock.remove();
        syncLinkedDocumentFlow(pageIdx - 1, true);
        return true;
      }

      if (lastBlock && firstBlock) {
        const mergeTarget =
          (lastBlock.tagName === 'UL' || lastBlock.tagName === 'OL') && lastBlock.lastElementChild
            ? (lastBlock.lastElementChild as HTMLElement)
            : lastBlock;
        const mergeSource =
          (firstBlock.tagName === 'UL' || firstBlock.tagName === 'OL') && firstBlock.firstElementChild
            ? (firstBlock.firstElementChild as HTMLElement)
            : firstBlock;

        mergeTarget.removeAttribute('data-flow-id');
        mergeTarget.removeAttribute('data-flow-part');
        mergeTarget.removeAttribute('data-flow-item-id');

        prevPage.focus({ preventScroll: true });
        try {
          const sel = window.getSelection();
          const r = document.createRange();
          const walker = document.createTreeWalker(mergeTarget, NodeFilter.SHOW_TEXT, null);
          let lastT: Text | null = null;
          let tn: Text | null;
          while ((tn = walker.nextNode() as Text | null)) {
            if ((tn.nodeValue || '').length > 0) lastT = tn;
          }
          if (lastT) {
            r.setStart(lastT, lastT.nodeValue?.length || 0);
            r.collapse(true);
          } else {
            r.selectNodeContents(mergeTarget);
            r.collapse(false);
          }
          sel?.removeAllRanges();
          sel?.addRange(r);
        } catch {}

        while (mergeSource.firstChild) mergeTarget.appendChild(mergeSource.firstChild);
        mergeSource.remove();
        if (firstBlock !== mergeSource && firstBlock.children.length === 0) firstBlock.remove();
        syncLinkedDocumentFlow(pageIdx - 1, true);
        return true;
      }

      focusPageAtEnd(pageIdx - 1);
      syncLinkedDocumentFlow(pageIdx - 1, true);
      return true;
    }

    if (direction === 'delete' && pageIdx < unifiedPages.length - 1) {
      if (manualBreakAfter[pageIdx]) {
        handleUnlockPageBreak(pageIdx, pageIdx);
        return true;
      }

      const currPage = pageRefs.current[pageIdx] || (pageIdx === 0 ? editorRef.current : null);
      const nextPage = pageRefs.current[pageIdx + 1];
      if (!currPage || !nextPage) return false;

      const currRoot = unwrapFlowRoot(currPage);
      const nextRoot = unwrapFlowRoot(nextPage);
      const lastBlock = currRoot.lastElementChild as HTMLElement | null;
      const firstBlock = nextRoot.firstElementChild as HTMLElement | null;

      if (firstBlock && !firstBlock.textContent?.trim() && !firstBlock.querySelector('img, table')) {
        firstBlock.remove();
        syncLinkedDocumentFlow(pageIdx, true);
        return true;
      }

      if (lastBlock && !lastBlock.textContent?.trim() && !lastBlock.querySelector('img, table')) {
        lastBlock.remove();
        syncLinkedDocumentFlow(pageIdx, true);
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
        lastBlock.removeAttribute('data-flow-id');
        lastBlock.removeAttribute('data-flow-part');

        currPage.focus({ preventScroll: true });
        try {
          const sel = window.getSelection();
          const r = document.createRange();
          const walker = document.createTreeWalker(lastBlock, NodeFilter.SHOW_TEXT, null);
          let lastT: Text | null = null;
          let tn: Text | null;
          while ((tn = walker.nextNode() as Text | null)) {
            if ((tn.nodeValue || '').length > 0) lastT = tn;
          }
          if (lastT) {
            r.setStart(lastT, lastT.nodeValue?.length || 0);
            r.collapse(true);
          } else {
            r.selectNodeContents(lastBlock);
            r.collapse(false);
          }
          sel?.removeAllRanges();
          sel?.addRange(r);
        } catch {}

        while (firstBlock.firstChild) lastBlock.appendChild(firstBlock.firstChild);
        firstBlock.remove();
        syncLinkedDocumentFlow(pageIdx, true);
        return true;
      }

      if (hasSplitItemSeam && lastLiSeam && firstLiSeam) {
        deleteFirstCharInNode(firstLiSeam);
        lastLiSeam.removeAttribute('data-flow-item-id');
        lastLiSeam.removeAttribute('data-flow-part');

        currPage.focus({ preventScroll: true });
        try {
          const sel = window.getSelection();
          const r = document.createRange();
          r.selectNodeContents(lastLiSeam);
          r.collapse(false);
          sel?.removeAllRanges();
          sel?.addRange(r);
        } catch {}

        while (firstLiSeam.firstChild) lastLiSeam.appendChild(firstLiSeam.firstChild);
        firstLiSeam.remove();
        if (firstBlock && firstBlock.children.length === 0) firstBlock.remove();
        syncLinkedDocumentFlow(pageIdx, true);
        return true;
      }

      if (lastBlock && firstBlock) {
        const mergeTarget =
          (lastBlock.tagName === 'UL' || lastBlock.tagName === 'OL') && lastBlock.lastElementChild
            ? (lastBlock.lastElementChild as HTMLElement)
            : lastBlock;
        const mergeSource =
          (firstBlock.tagName === 'UL' || firstBlock.tagName === 'OL') && firstBlock.firstElementChild
            ? (firstBlock.firstElementChild as HTMLElement)
            : firstBlock;

        mergeTarget.removeAttribute('data-flow-id');
        mergeTarget.removeAttribute('data-flow-part');
        mergeTarget.removeAttribute('data-flow-item-id');

        currPage.focus({ preventScroll: true });
        try {
          const sel = window.getSelection();
          const r = document.createRange();
          const walker = document.createTreeWalker(mergeTarget, NodeFilter.SHOW_TEXT, null);
          let lastT: Text | null = null;
          let tn: Text | null;
          while ((tn = walker.nextNode() as Text | null)) {
            if ((tn.nodeValue || '').length > 0) lastT = tn;
          }
          if (lastT) {
            r.setStart(lastT, lastT.nodeValue?.length || 0);
            r.collapse(true);
          } else {
            r.selectNodeContents(mergeTarget);
            r.collapse(false);
          }
          sel?.removeAllRanges();
          sel?.addRange(r);
        } catch {}

        while (mergeSource.firstChild) mergeTarget.appendChild(mergeSource.firstChild);
        mergeSource.remove();
        if (firstBlock !== mergeSource && firstBlock.children.length === 0) firstBlock.remove();
        syncLinkedDocumentFlow(pageIdx, true);
        return true;
      }

      syncLinkedDocumentFlow(pageIdx, true);
      return true;
    }

    return false;
  }, [manualBreakAfter, unifiedPages.length, handleUnlockPageBreak, focusPageAtEnd, syncLinkedDocumentFlow, editorRef]);

  const handleInput = (activePageIndex?: number, forceRepaginate = false) => {
    syncLinkedDocumentFlow(activePageIndex, forceRepaginate);
  };

  const alignCaretToViewportCenter = useCallback((isImmediate = false) => {
    try {
      const sel = window.getSelection();
      if (!sel || sel.rangeCount === 0) return;
      const range = sel.getRangeAt(0);
      let rect: DOMRect | null = null;

      const container = (workspaceRef.current || document.getElementById('editor-main-container') || document.querySelector('.document-editor-container')) as HTMLElement | null;
      if (!container) return;

      if (range.collapsed && (range.startContainer.nodeType === Node.ELEMENT_NODE || (range.startContainer.textContent?.length === 0))) {
        const tempSpan = document.createElement('span');
        tempSpan.innerHTML = '&#8203;';
        range.insertNode(tempSpan);
        rect = tempSpan.getBoundingClientRect();
        tempSpan.parentNode?.removeChild(tempSpan);
      } else {
        rect = range.getBoundingClientRect();
      }

      if (rect && rect.top !== 0) {
        const containerRect = container.getBoundingClientRect();
        const viewportCenterY = containerRect.top + (container.clientHeight / 2);
        const caretY = (rect.top + rect.bottom) / 2;
        const deltaY = caretY - viewportCenterY;

        if (Math.abs(deltaY) > 32) {
          container.scrollBy({
            top: deltaY,
            behavior: isImmediate ? 'auto' : 'smooth',
          });
        }
      }
    } catch {}
  }, []);

  const sanitizeAndFormatPastedNodes = useCallback((htmlData: string, textData: string): { nodes: Node[]; hasBlocks: boolean } => {
    const normalizePlainLinesToParagraphs = (raw: string): Node[] => {
      const normalized = raw.replace(/\r\n?/g, '\n');
      const lines = normalized.split('\n');
      if (lines.length === 1) {
        return lines[0] ? [document.createTextNode(lines[0])] : [];
      }
      return lines.map((line) => {
        const p = document.createElement('p');
        p.style.marginBottom = '6px';
        p.style.lineHeight = docState.lineSpacing?.toString() || '1.5';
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

        host.querySelectorAll('script, style, meta, link, title, xml, head, noscript').forEach((n) => n.remove());

        host.querySelectorAll<HTMLElement>('*').forEach((el) => {
          el.removeAttribute('data-flow-id');
          el.removeAttribute('data-flow-part');
          el.removeAttribute('data-flow-item-id');
          el.removeAttribute('data-word-caret');
          el.removeAttribute('data-manual');
          el.removeAttribute('data-page-break');
          el.removeAttribute('data-doc-editor');
          el.removeAttribute('data-word-target');
          el.classList.remove('page-container', 'word-page-editor', 'word-page-break', 'page-break', 'court-memo-document');
          if (el.style) {
            const tag = el.tagName.toLowerCase();
            el.style.minHeight = '';
            el.style.maxHeight = '';
            if (tag !== 'img' && tag !== 'table' && tag !== 'td' && tag !== 'th' && tag !== 'tr') {
              el.style.height = '';
            }
            if (el.style.overflow === 'hidden' || el.style.overflowY === 'hidden') {
              el.style.overflow = '';
              el.style.overflowY = '';
            }
            if (el.style.position === 'fixed' || el.style.position === 'absolute') {
              el.style.position = '';
            }
            if (el.style.whiteSpace === 'nowrap') {
              el.style.whiteSpace = '';
            }
          }
        });

        while (
          host.children.length === 1 &&
          host.firstElementChild &&
          ['DIV', 'SECTION', 'ARTICLE', 'MAIN', 'BODY'].includes(host.firstElementChild.tagName)
        ) {
          const single = host.firstElementChild as HTMLElement;
          const styleAttr = single.getAttribute('style') || '';
          const hasFlexOrGrid = /display\s*:\s*(?:flex|grid)/i.test(styleAttr);
          if (hasFlexOrGrid) break;
          while (single.firstChild) {
            host.insertBefore(single.firstChild, single);
          }
          single.remove();
        }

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

  const insertPastedNodesAtSelection = useCallback((nodes: Node[], hasBlocks: boolean, pageIdx: number) => {
    if (nodes.length === 0) return;
    const targetPage =
      pageRefs.current[pageIdx] ||
      (pageIdx === 0 ? editorRef.current : null) ||
      (document.querySelector('[data-word-target="body"]:focus') as HTMLElement | null) ||
      editorRef.current;
    if (!targetPage) return;

    targetPage.focus({ preventScroll: true });
    const sel = window.getSelection();
    if (!sel) return;

    let range: Range;
    if (sel.rangeCount > 0 && targetPage.contains(sel.getRangeAt(0).startContainer)) {
      range = sel.getRangeAt(0);
    } else {
      range = document.createRange();
      range.selectNodeContents(targetPage);
      range.collapse(false);
    }

    range.deleteContents();

    const blockTags = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'TABLE', 'BLOCKQUOTE', 'PRE', 'HR']);
    const anchorEl: HTMLElement | null =
      range.startContainer.nodeType === Node.ELEMENT_NODE
        ? (range.startContainer as HTMLElement)
        : range.startContainer.parentElement;
    const currentBlock = anchorEl?.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, pre, div') as HTMLElement | null;
    const isEditableBlock = Boolean(
      currentBlock &&
      currentBlock !== targetPage &&
      !currentBlock.hasAttribute('data-doc-editor') &&
      !currentBlock.classList.contains('court-memo-document')
    );

    let lastInserted: Node = nodes[nodes.length - 1];

    if (hasBlocks && isEditableBlock && currentBlock && currentBlock.parentNode) {
      const isCurrentEmpty = !currentBlock.textContent?.trim() && !currentBlock.querySelector('img, table');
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
            p.appendChild(n);
            insertPointParent.insertBefore(p, refAfterList);
            lastInserted = p;
          } else {
            insertPointParent.insertBefore(n, refAfterList);
          }
        }
        if (tailFrag.textContent?.trim()) {
          const tailP = document.createElement('p');
          tailP.appendChild(tailFrag);
          insertPointParent.insertBefore(tailP, refAfterList);
        }
      } else {
        const afterRange = range.cloneRange();
        afterRange.selectNodeContents(currentBlock);
        afterRange.setStart(range.endContainer, range.endOffset);
        const tailFrag = afterRange.extractContents();
        const hasTailText = Boolean(tailFrag.textContent?.trim() || tailFrag.querySelector('img, table'));

        const firstNode = nodes[0];
        let startIdx = 0;
        if (firstNode.nodeType === Node.TEXT_NODE) {
          currentBlock.appendChild(firstNode);
          startIdx = 1;
        } else if (firstNode.nodeType === Node.ELEMENT_NODE && ['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6'].includes((firstNode as HTMLElement).tagName)) {
          while (firstNode.firstChild) {
            currentBlock.appendChild(firstNode.firstChild);
          }
          startIdx = 1;
          lastInserted = nodes.length === 1 ? currentBlock : nodes[nodes.length - 1];
        }

        const parent = currentBlock.parentNode;
        const refNext = currentBlock.nextSibling;
        for (let k = startIdx; k < nodes.length; k++) {
          const n = nodes[k];
          if (n.nodeType === Node.TEXT_NODE) {
            const p = document.createElement('p');
            p.style.marginBottom = '6px';
            p.style.lineHeight = docState.lineSpacing?.toString() || '1.5';
            p.appendChild(n);
            parent.insertBefore(p, refNext);
            lastInserted = p;
          } else {
            parent.insertBefore(n, refNext);
            lastInserted = n;
          }
        }

        if (hasTailText) {
          if (lastInserted.nodeType === Node.ELEMENT_NODE && ['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6'].includes((lastInserted as HTMLElement).tagName)) {
            lastInserted.appendChild(tailFrag);
          } else {
            const tailP = document.createElement('p');
            tailP.style.marginBottom = '6px';
            tailP.style.lineHeight = docState.lineSpacing?.toString() || '1.5';
            tailP.appendChild(tailFrag);
            parent.insertBefore(tailP, refNext);
          }
        }
      }
    } else {
      const frag = document.createDocumentFragment();
      for (const n of nodes) {
        frag.appendChild(n);
      }
      range.insertNode(frag);
    }

    try {
      const nextRange = document.createRange();
      if (lastInserted.nodeType === Node.TEXT_NODE) {
        nextRange.setStart(lastInserted, (lastInserted as Text).nodeValue?.length || 0);
        nextRange.collapse(true);
      } else {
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
    } catch {}

    lastInputTypeRef.current = 'insertFromPaste';
    syncLinkedDocumentFlow(pageIdx, true);
    setTimeout(() => alignCaretToViewportCenter(false), 30);
  }, [editorRef, docState.lineSpacing, syncLinkedDocumentFlow, alignCaretToViewportCenter]);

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
        const range = document.createRange();
        range.setStart(firstPage, 0);
        try {
          range.setEndAfter(lastPage.lastChild || lastPage);
        } catch {
          range.setEnd(lastPage, lastPage.childNodes.length);
        }
        sel.addRange(range);
        if (workspaceRef.current) {
          workspaceRef.current.scrollTo({ top: 0, behavior: 'smooth' });
        }
      }
    } catch (e) {
      console.warn('Select All failed:', e);
    }
  }, [editorRef]);

  const handleCopySelection = async () => {
    try {
      if (isAllPagesSelected) {
        const chunks = unifiedPages.map((slice, idx) => {
          const el = pageRefs.current[idx] || (idx === 0 ? editorRef.current : null);
          return el ? el.innerHTML : slice;
        });
        const fullHtml = reassembleLinkedDocumentHtml(chunks, manualBreakAfter, MANUAL_PAGE_BREAK_HTML);
        const temp = document.createElement('div');
        temp.innerHTML = fullHtml;
        const text = temp.innerText || temp.textContent || '';
        try {
          localStorage.setItem('word_internal_clipboard', text);
        } catch {}
        await navigator.clipboard.writeText(text);
      } else {
        const selection = window.getSelection();
        const text = selection ? selection.toString() : '';
        if (text) {
          try {
            localStorage.setItem('word_internal_clipboard', text);
          } catch {}
          await navigator.clipboard.writeText(text);
        } else {
          document.execCommand('copy');
        }
      }
    } catch (e) {
      console.error(e);
    }
  };

  const handleCutSelection = async () => {
    try {
      if (isAllPagesSelected) {
        const chunks = unifiedPages.map((slice, idx) => {
          const el = pageRefs.current[idx] || (idx === 0 ? editorRef.current : null);
          return el ? el.innerHTML : slice;
        });
        const fullHtml = reassembleLinkedDocumentHtml(chunks, manualBreakAfter, MANUAL_PAGE_BREAK_HTML);
        const temp = document.createElement('div');
        temp.innerHTML = fullHtml;
        const text = temp.innerText || temp.textContent || '';
        try {
          localStorage.setItem('word_internal_clipboard', text);
        } catch {}
        await navigator.clipboard.writeText(text);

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
        document.execCommand('cut');
        handleInput();
      }
    } catch (e) {
      console.error(e);
    }
  };

  const handlePasteClipboard = async () => {
    const activeNode = document.activeElement as HTMLElement | null;
    const pageEl = activeNode?.closest('[data-page-index]') as HTMLElement | null;
    const pageIdxAttr = pageEl?.getAttribute('data-page-index');
    const resolvedPageIdx = pageIdxAttr !== null && pageIdxAttr !== undefined ? Math.max(0, parseInt(pageIdxAttr, 10) || 0) : activeFocusedPageIdx;

    let htmlText = '';
    let plainText = '';
    try {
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
    } catch {
      try {
        plainText = await navigator.clipboard.readText();
      } catch {
        document.execCommand('paste');
        handleInput(resolvedPageIdx, true);
        return;
      }
    }

    const { nodes, hasBlocks } = sanitizeAndFormatPastedNodes(htmlText, plainText);
    if (nodes.length > 0) {
      insertPastedNodesAtSelection(nodes, hasBlocks, resolvedPageIdx);
    }
  };

  const handlePasteEvent = (e: React.ClipboardEvent<HTMLDivElement>, pageIdx: number) => {
    e.preventDefault();
    const clipboardData = e.clipboardData;
    if (!clipboardData) return;

    const htmlData = clipboardData.getData('text/html');
    const textData = clipboardData.getData('text/plain');
    const { nodes, hasBlocks } = sanitizeAndFormatPastedNodes(htmlData, textData);
    if (nodes.length > 0) {
      insertPastedNodesAtSelection(nodes, hasBlocks, pageIdx);
    }
  };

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

  // Spell Check Handlers
  const handleApplySpellSuggestion = (suggestion: string) => {
    if (spellMenu.targetNode && spellMenu.targetNode.parentNode) {
      const textNode = document.createTextNode(suggestion);
      spellMenu.targetNode.parentNode.replaceChild(textNode, spellMenu.targetNode);
      handleInput();
    }
    setSpellMenu({ show: false, x: 0, y: 0, word: '', suggestions: [] });
  };

  const handleIgnoreWord = (wordToIgnore: string) => {
    ignoreWordLocally(wordToIgnore);
    if (spellMenu.targetNode && spellMenu.targetNode.parentNode) {
      const textNode = document.createTextNode(wordToIgnore);
      spellMenu.targetNode.parentNode.replaceChild(textNode, spellMenu.targetNode);
      handleInput();
    }
    setSpellMenu({ show: false, x: 0, y: 0, word: '', suggestions: [] });
  };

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
    }
  };

  // Real-time spell check highlight effect pass
  useEffect(() => {
    if (!isSpellCheckActive || !editorRef.current || isUpdatingFromState.current) return;
    const walker = document.createTreeWalker(editorRef.current, NodeFilter.SHOW_TEXT, null);
    const textNodes: Text[] = [];
    let n: Node | null;
    while ((n = walker.nextNode())) {
      if (n.nodeType === Node.TEXT_NODE && n.textContent?.trim()) {
        if (n.parentElement && n.parentElement.tagName !== 'A' && !n.parentElement.classList.contains('spellcheck-error')) {
          textNodes.push(n as Text);
        }
      }
    }

    for (const textNode of textNodes) {
      const text = textNode.nodeValue || '';
      const words = text.match(/[\u0600-\u06FFa-zA-Z]+/g) || [];
      let modified = false;
      let newHtml = text;

      for (const w of words) {
        if (w.length <= 1) continue;
        const errors = checkTextSpelling(w);
        if (errors.length > 0) {
          const suggestions = errors[0].suggestions.join('|');
          const explanation = errors[0].explanation || '';
          const type = errors[0].type || 'spelling';
          const regex = new RegExp(`\\b${w}\\b`, 'g');
          newHtml = newHtml.replace(
            regex,
            `<span class="spellcheck-error" data-word="${w}" data-suggestions="${suggestions}" data-explanation="${explanation}" data-type="${type}" title="خطأ إملائي/لغوي: انقر للتصحيح والاقتراحات">${w}</span>`
          );
          modified = true;
        }
      }

      if (modified && textNode.parentNode) {
        const span = document.createElement('span');
        span.innerHTML = newHtml;
        textNode.parentNode.replaceChild(span, textNode);
      }
    }
  }, [docState.contentHtml, isSpellCheckActive, editorRef]);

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
      const isInteraction = e?.type === 'click' || e?.type === 'mousedown';
      const isPartialSelection = sel && !sel.isCollapsed && sel.toString().length < 50;
      if (isInteraction || isPartialSelection) {
        handleDeselectAll();
      }
    }

    if (target && target.tagName === 'IMG') {
      setActiveImageNode(target as HTMLImageElement);
    } else if (
      activeImageNode &&
      target &&
      !target.closest('.image-floating-toolbar') &&
      !target.closest('.image-selection-overlay')
    ) {
      setActiveImageNode(null);
    }

    const selection = window.getSelection();
    if (!selection || !selection.anchorNode) return;

    let node: Node | null = selection.anchorNode;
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

    setActiveTableNode(foundTable);
    setActiveCellNode(foundCell);
    onSelectTable?.(Boolean(foundTable));
  };

  const handleEditorClick = (e: React.MouseEvent) => {
    handleSelectionOrClick(e);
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
    } else if (spellMenu.show) {
      setSpellMenu(prev => ({ ...prev, show: false }));
    }
  };

  const getBorderInlineStyles = () => ({ border: 'none', outline: 'none' });

  // Table Manipulation Functions
  const handleAddRow = (position: 'above' | 'below') => {
    if (!activeTableNode || !activeCellNode) return;
    const currentRow = activeCellNode.parentElement as HTMLTableRowElement | null;
    if (!currentRow) return;

    const colCount = currentRow.cells.length;
    const newRow = document.createElement('tr');
    for (let i = 0; i < colCount; i++) {
      const td = document.createElement('td');
      td.style.border = '1px solid #cbd5e1';
      td.style.padding = '8px';
      td.innerHTML = 'خلية جديدة';
      newRow.appendChild(td);
    }

    if (position === 'above') {
      currentRow.parentNode?.insertBefore(newRow, currentRow);
    } else {
      currentRow.parentNode?.insertBefore(newRow, currentRow.nextSibling);
    }
    handleInput();
  };

  const handleDeleteRow = () => {
    if (!activeTableNode || !activeCellNode) return;
    const currentRow = activeCellNode.parentElement as HTMLTableRowElement | null;
    if (!currentRow) return;
    currentRow.remove();
    handleInput();
    setActiveCellNode(null);
  };

  const handleAddColumn = (position: 'left' | 'right') => {
    if (!activeTableNode || !activeCellNode) return;
    const colIndex = activeCellNode.cellIndex;
    const rows = activeTableNode.rows;

    for (let i = 0; i < rows.length; i++) {
      const newCell = rows[i].insertCell(position === 'left' ? colIndex : colIndex + 1);
      newCell.style.border = '1px solid #cbd5e1';
      newCell.style.padding = '8px';
      newCell.innerHTML = i === 0 ? 'عمود جديد' : 'بيان جديد';
      if (i === 0) newCell.style.fontWeight = 'bold';
    }
    handleInput();
  };

  const handleDeleteColumn = () => {
    if (!activeTableNode || !activeCellNode) return;
    const colIndex = activeCellNode.cellIndex;
    const rows = activeTableNode.rows;

    for (let i = 0; i < rows.length; i++) {
      if (rows[i].cells.length > colIndex) {
        rows[i].deleteCell(colIndex);
      }
    }
    handleInput();
    setActiveCellNode(null);
  };

  const handleSetCellBg = (color: string) => {
    if (activeCellNode) {
      activeCellNode.style.backgroundColor = color;
      handleInput();
      setShowTableColorMenu(false);
    }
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
    handleInput();
  };

  const handleSetEvenRowBgColor = (color: string) => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    if (!table) return;
    for (let r = 0; r < table.rows.length; r++) {
      if (r % 2 === 1) {
        for (let c = 0; c < table.rows[r].cells.length; c++) {
          table.rows[r].cells[c].style.backgroundColor = color;
        }
      }
    }
    handleInput();
  };

  const handleSetTableCellAlignment = (align: 'right' | 'center' | 'left' | 'justify') => {
    if (activeCellNode) {
      activeCellNode.style.textAlign = align;
    } else {
      const table = activeTableNode || editorRef.current?.querySelector('table');
      if (!table) return;
      for (let r = 0; r < table.rows.length; r++) {
        for (let c = 0; c < table.rows[r].cells.length; c++) {
          table.rows[r].cells[c].style.textAlign = align;
        }
      }
    }
    handleInput();
  };

  const handleDeleteTable = () => {
    if (activeTableNode) {
      activeTableNode.remove();
      handleInput();
      setActiveTableNode(null);
      setActiveCellNode(null);
      onSelectTable?.(false);
    }
  };

  const handleAdjustCellWidth = (deltaPx: number) => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    const cell = activeCellNode || table?.querySelector('td, th') as HTMLTableCellElement | null;
    if (!cell || !table) return;

    const colIndex = cell.cellIndex;
    const currentW = cell.getBoundingClientRect().width;
    const newW = Math.max(35, Math.round(currentW + deltaPx));

    for (let i = 0; i < table.rows.length; i++) {
      const c = table.rows[i].cells[colIndex];
      if (c) {
        c.style.width = `${newW}px`;
        c.style.minWidth = `${newW}px`;
      }
    }
    handleInput();
  };

  const handleAdjustCellHeight = (deltaPx: number) => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    const cell = activeCellNode || table?.querySelector('td, th') as HTMLTableCellElement | null;
    if (!cell) return;

    const row = cell.parentElement as HTMLTableRowElement | null;
    if (!row) return;

    const currentH = row.getBoundingClientRect().height;
    const newH = Math.max(26, Math.round(currentH + deltaPx));
    row.style.height = `${newH}px`;
    for (let i = 0; i < row.cells.length; i++) {
      row.cells[i].style.height = `${newH}px`;
    }
    handleInput();
  };

  const handleDistributeCols = () => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    if (!table || table.rows.length === 0) return;
    const colsCount = table.rows[0].cells.length;
    if (colsCount === 0) return;
    const pct = (100 / colsCount).toFixed(2);
    for (let i = 0; i < table.rows.length; i++) {
      for (let j = 0; j < table.rows[i].cells.length; j++) {
        table.rows[i].cells[j].style.width = `${pct}%`;
      }
    }
    handleInput();
  };

  const handleDistributeRows = () => {
    const table = activeTableNode || editorRef.current?.querySelector('table');
    if (!table || table.rows.length === 0) return;
    for (let i = 0; i < table.rows.length; i++) {
      table.rows[i].style.height = '36px';
      for (let j = 0; j < table.rows[i].cells.length; j++) {
        table.rows[i].cells[j].style.height = '36px';
      }
    }
    handleInput();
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
    handleInput();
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
    const borderCss = `${width} ${bStyle} ${color}`;
    const noneCss = 'none';

    if (target === 'cell' && activeCellNode) {
      if (sides.top !== undefined) activeCellNode.style.borderTop = sides.top ? borderCss : noneCss;
      if (sides.bottom !== undefined) activeCellNode.style.borderBottom = sides.bottom ? borderCss : noneCss;
      if (sides.right !== undefined) activeCellNode.style.borderRight = sides.right ? borderCss : noneCss;
      if (sides.left !== undefined) activeCellNode.style.borderLeft = sides.left ? borderCss : noneCss;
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
          const isFirstCol = c === 0;
          const isLastCol = c === totalCols - 1;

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

          if (isFirstCol) {
            if (sides.right !== undefined) cell.style.borderRight = sides.right ? borderCss : noneCss;
          } else {
            if (sides.insideV !== undefined) cell.style.borderRight = sides.insideV ? borderCss : noneCss;
          }

          if (isLastCol) {
            if (sides.left !== undefined) cell.style.borderLeft = sides.left ? borderCss : noneCss;
          } else {
            if (sides.insideV !== undefined) cell.style.borderLeft = sides.insideV ? borderCss : noneCss;
          }
        }
      }
    }
    handleInput();
  };

  // Image manipulation, wrap modes, rotation, cropping, and smooth dragging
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
      img.style.width = widthPercent;
      img.style.maxWidth = '100%';
      img.style.height = 'auto';
      handleInput();
      setTimeout(updateActiveImageBox, 20);
    }
  };

  const handleAlignImage = (alignment: 'right' | 'center' | 'left') => {
    const img = activeImageNode || editorRef.current?.querySelector('img');
    if (img) {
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
      setTimeout(updateActiveImageBox, 20);
    }
  };

  const handleWrapImage = (wrap: 'inline' | 'float-right' | 'float-left' | 'in-front' | 'behind') => {
    const img = activeImageNode || editorRef.current?.querySelector('img');
    if (!img) return;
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
      img.style.left = `${Math.max(8, targetLeft)}px`;
      img.style.top = `${Math.max(8, targetTop)}px`;
      img.style.zIndex = wrap === 'in-front' ? '25' : '5';
      img.style.opacity = wrap === 'behind' ? '0.72' : '1';
      img.style.boxShadow = wrap === 'in-front' ? '0 10px 24px rgba(0,0,0,0.2)' : 'none';
      img.style.cursor = 'grab';
    } else {
      img.removeAttribute('data-free-position');
      img.setAttribute('data-wrap-mode', wrap);
      img.style.position = 'relative';
      img.style.left = '';
      img.style.top = '';
      img.style.zIndex = '';
      img.style.opacity = '1';
      img.style.boxShadow = '';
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
    setTimeout(updateActiveImageBox, 25);
  };

  const handleRotateImage = () => {
    const img = activeImageNode || editorRef.current?.querySelector('img');
    if (!img) return;
    const rotMatch = (img.style.transform || '').match(/rotate\((-?\d+)deg\)/);
    const current = rotMatch ? parseInt(rotMatch[1], 10) : 0;
    const next = (current + 90) % 360;
    img.style.transform = next === 0 ? '' : `rotate(${next}deg)`;
    handleInput();
    setTimeout(updateActiveImageBox, 25);
  };

  const handleMoveImageToPage = (targetPageIndex: number) => {
    const img = activeImageNode;
    if (!img) return;
    const targetPageEl = pageRefs.current[targetPageIndex];
    if (!targetPageEl) return;

    const wrapper = img.closest('.word-image-wrapper');
    const nodeToMove = wrapper || img;
    nodeToMove.remove();

    targetPageEl.appendChild(nodeToMove);
    handleInput();
    setTimeout(updateActiveImageBox, 50);
  };

  const handleApplyCropToActiveImage = (croppedDataUrl: string) => {
    const img = activeImageNode;
    if (!img) return;
    img.src = croppedDataUrl;
    handleInput();
    setTimeout(updateActiveImageBox, 40);
  };

  const startImageDragOrResize = useCallback((
    e: React.PointerEvent,
    type: 'move-free' | 'move-flow' | 'resize',
    img: HTMLImageElement,
    handle?: 'nw' | 'ne' | 'sw' | 'se'
  ) => {
    if (isReadMode) return;
    e.preventDefault();
    e.stopPropagation();

    const pageEl = (img.closest('[data-doc-editor="true"]') as HTMLElement) || editorRef.current;
    if (!pageEl) return;

    const zoomScale = Math.max(0.25, (docState.zoom || 100) / 100);
    const cs = window.getComputedStyle(img);
    const isActuallyFree = cs.position === 'absolute' || img.getAttribute('data-free-position') === 'true';
    const effectiveType = type === 'resize' ? 'resize' : (isActuallyFree ? 'move-free' : 'move-flow');

    setActiveImageNode(img);

    imageDragSessionRef.current = {
      type: effectiveType,
      handle,
      img,
      startX: e.clientX,
      startY: e.clientY,
      startWidth: img.getBoundingClientRect().width / zoomScale,
      startLeft: parseFloat(img.style.left) || img.offsetLeft || 0,
      startTop: parseFloat(img.style.top) || img.offsetTop || 0,
      pageEl,
      zoomScale,
      hasMoved: false,
      dropTargetBlock: null,
      dropPosition: 'after',
    };
  }, [docState.zoom, editorRef, isReadMode]);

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
        const sign = (session.handle === 'nw' || session.handle === 'sw') ? -1 : 1;
        const maxWidth = Math.max(80, pageEl.clientWidth - 20);
        const nextWidth = Math.max(40, Math.min(maxWidth, session.startWidth + dx * sign));
        img.style.width = `${Math.round(nextWidth)}px`;
        img.style.maxWidth = '100%';
        img.style.height = 'auto';
        updateActiveImageBox();
        return;
      }

      if (session.type === 'move-free') {
        const imgW = img.offsetWidth || 100;
        const imgH = img.offsetHeight || 100;
        const maxLeft = Math.max(0, pageEl.clientWidth - imgW);
        const maxTop = Math.max(0, pageEl.clientHeight - imgH);
        const nextLeft = Math.max(0, Math.min(maxLeft, session.startLeft + dx));
        const nextTop = Math.max(0, Math.min(maxTop, session.startTop + dy));
        img.style.left = `${Math.round(nextLeft)}px`;
        img.style.top = `${Math.round(nextTop)}px`;
        img.style.cursor = 'grabbing';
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
        handleInput();
        setTimeout(updateActiveImageBox, 30);
      }
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
    };
  }, [updateActiveImageBox]);

  const handleMoveImage = (direction: 'up' | 'down') => {
    const img = activeImageNode || editorRef.current?.querySelector('img');
    if (!img) return;
    if (img.style.position === 'absolute') {
      const pageEl = img.closest('[data-doc-editor="true"]') as HTMLElement | null;
      const maxTop = pageEl ? Math.max(0, pageEl.clientHeight - img.offsetHeight) : 900;
      const curTop = parseFloat(img.style.top) || img.offsetTop || 0;
      img.style.top = `${Math.max(0, Math.min(maxTop, curTop + (direction === 'up' ? -25 : 25)))}px`;
      handleInput();
      setTimeout(updateActiveImageBox, 20);
      return;
    }
    const pageEditor = img.closest('[data-doc-editor="true"]') || editorRef.current;
    const parent = (img.parentElement && img.parentElement !== pageEditor) ? img.parentElement : img;
    if (direction === 'up' && parent.previousElementSibling) {
      parent.parentElement?.insertBefore(parent, parent.previousElementSibling);
    } else if (direction === 'down' && parent.nextElementSibling) {
      parent.parentElement?.insertBefore(parent, parent.nextElementSibling);
    }
    handleInput();
    setTimeout(updateActiveImageBox, 20);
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
    }
  };

  // Listen to remote actions from WordRibbon (Insert Tab)
  useEffect(() => {
    if (!lastAction) return;
    const { type, action, value } = lastAction;

    if (type === 'table') {
      switch (action) {
        case 'insertRowAbove': handleAddRow('above'); break;
        case 'insertRowBelow': handleAddRow('below'); break;
        case 'insertColRight': handleAddColumn('right'); break;
        case 'insertColLeft': handleAddColumn('left'); break;
        case 'deleteRow': handleDeleteRow(); break;
        case 'deleteCol': handleDeleteColumn(); break;
        case 'deleteTable': handleDeleteTable(); break;