/**
 * Utility for WordEditor formatting actions
 */

/**
 * Strips all inline formatting (bold, italic, underline, strike, custom fonts, sizes, colors, highlights)
 * and transforms selected or active blocks (headings H1-H6, lists LI/UL/OL, blockquotes, divs)
 * into plain standard <p> elements with default document formatting.
 */
export function clearFormattingInParagraphs(defaultLineSpacing: string | number = 1.6): boolean {
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0) return false;

  const range = sel.getRangeAt(0);

  // Find the editor container
  let container: Node | null = range.commonAncestorContainer;
  if (container.nodeType === Node.TEXT_NODE) {
    container = container.parentElement;
  }
  
  const editorEl = ((container as HTMLElement)?.closest?.('[data-doc-editor="true"]') as HTMLElement)
    || (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement)
    || (document.querySelector('[data-doc-editor="true"]') as HTMLElement)
    || document.getElementById('word-body-editable');

  if (!editorEl) return false;

  // Execute standard browser removeFormat and unlink as first pass
  try {
    document.execCommand('removeFormat', false);
    document.execCommand('unlink', false);
  } catch {}

  const cleanInlineFormatting = (el: HTMLElement) => {
    // 1. Remove inline wrapper tags (b, strong, i, em, u, s, strike, del, mark, font, sub, sup)
    const wrappers = el.querySelectorAll('b, strong, i, em, u, s, strike, del, mark, font, sub, sup, a');
    wrappers.forEach((w) => {
      const parent = w.parentNode;
      if (parent) {
        while (w.firstChild) {
          parent.insertBefore(w.firstChild, w);
        }
        parent.removeChild(w);
      }
    });

    // 2. Strip styles and formatting attributes from spans
    const spans = el.querySelectorAll('span');
    spans.forEach((span) => {
      span.removeAttribute('style');
      span.removeAttribute('class');
      span.removeAttribute('color');
      span.removeAttribute('face');
      span.removeAttribute('size');
      // If span has no attributes left, unwrap it
      if (!span.hasAttributes()) {
        const parent = span.parentNode;
        if (parent) {
          while (span.firstChild) {
            parent.insertBefore(span.firstChild, span);
          }
          parent.removeChild(span);
        }
      }
    });

    // 3. Remove inline styles and attributes from the block element itself
    el.removeAttribute('class');
    el.removeAttribute('color');
    el.removeAttribute('face');
    el.removeAttribute('size');
    
    el.style.fontWeight = '';
    el.style.fontStyle = '';
    el.style.textDecoration = '';
    el.style.fontSize = '';
    el.style.fontFamily = '';
    el.style.color = '';
    el.style.backgroundColor = '';
    el.style.background = '';
    el.style.textIndent = '';
    el.style.border = '';
    el.style.borderTop = '';
    el.style.borderBottom = '';
    el.style.borderLeft = '';
    el.style.borderRight = '';
    el.style.padding = '';

    // Apply standard default paragraph layout
    el.style.marginBottom = '8px';
    el.style.lineHeight = defaultLineSpacing.toString();
  };

  const convertBlockToParagraph = (block: HTMLElement): HTMLParagraphElement => {
    const p = document.createElement('p');
    p.style.marginBottom = '8px';
    p.style.lineHeight = defaultLineSpacing.toString();

    // Preserve innerHTML text while stripping inline formatting tags
    const temp = document.createElement('div');
    temp.innerHTML = block.innerHTML;

    // Remove all formatting tags inside
    const formatTags = temp.querySelectorAll('b, strong, i, em, u, s, strike, del, mark, font, sub, sup, span, a');
    formatTags.forEach((t) => {
      const parent = t.parentNode;
      if (parent) {
        while (t.firstChild) {
          parent.insertBefore(t.firstChild, t);
        }
        parent.removeChild(t);
      }
    });

    p.innerHTML = temp.innerHTML.trim() || '<br>';

    if (block.parentNode) {
      block.parentNode.replaceChild(p, block);
    }
    return p;
  };

  if (range.collapsed) {
    // Case 1: Cursor in paragraph without active highlight
    const activeBlock = (container as HTMLElement)?.closest('p, h1, h2, h3, h4, h5, h6, li, div, blockquote, pre') as HTMLElement | null;

    if (activeBlock && editorEl.contains(activeBlock)) {
      if (activeBlock.tagName === 'P') {
        cleanInlineFormatting(activeBlock);
      } else {
        const newP = convertBlockToParagraph(activeBlock);
        // Place caret inside newP
        const newRange = document.createRange();
        newRange.selectNodeContents(newP);
        newRange.collapse(false);
        sel.removeAllRanges();
        sel.addRange(newRange);
      }
    }
  } else {
    // Case 2: Range selection across text or multiple blocks
    const blocks = Array.from(
      editorEl.querySelectorAll('p, h1, h2, h3, h4, h5, h6, li, div, blockquote, pre')
    ).filter((b) => sel.containsNode(b, true)) as HTMLElement[];

    if (blocks.length > 0) {
      blocks.forEach((block) => {
        if (['H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'DIV', 'BLOCKQUOTE', 'PRE', 'LI'].includes(block.tagName)) {
          convertBlockToParagraph(block);
        } else if (block.tagName === 'P') {
          cleanInlineFormatting(block);
        }
      });
    } else {
      const parentBlock = (container as HTMLElement)?.closest('p, h1, h2, h3, h4, h5, h6, li, div, blockquote') as HTMLElement | null;
      if (parentBlock && editorEl.contains(parentBlock)) {
        if (parentBlock.tagName !== 'P') {
          convertBlockToParagraph(parentBlock);
        } else {
          cleanInlineFormatting(parentBlock);
        }
      }
    }
  }

  // Trigger input event to update document state
  editorEl.dispatchEvent(new Event('input', { bubbles: true }));
  return true;
}

export type WhitespaceCleanupMode = 'normalize' | 'stripAll';

export interface WhitespaceCleanupResult {
  changed: boolean;
  modifiedNodes: number;
  scope: 'selection' | 'document';
}

export interface WordSelectionSnapshot {
  hasSelection: boolean;
  isAllPagesSelected: boolean;
  range: Range | null;
}

const HORIZONTAL_WS_CHAR_CLASS = '[ \\t\\r\\n\\f\\v\\u00A0\\u2000-\\u200A\\u202F\\u205F\\u3000]';
const HORIZONTAL_WS_RUN_REGEX = new RegExp(`${HORIZONTAL_WS_CHAR_CLASS}+`, 'g');

function getWordDocEditorsList(): HTMLElement[] {
  const pages = Array.from(document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]'));
  if (pages.length > 0) return pages;
  const fallback = document.getElementById('word-body-editable');
  return fallback ? [fallback] : [];
}

function isInsideSkippedWhitespaceContainer(node: Node): boolean {
  const parent = node.parentElement;
  if (!parent) return true;
  if (parent.closest('pre, svg, .word-shape-visual, [data-manual="true"], [data-page-break], [data-manual-page-break="true"]')) {
    return true;
  }
  return false;
}

function getActiveWordSelectionRange(): WordSelectionSnapshot {
  const isAllPagesSelected = Boolean(
    document.querySelector('[data-word-target="body"][data-all-selected="true"]')
  );
  if (isAllPagesSelected) {
    return { hasSelection: false, isAllPagesSelected: true, range: null };
  }
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0 || sel.isCollapsed) {
    return { hasSelection: false, isAllPagesSelected: false, range: null };
  }
  const range = sel.getRangeAt(0);
  if (!range.toString()) {
    return { hasSelection: false, isAllPagesSelected: false, range: null };
  }
  const ancestorEl =
    range.commonAncestorContainer.nodeType === Node.ELEMENT_NODE
      ? (range.commonAncestorContainer as HTMLElement)
      : range.commonAncestorContainer.parentElement;
  const insideEditor = Boolean(
    ancestorEl?.closest('[data-doc-editor="true"], #word-body-editable')
  );
  if (!insideEditor) {
    return { hasSelection: false, isAllPagesSelected: false, range: null };
  }
  return { hasSelection: true, isAllPagesSelected: false, range };
}

export function captureWordSelectionSnapshot(): WordSelectionSnapshot {
  const info = getActiveWordSelectionRange();
  return {
    hasSelection: info.hasSelection,
    isAllPagesSelected: info.isAllPagesSelected,
    range: info.range ? info.range.cloneRange() : null,
  };
}

export function hasActiveWordTextSelection(snapshot?: WordSelectionSnapshot | null): boolean {
  if (snapshot) {
    if (snapshot.isAllPagesSelected) return true;
    if (
      snapshot.hasSelection &&
      snapshot.range &&
      !snapshot.range.collapsed &&
      snapshot.range.startContainer.isConnected &&
      snapshot.range.endContainer.isConnected &&
      snapshot.range.toString().length > 0
    ) {
      return true;
    }
  }
  const info = getActiveWordSelectionRange();
  return info.hasSelection || info.isAllPagesSelected;
}

function resolveEffectiveSelectionSnapshot(capturedSnapshot?: WordSelectionSnapshot | null): WordSelectionSnapshot {
  if (capturedSnapshot) {
    if (capturedSnapshot.isAllPagesSelected) {
      return { hasSelection: false, isAllPagesSelected: true, range: null };
    }
    if (
      capturedSnapshot.hasSelection &&
      capturedSnapshot.range &&
      !capturedSnapshot.range.collapsed &&
      capturedSnapshot.range.startContainer.isConnected &&
      capturedSnapshot.range.endContainer.isConnected &&
      capturedSnapshot.range.toString().length > 0
    ) {
      return capturedSnapshot;
    }
  }
  return getActiveWordSelectionRange();
}

function collectScopedTextNodes(
  scope: 'auto' | 'selection' | 'document',
  capturedSnapshot?: WordSelectionSnapshot | null
): {
  effectiveScope: 'selection' | 'document';
  entries: Array<{ node: Text; startOffset: number; endOffset: number }>;
} {
  const selInfo = resolveEffectiveSelectionSnapshot(capturedSnapshot);
  const hasAnySelection = selInfo.hasSelection || selInfo.isAllPagesSelected;
  const useSelection = scope === 'selection' || (scope === 'auto' && hasAnySelection);

  if (useSelection && selInfo.range && !selInfo.isAllPagesSelected) {
    const range = selInfo.range;
    const editors = getWordDocEditorsList();
    const entries: Array<{ node: Text; startOffset: number; endOffset: number }> = [];

    editors.forEach((editor) => {
      const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT, null);
      let curr = walker.nextNode() as Text | null;
      while (curr) {
        if (!isInsideSkippedWhitespaceContainer(curr) && curr.nodeValue) {
          try {
            if (range.intersectsNode(curr)) {
              const len = curr.nodeValue.length;
              const startOffset = curr === range.startContainer ? Math.max(0, Math.min(len, range.startOffset)) : 0;
              const endOffset = curr === range.endContainer ? Math.max(startOffset, Math.min(len, range.endOffset)) : len;
              if (endOffset > startOffset) {
                entries.push({ node: curr, startOffset, endOffset });
              }
            }
          } catch {}
        }
        curr = walker.nextNode() as Text | null;
      }
    });

    return { effectiveScope: 'selection', entries };
  }

  const editors = getWordDocEditorsList();
  const entries: Array<{ node: Text; startOffset: number; endOffset: number }> = [];
  editors.forEach((editor) => {
    const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT, null);
    let curr = walker.nextNode() as Text | null;
    while (curr) {
      if (!isInsideSkippedWhitespaceContainer(curr) && curr.nodeValue) {
        entries.push({ node: curr, startOffset: 0, endOffset: curr.nodeValue.length });
      }
      curr = walker.nextNode() as Text | null;
    }
  });

  return {
    effectiveScope: useSelection && selInfo.isAllPagesSelected ? 'selection' : 'document',
    entries,
  };
}

/**
 * Cleans up extra horizontal whitespace across selected text or entire Word document
 * while preserving paragraph structure, line breaks, and inline styling tags.
 */
export function cleanupExtraWhitespaceInWord(options: {
  mode: WhitespaceCleanupMode;
  scope?: 'auto' | 'selection' | 'document';
  capturedSnapshot?: WordSelectionSnapshot | null;
}): WhitespaceCleanupResult {
  const { mode, scope = 'auto', capturedSnapshot } = options;
  const { effectiveScope, entries } = collectScopedTextNodes(scope, capturedSnapshot);
  if (entries.length === 0) {
    return { changed: false, modifiedNodes: 0, scope: effectiveScope };
  }

  const replacement = mode === 'stripAll' ? '' : ' ';
  let modifiedNodes = 0;

  // Track exact start/end flags on each touched node before mutation
  const entryMetaMap = new Map<Text, { touchesStart: boolean; touchesEnd: boolean }>();

  // Pass 1: normalize/strip runs inside each text node segment
  entries.forEach(({ node, startOffset, endOffset }) => {
    const raw = node.nodeValue || '';
    const touchesStart = startOffset === 0;
    const touchesEnd = endOffset === raw.length;
    entryMetaMap.set(node, { touchesStart, touchesEnd });

    const before = raw.slice(0, startOffset);
    const target = raw.slice(startOffset, endOffset);
    const after = raw.slice(endOffset);
    const nextTarget = target.replace(HORIZONTAL_WS_RUN_REGEX, replacement);
    const nextFull = `${before}${nextTarget}${after}`;
    if (nextFull !== raw) {
      node.nodeValue = nextFull;
      modifiedNodes += 1;
    }
  });

  // Pass 2 (normalize mode): collapse cross-inline-tag spaces and trim leading/trailing block edge spaces
  if (mode === 'normalize') {
    const editors = getWordDocEditorsList();
    editors.forEach((editor) => {
      const blocks = Array.from(
        editor.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li, blockquote, td, th, .word-shape-text')
      );
      blocks.forEach((blk) => {
        if (isInsideSkippedWhitespaceContainer(blk)) return;
        const blockHasVisibleChars = /\S/.test(blk.textContent || '');
        const walker = document.createTreeWalker(blk, NodeFilter.SHOW_ALL, null);
        let atLineStart = true;
        let prevEndedWithSpace = false;
        const segmentNodes: Text[] = [];
        let curr = walker.nextNode();

        const trimSegmentEnd = () => {
          if (!blockHasVisibleChars || segmentNodes.length === 0) return;
          for (let i = segmentNodes.length - 1; i >= 0; i -= 1) {
            const candidate = segmentNodes[i];
            const val = candidate.nodeValue || '';
            if (val.length === 0) continue;
            const meta = entryMetaMap.get(candidate);
            if (meta?.touchesEnd && / +$/.test(val)) {
              const trimmed = val.replace(/ +$/, '');
              if (trimmed !== val) {
                candidate.nodeValue = trimmed;
                modifiedNodes += 1;
              }
            }
            if ((candidate.nodeValue || '').length > 0) break;
          }
          segmentNodes.length = 0;
        };

        while (curr) {
          if (curr.nodeType === Node.ELEMENT_NODE && (curr as HTMLElement).tagName === 'BR') {
            trimSegmentEnd();
            atLineStart = true;
            prevEndedWithSpace = false;
          } else if (curr.nodeType === Node.TEXT_NODE) {
            const t = curr as Text;
            if (!isInsideSkippedWhitespaceContainer(t)) {
              let val = t.nodeValue || '';
              if (val.length > 0) {
                const meta = entryMetaMap.get(t);
                if (meta?.touchesStart && val.startsWith(' ') && ((atLineStart && blockHasVisibleChars) || prevEndedWithSpace)) {
                  const trimmed = val.replace(/^ +/, '');
                  if (trimmed !== val) {
                    val = trimmed;
                    t.nodeValue = val;
                    modifiedNodes += 1;
                  }
                }
                if (val.length > 0) {
                  atLineStart = false;
                  prevEndedWithSpace = val.endsWith(' ');
                  segmentNodes.push(t);
                }
              }
            }
          }
          curr = walker.nextNode();
        }
        trimSegmentEnd();
      });
    });
  }

  return {
    changed: modifiedNodes > 0,
    modifiedNodes,
    scope: effectiveScope,
  };
}

export function buildWordFindRegex(searchQuery: string): RegExp | null {
  if (!searchQuery) return null;
  // Support Word standard wildcards: ^w (whitespace run) and ^t (tab)
  const parts = searchQuery.split(/(\^w|\^t)/g);
  const pattern = parts
    .map((part) => {
      if (part === '^w') {
        return `${HORIZONTAL_WS_CHAR_CLASS}+`;
      }
      if (part === '^t') {
        return '\\t';
      }
      return part.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    })
    .join('');
  try {
    return new RegExp(pattern, 'gi');
  } catch {
    return null;
  }
}

export function findAndReplaceInWord(options: {
  searchQuery: string;
  replaceQuery: string;
  scope?: 'auto' | 'selection' | 'document';
  capturedSnapshot?: WordSelectionSnapshot | null;
}): { replacedCount: number; scope: 'selection' | 'document' } {
  const { searchQuery, replaceQuery, scope = 'auto', capturedSnapshot } = options;
  const regex = buildWordFindRegex(searchQuery);
  if (!regex) {
    return { replacedCount: 0, scope: 'document' };
  }

  const { effectiveScope, entries } = collectScopedTextNodes(scope, capturedSnapshot);
  let replacedCount = 0;

  entries.forEach(({ node, startOffset, endOffset }) => {
    const raw = node.nodeValue || '';
    const before = raw.slice(0, startOffset);
    const target = raw.slice(startOffset, endOffset);
    const after = raw.slice(endOffset);
    regex.lastIndex = 0;
    if (regex.test(target)) {
      regex.lastIndex = 0;
      const nextTarget = target.replace(regex, () => {
        replacedCount += 1;
        return replaceQuery;
      });
      node.nodeValue = `${before}${nextTarget}${after}`;
    }
  });

  return { replacedCount, scope: effectiveScope };
}

export {
  type WordAlignmentType,
  type KashidaLevel,
  type AlignmentOptions,
  type KashidaApplyOptions,
  type LineFitMode,
  type LineFitScope,
  type LineFitPreset,
  type LineFitOptions,
  type LineFitResult,
  type ActiveBlockLineFitState,
  applyArabicKashida,
  applyArabicKashidaToText,
  applyWordParagraphAlignment,
  getActiveParagraphAlignment,
  isArabicTextPresent,
  snapRangeToWholeWordBoundaries,
  getActiveBlockLineFitState,
  applyA4LineFitToEditor,
} from './paragraphAlignmentEngine';






