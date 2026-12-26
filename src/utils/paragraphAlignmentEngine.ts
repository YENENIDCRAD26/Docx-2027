import {
  type AdaptiveKashidaMode,
  type AdaptiveKashidaProfile,
  isKashidaExcludedBlock,
  loadAdaptiveKashidaConfig,
  measureElementLastLineGapRatio,
  measureElementLineFitMetrics,
  resolveAdaptiveKashidaProfile,
} from './paperDimensions';

export type WordAlignmentType = 'right' | 'center' | 'left' | 'justify';
export type KashidaLevel = 'none' | 'auto' | 'low' | 'medium' | 'high';
export type LineFitMode = 'reflow_pull' | 'fit_stretch_shrink';
export type LineFitScope = 'selected' | 'paragraph' | 'wholeDoc';
export type LineFitPreset = 'tight' | 'auto' | 'balanced' | 'full';

export interface AlignmentOptions {
  kashidaLevel?: KashidaLevel;
}

export interface KashidaApplyOptions {
  preserveAlignment?: boolean;
  forceJustify?: boolean;
}

const JOINING_ARABIC_LETTERS = new Set(
  'بتثجحخسشصضطظعغفقكلمنهيئ'.split('')
);
const NON_JOIN_AFTER_LAM = new Set('اأإآ'.split(''));
const ARABIC_DIACRITIC_RE = /^[\u064B-\u065F\u0670]$/;
const ARABIC_LETTER_RE = /^[\u0621-\u064A]$/;
const INLINE_DATE_RE = /^(?:\d{1,4}[\/\-]\d{1,2}[\/\-]\d{1,4}|[٠-٩]{1,4}[\/\-][٠-٩]{1,2}[\/\-][٠-٩]{1,4})$/;

interface LetterCluster {
  base: string;
  marks: string;
}

function splitWordClusters(word: string): LetterCluster[] {
  const clusters: LetterCluster[] = [];
  for (const ch of word) {
    if (ARABIC_DIACRITIC_RE.test(ch) && clusters.length > 0) {
      clusters[clusters.length - 1].marks += ch;
    } else {
      clusters.push({ base: ch, marks: '' });
    }
  }
  return clusters;
}

function stretchArabicWord(
  rawWord: string,
  level: KashidaLevel,
  insertsOverride?: number
): string {
  const cleanWord = rawWord.replace(/\u0640+/g, '');
  if (level === 'none' || cleanWord.length < 4) return cleanWord;
  if (/[0-9٠-٩A-Za-z]/.test(cleanWord)) return cleanWord;

  const clusters = splitWordClusters(cleanWord);
  const arabicLetterCount = clusters.filter((c) => ARABIC_LETTER_RE.test(c.base)).length;
  if (arabicLetterCount < 4) return cleanWord;

  const validSlots: number[] = [];
  for (let i = 0; i < clusters.length - 1; i++) {
    const cur = clusters[i].base;
    const next = clusters[i + 1].base;
    if (!JOINING_ARABIC_LETTERS.has(cur)) continue;
    if (!ARABIC_LETTER_RE.test(next)) continue;
    // حماية لام الألف (لا، لأ، لإ، لآ) من الانفصال
    if (cur === 'ل' && NON_JOIN_AFTER_LAM.has(next)) continue;
    // تجنب فصل بادئة الجر الأحادية مع ال التعريف
    if (i === 0 && (cur === 'ب' || cur === 'ل' || cur === 'ك' || cur === 'ف') && next === 'ا') continue;
    if (i === 1 && clusters[0].base === 'ا' && cur === 'ل') continue;
    validSlots.push(i);
  }

  if (validSlots.length === 0) return cleanWord;

  const tatweelAtSlot = new Map<number, number>();
  const primarySlot = validSlots[validSlots.length - 1];
  const insertsWanted = insertsOverride ?? (level === 'low' ? 1 : level === 'high' ? 3 : 2);

  if (insertsWanted <= 1) {
    tatweelAtSlot.set(primarySlot, 1);
  } else if (insertsWanted === 2) {
    tatweelAtSlot.set(primarySlot, 2);
    if (validSlots.length >= 3) {
      tatweelAtSlot.set(validSlots[0], 1);
    }
  } else {
    tatweelAtSlot.set(primarySlot, 2);
    if (validSlots.length >= 2) {
      const secondarySlot = validSlots[0];
      if (secondarySlot !== primarySlot && Math.abs(secondarySlot - primarySlot) > 1) {
        tatweelAtSlot.set(secondarySlot, 2);
      }
    }
  }

  let out = '';
  for (let i = 0; i < clusters.length; i++) {
    out += clusters[i].base + clusters[i].marks;
    const count = tatweelAtSlot.get(i);
    if (count) {
      out += '\u0640'.repeat(count);
    }
  }
  return out;
}

/**
 * تحويل نص عربي بإدراج أو تعديل أو إزالة رموز التطويل (\u0640) وفق مستوى الكشيدة والملف التكيفي
 * مع حماية الأرقام وفواصل الآلاف والتواريخ وتسلسل «لا» والتشكيل.
 */
export function applyArabicKashidaToText(
  text: string,
  level: KashidaLevel,
  adaptiveProfile?: AdaptiveKashidaProfile
): string {
  if (!text) return text;
  const cleaned = text
    .replace(/\u0640+/g, '')
    .replace(/([\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF\u064B-\u065F\u0670])[\u200B\u200C\u200D\u200E\u200F\u2060\uFEFF\u00AD\u034F\u180E]+(?=[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF])/g, '$1');
  if (level === 'none') {
    return cleaned;
  }

  const tokens = cleaned.split(/(\s+|[\u2066\u2068][^\u2069]*\u2069)/g);
  const stride = adaptiveProfile?.stride ?? (level === 'low' ? 3 : level === 'high' ? 1 : 2);
  const insertsWanted = adaptiveProfile?.insertsPerWord ?? (level === 'low' ? 1 : level === 'high' ? 2 : 1);
  const eligibleTotal = tokens.filter((tok) => {
    if (!tok || /^\s+$/.test(tok) || /^[\u2066\u2068]/.test(tok)) return false;
    if (/[0-9٠-٩]/.test(tok) || INLINE_DATE_RE.test(tok)) return false;
    const pureArabic = tok.replace(/[^\u0621-\u064A\u064B-\u065F\u0670]/g, '');
    return pureArabic.length >= 4;
  }).length;
  const maxStretched = adaptiveProfile
    ? Math.max(adaptiveProfile.minWordsCap, Math.ceil(eligibleTotal * adaptiveProfile.maxWordsRatio))
    : eligibleTotal;

  let idx = 0;
  let stretched = 0;

  return tokens
    .map((tok) => {
      if (!tok || /^\s+$/.test(tok) || /^[\u2066\u2068]/.test(tok)) return tok;
      if (/^[•·▪■●○✓✔◆◇▸▹►◄—–\-*]+$/.test(tok)) return tok;
      if (/[0-9٠-٩]/.test(tok) || INLINE_DATE_RE.test(tok)) return tok;
      const pureArabic = tok.replace(/[^\u0621-\u064A\u064B-\u065F\u0670]/g, '');
      if (pureArabic.length < 4) return tok;

      const applyNow = idx % stride === 0 && stretched < maxStretched;
      idx++;
      if (!applyNow) return tok;

      const match = tok.match(/^([^\u0621-\u06D3]*)([\u0621-\u06D3\u064B-\u065F\u0670]+)([^\u0621-\u06D3]*)$/);
      if (!match) return tok;
      const nextCore = stretchArabicWord(match[2], level, insertsWanted);
      if (nextCore !== match[2]) stretched++;
      return `${match[1]}${nextCore}${match[3]}`;
    })
    .join('');
}

function isNumberedOrBulletedBlock(block: HTMLElement): boolean {
  if (block.tagName === 'LI') return true;
  const raw = (block.textContent || '')
    .replace(/[\u0640\u200B\u200C\u200D\u200E\u200F\u2066-\u2069\uFEFF]/g, '')
    .trim();
  return /^(?:[•·▪■●○✓✔◆◇▸▹►◄—–\-*]+\s*|\(?\s*[\d٠-٩]{1,3}\s*[\)\.\-–—:]\s*|\(?\s*(?:أ|ب|ج|د|هـ|و|ز|ح|ط|ي)\s*[\)\.\-–—:]\s*)/.test(
    raw
  );
}

function applyAdaptiveBlockStylingAndProfile(
  block: HTMLElement,
  level: KashidaLevel,
  options: KashidaApplyOptions = {},
  applyTextTransform: boolean = true
): AdaptiveKashidaProfile | null {
  if (!block || block.getAttribute('data-protected') === 'true') return null;
  const isListItem = block.tagName === 'LI';
  const isNumberedOrBulleted = isNumberedOrBulletedBlock(block);

  if (level === 'none' || isKashidaExcludedBlock(block.textContent || '', block.tagName)) {
    const prevAlign = block.getAttribute('data-prev-align');
    if (block.getAttribute('data-kashida-auto') === 'true' && prevAlign) {
      block.style.textAlign = prevAlign;
      block.setAttribute('data-align-mode', prevAlign);
    }
    block.removeAttribute('data-prev-align');
    block.style.setProperty('text-justify', 'auto');
    block.style.wordSpacing = '';
    block.style.letterSpacing = '';
    block.removeAttribute('data-kashida');
    block.removeAttribute('data-kashida-auto');
    block.removeAttribute('data-kashida-mode');
    block.removeAttribute('data-kashida-gap-ratio');
    block.removeAttribute('data-kashida-list-compat');
    if (isListItem) {
      block.style.setProperty('display', 'list-item');
      block.style.setProperty('list-style-position', 'outside');
    }
    if (applyTextTransform) {
      removeKashidaTatweelFromElement(block);
    }
    return null;
  }

  // تنظيف أي سلاسل تطويل مكررة مسبقاً قبل القياس وإعادة الحساب
  if (applyTextTransform || block.getAttribute('data-kashida-auto') === 'true') {
    removeKashidaTatweelFromElement(block);
  }

  // عزل حدود الفقرة مع الحفاظ الكامل على علامات الترقيم والنقاط لعناصر القوائم <li>
  if (isListItem) {
    block.style.setProperty('display', 'list-item');
    block.style.setProperty('list-style-position', 'outside');
  } else {
    block.style.display = 'block';
  }
  block.style.clear = 'both';
  block.style.unicodeBidi = 'isolate';
  block.setAttribute('data-kashida-isolated', 'true');
  if (isNumberedOrBulleted) {
    block.setAttribute('data-kashida-list-compat', 'true');
    block.style.setProperty('text-indent', '0px');
  } else {
    block.removeAttribute('data-kashida-list-compat');
  }

  const curAlign = block.style.textAlign || window.getComputedStyle(block).textAlign || 'right';
  const keepCenter = Boolean(options.preserveAlignment && curAlign === 'center' && !options.forceJustify);
  if (!keepCenter) {
    if (!block.hasAttribute('data-prev-align') && curAlign !== 'justify') {
      block.setAttribute('data-prev-align', curAlign);
    }
    block.style.setProperty('text-align', 'justify', 'important');
    if (block.style.direction !== 'ltr') {
      block.style.direction = 'rtl';
    }
    block.setAttribute('data-align-mode', 'justify');
  }

  const gapMeasure = measureElementLastLineGapRatio(block);
  const profile = resolveAdaptiveKashidaProfile(
    gapMeasure.gapRatio,
    level,
    loadAdaptiveKashidaConfig(),
    gapMeasure.lineCount
  );

  block.setAttribute('data-kashida', level);
  block.setAttribute('data-kashida-auto', 'true');
  block.setAttribute('data-kashida-mode', profile.mode);
  block.setAttribute('data-kashida-gap-ratio', gapMeasure.gapRatio.toFixed(3));

  if (!keepCenter) {
    block.style.setProperty('text-justify', 'kashida', 'important');
    block.style.setProperty('text-align-last', block.style.direction === 'ltr' ? 'left' : 'right');
    block.style.wordSpacing = profile.wordSpacingCss;
    block.style.letterSpacing = '0px';
  }

  if (applyTextTransform) {
    applyKashidaLevelToElement(block, level, profile);
  }

  return profile;
}

/**
 * تطبيق أو تعديل أو إزالة الكشيدة العربية (\u0640) على النص المحدد أو الفقرة الحالية
 * مع عزل حدود الفقرات، وحساب نسبة فراغ السطر الأخير، وحفظ موضع التحديد وسجل التراجع.
 */
export function applyArabicKashida(
  level: KashidaLevel,
  options: KashidaApplyOptions = {}
): boolean {
  const applyAdaptiveBlockKashida = (block: HTMLElement | null) => {
    if (!block) return;
    applyAdaptiveBlockStylingAndProfile(block, level, options, true);
  };

  const allSelectedEditors = Array.from(
    document.querySelectorAll<HTMLElement>('[data-doc-editor="true"][data-all-selected="true"]')
  );
  if (allSelectedEditors.length > 0) {
    allSelectedEditors.forEach((ed) => {
      const blocks = Array.from(
        ed.querySelectorAll<HTMLElement>('p, div, h1, h2, h3, h4, h5, h6, li, blockquote, td, th')
      ).filter(
        (blk) =>
          !blk.hasAttribute('data-doc-editor') &&
          blk.closest('[data-doc-editor="true"]') === ed &&
          !isContainerWrapperDiv(blk)
      );
      if (blocks.length === 0) {
        applyKashidaLevelToElement(ed, level);
      } else {
        blocks.forEach((blk) => {
          applyAdaptiveBlockKashida(blk);
        });
      }
    });
    allSelectedEditors[0].dispatchEvent(new Event('input', { bubbles: true }));
    return true;
  }

  const selection = window.getSelection();
  if (!selection || selection.rangeCount === 0) return false;

  const range = selection.getRangeAt(0);
  const anchorNode = range.commonAncestorContainer;
  const anchorElement =
    anchorNode.nodeType === Node.ELEMENT_NODE
      ? (anchorNode as HTMLElement)
      : anchorNode.parentElement;

  const editorContainer = anchorElement?.closest(
    '[data-doc-editor="true"]'
  ) as HTMLElement | null;
  if (!editorContainer) return false;

  // الحالة 1: وجود نص مظلّل محدد (!range.collapsed) — تطبيق الكشيدة التكيفية على الفقرات والنصوص المحددة
  if (!range.collapsed) {
    const startContainer = range.startContainer;
    const endContainer = range.endContainer;
    const startOffset = range.startOffset;
    const endOffset = range.endOffset;

    const blocks = getTargetBlocksInEditor(range, editorContainer);
    const blockProfileMap = new Map<HTMLElement, AdaptiveKashidaProfile | null>();
    blocks.forEach((blk) => {
      const prof = applyAdaptiveBlockStylingAndProfile(blk, level, options, false);
      blockProfileMap.set(blk, prof);
    });

    const textNodes: Text[] = [];
    const walker = document.createTreeWalker(
      range.commonAncestorContainer.nodeType === Node.TEXT_NODE
        ? range.commonAncestorContainer.parentNode || editorContainer
        : range.commonAncestorContainer,
      NodeFilter.SHOW_TEXT,
      null
    );

    let current: Node | null;
    while ((current = walker.nextNode())) {
      const txt = current as Text;
      const parentEl = txt.parentElement;
      if (!parentEl || parentEl.closest('[data-protected="true"], script, style')) {
        continue;
      }
      try {
        if (range.intersectsNode(txt)) {
          textNodes.push(txt);
        }
      } catch {
        // ignore detached checks
      }
    }

    if (textNodes.length === 0 && startContainer.nodeType === Node.TEXT_NODE) {
      textNodes.push(startContainer as Text);
    }

    let nextStartNode: Text | null = null;
    let nextStartOffset = 0;
    let nextEndNode: Text | null = null;
    let nextEndOffset = 0;

    textNodes.forEach((txt) => {
      const raw = txt.nodeValue || '';
      const sliceStart = txt === startContainer ? startOffset : 0;
      const sliceEnd = txt === endContainer ? endOffset : raw.length;
      if (sliceEnd < sliceStart) return;

      const owningBlock = findClosestBlock(txt, editorContainer);
      if (owningBlock && isKashidaExcludedBlock(owningBlock.textContent || '', owningBlock.tagName)) {
        return;
      }

      const before = raw.slice(0, sliceStart);
      const selected = raw.slice(sliceStart, sliceEnd);
      const after = raw.slice(sliceEnd);

      const blockProfile = owningBlock ? blockProfileMap.get(owningBlock) ?? undefined : undefined;
      const transformed = applyArabicKashidaToText(selected, level, blockProfile);
      txt.nodeValue = before + transformed + after;

      if (!nextStartNode) {
        nextStartNode = txt;
        nextStartOffset = before.length;
      }
      nextEndNode = txt;
      nextEndOffset = before.length + transformed.length;
    });

    if (nextStartNode && nextEndNode) {
      try {
        const updatedRange = document.createRange();
        updatedRange.setStart(nextStartNode, nextStartOffset);
        updatedRange.setEnd(nextEndNode, nextEndOffset);
        selection.removeAllRanges();
        selection.addRange(updatedRange);
      } catch {
        // ignore range restore fallback
      }
    }

    editorContainer.dispatchEvent(new Event('input', { bubbles: true }));
    return true;
  }

  // الحالة 2: مؤشر الكتابة داخل فقرة (collapsed) — تطبيق الكشيدة التكيفية على الفقرة النشطة مع حفظ موضع المؤشر
  const targetBlocks = getTargetBlocksInEditor(range, editorContainer);
  if (targetBlocks.length === 0) {
    return false;
  }

  // حفظ إزاحة النص بدون رموز التطويل لإعادة المؤشر للموقع المنطقي الصحيح
  const activeBlock = findClosestBlock(range.startContainer, editorContainer);
  let logicalOffsetInBlock = 0;
  if (activeBlock) {
    try {
      const preCaret = range.cloneRange();
      preCaret.selectNodeContents(activeBlock);
      preCaret.setEnd(range.endContainer, range.endOffset);
      logicalOffsetInBlock = preCaret.toString().replace(/\u0640/g, '').length;
    } catch {
      logicalOffsetInBlock = 0;
    }
  }

  targetBlocks.forEach((block) => {
    applyAdaptiveBlockKashida(block);
  });

  if (activeBlock) {
    restoreLogicalCaretOffset(activeBlock, logicalOffsetInBlock);
  }

  editorContainer.dispatchEvent(new Event('input', { bubbles: true }));
  return true;
}

/**
 * إعادة حساب الكشيدة التكيفية لجميع الفقرات المفعّلة داخل المحرر عند تغيير العتبات (70% / 50% / عكس العتبات)
 */
export function recalculateActiveKashidaBlocks(): boolean {
  if (typeof document === 'undefined') return false;
  const editors = Array.from(document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]'));
  if (editors.length === 0) return false;

  const sel = window.getSelection();
  const activeAnchor = sel && sel.rangeCount > 0 ? sel.getRangeAt(0).startContainer : null;
  const activeBlock = activeAnchor
    ? editors.map((ed) => findClosestBlock(activeAnchor, ed)).find(Boolean) || null
    : null;
  let logicalOffset = 0;
  if (activeBlock && sel && sel.rangeCount > 0) {
    try {
      const pre = sel.getRangeAt(0).cloneRange();
      pre.selectNodeContents(activeBlock);
      pre.setEnd(sel.getRangeAt(0).endContainer, sel.getRangeAt(0).endOffset);
      logicalOffset = pre.toString().replace(/\u0640/g, '').length;
    } catch {
      logicalOffset = 0;
    }
  }

  let updatedAny = false;
  editors.forEach((ed) => {
    const kashidaBlocks = Array.from(
      ed.querySelectorAll<HTMLElement>('[data-kashida-auto="true"], [data-canva-kashida="true"], [data-kashida]')
    ).filter((blk) => !isContainerWrapperDiv(blk));
    kashidaBlocks.forEach((blk) => {
      const rawLevel = blk.getAttribute('data-kashida') as KashidaLevel | null;
      const lvl: KashidaLevel =
        rawLevel === 'auto' || rawLevel === 'low' || rawLevel === 'medium' || rawLevel === 'high'
          ? rawLevel
          : 'auto';
      applyAdaptiveBlockStylingAndProfile(blk, lvl, { forceJustify: true }, true);
      updatedAny = true;
    });
  });

  if (activeBlock && sel?.isCollapsed) {
    restoreLogicalCaretOffset(activeBlock, logicalOffset);
  }
  if (updatedAny) {
    editors[0].dispatchEvent(new Event('input', { bubbles: true }));
  }
  return updatedAny;
}

/**
 * تطبيق محاذاة الفقرات والكشيدة العربية ديناميكياً داخل حاوية المحرر المحمية
 */
function hasMeaningfulFragmentContent(frag: DocumentFragment): boolean {
  if ((frag.textContent || '').replace(/[\u200B\uFEFF\s]/g, '').length > 0) {
    return true;
  }
  return Boolean(frag.querySelector('img, svg, table, hr, input, textarea, canvas, video, audio'));
}

function trimEdgeBreaks(frag: DocumentFragment): void {
  const isIgnorable = (node: ChildNode | null): boolean => {
    if (!node) return false;
    if (node.nodeType === Node.TEXT_NODE) {
      return (node.nodeValue || '').replace(/[\u200B\uFEFF\s]/g, '').length === 0;
    }
    if (node.nodeType === Node.ELEMENT_NODE) {
      const el = node as HTMLElement;
      if (el.tagName === 'BR') return true;
      if (el.children.length === 0 && !el.querySelector('img, svg') && (el.textContent || '').replace(/[\u200B\uFEFF\s]/g, '').length === 0) {
        return true;
      }
    }
    return false;
  };
  while (frag.firstChild && isIgnorable(frag.firstChild)) {
    frag.removeChild(frag.firstChild);
  }
  while (frag.lastChild && isIgnorable(frag.lastChild)) {
    frag.removeChild(frag.lastChild);
  }
}

function getEffectiveSelectionTextRange(range: Range): Range {
  const normalized = range.cloneRange();
  if (normalized.collapsed) return normalized;

  // On Android/Chrome selecting line 1 often places endContainer at offset 0 of line 2
  try {
    if (normalized.endContainer.nodeType === Node.TEXT_NODE && normalized.endOffset === 0) {
      const prevNode = normalized.endContainer.previousSibling;
      if (prevNode) {
        if (prevNode.nodeType === Node.TEXT_NODE) {
          normalized.setEnd(prevNode, (prevNode.nodeValue || '').length);
        } else {
          normalized.setEndAfter(prevNode);
        }
      }
    }
    if (normalized.startContainer.nodeType === Node.TEXT_NODE) {
      const len = (normalized.startContainer.nodeValue || '').length;
      if (normalized.startOffset >= len && len > 0) {
        const nextNode = normalized.startContainer.nextSibling;
        if (nextNode) {
          normalized.setStartBefore(nextNode);
        }
      }
    }
  } catch {
    return range.cloneRange();
  }
  return normalized;
}

/**
 * Splits a single block containing <br> line breaks into sibling blocks around the selected line(s)
 * so centering/aligning one selected line (e.g. البسملة) does not affect neighboring lines.
 */
function splitBlockAtBrForSelection(
  block: HTMLElement,
  rawRange: Range
): { target: HTMLElement; before?: HTMLElement; after?: HTMLElement } | null {
  if (rawRange.collapsed) return null;
  if (block.getAttribute('data-protected') === 'true') return null;
  if (['LI', 'TD', 'TH', 'TABLE', 'TR', 'THEAD', 'TBODY'].includes(block.tagName)) return null;
  if (block.querySelector('table, ul, ol')) return null;

  const brList = Array.from(block.querySelectorAll('br')).filter(
    (br) => br.parentElement && !br.closest('[data-protected="true"]')
  );
  if (brList.length === 0) return null;

  const effRange = getEffectiveSelectionTextRange(rawRange);
  let prevBr: HTMLBRElement | null = null;
  let nextBr: HTMLBRElement | null = null;

  for (const br of brList) {
    try {
      const brBefore = document.createRange();
      brBefore.setStartBefore(br);
      brBefore.setEndAfter(br);

      const cmpBrEndVsSelStart = brBefore.compareBoundaryPoints(Range.START_TO_END, effRange);
      if (cmpBrEndVsSelStart <= 0) {
        // brBefore.end <= effRange.start -> <br> is at or before selection start
        prevBr = br;
        continue;
      }

      const cmpBrStartVsSelEnd = brBefore.compareBoundaryPoints(Range.END_TO_START, effRange);
      if (cmpBrStartVsSelEnd >= 0) {
        // brBefore.start >= effRange.end -> <br> is at or after selection end
        if (!nextBr) {
          nextBr = br;
        }
      }
    } catch {
      return null;
    }
  }

  if (!prevBr && !nextBr) return null;

  try {
    const beforeRange = document.createRange();
    beforeRange.setStart(block, 0);
    if (prevBr) {
      beforeRange.setEndBefore(prevBr);
    } else {
      beforeRange.setEnd(block, 0);
    }

    const midRange = document.createRange();
    if (prevBr) {
      midRange.setStartAfter(prevBr);
    } else {
      midRange.setStart(block, 0);
    }
    if (nextBr) {
      midRange.setEndBefore(nextBr);
    } else {
      midRange.setEnd(block, block.childNodes.length);
    }

    const afterRange = document.createRange();
    if (nextBr) {
      afterRange.setStartAfter(nextBr);
      afterRange.setEnd(block, block.childNodes.length);
    } else {
      afterRange.setStart(block, block.childNodes.length);
      afterRange.setEnd(block, block.childNodes.length);
    }

    const beforeFrag = beforeRange.cloneContents();
    const midFrag = midRange.cloneContents();
    const afterFrag = afterRange.cloneContents();

    trimEdgeBreaks(beforeFrag);
    trimEdgeBreaks(midFrag);
    trimEdgeBreaks(afterFrag);

    const hasBefore = hasMeaningfulFragmentContent(beforeFrag);
    const hasMid = hasMeaningfulFragmentContent(midFrag);
    const hasAfter = hasMeaningfulFragmentContent(afterFrag);

    if (!hasMid || (!hasBefore && !hasAfter)) {
      return null;
    }

    const origStyle = block.getAttribute('style') || '';
    const origDir = (block.getAttribute('dir') || block.style.direction || 'rtl').toLowerCase() === 'ltr' ? 'ltr' : 'rtl';
    const origAlign = block.getAttribute('data-align-mode') || block.style.textAlign || '';
    const origMarginTop = block.style.marginTop;
    const origMarginBottom = block.style.marginBottom;
    const tagName = ['P', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE'].includes(block.tagName)
      ? block.tagName.toLowerCase()
      : 'p';

    const makeCloneBlock = (frag: DocumentFragment, edgeTop: boolean, edgeBottom: boolean): HTMLElement => {
      const el = document.createElement(tagName);
      if (origStyle) el.setAttribute('style', origStyle);
      el.setAttribute('dir', origDir);
      el.style.direction = origDir;
      el.style.unicodeBidi = 'isolate';
      if (origAlign) el.setAttribute('data-align-mode', origAlign);
      el.style.marginTop = edgeTop ? (origMarginTop || '0px') : '0px';
      el.style.marginBottom = edgeBottom ? (origMarginBottom || '0px') : '0px';
      el.appendChild(frag);
      return el;
    };

    const parent = block.parentNode;
    if (!parent) return null;

    const beforeEl = hasBefore ? makeCloneBlock(beforeFrag, true, false) : undefined;
    const midEl = makeCloneBlock(midFrag, !hasBefore, !hasAfter);
    const afterEl = hasAfter ? makeCloneBlock(afterFrag, false, true) : undefined;

    if (beforeEl) parent.insertBefore(beforeEl, block);
    parent.insertBefore(midEl, block);
    if (afterEl) parent.insertBefore(afterEl, block);
    parent.removeChild(block);

    return { target: midEl, before: beforeEl, after: afterEl };
  } catch {
    return null;
  }
}

function clearInnerAlignmentConflicts(block: HTMLElement, alignment: WordAlignmentType): void {
  const innerElements = block.querySelectorAll<HTMLElement>(
    'div, p, h1, h2, h3, h4, h5, h6, blockquote, span, strong, b, em, i, u, font, mark'
  );
  innerElements.forEach((el) => {
    if (el.getAttribute('data-protected') === 'true' || el.closest('table')) return;
    if (alignment === 'center') {
      if (el.style.textAlign && el.style.textAlign !== 'center') {
        el.style.removeProperty('text-align');
      }
      if (el.style.getPropertyValue('text-align-last') && el.style.getPropertyValue('text-align-last') !== 'center') {
        el.style.removeProperty('text-align-last');
      }
      if (el.style.textIndent) {
        el.style.removeProperty('text-indent');
      }
      if (el.style.float) {
        el.style.removeProperty('float');
      }
      if (el.hasAttribute('data-kashida-isolated')) {
        el.removeAttribute('data-kashida-isolated');
      }
      if (el.hasAttribute('data-line-fit-full')) {
        el.removeAttribute('data-line-fit-full');
      }
    }
  });
}

function applyAlignmentToSingleBlock(
  block: HTMLElement,
  alignment: WordAlignmentType,
  kashidaLevel: KashidaLevel
): void {
  if (block.getAttribute('data-protected') === 'true') return;

  const isListBlock = block.tagName === 'LI' || block.tagName === 'OL' || block.tagName === 'UL';
  let resolvedDir: 'rtl' | 'ltr' = 'rtl';
  if (isListBlock) {
    const listAncestor = block.closest('ol, ul') as HTMLElement | null;
    resolvedDir = (
      listAncestor?.getAttribute('data-explicit-dir') ||
      listAncestor?.getAttribute('dir') ||
      block.getAttribute('dir') ||
      'rtl'
    ).toLowerCase() === 'ltr'
      ? 'ltr'
      : 'rtl';
    block.setAttribute('dir', resolvedDir);
    block.style.direction = resolvedDir;
  } else {
    resolvedDir = (block.getAttribute('dir') || block.style.direction || 'rtl').toLowerCase() === 'ltr' ? 'ltr' : 'rtl';
    block.style.direction = resolvedDir;
  }

  block.setAttribute('data-align-mode', alignment);
  block.style.setProperty('text-align', alignment);

  const alignLastValue =
    alignment === 'center'
      ? 'center'
      : alignment === 'left'
      ? 'left'
      : alignment === 'right'
      ? 'right'
      : resolvedDir === 'ltr'
      ? 'left'
      : 'right';
  block.style.setProperty('text-align-last', alignLastValue);

  if (alignment === 'center') {
    block.style.setProperty('text-indent', '0px');
    block.style.setProperty('unicode-bidi', 'isolate');
    if (!isListBlock && block.tagName !== 'TD' && block.tagName !== 'TH') {
      block.style.setProperty('display', 'block');
      block.style.setProperty('width', '100%');
      block.style.removeProperty('float');
    }
    clearInnerAlignmentConflicts(block, alignment);
  } else if (alignment === 'left' || alignment === 'right') {
    block.style.setProperty('unicode-bidi', 'isolate');
  }

  applyKashidaStyles(block, alignment, alignment === 'justify' ? kashidaLevel : 'none');
}

export function applyWordParagraphAlignment(
  alignment: WordAlignmentType,
  options: AlignmentOptions = {}
): void {
  const effectiveKashida: KashidaLevel = alignment === 'justify' ? (options.kashidaLevel || 'none') : 'none';

  const allSelectedEditors = Array.from(
    document.querySelectorAll<HTMLElement>('[data-doc-editor="true"][data-all-selected="true"]')
  );
  if (allSelectedEditors.length > 0) {
    allSelectedEditors.forEach((ed) => {
      ed.style.textAlign = alignment;
      const blocks = Array.from(
        ed.querySelectorAll<HTMLElement>('p, div, h1, h2, h3, h4, h5, h6, li, blockquote, td, th')
      ).filter(
        (blk) =>
          !blk.hasAttribute('data-doc-editor') &&
          !isContainerWrapperDiv(blk) &&
          blk.closest('[data-doc-editor="true"]') === ed
      );
      blocks.forEach((blk) => applyAlignmentToSingleBlock(blk, alignment, effectiveKashida));
    });
    allSelectedEditors[0].dispatchEvent(new Event('input', { bubbles: true }));
    return;
  }

  const selection = window.getSelection();
  if (!selection || selection.rangeCount === 0) return;

  const range = selection.getRangeAt(0);
  const anchorNode = range.commonAncestorContainer;
  const anchorElement =
    anchorNode.nodeType === Node.ELEMENT_NODE
      ? (anchorNode as HTMLElement)
      : anchorNode.parentElement;

  // حماية هيكل المستند: التأكد من أن التنسيق يقع حصراً داخل حاوية المحرر المعتمدة
  const editorContainer = anchorElement?.closest('[data-doc-editor="true"]') as HTMLElement | null;
  if (!editorContainer) return;

  // استخراج جميع الفقرات الواقعة ضمن التظليل أو الفقرة التي يقف عندها المؤشر
  const targetBlocks = getTargetBlocksInEditor(range, editorContainer);

  // إذا كان النص مكتوباً مباشرة داخل الحاوية دون فقرة <p>، نغلفه بفقرة قياسية محمية
  if (targetBlocks.length === 0) {
    const p = document.createElement('p');
    p.style.direction = 'rtl';
    p.style.margin = '0 0 8px 0';

    if (range.collapsed) {
      p.innerHTML = '<br>';
      editorContainer.appendChild(p);
      applyAlignmentToSingleBlock(p, alignment, effectiveKashida);
      setCursorToStartOfElement(p);
    } else {
      const contents = range.extractContents();
      trimEdgeBreaks(contents);
      p.appendChild(contents);
      range.insertNode(p);
      applyAlignmentToSingleBlock(p, alignment, effectiveKashida);
      try {
        const nextRange = document.createRange();
        nextRange.selectNodeContents(p);
        selection.removeAllRanges();
        selection.addRange(nextRange);
      } catch {
        // ignore selection restore error
      }
    }
    editorContainer.dispatchEvent(new Event('input', { bubbles: true }));
    return;
  }

  // إذا كان التظليل يغطي سطراً/أسطراً محددة داخل فقرة واحدة مفصولة بـ <br>، نفصل السطر المحدد فقط
  if (targetBlocks.length === 1 && !range.collapsed) {
    const splitRes = splitBlockAtBrForSelection(targetBlocks[0], range);
    if (splitRes) {
      applyAlignmentToSingleBlock(splitRes.target, alignment, effectiveKashida);
      try {
        const nextRange = document.createRange();
        nextRange.selectNodeContents(splitRes.target);
        selection.removeAllRanges();
        selection.addRange(nextRange);
      } catch {
        // ignore selection restore error
      }
      editorContainer.dispatchEvent(new Event('input', { bubbles: true }));
      return;
    }
  }

  // تطبيق المحاذاة والاتجاه والكشيدة على كل فقرة محددة
  targetBlocks.forEach((block) => {
    applyAlignmentToSingleBlock(block, alignment, effectiveKashida);
  });

  editorContainer.dispatchEvent(new Event('input', { bubbles: true }));
}

/**
 * قراءة حالة المحاذاة والكشيدة الحالية عند موضع المؤشر لتحديث شريط الأدوات
 */
export function getActiveParagraphAlignment(): {
  alignment: WordAlignmentType;
  kashidaLevel: KashidaLevel;
  kashidaMode?: AdaptiveKashidaMode;
  gapRatio?: number;
} {
  const selection = window.getSelection();
  if (!selection || selection.rangeCount === 0) {
    return { alignment: 'right', kashidaLevel: 'none' };
  }

  const node = selection.anchorNode;
  const el =
    node?.nodeType === Node.ELEMENT_NODE
      ? (node as HTMLElement)
      : node?.parentElement;

  const editorContainer = el?.closest('[data-doc-editor="true"]') as HTMLElement | null;
  if (!editorContainer || !el) {
    return { alignment: 'right', kashidaLevel: 'none' };
  }

  const block = findClosestBlock(el, editorContainer);
  if (!block) {
    return { alignment: 'right', kashidaLevel: 'none' };
  }

  const computed = window.getComputedStyle(block);
  const dataAlign = (block.getAttribute('data-align-mode') || '').trim().toLowerCase();
  const rawAlign = (block.style.textAlign || computed.textAlign || dataAlign).trim().toLowerCase();
  const rawAlignLast = (block.style.getPropertyValue('text-align-last') || computed.textAlignLast || '').trim().toLowerCase();

  let alignment: WordAlignmentType = 'right';
  if (rawAlign === 'center' || (dataAlign === 'center' && rawAlignLast !== 'right' && rawAlignLast !== 'left')) {
    alignment = 'center';
  } else if (rawAlign === 'left') {
    alignment = 'left';
  } else if (rawAlign === 'justify') {
    alignment = 'justify';
  }

  const kashidaLevel = (block.getAttribute('data-kashida') as KashidaLevel) || 'none';
  const kashidaMode = (block.getAttribute('data-kashida-mode') as AdaptiveKashidaMode | null) || undefined;
  const rawGap = parseFloat(block.getAttribute('data-kashida-gap-ratio') || '');
  const gapRatio = Number.isFinite(rawGap) ? rawGap : undefined;

  return { alignment, kashidaLevel, kashidaMode, gapRatio };
}

/**
 * تطبيق أو إزالة خصائص الكشيدة العربية التكيفية (Kashida / Tatweel Justification)
 */
function applyKashidaStyles(
  block: HTMLElement,
  alignment: WordAlignmentType,
  kashidaLevel: KashidaLevel
): void {
  const hadAutoKashida =
    block.getAttribute('data-kashida-auto') === 'true' ||
    block.getAttribute('data-canva-kashida') === 'true' ||
    block.hasAttribute('data-kashida');
  const hadLineFit =
    block.hasAttribute('data-line-fit') ||
    block.hasAttribute('data-line-fit-full');
  const blkDir = (block.getAttribute('dir') || block.style.direction || 'rtl').toLowerCase() === 'ltr' ? 'ltr' : 'rtl';

  if (alignment !== 'justify' || kashidaLevel === 'none' || isKashidaExcludedBlock(block.textContent || '', block.tagName)) {
    block.style.setProperty('text-justify', 'auto');
    if (alignment !== 'justify') {
      block.style.setProperty('text-align-last', alignment);
      block.removeAttribute('data-kashida-isolated');
      block.removeAttribute('data-canva-kashida');
      block.removeAttribute('data-prev-align');
      block.removeAttribute('data-line-fit');
      block.removeAttribute('data-line-fit-mode');
      block.removeAttribute('data-line-fit-step');
      block.removeAttribute('data-line-fit-full');
      block.removeAttribute('data-line-fit-kashida');
      block.style.wordSpacing = '';
      block.style.letterSpacing = blkDir === 'rtl' ? '0px' : '';
      if (alignment === 'center') {
        block.style.setProperty('text-indent', '0px');
      }
    } else if (hadAutoKashida || hadLineFit) {
      block.style.wordSpacing = '';
      block.style.letterSpacing = blkDir === 'rtl' ? '0px' : '';
    }
    if (hadAutoKashida) {
      removeKashidaTatweelFromElement(block);
    }
    block.removeAttribute('data-kashida');
    block.removeAttribute('data-kashida-auto');
    block.removeAttribute('data-kashida-mode');
    block.removeAttribute('data-kashida-gap-ratio');
    block.removeAttribute('data-kashida-list-compat');
    if (block.tagName === 'LI') {
      block.style.setProperty('display', 'list-item');
      block.style.setProperty('list-style-position', 'outside');
    }
    return;
  }

  const isListItem = block.tagName === 'LI';
  const isNumberedOrBulleted = isNumberedOrBulletedBlock(block);
  removeKashidaTatweelFromElement(block);
  if (isListItem) {
    block.style.setProperty('display', 'list-item');
    block.style.setProperty('list-style-position', 'outside');
  } else {
    block.style.display = 'block';
  }
  block.style.clear = 'both';
  block.style.unicodeBidi = 'isolate';
  block.setAttribute('data-kashida-isolated', 'true');
  if (isNumberedOrBulleted) {
    block.setAttribute('data-kashida-list-compat', 'true');
    block.style.setProperty('text-indent', '0px');
  } else {
    block.removeAttribute('data-kashida-list-compat');
  }

  const gapMeasure = measureElementLastLineGapRatio(block);
  const profile = resolveAdaptiveKashidaProfile(
    gapMeasure.gapRatio,
    kashidaLevel,
    loadAdaptiveKashidaConfig(),
    gapMeasure.lineCount
  );

  block.setAttribute('data-kashida', kashidaLevel);
  block.setAttribute('data-kashida-auto', 'true');
  block.setAttribute('data-kashida-mode', profile.mode);
  block.setAttribute('data-kashida-gap-ratio', gapMeasure.gapRatio.toFixed(3));
  block.style.setProperty('text-align', 'justify', 'important');
  block.style.setProperty('text-justify', 'kashida', 'important');
  block.style.setProperty('text-align-last', blkDir === 'ltr' ? 'left' : 'right');
  block.style.wordSpacing = profile.wordSpacingCss;
  block.style.letterSpacing = '0px';
  applyKashidaLevelToElement(block, kashidaLevel, profile);
}

function isContainerWrapperDiv(el: HTMLElement): boolean {
  if (el.tagName !== 'DIV') return false;
  if (el.hasAttribute('data-doc-editor') || el.hasAttribute('data-page-flow-wrapper')) return true;
  return Boolean(el.querySelector('p, h1, h2, h3, h4, h5, h6, li, blockquote, table, div'));
}

/**
 * تحديد جميع الفقرات المعزولة (P, H1-H6, LI, TD, TH) الواقعة داخل نطاق التحديد ضمن المحرر
 */
function getTargetBlocksInEditor(range: Range, editorContainer: HTMLElement): HTMLElement[] {
  const blocks = new Set<HTMLElement>();

  const startBlock = findClosestBlock(range.startContainer, editorContainer);
  const endBlock = findClosestBlock(range.endContainer, editorContainer);

  if (startBlock) blocks.add(startBlock);
  if (endBlock) blocks.add(endBlock);

  // إذا شمل التظليل عدة فقرات متتالية
  if (startBlock && endBlock && startBlock !== endBlock) {
    const allBlocks = Array.from(
      editorContainer.querySelectorAll('p, div, h1, h2, h3, h4, h5, h6, li, blockquote, td, th')
    ) as HTMLElement[];

    let insideRange = false;
    for (const blk of allBlocks) {
      if (blk === startBlock) insideRange = true;
      if (
        insideRange &&
        blk.closest('[data-doc-editor="true"]') === editorContainer &&
        !isContainerWrapperDiv(blk)
      ) {
        blocks.add(blk);
      }
      if (blk === endBlock) break;
    }
  }

  return Array.from(blocks);
}

function findClosestBlock(node: Node | null, root: HTMLElement): HTMLElement | null {
  const blockTags = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'LI', 'BLOCKQUOTE', 'TD', 'TH']);
  let current: Node | null = node;

  while (current && current !== root) {
    if (current.nodeType === Node.ELEMENT_NODE) {
      const el = current as HTMLElement;
      if (blockTags.has(el.tagName) && !el.hasAttribute('data-doc-editor') && !isContainerWrapperDiv(el)) {
        return el;
      }
    }
    current = current.parentNode;
  }

  return null;
}

function setCursorToStartOfElement(el: HTMLElement): void {
  const range = document.createRange();
  const sel = window.getSelection();
  range.setStart(el, 0);
  range.collapse(true);
  sel?.removeAllRanges();
  sel?.addRange(range);
}

function restoreLogicalCaretOffset(block: HTMLElement, logicalOffset: number): void {
  const sel = window.getSelection();
  if (!sel) return;
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT, null);
  let remaining = Math.max(0, logicalOffset);
  let node: Node | null;
  let lastText: Text | null = null;

  while ((node = walker.nextNode())) {
    const txt = node as Text;
    lastText = txt;
    const val = txt.nodeValue || '';
    let nonTatweelSeen = 0;
    for (let i = 0; i <= val.length; i++) {
      if (nonTatweelSeen >= remaining) {
        try {
          const r = document.createRange();
          r.setStart(txt, i);
          r.collapse(true);
          sel.removeAllRanges();
          sel.addRange(r);
          return;
        } catch {
          return;
        }
      }
      if (i < val.length && val[i] !== '\u0640') {
        nonTatweelSeen++;
      }
    }
    remaining -= nonTatweelSeen;
  }

  if (lastText) {
    try {
      const r = document.createRange();
      r.setStart(lastText, (lastText.nodeValue || '').length);
      r.collapse(true);
      sel.removeAllRanges();
      sel.addRange(r);
    } catch {
      // ignore
    }
  }
}

function applyKashidaLevelToElement(
  el: HTMLElement,
  level: KashidaLevel,
  adaptiveProfile?: AdaptiveKashidaProfile
) {
  const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, null);
  let node: Node | null;
  while ((node = walk.nextNode())) {
    const parentEl = node.parentElement;
    if (parentEl && parentEl.closest('[data-protected="true"]')) continue;
    if (node.nodeValue) {
      node.nodeValue = applyArabicKashidaToText(node.nodeValue, level, adaptiveProfile);
    }
  }
}

function removeKashidaTatweelFromElement(el: HTMLElement) {
  const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, null);
  let node: Node | null;
  while ((node = walk.nextNode())) {
    if (node.nodeValue && node.nodeValue.includes('\u0640')) {
      node.nodeValue = node.nodeValue.replace(/\u0640+/g, '');
    }
  }
}

const ARABIC_CHAR_ANY_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;
const WORD_CHAR_BOUNDARY_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFFA-Za-z0-9_]/;

export function isArabicTextPresent(text: string): boolean {
  return ARABIC_CHAR_ANY_RE.test(text || '');
}

/**
 * توسيع حدود نطاق التحديد ليشمل الكلمة الكاملة (يمنع قطع الكلمة العربية الواحدة إلى وسوم/عناصر منفصلة).
 */
export function snapRangeToWholeWordBoundaries(range: Range): Range {
  const cloned = range.cloneRange();
  if (cloned.collapsed) return cloned;

  try {
    if (cloned.startContainer.nodeType === Node.TEXT_NODE) {
      const text = cloned.startContainer.nodeValue || '';
      let start = Math.max(0, Math.min(text.length, cloned.startOffset));
      if (start > 0 && start < text.length && WORD_CHAR_BOUNDARY_RE.test(text[start]) && WORD_CHAR_BOUNDARY_RE.test(text[start - 1])) {
        while (start > 0 && WORD_CHAR_BOUNDARY_RE.test(text[start - 1])) {
          start -= 1;
        }
        cloned.setStart(cloned.startContainer, start);
      }
    }
    if (cloned.endContainer.nodeType === Node.TEXT_NODE) {
      const text = cloned.endContainer.nodeValue || '';
      let end = Math.max(0, Math.min(text.length, cloned.endOffset));
      if (end > 0 && end < text.length && WORD_CHAR_BOUNDARY_RE.test(text[end - 1]) && WORD_CHAR_BOUNDARY_RE.test(text[end])) {
        while (end < text.length && WORD_CHAR_BOUNDARY_RE.test(text[end])) {
          end += 1;
        }
        cloned.setEnd(cloned.endContainer, end);
      }
    }
  } catch {
    return range.cloneRange();
  }

  return cloned;
}

function cleanupExtraWhitespaceInsideBlock(block: HTMLElement): boolean {
  let changed = false;
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT, null);
  let node: Node | null;
  while ((node = walker.nextNode())) {
    const txt = node as Text;
    const parentEl = txt.parentElement;
    if (!parentEl || parentEl.closest('[data-protected="true"], code, pre, svg')) continue;
    const raw = txt.nodeValue || '';
    if (!raw) continue;
    const next = raw
      .replace(/([\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF\u064B-\u065F\u0670])[\u200B\u200C\u200D\u200E\u200F\u2060\uFEFF\u00AD\u034F\u180E]+(?=[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF])/g, '$1')
      .replace(/[ \t\u00A0]{2,}/g, ' ');
    if (next !== raw) {
      txt.nodeValue = next;
      changed = true;
    }
  }
  return changed;
}

export interface LineFitOptions {
  mode: LineFitMode;
  scope: LineFitScope;
  stepDelta?: number;
  stepLevel?: number;
  preset?: LineFitPreset;
  useSmartKashida?: boolean;
  kashidaLevel?: KashidaLevel;
  printableWidthPx?: number;
  range?: Range | null;
  reset?: boolean;
}

export interface LineFitResult {
  applied: boolean;
  updatedBlocks: number;
  stepLevel: number;
  effectiveMode: LineFitMode;
  wordSpacingPx: number;
  kashidaApplied: KashidaLevel;
  message: string;
}

export interface ActiveBlockLineFitState {
  mode: LineFitMode;
  stepLevel: number;
  wordSpacingPx: number;
  kashidaLevel: KashidaLevel;
  lineCount: number;
  gapRatio: number;
}

export function getActiveBlockLineFitState(printableWidthPx?: number): ActiveBlockLineFitState {
  const fallback: ActiveBlockLineFitState = {
    mode: 'fit_stretch_shrink',
    stepLevel: 0,
    wordSpacingPx: 0,
    kashidaLevel: 'none',
    lineCount: 1,
    gapRatio: 0,
  };
  if (typeof document === 'undefined') return fallback;
  const sel = window.getSelection();
  const anchor = sel && sel.rangeCount > 0 ? sel.getRangeAt(0).startContainer : null;
  const anchorEl = anchor
    ? anchor.nodeType === Node.ELEMENT_NODE
      ? (anchor as HTMLElement)
      : anchor.parentElement
    : null;
  const editor =
    (anchorEl?.closest('[data-doc-editor="true"]') as HTMLElement | null) ||
    (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement | null) ||
    (document.querySelector('[data-doc-editor="true"]') as HTMLElement | null);
  if (!editor) return fallback;

  const block = anchorEl ? findClosestBlock(anchorEl, editor) : (editor.querySelector('p, h1, h2, h3, li') as HTMLElement | null);
  if (!block) return fallback;

  const rawMode = block.getAttribute('data-line-fit-mode') || block.getAttribute('data-line-fit');
  const mode: LineFitMode = rawMode === 'reflow_pull' ? 'reflow_pull' : 'fit_stretch_shrink';
  const rawStep = parseFloat(block.getAttribute('data-line-fit-step') || '0');
  const stepLevel = Number.isFinite(rawStep) ? rawStep : 0;
  const rawWs = parseFloat(block.style.wordSpacing || window.getComputedStyle(block).wordSpacing || '0');
  const wordSpacingPx = Number.isFinite(rawWs) ? Math.round(rawWs * 100) / 100 : 0;
  const rawKashida = (block.getAttribute('data-kashida') as KashidaLevel | null) || 'none';
  const metrics = measureElementLineFitMetrics(block, printableWidthPx);

  return {
    mode,
    stepLevel,
    wordSpacingPx,
    kashidaLevel: rawKashida,
    lineCount: metrics.lineCount,
    gapRatio: metrics.gapRatio,
  };
}

function clampNumber(val: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, val));
}

function resolveLineFitTargetBlocks(scope: LineFitScope, range: Range | null): HTMLElement[] {
  const editors = Array.from(document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]'));
  if (editors.length === 0) return [];
  const allSelected = editors.some((ed) => ed.getAttribute('data-all-selected') === 'true');
  const effectiveScope: LineFitScope = allSelected ? 'wholeDoc' : scope;

  const collectFromEditor = (ed: HTMLElement): HTMLElement[] =>
    Array.from(
      ed.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li, blockquote, td, th')
    ).filter((blk) => !blk.hasAttribute('data-doc-editor') && !isContainerWrapperDiv(blk));

  if (effectiveScope === 'wholeDoc') {
    const out: HTMLElement[] = [];
    editors.forEach((ed) => out.push(...collectFromEditor(ed)));
    return out;
  }

  if (range) {
    const anchorEl =
      range.startContainer.nodeType === Node.ELEMENT_NODE
        ? (range.startContainer as HTMLElement)
        : range.startContainer.parentElement;
    const ownerEditor = anchorEl?.closest('[data-doc-editor="true"]') as HTMLElement | null;
    if (ownerEditor) {
      if (!range.collapsed) {
        const blocks = getTargetBlocksInEditor(range, ownerEditor);
        if (blocks.length > 0) return blocks;
      } else {
        const activeBlock = findClosestBlock(range.startContainer, ownerEditor);
        if (activeBlock) return [activeBlock];
      }
    }
  }

  const focusedEd =
    (document.querySelector('[data-doc-editor="true"]:focus') as HTMLElement | null) || editors[0];
  const firstBlocks = collectFromEditor(focusedEd);
  return firstBlocks.length > 0 ? [firstBlocks[0]] : [];
}

/**
 * محرك «احتواء ضمن الأسطر / السطر المحدد» المرتبط بحدود صفحة A4 (210mm × 297mm) واستواء الهامشين الأيمن والأيسر:
 * - وضع «ضم وإعادة التدفق» (reflow_pull): تنظيف المسافات الزائدة وسحب الأسطر الناقصة لإغلاق الفراغ دون تبعثر.
 * - وضع «تمدد/انكماش الاحتواء» (fit_stretch_shrink): مدّ بالكشيدة الذكية ثم معايرة تباعد الكلمات مع إبقاء letter-spacing للعربية 0px.
 */
export function applyA4LineFitToEditor(options: LineFitOptions): LineFitResult {
  const {
    mode,
    scope,
    stepDelta,
    stepLevel,
    preset,
    useSmartKashida = true,
    kashidaLevel = 'auto',
    printableWidthPx,
    range = null,
    reset = false,
  } = options;

  const editors = Array.from(document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]'));
  if (editors.length === 0) {
    return {
      applied: false,
      updatedBlocks: 0,
      stepLevel: 0,
      effectiveMode: mode,
      wordSpacingPx: 0,
      kashidaApplied: 'none',
      message: 'لم يتم العثور على حاوية المستند',
    };
  }

  const snappedRange = range && !range.collapsed ? snapRangeToWholeWordBoundaries(range) : range;

  // إعادة ضبط الاحتواء بالكامل
  if (reset) {
    const blocks = resolveLineFitTargetBlocks(scope, snappedRange);
    blocks.forEach((block) => {
      if (block.getAttribute('data-protected') === 'true') return;
      const prevAlign = block.getAttribute('data-prev-align');
      if (block.getAttribute('data-line-fit') && prevAlign) {
        block.style.textAlign = prevAlign;
        block.setAttribute('data-align-mode', prevAlign);
      }
      if (block.getAttribute('data-line-fit-kashida')) {
        removeKashidaTatweelFromElement(block);
        block.removeAttribute('data-kashida');
        block.removeAttribute('data-kashida-auto');
        block.removeAttribute('data-kashida-mode');
        block.removeAttribute('data-kashida-gap-ratio');
      }
      block.style.wordSpacing = '';
      const blkDir = (block.getAttribute('dir') || block.style.direction || 'rtl').toLowerCase();
      block.style.letterSpacing = blkDir === 'rtl' ? '0px' : '';
      block.style.setProperty('text-justify', 'auto');
      block.style.setProperty('text-align-last', blkDir === 'ltr' ? 'left' : 'right');
      block.removeAttribute('data-line-fit');
      block.removeAttribute('data-line-fit-mode');
      block.removeAttribute('data-line-fit-step');
      block.removeAttribute('data-line-fit-full');
      block.removeAttribute('data-line-fit-kashida');
      block.removeAttribute('data-prev-align');
      block.querySelectorAll<HTMLElement>('[data-line-fit-span="true"]').forEach((sp) => {
        sp.style.wordSpacing = '';
        sp.style.letterSpacing = blkDir === 'rtl' ? '0px' : '';
      });
    });

    editors[0].dispatchEvent(new Event('input', { bubbles: true }));
    return {
      applied: blocks.length > 0,
      updatedBlocks: blocks.length,
      stepLevel: 0,
      effectiveMode: mode,
      wordSpacingPx: 0,
      kashidaApplied: 'none',
      message: 'تمت إعادة ضبط الاحتواء ضمن الأسطر ✓',
    };
  }

  // معالجة تحديد جزئي لكلمات كاملة داخل سطر/فقرة واحدة عند scope='selected' (بدون تقطيع كلمة أبداً)
  if (
    scope === 'selected' &&
    snappedRange &&
    !snappedRange.collapsed &&
    mode === 'fit_stretch_shrink' &&
    preset !== 'full'
  ) {
    const startBlock = findClosestBlock(snappedRange.startContainer, editors.find((ed) => ed.contains(snappedRange.startContainer)) || editors[0]);
    const endBlock = findClosestBlock(snappedRange.endContainer, editors.find((ed) => ed.contains(snappedRange.endContainer)) || editors[0]);
    if (startBlock && endBlock && startBlock === endBlock && startBlock.getAttribute('data-protected') !== 'true') {
      const blockLen = (startBlock.textContent || '').replace(/\s+/g, ' ').trim().length;
      const selLen = snappedRange.toString().replace(/\s+/g, ' ').trim().length;
      if (blockLen > 0 && selLen > 0 && selLen < blockLen * 0.78) {
        const curStep = parseFloat(startBlock.getAttribute('data-line-fit-step') || '0') || 0;
        const targetStep =
          stepLevel !== undefined
            ? clampNumber(stepLevel, -6, 8)
            : preset === 'tight'
            ? -2
            : preset === 'balanced'
            ? 2
            : preset === 'auto'
            ? 1
            : clampNumber(curStep + (stepDelta ?? 1), -6, 8);

        const wordSpacingPx = Math.round(clampNumber(targetStep * 0.65, -2.8, 8.0) * 100) / 100;
        const selText = snappedRange.toString();
        const hasArabic = isArabicTextPresent(selText);
        const effKashida: KashidaLevel =
          targetStep > 0 && useSmartKashida && hasArabic
            ? kashidaLevel !== 'none'
              ? kashidaLevel
              : 'auto'
            : 'none';

        const walker = document.createTreeWalker(snappedRange.commonAncestorContainer, NodeFilter.SHOW_TEXT, null);
        const nodes: Text[] = [];
        let curr: Node | null;
        while ((curr = walker.nextNode())) {
          if (curr.nodeValue && snappedRange.intersectsNode(curr)) {
            nodes.push(curr as Text);
          }
        }

        const createdSpans: HTMLElement[] = [];
        const sContainer = snappedRange.startContainer;
        const sOffset = snappedRange.startOffset;
        const eContainer = snappedRange.endContainer;
        const eOffset = snappedRange.endOffset;

        nodes.forEach((tn) => {
          const val = tn.nodeValue || '';
          const from = tn === sContainer ? sOffset : 0;
          const to = tn === eContainer ? eOffset : val.length;
          if (to <= from) return;
          let targetNode = tn;
          if (to < targetNode.length) targetNode.splitText(to);
          if (from > 0) targetNode = targetNode.splitText(from);

          if (effKashida !== 'none' && targetNode.nodeValue) {
            targetNode.nodeValue = applyArabicKashidaToText(targetNode.nodeValue, effKashida);
          } else if (targetStep < 0 && targetNode.nodeValue) {
            targetNode.nodeValue = targetNode.nodeValue.replace(/\u0640+/g, '');
          }

          const parent = targetNode.parentElement;
          if (
            parent &&
            parent.tagName === 'SPAN' &&
            parent.childNodes.length === 1 &&
            parent.getAttribute('data-line-fit-span') === 'true'
          ) {
            parent.style.wordSpacing = `${wordSpacingPx}px`;
            if (hasArabic) parent.style.letterSpacing = '0px';
            createdSpans.push(parent);
          } else {
            const span = document.createElement('span');
            span.setAttribute('data-line-fit-span', 'true');
            span.style.wordSpacing = `${wordSpacingPx}px`;
            if (hasArabic) span.style.letterSpacing = '0px';
            targetNode.parentNode?.insertBefore(span, targetNode);
            span.appendChild(targetNode);
            createdSpans.push(span);
          }
        });

        startBlock.setAttribute('data-line-fit', 'fit_stretch_shrink');
        startBlock.setAttribute('data-line-fit-mode', 'fit_stretch_shrink');
        startBlock.setAttribute('data-line-fit-step', String(targetStep));

        if (createdSpans.length > 0) {
          const sel = window.getSelection();
          if (sel) {
            try {
              const r = document.createRange();
              r.setStartBefore(createdSpans[0]);
              r.setEndAfter(createdSpans[createdSpans.length - 1]);
              sel.removeAllRanges();
              sel.addRange(r);
            } catch {}
          }
        }

        editors[0].dispatchEvent(new Event('input', { bubbles: true }));
        return {
          applied: createdSpans.length > 0,
          updatedBlocks: 1,
          stepLevel: targetStep,
          effectiveMode: 'fit_stretch_shrink',
          wordSpacingPx,
          kashidaApplied: effKashida,
          message:
            targetStep < 0
              ? `تم ضغط تباعد الكلمات المحددة (${wordSpacingPx}px) ✓`
              : `تم تمديد احتواء الكلمات المحددة (${wordSpacingPx}px) ✓`,
        };
      }
    }
  }

  const targetBlocks = resolveLineFitTargetBlocks(scope, snappedRange);
  if (targetBlocks.length === 0) {
    return {
      applied: false,
      updatedBlocks: 0,
      stepLevel: 0,
      effectiveMode: mode,
      wordSpacingPx: 0,
      kashidaApplied: 'none',
      message: 'لا توجد فقرة نشطة لتطبيق الاحتواء عليها',
    };
  }

  let updatedBlocks = 0;
  let lastWordSpacingPx = 0;
  let lastStepLevel = 0;
  let lastKashidaApplied: KashidaLevel = 'none';

  targetBlocks.forEach((block) => {
    if (block.getAttribute('data-protected') === 'true') return;

    const blockDir = (block.getAttribute('dir') || block.style.direction || 'rtl').toLowerCase();
    const isRtl = blockDir !== 'ltr';
    const hasArabic = isArabicTextPresent(block.textContent || '');
    const currentStep = parseFloat(block.getAttribute('data-line-fit-step') || '0') || 0;

    if (mode === 'reflow_pull') {
      cleanupExtraWhitespaceInsideBlock(block);
      const metrics = measureElementLineFitMetrics(block, printableWidthPx);

      const targetStep =
        stepLevel !== undefined
          ? clampNumber(stepLevel, -6, 6)
          : stepDelta !== undefined
          ? clampNumber(currentStep + stepDelta, -6, 6)
          : preset === 'tight'
          ? -2
          : -1;

      if (targetStep <= 0) {
        removeKashidaTatweelFromElement(block);
        block.removeAttribute('data-kashida');
        block.removeAttribute('data-kashida-auto');
        block.removeAttribute('data-line-fit-kashida');
      }

      let wsPx: number;
      if (stepDelta === undefined && stepLevel === undefined && (!preset || preset === 'auto')) {
        if (metrics.isTrailingOrphan && metrics.spaceCount > 2) {
          wsPx = -Math.min(2.6, Math.max(0.85, metrics.lastLineWidthPx / Math.max(4, metrics.spaceCount * 0.85)));
        } else {
          wsPx = -0.85;
        }
      } else {
        wsPx = clampNumber(targetStep * 0.45, -3.0, 6.0);
      }
      wsPx = Math.round(wsPx * 100) / 100;

      block.style.wordSpacing = `${wsPx}px`;
      if (isRtl || hasArabic) {
        block.style.letterSpacing = '0px';
      }
      block.removeAttribute('data-line-fit-full');
      block.setAttribute('data-line-fit', 'reflow_pull');
      block.setAttribute('data-line-fit-mode', 'reflow_pull');
      block.setAttribute('data-line-fit-step', String(targetStep));

      if (targetStep > 0 && useSmartKashida && hasArabic && !isKashidaExcludedBlock(block.textContent || '', block.tagName)) {
        const effK: KashidaLevel = kashidaLevel !== 'none' ? kashidaLevel : 'auto';
        applyAdaptiveBlockStylingAndProfile(block, effK, { preserveAlignment: true }, true);
        block.setAttribute('data-line-fit-kashida', effK);
        lastKashidaApplied = effK;
      }

      updatedBlocks += 1;
      lastWordSpacingPx = wsPx;
      lastStepLevel = targetStep;
      return;
    }

    // mode === 'fit_stretch_shrink'
    const beforeMetrics = measureElementLineFitMetrics(block, printableWidthPx);
    const targetStep =
      stepLevel !== undefined
        ? clampNumber(stepLevel, -6, 8)
        : stepDelta !== undefined
        ? clampNumber(currentStep + stepDelta, -6, 8)
        : preset === 'tight'
        ? -2
        : preset === 'full'
        ? 4
        : preset === 'balanced'
        ? 2
        : beforeMetrics.gapRatio >= 0.45
        ? 1
        : 2;

    if (targetStep < 0) {
      removeKashidaTatweelFromElement(block);
      block.removeAttribute('data-kashida');
      block.removeAttribute('data-kashida-auto');
      block.removeAttribute('data-line-fit-kashida');
      block.removeAttribute('data-line-fit-full');
      const wsPx = Math.round(clampNumber(targetStep * 0.5, -3.0, 0) * 100) / 100;
      block.style.wordSpacing = `${wsPx}px`;
      if (isRtl || hasArabic) block.style.letterSpacing = '0px';
      block.style.setProperty('text-align-last', isRtl ? 'right' : 'left');
      block.setAttribute('data-line-fit', 'fit_stretch_shrink');
      block.setAttribute('data-line-fit-mode', 'fit_stretch_shrink');
      block.setAttribute('data-line-fit-step', String(targetStep));

      updatedBlocks += 1;
      lastWordSpacingPx = wsPx;
      lastStepLevel = targetStep;
      lastKashidaApplied = 'none';
      return;
    }

    // تمدد واحتواء: 1) الكشيدة الذكية أولاً على الحروف القابلة للوصل (عند التفعيل) 2) معايرة تباعد الكلمات وضبط الحواف
    const curAlign = block.style.textAlign || window.getComputedStyle(block).textAlign || 'right';
    if (!block.hasAttribute('data-prev-align') && curAlign !== 'justify') {
      block.setAttribute('data-prev-align', curAlign);
    }

    let appliedKashida: KashidaLevel = 'none';
    if (useSmartKashida && hasArabic && !isKashidaExcludedBlock(block.textContent || '', block.tagName)) {
      appliedKashida =
        kashidaLevel !== 'none'
          ? kashidaLevel
          : targetStep >= 4
          ? 'high'
          : targetStep >= 2
          ? 'medium'
          : 'auto';
      applyAdaptiveBlockStylingAndProfile(block, appliedKashida, { forceJustify: true }, true);
      block.setAttribute('data-line-fit-kashida', appliedKashida);
    } else {
      block.style.textAlign = 'justify';
      block.setAttribute('data-align-mode', 'justify');
    }

    const afterMetrics = measureElementLineFitMetrics(block, printableWidthPx);
    const shouldFullLineJustify =
      (preset === 'full' || targetStep >= 4) &&
      afterMetrics.spaceCount >= 2 &&
      (afterMetrics.lineCount > 1 || afterMetrics.lastLineWidthPx >= afterMetrics.lineWidthPx * 0.32);

    let wsPx: number;
    if (shouldFullLineJustify) {
      if (afterMetrics.isSparseSingleLine && afterMetrics.lastLineSpaceCount >= 1) {
        wsPx = clampNumber(
          afterMetrics.remainingGapPx / Math.max(1, afterMetrics.lastLineSpaceCount),
          0.6,
          9.5
        );
      } else {
        wsPx = clampNumber(1.2 + afterMetrics.gapRatio * 3.8 + (targetStep - 3) * 0.55, 0.5, 9.5);
      }
      block.setAttribute('data-line-fit-full', 'true');
      block.style.setProperty('text-align-last', 'justify');
    } else {
      block.removeAttribute('data-line-fit-full');
      block.style.setProperty('text-align-last', isRtl ? 'right' : 'left');
      const kashidaBaseWs = parseFloat(block.style.wordSpacing || '0') || 0;
      wsPx = clampNumber(Math.max(kashidaBaseWs, afterMetrics.gapRatio * 2.0 + targetStep * 0.45), 0, 7.5);
    }
    wsPx = Math.round(wsPx * 100) / 100;

    block.style.textAlign = 'justify';
    block.style.setProperty('text-justify', hasArabic ? 'kashida' : 'inter-word');
    block.style.wordSpacing = `${wsPx}px`;
    if (isRtl || hasArabic) {
      block.style.letterSpacing = '0px';
    }
    block.style.unicodeBidi = 'isolate';
    block.setAttribute('data-align-mode', 'justify');
    block.setAttribute('data-line-fit', 'fit_stretch_shrink');
    block.setAttribute('data-line-fit-mode', 'fit_stretch_shrink');
    block.setAttribute('data-line-fit-step', String(targetStep));

    updatedBlocks += 1;
    lastWordSpacingPx = wsPx;
    lastStepLevel = targetStep;
    lastKashidaApplied = appliedKashida;
  });

  if (updatedBlocks > 0) {
    editors[0].dispatchEvent(new Event('input', { bubbles: true }));
  }

  return {
    applied: updatedBlocks > 0,
    updatedBlocks,
    stepLevel: lastStepLevel,
    effectiveMode: mode,
    wordSpacingPx: lastWordSpacingPx,
    kashidaApplied: lastKashidaApplied,
    message:
      mode === 'reflow_pull'
        ? `تم ضم وإعادة تدفق ${updatedBlocks} فقرة (${lastWordSpacingPx}px) ✓`
        : lastStepLevel < 0
        ? `تم تقليص الاحتواء لـ ${updatedBlocks} فقرة (${lastWordSpacingPx}px) ✓`
        : `تم تمديد واحتواء ${updatedBlocks} فقرة ضمن A4 (${lastWordSpacingPx}px) ✓`,
  };
}
