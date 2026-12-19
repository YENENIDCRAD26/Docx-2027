import {
  type AdaptiveKashidaMode,
  type AdaptiveKashidaProfile,
  isKashidaExcludedBlock,
  loadAdaptiveKashidaConfig,
  measureElementLastLineGapRatio,
  resolveAdaptiveKashidaProfile,
} from './paperDimensions';

export type WordAlignmentType = 'right' | 'center' | 'left' | 'justify';
export type KashidaLevel = 'none' | 'low' | 'medium' | 'high';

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
  const insertsWanted = insertsOverride ?? (level === 'low' ? 1 : level === 'medium' ? 2 : 3);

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
  const stride = adaptiveProfile?.stride ?? (level === 'low' ? 3 : level === 'medium' ? 2 : 1);
  const insertsWanted = adaptiveProfile?.insertsPerWord ?? (level === 'low' ? 1 : level === 'medium' ? 1 : 2);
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

function applyAdaptiveBlockStylingAndProfile(
  block: HTMLElement,
  level: KashidaLevel,
  options: KashidaApplyOptions = {},
  applyTextTransform: boolean = true
): AdaptiveKashidaProfile | null {
  if (!block || block.getAttribute('data-protected') === 'true') return null;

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
    if (applyTextTransform) {
      removeKashidaTatweelFromElement(block);
    }
    return null;
  }

  // تنظيف أي سلاسل تطويل مكررة مسبقاً قبل القياس وإعادة الحساب
  if (applyTextTransform || block.getAttribute('data-kashida-auto') === 'true') {
    removeKashidaTatweelFromElement(block);
  }

  // عزل حدود الفقرة لمنع دمج الأسطر أو التداخل
  block.style.display = 'block';
  block.style.clear = 'both';
  block.style.unicodeBidi = 'isolate';
  block.setAttribute('data-kashida-isolated', 'true');

  const curAlign = block.style.textAlign || window.getComputedStyle(block).textAlign || 'right';
  const keepCenter = Boolean(options.preserveAlignment && curAlign === 'center' && !options.forceJustify);
  if (!keepCenter) {
    if (!block.hasAttribute('data-prev-align') && curAlign !== 'justify') {
      block.setAttribute('data-prev-align', curAlign);
    }
    block.style.textAlign = 'justify';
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
    block.style.setProperty('text-justify', 'kashida');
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
        rawLevel === 'low' || rawLevel === 'medium' || rawLevel === 'high' ? rawLevel : 'medium';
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
export function applyWordParagraphAlignment(
  alignment: WordAlignmentType,
  options: AlignmentOptions = {}
): void {
  const applyAlignmentToBlock = (block: HTMLElement) => {
    if (block.getAttribute('data-protected') === 'true') return;
    block.style.textAlign = alignment;
    const isListBlock = block.tagName === 'LI' || block.tagName === 'OL' || block.tagName === 'UL';
    if (isListBlock) {
      const listAncestor = block.closest('ol, ul') as HTMLElement | null;
      const listDir = (listAncestor?.getAttribute('data-explicit-dir') || listAncestor?.getAttribute('dir') || block.getAttribute('dir') || 'rtl').toLowerCase() === 'ltr' ? 'ltr' : 'rtl';
      block.setAttribute('dir', listDir);
      block.style.direction = listDir;
      block.setAttribute('data-align-mode', alignment);
    } else {
      const existingDir = (block.getAttribute('dir') || block.style.direction || 'rtl').toLowerCase() === 'ltr' ? 'ltr' : 'rtl';
      block.style.direction = existingDir;
      block.setAttribute('data-align-mode', alignment);
    }
    applyKashidaStyles(block, alignment, options.kashidaLevel || 'none');
  };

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
      blocks.forEach(applyAlignmentToBlock);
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
    p.style.textAlign = alignment;
    p.style.margin = '0 0 8px 0';
    applyKashidaStyles(p, alignment, options.kashidaLevel || 'none');

    if (range.collapsed) {
      p.innerHTML = '<br>';
      editorContainer.appendChild(p);
      setCursorToStartOfElement(p);
    } else {
      const contents = range.extractContents();
      p.appendChild(contents);
      range.insertNode(p);
    }
    editorContainer.dispatchEvent(new Event('input', { bubbles: true }));
    return;
  }

  // تطبيق المحاذاة والاتجاه والكشيدة على كل فقرة محددة
  targetBlocks.forEach((block) => {
    // منع تعديل أي عنصر خارجي أو عنصر محمي بـ data-protected="true"
    if (block.getAttribute('data-protected') === 'true') return;

    block.style.textAlign = alignment;

    // الحفاظ على اتجاه النص والترقيم (RTL) حتى مع تغيير المحاذاة الأفقية لليسار أو التوسيط
    const isListBlock = block.tagName === 'LI' || block.tagName === 'OL' || block.tagName === 'UL';
    if (isListBlock) {
      const listAncestor = block.closest('ol, ul') as HTMLElement | null;
      const listDir = (listAncestor?.getAttribute('data-explicit-dir') || listAncestor?.getAttribute('dir') || block.getAttribute('dir') || 'rtl').toLowerCase() === 'ltr' ? 'ltr' : 'rtl';
      block.setAttribute('dir', listDir);
      block.style.direction = listDir;
    } else {
      const existingDir = (block.getAttribute('dir') || block.style.direction || 'rtl').toLowerCase() === 'ltr' ? 'ltr' : 'rtl';
      block.style.direction = existingDir;
    }
    block.setAttribute('data-align-mode', alignment);

    // تطبيق إعدادات الكشيدة العربية عند اختيار الضبط (Justify)
    applyKashidaStyles(block, alignment, options.kashidaLevel || 'none');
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

  const rawAlign = block.style.textAlign || window.getComputedStyle(block).textAlign;
  let alignment: WordAlignmentType = 'right';
  if (rawAlign === 'center') alignment = 'center';
  else if (rawAlign === 'left') alignment = 'left';
  else if (rawAlign === 'justify') alignment = 'justify';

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
  const hadAutoKashida = block.getAttribute('data-kashida-auto') === 'true';

  if (alignment !== 'justify' || kashidaLevel === 'none' || isKashidaExcludedBlock(block.textContent || '', block.tagName)) {
    block.style.setProperty('text-justify', 'auto');
    if (hadAutoKashida) {
      block.style.wordSpacing = '';
      block.style.letterSpacing = '';
      removeKashidaTatweelFromElement(block);
    }
    block.removeAttribute('data-kashida');
    block.removeAttribute('data-kashida-auto');
    block.removeAttribute('data-kashida-mode');
    block.removeAttribute('data-kashida-gap-ratio');
    return;
  }

  removeKashidaTatweelFromElement(block);
  block.style.display = 'block';
  block.style.clear = 'both';
  block.style.unicodeBidi = 'isolate';
  block.setAttribute('data-kashida-isolated', 'true');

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
  block.style.setProperty('text-justify', 'kashida');
  block.style.setProperty('text-align-last', block.style.direction === 'ltr' ? 'left' : 'right');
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
