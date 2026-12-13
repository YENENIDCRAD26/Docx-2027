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
const ARABIC_WORD_SEGMENT_RE = /[\u0621-\u065F\u0670\u0640]+/g;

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

function stretchArabicWord(rawWord: string, level: KashidaLevel): string {
  const cleanWord = rawWord.replace(/\u0640/g, '');
  if (level === 'none' || cleanWord.length < 2) return cleanWord;

  const clusters = splitWordClusters(cleanWord);
  if (clusters.length < 2) return cleanWord;

  const validSlots: number[] = [];
  for (let i = 0; i < clusters.length - 1; i++) {
    const cur = clusters[i].base;
    const next = clusters[i + 1].base;
    if (!JOINING_ARABIC_LETTERS.has(cur)) continue;
    if (!ARABIC_LETTER_RE.test(next)) continue;
    // حماية لام الألف (لا، لأ، لإ، لآ) من الانفصال
    if (cur === 'ل' && NON_JOIN_AFTER_LAM.has(next)) continue;
    validSlots.push(i);
  }

  if (validSlots.length === 0) return cleanWord;

  // اختيار أفضل موضع أو موضعين للوصل حسب مستوى الكشيدة
  const tatweelAtSlot = new Map<number, number>();
  const primarySlot = validSlots[validSlots.length - 1];

  if (level === 'low') {
    tatweelAtSlot.set(primarySlot, 1);
  } else if (level === 'medium') {
    tatweelAtSlot.set(primarySlot, 2);
    if (validSlots.length >= 3) {
      tatweelAtSlot.set(validSlots[0], 1);
    }
  } else if (level === 'high') {
    tatweelAtSlot.set(primarySlot, 4);
    if (validSlots.length >= 2) {
      const secondarySlot = validSlots[0];
      if (secondarySlot !== primarySlot) {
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
 * تحويل نص عربي بإدراج أو تعديل أو إزالة رموز التطويل (\u0640) وفق مستوى الكشيدة المحدد
 */
export function applyArabicKashidaToText(
  text: string,
  level: KashidaLevel
): string {
  if (!text) return text;
  if (level === 'none') {
    return text.replace(/\u0640/g, '');
  }
  return text.replace(ARABIC_WORD_SEGMENT_RE, (segment) =>
    stretchArabicWord(segment, level)
  );
}

/**
 * تطبيق أو تعديل أو إزالة الكشيدة العربية (\u0640) على النص المحدد أو الفقرة الحالية
 * مع الحفاظ على التنسيقات الأساسية وموضع التحديد وسجل التراجع.
 */
export function applyArabicKashida(
  level: KashidaLevel,
  options: KashidaApplyOptions = {}
): boolean {
  const updateBlockMetadata = (block: HTMLElement | null) => {
    if (!block || block.getAttribute('data-protected') === 'true') return;
    if (options.forceJustify && level !== 'none') {
      block.style.textAlign = 'justify';
      if (block.style.direction !== 'ltr') {
        block.style.direction = 'rtl';
      }
      block.setAttribute('data-align-mode', 'justify');
    }

    if (level === 'none') {
      (block.style as any).textJustify = 'auto';
      block.style.wordSpacing = 'normal';
      block.removeAttribute('data-kashida');
      block.removeAttribute('data-kashida-auto');
    } else {
      block.setAttribute('data-kashida', level);
      block.setAttribute('data-kashida-auto', 'true');
      const curAlign = block.style.textAlign || window.getComputedStyle(block).textAlign;
      if (curAlign === 'justify' || options.forceJustify) {
        (block.style as any).textJustify = 'kashida';
        block.style.wordSpacing =
          level === 'low' ? '1px' : level === 'medium' ? '2.5px' : '4px';
      }
    }
  };

  const allSelectedEditors = Array.from(
    document.querySelectorAll<HTMLElement>('[data-doc-editor="true"][data-all-selected="true"]')
  );
  if (allSelectedEditors.length > 0) {
    allSelectedEditors.forEach((ed) => {
      const blocks = Array.from(
        ed.querySelectorAll<HTMLElement>('p, div, h1, h2, h3, h4, h5, h6, li, blockquote, td, th')
      ).filter((blk) => !blk.hasAttribute('data-doc-editor') && blk.closest('[data-doc-editor="true"]') === ed);
      if (blocks.length === 0) {
        applyKashidaLevelToElement(ed, level);
      } else {
        blocks.forEach((blk) => {
          if (blk.getAttribute('data-protected') === 'true') return;
          applyKashidaLevelToElement(blk, level);
          updateBlockMetadata(blk);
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

  // الحالة 1: وجود نص مظلّل محدد (!range.collapsed) — تعديل النص المحدد فقط مع إبقاء التحديد حياً
  if (!range.collapsed) {
    const startContainer = range.startContainer;
    const endContainer = range.endContainer;
    const startOffset = range.startOffset;
    const endOffset = range.endOffset;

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

      const before = raw.slice(0, sliceStart);
      const selected = raw.slice(sliceStart, sliceEnd);
      const after = raw.slice(sliceEnd);

      const transformed = applyArabicKashidaToText(selected, level);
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

    const blocks = getTargetBlocksInEditor(range, editorContainer);
    blocks.forEach((blk) => updateBlockMetadata(blk));

    editorContainer.dispatchEvent(new Event('input', { bubbles: true }));
    return true;
  }

  // الحالة 2: مؤشر الكتابة داخل فقرة (collapsed) — تطبيق الكشيدة على الفقرة النشطة مع حفظ موضع المؤشر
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
    if (block.getAttribute('data-protected') === 'true') return;
    applyKashidaLevelToElement(block, level);
    updateBlockMetadata(block);
  });

  if (activeBlock) {
    restoreLogicalCaretOffset(activeBlock, logicalOffsetInBlock);
  }

  editorContainer.dispatchEvent(new Event('input', { bubbles: true }));
  return true;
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
      ).filter((blk) => !blk.hasAttribute('data-doc-editor') && blk.closest('[data-doc-editor="true"]') === ed);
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

  return { alignment, kashidaLevel };
}

/**
 * تطبيق أو إزالة خصائص الكشيدة العربية (Kashida / Tatweel Justification)
 */
function applyKashidaStyles(
  block: HTMLElement,
  alignment: WordAlignmentType,
  kashidaLevel: KashidaLevel
): void {
  const hadAutoKashida = block.getAttribute('data-kashida-auto') === 'true';

  if (alignment !== 'justify' || kashidaLevel === 'none') {
    (block.style as any).textJustify = 'auto';
    block.style.letterSpacing = 'normal';
    block.style.wordSpacing = 'normal';
    block.removeAttribute('data-kashida');
    block.removeAttribute('data-kashida-auto');
    if (hadAutoKashida) {
      removeKashidaTatweelFromElement(block);
    }
    return;
  }

  block.setAttribute('data-kashida', kashidaLevel);
  block.setAttribute('data-kashida-auto', 'true');
  (block.style as any).textJustify = 'kashida';

  if (kashidaLevel === 'low') {
    block.style.wordSpacing = '1px';
    applyKashidaLevelToElement(block, 'low');
  } else if (kashidaLevel === 'medium') {
    block.style.wordSpacing = '2.5px';
    applyKashidaLevelToElement(block, 'medium');
  } else if (kashidaLevel === 'high') {
    block.style.wordSpacing = '5px';
    applyKashidaLevelToElement(block, 'high');
  }
}

/**
 * تحديد جميع الفقرات (P, DIV, H1-H6, LI, TD, TH) الواقعة داخل نطاق التحديد ضمن المحرر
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
      if (insideRange && blk.closest('[data-doc-editor="true"]') === editorContainer) {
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
      if (blockTags.has(el.tagName) && !el.hasAttribute('data-doc-editor')) {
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

function applyKashidaLevelToElement(el: HTMLElement, level: KashidaLevel) {
  const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, null);
  let node: Node | null;
  while ((node = walk.nextNode())) {
    const parentEl = node.parentElement;
    if (parentEl && parentEl.closest('[data-protected="true"]')) continue;
    if (node.nodeValue) {
      node.nodeValue = applyArabicKashidaToText(node.nodeValue, level);
    }
  }
}

function removeKashidaTatweelFromElement(el: HTMLElement) {
  const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, null);
  let node: Node | null;
  while ((node = walk.nextNode())) {
    if (node.nodeValue && node.nodeValue.includes('ـ')) {
      node.nodeValue = node.nodeValue.replace(/ـ/g, '');
    }
  }
}
