/**
 * Shared HTML normalization & flow-container unwrapping utilities for WordEditor,
 * UniversalImporter, fileHandlers, and paperDimensions pagination.
 */

const FLOW_WRAPPER_CLASSES = [
  'court-memo-document',
  'pdf-content',
  'docx-content',
  'html-imported-content',
];

const BLOCK_CHILD_TAGS = new Set([
  'P',
  'H1',
  'H2',
  'H3',
  'H4',
  'H5',
  'H6',
  'UL',
  'OL',
  'TABLE',
  'BLOCKQUOTE',
  'PRE',
  'HR',
  'DIV',
  'SECTION',
  'ARTICLE',
]);

export function isFlowWrapperClass(el: Element | null | undefined): boolean {
  if (!el || el.nodeType !== 1) return false;
  for (const cls of FLOW_WRAPPER_CLASSES) {
    if (el.classList.contains(cls)) return true;
  }
  return false;
}

export function isProtectedBlockContainer(el: HTMLElement): boolean {
  if (!el) return true;
  if (
    el.hasAttribute('data-manual') ||
    el.hasAttribute('data-page-break') ||
    el.hasAttribute('data-newspaper-columns') ||
    el.hasAttribute('data-studio-callout') ||
    el.hasAttribute('data-word-image-wrapper') ||
    el.hasAttribute('data-editor-shape') ||
    el.hasAttribute('data-word-shape') ||
    el.classList.contains('word-image-wrapper') ||
    el.classList.contains('word-shape-wrapper') ||
    el.classList.contains('word-shape-visual') ||
    el.classList.contains('word-shape-text') ||
    el.classList.contains('word-page-break') ||
    el.classList.contains('page-break')
  ) {
    return true;
  }
  const styleAttr = (el.getAttribute('style') || '').toLowerCase();
  if (/display\s*:\s*(?:flex|grid|inline-flex|inline-grid)/i.test(styleAttr)) {
    return true;
  }
  const hasVisibleBorder = /border(?:-top|-bottom|-left|-right)?\s*:\s*(?!none\b|0(?:px|pt|cm|em)?\b)/i.test(styleAttr);
  const hasVisibleBg =
    /background(?:-color)?\s*:\s*(?!transparent\b|inherit\b|initial\b|none\b|#fff(?:fff)?\b|rgb\(\s*255\s*,\s*255\s*,\s*255\s*\)|rgba\(\s*[^,]+,\s*[^,]+,\s*[^,]+,\s*0(?:\.0+)?\s*\))/i.test(
      styleAttr
    );
  return hasVisibleBorder || hasVisibleBg;
}

/**
 * Unwraps outer wrapper elements inside a page editor container (e.g., .court-memo-document,
 * .pdf-content, .docx-content, .html-imported-content, or a single structural <div> holding blocks)
 * so caret logic, line editing, and cross-page reflow operate on real blocks rather than 1 opaque wrapper.
 */
export function unwrapPageFlowContainer(container: HTMLElement): HTMLElement {
  let root: HTMLElement = container;
  for (let depth = 0; depth < 3; depth++) {
    if (root.children.length !== 1) break;
    const onlyChild = root.firstElementChild as HTMLElement | null;
    if (!onlyChild || onlyChild.tagName !== 'DIV') break;
    if (isFlowWrapperClass(onlyChild)) {
      root = onlyChild;
      continue;
    }
    if (!isProtectedBlockContainer(onlyChild)) {
      const hasBlockChildren = Array.from(onlyChild.children).some((ch) =>
        BLOCK_CHILD_TAGS.has(ch.tagName)
      );
      if (hasBlockChildren) {
        root = onlyChild;
        continue;
      }
    }
    break;
  }
  return root;
}

export const UNICODE_BIDI_OVERRIDE_REGEX = /[\u200E\u200F\u202A\u202B\u202C\u202D\u202E\u2066\u2067\u2068\u2069\u200B\u2060\u180E\uFEFF\u00AD]/g;

export const ARABIC_SCRIPT_REGEX = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;

export function cleanInvisibleTextChars(str: string): string {
  if (!str) return '';
  return str
    .normalize('NFC')
    .replace(UNICODE_BIDI_OVERRIDE_REGEX, '')
    .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, ' ')
    // Protect connected Arabic prefixes (الـ, فـ, بـ, كـ, لـ, وـ) from being broken by invisible disjoiners
    .replace(/(^|[\s\(\[\{«"'])([ووبفكل])\u200C(?=[\u0600-\u06FF])/g, '$1$2')
    .replace(/(^|[\s\(\[\{«"'])ال\u200C(?=[\u0600-\u06FF])/g, '$1ال')
    // Keep clean connected dates and phone numbers
    .replace(/([0-9\u0660-\u0669])\s*([/\-])\s*(?=[0-9\u0660-\u0669])/g, '$1$2')
    .normalize('NFC');
}

export function inferExplicitDir(text: string | null | undefined, existingDir?: string | null): 'rtl' | 'ltr' {
  const sample = (text || '').trim();
  // If the text contains any Arabic characters, it MUST be RTL to prevent inverted numbers and scrambled words
  if (ARABIC_SCRIPT_REGEX.test(sample)) return 'rtl';
  if (/[A-Za-z]/.test(sample)) return 'ltr';
  if (existingDir === 'rtl' || existingDir === 'ltr') return existingDir;
  return 'rtl';
}

/**
 * Normalizes <ol>, <ul>, and <li> direction, padding, margins, and alignment inside an editor
 * or document container so paragraph numbers and bullets remain anchored on the right in RTL mode.
 */
export function normalizeEditorListsDirection(
  root: HTMLElement | null | undefined,
  defaultDir: 'rtl' | 'ltr' = 'rtl',
  options?: { forceDir?: boolean; targetElement?: HTMLElement | null }
): void {
  if (!root || typeof root.querySelectorAll !== 'function') return;
  const fallbackDir: 'rtl' | 'ltr' = defaultDir === 'ltr' ? 'ltr' : 'rtl';
  const forceDir = Boolean(options?.forceDir);

  const normalizeSingleList = (listEl: HTMLElement) => {
    const explicitAttr = (listEl.getAttribute('data-explicit-dir') || '').toLowerCase();
    const listDir: 'rtl' | 'ltr' = forceDir
      ? fallbackDir
      : explicitAttr === 'ltr'
      ? 'ltr'
      : explicitAttr === 'rtl'
      ? 'rtl'
      : fallbackDir;

    listEl.setAttribute('dir', listDir);
    listEl.style.direction = listDir;
    listEl.style.unicodeBidi = 'isolate';
    listEl.style.listStylePosition = 'outside';
    listEl.style.marginLeft = '0';
    listEl.style.marginRight = '0';

    const minPad = listEl.hasAttribute('data-bullet-char') ? 28 : 24;
    if (listDir === 'rtl') {
      const existingRight = parseFloat(listEl.style.paddingRight || '0') || 0;
      listEl.style.paddingRight = existingRight >= minPad ? `${existingRight}px` : `${minPad}px`;
      listEl.style.paddingLeft = '0';
      (listEl.style as any).paddingInlineStart = '';
      (listEl.style as any).paddingInlineEnd = '';
      if (!listEl.style.textAlign || (listEl.style.textAlign === 'left' && listEl.getAttribute('data-align-mode') !== 'left')) {
        listEl.style.textAlign = 'right';
      }
    } else {
      const existingLeft = parseFloat(listEl.style.paddingLeft || '0') || 0;
      listEl.style.paddingLeft = existingLeft >= minPad ? `${existingLeft}px` : `${minPad}px`;
      listEl.style.paddingRight = '0';
      (listEl.style as any).paddingInlineStart = '';
      (listEl.style as any).paddingInlineEnd = '';
      if (!listEl.style.textAlign || (listEl.style.textAlign === 'right' && listEl.getAttribute('data-align-mode') !== 'right')) {
        listEl.style.textAlign = 'left';
      }
    }

    Array.from(listEl.children).forEach((child) => {
      if (child.tagName === 'LI') {
        const li = child as HTMLElement;
        li.setAttribute('dir', listDir);
        li.style.direction = listDir;
        li.style.unicodeBidi = 'isolate';
        li.style.listStylePosition = 'outside';
        if (listDir === 'rtl') {
          li.style.paddingLeft = '0';
          li.style.marginLeft = '0';
          if (!li.style.textAlign || (li.style.textAlign === 'left' && li.getAttribute('data-align-mode') !== 'left')) {
            li.style.textAlign = 'right';
          }
        } else {
          li.style.paddingRight = '0';
          li.style.marginRight = '0';
          if (!li.style.textAlign || (li.style.textAlign === 'right' && li.getAttribute('data-align-mode') !== 'right')) {
            li.style.textAlign = 'left';
          }
        }
      }
    });
  };

  const target = options?.targetElement;
  if (target) {
    const closestList = target.closest('ol, ul') as HTMLElement | null;
    if (closestList && (root === closestList || root.contains(closestList))) {
      normalizeSingleList(closestList);
    }
  }

  root.querySelectorAll<HTMLElement>('ol, ul').forEach(normalizeSingleList);
}

function clampSafeIndentCm(rawVal: string | undefined): string {
  if (!rawVal) return '';
  const trimmed = rawVal.trim().toLowerCase();
  if (!trimmed || trimmed === '0' || trimmed === 'auto') return '';
  const match = trimmed.match(/^(-?[\d.]+)\s*(cm|mm|pt|px|in|em)?$/);
  if (!match) return '';
  const num = Number(match[1]);
  if (!Number.isFinite(num) || num <= 0) return '';
  const unit = match[2] || 'px';
  let cm = 0;
  if (unit === 'cm') cm = num;
  else if (unit === 'mm') cm = num / 10;
  else if (unit === 'pt') cm = (num * 2.54) / 72;
  else if (unit === 'in') cm = num * 2.54;
  else if (unit === 'em') cm = num * 0.42;
  else cm = (num * 2.54) / 96;

  if (cm < 0.08) return '';
  return `${Math.round(Math.min(3.2, cm) * 100) / 100}cm`;
}

function createCleanImportedParagraph(dir: string = 'rtl', textAlign?: string): HTMLParagraphElement {
  const p = document.createElement('p');
  p.setAttribute('dir', dir === 'ltr' ? 'ltr' : 'rtl');
  if (textAlign) {
    p.style.textAlign = textAlign;
  }
  return p;
}

const SOFT_BREAK_KEEP_NEXT_REGEX =
  /^(?:\d{1,2}[\.\-\)](?:\s|$)|[\u0660-\u0669]{1,2}[\.\-\)](?:\s|$)|[\u2022\u25CF\u25CB\u25AA\u25AB\u2756\u25C4\u2713\-\*•○]|(?:أولاً|ثانياً|ثالثاً|رابعاً|خامساً|سادساً|سابعاً|ثامناً|تاسعاً|عاشراً|المادة|البند|الموضوع|الخلاصة|الطلبات|التاريخ|المرجع)\s*[:\-]?)/i;

/**
 * Normalizes imported Word/PDF/TXT/HTML document markup into clean, uniform, directly editable
 * paragraph/heading/list/table blocks compatible with unified A4 pagination and reverse reflow.
 */
export function normalizeImportedWordHtml(rawHtml: string): string {
  if (!rawHtml || !rawHtml.trim()) {
    return '<p dir="rtl"><br></p>';
  }

  // Reject raw zip / binary PK headers or raw [Content_Types].xml leaked from binary streams
  if (
    /^(?:PK\x03\x04|PK\x05\x06|\x50\x4B\x03\x04|\x50\x4B\x05\x06)/.test(rawHtml) ||
    (/\[Content_Types\]\.xml/i.test(rawHtml) && !/<(?:html|p|div|table)\b/i.test(rawHtml))
  ) {
    return '<p dir="rtl"><br></p>';
  }

  const sanitizedRaw = rawHtml
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<o:p>\s*<\/o:p>/gi, '')
    .replace(/<\/?o:p>/gi, '');

  if (typeof document === 'undefined' || typeof DOMParser === 'undefined') {
    return cleanInvisibleTextChars(sanitizedRaw);
  }

  try {
    const parser = new DOMParser();
    const doc = parser.parseFromString(sanitizedRaw, 'text/html');
    const host = doc.body;
    if (!host) return '<p dir="rtl"><br></p>';

    // 1. Remove dangerous or non-document elements
    host
      .querySelectorAll('script, style, meta, link, title, xml, head, noscript, iframe, object, embed, button, input, select, textarea')
      .forEach((n) => n.remove());

    // 2. Remove artificial auto page-breaks generated during raw PDF/Word parsing so A4 pagination flows naturally
    host
      .querySelectorAll<HTMLElement>(
        '[data-page-break="auto"], .word-page-break:not([data-manual="true"]), .page-break:not([data-manual="true"])'
      )
      .forEach((brk) => {
        if (!brk.hasAttribute('data-manual') && brk.getAttribute('data-page-break') !== 'manual') {
          brk.remove();
        }
      });

    // 3. Convert deprecated <font> tags to clean <span>
    host.querySelectorAll('font').forEach((fontEl) => {
      const span = doc.createElement('span');
      const face = fontEl.getAttribute('face');
      const color = fontEl.getAttribute('color');
      if (face) span.style.fontFamily = face;
      if (color && !/^#?f{3,6}$/i.test(color.trim())) span.style.color = color;
      while (fontEl.firstChild) span.appendChild(fontEl.firstChild);
      fontEl.parentNode?.replaceChild(span, fontEl);
    });

    // 4. Strip locked editing attributes, fixed pixel widths, negative margins & conflicting inline box/line styles
    host.querySelectorAll<HTMLElement>('*').forEach((el) => {
      const isManualBreak = el.hasAttribute('data-manual') || el.getAttribute('data-page-break') === 'manual';
      const isImageWrapper = el.hasAttribute('data-word-image-wrapper') || el.classList.contains('word-image-wrapper');
      const isShapeEl = Boolean(
        el.hasAttribute('data-editor-shape') ||
        el.hasAttribute('data-word-shape') ||
        el.closest('[data-editor-shape="true"], [data-word-shape="true"], .word-shape-wrapper')
      );
      const tag = el.tagName.toLowerCase();

      Array.from(el.attributes).forEach((attr) => {
        if (attr.name.toLowerCase().startsWith('on')) {
          el.removeAttribute(attr.name);
        }
      });

      if (isShapeEl) {
        return;
      }

      if (!isManualBreak && !isImageWrapper) {
        el.removeAttribute('contenteditable');
      }
      if (tag !== 'img') {
        el.removeAttribute('width');
        el.removeAttribute('height');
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
      el.removeAttribute('data-doc-editor');
      el.removeAttribute('data-word-target');
      el.classList.remove('page-container', 'word-page-editor', 'spellcheck-error');

      if (tag === 'img') {
        el.setAttribute('loading', 'lazy');
        el.setAttribute('decoding', 'async');
      }

      if (el.style && !isManualBreak) {
        el.style.minHeight = '';
        el.style.maxHeight = '';
        el.style.userSelect = '';
        (el.style as any).webkitUserSelect = '';
        (el.style as any).webkitUserModify = '';
        el.style.pointerEvents = '';
        el.style.touchAction = '';
        el.style.resize = '';
        const hasCustomSpacingAttr = el.hasAttribute('data-custom-spacing');
        if (!hasCustomSpacingAttr) {
          if (
            el.style.letterSpacing !== '0px' &&
            el.style.getPropertyPriority('letter-spacing') !== 'important'
          ) {
            el.style.letterSpacing = '';
          }
          if (el.style.getPropertyPriority('word-spacing') !== 'important') {
            el.style.wordSpacing = '';
          }
        }
        if (tag !== 'img') {
          el.style.clip = '';
          el.style.clipPath = '';
        }

        const isNewspaperCols = el.hasAttribute('data-newspaper-columns');
        if (tag !== 'img' && tag !== 'table' && tag !== 'td' && tag !== 'th' && tag !== 'tr' && !isNewspaperCols) {
          el.style.height = '';
          el.style.width = '';
          el.style.minWidth = '';
          el.style.maxWidth = '';
          if (!hasCustomSpacingAttr && el.style.getPropertyPriority('line-height') !== 'important') {
            el.style.lineHeight = '';
          }
          el.style.float = '';
        }
        if (isNewspaperCols) {
          const parsedCol = parseInt(el.getAttribute('data-newspaper-columns') || el.style.columnCount || '2', 10);
          const colCount = parsedCol === 3 ? 3 : 2;
          const colDir: 'rtl' | 'ltr' =
            (el.getAttribute('dir') || el.style.direction || '').toLowerCase() === 'ltr' &&
            !ARABIC_SCRIPT_REGEX.test(el.textContent || '')
              ? 'ltr'
              : 'rtl';
          el.setAttribute('data-newspaper-columns', String(colCount));
          el.setAttribute('dir', colDir);
          el.style.direction = colDir;
          el.style.textAlign = colDir === 'ltr' ? 'left' : 'right';
          el.style.columnCount = String(colCount);
          if (!el.style.columnGap) el.style.columnGap = '24px';
          if (!el.style.columnRule) el.style.columnRule = '1px solid #cbd5e1';
          el.style.width = '100%';
          el.style.boxSizing = 'border-box';
          el.style.height = '';
          el.style.lineHeight = '';
          el.style.float = '';
        }

        if (tag === 'table') {
          el.style.width = '100%';
          el.style.minWidth = '';
          el.style.maxWidth = '100%';
          el.style.marginLeft = '';
          el.style.marginRight = '';
          el.style.borderCollapse = 'collapse';
        } else if (tag === 'td' || tag === 'th' || tag === 'tr' || tag === 'col' || tag === 'colgroup') {
          el.style.minWidth = '';
          el.style.maxWidth = '';
          const cellWidth = (el.style.width || '').trim();
          if (cellWidth && (!cellWidth.endsWith('%') || parseFloat(cellWidth) > 100)) {
            el.style.width = '';
          }
          el.style.marginLeft = '';
          el.style.marginRight = '';
          el.style.marginTop = '';
          el.style.marginBottom = '';
          if (tag === 'tr' || tag === 'col' || tag === 'colgroup') {
            el.style.height = '';
          }
        }

        if (
          tag === 'p' ||
          tag === 'li' ||
          tag === 'ol' ||
          tag === 'ul' ||
          tag === 'div' ||
          tag === 'h1' ||
          tag === 'h2' ||
          tag === 'h3' ||
          tag === 'h4' ||
          tag === 'h5' ||
          tag === 'h6' ||
          tag === 'blockquote' ||
          tag === 'pre'
        ) {
          el.style.lineHeight = '';
          if (tag !== 'ol' && tag !== 'ul') {
            el.style.marginTop = '';
            el.style.marginBottom = '';
          }
          const isStudioBlock = el.hasAttribute('data-studio-callout') || el.hasAttribute('data-studio-id');
          if (!isStudioBlock) {
            el.style.paddingTop = '';
            el.style.paddingBottom = '';
            el.style.paddingLeft = '';
            el.style.paddingRight = '';
            (el.style as any).paddingInlineStart = '';
            (el.style as any).paddingInlineEnd = '';
          }
          const blkDir = inferExplicitDir(el.textContent, el.getAttribute('dir'));
          if (tag === 'li' || tag === 'ol' || tag === 'ul' || tag === 'div' || /^h[1-6]$/.test(tag)) {
            el.style.marginLeft = '';
            el.style.marginRight = '';
            el.style.textIndent = '';
          } else {
            el.style.marginRight = blkDir === 'rtl' ? clampSafeIndentCm(el.style.marginRight) : '';
            el.style.marginLeft = blkDir === 'ltr' ? clampSafeIndentCm(el.style.marginLeft) : '';
            el.style.textIndent = clampSafeIndentCm(el.style.textIndent);
          }
          if (tag !== 'div' && ['flex', 'grid', 'inline-block', 'inline-flex', 'inline-grid'].includes(el.style.display)) {
            el.style.display = '';
          }
        } else if (tag === 'span' || tag === 'strong' || tag === 'b' || tag === 'em' || tag === 'i' || tag === 'u' || tag === 'a') {
          el.style.lineHeight = '';
          el.style.margin = '';
          el.style.padding = '';
        }

        if (tag !== 'img' && tag !== 'td' && tag !== 'th' && tag !== 'mark' && !isImageWrapper && !isProtectedBlockContainer(el)) {
          el.style.background = '';
          el.style.backgroundColor = '';
        }

        const c = (el.style.color || '').replace(/\s+/g, '').toLowerCase();
        if (c === '#fff' || c === '#ffffff' || c === 'white' || c === 'rgb(255,255,255)') {
          el.style.color = '';
        }

        if (el.style.overflow === 'hidden' || el.style.overflowY === 'hidden' || el.style.overflowX === 'hidden') {
          el.style.overflow = '';
          el.style.overflowY = '';
          el.style.overflowX = '';
        }
        const isFreeImage = tag === 'img' && (el.getAttribute('data-free-position') === 'true' || el.hasAttribute('data-word-image'));
        if (!isFreeImage && !isImageWrapper) {
          if (
            el.style.position === 'fixed' ||
            el.style.position === 'absolute' ||
            el.style.position === 'sticky' ||
            el.style.position === 'relative'
          ) {
            el.style.position = '';
          }
          el.style.left = '';
          el.style.right = '';
          el.style.top = '';
          el.style.bottom = '';
        }
        el.style.whiteSpace = '';
        el.style.wordBreak = '';
        el.style.overflowWrap = '';
        (el.style as any).wordWrap = '';
        el.style.pageBreakAfter = '';
        el.style.pageBreakBefore = '';
        el.style.breakAfter = '';
        el.style.breakBefore = '';
      }
    });

    // 5. Clean invisible characters, NBSP, and raw HTML formatting newlines/multi-spaces from text nodes
    const textWalker = doc.createTreeWalker(host, NodeFilter.SHOW_TEXT, null);
    let tNode: Text | null;
    while ((tNode = textWalker.nextNode() as Text | null)) {
      if (tNode.nodeValue) {
        let cleaned = cleanInvisibleTextChars(tNode.nodeValue);
        if (!tNode.parentElement?.closest('pre')) {
          cleaned = cleaned.replace(/[\r\n\t]+/g, ' ').replace(/ {2,}/g, ' ');
        }
        tNode.nodeValue = cleaned;
      }
    }

    // 6. Unwrap outer structural/importer wrappers (.pdf-content, .docx-content, .html-imported-content, generic <div>s with block children)
    let unwrapped = true;
    let passes = 0;
    while (unwrapped && passes < 6) {
      unwrapped = false;
      passes++;
      const containers = Array.from(
        host.querySelectorAll<HTMLElement>('section, article, main, aside, header, footer, figure, form, fieldset, center, div')
      );
      for (const container of containers) {
        if (!container.parentNode) continue;
        if (isProtectedBlockContainer(container)) continue;
        const tag = container.tagName;
        const isImporterWrapper =
          container.classList.contains('pdf-content') ||
          container.classList.contains('docx-content') ||
          container.classList.contains('html-imported-content');
        const hasBlockChildren = Array.from(container.children).some((ch) =>
          ['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'TABLE', 'BLOCKQUOTE', 'PRE', 'HR', 'SECTION', 'ARTICLE'].includes(
            ch.tagName
          )
        );
        if (tag !== 'DIV' || isImporterWrapper || hasBlockChildren) {
          while (container.firstChild) {
            container.parentNode.insertBefore(container.firstChild, container);
          }
          container.remove();
          unwrapped = true;
        }
      }
    }

    // 7. Convert remaining plain leaf <div> and <pre> blocks into clean editable <p> blocks
    Array.from(host.querySelectorAll<HTMLElement>('div, pre')).forEach((blk) => {
      if (!blk.parentNode || isProtectedBlockContainer(blk)) return;
      const p = createCleanImportedParagraph(
        inferExplicitDir(blk.textContent, blk.getAttribute('dir')),
        blk.style?.textAlign || ''
      );
      if (blk.style?.fontFamily) p.style.fontFamily = blk.style.fontFamily;
      if (blk.style?.fontSize) p.style.fontSize = blk.style.fontSize;
      if (blk.style?.fontWeight) p.style.fontWeight = blk.style.fontWeight;
      if (blk.style?.fontVariationSettings) p.style.fontVariationSettings = blk.style.fontVariationSettings;
      if (blk.style?.webkitTextStroke) p.style.webkitTextStroke = blk.style.webkitTextStroke;
      if (blk.style?.paintOrder) p.style.paintOrder = blk.style.paintOrder;
      const fwAttr = blk.getAttribute('data-font-weight');
      if (fwAttr) p.setAttribute('data-font-weight', fwAttr);
      const strokePtAttr = blk.getAttribute('data-stroke-pt');
      if (strokePtAttr) p.setAttribute('data-stroke-pt', strokePtAttr);
      if (blk.style?.color) p.style.color = blk.style.color;
      while (blk.firstChild) p.appendChild(blk.firstChild);
      if (!p.textContent?.trim() && !p.querySelector('img, table, br')) {
        p.innerHTML = '<br>';
      }
      blk.parentNode.replaceChild(p, blk);
    });

    // 8. Reconstruct <p> blocks containing <br>: unwrap mid-sentence Word/PDF soft-wraps into smooth prose,
    //    while splitting true section/list/double-break boundaries into independent <p> paragraphs
    Array.from(host.querySelectorAll('p')).forEach((pEl) => {
      const innerBrs = pEl.querySelectorAll('br');
      if (innerBrs.length === 0) return;
      if (!pEl.textContent?.trim() && innerBrs.length <= 1) {
        pEl.innerHTML = '<br>';
        return;
      }

      const rawSegments = pEl.innerHTML.split(/<br\s*\/?>/gi);
      const paragraphsHtml: string[] = [];
      let accHtml = '';
      let sawEmptyBreak = false;

      const stripTags = (h: string) => h.replace(/<[^>]*>/g, '').trim();

      for (let i = 0; i < rawSegments.length; i++) {
        const seg = rawSegments[i];
        const segPlain = stripTags(seg);
        const hasImg = /<img\b/i.test(seg);

        if (!segPlain && !hasImg) {
          if (accHtml) sawEmptyBreak = true;
          continue;
        }

        if (!accHtml) {
          accHtml = seg.trim();
          sawEmptyBreak = false;
          continue;
        }

        const accPlain = stripTags(accHtml);
        const accHasImg = /<img\b/i.test(accHtml);
        const endsWithColon = /:\s*$/.test(accPlain);
        const shortCompleteLine = accPlain.length <= 45 && /[.!؟؛:\)\]]$/.test(accPlain);
        const nextStartsNewItem = SOFT_BREAK_KEEP_NEXT_REGEX.test(segPlain);

        if (sawEmptyBreak || accHasImg || hasImg || endsWithColon || shortCompleteLine || nextStartsNewItem) {
          paragraphsHtml.push(accHtml);
          accHtml = seg.trim();
        } else {
          accHtml = `${accHtml} ${seg.trim()}`;
        }
        sawEmptyBreak = false;
      }
      if (accHtml) {
        paragraphsHtml.push(accHtml);
      }

      if (paragraphsHtml.length === 0) {
        pEl.innerHTML = '<br>';
        return;
      }

      if (paragraphsHtml.length === 1) {
        pEl.innerHTML = paragraphsHtml[0];
        return;
      }

      const frag = doc.createDocumentFragment();
      const baseDir = pEl.getAttribute('dir');
      paragraphsHtml.forEach((partHtml, idx) => {
        const plainPart = stripTags(partHtml);
        const np = createCleanImportedParagraph(
          inferExplicitDir(plainPart, baseDir),
          pEl.style.textAlign || ''
        );
        if (pEl.style.fontFamily) np.style.fontFamily = pEl.style.fontFamily;
        if (pEl.style.fontSize) np.style.fontSize = pEl.style.fontSize;
        if (pEl.style.fontWeight) np.style.fontWeight = pEl.style.fontWeight;
        if (pEl.style.fontVariationSettings) np.style.fontVariationSettings = pEl.style.fontVariationSettings;
        if (pEl.style.webkitTextStroke) np.style.webkitTextStroke = pEl.style.webkitTextStroke;
        if (pEl.style.paintOrder) np.style.paintOrder = pEl.style.paintOrder;
        const pFwAttr = pEl.getAttribute('data-font-weight');
        if (pFwAttr) np.setAttribute('data-font-weight', pFwAttr);
        const pStrokePtAttr = pEl.getAttribute('data-stroke-pt');
        if (pStrokePtAttr) np.setAttribute('data-stroke-pt', pStrokePtAttr);
        if (pEl.style.color) np.style.color = pEl.style.color;
        if (pEl.style.unicodeBidi) np.style.unicodeBidi = pEl.style.unicodeBidi;
        if (pEl.style.letterSpacing) np.style.letterSpacing = pEl.style.letterSpacing;
        if (pEl.style.marginRight) np.style.marginRight = pEl.style.marginRight;
        if (pEl.style.marginLeft) np.style.marginLeft = pEl.style.marginLeft;
        if (idx === 0 && pEl.style.textIndent) np.style.textIndent = pEl.style.textIndent;
        np.innerHTML = partHtml || '<br>';
        frag.appendChild(np);
      });
      pEl.parentNode?.replaceChild(frag, pEl);
    });

    // 8b. Guarantee explicit dir ("rtl" | "ltr") and matching text-align on all text blocks and lists
    const docHasArabic = ARABIC_SCRIPT_REGEX.test(host.textContent || '');
    const docFallbackDir: 'rtl' | 'ltr' = docHasArabic ? 'rtl' : inferExplicitDir(host.textContent, null);

    host.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, blockquote').forEach((blk) => {
      const explicitDir = inferExplicitDir(blk.textContent, blk.getAttribute('dir'));
      blk.setAttribute('dir', explicitDir);
      blk.style.direction = explicitDir;
      if (explicitDir === 'rtl') {
        if (!blk.style.unicodeBidi) blk.style.unicodeBidi = 'plaintext';
        if (!blk.hasAttribute('data-custom-spacing') && !blk.style.letterSpacing) {
          blk.style.letterSpacing = '0px';
        }
      }
      if (!blk.style.textAlign) {
        blk.style.textAlign = explicitDir === 'rtl' ? 'right' : 'left';
      }
    });

    // Keep <ol>, <ul>, and all child <li> markers anchored on the right in RTL documents
    host.querySelectorAll<HTMLElement>('ol, ul').forEach((listEl) => {
      const listText = listEl.textContent || '';
      const hasArabicInList = ARABIC_SCRIPT_REGEX.test(listText);
      const rawDir = (listEl.getAttribute('data-explicit-dir') || listEl.getAttribute('dir') || '').toLowerCase();
      const listDir: 'rtl' | 'ltr' = hasArabicInList
        ? 'rtl'
        : rawDir === 'ltr' && /[A-Za-z]/.test(listText) && !docHasArabic
        ? 'ltr'
        : docFallbackDir;
      normalizeEditorListsDirection(listEl, listDir, { forceDir: true });
    });

    // Fallback for any orphan <li> outside <ol>/<ul>
    host.querySelectorAll<HTMLElement>('li').forEach((li) => {
      if (!li.closest('ol, ul')) {
        const explicitDir = docHasArabic ? 'rtl' : inferExplicitDir(li.textContent, li.getAttribute('dir'));
        li.setAttribute('dir', explicitDir);
        li.style.direction = explicitDir;
        if (!li.style.textAlign) {
          li.style.textAlign = explicitDir === 'rtl' ? 'right' : 'left';
        }
      }
    });

    // 9. Wrap any direct stray text/inline nodes at body root into <p>
    const rootNodes = Array.from(host.childNodes);
    let inlineAcc: HTMLParagraphElement | null = null;
    for (const node of rootNodes) {
      const isElement = node.nodeType === Node.ELEMENT_NODE;
      const isBlock =
        isElement &&
        ['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'TABLE', 'BLOCKQUOTE', 'PRE', 'HR'].includes(
          (node as HTMLElement).tagName
        );
      if (isBlock) {
        inlineAcc = null;
      } else if (
        (node.nodeType === Node.TEXT_NODE && (node.nodeValue || '').trim().length > 0) ||
        (isElement && (node as HTMLElement).tagName !== 'BR')
      ) {
        if (!inlineAcc) {
          inlineAcc = createCleanImportedParagraph(inferExplicitDir(node.textContent, null));
          host.insertBefore(inlineAcc, node);
        }
        inlineAcc.appendChild(node);
      } else if (isElement && (node as HTMLElement).tagName === 'BR') {
        node.remove();
        inlineAcc = null;
      } else if (node.nodeType === Node.TEXT_NODE && !(node.nodeValue || '').trim()) {
        node.remove();
      }
    }

    // 10. Ensure table cells aren't trapped unclickable when empty
    host.querySelectorAll('td, th').forEach((cell) => {
      if (!cell.textContent?.trim() && !cell.querySelector('img, br, p')) {
        cell.innerHTML = '<br>';
      }
    });

    // 11. Remove redundant trailing empty paragraphs so imported pages don't end with phantom blank lines
    while (host.children.length > 1) {
      const tail = host.lastElementChild as HTMLElement | null;
      if (
        tail &&
        (tail.tagName === 'P' || tail.tagName === 'DIV') &&
        !isProtectedBlockContainer(tail) &&
        !tail.textContent?.trim() &&
        !tail.querySelector('img, table, hr, svg, [data-word-shape]')
      ) {
        tail.remove();
      } else {
        break;
      }
    }

    const resultHtml = host.innerHTML.trim();
    return resultHtml || '<p dir="rtl"><br></p>';
  } catch {
    return cleanInvisibleTextChars(sanitizedRaw);
  }
}

/**
 * Unwraps spellcheck markup spans (.spellcheck-error, [data-spellcheck-error]) inside a container element,
 * restoring clean text content without losing caret position or text nodes.
 */
export function unwrapSpellcheckSpansInContainer(container: HTMLElement | null | undefined): void {
  if (!container) return;
  try {
    const errorSpans = container.querySelectorAll('.spellcheck-error, [data-spellcheck-error]');
    errorSpans.forEach((span) => {
      const parent = span.parentNode;
      if (!parent) return;
      while (span.firstChild) {
        parent.insertBefore(span.firstChild, span);
      }
      parent.removeChild(span);
    });
  } catch {}
}

/**
 * Strips spellcheck markup (.spellcheck-error, [data-spellcheck-error]) from an HTML string,
 * returning clean HTML safe for export, preview, or saving.
 */
export function stripSpellcheckMarkupFromHtml(html: string): string {
  if (!html) return '';
  if (!html.includes('spellcheck-error') && !html.includes('data-spellcheck')) {
    return html;
  }
  if (typeof document !== 'undefined') {
    try {
      const template = document.createElement('template');
      template.innerHTML = html;
      const spans = template.content.querySelectorAll('.spellcheck-error, [data-spellcheck-error]');
      if (spans.length > 0) {
        spans.forEach((span) => {
          const parent = span.parentNode;
          if (parent) {
            while (span.firstChild) {
              parent.insertBefore(span.firstChild, span);
            }
            parent.removeChild(span);
          }
        });
        return template.innerHTML;
      }
    } catch {}
  }
  return html
    .replace(/<span\b[^>]*class=["'][^"']*spellcheck-error[^"']*["'][^>]*>(.*?)<\/span>/gis, '$1')
    .replace(/<span\b[^>]*data-spellcheck-error[^>]*>(.*?)<\/span>/gis, '$1');
}

