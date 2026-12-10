import { jsPDF } from 'jspdf';
import { ExcelSheet, PdfExportOptions, WordDocumentState } from '../types';
import {
  PT_PER_MM,
  UnifiedPaperMetrics,
  computePageNumberMap,
  formatPageNumberLabel,
  resolveWordEffectiveHeaderFooter,
} from './paperDimensions';
import {
  colIndexToLetter,
  getExcelCellDefaultAlign,
  getExcelFormattedCellValue,
  getExcelMergesLookup,
  getExcelPrintBounds,
  getExcelScaledCellFontSizePt,
  getExcelColumnWidthsPercent,
} from './excelCalculations';

export interface PdfSizeEstimate {
  pageCount: number;
  estimatedKb: number;
  minKb: number;
  maxKb: number;
  hasImages: boolean;
  imageCount: number;
  formattedSize: string;
  formattedRange: string;
  multiPageTargetLabel: string;
}

const ARABIC_CHAR_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;

const AMIRI_REGULAR_SOURCES = [
  '/fonts/Amiri-Regular.ttf',
  'https://cdn.jsdelivr.net/gh/aliftype/amiri@master/Amiri-Regular.ttf',
  'https://raw.githubusercontent.com/google/fonts/main/ofl/amiri/Amiri-Regular.ttf',
];

const AMIRI_BOLD_SOURCES = [
  '/fonts/Amiri-Bold.ttf',
  'https://cdn.jsdelivr.net/gh/aliftype/amiri@master/Amiri-Bold.ttf',
  'https://raw.githubusercontent.com/google/fonts/main/ofl/amiri/Amiri-Bold.ttf',
];

let cachedAmiriRegularB64: string | null = null;
let cachedAmiriBoldB64: string | null = null;
let fontLoadPromise: Promise<void> | null = null;
const pdfInstancesWithFonts = new WeakSet<jsPDF>();
const pdfRegularAvailable = new WeakSet<jsPDF>();
const pdfBoldAvailable = new WeakSet<jsPDF>();

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, i + chunkSize);
    parts.push(String.fromCharCode(...slice));
  }
  return btoa(parts.join(''));
}

async function fetchFontBase64(urls: string[]): Promise<string | null> {
  if (typeof fetch !== 'function') return null;
  for (const url of urls) {
    try {
      const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
      const timer = controller ? setTimeout(() => controller.abort(), 3500) : null;
      const resp = await fetch(url, {
        signal: controller?.signal,
        cache: 'force-cache',
      });
      if (timer) clearTimeout(timer);
      if (!resp.ok) continue;
      const contentType = resp.headers.get('content-type') || '';
      if (contentType.includes('text/html')) continue;
      const buf = await resp.arrayBuffer();
      if (buf.byteLength < 10000) continue;
      return arrayBufferToBase64(buf);
    } catch {
      // Try next source
    }
  }
  return null;
}

export async function getCachedAmiriRegularBase64(): Promise<string | null> {
  if (cachedAmiriRegularB64) return cachedAmiriRegularB64;
  if (!fontLoadPromise) {
    fontLoadPromise = (async () => {
      const [reg, bold] = await Promise.all([
        fetchFontBase64(AMIRI_REGULAR_SOURCES),
        fetchFontBase64(AMIRI_BOLD_SOURCES),
      ]);
      cachedAmiriRegularB64 = reg;
      cachedAmiriBoldB64 = bold;
    })();
  }
  await fontLoadPromise;
  return cachedAmiriRegularB64;
}

export async function ensureVectorArabicFontsLoaded(pdf: jsPDF): Promise<void> {
  if (pdfInstancesWithFonts.has(pdf)) return;

  await getCachedAmiriRegularBase64();

  if (cachedAmiriRegularB64) {
    try {
      pdf.addFileToVFS('Amiri-Regular.ttf', cachedAmiriRegularB64);
      pdf.addFont('Amiri-Regular.ttf', 'Amiri', 'normal');
      pdfRegularAvailable.add(pdf);
    } catch {
      // Fallback to built-in font
    }
  }

  if (cachedAmiriBoldB64) {
    try {
      pdf.addFileToVFS('Amiri-Bold.ttf', cachedAmiriBoldB64);
      pdf.addFont('Amiri-Bold.ttf', 'Amiri', 'bold');
      pdfBoldAvailable.add(pdf);
    } catch {
      // Fallback to normal weight
    }
  }

  pdfInstancesWithFonts.add(pdf);
}

function setVectorFont(pdf: jsPDF, isBold: boolean, isItalic: boolean): void {
  if (pdfRegularAvailable.has(pdf)) {
    if (isBold && pdfBoldAvailable.has(pdf)) {
      pdf.setFont('Amiri', 'bold');
    } else {
      pdf.setFont('Amiri', 'normal');
    }
    return;
  }
  const style = isBold && isItalic ? 'bolditalic' : isBold ? 'bold' : isItalic ? 'italic' : 'normal';
  pdf.setFont('helvetica', style);
}

function shapeTextForPdf(pdf: jsPDF, text: string): string {
  if (!text) return '';
  const cleaned = text.replace(/[\u200E\u200F\u202A-\u202E\u2066-\u2069\u200B\u2060\u180E\uFEFF\u00AD]/g, '').normalize('NFC');
  if (!cleaned) return '';
  if (ARABIC_CHAR_RE.test(cleaned) && typeof (pdf as any).processArabic === 'function') {
    try {
      return (pdf as any).processArabic(cleaned);
    } catch {
      return cleaned;
    }
  }
  return cleaned;
}

function parseCssColor(raw?: string | null, isGrayscale = false): [number, number, number] | null {
  if (!raw) return null;
  const val = raw.trim().toLowerCase();
  if (!val || val === 'transparent' || val === 'none' || val === 'rgba(0, 0, 0, 0)') return null;

  let r = 0;
  let g = 0;
  let b = 0;

  if (val.startsWith('#')) {
    const hex = val.slice(1);
    if (hex.length === 3 || hex.length === 4) {
      r = parseInt(hex[0] + hex[0], 16);
      g = parseInt(hex[1] + hex[1], 16);
      b = parseInt(hex[2] + hex[2], 16);
    } else if (hex.length >= 6) {
      r = parseInt(hex.slice(0, 2), 16);
      g = parseInt(hex.slice(2, 4), 16);
      b = parseInt(hex.slice(4, 6), 16);
    } else {
      return null;
    }
  } else {
    const m = val.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)/);
    if (!m) return null;
    if (m[4] !== undefined && parseFloat(m[4]) <= 0.02) return null;
    r = Math.min(255, Math.max(0, parseInt(m[1], 10)));
    g = Math.min(255, Math.max(0, parseInt(m[2], 10)));
    b = Math.min(255, Math.max(0, parseInt(m[3], 10)));
  }

  if (Number.isNaN(r) || Number.isNaN(g) || Number.isNaN(b)) return null;

  if (isGrayscale) {
    const lum = Math.round(0.299 * r + 0.587 * g + 0.114 * b);
    return [lum, lum, lum];
  }
  return [r, g, b];
}

function compressImageElementToJpeg(img: HTMLImageElement, isGrayscale: boolean): string | null {
  try {
    const natW = img.naturalWidth || img.width || 0;
    const natH = img.naturalHeight || img.height || 0;
    if (!natW || !natH) return null;

    const maxDim = 1400;
    const scale = Math.min(1, maxDim / Math.max(natW, natH));
    const targetW = Math.max(1, Math.round(natW * scale));
    const targetH = Math.max(1, Math.round(natH * scale));

    const canvas = document.createElement('canvas');
    canvas.width = targetW;
    canvas.height = targetH;
    const ctx = canvas.getContext('2d');
    if (!ctx) return null;

    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, targetW, targetH);
    if (isGrayscale) {
      ctx.filter = 'grayscale(100%)';
    }
    ctx.drawImage(img, 0, 0, targetW, targetH);
    return canvas.toDataURL('image/jpeg', 0.82);
  } catch {
    return null;
  }
}

export interface RenderDomSheetOptions {
  doc: WordDocumentState;
  pageNumber: number;
  widthMm: number;
  heightMm: number;
  backgroundColor?: string;
  isGrayscale?: boolean;
}

export async function renderDomSheetToVectorPdf(
  pdf: jsPDF,
  sheetEl: HTMLElement,
  opts: RenderDomSheetOptions
): Promise<void> {
  const { widthMm, heightMm, backgroundColor = '#ffffff', isGrayscale = false } = opts;

  const bgRgb = parseCssColor(backgroundColor, isGrayscale) || [255, 255, 255];
  pdf.setFillColor(bgRgb[0], bgRgb[1], bgRgb[2]);
  pdf.rect(0, 0, widthMm, heightMm, 'F');

  const sheetRect = sheetEl.getBoundingClientRect();
  if (!sheetRect || sheetRect.width <= 10 || sheetRect.height <= 10) {
    throw new Error('DOM sheet has zero layout dimensions');
  }

  const pxToMmX = widthMm / sheetRect.width;
  const pxToMmY = heightMm / sheetRect.height;

  // 1. Draw container backgrounds, borders & horizontal rules
  const boxElements = sheetEl.querySelectorAll<HTMLElement>(
    'table, td, th, hr, div, p, blockquote, [data-page-border], [data-word-header], [data-word-footer]'
  );

  boxElements.forEach((el) => {
    const cs = window.getComputedStyle(el);
    if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') === 0) return;

    const r = el.getBoundingClientRect();
    if (r.width <= 0.5 || r.height <= 0.5) return;

    const x = (r.left - sheetRect.left) * pxToMmX;
    const y = (r.top - sheetRect.top) * pxToMmY;
    const w = r.width * pxToMmX;
    const h = r.height * pxToMmY;

    if (y + h < 0 || y > heightMm) return;

    if (el !== sheetEl) {
      const fillRgb = parseCssColor(cs.backgroundColor, isGrayscale);
      if (fillRgb && !(fillRgb[0] === 255 && fillRgb[1] === 255 && fillRgb[2] === 255)) {
        pdf.setFillColor(fillRgb[0], fillRgb[1], fillRgb[2]);
        pdf.rect(x, y, w, h, 'F');
      }
    }

    const drawSide = (bwStr: string, styleStr: string, colorStr: string, x1: number, y1: number, x2: number, y2: number) => {
      const bw = parseFloat(bwStr || '0');
      if (!bw || styleStr === 'none' || styleStr === 'hidden') return;
      const cRgb = parseCssColor(colorStr, isGrayscale);
      if (!cRgb) return;
      pdf.setDrawColor(cRgb[0], cRgb[1], cRgb[2]);
      pdf.setLineWidth(Math.max(0.15, bw * pxToMmX));
      pdf.line(x1, y1, x2, y2);
    };

    if (el.tagName === 'HR') {
      const cRgb = parseCssColor(cs.borderTopColor || cs.backgroundColor, isGrayscale) || [148, 163, 184];
      pdf.setDrawColor(cRgb[0], cRgb[1], cRgb[2]);
      pdf.setLineWidth(0.3);
      pdf.line(x, y + h / 2, x + w, y + h / 2);
      return;
    }

    drawSide(cs.borderTopWidth, cs.borderTopStyle, cs.borderTopColor, x, y, x + w, y);
    drawSide(cs.borderBottomWidth, cs.borderBottomStyle, cs.borderBottomColor, x, y + h, x + w, y + h);
    drawSide(cs.borderLeftWidth, cs.borderLeftStyle, cs.borderLeftColor, x, y, x, y + h);
    drawSide(cs.borderRightWidth, cs.borderRightStyle, cs.borderRightColor, x + w, y, x + w, y + h);
  });

  // 2. Draw embedded images cleanly with smart JPEG compression
  const imgs = sheetEl.querySelectorAll<HTMLImageElement>('img');
  imgs.forEach((img) => {
    const cs = window.getComputedStyle(img);
    if (cs.display === 'none' || cs.visibility === 'hidden') return;
    const r = img.getBoundingClientRect();
    if (r.width <= 1 || r.height <= 1) return;
    const x = (r.left - sheetRect.left) * pxToMmX;
    const y = (r.top - sheetRect.top) * pxToMmY;
    const w = r.width * pxToMmX;
    const h = r.height * pxToMmY;

    const jpegData = compressImageElementToJpeg(img, isGrayscale);
    if (jpegData) {
      try {
        pdf.addImage(jpegData, 'JPEG', x, y, w, h, undefined, 'MEDIUM');
      } catch {
        // Ignore cross-origin or invalid image
      }
    }
  });

  // 3. Draw selectable vector text per visual line box using Range client rects
  const walker = document.createTreeWalker(sheetEl, NodeFilter.SHOW_TEXT);
  const textNodes: Text[] = [];
  let current = walker.nextNode();
  while (current) {
    if (current.nodeType === Node.TEXT_NODE && (current.nodeValue || '').trim().length > 0) {
      textNodes.push(current as Text);
    }
    current = walker.nextNode();
  }

  for (const tn of textNodes) {
    const parentEl = tn.parentElement;
    if (!parentEl) continue;
    const cs = window.getComputedStyle(parentEl);
    if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') === 0) continue;

    const rawText = tn.nodeValue || '';
    const fontSizePx = parseFloat(cs.fontSize || '14') || 14;
    const fontSizePt = Math.max(5, Math.min(72, fontSizePx * pxToMmY * PT_PER_MM));
    const isBold = cs.fontWeight === 'bold' || parseInt(cs.fontWeight || '400', 10) >= 600;
    const isItalic = cs.fontStyle === 'italic';
    const textRgb = parseCssColor(cs.color, isGrayscale) || [0, 0, 0];

    setVectorFont(pdf, isBold, isItalic);
    pdf.setFontSize(fontSizePt);
    pdf.setTextColor(textRgb[0], textRgb[1], textRgb[2]);

    // Group visual lines by splitting character offsets onto line boxes
    const lineSegments = extractVisualLinesFromTextNode(tn, rawText);
    for (const seg of lineSegments) {
      const rect = seg.rect;
      if (rect.width <= 0.2 || rect.height <= 0.2) continue;
      const lineStr = seg.text.replace(/\s+/g, ' ').trim();
      if (!lineStr) continue;

      const xLeftMm = (rect.left - sheetRect.left) * pxToMmX;
      const xRightMm = (rect.right - sheetRect.left) * pxToMmX;
      const baselineMm = (rect.top - sheetRect.top + rect.height * 0.78) * pxToMmY;

      if (baselineMm < 0 || baselineMm > heightMm) continue;

      const isRtlLine = ARABIC_CHAR_RE.test(lineStr) || cs.direction === 'rtl';
      const shaped = shapeTextForPdf(pdf, lineStr);

      if (isRtlLine) {
        pdf.text(shaped, xRightMm, baselineMm, { align: 'right', baseline: 'alphabetic' });
      } else {
        pdf.text(shaped, xLeftMm, baselineMm, { align: 'left', baseline: 'alphabetic' });
      }
    }
  }
}

function extractVisualLinesFromTextNode(
  tn: Text,
  rawText: string
): Array<{ text: string; rect: DOMRect }> {
  const results: Array<{ text: string; rect: DOMRect }> = [];
  if (typeof document === 'undefined' || !rawText.length) return results;

  try {
    const fullRange = document.createRange();
    fullRange.selectNodeContents(tn);
    const fullRects = Array.from(fullRange.getClientRects());
    if (fullRects.length <= 1) {
      const r = fullRects[0] || fullRange.getBoundingClientRect();
      return [{ text: rawText, rect: r }];
    }

    // Multi-line text node: walk word/token boundaries to match each line box Y band
    const tokens = rawText.match(/\S+\s*|\s+/g) || [rawText];
    let cursor = 0;
    let currentLineText = '';
    let currentLineRect: DOMRect | null = null;

    for (const tok of tokens) {
      const end = cursor + tok.length;
      const r = document.createRange();
      r.setStart(tn, cursor);
      r.setEnd(tn, end);
      const tokRect = r.getBoundingClientRect();

      if (!currentLineRect) {
        currentLineRect = tokRect;
        currentLineText = tok;
      } else if (Math.abs(tokRect.top - currentLineRect.top) > Math.max(4, currentLineRect.height * 0.45)) {
        results.push({ text: currentLineText, rect: currentLineRect });
        currentLineRect = tokRect;
        currentLineText = tok;
      } else {
        currentLineText += tok;
        const left = Math.min(currentLineRect.left, tokRect.left);
        const top = Math.min(currentLineRect.top, tokRect.top);
        const right = Math.max(currentLineRect.right, tokRect.right);
        const bottom = Math.max(currentLineRect.bottom, tokRect.bottom);
        currentLineRect = new DOMRect(left, top, right - left, bottom - top);
      }
      cursor = end;
    }

    if (currentLineText && currentLineRect) {
      results.push({ text: currentLineText, rect: currentLineRect });
    }
    return results;
  } catch {
    return [];
  }
}

function htmlToCleanParagraphs(html: string): string[] {
  if (!html) return [];
  const normalized = html
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|h[1-6]|li|tr|blockquote)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"');

  return normalized
    .split(/\n+/)
    .map((line) => line.replace(/[ \t]+/g, ' ').trim())
    .filter((line) => line.length > 0);
}

export function renderHeadlessWordPagesToVectorPdf(
  pdf: jsPDF,
  pagesHtml: string[],
  pagesToExport: number[],
  metrics: UnifiedPaperMetrics,
  doc: WordDocumentState,
  options?: PdfExportOptions
): void {
  const widthMm = metrics.widthMm;
  const heightMm = metrics.heightMm;
  const orientation = metrics.orientation;
  const isGrayscale = options?.colorMode === 'grayscale';
  const bgColor = options?.pageBgColor || doc.pageBgColor || '#ffffff';
  const bgRgb = parseCssColor(bgColor, isGrayscale) || [255, 255, 255];
  const textRgb = parseCssColor(doc.textColor || '#000000', isGrayscale) || [0, 0, 0];

  const marginTopMm = metrics.marginsCm.top * 10;
  const marginBottomMm = metrics.marginsCm.bottom * 10;
  const marginLeftMm = metrics.marginsCm.left * 10;
  const marginRightMm = metrics.marginsCm.right * 10;
  const bodyWidthMm = Math.max(40, widthMm - marginLeftMm - marginRightMm);

  const fontSizePt = metrics.capacity.fontSizePt || doc.fontSize || 14;
  const lineHeightMm = Math.max(4, (fontSizePt / PT_PER_MM) * (metrics.capacity.lineSpacing || doc.lineSpacing || 1.15));
  const isRtl = (doc.direction || 'rtl') === 'rtl';
  const align = doc.textAlign || (isRtl ? 'right' : 'left');

  const { showHeader, showFooter } = resolveWordEffectiveHeaderFooter(doc, {
    showHeader: options?.includeHeaderFooter === false ? false : options?.showHeader,
    showFooter: options?.includeHeaderFooter === false ? false : options?.showFooter,
  });

  const pageNumberMap = computePageNumberMap(pagesHtml, doc);

  pagesToExport.forEach((pageNum, idx) => {
    if (idx > 0) {
      pdf.addPage([widthMm, heightMm], orientation);
    }

    pdf.setFillColor(bgRgb[0], bgRgb[1], bgRgb[2]);
    pdf.rect(0, 0, widthMm, heightMm, 'F');

    setVectorFont(pdf, Boolean(doc.isBold), Boolean(doc.isItalic));
    pdf.setFontSize(fontSizePt);
    pdf.setTextColor(textRgb[0], textRgb[1], textRgb[2]);

    if (showHeader && doc.headerText) {
      pdf.setFontSize(10);
      pdf.setTextColor(100, 116, 139);
      const headerTxt = shapeTextForPdf(pdf, doc.headerText);
      pdf.text(headerTxt, widthMm / 2, Math.max(8, marginTopMm * 0.55), { align: 'center' });
    }

    const html = pagesHtml[pageNum - 1] || '';
    const paragraphs = htmlToCleanParagraphs(html);

    setVectorFont(pdf, Boolean(doc.isBold), Boolean(doc.isItalic));
    pdf.setFontSize(fontSizePt);
    pdf.setTextColor(textRgb[0], textRgb[1], textRgb[2]);

    let cursorY = marginTopMm + lineHeightMm;
    const maxBottomY = heightMm - marginBottomMm;

    for (const para of paragraphs) {
      const wrapped = pdf.splitTextToSize(para, bodyWidthMm) as string[];
      for (const line of wrapped) {
        if (cursorY > maxBottomY) break;
        const shaped = shapeTextForPdf(pdf, line);
        const targetX =
          align === 'center'
            ? widthMm / 2
            : align === 'left'
            ? marginLeftMm
            : widthMm - marginRightMm;
        const pdfAlign: 'left' | 'center' | 'right' =
          align === 'center' ? 'center' : align === 'left' ? 'left' : 'right';
        pdf.text(shaped, targetX, cursorY, { align: pdfAlign });
        cursorY += lineHeightMm;
      }
      cursorY += lineHeightMm * 0.3;
      if (cursorY > maxBottomY) break;
    }

    if (showFooter) {
      pdf.setFontSize(10);
      pdf.setTextColor(100, 116, 139);
      const footerY = heightMm - Math.max(7, marginBottomMm * 0.45);
      if (doc.footerText) {
        pdf.text(shapeTextForPdf(pdf, doc.footerText), isRtl ? widthMm - marginRightMm : marginLeftMm, footerY, {
          align: isRtl ? 'right' : 'left',
        });
      }
      if (doc.pageNumbering?.enabled) {
        const label = formatPageNumberLabel(pageNum - 1, pagesHtml.length, doc, pageNumberMap);
        if (label) {
          pdf.text(shapeTextForPdf(pdf, label), widthMm / 2, footerY, { align: 'center' });
        }
      }
    }
  });
}

export function renderExcelPagesToVectorPdf(
  pdf: jsPDF,
  sheet: ExcelSheet,
  pageRowGroups: number[][],
  pagesToExport: number[],
  metrics: UnifiedPaperMetrics,
  options?: PdfExportOptions
): void {
  const widthMm = metrics.widthMm;
  const heightMm = metrics.heightMm;
  const orientation = metrics.orientation;
  const isGrayscale = options?.colorMode === 'grayscale';
  const showGridlines = options?.showGridlines !== false;
  const includeEmpty = options?.includeEmptyCells === true;
  const bgRgb = parseCssColor(options?.pageBgColor || '#ffffff', isGrayscale) || [255, 255, 255];

  const marginTopMm = Math.max(8, metrics.marginsCm.top * 10);
  const marginBottomMm = Math.max(8, metrics.marginsCm.bottom * 10);
  const marginLeftMm = Math.max(8, metrics.marginsCm.left * 10);
  const marginRightMm = Math.max(8, metrics.marginsCm.right * 10);
  const printableWidthMm = Math.max(60, widthMm - marginLeftMm - marginRightMm);
  const printableHeightMm = Math.max(60, heightMm - marginTopMm - marginBottomMm);

  const { maxRow, maxCol } = getExcelPrintBounds(sheet, includeEmpty);
  const { masterMap, coveredSet } = getExcelMergesLookup(sheet);
  const colWidthPcts = getExcelColumnWidthsPercent(sheet, maxCol, maxRow);

  let baseFontPt = 10;
  if (maxCol > 16) baseFontPt = 7;
  else if (maxCol > 12) baseFontPt = 8;
  else if (maxCol > 8) baseFontPt = 9;

  // RTL table layout: column 0 starts on the right side
  const colWidthsMm = colWidthPcts.map((pct) => (pct / 100) * printableWidthMm);
  const colLeftMm: number[] = [];
  let rightEdge = marginLeftMm + printableWidthMm;
  for (let c = 0; c < maxCol; c++) {
    const w = colWidthsMm[c] || printableWidthMm / Math.max(1, maxCol);
    rightEdge -= w;
    colLeftMm.push(rightEdge);
  }

  pagesToExport.forEach((pageNum, pageIdx) => {
    if (pageIdx > 0) {
      pdf.addPage([widthMm, heightMm], orientation);
    }

    pdf.setFillColor(bgRgb[0], bgRgb[1], bgRgb[2]);
    pdf.rect(0, 0, widthMm, heightMm, 'F');

    const rowsOnPage = pageRowGroups[pageNum - 1] || [];
    if (rowsOnPage.length === 0) return;

    const rowHeightMm = Math.min(11, Math.max(6, printableHeightMm / Math.max(1, rowsOnPage.length)));
    let curY = marginTopMm;

    for (const r of rowsOnPage) {
      if (curY + rowHeightMm > heightMm - marginBottomMm + 2) break;

      for (let c = 0; c < maxCol; c++) {
        const addr = `${colIndexToLetter(c)}${r}`;
        if (coveredSet.has(addr)) continue;

        const merge = masterMap.get(addr);
        const colspan = merge?.colspan || 1;
        const rowspan = merge?.rowspan || 1;

        let cellW = 0;
        let cellX = colLeftMm[c] ?? marginLeftMm;
        for (let k = 0; k < colspan && c + k < maxCol; k++) {
          cellW += colWidthsMm[c + k] || 0;
          cellX = Math.min(cellX, colLeftMm[c + k] ?? cellX);
        }
        const cellH = rowHeightMm * Math.max(1, rowspan);

        const cell = sheet.data[addr];
        const cellBgRgb = parseCssColor(cell?.bg, isGrayscale);
        if (cellBgRgb) {
          pdf.setFillColor(cellBgRgb[0], cellBgRgb[1], cellBgRgb[2]);
          pdf.rect(cellX, curY, cellW, cellH, 'F');
        }

        if (showGridlines || cell?.border) {
          const borderRgb = parseCssColor(cell?.borderColor || '#cbd5e1', isGrayscale) || [203, 213, 225];
          pdf.setDrawColor(borderRgb[0], borderRgb[1], borderRgb[2]);
          pdf.setLineWidth(cell?.border ? 0.35 : 0.15);
          pdf.rect(cellX, curY, cellW, cellH, 'S');
        }

        const val = getExcelFormattedCellValue(cell, sheet.data);
        if (val !== '') {
          const fontPt = getExcelScaledCellFontSizePt(cell, baseFontPt);
          const textRgb = parseCssColor(cell?.color || '#0f172a', isGrayscale) || [15, 23, 42];
          setVectorFont(pdf, Boolean(cell?.bold), Boolean(cell?.italic));
          pdf.setFontSize(fontPt);
          pdf.setTextColor(textRgb[0], textRgb[1], textRgb[2]);

          const align = cell?.align || getExcelCellDefaultAlign(cell, val, colspan > 1 || rowspan > 1);
          const pad = 1.4;
          const textX =
            align === 'center'
              ? cellX + cellW / 2
              : align === 'left'
              ? cellX + pad
              : cellX + cellW - pad;
          const textY = curY + cellH / 2 + fontPt / PT_PER_MM * 0.34;
          const clipped = (pdf.splitTextToSize(val, Math.max(4, cellW - pad * 2)) as string[])[0] || val;
          pdf.text(shapeTextForPdf(pdf, clipped), textX, textY, {
            align: align === 'center' ? 'center' : align === 'left' ? 'left' : 'right',
          });
        }
      }

      curY += rowHeightMm;
    }
  });
}

export function estimateVectorPdfSize(params: {
  mode: 'word' | 'excel';
  pageCount: number;
  doc?: WordDocumentState;
  sheet?: ExcelSheet;
}): PdfSizeEstimate {
  const pages = Math.max(1, params.pageCount || 1);

  let imageCount = 0;
  let approxChars = 0;

  if (params.mode === 'word' && params.doc) {
    const html = params.doc.contentHtml || '';
    const imgMatches = html.match(/<img\b/gi);
    imageCount = imgMatches ? imgMatches.length : 0;
    approxChars = html.replace(/<[^>]+>/g, '').trim().length;
  } else if (params.mode === 'excel' && params.sheet) {
    imageCount = params.sheet.images?.length || 0;
    approxChars = Object.keys(params.sheet.data || {}).length * 12;
  }

  const hasImages = imageCount > 0;
  const perPageTextKb = Math.max(8, Math.min(28, Math.round(approxChars / (pages * 180)) + 10));
  const imageKb = imageCount * 95; // Smart JPEG 80-85% compression per embedded asset

  const estimatedKb = hasImages
    ? Math.round(65 + pages * perPageTextKb + imageKb)
    : Math.min(500, Math.max(38, Math.round(32 + pages * perPageTextKb)));

  const minKb = hasImages ? Math.max(80, Math.round(estimatedKb * 0.85)) : Math.max(28, Math.round(estimatedKb * 0.8));
  const maxKb = hasImages ? Math.round(estimatedKb * 1.15) : 500;

  const formatKb = (kb: number): string =>
    kb >= 1024 ? `${(kb / 1024).toFixed(2)} ميجابايت` : `${kb} كيلوبايت`;

  return {
    pageCount: pages,
    estimatedKb,
    minKb,
    maxKb,
    hasImages,
    imageCount,
    formattedSize: `~${formatKb(estimatedKb)}`,
    formattedRange: hasImages
      ? `${formatKb(minKb)} - ${formatKb(maxKb)}`
      : 'حد أقصى 500 كيلوبايت (متجهي صافي)',
    multiPageTargetLabel: hasImages
      ? `حجم ذكي مضغوط (${imageCount} صور مدمجة بجودة 82%)`
      : 'تصدير متجهي صافي (Vector Text Streams) بحد أقصى 500 كيلوبايت للصفحة النصية',
  };
}
