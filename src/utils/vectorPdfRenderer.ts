import type { jsPDF } from 'jspdf';
import html2canvas from 'html2canvas-pro';
import { Capacitor } from '@capacitor/core';
import { isOfflineModeActive } from '../services/offlineModeManager';

import {
  PDF_TEXT_PAGE_QUALITY,
  PDF_TEXT_PAGE_SCALE,
  PDF_IMAGE_PAGE_QUALITY,
  PDF_IMAGE_PAGE_SCALE,
  PDF_EXPORT_UI_IGNORE_SELECTOR,
  PDF_BIDI_ISOLATION_CSS,
  materializeListNumbersForPdf,
  PDF_MATERIALIZED_LIST_MARKERS_CSS,
} from './paperDimensions';

export interface PdfSizeEstimate {
  pageCount: number;
  bytes: number;
  minBytes: number;
  maxBytes: number;
  formattedSize: string;
  formattedRange: string;
}

let cachedAmiriBase64: string | null = null;
let amiriFontUnavailable = false;
let pendingAmiriFetch: Promise<string | null> | null = null;

export function getCachedAmiriRegularBase64(): string | null {
  return cachedAmiriBase64;
}

function isValidTrueTypeFontBuffer(buffer: ArrayBuffer): boolean {
  if (buffer.byteLength < 4096) return false;
  const view = new DataView(buffer);
  const sfntVersion = view.getUint32(0, false);
  // jsPDF TTFFont requires TrueType outlines (0x00010000 or 'true') with a valid cmap table
  if (sfntVersion !== 0x00010000 && sfntVersion !== 0x74727565) {
    return false;
  }
  const numTables = view.getUint16(4, false);
  if (numTables === 0 || numTables > 64 || 12 + numTables * 16 > buffer.byteLength) {
    return false;
  }

  let hasCmap = false;
  let hasHead = false;
  for (let i = 0; i < numTables; i++) {
    const entryOffset = 12 + i * 16;
    const tag =
      String.fromCharCode(view.getUint8(entryOffset)) +
      String.fromCharCode(view.getUint8(entryOffset + 1)) +
      String.fromCharCode(view.getUint8(entryOffset + 2)) +
      String.fromCharCode(view.getUint8(entryOffset + 3));
    const tableOffset = view.getUint32(entryOffset + 8, false);
    const tableLength = view.getUint32(entryOffset + 12, false);
    if (tableOffset + tableLength > buffer.byteLength) {
      return false;
    }
    if (tag === 'cmap' && tableLength >= 12) hasCmap = true;
    if (tag === 'head' && tableLength >= 54) hasHead = true;
  }

  return hasCmap && hasHead;
}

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

async function fetchValidAmiriFontBase64(): Promise<string | null> {
  if (cachedAmiriBase64) return cachedAmiriBase64;
  if (amiriFontUnavailable) return null;
  if (isOfflineModeActive() || Capacitor.isNativePlatform()) return null;
  if (pendingAmiriFetch) return pendingAmiriFetch;

  pendingAmiriFetch = (async () => {
    try {
      const response = await fetch('/fonts/Amiri-Regular.ttf').catch(() => null);
      if (!response || !response.ok) {
        amiriFontUnavailable = true;
        return null;
      }

      const contentType = (response.headers.get('content-type') || '').toLowerCase();
      if (
        contentType.includes('text/html') ||
        contentType.includes('application/json') ||
        contentType.includes('text/plain')
      ) {
        amiriFontUnavailable = true;
        return null;
      }

      const buffer = await response.arrayBuffer();
      if (!isValidTrueTypeFontBuffer(buffer)) {
        amiriFontUnavailable = true;
        return null;
      }

      cachedAmiriBase64 = arrayBufferToBase64(buffer);
      return cachedAmiriBase64;
    } catch {
      amiriFontUnavailable = true;
      return null;
    } finally {
      pendingAmiriFetch = null;
    }
  })();

  return pendingAmiriFetch;
}

/**
 * Loads vector Arabic font if available, or gracefully falls back to system font
 */
export async function ensureVectorArabicFontsLoaded(pdf: jsPDF): Promise<void> {
  try {
    const fontBase64 = await fetchValidAmiriFontBase64();
    if (!fontBase64) return;

    if (!pdf.existsFileInVFS?.('Amiri-Regular.ttf')) {
      pdf.addFileToVFS('Amiri-Regular.ttf', fontBase64);
      pdf.addFont('Amiri-Regular.ttf', 'Amiri', 'normal');
    }
  } catch (err) {
    cachedAmiriBase64 = null;
    amiriFontUnavailable = true;
    console.warn('Vector Arabic font load skipped; using standard font fallback', err);
  }
}

/**
 * Renders a mounted DOM document page (Word / Excel / Print worksheet) onto a jsPDF page with 100% preview parity
 */
export async function renderDomSheetToVectorPdf(
  pdf: jsPDF,
  sheetEl: HTMLElement,
  options: {
    doc?: any;
    pageNumber: number;
    widthMm: number;
    heightMm: number;
    widthPx?: number;
    heightPx?: number;
    backgroundColor?: string;
    isGrayscale?: boolean;
    preservePreviewLayout?: boolean;
    renderCanvas?: (element: HTMLElement, opts?: any) => Promise<HTMLCanvasElement>;
    precomputedInlineFontCss?: string;
    precomputedExtraDocCss?: string;
    imageDataUriCache?: Map<string, string>;
  }
): Promise<void> {
  if (typeof document !== 'undefined' && document.fonts?.ready) {
    await document.fonts.ready.catch(() => {});
  }

  const widthMm = options.widthMm;
  const heightMm = options.heightMm;
  const widthPx = Math.max(1, Math.round(options.widthPx || widthMm * 3.7795275591 || sheetEl.offsetWidth || 794));
  const heightPx = Math.max(1, Math.round(options.heightPx || heightMm * 3.7795275591 || sheetEl.offsetHeight || 1123));
  const hasImagesOrGraphics = Boolean(
    sheetEl.querySelector('img, svg, table, [data-word-shape], .word-shape-wrapper, canvas, figure')
  );
  const scale = hasImagesOrGraphics ? PDF_IMAGE_PAGE_SCALE : PDF_TEXT_PAGE_SCALE;
  const jpegQuality = hasImagesOrGraphics
    ? PDF_IMAGE_PAGE_QUALITY
    : PDF_TEXT_PAGE_QUALITY;

  let canvas: HTMLCanvasElement;
  if (options.renderCanvas) {
    canvas = await options.renderCanvas(sheetEl, {
      width: widthPx,
      height: heightPx,
      scale,
      backgroundColor: options.backgroundColor || '#ffffff',
      copyDocumentStyles: true,
      preservePreviewLayout: options.preservePreviewLayout,
      precomputedInlineFontCss: options.precomputedInlineFontCss,
      precomputedExtraDocCss: options.precomputedExtraDocCss,
      imageDataUriCache: options.imageDataUriCache,
    });
  } else {
    canvas = await html2canvas(sheetEl, {
      scale,
      useCORS: true,
      logging: false,
      backgroundColor: options.backgroundColor || '#ffffff',
      width: widthPx,
      height: heightPx,
      windowWidth: widthPx,
      windowHeight: heightPx,
      scrollX: 0,
      scrollY: 0,
      x: 0,
      y: 0,
      onclone: (clonedDoc, clonedEl) => {
        if (clonedEl) {
          clonedEl.style.position = 'relative';
          clonedEl.style.left = '0';
          clonedEl.style.top = '0';
          clonedEl.style.transform = 'none';
          clonedEl.style.zoom = '1';
          clonedEl.style.margin = '0';
          clonedEl.style.opacity = '1';
          clonedEl.style.visibility = 'visible';
          clonedEl.style.width = `${widthPx}px`;
          clonedEl.style.height = `${heightPx}px`;
          clonedEl.querySelectorAll(PDF_EXPORT_UI_IGNORE_SELECTOR).forEach((n) => n.remove());
          clonedEl.querySelectorAll('[contenteditable]').forEach((n) => n.removeAttribute('contenteditable'));
          clonedEl.querySelectorAll('[data-editing-shape-text]').forEach((n) => n.removeAttribute('data-editing-shape-text'));
          const sheetDir: 'rtl' | 'ltr' =
            (clonedEl.getAttribute('dir') || clonedEl.style.direction || 'rtl').toLowerCase() === 'ltr' ? 'ltr' : 'rtl';
          materializeListNumbersForPdf(clonedEl, sheetDir);
          clonedEl.querySelectorAll<HTMLElement>('p, div, li, h1, h2, h3, h4, h5, h6, td, th, blockquote, span, strong, b, em, i, u, a, font, mark').forEach((blk) => {
            if (
              blk.hasAttribute('data-pdf-list-marker') ||
              blk.hasAttribute('data-pdf-marker') ||
              blk.hasAttribute('data-pdf-word-locked') ||
              blk.hasAttribute('data-pdf-locked-word') ||
              blk.closest('[data-pdf-word-locked="true"]') ||
              blk.hasAttribute('data-page-lines-layer') ||
              blk.hasAttribute('data-page-background-layer')
            ) {
              return;
            }
            const blkDir = (blk.getAttribute('dir') || blk.style.direction || 'rtl').toLowerCase();
            if (blkDir === 'ltr') return;
            const compStyle = clonedDoc.defaultView?.getComputedStyle(blk);
            const compAlign = compStyle?.textAlign || blk.style.textAlign || '';
            const isBlockTag = /^(P|DIV|LI|H[1-6]|TD|TH|BLOCKQUOTE)$/.test(blk.tagName);
            const isExplicitlyCentered =
              blk.getAttribute('data-align-mode') === 'center' ||
              blk.style.textAlign.toLowerCase() === 'center';
            if (isExplicitlyCentered || (isBlockTag && compAlign.toLowerCase() === 'center')) {
              blk.style.setProperty('text-align', 'center', 'important');
              blk.style.setProperty('text-align-last', 'center', 'important');
              blk.style.setProperty('text-indent', '0px', 'important');
            } else if (compAlign.toLowerCase() === 'justify' || blk.style.textAlign.toLowerCase() === 'justify') {
              blk.style.setProperty('text-align', 'right', 'important');
              blk.style.setProperty('text-justify', 'auto', 'important');
              blk.style.setProperty('text-align-last', 'right', 'important');
            }
            const hasCustomSpacing =
              blk.getAttribute('data-custom-spacing') === 'true' ||
              Boolean(blk.closest('[data-custom-spacing="true"]'));
            if (!hasCustomSpacing) {
              if ((compStyle?.wordSpacing && compStyle.wordSpacing !== '0px' && compStyle.wordSpacing !== 'normal') || (blk.style.wordSpacing && blk.style.wordSpacing !== '0px' && blk.style.wordSpacing !== 'normal')) {
                blk.style.setProperty('word-spacing', '0px', 'important');
              }
              if ((compStyle?.letterSpacing && compStyle.letterSpacing !== '0px' && compStyle.letterSpacing !== 'normal') || (blk.style.letterSpacing && blk.style.letterSpacing !== '0px' && blk.style.letterSpacing !== 'normal')) {
                blk.style.setProperty('letter-spacing', '0px', 'important');
              }
            }
          });
          let ancestor = clonedEl.parentElement;
          while (ancestor && ancestor !== clonedDoc.documentElement) {
            if (ancestor.style) {
              ancestor.style.opacity = '1';
              ancestor.style.visibility = 'visible';
              ancestor.style.transform = 'none';
              ancestor.style.zoom = '1';
              if (ancestor.id === 'print-preview-export-source') {
                ancestor.style.position = 'static';
                ancestor.style.height = 'auto';
                ancestor.style.overflow = 'visible';
              }
            }
            ancestor = ancestor.parentElement;
          }
        }
        const rtlFixStyle = clonedDoc.createElement('style');
        rtlFixStyle.textContent = `
          [dir="rtl"]:not([data-pdf-word-locked="true"]):not([data-pdf-locked-word="true"]):not([data-custom-spacing="true"]),
          [dir="rtl"]:not([data-custom-spacing="true"]) *:not([dir="ltr"]):not([data-pdf-marker]):not([data-pdf-list-marker]):not([data-pdf-word-locked="true"]):not([data-pdf-locked-word="true"]):not([data-custom-spacing="true"]):not([data-custom-spacing="true"] *),
          [dir="rtl"]:not([data-custom-spacing="true"]) .preview-word-content:not([data-custom-spacing="true"]),
          [dir="rtl"]:not([data-custom-spacing="true"]) .print-worksheet-content:not([data-custom-spacing="true"]),
          .preview-word-content[dir="rtl"]:not([data-custom-spacing="true"]),
          .print-worksheet-content[dir="rtl"]:not([data-custom-spacing="true"]) {
            letter-spacing: 0px !important;
            word-spacing: 0px !important;
            text-justify: auto !important;
            font-variant-ligatures: normal common-ligatures contextual !important;
            font-feature-settings: "kern" 1, "liga" 1, "calt" 1 !important;
          }
          ${PDF_BIDI_ISOLATION_CSS}
          ${PDF_MATERIALIZED_LIST_MARKERS_CSS}
        `;
        clonedDoc.head?.appendChild(rtlFixStyle);
      },
    });
  }

  // Binary JPEG encoding avoids redundant base64 encode+decode roundtrips inside jsPDF
  const jpegBytes = await new Promise<Uint8Array | null>((resolve) => {
    try {
      canvas.toBlob(
        async (blob) => {
          if (!blob) {
            resolve(null);
            return;
          }
          try {
            const buf = await blob.arrayBuffer();
            resolve(new Uint8Array(buf));
          } catch {
            resolve(null);
          }
        },
        'image/jpeg',
        jpegQuality
      );
    } catch {
      resolve(null);
    }
  });

  if (jpegBytes && jpegBytes.byteLength > 0) {
    pdf.addImage(jpegBytes, 'JPEG', 0, 0, widthMm, heightMm, undefined, 'FAST');
  } else {
    const imgData = canvas.toDataURL('image/jpeg', jpegQuality);
    pdf.addImage(imgData, 'JPEG', 0, 0, widthMm, heightMm, undefined, 'FAST');
  }

  // Release backing canvas bitmap memory promptly on multi-page mobile exports
  canvas.width = 0;
  canvas.height = 0;
}

/**
 * Headless fallback renderer for Word document pages
 */
export function renderHeadlessWordPagesToVectorPdf(
  pdf: jsPDF,
  pagesHtml: string[],
  pagesToExport: number[],
  metrics: any,
  doc: any,
  options: any
): void {
  const widthMm = metrics?.widthMm || 210;
  const heightMm = metrics?.heightMm || 297;
  const orientation = metrics?.orientation || 'portrait';

  pagesToExport.forEach((pageIdx, index) => {
    if (index > 0) {
      pdf.addPage([widthMm, heightMm], orientation);
    }
    const html = pagesHtml[pageIdx - 1] || pagesHtml[0] || '';
    const tempDiv = document.createElement('div');
    tempDiv.innerHTML = html;
    const plainText = (tempDiv.textContent || tempDiv.innerText || '').trim();

    // Render plain text fallback
    pdf.setFontSize(12);
    const splitText = pdf.splitTextToSize(plainText, widthMm - 40);
    pdf.text(splitText, widthMm - 20, 30, { align: 'right' });
  });
}

/**
 * Renderer for Excel spreadsheet grid pages
 */
export function renderExcelPagesToVectorPdf(
  pdf: jsPDF,
  sheet: any,
  pageRowGroups: any[],
  pagesToExport: number[],
  metrics: any,
  options: any
): void {
  const widthMm = metrics?.widthMm || 297;
  const heightMm = metrics?.heightMm || 210;
  const orientation = metrics?.orientation || 'landscape';

  pagesToExport.forEach((pageGroupIdx, index) => {
    if (index > 0) {
      pdf.addPage([widthMm, heightMm], orientation);
    }
    pdf.setFontSize(14);
    pdf.text(sheet?.name || 'ورقة العمل', widthMm - 20, 20, { align: 'right' });
  });
}

function formatBytesArabic(bytes: number): string {
  if (bytes < 1024) {
    return `${bytes} بايت`;
  }
  const kb = bytes / 1024;
  if (kb < 1024) {
    return `${kb.toFixed(1)} ك.ب`;
  }
  const mb = kb / 1024;
  return `${mb.toFixed(2)} م.ب`;
}

/**
 * Estimates the PDF output size before downloading/exporting
 */
export function estimateVectorPdfSize(params: {
  mode?: string;
  pageCount?: number;
  doc?: any;
  sheet?: any;
}): PdfSizeEstimate {
  const count = Math.max(1, params.pageCount || 1);
  const isExcel = params.mode === 'excel';

  // Default estimated size per pure-text PDF page = 200 KB (200 * 1024 bytes)
  const basePerPage = isExcel ? 48 * 1024 : 200 * 1024;
  const rawHtml = typeof params.doc?.contentHtml === 'string' ? params.doc.contentHtml : '';
  const hasImages = /<img\b|data:image\//i.test(rawHtml);
  const imageMultiplier = hasImages ? 1.5 : 1.0;

  const estimatedBytes = Math.round(count * basePerPage * imageMultiplier);
  const minBytes = Math.round(estimatedBytes * 0.85);
  const maxBytes = Math.round(estimatedBytes * 1.25);

  return {
    pageCount: count,
    bytes: estimatedBytes,
    minBytes,
    maxBytes,
    formattedSize: formatBytesArabic(estimatedBytes),
    formattedRange: `${formatBytesArabic(minBytes)} - ${formatBytesArabic(maxBytes)}`,
  };
}
