import { Capacitor } from '@capacitor/core';
import { WordDocumentState } from '../types';
import { isOfflineModeActive } from '../services/offlineModeManager';
import { normalizeHtmlFontFamilies } from './excelCalculations';
import {
  resolveWordDocumentMetrics,
  resolveWordEffectiveHeaderFooter,
  buildUnifiedWordContentCss,
  buildReferenceA4LayoutSpec,
  buildUnifiedAtPageCss,
  sanitizeWordHtmlForExportAndPreview,
  calculateUnifiedDocumentPagesWithMeta,
  computePageNumberMap,
  formatPageNumberLabel,
  ensureDocumentFontsLoaded,
  extractDocumentFontNames,
  enforcePdfExportRtlAndAlignment,
  UnifiedPaperMetrics,
} from './paperDimensions';
import { getPageBorderDecoratorHtml } from '../components/WordEditor/PageBorderDecorator';
import { resolvePageBackground } from './pageBackgroundConfig';
import { captureUnifiedWordA4PageCanvases } from './fileHandlers';

export interface PrintOptions {
  paperSize?: string;
  orientation?: 'portrait' | 'landscape';
  margins?: string;
  customMargins?: { top: number; bottom: number; left: number; right: number };
  colorMode?: 'color' | 'grayscale';
  showHeader?: boolean;
  showFooter?: boolean;
  headerText?: string;
  footerText?: string;
  watermarkText?: string;
  pageNumberFormat?: string;
  currentPage?: number;
  totalPages?: number;
  copies?: number;
  pageRangeMode?: 'all' | 'current' | 'custom';
  customPageRange?: string;
  duplexMode?: 'single' | 'duplex';
  precomputedPages?: string[];
  precomputedMetrics?: UnifiedPaperMetrics;
  skipFullHtml?: boolean;
}

function escapeHtmlText(text: string): string {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function parsePrintPageRange(rangeStr: string, totalPages: number): number[] {
  const pagesSet = new Set<number>();
  const parts = String(rangeStr || '').split(/[,;\s،]+/);
  for (const part of parts) {
    const trimmed = part.trim();
    if (!trimmed) continue;
    const rangeMatch = trimmed.match(/^(\d+)\s*(?:-|–|—|\.\.|:)\s*(\d+)$/);
    if (rangeMatch) {
      const s = parseInt(rangeMatch[1], 10);
      const e = parseInt(rangeMatch[2], 10);
      for (let i = Math.min(s, e); i <= Math.max(s, e); i++) {
        if (i >= 1 && i <= totalPages) pagesSet.add(i);
      }
    } else {
      const single = parseInt(trimmed, 10);
      if (!isNaN(single) && single >= 1 && single <= totalPages) pagesSet.add(single);
    }
  }
  const res = Array.from(pagesSet).sort((a, b) => a - b);
  return res.length > 0 ? res : Array.from({ length: totalPages }, (_, i) => i + 1);
}

const FALLBACK_GOOGLE_FONTS_LINK = `<link href="https://fonts.googleapis.com/css2?family=Amiri:ital,wght@0,400;0,700;1,400&family=Aref+Ruqaa:wght@400;700&family=Aref+Ruqaa+Ink:wght@400;700&family=Bad+Script&family=Cairo:wght@300;400;500;600;700;800;900&family=Caveat:wght@400..700&family=Dancing+Script:wght@400..700&family=Gulzar&family=Harmattan:wght@400;500;600;700&family=Homemade+Apple&family=Indie+Flower&family=Kalam:wght@300;400;700&family=Lateef:wght@400;600;700&family=Lemonada:wght@400;600;700&family=Marhey:wght@400;700&family=Noto+Naskh+Arabic:wght@400;600;700&family=Noto+Nastaliq+Urdu:wght@400;600;700&family=Patrick+Hand&family=Playpen+Sans+Arabic:wght@100..800&family=Reenie+Beanie&family=Shadows+Into+Light&family=Tajawal:wght@300;400;500;700;800;900&family=Vibes&display=swap" rel="stylesheet">`;

function collectParentFontLinksAndRules(): { linksHtml: string; fontFaceCss: string } {
  if (typeof document === 'undefined') {
    return {
      linksHtml: FALLBACK_GOOGLE_FONTS_LINK,
      fontFaceCss: '',
    };
  }

  const linkTags: string[] = [];
  const styleFontFaces: string[] = [];
  try {
    document.querySelectorAll('link[rel="stylesheet"], link[rel="preconnect"]').forEach((l) => {
      const href = l.getAttribute('href') || '';
      if (href.includes('fonts.googleapis.com') || href.includes('fonts.gstatic.com')) {
        linkTags.push(l.outerHTML);
      }
    });
  } catch {}

  try {
    for (const sheet of Array.from(document.styleSheets || [])) {
      let rules: CSSRuleList | undefined;
      try {
        rules = sheet.cssRules;
      } catch {
        continue;
      }
      if (!rules) continue;
      for (const rule of Array.from(rules)) {
        if (typeof CSSFontFaceRule !== 'undefined' && rule instanceof CSSFontFaceRule) {
          styleFontFaces.push(rule.cssText);
        }
      }
    }
  } catch {}

  if (linkTags.length === 0) {
    linkTags.push(FALLBACK_GOOGLE_FONTS_LINK);
  }

  return {
    linksHtml: linkTags.join('\n  '),
    fontFaceCss: styleFontFaces.join('\n'),
  };
}

/**
 * Constructs exact paginated sheets matching WordEditor & generateWordPdfBlob 1:1.
 */
export function buildUnifiedPrintWorksheetDomTree(
  wordDoc: WordDocumentState,
  options?: PrintOptions
): { container: HTMLElement; fullHtml: string } {
  const { showHeader, showFooter } = resolveWordEffectiveHeaderFooter(wordDoc, {
    showHeader: options?.showHeader,
    showFooter: options?.showFooter,
  });
    const baseMetrics =
      options?.precomputedMetrics ||
      resolveWordDocumentMetrics(wordDoc, {
        paperSize: options?.paperSize,
        orientation: options?.orientation,
        zoom: 100,
        margins: options?.margins,
        customMargins: options?.customMargins,
        showHeader,
        showFooter,
      });
    const unifiedMetrics = baseMetrics.zoom === 100 ? baseMetrics : { ...baseMetrics, zoom: 100 };
    const refLayout = buildReferenceA4LayoutSpec(unifiedMetrics);

  const isGrayscale = options?.colorMode === 'grayscale';
  const headerText = options?.headerText !== undefined ? options.headerText : (wordDoc.headerText || '');
  const footerText = options?.footerText !== undefined ? options.footerText : (wordDoc.footerText || '');
  const watermarkText = options?.watermarkText ?? wordDoc.watermarkText;
  const pageBgColor = resolvePageBackground(wordDoc).baseColor;
  const textColor = isGrayscale ? '#000000' : (wordDoc.textColor || '#000000');
  const direction = refLayout.direction;

  const allPagesHtml =
    options?.precomputedPages && options.precomputedPages.length > 0
      ? options.precomputedPages
      : calculateUnifiedDocumentPagesWithMeta(
          normalizeHtmlFontFamilies(sanitizeWordHtmlForExportAndPreview(wordDoc.contentHtml || '')),
          unifiedMetrics
        ).pages;
  const safePages = allPagesHtml.length > 0 ? allPagesHtml : ['<p><br></p>'];
  const totalPagesCount = Math.max(1, options?.totalPages || safePages.length);
  const pageNumberMap = computePageNumberMap(safePages, wordDoc);

  let selectedPageIndices = Array.from({ length: safePages.length }, (_, i) => i + 1);
  if (options?.pageRangeMode === 'current') {
    const curr = Math.min(Math.max(1, options.currentPage || wordDoc.currentPage || 1), safePages.length);
    selectedPageIndices = [curr];
  } else if (options?.pageRangeMode === 'custom' && options?.customPageRange) {
    selectedPageIndices = parsePrintPageRange(options.customPageRange, safePages.length);
  }

  const numberingPos = wordDoc.pageNumbering?.position || 'bottom-center';

  const worksheet = document.createElement('div');
  worksheet.className = 'unified-print-worksheet';
  worksheet.setAttribute('dir', direction);

  const buildPageNumberPillHtml = (label: string, pos: string, isTop: boolean) => {
    const posStyle = isTop
      ? (pos === 'top-center'
          ? 'position: absolute; left: 50%; transform: translateX(-50%);'
          : pos === 'top-left'
          ? 'margin-right: auto; margin-left: 4px;'
          : 'margin-right: 12px;')
      : (pos === 'bottom-center'
          ? 'position: absolute; left: 50%; transform: translateX(-50%);'
          : pos === 'bottom-left'
          ? 'margin-right: auto; margin-left: 4px;'
          : 'margin-right: 12px;');
    return `<div dir="${direction}" style="${posStyle} display: inline-flex; align-items: center; gap: 4px; font-weight: 700; color: #1d4ed8; font-size: 11px; flex-shrink: 0; background: rgba(241, 245, 249, 0.95); padding: 2px 10px; border-radius: 9999px; border: 1px solid rgba(203, 213, 225, 0.9); z-index: 20; white-space: nowrap; font-family: 'Cairo', sans-serif; unicode-bidi: isolate;">${escapeHtmlText(label)}</div>`;
  };

  selectedPageIndices.forEach((oneBasedPage, idx) => {
    const pageIndex = oneBasedPage - 1;
    const rawPageHtml = safePages[pageIndex] || '';
    const displayPageNum = pageNumberMap[pageIndex] || oneBasedPage;
    const borderDecoratorHtml = getPageBorderDecoratorHtml(wordDoc, displayPageNum, unifiedMetrics.widthCm, unifiedMetrics.heightCm);
    const formattedPageLabel = formatPageNumberLabel(pageIndex, totalPagesCount, wordDoc, pageNumberMap);
    const isLastSelected = idx === selectedPageIndices.length - 1;

    const sheetEl = document.createElement('section');
    sheetEl.className = 'print-page-sheet';
    sheetEl.setAttribute('dir', direction);
    sheetEl.style.position = 'relative';
    sheetEl.style.width = refLayout.widthCss;
    sheetEl.style.height = refLayout.heightCss;
    sheetEl.style.minHeight = refLayout.heightCss;
    sheetEl.style.maxHeight = refLayout.heightCss;
    sheetEl.style.backgroundColor = pageBgColor;
    sheetEl.style.color = textColor;
    sheetEl.style.boxSizing = 'border-box';
    sheetEl.style.border = 'none';
    sheetEl.style.padding = '0';
    sheetEl.style.margin = '0 auto';
    sheetEl.style.display = 'flex';
    sheetEl.style.flexDirection = 'column';
    sheetEl.style.justifyContent = 'flex-start';
    sheetEl.style.overflow = 'hidden';
    sheetEl.style.pageBreakAfter = isLastSelected ? 'auto' : 'always';
    (sheetEl.style as any).breakAfter = isLastSelected ? 'auto' : 'page';
    if (isGrayscale) {
      sheetEl.style.filter = 'grayscale(100%)';
    }

    const watermarkHtml = watermarkText ? `
      <div style="position: absolute; inset: 0; display: flex; align-items: center; justify-content: center; pointer-events: none; user-select: none; overflow: hidden; z-index: 0;">
        <span style="transform: rotate(-45deg); font-size: 72px; font-weight: 700; color: rgba(148, 163, 184, 0.35); font-family: serif; text-transform: uppercase; letter-spacing: 0.1em; white-space: nowrap;">
          ${escapeHtmlText(watermarkText)}
        </span>
      </div>
    ` : '';

    const topPageNumHtml =
      formattedPageLabel && numberingPos.startsWith('top')
        ? buildPageNumberPillHtml(formattedPageLabel, numberingPos, true)
        : '';
    const bottomPageNumHtml =
      formattedPageLabel && !numberingPos.startsWith('top')
        ? buildPageNumberPillHtml(formattedPageLabel, numberingPos, false)
        : '';

    const headerTopPadCm = unifiedMetrics.showBorders ? 0.35 : 0.15;
    const headerHtml = showHeader ? `
      <div style="width: 100%; height: ${unifiedMetrics.headerHeightCm}cm; min-height: ${unifiedMetrics.headerHeightCm}cm; max-height: ${unifiedMetrics.headerHeightCm}cm; padding-left: ${unifiedMetrics.marginsCm.left}cm; padding-right: ${unifiedMetrics.marginsCm.right}cm; padding-top: ${headerTopPadCm}cm; padding-bottom: 0.1cm; border-bottom: 1px solid transparent; box-sizing: border-box; position: relative; z-index: 12; flex-shrink: 0;">
        <div style="width: 100%; height: 100%; position: relative; display: flex; align-items: center; justify-content: space-between; overflow: hidden; padding: 0 4px;">
          <div style="flex: 1; overflow: hidden; white-space: nowrap; text-overflow: ellipsis; font-family: ${unifiedMetrics.capacity.fontFamily}; color: ${isGrayscale ? '#000000' : (wordDoc.textColor || '#1e293b')}; font-size: ${Math.max(10, unifiedMetrics.capacity.fontSizePt - 2)}pt; text-align: ${unifiedMetrics.capacity.textAlign}; direction: ${direction}; line-height: 1.5;">${escapeHtmlText(headerText || '')}</div>
          ${topPageNumHtml}
        </div>
      </div>
    ` : (topPageNumHtml ? `
      <div dir="${direction}" style="position: absolute; top: 2px; left: ${unifiedMetrics.marginsCm.left}cm; right: ${unifiedMetrics.marginsCm.right}cm; display: flex; align-items: center; justify-content: ${numberingPos === 'top-right' ? 'flex-start' : numberingPos === 'top-left' ? 'flex-end' : 'center'}; pointer-events: none; z-index: 20;">
        ${buildPageNumberPillHtml(formattedPageLabel, 'inline', true).replace(/position:\s*absolute;\s*left:\s*50%;\s*transform:\s*translateX\(-50%\);/i, '')}
      </div>
    ` : '');

    const footerHtml = showFooter ? `
      <div style="width: 100%; height: ${unifiedMetrics.footerHeightCm}cm; min-height: ${unifiedMetrics.footerHeightCm}cm; max-height: ${unifiedMetrics.footerHeightCm}cm; padding-left: ${unifiedMetrics.marginsCm.left}cm; padding-right: ${unifiedMetrics.marginsCm.right}cm; border-top: 1px solid transparent; box-sizing: border-box; position: relative; z-index: 12; flex-shrink: 0;">
        <div style="width: 100%; height: 100%; position: relative; display: flex; align-items: center; justify-content: space-between; overflow: hidden; padding: 0 12px;">
          <div style="flex: 1; overflow: hidden; white-space: nowrap; text-overflow: ellipsis; font-family: ${unifiedMetrics.capacity.fontFamily}; color: ${isGrayscale ? '#000000' : (wordDoc.textColor || '#475569')}; font-size: ${Math.max(10, unifiedMetrics.capacity.fontSizePt - 3)}pt; text-align: ${unifiedMetrics.capacity.textAlign}; direction: ${direction}; line-height: 1.5;">${escapeHtmlText(footerText || '')}</div>
          ${bottomPageNumHtml}
        </div>
      </div>
    ` : (bottomPageNumHtml ? `
      <div dir="${direction}" style="position: absolute; bottom: 2px; left: ${unifiedMetrics.marginsCm.left}cm; right: ${unifiedMetrics.marginsCm.right}cm; display: flex; align-items: center; justify-content: ${numberingPos === 'bottom-right' ? 'flex-start' : numberingPos === 'bottom-left' ? 'flex-end' : 'center'}; pointer-events: none; z-index: 20;">
        <div dir="${direction}" style="display: inline-flex; align-items: center; gap: 4px; font-weight: 700; color: #1d4ed8; font-size: 9.5px; background: rgba(241, 245, 249, 0.95); padding: 1px 8px; border-radius: 9999px; border: 1px solid rgba(203, 213, 225, 0.9); white-space: nowrap; font-family: 'Cairo', sans-serif; unicode-bidi: isolate;">${escapeHtmlText(formattedPageLabel)}</div>
      </div>
    ` : '');

    const bodyHeightCalc = refLayout.bodyHeightCss;
    const fontWeightNum = Math.min(900, Math.max(100, parseInt(refLayout.fontWeight || '400', 10) || 400));
    const weightStrokePx =
      fontWeightNum <= 400
        ? 0
        : Math.min(0.55, Math.round(((fontWeightNum - 400) / 500) * 0.55 * 100) / 100);
    const weightStrokeCss =
      weightStrokePx > 0
        ? ` -webkit-text-stroke: ${weightStrokePx}px currentColor; paint-order: stroke fill;`
        : '';
    sheetEl.innerHTML = `
      ${borderDecoratorHtml}
      ${watermarkHtml}
      ${headerHtml}
      <div dir="${direction}" class="print-worksheet-content max-w-none break-words" style="width: 100%; height: ${bodyHeightCalc}; min-height: ${bodyHeightCalc}; max-height: ${bodyHeightCalc}; padding-top: ${refLayout.paddingTopCss}; padding-bottom: ${refLayout.paddingBottomCss}; padding-left: ${refLayout.paddingLeftCss}; padding-right: ${refLayout.paddingRightCss}; box-sizing: border-box; overflow: hidden; position: relative; z-index: 10; flex-shrink: 0; color: ${textColor}; font-family: ${refLayout.fontFamily}; font-weight: ${refLayout.fontWeight}; font-variation-settings: 'wght' ${fontWeightNum};${weightStrokeCss} font-size: ${refLayout.fontSizePt}pt; line-height: ${refLayout.lineSpacing}; text-align: ${refLayout.textAlign}; direction: ${direction}; unicode-bidi: isolate; word-spacing: ${refLayout.wordSpacingCss}; letter-spacing: ${refLayout.letterSpacingCss}; font-variant-ligatures: normal common-ligatures contextual; font-feature-settings: 'kern' 1, 'liga' 1, 'calt' 1; overflow-wrap: break-word; word-break: normal; white-space: normal;">
        ${rawPageHtml}
      </div>
      ${footerHtml}
    `;

    // Strip any editable or interactive UI artifacts inside body without shifting layout
    sheetEl.querySelectorAll('[contenteditable], button, .no-print, .ui-floating-tools, .shape-selection-overlay, .shape-resize-handle, .image-selection-overlay, .image-resize-handle, [data-print-margin-guide="true"], [data-preview-guide="true"], [data-word-caret="1"]').forEach((el) => {
      if (
        el.tagName === 'BUTTON' ||
        el.classList.contains('no-print') ||
        el.classList.contains('ui-floating-tools') ||
        el.classList.contains('shape-selection-overlay') ||
        el.classList.contains('shape-resize-handle') ||
        el.classList.contains('image-selection-overlay') ||
        el.classList.contains('image-resize-handle') ||
        el.getAttribute('data-print-margin-guide') === 'true' ||
        el.getAttribute('data-preview-guide') === 'true' ||
        el.getAttribute('data-word-caret') === '1'
      ) {
        el.remove();
      } else {
        el.removeAttribute('contenteditable');
      }
    });

    const worksheetBody = sheetEl.querySelector('.print-worksheet-content') as HTMLElement | null;
    if (worksheetBody) {
      enforcePdfExportRtlAndAlignment(worksheetBody, direction, unifiedMetrics.capacity.textAlign);
    }

    worksheet.appendChild(sheetEl);
  });

  if (options?.skipFullHtml) {
    return { container: worksheet, fullHtml: '' };
  }

  const { linksHtml, fontFaceCss } = collectParentFontLinksAndRules();

  const fullHtml = `<!DOCTYPE html>
<html dir="${direction}" lang="ar">
<head>
  <meta charset="utf-8">
  <title>${escapeHtmlText(wordDoc.title || 'مستند وورد')}</title>
  ${linksHtml}
  <style>
    ${buildUnifiedAtPageCss(unifiedMetrics)}

    ${fontFaceCss}

    *, *::before, *::after {
      box-sizing: border-box;
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
    }

    html, body {
      margin: 0 !important;
      padding: 0 !important;
      background: ${pageBgColor} !important;
      color: ${textColor};
      font-family: ${refLayout.fontFamily};
      font-weight: ${refLayout.fontWeight};
      font-size: ${refLayout.fontSizePt}pt;
      line-height: ${refLayout.lineSpacing};
      direction: ${direction};
      text-align: ${refLayout.textAlign};
      letter-spacing: ${refLayout.letterSpacingCss};
      -webkit-text-size-adjust: 100% !important;
      text-size-adjust: 100% !important;
    }

    .unified-print-worksheet {
      width: 100%;
      margin: 0;
      padding: 0;
    }

    .print-page-sheet {
      width: ${refLayout.widthCss};
      height: ${refLayout.heightCss};
      margin: 0 auto;
      position: relative;
      border: none;
      overflow: hidden;
      page-break-inside: avoid;
      break-inside: avoid;
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
    }

    @media print {
      html, body {
        width: ${refLayout.widthCss} !important;
        margin: 0 !important;
        padding: 0 !important;
        background: transparent !important;
      }
      .print-page-sheet {
        margin: 0 !important;
        box-shadow: none !important;
        border: none !important;
      }
    }

    ${buildUnifiedWordContentCss('.print-worksheet-content', unifiedMetrics)}

    .print-worksheet-content table:not([style*="border: none"]):not([style*="border:none"]) {
      border: 1px solid #cbd5e1;
    }
    .print-worksheet-content td:not([style*="border"]),
    .print-worksheet-content th:not([style*="border"]) {
      border: 1px solid #cbd5e1;
      padding: 6px;
    }
    .print-worksheet-content tr {
      break-inside: avoid !important;
      page-break-inside: avoid !important;
    }
    .no-print, button {
      display: none !important;
    }
  </style>
</head>
<body>
  ${worksheet.outerHTML}
</body>
</html>`;

  return { container: worksheet, fullHtml };
}

/**
 * Dedicated Custom Print Handler (دالة طباعة مخصصة)
 * Ensures Arabic fonts are fully loaded before paginating & rendering, then waits for iframe font & image readiness before printing.
 */
export async function customDocumentPrintHandler(
  wordDoc: WordDocumentState,
  options?: PrintOptions
): Promise<boolean> {
  try {
    const docFontNames = extractDocumentFontNames(wordDoc);
    await Promise.all([
      ensureDocumentFontsLoaded(docFontNames, 2500).catch(() => {}),
      typeof document !== 'undefined' && document.fonts?.ready ? document.fonts.ready.catch(() => {}) : Promise.resolve(),
    ]);

    const unifiedMetrics = resolveWordDocumentMetrics(wordDoc, {
      paperSize: options?.paperSize,
      orientation: options?.orientation,
      zoom: 100,
      margins: options?.margins,
      customMargins: options?.customMargins,
    });
    const refLayout = buildReferenceA4LayoutSpec(unifiedMetrics);

    const capturedPages = await captureUnifiedWordA4PageCanvases(wordDoc, options as any);
    const pagesImgHtml = capturedPages.map(({ canvas }) => {
      const dataUrl = canvas.toDataURL('image/jpeg', 0.95);
      return `<div style="width: ${unifiedMetrics.widthMm}mm; height: ${unifiedMetrics.heightMm}mm; page-break-after: always; break-after: page; margin: 0; padding: 0; overflow: hidden; box-sizing: border-box;"><img src="${dataUrl}" style="width: 100%; height: 100%; display: block; object-fit: cover;" /></div>`;
    }).join('');

    const escapeHtml = (str: string) => str.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    const fullHtml = `<!DOCTYPE html>
<html dir="rtl" lang="ar">
<head>
  <meta charset="utf-8">
  <title>${escapeHtml(wordDoc.title || 'مستند')}</title>
  <style>
    @page { size: ${unifiedMetrics.widthMm}mm ${unifiedMetrics.heightMm}mm; margin: 0; }
    body { margin: 0; padding: 0; background: white; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  </style>
</head>
<body>
  ${pagesImgHtml}
</body>
</html>`;

    const androidPrintBridge = (window as unknown as {
      AndroidPrintBridge?: { printHtml?: (html: string, title: string) => void };
    }).AndroidPrintBridge;

    if (Capacitor.isNativePlatform() && androidPrintBridge && typeof androidPrintBridge.printHtml === 'function') {
      try {
        androidPrintBridge.printHtml(fullHtml, wordDoc.title || 'مستند_وورد');
        return true;
      } catch (bridgeErr) {
        console.warn('AndroidPrintBridge notice (falling back to iframe):', bridgeErr);
      }
    }

    return await new Promise<boolean>((resolve) => {
      const iframe = document.createElement('iframe');
      iframe.style.position = 'fixed';
      iframe.style.left = '-99999px';
      iframe.style.top = '0';
      iframe.style.width = refLayout.widthCss;
      iframe.style.height = refLayout.heightCss;
      iframe.style.border = '0';
      iframe.style.visibility = 'hidden';
      iframe.style.pointerEvents = 'none';
      iframe.setAttribute('aria-hidden', 'true');
      document.body.appendChild(iframe);

      const iframeDoc = iframe.contentWindow?.document;
      if (!iframeDoc) {
        if (document.body.contains(iframe)) document.body.removeChild(iframe);
        window.print();
        resolve(true);
        return;
      }

      let triggered = false;
      const triggerPrint = async () => {
        if (triggered) return;
        triggered = true;
        try {
          const iWin = iframe.contentWindow;
          const iDoc = iWin?.document;
          if (iDoc?.fonts && !isOfflineModeActive() && !Capacitor.isNativePlatform()) {
            const loadPromises: Promise<any>[] = [];
            if (typeof iDoc.fonts.load === 'function') {
              const targetFamilies = new Set<string>();
              docFontNames.forEach((f) => {
                f.split(',').forEach((part) => {
                  const clean = part.replace(/['"]/g, '').trim();
                  if (clean && !/^(sans-serif|serif|monospace|cursive|system-ui|inherit|initial|unset)$/i.test(clean)) {
                    targetFamilies.add(clean);
                  }
                });
              });
              targetFamilies.forEach((clean) => {
                loadPromises.push(iDoc.fonts.load(`400 14pt "${clean}"`).catch(() => {}));
                loadPromises.push(iDoc.fonts.load(`500 14pt "${clean}"`).catch(() => {}));
                loadPromises.push(iDoc.fonts.load(`700 14pt "${clean}"`).catch(() => {}));
              });
            }
            if (iDoc.fonts.ready) {
              loadPromises.push(iDoc.fonts.ready.catch(() => {}));
            }
            await Promise.race([
              Promise.all(loadPromises),
              new Promise((r) => setTimeout(r, 1800)),
            ]);
          }
          if (iDoc) {
            const imgs = Array.from(iDoc.querySelectorAll('img')).filter((img) => !img.complete);
            if (imgs.length > 0) {
              await Promise.race([
                Promise.all(
                  imgs.map(
                    (img) =>
                      new Promise<void>((res) => {
                        img.addEventListener('load', () => res(), { once: true });
                        img.addEventListener('error', () => res(), { once: true });
                      })
                  )
                ),
                new Promise((r) => setTimeout(r, 1200)),
              ]);
            }
          }
          if (iWin && typeof iWin.requestAnimationFrame === 'function') {
            await new Promise<void>((res) =>
              iWin.requestAnimationFrame(() => iWin.requestAnimationFrame(() => res()))
            );
          }
          iWin?.focus();
          iWin?.print();
        } catch (printErr) {
          console.warn('Iframe print error, falling back to window.print():', printErr);
          window.print();
        }

        setTimeout(() => {
          if (document.body.contains(iframe)) {
            document.body.removeChild(iframe);
          }
          resolve(true);
        }, 3000);
      };

      iframe.onload = () => {
        void triggerPrint();
      };

      iframeDoc.open();
      iframeDoc.write(fullHtml);
      iframeDoc.close();

      if (iframeDoc.readyState === 'complete') {
        void triggerPrint();
      } else {
        setTimeout(() => {
          void triggerPrint();
        }, 1200);
      }
    });
  } catch (err) {
    console.error('Critical print handler error:', err);
    window.print();
    return false;
  }
}
