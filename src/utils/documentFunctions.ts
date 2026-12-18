import { WordDocumentState } from '../types';

export function calculateDocumentPaperDimensions(
  paperSizeOrState: any = 'A4',
  orientation: 'portrait' | 'landscape' = 'portrait',
  customDims?: { widthMm?: number; heightMm?: number }
) {
  let pSize = 'A4';
  let orient = orientation;
  let cDims = customDims;

  if (typeof paperSizeOrState === 'object' && paperSizeOrState !== null) {
    pSize = paperSizeOrState.paperSize || 'A4';
    orient = paperSizeOrState.orientation || 'portrait';
    cDims = paperSizeOrState.customPaperDimensions;
  } else if (typeof paperSizeOrState === 'string') {
    pSize = paperSizeOrState;
  }

  const isLandscape = orient === 'landscape';
  let widthMm = pSize === 'A4' ? 210 : pSize === 'Letter' ? 215.9 : pSize === 'A5' ? 148 : 210;
  let heightMm = pSize === 'A4' ? 297 : pSize === 'Letter' ? 279.4 : pSize === 'A5' ? 210 : 297;
  if (cDims?.widthMm) widthMm = cDims.widthMm;
  if (cDims?.heightMm) heightMm = cDims.heightMm;

  if (isLandscape) {
    const temp = widthMm;
    widthMm = heightMm;
    heightMm = temp;
  }

  const pxPerMm = 96 / 25.4;
  const widthPx = Math.round(widthMm * pxPerMm);
  const heightPx = Math.round(heightMm * pxPerMm);

  return {
    width: `${widthPx}px`,
    height: `${heightPx}px`,
    rawWidth: widthPx,
    rawHeight: heightPx,
    minHeight: `${heightPx}px`,
    isLandscape,
    widthCm: widthMm / 10,
    heightCm: heightMm / 10,
  };
}

export function setDocumentOrientation(_orientation: 'portrait' | 'landscape') {}

export function updateHeaderFooterSettings(_settings: any) {}

export function toggleHeaderFooterVisibility(_visible: boolean) {}

export function calculateRulerMetrics(width: number = 794, height: number = 1123, _docState?: any) {
  return {
    pageWidthPx: width,
    pageHeightPx: height,
    marginsPx: { top: 96, bottom: 96, left: 96, right: 96 },
    headerHeightPx: 48,
    footerHeightPx: 48,
  };
}


export function exportDocumentToPdf(_editorEl: HTMLElement | null, _docTitle: string = 'document') {
  import('./printHandler').then(({ customDocumentPrintHandler }) => {
    void customDocumentPrintHandler({
      title: _docTitle,
      contentHtml: _editorEl?.innerHTML || '<p><br></p>',
    } as WordDocumentState);
  }).catch(() => {
    window.print();
  });
}

export function triggerPrintPreview(docState: WordDocumentState) {
  import('./printHandler').then(({ customDocumentPrintHandler }) => {
    void customDocumentPrintHandler(docState);
  }).catch(() => {
    window.print();
  });
}
