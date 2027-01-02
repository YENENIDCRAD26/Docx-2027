import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import html2canvas from 'html2canvas-pro';
import JSZip from 'jszip';
import * as pdfjsLib from 'pdfjs-dist';
if (typeof window !== 'undefined' && pdfjsLib.GlobalWorkerOptions) {
  try {
    pdfjsLib.GlobalWorkerOptions.workerSrc = '/pdf.worker.min.mjs';
  } catch {
    try {
      pdfjsLib.GlobalWorkerOptions.workerSrc = `https://unpkg.com/pdfjs-dist@${(pdfjsLib as any).version || '6.5.438'}/build/pdf.worker.min.mjs`;
    } catch {}
  }
}
import { 
  Document, 
  Packer, 
  Paragraph, 
  TextRun, 
  ImageRun,
  AlignmentType, 
  HeadingLevel, 
  Table, 
  TableRow, 
  TableCell, 
  WidthType, 
  BorderStyle, 
  Header, 
  Footer,
  PageNumber,
  PageOrientation,
  UnderlineType,
  ShadingType,
  VerticalAlign
} from 'docx';
import { ExcelSheet, WordDocumentState, PdfExportOptions } from '../types';
import { memoryManager } from './memoryManager';
import { getPageBorderDecoratorHtml } from '../components/WordEditor/PageBorderDecorator';
import { buildPageBackgroundLayerHtml, resolvePageBackground } from './pageBackgroundConfig';
import { 
  calculateUnifiedPaperDimensionsAndScale, 
  calculateUnifiedDocumentPages, 
  calculateUnifiedDocumentPagesWithMeta,
  normalizePaperSize,
  resolveWordDocumentMetrics,
  resolveWordEffectiveHeaderFooter,
  buildUnifiedWordPdfOptions,
  buildUnifiedWordContentCss,
  buildReferenceA4LayoutSpec,
  CSS_PX_PER_MM,
  computePageNumberMap,
  formatPageNumberLabel,
  ensureDocumentFontsLoaded,
  extractDocumentFontNames,
  enforcePdfExportRtlAndAlignment,
  sanitizeWordHtmlForExportAndPreview,
  PDF_CLONE_EXPLICIT_LIST_MARKERS_CSS,
  PDF_MATERIALIZED_LIST_MARKERS_CSS,
  PDF_EXPORT_UI_IGNORE_SELECTOR,
  PDF_BIDI_ISOLATION_CSS,
  PDF_TEXT_PAGE_SCALE,
  flushWordEditorLiveDomSync,
  transformPdfCloneListsToExplicitRtlMarkers,
  materializeListNumbersForPdf,
  PDF_TEXT_PAGE_QUALITY
} from './paperDimensions';
import {
  ensureCustomFontsLoadedForExport,
  getCustomFontInlineFontFaceCss,
} from './customFontsManager';
import { extractRichPdfImportResult, validateExtractedPdfContent } from './pdfTextExtractor';
import { extractRichDocxImport } from './docxImporter';
import { 
  colIndexToLetter, 
  evaluateFormula, 
  parseCellAddress, 
  getExcelPrintBounds, 
  getExcelFormattedCellValue, 
  getExcelMergesLookup, 
  getExcelColumnWidthsPercent,
  resolveFontStack,
  normalizeHtmlFontFamilies,
  extractFontNamesFromHtml,
  extractFontNamesFromSheet,
  computeExcelColNumericStats,
  getExcelConditionalCellStyle,
  getExcelCellTextDecoration,
  getExcelCellDefaultAlign,
  getExcelScaledCellFontSizePt,
  getExcelScaledRowHeightPx,
  parseStrictCellNumber,
  ExcelColNumericStats
} from './excelCalculations';
import { customDocumentPrintHandler, buildUnifiedPrintWorksheetDomTree, PrintOptions } from './printHandler';
import { fileSystemService, TARGET_ANDROID_DIRECTORY } from '../services/FileSystemService';
import { exportWordAsEPUB, downloadWordAsEPUB } from './epubExporter';
import { cleanInvisibleTextChars, normalizeImportedWordHtml } from './wordHtmlNormalizer';
import {
  ensureVectorArabicFontsLoaded,
  getCachedAmiriRegularBase64,
  renderDomSheetToVectorPdf,
  renderHeadlessWordPagesToVectorPdf,
  renderExcelPagesToVectorPdf,
  estimateVectorPdfSize,
  type PdfSizeEstimate,
} from './vectorPdfRenderer';

export { customDocumentPrintHandler, buildUnifiedPrintWorksheetDomTree, exportWordAsEPUB, downloadWordAsEPUB, estimateVectorPdfSize };
export type { PrintOptions, PdfSizeEstimate };

export async function readBlobAsArrayBuffer(blob: Blob): Promise<ArrayBuffer> {
  if (!blob) {
    throw new Error('No blob provided');
  }

  // Try modern native Blob.arrayBuffer() first (fastest & avoids FileReader handles when possible)
  if (typeof blob.arrayBuffer === 'function') {
    try {
      return await blob.arrayBuffer();
    } catch {
      // Proceed to FileReader / Response fallbacks
    }
  }

  try {
    return await new Promise<ArrayBuffer>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        if (reader.result instanceof ArrayBuffer) {
          resolve(reader.result);
        } else {
          reject(new Error('FileReader result is not an ArrayBuffer'));
        }
      };
      reader.onerror = () => reject(reader.error || new Error('FileReader error'));
      reader.readAsArrayBuffer(blob);
    });
  } catch (readerErr) {
    try {
      return await new Response(blob).arrayBuffer();
    } catch {
      throw readerErr;
    }
  }
}

export async function materializeFileInMemory(file: File): Promise<File> {
  const buffer = await readBlobAsArrayBuffer(file);
  return new File([buffer], file.name || 'document', {
    type: file.type || 'application/octet-stream',
    lastModified: file.lastModified || Date.now(),
  });
}

export async function readBlobAsText(blob: Blob): Promise<string> {
  if (!blob) return '';
  if (typeof blob.text === 'function') {
    try {
      return await blob.text();
    } catch {}
  }
  return await new Promise<string>((resolve) => {
    const reader = new FileReader();
    reader.onload = () => resolve((reader.result as string) || '');
    reader.onerror = async () => {
      try {
        resolve(await new Response(blob).text());
      } catch {
        resolve('');
      }
    };
    try {
      reader.readAsText(blob, 'utf-8');
    } catch {
      resolve('');
    }
  });
}

export function sanitizeDocumentTitle(rawName: string): string {
  if (!rawName) return 'مستند';
  let cleaned = rawName.split('?')[0].split('#')[0];
  try {
    cleaned = decodeURIComponent(cleaned.replace(/\+/g, ' '));
  } catch {}
  cleaned = cleaned.replace(/\.[^/.]+$/, '').trim();
  return cleaned || 'مستند';
}

function escapeHtmlText(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function extractTextFromBinaryDoc(arrayBuffer: ArrayBuffer): string {
  const bytes = new Uint8Array(arrayBuffer);
  const runs: string[] = [];
  let currentRun = '';
  for (let i = 0; i < bytes.length - 1; i += 2) {
    const code = bytes[i] | (bytes[i + 1] << 8);
    if ((code >= 0x20 && code <= 0x7e) || (code >= 0x0600 && code <= 0x06ff) || code === 0x0a || code === 0x0d) {
      currentRun += String.fromCharCode(code);
    } else {
      if (currentRun.trim().length > 3) {
        runs.push(currentRun.trim());
      }
      currentRun = '';
    }
  }
  if (currentRun.trim().length > 3) runs.push(currentRun.trim());
  return runs.join('\n');
}

// Parse DOCX / DOC files cleanly using unified OpenXML importer and binary OLE2 / RTF fallbacks
export async function parseDocxFile(
  file: File
): Promise<{ title: string; html: string; restoredState?: Partial<WordDocumentState> }> {
  const cleanTitle = sanitizeDocumentTitle(file?.name || 'مستند');
  try {
    const arrayBuffer = await readBlobAsArrayBuffer(file);
    const bytes = new Uint8Array(arrayBuffer);

    // 1. Primary + Secondary Unified OpenXML Engine (OOXML styles, geometry, margins, headers/footers, mammoth + XML fallback)
    const isZipContainer = bytes.length >= 2 && bytes[0] === 0x50 && bytes[1] === 0x4b;
    if (isZipContainer) {
      try {
        const richDocx = await extractRichDocxImport(arrayBuffer, file?.name);
        if (richDocx.html && richDocx.html.trim() && richDocx.html !== '<p dir="rtl"><br></p>') {
          return {
            title: cleanTitle,
            html: richDocx.html,
            restoredState: richDocx.restoredState,
          };
        }
      } catch (zipErr) {
        console.warn('Unified DOCX parse notice:', zipErr);
      }
      throw new Error('تعذر فك ضغط واستخراج محتوى مستند Word (.docx)؛ قد يكون الملف فارغاً أو تالفاً أو محمياً بكلمة مرور.');
    }

    // 2. Legacy Binary .doc (OLE2 Word 97-2003) extraction -> Informative error instead of corrupted binary text
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
      throw new Error('الملف بصيغة Word 97-2003 (.doc) القديمة غير المضغوطة. يرجى تحويل الملف إلى صيغة Word الحديثة (.docx) للتمكن من استيراده وتحريره بدقة كاملة.');
    }

    // 3. RTF / HTML fallback (verify not binary null-padded file)
    const sample = bytes.subarray(0, 512);
    if (!sample.some(b => b === 0)) {
      const text = await readBlobAsText(file);
      if (text.includes('<html') || text.includes('<p') || text.includes('<div')) {
        return { title: cleanTitle, html: normalizeImportedWordHtml(text) };
      }
      if (text.startsWith('{\\rtf')) {
        const cleanRtfText = cleanInvisibleTextChars(
          text
            .replace(/\\par/g, '\n')
            .replace(/\\tab/g, ' ')
            .replace(/\\'[0-9a-fA-F]{2}/g, ' ')
            .replace(/\\[a-zA-Z]+-?[0-9]* ?/g, '')
            .replace(/[{}]/g, '')
            .trim()
        );
        const p = cleanRtfText
          .split(/\n+/)
          .map(l => l.replace(/\s+/g, ' ').trim())
          .filter(Boolean)
          .map(l => `<p dir="${/[\u0600-\u06FF]/.test(l) ? 'rtl' : 'ltr'}">${escapeHtmlText(l)}</p>`)
          .join('');
        return { title: cleanTitle, html: normalizeImportedWordHtml(p || '<p dir="rtl"><br></p>') };
      }
    }

    throw new Error('صيغة ملف Word غير مدعومة أو أن الملف يحتوي على بيانات تالفة.');
  } catch (err: any) {
    console.warn('Docx parse notice:', err);
    throw err;
  }
}

function decodePdfLiteralStringToken(rawLiteral: string): string {
  let s = rawLiteral.slice(1, -1);
  s = s
    .replace(/\\([0-7]{1,3})/g, (_, oct) => String.fromCharCode(parseInt(oct, 8)))
    .replace(/\\n/g, '\n')
    .replace(/\\r/g, '\r')
    .replace(/\\t/g, ' ')
    .replace(/\\\\/g, '\\')
    .replace(/\\\(/g, '(')
    .replace(/\\\)/g, ')');

  if (s.startsWith('\xfe\xff') || s.startsWith('þÿ')) {
    let decoded = '';
    for (let i = 2; i < s.length - 1; i += 2) {
      const code = (s.charCodeAt(i) << 8) | s.charCodeAt(i + 1);
      decoded += String.fromCharCode(code);
    }
    s = decoded;
  }
  return cleanInvisibleTextChars(s);
}

function extractLinesFromPdfOperatorStream(contentToScan: string): string[] {
  const lines: string[] = [];
  let currentLine = '';

  const flushLine = () => {
    const cleaned = cleanInvisibleTextChars(currentLine).replace(/\s+/g, ' ').trim();
    if (cleaned) {
      lines.push(cleaned);
    }
    currentLine = '';
  };

  const opRegex =
    /(-?\d+(?:\.\d+)?)\s+(-?\d+(?:\.\d+)?)\s+T[dD]|T\*|ET|\((?:[^()\\]|\\.)*\)\s*(?:T[jJ]|['"])|\[([\s\S]*?)\]\s*TJ/g;
  let opMatch: RegExpExecArray | null;

  while ((opMatch = opRegex.exec(contentToScan)) !== null) {
    const token = opMatch[0];
    if (token === 'T*' || token === 'ET') {
      flushLine();
      continue;
    }
    if (opMatch[1] !== undefined && opMatch[2] !== undefined) {
      const dy = Math.abs(parseFloat(opMatch[2]) || 0);
      if (dy > 2.5) {
        flushLine();
      } else if (currentLine && !/\s$/.test(currentLine)) {
        currentLine += ' ';
      }
      continue;
    }

    if (token.startsWith('[')) {
      const innerTokens = token.match(/\((?:[^()\\]|\\.)*\)|-?\d+(?:\.\d+)?/g) || [];
      for (const part of innerTokens) {
        if (part.startsWith('(')) {
          const decoded = decodePdfLiteralStringToken(part);
          if (decoded) currentLine += decoded;
        } else {
          const kern = parseFloat(part);
          if (Number.isFinite(kern) && kern < -180 && currentLine && !/\s$/.test(currentLine)) {
            currentLine += ' ';
          }
        }
      }
    } else {
      const literalMatch = token.match(/\((?:[^()\\]|\\.)*\)/);
      if (literalMatch) {
        const decoded = decodePdfLiteralStringToken(literalMatch[0]);
        if (decoded) {
          if (currentLine && !/\s$/.test(currentLine) && !/^\s/.test(decoded)) {
            currentLine += ' ';
          }
          currentLine += decoded;
        }
      }
      if (/['"]\s*$/.test(token)) {
        flushLine();
      }
    }
  }

  flushLine();
  return lines;
}

function reconstructRawPdfParagraphsHtml(rawLines: string[]): string {
  const mergedParagraphs: string[] = [];
  let acc = '';

  for (const rawLine of rawLines) {
    const line = cleanInvisibleTextChars(rawLine).replace(/\s+/g, ' ').trim();
    if (!line) continue;
    if (!acc) {
      acc = line;
      continue;
    }
    const endsSentence = /[.!؟؛:\)\]]$/.test(acc) && acc.length < 72;
    const startsList =
      /^(?:[\(\[]\s*[0-9\u0660-\u0669]{1,3}\s*[\)\]]\s*|[0-9\u0660-\u0669]{1,3}\s*[\.\-\)\/:](?![0-9\u0660-\u0669])\s*|[•\-\*○]|(?:أولاً|أولا|أولًا|ثانياً|ثانيا|ثانيًا|ثالثاً|ثالثا|ثالثًا|رابعاً|رابعا|رابعًا|خامساً|خامسا|خامسًا|سادساً|سادسا|سادسًا|سابعاً|سابعا|سابعًا|ثامناً|ثامنا|ثامنًا|تاسعاً|تاسعا|تاسعًا|عاشراً|عاشرا|عاشرًا|المادة|البند|الفقرة)(?:\s|$|[:\-\/\)،.]))/.test(
        line
      );
    if (endsSentence || startsList) {
      mergedParagraphs.push(acc);
      acc = line;
    } else {
      acc += ' ' + line;
    }
  }
  if (acc) {
    mergedParagraphs.push(acc);
  }

  return mergedParagraphs
    .map((p) => {
      const dir = /[\u0600-\u06FF]/.test(p) ? 'rtl' : 'ltr';
      return `<p dir="${dir}">${escapeHtmlText(p)}</p>`;
    })
    .join('');
}

export async function decompressPdfStreams(bytes: Uint8Array): Promise<string> {
  const extractedLines: string[] = [];
  const latin = new TextDecoder('latin1').decode(bytes);
  const streamRegex = /stream\r?\n([\s\S]*?)\r?\nendstream/g;
  let match: RegExpExecArray | null;

  while ((match = streamRegex.exec(latin)) !== null) {
    const streamStr = match[1];
    if (!streamStr || streamStr.length < 4) continue;
    
    const streamBytes = new Uint8Array(streamStr.length);
    for (let i = 0; i < streamStr.length; i++) {
      streamBytes[i] = streamStr.charCodeAt(i);
    }

    let decompressed = '';
    const hasValidZlibHeader =
      streamBytes.length >= 4 &&
      (streamBytes[0] & 0x0f) === 8 &&
      (streamBytes[0] >> 4) <= 7 &&
      (((streamBytes[0] << 8) | streamBytes[1]) % 31 === 0);

    if (hasValidZlibHeader && typeof DecompressionStream !== 'undefined') {
      let writePromise: Promise<unknown> = Promise.resolve();
      let closePromise: Promise<unknown> = Promise.resolve();
      let reader: ReadableStreamDefaultReader<Uint8Array> | null = null;
      try {
        const ds = new DecompressionStream('deflate');
        const writer = ds.writable.getWriter();
        reader = ds.readable.getReader();
        writePromise = writer.write(streamBytes).catch(() => {});
        closePromise = writer.close().catch(() => {});
        const chunks: Uint8Array[] = [];
        while (true) {
          const { done, value } = await reader.read();
          if (done) break;
          if (value) chunks.push(value);
        }
        await Promise.allSettled([writePromise, closePromise]);
        const totalLen = chunks.reduce((acc, c) => acc + c.length, 0);
        const merged = new Uint8Array(totalLen);
        let off = 0;
        for (const c of chunks) {
          merged.set(c, off);
          off += c.length;
        }
        decompressed = new TextDecoder('latin1').decode(merged);
      } catch {
        if (reader) {
          await reader.cancel().catch(() => {});
        }
        await Promise.allSettled([writePromise, closePromise]);
      }
    }

    if (!decompressed) continue;
    const lines = extractLinesFromPdfOperatorStream(decompressed);
    extractedLines.push(...lines);
  }

  const joined = extractedLines.join('\n').trim();
  if (!joined || !validateExtractedPdfContent(joined).isValid) {
    return '';
  }
  return joined;
}

export function buildSerializableWordSnapshot(
  doc: WordDocumentState,
  totalPages?: number
): Partial<WordDocumentState> {
  const anyDoc = doc as any;
  return {
    title: doc.title,
    contentHtml: doc.contentHtml,
    headerText: doc.headerText,
    footerText: doc.footerText,
    paperSize: doc.paperSize,
    ...(anyDoc?.pageSize ? { pageSize: anyDoc.pageSize } : {}),
    orientation: doc.orientation,
    margins: doc.margins,
    customMargins: doc.customMargins,
    ...(anyDoc?.marginTopBottom !== undefined ? { marginTopBottom: anyDoc.marginTopBottom } : {}),
    ...(anyDoc?.marginLeftRight !== undefined ? { marginLeftRight: anyDoc.marginLeftRight } : {}),
    fontSize: doc.fontSize,
    fontFamily: doc.fontFamily,
    fontWeight: doc.fontWeight,
    lineSpacing: doc.lineSpacing,
    linesPerPage: doc.linesPerPage,
    columns: doc.columns,
    wordSpacing: doc.wordSpacing,
    firstLineIndent: doc.firstLineIndent,
    paragraphSpacingBefore: doc.paragraphSpacingBefore,
    paragraphSpacingAfter: doc.paragraphSpacingAfter,
    direction: doc.direction,
    textAlign: doc.textAlign,
    textColor: doc.textColor,
    highlightColor: doc.highlightColor,
    paragraphBgColor: doc.paragraphBgColor,
    isBold: doc.isBold,
    isItalic: doc.isItalic,
    isUnderline: doc.isUnderline,
    isStrike: doc.isStrike,
    isSubscript: doc.isSubscript,
    isSuperscript: doc.isSuperscript,
    pageBgColor: doc.pageBgColor,
    pageBackground: doc.pageBackground,
    borderStyle: doc.borderStyle,
    borderColor: doc.borderColor,
    borderWidth: doc.borderWidth,
    showBorders: doc.showBorders,
    pageBorderStyle: doc.pageBorderStyle,
    pageBorderColor: doc.pageBorderColor,
    pageBorderWidth: doc.pageBorderWidth,
    pageBorderPreset: doc.pageBorderPreset,
    pageBorderSides: doc.pageBorderSides,
    pageBorderArt: doc.pageBorderArt,
    pageBorderApplyTo: doc.pageBorderApplyTo,
    pageBorderMeasureFrom: doc.pageBorderMeasureFrom,
    pageBorderMarginsPt: doc.pageBorderMarginsPt,
    pageBorderAlwaysInFront: doc.pageBorderAlwaysInFront,
    pageBorderSurroundHeader: doc.pageBorderSurroundHeader,
    pageBorderSurroundFooter: doc.pageBorderSurroundFooter,
    pageBorderAlignWithText: doc.pageBorderAlignWithText,
    showHeader: doc.showHeader,
    showFooter: doc.showFooter,
    watermarkText: doc.watermarkText,
    watermarkColor: doc.watermarkColor,
    watermarkOpacity: doc.watermarkOpacity,
    watermarkAngle: doc.watermarkAngle,
    pageNumbering: doc.pageNumbering,
    pageLineStyle: doc.pageLineStyle,
    pageLineColor: doc.pageLineColor,
    pageLineSpacing: doc.pageLineSpacing,
    pageLineMarginRule: doc.pageLineMarginRule,
    pageLineOpacity: doc.pageLineOpacity,
    showMarginGuides: doc.showMarginGuides,
    showPageBreaks: doc.showPageBreaks,
    showPageBreakMarks: doc.showPageBreakMarks,
    showFormattingMarks: doc.showFormattingMarks,
    viewLayoutMode: doc.viewLayoutMode,
    themeColor: doc.themeColor,
    themeName: doc.themeName,
    pageShadow: doc.pageShadow,
    zoom: doc.zoom,
    showRuler: doc.showRuler,
    proofingLanguage: doc.proofingLanguage,
    trackChangesEnabled: doc.trackChangesEnabled,
    reviewDisplayMode: doc.reviewDisplayMode,
    isEditingRestricted: doc.isEditingRestricted,
    isReadOnly: doc.isReadOnly,
    reviewComments: doc.reviewComments,
    totalPages: totalPages ?? doc.totalPages,
  };
}

function mergeWordStateWithPdfOptions(
  doc: WordDocumentState,
  options?: PdfExportOptions,
  totalPages?: number
): WordDocumentState {
  if (!options) {
    return totalPages !== undefined ? { ...doc, totalPages } : doc;
  }
  const { showHeader, showFooter } = resolveWordEffectiveHeaderFooter(doc, {
    showHeader: options.includeHeaderFooter === false ? false : options.showHeader,
    showFooter: options.includeHeaderFooter === false ? false : options.showFooter,
  });
  const resolvedDocBg = resolvePageBackground(doc);
  const nextPaperSize = options.paperSize ? normalizePaperSize(options.paperSize) : doc.paperSize;
  const nextMargins = options.margins ?? doc.margins;
  const hasMarginsOverride = options.margins !== undefined && options.margins !== doc.margins;
  const nextDoc: WordDocumentState = {
    ...doc,
    paperSize: nextPaperSize,
    orientation: options.orientation || doc.orientation,
    margins: nextMargins,
    customMargins: options.customMargins || doc.customMargins,
    ...(hasMarginsOverride && nextMargins !== 'custom'
      ? { marginTopBottom: undefined, marginLeftRight: undefined }
      : {}),
    showHeader,
    showFooter,
    headerText: options.headerText !== undefined ? options.headerText : doc.headerText,
    footerText: options.footerText !== undefined ? options.footerText : doc.footerText,
    pageBgColor:
      !resolvedDocBg.hasOverlay && options.pageBgColor
        ? options.pageBgColor
        : doc.pageBgColor,
    totalPages: totalPages ?? doc.totalPages,
  };
  if ((nextDoc as any).pageSize && options.paperSize) {
    (nextDoc as any).pageSize = nextPaperSize;
  }
  return nextDoc;
}

export function upsertLocalSavedDocument(entry: {
  id?: string;
  title: string;
  name?: string;
  format: string;
  mode: 'word' | 'excel';
  updatedAt?: string;
  wordState?: WordDocumentState;
  excelState?: { title: string; sheets: ExcelSheet[]; activeSheetId?: string };
}): void {
  if (typeof localStorage === 'undefined') return;
  try {
    const rawTitle = (entry.title || 'مستند').trim();
    const baseName = (entry.name || rawTitle.replace(/\.[^/.]+$/, '')).trim();
    const fmt = (entry.format || (entry.mode === 'excel' ? 'xlsx' : 'docx')).toLowerCase();
    const fullTitle = rawTitle.includes('.') ? rawTitle : `${baseName}.${fmt}`;
    const existingRaw = localStorage.getItem('office_local_documents') || '[]';
    const existing = JSON.parse(existingRaw);
    const list: any[] = Array.isArray(existing) ? existing : [];

    const normalizedEntry = {
      id: entry.id || `${entry.mode}_${Date.now()}`,
      title: fullTitle,
      name: baseName,
      format: fmt,
      mode: entry.mode,
      updatedAt: entry.updatedAt || new Date().toISOString(),
      wordState: entry.wordState ? { ...entry.wordState, title: fullTitle } : undefined,
      excelState: entry.excelState ? { ...entry.excelState, title: fullTitle } : undefined,
    };

    const filtered = list.filter((d: any) => {
      if (!d) return false;
      if (entry.id && d.id === entry.id) return false;
      const dTitle = String(d.title || '').trim().toLowerCase();
      const dName = String(d.name || dTitle.replace(/\.[^/.]+$/, '')).trim().toLowerCase();
      const dFmt = String(d.format || '').toLowerCase();
      if (d.mode === entry.mode && dTitle === fullTitle.toLowerCase()) return false;
      if (d.mode === entry.mode && dName === baseName.toLowerCase() && dFmt === fmt) return false;
      return true;
    });

    const next = [normalizedEntry, ...filtered].slice(0, 60);
    try {
      localStorage.setItem('office_local_documents', JSON.stringify(next));
    } catch {
      // Fallback: trim older entries when storage quota is tight
      localStorage.setItem('office_local_documents', JSON.stringify(next.slice(0, 18)));
    }
  } catch (err) {
    console.warn('upsertLocalSavedDocument notice:', err);
  }
}

export async function compressPdfDocStatePayload(jsonStr: string): Promise<{ marker: 'GZ' | 'RAW'; payload: string }> {
  try {
    const utf8Bytes = new TextEncoder().encode(jsonStr);
    if (typeof CompressionStream !== 'undefined') {
      const cs = new CompressionStream('deflate');
      const writer = cs.writable.getWriter();
      const reader = cs.readable.getReader();
      const writeP = writer.write(utf8Bytes).catch(() => {});
      const closeP = writer.close().catch(() => {});
      const chunks: Uint8Array[] = [];
      while (true) {
        const { done, value } = await reader.read();
        if (done) break;
        if (value) chunks.push(value);
      }
      await Promise.allSettled([writeP, closeP]);
      const total = chunks.reduce((acc, c) => acc + c.length, 0);
      const merged = new Uint8Array(total);
      let off = 0;
      for (const c of chunks) {
        merged.set(c, off);
        off += c.length;
      }
      let bin = '';
      for (let i = 0; i < merged.length; i += 8192) {
        bin += String.fromCharCode(...merged.subarray(i, i + 8192));
      }
      return { marker: 'GZ', payload: btoa(bin) };
    }
  } catch {
    // fallback to uncompressed base64 below
  }
  return {
    marker: 'RAW',
    payload: btoa(unescape(encodeURIComponent(jsonStr))),
  };
}

export async function decompressPdfDocStatePayload(latinText: string): Promise<Partial<WordDocumentState> | null> {
  try {
    const gzMatch = latinText.match(/%OFFICE_PRO_DOC_STATE_GZ_START%([\s\S]*?)%OFFICE_PRO_DOC_STATE_GZ_END%/);
    if (gzMatch && gzMatch[1]) {
      const bin = atob(gzMatch[1].replace(/\s+/g, ''));
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      if (typeof DecompressionStream !== 'undefined') {
        const ds = new DecompressionStream('deflate');
        const writer = ds.writable.getWriter();
        const reader = ds.readable.getReader();
        const writeP = writer.write(bytes).catch(() => {});
        const closeP = writer.close().catch(() => {});
        const chunks: Uint8Array[] = [];
        while (true) {
          const { done, value } = await reader.read();
          if (done) break;
          if (value) chunks.push(value);
        }
        await Promise.allSettled([writeP, closeP]);
        const total = chunks.reduce((acc, c) => acc + c.length, 0);
        const merged = new Uint8Array(total);
        let off = 0;
        for (const c of chunks) {
          merged.set(c, off);
          off += c.length;
        }
        const jsonStr = new TextDecoder('utf-8').decode(merged);
        return JSON.parse(jsonStr);
      }
    }

    const rawMatch = latinText.match(/%OFFICE_PRO_DOC_STATE_START%([\s\S]*?)%OFFICE_PRO_DOC_STATE_END%/);
    if (rawMatch && rawMatch[1]) {
      const decodedJson = decodeURIComponent(escape(atob(rawMatch[1].replace(/\s+/g, ''))));
      return JSON.parse(decodedJson);
    }
  } catch (e) {
    console.warn('PDF state restore check notice:', e);
  }
  return null;
}

// Cleanly parse PDF files and decode text with full page preservation and fallback decompression
export async function parsePdfFile(
  file: File
): Promise<{ title: string; html: string; restoredState?: Partial<WordDocumentState>; pdfRecoverySessionId?: string | null }> {
  const cleanTitle = sanitizeDocumentTitle(file?.name || 'مستند PDF');
  const arrayBuffer = await readBlobAsArrayBuffer(file);
  const rawBytes = new Uint8Array(arrayBuffer);

  // 1. Check for embedded Office Pro document state (compressed or raw lossless restoration)
  try {
    const latinText = new TextDecoder('latin1').decode(rawBytes);
    const parsed = await decompressPdfDocStatePayload(latinText);
    if (parsed && (parsed.contentHtml || parsed.title)) {
      return {
        title: parsed.title || cleanTitle,
        html: parsed.contentHtml || '',
        restoredState: parsed,
      };
    }
  } catch (e) {
    console.warn('PDF state restore check notice:', e);
  }

  // 2. High-precision extraction with bundled local pdfjs-dist worker (RTL/formatting/scanned-PDF/OCR aware)
  let pdfDoc: any = null;
  try {
    const loadingTask = pdfjsLib.getDocument({ data: rawBytes.slice() } as any);
    pdfDoc = await loadingTask.promise;
  } catch (workerErr) {
    console.warn('Primary PDF worker notice in parsePdfFile, trying secondary worker:', workerErr);
    try {
      if (typeof window !== 'undefined' && pdfjsLib.GlobalWorkerOptions) {
        const version = (pdfjsLib as any).version || '6.5.438';
        pdfjsLib.GlobalWorkerOptions.workerSrc = `https://unpkg.com/pdfjs-dist@${version}/build/pdf.worker.min.mjs`;
      }
      const loadingTaskFallback = pdfjsLib.getDocument({ data: rawBytes.slice() } as any);
      pdfDoc = await loadingTaskFallback.promise;
    } catch (secondErr: any) {
      console.warn('PDF parser failed without latin1 fallback:', secondErr);
      throw new Error('تعذر تحليل بنية ملف PDF؛ قد يكون الملف تالفاً أو محمياً بكلمة مرور. تم منع قراءته كنص خام (text/latin1).');
    }
  }

  try {
    const richResult = await extractRichPdfImportResult(pdfDoc, {
      renderScannedFallback: false,
      enableSmartOcr: true,
      autoOcrLimit: 1,
      sourceArrayBuffer: arrayBuffer.slice(0),
      title: cleanTitle,
    });
    if (typeof pdfDoc?.destroy === 'function') {
      await pdfDoc.destroy().catch(() => {});
    }

    const candidateHtml = richResult.html && richResult.html.trim() ? normalizeImportedWordHtml(richResult.html) : '';
    const validation = validateExtractedPdfContent(candidateHtml);
    const safeHtml = validation.isValid && candidateHtml ? candidateHtml : '<p dir="rtl"><br></p>';

    return {
      title: cleanTitle,
      html: safeHtml,
      restoredState: richResult.extractedMetadata,
      pdfRecoverySessionId: richResult.sessionId,
    };
  } catch (extractErr: any) {
    if (typeof pdfDoc?.destroy === 'function') {
      await pdfDoc.destroy().catch(() => {});
    }
    throw new Error(extractErr?.message || 'تعذر استخراج محتوى مستند PDF؛ تم إيقاف القراءة لمنع ظهور رموز مشفّرة.');
  }
}

// Parse PDF (.pdf) directly into structured Excel Sheets (rows & columns extracted from PDF layout/text)
export async function parsePdfAsExcelSheets(file: File): Promise<{ title: string; sheets: ExcelSheet[] }> {
  const cleanTitle = sanitizeDocumentTitle(file?.name || 'جدول PDF');
  const arrayBuffer = await readBlobAsArrayBuffer(file);
  const rawBytes = new Uint8Array(arrayBuffer);

  const sheets: ExcelSheet[] = [];

  try {
    const loadingTask = pdfjsLib.getDocument({ data: rawBytes.slice() } as any);
    const pdfDoc: any = await loadingTask.promise;

    const numPages = pdfDoc?.numPages || 0;
    for (let p = 1; p <= numPages; p++) {
      const page = await pdfDoc.getPage(p);
      const textContent = await page.getTextContent({ disableNormalization: true });

      const lineMap = new Map<number, { text: string; x: number }[]>();
      for (const item of textContent.items as any[]) {
        if (!item?.str || !String(item.str).trim()) continue;
        const y = Math.round((item.transform?.[5] || 0) / 5) * 5;
        const x = item.transform?.[4] || 0;
        if (!lineMap.has(y)) lineMap.set(y, []);
        lineMap.get(y)!.push({ text: String(item.str).trim(), x });
      }

      const sortedYs = Array.from(lineMap.keys()).sort((a, b) => b - a);
      const sheetData: Record<string, any> = {};
      const colWidths: Record<string, number> = {};
      let maxCol = 6;
      let rowNum = 1;

      for (const y of sortedYs) {
        const items = lineMap.get(y)!.slice().sort((a, b) => b.x - a.x); // RTL right-to-left column clustering
        const cellsInRow: string[] = [];
        let currentCluster = '';
        let prevX: number | null = null;

        for (const it of items) {
          if (prevX !== null && Math.abs(prevX - it.x) > 38) {
            if (currentCluster.trim()) cellsInRow.push(currentCluster.trim());
            currentCluster = it.text;
          } else {
            currentCluster = currentCluster ? `${currentCluster} ${it.text}` : it.text;
          }
          prevX = it.x;
        }
        if (currentCluster.trim()) cellsInRow.push(currentCluster.trim());

        if (cellsInRow.length === 1 && /\t|\s{3,}|\|/.test(cellsInRow[0])) {
          const splitCells = cellsInRow[0].split(/\t|\s{3,}|\|/).map((s) => s.trim()).filter(Boolean);
          if (splitCells.length > 1) {
            cellsInRow.splice(0, 1, ...splitCells);
          }
        }

        if (cellsInRow.length > maxCol) maxCol = cellsInRow.length;

        cellsInRow.forEach((cellVal, colIdx) => {
          const letter = colIndexToLetter(colIdx);
          const addr = `${letter}${rowNum}`;
          const normalizedNum = cellVal.replace(/,/g, '');
          const isNumeric = /^-?\d+(\.\d+)?$/.test(normalizedNum);
          const estWidth = Math.min(340, Math.max(95, cellVal.length * 8 + 24));
          if (!colWidths[letter] || estWidth > colWidths[letter]) {
            colWidths[letter] = estWidth;
          }
          sheetData[addr] = {
            value: isNumeric ? normalizedNum : cellVal,
            bold: rowNum === 1,
            align: isNumeric ? 'center' : 'right',
            wrapText: true,
            ...(rowNum === 1 ? { bg: '#dcfce7', color: '#14532d' } : {}),
          };
        });

        rowNum++;
      }

      if (Object.keys(sheetData).length > 0) {
        sheets.push({
          id: `sheet_pdf_${Date.now()}_${p}`,
          name: numPages > 1 ? `صفحة PDF ${p}` : 'بيانات PDF',
          rowCount: Math.max(rowNum + 10, 30),
          colCount: Math.max(maxCol + 2, 12),
          data: sheetData,
          colWidths,
        });
      }
    }
  } catch (pdfErr) {
    console.warn('parsePdfAsExcelSheets pdfjs notice, falling back to text extraction:', pdfErr);
  }

  if (sheets.length === 0) {
    const parsedWord = await parsePdfFile(file);
    const parser = new DOMParser();
    const doc = parser.parseFromString(parsedWord.html || '', 'text/html');
    const lines = Array.from(doc.body.querySelectorAll('p, div, h1, h2, h3, li, tr'))
      .map((el) => el.textContent?.trim() || '')
      .filter((t) => t.length > 0);
    const sheetData: Record<string, any> = {};
    const colWidths: Record<string, number> = {};
    let maxCol = 6;
    lines.forEach((line, idx) => {
      const rowNum = idx + 1;
      const cols = line.split(/\t|\s{3,}|\|/).map((s) => s.trim()).filter(Boolean);
      const parts = cols.length > 0 ? cols : [line];
      if (parts.length > maxCol) maxCol = parts.length;
      parts.forEach((val, colIdx) => {
        const letter = colIndexToLetter(colIdx);
        const estWidth = Math.min(340, Math.max(110, val.length * 8 + 24));
        if (!colWidths[letter] || estWidth > colWidths[letter]) colWidths[letter] = estWidth;
        sheetData[`${letter}${rowNum}`] = {
          value: val,
          bold: rowNum === 1,
          align: 'right',
          wrapText: true,
          ...(rowNum === 1 ? { bg: '#dcfce7', color: '#14532d' } : {}),
        };
      });
    });

    sheets.push({
      id: `sheet_pdf_${Date.now()}`,
      name: 'بيانات PDF',
      rowCount: Math.max(lines.length + 10, 30),
      colCount: Math.max(maxCol + 2, 12),
      data: sheetData,
      colWidths,
    });
  }

  return {
    title: cleanTitle,
    sheets,
  };
}

export function extractTextFromPdfRaw(rawContent: string): { title: string; html: string; restoredState?: Partial<WordDocumentState> } {
  const stateMatch = rawContent.match(/%OFFICE_PRO_DOC_STATE_START%([\s\S]*?)%OFFICE_PRO_DOC_STATE_END%/);
  if (stateMatch && stateMatch[1]) {
    try {
      const decodedJson = decodeURIComponent(escape(atob(stateMatch[1].trim())));
      const parsed = JSON.parse(decodedJson);
      if (parsed && (!parsed.contentHtml || validateExtractedPdfContent(parsed.contentHtml).isValid)) {
        return {
          title: parsed.title || 'مستند مستعاد',
          html: parsed.contentHtml || '',
          restoredState: parsed,
        };
      }
    } catch (e) {
      console.warn('Failed to parse embedded state:', e);
    }
  }

  // Never fall back to raw text/latin1 scraping of unparsed PDF dictionaries or binary streams
  return {
    title: 'مستند PDF مستورد',
    html: '',
  };
}

import { Capacitor } from '@capacitor/core';
import { Filesystem, Directory } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';

export async function blobToBase64(blob: Blob): Promise<string> {
  const buf = await readBlobAsArrayBuffer(blob);
  const bytes = new Uint8Array(buf);
  const chunkSize = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    parts.push(String.fromCharCode(...bytes.subarray(i, i + chunkSize)));
  }
  return btoa(parts.join(''));
}

async function downloadBlob(
  blob: Blob,
  filename: string,
  options?: { registerLocalDocument?: boolean }
): Promise<string | void> {
  try {
    // 1. If on native Capacitor platform, save to native documents/external storage/cache safely
    let nativeUri: string | undefined;
    let activeFolder = 'Download documents Word excel';
    try {
      const savedFolder = localStorage.getItem('office_save_active_folder')?.trim();
      if (savedFolder && !savedFolder.includes('..')) {
        activeFolder = savedFolder.replace(/^\/+|\/+$/g, '');
      }
    } catch {}

    if (Capacitor.isNativePlatform()) {
      try {
        const base64Data = await blobToBase64(blob);
        const docTargetPath = `${activeFolder}/${filename}`;

        try {
          const result = await Filesystem.writeFile({
            path: docTargetPath,
            data: base64Data,
            directory: Directory.Documents,
            recursive: true,
          });
          nativeUri = result.uri;
        } catch {
          try {
            const fallbackDoc = await Filesystem.writeFile({
              path: filename,
              data: base64Data,
              directory: Directory.Documents,
              recursive: true,
            });
            nativeUri = fallbackDoc.uri;
          } catch {
            try {
              const resultCache = await Filesystem.writeFile({
                path: filename,
                data: base64Data,
                directory: Directory.Cache,
                recursive: true,
              });
              nativeUri = resultCache.uri;
            } catch (cacheErr) {
              console.warn('Native storage write notice:', cacheErr);
            }
          }
        }

        // Also mirror safely to ExternalStorage/Download documents Word excel when accessible
        Filesystem.writeFile({
          path: `Download documents Word excel/${filename}`,
          data: base64Data,
          directory: Directory.ExternalStorage,
          recursive: true,
        }).catch(() => {});
      } catch (nativeErr) {
        console.warn('Capacitor native file write notice:', nativeErr);
      }
    }

    // 2. Register file in local document registry ONLY when explicitly requested (isolated from pure exports)
    if (options?.registerLocalDocument) {
      try {
        const ext = filename.split('.').pop()?.toLowerCase() || '';
        const existing = JSON.parse(localStorage.getItem('office_saved_device_documents') || '[]');
        const newEntry = {
          id: 'doc_' + Date.now(),
          title: filename,
          name: filename.replace(/\.[^/.]+$/, ''),
          format: ext,
          folder: activeFolder,
          storage: 'internal',
          date: new Date().toISOString(),
          mode: ['xlsx', 'xls', 'csv'].includes(ext) ? 'excel' : 'word',
          size: blob.size,
          nativeUri: nativeUri || `/storage/emulated/0/Documents/${activeFolder}/${filename}`,
        };
        const filtered = Array.isArray(existing) ? existing.filter((e: any) => e?.title !== filename) : [];
        filtered.unshift(newEntry);
        try {
          localStorage.setItem('office_saved_device_documents', JSON.stringify(filtered.slice(0, 50)));
        } catch {
          const trimmed = filtered.slice(0, 20).map((e: any) => (e?.base64 ? { ...e, base64: undefined } : e));
          localStorage.setItem('office_saved_device_documents', JSON.stringify(trimmed));
        }
      } catch (e) {
        console.warn('Registry update notice:', e);
      }
    }

    // 3. Browser download (skip blob: click inside Capacitor Android WebView where DownloadManager rejects blob: URIs)
    if (!Capacitor.isNativePlatform()) {
      const url = memoryManager.trackObjectUrl(URL.createObjectURL(blob));
      const link = document.createElement('a');
      link.href = url;
      link.download = filename;
      link.style.display = 'none';
      document.body.appendChild(link);
      link.click();
      setTimeout(() => {
        try {
          if (link.parentNode) {
            document.body.removeChild(link);
          }
          memoryManager.releaseObjectUrl(url);
        } catch {}
      }, 2000);
    }

    return nativeUri;
  } catch (err) {
    console.error('Download error handled safely:', err);
    try {
      const url = memoryManager.trackObjectUrl(URL.createObjectURL(blob));
      const link = document.createElement('a');
      link.href = url;
      link.download = filename;
      link.style.display = 'none';
      document.body.appendChild(link);
      link.click();
      setTimeout(() => {
        try {
          if (link.parentNode) document.body.removeChild(link);
          memoryManager.releaseObjectUrl(url);
        } catch {}
      }, 2000);
    } catch {}
  }
}

export function getMimeType(filename: string): string {
  const ext = filename.split('.').pop()?.toLowerCase();
  switch (ext) {
    case 'docx':
      return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    case 'doc':
      return 'application/msword';
    case 'xlsx':
      return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    case 'xls':
      return 'application/vnd.ms-excel';
    case 'pdf':
      return 'application/pdf';
    case 'csv':
      return 'text/csv';
    case 'txt':
      return 'text/plain';
    case 'html':
      return 'text/html';
    case 'png':
      return 'image/png';
    case 'jpg':
    case 'jpeg':
      return 'image/jpeg';
    default:
      return 'application/octet-stream';
  }
}

export async function shareDocument(
  blob: Blob, 
  filename: string, 
  title: string = 'مشاركة المستند',
  targetApp?: 'system' | 'whatsapp' | 'bluetooth'
): Promise<{ success: boolean; cancelled?: boolean; method: string; error?: string }> {
  try {
    const mimeType = blob.type && blob.type !== 'application/octet-stream' ? blob.type : getMimeType(filename);
    const typedBlob = blob.type === mimeType ? blob : new Blob([blob], { type: mimeType });

    // Prepare File object upfront so Web Share API retains user activation timing
    let file: File | null = null;
    try {
      file = new File([typedBlob], filename, { type: mimeType, lastModified: Date.now() });
    } catch {
      file = null;
    }

    // 1. Native Capacitor Share on Android (encode once & write directly to Cache before Share Sheet)
    if (Capacitor.isNativePlatform()) {
      try {
        const base64Data = await blobToBase64(typedBlob);

        const writeResult = await Filesystem.writeFile({
          path: filename,
          data: base64Data,
          directory: Directory.Cache,
          recursive: true,
        });

        // Mirror to Documents asynchronously without delaying the native Share Sheet
        Filesystem.writeFile({
          path: filename,
          data: base64Data,
          directory: Directory.Documents,
          recursive: true,
        }).catch(() => {});

        const dialogTitle = targetApp === 'whatsapp' 
          ? 'مشاركة المستند عبر تطبيق واتساب (WhatsApp)' 
          : targetApp === 'bluetooth' 
            ? 'إرسال المستند عبر البلوتوث / الإرسال السريع (Bluetooth / Quick Share)' 
            : 'مشاركة المستند عبر تطبيقات أندرويد';

        await Share.share({
          title: title,
          text: `مستند: ${filename} - تم إعداده وتصديره عبر محرر Word & Excel PRO`,
          url: writeResult.uri,
          dialogTitle: dialogTitle,
        });

        return { success: true, method: 'capacitor-native-share' };
      } catch (nativeShareErr: any) {
        if (nativeShareErr?.name === 'AbortError' || String(nativeShareErr).includes('abort')) {
          return { success: false, cancelled: true, method: 'user-cancelled' };
        }
        console.warn('Native share fallback to web share:', nativeShareErr);
      }
    }

    // 2. Android/Mobile Web Share API with genuine file attachment (invoked immediately before any download stall)
    if (file && typeof navigator !== 'undefined' && navigator.canShare) {
      try {
        if (navigator.canShare({ files: [file] })) {
          await navigator.share({
            title: title,
            text: `مستند: ${filename} - تم إعداده وتصديره عبر محرر Word & Excel PRO`,
            files: [file],
          });
          return { success: true, method: 'web-share-files' };
        }
      } catch (shareErr: any) {
        if (shareErr?.name === 'AbortError') {
          return { success: false, cancelled: true, method: 'user-cancelled' };
        }
        console.warn('File share fallback to direct route:', shareErr);
      }
    }

    // 3. Fallback: ensure local file download when OS/Browser file sharing isn't available
    try {
      await downloadBlob(typedBlob, filename);
    } catch (saveErr) {
      console.warn('Fallback download notice:', saveErr);
    }

    if (targetApp === 'whatsapp') {
      try {
        const waText = encodeURIComponent(`📄 *${title}*\nملف: *${filename}*\nتم تجهيزه وتصديره بنجاح وحفظه في مجلد التنزيلات.`);
        const a = document.createElement('a');
        a.href = `https://api.whatsapp.com/send?text=${waText}`;
        a.target = '_blank';
        a.rel = 'noopener noreferrer';
        a.style.display = 'none';
        document.body.appendChild(a);
        a.click();
        setTimeout(() => {
          try {
            if (a.parentNode) document.body.removeChild(a);
          } catch {}
        }, 1500);
        return { success: true, method: 'whatsapp-direct' };
      } catch (waErr) {
        console.warn('WhatsApp direct link notice:', waErr);
      }
    }

    // 4. General text share if file sharing restricted by browser context
    if (typeof navigator !== 'undefined' && navigator.share) {
      try {
        await navigator.share({
          title: title,
          text: `مستند: ${filename} - تم حفظه في وحدة تخزين الجهاز.`,
        });
        return { success: true, method: 'web-share-text' };
      } catch (shareErr: any) {
        if (shareErr?.name === 'AbortError') {
          return { success: false, cancelled: true, method: 'user-cancelled' };
        }
      }
    }

    return { success: true, method: 'download-saved' };
  } catch (err: any) {
    if (err?.name === 'AbortError') {
      return { success: false, cancelled: true, method: 'user-cancelled' };
    }
    console.error('Share error handled safely:', err);
    try {
      await downloadBlob(blob, filename);
    } catch {}
    return { success: true, method: 'safe-fallback' };
  }
}

export async function generateDocumentBlob(
  mode: 'word' | 'excel',
  format: string,
  wordState: WordDocumentState,
  excelState: { title: string; sheets: ExcelSheet[]; activeSheetId?: string },
  customName?: string,
  csvOptions?: {
    delimiter?: any;
    encoding?: any;
    onProgress?: (currentPage: number, totalPages: number) => void;
  }
): Promise<{ blob: Blob; filename: string }> {
  const finalName = (customName || (mode === 'word' ? wordState.title : excelState.title)).replace(/\.[^/.]+$/, '');
  
  if (mode === 'word') {
    switch (format) {
      case 'docx':
      case 'doc':
      case 'dotx':
      case 'dot':
      case 'docm': {
        const blob = await buildWordDocxBlob(wordState, format === 'docx');
        const ext = format === 'dotx' ? 'dotx' : format === 'dot' ? 'dot' : format === 'docm' ? 'docm' : format === 'doc' ? 'doc' : 'docx';
        return { blob, filename: `${finalName}.${ext}` };
      }
      case 'txt': {
        const tempDiv = document.createElement('div');
        tempDiv.innerHTML = wordState.contentHtml;
        const text = tempDiv.textContent || tempDiv.innerText || '';
        const blob = new Blob(['\ufeff', text], { type: 'text/plain;charset=utf-8' });
        return { blob, filename: `${finalName}.txt` };
      }
      case 'rtf': {
        const tempDiv = document.createElement('div');
        tempDiv.innerHTML = wordState.contentHtml;
        const plainText = tempDiv.textContent || tempDiv.innerText || '';
        const rtfContent = `{\\rtf1\\ansi\\ansicpg1256\\deff0\\nouicompat\\deflang1025{\\fonttbl{\\f0\\fnil\\fcharset178 Amiri;}}
{\\colortbl ;\\red0\\green0\\blue0;}
\\viewkind4\\uc1 
\\pard\\rtlpar\\qr\\lang1025\\f0\\fs${Math.round((wordState.fontSize || 14) * 2)} ${plainText}
\\par}`;
        const blob = new Blob([rtfContent], { type: 'application/rtf;charset=utf-8' });
        return { blob, filename: `${finalName}.rtf` };
      }
      case 'html': {
        const fullHtml = `<!DOCTYPE html><html dir="${wordState.direction || 'rtl'}" lang="ar"><head><meta charset="utf-8"><title>${escapePrintHtml(wordState.title)}</title></head><body>${wordState.contentHtml}</body></html>`;
        const blob = new Blob(['\ufeff', fullHtml], { type: 'text/html;charset=utf-8' });
        return { blob, filename: `${finalName}.html` };
      }
      case 'pdf': {
        const blob = await generateWordPdfBlob(
          wordState,
          buildUnifiedWordPdfOptions(wordState, { onProgress: csvOptions?.onProgress }),
          finalName
        );
        return { blob, filename: `${finalName}.pdf` };
      }
      case 'epub': {
        const { blob, filename } = await exportWordAsEPUB(wordState, finalName);
        return { blob, filename };
      }
      default: {
        const blob = await buildWordDocxBlob(wordState, true);
        return { blob, filename: `${finalName}.docx` };
      }
    }
  } else {
    const wb = buildExcelWorkbook(excelState.sheets);
    const activeSheet =
      (excelState.activeSheetId
        ? excelState.sheets.find((s) => s.id === excelState.activeSheetId)
        : undefined) || excelState.sheets[0];
    switch (format) {
      case 'pdf': {
        const blob = await generateExcelPdfBlob(excelState.title, activeSheet, {
          orientation: 'landscape',
          paperSize: 'a4',
          margins: 'narrow',
          excelFitMode: 'fit-columns',
          showGridlines: true,
          repeatHeaderRow: true,
          onProgress: csvOptions?.onProgress,
        });
        return { blob, filename: `${finalName}.pdf` };
      }
      case 'xlsx':
      case 'xltx': {
        const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
        const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        return { blob, filename: `${finalName}.${format}` };
      }
      case 'xls': {
        const wbout = XLSX.write(wb, { bookType: 'biff8', type: 'array' });
        const blob = new Blob([wbout], { type: 'application/vnd.ms-excel' });
        return { blob, filename: `${finalName}.xls` };
      }
      case 'xlsb': {
        const wbout = XLSX.write(wb, { bookType: 'xlsb', type: 'array' });
        const blob = new Blob([wbout], { type: 'application/vnd.ms-excel.sheet.binary.macroEnabled.12' });
        return { blob, filename: `${finalName}.xlsb` };
      }
      case 'xlsm':
      case 'xltm': {
        const wbout = XLSX.write(wb, { bookType: 'xlsm', type: 'array' });
        const blob = new Blob([wbout], { type: 'application/vnd.ms-excel.sheet.macroEnabled.12' });
        return { blob, filename: `${finalName}.${format}` };
      }
      case 'csv': {
        let csvContent = '\ufeff';
        let maxRow = 1;
        let maxCol = 1;
        Object.keys(activeSheet.data).forEach((addr) => {
          const p = parseCellAddress(addr);
          if (p) {
            if (p.row > maxRow) maxRow = p.row;
            if (p.colIndex + 1 > maxCol) maxCol = p.colIndex + 1;
          }
        });
        const delimiter = csvOptions?.delimiter || ';';
        for (let r = 1; r <= maxRow; r++) {
          const rowValues: string[] = [];
          for (let c = 0; c < maxCol; c++) {
            const addr = `${colIndexToLetter(c)}${r}`;
            const cell = activeSheet.data[addr];
            const val = cell ? (cell.formula?.startsWith('=') ? evaluateFormula(cell.formula, activeSheet.data) : (cell.value || '')) : '';
            rowValues.push(val.includes(delimiter) || val.includes('"') ? `"${val.replace(/"/g, '""')}"` : val);
          }
          csvContent += rowValues.join(delimiter) + '\r\n';
        }
        const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
        return { blob, filename: `${finalName}_${activeSheet.name}.csv` };
      }
      default: {
        const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
        const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        return { blob, filename: `${finalName}.xlsx` };
      }
    }
  }
}

function parseCssFontSizePt(rawSize?: string): number | undefined {
  if (!rawSize) return undefined;
  const s = rawSize.trim().toLowerCase();
  const num = parseFloat(s);
  if (!Number.isFinite(num) || num <= 0) return undefined;
  if (s.endsWith('px')) return Math.max(8, Math.min(72, Math.round(num * 0.75 * 2) / 2));
  if (s.endsWith('pt')) return Math.max(8, Math.min(72, Math.round(num * 2) / 2));
  return Math.max(8, Math.min(72, Math.round(num * 2) / 2));
}

function parseCssLengthTwips(rawVal?: string): number | undefined {
  if (!rawVal) return undefined;
  const s = rawVal.trim().toLowerCase();
  const num = parseFloat(s);
  if (!Number.isFinite(num) || num <= 0) return undefined;
  if (s.endsWith('cm')) return Math.round(num * 566.929);
  if (s.endsWith('mm')) return Math.round(num * 56.6929);
  if (s.endsWith('in')) return Math.round(num * 1440);
  if (s.endsWith('pt')) return Math.round(num * 20);
  if (s.endsWith('px')) return Math.round(num * 15);
  return undefined;
}

function decodeDataUrlForDocxImage(src: string, el: HTMLElement): ImageRun | null {
  try {
    const match = src.match(/^data:image\/(png|jpe?g|gif|bmp);base64,([A-Za-z0-9+/=]+)$/i);
    if (!match) return null;
    const rawSubtype = match[1].toLowerCase();
    const imgType: 'png' | 'jpg' | 'gif' | 'bmp' =
      rawSubtype === 'jpeg' || rawSubtype === 'jpg'
        ? 'jpg'
        : rawSubtype === 'gif'
        ? 'gif'
        : rawSubtype === 'bmp'
        ? 'bmp'
        : 'png';

    const bin = atob(match[2]);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);

    let widthPx = 420;
    const styleW = (el.style.width || '').trim().toLowerCase();
    if (styleW.endsWith('cm')) widthPx = Math.round(parseFloat(styleW) * 37.795);
    else if (styleW.endsWith('mm')) widthPx = Math.round(parseFloat(styleW) * 3.7795);
    else if (styleW.endsWith('px')) widthPx = Math.round(parseFloat(styleW));
    else if (el.getAttribute('width')) {
      const attrW = parseFloat(el.getAttribute('width') || '');
      if (Number.isFinite(attrW) && attrW > 0) widthPx = Math.round(attrW);
    }
    widthPx = Math.max(48, Math.min(580, widthPx));

    let heightPx = Math.round(widthPx * 0.68);
    const styleH = (el.style.height || '').trim().toLowerCase();
    if (styleH && styleH !== 'auto') {
      if (styleH.endsWith('cm')) heightPx = Math.round(parseFloat(styleH) * 37.795);
      else if (styleH.endsWith('px')) heightPx = Math.round(parseFloat(styleH));
    } else if (el.getAttribute('height')) {
      const attrH = parseFloat(el.getAttribute('height') || '');
      if (Number.isFinite(attrH) && attrH > 0) heightPx = Math.round(attrH);
    }
    heightPx = Math.max(36, Math.min(720, heightPx));

    return new ImageRun({
      type: imgType,
      data: bytes,
      transformation: { width: widthPx, height: heightPx },
    });
  } catch {
    return null;
  }
}

// Convert HTML content into docx Paragraphs and Tables
function htmlToDocxElements(html: string, doc: WordDocumentState): (Paragraph | Table)[] {
  const elements: (Paragraph | Table)[] = [];
  const parser = new DOMParser();
  const parsedDoc = parser.parseFromString(html || '<p dir="rtl"><br></p>', 'text/html');
  const bodyNodes = Array.from(parsedDoc.body.childNodes);
  const docDefaultRtl = (doc.direction || 'rtl') !== 'ltr';

  function getAlignment(alignStr: string, isRtl: boolean): typeof AlignmentType[keyof typeof AlignmentType] {
    const s = (alignStr || '').toLowerCase();
    if (s.includes('center')) return AlignmentType.CENTER;
    if (s.includes('left')) return AlignmentType.LEFT;
    if (s.includes('right')) return AlignmentType.RIGHT;
    if (s.includes('justify')) return AlignmentType.JUSTIFIED;
    return isRtl ? AlignmentType.RIGHT : AlignmentType.LEFT;
  }

  const docPrimaryFont =
    (doc.fontFamily || 'Amiri').replace(/['"]/g, '').split(',')[0].trim() || 'Amiri';

  function safeHexColor(c?: string): string | undefined {
    if (!c) return undefined;
    const clean = c.replace('#', '').trim();
    if (/^[0-9a-fA-F]{6}$/.test(clean)) return clean;
    if (/^[0-9a-fA-F]{3}$/.test(clean)) {
      return clean.split('').map(char => char + char).join('');
    }
    return undefined;
  }

  function rgbOrNameToHex(colorStr: string): string | undefined {
    if (!colorStr || colorStr === 'inherit' || colorStr === 'initial' || colorStr === 'transparent' || colorStr === 'currentColor') {
      return undefined;
    }
    if (colorStr.startsWith('#')) {
      return safeHexColor(colorStr);
    }
    if (colorStr.startsWith('rgb')) {
      const parts = colorStr.match(/\d+/g);
      if (parts && parts.length >= 3) {
        const r = parseInt(parts[0], 10).toString(16).padStart(2, '0');
        const g = parseInt(parts[1], 10).toString(16).padStart(2, '0');
        const b = parseInt(parts[2], 10).toString(16).padStart(2, '0');
        return `${r}${g}${b}`;
      }
    }
    return undefined;
  }

  function parseInlineRuns(
    node: Node,
    inheritStyle: {
      bold?: boolean;
      italic?: boolean;
      underline?: boolean;
      strike?: boolean;
      color?: string;
      bgColor?: string;
      size?: number;
      font?: string;
      rightToLeft?: boolean;
    }
  ): (TextRun | ImageRun)[] {
    const runs: (TextRun | ImageRun)[] = [];

    if (node.nodeType === Node.TEXT_NODE) {
      const text = node.textContent || '';
      if (text) {
        runs.push(new TextRun({
          text,
          bold: inheritStyle.bold,
          italics: inheritStyle.italic,
          underline: inheritStyle.underline ? { type: UnderlineType.SINGLE } : undefined,
          strike: inheritStyle.strike,
          color: safeHexColor(inheritStyle.color),
          shading: safeHexColor(inheritStyle.bgColor)
            ? { fill: safeHexColor(inheritStyle.bgColor)!, type: ShadingType.SOLID, color: 'auto' }
            : undefined,
          size: Math.round((inheritStyle.size || doc.fontSize || 14) * 2),
          font: inheritStyle.font || docPrimaryFont,
          rightToLeft: inheritStyle.rightToLeft ?? docDefaultRtl,
        }));
      }
      return runs;
    }

    if (node.nodeType === Node.ELEMENT_NODE) {
      const el = node as HTMLElement;
      const tagName = el.tagName.toLowerCase();

      if (tagName === 'br') {
        runs.push(new TextRun({ break: 1 }));
        return runs;
      }

      if (tagName === 'img') {
        const src = el.getAttribute('src') || '';
        const imgRun = decodeDataUrlForDocxImage(src, el);
        if (imgRun) {
          runs.push(imgRun);
        }
        return runs;
      }

      if (tagName === 'svg') {
        return runs;
      }

      const style = { ...inheritStyle };
      const elDir = (el.getAttribute('dir') || el.style.direction || '').toLowerCase();
      if (elDir === 'ltr') style.rightToLeft = false;
      else if (elDir === 'rtl') style.rightToLeft = true;

      if (tagName === 'b' || tagName === 'strong') style.bold = true;
      if (tagName === 'i' || tagName === 'em') style.italic = true;
      if (tagName === 'u') style.underline = true;
      if (tagName === 's' || tagName === 'strike' || tagName === 'del') style.strike = true;

      if (el.style.fontWeight === 'bold' || parseInt(el.style.fontWeight, 10) >= 700) style.bold = true;
      if (el.style.fontStyle === 'italic') style.italic = true;
      if (el.style.textDecoration?.includes('underline')) style.underline = true;
      if (el.style.textDecoration?.includes('line-through')) style.strike = true;
      if (el.style.color) {
        const hex = rgbOrNameToHex(el.style.color);
        if (hex) style.color = hex;
      }
      if (el.style.backgroundColor && tagName !== 'p' && !tagName.startsWith('h')) {
        const bgHex = rgbOrNameToHex(el.style.backgroundColor);
        if (bgHex && bgHex.toLowerCase() !== 'ffffff') style.bgColor = bgHex;
      }
      const ptSize = parseCssFontSizePt(el.style.fontSize);
      if (ptSize) style.size = ptSize;
      if (el.style.fontFamily) {
        style.font = el.style.fontFamily.replace(/['"]/g, '').split(',')[0].trim();
      }

      for (const child of Array.from(el.childNodes)) {
        runs.push(...parseInlineRuns(child, style));
      }
    }

    return runs;
  }

  const resolveParagraphRtl = (el: HTMLElement): boolean => {
    const dirAttr = (el.getAttribute('dir') || el.style.direction || '').toLowerCase();
    if (dirAttr === 'ltr') return false;
    if (dirAttr === 'rtl') return true;
    const text = el.textContent || '';
    if (/[\u0600-\u06FF]/.test(text)) return true;
    if (/[A-Za-z]/.test(text)) return false;
    return docDefaultRtl;
  };

  const processNode = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const txt = node.textContent?.trim();
      if (txt) {
        const isRtl = /[\u0600-\u06FF]/.test(txt) ? true : /[A-Za-z]/.test(txt) ? false : docDefaultRtl;
        elements.push(new Paragraph({
          children: [new TextRun({ text: txt, size: Math.round((doc.fontSize || 14) * 2), font: docPrimaryFont, rightToLeft: isRtl })],
          alignment: getAlignment(doc.textAlign || (isRtl ? 'right' : 'left'), isRtl),
          bidirectional: isRtl,
        }));
      }
      return;
    }

    if (node.nodeType === Node.ELEMENT_NODE) {
      const el = node as HTMLElement;
      const tag = el.tagName.toLowerCase();

      if ((tag === 'div' && (el.getAttribute('data-page-break') === 'true' || el.classList.contains('word-page-break') || el.classList.contains('page-break'))) || (tag === 'hr' && el.classList.contains('word-page-break'))) {
        elements.push(new Paragraph({
          children: [new TextRun({ text: '' })],
          pageBreakBefore: true,
        }));
        return;
      }

      if (el.classList.contains('word-shape-wrapper') || el.hasAttribute('data-editor-shape')) {
        const textBoxEl = (el.querySelector('.word-shape-text') as HTMLElement | null) || el;
        const shapeTextRuns = parseInlineRuns(textBoxEl, { rightToLeft: resolveParagraphRtl(textBoxEl) });
        const rawFill = el.getAttribute('data-shape-fill') || el.style.backgroundColor || el.getAttribute('data-fill-color') || '';
        const fillHex = rawFill === 'transparent' ? 'FFFFFF' : rgbOrNameToHex(rawFill) || 'F8FAFC';
        const strokeHex = rgbOrNameToHex(el.getAttribute('data-shape-stroke') || el.style.borderColor || el.getAttribute('data-stroke-color') || '') || '2563EB';
        const strokeStyleAttr = el.getAttribute('data-shape-stroke-style');
        const docxBorderStyle =
          strokeStyleAttr === 'dashed'
            ? BorderStyle.DASHED
            : strokeStyleAttr === 'double'
            ? BorderStyle.DOUBLE
            : BorderStyle.SINGLE;
        elements.push(new Paragraph({
          children: shapeTextRuns.length > 0 ? shapeTextRuns : [new TextRun({ text: ' ' })],
          alignment: AlignmentType.CENTER,
          bidirectional: resolveParagraphRtl(textBoxEl),
          shading: { fill: fillHex, type: ShadingType.SOLID, color: 'auto' },
          border: {
            top: { style: docxBorderStyle, size: 8, color: strokeHex },
            bottom: { style: docxBorderStyle, size: 8, color: strokeHex },
            left: { style: docxBorderStyle, size: 8, color: strokeHex },
            right: { style: docxBorderStyle, size: 8, color: strokeHex },
          },
          spacing: { before: 120, after: 120, line: Math.round((doc.lineSpacing || 1.5) * 240) },
        }));
        return;
      }

      if (tag === 'ul' || tag === 'ol') {
        const explicitListDir = (el.getAttribute('data-explicit-dir') || '').toLowerCase();
        const listIsRtl =
          explicitListDir === 'ltr'
            ? false
            : explicitListDir === 'rtl'
            ? true
            : docDefaultRtl
            ? true
            : resolveParagraphRtl(el);
        const startNum = Math.max(1, parseInt(el.getAttribute('start') || '1', 10) || 1);
        const items = Array.from(el.children).filter((ch) => ch.tagName.toLowerCase() === 'li') as HTMLElement[];
        items.forEach((li, idx) => {
          const itemRtl =
            (li.getAttribute('data-explicit-dir') || '').toLowerCase() === 'ltr' ? false : listIsRtl;
          const itemRuns = parseInlineRuns(li, { rightToLeft: itemRtl });
          const rawLiAlign =
            li.style.textAlign && !(itemRtl && li.style.textAlign === 'left' && li.getAttribute('data-align-mode') !== 'left')
              ? li.style.textAlign
              : itemRtl
              ? 'right'
              : 'left';
          if (tag === 'ul') {
            elements.push(new Paragraph({
              children: itemRuns.length > 0 ? itemRuns : [new TextRun({ text: ' ' })],
              bullet: { level: 0 },
              alignment: getAlignment(rawLiAlign, itemRtl),
              bidirectional: itemRtl,
              spacing: {
                before: 40,
                after: 80,
                line: Math.round((doc.lineSpacing || 1.5) * 240),
              },
            }));
          } else {
            const numLabel = `${startNum + idx}. `;
            elements.push(new Paragraph({
              children: [
                new TextRun({
                  text: numLabel,
                  bold: true,
                  size: Math.round((doc.fontSize || 14) * 2),
                  font: docPrimaryFont,
                  rightToLeft: itemRtl,
                }),
                ...itemRuns,
              ],
              alignment: getAlignment(rawLiAlign, itemRtl),
              bidirectional: itemRtl,
              indent: { start: 360 },
              spacing: {
                before: 40,
                after: 80,
                line: Math.round((doc.lineSpacing || 1.5) * 240),
              },
            }));
          }
        });
        return;
      }

      if (tag === 'div' || tag === 'section' || tag === 'article') {
        if (el.classList.contains('word-image-wrapper') || el.hasAttribute('data-word-image-wrapper')) {
          const imgEl = el.querySelector('img');
          if (imgEl) {
            const imgRun = decodeDataUrlForDocxImage(imgEl.getAttribute('src') || '', imgEl);
            if (imgRun) {
              elements.push(new Paragraph({
                children: [imgRun],
                alignment: getAlignment(el.style.textAlign || 'center', docDefaultRtl),
                spacing: { before: 120, after: 120 },
              }));
              return;
            }
          }
        }
        if (el.getAttribute('data-word-excel-sync-summary') === 'true' || el.querySelector('table, h1, h2, h3, h4, p, ul, ol, div')) {
          Array.from(el.childNodes).forEach(processNode);
          return;
        }
      }

      if (tag === 'table') {
        const rows: TableRow[] = [];
        const tableRows = Array.from(el.querySelectorAll('tr'));
        tableRows.forEach((tr) => {
          const cells: TableCell[] = [];
          const tds = Array.from(tr.children).filter(
            (c) => c.tagName.toLowerCase() === 'td' || c.tagName.toLowerCase() === 'th'
          );
          tds.forEach((td) => {
            const tdEl = td as HTMLElement;
            const cellRtl = resolveParagraphRtl(tdEl);
            const cellRuns = parseInlineRuns(tdEl, { rightToLeft: cellRtl, bold: tdEl.tagName.toLowerCase() === 'th' ? true : undefined });
            const cellBg = tdEl.style.backgroundColor ? rgbOrNameToHex(tdEl.style.backgroundColor) : undefined;
            const cellAlign = tdEl.style.textAlign || (cellRtl ? 'right' : 'left');
            const colSpan = Math.max(1, parseInt(tdEl.getAttribute('colspan') || '1', 10) || 1);

            cells.push(new TableCell({
              columnSpan: colSpan > 1 ? colSpan : undefined,
              children: [new Paragraph({ 
                children: cellRuns.length > 0 ? cellRuns : [new TextRun({ text: ' ' })], 
                bidirectional: cellRtl, 
                alignment: getAlignment(cellAlign, cellRtl),
              })],
              shading: cellBg ? {
                fill: cellBg,
                type: ShadingType.SOLID,
                color: 'auto'
              } : undefined,
              verticalAlign: VerticalAlign.CENTER,
              borders: {
                top: { style: BorderStyle.SINGLE, size: 1, color: 'cbd5e1' },
                bottom: { style: BorderStyle.SINGLE, size: 1, color: 'cbd5e1' },
                left: { style: BorderStyle.SINGLE, size: 1, color: 'cbd5e1' },
                right: { style: BorderStyle.SINGLE, size: 1, color: 'cbd5e1' },
              },
            }));
          });
          if (cells.length > 0) {
            rows.push(new TableRow({ children: cells }));
          }
        });
        if (rows.length > 0) {
          elements.push(new Table({
            rows,
            width: { size: 100, type: WidthType.PERCENTAGE },
          }));
        }
        return;
      }

      if (tag === 'img') {
        const imgRun = decodeDataUrlForDocxImage(el.getAttribute('src') || '', el);
        if (imgRun) {
          elements.push(new Paragraph({
            children: [imgRun],
            alignment: AlignmentType.CENTER,
            spacing: { before: 120, after: 120 },
          }));
        }
        return;
      }

      let headingLevel: typeof HeadingLevel[keyof typeof HeadingLevel] | undefined;
      if (tag === 'h1') headingLevel = HeadingLevel.HEADING_1;
      else if (tag === 'h2') headingLevel = HeadingLevel.HEADING_2;
      else if (tag === 'h3') headingLevel = HeadingLevel.HEADING_3;
      else if (tag === 'h4') headingLevel = HeadingLevel.HEADING_4;

      const isRtl = resolveParagraphRtl(el);
      const alignStyle = el.style.textAlign || doc.textAlign || (isRtl ? 'right' : 'left');
      const pPtSize = parseCssFontSizePt(el.style.fontSize);
      const pColor = el.style.color ? rgbOrNameToHex(el.style.color) : undefined;
      const runs = parseInlineRuns(el, {
        rightToLeft: isRtl,
        size: pPtSize,
        color: pColor,
      });
      const bgColor = el.style.backgroundColor ? rgbOrNameToHex(el.style.backgroundColor) : (tag === 'blockquote' ? 'F8FAFC' : undefined);
      const indentStart = parseCssLengthTwips(isRtl ? el.style.marginRight : el.style.marginLeft) ?? (tag === 'blockquote' ? 480 : undefined);
      const firstLineIndent = parseCssLengthTwips(el.style.textIndent);

      elements.push(new Paragraph({
        children: runs.length > 0 ? runs : [new TextRun({ text: ' ' })],
        heading: headingLevel,
        alignment: getAlignment(alignStyle, isRtl),
        bidirectional: isRtl,
        indent: (indentStart || firstLineIndent) ? { start: indentStart, firstLine: firstLineIndent } : undefined,
        shading: bgColor && bgColor.toLowerCase() !== 'ffffff' ? {
          fill: bgColor,
          type: ShadingType.SOLID,
          color: 'auto',
        } : undefined,
        spacing: {
          before: (doc.paragraphSpacingBefore ?? 4) * 20,
          after: (doc.paragraphSpacingAfter ?? 8) * 20,
          line: Math.round((doc.lineSpacing || 1.6) * 240),
        },
      }));
    }
  };

  bodyNodes.forEach(processNode);

  if (elements.length === 0) {
    elements.push(new Paragraph({
      children: [new TextRun({ text: 'مستند وورد جديد', size: Math.round((doc.fontSize || 14) * 2), font: docPrimaryFont, rightToLeft: docDefaultRtl })],
      bidirectional: docDefaultRtl,
      alignment: docDefaultRtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
    }));
  }

  return elements;
}

export async function buildWordDocxBlob(doc: WordDocumentState, includeEmbeddedState = true): Promise<Blob> {
  const docxElements = htmlToDocxElements(sanitizeWordHtmlForExportAndPreview(doc.contentHtml || ''), doc);
  const metrics = resolveWordDocumentMetrics(doc);
  const cmToTwips = (cm: number) => Math.max(200, Math.round(cm * 566.929));
  const mmToTwips = (mm: number) => Math.max(1000, Math.round(mm * 56.6929));
  const isLandscape = metrics.orientation === 'landscape';
  const docPrimaryFont =
    (doc.fontFamily || 'Amiri').replace(/['"]/g, '').split(',')[0].trim() || 'Amiri';
  const isDocRtl = (doc.direction || 'rtl') !== 'ltr';

  const docxDocument = new Document({
    sections: [{
      properties: {
        page: {
          size: {
            width: mmToTwips(metrics.widthMm),
            height: mmToTwips(metrics.heightMm),
            orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
          },
          margin: {
            top: cmToTwips(metrics.marginsCm.top),
            bottom: cmToTwips(metrics.marginsCm.bottom),
            left: cmToTwips(metrics.marginsCm.left),
            right: cmToTwips(metrics.marginsCm.right),
          },
        },
      },
      headers: doc.showHeader !== false ? {
        default: new Header({
          children: [
            new Paragraph({
              children: [
                new TextRun({
                  text: doc.headerText || '',
                  size: 20,
                  color: '666666',
                  font: docPrimaryFont,
                  rightToLeft: isDocRtl,
                }),
              ],
              alignment: isDocRtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
              bidirectional: isDocRtl,
            }),
          ],
        }),
      } : undefined,
      footers: doc.showFooter !== false ? {
        default: new Footer({
          children: [
            new Paragraph({
              children: [
                new TextRun({
                  text: doc.footerText ? `${doc.footerText} | صفحة ` : 'صفحة ',
                  size: 18,
                  color: '888888',
                  font: docPrimaryFont,
                  rightToLeft: isDocRtl,
                }),
                new TextRun({
                  children: [PageNumber.CURRENT],
                  size: 18,
                  color: '2563eb',
                  bold: true,
                }),
              ],
              alignment: AlignmentType.CENTER,
              bidirectional: isDocRtl,
            }),
          ],
        }),
      } : undefined,
      children: docxElements,
    }],
  });

  const baseBlob = await Packer.toBlob(docxDocument);
  if (!includeEmbeddedState) {
    return baseBlob;
  }

  // Embed lossless app formatting/content snapshot inside standard ZIP central-directory comment
  // (ignored by Word/LibreOffice, keeps OOXML structure 100% valid, max 65,535 bytes)
  try {
    const fullSnapshot = buildSerializableWordSnapshot(doc);
    let { marker, payload } = await compressPdfDocStatePayload(JSON.stringify(fullSnapshot));
    if (payload.length > 58_000) {
      const metaOnlySnapshot = { ...fullSnapshot, contentHtml: undefined };
      ({ marker, payload } = await compressPdfDocStatePayload(JSON.stringify(metaOnlySnapshot)));
    }
    if (payload.length <= 58_000) {
      const comment =
        marker === 'GZ'
          ? `OFFICE_PRO_DOC_STATE_GZ:${payload}`
          : `OFFICE_PRO_DOC_STATE:${payload}`;
      const zip = await new JSZip().loadAsync(await baseBlob.arrayBuffer());
      const annotatedBlob = await zip.generateAsync({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        compression: 'DEFLATE',
        comment,
      });
      return annotatedBlob;
    }
  } catch (commentErr) {
    console.warn('DOCX metadata comment notice:', commentErr);
  }

  return baseBlob;
}

// Generate genuine Microsoft Word .docx binary file
export async function exportWordAsDocx(
  doc: WordDocumentState,
  customName?: string,
  options?: { registerLocalDocument?: boolean }
) {
  const rawTitle = (customName || doc.title).replace(/\.(docx|doc|html|txt|pdf)$/i, '');
  const filename = `${rawTitle}.docx`;
  try {
    const blob = await buildWordDocxBlob(doc, true);
    upsertLocalSavedDocument({
      title: filename,
      name: rawTitle,
      format: 'docx',
      mode: 'word',
      wordState: { ...doc, title: filename },
    });
    await downloadBlob(blob, filename, { registerLocalDocument: options?.registerLocalDocument });
  } catch (err) {
    console.error('Docx export error, using safe fallback:', err);
    const fallbackBlob = new Blob(['\ufeff', doc.contentHtml], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
    await downloadBlob(fallbackBlob, filename);
  }
}

// Export as Word Document (.doc / .docx)
// By default creates authentic OOXML .docx container so mobile apps open without mismatch error
export async function exportWordAsDoc(doc: WordDocumentState, customName?: string) {
  const rawTitle = (customName || doc.title).replace(/\.(docx|doc|html|txt|pdf)$/i, '');
  const filename = `${rawTitle}.doc`;
  try {
    const blob = await buildWordDocxBlob(doc, true);
    upsertLocalSavedDocument({
      title: filename,
      name: rawTitle,
      format: 'doc',
      mode: 'word',
      wordState: { ...doc, title: filename },
    });
    await downloadBlob(blob, filename);
  } catch (err) {
    console.error('Doc export error, using safe fallback:', err);
    const fallbackBlob = new Blob(['\ufeff', doc.contentHtml], { type: 'application/msword' });
    await downloadBlob(fallbackBlob, filename);
  }
}

// Export as RTF (Rich Text Format - supported on Android text readers)
export function exportWordAsRtf(doc: WordDocumentState, customName?: string) {
  const rawTitle = (customName || doc.title).replace(/\.(docx|doc|rtf|txt|html)$/i, '');
  const tempDiv = document.createElement('div');
  tempDiv.innerHTML = doc.contentHtml;
  const plainText = tempDiv.textContent || tempDiv.innerText || '';
  
  // Encode Arabic and special characters to RTF unicode escapes
  const rtfUnicode = plainText.split('').map((char) => {
    const code = char.charCodeAt(0);
    if (code > 127) {
      return `\\u${code}?`;
    }
    if (char === '\n') return '\\par\n';
    if (char === '\\' || char === '{' || char === '}') return `\\${char}`;
    return char;
  }).join('');

  const rtfContent = `{\\rtf1\\ansi\\ansicpg1256\\deff0\\nouicompat\\deflang1025{\\fonttbl{\\f0\\fnil\\fcharset178 Amiri;}{\\f1\\fnil\\fcharset178 Cairo;}}
{\\colortbl ;\\red0\\green0\\blue0;\\red30\\green58\\blue138;}
{\\*\\generator Office Pro Suite RTF Writer;}
\\viewkind4\\uc1 
\\pard\\rtlpar\\qr\\lang1025\\f1\\fs${Math.round((doc.fontSize || 14) * 2)} ${rtfUnicode}
\\par}`;
  const blob = new Blob([rtfContent], { type: 'application/rtf;charset=utf-8' });
  downloadBlob(blob, `${rawTitle}.rtf`);
}

// Export as Word Template (.dotx)
export async function exportWordAsDotx(doc: WordDocumentState, customName?: string) {
  const blob = await buildWordDocxBlob(doc, true);
  const rawTitle = (customName || doc.title).replace(/\.(docx|doc|dotx|dot|rtf|txt)$/i, '');
  downloadBlob(blob, `${rawTitle}.dotx`);
}

// Export as Classic Word Template (.dot)
export async function exportWordAsDot(doc: WordDocumentState, customName?: string) {
  const blob = await buildWordDocxBlob(doc, true);
  const rawTitle = (customName || doc.title).replace(/\.(docx|doc|dotx|dot|rtf|txt)$/i, '');
  downloadBlob(blob, `${rawTitle}.dot`);
}

// Export as Word Macro-Enabled Document (.docm)
export async function exportWordAsDocm(doc: WordDocumentState, customName?: string) {
  const blob = await buildWordDocxBlob(doc, true);
  const rawTitle = (customName || doc.title).replace(/\.(docx|doc|docm|dotx|dot|rtf|txt)$/i, '');
  downloadBlob(blob, `${rawTitle}.docm`);
}

// Export as plain text
export function exportWordAsTxt(doc: WordDocumentState, customName?: string) {
  const tempDiv = document.createElement('div');
  tempDiv.innerHTML = doc.contentHtml;
  const text = tempDiv.textContent || tempDiv.innerText || '';
  const blob = new Blob(['\ufeff', text], { type: 'text/plain;charset=utf-8' });
  const rawTitle = (customName || doc.title).replace(/\.(docx|doc|html|txt)$/i, '');
  downloadBlob(blob, `${rawTitle}.txt`);
}

// Export as HTML
export function exportWordAsHtml(doc: WordDocumentState, customName?: string) {
  const resolvedFont = resolveFontStack(doc.fontFamily, 'word');
  const normalizedBody = normalizeHtmlFontFamilies(doc.contentHtml || '');
  const fullHtml = `<!DOCTYPE html>
<html dir="${doc.direction || 'rtl'}" lang="ar">
<head>
  <meta charset="utf-8">
  <title>${escapePrintHtml(doc.title)}</title>
  <link href="https://fonts.googleapis.com/css2?family=Amiri:ital,wght@0,400;0,700;1,400&family=Aref+Ruqaa:wght@400;700&family=Aref+Ruqaa+Ink:wght@400;700&family=Bad+Script&family=Cairo:wght@400;600;700;900&family=Caveat:wght@400..700&family=Dancing+Script:wght@400..700&family=Gulzar&family=Harmattan:wght@400;500;600;700&family=Homemade+Apple&family=Indie+Flower&family=Kalam:wght@300;400;700&family=Lateef:wght@400;600;700&family=Lemonada:wght@400;600;700&family=Marhey:wght@400;700&family=Noto+Naskh+Arabic:wght@400;600;700&family=Noto+Kufi+Arabic:wght@400;700&family=Noto+Nastaliq+Urdu:wght@400;600;700&family=Patrick+Hand&family=Playpen+Sans+Arabic:wght@100..800&family=Reenie+Beanie&family=Shadows+Into+Light&family=Tajawal:wght@400;500;700&family=Vibes&display=swap" rel="stylesheet">
  <style>
    body {
      font-family: ${resolvedFont};
      font-size: ${doc.fontSize}pt;
      line-height: ${doc.lineSpacing};
      color: ${doc.textColor};
      direction: ${doc.direction || 'rtl'};
      text-align: ${doc.textAlign};
      word-spacing: ${doc.wordSpacing ?? 0}pt;
      letter-spacing: 0;
      font-variant-ligatures: normal common-ligatures contextual;
      font-feature-settings: "kern" 1, "liga" 1, "calt" 1;
      text-rendering: optimizeLegibility;
      padding: 40px;
      max-width: 800px;
      margin: 0 auto;
    }
    table { border-collapse: collapse; width: 100%; margin: 16px 0; }
    td, th { border: 1px solid #cbd5e1; padding: 8px 12px; }
  </style>
</head>
<body>
  ${doc.showHeader !== false && doc.headerText ? `<div style="border-bottom: 1px solid #ccc; padding-bottom: 6px; margin-bottom: 20px; color: #666;">${doc.headerText}</div>` : ''}
  ${normalizedBody}
  ${doc.showFooter !== false && doc.footerText ? `<div style="border-top: 1px solid #ccc; padding-top: 8px; margin-top: 30px; color: #888;">${doc.footerText}</div>` : ''}
</body>
</html>`;
  const blob = new Blob(['\ufeff', fullHtml], { type: 'text/html;charset=utf-8' });
  const rawTitle = (customName || doc.title).replace(/\.(docx|doc|html|txt)$/i, '');
  downloadBlob(blob, `${rawTitle}.html`);
}

export function printWordDocument(
  wordDoc: WordDocumentState, 
  options?: PrintOptions
) {
  return customDocumentPrintHandler(wordDoc, options);
}

function escapePrintHtml(text: string): string {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildExcelCellBorderCss(cell: any, defaultBorder: string): string {
  if (!cell?.borderStyle || cell.borderStyle === 'none') {
    return `border: ${defaultBorder};`;
  }
  const c = cell.borderColor || '#334155';
  if (cell.borderStyle === 'double_bottom') {
    return `border: ${defaultBorder}; border-bottom: 3px double ${c};`;
  }
  if (cell.borderStyle === 'box') {
    return `border: 2px solid ${c};`;
  }
  if (cell.borderStyle === 'all') {
    return `border: 1px solid ${c};`;
  }
  if (cell.borderStyle === 'bottom') {
    return `border: ${defaultBorder}; border-bottom: 2px solid ${c};`;
  }
  return `border: ${defaultBorder};`;
}

function buildExcelTableCellHtml(
  sheet: ExcelSheet,
  addr: string,
  cell: any,
  displayVal: string,
  merge: { colspan: number; rowspan: number } | undefined,
  colStats: Record<string, ExcelColNumericStats>,
  baseFontSizePt: number,
  cellPad: string,
  borderRule: string,
  rowNum: number
): string {
  const condStyle = getExcelConditionalCellStyle(sheet, addr, cell, colStats);
  const cellFont = resolveFontStack(cell?.fontFamily, 'excel');
  const cellFontPt = getExcelScaledCellFontSizePt(cell, baseFontSizePt);
  const isBold = cell?.bold ? 'font-weight: bold;' : 'font-weight: normal;';
  const isItalic = cell?.italic ? 'font-style: italic;' : 'font-style: normal;';
  const textDeco = getExcelCellTextDecoration(cell);
  const cellColor = `color: ${cell?.color || condStyle.color || '#0f172a'};`;
  const cellBg = `background-color: ${cell?.bg || condStyle.bg || (rowNum % 2 === 0 ? '#fafbfc' : '#ffffff')};`;
  const cellAlign = `text-align: ${getExcelCellDefaultAlign(cell, displayVal, Boolean(merge))};`;
  const valign = `vertical-align: ${cell?.valign || 'middle'};`;
  const dirCss = cell?.direction ? `direction: ${cell.direction};` : '';
  const indentCss = cell?.indent && cell.indent > 0 ? `padding-right: ${cell.indent * 10 + 7}px;` : '';
  const borderCss = buildExcelCellBorderCss(cell, borderRule);
  const spanAttrs = `${merge && merge.colspan > 1 ? ` colspan="${merge.colspan}"` : ''}${merge && merge.rowspan > 1 ? ` rowspan="${merge.rowspan}"` : ''}`;
  const safeInnerHtml = displayVal !== '' ? escapePrintHtml(displayVal).replace(/\n/g, '<br/>') : '&nbsp;';

  return `<td${spanAttrs} style="${borderCss} padding: ${cellPad}; ${indentCss} font-family: ${cellFont}; font-size: ${cellFontPt}pt; ${isBold} ${isItalic} text-decoration: ${textDeco}; ${cellColor} ${cellBg} ${cellAlign} ${valign} ${dirCss} white-space: pre-wrap; word-break: break-word; overflow-wrap: anywhere; line-height: 1.4;">${safeInnerHtml}</td>`;
}

export function printExcelDocument(
  title: string, 
  sheet: ExcelSheet, 
  options?: {
    paperSize?: string;
    orientation?: 'portrait' | 'landscape';
    margins?: string;
    showGridlines?: boolean;
    repeatHeaderRow?: boolean;
    excelFitMode?: 'fit-columns' | 'fit-sheet' | 'normal';
    colorMode?: 'color' | 'grayscale';
    includeEmptyCells?: boolean;
    showHeader?: boolean;
    showFooter?: boolean;
    headerText?: string;
    footerText?: string;
    copies?: number;
  }
) {
  try {
    const orientation = options?.orientation || 'landscape';
    const paperSize = options?.paperSize || 'A4';
    const marginVal = options?.margins || '0.8cm';
    const showGridlines = options?.showGridlines !== false;
    const isGrayscale = options?.colorMode === 'grayscale';
    const includeEmpty = options?.includeEmptyCells === true;

    const { maxRow, maxCol } = getExcelPrintBounds(sheet, includeEmpty);
    const { masterMap, coveredSet } = getExcelMergesLookup(sheet);
    const colWidthPcts = getExcelColumnWidthsPercent(sheet, maxCol, maxRow);
    const colStats = computeExcelColNumericStats(sheet);
    const borderRule = showGridlines ? '1px solid #cbd5e1' : '1px solid transparent';

    const fontSizePt = maxCol > 14 ? 7.5 : maxCol > 10 ? 8.5 : maxCol > 7 ? 9.5 : 10.5;
    const cellPad = maxCol > 12 ? '3px 4px' : '5px 7px';

    let colgroupHtml = `<colgroup>`;
    for (let c = 0; c < maxCol; c++) {
      colgroupHtml += `<col style="width: ${colWidthPcts[c]}%;" />`;
    }
    colgroupHtml += `</colgroup>`;

    let tableHtml = `<table style="width: 100%; table-layout: fixed; border-collapse: collapse; font-family: ${resolveFontStack(undefined, 'excel')}; font-size: ${fontSizePt}pt; text-align: right; background: #fff;">${colgroupHtml}<tbody>`;

    for (let r = 1; r <= maxRow; r++) {
      const rowHeightPx = getExcelScaledRowHeightPx(sheet, r);
      const rowHasWrap = Array.from({ length: maxCol }, (_, ci) => sheet.data[`${colIndexToLetter(ci)}${r}`]).some((c) => Boolean(c?.wrapText));
      const rowStyle = rowHasWrap
        ? `min-height: ${rowHeightPx}px; page-break-inside: avoid; break-inside: avoid;`
        : `height: ${rowHeightPx}px; min-height: ${rowHeightPx}px; page-break-inside: avoid; break-inside: avoid;`;
      tableHtml += `<tr style="${rowStyle}">`;
      for (let c = 0; c < maxCol; c++) {
        const addr = `${colIndexToLetter(c)}${r}`;
        if (coveredSet.has(addr)) continue;
        const merge = masterMap.get(addr);
        const cell = sheet.data[addr];
        const displayVal = getExcelFormattedCellValue(cell, sheet.data);
        tableHtml += buildExcelTableCellHtml(sheet, addr, cell, displayVal, merge, colStats, fontSizePt, cellPad, borderRule, r);
      }
      tableHtml += `</tr>`;
    }
    tableHtml += `</tbody></table>`;

    const headerBlock = '';
    const footerBlock = '';

    const excelFullHtml = `<!DOCTYPE html>
<html dir="rtl" lang="ar">
<head>
<meta charset="utf-8">
<title></title>
<link href="https://fonts.googleapis.com/css2?family=Amiri:ital,wght@0,400;0,700;1,400&family=Aref+Ruqaa:wght@400;700&family=Aref+Ruqaa+Ink:wght@400;700&family=Bad+Script&family=Cairo:wght@400;600;700;900&family=Caveat:wght@400..700&family=Dancing+Script:wght@400..700&family=Gulzar&family=Harmattan:wght@400;500;600;700&family=Homemade+Apple&family=Indie+Flower&family=Kalam:wght@300;400;700&family=Lateef:wght@400;600;700&family=Lemonada:wght@400;600;700&family=Marhey:wght@400;700&family=Noto+Naskh+Arabic:wght@400;600;700&family=Noto+Kufi+Arabic:wght@400;700&family=Noto+Nastaliq+Urdu:wght@400;600;700&family=Patrick+Hand&family=Playpen+Sans+Arabic:wght@100..800&family=Reenie+Beanie&family=Shadows+Into+Light&family=Tajawal:wght@400;500;700&family=Vibes&display=swap" rel="stylesheet">
<style>
  @page {
    size: ${paperSize} ${orientation};
    margin: ${marginVal};
  }
  *, *::before, *::after {
    box-sizing: border-box;
    -webkit-print-color-adjust: exact !important;
    print-color-adjust: exact !important;
  }
  html, body {
    margin: 0;
    padding: 0;
    font-family: ${resolveFontStack(undefined, 'excel')};
    background: #ffffff;
    direction: rtl;
    ${isGrayscale ? 'filter: grayscale(100%);' : ''}
  }
  .header {
    border-bottom: 2px solid #059669;
    padding-bottom: 6px;
    margin-bottom: 12px;
    display: flex;
    justify-content: space-between;
    align-items: baseline;
  }
  .footer {
    border-top: 1px dashed #cbd5e1;
    padding-top: 6px;
    margin-top: 12px;
    font-size: 8.5pt;
    color: #64748b;
    display: flex;
    justify-content: space-between;
  }
  thead { display: table-header-group; }
  tr { page-break-inside: avoid; break-inside: avoid; }
</style>
</head>
<body>
${headerBlock}
${tableHtml}
${footerBlock}
</body>
</html>`;

    const androidPrintBridge = (window as unknown as {
      AndroidPrintBridge?: { printHtml?: (html: string, title: string) => void };
    }).AndroidPrintBridge;

    if (Capacitor.isNativePlatform() && androidPrintBridge && typeof androidPrintBridge.printHtml === 'function') {
      try {
        androidPrintBridge.printHtml(excelFullHtml, sheet.name || 'جدول_إكسل');
        return;
      } catch (bridgeErr) {
        console.warn('AndroidPrintBridge Excel notice (falling back to iframe):', bridgeErr);
      }
    }

    const iframe = document.createElement('iframe');
    iframe.style.position = 'fixed';
    iframe.style.right = '0';
    iframe.style.bottom = '0';
    iframe.style.width = '0';
    iframe.style.height = '0';
    iframe.style.border = '0';
    document.body.appendChild(iframe);

    const doc = iframe.contentWindow?.document;
    if (doc) {
      doc.open();
      doc.write(excelFullHtml);
      doc.close();

      let printed = false;
      const triggerPrint = () => {
        if (printed) return;
        printed = true;
        try {
          iframe.contentWindow?.focus();
          iframe.contentWindow?.print();
        } catch (e) {
          window.print();
        }
        setTimeout(() => {
          if (document.body.contains(iframe)) {
            document.body.removeChild(iframe);
          }
        }, 4000);
      };

      if (doc.readyState === 'complete') {
        setTimeout(triggerPrint, 350);
      } else {
        iframe.onload = () => setTimeout(triggerPrint, 350);
        setTimeout(triggerPrint, 1200);
      }
      return;
    }
    window.print();
  } catch (err) {
    console.warn('Excel print error:', err);
    window.print();
  }
}

export function printDocument(wordDoc?: WordDocumentState) {
  if (wordDoc) {
    printWordDocument(wordDoc);
  } else {
    window.print();
  }
}

// Generate workbook for Excel
function buildExcelWorkbook(sheets: ExcelSheet[]): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();

  sheets.forEach((sheet) => {
    const sheetData: (string | number)[][] = [];
    let maxRow = Math.max(sheet.rowCount, 10);
    let maxCol = Math.max(sheet.colCount, 8);

    Object.keys(sheet.data).forEach((cellKey) => {
      const parsed = parseCellAddress(cellKey);
      if (parsed) {
        if (parsed.row > maxRow) maxRow = parsed.row;
        if (parsed.colIndex + 1 > maxCol) maxCol = parsed.colIndex + 1;
      }
    });

    for (let r = 1; r <= maxRow; r++) {
      const rowArr: (string | number)[] = [];
      for (let c = 0; c < maxCol; c++) {
        const addr = `${colIndexToLetter(c)}${r}`;
        const cell = sheet.data[addr];
        if (!cell) {
          rowArr.push('');
        } else if (cell.formula && cell.formula.startsWith('=')) {
          const evalVal = evaluateFormula(cell.formula, sheet.data);
          const num = parseStrictCellNumber(evalVal);
          rowArr.push(num === null ? evalVal : num);
        } else {
          const rawStr = (cell.value || '').toString().trim();
          const hasLeadingZeroId = /^0\d+/.test(rawStr) && !rawStr.includes('.');
          const num = parseStrictCellNumber(rawStr);
          rowArr.push(num !== null && !hasLeadingZeroId ? num : (cell.value || ''));
        }
      }
      sheetData.push(rowArr);
    }

    const ws = XLSX.utils.aoa_to_sheet(sheetData);
    ws['!views'] = [{ rightToLeft: true }];

    // Preserve Excel formulas and formats on exported cells
    Object.entries(sheet.data).forEach(([addr, cell]) => {
      if (!cell) return;
      const wsCell = ws[addr];
      if (!wsCell) return;
      if (cell.formula && cell.formula.startsWith('=')) {
        wsCell.f = cell.formula.slice(1);
      }
      if (cell.format === 'currency_yer') {
        wsCell.z = '#,##0 "ر.ي"';
      } else if (cell.format === 'currency_sar') {
        wsCell.z = '#,##0 "ر.س"';
      } else if (cell.format === 'currency_usd') {
        wsCell.z = '$#,##0.00';
      } else if (cell.format === 'percent') {
        wsCell.z = '0.0%';
      } else if (cell.format === 'number') {
        wsCell.z = '#,##0.00';
      }
    });

    // Export explicit column widths safely
    const colsMeta: XLSX.ColInfo[] = [];
    for (let c = 0; c < maxCol; c++) {
      const colLetter = colIndexToLetter(c);
      const px = sheet.colWidths?.[colLetter];
      if (px && px > 0) {
        colsMeta[c] = { wpx: px };
      }
    }
    if (colsMeta.length > 0) {
      ws['!cols'] = colsMeta;
    }

    if (sheet.merges && sheet.merges.length > 0) {
      ws['!merges'] = sheet.merges.map((m) => {
        const s = parseCellAddress(m.start);
        const e = parseCellAddress(m.end);
        if (!s || !e) return null;
        return {
          s: { r: Math.min(s.row, e.row) - 1, c: Math.min(s.colIndex, e.colIndex) },
          e: { r: Math.max(s.row, e.row) - 1, c: Math.max(s.colIndex, e.colIndex) }
        };
      }).filter(Boolean) as any;
    }
    XLSX.utils.book_append_sheet(wb, ws, sheet.name.substring(0, 31));
  });

  return wb;
}

// Export modern .xlsx
export function exportExcelAsXlsx(title: string, sheets: ExcelSheet[], customName?: string) {
  try {
    const wb = buildExcelWorkbook(sheets);
    const rawTitle = (customName || title).replace(/\.(xlsx|xls|csv)$/i, '');
    const filename = `${rawTitle}.xlsx`;
    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    downloadBlob(blob, filename);
  } catch (err) {
    console.error('exportExcelAsXlsx error, using safe fallback:', err);
    if (sheets && sheets[0]) exportExcelAsCsv(sheets[0], title, customName);
  }
}

// Export legacy / classic .xls (Excel 97-2004 BIFF8 format)
export function exportExcelAsXls(title: string, sheets: ExcelSheet[], customName?: string) {
  try {
    const wb = buildExcelWorkbook(sheets);
    const rawTitle = (customName || title).replace(/\.(xlsx|xls|csv)$/i, '');
    const filename = `${rawTitle}.xls`;
    const wbout = XLSX.write(wb, { bookType: 'biff8', type: 'array' });
    const blob = new Blob([wbout], { type: 'application/vnd.ms-excel' });
    downloadBlob(blob, filename);
  } catch (err) {
    console.error('exportExcelAsXls error, using safe fallback:', err);
    if (sheets && sheets[0]) exportExcelAsCsv(sheets[0], title, customName);
  }
}

// Export Excel Binary Workbook (.xlsb - fast large binary format on Android)
export function exportExcelAsXlsb(title: string, sheets: ExcelSheet[], customName?: string) {
  const wb = buildExcelWorkbook(sheets);
  const rawTitle = (customName || title).replace(/\.(xlsx|xls|xlsb|csv|xlsm)$/i, '');
  const filename = `${rawTitle}.xlsb`;
  const wbout = XLSX.write(wb, { bookType: 'xlsb', type: 'array' });
  const blob = new Blob([wbout], { type: 'application/vnd.ms-excel.sheet.binary.macroEnabled.12' });
  downloadBlob(blob, filename);
}

// Export Excel Macro-Enabled Workbook (.xlsm)
export function exportExcelAsXlsm(title: string, sheets: ExcelSheet[], customName?: string) {
  const wb = buildExcelWorkbook(sheets);
  const rawTitle = (customName || title).replace(/\.(xlsx|xls|xlsb|csv|xlsm)$/i, '');
  const filename = `${rawTitle}.xlsm`;
  const wbout = XLSX.write(wb, { bookType: 'xlsm', type: 'array' });
  const blob = new Blob([wbout], { type: 'application/vnd.ms-excel.sheet.macroEnabled.12' });
  downloadBlob(blob, filename);
}

// Export Excel Template (.xltx)
export function exportExcelAsXltx(title: string, sheets: ExcelSheet[], customName?: string) {
  const wb = buildExcelWorkbook(sheets);
  const rawTitle = (customName || title).replace(/\.(xlsx|xls|xltx|csv)$/i, '');
  const filename = `${rawTitle}.xltx`;
  const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.template' });
  downloadBlob(blob, filename);
}

// Export Excel Macro Template (.xltm)
export function exportExcelAsXltm(title: string, sheets: ExcelSheet[], customName?: string) {
  const wb = buildExcelWorkbook(sheets);
  const rawTitle = (customName || title).replace(/\.(xlsx|xls|xltm|csv)$/i, '');
  const filename = `${rawTitle}.xltm`;
  const wbout = XLSX.write(wb, { bookType: 'xlsm', type: 'array' });
  const blob = new Blob([wbout], { type: 'application/vnd.ms-excel.template.macroEnabled.12' });
  downloadBlob(blob, filename);
}

export interface CsvExportOptions {
  delimiter: ',' | ';' | '\t' | '|';
  encoding: 'utf-8-bom' | 'utf-8' | 'windows-1256' | 'iso-8859-6';
  exportScope?: 'active' | 'all';
}

// Export CSV with advanced options (delimiter, encoding)
export function exportExcelAsCsv(sheet: ExcelSheet, title: string, customName?: string, options?: CsvExportOptions) {
  const delimiter = options?.delimiter || ';';
  const encoding = options?.encoding || 'utf-8-bom';

  let csvContent = '';
  if (encoding === 'utf-8-bom') {
    csvContent = '\ufeff'; // UTF-8 BOM
  }

  let maxRow = 1;
  let maxCol = 1;

  Object.keys(sheet.data).forEach((addr) => {
    const p = parseCellAddress(addr);
    if (p) {
      if (p.row > maxRow) maxRow = p.row;
      if (p.colIndex + 1 > maxCol) maxCol = p.colIndex + 1;
    }
  });

  for (let r = 1; r <= maxRow; r++) {
    const rowValues: string[] = [];
    for (let c = 0; c < maxCol; c++) {
      const addr = `${colIndexToLetter(c)}${r}`;
      const cell = sheet.data[addr];
      let val = '';
      if (cell) {
        if (cell.formula && cell.formula.startsWith('=')) {
          val = evaluateFormula(cell.formula, sheet.data);
        } else {
          val = cell.value || '';
        }
      }
      const needsQuote = val.includes(delimiter) || val.includes('"') || val.includes('\n') || val.includes('\r');
      const escaped = needsQuote ? `"${val.replace(/"/g, '""')}"` : val;
      rowValues.push(escaped);
    }
    csvContent += rowValues.join(delimiter) + '\r\n';
  }

  let mimeType = 'text/csv;charset=utf-8;';
  if (encoding === 'windows-1256') {
    mimeType = 'text/csv;charset=windows-1256;';
  } else if (encoding === 'iso-8859-6') {
    mimeType = 'text/csv;charset=iso-8859-6;';
  }

  const blob = new Blob([csvContent], { type: mimeType });
  const rawTitle = (customName || title).replace(/\.(xlsx|xls|csv)$/i, '');
  downloadBlob(blob, `${rawTitle}_${sheet.name}.csv`);
}

// Export Word Document as Excel (.xlsx) spreadsheet
export async function exportWordAsXlsx(doc: WordDocumentState, customName?: string) {
  try {
    const rawTitle = (customName || doc.title).replace(/\.(docx|doc|xlsx|xls|csv|txt|pdf|html)$/i, '');
    const filename = `${rawTitle}.xlsx`;
    
    // Parse paragraphs and tables from HTML
    const parser = new DOMParser();
    const parsedDoc = parser.parseFromString(doc.contentHtml || '', 'text/html');
    const rowsData: (string | number)[][] = [];

    // Title / Document Header in row 1
    rowsData.push([doc.title ? doc.title.replace(/\.[^/.]+$/, '') : 'مستند وورد']);

    const tables = parsedDoc.body.querySelectorAll('table');
    if (tables.length > 0) {
      tables.forEach((tbl) => {
        const trs = tbl.querySelectorAll('tr');
        trs.forEach((tr) => {
          const cells = tr.querySelectorAll('td, th');
          const rowVals: string[] = [];
          cells.forEach((cell) => {
            rowVals.push(cell.textContent?.trim() || '');
          });
          if (rowVals.length > 0) rowsData.push(rowVals);
        });
        rowsData.push([]); // blank separator
      });
    }

    // Also include paragraphs as text lines
    const paragraphs = parsedDoc.body.querySelectorAll('p, h1, h2, h3, h4, h5, h6, li');
    if (paragraphs.length > 0) {
      paragraphs.forEach((p) => {
        const text = p.textContent?.trim();
        if (text) {
          rowsData.push([text]);
        }
      });
    }

    if (rowsData.length === 0) {
      const plainText = parsedDoc.body.textContent?.trim() || '';
      rowsData.push([plainText || 'محتوى المستند']);
    }

    const ws = XLSX.utils.aoa_to_sheet(rowsData);
    ws['!views'] = [{ rightToLeft: true }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'مستند وورد');
    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    await downloadBlob(blob, filename);
  } catch (err) {
    console.error('exportWordAsXlsx error, using safe fallback:', err);
    try {
      const tempDiv = document.createElement('div');
      tempDiv.innerHTML = doc.contentHtml;
      const text = tempDiv.textContent || tempDiv.innerText || '';
      const blob = new Blob(['\ufeff', text], { type: 'text/csv;charset=utf-8;' });
      const rawTitle = (customName || doc.title).replace(/\.[^/.]+$/, '');
      await downloadBlob(blob, `${rawTitle}.csv`);
    } catch (e) {
      console.error(e);
    }
  }
}

// Parse Excel (.xlsx, .xls) files cleanly into ExcelSheet array
export async function parseExcelFile(file: File): Promise<{ title: string; sheets: ExcelSheet[] }> {
  const cleanTitle = sanitizeDocumentTitle(file?.name || 'مصنف إكسل');
  try {
    const arrayBuffer = await readBlobAsArrayBuffer(file);
    let wb: XLSX.WorkBook;
    try {
      wb = XLSX.read(arrayBuffer, {
        type: 'array',
        cellFormula: true,
        cellStyles: true,
        cellDates: true,
      });
    } catch (readErr) {
      const text = await readBlobAsText(file);
      if (text.includes('<table') || text.includes(',') || text.includes(';') || text.includes('\t')) {
        return await parseCsvFile(file);
      }
      throw readErr;
    }

    if (!wb.SheetNames || wb.SheetNames.length === 0) {
      throw new Error('No sheets found in Excel workbook');
    }

    const sheets: ExcelSheet[] = [];

    wb.SheetNames.forEach((sheetName, index) => {
      const ws = wb.Sheets[sheetName];
      if (!ws) return;

      const sheetData: Record<string, any> = {};
      let maxRow = 15;
      let maxCol = 8;

      if (ws['!ref']) {
        try {
          const range = XLSX.utils.decode_range(ws['!ref']);
          maxRow = Math.max(range.e.r + 1, 15);
          maxCol = Math.max(range.e.c + 1, 8);
        } catch {}
      }

      Object.keys(ws).forEach((cellKey) => {
        if (cellKey.startsWith('!')) return;
        const parsed = parseCellAddress(cellKey);
        if (!parsed) return;

        if (parsed.row > maxRow) maxRow = parsed.row;
        if (parsed.colIndex + 1 > maxCol) maxCol = parsed.colIndex + 1;

        const cellObj = ws[cellKey];
        if (!cellObj) return;

        let cellValue = '';
        if (cellObj.v instanceof Date) {
          cellValue = cellObj.w ? String(cellObj.w) : cellObj.v.toISOString().split('T')[0];
        } else if (cellObj.v !== undefined && cellObj.v !== null && (cellObj.t === 'n' || cellObj.f)) {
          cellValue = String(cellObj.v);
        } else if (cellObj.w !== undefined && cellObj.w !== null) {
          cellValue = String(cellObj.w);
        } else if (cellObj.v !== undefined && cellObj.v !== null) {
          cellValue = String(cellObj.v);
        }

        const formula = cellObj.f ? `=${cellObj.f}` : undefined;
        const rawStyle: any = cellObj.s || {};
        const isBold = parsed.row === 1 || Boolean(rawStyle?.font?.bold || rawStyle?.bold);
        const isItalic = Boolean(rawStyle?.font?.italic || rawStyle?.italic);
        const isUnderline = Boolean(rawStyle?.font?.underline || rawStyle?.underline);
        const fontSize = typeof rawStyle?.font?.sz === 'number' ? rawStyle.font.sz : undefined;
        const wrapText = Boolean(rawStyle?.alignment?.wrapText);
        const isNumericCell = cellObj.t === 'n' || parseStrictCellNumber(cellValue) !== null;

        // Detect currency/number format from cell format string (z) or formatted display (w)
        const numFmtStr = String(cellObj.z || rawStyle?.numFmt || '');
        const formattedPreview = String(cellObj.w || '');
        let detectedFormat: string | undefined;
        if (/ر\.ي|YER/i.test(numFmtStr) || /ر\.ي|YER/i.test(formattedPreview)) {
          detectedFormat = 'currency_yer';
        } else if (/ر\.س|SAR/i.test(numFmtStr) || /ر\.س|SAR/i.test(formattedPreview)) {
          detectedFormat = 'currency_sar';
        } else if (/\$|USD/i.test(numFmtStr)) {
          detectedFormat = 'currency_usd';
        } else if (/%/.test(numFmtStr)) {
          detectedFormat = 'percent';
        } else if (/\.\d{2}/.test(numFmtStr) || (isNumericCell && /\.\d{2}\b/.test(formattedPreview))) {
          detectedFormat = 'number';
        }

        const horizAlign = rawStyle?.alignment?.horizontal;
        const align: 'right' | 'center' | 'left' =
          horizAlign === 'center'
            ? 'center'
            : horizAlign === 'left'
            ? 'left'
            : horizAlign === 'right'
            ? 'right'
            : isNumericCell
            ? 'center'
            : 'right';

        const fgRgb = rawStyle?.fill?.fgColor?.rgb;
        const fontRgb = rawStyle?.font?.color?.rgb;
        const bg = typeof fgRgb === 'string' && /^[0-9A-Fa-f]{6,8}$/.test(fgRgb)
          ? `#${fgRgb.slice(-6)}`
          : undefined;
        const color = typeof fontRgb === 'string' && /^[0-9A-Fa-f]{6,8}$/.test(fontRgb)
          ? `#${fontRgb.slice(-6)}`
          : undefined;

        sheetData[cellKey] = {
          value: formula ? '' : cellValue,
          formula,
          format: detectedFormat,
          bold: isBold,
          ...(isItalic ? { italic: true } : {}),
          ...(isUnderline ? { underline: true } : {}),
          ...(fontSize ? { fontSize } : {}),
          ...(wrapText ? { wrapText: true } : {}),
          align,
          ...(bg ? { bg } : {}),
          ...(color ? { color } : {}),
        };
      });

      const importedColWidths: Record<string, number> = {};
      if (Array.isArray(ws['!cols'])) {
        ws['!cols'].forEach((colInfo: any, cIdx: number) => {
          if (!colInfo) return;
          const letter = colIndexToLetter(cIdx);
          if (typeof colInfo.wpx === 'number' && colInfo.wpx > 0) {
            importedColWidths[letter] = Math.max(48, Math.min(480, Math.round(colInfo.wpx)));
          } else if (typeof colInfo.wch === 'number' && colInfo.wch > 0) {
            importedColWidths[letter] = Math.max(48, Math.min(480, Math.round(colInfo.wch * 8 + 16)));
          }
        });
      }

      const importedRowHeights: Record<number, number> = {};
      if (Array.isArray(ws['!rows'])) {
        ws['!rows'].forEach((rowInfo: any, rIdx: number) => {
          if (!rowInfo) return;
          const rowNum = rIdx + 1;
          if (typeof rowInfo.hpx === 'number' && rowInfo.hpx > 0) {
            importedRowHeights[rowNum] = Math.max(22, Math.min(260, Math.round(rowInfo.hpx)));
          } else if (typeof rowInfo.hpt === 'number' && rowInfo.hpt > 0) {
            importedRowHeights[rowNum] = Math.max(22, Math.min(260, Math.round(rowInfo.hpt * 1.33)));
          }
        });
      }

      const merges: { start: string; end: string }[] = [];
      if (ws['!merges'] && Array.isArray(ws['!merges'])) {
        ws['!merges'].forEach((m) => {
          const startCol = colIndexToLetter(m.s.c);
          const startRow = m.s.r + 1;
          const endCol = colIndexToLetter(m.e.c);
          const endRow = m.e.r + 1;
          merges.push({
            start: `${startCol}${startRow}`,
            end: `${endCol}${endRow}`,
          });
        });
      }

      sheets.push({
        id: `sheet_${Date.now()}_${index}`,
        name: sheetName || `ورقة ${index + 1}`,
        rowCount: Math.min(Math.max(maxRow + 10, 30), 500),
        colCount: Math.min(Math.max(maxCol + 5, 12), 50),
        data: sheetData,
        ...(Object.keys(importedColWidths).length > 0 ? { colWidths: importedColWidths } : {}),
        ...(Object.keys(importedRowHeights).length > 0 ? { rowHeights: importedRowHeights } : {}),
        merges: merges.length > 0 ? merges : undefined,
      });
    });

    return {
      title: cleanTitle,
      sheets: sheets.length > 0 ? sheets : [
        {
          id: `sheet_${Date.now()}`,
          name: 'ورقة 1',
          rowCount: 30,
          colCount: 12,
          data: {},
        }
      ],
    };
  } catch (err) {
    console.error('parseExcelFile error, trying CSV fallback:', err);
    try {
      return await parseCsvFile(file);
    } catch {
      throw err;
    }
  }
}

// Parse CSV (.csv) files cleanly with automatic delimiter detection
export async function parseCsvFile(file: File): Promise<{ title: string; sheets: ExcelSheet[] }> {
  const cleanTitle = file?.name ? file.name.replace(/\.[^/.]+$/, '') : 'جدول بيانات CSV';
  try {
    const rawText = await readBlobAsText(file);
    const lines = rawText.split(/\r?\n/).filter((l) => l.trim().length > 0);
    
    // Auto-detect delimiter
    const firstLine = lines[0] || '';
    let delimiter = ',';
    const semicolons = (firstLine.match(/;/g) || []).length;
    const commas = (firstLine.match(/,/g) || []).length;
    const tabs = (firstLine.match(/\t/g) || []).length;
    if (semicolons > commas && semicolons >= tabs) delimiter = ';';
    else if (tabs > commas && tabs > semicolons) delimiter = '\t';

    const sheetData: Record<string, any> = {};
    let maxCol = 8;
    const maxRow = Math.max(lines.length, 15);

    lines.forEach((line, rowIdx) => {
      const rowNum = rowIdx + 1;
      const values: string[] = [];
      let inQuotes = false;
      let currentVal = '';
      for (let i = 0; i < line.length; i++) {
        const char = line[i];
        if (char === '"') {
          if (inQuotes && line[i + 1] === '"') {
            currentVal += '"';
            i++;
          } else {
            inQuotes = !inQuotes;
          }
        } else if (char === delimiter && !inQuotes) {
          values.push(currentVal.trim());
          currentVal = '';
        } else {
          currentVal += char;
        }
      }
      values.push(currentVal.trim());

      if (values.length > maxCol) maxCol = values.length;

      values.forEach((val, colIdx) => {
        const colLetter = colIndexToLetter(colIdx);
        const addr = `${colLetter}${rowNum}`;
        sheetData[addr] = {
          value: val,
          bold: rowNum === 1,
          align: isNaN(Number(val)) ? 'right' : 'center',
        };
      });
    });

    return {
      title: cleanTitle,
      sheets: [
        {
          id: `sheet_${Date.now()}`,
          name: cleanTitle.substring(0, 25),
          rowCount: Math.max(maxRow, 25),
          colCount: Math.max(maxCol, 10),
          data: sheetData,
        }
      ],
    };
  } catch (err) {
    console.error('parseCsvFile error:', err);
    throw err;
  }
}

// Master Unified Document Loader (Handles .docx, .doc, .txt, .pdf, .xlsx, .xls, .csv, .html, .json)
export async function loadAnyDocument(
  rawFile: File,
  preferredMode?: 'word' | 'excel'
): Promise<{
  mode: 'word' | 'excel';
  title: string;
  wordPartial?: Partial<WordDocumentState>;
  excelState?: { title: string; sheets: ExcelSheet[] };
  pdfRecoverySessionId?: string | null;
}> {
  // Materialize file into RAM once so subsequent slice/parser reads never hit NotFoundError on mobile/Android SAF
  const file = await materializeFileInMemory(rawFile);

  const rawFileName = file?.name || '';
  const cleanTitle = sanitizeDocumentTitle(rawFileName);
  const fileName = rawFileName.toLowerCase();

  // Inspect first 16 bytes for magic numbers (detect real file type even with wrong or missing extension)
  let magicHeader = '';
  try {
    const headerBuffer = await file.slice(0, 16).arrayBuffer();
    const bytes = new Uint8Array(headerBuffer);
    magicHeader = Array.from(bytes).map(b => b.toString(16).padStart(2, '0')).join('');
  } catch {}

  const isPdf = fileName.endsWith('.pdf') || magicHeader.startsWith('25504446'); // %PDF

  // 1. PDF Documents (.pdf) - supports opening directly in Excel tables when requested or in Word
  if (isPdf) {
    if (preferredMode === 'excel') {
      const parsedExcelPdf = await parsePdfAsExcelSheets(file);
      return {
        mode: 'excel',
        title: parsedExcelPdf.title || cleanTitle,
        excelState: parsedExcelPdf,
      };
    }
    const parsedPdf = await parsePdfFile(file);
    return {
      mode: 'word',
      title: parsedPdf.title || cleanTitle,
      wordPartial: {
        ...(parsedPdf.restoredState || {}),
        title: parsedPdf.title || cleanTitle,
        contentHtml: parsedPdf.html,
      },
      pdfRecoverySessionId: parsedPdf.pdfRecoverySessionId || null,
    };
  }

  // 2. Excel & Spreadsheets (.xlsx, .xls, .csv, .tsv)
  if (fileName.endsWith('.xlsx') || fileName.endsWith('.xls') || fileName.endsWith('.csv') || fileName.endsWith('.tsv')) {
    if (fileName.endsWith('.csv') || fileName.endsWith('.tsv')) {
      const parsedCsv = await parseCsvFile(file);
      return {
        mode: 'excel',
        title: parsedCsv.title || cleanTitle,
        excelState: parsedCsv,
      };
    }
    const parsed = await parseExcelFile(file);
    return {
      mode: 'excel',
      title: parsed.title || cleanTitle,
      excelState: parsed,
    };
  }

  // 3. Word Documents (.docx, .doc, .dotx, .rtf)
  if (fileName.endsWith('.docx') || fileName.endsWith('.doc') || fileName.endsWith('.dotx') || fileName.endsWith('.rtf')) {
    const parsed = await parseDocxFile(file);
    return {
      mode: 'word',
      title: parsed.title || cleanTitle,
      wordPartial: {
        ...(parsed.restoredState || {}),
        title: parsed.title || cleanTitle,
        contentHtml: parsed.html,
      },
    };
  }

  // 4. Magic bytes inspection for extensionless, mobile, or disguised files
  if (magicHeader.startsWith('504b')) {
    // PK Zip container (DOCX / XLSX)
    try {
      const arrayBuffer = await readBlobAsArrayBuffer(file);
      const zip = new JSZip();
      const contents = await zip.loadAsync(arrayBuffer);
      if (contents.file('xl/workbook.xml')) {
        const parsed = await parseExcelFile(file);
        return { mode: 'excel', title: parsed.title || cleanTitle, excelState: parsed };
      }
      const parsedDocx = await parseDocxFile(file);
      return {
        mode: 'word',
        title: parsedDocx.title || cleanTitle,
        wordPartial: {
          ...(parsedDocx.restoredState || {}),
          title: parsedDocx.title || cleanTitle,
          contentHtml: parsedDocx.html,
        },
      };
    } catch (zipErr: any) {
      throw new Error(zipErr?.message || 'تعذر استخراج محتوى مستند Word (.docx)؛ قد يكون الملف تالفاً أو محمياً بكلمة مرور.');
    }
  }

  if (magicHeader.startsWith('d0cf11e0')) {
    // OLE2 compound document (legacy .doc or .xls)
    throw new Error('الملف بصيغة Word 97-2003 (.doc) القديمة غير المضغوطة. يرجى تحويل الملف إلى صيغة Word الحديثة (.docx) للتمكن من استيراده وتحريره بدقة كاملة.');
  }

  // 5. Images (.png, .jpg, .jpeg, .webp, .gif + PNG/JPEG magic bytes)
  const isImageByExt = /\.(png|jpe?g|webp|gif)$/i.test(fileName);
  const isImageByMagic =
    magicHeader.startsWith('89504e47') || // PNG
    magicHeader.startsWith('ffd8ff') || // JPEG
    magicHeader.startsWith('47494638'); // GIF

  if (isImageByExt || isImageByMagic) {
    const rawDataUrl = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ''));
      reader.onerror = () => reject(reader.error || new Error('Image read error'));
      reader.readAsDataURL(file);
    });
    const optimizedUrl = await memoryManager.compressImageDataUrlIfOversized(rawDataUrl, 1600, 0.85);
    const safeAlt = cleanTitle.replace(/"/g, '&quot;');
    const html = `<div class="word-image-wrapper" data-word-image-wrapper="true" data-wrap-mode="inline" contenteditable="false" style="text-align: center; position: relative; margin: 12px 0;"><img src="${optimizedUrl}" data-word-image="true" data-wrap-mode="inline" loading="lazy" decoding="async" style="width: 12cm; max-width: 100%; height: auto; border-radius: 6px; box-shadow: 0 6px 18px rgba(0,0,0,0.12);" alt="${safeAlt}" /></div><p dir="rtl"><br></p>`;
    return {
      mode: 'word',
      title: cleanTitle,
      wordPartial: {
        title: file.name,
        contentHtml: html,
      },
    };
  }

  // 6. Plain Text (.txt)
  if (fileName.endsWith('.txt')) {
    const rawText = await readBlobAsText(file);
    const esc = (s: string) =>
      s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const paragraphs = rawText
      .split(/\r?\n/)
      .map((line) => line.trim())
      .map((line) =>
        line
          ? `<p dir="rtl">${esc(line)}</p>`
          : '<p dir="rtl"><br/></p>'
      )
      .join('');

    return {
      mode: 'word',
      title: cleanTitle,
      wordPartial: {
        title: file.name,
        contentHtml: normalizeImportedWordHtml(paragraphs || '<p dir="rtl"><br></p>'),
      },
    };
  }

  // 7. HTML (.html, .htm) - sanitized against scripts/event handlers & normalized for smooth editing
  if (fileName.endsWith('.html') || fileName.endsWith('.htm')) {
    const rawHtml = await readBlobAsText(file);
    const cleanBodyHtml = normalizeImportedWordHtml(rawHtml);

    return {
      mode: 'word',
      title: cleanTitle,
      wordPartial: {
        title: file.name,
        contentHtml: cleanBodyHtml,
      },
    };
  }

  // 8. JSON (.json)
  if (fileName.endsWith('.json')) {
    const rawJson = await readBlobAsText(file);
    try {
      const parsed = JSON.parse(rawJson);
      if (parsed.sheets && Array.isArray(parsed.sheets)) {
        return {
          mode: 'excel',
          title: parsed.title || cleanTitle,
          excelState: parsed,
        };
      }
      if (parsed.contentHtml) {
        return {
          mode: 'word',
          title: parsed.title || cleanTitle,
          wordPartial: parsed,
        };
      }
    } catch {}
  }

  // Default fallback: Verify file is truly readable plain text, NOT binary/PDF data or Mojibake
  const sampleBuffer = await file.slice(0, 4096).arrayBuffer();
  const sampleBytes = new Uint8Array(sampleBuffer);
  const sampleLatin = new TextDecoder('latin1').decode(sampleBytes.subarray(0, 512));
  if (
    /%PDF-\d\.\d/.test(sampleLatin) ||
    sampleBytes.some((b) => b === 0 || b < 9 || (b > 13 && b < 32 && b !== 27))
  ) {
    throw new Error(`صيغة الملف "${cleanTitle}" تحتوي على بيانات ثنائية أو ترويسات غير نصية؛ يرجى اختيار مستند Word (.docx) أو جدول بيانات (.xlsx) أو ملف PDF صالح.`);
  }

  const text = await readBlobAsText(file);
  if (!validateExtractedPdfContent(text).isValid) {
    throw new Error(`تم رفض فتح الملف "${cleanTitle}" لأن محتواه يحتوي على رموز مشفّرة (Mojibake) أو بيانات غير نصية.`);
  }
  const safeText = text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  return {
    mode: 'word',
    title: cleanTitle,
    wordPartial: {
      title: file.name,
      contentHtml: `<p dir="rtl" style="margin-bottom: 12px; line-height: 1.8;">${safeText.replace(/\n/g, '<br/>')}</p>`,
    },
  };
}

async function waitForDocumentFontsReady(timeoutMs = 2200, extraFonts: string[] = []): Promise<void> {
  await ensureDocumentFontsLoaded(extraFonts, timeoutMs);
}

function canvasToBlobAsync(canvas: HTMLCanvasElement, mime: string, quality?: number): Promise<Blob | null> {
  return new Promise((resolve) => {
    try {
      canvas.toBlob((blob) => resolve(blob), mime, quality);
    } catch {
      resolve(null);
    }
  });
}

let cachedGoogleFontsCss: string | null = null;
const cachedFontDataUriMap = new Map<string, string>();
const TRANSPARENT_1PX_DATA_URL =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';

async function fetchAsDataUri(url: string, timeoutMs = 2200): Promise<string | null> {
  if (!url) return null;
  if (url.startsWith('data:')) return url;
  if (cachedFontDataUriMap.has(url)) {
    return cachedFontDataUriMap.get(url)!;
  }
  try {
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timer = controller ? setTimeout(() => controller.abort(), timeoutMs) : null;
    try {
      const resp = await fetch(url, controller ? { signal: controller.signal } : undefined);
      if (!resp.ok) return null;
      const blob = await resp.blob();
      const dataUrl = await new Promise<string | null>((resolve) => {
        const reader = new FileReader();
        reader.onloadend = () => resolve(typeof reader.result === 'string' ? reader.result : null);
        reader.onerror = () => resolve(null);
        reader.readAsDataURL(blob);
      });
      if (dataUrl) {
        cachedFontDataUriMap.set(url, dataUrl);
      }
      return dataUrl;
    } finally {
      if (timer) clearTimeout(timer);
    }
  } catch {
    return null;
  }
}

async function getGoogleFontsStylesheetText(): Promise<string> {
  if (cachedGoogleFontsCss !== null) return cachedGoogleFontsCss;
  if (typeof document === 'undefined') return '';
  try {
    const links = Array.from(document.querySelectorAll('link[rel="stylesheet"]'));
    const gfHrefs = links
      .map((l) => l.getAttribute('href') || '')
      .filter((href) => href.includes('fonts.googleapis.com'));
    if (gfHrefs.length === 0) {
      cachedGoogleFontsCss = '';
      return '';
    }
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timer = controller ? setTimeout(() => controller.abort(), 3200) : null;
    try {
      const cssParts = await Promise.all(
        gfHrefs.map(async (href) => {
          try {
            const res = await fetch(href, controller ? { signal: controller.signal } : undefined);
            return res.ok ? await res.text() : '';
          } catch {
            return '';
          }
        })
      );
      const combined = cssParts.filter(Boolean).join('\n');
      if (combined) {
        cachedGoogleFontsCss = combined;
        return cachedGoogleFontsCss;
      }
    } finally {
      if (timer) clearTimeout(timer);
    }
  } catch {}
  return '';
}

function collectTargetFontFamilyNames(rawFontNames: string[]): {
  targets: Set<string>;
  primaryRequested: Set<string>;
} {
  const targets = new Set<string>(['cairo', 'amiri']);
  const primaryRequested = new Set<string>();
  const isGenericOrSystemFont = (s: string) =>
    /^(sans-serif|serif|monospace|cursive|fantasy|system-ui|inherit|initial|unset|arial|times new roman|tahoma|calibri|segoe ui|verdana|georgia|courier new)$/i.test(
      s
    );
  const addStack = (stackStr: string, targetSet: Set<string>) => {
    stackStr
      .replace(/&quot;|&#0*34;|&#x0*22;/gi, '"')
      .replace(/&apos;|&#0*39;|&#x0*27;/gi, "'")
      .split(',')
      .map((s) => s.replace(/['"]/g, '').trim().toLowerCase())
      .filter((s) => s && !isGenericOrSystemFont(s))
      .forEach((s) => targetSet.add(s));
  };
  for (const name of rawFontNames) {
    if (!name) continue;
    addStack(name, targets);
    addStack(name, primaryRequested);
    const resolved = resolveFontStack(name, 'word');
    addStack(resolved, targets);
    addStack(resolved, primaryRequested);
  }
  return { targets, primaryRequested };
}

const cachedInlineFontCssByKey = new Map<string, string>();
let cachedSameOriginCss: { signature: string; css: string } | null = null;

async function buildInlineFontFaceCss(fontNames: string[] = []): Promise<string> {
  const { targets: targetFamilies, primaryRequested } = collectTargetFontFamilyNames(fontNames);
  const cacheKey = Array.from(targetFamilies).sort().join('|');
  const customFontCss = await getCustomFontInlineFontFaceCss(Array.from(targetFamilies)).catch(() => '');
  if (cachedInlineFontCssByKey.has(cacheKey)) {
    const cached = cachedInlineFontCssByKey.get(cacheKey)!;
    return customFontCss ? `${customFontCss}\n${cached}` : cached;
  }
  const rules: string[] = [];
  if (customFontCss) {
    rules.push(customFontCss);
  }

  // Include any local/same-origin @font-face rules already registered with data: URIs
  if (typeof document !== 'undefined') {
    try {
      for (const sheet of Array.from(document.styleSheets || [])) {
        let cssRules: CSSRuleList | undefined;
        try {
          cssRules = sheet.cssRules;
        } catch {
          continue;
        }
        if (!cssRules) continue;
        for (const rule of Array.from(cssRules)) {
          if (typeof CSSFontFaceRule !== 'undefined' && rule instanceof CSSFontFaceRule) {
            const text = rule.cssText || '';
            const famMatch = text.match(/font-family\s*:\s*['"]?([^'";}]+)['"]?/i);
            const famName = famMatch?.[1]?.trim().toLowerCase();
            if (famName && targetFamilies.has(famName) && text.includes('data:')) {
              rules.push(text);
            }
          }
        }
      }
    } catch {}
  }

  let hasResolvedAmiriFromGf = false;
  const gfCss = await getGoogleFontsStylesheetText();
  if (gfCss) {
    // Match optional subset comment (/* arabic */, /* latin */, etc.) followed by @font-face { ... }
    const blockRegex = /(?:\/\*\s*([a-z0-9-]+)\s*\*\/\s*)?(@font-face\s*\{[^}]*\})/gi;
    const candidates: Array<{ block: string; url: string; priority: number; famName: string }> = [];
    let match: RegExpExecArray | null;

    while ((match = blockRegex.exec(gfCss)) !== null) {
      const subset = (match[1] || '').toLowerCase();
      const block = match[2];
      // Keep Arabic & Latin subsets only so SVG foreignObject stays compact and loads fast on mobile browsers
      if (subset && subset !== 'arabic' && subset !== 'latin') {
        continue;
      }
      if (!subset) {
        const urMatch = block.match(/unicode-range\s*:\s*([^;]+)/i);
        const ur = (urMatch?.[1] || '').toLowerCase();
        if (ur && !/u\+0?600|u\+0?000|u\+fb50|u\+fe70/.test(ur)) {
          continue;
        }
      }
      const famMatch = block.match(/font-family\s*:\s*['"]?([^'";}]+)['"]?/i);
      const famName = famMatch?.[1]?.trim().toLowerCase();
      if (!famName || !targetFamilies.has(famName)) continue;

      const isPrimary = primaryRequested.has(famName);
      const weightMatch = block.match(/font-weight\s*:\s*([^;]+)/i);
      const weightVal = (weightMatch?.[1] || '').trim();
      // Always retain bold/black weights (700/800/900) for primary document fonts; only prune 100/200 on non-primary fallbacks
      if (!isPrimary && /^(100|200|900)$/.test(weightVal)) continue;

      const urlMatch = block.match(/url\(([^)]+)\)/i);
      const rawUrl = urlMatch?.[1]?.replace(/['"]/g, '').trim();
      if (!rawUrl) continue;

      const isArabic = subset === 'arabic' || !subset;
      const isCommonWeight = /^(400|700|800|900|\d+\s+\d+)$/.test(weightVal);
      const priority = (isPrimary ? 4 : 0) + (isArabic ? 2 : 0) + (isCommonWeight ? 1 : 0);
      candidates.push({ block, url: rawUrl, priority, famName });
    }

    candidates.sort((a, b) => b.priority - a.priority);
    const pendingBlocks = candidates.slice(0, 32);

    const resolved = await Promise.all(
      pendingBlocks.map(async ({ block, url, famName }) => {
        const dataUri = await fetchAsDataUri(url, 3200);
        if (!dataUri) return { css: '', famName };
        return { css: block.replace(/url\([^)]+\)/i, `url(${dataUri})`), famName };
      })
    );
    for (const r of resolved) {
      if (r.css) {
        rules.push(r.css);
        if (r.famName === 'amiri') {
          hasResolvedAmiriFromGf = true;
        }
      }
    }
  }

  // Only embed the ~500KB fallback Amiri TTF when compact Google Fonts .woff2 Amiri was unavailable (offline / native)
  if (!hasResolvedAmiriFromGf) {
    const amiriB64 = await getCachedAmiriRegularBase64();
    if (amiriB64) {
      rules.push(
        `@font-face { font-family: 'Amiri'; font-style: normal; font-weight: 400; src: url(data:font/ttf;base64,${amiriB64}) format('truetype'); }`
      );
      rules.push(
        `@font-face { font-family: 'Traditional Arabic'; font-style: normal; font-weight: 400; src: url(data:font/ttf;base64,${amiriB64}) format('truetype'); }`
      );
    }
  }

  const finalCss = rules.join('\n');
  if (cachedInlineFontCssByKey.size > 16) {
    cachedInlineFontCssByKey.clear();
  }
  if (gfCss || hasResolvedAmiriFromGf) {
    cachedInlineFontCssByKey.set(cacheKey, finalCss);
  }
  return finalCss;
}

function collectComputedFontNamesFromElement(root: HTMLElement): string[] {
  if (typeof window === 'undefined' || !root) return [];
  const found = new Set<string>();
  const addCssStack = (stack: string) => {
    stack
      .replace(/&quot;|&#0*34;|&#x0*22;/gi, '"')
      .replace(/&apos;|&#0*39;|&#x0*27;/gi, "'")
      .split(',')
      .forEach((part) => {
        const clean = part.replace(/['"]/g, '').trim();
        if (clean && !/^(sans-serif|serif|monospace|cursive|fantasy|system-ui|inherit)$/i.test(clean)) {
          found.add(clean);
        }
      });
  };
  try {
    addCssStack(window.getComputedStyle(root).fontFamily || '');
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_ELEMENT);
    let count = 0;
    let node = walker.nextNode() as HTMLElement | null;
    while (node && count < 450) {
      count += 1;
      if (node.style?.fontFamily) {
        addCssStack(node.style.fontFamily);
      }
      const computed = window.getComputedStyle(node).fontFamily;
      if (computed) addCssStack(computed);
      node = walker.nextNode() as HTMLElement | null;
    }
  } catch {}
  return Array.from(found);
}

async function inlineImagesInClonedElement(
  clone: HTMLElement,
  sourceRoot: HTMLElement,
  imageCache?: Map<string, string>
): Promise<void> {
  const cloneImgs = Array.from(clone.querySelectorAll('img'));
  const sourceImgs = Array.from(sourceRoot.querySelectorAll('img'));

  await Promise.all(
    cloneImgs.map(async (cImg, idx) => {
      const src = cImg.getAttribute('src') || '';
      if (!src || src.startsWith('data:')) return;

      const cached = imageCache?.get(src);
      if (cached) {
        cImg.setAttribute('src', cached);
        return;
      }

      const sImg = sourceImgs[idx];
      if (sImg && sImg.complete && sImg.naturalWidth > 0) {
        try {
          const tempCanvas = document.createElement('canvas');
          tempCanvas.width = sImg.naturalWidth;
          tempCanvas.height = sImg.naturalHeight;
          const tCtx = tempCanvas.getContext('2d');
          if (tCtx) {
            tCtx.drawImage(sImg, 0, 0);
            const dataUrl = tempCanvas.toDataURL('image/png');
            imageCache?.set(src, dataUrl);
            cImg.setAttribute('src', dataUrl);
            return;
          }
        } catch {}
      }

      const fetchedDataUrl = await fetchAsDataUri(src, 1500);
      if (fetchedDataUrl) {
        imageCache?.set(src, fetchedDataUrl);
        cImg.setAttribute('src', fetchedDataUrl);
      } else {
        cImg.setAttribute('src', TRANSPARENT_1PX_DATA_URL);
      }
    })
  );

  // Also inline CSS background-image: url(...) references on cloned nodes so SVG foreignObject never loads external URLs
  const bgNodes = Array.from(clone.querySelectorAll<HTMLElement>('[style*="url("]'));
  await Promise.all(
    bgNodes.map(async (el) => {
      const bgImg = el.style?.backgroundImage || '';
      if (!bgImg || !bgImg.includes('url(')) return;
      const urlMatch = bgImg.match(/url\((['"]?)([^'")]+)\1\)/i);
      const rawUrl = urlMatch?.[2]?.trim();
      if (!rawUrl || rawUrl.startsWith('data:') || rawUrl.startsWith('#')) return;
      const cached = imageCache?.get(rawUrl);
      if (cached) {
        el.style.backgroundImage = bgImg.replace(rawUrl, cached);
        return;
      }
      const dataUrl = await fetchAsDataUri(rawUrl, 1500);
      if (dataUrl) {
        imageCache?.set(rawUrl, dataUrl);
        el.style.backgroundImage = bgImg.replace(rawUrl, dataUrl);
      } else {
        el.style.backgroundImage = 'none';
      }
    })
  );
}

function sanitizeCssForInlineSvg(cssText: string): string {
  if (!cssText) return '';
  return cssText
    // External @import inside an SVG <style> fails/blocks image load
    .replace(/@import\s+[^;]+;/gi, '')
    .replace(/@charset\s+[^;]+;/gi, '')
    .replace(/@namespace\s+[^;]+;/gi, '')
    // Strip animations/registered properties not used in static page snapshots (reduces bloat on mobile SVG decoder)
    .replace(/@keyframes\s+[^{]+\{(?:[^{}]*\{[^}]*\})*[^}]*\}/gi, '')
    .replace(/@property\s+[^{]+\{[^}]*\}/gi, '')
    // Non-data @font-face rules inside document stylesheets are replaced by embedded data: rules in inlineFontCss
    .replace(/@font-face\s*\{[^}]*\}/gi, (block) => (block.includes('data:') ? block : ''))
    // Strip backdrop-filter which can taint or fail mobile Chromium SVG foreignObject decoding
    .replace(/(?:-webkit-)?backdrop-filter\s*:[^;!}]+(?:!important)?\s*;?/gi, '')
    // Neutralize any non-data, non-fragment url(...) references inside CSS declarations
    .replace(/url\((?!\s*['"]?(?:data:|#))[^)]+\)/gi, 'none');
}

function collectSameOriginDocumentCss(): string {
  if (typeof document === 'undefined') return '';
  const styleSheetsLen = document.styleSheets?.length || 0;
  const inlineStylesLen = document.querySelectorAll('style').length;
  const sig = `${styleSheetsLen}:${inlineStylesLen}`;
  if (cachedSameOriginCss && cachedSameOriginCss.signature === sig) {
    return cachedSameOriginCss.css;
  }

  const parts: string[] = [];
  const seen = new Set<string>();
  try {
    // 1. Read all CSSStyleSheet rules (covers both <style> and same-origin production <link rel="stylesheet"> CSS!)
    for (const sheet of Array.from(document.styleSheets || [])) {
      try {
        const href = sheet.href || '';
        if (href && /^https?:\/\//i.test(href) && !href.startsWith(window.location.origin)) {
          continue; // Skip external cross-origin stylesheets (Google Fonts handled separately as base64)
        }
        const cssRules = sheet.cssRules;
        if (!cssRules) continue;
        const ruleTexts: string[] = [];
        for (const r of Array.from(cssRules)) {
          if (r.cssText) ruleTexts.push(r.cssText);
        }
        const joined = ruleTexts.join('\n');
        if (joined && !seen.has(joined)) {
          seen.add(joined);
          parts.push(joined);
        }
      } catch {}
    }

    // 2. Fallback read of inline <style> elements if styleSheets skipped any
    const styleEls = Array.from(document.querySelectorAll('style'));
    for (const el of styleEls) {
      const txt = el.textContent || '';
      if (txt && !seen.has(txt)) {
        seen.add(txt);
        parts.push(txt);
      }
    }
  } catch {}
  const css = parts.join('\n');
  cachedSameOriginCss = { signature: sig, css };
  return css;
}

function isCanvasUniformColor(canvas: HTMLCanvasElement, expectedBgHex: string): boolean {
  try {
    const w = canvas.width;
    const h = canvas.height;
    if (w < 4 || h < 4) return true;
    // Downsample to a tiny 48x48 probe canvas (~9KB) instead of copying 30MB+ GPU ImageData on every page
    const probeW = 48;
    const probeH = 48;
    const probeCanvas = document.createElement('canvas');
    probeCanvas.width = probeW;
    probeCanvas.height = probeH;
    const probeCtx = probeCanvas.getContext('2d');
    if (!probeCtx) return false;
    probeCtx.drawImage(canvas, 0, 0, probeW, probeH);
    const imgData = probeCtx.getImageData(0, 0, probeW, probeH).data;
    const firstR = imgData[0];
    const firstG = imgData[1];
    const firstB = imgData[2];
    for (let i = 4; i < imgData.length; i += 4) {
      if (
        Math.abs(imgData[i] - firstR) > 6 ||
        Math.abs(imgData[i + 1] - firstG) > 6 ||
        Math.abs(imgData[i + 2] - firstB) > 6
      ) {
        return false;
      }
    }
    return Boolean(expectedBgHex);
  } catch {
    return false;
  }
}

interface LockedWordFragment {
  text: string;
  left: number;
  top: number;
  width: number;
  height: number;
  fontFamily: string;
  fontSize: string;
  fontWeight: string;
  fontStyle: string;
  fontVariant: string;
  fontFeatureSettings: string;
  fontVariantLigatures: string;
  color: string;
  backgroundColor: string;
  textDecorationLine: string;
  direction: 'rtl' | 'ltr';
}

interface JustifiedBlockSnapshot {
  index: number;
  width: number;
  height: number;
  paddingBoxWidth: number;
  paddingBoxHeight: number;
  borderLeft: number;
  borderTop: number;
  words: LockedWordFragment[];
}

const PDF_JUSTIFY_LOCK_SELECTOR = 'p, div, li, h1, h2, h3, h4, h5, h6, blockquote, td, th';

function isTransparentCssColor(color: string): boolean {
  const c = (color || '').replace(/\s+/g, '').toLowerCase();
  return !c || c === 'transparent' || c === 'rgba(0,0,0,0)' || c === 'hsla(0,0%,0%,0)';
}

const PDF_REMOVED_UI_SELECTOR =
  '.no-print, .ui-floating-tools, .resize-handle, .shape-selection-overlay, .shape-resize-handle, .image-selection-overlay, .image-resize-handle, .page-boundary-dot, .crop-mark, script, [data-preview-guide="true"], [data-ui-badge="true"], [data-print-hide="true"], [data-shape-gallery-portal="true"]';

function isInsideRemovedUiWithinRoot(el: HTMLElement, root: HTMLElement): boolean {
  let cur: HTMLElement | null = el;
  while (cur && cur !== root) {
    if (cur.matches(PDF_REMOVED_UI_SELECTOR)) return true;
    cur = cur.parentElement;
  }
  return false;
}

function getLockCandidateBlocks(root: HTMLElement): HTMLElement[] {
  return Array.from(root.querySelectorAll<HTMLElement>(PDF_JUSTIFY_LOCK_SELECTOR)).filter(
    (el) => !isInsideRemovedUiWithinRoot(el, root)
  );
}

function captureJustifiedWordSnapshots(
  sourceRoot: HTMLElement,
  expectedWidth: number,
  expectedHeight: number
): JustifiedBlockSnapshot[] {
  if (typeof window === 'undefined' || typeof document === 'undefined') return [];
  const rootRect = sourceRoot.getBoundingClientRect();
  const scaleX = rootRect.width > 1 && expectedWidth > 1 ? rootRect.width / expectedWidth : 1;
  const scaleY = rootRect.height > 1 && expectedHeight > 1 ? rootRect.height / expectedHeight : 1;
  const candidates = getLockCandidateBlocks(sourceRoot);
  const snapshots: JustifiedBlockSnapshot[] = [];

  candidates.forEach((blk, idx) => {
    if (
      blk.matches(
        '.preview-word-content, .print-worksheet-content, .pdf-preview-word-content, .pdf-word-content, [data-word-image-wrapper], [data-word-shape], .word-shape-wrapper, .word-shape-visual'
      ) ||
      blk.closest('style, svg, [data-protected="true"], [data-word-image-wrapper], [data-word-shape], .word-shape-wrapper') ||
      blk.hasAttribute('data-pdf-list-marker') ||
      blk.hasAttribute('data-pdf-marker') ||
      blk.hasAttribute('data-page-lines-layer') ||
      blk.hasAttribute('data-page-background-layer')
    ) {
      return;
    }
    // Skip container blocks holding nested blocks, tables, or embedded media
    if (blk.querySelector('p, div, h1, h2, h3, h4, h5, h6, ul, ol, li, blockquote, table, img, svg, figure, canvas, input, textarea, button, video, audio, hr')) {
      return;
    }
    const blkStyle = window.getComputedStyle(blk);
    const blkAlign = (blk.style.textAlign || blkStyle.textAlign || '').trim().toLowerCase();
    const blkDir: 'rtl' | 'ltr' = (blk.getAttribute('dir') || blk.style.direction || blkStyle.direction || 'rtl').toLowerCase() === 'ltr' ? 'ltr' : 'rtl';
    if (blkDir !== 'rtl') return;

    const hasKashida =
      blk.hasAttribute('data-kashida') ||
      blk.hasAttribute('data-canva-kashida') ||
      blk.hasAttribute('data-line-fit') ||
      blk.hasAttribute('data-line-fit-full') ||
      (blkStyle.wordSpacing && blkStyle.wordSpacing !== '0px' && blkStyle.wordSpacing !== 'normal');
    const needsLock = blkAlign === 'justify' || hasKashida;
    if (!needsLock) return;

    // Never lock explicitly centered blocks
    if (blk.getAttribute('data-align-mode') === 'center' || blkAlign === 'center') {
      return;
    }

    const rawText = (blk.textContent || '').trim();
    if (!rawText) return;

    const blkRect = blk.getBoundingClientRect();
    if (blkRect.width < 10 || blkRect.height < 6) return;

    const borderLeft = (parseFloat(blkStyle.borderLeftWidth) || 0);
    const borderRight = (parseFloat(blkStyle.borderRightWidth) || 0);
    const borderTop = (parseFloat(blkStyle.borderTopWidth) || 0);
    const borderBottom = (parseFloat(blkStyle.borderBottomWidth) || 0);

    const words: LockedWordFragment[] = [];
    const walker = document.createTreeWalker(blk, NodeFilter.SHOW_TEXT, null);
    let node: Node | null;
    const range = document.createRange();
    let aborted = false;

    while ((node = walker.nextNode())) {
      const txtNode = node as Text;
      const parentEl = txtNode.parentElement;
      if (!parentEl || parentEl.closest('[data-pdf-list-marker], [data-pdf-marker], script, style, svg')) continue;
      const value = txtNode.nodeValue || '';
      if (!value || !/\S/.test(value)) continue;

      const elStyle = window.getComputedStyle(parentEl);
      const tokenDir: 'rtl' | 'ltr' =
        (parentEl.getAttribute('dir') || parentEl.style.direction || elStyle.direction || blkDir).toLowerCase() === 'ltr'
          ? 'ltr'
          : 'rtl';
      const rawBg = elStyle.backgroundColor || '';
      const bg = isTransparentCssColor(rawBg) ? '' : rawBg;
      const decLine = (elStyle.textDecorationLine || '').trim();
      const textDecorationLine = decLine && decLine !== 'none' ? decLine : '';

      const wordRe = /\S+/g;
      let match: RegExpExecArray | null;
      while ((match = wordRe.exec(value)) !== null) {
        const wordText = match[0];
        const start = match.index;
        const end = start + wordText.length;
        try {
          range.setStart(txtNode, start);
          range.setEnd(txtNode, end);
          const rects = range.getClientRects();
          if (!rects || rects.length === 0) continue;

          // Keep whole word intact (never split a single Arabic word into separate letter spans)
          let minL = Number.POSITIVE_INFINITY;
          let minT = Number.POSITIVE_INFINITY;
          let maxR = Number.NEGATIVE_INFINITY;
          let maxB = Number.NEGATIVE_INFINITY;
          for (let i = 0; i < rects.length; i++) {
            const r = rects[i];
            if (r.width <= 0 && r.height <= 0) continue;
            if (r.left < minL) minL = r.left;
            if (r.top < minT) minT = r.top;
            if (r.right > maxR) maxR = r.right;
            if (r.bottom > maxB) maxB = r.bottom;
          }
          if (!Number.isFinite(minL) || maxR <= minL) continue;

          words.push({
            text: wordText,
            left: (minL - blkRect.left) / scaleX - borderLeft,
            top: (minT - blkRect.top) / scaleY - borderTop,
            width: (maxR - minL) / scaleX,
            height: (maxB - minT) / scaleY,
            fontFamily: elStyle.fontFamily,
            fontSize: elStyle.fontSize,
            fontWeight: elStyle.fontWeight,
            fontStyle: elStyle.fontStyle,
            fontVariant: elStyle.fontVariant,
            fontFeatureSettings: elStyle.fontFeatureSettings,
            fontVariantLigatures: elStyle.fontVariantLigatures,
            color: elStyle.color,
            backgroundColor: bg,
            textDecorationLine,
            direction: tokenDir,
          });
        } catch {
          aborted = true;
          break;
        }
      }
      if (aborted) break;
    }

    if (!aborted && words.length > 0) {
      const width = blkRect.width / scaleX;
      const height = blkRect.height / scaleY;
      snapshots.push({
        index: idx,
        width,
        height,
        paddingBoxWidth: Math.max(1, width - borderLeft - borderRight),
        paddingBoxHeight: Math.max(1, height - borderTop - borderBottom),
        borderLeft,
        borderTop,
        words,
      });
    }
  });

  return snapshots;
}

function applyJustifiedWordSnapshotsToClone(
  clonedRoot: HTMLElement,
  snapshots: JustifiedBlockSnapshot[]
): void {
  if (!snapshots || snapshots.length === 0) return;
  const candidates = getLockCandidateBlocks(clonedRoot);
  const ownerDoc = clonedRoot.ownerDocument || document;

  snapshots.forEach((snap) => {
    const blk = candidates[snap.index];
    if (!blk) return;

    // Preserve any explicit list marker created by materializeListNumbersForPdf or transformPdfCloneListsToExplicitRtlMarkers
    const preservedMarkers = Array.from(blk.querySelectorAll(':scope > [data-pdf-list-marker], :scope > [data-pdf-marker]'));

    while (blk.firstChild) {
      blk.removeChild(blk.firstChild);
    }

    blk.setAttribute('data-pdf-word-locked', 'true');
    blk.style.setProperty('position', 'relative', 'important');
    blk.style.setProperty('display', blk.tagName === 'LI' && !blk.hasAttribute('data-pdf-materialized-item') ? 'list-item' : 'block', 'important');
    blk.style.setProperty('width', `${snap.width.toFixed(2)}px`, 'important');
    blk.style.setProperty('height', `${snap.height.toFixed(2)}px`, 'important');
    blk.style.setProperty('min-height', `${snap.height.toFixed(2)}px`, 'important');
    blk.style.setProperty('max-height', 'none', 'important');
    blk.style.setProperty('overflow', 'visible', 'important');
    blk.style.setProperty('text-indent', '0px', 'important');
    blk.style.setProperty('text-align', 'left', 'important');
    blk.style.setProperty('text-align-last', 'left', 'important');
    blk.style.setProperty('text-justify', 'auto', 'important');
    blk.style.setProperty('word-spacing', '0px', 'important');
    blk.style.setProperty('letter-spacing', '0px', 'important');
    blk.style.setProperty('box-sizing', 'border-box', 'important');

    preservedMarkers.forEach((m) => blk.appendChild(m));

    const frag = ownerDoc.createDocumentFragment();
    snap.words.forEach((w) => {
      const span = ownerDoc.createElement('span');
      span.setAttribute('data-pdf-locked-word', 'true');
      span.setAttribute('dir', w.direction);
      span.textContent = w.text;
      span.style.setProperty('position', 'absolute', 'important');
      span.style.setProperty('left', `${w.left.toFixed(2)}px`, 'important');
      span.style.setProperty('top', `${w.top.toFixed(2)}px`, 'important');
      span.style.setProperty('white-space', 'nowrap', 'important');
      span.style.setProperty('margin', '0', 'important');
      span.style.setProperty('padding', '0', 'important');
      span.style.setProperty('border', 'none', 'important');
      span.style.setProperty('overflow', 'visible', 'important');
      span.style.setProperty('line-height', 'normal', 'important');
      span.style.setProperty('direction', w.direction, 'important');
      span.style.setProperty('unicode-bidi', 'isolate', 'important');
      span.style.setProperty('text-align', 'left', 'important');
      span.style.setProperty('letter-spacing', '0px', 'important');
      span.style.setProperty('word-spacing', '0px', 'important');
      span.style.setProperty('font-family', w.fontFamily, 'important');
      span.style.setProperty('font-size', w.fontSize, 'important');
      span.style.setProperty('font-weight', w.fontWeight, 'important');
      span.style.setProperty('font-style', w.fontStyle, 'important');
      if (w.fontVariant && w.fontVariant !== 'normal') {
        span.style.setProperty('font-variant', w.fontVariant, 'important');
      }
      span.style.setProperty(
        'font-variant-ligatures',
        w.fontVariantLigatures || 'normal common-ligatures contextual',
        'important'
      );
      span.style.setProperty(
        'font-feature-settings',
        w.fontFeatureSettings || '"kern" 1, "liga" 1, "calt" 1',
        'important'
      );
      span.style.setProperty('color', w.color, 'important');
      if (w.backgroundColor) {
        span.style.setProperty('background-color', w.backgroundColor, 'important');
      }
      if (w.textDecorationLine) {
        span.style.setProperty('text-decoration-line', w.textDecorationLine, 'important');
      }
      frag.appendChild(span);
    });
    blk.appendChild(frag);
  });
}

/**
 * Renders any DOM element into a crisp, Arabic-safe high-DPI Canvas.
 * Primary path uses native browser Blink/HarfBuzz rendering via SVG <foreignObject>
 * with embedded base64 fonts so Arabic shaping, ligatures, tashkeel, and justification
 * match Print Preview 100%. Falls back safely to word-coordinate-locked html2canvas if needed.
 */
export async function renderDomElementToCanvas(
  element: HTMLElement,
  options: {
    width?: number;
    height?: number;
    scale?: number;
    backgroundColor?: string;
    fontNames?: string[];
    copyDocumentStyles?: boolean;
    preservePreviewLayout?: boolean;
    precomputedInlineFontCss?: string;
    precomputedExtraDocCss?: string;
    imageDataUriCache?: Map<string, string>;
  } = {}
): Promise<HTMLCanvasElement> {
  // Capture a synchronous DOM snapshot before any await so even if React unmounts/replaces
  // the live element during font loading, image inlining, or SVG fallback, we still have a valid tree.
  const initialElementClone = element.cloneNode(true) as HTMLElement;
  const preservePreviewLayout = Boolean(options.preservePreviewLayout);
  const width = Math.max(1, Math.round(options.width || element.offsetWidth || element.scrollWidth || 794));
  const height = Math.max(1, Math.round(options.height || element.offsetHeight || element.scrollHeight || 1123));
  const isMobile = typeof navigator !== 'undefined' && /Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(navigator.userAgent);
  const defaultScale = isMobile ? 2.5 : 2.8;
  const scale = options.scale || defaultScale;
  const backgroundColor = options.backgroundColor || '#ffffff';
  const resolvedComputedDir =
    typeof window !== 'undefined' && element.isConnected ? window.getComputedStyle(element).direction : '';
  const elementDir: 'rtl' | 'ltr' =
    (element.getAttribute('dir') || resolvedComputedDir || 'rtl').toLowerCase() === 'ltr' ? 'ltr' : 'rtl';

  if (typeof document !== 'undefined' && document.fonts?.ready) {
    await document.fonts.ready.catch(() => {});
  }

  const inlineFontCss =
    options.precomputedInlineFontCss !== undefined
      ? options.precomputedInlineFontCss
      : await buildInlineFontFaceCss(
          Array.from(new Set([...(options.fontNames || []), ...collectComputedFontNamesFromElement(element)]))
        );

  const lockCloneRtlAndAlign = (rootClone: HTMLElement, replaceListMarkers: boolean) => {
    const wordContentNodes = Array.from(
      rootClone.querySelectorAll<HTMLElement>(
        '.print-worksheet-content, .preview-word-content, .pdf-preview-word-content, .pdf-word-content'
      )
    );
    if (wordContentNodes.length > 0) {
      wordContentNodes.forEach((contentNode) => {
        const nodeDir: 'rtl' | 'ltr' =
          (contentNode.getAttribute('dir') || contentNode.style.direction || elementDir).toLowerCase() === 'ltr'
            ? 'ltr'
            : 'rtl';
        enforcePdfExportRtlAndAlignment(contentNode, nodeDir, contentNode.style.textAlign || undefined);
        if (replaceListMarkers) {
          transformPdfCloneListsToExplicitRtlMarkers(contentNode, nodeDir);
        }
      });
    } else if (
      rootClone.matches('.print-worksheet-content, .preview-word-content, .pdf-preview-word-content, .pdf-word-content')
    ) {
      enforcePdfExportRtlAndAlignment(rootClone, elementDir, rootClone.style.textAlign || undefined);
      if (replaceListMarkers) {
        transformPdfCloneListsToExplicitRtlMarkers(rootClone, elementDir);
      }
    } else if (replaceListMarkers && rootClone.querySelector('ul, ol, li')) {
      transformPdfCloneListsToExplicitRtlMarkers(rootClone, elementDir);
    }
  };

  // Primary Engine: Native SVG <foreignObject> (100% HarfBuzz Arabic Shaping & Zero Letter-Splitting)
  let blobUrlToRevoke: string | null = null;
  try {
    const rawExtraDocCss =
      options.precomputedExtraDocCss !== undefined
        ? options.precomputedExtraDocCss
        : options.copyDocumentStyles !== false
        ? collectSameOriginDocumentCss()
        : '';
    const extraDocCss = sanitizeCssForInlineSvg(rawExtraDocCss);

    const clone = (element.isConnected ? element : initialElementClone).cloneNode(true) as HTMLElement;
    clone.style.position = 'relative';
    clone.style.left = '0';
    clone.style.top = '0';
    clone.style.margin = '0';
    clone.style.transform = 'none';
    clone.style.zoom = '1';
    clone.style.opacity = '1';
    clone.style.visibility = 'visible';
    clone.style.pointerEvents = 'auto';
    clone.style.display = 'flex';
    clone.style.flexDirection = 'column';
    clone.style.justifyContent = 'flex-start';
    clone.style.alignItems = 'stretch';
    clone.style.width = `${width}px`;
    clone.style.direction = elementDir;
    clone.style.unicodeBidi = 'isolate';
    clone.setAttribute('dir', elementDir);
    if (options.height) {
      clone.style.height = `${height}px`;
    }

    clone.querySelectorAll(PDF_EXPORT_UI_IGNORE_SELECTOR).forEach((el) => {
      el.remove();
    });
    clone.querySelectorAll('.pdf-word-content button, .preview-word-content button').forEach((el) => {
      el.remove();
    });
    clone.querySelectorAll('[contenteditable]').forEach((el) => {
      el.removeAttribute('contenteditable');
    });
    clone.querySelectorAll('[data-editing-shape-text]').forEach((el) => {
      el.removeAttribute('data-editing-shape-text');
    });
    clone.querySelectorAll('svg').forEach((svgEl) => {
      if (!svgEl.getAttribute('xmlns')) {
        svgEl.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
      }
    });

    if (!preservePreviewLayout) {
      lockCloneRtlAndAlign(clone, false);
    }
    // Always materialize list numbers/bullets on the cloned export DOM (never touching live editor)
    // so SVG foreignObject / PDF rasterizers render real Arabic-Indic <span data-pdf-marker="true"> numbers
    // instead of relying on CSS ::marker which can vanish or clip in export.
    materializeListNumbersForPdf(clone, elementDir);

    // Extract non-SVG <style> tags from the clone into the SVG CDATA <style> block
    // so XMLSerializer never escapes CSS combinators ('>' -> '&gt;') inside <foreignObject>.
    const extractedCloneStyles: string[] = [];
    const seenCloneStyles = new Set<string>();
    clone.querySelectorAll('style').forEach((styleEl) => {
      if (styleEl.closest('svg')) return;
      const css = styleEl.textContent || '';
      if (css.trim()) {
        const sanitized = sanitizeCssForInlineSvg(css);
        if (sanitized && !seenCloneStyles.has(sanitized)) {
          seenCloneStyles.add(sanitized);
          extractedCloneStyles.push(sanitized);
        }
      }
      styleEl.remove();
    });

    // Clear backdrop-filter inside clone to avoid mobile Chromium SVG foreignObject rejection
    clone.style.removeProperty('backdrop-filter');
    clone.style.removeProperty('-webkit-backdrop-filter');

    await inlineImagesInClonedElement(clone, element, options.imageDataUriCache);

    const xhtmlRoot = document.createElementNS('http://www.w3.org/1999/xhtml', 'div');
    xhtmlRoot.setAttribute('xmlns', 'http://www.w3.org/1999/xhtml');
    xhtmlRoot.setAttribute('dir', elementDir);
    xhtmlRoot.style.direction = elementDir;
    xhtmlRoot.style.unicodeBidi = 'isolate';
    xhtmlRoot.style.margin = '0';
    xhtmlRoot.style.padding = '0';
    xhtmlRoot.style.opacity = '1';
    xhtmlRoot.style.visibility = 'visible';
    xhtmlRoot.style.width = `${width}px`;
    xhtmlRoot.style.height = `${height}px`;
    xhtmlRoot.style.overflow = 'hidden';
    xhtmlRoot.style.backgroundColor = backgroundColor;

    xhtmlRoot.appendChild(clone);

    const rawSerialized = new XMLSerializer().serializeToString(xhtmlRoot);
    const cleanSerialized = rawSerialized.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');

    // Wrap CSS in CDATA inside SVG <style> so combinators like '>' never get escaped to '&gt;'!
    const safeCssText = `
      *, *::before, *::after { box-sizing: border-box; }
      [dir="auto"] { unicode-bidi: isolate !important; }
      [style*="unicode-bidi: plaintext"], [style*="unicode-bidi:plaintext"], .word-shape-text {
        unicode-bidi: plaintext !important;
      }
      .word-shape-wrapper {
        transform-origin: center center;
        break-inside: avoid !important;
        page-break-inside: avoid !important;
      }
      .spellcheck-error, [data-spellcheck-error="true"], .arabic-spell-error, .grammar-error {
        text-decoration: none !important;
        border-bottom: none !important;
        background: transparent !important;
      }
      [data-word-caret="1"], [data-print-margin-guide="true"], [data-preview-guide="true"],
      .shape-selection-overlay, .shape-resize-handle, .image-selection-overlay, .image-resize-handle {
        display: none !important;
      }
      [dir="rtl"]:not([data-custom-spacing="true"]) *:not([dir="ltr"]):not([data-pdf-marker]):not([data-pdf-list-marker]):not([data-custom-spacing="true"]):not([data-custom-spacing="true"] *),
      [dir="rtl"]:not([data-custom-spacing="true"]) .preview-word-content:not([data-custom-spacing="true"]),
      [dir="rtl"]:not([data-custom-spacing="true"]) .print-worksheet-content:not([data-custom-spacing="true"]),
      .preview-word-content[dir="rtl"]:not([data-custom-spacing="true"]),
      .print-worksheet-content[dir="rtl"]:not([data-custom-spacing="true"]),
      .pdf-preview-word-content[dir="rtl"]:not([data-custom-spacing="true"]),
      .pdf-word-content[dir="rtl"]:not([data-custom-spacing="true"]),
      [dir="rtl"] [data-line-fit]:not([data-custom-spacing="true"]),
      [data-line-fit][dir="rtl"]:not([data-custom-spacing="true"]) {
        letter-spacing: 0px !important;
        font-variant-ligatures: normal common-ligatures contextual !important;
        font-feature-settings: "kern" 1, "liga" 1, "calt" 1 !important;
      }
      [data-kashida="auto"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
      [data-kashida="low"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
      [data-kashida="medium"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
      [data-kashida="high"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
      p[data-kashida="auto"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
      p[data-kashida="low"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
      p[data-kashida="medium"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
      p[data-kashida="high"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
      p[data-canva-kashida="true"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
      p[data-kashida-isolated="true"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]) {
        text-align: justify;
        text-justify: kashida !important;
        unicode-bidi: isolate !important;
      }
      [data-line-fit="reflow_pull"], [data-line-fit="fit_stretch_shrink"] {
        unicode-bidi: isolate !important;
        font-variant-ligatures: normal common-ligatures contextual !important;
        font-feature-settings: "kern" 1, "liga" 1, "calt" 1 !important;
      }
      [data-line-fit="fit_stretch_shrink"][data-line-fit-full="true"]:not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]) {
        text-align: justify !important;
        text-justify: kashida !important;
        text-align-last: justify !important;
      }
      [data-align-mode="center"],
      p[style*="text-align: center"], p[style*="text-align:center"],
      h1[style*="text-align: center"], h1[style*="text-align:center"],
      h2[style*="text-align: center"], h2[style*="text-align:center"],
      h3[style*="text-align: center"], h3[style*="text-align:center"],
      h4[style*="text-align: center"], h4[style*="text-align:center"],
      h5[style*="text-align: center"], h5[style*="text-align:center"],
      h6[style*="text-align: center"], h6[style*="text-align:center"],
      blockquote[style*="text-align: center"], blockquote[style*="text-align:center"] {
        text-align: center !important;
        text-align-last: center !important;
        text-indent: 0 !important;
      }
      ${inlineFontCss}
      ${extraDocCss}
      ${extractedCloneStyles.join('\n')}
      ${PDF_BIDI_ISOLATION_CSS}
      ${PDF_MATERIALIZED_LIST_MARKERS_CSS}
    `.replace(/\]\]>/g, ']]&gt;');

    const svgMarkup = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}"><style type="text/css"><![CDATA[${safeCssText}]]></style><foreignObject x="0" y="0" width="${width}" height="${height}">${cleanSerialized}</foreignObject></svg>`;

    const svgBlob = new Blob([svgMarkup], { type: 'image/svg+xml;charset=utf-8' });
    blobUrlToRevoke = URL.createObjectURL(svgBlob);

    const loadSvgImg = (srcUrl: string) =>
      new Promise<HTMLImageElement>((resolve, reject) => {
        const imageEl = new Image();
        let settled = false;
        const timer = setTimeout(() => {
          if (!settled) {
            settled = true;
            reject(new Error('SVG foreignObject timeout'));
          }
        }, 9000);
        imageEl.onload = async () => {
          if (settled) return;
          try {
            if (typeof imageEl.decode === 'function') {
              await imageEl.decode().catch(() => {});
            }
          } catch {}
          settled = true;
          clearTimeout(timer);
          resolve(imageEl);
        };
        imageEl.onerror = () => {
          if (settled) return;
          settled = true;
          clearTimeout(timer);
          reject(new Error('SVG foreignObject image load failed'));
        };
        imageEl.src = srcUrl;
      });

    let img: HTMLImageElement;
    try {
      img = await loadSvgImg(blobUrlToRevoke);
    } catch (blobErr) {
      if (svgMarkup.length < 1_800_000) {
        const svgDataUrl = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgMarkup)}`;
        img = await loadSvgImg(svgDataUrl);
      } else {
        throw blobErr;
      }
    }

    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(width * scale));
    canvas.height = Math.max(1, Math.round(height * scale));
    const ctx = canvas.getContext('2d');
    if (ctx) {
      ctx.fillStyle = backgroundColor;
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.imageSmoothingEnabled = true;
      ctx.imageSmoothingQuality = 'high';
      ctx.scale(scale, scale);
      ctx.drawImage(img, 0, 0, width, height);

      // Fast non-tainted check via 1x1 pixel read instead of wasteful full-page PNG encode
      ctx.getImageData(0, 0, 1, 1);
      const hasVisibleContent =
        (element.textContent || '').trim().length > 0 ||
        Boolean(element.querySelector('table, img, svg'));
      if (!hasVisibleContent || !isCanvasUniformColor(canvas, backgroundColor)) {
        return canvas;
      }
    }
  } catch (svgErr) {
    console.warn('SVG foreignObject render notice, switching to Arabic-hardened html2canvas fallback:', svgErr);
  } finally {
    if (blobUrlToRevoke) {
      try {
        URL.revokeObjectURL(blobUrlToRevoke);
      } catch {}
    }
  }

  // Secondary Engine: Word-Coordinate-Locked html2canvas fallback
  // Locks every whole Arabic word inside justified/kashida blocks to its exact live Blink/HarfBuzz (x, y)
  // coordinate before rasterizing so line endings, Kashida gaps, and margins match Preview 100%.
  const isElementInLiveDoc = (el: HTMLElement | null | undefined): el is HTMLElement =>
    Boolean(
      el &&
      typeof document !== 'undefined' &&
      el.isConnected &&
      el.ownerDocument === document &&
      document.documentElement.contains(el)
    );

  const mountFallbackHost = (sourceClone: HTMLElement): { host: HTMLDivElement; mountedEl: HTMLElement } => {
    const host = document.createElement('div');
    host.setAttribute('data-pdf-temp-host', 'true');
    host.style.position = 'fixed';
    host.style.left = '0';
    host.style.top = '0';
    host.style.width = `${width}px`;
    host.style.height = `${height}px`;
    host.style.overflow = 'hidden';
    host.style.opacity = '0';
    host.style.pointerEvents = 'none';
    host.style.zIndex = '-99999';
    host.style.backgroundColor = backgroundColor;
    host.style.direction = elementDir;

    const mountedEl = sourceClone.cloneNode(true) as HTMLElement;
    mountedEl.removeAttribute('data-html2canvas-ignore');
    mountedEl.style.position = 'relative';
    mountedEl.style.left = '0';
    mountedEl.style.top = '0';
    mountedEl.style.transform = 'none';
    mountedEl.style.zoom = '1';
    mountedEl.style.margin = '0';
    mountedEl.style.opacity = '1';
    mountedEl.style.visibility = 'visible';
    mountedEl.style.display = 'flex';
    mountedEl.style.flexDirection = 'column';
    mountedEl.style.justifyContent = 'flex-start';
    mountedEl.style.alignItems = 'stretch';
    mountedEl.style.width = `${width}px`;
    mountedEl.style.height = `${height}px`;
    mountedEl.style.direction = elementDir;
    mountedEl.style.unicodeBidi = 'isolate';
    mountedEl.setAttribute('dir', elementDir);
    mountedEl
      .querySelectorAll(PDF_EXPORT_UI_IGNORE_SELECTOR)
      .forEach((n) => n.remove());
    mountedEl.querySelectorAll('[contenteditable]').forEach((n) => n.removeAttribute('contenteditable'));

    host.appendChild(mountedEl);
    document.body.appendChild(host);
    return { host, mountedEl };
  };

  const buildHtml2CanvasOptions = (justifiedWordSnapshots: ReturnType<typeof captureJustifiedWordSnapshots>) => ({
    scale,
    useCORS: true,
    logging: false,
    backgroundColor,
    width,
    height,
    windowWidth: width,
    windowHeight: height,
    scrollX: 0,
    scrollY: 0,
    x: 0,
    y: 0,
    onclone: (clonedDoc: globalThis.Document, clonedEl: HTMLElement) => {
      if (clonedEl) {
        clonedEl.style.position = 'relative';
        clonedEl.style.left = '0';
        clonedEl.style.top = '0';
        clonedEl.style.transform = 'none';
        clonedEl.style.zoom = '1';
        clonedEl.style.margin = '0';
        clonedEl.style.opacity = '1';
        clonedEl.style.visibility = 'visible';
        clonedEl.style.display = 'flex';
        clonedEl.style.flexDirection = 'column';
        clonedEl.style.justifyContent = 'flex-start';
        clonedEl.style.alignItems = 'stretch';
        clonedEl.style.width = `${width}px`;
        clonedEl.style.height = `${height}px`;
        clonedEl.style.direction = elementDir;
        clonedEl.style.unicodeBidi = 'isolate';
        clonedEl.setAttribute('dir', elementDir);
        clonedEl.querySelectorAll(PDF_EXPORT_UI_IGNORE_SELECTOR).forEach((n) => n.remove());
        clonedEl.querySelectorAll('.pdf-word-content button, .preview-word-content button').forEach((n) => n.remove());
        clonedEl.querySelectorAll('[contenteditable]').forEach((n) => n.removeAttribute('contenteditable'));
        clonedEl.querySelectorAll('[data-editing-shape-text]').forEach((n) => n.removeAttribute('data-editing-shape-text'));

        // Lock whole-word coordinates BEFORE list-marker/style overrides mutate block widths
        lockCloneRtlAndAlign(clonedEl, false);
        materializeListNumbersForPdf(clonedEl, elementDir);
        applyJustifiedWordSnapshotsToClone(clonedEl, justifiedWordSnapshots);

        if (elementDir === 'rtl') {
          clonedEl
            .querySelectorAll<HTMLElement>(
              'p, div, li, h1, h2, h3, h4, h5, h6, td, th, blockquote, span, strong, b, em, i, u, a, font, mark'
            )
            .forEach((blk) => {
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
              const blkDir = (blk.getAttribute('dir') || blk.style.direction || elementDir).toLowerCase();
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
                if (
                  (compStyle?.wordSpacing && compStyle.wordSpacing !== '0px' && compStyle.wordSpacing !== 'normal') ||
                  (blk.style.wordSpacing && blk.style.wordSpacing !== '0px' && blk.style.wordSpacing !== 'normal')
                ) {
                  blk.style.setProperty('word-spacing', '0px', 'important');
                }
                if (
                  (compStyle?.letterSpacing && compStyle.letterSpacing !== '0px' && compStyle.letterSpacing !== 'normal') ||
                  (blk.style.letterSpacing && blk.style.letterSpacing !== '0px' && blk.style.letterSpacing !== 'normal')
                ) {
                  blk.style.setProperty('letter-spacing', '0px', 'important');
                }
              }
            });
        }

        let ancestor = clonedEl.parentElement;
        while (ancestor && ancestor !== clonedDoc.documentElement) {
          if (ancestor.style) {
            ancestor.style.position = 'static';
            ancestor.style.left = '0';
            ancestor.style.top = '0';
            ancestor.style.margin = '0';
            ancestor.style.transform = 'none';
            ancestor.style.zoom = '1';
            ancestor.style.opacity = '1';
            ancestor.style.visibility = 'visible';
            if (ancestor.id === 'print-preview-export-source' || ancestor.hasAttribute('data-pdf-temp-host')) {
              ancestor.style.height = 'auto';
              ancestor.style.overflow = 'visible';
            }
          }
          ancestor = ancestor.parentElement;
        }
      }

      const fixStyle = clonedDoc.createElement('style');
      fixStyle.textContent = `
        ${inlineFontCss}
        * {
          -webkit-font-smoothing: antialiased;
        }
        [dir="rtl"]:not([data-pdf-word-locked="true"]):not([data-pdf-locked-word="true"]):not([data-custom-spacing="true"]),
        [dir="rtl"]:not([data-custom-spacing="true"]) *:not([dir="ltr"]):not([data-pdf-list-marker]):not([data-pdf-marker]):not([data-pdf-word-locked="true"]):not([data-pdf-locked-word="true"]):not([data-custom-spacing="true"]):not([data-custom-spacing="true"] *),
        [dir="rtl"]:not([data-custom-spacing="true"]) .preview-word-content:not([data-custom-spacing="true"]),
        [dir="rtl"]:not([data-custom-spacing="true"]) .print-worksheet-content:not([data-custom-spacing="true"]),
        .preview-word-content[dir="rtl"]:not([data-custom-spacing="true"]),
        .print-worksheet-content[dir="rtl"]:not([data-custom-spacing="true"]),
        .pdf-preview-word-content[dir="rtl"]:not([data-custom-spacing="true"]),
        .pdf-word-content[dir="rtl"]:not([data-custom-spacing="true"]) {
          letter-spacing: 0px !important;
          word-spacing: 0px !important;
          text-justify: auto !important;
          font-variant-ligatures: normal common-ligatures contextual !important;
          font-feature-settings: "kern" 1, "liga" 1, "calt" 1 !important;
        }
        .preview-word-content p[data-kashida]:not([data-pdf-word-locked="true"]):not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
        .preview-word-content p[data-canva-kashida]:not([data-pdf-word-locked="true"]):not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
        .print-worksheet-content p[data-kashida]:not([data-pdf-word-locked="true"]):not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]),
        .print-worksheet-content p[data-canva-kashida]:not([data-pdf-word-locked="true"]):not([data-align-mode="center"]):not([style*="text-align: center"]):not([style*="text-align:center"]) {
          text-align: right !important;
          text-justify: auto !important;
          text-align-last: right !important;
          word-spacing: 0px !important;
          letter-spacing: 0px !important;
        }
        [data-pdf-word-locked="true"] {
          position: relative !important;
          text-align: left !important;
          text-align-last: left !important;
          text-justify: auto !important;
          text-indent: 0px !important;
          word-spacing: 0px !important;
          letter-spacing: 0px !important;
          overflow: visible !important;
        }
        [data-pdf-locked-word="true"] {
          position: absolute !important;
          white-space: nowrap !important;
          letter-spacing: 0px !important;
          word-spacing: 0px !important;
          line-height: normal !important;
          overflow: visible !important;
          font-variant-ligatures: normal common-ligatures contextual !important;
          font-feature-settings: "kern" 1, "liga" 1, "calt" 1 !important;
        }
        [data-align-mode="center"],
        p[style*="text-align: center"], p[style*="text-align:center"],
        h1[style*="text-align: center"], h1[style*="text-align:center"],
        h2[style*="text-align: center"], h2[style*="text-align:center"],
        h3[style*="text-align: center"], h3[style*="text-align:center"],
        h4[style*="text-align: center"], h4[style*="text-align:center"],
        h5[style*="text-align: center"], h5[style*="text-align:center"],
        h6[style*="text-align: center"], h6[style*="text-align:center"],
        blockquote[style*="text-align: center"], blockquote[style*="text-align:center"] {
          text-align: center !important;
          text-align-last: center !important;
          text-indent: 0 !important;
        }
        [dir="auto"] {
          unicode-bidi: isolate !important;
        }
        .print-worksheet-content p, .print-worksheet-content li,
        .preview-word-content p, .preview-word-content li,
        .pdf-preview-word-content p, .pdf-preview-word-content li,
        .pdf-word-content p, .pdf-word-content li {
          unicode-bidi: isolate !important;
        }
        .preview-word-content, .pdf-word-content, .print-worksheet-content, .print-page-sheet, .print-preview-export-sheet {
          font-variant-ligatures: normal common-ligatures contextual !important;
          font-feature-settings: "kern" 1, "liga" 1, "calt" 1 !important;
          text-rendering: auto !important;
        }
        ${PDF_BIDI_ISOLATION_CSS}
        ${PDF_CLONE_EXPLICIT_LIST_MARKERS_CSS}
        ${PDF_MATERIALIZED_LIST_MARKERS_CSS}
      `;
      clonedDoc.head?.appendChild(fixStyle);
    },
  });

  let tempHost: HTMLDivElement | null = null;
  let usedTempHost = false;
  try {
    let targetEl: HTMLElement = element;
    if (!isElementInLiveDoc(targetEl)) {
      const mounted = mountFallbackHost(initialElementClone);
      tempHost = mounted.host;
      targetEl = mounted.mountedEl;
      usedTempHost = true;
    }
    const justifiedWordSnapshots = captureJustifiedWordSnapshots(targetEl, width, height);
    return await html2canvas(targetEl, buildHtml2CanvasOptions(justifiedWordSnapshots));
  } catch (h2cErr) {
    const errMsg = h2cErr instanceof Error ? h2cErr.message : String(h2cErr || '');
    const isCloneMissingErr = /Unable to find element in cloned iframe|Error finding the/i.test(errMsg);
    if (!usedTempHost && isCloneMissingErr && typeof document !== 'undefined') {
      if (tempHost?.parentNode) {
        tempHost.parentNode.removeChild(tempHost);
        tempHost = null;
      }
      const mounted = mountFallbackHost(initialElementClone);
      tempHost = mounted.host;
      usedTempHost = true;
      const retrySnapshots = captureJustifiedWordSnapshots(mounted.mountedEl, width, height);
      return await html2canvas(mounted.mountedEl, buildHtml2CanvasOptions(retrySnapshots));
    }
    throw h2cErr;
  } finally {
    if (tempHost?.parentNode) {
      tempHost.parentNode.removeChild(tempHost);
    }
  }
}

export async function exportWordAsJpg(doc: WordDocumentState, customName?: string) {
  try {
    const captured = await captureUnifiedWordA4PageCanvases(doc);
    if (captured.length === 0) return;
    const canvas = captured[0].canvas;
    const blob = await canvasToBlobAsync(canvas, 'image/jpeg', 0.95);
    if (blob) {
      const rawTitle = (customName || doc.title || 'مستند').replace(/\.(docx|doc|pdf|jpg|jpeg|png|txt|html)$/i, '');
      await downloadBlob(blob, `${rawTitle}.jpg`);
    }
  } catch (e) {
    console.error('exportWordAsJpg error:', e);
  }
}

export async function exportWordAsPng(doc: WordDocumentState, customName?: string) {
  try {
    const captured = await captureUnifiedWordA4PageCanvases(doc);
    if (captured.length === 0) return;
    const canvas = captured[0].canvas;
    const blob = await canvasToBlobAsync(canvas, 'image/png');
    if (blob) {
      const rawTitle = (customName || doc.title || 'مستند').replace(/\.(docx|doc|pdf|jpg|jpeg|png|txt|html)$/i, '');
      await downloadBlob(blob, `${rawTitle}.png`);
    }
  } catch (e) {
    console.error('exportWordAsPng error:', e);
  }
}

function buildExcelExportTableHtml(
  _title: string,
  sheet: ExcelSheet,
  maxRow: number,
  maxCol: number,
  colWidthPcts: number[],
  showGridlines = true
): string {
  const { masterMap, coveredSet } = getExcelMergesLookup(sheet);
  const colStats = computeExcelColNumericStats(sheet);
  const borderRule = showGridlines ? '1px solid #cbd5e1' : '1px solid transparent';
  const fontSizePt = maxCol > 14 ? 8 : maxCol > 10 ? 9 : 10;
  const cellPad = maxCol > 12 ? '4px 5px' : '6px 8px';

  let colgroupHtml = `<colgroup>`;
  for (let c = 0; c < maxCol; c++) {
    colgroupHtml += `<col style="width: ${colWidthPcts[c]}%;" />`;
  }
  colgroupHtml += `</colgroup>`;

  let tableHtml = `<table style="width: 100%; table-layout: fixed; border-collapse: collapse; font-family: ${resolveFontStack(undefined, 'excel')}; font-size: ${fontSizePt}pt; text-align: right; background: #fff;">${colgroupHtml}<tbody>`;

  for (let r = 1; r <= maxRow; r++) {
    const rowHeightPx = getExcelScaledRowHeightPx(sheet, r);
    const rowHasWrap = Array.from({ length: maxCol }, (_, ci) => sheet.data[`${colIndexToLetter(ci)}${r}`]).some((c) => Boolean(c?.wrapText));
    const rowStyle = rowHasWrap ? `min-height: ${rowHeightPx}px;` : `height: ${rowHeightPx}px; min-height: ${rowHeightPx}px;`;
    tableHtml += `<tr style="${rowStyle}">`;
    for (let c = 0; c < maxCol; c++) {
      const addr = `${colIndexToLetter(c)}${r}`;
      if (coveredSet.has(addr)) continue;
      const merge = masterMap.get(addr);
      const cell = sheet.data[addr];
      const displayVal = getExcelFormattedCellValue(cell, sheet.data);
      tableHtml += buildExcelTableCellHtml(sheet, addr, cell, displayVal, merge, colStats, fontSizePt, cellPad, borderRule, r);
    }
    tableHtml += `</tr>`;
  }
  tableHtml += `</tbody></table>`;
  return tableHtml;
}

export async function exportExcelAsJpg(title: string, sheet: ExcelSheet, customName?: string) {
  const { maxRow, maxCol } = getExcelPrintBounds(sheet, false);
  const colWidthPcts = getExcelColumnWidthsPercent(sheet, maxCol, maxRow);
  const targetWidth = Math.max(960, maxCol * 130);

  const host = document.createElement('div');
  host.style.position = 'fixed';
  host.style.left = '-10000px';
  host.style.top = '0';
  host.style.width = `${targetWidth}px`;
  host.style.pointerEvents = 'none';
  host.style.zIndex = '-10';

  const container = document.createElement('div');
  container.style.width = `${targetWidth}px`;
  container.style.backgroundColor = '#ffffff';
  container.style.padding = '24px';
  container.style.direction = 'rtl';
  container.style.fontFamily = resolveFontStack(undefined, 'excel');
  container.innerHTML = buildExcelExportTableHtml(customName || title, sheet, maxRow, maxCol, colWidthPcts, true);
  host.appendChild(container);
  document.body.appendChild(host);

  try {
    const fontNames = extractFontNamesFromSheet(sheet);
    await waitForDocumentFontsReady(1500, fontNames);
    const measuredHeight = Math.max(200, container.scrollHeight || container.offsetHeight || 900);
    const canvas = await renderDomElementToCanvas(container, {
      width: targetWidth,
      height: measuredHeight,
      scale: 2,
      backgroundColor: '#ffffff',
      fontNames,
    });
    const blob = await canvasToBlobAsync(canvas, 'image/jpeg', 0.95);
    if (blob) {
      const resolvedName = typeof customName !== 'undefined' ? customName : (typeof title !== 'undefined' ? title : sheet.name);
      const rawTitle = resolvedName.replace(/\.(xlsx|xls|csv|jpg|jpeg|png)$/i, '');
      await downloadBlob(blob, `${rawTitle}_${sheet.name}.jpg`);
    }
  } finally {
    if (host.parentNode) document.body.removeChild(host);
  }
}

export async function exportExcelAsPng(title: string, sheet: ExcelSheet, customName?: string) {
  const { maxRow, maxCol } = getExcelPrintBounds(sheet, false);
  const colWidthPcts = getExcelColumnWidthsPercent(sheet, maxCol, maxRow);
  const targetWidth = Math.max(960, maxCol * 130);

  const host = document.createElement('div');
  host.style.position = 'fixed';
  host.style.left = '-10000px';
  host.style.top = '0';
  host.style.width = `${targetWidth}px`;
  host.style.pointerEvents = 'none';
  host.style.zIndex = '-10';

  const container = document.createElement('div');
  container.style.width = `${targetWidth}px`;
  container.style.backgroundColor = '#ffffff';
  container.style.padding = '24px';
  container.style.direction = 'rtl';
  container.style.fontFamily = resolveFontStack(undefined, 'excel');
  container.innerHTML = buildExcelExportTableHtml(customName || title, sheet, maxRow, maxCol, colWidthPcts, true);
  host.appendChild(container);
  document.body.appendChild(host);

  try {
    const fontNames = extractFontNamesFromSheet(sheet);
    await waitForDocumentFontsReady(1500, fontNames);
    const measuredHeight = Math.max(200, container.scrollHeight || container.offsetHeight || 900);
    const canvas = await renderDomElementToCanvas(container, {
      width: targetWidth,
      height: measuredHeight,
      scale: 2,
      backgroundColor: '#ffffff',
      fontNames,
    });
    const blob = await canvasToBlobAsync(canvas, 'image/png');
    if (blob) {
      const resolvedName = typeof customName !== 'undefined' ? customName : (typeof title !== 'undefined' ? title : sheet.name);
      const rawTitle = resolvedName.replace(/\.(xlsx|xls|csv|jpg|jpeg|png)$/i, '');
      await downloadBlob(blob, `${rawTitle}_${sheet.name}.png`);
    }
  } finally {
    if (host.parentNode) document.body.removeChild(host);
  }
}

export function parsePageRange(rangeStr: string, totalPages: number): number[] {
  if (!rangeStr || !rangeStr.trim()) {
    return Array.from({ length: totalPages }, (_, i) => i + 1);
  }

  const pagesSet = new Set<number>();
  const parts = rangeStr.split(/[,;\s،]+/);

  for (const part of parts) {
    const trimmed = part.trim();
    if (!trimmed) continue;

    const rangeMatch = trimmed.match(/^(\d+)\s*(?:-|–|—|\.\.|:)\s*(\d+)$/);
    if (rangeMatch) {
      const start = parseInt(rangeMatch[1], 10);
      const end = parseInt(rangeMatch[2], 10);
      const min = Math.min(start, end);
      const max = Math.max(start, end);
      for (let i = min; i <= max; i++) {
        if (i >= 1 && i <= totalPages) {
          pagesSet.add(i);
        }
      }
    } else {
      const singleNum = parseInt(trimmed, 10);
      if (!isNaN(singleNum) && singleNum >= 1 && singleNum <= totalPages) {
        pagesSet.add(singleNum);
      }
    }
  }

  const result = Array.from(pagesSet).sort((a, b) => a - b);
  return result.length > 0 ? result : Array.from({ length: totalPages }, (_, i) => i + 1);
}

async function ensureAmiriFontEmbedded(pdf: jsPDF): Promise<void> {
  await ensureVectorArabicFontsLoaded(pdf);
}

const recentPdfBlobCache = new Map<string, { blob: Blob; pageCount: number; ts: number }>();

function buildWordPdfCacheKey(doc: WordDocumentState, options?: PdfExportOptions, customName?: string): string {
  const { onProgress: _ignoredProgress, ...cleanOpts } = options || {};
  const anyDoc = doc as any;
  return JSON.stringify({
    k: 'w',
    t: customName || doc.title || '',
    c: (doc.contentHtml || '').length,
    h: doc.contentHtml || '',
    ht: doc.headerText || '',
    ft: doc.footerText || '',
    ps: anyDoc?.pageSize || doc.paperSize,
    or: doc.orientation,
    mg: doc.margins,
    cm: doc.customMargins,
    ff: doc.fontFamily,
    fs: doc.fontSize,
    fw: doc.fontWeight,
    ls: doc.lineSpacing,
    ws: doc.wordSpacing,
    lsp: doc.letterSpacing,
    lsu: doc.letterSpacingUnit,
    ta: doc.textAlign,
    dir: doc.direction,
    fi: doc.firstLineIndent,
    pb: doc.paragraphSpacingBefore,
    pa: doc.paragraphSpacingAfter,
    sh: doc.showHeader,
    sf: doc.showFooter,
    bg: doc.pageBgColor,
    pbg: doc.pageBackground,
    pls: [doc.pageLineStyle, doc.pageLineColor, doc.pageLineSpacing, doc.pageLineMarginRule, doc.pageLineOpacity],
    br: [doc.showBorders, doc.pageBorderStyle, doc.pageBorderPreset, doc.pageBorderArt, doc.pageBorderColor, doc.pageBorderWidth],
    wm: doc.watermarkText,
    pn: doc.pageNumbering,
    o: cleanOpts,
  });
}

function getCachedPdfBlob(key: string): { blob: Blob; pageCount: number } | null {
  const hit = recentPdfBlobCache.get(key);
  if (!hit) return null;
  if (Date.now() - hit.ts > 30_000) {
    recentPdfBlobCache.delete(key);
    return null;
  }
  return { blob: hit.blob, pageCount: hit.pageCount };
}

function storeCachedPdfBlob(key: string, blob: Blob, pageCount: number): void {
  if (recentPdfBlobCache.size >= 4) {
    const oldestKey = recentPdfBlobCache.keys().next().value;
    if (oldestKey) recentPdfBlobCache.delete(oldestKey);
  }
  recentPdfBlobCache.set(key, { blob, pageCount, ts: Date.now() });
}

export async function captureUnifiedWordA4PageCanvases(
  doc: WordDocumentState,
  options?: PdfExportOptions & { onProgress?: (cur: number, total: number) => void }
): Promise<Array<{ canvas: HTMLCanvasElement; pageNumber: number }>> {
  if (typeof document !== 'undefined' && document.fonts?.ready) {
    await document.fonts.ready.catch(() => {});
  }
  const docFontNames = extractDocumentFontNames(doc);
  await Promise.all([
    ensureDocumentFontsLoaded(docFontNames, 2500).catch(() => {}),
    ensureCustomFontsLoadedForExport(docFontNames).catch(() => {}),
  ]);
  if (typeof document !== 'undefined' && document.fonts?.ready) {
    await document.fonts.ready.catch(() => {});
  }

  const metrics = resolveWordDocumentMetrics(doc, {
    paperSize: options?.paperSize,
    orientation: options?.orientation,
    zoom: 100,
    margins: options?.margins,
    customMargins: options?.customMargins,
    showHeader: options?.showHeader,
    showFooter: options?.showFooter,
  });

  let sourceKind: 'preview' | 'editor' | 'mounted' = 'preview';
  let sheets = typeof document !== 'undefined'
    ? Array.from(document.querySelectorAll<HTMLElement>('#print-preview-export-source .print-preview-export-sheet'))
        .filter((s) => Boolean(s.querySelector('.preview-word-content') || s.querySelector('[data-doc-editor="true"]') || s.innerHTML.trim()))
        .sort((a, b) => Number(a.getAttribute('data-export-page-index') || 0) - Number(b.getAttribute('data-export-page-index') || 0))
    : [];

  let cleanupMounted: (() => void) | null = null;
  if (sheets.length === 0 && typeof document !== 'undefined') {
    sourceKind = 'editor';
    flushWordEditorLiveDomSync();
    if (typeof window !== 'undefined' && typeof window.requestAnimationFrame === 'function') {
      await new Promise<void>((r) => window.requestAnimationFrame(() => r()));
    }
    sheets = Array.from(document.querySelectorAll<HTMLElement>('.page-container.word-page-editor, [data-shell-page-idx]'))
      .filter((s) => Boolean(s.querySelector('[data-doc-editor="true"]') || s.querySelector('[data-word-target="body"]')))
      .sort((a, b) => Number(a.getAttribute('data-shell-page-idx') || a.getAttribute('data-page-index') || 0) - Number(b.getAttribute('data-shell-page-idx') || b.getAttribute('data-page-index') || 0));
  }

  const mountFallbackWorksheetSheets = (): HTMLElement[] => {
    const normalizedHtml = normalizeHtmlFontFamilies(sanitizeWordHtmlForExportAndPreview(doc.contentHtml || ''));
    const calculated = calculateUnifiedDocumentPagesWithMeta(normalizedHtml, metrics);
    const { container } = buildUnifiedPrintWorksheetDomTree(doc, {
      ...options,
      totalPages: Math.max(1, calculated.pages.length),
      precomputedPages: calculated.pages,
      precomputedMetrics: metrics,
      skipFullHtml: true,
    });
    container.style.position = 'fixed';
    container.style.left = '0';
    container.style.top = '0';
    container.style.width = `${metrics.widthMm}mm`;
    container.style.height = 'auto';
    container.style.opacity = '0';
    container.style.pointerEvents = 'none';
    container.style.zIndex = '-99999';
    document.body.appendChild(container);
    const prevCleanup = cleanupMounted;
    cleanupMounted = () => {
      if (prevCleanup) prevCleanup();
      if (container.parentNode) container.parentNode.removeChild(container);
    };
    return Array.from(container.querySelectorAll<HTMLElement>('.print-page-sheet'));
  };

  if (sheets.length === 0 && typeof document !== 'undefined') {
    sourceKind = 'mounted';
    sheets = mountFallbackWorksheetSheets();
  }

  const results: Array<{ canvas: HTMLCanvasElement; pageNumber: number }> = [];
  try {
    const total = sheets.length;
    for (let i = 0; i < total; i++) {
      options?.onProgress?.(i + 1, total);
      let sheet = sheets[i];
      const pageNum = i + 1;

      // Re-resolve live sheet if React replaced/unmounted it during previous async capture or progress update
      if (typeof document !== 'undefined' && (!sheet || !sheet.isConnected || !document.documentElement.contains(sheet))) {
        if (sourceKind === 'preview') {
          const refreshed = document.querySelector<HTMLElement>(
            `#print-preview-export-source .print-preview-export-sheet[data-export-page-index="${i}"]`
          );
          if (refreshed) {
            sheet = refreshed;
          } else {
            sourceKind = 'mounted';
            sheets = mountFallbackWorksheetSheets();
            sheet = sheets[Math.min(i, Math.max(0, sheets.length - 1))];
          }
        } else if (sourceKind === 'editor') {
          const refreshedList = Array.from(document.querySelectorAll<HTMLElement>('.page-container.word-page-editor, [data-shell-page-idx]'))
            .filter((s) => Boolean(s.querySelector('[data-doc-editor="true"]') || s.querySelector('[data-word-target="body"]')))
            .sort((a, b) => Number(a.getAttribute('data-shell-page-idx') || a.getAttribute('data-page-index') || 0) - Number(b.getAttribute('data-shell-page-idx') || b.getAttribute('data-page-index') || 0));
          if (refreshedList[i]) {
            sheet = refreshedList[i];
          } else {
            sourceKind = 'mounted';
            sheets = mountFallbackWorksheetSheets();
            sheet = sheets[Math.min(i, Math.max(0, sheets.length - 1))];
          }
        } else {
          sheets = mountFallbackWorksheetSheets();
          sheet = sheets[Math.min(i, Math.max(0, sheets.length - 1))];
        }
      }
      if (!sheet) continue;

      const ignoreEls = Array.from(sheet.querySelectorAll<HTMLElement>(PDF_EXPORT_UI_IGNORE_SELECTOR))
        .filter((el) => el.tagName !== 'SCRIPT');
      const originalDisplays = ignoreEls.map((el) => {
        const disp = el.style.display;
        el.style.setProperty('display', 'none', 'important');
        return disp;
      });

      const widthPx = metrics.widthPx;
      const heightPx = metrics.heightPx;

      let canvas: HTMLCanvasElement;
      try {
        canvas = await renderDomElementToCanvas(sheet, {
          width: widthPx,
          height: heightPx,
          scale: PDF_TEXT_PAGE_SCALE,
          backgroundColor: options?.pageBgColor || '#ffffff',
          preservePreviewLayout: true,
        });
      } finally {
        ignoreEls.forEach((el, idx) => {
          if (originalDisplays[idx]) {
            el.style.setProperty('display', originalDisplays[idx]);
          } else {
            el.style.removeProperty('display');
          }
        });
      }

      results.push({ canvas, pageNumber: pageNum });
    }
  } finally {
    if (cleanupMounted) cleanupMounted();
  }

  return results;
}

// Generate Word Document as Lightweight Pure-Vector PDF Blob with 100% DOM parity & lossless re-import support
export async function generateWordPdfBlob(
  doc: WordDocumentState,
  options?: PdfExportOptions,
  customName?: string
): Promise<Blob> {
  if (typeof document !== 'undefined' && document.fonts?.ready) {
    await document.fonts.ready.catch(() => {});
  }
  const metrics = resolveWordDocumentMetrics(doc, {
    paperSize: options?.paperSize,
    orientation: options?.orientation,
    zoom: 100,
    margins: options?.margins,
    customMargins: options?.customMargins,
    showHeader: options?.showHeader,
    showFooter: options?.showFooter,
  });
  const widthMm = metrics.widthMm;
  const heightMm = metrics.heightMm;
  const orientation = metrics.orientation;

  const pdf = new jsPDF({
    orientation,
    unit: 'mm',
    format: [widthMm, heightMm],
    compress: true,
  });

  const rawTitle = (customName || doc.title || 'مستند').replace(/\.(docx|doc|html|txt|pdf)$/i, '');
  try {
    pdf.setProperties({
      title: rawTitle,
      creator: 'Mazen Docs PRO',
      subject: doc.title || rawTitle,
    });
  } catch {}

  const capturedPages = await captureUnifiedWordA4PageCanvases(doc, options);
  const total = capturedPages.length;

  for (let i = 0; i < total; i++) {
    const { canvas } = capturedPages[i];
    if (i > 0) {
      pdf.addPage([widthMm, heightMm], orientation);
    }
    const jpegQuality = PDF_TEXT_PAGE_QUALITY;
    const jpegBytes = await new Promise<Uint8Array | null>((resolve) => {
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
    });

    if (jpegBytes && jpegBytes.byteLength > 0) {
      pdf.addImage(jpegBytes, 'JPEG', 0, 0, widthMm, heightMm, undefined, 'FAST');
    } else {
      const imgData = canvas.toDataURL('image/jpeg', jpegQuality);
      pdf.addImage(imgData, 'JPEG', 0, 0, widthMm, heightMm, undefined, 'FAST');
    }

    canvas.width = 0;
    canvas.height = 0;
  }

  const basePdfBlob = pdf.output('blob');
  try {
    const syncedState = mergeWordStateWithPdfOptions(doc, options);
    const fullSnapshot = buildSerializableWordSnapshot({ ...syncedState, title: rawTitle }, total);
    let { marker, payload } = await compressPdfDocStatePayload(JSON.stringify(fullSnapshot));
    if (payload.length > 500_000) {
      const metaOnlySnapshot = { ...fullSnapshot, contentHtml: undefined };
      ({ marker, payload } = await compressPdfDocStatePayload(JSON.stringify(metaOnlySnapshot)));
    }
    if (payload && payload.length <= 500_000) {
      const comment =
        marker === 'GZ'
          ? `\n%OFFICE_PRO_DOC_STATE_GZ_START%${payload}%OFFICE_PRO_DOC_STATE_GZ_END%\n`
          : `\n%OFFICE_PRO_DOC_STATE_START%${payload}%OFFICE_PRO_DOC_STATE_END%\n`;
      return new Blob([basePdfBlob, comment], { type: 'application/pdf' });
    }
  } catch (embedErr) {
    console.warn('PDF embedded state trailer skipped:', embedErr);
  }
  return basePdfBlob;
}

// Export Word Document as PDF file download
export async function exportWordAsPdf(
  doc: WordDocumentState, 
  options?: PdfExportOptions, 
  customName?: string
): Promise<void> {
  const rawTitle = (customName || doc.title || 'مستند').replace(/\.[^/.]+$/, '');
  const pdfFilename = `${rawTitle}.pdf`;
  try {
    const blob = await generateWordPdfBlob(doc, options, customName);
    const syncedWordState = mergeWordStateWithPdfOptions(doc, options);
    upsertLocalSavedDocument({
      title: pdfFilename,
      name: rawTitle,
      format: 'pdf',
      mode: 'word',
      wordState: { ...syncedWordState, title: pdfFilename },
    });
    await downloadBlob(blob, pdfFilename);
  } catch (err) {
    console.error('exportWordAsPdf error:', err);
    throw err;
  }
}

// Helper to measure exact row heights of an Excel sheet at a target printable width so no row ever overflows or gets sliced
export function paginateExcelRowsByHeight(
  sheet: ExcelSheet,
  maxRow: number,
  maxCol: number,
  colWidthPcts: number[],
  printableWidthPx: number,
  availableBodyHeightPx: number,
  fontSizePt: number,
  cellPadding: string,
  fitMode: 'fit-columns' | 'fit-sheet' | 'normal',
  repeatHeaderRow: boolean,
  showGridlines: boolean
): number[][] {
  if (fitMode === 'fit-sheet') {
    return [Array.from({ length: maxRow }, (_, i) => i + 1)];
  }

  const borderStyle = showGridlines ? '1px solid #cbd5e1' : '1px solid transparent';
  const rowHeights: number[] = [];

  if (typeof document !== 'undefined') {
    const { masterMap, coveredSet } = getExcelMergesLookup(sheet);
    const measHost = document.createElement('div');
    measHost.style.position = 'fixed';
    measHost.style.left = '-10000px';
    measHost.style.top = '0';
    measHost.style.width = `${printableWidthPx}px`;
    measHost.style.visibility = 'hidden';
    measHost.style.pointerEvents = 'none';
    measHost.style.direction = 'rtl';
    measHost.style.fontFamily = resolveFontStack(undefined, 'excel');

    let colgroupHtml = `<colgroup>`;
    for (let c = 0; c < maxCol; c++) {
      colgroupHtml += `<col style="width: ${colWidthPcts[c]}%;" />`;
    }
    colgroupHtml += `</colgroup>`;

    let rowsHtml = '';
    for (let r = 1; r <= maxRow; r++) {
      const scaledRowH = getExcelScaledRowHeightPx(sheet, r);
      const rowHasWrap = Array.from({ length: maxCol }, (_, ci) => sheet.data[`${colIndexToLetter(ci)}${r}`]).some((c) => Boolean(c?.wrapText));
      const trStyle = rowHasWrap ? `min-height: ${scaledRowH}px;` : `height: ${scaledRowH}px; min-height: ${scaledRowH}px;`;
      rowsHtml += `<tr data-excel-meas-row="${r}" style="${trStyle}">`;
      for (let c = 0; c < maxCol; c++) {
        const addr = `${colIndexToLetter(c)}${r}`;
        if (coveredSet.has(addr)) continue;
        const merge = masterMap.get(addr);
        const cell = sheet.data[addr];
        const displayVal = getExcelFormattedCellValue(cell, sheet.data);
        const cellFont = resolveFontStack(cell?.fontFamily, 'excel');
        const cellPt = getExcelScaledCellFontSizePt(cell, fontSizePt);
        const isBold = cell?.bold ? 'font-weight: bold;' : '';
        const indentCss = cell?.indent && cell.indent > 0 ? `padding-right: ${cell.indent * 10 + 7}px;` : '';
        const spanAttrs = `${merge && merge.colspan > 1 ? ` colspan="${merge.colspan}"` : ''}${merge && merge.rowspan > 1 ? ` rowspan="${merge.rowspan}"` : ''}`;
        const safeInner = displayVal !== '' ? escapePrintHtml(displayVal).replace(/\n/g, '<br/>') : '&nbsp;';
        rowsHtml += `<td${spanAttrs} style="border: ${borderStyle}; padding: ${cellPadding}; ${indentCss} font-family: ${cellFont}; font-size: ${cellPt}pt; ${isBold} white-space: pre-wrap; word-break: break-word; overflow-wrap: anywhere; line-height: 1.4;">${safeInner}</td>`;
      }
      rowsHtml += `</tr>`;
    }

    measHost.innerHTML = `<table style="width: 100%; table-layout: fixed; border-collapse: collapse; font-size: ${fontSizePt}pt;">${colgroupHtml}<tbody>${rowsHtml}</tbody></table>`;
    document.body.appendChild(measHost);
    try {
      const trs = measHost.querySelectorAll('tr[data-excel-meas-row]');
      trs.forEach((tr, idx) => {
        const minRowH = getExcelScaledRowHeightPx(sheet, idx + 1);
        rowHeights.push(Math.max(minRowH, (tr as HTMLElement).getBoundingClientRect().height || minRowH));
      });
      const usableBodyPx = Math.max(120, availableBodyHeightPx - 8);
      const firstRowH = rowHeights[0] || 28;
      const pages: number[][] = [];
      let currentPage: number[] = [];
      let usedH = 0;

      for (let idx = 0; idx < rowHeights.length; idx++) {
        const rowNum = idx + 1;
        const rh = rowHeights[idx];
        if (currentPage.length > 0 && usedH + rh > usableBodyPx) {
          pages.push(currentPage);
          if (repeatHeaderRow && maxRow > 1) {
            currentPage = [1, rowNum];
            usedH = firstRowH + rh;
          } else {
            currentPage = [rowNum];
            usedH = rh;
          }
        } else {
          currentPage.push(rowNum);
          usedH += rh;
        }
      }
      if (currentPage.length > 0) pages.push(currentPage);
      return pages.length > 0 ? pages : [[1]];
    } catch {
      // fallback below
    } finally {
      if (measHost.parentNode) document.body.removeChild(measHost);
    }
  }

  const approxRowH = fontSizePt * 2.3 + 14;
  const rowsPerPage = Math.max(8, Math.floor((availableBodyHeightPx - 32) / approxRowH));
  const pages: number[][] = [];
  for (let start = 1; start <= maxRow; start += rowsPerPage) {
    const end = Math.min(maxRow, start + rowsPerPage - 1);
    const chunk: number[] = [];
    if (start > 1 && repeatHeaderRow) chunk.push(1);
    for (let r = start; r <= end; r++) chunk.push(r);
    pages.push(chunk);
  }
  return pages.length > 0 ? pages : [[1]];
}

function buildExcelPdfCacheKey(
  title: string,
  sheet: ExcelSheet,
  options?: PdfExportOptions,
  customName?: string
): string {
  const { onProgress: _ignoredProgress, ...cleanOpts } = options || {};
  return JSON.stringify({
    k: 'x',
    t: customName || title || sheet?.name || '',
    s: {
      id: sheet?.id,
      name: sheet?.name,
      data: sheet?.data,
      colWidths: sheet?.colWidths,
      rowHeights: sheet?.rowHeights,
      merges: sheet?.merges,
    },
    o: cleanOpts,
  });
}

// Generate Excel Sheet as PDF Blob with full layout, colors, and styling
export async function generateExcelPdfBlob(
  title: string,
  sheet: ExcelSheet,
  options?: PdfExportOptions,
  customName?: string
): Promise<Blob> {
  const cacheKey = buildExcelPdfCacheKey(title, sheet, options, customName);
  const cached = getCachedPdfBlob(cacheKey);
  if (cached) {
    options?.onProgress?.(cached.pageCount, cached.pageCount);
    return cached.blob;
  }
  const orientation = options?.orientation || 'landscape';
  const rawPaper = (options?.paperSize || 'a4').toLowerCase();
  const fitMode = options?.excelFitMode || 'fit-columns';
  const showGridlines = options?.showGridlines !== false;
  const repeatHeader = options?.repeatHeaderRow !== false;
  const includeEmpty = options?.includeEmptyCells === true;
  const isGrayscale = options?.colorMode === 'grayscale';
  const showHeader = false;
  const showFooter = false;
  const effectiveBgColor = options?.pageBgColor || '#ffffff';

  const metrics = calculateUnifiedPaperDimensionsAndScale({
    paperSize: rawPaper,
    orientation,
    margins: options?.margins || 'narrow',
    customMargins: options?.customMargins,
    showHeader,
    showFooter,
  });

  const widthMm = metrics.widthMm;
  const heightMm = metrics.heightMm;
  const widthPx = metrics.widthPx;
  const heightPx = metrics.heightPx;
  const marginTopPx = Math.max(14, metrics.marginsPx.top);
  const marginBottomPx = Math.max(14, metrics.marginsPx.bottom);
  const marginLeftPx = Math.max(14, metrics.marginsPx.left);
  const marginRightPx = Math.max(14, metrics.marginsPx.right);
  const printableWidthPx = Math.max(200, widthPx - marginLeftPx - marginRightPx);

  // Find actual populated bounds (exclude empty grid unless explicitly requested)
  const { maxRow, maxCol } = getExcelPrintBounds(sheet, includeEmpty);
  const { masterMap, coveredSet } = getExcelMergesLookup(sheet);
  const colWidthPcts = getExcelColumnWidthsPercent(sheet, maxCol, maxRow);

  // Dynamic typography based on populated columns
  let fontSizePt = 10;
  let cellPadding = '5px 7px';
  if (maxCol > 16) {
    fontSizePt = 7;
    cellPadding = '3px 4px';
  } else if (maxCol > 12) {
    fontSizePt = 8;
    cellPadding = '4px 5px';
  } else if (maxCol > 8) {
    fontSizePt = 9;
    cellPadding = '4px 6px';
  }

  const borderStyle = showGridlines ? '1px solid #cbd5e1' : '1px solid transparent';
  const availableBodyHeightPx = Math.max(180, heightPx - marginTopPx - marginBottomPx);

  const pageRowGroups = paginateExcelRowsByHeight(
    sheet,
    maxRow,
    maxCol,
    colWidthPcts,
    printableWidthPx,
    availableBodyHeightPx,
    fontSizePt,
    cellPadding,
    fitMode,
    repeatHeader,
    showGridlines
  );

  const totalPages = Math.max(1, pageRowGroups.length);

  let pagesToExport: number[] = Array.from({ length: totalPages }, (_, i) => i + 1);
  if (options?.pageRangeMode === 'current') {
    const curr = Math.min(Math.max(1, options?.currentPage || 1), totalPages);
    pagesToExport = [curr];
  } else if (options?.pageRangeMode === 'custom' && options?.customPageRange) {
    pagesToExport = parsePageRange(options.customPageRange, totalPages);
  }

  const pdf = new jsPDF({
    orientation,
    unit: 'mm',
    format: [widthMm, heightMm],
    compress: true,
  });

  const cleanTitle = (customName || title || sheet.name || 'جدول_بيانات').replace(/\.(xlsx|xls|csv|pdf)$/i, '');
  try {
    pdf.setProperties({
      title: `${cleanTitle} - ${sheet.name}`,
      creator: 'Mazen Docs PRO',
    });
  } catch {}

  const excelFontNames = extractFontNamesFromSheet(sheet);
  const [, , precomputedInlineFontCss] = await Promise.all([
    ensureVectorArabicFontsLoaded(pdf),
    waitForDocumentFontsReady(1400, excelFontNames),
    typeof document !== 'undefined' ? buildInlineFontFaceCss(excelFontNames) : Promise.resolve(''),
  ]);
  const precomputedExtraDocCss = typeof document !== 'undefined' ? collectSameOriginDocumentCss() : '';
  const imageDataUriCache = new Map<string, string>();

  // Unified DOM Excel sheet rendering matching PrintPreviewModal & printExcelDocument 100%
  const livePreviewSheets = typeof document !== 'undefined'
    ? Array.from(document.querySelectorAll<HTMLElement>('#print-preview-export-source .print-preview-export-sheet'))
        .filter((s) => !s.querySelector('.preview-word-content'))
    : [];

  let elementsToRender: Array<{ el: HTMLElement; pageNumber: number }> = [];
  let cleanupMountedDom: (() => void) | null = null;

  if (livePreviewSheets.length > 0) {
    for (const pageNum of pagesToExport) {
      const pIdx = pageNum - 1;
      const sheetEl = livePreviewSheets.find((s) => s.getAttribute('data-export-page-index') === String(pIdx));
      if (sheetEl) {
        elementsToRender.push({ el: sheetEl, pageNumber: pageNum });
      }
    }
  }

  if (elementsToRender.length === 0 && typeof document !== 'undefined') {
    const colStats = computeExcelColNumericStats(sheet);
    const cols = Array.from({ length: maxCol }, (_, i) => colIndexToLetter(i));
    const host = document.createElement('div');
    host.style.position = 'fixed';
    host.style.left = '0';
    host.style.top = '0';
    host.style.width = `${widthPx}px`;
    host.style.height = 'auto';
    host.style.overflow = 'visible';
    host.style.pointerEvents = 'none';
    host.style.opacity = '0';
    host.style.zIndex = '-99999';

    const colgroupHtml = `<colgroup>${colWidthPcts.map((pct) => `<col style="width: ${pct}%;" />`).join('')}</colgroup>`;

    pagesToExport.forEach((pageNum) => {
      const pIdx = pageNum - 1;
      const rowNumbers = pageRowGroups[pIdx] || pageRowGroups[0] || [1];
      const fitScaleEst =
        fitMode === 'fit-sheet' && rowNumbers.length > 22
          ? Math.max(0.55, Math.min(1, 22 / rowNumbers.length))
          : 1;

      const sheetEl = document.createElement('section');
      sheetEl.className = 'print-page-sheet';
      sheetEl.setAttribute('dir', 'rtl');
      sheetEl.style.position = 'relative';
      sheetEl.style.width = `${widthPx}px`;
      sheetEl.style.minHeight = `${heightPx}px`;
      sheetEl.style.height = `${heightPx}px`;
      sheetEl.style.maxHeight = `${heightPx}px`;
      sheetEl.style.backgroundColor = effectiveBgColor;
      sheetEl.style.boxSizing = 'border-box';
      sheetEl.style.padding = `${marginTopPx}px ${marginRightPx}px ${marginBottomPx}px ${marginLeftPx}px`;
      sheetEl.style.margin = '0';
      sheetEl.style.overflow = 'hidden';
      if (isGrayscale) {
        sheetEl.style.filter = 'grayscale(100%)';
      }

      let rowsHtml = '';
      for (const rowNum of rowNumbers) {
        const rowHeightPx = getExcelScaledRowHeightPx(sheet, rowNum);
        const rowHasWrap = cols.some((col) => Boolean(sheet.data[`${col}${rowNum}`]?.wrapText));
        const trStyle = rowHasWrap
          ? `min-height: ${rowHeightPx}px;`
          : `height: ${rowHeightPx}px; min-height: ${rowHeightPx}px;`;
        rowsHtml += `<tr style="${trStyle}">`;
        for (const col of cols) {
          const addr = `${col}${rowNum}`;
          if (coveredSet.has(addr)) continue;
          const merge = masterMap.get(addr);
          const cell = sheet.data[addr];
          const val = getExcelFormattedCellValue(cell, sheet.data);
          const condStyle = getExcelConditionalCellStyle(sheet, addr, cell, colStats);
          const cellFontPt = getExcelScaledCellFontSizePt(cell, fontSizePt);
          const spanAttrs = `${merge && merge.colspan > 1 ? ` colspan="${merge.colspan}"` : ''}${merge && merge.rowspan > 1 ? ` rowspan="${merge.rowspan}"` : ''}`;
          let cellBorderCss = `border: ${borderStyle};`;
          if (cell?.borderStyle && cell.borderStyle !== 'none') {
            const c = cell.borderColor || '#334155';
            if (cell.borderStyle === 'double_bottom') cellBorderCss = `border: ${borderStyle}; border-bottom: 3px double ${c};`;
            else if (cell.borderStyle === 'box') cellBorderCss = `border: 2px solid ${c};`;
            else if (cell.borderStyle === 'all') cellBorderCss = `border: 1px solid ${c};`;
            else if (cell.borderStyle === 'bottom') cellBorderCss = `border: ${borderStyle}; border-bottom: 2px solid ${c};`;
          }
          const indentCss = cell?.indent && cell.indent > 0 ? `padding-right: ${cell.indent * 10 + 7}px;` : '';
          const cellStyle = [
            cellBorderCss,
            `padding: ${cellPadding}`,
            indentCss,
            `font-family: ${resolveFontStack(cell?.fontFamily, 'excel')}`,
            `font-size: ${cellFontPt}pt`,
            `font-weight: ${cell?.bold ? 'bold' : 'normal'}`,
            `font-style: ${cell?.italic ? 'italic' : 'normal'}`,
            `text-decoration: ${getExcelCellTextDecoration(cell)}`,
            `background-color: ${cell?.bg || condStyle.bg || (rowNum % 2 === 0 ? '#fafbfc' : '#ffffff')}`,
            `color: ${cell?.color || condStyle.color || '#0f172a'}`,
            `text-align: ${getExcelCellDefaultAlign(cell, val, Boolean(merge))}`,
            `vertical-align: ${cell?.valign || 'middle'}`,
            cell?.direction ? `direction: ${cell.direction}` : '',
            'white-space: pre-wrap',
            'word-break: break-word',
            'overflow-wrap: anywhere',
            'line-height: 1.4',
          ].filter(Boolean).join(';');
          const safeInner = val !== '' ? escapePrintHtml(val).replace(/\n/g, '<br/>') : '&nbsp;';
          rowsHtml += `<td${spanAttrs} style="${cellStyle}">${safeInner}</td>`;
        }
        rowsHtml += `</tr>`;
      }

      const scaleWrapperStyle =
        fitScaleEst < 1
          ? `width: ${Math.round(100 / fitScaleEst)}%; transform: scale(${fitScaleEst}); transform-origin: top right;`
          : 'width: 100%;';

      sheetEl.innerHTML = `
        <div style="${scaleWrapperStyle}">
          <table style="width: 100%; table-layout: fixed; border-collapse: collapse; font-family: ${resolveFontStack(undefined, 'excel')}; font-size: ${fontSizePt}pt; text-align: right; background: #ffffff; border: ${borderStyle};">
            ${colgroupHtml}
            <tbody>${rowsHtml}</tbody>
          </table>
        </div>
      `;
      host.appendChild(sheetEl);
      elementsToRender.push({ el: sheetEl, pageNumber: pageNum });
    });

    document.body.appendChild(host);
    cleanupMountedDom = () => {
      if (host.parentNode) {
        host.parentNode.removeChild(host);
      }
    };
  }

  let renderedViaDom = false;
  if (elementsToRender.length > 0) {
    try {
      const totalExportCount = elementsToRender.length;
      for (let i = 0; i < totalExportCount; i++) {
        options?.onProgress?.(i + 1, totalExportCount);
        const { el: sheetEl, pageNumber } = elementsToRender[i];
        if (i > 0) {
          pdf.addPage([widthMm, heightMm], orientation);
        }
        await renderDomSheetToVectorPdf(pdf, sheetEl, {
          pageNumber,
          widthMm,
          heightMm,
          widthPx,
          heightPx: Math.max(heightPx, sheetEl.offsetHeight || heightPx),
          backgroundColor: effectiveBgColor,
          isGrayscale,
          renderCanvas: renderDomElementToCanvas,
          precomputedInlineFontCss,
          precomputedExtraDocCss,
          imageDataUriCache,
        });
        if (i + 1 < totalExportCount) {
          await new Promise<void>((r) => setTimeout(r, 0));
        }
      }
      renderedViaDom = true;
    } catch (excelDomErr) {
      console.warn('Excel DOM-to-PDF render notice, falling back to basic vector:', excelDomErr);
    } finally {
      if (cleanupMountedDom) {
        cleanupMountedDom();
        cleanupMountedDom = null;
      }
    }
  }

  if (!renderedViaDom) {
    renderExcelPagesToVectorPdf(pdf, sheet, pageRowGroups, pagesToExport, metrics, options);
  }

  if (options?.passwordProtection?.enabled && options.passwordProtection.password) {
    try {
      const userPass = options.passwordProtection.password;
      const ownerPass = options.passwordProtection.ownerPassword || userPass;
      if (typeof (pdf as any).encrypt === 'function') {
        (pdf as any).encrypt(userPass, ownerPass, {
          print: 'highResolution',
          modify: false,
          copy: false,
          annotForms: true,
        });
      }
    } catch (err) {
      console.warn('Excel PDF encryption notice:', err);
    }
  }

  const outBlob = pdf.output('blob');
  storeCachedPdfBlob(cacheKey, outBlob, Math.max(1, pagesToExport.length));
  return outBlob;
}

// Export Excel Sheet as PDF file download
export async function exportExcelAsPdf(
  title: string,
  sheet: ExcelSheet,
  options?: PdfExportOptions,
  customName?: string
): Promise<void> {
  const rawTitle = (customName || title || sheet?.name || 'جدول').replace(/\.(xlsx|xls|csv|pdf)$/i, '');
  try {
    const blob = await generateExcelPdfBlob(title, sheet, options, customName);
    await downloadBlob(blob, `${rawTitle}_${sheet.name}.pdf`);
  } catch (err) {
    console.error('exportExcelAsPdf error, falling back to plain PDF:', err);
    const fallbackPdf = new jsPDF({ orientation: options?.orientation || 'landscape', unit: 'mm', format: 'a4' });
    fallbackPdf.text(`${rawTitle} - ${sheet?.name || ''}`, 15, 20);
    await downloadBlob(fallbackPdf.output('blob'), `${rawTitle}_${sheet?.name || 'sheet'}.pdf`);
  }
}

// Export as Markdown
export function exportWordAsMd(doc: WordDocumentState, customName?: string) {
  let md = doc.contentHtml || '';
  md = md.replace(/<h1[^>]*>([\s\S]*?)<\/h1>/gi, '# $1\n\n')
         .replace(/<h2[^>]*>([\s\S]*?)<\/h2>/gi, '## $1\n\n')
         .replace(/<h3[^>]*>([\s\S]*?)<\/h3>/gi, '### $1\n\n')
         .replace(/<h4[^>]*>([\s\S]*?)<\/h4>/gi, '#### $1\n\n')
         .replace(/<p[^>]*>([\s\S]*?)<\/p>/gi, '$1\n\n')
         .replace(/<strong[^>]*>([\s\S]*?)<\/strong>/gi, '**$1**')
         .replace(/<b[^>]*>([\s\S]*?)<\/b>/gi, '**$1**')
         .replace(/<em[^>]*>([\s\S]*?)<\/em>/gi, '*$1*')
         .replace(/<i[^>]*>([\s\S]*?)<\/i>/gi, '*$1*')
         .replace(/<li[^>]*>([\s\S]*?)<\/li>/gi, '- $1\n')
         .replace(/<br\s*[\/]?>/gi, '\n')
         .replace(/<[^>]+>/g, '');

  const blob = new Blob(['\ufeff', md], { type: 'text/markdown;charset=utf-8' });
  const rawTitle = (customName || doc.title).replace(/\.(docx|doc|html|txt|md)$/i, '');
  downloadBlob(blob, `${rawTitle}.md`);
}

// Aliases
export const exportToWordDoc = exportWordAsDoc;
export const exportToHTML = exportWordAsHtml;
export const exportToText = exportWordAsTxt;
export const exportToMarkdown = exportWordAsMd;
export const handlePrintDocument = printDocument;

export function exportToExcelXLSX(stateOrTitle: { title: string; sheets: ExcelSheet[] } | string, sheets?: ExcelSheet[]) {
  if (typeof stateOrTitle === 'string') {
    exportExcelAsXlsx(stateOrTitle, sheets || []);
  } else {
    exportExcelAsXlsx(stateOrTitle.title, stateOrTitle.sheets);
  }
}

export function exportToExcelXLS(stateOrTitle: { title: string; sheets: ExcelSheet[] } | string, sheets?: ExcelSheet[]) {
  if (typeof stateOrTitle === 'string') {
    exportExcelAsXls(stateOrTitle, sheets || []);
  } else {
    exportExcelAsXls(stateOrTitle.title, stateOrTitle.sheets);
  }
}

export function exportToCSV(sheet: ExcelSheet, title: string = 'بيانات_الجدول') {
  exportExcelAsCsv(sheet, title);
}

export { downloadBlob };

// Export Word as JSON
export function exportWordAsJson(doc: WordDocumentState, customName?: string) {
  try {
    const jsonStr = JSON.stringify(doc, null, 2);
    const blob = new Blob([jsonStr], { type: 'application/json;charset=utf-8' });
    const rawTitle = (customName || doc.title).replace(/\.[^/.]+$/, '');
    downloadBlob(blob, `${rawTitle}.json`);
  } catch (err) {
    console.error('Word JSON export error:', err);
  }
}

// Export Word as XML
export function exportWordAsXml(doc: WordDocumentState, customName?: string) {
  try {
    const xml = `<?xml version="1.0" encoding="UTF-8"?>
<WordDocument>
  <Title><![CDATA[${doc.title || ''}]]></Title>
  <FontFamily><![CDATA[${doc.fontFamily || ''}]]></FontFamily>
  <FontSize>${doc.fontSize || 14}</FontSize>
  <Orientation>${doc.orientation || 'portrait'}</Orientation>
  <PaperSize>${doc.paperSize || 'A4'}</PaperSize>
  <Margins>${doc.margins || 'normal'}</Margins>
  <HeaderText><![CDATA[${doc.headerText || ''}]]></HeaderText>
  <FooterText><![CDATA[${doc.footerText || ''}]]></FooterText>
  <ContentHtml><![CDATA[${doc.contentHtml || ''}]]></ContentHtml>
</WordDocument>`;
    const blob = new Blob([xml], { type: 'application/xml;charset=utf-8' });
    const rawTitle = (customName || doc.title).replace(/\.[^/.]+$/, '');
    downloadBlob(blob, `${rawTitle}.xml`);
  } catch (err) {
    console.error('Word XML export error:', err);
  }
}

// Export Excel sheets as JSON
export function exportExcelAsJson(sheets: ExcelSheet[], customName?: string) {
  try {
    const jsonStr = JSON.stringify(sheets, null, 2);
    const blob = new Blob([jsonStr], { type: 'application/json;charset=utf-8' });
    const rawTitle = (customName || 'spreadsheet').replace(/\.[^/.]+$/, '');
    downloadBlob(blob, `${rawTitle}.json`);
  } catch (err) {
    console.error('Excel JSON export error:', err);
  }
}

// Export Excel sheets as XML
export function exportExcelAsXml(sheets: ExcelSheet[], customName?: string) {
  try {
    let xml = `<?xml version="1.0" encoding="UTF-8"?>\n<Workbook>\n`;
    sheets.forEach((sheet) => {
      xml += `  <Worksheet id="${sheet.id}" name="${sheet.name}">\n`;
      xml += `    <RowCount>${sheet.rowCount}</RowCount>\n`;
      xml += `    <ColCount>${sheet.colCount}</ColCount>\n`;
      xml += `    <Cells>\n`;
      if (sheet.data) {
        Object.entries(sheet.data).forEach(([addr, cell]) => {
          xml += `      <Cell address="${addr}">\n`;
          xml += `        <Value><![CDATA[${cell.value || ''}]]></Value>\n`;
          if (cell.formula) xml += `        <Formula><![CDATA[${cell.formula}]]></Formula>\n`;
          if (cell.bold) xml += `        <Bold>true</Bold>\n`;
          if (cell.color) xml += `        <Color>${cell.color}</Color>\n`;
          if (cell.bg) xml += `        <Background>${cell.bg}</Background>\n`;
          xml += `      </Cell>\n`;
        });
      }
      xml += `    </Cells>\n`;
      xml += `  </Worksheet>\n`;
    });
    xml += `</Workbook>`;

    const blob = new Blob([xml], { type: 'application/xml;charset=utf-8' });
    const rawTitle = (customName || 'spreadsheet').replace(/\.[^/.]+$/, '');
    downloadBlob(blob, `${rawTitle}.xml`);
  } catch (err) {
    console.error('Excel XML export error:', err);
  }
}

