import {
  stripKashidaBidiAndStrayDiacritics,
  reassembleSplitArabicWords,
  normalizeBracketsPunctuationAndParagraphs,
} from './pdfArabicNormalizer';

export type ScannerOcrEngineMode = 'auto' | 'local' | 'cloud';

export interface ScannerOcrProgress {
  phase: 'idle' | 'loading' | 'recognizing' | 'cloud' | 'done' | 'error';
  progress: number; // 0..100
  message: string;
}

export interface ScannerOcrResult {
  html: string;
  plainText: string;
  engineUsed: 'local' | 'cloud';
  fallbackReason?: string;
}

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Fixes visually inverted Arabic parentheses and cleans OCR artifacts while preserving
 * diacritics, hamzas, punctuation, dates, numbers, currency amounts, and the "لا" ligature.
 */
export function normalizeScannedArabicText(raw: string): string {
  if (!raw) return '';
  let text = stripKashidaBidiAndStrayDiacritics(raw, {
    stripKashidaAndBidi: true,
    stripStrayDiacritics: true,
  });
  text = reassembleSplitArabicWords(text);
  text = normalizeBracketsPunctuationAndParagraphs(text, {
    fixBrackets: true,
    fixPunctuation: true,
    splitParagraphs: true,
  });

  // Fix inverted opening/closing brackets around Arabic words
  text = text.replace(/\)(?=[\u0600-\u06ff])/g, (match, offset) => {
    const nextChunk = text.slice(offset + 1, offset + 24);
    if (nextChunk.includes('(')) return '(';
    return match;
  });

  return text;
}

/**
 * Offline deterministic Arabic proofreading & formatting cleanup for post-scan review.
 */
export function quickProofreadArabicScan(html: string): string {
  if (!html) return '';
  const wrapper = document.createElement('div');
  wrapper.innerHTML = html;

  const walkTextNodes = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const val = node.nodeValue || '';
      if (!val.trim()) return;
      let cleaned = stripKashidaBidiAndStrayDiacritics(val, {
        stripKashidaAndBidi: true,
        stripStrayDiacritics: true,
      });
      cleaned = reassembleSplitArabicWords(cleaned);
      cleaned = normalizeBracketsPunctuationAndParagraphs(cleaned, {
        fixBrackets: true,
        fixPunctuation: true,
        splitParagraphs: false,
      });
      node.nodeValue = cleaned;
      return;
    }
    node.childNodes.forEach(walkTextNodes);
  };

  walkTextNodes(wrapper);
  return wrapper.innerHTML;
}

/**
 * Unifies scanned HTML blocks to clean RTL A4 editor formatting with letter-spacing: 0px
 * and zero per-letter word splitting.
 */
export function unifyScannedFormattingHtml(html: string, fontSizePt = 14): string {
  if (!html) return '';
  const wrapper = document.createElement('div');
  wrapper.innerHTML = html;

  const blocks = wrapper.querySelectorAll('p, h1, h2, h3, li, td, th, blockquote');
  blocks.forEach((el) => {
    const node = el as HTMLElement;
    const tag = node.tagName.toLowerCase();
    node.setAttribute('dir', 'rtl');
    node.style.direction = 'rtl';
    node.style.unicodeBidi = 'plaintext';
    node.style.letterSpacing = '0px';
    node.style.fontFamily = "'Amiri', 'Cairo', 'Traditional Arabic', serif";
    if (tag === 'h1') {
      node.style.fontSize = `${fontSizePt + 4}pt`;
      node.style.fontWeight = '700';
      node.style.textAlign = 'center';
      node.style.margin = '0 0 8pt 0';
    } else if (tag === 'h2' || tag === 'h3') {
      node.style.fontSize = `${fontSizePt + 2}pt`;
      node.style.fontWeight = '700';
      node.style.textAlign = node.style.textAlign === 'center' ? 'center' : 'right';
      node.style.margin = '6pt 0 4pt 0';
    } else if (tag === 'td' || tag === 'th') {
      node.style.fontSize = `${Math.max(10, fontSizePt - 2)}pt`;
      node.style.border = '1px solid #94a3b8';
      node.style.padding = '4pt 6pt';
      node.style.textAlign = 'right';
    } else {
      node.style.fontSize = `${fontSizePt}pt`;
      node.style.lineHeight = '1.65';
      node.style.margin = '0 0 4pt 0';
      if (node.style.textAlign !== 'center') {
        node.style.textAlign = 'right';
      }
    }
  });

  const tables = wrapper.querySelectorAll('table');
  tables.forEach((t) => {
    const tbl = t as HTMLElement;
    tbl.setAttribute('dir', 'rtl');
    tbl.style.width = '100%';
    tbl.style.borderCollapse = 'collapse';
    tbl.style.margin = '6pt 0';
    tbl.style.letterSpacing = '0px';
  });

  return wrapper.innerHTML;
}

/**
 * Converts plain OCR text into structured editable RTL HTML blocks (headings, tables, lists, signatures).
 */
export function buildEditableScanHtmlFromText(rawText: string): string {
  const cleaned = normalizeScannedArabicText(rawText);
  if (!cleaned) return '';

  const lines = cleaned.split('\n').map((l) => l.trim());
  const htmlParts: string[] = [];
  let tableBuffer: string[][] = [];

  const flushTable = () => {
    if (tableBuffer.length === 0) return;
    const rowsHtml = tableBuffer
      .map((cells, rIdx) => {
        const tag = rIdx === 0 ? 'th' : 'td';
        const bg = rIdx === 0 ? 'background:#f1f5f9; font-weight:700;' : '';
        return `<tr>${cells
          .map(
            (cell) =>
              `<${tag} dir="rtl" style="border:1px solid #94a3b8; padding:4pt 6pt; text-align:right; direction:rtl; letter-spacing:0px; ${bg}">${escapeHtml(cell)}</${tag}>`
          )
          .join('')}</tr>`;
      })
      .join('');
    htmlParts.push(
      `<table dir="rtl" style="width:100%; border-collapse:collapse; margin:6pt 0; direction:rtl; letter-spacing:0px;"><tbody>${rowsHtml}</tbody></table>`
    );
    tableBuffer = [];
  };

  for (const line of lines) {
    if (!line) {
      flushTable();
      continue;
    }

    // Detect simple table rows separated by pipe or multiple tabs
    if (line.includes('|') || line.includes('\t')) {
      const cells = line
        .split(/\||\t+/)
        .map((c) => c.trim())
        .filter((c) => c.length > 0);
      if (cells.length >= 2) {
        tableBuffer.push(cells);
        continue;
      }
    }
    flushTable();

    // Basmalah centered heading
    if (/^[\[\(\s]*بسم\s+الله\s+الرحمن\s+الرحيم[\]\)\s]*$/.test(line)) {
      htmlParts.push(
        `<h2 dir="rtl" data-align-mode="center" style="direction:rtl; unicode-bidi:plaintext; text-align:center; text-align-last:center; text-indent:0px; letter-spacing:0px; font-weight:700; font-size:15pt; margin:0 0 8pt 0;">${escapeHtml(line)}</h2>`
      );
      continue;
    }

    // Numbered/major legal headings
    if (
      /^(الموضوع|أولاً|أولا|ثانياً|ثانيا|ثالثاً|ثالثا|رابعاً|رابعًا|خامساً|خامسا|سادساً|سادسا|الطلبات|القرار|الحكم|تنويه|ملاحظة)\s*[:：\-]/.test(
        line
      )
    ) {
      htmlParts.push(
        `<h3 dir="rtl" style="direction:rtl; unicode-bidi:plaintext; text-align:right; letter-spacing:0px; font-weight:700; font-size:14pt; margin:8pt 0 3pt 0;">${escapeHtml(line)}</h3>`
      );
      continue;
    }

    // Signature / closing lines
    if (/^(التوقيع|مقدمه|مقدمة|الاسم|الختم|وتفضلوا|والسلام\s+عليكم)/.test(line) && line.length < 72) {
      htmlParts.push(
        `<p dir="rtl" style="direction:rtl; unicode-bidi:plaintext; text-align:right; letter-spacing:0px; font-weight:600; font-size:13.5pt; margin:6pt 0 2pt 0;">${escapeHtml(line)}</p>`
      );
      continue;
    }

    htmlParts.push(
      `<p dir="rtl" style="direction:rtl; unicode-bidi:plaintext; text-align:right; letter-spacing:0px; font-size:13.5pt; line-height:1.65; margin:0 0 4pt 0;">${escapeHtml(line)}</p>`
    );
  }

  flushTable();
  return htmlParts.join('\n');
}

/**
 * Extracts plain readable text from an HTML fragment while preserving block newlines.
 */
export function extractPlainTextFromScanHtml(html: string): string {
  const el = document.createElement('div');
  el.innerHTML = html
    .replace(/<\/(?:p|div|h[1-6]|li|tr)>/gi, '\n')
    .replace(/<br\s*\/?>/gi, '\n');
  return (el.textContent || '')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/**
 * Wraps extracted editable HTML with an optional flatbed scan image layer that can be
 * toggled visible/hidden or omitted from printing.
 */
export function wrapScanResultWithOptionalReferenceImage(
  textHtml: string,
  imageDataUrl: string | null,
  options: {
    attachReferenceImage: boolean;
    hideReferenceOnPrint?: boolean;
  }
): string {
  const safeText = textHtml.trim();
  if (!options.attachReferenceImage || !imageDataUrl) {
    return safeText;
  }
  const printClass = options.hideReferenceOnPrint !== false ? ' no-print' : '';
  const refBlock = `<div data-scanner-ref-layer="true" class="scanner-ref-layer${printClass}" contenteditable="false" style="margin:6pt auto 10pt auto; padding:4pt; border:1px dashed #94a3b8; border-radius:6px; background:#f8fafc; text-align:center; page-break-inside:avoid;">
  <img src="${imageDataUrl}" alt="نسخة ضوئية مرجعية" style="display:block; max-width:100%; max-height:245mm; width:auto; height:auto; margin:0 auto; border-radius:3px;" />
</div>`;
  return safeText ? `${refBlock}\n${safeText}` : refBlock;
}

/**
 * Runs local offline-first Arabic OCR via Tesseract.js (caches ara.traineddata in IndexedDB).
 */
async function runLocalTesseractOcr(
  imageDataUrl: string,
  lang: 'ara' | 'ara+eng',
  onProgress?: (p: ScannerOcrProgress) => void
): Promise<ScannerOcrResult> {
  onProgress?.({
    phase: 'loading',
    progress: 8,
    message: 'جاري تجهيز محرك القراءة المحلي (بدون إنترنت)...',
  });

  const tesseractMod = await import('tesseract.js');
  const createWorker = tesseractMod.createWorker || tesseractMod.default?.createWorker;
  if (!createWorker) {
    throw new Error('تعذر تحميل محرك Tesseract.js المحلي.');
  }

  let worker: Awaited<ReturnType<typeof createWorker>> | null = null;
  try {
    worker = await createWorker(lang, 1, {
      cacheMethod: 'write',
      logger: (m: { status?: string; progress?: number }) => {
        const pct = Math.max(0, Math.min(100, Math.round((m.progress || 0) * 100)));
        if (m.status === 'loading tesseract core' || m.status === 'loading language traineddata') {
          onProgress?.({
            phase: 'loading',
            progress: Math.max(10, Math.round(pct * 0.45)),
            message: 'جاري تحميل/استدعاء حزمة اللغة العربية المحلية...',
          });
        } else if (m.status === 'recognizing text') {
          onProgress?.({
            phase: 'recognizing',
            progress: Math.max(45, 45 + Math.round(pct * 0.52)),
            message: `جاري استخراج النص محلياً... ${pct}%`,
          });
        }
      },
    });

    const result = await worker.recognize(imageDataUrl);
    const rawText = result?.data?.text || '';
    const html = buildEditableScanHtmlFromText(rawText);
    const plainText = extractPlainTextFromScanHtml(html) || normalizeScannedArabicText(rawText);

    onProgress?.({
      phase: 'done',
      progress: 100,
      message: 'تم استخراج النص محلياً بنجاح.',
    });

    return {
      html,
      plainText,
      engineUsed: 'local',
    };
  } finally {
    if (worker) {
      await worker.terminate().catch(() => {});
    }
  }
}

/**
 * Calls the server-side high-accuracy OCR endpoint (/api/pdf-ocr).
 */
async function runCloudScannerOcr(
  imageDataUrl: string,
  onProgress?: (p: ScannerOcrProgress) => void
): Promise<ScannerOcrResult> {
  onProgress?.({
    phase: 'cloud',
    progress: 35,
    message: 'جاري استخراج النص والجداول عبر المحرك السحابي عالي الدقة...',
  });

  const resp = await fetch('/api/pdf-ocr', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      pages: [
        {
          pageNumber: 1,
          imageBase64: imageDataUrl,
          mimeType: 'image/jpeg',
        },
      ],
    }),
  });

  const payload = await resp.json().catch(() => ({}));
  if (!resp.ok) {
    throw new Error(payload?.error || `تعذر الاتصال بمحرك OCR السحابي (${resp.status})`);
  }

  const htmlRaw = String(payload?.pages?.[0]?.html || '').trim();
  if (!htmlRaw) {
    throw new Error('لم يتم إرجاع نص من المحرك السحابي.');
  }

  const normalizedHtml = unifyScannedFormattingHtml(htmlRaw, 13.5);
  const plainText = extractPlainTextFromScanHtml(normalizedHtml);

  onProgress?.({
    phase: 'done',
    progress: 100,
    message: 'تم استخراج النص والجداول بدقة عالية.',
  });

  return {
    html: normalizedHtml,
    plainText,
    engineUsed: 'cloud',
  };
}

/**
 * Smart OCR runner supporting Offline-First / Auto-Upgrade / Cloud-Only modes.
 */
export async function runSmartScannerOcr(
  imageDataUrl: string,
  options: {
    engineMode: ScannerOcrEngineMode;
    lang?: 'ara' | 'ara+eng';
    onProgress?: (p: ScannerOcrProgress) => void;
  }
): Promise<ScannerOcrResult> {
  const lang = options.lang ?? 'ara';
  const isOnline = typeof navigator !== 'undefined' ? navigator.onLine : true;

  if (options.engineMode === 'local') {
    return runLocalTesseractOcr(imageDataUrl, lang, options.onProgress);
  }

  if (options.engineMode === 'cloud') {
    if (!isOnline) {
      throw new Error('لا يوجد اتصال بالإنترنت لتشغيل المحرك السحابي. اختر المحرك المحلي أو التلقائي.');
    }
    return runCloudScannerOcr(imageDataUrl, options.onProgress);
  }

  // Auto mode: upgrade seamlessly to Cloud OCR when online, fall back to offline Tesseract.js
  if (isOnline) {
    try {
      return await runCloudScannerOcr(imageDataUrl, options.onProgress);
    } catch (cloudErr: any) {
      const reason = cloudErr?.message || 'تعذر الاتصال بالمحرك السحابي، تم التحويل إلى المحلي.';
      options.onProgress?.({
        phase: 'loading',
        progress: 15,
        message: 'تعذر المحرك السحابي؛ جاري التبديل تلقائياً إلى القراءة المحلية...',
      });
      const localRes = await runLocalTesseractOcr(imageDataUrl, lang, options.onProgress);
      return {
        ...localRes,
        fallbackReason: reason,
      };
    }
  }

  return runLocalTesseractOcr(imageDataUrl, lang, options.onProgress);
}
