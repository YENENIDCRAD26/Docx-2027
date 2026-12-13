import JSZip from 'jszip';
import mammoth from 'mammoth';
import type { PaperSize, WordDocumentState } from '../types';
import { UNIFIED_PAPER_SIZES, SupportedPaperKey, MANUAL_PAGE_BREAK_HTML } from './paperDimensions';
import { normalizeImportedWordHtml } from './wordHtmlNormalizer';

export interface RichDocxImportResult {
  title: string;
  html: string;
  restoredState: Partial<WordDocumentState>;
}

const ARABIC_CHAR_REGEX = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;

const PUA_AND_PRESENTATION_MAP: Record<string, string> = {
  '\uFE70': '\u064B',
  '\uFE71': '\u064B',
  '\uFE72': '\u064C',
  '\uFE73': '\u064C',
  '\uFE74': '\u064D',
  '\uFE76': '\u064E',
  '\uFE77': '\u064E',
  '\uFE78': '\u064F',
  '\uFE79': '\u064F',
  '\uFE7A': '\u0650',
  '\uFE7B': '\u0650',
  '\uFE7C': '\u0651',
  '\uFE7D': '\u0651',
  '\uFE7E': '\u0652',
  '\uFE7F': '\u0652',
  '\uFEFB': 'لا',
  '\uFEFC': 'لا',
  '\uFEF5': 'لآ',
  '\uFEF6': 'لآ',
  '\uFEF7': 'لأ',
  '\uFEF8': 'لأ',
  '\uFEF9': 'لإ',
  '\uFEFA': 'لإ',
  '\uFDF2': 'الله',
  '\uFDFA': 'صلى الله عليه وسلم',
};

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function cleanDocxTitle(rawName?: string): string {
  if (!rawName) return 'مستند';
  let cleaned = rawName.split('?')[0].split('#')[0];
  try {
    cleaned = decodeURIComponent(cleaned.replace(/\+/g, ' '));
  } catch {}
  cleaned = cleaned.replace(/\.[^/.]+$/, '').trim();
  return cleaned || 'مستند';
}

function normalizeTextForMatch(raw: string): string {
  return raw
    .replace(/[\u200B-\u200F\uFEFF\u00A0]/g, ' ')
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function cleanArabicDocxText(raw: string): string {
  if (!raw) return '';
  let out = '';
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    out += PUA_AND_PRESENTATION_MAP[ch] ?? ch;
  }
  if (/[\uFB50-\uFDFF\uFE70-\uFEFF]/.test(out)) {
    try {
      out = out.normalize('NFKC');
    } catch {}
  }
  return out
    .replace(/[\u200E\u200F\u202A-\u202E\u2066-\u2069\u200B\u2060\u180E\uFEFF\u00AD]/g, '')
    .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, ' ')
    .replace(/([0-9\u0660-\u0669])\s*([/\-])\s*(?=[0-9\u0660-\u0669])/g, '$1$2')
    .replace(/(\d+)\s+هـ\b/g, '$1 هـ')
    .normalize('NFC');
}

function twipsToCm(twipsVal: string | null | undefined, minCm = 0.4, maxCm = 4.5): number | undefined {
  if (!twipsVal) return undefined;
  const n = Number(twipsVal);
  if (!Number.isFinite(n) || n < 0) return undefined;
  const cm = Math.round((n / 566.929) * 100) / 100;
  return Math.max(minCm, Math.min(maxCm, cm));
}

function twipsToIndentCm(twipsVal: string | null | undefined): number | undefined {
  if (!twipsVal) return undefined;
  const n = Number(twipsVal);
  if (!Number.isFinite(n) || n <= 0) return undefined;
  const cm = Math.round((n / 566.929) * 100) / 100;
  if (cm < 0.08) return undefined;
  return Math.min(3.5, cm);
}

function detectDocxPaperSize(
  widthTwipsStr: string | null | undefined,
  heightTwipsStr: string | null | undefined,
  explicitOrient?: string | null
): { paperSize: PaperSize; orientation: 'portrait' | 'landscape' } {
  const wTwips = Number(widthTwipsStr || 0);
  const hTwips = Number(heightTwipsStr || 0);
  if (!Number.isFinite(wTwips) || !Number.isFinite(hTwips) || wTwips <= 0 || hTwips <= 0) {
    return {
      paperSize: 'A4',
      orientation: explicitOrient === 'landscape' ? 'landscape' : 'portrait',
    };
  }

  const wMm = (wTwips / 1440) * 25.4;
  const hMm = (hTwips / 1440) * 25.4;
  const orientation: 'portrait' | 'landscape' =
    explicitOrient === 'landscape' || wMm > hMm + 5 ? 'landscape' : 'portrait';
  const shortMm = Math.min(wMm, hMm);
  const longMm = Math.max(wMm, hMm);

  let bestKey: SupportedPaperKey = 'A4';
  let bestDiff = Infinity;
  (Object.keys(UNIFIED_PAPER_SIZES) as SupportedPaperKey[]).forEach((key) => {
    const def = UNIFIED_PAPER_SIZES[key];
    const diff = Math.abs(def.widthMm - shortMm) + Math.abs(def.heightMm - longMm);
    if (diff < bestDiff) {
      bestDiff = diff;
      bestKey = key;
    }
  });

  return {
    paperSize: bestDiff < 25 ? bestKey : 'A4',
    orientation,
  };
}

function mapDocxFontName(rawFont?: string | null): string | undefined {
  if (!rawFont) return undefined;
  const trimmed = rawFont.trim();
  if (!trimmed) return undefined;
  const lower = trimmed.toLowerCase();
  if (lower.includes('cairo')) return 'Cairo';
  if (lower.includes('amiri')) return 'Amiri';
  if (lower.includes('tajawal')) return 'Tajawal';
  if (lower.includes('noto sans arabic')) return 'Noto Sans Arabic';
  if (lower.includes('noto naskh')) return 'Noto Naskh Arabic';
  if (lower.includes('traditional arabic')) return 'Traditional Arabic';
  if (lower.includes('simplified arabic')) return 'Simplified Arabic';
  if (lower.includes('sakkal')) return 'Sakkal Majalla';
  if (lower.includes('andalus')) return 'Andalus';
  if (lower.includes('arial')) return 'Arial';
  if (lower.includes('times new roman')) return 'Times New Roman';
  if (lower.includes('calibri')) return 'Calibri';
  if (lower.includes('tahoma')) return 'Tahoma';
  if (lower.includes('georgia')) return 'Georgia';
  if (lower.includes('kufi') || lower.includes('reem')) return 'Reem Kufi';
  if (lower.includes('ruqaa') || lower.includes('aref')) return 'Aref Ruqaa';
  if (lower.includes('marhey')) return 'Marhey';
  if (lower.includes('lateef')) return 'Lateef';
  if (lower.includes('scheherazade')) return 'Scheherazade New';
  return trimmed;
}

function getDirectChildrenByName(parent: Element | null | undefined, nodeName: string): Element[] {
  if (!parent) return [];
  const res: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (child.nodeType === 1 && (child as Element).nodeName === nodeName) {
      res.push(child as Element);
    }
  }
  return res;
}

function getFirstDirectChild(parent: Element | null | undefined, nodeName: string): Element | null {
  if (!parent) return null;
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (child.nodeType === 1 && (child as Element).nodeName === nodeName) {
      return child as Element;
    }
  }
  return null;
}

function getAttr(el: Element | null | undefined, name: string): string | null {
  if (!el) return null;
  return el.getAttribute(name) ?? el.getAttribute(`w:${name.replace(/^w:/, '')}`);
}

interface DocxParagraphXmlMeta {
  normText: string;
  rawText: string;
  dir: 'rtl' | 'ltr';
  align: 'right' | 'center' | 'left' | 'justify';
  marginRightCm?: number;
  marginLeftCm?: number;
  textIndentCm?: number;
  dominantFontSizePt?: number;
  dominantFontFamily?: string;
  dominantColor?: string;
  bgColor?: string;
  headingLevel?: 1 | 2 | 3 | 4;
  inTable: boolean;
}

interface DocxStyleDef {
  name?: string;
  basedOn?: string;
  align?: 'right' | 'center' | 'left' | 'justify';
  bidi?: boolean;
  fontSizePt?: number;
  fontFamily?: string;
  color?: string;
  outlineLvl?: number;
  lineSpacing?: number;
}

function resolveAlignmentFromJc(jcVal: string | null | undefined, bidi: boolean): 'right' | 'center' | 'left' | 'justify' | undefined {
  if (!jcVal) return undefined;
  const v = jcVal.toLowerCase();
  if (v === 'center') return 'center';
  if (v === 'left') return 'left';
  if (v === 'right') return 'right';
  if (v === 'both' || v === 'distribute') return 'justify';
  if (v === 'start') return bidi ? 'right' : 'left';
  if (v === 'end') return bidi ? 'left' : 'right';
  return undefined;
}

function resolveHeadingLevelFromStyle(styleId: string | undefined, styleName: string | undefined, outlineLvl?: number): 1 | 2 | 3 | 4 | undefined {
  const combined = `${styleId || ''} ${styleName || ''}`.toLowerCase();
  if (/\btitle\b|عنوان رئيسي|^العنوان$/.test(combined)) return 1;
  if (/\bheading\s*1\b|heading1|عنوان\s*1/.test(combined)) return 1;
  if (/\bsubtitle\b|heading\s*2\b|heading2|عنوان\s*2/.test(combined)) return 2;
  if (/\bheading\s*3\b|heading3|عنوان\s*3/.test(combined)) return 3;
  if (/\bheading\s*4\b|heading4|عنوان\s*4/.test(combined)) return 4;
  if (typeof outlineLvl === 'number' && outlineLvl >= 0 && outlineLvl <= 3) {
    return (outlineLvl + 1) as 1 | 2 | 3 | 4;
  }
  return undefined;
}

async function parseHeaderOrFooterText(zip: JSZip, prefix: 'header' | 'footer'): Promise<string> {
  const candidates = Object.keys(zip.files)
    .filter((name) => new RegExp(`^word/${prefix}\\d*\\.xml$`, 'i').test(name))
    .sort();
  const lines: string[] = [];
  const parser = new DOMParser();

  for (const path of candidates) {
    try {
      const xml = await zip.file(path)?.async('text');
      if (!xml) continue;
      const doc = parser.parseFromString(xml, 'text/xml');
      const pNodes = Array.from(doc.getElementsByTagName('w:p'));
      for (const p of pNodes) {
        const tNodes = Array.from(p.getElementsByTagName('w:t'));
        const line = cleanArabicDocxText(tNodes.map((n) => n.textContent || '').join('')).trim();
        if (line && !/^\d+$/.test(line)) {
          lines.push(line);
        }
      }
      if (lines.length > 0) break;
    } catch {}
  }
  return lines.join(' • ').slice(0, 180);
}

async function extractRelsImageMap(zip: JSZip): Promise<Map<string, string>> {
  const relMap = new Map<string, string>();
  try {
    const relsXml = await zip.file('word/_rels/document.xml.rels')?.async('text');
    if (!relsXml) return relMap;
    const parser = new DOMParser();
    const doc = parser.parseFromString(relsXml, 'text/xml');
    const rels = Array.from(doc.getElementsByTagName('Relationship'));
    for (const rel of rels) {
      const id = rel.getAttribute('Id');
      const target = rel.getAttribute('Target');
      const type = rel.getAttribute('Type') || '';
      if (!id || !target || !type.includes('/image')) continue;
      const cleanPath = target.startsWith('/') ? target.slice(1) : target.startsWith('word/') ? target : `word/${target}`;
      const zipEntry = zip.file(cleanPath);
      if (!zipEntry) continue;
      try {
        const base64 = await zipEntry.async('base64');
        const ext = cleanPath.split('.').pop()?.toLowerCase() || 'png';
        const mime =
          ext === 'jpg' || ext === 'jpeg'
            ? 'image/jpeg'
            : ext === 'webp'
            ? 'image/webp'
            : ext === 'gif'
            ? 'image/gif'
            : ext === 'svg'
            ? 'image/svg+xml'
            : 'image/png';
        relMap.set(id, `data:${mime};base64,${base64}`);
      } catch {}
    }
  } catch {}
  return relMap;
}

async function parseNumberingFormats(zip: JSZip): Promise<Map<string, boolean>> {
  // Maps numId -> isOrdered (true = ol, false = ul)
  const result = new Map<string, boolean>();
  try {
    const xml = await zip.file('word/numbering.xml')?.async('text');
    if (!xml) return result;
    const doc = new DOMParser().parseFromString(xml, 'text/xml');
    const abstractFormats = new Map<string, boolean>();

    Array.from(doc.getElementsByTagName('w:abstractNum')).forEach((abs) => {
      const absId = abs.getAttribute('w:abstractNumId');
      if (!absId) return;
      const lvl = abs.getElementsByTagName('w:lvl')[0];
      const numFmt = lvl?.getElementsByTagName('w:numFmt')[0]?.getAttribute('w:val')?.toLowerCase() || 'decimal';
      abstractFormats.set(absId, numFmt !== 'bullet' && numFmt !== 'none');
    });

    Array.from(doc.getElementsByTagName('w:num')).forEach((numEl) => {
      const numId = numEl.getAttribute('w:numId');
      const absRef = numEl.getElementsByTagName('w:abstractNumId')[0]?.getAttribute('w:val');
      if (numId && absRef) {
        result.set(numId, abstractFormats.get(absRef) ?? true);
      }
    });
  } catch {}
  return result;
}

function buildTextMatchesSimilarity(a: string, b: string): number {
  if (!a || !b) return 0;
  if (a === b) return 1;
  if (a.includes(b) || b.includes(a)) {
    const minLen = Math.min(a.length, b.length);
    const maxLen = Math.max(a.length, b.length);
    return maxLen > 0 ? Math.max(0.75, minLen / maxLen) : 0;
  }
  const aTokens = a.split(' ').filter((w) => w.length > 1);
  const bSet = new Set(b.split(' ').filter((w) => w.length > 1));
  if (aTokens.length === 0 || bSet.size === 0) return 0;
  let shared = 0;
  for (const t of aTokens) {
    if (bSet.has(t)) shared++;
  }
  return shared / Math.max(aTokens.length, bSet.size);
}

function enrichHtmlFromXmlMeta(
  rawHtml: string,
  xmlParas: DocxParagraphXmlMeta[],
  docDefaultDir: 'rtl' | 'ltr',
  docDefaultFontSizePt: number | undefined
): string {
  const parser = new DOMParser();
  const doc = parser.parseFromString(rawHtml, 'text/html');

  // Clean all text nodes against broken Presentation Forms / date spacing artifacts
  const textWalker = doc.createTreeWalker(doc.body, NodeFilter.SHOW_TEXT, null);
  let tNode: Text | null;
  while ((tNode = textWalker.nextNode() as Text | null)) {
    if (tNode.nodeValue) {
      tNode.nodeValue = cleanArabicDocxText(tNode.nodeValue);
    }
  }

  const htmlBlocks = Array.from(doc.body.querySelectorAll('p, h1, h2, h3, h4, h5, h6, li, blockquote'));
  let cursor = 0;

  for (const el of htmlBlocks) {
    const htmlEl = el as HTMLElement;
    const rawText = htmlEl.textContent || '';
    const norm = normalizeTextForMatch(rawText);
    const isInsideTable = !!htmlEl.closest('table');

    let matched: DocxParagraphXmlMeta | null = null;
    if (norm) {
      let bestIdx = -1;
      let bestScore = 0;
      const limit = Math.min(xmlParas.length, cursor + 14);
      for (let j = cursor; j < limit; j++) {
        const candidate = xmlParas[j];
        if (!candidate.normText) continue;
        if (candidate.normText === norm) {
          bestIdx = j;
          bestScore = 1;
          break;
        }
        const sim = buildTextMatchesSimilarity(norm, candidate.normText);
        if (sim > bestScore && sim >= 0.62) {
          bestScore = sim;
          bestIdx = j;
        }
      }
      if (bestIdx !== -1) {
        matched = xmlParas[bestIdx];
        cursor = bestIdx + 1;
      }
    } else if (cursor < xmlParas.length && !xmlParas[cursor].normText) {
      matched = xmlParas[cursor];
      cursor++;
    }

    const parentListEl = htmlEl.tagName === 'LI' ? (htmlEl.closest('ol, ul') as HTMLElement | null) : null;
    const parentListHasArabic = parentListEl ? ARABIC_CHAR_REGEX.test(parentListEl.textContent || '') : false;
    const inferredDir: 'rtl' | 'ltr' = htmlEl.tagName === 'LI' && (parentListHasArabic || docDefaultDir === 'rtl')
      ? 'rtl'
      : matched
      ? matched.dir
      : ARABIC_CHAR_REGEX.test(rawText)
      ? 'rtl'
      : /[A-Za-z]/.test(rawText)
      ? 'ltr'
      : docDefaultDir;

    htmlEl.setAttribute('dir', inferredDir);
    htmlEl.style.direction = inferredDir;

    if (matched) {
      if (!htmlEl.style.textAlign) {
        htmlEl.style.textAlign = matched.align;
      }
      // Preserve intentional indentation for clauses / blocks outside tables
      if (!isInsideTable && htmlEl.tagName !== 'LI') {
        if (matched.marginRightCm && inferredDir === 'rtl') {
          htmlEl.style.marginRight = `${matched.marginRightCm}cm`;
        }
        if (matched.marginLeftCm && inferredDir === 'ltr') {
          htmlEl.style.marginLeft = `${matched.marginLeftCm}cm`;
        }
        if (matched.textIndentCm) {
          htmlEl.style.textIndent = `${matched.textIndentCm}cm`;
        }
      }
      if (
        matched.dominantFontSizePt &&
        (!docDefaultFontSizePt || Math.abs(matched.dominantFontSizePt - docDefaultFontSizePt) >= 1) &&
        !htmlEl.style.fontSize &&
        !htmlEl.querySelector('[style*="font-size"]')
      ) {
        htmlEl.style.fontSize = `${matched.dominantFontSizePt}pt`;
      }
      if (matched.dominantColor && !htmlEl.style.color && !htmlEl.querySelector('[style*="color"]')) {
        htmlEl.style.color = matched.dominantColor;
      }
      if (matched.bgColor && !htmlEl.style.backgroundColor) {
        htmlEl.style.backgroundColor = matched.bgColor;
      }
    } else if (!htmlEl.style.textAlign) {
      htmlEl.style.textAlign = inferredDir === 'rtl' ? 'right' : 'left';
    }
  }

  // Ensure lists and tables preserve clean direction and full cell editability
  doc.body.querySelectorAll('ul, ol').forEach((listEl) => {
    const l = listEl as HTMLElement;
    const txt = l.textContent || '';
    const listDir: 'rtl' | 'ltr' = ARABIC_CHAR_REGEX.test(txt) ? 'rtl' : docDefaultDir;
    l.setAttribute('dir', listDir);
    l.style.direction = listDir;
    l.style.width = '100%';
    l.style.maxWidth = '100%';
    l.style.boxSizing = 'border-box';
    l.style.unicodeBidi = 'isolate';
    l.style.listStylePosition = 'outside';
    l.style.marginLeft = '0';
    l.style.marginRight = '0';
    if (listDir === 'rtl') {
      l.style.paddingRight = '24px';
      l.style.paddingLeft = '0';
      if (!l.style.textAlign || l.style.textAlign === 'left') {
        l.style.textAlign = 'right';
      }
    } else {
      l.style.paddingLeft = '24px';
      l.style.paddingRight = '0';
    }
    Array.from(l.children).forEach((child) => {
      if (child.tagName === 'LI') {
        const li = child as HTMLElement;
        li.setAttribute('dir', listDir);
        li.style.direction = listDir;
        li.style.unicodeBidi = 'isolate';
        li.style.listStylePosition = 'outside';
        if (listDir === 'rtl') {
          li.style.paddingLeft = '0';
          li.style.marginLeft = '0';
          if (!li.style.textAlign || li.style.textAlign === 'left') {
            li.style.textAlign = 'right';
          }
        }
      }
    });
  });

  // Convert any Mammoth page-break markers (<hr>) into authentic MANUAL_PAGE_BREAK_HTML
  doc.body.querySelectorAll('hr').forEach((hr) => {
    const tempDiv = doc.createElement('div');
    tempDiv.innerHTML = MANUAL_PAGE_BREAK_HTML;
    const pb = tempDiv.firstElementChild;
    if (pb && hr.parentNode) {
      hr.parentNode.replaceChild(pb, hr);
    }
  });

  doc.body.querySelectorAll('table').forEach((tbl) => {
    const t = tbl as HTMLElement;
    t.setAttribute('dir', docDefaultDir);
    t.classList.add('word-editor-table');
    t.style.borderCollapse = 'collapse';
    t.style.width = '100%';
    t.style.maxWidth = '100%';
    t.style.margin = '12px 0';
    t.style.boxSizing = 'border-box';
  });

  doc.body.querySelectorAll('td, th').forEach((cell) => {
    const c = cell as HTMLElement;
    if (!c.getAttribute('dir')) {
      const txt = c.textContent || '';
      c.setAttribute('dir', ARABIC_CHAR_REGEX.test(txt) ? 'rtl' : docDefaultDir);
    }
    if (!c.style.border) c.style.border = '1px solid #cbd5e1';
    if (!c.style.padding) c.style.padding = '7px 10px';
    if (!c.style.textAlign) c.style.textAlign = docDefaultDir === 'rtl' ? 'right' : 'left';
    if (cell.tagName.toLowerCase() === 'th' && !c.style.backgroundColor) {
      c.style.backgroundColor = '#f1f5f9';
      c.style.fontWeight = 'bold';
    }
  });

  doc.body.querySelectorAll('img').forEach((img) => {
    img.setAttribute('loading', 'lazy');
    img.setAttribute('decoding', 'async');
    if (!img.style.maxWidth) img.style.maxWidth = '100%';
    if (!img.style.height) img.style.height = 'auto';
    img.style.display = 'block';
    img.style.margin = '8px auto';
    img.style.borderRadius = '4px';
  });

  return normalizeImportedWordHtml(doc.body.innerHTML || rawHtml);
}

function buildFallbackXmlParagraphHtml(
  pEl: Element,
  stylesMap: Map<string, DocxStyleDef>,
  docDefaultDir: 'rtl' | 'ltr',
  relsImages: Map<string, string>,
  asInnerOnly = false
): { html: string; numId?: string; ilvl?: number; isHeading?: boolean } {
  const pPr = getFirstDirectChild(pEl, 'w:pPr');
  const pStyleId = pPr ? getAttr(getFirstDirectChild(pPr, 'w:pStyle'), 'w:val') || undefined : undefined;
  const styleDef = pStyleId ? stylesMap.get(pStyleId) : undefined;
  const outlineEl = pPr ? getFirstDirectChild(pPr, 'w:outlineLvl') : null;
  const outlineLvl = outlineEl ? Number(getAttr(outlineEl, 'w:val')) : styleDef?.outlineLvl;
  const headingLvl = resolveHeadingLevelFromStyle(pStyleId, styleDef?.name, outlineLvl);

  const rawText = cleanArabicDocxText(
    Array.from(pEl.getElementsByTagName('w:t'))
      .map((t) => t.textContent || '')
      .join('')
  );

  const hasBidiEl = pPr ? getFirstDirectChild(pPr, 'w:bidi') : null;
  const bidiVal = hasBidiEl ? getAttr(hasBidiEl, 'w:val') : null;
  const bidi =
    hasBidiEl && bidiVal !== '0' && bidiVal !== 'false'
      ? true
      : hasBidiEl && (bidiVal === '0' || bidiVal === 'false')
      ? false
      : ARABIC_CHAR_REGEX.test(rawText) || (styleDef?.bidi ?? docDefaultDir === 'rtl');

  const dir: 'rtl' | 'ltr' = bidi ? 'rtl' : /[A-Za-z]/.test(rawText) ? 'ltr' : docDefaultDir;
  const jcVal = pPr ? getAttr(getFirstDirectChild(pPr, 'w:jc'), 'w:val') : null;
  const align =
    resolveAlignmentFromJc(jcVal, bidi) ||
    styleDef?.align ||
    (dir === 'rtl' ? 'right' : 'left');

  const indEl = pPr ? getFirstDirectChild(pPr, 'w:ind') : null;
  const marginRightCm = twipsToIndentCm(getAttr(indEl, 'w:right') || (bidi ? getAttr(indEl, 'w:start') : null));
  const marginLeftCm = twipsToIndentCm(getAttr(indEl, 'w:left') || (!bidi ? getAttr(indEl, 'w:start') : null));
  const textIndentCm = twipsToIndentCm(getAttr(indEl, 'w:firstLine'));

  const numPr = pPr ? getFirstDirectChild(pPr, 'w:numPr') : null;
  const numId = numPr ? getAttr(getFirstDirectChild(numPr, 'w:numId'), 'w:val') || undefined : undefined;
  const ilvl = numPr ? Number(getAttr(getFirstDirectChild(numPr, 'w:ilvl'), 'w:val') || 0) : 0;

  let inner = '';
  const runs = Array.from(pEl.childNodes).filter(
    (c) => c.nodeType === 1 && ((c as Element).nodeName === 'w:r' || (c as Element).nodeName === 'w:hyperlink')
  ) as Element[];

  const renderRun = (run: Element) => {
    // Check embedded image inside run drawing/blip
    const blips = Array.from(run.getElementsByTagName('a:blip'));
    for (const blip of blips) {
      const embedId = blip.getAttribute('r:embed') || blip.getAttribute('embed');
      if (embedId && relsImages.has(embedId)) {
        inner += `<img src="${relsImages.get(embedId)}" loading="lazy" decoding="async" style="max-width: 100%; height: auto; border-radius: 4px; margin: 8px auto; display: block;" />`;
      }
    }

    const rPr = getFirstDirectChild(run, 'w:rPr');
    let text = '';
    Array.from(run.childNodes).forEach((ch) => {
      if (ch.nodeType !== 1) return;
      const el = ch as Element;
      if (el.nodeName === 'w:t') text += el.textContent || '';
      else if (el.nodeName === 'w:tab') text += ' ';
      else if (el.nodeName === 'w:br') {
        const brType = (getAttr(el, 'w:type') || '').toLowerCase();
        if (brType === 'page') {
          inner += MANUAL_PAGE_BREAK_HTML;
        } else if (brType !== 'column') {
          text += '\n';
        }
      } else if (el.nodeName === 'w:lastRenderedPageBreak') {
        inner += MANUAL_PAGE_BREAK_HTML;
      }
    });
    text = cleanArabicDocxText(text);
    if (!text) return;

    const styles: string[] = [];
    let isBold = false;
    let isItalic = false;
    let isUnderline = false;
    let isStrike = false;

    if (rPr) {
      const bEl = getFirstDirectChild(rPr, 'w:b');
      isBold = !!bEl && getAttr(bEl, 'w:val') !== '0' && getAttr(bEl, 'w:val') !== 'false';
      const iEl = getFirstDirectChild(rPr, 'w:i');
      isItalic = !!iEl && getAttr(iEl, 'w:val') !== '0' && getAttr(iEl, 'w:val') !== 'false';
      const uEl = getFirstDirectChild(rPr, 'w:u');
      isUnderline = !!uEl && getAttr(uEl, 'w:val') !== 'none';
      const sEl = getFirstDirectChild(rPr, 'w:strike');
      isStrike = !!sEl && getAttr(sEl, 'w:val') !== '0' && getAttr(sEl, 'w:val') !== 'false';

      const colorVal = getAttr(getFirstDirectChild(rPr, 'w:color'), 'w:val');
      if (colorVal && /^[0-9A-Fa-f]{6}$/.test(colorVal) && colorVal.toLowerCase() !== 'auto' && colorVal.toLowerCase() !== 'ffffff') {
        styles.push(`color: #${colorVal}`);
      }
      const szVal = getAttr(getFirstDirectChild(rPr, 'w:szCs'), 'w:val') || getAttr(getFirstDirectChild(rPr, 'w:sz'), 'w:val');
      if (szVal && !Number.isNaN(Number(szVal))) {
        const pt = Math.max(8, Math.min(48, Math.round(Number(szVal) / 2)));
        styles.push(`font-size: ${pt}pt`);
      }
      const rFonts = getFirstDirectChild(rPr, 'w:rFonts');
      const fontRaw = getAttr(rFonts, 'w:cs') || getAttr(rFonts, 'w:ascii') || getAttr(rFonts, 'w:hAnsi');
      const mappedFont = mapDocxFontName(fontRaw);
      if (mappedFont) {
        styles.push(`font-family: '${mappedFont}'`);
      }
      const shdFill = getAttr(getFirstDirectChild(rPr, 'w:shd'), 'w:fill');
      if (shdFill && /^[0-9A-Fa-f]{6}$/.test(shdFill) && shdFill.toLowerCase() !== 'auto' && shdFill.toLowerCase() !== 'ffffff') {
        styles.push(`background-color: #${shdFill}`);
      }
    }

    let formatted = escapeHtml(text).replace(/\n/g, '<br/>');
    if (styles.length > 0) formatted = `<span style="${styles.join('; ')}">${formatted}</span>`;
    if (isBold) formatted = `<strong>${formatted}</strong>`;
    if (isItalic) formatted = `<em>${formatted}</em>`;
    if (isUnderline) formatted = `<u>${formatted}</u>`;
    if (isStrike) formatted = `<s>${formatted}</s>`;
    inner += formatted;
  };

  for (const node of runs) {
    if (node.nodeName === 'w:hyperlink') {
      getDirectChildrenByName(node, 'w:r').forEach(renderRun);
    } else {
      renderRun(node);
    }
  }

  // Also check top-level paragraph drawings or images
  const pBlips = Array.from(pEl.getElementsByTagName('a:blip'));
  for (const blip of pBlips) {
    const embedId = blip.getAttribute('r:embed') || blip.getAttribute('embed');
    if (embedId && relsImages.has(embedId) && !inner.includes(relsImages.get(embedId)!)) {
      inner += `<img src="${relsImages.get(embedId)}" loading="lazy" decoding="async" style="max-width: 100%; height: auto; border-radius: 4px; margin: 8px auto; display: block;" />`;
    }
  }

  // Capture any embedded textboxes inside this paragraph if body runs were minimal
  const txbxParagraphs = Array.from(pEl.getElementsByTagName('w:txbxContent')).flatMap((tb) =>
    getDirectChildrenByName(tb, 'w:p')
  );
  if (txbxParagraphs.length > 0 && !inner.trim()) {
    const subChunks = txbxParagraphs.map(
      (subP) => buildFallbackXmlParagraphHtml(subP, stylesMap, docDefaultDir, relsImages, false).html
    );
    return { html: subChunks.join('') };
  }

  if (asInnerOnly) {
    return { html: inner || '<br/>', numId, ilvl };
  }

  const pStyles: string[] = [`text-align: ${align}`];
  if (marginRightCm && dir === 'rtl') pStyles.push(`margin-right: ${marginRightCm}cm`);
  if (marginLeftCm && dir === 'ltr') pStyles.push(`margin-left: ${marginLeftCm}cm`);
  if (textIndentCm) pStyles.push(`text-indent: ${textIndentCm}cm`);

  const tag = headingLvl ? `h${Math.min(3, headingLvl)}` : numId ? 'li' : 'p';
  const hasPageBreakBefore = pEl.getElementsByTagName('w:pageBreakBefore').length > 0;
  const breakPrefix = hasPageBreakBefore ? MANUAL_PAGE_BREAK_HTML : '';
  const bodyContent = inner.trim() ? inner : '<br/>';
  return {
    html: `${breakPrefix}<${tag} dir="${dir}" style="${pStyles.join('; ')}">${bodyContent}</${tag}>`,
    numId,
    ilvl,
    isHeading: !!headingLvl,
  };
}

async function decompressZipCommentDocState(comment: string | undefined | null): Promise<Partial<WordDocumentState> | null> {
  if (!comment) return null;
  try {
    const trimmed = comment.trim();
    if (trimmed.startsWith('OFFICE_PRO_DOC_STATE_GZ:')) {
      const b64 = trimmed.slice('OFFICE_PRO_DOC_STATE_GZ:'.length).trim();
      const bin = atob(b64);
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
        return JSON.parse(new TextDecoder('utf-8').decode(merged));
      }
    } else if (trimmed.startsWith('OFFICE_PRO_DOC_STATE:')) {
      const b64 = trimmed.slice('OFFICE_PRO_DOC_STATE:'.length).trim();
      return JSON.parse(decodeURIComponent(escape(atob(b64))));
    }
  } catch (err) {
    console.warn('DOCX comment state decode notice:', err);
  }
  return null;
}

/**
 * Unified, high-fidelity DOCX/OOXML importer preserving layout geometry, margins, RTL/LTR direction,
 * font families & sizes, line spacing, alignments, indentation, headings, lists, tables, headers/footers,
 * embedded images, and clean Arabic punctuation/diacritics.
 */
export async function extractRichDocxImport(
  arrayBuffer: ArrayBuffer,
  rawName?: string
): Promise<RichDocxImportResult> {
  const title = cleanDocxTitle(rawName);
  const restoredState: Partial<WordDocumentState> = {};

  let zip: JSZip | null = null;
  let docXmlDoc: Document | null = null;
  const stylesMap = new Map<string, DocxStyleDef>();
  const xmlParas: DocxParagraphXmlMeta[] = [];

  let docDefaultFontFamily: string | undefined;
  let docDefaultFontSizePt: number | undefined;
  let docDefaultLineSpacing: number | undefined;
  let docDefaultBidi = true;
  let rtlCount = 0;
  let ltrCount = 0;

  try {
    zip = await new JSZip().loadAsync(arrayBuffer);
    const embeddedCommentState = await decompressZipCommentDocState((zip as any).comment);
    if (embeddedCommentState) {
      if (embeddedCommentState.contentHtml && embeddedCommentState.contentHtml.trim()) {
        return {
          title: embeddedCommentState.title || title,
          html: normalizeImportedWordHtml(embeddedCommentState.contentHtml),
          restoredState: embeddedCommentState,
        };
      }
      Object.assign(restoredState, embeddedCommentState);
    }
    const parser = new DOMParser();

    // 1. Parse word/styles.xml for docDefaults, Normal font/size/lineSpacing, and named styles
    const stylesXml = await zip.file('word/styles.xml')?.async('text');
    if (stylesXml) {
      const stylesDoc = parser.parseFromString(stylesXml, 'text/xml');
      const docDefaults = stylesDoc.getElementsByTagName('w:docDefaults')[0];
      if (docDefaults) {
        const defRPr = docDefaults.getElementsByTagName('w:rPr')[0];
        const defRFonts = defRPr?.getElementsByTagName('w:rFonts')[0];
        docDefaultFontFamily = mapDocxFontName(
          getAttr(defRFonts, 'w:cs') || getAttr(defRFonts, 'w:ascii') || getAttr(defRFonts, 'w:hAnsi')
        );
        const defSz =
          getAttr(defRPr?.getElementsByTagName('w:szCs')[0], 'w:val') ||
          getAttr(defRPr?.getElementsByTagName('w:sz')[0], 'w:val');
        if (defSz && !Number.isNaN(Number(defSz))) {
          docDefaultFontSizePt = Math.max(8, Math.min(36, Math.round(Number(defSz) / 2)));
        }

        const defPPr = docDefaults.getElementsByTagName('w:pPr')[0];
        const spacingEl = defPPr?.getElementsByTagName('w:spacing')[0];
        const lineVal = Number(getAttr(spacingEl, 'w:line') || 0);
        const lineRule = getAttr(spacingEl, 'w:lineRule') || 'auto';
        if (lineVal > 0 && lineRule === 'auto') {
          docDefaultLineSpacing = Math.max(1.0, Math.min(2.5, Math.round((lineVal / 240) * 100) / 100));
        }
      }

      Array.from(stylesDoc.getElementsByTagName('w:style')).forEach((st) => {
        const id = getAttr(st, 'w:styleId');
        if (!id) return;
        const name = getAttr(getFirstDirectChild(st, 'w:name'), 'w:val') || undefined;
        const basedOn = getAttr(getFirstDirectChild(st, 'w:basedOn'), 'w:val') || undefined;
        const pPr = getFirstDirectChild(st, 'w:pPr');
        const rPr = getFirstDirectChild(st, 'w:rPr');
        const bidiNode = pPr ? getFirstDirectChild(pPr, 'w:bidi') : null;
        const bidi = bidiNode ? getAttr(bidiNode, 'w:val') !== '0' : undefined;
        const jcVal = pPr ? getAttr(getFirstDirectChild(pPr, 'w:jc'), 'w:val') : null;
        const align = resolveAlignmentFromJc(jcVal, bidi ?? true);
        const outlineVal = pPr ? getAttr(getFirstDirectChild(pPr, 'w:outlineLvl'), 'w:val') : null;
        const outlineLvl = outlineVal !== null && outlineVal !== undefined ? Number(outlineVal) : undefined;

        const rFonts = rPr ? getFirstDirectChild(rPr, 'w:rFonts') : null;
        const fontFamily = mapDocxFontName(
          getAttr(rFonts, 'w:cs') || getAttr(rFonts, 'w:ascii') || getAttr(rFonts, 'w:hAnsi')
        );
        const szVal =
          getAttr(rPr ? getFirstDirectChild(rPr, 'w:szCs') : null, 'w:val') ||
          getAttr(rPr ? getFirstDirectChild(rPr, 'w:sz') : null, 'w:val');
        const fontSizePt = szVal && !Number.isNaN(Number(szVal)) ? Math.round(Number(szVal) / 2) : undefined;
        const colorVal = getAttr(rPr ? getFirstDirectChild(rPr, 'w:color') : null, 'w:val');
        const color =
          colorVal && /^[0-9A-Fa-f]{6}$/.test(colorVal) && colorVal.toLowerCase() !== 'auto'
            ? `#${colorVal}`
            : undefined;
        const spEl = pPr ? getFirstDirectChild(pPr, 'w:spacing') : null;
        const spLine = Number(getAttr(spEl, 'w:line') || 0);
        const lineSpacing = spLine > 0 && (getAttr(spEl, 'w:lineRule') || 'auto') === 'auto'
          ? Math.max(1.0, Math.min(2.5, Math.round((spLine / 240) * 100) / 100))
          : undefined;

        stylesMap.set(id, { name, basedOn, align, bidi, fontFamily, fontSizePt, color, outlineLvl, lineSpacing });

        if (id.toLowerCase() === 'normal' || name?.toLowerCase() === 'normal') {
          if (fontFamily) docDefaultFontFamily = fontFamily;
          if (fontSizePt) docDefaultFontSizePt = Math.max(8, Math.min(36, fontSizePt));
          if (lineSpacing) docDefaultLineSpacing = lineSpacing;
          if (typeof bidi === 'boolean') docDefaultBidi = bidi;
        }
      });
    }

    // 2. Parse word/document.xml for sectPr geometry & paragraph metadata
    const docXmlText = await zip.file('word/document.xml')?.async('text');
    if (docXmlText) {
      docXmlDoc = parser.parseFromString(docXmlText, 'text/xml');
      const sectPrList = Array.from(docXmlDoc.getElementsByTagName('w:sectPr'));
      const primarySect = sectPrList[sectPrList.length - 1] || null;
      if (primarySect) {
        const pgSz = getFirstDirectChild(primarySect, 'w:pgSz');
        const { paperSize, orientation } = detectDocxPaperSize(
          getAttr(pgSz, 'w:w'),
          getAttr(pgSz, 'w:h'),
          getAttr(pgSz, 'w:orient')
        );
        restoredState.paperSize = paperSize;
        restoredState.orientation = orientation;

        const pgMar = getFirstDirectChild(primarySect, 'w:pgMar');
        if (pgMar) {
          const top = twipsToCm(getAttr(pgMar, 'w:top'));
          const bottom = twipsToCm(getAttr(pgMar, 'w:bottom'));
          const left = twipsToCm(getAttr(pgMar, 'w:left'));
          const right = twipsToCm(getAttr(pgMar, 'w:right'));
          if (top !== undefined && bottom !== undefined && left !== undefined && right !== undefined) {
            restoredState.margins = 'custom';
            restoredState.customMargins = { top, bottom, left, right };
          }
        }
        if (getFirstDirectChild(primarySect, 'w:bidi')) {
          docDefaultBidi = true;
        }
      }

      // Collect <w:p> metadata in document order
      const allParas = Array.from(docXmlDoc.getElementsByTagName('w:p'));
      const fontSizeFreq = new Map<number, number>();
      const fontFamilyFreq = new Map<string, number>();

      for (const pEl of allParas) {
        const rawText = cleanArabicDocxText(
          Array.from(pEl.getElementsByTagName('w:t'))
            .map((t) => t.textContent || '')
            .join('')
        );
        const normText = normalizeTextForMatch(rawText);
        const pPr = getFirstDirectChild(pEl, 'w:pPr');
        const styleId = pPr ? getAttr(getFirstDirectChild(pPr, 'w:pStyle'), 'w:val') || undefined : undefined;
        const styleDef = styleId ? stylesMap.get(styleId) : undefined;

        const bidiEl = pPr ? getFirstDirectChild(pPr, 'w:bidi') : null;
        const bidiVal = bidiEl ? getAttr(bidiEl, 'w:val') : null;
        const hasAr = ARABIC_CHAR_REGEX.test(rawText);
        const hasLat = /[A-Za-z]/.test(rawText);
        const bidi =
          bidiEl && bidiVal !== '0' && bidiVal !== 'false'
            ? true
            : bidiEl && (bidiVal === '0' || bidiVal === 'false')
            ? false
            : hasAr
            ? true
            : hasLat
            ? false
            : (styleDef?.bidi ?? docDefaultBidi);

        if (normText) {
          if (hasAr || bidi) rtlCount++;
          else if (hasLat) ltrCount++;
        }

        const dir: 'rtl' | 'ltr' = bidi ? 'rtl' : 'ltr';
        const jcVal = pPr ? getAttr(getFirstDirectChild(pPr, 'w:jc'), 'w:val') : null;
        const align =
          resolveAlignmentFromJc(jcVal, bidi) ||
          styleDef?.align ||
          (dir === 'rtl' ? 'right' : 'left');

        const indEl = pPr ? getFirstDirectChild(pPr, 'w:ind') : null;
        const marginRightCm = twipsToIndentCm(getAttr(indEl, 'w:right') || (bidi ? getAttr(indEl, 'w:start') : null));
        const marginLeftCm = twipsToIndentCm(getAttr(indEl, 'w:left') || (!bidi ? getAttr(indEl, 'w:start') : null));
        const textIndentCm = twipsToIndentCm(getAttr(indEl, 'w:firstLine'));

        const shdFill = pPr ? getAttr(getFirstDirectChild(pPr, 'w:shd'), 'w:fill') : null;
        const bgColor =
          shdFill && /^[0-9A-Fa-f]{6}$/.test(shdFill) && shdFill.toLowerCase() !== 'auto' && shdFill.toLowerCase() !== 'ffffff'
            ? `#${shdFill}`
            : undefined;

        // Inspect runs for dominant font size, font family & color
        const runs = getDirectChildrenByName(pEl, 'w:r');
        const pSizeCounts = new Map<number, number>();
        const pFontCounts = new Map<string, number>();
        const pColorCounts = new Map<string, number>();

        for (const r of runs) {
          const rLen = Array.from(r.getElementsByTagName('w:t')).reduce((acc, t) => acc + (t.textContent?.length || 0), 0) || 1;
          const rPr = getFirstDirectChild(r, 'w:rPr');
          if (!rPr) continue;
          const szVal =
            getAttr(getFirstDirectChild(rPr, 'w:szCs'), 'w:val') ||
            getAttr(getFirstDirectChild(rPr, 'w:sz'), 'w:val');
          if (szVal && !Number.isNaN(Number(szVal))) {
            const pt = Math.max(8, Math.min(48, Math.round(Number(szVal) / 2)));
            pSizeCounts.set(pt, (pSizeCounts.get(pt) || 0) + rLen);
            fontSizeFreq.set(pt, (fontSizeFreq.get(pt) || 0) + rLen);
          }
          const rFonts = getFirstDirectChild(rPr, 'w:rFonts');
          const fName = mapDocxFontName(getAttr(rFonts, 'w:cs') || getAttr(rFonts, 'w:ascii') || getAttr(rFonts, 'w:hAnsi'));
          if (fName) {
            pFontCounts.set(fName, (pFontCounts.get(fName) || 0) + rLen);
            fontFamilyFreq.set(fName, (fontFamilyFreq.get(fName) || 0) + rLen);
          }
          const colVal = getAttr(getFirstDirectChild(rPr, 'w:color'), 'w:val');
          if (colVal && /^[0-9A-Fa-f]{6}$/.test(colVal) && colVal.toLowerCase() !== 'auto' && colVal.toLowerCase() !== 'ffffff') {
            const hex = `#${colVal}`;
            pColorCounts.set(hex, (pColorCounts.get(hex) || 0) + rLen);
          }
        }

        const pickTop = <T>(m: Map<T, number>): T | undefined => {
          let best: T | undefined;
          let bestVal = 0;
          m.forEach((v, k) => {
            if (v > bestVal) {
              bestVal = v;
              best = k;
            }
          });
          return best;
        };

        const outlineVal = pPr ? getAttr(getFirstDirectChild(pPr, 'w:outlineLvl'), 'w:val') : null;
        const headingLevel = resolveHeadingLevelFromStyle(
          styleId,
          styleDef?.name,
          outlineVal !== null && outlineVal !== undefined ? Number(outlineVal) : styleDef?.outlineLvl
        );

        let inTable = false;
        let cur: Node | null = pEl.parentNode;
        while (cur) {
          if ((cur as Element).nodeName === 'w:tc') {
            inTable = true;
            break;
          }
          cur = cur.parentNode;
        }

        xmlParas.push({
          normText,
          rawText,
          dir,
          align,
          marginRightCm,
          marginLeftCm,
          textIndentCm,
          dominantFontSizePt: pickTop(pSizeCounts) ?? styleDef?.fontSizePt,
          dominantFontFamily: pickTop(pFontCounts) ?? styleDef?.fontFamily,
          dominantColor: pickTop(pColorCounts) ?? styleDef?.color,
          bgColor,
          headingLevel,
          inTable,
        });
      }

      // Compute document-level dominant fontSize & fontFamily if styles didn't lock them
      let bestDocFontSize = docDefaultFontSizePt;
      let maxSzWeight = 0;
      fontSizeFreq.forEach((w, sz) => {
        if (sz <= 20 && w > maxSzWeight) {
          maxSzWeight = w;
          bestDocFontSize = sz;
        }
      });

      let bestDocFont = docDefaultFontFamily;
      let maxFontWeight = 0;
      fontFamilyFreq.forEach((w, fn) => {
        if (w > maxFontWeight) {
          maxFontWeight = w;
          bestDocFont = fn;
        }
      });

      const overallDir: 'rtl' | 'ltr' = rtlCount >= ltrCount ? 'rtl' : 'ltr';
      restoredState.direction = overallDir;
      restoredState.textAlign = overallDir === 'rtl' ? 'right' : 'left';
      if (bestDocFont) restoredState.fontFamily = bestDocFont;
      if (bestDocFontSize) restoredState.fontSize = Math.max(10, Math.min(20, bestDocFontSize));
      if (docDefaultLineSpacing) restoredState.lineSpacing = docDefaultLineSpacing;
    }

    // 3. Headers & Footers
    const headerText = await parseHeaderOrFooterText(zip, 'header');
    const footerText = await parseHeaderOrFooterText(zip, 'footer');
    if (headerText) {
      restoredState.headerText = headerText;
      restoredState.showHeader = true;
    }
    if (footerText) {
      restoredState.footerText = footerText;
      restoredState.showFooter = true;
    }
  } catch (metaErr) {
    console.warn('DOCX metadata inspection notice:', metaErr);
  }

  const docDir: 'rtl' | 'ltr' = restoredState.direction || 'rtl';

  // 4. Primary Conversion Engine: Mammoth with full English + Arabic styleMap + image embed
  try {
    const mammothOptions: any = {
      includeDefaultStyleMap: true,
      styleMap: [
        "p[style-name='Title'] => h1:fresh",
        "p[style-name='Subtitle'] => h2:fresh",
        "p[style-name='Heading 1'] => h1:fresh",
        "p[style-name='Heading 2'] => h2:fresh",
        "p[style-name='Heading 3'] => h3:fresh",
        "p[style-name='Heading 4'] => h4:fresh",
        "p[style-name='عنوان 1'] => h1:fresh",
        "p[style-name='عنوان 2'] => h2:fresh",
        "p[style-name='عنوان 3'] => h3:fresh",
        "p[style-name='العنوان'] => h1:fresh",
        "p[style-name='Quote'] => blockquote:fresh",
        "p[style-name='Intense Quote'] => blockquote:fresh",
        "u => u",
        "strike => s",
      ],
    };
    if ((mammoth as any).images?.imgElement) {
      mammothOptions.convertImage = (mammoth as any).images.imgElement((image: any) =>
        image.read('base64').then((imageBuffer: string) => ({
          src: `data:${image.contentType || 'image/png'};base64,${imageBuffer}`,
          style: 'max-width: 100%; height: auto; border-radius: 4px; margin: 8px auto; display: block;',
        }))
      );
    }

    const mammothResult = await mammoth.convertToHtml({ arrayBuffer }, mammothOptions);
    if (mammothResult?.value && mammothResult.value.trim().length > 0) {
      const enrichedHtml = enrichHtmlFromXmlMeta(
        mammothResult.value,
        xmlParas,
        docDir,
        restoredState.fontSize
      );
      return { title, html: enrichedHtml, restoredState };
    }
  } catch (mErr) {
    console.warn('Mammoth DOCX parse notice, using direct XML structural fallback:', mErr);
  }

  // 5. High-Precision Direct OOXML Fallback (handles textboxes, lists, gridSpan tables, embedded images)
  if (zip && docXmlDoc) {
    try {
      const body = docXmlDoc.getElementsByTagName('w:body')[0];
      if (body) {
        const relsImages = await extractRelsImageMap(zip);
        const numberingFormats = await parseNumberingFormats(zip);
        const htmlChunks: string[] = [];

        let activeListTag: 'ul' | 'ol' | null = null;
        let activeListNumId: string | undefined;
        const closeOpenList = () => {
          if (activeListTag) {
            htmlChunks.push(`</${activeListTag}>`);
            activeListTag = null;
            activeListNumId = undefined;
          }
        };

        // Flatten structured document tags (<w:sdt>) and container wrappers into direct block children
        const flattenBodyNodes = (nodes: Element[]): Element[] => {
          const res: Element[] = [];
          for (const n of nodes) {
            if (n.nodeName === 'w:sdt') {
              const sdtContent = getFirstDirectChild(n, 'w:sdtContent');
              if (sdtContent) {
                const subNodes = Array.from(sdtContent.childNodes).filter((c) => c.nodeType === 1) as Element[];
                res.push(...flattenBodyNodes(subNodes));
              }
            } else {
              res.push(n);
            }
          }
          return res;
        };

        const children = flattenBodyNodes(Array.from(body.childNodes).filter((c) => c.nodeType === 1) as Element[]);
        for (const rawNode of children) {
          const node = rawNode;

          if (node.nodeName === 'w:p') {
            const pRes = buildFallbackXmlParagraphHtml(node, stylesMap, docDir, relsImages, false);
            if (pRes.numId && !pRes.isHeading) {
              const isOrdered = numberingFormats.get(pRes.numId) ?? true;
              const neededTag: 'ol' | 'ul' = isOrdered ? 'ol' : 'ul';
              if (activeListTag !== neededTag || activeListNumId !== pRes.numId) {
                closeOpenList();
                activeListTag = neededTag;
                activeListNumId = pRes.numId;
                htmlChunks.push(`<${neededTag} dir="${docDir}">`);
              }
              htmlChunks.push(pRes.html);
            } else {
              closeOpenList();
              htmlChunks.push(pRes.html);
            }
          } else if (node.nodeName === 'w:tbl') {
            closeOpenList();
            const rows = getDirectChildrenByName(node, 'w:tr');
            let tblHtml = `<table dir="${docDir}" style="border-collapse: collapse; width: 100%; margin: 10px 0;"><tbody>`;
            for (const row of rows) {
              tblHtml += '<tr>';
              const cells = getDirectChildrenByName(row, 'w:tc');
              for (const cell of cells) {
                const tcPr = getFirstDirectChild(cell, 'w:tcPr');
                const gridSpan = Number(getAttr(tcPr ? getFirstDirectChild(tcPr, 'w:gridSpan') : null, 'w:val') || 1);
                const shdFill = getAttr(tcPr ? getFirstDirectChild(tcPr, 'w:shd') : null, 'w:fill');
                const cellStyles: string[] = ['border: 1px solid #cbd5e1', 'padding: 7px 10px', 'vertical-align: top'];
                if (shdFill && /^[0-9A-Fa-f]{6}$/.test(shdFill) && shdFill.toLowerCase() !== 'auto') {
                  cellStyles.push(`background-color: #${shdFill}`);
                }
                const cellParas = getDirectChildrenByName(cell, 'w:p');
                const cellInner = cellParas
                  .map((cp) => buildFallbackXmlParagraphHtml(cp, stylesMap, docDir, relsImages, true).html)
                  .filter(Boolean)
                  .join('<br/>');
                const spanAttr = gridSpan > 1 ? ` colspan="${gridSpan}"` : '';
                tblHtml += `<td${spanAttr} style="${cellStyles.join('; ')}">${cellInner || '<br/>'}</td>`;
              }
              tblHtml += '</tr>';
            }
            tblHtml += '</tbody></table>';
            htmlChunks.push(tblHtml);
          }
        }
        closeOpenList();

        if (htmlChunks.length > 0) {
          return {
            title,
            html: normalizeImportedWordHtml(htmlChunks.join('')),
            restoredState,
          };
        }
      }
    } catch (xmlErr) {
      console.warn('DOCX XML fallback notice:', xmlErr);
    }
  }

  return {
    title,
    html: '<p dir="rtl"><br></p>',
    restoredState,
  };
}
