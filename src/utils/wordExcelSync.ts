import { CellData, ExcelSheet, ExcelState, WordDocumentState } from '../types';
import { fetchAllCloudDocuments } from '../firebase';
import {
  colIndexToLetter,
  evaluateFormula,
  formatFormulaResultSmart,
  getExcelFormattedCellValue,
  parseCellAddress,
  parseStrictCellNumber,
} from './excelCalculations';

export interface LinkedDocumentSummaryItem {
  id: string;
  source: 'active-word' | 'active-excel' | 'local' | 'cloud';
  mode: 'word' | 'excel';
  title: string;
  updatedAt?: string;
  goal: string;
  items: string[];
  metricsSummary: string;
  sheetsCount?: number;
}

export interface BuildWordSummaryOptions {
  scopeLabel?: string;
  includeExcelDetailTable?: boolean;
  activeExcel?: { title: string; sheets: ExcelSheet[]; activeSheetId?: string };
  syncTimestamp?: string;
}

function escapeHtml(text: string): string {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function cleanTextSnippet(raw: string, maxLen = 150): string {
  const cleaned = String(raw || '')
    .replace(/\u00a0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (cleaned.length <= maxLen) return cleaned;
  return `${cleaned.slice(0, maxLen - 1).trim()}…`;
}

function isBoilerplateLine(text: string): boolean {
  const t = text.trim();
  if (!t || t.length < 4) return true;
  const boilerplatePatterns = [
    /^بسم الله الرحمن الرحيم$/i,
    /^فضيلة\s+القاضي/i,
    /^السلام عليكم/i,
    /^أما بعد/i,
    /^ودمتم\s+سنداً/i,
    /^التاريخ\s*[:：]?$/i,
    /^الرقم\s*[:：]?$/i,
  ];
  return boilerplatePatterns.some((rx) => rx.test(t));
}

function stripSyncBlocksFromHtml(html: string): string {
  if (!html) return '';
  try {
    if (typeof DOMParser !== 'undefined') {
      const parser = new DOMParser();
      const doc = parser.parseFromString(`<div>${html}</div>`, 'text/html');
      const root = doc.body.firstElementChild as HTMLElement | null;
      if (root) {
        root.querySelectorAll('[data-word-excel-sync-summary="true"]').forEach((el) => el.remove());
        return root.innerHTML;
      }
    }
  } catch {
    // Fallback regex strip below
  }
  return html.replace(/<div[^>]*data-word-excel-sync-summary="true"[^>]*>[\s\S]*?<\/div>/gi, '');
}

export function extractWordDocumentSummary(
  title: string,
  contentHtml: string,
  meta?: { id?: string; source?: LinkedDocumentSummaryItem['source']; updatedAt?: string }
): LinkedDocumentSummaryItem {
  const cleanTitle = (title || 'مستند وورد').trim();
  const bodyHtml = stripSyncBlocksFromHtml(contentHtml || '');

  let plainText = '';
  const headings: string[] = [];
  const candidateItems: string[] = [];
  const paragraphs: string[] = [];

  try {
    if (typeof DOMParser !== 'undefined') {
      const parser = new DOMParser();
      const parsed = parser.parseFromString(`<div>${bodyHtml}</div>`, 'text/html');
      const root = parsed.body.firstElementChild as HTMLElement | null;
      if (root) {
        plainText = (root.textContent || '').replace(/\s+/g, ' ').trim();

        root.querySelectorAll('h1, h2, h3, h4').forEach((h) => {
          const txt = cleanTextSnippet(h.textContent || '', 130);
          if (!isBoilerplateLine(txt)) headings.push(txt);
        });

        root.querySelectorAll('li').forEach((li) => {
          const txt = cleanTextSnippet(li.textContent || '', 140);
          if (!isBoilerplateLine(txt) && !candidateItems.includes(txt)) {
            candidateItems.push(txt);
          }
        });

        root.querySelectorAll('p').forEach((p) => {
          const txt = cleanTextSnippet(p.textContent || '', 150);
          if (!isBoilerplateLine(txt)) {
            paragraphs.push(txt);
            if (/^(أولاً|ثانياً|ثالثاً|رابعاً|خامساً|سادساً|\d+\s*[-.)]|[-•])/.test(txt)) {
              if (!candidateItems.includes(txt)) candidateItems.push(txt);
            }
          }
        });

        // Also capture concise table rows inside Word document if present
        root.querySelectorAll('table tr').forEach((tr, rowIdx) => {
          if (rowIdx === 0) return;
          const cells = Array.from(tr.querySelectorAll('td, th'))
            .map((td) => cleanTextSnippet(td.textContent || '', 55))
            .filter(Boolean);
          if (cells.length >= 2) {
            const rowTxt = cleanTextSnippet(cells.slice(0, 3).join(' — '), 130);
            if (!isBoilerplateLine(rowTxt) && !candidateItems.includes(rowTxt)) {
              candidateItems.push(rowTxt);
            }
          }
        });
      }
    }
  } catch {
    plainText = bodyHtml.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
  }

  if (!plainText && bodyHtml) {
    plainText = bodyHtml.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
  }

  // Determine Objective / Goal (الهدف)
  let goal = '';
  const explicitGoalMatch = plainText.match(/(?:الهدف|الغرض|الموضوع|بشأن)\s*[:：\-]?\s*([^.\n]{8,140})/i);
  if (explicitGoalMatch && explicitGoalMatch[1]) {
    goal = cleanTextSnippet(explicitGoalMatch[1], 140);
  } else if (headings.length > 0 && paragraphs.length > 0) {
    goal = cleanTextSnippet(`${headings[0]} — ${paragraphs[0]}`, 145);
  } else if (paragraphs.length > 0) {
    goal = cleanTextSnippet(paragraphs[0], 145);
  } else if (headings.length > 0) {
    goal = headings[0];
  } else {
    goal = 'مستند تحرير نصوص وتوثيق إداري/قانوني';
  }

  // Merge headings + bullet/numbered items into concise key items list
  const mergedItems: string[] = [];
  for (const h of headings) {
    if (mergedItems.length >= 6) break;
    if (!mergedItems.includes(h)) mergedItems.push(h);
  }
  for (const item of candidateItems) {
    if (mergedItems.length >= 6) break;
    if (!mergedItems.includes(item)) mergedItems.push(item);
  }
  if (mergedItems.length === 0) {
    for (const p of paragraphs.slice(0, 4)) {
      if (!mergedItems.includes(p)) mergedItems.push(p);
    }
  }

  const wordCount = plainText ? plainText.split(/\s+/).filter(Boolean).length : 0;
  const metricsSummary = `${wordCount.toLocaleString('en-US')} كلمة | ${mergedItems.length} بنود رئيسية`;

  return {
    id: meta?.id || `word_${cleanTitle}`,
    source: meta?.source || 'active-word',
    mode: 'word',
    title: cleanTitle,
    updatedAt: meta?.updatedAt,
    goal,
    items: mergedItems,
    metricsSummary,
  };
}

export function extractExcelWorkbookSummary(
  title: string,
  sheets: ExcelSheet[],
  meta?: { id?: string; source?: LinkedDocumentSummaryItem['source']; updatedAt?: string }
): LinkedDocumentSummaryItem {
  const cleanTitle = (title || 'مصنف_إكسل.xlsx').trim();
  const validSheets = Array.isArray(sheets) ? sheets : [];
  const allItems: string[] = [];
  const sheetNames: string[] = [];
  let totalDataRows = 0;
  let grandNumericTotal = 0;
  const headerLabels = new Set<string>();

  validSheets.forEach((sheet) => {
    if (!sheet || !sheet.data) return;
    sheetNames.push(sheet.name || 'ورقة');

    let maxRow = 0;
    let maxCol = 0;
    Object.keys(sheet.data).forEach((addr) => {
      const p = parseCellAddress(addr);
      if (p) {
        const cell = sheet.data[addr];
        if (cell && (cell.value || cell.formula)) {
          if (p.row > maxRow) maxRow = p.row;
          if (p.colIndex + 1 > maxCol) maxCol = p.colIndex + 1;
        }
      }
    });

    if (maxRow === 0 || maxCol === 0) return;

    // Row 1 headers
    for (let c = 0; c < Math.min(maxCol, 8); c++) {
      const hCell = sheet.data[`${colIndexToLetter(c)}1`];
      const hText = getExcelFormattedCellValue(hCell, sheet.data).trim();
      if (hText && hText.length > 1 && hText !== 'م') {
        headerLabels.add(hText);
      }
    }

    for (let r = 2; r <= Math.min(maxRow, 100); r++) {
      const rowValues: string[] = [];
      let rowHasFormula = false;
      let rowNumericSum = 0;

      for (let c = 0; c < Math.min(maxCol, 8); c++) {
        const addr = `${colIndexToLetter(c)}${r}`;
        const cell = sheet.data[addr];
        if (!cell) continue;
        if (cell.formula && /^=\s*(SUM|AVERAGE|AVG|MAX|MIN)\b/i.test(cell.formula.trim())) {
          rowHasFormula = true;
        }
        const formatted = getExcelFormattedCellValue(cell, sheet.data).trim();
        if (formatted) {
          // Skip bare serial index column A (e.g. 1, 2, 3) when building label unless it's summary symbol ∑
          if (c === 0 && /^\d+$/.test(formatted)) continue;
          rowValues.push(formatted);
          if (!rowHasFormula) {
            const rawCalc = cell.formula ? evaluateFormula(cell.formula, sheet.data) : cell.value;
            const n = parseStrictCellNumber(rawCalc);
            if (n !== null && c > 0) rowNumericSum += n;
          }
        }
      }

      if (rowValues.length === 0) continue;
      if (!rowHasFormula) {
        totalDataRows++;
        grandNumericTotal += rowNumericSum;
      }

      const line = cleanTextSnippet(rowValues.slice(0, 4).join(' | '), 140);
      if (rowHasFormula || rowValues[0] === '∑' || /إجمالي|المجموع/.test(line)) {
        // Put totals prominently if room allows
        allItems.push(`الإجمالي (${sheet.name}): ${line}`);
      } else if (allItems.length < 7) {
        allItems.push(line);
      }
    }
  });

  const headersArr = Array.from(headerLabels).slice(0, 4);
  const goalParts: string[] = [];
  if (sheetNames.length > 0) {
    goalParts.push(`بيانات وأوراق العمل: ${sheetNames.join('، ')}`);
  }
  if (headersArr.length > 0) {
    goalParts.push(`المحاور: ${headersArr.join(' • ')}`);
  }
  const goal = cleanTextSnippet(
    goalParts.join(' — ') || 'جدول بيانات وحسابات مالية وتنظيمية',
    150
  );

  const metricsParts = [`${validSheets.length} أوراق عمل`, `${totalDataRows} صفوف بيانات`];
  if (grandNumericTotal > 0) {
    metricsParts.push(`إجمالي القيم: ${grandNumericTotal.toLocaleString('en-US', { maximumFractionDigits: 2 })}`);
  }

  return {
    id: meta?.id || `excel_${cleanTitle}`,
    source: meta?.source || 'active-excel',
    mode: 'excel',
    title: cleanTitle,
    updatedAt: meta?.updatedAt,
    goal,
    items: allItems.slice(0, 7),
    metricsSummary: metricsParts.join(' | '),
    sheetsCount: validSheets.length,
  };
}

export async function collectAllDocumentsSummaries(
  activeWord: WordDocumentState,
  activeExcel: { title: string; sheets: ExcelSheet[] },
  options?: { includeLocal?: boolean; includeCloud?: boolean }
): Promise<LinkedDocumentSummaryItem[]> {
  const includeLocal = options?.includeLocal !== false;
  const includeCloud = options?.includeCloud !== false;

  const summaries: LinkedDocumentSummaryItem[] = [];
  const seenNormalizedTitles = new Set<string>();

  const normalizeKey = (mode: 'word' | 'excel', title: string) =>
    `${mode}::${(title || '').replace(/\.[^/.]+$/, '').trim().toLowerCase()}`;

  // 1. Active Word Document
  const activeWordSummary = extractWordDocumentSummary(activeWord.title, activeWord.contentHtml, {
    id: 'active-word',
    source: 'active-word',
    updatedAt: new Date().toISOString(),
  });
  summaries.push(activeWordSummary);
  seenNormalizedTitles.add(normalizeKey('word', activeWord.title));

  // 2. Active Excel Workbook
  const activeExcelSummary = extractExcelWorkbookSummary(activeExcel.title, activeExcel.sheets, {
    id: 'active-excel',
    source: 'active-excel',
    updatedAt: new Date().toISOString(),
  });
  summaries.push(activeExcelSummary);
  seenNormalizedTitles.add(normalizeKey('excel', activeExcel.title));

  // 3. Saved Local Documents
  if (includeLocal) {
    try {
      const rawLocal = localStorage.getItem('office_local_documents');
      const localDocs = rawLocal ? JSON.parse(rawLocal) : [];
      if (Array.isArray(localDocs)) {
        localDocs.forEach((doc: any) => {
          if (!doc) return;
          const docMode: 'word' | 'excel' = doc.mode === 'excel' ? 'excel' : 'word';
          const docTitle = doc.title || doc.name || (docMode === 'excel' ? 'جدول.xlsx' : 'مستند.docx');
          const key = normalizeKey(docMode, docTitle);
          if (seenNormalizedTitles.has(key)) return;

          if (docMode === 'word' && doc.wordState?.contentHtml) {
            summaries.push(
              extractWordDocumentSummary(docTitle, doc.wordState.contentHtml, {
                id: doc.id || key,
                source: 'local',
                updatedAt: doc.updatedAt,
              })
            );
            seenNormalizedTitles.add(key);
          } else if (docMode === 'excel' && doc.excelState?.sheets) {
            summaries.push(
              extractExcelWorkbookSummary(docTitle, doc.excelState.sheets, {
                id: doc.id || key,
                source: 'local',
                updatedAt: doc.updatedAt,
              })
            );
            seenNormalizedTitles.add(key);
          }
        });
      }
    } catch (err) {
      console.warn('collectAllDocumentsSummaries local read notice:', err);
    }
  }

  // 4. Saved Cloud Documents (Firestore)
  if (includeCloud) {
    try {
      const cloudDocs = await fetchAllCloudDocuments();
      cloudDocs.forEach((doc) => {
        if (!doc) return;
        const docMode: 'word' | 'excel' = doc.mode === 'excel' ? 'excel' : 'word';
        const docTitle = doc.title || (docMode === 'excel' ? 'جدول_سحابي.xlsx' : 'مستند_سحابي.docx');
        const key = normalizeKey(docMode, docTitle);
        if (seenNormalizedTitles.has(key)) return;

        if (docMode === 'word' && (doc.contentHtml || doc.wordState?.contentHtml)) {
          summaries.push(
            extractWordDocumentSummary(docTitle, doc.contentHtml || doc.wordState?.contentHtml || '', {
              id: doc.id || key,
              source: 'cloud',
              updatedAt: doc.updatedAt,
            })
          );
          seenNormalizedTitles.add(key);
        } else if (docMode === 'excel' && doc.excelState?.sheets) {
          summaries.push(
            extractExcelWorkbookSummary(docTitle, doc.excelState.sheets, {
              id: doc.id || key,
              source: 'cloud',
              updatedAt: doc.updatedAt,
            })
          );
          seenNormalizedTitles.add(key);
        }
      });
    } catch (err) {
      console.warn('collectAllDocumentsSummaries cloud read notice:', err);
    }
  }

  return summaries;
}

function buildActiveExcelCompactHtmlTable(excel: { title: string; sheets: ExcelSheet[]; activeSheetId?: string }): string {
  const sheet =
    (excel.activeSheetId ? excel.sheets.find((s) => s.id === excel.activeSheetId) : undefined) ||
    excel.sheets[0];
  if (!sheet || !sheet.data) return '';

  let maxRow = 0;
  let maxCol = 0;
  Object.keys(sheet.data).forEach((addr) => {
    const p = parseCellAddress(addr);
    const c = sheet.data[addr];
    if (p && c && (c.value || c.formula)) {
      if (p.row > maxRow) maxRow = p.row;
      if (p.colIndex + 1 > maxCol) maxCol = p.colIndex + 1;
    }
  });

  if (maxRow === 0 || maxCol === 0) return '';
  const cappedRows = Math.min(maxRow, 25);
  const cappedCols = Math.min(maxCol, 8);

  let html = `<p style="font-weight: bold; color: #065f46; margin: 10px 0 6px 0; font-size: 12pt;">البيان الجدولي المتزامن من إكسل (${escapeHtml(sheet.name)}):</p>`;
  html += `<table dir="rtl" style="width: 100%; border-collapse: collapse; margin: 6px 0 10px 0; font-size: 10.5pt;">`;
  for (let r = 1; r <= cappedRows; r++) {
    html += '<tr>';
    for (let c = 0; c < cappedCols; c++) {
      const addr = `${colIndexToLetter(c)}${r}`;
      const cell = sheet.data[addr];
      const val = cell
        ? cell.formula && cell.formula.startsWith('=')
          ? formatFormulaResultSmart(cell.formula, evaluateFormula(cell.formula, sheet.data), sheet.data, cell.format)
          : getExcelFormattedCellValue(cell, sheet.data)
        : '';
      const isHeader = r === 1;
      const isTotal = Boolean(cell?.formula && /^=\s*(SUM|AVERAGE|AVG)\b/i.test(cell.formula)) || cell?.bg === '#fef08a';
      const bg = cell?.bg || (isHeader ? '#166534' : isTotal ? '#fef9c3' : r % 2 === 0 ? '#f8fafc' : '#ffffff');
      const color = cell?.color || (isHeader ? '#ffffff' : '#0f172a');
      const bold = isHeader || cell?.bold || isTotal ? 'font-weight: bold;' : '';
      const align = cell?.align || (parseStrictCellNumber(val) !== null ? 'left' : 'right');
      const tag = isHeader ? 'th' : 'td';
      html += `<${tag} style="border: 1px solid #cbd5e1; padding: 5px 7px; background-color: ${bg}; color: ${color}; ${bold} text-align: ${align};">${val ? escapeHtml(val) : '&nbsp;'}</${tag}>`;
    }
    html += '</tr>';
  }
  html += '</table>';
  return html;
}

export function buildWordSummaryContainerHtml(
  summaries: LinkedDocumentSummaryItem[],
  options?: BuildWordSummaryOptions
): string {
  const timestamp =
    options?.syncTimestamp ||
    new Date().toLocaleString('ar-YE', {
      year: 'numeric',
      month: 'short',
      day: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
    });

  const scopeNote = options?.scopeLabel || 'ربط ومزامنة شاملة (وورد + إكسل)';
  const sourceLabels: Record<LinkedDocumentSummaryItem['source'], string> = {
    'active-word': 'وورد (نشط)',
    'active-excel': 'إكسل (نشط)',
    local: 'محفوظ محلياً',
    cloud: 'متزامن سحابياً',
  };

  let rowsHtml = '';
  summaries.forEach((doc, idx) => {
    const typeLabel = doc.mode === 'excel' ? 'جدول إكسل' : 'مستند وورد';
    const itemsPreview =
      doc.items.length > 0
        ? doc.items
            .slice(0, 4)
            .map((it) => `• ${escapeHtml(it)}`)
            .join('<br/>')
        : 'لا توجد بنود تفصيلية مسجلة';
    const rowBg = idx % 2 === 0 ? '#ffffff' : '#f8fafc';

    rowsHtml += `
      <tr style="background-color: ${rowBg};">
        <td style="border: 1px solid #cbd5e1; padding: 6px 8px; font-weight: bold; color: #0f172a; vertical-align: top;">
          ${escapeHtml(doc.title)}
          <div style="font-size: 9pt; font-weight: normal; color: #64748b; margin-top: 2px;">${escapeHtml(sourceLabels[doc.source])} • ${escapeHtml(doc.metricsSummary)}</div>
        </td>
        <td style="border: 1px solid #cbd5e1; padding: 6px 8px; text-align: center; font-weight: bold; color: ${doc.mode === 'excel' ? '#047857' : '#1d4ed8'}; vertical-align: top; white-space: nowrap;">
          ${typeLabel}
        </td>
        <td style="border: 1px solid #cbd5e1; padding: 6px 8px; color: #1e293b; vertical-align: top;">
          ${escapeHtml(doc.goal)}
        </td>
        <td style="border: 1px solid #cbd5e1; padding: 6px 8px; color: #334155; vertical-align: top; line-height: 1.55;">
          ${itemsPreview}
        </td>
      </tr>
    `;
  });

  const excelTableHtml =
    options?.includeExcelDetailTable && options?.activeExcel
      ? buildActiveExcelCompactHtmlTable(options.activeExcel)
      : '';

  return `
    <div data-word-excel-sync-summary="true" data-sync-updated-at="${escapeHtml(new Date().toISOString())}" dir="rtl" style="border: 1.5px solid #059669; border-right: 5px solid #047857; background-color: #f8fafc; border-radius: 8px; padding: 14px 16px; margin: 14px 0; text-align: right;">
      <h3 style="margin: 0 0 6px 0; color: #065f46; font-size: 13.5pt; font-weight: bold;">خلاصة بنود وأهداف المستندات المرتبطة (وورد ↔ إكسل)</h3>
      <p style="margin: 0 0 10px 0; color: #475569; font-size: 10pt;">
        <strong>نطاق المزامنة:</strong> ${escapeHtml(scopeNote)} &nbsp;|&nbsp;
        <strong>عدد المستندات:</strong> ${summaries.length} &nbsp;|&nbsp;
        <strong>آخر تحديث:</strong> ${escapeHtml(timestamp)}
      </p>
      <table dir="rtl" style="width: 100%; border-collapse: collapse; margin: 6px 0 8px 0; font-size: 10.5pt;">
        <thead>
          <tr style="background-color: #065f46; color: #ffffff;">
            <th style="border: 1px solid #047857; padding: 6px 8px; text-align: right; width: 23%;">المستند / المصنف</th>
            <th style="border: 1px solid #047857; padding: 6px 8px; text-align: center; width: 12%;">النوع</th>
            <th style="border: 1px solid #047857; padding: 6px 8px; text-align: right; width: 28%;">الهدف المختصر</th>
            <th style="border: 1px solid #047857; padding: 6px 8px; text-align: right; width: 37%;">أبرز البنود والمؤشرات</th>
          </tr>
        </thead>
        <tbody>
          ${rowsHtml}
        </tbody>
      </table>
      ${excelTableHtml}
    </div>
  `.trim();
}

export function upsertSyncSummaryIntoWordHtml(
  currentHtml: string,
  summaryBlockHtml: string,
  position: 'replace-or-top' | 'replace-or-bottom' | 'replace-only' = 'replace-or-top'
): { html: string; replacedExisting: boolean } {
  const safeCurrent = currentHtml || '';
  try {
    if (typeof DOMParser !== 'undefined') {
      const parser = new DOMParser();
      const doc = parser.parseFromString(`<div>${safeCurrent}</div>`, 'text/html');
      const root = doc.body.firstElementChild as HTMLElement | null;
      if (root) {
        const existing = root.querySelector('[data-word-excel-sync-summary="true"]');
        if (existing) {
          const temp = doc.createElement('div');
          temp.innerHTML = summaryBlockHtml;
          const nextNode = temp.firstElementChild;
          if (nextNode) {
            existing.replaceWith(nextNode);
            return { html: root.innerHTML, replacedExisting: true };
          }
        }
      }
    }
  } catch (err) {
    console.warn('upsertSyncSummaryIntoWordHtml DOM notice:', err);
  }

  if (position === 'replace-only') {
    return { html: safeCurrent, replacedExisting: false };
  }

  if (position === 'replace-or-bottom') {
    return {
      html: `${safeCurrent}${safeCurrent.trim() ? '<p><br></p>' : ''}${summaryBlockHtml}<p><br></p>`,
      replacedExisting: false,
    };
  }

  return {
    html: `${summaryBlockHtml}<p><br></p>${safeCurrent}`,
    replacedExisting: false,
  };
}

export interface SyncWordToExcelOptions {
  source?: 'word' | 'excel' | 'sync';
}

const FINANCIAL_UNIT_TO_COL_KEY: Array<{ col: string; colKey: string }> = [
  { col: 'A', colKey: 'seq' },
  { col: 'B', colKey: 'label' },
  { col: 'C', colKey: 'cash_yer' },
  { col: 'D', colKey: 'gold_grams' },
  { col: 'E', colKey: 'unit' },
  { col: 'F', colKey: 'notes' },
];

/** Normalizes Arabic/Persian digits to ASCII digits for reliable numeric parsing */
function normalizeArabicDigits(raw: string): string {
  return String(raw || '')
    .replace(/[\u0660-\u0669]/g, (d) => String(d.charCodeAt(0) - 0x0660))
    .replace(/[\u06F0-\u06F9]/g, (d) => String(d.charCodeAt(0) - 0x06F0));
}

/** Generates a stable semantic bindingKey independent of numeric amount edits or row order */
function buildStableClauseId(text: string): string {
  const normalized = normalizeArabicDigits(text)
    .replace(/[\d,،.]+/g, ' ')
    .replace(/[()[\]{}:؛،\-—–/]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 64);
  let hash = 2166136261;
  for (let i = 0; i < normalized.length; i++) {
    hash ^= normalized.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return `clause_${(hash >>> 0).toString(36)}`;
}

/** Extracts cash amount (YER/SAR/USD) and gold weight (grams) separately, ignoring case numbers, dates, and years */
function extractCashAndGoldValues(rawText: string): {
  cashAmount: number | null;
  goldGrams: number | null;
  unitLabel: string;
} {
  const cleaned = normalizeArabicDigits(rawText)
    // Strip dates like 2024/2/25 or 2026-10-25
    .replace(/\b\d{2,4}[\/\-]\d{1,2}[\/\-]\d{1,4}\b/g, ' ')
    // Strip Hijri/Gregorian years like 1442هـ or 2020م
    .replace(/\b(?:13|14|15|19|20)\d{2}\s*(?:هـ|ه|م)?\b/g, ' ')
    // Strip case/article/clause references like رقم (42) or المادة (302)
    .replace(/(?:رقم|لسنة|المادة|بالمواد|فقرة|جلسة|صفحة|عيار|سنوات)\s*\(?\s*\d+\s*\)?/g, ' ');

  let goldGrams: number | null = null;
  const goldMatch = cleaned.match(/(\d[\d,]*(?:\.\d+)?)\s*(?:غرام|غراماً|جرام|جراماً|جم)\s*(?:ذهب|من\s+الذهب)?/);
  if (goldMatch && goldMatch[1]) {
    const parsedGold = Number(goldMatch[1].replace(/,/g, ''));
    if (Number.isFinite(parsedGold) && parsedGold > 0) {
      goldGrams = parsedGold;
    }
  } else {
    // Also detect "ذهب ... (56)" patterns where unit follows later
    const goldParenMatch = cleaned.match(/ذهب[^.\n]{0,40}\(\s*(\d[\d,]*(?:\.\d+)?)\s*\)/);
    if (goldParenMatch && goldParenMatch[1]) {
      const parsedGold = Number(goldParenMatch[1].replace(/,/g, ''));
      if (Number.isFinite(parsedGold) && parsedGold > 0 && parsedGold < 5000) {
        goldGrams = parsedGold;
      }
    }
  }

  let cashAmount: number | null = null;
  const cashMatch = cleaned.match(/(\d[\d,]{2,}(?:\.\d+)?)\s*(?:ريال|ر\.س|ر\.ي|دولار|\$)?/);
  if (cashMatch && cashMatch[1]) {
    const candidate = Number(cashMatch[1].replace(/,/g, ''));
    // Avoid mistaking gold weight itself as a cash amount when no cash currency is present
    const hasCashHint = /(ريال|ر\.س|ر\.ي|مليون|ملايين|ألف|آلاف|دولار|\$|بمبلغ|بقيمة|وقدره)/.test(cleaned);
    if (
      Number.isFinite(candidate) &&
      candidate >= 100 &&
      (hasCashHint || goldGrams === null || Math.abs(candidate - goldGrams) > 0.001)
    ) {
      cashAmount = candidate;
    }
  }

  let unitLabel = 'ريال يمني';
  if (cashAmount !== null && goldGrams !== null) {
    unitLabel = 'ريال يمني + ذهب (جم)';
  } else if (goldGrams !== null) {
    unitLabel = /عيار\s*21/.test(normalizeArabicDigits(rawText)) ? 'جرام ذهب عيار 21' : 'جرام ذهب';
  } else if (/جنيه\s+ذهب|جنيهات\s+ذهب/.test(rawText)) {
    unitLabel = 'جنيه ذهب';
  } else if (/دولار|\$/.test(rawText)) {
    unitLabel = 'دولار';
  }

  return { cashAmount, goldGrams, unitLabel };
}

export function syncWordItemsToExcelSheet(
  wordState: WordDocumentState,
  currentExcel: ExcelState,
  options?: SyncWordToExcelOptions
): { sheets: ExcelSheet[]; activeSheetId: string; importedCount: number } {
  const source = options?.source || 'word';
  if (source === 'excel') {
    // Prevent reverse sync loops if triggered from Excel side
    return { sheets: currentExcel.sheets, activeSheetId: currentExcel.activeSheetId, importedCount: 0 };
  }

  const summary = extractWordDocumentSummary(wordState.title, wordState.contentHtml, {
    id: 'active-word',
    source: 'active-word',
  });

  const targetSheetName = 'خلاصة المبالغ المالية';
  const existingIdx = currentExcel.sheets.findIndex(
    (s) => s.id === 'sheet-financial-summary' || s.name === targetSheetName || s.name === 'خلاصة_مستند_وورد'
  );
  const sheetId = existingIdx >= 0 ? currentExcel.sheets[existingIdx].id : 'sheet-financial-summary';
  const existingSheet = existingIdx >= 0 ? currentExcel.sheets[existingIdx] : undefined;

  // Preserve previous manual notes keyed by bindingKey (or statement prefix fallback)
  const previousNotesByKey = new Map<string, string>();
  if (existingSheet && existingSheet.data) {
    const maxScanRow = Math.max(existingSheet.rowCount || 50, 50);
    for (let r = 2; r <= maxScanRow; r++) {
      const labelCell = existingSheet.data[`B${r}`];
      if (!labelCell) continue;
      const stmt = String(labelCell.value || '').trim();
      if (!stmt || stmt.startsWith('الإجمالي العام')) continue;
      const noteCell = existingSheet.data[`F${r}`] || existingSheet.data[`E${r}`];
      const note = String(noteCell?.value || '').trim();
      if (note && !note.includes('محدّث تلقائياً') && !note.includes('مرتبط تلقائياً')) {
        if (labelCell.bindingKey) {
          previousNotesByKey.set(labelCell.bindingKey, note);
        }
        previousNotesByKey.set(stmt.slice(0, 28), note);
      }
    }
  }

  const data: Record<string, CellData> = {
    A1: { value: 'م', bold: true, align: 'center', bg: '#047857', color: '#ffffff', rowId: 'header', colKey: 'seq' },
    B1: { value: 'البيان / البند (الطلبات الختامية والمطالبات)', bold: true, align: 'center', bg: '#047857', color: '#ffffff', wrapText: true, rowId: 'header', colKey: 'label' },
    C1: { value: 'المبلغ النقدي (ريال)', bold: true, align: 'center', bg: '#047857', color: '#ffffff', wrapText: true, rowId: 'header', colKey: 'cash_yer' },
    D1: { value: 'وزن الذهب (جرام)', bold: true, align: 'center', bg: '#b45309', color: '#ffffff', wrapText: true, rowId: 'header', colKey: 'gold_grams' },
    E1: { value: 'الوحدة / التصنيف', bold: true, align: 'center', bg: '#047857', color: '#ffffff', rowId: 'header', colKey: 'unit' },
    F1: { value: 'ملاحظات / حالة التوثيق', bold: true, align: 'center', bg: '#047857', color: '#ffffff', rowId: 'header', colKey: 'notes' },
  };

  let rowNum = 2;
  let cashCount = 0;
  let goldCount = 0;
  const seenClauseIds = new Map<string, number>();

  // Filter specifically financial or gold clauses (never case numbers / years alone)
  const financialItems = summary.items.filter((it) => {
    const parsed = extractCashAndGoldValues(it);
    return parsed.cashAmount !== null || parsed.goldGrams !== null;
  });
  const itemsToSync = financialItems.length > 0 ? financialItems : summary.items;

  itemsToSync.forEach((itemText, idx) => {
    const { cashAmount, goldGrams, unitLabel } = extractCashAndGoldValues(itemText);
    if (cashAmount !== null) cashCount++;
    if (goldGrams !== null) goldCount++;

    const baseClauseId = buildStableClauseId(itemText);
    const dupCount = seenClauseIds.get(baseClauseId) || 0;
    seenClauseIds.set(baseClauseId, dupCount + 1);
    const clauseId = dupCount === 0 ? baseClauseId : `${baseClauseId}_${dupCount + 1}`;
    const preservedNote =
      previousNotesByKey.get(clauseId) ||
      previousNotesByKey.get(itemText.slice(0, 28)) ||
      'مرتبط تلقائياً بمستند وورد';

    data[`A${rowNum}`] = { value: String(idx + 1), align: 'center', rowId: clauseId, colKey: 'seq', bindingKey: clauseId };
    data[`B${rowNum}`] = { value: itemText, align: 'right', wrapText: true, rowId: clauseId, colKey: 'label', bindingKey: clauseId };
    data[`C${rowNum}`] = cashAmount !== null
      ? { value: cashAmount.toLocaleString('en-US'), align: 'left', format: 'currency_yer', rowId: clauseId, colKey: 'cash_yer', bindingKey: clauseId }
      : { value: '', align: 'center', rowId: clauseId, colKey: 'cash_yer', bindingKey: clauseId };
    data[`D${rowNum}`] = goldGrams !== null
      ? { value: String(goldGrams), align: 'left', format: 'number', color: '#92400e', bold: true, rowId: clauseId, colKey: 'gold_grams', bindingKey: clauseId }
      : { value: '', align: 'center', rowId: clauseId, colKey: 'gold_grams', bindingKey: clauseId };
    data[`E${rowNum}`] = { value: unitLabel, align: 'center', rowId: clauseId, colKey: 'unit', bindingKey: clauseId };
    data[`F${rowNum}`] = { value: preservedNote, align: 'center', color: '#047857', bold: true, rowId: clauseId, colKey: 'notes', bindingKey: clauseId };

    // Ensure every column carries consistent binding metadata
    FINANCIAL_UNIT_TO_COL_KEY.forEach(({ col, colKey }) => {
      const cell = data[`${col}${rowNum}`];
      if (cell) {
        cell.rowId = clauseId;
        cell.colKey = colKey;
        cell.bindingKey = clauseId;
      }
    });
    rowNum++;
  });

  // Totals row with strictly separated SUM formulas for cash (C) and gold grams (D)
  data[`A${rowNum}`] = { value: '∑', bold: true, align: 'center', bg: '#fef08a', rowId: 'totals', colKey: 'seq' };
  data[`B${rowNum}`] = { value: `الإجمالي العام للبنود المستخلصة (${itemsToSync.length})`, bold: true, align: 'right', bg: '#fef08a', rowId: 'totals', colKey: 'label' };
  data[`C${rowNum}`] =
    cashCount > 0 && rowNum > 2
      ? { value: '', formula: `=SUM(C2:C${rowNum - 1})`, bold: true, align: 'left', bg: '#fef08a', format: 'currency_yer', rowId: 'totals', colKey: 'cash_yer' }
      : { value: '-', bold: true, align: 'center', bg: '#fef08a', rowId: 'totals', colKey: 'cash_yer' };
  data[`D${rowNum}`] =
    goldCount > 0 && rowNum > 2
      ? { value: '', formula: `=SUM(D2:D${rowNum - 1})`, bold: true, align: 'left', bg: '#fef3c7', color: '#92400e', format: 'number', rowId: 'totals', colKey: 'gold_grams' }
      : { value: '-', bold: true, align: 'center', bg: '#fef08a', rowId: 'totals', colKey: 'gold_grams' };
  data[`E${rowNum}`] = { value: 'نقد منفصل / ذهب منفصل', bold: true, align: 'center', bg: '#fef08a', rowId: 'totals', colKey: 'unit' };
  data[`F${rowNum}`] = { value: 'محدّث تلقائياً', bold: true, align: 'center', bg: '#fef08a', color: '#047857', rowId: 'totals', colKey: 'notes' };

  const newSheet: ExcelSheet = {
    id: sheetId,
    name: targetSheetName,
    rowCount: Math.max(35, rowNum + 12),
    colCount: Math.max(10, existingSheet?.colCount || 10),
    freezeRow: 1,
    colWidths: {
      ...(existingSheet?.colWidths || {}),
      A: existingSheet?.colWidths?.A || 56,
      B: existingSheet?.colWidths?.B || 340,
      C: existingSheet?.colWidths?.C || 165,
      D: existingSheet?.colWidths?.D || 135,
      E: existingSheet?.colWidths?.E || 145,
      F: existingSheet?.colWidths?.F || 175,
    },
    data,
  };

  const nextSheets =
    existingIdx >= 0
      ? currentExcel.sheets.map((s, idx) => (idx === existingIdx ? newSheet : s))
      : [newSheet, ...currentExcel.sheets];

  return {
    sheets: nextSheets,
    activeSheetId: sheetId,
    importedCount: itemsToSync.length,
  };
}
