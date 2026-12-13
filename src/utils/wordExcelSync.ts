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

export function syncWordItemsToExcelSheet(
  wordState: WordDocumentState,
  currentExcel: ExcelState
): { sheets: ExcelSheet[]; activeSheetId: string; importedCount: number } {
  const summary = extractWordDocumentSummary(wordState.title, wordState.contentHtml, {
    id: 'active-word',
    source: 'active-word',
  });

  const targetSheetName = 'خلاصة_مستند_وورد';
  const existingIdx = currentExcel.sheets.findIndex(
    (s) => s.id === 'sheet-word-sync' || s.name === targetSheetName
  );
  const sheetId = existingIdx >= 0 ? currentExcel.sheets[existingIdx].id : 'sheet-word-sync';

  const data: Record<string, CellData> = {
    A1: { value: 'م', bold: true, align: 'center', bg: '#1d4ed8', color: '#ffffff' },
    B1: { value: 'المستند / القسم', bold: true, align: 'center', bg: '#1e40af', color: '#ffffff' },
    C1: { value: 'البند أو الهدف المختصر', bold: true, align: 'center', bg: '#1e40af', color: '#ffffff', wrapText: true },
    D1: { value: 'المبلغ / القيمة المستخلصة', bold: true, align: 'center', bg: '#1e40af', color: '#ffffff' },
    E1: { value: 'حالة المزامنة', bold: true, align: 'center', bg: '#1e40af', color: '#ffffff' },
  };

  // Row 2: Document Objective (الهدف)
  data['A2'] = { value: 'الهدف', bold: true, align: 'center', bg: '#dbeafe', color: '#1e3a8a' };
  data['B2'] = { value: summary.title, bold: true, align: 'right', bg: '#eff6ff', wrapText: true };
  data['C2'] = { value: summary.goal, bold: true, align: 'right', bg: '#eff6ff', wrapText: true };
  data['D2'] = { value: '-', align: 'center', bg: '#eff6ff' };
  data['E2'] = { value: 'هدف المستند الأساسي', align: 'center', bg: '#eff6ff', color: '#1d4ed8' };

  let rowNum = 3;
  let numericCount = 0;

  summary.items.forEach((itemText, idx) => {
    const amountMatch = itemText.match(/(\d[\d,]{2,}(?:\.\d+)?)\s*(?:ريال|ر\.س|ر\.ي|جنيه|دولار|\$)?/);
    const extractedNum = amountMatch ? amountMatch[1].replace(/,/g, '') : '';
    if (extractedNum) numericCount++;

    data[`A${rowNum}`] = { value: String(idx + 1), align: 'center' };
    data[`B${rowNum}`] = { value: summary.title, align: 'right', wrapText: true };
    data[`C${rowNum}`] = { value: itemText, align: 'right', wrapText: true };
    data[`D${rowNum}`] = extractedNum
      ? { value: Number(extractedNum).toLocaleString('en-US'), align: 'left' }
      : { value: '-', align: 'center' };
    data[`E${rowNum}`] = { value: 'متزامن من وورد', align: 'center', color: '#047857' };
    rowNum++;
  });

  // Totals row
  data[`A${rowNum}`] = { value: '∑', bold: true, align: 'center', bg: '#fef08a' };
  data[`B${rowNum}`] = { value: `إجمالي البنود المستخلصة (${summary.items.length})`, bold: true, align: 'right', bg: '#fef08a' };
  data[`C${rowNum}`] = { value: summary.metricsSummary, bold: true, align: 'right', bg: '#fef08a' };
  data[`D${rowNum}`] =
    numericCount > 0 && rowNum > 3
      ? { value: '', formula: `=SUM(D3:D${rowNum - 1})`, bold: true, align: 'left', bg: '#fef08a' }
      : { value: '-', bold: true, align: 'center', bg: '#fef08a' };
  data[`E${rowNum}`] = { value: 'محدّث تلقائياً', bold: true, align: 'center', bg: '#fef08a' };

  const newSheet: ExcelSheet = {
    id: sheetId,
    name: targetSheetName,
    rowCount: Math.max(30, rowNum + 10),
    colCount: 10,
    freezeRow: 1,
    colWidths: {
      A: 70,
      B: 185,
      C: 340,
      D: 165,
      E: 150,
    },
    data,
  };

  const nextSheets =
    existingIdx >= 0
      ? currentExcel.sheets.map((s, idx) => (idx === existingIdx ? newSheet : s))
      : [...currentExcel.sheets, newSheet];

  return {
    sheets: nextSheets,
    activeSheetId: sheetId,
    importedCount: summary.items.length,
  };
}
