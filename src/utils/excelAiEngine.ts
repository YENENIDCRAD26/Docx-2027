import type { CellData, ExcelSheet } from '../types';
import {
  colIndexToLetter,
  evaluateFormula,
  parseCellAddress,
  parseRange,
  parseStrictCellNumber,
  shiftFormulaReferences,
} from './excelCalculations';
import {
  correctArabicNumbersAndAmounts,
  stripRandomKashidaAndNormalizeArabic,
} from './paperDimensions';

export type ExcelAiScope = 'cell' | 'range' | 'sheet';

export type ExcelAiAction =
  | 'excel_formula'
  | 'excel_explain_formula'
  | 'excel_clean_data'
  | 'excel_dedupe'
  | 'excel_currency'
  | 'excel_smart_fill'
  | 'excel_analyze'
  | 'excel_chart';

export const EXCEL_TARGET_SCOPES: Array<{
  id: ExcelAiScope;
  label: string;
  description: string;
}> = [
  { id: 'cell', label: 'الخلية النشطة', description: 'قراءة وتعديل الخلية النشطة الحالية فقط' },
  { id: 'range', label: 'النطاق المحدد', description: 'معالجة نطاق الخلايا المظلل أو الجدول المحيط بالخلية' },
  { id: 'sheet', label: 'الورقة كاملة', description: 'تحليل وتنظيف جميع الخلايا المعبأة في الورقة النشطة' },
];

export interface ScopedExcelSnapshot {
  text: string;
  cellCount: number;
  nonEmptyCount: number;
  activeRangeStr: string;
  hasRange: boolean;
  addresses: string[];
}

export interface ExcelAiExecutionResult {
  summaryText: string;
  resultHtml: string;
  cellUpdates: Record<string, Partial<CellData>>;
  suggestedChart?: {
    type: 'column' | 'pie' | 'line';
    range: string;
    title: string;
  };
  note: string;
}

const escapeHtml = (s: string) =>
  (s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

function getSheetPopulatedBounds(sheet?: ExcelSheet): {
  minCol: number;
  maxCol: number;
  minRow: number;
  maxRow: number;
  populated: string[];
} {
  if (!sheet || !sheet.data) {
    return { minCol: 0, maxCol: 2, minRow: 1, maxRow: 6, populated: [] };
  }
  const keys = Object.keys(sheet.data).filter((addr) => {
    const c = sheet.data[addr];
    return c && (String(c.value ?? '').trim() !== '' || String(c.formula ?? '').trim() !== '');
  });
  if (keys.length === 0) {
    return { minCol: 0, maxCol: 2, minRow: 1, maxRow: 6, populated: [] };
  }
  let minCol = Infinity;
  let maxCol = -1;
  let minRow = Infinity;
  let maxRow = -1;
  for (const k of keys) {
    const p = parseCellAddress(k);
    if (!p) continue;
    minCol = Math.min(minCol, p.colIndex);
    maxCol = Math.max(maxCol, p.colIndex);
    minRow = Math.min(minRow, p.row);
    maxRow = Math.max(maxRow, p.row);
  }
  if (!Number.isFinite(minCol)) {
    return { minCol: 0, maxCol: 2, minRow: 1, maxRow: 6, populated: [] };
  }
  return { minCol, maxCol, minRow, maxRow, populated: keys };
}

function getRangeAddresses(
  sheet: ExcelSheet | undefined,
  selectedCell: string,
  selectedRange: { start: string; end: string } | null | undefined,
  scope: ExcelAiScope
): { addresses: string[]; rangeLabel: string; hasExplicitRange: boolean } {
  const hasExplicitRange = Boolean(
    selectedRange && selectedRange.start && selectedRange.end && selectedRange.start !== selectedRange.end
  );

  if (scope === 'cell') {
    const addr = selectedCell || 'A1';
    return { addresses: [addr], rangeLabel: addr, hasExplicitRange };
  }

  if (scope === 'range' && selectedRange && selectedRange.start && selectedRange.end) {
    const addrs = parseRange(`${selectedRange.start}:${selectedRange.end}`);
    if (addrs.length > 0) {
      return {
        addresses: addrs,
        rangeLabel: `${selectedRange.start}:${selectedRange.end}`,
        hasExplicitRange: true,
      };
    }
  }

  const bounds = getSheetPopulatedBounds(sheet);
  if (scope === 'range') {
    // Auto-select contiguous column or table block around selectedCell
    const parsed = parseCellAddress(selectedCell || 'A1');
    if (parsed && sheet?.data) {
      const colAddrs: string[] = [];
      for (let r = bounds.minRow; r <= Math.max(bounds.maxRow, parsed.row); r++) {
        colAddrs.push(`${parsed.col}${r}`);
      }
      if (bounds.maxCol > bounds.minCol) {
        const startAddr = `${colIndexToLetter(bounds.minCol)}${bounds.minRow}`;
        const endAddr = `${colIndexToLetter(bounds.maxCol)}${bounds.maxRow}`;
        return {
          addresses: parseRange(`${startAddr}:${endAddr}`),
          rangeLabel: `${startAddr}:${endAddr}`,
          hasExplicitRange,
        };
      }
      return {
        addresses: colAddrs,
        rangeLabel: `${parsed.col}${bounds.minRow}:${parsed.col}${Math.max(bounds.maxRow, parsed.row)}`,
        hasExplicitRange,
      };
    }
  }

  // 'sheet'
  if (bounds.populated.length > 0) {
    const startAddr = `${colIndexToLetter(bounds.minCol)}${bounds.minRow}`;
    const endAddr = `${colIndexToLetter(bounds.maxCol)}${bounds.maxRow}`;
    return {
      addresses: parseRange(`${startAddr}:${endAddr}`),
      rangeLabel: `${startAddr}:${endAddr}`,
      hasExplicitRange,
    };
  }
  return { addresses: [selectedCell || 'A1'], rangeLabel: selectedCell || 'A1', hasExplicitRange };
}

export function extractScopedExcelData(
  sheet: ExcelSheet | undefined,
  selectedCell: string,
  selectedRange: { start: string; end: string } | null | undefined,
  scope: ExcelAiScope
): ScopedExcelSnapshot {
  const { addresses, rangeLabel, hasExplicitRange } = getRangeAddresses(sheet, selectedCell, selectedRange, scope);
  const lines: string[] = [];
  let nonEmptyCount = 0;

  if (scope === 'cell') {
    const addr = addresses[0] || 'A1';
    const cell = sheet?.data?.[addr];
    const raw = cell?.formula || cell?.value || '';
    const evalVal = cell?.formula ? evaluateFormula(cell.formula, sheet?.data || {}) : raw;
    if (String(raw).trim()) nonEmptyCount = 1;
    lines.push(`${addr}: ${raw ? raw : '(فارغة)'}${cell?.formula ? `  [الناتج: ${evalVal}]` : ''}`);
  } else {
    // Group cleanly by rows
    const rowMap = new Map<number, string[]>();
    for (const addr of addresses) {
      const p = parseCellAddress(addr);
      if (!p) continue;
      const cell = sheet?.data?.[addr];
      const raw = cell?.formula || cell?.value || '';
      if (String(raw).trim()) nonEmptyCount++;
      const display = cell?.formula
        ? `${cell.formula} (= ${evaluateFormula(cell.formula, sheet?.data || {})})`
        : String(raw);
      const list = rowMap.get(p.row) || [];
      list.push(`${addr}: ${display || '—'}`);
      rowMap.set(p.row, list);
    }
    Array.from(rowMap.keys())
      .sort((a, b) => a - b)
      .slice(0, 60)
      .forEach((r) => {
        lines.push((rowMap.get(r) || []).join(' | '));
      });
  }

  return {
    text: lines.join('\n'),
    cellCount: addresses.length,
    nonEmptyCount,
    activeRangeStr: rangeLabel,
    hasRange: hasExplicitRange,
    addresses,
  };
}

function validateFormulaSyntaxAndRefs(
  formula: string,
  cellAddr: string,
  data: Record<string, CellData>
): { valid: boolean; issues: string[]; fixedFormula?: string } {
  const f = (formula || '').trim();
  const issues: string[] = [];
  if (!f.startsWith('=')) {
    return { valid: false, issues: ['الصيغة لا تبدأ بعلامة المساواة (=)'], fixedFormula: `=${f}` };
  }

  let fixed = f;
  // Detect circular self reference
  const selfRegex = new RegExp(`\\b${cellAddr}\\b`, 'i');
  if (selfRegex.test(f.slice(1))) {
    issues.push(`مرجع دائري: الخلية ${cellAddr} تشير إلى نفسها داخل الصيغة`);
  }

  // Balanced parentheses
  const openCount = (f.match(/\(/g) || []).length;
  const closeCount = (f.match(/\)/g) || []).length;
  if (openCount !== closeCount) {
    issues.push(`عدم توازن الأقواس (${openCount} قوس فتح مقابل ${closeCount} قوس إغلاق)`);
    if (openCount > closeCount) {
      fixed = fixed + ')'.repeat(openCount - closeCount);
    }
  }

  // Known Excel formula errors
  const evalOut = evaluateFormula(f, data);
  if (/^#(DIV\/0!|REF!|NAME\?|VALUE!|N\/A|ERR)/i.test(evalOut)) {
    issues.push(`نتيجة الصيغة تعيد خطأ: ${evalOut}`);
  }

  // Check zero/empty divisor explicitly in A1/B1 style
  const divMatch = f.match(/\/\s*([A-Z]{1,3}\d+)/i);
  if (divMatch) {
    const denomAddr = divMatch[1].toUpperCase();
    const denomVal = parseStrictCellNumber(data[denomAddr]?.value);
    if (denomVal === 0 || (!data[denomAddr]?.value && !data[denomAddr]?.formula)) {
      issues.push(`قسمة محتملة على صفر أو خلية فارغة (${denomAddr}) — يُنصح بتغليفها بدالة IFERROR`);
      fixed = `=IFERROR(${f.slice(1)}, 0)`;
    }
  }

  return {
    valid: issues.length === 0,
    issues,
    fixedFormula: fixed !== f ? fixed : undefined,
  };
}

function explainFormulaInArabic(formula: string): string {
  const f = (formula || '').trim();
  const upper = f.toUpperCase();
  const parts: string[] = [];
  if (upper.includes('SUM(')) parts.push('• دالة SUM: تجمع القيم الرقمية ضمن النطاق المحدد.');
  if (upper.includes('AVERAGE(')) parts.push('• دالة AVERAGE: تحسب المتوسط الحسابي للأرقام في النطاق.');
  if (upper.includes('COUNT(') || upper.includes('COUNTA(')) parts.push('• دالة COUNT/COUNTA: تعدّ الخلايا الرقمية أو غير الفارغة.');
  if (upper.includes('IF(')) parts.push('• دالة IF: تختبر شرطاً منطقياً وتعيد قيمة عند التحقق وقيمة بديلة عند عدم التحقق.');
  if (upper.includes('IFERROR(')) parts.push('• دالة IFERROR: تمنع ظهور أخطاء الصيغ وتعرض قيمة بديلة آمنة.');
  if (upper.includes('MAX(') || upper.includes('MIN(')) parts.push('• دالة MAX/MIN: تستخرج أكبر أو أصغر قيمة رقمية في النطاق.');
  if (upper.includes('VLOOKUP(')) parts.push('• دالة VLOOKUP: تبحث عمودياً عن قيمة في العمود الأول من الجدول وتجلب المقابل لها.');
  if (upper.includes('ROUND(')) parts.push('• دالة ROUND: تقرّب الناتج لأقرب عدد عشري محدد.');
  if (parts.length === 0) {
    parts.push('• معادلة حسابية مخصصة تربط مراجع الخلايا أو الثوابت مباشرة.');
  }
  return parts.join('\n');
}

export function executeLocalExcelAiAction(params: {
  action: ExcelAiAction;
  sheet: ExcelSheet;
  selectedCell: string;
  selectedRange?: { start: string; end: string } | null;
  scope: ExcelAiScope;
  prompt?: string;
  customInputText?: string;
}): ExcelAiExecutionResult {
  const { action, sheet, selectedCell, selectedRange, scope, prompt = '' } = params;
  const data = sheet.data || {};
  const snapshot = extractScopedExcelData(sheet, selectedCell, selectedRange, scope);
  const parsedActive = parseCellAddress(selectedCell || 'A1') || { col: 'A', row: 1, colIndex: 0 };
  const bounds = getSheetPopulatedBounds(sheet);

  // Detect best numeric range for formulas & charts
  const detectNumericRangeAboveOrInCol = (): string => {
    if (selectedRange && selectedRange.start !== selectedRange.end) {
      return `${selectedRange.start}:${selectedRange.end}`;
    }
    const colNums: number[] = [];
    for (let r = 1; r < parsedActive.row; r++) {
      const c = data[`${parsedActive.col}${r}`];
      if (parseStrictCellNumber(c?.value) !== null || c?.formula) {
        colNums.push(r);
      }
    }
    if (colNums.length > 0) {
      return `${parsedActive.col}${Math.min(...colNums)}:${parsedActive.col}${Math.max(...colNums)}`;
    }
    const startR = Math.max(bounds.minRow + 1, 2);
    const endR = Math.max(startR, bounds.maxRow);
    return `${parsedActive.col}${startR}:${parsedActive.col}${endR}`;
  };

  if (action === 'excel_formula') {
    const pLow = prompt.toLowerCase();
    const targetRange = detectNumericRangeAboveOrInCol();
    let formula = `=SUM(${targetRange})`;
    let label = 'دالة الجمع التلقائي (SUM)';

    if (/متوسط|معدل|average|avg/.test(pLow)) {
      formula = `=AVERAGE(${targetRange})`;
      label = 'دالة المتوسط الحسابي (AVERAGE)';
    } else if (/شرط|إذا|اذا|\bif\b/.test(pLow)) {
      const prevRow = Math.max(1, parsedActive.row > 1 ? parsedActive.row : 2);
      const refCol = parsedActive.colIndex > 0 ? colIndexToLetter(parsedActive.colIndex - 1) : parsedActive.col;
      formula = `=IF(${refCol}${prevRow}>=1000, "مرتفع", "اعتيادي")`;
      label = 'دالة الشرط المنطقي (IF)';
    } else if (/أعلى|اعلى|أكبر|اكبر|max/.test(pLow)) {
      formula = `=MAX(${targetRange})`;
      label = 'دالة القيمة الأعلى (MAX)';
    } else if (/أقل|اقل|أصغر|اصغر|min/.test(pLow)) {
      formula = `=MIN(${targetRange})`;
      label = 'دالة القيمة الأقل (MIN)';
    } else if (/عدد|احصاء|count/.test(pLow)) {
      formula = `=COUNT(${targetRange})`;
      label = 'دالة عدّ القيم (COUNT)';
    } else if (/نسبة|مئوية|percent|%/.test(pLow)) {
      const refCol = parsedActive.colIndex > 0 ? colIndexToLetter(parsedActive.colIndex - 1) : parsedActive.col;
      formula = `=IFERROR(${refCol}${parsedActive.row}/SUM(${refCol}$2:${refCol}$${Math.max(bounds.maxRow, 6)}), 0)`;
      label = 'حساب النسبة المئوية المحمية بـ IFERROR';
    } else if (/^=/.test(prompt.trim())) {
      formula = prompt.trim();
      label = 'صيغة مخصصة';
    }

    const previewEval = evaluateFormula(formula, data);
    const updates: Record<string, Partial<CellData>> = {
      [selectedCell]: { formula, value: '' },
    };

    const html = `
      <div dir="rtl" style="direction: rtl; text-align: right;">
        <h3 style="font-weight: bold; margin-bottom: 6pt;">${escapeHtml(label)}</h3>
        <table dir="rtl" style="width: 100%; border-collapse: collapse; margin: 6pt 0;">
          <thead>
            <tr style="background: #f1f5f9;">
              <th style="border: 1px solid #cbd5e1; padding: 5pt;">الخلية المستهدفة</th>
              <th style="border: 1px solid #cbd5e1; padding: 5pt;">الصيغة المولّدة</th>
              <th style="border: 1px solid #cbd5e1; padding: 5pt;">الناتج الفوري</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td style="border: 1px solid #cbd5e1; padding: 5pt;">${escapeHtml(selectedCell)}</td>
              <td dir="ltr" style="border: 1px solid #cbd5e1; padding: 5pt; font-family: monospace; text-align: left;">${escapeHtml(formula)}</td>
              <td style="border: 1px solid #cbd5e1; padding: 5pt; font-weight: bold;">${escapeHtml(previewEval || '0')}</td>
            </tr>
          </tbody>
        </table>
      </div>`.trim();

    return {
      summaryText: formula,
      resultHtml: html,
      cellUpdates: updates,
      note: `تم توليد الصيغة (${formula}) للخلية ${selectedCell} بنجاح ✓`,
    };
  }

  if (action === 'excel_explain_formula') {
    const formulaCells = snapshot.addresses.filter((addr) => String(data[addr]?.formula || '').trim().startsWith('='));
    const targetCells = formulaCells.length > 0 ? formulaCells : [selectedCell];
    const updates: Record<string, Partial<CellData>> = {};
    const rowsHtml: string[] = [];
    const textSummaries: string[] = [];

    for (const addr of targetCells.slice(0, 40)) {
      const f = String(data[addr]?.formula || data[addr]?.value || '').trim();
      if (!f) {
        rowsHtml.push(`<tr><td style="border:1px solid #cbd5e1;padding:4pt;">${addr}</td><td style="border:1px solid #cbd5e1;padding:4pt;">خلية بدون صيغة</td><td style="border:1px solid #cbd5e1;padding:4pt;">—</td></tr>`);
        continue;
      }
      const check = validateFormulaSyntaxAndRefs(f, addr, data);
      const explain = explainFormulaInArabic(f);
      if (check.fixedFormula) {
        updates[addr] = { formula: check.fixedFormula, value: '' };
      }
      const statusText = check.valid ? 'سليمة ✓' : check.issues.join(' | ');
      textSummaries.push(`${addr}: ${f}\n${explain}\nالحالة: ${statusText}`);
      rowsHtml.push(
        `<tr><td style="border:1px solid #cbd5e1;padding:4pt;font-weight:bold;">${escapeHtml(addr)}</td><td dir="ltr" style="border:1px solid #cbd5e1;padding:4pt;font-family:monospace;">${escapeHtml(f)}</td><td style="border:1px solid #cbd5e1;padding:4pt;">${escapeHtml(statusText)}<br><small>${escapeHtml(explain).replace(/\n/g, '<br>')}</small></td></tr>`
      );
    }

    const html = `
      <div dir="rtl" style="direction: rtl; text-align: right;">
        <h3 style="font-weight: bold; margin-bottom: 6pt;">شرح المعادلات وفحص أخطاء الصيغ (${snapshot.activeRangeStr})</h3>
        <table dir="rtl" style="width: 100%; border-collapse: collapse;">
          <thead>
            <tr style="background: #f1f5f9;">
              <th style="border:1px solid #cbd5e1;padding:4pt;">الخلية</th>
              <th style="border:1px solid #cbd5e1;padding:4pt;">المعادلة</th>
              <th style="border:1px solid #cbd5e1;padding:4pt;">الشرح والفحص</th>
            </tr>
          </thead>
          <tbody>${rowsHtml.join('')}</tbody>
        </table>
      </div>`.trim();

    return {
      summaryText: textSummaries.join('\n\n') || `لا توجد صيغ في النطاق ${snapshot.activeRangeStr}`,
      resultHtml: html,
      cellUpdates: updates,
      note:
        Object.keys(updates).length > 0
          ? `تم اكتشاف وإصلاح (${Object.keys(updates).length}) صيغة بنجاح ✓`
          : `تم فحص وشرح الصيغ في النطاق ${snapshot.activeRangeStr} ✓`,
    };
  }

  if (action === 'excel_clean_data' || action === 'excel_dedupe' || action === 'excel_currency') {
    const updates: Record<string, Partial<CellData>> = {};
    const seenValues = new Set<string>();
    let cleanedCount = 0;
    let dedupedCount = 0;
    let formattedCount = 0;

    for (const addr of snapshot.addresses) {
      const cell = data[addr];
      if (!cell) continue;
      if (cell.formula) continue;
      const rawStr = String(cell.value ?? '');
      if (!rawStr.trim()) {
        // Fill missing numeric cell in numeric column if cleaning
        if (action === 'excel_clean_data') {
          const parsed = parseCellAddress(addr);
          if (parsed && parsed.row > bounds.minRow) {
            const aboveNum = parseStrictCellNumber(data[`${parsed.col}${parsed.row - 1}`]?.value);
            if (aboveNum !== null) {
              updates[addr] = { value: '0', format: data[`${parsed.col}${parsed.row - 1}`]?.format || 'number' };
              cleanedCount++;
            }
          }
        }
        continue;
      }

      if (action === 'excel_dedupe') {
        const normalizedKey = stripRandomKashidaAndNormalizeArabic(rawStr).replace(/\s+/g, ' ').trim();
        const parsed = parseCellAddress(addr);
        // Skip header row 1
        if (parsed && parsed.row > bounds.minRow) {
          if (seenValues.has(`${parsed.col}:${normalizedKey}`)) {
            updates[addr] = { value: '' };
            dedupedCount++;
            continue;
          }
          seenValues.add(`${parsed.col}:${normalizedKey}`);
        }
      }

      if (action === 'excel_currency') {
        const numVal = parseStrictCellNumber(rawStr);
        if (numVal !== null) {
          updates[addr] = {
            value: String(numVal),
            format: 'currency',
          };
          formattedCount++;
          continue;
        }
      }

      const corr = correctArabicNumbersAndAmounts(rawStr);
      const nextVal = stripRandomKashidaAndNormalizeArabic(corr.text)
        .replace(/[\u2066\u2067\u2068\u2069]/g, '')
        .replace(/\s{2,}/g, ' ')
        .trim();

      if (nextVal !== rawStr) {
        updates[addr] = { value: nextVal };
        cleanedCount++;
      }
    }

    const totalChanges = Object.keys(updates).length;
    const summaryText =
      action === 'excel_dedupe'
        ? `تم رصد وإزالة (${dedupedCount}) قيمة مكررة ضمن النطاق ${snapshot.activeRangeStr}.`
        : action === 'excel_currency'
        ? `تم توحيد تنسيق العملات والأرقام على (${formattedCount}) خلية في النطاق ${snapshot.activeRangeStr}.`
        : `تم تنظيف البيانات وإزالة الكشيدة والمسافات ومعالجة القيم الناقصة لـ (${totalChanges}) خلية في ${snapshot.activeRangeStr}.`;

    const previewLines = Object.entries(updates)
      .slice(0, 12)
      .map(([a, u]) => `<li>${escapeHtml(a)} ← ${escapeHtml(String(u.value ?? '(تنسيق عملة)'))}</li>`)
      .join('');

    const html = `
      <div dir="rtl" style="direction: rtl; text-align: right;">
        <h3 style="font-weight: bold; margin-bottom: 6pt;">${escapeHtml(summaryText)}</h3>
        ${previewLines ? `<ul dir="rtl" style="padding-right: 16pt; margin: 4pt 0;">${previewLines}</ul>` : '<p>البيانات نظيفة ومتوافقة بالفعل ✓</p>'}
      </div>`.trim();

    return {
      summaryText,
      resultHtml: html,
      cellUpdates: updates,
      note: totalChanges > 0 ? `${summaryText} ✓` : 'لا توجد قيم تحتاج لتعديل في النطاق المحدد ✓',
    };
  }

  if (action === 'excel_smart_fill') {
    const updates: Record<string, Partial<CellData>> = {};
    const targetAddrs = snapshot.addresses.length > 1
      ? snapshot.addresses
      : Array.from({ length: 5 }, (_, idx) => `${parsedActive.col}${parsedActive.row + idx}`);

    // Collect seed values from first populated cells in same column
    const byCol = new Map<string, string[]>();
    for (const a of targetAddrs) {
      const p = parseCellAddress(a);
      if (!p) continue;
      const list = byCol.get(p.col) || [];
      list.push(a);
      byCol.set(p.col, list);
    }

    const arabicMonths = [
      'يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو',
      'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر',
    ];
    const arabicDays = ['الأحد', 'الإثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];

    byCol.forEach((colAddrs, colLetter) => {
      const nonEmpty = colAddrs.filter((a) => String(data[a]?.value || data[a]?.formula || '').trim() !== '');
      if (nonEmpty.length === 0) {
        // Fill look-up from row above parsedActive if single cell
        const above = data[`${colLetter}${Math.max(1, parsedActive.row - 1)}`];
        if (above?.formula) {
          colAddrs.forEach((a, idx) => {
            updates[a] = { formula: shiftFormulaReferences(above.formula!, idx + 1, 0), value: '' };
          });
        }
        return;
      }

      const firstAddr = nonEmpty[0];
      const firstCell = data[firstAddr];
      if (firstCell?.formula) {
        const firstParsed = parseCellAddress(firstAddr)!;
        colAddrs.forEach((a) => {
          if (a === firstAddr) return;
          const p = parseCellAddress(a)!;
          if (!data[a]?.value && !data[a]?.formula) {
            updates[a] = {
              formula: shiftFormulaReferences(firstCell.formula!, p.row - firstParsed.row, 0),
              value: '',
            };
          }
        });
        return;
      }

      const firstVal = String(firstCell?.value || '').trim();
      const monthIdx = arabicMonths.indexOf(firstVal);
      const dayIdx = arabicDays.indexOf(firstVal);
      const num1 = parseStrictCellNumber(firstVal);
      const secondVal = nonEmpty[1] ? parseStrictCellNumber(data[nonEmpty[1]]?.value) : null;

      colAddrs.forEach((a, idx) => {
        if (String(data[a]?.value || '').trim() !== '') return;
        if (monthIdx >= 0) {
          updates[a] = { value: arabicMonths[(monthIdx + idx) % arabicMonths.length] };
        } else if (dayIdx >= 0) {
          updates[a] = { value: arabicDays[(dayIdx + idx) % arabicDays.length] };
        } else if (num1 !== null) {
          const step = secondVal !== null ? secondVal - num1 : 1;
          updates[a] = { value: String(num1 + step * idx), format: firstCell?.format };
        }
      });
    });

    const count = Object.keys(updates).length;
    const summaryText =
      count > 0
        ? `تم تجهيز التعبئة الذكية لعدد (${count}) خلية وفق التسلسل أو نسخ الصيغ في النطاق ${snapshot.activeRangeStr}.`
        : 'حدّد عموداً أو خلية تحتوي على بداية تسلسل (رقم، شهر، يوم، أو معادلة) ثم نفّذ التعبئة الذكية.';

    const previewItems = Object.entries(updates)
      .slice(0, 12)
      .map(([a, u]) => `<li>${a}: ${escapeHtml(u.formula || String(u.value || ''))}</li>`)
      .join('');

    return {
      summaryText,
      resultHtml: `<div dir="rtl" style="direction:rtl;text-align:right;"><h3 style="font-weight:bold;margin-bottom:6pt;">${escapeHtml(summaryText)}</h3>${previewItems ? `<ul>${previewItems}</ul>` : ''}</div>`,
      cellUpdates: updates,
      note: count > 0 ? `تمت التعبئة الذكية (${count} خلية) ✓` : summaryText,
    };
  }

  // 'excel_analyze' | 'excel_chart'
  const colNums = new Map<string, number[]>();
  let totalFormulaCount = 0;
  let errorCount = 0;

  for (const addr of snapshot.addresses) {
    const cell = data[addr];
    const p = parseCellAddress(addr);
    if (!cell || !p) continue;
    if (cell.formula) {
      totalFormulaCount++;
      const res = evaluateFormula(cell.formula, data);
      if (/^#/.test(res)) errorCount++;
      const num = parseStrictCellNumber(res);
      if (num !== null) {
        const list = colNums.get(p.col) || [];
        list.push(num);
        colNums.set(p.col, list);
      }
    } else {
      const num = parseStrictCellNumber(cell.value);
      if (num !== null) {
        const list = colNums.get(p.col) || [];
        list.push(num);
        colNums.set(p.col, list);
      }
    }
  }

  const statRows: string[] = [];
  const textLines: string[] = [`ملخص تحليل الورقة «${sheet.name}» (${snapshot.activeRangeStr}):`];

  colNums.forEach((nums, col) => {
    if (nums.length === 0) return;
    const sum = nums.reduce((a, b) => a + b, 0);
    const avg = sum / nums.length;
    const max = Math.max(...nums);
    const min = Math.min(...nums);
    const header = String(data[`${col}${bounds.minRow}`]?.value || `العمود ${col}`);
    textLines.push(
      `• ${header} (${col}): العدد=${nums.length} | المجموع=${sum.toLocaleString('en-US')} | المتوسط=${avg.toFixed(2)} | الأعلى=${max.toLocaleString('en-US')} | الأدنى=${min.toLocaleString('en-US')}`
    );
    statRows.push(
      `<tr>
        <td style="border:1px solid #cbd5e1;padding:4pt;font-weight:bold;">${escapeHtml(header)} (${col})</td>
        <td style="border:1px solid #cbd5e1;padding:4pt;">${nums.length}</td>
        <td style="border:1px solid #cbd5e1;padding:4pt;">${sum.toLocaleString('en-US')}</td>
        <td style="border:1px solid #cbd5e1;padding:4pt;">${avg.toFixed(2)}</td>
        <td style="border:1px solid #cbd5e1;padding:4pt;">${max.toLocaleString('en-US')}</td>
      </tr>`
    );
  });

  const bestChartRange =
    bounds.maxCol >= bounds.minCol + 1
      ? `${colIndexToLetter(bounds.minCol)}${bounds.minRow}:${colIndexToLetter(bounds.minCol + 1)}${Math.max(bounds.minRow + 1, bounds.maxRow)}`
      : snapshot.activeRangeStr;
  const chartType: 'column' | 'pie' | 'line' =
    action === 'excel_chart' && /دائر|pie/.test(prompt.toLowerCase())
      ? 'pie'
      : /زمن|شهر|تاريخ|خطي|line/.test(prompt.toLowerCase())
      ? 'line'
      : 'column';

  const html = `
    <div dir="rtl" style="direction: rtl; text-align: right;">
      <h3 style="font-weight: bold; margin-bottom: 6pt;">تحليل وتلخيص بيانات الجدول (${escapeHtml(snapshot.activeRangeStr)})</h3>
      <p style="margin-bottom: 6pt;">إجمالي الخلايا المعبأة: <b>${snapshot.nonEmptyCount}</b> | عدد الصيغ: <b>${totalFormulaCount}</b> | أخطاء الصيغ: <b>${errorCount}</b></p>
      ${
        statRows.length > 0
          ? `<table dir="rtl" style="width:100%;border-collapse:collapse;margin:6pt 0;">
              <thead>
                <tr style="background:#f1f5f9;">
                  <th style="border:1px solid #cbd5e1;padding:4pt;">العمود</th>
                  <th style="border:1px solid #cbd5e1;padding:4pt;">العدد</th>
                  <th style="border:1px solid #cbd5e1;padding:4pt;">المجموع</th>
                  <th style="border:1px solid #cbd5e1;padding:4pt;">المتوسط</th>
                  <th style="border:1px solid #cbd5e1;padding:4pt;">الأعلى</th>
                </tr>
              </thead>
              <tbody>${statRows.join('')}</tbody>
            </table>`
          : '<p>أضف قيماً رقمية داخل الخلايا لاستخراج الإحصائيات واقتراح المخطط البياني.</p>'
      }
      <p style="color:#0369a1;font-weight:bold;">الرسم البياني المقترح: مخطط ${chartType === 'pie' ? 'دائري' : chartType === 'line' ? 'خطي' : 'أعمدة'} للنطاق ${escapeHtml(bestChartRange)}</p>
    </div>`.trim();

  return {
    summaryText: textLines.join('\n'),
    resultHtml: html,
    cellUpdates: {},
    suggestedChart: {
      type: chartType,
      range: bestChartRange,
      title: `تحليل ${sheet.name}`,
    },
    note: `تم تحليل بيانات ${snapshot.activeRangeStr} واقتراح مخطط ${chartType === 'pie' ? 'دائري' : chartType === 'line' ? 'خطي' : 'أعمدة'} ✓`,
  };
}
