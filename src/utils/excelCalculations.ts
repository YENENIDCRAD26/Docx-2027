import { CellData, ExcelSheet } from '../types';

export function colIndexToLetter(colIndex: number): string {
  let temp: number;
  let letter = '';
  let col = colIndex;
  while (col >= 0) {
    temp = col % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    col = Math.floor(col / 26) - 1;
  }
  return letter;
}

export function letterToColIndex(letter: string): number {
  let col = 0;
  for (let i = 0; i < letter.length; i++) {
    col = col * 26 + (letter.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function parseCellAddress(address: string): { col: string; row: number; colIndex: number } | null {
  const match = address.trim().toUpperCase().match(/^([A-Z]+)(\d+)$/);
  if (!match) return null;
  const col = match[1];
  const row = parseInt(match[2], 10);
  return { col, row, colIndex: letterToColIndex(col) };
}

export function parseRange(rangeStr: string): string[] {
  const parts = rangeStr.split(':');
  if (parts.length === 1) return [parts[0].trim().toUpperCase()];
  if (parts.length !== 2) return [];

  const start = parseCellAddress(parts[0]);
  const end = parseCellAddress(parts[1]);
  if (!start || !end) return [];

  const startCol = Math.min(start.colIndex, end.colIndex);
  const endCol = Math.max(start.colIndex, end.colIndex);
  const startRow = Math.min(start.row, end.row);
  const endRow = Math.max(start.row, end.row);

  const cells: string[] = [];
  for (let r = startRow; r <= endRow; r++) {
    for (let c = startCol; c <= endCol; c++) {
      cells.push(`${colIndexToLetter(c)}${r}`);
    }
  }
  return cells;
}

export function evaluateFormula(
  formula: string,
  data: Record<string, CellData>,
  visited: Set<string> = new Set()
): string {
  if (!formula.startsWith('=')) return formula;

  const raw = formula.substring(1).trim().toUpperCase();

  // Handle SUM
  const sumMatch = raw.match(/^SUM\(([^)]+)\)$/);
  if (sumMatch) {
    const rangeCells = parseRange(sumMatch[1]);
    let total = 0;
    for (const cell of rangeCells) {
      if (visited.has(cell)) continue; // prevent circular ref
      visited.add(cell);
      const val = getNumericCellValue(cell, data, visited);
      visited.delete(cell);
      total += val;
    }
    return total.toString();
  }

  // Handle AVERAGE
  const avgMatch = raw.match(/^(?:AVERAGE|AVG)\(([^)]+)\)$/);
  if (avgMatch) {
    const rangeCells = parseRange(avgMatch[1]);
    let total = 0;
    let count = 0;
    for (const cell of rangeCells) {
      if (visited.has(cell)) continue;
      visited.add(cell);
      const val = getNumericCellValue(cell, data, visited);
      visited.delete(cell);
      total += val;
      count++;
    }
    return count > 0 ? (total / count).toFixed(2) : '0';
  }

  // Handle COUNT
  const countMatch = raw.match(/^COUNT\(([^)]+)\)$/);
  if (countMatch) {
    const rangeCells = parseRange(countMatch[1]);
    let count = 0;
    for (const cell of rangeCells) {
      const item = data[cell];
      if (item && ((item.value && item.value.trim() !== '') || (item.formula && item.formula.trim() !== ''))) {
        count++;
      }
    }
    return count.toString();
  }

  // Handle MAX
  const maxMatch = raw.match(/^MAX\(([^)]+)\)$/);
  if (maxMatch) {
    const rangeCells = parseRange(maxMatch[1]);
    const values = rangeCells.map(c => getNumericCellValue(c, data, visited));
    return values.length ? Math.max(...values).toString() : '0';
  }

  // Handle MIN
  const minMatch = raw.match(/^MIN\(([^)]+)\)$/);
  if (minMatch) {
    const rangeCells = parseRange(minMatch[1]);
    const values = rangeCells.map(c => getNumericCellValue(c, data, visited));
    return values.length ? Math.min(...values).toString() : '0';
  }

  // Handle simple arithmetic expressions e.g. D2+D3, A1*1.15
  try {
    const exprWithValues = raw.replace(/[A-Z]+\d+/g, (cellRef) => {
      if (visited.has(cellRef)) return '0';
      visited.add(cellRef);
      const num = getNumericCellValue(cellRef, data, visited);
      visited.delete(cellRef);
      return num.toString();
    });

    // Only allow safe math tokens
    if (/^[\d\s+\-*/().%]+$/.test(exprWithValues)) {
      // eslint-disable-next-line no-eval
      const result = Function(`'use strict'; return (${exprWithValues})`)();
      if (typeof result === 'number' && !isNaN(result) && isFinite(result)) {
        return Number.isInteger(result) ? result.toString() : result.toFixed(2);
      }
    }
  } catch (err) {
    return '#VALUE!';
  }

  return '#ERROR!';
}

export function parseStrictCellNumber(rawVal: unknown): number | null {
  if (rawVal === undefined || rawVal === null) return null;
  if (typeof rawVal === 'number') {
    return Number.isFinite(rawVal) ? rawVal : null;
  }
  const str = String(rawVal).trim();
  if (!str) return null;
  const { normalized } = normalizeDigits(str);
  const stripped = normalized
    .replace(/ر\.س|ر\.ي|ريال يمني|ريال|دولار|SAR|USD|YER|\$|%|,|،|\s/gi, '')
    .trim();
  if (!/^-?\d+(\.\d+)?$/.test(stripped)) return null;
  const num = parseFloat(stripped);
  return Number.isFinite(num) ? num : null;
}

export function getNumericCellValue(
  cellAddr: string,
  data: Record<string, CellData>,
  visited: Set<string>
): number {
  const cell = data[cellAddr];
  if (!cell) return 0;

  if (cell.formula && cell.formula.startsWith('=')) {
    const evalRes = evaluateFormula(cell.formula, data, visited);
    const parsed = parseStrictCellNumber(evalRes);
    return parsed ?? 0;
  }

  const parsed = parseStrictCellNumber(cell.value);
  return parsed ?? 0;
}

export function formatCellValue(value: string | number, format?: CellData['format']): string {
  if (value === undefined || value === null) return '';
  const str = value.toString();
  if (!format || format === 'general' || format === 'text') return str;

  const { normalized } = normalizeDigits(str);
  const num = parseStrictCellNumber(normalized);
  if (num === null) return str;

  switch (format) {
    case 'currency_sar':
      return `${num.toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 2 })} ر.س`;
    case 'currency_yer':
      return `${num.toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 2 })} ر.ي`;
    case 'currency_usd':
      return `$${num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    case 'percent':
      return `${(num * 100).toFixed(1)}%`;
    case 'number':
      return num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    default:
      return str;
  }
}

export function formatFormulaResultSmart(
  formula: string,
  calculated: string,
  data: Record<string, CellData>,
  explicitFormat?: CellData['format']
): string {
  if (explicitFormat && explicitFormat !== 'general' && explicitFormat !== 'text') {
    return formatCellValue(calculated, explicitFormat);
  }

  const num = parseStrictCellNumber(calculated);
  if (num === null) return calculated;

  // Inspect referenced cells in the formula to inherit comma/currency/decimal formatting cleanly
  const upper = formula.toUpperCase();
  const refAddrs = new Set<string>();
  const rangeMatches = upper.match(/[A-Z]+\d+:[A-Z]+\d+/g) || [];
  rangeMatches.forEach((rng) => {
    parseRange(rng).forEach((a) => refAddrs.add(a));
  });
  const singleMatches = upper.match(/\b[A-Z]+\d+\b/g) || [];
  singleMatches.forEach((a) => refAddrs.add(a));

  let inheritedFormat: CellData['format'] | undefined;
  let hasCommaFormattedRef = false;
  let hasTwoDecimalRef = false;

  refAddrs.forEach((addr) => {
    const refCell = data[addr];
    if (!refCell) return;
    if (!inheritedFormat && refCell.format && refCell.format !== 'general' && refCell.format !== 'text') {
      inheritedFormat = refCell.format;
    }
    const rawStr = String(refCell.value ?? '');
    if (/\d,\d{3}/.test(rawStr)) {
      hasCommaFormattedRef = true;
    }
    if (/\.\d{2}\b/.test(rawStr)) {
      hasTwoDecimalRef = true;
    }
  });

  if (inheritedFormat) {
    return formatCellValue(calculated, inheritedFormat);
  }

  const isAggregateFormula = /^=\s*(SUM|AVERAGE|AVG|MAX|MIN)\b/i.test(formula.trim());
  if (hasCommaFormattedRef || (isAggregateFormula && Math.abs(num) >= 1000)) {
    const isInt = Number.isInteger(num);
    const minFrac = hasTwoDecimalRef && !isInt ? 2 : hasTwoDecimalRef && Math.abs(num) < 1000 ? 2 : 0;
    return num.toLocaleString('en-US', {
      minimumFractionDigits: minFrac,
      maximumFractionDigits: 2,
    });
  }

  return calculated;
}

export function getExcelFormattedCellValue(cell: CellData | undefined, data: Record<string, CellData>): string {
  if (!cell) return '';
  if (cell.formula && cell.formula.startsWith('=')) {
    const calculated = evaluateFormula(cell.formula, data);
    return formatFormulaResultSmart(cell.formula, calculated, data, cell.format);
  }
  const raw = cell.value ?? cell.formattedValue ?? '';
  return formatCellValue(raw, cell.format);
}

export function getExcelPrintBounds(
  sheet: ExcelSheet,
  includeEmptyGrid: boolean = false
): { maxRow: number; maxCol: number; hasData: boolean } {
  if (includeEmptyGrid) {
    let maxRow = Math.max(sheet.rowCount || 15, 10);
    let maxCol = Math.max(sheet.colCount || 8, 6);
    Object.keys(sheet.data || {}).forEach((cellKey) => {
      const parsed = parseCellAddress(cellKey);
      if (parsed) {
        if (parsed.row > maxRow) maxRow = parsed.row;
        if (parsed.colIndex + 1 > maxCol) maxCol = parsed.colIndex + 1;
      }
    });
    return { maxRow, maxCol, hasData: Object.keys(sheet.data || {}).length > 0 };
  }

  let maxRow = 0;
  let maxCol = 0;

  Object.entries(sheet.data || {}).forEach(([cellKey, cell]) => {
    if (!cell) return;
    const hasText = Boolean(
      (cell.value && cell.value.toString().trim() !== '') ||
      (cell.formula && cell.formula.toString().trim() !== '') ||
      (cell.formattedValue && cell.formattedValue.toString().trim() !== '')
    );
    const hasVisualBox = Boolean(
      cell.bg ||
      cell.border ||
      (cell.borderStyle && cell.borderStyle !== 'none')
    );
    if (!hasText && !hasVisualBox) return;

    const parsed = parseCellAddress(cellKey);
    if (parsed) {
      if (parsed.row > maxRow) maxRow = parsed.row;
      if (parsed.colIndex + 1 > maxCol) maxCol = parsed.colIndex + 1;
    }
  });

  if (maxRow > 0 && sheet.merges && sheet.merges.length > 0) {
    sheet.merges.forEach((m) => {
      const s = parseCellAddress(m.start);
      const e = parseCellAddress(m.end);
      if (!s || !e) return;
      const minR = Math.min(s.row, e.row);
      const mMaxR = Math.max(s.row, e.row);
      const mMaxC = Math.max(s.colIndex, e.colIndex) + 1;
      if (minR <= maxRow) {
        if (mMaxR > maxRow) maxRow = mMaxR;
        if (mMaxC > maxCol) maxCol = mMaxC;
      }
    });
  }

  if (maxRow === 0 || maxCol === 0) {
    return { maxRow: Math.min(sheet.rowCount || 10, 10), maxCol: Math.min(sheet.colCount || 6, 6), hasData: false };
  }

  return { maxRow, maxCol, hasData: true };
}

export function getExcelMergesLookup(sheet: ExcelSheet): {
  masterMap: Map<string, { colspan: number; rowspan: number }>;
  coveredSet: Set<string>;
} {
  const masterMap = new Map<string, { colspan: number; rowspan: number }>();
  const coveredSet = new Set<string>();

  (sheet.merges || []).forEach((merge) => {
    const s = parseCellAddress(merge.start);
    const e = parseCellAddress(merge.end);
    if (!s || !e) return;
    const minCol = Math.min(s.colIndex, e.colIndex);
    const maxCol = Math.max(s.colIndex, e.colIndex);
    const minRow = Math.min(s.row, e.row);
    const maxRow = Math.max(s.row, e.row);
    const masterAddr = `${colIndexToLetter(minCol)}${minRow}`;
    masterMap.set(masterAddr, {
      colspan: maxCol - minCol + 1,
      rowspan: maxRow - minRow + 1,
    });
    for (let r = minRow; r <= maxRow; r++) {
      for (let c = minCol; c <= maxCol; c++) {
        const addr = `${colIndexToLetter(c)}${r}`;
        if (addr !== masterAddr) coveredSet.add(addr);
      }
    }
  });

  return { masterMap, coveredSet };
}

export function getExcelColumnWidthsPercent(
  sheet: ExcelSheet,
  maxCol: number,
  maxRow: number
): number[] {
  const weights: number[] = [];
  for (let c = 0; c < maxCol; c++) {
    const col = colIndexToLetter(c);
    const explicitW = sheet.colWidths?.[col];
    let defaultW = col === 'A' ? 60 : col === 'B' ? 240 : col === 'C' ? 170 : 135;

    // Also measure longest text in this column to prevent crushing narrow columns
    let maxTextLen = 0;
    for (let r = 1; r <= maxRow; r++) {
      const cell = sheet.data[`${col}${r}`];
      if (!cell) continue;
      const val = getExcelFormattedCellValue(cell, sheet.data);
      if (val.length > maxTextLen) maxTextLen = val.length;
    }
    const contentEstimate = maxTextLen > 0 ? Math.min(340, Math.max(54, maxTextLen * 7.5 + 24)) : defaultW;
    const finalW = explicitW ? Math.max(explicitW, Math.min(contentEstimate, explicitW * 1.35)) : Math.max(54, contentEstimate);
    weights.push(finalW);
  }

  const total = weights.reduce((sum, w) => sum + w, 0) || 1;
  return weights.map((w) => Math.round((w / total) * 10000) / 100);
}

export function extractCellFormat(cell?: CellData): Partial<CellData> {
  return {
    bold: Boolean(cell?.bold),
    italic: Boolean(cell?.italic),
    underline: Boolean(cell?.underline),
    strike: Boolean(cell?.strike),
    fontFamily: cell?.fontFamily,
    color: cell?.color,
    bg: cell?.bg,
    align: cell?.align,
    valign: cell?.valign,
    format: cell?.format,
    border: Boolean(cell?.border),
    borderStyle: cell?.borderStyle,
    borderColor: cell?.borderColor,
    wrapText: Boolean(cell?.wrapText),
    fontSize: cell?.fontSize,
    indent: cell?.indent,
    direction: cell?.direction,
  };
}

export function shiftFormulaReferences(formula: string, rowDelta: number, colDelta: number): string {
  if (!formula || !formula.startsWith('=')) return formula;
  return formula.replace(/(\$?)([A-Z]+)(\$?)(\d+)/g, (_match, colLock, colLetters, rowLock, rowDigits) => {
    const colIdx = letterToColIndex(colLetters);
    const rowNum = parseInt(rowDigits, 10);
    const nextColIdx = colLock ? colIdx : Math.max(0, colIdx + colDelta);
    const nextRow = rowLock ? rowNum : Math.max(1, rowNum + rowDelta);
    return `${colLock}${colIndexToLetter(nextColIdx)}${rowLock}${nextRow}`;
  });
}

const ARABIC_INDIC_DIGITS = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];

function normalizeDigits(str: string): { normalized: string; usesArabicIndic: boolean } {
  let usesArabicIndic = false;
  const normalized = str.replace(/[٠-٩]/g, (ch) => {
    usesArabicIndic = true;
    return String(ARABIC_INDIC_DIGITS.indexOf(ch));
  });
  return { normalized, usesArabicIndic };
}

function toArabicIndicDigits(str: string): string {
  return str.replace(/\d/g, (d) => ARABIC_INDIC_DIGITS[Number(d)] ?? d);
}

function generateSeriesValue(
  seedCells: Array<{ cell?: CellData; row: number; colIndex: number }>,
  stepOffset: number, // >= 1 forward/down/left, or <= -1 backward/up/right
  targetRow: number,
  targetColIndex: number
): { value: string; formula?: string; sourceCell?: CellData } {
  const n = seedCells.length;
  if (n === 0) return { value: '' };

  const direction = stepOffset >= 0 ? 1 : -1;
  const absStep = Math.abs(stepOffset); // 1, 2, 3...

  // Cycle formula references if seed is formula
  const refIdx = direction > 0 ? (absStep - 1) % n : (n - 1 - ((absStep - 1) % n));
  const refSeed = seedCells[refIdx];
  if (refSeed?.cell?.formula && refSeed.cell.formula.startsWith('=')) {
    return {
      value: '',
      formula: shiftFormulaReferences(
        refSeed.cell.formula,
        targetRow - refSeed.row,
        targetColIndex - refSeed.colIndex
      ),
      sourceCell: refSeed.cell,
    };
  }

  // Check pure numeric seeds (supporting Western & Arabic-Indic digits)
  const numericSeeds = seedCells.map((s) => {
    const raw = String(s.cell?.value ?? '').trim();
    if (!raw) return null;
    const { normalized, usesArabicIndic } = normalizeDigits(raw);
    const noCommas = normalized.replace(/,/g, '');
    if (!/^-?\d+(\.\d+)?$/.test(noCommas)) return null;
    const decimals = noCommas.includes('.') ? noCommas.split('.')[1].length : 0;
    return {
      num: parseFloat(noCommas),
      decimals,
      usesArabicIndic,
      hasCommas: normalized.includes(','),
    };
  });

  if (numericSeeds.every((item) => item !== null)) {
    const parsedNums = numericSeeds as NonNullable<(typeof numericSeeds)[number]>[];
    let delta = 1;
    if (n >= 2) {
      const diffs: number[] = [];
      for (let i = 1; i < parsedNums.length; i++) {
        diffs.push(parsedNums[i].num - parsedNums[i - 1].num);
      }
      const allEqual = diffs.every((d) => Math.abs(d - diffs[0]) < 1e-9);
      delta = allEqual ? diffs[0] : (parsedNums[n - 1].num - parsedNums[0].num) / (n - 1);
    }

    const base = direction > 0 ? parsedNums[n - 1].num : parsedNums[0].num;
    const nextNumRaw = base + direction * delta * absStep;
    const nextNum = Math.round(nextNumRaw * 1e10) / 1e10;
    const maxDecimals = Math.max(...parsedNums.map((p) => p.decimals));
    const useIndic = parsedNums[0].usesArabicIndic;

    let formatted = maxDecimals > 0 ? nextNum.toFixed(maxDecimals) : String(nextNum);
    if (parsedNums[0].hasCommas && !useIndic) {
      formatted = nextNum.toLocaleString('en-US', {
        minimumFractionDigits: maxDecimals,
        maximumFractionDigits: maxDecimals,
      });
    }
    if (useIndic) {
      formatted = toArabicIndicDigits(formatted);
    }
    return { value: formatted, sourceCell: refSeed.cell };
  }

  // Check ISO date YYYY-MM-DD
  const dateSeeds = seedCells.map((s) => {
    const raw = String(s.cell?.value ?? '').trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(raw)) return null;
    const ms = Date.parse(`${raw}T00:00:00Z`);
    return isNaN(ms) ? null : ms;
  });
  if (dateSeeds.every((d) => d !== null)) {
    const dates = dateSeeds as number[];
    const dayMs = 86400000;
    const stepDays = n >= 2 ? Math.round((dates[n - 1] - dates[0]) / ((n - 1) * dayMs)) : 1;
    const baseMs = direction > 0 ? dates[n - 1] : dates[0];
    const nextDate = new Date(baseMs + direction * stepDays * absStep * dayMs);
    const iso = nextDate.toISOString().slice(0, 10);
    return { value: iso, sourceCell: refSeed.cell };
  }

  // Check prefixed text with trailing number e.g. "بند 1", "رقم 05", "Item 1"
  const prefixSeeds = seedCells.map((s) => {
    const raw = String(s.cell?.value ?? '').trim();
    const { normalized, usesArabicIndic } = normalizeDigits(raw);
    const match = normalized.match(/^(.*?)(\d+)$/);
    if (!match) return null;
    return {
      prefix: match[1],
      numStr: match[2],
      num: parseInt(match[2], 10),
      usesArabicIndic,
    };
  });
  if (
    prefixSeeds.every((p) => p !== null) &&
    prefixSeeds.every((p) => p!.prefix === prefixSeeds[0]!.prefix)
  ) {
    const items = prefixSeeds as NonNullable<(typeof prefixSeeds)[number]>[];
    const step = n >= 2 ? items[n - 1].num - items[n - 2].num : 1;
    const base = direction > 0 ? items[n - 1].num : items[0].num;
    const nextInt = Math.max(0, base + direction * step * absStep);
    const padLen = items[0].numStr.length > 1 && items[0].numStr.startsWith('0') ? items[0].numStr.length : 0;
    let numText = padLen ? String(nextInt).padStart(padLen, '0') : String(nextInt);
    if (items[0].usesArabicIndic) {
      numText = toArabicIndicDigits(numText);
    }
    return { value: `${items[0].prefix}${numText}`, sourceCell: refSeed.cell };
  }

  // Fallback: cycle plain text values
  return {
    value: String(refSeed?.cell?.value ?? ''),
    sourceCell: refSeed?.cell,
  };
}

export function computeAutoFillUpdates(
  sheet: ExcelSheet,
  startRange: { start: string; end: string },
  targetAddr: string
): {
  updates: Record<string, Partial<CellData>>;
  finalRange: { start: string; end: string };
  previewLastValue: string;
} {
  const s = parseCellAddress(startRange.start);
  const e = parseCellAddress(startRange.end);
  const t = parseCellAddress(targetAddr);
  if (!s || !e || !t) {
    return { updates: {}, finalRange: startRange, previewLastValue: '' };
  }

  const seedMinCol = Math.min(s.colIndex, e.colIndex);
  const seedMaxCol = Math.max(s.colIndex, e.colIndex);
  const seedMinRow = Math.min(s.row, e.row);
  const seedMaxRow = Math.max(s.row, e.row);

  const vertDownDist = Math.max(0, t.row - seedMaxRow);
  const vertUpDist = Math.max(0, seedMinRow - t.row);
  const horizNextDist = Math.max(0, t.colIndex - seedMaxCol);
  const horizPrevDist = Math.max(0, seedMinCol - t.colIndex);

  const maxVert = Math.max(vertDownDist, vertUpDist);
  const maxHoriz = Math.max(horizNextDist, horizPrevDist);

  const updates: Record<string, Partial<CellData>> = {};
  let previewLastValue = '';

  if (maxVert === 0 && maxHoriz === 0) {
    return {
      updates,
      finalRange: {
        start: `${colIndexToLetter(seedMinCol)}${seedMinRow}`,
        end: `${colIndexToLetter(seedMaxCol)}${seedMaxRow}`,
      },
      previewLastValue: '',
    };
  }

  if (maxVert >= maxHoriz) {
    // Vertical auto-fill across seed columns
    const goingDown = vertDownDist >= vertUpDist;
    const finalMinRow = goingDown ? seedMinRow : Math.min(seedMinRow, t.row);
    const finalMaxRow = goingDown ? Math.max(seedMaxRow, t.row) : seedMaxRow;

    for (let c = seedMinCol; c <= seedMaxCol; c++) {
      const colLetter = colIndexToLetter(c);
      const seedCells: Array<{ cell?: CellData; row: number; colIndex: number }> = [];
      for (let r = seedMinRow; r <= seedMaxRow; r++) {
        seedCells.push({ cell: sheet.data[`${colLetter}${r}`], row: r, colIndex: c });
      }

      if (goingDown) {
        for (let r = seedMaxRow + 1; r <= t.row; r++) {
          const stepOffset = r - seedMaxRow;
          const res = generateSeriesValue(seedCells, stepOffset, r, c);
          const addr = `${colLetter}${r}`;
          updates[addr] = {
            ...(res.sourceCell ? extractCellFormat(res.sourceCell) : {}),
            value: res.value,
            formula: res.formula,
          };
          if (c === seedMaxCol) previewLastValue = res.formula || res.value;
        }
      } else {
        for (let r = seedMinRow - 1; r >= t.row; r--) {
          const stepOffset = r - seedMinRow; // negative
          const res = generateSeriesValue(seedCells, stepOffset, r, c);
          const addr = `${colLetter}${r}`;
          updates[addr] = {
            ...(res.sourceCell ? extractCellFormat(res.sourceCell) : {}),
            value: res.value,
            formula: res.formula,
          };
          if (c === seedMaxCol) previewLastValue = res.formula || res.value;
        }
      }
    }

    return {
      updates,
      finalRange: {
        start: `${colIndexToLetter(seedMinCol)}${finalMinRow}`,
        end: `${colIndexToLetter(seedMaxCol)}${finalMaxRow}`,
      },
      previewLastValue,
    };
  } else {
    // Horizontal auto-fill across seed rows
    const goingNext = horizNextDist >= horizPrevDist;
    const finalMinCol = goingNext ? seedMinCol : Math.min(seedMinCol, t.colIndex);
    const finalMaxCol = goingNext ? Math.max(seedMaxCol, t.colIndex) : seedMaxCol;

    for (let r = seedMinRow; r <= seedMaxRow; r++) {
      const seedCells: Array<{ cell?: CellData; row: number; colIndex: number }> = [];
      for (let c = seedMinCol; c <= seedMaxCol; c++) {
        seedCells.push({ cell: sheet.data[`${colIndexToLetter(c)}${r}`], row: r, colIndex: c });
      }

      if (goingNext) {
        for (let c = seedMaxCol + 1; c <= t.colIndex; c++) {
          const stepOffset = c - seedMaxCol;
          const res = generateSeriesValue(seedCells, stepOffset, r, c);
          const addr = `${colIndexToLetter(c)}${r}`;
          updates[addr] = {
            ...(res.sourceCell ? extractCellFormat(res.sourceCell) : {}),
            value: res.value,
            formula: res.formula,
          };
          if (r === seedMaxRow) previewLastValue = res.formula || res.value;
        }
      } else {
        for (let c = seedMinCol - 1; c >= t.colIndex; c--) {
          const stepOffset = c - seedMinCol; // negative
          const res = generateSeriesValue(seedCells, stepOffset, r, c);
          const addr = `${colIndexToLetter(c)}${r}`;
          updates[addr] = {
            ...(res.sourceCell ? extractCellFormat(res.sourceCell) : {}),
            value: res.value,
            formula: res.formula,
          };
          if (r === seedMaxRow) previewLastValue = res.formula || res.value;
        }
      }
    }

    return {
      updates,
      finalRange: {
        start: `${colIndexToLetter(finalMinCol)}${seedMinRow}`,
        end: `${colIndexToLetter(finalMaxCol)}${seedMaxRow}`,
      },
      previewLastValue,
    };
  }
}

export type AutoSumFunc = 'SUM' | 'AVERAGE' | 'COUNT' | 'MAX' | 'MIN';

function isCellPopulated(cell?: CellData): boolean {
  if (!cell) return false;
  return Boolean(
    (cell.value !== undefined && String(cell.value).trim() !== '') ||
    (cell.formula !== undefined && String(cell.formula).trim() !== '')
  );
}

function isCellNumericLike(cell?: CellData): boolean {
  if (!cell) return false;
  if (cell.formula && cell.formula.startsWith('=')) return true;
  const raw = String(cell.value ?? '').trim();
  if (!raw) return false;
  const { normalized } = normalizeDigits(raw);
  const stripped = normalized
    .replace(/ر\.س|ر\.ي|ريال|دولار|SAR|USD|YER|\$|%|,|،|\s/gi, '');
  return /^-?\d+(\.\d+)?$/.test(stripped);
}

export function computeAutoSumTarget(
  sheet: ExcelSheet,
  selectedCell: string,
  selectedRange?: { start: string; end: string } | null,
  funcName: AutoSumFunc = 'SUM'
): {
  targetCell: string;
  formula: string;
  updates: Record<string, Partial<CellData>>;
  requiredRowCount: number;
  requiredColCount: number;
} {
  const s = selectedRange?.start ? parseCellAddress(selectedRange.start) : null;
  const e = selectedRange?.end ? parseCellAddress(selectedRange.end) : null;
  const cur = parseCellAddress(selectedCell);

  const isMultiRange = Boolean(
    s &&
      e &&
      (s.colIndex !== e.colIndex || s.row !== e.row) &&
      (!cur ||
        (cur.colIndex >= Math.min(s.colIndex, e.colIndex) &&
          cur.colIndex <= Math.max(s.colIndex, e.colIndex) &&
          cur.row >= Math.min(s.row, e.row) &&
          cur.row <= Math.max(s.row, e.row)))
  );

  if (isMultiRange && s && e) {
    const minCol = Math.min(s.colIndex, e.colIndex);
    const maxCol = Math.max(s.colIndex, e.colIndex);
    const minRow = Math.min(s.row, e.row);
    const maxRow = Math.max(s.row, e.row);

    // Case 1: Single-column vertical selection
    if (minCol === maxCol) {
      const col = colIndexToLetter(minCol);
      let actualEndRow = minRow - 1;
      for (let r = minRow; r <= maxRow; r++) {
        if (isCellPopulated(sheet.data[`${col}${r}`])) {
          actualEndRow = r;
        }
      }

      let sourceStart = minRow;
      let sourceEnd = maxRow;
      let targetRow = maxRow + 1;

      if (actualEndRow < minRow) {
        // Completely empty vertical selection -> place formula in last selected cell
        sourceEnd = Math.max(minRow, maxRow - 1);
        targetRow = maxRow;
      } else if (actualEndRow < maxRow) {
        // Trailing empty cell(s) inside selection -> place formula right below data inside selection
        sourceEnd = actualEndRow;
        targetRow = actualEndRow + 1;
      }

      const formula = `=${funcName}(${col}${sourceStart}:${col}${sourceEnd})`;
      const targetCell = `${col}${targetRow}`;
      const existingTarget = sheet.data[targetCell];
      const sampleFormat = sheet.data[`${col}${sourceEnd}`]?.format;

      return {
        targetCell,
        formula,
        updates: {
          [targetCell]: {
            formula,
            value: '',
            ...(!existingTarget?.format && sampleFormat ? { format: sampleFormat } : {}),
            ...(existingTarget?.bold === undefined ? { bold: true } : {}),
          },
        },
        requiredRowCount: Math.max(sheet.rowCount, targetRow),
        requiredColCount: sheet.colCount,
      };
    }

    // Case 2: Single-row horizontal selection
    if (minRow === maxRow) {
      const row = minRow;
      let actualEndCol = minCol - 1;
      for (let c = minCol; c <= maxCol; c++) {
        if (isCellPopulated(sheet.data[`${colIndexToLetter(c)}${row}`])) {
          actualEndCol = c;
        }
      }

      let sourceStartCol = minCol;
      let sourceEndCol = maxCol;
      let targetCol = maxCol + 1;

      if (actualEndCol < minCol) {
        sourceEndCol = Math.max(minCol, maxCol - 1);
        targetCol = maxCol;
      } else if (actualEndCol < maxCol) {
        sourceEndCol = actualEndCol;
        targetCol = actualEndCol + 1;
      }

      const formula = `=${funcName}(${colIndexToLetter(sourceStartCol)}${row}:${colIndexToLetter(sourceEndCol)}${row})`;
      const targetCell = `${colIndexToLetter(targetCol)}${row}`;
      const existingTarget = sheet.data[targetCell];
      const sampleFormat = sheet.data[`${colIndexToLetter(sourceEndCol)}${row}`]?.format;

      return {
        targetCell,
        formula,
        updates: {
          [targetCell]: {
            formula,
            value: '',
            ...(!existingTarget?.format && sampleFormat ? { format: sampleFormat } : {}),
            ...(existingTarget?.bold === undefined ? { bold: true } : {}),
          },
        },
        requiredRowCount: sheet.rowCount,
        requiredColCount: Math.max(sheet.colCount, targetCol + 1),
      };
    }

    // Case 3: 2D multi-column & multi-row block selection
    let bottomRowPopulated = false;
    for (let c = minCol; c <= maxCol; c++) {
      if (isCellPopulated(sheet.data[`${colIndexToLetter(c)}${maxRow}`])) {
        bottomRowPopulated = true;
        break;
      }
    }
    const sourceEndRow = bottomRowPopulated ? maxRow : Math.max(minRow, maxRow - 1);
    const targetRow = bottomRowPopulated ? maxRow + 1 : maxRow;

    const updates: Record<string, Partial<CellData>> = {};
    let firstTargetCell = `${colIndexToLetter(minCol)}${targetRow}`;
    let firstFormula = `=${funcName}(${colIndexToLetter(minCol)}${minRow}:${colIndexToLetter(minCol)}${sourceEndRow})`;

    for (let c = minCol; c <= maxCol; c++) {
      const colLetter = colIndexToLetter(c);
      const hasAnyNumeric = Array.from({ length: sourceEndRow - minRow + 1 }, (_, i) => minRow + i).some((r) =>
        isCellNumericLike(sheet.data[`${colLetter}${r}`])
      );
      if (!hasAnyNumeric && c > minCol) continue;

      const formula = `=${funcName}(${colLetter}${minRow}:${colLetter}${sourceEndRow})`;
      const addr = `${colLetter}${targetRow}`;
      const existingTarget = sheet.data[addr];
      const sampleFormat = sheet.data[`${colLetter}${sourceEndRow}`]?.format;
      updates[addr] = {
        formula,
        value: '',
        ...(!existingTarget?.format && sampleFormat ? { format: sampleFormat } : {}),
        ...(existingTarget?.bold === undefined ? { bold: true } : {}),
      };
      if (Object.keys(updates).length === 1) {
        firstTargetCell = addr;
        firstFormula = formula;
      }
    }

    return {
      targetCell: firstTargetCell,
      formula: firstFormula,
      updates,
      requiredRowCount: Math.max(sheet.rowCount, targetRow),
      requiredColCount: sheet.colCount,
    };
  }

  // Case 4: Single cell selected -> detect contiguous numeric cells above or to the right (previous columns)
  const targetParsed = cur || { col: 'A', row: 1, colIndex: 0 };
  const targetCell = `${targetParsed.col}${targetParsed.row}`;

  // Scan upwards first
  let upEnd = targetParsed.row - 1;
  let upStart = upEnd;
  let foundUp = false;
  if (upEnd >= 1) {
    // Allow starting from immediately adjacent row up
    let r = upEnd;
    while (r >= 1 && isCellNumericLike(sheet.data[`${targetParsed.col}${r}`])) {
      foundUp = true;
      upStart = r;
      r--;
    }
  }

  let formula = '';
  let sampleFormat: CellData['format'] | undefined;

  if (foundUp) {
    formula = `=${funcName}(${targetParsed.col}${upStart}:${targetParsed.col}${upEnd})`;
    sampleFormat = sheet.data[`${targetParsed.col}${upEnd}`]?.format;
  } else if (targetParsed.colIndex > 0) {
    // Scan horizontally along previous columns on the same row
    const rightEnd = targetParsed.colIndex - 1;
    let rightStart = rightEnd;
    let foundSide = false;
    let c = rightEnd;
    while (c >= 0 && isCellNumericLike(sheet.data[`${colIndexToLetter(c)}${targetParsed.row}`])) {
      foundSide = true;
      rightStart = c;
      c--;
    }
    if (foundSide) {
      formula = `=${funcName}(${colIndexToLetter(rightStart)}${targetParsed.row}:${colIndexToLetter(rightEnd)}${targetParsed.row})`;
      sampleFormat = sheet.data[`${colIndexToLetter(rightEnd)}${targetParsed.row}`]?.format;
    }
  }

  if (!formula) {
    const fallbackEnd = Math.max(1, targetParsed.row - 1);
    formula =
      targetParsed.row > 1
        ? `=${funcName}(${targetParsed.col}1:${targetParsed.col}${fallbackEnd})`
        : `=${funcName}(A1:A10)`;
  }

  const existingTarget = sheet.data[targetCell];
  return {
    targetCell,
    formula,
    updates: {
      [targetCell]: {
        formula,
        value: '',
        ...(!existingTarget?.format && sampleFormat ? { format: sampleFormat } : {}),
        ...(existingTarget?.bold === undefined ? { bold: true } : {}),
      },
    },
    requiredRowCount: sheet.rowCount,
    requiredColCount: sheet.colCount,
  };
}

export const HANDWRITING_FONT_PROFILE_MAP: Record<string, { minLineSpacing: number; minWordSpacingPt: number }> = {
  'playpen sans arabic': { minLineSpacing: 1.65, minWordSpacingPt: 1.8 },
  'aref ruqaa': { minLineSpacing: 1.72, minWordSpacingPt: 2.0 },
  'aref ruqaa ink': { minLineSpacing: 1.75, minWordSpacingPt: 2.0 },
  'harmattan': { minLineSpacing: 1.62, minWordSpacingPt: 1.5 },
  'vibes': { minLineSpacing: 1.72, minWordSpacingPt: 1.8 },
  'lemonada': { minLineSpacing: 1.65, minWordSpacingPt: 1.6 },
  'marhey': { minLineSpacing: 1.65, minWordSpacingPt: 1.6 },
  'lateef': { minLineSpacing: 1.68, minWordSpacingPt: 1.6 },
  'gulzar': { minLineSpacing: 1.92, minWordSpacingPt: 2.2 },
  'noto nastaliq urdu': { minLineSpacing: 1.95, minWordSpacingPt: 2.2 },
  'caveat': { minLineSpacing: 1.65, minWordSpacingPt: 1.8 },
  'kalam': { minLineSpacing: 1.65, minWordSpacingPt: 1.8 },
  'reenie beanie': { minLineSpacing: 1.78, minWordSpacingPt: 2.4 },
  'homemade apple': { minLineSpacing: 1.85, minWordSpacingPt: 2.5 },
  'patrick hand': { minLineSpacing: 1.62, minWordSpacingPt: 1.6 },
  'shadows into light': { minLineSpacing: 1.68, minWordSpacingPt: 1.8 },
  'bad script': { minLineSpacing: 1.68, minWordSpacingPt: 1.8 },
  'dancing script': { minLineSpacing: 1.72, minWordSpacingPt: 2.0 },
  'indie flower': { minLineSpacing: 1.65, minWordSpacingPt: 1.8 },
  'yadawi': { minLineSpacing: 1.65, minWordSpacingPt: 1.8 },
  'adam script': { minLineSpacing: 1.72, minWordSpacingPt: 1.8 },
  'hasan enas': { minLineSpacing: 1.72, minWordSpacingPt: 2.0 },
};

export const HANDWRITING_FONT_CSS_SELECTORS = [
  'Playpen Sans Arabic',
  'Aref Ruqaa',
  'Aref Ruqaa Ink',
  'Harmattan',
  'Vibes',
  'Lemonada',
  'Marhey',
  'Caveat',
  'Kalam',
  'Reenie Beanie',
  'Homemade Apple',
  'Patrick Hand',
  'Shadows Into Light',
  'Bad Script',
  'Dancing Script',
  'Indie Flower',
  'Gulzar',
  'Noto Nastaliq Urdu',
] as const;

export function getHandwritingTypographyProfile(fontFamily?: string): {
  isHandwriting: boolean;
  minLineSpacing: number;
  minWordSpacingPt: number;
} {
  if (!fontFamily || !fontFamily.trim()) {
    return { isHandwriting: false, minLineSpacing: 1.15, minWordSpacingPt: 0 };
  }
  const primary = fontFamily
    .split(',')[0]
    .replace(/['"]/g, '')
    .trim()
    .toLowerCase();
  const profile = HANDWRITING_FONT_PROFILE_MAP[primary];
  if (profile) {
    return { isHandwriting: true, ...profile };
  }
  return { isHandwriting: false, minLineSpacing: 1.15, minWordSpacingPt: 0 };
}

export function isHandwritingFontFamily(fontFamily?: string): boolean {
  return getHandwritingTypographyProfile(fontFamily).isHandwriting;
}

const FONT_STACK_MAP: Record<string, string> = {
  'arial': "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  'calibri': "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  'tahoma': "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  'segoe ui': "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  'helvetica': "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  'helvetica neue': "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  'noto sans arabic': "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  'geeza pro': "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  'al-mohanad': "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  'almohanad': "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  'ae_almohanad': "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif",
  'simplified arabic': "'Noto Naskh Arabic', 'Cairo', 'Amiri', serif",
  'traditional arabic': "'Noto Naskh Arabic', 'Amiri', serif",
  'times new roman': "'Noto Naskh Arabic', 'Amiri', serif",
  'arabic typesetting': "'Noto Naskh Arabic', 'Amiri', serif",
  'sakkal majalla': "'Noto Naskh Arabic', 'Markazi Text', 'Amiri', serif",
  'andalus': "'Noto Naskh Arabic', 'Amiri', serif",
  'adobe arabic': "'Noto Naskh Arabic', 'Amiri', serif",
  'decotype naskh': "'Noto Naskh Arabic', 'Amiri', serif",
  'lotus': "'Noto Naskh Arabic', 'Amiri', serif",
  'courier new': "'Courier New', 'Cairo', monospace",
  'ibm plex sans arabic': "'IBM Plex Sans Arabic', 'Cairo', 'Tajawal', sans-serif",
  'readex pro': "'Readex Pro', 'Cairo', 'Tajawal', sans-serif",
  'markazi text': "'Markazi Text', 'Noto Naskh Arabic', 'Amiri', serif",
  'changa': "'Changa', 'Cairo', 'Tajawal', sans-serif",
  'mada': "'Mada', 'Cairo', 'Tajawal', sans-serif",
  'amiri': "'Amiri', 'Noto Naskh Arabic', serif",
  'amiri quran': "'Amiri Quran', 'Amiri', serif",
  'noto naskh arabic': "'Noto Naskh Arabic', 'Amiri', serif",
  'noto kufi arabic': "'Noto Kufi Arabic', 'Cairo', sans-serif",
  'cairo': "'Cairo', 'Tajawal', sans-serif",
  'tajawal': "'Tajawal', 'Cairo', sans-serif",
  'almarai': "'Almarai', 'Cairo', sans-serif",
  'el messiri': "'El Messiri', 'Cairo', sans-serif",
  'playpen sans arabic': "'Playpen Sans Arabic', 'Caveat', cursive",
  'aref ruqaa': "'Aref Ruqaa', 'Caveat', cursive, serif",
  'aref ruqaa ink': "'Aref Ruqaa Ink', 'Aref Ruqaa', 'Caveat', cursive, serif",
  'harmattan': "'Harmattan', 'Playpen Sans Arabic', cursive",
  'vibes': "'Vibes', 'Playpen Sans Arabic', 'Caveat', cursive",
  'lemonada': "'Lemonada', 'Playpen Sans Arabic', cursive",
  'caveat': "'Caveat', 'Playpen Sans Arabic', cursive",
  'kalam': "'Kalam', 'Playpen Sans Arabic', cursive",
  'reenie beanie': "'Reenie Beanie', 'Playpen Sans Arabic', cursive",
  'homemade apple': "'Homemade Apple', 'Playpen Sans Arabic', cursive",
  'patrick hand': "'Patrick Hand', 'Playpen Sans Arabic', cursive",
  'shadows into light': "'Shadows Into Light', 'Playpen Sans Arabic', cursive",
  'bad script': "'Bad Script', 'Playpen Sans Arabic', cursive",
  'dancing script': "'Dancing Script', 'Playpen Sans Arabic', cursive",
  'indie flower': "'Indie Flower', 'Playpen Sans Arabic', cursive",
  'reem kufi': "'Reem Kufi', 'Noto Kufi Arabic', sans-serif",
  'reem kufi ink': "'Reem Kufi Ink', 'Reem Kufi', sans-serif",
  'scheherazade new': "'Scheherazade New', 'Amiri', serif",
  'noto nastaliq urdu': "'Noto Nastaliq Urdu', 'Amiri', serif",
  'gulzar': "'Gulzar', 'Amiri', serif",
  'lateef': "'Lateef', 'Playpen Sans Arabic', cursive, serif",
  'rakkas': "'Rakkas', 'Amiri', serif",
  'marhey': "'Marhey', 'Playpen Sans Arabic', cursive, sans-serif",
  'greta text arabic': "'Greta Text Arabic', 'Markazi Text', 'Amiri', serif",
  '29lt bukra': "'29LT Bukra', 'Readex Pro', 'Cairo', sans-serif",
  '29lt adir': "'29LT Adir', 'IBM Plex Sans Arabic', 'Cairo', sans-serif",
  '29lt azer': "'29LT Azer', 'Tajawal', 'Cairo', sans-serif",
  'vazir': "'Vazir', 'Vazirmatn', 'Cairo', sans-serif",
  'yasmin': "'Yasmin', 'Markazi Text', 'Amiri', serif",
  'uthman': "'Uthman', 'Uthman Taha', 'Amiri Quran', 'Amiri', serif",
  'uthman taha': "'Uthman Taha', 'Uthman', 'Amiri Quran', 'Amiri', serif",
  'helvetica world': "'Helvetica World', 'IBM Plex Sans Arabic', 'Cairo', sans-serif",
  'yadawi': "'Playpen Sans Arabic', 'Aref Ruqaa', 'Vibes', cursive",
  'greta arabic condensed': "'Greta Arabic Condensed', 'Changa', 'Noto Kufi Arabic', sans-serif",
  'adam script': "'Vibes', 'Playpen Sans Arabic', 'Caveat', cursive",
  'afeesh': "'Afeesh', 'Lemonada', 'Marhey', cursive",
  'balabeloo': "'BALABELOO', 'Lemonada', 'Changa', sans-serif",
  'handset nastaliq urdu': "'Handset Nastaliq Urdu', 'Noto Nastaliq Urdu', 'Gulzar', serif",
  'harir': "'Harir', 'Tajawal', 'IBM Plex Sans Arabic', sans-serif",
  'hasan enas': "'Aref Ruqaa Ink', 'Aref Ruqaa', 'Playpen Sans Arabic', cursive",
  'hillary': "'HILLARY', 'Kufam', 'Changa', sans-serif",
  'hs gold': "'HS Gold', 'Kufam', 'Noto Kufi Arabic', sans-serif",
  'hs headline': "'HS Headline', 'Changa', 'Cairo', sans-serif",
  'maharah': "'Maharah', 'Readex Pro', 'Almarai', sans-serif",
  'makana': "'Makana', 'Cairo', 'Changa', sans-serif",
  'manchette': "'Manchette', 'Changa', 'Noto Kufi Arabic', sans-serif",
  'mango': "'Mango', 'Lalezar', 'Cairo', sans-serif",
  'miqdam': "'Miqdam', 'Kufam', 'Changa', sans-serif",
  'mizan': "'Mizan', 'IBM Plex Sans Arabic', 'Cairo', sans-serif",
  'mobtakar': "'Mobtakar', 'Lalezar', 'Reem Kufi', sans-serif",
  'modhesh': "'Modhesh', 'Lalezar', 'Changa', sans-serif",
  'mostaqbali': "'Mostaqbali', 'Kufam', 'Changa', sans-serif",
  'naghamah': "'Naghamah', 'Vibes', 'El Messiri', sans-serif",
  'wafir': "'Wafir', 'Amiri', 'Scheherazade New', serif",
  'wafir meshed': "'Wafir Meshed', 'Rakkas', 'Amiri', serif",
  'wahaj': "'Wahaj', 'Lalezar', 'El Messiri', sans-serif",
  'xb yas': "'XB Yas', 'Scheherazade New', 'Amiri', serif",
  'xm yekan': "'XM Yekan', 'Vazirmatn', 'IBM Plex Sans Arabic', sans-serif",
};

export function resolveFontStack(
  fontFamily?: string,
  defaultKind: 'excel' | 'word' = 'excel'
): string {
  const defaultStack =
    defaultKind === 'excel'
      ? "'Cairo', 'IBM Plex Sans Arabic', 'Tajawal', sans-serif"
      : "'Amiri', 'Noto Naskh Arabic', 'Cairo', serif";

  if (!fontFamily || !fontFamily.trim()) return defaultStack;

  const trimmed = fontFamily.trim();
  const primary = trimmed.split(',')[0].replace(/['"]/g, '').trim().toLowerCase();
  if (FONT_STACK_MAP[primary]) {
    return FONT_STACK_MAP[primary];
  }
  if (trimmed.includes(',')) {
    const lower = trimmed.toLowerCase();
    if (lower.includes('cairo') || lower.includes('amiri') || lower.includes('noto') || lower.includes('ibm plex') || lower.includes('playpen') || lower.includes('caveat')) {
      return trimmed;
    }
    return `${trimmed}, 'Noto Naskh Arabic', 'Cairo', sans-serif`;
  }
  return `'${primary.replace(/['"]/g, '')}', 'Noto Naskh Arabic', 'Cairo', sans-serif`;
}

export function normalizeHtmlFontFamilies(html: string): string {
  if (!html) return '';
  return html
    .replace(
      /font-family\s*:\s*(['"]?)(Traditional Arabic|Simplified Arabic|Sakkal Majalla|Arabic Typesetting|Andalus|Adobe Arabic|Geeza Pro|Calibri|Tahoma|Segoe UI|Times New Roman|Arial|Helvetica|Courier New)\1([^;"']*)/gi,
      (_m, _q, fontName, rest) => {
        const restClean = (rest || '').trim();
        if (restClean.length > 2 && /cairo|amiri|noto|tajawal|ibm plex/i.test(restClean)) {
          return `font-family: ${resolveFontStack(fontName, 'word')}`;
        }
        return `font-family: ${resolveFontStack(fontName, 'word')}`;
      }
    )
    .replace(
      /<font([^>]*)\sface=(['"])([^'"]+)\2([^>]*)>/gi,
      (_m, before, _q, faceName, after) => {
        const resolved = resolveFontStack(faceName, 'word').replace(/"/g, "'");
        return `<font${before} face="${faceName}" style="font-family: ${resolved};"${after}>`;
      }
    );
}

export function extractFontNamesFromHtml(html?: string): string[] {
  if (!html) return [];
  const names = new Set<string>();
  const pushStack = (rawStack: string) => {
    // Strip any trailing attribute quote/tag artifact if unclosed style lacked semicolon
    const cleanStack = rawStack.split(/["'](?=\s*(?:\/?>|\w+\s*=))/)[0];
    const parts = cleanStack.split(',');
    for (const part of parts) {
      const cleaned = part.replace(/['"!]|important/gi, '').trim();
      if (
        cleaned &&
        cleaned.length < 80 &&
        !/[=<>]/.test(cleaned) &&
        !/^(sans-serif|serif|monospace|cursive|fantasy|system-ui|inherit|initial|unset)$/i.test(cleaned)
      ) {
        names.add(cleaned);
      }
    }
  };

  // 1. Capture font-family inside double-quoted style="...font-family: 'Aref Ruqaa', serif;"
  const dblQuoteStyleRegex = /font-family\s*:\s*([^;"}<>]+)/gi;
  let match: RegExpExecArray | null;
  while ((match = dblQuoteStyleRegex.exec(html)) !== null) {
    pushStack(match[1]);
  }

  // 2. Capture font-family inside single-quoted style='...font-family: "Aref Ruqaa", serif;'
  const sglQuoteStyleRegex = /font-family\s*:\s*([^;'}<>]+)/gi;
  while ((match = sglQuoteStyleRegex.exec(html)) !== null) {
    pushStack(match[1]);
  }

  // 3. Capture legacy <font face="...">
  const fontFaceRegex = /<font[^>]*\sface=(['"])([^'"]+)\1/gi;
  while ((match = fontFaceRegex.exec(html)) !== null) {
    pushStack(match[2]);
  }

  return Array.from(names);
}

export function extractFontNamesFromSheet(sheet?: ExcelSheet): string[] {
  if (!sheet?.data) return [];
  const names = new Set<string>();
  Object.values(sheet.data).forEach((cell) => {
    if (cell?.fontFamily) {
      const primary = cell.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
      if (primary) names.add(primary);
    }
  });
  return Array.from(names);
}

export interface ExcelColNumericStats {
  min: number;
  max: number;
  count: number;
}

export function computeExcelColNumericStats(sheet: ExcelSheet): Record<string, ExcelColNumericStats> {
  const stats: Record<string, ExcelColNumericStats> = {};
  if (!sheet?.data) return stats;
  Object.entries(sheet.data).forEach(([addr, cell]) => {
    const parsed = parseCellAddress(addr);
    if (!parsed || !cell) return;
    const rawStr = cell.formula ? evaluateFormula(cell.formula, sheet.data) : (cell.value || '');
    const num = parseStrictCellNumber(rawStr);
    if (num !== null) {
      if (!stats[parsed.col]) {
        stats[parsed.col] = { min: num, max: num, count: 1 };
      } else {
        if (num < stats[parsed.col].min) stats[parsed.col].min = num;
        if (num > stats[parsed.col].max) stats[parsed.col].max = num;
        stats[parsed.col].count++;
      }
    }
  });
  return stats;
}

function interpolateRgb(color1: [number, number, number], color2: [number, number, number], factor: number): string {
  const r = Math.round(color1[0] + factor * (color2[0] - color1[0]));
  const g = Math.round(color1[1] + factor * (color2[1] - color1[1]));
  const b = Math.round(color1[2] + factor * (color2[2] - color1[2]));
  return `rgb(${r}, ${g}, ${b})`;
}

export function getExcelConditionalCellStyle(
  sheet: ExcelSheet,
  addr: string,
  cell: CellData | undefined,
  colNumericStats: Record<string, ExcelColNumericStats>
): { bg?: string; color?: string } {
  if (!sheet.conditionalRules || sheet.conditionalRules.length === 0) return {};
  const parsed = parseCellAddress(addr);
  if (!parsed) return {};

  const cellValStr = cell?.formula ? evaluateFormula(cell.formula, sheet.data) : (cell?.value || '');
  const num = parseStrictCellNumber(cellValStr);
  if (num === null) return {};

  for (const rule of sheet.conditionalRules) {
    if (rule.column && rule.column !== parsed.col) continue;

    if (rule.type === 'color_scale_green_yellow_red') {
      const stats = colNumericStats[parsed.col] || { min: 0, max: 100 };
      const range = stats.max - stats.min;
      if (range <= 0) return { bg: '#fef08a' };
      const ratio = Math.max(0, Math.min(1, (num - stats.min) / range));
      if (ratio < 0.5) {
        return { bg: interpolateRgb([254, 202, 202], [254, 240, 138], ratio / 0.5), color: '#7f1d1d' };
      }
      return { bg: interpolateRgb([254, 240, 138], [187, 247, 208], (ratio - 0.5) / 0.5), color: '#14532d' };
    } else if (rule.type === 'color_scale_red_yellow_green') {
      const stats = colNumericStats[parsed.col] || { min: 0, max: 100 };
      const range = stats.max - stats.min;
      if (range <= 0) return { bg: '#fef08a' };
      const ratio = Math.max(0, Math.min(1, (num - stats.min) / range));
      if (ratio < 0.5) {
        return { bg: interpolateRgb([187, 247, 208], [254, 240, 138], ratio / 0.5), color: '#14532d' };
      }
      return { bg: interpolateRgb([254, 240, 138], [254, 202, 202], (ratio - 0.5) / 0.5), color: '#7f1d1d' };
    } else if (rule.type === 'color_scale_blue_white') {
      const stats = colNumericStats[parsed.col] || { min: 0, max: 100 };
      const range = stats.max - stats.min;
      const ratio = range <= 0 ? 0.5 : Math.max(0, Math.min(1, (num - stats.min) / range));
      return { bg: interpolateRgb([239, 246, 255], [147, 197, 253], ratio), color: '#1e3a8a' };
    } else if (rule.type === 'color_scale_emerald_light') {
      const stats = colNumericStats[parsed.col] || { min: 0, max: 100 };
      const range = stats.max - stats.min;
      const ratio = range <= 0 ? 0.5 : Math.max(0, Math.min(1, (num - stats.min) / range));
      return { bg: interpolateRgb([240, 253, 244], [134, 239, 172], ratio), color: '#064e3b' };
    } else if (rule.type === 'greater_than') {
      const threshold = rule.threshold ?? 0;
      if (num > threshold) {
        return { bg: rule.highlightBg || '#dcfce7', color: rule.highlightColor || '#166534' };
      }
    } else if (rule.type === 'less_than') {
      const threshold = rule.threshold ?? 0;
      if (num < threshold) {
        return { bg: rule.highlightBg || '#fee2e2', color: rule.highlightColor || '#991b1b' };
      }
    } else if (rule.type === 'highlight_positive') {
      if (num > 0) return { bg: '#dcfce7', color: '#166534' };
    } else if (rule.type === 'highlight_negative') {
      if (num < 0) return { bg: '#fee2e2', color: '#991b1b' };
    }
  }
  return {};
}

export function getExcelCellTextDecoration(cell?: CellData): string {
  const parts: string[] = [];
  if (cell?.underline) parts.push('underline');
  if (cell?.strike) parts.push('line-through');
  return parts.length > 0 ? parts.join(' ') : 'none';
}

export function getExcelCellDefaultAlign(
  cell: CellData | undefined,
  displayVal: string,
  isMerged: boolean
): 'left' | 'center' | 'right' {
  if (cell?.align === 'left' || cell?.align === 'center' || cell?.align === 'right') {
    return cell.align;
  }
  if (isMerged) return 'center';
  if (/^[\d٠-٩,.\s-]+/.test(displayVal)) return 'left';
  return 'right';
}

export function getExcelScaledCellFontSizePt(cell: CellData | undefined, baseTableFontPt: number): number {
  const cellPt = cell?.fontSize && cell.fontSize > 0 ? cell.fontSize : 11;
  return Math.max(6.5, Math.round((cellPt * (baseTableFontPt / 11)) * 10) / 10);
}

export function getExcelScaledRowHeightPx(sheet: ExcelSheet, rowNum: number, scaleFactor = 0.78): number {
  const rawH = sheet.rowHeights?.[rowNum] || 32;
  return Math.max(22, Math.round(rawH * scaleFactor));
}


