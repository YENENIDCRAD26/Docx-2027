/**
 * Comprehensive Word Table Manipulation, Matrix Merge/Split,
 * Borders, Shading, Alignment, AutoFit & Proportional Resizing Utilities.
 */

export type TableHAlign = 'right' | 'center' | 'left' | 'justify';
export type TableVAlign = 'top' | 'middle' | 'bottom';
export type TableBorderLineStyle = 'solid' | 'dashed' | 'dotted' | 'double' | 'none';
export type TableAutoFitMode = 'fixed' | 'contents' | 'window';

export interface ActiveWordTableFormatState {
  isSelected: boolean;
  rowCount: number;
  colCount: number;
  currentRowIdx: number;
  currentColIdx: number;
  selectedCellCount: number;
  canMerge: boolean;
  canSplitCell: boolean;
  canSplitTable: boolean;
  hAlign: TableHAlign;
  vAlign: TableVAlign;
  textDirection: 'horizontal' | 'vertical';
  tableDirection: 'rtl' | 'ltr';
  autoFitMode: TableAutoFitMode;
  widthPx: number;
  heightPx: number;
  cellBgColor: string;
  borderStyle: TableBorderLineStyle;
  borderColor: string;
  borderWidth: string;
  cellSelectionMode: boolean;
}

export const DEFAULT_TABLE_FORMAT_STATE: ActiveWordTableFormatState = {
  isSelected: false,
  rowCount: 0,
  colCount: 0,
  currentRowIdx: 0,
  currentColIdx: 0,
  selectedCellCount: 0,
  canMerge: false,
  canSplitCell: false,
  canSplitTable: false,
  hAlign: 'right',
  vAlign: 'middle',
  textDirection: 'horizontal',
  tableDirection: 'rtl',
  autoFitMode: 'window',
  widthPx: 0,
  heightPx: 0,
  cellBgColor: '#ffffff',
  borderStyle: 'solid',
  borderColor: '#cbd5e1',
  borderWidth: '1px',
  cellSelectionMode: false,
};

export interface TableStylePreset {
  id: string;
  label: string;
  headerBg: string;
  headerColor: string;
  evenRowBg: string;
  oddRowBg: string;
  borderColor: string;
  borderWidth: string;
  outsideOnlyHorizontal?: boolean;
}

export const WORD_TABLE_STYLE_PRESETS: TableStylePreset[] = [
  {
    id: 'official-navy',
    label: 'رسمي أزرق',
    headerBg: '#1e3a8a',
    headerColor: '#ffffff',
    evenRowBg: '#eff6ff',
    oddRowBg: '#ffffff',
    borderColor: '#93c5fd',
    borderWidth: '1px',
  },
  {
    id: 'classic-slate',
    label: 'رمادي كلاسيكي',
    headerBg: '#334155',
    headerColor: '#ffffff',
    evenRowBg: '#f8fafc',
    oddRowBg: '#ffffff',
    borderColor: '#cbd5e1',
    borderWidth: '1px',
  },
  {
    id: 'royal-gold',
    label: 'ذهبي رسمي',
    headerBg: '#b45309',
    headerColor: '#ffffff',
    evenRowBg: '#fffbeb',
    oddRowBg: '#ffffff',
    borderColor: '#f59e0b',
    borderWidth: '1px',
  },
  {
    id: 'emerald-formal',
    label: 'أخضر زمردي',
    headerBg: '#065f46',
    headerColor: '#ffffff',
    evenRowBg: '#ecfdf5',
    oddRowBg: '#ffffff',
    borderColor: '#6ee7b7',
    borderWidth: '1px',
  },
  {
    id: 'judicial-black',
    label: 'أسود قضائي',
    headerBg: '#f1f5f9',
    headerColor: '#0f172a',
    evenRowBg: '#ffffff',
    oddRowBg: '#ffffff',
    borderColor: '#0f172a',
    borderWidth: '1.5px',
  },
  {
    id: 'minimal-clean',
    label: 'بسيط أنيق',
    headerBg: '#f8fafc',
    headerColor: '#0f172a',
    evenRowBg: '#ffffff',
    oddRowBg: '#ffffff',
    borderColor: '#94a3b8',
    borderWidth: '1px',
    outsideOnlyHorizontal: true,
  },
];

export interface CellMatrixEntry {
  cell: HTMLTableCellElement;
  r1: number;
  r2: number;
  c1: number;
  c2: number;
}

export interface TableMatrixResult {
  grid: Array<Array<HTMLTableCellElement | null>>;
  coords: Map<HTMLTableCellElement, CellMatrixEntry>;
  rowCount: number;
  colCount: number;
}

export function buildTableCellMatrix(table: HTMLTableElement): TableMatrixResult {
  const rows = Array.from(table.rows);
  const grid: Array<Array<HTMLTableCellElement | null>> = rows.map(() => []);
  const coords = new Map<HTMLTableCellElement, CellMatrixEntry>();
  let maxCols = 0;

  for (let r = 0; r < rows.length; r++) {
    const rowCells = Array.from(rows[r].cells);
    let cCursor = 0;
    for (const cell of rowCells) {
      while (grid[r][cCursor]) cCursor++;
      const rowSpan = Math.max(1, cell.rowSpan || 1);
      const colSpan = Math.max(1, cell.colSpan || 1);
      for (let dr = 0; dr < rowSpan; dr++) {
        if (!grid[r + dr]) grid[r + dr] = [];
        for (let dc = 0; dc < colSpan; dc++) {
          grid[r + dr][cCursor + dc] = cell;
        }
      }
      coords.set(cell, {
        cell,
        r1: r,
        r2: r + rowSpan - 1,
        c1: cCursor,
        c2: cCursor + colSpan - 1,
      });
      maxCols = Math.max(maxCols, cCursor + colSpan);
      cCursor += colSpan;
    }
  }

  for (let r = 0; r < grid.length; r++) {
    for (let c = 0; c < maxCols; c++) {
      if (grid[r][c] === undefined) grid[r][c] = null;
    }
  }

  return { grid, coords, rowCount: rows.length, colCount: maxCols };
}

export function getSelectedCellsInTable(
  table: HTMLTableElement | null,
  activeCell: HTMLTableCellElement | null,
  explicitCells: HTMLTableCellElement[]
): HTMLTableCellElement[] {
  if (!table) return [];
  const validExplicit = explicitCells.filter((c) => table.contains(c));
  if (validExplicit.length > 0) return validExplicit;

  // Check native window Selection for multi-cell highlight inside table
  try {
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
      const range = sel.getRangeAt(0);
      const allCells = Array.from(table.querySelectorAll('td, th')) as HTMLTableCellElement[];
      const hit = allCells.filter((c) => {
        try {
          return range.intersectsNode(c);
        } catch {
          return false;
        }
      });
      if (hit.length > 1) return hit;
    }
  } catch {}

  return activeCell && table.contains(activeCell) ? [activeCell] : [];
}

export function readTableFormatStateFromElements(
  table: HTMLTableElement | null,
  activeCell: HTMLTableCellElement | null,
  explicitCells: HTMLTableCellElement[],
  cellSelectionMode: boolean
): ActiveWordTableFormatState {
  if (!table || !table.isConnected) {
    return { ...DEFAULT_TABLE_FORMAT_STATE };
  }

  const rows = Array.from(table.rows);
  const rowCount = rows.length;
  const colCount = rows[0]?.cells.length || 0;
  const activeRow = activeCell?.parentElement as HTMLTableRowElement | null;
  const currentRowIdx = activeRow ? Math.max(0, rows.indexOf(activeRow)) : 0;
  const currentColIdx = activeCell ? Math.max(0, activeCell.cellIndex) : 0;

  const selectedCells = getSelectedCellsInTable(table, activeCell, explicitCells);
  const refCell = activeCell || selectedCells[0] || (rows[0]?.cells[0] as HTMLTableCellElement | undefined) || null;

  const csTable = window.getComputedStyle(table);
  const csCell = refCell ? window.getComputedStyle(refCell) : null;
  const rect = table.getBoundingClientRect();

  const rawAlign = refCell?.style.textAlign || csCell?.textAlign || 'right';
  const hAlign: TableHAlign =
    rawAlign === 'center' || rawAlign === 'left' || rawAlign === 'justify' ? rawAlign : 'right';

  const rawVAlign = refCell?.style.verticalAlign || csCell?.verticalAlign || 'middle';
  const vAlign: TableVAlign =
    rawVAlign === 'top' || rawVAlign === 'bottom' ? rawVAlign : 'middle';

  const writingMode = refCell?.style.writingMode || csCell?.writingMode || 'horizontal-tb';
  const textDirection: 'horizontal' | 'vertical' = writingMode.startsWith('vertical') ? 'vertical' : 'horizontal';

  const dirAttr = (table.getAttribute('dir') || csTable.direction || 'rtl').toLowerCase();
  const tableDirection: 'rtl' | 'ltr' = dirAttr === 'ltr' ? 'ltr' : 'rtl';

  const autoFitAttr = table.getAttribute('data-autofit');
  const autoFitMode: TableAutoFitMode =
    autoFitAttr === 'contents'
      ? 'contents'
      : table.style.width === '100%' || !table.style.width
      ? 'window'
      : 'fixed';

  const rawBorderStyle = (refCell?.style.borderTopStyle || table.style.borderTopStyle || 'solid') as TableBorderLineStyle;
  const borderStyle: TableBorderLineStyle =
    ['solid', 'dashed', 'dotted', 'double', 'none'].includes(rawBorderStyle) ? rawBorderStyle : 'solid';

  return {
    isSelected: true,
    rowCount,
    colCount,
    currentRowIdx,
    currentColIdx,
    selectedCellCount: selectedCells.length,
    canMerge: selectedCells.length > 1 || Boolean(refCell && (refCell.nextElementSibling || (activeRow && activeRow.nextElementSibling))),
    canSplitCell: Boolean(refCell),
    canSplitTable: rowCount > 1,
    hAlign,
    vAlign,
    textDirection,
    tableDirection,
    autoFitMode,
    widthPx: Math.round(rect.width),
    heightPx: Math.round(rect.height),
    cellBgColor: refCell?.style.backgroundColor || '#ffffff',
    borderStyle,
    borderColor: refCell?.style.borderColor || table.style.borderColor || '#cbd5e1',
    borderWidth: refCell?.style.borderWidth || table.style.borderWidth || '1px',
    cellSelectionMode,
  };
}

export function mergeTableCells(
  table: HTMLTableElement,
  cellsToMerge: HTMLTableCellElement[]
): HTMLTableCellElement | null {
  if (cellsToMerge.length < 2) return null;
  const { grid, coords, rowCount, colCount } = buildTableCellMatrix(table);

  let minR = Infinity;
  let maxR = -1;
  let minC = Infinity;
  let maxC = -1;
  for (const cell of cellsToMerge) {
    const info = coords.get(cell);
    if (!info) continue;
    minR = Math.min(minR, info.r1);
    maxR = Math.max(maxR, info.r2);
    minC = Math.min(minC, info.c1);
    maxC = Math.max(maxC, info.c2);
  }
  if (minR > maxR || minC > maxC || minR < 0 || maxR >= rowCount || maxC >= colCount) {
    return null;
  }

  // Expand bounding box to include any overlapping merged cells cleanly
  let changed = true;
  while (changed) {
    changed = false;
    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        const cell = grid[r]?.[c];
        if (!cell) continue;
        const info = coords.get(cell);
        if (!info) continue;
        if (info.r1 < minR) { minR = info.r1; changed = true; }
        if (info.r2 > maxR) { maxR = info.r2; changed = true; }
        if (info.c1 < minC) { minC = info.c1; changed = true; }
        if (info.c2 > maxC) { maxC = info.c2; changed = true; }
      }
    }
  }

  const master = grid[minR]?.[minC];
  if (!master) return null;

  const uniqueOthers: HTMLTableCellElement[] = [];
  const seen = new Set<HTMLTableCellElement>([master]);
  for (let r = minR; r <= maxR; r++) {
    for (let c = minC; c <= maxC; c++) {
      const cell = grid[r]?.[c];
      if (cell && !seen.has(cell)) {
        seen.add(cell);
        uniqueOthers.push(cell);
      }
    }
  }

  if (uniqueOthers.length === 0) return master;

  const parts: string[] = [];
  const masterHtml = master.innerHTML.trim();
  if (masterHtml && masterHtml !== '<br>') parts.push(masterHtml);
  for (const other of uniqueOthers) {
    const html = other.innerHTML.trim();
    if (html && html !== '<br>') parts.push(html);
    other.remove();
  }

  master.innerHTML = parts.length > 0 ? parts.join(' ') : '<br>';
  master.rowSpan = maxR - minR + 1;
  master.colSpan = maxC - minC + 1;

  // Clean up any empty rows left behind
  Array.from(table.rows).forEach((tr) => {
    if (tr.cells.length === 0) {
      tr.remove();
    }
  });

  return master;
}

export function splitTableCell(
  table: HTMLTableElement,
  cell: HTMLTableCellElement,
  targetRows: number,
  targetCols: number
): HTMLTableCellElement | null {
  const rowsWanted = Math.max(1, Math.min(6, Math.round(targetRows)));
  const colsWanted = Math.max(1, Math.min(6, Math.round(targetCols)));
  const parentRow = cell.parentElement as HTMLTableRowElement | null;
  if (!parentRow) return null;

  const curColSpan = Math.max(1, cell.colSpan || 1);
  const curRowSpan = Math.max(1, cell.rowSpan || 1);

  const cellStyleCss = cell.getAttribute('style') || 'border: 1px solid #cbd5e1; padding: 8px; text-align: right;';

  const createSiblingCell = (tag: 'td' | 'th' = cell.tagName === 'TH' ? 'th' : 'td') => {
    const nc = document.createElement(tag);
    nc.setAttribute('style', cellStyleCss);
    nc.style.width = '';
    nc.innerHTML = '<br>';
    return nc;
  };

  // 1. If splitting columns beyond current colSpan, expand colSpan on other rows so grid stays rectangular
  if (colsWanted > 1) {
    if (curColSpan >= colsWanted) {
      // Split within existing merged colSpan
      const baseSpan = Math.floor(curColSpan / colsWanted);
      const extra = curColSpan % colsWanted;
      cell.colSpan = baseSpan + (extra > 0 ? 1 : 0);
      let refNode: ChildNode | null = cell.nextSibling;
      for (let c = 1; c < colsWanted; c++) {
        const nc = createSiblingCell();
        const span = baseSpan + (c < extra ? 1 : 0);
        if (span > 1) nc.colSpan = span;
        parentRow.insertBefore(nc, refNode);
        refNode = nc.nextSibling;
      }
    } else {
      // Add (colsWanted - curColSpan) extra columns inside this column band across other rows
      const extraCols = colsWanted - curColSpan;
      const { grid, coords } = buildTableCellMatrix(table);
      const info = coords.get(cell);
      const targetColStart = info ? info.c1 : cell.cellIndex;
      const handledOtherCells = new Set<HTMLTableCellElement>([cell]);

      for (let r = 0; r < table.rows.length; r++) {
        if (r === info?.r1) continue;
        const hitCell = grid[r]?.[targetColStart];
        if (hitCell && !handledOtherCells.has(hitCell)) {
          handledOtherCells.add(hitCell);
          hitCell.colSpan = Math.max(1, hitCell.colSpan || 1) + extraCols;
        }
      }

      cell.colSpan = 1;
      let refNode: ChildNode | null = cell.nextSibling;
      for (let c = 1; c < colsWanted; c++) {
        const nc = createSiblingCell();
        parentRow.insertBefore(nc, refNode);
        refNode = nc.nextSibling;
      }
    }
  }

  // 2. Split rows cleanly
  if (rowsWanted > 1) {
    if (curRowSpan >= rowsWanted) {
      const rowIdx = Array.from(table.rows).indexOf(parentRow);
      cell.rowSpan = 1;
      for (let rOffset = 1; rOffset < rowsWanted; rOffset++) {
        const targetTr = table.rows[rowIdx + rOffset];
        if (targetTr) {
          for (let c = 0; c < colsWanted; c++) {
            const nc = createSiblingCell('td');
            const insertIdx = Math.min(cell.cellIndex, targetTr.cells.length);
            targetTr.insertBefore(nc, targetTr.cells[insertIdx] || null);
          }
        }
      }
    } else {
      // Insert (rowsWanted - 1) new sub-rows right below parentRow and increase rowSpan of sibling cells in parentRow
      const { grid, coords } = buildTableCellMatrix(table);
      const info = coords.get(cell);
      const extraRows = rowsWanted - curRowSpan;
      const anchorCells: HTMLTableCellElement[] = [];
      const rowCells = Array.from(parentRow.cells);
      const startIdx = rowCells.indexOf(cell);

      // Cells belonging to this split cell in parentRow (including columns just split above)
      for (let k = startIdx; k < Math.min(rowCells.length, startIdx + colsWanted); k++) {
        anchorCells.push(rowCells[k]);
      }
      const anchorSet = new Set(anchorCells);

      // Expand rowSpan on all OTHER cells in parentRow (or spanning into parentRow)
      if (info) {
        const seenOther = new Set<HTMLTableCellElement>();
        for (let c = 0; c < (grid[info.r1]?.length || 0); c++) {
          const gc = grid[info.r1][c];
          if (gc && !anchorSet.has(gc) && !seenOther.has(gc)) {
            seenOther.add(gc);
            gc.rowSpan = Math.max(1, gc.rowSpan || 1) + extraRows;
          }
        }
      }

      cell.rowSpan = 1;
      let insertAfterRow: HTMLTableRowElement = parentRow;
      for (let r = 1; r < rowsWanted; r++) {
        const newTr = document.createElement('tr');
        for (let c = 0; c < colsWanted; c++) {
          newTr.appendChild(createSiblingCell('td'));
        }
        insertAfterRow.parentNode?.insertBefore(newTr, insertAfterRow.nextSibling);
        insertAfterRow = newTr;
      }
    }
  }

  return cell;
}

export function splitTableAtRow(
  table: HTMLTableElement,
  splitRow: HTMLTableRowElement
): { secondTable: HTMLTableElement; spacer: HTMLParagraphElement } | null {
  const allRows = Array.from(table.rows);
  const splitIdx = allRows.indexOf(splitRow);
  if (splitIdx <= 0) {
    // If on the very first row and more than 1 row exists, split after row 0
    if (allRows.length <= 1) return null;
  }
  const effectiveIdx = splitIdx <= 0 ? 1 : splitIdx;
  const rowsToMove = allRows.slice(effectiveIdx);
  if (rowsToMove.length === 0) return null;

  const secondTable = table.cloneNode(false) as HTMLTableElement;
  const secondBody = document.createElement('tbody');
  rowsToMove.forEach((tr) => {
    // Normalize any rowSpan that extended across the split boundary
    Array.from(tr.cells).forEach((c) => {
      if ((c.rowSpan || 1) > rowsToMove.length) {
        c.rowSpan = rowsToMove.length;
      }
    });
    secondBody.appendChild(tr);
  });
  secondTable.appendChild(secondBody);

  // Also clamp any rowSpan in first table that exceeded remaining rows
  const remainingRows = Array.from(table.rows);
  remainingRows.forEach((tr, rIdx) => {
    const maxSpan = remainingRows.length - rIdx;
    Array.from(tr.cells).forEach((c) => {
      if ((c.rowSpan || 1) > maxSpan) c.rowSpan = maxSpan;
    });
  });

  const spacer = document.createElement('p');
  spacer.setAttribute('dir', 'rtl');
  spacer.innerHTML = '<br>';

  if (table.parentNode) {
    table.parentNode.insertBefore(spacer, table.nextSibling);
    table.parentNode.insertBefore(secondTable, spacer.nextSibling);
  }

  return { secondTable, spacer };
}

export function applyTableStylePreset(table: HTMLTableElement, presetId: string): void {
  const preset = WORD_TABLE_STYLE_PRESETS.find((p) => p.id === presetId);
  if (!preset) return;

  table.style.borderCollapse = 'collapse';
  table.setAttribute('data-table-style', presetId);

  const rows = Array.from(table.rows);
  rows.forEach((row, rIdx) => {
    const isHeader = rIdx === 0;
    const isEven = rIdx > 0 && rIdx % 2 === 1;
    const bg = isHeader ? preset.headerBg : isEven ? preset.evenRowBg : preset.oddRowBg;
    row.style.backgroundColor = bg;

    Array.from(row.cells).forEach((cell) => {
      cell.style.backgroundColor = bg;
      cell.style.color = isHeader ? preset.headerColor : '#0f172a';
      cell.style.fontWeight = isHeader ? 'bold' : 'normal';

      if (preset.outsideOnlyHorizontal) {
        cell.style.borderLeft = 'none';
        cell.style.borderRight = 'none';
        cell.style.borderTop = rIdx === 0 ? `2px solid ${preset.borderColor}` : '1px solid #e2e8f0';
        cell.style.borderBottom =
          rIdx === 0
            ? `2px solid ${preset.borderColor}`
            : rIdx === rows.length - 1
            ? `2px solid ${preset.borderColor}`
            : '1px solid #e2e8f0';
      } else {
        cell.style.border = `${preset.borderWidth} solid ${preset.borderColor}`;
      }
    });
  });

  if (preset.outsideOnlyHorizontal) {
    table.style.border = 'none';
    table.style.borderTop = `2px solid ${preset.borderColor}`;
    table.style.borderBottom = `2px solid ${preset.borderColor}`;
  } else {
    table.style.border = `${preset.borderWidth} solid ${preset.borderColor}`;
  }
}

export function applyTableShading(
  table: HTMLTableElement,
  activeCell: HTMLTableCellElement | null,
  selectedCells: HTMLTableCellElement[],
  target: 'cell' | 'row' | 'header' | 'table' | 'evenRows',
  color: string
): void {
  const bg = color === 'transparent' ? 'transparent' : color;
  const rows = Array.from(table.rows);

  const isDarkBg = (() => {
    if (!color || color === 'transparent' || !color.startsWith('#')) return false;
    const hex = color.slice(1);
    if (hex.length !== 6) return false;
    const r = parseInt(hex.slice(0, 2), 16);
    const g = parseInt(hex.slice(2, 4), 16);
    const b = parseInt(hex.slice(4, 6), 16);
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255 < 0.45;
  })();

  const paintCell = (cell: HTMLTableCellElement) => {
    cell.style.backgroundColor = bg;
    if (bg !== 'transparent') {
      cell.style.color = isDarkBg ? '#ffffff' : '#0f172a';
    }
  };

  if (target === 'cell') {
    const targets = selectedCells.length > 0 ? selectedCells : activeCell ? [activeCell] : [];
    targets.forEach(paintCell);
  } else if (target === 'row') {
    const tr = activeCell?.parentElement as HTMLTableRowElement | null;
    if (tr) {
      Array.from(tr.cells).forEach(paintCell);
    }
  } else if (target === 'header') {
    const headerRow = rows[0];
    if (headerRow) {
      Array.from(headerRow.cells).forEach((c) => {
        paintCell(c);
        c.style.fontWeight = 'bold';
      });
    }
  } else if (target === 'evenRows') {
    rows.forEach((tr, idx) => {
      if (idx % 2 === 1) {
        Array.from(tr.cells).forEach(paintCell);
      }
    });
  } else {
    rows.forEach((tr) => {
      Array.from(tr.cells).forEach(paintCell);
    });
  }
}

export function applyTableCellAlignment(
  table: HTMLTableElement,
  activeCell: HTMLTableCellElement | null,
  selectedCells: HTMLTableCellElement[],
  hAlign?: TableHAlign,
  vAlign?: TableVAlign
): void {
  const targets =
    selectedCells.length > 0
      ? selectedCells
      : activeCell
      ? [activeCell]
      : (Array.from(table.querySelectorAll('td, th')) as HTMLTableCellElement[]);

  targets.forEach((cell) => {
    if (hAlign) cell.style.textAlign = hAlign;
    if (vAlign) cell.style.verticalAlign = vAlign;
  });
}

export function applyTableTextDirection(
  table: HTMLTableElement,
  activeCell: HTMLTableCellElement | null,
  selectedCells: HTMLTableCellElement[],
  mode: 'horizontal' | 'vertical' | 'toggle'
): void {
  const targets =
    selectedCells.length > 0
      ? selectedCells
      : activeCell
      ? [activeCell]
      : (Array.from(table.querySelectorAll('td, th')) as HTMLTableCellElement[]);

  targets.forEach((cell) => {
    const currentlyVertical = (cell.style.writingMode || '').startsWith('vertical');
    const nextVertical = mode === 'toggle' ? !currentlyVertical : mode === 'vertical';
    if (nextVertical) {
      cell.style.writingMode = 'vertical-rl';
      cell.style.textOrientation = 'mixed';
      cell.style.whiteSpace = 'nowrap';
      cell.style.minHeight = '76px';
    } else {
      cell.style.writingMode = 'horizontal-tb';
      cell.style.textOrientation = '';
      cell.style.whiteSpace = '';
    }
  });
}

export function applyTableAutoFit(table: HTMLTableElement, mode: 'contents' | 'window'): void {
  if (mode === 'contents') {
    table.setAttribute('data-autofit', 'contents');
    table.style.tableLayout = 'auto';
    table.style.width = 'auto';
    table.style.maxWidth = '100%';
    Array.from(table.querySelectorAll('td, th')).forEach((c) => {
      const cell = c as HTMLElement;
      cell.style.width = 'auto';
      cell.style.minWidth = '36px';
    });
  } else {
    table.setAttribute('data-autofit', 'window');
    table.style.tableLayout = 'fixed';
    table.style.width = '100%';
    table.style.maxWidth = '100%';
    const colsCount = table.rows[0]?.cells.length || 1;
    const pct = (100 / Math.max(1, colsCount)).toFixed(2);
    Array.from(table.rows).forEach((row) => {
      Array.from(row.cells).forEach((cell) => {
        if ((cell.colSpan || 1) === 1) {
          cell.style.width = `${pct}%`;
          cell.style.minWidth = '';
        }
      });
    });
  }
}

export function resizeTableBoxProportionally(
  table: HTMLTableElement,
  nextWidthPx: number,
  nextHeightPx?: number
): void {
  const currentRect = table.getBoundingClientRect();
  const prevWidth = Math.max(80, table.offsetWidth || currentRect.width || 300);
  const clampedW = Math.max(120, Math.round(nextWidthPx));
  const widthRatio = clampedW / prevWidth;

  table.setAttribute('data-autofit', 'fixed');
  table.style.tableLayout = 'fixed';
  table.style.width = `${clampedW}px`;
  table.style.maxWidth = '100%';

  // Scale first row column widths proportionally so columns keep clean ratios
  const firstRow = table.rows[0];
  if (firstRow && firstRow.cells.length > 0) {
    const colWidths = Array.from(firstRow.cells).map((cell) => {
      const cw = cell.offsetWidth || cell.getBoundingClientRect().width || prevWidth / firstRow.cells.length;
      return Math.max(28, Math.round(cw * widthRatio));
    });
    Array.from(table.rows).forEach((row) => {
      if (row.cells.length === colWidths.length) {
        Array.from(row.cells).forEach((cell, idx) => {
          cell.style.width = `${colWidths[idx]}px`;
          cell.style.minWidth = '28px';
        });
      }
    });
  }

  if (typeof nextHeightPx === 'number' && nextHeightPx > 0 && table.rows.length > 0) {
    const prevHeight = Math.max(40, table.offsetHeight || currentRect.height || 100);
    const clampedH = Math.max(table.rows.length * 26, Math.round(nextHeightPx));
    const hRatio = clampedH / prevHeight;
    Array.from(table.rows).forEach((row) => {
      const rh = row.offsetHeight || row.getBoundingClientRect().height || 34;
      const nextRh = Math.max(26, Math.round(rh * hRatio));
      row.style.height = `${nextRh}px`;
      Array.from(row.cells).forEach((c) => {
        c.style.height = `${nextRh}px`;
      });
    });
  }
}

export function adjustTableColumnDivider(
  table: HTMLTableElement,
  colIdx: number,
  deltaPx: number,
  isRtl: boolean
): void {
  const firstRow = table.rows[0];
  if (!firstRow) return;
  const colCount = firstRow.cells.length;
  if (colIdx < 0 || colIdx >= colCount) return;

  table.style.tableLayout = 'fixed';
  const widths = Array.from(firstRow.cells).map((c) => Math.max(32, c.offsetWidth || c.getBoundingClientRect().width || 80));

  // Visual divider after column `colIdx` in RTL is on the LEFT of column `colIdx` (between colIdx and colIdx+1)
  // Moving left (dx < 0) in RTL expands colIdx and shrinks colIdx+1
  const grow = isRtl ? -deltaPx : deltaPx;
  const nextColIdx = colIdx + 1;

  if (nextColIdx < colCount) {
    const combined = widths[colIdx] + widths[nextColIdx];
    const nextW1 = Math.max(32, Math.min(combined - 32, Math.round(widths[colIdx] + grow)));
    const nextW2 = Math.max(32, combined - nextW1);
    widths[colIdx] = nextW1;
    widths[nextColIdx] = nextW2;
  } else {
    widths[colIdx] = Math.max(32, Math.round(widths[colIdx] + grow));
    const totalW = widths.reduce((a, b) => a + b, 0);
    table.style.width = `${totalW}px`;
    table.style.maxWidth = '100%';
  }

  Array.from(table.rows).forEach((row) => {
    if (row.cells.length === widths.length) {
      Array.from(row.cells).forEach((cell, idx) => {
        cell.style.width = `${widths[idx]}px`;
        cell.style.minWidth = '32px';
      });
    }
  });
}

export function adjustTableRowDivider(
  table: HTMLTableElement,
  rowIdx: number,
  nextHeightPx: number
): void {
  const row = table.rows[rowIdx];
  if (!row) return;
  const clamped = Math.max(26, Math.min(500, Math.round(nextHeightPx)));
  row.style.height = `${clamped}px`;
  Array.from(row.cells).forEach((cell) => {
    cell.style.height = `${clamped}px`;
  });
}
