import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Plus, Trash2, Move, Maximize2, Minimize2, Combine, Split, Copy, Clipboard, X, Bold, Palette, Paintbrush, Grid, AlignCenter, MoreVertical, Undo2, Redo2, WrapText, RotateCw, Image as ImageIcon } from 'lucide-react';
import { CellData, ConditionalFormatRule, ExcelSheet, SheetChart, SheetImage } from '../../types';
import { 
  colIndexToLetter, 
  computeAutoFillUpdates,
  evaluateFormula, 
  extractCellFormat,
  formatCellValue, 
  formatFormulaResultSmart,
  parseCellAddress,
  parseStrictCellNumber,
  resolveFontStack
} from '../../utils/excelCalculations';
import { ExcelChartOverlay } from './ExcelChartOverlay';
import { addClipboardHistoryItem } from '../../utils/clipboardHistory';

interface ExcelGridProps {
  sheet: ExcelSheet;
  sheets?: ExcelSheet[];
  activeSheetId?: string;
  onSelectSheet?: (id: string) => void;
  onAddSheet?: () => void;
  onRenameSheet?: (id: string, newName: string) => void;
  selectedCell: string;
  onSelectCell: (cellAddr: string) => void;
  onUpdateCell: (cellAddr: string, partial: Partial<CellData>) => void;
  onUpdateCellsBatch?: (updates: Record<string, Partial<CellData>>) => void;
  onCellDoubleClick: (cellAddr: string) => void;
  isEditing: boolean;
  setIsEditing: (editing: boolean) => void;
  inlineValue: string;
  setInlineValue: (val: string) => void;
  onCommitInlineEdit: () => void;
  zoom?: number;
  onZoomChange?: (newZoom: number) => void;
  onUpdateColWidth?: (col: string, width: number) => void;
  onUpdateRowHeight?: (row: number, height: number) => void;
  onUpdateSheetImages?: (images: SheetImage[], isContinuousDrag?: boolean) => void;
  onUpdateSheetCharts?: (charts: SheetChart[], isContinuousDrag?: boolean) => void;
  onOpenCommentModal?: (cellAddr: string) => void;
  onOpenChartModal?: () => void;
  onInsertChart?: (type: 'column' | 'pie') => void;
  selectedRange?: { start: string; end: string } | null;
  onSelectRange?: (range: { start: string; end: string } | null) => void;
  onMergeCells?: (range?: { start: string; end: string }) => void;
  onUnmergeCells?: (cellAddr: string) => void;
  isCurrentMerged?: boolean;
  isDarkMode?: boolean;
  onUndo?: () => void;
  onRedo?: () => void;
  canUndo?: boolean;
  canRedo?: boolean;
  copiedFormat?: Partial<CellData> | null;
  onCopyFormat?: (cellAddr?: string) => void;
  onPasteFormat?: (targetAddr?: string) => void;
  onOpenImageModal?: () => void;
  suppressSystemKeyboard?: boolean;
}

export const ExcelGrid: React.FC<ExcelGridProps> = ({
  sheet,
  selectedCell,
  onSelectCell,
  onUpdateCell,
  onUpdateCellsBatch,
  onCellDoubleClick,
  isEditing,
  setIsEditing,
  inlineValue,
  setInlineValue,
  onCommitInlineEdit,
  zoom = 100,
  onUpdateColWidth,
  onUpdateRowHeight,
  onUpdateSheetImages,
  onUpdateSheetCharts,
  onOpenCommentModal,
  onOpenChartModal,
  onInsertChart,
  selectedRange,
  onSelectRange,
  onMergeCells,
  onUnmergeCells,
  isCurrentMerged,
  isDarkMode = false,
  onUndo,
  onRedo,
  canUndo = false,
  canRedo = false,
  copiedFormat: externalCopiedFormat,
  onCopyFormat,
  onPasteFormat,
  onOpenImageModal,
  suppressSystemKeyboard = false,
}) => {
  const inlineInputRef = useRef<HTMLInputElement | HTMLTextAreaElement>(null);
  const scrollContainerRef = useRef<HTMLDivElement>(null);

  // Resize state for columns and rows
  const [resizingCol, setResizingCol] = useState<{ col: string; startX: number; startWidth: number } | null>(null);
  const [resizingRow, setResizingRow] = useState<{ row: number; startY: number; startHeight: number } | null>(null);

  // Drag selection state for touch / mouse range selection
  const [dragSelectState, setDragSelectState] = useState<{ startAddr: string; currentAddr: string } | null>(null);
  const dragSelectRef = useRef<{ startAddr: string; currentAddr: string } | null>(null);

  // Touch tap vs vertical/horizontal scroll discrimination (prevents scroll hijacking & accidental selection in RTL)
  const touchPendingRef = useRef<{
    addr: string;
    startX: number;
    startY: number;
    moved: boolean;
    longPressActive: boolean;
    timer: ReturnType<typeof setTimeout> | null;
  } | null>(null);
  const suppressClickAfterTouchUntilRef = useRef<number>(0);

  // Fill handle state for corner (+) handle drag numbering & fill
  const [fillHandleState, setFillHandleState] = useState<{ startRange: { start: string; end: string }; currentAddr: string } | null>(null);
  const fillHandleRef = useRef<{ startRange: { start: string; end: string }; currentAddr: string } | null>(null);
  const [fillPreview, setFillPreview] = useState<{ targetAddrs: Set<string>; previewLastValue: string } | null>(null);

  // Right-click context menu state
  const [contextMenuState, setContextMenuState] = useState<{ x: number; y: number; addr: string } | null>(null);
  const internalClipboardRef = useRef<string>('');

  // Dynamic visible pop-up dropdown state
  const [dropdownOpenCell, setDropdownOpenCell] = useState<string | null>(null);

  // Format painter state (prefers shared state from App.tsx)
  const [internalCopiedFormat, setInternalCopiedFormat] = useState<Partial<CellData> | null>(null);
  const effectiveCopiedFormat = externalCopiedFormat !== undefined ? externalCopiedFormat : internalCopiedFormat;

  // Image manipulation state
  const [selectedImageId, setSelectedImageId] = useState<string | null>(null);
  const [dragImageState, setDragImageState] = useState<{ id: string; startX: number; startY: number; origX: number; origY: number } | null>(null);
  const [resizeImageState, setResizeImageState] = useState<{ id: string; startX: number; startY: number; origX: number; origW: number; origH: number } | null>(null);
  const [brokenImageIds, setBrokenImageIds] = useState<Set<string>>(() => new Set());

  const zoomFactor = Math.max(0.4, Math.min(2.0, (zoom || 100) / 100));

  const autoColWidths = useMemo(() => {
    const widths: Record<string, number> = {};
    const colsToCheck = Math.min(sheet.colCount || 16, 26);
    for (let c = 0; c < colsToCheck; c++) {
      const col = colIndexToLetter(c);
      const base = col === 'A' ? 60 : col === 'B' ? 260 : col === 'C' ? 180 : 155;
      widths[col] = base;
    }
    Object.entries(sheet.data || {}).forEach(([addr, cell]: [string, CellData]) => {
      if (!cell) return;
      const parsed = parseCellAddress(addr);
      if (!parsed || parsed.row > 60) return;
      const col = parsed.col;
      const text = cell.formula && cell.formula.startsWith('=')
        ? formatFormulaResultSmart(cell.formula, evaluateFormula(cell.formula, sheet.data), sheet.data, cell.format)
        : formatCellValue(cell.value || '', cell.format);
      if (!text) return;
      const charW = cell.bold ? 8.2 : 7.4;
      const est = Math.min(425, Math.round(text.length * charW + 26));
      if (est > (widths[col] || 155)) {
        widths[col] = est;
      }
    });
    return widths;
  }, [sheet.data, sheet.colCount]);

  const getColBaseWidth = (col: string): number => {
    if (sheet.colWidths && sheet.colWidths[col]) {
      return sheet.colWidths[col];
    }
    return autoColWidths[col] || (col === 'A' ? 60 : col === 'B' ? 260 : col === 'C' ? 180 : 155);
  };

  const getRowBaseHeight = (rowNum: number): number => {
    if (sheet.rowHeights && sheet.rowHeights[rowNum]) {
      return sheet.rowHeights[rowNum];
    }
    return 28;
  };

  // Pre-calculate merged cells map and covered cells set for clean HTML table spanning
  const mergesInfo = useMemo(() => {
    const masterMap = new Map<string, { start: string; end: string; rowspan: number; colspan: number; width: number; height: number }>();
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
      const colspan = maxCol - minCol + 1;
      const rowspan = maxRow - minRow + 1;

      let totalW = 0;
      for (let c = minCol; c <= maxCol; c++) {
        totalW += Math.round(getColBaseWidth(colIndexToLetter(c)) * zoomFactor);
      }
      let totalH = 0;
      for (let r = minRow; r <= maxRow; r++) {
        totalH += Math.round(getRowBaseHeight(r) * zoomFactor);
      }

      masterMap.set(masterAddr, {
        start: merge.start,
        end: merge.end,
        colspan,
        rowspan,
        width: totalW,
        height: totalH,
      });

      for (let r = minRow; r <= maxRow; r++) {
        for (let c = minCol; c <= maxCol; c++) {
          const a = `${colIndexToLetter(c)}${r}`;
          if (a !== masterAddr) {
            coveredSet.add(a);
          }
        }
      }
    });

    return { masterMap, coveredSet };
  }, [sheet.merges, sheet.colWidths, sheet.rowHeights, zoomFactor]);

  // Current active selection range bounds calculation
  // Strictly synchronizes selectedRange with selectedCell to eliminate duplicate/phantom overlaps
  const activeRange = useMemo(() => {
    if (selectedRange && selectedRange.start && selectedRange.end) {
      const s = parseCellAddress(selectedRange.start);
      const e = parseCellAddress(selectedRange.end);
      const cur = parseCellAddress(selectedCell);
      if (s && e && cur) {
        const minCol = Math.min(s.colIndex, e.colIndex);
        const maxCol = Math.max(s.colIndex, e.colIndex);
        const minRow = Math.min(s.row, e.row);
        const maxRow = Math.max(s.row, e.row);
        // Only use selectedRange if it actually encompasses the currently active selectedCell
        if (
          cur.colIndex >= minCol &&
          cur.colIndex <= maxCol &&
          cur.row >= minRow &&
          cur.row <= maxRow
        ) {
          return selectedRange;
        }
      }
    }
    return selectedCell ? { start: selectedCell, end: selectedCell } : null;
  }, [selectedRange, selectedCell]);

  const rangeBounds = useMemo(() => {
    if (!activeRange) return null;
    const s = parseCellAddress(activeRange.start);
    const e = parseCellAddress(activeRange.end);
    if (!s || !e) return null;
    const minCol = Math.min(s.colIndex, e.colIndex);
    const maxCol = Math.max(s.colIndex, e.colIndex);
    const minRow = Math.min(s.row, e.row);
    const maxRow = Math.max(s.row, e.row);
    const count = (maxCol - minCol + 1) * (maxRow - minRow + 1);
    return {
      minCol,
      maxCol,
      minRow,
      maxRow,
      startAddr: `${colIndexToLetter(minCol)}${minRow}`,
      endAddr: `${colIndexToLetter(maxCol)}${maxRow}`,
      count,
    };
  }, [activeRange]);

  // Column Resizing handlers (Touch & Mouse)
  const handleColResizeStart = (col: string, clientX: number) => {
    const currentWidth = getColBaseWidth(col);
    setResizingCol({ col, startX: clientX, startWidth: currentWidth });
  };

  // Row Resizing handlers (Touch & Mouse)
  const handleRowResizeStart = (row: number, clientY: number) => {
    const currentHeight = getRowBaseHeight(row);
    setResizingRow({ row, startY: clientY, startHeight: currentHeight });
  };

  // Select entire column by clicking header
  const handleSelectCol = (col: string) => {
    if (isEditing) onCommitInlineEdit();
    const start = `${col}1`;
    const end = `${col}${sheet.rowCount}`;
    onSelectCell(start);
    onSelectRange?.({ start, end });
  };

  // Select entire row by clicking row number
  const handleSelectRow = (rowNum: number) => {
    if (isEditing) onCommitInlineEdit();
    const lastCol = colIndexToLetter(sheet.colCount - 1);
    const start = `A${rowNum}`;
    const end = `${lastCol}${rowNum}`;
    onSelectCell(start);
    onSelectRange?.({ start, end });
  };

  // Handle pointer listeners for drag selection and fill handle (+)
  const isDraggingActive = Boolean(dragSelectState || fillHandleState);
  useEffect(() => {
    if (!isDraggingActive) return;

    const onPointerMove = (e: MouseEvent | TouchEvent) => {
      if ('touches' in e && e.cancelable) {
        e.preventDefault();
      }
      const touch = 'touches' in e ? (e.touches[0] || e.changedTouches[0]) : null;
      const clientX = touch ? touch.clientX : (e as MouseEvent).clientX;
      const clientY = touch ? touch.clientY : (e as MouseEvent).clientY;
      if (clientX == null || clientY == null) return;

      const elem = document.elementFromPoint(clientX, clientY);
      const cellTd = elem?.closest('[id^="excel-cell-"]');
      if (cellTd) {
        const targetAddr = cellTd.id.replace('excel-cell-', '');
        if (targetAddr) {
          if (dragSelectRef.current && targetAddr !== dragSelectRef.current.currentAddr) {
            const nextDrag = { ...dragSelectRef.current, currentAddr: targetAddr };
            dragSelectRef.current = nextDrag;
            setDragSelectState(nextDrag);
            onSelectRange?.({ start: nextDrag.startAddr, end: targetAddr });
          } else if (fillHandleRef.current && targetAddr !== fillHandleRef.current.currentAddr) {
            const nextFill = { ...fillHandleRef.current, currentAddr: targetAddr };
            fillHandleRef.current = nextFill;
            setFillHandleState(nextFill);
            const preview = computeAutoFillUpdates(sheet, nextFill.startRange, targetAddr);
            setFillPreview({
              targetAddrs: new Set(Object.keys(preview.updates)),
              previewLastValue: preview.previewLastValue,
            });
            onSelectRange?.(preview.finalRange);
          }
        }
      }
    };

    const onPointerUp = () => {
      const activeFill = fillHandleRef.current;
      if (activeFill) {
        const res = computeAutoFillUpdates(sheet, activeFill.startRange, activeFill.currentAddr);
        if (Object.keys(res.updates).length > 0) {
          if (onUpdateCellsBatch) {
            onUpdateCellsBatch(res.updates);
          } else {
            Object.entries(res.updates).forEach(([addr, partial]) => onUpdateCell(addr, partial));
          }
          onSelectRange?.(res.finalRange);
        }
        fillHandleRef.current = null;
        setFillHandleState(null);
        setFillPreview(null);
      }
      dragSelectRef.current = null;
      setDragSelectState(null);
    };

    window.addEventListener('mousemove', onPointerMove);
    window.addEventListener('mouseup', onPointerUp);
    window.addEventListener('touchmove', onPointerMove, { passive: false });
    window.addEventListener('touchend', onPointerUp);
    window.addEventListener('touchcancel', onPointerUp);

    return () => {
      window.removeEventListener('mousemove', onPointerMove);
      window.removeEventListener('mouseup', onPointerUp);
      window.removeEventListener('touchmove', onPointerMove);
      window.removeEventListener('touchend', onPointerUp);
      window.removeEventListener('touchcancel', onPointerUp);
    };
  }, [isDraggingActive, onSelectRange, onUpdateCell, onUpdateCellsBatch, sheet]);

  // Global listeners for drag resizing
  useEffect(() => {
    const handlePointerMove = (clientX: number, clientY: number) => {
      if (resizingCol) {
        // In RTL, moving left (decreasing clientX) increases width
        const deltaX = (resizingCol.startX - clientX) / zoomFactor;
        const newWidth = Math.max(40, Math.round(resizingCol.startWidth + deltaX));
        if (onUpdateColWidth) {
          onUpdateColWidth(resizingCol.col, newWidth);
        }
      } else if (resizingRow) {
        // Moving down (increasing clientY) increases row height
        const deltaY = (clientY - resizingRow.startY) / zoomFactor;
        const newHeight = Math.max(20, Math.round(resizingRow.startHeight + deltaY));
        if (onUpdateRowHeight) {
          onUpdateRowHeight(resizingRow.row, newHeight);
        }
      }
    };

    const handleMouseMove = (e: MouseEvent) => {
      if (resizingCol || resizingRow) {
        handlePointerMove(e.clientX, e.clientY);
      }
    };

    const handleTouchMove = (e: TouchEvent) => {
      if ((resizingCol || resizingRow) && e.touches[0]) {
        handlePointerMove(e.touches[0].clientX, e.touches[0].clientY);
      }
    };

    const handlePointerUp = () => {
      setResizingCol(null);
      setResizingRow(null);
    };

    if (resizingCol || resizingRow) {
      window.addEventListener('mousemove', handleMouseMove);
      window.addEventListener('mouseup', handlePointerUp);
      window.addEventListener('touchmove', handleTouchMove, { passive: false });
      window.addEventListener('touchend', handlePointerUp);
      window.addEventListener('touchcancel', handlePointerUp);
    }

    return () => {
      window.removeEventListener('mousemove', handleMouseMove);
      window.removeEventListener('mouseup', handlePointerUp);
      window.removeEventListener('touchmove', handleTouchMove);
      window.removeEventListener('touchend', handlePointerUp);
      window.removeEventListener('touchcancel', handlePointerUp);
    };
  }, [resizingCol, resizingRow, zoomFactor, onUpdateColWidth, onUpdateRowHeight]);

  // Image drag & resize handlers (Mouse + Touch support)
  useEffect(() => {
    const handleImagePointerMove = (clientX: number, clientY: number) => {
      if (dragImageState && onUpdateSheetImages && sheet.images) {
        const dx = clientX - dragImageState.startX;
        const dy = clientY - dragImageState.startY;
        const newX = Math.max(0, Math.round(dragImageState.origX + dx));
        const newY = Math.max(0, Math.round(dragImageState.origY + dy));
        const nextImgs = sheet.images.map((img) =>
          img.id === dragImageState.id ? { ...img, x: newX, y: newY } : img
        );
        onUpdateSheetImages(nextImgs, true);
      } else if (resizeImageState && onUpdateSheetImages && sheet.images) {
        const dx = resizeImageState.startX - clientX; // Bottom-left drag expands left while anchoring right edge
        const dy = clientY - resizeImageState.startY;
        const rightEdge = resizeImageState.origX + resizeImageState.origW;
        const targetW = Math.max(48, Math.round(resizeImageState.origW + dx));
        const clampedX = Math.max(0, rightEdge - targetW);
        const finalW = Math.max(48, rightEdge - clampedX);
        const newH = Math.max(48, Math.round(resizeImageState.origH + dy));
        const nextImgs = sheet.images.map((img) =>
          img.id === resizeImageState.id ? { ...img, x: clampedX, width: finalW, height: newH } : img
        );
        onUpdateSheetImages(nextImgs, true);
      }
    };

    const onMouseMove = (e: MouseEvent) => {
      if (dragImageState || resizeImageState) {
        handleImagePointerMove(e.clientX, e.clientY);
      }
    };

    const onTouchMove = (e: TouchEvent) => {
      if (dragImageState || resizeImageState) {
        const touch = e.touches[0] || e.changedTouches[0];
        if (touch) {
          e.preventDefault();
          handleImagePointerMove(touch.clientX, touch.clientY);
        }
      }
    };

    const onPointerEnd = () => {
      setDragImageState(null);
      setResizeImageState(null);
    };

    if (dragImageState || resizeImageState) {
      window.addEventListener('mousemove', onMouseMove);
      window.addEventListener('mouseup', onPointerEnd);
      window.addEventListener('touchmove', onTouchMove, { passive: false });
      window.addEventListener('touchend', onPointerEnd);
      window.addEventListener('touchcancel', onPointerEnd);
    }

    return () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onPointerEnd);
      window.removeEventListener('touchmove', onTouchMove);
      window.removeEventListener('touchend', onPointerEnd);
      window.removeEventListener('touchcancel', onPointerEnd);
    };
  }, [dragImageState, resizeImageState, sheet.images, onUpdateSheetImages]);

  const handleScaleImage = (id: string, factor: number) => {
    if (!sheet.images || !onUpdateSheetImages) return;
    const next = sheet.images.map((img) => {
      if (img.id === id) {
        return {
          ...img,
          width: Math.max(48, Math.round(img.width * factor)),
          height: Math.max(48, Math.round(img.height * factor)),
        };
      }
      return img;
    });
    onUpdateSheetImages(next);
  };

  const handleRotateImage = (id: string) => {
    if (!sheet.images || !onUpdateSheetImages) return;
    const next = sheet.images.map((img) => {
      if (img.id === id) {
        return {
          ...img,
          rotation: ((img.rotation || 0) + 90) % 360,
        };
      }
      return img;
    });
    onUpdateSheetImages(next);
  };

  const handleDeleteImage = (id: string) => {
    if (!sheet.images || !onUpdateSheetImages) return;
    const next = sheet.images.filter((img) => img.id !== id);
    onUpdateSheetImages(next);
    if (selectedImageId === id) setSelectedImageId(null);
  };

  // Focus input when editing starts
  useEffect(() => {
    if (isEditing && inlineInputRef.current) {
      inlineInputRef.current.focus();
    }
  }, [isEditing]);

  // Clear transient overlays/drag states when switching sheets
  useEffect(() => {
    if (touchPendingRef.current?.timer) {
      clearTimeout(touchPendingRef.current.timer);
    }
    touchPendingRef.current = null;
    dragSelectRef.current = null;
    fillHandleRef.current = null;
    setDragSelectState(null);
    setFillHandleState(null);
    setFillPreview(null);
    setContextMenuState(null);
    setDropdownOpenCell(null);
    setSelectedImageId(null);
  }, [sheet.id]);

  // Cleanup any pending long-press timer on unmount
  useEffect(() => {
    return () => {
      if (touchPendingRef.current?.timer) {
        clearTimeout(touchPendingRef.current.timer);
      }
      touchPendingRef.current = null;
    };
  }, []);

  const rows = Array.from({ length: sheet.rowCount }, (_, i) => i + 1);
  const cols = Array.from({ length: sheet.colCount }, (_, i) => colIndexToLetter(i));

  // Polaris Office Floating Toolbar & Context Menu Copy/Paste handlers
  const handleCopy = async (targetAddrOverride?: string) => {
    try {
      let textToCopy = '';
      const useRange = rangeBounds && rangeBounds.count > 1 && (!targetAddrOverride || (() => {
        const p = parseCellAddress(targetAddrOverride);
        return p
          ? p.colIndex >= rangeBounds.minCol && p.colIndex <= rangeBounds.maxCol && p.row >= rangeBounds.minRow && p.row <= rangeBounds.maxRow
          : false;
      })());

      if (useRange && rangeBounds) {
        const lines: string[] = [];
        for (let r = rangeBounds.minRow; r <= rangeBounds.maxRow; r++) {
          const rowVals: string[] = [];
          for (let c = rangeBounds.minCol; c <= rangeBounds.maxCol; c++) {
            const a = `${colIndexToLetter(c)}${r}`;
            const cellObj = sheet.data[a];
            rowVals.push(String(cellObj?.formula || cellObj?.value || ''));
          }
          lines.push(rowVals.join('\t'));
        }
        textToCopy = lines.join('\n');
      } else {
        const target = targetAddrOverride || selectedCell || (rangeBounds ? rangeBounds.startAddr : '');
        if (target) {
          const cellObj = sheet.data[target];
          textToCopy = String(cellObj?.formula || cellObj?.value || '');
        }
      }

      internalClipboardRef.current = textToCopy;
      try {
        localStorage.setItem('excel_internal_clipboard', textToCopy);
        addClipboardHistoryItem(textToCopy, 'excel');
      } catch {}

      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(textToCopy);
      }
    } catch (err) {
      console.warn('Clipboard write fallback', err);
    }
  };

  const handleDelete = (targetOverride?: string) => {
    if (selectedCell) setInlineValue('');
    if (rangeBounds && rangeBounds.count > 1) {
      const updates: Record<string, Partial<CellData>> = {};
      for (let r = rangeBounds.minRow; r <= rangeBounds.maxRow; r++) {
        for (let c = rangeBounds.minCol; c <= rangeBounds.maxCol; c++) {
          const a = `${colIndexToLetter(c)}${r}`;
          updates[a] = { value: '', formula: undefined };
        }
      }
      if (onUpdateCellsBatch) {
        onUpdateCellsBatch(updates);
      } else {
        Object.entries(updates).forEach(([a, p]) => onUpdateCell(a, p));
      }
    } else {
      const target = targetOverride || selectedCell || (rangeBounds ? rangeBounds.startAddr : '');
      if (target) {
        onUpdateCell(target, { value: '', formula: undefined });
      }
    }
  };

  const handleCut = async () => {
    await handleCopy();
    handleDelete();
  };

  const handlePaste = async (targetAddrOverride?: string) => {
    let text = '';
    try {
      if (navigator.clipboard?.readText) {
        text = await navigator.clipboard.readText();
      }
    } catch (err) {
      console.warn('Clipboard read fallback', err);
    }

    if (!text) {
      text = internalClipboardRef.current;
    }
    if (!text) {
      try {
        text = localStorage.getItem('excel_internal_clipboard') || '';
      } catch {}
    }
    if (!text) return;

    const normalized = text.replace(/\r\n/g, '\n');
    const lines = normalized.split('\n');
    if (lines.length > 1 && lines[lines.length - 1] === '') {
      lines.pop();
    }

    const startAddr = targetAddrOverride || (rangeBounds ? `${colIndexToLetter(rangeBounds.minCol)}${rangeBounds.minRow}` : selectedCell);
    const parsed = parseCellAddress(startAddr);
    if (!parsed) return;

    const updates: Record<string, Partial<CellData>> = {};
    lines.forEach((line, rIdx) => {
      const cells = line.split('\t');
      cells.forEach((val, cIdx) => {
        const r = parsed.row + rIdx;
        const c = parsed.colIndex + cIdx;
        if (r <= sheet.rowCount && c < sheet.colCount) {
          const a = `${colIndexToLetter(c)}${r}`;
          const trimmed = val.trim();
          const isFormula = trimmed.startsWith('=');
          updates[a] = isFormula
            ? { value: '', formula: trimmed }
            : { value: val, formula: undefined };
        }
      });
    });

    if (Object.keys(updates).length > 0) {
      if (onUpdateCellsBatch) {
        onUpdateCellsBatch(updates);
      } else {
        Object.entries(updates).forEach(([a, p]) => onUpdateCell(a, p));
      }
      if (targetAddrOverride) {
        onSelectCell(targetAddrOverride);
      }
    }
  };

  const handleCopyFormatLocal = (sourceAddrOverride?: string) => {
    const target = sourceAddrOverride || selectedCell || (rangeBounds ? rangeBounds.startAddr : '');
    if (!target) return;
    if (onCopyFormat) {
      onCopyFormat(target);
      return;
    }
    setInternalCopiedFormat(extractCellFormat(sheet.data[target]));
  };

  const handlePasteFormatLocal = (targetAddrOverride?: string) => {
    if (onPasteFormat) {
      onPasteFormat(targetAddrOverride);
      return;
    }
    if (!internalCopiedFormat) return;
    const target = targetAddrOverride || selectedCell;
    if (target) {
      onUpdateCell(target, internalCopiedFormat);
    }
  };

  // Auto-fill sequence across an existing selected multi-cell range (top/first cell -> rest of range)
  const handleAutoFillSelectedRange = () => {
    if (!rangeBounds || rangeBounds.count <= 1) return;
    const startAddr = `${colIndexToLetter(rangeBounds.minCol)}${rangeBounds.minRow}`;
    const endAddr = `${colIndexToLetter(rangeBounds.maxCol)}${rangeBounds.maxRow}`;
    const res = computeAutoFillUpdates(sheet, { start: startAddr, end: startAddr }, endAddr);
    if (Object.keys(res.updates).length > 0) {
      if (onUpdateCellsBatch) {
        onUpdateCellsBatch(res.updates);
      } else {
        Object.entries(res.updates).forEach(([a, p]) => onUpdateCell(a, p));
      }
    }
  };

  // Handle keyboard navigation between cells
  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.repeat && (e.key === 'Enter' || e.key === 'Backspace' || e.key === 'Delete')) {
      e.preventDefault();
      return;
    }
    if (isEditing) {
      if (e.key === 'Enter' && e.altKey) {
        e.preventDefault();
        e.stopPropagation();
        setInlineValue(`${inlineValue}\n`);
        return;
      }
      if (e.key === 'Enter') {
        e.preventDefault();
        onCommitInlineEdit();
        // Move to row below
        const parsed = parseCellAddress(selectedCell);
        if (parsed && parsed.row < sheet.rowCount) {
          onSelectCell(`${parsed.col}${parsed.row + 1}`);
          onSelectRange?.(null);
        }
      } else if (e.key === 'Tab') {
        e.preventDefault();
        onCommitInlineEdit();
        // Move to next column
        const parsed = parseCellAddress(selectedCell);
        if (parsed && parsed.colIndex + 1 < sheet.colCount) {
          onSelectCell(`${colIndexToLetter(parsed.colIndex + 1)}${parsed.row}`);
          onSelectRange?.(null);
        }
      } else if (e.key === 'Escape') {
        setIsEditing(false);
      }
      return;
    }

    const parsed = parseCellAddress(selectedCell);
    if (!parsed) return;

    if (e.shiftKey && ['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(e.key)) {
      e.preventDefault();
      const anchor = selectedRange?.start || selectedCell;
      const edgeParsed = parseCellAddress(selectedRange?.end || selectedCell) || parsed;
      let nextCol = edgeParsed.colIndex;
      let nextRow = edgeParsed.row;
      if (e.key === 'ArrowUp' && edgeParsed.row > 1) nextRow -= 1;
      else if (e.key === 'ArrowDown' && edgeParsed.row < sheet.rowCount) nextRow += 1;
      else if (e.key === 'ArrowLeft' && edgeParsed.colIndex + 1 < sheet.colCount) nextCol += 1;
      else if (e.key === 'ArrowRight' && edgeParsed.colIndex > 0) nextCol -= 1;
      onSelectRange?.({ start: anchor, end: `${colIndexToLetter(nextCol)}${nextRow}` });
      return;
    }

    if (e.key === 'ArrowUp' && parsed.row > 1) {
      e.preventDefault();
      onSelectCell(`${parsed.col}${parsed.row - 1}`);
      onSelectRange?.(null);
    } else if (e.key === 'ArrowDown' && parsed.row < sheet.rowCount) {
      e.preventDefault();
      onSelectCell(`${parsed.col}${parsed.row + 1}`);
      onSelectRange?.(null);
    } else if (e.key === 'ArrowLeft') {
      // In RTL, ArrowLeft moves to next column index
      e.preventDefault();
      if (parsed.colIndex + 1 < sheet.colCount) {
        onSelectCell(`${colIndexToLetter(parsed.colIndex + 1)}${parsed.row}`);
        onSelectRange?.(null);
      }
    } else if (e.key === 'ArrowRight') {
      // In RTL, ArrowRight moves to previous column index
      e.preventDefault();
      if (parsed.colIndex > 0) {
        onSelectCell(`${colIndexToLetter(parsed.colIndex - 1)}${parsed.row}`);
        onSelectRange?.(null);
      }
    } else if (e.key === 'Enter' && e.altKey) {
      e.preventDefault();
      const cell = sheet.data[selectedCell];
      onUpdateCell(selectedCell, {
        value: `${cell?.value ?? ''}\n`,
        wrapText: true,
      });
    } else if (e.key === 'Enter') {
      e.preventDefault();
      onCellDoubleClick(selectedCell);
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c') {
      e.preventDefault();
      handleCopy();
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'x') {
      e.preventDefault();
      handleCut();
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'v') {
      e.preventDefault();
      handlePaste();
    } else if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      handleDelete();
    } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
      // Start typing directly into active cell
      setInlineValue(e.key);
      setIsEditing(true);
    }
  };

  // Track numeric values per column to calculate min/max for color scale
  const colNumericStats: Record<string, { min: number; max: number; count: number }> = {};

  // Identify summary/total rows so conditional formatting ignores total rows
  const summaryRowsSet = new Set<number>();
  Object.entries(sheet.data).forEach(([addr, c]: [string, CellData]) => {
    const parsed = parseCellAddress(addr);
    if (!parsed || !c) return;
    const rawText = String(c.value ?? '').trim();
    if (!rawText) return;
    if (
      (parsed.colIndex <= 1 && /^(∑|المجموع|Total)$/i.test(rawText)) ||
      (parsed.colIndex <= 2 && /^(إجمالي|الإجمالي|مجموع|المجموع\s+الكلي|Total\b)/i.test(rawText))
    ) {
      summaryRowsSet.add(parsed.row);
    }
  });

  Object.entries(sheet.data).forEach(([addr, c]: [string, CellData]) => {
    if (c.value || c.formula) {
      const val = c.formula ? evaluateFormula(c.formula, sheet.data) : (c.value || '');
      const num = parseStrictCellNumber(val);
      const parsed = parseCellAddress(addr);

      const isSummaryCell = Boolean(parsed && summaryRowsSet.has(parsed.row));
      const isAggregateFormula = Boolean(
        c.formula && /^=\s*(?:(?:SUM|AVERAGE|AVG|COUNT|MAX|MIN|SUBTOTAL)\b|.*[A-Z]+\d+)/i.test(c.formula.trim())
      );

      if (num !== null && parsed && !isSummaryCell && !isAggregateFormula) {
        const colLetter = parsed.col;
        if (!colNumericStats[colLetter]) {
          colNumericStats[colLetter] = { min: num, max: num, count: 1 };
        } else {
          colNumericStats[colLetter].min = Math.min(colNumericStats[colLetter].min, num);
          colNumericStats[colLetter].max = Math.max(colNumericStats[colLetter].max, num);
          colNumericStats[colLetter].count++;
        }
      }
    }
  });

  // Helper function to interpolate RGB colors for color scales
  const interpolateColor = (color1: [number, number, number], color2: [number, number, number], factor: number) => {
    const r = Math.round(color1[0] + factor * (color2[0] - color1[0]));
    const g = Math.round(color1[1] + factor * (color2[1] - color1[1]));
    const b = Math.round(color1[2] + factor * (color2[2] - color1[2]));
    return `rgb(${r}, ${g}, ${b})`;
  };

  // Compute conditional format style for a cell if applicable
  const getConditionalStyle = (addr: string, cell?: CellData): { bg?: string; color?: string } => {
    if (!sheet.conditionalRules || sheet.conditionalRules.length === 0) return {};
    const parsed = parseCellAddress(addr);
    if (!parsed) return {};

    const cellValStr = cell?.formula ? evaluateFormula(cell.formula, sheet.data) : (cell?.value || '');
    const num = parseStrictCellNumber(cellValStr);
    if (num === null) return {};

    for (const rule of sheet.conditionalRules) {
      // Check column scope
      if (rule.column && rule.column !== parsed.col) {
        continue;
      }

      if (rule.type === 'color_scale_green_yellow_red') {
        const stats = colNumericStats[parsed.col] || { min: 0, max: 100 };
        const range = stats.max - stats.min;
        if (range <= 0) return { bg: '#fef08a' }; // yellow midpoint
        const ratio = Math.max(0, Math.min(1, (num - stats.min) / range));

        // 0.0 = Red (#f87171 = 248, 113, 113), 0.5 = Yellow (#fef08a = 254, 240, 138), 1.0 = Green (#86efac = 134, 239, 172)
        if (ratio < 0.5) {
          const factor = ratio / 0.5;
          const bg = interpolateColor([254, 202, 202], [254, 240, 138], factor);
          return { bg, color: '#7f1d1d' };
        } else {
          const factor = (ratio - 0.5) / 0.5;
          const bg = interpolateColor([254, 240, 138], [187, 247, 208], factor);
          return { bg, color: '#14532d' };
        }
      } else if (rule.type === 'color_scale_red_yellow_green') {
        const stats = colNumericStats[parsed.col] || { min: 0, max: 100 };
        const range = stats.max - stats.min;
        if (range <= 0) return { bg: '#fef08a' };
        const ratio = Math.max(0, Math.min(1, (num - stats.min) / range));
        if (ratio < 0.5) {
          const factor = ratio / 0.5;
          const bg = interpolateColor([187, 247, 208], [254, 240, 138], factor);
          return { bg, color: '#14532d' };
        } else {
          const factor = (ratio - 0.5) / 0.5;
          const bg = interpolateColor([254, 240, 138], [254, 202, 202], factor);
          return { bg, color: '#7f1d1d' };
        }
      } else if (rule.type === 'color_scale_blue_white') {
        const stats = colNumericStats[parsed.col] || { min: 0, max: 100 };
        const range = stats.max - stats.min;
        const ratio = range <= 0 ? 0.5 : Math.max(0, Math.min(1, (num - stats.min) / range));
        const bg = interpolateColor([239, 246, 255], [147, 197, 253], ratio);
        return { bg, color: '#1e3a8a' };
      } else if (rule.type === 'color_scale_emerald_light') {
        const stats = colNumericStats[parsed.col] || { min: 0, max: 100 };
        const range = stats.max - stats.min;
        const ratio = range <= 0 ? 0.5 : Math.max(0, Math.min(1, (num - stats.min) / range));
        const bg = interpolateColor([240, 253, 244], [134, 239, 172], ratio);
        return { bg, color: '#064e3b' };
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
  };

  return (
    <div 
      className={`flex-1 flex flex-col overflow-hidden select-none outline-none relative transition-colors ${
        isDarkMode ? 'bg-[#0f172a] text-slate-100' : 'bg-slate-100 text-slate-900'
      }`}
      onKeyDown={handleKeyDown}
      onClick={() => setContextMenuState(null)}
      tabIndex={0}
      dir="rtl"
    >
      <div className="flex-1 flex flex-row min-h-0 overflow-hidden relative">
        {/* Right Side Border / Margin Edge Strip (0.4 cm) outside the table so it never overlaps row numbers */}
        <div
          id="excel-right-border-edge-strip"
          className="shrink-0 select-none border-l border-emerald-500/40 bg-gradient-to-b from-emerald-50 via-slate-100 to-emerald-50 flex flex-col justify-between py-6 items-center"
          style={{ width: '0.4cm', minWidth: '0.4cm', maxWidth: '0.4cm' }}
          title="شريط حافة حدود جانبية جهة اليمين لمعالج الجداول (0.4 cm)"
        >
          <div className="w-1 h-8 rounded-full bg-emerald-600/60 opacity-80" />
          <div className="text-[7px] font-mono text-emerald-800 font-black rotate-90 whitespace-nowrap tracking-wider select-none">
            0.4 cm
          </div>
          <div className="w-1 h-8 rounded-full bg-emerald-600/60 opacity-80" />
        </div>

        {/* Live Auto-Fill (+) Drag Preview Pill */}
        {fillHandleState && (
          <div
            className="absolute top-2 left-1/2 -translate-x-1/2 z-50 bg-emerald-700 text-white px-3 py-1 rounded-full shadow-lg text-[11px] font-bold flex items-center gap-1.5 pointer-events-none"
            dir="rtl"
          >
            <Plus className="w-3.5 h-3.5 stroke-[3]" />
            <span>
              ترقيم وتعبئة تلقائية إلى ({fillHandleState.currentAddr})
              {fillPreview?.previewLastValue ? ` ← ${fillPreview.previewLastValue}` : ''}
            </span>
          </div>
        )}

        {/* Scrollable Spreadsheet Table */}
        <div
          id="excel-grid-scroll-container"
          ref={scrollContainerRef}
          onClick={() => setSelectedImageId(null)}
          className="flex-1 min-w-0 overflow-auto bg-white relative touch-pan-x touch-pan-y"
        >
        <table 
          className="border-collapse table-fixed min-w-full text-xs font-sans border-spacing-0"
          style={{ fontSize: `${Math.round(12 * zoomFactor)}px` }}
        >
          <thead>
            <tr 
              className="bg-slate-100 sticky top-0 z-20 shadow-2xs"
              style={{ height: `${Math.round(28 * zoomFactor)}px` }}
            >
              {/* Top-Right Row Header Corner */}
              <th 
                className="bg-slate-200 border-b border-l border-slate-300 text-slate-500 font-bold text-center select-none sticky right-0 z-30"
                style={{
                  width: `${Math.round(48 * zoomFactor)}px`,
                  minWidth: `${Math.round(48 * zoomFactor)}px`,
                  maxWidth: `${Math.round(48 * zoomFactor)}px`,
                }}
              >
                #
              </th>
              {/* Column Letters (A, B, C...) with Selection & Touch Resizing Handles */}
              {cols.map((col, colIdx) => {
                const colWidth = Math.round(getColBaseWidth(col) * zoomFactor);
                const isColResizing = resizingCol?.col === col;
                const parsedSel = parseCellAddress(selectedCell);
                const isColInRange = rangeBounds 
                  ? (colIdx >= rangeBounds.minCol && colIdx <= rangeBounds.maxCol) 
                  : (parsedSel?.col === col);

                return (
                  <th
                    key={col}
                    onClick={() => handleSelectCol(col)}
                    className={`px-2 border-b border-l border-slate-300 font-bold text-center select-none relative group cursor-pointer transition-colors ${
                      isColInRange ? 'bg-[#e2efda] text-[#274e13] font-black ring-1 ring-[#70ad47] inset-0' : 'bg-slate-100 text-slate-700 hover:bg-slate-200/80'
                    }`}
                    style={{ width: `${colWidth}px`, minWidth: `${colWidth}px`, maxWidth: `${colWidth}px` }}
                    title={`انقر لتحديد العمود ${col} بالكامل`}
                  >
                    <span>{col}</span>

                    {/* Touch & Mouse Interactive Column Resizing Handle (Left border in RTL) */}
                    <div
                      onMouseDown={(e) => {
                        e.stopPropagation();
                        e.preventDefault();
                        handleColResizeStart(col, e.clientX);
                      }}
                      onTouchStart={(e) => {
                        e.stopPropagation();
                        if (e.touches[0]) {
                          handleColResizeStart(col, e.touches[0].clientX);
                        }
                      }}
                      className={`absolute left-0 top-0 bottom-0 w-3 -ml-1.5 cursor-col-resize z-40 flex items-center justify-center transition-colors ${
                        isColResizing ? 'bg-emerald-600 w-1' : 'hover:bg-emerald-400/80 active:bg-emerald-600'
                      }`}
                      title={`سحب لتعديل عرض العمود ${col} (Touch/Drag to resize)`}
                    >
                      <div className="w-0.5 h-3 bg-slate-400 group-hover:bg-white rounded-full pointer-events-none" />
                    </div>
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody>
            {rows.map((rowNum) => {
              const parsedSel = parseCellAddress(selectedCell);
              const isRowInRange = rangeBounds 
                ? (rowNum >= rangeBounds.minRow && rowNum <= rangeBounds.maxRow) 
                : (parsedSel?.row === rowNum);
              const rowHeight = Math.round(getRowBaseHeight(rowNum) * zoomFactor);
              const isRowResizing = resizingRow?.row === rowNum;
              const rowHasWrappedCell = cols.some((col) => {
                const cData = sheet.data[`${col}${rowNum}`];
                return Boolean(cData?.wrapText);
              });

              return (
                <tr 
                  key={rowNum} 
                  className="hover:bg-slate-50/50"
                  style={rowHasWrappedCell ? { height: 'auto', minHeight: `${rowHeight}px` } : { height: `${rowHeight}px` }}
                >
                  {/* Row Number Header (1, 2, 3...) with Selection & Touch Resizing Handle */}
                  <td 
                    onClick={() => handleSelectRow(rowNum)}
                    className={`border-b border-l border-slate-300 font-medium text-center select-none sticky right-0 z-20 group cursor-pointer transition-colors ${
                      isRowInRange ? 'bg-[#e2efda] text-[#274e13] font-black ring-1 ring-[#70ad47]' : 'bg-slate-100 text-slate-600 hover:bg-slate-200/80'
                    }`}
                    style={{ 
                      width: `${Math.round(48 * zoomFactor)}px`,
                      minWidth: `${Math.round(48 * zoomFactor)}px`,
                      maxWidth: `${Math.round(48 * zoomFactor)}px`,
                      ...(rowHasWrappedCell ? { height: 'auto', minHeight: `${rowHeight}px` } : { height: `${rowHeight}px` })
                    }}
                    title={`انقر لتحديد الصف ${rowNum} بالكامل`}
                  >
                    <span>{rowNum}</span>

                    {/* Touch & Mouse Interactive Row Resizing Handle (Bottom border) */}
                    <div
                      onMouseDown={(e) => {
                        e.stopPropagation();
                        e.preventDefault();
                        handleRowResizeStart(rowNum, e.clientY);
                      }}
                      onTouchStart={(e) => {
                        e.stopPropagation();
                        if (e.touches[0]) {
                          handleRowResizeStart(rowNum, e.touches[0].clientY);
                        }
                      }}
                      className={`absolute bottom-0 left-0 right-0 h-3 -mb-1.5 cursor-row-resize z-30 flex items-center justify-center transition-colors ${
                        isRowResizing ? 'bg-emerald-600 h-1' : 'hover:bg-emerald-400/80 active:bg-emerald-600'
                      }`}
                      title={`سحب لتعديل ارتفاع الصف ${rowNum} (Touch/Drag to resize)`}
                    >
                      <div className="h-0.5 w-3 bg-slate-400 group-hover:bg-white rounded-full pointer-events-none" />
                    </div>
                  </td>

                  {/* Row Cells */}
                  {cols.map((col, colIdx) => {
                    const addr = `${col}${rowNum}`;

                    // If this cell is spanned and covered by a master merged cell, skip rendering
                    if (mergesInfo.coveredSet.has(addr)) {
                      return null;
                    }

                    const mergeMaster = mergesInfo.masterMap.get(addr);
                    const cell = sheet.data[addr];
                    const isSelected = selectedCell === addr;
                    const isCellEditing = isSelected && isEditing;

                    // Range calculation
                    const isRangeMulti = !!(rangeBounds && rangeBounds.count > 1);
                    const isInRange = isRangeMulti &&
                      colIdx >= rangeBounds.minCol && colIdx <= rangeBounds.maxCol &&
                      rowNum >= rangeBounds.minRow && rowNum <= rangeBounds.maxRow;

                    // Corner identification for RTL selection handles (Right-To-Left layout)
                    const isTopRightCorner = isRangeMulti
                      ? (rowNum === rangeBounds.minRow && colIdx === rangeBounds.minCol)
                      : isSelected;

                    const isBottomLeftCorner = isRangeMulti
                      ? (rowNum === rangeBounds.maxRow && colIdx === rangeBounds.maxCol)
                      : isSelected;

                    const isTopLeftCorner = isRangeMulti
                      ? (rowNum === rangeBounds.minRow && colIdx === rangeBounds.maxCol)
                      : isSelected;

                    const isBottomRightCorner = isRangeMulti
                      ? (rowNum === rangeBounds.maxRow && colIdx === rangeBounds.minCol)
                      : isSelected;

                    const middleRow = rangeBounds ? Math.floor((rangeBounds.minRow + rangeBounds.maxRow) / 2) : rowNum;

                    const isMiddleRightEdge = isRangeMulti
                      ? (colIdx === rangeBounds.minCol && rowNum === middleRow)
                      : isSelected;

                    const isMiddleLeftEdge = isRangeMulti
                      ? (colIdx === rangeBounds.maxCol && rowNum === middleRow)
                      : isSelected;

                    const colWidth = mergeMaster ? mergeMaster.width : Math.round(getColBaseWidth(col) * zoomFactor);
                    const cellHeight = mergeMaster ? mergeMaster.height : rowHeight;

                    // Compute displayed value
                    let displayVal = '';
                    if (cell) {
                      if (cell.formula && cell.formula.startsWith('=')) {
                        const calculated = evaluateFormula(cell.formula, sheet.data);
                        displayVal = formatFormulaResultSmart(cell.formula, calculated, sheet.data, cell.format);
                      } else {
                        displayVal = formatCellValue(cell.value || '', cell.format);
                      }
                    }

                    // Calculate custom border styling
                    let customBorderStyle: React.CSSProperties = {};
                    if (cell?.borderStyle === 'double_bottom') {
                      customBorderStyle = { borderBottom: `3px double ${cell.borderColor || '#0369a1'}` };
                    } else if (cell?.borderStyle === 'box') {
                      const colColor = cell.borderColor || '#15803d';
                      customBorderStyle = { borderTop: `2px solid ${colColor}`, borderBottom: `2px solid ${colColor}`, borderLeft: `2px solid ${colColor}`, borderRight: `2px solid ${colColor}` };
                    } else if (cell?.borderStyle === 'all') {
                      const colColor = cell.borderColor || '#94a3b8';
                      customBorderStyle = { borderTop: `1px solid ${colColor}`, borderBottom: `1px solid ${colColor}`, borderLeft: `1px solid ${colColor}`, borderRight: `1px solid ${colColor}` };
                    } else if (cell?.borderStyle === 'bottom') {
                      customBorderStyle = { borderBottom: `2px solid ${cell.borderColor || '#334155'}` };
                    }

                    // Range perimeter borders in RTL with Excel green (#16a34a)
                    const rangeBorders: React.CSSProperties = {};
                    if (isInRange) {
                      if (rowNum === rangeBounds.minRow) rangeBorders.borderTop = '2px solid #16a34a';
                      if (rowNum === rangeBounds.maxRow) rangeBorders.borderBottom = '2px solid #16a34a';
                      if (colIdx === rangeBounds.minCol) rangeBorders.borderRight = '2px solid #16a34a'; // minCol is Right in RTL
                      if (colIdx === rangeBounds.maxCol) rangeBorders.borderLeft = '2px solid #16a34a';  // maxCol is Left in RTL
                    }

                    // Single cell crisp outline (prevents border double-ups)
                    const singleCellOutline: React.CSSProperties = (isSelected && !isRangeMulti)
                      ? { outline: '2px solid #16a34a', outlineOffset: '-2px', zIndex: 10 }
                      : {};

                    // Get conditional formatting style if any
                    const condStyle = getConditionalStyle(addr, cell);
                    const isInFillPreview = Boolean(fillPreview?.targetAddrs.has(addr));

                    const stableRowId = cell?.rowId || `row_${rowNum}`;
                    const stableColKey = cell?.colKey || col;
                    const stableBindingKey = cell?.bindingKey || '';

                    return (
                      <td
                        key={addr}
                        id={`excel-cell-${addr}`}
                        data-cell-addr={addr}
                        data-cell-row-id={stableRowId}
                        data-cell-col-key={stableColKey}
                        data-cell-binding-key={stableBindingKey || undefined}
                        colSpan={mergeMaster ? mergeMaster.colspan : 1}
                        rowSpan={mergeMaster ? mergeMaster.rowspan : 1}
                        onClick={(e) => {
                          if (Date.now() < suppressClickAfterTouchUntilRef.current) return;
                          setSelectedImageId(null);
                          if (isEditing && selectedCell !== addr) onCommitInlineEdit();
                          if (e.shiftKey && selectedCell) {
                            onSelectRange?.({ start: selectedCell, end: addr });
                          } else {
                            onSelectCell(addr);
                            onSelectRange?.(null);
                          }
                        }}
                        onMouseDown={(e) => {
                          if (e.button !== 0 || Date.now() < suppressClickAfterTouchUntilRef.current) return;
                          if (isEditing && selectedCell !== addr) onCommitInlineEdit();
                          if (e.shiftKey && selectedCell) {
                            onSelectRange?.({ start: selectedCell, end: addr });
                          } else {
                            onSelectCell(addr);
                            onSelectRange?.(null);
                            const initialDrag = { startAddr: addr, currentAddr: addr };
                            dragSelectRef.current = initialDrag;
                            setDragSelectState(initialDrag);
                          }
                        }}
                        onTouchStart={(e) => {
                          const touch = e.touches[0];
                          if (!touch) return;
                          if (touchPendingRef.current?.timer) {
                            clearTimeout(touchPendingRef.current.timer);
                          }
                          const pending = {
                            addr,
                            startX: touch.clientX,
                            startY: touch.clientY,
                            moved: false,
                            longPressActive: false,
                            timer: setTimeout(() => {
                              const cur = touchPendingRef.current;
                              if (!cur || cur.moved || cur.addr !== addr) return;
                              cur.longPressActive = true;
                              if (isEditing && selectedCell !== addr) onCommitInlineEdit();
                              onSelectCell(addr);
                              onSelectRange?.(null);
                              const initialDrag = { startAddr: addr, currentAddr: addr };
                              dragSelectRef.current = initialDrag;
                              setDragSelectState(initialDrag);
                            }, 320),
                          };
                          touchPendingRef.current = pending;
                        }}
                        onTouchMove={(e) => {
                          const cur = touchPendingRef.current;
                          const touch = e.touches[0];
                          if (!cur || !touch || cur.longPressActive) return;
                          const dx = Math.abs(touch.clientX - cur.startX);
                          const dy = Math.abs(touch.clientY - cur.startY);
                          if (dx > 10 || dy > 10) {
                            cur.moved = true;
                            if (cur.timer) {
                              clearTimeout(cur.timer);
                              cur.timer = null;
                            }
                          }
                        }}
                        onTouchEnd={() => {
                          const cur = touchPendingRef.current;
                          touchPendingRef.current = null;
                          if (!cur) return;
                          if (cur.timer) {
                            clearTimeout(cur.timer);
                            cur.timer = null;
                          }
                          suppressClickAfterTouchUntilRef.current = Date.now() + 400;
                          if (!cur.moved && !cur.longPressActive) {
                            setSelectedImageId(null);
                            if (isEditing && selectedCell !== cur.addr) onCommitInlineEdit();
                            onSelectCell(cur.addr);
                            onSelectRange?.(null);
                          }
                        }}
                        onTouchCancel={() => {
                          if (touchPendingRef.current?.timer) {
                            clearTimeout(touchPendingRef.current.timer);
                          }
                          touchPendingRef.current = null;
                        }}
                        onDoubleClick={() => onCellDoubleClick(addr)}
                        onContextMenu={(e) => {
                          e.preventDefault();
                          setContextMenuState({ x: e.clientX, y: e.clientY, addr });
                        }}
                        className={`px-1.5 border-b border-l border-slate-300 relative group transition-colors select-none ${
                          isInFillPreview
                            ? 'bg-emerald-500/20 ring-1 ring-inset ring-emerald-500/60'
                            : isInRange
                            ? 'bg-[#70ad47]/10'
                            : ''
                        }`}
                        style={{
                          touchAction: 'manipulation',
                          width: `${colWidth}px`,
                          maxWidth: `${colWidth}px`,
                          ...(rowHasWrappedCell && !mergeMaster?.rowspan
                            ? { height: 'auto', minHeight: `${cellHeight}px` }
                            : { height: `${cellHeight}px` }),
                          backgroundColor: cell?.bg || condStyle.bg || (isInFillPreview ? 'rgba(22, 163, 74, 0.14)' : isInRange ? 'rgba(112, 173, 71, 0.08)' : (isDarkMode ? '#1e293b' : 'transparent')),
                          color: cell?.color || condStyle.color || (isDarkMode ? '#f1f5f9' : '#0f172a'),
                          fontWeight: cell?.bold ? 'bold' : 'normal',
                          fontStyle: cell?.italic ? 'italic' : 'normal',
                          textDecoration: [
                            cell?.underline ? 'underline' : '',
                            cell?.strike ? 'line-through' : ''
                          ].filter(Boolean).join(' ') || 'none',
                          fontFamily: cell?.fontFamily ? resolveFontStack(cell.fontFamily, 'excel') : undefined,
                          textAlign: (cell?.align as any) || (mergeMaster ? 'center' : (displayVal.match(/^[\d,.\s]+/) ? 'left' : 'right')),
                          verticalAlign: cell?.valign || 'middle',
                          direction: (cell?.direction as any) || undefined,
                          paddingRight: cell?.indent ? `${Math.round((cell.indent * 12 + 6) * zoomFactor)}px` : undefined,
                          whiteSpace: cell?.wrapText ? 'pre-wrap' : 'nowrap',
                          wordBreak: cell?.wrapText ? 'break-word' : 'normal',
                          overflowWrap: cell?.wrapText ? 'break-word' : 'normal',
                          overflow: (isBottomLeftCorner || isSelected || isInRange || dropdownOpenCell === addr || cell?.comment) ? 'visible' : 'hidden',
                          textOverflow: cell?.wrapText ? 'clip' : 'ellipsis',
                          fontSize: cell?.fontSize ? `${Math.round(cell.fontSize * zoomFactor)}px` : undefined,
                          ...customBorderStyle,
                          ...rangeBorders,
                          ...singleCellOutline,
                        }}
                      >
                        {/* Cell Comment Marker (مثلث برتقالي في زاوية الخلية) */}
                        {cell?.comment && (
                          <>
                            <div 
                              onClick={(e) => {
                                e.stopPropagation();
                                onOpenCommentModal?.(addr);
                              }}
                              className="absolute top-0 right-0 w-0 h-0 border-t-[8px] border-r-[8px] border-t-amber-500 border-r-transparent cursor-pointer z-15 hover:border-t-red-600"
                              title={`تعليق: ${cell.comment.author || 'المستخدم'}`}
                            />
                            {/* Hover Preview Tooltip */}
                            <div className="hidden group-hover:block absolute bottom-full right-0 mb-1 z-50 bg-slate-900 text-white text-[11px] p-2 rounded-lg shadow-xl border border-slate-700 w-52 pointer-events-none animate-in fade-in" dir="rtl">
                              <div className="font-bold text-[10px] text-amber-400 border-b border-slate-700 pb-1 mb-1 flex items-center justify-between">
                                <span>💬 {cell.comment.author || 'المستخدم'}</span>
                                <span className="text-[9px] text-slate-400 font-mono">{cell.comment.date ? new Date(cell.comment.date).toLocaleDateString('ar-EG') : ''}</span>
                              </div>
                              <div className="text-[11px] text-slate-200 leading-snug whitespace-normal break-words">
                                {cell.comment.text}
                              </div>
                              <div className="text-[9px] text-amber-300/80 mt-1 text-left">انقر باليمين للتعديل</div>
                            </div>
                          </>
                        )}

                        {/* Fill Handle - Bottom Left in RTL (+) Interactive Auto-Numbering & Fill Handle */}
                        {isBottomLeftCorner && !isEditing && (
                          <button
                            type="button"
                            onClick={(e) => {
                              e.stopPropagation();
                              e.preventDefault();
                            }}
                            onMouseDown={(e) => {
                              e.stopPropagation();
                              e.preventDefault();
                              const baseRange = activeRange || { start: addr, end: addr };
                              const initial = { startRange: baseRange, currentAddr: addr };
                              fillHandleRef.current = initial;
                              setFillHandleState(initial);
                            }}
                            onTouchStart={(e) => {
                              e.stopPropagation();
                              if (e.cancelable) e.preventDefault();
                              const baseRange = activeRange || { start: addr, end: addr };
                              const initial = { startRange: baseRange, currentAddr: addr };
                              fillHandleRef.current = initial;
                              setFillHandleState(initial);
                            }}
                            className="absolute -bottom-2 -left-2 w-[18px] h-[18px] rounded-full bg-[#16a34a] hover:bg-[#15803d] active:scale-110 text-white border-2 border-white shadow-md flex items-center justify-center z-[35] cursor-crosshair select-none transition-transform"
                            style={{
                              touchAction: 'none',
                              pointerEvents: fillHandleState ? 'none' : 'auto',
                            }}
                            title="اسحب زر + للترقيم والتعبئة التلقائية"
                          >
                            <Plus className="w-3 h-3 stroke-[3]" />
                          </button>
                        )}

                        {/* Top-Right Corner Handle (مقبض الزاوية العلوية اليمنى) */}
                        {isTopRightCorner && !isEditing && (
                          <div
                            onMouseDown={(e) => {
                              e.stopPropagation();
                              e.preventDefault();
                              const fixedAnchor = isRangeMulti && rangeBounds ? `${colIndexToLetter(rangeBounds.maxCol)}${rangeBounds.maxRow}` : addr;
                              const initialDrag = { startAddr: fixedAnchor, currentAddr: addr };
                              dragSelectRef.current = initialDrag;
                              setDragSelectState(initialDrag);
                            }}
                            onTouchStart={(e) => {
                              e.stopPropagation();
                              if (e.cancelable) e.preventDefault();
                              const fixedAnchor = isRangeMulti && rangeBounds ? `${colIndexToLetter(rangeBounds.maxCol)}${rangeBounds.maxRow}` : addr;
                              const initialDrag = { startAddr: fixedAnchor, currentAddr: addr };
                              dragSelectRef.current = initialDrag;
                              setDragSelectState(initialDrag);
                            }}
                            className="excel-cell-handle excel-handle-top-right"
                            title="مقبض الزاوية العلوية اليمنى"
                          />
                        )}

                        {/* Top-Left Corner Handle (مقبض الزاوية العلوية اليسرى) */}
                        {isTopLeftCorner && !isEditing && (
                          <div
                            onMouseDown={(e) => {
                              e.stopPropagation();
                              e.preventDefault();
                              const fixedAnchor = isRangeMulti && rangeBounds ? `${colIndexToLetter(rangeBounds.minCol)}${rangeBounds.maxRow}` : addr;
                              const initialDrag = { startAddr: fixedAnchor, currentAddr: addr };
                              dragSelectRef.current = initialDrag;
                              setDragSelectState(initialDrag);
                            }}
                            onTouchStart={(e) => {
                              e.stopPropagation();
                              if (e.cancelable) e.preventDefault();
                              const fixedAnchor = isRangeMulti && rangeBounds ? `${colIndexToLetter(rangeBounds.minCol)}${rangeBounds.maxRow}` : addr;
                              const initialDrag = { startAddr: fixedAnchor, currentAddr: addr };
                              dragSelectRef.current = initialDrag;
                              setDragSelectState(initialDrag);
                            }}
                            className="excel-cell-handle excel-handle-top-left"
                            title="مقبض الزاوية العلوية اليسرى"
                          />
                        )}

                        {/* Bottom-Right Corner Handle (مقبض الزاوية السفلية اليمنى) */}
                        {isBottomRightCorner && !isEditing && (
                          <div
                            onMouseDown={(e) => {
                              e.stopPropagation();
                              e.preventDefault();
                              const fixedAnchor = isRangeMulti && rangeBounds ? `${colIndexToLetter(rangeBounds.maxCol)}${rangeBounds.minRow}` : addr;
                              const initialDrag = { startAddr: fixedAnchor, currentAddr: addr };
                              dragSelectRef.current = initialDrag;
                              setDragSelectState(initialDrag);
                            }}
                            onTouchStart={(e) => {
                              e.stopPropagation();
                              if (e.cancelable) e.preventDefault();
                              const fixedAnchor = isRangeMulti && rangeBounds ? `${colIndexToLetter(rangeBounds.maxCol)}${rangeBounds.minRow}` : addr;
                              const initialDrag = { startAddr: fixedAnchor, currentAddr: addr };
                              dragSelectRef.current = initialDrag;
                              setDragSelectState(initialDrag);
                            }}
                            className="excel-cell-handle excel-handle-bottom-right"
                            title="مقبض الزاوية السفلية اليمنى"
                          />
                        )}

                        {/* Middle-Right Side Handle (مقبض الحافة الجانبية اليمنى لتغيير العرض باللمس) */}
                        {isMiddleRightEdge && !isEditing && (
                          <div
                            onMouseDown={(e) => {
                              e.stopPropagation();
                              e.preventDefault();
                              const fixedAnchor = isRangeMulti && rangeBounds ? `${colIndexToLetter(rangeBounds.maxCol)}${rangeBounds.minRow}` : addr;
                              const initialDrag = { startAddr: fixedAnchor, currentAddr: addr };
                              dragSelectRef.current = initialDrag;
                              setDragSelectState(initialDrag);
                            }}
                            onTouchStart={(e) => {
                              e.stopPropagation();
                              if (e.cancelable) e.preventDefault();
                              const fixedAnchor = isRangeMulti && rangeBounds ? `${colIndexToLetter(rangeBounds.maxCol)}${rangeBounds.minRow}` : addr;
                              const initialDrag = { startAddr: fixedAnchor, currentAddr: addr };
                              dragSelectRef.current = initialDrag;
                              setDragSelectState(initialDrag);
                            }}
                            className="excel-cell-handle excel-handle-middle-right"
                            title="مقبض الجانب الأيمن (توسيع/تضييق عرض التحديد أفقياً باللمس)"
                          />
                        )}

                        {/* Middle-Left Side Handle (مقبض الحافة الجانبية اليسرى لتغيير العرض باللمس) */}
                        {isMiddleLeftEdge && !isEditing && (
                          <div
                            onMouseDown={(e) => {
                              e.stopPropagation();
                              e.preventDefault();
                              const fixedAnchor = isRangeMulti && rangeBounds ? `${colIndexToLetter(rangeBounds.minCol)}${rangeBounds.minRow}` : addr;
                              const initialDrag = { startAddr: fixedAnchor, currentAddr: addr };
                              dragSelectRef.current = initialDrag;
                              setDragSelectState(initialDrag);
                            }}
                            onTouchStart={(e) => {
                              e.stopPropagation();
                              if (e.cancelable) e.preventDefault();
                              const fixedAnchor = isRangeMulti && rangeBounds ? `${colIndexToLetter(rangeBounds.minCol)}${rangeBounds.minRow}` : addr;
                              const initialDrag = { startAddr: fixedAnchor, currentAddr: addr };
                              dragSelectRef.current = initialDrag;
                              setDragSelectState(initialDrag);
                            }}
                            className="excel-cell-handle excel-handle-middle-left"
                            title="مقبض الجانب الأيسر (توسيع/تضييق عرض التحديد أفقياً باللمس)"
                          />
                        )}

                        {/* Merge badge indicator for merged cell */}
                        {mergeMaster && (
                          <span className="absolute top-0.5 left-0.5 px-1 py-0.2 bg-emerald-100 text-emerald-800 text-[8px] font-bold rounded opacity-0 group-hover:opacity-80 transition-opacity pointer-events-none">
                            ⛶ مدمجة ({mergeMaster.colspan}×{mergeMaster.rowspan})
                          </span>
                        )}

                        {/* Dynamic Visible Dropdown Arrow & Popup Menu */}
                        {cell?.dropdownOptions && cell.dropdownOptions.length > 0 && (
                          <>
                            <div
                              onClick={(e) => {
                                e.stopPropagation();
                                setDropdownOpenCell(dropdownOpenCell === addr ? null : addr);
                              }}
                              className="absolute left-1 top-1/2 -translate-y-1/2 w-4 h-4 bg-emerald-100 hover:bg-emerald-200 text-emerald-900 rounded-[2px] flex items-center justify-center text-[9px] font-bold cursor-pointer z-25 shadow-xs transition"
                              title="قائمة منسدلة ديناميكية"
                            >
                              ▼
                            </div>

                            {dropdownOpenCell === addr && (
                              <div className="absolute top-full left-0 z-60 bg-white border border-emerald-500 rounded-lg shadow-2xl py-1.5 min-w-[160px] max-w-[240px] max-h-60 overflow-y-auto animate-in fade-in zoom-in-95 duration-150" dir="rtl">
                                <div className="px-3 py-1 bg-emerald-50 text-emerald-900 font-bold text-[11px] border-b border-emerald-100 flex items-center justify-between">
                                  <span>📌 قائمة منسدلة ({addr})</span>
                                  <button onClick={() => setDropdownOpenCell(null)} className="text-slate-400 hover:text-slate-700 font-bold">×</button>
                                </div>
                                <div className="py-1">
                                  {cell.dropdownOptions.map((opt, optIdx) => (
                                    <button
                                      key={optIdx}
                                      onClick={(e) => {
                                        e.stopPropagation();
                                        onUpdateCell(addr, { value: opt });
                                        setDropdownOpenCell(null);
                                      }}
                                      className={`w-full text-right px-3 py-1.5 text-xs hover:bg-emerald-100 transition flex items-center justify-between ${
                                        cell.value === opt ? 'bg-emerald-50 text-emerald-900 font-bold' : 'text-slate-700'
                                      }`}
                                    >
                                      <span>{opt}</span>
                                      {cell.value === opt && <span className="text-emerald-600 font-black">✓</span>}
                                    </button>
                                  ))}
                                </div>
                              </div>
                            )}
                          </>
                        )}

                        {isCellEditing ? (
                          (cell?.wrapText || inlineValue.includes('\n')) ? (
                            <textarea
                              ref={inlineInputRef as React.RefObject<HTMLTextAreaElement>}
                              inputMode={suppressSystemKeyboard ? 'none' : 'text'}
                              value={inlineValue}
                              onChange={(e) => setInlineValue(e.target.value)}
                              onBlur={onCommitInlineEdit}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter' && !e.shiftKey) {
                                  e.preventDefault();
                                  e.stopPropagation();
                                  onCommitInlineEdit();
                                } else if (e.key === 'Escape') {
                                  e.stopPropagation();
                                  setIsEditing(false);
                                }
                              }}
                              className="excel-inline-editor absolute inset-0 w-full h-full px-1.5 py-1 bg-white text-slate-900 font-medium focus:outline-none border-2 border-emerald-600 z-20 resize-none leading-snug"
                              style={{ fontSize: `${Math.round((cell?.fontSize || 12) * zoomFactor)}px` }}
                              dir="auto"
                            />
                          ) : (
                            <input
                              ref={inlineInputRef as React.RefObject<HTMLInputElement>}
                              type="text"
                              inputMode={suppressSystemKeyboard ? 'none' : 'text'}
                              value={inlineValue}
                              onChange={(e) => setInlineValue(e.target.value)}
                              onBlur={onCommitInlineEdit}
                              className="excel-inline-editor absolute inset-0 w-full h-full px-1.5 bg-white text-slate-900 font-medium focus:outline-none border-2 border-emerald-600 z-20"
                              style={{ fontSize: `${Math.round((cell?.fontSize || 12) * zoomFactor)}px` }}
                              dir="auto"
                            />
                          )
                        ) : (
                          <span
                            className={
                              cell?.wrapText
                                ? 'block whitespace-pre-wrap break-words leading-snug py-1'
                                : 'block truncate'
                            }
                          >
                            {displayVal}
                          </span>
                        )}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>



        {/* Movable & Resizable Spreadsheet Images */}
        {(sheet.images || []).map((img) => {
          if (!img.url || !img.url.trim()) return null;
          const isSelected = selectedImageId === img.id;
          const isBroken = brokenImageIds.has(img.id);
          const toolbarBelow = img.y < 36;

          const frameClass =
            img.frameStyle === 'classic'
              ? 'border-4 border-white shadow-md'
              : img.frameStyle === 'gold'
              ? 'border-4 border-amber-400 shadow-lg'
              : img.frameStyle === 'rounded'
              ? 'rounded-2xl overflow-hidden border border-slate-200 shadow-sm'
              : img.frameStyle === 'shadow'
              ? 'shadow-2xl rounded-lg overflow-hidden'
              : '';

          const filterValue =
            img.imageEffect === 'grayscale'
              ? 'grayscale(100%)'
              : img.imageEffect === 'sepia'
              ? 'sepia(85%)'
              : img.imageEffect === 'brightness'
              ? 'brightness(1.25)'
              : img.imageEffect === 'contrast'
              ? 'contrast(1.35)'
              : undefined;

          return (
            <div
              key={img.id}
              onClick={(e) => {
                e.stopPropagation();
                setSelectedImageId(img.id);
              }}
              onMouseDown={(e) => {
                if (e.button !== 0) return;
                e.stopPropagation();
                setSelectedImageId(img.id);
                setDragImageState({
                  id: img.id,
                  startX: e.clientX,
                  startY: e.clientY,
                  origX: img.x,
                  origY: img.y,
                });
              }}
              onTouchStart={(e) => {
                e.stopPropagation();
                setSelectedImageId(img.id);
                const touch = e.touches[0];
                if (touch) {
                  setDragImageState({
                    id: img.id,
                    startX: touch.clientX,
                    startY: touch.clientY,
                    origX: img.x,
                    origY: img.y,
                  });
                }
              }}
              style={{
                position: 'absolute',
                top: `${img.y}px`,
                left: `${img.x}px`,
                width: `${img.width}px`,
                height: `${img.height}px`,
                zIndex: isSelected ? 35 : 25,
                touchAction: 'none',
              }}
              className={`group select-none cursor-move transition-shadow ${frameClass} ${
                isSelected ? 'ring-2 ring-blue-600 shadow-xl' : 'hover:ring-1 hover:ring-blue-400'
              }`}
            >
              {/* Floating control bar for active image */}
              {isSelected && (
                <div
                  className={`absolute ${toolbarBelow ? '-bottom-9' : '-top-8'} right-0 bg-white/95 backdrop-blur-xs border border-slate-300 rounded-md shadow-lg px-1.5 py-0.5 flex items-center gap-1 text-[10px] z-40 no-print`}
                  onClick={(e) => e.stopPropagation()}
                  onMouseDown={(e) => e.stopPropagation()}
                  onTouchStart={(e) => e.stopPropagation()}
                >
                  <div
                    onMouseDown={(e) => {
                      e.stopPropagation();
                      setDragImageState({
                        id: img.id,
                        startX: e.clientX,
                        startY: e.clientY,
                        origX: img.x,
                        origY: img.y,
                      });
                    }}
                    onTouchStart={(e) => {
                      e.stopPropagation();
                      const touch = e.touches[0];
                      if (touch) {
                        setDragImageState({
                          id: img.id,
                          startX: touch.clientX,
                          startY: touch.clientY,
                          origX: img.x,
                          origY: img.y,
                        });
                      }
                    }}
                    style={{ touchAction: 'none' }}
                    className="p-1 hover:bg-slate-100 rounded cursor-move text-slate-700"
                    title="سحب وتحريك الصورة"
                  >
                    <Move className="w-3 h-3" />
                  </div>
                  <button
                    type="button"
                    onClick={() => handleScaleImage(img.id, 1.2)}
                    className="p-0.5 hover:bg-blue-50 text-blue-700 font-bold px-1.5 rounded cursor-pointer"
                    title="تكبير +"
                  >
                    +
                  </button>
                  <button
                    type="button"
                    onClick={() => handleScaleImage(img.id, 0.8)}
                    className="p-0.5 hover:bg-blue-50 text-blue-700 font-bold px-1.5 rounded cursor-pointer"
                    title="تصغير -"
                  >
                    -
                  </button>
                  <button
                    type="button"
                    onClick={() => handleRotateImage(img.id)}
                    className="p-1 hover:bg-indigo-50 text-indigo-700 rounded cursor-pointer"
                    title="تدوير 90 درجة"
                  >
                    <RotateCw className="w-3 h-3" />
                  </button>
                  <button
                    type="button"
                    onClick={() => handleDeleteImage(img.id)}
                    className="p-1 hover:bg-rose-50 text-rose-600 rounded cursor-pointer"
                    title="حذف الصورة"
                  >
                    <Trash2 className="w-3 h-3" />
                  </button>
                </div>
              )}

              {/* Image or graceful fallback on broken URL */}
              {isBroken ? (
                <div className="w-full h-full bg-rose-50/95 border border-dashed border-rose-300 rounded-lg flex flex-col items-center justify-center gap-1.5 p-2 text-center">
                  <ImageIcon className="w-6 h-6 text-rose-400" />
                  <span className="text-[10px] font-bold text-rose-700">تعذر تحميل الصورة</span>
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      handleDeleteImage(img.id);
                    }}
                    className="px-2 py-0.5 bg-rose-600 text-white rounded text-[10px] font-bold hover:bg-rose-700"
                  >
                    إزالة
                  </button>
                </div>
              ) : (
                <img
                  src={img.url}
                  alt="صورة مدرجة في الجدول"
                  referrerPolicy="no-referrer"
                  draggable={false}
                  onError={() => {
                    setBrokenImageIds((prev) => {
                      const next = new Set(prev);
                      next.add(img.id);
                      return next;
                    });
                  }}
                  style={{
                    transform: img.rotation ? `rotate(${img.rotation}deg)` : undefined,
                    filter: filterValue,
                  }}
                  className="w-full h-full object-contain pointer-events-none transition-transform"
                />
              )}

              {/* Touch & Mouse Resize Handle on bottom-left */}
              {isSelected && (
                <div
                  onMouseDown={(e) => {
                    e.stopPropagation();
                    setResizeImageState({
                      id: img.id,
                      startX: e.clientX,
                      startY: e.clientY,
                      origX: img.x,
                      origW: img.width,
                      origH: img.height,
                    });
                  }}
                  onTouchStart={(e) => {
                    e.stopPropagation();
                    const touch = e.touches[0];
                    if (touch) {
                      setResizeImageState({
                        id: img.id,
                        startX: touch.clientX,
                        startY: touch.clientY,
                        origX: img.x,
                        origW: img.width,
                        origH: img.height,
                      });
                    }
                  }}
                  style={{ touchAction: 'none' }}
                  className="absolute -bottom-1 -left-1 w-5 h-5 bg-blue-600 border-2 border-white rounded-full cursor-nesw-resize z-40 shadow-md flex items-center justify-center"
                  title="سحب لتغيير أبعاد الصورة"
                />
              )}
            </div>
          );
        })}

        {/* Interactive Charts Overlay (المخططات البيانية التفاعلية) */}
        <ExcelChartOverlay
          charts={sheet.charts || []}
          sheet={sheet}
          onUpdateChart={(chartId, updates, isContinuous) => {
            const updated = (sheet.charts || []).map((c) => (c.id === chartId ? { ...c, ...updates } : c));
            onUpdateSheetCharts?.(updated, isContinuous);
          }}
          onDeleteChart={(chartId) => {
            const updated = (sheet.charts || []).filter((c) => c.id !== chartId);
            onUpdateSheetCharts?.(updated, false);
          }}
        />
        </div>
      </div>

      {/* Right-Click Context Menu Popup */}
      {contextMenuState && (
        <div 
          className="fixed z-50 bg-white rounded-xl shadow-2xl border border-slate-300 py-1.5 w-64 max-h-[85vh] overflow-y-auto text-right animate-in fade-in"
          style={{ top: `${Math.max(8, Math.min(window.innerHeight - 400, contextMenuState.y))}px`, left: `${Math.max(8, Math.min(window.innerWidth - 270, contextMenuState.x))}px` }}
          onClick={(e) => e.stopPropagation()}
          dir="rtl"
        >
          <div className="px-3 py-1.5 bg-slate-100 font-bold text-slate-700 border-b border-slate-200 text-xs flex items-center justify-between">
            <span>⚙️ الخلية ({contextMenuState.addr})</span>
            <button onClick={() => setContextMenuState(null)} className="text-slate-400 hover:text-slate-700 font-bold">✕</button>
          </div>
          <div className="py-1">
            <button
              onClick={() => {
                onUndo?.();
                setContextMenuState(null);
              }}
              disabled={!canUndo}
              className={`w-full text-right px-3 py-2 text-xs font-semibold transition flex items-center justify-between ${
                canUndo
                  ? 'hover:bg-emerald-50 text-slate-700 cursor-pointer'
                  : 'opacity-40 cursor-not-allowed text-slate-400'
              }`}
            >
              <span className="flex items-center gap-1.5">
                <Undo2 className="w-3.5 h-3.5 text-emerald-700" />
                <span>تراجع (Undo)</span>
              </span>
              <span className="text-[10px] text-slate-400 font-mono">Ctrl+Z</span>
            </button>
            <button
              onClick={() => {
                onRedo?.();
                setContextMenuState(null);
              }}
              disabled={!canRedo}
              className={`w-full text-right px-3 py-2 text-xs font-semibold transition flex items-center justify-between border-b border-slate-100 ${
                canRedo
                  ? 'hover:bg-emerald-50 text-slate-700 cursor-pointer'
                  : 'opacity-40 cursor-not-allowed text-slate-400'
              }`}
            >
              <span className="flex items-center gap-1.5">
                <Redo2 className="w-3.5 h-3.5 text-emerald-700" />
                <span>تقدم / إعادة (Redo)</span>
              </span>
              <span className="text-[10px] text-slate-400 font-mono">Ctrl+Y</span>
            </button>
            <button
              onClick={() => {
                handleCopy(contextMenuState.addr);
                setContextMenuState(null);
              }}
              className="w-full text-right px-3 py-2 hover:bg-emerald-50 text-xs font-semibold text-slate-700 transition flex items-center justify-between cursor-pointer"
            >
              <span className="flex items-center gap-1.5">
                <Copy className="w-3.5 h-3.5 text-slate-600" />
                <span>نسخ المحتوى (Copy)</span>
              </span>
              <span className="text-[10px] text-slate-400 font-mono">Ctrl+C</span>
            </button>
            <button
              onClick={() => {
                handlePaste(contextMenuState.addr);
                setContextMenuState(null);
              }}
              className="w-full text-right px-3 py-2 hover:bg-emerald-50 text-xs font-semibold text-slate-700 transition flex items-center justify-between cursor-pointer"
            >
              <span className="flex items-center gap-1.5">
                <Clipboard className="w-3.5 h-3.5 text-emerald-600" />
                <span>لصق المحتوى (Paste)</span>
              </span>
              <span className="text-[10px] text-slate-400 font-mono">Ctrl+V</span>
            </button>
            <button
              onClick={() => {
                handleDelete(contextMenuState.addr);
                setContextMenuState(null);
              }}
              className="w-full text-right px-3 py-2 hover:bg-rose-50 text-xs font-semibold text-rose-700 transition flex items-center justify-between cursor-pointer border-b border-slate-100"
              title="حذف المحتوى من الخلية أو النطاق المحدد (Delete / Backspace)"
            >
              <span className="flex items-center gap-1.5">
                <Trash2 className="w-3.5 h-3.5 text-rose-600" />
                <span>حذف المحتوى (Delete Content)</span>
              </span>
              <span className="text-[10px] text-rose-500 font-mono">Delete</span>
            </button>
            <button
              onClick={() => {
                handleCopyFormatLocal(contextMenuState.addr);
                setContextMenuState(null);
              }}
              className="w-full text-right px-3 py-2 hover:bg-amber-50 text-xs font-semibold text-slate-700 transition flex items-center justify-between cursor-pointer"
            >
              <span className="flex items-center gap-1.5">
                <Paintbrush className="w-3.5 h-3.5 text-amber-600" />
                <span>نسخ التنسيق (Copy Format)</span>
              </span>
              <span className="text-[10px] text-amber-600 font-bold">تنسيق</span>
            </button>
            <button
              onClick={() => {
                handlePasteFormatLocal(contextMenuState.addr);
                setContextMenuState(null);
              }}
              disabled={!effectiveCopiedFormat}
              className={`w-full text-right px-3 py-2 text-xs font-semibold transition flex items-center justify-between border-b border-slate-100 ${
                effectiveCopiedFormat
                  ? 'hover:bg-emerald-50 text-emerald-800 cursor-pointer'
                  : 'opacity-45 cursor-not-allowed text-slate-400'
              }`}
            >
              <span className="flex items-center gap-1.5">
                <Palette className="w-3.5 h-3.5 text-emerald-600" />
                <span>لصق التنسيق (Paste Format)</span>
              </span>
              <span className="text-[10px] text-emerald-600 font-bold">
                {effectiveCopiedFormat ? 'جاهز' : '—'}
              </span>
            </button>
            {rangeBounds && rangeBounds.count > 1 && (
              <button
                onClick={() => {
                  handleAutoFillSelectedRange();
                  setContextMenuState(null);
                }}
                className="w-full text-right px-3 py-2 hover:bg-emerald-50 text-xs font-semibold text-emerald-800 transition flex items-center justify-between cursor-pointer border-b border-slate-100"
              >
                <span className="flex items-center gap-1.5">
                  <Plus className="w-3.5 h-3.5 text-emerald-700" />
                  <span>ترقيم وتعبئة تسلسلية للمحدد (+)</span>
                </span>
                <span className="text-[10px] text-emerald-600 font-bold">AutoFill</span>
              </button>
            )}
            <button
              onClick={() => {
                onOpenCommentModal?.(contextMenuState.addr);
                setContextMenuState(null);
              }}
              className="w-full text-right px-3 py-2 hover:bg-emerald-50 text-xs font-semibold text-slate-700 transition flex items-center justify-between"
            >
              <span>إضافة / تعديل تعليق (Comment)</span>
              <span className="text-[10px] text-amber-600 font-bold">💬</span>
            </button>
            <button
              onClick={() => {
                onUpdateCell(contextMenuState.addr, { bold: !sheet.data[contextMenuState.addr]?.bold });
                setContextMenuState(null);
              }}
              className="w-full text-right px-3 py-2 hover:bg-emerald-50 text-xs font-semibold text-slate-700 transition flex items-center justify-between"
            >
              <span>تنسيق غامق (Bold)</span>
              <span className="text-[10px] text-blue-600 font-bold">B</span>
            </button>
            <button
              onClick={() => {
                const nextWrap = !sheet.data[contextMenuState.addr]?.wrapText;
                if (rangeBounds && rangeBounds.count > 1 && onUpdateCellsBatch) {
                  const updates: Record<string, Partial<CellData>> = {};
                  for (let r = rangeBounds.minRow; r <= rangeBounds.maxRow; r++) {
                    for (let c = rangeBounds.minCol; c <= rangeBounds.maxCol; c++) {
                      updates[`${colIndexToLetter(c)}${r}`] = { wrapText: nextWrap };
                    }
                  }
                  onUpdateCellsBatch(updates);
                } else {
                  onUpdateCell(contextMenuState.addr, { wrapText: nextWrap });
                }
                setContextMenuState(null);
              }}
              className="w-full text-right px-3 py-2 hover:bg-emerald-50 text-xs font-semibold text-slate-700 transition flex items-center justify-between"
            >
              <span className="flex items-center gap-1.5">
                <WrapText className="w-3.5 h-3.5 text-emerald-700" />
                <span>التفاف النص (Wrap Text)</span>
              </span>
              <span className="text-[10px] text-emerald-700 font-bold">
                {sheet.data[contextMenuState.addr]?.wrapText ? 'مفعّل ✓' : 'تفعيل'}
              </span>
            </button>
            {onOpenImageModal && (
              <button
                onClick={() => {
                  onOpenImageModal();
                  setContextMenuState(null);
                }}
                className="w-full text-right px-3 py-2 hover:bg-blue-50 text-xs font-semibold text-blue-800 transition flex items-center justify-between border-t border-slate-100"
              >
                <span className="flex items-center gap-1.5">
                  <ImageIcon className="w-3.5 h-3.5 text-blue-600" />
                  <span>إدراج صورة في الجدول 📷</span>
                </span>
                <span className="text-[10px] text-blue-600 font-bold">صورة</span>
              </button>
            )}
            {onInsertChart && (
              <>
                <button
                  onClick={() => {
                    onInsertChart('column');
                    setContextMenuState(null);
                  }}
                  className="w-full text-right px-3 py-2 hover:bg-emerald-50 text-xs font-semibold text-emerald-800 transition flex items-center justify-between border-t border-slate-100"
                >
                  <span>إنشاء مخطط عمودي من التحديد 📊</span>
                  <span className="text-[10px] text-emerald-600 font-bold">Recharts</span>
                </button>
                <button
                  onClick={() => {
                    onInsertChart('pie');
                    setContextMenuState(null);
                  }}
                  className="w-full text-right px-3 py-2 hover:bg-emerald-50 text-xs font-semibold text-emerald-800 transition flex items-center justify-between"
                >
                  <span>إنشاء مخطط دائري من التحديد 🥧</span>
                  <span className="text-[10px] text-emerald-600 font-bold">Pie</span>
                </button>
              </>
            )}
            {onOpenChartModal && (
              <button
                onClick={() => {
                  onOpenChartModal();
                  setContextMenuState(null);
                }}
                className="w-full text-right px-3 py-2 hover:bg-purple-50 text-xs font-semibold text-purple-800 transition flex items-center justify-between"
              >
                <span>معالج الرسوم والمخططات البيانية... ✨</span>
                <span className="text-[10px] text-purple-600 font-bold">متقدم</span>
              </button>
            )}
            <button
              onClick={() => {
                handleDelete(contextMenuState.addr);
                setContextMenuState(null);
              }}
              className="w-full text-right px-3 py-2 hover:bg-rose-50 text-xs font-semibold text-rose-700 transition flex items-center justify-between border-t border-slate-100 mt-1 pt-1 cursor-pointer"
            >
              <span className="flex items-center gap-1.5">
                <Trash2 className="w-3.5 h-3.5 text-rose-600" />
                <span>حذف المحتوى (Clear Content)</span>
              </span>
              <span className="text-[10px] text-rose-500 font-mono">Delete</span>
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
