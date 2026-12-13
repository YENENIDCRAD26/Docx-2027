import React, { useEffect, useRef, useState } from 'react';
import { ImageInteractiveToolMode } from '../../utils/imageProcessing';

interface InlineImageCanvasOverlayProps {
  toolMode: ImageInteractiveToolMode;
  width: number;
  height: number;
  brushSize: number;
  brushHardness: number;
  cropBounds: { top: number; right: number; bottom: number; left: number };
  onChangeCropBounds: (bounds: { top: number; right: number; bottom: number; left: number }) => void;
  polygonPoints: Array<{ x: number; y: number }>;
  onChangePolygonPoints: (pts: Array<{ x: number; y: number }>) => void;
  strokeCanvasRef: React.MutableRefObject<HTMLCanvasElement | null>;
  onStrokeReady?: () => void;
}

export const InlineImageCanvasOverlay: React.FC<InlineImageCanvasOverlayProps> = ({
  toolMode,
  width,
  height,
  brushSize,
  brushHardness,
  cropBounds,
  onChangeCropBounds,
  polygonPoints,
  onChangePolygonPoints,
  strokeCanvasRef,
  onStrokeReady,
}) => {
  const overlayRef = useRef<HTMLDivElement>(null);
  const drawCanvasRef = useRef<HTMLCanvasElement>(null);
  const [isDrawing, setIsDrawing] = useState(false);
  const lastBrushPtRef = useRef<{ px: number; py: number } | null>(null);

  const cropDragRef = useRef<{
    handle: 'move' | 'nw' | 'ne' | 'sw' | 'se' | 'n' | 's' | 'w' | 'e';
    startX: number;
    startY: number;
    startBounds: { top: number; right: number; bottom: number; left: number };
  } | null>(null);

  useEffect(() => {
    strokeCanvasRef.current = drawCanvasRef.current;
  }, [toolMode, width, height, strokeCanvasRef]);

  // Clear or redraw vector polygon when polygonPoints change
  useEffect(() => {
    if (toolMode !== 'crop-free' && toolMode !== 'cutout-lasso') return;
    const canvas = drawCanvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;

    ctx.clearRect(0, 0, canvas.width, canvas.height);
    if (polygonPoints.length === 0) return;

    ctx.save();
    ctx.beginPath();
    polygonPoints.forEach((pt, idx) => {
      const px = pt.x * canvas.width;
      const py = pt.y * canvas.height;
      if (idx === 0) ctx.moveTo(px, py);
      else ctx.lineTo(px, py);
    });
    if (polygonPoints.length > 2) {
      ctx.closePath();
      ctx.fillStyle = toolMode === 'crop-free' ? 'rgba(16, 185, 129, 0.22)' : 'rgba(239, 68, 68, 0.22)';
      ctx.fill();
    }
    ctx.lineWidth = 2.5;
    ctx.setLineDash([6, 4]);
    ctx.strokeStyle = toolMode === 'crop-free' ? '#059669' : '#dc2626';
    ctx.stroke();

    // Draw start anchor dot
    const first = polygonPoints[0];
    ctx.setLineDash([]);
    ctx.beginPath();
    ctx.arc(first.x * canvas.width, first.y * canvas.height, 4.5, 0, Math.PI * 2);
    ctx.fillStyle = '#ffffff';
    ctx.fill();
    ctx.lineWidth = 2;
    ctx.stroke();
    ctx.restore();
  }, [polygonPoints, toolMode, width, height]);

  // Reset brush canvas when switching to brush/eraser mode
  useEffect(() => {
    if (toolMode !== 'cutout-brush' && toolMode !== 'cutout-eraser') return;
    const canvas = drawCanvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    ctx.clearRect(0, 0, canvas.width, canvas.height);
  }, [toolMode]);

  useEffect(() => {
    if (toolMode !== 'crop-rect') return;
    const onMove = (e: PointerEvent) => {
      const drag = cropDragRef.current;
      if (!drag || width <= 0 || height <= 0) return;
      const dxPct = ((e.clientX - drag.startX) / width) * 100;
      const dyPct = ((e.clientY - drag.startY) / height) * 100;
      const minGap = 10;
      const b = drag.startBounds;

      if (drag.handle === 'move') {
        const curW = 100 - b.left - b.right;
        const curH = 100 - b.top - b.bottom;
        const nextLeft = Math.max(0, Math.min(100 - curW, b.left + dxPct));
        const nextRight = Math.max(0, 100 - curW - nextLeft);
        const nextTop = Math.max(0, Math.min(100 - curH, b.top + dyPct));
        const nextBottom = Math.max(0, 100 - curH - nextTop);
        onChangeCropBounds({
          top: Math.round(nextTop * 10) / 10,
          bottom: Math.round(nextBottom * 10) / 10,
          left: Math.round(nextLeft * 10) / 10,
          right: Math.round(nextRight * 10) / 10,
        });
        return;
      }

      const next = { ...b };
      if (drag.handle.includes('n')) {
        next.top = Math.round(Math.max(0, Math.min(100 - b.bottom - minGap, b.top + dyPct)) * 10) / 10;
      }
      if (drag.handle.includes('s')) {
        next.bottom = Math.round(Math.max(0, Math.min(100 - b.top - minGap, b.bottom - dyPct)) * 10) / 10;
      }
      if (drag.handle.includes('w')) {
        next.left = Math.round(Math.max(0, Math.min(100 - b.right - minGap, b.left + dxPct)) * 10) / 10;
      }
      if (drag.handle.includes('e')) {
        next.right = Math.round(Math.max(0, Math.min(100 - b.left - minGap, b.right - dxPct)) * 10) / 10;
      }
      onChangeCropBounds(next);
    };

    const onUp = () => {
      cropDragRef.current = null;
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    return () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };
  }, [toolMode, width, height, onChangeCropBounds]);

  if (toolMode === 'none') return null;

  if (toolMode === 'crop-rect') {
    const startCropHandle = (
      handle: 'move' | 'nw' | 'ne' | 'sw' | 'se' | 'n' | 's' | 'w' | 'e',
      e: React.PointerEvent
    ) => {
      e.preventDefault();
      e.stopPropagation();
      cropDragRef.current = {
        handle,
        startX: e.clientX,
        startY: e.clientY,
        startBounds: { ...cropBounds },
      };
    };

    return (
      <div
        ref={overlayRef}
        className="pointer-events-auto absolute inset-0 overflow-hidden z-30 touch-none"
      >
        <div
          onPointerDown={(e) => startCropHandle('move', e)}
          className="absolute border-2 border-amber-400 cursor-move touch-none"
          style={{
            top: `${cropBounds.top}%`,
            bottom: `${cropBounds.bottom}%`,
            left: `${cropBounds.left}%`,
            right: `${cropBounds.right}%`,
            boxShadow: '0 0 0 9999px rgba(15, 23, 42, 0.55)',
          }}
        >
          {/* Rule of thirds grid */}
          <div className="absolute left-1/3 top-0 bottom-0 w-px bg-white/55 pointer-events-none" />
          <div className="absolute right-1/3 top-0 bottom-0 w-px bg-white/55 pointer-events-none" />
          <div className="absolute top-1/3 left-0 right-0 h-px bg-white/55 pointer-events-none" />
          <div className="absolute bottom-1/3 left-0 right-0 h-px bg-white/55 pointer-events-none" />

          {/* Corner & Edge Crop Handles */}
          {(['nw', 'ne', 'sw', 'se', 'n', 's', 'w', 'e'] as const).map((h) => (
            <div
              key={h}
              onPointerDown={(e) => startCropHandle(h, e)}
              className={`absolute bg-amber-400 border-2 border-slate-900 rounded-sm shadow-md z-20 touch-none ${
                h === 'nw'
                  ? 'w-4 h-4 -top-2 -left-2 cursor-nwse-resize'
                  : h === 'ne'
                  ? 'w-4 h-4 -top-2 -right-2 cursor-nesw-resize'
                  : h === 'sw'
                  ? 'w-4 h-4 -bottom-2 -left-2 cursor-nesw-resize'
                  : h === 'se'
                  ? 'w-4 h-4 -bottom-2 -right-2 cursor-nwse-resize'
                  : h === 'n'
                  ? 'w-6 h-2.5 -top-1.5 left-1/2 -translate-x-1/2 cursor-ns-resize'
                  : h === 's'
                  ? 'w-6 h-2.5 -bottom-1.5 left-1/2 -translate-x-1/2 cursor-ns-resize'
                  : h === 'w'
                  ? 'w-2.5 h-6 top-1/2 -translate-y-1/2 -left-1.5 cursor-ew-resize'
                  : 'w-2.5 h-6 top-1/2 -translate-y-1/2 -right-1.5 cursor-ew-resize'
              }`}
            />
          ))}
        </div>
      </div>
    );
  }

  // Canvas drawing modes: Freehand Crop, Lasso Cutout, Restore Brush, Eraser
  const getNormPos = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const canvas = drawCanvasRef.current;
    if (!canvas) return { x: 0, y: 0, px: 0, py: 0 };
    const rect = canvas.getBoundingClientRect();
    const nx = Math.max(0, Math.min(1, (e.clientX - rect.left) / Math.max(1, rect.width)));
    const ny = Math.max(0, Math.min(1, (e.clientY - rect.top) / Math.max(1, rect.height)));
    return { x: nx, y: ny, px: nx * canvas.width, py: ny * canvas.height };
  };

  const paintBrushDot = (px: number, py: number) => {
    const canvas = drawCanvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    const radius = Math.max(3, brushSize / 2);
    const softness = Math.max(0, Math.min(0.95, 1 - brushHardness / 100));
    const grad = ctx.createRadialGradient(px, py, radius * (1 - softness) * 0.7, px, py, radius);
    const colorRgb = toolMode === 'cutout-eraser' ? '239, 68, 68' : '16, 185, 129';
    grad.addColorStop(0, `rgba(${colorRgb}, 0.85)`);
    grad.addColorStop(1, `rgba(${colorRgb}, 0)`);
    ctx.fillStyle = grad;
    ctx.beginPath();
    ctx.arc(px, py, radius, 0, Math.PI * 2);
    ctx.fill();
  };

  const paintBrushSegment = (px: number, py: number) => {
    const prev = lastBrushPtRef.current;
    if (!prev) {
      paintBrushDot(px, py);
      lastBrushPtRef.current = { px, py };
      return;
    }
    const dist = Math.hypot(px - prev.px, py - prev.py);
    const step = Math.max(2, brushSize * 0.25);
    const steps = Math.max(1, Math.ceil(dist / step));
    for (let i = 1; i <= steps; i++) {
      const t = i / steps;
      paintBrushDot(prev.px + (px - prev.px) * t, prev.py + (py - prev.py) * t);
    }
    lastBrushPtRef.current = { px, py };
  };

  const handlePointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    e.preventDefault();
    e.stopPropagation();
    e.currentTarget.setPointerCapture?.(e.pointerId);
    setIsDrawing(true);
    const pos = getNormPos(e);
    if (toolMode === 'crop-free' || toolMode === 'cutout-lasso') {
      onChangePolygonPoints([{ x: pos.x, y: pos.y }]);
    } else {
      lastBrushPtRef.current = null;
      paintBrushSegment(pos.px, pos.py);
    }
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!isDrawing) return;
    e.preventDefault();
    e.stopPropagation();
    const pos = getNormPos(e);
    if (toolMode === 'crop-free' || toolMode === 'cutout-lasso') {
      const last = polygonPoints[polygonPoints.length - 1];
      if (!last || Math.hypot(pos.x - last.x, pos.y - last.y) > 0.015) {
        onChangePolygonPoints([...polygonPoints, { x: pos.x, y: pos.y }]);
      }
    } else {
      paintBrushSegment(pos.px, pos.py);
    }
  };

  const handlePointerUp = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!isDrawing) return;
    e.preventDefault();
    e.stopPropagation();
    setIsDrawing(false);
    lastBrushPtRef.current = null;
    onStrokeReady?.();
  };

  return (
    <canvas
      ref={drawCanvasRef}
      width={Math.max(100, Math.round(width))}
      height={Math.max(100, Math.round(height))}
      onPointerDown={handlePointerDown}
      onPointerMove={handlePointerMove}
      onPointerUp={handlePointerUp}
      className="pointer-events-auto absolute inset-0 w-full h-full z-30 touch-none cursor-crosshair"
    />
  );
};
