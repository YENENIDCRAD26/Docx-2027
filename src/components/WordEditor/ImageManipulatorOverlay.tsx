import React, { useState, useEffect } from 'react';
import { Maximize2, Move, Crop, RefreshCw, Trash2, Sliders, Check } from 'lucide-react';

interface ImageManipulatorOverlayProps {
  activeImageNode: HTMLImageElement;
  editorContainerRef: React.RefObject<HTMLDivElement | null>;
  zoom: number;
  onUpdate: () => void;
  onDeselect: () => void;
}

export const ImageManipulatorOverlay: React.FC<ImageManipulatorOverlayProps> = ({
  activeImageNode,
  zoom,
  onUpdate,
  onDeselect,
}) => {
  const [rect, setRect] = useState<DOMRect | null>(null);

  useEffect(() => {
    if (!activeImageNode) return;
    const updateRect = () => {
      setRect(activeImageNode.getBoundingClientRect());
    };
    updateRect();
    window.addEventListener('resize', updateRect);
    const interval = setInterval(updateRect, 300);
    return () => {
      window.removeEventListener('resize', updateRect);
      clearInterval(interval);
    };
  }, [activeImageNode, zoom]);

  if (!rect) return null;

  const handleResize = (e: React.MouseEvent, direction: string) => {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const startY = e.clientY;
    const startW = activeImageNode.width || activeImageNode.offsetWidth || 150;
    const startH = activeImageNode.height || activeImageNode.offsetHeight || 150;

    const onMouseMove = (moveEvent: MouseEvent) => {
      const dx = (moveEvent.clientX - startX) / (zoom / 100);
      const dy = (moveEvent.clientY - startY) / (zoom / 100);
      let newW = startW;
      let newH = startH;

      if (direction.includes('right')) newW = Math.max(30, startW + dx);
      if (direction.includes('left')) newW = Math.max(30, startW - dx);
      if (direction.includes('bottom')) newH = Math.max(30, startH + dy);
      if (direction.includes('top')) newH = Math.max(30, startH - dy);

      activeImageNode.style.width = `${newW}px`;
      activeImageNode.style.height = `${newH}px`;
      activeImageNode.width = newW;
      activeImageNode.height = newH;
      setRect(activeImageNode.getBoundingClientRect());
      onUpdate();
    };

    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
    };

    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  const deleteImage = () => {
    activeImageNode.remove();
    onUpdate();
    onDeselect();
  };

  const alignImage = (align: 'right' | 'center' | 'left') => {
    activeImageNode.style.display = 'block';
    if (align === 'right') {
      activeImageNode.style.marginRight = '0';
      activeImageNode.style.marginLeft = 'auto';
    } else if (align === 'center') {
      activeImageNode.style.marginRight = 'auto';
      activeImageNode.style.marginLeft = 'auto';
    } else {
      activeImageNode.style.marginRight = 'auto';
      activeImageNode.style.marginLeft = '0';
    }
    onUpdate();
  };

  return (
    <div
      className="absolute border-2 border-blue-500 bg-blue-500/10 pointer-events-none z-50 flex flex-col justify-between"
      style={{
        left: `${rect.left + window.scrollX}px`,
        top: `${rect.top + window.scrollY}px`,
        width: `${rect.width}px`,
        height: `${rect.height}px`,
      }}
    >
      {/* Top action toolbar */}
      <div className="absolute -top-10 left-0 bg-white dark:bg-zinc-800 shadow-md rounded border border-zinc-200 dark:border-zinc-700 p-1 flex items-center gap-1 pointer-events-auto text-xs">
        <button
          type="button"
          onClick={() => alignImage('right')}
          className="px-1.5 py-0.5 hover:bg-zinc-100 dark:hover:bg-zinc-700 rounded text-zinc-700 dark:text-zinc-200"
          title="محاذاة لليمين"
        >
          يمين
        </button>
        <button
          type="button"
          onClick={() => alignImage('center')}
          className="px-1.5 py-0.5 hover:bg-zinc-100 dark:hover:bg-zinc-700 rounded text-zinc-700 dark:text-zinc-200"
          title="توسيط"
        >
          توسيط
        </button>
        <button
          type="button"
          onClick={() => alignImage('left')}
          className="px-1.5 py-0.5 hover:bg-zinc-100 dark:hover:bg-zinc-700 rounded text-zinc-700 dark:text-zinc-200"
          title="محاذاة لليسار"
        >
          يسار
        </button>
        <div className="w-[1px] h-4 bg-zinc-300 dark:bg-zinc-600 mx-0.5" />
        <button
          type="button"
          onClick={deleteImage}
          className="p-1 hover:bg-red-100 dark:hover:bg-red-900/30 text-red-600 rounded"
          title="حذف الصورة"
        >
          <Trash2 className="w-3.5 h-3.5" />
        </button>
      </div>

      {/* Resize handles */}
      <div
        onMouseDown={(e) => handleResize(e, 'top-left')}
        className="absolute -top-1.5 -left-1.5 w-3 h-3 bg-white border-2 border-blue-600 rounded-full cursor-nwse-resize pointer-events-auto"
      />
      <div
        onMouseDown={(e) => handleResize(e, 'top-right')}
        className="absolute -top-1.5 -right-1.5 w-3 h-3 bg-white border-2 border-blue-600 rounded-full cursor-nesw-resize pointer-events-auto"
      />
      <div
        onMouseDown={(e) => handleResize(e, 'bottom-left')}
        className="absolute -bottom-1.5 -left-1.5 w-3 h-3 bg-white border-2 border-blue-600 rounded-full cursor-nesw-resize pointer-events-auto"
      />
      <div
        onMouseDown={(e) => handleResize(e, 'bottom-right')}
        className="absolute -bottom-1.5 -right-1.5 w-3 h-3 bg-white border-2 border-blue-600 rounded-full cursor-nwse-resize pointer-events-auto"
      />
    </div>
  );
};
