import React, { useMemo, useState } from 'react';
import { X, Shapes } from 'lucide-react';
import {
  SHAPE_CATALOG,
  ShapeDefinition,
  buildShapeSvgMarkup,
  getRecentShapeIds,
  recordRecentShapeId,
} from '../../utils/shapeCatalog';

interface ShapeGalleryPanelProps {
  onSelectShape: (shapeId: string) => void;
  onClose?: () => void;
  style?: React.CSSProperties;
  className?: string;
}

const ShapeTile: React.FC<{
  def: ShapeDefinition;
  onPick: (id: string) => void;
}> = ({ def, onPick }) => {
  const previewUri = useMemo(() => {
    const svg = buildShapeSvgMarkup(def.id, {
      fill: def.defaultFill,
      opacity: def.defaultOpacity,
      stroke: def.defaultStroke,
      strokeWidth: Math.max(2, def.defaultStrokeWidth),
      strokeDash: def.defaultStrokeDash,
    });
    return `data:image/svg+xml;utf8,${encodeURIComponent(svg)}`;
  }, [def]);

  return (
    <button
      type="button"
      onClick={() => onPick(def.id)}
      className="group flex flex-col items-center justify-center gap-1 p-1.5 rounded-lg border border-slate-200/90 bg-slate-50/70 hover:bg-sky-50 hover:border-sky-300 transition cursor-pointer text-center min-h-[56px]"
      title={`إدراج: ${def.label}`}
    >
      <img
        src={previewUri}
        alt={def.label}
        className="w-10 h-6 object-contain pointer-events-none select-none transition-transform group-hover:scale-105"
      />
      <span className="text-[10px] font-semibold text-slate-700 leading-tight line-clamp-2">
        {def.label}
      </span>
    </button>
  );
};

export const ShapeGalleryPanel: React.FC<ShapeGalleryPanelProps> = ({
  onSelectShape,
  onClose,
  style,
  className = '',
}) => {
  const [recentIds, setRecentIds] = useState<string[]>(() => getRecentShapeIds());
  const [activeFilter, setActiveFilter] = useState<'all' | 'basic' | 'lines' | 'islamic'>('all');

  const handlePick = (shapeId: string) => {
    const updatedRecent = recordRecentShapeId(shapeId);
    setRecentIds(updatedRecent);
    onSelectShape(shapeId);
    window.dispatchEvent(new CustomEvent('word-insert-shape', { detail: { shapeId } }));
  };

  const recentShapes = useMemo(
    () =>
      recentIds
        .map((id) => SHAPE_CATALOG.find((s) => s.id === id))
        .filter((s): s is ShapeDefinition => Boolean(s)),
    [recentIds]
  );

  const basicShapes = useMemo(() => SHAPE_CATALOG.filter((s) => s.category === 'basic'), []);
  const lineShapes = useMemo(() => SHAPE_CATALOG.filter((s) => s.category === 'lines'), []);
  const islamicShapes = useMemo(() => SHAPE_CATALOG.filter((s) => s.category === 'islamic'), []);

  return (
    <div
      dir="rtl"
      style={style}
      onMouseDown={(e) => e.stopPropagation()}
      onPointerDown={(e) => e.stopPropagation()}
      className={`fixed bg-white/96 backdrop-blur-md border border-sky-200/95 rounded-xl shadow-[0_14px_36px_-6px_rgba(15,23,42,0.22),0_4px_14px_-2px_rgba(2,132,199,0.14)] ring-1 ring-sky-950/5 z-[99999] w-[380px] max-w-[94vw] flex flex-col text-right ${className}`}
    >
      {/* Header */}
      <div className="flex items-center justify-between px-3 py-2 border-b border-slate-200/80 shrink-0">
        <div className="flex items-center gap-1.5 text-xs font-bold text-slate-800">
          <Shapes className="w-4 h-4 text-indigo-600" />
          <span>إدراج أشكال وإطارات ومربعات نص</span>
        </div>
        {onClose && (
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded-md text-slate-400 hover:text-slate-700 hover:bg-slate-100 cursor-pointer"
            title="إغلاق"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        )}
      </div>

      {/* Category Filter Tabs */}
      <div className="flex items-center gap-1 px-2.5 py-1.5 bg-slate-50/90 border-b border-slate-200/70 shrink-0 overflow-x-auto">
        {[
          { id: 'all' as const, label: 'الكل' },
          { id: 'basic' as const, label: 'أشكال أساسية' },
          { id: 'lines' as const, label: 'خطوط وأسهم' },
          { id: 'islamic' as const, label: 'زخرفية وإسلامية' },
        ].map((tab) => (
          <button
            key={tab.id}
            type="button"
            onClick={() => setActiveFilter(tab.id)}
            className={`px-2 py-1 rounded-md text-[10.5px] font-bold whitespace-nowrap shrink-0 cursor-pointer transition ${
              activeFilter === tab.id
                ? 'bg-indigo-600 text-white shadow-2xs'
                : 'bg-white text-slate-700 border border-slate-200 hover:bg-sky-50'
            }`}
          >
            {tab.label}
          </button>
        ))}
      </div>

      {/* Scrollable Shapes Catalog */}
      <div className="p-2.5 space-y-3 overflow-y-auto max-h-[340px]">
        {activeFilter === 'all' && recentShapes.length > 0 && (
          <div className="space-y-1.5">
            <div className="text-[11px] font-bold text-slate-600 px-0.5">
              الأشكال المستخدمة مؤخراً
            </div>
            <div className="grid grid-cols-4 gap-1.5">
              {recentShapes.slice(0, 4).map((def) => (
                <ShapeTile key={`recent-${def.id}`} def={def} onPick={handlePick} />
              ))}
            </div>
          </div>
        )}

        {(activeFilter === 'all' || activeFilter === 'basic') && (
          <div className="space-y-1.5">
            <div className="text-[11px] font-bold text-slate-600 px-0.5 border-t border-slate-100 pt-2">
              الأشكال الأساسية ومربعات النص
            </div>
            <div className="grid grid-cols-4 gap-1.5">
              {basicShapes.map((def) => (
                <ShapeTile key={def.id} def={def} onPick={handlePick} />
              ))}
            </div>
          </div>
        )}

        {(activeFilter === 'all' || activeFilter === 'lines') && (
          <div className="space-y-1.5">
            <div className="text-[11px] font-bold text-slate-600 px-0.5 border-t border-slate-100 pt-2">
              الخطوط والأسهم والموصلات
            </div>
            <div className="grid grid-cols-3 gap-1.5">
              {lineShapes.map((def) => (
                <ShapeTile key={def.id} def={def} onPick={handlePick} />
              ))}
            </div>
          </div>
        )}

        {(activeFilter === 'all' || activeFilter === 'islamic') && (
          <div className="space-y-1.5">
            <div className="text-[11px] font-bold text-amber-800 px-0.5 border-t border-slate-100 pt-2">
              أشكال زخرفية وإطارات وشرائط إسلامية
            </div>
            <div className="grid grid-cols-2 gap-1.5">
              {islamicShapes.map((def) => (
                <ShapeTile key={def.id} def={def} onPick={handlePick} />
              ))}
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
