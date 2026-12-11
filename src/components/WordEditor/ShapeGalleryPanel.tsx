import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Shapes, X } from 'lucide-react';
import {
  SHAPE_CATALOG,
  SHAPE_SECTION_TITLES,
  SHAPE_TABS,
  ShapeCatalogItem,
  ShapeCategoryTab,
  createShapeUid,
  getRecentShapeIds,
  recordRecentShapeId,
} from '../../utils/shapeCatalog';

interface ShapeGalleryPanelProps {
  style?: React.CSSProperties;
  onSelectShape?: (shapeHtml: string, shapeMeta: ShapeCatalogItem) => void;
  onClose?: () => void;
}

const ORDERED_CATEGORIES: Array<Exclude<ShapeCategoryTab, 'all'>> = [
  'basic',
  'lines',
  'decorative',
];

export const ShapeGalleryPanel: React.FC<ShapeGalleryPanelProps> = ({
  style,
  onSelectShape,
  onClose,
}) => {
  const panelRef = useRef<HTMLDivElement>(null);
  const [activeTab, setActiveTab] = useState<ShapeCategoryTab>('all');
  const [recentIds, setRecentIds] = useState<string[]>(() => getRecentShapeIds());

  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      if (panelRef.current && !panelRef.current.contains(e.target as Node)) {
        onClose?.();
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        onClose?.();
      }
    };

    document.addEventListener('mousedown', handleClickOutside);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [onClose]);

  const recentShapes = useMemo(() => {
    const byId = new Map(SHAPE_CATALOG.map((item) => [item.id, item]));
    return recentIds
      .map((id) => byId.get(id))
      .filter((item): item is ShapeCatalogItem => {
        if (!item) return false;
        return activeTab === 'all' || item.category === activeTab;
      });
  }, [recentIds, activeTab]);

  const visibleCategories = useMemo(() => {
    return ORDERED_CATEGORIES.filter((cat) => activeTab === 'all' || cat === activeTab);
  }, [activeTab]);

  const handleInsert = (shape: ShapeCatalogItem) => {
    const nextRecent = recordRecentShapeId(shape.id);
    setRecentIds(nextRecent);
    const shapeHtml = shape.generateHtml(createShapeUid());

    if (onSelectShape) {
      onSelectShape(shapeHtml, shape);
    } else {
      try {
        const success = document.execCommand('insertHTML', false, shapeHtml);
        if (!success) {
          const activeEditor =
            document.querySelector('[data-word-target="body"]:focus') ||
            document.querySelector('[data-word-target="body"]');
          activeEditor?.insertAdjacentHTML('beforeend', shapeHtml);
        }
      } catch (err) {
        console.warn('Fallback shape insert error:', err);
      }
    }
    onClose?.();
  };

  const computedStyle = useMemo<React.CSSProperties>(() => {
    const viewportW = typeof window !== 'undefined' ? window.innerWidth : 1024;
    const viewportH = typeof window !== 'undefined' ? window.innerHeight : 768;
    const panelWidth = Math.min(372, Math.max(260, viewportW - 16));
    const maxRight = Math.max(8, viewportW - panelWidth - 8);
    const requestedRight =
      typeof style?.right === 'string'
        ? parseFloat(style.right)
        : typeof style?.right === 'number'
        ? style.right
        : 12;
    const safeRight = viewportW < 420 ? Math.round((viewportW - panelWidth) / 2) : Math.max(8, Math.min(maxRight, Number.isFinite(requestedRight) ? requestedRight : 12));

    const next: React.CSSProperties = {
      ...style,
      position: 'fixed',
      width: `${panelWidth}px`,
      maxWidth: 'calc(100vw - 16px)',
      maxHeight: `${Math.min(470, Math.max(240, viewportH - 96))}px`,
      right: `${safeRight}px`,
      zIndex: 99999,
    };

    if (style?.bottom !== undefined) {
      delete next.top;
    } else if (style?.top === undefined) {
      next.top = '64px';
    }

    return next;
  }, [style]);

  return (
    <div
      ref={panelRef}
      style={computedStyle}
      dir="rtl"
      onMouseDown={(e) => {
        const target = e.target as HTMLElement;
        if (!target.closest('input, textarea, select')) {
          e.preventDefault();
        }
      }}
      className="fixed z-[99999] flex flex-col rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-[0_20px_50px_-12px_rgba(15,23,42,0.28)] text-slate-900 dark:text-slate-100 overflow-hidden select-none"
      role="dialog"
      aria-label="إدراج أشكال وإطارات ومربعات نص"
    >
      {/* Header */}
      <div className="flex items-center justify-between px-4 py-3 border-b border-slate-100 dark:border-slate-800 bg-white dark:bg-slate-900 shrink-0">
        <div className="flex items-center gap-2 min-w-0">
          <Shapes className="w-4 h-4 text-indigo-600 dark:text-indigo-400 shrink-0" />
          <h3 className="text-sm font-bold text-slate-900 dark:text-slate-100 truncate">
            إدراج أشكال وإطارات ومربعات نص
          </h3>
        </div>
        {onClose && (
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors cursor-pointer shrink-0"
            title="إغلاق"
            aria-label="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        )}
      </div>

      {/* Category Filter Tabs */}
      <div className="flex items-center gap-1.5 px-3 py-2.5 border-b border-slate-100 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-900/80 overflow-x-auto scrollbar-none shrink-0">
        {SHAPE_TABS.map((tab) => {
          const isActive = activeTab === tab.id;
          return (
            <button
              key={tab.id}
              type="button"
              onClick={() => setActiveTab(tab.id)}
              className={`px-3 py-1.5 rounded-lg text-xs font-semibold whitespace-nowrap shrink-0 border transition-colors cursor-pointer ${
                isActive
                  ? 'bg-indigo-600 text-white border-indigo-600 shadow-xs'
                  : 'bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-300 border-slate-200 dark:border-slate-700 hover:bg-slate-200/80 dark:hover:bg-slate-700'
              }`}
            >
              {tab.label}
            </button>
          );
        })}
      </div>

      {/* Scrollable Catalog Content */}
      <div className="flex-1 overflow-y-auto p-3.5 space-y-4">
        {/* Recently Used Section */}
        {recentShapes.length > 0 && (
          <section className="space-y-2">
            <div className="text-xs font-bold text-slate-500 dark:text-slate-400 px-0.5">
              الأشكال المستخدمة مؤخراً
            </div>
            <div className="grid grid-cols-4 gap-2">
              {recentShapes.map((shape) => (
                <button
                  key={`recent-${shape.id}`}
                  type="button"
                  onClick={() => handleInsert(shape)}
                  className="flex flex-col items-center justify-center p-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50/85 dark:bg-slate-800/70 hover:bg-indigo-50 dark:hover:bg-indigo-950/50 hover:border-indigo-400 dark:hover:border-indigo-500 transition-colors cursor-pointer group min-h-[58px]"
                  title={shape.name}
                >
                  <div
                    className="flex items-center justify-center w-full h-8 group-hover:scale-105 transition-transform"
                    dangerouslySetInnerHTML={{ __html: shape.previewSvg }}
                  />
                  <span className="text-[10px] font-medium text-slate-600 dark:text-slate-300 mt-1 truncate max-w-full">
                    {shape.name}
                  </span>
                </button>
              ))}
            </div>
          </section>
        )}

        {/* Categorized Sections */}
        {visibleCategories.map((category) => {
          const items = SHAPE_CATALOG.filter((s) => s.category === category);
          if (items.length === 0) return null;

          return (
            <section key={category} className="space-y-2">
              <div
                className={`text-xs font-bold px-0.5 ${
                  category === 'decorative'
                    ? 'text-amber-700 dark:text-amber-400'
                    : 'text-slate-600 dark:text-slate-300'
                }`}
              >
                {SHAPE_SECTION_TITLES[category]}
              </div>
              <div className="grid grid-cols-4 gap-2">
                {items.map((shape) => (
                  <button
                    key={shape.id}
                    type="button"
                    onClick={() => handleInsert(shape)}
                    className="flex flex-col items-center justify-center p-2 rounded-xl border border-slate-200/90 dark:border-slate-700 bg-slate-100/70 dark:bg-slate-800/70 hover:bg-indigo-50 dark:hover:bg-indigo-950/50 hover:border-indigo-400 dark:hover:border-indigo-500 transition-colors cursor-pointer group min-h-[58px]"
                    title={shape.name}
                  >
                    <div
                      className="flex items-center justify-center w-full h-8 group-hover:scale-105 transition-transform"
                      dangerouslySetInnerHTML={{ __html: shape.previewSvg }}
                    />
                    <span className="text-[10px] font-medium text-slate-600 dark:text-slate-300 mt-1 truncate max-w-full">
                      {shape.name}
                    </span>
                  </button>
                ))}
              </div>
            </section>
          );
        })}
      </div>
    </div>
  );
};
