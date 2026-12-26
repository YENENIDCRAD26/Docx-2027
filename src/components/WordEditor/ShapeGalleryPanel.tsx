import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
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
  anchorEl?: HTMLElement | null;
  style?: React.CSSProperties;
  onSelectShape?: (shapeHtml: string, shapeMeta: ShapeCatalogItem) => void;
  onClose?: () => void;
}

const ORDERED_CATEGORIES: Array<Exclude<ShapeCategoryTab, 'all'>> = [
  'basic',
  'lines',
  'geometry',
  'math',
  'decorative',
];

interface PortalCoords {
  top?: number;
  bottom?: number;
  left: number;
  width: number;
  maxHeight: number;
}

export const ShapeGalleryPanel: React.FC<ShapeGalleryPanelProps> = ({
  anchorEl,
  style,
  onSelectShape,
  onClose,
}) => {
  const panelRef = useRef<HTMLDivElement>(null);
  const [activeTab, setActiveTab] = useState<ShapeCategoryTab>('all');
  const [recentIds, setRecentIds] = useState<string[]>(() => getRecentShapeIds());

  const computePortalCoords = useCallback(
    (measuredW?: number, measuredH?: number): PortalCoords => {
      const vw = typeof window !== 'undefined' ? window.innerWidth : 1024;
      const vh = typeof window !== 'undefined' ? window.innerHeight : 768;
      const margin = 8;
      const gap = 8;

      const targetW = measuredW && measuredW > 0 ? measuredW : Math.min(392, Math.max(268, vw - margin * 2));
      const effectiveW = Math.min(targetW, Math.max(240, vw - margin * 2));
      const estH = measuredH && measuredH > 0 ? Math.min(480, measuredH) : 450;

      if (anchorEl && anchorEl.isConnected) {
        const triggerRect = anchorEl.getBoundingClientRect();
        const maxLeft = Math.max(margin, vw - effectiveW - margin);
        const rightAlignedLeft = triggerRect.right - effectiveW;
        const rawLeft =
          rightAlignedLeft >= margin
            ? rightAlignedLeft
            : triggerRect.left >= margin
            ? triggerRect.left
            : margin;
        const left = Math.min(maxLeft, Math.max(margin, Math.round(rawLeft)));

        const ribbonRoot = anchorEl.closest('[data-bottom-ribbon-root="true"]') as HTMLElement | null;
        const statusBarEl = document.querySelector(
          '[data-bottom-status-bar="true"], .bottom-status-bar'
        ) as HTMLElement | null;
        const statusBarTop = statusBarEl ? Math.min(vh, statusBarEl.getBoundingClientRect().top) : vh;

        if (ribbonRoot) {
          const ribbonTop = ribbonRoot.getBoundingClientRect().top;
          const spaceAboveRibbon = ribbonTop - margin - gap;
          const spaceBelowTrigger = statusBarTop - triggerRect.bottom - gap - margin;

          if (spaceAboveRibbon >= Math.min(estH, 190) || spaceAboveRibbon >= spaceBelowTrigger) {
            return {
              bottom: Math.max(margin, Math.round(vh - ribbonTop + gap)),
              left,
              width: effectiveW,
              maxHeight: Math.min(500, Math.max(180, Math.floor(spaceAboveRibbon))),
            };
          }
          const top = Math.max(margin, Math.round(triggerRect.bottom + gap));
          return {
            top,
            left,
            width: effectiveW,
            maxHeight: Math.min(500, Math.max(160, Math.floor(statusBarTop - top - margin))),
          };
        }

        const spaceAbove = triggerRect.top - margin - gap;
        const spaceBelow = vh - triggerRect.bottom - margin - gap;
        if (spaceBelow >= Math.min(estH, 240) || (spaceBelow >= spaceAbove && spaceAbove < estH)) {
          const top = Math.max(margin, Math.round(triggerRect.bottom + gap));
          return {
            top,
            left,
            width: effectiveW,
            maxHeight: Math.min(500, Math.max(180, Math.floor(vh - top - margin))),
          };
        }
        return {
          bottom: Math.max(margin, Math.round(vh - triggerRect.top + gap)),
          left,
          width: effectiveW,
          maxHeight: Math.min(500, Math.max(180, Math.floor(spaceAbove))),
        };
      }

      // Fallback when style coords are supplied directly without anchorEl
      const requestedRight =
        typeof style?.right === 'string'
          ? parseFloat(style.right)
          : typeof style?.right === 'number'
          ? style.right
          : 12;
      const safeRight = Number.isFinite(requestedRight) ? requestedRight : 12;
      const left = Math.max(margin, Math.min(vw - effectiveW - margin, Math.round(vw - safeRight - effectiveW)));
      const maxH = Math.min(480, Math.max(220, vh - 96));

      if (style?.bottom !== undefined) {
        const rawBottom = typeof style.bottom === 'string' ? parseFloat(style.bottom) : style.bottom;
        return {
          bottom: Math.max(margin, Number.isFinite(rawBottom) ? rawBottom : 64),
          left,
          width: effectiveW,
          maxHeight: maxH,
        };
      }

      const rawTop = typeof style?.top === 'string' ? parseFloat(style.top) : style?.top;
      return {
        top: Math.max(margin, Math.min(vh - 200, Number.isFinite(rawTop) ? (rawTop as number) : 64)),
        left,
        width: effectiveW,
        maxHeight: maxH,
      };
    },
    [anchorEl, style]
  );

  const [portalCoords, setPortalCoords] = useState<PortalCoords>(() => computePortalCoords());

  useLayoutEffect(() => {
    const panelEl = panelRef.current;
    if (!panelEl) {
      setPortalCoords(computePortalCoords());
      return;
    }
    const rect = panelEl.getBoundingClientRect();
    setPortalCoords(computePortalCoords(rect.width, rect.height));
  }, [computePortalCoords, activeTab]);

  useEffect(() => {
    const handlePointerDown = (e: PointerEvent) => {
      const target = e.target as HTMLElement | null;
      if (panelRef.current && target && panelRef.current.contains(target)) return;
      if (target?.closest('.insert-shapes-trigger')) return;
      onClose?.();
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        onClose?.();
      }
    };
    const handleScrollClose = (e: Event) => {
      const target = e.target as Node | null;
      if (target && panelRef.current && panelRef.current.contains(target)) {
        return;
      }
      onClose?.();
    };
    const handleResize = () => {
      const rect = panelRef.current?.getBoundingClientRect();
      setPortalCoords(computePortalCoords(rect?.width, rect?.height));
    };

    document.addEventListener('pointerdown', handlePointerDown);
    document.addEventListener('keydown', handleKeyDown);
    window.addEventListener('scroll', handleScrollClose, { capture: true, passive: true });
    window.addEventListener('resize', handleResize);
    window.visualViewport?.addEventListener('resize', handleResize);
    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      document.removeEventListener('keydown', handleKeyDown);
      window.removeEventListener('scroll', handleScrollClose, { capture: true });
      window.removeEventListener('resize', handleResize);
      window.visualViewport?.removeEventListener('resize', handleResize);
    };
  }, [computePortalCoords, onClose]);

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

  const panelNode = (
    <div
      ref={panelRef}
      data-shape-gallery-portal="true"
      data-print-hide="true"
      style={{
        ...(portalCoords.top !== undefined ? { top: `${portalCoords.top}px` } : { bottom: `${portalCoords.bottom}px` }),
        left: `${portalCoords.left}px`,
        width: `${portalCoords.width}px`,
        maxWidth: 'calc(100vw - 16px)',
        maxHeight: `${portalCoords.maxHeight}px`,
        zIndex: 99999,
      }}
      dir="rtl"
      onMouseDown={(e) => {
        const target = e.target as HTMLElement;
        if (!target.closest('input, textarea, select')) {
          e.preventDefault();
        }
      }}
      className="fixed no-print z-[99999] flex flex-col rounded-2xl bg-white dark:bg-slate-900 border-2 border-sky-300/95 dark:border-slate-700 shadow-[0_20px_50px_-12px_rgba(15,23,42,0.32)] text-slate-900 dark:text-slate-100 overflow-hidden select-none"
      role="dialog"
      aria-label="إدراج أشكال وإطارات ومربعات نص"
    >
      {/* Header */}
      <div className="flex items-center justify-between px-4 py-2.5 border-b border-slate-100 dark:border-slate-800 bg-white dark:bg-slate-900 shrink-0">
        <div className="flex items-center gap-2 min-w-0">
          <Shapes className="w-4 h-4 text-indigo-600 dark:text-indigo-400 shrink-0" />
          <h3 className="text-xs sm:text-sm font-bold text-slate-900 dark:text-slate-100 truncate">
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
      <div className="flex items-center gap-1.5 px-3 py-2 border-b border-slate-100 dark:border-slate-800 bg-slate-50/90 dark:bg-slate-900/90 overflow-x-auto scrollbar-none shrink-0">
        {SHAPE_TABS.map((tab) => {
          const isActive = activeTab === tab.id;
          return (
            <button
              key={tab.id}
              type="button"
              onClick={() => setActiveTab(tab.id)}
              className={`px-2.5 py-1.5 rounded-lg text-[11px] font-bold whitespace-nowrap shrink-0 border transition-colors cursor-pointer ${
                isActive
                  ? 'bg-indigo-600 text-white border-indigo-600 shadow-xs'
                  : 'bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-300 border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-700'
              }`}
            >
              {tab.label}
            </button>
          );
        })}
      </div>

      {/* Scrollable Catalog Content */}
      <div className="flex-1 overflow-y-auto p-3 space-y-4">
        {/* Recently Used Section */}
        {recentShapes.length > 0 && (
          <section className="space-y-1.5">
            <div className="text-[11px] font-bold text-slate-500 dark:text-slate-400 px-0.5">
              الأشكال المستخدمة مؤخراً
            </div>
            <div className="grid grid-cols-4 gap-1.5">
              {recentShapes.map((shape) => (
                <button
                  key={`recent-${shape.id}`}
                  type="button"
                  onClick={() => handleInsert(shape)}
                  className="flex flex-col items-center justify-center p-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50/90 dark:bg-slate-800/70 hover:bg-indigo-50 dark:hover:bg-indigo-950/50 hover:border-indigo-400 dark:hover:border-indigo-500 transition-colors cursor-pointer group min-h-[56px]"
                  title={shape.name}
                >
                  <div
                    className="flex items-center justify-center w-full h-7 group-hover:scale-105 transition-transform"
                    dangerouslySetInnerHTML={{ __html: shape.previewSvg }}
                  />
                  <span className="text-[9.5px] font-semibold text-slate-700 dark:text-slate-300 mt-1 truncate max-w-full">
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

          const headerColorClass =
            category === 'decorative'
              ? 'text-amber-700 dark:text-amber-400'
              : category === 'geometry'
              ? 'text-sky-700 dark:text-sky-400'
              : category === 'math'
              ? 'text-indigo-700 dark:text-indigo-400'
              : 'text-slate-700 dark:text-slate-300';

          return (
            <section key={category} className="space-y-1.5">
              <div className={`text-[11px] font-bold px-0.5 ${headerColorClass}`}>
                {SHAPE_SECTION_TITLES[category]}
              </div>
              <div className="grid grid-cols-4 gap-1.5">
                {items.map((shape) => (
                  <button
                    key={shape.id}
                    type="button"
                    onClick={() => handleInsert(shape)}
                    className="flex flex-col items-center justify-center p-1.5 rounded-xl border border-slate-200/90 dark:border-slate-700 bg-slate-100/75 dark:bg-slate-800/70 hover:bg-indigo-50 dark:hover:bg-indigo-950/50 hover:border-indigo-400 dark:hover:border-indigo-500 transition-colors cursor-pointer group min-h-[56px]"
                    title={shape.name}
                  >
                    <div
                      className="flex items-center justify-center w-full h-7 group-hover:scale-105 transition-transform"
                      dangerouslySetInnerHTML={{ __html: shape.previewSvg }}
                    />
                    <span className="text-[9.5px] font-semibold text-slate-700 dark:text-slate-300 mt-1 truncate max-w-full">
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

  if (typeof document !== 'undefined') {
    return createPortal(panelNode, document.body);
  }
  return panelNode;
};
