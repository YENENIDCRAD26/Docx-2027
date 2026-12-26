import React, { useState, useRef, useEffect } from 'react';
import { 
  Shapes, Table as TableIcon, Image as ImageIcon, FilePlus, ChevronDown,
  FileText, Stamp, Sigma, Minus, Link2, ArrowLeftRight, Sparkles, Loader2, Palette, X
} from 'lucide-react';
import {
  AiAssetCategory,
  AiGeneratedAsset,
  fetchAiGeneratedAssets,
  sanitizeAiHtml,
  svgMarkupToDataUri,
} from '../../services/aiAssetsClient';
import { ShapeGalleryPanel } from './ShapeGalleryPanel';
import type { ShapeCatalogItem } from '../../utils/shapeCatalog';

export interface AiDesignAssetPatch {
  pageBgColor?: string;
  themeColor?: string;
  fontFamily?: string;
  borderStyle?: string;
  watermarkText?: string;
}

interface Office2026InsertRibbonProps {
  onOpenImagePicker: () => void;
  onOpenTableModal: () => void;
  onInsertNewPage: () => void;
  onInsertPageBreak?: () => void;
  onInsertContent?: (html: string) => void;
  onInsertShapeHtml?: (html: string, item?: ShapeCatalogItem) => void;
  onBeforeOpenShapes?: () => void;
  onOpenWordExcelSync?: () => void;
  onQuickInsertSyncSummary?: () => void;
  onInsertTOC?: () => void;
  documentContext?: string;
  onApplyDesignAsset?: (patch: AiDesignAssetPatch) => void;
  onOpenHyperlinkModal?: () => void;
}

const AI_CATEGORY_OPTIONS: { id: AiAssetCategory; label: string }[] = [
  { id: 'all', label: 'الكل (شامل)' },
  { id: 'symbols', label: 'رموز قضائية' },
  { id: 'shapes', label: 'أشكال ذكية' },
  { id: 'images', label: 'صور ورسوم' },
  { id: 'backgrounds', label: 'خلفيات الصفحة' },
  { id: 'themes', label: 'سمات قانونية' },
];

export const Office2026InsertRibbon: React.FC<Office2026InsertRibbonProps> = React.memo(({
  onOpenImagePicker,
  onOpenTableModal,
  onInsertNewPage,
  onInsertContent,
  onInsertShapeHtml,
  onBeforeOpenShapes,
  onOpenWordExcelSync,
  onQuickInsertSyncSummary,
  onInsertTOC,
  documentContext = '',
  onApplyDesignAsset,
  onOpenHyperlinkModal,
}) => {
  const [activeDropdown, setActiveDropdown] = useState<string | null>(null);
  const [menuCoords, setMenuCoords] = useState<{ top?: number; bottom?: number; right: number; maxHeight?: number } | null>(null);
  const [shapeTriggerEl, setShapeTriggerEl] = useState<HTMLElement | null>(null);
  const containerRef = useRef<HTMLDivElement>(null);

  // حالة محرك الذكاء الاصطناعي للمزايا الموسعة (AI Assets)
  const [aiCategory, setAiCategory] = useState<AiAssetCategory>('all');
  const [aiPrompt, setAiPrompt] = useState('');
  const [aiAssets, setAiAssets] = useState<AiGeneratedAsset[]>([]);
  const [aiLoading, setAiLoading] = useState(false);
  const [aiError, setAiError] = useState<string | null>(null);
  const [appliedAssetId, setAppliedAssetId] = useState<string | null>(null);

  // إغلاق القوائم المنسدلة عند النقر خارج الشريط أو خارج بوابة الأشكال
  useEffect(() => {
    const handleOutsideClick = (e: MouseEvent) => {
      const target = e.target as HTMLElement | null;
      if (target?.closest('[data-shape-gallery-portal="true"]')) return;
      if (containerRef.current && !containerRef.current.contains(target as Node)) {
        setActiveDropdown(null);
        setMenuCoords(null);
        setShapeTriggerEl(null);
      }
    };
    document.addEventListener('mousedown', handleOutsideClick);
    return () => document.removeEventListener('mousedown', handleOutsideClick);
  }, []);

  const toggleDropdown = (name: string, e: React.MouseEvent<HTMLElement>) => {
    e.preventDefault();
    e.stopPropagation();
    if (activeDropdown === name) {
      setActiveDropdown(null);
      setMenuCoords(null);
      setShapeTriggerEl(null);
      return;
    }
    if (name === 'shapes') {
      onBeforeOpenShapes?.();
      setShapeTriggerEl(e.currentTarget);
    } else {
      setShapeTriggerEl(null);
    }
    const rect = e.currentTarget.getBoundingClientRect();
    const openUpward = rect.top > window.innerHeight * 0.55;
    const right = Math.max(8, Math.min(window.innerWidth - 260, window.innerWidth - rect.right));
    setMenuCoords(
      openUpward
        ? {
            bottom: Math.max(8, window.innerHeight - rect.top + 6),
            right,
            maxHeight: Math.max(180, rect.top - 16),
          }
        : {
            top: rect.bottom + 6,
            right,
            maxHeight: Math.max(180, window.innerHeight - rect.bottom - 16),
          }
    );
    setActiveDropdown(name);
  };

  const handleAction = (htmlContent: string) => {
    if (onInsertContent) {
      onInsertContent(htmlContent);
    }
    setActiveDropdown(null);
    setMenuCoords(null);
  };

  const handleGenerateAiAssets = async (categoryOverride?: AiAssetCategory) => {
    const chosenCat = categoryOverride || aiCategory;
    setAiCategory(chosenCat);
    setAiLoading(true);
    setAiError(null);
    setActiveDropdown(null);
    setMenuCoords(null);
    try {
      const assets = await fetchAiGeneratedAssets({
        category: chosenCat,
        contextText: documentContext,
        prompt: aiPrompt,
        mode: 'word',
      });
      setAiAssets(assets);
      if (assets.length === 0) {
        setAiError('لم يُرجع الذكاء الاصطناعي عناصر لهذا الطلب. حاول وصفاً أوضح.');
      }
    } catch (err: any) {
      setAiError(err?.message || 'تعذر الاتصال بمحرك الذكاء الاصطناعي');
    } finally {
      setAiLoading(false);
    }
  };

  const handleApplyAiAsset = (asset: AiGeneratedAsset) => {
    if (asset.category === 'backgrounds' || asset.category === 'themes') {
      if (onApplyDesignAsset) {
        onApplyDesignAsset({
          ...(asset.pageBgColor ? { pageBgColor: asset.pageBgColor } : {}),
          ...(asset.themeColor ? { themeColor: asset.themeColor } : {}),
          ...(asset.fontFamily ? { fontFamily: asset.fontFamily } : {}),
          ...(asset.borderStyle ? { borderStyle: asset.borderStyle } : {}),
          ...(asset.watermarkText ? { watermarkText: asset.watermarkText } : {}),
        });
      }
    } else if (asset.category === 'images' && asset.svgMarkup) {
      const dataUri = svgMarkupToDataUri(asset.svgMarkup);
      onInsertContent?.(
        `<div style="margin: 12px auto; text-align: center;"><img src="${dataUri}" alt="${asset.label}" style="max-width: 240px; height: auto; display: inline-block; border-radius: 6px;" /></div>`
      );
    } else if (asset.htmlContent) {
      onInsertContent?.(sanitizeAiHtml(asset.htmlContent));
    } else if (asset.svgMarkup) {
      const dataUri = svgMarkupToDataUri(asset.svgMarkup);
      onInsertContent?.(
        `<div style="margin: 10px auto; text-align: center;"><img src="${dataUri}" alt="${asset.label}" style="max-width: 220px; height: auto; display: inline-block;" /></div>`
      );
    } else if (asset.cellValue) {
      onInsertContent?.(`<span>${asset.cellValue}</span>`);
    }

    setAppliedAssetId(asset.id);
    setTimeout(() => setAppliedAssetId((prev) => (prev === asset.id ? null : prev)), 1800);
  };

  const getDropdownStyle = (): React.CSSProperties => {
    if (!menuCoords) return {};
    return {
      ...(menuCoords.top !== undefined
        ? { top: `${menuCoords.top}px` }
        : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }),
      right: `${menuCoords.right}px`,
    };
  };

  const getCategoryIcon = (category: AiGeneratedAsset['category']) => {
    switch (category) {
      case 'symbols':
        return <Sigma className="w-3 h-3 text-indigo-600 shrink-0" />;
      case 'shapes':
        return <Shapes className="w-3 h-3 text-blue-600 shrink-0" />;
      case 'images':
        return <ImageIcon className="w-3 h-3 text-emerald-600 shrink-0" />;
      case 'backgrounds':
        return <Palette className="w-3 h-3 text-amber-600 shrink-0" />;
      case 'themes':
        return <Stamp className="w-3 h-3 text-purple-600 shrink-0" />;
    }
  };

  return (
    <div 
      ref={containerRef} 
      dir="rtl"
      onMouseDown={(e) => {
        const t = e.target as HTMLElement;
        if (t.closest('button') && !t.closest('input, select, textarea, label')) {
          e.preventDefault();
        }
      }}
      className="insert-ribbon-container relative flex flex-col gap-1 px-2 py-1 bg-slate-50 border-b border-slate-200 text-xs select-none direction-rtl text-right shrink-0 w-full z-30 shadow-xs"
    >
      {/* السطر الأول: الصفحات، الفصول، الجداول، الصور، الأشكال، المزامنة + محرك AI */}
      <div className="ribbon-scroll-row gap-1.5">
        {/* زر توليد مزايا AI السريع */}
        <div className="relative inline-flex items-center shrink-0 gap-0.5">
          <button
            type="button"
            onClick={() => handleGenerateAiAssets()}
            disabled={aiLoading}
            className="flex items-center gap-1 px-2.5 h-[26px] !bg-gradient-to-l !from-violet-600 !to-indigo-600 hover:!from-violet-700 hover:!to-indigo-700 !text-white !border-indigo-700 rounded cursor-pointer font-bold shadow-xs shrink-0 disabled:opacity-60"
            title="توليد وجلب رموز قضائية وأشكال ذكية وصور وخلفيات وسمات قانونية فورية بالذكاء الاصطناعي"
          >
            {aiLoading ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Sparkles className="w-3.5 h-3.5 text-amber-300" />}
            <span>{aiLoading ? 'جاري التوليد...' : 'مزايا AI ✨'}</span>
          </button>
          <button
            type="button"
            onClick={(e) => toggleDropdown('aiMenu', e)}
            className={`flex items-center justify-center px-1.5 h-[28px] rounded-lg cursor-pointer shrink-0 ${
              activeDropdown === 'aiMenu'
                ? '!bg-gradient-to-b !from-amber-100 !via-yellow-100 !to-orange-100 !border-amber-400 !text-amber-950'
                : '!bg-indigo-50 !border-indigo-300 !text-indigo-800 hover:!bg-indigo-100'
            }`}
            title="تخصيص فئة ووصف المزايا الذكية"
          >
            <ChevronDown className="w-3 h-3" />
          </button>

          {activeDropdown === 'aiMenu' && menuCoords && (
            <div
              style={getDropdownStyle()}
              className="fixed bg-white/92 backdrop-blur-md border border-sky-200/90 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] ring-1 ring-sky-950/5 z-[99999] w-72 p-2.5 space-y-2 text-right whitespace-normal"
            >
              <div className="flex items-center justify-between border-b border-sky-100 pb-1 text-[11px] font-bold text-slate-800">
                <span className="flex items-center gap-1">
                  <Sparkles className="w-3.5 h-3.5 text-violet-600" />
                  <span>توليد مزايا المستند بالذكاء الاصطناعي</span>
                </span>
                <button
                  type="button"
                  onClick={() => { setActiveDropdown(null); setMenuCoords(null); }}
                  className="!border-0 !bg-transparent p-0.5 text-slate-400 hover:text-slate-600 cursor-pointer"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </div>

              <div className="grid grid-cols-2 gap-1">
                {AI_CATEGORY_OPTIONS.map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => handleGenerateAiAssets(opt.id)}
                    className={`px-2 py-1.5 rounded-lg text-[11px] font-bold border text-right cursor-pointer transition ${
                      aiCategory === opt.id
                        ? '!bg-gradient-to-b !from-amber-100 !via-yellow-100 !to-orange-100 !text-amber-950 !border-amber-400'
                        : '!bg-[#eef3f9] hover:!bg-sky-100/80 !text-slate-800 !border-slate-300/80'
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>

              <div className="pt-1.5 border-t border-slate-100 flex gap-1">
                <input
                  type="text"
                  value={aiPrompt}
                  onChange={(e) => setAiPrompt(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      handleGenerateAiAssets();
                    }
                  }}
                  placeholder="صف الشكل أو الختم أو السمة..."
                  className="flex-1 bg-slate-50 border border-slate-300 rounded px-2 py-1 text-xs text-slate-900 outline-none"
                />
                <button
                  type="button"
                  onClick={() => handleGenerateAiAssets()}
                  className="px-2.5 py-1 !bg-indigo-600 hover:!bg-indigo-700 !text-white rounded text-xs font-bold cursor-pointer"
                >
                  توليد
                </button>
              </div>
            </div>
          )}
        </div>

        <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

        {/* 1. صفحة جديدة */}
        <button
          type="button"
          onClick={onInsertNewPage}
          className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] border border-slate-300/80 rounded-lg hover:bg-sky-100/80 shrink-0 text-slate-800 cursor-pointer font-semibold shadow-2xs"
          title="إدراج صفحة جديدة"
        >
          <FilePlus className="w-3.5 h-3.5 text-sky-700" />
          <span>صفحة جديدة</span>
        </button>

        {/* 1.1 تقسيم فصول (Section Break) مع ترقيم مستقل */}
        <button
          type="button"
          onClick={() => handleAction('<div class="word-section-break" data-section-break="true" data-reset-numbering="true" style="border-top: 2px dashed #2563eb; margin: 24px 0; padding-top: 10px; text-align: center; page-break-before: always;"><span style="background: #eff6ff; color: #1d4ed8; border: 1px solid #bfdbfe; padding: 4px 14px; border-radius: 6px; font-size: 11.5pt; font-weight: bold; display: inline-block; box-shadow: 0 1px 3px rgba(0,0,0,0.05);">[فصل جديد - إعادة تعيين ترقيم الصفحات المستقل]</span></div><p><br></p>')}
          className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] border border-slate-300/80 rounded-lg hover:bg-sky-100/80 shrink-0 text-slate-800 cursor-pointer font-semibold shadow-2xs"
          title="إدراج فاصل فصول مع إعادة تعيين ترقيم الصفحات بشكل مستقل"
        >
          <FileText className="w-3.5 h-3.5 text-sky-700" />
          <span>تقسيم مستند (فصل)</span>
        </button>

        <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

        {/* 2. جدول */}
        <button
          type="button"
          onClick={onOpenTableModal}
          className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] border border-slate-300/80 rounded-lg hover:bg-sky-100/80 shrink-0 text-slate-800 cursor-pointer font-semibold shadow-2xs"
          title="إدراج جدول وتنسيق الخلايا"
        >
          <TableIcon className="w-3.5 h-3.5 text-emerald-700" />
          <span>جدول</span>
        </button>

        {/* 3. صورة */}
        <button
          type="button"
          onClick={onOpenImagePicker}
          className="flex items-center gap-1 px-2.5 h-[28px] bg-[#eef3f9] border border-slate-300/80 rounded-lg hover:bg-sky-100/80 shrink-0 text-slate-800 cursor-pointer font-semibold shadow-2xs"
          title="إدراج وتنسيق صورة"
        >
          <ImageIcon className="w-3.5 h-3.5 text-sky-700" />
          <span>صورة</span>
        </button>

        {/* 4. أشكال وإطارات ومربعات نص */}
        <div className="relative inline-block shrink-0">
          <button
            type="button"
            onClick={(e) => toggleDropdown('shapes', e)}
            className={`insert-shapes-trigger flex items-center gap-1 px-2.5 h-[28px] rounded-lg cursor-pointer shadow-2xs ${
              activeDropdown === 'shapes'
                ? '!bg-gradient-to-b !from-amber-100 !via-yellow-100 !to-orange-100 !border-amber-400 !text-amber-950 !font-bold'
                : 'bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 font-semibold'
            }`}
            title="إدراج أشكال أساسية وهندسية ورموز رياضية وإطارات زخرفية إسلامية"
          >
            <Shapes className="w-3.5 h-3.5 text-indigo-600" />
            <span>أشكال</span>
            <ChevronDown className="w-3 h-3 text-slate-500" />
          </button>
          {activeDropdown === 'shapes' && menuCoords && (
            <ShapeGalleryPanel
              anchorEl={shapeTriggerEl}
              style={getDropdownStyle()}
              onSelectShape={(shapeHtml, item) => {
                if (onInsertShapeHtml) {
                  onInsertShapeHtml(shapeHtml, item);
                } else {
                  handleAction(shapeHtml);
                }
                setActiveDropdown(null);
                setMenuCoords(null);
                setShapeTriggerEl(null);
              }}
              onClose={() => {
                setActiveDropdown(null);
                setMenuCoords(null);
                setShapeTriggerEl(null);
              }}
            />
          )}
        </div>

        <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

        {/* 5. ربط ومزامنة وورد ↔ إكسل وخلاصة المستندات */}
        <div className="relative inline-block shrink-0">
          <button
            type="button"
            onClick={(e) => toggleDropdown('syncTools', e)}
            className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg cursor-pointer shadow-2xs ${
              activeDropdown === 'syncTools'
                ? '!bg-gradient-to-b !from-amber-100 !via-yellow-100 !to-orange-100 !border-amber-400 !text-amber-950 !font-bold'
                : 'bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 font-semibold'
            }`}
            title="ربط ومزامنة المستندات وإدراج خلاصة البنود والأهداف"
          >
            <ArrowLeftRight className="w-3.5 h-3.5 text-emerald-700" />
            <span>مزامنة وورد ↔ إكسل</span>
            <ChevronDown className="w-3 h-3 text-slate-500" />
          </button>
          {activeDropdown === 'syncTools' && menuCoords && (
            <div style={getDropdownStyle()} className="fixed bg-white/92 backdrop-blur-md border border-sky-200/90 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] ring-1 ring-sky-950/5 z-[99999] min-w-[235px] p-1 text-right">
              <div
                onClick={() => {
                  setActiveDropdown(null);
                  setMenuCoords(null);
                  onQuickInsertSyncSummary?.();
                }}
                className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-emerald-900 font-bold"
              >
                إدراج / تحديث خلاصة المستندات في المحرر
              </div>
              <div
                onClick={() => {
                  setActiveDropdown(null);
                  setMenuCoords(null);
                  onOpenWordExcelSync?.();
                }}
                className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-sky-900 font-semibold border-t border-sky-100"
              >
                إدارة الربط والمزامنة بين وورد وإكسل...
              </div>
            </div>
          )}
        </div>
      </div>

      {/* السطر الثاني: المزايا المولدة بالذكاء الاصطناعي بنقرة واحدة + الفهرس، الأختام، الرموز، الرأس والتذييل، الخط، الرابط */}
      <div className="ribbon-scroll-row gap-1.5">
        {aiLoading && (
          <span className="inline-flex items-center gap-1 px-2.5 h-[26px] rounded bg-indigo-50 border border-indigo-200 text-indigo-800 text-[10.5px] font-bold shrink-0">
            <Loader2 className="w-3 h-3 animate-spin" />
            <span>جاري جلب المزايا الذكية...</span>
          </span>
        )}

        {aiError && (
          <div className="inline-flex items-center gap-1.5 px-2.5 h-[26px] rounded bg-rose-50 border border-rose-300 text-rose-800 text-[10.5px] font-bold shrink-0">
            <span>{aiError}</span>
            <button
              type="button"
              onClick={() => setAiError(null)}
              className="!h-auto !min-h-0 !border-0 !bg-transparent text-rose-600 hover:text-rose-900 cursor-pointer"
              title="إغلاق"
            >
              ✕
            </button>
          </div>
        )}

        {aiAssets.map((asset) => {
          const isApplied = appliedAssetId === asset.id;
          return (
            <button
              key={asset.id}
              type="button"
              onClick={() => handleApplyAiAsset(asset)}
              className={`flex items-center gap-1.5 px-2.5 h-[28px] rounded-lg border shrink-0 cursor-pointer font-bold shadow-2xs transition ${
                isApplied
                  ? '!bg-gradient-to-b !from-amber-100 !via-yellow-100 !to-orange-100 !text-amber-950 !border-amber-400'
                  : '!bg-violet-50/90 hover:!bg-violet-100 !text-violet-950 !border-violet-300'
              }`}
              title={`${asset.description || asset.label} (انقر للتطبيق المباشر في المستند)`}
            >
              <span
                className="w-2.5 h-2.5 rounded-full border border-white/80 shrink-0"
                style={{ backgroundColor: asset.badgeColor || '#4f46e5' }}
              />
              {getCategoryIcon(asset.category)}
              <span>{isApplied ? `تم التطبيق ✓` : asset.label}</span>
            </button>
          );
        })}

        {/* 6. فهرس المحتويات (TOC) */}
        <div className="relative inline-block shrink-0">
          <button
            type="button"
            onClick={(e) => toggleDropdown('toc', e)}
            className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg cursor-pointer shadow-2xs ${
              activeDropdown === 'toc'
                ? '!bg-gradient-to-b !from-amber-100 !via-yellow-100 !to-orange-100 !border-amber-400 !text-amber-950 !font-bold'
                : 'bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 font-semibold'
            }`}
          >
            <FileText className="w-3.5 h-3.5 text-sky-700" />
            <span>فهرس (TOC)</span>
            <ChevronDown className="w-3 h-3 text-slate-500" />
          </button>
          {activeDropdown === 'toc' && menuCoords && (
            <div style={getDropdownStyle()} className="fixed bg-white/92 backdrop-blur-md border border-sky-200/90 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] ring-1 ring-sky-950/5 z-[99999] min-w-[200px] p-1 text-right">
              <div onClick={() => { setActiveDropdown(null); setMenuCoords(null); onInsertTOC?.(); }} className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-slate-800 font-semibold">توليد فهرس المحتويات</div>
            </div>
          )}
        </div>

        {/* 7. أختام وتصاديق */}
        <div className="relative inline-block shrink-0">
          <button
            type="button"
            onClick={(e) => toggleDropdown('stamps', e)}
            className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg cursor-pointer shadow-2xs ${
              activeDropdown === 'stamps'
                ? '!bg-gradient-to-b !from-amber-100 !via-yellow-100 !to-orange-100 !border-amber-400 !text-amber-950 !font-bold'
                : 'bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 font-semibold'
            }`}
          >
            <Stamp className="w-3.5 h-3.5 text-amber-600" />
            <span>أختام وتصاديق</span>
            <ChevronDown className="w-3 h-3 text-slate-500" />
          </button>
          {activeDropdown === 'stamps' && menuCoords && (
            <div style={getDropdownStyle()} className="fixed bg-white/92 backdrop-blur-md border border-sky-200/90 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] ring-1 ring-sky-950/5 z-[99999] min-w-[200px] p-1 text-right">
              <div onClick={() => handleAction('<div style="text-align:center; font-weight:bold; margin:15px; padding:12px; border:2px dashed #b91c1c; border-radius:8px; color:#b91c1c; display:inline-block;">[ختم المحكمة الابتدائية الرسمي]</div>')} className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-slate-800 font-semibold">ختم المحكمة الابتدائية</div>
              <div onClick={() => handleAction('<div style="text-align:right; font-weight:bold; margin:15px; color:#1d4ed8; padding:5px;">[صورة طبق الأصل مطابقة للأصل]</div>')} className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-slate-800 font-semibold">صورة طبق الأصل</div>
              <div onClick={() => handleAction('<div style="text-align:center; font-weight:bold; margin:15px; padding:10px; border:2px solid #047857; color:#047857; border-radius:4px;">[تصديق الإدارة القانونية]</div>')} className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-slate-800 font-semibold">تصديق الإدارة القانونية</div>
            </div>
          )}
        </div>

        {/* 8. رموز خاصة */}
        <div className="relative inline-block shrink-0">
          <button
            type="button"
            onClick={(e) => toggleDropdown('symbols', e)}
            className={`flex items-center gap-1 px-2.5 h-[28px] rounded-lg cursor-pointer shadow-2xs ${
              activeDropdown === 'symbols'
                ? '!bg-gradient-to-b !from-amber-100 !via-yellow-100 !to-orange-100 !border-amber-400 !text-amber-950 !font-bold'
                : 'bg-[#eef3f9] border border-slate-300/80 hover:bg-sky-100/80 text-slate-800 font-semibold'
            }`}
          >
            <Sigma className="w-3.5 h-3.5 text-indigo-600" />
            <span>رموز خاصة</span>
            <ChevronDown className="w-3 h-3 text-slate-500" />
          </button>
          {activeDropdown === 'symbols' && menuCoords && (
            <div style={getDropdownStyle()} className="fixed bg-white/92 backdrop-blur-md border border-sky-200/90 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] ring-1 ring-sky-950/5 z-[99999] min-w-[170px] p-1 text-right">
              <div onClick={() => handleAction(' © ')} className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-slate-800">حقوق النشر (©)</div>
              <div onClick={() => handleAction(' ® ')} className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-slate-800">علامة مسجلة (®)</div>
              <div onClick={() => handleAction(' ™ ')} className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-slate-800">علامة تجارية (™)</div>
              <div onClick={() => handleAction(' § ')} className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-slate-800">رمز المادة (§)</div>
              <div onClick={() => handleAction(' ⚖️ ')} className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-slate-800">ميزان العدالة (⚖️)</div>
              <div onClick={() => handleAction(' ✓ ')} className="px-3 py-2 rounded-lg text-xs hover:bg-amber-50 cursor-pointer text-slate-800">علامة صح (✓)</div>
            </div>
          )}
        </div>

        <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

        {/* 9. رأس وتذييل */}
        <button
          type="button"
          onClick={() => handleAction('<div style="font-size:10px; color:#64748b; border-bottom:1px solid #e2e8f0; margin-bottom:12px; text-align:center; padding-bottom:4px;">مستند رسمي صادر عن محكمة القفر الابتدائية</div>')}
          className="flex items-center gap-1 px-2.5 h-[26px] bg-white border border-slate-300 rounded hover:bg-slate-100 shrink-0 text-slate-700 cursor-pointer font-semibold shadow-xs"
          title="إدراج رأس وتذييل الصفحة"
        >
          <FileText className="w-3.5 h-3.5 text-slate-600" />
          <span>رأس وتذييل</span>
        </button>

        {/* 10. خط فاصل */}
        <button
          type="button"
          onClick={() => handleAction('<hr style="border: 1px solid #94a3b8; margin: 15px 0;" />')}
          className="flex items-center gap-1 px-2.5 h-[26px] bg-white border border-slate-300 rounded hover:bg-slate-100 shrink-0 text-slate-700 cursor-pointer font-semibold shadow-xs"
          title="إدراج خط أفقي فاصل"
        >
          <Minus className="w-3.5 h-3.5 text-slate-600" />
          <span>خط فاصل</span>
        </button>

        {/* 11. رابط تشعبي موحّد */}
        <button
          type="button"
          onClick={() => {
            setActiveDropdown(null);
            if (onOpenHyperlinkModal) {
              onOpenHyperlinkModal();
            }
          }}
          className="flex items-center gap-1 px-2.5 h-[26px] bg-white border border-slate-300 rounded hover:bg-blue-50 hover:border-blue-300 shrink-0 text-slate-700 cursor-pointer font-semibold shadow-xs"
          title="إدراج أو تحرير ارتباط تشعبي موحّد (Ctrl+K) — ويب، Word، Excel، Canva، مرجع داخلي"
        >
          <Link2 className="w-3.5 h-3.5 text-blue-600" />
          <span>رابط</span>
        </button>
      </div>
    </div>
  );
});

