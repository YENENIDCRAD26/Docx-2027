import React, { useEffect, useRef, useState } from 'react';
import {
  AlignJustify,
  Award,
  Check,
  ChevronDown,
  Frame,
  Palette,
  Printer,
  Sparkles,
  Stamp,
  Type,
  X,
} from 'lucide-react';
import { PageLineStyle, WordDocumentState } from '../../types';
import {
  isPageLinesEnabled,
  PAGE_LINE_COLOR_SWATCHES,
  PAGE_LINE_PRESETS,
  PAGE_LINE_SPACING_OPTIONS,
} from '../../utils/pageLinesConfig';
import { PageBackgroundMenuContent } from './PageBackgroundMenuContent';

export interface DocumentDesignState {
  pageColor: string;
  watermark: string;
  fontFamily: string;
  pageBorder: string;
  themeColor: string;
}

export interface DesignToolbarProps {
  design?: Partial<DocumentDesignState>;
  onUpdatePageColor: (color: string) => void;
  onUpdateWatermark: (text: string) => void;
  onUpdateFontFamily: (font: string) => void;
  onUpdateBorder: (borderStyle: string) => void;
  docState?: WordDocumentState;
  onUpdateDoc?: (partial: Partial<WordDocumentState>) => void;
  onOpenBordersModal?: () => void;
  onOpenPageLinesModal?: () => void;
  onOpenFillEffects?: (tab: 'gradient' | 'pattern' | 'picture') => void;
  onInsertOfficialStamp?: (type: 'court' | 'approved' | 'signature') => void;
  onPrint?: () => void;
}

type DesignMenuId = 'theme' | 'watermark' | 'pageColor' | 'border' | 'pageLines' | 'stamps';

const DesignToolbarComponent: React.FC<DesignToolbarProps> = ({
  design,
  onUpdatePageColor,
  onUpdateWatermark,
  onUpdateFontFamily,
  onUpdateBorder,
  docState,
  onUpdateDoc,
  onOpenBordersModal,
  onOpenPageLinesModal,
  onOpenFillEffects,
  onInsertOfficialStamp,
  onPrint,
}) => {
  const [activeMenu, setActiveMenu] = useState<DesignMenuId | null>(null);
  const [menuCoords, setMenuCoords] = useState<{ top?: number; bottom?: number; right: number; maxHeight?: number } | null>(null);
  const effectiveWatermark = design?.watermark ?? docState?.watermarkText ?? '';
  const [customWatermark, setCustomWatermark] = useState<string>(effectiveWatermark);
  const toolbarRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    setCustomWatermark(effectiveWatermark);
  }, [effectiveWatermark]);

  useEffect(() => {
    const handleOutsideClick = (event: MouseEvent) => {
      if (toolbarRef.current && !toolbarRef.current.contains(event.target as Node)) {
        setActiveMenu(null);
        setMenuCoords(null);
      }
    };
    document.addEventListener('mousedown', handleOutsideClick);
    return () => document.removeEventListener('mousedown', handleOutsideClick);
  }, []);

  const toggleMenu = (menuId: DesignMenuId, e: React.MouseEvent<HTMLButtonElement>) => {
    e.stopPropagation();
    if (activeMenu === menuId) {
      setActiveMenu(null);
      setMenuCoords(null);
      return;
    }
    const rect = e.currentTarget.getBoundingClientRect();
    const openUpward = rect.top > window.innerHeight * 0.55;
    const rightOffset = Math.max(8, Math.min(window.innerWidth - 260, window.innerWidth - rect.right));
    setMenuCoords(
      openUpward
        ? {
            bottom: Math.max(8, window.innerHeight - rect.top + 4),
            right: rightOffset,
            maxHeight: Math.max(180, rect.top - 16),
          }
        : {
            top: rect.bottom + 4,
            right: rightOffset,
            maxHeight: Math.max(180, window.innerHeight - rect.bottom - 16),
          }
    );
    setActiveMenu(menuId);
  };

  const closeMenu = () => {
    setActiveMenu(null);
    setMenuCoords(null);
  };

  const currentFont = (() => {
    const raw = (design?.fontFamily || docState?.fontFamily || 'Amiri').toLowerCase();
    if (raw.includes('playpen sans arabic')) return 'Playpen Sans Arabic';
    if (raw.includes('aref ruqaa ink')) return 'Aref Ruqaa Ink';
    if (raw.includes('aref ruqaa')) return 'Aref Ruqaa';
    if (raw.includes('harmattan')) return 'Harmattan';
    if (raw.includes('vibes')) return 'Vibes';
    if (raw.includes('homemade apple')) return 'Homemade Apple';
    if (raw.includes('reenie beanie')) return 'Reenie Beanie';
    if (raw.includes('caveat')) return 'Caveat';
    if (raw.includes('kalam')) return 'Kalam';
    if (raw.includes('patrick hand')) return 'Patrick Hand';
    if (raw.includes('arial')) return 'Arial';
    if (raw.includes('times')) return 'Times New Roman';
    if (raw.includes('cairo')) return 'Cairo';
    if (raw.includes('tajawal')) return 'Tajawal';
    if (raw.includes('traditional')) return 'Traditional Arabic';
    return 'Amiri';
  })();

  const currentPageColor = design?.pageColor || docState?.pageBgColor || '#ffffff';
  const currentThemeColor = design?.themeColor || docState?.themeColor || '#2563eb';
  const isBorderActive = design?.pageBorder
    ? design.pageBorder !== 'none'
    : Boolean(
        docState?.showBorders &&
          (docState?.borderStyle || docState?.pageBorderStyle) &&
          docState?.borderStyle !== 'none' &&
          docState?.pageBorderStyle !== 'none'
      );
  const currentLineStyle: PageLineStyle = (docState?.pageLineStyle || 'none') as PageLineStyle;
  const isPageLinesActive = isPageLinesEnabled(docState);
  const currentLineColor = docState?.pageLineColor || '#93c5fd';
  const currentLineSpacing = docState?.pageLineSpacing || 28;
  const currentMarginRule =
    docState?.pageLineMarginRule !== undefined
      ? Boolean(docState.pageLineMarginRule)
      : currentLineStyle === 'legal';

  return (
    <div
      ref={toolbarRef}
      onMouseDown={(e) => {
        const t = e.target as HTMLElement;
        if (t.closest('button') && !t.closest('input, select, textarea, label')) {
          e.preventDefault();
        }
      }}
      className="design-toolbar w-full flex flex-col gap-1 px-2 py-1 bg-gradient-to-b from-sky-50 via-sky-100/85 to-blue-100/75 dark:bg-slate-800 border-b border-sky-200/80 dark:border-slate-700 text-[11px] text-slate-800 dark:text-slate-100 box-border select-none"
      dir="rtl"
    >
      {/* السطر الأول: خطوط المستند، النسق، لون الصفحة، حدود الصفحة */}
      <div className="ribbon-scroll-row gap-1.5">
        {/* مجموعة تنسيق المستند والخطوط */}
        <div className="flex items-center gap-1.5 shrink-0">
        <div className="inline-flex items-center gap-1 h-[28px] px-2 bg-[#eef3f9] dark:bg-slate-900 border border-slate-300/80 dark:border-slate-600 rounded-lg shadow-2xs">
          <Type className="w-3.5 h-3.5 text-sky-700 shrink-0" />
          <select
            value={currentFont}
            onChange={(e) => {
              const selected = e.target.value;
              const fontStackMap: Record<string, string> = {
                'Playpen Sans Arabic': "'Playpen Sans Arabic', 'Caveat', cursive",
                'Aref Ruqaa': "'Aref Ruqaa', 'Caveat', cursive, serif",
                'Aref Ruqaa Ink': "'Aref Ruqaa Ink', 'Aref Ruqaa', 'Caveat', cursive, serif",
                'Harmattan': "'Harmattan', 'Playpen Sans Arabic', cursive",
                'Vibes': "'Vibes', 'Playpen Sans Arabic', 'Caveat', cursive",
                'Caveat': "'Caveat', 'Playpen Sans Arabic', cursive",
                'Reenie Beanie': "'Reenie Beanie', 'Playpen Sans Arabic', cursive",
                'Homemade Apple': "'Homemade Apple', 'Playpen Sans Arabic', cursive",
                'Kalam': "'Kalam', 'Playpen Sans Arabic', cursive",
                'Patrick Hand': "'Patrick Hand', 'Playpen Sans Arabic', cursive",
                'Cairo': "'Cairo', sans-serif",
                'Amiri': "'Amiri', serif",
                'Tajawal': "'Tajawal', sans-serif",
                'Traditional Arabic': "'Traditional Arabic', serif",
              };
              onUpdateFontFamily(fontStackMap[selected] || selected);
            }}
            title="خطوط المستند"
            className="h-full bg-transparent text-[11px] font-semibold text-slate-800 dark:text-slate-100 cursor-pointer outline-none"
          >
            <optgroup label="الخطوط القياسية والرسمية">
              <option value="Amiri">Amiri (نسخ)</option>
              <option value="Cairo">Cairo (عربي)</option>
              <option value="Tajawal">Tajawal (حديث)</option>
              <option value="Traditional Arabic">Traditional Arabic</option>
              <option value="Arial">الخط: Arial</option>
              <option value="Times New Roman">Times New Roman</option>
            </optgroup>
            <optgroup label="✍️ الخطوط اليدوية الحقيقية">
              <option value="Playpen Sans Arabic">قلم يومي حُر (Playpen Sans Arabic)</option>
              <option value="Aref Ruqaa">رقعة يدوية حرة (Aref Ruqaa)</option>
              <option value="Aref Ruqaa Ink">رقعة الحبر السائل (Aref Ruqaa Ink)</option>
              <option value="Harmattan">مفكرة يدوية (Harmattan)</option>
              <option value="Vibes">توقيع انسيابي (Vibes)</option>
              <option value="Caveat">كراسة يدوية (Caveat)</option>
              <option value="Kalam">حبر سائل (Kalam)</option>
              <option value="Reenie Beanie">قلم جاف سريع (Reenie Beanie)</option>
              <option value="Homemade Apple">توقيع شخصي (Homemade Apple)</option>
              <option value="Patrick Hand">دفتر يدوي (Patrick Hand)</option>
            </optgroup>
          </select>
        </div>

        {/* نسق المستند (ثيمات + ألوان سمة) */}
        <button
          type="button"
          onClick={(e) => toggleMenu('theme', e)}
          className={`h-[28px] px-2.5 text-[11px] rounded-lg border inline-flex items-center gap-1 shrink-0 cursor-pointer transition shadow-2xs ${
            activeMenu === 'theme'
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
              : 'bg-[#eef3f9] dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300/80 dark:border-slate-600 hover:bg-sky-100/80 font-semibold'
          }`}
          title="تطبيق نسق رسمي ولون سمة المستند"
        >
          <Sparkles className="w-3.5 h-3.5 text-amber-600 shrink-0" />
          <span>نسق المستند</span>
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
        </button>

        {activeMenu === 'theme' && menuCoords && (
          <div
            className="fixed w-64 bg-white/92 backdrop-blur-md dark:bg-slate-900/95 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 dark:border-slate-700 ring-1 ring-sky-950/5 z-[99999] p-2.5 space-y-2 text-right whitespace-normal"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
            dir="rtl"
          >
            <div className="flex items-center justify-between border-b border-sky-100 dark:border-slate-800 pb-1 text-[11px] font-bold text-slate-800 dark:text-slate-200">
              <span>نسق وسمات المستند الرسمية:</span>
              <button
                type="button"
                onClick={closeMenu}
                className="text-slate-400 hover:text-slate-600 p-0.5 cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
            <div className="space-y-1">
              {[
                { name: 'النسق الرسمي المعتمد', font: "'Amiri', serif", color: '#1e3a8a' },
                { name: 'النسق الملكي المذهب', font: "'Traditional Arabic', serif", color: '#b45309' },
                { name: 'النسق الزمردي التنفيذي', font: "'Cairo', sans-serif", color: '#047857' },
                { name: 'النسق النيلي الحديث', font: "'Tajawal', sans-serif", color: '#4338ca' },
              ].map((th) => (
                <button
                  key={th.name}
                  type="button"
                  onClick={() => {
                    onUpdateFontFamily(th.font);
                    onUpdateDoc?.({
                      fontFamily: th.font,
                      themeColor: th.color,
                      borderColor: th.color,
                    });
                    closeMenu();
                  }}
                  className="w-full text-right px-2.5 py-1.5 rounded-lg hover:bg-amber-50 dark:hover:bg-slate-800 flex items-center justify-between text-xs transition cursor-pointer"
                >
                  <span className="font-bold text-slate-700 dark:text-slate-200">{th.name}</span>
                  <span
                    className="w-3.5 h-3.5 rounded-full border border-slate-300 shrink-0"
                    style={{ backgroundColor: th.color }}
                  />
                </button>
              ))}
            </div>
            {onUpdateDoc && (
              <div className="pt-1.5 border-t border-sky-100 dark:border-slate-800 flex items-center justify-between">
                <span className="text-[11px] font-bold text-slate-600 dark:text-slate-300">لون السمة:</span>
                <div className="flex items-center gap-1">
                  {['#2563eb', '#16a34a', '#dc2626', '#9333ea', '#0f172a'].map((c) => (
                    <button
                      key={c}
                      type="button"
                      onClick={() => {
                        onUpdateDoc({ themeColor: c, borderColor: c });
                        closeMenu();
                      }}
                      className={`w-4 h-4 rounded-sm border cursor-pointer transition hover:scale-110 ${
                        currentThemeColor.toLowerCase() === c
                          ? 'ring-2 ring-amber-500 border-white'
                          : 'border-slate-300'
                      }`}
                      style={{ backgroundColor: c }}
                    />
                  ))}
                </div>
              </div>
            )}
          </div>
        )}
        </div>

        <div className="w-px h-4 bg-sky-300/65 shrink-0" />

        {/* حدود الصفحة */}
        <button
          type="button"
          onClick={(e) => toggleMenu('border', e)}
          className={`h-[28px] px-2.5 text-[11px] rounded-lg border inline-flex items-center gap-1 shrink-0 cursor-pointer transition shadow-2xs ${
            activeMenu === 'border' || isBorderActive
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
              : 'bg-[#eef3f9] dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300/80 dark:border-slate-600 hover:bg-sky-100/80 font-semibold'
          }`}
          title="حدود وإطارات الصفحة"
        >
          <Frame className="w-3.5 h-3.5 text-sky-700 shrink-0" />
          <span>حدود الصفحة</span>
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
        </button>

        {activeMenu === 'border' && menuCoords && (
          <div
            className="fixed w-64 bg-white/92 backdrop-blur-md dark:bg-slate-900/95 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 dark:border-slate-700 ring-1 ring-sky-950/5 z-[99999] p-2.5 space-y-1.5 text-right whitespace-normal"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
            dir="rtl"
          >
            <div className="flex items-center justify-between border-b border-sky-100 dark:border-slate-800 pb-1 text-[11px] font-bold text-slate-700 dark:text-slate-200">
              <span>حدود وإطار الصفحة:</span>
              {onOpenBordersModal && (
                <button
                  type="button"
                  onClick={() => {
                    closeMenu();
                    onOpenBordersModal();
                  }}
                  className="text-[10px] text-sky-700 hover:underline font-bold cursor-pointer"
                >
                  كافة الإطارات...
                </button>
              )}
            </div>
            {[
              { id: 'none', label: 'بدون حدود (إزالة الإطار)' },
              { id: '1px solid #2b579a', label: 'إطار أزرق أحادي (1px solid)' },
              { id: 'court', label: 'إطار المحاكم المزدوج الرسمي' },
              { id: 'royal', label: 'إطار أندلسي ملكي مزخرف' },
              { id: 'gold', label: 'إطار ذهبي فاخر' },
              { id: 'dashed', label: 'إطار متقطع رسمي' },
            ].map((b) => (
              <button
                key={b.id}
                type="button"
                onClick={() => {
                  onUpdateBorder(b.id);
                  closeMenu();
                }}
                className="w-full text-right px-2.5 py-1.5 rounded-lg hover:bg-amber-50 dark:hover:bg-slate-800 text-xs font-bold text-slate-700 dark:text-slate-200 flex items-center justify-between cursor-pointer"
              >
                <span>{b.label}</span>
                {((b.id === 'none' && !isBorderActive) ||
                  (isBorderActive && (docState?.borderStyle === b.id || docState?.pageBorderStyle === b.id))) && (
                  <Check className="w-3.5 h-3.5 text-amber-700" />
                )}
              </button>
            ))}
          </div>
        )}

        {/* نمط تسطير الصفحة */}
        <button
          type="button"
          onClick={(e) => toggleMenu('pageLines', e)}
          className={`h-[28px] px-2.5 text-[11px] rounded-lg border inline-flex items-center gap-1 shrink-0 cursor-pointer transition shadow-2xs ${
            activeMenu === 'pageLines' || isPageLinesActive
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
              : 'bg-[#eef3f9] dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300/80 dark:border-slate-600 hover:bg-sky-100/80 font-semibold'
          }`}
          title="تسطير الصفحة (مسطر، قانوني، مربعات، نقطي)"
        >
          <AlignJustify className="w-3.5 h-3.5 text-sky-700 shrink-0" />
          <span>تسطير الصفحة</span>
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
        </button>

        {activeMenu === 'pageLines' && menuCoords && (
          <div
            className="fixed w-72 bg-white/92 backdrop-blur-md dark:bg-slate-900/95 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 dark:border-slate-700 ring-1 ring-sky-950/5 z-[99999] p-2.5 space-y-2 text-right whitespace-normal max-h-[75vh] overflow-y-auto"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
            dir="rtl"
          >
            <div className="flex items-center justify-between border-b border-sky-100 dark:border-slate-800 pb-1 text-[11px] font-bold text-slate-700 dark:text-slate-200">
              <span>نمط تسطير الصفحة:</span>
              {(onOpenPageLinesModal || onOpenBordersModal) && (
                <button
                  type="button"
                  onClick={() => {
                    closeMenu();
                    if (onOpenPageLinesModal) onOpenPageLinesModal();
                    else onOpenBordersModal?.();
                  }}
                  className="text-[10px] text-sky-700 hover:underline font-bold cursor-pointer"
                >
                  تخصيص متقدم...
                </button>
              )}
            </div>

            <div className="space-y-1 max-h-48 overflow-y-auto pl-0.5">
              {PAGE_LINE_PRESETS.map((preset) => {
                const selected = currentLineStyle === preset.id;
                return (
                  <button
                    key={preset.id}
                    type="button"
                    onClick={() => {
                      onUpdateDoc?.({
                        pageLineStyle: preset.id,
                        pageLineSpacing: preset.defaultSpacing,
                        pageLineColor: preset.defaultColor || currentLineColor,
                        pageLineMarginRule:
                          preset.id === 'none'
                            ? false
                            : preset.defaultMarginRule !== undefined
                            ? preset.defaultMarginRule
                            : currentMarginRule,
                      });
                      closeMenu();
                    }}
                    className={`w-full text-right px-2.5 py-1.5 rounded-lg text-xs font-bold flex items-center justify-between cursor-pointer transition ${
                      selected
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border border-amber-400 text-amber-950'
                        : 'hover:bg-sky-50 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200'
                    }`}
                  >
                    <span className="flex items-center gap-1.5">
                      <span>{preset.icon}</span>
                      <span>{preset.name}</span>
                    </span>
                    {selected && <Check className="w-3.5 h-3.5 text-amber-700 shrink-0" />}
                  </button>
                );
              })}
            </div>

            <div className="pt-1.5 border-t border-sky-100 dark:border-slate-800 space-y-2">
              <div className="flex items-center justify-between text-[11px] font-bold text-slate-600 dark:text-slate-300">
                <span>لون السطر:</span>
                <div className="flex items-center gap-1">
                  {PAGE_LINE_COLOR_SWATCHES.slice(0, 6).map((sw) => (
                    <button
                      key={sw.color}
                      type="button"
                      onClick={() => onUpdateDoc?.({ pageLineColor: sw.color })}
                      className={`w-4 h-4 rounded-full border cursor-pointer transition ${
                        currentLineColor.toLowerCase() === sw.color.toLowerCase()
                          ? 'ring-2 ring-amber-500 scale-110'
                          : 'border-slate-300'
                      }`}
                      style={{ backgroundColor: sw.color }}
                      title={sw.label}
                    />
                  ))}
                </div>
              </div>

              <div className="flex items-center justify-between text-[11px] font-bold text-slate-600 dark:text-slate-300">
                <span>التباعد:</span>
                <div className="flex items-center gap-1">
                  {PAGE_LINE_SPACING_OPTIONS.map((sp) => (
                    <button
                      key={sp.value}
                      type="button"
                      onClick={() =>
                        onUpdateDoc?.({
                          pageLineSpacing: sp.value,
                          ...(currentLineStyle === 'none' ? { pageLineStyle: 'ruled' } : {}),
                        })
                      }
                      className={`px-1.5 py-0.5 rounded text-[10px] border cursor-pointer ${
                        currentLineSpacing === sp.value
                          ? 'bg-sky-700 text-white border-sky-700 font-bold'
                          : 'bg-slate-100 border-slate-300 text-slate-700'
                      }`}
                    >
                      {sp.label}
                    </button>
                  ))}
                </div>
              </div>

              <button
                type="button"
                onClick={() =>
                  onUpdateDoc?.({
                    pageLineMarginRule: !currentMarginRule,
                    ...(currentLineStyle === 'none' && !currentMarginRule ? { pageLineStyle: 'ruled' } : {}),
                  })
                }
                className={`w-full py-1.5 px-2.5 rounded-lg border text-[11px] font-bold flex items-center justify-between cursor-pointer transition ${
                  currentMarginRule
                    ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950'
                    : 'bg-[#eef3f9] border-slate-300 text-slate-700 hover:bg-sky-50'
                }`}
              >
                <span>خط الهامش العمودي الجانبي</span>
                <span>{currentMarginRule ? 'مفعل ✓' : 'معطل'}</span>
              </button>
            </div>
          </div>
        )}

        {/* لون الصفحة (منتقي مباشر + قائمة ألوان سريعة) */}
        <div className="inline-flex items-center h-[28px] bg-[#eef3f9] dark:bg-slate-900 border border-slate-300/80 dark:border-slate-600 rounded-lg overflow-hidden shrink-0 shadow-2xs">
          <label
            className="h-full px-2 text-[11px] font-semibold text-slate-800 dark:text-slate-100 inline-flex items-center gap-1.5 cursor-pointer hover:bg-sky-100/80 dark:hover:bg-slate-800"
            title="لون خلفية الصفحة"
          >
            <Palette className="w-3.5 h-3.5 text-purple-600 shrink-0" />
            <span>لون الصفحة</span>
            <input
              type="color"
              value={currentPageColor}
              onChange={(e) => onUpdatePageColor(e.target.value)}
              className="w-4 h-4 p-0 border border-slate-300 rounded-xs cursor-pointer bg-transparent"
            />
          </label>
          <button
            type="button"
            onClick={(e) => toggleMenu('pageColor', e)}
            className={`h-full px-1.5 border-r border-slate-300/70 dark:border-slate-600 cursor-pointer flex items-center transition ${
              activeMenu === 'pageColor'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950'
                : 'hover:bg-sky-100/80 dark:hover:bg-slate-800 text-slate-600'
            }`}
            title="ألوان الورق الجاهزة"
          >
            <ChevronDown className="w-3 h-3" />
          </button>
        </div>

        {activeMenu === 'pageColor' && menuCoords && (
          <div
            className="fixed w-72 bg-white/95 backdrop-blur-md dark:bg-slate-900/95 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 dark:border-slate-700 ring-1 ring-sky-950/5 z-[99999] p-2.5 text-right whitespace-normal max-h-[80vh] overflow-y-auto"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
            dir="rtl"
          >
            <PageBackgroundMenuContent
              docState={docState}
              onUpdateDoc={(partial) => {
                if (onUpdateDoc) {
                  onUpdateDoc(partial);
                } else if (partial.pageBgColor) {
                  onUpdatePageColor(partial.pageBgColor);
                }
              }}
              onOpenFillEffects={(tab) => onOpenFillEffects?.(tab)}
              onClose={closeMenu}
            />
          </div>
        )}
      </div>

      {/* السطر الثاني: العلامة المائية، الأختام الرسمية، معاينة الطباعة، وألوان ورق سريعة */}
      <div className="ribbon-scroll-row gap-1.5">
        {/* علامة مائية */}
        <button
          type="button"
          onClick={(e) => toggleMenu('watermark', e)}
          className={`h-[28px] px-2.5 text-[11px] rounded-lg border inline-flex items-center gap-1 shrink-0 cursor-pointer transition shadow-2xs ${
            activeMenu === 'watermark' || effectiveWatermark
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
              : 'bg-[#eef3f9] dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300/80 dark:border-slate-600 hover:bg-sky-100/80 font-semibold'
          }`}
          title="إدراج أو تعديل العلامة المائية"
        >
          <Stamp className="w-3.5 h-3.5 text-amber-700 shrink-0" />
          <span>{effectiveWatermark ? `علامة: ${effectiveWatermark}` : 'علامة مائية'}</span>
          <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
        </button>

        {activeMenu === 'watermark' && menuCoords && (
          <div
            className="fixed w-64 bg-white/92 backdrop-blur-md dark:bg-slate-900/95 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 dark:border-slate-700 ring-1 ring-sky-950/5 z-[99999] p-2.5 space-y-2 text-right whitespace-normal"
            style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
            dir="rtl"
          >
            <div className="flex items-center justify-between border-b border-sky-100 dark:border-slate-800 pb-1 text-[11px] font-bold text-slate-700 dark:text-slate-200">
              <span>العلامة المائية للصفحة:</span>
              {effectiveWatermark && (
                <button
                  type="button"
                  onClick={() => {
                    onUpdateWatermark('');
                    closeMenu();
                  }}
                  className="text-[10px] text-rose-600 hover:underline font-bold cursor-pointer"
                >
                  إزالة
                </button>
              )}
            </div>
            <div className="space-y-1">
              {['مسودة', 'سري للغاية', 'معتمد ونهائي', 'صورة طبق الأصل', 'عاجل'].map((w) => (
                <button
                  key={w}
                  type="button"
                  onClick={() => {
                    onUpdateWatermark(w);
                    closeMenu();
                  }}
                  className={`w-full text-right px-2.5 py-1.5 rounded-lg text-xs flex items-center justify-between transition cursor-pointer ${
                    effectiveWatermark === w
                      ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 font-bold border border-amber-400'
                      : 'hover:bg-sky-50 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200'
                  }`}
                >
                  <span>{w}</span>
                  {effectiveWatermark === w && <Check className="w-3.5 h-3.5 text-amber-700" />}
                </button>
              ))}
            </div>
            <div className="pt-1.5 border-t border-sky-100 dark:border-slate-800 flex gap-1">
              <input
                type="text"
                value={customWatermark}
                onChange={(e) => setCustomWatermark(e.target.value)}
                placeholder="نص مخصص..."
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    onUpdateWatermark(customWatermark);
                    closeMenu();
                  }
                }}
                className="flex-1 bg-slate-50 dark:bg-slate-800 border border-slate-300 dark:border-slate-600 rounded px-2 py-1 text-xs outline-none"
              />
              <button
                type="button"
                onClick={() => {
                  onUpdateWatermark(customWatermark);
                  closeMenu();
                }}
                className="px-2.5 py-1 bg-amber-600 hover:bg-amber-700 text-white rounded text-xs font-bold cursor-pointer"
              >
                تطبيق
              </button>
            </div>
          </div>
        )}

        <div className="w-px h-4 bg-sky-300/65 shrink-0" />

        {/* مسح العلامة / سريعة */}
        <div className="flex items-center gap-1 shrink-0">
          {[
            { color: '#ffffff', label: 'ورق أبيض' },
            { color: '#fffbeb', label: 'عاجي' },
            { color: '#0f172a', label: 'ليلي' },
          ].map((preset) => (
            <button
              key={preset.color}
              type="button"
              onClick={() => onUpdatePageColor(preset.color)}
              className={`h-[28px] px-2.5 rounded-lg border text-[11px] inline-flex items-center gap-1 cursor-pointer transition shadow-2xs ${
                currentPageColor.toLowerCase() === preset.color
                  ? 'border-amber-400 bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 font-bold'
                  : 'border-slate-300/80 bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 font-semibold'
              }`}
              title={`تعيين لون الصفحة: ${preset.label}`}
            >
              <span className="w-2.5 h-2.5 rounded-full border border-slate-400" style={{ backgroundColor: preset.color }} />
              <span>{preset.label}</span>
            </button>
          ))}
        </div>


        {/* أختام رسمية ومعاينة الطباعة (عند الربط داخل شريط الوورد) */}
        {onInsertOfficialStamp && (
          <>
            <div className="w-px h-4 bg-sky-300/65 shrink-0 mx-0.5" />
            <button
              type="button"
              onClick={(e) => toggleMenu('stamps', e)}
              className={`h-[28px] px-2.5 text-[11px] border rounded-lg inline-flex items-center gap-1 shrink-0 cursor-pointer transition shadow-2xs ${
                activeMenu === 'stamps'
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
                  : 'bg-[#eef3f9] dark:bg-slate-900 text-slate-800 dark:text-slate-100 border-slate-300/80 dark:border-slate-600 hover:bg-sky-100/80 font-semibold'
              }`}
              title="أختام وتوثيقات رسمية"
            >
              <Award className="w-3.5 h-3.5 text-emerald-700 shrink-0" />
              <span>أختام رسمية</span>
              <ChevronDown className="w-3 h-3 text-slate-500 shrink-0" />
            </button>

            {activeMenu === 'stamps' && menuCoords && (
              <div
                className="fixed w-60 bg-white/92 backdrop-blur-md dark:bg-slate-900/95 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 dark:border-slate-700 ring-1 ring-sky-950/5 z-[99999] p-2 space-y-1 text-right whitespace-normal"
                style={{ ...(menuCoords.top !== undefined ? { top: `${menuCoords.top}px` } : { bottom: `${menuCoords.bottom}px`, maxHeight: `${menuCoords.maxHeight}px`, overflowY: 'auto' }), right: `${menuCoords.right}px` }}
                dir="rtl"
              >
                <button
                  type="button"
                  onClick={() => {
                    onInsertOfficialStamp('court');
                    closeMenu();
                  }}
                  className="w-full text-right px-2.5 py-1.5 rounded-lg hover:bg-amber-50 text-xs font-bold text-slate-800 cursor-pointer"
                >
                  ختم المحكمة والتوثيق
                </button>
                <button
                  type="button"
                  onClick={() => {
                    onInsertOfficialStamp('approved');
                    closeMenu();
                  }}
                  className="w-full text-right px-2.5 py-1.5 rounded-lg hover:bg-amber-50 text-xs font-bold text-slate-800 cursor-pointer"
                >
                  كليشيه المصادقة الرسمية
                </button>
                <button
                  type="button"
                  onClick={() => {
                    onInsertOfficialStamp('signature');
                    closeMenu();
                  }}
                  className="w-full text-right px-2.5 py-1.5 rounded-lg hover:bg-amber-50 text-xs font-bold text-slate-800 cursor-pointer"
                >
                  صندوق التوقيع والبصمة
                </button>
              </div>
            )}
          </>
        )}

        {onPrint && (
          <button
            type="button"
            onClick={onPrint}
            className="h-[28px] px-2.5 text-[11px] bg-sky-700 hover:bg-sky-800 text-white rounded-lg font-bold inline-flex items-center gap-1 shrink-0 cursor-pointer shadow-2xs transition"
            title="معاينة قبل الطباعة"
          >
            <Printer className="w-3.5 h-3.5 shrink-0" />
            <span>معاينة الطباعة</span>
          </button>
        )}
      </div>
    </div>
  );
};

export const DesignToolbar = React.memo(DesignToolbarComponent, (prev, next) => {
  if (
    prev.design !== next.design ||
    prev.onUpdatePageColor !== next.onUpdatePageColor ||
    prev.onUpdateWatermark !== next.onUpdateWatermark ||
    prev.onUpdateFontFamily !== next.onUpdateFontFamily ||
    prev.onUpdateBorder !== next.onUpdateBorder ||
    prev.onUpdateDoc !== next.onUpdateDoc ||
    prev.onOpenBordersModal !== next.onOpenBordersModal ||
    prev.onOpenPageLinesModal !== next.onOpenPageLinesModal ||
    prev.onOpenFillEffects !== next.onOpenFillEffects ||
    prev.onInsertOfficialStamp !== next.onInsertOfficialStamp ||
    prev.onPrint !== next.onPrint
  ) {
    return false;
  }
  const p = prev.docState;
  const n = next.docState;
  if (p === n) return true;
  if (!p || !n) return p === n;
  return (
    p.pageBgColor === n.pageBgColor &&
    p.pageBackground === n.pageBackground &&
    p.watermarkText === n.watermarkText &&
    p.fontFamily === n.fontFamily &&
    p.themeColor === n.themeColor &&
    p.showBorders === n.showBorders &&
    p.borderStyle === n.borderStyle &&
    p.pageBorderStyle === n.pageBorderStyle &&
    p.borderColor === n.borderColor &&
    p.pageBorderColor === n.pageBorderColor &&
    p.borderWidth === n.borderWidth &&
    p.pageBorderWidth === n.pageBorderWidth &&
    p.pageBorderPreset === n.pageBorderPreset &&
    p.pageBorderSides === n.pageBorderSides &&
    p.pageBorderArt === n.pageBorderArt &&
    p.pageBorderApplyTo === n.pageBorderApplyTo &&
    p.pageBorderMeasureFrom === n.pageBorderMeasureFrom &&
    p.pageBorderMarginsPt === n.pageBorderMarginsPt &&
    p.pageLineStyle === n.pageLineStyle &&
    p.pageLineColor === n.pageLineColor &&
    p.pageLineSpacing === n.pageLineSpacing &&
    p.pageLineMarginRule === n.pageLineMarginRule &&
    p.pageLineOpacity === n.pageLineOpacity &&
    p.textColor === n.textColor
  );
});
