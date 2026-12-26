import React, { useState, useRef, useEffect, useCallback } from 'react';
import { createPortal } from 'react-dom';
import {
  AlignRight,
  AlignCenter,
  AlignLeft,
  AlignJustify,
  ChevronDown,
  Sparkles,
  Check,
  Eraser,
  SlidersHorizontal,
  RotateCcw,
} from 'lucide-react';
import {
  applyWordParagraphAlignment,
  applyArabicKashida,
  getActiveParagraphAlignment,
  recalculateActiveKashidaBlocks,
  WordAlignmentType,
  KashidaLevel,
} from '../utils/paragraphAlignmentEngine';
import {
  AdaptiveKashidaConfig,
  AdaptiveKashidaMode,
  DEFAULT_ADAPTIVE_KASHIDA_CONFIG,
  loadAdaptiveKashidaConfig,
  saveAdaptiveKashidaConfig,
} from '../utils/paperDimensions';

export interface AlignmentRibbonProps {
  activeAlignment: WordAlignmentType;
  activeKashida: KashidaLevel;
  onAlignmentChange: (alignment: WordAlignmentType, kashida: KashidaLevel) => void;
  onBeforeAction?: () => void;
  onAfterAction?: () => void;
  afterAlignSlot?: React.ReactNode;
}

interface MenuCoords {
  top?: number;
  bottom?: number;
  left: number;
  maxHeight: number;
}

const KASHIDA_OPTIONS: {
  id: KashidaLevel;
  label: string;
  desc: string;
  preview: string;
  badge: string;
}[] = [
  {
    id: 'auto',
    label: 'كشيدة تلقائية (ذكية A4)',
    desc: 'تكيف تلقائي ذكي حسب فراغ السطر الأخير (50% / 70%)',
    preview: 'بسـم اللـه',
    badge: 'تلقائي',
  },
  {
    id: 'low',
    label: 'كشيدة خفيفة',
    desc: 'مدّ خفيف متوازن للحروف المتصلة',
    preview: 'بسـم اللـه',
    badge: '١×',
  },
  {
    id: 'medium',
    label: 'كشيدة متوسطة',
    desc: 'مدّ قياسي رسمي للمخاطبات والعقود',
    preview: 'بســم اللـه',
    badge: '٢×',
  },
  {
    id: 'high',
    label: 'كشيدة عريضة',
    desc: 'مدّ واسع وبارز للعناوين وتنسيق السطور',
    preview: 'بســــم اللـه',
    badge: '٤×',
  },
  {
    id: 'none',
    label: 'إزالة الكشيدة نهائياً',
    desc: 'إزالة رموز التطويل (ـ) وإعادة النص لوضعه الطبيعي',
    preview: 'بسم الله',
    badge: '✕',
  },
];

const KASHIDA_SHORT_LABELS: Record<KashidaLevel, string> = {
  none: 'كشيدة عربي',
  auto: 'كشيدة: تلقائي',
  low: 'كشيدة: خفيفة',
  medium: 'كشيدة: متوسطة',
  high: 'كشيدة: عريضة',
};

export const AlignmentRibbon: React.FC<AlignmentRibbonProps> = ({
  activeAlignment,
  activeKashida,
  onAlignmentChange,
  onBeforeAction,
  onAfterAction,
  afterAlignSlot,
}) => {
  const [showKashidaMenu, setShowKashidaMenu] = useState<boolean>(false);
  const [showThresholdSettings, setShowThresholdSettings] = useState<boolean>(false);
  const [adaptiveConfig, setAdaptiveConfig] = useState<AdaptiveKashidaConfig>(() =>
    loadAdaptiveKashidaConfig()
  );
  const [activeGapInfo, setActiveGapInfo] = useState<{
    mode?: AdaptiveKashidaMode;
    gapRatio?: number;
  } | null>(null);
  const [menuCoords, setMenuCoords] = useState<MenuCoords>({ top: 0, left: 8, maxHeight: 360 });
  const kashidaBtnRef = useRef<HTMLButtonElement>(null);
  const menuPortalRef = useRef<HTMLDivElement>(null);
  const savedLocalRangeRef = useRef<Range | null>(null);

  const syncAdaptiveToolbarInfo = useCallback(() => {
    setAdaptiveConfig(loadAdaptiveKashidaConfig());
    const state = getActiveParagraphAlignment();
    setActiveGapInfo({
      mode: state.kashidaMode,
      gapRatio: state.gapRatio,
    });
  }, []);

  const captureLocalSelection = useCallback(() => {
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const range = sel.getRangeAt(0);
      const container = range.commonAncestorContainer;
      const el = container.nodeType === 1 ? (container as HTMLElement) : container.parentElement;
      if (el?.closest('[data-doc-editor="true"]')) {
        try {
          savedLocalRangeRef.current = range.cloneRange();
        } catch {
          // ignore
        }
      }
    }
  }, []);

  const restoreBestSelection = useCallback(() => {
    onBeforeAction?.();
    const sel = window.getSelection();
    if (savedLocalRangeRef.current && sel) {
      const range = savedLocalRangeRef.current;
      const container = range.commonAncestorContainer;
      const el = container.nodeType === 1 ? (container as HTMLElement) : container.parentElement;
      const editorHost = el?.closest('[data-doc-editor="true"]') as HTMLElement | null;
      if (editorHost && editorHost.isConnected) {
        if (document.activeElement !== editorHost) {
          editorHost.focus({ preventScroll: true });
        }
        try {
          sel.removeAllRanges();
          sel.addRange(range);
        } catch {
          // ignore
        }
      }
    }
  }, [onBeforeAction]);

  const computeMenuCoords = useCallback(() => {
    const btn = kashidaBtnRef.current;
    if (!btn) return;
    const rect = btn.getBoundingClientRect();
    const menuWidth = Math.min(288, window.innerWidth - 16);
    const openUpward = rect.top > window.innerHeight * 0.5;

    let left = rect.right - menuWidth;
    if (left < 8) left = 8;
    if (left + menuWidth > window.innerWidth - 8) {
      left = Math.max(8, window.innerWidth - menuWidth - 8);
    }

    if (openUpward) {
      setMenuCoords({
        bottom: Math.max(8, window.innerHeight - rect.top + 8),
        left,
        maxHeight: Math.min(420, Math.max(200, rect.top - 16)),
      });
    } else {
      setMenuCoords({
        top: rect.bottom + 8,
        left,
        maxHeight: Math.min(420, Math.max(200, window.innerHeight - rect.bottom - 16)),
      });
    }
  }, []);

  useEffect(() => {
    if (!showKashidaMenu) return;

    syncAdaptiveToolbarInfo();
    computeMenuCoords();

    const handlePointerDownOutside = (e: PointerEvent) => {
      const target = e.target as Node | null;
      if (
        (kashidaBtnRef.current && target && kashidaBtnRef.current.contains(target)) ||
        (menuPortalRef.current && target && menuPortalRef.current.contains(target))
      ) {
        return;
      }
      setShowKashidaMenu(false);
    };

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setShowKashidaMenu(false);
      }
    };

    const handleReposition = () => computeMenuCoords();

    document.addEventListener('pointerdown', handlePointerDownOutside, true);
    document.addEventListener('keydown', handleKeyDown);
    window.addEventListener('resize', handleReposition);
    window.addEventListener('scroll', handleReposition, true);

    return () => {
      document.removeEventListener('pointerdown', handlePointerDownOutside, true);
      document.removeEventListener('keydown', handleKeyDown);
      window.removeEventListener('resize', handleReposition);
      window.removeEventListener('scroll', handleReposition, true);
    };
  }, [showKashidaMenu, computeMenuCoords]);

  const handleSelectAlignment = (
    e: React.MouseEvent,
    alignment: WordAlignmentType,
    kashida: KashidaLevel = activeKashida
  ) => {
    e.preventDefault();
    e.stopPropagation();
    captureLocalSelection();
    restoreBestSelection();

    const targetKashida: KashidaLevel =
      alignment === 'justify'
        ? kashida === 'none'
          ? 'medium'
          : kashida
        : 'none';

    applyWordParagraphAlignment(alignment, { kashidaLevel: targetKashida });
    captureLocalSelection();
    onAfterAction?.();
    onAlignmentChange(alignment, targetKashida);
    setShowKashidaMenu(false);
  };

  const handleSelectKashidaLevel = (
    e: React.MouseEvent,
    level: KashidaLevel,
    forceJustify: boolean = false
  ) => {
    e.preventDefault();
    e.stopPropagation();
    restoreBestSelection();

    const applied = applyArabicKashida(level, {
      preserveAlignment: !forceJustify,
      forceJustify,
    });

    const latestState = getActiveParagraphAlignment();
    const resolvedAlign = forceJustify && level !== 'none'
      ? 'justify'
      : latestState.alignment || activeAlignment;

    if (!applied && forceJustify) {
      applyWordParagraphAlignment('justify', { kashidaLevel: level });
    }

    captureLocalSelection();
    syncAdaptiveToolbarInfo();
    onAfterAction?.();
    onAlignmentChange(resolvedAlign, level);
    setShowKashidaMenu(false);
  };

  const handleToggleQuickKashida = (e: React.MouseEvent) => {
    const nextLevel: KashidaLevel = activeKashida === 'none' ? 'medium' : 'none';
    handleSelectKashidaLevel(e, nextLevel, false);
  };

  const handleUpdateAdaptiveConfig = (
    patch: Partial<AdaptiveKashidaConfig>,
    reapplyNow: boolean = false
  ) => {
    const next = saveAdaptiveKashidaConfig(patch);
    setAdaptiveConfig(next);
    if (reapplyNow) {
      restoreBestSelection();
      const updated = recalculateActiveKashidaBlocks();
      const latest = getActiveParagraphAlignment();
      setActiveGapInfo({ mode: latest.kashidaMode, gapRatio: latest.gapRatio });
      if (updated) {
        captureLocalSelection();
        onAfterAction?.();
        onAlignmentChange(
          latest.alignment || activeAlignment,
          latest.kashidaLevel !== 'none' ? latest.kashidaLevel : activeKashida
        );
      }
    }
  };

  const alignButtons: {
    id: WordAlignmentType;
    label: string;
    icon: React.ReactNode;
  }[] = [
    {
      id: 'right',
      label: 'محاذاة لليمين',
      icon: <AlignRight className="w-4 h-4" />,
    },
    {
      id: 'center',
      label: 'توسيط',
      icon: <AlignCenter className="w-4 h-4" />,
    },
    {
      id: 'left',
      label: 'محاذاة لليسار',
      icon: <AlignLeft className="w-4 h-4" />,
    },
    {
      id: 'justify',
      label: 'ضبط',
      icon: <AlignJustify className="w-4 h-4" />,
    },
  ];

  const isKashidaActive = activeKashida !== 'none';

  return (
    <div
      dir="rtl"
      data-home-unwrap="true"
      className="relative inline-flex items-center gap-1 bg-sky-100/55 px-1 h-[28px] rounded-lg border border-sky-200/80 select-none shrink-0"
    >
      {alignButtons.map((btn) => {
        const isActive = activeAlignment === btn.id;
        return (
          <button
            key={btn.id}
            type="button"
            onPointerDown={() => {
              captureLocalSelection();
            }}
            onMouseDown={(e) => {
              e.preventDefault();
              captureLocalSelection();
            }}
            onClick={(e) => handleSelectAlignment(e, btn.id)}
            title={btn.label}
            className={`flex items-center gap-1.5 px-2.5 h-[36px] rounded-lg text-[11.5px] font-semibold border transition cursor-pointer shrink-0 whitespace-nowrap shadow-2xs ${
              isActive
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
            }`}
          >
            <span className="w-4 h-4 flex items-center justify-center [&>svg]:w-4 [&>svg]:h-4 shrink-0">{btn.icon}</span>
            <span>{btn.label}</span>
          </button>
        );
      })}

      <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />

      {afterAlignSlot && (
        <>
          {afterAlignSlot}
          <div className="w-px h-4 bg-sky-300/65 mx-0.5 shrink-0" />
        </>
      )}

      {/* زر القائمة المنسدلة للكشيدة العربية (Arabic Kashida Dropdown) */}
      <div className="relative inline-flex items-center shrink-0">
        <button
          ref={kashidaBtnRef}
          type="button"
          onMouseDown={(e) => {
            e.preventDefault();
            e.stopPropagation();
            captureLocalSelection();
          }}
          onClick={(e) => {
            e.preventDefault();
            e.stopPropagation();
            captureLocalSelection();
            if (!showKashidaMenu) {
              computeMenuCoords();
              setShowKashidaMenu(true);
            } else {
              setShowKashidaMenu(false);
            }
          }}
          aria-expanded={showKashidaMenu}
          aria-haspopup="menu"
          title="قائمة الكشيدة العربية (تطويل الحروف \u0640)"
          className={`flex items-center gap-1.5 px-2.5 h-[36px] rounded-lg text-[11.5px] font-semibold border transition cursor-pointer touch-manipulation whitespace-nowrap shrink-0 shadow-2xs ${
            isKashidaActive || showKashidaMenu
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
              : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
          }`}
        >
          <Sparkles className={`w-4 h-4 shrink-0 ${isKashidaActive || showKashidaMenu ? 'text-amber-700' : 'text-sky-700'}`} />
          <span>{KASHIDA_SHORT_LABELS[activeKashida]}</span>
          <ChevronDown className={`w-3 h-3 transition-transform duration-150 ${showKashidaMenu ? 'rotate-180' : ''}`} />
        </button>

        {/* القائمة المنسدلة العائمة فوق مستوى الشريط عبر Portal لتفادي القص على الموبايل */}
        {showKashidaMenu &&
          typeof document !== 'undefined' &&
          createPortal(
            <div
              ref={menuPortalRef}
              dir="rtl"
              role="menu"
              onMouseDown={(e) => {
                const targetEl = e.target as HTMLElement | null;
                if (!targetEl || !['INPUT', 'LABEL'].includes(targetEl.tagName)) {
                  e.preventDefault();
                }
                e.stopPropagation();
              }}
              style={{
                position: 'fixed',
                top: menuCoords.top !== undefined ? `${menuCoords.top}px` : undefined,
                bottom: menuCoords.bottom !== undefined ? `${menuCoords.bottom}px` : undefined,
                left: `${menuCoords.left}px`,
                maxHeight: `${menuCoords.maxHeight}px`,
                width: 'min(308px, calc(100vw - 16px))',
              }}
              className="z-[9999] bg-white/92 dark:bg-slate-900/95 backdrop-blur-md rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] border border-sky-200/90 dark:border-slate-700 p-2 text-right overflow-y-auto ring-1 ring-sky-950/5 select-none"
            >
              {/* رأس القائمة وحالة الكشيدة */}
              <div className="flex items-center justify-between px-2 py-1.5 border-b border-sky-100 dark:border-slate-800 mb-1.5">
                <div className="flex items-center gap-1.5">
                  <Sparkles className="w-3.5 h-3.5 text-amber-500" />
                  <span className="text-[11.5px] font-black text-slate-800 dark:text-slate-100">
                    الكشيدة العربية (تطويل الحروف)
                  </span>
                </div>
                <span
                  className={`px-1.5 py-0.5 rounded text-[9.5px] font-bold ${
                    isKashidaActive
                      ? 'bg-amber-100 text-amber-800 dark:bg-amber-900/60 dark:text-amber-200'
                      : 'bg-slate-100 text-slate-500 dark:bg-slate-800 dark:text-slate-400'
                  }`}
                >
                  {isKashidaActive ? KASHIDA_SHORT_LABELS[activeKashida] : 'غير مفعّلة'}
                </span>
              </div>

              {activeGapInfo?.gapRatio !== undefined && (
                <div className="mb-1.5 px-2 py-1 rounded-lg bg-sky-50/90 dark:bg-slate-800/80 border border-sky-200/80 dark:border-slate-700 flex items-center justify-between text-[10px]">
                  <span className="text-slate-600 dark:text-slate-300 font-semibold">
                    فراغ السطر الأخير: <strong className="text-sky-800 dark:text-sky-300">{Math.round(activeGapInfo.gapRatio * 100)}%</strong>
                  </span>
                  <span className="px-1.5 py-0.5 rounded bg-white dark:bg-slate-900 border border-sky-200 dark:border-slate-600 font-bold text-slate-700 dark:text-slate-200">
                    {activeGapInfo.mode === 'reduced_gentle'
                      ? 'تقليص معتدل'
                      : activeGapInfo.mode === 'balanced_boost'
                      ? 'تمديد متوازن'
                      : 'تعبئة طبيعية'}
                  </span>
                </div>
              )}

              {/* زر التفعيل أو الإلغاء السريع بضغطة واحدة */}
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={(e) => handleToggleQuickKashida(e)}
                className={`w-full mb-2 px-3 py-2 rounded-lg text-xs font-black flex items-center justify-between transition cursor-pointer touch-manipulation ${
                  isKashidaActive
                    ? 'bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 dark:bg-rose-950/60 dark:hover:bg-rose-900/70 dark:text-rose-200 dark:border-rose-800'
                    : 'bg-amber-500 hover:bg-amber-400 text-slate-950 shadow-xs'
                }`}
              >
                <span className="flex items-center gap-1.5">
                  {isKashidaActive ? (
                    <>
                      <Eraser className="w-3.5 h-3.5" />
                      <span>إلغاء وتعديل الكشيدة (إيقاف)</span>
                    </>
                  ) : (
                    <>
                      <Sparkles className="w-3.5 h-3.5" />
                      <span>تفعيل الكشيدة الآن (تلقائي ذكي)</span>
                    </>
                  )}
                </span>
                <span className="text-sm font-serif leading-none opacity-85" style={{ letterSpacing: 0 }}>ـــ</span>
              </button>

              {/* مستويات التمديد (تلقائية / خفيفة / متوسطة / عريضة / إزالة نهائية) */}
              <div className="space-y-1">
                {KASHIDA_OPTIONS.map((opt) => {
                  const selected = activeKashida === opt.id;
                  const isRemove = opt.id === 'none';
                  return (
                    <button
                      key={opt.id}
                      type="button"
                      role="menuitemradio"
                      aria-checked={selected}
                      onMouseDown={(e) => e.preventDefault()}
                      onClick={(e) => handleSelectKashidaLevel(e, opt.id, false)}
                      className={`w-full text-right px-2.5 py-2 rounded-lg transition flex items-center justify-between gap-2 cursor-pointer touch-manipulation border ${
                        selected
                          ? isRemove
                            ? 'bg-slate-100 dark:bg-slate-800 text-slate-900 dark:text-white border-slate-300 dark:border-slate-600'
                            : 'bg-amber-50 dark:bg-amber-950/50 text-amber-950 dark:text-amber-100 border-amber-300 dark:border-amber-700'
                          : 'border-transparent hover:bg-slate-50 dark:hover:bg-slate-800/80 text-slate-800 dark:text-slate-200'
                      }`}
                    >
                      <div className="flex flex-col gap-0.5 min-w-0">
                        <div className="flex items-center gap-1.5">
                          <span className="text-xs font-bold">{opt.label}</span>
                          <span
                            className={`text-[9.5px] px-1.5 py-0.2 rounded font-bold ${
                              isRemove
                                ? 'bg-slate-200 text-slate-700 dark:bg-slate-700 dark:text-slate-300'
                                : 'bg-amber-100 text-amber-800 dark:bg-amber-900/70 dark:text-amber-200'
                            }`}
                          >
                            {opt.badge}
                          </span>
                        </div>
                        <span className="text-[10px] text-slate-500 dark:text-slate-400 truncate">
                          {opt.desc}
                        </span>
                      </div>

                      <div className="flex items-center gap-1.5 shrink-0">
                        <span
                          className="font-serif text-sm font-bold text-slate-700 dark:text-slate-200 bg-slate-100 dark:bg-slate-800 px-2 py-0.5 rounded border border-slate-200 dark:border-slate-700"
                          style={{ letterSpacing: 0 }}
                        >
                          {opt.preview}
                        </span>
                        {selected && <Check className="w-4 h-4 text-amber-600 dark:text-amber-400 shrink-0" />}
                      </div>
                    </button>
                  );
                })}
              </div>

              {/* خيار التفعيل مع الضبط الكلي للسطر (Justify) + ضبط عتبات الكشيدة التكيفية */}
              <div className="mt-2 pt-1.5 border-t border-slate-100 dark:border-slate-800 space-y-1.5">
                <button
                  type="button"
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={(e) =>
                    handleSelectKashidaLevel(
                      e,
                      activeKashida === 'none' ? 'auto' : activeKashida,
                      true
                    )
                  }
                  className="w-full px-2.5 py-1.5 rounded-lg bg-blue-50 hover:bg-blue-100 dark:bg-blue-950/50 dark:hover:bg-blue-900/60 text-blue-700 dark:text-blue-200 border border-blue-200 dark:border-blue-800 text-[11px] font-bold flex items-center justify-between transition cursor-pointer touch-manipulation"
                >
                  <span className="flex items-center gap-1.5">
                    <AlignJustify className="w-3.5 h-3.5" />
                    <span>تطبيق مع ضبط الحواف الكلي (Justify)</span>
                  </span>
                </button>

                <button
                  type="button"
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => setShowThresholdSettings((v) => !v)}
                  className="w-full px-2.5 py-1.5 rounded-lg bg-slate-50 hover:bg-slate-100 dark:bg-slate-800/80 dark:hover:bg-slate-800 text-slate-700 dark:text-slate-200 border border-slate-200 dark:border-slate-700 text-[11px] font-bold flex items-center justify-between transition cursor-pointer touch-manipulation"
                >
                  <span className="flex items-center gap-1.5">
                    <SlidersHorizontal className="w-3.5 h-3.5 text-sky-600" />
                    <span>
                      عتبات الكشيدة التكيفية ({Math.round(adaptiveConfig.largeGapThreshold * 100)}% /{' '}
                      {Math.round(adaptiveConfig.mediumGapThreshold * 100)}%)
                    </span>
                  </span>
                  <ChevronDown
                    className={`w-3.5 h-3.5 transition-transform ${showThresholdSettings ? 'rotate-180' : ''}`}
                  />
                </button>

                {showThresholdSettings && (
                  <div className="p-2 rounded-lg bg-slate-50/90 dark:bg-slate-800/70 border border-slate-200/80 dark:border-slate-700 space-y-2 text-[10.5px]">
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-bold text-slate-700 dark:text-slate-200">
                        فراغ كبير (تقليص): {Math.round(adaptiveConfig.largeGapThreshold * 100)}%
                      </span>
                      <input
                        type="range"
                        min={45}
                        max={92}
                        step={5}
                        value={Math.round(adaptiveConfig.largeGapThreshold * 100)}
                        onChange={(e) =>
                          handleUpdateAdaptiveConfig({ largeGapThreshold: Number(e.target.value) / 100 }, true)
                        }
                        className="w-24 accent-sky-600 cursor-pointer"
                      />
                    </div>

                    <div className="flex items-center justify-between gap-2">
                      <span className="font-bold text-slate-700 dark:text-slate-200">
                        فراغ متوسط (تمديد): {Math.round(adaptiveConfig.mediumGapThreshold * 100)}%
                      </span>
                      <input
                        type="range"
                        min={20}
                        max={85}
                        step={5}
                        value={Math.round(adaptiveConfig.mediumGapThreshold * 100)}
                        onChange={(e) =>
                          handleUpdateAdaptiveConfig({ mediumGapThreshold: Number(e.target.value) / 100 }, true)
                        }
                        className="w-24 accent-amber-600 cursor-pointer"
                      />
                    </div>

                    <label className="flex items-center justify-between gap-2 pt-1 border-t border-slate-200/70 dark:border-slate-700 cursor-pointer">
                      <span className="font-semibold text-slate-700 dark:text-slate-300">
                        عكس العتبات للاختبار
                      </span>
                      <input
                        type="checkbox"
                        checked={adaptiveConfig.invertThresholds}
                        onChange={(e) =>
                          handleUpdateAdaptiveConfig({ invertThresholds: e.target.checked }, true)
                        }
                        className="accent-amber-600 cursor-pointer"
                      />
                    </label>

                    <div className="flex items-center gap-1.5 pt-1">
                      <button
                        type="button"
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => handleUpdateAdaptiveConfig({}, true)}
                        className="flex-1 px-2 py-1 rounded bg-sky-600 hover:bg-sky-500 text-white font-bold text-[10px] cursor-pointer"
                      >
                        تطبيق وإعادة الحساب
                      </button>
                      <button
                        type="button"
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => handleUpdateAdaptiveConfig(DEFAULT_ADAPTIVE_KASHIDA_CONFIG, true)}
                        title="استعادة 70% / 50%"
                        className="px-2 py-1 rounded bg-white hover:bg-slate-100 dark:bg-slate-900 text-slate-700 dark:text-slate-200 border border-slate-300 dark:border-slate-600 font-bold text-[10px] flex items-center gap-1 cursor-pointer"
                      >
                        <RotateCcw className="w-3 h-3" />
                        <span>70/50</span>
                      </button>
                    </div>
                  </div>
                )}
              </div>
            </div>,
            document.body
          )}
      </div>
    </div>
  );
};
