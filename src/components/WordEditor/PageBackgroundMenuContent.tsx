import React from 'react';
import { Image as ImageIcon, Layers, Palette, RotateCcw, Sparkles } from 'lucide-react';
import { PageBackgroundConfig, WordDocumentState } from '../../types';
import {
  computeSmartTextColor,
  OFFICE_STANDARD_COLORS,
  OFFICE_THEME_COLOR_MATRIX,
} from '../../utils/pageBackgroundConfig';

interface PageBackgroundMenuContentProps {
  docState?: WordDocumentState;
  onUpdateDoc: (partial: Partial<WordDocumentState>) => void;
  onOpenFillEffects: (tab: 'gradient' | 'pattern' | 'picture') => void;
  onClose: () => void;
}

export const PageBackgroundMenuContent: React.FC<PageBackgroundMenuContentProps> = ({
  docState,
  onUpdateDoc,
  onOpenFillEffects,
  onClose,
}) => {
  const currentBgColor = (docState?.pageBgColor || '#ffffff').toLowerCase();
  const activeMode = docState?.pageBackground?.mode || 'solid';

  const applySolidColor = (hex: string, mode: PageBackgroundConfig['mode'] = 'solid') => {
    const nextTextColor = computeSmartTextColor(hex, docState?.textColor);
    onUpdateDoc({
      pageBgColor: hex,
      pageBackground: {
        mode,
        color: hex,
        opacity: 100,
      },
      ...(nextTextColor ? { textColor: nextTextColor } : {}),
    });
  };

  return (
    <div className="space-y-2.5 text-right select-none" dir="rtl">
      {/* Header + No Color */}
      <div className="flex items-center justify-between border-b border-sky-100 pb-1.5">
        <span className="text-[11px] font-bold text-slate-800">لون خلفية الصفحة وتأثيرات التعبئة</span>
        <button
          type="button"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            applySolidColor('#ffffff', 'none');
            onClose();
          }}
          className="inline-flex items-center gap-1 px-2 py-0.5 rounded border border-slate-300 bg-slate-50 hover:bg-rose-50 hover:border-rose-300 text-[10px] font-bold text-slate-700 hover:text-rose-700 cursor-pointer transition"
          title="إلغاء التعبئة والعودة للون الأبيض"
        >
          <RotateCcw className="w-3 h-3" />
          <span>بلا لون</span>
        </button>
      </div>

      {/* ألوان النسق (Theme Colors 10x6) */}
      <div>
        <div className="text-[10px] font-bold text-slate-600 mb-1">ألوان النسق:</div>
        <div className="space-y-0.5 bg-slate-50/70 p-1.5 rounded-lg border border-slate-200/80">
          {OFFICE_THEME_COLOR_MATRIX.map((row, rIdx) => (
            <div key={`theme-row-${rIdx}`} className="grid grid-cols-10 gap-1">
              {row.map((hex, cIdx) => {
                const isSelected =
                  (activeMode === 'solid' || activeMode === 'none') &&
                  currentBgColor === hex.toLowerCase();
                return (
                  <button
                    key={`${rIdx}-${cIdx}-${hex}`}
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      applySolidColor(hex, hex.toLowerCase() === '#ffffff' ? 'none' : 'solid');
                      onClose();
                    }}
                    title={hex}
                    className={`w-full aspect-square rounded-[2px] border cursor-pointer transition hover:scale-110 ${
                      isSelected
                        ? 'ring-2 ring-amber-500 border-white scale-110 z-10'
                        : 'border-slate-300/90'
                    }`}
                    style={{ backgroundColor: hex }}
                  />
                );
              })}
            </div>
          ))}
        </div>
      </div>

      {/* ألوان قياسية (Standard Colors) */}
      <div>
        <div className="text-[10px] font-bold text-slate-600 mb-1">ألوان قياسية:</div>
        <div className="grid grid-cols-10 gap-1 px-1.5">
          {OFFICE_STANDARD_COLORS.map((item) => {
            const isSelected =
              activeMode === 'solid' && currentBgColor === item.color.toLowerCase();
            return (
              <button
                key={item.color}
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => {
                  applySolidColor(item.color, 'solid');
                  onClose();
                }}
                title={item.label}
                className={`w-full aspect-square rounded-[2px] border cursor-pointer transition hover:scale-110 ${
                  isSelected
                    ? 'ring-2 ring-amber-500 border-white scale-110 z-10'
                    : 'border-slate-300'
                }`}
                style={{ backgroundColor: item.color }}
              />
            );
          })}
        </div>
      </div>

      {/* ألوان إضافية مخصصة */}
      <label className="flex items-center justify-between px-2 py-1.5 rounded-lg bg-slate-50 hover:bg-sky-50 border border-slate-200 cursor-pointer transition">
        <div className="flex items-center gap-1.5 text-[11px] font-bold text-slate-700">
          <Palette className="w-3.5 h-3.5 text-sky-700" />
          <span>ألوان إضافية مخصصة...</span>
        </div>
        <div className="flex items-center gap-1.5">
          <span className="font-mono text-[10px] text-slate-500">{docState?.pageBgColor || '#ffffff'}</span>
          <input
            type="color"
            value={docState?.pageBgColor || '#ffffff'}
            onChange={(e) => applySolidColor(e.target.value, 'solid')}
            className="w-6 h-5 p-0 border border-slate-300 rounded cursor-pointer bg-transparent"
          />
        </div>
      </label>

      {/* تأثيرات تعبئة إضافية (Gradients / Patterns / Picture Background) */}
      <div className="pt-1.5 border-t border-sky-100">
        <div className="flex items-center gap-1 text-[10px] font-bold text-slate-700 mb-1.5">
          <Sparkles className="w-3 h-3 text-amber-600" />
          <span>تأثيرات تعبئة إضافية (Fill Effects):</span>
        </div>
        <div className="grid grid-cols-3 gap-1.5">
          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => {
              onClose();
              onOpenFillEffects('gradient');
            }}
            className={`p-1.5 rounded-lg border flex flex-col items-center gap-1 cursor-pointer transition ${
              activeMode === 'gradient'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
                : 'bg-[#eef3f9] border-slate-300/80 hover:bg-sky-50 text-slate-700 font-semibold'
            }`}
          >
            <span
              className="w-7 h-7 rounded border border-slate-300 shadow-2xs"
              style={{ background: 'linear-gradient(135deg, #fffbeb 0%, #d97706 100%)' }}
            />
            <span className="text-[10px] leading-tight text-center">تدرجات لونية</span>
          </button>

          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => {
              onClose();
              onOpenFillEffects('pattern');
            }}
            className={`p-1.5 rounded-lg border flex flex-col items-center gap-1 cursor-pointer transition ${
              activeMode === 'pattern'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
                : 'bg-[#eef3f9] border-slate-300/80 hover:bg-sky-50 text-slate-700 font-semibold'
            }`}
          >
            <span className="w-7 h-7 rounded border border-slate-300 bg-white flex items-center justify-center shadow-2xs">
              <Layers className="w-4 h-4 text-sky-700" />
            </span>
            <span className="text-[10px] leading-tight text-center">نقش وزخرفة</span>
          </button>

          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => {
              onClose();
              onOpenFillEffects('picture');
            }}
            className={`p-1.5 rounded-lg border flex flex-col items-center gap-1 cursor-pointer transition ${
              activeMode === 'picture'
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold'
                : 'bg-[#eef3f9] border-slate-300/80 hover:bg-sky-50 text-slate-700 font-semibold'
            }`}
          >
            <span className="w-7 h-7 rounded border border-slate-300 bg-sky-50 flex items-center justify-center shadow-2xs">
              <ImageIcon className="w-4 h-4 text-sky-700" />
            </span>
            <span className="text-[10px] leading-tight text-center">إدراج صورة</span>
          </button>
        </div>
      </div>
    </div>
  );
};
