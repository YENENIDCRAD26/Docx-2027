import React, { useState, useRef, useEffect } from 'react';
import { AlignRight, AlignCenter, AlignLeft, AlignJustify, Sparkles, ChevronDown } from 'lucide-react';
import { WordAlignmentType, KashidaLevel } from '../../utils/formattingUtils';

interface SmartAlignmentToolbarProps {
  activeAlign: WordAlignmentType;
  kashidaLevel: KashidaLevel;
  onButtonMouseDown: (e: React.MouseEvent) => void;
  onAlign: (align: WordAlignmentType) => void;
  onSelectKashida: (level: KashidaLevel) => void;
}

export const SmartAlignmentToolbar: React.FC<SmartAlignmentToolbarProps> = ({
  activeAlign,
  kashidaLevel,
  onButtonMouseDown,
  onAlign,
  onSelectKashida,
}) => {
  const [isKashidaMenuOpen, setIsKashidaMenuOpen] = useState(false);
  const menuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        setIsKashidaMenuOpen(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const kashidaLabels: Record<KashidaLevel, string> = {
    none: 'بدون كشيدة',
    auto: 'كشيدة تلقائية (ذكية)',
    low: 'كشيدة خفيفة',
    medium: 'كشيدة متوسطة',
    high: 'كشيدة عريضة',
  };

  return (
    <div className="flex items-center gap-1 bg-white px-2 py-1 rounded-lg border border-slate-200 shadow-2xs relative" dir="rtl">
      {/* محاذاة لليمين (Align Right) */}
      <button
        type="button"
        onMouseDown={onButtonMouseDown}
        onClick={() => onAlign('right')}
        className={`p-1.5 rounded text-xs font-bold transition flex items-center gap-1 cursor-pointer ${
          activeAlign === 'right'
            ? 'bg-blue-600 text-white shadow-2xs ring-1 ring-blue-500'
            : 'bg-slate-50 text-slate-700 hover:bg-slate-100 hover:text-slate-900 border border-slate-200'
        }`}
        title="محاذاة النص لليمين (Ctrl+R / افتراضي)"
      >
        <AlignRight className="w-4 h-4 shrink-0" />
        <span className="text-[11px] font-bold hidden sm:inline">يمين</span>
      </button>

      {/* توسيط (Center) */}
      <button
        type="button"
        onMouseDown={onButtonMouseDown}
        onClick={() => onAlign('center')}
        className={`p-1.5 rounded text-xs font-bold transition flex items-center gap-1 cursor-pointer ${
          activeAlign === 'center'
            ? 'bg-blue-600 text-white shadow-2xs ring-1 ring-blue-500'
            : 'bg-slate-50 text-slate-700 hover:bg-slate-100 hover:text-slate-900 border border-slate-200'
        }`}
        title="توسيط النص (Ctrl+E)"
      >
        <AlignCenter className="w-4 h-4 shrink-0" />
        <span className="text-[11px] font-bold hidden sm:inline">توسيط</span>
      </button>

      {/* محاذاة لليسار (Align Left) */}
      <button
        type="button"
        onMouseDown={onButtonMouseDown}
        onClick={() => onAlign('left')}
        className={`p-1.5 rounded text-xs font-bold transition flex items-center gap-1 cursor-pointer ${
          activeAlign === 'left'
            ? 'bg-blue-600 text-white shadow-2xs ring-1 ring-blue-500'
            : 'bg-slate-50 text-slate-700 hover:bg-slate-100 hover:text-slate-900 border border-slate-200'
        }`}
        title="محاذاة النص لليسار (Ctrl+L)"
      >
        <AlignLeft className="w-4 h-4 shrink-0" />
        <span className="text-[11px] font-bold hidden sm:inline">يسار</span>
      </button>

      {/* ضبط (Justify) */}
      <button
        type="button"
        onMouseDown={onButtonMouseDown}
        onClick={() => onAlign('justify')}
        className={`p-1.5 rounded text-xs font-bold transition flex items-center gap-1 cursor-pointer ${
          activeAlign === 'justify'
            ? 'bg-blue-600 text-white shadow-2xs ring-1 ring-blue-500'
            : 'bg-slate-50 text-slate-700 hover:bg-slate-100 hover:text-slate-900 border border-slate-200'
        }`}
        title="ضبط متساوي الحواف (Ctrl+J)"
      >
        <AlignJustify className="w-4 h-4 shrink-0" />
        <span className="text-[11px] font-bold hidden sm:inline">ضبط</span>
      </button>

      <div className="w-px h-4 bg-slate-300 mx-0.5" />

      {/* الكشيدة العربية (Arabic Kashida Dropdown) */}
      <div className="relative" ref={menuRef}>
        <button
          type="button"
          onMouseDown={onButtonMouseDown}
          onClick={() => setIsKashidaMenuOpen(!isKashidaMenuOpen)}
          className={`px-2 py-1.5 rounded text-xs font-bold transition flex items-center gap-1.5 cursor-pointer ${
            kashidaLevel !== 'none'
              ? 'bg-amber-600 text-white shadow-2xs ring-1 ring-amber-500'
              : 'bg-amber-50 text-amber-900 hover:bg-amber-100 border border-amber-300'
          }`}
          title="مستويات الكشيدة العربية (Tatweel Justification)"
        >
          <Sparkles className="w-3.5 h-3.5 text-amber-600 shrink-0" />
          <span className="text-[11px] font-black">{kashidaLabels[kashidaLevel]}</span>
          <ChevronDown className="w-3 h-3 opacity-70" />
        </button>

        {isKashidaMenuOpen && (
          <div className="absolute top-full right-0 mt-1 w-44 bg-white rounded-lg shadow-xl border border-slate-200 py-1 z-50 text-right">
            {(['none', 'auto', 'low', 'medium', 'high'] as KashidaLevel[]).map((lvl) => (
              <button
                key={lvl}
                type="button"
                onMouseDown={onButtonMouseDown}
                onClick={() => {
                  onSelectKashida(lvl);
                  setIsKashidaMenuOpen(false);
                }}
                className={`w-full px-3 py-1.5 text-xs text-right font-bold transition flex items-center justify-between cursor-pointer ${
                  kashidaLevel === lvl
                    ? 'bg-amber-50 text-amber-800 font-black'
                    : 'text-slate-700 hover:bg-slate-100'
                }`}
              >
                <span>{kashidaLabels[lvl]}</span>
                {kashidaLevel === lvl && <span className="text-amber-600">✓</span>}
              </button>
            ))}
          </div>
        )}
      </div>
    </div>
  );
};
