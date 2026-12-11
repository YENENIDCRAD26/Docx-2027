import React, { useState, useEffect } from 'react';
import { Check, Plus, Minus, Maximize2, Minimize2 } from 'lucide-react';

export interface CustomMarginsValues {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

interface MarginsDropdownProps {
  onSelectMargin: (marginValue: string, id: string, customMargins?: CustomMarginsValues) => void;
  activeMargin?: string;
  initialCustomMargins?: CustomMarginsValues;
}

export const MarginsDropdownMenu: React.FC<MarginsDropdownProps> = ({ 
  onSelectMargin, 
  activeMargin = 'minimum',
  initialCustomMargins = { top: 0.5, bottom: 0.5, right: 0.5, left: 0.5 }
}) => {
  const [currentPreset, setCurrentPreset] = useState<string>(activeMargin || 'minimum');

  const [topVal, setTopVal] = useState<number>(initialCustomMargins?.top !== undefined ? Number(initialCustomMargins.top) : 0.5);
  const [bottomVal, setBottomVal] = useState<number>(initialCustomMargins?.bottom !== undefined ? Number(initialCustomMargins.bottom) : 0.5);
  const [rightVal, setRightVal] = useState<number>(initialCustomMargins?.right !== undefined ? Number(initialCustomMargins.right) : 0.5);
  const [leftVal, setLeftVal] = useState<number>(initialCustomMargins?.left !== undefined ? Number(initialCustomMargins.left) : 0.5);

  useEffect(() => {
    if (activeMargin) {
      setCurrentPreset(activeMargin);
    }
  }, [activeMargin]);

  useEffect(() => {
    if (initialCustomMargins) {
      setTopVal(initialCustomMargins.top !== undefined ? Number(initialCustomMargins.top) : 0.5);
      setBottomVal(initialCustomMargins.bottom !== undefined ? Number(initialCustomMargins.bottom) : 0.5);
      setRightVal(initialCustomMargins.right !== undefined ? Number(initialCustomMargins.right) : 0.5);
      setLeftVal(initialCustomMargins.left !== undefined ? Number(initialCustomMargins.left) : 0.5);
    }
  }, [initialCustomMargins]);

  const marginPresets = [
    { id: 'minimum', label: 'قياسي (0.5 سم) - الافتراضي', desc: '0.5 سم من كل الجهات - A4 متكامل', values: { top: 0.5, bottom: 0.5, left: 0.5, right: 0.5 }, padding: '0.5cm' },
    { id: 'narrow', label: 'ضيق (Narrow)', desc: '1.27 سم من كل الجهات', values: { top: 1.27, bottom: 1.27, left: 1.27, right: 1.27 }, padding: '1.27cm' },
    { id: 'moderate', label: 'متوسط (Moderate)', desc: 'علوي 2.5 سم | جانبي 1.9 سم', values: { top: 2.5, bottom: 2.5, left: 1.9, right: 1.9 }, padding: '2.5cm 1.9cm' },
    { id: 'normal', label: 'كلاسيكي (2.5 سم)', desc: '2.5 سم من كل الجهات', values: { top: 2.5, bottom: 2.5, left: 2.5, right: 2.5 }, padding: '2.5cm' },
    { id: 'wide', label: 'عريض (Wide)', desc: 'علوي 2.5 سم | جانبي 3.81 سم', values: { top: 2.5, bottom: 2.5, left: 3.81, right: 3.81 }, padding: '2.5cm 3.81cm' },
    { id: 'fine_02', label: 'أدق (0.2 سم)', desc: '0.2 سم لأقصى مساحة كتابة', values: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 }, padding: '0.2cm' },
    { id: 'fine_00', label: 'بدون هوامش (0.0 سم)', desc: 'بدون فراغات حواف', values: { top: 0.0, bottom: 0.0, left: 0.0, right: 0.0 }, padding: '0.0cm' },
  ];

  const handleApplyPreset = (preset: typeof marginPresets[0]) => {
    setCurrentPreset(preset.id);
    setTopVal(preset.values.top);
    setBottomVal(preset.values.bottom);
    setLeftVal(preset.values.left);
    setRightVal(preset.values.right);
    onSelectMargin(preset.padding, preset.id, preset.values);
  };

  const handleSetAllMargins = (val: number) => {
    const rounded = Math.round(val * 10) / 10;
    setTopVal(rounded);
    setBottomVal(rounded);
    setLeftVal(rounded);
    setRightVal(rounded);
    const customObj = { top: rounded, bottom: rounded, left: rounded, right: rounded };
    setCurrentPreset('custom');
    onSelectMargin(`${rounded}cm`, 'custom', customObj);
  };

  const handleApplyCustom = () => {
    const customObj = {
      top: Math.max(0, Math.round(topVal * 100) / 100),
      bottom: Math.max(0, Math.round(bottomVal * 100) / 100),
      right: Math.max(0, Math.round(rightVal * 100) / 100),
      left: Math.max(0, Math.round(leftVal * 100) / 100),
    };
    setCurrentPreset('custom');
    onSelectMargin(
      `${customObj.top}cm ${customObj.right}cm ${customObj.bottom}cm ${customObj.left}cm`,
      'custom',
      customObj
    );
  };

  const adjustVal = (setter: React.Dispatch<React.SetStateAction<number>>, delta: number) => {
    setter(prev => Math.max(0, Math.round((prev + delta) * 10) / 10));
  };

  return (
    <div className="margins-dropdown-menu bg-white/92 backdrop-blur-md border border-sky-200/90 ring-1 ring-sky-950/5 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] p-3 w-80 text-right select-none max-h-[85vh] overflow-y-auto" dir="rtl">
      {/* Header */}
      <div className="flex items-center justify-between pb-2 mb-2 border-b border-sky-100">
        <span className="font-bold text-xs text-slate-800">
          مقاسات وهوامش المستند
        </span>
        <span className="text-[10px] text-sky-800 bg-sky-100/80 border border-sky-200/80 px-2 py-0.5 rounded-full font-bold">
          بالسنتيمتر (cm)
        </span>
      </div>

      {/* 1. Quick Equal Margin Presets Bar */}
      <div className="mb-3">
        <div className="text-[10px] font-bold text-slate-500 mb-1">
          تبديل سريع متساوي لكافة الجهات:
        </div>
        <div className="flex items-center gap-1 flex-wrap">
          {[0, 0.2, 0.4, 0.5, 1.0, 1.5, 2.5].map((v) => (
            <button
              key={v}
              type="button"
              onClick={() => handleSetAllMargins(v)}
              className={`px-2 py-1 rounded-lg text-[10px] font-mono transition active:scale-95 cursor-pointer border ${
                topVal === v && bottomVal === v && leftVal === v && rightVal === v
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold shadow-2xs'
                  : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
              }`}
            >
              {v} سم
            </button>
          ))}
        </div>
      </div>

      {/* 2. Standard Word Presets */}
      <div className="text-[10px] font-bold text-slate-500 mb-1.5">
        النماذج القياسية الجاهزة:
      </div>
      <div className="space-y-1 mb-3">
        {marginPresets.map((preset) => {
          const isSelected = currentPreset === preset.id;
          return (
            <div
              key={preset.id}
              onClick={() => handleApplyPreset(preset)}
              className={`flex items-center justify-between p-2 rounded-lg cursor-pointer transition text-xs border ${
                isSelected
                  ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold shadow-2xs'
                  : 'bg-[#eef3f9]/80 border-slate-200/80 text-slate-800 hover:bg-sky-50'
              }`}
            >
              <div>
                <div className="font-bold text-[11px] flex items-center gap-1.5">
                  <span>{preset.label}</span>
                </div>
                <div className={`text-[9px] ${isSelected ? 'text-amber-800' : 'text-slate-500'}`}>
                  {preset.desc}
                </div>
              </div>
              {isSelected && <Check className="w-4 h-4 text-amber-700 shrink-0" />}
            </div>
          );
        })}
      </div>

      {/* 3. Custom Margins Input Section with Visual Feedback */}
      <div className="pt-2 border-t border-sky-100">
        <div className="flex items-center justify-between mb-2">
          <span className="text-[11px] font-bold text-slate-700 dark:text-slate-200">
            تخصيص الهوامش يدوياً:
          </span>
          <span className="text-[9px] font-mono text-slate-400">
            أعلى | أسفل | يمين | يسار
          </span>
        </div>

        <div className="grid grid-cols-2 gap-2 text-xs mb-3">
          {/* Top */}
          <div className="bg-slate-50 dark:bg-slate-800/60 p-1.5 rounded-lg border border-slate-200 dark:border-slate-700">
            <div className="flex items-center justify-between mb-1">
              <span className="text-slate-600 dark:text-slate-300 text-[10px] font-bold">أعلى:</span>
              <span className="font-mono text-blue-600 dark:text-blue-400 text-[10px] font-bold">{topVal} سم</span>
            </div>
            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={() => adjustVal(setTopVal, -0.1)}
                className="w-6 h-6 flex items-center justify-center bg-white dark:bg-slate-700 border border-slate-300 rounded hover:bg-slate-100 cursor-pointer text-slate-700"
              >
                <Minus className="w-3 h-3" />
              </button>
              <input
                type="number"
                step="0.1"
                min="0"
                max="10"
                value={topVal}
                onChange={(e) => setTopVal(Math.max(0, parseFloat(e.target.value) || 0))}
                className="flex-1 text-center bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-600 rounded py-0.5 text-xs font-mono font-bold"
              />
              <button
                type="button"
                onClick={() => adjustVal(setTopVal, 0.1)}
                className="w-6 h-6 flex items-center justify-center bg-white dark:bg-slate-700 border border-slate-300 rounded hover:bg-slate-100 cursor-pointer text-slate-700"
              >
                <Plus className="w-3 h-3" />
              </button>
            </div>
          </div>

          {/* Bottom */}
          <div className="bg-slate-50 dark:bg-slate-800/60 p-1.5 rounded-lg border border-slate-200 dark:border-slate-700">
            <div className="flex items-center justify-between mb-1">
              <span className="text-slate-600 dark:text-slate-300 text-[10px] font-bold">أسفل:</span>
              <span className="font-mono text-blue-600 dark:text-blue-400 text-[10px] font-bold">{bottomVal} سم</span>
            </div>
            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={() => adjustVal(setBottomVal, -0.1)}
                className="w-6 h-6 flex items-center justify-center bg-white dark:bg-slate-700 border border-slate-300 rounded hover:bg-slate-100 cursor-pointer text-slate-700"
              >
                <Minus className="w-3 h-3" />
              </button>
              <input
                type="number"
                step="0.1"
                min="0"
                max="10"
                value={bottomVal}
                onChange={(e) => setBottomVal(Math.max(0, parseFloat(e.target.value) || 0))}
                className="flex-1 text-center bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-600 rounded py-0.5 text-xs font-mono font-bold"
              />
              <button
                type="button"
                onClick={() => adjustVal(setBottomVal, 0.1)}
                className="w-6 h-6 flex items-center justify-center bg-white dark:bg-slate-700 border border-slate-300 rounded hover:bg-slate-100 cursor-pointer text-slate-700"
              >
                <Plus className="w-3 h-3" />
              </button>
            </div>
          </div>

          {/* Right */}
          <div className="bg-slate-50 dark:bg-slate-800/60 p-1.5 rounded-lg border border-slate-200 dark:border-slate-700">
            <div className="flex items-center justify-between mb-1">
              <span className="text-slate-600 dark:text-slate-300 text-[10px] font-bold">يمين:</span>
              <span className="font-mono text-blue-600 dark:text-blue-400 text-[10px] font-bold">{rightVal} سم</span>
            </div>
            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={() => adjustVal(setRightVal, -0.1)}
                className="w-6 h-6 flex items-center justify-center bg-white dark:bg-slate-700 border border-slate-300 rounded hover:bg-slate-100 cursor-pointer text-slate-700"
              >
                <Minus className="w-3 h-3" />
              </button>
              <input
                type="number"
                step="0.1"
                min="0"
                max="10"
                value={rightVal}
                onChange={(e) => setRightVal(Math.max(0, parseFloat(e.target.value) || 0))}
                className="flex-1 text-center bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-600 rounded py-0.5 text-xs font-mono font-bold"
              />
              <button
                type="button"
                onClick={() => adjustVal(setRightVal, 0.1)}
                className="w-6 h-6 flex items-center justify-center bg-white dark:bg-slate-700 border border-slate-300 rounded hover:bg-slate-100 cursor-pointer text-slate-700"
              >
                <Plus className="w-3 h-3" />
              </button>
            </div>
          </div>

          {/* Left */}
          <div className="bg-slate-50 dark:bg-slate-800/60 p-1.5 rounded-lg border border-slate-200 dark:border-slate-700">
            <div className="flex items-center justify-between mb-1">
              <span className="text-slate-600 dark:text-slate-300 text-[10px] font-bold">يسار:</span>
              <span className="font-mono text-blue-600 dark:text-blue-400 text-[10px] font-bold">{leftVal} سم</span>
            </div>
            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={() => adjustVal(setLeftVal, -0.1)}
                className="w-6 h-6 flex items-center justify-center bg-white dark:bg-slate-700 border border-slate-300 rounded hover:bg-slate-100 cursor-pointer text-slate-700"
              >
                <Minus className="w-3 h-3" />
              </button>
              <input
                type="number"
                step="0.1"
                min="0"
                max="10"
                value={leftVal}
                onChange={(e) => setLeftVal(Math.max(0, parseFloat(e.target.value) || 0))}
                className="flex-1 text-center bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-600 rounded py-0.5 text-xs font-mono font-bold"
              />
              <button
                type="button"
                onClick={() => adjustVal(setLeftVal, 0.1)}
                className="w-6 h-6 flex items-center justify-center bg-white dark:bg-slate-700 border border-slate-300 rounded hover:bg-slate-100 cursor-pointer text-slate-700"
              >
                <Plus className="w-3 h-3" />
              </button>
            </div>
          </div>
        </div>

        <button
          type="button"
          onClick={handleApplyCustom}
          className="w-full bg-sky-700 hover:bg-sky-800 text-white font-bold py-2 px-3 rounded-lg text-xs transition cursor-pointer shadow-sm active:scale-98 flex items-center justify-center gap-1.5"
        >
          <span>تطبيق وتثبيت الهوامش المخصصة</span>
        </button>
      </div>
    </div>
  );
};
