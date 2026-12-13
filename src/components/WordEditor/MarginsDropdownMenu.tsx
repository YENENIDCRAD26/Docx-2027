import React, { useState, useEffect, useRef } from 'react';
import { Check, Plus, Minus } from 'lucide-react';

export interface CustomMarginsValues {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

interface MarginsDropdownProps {
  onSelectMargin: (marginValue: string, id: string, customMargins?: CustomMarginsValues, keepOpen?: boolean) => void;
  activeMargin?: string;
  initialCustomMargins?: CustomMarginsValues;
}

const roundMarginCm = (n: number): number => Math.max(0, Math.min(10, Math.round(n * 100) / 100));

export const MarginsDropdownMenu: React.FC<MarginsDropdownProps> = ({ 
  onSelectMargin, 
  activeMargin = 'minimum',
  initialCustomMargins = { top: 0.5, bottom: 0.5, right: 0.5, left: 0.5 }
}) => {
  const [currentPreset, setCurrentPreset] = useState<string>(activeMargin || 'minimum');

  const initTop = initialCustomMargins?.top !== undefined ? Number(initialCustomMargins.top) : 0.5;
  const initBottom = initialCustomMargins?.bottom !== undefined ? Number(initialCustomMargins.bottom) : 0.5;
  const initRight = initialCustomMargins?.right !== undefined ? Number(initialCustomMargins.right) : 0.5;
  const initLeft = initialCustomMargins?.left !== undefined ? Number(initialCustomMargins.left) : 0.5;

  const [topVal, setTopVal] = useState<number>(Number.isFinite(initTop) ? initTop : 0.5);
  const [bottomVal, setBottomVal] = useState<number>(Number.isFinite(initBottom) ? initBottom : 0.5);
  const [rightVal, setRightVal] = useState<number>(Number.isFinite(initRight) ? initRight : 0.5);
  const [leftVal, setLeftVal] = useState<number>(Number.isFinite(initLeft) ? initLeft : 0.5);

  const [drafts, setDrafts] = useState<Record<'top' | 'bottom' | 'right' | 'left', string>>({
    top: String(Number.isFinite(initTop) ? initTop : 0.5),
    bottom: String(Number.isFinite(initBottom) ? initBottom : 0.5),
    right: String(Number.isFinite(initRight) ? initRight : 0.5),
    left: String(Number.isFinite(initLeft) ? initLeft : 0.5),
  });

  const isEditingInputRef = useRef<Record<'top' | 'bottom' | 'right' | 'left', boolean>>({
    top: false,
    bottom: false,
    right: false,
    left: false,
  });

  useEffect(() => {
    if (activeMargin) {
      setCurrentPreset(activeMargin);
    }
  }, [activeMargin]);

  useEffect(() => {
    if (initialCustomMargins) {
      const t = initialCustomMargins.top !== undefined && Number.isFinite(Number(initialCustomMargins.top)) ? Number(initialCustomMargins.top) : 0.5;
      const b = initialCustomMargins.bottom !== undefined && Number.isFinite(Number(initialCustomMargins.bottom)) ? Number(initialCustomMargins.bottom) : 0.5;
      const r = initialCustomMargins.right !== undefined && Number.isFinite(Number(initialCustomMargins.right)) ? Number(initialCustomMargins.right) : 0.5;
      const l = initialCustomMargins.left !== undefined && Number.isFinite(Number(initialCustomMargins.left)) ? Number(initialCustomMargins.left) : 0.5;
      setTopVal(t);
      setBottomVal(b);
      setRightVal(r);
      setLeftVal(l);
      setDrafts((prev) => ({
        top: isEditingInputRef.current.top ? prev.top : String(t),
        bottom: isEditingInputRef.current.bottom ? prev.bottom : String(b),
        right: isEditingInputRef.current.right ? prev.right : String(r),
        left: isEditingInputRef.current.left ? prev.left : String(l),
      }));
    }
  }, [initialCustomMargins?.top, initialCustomMargins?.bottom, initialCustomMargins?.right, initialCustomMargins?.left]);

  const marginPresets = [
    { id: 'minimum', label: 'قياسي (0.5 سم) - الافتراضي', desc: '0.5 سم من كل الجهات - A4 متكامل', values: { top: 0.5, bottom: 0.5, left: 0.5, right: 0.5 }, padding: '0.5cm' },
    { id: 'narrow', label: 'ضيق (Narrow)', desc: '1.27 سم من كل الجهات', values: { top: 1.27, bottom: 1.27, left: 1.27, right: 1.27 }, padding: '1.27cm' },
    { id: 'moderate', label: 'متوسط (Moderate)', desc: 'علوي 2.54 سم | جانبي 1.9 سم', values: { top: 2.54, bottom: 2.54, left: 1.9, right: 1.9 }, padding: '2.54cm 1.9cm' },
    { id: 'normal', label: 'كلاسيكي (2.54 سم)', desc: '2.54 سم من كل الجهات', values: { top: 2.54, bottom: 2.54, left: 2.54, right: 2.54 }, padding: '2.54cm' },
    { id: 'wide', label: 'عريض (Wide)', desc: 'علوي 2.54 سم | جانبي 3.81 سم', values: { top: 2.54, bottom: 2.54, left: 3.81, right: 3.81 }, padding: '2.54cm 3.81cm' },
    { id: 'fine_02', label: 'أدق (0.2 سم)', desc: '0.2 سم لأقصى مساحة كتابة', values: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 }, padding: '0.2cm' },
    { id: 'fine_00', label: 'بدون هوامش (0.0 سم)', desc: 'بدون فراغات حواف', values: { top: 0.0, bottom: 0.0, left: 0.0, right: 0.0 }, padding: '0.0cm' },
  ];

  const syncLiveCustom = (next: CustomMarginsValues, keepOpen = true) => {
    setCurrentPreset('custom');
    onSelectMargin(
      `${next.top}cm ${next.right}cm ${next.bottom}cm ${next.left}cm`,
      'custom',
      next,
      keepOpen
    );
  };

  const handleApplyPreset = (preset: typeof marginPresets[0]) => {
    setCurrentPreset(preset.id);
    setTopVal(preset.values.top);
    setBottomVal(preset.values.bottom);
    setLeftVal(preset.values.left);
    setRightVal(preset.values.right);
    setDrafts({
      top: String(preset.values.top),
      bottom: String(preset.values.bottom),
      right: String(preset.values.right),
      left: String(preset.values.left),
    });
    onSelectMargin(preset.padding, preset.id, preset.values, false);
  };

  const handleSetAllMargins = (val: number) => {
    const rounded = roundMarginCm(val);
    setTopVal(rounded);
    setBottomVal(rounded);
    setLeftVal(rounded);
    setRightVal(rounded);
    setDrafts({
      top: String(rounded),
      bottom: String(rounded),
      right: String(rounded),
      left: String(rounded),
    });
    const customObj = { top: rounded, bottom: rounded, left: rounded, right: rounded };
    syncLiveCustom(customObj, true);
  };

  const handleApplyCustom = () => {
    const customObj = {
      top: roundMarginCm(topVal),
      bottom: roundMarginCm(bottomVal),
      right: roundMarginCm(rightVal),
      left: roundMarginCm(leftVal),
    };
    setTopVal(customObj.top);
    setBottomVal(customObj.bottom);
    setRightVal(customObj.right);
    setLeftVal(customObj.left);
    setDrafts({
      top: String(customObj.top),
      bottom: String(customObj.bottom),
      right: String(customObj.right),
      left: String(customObj.left),
    });
    syncLiveCustom(customObj, false);
  };

  const updateSingleEdge = (edge: 'top' | 'bottom' | 'right' | 'left', nextVal: number, keepOpen = true) => {
    const rounded = roundMarginCm(nextVal);
    const nextObj: CustomMarginsValues = {
      top: edge === 'top' ? rounded : topVal,
      bottom: edge === 'bottom' ? rounded : bottomVal,
      right: edge === 'right' ? rounded : rightVal,
      left: edge === 'left' ? rounded : leftVal,
    };
    if (edge === 'top') setTopVal(rounded);
    if (edge === 'bottom') setBottomVal(rounded);
    if (edge === 'right') setRightVal(rounded);
    if (edge === 'left') setLeftVal(rounded);
    setDrafts((prev) => ({ ...prev, [edge]: String(rounded) }));
    syncLiveCustom(nextObj, keepOpen);
  };

  const handleInputChange = (edge: 'top' | 'bottom' | 'right' | 'left', raw: string) => {
    setDrafts((prev) => ({ ...prev, [edge]: raw }));
    if (raw.trim() === '' || raw.endsWith('.') || raw.endsWith('٫')) return;
    const parsed = parseFloat(raw.replace('٫', '.'));
    if (Number.isFinite(parsed) && parsed >= 0) {
      const clamped = roundMarginCm(parsed);
      const nextObj: CustomMarginsValues = {
        top: edge === 'top' ? clamped : topVal,
        bottom: edge === 'bottom' ? clamped : bottomVal,
        right: edge === 'right' ? clamped : rightVal,
        left: edge === 'left' ? clamped : leftVal,
      };
      if (edge === 'top') setTopVal(clamped);
      if (edge === 'bottom') setBottomVal(clamped);
      if (edge === 'right') setRightVal(clamped);
      if (edge === 'left') setLeftVal(clamped);
      syncLiveCustom(nextObj, true);
    }
  };

  const handleInputBlur = (edge: 'top' | 'bottom' | 'right' | 'left') => {
    isEditingInputRef.current[edge] = false;
    const raw = drafts[edge].replace('٫', '.').trim();
    const parsed = parseFloat(raw);
    const current = edge === 'top' ? topVal : edge === 'bottom' ? bottomVal : edge === 'right' ? rightVal : leftVal;
    const resolved = Number.isFinite(parsed) && parsed >= 0 ? roundMarginCm(parsed) : current;
    updateSingleEdge(edge, resolved, true);
  };

  const edgeConfigs: Array<{ key: 'top' | 'bottom' | 'right' | 'left'; label: string; value: number }> = [
    { key: 'top', label: 'أعلى:', value: topVal },
    { key: 'bottom', label: 'أسفل:', value: bottomVal },
    { key: 'right', label: 'يمين:', value: rightVal },
    { key: 'left', label: 'يسار:', value: leftVal },
  ];

  return (
    <div className="margins-dropdown-menu bg-white/95 backdrop-blur-md border border-sky-200/90 ring-1 ring-sky-950/5 rounded-xl shadow-[0_12px_32px_-6px_rgba(15,23,42,0.18),0_4px_12px_-2px_rgba(2,132,199,0.12)] p-3 w-80 text-right select-none max-h-[85vh] overflow-y-auto" dir="rtl">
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
                Math.abs(topVal - v) < 0.01 &&
                Math.abs(bottomVal - v) < 0.01 &&
                Math.abs(leftVal - v) < 0.01 &&
                Math.abs(rightVal - v) < 0.01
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

      {/* 3. Custom Margins Input Section with Immediate Live Application */}
      <div className="pt-2 border-t border-sky-100">
        <div className="flex items-center justify-between mb-2">
          <span className="text-[11px] font-bold text-slate-700">
            تخصيص الهوامش يدوياً (معاينة فورية):
          </span>
          <span className="text-[9px] font-mono text-slate-400">
            أعلى | أسفل | يمين | يسار
          </span>
        </div>

        <div className="grid grid-cols-2 gap-2 text-xs mb-3">
          {edgeConfigs.map((cfg) => (
            <div key={cfg.key} className="bg-slate-50 p-1.5 rounded-lg border border-slate-200">
              <div className="flex items-center justify-between mb-1">
                <span className="text-slate-600 text-[10px] font-bold">{cfg.label}</span>
                <span className="font-mono text-blue-600 text-[10px] font-bold">{cfg.value} سم</span>
              </div>
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  onClick={() => updateSingleEdge(cfg.key, Math.round((cfg.value - 0.1) * 10) / 10, true)}
                  className="w-6 h-6 flex items-center justify-center bg-white border border-slate-300 rounded hover:bg-slate-100 active:scale-95 cursor-pointer text-slate-700"
                  title="إنقاص 0.1 سم"
                >
                  <Minus className="w-3 h-3" />
                </button>
                <input
                  type="number"
                  step="0.1"
                  min="0"
                  max="10"
                  value={drafts[cfg.key]}
                  onFocus={() => {
                    isEditingInputRef.current[cfg.key] = true;
                  }}
                  onChange={(e) => handleInputChange(cfg.key, e.target.value)}
                  onBlur={() => handleInputBlur(cfg.key)}
                  className="flex-1 min-w-0 text-center bg-white border border-slate-300 rounded py-0.5 text-xs font-mono font-bold focus:outline-none focus:ring-2 focus:ring-sky-500"
                />
                <button
                  type="button"
                  onClick={() => updateSingleEdge(cfg.key, Math.round((cfg.value + 0.1) * 10) / 10, true)}
                  className="w-6 h-6 flex items-center justify-center bg-white border border-slate-300 rounded hover:bg-slate-100 active:scale-95 cursor-pointer text-slate-700"
                  title="زيادة 0.1 سم"
                >
                  <Plus className="w-3 h-3" />
                </button>
              </div>
            </div>
          ))}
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
