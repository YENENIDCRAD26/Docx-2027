import React from 'react';
import { SpellCheck } from 'lucide-react';
import { useArabicSpellChecker } from '../../hooks/useArabicSpellChecker';

export const SpellCheckToolbarButton: React.FC = () => {
  const { isCheckingActive, errorCount, runSpellCheck, clearSpellCheck } = useArabicSpellChecker();

  return (
    <button
      type="button"
      dir="rtl"
      aria-pressed={isCheckingActive}
      onMouseDown={(e) => e.preventDefault()}
      onClick={() => {
        if (isCheckingActive) {
          clearSpellCheck();
        } else {
          runSpellCheck();
        }
      }}
      className={`h-[28px] px-2.5 rounded-lg border flex items-center gap-1.5 text-[11px] cursor-pointer shrink-0 transition shadow-2xs ${
        isCheckingActive
          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
          : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
      }`}
      title="تدقيق إملائي ونحوي تلقائي للنصوص العربية"
    >
      <SpellCheck className={`w-3.5 h-3.5 shrink-0 ${isCheckingActive ? 'text-amber-700' : 'text-sky-700'}`} />
      <span>التدقيق الإملائي العربي</span>
      {isCheckingActive && (
        <span className="text-[10px] font-bold text-amber-900">
          {errorCount > 0 ? `(نشط • ${errorCount})` : '(نشط)'}
        </span>
      )}
    </button>
  );
};
