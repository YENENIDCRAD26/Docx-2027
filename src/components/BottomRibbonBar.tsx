import React, { useState, useEffect, useRef } from 'react';
import { Keyboard, Check, FileText, Table } from 'lucide-react';
import { AndroidShortcutEngine } from '../utils/androidShortcutEngine';
import { AppMode } from '../types';

export interface BottomRibbonBarProps {
  mode: AppMode;
  onExecuteAction: (action: string) => void;
  statusText?: string;
}

export const BottomRibbonBar: React.FC<BottomRibbonBarProps> = React.memo(({
  mode,
  onExecuteAction,
  statusText = 'محفوظ ✓',
}) => {
  const [ctrlActive, setCtrlActive] = useState(false);
  const [altActive, setAltActive] = useState(false);
  const [shiftActive, setShiftActive] = useState(false);

  const scrollRef = useRef<HTMLDivElement>(null);

  // الاستماع لأحداث لوحة المفاتيح وتفعيل الاختصارات تلقائياً (keydown + beforeinput لأندرويد)
  useEffect(() => {
    const resetModifiers = () => {
      setCtrlActive(false);
      setAltActive(false);
      setShiftActive(false);
    };

    const keyDownListener = (e: KeyboardEvent) => {
      const handled = AndroidShortcutEngine.handleKeyDown(
        e,
        { ctrl: ctrlActive, alt: altActive, shift: shiftActive },
        onExecuteAction,
        mode
      );
      if (handled) {
        const isShiftArrowSelection =
          shiftActive && !ctrlActive && !altActive && e.key.startsWith('Arrow');
        if (!isShiftArrowSelection) {
          resetModifiers();
        }
      }
    };

    const beforeInputListener = (e: InputEvent) => {
      const handled = AndroidShortcutEngine.handleBeforeInput(
        e,
        { ctrl: ctrlActive, alt: altActive, shift: shiftActive },
        onExecuteAction,
        mode
      );
      if (handled) {
        resetModifiers();
      }
    };

    window.addEventListener('keydown', keyDownListener, true);
    window.addEventListener('beforeinput', beforeInputListener as EventListener, true);
    return () => {
      window.removeEventListener('keydown', keyDownListener, true);
      window.removeEventListener('beforeinput', beforeInputListener as EventListener, true);
    };
  }, [ctrlActive, altActive, shiftActive, mode, onExecuteAction]);

  return (
    <footer
      dir="rtl"
      style={{ height: '1.0cm', minHeight: '38px' }}
      className="bottom-ribbon-container fixed bottom-0 left-0 right-0 z-50 bg-gradient-to-b from-sky-50 via-sky-100/95 to-blue-100/85 dark:from-slate-900 dark:via-slate-800 dark:to-sky-950 text-slate-800 dark:text-slate-100 border-t border-sky-200/90 dark:border-sky-900 border-b-[2.5px] border-b-sky-700 rounded-t-xl flex items-center px-3 shadow-[0_-4px_18px_-4px_rgba(2,132,199,0.18)] no-print"
    >
      {/* حاوية أفقية بـ flex-nowrap لمنع نزول العناصر لسطر ثاني مع تفعيل السحب */}
      <div
        ref={scrollRef}
        className="w-full h-full flex items-center flex-nowrap overflow-x-auto scrollbar-none gap-2 touch-pan-x"
        style={{ scrollbarWidth: 'none' }}
      >
        {/* أزرار التعديل (CTRL, ALT, SHIFT) في أقصى اليمين */}
        <div className="flex items-center gap-1.5 shrink-0">
          <div className="flex items-center gap-1 text-[11px] text-slate-700 dark:text-slate-300 font-bold pl-2 border-l border-sky-300/70">
            <Keyboard className="w-3.5 h-3.5 text-sky-700 dark:text-sky-400" />
            <span className="hidden sm:inline">مفاتيح:</span>
          </div>

          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()} // منع فقدان التركيز من المحرر
            onClick={() => setCtrlActive(!ctrlActive)}
            className={`px-2.5 h-[28px] rounded-lg text-[11px] font-bold tracking-wide transition cursor-pointer shrink-0 border flex items-center gap-1 whitespace-nowrap ${
              ctrlActive
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 shadow-2xs ring-1 ring-amber-300/70'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
            }`}
            title="تفعيل زر CTRL للاختصارات"
          >
            CTRL {ctrlActive && '●'}
          </button>

          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => setAltActive(!altActive)}
            className={`px-2.5 h-[28px] rounded-lg text-[11px] font-bold tracking-wide transition cursor-pointer shrink-0 border flex items-center gap-1 whitespace-nowrap ${
              altActive
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 shadow-2xs ring-1 ring-amber-300/70'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
            }`}
            title="تفعيل زر ALT"
          >
            ALT {altActive && '●'}
          </button>

          <button
            type="button"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => setShiftActive(!shiftActive)}
            className={`px-2.5 h-[28px] rounded-lg text-[11px] font-bold tracking-wide transition cursor-pointer shrink-0 border flex items-center gap-1 whitespace-nowrap ${
              shiftActive
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 shadow-2xs ring-1 ring-amber-300/70'
                : 'bg-[#eef3f9] hover:bg-sky-100/80 text-slate-800 border-slate-300/80'
            }`}
            title="تفعيل زر SHIFT"
          >
            SHIFT {shiftActive && '●'}
          </button>

          {(ctrlActive || altActive || shiftActive) && (
            <span className="text-[10.5px] bg-gradient-to-b from-amber-100 to-orange-100 text-amber-950 border border-amber-300 px-2 h-[24px] flex items-center rounded-lg font-bold shrink-0">
              اضغط أي حرف...
            </span>
          )}
        </div>

        {/* فاصل مرن */}
        <div className="flex-1" />

        {/* مؤشر نوع التطبيق وحالة الحفظ */}
        <div className="flex items-center gap-1.5 shrink-0">
          <div className="w-px h-4 bg-sky-300/70 mx-0.5 shrink-0" />
          <span className="flex items-center gap-1 px-2.5 h-[26px] rounded-lg bg-[#eef3f9] border border-slate-300/80 text-[11px] font-bold text-slate-800">
            {mode === 'word' ? <FileText className="w-3.5 h-3.5 text-sky-700" /> : <Table className="w-3.5 h-3.5 text-emerald-700" />}
            <span>{mode === 'word' ? 'Word 2026' : 'Excel 2026'}</span>
          </span>

          <span className="flex items-center gap-1 px-2.5 h-[26px] rounded-lg bg-white/85 border border-sky-200 text-[11px] font-bold text-emerald-800 shadow-2xs">
            <Check className="w-3.5 h-3.5 text-emerald-600" />
            <span>{statusText}</span>
          </span>
        </div>
      </div>
    </footer>
  );
});
