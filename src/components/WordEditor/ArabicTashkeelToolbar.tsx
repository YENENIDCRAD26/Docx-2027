import React from 'react';
import { Sparkles, Eraser } from 'lucide-react';

interface ArabicTashkeelToolbarProps {
  onInsertHaraka?: (char: string) => void;
  className?: string;
}

export const ArabicTashkeelToolbar: React.FC<ArabicTashkeelToolbarProps> = ({ 
  onInsertHaraka,
  className = ''
}) => {
  const addTashkeel = (haraka: string) => {
    if (onInsertHaraka) {
      onInsertHaraka(haraka);
      return;
    }

    try {
      const activeEl = document.activeElement;
      if (activeEl && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA')) {
        const input = activeEl as HTMLInputElement;
        const start = input.selectionStart || 0;
        const end = input.selectionEnd || 0;
        const val = input.value;
        input.value = val.slice(0, start) + haraka + val.slice(end);
        input.selectionStart = input.selectionEnd = start + haraka.length;
        input.focus();
        return;
      }

      // Try native execCommand for contenteditable
      const success = document.execCommand('insertText', false, haraka);
      if (!success) {
        const selection = window.getSelection();
        if (!selection || selection.rangeCount === 0) return;
        const range = selection.getRangeAt(0);
        const textNode = range.startContainer;
        
        if (textNode.nodeType === Node.TEXT_NODE) {
          const text = textNode.nodeValue || '';
          const offset = range.startOffset;
          // إدراج الحركات في الموقع المحدد
          textNode.nodeValue = text.slice(0, offset) + haraka + text.slice(offset);

          // Update cursor position after diacritic
          const newRange = document.createRange();
          newRange.setStart(textNode, offset + haraka.length);
          newRange.setEnd(textNode, offset + haraka.length);
          selection.removeAllRanges();
          selection.addRange(newRange);
        }
      }
    } catch (err) {
      console.warn('Tashkeel insertion notice:', err);
    }
  };

  const removeAllTashkeel = () => {
    try {
      const selection = window.getSelection();
      const editor = document.getElementById('word-body-editable') || document.querySelector('[contenteditable="true"]');
      
      if (selection && selection.toString().trim().length > 0) {
        const clean = selection.toString().replace(/[\u064B-\u0652\u0670]/g, '');
        document.execCommand('insertText', false, clean);
      } else if (editor) {
        // Strip diacritics from full document
        editor.innerHTML = editor.innerHTML.replace(/[\u064B-\u0652\u0670]/g, '');
      }
    } catch (e) {
      console.warn('Remove tashkeel notice:', e);
    }
  };

  const harakatList = [
    { label: 'فتحة َ', char: 'َ' },
    { label: 'ضمة ُ', char: 'ُ' },
    { label: 'كسرة ِ', char: 'ِ' },
    { label: 'سكون ْ', char: 'ْ' },
    { label: 'شدة ّ', char: 'ّ' },
    { label: 'تنوين فتح ً', char: 'ً' },
    { label: 'تنوين ضم ٌ', char: 'ٌ' },
    { label: 'تنوين كسر ٍ', char: 'ٍ' },
    { label: 'ألف خنجرية ٰ', char: 'ٰ' },
  ];

  return (
    <div className={`flex items-center gap-1 bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 p-1.5 rounded-xl direction-rtl text-xs font-sans select-none overflow-x-auto scrollbar-none ${className}`} dir="rtl">
      <div className="flex items-center gap-1 text-slate-700 dark:text-slate-200 font-bold px-1.5 shrink-0">
        <Sparkles className="w-3.5 h-3.5 text-amber-500" />
        <span className="hidden sm:inline text-[11px]">تشكيل النصوص:</span>
      </div>

      <div className="flex items-center gap-1 overflow-x-auto scrollbar-none">
        {harakatList.map((item, idx) => (
          <button
            key={idx}
            type="button"
            tabIndex={-1}
            onMouseDown={(e) => e.preventDefault()}
            onPointerDown={(e) => {
              if (e.pointerType === 'mouse' && e.button !== 0) return;
              e.preventDefault();
              e.stopPropagation();
              addTashkeel(item.char);
            }}
            onClick={(e) => {
              if (e.detail !== 0) return;
              addTashkeel(item.char);
            }}
            className="bg-white dark:bg-slate-700 border border-slate-200 dark:border-slate-600 hover:bg-amber-50 dark:hover:bg-amber-950/40 hover:border-amber-400 px-2 py-0.5 rounded-lg text-sm sm:text-base font-bold text-amber-900 dark:text-amber-200 transition cursor-pointer active:scale-95 shrink-0 shadow-2xs font-serif touch-manipulation select-none"
            title={item.label}
          >
            {item.char}
          </button>
        ))}
      </div>

      <button
        type="button"
        tabIndex={-1}
        onMouseDown={(e) => e.preventDefault()}
        onPointerDown={(e) => {
          if (e.pointerType === 'mouse' && e.button !== 0) return;
          e.preventDefault();
          e.stopPropagation();
          removeAllTashkeel();
        }}
        onClick={(e) => {
          if (e.detail !== 0) return;
          removeAllTashkeel();
        }}
        className="mr-auto flex items-center gap-1 bg-rose-50 dark:bg-rose-950/40 hover:bg-rose-100 text-rose-700 dark:text-rose-300 border border-rose-200 dark:border-rose-900/60 px-2 py-1 rounded-lg text-[10.5px] font-bold transition cursor-pointer shrink-0 touch-manipulation select-none"
        title="تجريد الكلمات من التشكيل (للنص المظلل أو المستند كاملاً)"
      >
        <Eraser className="w-3 h-3 text-rose-600" />
        <span className="hidden md:inline">إزالة التشكيل</span>
      </button>
    </div>
  );
};
