import React from 'react';
import { Undo2, Redo2 } from 'lucide-react';

export interface HistoryToolbarProps {
  onUndo: () => void;
  onRedo: () => void;
  canUndo: boolean;
  canRedo: boolean;
  undoCount?: number;
  redoCount?: number;
  compact?: boolean;
}

export const HistoryToolbar: React.FC<HistoryToolbarProps> = ({
  onUndo,
  onRedo,
  canUndo,
  canRedo,
  undoCount = 0,
  redoCount = 0,
  compact = false,
}) => {
  return (
    <div
      dir="rtl"
      role="toolbar"
      aria-label="شريط التراجع والتقدم للنص"
      className={`flex items-center gap-1 px-2 bg-[#f8f9fa] border-b border-[#d1d5db] shrink-0 select-none ${
        compact ? 'h-[26px]' : 'h-[0.9cm] min-h-[0.9cm] max-h-[0.9cm]'
      }`}
    >
      {/* زر التراجع (Undo) */}
      <button
        type="button"
        onMouseDown={(e) => e.preventDefault()}
        onClick={onUndo}
        disabled={!canUndo}
        title={canUndo ? `تراجع عن آخر تعديل نصي (${Math.max(1, undoCount)}) • Ctrl+Z` : 'لا توجد تعديلات نصية للتراجع'}
        className={`flex items-center gap-1 px-2 py-1 rounded-[4px] text-[12.5px] font-semibold transition border ${
          canUndo
            ? 'bg-white hover:bg-blue-50 text-slate-800 hover:text-blue-700 border-slate-200 hover:border-blue-300 cursor-pointer active:scale-95'
            : 'bg-transparent text-slate-400 border-transparent opacity-45 cursor-not-allowed'
        }`}
      >
        <Undo2 className="w-3.5 h-3.5 shrink-0" />
        <span>تراجع</span>
        {canUndo && undoCount > 0 && (
          <span className="text-[10px] font-mono bg-blue-100 text-blue-700 px-1 rounded-full leading-tight">
            {undoCount}
          </span>
        )}
      </button>

      {/* زر التقدم (Redo) */}
      <button
        type="button"
        onMouseDown={(e) => e.preventDefault()}
        onClick={onRedo}
        disabled={!canRedo}
        title={canRedo ? `تقدم / إعادة التعديل النصي (${Math.max(1, redoCount)}) • Ctrl+Y` : 'لا توجد تعديلات نصية للتقدم'}
        className={`flex items-center gap-1 px-2 py-1 rounded-[4px] text-[12.5px] font-semibold transition border ${
          canRedo
            ? 'bg-white hover:bg-emerald-50 text-slate-800 hover:text-emerald-700 border-slate-200 hover:border-emerald-300 cursor-pointer active:scale-95'
            : 'bg-transparent text-slate-400 border-transparent opacity-45 cursor-not-allowed'
        }`}
      >
        <Redo2 className="w-3.5 h-3.5 shrink-0" />
        <span>تقدم</span>
        {canRedo && redoCount > 0 && (
          <span className="text-[10px] font-mono bg-emerald-100 text-emerald-700 px-1 rounded-full leading-tight">
            {redoCount}
          </span>
        )}
      </button>
    </div>
  );
};
