import React, { useState } from 'react';
import { WifiOff, HardDrive, Info, X } from 'lucide-react';
import { useOfflineMode } from '../hooks/useOfflineMode';

interface OfflineModeBannerProps {
  onOpenDetails?: () => void;
}

export const OfflineModeBanner: React.FC<OfflineModeBannerProps> = ({ onOpenDetails }) => {
  const { isOffline, isForced, isOnline } = useOfflineMode();
  const [isDismissed, setIsDismissed] = useState(false);

  if (!isOffline || isDismissed) {
    return null;
  }

  return (
    <div
      dir="rtl"
      className="offline-mode-strip fixed bottom-14 left-4 z-40 max-w-sm rounded-xl bg-slate-900/95 dark:bg-slate-950/95 text-white border border-amber-500/50 shadow-xl p-2.5 flex items-center justify-between gap-3 text-xs animate-in slide-in-from-bottom-2 duration-200"
    >
      <div className="flex items-center gap-2 min-w-0">
        <span className="w-7 h-7 rounded-lg bg-amber-500/20 text-amber-400 flex items-center justify-center shrink-0">
          <WifiOff className="w-4 h-4" />
        </span>
        <div className="min-w-0">
          <div className="font-bold text-slate-100 flex items-center gap-1.5 truncate">
            <span>وضع عدم الاتصال نشط</span>
            <span className="w-1.5 h-1.5 rounded-full bg-amber-400 animate-pulse" />
          </div>
          <div className="text-[10.5px] text-slate-400 truncate">
            {isForced ? 'تم تفعيله يدوياً؛ الحفظ محلي بالكامل' : 'الإنترنت غير متوفر؛ تم الحفظ على الجهاز'}
          </div>
        </div>
      </div>

      <div className="flex items-center gap-1 shrink-0">
        {onOpenDetails && (
          <button
            onClick={onOpenDetails}
            className="px-2 py-1 rounded-md bg-amber-500/20 hover:bg-amber-500/30 text-amber-300 text-[10.5px] font-bold transition cursor-pointer"
          >
            تفاصيل
          </button>
        )}
        <button
          onClick={() => setIsDismissed(true)}
          className="p-1 rounded-md hover:bg-slate-800 text-slate-400 hover:text-slate-200 transition cursor-pointer"
          title="إخفاء التنبيه"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>
    </div>
  );
};
