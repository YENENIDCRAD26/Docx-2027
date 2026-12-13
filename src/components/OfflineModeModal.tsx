import React, { useState, useEffect } from 'react';
import { 
  WifiOff, 
  Wifi, 
  HardDrive, 
  CheckCircle2, 
  RefreshCw, 
  X, 
  FileText, 
  ShieldCheck, 
  Download,
  AlertTriangle
} from 'lucide-react';
import { useOfflineMode } from '../hooks/useOfflineMode';
import { getOfflineStorageStats } from '../services/offlineModeManager';
import { PWAInstallButton } from './PWAInstallButton';

interface OfflineModeModalProps {
  isOpen: boolean;
  onClose: () => void;
  onSyncNow?: () => void;
}

export const OfflineModeModal: React.FC<OfflineModeModalProps> = ({
  isOpen,
  onClose,
  onSyncNow,
}) => {
  const { isOffline, isForced, isOnline, toggleOffline } = useOfflineMode();
  const [stats, setStats] = useState<{
    documentsCount: number;
    totalSizeEstimatedKb: number;
    lastOfflineSaveTime: string | null;
  }>({
    documentsCount: 0,
    totalSizeEstimatedKb: 0,
    lastOfflineSaveTime: null,
  });

  useEffect(() => {
    if (isOpen) {
      getOfflineStorageStats().then(setStats);
    }
  }, [isOpen, isOffline]);

  if (!isOpen) return null;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/60 backdrop-blur-xs p-4" dir="rtl">
      <div className="w-full max-w-md rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-2xl p-5 animate-in fade-in zoom-in-95">
        {/* Header */}
        <div className="flex items-center justify-between pb-3.5 border-b border-slate-200 dark:border-slate-800">
          <div className="flex items-center gap-2.5">
            <div className={`w-9 h-9 rounded-xl flex items-center justify-center font-bold ${
              isOffline
                ? 'bg-amber-100 dark:bg-amber-950 text-amber-600 dark:text-amber-400'
                : 'bg-emerald-100 dark:bg-emerald-950 text-emerald-600 dark:text-emerald-400'
            }`}>
              {isOffline ? <WifiOff className="w-5 h-5" /> : <Wifi className="w-5 h-5" />}
            </div>
            <div>
              <h2 className="text-sm font-bold text-slate-900 dark:text-white">
                {isOffline ? 'وضع عدم الاتصال مُفعّل ⚡' : 'حالة الاتصال والعمل بدون إنترنت'}
              </h2>
              <p className="text-[11px] text-slate-500 dark:text-slate-400">
                {isOffline
                  ? 'يعمل التطبيق بالكامل محلياً من ذاكرة الجهاز دون الحاجة لشبكة'
                  : 'متصل بالإنترنت مع دعم العمل بدون اتصال تلقائياً'}
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="p-1 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Status Card */}
        <div className="my-4 p-3.5 rounded-xl border bg-slate-50 dark:bg-slate-800/60 border-slate-200 dark:border-slate-700 space-y-3">
          <div className="flex items-center justify-between">
            <span className="text-xs font-bold text-slate-700 dark:text-slate-300">
              حالة وضع عدم الاتصال (Offline Mode):
            </span>
            <span className={`px-2.5 py-0.5 rounded-full text-[11px] font-bold ${
              isOffline
                ? 'bg-amber-500/20 text-amber-700 dark:text-amber-300 border border-amber-500/40'
                : 'bg-emerald-500/20 text-emerald-700 dark:text-emerald-300 border border-emerald-500/40'
            }`}>
              {isOffline ? 'نشط ومفعّل ✓' : 'تلقائي (متصل)'}
            </span>
          </div>

          <div className="flex items-center justify-between">
            <span className="text-xs text-slate-600 dark:text-slate-400">
              شبكة الإنترنت في الجهاز:
            </span>
            <span className="text-xs font-semibold text-slate-800 dark:text-slate-200 flex items-center gap-1.5">
              <span className={`w-2 h-2 rounded-full ${isOnline ? 'bg-emerald-500' : 'bg-rose-500'}`} />
              {isOnline ? 'شبكة متوفرة' : 'لا يوجد اتصال بالإنترنت'}
            </span>
          </div>

          <div className="pt-2 border-t border-slate-200/80 dark:border-slate-700/80 flex items-center justify-between">
            <span className="text-xs text-slate-600 dark:text-slate-400">
              تفعيل وضع عدم الاتصال يدوياً:
            </span>
            <button
              onClick={() => toggleOffline()}
              className={`px-3 py-1 rounded-lg text-xs font-bold transition cursor-pointer ${
                isForced
                  ? 'bg-amber-600 hover:bg-amber-700 text-white'
                  : 'bg-slate-200 hover:bg-slate-300 dark:bg-slate-700 dark:hover:bg-slate-600 text-slate-700 dark:text-slate-200'
              }`}
            >
              {isForced ? 'إلغاء فرض عدم الاتصال' : 'تفعيل وضع عدم الاتصال'}
            </button>
          </div>
        </div>

        {/* Features Checklist */}
        <div className="space-y-2 mb-4">
          <h3 className="text-xs font-bold text-slate-800 dark:text-slate-200">
            ميزات وضع عدم الاتصال المتاحة الآن:
          </h3>
          <div className="grid grid-cols-1 gap-1.5 text-[11px] text-slate-600 dark:text-slate-300">
            <div className="flex items-center gap-2">
              <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500 shrink-0" />
              <span>تحرير ومعالجة كاملة لملفات Word (DOCX) و Excel (XLSX).</span>
            </div>
            <div className="flex items-center gap-2">
              <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500 shrink-0" />
              <span>حفظ فوري وتلقائي في الذاكرة المحلية للجهاز (IndexedDB / LocalStorage).</span>
            </div>
            <div className="flex items-center gap-2">
              <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500 shrink-0" />
              <span>طباعة المستندات وتصدير ملفات PDF محلياً بدون أي اتصال بالإنترنت.</span>
            </div>
            <div className="flex items-center gap-2">
              <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500 shrink-0" />
              <span>مزامنة تلقائية للمستندات فور عودة شبكة الإنترنت.</span>
            </div>
          </div>
        </div>

        {/* Storage Info */}
        <div className="p-3 rounded-xl bg-blue-50/80 dark:bg-slate-800/40 border border-blue-200/80 dark:border-slate-700/80 mb-4 flex items-center justify-between text-xs">
          <div className="flex items-center gap-2">
            <HardDrive className="w-4 h-4 text-blue-600 dark:text-blue-400 shrink-0" />
            <div>
              <div className="font-bold text-slate-800 dark:text-slate-200">
                المستندات المحفوظة محلياً:
              </div>
              <div className="text-[10px] text-slate-500 dark:text-slate-400">
                {stats.documentsCount} مستند (~{stats.totalSizeEstimatedKb} ك.ب)
              </div>
            </div>
          </div>
          {isOnline && onSyncNow && (
            <button
              onClick={() => {
                onSyncNow();
                onClose();
              }}
              className="px-2.5 py-1 rounded bg-blue-600 hover:bg-blue-700 text-white text-[11px] font-bold flex items-center gap-1 transition cursor-pointer"
            >
              <RefreshCw className="w-3 h-3" />
              <span>مزامنة الآن</span>
            </button>
          )}
        </div>

        {/* Install Section */}
        <div className="flex items-center justify-between pt-2">
          <PWAInstallButton />
          <button
            onClick={onClose}
            className="px-4 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 text-xs font-bold transition cursor-pointer"
          >
            إغلاق
          </button>
        </div>
      </div>
    </div>
  );
};
