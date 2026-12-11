import React from 'react';
import {
  RotateCcw,
  Trash2,
  ShieldAlert,
  FileText,
  FileSpreadsheet,
  Clock,
  CheckCircle2,
} from 'lucide-react';
import { RecoverySnapshotPayload } from '../utils/crashRecovery';

interface CrashRecoveryModalProps {
  isOpen: boolean;
  snapshot: RecoverySnapshotPayload | null;
  onRestore: () => void;
  onDiscard: () => void;
}

export const CrashRecoveryModal: React.FC<CrashRecoveryModalProps> = ({
  isOpen,
  snapshot,
  onRestore,
  onDiscard,
}) => {
  if (!isOpen || !snapshot) return null;

  const formattedTime = new Date(snapshot.updatedAt || Date.now()).toLocaleString('ar-SA', {
    hour: '2-digit',
    minute: '2-digit',
    day: 'numeric',
    month: 'short',
  });

  const cleanTitle = (snapshot.title || 'مستند بدون عنوان').replace(/\.(docx|doc|xlsx|xls|pdf|csv|txt|html)$/i, '');

  return (
    <div
      className="fixed inset-0 z-[320] flex items-center justify-center bg-slate-950/75 backdrop-blur-sm p-4 animate-in fade-in duration-200"
      dir="rtl"
    >
      <div className="w-full max-w-md bg-white dark:bg-slate-900 border border-amber-300 dark:border-amber-700/60 rounded-2xl shadow-2xl overflow-hidden text-right">
        {/* Header */}
        <div className="px-5 py-4 bg-gradient-to-r from-amber-600 to-orange-600 text-white flex items-center gap-3">
          <div className="w-10 h-10 rounded-xl bg-white/20 flex items-center justify-center shrink-0">
            <ShieldAlert className="w-5 h-5 text-white" />
          </div>
          <div>
            <h3 className="text-sm font-bold">استعادة الجلسة والعمل غير المحفوظ</h3>
            <p className="text-[11px] text-amber-100 mt-0.5">
              تم رصد إغلاق غير متوقع للتطبيق قبل حفظ آخر التعديلات
            </p>
          </div>
        </div>

        {/* Snapshot Card */}
        <div className="p-5 space-y-4">
          <div className="bg-slate-50 dark:bg-slate-800/80 border border-slate-200 dark:border-slate-700 rounded-xl p-3.5 flex items-center gap-3">
            <div
              className={`p-2.5 rounded-lg shrink-0 border ${
                snapshot.mode === 'word'
                  ? 'bg-blue-50 border-blue-200 text-blue-600 dark:bg-blue-950/60 dark:border-blue-800 dark:text-blue-400'
                  : 'bg-emerald-50 border-emerald-200 text-emerald-600 dark:bg-emerald-950/60 dark:border-emerald-800 dark:text-emerald-400'
              }`}
            >
              {snapshot.mode === 'word' ? (
                <FileText className="w-5 h-5" />
              ) : (
                <FileSpreadsheet className="w-5 h-5" />
              )}
            </div>
            <div className="flex-1 min-w-0">
              <h4 className="text-xs font-bold text-slate-800 dark:text-slate-100 truncate" title={cleanTitle}>
                {cleanTitle}
              </h4>
              <div className="flex flex-wrap items-center gap-2 mt-1 text-[10.5px] text-slate-500 dark:text-slate-400">
                <span className="px-2 py-0.5 rounded bg-slate-200/80 dark:bg-slate-700 text-slate-700 dark:text-slate-200 font-bold">
                  {snapshot.mode === 'word' ? 'مستند Word' : 'جدول Excel'}
                </span>
                <span className="flex items-center gap-1">
                  <Clock className="w-3 h-3 text-amber-600" />
                  <span>آخر التقاط: {formattedTime}</span>
                </span>
              </div>
            </div>
          </div>

          <div className="text-xs text-slate-600 dark:text-slate-300 bg-emerald-50/70 dark:bg-emerald-950/30 border border-emerald-200 dark:border-emerald-800/40 rounded-xl p-3 flex items-start gap-2 leading-relaxed">
            <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
            <span>
              يحتوي النظام على نسخة احتياطية فورية من تعديلاتك الأخيرة قبل الإغلاق المفاجئ. يمكنك استعادتها الآن ومتابعة التحرير فوراً.
            </span>
          </div>

          {/* Actions */}
          <div className="space-y-2 pt-1">
            <button
              type="button"
              onClick={onRestore}
              className="w-full h-10 px-4 rounded-xl bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 text-white text-xs font-bold flex items-center justify-center gap-2 shadow-md transition active:scale-[0.99] cursor-pointer"
            >
              <RotateCcw className="w-4 h-4" />
              <span>استعادة الجلسة والتعديلات الأخيرة</span>
            </button>
            <button
              type="button"
              onClick={onDiscard}
              className="w-full h-9 px-4 rounded-xl bg-slate-100 dark:bg-slate-800 hover:bg-rose-50 dark:hover:bg-rose-950/50 text-slate-700 dark:text-slate-300 hover:text-rose-700 border border-slate-200 dark:border-slate-700 text-xs font-bold flex items-center justify-center gap-2 transition cursor-pointer"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>تجاهل النسخة المستعادة والمتابعة</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
