import React from 'react';
import {
  LogOut,
  Save,
  X,
  AlertTriangle,
  FileText,
  FileSpreadsheet,
  CheckCircle2,
  HardDrive,
} from 'lucide-react';
import { App as CapacitorApp } from '@capacitor/app';
import { Capacitor } from '@capacitor/core';
import { AppMode } from '../types';

interface AndroidExitConfirmationModalProps {
  isOpen: boolean;
  onClose: () => void;
  onSaveAndExit: () => Promise<void> | void;
  onDiscardAndExit?: () => Promise<void> | void;
  hasUnsavedChanges?: boolean;
  documentTitle: string;
  mode: AppMode;
  wordCount?: number;
  lastSavedText?: string;
}

export const AndroidExitConfirmationModal: React.FC<AndroidExitConfirmationModalProps> = ({
  isOpen,
  onClose,
  onSaveAndExit,
  onDiscardAndExit,
  hasUnsavedChanges = false,
  documentTitle,
  mode,
  wordCount = 0,
  lastSavedText = 'محفوظ تلقائياً',
}) => {
  if (!isOpen) return null;

  let cleanTitle = documentTitle || 'مستند بدون عنوان';
  try {
    cleanTitle = decodeURIComponent(cleanTitle.replace(/\+/g, ' '));
  } catch {}
  cleanTitle = cleanTitle.replace(/\.(docx|doc|xlsx|xls|pdf|csv|txt|html)$/i, '');

  const handleSaveAndExit = async () => {
    try {
      await onSaveAndExit();
    } catch (e) {
      console.warn('Save before exit notice:', e);
    } finally {
      if (Capacitor.isNativePlatform()) {
        CapacitorApp.exitApp();
      } else {
        onClose();
      }
    }
  };

  const handleExitWithoutSave = async () => {
    try {
      await onDiscardAndExit?.();
    } catch (e) {
      console.warn('Discard before exit notice:', e);
    } finally {
      if (Capacitor.isNativePlatform()) {
        CapacitorApp.exitApp();
      } else {
        onClose();
      }
    }
  };

  return (
    <div
      className="fixed inset-0 z-[310] flex items-center justify-center p-4 bg-slate-950/80 backdrop-blur-sm animate-in fade-in duration-200"
      dir="rtl"
    >
      <div className="w-full max-w-md bg-slate-900 border border-slate-700/80 rounded-2xl shadow-2xl overflow-hidden text-slate-100 flex flex-col transform transition-all scale-100">
        {/* Modal Header */}
        <div className="px-5 py-4 bg-gradient-to-r from-amber-950/60 via-slate-900 to-slate-900 border-b border-slate-800 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-amber-500/20 border border-amber-500/40 flex items-center justify-center text-amber-400 shrink-0 shadow-xs">
              <AlertTriangle className="w-5 h-5" />
            </div>
            <div>
              <h3 className="text-sm font-bold text-slate-100">
                {hasUnsavedChanges ? 'توجد تغييرات غير محفوظة' : 'تأكيد الخروج من التطبيق'}
              </h3>
              <p className="text-[11px] text-slate-400 font-medium mt-0.5">
                {hasUnsavedChanges
                  ? 'هل تريد حفظ التغييرات على المستند قبل الإغلاق؟'
                  : 'تم حفظ المستند؛ هل تريد إغلاق الجلسة الحالية؟'}
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-slate-200 hover:bg-slate-800 rounded-lg transition cursor-pointer"
            title="إلغاء والعودة للتحرير"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Document Info Card */}
        <div className="p-5 space-y-4">
          <div className="bg-slate-800/80 border border-slate-700/60 rounded-xl p-3.5 flex items-center gap-3">
            <div
              className={`p-2.5 rounded-lg shrink-0 border ${
                mode === 'word'
                  ? 'bg-blue-950/80 border-blue-600/50 text-blue-400'
                  : 'bg-emerald-950/80 border-emerald-600/50 text-emerald-400'
              }`}
            >
              {mode === 'word' ? <FileText className="w-5 h-5" /> : <FileSpreadsheet className="w-5 h-5" />}
            </div>
            <div className="flex-1 min-w-0">
              <h4 className="text-xs font-bold text-slate-100 truncate" title={cleanTitle}>
                {cleanTitle}
              </h4>
              <div className="flex flex-wrap items-center gap-2 mt-1 text-[10px] text-slate-400 font-medium">
                <span className="bg-slate-700/80 text-slate-300 px-2 py-0.5 rounded font-mono">
                  {mode === 'word' ? 'مستند وورد' : 'جدول بيانات إكسل'}
                </span>
                {mode === 'word' && wordCount > 0 && <span>• {wordCount} كلمة</span>}
                <span
                  className={`flex items-center gap-1 ${
                    hasUnsavedChanges ? 'text-amber-400' : 'text-emerald-400'
                  }`}
                >
                  <CheckCircle2 className="w-3 h-3" />
                  {hasUnsavedChanges ? 'تعديلات بانتظار الحفظ' : lastSavedText}
                </span>
              </div>
            </div>
          </div>

          <p className="text-xs text-slate-300 leading-relaxed bg-amber-950/20 border border-amber-800/30 rounded-lg p-2.5">
            {hasUnsavedChanges
              ? 'لديك تعديلات حديثة لم يتم حفظها بشكل نهائي بعد. اختر حفظ التغييرات لضمان عدم فقدان أي بيانات.'
              : 'يتم الاحتفاظ ببياناتك محلياً بأمان. يمكنك حفظ نسخة محدثة أو الخروج مباشرة.'}
          </p>

          {/* 3 Explicit Action Buttons: Save / Discard / Cancel */}
          <div className="space-y-2 pt-1">
            <button
              type="button"
              onClick={handleSaveAndExit}
              className="w-full h-10 px-4 rounded-xl bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 text-white text-xs font-bold flex items-center justify-center gap-2 shadow-lg shadow-blue-900/30 transition-all active:scale-[0.99] cursor-pointer"
            >
              <Save className="w-4 h-4" />
              <span>حفظ التغييرات والخروج</span>
            </button>

            <button
              type="button"
              onClick={handleExitWithoutSave}
              className="w-full h-10 px-4 rounded-xl bg-slate-800 hover:bg-rose-950/60 text-rose-300 hover:text-rose-200 border border-slate-700 hover:border-rose-700/50 text-xs font-bold flex items-center justify-center gap-2 transition-all active:scale-[0.99] cursor-pointer"
            >
              <LogOut className="w-4 h-4" />
              <span>تجاهل التغييرات</span>
            </button>

            <button
              type="button"
              onClick={onClose}
              className="w-full h-9 px-4 rounded-xl bg-transparent hover:bg-slate-800 text-slate-300 hover:text-white text-xs font-medium flex items-center justify-center transition cursor-pointer"
            >
              <span>إلغاء والعودة للتحرير</span>
            </button>
          </div>
        </div>

        {/* Footer info */}
        <div className="px-5 py-2.5 bg-slate-950/60 border-t border-slate-800/80 flex items-center justify-between text-[10px] text-slate-400">
          <div className="flex items-center gap-1.5">
            <HardDrive className="w-3 h-3 text-blue-400" />
            <span>Mazen Docs PRO</span>
          </div>
          <span className="font-mono text-slate-400">v3.0.0</span>
        </div>
      </div>
    </div>
  );
};
