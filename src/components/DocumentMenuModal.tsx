import React from 'react';
import { 
  X, 
  FilePlus, 
  FileText, 
  Sparkles, 
  Save, 
  HardDrive, 
  FileDown, 
  Printer, 
  Share2,
  FolderOpen,
  Cloud,
  BookOpen,
  LogOut,
  RotateCcw
} from 'lucide-react';

interface DocumentMenuModalProps {
  isOpen: boolean;
  onClose: () => void;
  onNewDoc: () => void;
  onOpenDoc?: () => void;
  onTemplateDoc?: () => void;
  onSaveDoc?: () => void;
  onSaveAsDoc?: () => void;
  onExportPdf?: () => void;
  onExportDocx?: () => void;
  onExportEpub?: () => void;
  onPrintDoc?: () => void;
  onShareDoc?: () => void;
  onCloudStorage?: () => void;
  onResetStorage?: () => void;
  onExitApp?: () => void;
}

export const DocumentMenuModal: React.FC<DocumentMenuModalProps> = ({
  isOpen,
  onClose,
  onNewDoc,
  onOpenDoc,
  onTemplateDoc,
  onSaveDoc,
  onSaveAsDoc,
  onExportPdf,
  onExportDocx,
  onExportEpub,
  onPrintDoc,
  onShareDoc,
  onCloudStorage,
  onResetStorage,
  onExitApp,
}) => {
  if (!isOpen) return null;

  return (
    <div 
      className="fixed inset-0 z-[99999] bg-black/50 backdrop-blur-xs flex items-center justify-center p-3 animate-in fade-in duration-150"
      dir="rtl"
      onClick={onClose}
    >
      <div 
        className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-sm overflow-hidden animate-in zoom-in-95 duration-150"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-4 py-3 border-b border-slate-100 flex items-center justify-between bg-slate-50">
          <span className="text-xs font-bold text-slate-700 flex items-center gap-1.5">
            <span>قائمة المستندات (PRO)</span>
            <span className="bg-blue-100 text-blue-700 text-[10px] px-1.5 py-0.5 rounded font-mono font-bold">v3.0.0</span>
          </span>
          <button 
            onClick={onClose}
            className="p-1 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-200/60 transition cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Action Buttons */}
        <div className="p-2 space-y-1 text-xs font-semibold text-slate-700 max-h-[80vh] overflow-y-auto">
          
          {/* 1. إنشاء مستند جديد خالي */}
          <button
            type="button"
            onClick={() => {
              onNewDoc();
              onClose();
            }}
            className="w-full flex items-center justify-between p-2.5 hover:bg-blue-50 hover:text-blue-700 rounded-xl transition cursor-pointer text-right group"
          >
            <div className="flex items-center gap-2.5">
              <div className="p-1.5 rounded-lg bg-blue-100 text-blue-600 group-hover:bg-blue-600 group-hover:text-white transition">
                <FilePlus className="w-4 h-4" />
              </div>
              <span className="font-bold">إنشاء مستند وورد جديد (افتراضي خالي)</span>
            </div>
            <span className="text-[10px] bg-blue-100 text-blue-700 px-2 py-0.5 rounded-md font-mono font-bold">جديد</span>
          </button>

          {/* 1.5 فتح واستيراد ملف */}
          {onOpenDoc && (
            <button
              type="button"
              onClick={() => {
                onOpenDoc();
                onClose();
              }}
              className="w-full flex items-center justify-between p-2.5 hover:bg-amber-50 hover:text-amber-700 rounded-xl transition cursor-pointer text-right group"
            >
              <div className="flex items-center gap-2.5">
                <div className="p-1.5 rounded-lg bg-amber-100 text-amber-600 group-hover:bg-amber-600 group-hover:text-white transition">
                  <FolderOpen className="w-4 h-4" />
                </div>
                <span className="font-bold">فتح واستيراد ملف من الجهاز (.docx, .txt, .pdf, .xlsx, .csv)</span>
              </div>
              <span className="text-[10px] bg-amber-100 text-amber-700 px-2 py-0.5 rounded-md font-mono font-bold">فتح</span>
            </button>
          )}

          {/* 2. إنشاء من قالب */}
          <button
            type="button"
            onClick={() => {
              if (onTemplateDoc) onTemplateDoc();
              onClose();
            }}
            className="w-full flex items-center justify-between p-2.5 hover:bg-purple-50 hover:text-purple-700 rounded-xl transition cursor-pointer text-right group"
          >
            <div className="flex items-center gap-2.5">
              <div className="p-1.5 rounded-lg bg-purple-100 text-purple-600 group-hover:bg-purple-600 group-hover:text-white transition">
                <FileText className="w-4 h-4" />
              </div>
              <span className="font-bold">إنشاء من قالب (محكمة التمييز)</span>
            </div>
            <span className="text-[10px] bg-purple-100 text-purple-700 px-2 py-0.5 rounded-md font-mono font-bold">قالب</span>
          </button>

          {/* 2.5 واجهة التخزين السحابي */}
          {onCloudStorage && (
            <button
              type="button"
              onClick={() => {
                onCloudStorage();
                onClose();
              }}
              className="w-full flex items-center justify-between p-2.5 hover:bg-indigo-50 hover:text-indigo-700 rounded-xl transition cursor-pointer text-right group"
            >
              <div className="flex items-center gap-2.5">
                <div className="p-1.5 rounded-lg bg-indigo-100 text-indigo-600 group-hover:bg-indigo-600 group-hover:text-white transition">
                  <Cloud className="w-4 h-4" />
                </div>
                <span className="font-bold">إدارة التخزين السحابي</span>
              </div>
              <span className="text-[10px] bg-indigo-100 text-indigo-700 px-2 py-0.5 rounded-md font-mono font-bold">سحابي ☁️</span>
            </button>
          )}

          <div className="h-px bg-slate-100 my-1" />

          {/* 3. حفظ المستند */}
          <button
            type="button"
            onClick={() => {
              if (onSaveDoc) onSaveDoc();
              onClose();
            }}
            className="w-full flex items-center justify-between p-2.5 hover:bg-emerald-50 hover:text-emerald-700 rounded-xl transition cursor-pointer text-right group"
          >
            <div className="flex items-center gap-2.5">
              <div className="p-1.5 rounded-lg bg-emerald-100 text-emerald-600 group-hover:bg-emerald-600 group-hover:text-white transition">
                <Save className="w-4 h-4" />
              </div>
              <span className="font-bold">حفظ المستند</span>
            </div>
            <span className="text-[10px] text-slate-400 font-mono">Ctrl+S</span>
          </button>

          {/* 4. حفظ باسم */}
          <button
            type="button"
            onClick={() => {
              if (onSaveAsDoc) onSaveAsDoc();
              onClose();
            }}
            className="w-full flex items-center justify-between p-2.5 hover:bg-emerald-50 hover:text-emerald-700 rounded-xl transition cursor-pointer text-right group"
          >
            <div className="flex items-center gap-2.5">
              <div className="p-1.5 rounded-lg bg-emerald-100 text-emerald-600 group-hover:bg-emerald-600 group-hover:text-white transition">
                <HardDrive className="w-4 h-4" />
              </div>
              <span className="font-bold">حفظ باسم...</span>
            </div>
            <span className="text-[10px] bg-emerald-100 text-emerald-800 px-2 py-0.5 rounded-md font-bold">الجهاز</span>
          </button>

          <div className="h-px bg-slate-100 my-1" />

          {/* 5. تصدير PDF */}
          <button
            type="button"
            onClick={() => {
              if (onExportPdf) onExportPdf();
              onClose();
            }}
            className="w-full flex items-center justify-between p-2.5 hover:bg-rose-50 hover:text-rose-700 rounded-xl transition cursor-pointer text-right group"
          >
            <div className="flex items-center gap-2.5">
              <div className="p-1.5 rounded-lg bg-rose-100 text-rose-600 group-hover:bg-rose-600 group-hover:text-white transition">
                <FileDown className="w-4 h-4" />
              </div>
              <span className="font-bold">حفظ وتصدير (PDF .pdf)</span>
            </div>
            <span className="text-[10px] bg-rose-100 text-rose-800 px-2 py-0.5 rounded-md font-mono font-bold">PDF</span>
          </button>

          {/* 6. تصدير Word */}
          <button
            type="button"
            onClick={() => {
              if (onExportDocx) onExportDocx();
              onClose();
            }}
            className="w-full flex items-center justify-between p-2.5 hover:bg-blue-50 hover:text-blue-700 rounded-xl transition cursor-pointer text-right group"
          >
            <div className="flex items-center gap-2.5">
              <div className="p-1.5 rounded-lg bg-blue-100 text-blue-600 group-hover:bg-blue-600 group-hover:text-white transition">
                <FileText className="w-4 h-4" />
              </div>
              <span className="font-bold">حفظ كـ Word حديث (.docx)</span>
            </div>
            <span className="text-[10px] bg-blue-100 text-blue-800 px-2 py-0.5 rounded-md font-mono font-bold">DOCX</span>
          </button>

          {/* 6.5 تصدير EPUB */}
          {onExportEpub && (
            <button
              type="button"
              onClick={() => {
                onExportEpub();
                onClose();
              }}
              className="w-full flex items-center justify-between p-2.5 hover:bg-purple-50 hover:text-purple-700 rounded-xl transition cursor-pointer text-right group"
            >
              <div className="flex items-center gap-2.5">
                <div className="p-1.5 rounded-lg bg-purple-100 text-purple-600 group-hover:bg-purple-600 group-hover:text-white transition">
                  <BookOpen className="w-4 h-4" />
                </div>
                <span className="font-bold">تصدير كتاب إلكتروني (.epub)</span>
              </div>
              <span className="text-[10px] bg-purple-100 text-purple-800 px-2 py-0.5 rounded-md font-mono font-bold">EPUB</span>
            </button>
          )}

          <div className="h-px bg-slate-100 my-1" />

          {/* 7. مشاركة */}
          <button
            type="button"
            onClick={() => {
              if (onShareDoc) onShareDoc();
              onClose();
            }}
            className="w-full flex items-center justify-between p-2.5 hover:bg-indigo-50 hover:text-indigo-700 rounded-xl transition cursor-pointer text-right group"
          >
            <div className="flex items-center gap-2.5">
              <div className="p-1.5 rounded-lg bg-indigo-100 text-indigo-600 group-hover:bg-indigo-600 group-hover:text-white transition">
                <Share2 className="w-4 h-4" />
              </div>
              <span className="font-bold">مشاركة (واتساب، بلوتوث...)</span>
            </div>
            <span className="text-[10px] bg-indigo-100 text-indigo-800 px-2 py-0.5 rounded-md font-bold">مشاركة</span>
          </button>

          {/* 8. طباعة */}
          <button
            type="button"
            onClick={() => {
              if (onPrintDoc) onPrintDoc();
              onClose();
            }}
            className="w-full flex items-center justify-between p-2.5 hover:bg-slate-100 hover:text-slate-900 rounded-xl transition cursor-pointer text-right group"
          >
            <div className="flex items-center gap-2.5">
              <div className="p-1.5 rounded-lg bg-slate-200 text-slate-700 group-hover:bg-slate-700 group-hover:text-white transition">
                <Printer className="w-4 h-4" />
              </div>
              <span className="font-bold">طباعة المستند</span>
            </div>
            <span className="text-[10px] text-slate-400 font-mono">Ctrl+P</span>
          </button>

          {onResetStorage && (
            <button
              type="button"
              onClick={() => {
                onClose();
                onResetStorage();
              }}
              className="w-full flex items-center justify-between p-2.5 hover:bg-amber-50 hover:text-amber-700 rounded-xl transition cursor-pointer text-right group border border-transparent hover:border-amber-200"
            >
              <div className="flex items-center gap-2.5">
                <div className="p-1.5 rounded-lg bg-amber-100 text-amber-600 group-hover:bg-amber-600 group-hover:text-white transition">
                  <RotateCcw className="w-4 h-4" />
                </div>
                <span className="font-bold text-amber-700">إعادة ضبط ذاكرة التخزين المحلي (Reset Storage)</span>
              </div>
              <span className="text-[10px] bg-amber-100 text-amber-800 px-2 py-0.5 rounded-md font-mono font-bold">إصلاح</span>
            </button>
          )}

          {/* 9. خروج من التطبيق */}
          {onExitApp && (
            <button
              type="button"
              onClick={() => {
                onClose();
                onExitApp();
              }}
              className="w-full flex items-center justify-between p-2.5 hover:bg-rose-50 hover:text-rose-700 rounded-xl transition cursor-pointer text-right group border border-transparent hover:border-rose-200"
            >
              <div className="flex items-center gap-2.5">
                <div className="p-1.5 rounded-lg bg-rose-100 text-rose-600 group-hover:bg-rose-600 group-hover:text-white transition">
                  <LogOut className="w-4 h-4" />
                </div>
                <span className="font-bold text-rose-700">الخروج وإغلاق التطبيق</span>
              </div>
              <span className="text-[10px] bg-rose-100 text-rose-800 px-2 py-0.5 rounded-md font-mono font-bold">خروج 🚪</span>
            </button>
          )}

        </div>
      </div>
    </div>
  );
};
