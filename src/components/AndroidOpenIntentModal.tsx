import React from 'react';
import {
  X,
  FileText,
  Table as TableIcon,
  Eye,
  Edit3,
  ShieldCheck,
  Smartphone,
  Image as ImageIcon,
  Code2,
} from 'lucide-react';

interface AndroidOpenIntentModalProps {
  isOpen: boolean;
  onClose: () => void;
  fileName: string;
  fileSize?: number;
  mode: 'word' | 'excel' | 'pdf' | 'image';
  onChooseReadMode: () => void;
  onChooseEditMode: () => void;
}

export const AndroidOpenIntentModal: React.FC<AndroidOpenIntentModalProps> = ({
  isOpen,
  onClose,
  fileName,
  fileSize,
  mode,
  onChooseReadMode,
  onChooseEditMode,
}) => {
  if (!isOpen) return null;

  const decodedFileName = (() => {
    try {
      return decodeURIComponent((fileName || '').replace(/\+/g, ' '));
    } catch {
      return fileName || 'مستند';
    }
  })();

  const formatFileSize = (bytes?: number) => {
    if (!bytes) return 'مستند أوفيس';
    if (bytes < 1024) return `${bytes} بايت`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} ك.بايت`;
    return `${(bytes / (1024 * 1024)).toFixed(1)} م.بايت`;
  };

  const getFormatBadge = () => {
    const ext = decodedFileName.split('.').pop()?.toLowerCase() || '';
    if (['png', 'jpg', 'jpeg', 'webp', 'gif'].includes(ext) || mode === 'image') {
      return {
        label: 'ملف صورة (Image)',
        color: 'bg-purple-100 text-purple-800 border-purple-200',
        icon: <ImageIcon className="w-5 h-5 text-purple-600" />,
        headerBg: 'bg-gradient-to-r from-purple-600 to-indigo-600',
      };
    }
    if (['html', 'htm'].includes(ext)) {
      return {
        label: 'صفحة ويب / مستند HTML',
        color: 'bg-amber-100 text-amber-800 border-amber-200',
        icon: <Code2 className="w-5 h-5 text-amber-600" />,
        headerBg: 'bg-gradient-to-r from-amber-600 to-orange-600',
      };
    }
    if (ext === 'txt') {
      return {
        label: 'ملف نصي (Plain Text)',
        color: 'bg-slate-100 text-slate-800 border-slate-200',
        icon: <FileText className="w-5 h-5 text-slate-600" />,
        headerBg: 'bg-gradient-to-r from-slate-700 to-slate-800',
      };
    }
    if (['xlsx', 'xls', 'xlsb', 'csv'].includes(ext) || mode === 'excel') {
      return {
        label: 'جدول بيانات إكسل (Excel Sheet)',
        color: 'bg-emerald-100 text-emerald-800 border-emerald-200',
        icon: <TableIcon className="w-5 h-5 text-emerald-600" />,
        headerBg: 'bg-gradient-to-r from-emerald-600 to-teal-600',
      };
    }
    if (ext === 'pdf' || mode === 'pdf') {
      return {
        label: 'مستند بي دي إف (PDF Document)',
        color: 'bg-rose-100 text-rose-800 border-rose-200',
        icon: <FileText className="w-5 h-5 text-rose-600" />,
        headerBg: 'bg-gradient-to-r from-rose-600 to-red-600',
      };
    }
    return {
      label: 'مستند وورد (Word Document)',
      color: 'bg-blue-100 text-blue-800 border-blue-200',
      icon: <FileText className="w-5 h-5 text-blue-600" />,
      headerBg: 'bg-gradient-to-r from-blue-600 to-indigo-600',
    };
  };

  const badge = getFormatBadge();

  return (
    <div className="fixed inset-0 z-[300] flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm animate-in fade-in duration-200 font-sans" dir="rtl">
      <div className="w-full max-w-md rounded-2xl bg-white shadow-2xl border border-slate-200 overflow-hidden text-right animate-in zoom-in-95 duration-200">
        {/* Header */}
        <div className={`p-4 text-white flex items-center justify-between ${badge.headerBg}`}>
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-white/20 backdrop-blur-md flex items-center justify-center shrink-0">
              <Smartphone className="w-5 h-5 text-white" />
            </div>
            <div>
              <h3 className="text-sm font-bold flex items-center gap-1.5">
                <span>فتح ملف من أندرويد</span>
                <span className="text-[10px] bg-white/20 px-2 py-0.5 rounded-full font-mono">Open Intent</span>
              </h3>
              <p className="text-[11px] text-white/80">تم استلام الملف عبر التطبيق الافتراضي بنجاح</p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="p-1 rounded-lg text-white/70 hover:text-white hover:bg-white/10 transition-colors cursor-pointer"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* File Details Card */}
        <div className="p-5 space-y-4">
          <div className="bg-slate-50 border border-slate-200 rounded-xl p-3.5 flex items-center gap-3">
            <div className="p-2.5 bg-white rounded-lg border border-slate-200 shadow-xs shrink-0">
              {badge.icon}
            </div>
            <div className="flex-1 min-w-0">
              <h4 className="text-xs font-bold text-slate-800 truncate" title={decodedFileName}>
                {decodedFileName}
              </h4>
              <div className="flex items-center gap-2 mt-1">
                <span className={`text-[9.5px] font-bold px-2 py-0.5 rounded-full border ${badge.color}`}>
                  {badge.label}
                </span>
                <span className="text-[10px] text-slate-500 font-mono">
                  {formatFileSize(fileSize)}
                </span>
              </div>
            </div>
          </div>

          <div className="space-y-1 text-xs text-slate-600">
            <p className="font-bold text-slate-800">اختر طريقة العرض المطلوبة للبدء:</p>
            <p className="text-[11px] text-slate-500">
              يمكنك قراءة الملف في وضع الاستعراض المحمي أو الانتقال مباشرة لمحرر Mazen Docs PRO للتعديل.
            </p>
          </div>

          {/* Action Choice Buttons */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 pt-1">
            <button
              type="button"
              onClick={onChooseReadMode}
              className="group p-3 rounded-xl border border-slate-200 bg-white hover:border-blue-500 hover:bg-blue-50/60 transition-all text-right cursor-pointer flex flex-col justify-between"
            >
              <div className="flex items-center justify-between mb-1.5">
                <span className="text-xs font-bold text-slate-800 group-hover:text-blue-900 flex items-center gap-1.5">
                  <Eye className="w-4 h-4 text-blue-600" />
                  <span>استعراض وقراءة 👁️</span>
                </span>
                <span className="text-[9px] bg-slate-100 text-slate-600 px-1.5 py-0.5 rounded font-bold">
                  سريع
                </span>
              </div>
              <p className="text-[10px] text-slate-500 leading-tight">
                فتح الملف في وضع القراءة المعاينة بدون التعديل على البيانات
              </p>
            </button>

            <button
              type="button"
              onClick={onChooseEditMode}
              className="group p-3 rounded-xl border border-emerald-300 bg-emerald-50/50 hover:bg-emerald-600 hover:text-white transition-all text-right cursor-pointer flex flex-col justify-between shadow-2xs"
            >
              <div className="flex items-center justify-between mb-1.5">
                <span className="text-xs font-bold text-emerald-950 group-hover:text-white flex items-center gap-1.5">
                  <Edit3 className="w-4 h-4 text-emerald-700 group-hover:text-white" />
                  <span>فتح للتعديل والتحرير ✏️</span>
                </span>
                <span className="text-[9px] bg-emerald-200 text-emerald-900 group-hover:bg-emerald-700 group-hover:text-white px-1.5 py-0.5 rounded font-bold">
                  محرر كامل
                </span>
              </div>
              <p className="text-[10px] text-emerald-800 group-hover:text-emerald-100 leading-tight">
                استيراد كامل التنسيقات والفتح المباشر في محرر Mazen Docs PRO
              </p>
            </button>
          </div>
        </div>

        {/* Footer info */}
        <div className="bg-slate-50 border-t border-slate-100 px-5 py-2.5 flex items-center justify-between text-[10px] text-slate-500">
          <span className="flex items-center gap-1 text-slate-600 font-medium">
            <ShieldCheck className="w-3.5 h-3.5 text-emerald-600" />
            <span>معالجة آمنة ومحلية 100% داخل أندرويد</span>
          </span>
          <button
            onClick={onClose}
            className="text-slate-400 hover:text-slate-600 cursor-pointer"
          >
            إلغاء
          </button>
        </div>
      </div>
    </div>
  );
};
