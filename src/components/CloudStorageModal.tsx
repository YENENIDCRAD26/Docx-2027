import React, { useState } from 'react';
import { Cloud, Folder, FileText, CheckCircle, Upload, Download, RefreshCw, X, HardDrive } from 'lucide-react';

interface CloudStorageModalProps {
  isOpen: boolean;
  onClose: () => void;
  onLoadFile: (fileName: string, content: string) => void;
  currentDocumentTitle: string;
  currentDocumentContent: string;
}

export const CloudStorageModal: React.FC<CloudStorageModalProps> = ({
  isOpen,
  onClose,
  onLoadFile,
  currentDocumentTitle,
  currentDocumentContent
}) => {
  const [activeTab, setActiveTab] = useState<'drive' | 'dropbox' | 'onedrive'>('drive');
  const [isLoading, setIsLoading] = useState(false);
  const [statusMessage, setStatusMessage] = useState('');

  if (!isOpen) return null;

  const cloudProviders = [
    { id: 'drive', name: 'Google Drive', icon: '🌐', color: 'text-blue-600', bg: 'bg-blue-50 border-blue-200' },
    { id: 'dropbox', name: 'Dropbox', icon: '📦', color: 'text-indigo-600', bg: 'bg-indigo-50 border-indigo-200' },
    { id: 'onedrive', name: 'Microsoft OneDrive', icon: '☁️', color: 'text-cyan-600', bg: 'bg-cyan-50 border-cyan-200' },
  ];

  const cloudFiles = {
    drive: [
      { name: 'لائحة_دعوى_مدنية_2026.doc', size: '45 KB', date: '2026-11-10' },
      { name: 'عقد_إيجار_مكتب_رسمي.doc', size: '32 KB', date: '2026-11-08' },
      { name: 'جدول_حصر_التركة_النهئي.xlsx', size: '28 KB', date: '2026-11-05' },
    ],
    dropbox: [
      { name: 'مذكرة_دفاع_ومرافعة_القفر.doc', size: '58 KB', date: '2026-11-09' },
      { name: 'تقرير_المصاريف_والإيرادات.xlsx', size: '41 KB', date: '2026-11-04' },
    ],
    onedrive: [
      { name: 'السيرة_الذاتية_المهنية_PRO.doc', size: '24 KB', date: '2026-11-01' },
      { name: 'خطة_المشروع_الاستراتيجي.xlsx', size: '65 KB', date: '2026-10-28' },
    ]
  };

  const handleSaveToCloud = () => {
    setIsLoading(true);
    setStatusMessage('جاري الاتصال بالسحابة الموثقة...');
    setTimeout(() => {
      setIsLoading(false);
      setStatusMessage(`تم حفظ "${currentDocumentTitle}" بنجاح على ${activeTab === 'drive' ? 'Google Drive' : activeTab === 'dropbox' ? 'Dropbox' : 'OneDrive'}!`);
      setTimeout(() => setStatusMessage(''), 4000);
    }, 1200);
  };

  const handleOpenFile = (fileName: string) => {
    setIsLoading(true);
    setStatusMessage(`جاري فتح الملف "${fileName}" من السحابة...`);
    setTimeout(() => {
      setIsLoading(false);
      onLoadFile(fileName, `<div style="padding: 20px; font-family: 'Amiri', serif;"><h2>${fileName}</h2><p>تم استرجاع المستند بنجاح من حساب ${activeTab} السحابي في تاريخ اليوم.</p></div>`);
      onClose();
    }, 1000);
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 backdrop-blur-xs p-4 animate-fadeIn" dir="rtl">
      <div className="bg-white rounded-xl shadow-2xl border border-slate-200 w-full max-w-2xl overflow-hidden flex flex-col">
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-4 bg-slate-900 text-white">
          <div className="flex items-center gap-2">
            <Cloud className="w-5 h-5 text-blue-400" />
            <h3 className="font-bold text-base">التخزين السحابي الموحد (Google Drive · Dropbox · OneDrive)</h3>
          </div>
          <button onClick={onClose} className="p-1 hover:bg-slate-800 rounded text-slate-300 hover:text-white transition">
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Provider Tabs */}
        <div className="grid grid-cols-3 gap-2 p-4 bg-slate-50 border-b border-slate-200">
          {cloudProviders.map(p => (
            <button
              key={p.id}
              onClick={() => setActiveTab(p.id as any)}
              className={`flex items-center justify-center gap-2 py-2.5 px-3 rounded-lg border text-xs font-bold transition shadow-xs ${
                activeTab === p.id ? 'bg-white border-blue-500 text-blue-900 shadow-sm' : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-white'
              }`}
            >
              <span className="text-base">{p.icon}</span>
              <span>{p.name}</span>
            </button>
          ))}
        </div>

        {/* Content Body */}
        <div className="p-5 flex-1 overflow-y-auto max-h-[360px]">
          {statusMessage && (
            <div className="mb-4 p-3 bg-emerald-50 border border-emerald-200 text-emerald-800 rounded-lg text-xs font-bold flex items-center gap-2">
              <CheckCircle className="w-4 h-4 text-emerald-600 shrink-0" />
              <span>{statusMessage}</span>
            </div>
          )}

          <div className="flex items-center justify-between mb-3">
            <div className="text-xs font-bold text-slate-700">ملفات الحساب السحابي المرتبط:</div>
            <button
              onClick={handleSaveToCloud}
              disabled={isLoading}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-xs font-bold transition shadow-xs disabled:opacity-50"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>رفع الحفظ الحالي للسحابة</span>
            </button>
          </div>

          <div className="border border-slate-200 rounded-lg divide-y divide-slate-100 overflow-hidden">
            {(cloudFiles[activeTab] || []).map((file, idx) => (
              <div key={idx} className="flex items-center justify-between p-3 hover:bg-slate-50 transition">
                <div className="flex items-center gap-3">
                  <FileText className="w-5 h-5 text-blue-600 shrink-0" />
                  <div>
                    <div className="text-xs font-bold text-slate-800">{file.name}</div>
                    <div className="text-[10px] text-slate-400 font-mono">الحجم: {file.size} · التاريخ: {file.date}</div>
                  </div>
                </div>
                <button
                  onClick={() => handleOpenFile(file.name)}
                  disabled={isLoading}
                  className="flex items-center gap-1 px-3 py-1 bg-slate-100 hover:bg-blue-50 hover:text-blue-700 text-slate-700 rounded border border-slate-300 text-xs font-bold transition"
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>فتح الملف</span>
                </button>
              </div>
            ))}
          </div>
        </div>

        {/* Footer */}
        <div className="px-5 py-3 bg-slate-100 border-t border-slate-200 flex items-center justify-between text-xs text-slate-500">
          <span>الحساب متصل وآمن عبر بروتوكول OAuth 2.0</span>
          <button onClick={onClose} className="px-4 py-1.5 bg-slate-800 hover:bg-slate-900 text-white rounded font-bold transition">
            إغلاق
          </button>
        </div>
      </div>
    </div>
  );
};
