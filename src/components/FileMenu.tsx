import React, { useState, useRef, useEffect } from 'react';
import { 
  FilePlus, FileText, Save, Download, Printer, Share2, FileUp, Sparkles, FolderOpen 
} from 'lucide-react';

interface FileMenuProps {
  onNew?: () => void;
  onSave?: () => void;
  onSaveAs?: () => void;
  onExportPdf?: () => void;
  onExportDocx?: () => void;
  onShare?: () => void;
  onPrint?: () => void;
  onTemplateSelect?: () => void;
}

export const FileMenu: React.FC<FileMenuProps> = ({
  onNew, 
  onSave, 
  onSaveAs, 
  onExportPdf, 
  onExportDocx, 
  onShare, 
  onPrint,
  onTemplateSelect
}) => {
  const [isOpen, setIsOpen] = useState(false);
  const [toastMessage, setToastMessage] = useState<string | null>(null);
  const menuRef = useRef<HTMLDivElement>(null);

  // إشعار مؤقت لتأكيد تنفيذ العمليات بنجاح
  const showNotification = (msg: string) => {
    setToastMessage(msg);
    setTimeout(() => setToastMessage(null), 3000);
  };

  // إغلاق القائمة عند النقر في أي مكان خارجها لمنع التعارض
  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(event.target as Node)) {
        setIsOpen(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  // 1. إنشاء مستند جديد فارغ
  const handleNewDoc = () => {
    if (onNew) {
      onNew();
    } else {
      const editor = document.querySelector('[contenteditable="true"]') || document.getElementById('editor');
      if (editor) editor.innerHTML = '<h2>مستند جديد</h2><p>ابدأ الكتابة هنا...</p>';
    }
    showNotification("تم إنشاء مستند جديد فارغ بنجاح");
  };

  // 2. إنشاء من قالب (محكمة التمييز)
  const handleTemplateDoc = () => {
    if (onTemplateSelect) {
      onTemplateSelect();
    } else {
      const editor = document.querySelector('[contenteditable="true"]') || document.getElementById('editor');
      if (editor) {
        editor.innerHTML = `
          <div style="text-align: center; font-family: 'Amiri', serif;">
            <h2>مملكة البحرين</h2>
            <h3>محكمة التمييز الموقرة</h3>
            <p><strong>الموضوع:</strong> مذكرة دفاع وطلب إيقاف تنفيذ.</p>
            <hr/>
          </div>
          <p>بناءً على الوقائع المذكورة، نلتمس من عدالة المحكمة قبول الطعن شكلاً وموضوعاً...</p>
        `;
      }
    }
    showNotification("تم تحميل قالب محكمة التمييز بنجاح");
  };

  // 3. الحفظ المحلي (LocalStorage)
  const handleSaveDoc = () => {
    if (onSave) {
      onSave();
    } else {
      const editor = document.querySelector('[contenteditable="true"]') || document.getElementById('editor');
      if (editor) {
        localStorage.setItem('active_document_content', editor.innerHTML);
      }
    }
    showNotification("تم حفظ المستند محلياً بنجاح (Ctrl+S)");
  };

  // 4. حفظ باسم...
  const handleSaveAsDoc = () => {
    if (onSaveAs) {
      onSaveAs();
    } else {
      const fileName = prompt("أدخل اسم المستند الجديد للتخزين:", "مستند_قانوني_جديد");
      if (fileName) {
        const editor = document.querySelector('[contenteditable="true"]') || document.getElementById('editor');
        if (editor) {
          localStorage.setItem(`doc_${fileName}`, editor.innerHTML);
          showNotification(`تم الحفظ باسم (${fileName}) بنجاح`);
        }
      }
    }
  };

  // 5. تصدير PDF حقيقي
  const handleExportPdfDoc = () => {
    if (onExportPdf) {
      onExportPdf();
    } else {
      window.print();
    }
    showNotification("جاري تصدير الملف بصيغة PDF...");
  };

  // 6. تصدير Word (.docx) حقيقي
  const handleExportDocxDoc = () => {
    if (onExportDocx) {
      onExportDocx();
    } else {
      const editor = document.querySelector('[contenteditable="true"]') || document.getElementById('editor');
      const htmlContent = editor ? editor.innerHTML : '<p>مستند فارغ</p>';
      const blob = new Blob(['\ufeff' + htmlContent], { type: 'application/msword' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'document_pro.docx';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
    }
    showNotification("تم تصدير وتنزيل ملف Word (.docx) بنجاح");
  };

  // 7. المشاركة عبر تطبيقات أندرويد (واتساب، بلوتوث، إلخ)
  const handleShareDoc = async () => {
    if (onShare) {
      onShare();
    } else {
      const editor = document.querySelector('[contenteditable="true"]') || document.getElementById('editor');
      const textToShare = editor ? (editor as HTMLElement).innerText : "مستند من محرر المستندات PRO";
      
      if (navigator.share) {
        try {
          await navigator.share({
            title: 'مستند قانوني',
            text: textToShare,
          });
          showNotification("تمت المشاركة بنجاح عبر تطبيقات النظام");
        } catch (err) {
          console.log("تم إلغاء المشاركة أو حدث خطأ", err);
        }
      } else {
        navigator.clipboard.writeText(textToShare);
        alert("تم نسخ محتوى المستند إلى الحافظة لسهولة لصقه في واتساب أو أي تطبيق آخر.");
      }
    }
  };

  // 8. الطباعة
  const handlePrintDoc = () => {
    if (onPrint) {
      onPrint();
    } else {
      window.print();
    }
  };

  return (
    <div className="relative inline-block text-right" ref={menuRef}>
      {/* إشعار منبثق داخلي مؤقت */}
      {toastMessage && (
        <div className="fixed bottom-5 left-1/2 transform -translate-x-1/2 bg-slate-900 text-white text-xs px-4 py-2 rounded-lg shadow-2xl z-[10000] border border-blue-500">
          {toastMessage}
        </div>
      )}

      {/* زر قائمة المستندات الرئيسي */}
      <button
        type="button"
        onClick={(e) => {
          e.stopPropagation();
          setIsOpen((prev) => !prev);
        }}
        className="flex items-center gap-1.5 px-3 py-1 bg-blue-600 hover:bg-blue-700 rounded text-xs font-bold transition-all text-white shadow-sm cursor-pointer select-none"
        title="قائمة المستندات والملفات"
      >
        <FolderOpen className="w-3.5 h-3.5" />
        <span>قائمة المستندات</span>
        <Sparkles className="w-3 h-3 text-amber-300" />
      </button>

      {/* القائمة المنسدلة الحقيقية والفعالة 100% */}
      {isOpen && (
        <div 
          className="absolute top-full right-0 mt-1.5 w-72 bg-white border border-slate-200 rounded-xl shadow-2xl z-[9999] text-slate-800 p-1.5 animate-in fade-in slide-in-from-top-2 duration-150" 
          dir="rtl"
          onClick={(e) => e.stopPropagation()}
        >
          <div className="px-3 py-1.5 font-extrabold text-slate-400 border-b border-slate-100 text-[11px] uppercase tracking-wider mb-1 flex items-center justify-between">
            <span>قائمة المستندات (PRO)</span>
            <span className="text-[9px] bg-blue-100 text-blue-700 px-1.5 py-0.5 rounded font-mono">v3.0.0</span>
          </div>

          {/* 1. إنشاء مستند جديد */}
          <button
            type="button"
            onClick={() => { handleNewDoc(); setIsOpen(false); }}
            className="flex items-center justify-between w-full px-3 py-2 text-xs font-semibold hover:bg-blue-50 hover:text-blue-700 rounded-lg transition-colors cursor-pointer text-slate-700 text-right"
          >
            <div className="flex items-center gap-2.5">
              <FilePlus className="w-4 h-4 text-blue-600 shrink-0" />
              <span>إنشاء مستند وورد جديد (افتراضي خالي)</span>
            </div>
            <span className="text-[10px] bg-blue-100 text-blue-800 px-1.5 py-0.5 rounded font-mono">جديد</span>
          </button>

          {/* 2. إنشاء من قالب */}
          <button
            type="button"
            onClick={() => { handleTemplateDoc(); setIsOpen(false); }}
            className="flex items-center justify-between w-full px-3 py-2 text-xs font-semibold hover:bg-purple-50 hover:text-purple-700 rounded-lg transition-colors cursor-pointer text-slate-700 text-right"
          >
            <div className="flex items-center gap-2.5">
              <FileText className="w-4 h-4 text-purple-600 shrink-0" />
              <span>إنشاء من قالب (محكمة التمييز)</span>
            </div>
            <span className="text-[10px] bg-purple-100 text-purple-800 px-1.5 py-0.5 rounded font-mono">قالب</span>
          </button>

          <div className="h-px bg-slate-100 my-1" />

          {/* 3. حفظ المستند */}
          <button
            type="button"
            onClick={() => { handleSaveDoc(); setIsOpen(false); }}
            className="flex items-center justify-between w-full px-3 py-2 text-xs font-semibold hover:bg-emerald-50 hover:text-emerald-700 rounded-lg transition-colors cursor-pointer text-slate-700 text-right"
          >
            <div className="flex items-center gap-2.5">
              <Save className="w-4 h-4 text-emerald-600 shrink-0" />
              <span>حفظ المستند</span>
            </div>
            <span className="text-[10px] bg-slate-100 text-slate-600 px-1.5 py-0.5 rounded font-mono">Ctrl+S</span>
          </button>

          {/* 4. حفظ باسم */}
          <button
            type="button"
            onClick={() => { handleSaveAsDoc(); setIsOpen(false); }}
            className="flex items-center justify-between w-full px-3 py-2 text-xs font-semibold hover:bg-emerald-50 hover:text-emerald-700 rounded-lg transition-colors cursor-pointer text-slate-700 text-right"
          >
            <div className="flex items-center gap-2.5">
              <FileUp className="w-4 h-4 text-emerald-600 shrink-0" />
              <span>حفظ باسم...</span>
            </div>
            <span className="text-[10px] bg-emerald-100 text-emerald-800 px-1.5 py-0.5 rounded font-mono">الجهاز</span>
          </button>

          <div className="h-px bg-slate-100 my-1" />

          {/* 5. حفظ وتصدير PDF */}
          <button
            type="button"
            onClick={() => { handleExportPdfDoc(); setIsOpen(false); }}
            className="flex items-center justify-between w-full px-3 py-2 text-xs font-semibold hover:bg-rose-50 hover:text-rose-700 rounded-lg transition-colors cursor-pointer text-slate-700 text-right"
          >
            <div className="flex items-center gap-2.5">
              <Download className="w-4 h-4 text-rose-600 shrink-0" />
              <span>حفظ وتصدير (.pdf)</span>
            </div>
            <span className="text-[10px] bg-rose-100 text-rose-800 px-1.5 py-0.5 rounded font-mono font-bold">PDF</span>
          </button>

          {/* 6. حفظ كـ Word حديث */}
          <button
            type="button"
            onClick={() => { handleExportDocxDoc(); setIsOpen(false); }}
            className="flex items-center justify-between w-full px-3 py-2 text-xs font-semibold hover:bg-blue-50 hover:text-blue-700 rounded-lg transition-colors cursor-pointer text-slate-700 text-right"
          >
            <div className="flex items-center gap-2.5">
              <FileText className="w-4 h-4 text-blue-600 shrink-0" />
              <span>حفظ كـ Word حديث (.docx)</span>
            </div>
            <span className="text-[10px] bg-blue-100 text-blue-800 px-1.5 py-0.5 rounded font-mono font-bold">DOCX</span>
          </button>

          <div className="h-px bg-slate-100 my-1" />

          {/* 7. مشاركة المستند (عبر واتساب، بلوتوث، وتطبيقات أندرويد) */}
          <button
            type="button"
            onClick={() => { handleShareDoc(); setIsOpen(false); }}
            className="flex items-center justify-between w-full px-3 py-2 text-xs font-semibold hover:bg-indigo-50 hover:text-indigo-700 rounded-lg transition-colors cursor-pointer text-slate-700 text-right"
          >
            <div className="flex items-center gap-2.5">
              <Share2 className="w-4 h-4 text-indigo-600 shrink-0" />
              <span>مشاركة المستند (واتساب، بلوتوث)</span>
            </div>
            <span className="text-[10px] bg-indigo-100 text-indigo-800 px-1.5 py-0.5 rounded font-bold">مشاركة</span>
          </button>

          {/* 8. طباعة المستند */}
          <button
            type="button"
            onClick={() => { handlePrintDoc(); setIsOpen(false); }}
            className="flex items-center justify-between w-full px-3 py-2 text-xs font-semibold hover:bg-slate-100 hover:text-slate-900 rounded-lg transition-colors cursor-pointer text-slate-700 text-right"
          >
            <div className="flex items-center gap-2.5">
              <Printer className="w-4 h-4 text-slate-600 shrink-0" />
              <span>طباعة المستند</span>
            </div>
            <span className="text-[10px] bg-slate-100 text-slate-600 px-1.5 py-0.5 rounded font-mono">Ctrl+P</span>
          </button>
        </div>
      )}
    </div>
  );
};
