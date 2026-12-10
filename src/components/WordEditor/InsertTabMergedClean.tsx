import React, { useState, useRef, useEffect } from 'react';
import { 
  Shapes, Sigma, Minus, FileText, Stamp, Hash, Link2, ChevronDown 
} from 'lucide-react';

export const InsertTabMergedClean: React.FC = () => {
  const [activeDropdown, setActiveDropdown] = useState<string | null>(null);
  const containerRef = useRef<HTMLDivElement>(null);

  // إغلاق القوائم المنسدلة بأمان عند النقر في الخارج
  useEffect(() => {
    const handleOutsideClick = (e: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setActiveDropdown(null);
      }
    };
    document.addEventListener('mousedown', handleOutsideClick);
    return () => document.removeEventListener('mousedown', handleOutsideClick);
  }, []);

  // دالة الإدراج المباشر في حاوية المحرر النشطة
  const insertContentToEditor = (htmlContent: string) => {
    setActiveDropdown(null);
    const activePage = document.querySelector('.document-page:focus-within, .document-page');
    
    if (activePage) {
      const selection = window.getSelection();
      if (selection && selection.rangeCount > 0) {
        const range = selection.getRangeAt(0);
        const div = document.createElement('div');
        div.innerHTML = htmlContent;
        range.insertNode(div.firstChild!);
      } else {
        activePage.insertAdjacentHTML('beforeend', htmlContent);
      }
    } else {
      console.warn('لم يتم العثور على حاوية المحرر النشطة');
    }
  };

  const toggleDropdown = (name: string, e: React.MouseEvent) => {
    e.stopPropagation();
    setActiveDropdown(activeDropdown === name ? null : name);
  };

  return (
    <div 
      ref={containerRef} 
      className="flex items-center gap-1.5 overflow-x-auto px-2 bg-slate-50 border-b border-slate-200 text-xs relative select-none direction-rtl text-right shrink-0 insert-ribbon-container w-full"
      style={{ height: '0.7cm', minHeight: '0.7cm', maxHeight: '0.7cm', scrollbarWidth: 'none' }}
    >
      
      {/* 1. فهرس المحتويات (TOC) */}
      <button
        type="button"
        onClick={() => insertContentToEditor('<div class="toc-block font-bold my-2 p-3 bg-slate-50 border border-slate-200 rounded-md">📑 فهرس المحتويات</div>')}
        className="flex items-center gap-1 px-2 bg-white border border-slate-300 rounded hover:bg-slate-100 shrink-0 shadow-sm text-slate-700 cursor-pointer font-semibold"
        style={{ height: '0.58cm' }}
        title="إدراج فهرس المحتويات"
      >
        <FileText className="w-3.5 h-3.5 text-blue-600" />
        <span>فهرس (TOC)</span>
      </button>

      {/* 2. أختام وتصاديق */}
      <div className="relative shrink-0">
        <button
          type="button"
          onClick={(e) => toggleDropdown('stamps', e)}
          className="flex items-center gap-1 px-2 bg-white border border-slate-300 rounded hover:bg-slate-100 shadow-sm text-slate-700 cursor-pointer font-semibold"
          style={{ height: '0.58cm' }}
        >
          <Stamp className="w-3.5 h-3.5 text-amber-600" />
          <span>أختام وتصاديق</span>
          <ChevronDown className="w-3 h-3 text-slate-500" />
        </button>
        {activeDropdown === 'stamps' && (
          <div className="absolute top-full right-0 mt-1 bg-white border border-slate-300 rounded-md shadow-xl z-[99999] min-w-[170px] py-1 text-right direction-rtl">
            <div onClick={() => insertContentToEditor('<div style="text-align:center; font-weight:bold; margin:15px; padding:10px; border:2px dashed #b91c1c; border-radius:6px; color:#b91c1c; display:inline-block;">[ختم المحكمة الابتدائي]</div>')} className="px-3 py-1.5 text-xs hover:bg-slate-100 cursor-pointer text-slate-700">ختم المحكمة الابتدائي</div>
            <div onClick={() => insertContentToEditor('<div style="text-align:right; font-weight:bold; margin:15px; color:#1d4ed8;">[صورة طبق الأصل]</div>')} className="px-3 py-1.5 text-xs hover:bg-slate-100 cursor-pointer text-slate-700">صورة طبق الأصل</div>
            <div onClick={() => insertContentToEditor('<div style="text-align:center; font-weight:bold; margin:15px; padding:8px; border:2px solid #047857; color:#047857;">[تصديق الإدارة القانونية]</div>')} className="px-3 py-1.5 text-xs hover:bg-slate-100 cursor-pointer text-slate-700">تصديق الإدارة القانونية</div>
          </div>
        )}
      </div>

      {/* 3. أشكال ورسوم */}
      <div className="relative shrink-0">
        <button
          type="button"
          onClick={(e) => toggleDropdown('shapes', e)}
          className="flex items-center gap-1 px-2 bg-white border border-slate-300 rounded hover:bg-slate-100 shadow-sm text-slate-700 cursor-pointer font-semibold"
          style={{ height: '0.58cm' }}
        >
          <Shapes className="w-3.5 h-3.5 text-blue-600" />
          <span>أشكال</span>
          <ChevronDown className="w-3 h-3 text-slate-500" />
        </button>
        {activeDropdown === 'shapes' && (
          <div className="absolute top-full right-0 mt-1 bg-white border border-slate-300 rounded-xl shadow-2xl z-[99999] w-72 p-3 text-right direction-rtl space-y-3">
            <div className="font-bold text-xs text-slate-800 border-b pb-1.5 flex items-center justify-between">
              <span>إدراج أشكال أساسية وخطوط</span>
              <span className="text-[10px] text-blue-600 bg-blue-50 px-1.5 py-0.5 rounded">Word 2026</span>
            </div>

            <div className="space-y-1.5">
              <div className="text-[11px] font-bold text-slate-500">الأشكال الأساسية:</div>
              <div className="grid grid-cols-3 gap-1.5">
                <button
                  type="button"
                  onClick={() => insertContentToEditor('<div contenteditable="true" dir="rtl" style="direction:rtl; text-align:right; background:#eff6ff; border:2px solid #2563eb; border-radius:6px; padding:12px; margin:12px 0; min-height:50px; box-shadow:0 2px 6px rgba(0,0,0,0.06);">مستطيل أساسي</div>')}
                  className="px-2 py-1.5 bg-slate-50 hover:bg-blue-50 hover:border-blue-300 border border-slate-200 rounded text-xs text-slate-700 font-medium transition text-center cursor-pointer"
                >
                  مستطيل
                </button>
                <button
                  type="button"
                  onClick={() => insertContentToEditor('<div contenteditable="true" dir="rtl" style="direction:rtl; text-align:right; background:#f0fdf4; border:2px solid #16a34a; border-radius:16px; padding:12px; margin:12px 0; min-height:50px; box-shadow:0 2px 6px rgba(0,0,0,0.06);">مستطيل دائرى الزوايا</div>')}
                  className="px-2 py-1.5 bg-slate-50 hover:bg-emerald-50 hover:border-emerald-300 border border-slate-200 rounded text-xs text-slate-700 font-medium transition text-center cursor-pointer"
                >
                  زوايا دائرية
                </button>
                <button
                  type="button"
                  onClick={() => insertContentToEditor('<div contenteditable="true" dir="rtl" style="direction:rtl; text-align:center; background:#faf5ff; border:2px solid #9333ea; border-radius:9999px; padding:20px; margin:15px auto; width:160px; height:160px; display:flex; align-items:center; justify-content:center; box-shadow:0 2px 6px rgba(0,0,0,0.06);">دائرة / بيضاوي</div>')}
                  className="px-2 py-1.5 bg-slate-50 hover:bg-purple-50 hover:border-purple-300 border border-slate-200 rounded text-xs text-slate-700 font-medium transition text-center cursor-pointer"
                >
                  دائرة
                </button>
                <button
                  type="button"
                  onClick={() => insertContentToEditor('<div contenteditable="true" dir="rtl" style="direction:rtl; text-align:right; background:#fff7ed; border:2px dashed #ea580c; border-radius:8px; padding:14px; margin:12px 0; min-height:50px; box-shadow:0 2px 6px rgba(0,0,0,0.06);">إطار نصي توضيحي</div>')}
                  className="px-2 py-1.5 bg-slate-50 hover:bg-orange-50 hover:border-orange-300 border border-slate-200 rounded text-xs text-slate-700 font-medium transition text-center cursor-pointer"
                >
                  إطار نصي
                </button>
                <button
                  type="button"
                  onClick={() => insertContentToEditor('<div contenteditable="true" dir="rtl" style="direction:rtl; text-align:right; background:#fef2f2; border-right:4px solid #dc2626; border-top:1px solid #fee2e2; border-bottom:1px solid #fee2e2; border-left:1px solid #fee2e2; padding:12px; margin:12px 0; border-radius:4px; box-shadow:0 2px 4px rgba(0,0,0,0.04);"><strong>ملاحظة قانونية هامّة:</strong> أدخل النص هنا...</div>')}
                  className="px-2 py-1.5 bg-slate-50 hover:bg-rose-50 hover:border-rose-300 border border-slate-200 rounded text-xs text-slate-700 font-medium transition text-center cursor-pointer"
                >
                  مربع ملاحظات
                </button>
                <button
                  type="button"
                  onClick={() => insertContentToEditor('<div contenteditable="true" dir="rtl" style="direction:rtl; text-align:center; background:#1e293b; color:#ffffff; border:2px solid #0f172a; border-radius:8px; padding:14px; margin:12px 0; box-shadow:0 4px 12px rgba(0,0,0,0.15);">شكل داكن بارز</div>')}
                  className="px-2 py-1.5 bg-slate-50 hover:bg-slate-800 hover:text-white border border-slate-200 rounded text-xs text-slate-700 font-medium transition text-center cursor-pointer"
                >
                  شكل داكن
                </button>
              </div>
            </div>

            <div className="space-y-1.5 pt-1 border-t">
              <div className="text-[11px] font-bold text-slate-500">الخطوط والأسهم الفاصلة:</div>
              <div className="grid grid-cols-2 gap-1.5">
                <button
                  type="button"
                  onClick={() => insertContentToEditor('<hr style="border: 0; height: 2px; background: #2563eb; margin: 16px 0;" />')}
                  className="px-2.5 py-1.5 bg-slate-50 hover:bg-blue-50 border border-slate-200 rounded text-xs text-slate-700 font-medium transition flex items-center justify-center gap-1.5 cursor-pointer"
                >
                  <span className="w-4 h-0.5 bg-blue-600"></span>
                  <span>خط مستقيم</span>
                </button>
                <button
                  type="button"
                  onClick={() => insertContentToEditor('<div style="text-align:center; color:#2563eb; font-weight:bold; margin:16px 0; font-size:16px; letter-spacing:4px;">⟶ ⟶ ⟶ ⟶ ⟶</div>')}
                  className="px-2.5 py-1.5 bg-slate-50 hover:bg-blue-50 border border-slate-200 rounded text-xs text-slate-700 font-medium transition flex items-center justify-center gap-1.5 cursor-pointer"
                >
                  <span>سهم متصل (⟶)</span>
                </button>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* 4. رموز خاصة */}
      <div className="relative shrink-0">
        <button
          type="button"
          onClick={(e) => toggleDropdown('symbols', e)}
          className="flex items-center gap-1 px-2 bg-white border border-slate-300 rounded hover:bg-slate-100 shadow-sm text-slate-700 cursor-pointer font-semibold"
          style={{ height: '0.58cm' }}
        >
          <Sigma className="w-3.5 h-3.5 text-indigo-600" />
          <span>رموز خاصة</span>
          <ChevronDown className="w-3 h-3 text-slate-500" />
        </button>
        {activeDropdown === 'symbols' && (
          <div className="absolute top-full right-0 mt-1 bg-white border border-slate-300 rounded-md shadow-xl z-[99999] min-w-[160px] py-1 text-right direction-rtl">
            <div onClick={() => insertContentToEditor(' © ')} className="px-3 py-1.5 text-xs hover:bg-slate-100 cursor-pointer text-slate-700">حقوق النشر (©)</div>
            <div onClick={() => insertContentToEditor(' ® ')} className="px-3 py-1.5 text-xs hover:bg-slate-100 cursor-pointer text-slate-700">علامة مسجلة (®)</div>
            <div onClick={() => insertContentToEditor(' ™ ')} className="px-3 py-1.5 text-xs hover:bg-slate-100 cursor-pointer text-slate-700">علامة تجارية (™)</div>
            <div onClick={() => insertContentToEditor(' § ')} className="px-3 py-1.5 text-xs hover:bg-slate-100 cursor-pointer text-slate-700">رمز قانوني (§)</div>
            <div onClick={() => insertContentToEditor(' ⚖️ ')} className="px-3 py-1.5 text-xs hover:bg-slate-100 cursor-pointer text-slate-700">ميزان العدالة (⚖️)</div>
          </div>
        )}
      </div>

      {/* 5. خط فاصل */}
      <button
        type="button"
        onClick={() => insertContentToEditor('<hr style="border: 1px solid #94a3b8; margin: 15px 0;" />')}
        className="flex items-center gap-1 px-2 bg-white border border-slate-300 rounded hover:bg-slate-100 shrink-0 shadow-sm text-slate-700 cursor-pointer font-semibold"
        style={{ height: '0.58cm' }}
        title="إدراج خط أفقي فاصل"
      >
        <Minus className="w-3.5 h-3.5 text-slate-600" />
        <span>خط فاصل</span>
      </button>

      {/* 6. رأس وتذييل */}
      <button
        type="button"
        onClick={() => insertContentToEditor('<div style="font-size:10px; color:#64748b; border-bottom:1px solid #e2e8f0; margin-bottom:10px; text-align:center;">رأس المستند الرسمي</div>')}
        className="flex items-center gap-1 px-2 bg-white border border-slate-300 rounded hover:bg-slate-100 shrink-0 shadow-sm text-slate-700 cursor-pointer font-semibold"
        style={{ height: '0.58cm' }}
        title="إدراج رأس وتذييل"
      >
        <FileText className="w-3.5 h-3.5 text-slate-600" />
        <span>رأس وتذييل</span>
      </button>

      {/* 7. ترقيم الصفحات */}
      <button
        type="button"
        onClick={() => insertContentToEditor('<div class="page-footer-number" style="text-align:center; font-size:12px; color:#64748b; margin-top:20px;">صفحة جديدة</div>')}
        className="flex items-center gap-1 px-2 bg-white border border-slate-300 rounded hover:bg-slate-100 shrink-0 shadow-sm text-slate-700 cursor-pointer font-semibold"
        style={{ height: '0.58cm' }}
        title="إدراج ترقيم تذييل الصفحة"
      >
        <Hash className="w-3.5 h-3.5 text-slate-600" />
        <span>ترقيم</span>
      </button>

      {/* 8. رابط تشعبي */}
      <button
        type="button"
        onClick={() => {
          const url = prompt('أدخل رابط الـ URL:', 'https://');
          if (url) insertContentToEditor(`<a href="${url}" target="_blank" style="color:#2563eb; text-decoration:underline;">رابط مستند</a>`);
        }}
        className="flex items-center gap-1 px-2 bg-white border border-slate-300 rounded hover:bg-slate-100 shrink-0 shadow-sm text-slate-700 cursor-pointer font-semibold"
        style={{ height: '0.58cm' }}
        title="إدراج رابط تشعبي"
      >
        <Link2 className="w-3.5 h-3.5 text-blue-600" />
        <span>رابط</span>
      </button>

    </div>
  );
};
