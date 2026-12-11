import React, { useState } from 'react';
import { Hash, AlignCenter, AlignRight, AlignLeft, ArrowUp } from 'lucide-react';

export const SmartPageNumberingDropdown: React.FC = () => {
  const [position, setPosition] = useState<'bottom-center' | 'bottom-right' | 'bottom-left' | 'top-center'>('bottom-center');
  const [numberStyle, setNumberStyle] = useState<'arabic' | 'hindi'>('arabic');

  const applySmartPageNumbering = (pos: typeof position, style: typeof numberStyle) => {
    setPosition(pos);
    setNumberStyle(style);

    const pages = document.querySelectorAll('.document-page');
    const totalPages = pages.length;

    pages.forEach((page, index) => {
      let footer = page.querySelector('.smart-page-footer') as HTMLElement;
      if (!footer) {
        footer = document.createElement('div');
        footer.className = 'smart-page-footer';
        page.appendChild(footer);
      }

      // تحديد الموضع بناءً على اختيار المستخدم
      let cssAlignment = 'text-center; left: 0; right: 0;';
      if (pos === 'bottom-right') cssAlignment = 'text-right; right: 20mm; left: auto;';
      if (pos === 'bottom-left') cssAlignment = 'text-left; left: 20mm; right: auto;';
      if (pos === 'top-center') cssAlignment = 'text-center; top: 15mm; bottom: auto; left: 0; right: 0;';

      footer.style.cssText = `
        position: absolute;
        ${pos === 'top-center' ? 'top: 15mm;' : 'bottom: 15mm;'}
        ${cssAlignment}
        font-size: 12px;
        color: #475569;
        font-family: 'Traditional Arabic', serif;
        pointer-events: none;
        z-index: 10;
      `;

      // تحويل الأرقام إلى عربية أو هندية حسب الرغبة
      let pageNumStr = (index + 1).toString();
      let totalStr = totalPages.toString();

      if (style === 'hindi') {
        const arabicToHindiMap: { [key: string]: string } = {
          '0': '٠', '1': '١', '2': '٢', '3': '٣', '4': '٤',
          '5': '٥', '6': '٦', '7': '٧', '8': '٨', '9': '٩'
        };
        pageNumStr = pageNumStr.replace(/\d/g, (d) => arabicToHindiMap[d]);
        totalStr = totalStr.replace(/\d/g, (d) => arabicToHindiMap[d]);
      }

      footer.textContent = `صفحة ${pageNumStr} من ${totalStr}`;
    });
  };

  return (
    <div className="relative inline-block text-right direction-rtl select-none">
      <div className="p-2.5 bg-white border border-slate-300 rounded-xl shadow-lg min-w-[210px] text-xs font-sans">
        <div className="font-bold text-blue-700 mb-2 border-b pb-1.5 flex items-center gap-1.5">
          <Hash className="w-4 h-4 text-blue-600" />
          <span>ترقيم صفحات ذكي</span>
        </div>
        
        <div className="mb-2.5">
          <span className="text-slate-600 font-semibold block mb-1">الموضع:</span>
          <div className="grid grid-cols-2 gap-1">
            <button 
              type="button" 
              onClick={() => applySmartPageNumbering('bottom-right', numberStyle)} 
              className={`p-1.5 border rounded-lg text-right flex items-center gap-1 transition cursor-pointer ${position === 'bottom-right' ? 'bg-blue-50 border-blue-400 font-bold text-blue-900' : 'bg-slate-50 border-slate-200 hover:bg-slate-100 text-slate-700'}`}
            >
              <AlignRight className="w-3 h-3 text-blue-600" />
              <span>أسفل يمين</span>
            </button>
            <button 
              type="button" 
              onClick={() => applySmartPageNumbering('bottom-center', numberStyle)} 
              className={`p-1.5 border rounded-lg text-right flex items-center gap-1 transition cursor-pointer ${position === 'bottom-center' ? 'bg-blue-50 border-blue-400 font-bold text-blue-900' : 'bg-slate-50 border-slate-200 hover:bg-slate-100 text-slate-700'}`}
            >
              <AlignCenter className="w-3 h-3 text-blue-600" />
              <span>أسفل وسط</span>
            </button>
            <button 
              type="button" 
              onClick={() => applySmartPageNumbering('bottom-left', numberStyle)} 
              className={`p-1.5 border rounded-lg text-right flex items-center gap-1 transition cursor-pointer ${position === 'bottom-left' ? 'bg-blue-50 border-blue-400 font-bold text-blue-900' : 'bg-slate-50 border-slate-200 hover:bg-slate-100 text-slate-700'}`}
            >
              <AlignLeft className="w-3 h-3 text-blue-600" />
              <span>أسفل يسار</span>
            </button>
            <button 
              type="button" 
              onClick={() => applySmartPageNumbering('top-center', numberStyle)} 
              className={`p-1.5 border rounded-lg text-right flex items-center gap-1 transition cursor-pointer ${position === 'top-center' ? 'bg-blue-50 border-blue-400 font-bold text-blue-900' : 'bg-slate-50 border-slate-200 hover:bg-slate-100 text-slate-700'}`}
            >
              <ArrowUp className="w-3 h-3 text-blue-600" />
              <span>أعلى الصفحة</span>
            </button>
          </div>
        </div>

        <div>
          <span className="text-slate-600 font-semibold block mb-1">النمط:</span>
          <div className="flex gap-1">
            <button 
              type="button" 
              onClick={() => applySmartPageNumbering(position, 'arabic')} 
              className={`flex-1 p-1.5 border rounded-lg text-center font-bold transition cursor-pointer ${numberStyle === 'arabic' ? 'bg-blue-600 text-white border-blue-700 shadow-xs' : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'}`}
            >
              أرقام عربية (1, 2)
            </button>
            <button 
              type="button" 
              onClick={() => applySmartPageNumbering(position, 'hindi')} 
              className={`flex-1 p-1.5 border rounded-lg text-center font-bold transition cursor-pointer ${numberStyle === 'hindi' ? 'bg-blue-600 text-white border-blue-700 shadow-xs' : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'}`}
            >
              أرقام هندية (١, ٢)
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
