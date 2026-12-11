import React, { useState } from 'react';
import { FileText, Eye, EyeOff } from 'lucide-react';

interface HeaderFooterManagerProps {
  headerText: string;
  footerText: string;
  onHeaderChange: (text: string) => void;
  onFooterChange: (text: string) => void;
  isHeaderVisible: boolean;
  isFooterVisible: boolean;
  onToggleHeader: () => void;
  onToggleFooter: () => void;
}

export const HeaderFooterEditor: React.FC<HeaderFooterManagerProps> = ({
  headerText,
  footerText,
  onHeaderChange,
  onFooterChange,
  isHeaderVisible,
  isFooterVisible,
  onToggleHeader,
  onToggleFooter,
}) => {
  return (
    <div className="flex flex-wrap items-center justify-between gap-2 bg-slate-800 px-3 py-1.5 border-b border-slate-700 text-xs text-slate-200" dir="rtl">
      
      {/* تحكم رأس الصفحة */}
      <div className="flex items-center gap-2 bg-slate-900 px-2.5 py-1 rounded-md border border-slate-700">
        <button
          type="button"
          onClick={onToggleHeader}
          className={`flex items-center gap-1 px-2 py-0.5 rounded text-[11px] font-bold transition cursor-pointer ${
            isHeaderVisible ? 'bg-blue-600 text-white' : 'bg-slate-800 text-slate-400 hover:text-white'
          }`}
        >
          {isHeaderVisible ? <Eye className="w-3.5 h-3.5" /> : <EyeOff className="w-3.5 h-3.5" />}
          <span>رأس الصفحة: {isHeaderVisible ? 'ظاهر' : 'مخفي'}</span>
        </button>
        {isHeaderVisible && (
          <input
            type="text"
            value={headerText}
            onChange={(e) => onHeaderChange(e.target.value)}
            placeholder="اكتب نص رأس الصفحة (مثلاً العنوان أو التاريخ)..."
            className="bg-slate-800 text-slate-100 px-2 py-0.5 rounded text-xs outline-none border border-slate-600 w-48 focus:border-blue-500"
          />
        )}
      </div>

      {/* تحكم تذييل الصفحة */}
      <div className="flex items-center gap-2 bg-slate-900 px-2.5 py-1 rounded-md border border-slate-700">
        <button
          type="button"
          onClick={onToggleFooter}
          className={`flex items-center gap-1 px-2 py-0.5 rounded text-[11px] font-bold transition cursor-pointer ${
            isFooterVisible ? 'bg-blue-600 text-white' : 'bg-slate-800 text-slate-400 hover:text-white'
          }`}
        >
          {isFooterVisible ? <Eye className="w-3.5 h-3.5" /> : <EyeOff className="w-3.5 h-3.5" />}
          <span>تذييل الصفحة: {isFooterVisible ? 'ظاهر' : 'مخفي'}</span>
        </button>
        {isFooterVisible && (
          <input
            type="text"
            value={footerText}
            onChange={(e) => onFooterChange(e.target.value)}
            placeholder="اكتب نص التذييل (مثلاً رقم الصفحة أو اسم المؤلف)..."
            className="bg-slate-800 text-slate-100 px-2 py-0.5 rounded text-xs outline-none border border-slate-600 w-48 focus:border-blue-500"
          />
        )}
      </div>

    </div>
  );
};

export const A4DocumentSheet: React.FC<{
  headerText: string;
  footerText: string;
  isHeaderVisible: boolean;
  isFooterVisible: boolean;
  pageNumber: number;
  totalPages: number;
  children: React.ReactNode;
}> = ({
  headerText,
  footerText,
  isHeaderVisible,
  isFooterVisible,
  pageNumber,
  totalPages,
  children,
}) => {
  return (
    <div 
      className="bg-white text-slate-900 shadow-2xl rounded-sm relative flex flex-col justify-between a4-page-container"
      style={{
        width: '794px',
        minHeight: '1123px',
        boxSizing: 'border-box',
      }}
    >
      {/* 📄 رأس الصفحة (Header) */}
      {isHeaderVisible && (
        <div className="absolute top-4 left-10 right-10 pb-2 border-b border-slate-200 text-slate-400 text-[11px] flex justify-between items-center select-none">
          <span>{headerText || 'مستند رسمي - Word 2026'}</span>
          <span>صفحة {pageNumber}</span>
        </div>
      )}

      {/* 📝 محتوى المستند الأساسي */}
      <div className="flex-1 my-auto outline-none" contentEditable={true}>
        {children}
      </div>

      {/* 📄 تذييل الصفحة (Footer) */}
      {isFooterVisible && (
        <div className="absolute bottom-4 left-10 right-10 pt-2 border-t border-slate-200 text-slate-400 text-[11px] flex justify-between items-center select-none">
          <span>{footerText || 'جميع الحقوق محفوظة'}</span>
          <span>{pageNumber} من {totalPages}</span>
        </div>
      )}
    </div>
  );
};
