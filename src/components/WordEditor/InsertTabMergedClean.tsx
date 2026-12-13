import React, { useState, useRef, useEffect } from 'react';
import {
  Shapes,
  Sigma,
  Minus,
  FileText,
  Stamp,
  Hash,
  Link2,
  ChevronDown,
} from 'lucide-react';
import { ShapeGalleryPanel } from './ShapeGalleryPanel';
import type { ShapeCatalogItem } from '../../utils/shapeCatalog';

interface InsertTabMergedCleanProps {
  onInsertContent?: (html: string) => void;
  onInsertShapeHtml?: (html: string, item?: ShapeCatalogItem) => void;
  onBeforeOpenShapes?: () => void;
}

export const InsertTabMergedClean: React.FC<InsertTabMergedCleanProps> = ({
  onInsertContent,
  onInsertShapeHtml,
  onBeforeOpenShapes,
}) => {
  const [activeDropdown, setActiveDropdown] = useState<string | null>(null);
  const [shapesMenuCoords, setShapesMenuCoords] = useState<{ top?: number; bottom?: number; right: number }>({
    top: 64,
    right: 12,
  });
  const containerRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const handleOutsideClick = (e: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setActiveDropdown(null);
      }
    };
    document.addEventListener('mousedown', handleOutsideClick);
    return () => document.removeEventListener('mousedown', handleOutsideClick);
  }, []);

  const insertContentToEditor = (htmlContent: string) => {
    setActiveDropdown(null);
    if (onInsertContent) {
      onInsertContent(htmlContent);
      return;
    }

    const activePage =
      (document.querySelector('[data-word-target="body"]:focus-within') as HTMLElement | null) ||
      (document.querySelector('[data-word-target="body"]') as HTMLElement | null);

    if (activePage) {
      const flowRoot = (activePage.querySelector('.word-page-flow-root') as HTMLElement | null) || activePage;
      const selection = window.getSelection();
      if (selection && selection.rangeCount > 0 && activePage.contains(selection.anchorNode)) {
        const range = selection.getRangeAt(0);
        const temp = document.createElement('div');
        temp.innerHTML = htmlContent;
        const frag = document.createDocumentFragment();
        while (temp.firstChild) {
          frag.appendChild(temp.firstChild);
        }
        range.deleteContents();
        range.insertNode(frag);
      } else {
        flowRoot.insertAdjacentHTML('beforeend', htmlContent);
      }
      activePage.dispatchEvent(new Event('input', { bubbles: true }));
    } else {
      console.warn('لم يتم العثور على حاوية المحرر النشطة');
    }
  };

  const toggleDropdown = (name: string, e: React.MouseEvent<HTMLElement>) => {
    e.stopPropagation();
    if (activeDropdown === name) {
      setActiveDropdown(null);
      return;
    }
    if (name === 'shapes') {
      onBeforeOpenShapes?.();
      const rect = e.currentTarget.getBoundingClientRect();
      const openUpward = rect.top > window.innerHeight * 0.55;
      const right = Math.max(8, Math.min(window.innerWidth - 388, window.innerWidth - rect.right));
      setShapesMenuCoords(
        openUpward
          ? { bottom: Math.max(12, window.innerHeight - rect.top + 6), right }
          : { top: rect.bottom + 6, right }
      );
    }
    setActiveDropdown(name);
  };

  return (
    <div
      ref={containerRef}
      className="flex items-center gap-1.5 overflow-x-auto px-2 bg-slate-50 border-b border-slate-200 text-xs relative select-none direction-rtl text-right shrink-0 insert-ribbon-container w-full"
      style={{ height: '0.7cm', minHeight: '0.7cm', maxHeight: '0.7cm', scrollbarWidth: 'none' }}
    >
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
          <ShapeGalleryPanel
            style={{
              ...(shapesMenuCoords.top !== undefined
                ? { top: `${shapesMenuCoords.top}px` }
                : { bottom: `${shapesMenuCoords.bottom ?? 48}px` }),
              right: `${shapesMenuCoords.right}px`,
            }}
            onSelectShape={(shapeHtml, item) => {
              if (onInsertShapeHtml) {
                onInsertShapeHtml(shapeHtml, item);
              } else {
                insertContentToEditor(shapeHtml);
              }
              setActiveDropdown(null);
            }}
            onClose={() => setActiveDropdown(null)}
          />
        )}
      </div>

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
