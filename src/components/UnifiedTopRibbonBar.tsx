import React, { useState } from 'react';
import {
  Bold,
  Italic,
  Underline,
  AlignRight,
  AlignCenter,
  AlignLeft,
  AlignJustify,
  FolderOpen,
  Save,
  Printer,
  Undo2,
  Redo2,
  Maximize2,
  Table,
  Image as ImageIcon,
  FileText,
  Table as TableIcon,
} from 'lucide-react';
import { AppMode, WordRibbonTab } from '../types';

export interface UnifiedTopRibbonBarProps {
  currentTitle: string;
  onSave?: () => void;
  onOpen?: () => void;
  onPrint?: () => void;
  activeTab?: WordRibbonTab;
  onSelectTab?: (tab: WordRibbonTab) => void;
  onExecCommand?: (command: string, value?: string) => void;
  onUndo?: () => void;
  onRedo?: () => void;
  canUndo?: boolean;
  canRedo?: boolean;
  onExpandFullRibbon?: () => void;
  onInsertTable?: () => void;
  onInsertImage?: () => void;
  onInsertPageBreak?: () => void;
  mode?: AppMode;
  onSelectMode?: (mode: AppMode) => void;
}

export const UnifiedTopRibbonBar: React.FC<UnifiedTopRibbonBarProps> = React.memo(({
  currentTitle,
  onSave,
  onOpen,
  onPrint,
  activeTab: controlledTab,
  onSelectTab,
  onExecCommand,
  onUndo,
  onRedo,
  canUndo = false,
  canRedo = false,
  onExpandFullRibbon,
  onInsertTable,
  onInsertImage,
  onInsertPageBreak,
  mode = 'word',
  onSelectMode,
}) => {
  const [internalTab, setInternalTab] = useState<'home' | 'insert' | 'layout' | 'view' | 'review'>('home');
  const activeTab = (controlledTab as string) || internalTab;

  const handleTabClick = (tabId: 'home' | 'insert' | 'layout' | 'view' | 'review') => {
    setInternalTab(tabId);
    onSelectTab?.(tabId);
  };

  const runFormat = (command: string, value?: string) => {
    if (onExecCommand) {
      onExecCommand(command, value);
    } else {
      document.execCommand(command, false, value);
    }
  };

  return (
    <header
      dir="rtl"
      style={{ height: '1.0cm', minHeight: '38px' }}
      className="w-full bg-[#f3f4f6] dark:bg-slate-900 border-b border-slate-300 dark:border-slate-700 flex items-center justify-between px-2 sm:px-3 select-none z-40 overflow-x-auto overflow-y-hidden scrollbar-none text-xs font-sans shrink-0 no-print gap-2"
    >
      {/* القسم الأيمن: اسم الملف + التبويبات المدمجة */}
      <div className="flex items-center gap-1.5 sm:gap-2 h-full shrink-0">
        {/* زر قائمة المستندات / الملف */}
        <button
          type="button"
          onClick={onOpen}
          className="flex items-center gap-1 px-2.5 py-1 bg-slate-800 dark:bg-slate-800 text-white rounded text-[11px] font-bold hover:bg-slate-700 transition cursor-pointer shrink-0"
          title="قائمة المستندات والملف"
        >
          <FolderOpen className="w-3.5 h-3.5 text-amber-400 shrink-0" />
          <span className="max-w-[90px] sm:max-w-[120px] truncate">{currentTitle || 'ملف'}</span>
        </button>

        {/* مبدل سريع وورد / إكسل إن توفر */}
        {onSelectMode && (
          <div className="hidden lg:flex items-center bg-slate-200/80 dark:bg-slate-800 rounded p-0.5 border border-slate-300 dark:border-slate-700 shrink-0">
            <button
              type="button"
              onClick={() => onSelectMode('word')}
              className={`flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-bold transition cursor-pointer ${
                mode === 'word' ? 'bg-blue-600 text-white' : 'text-slate-600 dark:text-slate-300'
              }`}
              title="وورد"
            >
              <FileText className="w-3 h-3" />
              <span>وورد</span>
            </button>
            <button
              type="button"
              onClick={() => onSelectMode('excel')}
              className={`flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-bold transition cursor-pointer ${
                mode === 'excel' ? 'bg-emerald-600 text-white' : 'text-slate-600 dark:text-slate-300'
              }`}
              title="إكسل"
            >
              <TableIcon className="w-3 h-3" />
              <span>إكسل</span>
            </button>
          </div>
        )}

        {/* التبويبات (الرئيسية، إدراج، تخطيط، عرض، مراجعة) مدمجة في نفس الشريط */}
        <nav className="flex items-center gap-0.5 sm:gap-1 h-full pt-0.5 shrink-0">
          {(
            [
              { id: 'home', label: 'الرئيسية' },
              { id: 'insert', label: 'إدراج' },
              { id: 'layout', label: 'تخطيط' },
              { id: 'view', label: 'عرض' },
              { id: 'review', label: 'مراجعة' },
            ] as const
          ).map((tab) => (
            <button
              key={tab.id}
              type="button"
              onClick={() => handleTabClick(tab.id)}
              className={`px-2 sm:px-2.5 h-full flex items-center text-[11px] font-bold transition cursor-pointer border-b-2 whitespace-nowrap ${
                activeTab === tab.id
                  ? 'bg-white dark:bg-slate-800 text-blue-700 dark:text-blue-400 border-blue-600 shadow-2xs'
                  : 'text-slate-700 dark:text-slate-300 border-transparent hover:bg-slate-200/60 dark:hover:bg-slate-800/60'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </nav>
      </div>

      {/* القسم الأوسط: الأدوات السريعة المدمجة للتبويب النشط (مثل الخط والمحاذاة) */}
      <div className="hidden md:flex items-center gap-1.5 bg-white dark:bg-slate-800 px-2 py-0.5 rounded border border-slate-300 dark:border-slate-700 h-[80%] shadow-2xs shrink-0">
        {(onUndo || onRedo) && (
          <div className="flex items-center gap-0.5 border-l border-slate-200 dark:border-slate-700 pl-1.5">
            {onUndo && (
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={onUndo}
                disabled={!canUndo}
                className={`p-1 rounded transition cursor-pointer ${
                  canUndo
                    ? 'hover:bg-slate-100 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200'
                    : 'text-slate-300 dark:text-slate-600 cursor-not-allowed'
                }`}
                title="تراجع (Undo)"
              >
                <Undo2 className="w-3.5 h-3.5" />
              </button>
            )}
            {onRedo && (
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={onRedo}
                disabled={!canRedo}
                className={`p-1 rounded transition cursor-pointer ${
                  canRedo
                    ? 'hover:bg-slate-100 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200'
                    : 'text-slate-300 dark:text-slate-600 cursor-not-allowed'
                }`}
                title="إعادة (Redo)"
              >
                <Redo2 className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        )}

        {activeTab === 'insert' ? (
          <div className="flex items-center gap-1">
            {onInsertTable && (
              <button
                type="button"
                onClick={onInsertTable}
                className="flex items-center gap-1 px-1.5 py-0.5 hover:bg-slate-100 dark:hover:bg-slate-700 rounded text-slate-700 dark:text-slate-200 text-[10.5px] font-bold cursor-pointer"
                title="إدراج جدول"
              >
                <Table className="w-3.5 h-3.5 text-blue-600" />
                <span>جدول</span>
              </button>
            )}
            {onInsertImage && (
              <button
                type="button"
                onClick={onInsertImage}
                className="flex items-center gap-1 px-1.5 py-0.5 hover:bg-slate-100 dark:hover:bg-slate-700 rounded text-slate-700 dark:text-slate-200 text-[10.5px] font-bold cursor-pointer"
                title="إدراج صورة"
              >
                <ImageIcon className="w-3.5 h-3.5 text-emerald-600" />
                <span>صورة</span>
              </button>
            )}
            {onInsertPageBreak && (
              <button
                type="button"
                onClick={onInsertPageBreak}
                className="flex items-center gap-1 px-1.5 py-0.5 hover:bg-slate-100 dark:hover:bg-slate-700 rounded text-slate-700 dark:text-slate-200 text-[10.5px] font-bold cursor-pointer"
                title="إدراج فاصل صفحات"
              >
                <span>فاصل صفحة</span>
              </button>
            )}
          </div>
        ) : (
          <>
            {/* أدوات الخط */}
            <div className="flex items-center gap-0.5 border-l border-slate-200 dark:border-slate-700 pl-1.5">
              <button
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  runFormat('bold');
                }}
                className="p-1 hover:bg-slate-100 dark:hover:bg-slate-700 rounded text-slate-700 dark:text-slate-200 cursor-pointer"
                title="عريض (Bold)"
              >
                <Bold className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  runFormat('italic');
                }}
                className="p-1 hover:bg-slate-100 dark:hover:bg-slate-700 rounded text-slate-700 dark:text-slate-200 cursor-pointer"
                title="مائل (Italic)"
              >
                <Italic className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  runFormat('underline');
                }}
                className="p-1 hover:bg-slate-100 dark:hover:bg-slate-700 rounded text-slate-700 dark:text-slate-200 cursor-pointer"
                title="تسطير (Underline)"
              >
                <Underline className="w-3.5 h-3.5" />
              </button>
            </div>

            {/* أدوات المحاذاة السريعة */}
            <div className="flex items-center gap-0.5">
              <button
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  runFormat('justifyRight');
                }}
                className="p-1 hover:bg-slate-100 dark:hover:bg-slate-700 rounded text-slate-700 dark:text-slate-200 cursor-pointer"
                title="محاذاة لليمين"
              >
                <AlignRight className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  runFormat('justifyCenter');
                }}
                className="p-1 hover:bg-slate-100 dark:hover:bg-slate-700 rounded text-slate-700 dark:text-slate-200 cursor-pointer"
                title="توسيط"
              >
                <AlignCenter className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  runFormat('justifyLeft');
                }}
                className="p-1 hover:bg-slate-100 dark:hover:bg-slate-700 rounded text-slate-700 dark:text-slate-200 cursor-pointer"
                title="محاذاة لليسار"
              >
                <AlignLeft className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  runFormat('justifyFull');
                }}
                className="p-1 hover:bg-slate-100 dark:hover:bg-slate-700 rounded text-slate-700 dark:text-slate-200 cursor-pointer"
                title="ضبط (Justify)"
              >
                <AlignJustify className="w-3.5 h-3.5" />
              </button>
            </div>
          </>
        )}
      </div>

      {/* القسم الأيسر: إجراء الحفظ والطباعة وتوسيع الشريط */}
      <div className="flex items-center gap-1.5 h-full shrink-0">
        <button
          type="button"
          onClick={onSave}
          className="flex items-center gap-1 px-2 py-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded text-[11px] font-bold transition cursor-pointer"
          title="حفظ المستند"
        >
          <Save className="w-3.5 h-3.5" />
          <span className="hidden sm:inline">حفظ</span>
        </button>

        <button
          type="button"
          onClick={onPrint}
          className="flex items-center gap-1 px-2 py-1 bg-indigo-600 hover:bg-indigo-700 text-white rounded text-[11px] font-bold transition cursor-pointer"
          title="طباعة المعاينة"
        >
          <Printer className="w-3.5 h-3.5" />
        </button>

        {onExpandFullRibbon && (
          <button
            type="button"
            onClick={onExpandFullRibbon}
            className="flex items-center gap-1 px-2 py-1 bg-slate-200 hover:bg-slate-300 dark:bg-slate-700 dark:hover:bg-slate-600 text-slate-700 dark:text-slate-200 rounded text-[10.5px] font-bold transition cursor-pointer"
            title="إظهار الشريط الكامل للأدوات"
          >
            <Maximize2 className="w-3 h-3" />
            <span className="hidden sm:inline">الشريط الكامل</span>
          </button>
        )}
      </div>
    </header>
  );
});
