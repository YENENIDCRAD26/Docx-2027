import React from 'react';
import { 
  Keyboard, 
  ZoomIn, 
  ZoomOut, 
  BookOpen, 
  Monitor, 
  CheckCircle2,
  FileSpreadsheet,
  FileText,
  Globe,
  Folder,
  Layers,
  SpellCheck,
  RefreshCw,
  PauseCircle
} from 'lucide-react';
import { AppMode } from '../types';

interface StatusBarProps {
  mode: AppMode;
  wordCount: number;
  charCount: number;
  rawText?: string;
  selectedCell?: string;
  zoom: number;
  onZoomChange: (newZoom: number) => void;
  isKeyboardOpen: boolean;
  onToggleKeyboard: () => void;
  isReadingMode: boolean;
  onToggleReadingMode: () => void;
  onAddPageBreak?: () => void;
  viewMode?: 'page' | 'web' | 'reading';
  onViewModeChange?: (newViewMode: 'page' | 'web' | 'reading') => void;
  viewLayoutMode?: 'paginated' | 'continuous';
  onToggleViewLayoutMode?: () => void;
  paperSize?: string;
  pageCount?: number;
  onAddPage?: () => void;
  onDeletePage?: () => void;
  onResetTo5Pages?: () => void;
  syncStatus?: string;
  onSyncNow?: () => void;
  canUndo?: boolean;
  canRedo?: boolean;
  onUndo?: () => void;
  onRedo?: () => void;
  isAutoSaveEnabled?: boolean;
  autoSaveStatus?: string;
  lastAutoSaveTime?: string;
  onToggleAutoSave?: () => void;
  onOpenStorageManager?: () => void;
  onOpenFloatingOffice?: () => void;
}

export const StatusBar: React.FC<StatusBarProps> = ({
  mode,
  wordCount,
  charCount,
  selectedCell,
  zoom,
  onZoomChange,
  isKeyboardOpen,
  onToggleKeyboard,
  isReadingMode,
  onToggleReadingMode,
  viewMode = 'page',
  onViewModeChange,
  paperSize = 'A4',
  pageCount = 1,
  isAutoSaveEnabled = true,
  autoSaveStatus = 'saved',
  lastAutoSaveTime,
  onToggleAutoSave,
  onOpenStorageManager,
  onOpenFloatingOffice,
}) => {
  return (
    <footer 
      id="unified-status-bar"
      style={{ height: '0.9cm', minHeight: '0.9cm', maxHeight: '0.9cm' }}
      className="bg-slate-800 text-slate-300 border-t border-slate-700 px-2 flex items-center justify-between text-[10px] leading-none select-none no-print z-30 overflow-hidden whitespace-nowrap shrink-0"
      dir="rtl"
    >
      {/* Left Details (معلومات الحالة والعد في سطر موحد) */}
      <div className="flex items-center gap-2 shrink-0 h-full">
        {mode === 'word' ? (
          <>
            <div className="flex items-center gap-1 font-bold text-blue-300 text-[10px]">
              <FileText className="w-2.5 h-2.5 shrink-0" />
              <span>Word 2026 772492559</span>
            </div>
            {paperSize && (
              <span className="font-mono text-[9px] font-bold text-blue-200 bg-blue-900/60 border border-blue-700/60 px-1 py-0.2 rounded hidden sm:inline">
                {paperSize.toUpperCase()}
              </span>
            )}
            <div className="h-2.5 w-px bg-slate-600 hidden sm:block" />
            <div className="text-slate-400 hidden sm:flex items-center gap-1.5 text-[9.5px]">
              <span className="text-indigo-300 font-bold bg-indigo-950/60 border border-indigo-700/50 px-1.5 py-0.2 rounded">
                صفحة 1 من {Math.max(1, pageCount)}
              </span>
              <span>•</span>
              <span>الكلمات: <b className="text-slate-200 font-mono">{wordCount}</b></span>
              <span>•</span>
              <span>الحروف: <b className="text-slate-200 font-mono">{charCount}</b></span>
            </div>
          </>
        ) : (
          <>
            <div className="flex items-center gap-1 font-bold text-emerald-300 text-[10px]">
              <FileSpreadsheet className="w-2.5 h-2.5 shrink-0" />
              <span>Excel 2026 772492559</span>
            </div>
            <div className="h-2.5 w-px bg-slate-600 hidden sm:block" />
            <div className="text-slate-400 hidden sm:flex items-center gap-1.5 text-[9.5px]">
              <span>الخلية: <b className="text-emerald-400 font-mono">{selectedCell || 'A1'}</b></span>
              <span>•</span>
              <span>وضع الحساب: <b className="text-slate-200">تلقائي</b></span>
            </div>
          </>
        )}

        <div className="h-2.5 w-px bg-slate-600 hidden sm:block" />

        <button
          type="button"
          onClick={onToggleAutoSave}
          title={
            !isAutoSaveEnabled
              ? 'الحفظ التلقائي متوقف — انقر لتفعيل الحفظ التلقائي على أندرويد'
              : autoSaveStatus === 'saving'
              ? 'جارٍ الحفظ التلقائي على الجهاز...'
              : `الحفظ التلقائي نشط (${lastAutoSaveTime || 'الآن'}) — انقر للتبديل`
          }
          className={`flex items-center gap-1.5 px-2 h-[17px] rounded text-[9.5px] font-semibold transition-all duration-300 cursor-pointer border ${
            !isAutoSaveEnabled
              ? 'bg-amber-950/60 border-amber-700/60 text-amber-300 hover:bg-amber-900/60'
              : autoSaveStatus === 'saving'
              ? 'bg-blue-950/80 border-blue-500/70 text-blue-200 shadow-[0_0_8px_rgba(59,130,246,0.45)]'
              : 'bg-emerald-950/60 border-emerald-600/50 text-emerald-300 hover:bg-emerald-900/60'
          }`}
        >
          {!isAutoSaveEnabled ? (
            <>
              <PauseCircle className="w-2.5 h-2.5 shrink-0 text-amber-400" />
              <span className="hidden sm:inline">الحفظ التلقائي متوقف</span>
              <span className="sm:hidden">متوقف</span>
            </>
          ) : autoSaveStatus === 'saving' ? (
            <>
              <span className="relative flex h-2 w-2 shrink-0" aria-hidden="true">
                <span className="animate-ping absolute inline-flex h-full w-full rounded-full bg-sky-400 opacity-85" />
                <span className="relative inline-flex rounded-full h-2 w-2 bg-sky-300 animate-pulse" />
              </span>
              <RefreshCw className="w-2.5 h-2.5 shrink-0 animate-spin text-sky-300" />
              <span className="animate-pulse">جاري الحفظ...</span>
            </>
          ) : (
            <>
              <CheckCircle2 className="w-3 h-3 shrink-0 text-emerald-400 transition-transform duration-300 scale-105" />
              <span className="hidden sm:inline">
                محفوظ تلقائياً{lastAutoSaveTime ? ` • ${lastAutoSaveTime}` : ''}
              </span>
              <span className="sm:hidden">محفوظ ✓</span>
            </>
          )}
        </button>

        {mode === 'word' && (
          <div className="hidden lg:flex items-center gap-1 text-[9px] text-blue-300 font-medium bg-blue-950/60 border border-blue-800/40 px-1.5 py-0.2 rounded" title="التدقيق الإملائي السريع نشط ومباشر أثناء الكتابة">
            <SpellCheck className="w-2.5 h-2.5 text-blue-400 shrink-0" />
            <span>تدقيق إملائي فوري</span>
          </div>
        )}
      </div>

      {/* Right Controls (أدوات التحكم والخيارات الموحدة في سطر واحد بارتفاع 0.5cm) */}
      <div className="flex items-center gap-1.5 sm:gap-2.5 shrink-0 h-full">
        {/* Virtual Keyboard Toggle */}
        <button
          onClick={onToggleKeyboard}
          className={`flex items-center gap-1 px-1.5 h-[15px] rounded text-[9px] font-bold transition border ${
            isKeyboardOpen
              ? 'bg-teal-600 text-white border-teal-400'
              : 'hover:bg-slate-700 text-teal-300 border-slate-600'
          }`}
          title="لوحة المفاتيح الملحقة مع التشكيل والأوامر السريعة"
        >
          <Keyboard className="w-2.5 h-2.5 shrink-0" />
          <span className="hidden sm:inline">لوحة المفاتيح</span>
        </button>

        {/* Word View Modes: وضع الصفحة, وضع الويب, وضع القراءة */}
        {mode === 'word' && (
          <div className="flex items-center bg-slate-900/90 rounded border border-slate-700 p-0.5 gap-0.5 h-[16px]">
            {/* 1. وضع الصفحة */}
            <button
              onClick={() => {
                onViewModeChange?.('page');
                if (isReadingMode) onToggleReadingMode();
              }}
              className={`flex items-center gap-0.5 px-1 h-[12px] rounded text-[8.5px] font-bold transition ${
                viewMode === 'page' && !isReadingMode
                  ? 'bg-blue-600 text-white'
                  : 'text-slate-400 hover:text-slate-200'
              }`}
              title="وضع الصفحة (A4)"
            >
              <FileText className="w-2 h-2 shrink-0" />
              <span className="hidden md:inline">صفحة</span>
            </button>

            {/* 2. وضع الويب */}
            <button
              onClick={() => {
                onViewModeChange?.('web');
                if (isReadingMode) onToggleReadingMode();
              }}
              className={`flex items-center gap-0.5 px-1 h-[12px] rounded text-[8.5px] font-bold transition ${
                viewMode === 'web' && !isReadingMode
                  ? 'bg-indigo-600 text-white'
                  : 'text-slate-400 hover:text-slate-200'
              }`}
              title="وضع الويب (مستمر)"
            >
              <Globe className="w-2 h-2 shrink-0" />
              <span className="hidden md:inline">ويب</span>
            </button>

            {/* 3. وضع القراءة */}
            <button
              onClick={() => {
                onViewModeChange?.('reading');
                if (!isReadingMode) onToggleReadingMode();
              }}
              className={`flex items-center gap-0.5 px-1 h-[12px] rounded text-[8.5px] font-bold transition ${
                viewMode === 'reading' || isReadingMode
                  ? 'bg-amber-600 text-white'
                  : 'text-slate-400 hover:text-slate-200'
              }`}
              title="وضع القراءة"
            >
              <BookOpen className="w-2 h-2 shrink-0" />
              <span className="hidden md:inline">قراءة</span>
            </button>
          </div>
        )}

        {/* Real Storage Manager Quick Link */}
        {onOpenStorageManager && (
          <button
            onClick={onOpenStorageManager}
            className="flex items-center gap-1 px-1.5 h-[15px] rounded text-[8.5px] font-bold bg-slate-700/80 hover:bg-slate-700 text-blue-300 border border-slate-600 transition"
            title="إدارة مجلدات الجوال الحقيقية وبطاقة الذاكرة SD"
          >
            <Folder className="w-2 h-2 text-blue-400 shrink-0" />
            <span className="hidden sm:inline">ذاكرة الجوال</span>
          </button>
        )}

        {/* Floating Mini Office Quick Link */}
        {onOpenFloatingOffice && (
          <button
            onClick={onOpenFloatingOffice}
            className="flex items-center gap-1 px-1.5 h-[15px] rounded text-[8.5px] font-bold bg-indigo-900/60 hover:bg-indigo-800 text-indigo-300 border border-indigo-700/50 transition"
            title="الظهور بنافذة مصغرة فوق التطبيقات الأخرى"
          >
            <Layers className="w-2 h-2 text-indigo-400 shrink-0" />
            <span className="hidden sm:inline">عائم</span>
          </button>
        )}

        {/* Language Badge */}
        <span className="text-[9px] text-slate-400 bg-slate-700/60 px-1 h-[15px] flex items-center rounded font-medium hidden lg:inline">
          العربية (SA)
        </span>

        {/* Zoom Slider & Controls */}
        <div className="flex items-center gap-1 text-slate-300 h-full">
          <button
            onClick={() => onZoomChange(Math.max(zoom - 10, 40))}
            className="p-0.5 hover:text-white rounded text-slate-400"
            title="تصغير Zoom Out"
          >
            <ZoomOut className="w-2.5 h-2.5 shrink-0" />
          </button>

          <input
            type="range"
            min={50}
            max={150}
            step={5}
            value={zoom}
            onChange={(e) => onZoomChange(parseInt(e.target.value, 10))}
            className="w-12 sm:w-16 accent-blue-500 h-1 bg-slate-600 rounded-lg cursor-pointer"
          />

          <button
            onClick={() => onZoomChange(Math.min(zoom + 10, 200))}
            className="p-0.5 hover:text-white rounded text-slate-400"
            title="تكبير Zoom In"
          >
            <ZoomIn className="w-2.5 h-2.5 shrink-0" />
          </button>

          <span 
            onClick={() => onZoomChange(100)}
            className="font-mono text-[9.5px] font-bold min-w-[28px] text-left text-slate-200 cursor-pointer hover:text-blue-300 select-none"
            title="إعادة ضبط التكبير إلى 100%"
          >
            {zoom}%
          </span>
        </div>
      </div>
    </footer>
  );
};
