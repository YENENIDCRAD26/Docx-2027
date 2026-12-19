import React, { useRef, useState, useEffect } from 'react';
import { 
  FileText, 
  Table as TableIcon, 
  Save, 
  FolderOpen, 
  Printer, 
  Download, 
  RotateCcw, 
  RotateCw, 
  Undo2,
  Redo2,
  CheckCircle2, 
  ChevronDown,
  Sparkles,
  Edit3,
  FilePlus,
  Trash2,
  BookOpen,
  ExternalLink,
  Maximize,
  Minimize,
  HardDrive,
  FileDown,
  Code,
  Share2,
  ShieldCheck,
  Eye,
  Settings,
  MoreVertical,
  Check,
  Clock,
  Cloud,
  Users,
  ArrowLeftRight,
  RefreshCw,
  PauseCircle,
  Wifi,
  WifiOff,
} from 'lucide-react';
import { DocumentMenuModal } from './DocumentMenuModal';
import { PWAInstallButton } from './PWAInstallButton';
import { OfflineModeModal } from './OfflineModeModal';
import { useOfflineMode } from '../hooks/useOfflineMode';
import { AppMode } from '../types';
import { Collaborator } from '../hooks/useRealtimeCollaboration';
import { Capacitor } from '@capacitor/core';

interface TopHeaderProps {
  mode: AppMode;
  onSelectMode: (mode: AppMode) => void;
  documentTitle: string;
  onTitleChange: (newTitle: string) => void;
  onSave: () => void;
  onSaveAs?: () => void;
  onPrint: () => void;
  onUndo: () => void;
  onRedo: () => void;
  canUndo: boolean;
  canRedo: boolean;
  undoCount?: number;
  redoCount?: number;
  onExportDoc: () => void;
  onExportDocx?: () => void;
  onExportPdf: () => void;
  onExportEpub?: () => void;
  onExportHtml?: () => void;
  onExportTxt?: () => void;
  onExportXlsx?: () => void;
  onExportXls?: () => void;
  onExportCsv?: () => void;
  onOpenLocalDocsModal?: () => void;
  onOpenCloudStorage?: () => void;
  onImportFile: (e: React.ChangeEvent<HTMLInputElement>) => void;
  lastSavedText: string;
  onOpenSimulator?: () => void;
  isDarkMode: boolean;
  onToggleDarkMode: () => void;
  isFocusMode: boolean;
  onToggleFocusMode: () => void;
  isFullscreen: boolean;
  onToggleFullscreen: () => void;
  onNewDocument: () => void;
  onOpenTemplates?: () => void;
  onOpenDocument: () => void;
  onClearDocument: () => void;
  onResetStorage?: () => void;
  isReadMode: boolean;
  onToggleReadMode: () => void;
  onToggleFloatingWindow: () => void;
  onOpenSourceCode?: () => void;
  onShareDocument?: () => void;
  onOpenPermissionsModal?: () => void;
  onOpenCustomWords?: () => void;
  isAutoSaveEnabled?: boolean;
  onToggleAutoSave?: () => void;
  autoSaveStatus?: 'saved' | 'saving' | 'disabled';
  lastAutoSaveTime?: string;
  lastAutoSaveTimestamp?: number;
  activeUsers?: Collaborator[];
  isConnected?: boolean;
  onOpenWordExcelSync?: () => void;
  onOpenHyperlinkModal?: () => void;
  isAutoSyncWordExcel?: boolean;
  isUnifiedTopBar?: boolean;
  onToggleUnifiedTopBar?: () => void;
  onOpenWordAi?: () => void;
}

export const TopHeader: React.FC<TopHeaderProps> = React.memo(({
  mode,
  onSelectMode,
  documentTitle,
  onTitleChange,
  onOpenWordAi,
  onSave,
  onSaveAs,
  onPrint,
  onUndo,
  onRedo,
  canUndo,
  canRedo,
  undoCount = 0,
  redoCount = 0,
  onExportDoc,
  onExportDocx,
  onExportPdf,
  onExportEpub,
  onExportHtml,
  onExportTxt,
  onExportXlsx,
  onExportXls,
  onExportCsv,
  onOpenLocalDocsModal,
  onOpenCloudStorage,
  onImportFile,
  lastSavedText,
  onOpenSimulator,
  isDarkMode,
  onToggleDarkMode,
  isFocusMode,
  onToggleFocusMode,
  isFullscreen,
  onToggleFullscreen,
  onNewDocument,
  onOpenTemplates,
  onOpenDocument,
  onClearDocument,
  onResetStorage,
  isReadMode,
  onToggleReadMode,
  onToggleFloatingWindow,
  onOpenSourceCode,
  onShareDocument,
  onOpenPermissionsModal,
  onOpenCustomWords,
  isAutoSaveEnabled = true,
  onToggleAutoSave,
  autoSaveStatus = 'saved',
  lastAutoSaveTime,
  lastAutoSaveTimestamp,
  activeUsers = [],
  isConnected = false,
  onOpenWordExcelSync,
  onOpenHyperlinkModal,
  isAutoSyncWordExcel = true,
  isUnifiedTopBar = false,
  onToggleUnifiedTopBar,
}) => {
  const [showSaveMenu, setShowSaveMenu] = useState(false);
  const [isDocumentModalOpen, setIsDocumentModalOpen] = useState(false);
  const [showExportMenu, setShowExportMenu] = useState(false);
  const [showMoreMenu, setShowMoreMenu] = useState(false);
  const [isEditingTitle, setIsEditingTitle] = useState(false);
  const [isSaveOverdue, setIsSaveOverdue] = useState(false);
  const [isOfflineModalOpen, setIsOfflineModalOpen] = useState(false);
  const { isOffline, isForced, isOnline } = useOfflineMode();
  const fileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!lastAutoSaveTimestamp) {
      setIsSaveOverdue(false);
      return;
    }

    const checkElapsed = () => {
      setIsSaveOverdue(Date.now() - lastAutoSaveTimestamp > 30000);
    };

    checkElapsed();
    const interval = setInterval(checkElapsed, 2000);
    return () => clearInterval(interval);
  }, [lastAutoSaveTimestamp]);

  const handleTitleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setIsEditingTitle(false);
  };

  const closeAllMenus = () => {
    setShowSaveMenu(false);
    setShowExportMenu(false);
    setShowMoreMenu(false);
  };

  return (
    <header className="bg-[#1e293b] text-white border-b border-slate-700/80 select-none shadow-xs no-print sticky top-0 z-40 h-[30px] max-h-[30px] flex items-center justify-between px-1.5 gap-1" dir="rtl">
      {/* Top Main Navigation Bar - Scrollable Middle + Pinned Quick Undo/Redo Dock */}
      <div className="flex-1 min-w-0 flex items-center justify-between gap-1.5 overflow-x-auto overflow-y-hidden text-[11px] scrollbar-none">
        
        {/* Right Section (Start in RTL): Mode Switcher, Hub Button, Title */}
        <div className="flex items-center gap-1.5 shrink-0">
          
          {/* Main Documents Hub Button */}
          <button
            onClick={() => {
              closeAllMenus();
              setIsDocumentModalOpen(true);
            }}
            className="flex items-center gap-1 px-2.5 h-[24px] bg-slate-700 hover:bg-slate-600 text-white rounded text-[11px] font-bold shadow-2xs transition active:scale-95 cursor-pointer shrink-0"
            title="فتح قائمة المستندات الشاملة (قوالب / فتح / حفظ / طباعة)"
          >
            <FolderOpen className="w-3.5 h-3.5 text-blue-400 shrink-0" />
            <span className="whitespace-nowrap">قائمة المستندات</span>
          </button>

          <DocumentMenuModal
            isOpen={isDocumentModalOpen}
            onClose={() => setIsDocumentModalOpen(false)}
            onNewDoc={onNewDocument}
            onOpenDoc={onOpenDocument}
            onTemplateDoc={onOpenTemplates || onNewDocument}
            onSaveDoc={onSave}
            onSaveAsDoc={onSaveAs || (() => {})}
            onExportPdf={onExportPdf}
            onExportDocx={onExportDocx || (() => {})}
            onExportEpub={onExportEpub}
            onPrintDoc={onPrint}
            onShareDoc={onShareDocument}
          />

          {/* Mode Switcher Pills (وورد / إكسل) */}
          <div className="flex items-center bg-slate-800/90 rounded p-0.5 border border-slate-700 shrink-0">
            <button
              id="mode-switch-word"
              onClick={() => onSelectMode('word')}
              className={`flex items-center gap-1 px-2 h-[20px] rounded text-[10.5px] font-bold transition-all cursor-pointer ${
                mode === 'word'
                  ? 'bg-blue-600 text-white shadow-xs'
                  : 'text-slate-300 hover:text-white'
              }`}
              title="التبديل إلى محرر مستندات وورد (Word DOCX)"
            >
              <FileText className="w-3 h-3 text-blue-200" />
              <span>وورد</span>
            </button>

            <button
              id="mode-switch-excel"
              onClick={() => onSelectMode('excel')}
              className={`flex items-center gap-1 px-2 h-[20px] rounded text-[10.5px] font-bold transition-all cursor-pointer ${
                mode === 'excel'
                  ? 'bg-emerald-600 text-white shadow-xs'
                  : 'text-slate-300 hover:text-white'
              }`}
              title="التبديل إلى محرر جداول إكسل (Excel XLSX)"
            >
              <TableIcon className="w-3 h-3 text-emerald-200" />
              <span>إكسل</span>
            </button>
          </div>

          {/* Word <-> Excel Link & Sync Button + Unified Hyperlink Trigger */}
          {(onOpenWordExcelSync || onOpenHyperlinkModal) && (
            <div className="flex items-center rounded overflow-hidden border border-teal-500/70 shrink-0 shadow-2xs">
              {onOpenWordExcelSync && (
                <button
                  id="header-word-excel-sync"
                  type="button"
                  onClick={onOpenWordExcelSync}
                  className="flex items-center gap-1 px-2 h-[22px] bg-teal-700 hover:bg-teal-600 text-white text-[10.5px] font-bold transition active:scale-95 cursor-pointer shrink-0"
                  title="ربط ومزامنة مستندات وورد وإكسل وإنشاء الخلاصة المختصرة داخل المحرر"
                >
                  <ArrowLeftRight className="w-3 h-3 text-emerald-200 shrink-0" />
                  <span className="whitespace-nowrap">ربط ومزامنة</span>
                  {isAutoSyncWordExcel && (
                    <span className="w-1.5 h-1.5 rounded-full bg-emerald-300 shrink-0" />
                  )}
                </button>
              )}
              {onOpenHyperlinkModal && mode === 'word' && (
                <button
                  id="header-word-hyperlink"
                  type="button"
                  onClick={onOpenHyperlinkModal}
                  className="flex items-center gap-1 px-1.5 h-[22px] bg-blue-700 hover:bg-blue-600 text-white border-r border-teal-500/60 text-[10px] font-bold transition active:scale-95 cursor-pointer shrink-0"
                  title="إدراج أو تحرير ارتباط تشعبي موحّد (Ctrl+K) — ويب، Word، Excel، Canva، مرجع داخلي"
                >
                  <ExternalLink className="w-3 h-3 text-blue-100 shrink-0" />
                  <span className="hidden md:inline whitespace-nowrap">رابط</span>
                </button>
              )}
            </div>
          )}

          {/* Word AI Assistant Button */}
          {onOpenWordAi && (
            <button
              id="header-word-ai"
              type="button"
              onClick={onOpenWordAi}
              className="flex items-center gap-1.5 px-2.5 h-[22px] rounded bg-gradient-to-r from-indigo-600 to-purple-600 hover:from-indigo-500 hover:to-purple-500 text-white border border-purple-400/80 text-[10.5px] font-black transition shadow-xs active:scale-95 cursor-pointer shrink-0"
              title="مساعد الذكاء الاصطناعي لمستندات ورد (Gemini AI) — صياغة قضائية ورسمية، تدقيق، وتوليد مستندات"
            >
              <Sparkles className="w-3.5 h-3.5 text-amber-300 animate-spin-slow shrink-0" />
              <span className="whitespace-nowrap">الذكاء الاصطناعي ✨</span>
            </button>
          )}

          {/* Office Version Badge */}
          <div 
            className={`hidden sm:flex items-center gap-1 px-1.5 h-[20px] rounded border text-[10px] font-bold shrink-0 shadow-2xs select-none ${
              mode === 'excel'
                ? 'bg-gradient-to-r from-emerald-950/70 via-slate-800 to-emerald-950/50 border-emerald-500/50 text-emerald-300'
                : 'bg-gradient-to-r from-amber-950/70 via-slate-800 to-amber-950/50 border-amber-500/50 text-amber-300'
            }`}
            title={`الإصدار النشط: ${mode === 'excel' ? 'Excel' : 'Word'} 2026 772492559`}
          >
            <span className={`w-1.5 h-1.5 rounded-full ${mode === 'excel' ? 'bg-emerald-400' : 'bg-amber-400'}`}></span>
            <span>{mode === 'excel' ? 'Excel' : 'Word'} 2026 772492559</span>
          </div>

          {/* Editable Document Title */}
          {isEditingTitle ? (
            <form onSubmit={handleTitleSubmit} className="flex items-center shrink-0">
              <input
                id="document-title-input"
                type="text"
                autoFocus
                value={documentTitle}
                onChange={(e) => onTitleChange(e.target.value)}
                onBlur={() => setIsEditingTitle(false)}
                className="bg-slate-900 text-white border border-blue-400 rounded px-2 h-[22px] text-[11px] font-bold focus:outline-none"
              />
            </form>
          ) : (
            <button
              onClick={() => setIsEditingTitle(true)}
              className="flex items-center gap-1 text-[11px] font-bold text-slate-100 bg-[#0f172a]/90 hover:bg-slate-900 border border-slate-600 px-2 h-[22px] rounded transition max-w-[130px] sm:max-w-[170px] truncate shrink-0 cursor-pointer"
              title="انقر لتعديل اسم المستند"
            >
              <span className="truncate">{documentTitle}</span>
              <Edit3 className="w-2.5 h-2.5 text-slate-400 shrink-0" />
            </button>
          )}

          {/* Quick Create New Doc (High Frequency) */}
          <button
            onClick={onNewDocument}
            className="flex items-center gap-1 px-2 h-[24px] rounded text-[11px] font-bold bg-blue-600 hover:bg-blue-500 text-white transition-all cursor-pointer shadow-xs shrink-0"
            title="إنشاء مستند جديد فارغ 📄"
          >
            <FilePlus className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">جديد</span>
          </button>

          {/* Quick Open/Load Doc (High Frequency) */}
          <button
            onClick={onOpenDocument}
            className="flex items-center gap-1 px-2 h-[24px] rounded text-[11px] font-bold bg-amber-600 hover:bg-amber-500 text-white transition-all cursor-pointer shadow-xs shrink-0"
            title="فتح واستيراد مستند من الجهاز (.docx, .txt, .pdf, .xlsx, .csv) 📂"
          >
            <FolderOpen className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">فتح</span>
          </button>
        </div>

        {/* Left Section (End in RTL): Primary Actions (Save, Share, Undo/Redo) + More Options Dropdown */}
        <div className="top-bar-actions-container flex items-center gap-1.5 shrink-0">
          
          {/* Offline Mode Indicator & Toggle Button */}
          <button
            type="button"
            onClick={() => setIsOfflineModalOpen(true)}
            className={`flex items-center gap-1.5 px-2 h-[24px] rounded border text-[10.5px] font-bold transition-all shadow-xs cursor-pointer shrink-0 ${
              isOffline
                ? 'bg-amber-500/25 hover:bg-amber-500/35 border-amber-500/70 text-amber-200 shadow-[0_0_8px_rgba(245,158,11,0.35)]'
                : 'bg-slate-800/90 hover:bg-slate-700/90 border-slate-700 text-slate-300'
            }`}
            title={
              isOffline
                ? 'وضع عدم الاتصال مُفعّل — يعمل المحرر محلياً 100% مع حفظ المستندات على الجهاز'
                : 'متصل بالإنترنت — انقر لإدارة وضع عدم الاتصال والتخزين المحلي'
            }
          >
            {isOffline ? (
              <>
                <WifiOff className="w-3.5 h-3.5 text-amber-400 shrink-0" />
                <span className="hidden sm:inline">وضع عدم الاتصال ⚡</span>
                <span className="sm:hidden">أوفلاين ⚡</span>
              </>
            ) : (
              <>
                <Wifi className="w-3.5 h-3.5 text-emerald-400 shrink-0" />
                <span className="hidden sm:inline">متصل 🌐</span>
              </>
            )}
          </button>

          {/* PWA In-App Install Button */}
          <PWAInstallButton />

          {/* Live Real-Time Collaboration Presence Indicator */}
          {Capacitor.isNativePlatform() || isOffline ? (
            <div 
              className="flex items-center gap-1 px-2 h-[24px] rounded bg-slate-800/90 border border-slate-700 text-[10.5px] font-bold text-slate-300 shrink-0 cursor-default select-none"
              title="وضع محلي مستقل — التشارك الحي متاح عند الاتصال بالإنترنت عبر الويب"
            >
              <span className="w-2 h-2 rounded-full bg-emerald-400" />
              <Users className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <span className="hidden md:inline">عمل محلي</span>
            </div>
          ) : (
            <div 
              className="flex items-center gap-1 px-2 h-[24px] rounded bg-slate-800/90 border border-slate-700 text-[10.5px] font-bold text-slate-200 shrink-0 cursor-default select-none"
              title={
                isConnected 
                  ? `متصل بالخادم التشاركي المباشر (المشاركون النشطون: ${activeUsers.length || 1})`
                  : 'جاري الاتصال بقناة التشارك المباشر WebSocket...'
              }
            >
              <span className={`w-2 h-2 rounded-full ${isConnected ? 'bg-emerald-400 animate-pulse' : 'bg-amber-400'}`} />
              <Users className="w-3.5 h-3.5 text-blue-300 shrink-0" />
              <span className="hidden md:inline">التشارك الحي</span>
              <span className="bg-blue-600 text-white px-1.5 py-0.2 rounded-full font-mono text-[9.5px]">
                {Math.max(activeUsers.length, isConnected ? 1 : 0)}
              </span>
            </div>
          )}

          {/* Cloud Storage Main Button */}
          {onOpenCloudStorage && (
            <button
              onClick={onOpenCloudStorage}
              className="flex items-center gap-1 px-2.5 h-[24px] rounded bg-indigo-600 hover:bg-indigo-500 text-white font-bold transition text-[11px] shadow-xs cursor-pointer shrink-0"
              title="واجهة التخزين السحابي والمزامنة الآمنة"
            >
              <Cloud className="w-3.5 h-3.5 text-blue-200" />
              <span>التخزين السحابي ☁️</span>
            </button>
          )}

          {/* Compact Visible Auto-Save Status Pill (Android & Web) */}
          {onToggleAutoSave && (
            <button
              id="header-autosave-pill"
              type="button"
              onClick={onToggleAutoSave}
              className={`flex items-center gap-1 px-2 h-[24px] rounded border text-[10.5px] font-bold transition cursor-pointer shrink-0 ${
                !isAutoSaveEnabled
                  ? 'bg-amber-950/70 border-amber-600/60 text-amber-200 hover:bg-amber-900/80'
                  : autoSaveStatus === 'saving'
                  ? 'bg-blue-950/80 border-blue-500/60 text-blue-200'
                  : 'bg-emerald-950/70 border-emerald-600/50 text-emerald-200 hover:bg-emerald-900/70'
              }`}
              title={
                !isAutoSaveEnabled
                  ? 'الحفظ التلقائي معطّل — انقر لتفعيل الحفظ التلقائي لأندرويد'
                  : autoSaveStatus === 'saving'
                  ? 'جارٍ الحفظ التلقائي على ذاكرة الجهاز...'
                  : `الحفظ التلقائي نشط (${lastAutoSaveTime || 'الآن'}) — انقر للإيقاف أو التبديل`
              }
            >
              {!isAutoSaveEnabled ? (
                <>
                  <PauseCircle className="w-3 h-3 text-amber-400 shrink-0" />
                  <span className="hidden lg:inline">تلقائي: متوقف</span>
                </>
              ) : autoSaveStatus === 'saving' ? (
                <>
                  <RefreshCw className="w-3 h-3 text-blue-300 animate-spin shrink-0" />
                  <span className="hidden lg:inline">جاري الحفظ...</span>
                </>
              ) : (
                <>
                  <CheckCircle2 className="w-3 h-3 text-emerald-400 shrink-0" />
                  <span className="hidden lg:inline">
                    حفظ تلقائي{lastAutoSaveTime ? ` ${lastAutoSaveTime}` : ''}
                  </span>
                </>
              )}
            </button>
          )}

          {/* Quick Direct Save Menu */}
          <div className="relative">
            <button
              id="header-save-dropdown"
              onClick={() => {
                setShowSaveMenu(!showSaveMenu);
                setShowExportMenu(false);
                setShowMoreMenu(false);
              }}
              className={`flex items-center gap-1 px-2.5 h-[24px] rounded text-white font-bold transition-all duration-300 text-[11px] cursor-pointer shrink-0 ${
                isSaveOverdue
                  ? 'bg-emerald-600 hover:bg-emerald-500 ring-2 ring-amber-300/75 shadow-[0_0_12px_rgba(251,191,36,0.65)]'
                  : 'bg-emerald-600 hover:bg-emerald-500 shadow-xs'
              }`}
              title={
                isSaveOverdue
                  ? 'مضى أكثر من 30 ثانية منذ آخر حفظ تلقائي — يُنصح بالحفظ اليدوي الآن (Ctrl+S)'
                  : 'خيارات الحفظ والمزامنة (Ctrl+S / Save As)'
              }
            >
              <Save
                className={`w-3.5 h-3.5 transition-all ${
                  isSaveOverdue
                    ? 'text-amber-200 animate-pulse drop-shadow-[0_0_6px_rgba(253,224,71,0.9)]'
                    : ''
                }`}
              />
              <span>حفظ</span>
              <ChevronDown className="w-2.5 h-2.5 text-emerald-200" />
            </button>

            {showSaveMenu && (
              <div 
                className="absolute left-0 mt-1 w-68 bg-white text-slate-800 rounded-lg shadow-2xl border border-slate-200 py-1 text-xs z-50 animate-in fade-in slide-in-from-top-1 text-right"
                onClick={closeAllMenus}
              >
                <div className="px-3 py-1.5 font-bold text-blue-800 bg-blue-50 border-b border-blue-100 text-[11px] flex items-center justify-between">
                  <span>مركز التنزيل والتصدير المباشر</span>
                  <Download className="w-3.5 h-3.5 text-blue-600" />
                </div>

                {/* Direct Download Action */}
                {mode === 'word' && onExportDocx && (
                  <button
                    onClick={onExportDocx}
                    className="w-full text-right px-3 py-2 hover:bg-blue-50 flex items-center justify-between text-blue-900 transition font-extrabold cursor-pointer border-b border-slate-100"
                  >
                    <div className="flex items-center gap-2">
                      <Download className="w-4 h-4 text-blue-600 animate-bounce" />
                      <span>تنزيل الملف كـ Word (.docx)</span>
                    </div>
                    <span className="text-[10px] bg-blue-600 text-white px-2 py-0.5 rounded font-mono font-bold">تنزيل</span>
                  </button>
                )}

                {mode === 'excel' && onExportXlsx && (
                  <button
                    onClick={onExportXlsx}
                    className="w-full text-right px-3 py-2 hover:bg-emerald-50 flex items-center justify-between text-emerald-900 transition font-extrabold cursor-pointer border-b border-slate-100"
                  >
                    <div className="flex items-center gap-2">
                      <Download className="w-4 h-4 text-emerald-600 animate-bounce" />
                      <span>تنزيل الملف كـ إكسل (.xlsx)</span>
                    </div>
                    <span className="text-[10px] bg-emerald-600 text-white px-2 py-0.5 rounded font-mono font-bold">تنزيل</span>
                  </button>
                )}

                <div className="px-3 py-1 font-bold text-slate-400 border-b border-slate-100 text-[10px] uppercase tracking-wider mt-1">
                  خيارات الحفظ والتصدير الإضافية
                </div>
                
                {/* 1. Quick Save */}
                <button
                  onClick={onSave}
                  className="w-full text-right px-3 py-1.5 hover:bg-emerald-50 flex items-center justify-between text-slate-800 hover:text-emerald-800 transition font-bold cursor-pointer"
                >
                  <div className="flex items-center gap-1.5">
                    <Save className="w-3.5 h-3.5 text-emerald-600" />
                    <span>حفظ فوري في الذاكرة</span>
                  </div>
                  <span className="text-[10px] bg-emerald-100 text-emerald-800 px-1.5 py-0.5 rounded font-mono">Ctrl+S</span>
                </button>

                {/* 2. Direct PDF Save */}
                <button
                  onClick={onExportPdf}
                  className="w-full text-right px-3 py-1.5 hover:bg-rose-50 flex items-center justify-between text-slate-800 hover:text-rose-800 transition font-bold cursor-pointer"
                >
                  <div className="flex items-center gap-1.5">
                    <FileDown className="w-3.5 h-3.5 text-rose-600" />
                    <span>حفظ كـ مستند PDF (.pdf)</span>
                  </div>
                  <span className="text-[10px] bg-rose-100 text-rose-800 px-1.5 py-0.5 rounded font-mono font-bold">PDF</span>
                </button>

                {/* 3. Word/Excel Format Saves */}
                {mode === 'word' ? (
                  <>
                    <button
                      onClick={onExportDocx || onExportDoc}
                      className="w-full text-right px-3 py-1.5 hover:bg-blue-50 flex items-center justify-between text-slate-800 hover:text-blue-800 transition font-bold cursor-pointer"
                    >
                      <div className="flex items-center gap-1.5">
                        <FileText className="w-3.5 h-3.5 text-blue-600" />
                        <span>حفظ كـ Word حديث (.docx)</span>
                      </div>
                      <span className="text-[10px] bg-blue-100 text-blue-800 px-1.5 py-0.5 rounded font-mono font-bold">DOCX</span>
                    </button>
                    {onExportEpub && (
                      <button
                        onClick={onExportEpub}
                        className="w-full text-right px-3 py-1.5 hover:bg-purple-50 flex items-center justify-between text-slate-800 hover:text-purple-800 transition font-bold cursor-pointer"
                      >
                        <div className="flex items-center gap-1.5">
                          <BookOpen className="w-3.5 h-3.5 text-purple-600" />
                          <span>تصدير كتاب إلكتروني (.epub)</span>
                        </div>
                        <span className="text-[10px] bg-purple-100 text-purple-800 px-1.5 py-0.5 rounded font-mono font-bold">EPUB</span>
                      </button>
                    )}
                    {onExportTxt && (
                      <button
                        onClick={onExportTxt}
                        className="w-full text-right px-3 py-1.5 hover:bg-slate-50 flex items-center justify-between text-slate-800 hover:text-slate-900 transition font-bold cursor-pointer"
                      >
                        <div className="flex items-center gap-1.5">
                          <FileText className="w-3.5 h-3.5 text-slate-600" />
                          <span>حفظ كـ نص مجرد (.txt)</span>
                        </div>
                        <span className="text-[10px] bg-slate-100 text-slate-800 px-1.5 py-0.5 rounded font-mono font-bold">TXT</span>
                      </button>
                    )}
                    {onExportXlsx && (
                      <button
                        onClick={onExportXlsx}
                        className="w-full text-right px-3 py-1.5 hover:bg-emerald-50 flex items-center justify-between text-slate-800 hover:text-emerald-800 transition font-bold cursor-pointer"
                      >
                        <div className="flex items-center gap-1.5">
                          <TableIcon className="w-3.5 h-3.5 text-emerald-600" />
                          <span>حفظ كـ جدول بيانات (.xlsx)</span>
                        </div>
                        <span className="text-[10px] bg-emerald-100 text-emerald-800 px-1.5 py-0.5 rounded font-mono font-bold">XLSX</span>
                      </button>
                    )}
                    <button
                      onClick={onExportDoc}
                      className="w-full text-right px-3 py-1.5 hover:bg-sky-50 flex items-center justify-between text-slate-800 hover:text-sky-800 transition font-bold cursor-pointer"
                    >
                      <div className="flex items-center gap-1.5">
                        <FileText className="w-3.5 h-3.5 text-sky-600" />
                        <span>حفظ كـ Word كلاسيكي (.doc)</span>
                      </div>
                      <span className="text-[10px] bg-sky-100 text-sky-800 px-1.5 py-0.5 rounded font-mono font-bold">DOC</span>
                    </button>
                  </>
                ) : (
                  <>
                    {onExportXlsx && (
                      <button
                        onClick={onExportXlsx}
                        className="w-full text-right px-3 py-1.5 hover:bg-emerald-50 flex items-center justify-between text-slate-800 hover:text-emerald-800 transition font-bold cursor-pointer"
                      >
                        <div className="flex items-center gap-1.5">
                          <TableIcon className="w-3.5 h-3.5 text-emerald-600" />
                          <span>حفظ كـ Excel حديث (.xlsx)</span>
                        </div>
                        <span className="text-[10px] bg-emerald-100 text-emerald-800 px-1.5 py-0.5 rounded font-mono font-bold">XLSX</span>
                      </button>
                    )}
                    {onExportCsv && (
                      <button
                        onClick={onExportCsv}
                        className="w-full text-right px-3 py-1.5 hover:bg-cyan-50 flex items-center justify-between text-slate-800 hover:text-cyan-800 transition font-bold cursor-pointer"
                      >
                        <div className="flex items-center gap-1.5">
                          <TableIcon className="w-3.5 h-3.5 text-cyan-600" />
                          <span>حفظ كـ جدول مفصول بفواصل (.csv)</span>
                        </div>
                        <span className="text-[10px] bg-cyan-100 text-cyan-800 px-1.5 py-0.5 rounded font-mono font-bold">CSV</span>
                      </button>
                    )}
                    {(onExportXls || onExportXlsx) && (
                      <button
                        onClick={onExportXls || onExportXlsx}
                        className="w-full text-right px-3 py-1.5 hover:bg-teal-50 flex items-center justify-between text-slate-800 hover:text-teal-800 transition font-bold cursor-pointer"
                      >
                        <div className="flex items-center gap-1.5">
                          <TableIcon className="w-3.5 h-3.5 text-teal-600" />
                          <span>حفظ كـ Excel كلاسيكي (.xls)</span>
                        </div>
                        <span className="text-[10px] bg-teal-100 text-teal-800 px-1.5 py-0.5 rounded font-mono font-bold">XLS</span>
                      </button>
                    )}
                  </>
                )}

                {/* 4. Save As Custom with Folders */}
                {onSaveAs && (
                  <button
                    onClick={onSaveAs}
                    className="w-full text-right px-3 py-1.5 hover:bg-indigo-50 flex items-center justify-between text-slate-800 hover:text-indigo-800 transition font-bold border-t border-slate-100 mt-1 cursor-pointer"
                  >
                    <div className="flex items-center gap-1.5">
                      <Save className="w-3.5 h-3.5 text-indigo-600" />
                      <span>حفظ باسم مخصص (Save As)...</span>
                    </div>
                    <span className="text-[10px] bg-indigo-100 text-indigo-800 px-1.5 py-0.5 rounded font-mono">خيارات</span>
                  </button>
                )}

                {/* 5. Open Local Storage Manager */}
                {onOpenLocalDocsModal && (
                  <button
                    onClick={onOpenLocalDocsModal}
                    className="w-full text-right px-3 py-1.5 hover:bg-purple-50 flex items-center justify-between text-purple-900 transition font-bold border-t border-slate-100 bg-purple-50/30 cursor-pointer"
                  >
                    <div className="flex items-center gap-1.5">
                      <HardDrive className="w-3.5 h-3.5 text-purple-600" />
                      <span>ذاكرة التخزين المحلية (المستندات)</span>
                    </div>
                    <span className="text-[10px] bg-purple-200 text-purple-900 px-1.5 py-0.5 rounded font-bold">المكتبة</span>
                  </button>
                )}

                {/* Auto-Save Toggle Option */}
                {onToggleAutoSave && (
                  <div className="px-3 py-2 border-t border-slate-100 flex items-center justify-between bg-slate-50">
                    <div className="flex items-center gap-1.5">
                      <span className={`w-2 h-2 rounded-full ${isAutoSaveEnabled ? 'bg-emerald-500 animate-pulse' : 'bg-slate-400'}`} />
                      <div className="flex flex-col text-right">
                        <span className="font-bold text-slate-700 text-[11px]">الحفظ التلقائي</span>
                        <span className="text-[9.5px] text-slate-500">
                          {isAutoSaveEnabled ? (lastAutoSaveTime ? `نشط (${lastAutoSaveTime})` : 'مفعّل تلقائياً') : 'معطّل (يدوي فقط)'}
                        </span>
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        onToggleAutoSave();
                      }}
                      className={`px-2 py-0.5 rounded text-[10px] font-bold transition cursor-pointer border ${
                        isAutoSaveEnabled 
                          ? 'bg-emerald-600 text-white border-emerald-700 hover:bg-emerald-700' 
                          : 'bg-slate-200 text-slate-700 border-slate-300 hover:bg-slate-300'
                      }`}
                      title={isAutoSaveEnabled ? 'انقر لتعطيل الحفظ التلقائي' : 'انقر لتفعيل الحفظ التلقائي'}
                    >
                      {isAutoSaveEnabled ? 'مفعّل ✓' : 'تفعيل'}
                    </button>
                  </div>
                )}

                <div className="px-3 py-1.5 text-[10px] text-slate-600 bg-slate-100/90 border-t border-slate-200 flex items-center justify-between">
                  <div className="flex items-center gap-1">
                    <CheckCircle2 className={`w-3 h-3 ${isAutoSaveEnabled ? 'text-emerald-500' : 'text-slate-400'} shrink-0`} />
                    <span className="truncate max-w-[170px]">{lastSavedText || 'المستند محفوظ تلقائياً'}</span>
                  </div>
                  {lastAutoSaveTime && isAutoSaveEnabled && (
                    <span className="font-mono text-[9px] text-slate-500">{lastAutoSaveTime}</span>
                  )}
                </div>
              </div>
            )}
          </div>

          {/* Direct Share Button */}
          {onShareDocument && (
            <button
              id="header-share-button"
              onClick={onShareDocument}
              className="flex items-center gap-1 px-2.5 h-[24px] rounded bg-gradient-to-r from-blue-600 via-indigo-600 to-blue-700 hover:from-blue-500 hover:to-indigo-500 text-white font-extrabold transition text-[11px] shadow-xs active:scale-95 cursor-pointer shrink-0"
              title="مشاركة المستند عبر واتساب، بلوتوث، وتطبيقات أندرويد 📤"
            >
              <Share2 className="w-3.5 h-3.5 text-white" />
              <span className="hidden sm:inline">مشاركة</span>
            </button>
          )}

          {/* Export Dropdown Menu (Hidden by user request) */}
          <div className="relative hidden">
            <button
              id="exportDocBtn"
              onClick={() => {
                setShowExportMenu(!showExportMenu);
                setShowSaveMenu(false);
                setShowMoreMenu(false);
              }}
              className="export-btn hidden items-center gap-1 px-2.5 h-[24px] rounded bg-[#2563eb] hover:bg-blue-600 text-white text-[11px] font-bold shadow-xs transition cursor-pointer shrink-0"
              title="قائمة التصدير وتحميل الملفات"
            >
              <Download className="w-3.5 h-3.5" />
              <span>تصدير</span>
              <ChevronDown className="w-2.5 h-2.5" />
            </button>

            {showExportMenu && (
              <div 
                className="absolute left-0 mt-1 w-60 bg-white text-slate-800 rounded-lg shadow-2xl border border-slate-200 py-1 text-xs z-50 animate-in fade-in slide-in-from-top-1 text-right"
                onClick={closeAllMenus}
              >
                <div className="px-3 py-1 font-bold text-slate-400 border-b border-slate-100 text-[10px] uppercase tracking-wider">
                  خيارات التصدير السريع
                </div>

                {mode === 'word' ? (
                  <>
                    <button
                      onClick={onExportDocx || onExportDoc}
                      className="w-full text-right px-3 py-1.5 hover:bg-blue-50 flex items-center justify-between text-slate-700 hover:text-blue-700 transition text-xs cursor-pointer"
                    >
                      <span className="font-semibold">تصدير Word حديث (.docx)</span>
                      <span className="text-[10px] bg-blue-100 text-blue-800 px-1 py-0.2 rounded font-mono">.docx</span>
                    </button>
                    <button
                      onClick={onExportDoc}
                      className="w-full text-right px-3 py-1.5 hover:bg-sky-50 flex items-center justify-between text-slate-700 hover:text-sky-700 transition text-xs cursor-pointer"
                    >
                      <span className="font-semibold">تصدير Word كلاسيكي (.doc)</span>
                      <span className="text-[10px] bg-sky-100 text-sky-800 px-1 py-0.2 rounded font-mono">.doc</span>
                    </button>
                    <button
                      onClick={onExportPdf}
                      className="w-full text-right px-3 py-1.5 hover:bg-rose-50 flex items-center justify-between text-slate-700 hover:text-rose-700 transition text-xs font-semibold cursor-pointer"
                    >
                      <span>تصدير PDF (إعدادات وهوامش)</span>
                      <span className="text-[10px] bg-rose-100 text-rose-800 px-1 py-0.2 rounded font-mono">PDF</span>
                    </button>
                    {onExportHtml && (
                      <button
                        onClick={onExportHtml}
                        className="w-full text-right px-3 py-1.5 hover:bg-amber-50 flex items-center justify-between text-slate-700 hover:text-amber-700 transition text-xs cursor-pointer"
                      >
                        <span>صفحة ويب كاملة (.html)</span>
                        <span className="text-[10px] bg-amber-100 text-amber-800 px-1 py-0.2 rounded font-mono">HTML</span>
                      </button>
                    )}
                    {onExportTxt && (
                      <button
                        onClick={onExportTxt}
                        className="w-full text-right px-3 py-1.5 hover:bg-slate-50 flex items-center justify-between text-slate-700 transition text-xs cursor-pointer"
                      >
                        <span>نص مجرد (.txt)</span>
                        <span className="text-[10px] bg-slate-100 text-slate-700 px-1 py-0.2 rounded font-mono">TXT</span>
                      </button>
                    )}
                    {onExportXlsx && (
                      <button
                        onClick={onExportXlsx}
                        className="w-full text-right px-3 py-1.5 hover:bg-emerald-50 flex items-center justify-between text-slate-700 hover:text-emerald-700 transition text-xs cursor-pointer"
                      >
                        <span className="font-semibold">تصدير جدول إكسل (.xlsx)</span>
                        <span className="text-[10px] bg-emerald-100 text-emerald-800 px-1 py-0.2 rounded font-mono font-bold">XLSX</span>
                      </button>
                    )}
                  </>
                ) : (
                  <>
                    {onExportXlsx && (
                      <button
                        onClick={onExportXlsx}
                        className="w-full text-right px-3 py-1.5 hover:bg-emerald-50 flex items-center justify-between text-slate-700 hover:text-emerald-700 transition text-xs cursor-pointer"
                      >
                        <span className="font-semibold">مصنف إكسل حديث (.xlsx)</span>
                        <span className="text-[10px] bg-emerald-100 text-emerald-800 px-1 py-0.2 rounded font-mono">.xlsx</span>
                      </button>
                    )}
                    {(onExportXls || onExportXlsx) && (
                      <button
                        onClick={onExportXls || onExportXlsx}
                        className="w-full text-right px-3 py-1.5 hover:bg-teal-50 flex items-center justify-between text-slate-700 hover:text-teal-700 transition text-xs cursor-pointer"
                      >
                        <span className="font-semibold">مصنف إكسل كلاسيكي (.xls)</span>
                        <span className="text-[10px] bg-teal-100 text-teal-800 px-1 py-0.2 rounded font-mono">.xls</span>
                      </button>
                    )}
                    {onExportCsv && (
                      <button
                        onClick={onExportCsv}
                        className="w-full text-right px-3 py-1.5 hover:bg-cyan-50 flex items-center justify-between text-slate-700 hover:text-cyan-700 transition text-xs cursor-pointer"
                      >
                        <span>ملف جدول مفصول بفواصل (.csv)</span>
                        <span className="text-[10px] bg-cyan-100 text-cyan-800 px-1 py-0.2 rounded font-mono">CSV</span>
                      </button>
                    )}
                    <button
                      onClick={onExportPdf}
                      className="w-full text-right px-3 py-1.5 hover:bg-rose-50 flex items-center justify-between text-slate-700 hover:text-rose-700 transition text-xs font-semibold cursor-pointer"
                    >
                      <span>تصدير PDF (إعدادات وهوامش)</span>
                      <span className="text-[10px] bg-rose-100 text-rose-800 px-1 py-0.2 rounded font-mono">PDF</span>
                    </button>
                  </>
                )}

                {/* App Download Links (Web Online Only) */}
                {!Capacitor.isNativePlatform() && !isOffline && (
                  <div className="border-t border-slate-200 mt-1 pt-1 space-y-1">
                    <div className="px-3 py-0.5 font-bold text-slate-400 text-[10px] uppercase tracking-wider">
                      تحميل التطبيق
                    </div>
                    <a
                      id="header-download-apk-btn"
                      href="https://github.com/YENENIDCRAD26/word-xlsx-mazen-docx/releases/download/apk-latest/Word-Excel-Suite.apk"
                      target="_blank"
                      rel="noopener noreferrer"
                      className="w-full text-right px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white flex items-center justify-between rounded transition text-xs font-bold shadow-xs cursor-pointer"
                    >
                      <span>📱 تطبيق أندرويد (.apk)</span>
                      <span className="text-[10px] bg-white text-emerald-800 px-1.5 py-0.5 rounded font-mono font-black">APK</span>
                    </a>
                    <a
                      href="/api/download-app"
                      download="word-excel-pro-app.zip"
                      className="w-full text-right px-3 py-1.5 bg-slate-100 hover:bg-slate-200 flex items-center justify-between text-slate-800 transition text-xs font-semibold rounded cursor-pointer"
                    >
                      <span>📦 حزمة الكود كاملة (.zip)</span>
                      <span className="text-[10px] bg-slate-300 text-slate-700 px-1.5 py-0.5 rounded font-mono">ZIP</span>
                    </a>
                  </div>
                )}
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Pinned Quick Undo/Redo + More Actions Dock (ظاهر دائماً على الحافة العلوية في الجوال والكمبيوتر) */}
      <div className="flex items-center gap-1 shrink-0 pr-1.5 border-r border-slate-700/80 bg-[#1e293b] text-[11px]">
          {/* Quick Undo & Redo (التراجع والتقدم الموحّد) */}
          <div
            className="flex items-center gap-0.5 shrink-0 bg-slate-800/95 p-0.5 rounded-md border border-slate-700/90 shadow-2xs"
            role="group"
            aria-label="أدوات التراجع والتقدم"
          >
            <button
              id="header-undo-button"
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={onUndo}
              disabled={!canUndo}
              aria-label="تراجع"
              className={`flex items-center gap-1 px-1.5 py-0.5 rounded text-[11px] font-bold border transition cursor-pointer ${
                canUndo
                  ? 'bg-blue-600/25 border-blue-400/40 text-blue-100 hover:bg-blue-600/45 hover:text-white active:scale-95 shadow-2xs'
                  : 'bg-transparent border-transparent text-slate-400/60 opacity-45 cursor-not-allowed'
              }`}
              title={canUndo ? `تراجع عن آخر إجراء (${Math.max(1, undoCount)}) • Ctrl+Z` : 'لا توجد خطوات للتراجع'}
            >
              <Undo2 className="w-3.5 h-3.5 shrink-0" />
              <span className="hidden md:inline">تراجع</span>
              {canUndo && undoCount > 0 && (
                <span className="text-[9px] font-mono bg-blue-950/70 text-blue-200 px-1 rounded-full leading-tight">
                  {undoCount}
                </span>
              )}
            </button>
            <div className="w-px h-3.5 bg-slate-700/80 shrink-0" />
            <button
              id="header-redo-button"
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={onRedo}
              disabled={!canRedo}
              aria-label="تقدم"
              className={`flex items-center gap-1 px-1.5 py-0.5 rounded text-[11px] font-bold border transition cursor-pointer ${
                canRedo
                  ? 'bg-emerald-600/25 border-emerald-400/40 text-emerald-100 hover:bg-emerald-600/45 hover:text-white active:scale-95 shadow-2xs'
                  : 'bg-transparent border-transparent text-slate-400/60 opacity-45 cursor-not-allowed'
              }`}
              title={canRedo ? `تقدم / إعادة الإجراء (${Math.max(1, redoCount)}) • Ctrl+Y` : 'لا توجد خطوات للتقدم'}
            >
              <Redo2 className="w-3.5 h-3.5 shrink-0" />
              <span className="hidden md:inline">تقدم</span>
              {canRedo && redoCount > 0 && (
                <span className="text-[9px] font-mono bg-emerald-950/70 text-emerald-200 px-1 rounded-full leading-tight">
                  {redoCount}
                </span>
              )}
            </button>
          </div>

          {/* Smart "More Options" Dropdown - Cleans Up Clutter for Mobile */}
          <div className="relative">
            <button
              onClick={() => {
                setShowMoreMenu(!showMoreMenu);
                setShowSaveMenu(false);
                setShowExportMenu(false);
              }}
              className="flex items-center justify-center p-1.5 h-[24px] rounded bg-slate-800 hover:bg-slate-700 text-slate-300 border border-slate-700 transition cursor-pointer shrink-0"
              title="المزيد من خيارات العرض والأدوات"
            >
              <MoreVertical className="w-3.5 h-3.5" />
            </button>

            {showMoreMenu && (
              <div 
                className="absolute left-0 mt-1 w-56 bg-white text-slate-800 rounded-lg shadow-2xl border border-slate-200 py-1.5 text-xs z-50 animate-in fade-in slide-in-from-top-1 text-right divide-y divide-slate-100"
                onClick={closeAllMenus}
              >
                {/* 1. File Actions */}
                <div className="py-1">
                  <div className="px-3 py-1 font-bold text-slate-400 text-[10px] uppercase tracking-wider">
                    الملفات والطباعة
                  </div>
                  <button
                    onClick={onOpenDocument}
                    className="w-full text-right px-3 py-1.5 hover:bg-slate-100 flex items-center justify-between text-slate-700 font-medium cursor-pointer"
                  >
                    <div className="flex items-center gap-2">
                      <FolderOpen className="w-3.5 h-3.5 text-emerald-600" />
                      <span>فتح ملف محلي...</span>
                    </div>
                  </button>
                  <button
                    onClick={onPrint}
                    className="w-full text-right px-3 py-1.5 hover:bg-slate-100 flex items-center justify-between text-slate-700 font-medium cursor-pointer"
                  >
                    <div className="flex items-center gap-2">
                      <Printer className="w-3.5 h-3.5 text-indigo-600" />
                      <span>معاينة وطباعة المستند</span>
                    </div>
                  </button>
                  {onOpenSimulator && (
                    <button
                      onClick={onOpenSimulator}
                      className="w-full text-right px-3 py-1.5 hover:bg-slate-100 flex items-center justify-between text-slate-700 font-medium cursor-pointer"
                    >
                      <div className="flex items-center gap-2">
                        <Sparkles className="w-3.5 h-3.5 text-amber-500" />
                        <span>{mode === 'word' ? 'نماذج ومحاكاة وورد' : 'محاكي وظائف إكسل'}</span>
                      </div>
                    </button>
                  )}
                </div>

                {/* 2. Display & View Modes */}
                <div className="py-1">
                  <div className="px-3 py-1 font-bold text-slate-400 text-[10px] uppercase tracking-wider">
                    أوضاع العرض والشاشة
                  </div>
                  <button
                    onClick={onToggleReadMode}
                    className="w-full text-right px-3 py-1.5 hover:bg-slate-100 flex items-center justify-between text-slate-700 font-medium cursor-pointer"
                  >
                    <div className="flex items-center gap-2">
                      <BookOpen className="w-3.5 h-3.5 text-purple-600" />
                      <span>{isReadMode ? 'وضع التحرير والكتابة' : 'وضع القراءة بتركيز'}</span>
                    </div>
                    {isReadMode && <Check className="w-3.5 h-3.5 text-purple-600" />}
                  </button>

                  <button
                    onClick={onToggleDarkMode}
                    className="w-full text-right px-3 py-1.5 hover:bg-slate-100 flex items-center justify-between text-slate-700 font-medium cursor-pointer"
                  >
                    <div className="flex items-center gap-2">
                      <span className="text-amber-500 font-bold">{isDarkMode ? '☀️' : '🌙'}</span>
                      <span>{isDarkMode ? 'الوضع الفاتح العادي' : 'الوضع الليلي (Dark Mode)'}</span>
                    </div>
                  </button>
                  <button
                    onClick={onToggleFocusMode}
                    className="w-full text-right px-3 py-1.5 hover:bg-slate-100 flex items-center justify-between text-slate-700 font-medium cursor-pointer"
                  >
                    <div className="flex items-center gap-2">
                      <span className="text-blue-600 font-bold">🎯</span>
                      <span>وضع التركيز التام (Focus)</span>
                    </div>
                  </button>
                  <button
                    onClick={onToggleFullscreen}
                    className="w-full text-right px-3 py-1.5 hover:bg-slate-100 flex items-center justify-between text-slate-700 font-medium cursor-pointer"
                  >
                    <div className="flex items-center gap-2">
                      {isFullscreen ? <Minimize className="w-3.5 h-3.5 text-purple-600" /> : <Maximize className="w-3.5 h-3.5 text-purple-600" />}
                      <span>{isFullscreen ? 'خروج من ملء الشاشة' : 'ملء الشاشة بالكامل'}</span>
                    </div>
                  </button>
                  <button
                    onClick={onToggleFloatingWindow}
                    className="w-full text-right px-3 py-1.5 hover:bg-slate-100 flex items-center justify-between text-slate-700 font-medium cursor-pointer"
                  >
                    <div className="flex items-center gap-2">
                      <ExternalLink className="w-3.5 h-3.5 text-indigo-600" />
                      <span>الظهور فوق التطبيقات (PiP)</span>
                    </div>
                  </button>
                  {onToggleUnifiedTopBar && (
                    <button
                      onClick={onToggleUnifiedTopBar}
                      className="w-full text-right px-3 py-1.5 hover:bg-blue-50 flex items-center justify-between text-slate-700 font-medium cursor-pointer"
                    >
                      <div className="flex items-center gap-2">
                        <Minimize className="w-3.5 h-3.5 text-blue-600" />
                        <span>الشريط العلوي الموحد (1.0 سم)</span>
                      </div>
                      {isUnifiedTopBar && <Check className="w-3.5 h-3.5 text-blue-600" />}
                    </button>
                  )}
                </div>

                {/* 3. Advanced Tools */}
                <div className="py-1">
                  <div className="px-3 py-1 font-bold text-slate-400 text-[10px] uppercase tracking-wider">
                    أدوات متقدمة
                  </div>
                  {onOpenSourceCode && (
                    <button
                      onClick={onOpenSourceCode}
                      className="w-full text-right px-3 py-1.5 hover:bg-slate-100 flex items-center justify-between text-slate-700 font-medium cursor-pointer"
                    >
                      <div className="flex items-center gap-2">
                        <Code className="w-3.5 h-3.5 text-indigo-600" />
                        <span>عرض كود HTML/JSON للمستند</span>
                      </div>
                    </button>
                  )}
                  {onOpenPermissionsModal && (
                    <button
                      onClick={onOpenPermissionsModal}
                      className="w-full text-right px-3 py-1.5 hover:bg-slate-100 flex items-center justify-between text-slate-700 font-medium cursor-pointer"
                    >
                      <div className="flex items-center gap-2">
                        <ShieldCheck className="w-3.5 h-3.5 text-emerald-600" />
                        <span>أذونات وصلاحيات أندرويد</span>
                      </div>
                    </button>
                  )}
                  {onOpenCustomWords && (
                    <button
                      onClick={onOpenCustomWords}
                      className="w-full text-right px-3 py-1.5 hover:bg-blue-50 flex items-center justify-between text-slate-800 font-bold cursor-pointer"
                    >
                      <div className="flex items-center gap-2">
                        <BookOpen className="w-3.5 h-3.5 text-blue-600" />
                        <span>الكلمات المخصصة والمصطلحات المشكّلة</span>
                      </div>
                      <span className="text-[10px] bg-blue-100 text-blue-800 px-1.5 py-0.5 rounded font-bold">تشكيل</span>
                    </button>
                  )}
                  {onResetStorage && (
                    <button
                      onClick={() => {
                        setShowMoreMenu(false);
                        onResetStorage();
                      }}
                      className="w-full text-right px-3 py-1.5 hover:bg-amber-50 flex items-center justify-between text-amber-700 font-bold cursor-pointer"
                    >
                      <div className="flex items-center gap-2">
                        <RotateCcw className="w-3.5 h-3.5 text-amber-600" />
                        <span>إعادة ضبط ذاكرة التخزين المحلي (Reset Storage)</span>
                      </div>
                    </button>
                  )}
                  <button
                    onClick={onClearDocument}
                    className="w-full text-right px-3 py-1.5 hover:bg-rose-50 flex items-center justify-between text-rose-600 font-bold cursor-pointer"
                  >
                    <div className="flex items-center gap-2">
                      <Trash2 className="w-3.5 h-3.5 text-rose-600" />
                      <span>إفراغ محتوى المستند 🗑️</span>
                    </div>
                  </button>
                </div>
              </div>
            )}
          </div>

          {/* Hidden File Input for Document Import */}
          <input
            type="file"
            ref={fileInputRef}
            onChange={onImportFile}
            accept=".doc,.docx,.pdf,.xlsx,.xls,.csv,.txt,.html"
            className="hidden"
          />
      </div>

      {/* Offline Mode Details and Management Modal */}
      <OfflineModeModal
        isOpen={isOfflineModalOpen}
        onClose={() => setIsOfflineModalOpen(false)}
        onSyncNow={onOpenCloudStorage}
      />
    </header>
  );
});
