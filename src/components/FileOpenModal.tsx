import React, { useEffect, useRef, useState } from 'react';
import {
  FolderOpen,
  FileText,
  FileSpreadsheet,
  Upload,
  Smartphone,
  X,
  Edit3,
  Eye,
  AlertCircle,
  RefreshCw,
  HardDrive,
  CheckCircle2,
  ArrowLeftRight
} from 'lucide-react';
import { fileSystemService } from '../services/FileSystemService';
import { UniversalImporter } from '../utils/universalImporter';
import { normalizeImportedWordHtml } from '../utils/wordHtmlNormalizer';
import { AppMode, ExcelState, WordDocumentState } from '../types';

interface FileOpenModalProps {
  isOpen: boolean;
  onClose: () => void;
  activeMode: AppMode;
  onTriggerNativePicker: (options: {
    accept: string;
    preferredMode?: 'word' | 'excel';
    openAsReadMode?: boolean;
  }) => void;
  onImportDroppedFile: (
    file: File,
    preferredMode?: 'word' | 'excel',
    openAsReadMode?: boolean
  ) => Promise<void> | void;
  onLoadSavedWordDoc: (doc: WordDocumentState, openAsReadMode?: boolean) => void;
  onLoadSavedExcelDoc: (excel: ExcelState, openAsReadMode?: boolean) => void;
  onOpenFullStorageModal: () => void;
}

interface QuickLocalItem {
  id: string;
  title: string;
  format: string;
  mode: 'word' | 'excel';
  updatedAt?: string;
  source: 'library' | 'device';
  uri?: string;
  wordState?: WordDocumentState;
  excelState?: ExcelState;
}

export const FileOpenModal: React.FC<FileOpenModalProps> = ({
  isOpen,
  onClose,
  activeMode,
  onTriggerNativePicker,
  onImportDroppedFile,
  onLoadSavedWordDoc,
  onLoadSavedExcelDoc,
  onOpenFullStorageModal,
}) => {
  const [openAsReadMode, setOpenAsReadMode] = useState(false);
  const [pdfTargetContainer, setPdfTargetContainer] = useState<'word' | 'excel'>(activeMode);
  const [isDragging, setIsDragging] = useState(false);
  const [isScanning, setIsScanning] = useState(false);
  const [openingId, setOpeningId] = useState<string | null>(null);
  const [localItems, setLocalItems] = useState<QuickLocalItem[]>([]);
  const [statusError, setStatusError] = useState<string | null>(null);

  // مدخل ملفات مدمج ومباشر لضمان عمل الاختيار على أندرويد والويب دون فقدان الحدث عند إغلاق النافذة
  const directInputRef = useRef<HTMLInputElement>(null);
  const pendingModeRef = useRef<'word' | 'excel'>(activeMode);

  useEffect(() => {
    if (isOpen) {
      setPdfTargetContainer(activeMode);
      setStatusError(null);
      void refreshQuickLocalFiles();
    }
  }, [isOpen, activeMode]);

  const refreshQuickLocalFiles = async () => {
    setIsScanning(true);
    try {
      const items: QuickLocalItem[] = [];
      const seenTitles = new Set<string>();

      try {
        const raw = localStorage.getItem('office_local_documents') || '[]';
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed)) {
          for (const d of parsed.slice(0, 20)) {
            if (!d?.title || seenTitles.has(d.title)) continue;
            seenTitles.add(d.title);
            items.push({
              id: String(d.id || d.title),
              title: String(d.title),
              format: String(d.format || (d.mode === 'excel' ? 'xlsx' : 'docx')).toLowerCase(),
              mode: d.mode === 'excel' ? 'excel' : 'word',
              updatedAt: d.updatedAt,
              source: 'library',
              wordState: d.wordState,
              excelState: d.excelState,
            });
          }
        }
      } catch (e) {
        console.warn('تعذر قراءة المستندات من localStorage:', e);
      }

      try {
        const scanned = await fileSystemService.listDeviceDocuments();
        for (const f of scanned.slice(0, 25)) {
          const title = String(f.name || '');
          if (!title || seenTitles.has(title)) continue;
          seenTitles.add(title);
          const ext = title.split('.').pop()?.toLowerCase() || '';
          items.push({
            id: `dev_${f.uri || title}`,
            title,
            format: ext,
            mode: ['xlsx', 'xls', 'csv'].includes(ext) ? 'excel' : 'word',
            updatedAt: f.mtime ? new Date(f.mtime).toISOString() : new Date().toISOString(),
            source: 'device',
            uri: f.uri,
          });
        }
      } catch (e) {
        console.warn('تعذر مسح ملفات الجهاز:', e);
      }

      setLocalItems(items);
    } finally {
      setIsScanning(false);
    }
  };

  // دالة موحدة لتحميل HTML المستورد داخل بنية WordDocumentState مهما كانت الحقول المتوقعة في المحرر
  const dispatchWordHtmlToEditor = (
    rawTitle: string,
    html: string,
    wordPartial?: Partial<WordDocumentState>
  ) => {
    const cleanTitle = rawTitle.replace(/\.[^/.]+$/, '');
    const normalizedHtml = normalizeImportedWordHtml(html);
    const unifiedDocState = {
      ...(wordPartial || {}),
      title: wordPartial?.title || cleanTitle,
      content: normalizedHtml,
      contentHtml: normalizedHtml,
      pages: [normalizedHtml],
    } as unknown as WordDocumentState;

    onLoadSavedWordDoc(unifiedDocState, openAsReadMode);
  };

  // معالجة موحدة لأي كائن File (سواء من السحب والإفلات، أو من ذاكرة الجهاز، أو من منتقي أندرويد)
  const processSelectedFile = async (file: File, forcedMode?: 'word' | 'excel') => {
    setStatusError(null);

    if (file.size === 0) {
      setStatusError(
        `الملف "${file.name}" فارغ (0 بايت) أو حجب مدير الملفات الوصول إليه. جرب اختياره عبر تطبيق «ملفاتي» الافتراضي في أندرويد.`
      );
      return;
    }

    const ext = file.name.split('.').pop()?.toLowerCase() || '';
    const targetMode: 'word' | 'excel' =
      forcedMode ||
      (ext === 'pdf'
        ? pdfTargetContainer
        : ['xlsx', 'xls', 'csv', 'tsv'].includes(ext)
        ? 'excel'
        : 'word');

    if (ext === 'docx' || ext === 'doc' || (ext === 'pdf' && targetMode === 'word')) {
      const universalRes = await UniversalImporter.importFile(file);
      if (universalRes.success && universalRes.htmlContent) {
        dispatchWordHtmlToEditor(file.name, universalRes.htmlContent, universalRes.wordPartial);
        onClose();
        return;
      } else {
        // إظهار السبب الحقيقي بدلاً من إخفائه
        setStatusError(universalRes.error || `فشل استخراج محتوى الملف "${file.name}".`);
        return;
      }
    }

    await onImportDroppedFile(file, targetMode, openAsReadMode);
    onClose();
  };

  const handleOpenQuickItem = async (item: QuickLocalItem) => {
    setStatusError(null);
    setOpeningId(item.id);
    try {
      if (item.wordState) {
        onLoadSavedWordDoc(item.wordState, openAsReadMode);
        onClose();
        return;
      }
      if (item.excelState) {
        onLoadSavedExcelDoc(item.excelState, openAsReadMode);
        onClose();
        return;
      }

      // البحث في مكتبة التطبيق المحلية
      try {
        const rawLocal = localStorage.getItem('office_local_documents') || '[]';
        const localDocs = JSON.parse(rawLocal);
        const found = localDocs.find(
          (d: any) =>
            d.title === item.title ||
            d.id === item.id ||
            d.id === item.id.replace('dev_', '')
        );
        if (found) {
          if (found.wordState) {
            onLoadSavedWordDoc(found.wordState, openAsReadMode);
            onClose();
            return;
          }
          if (found.excelState) {
            onLoadSavedExcelDoc(found.excelState, openAsReadMode);
            onClose();
            return;
          }
          if (found.content && (found.mode === 'word' || !found.mode)) {
            dispatchWordHtmlToEditor(found.title, found.content);
            onClose();
            return;
          }
          if (found.sheets && found.mode === 'excel') {
            onLoadSavedExcelDoc(
              { title: found.title, sheets: found.sheets, activeSheetId: found.sheets[0]?.id || 'sheet_1' },
              openAsReadMode
            );
            onClose();
            return;
          }
        }
      } catch {}

      // قراءة الملف من ذاكرة الجهاز عبر fileSystemService أولاً للحصول على كائن File حقيقي (ArrayBuffer سليم)
      const file = await fileSystemService.readDeviceDocumentAsFile(item.title, item.uri);
      if (file) {
        const targetMode = item.format === 'pdf' ? pdfTargetContainer : item.mode;
        await processSelectedFile(file, targetMode);
        return;
      }

      // محاولة احتياطية عبر UniversalImporter إذا فشل fileSystemService
      const ext = item.format.toLowerCase();
      if (ext === 'docx' || ext === 'doc' || (ext === 'pdf' && pdfTargetContainer === 'word')) {
        const universalRes = await UniversalImporter.importFile(item.uri || item.title);
        if (universalRes.success && universalRes.htmlContent) {
          dispatchWordHtmlToEditor(item.title, universalRes.htmlContent, universalRes.wordPartial);
          onClose();
          return;
        }
        setStatusError(
          universalRes.error ||
            `تعذر قراءة الملف "${item.title}" من المسار المحلي (${item.uri || 'غير محدد'}).`
        );
        return;
      }

      setStatusError(`تعذر قراءة الملف "${item.title}" من الذاكرة المحلية. استخدم زر اختيار الملف من الجهاز.`);
    } catch (err: any) {
      setStatusError(err?.message || 'حدث خطأ غير متوقع أثناء فتح المستند المحدد.');
    } finally {
      setOpeningId(null);
    }
  };

  // فتح منتقي الملفات بأمان دون إغلاق الـ Modal مسبقاً
  const triggerSafePicker = (preferredMode: 'word' | 'excel') => {
    setStatusError(null);
    pendingModeRef.current = preferredMode;

    // 1. تفعيل المدخل المدمج مباشرة (الأكثر موثوقية في متصفح Brave وأندرويد)
    if (directInputRef.current) {
      directInputRef.current.value = '';
      directInputRef.current.click();
    } else {
      onTriggerNativePicker({
        accept: '*/*',
        preferredMode,
        openAsReadMode,
      });
    }
  };

  const handleDirectInputChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setOpeningId('picker_file');
    try {
      await processSelectedFile(file, pendingModeRef.current);
    } finally {
      setOpeningId(null);
      e.target.value = '';
    }
  };

  const handleDropFiles = async (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    const file = e.dataTransfer?.files?.[0];
    if (!file) return;
    await processSelectedFile(file);
  };

  if (!isOpen) return null;

  return (
    <div
      className="fixed inset-0 z-[130] bg-slate-950/70 backdrop-blur-xs flex items-center justify-center p-2 sm:p-4"
      dir="rtl"
      onClick={onClose}
    >
      {/* مدخل ملفات عام بدون قيود MIME صارمة لتجنب حظر أندرويد لملفات DOCX/PDF */}
      <input
        ref={directInputRef}
        type="file"
        accept="*/*"
        onChange={handleDirectInputChange}
        className="hidden"
      />

      <div
        className="bg-white text-slate-900 rounded-2xl shadow-2xl border border-slate-200 w-full max-w-2xl max-h-[92vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="bg-gradient-to-l from-slate-900 via-blue-950 to-slate-900 text-white px-4 py-3 flex items-center justify-between border-b border-slate-700">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-xl bg-blue-600/30 border border-blue-400/40 flex items-center justify-center">
              <FolderOpen className="w-5 h-5 text-blue-300" />
            </div>
            <div>
              <h2 className="font-black text-sm sm:text-base">
                فتح واستيراد المستندات (DOCX • PDF • XLSX)
              </h2>
              <p className="text-[11px] text-slate-300">
                قراءة وكتابة وتحرير وتنسيق فوري في {activeMode === 'word' ? 'محرر وورد' : 'معالج جداول إكسل'}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg hover:bg-white/10 text-slate-300 hover:text-white transition cursor-pointer"
            title="إغلاق"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-3.5 sm:p-4 space-y-3.5 bg-slate-50">
          {/* Open Mode & PDF Container Selector */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 bg-white p-2.5 rounded-xl border border-slate-200 shadow-2xs">
            <div className="flex flex-col gap-1">
              <span className="text-[10.5px] font-bold text-slate-500">وضع الفتح بعد الاستيراد:</span>
              <div className="grid grid-cols-2 gap-1 bg-slate-100 p-1 rounded-lg">
                <button
                  type="button"
                  onClick={() => setOpenAsReadMode(false)}
                  className={`flex items-center justify-center gap-1 py-1.5 px-2 rounded-md text-[11px] font-bold transition cursor-pointer ${
                    !openAsReadMode
                      ? 'bg-blue-600 text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <Edit3 className="w-3.5 h-3.5" />
                  <span>تحرير وتنسيق كامل</span>
                </button>
                <button
                  type="button"
                  onClick={() => setOpenAsReadMode(true)}
                  className={`flex items-center justify-center gap-1 py-1.5 px-2 rounded-md text-[11px] font-bold transition cursor-pointer ${
                    openAsReadMode
                      ? 'bg-amber-600 text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <Eye className="w-3.5 h-3.5" />
                  <span>قراءة واستعراض</span>
                </button>
              </div>
            </div>

            <div className="flex flex-col gap-1">
              <span className="text-[10.5px] font-bold text-slate-500 flex items-center gap-1">
                <ArrowLeftRight className="w-3 h-3 text-rose-500" />
                <span>وجهة فتح ملفات PDF:</span>
              </span>
              <div className="grid grid-cols-2 gap-1 bg-slate-100 p-1 rounded-lg">
                <button
                  type="button"
                  onClick={() => setPdfTargetContainer('word')}
                  className={`flex items-center justify-center gap-1 py-1.5 px-2 rounded-md text-[11px] font-bold transition cursor-pointer ${
                    pdfTargetContainer === 'word'
                      ? 'bg-indigo-600 text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <FileText className="w-3.5 h-3.5" />
                  <span>تحرير في وورد</span>
                </button>
                <button
                  type="button"
                  onClick={() => setPdfTargetContainer('excel')}
                  className={`flex items-center justify-center gap-1 py-1.5 px-2 rounded-md text-[11px] font-bold transition cursor-pointer ${
                    pdfTargetContainer === 'excel'
                      ? 'bg-emerald-600 text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  <span>جدول في إكسل</span>
                </button>
              </div>
            </div>
          </div>

          {/* Primary Universal Android-Safe Picker + Drag & Drop Zone */}
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDropFiles}
            className={`rounded-2xl border-2 border-dashed p-4 text-center transition ${
              isDragging
                ? 'border-blue-600 bg-blue-50'
                : 'border-slate-300 bg-white hover:border-blue-400'
            }`}
          >
            <div className="flex flex-col items-center gap-2">
              <div className="w-11 h-11 rounded-2xl bg-blue-50 border border-blue-200 flex items-center justify-center text-blue-600">
                <Upload className="w-6 h-6" />
              </div>
              <div className="text-xs sm:text-sm font-black text-slate-800">
                اختر ملفاً من الهاتف أو اسحبه وأفلته هنا مباشرة
              </div>
              <p className="text-[11px] text-slate-500">
                يدعم استيراد وفتح وقراءة وتحرير وتنسيق: <b>DOCX / DOC / PDF / XLSX / XLS / CSV / TXT</b>
              </p>

              <button
                type="button"
                disabled={openingId === 'picker_file'}
                onClick={() =>
                  triggerSafePicker(activeMode === 'excel' ? 'excel' : pdfTargetContainer)
                }
                className="mt-1 flex items-center justify-center gap-2 px-5 py-2.5 bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-700 hover:to-indigo-700 disabled:opacity-60 text-white rounded-xl font-black text-xs sm:text-sm shadow-md transition active:scale-95 cursor-pointer w-full sm:w-auto"
              >
                <FolderOpen className="w-4 h-4" />
                <span>
                  {openingId === 'picker_file'
                    ? 'جارٍ قراءة واستيراد الملف...'
                    : 'اختيار ملف من ذاكرة الجهاز (الوضع الشامل لأندرويد)'}
                </span>
              </button>
            </div>
          </div>

          {/* Format-Specific Quick Open Cards */}
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
            <button
              type="button"
              onClick={() => triggerSafePicker('word')}
              className="flex items-center gap-2.5 p-3 rounded-xl bg-blue-50 hover:bg-blue-100 border border-blue-200 text-right transition cursor-pointer active:scale-98"
            >
              <div className="w-9 h-9 rounded-lg bg-blue-600 text-white flex items-center justify-center shrink-0">
                <FileText className="w-5 h-5" />
              </div>
              <div className="min-w-0">
                <div className="font-black text-xs text-blue-950">فتح مستند Word</div>
                <div className="text-[10px] text-blue-700 truncate">DOCX / DOC للكتابة والتنسيق</div>
              </div>
            </button>

            <button
              type="button"
              onClick={() => triggerSafePicker(pdfTargetContainer)}
              className="flex items-center gap-2.5 p-3 rounded-xl bg-rose-50 hover:bg-rose-100 border border-rose-200 text-right transition cursor-pointer active:scale-98"
            >
              <div className="w-9 h-9 rounded-lg bg-rose-600 text-white flex items-center justify-center shrink-0">
                <FileText className="w-5 h-5" />
              </div>
              <div className="min-w-0">
                <div className="font-black text-xs text-rose-950">فتح ملف PDF</div>
                <div className="text-[10px] text-rose-700 truncate">
                  {pdfTargetContainer === 'word' ? 'تحرير وتنسيق في وورد' : 'استيراد كجدول في إكسل'}
                </div>
              </div>
            </button>

            <button
              type="button"
              onClick={() => triggerSafePicker('excel')}
              className="flex items-center gap-2.5 p-3 rounded-xl bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 text-right transition cursor-pointer active:scale-98"
            >
              <div className="w-9 h-9 rounded-lg bg-emerald-600 text-white flex items-center justify-center shrink-0">
                <FileSpreadsheet className="w-5 h-5" />
              </div>
              <div className="min-w-0">
                <div className="font-black text-xs text-emerald-950">فتح مصنف Excel</div>
                <div className="text-[10px] text-emerald-700 truncate">XLSX / XLS / CSV للجداول</div>
              </div>
            </button>
          </div>

          {statusError && (
            <div className="flex items-center gap-2 bg-rose-50 border border-rose-200 text-rose-800 rounded-xl p-2.5 text-xs font-bold">
              <AlertCircle className="w-4 h-4 text-rose-600 shrink-0" />
              <span>{statusError}</span>
            </div>
          )}

          {/* Local & Android Saved Documents Quick List */}
          <div className="bg-white rounded-xl border border-slate-200 p-3 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <div className="flex items-center gap-1.5 font-black text-xs text-slate-800">
                <Smartphone className="w-4 h-4 text-purple-600" />
                <span>المستندات المتاحة في ذاكرة التطبيق والهاتف ({localItems.length})</span>
              </div>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={refreshQuickLocalFiles}
                  className="flex items-center gap-1 px-2 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 text-[10.5px] font-bold cursor-pointer"
                >
                  <RefreshCw className={`w-3 h-3 ${isScanning ? 'animate-spin' : ''}`} />
                  <span>تحديث</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    onClose();
                    onOpenFullStorageModal();
                  }}
                  className="flex items-center gap-1 px-2 py-1 rounded-lg bg-purple-100 hover:bg-purple-200 text-purple-800 text-[10.5px] font-bold cursor-pointer"
                >
                  <HardDrive className="w-3 h-3" />
                  <span>إدارة الذاكرة</span>
                </button>
              </div>
            </div>

            {localItems.length === 0 ? (
              <div className="text-center py-4 text-xs text-slate-500">
                لا توجد مستندات محفوظة محلياً بعد — استخدم زر اختيار الملف من الجهاز بالأعلى.
              </div>
            ) : (
              <div className="max-h-48 overflow-y-auto divide-y divide-slate-100">
                {localItems.map((item) => (
                  <div
                    key={item.id}
                    className="py-2 flex items-center justify-between gap-2 hover:bg-slate-50 px-1.5 rounded-lg transition"
                  >
                    <div className="flex items-center gap-2 min-w-0">
                      {item.mode === 'excel' ? (
                        <FileSpreadsheet className="w-4 h-4 text-emerald-600 shrink-0" />
                      ) : (
                        <FileText
                          className={`w-4 h-4 shrink-0 ${
                            item.format === 'pdf' ? 'text-rose-600' : 'text-blue-600'
                          }`}
                        />
                      )}
                      <div className="min-w-0">
                        <div className="text-xs font-bold text-slate-800 truncate">{item.title}</div>
                        <div className="text-[10px] text-slate-500 flex items-center gap-1.5">
                          <span className="uppercase font-mono font-bold">
                            {item.format || (item.mode === 'excel' ? 'xlsx' : 'docx')}
                          </span>
                          <span>•</span>
                          <span>{item.source === 'device' ? 'تخزين الجهاز' : 'مكتبة التطبيق'}</span>
                        </div>
                      </div>
                    </div>

                    <button
                      type="button"
                      disabled={openingId === item.id}
                      onClick={() => handleOpenQuickItem(item)}
                      className="flex items-center gap-1 px-2.5 py-1 rounded-lg bg-blue-600 hover:bg-blue-700 disabled:opacity-50 text-white text-[11px] font-bold shrink-0 cursor-pointer"
                    >
                      <CheckCircle2 className="w-3 h-3" />
                      <span>{openingId === item.id ? 'جارٍ الفتح...' : 'فتح'}</span>
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

export default FileOpenModal;
