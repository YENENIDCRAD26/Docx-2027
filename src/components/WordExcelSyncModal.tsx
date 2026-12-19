import React, { useEffect, useMemo, useState } from 'react';
import {
  ArrowLeftRight,
  CheckCircle2,
  Cloud,
  FileSpreadsheet,
  FileText,
  HardDrive,
  Layers,
  Link2,
  ListChecks,
  RefreshCw,
  Sparkles,
  Target,
  X,
} from 'lucide-react';
import { AppMode, ExcelSheet, ExcelState, WordDocumentState } from '../types';
import {
  buildWordSummaryContainerHtml,
  collectAllDocumentsSummaries,
  LinkedDocumentSummaryItem,
  syncWordItemsToExcelSheet,
  upsertSyncSummaryIntoWordHtml,
} from '../utils/wordExcelSync';

interface WordExcelSyncModalProps {
  isOpen: boolean;
  onClose: () => void;
  mode: AppMode;
  wordState: WordDocumentState;
  excelState: ExcelState;
  autoSyncEnabled: boolean;
  onToggleAutoSync: () => void;
  onInsertOrUpdateSummaryInWord: (nextContentHtml: string, replacedExisting: boolean, totalDocs: number) => void;
  onSyncWordToExcelSheet: (sheets: ExcelSheet[], activeSheetId: string, importedCount: number) => void;
  onSwitchMode?: (nextMode: AppMode) => void;
  onOpenHyperlinkModal?: () => void;
}

type SyncScope = 'all' | 'active-both' | 'active-excel';

export const WordExcelSyncModal: React.FC<WordExcelSyncModalProps> = ({
  isOpen,
  onClose,
  mode,
  wordState,
  excelState,
  autoSyncEnabled,
  onToggleAutoSync,
  onInsertOrUpdateSummaryInWord,
  onSyncWordToExcelSheet,
  onSwitchMode,
  onOpenHyperlinkModal,
}) => {
  const [scope, setScope] = useState<SyncScope>('all');
  const [includeLocal, setIncludeLocal] = useState(true);
  const [includeCloud, setIncludeCloud] = useState(true);
  const [includeExcelDetailTable, setIncludeExcelDetailTable] = useState(true);
  const [insertPosition, setInsertPosition] = useState<'replace-or-top' | 'replace-or-bottom'>('replace-or-top');
  const [summaries, setSummaries] = useState<LinkedDocumentSummaryItem[]>([]);
  const [isScanning, setIsScanning] = useState(false);
  const [scanError, setScanError] = useState<string | null>(null);

  const hasExistingSummaryBlock = useMemo(() => {
    return /data-word-excel-sync-summary=["']true["']/i.test(wordState.contentHtml || '');
  }, [wordState.contentHtml]);

  const runScan = async () => {
    setIsScanning(true);
    setScanError(null);
    try {
      const collected = await collectAllDocumentsSummaries(
        wordState,
        { title: excelState.title, sheets: excelState.sheets },
        {
          includeLocal: scope === 'all' && includeLocal,
          includeCloud: scope === 'all' && includeCloud,
        }
      );
      setSummaries(collected);
    } catch (err) {
      console.error('WordExcelSyncModal scan error:', err);
      setScanError('تعذر قراءة بعض المستندات السحابية، تم عرض المستندات النشطة والمحلية المتاحة.');
    } finally {
      setIsScanning(false);
    }
  };

  useEffect(() => {
    if (isOpen) {
      runScan();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isOpen, scope, includeLocal, includeCloud]);

  const visibleSummaries = useMemo(() => {
    if (scope === 'active-excel') {
      return summaries.filter((s) => s.source === 'active-excel');
    }
    if (scope === 'active-both') {
      return summaries.filter((s) => s.source === 'active-word' || s.source === 'active-excel');
    }
    return summaries;
  }, [summaries, scope]);

  if (!isOpen) return null;

  const handleApplySummaryToWord = (switchToWordAfter = true) => {
    const targetList = visibleSummaries.length > 0 ? visibleSummaries : summaries;
    const scopeLabel =
      scope === 'active-excel'
        ? 'خلاصة مصنف إكسل النشط'
        : scope === 'active-both'
        ? 'مستند وورد ومصنف إكسل النشطان'
        : 'كافة المستندات (النشطة والمحفوظة محلياً وسحابياً)';

    const blockHtml = buildWordSummaryContainerHtml(targetList, {
      scopeLabel,
      includeExcelDetailTable,
      activeExcel: {
        title: excelState.title,
        sheets: excelState.sheets,
        activeSheetId: excelState.activeSheetId,
      },
    });

    const { html: nextHtml, replacedExisting } = upsertSyncSummaryIntoWordHtml(
      wordState.contentHtml,
      blockHtml,
      insertPosition
    );

    onInsertOrUpdateSummaryInWord(nextHtml, replacedExisting, targetList.length);
    if (switchToWordAfter && mode !== 'word' && onSwitchMode) {
      onSwitchMode('word');
    }
    onClose();
  };

  const handlePushWordToExcel = (switchToExcelAfter = true) => {
    const result = syncWordItemsToExcelSheet(wordState, excelState);
    onSyncWordToExcelSheet(result.sheets, result.activeSheetId, result.importedCount);
    if (switchToExcelAfter && mode !== 'excel' && onSwitchMode) {
      onSwitchMode('excel');
    }
    onClose();
  };

  const sourceBadge = (source: LinkedDocumentSummaryItem['source']) => {
    switch (source) {
      case 'active-word':
        return { label: 'وورد نشط', cls: 'bg-blue-100 text-blue-800 border-blue-200' };
      case 'active-excel':
        return { label: 'إكسل نشط', cls: 'bg-emerald-100 text-emerald-800 border-emerald-200' };
      case 'local':
        return { label: 'محلي', cls: 'bg-amber-100 text-amber-800 border-amber-200' };
      case 'cloud':
        return { label: 'سحابي', cls: 'bg-indigo-100 text-indigo-800 border-indigo-200' };
    }
  };

  return (
    <div
      className="fixed inset-0 z-[180] bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-3 sm:p-4"
      dir="rtl"
      onClick={onClose}
    >
      <div
        className="bg-white w-full max-w-4xl max-h-[90vh] rounded-2xl shadow-2xl border border-slate-200 flex flex-col overflow-hidden text-right"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Modal Header */}
        <div className="bg-gradient-to-l from-emerald-800 via-teal-800 to-blue-900 text-white px-5 py-3.5 flex items-center justify-between shrink-0">
          <div className="flex items-center gap-3">
            <div className="w-9 h-9 rounded-xl bg-white/15 border border-white/25 flex items-center justify-center shrink-0">
              <ArrowLeftRight className="w-5 h-5 text-emerald-200" />
            </div>
            <div>
              <h2 className="text-sm sm:text-base font-extrabold leading-tight">
                ربط ومزامنة مستندات وورد مع جداول إكسل والخلاصة التنفيذية
              </h2>
              <p className="text-[11px] text-emerald-100/90 mt-0.5">
                استخلاص الهدف المختصر وأبرز البنود من كافة المستندات وإدراجها أو تحديثها داخل حاوية محرر وورد
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg bg-white/10 hover:bg-white/20 text-white transition cursor-pointer"
            title="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Controls Bar */}
        <div className="bg-slate-50 border-b border-slate-200 px-5 py-3 space-y-3 shrink-0">
          <div className="flex flex-wrap items-center justify-between gap-2">
            {/* Scope Selector */}
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="text-xs font-bold text-slate-700 ml-1">نطاق الخلاصة:</span>
              {(
                [
                  { id: 'all', label: 'كافة المستندات (النشطة والمحفوظة)' },
                  { id: 'active-both', label: 'وورد + إكسل النشطان فقط' },
                  { id: 'active-excel', label: 'جدول إكسل النشط فقط' },
                ] as const
              ).map((opt) => (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => setScope(opt.id)}
                  className={`px-2.5 py-1.5 rounded-lg text-xs font-bold border transition cursor-pointer ${
                    scope === opt.id
                      ? 'bg-emerald-700 text-white border-emerald-800 shadow-xs'
                      : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  {opt.label}
                </button>
              ))}
            </div>

            <button
              type="button"
              onClick={runScan}
              disabled={isScanning}
              className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white hover:bg-blue-50 text-blue-700 border border-blue-200 text-xs font-bold transition cursor-pointer disabled:opacity-50"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${isScanning ? 'animate-spin' : ''}`} />
              <span>{isScanning ? 'جاري الفحص...' : 'إعادة فحص المستندات'}</span>
            </button>
          </div>

          {/* Toggles Row */}
          <div className="flex flex-wrap items-center gap-3 text-xs">
            {scope === 'all' && (
              <>
                <label className="flex items-center gap-1.5 cursor-pointer bg-white px-2.5 py-1 rounded-lg border border-slate-200 text-slate-700 font-semibold">
                  <input
                    type="checkbox"
                    checked={includeLocal}
                    onChange={(e) => setIncludeLocal(e.target.checked)}
                    className="accent-emerald-600 rounded"
                  />
                  <HardDrive className="w-3.5 h-3.5 text-amber-600" />
                  <span>تضمين المحفوظات المحلية</span>
                </label>

                <label className="flex items-center gap-1.5 cursor-pointer bg-white px-2.5 py-1 rounded-lg border border-slate-200 text-slate-700 font-semibold">
                  <input
                    type="checkbox"
                    checked={includeCloud}
                    onChange={(e) => setIncludeCloud(e.target.checked)}
                    className="accent-indigo-600 rounded"
                  />
                  <Cloud className="w-3.5 h-3.5 text-indigo-600" />
                  <span>تضمين المستندات السحابية</span>
                </label>
              </>
            )}

            <label className="flex items-center gap-1.5 cursor-pointer bg-white px-2.5 py-1 rounded-lg border border-slate-200 text-slate-700 font-semibold">
              <input
                type="checkbox"
                checked={includeExcelDetailTable}
                onChange={(e) => setIncludeExcelDetailTable(e.target.checked)}
                className="accent-emerald-600 rounded"
              />
              <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600" />
              <span>تضمين جدول إكسل النشط داخل الخلاصة</span>
            </label>

            <button
              type="button"
              onClick={onToggleAutoSync}
              className={`flex items-center gap-1.5 px-2.5 py-1 rounded-lg border text-xs font-bold transition cursor-pointer ${
                autoSyncEnabled
                  ? 'bg-emerald-50 border-emerald-300 text-emerald-800'
                  : 'bg-white border-slate-300 text-slate-600'
              }`}
              title="تحديث حاوية الخلاصة المرتبطة في وورد تلقائياً عند العودة من إكسل"
            >
              <CheckCircle2 className={`w-3.5 h-3.5 ${autoSyncEnabled ? 'text-emerald-600' : 'text-slate-400'}`} />
              <span>مزامنة تلقائية عند التبديل: {autoSyncEnabled ? 'مفعّلة' : 'يدوية'}</span>
            </button>
          </div>

          {/* Existing summary status & insertion position */}
          <div className="flex flex-wrap items-center justify-between gap-2 pt-1 border-t border-slate-200/80 text-[11px]">
            {hasExistingSummaryBlock ? (
              <div className="flex items-center gap-1.5 text-emerald-800 font-bold bg-emerald-50 border border-emerald-200 px-2.5 py-1 rounded-lg">
                <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                <span>توجد حاوية خلاصة متزامنة داخل مستند وورد — سيتم تحديثها في موضعها تلقائياً دون تكرار.</span>
              </div>
            ) : (
              <div className="flex items-center gap-2 text-slate-700">
                <span className="font-bold">موضع إدراج الخلاصة في محرر وورد:</span>
                <button
                  type="button"
                  onClick={() => setInsertPosition('replace-or-top')}
                  className={`px-2 py-0.5 rounded border font-bold cursor-pointer ${
                    insertPosition === 'replace-or-top'
                      ? 'bg-blue-600 text-white border-blue-700'
                      : 'bg-white text-slate-700 border-slate-300'
                  }`}
                >
                  بداية المستند (فوق النص)
                </button>
                <button
                  type="button"
                  onClick={() => setInsertPosition('replace-or-bottom')}
                  className={`px-2 py-0.5 rounded border font-bold cursor-pointer ${
                    insertPosition === 'replace-or-bottom'
                      ? 'bg-blue-600 text-white border-blue-700'
                      : 'bg-white text-slate-700 border-slate-300'
                  }`}
                >
                  نهاية المستند (تحت النص)
                </button>
              </div>
            )}

            <span className="text-slate-500 font-semibold">
              إجمالي المستندات المكتشفة: <strong className="text-slate-800">{visibleSummaries.length}</strong>
            </span>
          </div>
        </div>

        {/* Discovered Documents Summary Cards */}
        <div className="flex-1 overflow-y-auto p-4 sm:p-5 space-y-3 bg-slate-100/60">
          {scanError && (
            <div className="p-2.5 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 text-xs font-semibold">
              {scanError}
            </div>
          )}

          {isScanning && visibleSummaries.length === 0 ? (
            <div className="py-12 text-center text-slate-500 text-xs font-bold flex flex-col items-center gap-2">
              <RefreshCw className="w-6 h-6 text-emerald-600 animate-spin" />
              <span>جاري استخلاص الأهداف والبنود من المستندات...</span>
            </div>
          ) : visibleSummaries.length === 0 ? (
            <div className="py-10 text-center text-slate-500 text-xs font-semibold">
              لا توجد مستندات مطابقة للنطاق المحدد.
            </div>
          ) : (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
              {visibleSummaries.map((doc) => {
                const badge = sourceBadge(doc.source);
                return (
                  <div
                    key={doc.id}
                    className="bg-white rounded-xl border border-slate-200 shadow-2xs p-3.5 flex flex-col gap-2.5 hover:border-emerald-300 transition"
                  >
                    <div className="flex items-start justify-between gap-2 border-b border-slate-100 pb-2">
                      <div className="flex items-center gap-2 min-w-0">
                        <div
                          className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 ${
                            doc.mode === 'excel'
                              ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                              : 'bg-blue-50 text-blue-700 border border-blue-200'
                          }`}
                        >
                          {doc.mode === 'excel' ? (
                            <FileSpreadsheet className="w-4 h-4" />
                          ) : (
                            <FileText className="w-4 h-4" />
                          )}
                        </div>
                        <div className="min-w-0">
                          <h3 className="text-xs font-extrabold text-slate-900 truncate" title={doc.title}>
                            {doc.title}
                          </h3>
                          <p className="text-[10px] text-slate-500 font-medium truncate">{doc.metricsSummary}</p>
                        </div>
                      </div>

                      <div className="flex items-center gap-1 shrink-0">
                        <span className={`px-2 py-0.5 rounded-md border text-[10px] font-bold ${badge.cls}`}>
                          {badge.label}
                        </span>
                      </div>
                    </div>

                    {/* Goal */}
                    <div className="bg-slate-50 border border-slate-200/80 rounded-lg p-2">
                      <div className="flex items-center gap-1 text-[10.5px] font-extrabold text-emerald-800 mb-0.5">
                        <Target className="w-3 h-3 text-emerald-600 shrink-0" />
                        <span>الهدف المختصر:</span>
                      </div>
                      <p className="text-[11px] text-slate-700 leading-relaxed">{doc.goal}</p>
                    </div>

                    {/* Items */}
                    <div>
                      <div className="flex items-center gap-1 text-[10.5px] font-extrabold text-blue-800 mb-1">
                        <ListChecks className="w-3 h-3 text-blue-600 shrink-0" />
                        <span>أبرز البنود ({doc.items.length}):</span>
                      </div>
                      {doc.items.length > 0 ? (
                        <ul className="space-y-1 text-[11px] text-slate-700">
                          {doc.items.slice(0, 4).map((item, idx) => (
                            <li key={idx} className="flex items-start gap-1.5 leading-snug">
                              <span className="text-emerald-600 font-bold mt-0.5">•</span>
                              <span className="line-clamp-2">{item}</span>
                            </li>
                          ))}
                        </ul>
                      ) : (
                        <p className="text-[11px] text-slate-400">لا توجد بنود تفصيلية بعد</p>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>

        {/* Footer Actions */}
        <div className="bg-white border-t border-slate-200 px-5 py-3 flex flex-wrap items-center justify-between gap-2 shrink-0">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => handleApplySummaryToWord(true)}
              disabled={isScanning}
              className="flex items-center gap-2 px-4 py-2 rounded-xl bg-gradient-to-r from-emerald-600 to-teal-700 hover:from-emerald-700 hover:to-teal-800 text-white text-xs font-extrabold shadow-md transition active:scale-95 cursor-pointer disabled:opacity-50"
            >
              <Sparkles className="w-4 h-4 text-amber-200" />
              <span>
                {hasExistingSummaryBlock
                  ? 'تحديث الخلاصة المتزامنة في محرر وورد'
                  : 'إنشاء وإدراج الخلاصة في محرر وورد'}
              </span>
            </button>

            <button
              type="button"
              onClick={() => handlePushWordToExcel(true)}
              className="flex items-center gap-2 px-3.5 py-2 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-xs font-extrabold shadow-sm transition active:scale-95 cursor-pointer"
            >
              <Layers className="w-4 h-4 text-blue-100" />
              <span>مزامنة بنود وورد إلى جدول إكسل</span>
            </button>

            {onOpenHyperlinkModal && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenHyperlinkModal();
                }}
                className="flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-indigo-50 hover:bg-indigo-100 text-indigo-800 border border-indigo-200 text-xs font-extrabold transition active:scale-95 cursor-pointer"
              >
                <Link2 className="w-4 h-4 text-indigo-600" />
                <span>إدراج ارتباط تشعبي موحّد</span>
              </button>
            )}
          </div>

          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold transition cursor-pointer"
          >
            إغلاق
          </button>
        </div>
      </div>
    </div>
  );
};
