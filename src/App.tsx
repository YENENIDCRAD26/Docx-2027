import React, { useState, useRef, useEffect, useCallback, useMemo, useDeferredValue } from 'react';
import { CheckCircle2, HardDrive, Cloud, X, Sparkles } from 'lucide-react';
import { useSmartInputSurfaceSwitcher } from './hooks/useSmartInputSurfaceSwitcher';
import { 
  AppMode, 
  WordDocumentState, 
  ExcelState, 
  CellData, 
  WordRibbonTab, 
  ExcelRibbonTab,
  SheetImage,
  SheetChart,
  ExcelSheet
} from './types';
import { initialWordDocument, initialExcelData, initialDocumentState, currentOfficeVersion, generateBlank5PagesDocumentHtml } from './data/initialData';
import { DEFAULT_PAGE_BREAK_HTML } from './data/defaultDocument';

import { TopHeader } from './components/TopHeader';
import { UnifiedTopRibbonBar } from './components/UnifiedTopRibbonBar';
import { DocumentMenuModal } from './components/DocumentMenuModal';
import { BottomStatusBarWithModifiers } from './components/BottomStatusBarWithModifiers';
import { WordRibbon } from './components/WordEditor/WordRibbon';
import { WordEditor, WordEditorAction } from './components/WordEditor/WordEditor';
import { ExcelRibbon } from './components/ExcelEditor/ExcelRibbon';
import { ExcelGrid } from './components/ExcelEditor/ExcelGrid';
import { ExcelChartModal } from './components/ExcelEditor/ExcelChartModal';
import { extractChartDataFromRange } from './components/ExcelEditor/ExcelChartOverlay';
import { DocumentSimulatorModal } from './components/DocumentSimulatorModal';
import { ExcelSimulatorModal } from './components/ExcelEditor/ExcelSimulatorModal';
import { SaveAsModal } from './components/SaveAsModal';
import { PdfExportModal } from './components/PdfExportModal';
import { PrintPreviewModal } from './components/PrintPreviewModal';
import { ImageInsertModal, ExcelImageInsertPayload } from './components/WordEditor/ImageInsertModal';
import type { ActiveWordImageFormatState } from './utils/imageProcessing';
import type { ActiveWordTableFormatState } from './utils/tableProcessing';
import { DocumentTemplatesModal } from './components/WordEditor/DocumentTemplatesModal';
import { InsertTableModal, TableInsertOptions } from './components/WordEditor/InsertTableModal';
import { DocumentTemplateLibrary } from './components/DocumentTemplateLibrary';
import { LocalDocumentsModal } from './components/LocalDocumentsModal';
import {
  DocumentScannerModal,
  type ScannerCaretAnchorInfo,
  type ScannerInsertMode,
} from './components/WordEditor/DocumentScannerModal';
import { PdfPreviewModal } from './components/PdfPreviewModal';
import { AppPermissionsModal } from './components/AppPermissionsModal';
import { ShareDocumentModal } from './components/ShareDocumentModal';
import { CsvExportModal } from './components/CsvExportModal';
import { DocumentStatsModal } from './components/WordEditor/DocumentStatsModal';
import { WordFocusModeModal } from './components/WordEditor/WordFocusModeModal';
import { NewDocumentModal } from './components/WordEditor/NewDocumentModal';
import { CloudStorageModal } from './components/CloudStorageModal';
import { useRealtimeCollaboration } from './hooks/useRealtimeCollaboration';
import { TemplateLibraryModal, Template } from './components/TemplateLibraryModal';
import { saveDocumentLocally, initAutoSync } from './services/offlineSyncService';
import { getDefaultCustomFontStack } from './utils/customFontsManager';
import { CustomWordsManager } from './components/WordEditor/CustomWordsManager';
import { downloadWordAsEPUB } from './utils/epubExporter';
import { addClipboardHistoryItem } from './utils/clipboardHistory';
import { useAndroidFileOpenHandler } from './hooks/useAndroidFileOpenHandler';
import { AndroidOpenIntentModal } from './components/AndroidOpenIntentModal';
import { AndroidExitConfirmationModal } from './components/AndroidExitConfirmationModal';
import { CrashRecoveryModal } from './components/CrashRecoveryModal';
import { KeyboardShortcutsModal } from './components/KeyboardShortcutsModal';
import { WordExcelSyncModal } from './components/WordExcelSyncModal';
import { OfflineModeBanner } from './components/OfflineModeBanner';
import { OfflineModeModal } from './components/OfflineModeModal';
import { HyperlinkModal } from './components/WordEditor/HyperlinkModal';
import type { WordAiPanelTab, WordAiApplyMode } from './components/WordEditor/WordAiDockedPanel';
import { PlatformMiniWindow } from './components/WordEditor/PlatformMiniWindow';
import {
  looksLikeHtmlContent,
  plainTextToPrintHtml,
  sanitizeAiPrintHtml,
} from './utils/aiHtmlSanitizer';
import {
  ExternalAiPlatformId,
  isExternalAiPlatformId,
  isPreparedExternalPromptWrapper,
} from './utils/externalAiPlatforms';
import {
  normalizeCanvaImportedHtml,
  type WordHyperlinkData,
  extractHyperlinkDataFromElement,
  sanitizeHyperlinkUrl,
} from './utils/paperDimensions';
import { App as CapacitorApp } from '@capacitor/app';
import { Capacitor } from '@capacitor/core';
import { memoryManager } from './utils/memoryManager';
import {
  computeDocumentFingerprint,
  markSessionActive,
  markCleanExit,
  persistSavedFingerprint,
  getSavedFingerprint,
  writeRecoverySnapshot,
  checkUncleanShutdownRecovery,
  clearRecoverySnapshot,
  RecoverySnapshotPayload,
} from './utils/crashRecovery';
import {
  buildWordSummaryContainerHtml,
  collectAllDocumentsSummaries,
  syncWordItemsToExcelSheet,
  upsertSyncSummaryIntoWordHtml,
} from './utils/wordExcelSync';

import {
  saveDocumentToFirestore,
  loadDocumentFromFirestore,
  sanitizeFirestoreDocId,
  isCloudSyncAvailable,
  isUserAuthenticatedForCloud,
  signInWithGoogle,
  waitForAuthReady,
} from './firebase';
import { ensureDefaultDownloadFolder } from './services/nativeExportService';
import { fileSystemService } from './services/FileSystemService';
import { UniversalImporter } from './utils/universalImporter';
import { normalizeImportedWordHtml, normalizeEditorListsDirection } from './utils/wordHtmlNormalizer';
import { 
  exportToWordDoc, 
  exportToHTML, 
  exportToText, 
  exportToMarkdown,
  exportToExcelXLSX, 
  exportToExcelXLS,
  exportToCSV, 
  exportWordAsDocx,
  exportWordAsDoc,
  exportWordAsPdf,
  exportWordAsXlsx,
  exportExcelAsPdf,
  exportExcelAsXlsx,
  exportExcelAsXls,
  printWordDocument,
  printExcelDocument,
  parseDocxFile,
  parseExcelFile,
  parseCsvFile,
  parsePdfFile,
  sanitizeDocumentTitle,
  loadAnyDocument,
  materializeFileInMemory,
  buildWordDocxBlob,
  generateDocumentBlob,
  upsertLocalSavedDocument
} from './utils/fileHandlers';
import { validateExtractedPdfContent, normalizeExtractedPdfToEditableHtml } from './utils/pdfTextExtractor';
import { 
  calculateUnifiedPaperDimensionsAndScale, 
  calculateUnifiedDocumentPages, 
  calculateUnifiedDocumentPagesWithMeta,
  reassembleLinkedDocumentHtml,
  mergeLinkedFlowHtml,
  MANUAL_PAGE_BREAK_HTML,
  formatPaperDimensionsLabel,
  buildUnifiedWordPdfOptions,
  flushWordEditorLiveDomSync
} from './utils/paperDimensions';
import { PdfExportOptions } from './types';
import { ShapeCatalogItem, createShapeUid } from './utils/shapeCatalog';
import { 
  colIndexToLetter, 
  parseCellAddress,
  extractCellFormat,
  computeAutoSumTarget,
  AutoSumFunc
} from './utils/excelCalculations';

// مفتاح التخزين الموحد لحالة مستند Word
export const docStateKey = 'office_pro_word_document_state';

// 1. استرجاع البيانات المحفوظة مسبقاً عند تحميل المستند
export const loadSavedDocument = (): Partial<WordDocumentState> | null => {
  try {
    const saved = localStorage.getItem(docStateKey) || localStorage.getItem('office_word_state');
    if (!saved) return null;
    const parsed = JSON.parse(saved);
    if (
      !parsed.contentHtml ||
      parsed.title === '0 - Mazen.doc' ||
      parsed.title === 'لائحة_حصر_المطالبات_وإثبات_خيانة_الأمانة_محكمة_القفر.doc' ||
      parsed.contentHtml.includes('أمام محكمة التمييز') ||
      parsed.contentHtml.includes('إلى فضيلة القاضي/ صدام علي علي الحنظلي، رئيس محكمة القفر الابتدائية الموقر') ||
      parsed.contentHtml.includes('مؤكدين تمسكهم المستمر بمطالبهم الثابتة شفاهاً')
    ) {
      return null;
    }
    return parsed;
  } catch (error) {
    console.error('خطأ في استرجاع المستند المحفوظ:', error);
    return null;
  }
};

// 2. تفعيل الحفظ التلقائي عند التغيير (Debounced Auto-Save every 5 seconds)
export const useAutoSave = (docContent: any, onSaveSuccess?: (timeStr: string) => void) => {
  const saveTimerRef = useRef<NodeJS.Timeout | null>(null);

  useEffect(() => {
    if (saveTimerRef.current) {
      clearTimeout(saveTimerRef.current);
    }

    // الانتظار لمدة 5 ثوانٍ بعد آخر تعديل ثم الحفظ
    saveTimerRef.current = setTimeout(() => {
      try {
        if (docContent) {
          const serialized = JSON.stringify(docContent);
          localStorage.setItem(docStateKey, serialized);
          localStorage.setItem('office_word_state', serialized);

          // حفظ محلي عبر localforage ودفع طابور المزامنة بمعرف صالح
          const docId = sanitizeFirestoreDocId(
            `word_${(docContent.title || 'default_doc').replace(/[^a-zA-Z0-9\u0600-\u06FF_-]/g, '_')}`,
            docContent.title || 'default_doc'
          );
          saveDocumentLocally(docId, docContent.contentHtml || '', docContent.title || 'مستند وورد', {
            mode: 'word',
            wordState: docContent
          });

          const timeStr = new Date().toLocaleTimeString('ar-SA', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
          if (onSaveSuccess) onSaveSuccess(timeStr);
        }
      } catch (err) {
        console.error('فشل الحفظ التلقائي للمستند:', err);
      }
    }, 5000);

    return () => {
      if (saveTimerRef.current) {
        clearTimeout(saveTimerRef.current);
      }
    };
  }, [docContent, onSaveSuccess]);
};

const mergeImportedWordState = (
  prev: WordDocumentState,
  title: string,
  incomingPartial?: Partial<WordDocumentState>
): WordDocumentState => {
  const partial = incomingPartial || {};
  const isFullSavedSnapshot =
    'pageBgColor' in partial ||
    'pageBackground' in partial ||
    'showBorders' in partial ||
    'pageLineStyle' in partial ||
    'watermarkText' in partial;

  if (isFullSavedSnapshot) {
    return {
      ...initialWordDocument,
      ...partial,
      title: partial.title || title || prev.title,
      contentHtml: partial.contentHtml || prev.contentHtml,
    };
  }

  return {
    ...initialWordDocument,
    zoom: prev.zoom ?? initialWordDocument.zoom,
    showRuler: prev.showRuler ?? initialWordDocument.showRuler,
    showMarginGuides: prev.showMarginGuides ?? initialWordDocument.showMarginGuides,
    viewLayoutMode: prev.viewLayoutMode ?? initialWordDocument.viewLayoutMode,
    ...partial,
    title: partial.title || title || prev.title,
    contentHtml: partial.contentHtml || prev.contentHtml,
  };
};

export default function App() {


  // App Mode: 'word' or 'excel'
  const [mode, setMode] = useState<AppMode>(() => {
    try {
      const savedMode = localStorage.getItem('office_app_mode') as AppMode;
      return (savedMode === 'word' || savedMode === 'excel') ? savedMode : 'word';
    } catch {
      return 'word';
    }
  });

  useEffect(() => {
    try {
      localStorage.setItem('office_app_mode', mode);
    } catch {}
  }, [mode]);

  useEffect(() => {
    const cleanup = initAutoSync((msg) => {
      setLastSavedText(msg);
      setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 3500);
    });
    return cleanup;
  }, []);

  const [activePdfSessionId, setActivePdfSessionId] = useState<string | null>(null);

  const handleAppendPdfRecoveredHtml = useCallback(
    (chunkHtml: string, pageResults?: Array<{ pageNumber: number; html: string }>) => {
      const validPageResults = (pageResults || []).filter(
        (pr) => Boolean(pr?.html?.trim()) && validateExtractedPdfContent(pr.html).isValid
      );
      const isChunkValid = Boolean(chunkHtml?.trim()) && validateExtractedPdfContent(chunkHtml).isValid;
      if (validPageResults.length === 0 && !isChunkValid) {
        return;
      }

      setWordState((prev) => {
        const currentRaw = (prev.contentHtml || '').replace(/(?:<p[^>]*>\s*(?:<br\s*\/?>|&nbsp;|\s)*<\/p>\s*)+$/i, '');

        if (validPageResults.length > 0 && typeof DOMParser !== 'undefined') {
          try {
            const parser = new DOMParser();
            const docFrag = parser.parseFromString(`<div>${currentRaw}</div>`, 'text/html');
            const root = docFrag.body.firstElementChild as HTMLElement | null;
            if (root) {
              let mutated = false;
              const unmatchedHtml: string[] = [];

              for (const pr of validPageResults) {
                const isManualFallback = /data-pdf-fallback-page/.test(pr.html);
                const cleanPage = normalizeExtractedPdfToEditableHtml(pr.html, {
                  allowManualFallbackImages: isManualFallback,
                });
                if (!cleanPage || !cleanPage.trim() || !validateExtractedPdfContent(cleanPage).isValid) continue;
                const buildTaggedFrag = () => {
                  const temp = docFrag.createElement('div');
                  temp.innerHTML = cleanPage;
                  const frag = docFrag.createDocumentFragment();
                  const children = Array.from(temp.childNodes);
                  for (const node of children) {
                    if (node.nodeType === 1 && !/data-pdf-fallback-page/.test(cleanPage)) {
                      (node as HTMLElement).setAttribute('data-pdf-ocr-page', String(pr.pageNumber));
                    }
                    frag.appendChild(node);
                  }
                  return frag;
                };

                const existingOcrNodes = Array.from(
                  root.querySelectorAll(`[data-pdf-ocr-page="${pr.pageNumber}"]`)
                );
                const placeholder = root.querySelector(`[data-pdf-fallback-page="${pr.pageNumber}"]`);
                if (existingOcrNodes.length > 0 && !/data-pdf-fallback-page/.test(cleanPage)) {
                  const first = existingOcrNodes[0];
                  first.before(buildTaggedFrag());
                  for (const el of existingOcrNodes) {
                    el.remove();
                  }
                  mutated = true;
                } else if (placeholder) {
                  placeholder.replaceWith(buildTaggedFrag());
                  mutated = true;
                } else if (!/data-pdf-fallback-page/.test(cleanPage)) {
                  const temp = docFrag.createElement('div');
                  temp.innerHTML = cleanPage;
                  for (const el of Array.from(temp.children)) {
                    el.setAttribute('data-pdf-ocr-page', String(pr.pageNumber));
                  }
                  unmatchedHtml.push(temp.innerHTML);
                  mutated = true;
                } else {
                  unmatchedHtml.push(cleanPage);
                }
              }

              if (mutated) {
                const unmatchedJoined = unmatchedHtml.join(`\n${MANUAL_PAGE_BREAK_HTML}\n`);
                const mergedHtml = root.innerHTML.trim()
                  ? (unmatchedJoined ? `${root.innerHTML}\n${MANUAL_PAGE_BREAK_HTML}\n${unmatchedJoined}` : root.innerHTML)
                  : unmatchedJoined;
                const finalNormalized = normalizeImportedWordHtml(mergedHtml);
                if (!validateExtractedPdfContent(finalNormalized).isValid) {
                  return prev;
                }
                return {
                  ...prev,
                  contentHtml: finalNormalized,
                };
              }
            }
          } catch {
            // fallback to append below
          }
        }

        if (!isChunkValid) return prev;
        const cleanChunk = normalizeExtractedPdfToEditableHtml(chunkHtml, {
          allowManualFallbackImages: /data-pdf-fallback-page/.test(chunkHtml),
        });
        if (!cleanChunk || !cleanChunk.trim() || !validateExtractedPdfContent(cleanChunk).isValid) return prev;
        const nextCombined = normalizeImportedWordHtml(
          currentRaw.trim() ? `${currentRaw}\n${MANUAL_PAGE_BREAK_HTML}\n${cleanChunk}` : cleanChunk
        );
        if (!validateExtractedPdfContent(nextCombined).isValid) return prev;
        return {
          ...prev,
          contentHtml: nextCombined,
        };
      });
    },
    []
  );  // Android Open Intent Modal State (تخير المستخدم بين الاستعراض السريع أو التحرير)
  const [intentModalState, setIntentModalState] = useState<{
    isOpen: boolean;
    fileName: string;
    fileSize?: number;
    mode: 'word' | 'excel' | 'pdf' | 'image';
    result?: any;
  }>({
    isOpen: false,
    fileName: '',
    mode: 'word',
  });

  const [pendingConfirmDialog, setPendingConfirmDialog] = useState<{
    title: string;
    message: string;
    confirmLabel: string;
    onConfirm: () => void;
  } | null>(null);

  const [hyperlinkModalState, setHyperlinkModalState] = useState<{
    isOpen: boolean;
    initialData: Partial<WordHyperlinkData> & { isEditing?: boolean };
  }>({
    isOpen: false,
    initialData: { url: 'https://', displayText: '', screenTip: '', type: 'web', isEditing: false },
  });

  // Handle opening Android external documents via "Open With" intent or PWA launchQueue
  useAndroidFileOpenHandler(useCallback(async (fileUriOrFile: string | File) => {
    try {
      setLastSavedText('جاري استقبال واستكشاف الملف الخارجي...');

      // 1. Try UniversalImporter first across native Android and Web
      try {
        const universalRes = await UniversalImporter.importFile(fileUriOrFile);
        if (universalRes.success && (universalRes.htmlContent || universalRes.excelState)) {
          const rawName = typeof fileUriOrFile === 'string'
            ? (fileUriOrFile.split('/').pop()?.replace(/^\d{10,}_/, '') || 'مستند_مستورد.docx')
            : (fileUriOrFile.name || 'مستند_مستورد.docx');
          let fileName = rawName;
          try {
            fileName = decodeURIComponent(fileName.replace(/\+/g, ' '));
          } catch {}
          const ext = fileName.split('.').pop()?.toLowerCase() || '';
          const detectedMode: 'word' | 'excel' | 'pdf' | 'image' =
            ext === 'pdf'
              ? 'pdf'
              : ['png', 'jpg', 'jpeg', 'webp', 'gif'].includes(ext)
              ? 'image'
              : universalRes.mode === 'excel'
              ? 'excel'
              : 'word';

          setIntentModalState({
            isOpen: true,
            fileName,
            fileSize: typeof fileUriOrFile === 'string' ? undefined : fileUriOrFile.size,
            mode: detectedMode,
            result: {
              mode: universalRes.mode || 'word',
              title: universalRes.title || sanitizeDocumentTitle(fileName),
              wordPartial: universalRes.mode !== 'excel'
                ? {
                    ...(universalRes.wordPartial || {}),
                    title: universalRes.title || sanitizeDocumentTitle(fileName),
                    contentHtml: universalRes.htmlContent,
                  }
                : undefined,
              excelState: universalRes.excelState,
              pdfRecoverySessionId: universalRes.pdfRecoverySessionId || null,
            },
          });
          setLastSavedText(`تم التقاط الملف (${sanitizeDocumentTitle(fileName)}). اختر طريقة العرض`);
          return;
        }
      } catch (uniErr) {
        console.warn('UniversalImporter intent attempt notice:', uniErr);
      }

      let file: File;
      let fileName = 'مستند_مستورد.docx';

      if (typeof fileUriOrFile === 'string') {
        const fileFromDevice = await fileSystemService.readDeviceDocumentAsFile(fileUriOrFile);
        if (fileFromDevice) {
          file = fileFromDevice;
          fileName = fileFromDevice.name;
        } else {
          const fetchTarget =
            Capacitor.isNativePlatform() &&
            (fileUriOrFile.startsWith('file://') || fileUriOrFile.startsWith('/'))
              ? Capacitor.convertFileSrc(fileUriOrFile)
              : fileUriOrFile;
          const response = await fetch(fetchTarget);
          const blob = await response.blob();
          let raw = fileUriOrFile.split('/').pop() || 'مستند_مستورد.docx';
          try {
            raw = decodeURIComponent(raw.replace(/\+/g, ' '));
          } catch {}
          fileName = raw;
          file = new File([blob], fileName, { type: blob.type });
        }
      } else {
        file = fileUriOrFile;
        let raw = file.name || 'مستند_مستورد.docx';
        try {
          raw = decodeURIComponent(raw.replace(/\+/g, ' '));
        } catch {}
        fileName = raw;
      }

      const result = await loadAnyDocument(file);
      if (result) {
        const ext = fileName.split('.').pop()?.toLowerCase() || '';
        const detectedMode: 'word' | 'excel' | 'pdf' | 'image' =
          ext === 'pdf'
            ? 'pdf'
            : ['png', 'jpg', 'jpeg', 'webp', 'gif'].includes(ext)
            ? 'image'
            : result.mode === 'excel'
            ? 'excel'
            : 'word';

        // Show choice modal before opening in reader or editor
        setIntentModalState({
          isOpen: true,
          fileName,
          fileSize: file.size,
          mode: detectedMode,
          result,
        });
        setLastSavedText(`تم التقاط المستند (${sanitizeDocumentTitle(fileName)}). اختر طريقة العرض`);
      }
    } catch (err: any) {
      const isNotFound =
        err?.name === 'NotFoundError' ||
        /could not be found|not found/i.test(String(err?.message || ''));
      console.warn('Android file intent notice:', err);
      setLastSavedText(
        isNotFound
          ? 'تعذر الوصول إلى الملف المؤقت على الجهاز؛ يرجى حفظه في التنزيلات ثم فتحه من التطبيق'
          : 'تعذر فتح الملف الخارجي كـ مستند أوفيس'
      );
    }
  }, []));

  const handleApplyIntentChoice = (choiceMode: 'read' | 'edit') => {
    const { result, fileName, mode: fileMode } = intentModalState;
    if (!result) {
      setIntentModalState((prev) => ({ ...prev, isOpen: false }));
      return;
    }

    const cleanDocTitle = sanitizeDocumentTitle(fileName);

    if (choiceMode === 'read') {
      if (fileMode === 'excel' && result.excelState) {
        commitExcelUpdate(() => ({
          ...initialExcelData,
          title: result.title || cleanDocTitle,
          sheets: result.excelState.sheets,
          activeSheetId: result.excelState.sheets[0]?.id || 'sheet_1',
        }), { recordHistory: false });
        setMode('excel');
        setIsReadMode(true);
        setIsPdfPreviewReaderOpen(true);
      } else {
        const rawIncomingHtml = String(result.wordPartial?.contentHtml || '');
        const isIncomingValid = validateExtractedPdfContent(rawIncomingHtml).isValid;
        if (!isIncomingValid && !result.pdfRecoverySessionId) {
          showToast('تم رفض محتوى غير صالح أو رموز مشفّرة قبل الإدراج.', 'error');
          setIntentModalState((prev) => ({ ...prev, isOpen: false }));
          return;
        }
        const safePartial = !isIncomingValid
          ? { ...(result.wordPartial || {}), paperSize: 'A4' as const, direction: 'rtl' as const, textAlign: 'right' as const, contentHtml: '<p dir="rtl"><br></p>' }
          : result.wordPartial;
        setWordState((prev) =>
          mergeImportedWordState(prev, result.title || cleanDocTitle, safePartial)
        );
        setActivePdfSessionId(result.pdfRecoverySessionId || null);
        setMode('word');
        setIsReadMode(true);
        setIsPdfPreviewReaderOpen(true);
      }
      setLastSavedText(`تم فتح المستند (${cleanDocTitle}) في وضع الاستعراض والقراءة 👁️`);
    } else {
      // Edit Mode
      if (fileMode === 'excel' && result.excelState) {
        commitExcelUpdate(() => ({
          ...initialExcelData,
          title: result.title || cleanDocTitle,
          sheets: result.excelState.sheets,
          activeSheetId: result.excelState.sheets[0]?.id || 'sheet_1',
        }), { recordHistory: true });
        setMode('excel');
        setIsReadMode(false);
      } else {
        const rawIncomingHtml = String(result.wordPartial?.contentHtml || '');
        const isIncomingValid = validateExtractedPdfContent(rawIncomingHtml).isValid;
        if (!isIncomingValid && !result.pdfRecoverySessionId) {
          showToast('تم رفض محتوى غير صالح أو رموز مشفّرة قبل الإدراج أو الحفظ في السجل.', 'error');
          setIntentModalState((prev) => ({ ...prev, isOpen: false }));
          return;
        }
        const safePartial = !isIncomingValid
          ? { ...(result.wordPartial || {}), paperSize: 'A4' as const, direction: 'rtl' as const, textAlign: 'right' as const, contentHtml: '<p dir="rtl"><br></p>' }
          : result.wordPartial;
        const hasExtractedText = Boolean(
          String(safePartial?.contentHtml || '').replace(/<[^>]*>/g, '').replace(/&nbsp;/g, ' ').trim()
        );
        if (hasExtractedText && isIncomingValid) {
          setWordHistory((prev) => [...prev.slice(-35), wordState]);
          setWordRedoStack([]);
        }
        setWordState((prev) =>
          mergeImportedWordState(prev, result.title || cleanDocTitle, safePartial)
        );
        setActivePdfSessionId(result.pdfRecoverySessionId || null);
        setMode('word');
        setIsReadMode(false);
      }
      setLastSavedText(`تم فتح المستند (${cleanDocTitle}) جاهز للتعديل والتحرير ✏️`);
    }

    setIntentModalState((prev) => ({ ...prev, isOpen: false }));
    setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 3000);
  };

  const [isReadMode, setIsReadMode] = useState<boolean>(false);

  const [isNewDocumentModalOpen, setIsNewDocumentModalOpen] = useState(false);


  const handleNewDocument = () => {
    setIsNewDocumentModalOpen(true);
  };

  const handleCreateNewBlankDocument = () => {
    let defaults = {};
    try {
      const savedDefaults = localStorage.getItem('office_default_document_settings');
      if (savedDefaults) defaults = JSON.parse(savedDefaults);
    } catch {}

    setWordHistory((prev) => [...prev.slice(-35), wordState]);
    setWordRedoStack([]);

    const docTitle = `مستند_جديد_${Date.now().toString().slice(-4)}`;
    const blankContent = '<p dir="rtl" style="text-align: right;"><br></p>';

    setWordState({
      ...initialWordDocument,
      ...initialDocumentState,
      margins: 'fine_02',
      customMargins: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 },
      ...defaults,
      contentHtml: blankContent,
      title: `${docTitle}.docx`,
      headerText: '',
      footerText: '',
      zoom: 75,
      showBorders: false,
      borderStyle: 'none',
      pageBorderStyle: 'none',
      pageLineStyle: 'none',
      pageLineMarginRule: false,
      isBold: false,
      isItalic: false,
      isUnderline: false,
      direction: 'rtl',
      textAlign: 'right',
      textColor: '#0f172a',
      lineSpacing: 1.15,
      wordSpacing: 0,
      wordSpacingUnit: 'px',
      letterSpacing: 0,
      letterSpacingUnit: 'px',
      spellCheckEnabled: true,
    });

    setActivePdfSessionId(null);
    setMode('word');
    setIsNewDocumentModalOpen(false);

    setTimeout(() => {
      const editor = (document.getElementById('word-body-editable') || document.querySelector('[data-word-target="body"]')) as HTMLElement | null;
      if (editor) {
        editor.dir = 'rtl';
        editor.style.direction = 'rtl';
        editor.style.textAlign = 'right';
        editor.innerHTML = blankContent;
        editor.focus({ preventScroll: true });
        try {
          const sel = window.getSelection();
          const range = document.createRange();
          const firstBlock = editor.firstElementChild || editor;
          range.setStart(firstBlock, 0);
          range.collapse(true);
          sel?.removeAllRanges();
          sel?.addRange(range);
        } catch {}
      }
      const wordCountStatus = document.getElementById('word-count-status');
      if (wordCountStatus) wordCountStatus.innerText = 'الكلمات: 0';
      const pageCountStatus = document.getElementById('page-count-status');
      if (pageCountStatus) pageCountStatus.innerText = 'صفحة 1 من 1';
    }, 50);

    setLastSavedText('تم إنشاء مستند جديد خالي من البيانات 📄✨');
    showToast('تم إنشاء مستند وورد جديد خالي تماماً من البيانات', 'local');
    setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
  };

  const handleCreateBlankExcelWorkbook = () => {
    const wbTitle = `مصنف_جديد_${Date.now().toString().slice(-4)}.xlsx`;
    commitExcelUpdate(
      () => ({
        title: wbTitle,
        activeSheetId: 'sheet-1',
        zoom: 100,
        sheets: [
          {
            id: 'sheet-1',
            name: 'ورقة 1',
            rowCount: 40,
            colCount: 14,
            data: {},
            merges: [],
            charts: [],
            images: [],
            conditionalRules: [],
          },
        ],
      }),
      { recordHistory: true }
    );
    setSelectedCell('A1');
    setSelectedRange(null);
    setMode('excel');
    setIsNewDocumentModalOpen(false);
    setLastSavedText(`تم إنشاء مصنف إكسل جديد خالي من البيانات (${wbTitle}) 📊✨`);
    showToast('تم إنشاء مصنف إكسل جديد خالي تماماً من البيانات', 'local');
    setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
  };

  const handleResetTo5Pages = () => {
    setPendingConfirmDialog({
      title: 'إعادة ضبط الصفحات',
      message: 'هل تريد إعادة ضبط المستند إلى 5 صفحات افتراضية؟',
      confirmLabel: 'إعادة الضبط',
      onConfirm: () => {
        const fivePagesHtml = generateBlank5PagesDocumentHtml(wordState.title.replace(/\.(docx|doc)$/i, ''));
        handleUpdateWordState({ contentHtml: fivePagesHtml });
        setLastSavedText('تم إعادة ضبط المستند إلى 5 صفحات افتراضية بنجاح 📄5️⃣');
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
      },
    });
  };

  const handleCreateWordDocFromModal = (config: {
    title: string;
    paperSize: any;
    orientation: any;
    fontFamily: string;
    fontSize: number;
    margins: any;
    customMargins?: { top: number; bottom: number; left: number; right: number };
    lineSpacing?: number;
    direction?: 'rtl' | 'ltr';
    textAlign?: 'right' | 'center' | 'left' | 'justify';
    pageBgColor: string;
    contentHtml: string;
    headerText?: string;
    footerText?: string;
    showBorders?: boolean;
    borderStyle?: any;
    pageBorderStyle?: any;
    pageLineStyle?: any;
    pageLineColor?: string;
    pageLineSpacing?: number;
    pageLineMarginRule?: boolean;
    pageLineOpacity?: number;
  }) => {
    let defaults = {};
    try {
      const savedDefaults = localStorage.getItem('office_default_document_settings');
      if (savedDefaults) defaults = JSON.parse(savedDefaults);
    } catch (e) {}

    setWordHistory([]);
    setWordRedoStack([]);

    const initialContent = config.contentHtml || '<p dir="rtl"><br></p>';
    const resolvedMargins = config.margins || (defaults as any).margins || 'fine_02';
    const resolvedCustomMargins =
      config.customMargins ||
      (resolvedMargins === 'narrow'
        ? { top: 1.27, bottom: 1.27, left: 1.27, right: 1.27 }
        : (defaults as any).customMargins || { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 });

    setWordState({
      ...initialWordDocument,
      ...initialDocumentState,
      ...defaults,
      title: config.title || `مستند_جديد_${Date.now().toString().slice(-4)}.docx`,
      paperSize: config.paperSize || (defaults as any).paperSize || 'A4',
      orientation: config.orientation || (defaults as any).orientation || 'portrait',
      direction: config.direction || 'rtl',
      fontFamily:
        config.fontFamily ||
        (defaults as any).fontFamily ||
        getDefaultCustomFontStack() ||
        "'Traditional Arabic', 'Amiri', serif",
      fontSize: config.fontSize || (defaults as any).fontSize || 16,
      margins: resolvedMargins,
      customMargins: resolvedCustomMargins,
      pageBgColor: config.pageBgColor || (defaults as any).pageBgColor || '#ffffff',
      contentHtml: initialContent,
      headerText: config.headerText || '',
      footerText: config.footerText || '',
      isBold: false,
      isItalic: false,
      isUnderline: false,
      textAlign: config.textAlign || 'right',
      textColor: '#0f172a',
      lineSpacing: config.lineSpacing ?? 1.15,
      wordSpacing: 0,
      wordSpacingUnit: 'px',
      letterSpacing: 0,
      letterSpacingUnit: 'px',
      spellCheckEnabled: true,
      showBorders: config.showBorders ?? false,
      borderStyle: config.borderStyle || 'none',
      pageBorderStyle: config.pageBorderStyle || 'none',
      pageLineStyle: config.pageLineStyle || 'none',
      pageLineColor: config.pageLineColor || '#93c5fd',
      pageLineSpacing: config.pageLineSpacing || 28,
      pageLineMarginRule: config.pageLineMarginRule ?? false,
      pageLineOpacity: config.pageLineOpacity ?? 0.78,
      isReadingMode: false,
      viewLayoutMode: 'paginated',
      showPageBreaks: true,
    });

    setActivePdfSessionId(null);
    setIsReadMode(false);
    setMode('word');
    setIsNewDocumentModalOpen(false);

    setTimeout(() => {
      const bodyEditable = document.getElementById('word-body-editable') || document.querySelector('[data-word-target="body"]');
      if (bodyEditable) {
        (bodyEditable as HTMLElement).focus({ preventScroll: true });
      }
    }, 80);

    setLastSavedText(`تم إنشاء المستند (${config.title}) جاهزاً للتحرير ✨`);
    setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
  };

  const handleSelectTemplate = (template: Template) => {
    if (template.category === 'word' && template.content.wordState) {
      const tpl = template.content.wordState;
      const resolvedMargins = tpl.margins || 'fine_02';
      const resolvedCustomMargins =
        tpl.customMargins ||
        (resolvedMargins === 'narrow'
          ? { top: 1.27, bottom: 1.27, left: 1.27, right: 1.27 }
          : { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 });

      setWordHistory([]);
      setWordRedoStack([]);
      setWordState((prev) => ({
        ...prev,
        ...tpl,
        title: tpl.title || `${template.title.replace(/[^a-zA-Z0-9_\u0600-\u06FF]/g, '_')}.docx`,
        paperSize: tpl.paperSize || 'A4',
        orientation: tpl.orientation || 'portrait',
        direction: tpl.direction || 'rtl',
        textAlign: tpl.textAlign || 'right',
        margins: resolvedMargins,
        customMargins: resolvedCustomMargins,
        isReadingMode: false,
        viewLayoutMode: 'paginated',
        showPageBreaks: true,
      }));
      setActivePdfSessionId(null);
      setIsReadMode(false);
      setMode('word');
      setLastSavedText(`تم فتح القالب (${template.title}) في A4 RTL جاهزاً للتحرير 📄✨`);
      setTimeout(() => {
        const bodyEditable = document.getElementById('word-body-editable') || document.querySelector('[data-word-target="body"]');
        if (bodyEditable) {
          (bodyEditable as HTMLElement).focus({ preventScroll: true });
        }
      }, 80);
    } else if (template.category === 'excel' && template.content.excelData) {
      const tplData = template.content.excelData;
      commitExcelUpdate(() => ({
        ...initialExcelData,
        title: tplData.title || `${template.title.replace(/[^a-zA-Z0-9_\u0600-\u06FF]/g, '_')}.xlsx`,
        sheets: initialExcelData.sheets.map(sh => ({
          ...sh,
          data: tplData.cells || sh.data
        }))
      }), { recordHistory: true });
      setMode('excel');
      setLastSavedText(`تم تطبيق قالب المصنف (${template.title}) بنجاح 📊✨`);
    }
    setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
  };

  const handleCreateExcelDocFromModal = (title: string, templateType?: string) => {
    let initialCells: Record<string, CellData> = {};
    if (templateType === 'accounting') {
      initialCells = {
        'A1': { value: 'رقم' }, 'B1': { value: 'البيان' }, 'C1': { value: 'مدين' }, 'D1': { value: 'دائن' }, 'E1': { value: 'الرصيد' },
        'A2': { value: '1' }, 'B2': { value: 'رأس المال الافتتاحي' }, 'C2': { value: '50000' }, 'D2': { value: '0' }, 'E2': { value: '=C2-D2' },
        'A3': { value: '2' }, 'B3': { value: 'إيراد مبيعات بضاعة' }, 'C3': { value: '12500' }, 'D3': { value: '0' }, 'E3': { value: '=E2+C3-D3' }
      };
    } else if (templateType === 'budget') {
      initialCells = {
        'A1': { value: 'البند المالي' }, 'B1': { value: 'الميزانية المخططة' }, 'C1': { value: 'المصروف الفعلي' }, 'D1': { value: 'الفرق' }, 'E1': { value: 'ملاحظات' },
        'A2': { value: 'الرواتب والأجور' }, 'B2': { value: '25000' }, 'C2': { value: '24000' }, 'D2': { value: '=B2-C2' }, 'E2': { value: 'ضمن المخطط' },
        'A3': { value: 'الإيجارات والمرافق' }, 'B3': { value: '5000' }, 'C3': { value: '5200' }, 'D3': { value: '=B3-C3' }, 'E3': { value: 'زيادة طفيفة' }
      };
    } else if (templateType === 'task_tracker') {
      initialCells = {
        'A1': { value: 'اسم المهمة' }, 'B1': { value: 'المسؤول' }, 'C1': { value: 'الحالة' }, 'D1': { value: 'الأولوية' }, 'E1': { value: 'تاريخ التسليم' },
        'A2': { value: 'إعداد النظام المالي' }, 'B2': { value: 'أحمد علي' }, 'C2': { value: 'مكتمل' }, 'D2': { value: 'عالية' }, 'E2': { value: '2026-10-25' },
        'A3': { value: 'مراجعة العقود القانونية' }, 'B3': { value: 'خالد المنصوري' }, 'C3': { value: 'قيد التنفيذ' }, 'D3': { value: 'متوسطة' }, 'E3': { value: '2026-11-05' }
      };
    }

    const isBlankWorkbook = !templateType || templateType === 'blank' || Object.keys(initialCells).length === 0;
    commitExcelUpdate(() => ({
      title,
      activeSheetId: 'sheet-1',
      zoom: 100,
      sheets: [
        {
          id: 'sheet-1',
          name: 'ورقة 1',
          rowCount: 40,
          colCount: 14,
          data: isBlankWorkbook ? {} : initialCells,
          merges: [],
          charts: [],
          images: [],
          conditionalRules: [],
        },
      ],
    }), { recordHistory: true });
    setSelectedCell('A1');
    setSelectedRange(null);
    setMode('excel');
    setLastSavedText(
      isBlankWorkbook
        ? `تم إنشاء مصنف إكسل جديد خالي من البيانات (${title}) 📊✨`
        : `تم إنشاء قالب المصنف (${title}) بنجاح 📊✨`
    );
    setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
  };

  const handleOpenDocument = (acceptFilter?: string, preferredMode?: 'word' | 'excel') => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = acceptFilter || '.docx,.doc,.pdf,.txt,.html,.htm,.xlsx,.xls,.csv,.png,.jpg,.jpeg,.webp';
    input.style.display = 'none';
    document.body.appendChild(input);

    const cleanup = () => {
      try {
        if (input.parentNode) input.parentNode.removeChild(input);
      } catch {}
    };

    input.onchange = async (e) => {
      try {
        if ((e.target as HTMLInputElement).files?.[0]) {
          await handleImportFile(e as unknown as React.ChangeEvent<HTMLInputElement>, preferredMode);
        }
      } finally {
        cleanup();
      }
    };
    input.addEventListener('cancel', cleanup, { once: true });
    input.click();
  };

  const handleClearDocument = () => {
    if (confirm('هل أنت متأكد من رغبتك في حذف أو إعادة تعيين محتوى المستند الحالي؟')) {
      if (mode === 'word') {
        const blankContent = '<p dir="rtl" style="text-align: right;"><br></p>';
        setWordState((prev) => ({
          ...prev,
          direction: 'rtl',
          textAlign: 'right',
          contentHtml: blankContent,
          headerText: '',
          footerText: ''
        }));
        setTimeout(() => {
          const editor = (document.getElementById('word-body-editable') || document.querySelector('[data-word-target="body"]')) as HTMLElement | null;
          if (editor) {
            editor.dir = 'rtl';
            editor.style.direction = 'rtl';
            editor.style.textAlign = 'right';
            editor.innerHTML = blankContent;
            editor.focus({ preventScroll: true });
            try {
              const sel = window.getSelection();
              const range = document.createRange();
              const firstBlock = editor.firstElementChild || editor;
              range.setStart(firstBlock, 0);
              range.collapse(true);
              sel?.removeAllRanges();
              sel?.addRange(range);
            } catch {}
          }
        }, 40);
      } else {
        commitExcelUpdate((prev) => ({
          ...prev,
          sheets: prev.sheets.map((sh) => ({
            ...sh,
            data: {},
            merges: [],
            images: [],
            charts: [],
            conditionalRules: [],
          })),
        }));
      }
    }
  };

  const handleToggleFloatingWindow = () => {
    setIsFocusMode((prev) => {
      const next = !prev;
      showToast(
        next ? 'تم تفعيل وضع العرض الموسّع والتركيز الكامل للمستند' : 'تمت استعادة وضع العرض القياسي',
        'local'
      );
      return next;
    });
  };

  // تثبيت إصدار Word 2026 772492559 بشكل دائم ومنع أي ترقية تلقائية للإصدارات الأحدث
  // const savedVersion = localStorage.getItem('office_version') || '2021';
  try {
    localStorage.setItem('office_version', currentOfficeVersion);
  } catch (e) {}

  // Word Document State
  const [wordState, setWordState] = useState<WordDocumentState>(() => {
    let defaults = {};
    try {
      const savedDefaults = localStorage.getItem('office_default_document_settings');
      if (savedDefaults) defaults = JSON.parse(savedDefaults);
    } catch (e) {}

    try {
      localStorage.setItem('office_version', '2026 pro 772492559');
    } catch (e) {}

    const saved = loadSavedDocument();
    if (saved) {
      return { 
        ...initialWordDocument, 
        ...initialDocumentState, 
        ...defaults, 
        ...saved,
        isReadingMode: false,
        version: '2026 pro 772492559',
        theme: 'office-2026-pro',
        allowAutoUpgrade: false
      };
    }
    return { ...initialWordDocument, ...initialDocumentState, ...defaults, isReadingMode: false };
  });

  const collaborationDocId = useMemo(() => {
    return sanitizeFirestoreDocId(
      (wordState?.title || 'doc').replace(/[^a-zA-Z0-9\u0600-\u06FF_-]/g, '_'),
      wordState?.title || 'default-doc'
    );
  }, [wordState?.title]);

  const { activeUsers, isConnected } = useRealtimeCollaboration(collaborationDocId);

  // Word Ribbon Active Tab & Central Dropdown Menu State
  const [wordActiveTab, setWordActiveTab] = useState<WordRibbonTab>('home');
  const [centralActiveHomeMenu, setCentralActiveHomeMenu] = useState<{ id: any; rect: DOMRect } | null>(null);
  const [isImageModalOpen, setIsImageModalOpen] = useState(false);
  const [isTemplatesModalOpen, setIsTemplatesModalOpen] = useState(false);
  const [isTableActive, setIsTableActive] = useState(false);
  const [activeTableFormatState, setActiveTableFormatState] = useState<ActiveWordTableFormatState | null>(null);
  const [isImageActive, setIsImageActive] = useState(false);
  const [activeImageFormatState, setActiveImageFormatState] = useState<ActiveWordImageFormatState | null>(null);
  const [isTableModalOpen, setIsTableModalOpen] = useState(false);
  const [isCustomWordsOpen, setIsCustomWordsOpen] = useState(false);

  // Excel State
  const [excelState, setExcelState] = useState<ExcelState>(() => {
    try {
      const saved = localStorage.getItem('office_excel_state');
      if (saved) {
        const parsed = JSON.parse(saved) as ExcelState;
        if (parsed && Array.isArray(parsed.sheets) && parsed.sheets.length > 0) {
          const isLegacyDefaultInheritance =
            parsed.title === 'حصر_التركات_والمطالبات.xlsx' &&
            parsed.sheets[0]?.id === 'sheet-1' &&
            parsed.sheets[0]?.data?.D3?.value === '5000000' &&
            parsed.sheets[0]?.data?.E2?.value === '21.50' &&
            !parsed.sheets[0]?.data?.D8?.value &&
            !parsed.sheets[0]?.data?.D8?.formula;

          if (isLegacyDefaultInheritance) {
            return initialExcelData;
          }

          if (parsed.title === 'حصر_التركات_والمطالبات.xlsx') {
            return {
              ...parsed,
              sheets: parsed.sheets.map((s) => {
                if (s.id === 'sheet-1' && !s.colWidths && initialExcelData.sheets[0]?.colWidths) {
                  return { ...s, colWidths: initialExcelData.sheets[0].colWidths };
                }
                if (s.id === 'sheet-2' && !s.colWidths && initialExcelData.sheets[1]?.colWidths) {
                  return { ...s, colWidths: initialExcelData.sheets[1].colWidths };
                }
                return s;
              }),
            };
          }

          return parsed;
        }
      }
    } catch {
      // Fallback to default workbook
    }
    return initialExcelData;
  });

  useEffect(() => {
    try {
      if (mode === 'word') {
        localStorage.setItem('last_active_document_id', wordState.title);
      } else {
        localStorage.setItem('last_active_document_id', excelState.title);
      }
    } catch {}
  }, [mode, wordState.title, excelState.title]);

  // Excel Ribbon Active Tab
  const [excelActiveTab, setExcelActiveTab] = useState<ExcelRibbonTab>('home');

  // Excel Selected Cell, Range & Formula state
  const [selectedCell, setSelectedCell] = useState<string>('B2');
  const [selectedRange, setSelectedRange] = useState<{ start: string; end: string } | null>(null);
  const [formulaInput, setFormulaInput] = useState<string>('');
  const [isCellEditing, setIsCellEditing] = useState<boolean>(false);
  const [inlineCellValue, setInlineCellValue] = useState<string>('');
  const [copiedExcelFormat, setCopiedExcelFormat] = useState<Partial<CellData> | null>(null);

  // Word Document Active Target (Body / Header / Footer)
  const [wordActiveTarget, setWordActiveTarget] = useState<'body' | 'header' | 'footer'>('body');
  const [wordLastAction, setWordLastAction] = useState<WordEditorAction | null>(null);

  const getActiveWordTargetElement = (): { element: HTMLElement | null; type: 'body' | 'header' | 'footer' } => {
    const activeEl = document.activeElement as HTMLElement | null;
    if (activeEl?.id === 'word-header-editable' || activeEl?.closest('[data-word-target="header"]')) {
      return { element: document.getElementById('word-header-editable'), type: 'header' };
    }
    if (activeEl?.id === 'word-footer-editable' || activeEl?.closest('[data-word-target="footer"]')) {
      return { element: document.getElementById('word-footer-editable'), type: 'footer' };
    }
    
    // Check if user is currently inside a body page (page 1, page 2, etc.)
    const pageBody = activeEl?.closest('[data-word-target="body"]') as HTMLElement | null;
    if (pageBody) {
      return { element: pageBody, type: 'body' };
    }

    if (wordActiveTarget === 'header') {
      return { element: document.getElementById('word-header-editable'), type: 'header' };
    }
    if (wordActiveTarget === 'footer') {
      return { element: document.getElementById('word-footer-editable'), type: 'footer' };
    }

    // Default: find the page that currently has selection or fallback to first page
    const sel = window.getSelection();
    if (sel && sel.anchorNode) {
      const nodeEl = sel.anchorNode.nodeType === Node.ELEMENT_NODE ? (sel.anchorNode as HTMLElement) : sel.anchorNode.parentElement;
      const selPageBody = nodeEl?.closest('[data-word-target="body"]') as HTMLElement | null;
      if (selPageBody) return { element: selPageBody, type: 'body' };
    }

    return { element: document.getElementById('word-body-editable') || wordEditorRef.current, type: 'body' };
  };

  const handleSelectWordTarget = (target: 'body' | 'header' | 'footer') => {
    setWordActiveTarget(target);
    let el: HTMLElement | null = null;
    if (target === 'header') {
      el = document.getElementById('word-header-editable');
    } else if (target === 'footer') {
      el = document.getElementById('word-footer-editable');
    } else {
      const activeEl = document.activeElement as HTMLElement | null;
      el = (activeEl?.closest('[data-word-target="body"]') as HTMLElement | null) || document.getElementById('word-body-editable') || wordEditorRef.current;
    }
    if (el) {
      el.focus();
      try {
        const sel = window.getSelection();
        const range = document.createRange();
        range.selectNodeContents(el);
        range.collapse(false);
        sel?.removeAllRanges();
        sel?.addRange(range);
      } catch (err) {
        console.error(err);
      }
      el.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }
  };

  // Auto-saved message timer & state
  const [lastSavedText, setLastSavedText] = useState<string>('محفوظ تلقائياً');
  const [isAutoSaveEnabled, setIsAutoSaveEnabled] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem('office_autosave_enabled');
      return saved !== 'false';
    } catch {
      return true;
    }
  });
  const [autoSaveStatus, setAutoSaveStatus] = useState<'saved' | 'saving' | 'disabled'>('saved');
  const autoSaveStatusRef = useRef<'saved' | 'saving' | 'disabled'>('saved');
  autoSaveStatusRef.current = autoSaveStatus;
  const autoSaveInFlightRef = useRef<boolean>(false);
  const autoSaveQueuedRef = useRef<boolean>(false);
  const wordExcelSyncTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const wordExcelSyncInFlightRef = useRef<boolean>(false);
  const lastBoundExcelCellRef = useRef<{ sheetId: string; addr: string; rawVal: string }>({
    sheetId: '',
    addr: '',
    rawVal: '',
  });
  const isCellEditingRef = useRef<boolean>(false);
  const [lastAutoSaveTime, setLastAutoSaveTime] = useState<string>(() => {
    return new Date().toLocaleTimeString('ar-SA', { hour: '2-digit', minute: '2-digit' });
  });
  const [lastAutoSaveTimestamp, setLastAutoSaveTimestamp] = useState<number>(() => Date.now());

  const [toastInfo, setToastInfo] = useState<{
    show: boolean;
    message: string;
    location: 'local' | 'cloud' | 'both';
  }>({ show: false, message: '', location: 'both' });

  const showToast = useCallback((message: string, location: 'local' | 'cloud' | 'both' = 'both') => {
    setToastInfo({ show: true, message, location });
    setTimeout(() => {
      setToastInfo((prev) => ({ ...prev, show: false }));
    }, 4000);
  }, []);

  const handleToggleAutoSave = useCallback(() => {
    setIsAutoSaveEnabled((prev) => {
      const next = !prev;
      try {
        localStorage.setItem('office_autosave_enabled', String(next));
      } catch {}
      if (next) {
        showToast('تم تفعيل ميزة الحفظ التلقائي بنجاح ✓', 'local');
      } else {
        showToast('تم تعطيل الحفظ التلقائي. يرجى الحفظ يدوياً عبر زر الحفظ', 'local');
      }
      return next;
    });
  }, [showToast]);

  const [isSimulatorOpen, setIsSimulatorOpen] = useState(false);
  const [isExcelSimulatorOpen, setIsExcelSimulatorOpen] = useState(false);
  const [isChartModalOpen, setIsChartModalOpen] = useState(false);
  const [isSaveAsOpen, setIsSaveAsOpen] = useState(false);
  const [isPdfModalOpen, setIsPdfModalOpen] = useState(false);
  const [isPrintPreviewOpen, setIsPrintPreviewOpen] = useState(false);
  const [isDarkMode, setIsDarkMode] = useState(false);
  const [isFocusMode, setIsFocusMode] = useState(false);
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [isUnifiedDocMenuOpen, setIsUnifiedDocMenuOpen] = useState(false);
  const [isUnifiedTopBar, setIsUnifiedTopBar] = useState<boolean>(() => {
    try {
      return localStorage.getItem('office_unified_top_bar') === 'true';
    } catch {
      return false;
    }
  });
  const handleToggleUnifiedTopBar = useCallback(() => {
    setIsUnifiedTopBar((prev) => {
      const next = !prev;
      try {
        localStorage.setItem('office_unified_top_bar', String(next));
      } catch {
        // Ignore storage error
      }
      return next;
    });
  }, []);
  const [wordBottomRibbonHeight, setWordBottomRibbonHeight] = useState<number>(0);
  const [excelBottomRibbonHeight, setExcelBottomRibbonHeight] = useState<number>(0);
  const {
    activeSurface: activeInputSurface,
    isCustomKeyboardVisible,
    areBarsHidden,
    suppressSystemKeyboard,
    viewportKeyboardHeight,
    activateRibbons,
    activateCustomKeyboard,
    toggleCustomKeyboard,
    activateSystemKeyboard,
    toggleBarsHidden: handleToggleBarsHidden,
  } = useSmartInputSurfaceSwitcher();
  const [customKeyboardLayoutMode, setCustomKeyboardLayoutMode] = useState<'docked' | 'floating'>(() => {
    try {
      return localStorage.getItem('office_keyboard_layout_mode_v1') === 'floating' ? 'floating' : 'docked';
    } catch {
      return 'docked';
    }
  });
  const [customKeyboardStripHeight, setCustomKeyboardStripHeight] = useState<number>(0);
  const [isLocalDocsModalOpen, setIsLocalDocsModalOpen] = useState(false);
  const [isScannerModalOpen, setIsScannerModalOpen] = useState(false);
  const [scannerCaretAnchor, setScannerCaretAnchor] = useState<ScannerCaretAnchorInfo | null>(null);
  const [localDocsInitialTab, setLocalDocsInitialTab] = useState<'tools' | 'saved' | 'history'>('tools');
  const openLocalDocsModal = useCallback((tab: 'tools' | 'saved' | 'history' = 'tools') => {
    setLocalDocsInitialTab(tab);
    setIsLocalDocsModalOpen(true);
  }, []);
  const [isPdfPreviewReaderOpen, setIsPdfPreviewReaderOpen] = useState(false);
  const [isAppPermissionsOpen, setIsAppPermissionsOpen] = useState(false);
  const [isCsvModalOpen, setIsCsvModalOpen] = useState(false);
  const [isStatsModalOpen, setIsStatsModalOpen] = useState(false);
  const [isShareModalOpen, setIsShareModalOpen] = useState(false);
  const [isCloudStorageOpen, setIsCloudStorageOpen] = useState(false);
  const [isOfflineModalOpen, setIsOfflineModalOpen] = useState(false);
  const [isAndroidExitModalOpen, setIsAndroidExitModalOpen] = useState(false);
  const [crashRecoverySnapshot, setCrashRecoverySnapshot] = useState<RecoverySnapshotPayload | null>(null);
  const [isCrashRecoveryOpen, setIsCrashRecoveryOpen] = useState(false);
  const [savedDocFingerprint, setSavedDocFingerprint] = useState<string>(() => getSavedFingerprint() || '');
  const [isShortcutsModalOpen, setIsShortcutsModalOpen] = useState(false);
  const [isWordExcelSyncOpen, setIsWordExcelSyncOpen] = useState(false);
  const [autoSyncWordExcel, setAutoSyncWordExcel] = useState<boolean>(() => {
    try {
      return localStorage.getItem('office_word_excel_auto_sync') !== 'false';
    } catch {
      return true;
    }
  });
  const handleToggleAutoSyncWordExcel = useCallback(() => {
    setAutoSyncWordExcel((prev) => {
      const next = !prev;
      try {
        localStorage.setItem('office_word_excel_auto_sync', String(next));
      } catch {}
      showToast(
        next ? 'تم تفعيل المزامنة التلقائية بين وورد وإكسل' : 'تم تحويل المزامنة بين وورد وإكسل إلى الوضع اليدوي',
        'local'
      );
      return next;
    });
  }, [showToast]);
  const [syncStatus, setSyncStatus] = useState<'synced' | 'syncing' | 'offline' | 'local'>('local');

  // Ensure default Android download folder ('/storage/emulated/0/Download documents Word excel/') exists on startup
  useEffect(() => {
    const initStorage = async () => {
      try {
        await fileSystemService.initAppDirectories();
        await ensureDefaultDownloadFolder();
      } catch (err) {
        console.warn('Startup storage initialization notice:', err);
      }
    };
    initStorage();
  }, []);

  const syncLatestRef = useRef({ mode, wordState, excelState, showToast });
  syncLatestRef.current = { mode, wordState, excelState, showToast };
  const hasMountedForCloudSyncRef = useRef(false);
  const hasDirtyCloudChangesRef = useRef(false);

  useEffect(() => {
    if (!hasMountedForCloudSyncRef.current) {
      hasMountedForCloudSyncRef.current = true;
      return;
    }
    hasDirtyCloudChangesRef.current = true;
  }, [mode, wordState, excelState]);

  useEffect(() => {
    const handleOffline = () => setSyncStatus('offline');
    const handleOnline = () => setSyncStatus('local');
    if (typeof navigator !== 'undefined' && navigator.onLine === false) {
      setSyncStatus('offline');
    }
    window.addEventListener('offline', handleOffline);
    window.addEventListener('online', handleOnline);
    return () => {
      window.removeEventListener('offline', handleOffline);
      window.removeEventListener('online', handleOnline);
    };
  }, []);

  // Auto-Backup Timer (Every 60 minutes automatically creates cloud backup)
  useEffect(() => {
    const autoBackupInterval = setInterval(async () => {
      if (!isCloudSyncAvailable()) return;
      try {
        const { wordState: latestWord, showToast: notify } = syncLatestRef.current;
        const docId = sanitizeFirestoreDocId(
          `word_${(latestWord.title || 'auto_backup_doc').replace(/\s+/g, '_')}`,
          latestWord.title || 'auto_backup_doc'
        );
        const success = await saveDocumentToFirestore(docId, latestWord.title, latestWord.contentHtml, {
          mode: 'word',
          wordState: latestWord,
          isBackground: true,
        });
        if (success) {
          notify('تم إنشاء نسخة احتياطية سحابية تلقائية (Auto-Backup) بنجاح', 'cloud');
        }
      } catch (e) {
        console.warn('Auto-backup interval error:', e);
      }
    }, 60 * 60 * 1000); // 1 Hour
    return () => clearInterval(autoBackupInterval);
  }, []);

  const handleSyncNow = async () => {
    if (typeof navigator !== 'undefined' && navigator.onLine === false) {
      setSyncStatus('offline');
      showToast('أنت غير متصل بالإنترنت؛ تم الحفظ محلياً بأمان', 'local');
      return;
    }
    if (!isUserAuthenticatedForCloud()) {
      try {
        const signedInUser = await signInWithGoogle();
        if (!signedInUser) {
          setSyncStatus('local');
          showToast('تم الحفظ محلياً؛ يمكنك تسجيل الدخول لاحقاً للمزامنة السحابية', 'local');
          return;
        }
      } catch {
        setSyncStatus('local');
        showToast('تعذر تسجيل الدخول السحابي؛ تم الحفظ محلياً بأمان', 'local');
        return;
      }
    }
    setSyncStatus('syncing');
    const isWord = mode === 'word';
    const docTitle = isWord ? wordState.title : excelState.title;
    const docId = sanitizeFirestoreDocId(`${mode}_${(docTitle || 'current_document').replace(/\s+/g, '_')}`, docTitle);
    const success = await saveDocumentToFirestore(
      docId,
      docTitle,
      isWord ? wordState.contentHtml : '',
      isWord ? { mode: 'word', wordState } : { mode: 'excel', excelState }
    );
    setSyncStatus(success ? 'synced' : 'offline');
    if (success) {
      hasDirtyCloudChangesRef.current = false;
      showToast('تمت المزامنة السحابية بنجاح', 'cloud');
    }
  };

  useEffect(() => {
    const interval = setInterval(async () => {
      if (!hasDirtyCloudChangesRef.current) return;
      if (!isCloudSyncAvailable()) {
        if (typeof navigator !== 'undefined' && navigator.onLine === false) {
          setSyncStatus('offline');
        }
        return;
      }
      setSyncStatus('syncing');
      const { mode: curMode, wordState: curWord, excelState: curExcel } = syncLatestRef.current;
      const isWord = curMode === 'word';
      const docTitle = isWord ? curWord.title : curExcel.title;
      const docId = sanitizeFirestoreDocId(`${curMode}_${(docTitle || 'current_document').replace(/\s+/g, '_')}`, docTitle);
      const success = await saveDocumentToFirestore(
        docId,
        docTitle,
        isWord ? curWord.contentHtml : '',
        isWord ? { mode: 'word', wordState: curWord, isBackground: true } : { mode: 'excel', excelState: curExcel, isBackground: true }
      );
      if (success) {
        hasDirtyCloudChangesRef.current = false;
        setSyncStatus('synced');
      } else {
        setSyncStatus(typeof navigator !== 'undefined' && navigator.onLine === false ? 'offline' : 'local');
      }
    }, 30000);
    return () => clearInterval(interval);
  }, []);

  const handleOpenPrintPreview = async () => {
    flushWordEditorLiveDomSync();
    if (mode === 'word') {
      const freshHtml = collectLinkedBodyHtml();
      if (freshHtml && freshHtml !== wordStateRef.current.contentHtml) {
        const updated = { ...wordStateRef.current, contentHtml: freshHtml };
        wordStateRef.current = updated;
        setWordState(updated);
      }
    }
    if (typeof document !== 'undefined' && document.fonts?.ready) {
      await document.fonts.ready.catch(() => {});
    }
    setIsPrintPreviewOpen(true);
  };

  const handleOpenPdfExportModal = async () => {
    flushWordEditorLiveDomSync();
    if (mode === 'word') {
      const freshHtml = collectLinkedBodyHtml();
      if (freshHtml && freshHtml !== wordStateRef.current.contentHtml) {
        const updated = { ...wordStateRef.current, contentHtml: freshHtml };
        wordStateRef.current = updated;
        setWordState(updated);
      }
    }
    if (typeof document !== 'undefined' && document.fonts?.ready) {
      await document.fonts.ready.catch(() => {});
    }
    setIsPdfModalOpen(true);
  };

  const handleTriggerDirectPrint = async () => {
    flushWordEditorLiveDomSync();
    if (typeof document !== 'undefined' && document.fonts?.ready) {
      await document.fonts.ready.catch(() => {});
    }
    if (mode === 'word') {
      const freshHtml = collectLinkedBodyHtml();
      const docToPrint =
        freshHtml && freshHtml !== wordStateRef.current.contentHtml
          ? { ...wordStateRef.current, contentHtml: freshHtml }
          : wordStateRef.current;
      printWordDocument(docToPrint);
    } else {
      printExcelDocument(excelState.title, currentSheet, {
        orientation: 'landscape',
        paperSize: 'A4',
        excelFitMode: 'fit-columns',
        showGridlines: true,
        repeatHeaderRow: true,
      });
    }
  };

  // PDF Export Handler with Page Settings (Margins, Orientation, Paper Size)
  const handleExportPdf = async (options?: PdfExportOptions, customFilename?: string) => {
    flushWordEditorLiveDomSync();
    if (typeof document !== 'undefined' && document.fonts?.ready) {
      await document.fonts.ready.catch(() => {});
    }
    if (mode === 'word') {
      const freshHtml = collectLinkedBodyHtml();
      const docToExport =
        freshHtml && freshHtml !== wordStateRef.current.contentHtml
          ? { ...wordStateRef.current, contentHtml: freshHtml }
          : wordStateRef.current;
      await exportWordAsPdf(docToExport, options || buildUnifiedWordPdfOptions(docToExport), customFilename || docToExport.title || 'مستند.pdf');
    } else {
      await exportExcelAsPdf(excelState.title, currentSheet, options, customFilename);
    }
  };

  const handleExportPdfWithOptions = async (options: PdfExportOptions, customFilename: string, mergedDoc?: WordDocumentState) => {
    flushWordEditorLiveDomSync();
    if (typeof document !== 'undefined' && document.fonts?.ready) {
      await document.fonts.ready.catch(() => {});
    }
    if (mode === 'word') {
      const baseDoc = mergedDoc || wordStateRef.current;
      const freshHtml = mergedDoc ? baseDoc.contentHtml : collectLinkedBodyHtml();
      const docToExport =
        !mergedDoc && freshHtml && freshHtml !== baseDoc.contentHtml
          ? { ...baseDoc, contentHtml: freshHtml }
          : baseDoc;
      await exportWordAsPdf(docToExport, options, customFilename);
    } else {
      await exportExcelAsPdf(excelState.title, currentSheet, options, customFilename);
    }
  };

  // Reference to Word ContentEditable Div
  const wordEditorRef = useRef<HTMLDivElement | null>(null);

  // Active Excel Sheet
  const currentSheet = excelState.sheets.find((s) => s.id === excelState.activeSheetId) || excelState.sheets[0];

  // Keep ref in sync with editing flag so background updates never interrupt active editing
  isCellEditingRef.current = isCellEditing;

  // Sync formula bar strictly when active cell/sheet identity changes or when idle cell value updates externally
  useEffect(() => {
    const sheetId = currentSheet?.id || '';
    const cell = currentSheet?.data?.[selectedCell];
    const nextRaw = cell ? (cell.formula || cell.value || '') : '';
    const prevBound = lastBoundExcelCellRef.current;
    const identityChanged = prevBound.sheetId !== sheetId || prevBound.addr !== selectedCell;

    if (identityChanged) {
      lastBoundExcelCellRef.current = { sheetId, addr: selectedCell, rawVal: nextRaw };
      setFormulaInput(nextRaw);
      setInlineCellValue(nextRaw);
      setIsCellEditing(false);
    } else if (!isCellEditingRef.current && prevBound.rawVal !== nextRaw) {
      lastBoundExcelCellRef.current = { sheetId, addr: selectedCell, rawVal: nextRaw };
      setFormulaInput(nextRaw);
      setInlineCellValue(nextRaw);
    }
  }, [selectedCell, currentSheet]);

  // Persistence is handled asynchronously via debounced flushAndroidAutoSave (preventing synchronous JSON.stringify stalls on every keystroke)

  // نظام التبديل التلقائي الثلاثي الذكي (useSmartInputSurfaceSwitcher) يدير مواءمة ارتفاع الكيبورد وحالات الإدخال بدون ومضات

  // Unified Android Back Button Hardware Listener & Exit Manager
  useEffect(() => {
    if (!Capacitor.isNativePlatform()) return;
    let isDisposed = false;
    let backHandle: { remove: () => Promise<void> } | null = null;

    try {
      void CapacitorApp.addListener('backButton', () => {
        // 1. Close active modals sequentially first before exit prompt
        if (isCrashRecoveryOpen) {
          setIsCrashRecoveryOpen(false);
          return;
        }
        if (isAndroidExitModalOpen) {
          setIsAndroidExitModalOpen(false);
          return;
        }
        if (intentModalState.isOpen) {
          setIntentModalState((prev) => ({ ...prev, isOpen: false }));
          return;
        }
        if (isNewDocumentModalOpen) {
          setIsNewDocumentModalOpen(false);
          return;
        }
        if (isSaveAsOpen) {
          setIsSaveAsOpen(false);
          return;
        }
        if (isPrintPreviewOpen) {
          setIsPrintPreviewOpen(false);
          return;
        }
        if (isPdfModalOpen) {
          setIsPdfModalOpen(false);
          return;
        }
        if (isPdfPreviewReaderOpen) {
          setIsPdfPreviewReaderOpen(false);
          return;
        }
        if (isScannerModalOpen) {
          setIsScannerModalOpen(false);
          return;
        }
        if (isLocalDocsModalOpen) {
          setIsLocalDocsModalOpen(false);
          return;
        }
        if (isTemplatesModalOpen) {
          setIsTemplatesModalOpen(false);
          return;
        }
        if (isImageModalOpen) {
          setIsImageModalOpen(false);
          return;
        }
        if (isTableModalOpen) {
          setIsTableModalOpen(false);
          return;
        }
        if (isCustomWordsOpen) {
          setIsCustomWordsOpen(false);
          return;
        }
        if (isSimulatorOpen) {
          setIsSimulatorOpen(false);
          return;
        }
        if (isExcelSimulatorOpen) {
          setIsExcelSimulatorOpen(false);
          return;
        }
        if (isChartModalOpen) {
          setIsChartModalOpen(false);
          return;
        }
        if (isAppPermissionsOpen) {
          setIsAppPermissionsOpen(false);
          return;
        }
        if (isCsvModalOpen) {
          setIsCsvModalOpen(false);
          return;
        }
        if (isStatsModalOpen) {
          setIsStatsModalOpen(false);
          return;
        }
        if (isShareModalOpen) {
          setIsShareModalOpen(false);
          return;
        }
        if (isCloudStorageOpen) {
          setIsCloudStorageOpen(false);
          return;
        }
        if (isFocusMode) {
          setIsFocusMode(false);
          return;
        }
        if (isReadMode) {
          setIsReadMode(false);
          return;
        }
        if (activeInputSurface === 'custom_keyboard') {
          activateRibbons();
          return;
        }

        // 2. If at root workspace, trigger Android Exit Confirmation Modal!
        setIsAndroidExitModalOpen(true);
      }).then((h) => {
        if (isDisposed) {
          void h.remove().catch(() => {});
        } else {
          backHandle = h;
        }
      }).catch((err) => {
        console.warn('Capacitor backButton listener notice:', err);
      });
    } catch {}

    return () => {
      isDisposed = true;
      if (backHandle) {
        try {
          void backHandle.remove().catch(() => {});
        } catch {}
      }
    };
  }, [
    isCrashRecoveryOpen,
    isAndroidExitModalOpen,
    intentModalState.isOpen,
    isNewDocumentModalOpen,
    isSaveAsOpen,
    isPrintPreviewOpen,
    isPdfModalOpen,
    isPdfPreviewReaderOpen,
    isScannerModalOpen,
    isLocalDocsModalOpen,
    isTemplatesModalOpen,
    isImageModalOpen,
    isTableModalOpen,
    isCustomWordsOpen,
    isSimulatorOpen,
    isExcelSimulatorOpen,
    isChartModalOpen,
    isAppPermissionsOpen,
    isCsvModalOpen,
    isStatsModalOpen,
    isShareModalOpen,
    isCloudStorageOpen,
    isFocusMode,
    isReadMode,
    activeInputSurface,
    activateRibbons,
  ]);

  // Note: Android-resilient multi-layer auto-save is handled via flushAndroidAutoSave below.

  // حساب الارتفاع التراكمي لصفحات المحرر .document-editor-container بشكل غير متزامن باستخدام requestIdleCallback لمنع تعليق المحرر
  const calculateCumulativeHeight = useCallback(() => {
    const runCalculation = () => {
      const container = (document.getElementById('editor-main-container') || document.querySelector('.document-editor-container')) as HTMLElement | null;
      const pagesWrapper = (document.getElementById('pages-wrapper') || document.querySelector('.pages-wrapper')) as HTMLElement | null;
      if (!container || !pagesWrapper) return 0;

      const pageElements = Array.from(pagesWrapper.querySelectorAll('.page-container, .word-page-editor, [data-doc-editor="true"]')) as HTMLElement[];
      let totalHeightPx = 0;

      pageElements.forEach((pageEl) => {
        const style = window.getComputedStyle(pageEl);
        const marginTop = parseFloat(style.marginTop) || 0;
        const marginBottom = parseFloat(style.marginBottom) || 0;
        const pageH = pageEl.offsetHeight || pageEl.scrollHeight || 0;
        totalHeightPx += pageH + marginTop + marginBottom;
      });

      const breakElements = Array.from(pagesWrapper.querySelectorAll('.page-break-divider, .page-break')) as HTMLElement[];
      breakElements.forEach((breakEl) => {
        const breakStyle = window.getComputedStyle(breakEl);
        if (breakStyle.display === 'none' || breakEl.classList.contains('compact-continuous-divider')) {
          return;
        }
        const bMarginTop = parseFloat(breakStyle.marginTop) || 0;
        const bMarginBottom = parseFloat(breakStyle.marginBottom) || 0;
        totalHeightPx += breakEl.offsetHeight + bMarginTop + bMarginBottom;
      });

      container.setAttribute('data-cumulative-height', `${Math.round(totalHeightPx)}`);
      container.dispatchEvent(new Event('scroll'));
      return totalHeightPx;
    };

    if (typeof window !== 'undefined' && 'requestIdleCallback' in window) {
      window.requestIdleCallback(() => runCalculation(), { timeout: 100 });
    } else {
      requestAnimationFrame(() => runCalculation());
    }
  }, []);

  // دالة آمنة لإدخال النص أو السطر الجديد دون كسر الحالة
  const handleInsertText = useCallback((insertedText: string, replaceLength: number = 0, cursorPos: number = 0, setCursorPos?: React.Dispatch<React.SetStateAction<number>>, setText?: React.Dispatch<React.SetStateAction<string>>) => {
    if (setText) {
      setText((prevText) => {
        const start = Math.max(0, cursorPos - replaceLength);
        const end = cursorPos;
        const newText = prevText.slice(0, start) + insertedText + prevText.slice(end);
        
        if (setCursorPos) {
          const newCursorPos = start + insertedText.length;
          requestAnimationFrame(() => {
            setCursorPos(newCursorPos);
          });
        }
        return newText;
      });
    }
  }, []);

  // دالة معالجة زر الإنتر الآمنة
  const handleEnter = useCallback((cursorPos: number, setCursorPos: React.Dispatch<React.SetStateAction<number>>, setText: React.Dispatch<React.SetStateAction<string>>) => {
    handleInsertText('\n', 0, cursorPos, setCursorPos, setText);
  }, [handleInsertText]);

  // دالة الحذف الآمنة (Backspace)
  const handleBackspace = useCallback((cursorPos: number, setCursorPos: React.Dispatch<React.SetStateAction<number>>, setText: React.Dispatch<React.SetStateAction<string>>) => {
    setText((prevText) => {
      if (cursorPos <= 0 || prevText.length === 0) return prevText;
      const newText = prevText.slice(0, cursorPos - 1) + prevText.slice(cursorPos);
      requestAnimationFrame(() => {
        setCursorPos((prev) => Math.max(0, prev - 1));
      });
      return newText;
    });
  }, []);

  // الاستماع لضغط زر Enter لإعادة حساب الارتفاع التراكمي للمستند عبر requestIdleCallback غير المتزامن لضمان عدم تعليق المحرر
  useEffect(() => {
    const handleKeyDownEnter = (e: KeyboardEvent) => {
      if (e.key === 'Enter') {
        if (typeof window !== 'undefined' && 'requestIdleCallback' in window) {
          window.requestIdleCallback(() => {
            calculateCumulativeHeight();
          }, { timeout: 150 });
        } else {
          requestAnimationFrame(() => {
            calculateCumulativeHeight();
          });
        }
      }
    };

    document.addEventListener('keydown', handleKeyDownEnter, true);
    return () => {
      document.removeEventListener('keydown', handleKeyDownEnter, true);
    };
  }, [calculateCumulativeHeight]);

  // تحديث الارتفاع التراكمي عند تغير محتوى المستند أو زوم الصفحة (مؤجل لتجنب حجب الكتابة السريعة)
  useEffect(() => {
    if (mode === 'word') {
      const timer = setTimeout(() => {
        if (typeof window !== 'undefined' && 'requestIdleCallback' in window) {
          window.requestIdleCallback(() => {
            calculateCumulativeHeight();
          }, { timeout: 500 });
        } else {
          calculateCumulativeHeight();
        }
      }, 400);
      return () => clearTimeout(timer);
    }
  }, [wordState.contentHtml, wordState.zoom, wordState.paperSize, wordState.orientation, mode, calculateCumulativeHeight]);

  const collectLinkedBodyHtml = useCallback((customChunks?: string[], manualBreakOverride?: boolean[]) => {
    const metrics = calculateUnifiedPaperDimensionsAndScale({
      ...wordStateRef.current,
      zoom: 100,
    });
    const currentMeta = calculateUnifiedDocumentPagesWithMeta(wordStateRef.current.contentHtml, metrics);
    let chunks = customChunks;
    if (!chunks) {
      const bodyEls = Array.from(document.querySelectorAll<HTMLElement>('[data-word-target="body"]'));
      const mountedByIdx = new Map<number, string>();
      bodyEls.forEach((el, domIdx) => {
        const attr = el.getAttribute('data-page-index');
        const idx = attr !== null ? parseInt(attr, 10) : domIdx;
        if (!Number.isNaN(idx)) {
          mountedByIdx.set(idx, el.innerHTML || '<p><br></p>');
        }
      });
      const total = Math.max(currentMeta.pages.length, bodyEls.length);
      chunks = [];
      for (let i = 0; i < total; i++) {
        chunks.push(mountedByIdx.get(i) ?? currentMeta.pages[i] ?? '<p><br></p>');
      }
    }
    if (chunks.length === 0) {
      return wordStateRef.current.contentHtml || '';
    }
    const breaks = manualBreakOverride || currentMeta.manualBreakAfter;
    return reassembleLinkedDocumentHtml(chunks, breaks, MANUAL_PAGE_BREAK_HTML);
  }, []);

  const undoRedoActionsRef = useRef<{ undo: () => void; redo: () => void }>({
    undo: () => {},
    redo: () => {},
  });
  const resolveWordRangeRef = useRef<((focusEditor?: boolean) => { hostEl: HTMLElement | null; range: Range | null; activeParagraph: HTMLElement | null }) | null>(null);

  // Execute formatting command in Word contentEditable or Header/Footer
  const handleExecCommand = useCallback((command: string, value: string = '') => {
    if (command === 'undo') {
      undoRedoActionsRef.current.undo();
      return;
    }
    if (command === 'redo') {
      undoRedoActionsRef.current.redo();
      return;
    }
    if (command === 'selectAll') {
      if (mode === 'word') {
        setWordLastAction({ id: Date.now(), type: 'selectAll', action: 'selectAll' });
      } else {
        setSelectedRange({ start: 'A1', end: `${colIndexToLetter(currentSheet.colCount - 1)}${currentSheet.rowCount}` });
        setLastSavedText('تم تحديد كافة خلايا الورقة (Ctrl+A) ✓');
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
      }
      return;
    }
    if ((command === 'copy' || command === 'cut' || command === 'paste') && mode === 'word') {
      const activeEl = document.activeElement as HTMLElement | null;
      const isHeaderOrFooter =
        activeEl?.id === 'word-header-editable' ||
        activeEl?.id === 'word-footer-editable' ||
        Boolean(activeEl?.closest('[data-word-target="header"], [data-word-target="footer"]'));
      if (!isHeaderOrFooter) {
        setWordLastAction({ id: Date.now(), type: 'clipboard', action: command });
        return;
      }
      if (command === 'copy' || command === 'cut') {
        try {
          const selText = (window.getSelection()?.toString() || '').replace(/\r\n?/g, '\n').replace(/[\u200B\uFEFF]/g, '');
          if (selText) {
            try {
              localStorage.setItem('word_internal_clipboard', selText);
              localStorage.removeItem('word_internal_clipboard_html');
            } catch {}
            navigator.clipboard?.writeText(selText).catch(() => {});
          }
          document.execCommand(command);
          if (command === 'cut') {
            if (activeEl?.id === 'word-header-editable') {
              setWordState((prev) => ({ ...prev, headerText: activeEl.innerText }));
            } else if (activeEl?.id === 'word-footer-editable') {
              setWordState((prev) => ({ ...prev, footerText: activeEl.innerText }));
            }
          }
        } catch {}
        return;
      }
      navigator.clipboard?.readText().then((clipText) => {
        const textToInsert = clipText || (() => {
          try {
            return localStorage.getItem('word_internal_clipboard') || '';
          } catch {
            return '';
          }
        })();
        if (textToInsert) {
          document.execCommand('insertText', false, textToInsert);
          if (activeEl?.id === 'word-header-editable') {
            setWordState((prev) => ({ ...prev, headerText: activeEl.innerText }));
          } else if (activeEl?.id === 'word-footer-editable') {
            setWordState((prev) => ({ ...prev, footerText: activeEl.innerText }));
          }
        } else {
          document.execCommand('paste');
        }
      }).catch(() => {
        document.execCommand('paste');
      });
      return;
    }

    const allPagesSelected =
      mode === 'word' &&
      Boolean(document.querySelector('[data-word-target="body"][data-all-selected="true"]'));

    const activeEl = document.activeElement as HTMLElement | null;
    let targetEditable: HTMLElement | null = null;

    if (activeEl?.id === 'word-header-editable' || activeEl?.closest('[data-word-target="header"]')) {
      targetEditable = document.getElementById('word-header-editable');
    } else if (activeEl?.id === 'word-footer-editable' || activeEl?.closest('[data-word-target="footer"]')) {
      targetEditable = document.getElementById('word-footer-editable');
    } else if (activeEl?.isContentEditable || activeEl?.getAttribute('contenteditable') === 'true' || activeEl?.closest('[contenteditable="true"]')) {
      targetEditable = (activeEl.closest('[contenteditable="true"]') as HTMLElement) || activeEl;
    }

    if (!targetEditable) {
      const restored = mode === 'word' ? resolveWordRangeRef.current?.(true) : null;
      if (restored?.hostEl) {
        targetEditable = restored.hostEl;
      } else {
        targetEditable = (document.getElementById('word-body-editable') as HTMLElement | null) || wordEditorRef.current;
      }
    }

    if (targetEditable && !allPagesSelected && document.activeElement !== targetEditable) {
      targetEditable.focus({ preventScroll: true });
    }

    // In Word mode: Record history snapshot before mutating state via execCommand
    if (mode === 'word') {
      const currentWord = wordStateRef.current;
      let baseHistory = wordHistoryRef.current;
      if (wordTypingHistoryTimerRef.current) {
        clearTimeout(wordTypingHistoryTimerRef.current);
        wordTypingHistoryTimerRef.current = null;
      }
      if (wordSnapshotPendingRef.current) {
        baseHistory = [...baseHistory.slice(-49), wordSnapshotPendingRef.current];
        wordSnapshotPendingRef.current = null;
        setHasPendingWordHistory(false);
      }
      const nextHist = [...baseHistory.slice(-49), currentWord];
      wordHistoryRef.current = nextHist;
      wordRedoStackRef.current = [];
      setWordHistory(nextHist);
      setWordRedoStack([]);
    }

    try {
      if (allPagesSelected && command !== 'insertHTML' && command !== 'insertText') {
        const allBodies = Array.from(document.querySelectorAll<HTMLElement>('[data-word-target="body"]'));
        const sel = window.getSelection();
        for (const pageBody of allBodies) {
          if (!pageBody.textContent?.trim() && !pageBody.querySelector('img, table')) continue;
          pageBody.focus();
          if (sel) {
            const range = document.createRange();
            range.selectNodeContents(pageBody);
            sel.removeAllRanges();
            sel.addRange(range);
          }
          document.execCommand('styleWithCSS', false, 'true');
          document.execCommand(command, false, value);
        }
        if (allBodies.length > 0 && sel) {
          try {
            const fullRange = document.createRange();
            fullRange.setStart(allBodies[0], 0);
            const lastBody = allBodies[allBodies.length - 1];
            fullRange.setEndAfter(lastBody.lastChild || lastBody);
            sel.removeAllRanges();
            sel.addRange(fullRange);
          } catch {}
        }
      } else {
        document.execCommand('styleWithCSS', false, 'true');
        document.execCommand(command, false, value);
      }
    } catch (err) {
      console.warn('execCommand failed:', err);
    }

    if (
      mode === 'word' &&
      (command === 'insertOrderedList' || command === 'insertUnorderedList' || command === 'indent' || command === 'outdent')
    ) {
      const docDir = wordStateRef.current.direction === 'ltr' ? 'ltr' : 'rtl';
      const activeBodies = Array.from(document.querySelectorAll<HTMLElement>('[data-doc-editor="true"]'));
      if (activeBodies.length > 0) {
        activeBodies.forEach((b) => normalizeEditorListsDirection(b, docDir));
      } else if (targetEditable) {
        normalizeEditorListsDirection(targetEditable, docDir);
      }
    }

    const isHeaderOrFooter =
      targetEditable?.id === 'word-header-editable' ||
      targetEditable?.id === 'word-footer-editable';
    const headerEl = isHeaderOrFooter ? document.querySelector('[data-header-area="true"] [contenteditable="true"]') as HTMLElement | null : null;
    const footerEl = isHeaderOrFooter ? document.querySelector('[data-footer-area="true"] [contenteditable="true"]') as HTMLElement | null : null;
    const fullBodyHtml = isHeaderOrFooter ? wordStateRef.current.contentHtml : collectLinkedBodyHtml();

    setWordState((prev) => {
      const updated = {
        ...prev,
        contentHtml: fullBodyHtml || prev.contentHtml,
        headerText: headerEl ? headerEl.innerText : prev.headerText,
        footerText: footerEl ? footerEl.innerText : prev.footerText,
        ...(command === 'bold' ? { isBold: document.queryCommandState('bold') } : {}),
        ...(command === 'italic' ? { isItalic: document.queryCommandState('italic') } : {}),
        ...(command === 'underline' ? { isUnderline: document.queryCommandState('underline') } : {}),
        ...(command === 'justifyRight' ? { textAlign: 'right' as const } : {}),
        ...(command === 'justifyCenter' ? { textAlign: 'center' as const } : {}),
        ...(command === 'justifyLeft' ? { textAlign: 'left' as const } : {}),
        ...(command === 'justifyFull' ? { textAlign: 'justify' as const } : {}),
      };
      wordStateRef.current = updated;
      return updated;
    });
  }, [mode, collectLinkedBodyHtml, currentSheet]);

  // Quick Save (حفظ يدوي فوري مع إشعار نجاح وحفظ الإعدادات الافتراضية على ذاكرة الهاتف أندرويد بشكل غير مانع للخيط الرئيسي)
  const handleQuickSave = useCallback(async () => {
    try {
      const latestWordState = wordStateRef.current || wordState;
      localStorage.setItem('office_word_state', JSON.stringify(latestWordState));
      localStorage.setItem('office_excel_state', JSON.stringify(excelState));

      // Save default document settings for last saved document
      if (mode === 'word') {
        const defaultSettings = {
          orientation: latestWordState.orientation,
          paperSize: latestWordState.paperSize,
          margins: latestWordState.margins,
          customMargins: latestWordState.customMargins,
          fontFamily: latestWordState.fontFamily,
          fontSize: latestWordState.fontSize,
          lineSpacing: latestWordState.lineSpacing,
          pageBgColor: latestWordState.pageBgColor,
          borderStyle: latestWordState.borderStyle,
          showBorders: latestWordState.showBorders,
          showHeader: latestWordState.showHeader,
          showFooter: latestWordState.showFooter,
          headerText: latestWordState.headerText,
          footerText: latestWordState.footerText,
        };
        localStorage.setItem('office_default_document_settings', JSON.stringify(defaultSettings));
      }

      // Non-blocking asynchronous disk write via fileSystemService and Android Storage folder (genuine binary DOCX/XLSX)
      setTimeout(async () => {
        try {
          const isWord = mode === 'word';
          const cleanTitle = isWord ? latestWordState.title : excelState.title;
          const defaultFolder = localStorage.getItem('office_default_storage_folder') || 'Download documents Word excel';
          const ext = isWord ? 'docx' : 'xlsx';
          const fullTitle = cleanTitle.includes('.') ? cleanTitle : `${cleanTitle}.${ext}`;

          const blob = isWord
            ? await buildWordDocxBlob(latestWordState, true)
            : (await generateDocumentBlob('excel', 'xlsx', latestWordState, excelState, cleanTitle)).blob;

          const bytes = new Uint8Array(await blob.arrayBuffer());
          let binary = '';
          const chunkSize = 0x8000;
          for (let i = 0; i < bytes.length; i += chunkSize) {
            binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
          }
          await fileSystemService.saveDocumentFile(fullTitle, btoa(binary), undefined, defaultFolder);
        } catch (diskErr) {
          console.warn('Background disk save notice:', diskErr);
        }
      }, 10);

      // Save into office_local_documents library (ذاكرة التخزين المحلية)
      try {
        const isWord = mode === 'word';
        const docId = Date.now().toString();
        const cleanTitle = isWord ? latestWordState.title : excelState.title;

        // Save to Firestore asynchronously only when authenticated and cloud sync is available
        if (isCloudSyncAvailable()) {
          saveDocumentToFirestore(
            sanitizeFirestoreDocId(`${mode}_${(cleanTitle || docId).replace(/\s+/g, '_')}`, cleanTitle),
            cleanTitle,
            isWord ? latestWordState.contentHtml : '',
            isWord
              ? { mode: 'word', wordState: latestWordState, isBackground: true }
              : { mode: 'excel', excelState, isBackground: true }
          ).catch(() => {});
        }

        const baseName = cleanTitle.replace(/\.[^/.]+$/, '');
        const rawExtMatch = cleanTitle.match(/\.([a-zA-Z0-9]+)$/);
        const ext = rawExtMatch ? rawExtMatch[1].toLowerCase() : (isWord ? 'docx' : 'xlsx');
        const fullTitle = cleanTitle.includes('.') ? cleanTitle : `${cleanTitle}.${ext}`;

        upsertLocalSavedDocument({
          id: docId,
          title: fullTitle,
          name: baseName,
          format: ext,
          mode,
          updatedAt: new Date().toISOString(),
          wordState: isWord ? { ...latestWordState, title: fullTitle } : undefined,
          excelState: !isWord ? { ...excelState, title: fullTitle } : undefined,
        });
      } catch (err) {
        console.error(err);
      }

      const savedFp = computeDocumentFingerprint(mode, latestWordState, excelState);
      persistSavedFingerprint(savedFp);
      setSavedDocFingerprint(savedFp);
      void writeRecoverySnapshot({
        version: 1,
        mode,
        title: mode === 'word' ? latestWordState.title : excelState.title,
        wordState: latestWordState,
        excelState,
        hasUnsavedChanges: false,
        savedFingerprint: savedFp,
        currentFingerprint: savedFp,
        updatedAt: Date.now(),
      });

      const now = Date.now();
      const timeStr = new Date(now).toLocaleTimeString('ar-SA', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
      setLastAutoSaveTime(timeStr);
      setLastAutoSaveTimestamp(now);
      setAutoSaveStatus('saved');
      setLastSavedText('تم حفظ المستند في الذاكرة المحلية والهاتف بنجاح ✓');
      showToast('تم الحفظ اليدوي الفوري وتخزين الهاتف بنجاح', 'both');
      setTimeout(() => {
        setLastSavedText('محفوظ تلقائياً (Room)');
      }, 3500);
    } catch (e) {
      setLastSavedText('تعذر الحفظ في الذاكرة');
    }
  }, [wordState, excelState, mode, showToast]);

  // Undo & Redo History Stacks (سجل التراجع والإعادة المتعدد للخطوات)
  const [wordHistory, setWordHistory] = useState<WordDocumentState[]>([]);
  const [wordRedoStack, setWordRedoStack] = useState<WordDocumentState[]>([]);
  const [excelHistory, setExcelHistory] = useState<ExcelState[]>([]);
  const [excelRedoStack, setExcelRedoStack] = useState<ExcelState[]>([]);

  // Synchronized refs for atomic & rapid multi-step Word Undo/Redo
  const wordStateRef = useRef<WordDocumentState>(wordState);
  wordStateRef.current = wordState;
  const wordHistoryRef = useRef<WordDocumentState[]>(wordHistory);
  wordHistoryRef.current = wordHistory;
  const wordRedoStackRef = useRef<WordDocumentState[]>(wordRedoStack);
  wordRedoStackRef.current = wordRedoStack;

  const wordTypingHistoryTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const wordSnapshotPendingRef = useRef<WordDocumentState | null>(null);
  const suppressTypingHistoryUntilRef = useRef<number>(0);
  const [hasPendingWordHistory, setHasPendingWordHistory] = useState<boolean>(false);

  // Synchronized refs for atomic & rapid multi-step Excel Undo/Redo
  const excelStateRef = useRef<ExcelState>(excelState);
  excelStateRef.current = excelState;
  const excelHistoryRef = useRef<ExcelState[]>(excelHistory);
  excelHistoryRef.current = excelHistory;
  const excelRedoStackRef = useRef<ExcelState[]>(excelRedoStack);
  excelRedoStackRef.current = excelRedoStack;

  const excelDragHistoryTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const excelPendingDragSnapshotRef = useRef<ExcelState | null>(null);
  const [hasPendingExcelDragHistory, setHasPendingExcelDragHistory] = useState(false);

  const commitExcelUpdate = useCallback((
    updater: (prev: ExcelState) => ExcelState,
    options?: { recordHistory?: boolean; debounceMs?: number }
  ) => {
    const recordHistory = options?.recordHistory ?? true;
    const debounceMs = options?.debounceMs ?? 0;
    const current = excelStateRef.current;
    const next = updater(current);
    if (next === current) return;

    if (recordHistory) {
      if (debounceMs > 0) {
        if (!excelPendingDragSnapshotRef.current) {
          excelPendingDragSnapshotRef.current = current;
          setHasPendingExcelDragHistory(true);
        }
        if (excelDragHistoryTimerRef.current) {
          clearTimeout(excelDragHistoryTimerRef.current);
        }
        excelDragHistoryTimerRef.current = setTimeout(() => {
          const pending = excelPendingDragSnapshotRef.current;
          if (pending) {
            const nextHist = [...excelHistoryRef.current.slice(-49), pending];
            excelHistoryRef.current = nextHist;
            excelRedoStackRef.current = [];
            setExcelHistory(nextHist);
            setExcelRedoStack([]);
            excelPendingDragSnapshotRef.current = null;
            setHasPendingExcelDragHistory(false);
          }
          excelDragHistoryTimerRef.current = null;
        }, debounceMs);
      } else {
        let baseHistory = excelHistoryRef.current;
        if (excelDragHistoryTimerRef.current) {
          clearTimeout(excelDragHistoryTimerRef.current);
          excelDragHistoryTimerRef.current = null;
        }
        if (excelPendingDragSnapshotRef.current) {
          baseHistory = [...baseHistory.slice(-49), excelPendingDragSnapshotRef.current];
          excelPendingDragSnapshotRef.current = null;
          setHasPendingExcelDragHistory(false);
        }
        const nextHist = [...baseHistory.slice(-49), current];
        excelHistoryRef.current = nextHist;
        excelRedoStackRef.current = [];
        setExcelHistory(nextHist);
        setExcelRedoStack([]);
      }
    }

    excelStateRef.current = next;
    setExcelState(next);
  }, []);

  const modeRef = useRef<AppMode>(mode);
  modeRef.current = mode;
  const isAutoSaveEnabledRef = useRef<boolean>(isAutoSaveEnabled);
  isAutoSaveEnabledRef.current = isAutoSaveEnabled;
  const savedDocFingerprintRef = useRef<string>(savedDocFingerprint);
  savedDocFingerprintRef.current = savedDocFingerprint;

  const deferredWordState = useDeferredValue(wordState);
  const deferredExcelState = useDeferredValue(excelState);

  const currentDocFingerprint = useMemo(
    () => computeDocumentFingerprint(mode, deferredWordState, deferredExcelState),
    [mode, deferredWordState, deferredExcelState]
  );

  // Establish initial baseline fingerprint once on mount if none was recorded yet
  useEffect(() => {
    if (!savedDocFingerprintRef.current) {
      const initialFp = computeDocumentFingerprint(modeRef.current, wordStateRef.current, excelStateRef.current);
      persistSavedFingerprint(initialFp);
      setSavedDocFingerprint(initialFp);
      savedDocFingerprintRef.current = initialFp;
    }
  }, []);

  const hasUnsavedChanges = useMemo(
    () => Boolean(savedDocFingerprint) && currentDocFingerprint !== savedDocFingerprint,
    [currentDocFingerprint, savedDocFingerprint]
  );
  const hasUnsavedChangesRef = useRef<boolean>(hasUnsavedChanges);
  hasUnsavedChangesRef.current = hasUnsavedChanges;

  // Multi-layer Android-resilient auto-save + crash recovery snapshot flush (serialized with concurrency lock)
  const flushAndroidAutoSave = useCallback(async (updateUiStatus = true) => {
    if (autoSaveInFlightRef.current) {
      autoSaveQueuedRef.current = true;
      return;
    }
    autoSaveInFlightRef.current = true;
    try {
      const currentWord = wordStateRef.current;
      const currentExcel = excelStateRef.current;
      const currentMode = modeRef.current;
      const currentFp = computeDocumentFingerprint(currentMode, currentWord, currentExcel);
      const savedFp = savedDocFingerprintRef.current || currentFp;
      const dirtyNow = currentFp !== savedFp;

      try {
        await writeRecoverySnapshot({
          version: 1,
          mode: currentMode,
          title: currentMode === 'word' ? currentWord.title : currentExcel.title,
          wordState: currentWord,
          excelState: currentExcel,
          hasUnsavedChanges: dirtyNow,
          savedFingerprint: savedFp,
          currentFingerprint: currentFp,
          updatedAt: Date.now(),
        });
      } catch {}

      if (!isAutoSaveEnabledRef.current) return;
      try {
        const serializedWord = JSON.stringify(currentWord);
        const serializedExcel = JSON.stringify(currentExcel);

        localStorage.setItem(docStateKey, serializedWord);
        localStorage.setItem('office_word_state', serializedWord);
        localStorage.setItem('office_excel_state', serializedExcel);
        localStorage.setItem('office_app_mode', currentMode);
        localStorage.setItem('cached_document_content', currentWord.contentHtml || '');
        localStorage.setItem('cached_document_time', String(Date.now()));

        const activeTitle = currentMode === 'word' ? currentWord.title : currentExcel.title;
        const safeDocId = sanitizeFirestoreDocId(
          `${currentMode}_${(activeTitle || 'doc').replace(/[^a-zA-Z0-9\u0600-\u06FF_-]/g, '_')}`,
          activeTitle
        );
        void saveDocumentLocally(
          safeDocId,
          currentMode === 'word' ? (currentWord.contentHtml || '') : serializedExcel,
          activeTitle || (currentMode === 'word' ? 'مستند وورد' : 'مصنف إكسل'),
          currentMode === 'word'
            ? { mode: 'word', wordState: currentWord }
            : { mode: 'excel', excelState: currentExcel }
        );

        void fileSystemService.writeAutoSaveSnapshot('word', serializedWord);
        void fileSystemService.writeAutoSaveSnapshot('excel', serializedExcel);

        if (updateUiStatus) {
          const now = Date.now();
          const timeStr = new Date(now).toLocaleTimeString('ar-SA', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
          setLastAutoSaveTime(timeStr);
          setLastAutoSaveTimestamp(now);
          if (autoSaveStatusRef.current !== 'saved') setAutoSaveStatus('saved');
          setLastSavedText(`محفوظ تلقائياً في ${timeStr} ✓`);
        }
      } catch (e) {
        console.warn('Android multi-layer auto-save notice:', e);
        if (updateUiStatus && autoSaveStatusRef.current !== 'saved') setAutoSaveStatus('saved');
      }
    } finally {
      autoSaveInFlightRef.current = false;
      if (autoSaveQueuedRef.current) {
        autoSaveQueuedRef.current = false;
        setTimeout(() => {
          void flushAndroidAutoSave(updateUiStatus);
        }, 0);
      }
    }
  }, []);

  // Debounced auto-save on document changes (1500ms idle debounce to avoid stalling rapid typing)
  useEffect(() => {
    if (!isAutoSaveEnabled) {
      if (autoSaveStatusRef.current !== 'disabled') setAutoSaveStatus('disabled');
      setLastSavedText(hasUnsavedChanges ? 'تعديلات غير محفوظة' : 'الحفظ التلقائي متوقف');
      return;
    }

    if (autoSaveStatusRef.current !== 'saving') {
      setAutoSaveStatus('saving');
    }
    const timer = setTimeout(() => {
      const runFlush = () => {
        void flushAndroidAutoSave(true);
      };
      if (typeof window !== 'undefined' && 'requestIdleCallback' in window) {
        window.requestIdleCallback(runFlush, { timeout: 600 });
      } else {
        runFlush();
      }
    }, 1500);

    return () => clearTimeout(timer);
  }, [wordState, excelState, mode, isAutoSaveEnabled, hasUnsavedChanges, flushAndroidAutoSave]);

  // Debounced & locked Word -> Excel financial summary auto-sync (420ms, never loops back from Excel)
  useEffect(() => {
    if (mode !== 'word' || !autoSyncWordExcel) return;
    const hasLinkedSummarySheet = excelStateRef.current.sheets.some(
      (s) => s.id === 'sheet-financial-summary' || s.name === 'خلاصة المبالغ المالية'
    );
    if (!hasLinkedSummarySheet) return;

    if (wordExcelSyncTimerRef.current) {
      clearTimeout(wordExcelSyncTimerRef.current);
    }
    wordExcelSyncTimerRef.current = setTimeout(() => {
      wordExcelSyncTimerRef.current = null;
      if (wordExcelSyncInFlightRef.current) return;
      wordExcelSyncInFlightRef.current = true;
      try {
        const prevExcel = excelStateRef.current;
        const res = syncWordItemsToExcelSheet(wordStateRef.current, prevExcel, { source: 'word' });
        if (res.importedCount > 0) {
          const prevSheet = prevExcel.sheets.find((s) => s.id === res.activeSheetId);
          const nextSheet = res.sheets.find((s) => s.id === res.activeSheetId);
          if (JSON.stringify(prevSheet?.data || {}) !== JSON.stringify(nextSheet?.data || {})) {
            setExcelState((prev) => ({
              ...prev,
              sheets: res.sheets,
            }));
          }
        }
      } catch (err) {
        console.warn('Debounced Word->Excel sync notice:', err);
      } finally {
        wordExcelSyncInFlightRef.current = false;
      }
    }, 420);

    return () => {
      if (wordExcelSyncTimerRef.current) {
        clearTimeout(wordExcelSyncTimerRef.current);
        wordExcelSyncTimerRef.current = null;
      }
    };
  }, [wordState.contentHtml, mode, autoSyncWordExcel]);

  // Immediate flush + RAM cleanup when Android app moves to background, and unsaved exit guard on beforeunload
  useEffect(() => {
    let appListenerHandle: { remove: () => Promise<void> } | null = null;

    const setupAndroidLifecycle = async () => {
      if (!Capacitor.isNativePlatform()) return;
      try {
        appListenerHandle = await CapacitorApp.addListener('appStateChange', ({ isActive }) => {
          if (!isActive) {
            void flushAndroidAutoSave(false);
            memoryManager.cleanAll();
          }
        });
      } catch {}
    };
    void setupAndroidLifecycle();

    const handleVisibilityChange = () => {
      if (document.visibilityState === 'hidden') {
        void flushAndroidAutoSave(false);
        memoryManager.cleanAll();
      }
    };
    const handlePageHide = () => {
      void flushAndroidAutoSave(false);
    };
    const handleBeforeUnload = (e: BeforeUnloadEvent) => {
      void flushAndroidAutoSave(false);
      if (hasUnsavedChangesRef.current) {
        e.preventDefault();
        e.returnValue = '';
      }
    };

    document.addEventListener('visibilitychange', handleVisibilityChange);
    window.addEventListener('pagehide', handlePageHide);
    window.addEventListener('beforeunload', handleBeforeUnload);

    return () => {
      if (appListenerHandle) {
        void appListenerHandle.remove().catch(() => {});
      }
      document.removeEventListener('visibilitychange', handleVisibilityChange);
      window.removeEventListener('pagehide', handlePageHide);
      window.removeEventListener('beforeunload', handleBeforeUnload);
    };
  }, [flushAndroidAutoSave]);

  // Startup crash recovery detection & native snapshot restoration
  useEffect(() => {
    const recoverFromCrashOrSnapshot = async () => {
      try {
        // 1. Check if previous session terminated abnormally with unsaved edits
        const uncleanSnapshot = await checkUncleanShutdownRecovery();
        if (uncleanSnapshot) {
          setCrashRecoverySnapshot(uncleanSnapshot);
          setIsCrashRecoveryOpen(true);
        }
        // Mark current session as active for crash/force-close monitoring
        markSessionActive();

        // 2. Native storage fallback if localStorage was wiped
        if (!localStorage.getItem(docStateKey)) {
          const nativeWordJson = await fileSystemService.readAutoSaveSnapshot('word');
          if (nativeWordJson) {
            const parsedWord = JSON.parse(nativeWordJson) as Partial<WordDocumentState>;
            if (parsedWord && (parsedWord.contentHtml || parsedWord.title)) {
              setWordState((prev) => ({ ...prev, ...parsedWord }));
              localStorage.setItem(docStateKey, nativeWordJson);
            }
          } else {
            const lastDocId = localStorage.getItem('last_active_document_id');
            if (lastDocId) {
              await waitForAuthReady();
              if (isUserAuthenticatedForCloud()) {
                const docData = await loadDocumentFromFirestore(
                  sanitizeFirestoreDocId(lastDocId.replace(/\s+/g, '_'), lastDocId)
                );
                if (docData) {
                  setWordState((prev) => ({ ...prev, contentHtml: docData.contentHtml, title: docData.title }));
                }
              }
            }
          }
        }

        if (!localStorage.getItem('office_excel_state')) {
          const nativeExcelJson = await fileSystemService.readAutoSaveSnapshot('excel');
          if (nativeExcelJson) {
            const parsedExcel = JSON.parse(nativeExcelJson) as ExcelState;
            if (parsedExcel && Array.isArray(parsedExcel.sheets) && parsedExcel.sheets.length > 0) {
              commitExcelUpdate(() => parsedExcel, { recordHistory: false });
              localStorage.setItem('office_excel_state', nativeExcelJson);
            }
          }
        }
      } catch (e) {
        console.warn('Auto-recovery notice:', e);
      }
    };
    void recoverFromCrashOrSnapshot();
  }, [commitExcelUpdate]);

  // Text-only equality check so paper/design settings never pollute or get reverted by text Undo/Redo
  const areWordTextStatesEqual = useCallback((a: WordDocumentState, b: WordDocumentState): boolean => {
    if (a === b) return true;
    return (
      a.contentHtml === b.contentHtml &&
      a.headerText === b.headerText &&
      a.footerText === b.footerText &&
      a.wordSpacing === b.wordSpacing &&
      a.wordSpacingUnit === b.wordSpacingUnit &&
      a.letterSpacing === b.letterSpacing &&
      a.letterSpacingUnit === b.letterSpacingUnit
    );
  }, []);

  // Dynamic canUndo, canRedo, and step counts based on active mode
  const undoCount = mode === 'word'
    ? (wordHistory.length + (hasPendingWordHistory ? 1 : 0))
    : (excelHistory.length + (hasPendingExcelDragHistory ? 1 : 0));
  const redoCount = mode === 'word' ? wordRedoStack.length : excelRedoStack.length;
  const canUndo = undoCount > 0;
  const canRedo = redoCount > 0;

  // Multi-step Undo handler (يختص بالتراجع النصي والكتابي دون المساس بإعدادات الورقة)
  const handleUndo = useCallback(() => {
    if (mode === 'word') {
      if (wordTypingHistoryTimerRef.current) {
        clearTimeout(wordTypingHistoryTimerRef.current);
        wordTypingHistoryTimerRef.current = null;
      }

      const current = wordStateRef.current;

      // 1. If there is a distinct pending typing snapshot not yet committed, undo text directly to it
      if (wordSnapshotPendingRef.current) {
        const pendingSnap = wordSnapshotPendingRef.current;
        wordSnapshotPendingRef.current = null;
        setHasPendingWordHistory(false);
        if (!areWordTextStatesEqual(pendingSnap, current)) {
          const restoredState: WordDocumentState = {
            ...current,
            contentHtml: pendingSnap.contentHtml,
            headerText: pendingSnap.headerText,
            footerText: pendingSnap.footerText,
            wordSpacing: pendingSnap.wordSpacing,
            wordSpacingUnit: pendingSnap.wordSpacingUnit,
            letterSpacing: pendingSnap.letterSpacing,
            letterSpacingUnit: pendingSnap.letterSpacingUnit,
          };
          const nextRedo = [current, ...wordRedoStackRef.current].slice(0, 50);
          wordRedoStackRef.current = nextRedo;
          wordStateRef.current = restoredState;
          setWordRedoStack(nextRedo);
          setWordState(restoredState);
          const remaining = wordHistoryRef.current.length;
          setLastSavedText(remaining > 0 ? `تم التراجع عن النص (${remaining} متبقية) ↩️` : 'تم التراجع عن آخر كتابة ↩️');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          return;
        }
      }

      // 2. Otherwise pop the most recent distinct text snapshot from wordHistory
      const currentHist = [...wordHistoryRef.current];
      let previousState: WordDocumentState | undefined;
      while (currentHist.length > 0) {
        const candidate = currentHist.pop()!;
        if (!areWordTextStatesEqual(candidate, current)) {
          previousState = candidate;
          break;
        }
      }

      if (!previousState) {
        wordHistoryRef.current = [];
        setWordHistory([]);
        setLastSavedText('لا توجد خطوات نصية سابقة للتراجع عنها');
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
        return;
      }

      const restoredState: WordDocumentState = {
        ...current,
        contentHtml: previousState.contentHtml,
        headerText: previousState.headerText,
        footerText: previousState.footerText,
        wordSpacing: previousState.wordSpacing,
        wordSpacingUnit: previousState.wordSpacingUnit,
        letterSpacing: previousState.letterSpacing,
        letterSpacingUnit: previousState.letterSpacingUnit,
      };
      const nextRedo = [current, ...wordRedoStackRef.current].slice(0, 50);
      wordHistoryRef.current = currentHist;
      wordRedoStackRef.current = nextRedo;
      wordStateRef.current = restoredState;
      setWordHistory(currentHist);
      setWordRedoStack(nextRedo);
      setWordState(restoredState);
      setLastSavedText(currentHist.length > 0 ? `تم التراجع (${currentHist.length} متبقية) ↩️` : 'تم التراجع بنجاح ↩️');
      setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
    } else {
      if (excelDragHistoryTimerRef.current) {
        clearTimeout(excelDragHistoryTimerRef.current);
        excelDragHistoryTimerRef.current = null;
      }
      setIsCellEditing(false);

      const current = excelStateRef.current;
      if (excelPendingDragSnapshotRef.current) {
        const pendingSnap = excelPendingDragSnapshotRef.current;
        excelPendingDragSnapshotRef.current = null;
        setHasPendingExcelDragHistory(false);
        if (pendingSnap !== current) {
          const restoredExcel: ExcelState = {
            ...current,
            sheets: pendingSnap.sheets,
            activeSheetId: pendingSnap.sheets.some((s) => s.id === current.activeSheetId)
              ? current.activeSheetId
              : pendingSnap.activeSheetId,
          };
          const nextRedo = [current, ...excelRedoStackRef.current].slice(0, 50);
          excelRedoStackRef.current = nextRedo;
          excelStateRef.current = restoredExcel;
          setExcelRedoStack(nextRedo);
          setExcelState(restoredExcel);
          setLastSavedText('تم التراجع عن بيانات الخلايا بنجاح ↩️');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          return;
        }
      }

      const currentHist = excelHistoryRef.current;
      if (currentHist.length === 0) {
        setLastSavedText('لا توجد خطوات سابقة للتراجع عنها في الجدول');
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
        return;
      }
      const previousState = currentHist[currentHist.length - 1];
      const newHistory = currentHist.slice(0, -1);
      const restoredExcel: ExcelState = {
        ...current,
        sheets: previousState.sheets,
        activeSheetId: previousState.sheets.some((s) => s.id === current.activeSheetId)
          ? current.activeSheetId
          : previousState.activeSheetId,
      };
      const nextRedo = [current, ...excelRedoStackRef.current].slice(0, 50);
      excelHistoryRef.current = newHistory;
      excelRedoStackRef.current = nextRedo;
      excelStateRef.current = restoredExcel;
      setExcelHistory(newHistory);
      setExcelRedoStack(nextRedo);
      setExcelState(restoredExcel);
      setLastSavedText(newHistory.length > 0 ? `تم التراجع (${newHistory.length} متبقية) ↩️` : 'تم التراجع عن خطوة الجدول ↩️');
      setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
    }
  }, [mode, areWordTextStatesEqual]);

  // Multi-step Redo handler (يختص بالتقدم النصي والكتابي دون المساس بإعدادات الورقة)
  const handleRedo = useCallback(() => {
    if (mode === 'word') {
      if (wordTypingHistoryTimerRef.current) {
        clearTimeout(wordTypingHistoryTimerRef.current);
        wordTypingHistoryTimerRef.current = null;
      }
      wordSnapshotPendingRef.current = null;
      setHasPendingWordHistory(false);

      const current = wordStateRef.current;
      const newRedoStack = [...wordRedoStackRef.current];
      let nextState: WordDocumentState | undefined;
      while (newRedoStack.length > 0) {
        const candidate = newRedoStack.shift()!;
        if (!areWordTextStatesEqual(candidate, current)) {
          nextState = candidate;
          break;
        }
      }

      if (!nextState) {
        wordRedoStackRef.current = [];
        setWordRedoStack([]);
        setLastSavedText('لا توجد خطوات للتقدم إليها في المستند');
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
        return;
      }

      const restoredState: WordDocumentState = {
        ...current,
        contentHtml: nextState.contentHtml,
        headerText: nextState.headerText,
        footerText: nextState.footerText,
        wordSpacing: nextState.wordSpacing,
        wordSpacingUnit: nextState.wordSpacingUnit,
        letterSpacing: nextState.letterSpacing,
        letterSpacingUnit: nextState.letterSpacingUnit,
      };
      const nextHist = [...wordHistoryRef.current.slice(-49), current];
      wordHistoryRef.current = nextHist;
      wordRedoStackRef.current = newRedoStack;
      wordStateRef.current = restoredState;
      setWordHistory(nextHist);
      setWordRedoStack(newRedoStack);
      setWordState(restoredState);
      setLastSavedText(newRedoStack.length > 0 ? `تم التقدم (${newRedoStack.length} متبقية) ↪️` : 'تم التقدم بنجاح ↪️');
      setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
    } else {
      if (excelDragHistoryTimerRef.current) {
        clearTimeout(excelDragHistoryTimerRef.current);
        excelDragHistoryTimerRef.current = null;
      }
      excelPendingDragSnapshotRef.current = null;
      setHasPendingExcelDragHistory(false);
      setIsCellEditing(false);

      const currentRedo = excelRedoStackRef.current;
      if (currentRedo.length === 0) {
        setLastSavedText('لا توجد خطوات للتقدم إليها في الجدول');
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
        return;
      }
      const nextState = currentRedo[0];
      const newRedoStack = currentRedo.slice(1);
      const current = excelStateRef.current;
      const restoredExcel: ExcelState = {
        ...current,
        sheets: nextState.sheets,
        activeSheetId: nextState.sheets.some((s) => s.id === current.activeSheetId)
          ? current.activeSheetId
          : nextState.activeSheetId,
      };
      const nextHist = [...excelHistoryRef.current.slice(-49), current];
      excelHistoryRef.current = nextHist;
      excelRedoStackRef.current = newRedoStack;
      excelStateRef.current = restoredExcel;
      setExcelHistory(nextHist);
      setExcelRedoStack(newRedoStack);
      setExcelState(restoredExcel);
      setLastSavedText(newRedoStack.length > 0 ? `تم التقدم (${newRedoStack.length} متبقية) ↪️` : 'تم التقدم عن خطوة الجدول ↪️');
      setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
    }
  }, [mode, areWordTextStatesEqual]);

  undoRedoActionsRef.current = { undo: handleUndo, redo: handleRedo };

  // Update Word State partial: record Undo/Redo ONLY for textual content changes, leaving paper settings independent
  const handleUpdateWordState = useCallback((partial: Partial<WordDocumentState>) => {
    const current = wordStateRef.current;
    const nextState: WordDocumentState = { ...current, ...partial };

    // Detect if text/content actually changed
    const hasTextContentChange = !areWordTextStatesEqual(current, nextState);

    // Check if any field at all changed (avoid redundant re-renders)
    const hasAnyFieldChange = (Object.keys(partial) as Array<keyof WordDocumentState>).some(
      (k) => partial[k] !== current[k]
    );
    if (!hasAnyFieldChange) {
      return;
    }

    if (hasTextContentChange) {
      const isPureTyping = Object.keys(partial).length === 1 && 'contentHtml' in partial;
      if (isPureTyping) {
        if (Date.now() >= suppressTypingHistoryUntilRef.current) {
          if (!wordSnapshotPendingRef.current) {
            wordSnapshotPendingRef.current = current;
            setHasPendingWordHistory(true);
          }
          if (wordTypingHistoryTimerRef.current) {
            clearTimeout(wordTypingHistoryTimerRef.current);
          }
          wordTypingHistoryTimerRef.current = setTimeout(() => {
            const pending = wordSnapshotPendingRef.current;
            if (pending && !areWordTextStatesEqual(pending, wordStateRef.current)) {
              const nextHist = [...wordHistoryRef.current.slice(-49), pending];
              wordHistoryRef.current = nextHist;
              wordRedoStackRef.current = [];
              setWordHistory(nextHist);
              setWordRedoStack([]);
            }
            wordSnapshotPendingRef.current = null;
            setHasPendingWordHistory(false);
            wordTypingHistoryTimerRef.current = null;
          }, 450);
        }
      } else if (Date.now() >= suppressTypingHistoryUntilRef.current) {
        let baseHistory = wordHistoryRef.current;
        if (wordTypingHistoryTimerRef.current) {
          clearTimeout(wordTypingHistoryTimerRef.current);
          wordTypingHistoryTimerRef.current = null;
        }
        if (wordSnapshotPendingRef.current) {
          if (!areWordTextStatesEqual(wordSnapshotPendingRef.current, current)) {
            baseHistory = [...baseHistory.slice(-49), wordSnapshotPendingRef.current];
          }
          wordSnapshotPendingRef.current = null;
          setHasPendingWordHistory(false);
        }
        const topSnap = baseHistory[baseHistory.length - 1];
        if (!topSnap || !areWordTextStatesEqual(topSnap, current)) {
          const nextHist = [...baseHistory.slice(-49), current];
          wordHistoryRef.current = nextHist;
          wordRedoStackRef.current = [];
          setWordHistory(nextHist);
          setWordRedoStack([]);
        }
      }
    }

    // Update ref synchronously so back-to-back calls never read stale state
    wordStateRef.current = nextState;
    setWordState((prev) => {
      const updated = { ...prev, ...partial };

      if (
        partial.margins !== undefined ||
        partial.customMargins !== undefined ||
        partial.paperSize !== undefined ||
        partial.orientation !== undefined ||
        partial.fontFamily !== undefined ||
        partial.fontSize !== undefined ||
        partial.lineSpacing !== undefined ||
        partial.pageBgColor !== undefined ||
        partial.marginTopBottom !== undefined ||
        partial.marginLeftRight !== undefined
      ) {
        try {
          const defaultSettings = {
            orientation: updated.orientation,
            paperSize: updated.paperSize,
            margins: updated.margins,
            customMargins: updated.customMargins,
            fontFamily: updated.fontFamily,
            fontSize: updated.fontSize,
            lineSpacing: updated.lineSpacing,
            pageBgColor: updated.pageBgColor,
            showBorders: updated.showBorders,
            borderStyle: updated.borderStyle,
            pageBorderStyle: updated.pageBorderStyle,
            showHeader: updated.showHeader,
            showFooter: updated.showFooter,
            headerText: updated.headerText,
            footerText: updated.footerText,
          };
          localStorage.setItem('office_default_document_settings', JSON.stringify(defaultSettings));
        } catch (e) {
          console.warn('Auto-save default document settings notice:', e);
        }
      }

      return updated;
    });
  }, [areWordTextStatesEqual]);

  const handleWordUpdateContent = useCallback(
    (html: string) => handleUpdateWordState({ contentHtml: html }),
    [handleUpdateWordState]
  );

  const handleWordTargetFocus = useCallback(
    (target: 'body' | 'header' | 'footer') => setWordActiveTarget(target),
    []
  );

  const handleWordSelectTable = useCallback((inTable: boolean) => {
    setIsTableActive(inTable);
    if (inTable) {
      setWordActiveTab((prev) => (prev !== 'table' ? 'table' : prev));
    } else {
      setWordActiveTab((prev) => (prev === 'table' ? 'home' : prev));
      setActiveTableFormatState(null);
    }
  }, []);

  const handleWordSelectImage = useCallback((inImage: boolean) => {
    setIsImageActive(inImage);
    if (inImage) {
      setWordActiveTab((prev) => (prev !== 'picture' ? 'picture' : prev));
    }
  }, []);

  const handleInsertOrUpdateSummaryInWord = useCallback(
    (nextContentHtml: string, replacedExisting: boolean, totalDocs: number) => {
      handleUpdateWordState({ contentHtml: nextContentHtml });
      const actionMsg = replacedExisting
        ? `تم تحديث خلاصة المستندات (${totalDocs}) داخل محرر وورد`
        : `تم إنشاء وإدراج خلاصة المستندات (${totalDocs}) في محرر وورد`;
      setLastSavedText(actionMsg);
      showToast(actionMsg, 'local');
      setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 3000);
    },
    [handleUpdateWordState, showToast]
  );

  const handleQuickInsertSyncSummary = useCallback(async () => {
    try {
      const currentWord = wordStateRef.current;
      const currentExcel = excelStateRef.current;
      const summaries = await collectAllDocumentsSummaries(
        currentWord,
        { title: currentExcel.title, sheets: currentExcel.sheets },
        { includeLocal: true, includeCloud: true }
      );
      const summaryBlockHtml = buildWordSummaryContainerHtml(summaries, {
        scopeLabel: 'كافة المستندات (النشطة والمحفوظة محلياً وسحابياً)',
        includeExcelDetailTable: true,
        activeExcel: {
          title: currentExcel.title,
          sheets: currentExcel.sheets,
          activeSheetId: currentExcel.activeSheetId,
        },
      });
      const { html, replacedExisting } = upsertSyncSummaryIntoWordHtml(
        currentWord.contentHtml,
        summaryBlockHtml,
        'replace-or-top'
      );
      handleInsertOrUpdateSummaryInWord(html, replacedExisting, summaries.length);
    } catch (err) {
      console.error('handleQuickInsertSyncSummary error:', err);
      showToast('تعذر إنشاء الخلاصة، يرجى المحاولة عبر نافذة الربط والمزامنة', 'local');
    }
  }, [handleInsertOrUpdateSummaryInWord, showToast]);

  const [isWordAiModalOpen, setIsWordAiModalOpen] = useState(false);
  const [wordAiPanelTab, setWordAiPanelTab] = useState<WordAiPanelTab>('rewrite');
  const [wordAiPanelPreset, setWordAiPanelPreset] = useState<string | undefined>(undefined);
  const [wordAiTriggerSeq, setWordAiTriggerSeq] = useState(0);

  // Completely isolated independent studio windows (Gemini / ChatGPT / Canva)
  const [openPlatformStudios, setOpenPlatformStudios] = useState<Record<ExternalAiPlatformId, boolean>>({
    gemini: false,
    chatgpt: false,
    canva: false,
  });
  const [focusedPlatformStudio, setFocusedPlatformStudio] = useState<ExternalAiPlatformId | null>(null);
  const [studioResults, setStudioResults] = useState<Record<ExternalAiPlatformId, string>>({
    gemini: '',
    chatgpt: '',
    canva: '',
  });
  const isPlatformMiniWindowOpen =
    openPlatformStudios.gemini || openPlatformStudios.chatgpt || openPlatformStudios.canva;
  const platformMiniWindowId: ExternalAiPlatformId =
    focusedPlatformStudio && openPlatformStudios[focusedPlatformStudio]
      ? focusedPlatformStudio
      : openPlatformStudios.gemini
      ? 'gemini'
      : openPlatformStudios.chatgpt
      ? 'chatgpt'
      : openPlatformStudios.canva
      ? 'canva'
      : 'gemini';
  const sharedExternalAiResult = studioResults[platformMiniWindowId] || '';
  const setSharedExternalAiResult = useCallback(
    (val: string) => {
      setStudioResults((prev) => (prev[platformMiniWindowId] === val ? prev : { ...prev, [platformMiniWindowId]: val }));
    },
    [platformMiniWindowId]
  );
  const latestAiEnhancementRef = useRef<string>('');
  const excelWorkspaceContainerRef = useRef<HTMLDivElement | null>(null);

  // Saved Word Caret / Selection / Paragraph Snapshot (survives Mini-Window & Panel interactions)
  interface SavedWordCaretSnapshot {
    range: Range;
    hostEl: HTMLElement;
    pageIndex: number;
    activeParagraph: HTMLElement | null;
    charOffset: number;
    selectedText: string;
    isCollapsed: boolean;
  }
  const savedWordCaretSnapshotRef = useRef<SavedWordCaretSnapshot | null>(null);
  const [savedAiSelectedText, setSavedAiSelectedText] = useState('');
  const [hasSavedWordSelectionOrPara, setHasSavedWordSelectionOrPara] = useState(false);

  const measureBodyLogicalOffset = useCallback((root: HTMLElement, targetNode: Node, targetOffset: number): number => {
    try {
      const r = document.createRange();
      r.selectNodeContents(root);
      r.setEnd(targetNode, targetOffset);
      return r.toString().length;
    } catch {
      return 0;
    }
  }, []);

  const placeCaretAtBodyOffset = useCallback((root: HTMLElement, targetOffset: number): Range | null => {
    try {
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
      let remaining = Math.max(0, targetOffset);
      let node = walker.nextNode() as Text | null;
      let lastText: Text | null = null;
      while (node) {
        lastText = node;
        const len = node.data.length;
        if (remaining <= len) {
          const r = document.createRange();
          r.setStart(node, remaining);
          r.collapse(true);
          return r;
        }
        remaining -= len;
        node = walker.nextNode() as Text | null;
      }
      const r = document.createRange();
      if (lastText) {
        r.setStart(lastText, lastText.data.length);
      } else {
        r.selectNodeContents(root);
      }
      r.collapse(true);
      return r;
    } catch {
      return null;
    }
  }, []);

  const isWordAiModalOpenRef = useRef(isWordAiModalOpen);
  isWordAiModalOpenRef.current = isWordAiModalOpen;
  const isPlatformMiniWindowOpenRef = useRef(isPlatformMiniWindowOpen);
  isPlatformMiniWindowOpenRef.current = isPlatformMiniWindowOpen;

  const captureWordCaretSnapshot = useCallback((forceSyncUi: boolean = false) => {
    if (mode !== 'word') return;
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const range = sel.getRangeAt(0);
    const anchorEl =
      range.startContainer.nodeType === Node.TEXT_NODE
        ? range.startContainer.parentElement
        : (range.startContainer as HTMLElement | null);
    if (!anchorEl) return;
    if (
      anchorEl.closest('[data-word-ai-docked-panel="true"]') ||
      anchorEl.closest('[data-word-platform-mini-window="true"]')
    ) {
      return;
    }
    const hostEl = anchorEl.closest('[data-word-target="body"]') as HTMLElement | null;
    if (!hostEl) return;

    const pageIndex = Number(hostEl.getAttribute('data-page-index') || '0');
    const candidatePara = anchorEl.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, div.word-para') as HTMLElement | null;
    const activeParagraph =
      candidatePara && hostEl.contains(candidatePara) && candidatePara !== hostEl
        ? candidatePara
        : null;
    const selText = sel.toString().trim();
    const charOffset = measureBodyLogicalOffset(hostEl, range.endContainer, range.endOffset);

    try {
      savedWordCaretSnapshotRef.current = {
        range: range.cloneRange(),
        hostEl,
        pageIndex,
        activeParagraph,
        charOffset,
        selectedText: selText,
        isCollapsed: sel.isCollapsed,
      };
      // Only trigger React state updates on App when an AI surface is open or explicitly opening
      if (forceSyncUi || isWordAiModalOpenRef.current || isPlatformMiniWindowOpenRef.current) {
        const paraText = activeParagraph?.innerText?.trim() || '';
        const nextText = selText || paraText;
        const nextHasSel = Boolean(selText || (activeParagraph && paraText.length > 0));
        setSavedAiSelectedText((prev) => (prev === nextText ? prev : nextText));
        setHasSavedWordSelectionOrPara((prev) => (prev === nextHasSel ? prev : nextHasSel));
      }
    } catch {
      // ignore clone range errors
    }
  }, [measureBodyLogicalOffset, mode]);

  useEffect(() => {
    if (mode !== 'word') return;
    let captureTimer: ReturnType<typeof setTimeout> | null = null;
    const onCapture = () => {
      if (captureTimer) clearTimeout(captureTimer);
      captureTimer = setTimeout(() => {
        captureTimer = null;
        captureWordCaretSnapshot(false);
      }, 220);
    };
    document.addEventListener('selectionchange', onCapture);
    document.addEventListener('mouseup', onCapture, true);
    document.addEventListener('keyup', onCapture, true);
    document.addEventListener('touchend', onCapture, true);
    return () => {
      if (captureTimer) clearTimeout(captureTimer);
      document.removeEventListener('selectionchange', onCapture);
      document.removeEventListener('mouseup', onCapture, true);
      document.removeEventListener('keyup', onCapture, true);
      document.removeEventListener('touchend', onCapture, true);
    };
  }, [captureWordCaretSnapshot, mode]);

  const resolveAndRestoreWordRange = useCallback(
    (focusEditor: boolean = true): { hostEl: HTMLElement | null; range: Range | null; activeParagraph: HTMLElement | null } => {
      const sel = window.getSelection();
      const liveAnchor =
        sel && sel.rangeCount > 0
          ? sel.anchorNode?.nodeType === Node.TEXT_NODE
            ? sel.anchorNode.parentElement
            : (sel.anchorNode as HTMLElement | null)
          : null;
      const liveHost = liveAnchor?.closest('[data-word-target="body"]') as HTMLElement | null;

      if (sel && sel.rangeCount > 0 && liveHost) {
        const candidatePara = liveAnchor?.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, div.word-para') as HTMLElement | null;
        const activeParagraph =
          candidatePara && liveHost.contains(candidatePara) && candidatePara !== liveHost ? candidatePara : null;
        return { hostEl: liveHost, range: sel.getRangeAt(0), activeParagraph };
      }

      const snap = savedWordCaretSnapshotRef.current;
      let hostEl: HTMLElement | null =
        snap?.hostEl && document.contains(snap.hostEl)
          ? snap.hostEl
          : (document.querySelector(`[data-word-target="body"][data-page-index="${snap?.pageIndex ?? 0}"]`) as HTMLElement | null) ||
            (document.getElementById('word-body-editable') as HTMLElement | null) ||
            (document.querySelector('[data-word-target="body"]') as HTMLElement | null);

      if (!hostEl) return { hostEl: null, range: null, activeParagraph: null };

      let resolvedRange: Range | null = null;
      if (snap?.range && hostEl.contains(snap.range.startContainer) && hostEl.contains(snap.range.endContainer)) {
        try {
          resolvedRange = snap.range.cloneRange();
        } catch {
          resolvedRange = null;
        }
      }
      if (!resolvedRange && snap) {
        resolvedRange = placeCaretAtBodyOffset(hostEl, snap.charOffset);
      }
      if (!resolvedRange) {
        try {
          const r = document.createRange();
          r.selectNodeContents(hostEl);
          r.collapse(false);
          resolvedRange = r;
        } catch {
          resolvedRange = null;
        }
      }

      const resolvedPara =
        snap?.activeParagraph && hostEl.contains(snap.activeParagraph)
          ? snap.activeParagraph
          : resolvedRange
          ? ((
              (resolvedRange.startContainer.nodeType === Node.TEXT_NODE
                ? resolvedRange.startContainer.parentElement
                : (resolvedRange.startContainer as HTMLElement | null)
              )?.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, div.word-para') as HTMLElement | null
            ) ?? null)
          : null;

      if (focusEditor) {
        hostEl.setAttribute('inputmode', suppressSystemKeyboard ? 'none' : 'text');
        try {
          hostEl.focus({ preventScroll: true });
        } catch {
          hostEl.focus();
        }
        if (sel && resolvedRange) {
          try {
            sel.removeAllRanges();
            sel.addRange(resolvedRange);
          } catch {}
        }
      }

      return {
        hostEl,
        range: resolvedRange,
        activeParagraph: resolvedPara && resolvedPara !== hostEl && hostEl.contains(resolvedPara) ? resolvedPara : null,
      };
    },
    [placeCaretAtBodyOffset, suppressSystemKeyboard]
  );

  resolveWordRangeRef.current = resolveAndRestoreWordRange;

  const handleRestoreWordCaret = useCallback(() => {
    resolveAndRestoreWordRange(true);
  }, [resolveAndRestoreWordRange]);

  const handleInsertWordImageHtml = useCallback(
    (html: string) => {
      if (mode !== 'word') {
        handleExecCommand('insertHTML', html);
        return;
      }

      const { hostEl, range } = resolveAndRestoreWordRange(true);
      if (!hostEl) {
        handleExecCommand('insertHTML', html);
        return;
      }

      // Record clean Undo snapshot before mutating Word state
      const currentWord = wordStateRef.current;
      if (wordTypingHistoryTimerRef.current) {
        clearTimeout(wordTypingHistoryTimerRef.current);
        wordTypingHistoryTimerRef.current = null;
      }
      let baseHistory = wordHistoryRef.current;
      if (wordSnapshotPendingRef.current) {
        baseHistory = [...baseHistory.slice(-49), wordSnapshotPendingRef.current];
        wordSnapshotPendingRef.current = null;
        setHasPendingWordHistory(false);
      }
      const nextHist = [...baseHistory.slice(-49), currentWord];
      wordHistoryRef.current = nextHist;
      wordRedoStackRef.current = [];
      setWordHistory(nextHist);
      setWordRedoStack([]);

      const tempContainer = document.createElement('div');
      tempContainer.innerHTML = html.trim();

      // Normalize to ensure empty <p><br></p> exists both BEFORE and AFTER the inserted image block
      const makeEmptyPara = () => {
        const p = document.createElement('p');
        p.setAttribute('dir', 'auto');
        p.innerHTML = '<br>';
        return p;
      };
      const isBlankPara = (node: Node | null): boolean => {
        if (!node || node.nodeType !== Node.ELEMENT_NODE) return false;
        const el = node as HTMLElement;
        return (el.tagName === 'P' || el.tagName === 'DIV') && !el.textContent?.trim() && !el.querySelector('img, table');
      };

      const rawChildren = Array.from(tempContainer.childNodes).filter(
        (n) => n.nodeType !== Node.TEXT_NODE || Boolean((n.textContent || '').trim())
      );
      const nodesToInsert: Node[] = [];
      if (!isBlankPara(rawChildren[0] || null)) {
        nodesToInsert.push(makeEmptyPara());
      }
      nodesToInsert.push(...rawChildren);
      const trailingEmptyPara = isBlankPara(rawChildren[rawChildren.length - 1] || null)
        ? (rawChildren[rawChildren.length - 1] as HTMLElement)
        : makeEmptyPara();
      if (trailingEmptyPara !== rawChildren[rawChildren.length - 1]) {
        nodesToInsert.push(trailingEmptyPara);
      }

      const flowRoot =
        (hostEl.querySelector('.word-page-flow-root') as HTMLElement | null) || hostEl;

      let insertedAtExactCursor = false;
      if (range && hostEl.contains(range.startContainer)) {
        try {
          if (!range.collapsed) {
            range.deleteContents();
          }
          const startNode = range.startContainer;
          const startEl =
            startNode.nodeType === Node.TEXT_NODE ? startNode.parentElement : (startNode as HTMLElement | null);
          const enclosingBlock = startEl?.closest(
            'p, h1, h2, h3, h4, h5, h6, li, blockquote, div.word-para'
          ) as HTMLElement | null;

          if (enclosingBlock && flowRoot.contains(enclosingBlock) && enclosingBlock !== flowRoot) {
            const parentContainer = enclosingBlock.parentElement || flowRoot;
            const isBlockEmpty =
              !enclosingBlock.textContent?.trim() && !enclosingBlock.querySelector('img, table');

            if (isBlockEmpty) {
              nodesToInsert.forEach((n) => parentContainer.insertBefore(n, enclosingBlock));
              enclosingBlock.remove();
            } else {
              const afterRange = document.createRange();
              afterRange.setStart(range.endContainer, range.endOffset);
              afterRange.setEndAfter(enclosingBlock.lastChild || enclosingBlock);
              const trailingFrag = afterRange.extractContents();

              const refSibling = enclosingBlock.nextSibling;
              nodesToInsert.forEach((n) => parentContainer.insertBefore(n, refSibling));

              if (trailingFrag.textContent?.trim() || trailingFrag.querySelector('img, table, span')) {
                const trailingBlock = enclosingBlock.cloneNode(false) as HTMLElement;
                trailingBlock.appendChild(trailingFrag);
                parentContainer.insertBefore(trailingBlock, refSibling);
              }
              if (!enclosingBlock.textContent?.trim() && !enclosingBlock.querySelector('img, table')) {
                enclosingBlock.innerHTML = '<br>';
              }
            }
            insertedAtExactCursor = true;
          } else {
            const frag = document.createDocumentFragment();
            nodesToInsert.forEach((n) => frag.appendChild(n));
            range.insertNode(frag);
            insertedAtExactCursor = true;
          }
        } catch (err) {
          console.warn('Exact cursor image insertion fallback:', err);
        }
      }

      if (!insertedAtExactCursor) {
        nodesToInsert.forEach((n) => flowRoot.appendChild(n));
      }

      // Place caret inside the trailing empty paragraph right below the inserted image
      try {
        const sel = window.getSelection();
        if (sel && document.contains(trailingEmptyPara)) {
          const r = document.createRange();
          r.setStart(trailingEmptyPara, 0);
          r.collapse(true);
          sel.removeAllRanges();
          sel.addRange(r);
        }
      } catch {}

      const fullBodyHtml = collectLinkedBodyHtml();
      setWordState((prev) => {
        const updated = {
          ...prev,
          contentHtml: fullBodyHtml || prev.contentHtml,
        };
        wordStateRef.current = updated;
        return updated;
      });
    },
    [mode, resolveAndRestoreWordRange, handleExecCommand, collectLinkedBodyHtml]
  );

  const handleInsertWordShapeHtml = useCallback(
    (shapeHtml: string, _shapeMeta?: ShapeCatalogItem) => {
      if (mode !== 'word') {
        handleExecCommand('insertHTML', shapeHtml);
        return;
      }

      const { hostEl, range } = resolveAndRestoreWordRange(true);
      if (!hostEl) {
        handleExecCommand('insertHTML', shapeHtml);
        return;
      }

      // Record clean Undo snapshot before mutating Word state
      const currentWord = wordStateRef.current;
      if (wordTypingHistoryTimerRef.current) {
        clearTimeout(wordTypingHistoryTimerRef.current);
        wordTypingHistoryTimerRef.current = null;
      }
      let baseHistory = wordHistoryRef.current;
      if (wordSnapshotPendingRef.current) {
        baseHistory = [...baseHistory.slice(-49), wordSnapshotPendingRef.current];
        wordSnapshotPendingRef.current = null;
        setHasPendingWordHistory(false);
      }
      const nextHist = [...baseHistory.slice(-49), currentWord];
      wordHistoryRef.current = nextHist;
      wordRedoStackRef.current = [];
      setWordHistory(nextHist);
      setWordRedoStack([]);

      const tempContainer = document.createElement('div');
      tempContainer.innerHTML = shapeHtml.trim();

      const makeEmptyPara = () => {
        const p = document.createElement('p');
        p.setAttribute('dir', 'auto');
        p.innerHTML = '<br>';
        return p;
      };
      const isBlankPara = (node: Node | null): boolean => {
        if (!node || node.nodeType !== Node.ELEMENT_NODE) return false;
        const el = node as HTMLElement;
        return (
          (el.tagName === 'P' || el.tagName === 'DIV') &&
          !el.matches('[data-word-shape="true"], .word-shape-wrapper') &&
          !el.textContent?.trim() &&
          !el.querySelector('img, table, svg, [data-word-shape="true"], .word-shape-wrapper')
        );
      };

      const rawChildren = Array.from(tempContainer.childNodes).filter(
        (n) => n.nodeType !== Node.TEXT_NODE || Boolean((n.textContent || '').trim())
      );
      const insertedShapeNode =
        rawChildren
          .map((n) => {
            if (n.nodeType !== Node.ELEMENT_NODE) return null;
            const el = n as HTMLElement;
            if (el.matches('[data-word-shape="true"], .word-shape-wrapper')) return el;
            return el.querySelector('[data-word-shape="true"], .word-shape-wrapper') as HTMLElement | null;
          })
          .find(Boolean) || null;
      const shapeUid = insertedShapeNode?.getAttribute('data-shape-uid') || '';

      const nodesToInsert: Node[] = [];
      if (!isBlankPara(rawChildren[0] || null)) {
        nodesToInsert.push(makeEmptyPara());
      }
      nodesToInsert.push(...rawChildren);
      const trailingEmptyPara = isBlankPara(rawChildren[rawChildren.length - 1] || null)
        ? (rawChildren[rawChildren.length - 1] as HTMLElement)
        : makeEmptyPara();
      if (trailingEmptyPara !== rawChildren[rawChildren.length - 1]) {
        nodesToInsert.push(trailingEmptyPara);
      }

      const flowRoot =
        (hostEl.querySelector('.word-page-flow-root') as HTMLElement | null) || hostEl;

      let insertedAtExactCursor = false;
      if (range && hostEl.contains(range.startContainer)) {
        try {
          if (!range.collapsed) {
            range.deleteContents();
          }
          const startNode = range.startContainer;
          const startEl =
            startNode.nodeType === Node.TEXT_NODE ? startNode.parentElement : (startNode as HTMLElement | null);
          const enclosingShape = startEl?.closest(
            '[data-word-shape="true"], .word-shape-wrapper'
          ) as HTMLElement | null;

          if (enclosingShape && flowRoot.contains(enclosingShape)) {
            const parentContainer = enclosingShape.parentElement || flowRoot;
            const refSibling = enclosingShape.nextSibling;
            nodesToInsert.forEach((n) => parentContainer.insertBefore(n, refSibling));
            insertedAtExactCursor = true;
          } else {
            const enclosingBlock = startEl?.closest(
              'p, h1, h2, h3, h4, h5, h6, li, blockquote, div.word-para'
            ) as HTMLElement | null;

            if (enclosingBlock && flowRoot.contains(enclosingBlock) && enclosingBlock !== flowRoot) {
              const parentContainer = enclosingBlock.parentElement || flowRoot;
              const isBlockEmpty =
                !enclosingBlock.textContent?.trim() &&
                !enclosingBlock.querySelector('img, table, svg, [data-word-shape="true"], .word-shape-wrapper');

              if (isBlockEmpty) {
                nodesToInsert.forEach((n) => parentContainer.insertBefore(n, enclosingBlock));
                enclosingBlock.remove();
              } else {
                const afterRange = document.createRange();
                afterRange.setStart(range.endContainer, range.endOffset);
                afterRange.setEndAfter(enclosingBlock.lastChild || enclosingBlock);
                const trailingFrag = afterRange.extractContents();

                const refSibling = enclosingBlock.nextSibling;
                nodesToInsert.forEach((n) => parentContainer.insertBefore(n, refSibling));

                if (
                  trailingFrag.textContent?.trim() ||
                  trailingFrag.querySelector('img, table, span, svg, [data-word-shape="true"]')
                ) {
                  const trailingBlock = enclosingBlock.cloneNode(false) as HTMLElement;
                  trailingBlock.appendChild(trailingFrag);
                  parentContainer.insertBefore(trailingBlock, refSibling);
                }
                if (
                  !enclosingBlock.textContent?.trim() &&
                  !enclosingBlock.querySelector('img, table, svg, [data-word-shape="true"]')
                ) {
                  enclosingBlock.innerHTML = '<br>';
                }
              }
              insertedAtExactCursor = true;
            } else {
              const frag = document.createDocumentFragment();
              nodesToInsert.forEach((n) => frag.appendChild(n));
              range.insertNode(frag);
              insertedAtExactCursor = true;
            }
          }
        } catch (err) {
          console.warn('Exact cursor shape insertion fallback:', err);
        }
      }

      if (!insertedAtExactCursor) {
        nodesToInsert.forEach((n) => flowRoot.appendChild(n));
      }

      // Place caret inside the trailing empty paragraph right below the inserted shape
      try {
        const sel = window.getSelection();
        if (sel && document.contains(trailingEmptyPara)) {
          const r = document.createRange();
          r.setStart(trailingEmptyPara, 0);
          r.collapse(true);
          sel.removeAllRanges();
          sel.addRange(r);
        }
      } catch {}

      const fullBodyHtml = collectLinkedBodyHtml();
      setWordState((prev) => {
        const updated = {
          ...prev,
          contentHtml: fullBodyHtml || prev.contentHtml,
        };
        wordStateRef.current = updated;
        return updated;
      });

      if (shapeUid) {
        setWordLastAction({
          id: Date.now(),
          type: 'shape',
          action: 'inserted',
          value: shapeUid,
        });
      }
    },
    [mode, resolveAndRestoreWordRange, handleExecCommand, collectLinkedBodyHtml]
  );

  const handleOpenWordAi = useCallback(
    (initialTab: WordAiPanelTab = 'rewrite', initialPreset?: string) => {
      captureWordCaretSnapshot(true);
      setMode('word');
      if (initialTab === 'external' && isExternalAiPlatformId(initialPreset)) {
        setOpenPlatformStudios((prev) => (prev[initialPreset] ? prev : { ...prev, [initialPreset]: true }));
        setFocusedPlatformStudio(initialPreset);
        return;
      }
      setWordAiPanelTab(initialTab);
      setWordAiPanelPreset(initialPreset);
      setWordAiTriggerSeq((prev) => prev + 1);
      setIsWordAiModalOpen(true);
    },
    [captureWordCaretSnapshot]
  );

  const handleApplyAiText = useCallback(
    (text: string, applyMode: WordAiApplyMode, isHtml?: boolean, targetPageIndex?: number) => {
      if (!text.trim()) return;
      latestAiEnhancementRef.current = text;
      const lineSpacingVal = wordStateRef.current.lineSpacing || 1.6;
      const rawFormattedHtml =
        isHtml || looksLikeHtmlContent(text)
          ? sanitizeAiPrintHtml(text)
          : plainTextToPrintHtml(text, lineSpacingVal);
      const formattedHtml = normalizeCanvaImportedHtml(rawFormattedHtml, lineSpacingVal) || rawFormattedHtml;

      // Flush pending typing snapshot & record clean Undo snapshot before AI mutation
      const currentWord = wordStateRef.current;
      if (wordTypingHistoryTimerRef.current) {
        clearTimeout(wordTypingHistoryTimerRef.current);
        wordTypingHistoryTimerRef.current = null;
      }
      let baseHistory = wordHistoryRef.current;
      if (
        wordSnapshotPendingRef.current &&
        !areWordTextStatesEqual(wordSnapshotPendingRef.current, currentWord)
      ) {
        baseHistory = [...baseHistory.slice(-49), wordSnapshotPendingRef.current];
      }
      wordSnapshotPendingRef.current = null;
      setHasPendingWordHistory(false);

      const nextHist = [...baseHistory.slice(-49), currentWord];
      wordHistoryRef.current = nextHist;
      wordRedoStackRef.current = [];
      setWordHistory(nextHist);
      setWordRedoStack([]);

      // Suppress duplicate typing history snapshot during direct WordEditor DOM reflow
      suppressTypingHistoryUntilRef.current = Date.now() + 750;

      if (mode === 'word') {
        setWordLastAction({
          id: Date.now() + Math.floor(Math.random() * 1000),
          type: 'aiApply',
          action: applyMode,
          value: JSON.stringify({ html: formattedHtml, rawText: text, targetPageIndex }),
        });
      } else {
        if (applyMode === 'replaceDocument') {
          handleUpdateWordState({ contentHtml: formattedHtml });
        } else if (applyMode === 'newPage') {
          const breakTag = `<div style="page-break-after: always; break-after: page; height: 0px; margin: 0; padding: 0;" class="manual-page-break" data-manual-page-break="true"></div>`;
          handleUpdateWordState({
            contentHtml: (wordStateRef.current.contentHtml || '') + breakTag + formattedHtml,
          });
        } else {
          handleUpdateWordState({
            contentHtml:
              applyMode === 'replace' || applyMode === 'replaceParagraph' || applyMode === 'replacePage'
                ? formattedHtml
                : (wordStateRef.current.contentHtml || '') + formattedHtml,
          });
        }
      }

      setLastSavedText('تم تطبيق التنسيق مباشرة داخل المحرر وتحديث الصفحات ✓');
      setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2600);
    },
    [areWordTextStatesEqual, handleUpdateWordState, mode]
  );

  const handleQuickImportAiEnhancement = useCallback(async () => {
    captureWordCaretSnapshot();
    let textToImport = sharedExternalAiResult.trim() || latestAiEnhancementRef.current.trim();
    let isHtmlImport = looksLikeHtmlContent(textToImport);
    if (!textToImport) {
      try {
        let clipHtml = '';
        let clipText = '';
        if (typeof navigator !== 'undefined' && navigator.clipboard && typeof navigator.clipboard.read === 'function') {
          try {
            const items = await navigator.clipboard.read();
            for (const item of items) {
              if (item.types.includes('text/html') && !clipHtml) {
                const b = await item.getType('text/html');
                clipHtml = (await b.text()).trim();
              }
              if (item.types.includes('text/plain') && !clipText) {
                const b = await item.getType('text/plain');
                clipText = (await b.text()).trim();
              }
            }
          } catch {
            // Fallback to readText
          }
        }
        if (!clipHtml && !clipText) {
          clipText = (await navigator.clipboard?.readText())?.trim() || '';
        }
        const candidate = clipHtml || clipText;
        if (candidate && !isPreparedExternalPromptWrapper(clipText || candidate)) {
          textToImport = clipHtml ? normalizeCanvaImportedHtml(sanitizeAiPrintHtml(clipHtml)) || clipHtml : clipText;
          isHtmlImport = Boolean(clipHtml) || looksLikeHtmlContent(textToImport);
          setSharedExternalAiResult(clipText || textToImport);
        }
      } catch {
        // Clipboard access may require explicit paste gesture
      }
    }

    if (textToImport) {
      handleApplyAiText(
        textToImport,
        hasSavedWordSelectionOrPara ? 'replace' : 'insert',
        isHtmlImport
      );
      showToast('تم استيراد ولصق التحسين في موضع المؤشر بنجاح ✓', 'local');
      return;
    }

    // No ready enhancement yet — open docked panel on import box
    setWordAiPanelTab('external');
    setWordAiPanelPreset('import_paste');
    setWordAiTriggerSeq((prev) => prev + 1);
    setIsWordAiModalOpen(true);
    showToast('الصق النتيجة المحسنة أو نفّذ التحسين ثم انقر «استيراد/لصق التحسين»', 'local');
  }, [
    captureWordCaretSnapshot,
    handleApplyAiText,
    hasSavedWordSelectionOrPara,
    setSharedExternalAiResult,
    sharedExternalAiResult,
    showToast,
  ]);

  const handleApplyAiSuggestion = useCallback((suggestion: string) => {
    const formattedHtml = `<p style="text-align: justify; line-height: ${wordState.lineSpacing || 1.15}; margin-bottom: 2pt;">${suggestion}</p>`;
    handleExecCommand('insertHTML', formattedHtml);
    setLastSavedText('تم إدراج وتحسين الصياغة عبر Gemini AI بنجاح ✓');
    setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
  }, [handleExecCommand, wordState.lineSpacing]);

  const handleSyncWordToExcelSheet = useCallback(
    (sheets: ExcelSheet[], activeSheetId: string, importedCount: number) => {
      commitExcelUpdate((prev) => ({
        ...prev,
        sheets,
        activeSheetId,
      }));
      const msg = `تمت مزامنة هدف وورد وعدد (${importedCount}) بنود إلى ورقة خلاصة_مستند_وورد`;
      setLastSavedText(msg);
      showToast(msg, 'local');
      setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 3000);
    },
    [commitExcelUpdate, showToast]
  );

  const handleSwitchMode = useCallback(
    (nextMode: AppMode) => {
      const prevMode = mode;
      setMode(nextMode);
      if (
        prevMode === 'excel' &&
        nextMode === 'word' &&
        autoSyncWordExcel &&
        /data-word-excel-sync-summary=["']true["']/i.test(wordStateRef.current.contentHtml || '')
      ) {
        const currentWord = wordStateRef.current;
        const currentExcel = excelStateRef.current;
        collectAllDocumentsSummaries(
          currentWord,
          { title: currentExcel.title, sheets: currentExcel.sheets },
          { includeLocal: true, includeCloud: false }
        )
          .then((summaries) => {
            const summaryBlockHtml = buildWordSummaryContainerHtml(summaries, {
              scopeLabel: 'مزامنة تلقائية فورية (وورد ↔ إكسل)',
              includeExcelDetailTable: true,
              activeExcel: {
                title: currentExcel.title,
                sheets: currentExcel.sheets,
                activeSheetId: currentExcel.activeSheetId,
              },
            });
            const { html, replacedExisting } = upsertSyncSummaryIntoWordHtml(
              wordStateRef.current.contentHtml,
              summaryBlockHtml,
              'replace-only'
            );
            if (replacedExisting && html !== wordStateRef.current.contentHtml) {
              handleUpdateWordState({ contentHtml: html });
              showToast('تم تحديث خلاصة جدول إكسل داخل محرر وورد تلقائياً', 'local');
            }
          })
          .catch((err) => console.warn('Auto-sync mode switch notice:', err));
      }
    },
    [mode, autoSyncWordExcel, handleUpdateWordState, showToast]
  );

  // Update Excel Selected Cell Data (supports single cell or multi-cell selectedRange)
  const handleUpdateSelectedCell = (partial: Partial<CellData>) => {
    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((sheet) => {
        if (sheet.id !== sheetId) return sheet;

        const targetAddrs = new Set<string>();
        if (selectedRange && selectedRange.start && selectedRange.end) {
          const s = parseCellAddress(selectedRange.start);
          const e = parseCellAddress(selectedRange.end);
          if (s && e) {
            const minCol = Math.min(s.colIndex, e.colIndex);
            const maxCol = Math.max(s.colIndex, e.colIndex);
            const minRow = Math.min(s.row, e.row);
            const maxRow = Math.max(s.row, e.row);
            for (let r = minRow; r <= maxRow; r++) {
              for (let c = minCol; c <= maxCol; c++) {
                targetAddrs.add(`${colIndexToLetter(c)}${r}`);
              }
            }
          }
        }
        if (targetAddrs.size === 0 && selectedCell) {
          targetAddrs.add(selectedCell);
        }

        const newData = { ...sheet.data };
        targetAddrs.forEach((addr) => {
          const currentCell = newData[addr] || { value: '' };
          newData[addr] = {
            ...currentCell,
            ...partial,
          };
        });

        return {
          ...sheet,
          data: newData,
        };
      });
      return { ...prev, sheets: updatedSheets };
    });
  };

  // تنفيذ اختصارات لوحة مفاتيح أندرويد المرتبطة بأزرار CTRL / ALT / SHIFT في الشريط السفلي
  const handleShortcutAction = async (action: string) => {
    if (mode === 'word') {
      switch (action) {
        case 'bold':
          handleExecCommand('bold');
          break;
        case 'italic':
          handleExecCommand('italic');
          break;
        case 'underline':
          handleExecCommand('underline');
          break;
        case 'undo':
          handleUndo();
          break;
        case 'redo':
          handleRedo();
          break;
        case 'selectAll': {
          handleExecCommand('selectAll');
          break;
        }
        case 'copy': {
          const allPagesSelected = Boolean(document.querySelector('[data-word-target="body"][data-all-selected="true"]'));
          if (allPagesSelected) {
            setWordLastAction({ id: Date.now(), type: 'clipboard', action: 'copy' });
            setLastSavedText('تم نسخ كامل نص المستند ✓');
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
            break;
          }
          const activeEl = document.activeElement as HTMLElement | null;
          const isHeaderOrFooter =
            activeEl?.id === 'word-header-editable' ||
            activeEl?.id === 'word-footer-editable' ||
            Boolean(activeEl?.closest('[data-word-target="header"], [data-word-target="footer"]'));
          if (!isHeaderOrFooter && (!window.getSelection() || window.getSelection()?.isCollapsed)) {
            resolveAndRestoreWordRange(true);
          }
          const selText = window.getSelection()?.toString() || '';
          if (!isHeaderOrFooter && (document.activeElement?.closest('[data-word-target="body"]') || selText)) {
            setWordLastAction({ id: Date.now(), type: 'clipboard', action: 'copy' });
            setLastSavedText('تم نسخ النص المحدد ✓');
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
            break;
          }
          if (selText) {
            try {
              localStorage.setItem('word_internal_clipboard', selText);
              addClipboardHistoryItem(selText, 'word');
            } catch {}
            navigator.clipboard?.writeText(selText).catch(() => {});
          }
          document.execCommand('copy');
          setLastSavedText('تم نسخ النص المحدد ✓');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          break;
        }
        case 'cut': {
          const allPagesSelected = Boolean(document.querySelector('[data-word-target="body"][data-all-selected="true"]'));
          if (allPagesSelected) {
            setWordLastAction({ id: Date.now(), type: 'clipboard', action: 'cut' });
            setLastSavedText('تم قص كامل نص المستند ✓');
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
            break;
          }
          const activeEl = document.activeElement as HTMLElement | null;
          const isHeaderOrFooter =
            activeEl?.id === 'word-header-editable' ||
            activeEl?.id === 'word-footer-editable' ||
            Boolean(activeEl?.closest('[data-word-target="header"], [data-word-target="footer"]'));
          if (!isHeaderOrFooter && (!window.getSelection() || window.getSelection()?.isCollapsed)) {
            resolveAndRestoreWordRange(true);
          }
          const selText = window.getSelection()?.toString() || '';
          if (!isHeaderOrFooter && (document.activeElement?.closest('[data-word-target="body"]') || selText)) {
            setWordLastAction({ id: Date.now(), type: 'clipboard', action: 'cut' });
            setLastSavedText('تم قص النص المحدد ✓');
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
            break;
          }
          if (selText) {
            try {
              localStorage.setItem('word_internal_clipboard', selText);
              addClipboardHistoryItem(selText, 'word');
            } catch {}
            navigator.clipboard?.writeText(selText).catch(() => {});
          }
          document.execCommand('cut');
          setWordState((prev) => ({ ...prev, contentHtml: collectLinkedBodyHtml() || prev.contentHtml }));
          setLastSavedText('تم قص النص المحدد ✓');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          break;
        }
        case 'save':
          handleQuickSave();
          break;
        case 'print':
          handleOpenPrintPreview();
          break;
        case 'paste': {
          handleExecCommand('paste');
          break;
        }
        case 'find': {
          const findBtn = document.querySelector('[title*="بحث"]') as HTMLElement | null;
          if (findBtn) {
            findBtn.click();
          } else {
            const q = prompt('البحث داخل المستند:');
            if (q && (window as any).find) {
              (window as any).find(q);
            }
          }
          break;
        }
        case 'delete': {
          const allPagesSelected = Boolean(document.querySelector('[data-word-target="body"][data-all-selected="true"]'));
          if (allPagesSelected) {
            setWordLastAction({ id: Date.now(), type: 'clipboard', action: 'deleteSelection' });
            setLastSavedText('تم حذف كامل نص المستند ✓');
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
            break;
          }
          const sel = window.getSelection();
          if (sel && sel.rangeCount > 0 && !sel.isCollapsed && sel.toString().length > 0) {
            try {
              document.execCommand('delete');
            } catch {
              sel.getRangeAt(0).deleteContents();
            }
            setLastSavedText('تم حذف النص المحدد ✓');
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          } else {
            document.execCommand('delete');
          }
          break;
        }
        case 'select_ArrowRight':
        case 'select_ArrowLeft':
        case 'select_ArrowUp':
        case 'select_ArrowDown': {
          const sel = window.getSelection() as (Selection & { modify?: (a: string, b: string, c: string) => void }) | null;
          if (sel && typeof sel.modify === 'function') {
            if (action === 'select_ArrowRight') sel.modify('extend', 'right', 'character');
            if (action === 'select_ArrowLeft') sel.modify('extend', 'left', 'character');
            if (action === 'select_ArrowUp') sel.modify('extend', 'backward', 'line');
            if (action === 'select_ArrowDown') sel.modify('extend', 'forward', 'line');
          }
          break;
        }
        case 'alignCenter':
          handleExecCommand('justifyCenter');
          break;
        case 'alignRight':
          handleExecCommand('justifyRight');
          break;
        case 'alignLeft':
          handleExecCommand('justifyLeft');
          break;
        case 'alignJustify':
          handleExecCommand('justifyFull');
          break;
        case 'pageBreak': {
          const pageBreakHtml = createPageBreakHtml();
          handleExecCommand('insertHTML', pageBreakHtml);
          setLastSavedText('تم إدراج فاصل صفحات 📄');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 1500);
          break;
        }
        case 'link': {
          handleInsertLink();
          break;
        }
        case 'zoomIn':
          handleUpdateWordState({ zoom: Math.min(200, (wordState.zoom || 100) + 10) });
          break;
        case 'zoomOut':
          handleUpdateWordState({ zoom: Math.max(40, (wordState.zoom || 100) - 10) });
          break;
        case 'zoomReset':
          handleUpdateWordState({ zoom: 100 });
          break;
        case 'lineSpacing_1':
          handleUpdateWordState({ lineSpacing: 1.0 });
          setLastSavedText('تم ضبط تباعد الأسطر: مفرد (1.0) ✓');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 1800);
          break;
        case 'lineSpacing_2':
          handleUpdateWordState({ lineSpacing: 2.0 });
          setLastSavedText('تم ضبط تباعد الأسطر: مزدوج (2.0) ✓');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 1800);
          break;
        case 'replace': {
          const replaceBtn = document.querySelector('[title*="استبدال"]') as HTMLElement | null;
          if (replaceBtn) {
            replaceBtn.click();
          } else {
            const findBtn = document.querySelector('[title*="بحث"]') as HTMLElement | null;
            if (findBtn) findBtn.click();
          }
          break;
        }
        case 'toggleDirection': {
          const { hostEl, activeParagraph } = resolveAndRestoreWordRange(true);
          if (hostEl && activeParagraph) {
            setWordHistory((prev) => [...prev.slice(-35), wordStateRef.current]);
            setWordRedoStack([]);
            const curDir = (activeParagraph.getAttribute('dir') || activeParagraph.style.direction || 'rtl').toLowerCase();
            const nextDir = curDir === 'ltr' ? 'rtl' : 'ltr';
            activeParagraph.setAttribute('dir', nextDir);
            activeParagraph.style.direction = nextDir;
            activeParagraph.style.textAlign = nextDir === 'rtl' ? 'right' : 'left';
            const nextFullHtml = collectLinkedBodyHtml();
            setWordState((prev) => ({ ...prev, contentHtml: nextFullHtml }));
            hostEl.dispatchEvent(
              new CustomEvent('word-editor-virtual-action', {
                detail: { action: 'sync', forceRepaginate: true },
                cancelable: true,
              })
            );
            setLastSavedText(nextDir === 'rtl' ? 'تم تبديل اتجاه الفقرة إلى RTL ✓' : 'تم تبديل اتجاه الفقرة إلى LTR ✓');
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 1800);
          }
          break;
        }
        case 'quickMenu': {
          setWordActiveTab('home');
          setLastSavedText('القائمة السريعة نشطة (Alt + Q)');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 1600);
          break;
        }
        case 'nextBlock':
        case 'prevBlock': {
          const { hostEl, activeParagraph } = resolveAndRestoreWordRange(false);
          if (hostEl) {
            const blocks = Array.from(
              hostEl.querySelectorAll('p, h1, h2, h3, h4, li, blockquote, tr')
            ) as HTMLElement[];
            if (blocks.length > 0) {
              const curIdx = activeParagraph ? blocks.indexOf(activeParagraph) : 0;
              const targetIdx =
                action === 'nextBlock'
                  ? Math.min(blocks.length - 1, Math.max(0, curIdx + 1))
                  : Math.max(0, curIdx - 1);
              const target = blocks[targetIdx];
              if (target) {
                target.scrollIntoView({ behavior: 'smooth', block: 'center' });
                const r = document.createRange();
                r.selectNodeContents(target);
                r.collapse(true);
                const sel = window.getSelection();
                if (sel) {
                  sel.removeAllRanges();
                  sel.addRange(r);
                }
              }
            }
          }
          break;
        }
        case 'openShortcutsModal':
          setIsShortcutsModalOpen(true);
          break;
      }
    } else if (mode === 'excel') {
      const currentData = currentSheet.data[selectedCell] || { value: '' };
      switch (action) {
        case 'delete':
        case 'clearCell': {
          if (isCellEditing) {
            setInlineCellValue('');
          }
          if (selectedRange) {
            const s = parseCellAddress(selectedRange.start);
            const e = parseCellAddress(selectedRange.end);
            if (s && e) {
              const minCol = Math.min(s.colIndex, e.colIndex);
              const maxCol = Math.max(s.colIndex, e.colIndex);
              const minRow = Math.min(s.row, e.row);
              const maxRow = Math.max(s.row, e.row);
              const updates: Record<string, Partial<CellData>> = {};
              for (let r = minRow; r <= maxRow; r++) {
                for (let c = minCol; c <= maxCol; c++) {
                  updates[`${colIndexToLetter(c)}${r}`] = { value: '', formula: undefined };
                }
              }
              handleUpdateCellsBatch(updates);
            }
            setLastSavedText('تم تفريغ محتوى الخلايا المحددة ✓');
          } else if (selectedCell) {
            handleUpdateSelectedCell({ value: '', formula: undefined });
            setInlineCellValue('');
            setFormulaInput('');
            setLastSavedText(`تم تفريغ محتوى الخلية (${selectedCell}) ✓`);
          }
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          break;
        }
        case 'excelTabNext': {
          if (isCellEditing) handleCommitInlineEdit();
          const parsed = parseCellAddress(selectedCell);
          if (parsed && parsed.colIndex + 1 < currentSheet.colCount) {
            setSelectedCell(`${colIndexToLetter(parsed.colIndex + 1)}${parsed.row}`);
            setSelectedRange(null);
          }
          break;
        }
        case 'excelTabPrev': {
          if (isCellEditing) handleCommitInlineEdit();
          const parsed = parseCellAddress(selectedCell);
          if (parsed && parsed.colIndex > 0) {
            setSelectedCell(`${colIndexToLetter(parsed.colIndex - 1)}${parsed.row}`);
            setSelectedRange(null);
          }
          break;
        }
        case 'excelRowNext':
        case 'excelEnter': {
          if (isCellEditing) handleCommitInlineEdit();
          const parsed = parseCellAddress(selectedCell);
          if (parsed && parsed.row < currentSheet.rowCount) {
            setSelectedCell(`${parsed.col}${parsed.row + 1}`);
            setSelectedRange(null);
          }
          break;
        }
        case 'excelRowPrev': {
          if (isCellEditing) handleCommitInlineEdit();
          const parsed = parseCellAddress(selectedCell);
          if (parsed && parsed.row > 1) {
            setSelectedCell(`${parsed.col}${parsed.row - 1}`);
            setSelectedRange(null);
          }
          break;
        }
        case 'bold':
          handleUpdateSelectedCell({ bold: !currentData.bold });
          break;
        case 'italic':
          handleUpdateSelectedCell({ italic: !currentData.italic });
          break;
        case 'underline':
          handleUpdateSelectedCell({ underline: !currentData.underline });
          break;
        case 'undo':
          handleUndo();
          break;
        case 'redo':
          handleRedo();
          break;
        case 'save':
          handleQuickSave();
          break;
        case 'print':
          handleOpenPrintPreview();
          break;
        case 'selectAll':
          setSelectedRange({
            start: 'A1',
            end: `${colIndexToLetter(currentSheet.colCount - 1)}${currentSheet.rowCount}`,
          });
          setLastSavedText('تم تحديد كافة خلايا الورقة ✓');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          break;
        case 'copy': {
          const val = currentData.formula || String(currentData.value || '');
          try {
            localStorage.setItem('excel_internal_clipboard', val);
            addClipboardHistoryItem(val, 'excel');
          } catch {}
          navigator.clipboard?.writeText(val).catch(() => {});
          setLastSavedText(`تم نسخ الخلية (${selectedCell}) ✓`);
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          break;
        }
        case 'cut': {
          const val = currentData.formula || String(currentData.value || '');
          try {
            localStorage.setItem('excel_internal_clipboard', val);
            addClipboardHistoryItem(val, 'excel');
          } catch {}
          navigator.clipboard?.writeText(val).catch(() => {});
          handleUpdateSelectedCell({ value: '', formula: undefined });
          setLastSavedText(`تم قص الخلية (${selectedCell}) ✓`);
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          break;
        }
        case 'paste': {
          let rawText = '';
          try {
            rawText = (await navigator.clipboard?.readText()) || '';
          } catch {}
          if (!rawText) {
            try {
              rawText = localStorage.getItem('excel_internal_clipboard') || '';
            } catch {}
          }
          if (rawText) {
            const trimmed = rawText.trim();
            if (trimmed.startsWith('=')) {
              handleUpdateSelectedCell({ value: '', formula: trimmed });
            } else {
              handleUpdateSelectedCell({ value: rawText, formula: undefined });
            }
            setLastSavedText(`تم اللصق في الخلية (${selectedCell}) ✓`);
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          }
          break;
        }
        case 'find': {
          const q = prompt('البحث داخل جدول البيانات:');
          if (q) {
            const found = Object.entries(currentSheet.data).find(([_, c]) => {
              const cell = c as CellData;
              return (
                String(cell?.value || '').toLowerCase().includes(q.toLowerCase()) ||
                String(cell?.formula || '').toLowerCase().includes(q.toLowerCase())
              );
            });
            if (found) {
              setSelectedCell(found[0]);
              setLastSavedText(`تم العثور على الخلية: ${found[0]} ✓`);
              setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
            } else {
              alert('لم يتم العثور على أي تطابق في خلايا هذا الجدول.');
            }
          }
          break;
        }
        case 'excelNewLineInCell':
          if (isCellEditing) {
            setInlineCellValue((prev) => `${prev}\n`);
          } else {
            handleUpdateSelectedCell({
              value: `${currentData.value ?? ''}\n`,
              wrapText: true,
            });
          }
          break;
        case 'excelAutoSum':
          handleExcelAutoSum('SUM');
          break;
        case 'excelFormatCells':
          setExcelActiveTab('home');
          activateRibbons();
          setLastSavedText('تم فتح أدوات تنسيق الخلايا والأرقام ✓');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 1800);
          break;
        case 'excelTab_home':
        case 'excelTab_insert':
        case 'excelTab_formulas':
        case 'excelTab_data':
        case 'excelTab_view':
        case 'excelTab_layout':
        case 'excelTab_file': {
          const tab = action.replace('excelTab_', '') as ExcelRibbonTab;
          setExcelActiveTab(tab);
          activateRibbons();
          break;
        }
        case 'select_ArrowRight':
        case 'select_ArrowLeft':
        case 'select_ArrowUp':
        case 'select_ArrowDown': {
          const anchor = selectedRange?.start || selectedCell;
          const edge = parseCellAddress(selectedRange?.end || selectedCell);
          if (edge) {
            let nextCol = edge.colIndex;
            let nextRow = edge.row;
            if (action === 'select_ArrowUp' && edge.row > 1) nextRow -= 1;
            if (action === 'select_ArrowDown' && edge.row < currentSheet.rowCount) nextRow += 1;
            if (action === 'select_ArrowLeft' && edge.colIndex + 1 < currentSheet.colCount) nextCol += 1;
            if (action === 'select_ArrowRight' && edge.colIndex > 0) nextCol -= 1;
            setSelectedRange({ start: anchor, end: `${colIndexToLetter(nextCol)}${nextRow}` });
          }
          break;
        }
        case 'openShortcutsModal':
          setIsShortcutsModalOpen(true);
          break;
        case 'excelEditCell':
          setIsCellEditing(true);
          break;
        case 'zoomIn':
          commitExcelUpdate((prev) => ({ ...prev, zoom: Math.min(200, (prev.zoom ?? 100) + 10) }), { recordHistory: false });
          break;
        case 'zoomOut':
          commitExcelUpdate((prev) => ({ ...prev, zoom: Math.max(40, (prev.zoom ?? 100) - 10) }), { recordHistory: false });
          break;
        case 'zoomReset':
          commitExcelUpdate((prev) => ({ ...prev, zoom: 100 }), { recordHistory: false });
          break;
      }
    }
  };

  // Update any cell directly
  const handleUpdateCell = (cellAddr: string, partial: Partial<CellData>) => {
    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((sheet) => {
        if (sheet.id !== sheetId) return sheet;
        const currentCell = sheet.data[cellAddr] || { value: '' };
        return {
          ...sheet,
          data: {
            ...sheet.data,
            [cellAddr]: {
              ...currentCell,
              ...partial,
            },
          },
        };
      });
      return { ...prev, sheets: updatedSheets };
    });
  };

  // Atomic batch update for multi-cell operations (fill-handle, range delete, multi-cell paste)
  const handleUpdateCellsBatch = (updates: Record<string, Partial<CellData>>) => {
    const entries = Object.entries(updates);
    if (entries.length === 0) return;
    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((sheet) => {
        if (sheet.id !== sheetId) return sheet;
        const newData = { ...sheet.data };
        entries.forEach(([addr, partial]) => {
          const currentCell = newData[addr] || { value: '' };
          newData[addr] = {
            ...currentCell,
            ...partial,
          };
        });
        return {
          ...sheet,
          data: newData,
        };
      });
      return { ...prev, sheets: updatedSheets };
    });
  };

  // Commit Formula Input from formula bar
  const handleFormulaInputSubmit = () => {
    const currentCell = currentSheet?.data[selectedCell];
    const prevRaw = currentCell?.formula || currentCell?.value || '';
    if (formulaInput === prevRaw) return;
    const isFormula = formulaInput.trim().startsWith('=');
    handleUpdateSelectedCell({
      value: isFormula ? '' : formulaInput,
      formula: isFormula ? formulaInput : undefined,
    });
  };

  // Commit Inline Editing from cell
  const handleCommitInlineEdit = () => {
    setIsCellEditing(false);
    const currentCell = currentSheet?.data[selectedCell];
    const prevRaw = currentCell?.formula || currentCell?.value || '';
    if (inlineCellValue === prevRaw) {
      setFormulaInput(prevRaw);
      return;
    }
    const isFormula = inlineCellValue.trim().startsWith('=');
    const hasNewLine = inlineCellValue.includes('\n');
    handleUpdateSelectedCell({
      value: isFormula ? '' : inlineCellValue,
      formula: isFormula ? inlineCellValue : undefined,
      ...(hasNewLine ? { wrapText: true } : {}),
    });
    setFormulaInput(inlineCellValue);
  };

  // Insert Formula helper (supports full formulas or function names)
  const handleInsertFormula = (formulaArg: string) => {
    let formulaStr = formulaArg;
    if (!formulaArg.includes('(')) {
      const parsed = parseCellAddress(selectedCell);
      const col = parsed ? parsed.col : 'D';
      formulaStr = `=${formulaArg}(${col}2:${col}6)`;
    } else if (!formulaArg.startsWith('=')) {
      formulaStr = `=${formulaArg}`;
    }
    setFormulaInput(formulaStr);
    handleUpdateSelectedCell({
      formula: formulaStr,
      value: '',
    });
  };

  // Copy Format (نسخ التنسيق) for Excel cells
  const handleCopyExcelFormat = useCallback((sourceAddrOverride?: string) => {
    const addr = sourceAddrOverride || selectedCell || selectedRange?.start || 'A1';
    const cell = currentSheet?.data?.[addr];
    const fmt = extractCellFormat(cell);
    setCopiedExcelFormat(fmt);
    showToast(`تم نسخ تنسيق الخلية (${addr}) بنجاح ✓`, 'local');
  }, [currentSheet, selectedCell, selectedRange, showToast]);

  // Paste Format (لصق التنسيق) for single cell or multi-cell range without overwriting values
  const handlePasteExcelFormat = useCallback((targetAddrOverride?: string) => {
    if (!copiedExcelFormat) {
      showToast('قم بنسخ تنسيق خلية أولاً لاستخدام لصق التنسيق', 'local');
      return;
    }

    const targetAddrs: string[] = [];
    if (selectedRange && selectedRange.start && selectedRange.end) {
      const s = parseCellAddress(selectedRange.start);
      const e = parseCellAddress(selectedRange.end);
      const overrideParsed = targetAddrOverride ? parseCellAddress(targetAddrOverride) : null;
      if (s && e) {
        const minCol = Math.min(s.colIndex, e.colIndex);
        const maxCol = Math.max(s.colIndex, e.colIndex);
        const minRow = Math.min(s.row, e.row);
        const maxRow = Math.max(s.row, e.row);
        const isMulti = maxCol > minCol || maxRow > minRow;
        const overrideInsideRange =
          !overrideParsed ||
          (overrideParsed.colIndex >= minCol &&
            overrideParsed.colIndex <= maxCol &&
            overrideParsed.row >= minRow &&
            overrideParsed.row <= maxRow);

        if (isMulti && overrideInsideRange) {
          for (let r = minRow; r <= maxRow; r++) {
            for (let c = minCol; c <= maxCol; c++) {
              targetAddrs.push(`${colIndexToLetter(c)}${r}`);
            }
          }
        }
      }
    }

    if (targetAddrs.length === 0) {
      const single = targetAddrOverride || selectedCell || selectedRange?.start;
      if (single) targetAddrs.push(single);
    }
    if (targetAddrs.length === 0) return;

    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((sheet) => {
        if (sheet.id !== sheetId) return sheet;
        const newData = { ...sheet.data };
        targetAddrs.forEach((addr) => {
          const currentCell = newData[addr] || { value: '' };
          newData[addr] = {
            ...currentCell,
            ...copiedExcelFormat,
          };
        });
        return { ...sheet, data: newData };
      });
      return { ...prev, sheets: updatedSheets };
    });

    if (targetAddrOverride && targetAddrs.length === 1) {
      setSelectedCell(targetAddrOverride);
    }
    showToast(
      targetAddrs.length > 1
        ? `تم لصق التنسيق على (${targetAddrs.length}) خلايا بنجاح ✓`
        : `تم لصق التنسيق على الخلية (${targetAddrs[0]}) بنجاح ✓`,
      'local'
    );
  }, [copiedExcelFormat, selectedRange, selectedCell, commitExcelUpdate, showToast]);

  // Dynamic AutoSum from selected range or adjacent cells (ميزة الجمع التلقائي)
  const handleExcelAutoSum = useCallback((funcName: AutoSumFunc = 'SUM') => {
    if (!currentSheet) return;
    const res = computeAutoSumTarget(currentSheet, selectedCell, selectedRange, funcName);
    const entries = Object.entries(res.updates);
    if (entries.length === 0) return;

    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((sheet) => {
        if (sheet.id !== sheetId) return sheet;
        const newData = { ...sheet.data };
        entries.forEach(([addr, partial]) => {
          const currentCell = newData[addr] || { value: '' };
          newData[addr] = {
            ...currentCell,
            ...partial,
          };
        });
        return {
          ...sheet,
          rowCount: Math.max(sheet.rowCount, res.requiredRowCount),
          colCount: Math.max(sheet.colCount, res.requiredColCount),
          data: newData,
        };
      });
      return { ...prev, sheets: updatedSheets };
    });

    setSelectedCell(res.targetCell);
    setSelectedRange(null);
    setFormulaInput(res.formula);
    showToast(`تم تطبيق ${res.formula} في الخلية (${res.targetCell}) ✓`, 'local');
  }, [currentSheet, selectedCell, selectedRange, commitExcelUpdate, showToast]);

  // Freeze Panes
  const handleFreezePanes = (type: 'row' | 'col' | 'none') => {
    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      return {
        ...prev,
        sheets: prev.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          return {
            ...s,
            freezeRow: type === 'row' ? 1 : undefined,
            freezeCol: type === 'col' ? 1 : undefined,
          };
        }),
      };
    });
  };

  // Insert Row in Excel
  const handleInsertRow = () => {
    const parsed = parseCellAddress(selectedCell);
    const rowNum = parsed ? parsed.row : 1;

    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((s) => {
        if (s.id !== sheetId) return s;
        const newData: Record<string, CellData> = {};
        Object.entries(s.data).forEach(([addr, cell]) => {
          const p = parseCellAddress(addr);
          if (!p) return;
          if (p.row >= rowNum) {
            newData[`${p.col}${p.row + 1}`] = cell;
          } else {
            newData[addr] = cell;
          }
        });
        return {
          ...s,
          rowCount: s.rowCount + 1,
          data: newData,
        };
      });
      return { ...prev, sheets: updatedSheets };
    });
  };

  // Delete Row in Excel
  const handleDeleteRow = () => {
    const parsed = parseCellAddress(selectedCell);
    if (!parsed) return;
    const rowNum = parsed.row;

    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((s) => {
        if (s.id !== sheetId) return s;
        const newData: Record<string, CellData> = {};
        Object.entries(s.data).forEach(([addr, cell]) => {
          const p = parseCellAddress(addr);
          if (!p) return;
          if (p.row === rowNum) return; // drop deleted row
          if (p.row > rowNum) {
            newData[`${p.col}${p.row - 1}`] = cell;
          } else {
            newData[addr] = cell;
          }
        });
        return {
          ...s,
          rowCount: Math.max(s.rowCount - 1, 10),
          data: newData,
        };
      });
      return { ...prev, sheets: updatedSheets };
    });
  };

  // Insert Column in Excel
  const handleInsertCol = () => {
    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((s) => {
        if (s.id !== sheetId) return s;
        return {
          ...s,
          colCount: s.colCount + 1,
        };
      });
      return { ...prev, sheets: updatedSheets };
    });
  };

  // Delete Column in Excel
  const handleDeleteCol = () => {
    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((s) => {
        if (s.id !== sheetId) return s;
        return {
          ...s,
          colCount: Math.max(s.colCount - 1, 5),
        };
      });
      return { ...prev, sheets: updatedSheets };
    });
  };

  // Update Column Width in Excel Sheet (debounced for smooth drag undo)
  const handleUpdateColWidth = (col: string, width: number) => {
    const clampedWidth = Math.max(width, 35);
    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const targetSheet = prev.sheets.find((s) => s.id === sheetId);
      if (targetSheet?.colWidths?.[col] === clampedWidth) return prev;
      return {
        ...prev,
        sheets: prev.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          return {
            ...s,
            colWidths: {
              ...(s.colWidths || {}),
              [col]: clampedWidth,
            },
          };
        }),
      };
    }, { debounceMs: 300 });
  };

  // Update Row Height in Excel Sheet (debounced for smooth drag undo)
  const handleUpdateRowHeight = (row: number, height: number) => {
    const clampedHeight = Math.max(height, 20);
    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const targetSheet = prev.sheets.find((s) => s.id === sheetId);
      if (targetSheet?.rowHeights?.[row] === clampedHeight) return prev;
      return {
        ...prev,
        sheets: prev.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          return {
            ...s,
            rowHeights: {
              ...(s.rowHeights || {}),
              [row]: clampedHeight,
            },
          };
        }),
      };
    }, { debounceMs: 300 });
  };

  // Add new sheet tab
  const handleAddSheet = () => {
    const newId = `sheet_${Date.now()}`;
    commitExcelUpdate((prev) => {
      const newName = `ورقة ${prev.sheets.length + 1}`;
      return {
        ...prev,
        activeSheetId: newId,
        sheets: [
          ...prev.sheets,
          {
            id: newId,
            name: newName,
            rowCount: 40,
            colCount: 15,
            data: {},
          },
        ],
      };
    });
  };

  // Rename sheet tab
  const handleRenameSheet = (id: string, newName: string) => {
    commitExcelUpdate((prev) => {
      const existing = prev.sheets.find((s) => s.id === id);
      if (!existing || existing.name === newName) return prev;
      return {
        ...prev,
        sheets: prev.sheets.map((s) => (s.id === id ? { ...s, name: newName } : s)),
      };
    });
  };

  // Sort rows based on column and direction
  const handleSortColumn = (col: string, direction: 'asc' | 'desc') => {
    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((sheet) => {
        if (sheet.id !== sheetId) return sheet;

        const rowIndices: number[] = [];
        for (let r = 2; r <= sheet.rowCount; r++) {
          const aVal = sheet.data[`A${r}`]?.value || '';
          if (aVal.includes('∑') || sheet.data[`B${r}`]?.value?.includes('الإجمالي')) {
            continue;
          }
          let hasContent = false;
          for (let c = 0; c < sheet.colCount; c++) {
            const letter = colIndexToLetter(c);
            if (sheet.data[`${letter}${r}`]?.value || sheet.data[`${letter}${r}`]?.formula) {
              hasContent = true;
              break;
            }
          }
          if (hasContent) {
            rowIndices.push(r);
          }
        }

        rowIndices.sort((rA, rB) => {
          const cellA = sheet.data[`${col}${rA}`]?.value || '';
          const cellB = sheet.data[`${col}${rB}`]?.value || '';
          const numA = parseFloat(cellA.replace(/[^\d.-]/g, ''));
          const numB = parseFloat(cellB.replace(/[^\d.-]/g, ''));

          if (!isNaN(numA) && !isNaN(numB)) {
            return direction === 'asc' ? numA - numB : numB - numA;
          }
          return direction === 'asc' 
            ? cellA.localeCompare(cellB, 'ar') 
            : cellB.localeCompare(cellA, 'ar');
        });

        const rowsDataSnapshot = rowIndices.map((origR) => {
          const rowData: Record<string, CellData> = {};
          for (let c = 0; c < sheet.colCount; c++) {
            const letter = colIndexToLetter(c);
            const key = `${letter}${origR}`;
            if (sheet.data[key]) {
              rowData[letter] = { ...sheet.data[key] };
            }
          }
          return rowData;
        });

        const newData = { ...sheet.data };
        rowIndices.forEach((_, idx) => {
          const targetRow = idx + 2;
          const sourceData = rowsDataSnapshot[idx];

          for (let c = 0; c < sheet.colCount; c++) {
            const letter = colIndexToLetter(c);
            delete newData[`${letter}${targetRow}`];
          }

          for (const [letter, cellVal] of Object.entries(sourceData)) {
            newData[`${letter}${targetRow}`] = {
              ...cellVal,
              value: letter === 'A' ? `${idx + 1}` : cellVal.value,
            };
          }
        });

        return { ...sheet, data: newData };
      });

      return { ...prev, sheets: updatedSheets };
    });
  };

  // Apply visual theme to Excel table
  const handleApplyTableStyle = (styleType: string) => {
    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((sheet) => {
        if (sheet.id !== sheetId) return sheet;

        const isNavy = styleType === 'navy';
        const headerBg = isNavy ? '#1e3a8a' : '#15803d';
        const stripeBg = isNavy ? '#f0f9ff' : '#f8fafc';
        const borderColor = isNavy ? '#93c5fd' : '#cbd5e1';

        const newData = { ...sheet.data };
        for (let r = 1; r <= 15; r++) {
          for (let c = 0; c < Math.min(sheet.colCount, 8); c++) {
            const letter = colIndexToLetter(c);
            const addr = `${letter}${r}`;
            const cell = newData[addr] || { value: '' };

            if (r === 1) {
              newData[addr] = {
                ...cell,
                bg: headerBg,
                color: '#ffffff',
                bold: true,
                align: 'center',
                borderStyle: 'all',
                borderColor,
              };
            } else if (cell.value && (cell.value.includes('∑') || cell.value.includes('الإجمالي'))) {
              newData[addr] = {
                ...cell,
                bold: true,
                borderStyle: 'double_bottom',
                borderColor: isNavy ? '#1e3a8a' : '#0369a1',
              };
            } else if (r % 2 === 1) {
              newData[addr] = {
                ...cell,
                bg: stripeBg,
                borderStyle: 'all',
                borderColor,
              };
            } else {
              newData[addr] = {
                ...cell,
                borderStyle: 'all',
                borderColor,
              };
            }
          }
        }

        return { ...sheet, data: newData };
      });
      return { ...prev, sheets: updatedSheets };
    });
  };

  // Merge cells in selected range
  const handleMergeCells = (range?: { start: string; end: string }) => {
    const targetRange = range || selectedRange;
    if (!targetRange) return;
    const s = parseCellAddress(targetRange.start);
    const e = parseCellAddress(targetRange.end);
    if (!s || !e) return;

    const minCol = Math.min(s.colIndex, e.colIndex);
    const maxCol = Math.max(s.colIndex, e.colIndex);
    const minRow = Math.min(s.row, e.row);
    const maxRow = Math.max(s.row, e.row);

    if (minCol === maxCol && minRow === maxRow) {
      return; // Single cell, nothing to merge
    }

    const startAddr = `${colIndexToLetter(minCol)}${minRow}`;
    const endAddr = `${colIndexToLetter(maxCol)}${maxRow}`;

    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((sheet) => {
        if (sheet.id !== sheetId) return sheet;

        // Remove any existing merges that overlap with this range
        const filteredMerges = (sheet.merges || []).filter((m) => {
          const ms = parseCellAddress(m.start);
          const me = parseCellAddress(m.end);
          if (!ms || !me) return false;
          const mMinCol = Math.min(ms.colIndex, me.colIndex);
          const mMaxCol = Math.max(ms.colIndex, me.colIndex);
          const mMinRow = Math.min(ms.row, me.row);
          const mMaxRow = Math.max(ms.row, me.row);

          const overlap = !(
            maxCol < mMinCol ||
            minCol > mMaxCol ||
            maxRow < mMinRow ||
            minRow > mMaxRow
          );
          return !overlap;
        });

        // Center align the top-left master cell
        const firstCell = sheet.data[startAddr] || { value: '' };
        const updatedData = { ...sheet.data };
        updatedData[startAddr] = {
          ...firstCell,
          align: 'center',
          valign: 'middle',
        };

        return {
          ...sheet,
          data: updatedData,
          merges: [...filteredMerges, { start: startAddr, end: endAddr }],
        };
      });

      return { ...prev, sheets: updatedSheets };
    });
  };

  // Unmerge cells in current selection or active cell
  const handleUnmergeCells = () => {
    const activeAddr = selectedCell;

    commitExcelUpdate((prev) => {
      const sheetId = prev.activeSheetId;
      const updatedSheets = prev.sheets.map((sheet) => {
        if (sheet.id !== sheetId) return sheet;

        const prevLen = (sheet.merges || []).length;
        const filteredMerges = (sheet.merges || []).filter((m) => {
          const s = parseCellAddress(m.start);
          const e = parseCellAddress(m.end);
          if (!s || !e) return true;
          const minCol = Math.min(s.colIndex, e.colIndex);
          const maxCol = Math.max(s.colIndex, e.colIndex);
          const minRow = Math.min(s.row, e.row);
          const maxRow = Math.max(s.row, e.row);

          const cur = parseCellAddress(activeAddr);
          if (!cur) return true;

          const isInside =
            cur.colIndex >= minCol &&
            cur.colIndex <= maxCol &&
            cur.row >= minRow &&
            cur.row <= maxRow;

          return !isInside;
        });

        if (filteredMerges.length === prevLen) return sheet;

        return {
          ...sheet,
          merges: filteredMerges,
        };
      });

      return { ...prev, sheets: updatedSheets };
    });
  };

  // Check if current active cell is inside any merged cell block
  const isCurrentMerged = React.useMemo(() => {
    const cur = parseCellAddress(selectedCell);
    if (!cur || !currentSheet.merges) return false;
    return currentSheet.merges.some((m) => {
      const s = parseCellAddress(m.start);
      const e = parseCellAddress(m.end);
      if (!s || !e) return false;
      const minCol = Math.min(s.colIndex, e.colIndex);
      const maxCol = Math.max(s.colIndex, e.colIndex);
      const minRow = Math.min(s.row, e.row);
      const maxRow = Math.max(s.row, e.row);
      return (
        cur.colIndex >= minCol &&
        cur.colIndex <= maxCol &&
        cur.row >= minRow &&
        cur.row <= maxRow
      );
    });
  }, [selectedCell, currentSheet.merges]);

  // Insert table into Word document directly at exact cursor position with empty paragraphs before & after
  const handleInsertTable = (rows: number, cols: number, options?: TableInsertOptions) => {
    const padding = options?.padding ?? 8;
    const borderStyle = options?.borderStyle ?? 'solid';
    const borderColor = options?.borderColor ?? '#cbd5e1';
    const borderWidth = options?.borderWidth ?? 1;
    const hasHeaderRow = options?.hasHeaderRow ?? true;
    const zebraStripes = options?.zebraStripes ?? false;
    const headerBgColor = options?.headerBgColor ?? '#f1f5f9';

    const borderCss = borderStyle === 'none'
      ? 'border: none;'
      : `border: ${borderWidth}px ${borderStyle} ${borderColor};`;
    const colWidthPct = (100 / Math.max(1, cols)).toFixed(2);

    let tableHtml = `<table dir="rtl" data-autofit="window" style="width: 100%; max-width: 100%; table-layout: fixed; border-collapse: collapse; margin: 12px 0; ${borderCss}">`;

    if (hasHeaderRow) {
      const headerTextColor = headerBgColor === '#1e3a8a' ? '#ffffff' : '#0f172a';
      tableHtml += `<thead><tr style="background-color: ${headerBgColor}; break-inside: avoid; page-break-inside: avoid;">`;
      for (let c = 1; c <= cols; c++) {
        tableHtml += `<th style="width: ${colWidthPct}%; ${borderCss} padding: ${padding}px; font-weight: bold; text-align: right; vertical-align: middle; background-color: ${headerBgColor}; color: ${headerTextColor};">العمود ${c}</th>`;
      }
      tableHtml += '</tr></thead>';
    }

    tableHtml += '<tbody>';
    for (let r = 1; r <= rows; r++) {
      const isEven = r % 2 === 0;
      const rowBg = zebraStripes && isEven ? 'background-color: #f8fafc;' : '';
      tableHtml += `<tr style="${rowBg} break-inside: avoid; page-break-inside: avoid;">`;
      for (let c = 1; c <= cols; c++) {
        tableHtml += `<td style="width: ${colWidthPct}%; ${borderCss} padding: ${padding}px; text-align: right; vertical-align: middle;">بيان ${r}-${c}</td>`;
      }
      tableHtml += '</tr>';
    }
    tableHtml += '</tbody></table>';

    if (mode !== 'word') {
      handleExecCommand('insertHTML', `<p dir="rtl"><br></p>${tableHtml}<p dir="rtl"><br></p>`);
      setIsTableModalOpen(false);
      return;
    }

    const { hostEl, range } = resolveAndRestoreWordRange(true);
    if (!hostEl) {
      handleExecCommand('insertHTML', `<p dir="rtl"><br></p>${tableHtml}<p dir="rtl"><br></p>`);
      setIsTableModalOpen(false);
      return;
    }

    // Record clean Undo snapshot before inserting table
    const currentWord = wordStateRef.current;
    if (wordTypingHistoryTimerRef.current) {
      clearTimeout(wordTypingHistoryTimerRef.current);
      wordTypingHistoryTimerRef.current = null;
    }
    let baseHistory = wordHistoryRef.current;
    if (wordSnapshotPendingRef.current) {
      baseHistory = [...baseHistory.slice(-49), wordSnapshotPendingRef.current];
      wordSnapshotPendingRef.current = null;
      setHasPendingWordHistory(false);
    }
    const nextHist = [...baseHistory.slice(-49), currentWord];
    wordHistoryRef.current = nextHist;
    wordRedoStackRef.current = [];
    setWordHistory(nextHist);
    setWordRedoStack([]);

    const tempContainer = document.createElement('div');
    tempContainer.innerHTML = tableHtml;
    const tableEl = tempContainer.querySelector('table') as HTMLTableElement | null;

    const makeEmptyPara = () => {
      const p = document.createElement('p');
      p.setAttribute('dir', 'rtl');
      p.innerHTML = '<br>';
      return p;
    };

    const beforePara = makeEmptyPara();
    const afterPara = makeEmptyPara();
    const nodesToInsert: Node[] = tableEl ? [beforePara, tableEl, afterPara] : [beforePara, afterPara];

    const flowRoot = (hostEl.querySelector('.word-page-flow-root') as HTMLElement | null) || hostEl;
    let insertedAtCursor = false;

    if (range && hostEl.contains(range.startContainer)) {
      try {
        if (!range.collapsed) range.deleteContents();
        const startNode = range.startContainer;
        const startEl = startNode.nodeType === Node.TEXT_NODE ? startNode.parentElement : (startNode as HTMLElement | null);
        const enclosingBlock = startEl?.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, div.word-para') as HTMLElement | null;

        if (enclosingBlock && flowRoot.contains(enclosingBlock) && enclosingBlock !== flowRoot) {
          const parentContainer = enclosingBlock.parentElement || flowRoot;
          const isBlockEmpty = !enclosingBlock.textContent?.trim() && !enclosingBlock.querySelector('img, table');
          if (isBlockEmpty) {
            nodesToInsert.forEach((n) => parentContainer.insertBefore(n, enclosingBlock));
            enclosingBlock.remove();
          } else {
            const afterRange = document.createRange();
            afterRange.setStart(range.endContainer, range.endOffset);
            afterRange.setEndAfter(enclosingBlock.lastChild || enclosingBlock);
            const trailingFrag = afterRange.extractContents();
            const refSibling = enclosingBlock.nextSibling;
            nodesToInsert.forEach((n) => parentContainer.insertBefore(n, refSibling));
            if (trailingFrag.textContent?.trim() || trailingFrag.querySelector('img, table, span')) {
              const trailingBlock = enclosingBlock.cloneNode(false) as HTMLElement;
              trailingBlock.appendChild(trailingFrag);
              parentContainer.insertBefore(trailingBlock, refSibling);
            }
            if (!enclosingBlock.textContent?.trim() && !enclosingBlock.querySelector('img, table')) {
              enclosingBlock.innerHTML = '<br>';
            }
          }
          insertedAtCursor = true;
        } else {
          const frag = document.createDocumentFragment();
          nodesToInsert.forEach((n) => frag.appendChild(n));
          range.insertNode(frag);
          insertedAtCursor = true;
        }
      } catch (err) {
        console.warn('Exact cursor table insertion fallback:', err);
      }
    }

    if (!insertedAtCursor) {
      nodesToInsert.forEach((n) => flowRoot.appendChild(n));
    }

    // Place caret inside the first cell of the newly inserted table so Table Tools activate cleanly
    try {
      const firstCell = tableEl?.querySelector('th, td') as HTMLTableCellElement | null;
      const sel = window.getSelection();
      if (sel && firstCell && document.contains(firstCell)) {
        const r = document.createRange();
        r.selectNodeContents(firstCell);
        r.collapse(true);
        sel.removeAllRanges();
        sel.addRange(r);
      }
    } catch {}

    const fullBodyHtml = collectLinkedBodyHtml();
    setWordState((prev) => {
      const updated = {
        ...prev,
        contentHtml: fullBodyHtml || prev.contentHtml,
      };
      wordStateRef.current = updated;
      return updated;
    });

    setIsTableActive(true);
    setWordActiveTab('table');
    setIsTableModalOpen(false);
  };

  // Insert image into Word document
  const handleInsertImage = () => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'image/*';
    input.style.display = 'none';
    document.body.appendChild(input);

    const cleanup = () => {
      try {
        if (input.parentNode) input.parentNode.removeChild(input);
      } catch {}
    };

    input.onchange = (e: any) => {
      const file = e.target?.files?.[0];
      if (file) {
        const reader = new FileReader();
        reader.onload = (event) => {
          const imgUrl = event.target?.result as string;
          const imgHtml = `<p><br></p><div class="word-image-wrapper" data-word-image-wrapper="true" data-wrap-mode="inline" contenteditable="false" style="text-align: center; position: relative; margin: 10px 0;"><img src="${imgUrl}" data-word-image="true" data-wrap-mode="inline" alt="صورة مدرجة" style="max-width: 100%; height: auto; border-radius: 6px; box-shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1);" /></div><p><br></p>`;
          handleInsertWordImageHtml(imgHtml);
          cleanup();
        };
        reader.onerror = () => cleanup();
        reader.readAsDataURL(file);
      } else {
        cleanup();
      }
    };
    input.addEventListener('cancel', cleanup, { once: true });
    input.click();
  };

  // Insert Shape or Box
  const handleInsertShape = (shapeType: string) => {
    const uid = createShapeUid();
    let shapeHtml = '';
    if (shapeType === 'alert') {
      shapeHtml = `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="alert-box" data-shape-id="alert-box" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#fffbeb" data-shape-stroke="#f59e0b" contenteditable="false" dir="rtl" style="display:block;width:360px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;min-height:68px;background-color:#fffbeb;border:1px solid #fde68a;border-right:4px solid #f59e0b;border-radius:6px;padding:12px 16px;box-sizing:border-box;overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;color:#92400e;font-size:13pt;line-height:1.65;text-align:right;"><strong>تنبيه هام:</strong> يرجى الالتزام بالتعليمات التنظيمية واللوائح المعمول بها.</div>
  </div>
</div>`;
    } else if (shapeType === 'quote') {
      shapeHtml = `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="quote-box" data-shape-id="quote-box" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#f8fafc" data-shape-stroke="#2563eb" contenteditable="false" dir="rtl" style="display:block;width:360px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;min-height:68px;background-color:#f8fafc;border:1px solid #e2e8f0;border-right:4px solid #2563eb;border-radius:6px;padding:12px 18px;box-sizing:border-box;overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;color:#334155;font-size:13pt;line-height:1.65;font-style:italic;text-align:right;">"اقتباس نصي رسمي أو مرجع قانوني معتمد داخل المستند."</div>
  </div>
</div>`;
    } else if (shapeType === 'flowchart') {
      shapeHtml = `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="flowchart-box" data-shape-id="flowchart-box" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#eff6ff" data-shape-stroke="#3b82f6" contenteditable="false" dir="rtl" style="display:block;width:380px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;min-height:64px;background-color:#eff6ff;border:2px dashed #3b82f6;border-radius:8px;padding:14px 16px;box-sizing:border-box;overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;color:#1e40af;font-size:12.5pt;font-weight:bold;line-height:1.6;text-align:center;">مخطط انسيابي: بداية العمل ➔ المعالجة والتنفيذ ➔ الاعتماد النهائي</div>
  </div>
</div>`;
    } else {
      shapeHtml = `<div class="word-shape-wrapper" data-editor-shape="true" data-word-shape="true" data-shape-type="text-box" data-shape-id="text-box" data-shape-category="basic" data-shape-uid="${uid}" data-shape-rotate="0" data-wrap-mode="inline" data-shape-fill="#eff6ff" data-shape-stroke="#2563eb" contenteditable="false" dir="rtl" style="display:block;width:340px;max-width:100%;margin:10px auto;position:relative;box-sizing:border-box;break-inside:avoid;page-break-inside:avoid;transform-origin:center center;">
  <div class="word-shape-visual" style="width:100%;min-height:68px;background-color:#eff6ff;border:1px solid #bfdbfe;border-right:4px solid #2563eb;border-radius:6px;padding:12px 16px;box-sizing:border-box;overflow:hidden;">
    <div class="word-shape-text" contenteditable="true" dir="rtl" style="outline:none;width:100%;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;word-break:normal;direction:rtl;unicode-bidi:isolate;color:#1e3a8a;font-size:13pt;line-height:1.65;text-align:right;"><strong>مربع نص تنظيمي:</strong> محتوى تنظيمي مدرج داخل إطار رسمي.</div>
  </div>
</div>`;
    }
    handleInsertWordShapeHtml(shapeHtml);
  };

  // Insert Symbol
  const handleInsertSymbol = (symbol: string) => {
    handleExecCommand('insertHTML', `<span style="font-size: 1.1em; font-weight: bold; padding: 0 2px;">${symbol}</span>`);
  };

  // Helper to generate a clean manual page break element
  const createPageBreakHtml = () => {
    return `<div class="word-page-break page-break w-full select-none" contenteditable="false" data-manual="true" data-page-break="manual" role="separator" aria-label="فاصل صفحات" style="display: block; break-after: page; page-break-after: always; clear: both; height: 0px; min-height: 0px; max-height: 0px; margin: 0px; padding: 0px; border: none; user-select: none; pointer-events: none; overflow: hidden;"></div>`;
  };

  // Add New Page with Smart Page Break & Instant Realtime Pagination State
  const handleAddNewPage = (position: 'end' | 'cursor' = 'end') => {
    if (mode === 'word') {
      const pageBreakHtml = createPageBreakHtml();
      let computedNewHtml = '';

      if (position === 'cursor') {
        const selection = window.getSelection();
        let insertedAtCursor = false;

        if (selection && selection.rangeCount > 0) {
          const range = selection.getRangeAt(0);
          const anchorEl =
            range.commonAncestorContainer.nodeType === Node.ELEMENT_NODE
              ? (range.commonAncestorContainer as HTMLElement)
              : range.commonAncestorContainer.parentElement;
          const activeEditor =
            anchorEl?.closest('[data-word-target="body"]') ||
            document.getElementById('word-body-editable');

          if (activeEditor && activeEditor.contains(range.commonAncestorContainer)) {
            try {
              const fragment = range.createContextualFragment(`${pageBreakHtml}<p><br></p>`);
              range.deleteContents();
              range.insertNode(fragment);
              range.collapse(false);
              insertedAtCursor = true;
            } catch (e) {
              console.warn('Smart page break range insertion notice:', e);
            }
          }
        }

        if (!insertedAtCursor) {
          handleExecCommand('insertHTML', `${pageBreakHtml}<p><br></p>`);
        }
        computedNewHtml = collectLinkedBodyHtml() || wordStateRef.current.contentHtml;
        handleUpdateWordState({ contentHtml: computedNewHtml });
      } else {
        const baseContent = collectLinkedBodyHtml();
        computedNewHtml = baseContent
          ? `${baseContent}${pageBreakHtml}<p><br></p>`
          : `<p><br></p>${pageBreakHtml}<p><br></p>`;

        handleUpdateWordState({ contentHtml: computedNewHtml });
      }

      // Force immediate real-time page count calculation
      setTimeout(() => {
        const currentHtml = computedNewHtml || wordStateRef.current.contentHtml;
        const paperMetrics = calculateUnifiedPaperDimensionsAndScale(wordStateRef.current);
        const computedPages = calculateUnifiedDocumentPages(currentHtml, paperMetrics);
        const totalPages = Math.max(computedPages.length, 1);

        const pageCountStatus = document.getElementById('page-count-status');
        if (pageCountStatus) {
          pageCountStatus.innerText = `صفحة 1 من ${totalPages}`;
        }

        setLastSavedText(`تم إدراج فاصل صفحات ذكي وتحديث الترقيم تلقائياً (${totalPages} صفحات) 📄✨`);
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
      }, 50);
    }
  };

  // Delete Page within Document (حذف الصفحة الحالية التي يقع فيها المؤشر أو الصفحة المختارة بدقة وإعادة تنسيق وترقيم المستند)
  const handleDeleteCurrentPage = (targetPageIndex?: number) => {
    if (mode === 'word') {
      const bodyEls = Array.from(document.querySelectorAll<HTMLElement>('[data-word-target="body"]'));
      const metrics = calculateUnifiedPaperDimensionsAndScale(wordStateRef.current);
      const currentMeta = calculateUnifiedDocumentPagesWithMeta(wordStateRef.current.contentHtml, metrics);
      const mountedByIdx = new Map<number, string>();
      bodyEls.forEach((el, domIdx) => {
        const attr = el.getAttribute('data-page-index');
        const idx = attr !== null ? parseInt(attr, 10) : domIdx;
        if (!Number.isNaN(idx)) {
          mountedByIdx.set(idx, el.innerHTML || '<p><br></p>');
        }
      });
      const total = Math.max(currentMeta.pages.length, bodyEls.length);
      const chunks: string[] = [];
      for (let i = 0; i < total; i++) {
        chunks.push(mountedByIdx.get(i) ?? currentMeta.pages[i] ?? '<p><br></p>');
      }

      if (chunks.length <= 1) {
        setPendingConfirmDialog({
          title: 'إفراغ الصفحة الوحيدة',
          message: 'المستند يحتوي على صفحة واحدة فقط. هل تريد إفراغ محتوى الصفحة والبدء من جديد؟',
          confirmLabel: 'إفراغ الصفحة',
          onConfirm: () => {
            handleUpdateWordState({ contentHtml: '<p><br></p>' });
            setLastSavedText('تم إفراغ الصفحة الوحيدة بنجاح 📄');
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          },
        });
        return;
      }

      let indexToDelete = typeof targetPageIndex === 'number' ? targetPageIndex : -1;
      if (indexToDelete < 0) {
        const selection = window.getSelection();
        if (selection && selection.anchorNode) {
          const pageWrapper = (selection.anchorNode instanceof HTMLElement ? selection.anchorNode : selection.anchorNode.parentElement)?.closest('.page-sheet-wrapper');
          if (pageWrapper) {
            const allPages = Array.from(document.querySelectorAll('.page-sheet-wrapper'));
            indexToDelete = allPages.indexOf(pageWrapper);
          }
        }
        if (indexToDelete < 0) {
          const activeBody = document.activeElement?.closest('.page-sheet-wrapper');
          if (activeBody) {
            const allPages = Array.from(document.querySelectorAll('.page-sheet-wrapper'));
            indexToDelete = allPages.indexOf(activeBody);
          }
        }
      }

      if (indexToDelete < 0 || indexToDelete >= chunks.length) {
        indexToDelete = chunks.length - 1;
      }

      const pageNumberDisplay = indexToDelete + 1;
      const remainingChunks: string[] = [];
      const remainingManualBreaks: boolean[] = [];
      for (let i = 0; i < chunks.length; i++) {
        if (i === indexToDelete) continue;
        remainingChunks.push(chunks[i]);
        remainingManualBreaks.push(Boolean(currentMeta.manualBreakAfter[i]));
      }

      const newCombinedHtml =
        remainingChunks.length > 0
          ? collectLinkedBodyHtml(remainingChunks, remainingManualBreaks)
          : '<p><br></p>';

      handleUpdateWordState({ contentHtml: newCombinedHtml });
      setLastSavedText(`تم حذف الصفحة رقم (${pageNumberDisplay}) بنجاح وإعادة الترقيم 🗑️✨`);
      setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);

      setTimeout(() => {
        const allPages = document.querySelectorAll('.page-sheet-wrapper');
        const targetPage = allPages[Math.min(indexToDelete, allPages.length - 1)];
        if (targetPage) {
          targetPage.scrollIntoView({ behavior: 'smooth', block: 'center' });
          const editable = targetPage.querySelector('[data-word-target="body"]') as HTMLElement;
          if (editable) {
            editable.focus();
          }
        }
      }, 100);
    } else if (mode === 'excel') {
      handleDeleteCurrentSheet();
    }
  };

  const handleDeleteCurrentSheet = () => {
    if (excelState.sheets.length <= 1) {
      setPendingConfirmDialog({
        title: 'إفراغ ورقة العمل',
        message: 'المصنف يحتوي على ورقة واحدة فقط. هل تريد إفراغ محتوى ورقة العمل الحالية؟',
        confirmLabel: 'إفراغ الورقة',
        onConfirm: () => {
          commitExcelUpdate((prev) => ({
            ...prev,
            sheets: [{
              ...prev.sheets[0],
              data: {},
              merges: [],
              images: [],
              charts: [],
            }]
          }));
          setLastSavedText('تم إفراغ بيانات الورقة 📊');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
        },
      });
      return;
    }

    const currentSheetIndex = excelState.sheets.findIndex(s => s.id === excelState.activeSheetId);
    const sheetName = excelState.sheets[currentSheetIndex]?.name || 'الورقة';
    setPendingConfirmDialog({
      title: 'حذف ورقة العمل',
      message: `هل أنت متأكد من حذف ورقة العمل "${sheetName}"؟`,
      confirmLabel: 'حذف الورقة',
      onConfirm: () => {
        commitExcelUpdate((prev) => {
          const remainingSheets = prev.sheets.filter((_, idx) => idx !== currentSheetIndex);
          const nextActiveId = remainingSheets[Math.max(0, currentSheetIndex - 1)].id;
          return {
            ...prev,
            sheets: remainingSheets,
            activeSheetId: nextActiveId,
          };
        });
        setLastSavedText(`تم حذف ورقة العمل (${sheetName}) بنجاح 🗑️`);
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
      },
    });
  };

  // Insert Horizontal Rule Line adhering to page margins
  const handleInsertLine = () => {
    const hrHtml = `<hr class="word-document-divider" contenteditable="false" style="border-top: 1.5px solid #475569; border-bottom: none; border-left: none; border-right: none; margin: 18px 0; width: 100%; box-sizing: border-box; clear: both;" /><p><br></p>`;
    handleExecCommand('insertHTML', hrHtml);
  };

  // Unified Desktop-Word Hyperlink Modal opener (auto-detects existing link at caret/selection)
  const handleOpenHyperlinkModal = useCallback((
    overrideData?: Partial<WordHyperlinkData> & { isEditing?: boolean }
  ) => {
    if (overrideData) {
      setHyperlinkModalState({
        isOpen: true,
        initialData: { ...overrideData },
      });
      return;
    }

    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && sel.anchorNode) {
      const anchorEl =
        sel.anchorNode.nodeType === Node.ELEMENT_NODE
          ? (sel.anchorNode as HTMLElement)
          : sel.anchorNode.parentElement;
      const existingLink = anchorEl?.closest?.('a[href], a[data-word-hyperlink="true"]') as HTMLAnchorElement | null;
      if (existingLink && existingLink.closest('[data-word-target="body"]')) {
        const extracted = extractHyperlinkDataFromElement(existingLink);
        setHyperlinkModalState({
          isOpen: true,
          initialData: { ...extracted, isEditing: true },
        });
        return;
      }
    }

    const selectedText = sel ? sel.toString().trim() : '';
    setHyperlinkModalState({
      isOpen: true,
      initialData: {
        url: 'https://',
        displayText: selectedText,
        screenTip: '',
        type: 'web',
        openInNewTab: true,
        isEditing: false,
      },
    });
  }, []);

  // Push exactly ONE undo/redo snapshot before mutating a hyperlink, spacing, kashida, or line-fit in WordEditor
  const pushSingleWordHyperlinkUndo = useCallback(() => {
    const currentWord = wordStateRef.current;
    let baseHistory = wordHistoryRef.current;
    if (wordTypingHistoryTimerRef.current) {
      clearTimeout(wordTypingHistoryTimerRef.current);
      wordTypingHistoryTimerRef.current = null;
    }
    if (wordSnapshotPendingRef.current) {
      if (!areWordTextStatesEqual(wordSnapshotPendingRef.current, currentWord)) {
        baseHistory = [...baseHistory.slice(-49), wordSnapshotPendingRef.current];
      }
      wordSnapshotPendingRef.current = null;
      setHasPendingWordHistory(false);
    }
    const topSnap = baseHistory[baseHistory.length - 1];
    if (!topSnap || !areWordTextStatesEqual(topSnap, currentWord)) {
      const nextHist = [...baseHistory.slice(-49), currentWord];
      wordHistoryRef.current = nextHist;
      wordRedoStackRef.current = [];
      setWordHistory(nextHist);
      setWordRedoStack([]);
    }
    suppressTypingHistoryUntilRef.current = Date.now() + 900;
  }, [areWordTextStatesEqual]);

  useEffect(() => {
    const onPrepareAtomicHistory = (evt: Event) => {
      const detail = (evt as CustomEvent<{ suppressOnly?: boolean; durationMs?: number } | undefined>).detail;
      if (detail?.suppressOnly) {
        suppressTypingHistoryUntilRef.current = Date.now() + (detail.durationMs ?? 1200);
        return;
      }
      pushSingleWordHyperlinkUndo();
    };
    const onOpenPdfParityPreview = () => {
      void wordActionsRef.current.handleOpenPrintPreview();
    };
    window.addEventListener('word-prepare-atomic-history', onPrepareAtomicHistory);
    window.addEventListener('word-open-pdf-parity-preview', onOpenPdfParityPreview);
    return () => {
      window.removeEventListener('word-prepare-atomic-history', onPrepareAtomicHistory);
      window.removeEventListener('word-open-pdf-parity-preview', onOpenPdfParityPreview);
    };
  }, [pushSingleWordHyperlinkUndo]);

  const handleSaveHyperlink = useCallback((data: WordHyperlinkData, isEditing: boolean) => {
    pushSingleWordHyperlinkUndo();
    setWordLastAction({
      id: Date.now(),
      type: 'hyperlink',
      action: 'save',
      value: JSON.stringify({ data, isEditing }),
    });
    const statusLabel =
      data.type === 'excel'
        ? 'تم ربط ومزامنة ارتباط Excel ✓'
        : data.type === 'word'
        ? 'تم ربط ومزامنة ارتباط Word ✓'
        : data.type === 'canva'
        ? 'تم ربط تصميم Canva ✓'
        : data.type === 'internal'
        ? 'تم إدراج مرجع داخلي ✓'
        : isEditing
        ? 'تم تحديث الارتباط التشعبي ✓'
        : 'تم إدراج الارتباط التشعبي ✓';
    setLastSavedText(statusLabel);
    setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2400);
  }, [pushSingleWordHyperlinkUndo]);

  const handleRemoveHyperlink = useCallback(() => {
    pushSingleWordHyperlinkUndo();
    setWordLastAction({
      id: Date.now(),
      type: 'hyperlink',
      action: 'remove',
    });
    setLastSavedText('تمت إزالة الارتباط مع الحفاظ على النص ✓');
    setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2200);
  }, [pushSingleWordHyperlinkUndo]);

  const handleNavigateHyperlink = useCallback((data: WordHyperlinkData) => {
    const checked = sanitizeHyperlinkUrl(data.url);
    if (!checked.isSafe || !checked.safeUrl) {
      showToast(checked.reason || 'رابط غير صالح أو غير آمن', 'local');
      return;
    }

    const href = checked.safeUrl;
    if (href.startsWith('#')) {
      setMode('word');
      setWordLastAction({
        id: Date.now(),
        type: 'hyperlink',
        action: 'navigateInternal',
        value: href,
      });
      return;
    }

    if (href.toLowerCase().startsWith('excel://')) {
      try {
        const parsed = new URL(href.replace(/^excel:\/\//i, 'https://excel.local/'));
        const sheetName = data.targetSheetName || parsed.searchParams.get('sheet') || '';
        const cellRef = (data.targetCellRef || parsed.searchParams.get('cell') || 'A1').toUpperCase();
        const hostId = decodeURIComponent(parsed.hostname || '');

        setExcelState((prev) => {
          const matchedSheet =
            prev.sheets.find((s) => sheetName && s.name === sheetName) ||
            prev.sheets.find((s) => hostId && s.id === hostId) ||
            prev.sheets[0];
          if (!matchedSheet) return prev;
          return { ...prev, activeSheetId: matchedSheet.id };
        });
        if (/^[A-Z]+[0-9]+$/.test(cellRef)) {
          setSelectedCell(cellRef);
        }
        setMode('excel');
        showToast(`تم فتح جدول Excel المرتبط (${sheetName || 'الورقة النشطة'} — ${cellRef})`, 'local');
      } catch {
        setMode('excel');
        showToast('تم الانتقال إلى محرر Excel المرتبط', 'local');
      }
      return;
    }

    if (href.toLowerCase().startsWith('word://') || href.toLowerCase().startsWith('doc://')) {
      setMode('word');
      const targetName = data.targetDocName || 'المستند المرتبط';
      if (data.targetDocId && data.targetDocId !== 'active-word' && data.targetDocName !== wordStateRef.current.title) {
        openLocalDocsModal('saved');
        showToast(`اختر مستند Word المرتبط: ${targetName}`, 'local');
      } else {
        showToast(`المستند المرتبط نشط الآن: ${targetName}`, 'local');
      }
      return;
    }

    if (/^(https?:|mailto:|tel:)/i.test(href)) {
      const tempA = document.createElement('a');
      tempA.href = href;
      tempA.target = '_blank';
      tempA.rel = 'noopener noreferrer';
      document.body.appendChild(tempA);
      tempA.click();
      tempA.remove();
      showToast('تم فتح الرابط الخارجي في تبويب جديد', 'local');
    }
  }, [openLocalDocsModal, showToast]);

  // Insert Link (shared entry point for Insert ribbon, TopHeader, Virtual Keyboard, Ctrl+K)
  const handleInsertLink = () => {
    handleOpenHyperlinkModal();
  };

  // Keyboard shortcut command executor linked to Word and Excel editors
  const handleKeyboardCommand = (cmd: string) => {
    if (mode === 'word') {
      const { element, type } = getActiveWordTargetElement();
      if (element && document.activeElement !== element) {
        element.focus();
      }

      if (
        cmd === 'bold' || 
        cmd === 'italic' || 
        cmd === 'underline' || 
        cmd === 'strikeThrough' ||

        cmd === 'insertUnorderedList' ||
        cmd === 'insertOrderedList' ||
        cmd === 'undo' || 
        cmd === 'redo' ||
        cmd === 'selectAll' ||
        cmd === 'removeFormat' ||
        cmd === 'subscript' ||
        cmd === 'superscript'
      ) {
        handleExecCommand(cmd);
        if (type === 'header' && element) {
          setWordState((prev) => ({ ...prev, headerText: element.innerText }));
        } else if (type === 'footer' && element) {
          setWordState((prev) => ({ ...prev, footerText: element.innerText }));
        }
      } else if (cmd === 'fontSizeUp') {
        const nextSize = Math.min(72, (wordState.fontSize || 14) + 2);
        setWordState((prev) => ({ ...prev, fontSize: nextSize }));
        setLastSavedText(`حجم الخط: ${nextSize}pt`);
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 1500);
      } else if (cmd === 'fontSizeDown') {
        const nextSize = Math.max(8, (wordState.fontSize || 14) - 2);
        setWordState((prev) => ({ ...prev, fontSize: nextSize }));
        setLastSavedText(`حجم الخط: ${nextSize}pt`);
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 1500);
      } else if (cmd === 'pageBreak') {
        const pageBreakHtml = createPageBreakHtml();
        handleExecCommand('insertHTML', pageBreakHtml);
        setLastSavedText('تم إدراج فاصل صفحات 📄');
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 1500);
      } else if (cmd === 'arrowRight') {
        const sel = window.getSelection();
        if (sel && (sel as any).modify) {
          (sel as any).modify('move', 'backward', 'character');
        }
      } else if (cmd === 'arrowLeft') {
        const sel = window.getSelection();
        if (sel && (sel as any).modify) {
          (sel as any).modify('move', 'forward', 'character');
        }
      } else if (cmd === 'arrowUp') {
        const sel = window.getSelection();
        if (sel && (sel as any).modify) {
          (sel as any).modify('move', 'backward', 'line');
        }
      } else if (cmd === 'arrowDown') {
        const sel = window.getSelection();
        if (sel && (sel as any).modify) {
          (sel as any).modify('move', 'forward', 'line');
        }
      } else if (cmd === 'deleteForward') {
        document.execCommand('forwardDelete');
        if (type === 'header' && element) {
          setWordState((prev) => ({ ...prev, headerText: element.innerText }));
        } else if (type === 'footer' && element) {
          setWordState((prev) => ({ ...prev, footerText: element.innerText }));
        } else if (element) {
          setWordState((prev) => ({ ...prev, contentHtml: element.innerHTML }));
        }
      } else if (cmd === 'escape') {
        const sel = window.getSelection();
        sel?.removeAllRanges();
      } else if (cmd === 'save') {
        localStorage.setItem('office_word_state', JSON.stringify(wordState));
        setLastSavedText('تم حفظ المستند بنجاح ✓');
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
      } else if (cmd === 'print') {
        handleOpenPrintPreview();
      } else if (cmd === 'copy') {
        const allPagesSelected = Boolean(document.querySelector('[data-word-target="body"][data-all-selected="true"]'));
        if (allPagesSelected) {
          setWordLastAction({ id: Date.now(), type: 'clipboard', action: 'copy' });
          setLastSavedText('تم نسخ كامل نص المستند ✓');
        } else {
          const sel = window.getSelection();
          if (sel && sel.toString()) {
            addClipboardHistoryItem(sel.toString(), 'word');
            navigator.clipboard?.writeText(sel.toString());
          } else {
            document.execCommand('copy');
          }
          setLastSavedText('تم نسخ النص المحدد ✓');
        }
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
      } else if (cmd === 'cut') {
        const allPagesSelected = Boolean(document.querySelector('[data-word-target="body"][data-all-selected="true"]'));
        if (allPagesSelected) {
          setWordLastAction({ id: Date.now(), type: 'clipboard', action: 'cut' });
          setLastSavedText('تم قص كامل نص المستند ✓');
        } else {
          const selText = window.getSelection()?.toString() || '';
          if (selText) addClipboardHistoryItem(selText, 'word');
          document.execCommand('cut');
          setWordState((prev) => ({ ...prev, contentHtml: collectLinkedBodyHtml() || prev.contentHtml }));
          setLastSavedText('تم قص العنصر المحدد ✓');
        }
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
      } else if (cmd === 'paste') {
        handleExecCommand('paste');
        setLastSavedText('تم لصق النص بنجاح ✓');
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
      } else if (cmd === 'find') {
        // Trigger Word ribbon Find & Replace modal if available
        const findButton = document.querySelector('[title*="بحث"]') as HTMLElement | null;
        if (findButton) {
          findButton.click();
        } else {
          const q = prompt('البحث داخل المستند:');
          if (q && (window as any).find) {
            (window as any).find(q);
          }
        }
      } else if (cmd === 'permanentDelete') {
        if (confirm('تنبيه: هل تريد حذف العنصر المحدد نهائياً دون نقله إلى سلة المهملات؟')) {
          const sel = window.getSelection();
          if (sel && !sel.isCollapsed) {
            document.execCommand('delete');
          } else {
            handleExecCommand('delete');
          }
          setLastSavedText('تم الحذف النهائي بنجاح ✓');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
        }
      }
    } else {
      // Excel Commands
      const currentCell = currentSheet?.data[selectedCell] || {};
      const parsed = parseCellAddress(selectedCell);

      if (cmd === 'arrowRight') {
        if (isCellEditing) handleCommitInlineEdit();
        if (parsed && parsed.colIndex > 0) {
          setSelectedCell(`${colIndexToLetter(parsed.colIndex - 1)}${parsed.row}`);
        }
      } else if (cmd === 'arrowLeft') {
        if (isCellEditing) handleCommitInlineEdit();
        if (parsed && parsed.colIndex + 1 < currentSheet.colCount) {
          setSelectedCell(`${colIndexToLetter(parsed.colIndex + 1)}${parsed.row}`);
        }
      } else if (cmd === 'arrowUp') {
        if (isCellEditing) handleCommitInlineEdit();
        if (parsed && parsed.row > 1) {
          setSelectedCell(`${parsed.col}${parsed.row - 1}`);
        }
      } else if (cmd === 'arrowDown') {
        if (isCellEditing) handleCommitInlineEdit();
        if (parsed && parsed.row < currentSheet.rowCount) {
          setSelectedCell(`${parsed.col}${parsed.row + 1}`);
        }
      } else if (cmd === 'escape') {
        setIsCellEditing(false);
        setInlineCellValue('');
        setFormulaInput(currentCell.formula || String(currentCell.value || ''));
      } else if (cmd === 'deleteForward') {
        handleUpdateSelectedCell({ value: '', formula: undefined });
        setInlineCellValue('');
        setFormulaInput('');
      } else if (cmd === 'bold') {
        handleUpdateSelectedCell({ bold: !currentCell.bold });
      } else if (cmd === 'italic') {
        handleUpdateSelectedCell({ italic: !currentCell.italic });
      } else if (cmd === 'underline') {
        handleUpdateSelectedCell({ underline: !currentCell.underline });
      } else if (cmd === 'alignLeft' || cmd === 'alignCenter' || cmd === 'alignRight') {
        handleUpdateSelectedCell({ align: cmd.replace('align', '').toLowerCase() as any });
      } else if (cmd === 'sum') {
        handleExcelAutoSum('SUM');
      } else if (cmd === 'average') {
        handleExcelAutoSum('AVERAGE');
      } else if (cmd === 'count') {
        handleExcelAutoSum('COUNT');
      } else if (cmd === 'min') {
        handleExcelAutoSum('MIN');
      } else if (cmd === 'max') {
        handleExcelAutoSum('MAX');
      } else if (cmd === 'currency') {
        const val = parseFloat(String(currentCell.value || '0').replace(/[^0-9.-]+/g, ''));
        const formatted = isNaN(val) ? currentCell.value : `$${val.toFixed(2)}`;
        handleUpdateSelectedCell({ value: formatted });
      } else if (cmd === 'percent') {
        const val = parseFloat(String(currentCell.value || '0').replace(/[^0-9.-]+/g, ''));
        const formatted = isNaN(val) ? currentCell.value : `${(val * 100).toFixed(0)}%`;
        handleUpdateSelectedCell({ value: formatted });
      } else if (cmd === 'clear') {
        handleUpdateSelectedCell({ value: '', formula: undefined });
      } else if (cmd === 'insertRow') {
        handleInsertRow();
      } else if (cmd === 'deleteRow') {
        handleDeleteRow();
      } else if (cmd === 'insertCol') {
        handleInsertCol();
      } else if (cmd === 'deleteCol') {
        handleDeleteCol();
      } else if (cmd === 'save') {
        localStorage.setItem('office_excel_state', JSON.stringify(excelState));
        setLastSavedText('تم حفظ جدول البيانات بنجاح ✓');
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
      } else if (cmd === 'print') {
        handleOpenPrintPreview();
      } else if (cmd === 'undo') {
        // Excel undo
        handleUndo();
      } else if (cmd === 'redo') {
        // Excel redo
        handleRedo();
      } else if (cmd === 'selectAll') {
        // Select full sheet range
        setSelectedRange({ start: 'A1', end: `${colIndexToLetter(currentSheet.colCount - 1)}${currentSheet.rowCount}` });
        setLastSavedText('تم تحديد كافة خلايا الورقة (Ctrl+A) ✓');
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
      } else if (cmd === 'copy') {
        const val = currentCell.formula || String(currentCell.value || '');
        try {
          localStorage.setItem('excel_internal_clipboard', val);
          addClipboardHistoryItem(val, 'excel');
        } catch {}
        navigator.clipboard?.writeText(val).catch(() => {});
        setLastSavedText(`تم نسخ الخلية (${selectedCell}) ✓`);
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
      } else if (cmd === 'cut') {
        const val = currentCell.formula || String(currentCell.value || '');
        try {
          localStorage.setItem('excel_internal_clipboard', val);
          addClipboardHistoryItem(val, 'excel');
        } catch {}
        navigator.clipboard?.writeText(val).catch(() => {});
        handleUpdateSelectedCell({ value: '', formula: undefined });
        setLastSavedText(`تم قص الخلية (${selectedCell}) ✓`);
        setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
      } else if (cmd === 'paste') {
        const applyPasteText = (rawText: string) => {
          if (!rawText) return;
          const trimmed = rawText.trim();
          if (trimmed.startsWith('=')) {
            handleUpdateSelectedCell({ value: '', formula: trimmed });
          } else {
            handleUpdateSelectedCell({ value: rawText, formula: undefined });
          }
          setLastSavedText(`تم اللصق في الخلية (${selectedCell}) ✓`);
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
        };
        if (navigator.clipboard?.readText) {
          navigator.clipboard.readText().then((text) => {
            if (text) {
              applyPasteText(text);
            } else {
              try {
                applyPasteText(localStorage.getItem('excel_internal_clipboard') || '');
              } catch {}
            }
          }).catch(() => {
            try {
              applyPasteText(localStorage.getItem('excel_internal_clipboard') || '');
            } catch {}
          });
        } else {
          try {
            applyPasteText(localStorage.getItem('excel_internal_clipboard') || '');
          } catch {}
        }
      } else if (cmd === 'find') {
        const q = prompt('البحث داخل جدول البيانات:');
        if (q) {
          const found = Object.entries(currentSheet.data).find(([_, c]) => {
            const cell = c as CellData;
            return (
              String(cell?.value || '').toLowerCase().includes(q.toLowerCase()) ||
              String(cell?.formula || '').toLowerCase().includes(q.toLowerCase())
            );
          });
          if (found) {
            setSelectedCell(found[0]);
            setLastSavedText(`تم العثور على الخلية: ${found[0]} ✓`);
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
          } else {
            alert('لم يتم العثور على أي تطابق في خلايا هذا الجدول.');
          }
        }
      } else if (cmd === 'permanentDelete') {
        if (confirm(`تنبيه: هل تريد حذف بيانات الخلية (${selectedCell}) نهائياً دون نقل لسلة المهملات؟`)) {
          handleUpdateSelectedCell({ value: '', formula: undefined, bg: undefined, color: undefined, bold: false, italic: false, underline: false });
          setLastSavedText('تم الحذف النهائي ✓');
          setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
        }
      }
    }
  };

  // Global Hardware / Physical Keyboard Shortcuts Listener with universal e.code & Arabic e.key mapping
  useEffect(() => {
    const handleGlobalKeyDown = (e: KeyboardEvent) => {
      const isCtrlOrCmd = e.ctrlKey || e.metaKey;
      const key = e.key.toLowerCase();
      const code = e.code;

      // F1 or Ctrl+/ : Toggle Keyboard Shortcuts & Smart Symbols Guide Modal
      if (e.key === 'F1' || (isCtrlOrCmd && (e.key === '/' || e.key === '؟' || code === 'Slash'))) {
        e.preventDefault();
        setIsShortcutsModalOpen((prev) => !prev);
        return;
      }

      // Shift + Delete: Permanent deletion without trash
      if (e.shiftKey && (e.key === 'Delete' || code === 'Delete')) {
        e.preventDefault();
        handleKeyboardCommand('permanentDelete');
        return;
      }

      if (isCtrlOrCmd) {
        // Formatting: Bold (Ctrl+B / Code KeyB / Arabic 'لا')
        if (code === 'KeyB' || key === 'b' || e.key === 'لا') {
          e.preventDefault();
          handleKeyboardCommand('bold');
          return;
        }
        // Formatting: Italic (Ctrl+I / Code KeyI / Arabic 'ه')
        if (code === 'KeyI' || key === 'i' || e.key === 'ه') {
          e.preventDefault();
          handleKeyboardCommand('italic');
          return;
        }
        // Formatting: Underline (Ctrl+U / Code KeyU / Arabic 'ع')
        if (code === 'KeyU' || key === 'u' || e.key === 'ع') {
          e.preventDefault();
          handleKeyboardCommand('underline');
          return;
        }

        // Font Size Up (Ctrl+] / Code BracketRight / Arabic 'د' / Ctrl+Shift+>)
        if (code === 'BracketRight' || key === ']' || e.key === 'د' || (e.shiftKey && (key === '>' || key === '.' || code === 'Period'))) {
          e.preventDefault();
          handleKeyboardCommand('fontSizeUp');
          return;
        }
        // Font Size Down (Ctrl+[ / Code BracketLeft / Arabic 'ج' / Ctrl+Shift+<)
        if (code === 'BracketLeft' || key === '[' || e.key === 'ج' || (e.shiftKey && (key === '<' || key === ',' || code === 'Comma'))) {
          e.preventDefault();
          handleKeyboardCommand('fontSizeDown');
          return;
        }
        // Page Break (Ctrl+Enter)
        if (e.key === 'Enter' || code === 'Enter' || code === 'NumpadEnter') {
          e.preventDefault();
          handleKeyboardCommand('pageBreak');
          return;
        }

        // Copy (Ctrl+C / Code KeyC / Arabic 'ؤ')
        if (code === 'KeyC' || key === 'c' || e.key === 'ؤ') {
          if (mode === 'excel' && document.activeElement?.tagName !== 'INPUT' && !isCellEditing) {
            e.preventDefault();
            handleKeyboardCommand('copy');
          }
        } else if (code === 'KeyX' || key === 'x' || e.key === 'ء') {
          // Cut (Ctrl+X / Code KeyX / Arabic 'ء')
          if (mode === 'excel' && document.activeElement?.tagName !== 'INPUT' && !isCellEditing) {
            e.preventDefault();
            handleKeyboardCommand('cut');
          }
        } else if (code === 'KeyV' || key === 'v' || e.key === 'ر') {
          // Paste (Ctrl+V / Code KeyV / Arabic 'ر')
          if (mode === 'excel' && document.activeElement?.tagName !== 'INPUT' && !isCellEditing) {
            e.preventDefault();
            handleKeyboardCommand('paste');
          }
        } else if (code === 'KeyA' || key === 'a' || e.key === 'ش') {
          // Select All (Ctrl+A / Code KeyA / Arabic 'ش')
          if (document.activeElement?.tagName !== 'INPUT' && document.activeElement?.tagName !== 'TEXTAREA') {
            e.preventDefault();
            handleKeyboardCommand('selectAll');
          }
        } else if (code === 'KeyS' || key === 's' || e.key === 'س') {
          // Save (Ctrl+S / Code KeyS / Arabic 'س')
          e.preventDefault();
          if (e.shiftKey) {
            setIsSaveAsOpen(true);
          } else {
            handleQuickSave();
          }
        } else if (code === 'KeyZ' || key === 'z' || e.key === 'ئ') {
          // Undo / Redo (Ctrl+Z / Ctrl+Shift+Z / Arabic 'ئ')
          const activeTag = (document.activeElement as HTMLElement | null)?.tagName;
          if (mode === 'excel' && (isCellEditing || activeTag === 'INPUT' || activeTag === 'TEXTAREA')) {
            return;
          }
          e.preventDefault();
          if (e.shiftKey) {
            handleKeyboardCommand('redo');
          } else {
            handleKeyboardCommand('undo');
          }
        } else if (code === 'KeyY' || key === 'y' || e.key === 'إ') {
          // Redo (Ctrl+Y / Code KeyY / Arabic 'إ')
          const activeTag = (document.activeElement as HTMLElement | null)?.tagName;
          if (mode === 'excel' && (isCellEditing || activeTag === 'INPUT' || activeTag === 'TEXTAREA')) {
            return;
          }
          e.preventDefault();
          handleKeyboardCommand('redo');
        } else if (code === 'KeyF' || key === 'f' || e.key === 'ب') {
          // Find (Ctrl+F / Code KeyF / Arabic 'ب')
          e.preventDefault();
          handleKeyboardCommand('find');
        } else if (code === 'KeyP' || key === 'p' || e.key === 'ح') {
          // Print (Ctrl+P / Code KeyP / Arabic 'ح')
          e.preventDefault();
          handleOpenPrintPreview();
        } else if (code === 'KeyN' || key === 'n' || e.key === 'ى') {
          // New Document (Ctrl+N / Code KeyN / Arabic 'ى')
          e.preventDefault();
          handleNewDocument();
        } else if (code === 'KeyO' || key === 'o' || e.key === 'خ') {
          // Open Document (Ctrl+O / Code KeyO / Arabic 'خ')
          e.preventDefault();
          handleOpenDocument();
        } else if (code === 'KeyK' || key === 'k' || e.key === 'ن') {
          // Insert/Edit Hyperlink (Ctrl+K / Code KeyK / Arabic 'ن')
          if (mode === 'word') {
            e.preventDefault();
            handleInsertLink();
          }
        }
      }
    };

    window.addEventListener('keydown', handleGlobalKeyDown);
    return () => window.removeEventListener('keydown', handleGlobalKeyDown);
  }, [mode, wordState, excelState, currentSheet, selectedCell, isCellEditing, handleUndo, handleRedo, handleQuickSave]);

  // Shared loader for both File Input picks and Android Local Storage Device Imports
  const importLoadedFile = useCallback(async (fileOrPath: File | string, preferredMode?: 'word' | 'excel') => {
    try {
      const rawName = fileOrPath instanceof File ? fileOrPath.name : String(fileOrPath).split('/').pop() || 'مستند';
      const cleanDocTitle = sanitizeDocumentTitle(rawName);
      const ext = rawName.split('.').pop()?.toLowerCase() || '';
      setLastSavedText(`جارٍ تحميل وقراءة الملف (${cleanDocTitle})... ⏳`);

      // 1. Try UniversalImporter first for docx, pdf, txt, html, images, and xlsx
      if (
        ['docx', 'doc', 'pdf', 'txt', 'html', 'htm', 'png', 'jpg', 'jpeg', 'webp', 'gif', 'xlsx', 'xls', 'csv'].includes(ext) ||
        preferredMode === 'word'
      ) {
        try {
          const universalRes = await UniversalImporter.importFile(fileOrPath);
          if (universalRes.success && universalRes.mode === 'excel' && universalRes.excelState) {
            commitExcelUpdate(() => ({
              ...initialExcelData,
              title: universalRes.title || cleanDocTitle,
              sheets: universalRes.excelState!.sheets,
              activeSheetId: universalRes.excelState!.sheets[0]?.id || 'sheet_1',
            }), { recordHistory: true });
            setSelectedCell('A1');
            setSelectedRange(null);
            setMode('excel');
            setLastSavedText(`تم فتح جدول البيانات (${cleanDocTitle}) بنجاح 📊✓`);
            showToast(`تم استيراد وفتح ملف الجداول (${cleanDocTitle}) بنجاح`, 'local');
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
            return;
          }
          if (universalRes.success && universalRes.htmlContent) {
            const cleanImportedHtml = normalizeImportedWordHtml(universalRes.htmlContent);
            const validation = validateExtractedPdfContent(cleanImportedHtml);
            if (!validation.isValid && !universalRes.pdfRecoverySessionId) {
              throw new Error(validation.reason || 'تم رفض مخرجات تالفة أو مشفّرة قبل الإدراج.');
            }
            const safeHtml = validation.isValid ? cleanImportedHtml : '<p dir="rtl"><br></p>';
            const hasRealText = Boolean(safeHtml.replace(/<[^>]*>/g, '').replace(/&nbsp;/g, ' ').trim());
            if (hasRealText && validation.isValid) {
              setWordHistory((prev) => [...prev.slice(-35), wordStateRef.current]);
              setWordRedoStack([]);
            }
            setWordState((prev) =>
              mergeImportedWordState(prev, universalRes.title || cleanDocTitle, {
                ...(universalRes.wordPartial || {}),
                ...(!validation.isValid ? { paperSize: 'A4', direction: 'rtl', textAlign: 'right' } : {}),
                contentHtml: safeHtml,
              })
            );
            setActivePdfSessionId(universalRes.pdfRecoverySessionId || null);
            setMode('word');
            setLastSavedText(
              hasRealText
                ? `تم فتح المستند (${cleanDocTitle}) بنجاح 📄✓`
                : `تم تجهيز المستند (${cleanDocTitle}) — في انتظار استخراج النص`
            );
            if (hasRealText) {
              showToast(`تم استيراد وفتح المستند (${cleanDocTitle}) بنجاح`, 'local');
            }
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
            return;
          }
          if (!universalRes.success && ext === 'pdf' && universalRes.error && !/worker/i.test(universalRes.error)) {
            throw new Error(universalRes.error);
          }
        } catch (uErr: any) {
          console.warn('UniversalImporter file import attempt notice:', uErr);
          if (ext === 'pdf' && /latin1|خام|تالف|محمي|رموز|Mojibake/i.test(String(uErr?.message || ''))) {
            throw uErr;
          }
        }
      }

      // 2. Read into RAM or fileSystemService
      let memoryFile: File;
      if (typeof fileOrPath === 'string') {
        const fileFromDevice = await fileSystemService.readDeviceDocumentAsFile(fileOrPath);
        if (!fileFromDevice) {
          throw new Error(`تعذر العثور على الملف "${fileOrPath}"`);
        }
        memoryFile = fileFromDevice;
      } else {
        memoryFile = await materializeFileInMemory(fileOrPath);
      }

      const result = await loadAnyDocument(memoryFile, preferredMode);

      if (result.mode === 'excel' && result.excelState) {
        commitExcelUpdate(() => ({
          ...initialExcelData,
          title: result.title || cleanDocTitle,
          sheets: result.excelState.sheets,
          activeSheetId: result.excelState.sheets[0]?.id || 'sheet_1',
        }), { recordHistory: true });
        setSelectedCell('A1');
        setSelectedRange(null);
        setMode('excel');
        setLastSavedText(`تم فتح جدول البيانات (${result.title || cleanDocTitle}) بنجاح 📊✓`);
        showToast(`تم استيراد وفتح ملف الجداول (${result.title || cleanDocTitle}) بنجاح`, 'local');
      } else {
        const partial = result.wordPartial || {};
        const isFullSavedSnapshot =
          'pageBgColor' in partial ||
          'pageBackground' in partial ||
          'showBorders' in partial ||
          'pageLineStyle' in partial ||
          'watermarkText' in partial;
        const resolvedContentHtml = partial.contentHtml
          ? (isFullSavedSnapshot ? partial.contentHtml : normalizeImportedWordHtml(partial.contentHtml))
          : undefined;
        const validation = validateExtractedPdfContent(resolvedContentHtml || '');
        if (!validation.isValid && !result.pdfRecoverySessionId) {
          throw new Error(validation.reason || 'تم رفض مخرجات تالفة أو مشفّرة قبل الإدراج.');
        }
        const safeContentHtml = validation.isValid ? resolvedContentHtml : '<p dir="rtl"><br></p>';
        const hasRealText = Boolean(
          String(safeContentHtml || '').replace(/<[^>]*>/g, '').replace(/&nbsp;/g, ' ').trim()
        );
        if (hasRealText && validation.isValid) {
          setWordHistory((prev) => [...prev.slice(-35), wordStateRef.current]);
          setWordRedoStack([]);
        }
        setWordState((prev) =>
          mergeImportedWordState(prev, result.title || cleanDocTitle, {
            ...partial,
            ...(!validation.isValid ? { paperSize: 'A4', direction: 'rtl', textAlign: 'right' } : {}),
            ...(safeContentHtml ? { contentHtml: safeContentHtml } : {}),
          })
        );
        setActivePdfSessionId(result.pdfRecoverySessionId || null);
        setMode('word');
        setLastSavedText(
          hasRealText
            ? `تم فتح المستند (${result.title || cleanDocTitle}) بنجاح 📄✓`
            : `تم تجهيز المستند (${result.title || cleanDocTitle}) — في انتظار استخراج النص`
        );
        if (hasRealText) {
          showToast(`تم استيراد وفتح المستند (${result.title || cleanDocTitle}) بنجاح`, 'local');
        }
      }
      setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
    } catch (err: any) {
      const isNotFound =
        err?.name === 'NotFoundError' ||
        /could not be found|not found/i.test(String(err?.message || ''));
      console.warn('File load notice:', err);
      const friendlyMsg = isNotFound
        ? 'تعذر الوصول إلى الملف المؤقت على الجهاز؛ يرجى فتح المستند من قائمة المستندات المحفوظة أو مجلد التنزيلات.'
        : `تعذر قراءة الملف: ${err?.message || 'تأكد من صيغة الملف'}`;
      setLastSavedText(friendlyMsg);
      setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 3500);
    }
  }, [commitExcelUpdate, showToast]);

  // Comprehensive File Import & Loader (supports .docx, .doc, .txt, .pdf, .xlsx, .xls, .csv, .html)
  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>, preferredMode?: 'word' | 'excel') => {
    const inputEl = e.currentTarget || e.target;
    const file = inputEl?.files?.[0];
    if (!file) return;

    try {
      await importLoadedFile(file, preferredMode);
    } finally {
      try {
        if (inputEl) inputEl.value = '';
      } catch {}
    }
  };

  const handleInsertExcelImage = (url: string) => {
    if (!url || !url.trim()) {
      setIsImageModalOpen(true);
      return;
    }
    const gridEl = document.getElementById('excel-grid-scroll-container');
    const centerX = Math.max(16, Math.round(((gridEl?.clientWidth || 360) - 220) / 2));
    const visibleY = Math.max(40, Math.round((gridEl?.scrollTop || 0) + 48));
    const newImage: SheetImage = {
      id: 'img_' + Date.now(),
      url: url.trim(),
      anchorCell: selectedCell,
      x: centerX,
      y: visibleY,
      width: 220,
      height: 160,
    };
    commitExcelUpdate((prev) => ({
      ...prev,
      sheets: prev.sheets.map((s) => {
        if (s.id === prev.activeSheetId) {
          const cleaned = (s.images || []).filter((img) => Boolean(img.url && img.url.trim()));
          return {
            ...s,
            images: [...cleaned, newImage],
          };
        }
        return s;
      }),
    }));
  };

  const handleInsertExcelImagePayload = (payload: ExcelImageInsertPayload) => {
    if (!payload.url || !payload.url.trim()) return;
    const gridEl = document.getElementById('excel-grid-scroll-container');
    const centerX = Math.max(16, Math.round(((gridEl?.clientWidth || 360) - payload.widthPx) / 2));
    const visibleY = Math.max(40, Math.round((gridEl?.scrollTop || 0) + 48));
    const newImage: SheetImage = {
      id: 'img_' + Date.now(),
      url: payload.url.trim(),
      anchorCell: selectedCell,
      x: centerX,
      y: visibleY,
      width: payload.widthPx,
      height: payload.heightPx,
      rotation: payload.rotation,
      frameStyle: payload.frameStyle,
      imageEffect: payload.imageEffect,
    };
    commitExcelUpdate((prev) => ({
      ...prev,
      sheets: prev.sheets.map((s) => {
        if (s.id === prev.activeSheetId) {
          const cleaned = (s.images || []).filter((img) => Boolean(img.url && img.url.trim()));
          return {
            ...s,
            images: [...cleaned, newImage],
          };
        }
        return s;
      }),
    }));
    showToast('تم إدراج الصورة في الجدول بنجاح 🖼️');
  };

  const handleUpdateSheetImages = (images: SheetImage[], isContinuousDrag?: boolean) => {
    commitExcelUpdate((prev) => ({
      ...prev,
      sheets: prev.sheets.map((s) => {
        if (s.id === prev.activeSheetId) {
          return {
            ...s,
            images,
          };
        }
        return s;
      }),
    }), { debounceMs: isContinuousDrag ? 300 : 0 });
  };

  const handleUpdateSheetCharts = (charts: SheetChart[], isContinuousDrag?: boolean) => {
    commitExcelUpdate((prev) => ({
      ...prev,
      sheets: prev.sheets.map((s) => {
        if (s.id === prev.activeSheetId) {
          return {
            ...s,
            charts,
          };
        }
        return s;
      }),
    }), { debounceMs: isContinuousDrag ? 300 : 0 });
  };

  const handleInsertSheetChart = (chart: SheetChart) => {
    const currentCharts = currentSheet.charts || [];
    handleUpdateSheetCharts([...currentCharts, chart]);
    setLastSavedText('تم إدراج المخطط البياني بنجاح 📊');
    setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2500);
  };

  const handleQuickInsertChart = (type: 'column' | 'pie' | 'line' | 'area') => {
    let range = selectedRange ? `${selectedRange.start}:${selectedRange.end}` : '';
    if (!range) {
      range = 'A1:B6';
    }
    const data = extractChartDataFromRange(currentSheet, range);
    if (data.length === 0) {
      setIsChartModalOpen(true);
      return;
    }

    const newChart: SheetChart = {
      id: `chart_${Date.now()}`,
      type,
      title: type === 'pie' ? 'مخطط دائري للبيانات' : type === 'line' ? 'مخطط خطي للبيانات' : 'مخطط بياني للأعمدة',
      range,
      x: 70 + ((currentSheet.charts?.length || 0) % 4) * 35,
      y: 80 + ((currentSheet.charts?.length || 0) % 4) * 30,
      width: type === 'pie' ? 440 : 460,
      height: 290,
      data,
      color: type === 'pie' ? 'amber' : 'emerald',
    };

    handleInsertSheetChart(newChart);
  };

  const handleInjectSampleChartData = () => {
    const sampleCells: Record<string, CellData> = {
      'A1': { value: 'المنتج / الصنف', bold: true, bg: '#e2e8f0', align: 'center' },
      'B1': { value: 'المبيعات (ر.س)', bold: true, bg: '#e2e8f0', align: 'center' },
      'A2': { value: 'الهواتف الذكية' },
      'B2': { value: '18500', format: 'number' },
      'A3': { value: 'الحواسيب المحمولة' },
      'B3': { value: '29400', format: 'number' },
      'A4': { value: 'الشاشات الذكية' },
      'B4': { value: '14200', format: 'number' },
      'A5': { value: 'الملحقات والإكسسوارات' },
      'B5': { value: '8700', format: 'number' },
      'A6': { value: 'خدمات الصيانة' },
      'B6': { value: '5300', format: 'number' },
    };

    commitExcelUpdate((prev) => ({
      ...prev,
      sheets: prev.sheets.map((s) => {
        if (s.id === prev.activeSheetId) {
          return {
            ...s,
            data: {
              ...s.data,
              ...sampleCells,
            },
          };
        }
        return s;
      }),
    }));
  };

  // Calculate word & character counts + page count for Word mode on an idle debounce so fast typing stays smooth
  const [debouncedWordStatsHtml, setDebouncedWordStatsHtml] = useState(wordState.contentHtml);
  useEffect(() => {
    if (mode !== 'word') return;
    const timer = setTimeout(() => {
      setDebouncedWordStatsHtml(wordState.contentHtml);
    }, 450);
    return () => clearTimeout(timer);
  }, [wordState.contentHtml, mode]);

  const { wordCount, charCount } = useMemo(() => {
    const html = debouncedWordStatsHtml || '';
    if (!validateExtractedPdfContent(html).isValid) {
      return { wordCount: 0, charCount: 0 };
    }
    const cleanWordText = html.replace(/<[^>]*>/g, ' ').replace(/&nbsp;/gi, ' ').replace(/\s+/g, ' ').trim();
    return {
      wordCount: cleanWordText ? cleanWordText.split(/\s+/).length : 0,
      charCount: cleanWordText.length,
    };
  }, [debouncedWordStatsHtml]);

  // Synchronized Unified Paper Dimensions & Page Count for Word mode
  const unifiedWordMetrics = useMemo(() => {
    return calculateUnifiedPaperDimensionsAndScale({
      paperSize: wordState.paperSize,
      orientation: wordState.orientation,
      zoom: wordState.zoom,
      margins: wordState.margins,
      customMargins: wordState.customMargins,
      showHeader: wordState.showHeader !== false,
      showFooter: wordState.showFooter !== false,
      fontSize: wordState.fontSize || 14,
      lineSpacing: wordState.lineSpacing || 1.6,
    });
  }, [
    wordState.paperSize,
    wordState.orientation,
    wordState.zoom,
    wordState.margins,
    wordState.customMargins,
    wordState.showHeader,
    wordState.showFooter,
    wordState.fontSize,
    wordState.lineSpacing,
  ]);

  const unifiedWordPagesCount = useMemo(() => {
    if (mode === 'word' && typeof wordState.totalPages === 'number' && wordState.totalPages > 0) {
      return wordState.totalPages;
    }
    const pages = calculateUnifiedDocumentPages(debouncedWordStatsHtml || '', unifiedWordMetrics);
    return Math.max(1, pages.length);
  }, [mode, wordState.totalPages, debouncedWordStatsHtml, unifiedWordMetrics]);

  // Reference-stable callbacks so React.memo on WordRibbon and WordEditor skips re-renders on unrelated UI or typing updates
  const wordActionsRef = useRef({
    handleCreateNewBlankDocument,
    handleOpenDocument,
    handleOpenPrintPreview,
    handleAddNewPage,
    handleDeleteCurrentPage,
    handleResetTo5Pages,
    handleInsertShape,
    handleInsertWordShapeHtml,
    handleInsertSymbol,
    handleInsertLine,
    handleInsertLink,
    handleQuickImportAiEnhancement,
    activeInputSurface,
    activateCustomKeyboard,
  });
  wordActionsRef.current = {
    handleCreateNewBlankDocument,
    handleOpenDocument,
    handleOpenPrintPreview,
    handleAddNewPage,
    handleDeleteCurrentPage,
    handleResetTo5Pages,
    handleInsertShape,
    handleInsertWordShapeHtml,
    handleInsertSymbol,
    handleInsertLine,
    handleInsertLink,
    handleQuickImportAiEnhancement,
    activeInputSurface,
    activateCustomKeyboard,
  };

  const getLatestWordState = useCallback(() => wordStateRef.current, []);
  const handleOpenTableModalCb = useCallback(() => {
    captureWordCaretSnapshot(true);
    setIsTableModalOpen(true);
  }, [captureWordCaretSnapshot]);
  const handleOpenImageModalCb = useCallback(() => {
    captureWordCaretSnapshot(true);
    setIsImageModalOpen(true);
  }, [captureWordCaretSnapshot]);
  const handleInsertShapeCb = useCallback((shapeType: string) => wordActionsRef.current.handleInsertShape(shapeType), []);
  const handleInsertWordShapeHtmlCb = useCallback(
    (shapeHtml: string, item?: ShapeCatalogItem) => wordActionsRef.current.handleInsertWordShapeHtml(shapeHtml, item),
    []
  );
  const handleBeforeOpenShapesCb = useCallback(() => {
    captureWordCaretSnapshot(true);
  }, [captureWordCaretSnapshot]);
  const handleInsertSymbolCb = useCallback((symbol: string) => wordActionsRef.current.handleInsertSymbol(symbol), []);
  const handleInsertLineCb = useCallback(() => wordActionsRef.current.handleInsertLine(), []);
  const handleAddNewPageCb = useCallback((pos: 'end' | 'cursor' = 'end') => wordActionsRef.current.handleAddNewPage(pos), []);
  const handleDeleteCurrentPageCb = useCallback(() => wordActionsRef.current.handleDeleteCurrentPage(), []);
  const handleResetTo5PagesCb = useCallback(() => wordActionsRef.current.handleResetTo5Pages(), []);
  const handleInsertPageBreakCb = useCallback(() => wordActionsRef.current.handleAddNewPage('cursor'), []);
  const handleInsertLinkCb = useCallback(() => wordActionsRef.current.handleInsertLink(), []);
  const handleOpenSimulatorCb = useCallback(() => setIsSimulatorOpen(true), []);
  const handleOpenTemplatesCb = useCallback(() => setIsTemplatesModalOpen(true), []);
  const handleNewBlankDocCb = useCallback(() => wordActionsRef.current.handleCreateNewBlankDocument(), []);
  const handleOpenWordDocCb = useCallback(() => wordActionsRef.current.handleOpenDocument(undefined, 'word'), []);
  const handleOpenXlsxDocCb = useCallback(() => wordActionsRef.current.handleOpenDocument('.xlsx,.xls,.csv', 'excel'), []);
  const handleOpenPdfDocCb = useCallback(() => wordActionsRef.current.handleOpenDocument('.pdf', 'word'), []);
  const captureScannerCaretAnchorCb = useCallback(() => {
    captureWordCaretSnapshot(true);
    const snap = savedWordCaretSnapshotRef.current;
    if (!snap) {
      setScannerCaretAnchor({
        pageIndex: 0,
        pageId: 'page-1',
        paragraphId: null,
        selectedText: '',
        isCollapsed: true,
      });
      return;
    }
    const pageIdAttr =
      snap.hostEl?.getAttribute('data-page-id') ||
      snap.hostEl?.closest('[data-page-id]')?.getAttribute('data-page-id') ||
      `page-${snap.pageIndex + 1}`;
    const paraEl = snap.activeParagraph;
    const paragraphId =
      paraEl?.id ||
      paraEl?.getAttribute('data-paragraph-id') ||
      paraEl?.getAttribute('data-block-id') ||
      null;
    setScannerCaretAnchor({
      pageIndex: snap.pageIndex,
      pageId: pageIdAttr,
      paragraphId,
      selectedText: snap.selectedText || '',
      isCollapsed: snap.isCollapsed,
    });
  }, [captureWordCaretSnapshot]);

  const handleOpenScannerCb = useCallback(() => {
    captureScannerCaretAnchorCb();
    setIsScannerModalOpen(true);
  }, [captureScannerCaretAnchorCb]);

  const handleInsertScanResultCb = useCallback(
    (html: string, insertMode: ScannerInsertMode) => {
      const cleanHtml = (html || '').trim();
      if (!cleanHtml) return;

      // Single Undo/Redo snapshot before modifying document
      setWordHistory((prev) => [...prev.slice(-35), wordStateRef.current]);
      setWordRedoStack([]);

      const targetPageIdx = savedWordCaretSnapshotRef.current?.pageIndex ?? 0;
      let insertedAtCaret = false;

      if (insertMode === 'merge' || insertMode === 'replace') {
        const { hostEl, range } = resolveAndRestoreWordRange(true);
        if (hostEl && range && hostEl.contains(range.startContainer)) {
          try {
            const temp = document.createElement('div');
            temp.innerHTML = cleanHtml;
            const frag = document.createDocumentFragment();
            let lastNode: Node | null = null;
            while (temp.firstChild) {
              lastNode = frag.appendChild(temp.firstChild);
            }
            if (insertMode === 'replace') {
              range.deleteContents();
            } else if (!range.collapsed) {
              range.collapse(false);
            }
            range.insertNode(frag);
            if (lastNode) {
              const afterRange = document.createRange();
              afterRange.setStartAfter(lastNode);
              afterRange.collapse(true);
              const sel = window.getSelection();
              if (sel) {
                sel.removeAllRanges();
                sel.addRange(afterRange);
              }
            }
            const nextFullHtml = collectLinkedBodyHtml();
            setWordState((prev) => ({
              ...prev,
              contentHtml: nextFullHtml,
            }));
            insertedAtCaret = true;
          } catch {
            insertedAtCaret = false;
          }
        }
      }

      if (!insertedAtCaret) {
        setWordState((prev) => {
          const existing = (prev.contentHtml || '').trim();
          const hasRealContent =
            existing
              .replace(/<[^>]+>/g, '')
              .replace(/&nbsp;/g, ' ')
              .trim().length > 0 || /<(img|table)\b/i.test(existing);
          const nextHtml =
            insertMode === 'newPage' && hasRealContent
              ? `${existing}\n${MANUAL_PAGE_BREAK_HTML}\n${cleanHtml}`
              : hasRealContent
              ? `${existing}\n${cleanHtml}`
              : cleanHtml;
          return {
            ...prev,
            contentHtml: nextHtml,
          };
        });
      }

      setMode('word');
      setLastSavedText(
        insertMode === 'newPage'
          ? 'تم إدراج المسح الضوئي في صفحة A4 جديدة ✓'
          : insertMode === 'replace'
          ? 'تم استبدال النص المحدد بنتيجة الماسح الضوئي ✓'
          : 'تم دمج محتوى الماسح الضوئي عند موضع المؤشر ✓'
      );
      window.setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2600);

      requestAnimationFrame(() => {
        requestAnimationFrame(() => {
          const targetBodyEl =
            (document.querySelector(
              `[data-word-target="body"][data-page-index="${targetPageIdx}"]`
            ) as HTMLElement | null) ||
            (document.querySelector('[data-word-target="body"]') as HTMLElement | null);
          if (targetBodyEl) {
            targetBodyEl.dispatchEvent(
              new CustomEvent('word-editor-virtual-action', {
                detail: { action: 'sync', forceRepaginate: true },
                cancelable: true,
              })
            );
          }
        });
      });
    },
    [collectLinkedBodyHtml, resolveAndRestoreWordRange]
  );
  const handleOpenLocalStorageCb = useCallback(() => openLocalDocsModal('saved'), [openLocalDocsModal]);
  const handleOpenSaveAsCb = useCallback(() => setIsSaveAsOpen(true), []);
  const handleExportDocCb = useCallback(() => exportToWordDoc(wordStateRef.current), []);
  const handleOpenPdfModalCb = useCallback(() => {
    void handleOpenPdfExportModal();
  }, [handleOpenPdfExportModal]);
  const handleOpenPrintPreviewCb = useCallback(() => wordActionsRef.current.handleOpenPrintPreview(), []);
  const handleOpenShareModalCb = useCallback(() => setIsShareModalOpen(true), []);
  const handleOpenPermissionsModalCb = useCallback(() => setIsAppPermissionsOpen(true), []);
  const handleTriggerHeaderEditCb = useCallback(() => {
    setWordState((prev) => ({ ...prev, showHeader: true }));
    setTimeout(() => {
      const headerEl = document.querySelector('[data-header-area="true"] [contenteditable="true"]') as HTMLElement | null;
      if (headerEl) {
        headerEl.setAttribute('inputmode', wordActionsRef.current.activeInputSurface === 'system_keyboard' ? 'text' : 'none');
        headerEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
        try {
          headerEl.focus({ preventScroll: true });
        } catch {
          headerEl.focus();
        }
        if (wordActionsRef.current.activeInputSurface !== 'system_keyboard') {
          wordActionsRef.current.activateCustomKeyboard({ preserveEditorFocus: true });
        }
      }
    }, 60);
  }, []);
  const handleTriggerFooterEditCb = useCallback(() => {
    setWordState((prev) => ({ ...prev, showFooter: true }));
    setTimeout(() => {
      const footerEl = document.querySelector('[data-footer-area="true"] [contenteditable="true"]') as HTMLElement | null;
      if (footerEl) {
        footerEl.setAttribute('inputmode', wordActionsRef.current.activeInputSurface === 'system_keyboard' ? 'text' : 'none');
        footerEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
        try {
          footerEl.focus({ preventScroll: true });
        } catch {
          footerEl.focus();
        }
        if (wordActionsRef.current.activeInputSurface !== 'system_keyboard') {
          wordActionsRef.current.activateCustomKeyboard({ preserveEditorFocus: true });
        }
      }
    }, 60);
  }, []);
  const handleWordTableActionCb = useCallback((action: string, value?: string) => {
    setWordLastAction({
      id: Date.now(),
      type: 'table',
      action,
      value
    });
  }, []);
  const handleWordImageActionCb = useCallback((action: string, value?: string) => {
    setWordLastAction({
      id: Date.now(),
      type: 'image',
      action,
      value
    });
  }, []);
  const handleOpenWordExcelSyncCb = useCallback(() => setIsWordExcelSyncOpen(true), []);
  const handleQuickImportAiEnhancementCb = useCallback(() => {
    void wordActionsRef.current.handleQuickImportAiEnhancement();
  }, []);
  const handleClosePlatformMiniWindowCb = useCallback((plat?: ExternalAiPlatformId) => {
    if (plat) {
      setOpenPlatformStudios((prev) => (prev[plat] ? { ...prev, [plat]: false } : prev));
      setFocusedPlatformStudio((prev) => (prev === plat ? null : prev));
      return;
    }
    setOpenPlatformStudios({ gemini: false, chatgpt: false, canva: false });
    setFocusedPlatformStudio(null);
  }, []);
  const handleOpenPlatformMiniWindowCb = useCallback(
    (plat: ExternalAiPlatformId) => {
      captureWordCaretSnapshot(true);
      setOpenPlatformStudios((prev) => (prev[plat] ? prev : { ...prev, [plat]: true }));
      setFocusedPlatformStudio(plat);
    },
    [captureWordCaretSnapshot]
  );
  const handleFocusPlatformStudioCb = useCallback((plat: ExternalAiPlatformId) => {
    setFocusedPlatformStudio(plat);
  }, []);
  const handleStudioResultChangeCb = useCallback((plat: ExternalAiPlatformId, text: string) => {
    setStudioResults((prev) => (prev[plat] === text ? prev : { ...prev, [plat]: text }));
    latestAiEnhancementRef.current = text;
  }, []);
  const handleDismissPdfSessionCb = useCallback(() => setActivePdfSessionId(null), []);
  const handleCloseWordAiPanelCb = useCallback(() => setIsWordAiModalOpen(false), []);
  const handleNewWordDocWithContentCb = useCallback((title: string, contentHtml: string) => {
    handleUpdateWordState({ title, contentHtml });
    setLastSavedText(`تم إنشاء مستند "${title}" بنجاح ✓`);
  }, [handleUpdateWordState]);
  const handleSyncExternalAiStatusCb = useCallback((msg: string) => showToast(msg, 'local'), [showToast]);
  const handleLatestAiEnhancementChangeCb = useCallback((txt: string) => {
    latestAiEnhancementRef.current = txt;
  }, []);

  const handleApplyExcelStudioResult = useCallback(
    (payload: {
      cellUpdates?: Record<string, Partial<CellData>>;
      suggestedChart?: { type: 'column' | 'pie' | 'line'; range: string; title: string };
      mode: 'cell' | 'batch' | 'chart';
    }) => {
      if (payload.mode === 'chart' && payload.suggestedChart) {
        const chartCfg = payload.suggestedChart;
        const data = extractChartDataFromRange(currentSheet, chartCfg.range);
        if (data.length === 0) {
          showToast('حدّد نطاق بيانات رقمية واضحة ثم أدرج الرسم البياني 📊', 'local');
          setIsChartModalOpen(true);
          return;
        }
        const newChart: SheetChart = {
          id: `chart_${Date.now()}`,
          type: chartCfg.type,
          title: chartCfg.title || 'مخطط بياني للبيانات',
          range: chartCfg.range,
          x: 70 + ((currentSheet.charts?.length || 0) % 4) * 35,
          y: 80 + ((currentSheet.charts?.length || 0) % 4) * 30,
          width: chartCfg.type === 'pie' ? 440 : 460,
          height: 290,
          data,
          color: chartCfg.type === 'pie' ? 'amber' : 'emerald',
        };
        handleInsertSheetChart(newChart);
        showToast('تم إدراج الرسم البياني المقترح في ورقة Excel ✓', 'local');
        return;
      }

      if (payload.cellUpdates && Object.keys(payload.cellUpdates).length > 0) {
        handleUpdateCellsBatch(payload.cellUpdates);
        const activePatch = payload.cellUpdates[selectedCell];
        if (activePatch) {
          setFormulaInput(String(activePatch.formula || activePatch.value || ''));
        }
        const count = Object.keys(payload.cellUpdates).length;
        setLastSavedText(`تم تطبيق تعديلات الذكاء الاصطناعي (${count} خلية) ✓`);
        showToast(`تم تطبيق تعديلات الذكاء الاصطناعي على (${count}) خلية مع حفظ نقطة التراجع ✓`, 'local');
      }
    },
    [currentSheet, handleInsertSheetChart, handleUpdateCellsBatch, selectedCell, showToast]
  );

  return (
    <div className={`flex flex-col h-screen w-screen overflow-hidden font-sans transition-colors ${isDarkMode ? 'bg-[#0f172a] text-slate-100 dark' : 'bg-slate-100 text-slate-900'}`} dir="rtl">
      {isFullscreen && (
        <div className="absolute top-3 left-3 z-[200] bg-slate-900/90 text-white px-3 py-1.5 rounded-full shadow-2xl flex items-center gap-2 border border-purple-500 text-xs font-bold animate-in fade-in no-print">
          <span>وضع ملء الشاشة الكامل (Fullscreen)</span>
          <button
            onClick={() => setIsFullscreen(false)}
            className="bg-purple-600 hover:bg-purple-700 text-white px-2.5 py-0.5 rounded text-[11px] font-black transition cursor-pointer"
          >
            خروج ✕
          </button>
        </div>
      )}

      {/* 1. Unified Compact Top Ribbon Bar (1.0 cm) OR Universal Top Header */}
      {!isFullscreen && isUnifiedTopBar && (
        <>
          <UnifiedTopRibbonBar
            currentTitle={mode === 'word' ? wordState.title : excelState.title}
            onSave={handleQuickSave}
            onOpen={() => setIsUnifiedDocMenuOpen(true)}
            onPrint={handleOpenPrintPreview}
            activeTab={wordActiveTab}
            onSelectTab={(tab) => {
              setWordActiveTab(tab);
            }}
            onExecCommand={handleExecCommand}
            onUndo={handleUndo}
            onRedo={handleRedo}
            canUndo={canUndo}
            canRedo={canRedo}
            onInsertTable={handleOpenTableModalCb}
            onInsertImage={handleOpenImageModalCb}
            onInsertPageBreak={() => handleAddNewPage('cursor')}
            mode={mode}
            onSelectMode={handleSwitchMode}
            onExpandFullRibbon={handleToggleUnifiedTopBar}
          />
          <DocumentMenuModal
            isOpen={isUnifiedDocMenuOpen}
            onClose={() => setIsUnifiedDocMenuOpen(false)}
            onNewDoc={handleNewDocument}
            onOpenDoc={() => handleOpenDocument(undefined, mode)}
            onTemplateDoc={() => setIsTemplatesModalOpen(true)}
            onSaveDoc={handleQuickSave}
            onSaveAsDoc={() => setIsSaveAsOpen(true)}
            onExportPdf={async () => {
            if (document.fonts?.ready) {
           await document.fonts.ready;
          }
          await new Promise<void>((resolve) => {
          requestAnimationFrame(() => requestAnimationFrame(() => resolve()));
         });
         handleOpenPrintPreview();
      }}
            onExportDocx={() => exportWordAsDocx(wordState)}
            onExportEpub={() => downloadWordAsEPUB(wordState)}
            onPrintDoc={handleOpenPrintPreview}
            onShareDoc={() => setIsShareModalOpen(true)}
          />
        </>
      )}

      {!isFullscreen && !isUnifiedTopBar && (
        <TopHeader
          mode={mode}
          onSelectMode={handleSwitchMode}
          documentTitle={mode === 'word' ? wordState.title : excelState.title}
          onTitleChange={(newTitle) => {
            if (mode === 'word') {
              setWordState((prev) => ({ ...prev, title: newTitle }));
            } else {
              commitExcelUpdate((prev) => ({ ...prev, title: newTitle }), { debounceMs: 500 });
            }
          }}
          onSave={handleQuickSave}
          onSaveAs={() => setIsSaveAsOpen(true)}
          onPrint={handleOpenPrintPreview}
          onUndo={handleUndo}
          onRedo={handleRedo}
          canUndo={canUndo}
          canRedo={canRedo}
          undoCount={undoCount}
          redoCount={redoCount}
          isAutoSaveEnabled={isAutoSaveEnabled}
          onToggleAutoSave={handleToggleAutoSave}
          autoSaveStatus={autoSaveStatus}
          lastAutoSaveTime={lastAutoSaveTime}
          lastAutoSaveTimestamp={lastAutoSaveTimestamp}
          isDarkMode={isDarkMode}
          onToggleDarkMode={() => setIsDarkMode(!isDarkMode)}
          isFocusMode={isFocusMode}
          onToggleFocusMode={() => setIsFocusMode(!isFocusMode)}
          isFullscreen={isFullscreen}
          onToggleFullscreen={() => setIsFullscreen(!isFullscreen)}
          onExportDoc={() => exportWordAsDoc(wordState)}
          onExportDocx={() => exportWordAsDocx(wordState)}
           onExportPdf={async () => {
        if (document.fonts?.ready) {
        await document.fonts.ready;
       }
        await new Promise<void>((resolve) => {
        requestAnimationFrame(() => requestAnimationFrame(() => resolve()));
      });
       handleOpenPrintPreview();
  }}
          onExportEpub={() => downloadWordAsEPUB(wordState)}
          onExportHtml={() => exportToHTML(wordState)}
          onExportTxt={() => exportToText(wordState)}
          onExportMd={() => exportToMarkdown(wordState)}
          onExportXlsx={() => mode === 'word' ? exportWordAsXlsx(wordState) : exportExcelAsXlsx(excelState.title, excelState.sheets)}
          onExportXls={() => exportExcelAsXls(excelState.title, excelState.sheets)}
          onExportCsv={() => exportToCSV(currentSheet)}
          onOpenLocalDocsModal={() => openLocalDocsModal('saved')}
          onOpenCloudStorage={() => setIsCloudStorageOpen(true)}
          onExitApp={() => setIsAndroidExitModalOpen(true)}
          onImportFile={(e) => handleImportFile(e, mode)}
          lastSavedText={lastSavedText}
          onOpenSimulator={() => {
            if (mode === 'word') {
              setIsSimulatorOpen(true);
            } else {
              setIsExcelSimulatorOpen(true);
            }
          }}
          onNewDocument={handleNewDocument}
          onOpenTemplates={handleOpenTemplatesCb}
          onOpenDocument={() => handleOpenDocument(undefined, mode)}
          onClearDocument={handleClearDocument}
          isReadMode={isReadMode}
          onToggleReadMode={() => setIsReadMode(!isReadMode)}
          onToggleFloatingWindow={handleToggleFloatingWindow}
          onShareDocument={() => setIsShareModalOpen(true)}
          onOpenPermissionsModal={() => setIsAppPermissionsOpen(true)}
          onOpenCustomWords={() => setIsCustomWordsOpen(true)}
          activeUsers={activeUsers}
          isConnected={isConnected}
          onOpenWordExcelSync={() => setIsWordExcelSyncOpen(true)}
          onOpenHyperlinkModal={handleInsertLinkCb}
          onOpenWordAi={() => handleOpenWordAi('rewrite')}
          isAutoSyncWordExcel={autoSyncWordExcel}
          isUnifiedTopBar={isUnifiedTopBar}
          onToggleUnifiedTopBar={handleToggleUnifiedTopBar}
        />
      )}

      {/* 2. Ribbon & Command Toolbar for Active Suite Mode - Floating dropdowns above workspace */}
      {!isFullscreen && !isUnifiedTopBar && (
        <div className="relative z-50 overflow-visible shrink-0 w-full">
          {mode === 'word' ? (
            <WordRibbon
            activeTab={wordActiveTab}
            onSelectTab={setWordActiveTab}
            onToggleUnifiedTopBar={handleToggleUnifiedTopBar}
            onBottomHeightChange={setWordBottomRibbonHeight}
            isBarsHidden={areBarsHidden}
            onToggleBarsHidden={handleToggleBarsHidden}
            keyboardHeight={viewportKeyboardHeight}
            docState={wordState}
            getLatestDocState={getLatestWordState}
            activeHomeMenu={centralActiveHomeMenu}
            setActiveHomeMenu={setCentralActiveHomeMenu}
            onUpdateDoc={handleUpdateWordState}
            onExecCommand={handleExecCommand}
            onUndo={handleUndo}
            onRedo={handleRedo}
            canUndo={canUndo}
            canRedo={canRedo}
            undoCount={undoCount}
            redoCount={redoCount}
            onInsertTable={handleOpenTableModalCb}
            onInsertImage={handleOpenImageModalCb}
            onInsertShape={handleInsertShapeCb}
            onInsertShapeHtml={handleInsertWordShapeHtmlCb}
            onBeforeOpenShapes={handleBeforeOpenShapesCb}
            onInsertSymbol={handleInsertSymbolCb}
            onInsertLine={handleInsertLineCb}
            onAddNewPage={handleAddNewPageCb}
            onDeletePage={handleDeleteCurrentPageCb}
            onResetTo5Pages={handleResetTo5PagesCb}
            onInsertPageBreak={handleInsertPageBreakCb}
            onInsertLink={handleInsertLinkCb}
            onOpenSimulator={handleOpenSimulatorCb}
            onOpenTemplates={handleOpenTemplatesCb}
            onNewDocument={handleNewBlankDocCb}
            onOpenDocument={handleOpenWordDocCb}
            onOpenXlsxDocument={handleOpenXlsxDocCb}
            onOpenPdfDocument={handleOpenPdfDocCb}
            onOpenScanner={handleOpenScannerCb}
            onOpenLocalStorage={handleOpenLocalStorageCb}
            onSaveDocument={handleQuickSave}
            onSaveAsDocument={handleOpenSaveAsCb}
            onExportDoc={handleExportDocCb}
            onExportPdf={handleOpenPdfModalCb}
            onPrint={handleOpenPrintPreviewCb}
            onShareDocument={handleOpenShareModalCb}
            onOpenPermissionsModal={handleOpenPermissionsModalCb}
            onTriggerHeaderEdit={handleTriggerHeaderEditCb}
            onTriggerFooterEdit={handleTriggerFooterEditCb}
            onTableAction={handleWordTableActionCb}
            onImageAction={handleWordImageActionCb}
            isTableActive={isTableActive}
            activeTableState={activeTableFormatState}
            isImageActive={isImageActive}
            activeImageState={activeImageFormatState}
            onOpenWordExcelSync={handleOpenWordExcelSyncCb}
            onOpenWordAi={handleOpenWordAi}
            onQuickImportAiEnhancement={handleQuickImportAiEnhancementCb}
            onQuickInsertSyncSummary={handleQuickInsertSyncSummary}
            onApplyAiSuggestion={handleApplyAiSuggestion}
            onOpenPlatformMiniWindow={handleOpenPlatformMiniWindowCb}
            onClosePlatformMiniWindow={handleClosePlatformMiniWindowCb}
            openPlatformStudios={openPlatformStudios}
            isPlatformMiniWindowOpen={isPlatformMiniWindowOpen}
            platformMiniWindowId={platformMiniWindowId}
          />
          ) : (
          <ExcelRibbon
            activeTab={excelActiveTab}
            onSelectTab={setExcelActiveTab}
            selectedCell={selectedCell}
            selectedCellData={currentSheet.data[selectedCell]}
            onUpdateSelectedCell={handleUpdateSelectedCell}
            formulaInput={formulaInput}
            onFormulaInputChange={setFormulaInput}
            onFormulaInputSubmit={handleFormulaInputSubmit}
            onInsertFormula={handleInsertFormula}
            onFreezePanes={handleFreezePanes}
            onInsertRow={handleInsertRow}
            onDeleteRow={handleDeleteRow}
            onInsertCol={handleInsertCol}
            onDeleteCol={handleDeleteCol}
            onClearCell={() => handleUpdateSelectedCell({ value: '', formula: undefined })}
            onExportXlsx={() => exportToExcelXLSX(excelState)}
            onExportCsv={() => setIsCsvModalOpen(true)}
            onExportPdf={handleOpenPdfExportModal}
            onPrint={handleOpenPrintPreview}
            onSaveDocument={handleQuickSave}
            onSaveAsDocument={() => setIsSaveAsOpen(true)}
            onShareDocument={() => setIsShareModalOpen(true)}
            onOpenPermissionsModal={() => setIsAppPermissionsOpen(true)}
            activeSheet={currentSheet}
            onOpenSimulator={() => setIsExcelSimulatorOpen(true)}
            onApplyTableStyle={handleApplyTableStyle}
            onSortColumn={handleSortColumn}
            onInsertImage={handleInsertExcelImage}
            selectedRange={selectedRange}
            onMergeCells={handleMergeCells}
            onUnmergeCells={handleUnmergeCells}
            isCurrentMerged={isCurrentMerged}
            onOpenChartModal={() => setIsChartModalOpen(true)}
            onInsertChart={handleQuickInsertChart}
            onOpenExcelTemplates={() => setIsTemplatesModalOpen(true)}
            onNewDocument={handleNewDocument}
            onNewBlankWorkbook={handleCreateBlankExcelWorkbook}
            onOpenDocument={() => handleOpenDocument(undefined, 'excel')}
            onOpenXlsxDocument={() => handleOpenDocument('.xlsx,.xls,.csv', 'excel')}
            onOpenPdfDocument={() => handleOpenDocument('.pdf', 'excel')}
            onOpenLocalStorage={() => openLocalDocsModal('saved')}
            onUndo={handleUndo}
            onRedo={handleRedo}
            canUndo={canUndo}
            canRedo={canRedo}
            undoCount={undoCount}
            redoCount={redoCount}
            copiedFormat={copiedExcelFormat}
            onCopyFormat={() => handleCopyExcelFormat()}
            onPasteFormat={() => handlePasteExcelFormat()}
            onAutoSum={handleExcelAutoSum}
            onOpenImageModal={() => setIsImageModalOpen(true)}
            onOpenWordExcelSync={() => setIsWordExcelSyncOpen(true)}
            isBarsHidden={areBarsHidden}
            onToggleBarsHidden={handleToggleBarsHidden}
            suppressSystemKeyboard={suppressSystemKeyboard}
            keyboardHeight={viewportKeyboardHeight}
            onBottomHeightChange={setExcelBottomRibbonHeight}
            onOpenPlatformMiniWindow={handleOpenPlatformMiniWindowCb}
            onClosePlatformMiniWindow={handleClosePlatformMiniWindowCb}
            openPlatformStudios={openPlatformStudios}
            isPlatformMiniWindowOpen={isPlatformMiniWindowOpen}
            platformMiniWindowId={platformMiniWindowId}
          />
        )}
      </div>
      )}

      {/* 3. Main Workspace Area */}
      <main className="flex-1 flex overflow-hidden relative z-10">
        {mode === 'word' ? (
          <WordEditor
            docState={wordState}
            onUpdateContent={handleWordUpdateContent}
            editorRef={wordEditorRef}
            onUpdateDoc={handleUpdateWordState}
            lastAction={wordLastAction}
            activeTarget={wordActiveTarget}
            onTargetFocus={handleWordTargetFocus}
            isDarkMode={isDarkMode}
            isReadMode={isReadMode}
            onToggleReadMode={() => setIsReadMode((r) => !r)}
            suppressSystemKeyboard={suppressSystemKeyboard}
            onAddNewPage={handleAddNewPageCb}
            onInsertPageBreak={handleInsertPageBreakCb}
            onUndo={handleUndo}
            onRedo={handleRedo}
            canUndo={canUndo}
            canRedo={canRedo}
            onExecCommand={handleExecCommand}
            onSelectTable={handleWordSelectTable}
            onActiveTableStateChange={setActiveTableFormatState}
            onSelectImage={handleWordSelectImage}
            onActiveImageStateChange={setActiveImageFormatState}
            activePdfSessionId={activePdfSessionId}
            onAppendPdfRecoveredHtml={handleAppendPdfRecoveredHtml}
            onDismissPdfSession={handleDismissPdfSessionCb}
            isAiPanelOpen={isWordAiModalOpen}
            aiPanelTab={wordAiPanelTab}
            aiPanelPreset={wordAiPanelPreset}
            aiPanelTriggerSeq={wordAiTriggerSeq}
            onCloseAiPanel={handleCloseWordAiPanelCb}
            onApplyAiText={handleApplyAiText}
            onNewDocumentWithContent={handleNewWordDocWithContentCb}
            onSyncExternalAiStatus={handleSyncExternalAiStatusCb}
            savedSelectedText={savedAiSelectedText}
            hasActiveSelectionOrParagraph={hasSavedWordSelectionOrPara}
            onRestoreWordCaret={handleRestoreWordCaret}
            openPlatformStudios={openPlatformStudios}
            focusedPlatformStudio={focusedPlatformStudio}
            studioResults={studioResults}
            onFocusPlatformStudio={handleFocusPlatformStudioCb}
            onStudioResultChange={handleStudioResultChangeCb}
            isPlatformMiniWindowOpen={isPlatformMiniWindowOpen}
            platformMiniWindowId={platformMiniWindowId}
            onOpenPlatformMiniWindow={handleOpenPlatformMiniWindowCb}
            onClosePlatformMiniWindow={handleClosePlatformMiniWindowCb}
            sharedExternalAiResult={sharedExternalAiResult}
            onSharedExternalAiResultChange={setSharedExternalAiResult}
            onLatestAiEnhancementChange={handleLatestAiEnhancementChangeCb}
            onOpenHyperlinkModal={handleOpenHyperlinkModal}
            onNavigateHyperlink={handleNavigateHyperlink}
            onBeforeWordMutate={pushSingleWordHyperlinkUndo}
          />
        ) : (
          <div
            ref={excelWorkspaceContainerRef}
            className="flex-1 flex flex-col overflow-hidden relative min-w-0 min-h-0"
            dir="rtl"
          >
            {(['gemini', 'chatgpt', 'canva'] as ExternalAiPlatformId[])
              .filter((plat) => Boolean(openPlatformStudios[plat]))
              .map((plat) => (
                <PlatformMiniWindow
                  key={`excel-studio-${plat}`}
                  isOpen={true}
                  platform={plat}
                  editorMode="excel"
                  isFocused={
                    focusedPlatformStudio === plat ||
                    (!focusedPlatformStudio && platformMiniWindowId === plat)
                  }
                  onFocus={() => handleFocusPlatformStudioCb(plat)}
                  onClose={() => handleClosePlatformMiniWindowCb(plat)}
                  sourceText=""
                  documentText=""
                  documentTitle={excelState.title}
                  onApplyText={() => {}}
                  excelSheet={currentSheet}
                  selectedCell={selectedCell}
                  selectedRange={selectedRange}
                  onApplyExcelResult={handleApplyExcelStudioResult}
                  onUndo={handleUndo}
                  canUndo={canUndo}
                  onSyncStatus={handleSyncExternalAiStatusCb}
                  resultText={studioResults[plat] || ''}
                  onResultTextChange={(val) => handleStudioResultChangeCb(plat, val)}
                  containerRef={excelWorkspaceContainerRef}
                  isDark={isDarkMode}
                />
              ))}
            <ExcelGrid
              sheet={currentSheet}
              sheets={excelState.sheets}
              activeSheetId={excelState.activeSheetId}
              onSelectSheet={(id) => commitExcelUpdate((prev) => ({ ...prev, activeSheetId: id }), { recordHistory: false })}
              onAddSheet={handleAddSheet}
              onRenameSheet={handleRenameSheet}
              selectedCell={selectedCell}
              onSelectCell={setSelectedCell}
              selectedRange={selectedRange}
              onSelectRange={setSelectedRange}
              onMergeCells={handleMergeCells}
              onUnmergeCells={handleUnmergeCells}
              isCurrentMerged={isCurrentMerged}
              isDarkMode={isDarkMode}
              onUpdateCell={handleUpdateCell}
              onUpdateCellsBatch={handleUpdateCellsBatch}
              onCellDoubleClick={(cellAddr) => {
                setSelectedCell(cellAddr);
                const cell = currentSheet.data[cellAddr];
                setInlineCellValue(cell?.formula || cell?.value || '');
                setIsCellEditing(true);
              }}
              isEditing={isCellEditing}
              setIsEditing={setIsCellEditing}
              inlineValue={inlineCellValue}
              setInlineValue={setInlineCellValue}
              onCommitInlineEdit={handleCommitInlineEdit}
              zoom={excelState.zoom ?? 100}
              onZoomChange={(newZoom) => commitExcelUpdate((prev) => ({ ...prev, zoom: newZoom }), { recordHistory: false })}
              onUpdateColWidth={handleUpdateColWidth}
              onUpdateRowHeight={handleUpdateRowHeight}
              onUpdateSheetImages={handleUpdateSheetImages}
              onUpdateSheetCharts={handleUpdateSheetCharts}
              onOpenChartModal={() => setIsChartModalOpen(true)}
              onInsertChart={handleQuickInsertChart}
              onUndo={handleUndo}
              onRedo={handleRedo}
              canUndo={canUndo}
              canRedo={canRedo}
              copiedFormat={copiedExcelFormat}
              onCopyFormat={handleCopyExcelFormat}
              onPasteFormat={handlePasteExcelFormat}
              onOpenImageModal={() => setIsImageModalOpen(true)}
              suppressSystemKeyboard={suppressSystemKeyboard}
            />
          </div>
        )}
      </main>

      {/* 5. Bottom Status Bar with Android Touch Modifier Keys (CTRL, ALT, SHIFT) & Zoom */}
      <BottomStatusBarWithModifiers
        mode={mode}
        zoom={mode === 'word' ? wordState.zoom : (excelState.zoom ?? 100)}
        onZoomChange={(newZoom) => {
          if (mode === 'word') {
            handleUpdateWordState({ zoom: newZoom });
          } else {
            commitExcelUpdate((prev) => ({ ...prev, zoom: newZoom }), { recordHistory: false });
          }
        }}
        onExecuteShortcut={handleShortcutAction}
        statusText={
          !isAutoSaveEnabled
            ? 'الحفظ التلقائي متوقف'
            : autoSaveStatus === 'saving'
            ? 'جاري الحفظ...'
            : lastAutoSaveTime
            ? `محفوظ ✓ ${lastAutoSaveTime}`
            : 'محفوظ ✓'
        }
        wordCount={wordCount}
        charCount={charCount}
        pageCount={unifiedWordPagesCount}
        selectedCell={selectedCell}
        sheets={excelState.sheets}
        activeSheetId={excelState.activeSheetId}
        onSelectSheet={(id) => commitExcelUpdate((prev) => ({ ...prev, activeSheetId: id }), { recordHistory: false })}
        onAddSheet={handleAddSheet}
        onRenameSheet={handleRenameSheet}
        isKeyboardOpen={isShortcutsModalOpen}
        onToggleKeyboard={() => setIsShortcutsModalOpen((prev) => !prev)}
        viewMode={wordState.isReadingMode ? 'reading' : (wordState.viewLayoutMode === 'continuous' ? 'web' : 'page')}
        onViewModeChange={(newViewMode) => {
          if (newViewMode === 'reading') {
            handleUpdateWordState({ isReadingMode: true });
          } else if (newViewMode === 'web') {
            const mergedHtml = mergeLinkedFlowHtml(wordState.contentHtml || '');
            handleUpdateWordState({ isReadingMode: false, viewLayoutMode: 'continuous', showPageBreaks: false, contentHtml: mergedHtml });
          } else {
            handleUpdateWordState({ isReadingMode: false, viewLayoutMode: 'paginated', showPageBreaks: true });
          }
        }}
        isReadingMode={wordState.isReadingMode}
        onToggleReadingMode={() => handleUpdateWordState({ isReadingMode: !wordState.isReadingMode })}
        onOpenStorageManager={() => openLocalDocsModal('saved')}
        isBarsHidden={areBarsHidden}
        onToggleBarsHidden={handleToggleBarsHidden}
        isCustomKeyboardOpen={isCustomKeyboardVisible}
        onToggleCustomKeyboard={toggleCustomKeyboard}
        onActivateSystemKeyboard={() => activateSystemKeyboard()}
        activeInputSurface={activeInputSurface}
        keyboardHeight={viewportKeyboardHeight}
        isDarkMode={isDarkMode}
        onInsertShapeHtml={handleInsertWordShapeHtmlCb}
        onBeforeOpenShapes={handleBeforeOpenShapesCb}
        onKeyboardLayoutModeChange={setCustomKeyboardLayoutMode}
        onKeyboardStripHeightChange={setCustomKeyboardStripHeight}
      />
      {!isFullscreen && !isUnifiedTopBar && !areBarsHidden && (mode === 'word' ? wordBottomRibbonHeight : excelBottomRibbonHeight) > 0 && (
        <div
          aria-hidden="true"
          className="shrink-0 w-full no-print"
          style={{ height: `${mode === 'word' ? wordBottomRibbonHeight : excelBottomRibbonHeight}px` }}
        />
      )}
      {!isFullscreen && isCustomKeyboardVisible && customKeyboardLayoutMode === 'docked' && (
        <div
          aria-hidden="true"
          className="shrink-0 w-full no-print"
          style={{ height: `${customKeyboardStripHeight > 0 ? customKeyboardStripHeight : 268}px` }}
        />
      )}
      {!isFullscreen && (
        <div
          aria-hidden="true"
          className="shrink-0 w-full no-print"
          style={{ height: '1.0cm', minHeight: '38px' }}
        />
      )}

      {/* 6. Comprehensive Word & Document Simulator Modal */}
      <DocumentSimulatorModal
        isOpen={isSimulatorOpen}
        onClose={() => setIsSimulatorOpen(false)}
        docState={wordState}
        onUpdateDoc={handleUpdateWordState}
        onSave={() => {
          localStorage.setItem('office_word_state', JSON.stringify(wordState));
          setLastSavedText('تم الحفظ ✓');
        }}
        onPrint={handleTriggerDirectPrint}
        onExportDoc={() => exportToWordDoc(wordState)}
        onExportPdf={() =>
          exportWordAsPdf(wordState, buildUnifiedWordPdfOptions(wordState, { pdfStandard: 'standard' }))
        }
        onExportHtml={() => exportToHTML(wordState)}
        onExportTxt={() => exportToText(wordState)}
      />

      {/* 7. Comprehensive Excel Simulator & Table/Cell Control Modal */}
      <ExcelSimulatorModal
        isOpen={isExcelSimulatorOpen}
        onClose={() => setIsExcelSimulatorOpen(false)}
        excelState={excelState}
        onUpdateExcelState={(updater) => commitExcelUpdate(updater)}
        activeSheet={currentSheet}
        selectedCell={selectedCell}
        onSelectCell={setSelectedCell}
        onUpdateCell={handleUpdateCell}
        onInsertRow={handleInsertRow}
        onDeleteRow={handleDeleteRow}
        onInsertCol={handleInsertCol}
        onDeleteCol={handleDeleteCol}
        onFreezePanes={handleFreezePanes}
        onExportXlsx={() => exportToExcelXLSX(excelState)}
        onExportCsv={() => exportToCSV(currentSheet)}
        onPrint={handleTriggerDirectPrint}
      />

      {/* Interactive Excel Chart Generator Modal (Recharts) */}
      <ExcelChartModal
        isOpen={isChartModalOpen}
        onClose={() => setIsChartModalOpen(false)}
        sheet={currentSheet}
        selectedRange={selectedRange}
        selectedCell={selectedCell}
        onInsertChart={handleInsertSheetChart}
        onInjectSampleData={handleInjectSampleChartData}
      />

      {/* 8. Save As & Format Export Modal (.docx, .doc, .xlsx, .xls, .pdf, etc.) */}
      <SaveAsModal
        isOpen={isSaveAsOpen}
        onClose={() => setIsSaveAsOpen(false)}
        mode={mode}
        wordState={wordState}
        excelState={{
          title: excelState.title,
          sheets: excelState.sheets,
          activeSheetId: excelState.activeSheetId,
        }}
        onUpdateTitle={(newTitle) => {
          if (mode === 'word') {
            setWordState((prev) => ({ ...prev, title: newTitle }));
          } else {
            commitExcelUpdate((prev) => ({ ...prev, title: newTitle }));
          }
        }}
        onQuickSave={handleQuickSave}
        onOpenPrintPreview={handleOpenPrintPreview}
      />

      {/* Advanced CSV Export Modal */}
      {/* New Document Modal Wizard (إنشاء مستند جديد خالي / أندرويد + الويب التقدمي) */}
      <NewDocumentModal
        isOpen={isNewDocumentModalOpen}
        onClose={() => setIsNewDocumentModalOpen(false)}
        currentMode={mode}
        hasUnsavedChanges={hasUnsavedChanges}
        onSaveCurrentDocument={handleQuickSave}
        onCreateWordDoc={handleCreateWordDocFromModal}
        onCreateExcelDoc={handleCreateExcelDocFromModal}
      />

      <CsvExportModal
        isOpen={isCsvModalOpen}
        onClose={() => setIsCsvModalOpen(false)}
        excelState={excelState}
        activeSheet={currentSheet}
      />

      {/* 9. Direct PDF Export Modal with Page Settings (Margins, Orientation, Paper Size) */}
      <PdfExportModal
        isOpen={isPdfModalOpen}
        onClose={() => setIsPdfModalOpen(false)}
        documentTitle={(mode === 'word' ? wordState.title : excelState.title).replace(/\.[^/.]+$/, '')}
        type={mode}
        onExport={handleExportPdfWithOptions}
        onPrintDirect={handleTriggerDirectPrint}
        wordState={mode === 'word' ? wordState : undefined}
        activeSheet={mode === 'excel' ? currentSheet : undefined}
      />

      {/* 10. Print Preview Modal (معاينة قبل الطباعة مع تعديل الهوامش وحجم الورق والاتجاه فورياً) */}
      <PrintPreviewModal
        isOpen={isPrintPreviewOpen}
        mode={mode}
        wordState={wordState}
        onUpdateWordState={handleUpdateWordState}
        activeSheet={currentSheet}
        excelTitle={excelState.title}
        onClose={() => setIsPrintPreviewOpen(false)}
        onExportPdf={handleExportPdfWithOptions}
        onShareDocument={() => setIsShareModalOpen(true)}
        onToast={showToast}
      />

      {/* Image Insert & Formatting Modal */}
      <ImageInsertModal
        isOpen={isImageModalOpen}
        onClose={() => setIsImageModalOpen(false)}
        onInsertImageHtml={handleInsertWordImageHtml}
        mode={mode}
        onInsertExcelImage={handleInsertExcelImagePayload}
      />

      {/* Professional Document & Spreadsheet Template Library Modal */}
      <TemplateLibraryModal
        isOpen={isTemplatesModalOpen}
        onClose={() => setIsTemplatesModalOpen(false)}
        onSelectTemplate={handleSelectTemplate}
        currentWordState={mode === 'word' ? wordState : undefined}
        onImportCanvaFile={() => {
          setIsTemplatesModalOpen(false);
          handleOpenDocument('.pdf,.txt,.docx,.doc,.html,.htm', 'word');
        }}
        onCreateFromPastedContent={(title, contentHtml) => {
          handleCreateWordDocFromModal({
            title,
            paperSize: 'A4',
            orientation: 'portrait',
            fontFamily: "'Amiri', 'Traditional Arabic', serif",
            fontSize: 14,
            margins: 'narrow',
            customMargins: { top: 1.27, bottom: 1.27, left: 1.27, right: 1.27 },
            lineSpacing: 1.65,
            direction: 'rtl',
            textAlign: 'right',
            pageBgColor: '#ffffff',
            contentHtml,
          });
        }}
      />

      {/* Vocalized Custom Words & Diacritics Manager Modal */}
      {isCustomWordsOpen && (
        <CustomWordsManager
          isModal={true}
          onClose={() => setIsCustomWordsOpen(false)}
          onInsertWord={(word) => {
            handleExecCommand('insertHTML', word + '&nbsp;');
            setLastSavedText(`تم إدراج المصطلح المشكّل: ${word} ✓`);
            setTimeout(() => setLastSavedText('محفوظ تلقائياً'), 2000);
          }}
        />
      )}

      {/* Document Scanner & Offline/Cloud OCR Modal */}
      <DocumentScannerModal
        isOpen={isScannerModalOpen}
        onClose={() => setIsScannerModalOpen(false)}
        isDarkMode={isDarkMode}
        caretAnchor={scannerCaretAnchor}
        onCaptureAnchor={captureScannerCaretAnchorCb}
        onInsertScan={handleInsertScanResultCb}
      />

      {/* Local Storage Documents Manager Modal */}
      <LocalDocumentsModal
        isOpen={isLocalDocsModalOpen}
        onClose={() => setIsLocalDocsModalOpen(false)}
        activeMode={mode}
        currentWordState={wordState}
        currentExcelState={excelState}
        onLoadWordDoc={(doc, openAsReadMode) => {
          const preservedHtml =
            doc?.contentHtml && doc.contentHtml.trim()
              ? doc.contentHtml
              : initialWordDocument.contentHtml;
          setWordHistory((prev) => [...prev.slice(-35), wordStateRef.current]);
          setWordRedoStack([]);
          setWordState((prev) =>
            mergeImportedWordState(prev, doc?.title || prev.title, {
              ...(doc || {}),
              contentHtml: preservedHtml,
            })
          );
          setMode('word');
          if (openAsReadMode) {
            setIsReadMode(true);
            setIsPdfPreviewReaderOpen(true);
          } else {
            setIsReadMode(false);
          }
        }}
        onLoadExcelDoc={(excel, openAsReadMode) => {
          commitExcelUpdate(
            (prev) => ({
              ...prev,
              title: excel.title || prev.title,
              sheets: excel.sheets?.length ? excel.sheets : prev.sheets,
              activeSheetId: excel.sheets?.[0]?.id || prev.activeSheetId,
            }),
            { recordHistory: true }
          );
          setMode('excel');
          if (openAsReadMode) {
            setIsReadMode(true);
            setIsPdfPreviewReaderOpen(true);
          } else {
            setIsReadMode(false);
          }
        }}
        onSaveCurrentToLocal={handleQuickSave}
        onUpdateTitle={(newTitle) => {
          if (mode === 'word') {
            setWordState((prev) => ({ ...prev, title: newTitle }));
          } else {
            commitExcelUpdate((prev) => ({ ...prev, title: newTitle }));
          }
        }}
        initialTab={localDocsInitialTab}
        onImportDeviceFile={(file) => importLoadedFile(file, mode)}
        onOpenDevicePicker={(accept, preferredMode) => handleOpenDocument(accept, preferredMode || mode)}
      />

      {/* PDF Preview & Reader Modal */}
      <PdfPreviewModal
        isOpen={isPdfPreviewReaderOpen}
        onClose={() => {
          setIsPdfPreviewReaderOpen(false);
          if (isReadMode) setIsReadMode(false);
        }}
        documentTitle={(mode === 'word' ? wordState.title : excelState.title).replace(/\.[^/.]+$/, '')}
        mode={mode}
        wordState={wordState}
        excelSheets={[currentSheet, ...excelState.sheets.filter((s) => s.id !== currentSheet?.id)].filter(Boolean)}
        onSwitchToEditMode={() => {
          setIsPdfPreviewReaderOpen(false);
          setIsReadMode(false);
          setMode(mode);
          setLastSavedText('تم التبديل إلى وضع التحرير الكامل ✓');
        }}
      />

      {/* Android Open Intent Choice Modal (تخيير فتح المستند بين الاستعراض أو التحرير الكامل) */}
      <AndroidOpenIntentModal
        isOpen={intentModalState.isOpen}
        onClose={() => setIntentModalState((prev) => ({ ...prev, isOpen: false }))}
        fileName={intentModalState.fileName}
        fileSize={intentModalState.fileSize}
        mode={intentModalState.mode}
        onChooseReadMode={() => handleApplyIntentChoice('read')}
        onChooseEditMode={() => handleApplyIntentChoice('edit')}
      />

      {/* App Permissions & Storage Settings Modal */}
      <AppPermissionsModal
        isOpen={isAppPermissionsOpen}
        onClose={() => setIsAppPermissionsOpen(false)}
        onToast={showToast}
      />

      {/* Share Document Modal (واتساب، بلوتوث، وتطبيقات النظام ومسار أندرويد المعتمد) */}
      <ShareDocumentModal
        isOpen={isShareModalOpen}
        onClose={() => setIsShareModalOpen(false)}
        mode={mode}
        wordState={wordState}
        excelState={excelState}
        activeSheet={currentSheet}
        onToast={showToast}
      />

      {/* Insert Table Modal with Dimension Picker Grid */}
      <InsertTableModal
        isOpen={isTableModalOpen}
        onClose={() => setIsTableModalOpen(false)}
        onInsert={handleInsertTable}
      />

      {/* Advanced Document Statistics Dashboard Modal */}
      <DocumentStatsModal
        isOpen={isStatsModalOpen}
        onClose={() => setIsStatsModalOpen(false)}
        title={wordState.title}
        contentHtml={wordState.contentHtml}
      />

      {/* Enhanced Full-Screen Focus Mode Modal */}
      <WordFocusModeModal
        isOpen={isFocusMode}
        onClose={() => setIsFocusMode(false)}
        wordState={wordState}
        onUpdateContent={(html) => handleUpdateWordState({ contentHtml: html })}
        onUpdateSettings={(settings) => handleUpdateWordState(settings)}
      />

      {/* Cloud Storage Firestore Management Modal */}
      <CloudStorageModal
        isOpen={isCloudStorageOpen}
        onClose={() => setIsCloudStorageOpen(false)}
        activeMode={mode}
        currentWordState={wordState}
        currentExcelState={excelState}
        onLoadWordDoc={(doc) => {
          setWordState(doc);
          setMode('word');
        }}
        onLoadExcelDoc={(excel) => {
          commitExcelUpdate(() => excel, { recordHistory: true });
          setMode('excel');
        }}
        onShowToast={showToast}
      />

      {/* Keyboard Shortcuts, Smart Symbols & Text Functions Modal */}
      <KeyboardShortcutsModal
        isOpen={isShortcutsModalOpen}
        onClose={() => setIsShortcutsModalOpen(false)}
        onInsertText={(txt) => {
          if (mode === 'word') {
            handleExecCommand('insertText', txt);
          }
        }}
        mode={mode}
      />

      {/* Word <-> Excel Link & Sync Executive Summary Modal */}
      <WordExcelSyncModal
        isOpen={isWordExcelSyncOpen}
        onClose={() => setIsWordExcelSyncOpen(false)}
        mode={mode}
        wordState={wordState}
        excelState={excelState}
        autoSyncEnabled={autoSyncWordExcel}
        onToggleAutoSync={handleToggleAutoSyncWordExcel}
        onInsertOrUpdateSummaryInWord={handleInsertOrUpdateSummaryInWord}
        onSyncWordToExcelSheet={handleSyncWordToExcelSheet}
        onSwitchMode={handleSwitchMode}
        onOpenHyperlinkModal={handleInsertLinkCb}
      />

      {/* Android Exit & Unsaved Changes Confirmation Modal (حفظ التغييرات / تجاهل / إلغاء) */}
      <AndroidExitConfirmationModal
        isOpen={isAndroidExitModalOpen}
        onClose={() => setIsAndroidExitModalOpen(false)}
        hasUnsavedChanges={hasUnsavedChanges}
        documentTitle={mode === 'word' ? wordState.title : excelState.title}
        mode={mode}
        wordCount={wordCount}
        lastSavedText={lastSavedText}
        onSaveAndExit={async () => {
          await handleQuickSave();
          const savedFp = computeDocumentFingerprint(mode, wordStateRef.current, excelStateRef.current);
          markCleanExit(savedFp);
          setSavedDocFingerprint(savedFp);
          setIsAndroidExitModalOpen(false);
        }}
        onDiscardAndExit={async () => {
          markCleanExit();
          await clearRecoverySnapshot();
          setIsAndroidExitModalOpen(false);
          showToast('تم تجاهل التعديلات غير المحفوظة', 'local');
        }}
      />

      {/* Crash / Force-Close Session Recovery Modal */}
      <CrashRecoveryModal
        isOpen={isCrashRecoveryOpen}
        snapshot={crashRecoverySnapshot}
        onRestore={() => {
          if (crashRecoverySnapshot) {
            setWordState(crashRecoverySnapshot.wordState);
            commitExcelUpdate(() => crashRecoverySnapshot.excelState, { recordHistory: false });
            setMode(crashRecoverySnapshot.mode || 'word');
            if (crashRecoverySnapshot.savedFingerprint) {
              setSavedDocFingerprint(crashRecoverySnapshot.savedFingerprint);
              persistSavedFingerprint(crashRecoverySnapshot.savedFingerprint);
            }
            setIsCrashRecoveryOpen(false);
            setLastSavedText('تمت استعادة الجلسة والتعديلات بنجاح ✓');
            showToast('تمت استعادة المستند والتعديلات غير المحفوظة بنجاح', 'local');
          }
        }}
        onDiscard={() => {
          setIsCrashRecoveryOpen(false);
          void clearRecoverySnapshot();
          markSessionActive();
        }}
      />



      {/* Elegantly Designed Floating Toast Notification for Auto/Manual Save */}
      {toastInfo.show && (
        <div className="fixed bottom-16 left-1/2 -translate-x-1/2 z-50 pointer-events-none">
          <div className="bg-slate-900/95 backdrop-blur-md border border-emerald-500/60 text-white px-4 py-2.5 rounded-2xl shadow-2xl flex items-center gap-3 text-xs pointer-events-auto transition-all transform animate-fade-in">
            <div className="w-7 h-7 rounded-xl bg-emerald-500/20 text-emerald-400 flex items-center justify-center shrink-0">
              <CheckCircle2 className="w-4 h-4" />
            </div>
            <div>
              <div className="font-bold text-emerald-200 flex items-center gap-1.5">
                <span>{toastInfo.message}</span>
                <span className="text-[10px] bg-emerald-600/30 text-emerald-300 px-1.5 py-0.2 rounded-full font-mono">
                  تم بنجاح ✓
                </span>
              </div>
              <div className="text-[10px] text-slate-300 flex items-center gap-3 mt-0.5 font-mono">
                {(toastInfo.location === 'local' || toastInfo.location === 'both') && (
                  <span className="flex items-center gap-1 text-blue-300">
                    <HardDrive className="w-3 h-3" /> Local Storage (التخزين المحلي)
                  </span>
                )}
                {(toastInfo.location === 'cloud' || toastInfo.location === 'both') && (
                  <span className="flex items-center gap-1 text-teal-300">
                    <Cloud className="w-3 h-3" /> Cloud Storage (السحابة)
                  </span>
                )}
              </div>
            </div>
            <button
              onClick={() => setToastInfo((prev) => ({ ...prev, show: false }))}
              className="p-1 rounded-lg hover:bg-slate-800 text-slate-400 hover:text-white transition ml-2 cursor-pointer"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>
      )}

      {/* Floating Offline Mode Status Banner */}
      <OfflineModeBanner onOpenDetails={() => setIsOfflineModalOpen(true)} />

      {/* Offline Mode Details and Management Modal */}
      <OfflineModeModal
        isOpen={isOfflineModalOpen}
        onClose={() => setIsOfflineModalOpen(false)}
        onSyncNow={() => setIsCloudStorageOpen(true)}
      />

      {/* In-App Confirmation Modal (Replaces window.confirm cleanly for Web/APK) */}
      {pendingConfirmDialog && (
        <div className="fixed inset-0 z-[270] bg-black/65 backdrop-blur-xs flex items-center justify-center p-4" dir="rtl">
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-2xl max-w-sm w-full p-5 shadow-2xl">
            <h3 className="text-sm font-bold text-slate-900 dark:text-white mb-2">
              {pendingConfirmDialog.title}
            </h3>
            <p className="text-xs text-slate-600 dark:text-slate-300 leading-relaxed mb-4">
              {pendingConfirmDialog.message}
            </p>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => {
                  const fn = pendingConfirmDialog.onConfirm;
                  setPendingConfirmDialog(null);
                  fn();
                }}
                className="flex-1 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold transition cursor-pointer"
              >
                {pendingConfirmDialog.confirmLabel}
              </button>
              <button
                type="button"
                onClick={() => setPendingConfirmDialog(null)}
                className="flex-1 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 text-xs font-bold transition cursor-pointer"
              >
                إلغاء
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Unified Desktop-Word Hyperlink Modal (Web / Word / Excel / Canva / Internal Bookmarks) */}
      <HyperlinkModal
        isOpen={hyperlinkModalState.isOpen}
        onClose={() => setHyperlinkModalState((prev) => ({ ...prev, isOpen: false }))}
        initialData={hyperlinkModalState.initialData}
        wordState={wordState}
        excelState={excelState}
        onSaveLink={handleSaveHyperlink}
        onRemoveLink={handleRemoveHyperlink}
        onOpenLink={handleNavigateHyperlink}
        onCopyLink={(copiedUrl) => {
          navigator.clipboard?.writeText(copiedUrl).catch(() => {});
          showToast('تم نسخ عنوان الرابط إلى الحافظة ✓', 'local');
        }}
      />

    </div>
  );
}
