import React, { useState, useEffect, useMemo } from 'react';
import {
  Link2,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  Sparkles,
  X,
  Check,
  Trash2,
  Copy,
  Bookmark,
  FolderOpen,
  ShieldAlert,
  Search,
  RefreshCw,
  Globe,
  FileCode2,
} from 'lucide-react';
import type { ExcelState, WordDocumentState } from '../../types';
import {
  type WordHyperlinkData,
  type WordHyperlinkType,
  type InternalDocumentBookmark,
  sanitizeHyperlinkUrl,
  resolveHyperlinkSyncState,
  extractInternalBookmarksFromPages,
  splitPagesPreserveBreaks,
  getHyperlinkTypeLabelAr,
  getHyperlinkSyncLabelAr,
} from '../../utils/paperDimensions';

export interface SavedDocLinkTarget {
  id: string;
  name: string;
  type: 'word' | 'excel' | 'file';
  source: 'active' | 'local' | 'cloud';
  url: string;
  sheetName?: string;
}

interface HyperlinkModalProps {
  isOpen: boolean;
  onClose: () => void;
  initialData?: Partial<WordHyperlinkData> & { isEditing?: boolean };
  wordState?: WordDocumentState;
  excelState?: ExcelState;
  onSaveLink: (data: WordHyperlinkData, isEditing: boolean) => void;
  onRemoveLink?: () => void;
  onOpenLink?: (data: WordHyperlinkData) => void;
  onCopyLink?: (url: string) => void;
  onBrowseLocalFiles?: () => Promise<SavedDocLinkTarget[]> | SavedDocLinkTarget[];
}

const CATEGORY_TABS: Array<{
  id: WordHyperlinkType;
  label: string;
  icon: React.FC<{ className?: string }>;
  accent: string;
}> = [
  { id: 'web', label: 'رابط ويب', icon: Globe, accent: 'text-blue-600' },
  { id: 'word', label: 'مستند Word', icon: FileText, accent: 'text-indigo-600' },
  { id: 'excel', label: 'جدول Excel', icon: FileSpreadsheet, accent: 'text-emerald-600' },
  { id: 'canva', label: 'Canva / تطبيق', icon: Sparkles, accent: 'text-purple-600' },
  { id: 'internal', label: 'مرجع داخلي', icon: Bookmark, accent: 'text-amber-600' },
];

const EXTERNAL_APP_PRESETS: Array<{ label: string; url: string; tip: string; icon: string }> = [
  { label: 'Canva تصميم', url: 'https://www.canva.com/', tip: 'فتح تصميم Canva المرتبط بالمستند', icon: '🎨' },
  { label: 'Google Docs', url: 'https://docs.google.com/', tip: 'فتح مستند Google Docs الخارجي', icon: '📄' },
  { label: 'Google Sheets', url: 'https://sheets.google.com/', tip: 'فتح جدول Google Sheets الخارجي', icon: '📊' },
  { label: 'PDF / ملف سحابي', url: 'https://drive.google.com/', tip: 'فتح ملف PDF أو مستند سحابي', icon: '📁' },
];

function extractLocalSavedTargets(
  wordState?: WordDocumentState,
  excelState?: ExcelState
): SavedDocLinkTarget[] {
  const targets: SavedDocLinkTarget[] = [];

  if (wordState) {
    targets.push({
      id: 'active-word',
      name: wordState.title || 'مستند وورد النشط',
      type: 'word',
      source: 'active',
      url: `word://active-word/${encodeURIComponent(wordState.title || 'document.docx')}`,
    });
  }

  if (excelState) {
    const workbookTitle = excelState.title || 'مصنف إكسل النشط';
    targets.push({
      id: excelState.activeSheetId || 'active-excel',
      name: `${workbookTitle} (${excelState.sheets.length} أوراق)`,
      type: 'excel',
      source: 'active',
      url: `excel://workbook/${encodeURIComponent(workbookTitle)}`,
    });
    excelState.sheets.forEach((sheet) => {
      targets.push({
        id: sheet.id,
        name: `${workbookTitle} ← ورقة: ${sheet.name}`,
        type: 'excel',
        source: 'active',
        sheetName: sheet.name,
        url: `excel://${encodeURIComponent(sheet.id)}?sheet=${encodeURIComponent(sheet.name)}&cell=A1`,
      });
    });
  }

  try {
    const raw = localStorage.getItem('office_local_documents');
    if (raw) {
      const parsed = JSON.parse(raw);
      const list = Array.isArray(parsed) ? parsed : [];
      list.slice(0, 40).forEach((doc: Record<string, unknown>, idx: number) => {
        const docId = String(doc.id || `local-${idx}`);
        const docTitle = String(doc.title || doc.name || `مستند محفوظ ${idx + 1}`);
        const docMode = String(doc.mode || doc.type || 'word').toLowerCase();
        const isExcel = docMode.includes('excel') || /\.(xlsx|xls|csv)$/i.test(docTitle);
        targets.push({
          id: docId,
          name: docTitle,
          type: isExcel ? 'excel' : 'word',
          source: 'local',
          url: `${isExcel ? 'excel' : 'word'}://${encodeURIComponent(docId)}/${encodeURIComponent(docTitle)}`,
        });
      });
    }
  } catch {
    // ignore storage access issues
  }

  return targets;
}

export const HyperlinkModal: React.FC<HyperlinkModalProps> = ({
  isOpen,
  onClose,
  initialData,
  wordState,
  excelState,
  onSaveLink,
  onRemoveLink,
  onOpenLink,
  onCopyLink,
  onBrowseLocalFiles,
}) => {
  const isEditing = Boolean(initialData?.isEditing);
  const [linkType, setLinkType] = useState<WordHyperlinkType>('web');
  const [url, setUrl] = useState('https://');
  const [displayText, setDisplayText] = useState('');
  const [screenTip, setScreenTip] = useState('');
  const [openInNewTab, setOpenInNewTab] = useState(true);
  const [targetDocId, setTargetDocId] = useState<string>('');
  const [targetDocName, setTargetDocName] = useState<string>('');
  const [targetSheetName, setTargetSheetName] = useState<string>('');
  const [targetCellRef, setTargetCellRef] = useState<string>('A1');
  const [searchQuery, setSearchQuery] = useState('');
  const [copiedFeedback, setCopiedFeedback] = useState(false);
  const [urlError, setUrlError] = useState<string | null>(null);
  const [savedTargets, setSavedTargets] = useState<SavedDocLinkTarget[]>([]);

  // Extract internal bookmarks from current document content
  const internalBookmarks = useMemo<InternalDocumentBookmark[]>(() => {
    if (!isOpen || !wordState?.contentHtml) return [];
    try {
      const pages = splitPagesPreserveBreaks(wordState.contentHtml);
      return extractInternalBookmarksFromPages(pages.length > 0 ? pages : [wordState.contentHtml]);
    } catch {
      return [];
    }
  }, [isOpen, wordState?.contentHtml]);

  // Populate modal fields on open
  useEffect(() => {
    if (!isOpen) return;
    setUrlError(null);
    setCopiedFeedback(false);
    setSearchQuery('');

    const initType = initialData?.type || 'web';
    const initUrl = initialData?.url || (initType === 'web' ? 'https://' : '');
    const initText = initialData?.displayText || '';
    const initTip = initialData?.screenTip || '';

    setLinkType(initType);
    setUrl(initUrl);
    setDisplayText(initText);
    setScreenTip(initTip);
    setOpenInNewTab(initialData?.openInNewTab !== false);
    setTargetDocId(initialData?.targetDocId || '');
    setTargetDocName(initialData?.targetDocName || '');
    setTargetSheetName(initialData?.targetSheetName || excelState?.sheets?.[0]?.name || '');
    setTargetCellRef(initialData?.targetCellRef || 'A1');

    const localDefaults = extractLocalSavedTargets(wordState, excelState);
    setSavedTargets(localDefaults);

    if (onBrowseLocalFiles) {
      Promise.resolve(onBrowseLocalFiles())
        .then((extra) => {
          if (Array.isArray(extra) && extra.length > 0) {
            const seen = new Set(localDefaults.map((t) => `${t.type}:${t.id}`));
            const merged = [...localDefaults];
            extra.forEach((item) => {
              const key = `${item.type}:${item.id}`;
              if (!seen.has(key)) {
                seen.add(key);
                merged.push(item);
              }
            });
            setSavedTargets(merged);
          }
        })
        .catch(() => {});
    }
  }, [isOpen, initialData, wordState, excelState, onBrowseLocalFiles]);

  const filteredBookmarks = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return internalBookmarks;
    return internalBookmarks.filter(
      (b) => b.label.toLowerCase().includes(q) || b.excerpt.toLowerCase().includes(q) || String(b.pageNumber).includes(q)
    );
  }, [internalBookmarks, searchQuery]);

  const filteredWordTargets = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return savedTargets.filter(
      (t) => t.type === 'word' && (!q || t.name.toLowerCase().includes(q))
    );
  }, [savedTargets, searchQuery]);

  const filteredExcelTargets = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return savedTargets.filter(
      (t) => t.type === 'excel' && (!q || t.name.toLowerCase().includes(q))
    );
  }, [savedTargets, searchQuery]);

  const currentSyncState = useMemo(
    () => resolveHyperlinkSyncState(linkType, Boolean(targetDocId || targetSheetName || url.startsWith('#'))),
    [linkType, targetDocId, targetSheetName, url]
  );

  if (!isOpen) return null;

  const handleCategoryChange = (nextType: WordHyperlinkType) => {
    setLinkType(nextType);
    setUrlError(null);
    setSearchQuery('');

    if (nextType === 'web') {
      if (!url || /^(word|excel|canva|doc):\/\//i.test(url) || url.startsWith('#')) {
        setUrl('https://');
      }
    } else if (nextType === 'canva') {
      if (!/canva/i.test(url)) {
        setUrl('https://www.canva.com/');
      }
      if (!screenTip) setScreenTip('فتح تصميم Canva المرتبط بهذا المستند');
    } else if (nextType === 'excel') {
      const firstSheet = excelState?.sheets?.[0];
      if (firstSheet) {
        const cleanCell = (targetCellRef || 'A1').trim().toUpperCase();
        setTargetDocId(firstSheet.id);
        setTargetDocName(excelState?.title || firstSheet.name);
        setTargetSheetName(firstSheet.name);
        setTargetCellRef(cleanCell);
        setUrl(`excel://${encodeURIComponent(firstSheet.id)}?sheet=${encodeURIComponent(firstSheet.name)}&cell=${encodeURIComponent(cleanCell)}`);
        if (!displayText || displayText === 'رابط المستند') {
          setDisplayText(`${firstSheet.name}!${cleanCell}`);
        }
        if (!screenTip) {
          setScreenTip(`الانتقال إلى جدول إكسل (${firstSheet.name} - الخلية ${cleanCell})`);
        }
      } else {
        setUrl('excel://workbook.xlsx');
      }
    } else if (nextType === 'word') {
      const docId = 'active-word';
      const docTitle = wordState?.title || 'document.docx';
      if (!url.startsWith('word://')) {
        setTargetDocId(docId);
        setTargetDocName(docTitle);
        setUrl(`word://${encodeURIComponent(docId)}/${encodeURIComponent(docTitle)}`);
      }
      if (!screenTip) {
        setScreenTip(`فتح مستند Word المرتبط: ${docTitle}`);
      }
    } else if (nextType === 'internal') {
      if (!url.startsWith('#')) {
        const firstBm = internalBookmarks[0];
        if (firstBm) {
          setUrl(`#${firstBm.id}`);
          if (!displayText || displayText === 'رابط المستند') setDisplayText(firstBm.label);
          if (!screenTip) setScreenTip(`الانتقال إلى: ${firstBm.label} (صفحة ${firstBm.pageNumber})`);
        } else {
          setUrl('#word-page-1');
        }
      }
    }
  };

  const handleSelectExcelTarget = (target: SavedDocLinkTarget) => {
    const cleanCell = (targetCellRef || 'A1').trim().toUpperCase();
    const sheetName = target.sheetName || '';
    const nextUrl = sheetName
      ? `excel://${encodeURIComponent(target.id)}?sheet=${encodeURIComponent(sheetName)}&cell=${encodeURIComponent(cleanCell)}`
      : target.url;
    setTargetDocId(target.id);
    setTargetDocName(target.name);
    setTargetSheetName(sheetName);
    setUrl(nextUrl);
    if (!displayText || displayText === 'رابط المستند') {
      setDisplayText(sheetName ? `${sheetName}!${cleanCell}` : target.name);
    }
    setScreenTip(`ربط متزامن مع جدول إكسل: ${target.name}${sheetName ? ` (${cleanCell})` : ''}`);
    setUrlError(null);
  };

  const handleSelectWordTarget = (target: SavedDocLinkTarget) => {
    setTargetDocId(target.id);
    setTargetDocName(target.name);
    setUrl(target.url);
    if (!displayText || displayText === 'رابط المستند') {
      setDisplayText(target.name);
    }
    setScreenTip(`ربط متزامن مع مستند Word: ${target.name}`);
    setUrlError(null);
  };

  const handleSelectBookmark = (bm: InternalDocumentBookmark) => {
    setUrl(`#${bm.id}`);
    setTargetDocId(bm.id);
    setTargetDocName(bm.label);
    if (!displayText || displayText === 'رابط المستند' || displayText.startsWith('صفحة ')) {
      setDisplayText(bm.label);
    }
    setScreenTip(`مرجع داخلي: ${bm.label} — صفحة ${bm.pageNumber}`);
    setUrlError(null);
  };

  const handleBuildPayload = (): WordHyperlinkData | null => {
    const checked = sanitizeHyperlinkUrl(url);
    if (!checked.isSafe || !checked.safeUrl) {
      setUrlError(checked.reason || 'يرجى إدخال عنوان رابط صالح وآمن.');
      return null;
    }
    const finalText = displayText.trim() || targetDocName.trim() || checked.safeUrl;
    const isExternal = /^https?:\/\//i.test(checked.safeUrl);
    return {
      url: checked.safeUrl,
      displayText: finalText,
      screenTip: screenTip.trim() || `${getHyperlinkTypeLabelAr(linkType)}: ${finalText}`,
      type: linkType,
      targetDocId: targetDocId || undefined,
      targetDocName: targetDocName || undefined,
      targetSheetName: linkType === 'excel' ? (targetSheetName || undefined) : undefined,
      targetCellRef: linkType === 'excel' ? (targetCellRef.trim().toUpperCase() || undefined) : undefined,
      syncState: resolveHyperlinkSyncState(linkType, Boolean(targetDocId || targetSheetName || checked.safeUrl.startsWith('#'))),
      openInNewTab: isExternal ? openInNewTab : false,
    };
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const payload = handleBuildPayload();
    if (!payload) return;
    onSaveLink(payload, isEditing);
    onClose();
  };

  const handleCopy = () => {
    const checked = sanitizeHyperlinkUrl(url);
    const valueToCopy = checked.safeUrl || url.trim();
    if (!valueToCopy) return;
    if (onCopyLink) {
      onCopyLink(valueToCopy);
    } else {
      navigator.clipboard?.writeText(valueToCopy).catch(() => {});
    }
    setCopiedFeedback(true);
    setTimeout(() => setCopiedFeedback(false), 1600);
  };

  const handleDirectOpen = () => {
    const payload = handleBuildPayload();
    if (!payload) return;
    if (onOpenLink) {
      onOpenLink(payload);
    }
  };

  return (
    <div
      className="fixed inset-0 z-[99999] flex items-center justify-center bg-slate-950/65 backdrop-blur-xs p-3 sm:p-4 no-print"
      dir="rtl"
      data-hyperlink-ui="true"
      onClick={onClose}
    >
      <div
        className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-2xl max-h-[92vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-3.5 bg-gradient-to-l from-slate-900 via-blue-950 to-slate-900 text-white shrink-0">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-xl bg-blue-500/20 border border-blue-400/40 flex items-center justify-center">
              <Link2 className="w-4 h-4 text-blue-300" />
            </div>
            <div>
              <h3 className="text-sm font-extrabold leading-tight">
                {isEditing ? 'تحرير الارتباط التشعبي (Hyperlink)' : 'إدراج ارتباط تشعبي موحّد'}
              </h3>
              <p className="text-[10.5px] text-slate-300 mt-0.5 flex items-center gap-1.5">
                <span>ربط المستند بـ Word و Excel و Canva وروابط الويب والمراجع الداخلية</span>
                <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-emerald-500/20 text-emerald-200 border border-emerald-400/30 font-bold text-[9.5px]">
                  <RefreshCw className="w-2.5 h-2.5" />
                  {getHyperlinkSyncLabelAr(currentSyncState)}
                </span>
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="text-slate-300 hover:text-white p-1.5 rounded-lg hover:bg-white/10 transition cursor-pointer"
            aria-label="إغلاق نافذة الارتباط التشعبي"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Form Body */}
        <form onSubmit={handleSubmit} className="flex-1 overflow-y-auto p-4 sm:p-5 space-y-4 text-right text-xs">
          {/* Category Selector Tabs */}
          <div className="space-y-1.5">
            <label className="font-bold text-slate-700 block">ربط إلى:</label>
            <div className="grid grid-cols-5 gap-1.5">
              {CATEGORY_TABS.map((cat) => {
                const Icon = cat.icon;
                const active = linkType === cat.id;
                return (
                  <button
                    key={cat.id}
                    type="button"
                    onClick={() => handleCategoryChange(cat.id)}
                    className={`flex flex-col items-center justify-center py-2 px-1 rounded-xl border transition cursor-pointer gap-1 ${
                      active
                        ? 'bg-blue-50 border-blue-500 text-blue-950 font-extrabold shadow-xs ring-1 ring-blue-400/40'
                        : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100'
                    }`}
                  >
                    <Icon className={`w-4 h-4 ${cat.accent}`} />
                    <span className="text-[10.5px] leading-tight text-center">{cat.label}</span>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Display Text & ScreenTip */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="space-y-1">
              <label className="font-bold text-slate-700 block">النص المطلوب عرضه (Display Text):</label>
              <input
                type="text"
                value={displayText}
                onChange={(e) => setDisplayText(e.target.value)}
                placeholder="النص الذي يظهر داخل المستند (يحافظ على التشكيل والأرقام)..."
                className="w-full bg-slate-50 border border-slate-300 rounded-xl px-3 py-2 text-slate-900 outline-none focus:border-blue-500 focus:ring-2 focus:ring-blue-500/20 text-xs font-semibold"
                dir="rtl"
              />
            </div>

            <div className="space-y-1">
              <label className="font-bold text-slate-700 block">تلميح الشاشة (ScreenTip):</label>
              <input
                type="text"
                value={screenTip}
                onChange={(e) => setScreenTip(e.target.value)}
                placeholder="وصف يظهر عند تمرير المؤشر فوق الرابط..."
                className="w-full bg-slate-50 border border-slate-300 rounded-xl px-3 py-2 text-slate-900 outline-none focus:border-blue-500 focus:ring-2 focus:ring-blue-500/20 text-xs"
                dir="rtl"
              />
            </div>
          </div>

          {/* Category-Specific Picker Panels */}
          {linkType === 'excel' && (
            <div className="rounded-xl border border-emerald-200 bg-emerald-50/50 p-3 space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-1.5 font-bold text-emerald-900">
                  <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
                  <span>اختر مصنف أو ورقة Excel مرتبطة:</span>
                </div>
                <div className="flex items-center gap-1.5">
                  <label className="text-[11px] font-bold text-emerald-900">مرجع الخلية:</label>
                  <input
                    type="text"
                    value={targetCellRef}
                    onChange={(e) => {
                      const nextCell = e.target.value.toUpperCase();
                      setTargetCellRef(nextCell);
                      if (targetDocId && targetSheetName) {
                        setUrl(`excel://${encodeURIComponent(targetDocId)}?sheet=${encodeURIComponent(targetSheetName)}&cell=${encodeURIComponent(nextCell || 'A1')}`);
                      }
                    }}
                    placeholder="A1"
                    dir="ltr"
                    className="w-20 bg-white border border-emerald-300 rounded-lg px-2 py-1 text-[11px] font-mono text-emerald-950 outline-none focus:border-emerald-600"
                  />
                </div>
              </div>

              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute right-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="بحث في أوراق وملفات Excel المحفوظة..."
                  className="w-full bg-white border border-emerald-200 rounded-lg pr-8 pl-3 py-1.5 text-[11px] outline-none focus:border-emerald-500"
                />
              </div>

              <div className="max-h-36 overflow-y-auto space-y-1 pl-1">
                {filteredExcelTargets.length === 0 ? (
                  <p className="text-[11px] text-slate-500 text-center py-2">لا توجد أوراق مطابقة، يمكنك إدخال مسار Excel يدوياً أدناه.</p>
                ) : (
                  filteredExcelTargets.map((item) => {
                    const selected = url.includes(encodeURIComponent(item.id)) || (item.sheetName && targetSheetName === item.sheetName);
                    return (
                      <button
                        key={`${item.source}-${item.id}`}
                        type="button"
                        onClick={() => handleSelectExcelTarget(item)}
                        className={`w-full flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg border text-right transition cursor-pointer ${
                          selected
                            ? 'bg-emerald-600 text-white border-emerald-700 font-bold'
                            : 'bg-white hover:bg-emerald-100/70 text-slate-800 border-emerald-200'
                        }`}
                      >
                        <span className="truncate flex items-center gap-1.5">
                          <FileSpreadsheet className={`w-3.5 h-3.5 shrink-0 ${selected ? 'text-emerald-100' : 'text-emerald-600'}`} />
                          <span className="truncate">{item.name}</span>
                        </span>
                        <span className={`text-[10px] px-1.5 py-0.5 rounded shrink-0 ${selected ? 'bg-white/20 text-white' : 'bg-emerald-100 text-emerald-800'}`}>
                          {item.source === 'active' ? 'نشط' : item.source === 'cloud' ? 'سحابي' : 'محلي'}
                        </span>
                      </button>
                    );
                  })
                )}
              </div>
            </div>
          )}

          {linkType === 'word' && (
            <div className="rounded-xl border border-indigo-200 bg-indigo-50/50 p-3 space-y-2.5">
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-1.5 font-bold text-indigo-900">
                  <FolderOpen className="w-4 h-4 text-indigo-600" />
                  <span>اختر مستند Word محفوظ أو المستند النشط:</span>
                </div>
              </div>

              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute right-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="بحث في مستندات Word..."
                  className="w-full bg-white border border-indigo-200 rounded-lg pr-8 pl-3 py-1.5 text-[11px] outline-none focus:border-indigo-500"
                />
              </div>

              <div className="max-h-36 overflow-y-auto space-y-1 pl-1">
                {filteredWordTargets.length === 0 ? (
                  <p className="text-[11px] text-slate-500 text-center py-2">لا توجد مستندات مطابقة، يمكنك إدخال رابط أو مسار مستند Word أدناه.</p>
                ) : (
                  filteredWordTargets.map((item) => {
                    const selected = url === item.url || (targetDocId && targetDocId === item.id);
                    return (
                      <button
                        key={`${item.source}-${item.id}`}
                        type="button"
                        onClick={() => handleSelectWordTarget(item)}
                        className={`w-full flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg border text-right transition cursor-pointer ${
                          selected
                            ? 'bg-indigo-600 text-white border-indigo-700 font-bold'
                            : 'bg-white hover:bg-indigo-100/70 text-slate-800 border-indigo-200'
                        }`}
                      >
                        <span className="truncate flex items-center gap-1.5">
                          <FileText className={`w-3.5 h-3.5 shrink-0 ${selected ? 'text-indigo-100' : 'text-indigo-600'}`} />
                          <span className="truncate">{item.name}</span>
                        </span>
                        <span className={`text-[10px] px-1.5 py-0.5 rounded shrink-0 ${selected ? 'bg-white/20 text-white' : 'bg-indigo-100 text-indigo-800'}`}>
                          {item.source === 'active' ? 'نشط' : item.source === 'cloud' ? 'سحابي' : 'محلي'}
                        </span>
                      </button>
                    );
                  })
                )}
              </div>
            </div>
          )}

          {linkType === 'canva' && (
            <div className="rounded-xl border border-purple-200 bg-purple-50/50 p-3 space-y-2">
              <div className="flex items-center gap-1.5 font-bold text-purple-900">
                <Sparkles className="w-4 h-4 text-purple-600" />
                <span>اختصارات ربط Canva والتطبيقات المشابهة:</span>
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-1.5">
                {EXTERNAL_APP_PRESETS.map((preset) => (
                  <button
                    key={preset.url}
                    type="button"
                    onClick={() => {
                      setUrl(preset.url);
                      if (!displayText || displayText === 'رابط المستند') setDisplayText(preset.label);
                      setScreenTip(preset.tip);
                      setUrlError(null);
                    }}
                    className="flex items-center justify-center gap-1 px-2 py-1.5 bg-white hover:bg-purple-100 border border-purple-200 rounded-lg text-[10.5px] font-bold text-purple-900 transition cursor-pointer"
                  >
                    <span>{preset.icon}</span>
                    <span className="truncate">{preset.label}</span>
                  </button>
                ))}
              </div>
            </div>
          )}

          {linkType === 'internal' && (
            <div className="rounded-xl border border-amber-200 bg-amber-50/50 p-3 space-y-2">
              <div className="flex items-center gap-1.5 font-bold text-amber-900">
                <Bookmark className="w-4 h-4 text-amber-600" />
                <span>العناوين والفقرات والصفحات في المستند الحالي:</span>
              </div>
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute right-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="بحث عن عنوان أو فقرة أو رقم صفحة..."
                  className="w-full bg-white border border-amber-200 rounded-lg pr-8 pl-3 py-1.5 text-[11px] outline-none focus:border-amber-500"
                />
              </div>
              <div className="max-h-40 overflow-y-auto space-y-1 pl-1">
                {filteredBookmarks.length === 0 ? (
                  <p className="text-[11px] text-slate-500 text-center py-2">لا توجد عناصر مطابقة.</p>
                ) : (
                  filteredBookmarks.map((bm) => {
                    const active = url === `#${bm.id}`;
                    return (
                      <button
                        key={bm.id}
                        type="button"
                        onClick={() => handleSelectBookmark(bm)}
                        className={`w-full flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg border text-right transition cursor-pointer ${
                          active
                            ? 'bg-amber-600 text-white border-amber-700 font-bold'
                            : 'bg-white hover:bg-amber-100/70 text-slate-800 border-amber-200'
                        }`}
                      >
                        <span className="truncate flex items-center gap-1.5">
                          <FileCode2 className={`w-3.5 h-3.5 shrink-0 ${active ? 'text-amber-100' : 'text-amber-600'}`} />
                          <span className="truncate">{bm.label}</span>
                        </span>
                        <span className={`text-[10px] px-1.5 py-0.5 rounded shrink-0 ${active ? 'bg-white/20 text-white' : 'bg-amber-100 text-amber-800'}`}>
                          صفحة {bm.pageNumber}
                        </span>
                      </button>
                    );
                  })
                )}
              </div>
            </div>
          )}

          {/* URL / Target Address Input */}
          <div className="space-y-1">
            <label className="font-bold text-slate-700 block">العنوان (URL / مسار المستند / المرجع الداخلي):</label>
            <div className="flex gap-2">
              <input
                type="text"
                dir="ltr"
                value={url}
                onChange={(e) => {
                  setUrl(e.target.value);
                  if (urlError) setUrlError(null);
                }}
                placeholder={
                  linkType === 'internal'
                    ? '#word-page-1'
                    : linkType === 'excel'
                    ? 'excel://sheet-id?sheet=Sheet1&cell=A1'
                    : linkType === 'word'
                    ? 'word://doc-id/document.docx'
                    : 'https://example.com'
                }
                className={`flex-1 bg-slate-50 border rounded-xl px-3 py-2 text-slate-900 outline-none font-mono text-xs ${
                  urlError ? 'border-rose-500 ring-2 ring-rose-500/20' : 'border-slate-300 focus:border-blue-500 focus:ring-2 focus:ring-blue-500/20'
                }`}
                required
              />
              <button
                type="button"
                onClick={handleCopy}
                className="px-3 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl flex items-center gap-1 transition cursor-pointer shrink-0 font-bold"
                title="نسخ عنوان الرابط"
              >
                {copiedFeedback ? <Check className="w-4 h-4 text-emerald-600" /> : <Copy className="w-4 h-4 text-slate-600" />}
                <span className="hidden sm:inline text-[11px]">{copiedFeedback ? 'تم النسخ' : 'نسخ'}</span>
              </button>
              <button
                type="button"
                onClick={handleDirectOpen}
                className="px-3 py-2 bg-blue-50 hover:bg-blue-100 text-blue-700 border border-blue-200 rounded-xl flex items-center gap-1 transition cursor-pointer shrink-0 font-bold"
                title="فتح الرابط مباشرة"
              >
                <ExternalLink className="w-4 h-4 text-blue-600" />
                <span className="hidden sm:inline text-[11px]">فتح</span>
              </button>
            </div>
            {urlError && (
              <p className="flex items-center gap-1 text-[11px] font-bold text-rose-600 mt-1">
                <ShieldAlert className="w-3.5 h-3.5 shrink-0" />
                <span>{urlError}</span>
              </p>
            )}
          </div>

          {/* Open in New Tab Toggle & Hint */}
          <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
            {(linkType === 'web' || linkType === 'canva') ? (
              <label className="inline-flex items-center gap-2 text-slate-700 font-semibold cursor-pointer">
                <input
                  type="checkbox"
                  checked={openInNewTab}
                  onChange={(e) => setOpenInNewTab(e.target.checked)}
                  className="accent-blue-600 w-3.5 h-3.5"
                />
                <span>فتح الرابط الخارجي في تبويب جديد</span>
              </label>
            ) : (
              <span className="text-[11px] text-slate-500">
                تلميح: استخدم <kbd className="px-1.5 py-0.5 bg-slate-100 border border-slate-300 rounded font-mono text-[10px]">Ctrl + نقر</kbd> فوق أي ارتباط داخل المحرر لفتحه فوراً.
              </span>
            )}
          </div>

          {/* Footer Actions */}
          <div className="flex flex-wrap items-center justify-between gap-2 pt-3 border-t border-slate-200">
            {isEditing && onRemoveLink ? (
              <button
                type="button"
                onClick={() => {
                  onRemoveLink();
                  onClose();
                }}
                className="px-3.5 py-2 bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 rounded-xl font-bold flex items-center gap-1.5 transition cursor-pointer"
              >
                <Trash2 className="w-4 h-4" />
                <span>إزالة الارتباط</span>
              </button>
            ) : (
              <span className="text-[10.5px] text-slate-500">
                تُسجّل العملية كنقطة تراجع واحدة (Ctrl+Z) مع مزامنة المستند تلقائياً.
              </span>
            )}

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl font-bold transition cursor-pointer"
              >
                إلغاء
              </button>
              <button
                type="submit"
                className="px-5 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-xl font-bold shadow-md transition cursor-pointer flex items-center gap-1.5"
              >
                <Check className="w-4 h-4" />
                <span>{isEditing ? 'حفظ التعديلات' : 'إدراج الارتباط'}</span>
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};
