import React, { useState, useEffect, useCallback } from 'react';
import {
  Cloud,
  FileText,
  FileSpreadsheet,
  CheckCircle2,
  Upload,
  Download,
  RefreshCw,
  X,
  LogIn,
  LogOut,
  Trash2,
  ShieldCheck,
  AlertCircle,
} from 'lucide-react';
import type { User } from 'firebase/auth';
import { WordDocumentState, ExcelState } from '../types';
import { initialWordDocument } from '../data/initialData';
import {
  auth,
  CloudStoredDoc,
  deleteCloudDocumentFromFirestore,
  fetchAllCloudDocuments,
  isUserAuthenticatedForCloud,
  sanitizeFirestoreDocId,
  saveDocumentToFirestore,
  signInWithGoogle,
  signOutFromCloud,
  subscribeToAuthState,
} from '../firebase';

interface CloudStorageModalProps {
  isOpen: boolean;
  onClose: () => void;
  activeMode?: 'word' | 'excel';
  currentWordState?: WordDocumentState;
  currentExcelState?: ExcelState;
  onLoadWordDoc?: (doc: WordDocumentState) => void;
  onLoadExcelDoc?: (excel: ExcelState) => void;
  onShowToast?: (message: string, location?: 'local' | 'cloud' | 'both') => void;
  onLoadFile?: (fileName: string, content: string) => void;
  currentDocumentTitle?: string;
  currentDocumentContent?: string;
}

export const CloudStorageModal: React.FC<CloudStorageModalProps> = ({
  isOpen,
  onClose,
  activeMode = 'word',
  currentWordState,
  currentExcelState,
  onLoadWordDoc,
  onLoadExcelDoc,
  onShowToast,
  onLoadFile,
  currentDocumentTitle,
  currentDocumentContent,
}) => {
  const [user, setUser] = useState<User | null>(auth.currentUser);
  const [cloudDocs, setCloudDocs] = useState<CloudStoredDoc[]>([]);
  const [isLoading, setIsLoading] = useState(false);
  const [isSigningIn, setIsSigningIn] = useState(false);
  const [statusMessage, setStatusMessage] = useState<string>('');
  const [errorMessage, setErrorMessage] = useState<string>('');

  const loadDocs = useCallback(async () => {
    if (!isUserAuthenticatedForCloud()) {
      setCloudDocs([]);
      return;
    }
    setIsLoading(true);
    setErrorMessage('');
    try {
      const docs = await fetchAllCloudDocuments();
      setCloudDocs(docs);
    } catch {
      setErrorMessage('تعذر تحميل قائمة المستندات السحابية حالياً.');
    } finally {
      setIsLoading(false);
    }
  }, []);

  useEffect(() => {
    const unsubscribe = subscribeToAuthState((nextUser) => {
      setUser(nextUser);
      if (isOpen && nextUser && !nextUser.isAnonymous && nextUser.emailVerified) {
        void loadDocs();
      } else if (!nextUser) {
        setCloudDocs([]);
      }
    });
    return unsubscribe;
  }, [isOpen, loadDocs]);

  useEffect(() => {
    if (isOpen && isUserAuthenticatedForCloud()) {
      void loadDocs();
    }
  }, [isOpen, loadDocs]);

  if (!isOpen) return null;

  const isAuthenticated = Boolean(user && !user.isAnonymous && user.emailVerified);
  const activeTitle =
    activeMode === 'excel'
      ? currentExcelState?.title || currentDocumentTitle || 'جدول_بيانات.xlsx'
      : currentWordState?.title || currentDocumentTitle || 'مستند.docx';

  const handleSignIn = async () => {
    setIsSigningIn(true);
    setErrorMessage('');
    setStatusMessage('');
    try {
      const signedInUser = await signInWithGoogle();
      if (signedInUser) {
        setStatusMessage(`تم تسجيل الدخول بنجاح باسم ${signedInUser.email || signedInUser.displayName}`);
        onShowToast?.('تم ربط حسابك السحابي بنجاح', 'cloud');
        await loadDocs();
      }
    } catch (err: any) {
      const msg = err instanceof Error ? err.message : 'تعذر تسجيل الدخول عبر Google.';
      setErrorMessage(msg);
    } finally {
      setIsSigningIn(false);
    }
  };

  const handleSignOut = async () => {
    setIsLoading(true);
    try {
      await signOutFromCloud();
      setCloudDocs([]);
      setStatusMessage('تم تسجيل الخروج من الحساب السحابي. مستنداتك المحلية محفوظة على الجهاز.');
    } catch {
      setErrorMessage('تعذر تسجيل الخروج حالياً.');
    } finally {
      setIsLoading(false);
    }
  };

  const handleSaveCurrentToCloud = async () => {
    if (!isAuthenticated) {
      await handleSignIn();
      if (!isUserAuthenticatedForCloud()) return;
    }

    setIsLoading(true);
    setErrorMessage('');
    setStatusMessage('جاري رفع المستند وحفظه بأمان في السحابة...');
    try {
      const isWord = activeMode === 'word';
      const docId = sanitizeFirestoreDocId(`${activeMode}_${activeTitle}`, activeTitle);
      const ok = await saveDocumentToFirestore(
        docId,
        activeTitle,
        isWord ? currentWordState?.contentHtml || currentDocumentContent || '' : '',
        isWord
          ? { mode: 'word', wordState: currentWordState }
          : { mode: 'excel', excelState: currentExcelState }
      );
      if (ok) {
        setStatusMessage(`تمت مزامنة "${activeTitle}" مع السحابة بنجاح ✓`);
        onShowToast?.(`تم حفظ "${activeTitle}" في السحابة`, 'cloud');
        await loadDocs();
      } else {
        setErrorMessage('تعذر رفع المستند للسحابة؛ تأكد من اتصال الإنترنت وصلاحية الجلسة.');
      }
    } catch {
      setErrorMessage('حدث خطأ أثناء رفع المستند للسحابة.');
    } finally {
      setIsLoading(false);
    }
  };

  const handleOpenCloudDoc = (docItem: CloudStoredDoc) => {
    if (docItem.mode === 'excel' && docItem.excelState && onLoadExcelDoc) {
      onLoadExcelDoc(docItem.excelState as ExcelState);
      onShowToast?.(`تم فتح "${docItem.title}" من السحابة`, 'cloud');
      onClose();
      return;
    }

    if (onLoadWordDoc) {
      const restoredWord: WordDocumentState = {
        ...initialWordDocument,
        ...(docItem.wordState || {}),
        title: docItem.title,
        contentHtml:
          docItem.wordState?.contentHtml ??
          docItem.contentHtml ??
          initialWordDocument.contentHtml,
      };
      onLoadWordDoc(restoredWord);
      onShowToast?.(`تم فتح "${docItem.title}" من السحابة`, 'cloud');
      onClose();
      return;
    }

    if (onLoadFile) {
      onLoadFile(docItem.title, docItem.contentHtml || '');
      onClose();
    }
  };

  const handleDeleteCloudDoc = async (docItem: CloudStoredDoc) => {
    setIsLoading(true);
    setErrorMessage('');
    try {
      const ok = await deleteCloudDocumentFromFirestore(docItem.id);
      if (ok) {
        setCloudDocs((prev) => prev.filter((d) => d.id !== docItem.id));
        setStatusMessage(`تم حذف "${docItem.title}" من السحابة.`);
      } else {
        setErrorMessage(`تعذر حذف "${docItem.title}" من السحابة.`);
      }
    } finally {
      setIsLoading(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/55 backdrop-blur-xs p-4" dir="rtl">
      <div className="bg-white dark:bg-slate-900 rounded-2xl shadow-2xl border border-slate-200 dark:border-slate-700 w-full max-w-2xl overflow-hidden flex flex-col">
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-4 bg-slate-900 text-white border-b border-slate-800">
          <div className="flex items-center gap-2.5">
            <Cloud className="w-5 h-5 text-blue-400" />
            <div>
              <h3 className="font-bold text-sm sm:text-base">التخزين والمزامنة السحابية الآمنة</h3>
              <p className="text-[11px] text-slate-400">مزامنة مستنداتك الخاصة معزولة بحسابك الشخصي</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 hover:bg-slate-800 rounded-lg text-slate-300 hover:text-white transition cursor-pointer"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Account Status Banner */}
        <div className="px-5 py-3 bg-slate-50 dark:bg-slate-800/70 border-b border-slate-200 dark:border-slate-700 flex flex-wrap items-center justify-between gap-3">
          {isAuthenticated && user ? (
            <>
              <div className="flex items-center gap-2.5">
                <div className="w-8 h-8 rounded-full bg-emerald-500/15 border border-emerald-500/40 text-emerald-600 dark:text-emerald-400 flex items-center justify-center">
                  <ShieldCheck className="w-4 h-4" />
                </div>
                <div>
                  <div className="text-xs font-bold text-slate-900 dark:text-white">
                    {user.displayName || 'مستخدم موثق'}
                  </div>
                  <div className="text-[11px] text-slate-500 dark:text-slate-400 font-mono">
                    {user.email}
                  </div>
                </div>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => void loadDocs()}
                  disabled={isLoading}
                  className="flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-600 text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 text-xs font-bold transition cursor-pointer disabled:opacity-50"
                >
                  <RefreshCw className={`w-3.5 h-3.5 ${isLoading ? 'animate-spin' : ''}`} />
                  <span>تحديث</span>
                </button>
                <button
                  type="button"
                  onClick={handleSignOut}
                  disabled={isLoading}
                  className="flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-rose-50 dark:bg-rose-950/50 border border-rose-200 dark:border-rose-800 text-rose-700 dark:text-rose-300 hover:bg-rose-100 text-xs font-bold transition cursor-pointer"
                >
                  <LogOut className="w-3.5 h-3.5" />
                  <span>تسجيل الخروج</span>
                </button>
              </div>
            </>
          ) : (
            <div className="w-full flex flex-wrap items-center justify-between gap-3">
              <div className="text-xs text-slate-600 dark:text-slate-300">
                سجّل الدخول بحساب Google لتفعيل المزامنة السحابية الآمنة. سيستمر الحفظ المحلي على جهازك تلقائياً بدون تسجيل.
              </div>
              <button
                type="button"
                onClick={handleSignIn}
                disabled={isSigningIn}
                className="flex items-center gap-2 px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold transition shadow-xs cursor-pointer disabled:opacity-50 shrink-0"
              >
                <LogIn className="w-4 h-4" />
                <span>{isSigningIn ? 'جاري تسجيل الدخول...' : 'تسجيل الدخول بحساب Google'}</span>
              </button>
            </div>
          )}
        </div>

        {/* Body */}
        <div className="p-5 flex-1 overflow-y-auto max-h-[380px] space-y-4">
          {statusMessage && (
            <div className="p-3 bg-emerald-50 dark:bg-emerald-950/40 border border-emerald-200 dark:border-emerald-800 text-emerald-800 dark:text-emerald-200 rounded-xl text-xs font-bold flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-emerald-600 dark:text-emerald-400 shrink-0" />
              <span>{statusMessage}</span>
            </div>
          )}

          {errorMessage && (
            <div className="p-3 bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-800 text-rose-800 dark:text-rose-200 rounded-xl text-xs font-bold flex items-center gap-2">
              <AlertCircle className="w-4 h-4 text-rose-600 dark:text-rose-400 shrink-0" />
              <span>{errorMessage}</span>
            </div>
          )}

          {isAuthenticated ? (
            <>
              <div className="flex items-center justify-between gap-2">
                <div className="text-xs font-bold text-slate-700 dark:text-slate-200">
                  مستنداتك المحفوظة في السحابة ({cloudDocs.length}):
                </div>
                <button
                  type="button"
                  onClick={handleSaveCurrentToCloud}
                  disabled={isLoading}
                  className="flex items-center gap-1.5 px-3 py-1.5 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-xs font-bold transition shadow-xs cursor-pointer disabled:opacity-50"
                >
                  <Upload className="w-3.5 h-3.5" />
                  <span>رفع المستند الحالي للسحابة</span>
                </button>
              </div>

              {isLoading && cloudDocs.length === 0 ? (
                <div className="py-10 text-center text-xs text-slate-500 dark:text-slate-400">
                  جاري تحميل مستنداتك السحابية...
                </div>
              ) : cloudDocs.length === 0 ? (
                <div className="py-10 text-center border border-dashed border-slate-300 dark:border-slate-700 rounded-xl text-xs text-slate-500 dark:text-slate-400">
                  لا توجد مستندات سحابية حتى الآن. اضغط &quot;رفع المستند الحالي للسحابة&quot; لحفظ نسخة آمنة.
                </div>
              ) : (
                <div className="border border-slate-200 dark:border-slate-700 rounded-xl divide-y divide-slate-100 dark:divide-slate-800 overflow-hidden">
                  {cloudDocs.map((docItem) => (
                    <div
                      key={docItem.id}
                      className="flex items-center justify-between p-3 hover:bg-slate-50 dark:hover:bg-slate-800/60 transition gap-2"
                    >
                      <div className="flex items-center gap-3 min-w-0">
                        {docItem.mode === 'excel' ? (
                          <FileSpreadsheet className="w-5 h-5 text-emerald-600 shrink-0" />
                        ) : (
                          <FileText className="w-5 h-5 text-blue-600 shrink-0" />
                        )}
                        <div className="min-w-0">
                          <div className="text-xs font-bold text-slate-800 dark:text-slate-100 truncate">
                            {docItem.title}
                          </div>
                          <div className="text-[10px] text-slate-400 font-mono">
                            {docItem.mode === 'excel' ? 'Excel' : 'Word'} · آخر تحديث:{' '}
                            {new Date(docItem.updatedAt).toLocaleString('ar-SA')}
                          </div>
                        </div>
                      </div>
                      <div className="flex items-center gap-1.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => handleOpenCloudDoc(docItem)}
                          disabled={isLoading}
                          className="flex items-center gap-1 px-3 py-1.5 bg-slate-100 dark:bg-slate-800 hover:bg-blue-50 hover:text-blue-700 dark:hover:bg-blue-950/60 text-slate-700 dark:text-slate-200 rounded-lg border border-slate-300 dark:border-slate-600 text-xs font-bold transition cursor-pointer"
                        >
                          <Download className="w-3.5 h-3.5" />
                          <span>فتح</span>
                        </button>
                        <button
                          type="button"
                          onClick={() => handleDeleteCloudDoc(docItem)}
                          disabled={isLoading}
                          title="حذف من السحابة"
                          className="p-1.5 rounded-lg text-rose-500 hover:bg-rose-50 dark:hover:bg-rose-950/50 transition cursor-pointer"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </>
          ) : (
            <div className="py-8 text-center space-y-2 text-xs text-slate-500 dark:text-slate-400">
              <Cloud className="w-10 h-10 mx-auto text-slate-300 dark:text-slate-600" />
              <p className="font-bold text-slate-700 dark:text-slate-200">
                حسابك السحابي غير متصل حالياً
              </p>
              <p>
                بعد تسجيل الدخول ستظهر مستنداتك المحفوظة في السحابة هنا مع مزامنة تلقائية محمية بقواعد أمان صارمة.
              </p>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3 bg-slate-100 dark:bg-slate-800/80 border-t border-slate-200 dark:border-slate-700 flex items-center justify-between text-xs text-slate-500 dark:text-slate-400">
          <span>
            {isAuthenticated
              ? 'جميع المستندات معزولة ومحمية بحسابك الموثق'
              : 'الحفظ المحلي على الجهاز نشط دائماً بدون الحاجة لحساب'}
          </span>
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-1.5 bg-slate-800 hover:bg-slate-900 dark:bg-slate-700 dark:hover:bg-slate-600 text-white rounded-lg font-bold transition cursor-pointer"
          >
            إغلاق
          </button>
        </div>
      </div>
    </div>
  );
};
