import React, { useEffect, useRef, useState } from 'react';
import {
  Check,
  Plus,
  Star,
  Trash2,
  Type,
  Upload,
  X,
  AlertCircle,
  Loader2,
} from 'lucide-react';
import {
  CUSTOM_FONTS_UPDATED_EVENT,
  type CustomFontRecord,
  type CustomFontScript,
  formatFontSizeKb,
  getDefaultCustomFontId,
  getInstalledCustomFonts,
  importCustomFontFile,
  initializeCustomFonts,
  removeCustomFont,
  setDefaultCustomFont,
} from '../../utils/customFontsManager';

interface CustomFontsModalProps {
  isOpen: boolean;
  onClose: () => void;
  initialMode?: 'add' | 'manage';
  onApplyFont?: (cssStack: string, weight?: string) => void;
}

const AVAILABLE_WEIGHTS = ['300', '400', '500', '600', '700', '800', '900'];

export const CustomFontsModal: React.FC<CustomFontsModalProps> = ({
  isOpen,
  onClose,
  initialMode = 'manage',
  onApplyFont,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [fonts, setFonts] = useState<CustomFontRecord[]>(() => getInstalledCustomFonts());
  const [defaultFontId, setDefaultFontId] = useState<string | null>(() => getDefaultCustomFontId());
  const [activeTab, setActiveTab] = useState<'add' | 'manage'>(initialMode);
  const [displayName, setDisplayName] = useState('');
  const [script, setScript] = useState<CustomFontScript>('both');
  const [weights, setWeights] = useState<string[]>(['300', '400', '500', '600', '700', '800', '900']);
  const [previewText, setPreviewText] = useState('بِسْمِ اللَّهِ الرَّحْمَٰنِ الرَّحِيمِ — مبلغ 3,750,000 ريال | Font Preview 2027');
  const [isImporting, setIsImporting] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [successMsg, setSuccessMsg] = useState<string | null>(null);
  const [pendingDeleteId, setPendingDeleteId] = useState<string | null>(null);

  useEffect(() => {
    setActiveTab(initialMode);
    setErrorMsg(null);
    setSuccessMsg(null);
    setPendingDeleteId(null);
  }, [initialMode, isOpen]);

  useEffect(() => {
    if (!isOpen) return;
    void initializeCustomFonts().then((loaded) => {
      setFonts(loaded);
      setDefaultFontId(getDefaultCustomFontId());
    });
    const onUpdated = () => {
      setFonts(getInstalledCustomFonts());
      setDefaultFontId(getDefaultCustomFontId());
    };
    window.addEventListener(CUSTOM_FONTS_UPDATED_EVENT, onUpdated);
    return () => window.removeEventListener(CUSTOM_FONTS_UPDATED_EVENT, onUpdated);
  }, [isOpen]);

  if (!isOpen) return null;

  const toggleWeight = (w: string) => {
    setWeights((prev) => {
      if (prev.includes(w)) {
        return prev.length > 1 ? prev.filter((item) => item !== w) : prev;
      }
      return [...prev, w].sort((a, b) => Number(a) - Number(b));
    });
  };

  const handleFileChosen = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setErrorMsg(null);
    setSuccessMsg(null);
    setIsImporting(true);
    try {
      const record = await importCustomFontFile(file, {
        displayName: displayName.trim() || undefined,
        weights,
        script,
      });
      setDisplayName('');
      setSuccessMsg(`تم تثبيت وتفعيل الخط «${record.displayName}» بنجاح.`);
      setActiveTab('manage');
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'تعذر استيراد ملف الخط.');
    } finally {
      setIsImporting(false);
    }
  };

  const handleToggleDefault = (id: string) => {
    const nextId = defaultFontId === id ? null : id;
    setDefaultCustomFont(nextId);
    setDefaultFontId(nextId);
    setSuccessMsg(
      nextId
        ? 'تم تعيين الخط كخط افتراضي للمستندات الجديدة.'
        : 'تمت إعادة الخط الافتراضي للمستندات الجديدة إلى الخط الأساسي.'
    );
  };

  const handleConfirmDelete = async (id: string) => {
    setErrorMsg(null);
    await removeCustomFont(id);
    setPendingDeleteId(null);
    setSuccessMsg('تم حذف الخط المثبت دون التأثير على سجل التراجع أو مزامنة إكسل.');
  };

  return (
    <div
      dir="rtl"
      className="fixed inset-0 z-[100020] bg-slate-950/60 flex items-center justify-center p-3 sm:p-4 no-print"
      onClick={onClose}
    >
      <div
        className="w-full max-w-2xl max-h-[88vh] flex flex-col bg-white dark:bg-slate-900 rounded-2xl border border-slate-300 dark:border-slate-700 shadow-2xl overflow-hidden text-slate-900 dark:text-slate-100"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-700 flex items-center justify-between bg-slate-50 dark:bg-slate-800/70">
          <div className="flex items-center gap-2">
            <Type className="w-5 h-5 text-indigo-600 dark:text-indigo-400" />
            <div>
              <h2 className="text-sm sm:text-base font-black leading-tight">
                إدارة واستيراد الخطوط المخصصة
              </h2>
              <p className="text-[10.5px] text-slate-500 dark:text-slate-400">
                تُحفظ الخطوط محلياً داخل التطبيق (.ttf / .otf / .woff2) مع بقاء الخطوط المدمجة كبديل احتياطي
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg hover:bg-slate-200 dark:hover:bg-slate-700 text-slate-500 cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Tabs */}
        <div className="px-4 pt-2.5 flex items-center gap-2 border-b border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900">
          <button
            type="button"
            onClick={() => {
              setActiveTab('manage');
              setErrorMsg(null);
            }}
            className={`px-3 py-2 text-xs font-bold border-b-2 transition cursor-pointer ${
              activeTab === 'manage'
                ? 'border-indigo-600 text-indigo-700 dark:text-indigo-400'
                : 'border-transparent text-slate-500 hover:text-slate-800'
            }`}
          >
            إدارة الخطوط المثبتة ({fonts.length})
          </button>
          <button
            type="button"
            onClick={() => {
              setActiveTab('add');
              setErrorMsg(null);
              setSuccessMsg(null);
            }}
            className={`px-3 py-2 text-xs font-bold border-b-2 transition cursor-pointer flex items-center gap-1 ${
              activeTab === 'add'
                ? 'border-indigo-600 text-indigo-700 dark:text-indigo-400'
                : 'border-transparent text-slate-500 hover:text-slate-800'
            }`}
          >
            <Plus className="w-3.5 h-3.5" />
            <span>إضافة خط مخصص</span>
          </button>
        </div>

        {/* Status banners */}
        {(errorMsg || successMsg) && (
          <div className="px-4 pt-3">
            {errorMsg && (
              <div className="flex items-start gap-2 rounded-lg border border-rose-300 bg-rose-50 dark:bg-rose-950/40 dark:border-rose-800 px-3 py-2 text-xs text-rose-800 dark:text-rose-200 font-semibold">
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                <span>{errorMsg}</span>
              </div>
            )}
            {successMsg && !errorMsg && (
              <div className="flex items-center gap-2 rounded-lg border border-emerald-300 bg-emerald-50 dark:bg-emerald-950/40 dark:border-emerald-800 px-3 py-2 text-xs text-emerald-800 dark:text-emerald-200 font-semibold">
                <Check className="w-4 h-4 shrink-0" />
                <span>{successMsg}</span>
              </div>
            )}
          </div>
        )}

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-4 space-y-4">
          {activeTab === 'add' ? (
            <div className="space-y-4">
              <div>
                <label className="block text-xs font-bold mb-1">
                  اسم الخط المعروض (اختياري — يُستخرج تلقائياً من اسم الملف)
                </label>
                <input
                  type="text"
                  value={displayName}
                  onChange={(e) => setDisplayName(e.target.value)}
                  placeholder="مثال: خط النسخ المخصص أو Cairo Custom"
                  className="w-full rounded-lg border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 px-3 py-2 text-xs focus:outline-none focus:ring-2 focus:ring-indigo-500"
                />
              </div>

              <div>
                <label className="block text-xs font-bold mb-1.5">اللغة والاتجاه</label>
                <div className="grid grid-cols-3 gap-2">
                  {[
                    { id: 'both' as CustomFontScript, label: 'عربي + لاتيني' },
                    { id: 'rtl' as CustomFontScript, label: 'عربي (RTL)' },
                    { id: 'latin' as CustomFontScript, label: 'إنجليزي (Latin)' },
                  ].map((opt) => (
                    <button
                      key={opt.id}
                      type="button"
                      onClick={() => setScript(opt.id)}
                      className={`py-2 px-2 rounded-lg border text-xs font-bold cursor-pointer transition ${
                        script === opt.id
                          ? 'bg-indigo-600 text-white border-indigo-600'
                          : 'bg-slate-50 dark:bg-slate-800 border-slate-300 dark:border-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      {opt.label}
                    </button>
                  ))}
                </div>
              </div>

              <div>
                <label className="block text-xs font-bold mb-1.5">الأوزان المدعومة (300–900)</label>
                <div className="flex flex-wrap gap-1.5">
                  {AVAILABLE_WEIGHTS.map((w) => {
                    const active = weights.includes(w);
                    return (
                      <button
                        key={w}
                        type="button"
                        onClick={() => toggleWeight(w)}
                        className={`px-2.5 py-1 rounded-md border text-[11px] font-bold cursor-pointer transition ${
                          active
                            ? 'bg-slate-900 dark:bg-indigo-600 text-white border-slate-900 dark:border-indigo-500'
                            : 'bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300 border-slate-300 dark:border-slate-600'
                        }`}
                      >
                        {w}
                      </button>
                    );
                  })}
                </div>
              </div>

              <div className="pt-1">
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".ttf,.otf,.woff2,font/ttf,font/otf,font/woff2,application/x-font-ttf,application/x-font-opentype"
                  className="hidden"
                  onChange={handleFileChosen}
                />
                <button
                  type="button"
                  disabled={isImporting}
                  onClick={() => fileInputRef.current?.click()}
                  className="w-full py-4 px-4 rounded-xl border-2 border-dashed border-indigo-400 bg-indigo-50/70 dark:bg-indigo-950/30 hover:bg-indigo-100/80 dark:hover:bg-indigo-900/40 text-indigo-900 dark:text-indigo-200 flex flex-col items-center justify-center gap-1.5 cursor-pointer transition disabled:opacity-60"
                >
                  {isImporting ? (
                    <>
                      <Loader2 className="w-6 h-6 animate-spin" />
                      <span className="text-xs font-bold">جارٍ فحص سلامة الخط وتثبيته...</span>
                    </>
                  ) : (
                    <>
                      <Upload className="w-6 h-6" />
                      <span className="text-xs font-black">
                        اختيار ملف خط من الجهاز (.ttf / .otf / .woff2)
                      </span>
                      <span className="text-[10.5px] text-slate-500 dark:text-slate-400">
                        الحد الأقصى 25 ميجابايت — يتم التحقق من الترويسة وصحة العرض قبل الحفظ
                      </span>
                    </>
                  )}
                </button>
              </div>
            </div>
          ) : (
            <div className="space-y-3">
              <div>
                <label className="block text-[11px] font-bold text-slate-600 dark:text-slate-300 mb-1">
                  نص المعاينة الحية (يدعم عزل الأرقام BiDi):
                </label>
                <input
                  type="text"
                  value={previewText}
                  onChange={(e) => setPreviewText(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 px-3 py-1.5 text-xs"
                />
              </div>

              {fonts.length === 0 ? (
                <div className="rounded-xl border border-dashed border-slate-300 dark:border-slate-700 py-8 px-4 text-center space-y-2">
                  <Type className="w-8 h-8 text-slate-400 mx-auto" />
                  <p className="text-xs font-bold text-slate-600 dark:text-slate-300">
                    لا توجد خطوط مخصصة مثبتة بعد
                  </p>
                  <button
                    type="button"
                    onClick={() => setActiveTab('add')}
                    className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-bold cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>إضافة خط مخصص (.ttf / .otf / .woff2)</span>
                  </button>
                </div>
              ) : (
                <div className="space-y-2.5">
                  {fonts.map((font) => {
                    const isDefault = defaultFontId === font.id;
                    return (
                      <div
                        key={font.id}
                        className={`rounded-xl border p-3 space-y-2 transition ${
                          isDefault
                            ? 'border-amber-400 bg-amber-50/50 dark:bg-amber-950/20'
                            : 'border-slate-200 dark:border-slate-700 bg-slate-50/60 dark:bg-slate-800/50'
                        }`}
                      >
                        <div className="flex flex-wrap items-start justify-between gap-2">
                          <div>
                            <div className="flex items-center gap-1.5 flex-wrap">
                              <span className="text-xs font-black">{font.displayName}</span>
                              <span className="px-1.5 py-0.5 rounded bg-slate-200 dark:bg-slate-700 text-[9.5px] font-bold uppercase">
                                {font.format}
                              </span>
                              <span className="text-[10px] text-slate-500">
                                {formatFontSizeKb(font.sizeBytes)}
                              </span>
                              {isDefault && (
                                <span className="px-1.5 py-0.5 rounded bg-amber-200 dark:bg-amber-800 text-amber-900 dark:text-amber-100 text-[9.5px] font-black">
                                  افتراضي للمستندات الجديدة
                                </span>
                              )}
                            </div>
                            <div className="text-[10px] text-slate-500 dark:text-slate-400 mt-0.5">
                              العائلة: {font.family} • الأوزان: {font.weights[0]}–{font.weights[font.weights.length - 1]} • اللغة:{' '}
                              {font.script === 'rtl' ? 'عربي RTL' : font.script === 'latin' ? 'Latin' : 'عربي + Latin'}
                            </div>
                          </div>

                          <div className="flex items-center gap-1.5">
                            {onApplyFont && (
                              <button
                                type="button"
                                onClick={() => {
                                  onApplyFont(font.cssStack, font.weights.includes('400') ? '400' : font.weights[0]);
                                  onClose();
                                }}
                                className="px-2.5 py-1 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-[10.5px] font-bold cursor-pointer"
                              >
                                تطبيق
                              </button>
                            )}
                            <button
                              type="button"
                              onClick={() => handleToggleDefault(font.id)}
                              className={`p-1.5 rounded-lg border cursor-pointer transition ${
                                isDefault
                                  ? 'bg-amber-500 text-white border-amber-500'
                                  : 'bg-white dark:bg-slate-800 border-slate-300 dark:border-slate-600 text-slate-600 dark:text-slate-300 hover:bg-amber-50'
                              }`}
                              title={isDefault ? 'إلغاء التعيين كافتراضي' : 'تعيين كافتراضي للمستندات الجديدة'}
                            >
                              <Star className="w-3.5 h-3.5" />
                            </button>
                            {pendingDeleteId === font.id ? (
                              <div className="flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => handleConfirmDelete(font.id)}
                                  className="px-2 py-1 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-[10px] font-bold cursor-pointer"
                                >
                                  تأكيد
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setPendingDeleteId(null)}
                                  className="px-1.5 py-1 rounded-lg bg-slate-200 dark:bg-slate-700 text-[10px] font-bold cursor-pointer"
                                >
                                  إلغاء
                                </button>
                              </div>
                            ) : (
                              <button
                                type="button"
                                onClick={() => setPendingDeleteId(font.id)}
                                className="p-1.5 rounded-lg border border-slate-300 dark:border-slate-600 text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 cursor-pointer"
                                title="حذف الخط"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            )}
                          </div>
                        </div>

                        <div
                          className="rounded-lg bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-700 px-3 py-2 text-base leading-relaxed"
                          style={{
                            fontFamily: font.cssStack,
                            unicodeBidi: 'isolate',
                          }}
                        >
                          {previewText}
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
