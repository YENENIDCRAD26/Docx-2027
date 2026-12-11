import React, { useState } from 'react';
import {
  CheckCheck,
  CheckCircle2,
  History,
  Lock,
  MessageSquarePlus,
  ShieldCheck,
  Sparkles,
  Unlock,
  Wand2,
} from 'lucide-react';
import { SmartSpellError } from '../../hooks/useSmartSpellChecker';
import { SpellCheckToolbarButton } from './SpellCheckToolbarButton';
import { GeminiReviewAssistant } from './GeminiReviewAssistant';

export interface ReviewToolbarProps {
  isActive: boolean;
  onToggle: () => void;
  detectedErrors?: SmartSpellError[];
  onApplyCorrection?: (word: string, suggestion: string) => void;
  onApplyAllCorrections?: () => void;
  onOpenProofreader?: () => void;
  onOpenRevisionHistory?: () => void;
  onAddComment?: () => void;
  onApplyAiSuggestion?: (suggestion: string) => void;
  isTrackChangesEnabled?: boolean;
  onToggleTrackChanges?: () => void;
  isDocumentProtected?: boolean;
  onToggleProtectDocument?: () => void;
}

export const ReviewToolbar: React.FC<ReviewToolbarProps> = React.memo(({
  isActive,
  onToggle,
  detectedErrors = [],
  onApplyCorrection,
  onApplyAllCorrections,
  onOpenProofreader,
  onOpenRevisionHistory,
  onAddComment,
  onApplyAiSuggestion,
  isTrackChangesEnabled = false,
  onToggleTrackChanges,
  isDocumentProtected = false,
  onToggleProtectDocument,
}) => {
  const [showGeminiAssistant, setShowGeminiAssistant] = useState(false);
  const firstError = detectedErrors[0];

  const getSelectedOrCurrentText = () => {
    const sel = window.getSelection();
    if (sel && !sel.isCollapsed && sel.toString().trim().length > 0) {
      return sel.toString().trim();
    }
    const editorEl = document.querySelector('[data-doc-editor="true"]') as HTMLElement | null;
    if (editorEl) {
      return (editorEl.innerText || '').trim().slice(0, 1000);
    }
    return 'طلب اعتماد وتطبيق الإجراءات القضائية الإدارية';
  };

  return (
    <div
      dir="rtl"
      onMouseDown={(e) => {
        const t = e.target as HTMLElement;
        if (t.closest('button') && !t.closest('input, select, textarea, label')) {
          e.preventDefault();
        }
      }}
      className="review-toolbar w-full flex flex-col gap-1 px-2 py-1 bg-gradient-to-b from-sky-50 via-sky-100/85 to-blue-100/75 border-b border-sky-200/80 text-[11px] box-border select-none"
    >
      {/* السطر الأول: التدقيق الإملائي والنحوي الذكي + الحالة الفورية + التصحيح السريع */}
      <div className="ribbon-scroll-row gap-1.5">
        {/* زر التفعيل الأساسي للتدقيق الإملائي والنحوي الذكي */}
        <button
          type="button"
          onClick={onToggle}
          aria-pressed={isActive}
          className={`h-[28px] px-2.5 rounded-lg border flex items-center gap-1.5 cursor-pointer shrink-0 transition shadow-2xs ${
            isActive
              ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
              : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
          }`}
          title="تفعيل أو إيقاف الفحص الذكي داخل المستند مع تظليل الأخطاء بالخط المتعرج"
        >
          <Sparkles className={`w-3.5 h-3.5 shrink-0 ${isActive ? 'text-amber-700' : 'text-amber-500'}`} />
          <span>التدقيق الإملائي والنحوي الذكي</span>
          {isActive && (
            <span className="text-[10px] font-bold text-amber-900">(مفعل)</span>
          )}
        </button>

        {/* زر التدقيق الإملائي العربي */}
        <SpellCheckToolbarButton />

        <div className="w-px h-4 bg-sky-300/65 shrink-0" />

        {/* شريط الحالة الفورية والنتائج */}
        <span className="text-[11px] text-slate-700 font-medium shrink-0 flex items-center gap-1.5">
          {isActive ? (
            detectedErrors.length === 0 ? (
              <>
                <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                <span>جاري مراقبة الصياغة القانونية والإملائية... سليم لغوياً</span>
              </>
            ) : (
              <span>جاري مراقبة الصياغة القانونية والإملائية...</span>
            )
          ) : (
            <span>انقر للتفعيل والفحص الفوري</span>
          )}
        </span>

        {/* أزرار التصحيح السريع عند رصد أخطاء */}
        {isActive && detectedErrors.length > 0 && (
          <div className="flex items-center gap-1.5 shrink-0">
            {firstError && onApplyCorrection && (
              <button
                type="button"
                onClick={() => onApplyCorrection(firstError.word, firstError.suggestion)}
                className="h-[26px] px-2 rounded-lg bg-rose-50 hover:bg-rose-100 border border-rose-300 text-rose-800 text-[10.5px] font-bold flex items-center gap-1 cursor-pointer transition shrink-0"
                title={firstError.explanation || `تصحيح "${firstError.word}" إلى "${firstError.suggestion}"`}
              >
                <span>
                  {detectedErrors.length} تنبيه: {firstError.word} ← {firstError.suggestion}
                </span>
              </button>
            )}
            {onApplyAllCorrections && (
              <button
                type="button"
                onClick={onApplyAllCorrections}
                className="h-[26px] px-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[10.5px] font-bold flex items-center gap-1 cursor-pointer transition shrink-0"
                title="تطبيق جميع التصحيحات المقترحة دفعة واحدة"
              >
                <CheckCheck className="w-3 h-3 shrink-0" />
                <span>تصحيح الكل</span>
              </button>
            )}
          </div>
        )}
      </div>

      {/* السطر الثاني: مساعد Gemini AI، المصحح الشامل، المحفوظات، التعليقات، تعقب التغييرات، الحماية */}
      <div className="ribbon-scroll-row gap-1.5">
        {/* مساعد الذكاء الاصطناعي Gemini AI */}
        <div className="relative">
          <button
            type="button"
            onClick={() => setShowGeminiAssistant(!showGeminiAssistant)}
            className="h-[28px] px-2.5 bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-700 hover:to-indigo-700 text-white rounded-lg font-bold text-[11px] flex items-center gap-1.5 shrink-0 cursor-pointer shadow-2xs transition"
            title="مساعد الذكاء الاصطناعي لتحسين وتدقيق الصياغة عبر Gemini AI"
          >
            <Sparkles className="w-3.5 h-3.5 text-amber-300 animate-spin-slow shrink-0" />
            <span>مساعد Gemini AI</span>
          </button>
          {showGeminiAssistant && (
            <div className="absolute top-full right-0 mt-1 z-[99999]">
              <GeminiReviewAssistant
                initialText={getSelectedOrCurrentText()}
                onApplySuggestion={(suggestion) => {
                  if (onApplyAiSuggestion) {
                    onApplyAiSuggestion(suggestion);
                  }
                  setShowGeminiAssistant(false);
                }}
                onClose={() => setShowGeminiAssistant(false)}
              />
            </div>
          )}
        </div>

        <div className="w-px h-4 bg-sky-300/65 shrink-0" />

        {/* المصحح الشامل في نافذة متقدمة */}
        {onOpenProofreader && (
          <button
            type="button"
            onClick={onOpenProofreader}
            className="h-[28px] px-2.5 bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] flex items-center gap-1 shrink-0 cursor-pointer transition shadow-2xs"
            title="فتح نافذة المصحح اللغوي والقانوني الشامل"
          >
            <Wand2 className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
            <span>المصحح الشامل</span>
          </button>
        )}

        {/* محفوظات التعديلات */}
        {onOpenRevisionHistory && (
          <button
            type="button"
            onClick={onOpenRevisionHistory}
            className="h-[28px] px-2.5 bg-[#eef3f9] hover:bg-sky-100/80 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] flex items-center gap-1 shrink-0 cursor-pointer transition shadow-2xs"
            title="استعراض وحفظ النسخ الاحتياطية السابقة للمستند"
          >
            <History className="w-3.5 h-3.5 text-amber-600 shrink-0" />
            <span>محفوظات التعديلات</span>
          </button>
        )}

        {/* إضافة تعليق مراجع */}
        {onAddComment && (
          <button
            type="button"
            onClick={onAddComment}
            className="h-[28px] px-2.5 bg-[#eef3f9] hover:bg-amber-50 border border-slate-300/80 text-slate-800 rounded-lg font-semibold text-[11px] flex items-center gap-1 shrink-0 cursor-pointer transition shadow-2xs"
            title="إضافة تعليق وملاحظة مراجعة للنص المحدد"
          >
            <MessageSquarePlus className="w-3.5 h-3.5 text-amber-700 shrink-0" />
            <span>إضافة تعليق</span>
          </button>
        )}

        <div className="w-px h-4 bg-sky-300/65 shrink-0" />

        {/* تعقب التغييرات */}
        {onToggleTrackChanges && (
          <button
            type="button"
            onClick={onToggleTrackChanges}
            className={`h-[28px] px-2.5 rounded-lg text-[11px] border flex items-center gap-1 shrink-0 cursor-pointer transition shadow-2xs ${
              isTrackChangesEnabled
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
            }`}
            title="تعقب التغييرات والتعديلات في المستند"
          >
            <History className={`w-3.5 h-3.5 shrink-0 ${isTrackChangesEnabled ? 'text-amber-800' : 'text-emerald-600'}`} />
            <span>تعقب التغييرات {isTrackChangesEnabled ? '(مفعل)' : ''}</span>
          </button>
        )}

        {/* حماية التحرير */}
        {onToggleProtectDocument && (
          <button
            type="button"
            onClick={onToggleProtectDocument}
            className={`h-[28px] px-2.5 rounded-lg text-[11px] border flex items-center gap-1 shrink-0 cursor-pointer transition shadow-2xs ${
              isDocumentProtected
                ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 text-amber-950 border-amber-400 font-bold'
                : 'bg-[#eef3f9] text-slate-800 border-slate-300/80 hover:bg-sky-100/80 font-semibold'
            }`}
            title="حماية وتقييد التحرير في المستند (قراءة فقط)"
          >
            {isDocumentProtected ? (
              <Lock className="w-3.5 h-3.5 text-amber-800 shrink-0" />
            ) : (
              <Unlock className="w-3.5 h-3.5 text-slate-500 shrink-0" />
            )}
            <ShieldCheck className={`w-3.5 h-3.5 shrink-0 ${isDocumentProtected ? 'text-amber-800' : 'text-rose-600'}`} />
            <span>{isDocumentProtected ? 'المستند محمي' : 'حماية التحرير'}</span>
          </button>
        )}
      </div>
    </div>
  );
});
