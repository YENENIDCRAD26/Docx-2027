import React, { useState } from 'react';
import { Capacitor } from '@capacitor/core';
import { Sparkles, Loader2, Check, Wand2, X } from 'lucide-react';
import { isOfflineModeActive } from '../../services/offlineModeManager';
import { callWordAi } from '../../services/wordAiClient';

interface GeminiReviewAssistantProps {
  initialText?: string;
  onApplySuggestion?: (suggestion: string) => void;
  onClose?: () => void;
}

export const GeminiReviewAssistant: React.FC<GeminiReviewAssistantProps> = ({
  initialText = '',
  onApplySuggestion,
  onClose
}) => {
  const [loading, setLoading] = useState(false);
  const [suggestion, setSuggestion] = useState('');
  const [activeStyle, setActiveStyle] = useState<'official' | 'creative' | null>(null);
  const [applied, setApplied] = useState(false);

  const analyzeWithGemini = async (style: 'official' | 'creative') => {
    setLoading(true);
    setActiveStyle(style);
    setSuggestion('');
    setApplied(false);

    const selectedOrCurrentText =
      initialText ||
      window.getSelection()?.toString()?.trim() ||
      'يتم تسليم الأعيان والمبالغ وفق اللائحة والقرارات التنفيذية.';

    try {
      if (!isOfflineModeActive() && !Capacitor.isNativePlatform()) {
        const res = await fetch('/api/gemini-review', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ text: selectedOrCurrentText, style })
        });
        const data = await res.json().catch(() => null);
        if (res.ok && data && data.suggestion) {
          setSuggestion(data.suggestion);
          return;
        }
      }

      const localAi = await callWordAi({
        action: 'rewrite',
        text: selectedOrCurrentText,
        style: style === 'official' ? 'legal' : 'eloquent',
      });
      if (localAi?.result) {
        setSuggestion(localAi.result);
      } else {
        throw new Error('لم يتم استرجاع اقتراح');
      }
    } catch {
      const localAi = await callWordAi({
        action: 'rewrite',
        text: selectedOrCurrentText,
        style: style === 'official' ? 'legal' : 'eloquent',
      }, { preferLocalFast: true });
      setSuggestion(localAi.result || selectedOrCurrentText);
    } finally {
      setLoading(false);
    }
  };

  const handleApply = () => {
    if (onApplySuggestion && suggestion) {
      const cleanSuggestion = suggestion.replace(/^اقتراح الصياغة (الرسمية|الإبداعية):\s*"?/g, '').replace(/"$/g, '');
      onApplySuggestion(cleanSuggestion);
      setApplied(true);
      setTimeout(() => {
        setApplied(false);
        if (onClose) onClose();
      }, 1200);
    } else {
      setApplied(true);
      setTimeout(() => setApplied(false), 2000);
    }
  };

  return (
    <div className="gemini-review-dropdown bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl shadow-xl p-3.5 w-80 direction-rtl text-right text-xs font-sans select-none" dir="rtl">
      <div className="flex items-center justify-between font-bold text-blue-700 dark:text-blue-400 mb-2.5 pb-1 border-b border-slate-100 dark:border-slate-800">
        <div className="flex items-center gap-1.5">
          <Sparkles className="w-4 h-4 text-amber-500 animate-spin-slow" />
          <span className="text-sm font-extrabold text-slate-900 dark:text-white">✨ تحسين الصياغة عبر Gemini AI</span>
        </div>
        {onClose && (
          <button onClick={onClose} className="text-slate-400 hover:text-slate-600 p-0.5 rounded cursor-pointer">
            <X className="w-3.5 h-3.5" />
          </button>
        )}
      </div>

      <div className="flex gap-2 mb-2.5">
        <button 
          type="button"
          onClick={() => analyzeWithGemini('official')} 
          disabled={loading}
          className={`flex-1 p-2 rounded-xl border text-xs font-bold transition flex items-center justify-center gap-1 cursor-pointer ${
            activeStyle === 'official' 
              ? 'bg-blue-600 text-white border-blue-700 shadow-xs' 
              : 'bg-slate-50 dark:bg-slate-800 hover:bg-blue-50 dark:hover:bg-blue-950/40 text-slate-700 dark:text-slate-200 border-slate-200 dark:border-slate-700'
          }`}
        >
          <Wand2 className="w-3.5 h-3.5 text-blue-400" />
          <span>أسلوب رسمي دقيق</span>
        </button>
        <button 
          type="button"
          onClick={() => analyzeWithGemini('creative')} 
          disabled={loading}
          className={`flex-1 p-2 rounded-xl border text-xs font-bold transition flex items-center justify-center gap-1 cursor-pointer ${
            activeStyle === 'creative' 
              ? 'bg-indigo-600 text-white border-indigo-700 shadow-xs' 
              : 'bg-slate-50 dark:bg-slate-800 hover:bg-indigo-50 dark:hover:bg-indigo-950/40 text-slate-700 dark:text-slate-200 border-slate-200 dark:border-slate-700'
          }`}
        >
          <Sparkles className="w-3.5 h-3.5 text-amber-400" />
          <span>أسلوب بليغ / إبداعي</span>
        </button>
      </div>

      {loading && (
        <div className="text-center text-slate-500 py-3 flex items-center justify-center gap-2 font-bold text-xs">
          <Loader2 className="w-4 h-4 text-blue-600 animate-spin" />
          <span>جاري التحليل والصياغة عبر Gemini AI...</span>
        </div>
      )}

      {suggestion && !loading && (
        <div className="mt-2 p-3 bg-blue-50/80 dark:bg-blue-950/40 border border-blue-200 dark:border-blue-900/60 rounded-xl text-slate-800 dark:text-slate-100 animate-in fade-in">
          <p className="font-bold text-[11px] text-blue-900 dark:text-blue-300 mb-1 flex items-center justify-between">
            <span>النتيجة المقترحة:</span>
            <span className="text-[9.5px] bg-blue-200 dark:bg-blue-800 text-blue-900 dark:text-blue-200 px-1.5 py-0.2 rounded font-mono font-bold">Gemini AI</span>
          </p>
          <p className="text-xs leading-relaxed font-medium bg-white dark:bg-slate-900 p-2 rounded-lg border border-blue-100 dark:border-blue-900/40">
            {suggestion}
          </p>

          <button 
            type="button"
            onClick={handleApply} 
            className={`mt-2 py-1.5 px-3 rounded-xl w-full text-center font-bold text-xs transition flex items-center justify-center gap-1.5 shadow-xs cursor-pointer ${
              applied 
                ? 'bg-emerald-600 text-white' 
                : 'bg-blue-600 hover:bg-blue-700 active:scale-98 text-white'
            }`}
          >
            {applied ? (
              <>
                <Check className="w-4 h-4" />
                <span>تم استبدال واعتتماد النص بنجاح ✓</span>
              </>
            ) : (
              <>
                <Check className="w-4 h-4" />
                <span>اعتمد التعديل والتطبيق في المستند</span>
              </>
            )}
          </button>
        </div>
      )}
    </div>
  );
};
