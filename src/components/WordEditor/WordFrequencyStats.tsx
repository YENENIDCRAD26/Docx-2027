import React, { useMemo } from 'react';
import { TrendingUp } from 'lucide-react';

interface WordFrequencyStatsProps {
  documentText: string;
  onSelectWord?: (word: string) => void;
}

export const WordFrequencyStats: React.FC<WordFrequencyStatsProps> = ({ documentText, onSelectWord }) => {
  // استخراج وتحليل الكلمات الأكثر تكراراً
  const wordCounts = useMemo(() => {
    if (!documentText) return [];
    // تنظيف النص وتفكيك الكلمات
    const cleanText = documentText.replace(/[^\w\u0600-\u06FF\s]/gi, '');
    const words = cleanText.split(/\s+/).filter(Boolean);
    const freqMap: { [key: string]: number } = {};

    // أدوات الشطب/الربط الشائعة التي يفضل عدم تضخيم تكرارها
    const stopWords = new Set(['في', 'من', 'على', 'إلى', 'عن', 'مع', 'هذا', 'هذه', 'ذلك', 'التي', 'الذي', 'الذين', 'كان', 'كانت', 'يكون']);

    words.forEach((word) => {
      const trimmed = word.trim();
      if (trimmed.length > 2 && !stopWords.has(trimmed)) { // استثناء الحروف القصيرة جداً
        freqMap[trimmed] = (freqMap[trimmed] || 0) + 1;
      }
    });

    return Object.entries(freqMap)
      .sort((a, b) => b[1] - a[1])
      .slice(0, 10); // أعلى 10 كلمات تكراراً
  }, [documentText]);

  const scrollToWordInDoc = (word: string) => {
    if (onSelectWord) {
      onSelectWord(word);
    }

    const editor = document.querySelector('.document-page') || document.getElementById('word-body-editable') || document.querySelector('[contenteditable="true"]');
    if (!editor) return;

    // البحث في محتوى المستند وتسليط الضوء عليها أو التمرير إليها
    const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT, null);
    let node: Node | null;
    let found = false;

    while ((node = walker.nextNode())) {
      if (node.nodeValue && node.nodeValue.includes(word)) {
        const parent = node.parentElement;
        if (parent) {
          parent.scrollIntoView({ behavior: 'smooth', block: 'center' });
          const origBg = parent.style.backgroundColor;
          const origTransition = parent.style.transition;
          parent.style.transition = 'all 0.3s ease';
          parent.style.backgroundColor = '#fef08a'; // تمييز مؤقت باللون الأصفر
          parent.style.outline = '2px solid #eab308';
          
          setTimeout(() => { 
            parent.style.backgroundColor = origBg || '';
            parent.style.outline = '';
            parent.style.transition = origTransition || '';
          }, 2200);
          
          found = true;
          break;
        }
      }
    }

    if (!found) {
      // البحث الاحتياطي في عناوين وفقرات المحرر
      const el = Array.from(editor.querySelectorAll('p, h1, h2, h3, div, span, td')).find(
        (elem) => elem.textContent?.includes(word)
      );
      if (el) {
        (el as HTMLElement).scrollIntoView({ behavior: 'smooth', block: 'center' });
        const origBg = (el as HTMLElement).style.backgroundColor;
        (el as HTMLElement).style.backgroundColor = '#fef08a';
        setTimeout(() => { (el as HTMLElement).style.backgroundColor = origBg || ''; }, 2200);
      }
    }
  };

  return (
    <div className="stats-panel bg-white dark:bg-slate-900 p-4 border border-slate-200 dark:border-slate-800 rounded-2xl shadow-md direction-rtl text-right font-sans select-none" dir="rtl">
      <div className="flex items-center justify-between pb-2 mb-3 border-b border-slate-100 dark:border-slate-800">
        <h3 className="font-bold text-xs sm:text-sm text-slate-800 dark:text-slate-100 flex items-center gap-1.5">
          <TrendingUp className="w-4 h-4 text-blue-600" />
          <span>الكلمات الأكثر تكراراً في المستند</span>
        </h3>
        <span className="text-[10px] bg-blue-100 text-blue-800 dark:bg-blue-900/60 dark:text-blue-300 px-2 py-0.5 rounded-full font-mono font-bold">
          Top {wordCounts.length}
        </span>
      </div>

      {wordCounts.length === 0 ? (
        <p className="text-xs text-slate-400 py-3 text-center">لا توجد كلمات كافية للتحليل بعد.</p>
      ) : (
        <ul className="space-y-1.5 max-h-56 overflow-y-auto pr-1">
          {wordCounts.map(([word, count], idx) => (
            <li 
              key={idx}
              onClick={() => scrollToWordInDoc(word)}
              className="flex justify-between items-center text-xs p-2 bg-slate-50 dark:bg-slate-800/60 hover:bg-blue-50 dark:hover:bg-blue-950/40 border border-slate-100 dark:border-slate-800 hover:border-blue-300 rounded-xl cursor-pointer transition active:scale-98 group"
              title={`انقر للتمرير المباشر وتمييز كلمة "${word}" في محرر المستند`}
            >
              <div className="flex items-center gap-2">
                <span className="w-5 h-5 rounded-lg bg-blue-100 dark:bg-blue-900/50 text-blue-700 dark:text-blue-300 text-[10px] font-mono font-bold flex items-center justify-center shrink-0">
                  #{idx + 1}
                </span>
                <span className="text-slate-800 dark:text-slate-100 font-bold font-serif group-hover:text-blue-600 transition">
                  {word}
                </span>
              </div>
              <span className="bg-blue-100 dark:bg-blue-900/60 text-blue-800 dark:text-blue-300 px-2 py-0.5 rounded-lg text-[11px] font-bold font-mono">
                {count} تكرار
              </span>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
};
