import { useState, useCallback, useEffect } from 'react';
import { checkTextSpelling, getIgnoredWords, ignoreWordLocally } from '../utils/spellChecker';

// القاموس الأساسي الافتراضي للكلمات العربية والقانونية الشائعة
const BASE_ARABIC_DICTIONARY: Record<string, string[]> = {
  القعفر: ['القفر', 'الجعفر'],
  مسؤول: ['مسئول'],
  المهندس: ['الهندس'],
  الأبتدائية: ['الابتدائية'],
  الابتدائيه: ['الابتدائية'],
  الأبتدائي: ['الابتدائي'],
  الأستئناف: ['الاستئناف'],
  إستئناف: ['استئناف'],
  المحكمه: ['المحكمة'],
  القضيه: ['القضية'],
  اللائحه: ['اللائحة'],
  الدعوي: ['الدعوى'],
  أستلام: ['استلام'],
  إستلام: ['استلام'],
};

const STORAGE_KEY = 'custom_arabic_dictionary';

export function useArabicSpellChecker() {
  const [isCheckingActive, setIsCheckingActive] = useState(false);
  const [errorCount, setErrorCount] = useState(0);
  const [customDictionary, setCustomDictionary] = useState<string[]>([]);

  // تحميل الكلمات المخصصة من التخزين المحلي عند بدء التشغيل ومزامنتها عند التحديث
  useEffect(() => {
    const loadDictionary = () => {
      try {
        const saved = localStorage.getItem(STORAGE_KEY);
        const parsed = saved ? JSON.parse(saved) : [];
        const baseList = Array.isArray(parsed) ? parsed.filter((w) => typeof w === 'string') : [];
        const merged = Array.from(new Set([...baseList, ...Array.from(getIgnoredWords())]));
        setCustomDictionary(merged);
      } catch (e) {
        console.error('فشل تحميل القاموس المخصص من التخزين المحلي', e);
      }
    };

    loadDictionary();

    const handleUpdated = () => {
      loadDictionary();
      const remainingErrors = document.querySelectorAll('.arabic-spell-error').length;
      setErrorCount(remainingErrors);
    };

    window.addEventListener('custom-arabic-dictionary-updated', handleUpdated);
    return () => {
      window.removeEventListener('custom-arabic-dictionary-updated', handleUpdated);
    };
  }, []);

  // دالة لإضافة كلمة جديدة إلى القاموس المخصص وحفظها في localStorage
  const addWordToCustomDictionary = useCallback((word: string) => {
    const cleanWord = word.replace(/[^\u0600-\u06FF]/g, '') || word.trim();
    if (!cleanWord) return;

    setCustomDictionary((prev) => {
      if (prev.includes(cleanWord)) return prev;
      const updated = [...prev, cleanWord];
      try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(updated));
      } catch (e) {
        console.error('فشل حفظ الكلمة في التخزين المحلي', e);
      }
      return updated;
    });

    ignoreWordLocally(cleanWord);

    // إزالة التسطير الأحمر فوراً عن أي تكرار لهذه الكلمة في المحرر
    document.querySelectorAll('.arabic-spell-error').forEach((el) => {
      const targetWord = el.getAttribute('data-word') || el.textContent || '';
      if (targetWord === cleanWord || targetWord.replace(/[^\u0600-\u06FF]/g, '') === cleanWord) {
        const parent = el.parentNode;
        if (parent) {
          parent.replaceChild(document.createTextNode(el.textContent || ''), el);
          parent.normalize();
        }
      }
    });
    setErrorCount(document.querySelectorAll('.arabic-spell-error').length);
  }, []);

  const getEditorContainers = useCallback((): HTMLElement[] => {
    if (typeof document === 'undefined') return [];
    const nodes = Array.from(
      document.querySelectorAll('.editor-content, [data-doc-editor="true"]')
    ) as HTMLElement[];
    return Array.from(new Set(nodes));
  }, []);

  const clearSpellCheck = useCallback(() => {
    const containers = getEditorContainers();
    const targets =
      containers.length > 0
        ? containers.flatMap((c) => Array.from(c.querySelectorAll('.arabic-spell-error')))
        : Array.from(document.querySelectorAll('.arabic-spell-error'));

    targets.forEach((el) => {
      const parent = el.parentNode;
      if (parent) {
        parent.replaceChild(document.createTextNode(el.textContent || ''), el);
        parent.normalize();
      }
    });
    setErrorCount(0);
    setIsCheckingActive(false);
  }, [getEditorContainers]);

  // دالة فحص وتخطيط الأخطاء بصرياً داخل محرر الـ contentEditable
  const runSpellCheck = useCallback(() => {
    const containers = getEditorContainers();
    if (containers.length === 0) return;

    const ignoredSet = new Set([...customDictionary, ...Array.from(getIgnoredWords())]);

    // إزالة أي تمييز سابق قبل إعادة الفحص
    containers.forEach((editor) => {
      editor.querySelectorAll('.arabic-spell-error').forEach((el) => {
        const parent = el.parentNode;
        if (parent) {
          parent.replaceChild(document.createTextNode(el.textContent || ''), el);
          parent.normalize();
        }
      });
    });

    let detectedTotal = 0;

    containers.forEach((editor) => {
      // جمع العقد النصية أولاً قبل تعديل الـ DOM لتفادي توقف TreeWalker
      const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT, null);
      const textNodes: Text[] = [];
      let current: Node | null;
      while ((current = walker.nextNode())) {
        const parentEl = current.parentElement;
        if (
          parentEl &&
          parentEl.tagName !== 'A' &&
          !parentEl.classList.contains('arabic-spell-error') &&
          !parentEl.classList.contains('spellcheck-error') &&
          !parentEl.classList.contains('grammar-error') &&
          current.nodeValue &&
          current.nodeValue.trim().length > 0
        ) {
          textNodes.push(current as Text);
        }
      }

      textNodes.forEach((textNode) => {
        const text = textNode.nodeValue || '';
        const tokens = text.split(/(\s+)/);
        let hasError = false;
        const fragment = document.createDocumentFragment();

        tokens.forEach((token) => {
          if (!token || /^\s+$/.test(token)) {
            if (token) fragment.appendChild(document.createTextNode(token));
            return;
          }

          const match = token.match(/^([^\u0600-\u06FFa-zA-Z]*)([\u0600-\u06FFa-zA-Z]+)([^\u0600-\u06FFa-zA-Z]*)$/);
          if (!match) {
            fragment.appendChild(document.createTextNode(token));
            return;
          }

          const [, leadingPunct, cleanWord, trailingPunct] = match;

          // تخطي الكلمات المضافة مسبقاً إلى القاموس المخصص (المتجاهَلة)
          if (ignoredSet.has(cleanWord)) {
            fragment.appendChild(document.createTextNode(token));
            return;
          }

          let suggestions = (BASE_ARABIC_DICTIONARY[cleanWord] || []).filter((s) => s !== cleanWord);
          let explanation = 'تنبيه إملائي عربي — انقر لاختيار البديل أو إضافته للقاموس المخصص';

          if (suggestions.length === 0 && cleanWord.length > 1) {
            const matches = checkTextSpelling(cleanWord);
            if (matches.length > 0 && matches[0].suggestions.length > 0) {
              suggestions = matches[0].suggestions.filter((s) => s !== cleanWord);
              if (matches[0].explanation) {
                explanation = matches[0].explanation;
              }
            }
          }

          if (suggestions.length > 0) {
            hasError = true;
            detectedTotal += 1;

            if (leadingPunct) {
              fragment.appendChild(document.createTextNode(leadingPunct));
            }

            const span = document.createElement('span');
            span.className = 'arabic-spell-error spellcheck-error';
            span.textContent = cleanWord;
            span.setAttribute('data-word', cleanWord);
            span.setAttribute('data-suggestions', suggestions.join('|'));
            span.setAttribute('data-explanation', explanation);
            span.setAttribute('data-type', 'arabic-spell');
            span.title = `مقترح التصحيح: ${suggestions.join('، ')}`;
            fragment.appendChild(span);

            if (trailingPunct) {
              fragment.appendChild(document.createTextNode(trailingPunct));
            }
          } else {
            fragment.appendChild(document.createTextNode(token));
          }
        });

        if (hasError && textNode.parentNode) {
          textNode.parentNode.replaceChild(fragment, textNode);
        }
      });
    });

    setErrorCount(detectedTotal);
    setIsCheckingActive(true);
  }, [customDictionary, getEditorContainers]);

  return {
    isCheckingActive,
    errorCount,
    runSpellCheck,
    clearSpellCheck,
    customDictionary,
    addWordToCustomDictionary,
  };
}
