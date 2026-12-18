import { useState, useCallback } from 'react';
import { checkTextSpelling, getIgnoredWords, isWordIgnoredOrInDictionary } from '../utils/spellChecker';

export interface SmartSpellError {
  word: string;
  suggestion: string;
  index: number;
  explanation?: string;
  type?: string;
}

// قاموس تنبيهات قانونية وصياغية إضافية متخصصة في المحاكم والعقود والمذكرات العربية
const LEGAL_CONTEXT_RULES: Record<string, { suggestion: string; explanation: string }> = {
  'القعفر': { suggestion: 'القفر', explanation: 'تصحيح اسم المحكمة/الجهة: القفر' },
  'الأبتدائي': { suggestion: 'الابتدائي', explanation: 'همزة وصل في المصدر الخماسي (الابتدائي)' },
  'الأبتدائية': { suggestion: 'الابتدائية', explanation: 'همزة وصل في (الابتدائية)' },
  'الأستئناف': { suggestion: 'الاستئناف', explanation: 'همزة وصل في المصدر السداسي (الاستئناف)' },
  'إستئناف': { suggestion: 'استئناف', explanation: 'همزة وصل في المصدر السداسي (استئناف)' },
  'المحكمه': { suggestion: 'المحكمة', explanation: 'تكتب بالتاء المربوطة (المحكمة)' },
  'القضيه': { suggestion: 'القضية', explanation: 'تكتب بالتاء المربوطة (القضية)' },
  'اللائحه': { suggestion: 'اللائحة', explanation: 'تكتب بالتاء المربوطة (اللائحة)' },
  'الدعوي': { suggestion: 'الدعوى', explanation: 'تكتب بالألف المقصورة (الدعوى)' },
  'المدعي عليه': { suggestion: 'المدعى عليه', explanation: 'الصياغة القانونية الصحيحة (المدعى عليه)' },
  'أستلام': { suggestion: 'استلام', explanation: 'همزة وصل في المصدر السداسي (استلام)' },
  'إثباتات': { suggestion: 'أدلة وإثباتات', explanation: 'تنبيه صياغة قانونية أدق' },
};

const WORD_TOKEN_REGEX = /[\u0600-\u06FFa-zA-Z]+/g;
const WORD_CHAR_REGEX = /[\u0600-\u06FFa-zA-Z0-9\u0660-\u0669]/;

export const useSmartSpellChecker = () => {
  const [isSpellCheckerActive, setIsSpellCheckerActive] = useState(false);
  const [detectedErrors, setDetectedErrors] = useState<SmartSpellError[]>([]);

  const getEditorContainers = useCallback((): HTMLElement[] => {
    if (typeof document === 'undefined') return [];
    const nodes = Array.from(
      document.querySelectorAll('.editor-content, [data-doc-editor="true"]')
    ) as HTMLElement[];
    return Array.from(new Set(nodes));
  }, []);

  const clearSmartHighlightsInDOM = useCallback(() => {
    const containers = getEditorContainers();
    containers.forEach((editor) => {
      editor.querySelectorAll('.grammar-error').forEach((el) => {
        const parent = el.parentNode;
        if (parent) {
          parent.replaceChild(document.createTextNode(el.textContent || ''), el);
          parent.normalize();
        }
      });
    });
  }, [getEditorContainers]);

  const scanTextForErrors = useCallback((rawText: string): SmartSpellError[] => {
    const found: SmartSpellError[] = [];
    const seenWords = new Set<string>();
    const ignored = getIgnoredWords();
    const text = rawText || '';

    // 1. فحص العبارات القانونية المركبة أولاً
    for (const [phrase, rule] of Object.entries(LEGAL_CONTEXT_RULES)) {
      if (phrase.includes(' ') && text.includes(phrase) && !seenWords.has(phrase) && !isWordIgnoredOrInDictionary(phrase, ignored)) {
        seenWords.add(phrase);
        found.push({
          word: phrase,
          suggestion: rule.suggestion,
          index: found.length,
          explanation: rule.explanation,
          type: 'legal',
        });
      }
    }

    // 2. فحص الكلمات المفردة بالمحرك الإملائي والقواعد القانونية
    const tokens = text.match(WORD_TOKEN_REGEX) || [];
    for (const token of tokens) {
      if (token.length <= 1 || seenWords.has(token) || isWordIgnoredOrInDictionary(token, ignored)) continue;

      if (LEGAL_CONTEXT_RULES[token]) {
        const rule = LEGAL_CONTEXT_RULES[token];
        seenWords.add(token);
        found.push({
          word: token,
          suggestion: rule.suggestion,
          index: found.length,
          explanation: rule.explanation,
          type: 'legal',
        });
        continue;
      }

      const spellMatches = checkTextSpelling(token);
      if (spellMatches.length > 0 && spellMatches[0].suggestions.length > 0) {
        seenWords.add(token);
        found.push({
          word: token,
          suggestion: spellMatches[0].suggestions[0],
          index: found.length,
          explanation: spellMatches[0].explanation,
          type: spellMatches[0].type,
        });
      }
    }

    return found;
  }, []);

  const highlightErrorsInDOM = useCallback(
    (errors: SmartSpellError[]) => {
      const containers = getEditorContainers();
      if (containers.length === 0 || errors.length === 0) return;

      const activeSel = typeof window !== 'undefined' ? window.getSelection() : null;
      const caretNode = activeSel && activeSel.rangeCount > 0 ? activeSel.anchorNode : null;

      containers.forEach((editor) => {
        errors.forEach((err) => {
          const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT, null);
          const matchingTextNodes: Text[] = [];
          let current: Node | null;
          while ((current = walker.nextNode())) {
            if (caretNode && current === caretNode && document.activeElement === editor) {
              continue;
            }
            const parentEl = current.parentElement;
            if (
              parentEl &&
              parentEl.tagName !== 'A' &&
              !parentEl.classList.contains('grammar-error') &&
              !parentEl.classList.contains('spellcheck-error') &&
              !parentEl.classList.contains('arabic-spell-error') &&
              current.nodeValue &&
              current.nodeValue.includes(err.word)
            ) {
              matchingTextNodes.push(current as Text);
            }
          }

          matchingTextNodes.forEach((textNode) => {
            const val = textNode.nodeValue || '';
            const frag = document.createDocumentFragment();
            let cursor = 0;
            let changed = false;

            while (cursor < val.length) {
              const foundIdx = val.indexOf(err.word, cursor);
              if (foundIdx === -1) break;
              const charBefore = foundIdx > 0 ? val[foundIdx - 1] : '';
              const charAfter = foundIdx + err.word.length < val.length ? val[foundIdx + err.word.length] : '';
              const hasWordBoundaryBefore = !charBefore || !WORD_CHAR_REGEX.test(charBefore);
              const hasWordBoundaryAfter = !charAfter || !WORD_CHAR_REGEX.test(charAfter);

              if (hasWordBoundaryBefore && hasWordBoundaryAfter) {
                if (foundIdx > cursor) {
                  frag.appendChild(document.createTextNode(val.slice(cursor, foundIdx)));
                }
                const span = document.createElement('span');
                span.className = 'grammar-error spellcheck-error';
                span.textContent = err.word;
                span.setAttribute('data-word', err.word);
                span.setAttribute('data-suggestions', err.suggestion);
                span.setAttribute('data-explanation', err.explanation || 'تنبيه لغوي ونحوي');
                span.setAttribute('data-type', err.type || 'smart-grammar');
                span.title = `تصحيح مقترح: ${err.suggestion}`;
                frag.appendChild(span);
                changed = true;
                cursor = foundIdx + err.word.length;
              } else {
                frag.appendChild(document.createTextNode(val.slice(cursor, foundIdx + 1)));
                cursor = foundIdx + 1;
              }
            }

            if (changed) {
              if (cursor < val.length) {
                frag.appendChild(document.createTextNode(val.slice(cursor)));
              }
              textNode.parentNode?.replaceChild(frag, textNode);
            }
          });
        });
      });
    },
    [getEditorContainers]
  );

  const toggleSmartSpellCheck = useCallback(
    (editorContent?: string) => {
      if (isSpellCheckerActive) {
        setIsSpellCheckerActive(false);
        setDetectedErrors([]);
        clearSmartHighlightsInDOM();
        return;
      }

      setIsSpellCheckerActive(true);
      clearSmartHighlightsInDOM();

      const containers = getEditorContainers();
      let combinedText = containers.map((c) => c.innerText || c.textContent || '').join('\n').trim();
      if (!combinedText && editorContent && typeof DOMParser !== 'undefined') {
        try {
          const parsed = new DOMParser().parseFromString(`<div>${editorContent}</div>`, 'text/html');
          combinedText = parsed.body.textContent || '';
        } catch {
          combinedText = editorContent.replace(/<[^>]+>/g, ' ');
        }
      }

      const found = scanTextForErrors(combinedText);
      setDetectedErrors(found);
      if (found.length > 0) {
        highlightErrorsInDOM(found);
      }
    },
    [
      isSpellCheckerActive,
      clearSmartHighlightsInDOM,
      getEditorContainers,
      scanTextForErrors,
      highlightErrorsInDOM,
    ]
  );

  const applySmartCorrection = useCallback(
    (word: string, suggestion: string) => {
      const containers = getEditorContainers();
      let replacedAny = false;

      containers.forEach((editor) => {
        editor.querySelectorAll('.grammar-error').forEach((el) => {
          const targetWord = el.getAttribute('data-word') || el.textContent || '';
          if (targetWord === word) {
            el.replaceWith(document.createTextNode(suggestion));
            replacedAny = true;
          }
        });

        if (replacedAny) {
          editor.normalize();
          editor.dispatchEvent(new Event('input', { bubbles: true }));
        }
      });

      setDetectedErrors((prev) => prev.filter((item) => item.word !== word));
    },
    [getEditorContainers]
  );

  const applyAllSmartCorrections = useCallback(() => {
    if (detectedErrors.length === 0) return;
    const containers = getEditorContainers();
    const errorMap = new Map<string, string>(detectedErrors.map((e) => [e.word, e.suggestion]));

    containers.forEach((editor) => {
      let changed = false;
      editor.querySelectorAll('.grammar-error').forEach((el) => {
        const targetWord = el.getAttribute('data-word') || el.textContent || '';
        const fix = errorMap.get(targetWord);
        if (fix) {
          el.replaceWith(document.createTextNode(fix));
          changed = true;
        }
      });

      if (changed) {
        editor.normalize();
        editor.dispatchEvent(new Event('input', { bubbles: true }));
      }
    });

    setDetectedErrors([]);
  }, [detectedErrors, getEditorContainers]);

  return {
    isSpellCheckerActive,
    toggleSmartSpellCheck,
    detectedErrors,
    applySmartCorrection,
    applyAllSmartCorrections,
  };
};
