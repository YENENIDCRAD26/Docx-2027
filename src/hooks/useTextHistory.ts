import { useState, useCallback, useRef } from 'react';

export interface UseTextHistoryResult {
  currentText: string;
  recordChange: (newText: string) => void;
  undo: () => string | null;
  redo: () => string | null;
  resetHistory: (nextInitial: string) => void;
  canUndo: boolean;
  canRedo: boolean;
  undoCount: number;
  redoCount: number;
}

/**
 * خطاف تاريخ النصوص الكتابية (Text-Only Undo / Redo)
 * يسجل التغييرات النصية فقط دون التأثير على إعدادات الورقة أو التخطيط.
 */
export function useTextHistory(initialState: string): UseTextHistoryResult {
  const [history, setHistory] = useState<string[]>([initialState]);
  const [currentIndex, setCurrentIndex] = useState<number>(0);

  const historyRef = useRef<string[]>([initialState]);
  const indexRef = useRef<number>(0);

  // تسجيل تغيير نصي جديد
  const recordChange = useCallback((newText: string) => {
    const activeIdx = indexRef.current;
    const sliced = historyRef.current.slice(0, activeIdx + 1);

    // تجنب التكرار إذا لم يحدث تغير نصي فعلي
    if (sliced[sliced.length - 1] === newText) {
      return;
    }

    const nextHistory = [...sliced, newText].slice(-100);
    const nextIndex = nextHistory.length - 1;

    historyRef.current = nextHistory;
    indexRef.current = nextIndex;
    setHistory(nextHistory);
    setCurrentIndex(nextIndex);
  }, []);

  // تراجع (Undo)
  const undo = useCallback((): string | null => {
    if (indexRef.current > 0) {
      const newIndex = indexRef.current - 1;
      indexRef.current = newIndex;
      setCurrentIndex(newIndex);
      return historyRef.current[newIndex] ?? null;
    }
    return null;
  }, []);

  // تقدم (Redo)
  const redo = useCallback((): string | null => {
    if (indexRef.current < historyRef.current.length - 1) {
      const newIndex = indexRef.current + 1;
      indexRef.current = newIndex;
      setCurrentIndex(newIndex);
      return historyRef.current[newIndex] ?? null;
    }
    return null;
  }, []);

  // إعادة ضبط السجل لمحتوى جديد (عند فتح مستند أو إنشاء ورقة جديدة)
  const resetHistory = useCallback((nextInitial: string) => {
    historyRef.current = [nextInitial];
    indexRef.current = 0;
    setHistory([nextInitial]);
    setCurrentIndex(0);
  }, []);

  return {
    currentText: history[currentIndex] ?? initialState,
    recordChange,
    undo,
    redo,
    resetHistory,
    canUndo: currentIndex > 0,
    canRedo: currentIndex < history.length - 1,
    undoCount: currentIndex,
    redoCount: Math.max(0, history.length - 1 - currentIndex),
  };
}
