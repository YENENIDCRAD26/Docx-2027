/**
 * Hook for Paragraph Alignment and Formatting Management in Mazen Docs PRO
 * Connects directly to WordEditor and WordHomeTab components.
 */

import React, { useState, useCallback } from 'react';
import { WordAlignmentType, applyWordParagraphAlignment } from '../utils/paragraphAlignmentEngine';
import { clearFormattingInParagraphs } from '../utils/formattingUtils';

export interface UseParagraphAlignmentOptions {
  pageRefs: React.MutableRefObject<(HTMLDivElement | null)[]>;
  activePageIndex: number;
  isFormattingRef: React.MutableRefObject<boolean>;
  syncPageFromDom: (pageIndex: number) => void;
  checkOverflowAfterFormat?: (pageIndex: number) => void;
}

export function useParagraphAlignment(options: UseParagraphAlignmentOptions) {
  const {
    pageRefs,
    activePageIndex,
    isFormattingRef,
    syncPageFromDom,
    checkOverflowAfterFormat,
  } = options;

  const [activeAlign, setActiveAlign] = useState<WordAlignmentType>('right');

  const handleAlign = useCallback(
    (align: WordAlignmentType) => {
      const sel = window.getSelection();
      let resolvedPageIndex = activePageIndex;
      let targetPageEl: HTMLDivElement | null = null;

      if (sel && sel.rangeCount > 0) {
        const anchorNode = sel.getRangeAt(0).startContainer;
        const foundIdx = pageRefs.current.findIndex(
          (el) => Boolean(el && el.contains(anchorNode))
        );
        if (foundIdx !== -1) {
          resolvedPageIndex = foundIdx;
          targetPageEl = pageRefs.current[foundIdx] || null;
        }
      }

      if (!targetPageEl) {
        targetPageEl = pageRefs.current[activePageIndex] || null;
      }
      if (!targetPageEl) return;

      applyWordParagraphAlignment(align, {});
      setActiveAlign(align);
      syncPageFromDom(resolvedPageIndex);
      if (checkOverflowAfterFormat) {
        requestAnimationFrame(() => {
          checkOverflowAfterFormat(resolvedPageIndex);
        });
      }
    },
    [pageRefs, activePageIndex, isFormattingRef, syncPageFromDom, checkOverflowAfterFormat]
  );

  const handleClearFormat = useCallback(() => {
    let resolvedPageIndex = activePageIndex;
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const anchorNode = sel.getRangeAt(0).startContainer;
      const foundIdx = pageRefs.current.findIndex(
        (el) => Boolean(el && el.contains(anchorNode))
      );
      if (foundIdx !== -1) {
        resolvedPageIndex = foundIdx;
      }
    }

    const success = clearFormattingInParagraphs();
    if (success) {
      syncPageFromDom(resolvedPageIndex);
      if (checkOverflowAfterFormat) {
        requestAnimationFrame(() => {
          checkOverflowAfterFormat(resolvedPageIndex);
        });
      }
    }
    return success;
  }, [pageRefs, activePageIndex, syncPageFromDom, checkOverflowAfterFormat]);

  return {
    activeAlign,
    setActiveAlign,
    handleAlign,
    handleClearFormat,
  };
}
