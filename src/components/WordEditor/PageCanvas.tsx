import React, { useEffect, useRef } from 'react';
import { normalizeEditorListsDirection } from '../../utils/wordHtmlNormalizer';

export interface PageCanvasProps {
  pageId: string;
  pageIdx: number;
  isFirst: boolean;
  content: string;
  isReadMode: boolean;
  suppressSystemKeyboard?: boolean;
  direction: 'rtl' | 'ltr';
  textAlign: 'right' | 'center' | 'left' | 'justify';
  isAllPagesSelected: boolean;
  activeTarget?: 'body' | 'header' | 'footer';
  style: React.CSSProperties;
  registerRef: (el: HTMLDivElement | null) => void;
  onResetInternalScroll: () => void;
  onTargetFocus?: (target: 'body' | 'header' | 'footer') => void;
  onSaveExactRange: () => void;
  onContextMenu: (e: React.MouseEvent<HTMLDivElement>) => void;
  onInput: (pageId: string, event: React.FormEvent<HTMLDivElement>) => void;
  onBlur: (pageId: string, element: HTMLDivElement) => void;
  onKeyDown: (e: React.KeyboardEvent<HTMLDivElement>) => void;
  onKeyUp: (e: React.KeyboardEvent<HTMLDivElement>) => void;
  onMouseUp: () => void;
  onPointerDown: (e: React.PointerEvent<HTMLDivElement>) => void;
  onPaste: (e: React.ClipboardEvent<HTMLDivElement>) => void;
  onTouchStart: (e: React.TouchEvent<HTMLDivElement>) => void;
  onTouchMove: (e: React.TouchEvent<HTMLDivElement>) => void;
  onTouchEnd: () => void;
}

export const PageCanvas: React.FC<PageCanvasProps> = ({
  pageId,
  pageIdx,
  isFirst,
  content,
  isReadMode,
  suppressSystemKeyboard = true,
  direction,
  textAlign,
  isAllPagesSelected,
  activeTarget,
  style,
  registerRef,
  onResetInternalScroll,
  onTargetFocus,
  onSaveExactRange,
  onContextMenu,
  onInput,
  onBlur,
  onKeyDown,
  onKeyUp,
  onMouseUp,
  onPointerDown,
  onPaste,
  onTouchStart,
  onTouchMove,
  onTouchEnd,
}) => {
  const pageRef = useRef<HTMLDivElement | null>(null);

  // يتم التحديث فقط إذا تغير المحتوى من مصدر خارجي وليس أثناء الكتابة اليدوية
  useEffect(() => {
    if (pageRef.current && document.activeElement !== pageRef.current) {
      const targetDir = direction || 'rtl';
      const targetAlign = textAlign || (targetDir === 'rtl' ? 'right' : 'left');
      const targetContent =
        content && content.trim().length > 0
          ? content
          : `<p dir="${targetDir}" style="text-align: ${targetAlign}; unicode-bidi: embed;"><br></p>`;
      if (pageRef.current.innerHTML !== targetContent) {
        pageRef.current.innerHTML = targetContent;
        if (pageRef.current.querySelector('ol, ul')) {
          normalizeEditorListsDirection(pageRef.current, targetDir);
        }
      }
    }
  }, [content, pageId, direction, textAlign]);

  return (
    <div
      ref={(el) => {
        pageRef.current = el;
        registerRef(el);
      }}
      id={isFirst ? 'word-body-editable' : `word-body-editable-${pageIdx}`}
      data-word-target="body"
      data-page-id={pageId}
      data-page-index={pageIdx}
      data-all-selected={isAllPagesSelected ? 'true' : undefined}
      dir={direction}
      contentEditable={!isReadMode}
      inputMode={suppressSystemKeyboard ? 'none' : 'text'}
      suppressContentEditableWarning
      onScroll={(e) => {
        if (e.currentTarget.scrollTop !== 0) {
          e.currentTarget.scrollTop = 0;
        }
        if (e.currentTarget.scrollLeft !== 0) {
          e.currentTarget.scrollLeft = 0;
        }
      }}
      onFocus={(e) => {
        onResetInternalScroll();
        onTargetFocus?.('body');
        const container = e.currentTarget;
        if (!container.textContent?.trim()) {
          const targetDir = direction || 'rtl';
          const targetAlign = textAlign || (targetDir === 'rtl' ? 'right' : 'left');
          container.dir = targetDir;
          container.style.direction = targetDir;
          container.style.textAlign = targetAlign;
          container.style.unicodeBidi = 'embed';
          if (!container.firstElementChild || container.children.length === 0 || !container.innerHTML.trim()) {
            container.innerHTML = `<p dir="${targetDir}" style="text-align: ${targetAlign}; unicode-bidi: embed;"><br></p>`;
          }
          const sel = window.getSelection();
          if (sel && (sel.rangeCount === 0 || sel.anchorNode === container)) {
            const firstBlock = container.firstElementChild || container;
            const range = document.createRange();
            range.setStart(firstBlock, 0);
            range.collapse(true);
            sel.removeAllRanges();
            sel.addRange(range);
            onSaveExactRange();
          }
        }
      }}
      onClick={(e) => {
        onResetInternalScroll();
        onTargetFocus?.('body');
        const activeSel = window.getSelection();
        if (activeSel && !activeSel.isCollapsed) {
          return;
        }
        const container = e.currentTarget;

        if (document.activeElement !== container) {
          container.focus({ preventScroll: true });
        }

        // إجبار الحاوية والصفحة الفارغة على البدء من اليمين تماماً كما في Word
        if (!container.textContent?.trim()) {
          const targetDir = direction || 'rtl';
          const targetAlign = textAlign || (targetDir === 'rtl' ? 'right' : 'left');
          container.dir = targetDir;
          container.style.direction = targetDir;
          container.style.textAlign = targetAlign;
          container.style.unicodeBidi = 'embed';
          container.style.wordBreak = 'normal';
          container.style.overflowWrap = 'break-word';
          container.style.whiteSpace = 'pre-wrap';

          if (!container.firstElementChild || container.children.length === 0 || !container.innerHTML.trim()) {
            container.innerHTML = `<p dir="${targetDir}" style="text-align: ${targetAlign}; unicode-bidi: embed;"><br></p>`;
          }
          const firstBlock = container.firstElementChild || container;
          const range = document.createRange();
          range.setStart(firstBlock, 0);
          range.collapse(true);
          activeSel?.removeAllRanges();
          activeSel?.addRange(range);
          onSaveExactRange();
          return;
        }

        if (e.target === container) {
          const clientX = e.clientX;
          const clientY = e.clientY;
          if (clientX && clientY) {
            if (document.caretRangeFromPoint) {
              const range = document.caretRangeFromPoint(clientX, clientY);
              if (range && container.contains(range.startContainer)) {
                const sel = window.getSelection();
                sel?.removeAllRanges();
                sel?.addRange(range);
                onSaveExactRange();
                return;
              }
            } else if ((document as any).caretPositionFromPoint) {
              const pos = (document as any).caretPositionFromPoint(clientX, clientY);
              if (pos && pos.offsetNode && container.contains(pos.offsetNode)) {
                const range = document.createRange();
                range.setStart(pos.offsetNode, pos.offset);
                range.collapse(true);
                const sel = window.getSelection();
                sel?.removeAllRanges();
                sel?.addRange(range);
                onSaveExactRange();
                return;
              }
            }
          }
        }
      }}
      onTouchStart={onTouchStart}
      onTouchMove={onTouchMove}
      onTouchEnd={onTouchEnd}
      onContextMenu={onContextMenu}
      onInput={(e) => onInput(pageId, e)}
      onBlur={(e) => onBlur(pageId, e.currentTarget)}
      onKeyDown={onKeyDown}
      onKeyUp={onKeyUp}
      onMouseUp={onMouseUp}
      onPointerDown={onPointerDown}
      onPaste={onPaste}
      data-doc-editor="true"
      placeholder="ابدأ الكتابة هنا..."
      spellCheck={false}
      className={`a4-page-editable editor-content document-editor-content flex-1 focus:outline-none max-w-none z-10 transition-all word-page-editor editable-content-stream ${
        isAllPagesSelected ? 'word-page-selected-all' : ''
      } ${activeTarget === 'body' ? 'ring-1 ring-transparent' : ''}`}
      style={style}
    />
  );
};
