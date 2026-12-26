import { useState, useEffect, useLayoutEffect, useRef, useCallback } from 'react';
import { Keyboard } from '@capacitor/keyboard';
import { Capacitor } from '@capacitor/core';

/**
 * أوضاع الواجهة السفلية الثلاثية المتبادلة الحصرية (إذا ظهر أحدها اختفى الآخران فوراً):
 * - ribbons: أشرطة الأدوات السفلية للتطبيق (WordRibbon / ExcelRibbon)
 * - custom_keyboard: الكيبورد الملحق المدمج داخل التطبيق
 * - system_keyboard: لوحة مفاتيح أندرويد الافتراضية (IME)
 * - collapsed: طي كافة الأشرطة يدوياً لتوسيع مساحة القراءة والتحرير
 */
export type InputSurfaceMode = 'ribbons' | 'custom_keyboard' | 'system_keyboard' | 'collapsed';
export type PreferredKeyboardMode = 'custom' | 'system';
const PREFERRED_KEYBOARD_MODE_KEY = 'office_preferred_keyboard_mode';

interface TransitionGuard {
  target: InputSurfaceMode | 'summon_ime';
  until: number;
}

const MODAL_ALLOW_SELECTOR =
  '[role="dialog"], .modal-overlay, [data-modal="true"], [data-allow-system-ime="true"], [data-word-ai-docked-panel="true"], [data-word-platform-mini-window="true"]';

const EDITOR_EDITABLE_SELECTOR = [
  '#word-body-editable',
  '#word-header-editable',
  '#word-footer-editable',
  '[data-word-target]',
  '[contenteditable="true"]',
  '.excel-inline-editor',
  '#excel-formula-input',
].join(', ');

function isTouchOrAndroidEnvironment(): boolean {
  if (typeof window === 'undefined') return false;
  if (Capacitor.isNativePlatform()) return true;
  const ua = navigator.userAgent || '';
  if (/Android/i.test(ua)) return true;
  if (typeof window.matchMedia === 'function' && window.matchMedia('(pointer: coarse)').matches) {
    return true;
  }
  return false;
}

function isInsideModalDialog(el: Element | null): boolean {
  if (!el) return false;
  return Boolean(el.closest(MODAL_ALLOW_SELECTOR));
}

function isEditorEditableElement(el: Element | null): el is HTMLElement {
  if (!el || !(el instanceof HTMLElement)) return false;
  if (el.closest('#unified-status-bar') || el.closest('[data-virtual-keyboard-strip="true"]')) {
    return false;
  }
  if (isInsideModalDialog(el)) return false;
  return (
    el.isContentEditable ||
    el.tagName === 'INPUT' ||
    el.tagName === 'TEXTAREA'
  );
}

function isWordEditableElement(el: Element | null): el is HTMLElement {
  if (!isEditorEditableElement(el)) return false;
  return Boolean(el.closest('[data-word-target]') || el.id?.startsWith('word-'));
}

function isEditableInputElement(el: Element | null): el is HTMLElement {
  if (!el || !(el instanceof HTMLElement)) return false;
  return (
    el.isContentEditable ||
    el.tagName === 'INPUT' ||
    el.tagName === 'TEXTAREA'
  );
}

export interface SmartInputSurfaceState {
  activeSurface: InputSurfaceMode;
  preferredKeyboardMode: PreferredKeyboardMode;
  isRibbonsVisible: boolean;
  isCustomKeyboardVisible: boolean;
  isSystemKeyboardVisible: boolean;
  areBarsHidden: boolean;
  suppressSystemKeyboard: boolean;
  /** ارتفاع الكيبورد المؤثر على إزاحة العناصر المثبتة (bottom offset بالبكسل في متصفحات الجوال) */
  viewportKeyboardHeight: number;
  /** الارتفاع الفعلي المبلغ من كيبورد النظام (سواء عبر visualViewport أو Capacitor Keyboard) */
  systemKeyboardHeight: number;
  activateRibbons: () => void;
  activateCustomKeyboard: (options?: { preserveEditorFocus?: boolean }) => void;
  closeCustomKeyboard: () => void;
  toggleCustomKeyboard: () => void;
  activateSystemKeyboard: (targetEl?: HTMLElement | null) => void;
  toggleSystemKeyboard: (targetEl?: HTMLElement | null) => void;
  setPreferredKeyboardMode: (mode: PreferredKeyboardMode) => void;
  toggleBarsHidden: () => void;
}

export function useSmartInputSurfaceSwitcher(): SmartInputSurfaceState {
  const [activeSurface, setActiveSurface] = useState<InputSurfaceMode>('ribbons');
  const [preferredKeyboardMode, setPreferredKeyboardModeState] = useState<PreferredKeyboardMode>(() => {
    try {
      return localStorage.getItem(PREFERRED_KEYBOARD_MODE_KEY) === 'system' ? 'system' : 'custom';
    } catch {
      return 'custom';
    }
  });
  const [viewportKeyboardHeight, setViewportKeyboardHeight] = useState<number>(0);
  const [nativeImeHeight, setNativeImeHeight] = useState<number>(0);

  const activeSurfaceRef = useRef<InputSurfaceMode>(activeSurface);
  activeSurfaceRef.current = activeSurface;
  const preferredKeyboardModeRef = useRef<PreferredKeyboardMode>(preferredKeyboardMode);
  preferredKeyboardModeRef.current = preferredKeyboardMode;

  const setPreferredKeyboardMode = useCallback((nextMode: PreferredKeyboardMode) => {
    preferredKeyboardModeRef.current = nextMode;
    setPreferredKeyboardModeState(nextMode);
    try {
      localStorage.setItem(PREFERRED_KEYBOARD_MODE_KEY, nextMode);
    } catch {
      // ignore storage failure
    }
  }, []);

  const transitionGuardRef = useRef<TransitionGuard | null>(null);
  const savedEditableRef = useRef<HTMLElement | null>(null);
  const savedRangeRef = useRef<Range | null>(null);
  const savedInputPosRef = useRef<{ start: number; end: number } | null>(null);
  const summonFallbackTimerRef = useRef<number | null>(null);
  const caretRestoreTimerRef = useRef<number | null>(null);
  const lastImePaddingRef = useRef<string>('');
  const lastViewportDiffRef = useRef<number>(-1);

  const clearTimers = useCallback(() => {
    if (summonFallbackTimerRef.current !== null) {
      window.clearTimeout(summonFallbackTimerRef.current);
      summonFallbackTimerRef.current = null;
    }
    if (caretRestoreTimerRef.current !== null) {
      window.clearTimeout(caretRestoreTimerRef.current);
      caretRestoreTimerRef.current = null;
    }
  }, []);

  const captureCurrentSelection = useCallback(() => {
    const activeEl = document.activeElement;
    if (isEditorEditableElement(activeEl)) {
      savedEditableRef.current = activeEl;
      if (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA') {
        const inp = activeEl as HTMLInputElement | HTMLTextAreaElement;
        savedInputPosRef.current = {
          start: inp.selectionStart ?? inp.value.length,
          end: inp.selectionEnd ?? inp.value.length,
        };
      }
    }

    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const range = sel.getRangeAt(0);
      const node = range.commonAncestorContainer;
      const el = node.nodeType === Node.ELEMENT_NODE ? (node as Element) : node.parentElement;
      const editableHost = el?.closest('[contenteditable="true"]') as HTMLElement | null;
      if (editableHost && isEditorEditableElement(editableHost)) {
        savedEditableRef.current = editableHost;
        try {
          savedRangeRef.current = range.cloneRange();
        } catch {
          // ignore range clone errors
        }
      }
    }
  }, []);

  const syncEditorInputModeDom = useCallback((suppressIme: boolean) => {
    const modeValue = suppressIme ? 'none' : 'text';
    const editables = document.querySelectorAll<HTMLElement>(
      `${EDITOR_EDITABLE_SELECTOR}, input, textarea`
    );
    editables.forEach((el) => {
      if (isInsideModalDialog(el)) {
        if (el.getAttribute('inputmode') === 'none') {
          el.setAttribute('inputmode', 'text');
        }
        return;
      }
      if (el.closest('#unified-status-bar') || el.closest('[data-virtual-keyboard-strip="true"]')) {
        return;
      }
      if (el.getAttribute('inputmode') !== modeValue) {
        el.setAttribute('inputmode', modeValue);
      }
    });
  }, []);

  const restoreSavedEditorFocus = useCallback((suppressIme: boolean) => {
    let targetEl = savedEditableRef.current;
    if (!targetEl || !targetEl.isConnected) {
      targetEl = (document.getElementById('word-body-editable') ||
        document.querySelector('[data-word-target="body"]') ||
        document.getElementById('excel-formula-input')) as HTMLElement | null;
    }
    if (!targetEl) return false;

    const savedRangeSnapshot = savedRangeRef.current ? savedRangeRef.current.cloneRange() : null;
    const savedInputPosSnapshot = savedInputPosRef.current ? { ...savedInputPosRef.current } : null;

    targetEl.setAttribute('inputmode', suppressIme ? 'none' : 'text');

    try {
      targetEl.focus({ preventScroll: true });
    } catch {
      targetEl.focus();
    }

    if (targetEl.tagName === 'INPUT' || targetEl.tagName === 'TEXTAREA') {
      const inp = targetEl as HTMLInputElement | HTMLTextAreaElement;
      if (savedInputPosSnapshot) {
        try {
          inp.setSelectionRange(savedInputPosSnapshot.start, savedInputPosSnapshot.end);
        } catch {
          // ignore selection errors
        }
      }
      return true;
    }

    const applyRangeRestore = () => {
      if (savedRangeSnapshot && targetEl && targetEl.contains(savedRangeSnapshot.startContainer)) {
        try {
          const sel = window.getSelection();
          if (sel) {
            sel.removeAllRanges();
            sel.addRange(savedRangeSnapshot);
          }
        } catch {
          // ignore selection restore errors
        }
      }
    };

    applyRangeRestore();
    caretRestoreTimerRef.current = window.setTimeout(() => {
      applyRangeRestore();
    }, 20);

    return true;
  }, []);

  const hideNativeAndWebIme = useCallback(() => {
    try {
      Keyboard.hide().catch(() => {});
    } catch {
      // ignore on web
    }
    try {
      const nav = navigator as Navigator & { virtualKeyboard?: { hide?: () => void } };
      nav.virtualKeyboard?.hide?.();
    } catch {
      // ignore if unsupported
    }
  }, []);

  const adjustEditorPaddingForIme = useCallback((keyboardHeightPx: number) => {
    const container = (document.getElementById('editor-main-container') ||
      document.querySelector('.document-editor-container')) as HTMLElement | null;
    if (!container) return;

    if (keyboardHeightPx > 60) {
      const nextPad = `${Math.round(Math.min(keyboardHeightPx + 40, window.innerHeight * 0.6))}px`;
      if (lastImePaddingRef.current !== nextPad) {
        lastImePaddingRef.current = nextPad;
        container.style.paddingBottom = nextPad;
      }
      requestAnimationFrame(() => {
        try {
          const sel = window.getSelection();
          if (sel && sel.rangeCount > 0) {
            const range = sel.getRangeAt(0);
            const rect = range.getBoundingClientRect();
            const contRect = container.getBoundingClientRect();
            if (rect.height > 0 && (rect.top < contRect.top + 32 || rect.bottom > contRect.bottom - 36)) {
              const targetCenterY = contRect.top + container.clientHeight / 2;
              const caretY = (rect.top + rect.bottom) / 2;
              const delta = caretY - targetCenterY;
              if (Math.abs(delta) > 24) {
                container.scrollBy({ top: delta, behavior: 'auto' });
              }
            }
          } else if (document.activeElement && container.contains(document.activeElement)) {
            (document.activeElement as HTMLElement).scrollIntoView({ behavior: 'auto', block: 'nearest' });
          }
        } catch {
          // safe fallback
        }
      });
    } else if (lastImePaddingRef.current !== '40px') {
      lastImePaddingRef.current = '40px';
      container.style.paddingBottom = '40px';
    }
  }, []);

  // مزامنة سمة inputmode في DOM قبل الرسم مباشرة لمنع أي ومضات أو ظهور خاطئ لكيبورد النظام
  const suppressSystemKeyboard =
    activeSurface === 'custom_keyboard' ||
    (activeSurface !== 'system_keyboard' && preferredKeyboardMode !== 'system');
  useLayoutEffect(() => {
    syncEditorInputModeDom(suppressSystemKeyboard);
  }, [suppressSystemKeyboard, syncEditorInputModeDom]);

  // عنصر غير نصي افتراضي لتفريغ التركيز (Blur) وإبقاء لوحة النظام مخفية
  const focusNonTextSandbox = () => {
    if (typeof document === 'undefined') return;
    let sandbox = document.getElementById('app-non-text-focus-sandbox');
    if (!sandbox) {
      sandbox = document.createElement('div');
      sandbox.id = 'app-non-text-focus-sandbox';
      sandbox.setAttribute('tabindex', '-1');
      sandbox.style.cssText = 'position:fixed;left:-9999px;top:0;width:1px;height:1px;opacity:0;pointer-events:none;';
      document.body.appendChild(sandbox);
    }
    try {
      sandbox.focus({ preventScroll: true });
    } catch {
      sandbox.focus();
    }
  };

  // 1. التبديل الفوري إلى أشرطة الأدوات السفلية (Ribbons) وإخفاء الكيبورد الملحق وكيبورد أندرويد مع إرجاع inputmode="none"
  const activateRibbons = useCallback(() => {
    clearTimers();
    captureCurrentSelection();

    transitionGuardRef.current = {
      target: 'ribbons',
      until: performance.now() + 450,
    };

    syncEditorInputModeDom(preferredKeyboardModeRef.current !== 'system');
    activeSurfaceRef.current = 'ribbons';
    setActiveSurface('ribbons');
    setViewportKeyboardHeight(0);
    setNativeImeHeight(0);
    adjustEditorPaddingForIme(0);

    hideNativeAndWebIme();
    const activeEl = document.activeElement;
    if (isEditorEditableElement(activeEl)) {
      try {
        activeEl.blur();
      } catch {}
    }
    focusNonTextSandbox();
  }, [
    adjustEditorPaddingForIme,
    captureCurrentSelection,
    clearTimers,
    hideNativeAndWebIme,
    syncEditorInputModeDom,
  ]);

  // 2. التبديل الفوري إلى الكيبورد الملحق المدمج (Custom Keyboard) وإخفاء شريط الأدوات وقمع كيبورد النظام مع inputmode="none"
  const activateCustomKeyboard = useCallback(
    (options?: { preserveEditorFocus?: boolean }) => {
      clearTimers();
      captureCurrentSelection();
      const wasSystemSurface = activeSurfaceRef.current === 'system_keyboard';
      setPreferredKeyboardMode('custom');

      transitionGuardRef.current = {
        target: 'custom_keyboard',
        until: performance.now() + 500,
      };

      syncEditorInputModeDom(true);
      activeSurfaceRef.current = 'custom_keyboard';
      setActiveSurface('custom_keyboard');
      setViewportKeyboardHeight(0);
      setNativeImeHeight(0);
      adjustEditorPaddingForIme(0);

      hideNativeAndWebIme();
      if (wasSystemSurface) {
        const activeEl = document.activeElement;
        if (isEditorEditableElement(activeEl)) {
          try {
            activeEl.blur();
          } catch {}
        }
        focusNonTextSandbox();
        requestAnimationFrame(() => {
          syncEditorInputModeDom(true);
          restoreSavedEditorFocus(true);
        });
      } else if (!options?.preserveEditorFocus) {
        requestAnimationFrame(() => {
          syncEditorInputModeDom(true);
          restoreSavedEditorFocus(true);
        });
      }
    },
    [
      adjustEditorPaddingForIme,
      captureCurrentSelection,
      clearTimers,
      hideNativeAndWebIme,
      restoreSavedEditorFocus,
      setPreferredKeyboardMode,
      syncEditorInputModeDom,
    ]
  );

  // 3. تفعيل لوحة مفاتيح أندرويد الافتراضية يدوياً فقط عبر زر «لوحة النظام» مع تحويل inputMode إلى text واستعادة المؤشر/النطاق
  const activateSystemKeyboard = useCallback(
    (targetEl?: HTMLElement | null) => {
      clearTimers();
      if (targetEl && isEditorEditableElement(targetEl)) {
        savedEditableRef.current = targetEl;
        const sel = window.getSelection();
        const hasRangeInTarget =
          sel &&
          sel.rangeCount > 0 &&
          targetEl.contains(sel.getRangeAt(0).startContainer);
        if (hasRangeInTarget && sel) {
          try {
            savedRangeRef.current = sel.getRangeAt(0).cloneRange();
          } catch {}
        } else {
          try {
            const r = document.createRange();
            r.selectNodeContents(targetEl);
            r.collapse(false);
            savedRangeRef.current = r;
          } catch {}
        }
      } else {
        captureCurrentSelection();
      }

      setPreferredKeyboardMode('system');
      transitionGuardRef.current = {
        target: 'summon_ime',
        until: performance.now() + 650,
      };

      syncEditorInputModeDom(false);
      activeSurfaceRef.current = 'system_keyboard';
      setActiveSurface('system_keyboard');

      restoreSavedEditorFocus(false);
      if (isTouchOrAndroidEnvironment()) {
        try {
          Keyboard.show().catch(() => {});
        } catch {
          // ignore on web
        }
      }
    },
    [
      captureCurrentSelection,
      clearTimers,
      restoreSavedEditorFocus,
      setPreferredKeyboardMode,
      syncEditorInputModeDom,
    ]
  );

  // 4. إغلاق الكيبورد الملحق يعود إلى شريط الأدوات السفلي مع إبقاء inputMode="none" وعدم استدعاء لوحة النظام تلقائياً
  const closeCustomKeyboard = useCallback(() => {
    activateRibbons();
  }, [activateRibbons]);

  const toggleCustomKeyboard = useCallback(() => {
    if (activeSurfaceRef.current === 'custom_keyboard') {
      closeCustomKeyboard();
    } else {
      activateCustomKeyboard();
    }
  }, [activateCustomKeyboard, closeCustomKeyboard]);

  const toggleSystemKeyboard = useCallback(
    (targetEl?: HTMLElement | null) => {
      if (activeSurfaceRef.current === 'system_keyboard') {
        setPreferredKeyboardMode('custom');
        activateRibbons();
      } else {
        activateSystemKeyboard(targetEl);
      }
    },
    [activateRibbons, activateSystemKeyboard, setPreferredKeyboardMode]
  );

  const toggleBarsHidden = useCallback(() => {
    const current = activeSurfaceRef.current;
    if (current === 'ribbons') {
      clearTimers();
      transitionGuardRef.current = null;
      syncEditorInputModeDom(preferredKeyboardModeRef.current !== 'system');
      activeSurfaceRef.current = 'collapsed';
      setActiveSurface('collapsed');
    } else {
      // من أي حالة أخرى (كيبورد ملحق أو كيبورد نظام أو مطوي): إظهار الأشرطة السفلية
      activateRibbons();
    }
  }, [activateRibbons, clearTimers, syncEditorInputModeDom]);

  // المراقب الموحد لأحداث كيبورد أندرويد (Capacitor Keyboard + VisualViewport + Focus + Typing Auto-Switch + DOM Mutations)
  useEffect(() => {
    let syncInputModeRaf: number | null = null;
    const syncObserver = new MutationObserver((mutations) => {
      let needsSync = false;
      for (let i = 0; i < mutations.length && !needsSync; i++) {
        const m = mutations[i];
        if (m.type !== 'childList' || m.addedNodes.length === 0) continue;
        const targetEl = m.target instanceof Element ? m.target : m.target.parentElement;
        if (
          targetEl &&
          (targetEl.closest('#unified-status-bar') ||
            targetEl.closest('[data-virtual-keyboard-strip="true"]') ||
            targetEl.id === 'app-non-text-focus-sandbox')
        ) {
          continue;
        }
        for (let j = 0; j < m.addedNodes.length; j++) {
          const node = m.addedNodes[j];
          if (node.nodeType !== Node.ELEMENT_NODE) continue;
          const el = node as Element;
          if (
            el.matches?.(`${EDITOR_EDITABLE_SELECTOR}, input, textarea`) ||
            el.querySelector?.(`${EDITOR_EDITABLE_SELECTOR}, input, textarea`)
          ) {
            needsSync = true;
            break;
          }
        }
      }
      if (!needsSync || syncInputModeRaf !== null) return;
      syncInputModeRaf = requestAnimationFrame(() => {
        syncInputModeRaf = null;
        const shouldSuppress =
          activeSurfaceRef.current === 'custom_keyboard' ||
          (activeSurfaceRef.current !== 'system_keyboard' && preferredKeyboardModeRef.current !== 'system');
        syncEditorInputModeDom(shouldSuppress);
      });
    });
    syncObserver.observe(document.body, { childList: true, subtree: true });

    const handleSelectionOrFocusCapture = () => {
      captureCurrentSelection();
    };

    const handleFocusIn = (e: FocusEvent) => {
      const target = e.target as Element | null;
      if (!target) return;

      // داخل النوافذ المنبثقة أو لوحة الذكاء الاصطناعي المدمجة: نسمح بالكتابة القياسية عبر لوحة النظام
      if (isInsideModalDialog(target) && isEditableInputElement(target)) {
        target.setAttribute('inputmode', 'text');
        if (activeSurfaceRef.current === 'custom_keyboard') {
          transitionGuardRef.current = null;
          activeSurfaceRef.current = 'ribbons';
          setActiveSurface('ribbons');
        }
        return;
      }

      // قمع أو تفعيل لوحة مفاتيح النظام بناءً على الوضع الاختياري المختار
      if (isEditorEditableElement(target)) {
        const shouldSuppress =
          activeSurfaceRef.current === 'custom_keyboard' ||
          (activeSurfaceRef.current !== 'system_keyboard' && preferredKeyboardModeRef.current !== 'system');
        target.setAttribute('inputmode', shouldSuppress ? 'none' : 'text');
        savedEditableRef.current = target;
        const sel = window.getSelection();
        const isDegenerateHostSel =
          !sel ||
          sel.rangeCount === 0 ||
          (sel.isCollapsed && sel.getRangeAt(0).startContainer === target && sel.getRangeAt(0).startOffset === 0);
        if (!isDegenerateHostSel || !savedRangeRef.current || !target.contains(savedRangeRef.current.startContainer)) {
          captureCurrentSelection();
        }
        if (shouldSuppress) {
          hideNativeAndWebIme();
        }
      }

      if (activeSurfaceRef.current === 'custom_keyboard') {
        return;
      }

      const container = (document.getElementById('editor-main-container') ||
        document.querySelector('.document-editor-container')) as HTMLElement | null;
      if (target instanceof HTMLElement && container && container.contains(target)) {
        setTimeout(() => {
          try {
            target.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
          } catch {
            // ignore
          }
        }, 100);
      }
    };

    // عند الكتابة داخل محرر Word (في وضع اللوحة المخصصة الاختياري): إظهار اللوحة الملحقة وإخفاء شريط الأدوات تلقائياً
    const handleWordWritingBeforeInput = (e: InputEvent) => {
      const target = e.target as Element | null;
      if (!e.isTrusted || !isWordEditableElement(target)) return;
      if (
        preferredKeyboardModeRef.current === 'system' ||
        activeSurfaceRef.current === 'system_keyboard' ||
        activeSurfaceRef.current === 'custom_keyboard'
      ) {
        return;
      }
      const typingTypes = new Set([
        'insertText',
        'insertCompositionText',
        'insertParagraph',
        'insertLineBreak',
        'deleteContentBackward',
        'deleteContentForward',
      ]);
      if (typingTypes.has(e.inputType)) {
        activateCustomKeyboard({ preserveEditorFocus: true });
      }
    };

    const handleWordWritingKeyDown = (e: KeyboardEvent) => {
      const target = e.target as Element | null;
      if (!e.isTrusted || !isWordEditableElement(target)) return;
      if (
        preferredKeyboardModeRef.current === 'system' ||
        activeSurfaceRef.current === 'system_keyboard' ||
        activeSurfaceRef.current === 'custom_keyboard'
      ) {
        return;
      }
      if (e.ctrlKey || e.metaKey || e.altKey) return;
      const isWritingKey =
        e.key.length === 1 || e.key === 'Enter' || e.key === 'Backspace' || e.key === 'Delete';
      if (isWritingKey) {
        activateCustomKeyboard({ preserveEditorFocus: true });
      }
    };

    const handleImeShown = (heightPx: number, source: 'native' | 'viewport') => {
      const now = performance.now();
      const guard = transitionGuardRef.current;
      const activeEl = document.activeElement;
      const inModal = isInsideModalDialog(activeEl);

      const isManualSystemAllowed =
        inModal ||
        (activeSurfaceRef.current !== 'custom_keyboard' &&
          (activeSurfaceRef.current === 'system_keyboard' ||
            preferredKeyboardModeRef.current === 'system' ||
            (guard?.target === 'summon_ime' && now < guard.until)));

      // إذا كانت اللوحة المخصصة نشطة أو لم يكن وضع لوحة النظام مفعّلاً (وليس داخل نافذة منبثقة)، اقمع كيبورد أندرويد الافتراضي فوراً
      if (!isManualSystemAllowed) {
        syncEditorInputModeDom(true);
        hideNativeAndWebIme();
        setViewportKeyboardHeight(0);
        setNativeImeHeight(0);
        return;
      }

      // إذا طلب المستخدم إظهار الأشرطة للتو، تجاهل أحداث الاهتزاز العابرة أثناء الإغلاق
      if (guard && guard.target === 'ribbons' && now < guard.until) {
        return;
      }

      if (guard && guard.target === 'summon_ime') {
        transitionGuardRef.current = null;
        clearTimers();
      }

      if (source === 'viewport') {
        setViewportKeyboardHeight(heightPx);
      } else {
        setNativeImeHeight(heightPx);
      }

      if (!inModal && activeSurfaceRef.current !== 'system_keyboard') {
        activeSurfaceRef.current = 'system_keyboard';
        setActiveSurface('system_keyboard');
      }
      adjustEditorPaddingForIme(heightPx);
    };

    const handleImeHidden = (source: 'native' | 'viewport') => {
      const now = performance.now();
      const guard = transitionGuardRef.current;

      if (source === 'viewport') {
        setViewportKeyboardHeight(0);
      } else {
        setNativeImeHeight(0);
      }

      // إذا كنا ننتقل إلى الكيبورد الملحق أو ننتظر فتح كيبورد النظام، لا تغير الواجهة للأشرطة!
      if (guard && now < guard.until) {
        if (guard.target === 'custom_keyboard' || guard.target === 'summon_ime') {
          return;
        }
      }

      if (activeSurfaceRef.current === 'custom_keyboard') {
        adjustEditorPaddingForIme(0);
        return;
      }

      if (activeSurfaceRef.current === 'system_keyboard') {
        adjustEditorPaddingForIme(0);
        syncEditorInputModeDom(preferredKeyboardModeRef.current !== 'system');
        activeSurfaceRef.current = 'ribbons';
        setActiveSurface('ribbons');
      }
    };

    const handleViewportChange = () => {
      if (!window.visualViewport) return;
      const diff = Math.round(
        Math.max(
          0,
          window.innerHeight - (window.visualViewport.height + window.visualViewport.offsetTop)
        )
      );
      if (lastViewportDiffRef.current >= 0 && Math.abs(diff - lastViewportDiffRef.current) < 4) {
        return;
      }
      lastViewportDiffRef.current = diff;
      if (diff > 140) {
        handleImeShown(diff, 'viewport');
      } else {
        handleImeHidden('viewport');
      }
    };

    window.visualViewport?.addEventListener('resize', handleViewportChange);
    window.visualViewport?.addEventListener('scroll', handleViewportChange);
    document.addEventListener('selectionchange', handleSelectionOrFocusCapture);
    document.addEventListener('touchend', handleSelectionOrFocusCapture, true);
    document.addEventListener('focusin', handleFocusIn, true);
    document.addEventListener('beforeinput', handleWordWritingBeforeInput as EventListener, true);
    document.addEventListener('keydown', handleWordWritingKeyDown, true);

    let willShowHandle: { remove: () => void } | null = null;
    let didShowHandle: { remove: () => void } | null = null;
    let willHideHandle: { remove: () => void } | null = null;
    let didHideHandle: { remove: () => void } | null = null;

    if (Capacitor.isNativePlatform()) {
      try {
        Keyboard.addListener('keyboardWillShow', (info) => {
          handleImeShown(info.keyboardHeight || 280, 'native');
        })
          .then((h) => {
            willShowHandle = h;
          })
          .catch(() => {});

        Keyboard.addListener('keyboardDidShow', (info) => {
          handleImeShown(info.keyboardHeight || 280, 'native');
        })
          .then((h) => {
            didShowHandle = h;
          })
          .catch(() => {});

        Keyboard.addListener('keyboardWillHide', () => {
          handleImeHidden('native');
        })
          .then((h) => {
            willHideHandle = h;
          })
          .catch(() => {});

        Keyboard.addListener('keyboardDidHide', () => {
          handleImeHidden('native');
        })
          .then((h) => {
            didHideHandle = h;
          })
          .catch(() => {});
      } catch {
        // Non-Capacitor environment
      }
    }

    return () => {
      clearTimers();
      if (syncInputModeRaf !== null) {
        cancelAnimationFrame(syncInputModeRaf);
      }
      syncObserver.disconnect();
      window.visualViewport?.removeEventListener('resize', handleViewportChange);
      window.visualViewport?.removeEventListener('scroll', handleViewportChange);
      document.removeEventListener('selectionchange', handleSelectionOrFocusCapture);
      document.removeEventListener('touchend', handleSelectionOrFocusCapture, true);
      document.removeEventListener('focusin', handleFocusIn, true);
      document.removeEventListener('beforeinput', handleWordWritingBeforeInput as EventListener, true);
      document.removeEventListener('keydown', handleWordWritingKeyDown, true);
      willShowHandle?.remove();
      didShowHandle?.remove();
      willHideHandle?.remove();
      didHideHandle?.remove();
    };
  }, [
    activateCustomKeyboard,
    adjustEditorPaddingForIme,
    captureCurrentSelection,
    clearTimers,
    hideNativeAndWebIme,
    syncEditorInputModeDom,
  ]);

  const effectiveViewportHeight =
    activeSurface === 'system_keyboard' ? viewportKeyboardHeight : 0;

  return {
    activeSurface,
    preferredKeyboardMode,
    isRibbonsVisible: activeSurface === 'ribbons',
    isCustomKeyboardVisible: activeSurface === 'custom_keyboard',
    isSystemKeyboardVisible: activeSurface === 'system_keyboard',
    areBarsHidden: activeSurface !== 'ribbons',
    suppressSystemKeyboard,
    viewportKeyboardHeight: effectiveViewportHeight,
    systemKeyboardHeight:
      activeSurface === 'system_keyboard'
        ? Math.max(viewportKeyboardHeight, nativeImeHeight)
        : 0,
    activateRibbons,
    activateCustomKeyboard,
    closeCustomKeyboard,
    toggleCustomKeyboard,
    activateSystemKeyboard,
    toggleSystemKeyboard,
    setPreferredKeyboardMode,
    toggleBarsHidden,
  };
}
