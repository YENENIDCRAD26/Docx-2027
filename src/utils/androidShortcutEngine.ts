import { AppMode } from '../types';

export interface ShortcutModifiers {
  ctrl: boolean;
  alt: boolean;
  shift: boolean;
}

/**
 * محرك توافق اختصارات لوحة مفاتيح أندرويد (keydown + beforeinput)
 * يدعم لوحة المفاتيح الافتراضية والفيزيائية باللغتين العربية والإنجليزية
 * مع أزرار (CTRL, ALT, SHIFT) في شريط الحافة السفلية.
 */
export class AndroidShortcutEngine {
  // توقيت آخر اختصار تم تنفيذه لمنع التكرار بين keydown و beforeinput
  private static lastHandledAt = 0;

  // خريطة تحويل الحروف العربية في لوحة أندرويد إلى الحروف الإنجليزية المقابلة للاختصارات
  public static arabicToEnglishMap: Record<string, string> = {
    'لا': 'b', 'لآ': 'b', 'لأ': 'b', 'لإ': 'b', 'ب': 'b', // Bold (Ctrl + B / لا، ب)
    'ه': 'i', 'هـ': 'i', '÷': 'i',                        // Italic (Ctrl + I / هـ)
    'ع': 'u', '‘': 'u',                                   // Underline (Ctrl + U / ع)
    'ئ': 'z', '~': 'z',                                   // Undo (Ctrl + Z / ئ)
    'غ': 'y', 'إ': 'y',                                   // Redo (Ctrl + Y / غ)
    'ؤ': 'c', '}': 'c',                                   // Copy (Ctrl + C / ؤ)
    'ر': 'v', '{': 'v',                                   // Paste (Ctrl + V / ر)
    'ء': 'x', 'ْ': 'x',                                   // Cut (Ctrl + X / ء)
    'ش': 'a', 'ِ': 'a',                                   // Select All (Ctrl + A / ش)
    'س': 's', 'ٍ': 's',                                   // Save (Ctrl + S / س)
    'بـ': 'f', 'ف': 'f',                                  // Find (Ctrl + F / ف)
    'ح': 'p', '؛': 'p',                                   // Print (Ctrl + P / ح)
    'ث': 'e',                                             // Center Align (Ctrl + E / ث)
    'ق': 'r',                                             // Right Align (Ctrl + R / ق)
    'م': 'l',                                             // Left Align (Ctrl + L / م)
    'ت': 'j',                                             // Justify Align (Ctrl + J / ت)
    'ن': 'k',                                             // Hyperlink (Ctrl + K / ن)
    'ا': 'h', 'أ': 'h',                                   // Replace (Ctrl + H / ا، أ)
    'ي': 'd',                                             // Toggle Direction (Alt + D / ي)
    'ض': 'q',                                             // Quick Menu (Alt + Q / ض)
  };

  public static getMappedKey(rawKey: string): string {
    const clean = (rawKey || '').trim().toLowerCase();
    return this.arabicToEnglishMap[clean] || clean;
  }

  private static ctrlActionMap: Record<string, string> = {
    b: 'bold',
    i: 'italic',
    u: 'underline',
    z: 'undo',
    y: 'redo',
    c: 'copy',
    x: 'cut',
    v: 'paste',
    a: 'selectAll',
    s: 'save',
    f: 'find',
    h: 'replace',
    p: 'print',
    k: 'link',
    e: 'alignCenter',
    r: 'alignRight',
    l: 'alignLeft',
    j: 'alignJustify',
  };

  public static getActionLabel(action: string): string {
    const labels: Record<string, string> = {
      bold: 'خط عريض (Ctrl + B)',
      italic: 'خط مائل (Ctrl + I)',
      underline: 'تسطير (Ctrl + U)',
      undo: 'تراجع (Ctrl + Z)',
      redo: 'إعادة (Ctrl + Y)',
      copy: 'نسخ (Ctrl + C)',
      cut: 'قص (Ctrl + X)',
      paste: 'لصق (Ctrl + V)',
      selectAll: 'تحديد الكل (Ctrl + A)',
      save: 'حفظ المستند (Ctrl + S)',
      find: 'بحث (Ctrl + F)',
      replace: 'بحث واستبدال (Ctrl + H)',
      print: 'طباعة ومعاينة (Ctrl + P)',
      link: 'إدراج رابط (Ctrl + K)',
      alignCenter: 'توسيط (Ctrl + E)',
      alignRight: 'محاذاة لليمين (Ctrl + R)',
      alignLeft: 'محاذاة لليسار (Ctrl + L)',
      alignJustify: 'ضبط كلي (Ctrl + J)',
      toggleDirection: 'تبديل اتجاه الفقرة (Alt + D)',
      quickMenu: 'القائمة السريعة (Alt + Q)',
      nextBlock: 'الفقرة التالية (Alt + ↓)',
      prevBlock: 'الفقرة السابقة (Alt + ↑)',
      pageBreak: 'فاصل صفحات (Ctrl + Enter)',
      delete: 'حذف المحدد (Delete)',
      excelAutoSum: 'جمع تلقائي (Alt + =)',
      excelFormatCells: 'تنسيق الخلايا (Ctrl + 1)',
      excelNewLineInCell: 'سطر جديد في الخلية (Alt + Enter)',
      excelEditCell: 'تحرير الخلية (F2)',
      zoomIn: 'تكبير العرض (+)',
      zoomOut: 'تصغير العرض (-)',
      zoomReset: 'ضبط العرض 100%',
      lineSpacing_1: 'تباعد أسطر مفرد (Ctrl + 1)',
      lineSpacing_2: 'تباعد أسطر مزدوج (Ctrl + 2)',
      excelHideColumns: 'إخفاء العمود المحدد',
      excelUnhideColumns: 'إظهار الأعمدة المخفية',
      excelTab_home: 'تبويب الصفحة الرئيسية (Alt + H)',
      excelTab_insert: 'تبويب إدراج (Alt + N)',
      excelTab_formulas: 'تبويب الصيغ (Alt + M)',
      excelTab_data: 'تبويب بيانات (Alt + A)',
      excelTab_view: 'تبويب عرض (Alt + W)',
      excelTab_layout: 'تبويب تخطيط الصفحة (Alt + P)',
      excelTab_file: 'تبويب ملف (Alt + F)',
      uppercaseInserted: 'حرف كبير (Shift)',
      openShortcutsModal: 'دليل الاختصارات (F1)',
    };
    return labels[action] || action;
  }

  public static getShortcutHintForChar(char: string, mode: AppMode = 'word'): string | null {
    const clean = (char || '').trim();
    if (clean === '1' || clean === '١') return mode === 'excel' ? 'خلايا 1' : 'مفرد 1';
    if (clean === '2' || clean === '٢') return mode === 'word' ? 'مزدوج 2' : null;
    if (clean === '0' || clean === '٠') return 'ضبط 0';
    if (clean === '+' || clean === '=') return 'تكبير +';
    if (clean === '-') return 'تصغير -';

    const mapped = this.getMappedKey(char);
    const hints: Record<string, string> = {
      b: 'عريض B',
      i: 'مائل I',
      u: 'تسطير U',
      z: 'تراجع Z',
      y: 'إعادة Y',
      c: 'نسخ C',
      x: 'قص X',
      v: 'لصق V',
      a: 'تحديد A',
      s: 'حفظ S',
      f: 'بحث F',
      h: 'استبدال H',
      p: 'طباعة P',
      k: 'رابط K',
      e: 'توسيط E',
      r: 'يمين R',
      l: 'يسار L',
      j: 'ضبط J',
    };
    return hints[mapped] || null;
  }

  public static getAltShortcutHintForChar(char: string, mode: AppMode = 'word'): string | null {
    const clean = (char || '').trim();
    const mapped = this.getMappedKey(clean);
    if (mapped === 's' || clean === 'س') return 'حفظ S';
    if (mode === 'word') {
      if (mapped === 'd' || clean === 'ي') return 'اتجاه D';
      if (mapped === 'q' || clean === 'ض') return 'قائمة Q';
      if (mapped === 'f' || clean === 'ب') return 'ملف F';
      if (mapped === 'p' || clean === 'ح') return 'تخطيط P';
      return null;
    }
    if (mode === 'excel') {
      if (clean === '=' || clean === '+') return 'جمع =';
      const excelAltHints: Record<string, string> = {
        h: 'رئيسية H',
        ا: 'رئيسية H',
        n: 'إدراج N',
        ى: 'إدراج N',
        m: 'صيغ M',
        ة: 'صيغ M',
        a: 'بيانات A',
        ش: 'بيانات A',
        w: 'عرض W',
        ص: 'عرض W',
        p: 'تخطيط P',
        ح: 'تخطيط P',
        f: 'ملف F',
        ب: 'ملف F',
      };
      return excelAltHints[clean] || excelAltHints[mapped] || null;
    }
    return null;
  }

  private static executeCtrlMappedKey(
    mappedKey: string,
    modifiers: ShortcutModifiers,
    onAction: (action: string) => void
  ): boolean {
    if (!(mappedKey in this.ctrlActionMap)) return false;

    if (mappedKey === 'z') {
      onAction(modifiers.shift ? 'redo' : 'undo');
    } else {
      onAction(this.ctrlActionMap[mappedKey]);
    }
    this.lastHandledAt = performance.now();
    return true;
  }

  /**
   * معالجة حدث keydown للوحة المفاتيح الفيزيائية والافتراضية
   */
  static handleKeyDown(
    e: KeyboardEvent,
    modifiers: ShortcutModifiers,
    onAction: (action: string) => void,
    mode: AppMode = 'word'
  ): boolean {
    const isCtrl = Boolean(modifiers.ctrl || e.ctrlKey || e.metaKey);
    const isAlt = Boolean(modifiers.alt || e.altKey);
    const isShift = Boolean(modifiers.shift || e.shiftKey);

    // التحقق من مفتاح F1 لفتح دليل الاختصارات
    if (e.key === 'F1') {
      e.preventDefault();
      e.stopPropagation();
      onAction('openShortcutsModal');
      this.lastHandledAt = performance.now();
      return true;
    }

    // التحقق من F2 في إكسل
    if (e.key === 'F2' && mode === 'excel') {
      e.preventDefault();
      e.stopPropagation();
      onAction('excelEditCell');
      this.lastHandledAt = performance.now();
      return true;
    }

    if (!isCtrl && !isAlt && !isShift) return false;

    // لوحات مفاتيح أندرويد الافتراضية ترسل Unidentified/229 في keydown ويصل الحرف في beforeinput
    if (e.key === 'Unidentified' || e.key === 'Process' || e.keyCode === 229) {
      return false;
    }

    const rawKey = (e.key || '').trim().toLowerCase();
    const mappedKey = this.arabicToEnglishMap[rawKey] || rawKey;

    if (isCtrl) {
      // فاصل صفحات Ctrl+Enter
      if (e.key === 'Enter') {
        e.preventDefault();
        e.stopPropagation();
        onAction(mode === 'word' ? 'pageBreak' : 'excelNewLineInCell');
        this.lastHandledAt = performance.now();
        return true;
      }

      // تكبير وتصغير العرض عبر Ctrl + / - / 0
      if (e.key === '+' || e.key === '=') {
        if (mode === 'excel' && isAlt) {
          e.preventDefault();
          e.stopPropagation();
          onAction('excelAutoSum');
          this.lastHandledAt = performance.now();
          return true;
        }
        e.preventDefault();
        e.stopPropagation();
        onAction('zoomIn');
        this.lastHandledAt = performance.now();
        return true;
      }
      if (e.key === '-') {
        e.preventDefault();
        e.stopPropagation();
        onAction('zoomOut');
        this.lastHandledAt = performance.now();
        return true;
      }
      if (e.key === '0') {
        e.preventDefault();
        e.stopPropagation();
        onAction(mode === 'excel' && isShift ? 'excelUnhideColumns' : mode === 'excel' ? 'excelHideColumns' : 'zoomReset');
        this.lastHandledAt = performance.now();
        return true;
      }

      if (e.key === '1') {
        e.preventDefault();
        e.stopPropagation();
        onAction(mode === 'excel' ? 'excelFormatCells' : 'lineSpacing_1');
        this.lastHandledAt = performance.now();
        return true;
      }
      if (e.key === '2' && mode === 'word') {
        e.preventDefault();
        e.stopPropagation();
        onAction('lineSpacing_2');
        this.lastHandledAt = performance.now();
        return true;
      }

      if (mappedKey in this.ctrlActionMap) {
        e.preventDefault();
        e.stopPropagation();
        return this.executeCtrlMappedKey(mappedKey, { ctrl: isCtrl, alt: isAlt, shift: isShift }, onAction);
      }
    }

    if (isAlt) {
      if (mappedKey === 's' || rawKey === 'س') {
        e.preventDefault();
        e.stopPropagation();
        onAction('save');
        this.lastHandledAt = performance.now();
        return true;
      }
      if (mode === 'word') {
        if (mappedKey === 'd' || rawKey === 'ي') {
          e.preventDefault();
          e.stopPropagation();
          onAction('toggleDirection');
          this.lastHandledAt = performance.now();
          return true;
        }
        if (mappedKey === 'q' || rawKey === 'ض') {
          e.preventDefault();
          e.stopPropagation();
          onAction('quickMenu');
          this.lastHandledAt = performance.now();
          return true;
        }
        if (e.key === 'ArrowDown') {
          e.preventDefault();
          e.stopPropagation();
          onAction('nextBlock');
          this.lastHandledAt = performance.now();
          return true;
        }
        if (e.key === 'ArrowUp') {
          e.preventDefault();
          e.stopPropagation();
          onAction('prevBlock');
          this.lastHandledAt = performance.now();
          return true;
        }
      }
      if (e.key === 'Enter' && mode === 'excel') {
        e.preventDefault();
        e.stopPropagation();
        onAction('excelNewLineInCell');
        this.lastHandledAt = performance.now();
        return true;
      }
      if (mode === 'excel') {
        const excelAltTabMap: Record<string, string> = {
          '=': 'excelAutoSum',
          '+': 'excelAutoSum',
          h: 'excelTab_home',
          ا: 'excelTab_home',
          n: 'excelTab_insert',
          ى: 'excelTab_insert',
          m: 'excelTab_formulas',
          ة: 'excelTab_formulas',
          a: 'excelTab_data',
          ش: 'excelTab_data',
          w: 'excelTab_view',
          ص: 'excelTab_view',
          p: 'excelTab_layout',
          ح: 'excelTab_layout',
          f: 'excelTab_file',
          ب: 'excelTab_file',
        };
        const excelAction = excelAltTabMap[rawKey] || excelAltTabMap[mappedKey];
        if (excelAction) {
          e.preventDefault();
          e.stopPropagation();
          onAction(excelAction);
          this.lastHandledAt = performance.now();
          return true;
        }
      }
    }

    if (modifiers.shift && !modifiers.ctrl && !modifiers.alt) {
      if (
        e.key === 'ArrowRight' ||
        e.key === 'ArrowLeft' ||
        e.key === 'ArrowUp' ||
        e.key === 'ArrowDown'
      ) {
        e.preventDefault();
        e.stopPropagation();
        onAction(`select_${e.key}`);
        this.lastHandledAt = performance.now();
        return true;
      }

      if (rawKey.length === 1 && /[a-z]/.test(rawKey)) {
        e.preventDefault();
        e.stopPropagation();
        document.execCommand('insertText', false, rawKey.toUpperCase());
        onAction('uppercaseInserted');
        this.lastHandledAt = performance.now();
        return true;
      }
    }

    return false;
  }

  /**
   * معالجة حدث beforeinput للوحة مفاتيح أندرويد الافتراضية (Gboard / Samsung Keyboard)
   * يمنع كتابة الحرف عند تفعيل CTRL/ALT وينفذ الاختصار فوراً
   */
  static handleBeforeInput(
    e: InputEvent,
    modifiers: ShortcutModifiers,
    onAction: (action: string) => void,
    mode: AppMode = 'word'
  ): boolean {
    if (!modifiers.ctrl && !modifiers.alt && !modifiers.shift) return false;

    // تجنب التكرار إذا تم تنفيذ الحدث بالفعل عبر keydown
    if (performance.now() - this.lastHandledAt < 80) {
      return false;
    }

    if (
      modifiers.alt &&
      mode === 'excel' &&
      (e.inputType === 'insertLineBreak' || e.inputType === 'insertParagraph')
    ) {
      e.preventDefault();
      e.stopPropagation();
      onAction('excelNewLineInCell');
      this.lastHandledAt = performance.now();
      return true;
    }

    const rawData = (e.data || '').trim().toLowerCase();
    if (!rawData) return false;

    const mappedKey = this.arabicToEnglishMap[rawData] || rawData;

    if (modifiers.ctrl) {
      if (mappedKey in this.ctrlActionMap) {
        e.preventDefault();
        e.stopPropagation();
        return this.executeCtrlMappedKey(mappedKey, modifiers, onAction);
      }
    }

    if (modifiers.alt) {
      if (mappedKey === 's' || rawData === 'س') {
        e.preventDefault();
        e.stopPropagation();
        onAction('save');
        this.lastHandledAt = performance.now();
        return true;
      }
      if (mode === 'word') {
        if (mappedKey === 'd' || rawData === 'ي') {
          e.preventDefault();
          e.stopPropagation();
          onAction('toggleDirection');
          this.lastHandledAt = performance.now();
          return true;
        }
        if (mappedKey === 'q' || rawData === 'ض') {
          e.preventDefault();
          e.stopPropagation();
          onAction('quickMenu');
          this.lastHandledAt = performance.now();
          return true;
        }
      }
      if (mode === 'excel') {
        const excelAltTabMap: Record<string, string> = {
          '=': 'excelAutoSum',
          '+': 'excelAutoSum',
          h: 'excelTab_home',
          ا: 'excelTab_home',
          n: 'excelTab_insert',
          ى: 'excelTab_insert',
          m: 'excelTab_formulas',
          ة: 'excelTab_formulas',
          a: 'excelTab_data',
          ش: 'excelTab_data',
          w: 'excelTab_view',
          ص: 'excelTab_view',
          p: 'excelTab_layout',
          ح: 'excelTab_layout',
          f: 'excelTab_file',
          ب: 'excelTab_file',
        };
        const excelAction = excelAltTabMap[rawData] || excelAltTabMap[mappedKey];
        if (excelAction) {
          e.preventDefault();
          e.stopPropagation();
          onAction(excelAction);
          this.lastHandledAt = performance.now();
          return true;
        }
      }
    }

    if (modifiers.shift && !modifiers.ctrl && !modifiers.alt) {
      if (rawData.length === 1 && /[a-z]/.test(rawData)) {
        e.preventDefault();
        e.stopPropagation();
        document.execCommand('insertText', false, rawData.toUpperCase());
        onAction('uppercaseInserted');
        this.lastHandledAt = performance.now();
        return true;
      }
    }

    return false;
  }

  /**
   * اسم متوافق مع الإصدارات السابقة
   */
  static handleShortcut(
    e: KeyboardEvent,
    modifiers: ShortcutModifiers,
    onAction: (action: string) => void,
    mode: AppMode = 'word'
  ): boolean {
    return this.handleKeyDown(e, modifiers, onAction, mode);
  }
}
