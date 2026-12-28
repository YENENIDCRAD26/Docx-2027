import * as pdfjsLib from 'pdfjs-dist';
import JSZip from 'jszip';
import { Filesystem, Directory } from '@capacitor/filesystem';
import { Capacitor } from '@capacitor/core';
import { parsePdfFile, parseExcelFile, parseCsvFile, decompressPdfDocStatePayload } from './fileHandlers';
import { memoryManager } from './memoryManager';
import { cleanInvisibleTextChars, normalizeImportedWordHtml } from './wordHtmlNormalizer';
import { extractRichPdfImportResult, validateExtractedPdfContent } from './pdfTextExtractor';
import { extractRichDocxImport } from './docxImporter';
import { ExcelSheet, WordDocumentState } from '../types';

// ضبط مسار الـ Worker الخاص بـ PDF.js الموثوق والمحلي لمنع أخطاء cdnjs 404
if (typeof window !== 'undefined' && pdfjsLib.GlobalWorkerOptions) {
  try {
    pdfjsLib.GlobalWorkerOptions.workerSrc = '/pdf.worker.min.mjs';
  } catch {
    try {
      const version = (pdfjsLib as any).version || '6.5.438';
      pdfjsLib.GlobalWorkerOptions.workerSrc = `https://unpkg.com/pdfjs-dist@${version}/build/pdf.worker.min.mjs`;
    } catch {}
  }
}

export interface ImportResult {
  success: boolean;
  htmlContent: string;
  error?: string;
  title?: string;
  mode?: 'word' | 'excel';
  wordPartial?: Partial<WordDocumentState>;
  excelState?: { title: string; sheets: ExcelSheet[] };
  pdfRecoverySessionId?: string | null;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function arrayBufferToDataUrl(buffer: ArrayBuffer, mimeType: string): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return `data:${mimeType};base64,${btoa(binary)}`;
}

function getImageMimeFromExtension(ext: string): string {
  switch (ext) {
    case 'png':
      return 'image/png';
    case 'webp':
      return 'image/webp';
    case 'gif':
      return 'image/gif';
    case 'jpg':
    case 'jpeg':
    default:
      return 'image/jpeg';
  }
}

export class UniversalImporter {
  /**
   * دالة رئيسية موحدة لفتح واستيراد أي ملف بناءً على البيئة الحالية (ويب أو أندرويد)
   * تدعم: docx, doc, xlsx, xls, csv, pdf, txt, html, htm, png, jpg, jpeg, webp
   */
  public static async importFile(fileOrPath: File | string): Promise<ImportResult> {
    try {
      let arrayBuffer: ArrayBuffer | null = null;
      let extension = '';
      let documentTitle = 'مستند_مستورد';

      if (Capacitor.isNativePlatform() && typeof fileOrPath === 'string') {
        const cleanPath = fileOrPath.trim();
        let decodedPath = cleanPath;
        try {
          decodedPath = decodeURIComponent(cleanPath);
        } catch {}

        extension = decodedPath.split('?')[0].split('.').pop()?.toLowerCase() || '';
        documentTitle =
          decodedPath
            .split('?')[0]
            .split('/')
            .pop()
            ?.replace(/^\d{10,}_/, '')
            .replace(/\.[^/.]+$/, '') || 'مستند';

        // 1. إذا كان المسار file:// أو content:// نحاول أولاً جلبه مباشرة عبر Capacitor.convertFileSrc (أسرع وأقل استهلاكاً للـ RAM)
        if (cleanPath.startsWith('file://') || cleanPath.startsWith('/')) {
          try {
            const convertedUrl = Capacitor.convertFileSrc(cleanPath);
            const resp = await fetch(convertedUrl);
            if (resp.ok) {
              arrayBuffer = await resp.arrayBuffer();
            }
          } catch {
            // fallback to Filesystem below
          }
        }

        // 2. محاولة القراءة عبر Capacitor Filesystem
        if (!arrayBuffer) {
          let fileData: any = null;
          const attempts = cleanPath.startsWith('file://') || cleanPath.startsWith('/')
            ? [{ path: cleanPath }]
            : [
                { path: cleanPath, directory: Directory.Documents },
                { path: cleanPath, directory: Directory.ExternalStorage },
                { path: cleanPath, directory: Directory.Cache },
                { path: cleanPath },
              ];

          for (const attempt of attempts) {
            try {
              fileData = await Filesystem.readFile(attempt as any);
              if (fileData?.data) break;
            } catch {
              // continue
            }
          }

          if (!fileData || !fileData.data) {
            try {
              const rawDev = localStorage.getItem('office_saved_device_documents');
              if (rawDev) {
                const list = JSON.parse(rawDev);
                const found = list.find(
                  (d: any) => d.title === cleanPath || d.nativeUri === cleanPath || d.name === documentTitle
                );
                if (found && found.base64) {
                  fileData = { data: found.base64 };
                }
              }
            } catch {}
          }

          if (fileData?.data) {
            const rawData = fileData.data;
            if (typeof rawData === 'string') {
              const base64Clean = rawData.includes(',') ? rawData.split(',')[1] : rawData;
              const binaryString = window.atob(base64Clean);
              const len = binaryString.length;
              const bytes = new Uint8Array(len);
              for (let i = 0; i < len; i++) {
                bytes[i] = binaryString.charCodeAt(i);
              }
              arrayBuffer = bytes.buffer;
            } else if (rawData instanceof Blob) {
              arrayBuffer = await rawData.arrayBuffer();
            }
          }
        }

        if (!arrayBuffer) {
          return { success: false, htmlContent: '', error: `تعذر الوصول إلى الملف على الجهاز: ${cleanPath}` };
        }
      } else if (typeof fileOrPath === 'string') {
        extension = fileOrPath.split('?')[0].split('.').pop()?.toLowerCase() || '';
        documentTitle = fileOrPath.split('?')[0].split('/').pop()?.replace(/\.[^/.]+$/, '') || 'مستند';

        try {
          const rawDev = localStorage.getItem('office_saved_device_documents');
          if (rawDev) {
            const list = JSON.parse(rawDev);
            const found = list.find(
              (d: any) => d.title === fileOrPath || d.nativeUri === fileOrPath || d.name === documentTitle
            );
            if (found && found.base64) {
              const base64Clean = found.base64.includes(',') ? found.base64.split(',')[1] : found.base64;
              const binaryString = window.atob(base64Clean);
              const len = binaryString.length;
              const bytes = new Uint8Array(len);
              for (let i = 0; i < len; i++) {
                bytes[i] = binaryString.charCodeAt(i);
              }
              arrayBuffer = bytes.buffer;
            }
          }
        } catch {}

        if (!arrayBuffer && (fileOrPath.startsWith('blob:') || fileOrPath.startsWith('http'))) {
          try {
            const resp = await fetch(fileOrPath);
            if (resp.ok) {
              arrayBuffer = await resp.arrayBuffer();
            }
          } catch {}
        }

        if (!arrayBuffer) {
          return { success: false, htmlContent: '', error: 'تعذر قراءة بيانات الملف من الذاكرة المحلية.' };
        }
      } else if (fileOrPath instanceof File) {
        extension = fileOrPath.name.split('.').pop()?.toLowerCase() || '';
        documentTitle = fileOrPath.name.replace(/\.[^/.]+$/, '') || 'مستند';

        try {
          arrayBuffer = await fileOrPath.arrayBuffer();
        } catch (bufferErr) {
          console.warn('Direct arrayBuffer read failed, trying FileReader fallback:', bufferErr);
          try {
            arrayBuffer = await new Promise<ArrayBuffer>((resolve, reject) => {
              const reader = new FileReader();
              reader.onload = () => resolve(reader.result as ArrayBuffer);
              reader.onerror = () => reject(reader.error);
              reader.readAsArrayBuffer(fileOrPath);
            });
          } catch {
            try {
              const rawDev = localStorage.getItem('office_saved_device_documents');
              if (rawDev) {
                const list = JSON.parse(rawDev);
                const found = list.find((d: any) => d.title === fileOrPath.name || d.name === documentTitle);
                if (found && found.base64) {
                  const base64Clean = found.base64.includes(',') ? found.base64.split(',')[1] : found.base64;
                  const binaryString = window.atob(base64Clean);
                  const len = binaryString.length;
                  const bytes = new Uint8Array(len);
                  for (let i = 0; i < len; i++) {
                    bytes[i] = binaryString.charCodeAt(i);
                  }
                  arrayBuffer = bytes.buffer;
                }
              }
            } catch {}
          }
        }
      } else {
        return { success: false, htmlContent: '', error: 'ملف غير صالح أو مسار غير مدعوم.' };
      }

      if (!arrayBuffer) {
        return { success: false, htmlContent: '', error: 'تعذر قراءة محتوى الملف أو الوصول إلى بياناته.' };
      }

      const bytes = new Uint8Array(arrayBuffer);
      const isZipSignature = bytes.length >= 2 && bytes[0] === 0x50 && bytes[1] === 0x4b; // PK
      const isOle2Signature = bytes.length >= 4 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0; // OLE2 doc/xls
      const isPdfSignature = bytes.length >= 4 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46; // %PDF

      // 1. فحص التوقيع الثنائي لأرشيف ZIP (ملفات DOCX الحديثة وXLSX)
      if (isZipSignature) {
        let isDocx = extension === 'docx' || extension === 'dotx';
        let isXlsx = extension === 'xlsx';
        if (!isDocx && !isXlsx) {
          try {
            const probeZip = await new JSZip().loadAsync(arrayBuffer);
            if (probeZip.file('word/document.xml')) {
              isDocx = true;
            } else if (probeZip.file('xl/workbook.xml')) {
              isXlsx = true;
            }
          } catch {}
        }

        // إذا كان ملف وورد (أو ملف بدون امتداد تم سحبه من أندرويد)
        if (isDocx || (!isXlsx && (extension === 'doc' || !extension))) {
          const res = await this.parseDocx(arrayBuffer, documentTitle);
          return { ...res, title: res.title || documentTitle, mode: 'word' };
        }

        if (isXlsx) {
          try {
            const fakeFile =
              fileOrPath instanceof File
                ? fileOrPath
                : new File([arrayBuffer], `${documentTitle}.${extension || 'xlsx'}`);
            const parsedExcel = await parseExcelFile(fakeFile);
            return {
              success: true,
              htmlContent: '<div class="excel-imported-data">تم استيراد بيانات جدول الإكسل بنجاح</div>',
              title: parsedExcel.title || documentTitle,
              mode: 'excel',
              excelState: parsedExcel,
            };
          } catch (xlsxErr: any) {
            return {
              success: false,
              htmlContent: '',
              error: `تعذر تحليل جدول الإكسل: ${xlsxErr?.message || xlsxErr}`,
            };
          }
        }
      }

      // 2. فحص صيغة Word 97-2003 (.doc) القديمة OLE2 وإظهار رسالة واضحة بدلاً من عرض رموز تالفة
      if (isOle2Signature) {
        return {
          success: false,
          htmlContent: '',
          error: 'الملف بصيغة Word 97-2003 (.doc) القديمة غير المضغوطة. يرجى حفظه أو تحويله إلى صيغة Word الحديثة (.docx) لفتحه وتحريره بدقة كاملة داخل المحرر.',
        };
      }

      // 3. فحص مستندات PDF
      if (isPdfSignature || extension === 'pdf') {
        const res = await this.parsePdf(arrayBuffer, fileOrPath instanceof File ? fileOrPath : undefined, documentTitle);
        return { ...res, title: res.title || documentTitle, mode: 'word' };
      }

      // 4. التوجيه لبقية الصيغ المدعومة
      if (extension === 'docx' || extension === 'doc' || extension === 'dotx' || extension === 'rtf') {
        const res = await this.parseDocx(arrayBuffer, documentTitle);
        return { ...res, title: res.title || documentTitle, mode: 'word' };
      }

      if (extension === 'xlsx' || extension === 'xls' || extension === 'csv') {
        try {
          const fakeFile =
            fileOrPath instanceof File
              ? fileOrPath
              : new File([arrayBuffer], `${documentTitle}.${extension}`);
          const parsedExcel =
            extension === 'csv' ? await parseCsvFile(fakeFile) : await parseExcelFile(fakeFile);
          return {
            success: true,
            htmlContent: '<div class="excel-imported-data">تم استيراد بيانات جدول الإكسل بنجاح</div>',
            title: parsedExcel.title || documentTitle,
            mode: 'excel',
            excelState: parsedExcel,
          };
        } catch (xlsxErr: any) {
          return {
            success: false,
            htmlContent: '',
            error: `تعذر تحليل جدول الإكسل: ${xlsxErr?.message || xlsxErr}`,
          };
        }
      }

      if (extension === 'txt') {
        // حماية: التأكد من أن الملف نصي فعلاً ولا يحتوي على بايتات ثنائية أو ترويسات PDF أو Mojibake
        const sample = bytes.subarray(0, 4096);
        const sampleLatin = new TextDecoder('latin1').decode(bytes.subarray(0, 512));
        if (
          /%PDF-\d\.\d/.test(sampleLatin) ||
          sample.some((b) => b === 0 || b < 9 || (b > 13 && b < 32 && b !== 27))
        ) {
          return {
            success: false,
            htmlContent: '',
            error: 'الملف يحتوي على بيانات ثنائية أو ترويسات PDF غير نصية؛ تم رفض قراءته كنص خام.',
          };
        }

        const rawText = cleanInvisibleTextChars(new TextDecoder('utf-8').decode(bytes));
        if (!validateExtractedPdfContent(rawText).isValid) {
          return {
            success: false,
            htmlContent: '',
            error: 'الملف يحتوي على رموز مشفّرة (Mojibake) أو بيانات غير نصية صالحة.',
          };
        }
        const hasArabic = /[\u0600-\u06FF]/.test(rawText);
        const docDir: 'rtl' | 'ltr' = hasArabic ? 'rtl' : 'ltr';
        const paragraphs = rawText
          .split(/\r?\n/)
          .map((line) => line.replace(/\s+/g, ' ').trim())
          .map((line) => {
            if (!line) return `<p dir="${docDir}"><br/></p>`;
            const lineDir: 'rtl' | 'ltr' = /[\u0600-\u06FF]/.test(line) ? 'rtl' : /[A-Za-z]/.test(line) ? 'ltr' : docDir;
            return `<p dir="${lineDir}">${escapeHtml(line)}</p>`;
          })
          .join('');
        return {
          success: true,
          htmlContent: normalizeImportedWordHtml(paragraphs || `<p dir="${docDir}"><br></p>`),
          title: documentTitle,
          mode: 'word',
          wordPartial: {
            direction: docDir,
            textAlign: docDir === 'rtl' ? 'right' : 'left',
          },
        };
      }

      if (extension === 'html' || extension === 'htm') {
        const rawHtml = new TextDecoder('utf-8').decode(bytes);
        const cleanBody = normalizeImportedWordHtml(rawHtml);
        const hasArabic = /[\u0600-\u06FF]/.test(cleanBody.replace(/<[^>]*>/g, ''));
        const docDir: 'rtl' | 'ltr' = hasArabic ? 'rtl' : 'ltr';
        return {
          success: true,
          htmlContent: cleanBody,
          title: documentTitle,
          mode: 'word',
          wordPartial: {
            direction: docDir,
            textAlign: docDir === 'rtl' ? 'right' : 'left',
          },
        };
      }

      if (['png', 'jpg', 'jpeg', 'webp', 'gif'].includes(extension)) {
        const mimeType = getImageMimeFromExtension(extension);
        const rawDataUrl = arrayBufferToDataUrl(arrayBuffer, mimeType);
        const optimizedDataUrl = await memoryManager.compressImageDataUrlIfOversized(rawDataUrl, 1600, 0.85);
        const html = `<div class="word-image-wrapper" data-word-image-wrapper="true" data-wrap-mode="inline" contenteditable="false" style="text-align: center; position: relative; margin: 12px 0;"><img src="${optimizedDataUrl}" data-word-image="true" data-wrap-mode="inline" loading="lazy" decoding="async" style="width: 12cm; max-width: 100%; height: auto; border-radius: 6px; box-shadow: 0 6px 18px rgba(0,0,0,0.12);" alt="${escapeHtml(documentTitle)}" /></div><p dir="rtl"><br></p>`;
        return {
          success: true,
          htmlContent: html,
          title: documentTitle,
          mode: 'word',
        };
      }

      return {
        success: false,
        htmlContent: '',
        error: 'صيغة الملف غير مدعومة. الصيغ المدعومة: docx, xlsx, pdf, txt, html, png, jpg, jpeg.',
      };
    } catch (err: any) {
      console.error('خطأ أثناء استيراد الملف:', err);
      return { success: false, htmlContent: '', error: `فشل قراءة الملف: ${err.message || 'خطأ غير معروف'}` };
    }
  }

  // معالجة ملفات Word مع استخراج كامل التنسيقات والأبعاد والهوامش
  public static async parseDocx(arrayBuffer: ArrayBuffer, title?: string): Promise<ImportResult> {
    try {
      const bytes = new Uint8Array(arrayBuffer);
      const isZip = bytes.length >= 2 && bytes[0] === 0x50 && bytes[1] === 0x4b;

      if (isZip) {
        const richRes = await extractRichDocxImport(arrayBuffer, title);
        if (richRes.html && richRes.html.trim() && richRes.html !== '<p dir="rtl"><br></p>') {
          return {
            success: true,
            htmlContent: richRes.html,
            wordPartial: richRes.restoredState,
            title: richRes.title || title,
          };
        }
      }

      // Legacy OLE2 .doc binary check -> return clear error
      if (bytes.length >= 4 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
        return {
          success: false,
          htmlContent: '',
          error: 'الملف بصيغة Word 97-2003 (.doc) القديمة غير المضغوطة. يرجى حفظه أو تحويله إلى صيغة Word الحديثة (.docx) لفتحه وتحريره بدقة كاملة داخل المحرر.',
        };
      }

      // RTF or HTML wrapped inside .doc
      const sample = bytes.subarray(0, 512);
      const hasNull = sample.some((b) => b === 0);
      if (!hasNull) {
        const text = new TextDecoder('utf-8').decode(bytes);
        if (text.includes('<html') || text.includes('<p') || text.includes('<div')) {
          return { success: true, htmlContent: normalizeImportedWordHtml(text), title };
        }
        if (text.startsWith('{\\rtf')) {
          const cleanRtf = cleanInvisibleTextChars(
            text
              .replace(/\\par/g, '\n')
              .replace(/\\tab/g, ' ')
              .replace(/\\'[0-9a-fA-F]{2}/g, ' ')
              .replace(/\\[a-zA-Z]+-?[0-9]* ?/g, '')
              .replace(/[{}]/g, '')
              .trim()
          );
          if (cleanRtf) {
            const hasAr = /[\u0600-\u06FF]/.test(cleanRtf);
            const dir = hasAr ? 'rtl' : 'ltr';
            const html = normalizeImportedWordHtml(
              cleanRtf
                .split(/\n+/)
                .map((l) => l.replace(/\s+/g, ' ').trim())
                .filter(Boolean)
                .map((l) => `<p dir="${dir}">${escapeHtml(l)}</p>`)
                .join('')
            );
            return {
              success: true,
              htmlContent: html,
              wordPartial: { direction: dir, textAlign: dir === 'rtl' ? 'right' : 'left' },
              title,
            };
          }
        }
      }

      return {
        success: false,
        htmlContent: '',
        error: 'تعذر فك ضغط واستخراج محتوى مستند Word (.docx)؛ قد يكون الملف فارغاً أو تالفاً أو محمياً بكلمة مرور.',
      };
    } catch (docxErr: any) {
      console.error('Error parsing docx:', docxErr);
      return { success: false, htmlContent: '', error: `خطأ أثناء تحويل ملف الوورد: ${docxErr.message || docxErr}` };
    }
  }

  // معالجة ملفات PDF مع إعادة بناء الأسطر والفقرات والكشف عن النصوص التالفة واستعادة التخطيط الهندسي الكامل
  public static async parsePdf(arrayBuffer: ArrayBuffer, originalFile?: File, title?: string): Promise<ImportResult> {
    try {
      // 1. Check for embedded Office Pro document state (compressed GZ or raw lossless restoration)
      try {
        const latinText = new TextDecoder('latin1').decode(new Uint8Array(arrayBuffer));
        const parsed = await decompressPdfDocStatePayload(latinText);
        if (parsed && (parsed.contentHtml || parsed.title)) {
          return {
            success: true,
            title: parsed.title || title,
            htmlContent: normalizeImportedWordHtml(parsed.contentHtml || '<p dir="rtl"><br></p>'),
            wordPartial: parsed,
          };
        }
      } catch {}

      if (typeof window !== 'undefined' && pdfjsLib.GlobalWorkerOptions) {
        if (!pdfjsLib.GlobalWorkerOptions.workerSrc || pdfjsLib.GlobalWorkerOptions.workerSrc.includes('cdnjs.cloudflare.com')) {
          pdfjsLib.GlobalWorkerOptions.workerSrc = '/pdf.worker.min.mjs';
        }
      }

      // Keep an untouched source copy because pdfjsLib transfers the Uint8Array buffer to its worker (detaching it)
      const safeSourceBuffer = arrayBuffer.slice(0);
      let pdfDocument: any = null;
      try {
        const loadingTask = pdfjsLib.getDocument({
          data: new Uint8Array(safeSourceBuffer.slice(0)),
          useSystemFonts: true,
        } as any);
        pdfDocument = await loadingTask.promise;
      } catch (workerErr) {
        console.warn('Primary PDF worker attempt notice, trying secondary fallback:', workerErr);
        try {
          const version = (pdfjsLib as any).version || '6.5.438';
          pdfjsLib.GlobalWorkerOptions.workerSrc = `https://unpkg.com/pdfjs-dist@${version}/build/pdf.worker.min.mjs`;
          const loadingTaskFallback = pdfjsLib.getDocument({
            data: new Uint8Array(safeSourceBuffer.slice(0)),
          } as any);
          pdfDocument = await loadingTaskFallback.promise;
        } catch (secondErr) {
          console.warn('Secondary PDF worker failed, falling back to raw stream text extraction:', secondErr);
        }
      }

      if (pdfDocument) {
        const richResult = await extractRichPdfImportResult(pdfDocument, {
          renderScannedFallback: false,
          enableSmartOcr: true,
          autoOcrLimit: 1,
          sourceArrayBuffer: safeSourceBuffer.slice(0),
          title: title || originalFile?.name?.replace(/\.[^/.]+$/, '') || 'مستند PDF',
        });
        if (typeof pdfDocument.destroy === 'function') {
          await pdfDocument.destroy().catch(() => {});
        }

        const candidateHtml = richResult.html && richResult.html.trim() ? normalizeImportedWordHtml(richResult.html) : '';
        const validation = validateExtractedPdfContent(candidateHtml);
        const safeHtml = validation.isValid && candidateHtml ? candidateHtml : '<p dir="rtl"><br></p>';

        return {
          success: true,
          htmlContent: safeHtml,
          wordPartial: richResult.extractedMetadata,
          pdfRecoverySessionId: richResult.sessionId,
        };
      }

      if (originalFile) {
        try {
          const visualPdfResult = await parsePdfFile(originalFile);
          const candidateHtml = visualPdfResult.html && visualPdfResult.html.trim() ? normalizeImportedWordHtml(visualPdfResult.html) : '';
          const validation = validateExtractedPdfContent(candidateHtml);
          const safeHtml = validation.isValid && candidateHtml ? candidateHtml : '<p dir="rtl"><br></p>';
          if (safeHtml || visualPdfResult.pdfRecoverySessionId) {
            return {
              success: true,
              htmlContent: safeHtml || '<p dir="rtl"><br></p>',
              wordPartial: visualPdfResult.restoredState,
              pdfRecoverySessionId: visualPdfResult.pdfRecoverySessionId || null,
            };
          }
        } catch (fallbackErr: any) {
          return {
            success: false,
            htmlContent: '',
            error: fallbackErr?.message || 'تعذر تحليل بنية ملف PDF؛ تم منع قراءته كنص خام (text/latin1).',
          };
        }
      }

      return {
        success: false,
        htmlContent: '',
        error: 'تعذر تحليل بنية ملف PDF أو أن الملف ممسوح ضوئياً وتالف؛ تم منع القراءة كنص خام.',
      };
    } catch (pdfErr: any) {
      console.error('Error parsing pdf:', pdfErr);
      return {
        success: false,
        htmlContent: '',
        error: `تعذر قراءة ملف PDF دون التحويل لنص خام: ${pdfErr.message || pdfErr}`,
      };
    }
  }
}
