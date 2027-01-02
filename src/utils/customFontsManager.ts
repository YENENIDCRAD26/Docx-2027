export type CustomFontFormat = 'ttf' | 'otf' | 'woff2';
export type CustomFontScript = 'rtl' | 'latin' | 'both';

export interface CustomFontRecord {
  id: string;
  family: string;
  displayName: string;
  fileName: string;
  format: CustomFontFormat;
  mimeType: string;
  weights: string[];
  script: CustomFontScript;
  sizeBytes: number;
  installedAt: number;
  cssStack: string;
}

export interface ImportCustomFontOptions {
  displayName?: string;
  weights?: string[];
  script?: CustomFontScript;
}

export const CUSTOM_FONTS_UPDATED_EVENT = 'word-custom-fonts-updated';
export const CUSTOM_FONTS_META_KEY = 'office_custom_fonts_meta_v1';
export const CUSTOM_DEFAULT_FONT_KEY = 'office_custom_default_font_v1';

const DB_NAME = 'office_custom_fonts_db_v1';
const DB_VERSION = 1;
const STORE_NAME = 'fonts';
const MAX_FONT_BYTES = 25 * 1024 * 1024; // 25 MB
const DEFAULT_WEIGHTS = ['300', '400', '500', '600', '700', '800', '900'];

const FALLBACK_STACK_RTL = "'Amiri', 'Noto Naskh Arabic', 'Cairo', serif";
const FALLBACK_STACK_LATIN = "'Cairo', 'IBM Plex Sans Arabic', 'Amiri', sans-serif";

// In-memory caches to keep typing, preview, and PDF export instant without repeated IndexedDB reads
const registeredFacesById = new Map<string, FontFace[]>();
const base64CacheById = new Map<string, string>();
let dbPromise: Promise<IDBDatabase> | null = null;
let initPromise: Promise<CustomFontRecord[]> | null = null;
let memoryMetaCache: CustomFontRecord[] | null = null;

function openFontsDb(): Promise<IDBDatabase> {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise<IDBDatabase>((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('التخزين المحلي IndexedDB غير متاح في هذا المتصفح.'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => {
      dbPromise = null;
      reject(req.error || new Error('تعذر فتح قاعدة بيانات الخطوط.'));
    };
  });
  return dbPromise;
}

function sanitizeFontFamilyName(raw: string): string {
  const cleaned = raw
    .replace(/\.(ttf|otf|woff2)$/i, '')
    .replace(/['"\\<>:;{}()\[\],]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return cleaned.slice(0, 64) || `CustomFont_${Date.now().toString().slice(-4)}`;
}

function detectFormatFromName(fileName: string): CustomFontFormat | null {
  const m = fileName.trim().toLowerCase().match(/\.(ttf|otf|woff2)$/);
  if (!m) return null;
  return m[1] as CustomFontFormat;
}

function mimeTypeForFormat(format: CustomFontFormat): string {
  if (format === 'woff2') return 'font/woff2';
  if (format === 'otf') return 'font/otf';
  return 'font/ttf';
}

function cssFormatHint(format: CustomFontFormat): string {
  if (format === 'woff2') return 'woff2';
  if (format === 'otf') return 'opentype';
  return 'truetype';
}

function buildCssStack(family: string, script: CustomFontScript): string {
  const safeFamily = family.replace(/['"]/g, '');
  const fallback = script === 'latin' ? FALLBACK_STACK_LATIN : FALLBACK_STACK_RTL;
  return `'${safeFamily}', ${fallback}`;
}

function hasValidFontMagicBytes(buffer: ArrayBuffer, format: CustomFontFormat): boolean {
  if (!buffer || buffer.byteLength < 12) return false;
  const view = new DataView(buffer);
  const sig = view.getUint32(0, false);
  const ascii = String.fromCharCode(
    view.getUint8(0),
    view.getUint8(1),
    view.getUint8(2),
    view.getUint8(3)
  );
  if (format === 'woff2') {
    return ascii === 'wOF2';
  }
  if (format === 'otf') {
    return ascii === 'OTTO' || sig === 0x00010000;
  }
  // TTF accepts sfnt 1.0, 'true', 'typ1', or even CFF/OTTO misnamed as .ttf
  return sig === 0x00010000 || ascii === 'true' || ascii === 'typ1' || ascii === 'OTTO';
}

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode.apply(null, Array.from(slice));
  }
  return btoa(binary);
}

function readMetaFromLocalStorage(): CustomFontRecord[] {
  if (memoryMetaCache) return memoryMetaCache;
  if (typeof window === 'undefined') return [];
  try {
    const raw = localStorage.getItem(CUSTOM_FONTS_META_KEY);
    if (!raw) {
      memoryMetaCache = [];
      return [];
    }
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) {
      memoryMetaCache = [];
      return [];
    }
    const clean: CustomFontRecord[] = parsed.filter(
      (item): item is CustomFontRecord =>
        Boolean(item && typeof item.id === 'string' && typeof item.family === 'string' && typeof item.cssStack === 'string')
    );
    memoryMetaCache = clean;
    return clean;
  } catch {
    memoryMetaCache = [];
    return [];
  }
}

function writeMetaToLocalStorage(records: CustomFontRecord[]): void {
  memoryMetaCache = records;
  if (typeof window === 'undefined') return;
  try {
    localStorage.setItem(CUSTOM_FONTS_META_KEY, JSON.stringify(records));
  } catch {
    // ignore quota issues
  }
  try {
    window.dispatchEvent(new CustomEvent(CUSTOM_FONTS_UPDATED_EVENT, { detail: records }));
  } catch {}
}

export function getInstalledCustomFonts(): CustomFontRecord[] {
  return readMetaFromLocalStorage();
}

export function getDefaultCustomFontId(): string | null {
  if (typeof window === 'undefined') return null;
  try {
    return localStorage.getItem(CUSTOM_DEFAULT_FONT_KEY) || null;
  } catch {
    return null;
  }
}

export function getDefaultCustomFontStack(): string | null {
  const defaultId = getDefaultCustomFontId();
  if (!defaultId) return null;
  const match = getInstalledCustomFonts().find((f) => f.id === defaultId);
  return match ? match.cssStack : null;
}

export function setDefaultCustomFont(fontId: string | null): void {
  if (typeof window === 'undefined') return;
  try {
    if (fontId) {
      localStorage.setItem(CUSTOM_DEFAULT_FONT_KEY, fontId);
    } else {
      localStorage.removeItem(CUSTOM_DEFAULT_FONT_KEY);
    }
  } catch {}
  try {
    window.dispatchEvent(new CustomEvent(CUSTOM_FONTS_UPDATED_EVENT, { detail: getInstalledCustomFonts() }));
  } catch {}
}

async function registerFontFaceInDocument(record: CustomFontRecord, buffer: ArrayBuffer): Promise<boolean> {
  if (typeof document === 'undefined' || typeof FontFace === 'undefined') return false;

  // Unregister previous instances for the same id
  const existingFaces = registeredFacesById.get(record.id);
  if (existingFaces) {
    existingFaces.forEach((face) => {
      try {
        (document.fonts as any).delete?.(face);
      } catch {}
    });
  }

  const createdFaces: FontFace[] = [];
  const familyName = record.family;

  // Try registering as full weight range first so 300-900 work seamlessly for variable & static fonts
  let registered = false;
  try {
    const face = new FontFace(familyName, buffer.slice(0), {
      weight: '300 900',
      style: 'normal',
      display: 'swap',
    });
    const loaded = await face.load();
    document.fonts.add(loaded);
    createdFaces.push(loaded);
    registered = true;
  } catch {
    // Fallback for older Android WebViews that reject weight range descriptors on static fonts
    const weightsToTry = record.weights.length > 0 ? record.weights : ['400', '700'];
    for (const weight of weightsToTry) {
      try {
        const face = new FontFace(familyName, buffer.slice(0), {
          weight,
          style: 'normal',
          display: 'swap',
        });
        const loaded = await face.load();
        document.fonts.add(loaded);
        createdFaces.push(loaded);
        registered = true;
      } catch {
        // continue trying remaining weights
      }
    }
    if (!registered) {
      const face = new FontFace(familyName, buffer.slice(0), {
        weight: '400',
        style: 'normal',
        display: 'swap',
      });
      const loaded = await face.load();
      document.fonts.add(loaded);
      createdFaces.push(loaded);
      registered = true;
    }
  }

  if (registered) {
    registeredFacesById.set(record.id, createdFaces);
  }
  return registered;
}

async function readFontBufferFromDb(id: string): Promise<ArrayBuffer | null> {
  try {
    const db = await openFontsDb();
    return await new Promise<ArrayBuffer | null>((resolve) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).get(id);
      req.onsuccess = () => {
        const row = req.result as { id: string; meta: CustomFontRecord; buffer: ArrayBuffer } | undefined;
        resolve(row?.buffer || null);
      };
      req.onerror = () => resolve(null);
    });
  } catch {
    return null;
  }
}

async function writeFontEntryToDb(meta: CustomFontRecord, buffer: ArrayBuffer): Promise<void> {
  const db = await openFontsDb();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).put({ id: meta.id, meta, buffer });
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error || new Error('تعذر حفظ الخط محلياً.'));
  });
}

async function deleteFontEntryFromDb(id: string): Promise<void> {
  const db = await openFontsDb();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).delete(id);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error || new Error('تعذر حذف الخط من التخزين المحلي.'));
  });
}

export async function initializeCustomFonts(): Promise<CustomFontRecord[]> {
  if (typeof window === 'undefined') return [];
  if (initPromise) return initPromise;

  initPromise = (async () => {
    try {
      const db = await openFontsDb();
      const rows = await new Promise<Array<{ id: string; meta: CustomFontRecord; buffer: ArrayBuffer }>>((resolve) => {
        const tx = db.transaction(STORE_NAME, 'readonly');
        const req = tx.objectStore(STORE_NAME).getAll();
        req.onsuccess = () => resolve((req.result as any[]) || []);
        req.onerror = () => resolve([]);
      });

      const validMetas: CustomFontRecord[] = [];
      for (const row of rows) {
        if (!row?.meta?.id || !row?.buffer) continue;
        try {
          const ok = await registerFontFaceInDocument(row.meta, row.buffer);
          if (ok) {
            validMetas.push(row.meta);
          }
        } catch {
          // Skip broken entry without breaking app startup or built-in fallback fonts
        }
      }

      validMetas.sort((a, b) => b.installedAt - a.installedAt);
      writeMetaToLocalStorage(validMetas);
      return validMetas;
    } catch {
      return readMetaFromLocalStorage();
    }
  })();

  return initPromise;
}

export async function importCustomFontFile(
  file: File,
  options?: ImportCustomFontOptions
): Promise<CustomFontRecord> {
  if (!file) {
    throw new Error('لم يتم اختيار أي ملف خط.');
  }
  const format = detectFormatFromName(file.name);
  if (!format) {
    throw new Error('صيغة الملف غير مدعومة. يرجى اختيار ملف خط بصيغة (.ttf أو .otf أو .woff2).');
  }
  if (file.size <= 0) {
    throw new Error('ملف الخط فارغ أو غير صالح.');
  }
  if (file.size > MAX_FONT_BYTES) {
    throw new Error('حجم ملف الخط يتجاوز الحد الأقصى المسموح به (25 ميجابايت).');
  }

  const buffer = await file.arrayBuffer();
  if (!hasValidFontMagicBytes(buffer, format)) {
    throw new Error('ملف الخط تالف أو لا يحتوي على ترويسة خط صالحة (TTF / OTF / WOFF2).');
  }

  const baseFamily = sanitizeFontFamilyName(options?.displayName || file.name);
  const existing = getInstalledCustomFonts();
  const normalizedBase = baseFamily.toLowerCase();
  const duplicate = existing.find((f) => f.family.toLowerCase() === normalizedBase);
  const finalFamily = duplicate ? `${baseFamily} ${existing.length + 1}` : baseFamily;

  const weights =
    options?.weights && options.weights.length > 0
      ? options.weights.filter((w) => DEFAULT_WEIGHTS.includes(w))
      : [...DEFAULT_WEIGHTS];
  const script: CustomFontScript = options?.script || 'both';
  const id = `cf_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;

  const record: CustomFontRecord = {
    id,
    family: finalFamily,
    displayName: (options?.displayName || '').trim() || finalFamily,
    fileName: file.name,
    format,
    mimeType: mimeTypeForFormat(format),
    weights: weights.length > 0 ? weights : [...DEFAULT_WEIGHTS],
    script,
    sizeBytes: file.size,
    installedAt: Date.now(),
    cssStack: buildCssStack(finalFamily, script),
  };

  // Validate parsing & loading with FontFace API before persisting anything
  try {
    const ok = await registerFontFaceInDocument(record, buffer);
    if (!ok) {
      throw new Error('فشل تسجيل الخط في المتصفح.');
    }
  } catch {
    throw new Error('تعذر قراءة ملف الخط عبر محرك الخطوط. قد يكون الملف تالفاً أو غير متوافق.');
  }

  await writeFontEntryToDb(record, buffer);
  const nextList = [record, ...existing.filter((f) => f.id !== record.id)];
  writeMetaToLocalStorage(nextList);

  return record;
}

export async function removeCustomFont(id: string): Promise<CustomFontRecord[]> {
  const faces = registeredFacesById.get(id);
  if (faces && typeof document !== 'undefined') {
    faces.forEach((face) => {
      try {
        (document.fonts as any).delete?.(face);
      } catch {}
    });
  }
  registeredFacesById.delete(id);
  base64CacheById.delete(id);

  try {
    await deleteFontEntryFromDb(id);
  } catch {}

  if (getDefaultCustomFontId() === id) {
    setDefaultCustomFont(null);
  }

  const next = getInstalledCustomFonts().filter((f) => f.id !== id);
  writeMetaToLocalStorage(next);
  return next;
}

export async function ensureCustomFontsLoadedForExport(fontNames: string[] = []): Promise<void> {
  if (typeof document === 'undefined') return;
  const installed = await initializeCustomFonts();
  if (installed.length === 0) return;

  const requestedLower = new Set<string>();
  fontNames.forEach((entry) => {
    if (!entry) return;
    entry.split(',').forEach((part) => {
      const clean = part.replace(/['"]/g, '').trim().toLowerCase();
      if (clean) requestedLower.add(clean);
    });
  });

  const matching =
    requestedLower.size === 0
      ? installed
      : installed.filter(
          (f) =>
            requestedLower.has(f.family.toLowerCase()) ||
            requestedLower.has(f.displayName.toLowerCase())
        );

  if (matching.length === 0) return;

  for (const record of matching) {
    if (!registeredFacesById.has(record.id)) {
      const buffer = await readFontBufferFromDb(record.id);
      if (buffer) {
        await registerFontFaceInDocument(record, buffer).catch(() => {});
      }
    }
    try {
      await document.fonts.load(`400 14pt "${record.family}"`).catch(() => {});
      await document.fonts.load(`700 14pt "${record.family}"`).catch(() => {});
    } catch {}
  }

  if (document.fonts?.ready) {
    await document.fonts.ready.catch(() => {});
  }
}

export async function getCustomFontInlineFontFaceCss(targetFamilyNames: string[] = []): Promise<string> {
  const installed = await initializeCustomFonts();
  if (installed.length === 0) return '';

  const targetLower = new Set(targetFamilyNames.map((n) => n.replace(/['"]/g, '').trim().toLowerCase()).filter(Boolean));
  const selected =
    targetLower.size === 0
      ? installed
      : installed.filter(
          (f) => targetLower.has(f.family.toLowerCase()) || targetLower.has(f.displayName.toLowerCase())
        );

  if (selected.length === 0) return '';

  const rules: string[] = [];
  for (const record of selected) {
    let b64 = base64CacheById.get(record.id);
    if (!b64) {
      const buffer = await readFontBufferFromDb(record.id);
      if (!buffer) continue;
      try {
        b64 = arrayBufferToBase64(buffer);
        base64CacheById.set(record.id, b64);
      } catch {
        continue;
      }
    }
    const fmt = cssFormatHint(record.format);
    const mime = record.mimeType || mimeTypeForFormat(record.format);
    rules.push(
      `@font-face { font-family: '${record.family}'; font-style: normal; font-weight: 300 900; src: url(data:${mime};base64,${b64}) format('${fmt}'); }`
    );
  }

  return rules.join('\n');
}

export function formatFontSizeKb(bytes: number): string {
  if (bytes >= 1024 * 1024) {
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }
  return `${Math.max(1, Math.round(bytes / 1024))} KB`;
}
