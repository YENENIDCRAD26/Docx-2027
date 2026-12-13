import { initializeApp, getApps, getApp } from 'firebase/app';
import {
  getAuth,
  GoogleAuthProvider,
  signInWithPopup,
  signOut,
  onAuthStateChanged,
  User,
} from 'firebase/auth';
import {
  getFirestore,
  initializeFirestore,
  persistentLocalCache,
  persistentMultipleTabManager,
  memoryLocalCache,
  disableNetwork,
  enableNetwork,
  doc,
  setDoc,
  updateDoc,
  getDoc,
  getDocFromServer,
  deleteDoc,
  collection,
  getDocs,
  query,
  where,
  limit,
  serverTimestamp,
  Timestamp,
  Firestore,
} from 'firebase/firestore';
import config from '../firebase-applet-config.json';
import { isOfflineModeActive } from './services/offlineModeManager';

const app = getApps().length > 0 ? getApp() : initializeApp(config);
export const auth = getAuth(app);

const googleProvider = new GoogleAuthProvider();
googleProvider.setCustomParameters({ prompt: 'select_account' });

function createFirestoreInstance(): Firestore {
  const dbId = config.firestoreDatabaseId || undefined;
  try {
    return initializeFirestore(
      app,
      {
        experimentalAutoDetectLongPolling: true,
        ignoreUndefinedProperties: true,
        localCache: persistentLocalCache({
          tabManager: persistentMultipleTabManager(),
        }),
      },
      dbId
    );
  } catch {
    try {
      return initializeFirestore(
        app,
        {
          experimentalAutoDetectLongPolling: true,
          ignoreUndefinedProperties: true,
          localCache: memoryLocalCache(),
        },
        dbId
      );
    } catch {
      return dbId ? getFirestore(app, dbId) : getFirestore(app);
    }
  }
}

export const db = createFirestoreInstance();

// Suppress noisy offline/unavailable Firestore backend connection error logs in preview environments
if (typeof window !== 'undefined' && typeof console !== 'undefined') {
  const origError = console.error;
  console.error = (...args: any[]) => {
    const joined = args.map((a) => String(a || '')).join(' ');
    if (
      joined.includes('Cloud Firestore backend') ||
      joined.includes('Could not reach') ||
      joined.includes('ERR_CONNECTION_REFUSED') ||
      joined.includes('Failed to obtain primary lease') ||
      joined.includes('Backfill Indexes')
    ) {
      return;
    }
    origError(...args);
  };
}

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

export interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  };
}

export function isOfflineOrNetworkError(error: unknown): boolean {
  const msg = (error instanceof Error ? error.message : String(error)).toLowerCase();
  const code =
    typeof error === 'object' && error !== null && 'code' in error
      ? String((error as any).code).toLowerCase()
      : '';
  return (
    code === 'unavailable' ||
    code === 'deadline-exceeded' ||
    msg.includes('client is offline') ||
    msg.includes('could not reach cloud firestore backend') ||
    msg.includes('network') ||
    msg.includes('failed to fetch')
  );
}

export function handleFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null,
  options?: { rethrow?: boolean }
): FirestoreErrorInfo {
  const message = error instanceof Error ? error.message : String(error);
  const errInfo: FirestoreErrorInfo = {
    error: message,
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo:
        auth.currentUser?.providerData?.map((provider) => ({
          providerId: provider.providerId,
          email: provider.email,
        })) || [],
    },
    operationType,
    path,
  };

  if (isOfflineOrNetworkError(error)) {
    console.warn(`Firestore offline fallback (${operationType} ${path || ''}):`, message);
  } else {
    console.error('Firestore Error: ', JSON.stringify(errInfo));
  }

  if (options?.rethrow) {
    throw new Error(JSON.stringify(errInfo));
  }
  return errInfo;
}

let connectionValidated = false;
let offlineBackoffUntil = 0;
let networkDisabledByOffline = false;
let connectionValidationPromise: Promise<boolean> | null = null;
let authReadyPromise: Promise<User | null> | null = null;

const OFFLINE_BACKOFF_MS = 60_000;

export function markBackendUnavailable(cooldownMs: number = OFFLINE_BACKOFF_MS): void {
  offlineBackoffUntil = Date.now() + cooldownMs;
}

export function clearBackendBackoff(): void {
  offlineBackoffUntil = 0;
}

export function isUserAuthenticatedForCloud(): boolean {
  const user = auth.currentUser;
  return Boolean(user && !user.isAnonymous && user.emailVerified);
}

export function waitForAuthReady(): Promise<User | null> {
  if (auth.currentUser) {
    return Promise.resolve(auth.currentUser);
  }
  if (authReadyPromise) {
    return authReadyPromise;
  }
  authReadyPromise = new Promise<User | null>((resolve) => {
    const timer =
      typeof window !== 'undefined'
        ? window.setTimeout(() => {
            unsubscribe();
            resolve(auth.currentUser);
          }, 2500)
        : null;
    const unsubscribe = onAuthStateChanged(
      auth,
      (user) => {
        if (timer !== null && typeof window !== 'undefined') {
          window.clearTimeout(timer);
        }
        unsubscribe();
        resolve(user);
      },
      () => {
        if (timer !== null && typeof window !== 'undefined') {
          window.clearTimeout(timer);
        }
        unsubscribe();
        resolve(auth.currentUser);
      }
    );
  });
  return authReadyPromise;
}

export function subscribeToAuthState(callback: (user: User | null) => void): () => void {
  return onAuthStateChanged(auth, callback);
}

export async function signInWithGoogle(): Promise<User | null> {
  try {
    await ensureFirestoreNetworkEnabled();
    const result = await signInWithPopup(auth, googleProvider);
    clearBackendBackoff();
    return result.user;
  } catch (error: any) {
    const code = typeof error?.code === 'string' ? error.code : '';
    if (
      code === 'auth/popup-closed-by-user' ||
      code === 'auth/cancelled-popup-request'
    ) {
      return null;
    }
    throw error;
  }
}

export async function signOutFromCloud(): Promise<void> {
  await signOut(auth);
}

export function isCloudSyncAvailable(options?: { force?: boolean; skipAuthCheck?: boolean }): boolean {
  if (isOfflineModeActive()) {
    return false;
  }
  if (typeof navigator !== 'undefined' && navigator.onLine === false) {
    return false;
  }
  if (!options?.skipAuthCheck && !isUserAuthenticatedForCloud()) {
    return false;
  }
  if (!options?.force) {
    if (Date.now() < offlineBackoffUntil) {
      return false;
    }
    if (typeof document !== 'undefined' && document.visibilityState === 'hidden') {
      return false;
    }
  }
  return true;
}

async function ensureFirestoreNetworkEnabled(): Promise<void> {
  if (typeof navigator !== 'undefined' && navigator.onLine === false) {
    return;
  }
  if (networkDisabledByOffline) {
    try {
      await enableNetwork(db);
      networkDisabledByOffline = false;
    } catch {
      // Ignore network toggle errors
    }
  }
}

// Validate connection to Firestore (only when browser reports online)
export async function validateFirestoreConnection(): Promise<boolean> {
  if (typeof navigator !== 'undefined' && navigator.onLine === false) {
    if (!networkDisabledByOffline) {
      networkDisabledByOffline = true;
      void disableNetwork(db).catch(() => {});
    }
    return false;
  }
  if (connectionValidationPromise) {
    return connectionValidationPromise;
  }

  connectionValidationPromise = (async () => {
    try {
      await ensureFirestoreNetworkEnabled();
      await getDocFromServer(doc(db, 'test', 'connection'));
      connectionValidated = true;
      clearBackendBackoff();
      return true;
    } catch (error) {
      if (isOfflineOrNetworkError(error)) {
        markBackendUnavailable();
        console.warn('Firestore offline notice: Operating with local offline cache until backend is reachable.');
        return false;
      }
      // Permission error on test/connection still confirms backend reachability
      const msg = error instanceof Error ? error.message.toLowerCase() : '';
      const code =
        typeof error === 'object' && error !== null && 'code' in error
          ? String((error as any).code).toLowerCase()
          : '';
      if (code === 'permission-denied' || msg.includes('permission') || msg.includes('missing or insufficient')) {
        connectionValidated = true;
        clearBackendBackoff();
        return true;
      }
      return false;
    } finally {
      connectionValidationPromise = null;
    }
  })();

  return connectionValidationPromise;
}

if (typeof window !== 'undefined') {
  if (typeof navigator !== 'undefined' && navigator.onLine === false) {
    networkDisabledByOffline = true;
    void disableNetwork(db).catch(() => {});
  } else {
    window.setTimeout(() => {
      if (typeof navigator === 'undefined' || navigator.onLine !== false) {
        void validateFirestoreConnection();
      }
    }, 1200);
  }

  window.addEventListener('offline', () => {
    markBackendUnavailable();
    if (!networkDisabledByOffline) {
      networkDisabledByOffline = true;
      void disableNetwork(db).catch(() => {});
    }
  });

  window.addEventListener('online', () => {
    clearBackendBackoff();
    void ensureFirestoreNetworkEnabled().then(() => {
      if (!connectionValidated) {
        void validateFirestoreConnection();
      }
    });
  });
}

export interface CloudStoredDoc {
  id: string;
  ownerId?: string;
  title: string;
  mode: 'word' | 'excel';
  format?: string;
  userEmail: string;
  createdAt?: string;
  updatedAt: string;
  contentHtml?: string;
  wordState?: any;
  excelState?: any;
  fileSizeFormatted?: string;
}

export function normalizeFirestoreTimestamp(value: unknown): string {
  if (!value) return new Date().toISOString();
  if (typeof value === 'string') return value;
  if (value instanceof Timestamp) {
    return value.toDate().toISOString();
  }
  if (typeof value === 'object' && value !== null) {
    if ('toDate' in value && typeof (value as any).toDate === 'function') {
      try {
        return (value as any).toDate().toISOString();
      } catch {
        return new Date().toISOString();
      }
    }
    if ('seconds' in value && typeof (value as any).seconds === 'number') {
      return new Date((value as any).seconds * 1000).toISOString();
    }
  }
  return new Date().toISOString();
}

/**
 * Recursively strips `undefined`, functions, symbols, and non-finite numbers
 * so Firestore setDoc/updateDoc never fails with "Unsupported field value: undefined".
 */
export function sanitizeForFirestore<T>(value: T, seen: WeakSet<object> = new WeakSet()): any {
  if (value === undefined) return null;
  if (value === null) return null;

  const t = typeof value;
  if (t === 'string' || t === 'boolean') return value;
  if (t === 'number') return Number.isFinite(value as number) ? value : null;
  if (t === 'bigint') return String(value);
  if (t === 'function' || t === 'symbol') return null;

  if (value instanceof Date) {
    return Number.isNaN(value.getTime()) ? new Date().toISOString() : value.toISOString();
  }

  if (value instanceof Set) {
    if (seen.has(value)) return [];
    seen.add(value);
    try {
      return Array.from(value, (item) => (item === undefined ? null : sanitizeForFirestore(item, seen)));
    } finally {
      seen.delete(value);
    }
  }

  if (value instanceof Map) {
    if (seen.has(value)) return {};
    seen.add(value);
    try {
      const mapped: Record<string, any> = {};
      value.forEach((val, key) => {
        if (val !== undefined && typeof val !== 'function' && typeof val !== 'symbol') {
          mapped[String(key)] = sanitizeForFirestore(val, seen);
        }
      });
      return mapped;
    } finally {
      seen.delete(value);
    }
  }

  if (typeof value === 'object') {
    const obj = value as unknown as object;
    if (seen.has(obj)) return null;
    seen.add(obj);

    try {
      if (Array.isArray(obj)) {
        return Array.from(obj, (item) => (item === undefined ? null : sanitizeForFirestore(item, seen)));
      }

      const cleaned: Record<string, any> = {};
      for (const [key, val] of Object.entries(obj)) {
        if (val === undefined || typeof val === 'function' || typeof val === 'symbol') {
          continue;
        }
        const sanitizedVal = sanitizeForFirestore(val, seen);
        if (sanitizedVal !== undefined) {
          cleaned[key] = sanitizedVal;
        }
      }
      return cleaned;
    } finally {
      seen.delete(obj);
    }
  }

  return null;
}

function simpleDocIdHash(input: string): string {
  let hash = 2166136261;
  for (let i = 0; i < input.length; i++) {
    hash ^= input.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return (hash >>> 0).toString(36);
}

/**
 * Ensures a Firestore document ID obeys hardened security rule constraints:
 * - Strictly matches ^[a-zA-Z0-9_\-]+$ (ASCII-only, no Arabic/spaces/slashes)
 * - Deterministic hashing for non-ASCII titles (e.g. "word_فضيلة" -> "word_<hash>")
 * - Never matches reserved pattern '^__.*__$'
 * - Bounded well under 128 chars
 */
export function sanitizeFirestoreDocId(rawDocId: string, fallbackTitle?: string): string {
  const source = String(rawDocId || fallbackTitle || 'default_document').trim();
  const hasNonAscii = /[^a-zA-Z0-9_\-]/.test(source);
  const asciiPart = source
    .replace(/[^a-zA-Z0-9_\-]+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');

  const hash = simpleDocIdHash(source || String(fallbackTitle || 'default_document'));
  let cleaned: string;

  if (!asciiPart) {
    cleaned = `doc_${hash}`;
  } else if (hasNonAscii) {
    cleaned = `${asciiPart.slice(0, 72)}_${hash}`;
  } else {
    cleaned = asciiPart;
  }

  if (/^__.*__$/.test(cleaned) || cleaned.startsWith('__')) {
    cleaned = `doc_${cleaned.replace(/^_+/, '')}`;
  }

  if (!cleaned || !/^[a-zA-Z0-9_\-]+$/.test(cleaned)) {
    cleaned = `doc_${hash}`;
  }

  if (cleaned.length > 96) {
    cleaned = `${cleaned.slice(0, 80)}_${hash}`;
  }

  return cleaned;
}

function buildOwnerScopedFirestoreDocId(rawDocId: string, fallbackTitle: string | undefined, uid: string): string {
  const cleanUid = uid.replace(/[^a-zA-Z0-9_\-]+/g, '').slice(0, 16) || simpleDocIdHash(uid);
  const prefix = `u_${cleanUid}_`;
  const cleanId = sanitizeFirestoreDocId(rawDocId, fallbackTitle);

  if (cleanId.startsWith(prefix)) {
    return cleanId.slice(0, 128);
  }

  const maxTailLen = 128 - prefix.length;
  const tail =
    cleanId.length <= maxTailLen
      ? cleanId
      : `${cleanId.slice(0, Math.max(8, maxTailLen - 10))}_${simpleDocIdHash(cleanId)}`;
  return `${prefix}${tail}`;
}

const MAX_FIRESTORE_DOC_BYTES = 680_000;
const MAX_CONTENT_HTML_CHARS = 650_000;

function utf8ByteLength(text: string): number {
  try {
    return typeof TextEncoder !== 'undefined' ? new TextEncoder().encode(text).length : text.length * 3;
  } catch {
    return text.length * 3;
  }
}

function estimateFirestoreDocBytes(docPath: string, value: unknown): number {
  try {
    const json = JSON.stringify(value);
    return utf8ByteLength(docPath) + Math.ceil(utf8ByteLength(json) * 1.15) + 4096;
  } catch {
    return Number.MAX_SAFE_INTEGER;
  }
}

function stripLargeDataUrisFromHtml(html: string, minLength = 4096): string {
  if (!html) return html;
  return html.replace(/data:image\/[^"'\s)]+/g, (match) =>
    match.length > minLength ? '' : match
  );
}

function compactExcelStateForCloud(excelState: any): any {
  if (!excelState || typeof excelState !== 'object') return null;
  if (!Array.isArray(excelState.sheets)) return excelState;
  return {
    ...excelState,
    sheets: excelState.sheets.slice(0, 50).map((sheet: any) => {
      if (!sheet || typeof sheet !== 'object') return sheet;
      const cleanedSheet: any = { ...sheet };
      if (Array.isArray(cleanedSheet.images)) {
        cleanedSheet.images = cleanedSheet.images.map((img: any) =>
          img && typeof img === 'object' && typeof img.src === 'string' && img.src.length > 4096
            ? { ...img, src: '', cloudOmitted: true }
            : img
        );
      }
      return cleanedSheet;
    }),
  };
}

function resolveDocumentFormat(title: string, mode: 'word' | 'excel'): string {
  const match = String(title || '').trim().match(/\.([a-zA-Z0-9]{1,12})$/);
  if (match && match[1]) {
    return match[1].toLowerCase().slice(0, 16);
  }
  return mode === 'excel' ? 'xlsx' : 'docx';
}

export async function saveDocumentToFirestore(
  docId: string,
  title: string,
  contentHtml: string,
  extraState?: { mode?: 'word' | 'excel'; wordState?: any; excelState?: any; userEmail?: string; isBackground?: boolean }
): Promise<boolean> {
  const isBackground = Boolean(extraState?.isBackground);
  const user = auth.currentUser;
  if (!user || user.isAnonymous || !user.emailVerified) {
    return false;
  }
  if (!isCloudSyncAvailable({ force: !isBackground })) {
    return false;
  }

  const scopedDocId = buildOwnerScopedFirestoreDocId(docId || 'default_document', title, user.uid);
  const docPath = `documents/${scopedDocId}`;
  try {
    await ensureFirestoreNetworkEnabled();
    const docRef = doc(db, 'documents', scopedDocId);
    const email = (user.email || '').slice(0, 320);
    const mode: 'word' | 'excel' = extraState?.mode === 'excel' ? 'excel' : 'word';
    const safeTitle = (String(title || '').trim() || 'مستند').slice(0, 300);
    const safeFormat = resolveDocumentFormat(safeTitle, mode);

    let compactWordState = extraState?.wordState ?? null;
    if (compactWordState && typeof compactWordState === 'object') {
      const { contentHtml: _dupHtml, ...restWordState } = compactWordState;
      compactWordState = restWordState;
    } else {
      compactWordState = null;
    }

    let safeHtml = typeof contentHtml === 'string' ? contentHtml : '';
    let safeExcelState = extraState?.excelState ? compactExcelStateForCloud(extraState.excelState) : null;

    let cleanBase = sanitizeForFirestore({
      id: scopedDocId,
      ownerId: user.uid,
      userEmail: email,
      title: safeTitle,
      mode,
      format: safeFormat,
      contentHtml: safeHtml,
      wordState: compactWordState,
      excelState: safeExcelState,
    });

    if (
      cleanBase.contentHtml.length > MAX_CONTENT_HTML_CHARS ||
      estimateFirestoreDocBytes(docPath, cleanBase) > MAX_FIRESTORE_DOC_BYTES
    ) {
      safeHtml = stripLargeDataUrisFromHtml(safeHtml, 2048);
      if (
        compactWordState &&
        typeof compactWordState === 'object' &&
        typeof compactWordState.headerLogo === 'string' &&
        compactWordState.headerLogo.length > 2048
      ) {
        compactWordState = { ...compactWordState, headerLogo: '' };
      }
      cleanBase = sanitizeForFirestore({
        id: scopedDocId,
        ownerId: user.uid,
        userEmail: email,
        title: safeTitle,
        mode,
        format: safeFormat,
        contentHtml: safeHtml,
        wordState: compactWordState,
        excelState: safeExcelState,
      });
    }

    if (
      cleanBase.contentHtml.length > MAX_CONTENT_HTML_CHARS ||
      estimateFirestoreDocBytes(docPath, cleanBase) > MAX_FIRESTORE_DOC_BYTES
    ) {
      console.warn(`Firestore skipped oversized document (${docPath}); kept safely in local storage.`);
      return false;
    }

    let docExists = false;
    try {
      const existingSnap = await getDoc(docRef);
      docExists = existingSnap.exists();
    } catch {
      docExists = false;
    }

    if (docExists) {
      await updateDoc(docRef, {
        title: cleanBase.title,
        mode: cleanBase.mode,
        format: cleanBase.format,
        contentHtml: cleanBase.contentHtml,
        wordState: cleanBase.wordState ?? null,
        excelState: cleanBase.excelState ?? null,
        updatedAt: serverTimestamp(),
      });
    } else {
      await setDoc(docRef, {
        ...cleanBase,
        wordState: cleanBase.wordState ?? null,
        excelState: cleanBase.excelState ?? null,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }

    clearBackendBackoff();
    connectionValidated = true;
    return true;
  } catch (error) {
    if (isOfflineOrNetworkError(error)) {
      markBackendUnavailable();
    }
    handleFirestoreError(error, OperationType.WRITE, docPath);
    return false;
  }
}

function hydrateCloudDoc(docId: string, data: Record<string, any>): CloudStoredDoc {
  const resolvedMode: 'word' | 'excel' = data.mode === 'excel' ? 'excel' : 'word';
  return {
    id: docId,
    ownerId: typeof data.ownerId === 'string' ? data.ownerId : undefined,
    title: typeof data.title === 'string' && data.title ? data.title : 'مستند',
    mode: resolvedMode,
    format: typeof data.format === 'string' ? data.format : resolvedMode === 'excel' ? 'xlsx' : 'docx',
    userEmail: typeof data.userEmail === 'string' ? data.userEmail : '',
    createdAt: normalizeFirestoreTimestamp(data.createdAt),
    updatedAt: normalizeFirestoreTimestamp(data.updatedAt),
    contentHtml: typeof data.contentHtml === 'string' ? data.contentHtml : '',
    wordState: data.wordState ?? undefined,
    excelState: data.excelState ?? undefined,
  };
}

export async function loadDocumentFromFirestore(docId: string): Promise<CloudStoredDoc | null> {
  const raw = (docId || '').trim();
  const user = auth.currentUser;
  if (!raw || !user || user.isAnonymous || !user.emailVerified) {
    return null;
  }
  if (!isCloudSyncAvailable({ force: true })) {
    return null;
  }
  const scopedDocId = buildOwnerScopedFirestoreDocId(raw, raw, user.uid);
  const docPath = `documents/${scopedDocId}`;
  try {
    await ensureFirestoreNetworkEnabled();
    const docRef = doc(db, 'documents', scopedDocId);
    const snap = await getDoc(docRef);
    clearBackendBackoff();
    if (snap.exists()) {
      return hydrateCloudDoc(snap.id, snap.data());
    }
    return null;
  } catch (error) {
    if (isOfflineOrNetworkError(error)) {
      markBackendUnavailable();
    }
    handleFirestoreError(error, OperationType.GET, docPath);
    return null;
  }
}

export async function fetchAllCloudDocuments(): Promise<CloudStoredDoc[]> {
  const user = auth.currentUser;
  if (!user || user.isAnonymous || !user.emailVerified) {
    return [];
  }
  if (!isCloudSyncAvailable({ force: true })) {
    return [];
  }
  try {
    await ensureFirestoreNetworkEnabled();
    const colRef = collection(db, 'documents');
    const q = query(colRef, where('ownerId', '==', user.uid), limit(100));
    const snap = await getDocs(q);
    clearBackendBackoff();
    const docs: CloudStoredDoc[] = [];
    snap.forEach((d) => {
      docs.push(hydrateCloudDoc(d.id, d.data()));
    });
    return docs.sort((a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime());
  } catch (error) {
    if (isOfflineOrNetworkError(error)) {
      markBackendUnavailable();
    }
    handleFirestoreError(error, OperationType.LIST, 'documents');
    return [];
  }
}

export async function deleteCloudDocumentFromFirestore(docId: string): Promise<boolean> {
  const raw = (docId || '').trim();
  const user = auth.currentUser;
  if (!raw || !user || user.isAnonymous || !user.emailVerified) {
    return false;
  }
  if (!isCloudSyncAvailable({ force: true })) {
    return false;
  }
  const scopedDocId = buildOwnerScopedFirestoreDocId(raw, raw, user.uid);
  const docPath = `documents/${scopedDocId}`;
  try {
    await ensureFirestoreNetworkEnabled();
    const docRef = doc(db, 'documents', scopedDocId);
    await deleteDoc(docRef);
    clearBackendBackoff();
    return true;
  } catch (error) {
    if (isOfflineOrNetworkError(error)) {
      markBackendUnavailable();
    }
    handleFirestoreError(error, OperationType.DELETE, docPath);
    return false;
  }
}

export async function renameCloudDocumentInFirestore(docId: string, newTitle: string): Promise<boolean> {
  const raw = (docId || '').trim();
  const user = auth.currentUser;
  if (!raw || !user || user.isAnonymous || !user.emailVerified) {
    return false;
  }
  if (!isCloudSyncAvailable({ force: true })) {
    return false;
  }
  const scopedDocId = buildOwnerScopedFirestoreDocId(raw, newTitle || raw, user.uid);
  const docPath = `documents/${scopedDocId}`;
  const safeTitle = (String(newTitle || '').trim() || 'مستند').slice(0, 300);
  try {
    await ensureFirestoreNetworkEnabled();
    const docRef = doc(db, 'documents', scopedDocId);
    await updateDoc(docRef, {
      title: safeTitle,
      updatedAt: serverTimestamp(),
    });
    clearBackendBackoff();
    return true;
  } catch (error) {
    if (isOfflineOrNetworkError(error)) {
      markBackendUnavailable();
    }
    handleFirestoreError(error, OperationType.UPDATE, docPath);
    return false;
  }
}
