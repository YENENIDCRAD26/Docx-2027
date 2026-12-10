import localforage from 'localforage';
import { AppMode, ExcelState, WordDocumentState } from '../types';

const SESSION_FLAG_KEY = 'office_session_lifecycle_state';
const RECOVERY_SNAPSHOT_KEY = 'office_crash_recovery_snapshot_v1';
const SAVED_FINGERPRINT_KEY = 'office_last_saved_fingerprint_v1';

const recoveryStore = localforage.createInstance({
  name: 'MazenDocsCrashRecovery',
  storeName: 'session_snapshots',
});

export interface RecoverySnapshotPayload {
  version: 1;
  mode: AppMode;
  title: string;
  wordState: WordDocumentState;
  excelState: ExcelState;
  hasUnsavedChanges: boolean;
  savedFingerprint: string;
  currentFingerprint: string;
  updatedAt: number;
  wordCount?: number;
}

/**
 * بصمة خفيفة وسريعة للمستند الحالي لمقارنة التغييرات غير المحفوظة دون إبطاء الكتابة
 */
export function computeDocumentFingerprint(
  mode: AppMode,
  wordState: WordDocumentState,
  excelState: ExcelState
): string {
  try {
    const html = wordState.contentHtml || '';
    const htmlSample =
      html.length <= 256
        ? html
        : `${html.slice(0, 96)}|${html.slice(Math.floor(html.length / 2), Math.floor(html.length / 2) + 64)}|${html.slice(-96)}`;

    const wordSig = [
      wordState.title || '',
      html.length,
      htmlSample,
      wordState.headerText || '',
      wordState.footerText || '',
      wordState.paperSize || 'A4',
      wordState.orientation || 'portrait',
      wordState.margins || 'normal',
      wordState.pageBgColor || '#ffffff',
      wordState.watermarkText || '',
    ].join('::');

    const sheetsSig = (excelState.sheets || [])
      .map((s) => `${s.id}:${s.name}:${Object.keys(s.data || {}).length}:${JSON.stringify(s.data || {}).length}`)
      .join('|');

    const excelSig = `${excelState.title || ''}::${excelState.activeSheetId || ''}::${sheetsSig}`;
    return `${mode}##${wordSig}##${excelSig}`;
  } catch {
    return `${mode}_${wordState.title}_${(wordState.contentHtml || '').length}`;
  }
}

export function markSessionActive(): void {
  try {
    localStorage.setItem(SESSION_FLAG_KEY, 'active');
  } catch {
    // ignore
  }
}

export function markCleanExit(savedFingerprint?: string): void {
  try {
    localStorage.setItem(SESSION_FLAG_KEY, 'clean_exit');
    if (savedFingerprint) {
      localStorage.setItem(SAVED_FINGERPRINT_KEY, savedFingerprint);
    }
    const raw = localStorage.getItem(RECOVERY_SNAPSHOT_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as RecoverySnapshotPayload;
      parsed.hasUnsavedChanges = false;
      if (savedFingerprint) {
        parsed.savedFingerprint = savedFingerprint;
      }
      localStorage.setItem(RECOVERY_SNAPSHOT_KEY, JSON.stringify(parsed));
    }
  } catch {
    // ignore
  }
}

export function persistSavedFingerprint(fingerprint: string): void {
  try {
    localStorage.setItem(SAVED_FINGERPRINT_KEY, fingerprint);
  } catch {
    // ignore
  }
}

export function getSavedFingerprint(): string | null {
  try {
    return localStorage.getItem(SAVED_FINGERPRINT_KEY);
  } catch {
    return null;
  }
}

export async function writeRecoverySnapshot(payload: RecoverySnapshotPayload): Promise<void> {
  try {
    const json = JSON.stringify(payload);
    // Keep localStorage copy only if reasonably compact to respect 5MB quota
    if (json.length < 2_500_000) {
      localStorage.setItem(RECOVERY_SNAPSHOT_KEY, json);
    }
  } catch {
    // Fallback strictly to IndexedDB when document contains large media
  }

  try {
    await recoveryStore.setItem(RECOVERY_SNAPSHOT_KEY, payload);
  } catch {
    // ignore
  }
}

export async function checkUncleanShutdownRecovery(): Promise<RecoverySnapshotPayload | null> {
  try {
    const prevFlag = localStorage.getItem(SESSION_FLAG_KEY);
    if (prevFlag !== 'active') {
      return null;
    }

    let snapshot: RecoverySnapshotPayload | null = null;
    try {
      const idbVal = await recoveryStore.getItem<RecoverySnapshotPayload>(RECOVERY_SNAPSHOT_KEY);
      if (idbVal && idbVal.version === 1) {
        snapshot = idbVal;
      }
    } catch {
      // Fallback to localStorage
    }

    if (!snapshot) {
      const raw = localStorage.getItem(RECOVERY_SNAPSHOT_KEY);
      if (raw) {
        snapshot = JSON.parse(raw) as RecoverySnapshotPayload;
      }
    }

    if (!snapshot || !snapshot.wordState || !snapshot.excelState) {
      return null;
    }

    // Only prompt if there were actual unsaved edits when the app terminated unexpectedly
    if (!snapshot.hasUnsavedChanges && snapshot.savedFingerprint === snapshot.currentFingerprint) {
      return null;
    }

    return snapshot;
  } catch {
    return null;
  }
}

export async function clearRecoverySnapshot(): Promise<void> {
  try {
    localStorage.removeItem(RECOVERY_SNAPSHOT_KEY);
  } catch {
    // ignore
  }
  try {
    await recoveryStore.removeItem(RECOVERY_SNAPSHOT_KEY);
  } catch {
    // ignore
  }
}
