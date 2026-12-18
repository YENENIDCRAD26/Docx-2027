import localforage from 'localforage';

const FORCE_OFFLINE_STORAGE_KEY = 'app_force_offline_mode';
const OFFLINE_CHANGE_EVENT = 'app-offline-mode-changed';

/**
 * Returns true if the app is currently in offline mode,
 * either because the device is disconnected from the internet or the user explicitly enabled Offline Mode.
 */
export function isOfflineModeActive(): boolean {
  if (typeof window === 'undefined') return false;

  const isForced = localStorage.getItem(FORCE_OFFLINE_STORAGE_KEY) === 'true';
  if (isForced) return true;

  return typeof navigator !== 'undefined' && navigator.onLine === false;
}

/**
 * Returns true if the user manually activated forced Offline Mode.
 */
export function isForcedOffline(): boolean {
  if (typeof window === 'undefined') return false;
  return localStorage.getItem(FORCE_OFFLINE_STORAGE_KEY) === 'true';
}

/**
 * Enables or disables manual Offline Mode.
 */
export function setForcedOffline(enabled: boolean): void {
  if (typeof window === 'undefined') return;

  if (enabled) {
    localStorage.setItem(FORCE_OFFLINE_STORAGE_KEY, 'true');
  } else {
    localStorage.removeItem(FORCE_OFFLINE_STORAGE_KEY);
  }

  window.dispatchEvent(
    new CustomEvent(OFFLINE_CHANGE_EVENT, {
      detail: {
        isOffline: isOfflineModeActive(),
        isForced: enabled,
      },
    })
  );
}

/**
 * Toggles manual Offline Mode between on and off.
 */
export function toggleOfflineMode(): boolean {
  const next = !isForcedOffline();
  setForcedOffline(next);
  return next;
}

/**
 * Subscribes a callback to changes in offline/online status or manual mode toggles.
 */
export function subscribeOfflineMode(
  callback: (status: { isOffline: boolean; isForced: boolean; isOnline: boolean }) => void
): () => void {
  if (typeof window === 'undefined') return () => {};

  const notify = () => {
    const isOnline = typeof navigator !== 'undefined' ? navigator.onLine : true;
    callback({
      isOffline: isOfflineModeActive(),
      isForced: isForcedOffline(),
      isOnline,
    });
  };

  window.addEventListener('online', notify);
  window.addEventListener('offline', notify);
  window.addEventListener(OFFLINE_CHANGE_EVENT, notify);

  // Initial call
  notify();

  return () => {
    window.removeEventListener('online', notify);
    window.removeEventListener('offline', notify);
    window.removeEventListener(OFFLINE_CHANGE_EVENT, notify);
  };
}

/**
 * Cached offline metadata summary for the user
 */
export async function getOfflineStorageStats(): Promise<{
  documentsCount: number;
  totalSizeEstimatedKb: number;
  lastOfflineSaveTime: string | null;
}> {
  try {
    let count = 0;
    let bytes = 0;
    const seenIds = new Set<string>();

    await localforage.iterate((val: any, key) => {
      if (key.startsWith('doc_')) {
        count++;
        if (val?.docId) seenIds.add(String(val.docId));
        if (val?.title) seenIds.add(String(val.title));
        const contentStr =
          (typeof val?.content === 'string' && val.content) ||
          (typeof val?.wordState?.contentHtml === 'string' && val.wordState.contentHtml) ||
          '';
        if (contentStr) {
          bytes += contentStr.length * 2;
        } else if (val?.excelState) {
          try {
            bytes += JSON.stringify(val.excelState).length * 2;
          } catch {}
        }
      }
    });

    try {
      const rawLocal = localStorage.getItem('office_local_documents');
      if (rawLocal) {
        const list = JSON.parse(rawLocal);
        if (Array.isArray(list)) {
          for (const doc of list) {
            if (!doc) continue;
            const idKey = String(doc.id || doc.title || '');
            if (idKey && seenIds.has(idKey)) continue;
            if (doc.title && seenIds.has(String(doc.title))) continue;
            count++;
            if (idKey) seenIds.add(idKey);
            const html = doc.wordState?.contentHtml || doc.content || '';
            bytes += html ? String(html).length * 2 : 2048;
          }
        }
      }
    } catch {}

    const lastTime = localStorage.getItem('last_local_save_time');
    return {
      documentsCount: count,
      totalSizeEstimatedKb: Math.max(count > 0 ? 1 : 0, Math.round(bytes / 1024)),
      lastOfflineSaveTime: lastTime,
    };
  } catch {
    return {
      documentsCount: 0,
      totalSizeEstimatedKb: 0,
      lastOfflineSaveTime: null,
    };
  }
}
