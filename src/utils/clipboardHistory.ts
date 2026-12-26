/**
 * Persistent Clipboard History Manager for ArabVirtualKeyboard
 * Captures copied & cut text across Word, Excel, and system clipboard events.
 */

export interface ClipboardHistoryItem {
  id: string;
  text: string;
  createdAt: number;
  pinned: boolean;
  source?: 'word' | 'excel' | 'system';
}

export const CLIPBOARD_HISTORY_STORAGE_KEY = 'arab_office_clipboard_history_v1';
export const CLIPBOARD_HISTORY_EVENT = 'arab-office-clipboard-updated';
const MAX_CLIPBOARD_ITEMS = 30;
const MAX_ITEM_LENGTH = 8000;

function sortClipboardItems(items: ClipboardHistoryItem[]): ClipboardHistoryItem[] {
  return [...items].sort((a, b) => {
    if (a.pinned !== b.pinned) return a.pinned ? -1 : 1;
    return b.createdAt - a.createdAt;
  });
}

function saveClipboardItems(items: ClipboardHistoryItem[]): ClipboardHistoryItem[] {
  const sorted = sortClipboardItems(items);
  const pinned = sorted.filter((i) => i.pinned).slice(0, 15);
  const unpinned = sorted.filter((i) => !i.pinned).slice(0, Math.max(0, MAX_CLIPBOARD_ITEMS - pinned.length));
  const finalItems = sortClipboardItems([...pinned, ...unpinned]);

  if (typeof window !== 'undefined' && window.localStorage) {
    try {
      window.localStorage.setItem(CLIPBOARD_HISTORY_STORAGE_KEY, JSON.stringify(finalItems));
      window.dispatchEvent(new CustomEvent(CLIPBOARD_HISTORY_EVENT, { detail: finalItems }));
    } catch {
      // ignore storage quota errors
    }
  }
  return finalItems;
}

function normalizeClipboardText(raw: string): string {
  return raw.replace(/\r\n?/g, '\n').replace(/[\u200B\uFEFF]/g, '').slice(0, MAX_ITEM_LENGTH);
}

export function getClipboardHistory(): ClipboardHistoryItem[] {
  if (typeof window === 'undefined' || !window.localStorage) return [];
  let items: ClipboardHistoryItem[] = [];
  try {
    const raw = window.localStorage.getItem(CLIPBOARD_HISTORY_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) {
        items = parsed.filter(
          (item) =>
            item &&
            typeof item.id === 'string' &&
            typeof item.text === 'string' &&
            item.text.trim().length > 0
        );
      }
    }
  } catch {
    items = [];
  }

  // Ensure recent internal clipboard entries are included if not already tracked
  try {
    const existingTexts = new Set(items.map((i) => normalizeClipboardText(i.text)));
    const seedCandidates: Array<{ key: string; source: 'word' | 'excel' }> = [
      { key: 'word_internal_clipboard', source: 'word' },
      { key: 'excel_internal_clipboard', source: 'excel' },
    ];
    let seeded = false;
    for (const candidate of seedCandidates) {
      const val = window.localStorage.getItem(candidate.key);
      const clipped = val ? normalizeClipboardText(val) : '';
      if (clipped && clipped.trim().length > 0 && !existingTexts.has(clipped)) {
        existingTexts.add(clipped);
        items.push({
          id: `clip_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
          text: clipped,
          createdAt: Date.now(),
          pinned: false,
          source: candidate.source,
        });
        seeded = true;
      }
    }
    if (seeded) {
      return saveClipboardItems(items);
    }
  } catch {
    // ignore
  }

  return sortClipboardItems(items);
}

export function addClipboardHistoryItem(
  rawText: string,
  source: 'word' | 'excel' | 'system' = 'word'
): ClipboardHistoryItem[] {
  if (!rawText || !rawText.trim()) return getClipboardHistory();
  const normalizedText = normalizeClipboardText(rawText);
  if (!normalizedText.trim()) return getClipboardHistory();

  const current = getClipboardHistory();
  const existingIdx = current.findIndex((item) => normalizeClipboardText(item.text) === normalizedText);
  const now = Date.now();

  if (existingIdx !== -1) {
    const existing = current[existingIdx];
    // Avoid redundant storage writes & event dispatches when copy/execCommand double-fires
    if (
      existingIdx === 0 &&
      now - existing.createdAt < 1000 &&
      existing.text === normalizedText
    ) {
      return current;
    }
    const updated: ClipboardHistoryItem = {
      ...existing,
      text: normalizedText,
      createdAt: now,
      source: source || existing.source,
    };
    const rest = current.filter((_, idx) => idx !== existingIdx);
    return saveClipboardItems([updated, ...rest]);
  }

  const nextItem: ClipboardHistoryItem = {
    id: `clip_${now}_${Math.random().toString(36).slice(2, 7)}`,
    text: normalizedText,
    createdAt: now,
    pinned: false,
    source,
  };

  return saveClipboardItems([nextItem, ...current]);
}

export function togglePinClipboardItem(id: string): ClipboardHistoryItem[] {
  const current = getClipboardHistory();
  const next = current.map((item) =>
    item.id === id ? { ...item, pinned: !item.pinned } : item
  );
  return saveClipboardItems(next);
}

export function removeClipboardHistoryItem(id: string): ClipboardHistoryItem[] {
  const current = getClipboardHistory();
  return saveClipboardItems(current.filter((item) => item.id !== id));
}

export function clearUnpinnedClipboardHistory(): ClipboardHistoryItem[] {
  const current = getClipboardHistory();
  return saveClipboardItems(current.filter((item) => item.pinned));
}

export function formatClipboardTimeAgo(timestamp: number): string {
  const diffSec = Math.max(0, Math.floor((Date.now() - timestamp) / 1000));
  if (diffSec < 60) return 'الآن';
  const diffMin = Math.floor(diffSec / 60);
  if (diffMin < 60) return `منذ ${diffMin} د`;
  const diffHr = Math.floor(diffMin / 60);
  if (diffHr < 24) return `منذ ${diffHr} س`;
  const diffDay = Math.floor(diffHr / 24);
  return `منذ ${diffDay} ي`;
}
