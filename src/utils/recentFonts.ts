export interface RecentFontEntry {
  key: string;
  name: string;
  shortName: string;
  value: string;
  sample?: string;
  weight?: string;
  tag?: string;
  isHandwriting?: boolean;
  usedAt: number;
}

export const RECENT_FONTS_STORAGE_KEY = 'office_word_recent_fonts_v1';
export const RECENT_FONTS_UPDATED_EVENT = 'word-recent-fonts-updated';
const MAX_RECENT_FONTS = 15;

export const normalizeFontPrimaryName = (familyValue?: string | null): string => {
  if (!familyValue) return '';
  return familyValue
    .split(',')[0]
    .replace(/['"]/g, '')
    .trim()
    .toLowerCase();
};

export const normalizeRecentFontWeight = (weight?: string | number | null): string => {
  if (weight === undefined || weight === null || weight === '') return '400';
  const raw = String(weight).trim().toLowerCase();
  if (raw === 'normal' || raw === 'regular') return '400';
  if (raw === 'bold') return '700';
  const parsed = parseInt(raw, 10);
  if (!Number.isNaN(parsed) && parsed > 0) return String(parsed);
  return '400';
};

export const buildRecentFontKey = (familyValue: string, weight?: string | number | null): string => {
  const primary = normalizeFontPrimaryName(familyValue);
  const normWeight = normalizeRecentFontWeight(weight);
  return `${primary}::${normWeight}`;
};

export const loadRecentFonts = (): RecentFontEntry[] => {
  if (typeof window === 'undefined') return [];
  try {
    const raw = localStorage.getItem(RECENT_FONTS_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    const seen = new Set<string>();
    const valid: RecentFontEntry[] = [];
    for (const item of parsed) {
      if (!item || typeof item.value !== 'string' || !item.value.trim()) continue;
      const key = buildRecentFontKey(item.value, item.weight);
      if (!key || seen.has(key)) continue;
      seen.add(key);
      valid.push({
        key,
        name: typeof item.name === 'string' && item.name.trim() ? item.name : item.shortName || item.value,
        shortName: typeof item.shortName === 'string' && item.shortName.trim() ? item.shortName : item.value.split(',')[0].replace(/['"]/g, '').trim(),
        value: item.value,
        sample: typeof item.sample === 'string' ? item.sample : 'أبجد هوز',
        weight: normalizeRecentFontWeight(item.weight),
        tag: typeof item.tag === 'string' ? item.tag : undefined,
        isHandwriting: Boolean(item.isHandwriting),
        usedAt: typeof item.usedAt === 'number' ? item.usedAt : Date.now(),
      });
    }
    return valid.slice(0, MAX_RECENT_FONTS);
  } catch {
    return [];
  }
};

export const recordRecentFontUsage = (input: {
  value: string;
  weight?: string | number | null;
  name?: string;
  shortName?: string;
  sample?: string;
  tag?: string;
  isHandwriting?: boolean;
}): RecentFontEntry[] => {
  const cleanVal = (input.value || '').trim();
  if (!cleanVal) return loadRecentFonts();

  const normWeight = normalizeRecentFontWeight(input.weight);
  const key = buildRecentFontKey(cleanVal, normWeight);
  const existing = loadRecentFonts();
  const prevMatch = existing.find((entry) => entry.key === key);
  const fallbackPrimary = cleanVal.split(',')[0].replace(/['"]/g, '').trim();

  const promoted: RecentFontEntry = {
    key,
    name: input.name || prevMatch?.name || fallbackPrimary,
    shortName: input.shortName || prevMatch?.shortName || fallbackPrimary,
    value: cleanVal,
    sample: input.sample || prevMatch?.sample || 'أبجد هوز',
    weight: normWeight,
    tag: input.tag ?? prevMatch?.tag,
    isHandwriting: input.isHandwriting ?? prevMatch?.isHandwriting,
    usedAt: Date.now(),
  };

  const next = [promoted, ...existing.filter((entry) => entry.key !== key)].slice(0, MAX_RECENT_FONTS);

  if (typeof window !== 'undefined') {
    try {
      localStorage.setItem(RECENT_FONTS_STORAGE_KEY, JSON.stringify(next));
    } catch {
      // ignore storage quota/private-mode errors
    }
    try {
      window.dispatchEvent(new CustomEvent(RECENT_FONTS_UPDATED_EVENT, { detail: next }));
    } catch {}
  }

  return next;
};
