export type AiAssetCategory =
  | 'all'
  | 'symbols'
  | 'shapes'
  | 'images'
  | 'backgrounds'
  | 'themes';

export interface AiGeneratedAsset {
  id: string;
  category: 'symbols' | 'shapes' | 'images' | 'backgrounds' | 'themes';
  label: string;
  description: string;
  htmlContent?: string;
  svgMarkup?: string;
  pageBgColor?: string;
  themeColor?: string;
  fontFamily?: string;
  borderStyle?: string;
  watermarkText?: string;
  badgeColor: string;
  cellValue?: string;
  cellBg?: string;
  cellColor?: string;
}

export function sanitizeAiHtml(raw: string): string {
  return raw
    .replace(/<script[\s\S]*?>[\s\S]*?<\/script>/gi, '')
    .replace(/<iframe[\s\S]*?>[\s\S]*?<\/iframe>/gi, '')
    .replace(/\son[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/javascript:/gi, '');
}

export function svgMarkupToDataUri(svgMarkup: string): string {
  const clean = sanitizeAiHtml(svgMarkup).trim();
  const withXmlns = clean.includes('xmlns=')
    ? clean
    : clean.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(withXmlns)}`;
}

export async function fetchAiGeneratedAssets(params: {
  category?: AiAssetCategory;
  contextText?: string;
  prompt?: string;
  mode?: 'word' | 'excel';
}): Promise<AiGeneratedAsset[]> {
  const response = await fetch('/api/ai-assets', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(params),
  });

  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    throw new Error(data?.error || 'تعذر توليد المزايا بالذكاء الاصطناعي من الخادم.');
  }

  return Array.isArray(data?.assets) ? (data.assets as AiGeneratedAsset[]) : [];
}
