export type TocStylePreset = 'classic' | 'modern' | 'minimal' | 'dotted';

export interface TocEntry {
  level: number;
  text: string;
  page: number;
  anchor: string;
}

export const generateTableOfContents = (html: string, preset: TocStylePreset = 'dotted'): string => {
  // Logic to parse HTML for H1, H2, H3 and generate a TOC
  const temp = document.createElement('div');
  temp.innerHTML = html;
  const headings = temp.querySelectorAll('h1, h2, h3');
  
  if (headings.length === 0) return '';

  let tocHtml = `<div class="toc-container toc-preset-${preset}" style="margin: 20px 0; padding: 20px; border: 1px solid #e2e8f0; border-radius: 8px; background: #f8fafc;" dir="rtl">
    <h2 style="margin-top: 0; color: #1e3a8a; border-bottom: 2px solid #3b82f6; padding-bottom: 8px; margin-bottom: 16px;">فهرست المحتويات</h2>
    <ul style="list-style: none; padding: 0; margin: 0;">`;

  headings.forEach((h, idx) => {
    const level = parseInt(h.tagName.substring(1));
    const text = h.textContent || '';
    const id = h.id || `heading-${idx}`;
    h.id = id;

    const indent = (level - 1) * 20;
    const fontSize = level === 1 ? '14px' : level === 2 ? '13px' : '12px';
    const fontWeight = level === 1 ? 'bold' : 'normal';

    tocHtml += `<li style="margin-bottom: 8px; padding-right: ${indent}px; display: flex; align-items: baseline; gap: 4px;">
      <span style="font-size: ${fontSize}; font-weight: ${fontWeight}; color: #334155;">${text}</span>
      <div style="flex: 1; border-bottom: 1px dotted #cbd5e1; margin: 0 4px; position: relative; top: -4px;"></div>
      <span style="font-size: 11px; color: #64748b; font-family: monospace;">..</span>
    </li>`;
  });

  tocHtml += `</ul></div>`;
  return tocHtml;
};
