export function stripMarkdownCodeFences(raw: string): string {
  return (raw || '')
    .trim()
    .replace(/^```(?:html|xml|xhtml)?\s*\n?/i, '')
    .replace(/\n?```\s*$/i, '')
    .trim();
}

export function looksLikeHtmlContent(text: string): boolean {
  return /<\s*(?:p|h[1-6]|ol|ul|li|table|thead|tbody|tr|th|td|div|blockquote|strong|br)\b[^>]*>/i.test(
    text || ''
  );
}

export function sanitizeAiPrintHtml(rawHtml: string): string {
  let html = stripMarkdownCodeFences(rawHtml);
  if (!html) return '';

  // Unwrap full html/body shells if model returned them despite instructions
  html = html
    .replace(/<!DOCTYPE[^>]*>/gi, '')
    .replace(/<\/?(?:html|head|body)[^>]*>/gi, '')
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, '')
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, '')
    .replace(/<(?:iframe|object|embed|form|input|textarea|button|meta|link)\b[^>]*>[\s\S]*?<\/(?:iframe|object|embed|form|textarea|button)>/gi, '')
    .replace(/<(?:iframe|object|embed|form|input|meta|link)\b[^>]*\/?>/gi, '');

  // Strip inline event handlers & javascript: URLs
  html = html
    .replace(/\s+on[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/(href|src)\s*=\s*(?:"javascript:[^"]*"|'javascript:[^']*')/gi, '$1="#"');

  if (!looksLikeHtmlContent(html)) {
    return plainTextToPrintHtml(html);
  }

  // Ensure RTL & print-ready formatting defaults on key structural elements if missing
  html = html
    .replace(/<p(?![^>]*\bdir=)([^>]*)>/gi, '<p dir="rtl"$1>')
    .replace(/<p\b(?![^>]*\bstyle=)([^>]*)>/gi, '<p style="direction: rtl; text-align: justify; text-align-last: right; unicode-bidi: isolate; line-height: 1.6; margin-top: 0pt; margin-bottom: 6pt;"$1>')
    .replace(/<h1(?![^>]*\bdir=)([^>]*)>/gi, '<h1 dir="rtl"$1>')
    .replace(/<h1\b(?![^>]*\bstyle=)([^>]*)>/gi, '<h1 style="direction: rtl; text-align: right; font-weight: 700; font-size: 16pt; color: #0f172a; margin: 12pt 0 6pt;"$1>')
    .replace(/<h2(?![^>]*\bdir=)([^>]*)>/gi, '<h2 dir="rtl"$1>')
    .replace(/<h2\b(?![^>]*\bstyle=)([^>]*)>/gi, '<h2 style="direction: rtl; text-align: right; font-weight: 700; font-size: 14pt; color: #1e3a8a; margin: 10pt 0 5pt;"$1>')
    .replace(/<h3(?![^>]*\bdir=)([^>]*)>/gi, '<h3 dir="rtl"$1>')
    .replace(/<h3\b(?![^>]*\bstyle=)([^>]*)>/gi, '<h3 style="direction: rtl; text-align: right; font-weight: 700; font-size: 12.5pt; color: #1e293b; margin: 8pt 0 4pt;"$1>')
    .replace(/<ol(?![^>]*\bdir=)([^>]*)>/gi, '<ol dir="rtl"$1>')
    .replace(/<ol\b(?![^>]*\bstyle=)([^>]*)>/gi, '<ol style="direction: rtl; text-align: right; padding-right: 20pt; margin: 6pt 0; line-height: 1.6;"$1>')
    .replace(/<ul(?![^>]*\bdir=)([^>]*)>/gi, '<ul dir="rtl"$1>')
    .replace(/<ul\b(?![^>]*\bstyle=)([^>]*)>/gi, '<ul style="direction: rtl; text-align: right; padding-right: 20pt; margin: 6pt 0; line-height: 1.6;"$1>')
    .replace(/<table(?![^>]*\bdir=)([^>]*)>/gi, '<table dir="rtl"$1>')
    .replace(
      /<table\b(?![^>]*\bstyle=)([^>]*)>/gi,
      '<table style="width: 100%; border-collapse: collapse; direction: rtl; margin: 8pt 0; font-size: 11pt;"$1>'
    )
    .replace(
      /<th\b(?![^>]*\bstyle=)([^>]*)>/gi,
      '<th style="border: 1px solid #cbd5e1; background-color: #f1f5f9; padding: 6pt 8pt; text-align: right; font-weight: 700; color: #0f172a;"$1>'
    )
    .replace(
      /<td\b(?![^>]*\bstyle=)([^>]*)>/gi,
      '<td style="border: 1px solid #cbd5e1; padding: 6pt 8pt; text-align: right; color: #0f172a;"$1>'
    );

  return html.trim();
}

export function plainTextToPrintHtml(rawText: string, lineSpacingVal: number = 1.6): string {
  const clean = stripMarkdownCodeFences(rawText);
  if (!clean) return '<p dir="rtl" style="direction: rtl; text-align: justify; line-height: 1.6;"><br></p>';

  if (looksLikeHtmlContent(clean)) {
    return sanitizeAiPrintHtml(clean);
  }

  const escapeHtml = (s: string) =>
    s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

  const isRtl = /[\u0600-\u06FF]/.test(clean) || !/[a-zA-Z]{4,}/.test(clean);
  const dirAttr = isRtl ? 'rtl' : 'ltr';
  const dirCss = isRtl ? 'direction: rtl; unicode-bidi: isolate;' : 'direction: ltr; unicode-bidi: isolate;';

  const lines = clean.replace(/\r\n/g, '\n').split('\n');
  const htmlParts: string[] = [];

  let i = 0;
  while (i < lines.length) {
    const line = lines[i].trim();
    if (!line) {
      i++;
      continue;
    }

    // Markdown table block detection: | col1 | col2 |
    if (line.startsWith('|') && line.includes('|', 1)) {
      const tableRows: string[] = [];
      while (i < lines.length && lines[i].trim().startsWith('|')) {
        tableRows.push(lines[i].trim());
        i++;
      }
      const parsedRows = tableRows
        .filter((r) => !/^\|[\s:|-]+\|$/.test(r))
        .map((r) =>
          r
            .replace(/^\|/, '')
            .replace(/\|$/, '')
            .split('|')
            .map((cell) => escapeHtml(cell.trim()))
        );
      if (parsedRows.length > 0) {
        const headerCells = parsedRows[0]
          .map(
            (c) =>
              `<th style="border: 1px solid #cbd5e1; background-color: #f1f5f9; padding: 6pt 8pt; text-align: ${isRtl ? 'right' : 'left'}; font-weight: 700; color: #0f172a;">${c}</th>`
          )
          .join('');
        const bodyRows = parsedRows
          .slice(1)
          .map(
            (row) =>
              `<tr>${row
                .map(
                  (c) =>
                    `<td style="border: 1px solid #cbd5e1; padding: 6pt 8pt; text-align: ${isRtl ? 'right' : 'left'}; color: #0f172a;">${c}</td>`
                )
                .join('')}</tr>`
          )
          .join('');
        htmlParts.push(
          `<table dir="${dirAttr}" style="width: 100%; border-collapse: collapse; ${dirCss} margin: 8pt 0; font-size: 11pt;"><thead><tr>${headerCells}</tr></thead><tbody>${bodyRows}</tbody></table>`
        );
        continue;
      }
    }

    // Numbered list block: 1. ... (excluding hierarchical "1 - " dash clauses which stay isolated paragraphs)
    if (/^\d+[.)]\s+/.test(line)) {
      const items: string[] = [];
      while (i < lines.length && /^\d+[.)]\s+/.test(lines[i].trim())) {
        items.push(`<li>${escapeHtml(lines[i].trim().replace(/^\d+[.)]\s+/, ''))}</li>`);
        i++;
      }
      htmlParts.push(
        `<ol dir="${dirAttr}" style="${dirCss} text-align: ${isRtl ? 'right' : 'left'}; padding-right: 20pt; margin: 6pt 0; line-height: ${lineSpacingVal};">${items.join('')}</ol>`
      );
      continue;
    }

    // Bullet list block: • / - / *
    if (/^(?:•|-|\*)\s+/.test(line)) {
      const items: string[] = [];
      while (i < lines.length && /^(?:•|-|\*)\s+/.test(lines[i].trim())) {
        items.push(`<li>${escapeHtml(lines[i].trim().replace(/^(?:•|-|\*)\s+/, ''))}</li>`);
        i++;
      }
      htmlParts.push(
        `<ul dir="${dirAttr}" style="${dirCss} text-align: ${isRtl ? 'right' : 'left'}; padding-right: 20pt; margin: 6pt 0; line-height: ${lineSpacingVal};">${items.join('')}</ul>`
      );
      continue;
    }

    // Separator line
    if (/^[-=_]{3,}$/.test(line)) {
      htmlParts.push('<hr style="border: 0; border-top: 1pt solid #cbd5e1; margin: 10pt 0;" />');
      i++;
      continue;
    }

    // Heading detection (# / ## or short Arabic structural headers without period endings)
    if (
      /^#{1,3}\s+/.test(line) ||
      (line.length < 76 &&
        !/[.،؛!؟]$/.test(line) &&
        /^(?:بسم الله الرحمن الرحيم|الموضوع|التاريخ|عريضة|مذكرة|عقد|اتفاقية|تقرير|الخلاصة|الطلبات|النتائج|التوصيات|الخاتمة)\b/.test(
          line
        ))
    ) {
      const cleanHeading = escapeHtml(line.replace(/^#{1,3}\s+/, ''));
      const isBasmalah = /^بسم الله الرحمن الرحيم/.test(cleanHeading);
      const tag = /^#\s+/.test(line) ? 'h1' : /^##\s+/.test(line) || isBasmalah ? 'h2' : 'h3';
      const sizePt = tag === 'h1' ? 16 : tag === 'h2' ? 14 : 12.5;
      const color = tag === 'h1' ? '#0f172a' : tag === 'h2' ? '#1e3a8a' : '#1e293b';
      htmlParts.push(
        `<${tag} dir="${dirAttr}"${isBasmalah ? ' data-align-mode="center"' : ''} style="${dirCss} text-align: ${isBasmalah ? 'center; text-align-last: center; text-indent: 0px' : isRtl ? 'right' : 'left'}; font-family: 'Cairo', 'Tajawal', 'Traditional Arabic', sans-serif; font-weight: 700; font-size: ${sizePt}pt; color: ${color}; margin: 10pt 0 5pt;">${cleanHeading}</${tag}>`
      );
      i++;
      continue;
    }

    // عزل كل فقرة ككتلة مستقلة تماماً دون دمج سطرين متتاليين من المستند في فقرة واحدة
    const escaped = escapeHtml(line);
    const isCenteredClosing = /والله\s+ولي\s+التوفيق/.test(line);
    htmlParts.push(
      `<p dir="${dirAttr}"${isCenteredClosing ? ' data-align-mode="center"' : ''} style="${dirCss} text-align: ${isCenteredClosing ? 'center; text-align-last: center; text-indent: 0px' : `justify; text-align-last: ${isRtl ? 'right' : 'left'}`}; font-family: 'Cairo', 'Tajawal', 'Traditional Arabic', sans-serif; color: #0f172a; line-height: ${lineSpacingVal}; margin-top: 0pt; margin-bottom: 6pt;">${escaped}</p>`
    );
    i++;
  }

  return htmlParts.join('');
}

export function htmlToPlainEditableText(html: string): string {
  return (html || '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|h[1-6]|div|blockquote)>/gi, '\n\n')
    .replace(/<\/(?:li|tr)>/gi, '\n')
    .replace(/<\/(?:td|th)>/gi, ' | ')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}
