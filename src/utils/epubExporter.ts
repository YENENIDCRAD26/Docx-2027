import JSZip from 'jszip';
import { WordDocumentState } from '../types';

/**
 * Ensures HTML content is sanitized and valid XHTML for EPUB readers.
 */
function sanitizeXHTML(html: string): string {
  if (!html) return '<p></p>';

  let clean = html;
  // Self-close unclosed void tags
  clean = clean.replace(/<br(\s*\/)?>/gi, '<br />');
  clean = clean.replace(/<hr(\s*\/)?>/gi, '<hr />');
  clean = clean.replace(/<img([^>]*?)(?<!\/)>/gi, '<img$1 />');

  // Fix unescaped ampersands outside entities
  clean = clean.replace(/&(?!(amp|lt|gt|quot|apos|#\d+|#x[a-fA-F0-9]+);)/g, '&amp;');

  return clean;
}

/**
 * Exports Word document state to a valid .epub ebook file.
 */
export async function exportWordAsEPUB(wordState: WordDocumentState, customFileName?: string): Promise<{ blob: Blob; filename: string }> {
  try {
    const title = customFileName || wordState.title || 'مستند_كتاب_الكتروني';
    const cleanTitle = title.replace(/\.[^/.]+$/, '');
    const filename = `${cleanTitle}.epub`;
    const bookId = 'epub-' + Date.now().toString(36);

    const zip = new JSZip();

    // 1. mimetype (Must be uncompressed, first entry)
    zip.file('mimetype', 'application/epub+zip', { compression: 'STORE' });

    // 2. META-INF/container.xml
    const containerXml = `<?xml version="1.0" encoding="UTF-8"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles>
    <rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/>
  </rootfiles>
</container>`;
    zip.file('META-INF/container.xml', containerXml);

    // 3. OEBPS/style.css
    const styleCss = `@charset "utf-8";
body {
  direction: rtl;
  text-align: right;
  font-family: 'Traditional Arabic', 'Amiri', 'Cairo', serif, sans-serif;
  font-size: 1.1em;
  line-height: 1.7;
  margin: 1.2em;
  color: #0f172a;
  background-color: #ffffff;
}
p {
  margin-top: 0;
  margin-bottom: 0.8em;
  line-height: 1.7;
  text-align: justify;
}
h1, h2, h3, h4, h5, h6 {
  color: #1e3a8a;
  margin-top: 1.2em;
  margin-bottom: 0.6em;
  font-weight: bold;
}
table {
  width: 100%;
  border-collapse: collapse;
  margin: 1em 0;
}
td, th {
  border: 1px solid #cbd5e1;
  padding: 0.6em;
  text-align: right;
}
blockquote {
  border-right: 4px solid #2563eb;
  margin: 1em 0;
  padding: 0.5em 1em;
  background-color: #f8fafc;
}`;
    zip.file('OEBPS/style.css', styleCss);

    // 4. OEBPS/content.opf
    const contentOpf = `<?xml version="1.0" encoding="UTF-8"?>
<package xmlns="http://www.idpf.org/2007/opf" unique-identifier="BookID" version="2.0">
  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:opf="http://www.idpf.org/2007/opf">
    <dc:title>${cleanTitle}</dc:title>
    <dc:language>ar</dc:language>
    <dc:identifier id="BookID">urn:uuid:${bookId}</dc:identifier>
    <dc:creator>Mazen Docs PRO</dc:creator>
    <dc:publisher>Mazen Docs PRO Publisher</dc:publisher>
  </metadata>
  <manifest>
    <item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>
    <item id="content" href="document.xhtml" media-type="application/xhtml+xml"/>
    <item id="style" href="style.css" media-type="text/css"/>
  </manifest>
  <spine toc="ncx">
    <itemref idref="content"/>
  </spine>
</package>`;
    zip.file('OEBPS/content.opf', contentOpf);

    // 5. OEBPS/toc.ncx
    const tocNcx = `<?xml version="1.0" encoding="UTF-8"?>
<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1">
  <head>
    <meta name="dtb:uid" content="urn:uuid:${bookId}"/>
    <meta name="dtb:depth" content="1"/>
    <meta name="dtb:totalPageCount" content="0"/>
    <meta name="dtb:maxPageNumber" content="0"/>
  </head>
  <docTitle><text>${cleanTitle}</text></docTitle>
  <navMap>
    <navPoint id="navpoint-1" playOrder="1">
      <navLabel><text>${cleanTitle}</text></navLabel>
      <content src="document.xhtml"/>
    </navPoint>
  </navMap>
</ncx>`;
    zip.file('OEBPS/toc.ncx', tocNcx);

    // 6. OEBPS/document.xhtml
    const xhtmlBody = sanitizeXHTML(wordState.contentHtml || '<p>مستند فارغ</p>');
    const documentXhtml = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.1//EN" "http://www.w3.org/TR/xhtml11/DTD/xhtml11.dtd">
<html xmlns="http://www.w3.org/1999/xhtml" xml:lang="ar" dir="rtl">
<head>
  <title>${cleanTitle}</title>
  <link rel="stylesheet" href="style.css" type="text/css"/>
</head>
<body dir="rtl">
  <div class="epub-container" dir="rtl">
    ${xhtmlBody}
  </div>
</body>
</html>`;
    zip.file('OEBPS/document.xhtml', documentXhtml);

    // Generate EPUB Blob
    const blob = await zip.generateAsync({
      type: 'blob',
      mimeType: 'application/epub+zip',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });

    return { blob, filename };
  } catch (error) {
    console.error('EPUB generation error:', error);
    throw new Error('فشل إنشاء وتصدير ملف الكتاب الإلكتروني (EPUB)');
  }
}

/**
 * Direct download trigger for EPUB file.
 */
export async function downloadWordAsEPUB(wordState: WordDocumentState, customFileName?: string): Promise<void> {
  const { blob, filename } = await exportWordAsEPUB(wordState, customFileName);
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
