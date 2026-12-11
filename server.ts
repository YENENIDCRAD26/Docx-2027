import 'dotenv/config';
import http from 'http';
import express from 'express';
import path from 'path';
import fs from 'fs';
import JSZip from 'jszip';
import { createServer as createViteServer } from 'vite';
import { proofreadWithGemini, ruleBasedArabicProofread } from './server/proofreadService';
import { generateAiAssets } from './server/aiAssetsService';
import { isPdfOcrAiConfigured, ocrPdfPagesWithGemini } from './server/pdfOcrService';
import { GoogleGenAI } from '@google/genai';
import { setupCollaborationServer } from './server/collaborationServer';
import { processWordAiRequest } from './server/wordAiService';

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json({ limit: '35mb' }));

  // API Routes
  app.get('/api/health', (req, res) => {
    res.json({ status: 'ok', aiAvailable: isPdfOcrAiConfigured() });
  });

  // Download complete project source code as a ZIP archive
  app.get('/api/download-app', async (req, res) => {
    try {
      const zip = new JSZip();
      const rootDir = process.cwd();

      const addDirToZip = (currentDir: string, relativePath = '') => {
        const entries = fs.readdirSync(currentDir, { withFileTypes: true });
        for (const entry of entries) {
          const fullPath = path.join(currentDir, entry.name);
          const rel = relativePath ? `${relativePath}/${entry.name}` : entry.name;

          // Skip heavy, generated or sensitive directories
          if (
            entry.name === 'node_modules' ||
            entry.name === '.git' ||
            entry.name === '.aistudio' ||
            entry.name === 'dist' ||
            entry.name === '.env'
          ) {
            continue;
          }

          if (entry.isDirectory()) {
            addDirToZip(fullPath, rel);
          } else if (entry.isFile()) {
            const data = fs.readFileSync(fullPath);
            zip.file(rel, data);
          }
        }
      };

      addDirToZip(rootDir);

      const zipBuffer = await zip.generateAsync({
        type: 'nodebuffer',
        compression: 'DEFLATE',
        compressionOptions: { level: 6 }
      });

      res.setHeader('Content-Type', 'application/zip');
      res.setHeader('Content-Disposition', 'attachment; filename="word-excel-pro-app.zip"');
      res.send(zipBuffer);
    } catch (err: any) {
      console.error('Error creating app zip:', err);
      res.status(500).json({ error: 'فشل تصدير حزمة التطبيق' });
    }
  });

  // Download or redirect to latest compiled Android APK
  app.get('/api/download-apk', (req, res) => {
    res.redirect('https://github.com/YENENIDCRAD26/word-xlsx-mazen-docx/releases/download/apk-latest/Word-Excel-Suite.apk');
  });

  app.post('/api/proofread', async (req, res) => {
    try {
      const { text } = req.body;
      if (!text || typeof text !== 'string') {
        return res.status(400).json({ error: 'النص مطلوب للتدقيق اللغوي' });
      }
      const result = await proofreadWithGemini(text);
      res.json(result);
    } catch (err: any) {
      console.warn('Proofread API quota/error fallback to rules:', err?.message || err);
      const result = ruleBasedArabicProofread(req.body?.text || '');
      res.json(result);
    }
  });

  app.post('/api/autocomplete', async (req, res) => {
    try {
      const { text } = req.body;
      if (!text || typeof text !== 'string') {
        return res.status(400).json({ error: 'النص مطلوب للإكمال التلقائي' });
      }
      const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || '').trim();
      const apiKey = rawKey && rawKey !== 'MY_GEMINI_API_KEY' ? rawKey : '';
      if (!apiKey) {
        return res.status(503).json({ error: 'مفتاح Gemini API غير مهيأ في الخادم. يرجى إضافة GEMINI_API_KEY من Settings > Secrets.' });
      }
      const ai = new GoogleGenAI({
        apiKey,
        httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
      });
      const response = await ai.models.generateContent({
        model: 'gemini-4-hydrogen',
        contents: `أنت مساعد ذكي ومتخصص في صياغة وتحرير المستندات القانونية والإدارية والشرعية باللغة العربية الفصحى. أكمل الجملة أو الفقرة التالية بعبارة بليغة ومتسقة سياقياً (أعطِ فقط النص المكمل بدون مقدمات وبطول 5 إلى 15 كلمة):\n\n${text}`,
      });
      const completion = response.text?.trim() || '';
      res.json({ completion });
    } catch (err: any) {
      const status = err?.status || err?.statusCode || 500;
      if (status >= 500 && status !== 503) {
        console.error('Autocomplete API error:', err);
      }
      res.status(status).json({ error: err?.message || 'تعذر تنفيذ الإكمال التلقائي' });
    }
  });

  app.post('/api/gemini-review', async (req, res) => {
    try {
      const { text, style } = req.body;
      const targetStylePrompt = style === 'creative' 
        ? 'أعد صياغة الفقرة بأسلوب أدبي بليغ، رفيع المستوى، وإبداعي مع التشكيل المناسب.'
        : 'أعد صياغة الفقرة بأسلوب رسمـي دقيق، قانوني، وإداري رصين يتوافق مع المعايير الحكومية والقضائية.';

      const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || '').trim();
      const apiKey = rawKey && rawKey !== 'MY_GEMINI_API_KEY' ? rawKey : '';
      if (!apiKey) {
        return res.status(503).json({ error: 'مفتاح Gemini API غير مهيأ في الخادم. يرجى إضافة GEMINI_API_KEY من Settings > Secrets.' });
      }

      const ai = new GoogleGenAI({
        apiKey,
        httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
      });
      const response = await ai.models.generateContent({
        model: 'gemini-4-hydrogen',
        contents: `${targetStylePrompt}\n\nالنص الأصلي:\n${text || 'طلب اعتماد وتطبيق الإجراءات القضائية الإدارية'}\n\nأعد الصياغة مباشرة فقط دون أي مقدمات أو شرح:`,
      });

      const suggestion = response.text?.trim() || text;
      res.json({ suggestion });
    } catch (err: any) {
      const status = err?.status || err?.statusCode || 500;
      if (status >= 500 && status !== 503) {
        console.error('Gemini Review API error:', err);
      }
      res.status(status).json({ error: err?.message || 'تعذر المراجعة عبر الذكاء الاصطناعي' });
    }
  });

  app.post('/api/ai-insert', async (req, res) => {
    try {
      const { prompt } = req.body;
      const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || '').trim();
      const apiKey = rawKey && rawKey !== 'MY_GEMINI_API_KEY' ? rawKey : '';
      if (!apiKey) {
        return res.status(503).json({ error: 'مفتاح Gemini API غير مهيأ في الخادم. يرجى إضافة GEMINI_API_KEY من Settings > Secrets.' });
      }
      const ai = new GoogleGenAI({
        apiKey,
        httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
      });
      const response = await ai.models.generateContent({
        model: 'gemini-4-hydrogen',
        contents: `أنت مساعد ذكي للمحرر. قم بتوليد محتوى HTML (بدون علامات html/body) للطلب التالي: ${prompt}`,
      });
      res.json({ html: response.text?.trim() || '' });
    } catch (err: any) {
      const status = err?.status || err?.statusCode || 500;
      if (status >= 500 && status !== 503) {
        console.error('AI Insert API error:', err);
      }
      res.status(status).json({ error: err?.message || 'Failed to generate AI content' });
    }
  });

  app.post('/api/ai-assets', async (req, res) => {
    try {
      const { category, contextText, prompt, mode } = req.body || {};
      const assets = await generateAiAssets({
        category,
        contextText,
        prompt,
        mode,
      });
      res.json({ assets });
    } catch (err: any) {
      const status = err?.statusCode || err?.status || 500;
      if (status >= 500 && status !== 503) {
        console.error('AI Assets endpoint error:', err);
      }
      res.status(status).json({
        error: err?.message || 'تعذر الاتصال بمحرك الذكاء الاصطناعي لتوليد المزايا.',
      });
    }
  });

  app.post('/api/pdf-ocr', async (req, res) => {
    try {
      const { pages } = req.body || {};
      const resultPages = await ocrPdfPagesWithGemini(pages);
      res.json({ pages: resultPages });
    } catch (err: any) {
      const status = err?.statusCode || err?.status || 500;
      if (status >= 500 && status !== 503) {
        console.error('PDF OCR endpoint error:', err);
      }
      res.status(status).json({
        error: err?.message || 'تعذر قراءة صفحات PDF عبر الذكاء الاصطناعي.',
      });
    }
  });

  // Word Document AI integration endpoint
  app.post('/api/ai/document', async (req, res) => {
    try {
      const { action, text, style, prompt, category, documentContext, messages } = req.body || {};
      if (!action) {
        return res.status(400).json({ error: 'حقل الإجراء (action) مطلوب' });
      }
      const response = await processWordAiRequest({
        action,
        text,
        style,
        prompt,
        category,
        documentContext,
        messages,
      });
      res.json(response);
    } catch (err: any) {
      const status = err?.status || err?.statusCode || 500;
      if (status >= 500 && status !== 503) {
        console.error('Word AI endpoint error:', err);
      }
      res.status(status).json({
        error: err?.message || 'تعذر معالجة طلب الذكاء الاصطناعي للمستند.',
      });
    }
  });
  
  const httpServer = http.createServer(app);

  // Vite middleware for dev / static for production
  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        hmr: process.env.DISABLE_HMR === 'true' ? false : { server: httpServer },
      },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  setupCollaborationServer(httpServer);

  httpServer.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
  });
}

startServer();
