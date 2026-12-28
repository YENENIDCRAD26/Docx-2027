import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import path from 'path';
import { defineConfig, Plugin } from 'vite';
import { VitePWA } from 'vite-plugin-pwa';
import { proofreadWithGemini } from './server/proofreadService';

function proofreadApiPlugin(): Plugin {
  return {
    name: 'proofread-api-plugin',
    configureServer(server) {
      server.middlewares.use(async (req, res, next) => {
        if (req.url === '/api/proofread' && req.method === 'POST') {
          let body = '';
          req.on('data', chunk => { body += chunk; });
          req.on('end', async () => {
            try {
              const data = JSON.parse(body || '{}');
              const result = await proofreadWithGemini(data.text || '');
              res.setHeader('Content-Type', 'application/json');
              res.end(JSON.stringify(result));
            } catch (err: any) {
              res.statusCode = 500;
              res.setHeader('Content-Type', 'application/json');
              res.end(JSON.stringify({ error: err.message || 'Error processing proofread' }));
            }
          });
          return;
        }
        next();
      });
    },
  };
}

function disableHmrClientWsPlugin(): Plugin {
  return {
    name: 'disable-hmr-client-ws',
    enforce: 'post',
    transform(code, id) {
      const normalizedId = id.replace(/\\/g, '/');
      if (process.env.DISABLE_HMR === 'true' && normalizedId.endsWith('vite/dist/client/client.mjs')) {
        return code
          .replace(
            'transport.connect(createHMRHandler(handleMessage));',
            '/* HMR WebSocket disabled via DISABLE_HMR=true */'
          )
          .replace(
            'throw new Error("send was called before connect");',
            'return;'
          )
          .replace(
            'throw new Error("invoke was called before connect");',
            'return undefined;'
          );
      }
    },
  };
}

export default defineConfig(() => {
  return {
    plugins: [
      react(),
      tailwindcss(),
      proofreadApiPlugin(),
      disableHmrClientWsPlugin(),
      VitePWA({
        registerType: 'autoUpdate',
        includeAssets: [
          'favicon.ico',
          'app-icon.svg',
          'app-icon.png',
          'app-icon-192.png',
          'manifest.json',
          'pdf.worker.min.mjs',
        ],
        manifest: {
          id: '/',
          name: '2026 pro.docx $ xlsx & pdf 772492559',
          short_name: '2026 pro',
          description: 'تطبيق مكتبي متكامل لمعالجة وتحرير المستندات النصية وجداول البيانات التفاعلية إكسل باللغة العربية',
          theme_color: '#2563eb',
          background_color: '#0f172a',
          display: 'standalone',
          orientation: 'any',
          start_url: '/',
          scope: '/',
          icons: [
            {
              src: '/app-icon.svg',
              sizes: 'any',
              type: 'image/svg+xml',
              purpose: 'any',
            },
            {
              src: '/app-icon-192.png',
              sizes: '192x192',
              type: 'image/png',
              purpose: 'any',
            },
            {
              src: '/app-icon.png',
              sizes: '512x512',
              type: 'image/png',
              purpose: 'any',
            },
            {
              src: '/app-icon.png',
              sizes: '512x512',
              type: 'image/png',
              purpose: 'maskable',
            },
          ],
          file_handlers: [
            {
              action: '/',
              accept: {
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx'],
                'application/msword': ['.doc'],
                'application/rtf': ['.rtf'],
              },
            },
            {
              action: '/',
              accept: {
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
                'application/vnd.ms-excel': ['.xls'],
                'text/csv': ['.csv'],
              },
            },
            {
              action: '/',
              accept: {
                'application/pdf': ['.pdf'],
              },
            },
            {
              action: '/',
              accept: {
                'text/plain': ['.txt'],
                'text/html': ['.html', '.htm'],
                'text/markdown': ['.md'],
              },
            },
          ],
        },
        workbox: {
          maximumFileSizeToCacheInBytes: 15 * 1024 * 1024,
          globPatterns: ['**/*.{js,css,html,ico,png,svg,woff,woff2,mjs,json}'],
          globIgnores: ['**/assets/aistudio/**', 'server.*', 'index.js', '**/*.map'],
          runtimeCaching: [
            {
              urlPattern: /^https:\/\/fonts\.googleapis\.com\/.*/i,
              handler: 'CacheFirst',
              options: {
                cacheName: 'google-fonts-cache',
                expiration: {
                  maxEntries: 20,
                  maxAgeSeconds: 60 * 60 * 24 * 365,
                },
                cacheableResponse: {
                  statuses: [0, 200],
                },
              },
            },
            {
              urlPattern: /^https:\/\/fonts\.gstatic\.com\/.*/i,
              handler: 'CacheFirst',
              options: {
                cacheName: 'gstatic-fonts-cache',
                expiration: {
                  maxEntries: 50,
                  maxAgeSeconds: 60 * 60 * 24 * 365,
                },
                cacheableResponse: {
                  statuses: [0, 200],
                },
              },
            },
          ],
        },
        devOptions: {
          enabled: process.env.DISABLE_HMR !== 'true',
          type: 'module',
        },
      }),
    ],
    resolve: {
      alias: {
        '@': path.resolve(__dirname, '.'),
      },
      dedupe: ['react', 'react-dom'],
    },
    build: {
      rollupOptions: {
        output: {
          manualChunks(id) {
            if (!id.includes('node_modules')) return;
            if (id.includes('pdfjs-dist') || id.includes('jspdf')) return 'vendor-pdf';
            if (id.includes('tesseract.js')) return 'vendor-ocr';
            if (id.includes('xlsx') || id.includes('docx') || id.includes('mammoth') || id.includes('jszip')) return 'vendor-office';
            if (id.includes('html2canvas')) return 'vendor-canvas';
            if (id.includes('firebase')) return 'vendor-firebase';
            if (id.includes('recharts')) return 'vendor-charts';
          },
        },
      },
    },
    server: {
      // HMR is disabled in AI Studio via DISABLE_HMR env var.
      // Do not modifyâfile watching is disabled to prevent flickering during agent edits.
      hmr: process.env.DISABLE_HMR !== 'true',
      // Disable file watching when DISABLE_HMR is true to save CPU during agent edits.
      watch: process.env.DISABLE_HMR === 'true' ? null : {},
    },
  };
});
