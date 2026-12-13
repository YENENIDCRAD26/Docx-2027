import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { registerSW } from 'virtual:pwa-register';
import App from './App.tsx';
import { ErrorBoundary } from './components/ErrorBoundary.tsx';
import './index.css';

// Automatically register and update the PWA service worker for full offline capability
if (typeof window !== 'undefined' && 'serviceWorker' in navigator) {
  registerSW({
    immediate: true,
    onNeedRefresh() {
      console.log('محتوى جديد متوفر للمستندات - سيتم التحديث تلقائياً');
    },
    onOfflineReady() {
      console.log('تطبيق 2026 pro جاهز تماماً للعمل في وضع عدم الاتصال (Offline Ready)');
      window.dispatchEvent(new CustomEvent('app-offline-ready'));
    },
  });
}

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <ErrorBoundary>
      <App />
    </ErrorBoundary>
  </StrictMode>,
);
