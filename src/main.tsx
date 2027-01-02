import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { registerSW } from 'virtual:pwa-register';
import App from './App.tsx';
import { ErrorBoundary } from './components/ErrorBoundary.tsx';
import './index.css';
import { initializeCustomFonts } from './utils/customFontsManager';

// Non-blocking hydration of user-installed custom fonts from IndexedDB into FontFace API
if (typeof window !== 'undefined') {
  void initializeCustomFonts().catch(() => {});
}

// Bulletproof safeguard against DOM removeChild reconciliation mismatches
if (typeof window !== 'undefined' && typeof Node !== 'undefined' && Node.prototype.removeChild) {
  const originalRemoveChild = Node.prototype.removeChild;
  Node.prototype.removeChild = function <T extends Node>(child: T): T {
    if (!child) return child;
    if (child.parentNode !== this) {
      if (child.parentNode) {
        try {
          return child.parentNode.removeChild(child);
        } catch {
          return child;
        }
      }
      return child;
    }
    try {
      return originalRemoveChild.call(this, child) as T;
    } catch {
      return child;
    }
  };
}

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
