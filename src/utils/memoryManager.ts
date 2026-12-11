/**
 * Memory & Resource Lifecycle Manager
 * إدارة ذكية للذاكرة العشوائية (RAM)، تنظيف الروابط المؤقتة (Blob URLs)، وتحسين تحميل الصور
 */

const activeObjectUrls = new Set<string>();
const cleanupCallbacks = new Map<string, () => void>();

export const memoryManager = {
  /**
   * تسجيل رابط Blob مؤقت لتسهيل التخلص منه ومنع تسريب الذاكرة
   */
  trackObjectUrl: (url: string): string => {
    if (url && url.startsWith('blob:')) {
      activeObjectUrls.add(url);
    }
    return url;
  },

  /**
   * تحرير رابط Blob محدد فوراً من الذاكرة
   */
  releaseObjectUrl: (url?: string | null): void => {
    if (!url) return;
    try {
      if (url.startsWith('blob:')) {
        URL.revokeObjectURL(url);
      }
      activeObjectUrls.delete(url);
    } catch {
      // ignore
    }
  },

  /**
   * تسجيل دالة تنظيف لمكون أو أداة عند إغلاقه
   */
  register: (key: string, cleanup: () => void): void => {
    if (!key) return;
    const existing = cleanupCallbacks.get(key);
    if (existing) {
      try {
        existing();
      } catch {
        // ignore
      }
    }
    cleanupCallbacks.set(key, cleanup);
  },

  /**
   * إلغاء تسجيل دالة التنظيف دون تنفيذها أو مع تنظيفها
   */
  unregister: (key: string): void => {
    cleanupCallbacks.delete(key);
  },

  /**
   * تنفيذ كافة دوال التنظيف وتحرير روابط Blob المؤقتة
   */
  cleanAll: (): void => {
    activeObjectUrls.forEach((url) => {
      try {
        URL.revokeObjectURL(url);
      } catch {
        // ignore
      }
    });
    activeObjectUrls.clear();

    cleanupCallbacks.forEach((cb) => {
      try {
        cb();
      } catch {
        // ignore
      }
    });

    try {
      if (typeof window !== 'undefined' && typeof (window as any).gc === 'function') {
        (window as any).gc();
      }
    } catch {
      // ignore
    }
  },

  /**
   * تفعيل التحميل الكسول (Lazy Loading) وفك الترميز غير المتزامن للصور داخل حاوية المحرر لتخفيف ضغط RAM
   */
  optimizeContainerImages: (rootEl: HTMLElement | null): void => {
    if (!rootEl) return;
    try {
      const imgs = rootEl.querySelectorAll('img');
      imgs.forEach((img) => {
        if (!img.getAttribute('loading')) {
          img.setAttribute('loading', 'lazy');
        }
        if (!img.getAttribute('decoding')) {
          img.setAttribute('decoding', 'async');
        }
      });
    } catch {
      // ignore
    }
  },

  /**
   * ضغط الصور الضخمة تلقائياً عند الاستيراد لحماية ذاكرة أجهزة أندرويد الضعيفة والمتوسطة
   */
  compressImageDataUrlIfOversized: async (
    dataUrl: string,
    maxDimension = 1600,
    quality = 0.85
  ): Promise<string> => {
    if (!dataUrl || !dataUrl.startsWith('data:image/') || dataUrl.length < 350 * 1024) {
      return dataUrl;
    }
    if (typeof document === 'undefined' || typeof Image === 'undefined') {
      return dataUrl;
    }

    return new Promise((resolve) => {
      const img = new Image();
      img.onload = () => {
        try {
          const w = img.naturalWidth || img.width;
          const h = img.naturalHeight || img.height;
          if (!w || !h || (w <= maxDimension && h <= maxDimension)) {
            resolve(dataUrl);
            return;
          }
          const scale = Math.min(maxDimension / w, maxDimension / h);
          const targetW = Math.max(1, Math.round(w * scale));
          const targetH = Math.max(1, Math.round(h * scale));

          const canvas = document.createElement('canvas');
          canvas.width = targetW;
          canvas.height = targetH;
          const ctx = canvas.getContext('2d');
          if (!ctx) {
            resolve(dataUrl);
            return;
          }
          ctx.drawImage(img, 0, 0, targetW, targetH);
          const isPng = dataUrl.startsWith('data:image/png');
          const result = canvas.toDataURL(isPng ? 'image/png' : 'image/jpeg', quality);
          canvas.width = 0;
          canvas.height = 0;
          resolve(result && result.length < dataUrl.length ? result : dataUrl);
        } catch {
          resolve(dataUrl);
        }
      };
      img.onerror = () => resolve(dataUrl);
      img.src = dataUrl;
    });
  },
};
