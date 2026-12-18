import localforage from 'localforage';
import { saveDocumentToFirestore, sanitizeFirestoreDocId, isCloudSyncAvailable } from '../firebase';

export interface LocalDocRecord {
  docId: string;
  title: string;
  content: string;
  mode?: 'word' | 'excel';
  wordState?: any;
  excelState?: any;
  updatedAt: string;
  synced: boolean;
}

// Configure localforage instance for Mazen Docs PRO
localforage.config({
  name: 'MazenDocsProDB',
  storeName: 'offline_documents_store',
  description: 'المستندات المحفوظة محلياً والمزمع مزامنتها تلقائياً'
});

// 1. حفظ التعديلات محلياً عند عدم توفر إنترنت أو للحفظ السريع
export const saveDocumentLocally = async (
  docId: string, 
  content: string, 
  title: string = 'مستند محلي',
  extraState?: { mode?: 'word' | 'excel'; wordState?: any; excelState?: any }
): Promise<boolean> => {
  try {
    const safeDocId = sanitizeFirestoreDocId(docId, title);
    const record: LocalDocRecord = {
      docId: safeDocId,
      title,
      content,
      mode: extraState?.mode || 'word',
      wordState: extraState?.wordState || null,
      excelState: extraState?.excelState || null,
      updatedAt: new Date().toISOString(),
      synced: false // مؤشر أن التعديل لم يُرفع بعد للسيرفر
    };

    await localforage.setItem(`doc_${safeDocId}`, record);

    // إضافة المستند إلى قائمة انتظار المزامنة
    const queue: string[] = (await localforage.getItem('sync_queue')) || [];
    if (!queue.includes(safeDocId)) {
      queue.push(safeDocId);
      await localforage.setItem('sync_queue', queue);
    }
    return true;
  } catch (err) {
    console.error('فشل الحفظ المحلي عبر localforage:', err);
    return false;
  }
};

// 2. مراقبة الاتصال ومزامنة التغييرات تلقائياً عند الاتصال بالإنترنت
export const initAutoSync = (onSyncProgress?: (msg: string) => void) => {
  const processQueue = async () => {
    if (!isCloudSyncAvailable()) return;

    try {
      const queue: string[] = (await localforage.getItem('sync_queue')) || [];
      if (queue.length === 0) return;

      onSyncProgress?.('جاري مزامنة التغييرات المعلقة...');

      const remainingQueue: string[] = [];

      for (let i = 0; i < queue.length; i++) {
        const rawDocId = queue[i];
        const localData: LocalDocRecord | null = await localforage.getItem(`doc_${rawDocId}`);
        if (localData && !localData.synced) {
          const safeDocId = sanitizeFirestoreDocId(localData.docId || rawDocId, localData.title);
          try {
            // إرسال البيانات للسيرفر بمعرف صالح تماماً لـ Firestore
            const success = await saveDocumentToFirestore(
              safeDocId,
              localData.title,
              localData.content,
              {
                mode: localData.mode,
                wordState: localData.wordState,
                excelState: localData.excelState,
                isBackground: true,
              }
            );

            if (success) {
              // تحديث حالة المزامنة محلياً وتنظيف المعرف القديم إذا تم ترقيته
              const updatedRecord: LocalDocRecord = {
                ...localData,
                docId: safeDocId,
                synced: true,
              };
              await localforage.setItem(`doc_${safeDocId}`, updatedRecord);
              if (safeDocId !== rawDocId) {
                await localforage.removeItem(`doc_${rawDocId}`).catch(() => {});
              }
            } else {
              if (safeDocId !== rawDocId) {
                await localforage.setItem(`doc_${safeDocId}`, { ...localData, docId: safeDocId });
                await localforage.removeItem(`doc_${rawDocId}`).catch(() => {});
              }
              if (!remainingQueue.includes(safeDocId)) {
                remainingQueue.push(safeDocId);
              }
              // Stop flushing remaining items if backend entered offline backoff
              if (!isCloudSyncAvailable()) {
                for (let j = i + 1; j < queue.length; j++) {
                  if (!remainingQueue.includes(queue[j])) {
                    remainingQueue.push(queue[j]);
                  }
                }
                break;
              }
            }
          } catch (e) {
            console.warn(`تعذرت مزامنة المستند ${safeDocId}:`, e);
            if (!remainingQueue.includes(safeDocId)) {
              remainingQueue.push(safeDocId);
            }
          }
        }
      }

      // تحديث طابور المزامنة
      await localforage.setItem('sync_queue', remainingQueue);
      if (remainingQueue.length === 0) {
        onSyncProgress?.('تمت مزامنة جميع المستندات المعلقة بنجاح ✓');
      }
    } catch (err) {
      console.warn('تنبيه معالجة طابور المزامنة:', err);
    }
  };

  const handleOfflineModeChanged = (event: Event) => {
    const detail = (event as CustomEvent<{ isOffline?: boolean }>)?.detail;
    if (!detail?.isOffline) {
      void processQueue();
    }
  };

  // مراقبة حدث العودة للاتصال وتغيير وضع عدم الاتصال
  window.addEventListener('online', processQueue);
  window.addEventListener('app-offline-mode-changed', handleOfflineModeChanged);

  // تشغيل فحص مؤجل قليلاً في حال كان متصلاً بالإنترنت بالفعل
  const startupTimer = window.setTimeout(() => {
    if (navigator.onLine && localStorage.getItem('app_force_offline_mode') !== 'true') {
      void processQueue();
    }
  }, 2500);

  return () => {
    window.clearTimeout(startupTimer);
    window.removeEventListener('online', processQueue);
    window.removeEventListener('app-offline-mode-changed', handleOfflineModeChanged);
  };
};
