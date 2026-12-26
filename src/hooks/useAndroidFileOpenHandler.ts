import { useEffect, useRef } from 'react';
import { Capacitor } from '@capacitor/core';
import { App as CapacitorApp } from '@capacitor/app';

export const useAndroidFileOpenHandler = (
  onFileLoaded: (fileUriOrFile: string | File) => void
) => {
  const lastHandledRef = useRef<{ key: string; ts: number }>({ key: '', ts: 0 });

  useEffect(() => {
    const dispatchOnce = (fileUriOrFile: string | File) => {
      const key = typeof fileUriOrFile === 'string' ? fileUriOrFile : `file:${fileUriOrFile.name}:${fileUriOrFile.size}`;
      const now = Date.now();
      if (lastHandledRef.current.key === key && now - lastHandledRef.current.ts < 1500) {
        return;
      }
      lastHandledRef.current = { key, ts: now };
      onFileLoaded(fileUriOrFile);
    };

    // 1. Capacitor Native Android Open Intent Listener (native platforms only)
    const handleOpenUrl = (event: { url: string }) => {
      if (event && event.url) {
        dispatchOnce(event.url);
      }
    };

    let listenerPromise: Promise<{ remove: () => Promise<void> }> | null = null;
    if (Capacitor.isNativePlatform()) {
      listenerPromise = CapacitorApp.addListener('appUrlOpen', handleOpenUrl).catch((err) => {
        console.warn('Capacitor appUrlOpen listener notice:', err);
        return { remove: async () => {} };
      });

      CapacitorApp.getLaunchUrl()
        .then((launchUrl) => {
          if (launchUrl && launchUrl.url) {
            dispatchOnce(launchUrl.url);
          }
        })
        .catch((err) => {
          console.warn('Capacitor launch URL notice:', err);
        });
    }

    // 2. Native MainActivity CustomEvent fallback (covers ACTION_SEND & content:// copied to cache)
    const handleCustomIncomingFile = (e: Event) => {
      const detail = (e as CustomEvent<{ uri?: string; name?: string }>)?.detail;
      if (detail?.uri) {
        dispatchOnce(detail.uri);
      }
    };
    window.addEventListener('androidIncomingFile', handleCustomIncomingFile as EventListener);

    // 3. Web App PWA File Handling API (launchQueue consumer)
    if (typeof window !== 'undefined' && 'launchQueue' in window) {
      try {
        (window as any).launchQueue.setConsumer(async (launchParams: any) => {
          if (!launchParams || !launchParams.files || !launchParams.files.length) return;
          for (const fileHandle of launchParams.files) {
            try {
              const file = await fileHandle.getFile();
              if (file) {
                dispatchOnce(file);
              }
            } catch (err) {
              console.warn('LaunchQueue file read error:', err);
            }
          }
        });
      } catch (queueErr) {
        console.warn('launchQueue registration notice:', queueErr);
      }
    }

    return () => {
      window.removeEventListener('androidIncomingFile', handleCustomIncomingFile as EventListener);
      listenerPromise?.then((listener) => listener.remove()).catch(() => {});
    };
  }, [onFileLoaded]);
};
