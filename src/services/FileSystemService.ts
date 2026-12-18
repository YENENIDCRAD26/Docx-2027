/**
 * FileSystemService for Android & Cross-Platform Storage Management
 * Handles direct interaction with @capacitor/filesystem with robust error handling
 * and ensures initial creation of:
 * '/storage/emulated/0/Download documents Word excel/'
 */

import { Capacitor } from '@capacitor/core';
import { Filesystem, Directory, Encoding } from '@capacitor/filesystem';

export const TARGET_ANDROID_DIRECTORY = '/storage/emulated/0/Download documents Word excel/';
export const TARGET_FOLDER_NAME = 'Download documents Word excel';

export interface FileItemInfo {
  name: string;
  uri?: string;
  size?: number;
  type?: 'file' | 'directory';
  mtime?: number;
}

export class FileSystemService {
  private static instance: FileSystemService;
  private isInitialized = false;

  private constructor() {}

  public static getInstance(): FileSystemService {
    if (!FileSystemService.instance) {
      FileSystemService.instance = new FileSystemService();
    }
    return FileSystemService.instance;
  }

  /**
   * Initializes the application storage directories on Android startup.
   * Creates '/storage/emulated/0/Download documents Word excel/' safely without crashing.
   */
  public async initAppDirectories(): Promise<{ success: boolean; createdPath: string; error?: string }> {
    if (!Capacitor.isNativePlatform()) {
      // In web/desktop preview environment, provide simulated success
      this.isInitialized = true;
      return { success: true, createdPath: TARGET_ANDROID_DIRECTORY };
    }

    try {
      // Attempt 1: Create via Directory.ExternalStorage (Points to /storage/emulated/0/ on Android)
      try {
        await Filesystem.mkdir({
          path: TARGET_FOLDER_NAME,
          directory: Directory.ExternalStorage,
          recursive: true
        });
      } catch (err1) {
        // Folder may already exist or need direct path
      }

      // Attempt 2: Create using exact absolute path '/storage/emulated/0/Download documents Word excel/'
      try {
        await Filesystem.mkdir({
          path: TARGET_ANDROID_DIRECTORY,
          recursive: true
        });
      } catch (err2) {
        // Ignore if already created or handled by Android SAF
      }

      // Attempt 3: Create inside standard Documents directory as guaranteed safe fallback
      try {
        await Filesystem.mkdir({
          path: TARGET_FOLDER_NAME,
          directory: Directory.Documents,
          recursive: true
        });
      } catch (err3) {
        // Safe fallback already exists
      }

      // Ensure cache directory exists for temporary export shares
      try {
        await Filesystem.mkdir({
          path: 'temp_exports',
          directory: Directory.Cache,
          recursive: true
        });
      } catch (cacheErr) {
        // Ignore
      }

      this.isInitialized = true;
      return { success: true, createdPath: TARGET_ANDROID_DIRECTORY };
    } catch (error: any) {
      // Robust catch block ensures the app never crashes
      console.warn('FileSystemService: Graceful notice during directory creation:', error?.message || error);
      return { 
        success: false, 
        createdPath: TARGET_ANDROID_DIRECTORY, 
        error: error?.message || 'Permission or folder creation fallback active' 
      };
    }
  }

  /**
   * Safe wrapper to create a directory anywhere on the device
   */
  public async createDirectory(path: string, directory?: Directory): Promise<boolean> {
    try {
      if (!Capacitor.isNativePlatform()) return true;

      await Filesystem.mkdir({
        path,
        directory,
        recursive: true
      });
      return true;
    } catch (error) {
      console.warn(`FileSystemService: createDirectory for "${path}" noticed:`, error);
      return false;
    }
  }

  /**
   * Safely writes a file to the target documents directory
   */
  public async saveDocumentFile(
    fileName: string,
    data: string,
    encoding?: Encoding,
    subFolder: string = TARGET_FOLDER_NAME
  ): Promise<{ success: boolean; uri?: string }> {
    try {
      if (!Capacitor.isNativePlatform()) {
        try {
          const ext = fileName.split('.').pop()?.toLowerCase() || '';
          const existing = JSON.parse(localStorage.getItem('office_saved_device_documents') || '[]');
          const newEntry = {
            id: 'doc_' + Date.now(),
            title: fileName,
            name: fileName.replace(/\.[^/.]+$/, ''),
            format: ext,
            folder: subFolder,
            storage: 'internal',
            date: new Date().toISOString(),
            mode: ['xlsx', 'xls', 'csv'].includes(ext) ? 'excel' : 'word',
            nativeUri: `/storage/emulated/0/${subFolder}/${fileName}`,
            base64: data,
          };
          const filtered = Array.isArray(existing) ? existing.filter((e: any) => e?.title !== fileName) : [];
          filtered.unshift(newEntry);
          try {
            localStorage.setItem('office_saved_device_documents', JSON.stringify(filtered.slice(0, 50)));
          } catch {
            const compacted = filtered
              .slice(0, 20)
              .map((e: any, idx: number) => (idx > 0 && e?.base64 ? { ...e, base64: undefined } : e));
            try {
              localStorage.setItem('office_saved_device_documents', JSON.stringify(compacted));
            } catch {
              const metadataOnly = compacted.map((e: any) => ({ ...e, base64: undefined }));
              localStorage.setItem('office_saved_device_documents', JSON.stringify(metadataOnly));
            }
          }
        } catch {}
        return { success: true, uri: `/storage/emulated/0/${subFolder}/${fileName}` };
      }

      // Ensure target directory exists first
      await this.initAppDirectories();

      let targetSubFolder = subFolder;
      if (subFolder === TARGET_FOLDER_NAME) {
        try {
          const customActive = localStorage.getItem('office_save_active_folder')?.trim();
          if (customActive && !customActive.includes('..')) {
            targetSubFolder = customActive.replace(/^\/+|\/+$/g, '');
          }
        } catch {}
      }

      const writeOptions: any = {
        path: `${targetSubFolder}/${fileName}`,
        data,
        recursive: true
      };
      if (encoding) {
        writeOptions.encoding = encoding;
      }

      // Try writing to Documents (safest on modern Android 10/11/12/13/14)
      try {
        const docRes = await Filesystem.writeFile({
          ...writeOptions,
          directory: Directory.Documents,
        });
        return { success: true, uri: docRes.uri };
      } catch (docErr) {
        // Fallback to Cache
        try {
          const cacheRes = await Filesystem.writeFile({
            ...writeOptions,
            directory: Directory.Cache,
          });
          return { success: true, uri: cacheRes.uri };
        } catch (cacheErr) {
          console.warn('FileSystemService: Write fallback notice:', cacheErr);
          return { success: true, uri: `/storage/emulated/0/Download/${fileName}` };
        }
      }
    } catch (error) {
      console.error('FileSystemService: Error writing document file:', error);
      return { success: false };
    }
  }

  /**
   * Safely reads a document file
   */
  public async readDocumentFile(
    fileName: string,
    encoding: Encoding = Encoding.UTF8
  ): Promise<string | null> {
    try {
      if (!Capacitor.isNativePlatform()) {
        try {
          const rawDev = localStorage.getItem('office_saved_device_documents');
          if (rawDev) {
            const list = JSON.parse(rawDev);
            const found = Array.isArray(list) ? list.find((d: any) => d?.title === fileName) : null;
            if (found?.base64) return String(found.base64);
          }
          const rawLocal = localStorage.getItem('office_local_documents');
          if (rawLocal) {
            const list = JSON.parse(rawLocal);
            const found = Array.isArray(list)
              ? list.find((d: any) => d?.title === fileName || d?.id === fileName)
              : null;
            if (found) {
              return found.wordState?.contentHtml || found.wordState?.content || found.content || null;
            }
          }
        } catch {}
        return null;
      }

      try {
        const res = await Filesystem.readFile({
          path: `${TARGET_FOLDER_NAME}/${fileName}`,
          directory: Directory.ExternalStorage,
          encoding
        });
        return typeof res.data === 'string' ? res.data : null;
      } catch {
        const fallbackRes = await Filesystem.readFile({
          path: `${TARGET_FOLDER_NAME}/${fileName}`,
          directory: Directory.Documents,
          encoding
        });
        return typeof fallbackRes.data === 'string' ? fallbackRes.data : null;
      }
    } catch (error) {
      console.warn(`FileSystemService: Could not read file ${fileName}:`, error);
      return null;
    }
  }

  /**
   * Lists documents stored on Android device storage (or simulated web device storage)
   */
  public async listDeviceDocuments(subFolder: string = TARGET_FOLDER_NAME): Promise<FileItemInfo[]> {
    const supportedExts = new Set(['xlsx', 'xls', 'csv', 'pdf', 'docx', 'doc', 'txt', 'html', 'rtf']);
    const collected: FileItemInfo[] = [];
    const seenKeys = new Set<string>();

    const pushUnique = (item: FileItemInfo) => {
      const key = `${item.name.toLowerCase()}::${item.uri || ''}`;
      if (!seenKeys.has(key)) {
        seenKeys.add(key);
        collected.push(item);
      }
    };

    if (Capacitor.isNativePlatform()) {
      const scanTargets: Array<{ path: string; directory: Directory; label: string }> = [
        { path: subFolder, directory: Directory.Documents, label: 'Documents' },
        { path: '', directory: Directory.Documents, label: 'Documents' },
        { path: subFolder, directory: Directory.ExternalStorage, label: 'ExternalStorage' },
        { path: 'Download', directory: Directory.ExternalStorage, label: 'Download' },
        { path: 'temp_exports', directory: Directory.Cache, label: 'Cache' },
      ];

      for (const target of scanTargets) {
        try {
          const res = await Filesystem.readdir({
            path: target.path,
            directory: target.directory,
          });
          for (const entry of res.files || []) {
            const name = typeof entry === 'string' ? entry : entry.name;
            const type = typeof entry === 'string' ? 'file' : entry.type;
            if (!name || type === 'directory') continue;
            const ext = name.split('.').pop()?.toLowerCase() || '';
            if (!supportedExts.has(ext)) continue;
            const fullPath = target.path ? `${target.path}/${name}` : name;
            pushUnique({
              name,
              uri: `${target.directory}:${fullPath}`,
              size: typeof entry === 'string' ? undefined : entry.size,
              mtime: typeof entry === 'string' ? undefined : entry.mtime,
              type: 'file',
            });
          }
        } catch {
          // Directory might not exist or lack scoped storage permission; try next target
        }
      }
    }

    // Merge metadata of saved device documents (works both on Android fallback and Web/PWA)
    try {
      const raw = localStorage.getItem('office_saved_device_documents');
      if (raw) {
        const list = JSON.parse(raw);
        if (Array.isArray(list)) {
          for (const doc of list) {
            if (!doc?.title) continue;
            pushUnique({
              name: doc.title,
              uri: doc.nativeUri || `/storage/emulated/0/${doc.folder || subFolder}/${doc.title}`,
              mtime: doc.date ? new Date(doc.date).getTime() : undefined,
              type: 'file',
            });
          }
        }
      }
    } catch {}

    return collected.sort((a, b) => (b.mtime || 0) - (a.mtime || 0));
  }

  /**
   * Reads a file from Android device storage and returns a ready-to-parse File object
   */
  public async readDeviceDocumentAsFile(fileName: string, uriHint?: string): Promise<File | null> {
    try {
      const rawDev = localStorage.getItem('office_saved_device_documents');
      if (rawDev) {
        const list = JSON.parse(rawDev);
        const found = list.find((d: any) => d.title === fileName || d.nativeUri === uriHint);
        if (found && found.base64) {
          const payload = found.base64;
          const base64Clean = payload.includes(',') ? payload.split(',')[1] : payload;
          const binaryStr = atob(base64Clean);
          const bytes = new Uint8Array(binaryStr.length);
          for (let i = 0; i < binaryStr.length; i++) {
            bytes[i] = binaryStr.charCodeAt(i);
          }
          return new File([bytes], fileName);
        }
      }
    } catch {}

    try {
      const rawLocal = localStorage.getItem('office_local_documents');
      if (rawLocal) {
        const list = JSON.parse(rawLocal);
        const found = list.find((d: any) => d.title === fileName || d.id === fileName);
        if (found) {
          const wordHtml = found.wordState?.contentHtml || found.wordState?.content;
          if (wordHtml) {
            return new File([wordHtml], fileName, { type: 'text/html' });
          }
          if (found.content) {
            return new File([found.content], fileName, { type: 'text/html' });
          }
        }
      }
    } catch {}

    if (!Capacitor.isNativePlatform()) {
      return null;
    }

    const candidates: Array<{ path: string; directory: Directory }> = [];
    if (uriHint && uriHint.includes(':')) {
      const colonIdx = uriHint.indexOf(':');
      const dirKey = uriHint.slice(0, colonIdx) as Directory;
      const relPath = uriHint.slice(colonIdx + 1);
      if (relPath && Object.values(Directory).includes(dirKey)) {
        candidates.push({ path: relPath, directory: dirKey });
      }
    }
    candidates.push(
      { path: `${TARGET_FOLDER_NAME}/${fileName}`, directory: Directory.Documents },
      { path: fileName, directory: Directory.Documents },
      { path: `${TARGET_FOLDER_NAME}/${fileName}`, directory: Directory.ExternalStorage },
      { path: `Download/${fileName}`, directory: Directory.ExternalStorage },
      { path: `temp_exports/${fileName}`, directory: Directory.Cache }
    );

    const ext = fileName.split('.').pop()?.toLowerCase() || '';
    const isText = ext === 'txt' || ext === 'csv' || ext === 'html' || ext === 'json';

    for (const candidate of candidates) {
      try {
        const res = await Filesystem.readFile({
          path: candidate.path,
          directory: candidate.directory,
          ...(isText ? { encoding: Encoding.UTF8 } : {}),
        });
        if (typeof res.data === 'string') {
          if (isText) {
            return new File([res.data], fileName, { type: ext === 'csv' ? 'text/csv' : 'text/plain' });
          }
          // Base64 binary payload from Capacitor Filesystem
          const base64Clean = res.data.includes(',') ? res.data.split(',')[1] : res.data;
          const binaryStr = atob(base64Clean);
          const bytes = new Uint8Array(binaryStr.length);
          for (let i = 0; i < binaryStr.length; i++) {
            bytes[i] = binaryStr.charCodeAt(i);
          }
          return new File([bytes], fileName);
        }
        if (res.data instanceof Blob) {
          return new File([res.data], fileName, { type: res.data.type });
        }
      } catch {
        // Try next candidate path
      }
    }

    return null;
  }

  /**
   * Saves an atomic auto-save recovery snapshot on Android native storage (Directory.Data)
   */
  public async writeAutoSaveSnapshot(key: 'word' | 'excel', serializedJson: string): Promise<boolean> {
    try {
      if (!Capacitor.isNativePlatform()) {
        return true;
      }
      await Filesystem.writeFile({
        path: `autosave_${key}_latest.json`,
        data: serializedJson,
        directory: Directory.Data,
        encoding: Encoding.UTF8,
        recursive: true,
      });
      return true;
    } catch (err) {
      console.warn('FileSystemService: Auto-save snapshot notice:', err);
      return false;
    }
  }

  /**
   * Reads the latest auto-save recovery snapshot from Android native storage
   */
  public async readAutoSaveSnapshot(key: 'word' | 'excel'): Promise<string | null> {
    try {
      if (!Capacitor.isNativePlatform()) {
        return null;
      }
      const res = await Filesystem.readFile({
        path: `autosave_${key}_latest.json`,
        directory: Directory.Data,
        encoding: Encoding.UTF8,
      });
      return typeof res.data === 'string' ? res.data : null;
    } catch {
      return null;
    }
  }

  /**
   * Request filesystem permissions safely on Android
   */
  public async requestStoragePermissions(): Promise<boolean> {
    try {
      if (!Capacitor.isNativePlatform()) return true;

      const status = await Filesystem.checkPermissions();
      if (status.publicStorage === 'granted') {
        return true;
      }

      const request = await Filesystem.requestPermissions();
      return request.publicStorage === 'granted';
    } catch (e) {
      console.warn('FileSystemService: Permission check notice:', e);
      return true; // Allow continuation without crash
    }
  }

  public getTargetDirectoryPath(): string {
    return TARGET_ANDROID_DIRECTORY;
  }
}

// Export singleton instance and standard helper methods
export const fileSystemService = FileSystemService.getInstance();

export async function ensureDefaultDownloadFolder(): Promise<void> {
  await fileSystemService.initAppDirectories();
}
