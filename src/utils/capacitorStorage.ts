import { Capacitor } from '@capacitor/core';
import { Filesystem, Directory } from '@capacitor/filesystem';

export interface FolderItem {
  id: string;
  name: string;
  storage: 'internal' | 'sd';
  path: string;
  fileCount?: number;
  createdAt: string;
  permission?: 'read-write' | 'read-only';
  type?: 'directory' | 'file' | string;
}

const STORAGE_KEY = 'office_app_custom_folders';

export async function getNativeDirectoryList(): Promise<FolderItem[]> {
  const today = new Date().toISOString().split('T')[0];
  const defaultFolders: FolderItem[] = [
    {
      id: 'docs-default',
      name: 'Documents',
      storage: 'internal',
      path: 'Documents',
      fileCount: 0,
      createdAt: today,
      permission: 'read-write',
      type: 'directory',
    },
    {
      id: 'downloads-default',
      name: 'Downloads',
      storage: 'internal',
      path: 'Download',
      fileCount: 0,
      createdAt: today,
      permission: 'read-write',
      type: 'directory',
    },
    {
      id: 'legal-docs',
      name: 'مستندات قانونية ومذكرات',
      storage: 'internal',
      path: 'Documents/Legal',
      fileCount: 0,
      createdAt: today,
      permission: 'read-write',
      type: 'directory',
    },
    {
      id: 'excel-sheets',
      name: 'جداول الميزانيات والحسابات',
      storage: 'internal',
      path: 'Documents/Sheets',
      fileCount: 0,
      createdAt: today,
      permission: 'read-write',
      type: 'directory',
    },
    {
      id: 'download-docs-word-excel',
      name: 'Download documents Word excel',
      storage: 'internal',
      path: '/storage/emulated/0/Download documents Word excel/',
      fileCount: 0,
      createdAt: today,
      permission: 'read-write',
      type: 'directory',
    },
    {
      id: 'sd-archive',
      name: 'أرشيف بطاقة الذاكرة الخارجية',
      storage: 'sd',
      path: 'SDCard/OfficeArchive',
      fileCount: 0,
      createdAt: today,
      permission: 'read-write',
      type: 'directory',
    }
  ];

  const discoveredNative: FolderItem[] = [];

  try {
    // If native, ensure base directories exist and read real native subdirectories in Documents
    if (Capacitor.isNativePlatform()) {
      try {
        await Filesystem.mkdir({
          path: 'Download documents Word excel',
          directory: Directory.ExternalStorage,
          recursive: true
        });
      } catch {
        // ignore already exists
      }
      try {
        await Filesystem.mkdir({
          path: 'Download documents Word excel',
          directory: Directory.Documents,
          recursive: true
        });
      } catch {
        // ignore already exists
      }
      try {
        await Filesystem.mkdir({
          path: 'OfficeSuites',
          directory: Directory.Documents,
          recursive: true
        });
      } catch {
        // ignore already exists
      }

      try {
        const res = await Filesystem.readdir({
          path: '',
          directory: Directory.Documents,
        });
        for (const entry of res.files || []) {
          const entryName = typeof entry === 'string' ? entry : entry.name;
          const entryType = typeof entry === 'string' ? 'directory' : entry.type;
          if (!entryName || entryType !== 'directory') continue;
          if (!defaultFolders.some((d) => d.name === entryName)) {
            discoveredNative.push({
              id: `native_dir_${entryName}`,
              name: entryName,
              storage: 'internal',
              path: `Documents/${entryName}`,
              fileCount: 0,
              createdAt: today,
              permission: 'read-write',
              type: 'directory',
            });
          }
        }
      } catch {
        // Scoped storage directory read fallback
      }
    }

    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      const parsed: FolderItem[] = JSON.parse(saved);
      const normalizedParsed = (Array.isArray(parsed) ? parsed : []).map((f) => ({
        ...f,
        type: f.type || 'directory',
      }));
      const seenNames = new Set<string>();
      const merged: FolderItem[] = [];
      for (const item of [...discoveredNative, ...defaultFolders, ...normalizedParsed]) {
        if (!item?.name) continue;
        const key = `${item.storage || 'internal'}::${item.name}`;
        if (!seenNames.has(key)) {
          seenNames.add(key);
          merged.push(item);
        }
      }
      return merged;
    }
  } catch (err) {
    console.warn('Error reading directory list:', err);
  }

  return [...discoveredNative, ...defaultFolders];
}

export async function createNativDirectory(folderName: string, storage: 'internal' | 'sd' = 'internal'): Promise<boolean> {
  try {
    const cleanName = folderName.trim();
    if (!cleanName) return false;

    if (Capacitor.isNativePlatform()) {
      try {
        await Filesystem.mkdir({
          path: cleanName,
          directory: storage === 'sd' ? Directory.ExternalStorage : Directory.Documents,
          recursive: true
        });
      } catch (nativeErr) {
        console.warn('Native mkdir error (may already exist):', nativeErr);
      }
    }

    // Persist to local custom list
    const newFolder: FolderItem = {
      id: 'folder-' + Date.now(),
      name: cleanName,
      storage,
      path: storage === 'sd' ? `SDCard/${cleanName}` : `Documents/${cleanName}`,
      fileCount: 0,
      createdAt: new Date().toISOString().split('T')[0],
      permission: 'read-write',
      type: 'directory',
    };

    const saved = localStorage.getItem(STORAGE_KEY);
    const existing: FolderItem[] = saved ? JSON.parse(saved) : [];
    existing.push(newFolder);
    localStorage.setItem(STORAGE_KEY, JSON.stringify(existing));

    return true;
  } catch (err) {
    console.error('Failed to create directory:', err);
    return false;
  }
}

export async function deleteNativeDirectory(folderName: string, storage: 'internal' | 'sd' = 'internal'): Promise<boolean> {
  const cleanName = folderName.trim();
  if (!cleanName) return false;

  if (Capacitor.isNativePlatform()) {
    try {
      await Filesystem.rmdir({
        path: cleanName,
        directory: storage === 'sd' ? Directory.ExternalStorage : Directory.Documents,
        recursive: true,
      });
    } catch {
      // Ignore if directory doesn't exist natively
    }
  }

  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      const existing: FolderItem[] = JSON.parse(saved);
      const filtered = existing.filter((f) => f.name !== cleanName);
      localStorage.setItem(STORAGE_KEY, JSON.stringify(filtered));
    }
  } catch {}
  return true;
}

export async function renameNativeDirectory(
  oldName: string,
  newName: string,
  storage: 'internal' | 'sd' = 'internal'
): Promise<boolean> {
  const cleanOld = oldName.trim();
  const cleanNew = newName.trim();
  if (!cleanOld || !cleanNew || cleanOld === cleanNew) return false;

  if (Capacitor.isNativePlatform()) {
    const dir = storage === 'sd' ? Directory.ExternalStorage : Directory.Documents;
    try {
      await Filesystem.rename({
        from: cleanOld,
        to: cleanNew,
        directory: dir,
        toDirectory: dir,
      });
    } catch {
      try {
        await Filesystem.mkdir({ path: cleanNew, directory: dir, recursive: true });
      } catch {}
    }
  }

  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      const existing: FolderItem[] = JSON.parse(saved);
      const updated = existing.map((f) =>
        f.name === cleanOld
          ? {
              ...f,
              name: cleanNew,
              path: storage === 'sd' ? `SDCard/${cleanNew}` : `Documents/${cleanNew}`,
            }
          : f
      );
      localStorage.setItem(STORAGE_KEY, JSON.stringify(updated));
    }
  } catch {}
  return true;
}
