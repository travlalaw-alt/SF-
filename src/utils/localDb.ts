import type {ParsedSheetView} from './excelParser';

const DB_NAME = 'istifsar-local-files';
const STORE_NAME = 'savedFiles';
const CURRENT_KEY = 'current';

export interface StoredFileRecord {
  blob: Blob;
  name: string;
  type: string;
  lastModified: number;
  cachedView: ParsedSheetView | null;
}

function openDatabase(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (!('indexedDB' in window)) {
      reject(new Error('التخزين المحلي غير متاح في هذا المتصفح.'));
      return;
    }
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains(STORE_NAME)) {
        request.result.createObjectStore(STORE_NAME);
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error('تعذر فتح التخزين المحلي.'));
  });
}

export async function saveLocalFile(
  file: Blob & {name?: string; lastModified?: number},
  cachedView: ParsedSheetView | null = null,
  meta?: {name: string; type: string; lastModified: number}
): Promise<void> {
  const name = meta?.name ?? file.name ?? 'excel-file';
  const type = meta?.type ?? file.type ?? 'application/octet-stream';
  const lastModified = meta?.lastModified ?? file.lastModified ?? Date.now();

  const writeRecord = async (blobToStore: Blob) => {
    const db = await openDatabase();
    try {
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        tx.objectStore(STORE_NAME).put(
          {
            blob: blobToStore,
            name,
            type,
            lastModified,
            cachedView,
          } satisfies StoredFileRecord,
          CURRENT_KEY
        );
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error ?? new Error('تعذر حفظ الملف.'));
        tx.onabort = () => reject(tx.error ?? new Error('أُلغي حفظ الملف.'));
      });
    } finally {
      db.close();
    }
  };

  try {
    await writeRecord(file);
  } catch (err) {
    // On iOS Safari, File objects picked from iCloud/Files can fail structured cloning into IDB
    if (err instanceof Error && (err.name === 'DataCloneError' || /clone/i.test(err.message))) {
      const buffer = await file.arrayBuffer();
      const detachedBlob = new Blob([buffer], {type});
      await writeRecord(detachedBlob);
      return;
    }
    throw err;
  }
}

export async function loadLocalFile(): Promise<StoredFileRecord | null> {
  const db = await openDatabase();
  try {
    return await new Promise<StoredFileRecord | null>((resolve, reject) => {
      const request = db.transaction(STORE_NAME, 'readonly').objectStore(STORE_NAME).get(CURRENT_KEY);
      request.onsuccess = () => resolve((request.result as StoredFileRecord | undefined) ?? null);
      request.onerror = () => reject(request.error ?? new Error('تعذر استعادة الملف.'));
    });
  } finally {
    db.close();
  }
}

export async function clearLocalFile(): Promise<void> {
  const db = await openDatabase();
  try {
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).delete(CURRENT_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error ?? new Error('تعذر حذف الملف المحفوظ.'));
    });
  } finally {
    db.close();
  }
}
