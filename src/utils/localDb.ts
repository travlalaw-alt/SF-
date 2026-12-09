import {deflateSync, inflateSync} from 'fflate';
import type {CellValue, ColumnKind, ParsedSheetView} from './excelParser';

const DB_NAME = 'istifsar-local-files';
const DB_VERSION = 3;
const STORE_NAME = 'savedFiles';
const CHUNK_STORE_NAME = 'fileChunks';
const PARSED_CHUNK_STORE_NAME = 'parsedChunks';
const CURRENT_KEY = 'current';
const SAVE_CHUNK_SIZE = 4 * 1024 * 1024;
const PARSED_ROWS_PER_CHUNK = 25000;

export interface StoredFileRecord {
  blob: Blob | null;
  name: string;
  type: string;
  lastModified: number;
  cachedView: ParsedSheetView | null;
}

interface StoredMetaRecord {
  name: string;
  type: string;
  lastModified: number;
  size?: number;
  chunkCount?: number;
  parsedChunkCount?: number;
  parsedHeader?: {
    sheetName: string;
    sheetNames: string[];
    headers: string[];
    headerKinds: ColumnKind[];
    totalRows: number;
  };
  blob?: Blob;
  cachedView: ParsedSheetView | null;
}

function openDatabase(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (!('indexedDB' in window)) {
      reject(new Error('التخزين المحلي غير متاح في هذا المتصفح.'));
      return;
    }
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
      if (!db.objectStoreNames.contains(CHUNK_STORE_NAME)) {
        db.createObjectStore(CHUNK_STORE_NAME);
      }
      if (!db.objectStoreNames.contains(PARSED_CHUNK_STORE_NAME)) {
        db.createObjectStore(PARSED_CHUNK_STORE_NAME);
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error('تعذر فتح التخزين المحلي.'));
  });
}

async function readBlobSliceBytes(blob: Blob, start: number, end: number): Promise<Uint8Array> {
  const slice = blob.slice(start, end);
  if (typeof slice.arrayBuffer === 'function') {
    try {
      const buf = await slice.arrayBuffer();
      if (buf.byteLength > 0 || end <= start) {
        return new Uint8Array(buf);
      }
    } catch {
      // Fall back to FileReader for iOS File Provider handles
    }
  }
  return new Promise((resolve, reject) => {
    if (typeof FileReader === 'undefined') {
      reject(new Error('تعذرت قراءة أجزاء الملف للحفظ.'));
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      if (reader.result instanceof ArrayBuffer) {
        resolve(new Uint8Array(reader.result));
      } else {
        reject(new Error('تعذر تحويل جزء الملف للحفظ.'));
      }
    };
    reader.onerror = () => reject(reader.error ?? new Error('تعذر قراءة الملف للحفظ.'));
    reader.readAsArrayBuffer(slice);
  });
}

function requestPersistentStorage(): void {
  try {
    if (typeof navigator !== 'undefined' && navigator.storage?.persist) {
      void navigator.storage.persist().catch(() => false);
    }
  } catch {
    // Ignore unsupported storage.persist
  }
}

function runIdbTransaction<T>(
  db: IDBDatabase,
  stores: string[],
  mode: IDBTransactionMode,
  fn: (tx: IDBTransaction) => IDBRequest<T> | void
): Promise<T | undefined> {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(stores, mode);
    let req: IDBRequest<T> | void;
    try {
      req = fn(tx);
    } catch (err) {
      reject(err);
      return;
    }
    tx.oncomplete = () => resolve(req ? req.result : undefined);
    tx.onerror = () => reject(tx.error ?? new Error('فشلت عملية التخزين المحلي.'));
    tx.onabort = () => reject(tx.error ?? new Error('أُلغيت عملية التخزين المحلي.'));
  });
}

function yieldTick(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

export async function saveLocalFile(
  file: Blob & {name?: string; lastModified?: number},
  cachedView: ParsedSheetView | null = null,
  meta?: {name: string; type: string; lastModified: number; storeRawFile?: boolean}
): Promise<void> {
  requestPersistentStorage();

  const name = meta?.name ?? file.name ?? 'excel-file';
  const type = meta?.type ?? file.type ?? 'application/octet-stream';
  const lastModified = meta?.lastModified ?? file.lastModified ?? Date.now();
  const totalSize = file.size;
  const shouldStoreRaw = meta?.storeRawFile ?? (!cachedView || cachedView.sheetNames.length > 1);

  const db = await openDatabase();
  try {
    await runIdbTransaction(
      db,
      [STORE_NAME, CHUNK_STORE_NAME, PARSED_CHUNK_STORE_NAME],
      'readwrite',
      (tx) => {
        tx.objectStore(STORE_NAME).delete(CURRENT_KEY);
        tx.objectStore(CHUNK_STORE_NAME).clear();
        tx.objectStore(PARSED_CHUNK_STORE_NAME).clear();
      }
    );

    let parsedChunkCount = 0;
    let parsedHeader: StoredMetaRecord['parsedHeader'] | undefined;

    if (cachedView) {
      const encoder = new TextEncoder();
      const totalRows = cachedView.rows.length;
      parsedHeader = {
        sheetName: cachedView.sheetName,
        sheetNames: cachedView.sheetNames,
        headers: cachedView.headers,
        headerKinds: cachedView.headerKinds,
        totalRows,
      };

      const numChunks = totalRows === 0 ? 0 : Math.ceil(totalRows / PARSED_ROWS_PER_CHUNK);
      for (let idx = 0; idx < numChunks; idx += 1) {
        const start = idx * PARSED_ROWS_PER_CHUNK;
        const end = Math.min(start + PARSED_ROWS_PER_CHUNK, totalRows);
        const jsonBytes = encoder.encode(JSON.stringify(cachedView.rows.slice(start, end)));
        const compressed = deflateSync(jsonBytes, {level: 1});
        await runIdbTransaction(db, [PARSED_CHUNK_STORE_NAME], 'readwrite', (tx) => {
          tx.objectStore(PARSED_CHUNK_STORE_NAME).put(compressed, `parsed_${idx}`);
        });
        parsedChunkCount += 1;
        await yieldTick();
      }
    }

    let chunkCount = 0;
    if (shouldStoreRaw) {
      try {
        const rawParts = Math.max(1, Math.ceil(totalSize / SAVE_CHUNK_SIZE));
        for (let idx = 0; idx < rawParts; idx += 1) {
          const start = idx * SAVE_CHUNK_SIZE;
          const end = Math.min(start + SAVE_CHUNK_SIZE, totalSize);
          const bytes =
            totalSize === 0 ? new Uint8Array(0) : await readBlobSliceBytes(file, start, end);
          await runIdbTransaction(db, [CHUNK_STORE_NAME], 'readwrite', (tx) => {
            tx.objectStore(CHUNK_STORE_NAME).put(bytes, `chunk_${idx}`);
          });
          chunkCount += 1;
        }
      } catch (rawErr) {
        // If raw file exceeds browser quota but compressed parsedChunks succeeded, clean raw chunks and keep parsed cache
        if (parsedHeader) {
          chunkCount = 0;
          await runIdbTransaction(db, [CHUNK_STORE_NAME], 'readwrite', (tx) => {
            tx.objectStore(CHUNK_STORE_NAME).clear();
          }).catch(() => undefined);
        } else {
          throw rawErr;
        }
      }
    }

    const record: StoredMetaRecord = {
      name,
      type,
      lastModified,
      size: totalSize,
      chunkCount,
      parsedChunkCount,
      parsedHeader,
      cachedView: null,
    };

    await runIdbTransaction(db, [STORE_NAME], 'readwrite', (tx) => {
      tx.objectStore(STORE_NAME).put(record, CURRENT_KEY);
    });
  } finally {
    db.close();
  }
}

export async function loadLocalFile(): Promise<StoredFileRecord | null> {
  const db = await openDatabase();
  try {
    const meta = await runIdbTransaction<StoredMetaRecord | undefined>(
      db,
      [STORE_NAME],
      'readonly',
      (tx) => tx.objectStore(STORE_NAME).get(CURRENT_KEY)
    );
    if (!meta || !meta.name) return null;

    let restoredView: ParsedSheetView | null = meta.cachedView ?? null;

    // Restore compressed parsed row chunks (~0.5-1s even for 200k-300k rows)
    if (!restoredView && meta.parsedHeader) {
      const decoder = new TextDecoder('utf-8');
      const totalRows = meta.parsedHeader.totalRows;
      const rows: CellValue[][] = new Array(totalRows);
      let writeIdx = 0;
      const numChunks = meta.parsedChunkCount ?? 0;

      for (let idx = 0; idx < numChunks; idx += 1) {
        const compressed = await runIdbTransaction<Uint8Array | ArrayBuffer | undefined>(
          db,
          [PARSED_CHUNK_STORE_NAME],
          'readonly',
          (tx) => tx.objectStore(PARSED_CHUNK_STORE_NAME).get(`parsed_${idx}`)
        );
        if (!compressed) {
          restoredView = null;
          break;
        }
        const rawBytes =
          compressed instanceof Uint8Array
            ? new Uint8Array(
                compressed.buffer as ArrayBuffer,
                compressed.byteOffset,
                compressed.byteLength
              )
            : new Uint8Array(compressed);
        const parsedChunk = JSON.parse(decoder.decode(inflateSync(rawBytes))) as CellValue[][];
        for (let r = 0; r < parsedChunk.length; r += 1) {
          rows[writeIdx] = parsedChunk[r];
          writeIdx += 1;
        }
        if (idx % 2 === 1) {
          await yieldTick();
        }
      }

      if (writeIdx === totalRows) {
        restoredView = {
          sheetName: meta.parsedHeader.sheetName,
          sheetNames: meta.parsedHeader.sheetNames,
          headers: meta.parsedHeader.headers,
          headerKinds: meta.parsedHeader.headerKinds,
          rows,
        };
      }
    }

    let restoredBlob: Blob | null = null;

    if (typeof meta.chunkCount === 'number' && meta.chunkCount > 0) {
      // If we already restored cachedView, only load raw blob when multi-sheet switching may need it
      if (!restoredView || (meta.parsedHeader?.sheetNames.length ?? 1) > 1) {
        const parts: BlobPart[] = new Array<BlobPart>(meta.chunkCount);
        let ok = true;
        for (let idx = 0; idx < meta.chunkCount; idx += 1) {
          const chunkData = await runIdbTransaction<Uint8Array | ArrayBuffer | undefined>(
            db,
            [CHUNK_STORE_NAME],
            'readonly',
            (tx) => tx.objectStore(CHUNK_STORE_NAME).get(`chunk_${idx}`)
          );
          if (!chunkData) {
            ok = false;
            break;
          }
          parts[idx] =
            chunkData instanceof Uint8Array
              ? new Uint8Array(
                  chunkData.buffer as ArrayBuffer,
                  chunkData.byteOffset,
                  chunkData.byteLength
                )
              : new Uint8Array(chunkData);
        }
        if (ok) {
          const blob = new Blob(parts, {type: meta.type || 'application/octet-stream'});
          if (blob.size > 0 || (meta.size ?? 0) === 0) {
            restoredBlob = blob;
          }
        }
      }
    } else if (meta.blob && !restoredView) {
      // Legacy single-blob fallback
      try {
        if (meta.blob.size > 0) {
          await readBlobSliceBytes(meta.blob, 0, 1);
        }
        restoredBlob = meta.blob;
      } catch {
        restoredBlob = null;
      }
    }

    if (!restoredView && !restoredBlob) {
      return null;
    }

    return {
      blob: restoredBlob,
      name: meta.name,
      type: meta.type || 'application/octet-stream',
      lastModified: meta.lastModified || Date.now(),
      cachedView: restoredView,
    };
  } finally {
    db.close();
  }
}

export async function getSavedLocalFileName(): Promise<string | null> {
  const db = await openDatabase();
  try {
    const meta = await runIdbTransaction<StoredMetaRecord | undefined>(
      db,
      [STORE_NAME],
      'readonly',
      (tx) => tx.objectStore(STORE_NAME).get(CURRENT_KEY)
    );
    return meta?.name ?? null;
  } catch {
    return null;
  } finally {
    db.close();
  }
}

export async function clearLocalFile(): Promise<void> {
  const db = await openDatabase();
  try {
    await runIdbTransaction(
      db,
      [STORE_NAME, CHUNK_STORE_NAME, PARSED_CHUNK_STORE_NAME],
      'readwrite',
      (tx) => {
        tx.objectStore(STORE_NAME).delete(CURRENT_KEY);
        tx.objectStore(CHUNK_STORE_NAME).clear();
        tx.objectStore(PARSED_CHUNK_STORE_NAME).clear();
      }
    );
  } finally {
    db.close();
  }
}
