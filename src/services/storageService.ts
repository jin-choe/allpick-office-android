import type { DocKind, OpenedDocument, RecentDocumentMeta } from '../types/document';

const DB_NAME = 'allpick-office-db';
const DB_VERSION = 1;
const STORE_NAME = 'documents';

interface StoredRecord {
  id: string;
  name: string;
  kind: DocKind;
  data: ArrayBuffer;
  updatedAt: number;
  size: number;
}

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        const store = db.createObjectStore(STORE_NAME, { keyPath: 'id' });
        store.createIndex('updatedAt', 'updatedAt', { unique: false });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function saveDocumentToDb(doc: OpenedDocument): Promise<void> {
  const db = await openDb();
  const buffer = doc.data.buffer.slice(
    doc.data.byteOffset,
    doc.data.byteOffset + doc.data.byteLength,
  ) as ArrayBuffer;

  const record: StoredRecord = {
    id: doc.id,
    name: doc.name,
    kind: doc.kind,
    data: buffer,
    updatedAt: doc.updatedAt,
    size: doc.data.byteLength,
  };

  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).put(record);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
  db.close();
}

export async function loadDocumentFromDb(id: string): Promise<OpenedDocument | null> {
  const db = await openDb();
  const record = await new Promise<StoredRecord | undefined>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readonly');
    const req = tx.objectStore(STORE_NAME).get(id);
    req.onsuccess = () => resolve(req.result as StoredRecord | undefined);
    req.onerror = () => reject(req.error);
  });
  db.close();
  if (!record) return null;
  return {
    id: record.id,
    name: record.name,
    kind: record.kind,
    data: new Uint8Array(record.data),
    updatedAt: record.updatedAt,
    size: record.size,
  };
}

export async function listRecentDocuments(): Promise<RecentDocumentMeta[]> {
  const db = await openDb();
  const records = await new Promise<StoredRecord[]>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readonly');
    const req = tx.objectStore(STORE_NAME).getAll();
    req.onsuccess = () => resolve((req.result as StoredRecord[]) ?? []);
    req.onerror = () => reject(req.error);
  });
  db.close();
  return records
    .map((r) => ({
      id: r.id,
      name: r.name,
      kind: r.kind,
      updatedAt: r.updatedAt,
      size: r.size,
    }))
    .sort((a, b) => b.updatedAt - a.updatedAt);
}

export async function deleteDocumentFromDb(id: string): Promise<void> {
  const db = await openDb();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).delete(id);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
  db.close();
}
