// Remembers the last template (without its slides) on this device, so its logos and backgrounds
// come back with "use last template". IndexedDB holds files too large for localStorage. Every
// failure is quiet: remembering is a convenience, and callers fall back to colours and fonts.

const DATABASE = 'triobridge-templates',
  STORE = 'templates',
  KEY = 'last';

/** A stored template and the id its remembered theme carries, which ties the two together. */
export interface StoredTemplate {
  id: string;
  bytes: Uint8Array<ArrayBuffer>;
}

function open(): Promise<IDBDatabase | undefined> {
  if (typeof indexedDB === 'undefined') return Promise.resolve(undefined);
  return new Promise((resolve) => {
    try {
      const request = indexedDB.open(DATABASE, 1);
      request.onupgradeneeded = () => request.result.createObjectStore(STORE);
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => resolve(undefined);
    } catch {
      resolve(undefined);
    }
  });
}

/** Stores the template in place of the last one; resolves whether it was stored. */
export async function saveTemplateFile(value: StoredTemplate): Promise<boolean> {
  const db = await open();
  if (!db) return false;
  return new Promise((resolve) => {
    try {
      const transaction = db.transaction(STORE, 'readwrite');
      transaction.objectStore(STORE).put({ id: value.id, bytes: value.bytes }, KEY);
      transaction.oncomplete = () => resolve(true);
      transaction.onerror = transaction.onabort = () => resolve(false);
    } catch {
      resolve(false);
    } finally {
      db.close();
    }
  });
}

/** The stored template, if any. */
export async function loadTemplateFile(): Promise<StoredTemplate | undefined> {
  const db = await open();
  if (!db) return undefined;
  return new Promise((resolve) => {
    try {
      const request = db.transaction(STORE, 'readonly').objectStore(STORE).get(KEY);
      request.onsuccess = () => {
        const value = request.result;
        resolve(
          typeof value?.id === 'string' && value.bytes instanceof Uint8Array
            ? { id: value.id, bytes: new Uint8Array(value.bytes) }
            : undefined,
        );
      };
      request.onerror = () => resolve(undefined);
    } catch {
      resolve(undefined);
    } finally {
      db.close();
    }
  });
}
