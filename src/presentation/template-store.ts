// Remembers the last template (without its slides) on this device, so its logos and backgrounds
// come back with "use last template". IndexedDB holds files too large for localStorage. Every
// failure is quiet: remembering is a convenience, and callers fall back to colours and fonts.

const DATABASE = 'triobridge-templates',
  STORE = 'templates',
  KEY = 'last';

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

/** Stores the template's bytes; resolves whether it was stored. */
export async function saveTemplateFile(bytes: Uint8Array): Promise<boolean> {
  const db = await open();
  if (!db) return false;
  return new Promise((resolve) => {
    try {
      const transaction = db.transaction(STORE, 'readwrite');
      transaction.objectStore(STORE).put(bytes, KEY);
      transaction.oncomplete = () => resolve(true);
      transaction.onerror = transaction.onabort = () => resolve(false);
    } catch {
      resolve(false);
    } finally {
      db.close();
    }
  });
}

/** The stored template's bytes, if any. */
export async function loadTemplateFile(): Promise<Uint8Array<ArrayBuffer> | undefined> {
  const db = await open();
  if (!db) return undefined;
  return new Promise((resolve) => {
    try {
      const request = db.transaction(STORE, 'readonly').objectStore(STORE).get(KEY);
      request.onsuccess = () =>
        resolve(request.result instanceof Uint8Array ? new Uint8Array(request.result) : undefined);
      request.onerror = () => resolve(undefined);
    } catch {
      resolve(undefined);
    } finally {
      db.close();
    }
  });
}
