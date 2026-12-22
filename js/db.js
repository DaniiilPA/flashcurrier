// IndexedDB persistence layer for FlashCourier (with in-memory fallback)

const DB_NAME = 'flashcourier_db';
const DB_VERSION = 1;
const STORE_ITEMS = 'items';
const STORE_META = 'meta';

let dbPromise = null;
let usingMemoryFallback = false;
const memoryItems = new Map();
const memoryMeta = new Map();

export function isUsingMemoryFallback() {
  return usingMemoryFallback;
}

export function openDB() {
  if (dbPromise) return dbPromise;

  dbPromise = new Promise((resolve) => {
    if (typeof indexedDB === 'undefined') {
      usingMemoryFallback = true;
      resolve(null);
      return;
    }

    let settled = false;
    const finish = (db) => {
      if (!settled) {
        settled = true;
        resolve(db);
      }
    };

    try {
      const req = indexedDB.open(DB_NAME, DB_VERSION);

      req.onupgradeneeded = (event) => {
        const db = event.target.result;
        if (!db.objectStoreNames.contains(STORE_ITEMS)) {
          db.createObjectStore(STORE_ITEMS, { keyPath: 'id' });
        }
        if (!db.objectStoreNames.contains(STORE_META)) {
          db.createObjectStore(STORE_META, { keyPath: 'key' });
        }
      };

      req.onsuccess = () => {
        const db = req.result;
        db.onversionchange = () => {
          db.close();
          dbPromise = null;
        };
        finish(db);
      };

      req.onerror = () => {
        usingMemoryFallback = true;
        finish(null);
      };

      req.onblocked = () => {
        usingMemoryFallback = true;
        finish(null);
      };
    } catch {
      usingMemoryFallback = true;
      finish(null);
    }
  });

  return dbPromise;
}

function reqToPromise(req) {
  return new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

function txToPromise(tx) {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error || new Error('IndexedDB transaction failed'));
    tx.onabort = () => reject(tx.error || new Error('IndexedDB transaction aborted'));
  });
}

export async function getAllItems() {
  const db = await openDB();
  if (!db) {
    return Array.from(memoryItems.values());
  }
  const tx = db.transaction(STORE_ITEMS, 'readonly');
  const items = await reqToPromise(tx.objectStore(STORE_ITEMS).getAll());
  return Array.isArray(items) ? items : [];
}

export async function putItem(item) {
  const db = await openDB();
  if (!db) {
    memoryItems.set(item.id, structuredClone ? structuredClone(item) : JSON.parse(JSON.stringify(item)));
    return item;
  }
  const tx = db.transaction(STORE_ITEMS, 'readwrite');
  tx.objectStore(STORE_ITEMS).put(item);
  await txToPromise(tx);
  return item;
}

export async function putItems(items) {
  const db = await openDB();
  if (!db) {
    for (const item of items) {
      memoryItems.set(item.id, structuredClone ? structuredClone(item) : JSON.parse(JSON.stringify(item)));
    }
    return;
  }
  const tx = db.transaction(STORE_ITEMS, 'readwrite');
  const store = tx.objectStore(STORE_ITEMS);
  for (const item of items) {
    store.put(item);
  }
  await txToPromise(tx);
}

export async function deleteItem(id) {
  const db = await openDB();
  if (!db) {
    memoryItems.delete(id);
    return;
  }
  const tx = db.transaction(STORE_ITEMS, 'readwrite');
  tx.objectStore(STORE_ITEMS).delete(id);
  await txToPromise(tx);
}

export async function clearItems() {
  const db = await openDB();
  if (!db) {
    memoryItems.clear();
    return;
  }
  const tx = db.transaction(STORE_ITEMS, 'readwrite');
  tx.objectStore(STORE_ITEMS).clear();
  await txToPromise(tx);
}

export async function replaceAllItems(items) {
  const db = await openDB();
  if (!db) {
    memoryItems.clear();
    for (const item of items) {
      memoryItems.set(item.id, structuredClone ? structuredClone(item) : JSON.parse(JSON.stringify(item)));
    }
    return;
  }
  const tx = db.transaction(STORE_ITEMS, 'readwrite');
  const store = tx.objectStore(STORE_ITEMS);
  store.clear();
  for (const item of items) {
    store.put(item);
  }
  await txToPromise(tx);
}

export async function getMeta(key, defaultValue = undefined) {
  const db = await openDB();
  if (!db) {
    return memoryMeta.has(key) ? memoryMeta.get(key) : defaultValue;
  }
  const tx = db.transaction(STORE_META, 'readonly');
  const record = await reqToPromise(tx.objectStore(STORE_META).get(key));
  return record ? record.value : defaultValue;
}

export async function setMeta(key, value) {
  const db = await openDB();
  if (!db) {
    memoryMeta.set(key, value);
    return;
  }
  const tx = db.transaction(STORE_META, 'readwrite');
  tx.objectStore(STORE_META).put({ key, value });
  await txToPromise(tx);
}

export async function getAllMeta() {
  const db = await openDB();
  if (!db) {
    return Object.fromEntries(memoryMeta.entries());
  }
  const tx = db.transaction(STORE_META, 'readonly');
  const rows = await reqToPromise(tx.objectStore(STORE_META).getAll());
  const out = {};
  for (const row of rows || []) {
    out[row.key] = row.value;
  }
  return out;
}

export async function exportBackupData() {
  const [items, meta] = await Promise.all([getAllItems(), getAllMeta()]);
  return {
    app: 'FlashCourier',
    version: 1,
    exportedAt: new Date().toISOString(),
    items,
    meta
  };
}

export async function importBackupData(payload) {
  if (!payload || typeof payload !== 'object' || !Array.isArray(payload.items)) {
    throw new Error('Неверный формат файла бэкапа JSON');
  }
  const validItems = payload.items.filter((it) => it && typeof it === 'object' && typeof it.id === 'string');
  if (validItems.length === 0 && payload.items.length > 0) {
    throw new Error('В бэкапе нет корректных карточек');
  }

  const db = await openDB();
  if (!db) {
    memoryItems.clear();
    for (const item of validItems) memoryItems.set(item.id, item);
    if (payload.meta && typeof payload.meta === 'object') {
      memoryMeta.clear();
      for (const [k, v] of Object.entries(payload.meta)) memoryMeta.set(k, v);
    }
    return { itemsCount: validItems.length };
  }

  const tx = db.transaction([STORE_ITEMS, STORE_META], 'readwrite');
  const itemStore = tx.objectStore(STORE_ITEMS);
  itemStore.clear();
  for (const item of validItems) {
    itemStore.put(item);
  }
  if (payload.meta && typeof payload.meta === 'object') {
    const metaStore = tx.objectStore(STORE_META);
    for (const [key, value] of Object.entries(payload.meta)) {
      metaStore.put({ key, value });
    }
  }
  await txToPromise(tx);
  return { itemsCount: validItems.length };
}
