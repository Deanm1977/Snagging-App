// Local storage for projects, snags and photos (IndexedDB, works offline).
// Falls back to in-memory storage if the browser blocks IndexedDB.

const DB_NAME = 'snagging-app';
const DB_VERSION = 1;
const STORES = ['projects', 'snags', 'photos', 'settings'];

let dbPromise = null;
const memory = Object.fromEntries(STORES.map((s) => [s, new Map()]));
let useMemory = false;

function open() {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve) => {
    let req;
    try {
      req = indexedDB.open(DB_NAME, DB_VERSION);
    } catch (e) {
      useMemory = true;
      return resolve(null);
    }
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains('projects')) db.createObjectStore('projects', { keyPath: 'id' });
      if (!db.objectStoreNames.contains('snags')) {
        const s = db.createObjectStore('snags', { keyPath: 'id' });
        s.createIndex('projectId', 'projectId');
      }
      if (!db.objectStoreNames.contains('photos')) {
        const p = db.createObjectStore('photos', { keyPath: 'id' });
        p.createIndex('snagId', 'snagId');
      }
      if (!db.objectStoreNames.contains('settings')) db.createObjectStore('settings', { keyPath: 'key' });
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => {
      useMemory = true;
      resolve(null);
    };
  });
  return dbPromise;
}

function wrap(req) {
  return new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function tx(store, mode = 'readonly') {
  const db = await open();
  if (!db) return null;
  return db.transaction(store, mode).objectStore(store);
}

export async function isPersistent() {
  await open();
  return !useMemory;
}

export async function getAll(store) {
  const s = await tx(store);
  if (!s) return [...memory[store].values()];
  return wrap(s.getAll());
}

export async function get(store, key) {
  const s = await tx(store);
  if (!s) return memory[store].get(key);
  return wrap(s.get(key));
}

export async function put(store, value) {
  const s = await tx(store, 'readwrite');
  const key = value.id ?? value.key;
  if (!s) {
    memory[store].set(key, value);
    return key;
  }
  return wrap(s.put(value));
}

export async function del(store, key) {
  const s = await tx(store, 'readwrite');
  if (!s) return memory[store].delete(key);
  return wrap(s.delete(key));
}

export async function getByIndex(store, index, value) {
  const s = await tx(store);
  if (!s) return [...memory[store].values()].filter((v) => v[index] === value);
  return wrap(s.index(index).getAll(value));
}

export async function getSetting(key, fallback = null) {
  const row = await get('settings', key);
  return row ? row.value : fallback;
}

export async function setSetting(key, value) {
  return put('settings', { key, value });
}

export function uid() {
  if (crypto.randomUUID) return crypto.randomUUID();
  return 'id-' + Date.now().toString(36) + Math.random().toString(36).slice(2);
}
