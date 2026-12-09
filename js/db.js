// Local storage for projects, snags and photos (IndexedDB, works offline).
// Falls back to in-memory storage if the browser blocks IndexedDB.

const DB_NAME = 'snagging-app';
const DB_VERSION = 1;
const STORES = ['projects', 'snags', 'photos', 'settings'];
// Records in these stores are shared with the team (SharePoint) when sync is on.
// Each local change is marked _dirty until it has been sent, and deletes leave a
// small "deleted" marker so the deletion can be sent too.
const SYNCED = ['projects', 'snags', 'photos'];
export const changes = new EventTarget();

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

const live = (v) => v && !v.deleted;

export async function getAll(store, { includeDeleted = false } = {}) {
  const s = await tx(store);
  const rows = s ? await wrap(s.getAll()) : [...memory[store].values()];
  return includeDeleted ? rows : rows.filter(live);
}

export async function get(store, key, { includeDeleted = false } = {}) {
  const s = await tx(store);
  const row = s ? await wrap(s.get(key)) : memory[store].get(key);
  return includeDeleted || live(row) ? row : undefined;
}

// fromSync: the record came from SharePoint, so it doesn't need sending back.
export async function put(store, value, { fromSync = false } = {}) {
  if (SYNCED.includes(store)) {
    value = { ...value, _dirty: !fromSync };
    if (!fromSync) value.updatedAt = new Date().toISOString();
  }
  const result = await rawPut(store, value);
  if (SYNCED.includes(store) && !fromSync) changes.dispatchEvent(new Event('change'));
  return result;
}

// After sending a record: store its SharePoint details and clear _dirty,
// unless it was edited again while it was being sent.
export async function markSynced(store, id, sentUpdatedAt, extra = {}) {
  const row = await get(store, id, { includeDeleted: true });
  if (!row) return;
  if (row.deleted && row.updatedAt === sentUpdatedAt) return hardDel(store, id);
  const still = row.updatedAt === sentUpdatedAt;
  await rawPut(store, { ...row, ...extra, _dirty: still ? false : row._dirty });
}

export async function getDirty(store) {
  return (await getAll(store, { includeDeleted: true })).filter((r) => r._dirty);
}

async function rawPut(store, value) {
  const s = await tx(store, 'readwrite');
  const key = value.id ?? value.key;
  if (!s) {
    memory[store].set(key, value);
    return key;
  }
  return wrap(s.put(value));
}

export async function del(store, key, { fromSync = false } = {}) {
  if (SYNCED.includes(store) && !fromSync) {
    const row = await get(store, key, { includeDeleted: true });
    if (!row) return;
    // Never synced: nothing to tell the team, just remove it.
    if (!row.spItemId && !row.uploaded) return hardDel(store, key);
    const { blob, ...rest } = row;
    await rawPut(store, { ...rest, deleted: true, _dirty: true, updatedAt: new Date().toISOString() });
    changes.dispatchEvent(new Event('change'));
    return;
  }
  return hardDel(store, key);
}

async function hardDel(store, key) {
  const s = await tx(store, 'readwrite');
  if (!s) return memory[store].delete(key);
  return wrap(s.delete(key));
}

export async function getByIndex(store, index, value, { includeDeleted = false } = {}) {
  const s = await tx(store);
  const rows = s ? await wrap(s.index(index).getAll(value)) : [...memory[store].values()].filter((v) => v[index] === value);
  return includeDeleted ? rows : rows.filter(live);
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
