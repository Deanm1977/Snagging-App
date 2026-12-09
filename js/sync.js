// Shares projects, snags and photos with the team through SharePoint.
//
// In the SharePoint site the app keeps:
//   - a "Snag Projects" list (one row per project)
//   - a "Snags" list (one row per snag, readable in SharePoint or Excel)
//   - a "Snag Photos" library (photos in a folder per project and snag)
//
// Everything is saved on the phone first, so the app works with no signal. Changes
// are sent when there is signal, and other people's changes are fetched. If two
// people change the same snag, the most recent change wins.
import * as db from './db.js';
import { CONFIG } from './config.js';
import { getToken, currentUser, NeedsSignIn } from './auth.js';

const GRAPH = 'https://graph.microsoft.com/v1.0';
export const events = new EventTarget();
export const state = { status: 'idle', lastSync: null, pending: 0, message: '' };

const text = (name, displayName, multi = false) => ({
  name, displayName,
  text: multi ? { allowMultipleLines: true, textType: 'plain', linesForEditing: 6 } : {},
});
const LISTS = {
  projects: {
    displayName: 'Snag Projects',
    columns: [
      text('AppId', 'App ID'), text('Client', 'Client'), text('SiteAddress', 'Address'), text('ProcoreProjectId', 'Procore project ID'),
      text('UpdatedAt', 'Updated at'), text('UpdatedBy', 'Updated by'), { name: 'IsDeleted', displayName: 'Deleted', boolean: {} },
      text('AppData', 'App data', true),
    ],
  },
  snags: {
    displayName: 'Snags',
    columns: [
      text('AppId', 'App ID'), text('ProjectAppId', 'Project app ID'), text('ProjectName', 'Project'),
      { name: 'SnagRef', displayName: 'Ref', number: {} }, text('ClientRef', 'Client ref'),
      text('Details', 'Notes', true), text('Location', 'Location'), text('Trade', 'Trade'), text('SnagPriority', 'Priority'),
      text('SnagStatus', 'Status'), text('AssignedTo', 'Assigned to'), text('DueDate', 'Due date'),
      text('ClosedAt', 'Closed at'), text('ClosedBy', 'Closed by'), text('CloseNote', 'Close-out note', true),
      { name: 'PhotoCount', displayName: 'Photos', number: {} },
      text('UpdatedAt', 'Updated at'), text('UpdatedBy', 'Updated by'), { name: 'IsDeleted', displayName: 'Deleted', boolean: {} },
      text('AppData', 'App data', true),
    ],
  },
};
const PHOTO_LIBRARY = 'Snag Photos';

function setState(patch) {
  Object.assign(state, patch);
  events.dispatchEvent(new Event('status'));
}

async function graph(method, path, { body, headers = {}, raw = false, allow404 = false } = {}) {
  const token = await getToken();
  const isBlob = body instanceof Blob;
  for (let attempt = 0; attempt < 3; attempt++) {
    const res = await fetch(path.startsWith('http') ? path : GRAPH + path, {
      method,
      headers: {
        Authorization: 'Bearer ' + token,
        ...(body && !isBlob ? { 'Content-Type': 'application/json' } : {}),
        ...(isBlob ? { 'Content-Type': body.type || 'image/jpeg' } : {}),
        ...headers,
      },
      body: body ? (isBlob ? body : JSON.stringify(body)) : undefined,
    });
    if (res.status === 429 || res.status === 503) {
      const wait = Number(res.headers.get('Retry-After')) || 2 ** attempt;
      await new Promise((r) => setTimeout(r, Math.min(wait, 30) * 1000));
      continue;
    }
    if (allow404 && res.status === 404) return null;
    if (!res.ok) {
      let msg = `${res.status}`;
      try {
        msg += ' ' + ((await res.json()).error?.message || '');
      } catch {}
      const err = new Error('SharePoint: ' + msg);
      err.status = res.status;
      throw err;
    }
    if (raw) return res;
    return res.status === 204 ? null : res.json();
  }
  throw new Error('SharePoint is busy, will try again shortly');
}

async function getAllPages(path) {
  const out = [];
  let next = path;
  while (next) {
    const page = await graph('GET', next);
    out.push(...page.value);
    next = page['@odata.nextLink'] || null;
  }
  return out;
}

// ---------- one-time setup of the SharePoint site ----------

let ids = null;

async function ensureSetup() {
  if (ids) return ids;
  const cached = await db.getSetting('spIds');
  if (cached?.siteUrl === CONFIG.siteUrl) return (ids = cached);

  const u = new URL(CONFIG.siteUrl);
  const sitePath = u.pathname.replace(/\/+$/, '');
  const site = await graph('GET', sitePath ? `/sites/${u.hostname}:${sitePath}` : `/sites/${u.hostname}`);
  const lists = await getAllPages(`/sites/${site.id}/lists?$select=id,displayName`);
  const find = (name) => lists.find((l) => l.displayName === name);

  const result = { siteUrl: CONFIG.siteUrl, siteId: site.id };
  for (const [key, def] of Object.entries(LISTS)) {
    let list = find(def.displayName);
    if (!list) {
      list = await graph('POST', `/sites/${site.id}/lists`, {
        body: { displayName: def.displayName, columns: def.columns, list: { template: 'genericList' } },
      });
    }
    result[key] = list.id;
  }
  let lib = find(PHOTO_LIBRARY);
  if (!lib) {
    lib = await graph('POST', `/sites/${site.id}/lists`, { body: { displayName: PHOTO_LIBRARY, list: { template: 'documentLibrary' } } });
  }
  const drive = await graph('GET', `/sites/${site.id}/lists/${lib.id}/drive?$select=id`);
  result.driveId = drive.id;
  await db.setSetting('spIds', result);
  return (ids = result);
}

// ---------- converting records ----------

function appData(rec) {
  const { _dirty, spItemId, deleted, blob, ...rest } = rec;
  return JSON.stringify(rest);
}

function projectFields(p) {
  return {
    Title: p.name || '(no name)', AppId: p.id, Client: p.client || '', SiteAddress: p.address || '',
    ProcoreProjectId: p.procoreProjectId || '', UpdatedAt: p.updatedAt, UpdatedBy: currentUser()?.name || '',
    IsDeleted: !!p.deleted, AppData: appData(p),
  };
}

async function snagFields(s) {
  const project = await db.get('projects', s.projectId, { includeDeleted: true });
  return {
    Title: s.title || '(no title)', AppId: s.id, ProjectAppId: s.projectId, ProjectName: project?.name || '',
    SnagRef: Number(s.ref) || 0, ClientRef: s.clientRef || '', Details: s.description || '', Location: s.location || '',
    Trade: s.trade || '', SnagPriority: s.priority || '', SnagStatus: s.status || '', AssignedTo: s.assignee || '',
    DueDate: s.dueDate || '', ClosedAt: s.closedAt || '', ClosedBy: s.closedBy || '', CloseNote: s.closeNote || '',
    PhotoCount: s.photoIds?.length || 0, UpdatedAt: s.updatedAt, UpdatedBy: currentUser()?.name || '',
    IsDeleted: !!s.deleted, AppData: appData(s),
  };
}

function photoPath(projectId, snagId, photoId) {
  return `${encodeURIComponent(projectId)}/${encodeURIComponent(snagId)}/${encodeURIComponent(photoId)}.jpg`;
}

// ---------- pull ----------

async function pull(store, listId) {
  const items = await getAllPages(`/sites/${ids.siteId}/lists/${listId}/items?$expand=fields($select=AppId,AppData,UpdatedAt,IsDeleted)&$select=id&$top=500`);
  const seen = new Set();
  let changed = 0;
  for (const item of items) {
    const f = item.fields || {};
    if (!f.AppId) continue;
    seen.add(f.AppId);
    const local = await db.get(store, f.AppId, { includeDeleted: true });
    const remoteNewer = !local || (f.UpdatedAt || '') > (local.updatedAt || '');
    if (f.IsDeleted) {
      if (local && !local.deleted && (!local._dirty || remoteNewer)) {
        await db.del(store, f.AppId, { fromSync: true });
        changed++;
      }
      continue;
    }
    if (local && local._dirty && !remoteNewer) {
      if (!local.spItemId) await db.markSynced(store, local.id, null, { spItemId: item.id });
      continue;
    }
    if (!local || local.updatedAt !== f.UpdatedAt) {
      let data;
      try {
        data = JSON.parse(f.AppData);
      } catch {
        continue;
      }
      await db.put(store, { ...data, spItemId: item.id }, { fromSync: true });
      changed++;
    }
  }
  // Rows removed straight from SharePoint: remove them here too.
  for (const local of await db.getAll(store, { includeDeleted: true })) {
    if (local.spItemId && !seen.has(local.id) && !local._dirty) {
      await db.del(store, local.id, { fromSync: true });
      changed++;
    }
  }
  return changed;
}

// ---------- push ----------

async function pushPhotos() {
  for (const ph of await db.getDirty('photos')) {
    const snag = await db.get('snags', ph.snagId, { includeDeleted: true });
    const projectId = ph.projectId || snag?.projectId;
    if (!projectId) continue;
    const path = `/drives/${ids.driveId}/root:/${photoPath(projectId, ph.snagId, ph.id)}`;
    if (ph.deleted) {
      await graph('DELETE', path, { allow404: true });
    } else if (ph.blob) {
      await graph('PUT', `${path}:/content`, { body: ph.blob });
    }
    await db.markSynced('photos', ph.id, ph.updatedAt, { uploaded: true });
  }
}

async function pushRecords(store, listId, toFields) {
  for (let rec of await db.getDirty(store)) {
    if (store === 'snags' && !rec.spItemId && !rec.deleted) rec = await fixRefClash(rec);
    const fields = await toFields(rec);
    let spItemId = rec.spItemId;
    if (spItemId) {
      const r = await graph('PATCH', `/sites/${ids.siteId}/lists/${listId}/items/${spItemId}/fields`, { body: fields, allow404: true });
      if (r === null) spItemId = null; // removed from SharePoint meanwhile: add it again
    }
    if (!spItemId && rec.deleted) {
      await db.markSynced(store, rec.id, rec.updatedAt);
      continue;
    }
    if (!spItemId) {
      const created = await graph('POST', `/sites/${ids.siteId}/lists/${listId}/items`, { body: { fields } });
      spItemId = created.id;
    }
    await db.markSynced(store, rec.id, rec.updatedAt, { spItemId });
  }
}

// Two people adding snags offline can both pick the next number.
// The second one to sync gets renumbered so refs stay unique.
async function fixRefClash(s) {
  const others = (await db.getByIndex('snags', 'projectId', s.projectId)).filter((x) => x.id !== s.id && x.spItemId);
  if (!others.some((x) => Number(x.ref) === Number(s.ref))) return s;
  const all = await db.getByIndex('snags', 'projectId', s.projectId);
  const newRef = all.reduce((m, x) => Math.max(m, Number(x.ref) || 0), 0) + 1;
  const now = new Date().toISOString();
  const updated = { ...s, ref: newRef, history: [...(s.history || []), { at: now, text: `Renumbered from #${s.ref} (number already used)` }] };
  await db.put('snags', updated);
  return db.get('snags', s.id);
}

// ---------- photos from other people ----------

const fetching = new Map();

export function fetchPhoto(photoId, snag) {
  if (fetching.has(photoId)) return fetching.get(photoId);
  const p = (async () => {
    await ensureSetup();
    const res = await graph('GET', `/drives/${ids.driveId}/root:/${photoPath(snag.projectId, snag.id, photoId)}:/content`, { raw: true, allow404: true });
    if (!res) return null;
    const blob = await res.blob();
    const kind = snag.afterPhotoIds?.includes(photoId) ? 'after' : 'before';
    const rec = { id: photoId, snagId: snag.id, projectId: snag.projectId, kind, blob, uploaded: true, createdAt: snag.updatedAt };
    await db.put('photos', rec, { fromSync: true });
    return db.get('photos', photoId);
  })().catch((e) => {
    console.warn('Photo download failed', e);
    return null;
  }).finally(() => fetching.delete(photoId));
  fetching.set(photoId, p);
  return p;
}

// Downloads photos of open snags so they can be seen on site without signal.
async function prefetchPhotos() {
  const snags = (await db.getAll('snags')).filter((s) => s.status !== 'Closed');
  for (const s of snags) {
    for (const pid of s.photoIds || []) {
      if (!(await db.get('photos', pid))) await fetchPhoto(pid, s);
    }
  }
}

// ---------- running a sync ----------

let running = null;
let again = false;

async function countPending() {
  const n = (await db.getDirty('projects')).length + (await db.getDirty('snags')).length + (await db.getDirty('photos')).length;
  return n;
}

export function syncNow() {
  if (running) {
    again = true;
    return running;
  }
  running = (async () => {
    do {
      again = false;
      await runOnce();
    } while (again);
  })().finally(() => {
    running = null;
  });
  return running;
}

async function runOnce() {
  if (!navigator.onLine) {
    setState({ status: 'offline', pending: await countPending() });
    return;
  }
  setState({ status: 'syncing', message: '' });
  try {
    await ensureSetup();
    await pushPhotos();
    // Pull first so a newer change from someone else isn't overwritten.
    let changed = await pull('projects', ids.projects);
    changed += await pull('snags', ids.snags);
    await pushRecords('projects', ids.projects, projectFields);
    await pushRecords('snags', ids.snags, snagFields);
    setState({ status: 'ok', lastSync: new Date(), pending: await countPending() });
    if (changed) events.dispatchEvent(new Event('remote-change'));
    prefetchPhotos().catch(() => {});
  } catch (e) {
    console.warn('Sync failed', e);
    const pending = await countPending();
    if (e instanceof NeedsSignIn) setState({ status: 'signin', pending, message: 'Please sign in again to sync.' });
    else if (e.status === 403 || e.status === 401) setState({ status: 'error', pending, message: 'No access to the SharePoint site. Ask the office to add you as a member.' });
    else if (!navigator.onLine || e instanceof TypeError) setState({ status: 'offline', pending });
    else setState({ status: 'error', pending, message: e.message });
  }
}

let timer = null;
export function scheduleSync(ms = 3000) {
  clearTimeout(timer);
  timer = setTimeout(syncNow, ms);
}

// Snags logged before team mode was switched on have never been sent: queue them once.
async function queueExistingData() {
  if (await db.getSetting('teamMigrated')) return;
  for (const store of ['projects', 'snags', 'photos']) {
    for (const rec of await db.getAll(store)) {
      if (!rec.spItemId && !rec.uploaded && rec._dirty === undefined) await db.put(store, rec);
    }
  }
  await db.setSetting('teamMigrated', true);
}

export async function startSync() {
  await queueExistingData();
  db.changes.addEventListener('change', async () => {
    setState({ pending: await countPending() });
    scheduleSync();
  });
  window.addEventListener('online', () => scheduleSync(500));
  window.addEventListener('offline', () => setState({ status: 'offline' }));
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible') scheduleSync(500);
  });
  setInterval(() => {
    if (document.visibilityState === 'visible') syncNow();
  }, 60000);
  syncNow();
}
