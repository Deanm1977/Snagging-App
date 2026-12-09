import * as db from './db.js';
import { fileToRows, detectColumns, rowsToSnags } from './importer.js';
import { teamMode } from './config.js';
import * as auth from './auth.js';
import * as sync from './sync.js';

const STATUSES = ['Open', 'In progress', 'Ready for inspection', 'Closed'];
const PRIORITIES = ['High', 'Medium', 'Low'];
const DEFAULT_TRADES = ['Electrical', 'Fire alarm', 'Data / comms', 'Emergency lighting', 'Security / access', 'Mechanical', 'Plumbing', 'Drylining', 'Decorating', 'Ceilings', 'Flooring', 'Joinery', 'Other'];

const app = document.getElementById('app');
const titleEl = document.getElementById('title');
const backBtn = document.getElementById('back');
const objectUrls = [];

// ---------- helpers ----------

function h(tag, attrs = {}, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v === false || v == null) continue;
    if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k === 'class') el.className = v;
    else if (k === 'html') el.innerHTML = v;
    else if (k === 'value') el.value = v;
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const c of children.flat()) {
    if (c == null || c === false) continue;
    el.append(c instanceof Node ? c : document.createTextNode(String(c)));
  }
  return el;
}

function url(blob) {
  const u = URL.createObjectURL(blob);
  objectUrls.push(u);
  return u;
}

function freeUrls() {
  while (objectUrls.length) URL.revokeObjectURL(objectUrls.pop());
}

// Gets a photo from the phone, or from SharePoint if a colleague took it.
async function loadPhoto(pid, snag) {
  const ph = await db.get('photos', pid);
  if (ph || !teamMode() || !snag) return ph;
  return sync.fetchPhoto(pid, snag);
}

function userName() {
  return (teamMode() && auth.currentUser()?.name) || '';
}

function toast(msg) {
  const t = h('div', { class: 'toast' }, msg);
  document.body.append(t);
  setTimeout(() => t.remove(), 2600);
}

function fmtDate(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  return isNaN(d) ? iso : d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
}

function statusClass(s) {
  return 'status-' + s.toLowerCase().replace(/[^a-z]+/g, '-');
}

function go(hash) {
  location.hash = hash;
}

function setHeader(title, backHash) {
  titleEl.textContent = title;
  backBtn.hidden = !backHash;
  backBtn.onclick = () => go(backHash);
  document.title = title + ' · Snagging';
}

async function getTrades() {
  return db.getSetting('trades', DEFAULT_TRADES);
}

async function nextRef(projectId) {
  const snags = await db.getByIndex('snags', 'projectId', projectId);
  const max = snags.reduce((m, s) => Math.max(m, Number(s.ref) || 0), 0);
  return max + 1;
}

// Shrinks a camera photo so hundreds of them fit on a phone.
async function loadImage(file) {
  try {
    return await createImageBitmap(file, { imageOrientation: 'from-image' });
  } catch {
    // Older iPhones: fall back to an <img> element.
    const src = URL.createObjectURL(file);
    try {
      const img = new Image();
      img.src = src;
      await img.decode();
      return img;
    } finally {
      setTimeout(() => URL.revokeObjectURL(src), 1000);
    }
  }
}

async function compressImage(file, maxSize = 1600, quality = 0.8) {
  try {
    const img = await loadImage(file);
    const w = img.width || img.naturalWidth;
    const hgt = img.height || img.naturalHeight;
    const scale = Math.min(1, maxSize / Math.max(w, hgt));
    const canvas = document.createElement('canvas');
    canvas.width = Math.round(w * scale);
    canvas.height = Math.round(hgt * scale);
    canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
    return await new Promise((res) => canvas.toBlob((b) => res(b || file), 'image/jpeg', quality));
  } catch {
    return file;
  }
}

function blobToDataURL(blob) {
  return new Promise((res) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.readAsDataURL(blob);
  });
}

async function dataURLToBlob(d) {
  return (await fetch(d)).blob();
}

function download(name, content, type) {
  const blob = content instanceof Blob ? content : new Blob([content], { type });
  const a = h('a', { href: URL.createObjectURL(blob), download: name });
  document.body.append(a);
  a.click();
  setTimeout(() => {
    URL.revokeObjectURL(a.href);
    a.remove();
  }, 1000);
}

async function shareOrDownload(name, content, type) {
  const file = new File([content], name, { type });
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try {
      await navigator.share({ files: [file], title: name });
      return;
    } catch (e) {
      if (e.name === 'AbortError') return;
    }
  }
  download(name, file, type);
}

function csvCell(v) {
  const s = String(v ?? '');
  return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

// ---------- views ----------

async function viewProjects() {
  setHeader('Projects');
  const projects = (await db.getAll('projects')).sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || ''));
  const allSnags = await db.getAll('snags');

  const list = h('div', { class: 'list' });
  if (!projects.length) {
    list.append(h('p', { class: 'empty' }, 'No projects yet. Add your first site below.'));
  }
  for (const p of projects) {
    const snags = allSnags.filter((s) => s.projectId === p.id);
    const open = snags.filter((s) => s.status !== 'Closed').length;
    list.append(
      h('a', { class: 'card', href: `#/project/${p.id}` },
        h('div', { class: 'card-title' }, p.name),
        h('div', { class: 'muted' }, [p.client, p.address].filter(Boolean).join(' · ')),
        h('div', { class: 'chips' },
          h('span', { class: 'chip status-open' }, `${open} open`),
          h('span', { class: 'chip' }, `${snags.length} total`))));
  }

  app.replaceChildren(
    list,
    h('div', { class: 'actions' },
      h('a', { class: 'btn primary', href: '#/project-edit/new' }, '+ New project'),
      h('a', { class: 'btn', href: '#/settings' }, 'Settings & backup')),
  );
}

async function viewProjectEdit(id) {
  const isNew = id === 'new';
  const p = isNew ? { id: db.uid(), name: '', client: '', address: '', procoreProjectId: '' } : await db.get('projects', id);
  if (!p) return go('#/');
  setHeader(isNew ? 'New project' : 'Edit project', isNew ? '#/' : `#/project/${id}`);

  const form = h('form', { class: 'form' },
    field('Project name', h('input', { name: 'name', required: true, value: p.name, placeholder: 'e.g. Unit 4 Fit-out, Leeds' })),
    field('Client / main contractor', h('input', { name: 'client', value: p.client })),
    field('Site address', h('input', { name: 'address', value: p.address })),
    field('Procore project ID (optional)', h('input', { name: 'procoreProjectId', value: p.procoreProjectId || '', inputmode: 'numeric' })),
    h('div', { class: 'actions' },
      h('button', { class: 'btn primary', type: 'submit' }, 'Save'),
      !isNew && h('button', { class: 'btn danger', type: 'button', onclick: async () => {
        if (!confirm(`Delete "${p.name}" and all its snags and photos?`)) return;
        for (const s of await db.getByIndex('snags', 'projectId', p.id)) await deleteSnag(s.id);
        await db.del('projects', p.id);
        go('#/');
      } }, 'Delete project')));

  form.onsubmit = async (e) => {
    e.preventDefault();
    const fd = new FormData(form);
    Object.assign(p, Object.fromEntries(fd), { updatedAt: new Date().toISOString() });
    p.createdAt ||= p.updatedAt;
    await db.put('projects', p);
    go(`#/project/${p.id}`);
  };
  app.replaceChildren(form);
}

function field(label, input) {
  return h('label', { class: 'field' }, h('span', {}, label), input);
}

function select(name, options, value) {
  return h('select', { name }, options.map((o) => h('option', { value: o, selected: o === value }, o)));
}

const filters = { status: 'Not closed', trade: 'All', q: '' };

async function viewProject(id) {
  const p = await db.get('projects', id);
  if (!p) return go('#/');
  setHeader(p.name, '#/');
  const snags = (await db.getByIndex('snags', 'projectId', id)).sort((a, b) => (Number(a.ref) || 0) - (Number(b.ref) || 0));
  const trades = ['All', ...new Set(snags.map((s) => s.trade).filter(Boolean))];

  const counts = Object.fromEntries(STATUSES.map((s) => [s, snags.filter((x) => x.status === s).length]));
  const summary = h('div', { class: 'summary' },
    STATUSES.map((s) => h('button', { class: `stat ${statusClass(s)}`, onclick: () => { filters.status = s; render(); } },
      h('strong', {}, counts[s]), h('span', {}, s))));

  const statusSel = select('status', ['Not closed', 'All', ...STATUSES], filters.status);
  const tradeSel = select('trade', trades, trades.includes(filters.trade) ? filters.trade : 'All');
  const search = h('input', { type: 'search', placeholder: 'Search snags, rooms, refs…', value: filters.q });
  statusSel.onchange = () => { filters.status = statusSel.value; render(); };
  tradeSel.onchange = () => { filters.trade = tradeSel.value; render(); };
  search.oninput = () => { filters.q = search.value; renderList(); };

  const list = h('div', { class: 'list' });
  const firstPhotos = new Map();
  for (const s of snags) {
    if (s.photoIds?.length) firstPhotos.set(s.id, s.photoIds[0]);
  }

  async function renderList() {
    const q = filters.q.toLowerCase();
    const shown = snags.filter((s) =>
      (filters.status === 'All' || (filters.status === 'Not closed' ? s.status !== 'Closed' : s.status === filters.status)) &&
      (filters.trade === 'All' || s.trade === filters.trade) &&
      (!q || [s.ref, s.clientRef, s.title, s.description, s.location, s.assignee].join(' ').toLowerCase().includes(q)));
    list.replaceChildren(...(shown.length ? [] : [h('p', { class: 'empty' }, snags.length ? 'No snags match these filters.' : 'No snags yet. Tap "+ Add snag" to log one.')]));
    for (const s of shown) {
      const thumb = h('div', { class: 'thumb' });
      const pid = firstPhotos.get(s.id);
      if (pid) loadPhoto(pid, s).then((ph) => ph && thumb.append(h('img', { src: url(ph.blob), alt: '' })));
      list.append(h('a', { class: 'card snag', href: `#/snag/${id}/${s.id}` },
        thumb,
        h('div', { class: 'snag-body' },
          h('div', { class: 'card-title' }, `#${s.ref} ${s.title}`),
          h('div', { class: 'muted' }, [s.location, s.trade, s.assignee].filter(Boolean).join(' · ')),
          h('div', { class: 'chips' },
            h('span', { class: `chip ${statusClass(s.status)}` }, s.status),
            s.priority === 'High' && h('span', { class: 'chip prio-high' }, 'High'),
            s.dueDate && h('span', { class: 'chip' }, 'Due ' + fmtDate(s.dueDate)),
            s.photoIds?.length > 0 && h('span', { class: 'chip' }, `📷 ${s.photoIds.length}`)))));
    }
  }

  function render() {
    viewProject(id);
  }

  await renderList();
  app.replaceChildren(
    summary,
    h('div', { class: 'filters' }, statusSel, tradeSel, search),
    list,
    h('div', { class: 'fab-space' }),
    h('a', { class: 'fab', href: `#/snag/${id}/new` }, '+ Add snag'),
    h('div', { class: 'actions' },
      h('a', { class: 'btn', href: `#/report/${id}` }, 'Report / PDF'),
      h('button', { class: 'btn', onclick: () => exportCSV(p, snags) }, 'Export spreadsheet'),
      h('a', { class: 'btn', href: `#/import/${id}` }, 'Import client list'),
      h('a', { class: 'btn', href: `#/project-edit/${id}` }, 'Edit project')),
  );
}

async function viewSnag(projectId, snagId) {
  const project = await db.get('projects', projectId);
  if (!project) return go('#/');
  const isNew = snagId === 'new';
  const lastLocation = await db.getSetting('lastLocation:' + projectId, '');
  const defaultAssignee = await db.getSetting('defaultAssignee', '');
  // If the phone reloaded the page while the camera was open, pick up the photos already taken.
  const draftKey = 'draftSnag:' + projectId;
  const draft = isNew ? await db.getSetting(draftKey) : null;
  const draftPhotos = draft ? (await db.getByIndex('photos', 'snagId', draft.id)).sort((a, b) => a.createdAt.localeCompare(b.createdAt)) : [];
  const s = isNew
    ? { id: draftPhotos.length ? draft.id : db.uid(), projectId, ref: draftPhotos.length ? draft.ref : await nextRef(projectId), title: '', description: '', location: lastLocation, trade: 'Electrical', priority: 'Medium', status: 'Open', assignee: defaultAssignee, dueDate: '', photoIds: [], history: [] }
    : await db.get('snags', snagId);
  if (!s) return go(`#/project/${projectId}`);
  setHeader(isNew ? `New snag #${s.ref}` : `Snag #${s.ref}`, `#/project/${projectId}`);

  const trades = await getTrades();
  if (s.trade && !trades.includes(s.trade)) trades.push(s.trade);

  // Photos are saved straight away so nothing is lost if the phone locks.
  const pendingPhotoIds = isNew ? draftPhotos.map((p) => p.id) : [...(s.photoIds || [])];
  const gallery = h('div', { class: 'gallery' });

  async function renderGallery() {
    gallery.replaceChildren();
    for (const pid of pendingPhotoIds) {
      const ph = await loadPhoto(pid, s);
      if (!ph) continue;
      const src = url(ph.blob);
      gallery.append(h('div', { class: 'photo' },
        h('img', { src, alt: 'Snag photo', onclick: () => window.open(src, '_blank') }),
        (ph.kind === 'after' || s.afterPhotoIds?.includes(pid)) && h('span', { class: 'photo-tag' }, 'After'),
        h('button', { type: 'button', class: 'remove', 'aria-label': 'Remove photo', onclick: async () => {
          if (!confirm('Remove this photo?')) return;
          pendingPhotoIds.splice(pendingPhotoIds.indexOf(pid), 1);
          await db.del('photos', pid);
          if (!isNew) {
            s.photoIds = [...pendingPhotoIds];
            await db.put('snags', s);
          }
          renderGallery();
        } }, '×')));
    }
  }

  async function addPhotos(files) {
    toast(files.length > 1 ? `Adding ${files.length} photos…` : 'Adding photo…');
    try {
      for (const f of files) {
        const blob = await compressImage(f);
        const pid = db.uid();
        await db.put('photos', { id: pid, snagId: s.id, projectId, blob, createdAt: new Date().toISOString() });
        pendingPhotoIds.push(pid);
      }
      if (isNew) await db.setSetting(draftKey, { id: s.id, ref: s.ref });
      else {
        s.photoIds = [...pendingPhotoIds];
        await db.put('snags', s);
      }
    } catch (err) {
      console.error(err);
      toast('Could not save the photo: ' + err.message);
    }
    renderGallery();
  }

  // iPhones only open the camera reliably when the tap lands on the file input itself,
  // so each button is a <label> wrapping a see-through input (not a hidden one).
  const onPick = (e) => {
    const files = [...e.target.files];
    e.target.value = '';
    if (files.length) addPhotos(files);
  };
  const camInput = h('input', { type: 'file', accept: 'image/*', capture: 'environment', class: 'file-overlay', onchange: onPick });
  const libInput = h('input', { type: 'file', accept: 'image/*', multiple: true, class: 'file-overlay', onchange: onPick });

  const gpsNote = h('span', { class: 'muted' }, s.gps ? `GPS saved (${s.gps.lat.toFixed(5)}, ${s.gps.lng.toFixed(5)})` : '');

  const form = h('form', { class: 'form' },
    h('div', { class: 'photo-actions' },
      h('label', { class: 'btn primary file-btn' }, '📷 Take photo', camInput),
      h('label', { class: 'btn file-btn' }, 'Choose photos', libInput)),
    gallery,
    field('What is the snag?', h('input', { name: 'title', required: true, value: s.title, placeholder: 'e.g. Socket faceplate cracked' })),
    field('Location (level / room)', h('input', { name: 'location', value: s.location, placeholder: 'e.g. L2 / Room 2.14', list: 'locations' })),
    h('datalist', { id: 'locations' }),
    h('div', { class: 'row' },
      field('Trade', select('trade', trades, s.trade)),
      field('Priority', select('priority', PRIORITIES, s.priority))),
    h('div', { class: 'row' },
      field('Status', select('status', STATUSES, s.status)),
      field('Due date', h('input', { type: 'date', name: 'dueDate', value: s.dueDate || '' }))),
    field('Assigned to', h('input', { name: 'assignee', value: s.assignee, placeholder: 'Engineer or company' })),
    field('Notes', h('textarea', { name: 'description', rows: 3 }, s.description || '')),
    s.status === 'Closed' && h('div', { class: 'closed-box' },
      h('strong', {}, `✓ Closed ${fmtDate(s.closedAt)}${s.closedBy ? ' by ' + s.closedBy : ''}`),
      s.closeNote && h('div', {}, s.closeNote),
      h('div', { class: 'muted' }, 'To reopen, change Status and save.')),
    s.clientRef && h('p', { class: 'muted' }, `Client ref: ${s.clientRef}`),
    s.procoreId && h('p', { class: 'muted' }, `Procore item: ${s.procoreId}`),
    h('div', { class: 'row' },
      h('button', { type: 'button', class: 'btn', onclick: () => {
        if (!navigator.geolocation) return toast('Location not available on this device');
        gpsNote.textContent = 'Getting location…';
        navigator.geolocation.getCurrentPosition(
          (pos) => { s.gps = { lat: pos.coords.latitude, lng: pos.coords.longitude }; gpsNote.textContent = 'GPS saved'; },
          () => { gpsNote.textContent = 'Could not get location'; },
          { enableHighAccuracy: true, timeout: 10000 });
      } }, '📍 Add GPS'),
      gpsNote),
    h('div', { class: 'actions sticky' },
      h('button', { class: 'btn primary', type: 'submit' }, isNew ? 'Save snag' : 'Save changes'),
      isNew && h('button', { class: 'btn', type: 'submit', name: 'again', value: '1' }, 'Save & add another'),
      !isNew && s.status !== 'Closed' && h('button', { class: 'btn close-btn', type: 'submit', name: 'closeout', value: '1' }, '✓ Close out'),
      !isNew && h('button', { class: 'btn danger', type: 'button', onclick: async () => {
        if (!confirm('Delete this snag?')) return;
        await deleteSnag(s.id);
        go(`#/project/${projectId}`);
      } }, 'Delete')),
    s.history?.length > 0 && h('details', { class: 'history' },
      h('summary', {}, 'History'),
      h('ul', {}, s.history.slice().reverse().map((e) => h('li', {}, `${fmtDate(e.at)}: ${e.text}`)))));

  // Suggest locations already used on this project.
  db.getByIndex('snags', 'projectId', projectId).then((all) => {
    const dl = form.querySelector('#locations');
    for (const loc of [...new Set(all.map((x) => x.location).filter(Boolean))]) dl.append(h('option', { value: loc }));
  });

  form.onsubmit = async (e) => {
    e.preventDefault();
    const again = e.submitter?.name === 'again';
    const fd = Object.fromEntries(new FormData(form));
    const now = new Date().toISOString();
    // Closing always goes through the close-out screen (after photo, note, who closed it).
    let closeOut = e.submitter?.name === 'closeout';
    if (fd.status === 'Closed' && s.status !== 'Closed') {
      fd.status = isNew ? 'Open' : s.status;
      closeOut = true;
    }
    if (s.status === 'Closed' && fd.status !== 'Closed') s.history = [...(s.history || []), { at: now, text: 'Reopened' }];
    if (!isNew && fd.status !== s.status) s.history = [...(s.history || []), { at: now, text: `Status ${s.status} → ${fd.status}${userName() ? ' (' + userName() + ')' : ''}` }];
    if (isNew) {
      s.history = [{ at: now, text: userName() ? `Logged by ${userName()}` : 'Logged' }];
      s.createdBy = userName();
    }
    Object.assign(s, fd, { photoIds: pendingPhotoIds, updatedAt: now });
    s.createdAt ||= now;
    await db.put('snags', s);
    if (isNew) await db.del('settings', draftKey);
    await db.setSetting('lastLocation:' + projectId, s.location);
    project.updatedAt = now;
    await db.put('projects', project);
    if (closeOut) return go(`#/close/${projectId}/${s.id}`);
    toast(`Snag #${s.ref} saved`);
    if (again) {
      if (location.hash === `#/snag/${projectId}/new`) route();
      else go(`#/snag/${projectId}/new`);
    } else go(`#/project/${projectId}`);
  };

  app.replaceChildren(form);
  renderGallery();
}

async function viewClose(projectId, snagId) {
  const project = await db.get('projects', projectId);
  const s = await db.get('snags', snagId);
  if (!project || !s) return go(`#/project/${projectId}`);
  setHeader(`Close out #${s.ref}`, `#/snag/${projectId}/${snagId}`);

  const before = h('div', { class: 'gallery' });
  const after = h('div', { class: 'gallery' });
  const afterIds = [];
  for (const pid of s.photoIds || []) {
    const ph = await loadPhoto(pid, s);
    if (ph && ph.kind !== 'after' && !s.afterPhotoIds?.includes(pid)) before.append(h('div', { class: 'photo' }, h('img', { src: url(ph.blob), alt: 'Before' })));
  }

  async function renderAfter() {
    after.replaceChildren();
    for (const pid of afterIds) {
      const ph = await db.get('photos', pid);
      if (!ph) continue;
      after.append(h('div', { class: 'photo' },
        h('img', { src: url(ph.blob), alt: 'After' }),
        h('button', { type: 'button', class: 'remove', 'aria-label': 'Remove photo', onclick: async () => {
          afterIds.splice(afterIds.indexOf(pid), 1);
          await db.del('photos', pid);
          renderAfter();
        } }, '×')));
    }
  }

  const onPick = async (e) => {
    const files = [...e.target.files];
    e.target.value = '';
    if (!files.length) return;
    errorEl.hidden = true;
    toast('Adding photo…');
    try {
      for (const f of files) {
        const pid = db.uid();
        await db.put('photos', { id: pid, snagId: s.id, projectId, kind: 'after', blob: await compressImage(f), createdAt: new Date().toISOString() });
        afterIds.push(pid);
      }
    } catch (err) {
      toast('Could not save the photo: ' + err.message);
    }
    renderAfter();
  };

  const lastCloser = userName() || (await db.getSetting('closedBy', await db.getSetting('defaultAssignee', '')));
  const errorEl = h('p', { class: 'error', hidden: true });
  const form = h('form', { class: 'form' },
    h('div', {}, h('strong', {}, s.title), h('div', { class: 'muted' }, [s.location, s.trade].filter(Boolean).join(' · '))),
    before.childElementCount > 0 && h('div', {}, h('div', { class: 'label' }, 'Before'), before),
    h('div', { class: 'label' }, 'After photo (required)'),
    h('div', { class: 'photo-actions' },
      h('label', { class: 'btn primary file-btn' }, '📷 Take after photo',
        h('input', { type: 'file', accept: 'image/*', capture: 'environment', class: 'file-overlay', onchange: onPick })),
      h('label', { class: 'btn file-btn' }, 'Choose photo',
        h('input', { type: 'file', accept: 'image/*', multiple: true, class: 'file-overlay', onchange: onPick }))),
    after,
    field('Close-out note', h('textarea', { name: 'closeNote', rows: 3, required: true, placeholder: 'e.g. Faceplate replaced and tested' })),
    field('Closed by', h('input', { name: 'closedBy', required: true, value: lastCloser, placeholder: 'Your name' })),
    errorEl,
    h('div', { class: 'actions sticky' },
      h('button', { class: 'btn close-btn', type: 'submit' }, '✓ Close snag'),
      h('a', { class: 'btn', href: `#/snag/${projectId}/${snagId}` }, 'Cancel')));

  form.onsubmit = async (e) => {
    e.preventDefault();
    if (!afterIds.length) {
      errorEl.textContent = 'Please add an after photo before closing.';
      errorEl.hidden = false;
      return;
    }
    const fd = Object.fromEntries(new FormData(form));
    const now = new Date().toISOString();
    s.history = [...(s.history || []), { at: now, text: `Closed by ${fd.closedBy.trim()}${userName() && userName() !== fd.closedBy.trim() ? ' (recorded by ' + userName() + ')' : ''}` }];
    Object.assign(s, {
      status: 'Closed', closedAt: now, closedBy: fd.closedBy.trim(), closeNote: fd.closeNote.trim(),
      photoIds: [...(s.photoIds || []), ...afterIds], afterPhotoIds: [...(s.afterPhotoIds || []), ...afterIds], updatedAt: now,
    });
    await db.put('snags', s);
    await db.setSetting('closedBy', s.closedBy);
    project.updatedAt = now;
    await db.put('projects', project);
    toast(`Snag #${s.ref} closed`);
    go(`#/project/${projectId}`);
  };

  app.replaceChildren(form);
}

async function deleteSnag(id) {
  const s = await db.get('snags', id);
  for (const pid of s?.photoIds || []) await db.del('photos', pid);
  await db.del('snags', id);
}

function exportCSV(project, snags) {
  const cols = ['Ref', 'Client ref', 'Title', 'Description', 'Location', 'Trade', 'Priority', 'Status', 'Assigned to', 'Due date', 'Created', 'Closed', 'Closed by', 'Close-out note', 'Photos', 'GPS'];
  const lines = [cols.join(',')];
  for (const s of snags) {
    lines.push([s.ref, s.clientRef, s.title, s.description, s.location, s.trade, s.priority, s.status, s.assignee, s.dueDate,
      s.createdAt?.slice(0, 10), s.closedAt?.slice(0, 10), s.closedBy, s.closeNote, s.photoIds?.length || 0, s.gps ? `${s.gps.lat},${s.gps.lng}` : ''].map(csvCell).join(','));
  }
  const name = `${project.name.replace(/[^\w-]+/g, '_')}_snags_${new Date().toISOString().slice(0, 10)}.csv`;
  shareOrDownload(name, '﻿' + lines.join('\r\n'), 'text/csv');
}

async function viewReport(projectId) {
  const p = await db.get('projects', projectId);
  if (!p) return go('#/');
  setHeader('Report', `#/project/${projectId}`);
  const company = await db.getSetting('companyName', '');
  const all = (await db.getByIndex('snags', 'projectId', projectId)).sort((a, b) => (Number(a.ref) || 0) - (Number(b.ref) || 0));

  const opts = { status: 'Not closed', trade: 'All', photos: true };
  const statusSel = select('status', ['Not closed', 'All', ...STATUSES], opts.status);
  const tradeSel = select('trade', ['All', ...new Set(all.map((s) => s.trade))], 'All');
  const photosChk = h('input', { type: 'checkbox', checked: true });
  const body = h('div', { class: 'report' });

  async function build() {
    opts.status = statusSel.value;
    opts.trade = tradeSel.value;
    opts.photos = photosChk.checked;
    const snags = all.filter((s) =>
      (opts.status === 'All' || (opts.status === 'Not closed' ? s.status !== 'Closed' : s.status === opts.status)) &&
      (opts.trade === 'All' || s.trade === opts.trade));
    body.replaceChildren(
      h('header', { class: 'report-head' },
        h('h1', {}, `Snag report: ${p.name}`),
        h('p', {}, [company, p.client, p.address].filter(Boolean).join(' · ')),
        h('p', {}, `Issued ${fmtDate(new Date().toISOString())} · ${snags.length} item(s) · Filter: ${opts.status}${opts.trade !== 'All' ? ', ' + opts.trade : ''}`)),
      h('table', { class: 'report-table' },
        h('thead', {}, h('tr', {}, ['Ref', 'Snag', 'Location', 'Trade', 'Status', 'Due'].map((c) => h('th', {}, c)))),
        h('tbody', {}, snags.map((s) => h('tr', {},
          h('td', {}, s.ref + (s.clientRef ? ` (${s.clientRef})` : '')),
          h('td', {}, h('strong', {}, s.title), s.description ? h('div', { class: 'muted' }, s.description) : ''),
          h('td', {}, s.location), h('td', {}, s.trade), h('td', {}, s.status,
            s.status === 'Closed' && h('div', { class: 'muted' }, [fmtDate(s.closedAt), s.closedBy].filter(Boolean).join(' · ')),
            s.status === 'Closed' && s.closeNote && h('div', { class: 'muted' }, s.closeNote)),
          h('td', {}, fmtDate(s.dueDate)))))));
    if (opts.photos) {
      for (const s of snags) {
        if (!s.photoIds?.length) continue;
        const sec = h('section', { class: 'report-photos' }, h('h3', {}, `#${s.ref} ${s.title}`, s.location ? ` · ${s.location}` : ''));
        const groups = { before: [], after: [] };
        for (const pid of s.photoIds) {
          const ph = await loadPhoto(pid, s);
          // Data URLs survive "Save as PDF" more reliably than blob URLs.
          if (ph) groups[ph.kind === 'after' || s.afterPhotoIds?.includes(pid) ? 'after' : 'before'].push(h('img', { src: await blobToDataURL(ph.blob), alt: '' }));
        }
        if (groups.after.length) {
          sec.append(h('div', { class: 'before-after' },
            h('div', {}, h('div', { class: 'label' }, 'Before'), h('div', { class: 'report-grid two' }, groups.before.length ? groups.before : h('p', { class: 'muted' }, 'No photo'))),
            h('div', {}, h('div', { class: 'label' }, `After${s.closedBy ? ' · ' + s.closedBy : ''}`), h('div', { class: 'report-grid two' }, groups.after))));
        } else {
          sec.append(h('div', { class: 'report-grid' }, groups.before));
        }
        body.append(sec);
      }
    }
  }

  statusSel.onchange = build;
  tradeSel.onchange = build;
  photosChk.onchange = build;
  app.replaceChildren(
    h('div', { class: 'filters no-print' }, statusSel, tradeSel, h('label', { class: 'check' }, photosChk, ' Include photos')),
    h('div', { class: 'actions no-print' }, h('button', { class: 'btn primary', onclick: () => window.print() }, 'Print / Save as PDF')),
    h('p', { class: 'muted no-print' }, 'On iPhone: tap Print, then pinch out on the preview and use Share to send the PDF by email.'),
    body);
  await build();
}

async function viewImport(projectId) {
  const p = await db.get('projects', projectId);
  if (!p) return go('#/');
  setHeader('Import client snag list', `#/project/${projectId}`);
  const preview = h('div');
  const onlyTrade = h('input', { placeholder: 'e.g. Electrical (leave blank for all)', value: 'Electrical' });
  let parsed = null;

  const fileInput = h('input', { type: 'file', accept: '.xlsx,.xls,.xlsm,.csv,.ods', onchange: async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    preview.replaceChildren(h('p', {}, 'Reading…'));
    try {
      const rows = await fileToRows(file);
      parsed = { rows, cols: detectColumns(rows) };
      showPreview();
    } catch (err) {
      preview.replaceChildren(h('p', { class: 'error' }, err.message));
    }
  } });
  onlyTrade.oninput = () => parsed && showPreview();

  function showPreview() {
    const snags = rowsToSnags(parsed.rows, parsed.cols, onlyTrade.value.trim());
    const found = Object.keys(parsed.cols.map).join(', ');
    preview.replaceChildren(
      h('p', {}, `Found ${snags.length} snag(s). Columns recognised: ${found || 'none (using first column)'}.`),
      h('ul', { class: 'import-list' }, snags.slice(0, 50).map((s) => h('li', {}, `${s.clientRef ? s.clientRef + ': ' : ''}${s.title}`, s.location ? h('span', { class: 'muted' }, ` · ${s.location}`) : ''))),
      snags.length > 50 && h('p', { class: 'muted' }, `…and ${snags.length - 50} more`),
      snags.length > 0 && h('button', { class: 'btn primary', onclick: async () => {
        const existing = await db.getByIndex('snags', 'projectId', projectId);
        const seen = new Set(existing.map((x) => x.clientRef).filter(Boolean));
        let ref = await nextRef(projectId);
        let added = 0;
        const now = new Date().toISOString();
        for (const s of snags) {
          if (s.clientRef && seen.has(s.clientRef)) continue;
          await db.put('snags', { ...s, id: db.uid(), projectId, ref: ref++, photoIds: [], source: 'import', createdAt: now, updatedAt: now, history: [{ at: now, text: 'Imported from client list' }] });
          added++;
        }
        toast(`Imported ${added} snag(s)${snags.length - added ? `, skipped ${snags.length - added} already on the list` : ''}`);
        go(`#/project/${projectId}`);
      } }, `Import ${snags.length} snag(s)`));
  }

  app.replaceChildren(h('div', { class: 'form' },
    h('p', {}, 'Save the Excel or CSV attachment from the client\'s email to your phone, then choose it here. Items already imported (same client ref) are skipped, so you can re-import an updated list.'),
    field('Snag list file', fileInput),
    field('Only import this trade', onlyTrade),
    preview));
}

async function viewSettings() {
  setHeader('Settings & backup', '#/');
  const company = await db.getSetting('companyName', '');
  const assignee = await db.getSetting('defaultAssignee', '');
  const trades = await getTrades();
  const persistent = await db.isPersistent();

  const form = h('form', { class: 'form' },
    !persistent && h('p', { class: 'error' }, 'This browser is not allowing the app to save data. Open it in Safari or Chrome directly (not in a private tab).'),
    field('Your company name (shown on reports)', h('input', { name: 'companyName', value: company })),
    field('Default "assigned to"', h('input', { name: 'defaultAssignee', value: assignee })),
    field('Trades (one per line)', h('textarea', { name: 'trades', rows: 8 }, trades.join('\n'))),
    h('div', { class: 'actions' }, h('button', { class: 'btn primary', type: 'submit' }, 'Save settings')));
  form.onsubmit = async (e) => {
    e.preventDefault();
    const fd = Object.fromEntries(new FormData(form));
    await db.setSetting('companyName', fd.companyName.trim());
    await db.setSetting('defaultAssignee', fd.defaultAssignee.trim());
    await db.setSetting('trades', fd.trades.split('\n').map((t) => t.trim()).filter(Boolean));
    toast('Settings saved');
  };

  const restoreInput = h('input', { type: 'file', accept: '.json', hidden: true, onchange: async (e) => {
    const file = e.target.files[0];
    if (!file || !confirm('Restore this backup? Projects and snags with the same IDs will be overwritten.')) return;
    const data = JSON.parse(await file.text());
    for (const p of data.projects || []) await db.put('projects', p);
    for (const s of data.snags || []) await db.put('snags', s);
    for (const ph of data.photos || []) await db.put('photos', { ...ph, blob: await dataURLToBlob(ph.data), data: undefined });
    toast('Backup restored');
    go('#/');
  } });

  const team = teamMode() && h('div', { class: 'form' },
    h('h2', {}, 'Team'),
    h('p', {}, `Signed in as ${auth.currentUser()?.name || ''} (${auth.currentUser()?.email || ''})`),
    h('p', { class: 'muted', id: 'sync-detail' }, syncText()),
    h('div', { class: 'actions' },
      h('button', { class: 'btn', onclick: () => sync.syncNow() }, 'Sync now'),
      h('button', { class: 'btn danger', onclick: async () => {
        const pending = sync.state.pending;
        const msg = pending
          ? `${pending} change(s) haven't reached SharePoint yet and will be lost. Sign out anyway?`
          : 'Sign out? Snags and photos will be removed from this phone (they stay in SharePoint).';
        if (!confirm(msg)) return;
        indexedDB.deleteDatabase('snagging-app');
        auth.signOut();
      } }, 'Sign out')));

  app.replaceChildren(form, team,
    h('div', { class: 'form' },
      h('h2', {}, 'Backup'),
      h('p', { class: 'muted' }, teamMode()
        ? 'Snags and photos are saved to SharePoint. A backup file is only needed as an extra copy.'
        : 'Everything is stored on this phone. Make a backup regularly and save it to OneDrive or email it to yourself.'),
      h('div', { class: 'actions' },
        h('button', { class: 'btn', onclick: async () => {
          const photos = await db.getAll('photos');
          const data = {
            app: 'snagging-app', version: 1, exportedAt: new Date().toISOString(),
            projects: await db.getAll('projects'), snags: await db.getAll('snags'),
            photos: await Promise.all(photos.map(async (ph) => ({ id: ph.id, snagId: ph.snagId, createdAt: ph.createdAt, data: await blobToDataURL(ph.blob) }))),
          };
          shareOrDownload(`snagging-backup-${new Date().toISOString().slice(0, 10)}.json`, JSON.stringify(data), 'application/json');
        } }, 'Download backup'),
        h('button', { class: 'btn', onclick: () => restoreInput.click() }, 'Restore backup'),
        restoreInput)));
}

// ---------- router ----------

async function route() {
  freeUrls();
  window.scrollTo(0, 0);
  const parts = location.hash.replace(/^#\/?/, '').split('/');
  try {
    switch (parts[0]) {
      case 'project': return await viewProject(parts[1]);
      case 'project-edit': return await viewProjectEdit(parts[1]);
      case 'snag': return await viewSnag(parts[1], parts[2]);
      case 'close': return await viewClose(parts[1], parts[2]);
      case 'report': return await viewReport(parts[1]);
      case 'import': return await viewImport(parts[1]);
      case 'settings': return await viewSettings();
      default: return await viewProjects();
    }
  } catch (err) {
    console.error(err);
    app.replaceChildren(h('p', { class: 'error' }, 'Something went wrong: ' + err.message), h('a', { class: 'btn', href: '#/' }, 'Back to projects'));
  }
}

// ---------- team sync status ----------

function syncText() {
  const st = sync.state;
  const time = st.lastSync ? st.lastSync.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' }) : '';
  switch (st.status) {
    case 'syncing': return 'Syncing…';
    case 'ok': return st.pending ? `${st.pending} change(s) waiting to send` : `Synced ${time}`;
    case 'offline': return st.pending ? `No signal: ${st.pending} change(s) will send later` : 'No signal: working offline';
    case 'signin': return 'Tap to sign in again';
    case 'error': return 'Sync problem: ' + st.message;
    default: return '';
  }
}

function renderSyncPill() {
  let pill = document.getElementById('sync-pill');
  if (!pill) {
    pill = h('button', { id: 'sync-pill', class: 'sync-pill', onclick: () => {
      if (sync.state.status === 'signin') auth.reauthenticate();
      else if (sync.state.status === 'error') go('#/settings');
      else sync.syncNow();
    } });
    document.querySelector('.topbar').append(pill);
  }
  const st = sync.state.status;
  pill.className = 'sync-pill sync-' + st;
  pill.textContent = { syncing: '⟳', ok: sync.state.pending ? '⇡' : '✓', offline: '⚡ Offline', signin: 'Sign in', error: '⚠' }[st] || '';
  pill.title = syncText();
  const detail = document.getElementById('sync-detail');
  if (detail) detail.textContent = syncText();
}

function viewSignIn() {
  setHeader('Snagging');
  app.replaceChildren(h('div', { class: 'form signin' },
    h('h2', {}, 'Sign in'),
    h('p', {}, 'Use your Microsoft 365 work account. Subcontractors: use the email address you were invited with.'),
    navigator.onLine
      ? h('button', { class: 'btn primary', onclick: () => auth.signIn() }, 'Sign in with Microsoft')
      : h('p', { class: 'error' }, 'You need signal to sign in the first time.')));
}

async function start() {
  if (teamMode()) {
    let account = null;
    try {
      account = await auth.initAuth();
    } catch (e) {
      console.error(e);
    }
    if (!account) {
      viewSignIn();
      window.addEventListener('online', viewSignIn);
      return;
    }
    sync.events.addEventListener('status', renderSyncPill);
    sync.events.addEventListener('remote-change', () => {
      // Refresh lists with colleagues' changes, but never a form someone is filling in.
      const view = location.hash.replace(/^#\/?/, '').split('/')[0];
      if (['', 'project', 'report'].includes(view)) route();
    });
    renderSyncPill();
    sync.startSync();
  }
  window.addEventListener('hashchange', route);
  route();
}

start();

if ('serviceWorker' in navigator && location.protocol === 'https:') {
  navigator.serviceWorker.register('./sw.js').catch(() => {});
}
if (navigator.storage?.persist) navigator.storage.persist().catch(() => {});
