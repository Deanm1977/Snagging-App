// Turns a client's snag list (Excel or CSV, usually from an email) into snags.
// Column names vary between clients, so headers are matched loosely.

const FIELD_ALIASES = {
  ref: ['ref', 'reference', 'no', 'no.', 'number', 'item', 'item no', 'snag no', 'snag ref', 'id', '#'],
  title: ['title', 'snag', 'defect', 'issue', 'summary', 'subject'],
  description: ['description', 'details', 'comment', 'comments', 'notes', 'defect description', 'snag description'],
  location: ['location', 'area', 'room', 'zone', 'space', 'room no', 'room number'],
  level: ['level', 'floor', 'storey'],
  trade: ['trade', 'package', 'contractor', 'subcontractor', 'discipline', 'responsible'],
  priority: ['priority', 'severity', 'category', 'cat'],
  status: ['status', 'state', 'open/closed'],
  assignee: ['assigned to', 'assignee', 'owner', 'action by', 'action'],
  dueDate: ['due', 'due date', 'target date', 'date due', 'complete by', 'deadline'],
};

function norm(s) {
  return String(s ?? '').trim().toLowerCase().replace(/[_\s]+/g, ' ');
}

export function parseCSV(text) {
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (inQuotes) {
      if (c === '"' && text[i + 1] === '"') {
        field += '"';
        i++;
      } else if (c === '"') inQuotes = false;
      else field += c;
    } else if (c === '"') inQuotes = true;
    else if (c === ',') {
      row.push(field);
      field = '';
    } else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else field += c;
  }
  if (field !== '' || row.length) {
    row.push(field);
    rows.push(row);
  }
  return rows.filter((r) => r.some((v) => String(v).trim() !== ''));
}

async function loadSheetJS() {
  if (window.XLSX) return window.XLSX;
  await new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
    s.onload = resolve;
    s.onerror = () => reject(new Error('Could not load the Excel reader. Excel import needs an internet connection; CSV works offline.'));
    document.head.appendChild(s);
  });
  return window.XLSX;
}

export async function fileToRows(file) {
  const name = file.name.toLowerCase();
  if (name.endsWith('.csv') || file.type === 'text/csv') {
    return parseCSV(await file.text());
  }
  if (/\.(xlsx|xlsm|xls|ods)$/.test(name)) {
    const XLSX = await loadSheetJS();
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
    // Use the sheet with the most rows: client lists often have a cover sheet.
    let best = [];
    for (const sheetName of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, raw: false, defval: '' });
      if (rows.length > best.length) best = rows;
    }
    return best.filter((r) => r.some((v) => String(v).trim() !== ''));
  }
  throw new Error('Please choose an Excel (.xlsx) or CSV file. PDF lists need saving as Excel first.');
}

// Finds the header row (the first row that matches at least two known columns).
export function detectColumns(rows) {
  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const headers = rows[r].map(norm);
    const map = {};
    for (const [field, aliases] of Object.entries(FIELD_ALIASES)) {
      const idx = headers.findIndex((h) => aliases.includes(h));
      if (idx !== -1) map[field] = idx;
    }
    if (Object.keys(map).length >= 2) {
      // A sheet with only a description-like column: use it as the title.
      if (map.title === undefined && map.description !== undefined) {
        map.title = map.description;
        delete map.description;
      }
      return { headerRow: r, map, headers: rows[r] };
    }
  }
  // No recognisable headers: treat the first column as the snag text.
  return { headerRow: -1, map: { title: 0 }, headers: rows[0] || [] };
}

const STATUS_WORDS = {
  closed: 'Closed',
  complete: 'Closed',
  completed: 'Closed',
  done: 'Closed',
  'signed off': 'Closed',
  'in progress': 'In progress',
  wip: 'In progress',
  ready: 'Ready for inspection',
  'ready for inspection': 'Ready for inspection',
  open: 'Open',
};

export function rowsToSnags(rows, { headerRow, map }, onlyTrade = '') {
  const out = [];
  for (let r = headerRow + 1; r < rows.length; r++) {
    const row = rows[r];
    const val = (f) => (map[f] !== undefined ? String(row[map[f]] ?? '').trim() : '');
    const title = val('title') || val('description');
    if (!title) continue;
    const trade = val('trade');
    if (onlyTrade && trade && !norm(trade).includes(norm(onlyTrade))) continue;
    const location = [val('level'), val('location')].filter(Boolean).join(' / ');
    out.push({
      clientRef: val('ref'),
      title,
      description: map.title !== map.description ? val('description') : '',
      location,
      trade: trade || 'Electrical',
      priority: val('priority') || 'Medium',
      status: STATUS_WORDS[norm(val('status'))] || 'Open',
      assignee: val('assignee'),
      dueDate: toISODate(val('dueDate')),
    });
  }
  return out;
}

function toISODate(s) {
  if (!s) return '';
  const uk = s.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$/);
  if (uk) {
    const y = uk[3].length === 2 ? '20' + uk[3] : uk[3];
    return `${y}-${uk[2].padStart(2, '0')}-${uk[1].padStart(2, '0')}`;
  }
  const d = new Date(s);
  return isNaN(d) ? '' : d.toISOString().slice(0, 10);
}
