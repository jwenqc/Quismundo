// Family Tree backend: the spreadsheet is the database.
// Sheets "People", "Units", "Editors" and "Log" are created automatically on first load.
const PEOPLE = ['id', 'unit', 'slot', 'name', 'born', 'died', 'gender', 'notes', 'photo', 'link', 'bday'];
const UNITS = ['id', 'parent', 'order', 'from', 'ref', 'side'];
const EDITORS = ['name', 'code'];

// The web app is now a small JSON API. The page itself is hosted elsewhere (see index.html).
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.action === 'data') out = { ok: true, data: getData(req.code) };
    else if (req.action === 'apply') out = { ok: true, data: applyChanges(req.changes || {}, req.code) };
    else if (req.action === 'img') out = { ok: true, data: fetchImage_(req.url, req.code) };
    else throw new Error('Unknown action');
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput('Family tree API is running.');
}

function sheet_(name, cols) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.setFrozenRows(1); }
  s.getRange(1, 1, 1, cols.length).setValues([cols]); // keeps headers current when columns are added
  return s;
}

function read_(name, cols) {
  const v = sheet_(name, cols).getDataRange().getValues();
  v.shift();
  return v.filter(r => r[0] !== '' || r[1] !== '').map(r =>
    Object.fromEntries(cols.map((c, i) => [c, r[i] === undefined ? '' : String(r[i])])));
}

function write_(name, cols, rows) {
  const s = sheet_(name, cols), last = s.getLastRow();
  if (last > 1) s.getRange(2, 1, last - 1, cols.length).clearContent();
  if (rows.length) {
    const r = s.getRange(2, 1, rows.length, cols.length);
    r.setNumberFormat('@'); // keep text as typed (no auto dates or formulas)
    r.setValues(rows.map(o => cols.map(c => o[c] === undefined ? '' : o[c])));
  }
}

function clean_(o, cols) {
  const r = {};
  cols.forEach(c => r[c] = String(o[c] === undefined ? '' : o[c]).slice(0, c === 'photo' ? 45000 : c === 'link' ? 1500 : 500));
  return r;
}

// Edit protection: once the "Editors" sheet has at least one row (name + code), only people
// who enter one of those codes can save changes. Everyone else can still view the tree.
function who_(code) {
  const ed = read_('Editors', EDITORS).filter(r => r.code.trim());
  if (!ed.length) return { locked: false, me: '' };
  const m = ed.find(r => r.code.trim() === String(code || '').trim());
  return { locked: true, me: m ? (m.name || 'Editor') : '' };
}

function getData(code) {
  const w = who_(code);
  return { people: read_('People', PEOPLE), units: read_('Units', UNITS), locked: w.locked, me: w.me };
}

// Receives only what the user changed, merges it into the sheet, returns the latest data.
function applyChanges(ch, code) {
  const w = who_(code);
  if (w.locked && !w.me) throw new Error('Not allowed to edit');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const pm = new Map(read_('People', PEOPLE).map(r => [r.id, r]));
    const um = new Map(read_('Units', UNITS).map(r => [r.id, r]));
    (ch.delPeople || []).forEach(id => pm.delete(String(id)));
    (ch.delUnits || []).forEach(id => um.delete(String(id)));
    (ch.people || []).forEach(r => pm.set(String(r.id), clean_(r, PEOPLE)));
    (ch.units || []).forEach(r => um.set(String(r.id), clean_(r, UNITS)));
    const people = [...pm.values()], units = [...um.values()];
    write_('People', PEOPLE, people);
    write_('Units', UNITS, units);
    const n = (ch.people || []).length + (ch.units || []).length + (ch.delPeople || []).length + (ch.delUnits || []).length;
    sheet_('Log', ['time', 'editor', 'changes']).appendRow([new Date(), w.me || 'open access', n]);
    return { people, units };
  } finally {
    lock.release();
  }
}

// ---------------------------------------------------------------------------
// Quick Add: type people into a simple table and import them in one go.
// ---------------------------------------------------------------------------
const QA = ['name', 'born (year)', 'died', 'gender', 'birthday', 'links', 'notes', 'relation', 'related to', 'status'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Family Tree')
    .addItem('Set up Quick Add sheet', 'setupQuickAdd')
    .addItem('Import Quick Add rows', 'importQuickAdd')
    .addItem('Build Tree tab', 'buildTreeSheet')
    .addItem('Remove spouse-parent families', 'removeInlawFamilies')
    .addToUi();
}

function setupQuickAdd() {
  const s = sheet_('Quick Add', QA);
  s.getRange(2, 1, 500, QA.length).setNumberFormat('@');
  s.getRange(2, 8, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['child', 'spouse', 'parent'], true).setAllowInvalid(false).build());
  s.getRange(2, 4, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['male', 'female', 'other'], true).setAllowInvalid(true).build());
  s.getRange(1, 5).setNote('Day and month, e.g. 12 Mar or 03-12');
  s.getRange(1, 6).setNote('One or more links, separated by spaces');
  s.getRange(1, 8).setNote('child = child of the person in "related to"\nspouse = spouse of that person\nparent = parent of the top person of the tree');
  s.getRange(1, 9).setNote('Exact name of someone already in the tree, or in an earlier row. If two people share a name, add the birth year, e.g. Anna Reyes (1964)');
  s.setFrozenRows(1);
  SpreadsheetApp.getUi().alert('Quick Add is ready. Type one person per row, then choose Family Tree > Import Quick Add rows.');
}

function importQuickAdd() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_('Quick Add', QA), vals = s.getDataRange().getValues();
    const r = qaProcess_(vals, read_('People', PEOPLE), read_('Units', UNITS));
    if (r.added) { write_('People', PEOPLE, r.people); write_('Units', UNITS, r.units); }
    if (vals.length > 1) s.getRange(2, QA.length, vals.length - 1, 1).setValues(r.status.map(x => [x]));
    SpreadsheetApp.getUi().alert(r.added + ' added' + (r.failed ? ', ' + r.failed + ' need attention (see the status column)' : '') + '.');
  } finally {
    lock.release();
  }
}

// Pure function: takes the Quick Add table plus current People/Units, returns the updated data.
function qaProcess_(vals, people, units) {
  const P = new Map(people.map(p => [p.id, p])), U = new Map(units.map(u => [u.id, u]));
  const nid = p => p + Utilities.getUuid().replace(/-/g, '').slice(0, 10);
  const mem = uid => [...P.values()].filter(p => p.unit === uid).sort((a, b) => a.slot - b.slot);
  const find = t => {
    const m = /^(.*?)\s*\((\d{4})\)\s*$/.exec(t), nm = (m ? m[1] : t).trim().toLowerCase(), yr = m ? m[2] : '';
    const hits = [...P.values()].filter(p => p.name.trim().toLowerCase() === nm &&
      (!yr || (/\d{4}/.exec(p.born || '') || [''])[0] === yr));
    if (hits.length === 1) return hits[0];
    throw new Error(hits.length ? 'several people are named "' + t + '", add the birth year like "' + nm + ' (1964)"'
                                : 'cannot find "' + t + '"');
  };
  const status = [];
  let added = 0, failed = 0;
  vals.slice(1).forEach(row => {
    const old = String(row[9] || ''), name = txt_(row[0]);
    if (!name || old.indexOf('✓') === 0) { status.push(old); return; }
    try {
      const rel = txt_(row[7]).toLowerCase(), who = txt_(row[8]);
      const person = { id: nid('p'), unit: '', slot: '0', name: name.slice(0, 200), born: txt_(row[1]).slice(0, 40),
        died: txt_(row[2]).slice(0, 40), gender: gen_(row[3]), notes: txt_(row[6]).slice(0, 500),
        photo: '', link: urls_(row[5]), bday: bd_(row[4]) };
      if (!rel && !who) {
        if (P.size) throw new Error('choose a relation and who it relates to');
        const u = { id: nid('u'), parent: '', order: '0', from: '', ref: '', side: '' };
        U.set(u.id, u); person.unit = u.id;
      } else {
        if (['child', 'spouse', 'parent'].indexOf(rel) < 0) throw new Error('relation must be child, spouse or parent');
        if (!who) throw new Error('"related to" is empty');
        const x = find(who), xu = U.get(x.unit), ms = mem(x.unit);
        if (rel === 'spouse') {
          if (ms.length >= 6) throw new Error('a couple can have at most 6 people');
          person.unit = x.unit; person.slot = String(ms.length);
        } else if (rel === 'child') {
          const sibs = [...U.values()].filter(u => u.parent === x.unit);
          const u = { id: nid('u'), parent: x.unit, order: String(sibs.length ? Math.max(...sibs.map(s => +s.order || 0)) + 1 : 0),
            from: ms.length > 2 && ms[0].id !== x.id ? x.id : '', ref: '', side: '' };
          U.set(u.id, u); person.unit = u.id;
        } else {
          const head = ms[0].id === x.id;
          if (head && !xu.parent) {
            const u = { id: nid('u'), parent: '', order: '0', from: '', ref: '', side: xu.side || '' };
            xu.parent = u.id; xu.side = ''; xu.order = '0'; U.set(u.id, u); person.unit = u.id;
          } else throw new Error(head ? x.name + ' already has parents' : 'parents can only be added above the top person');
        }
      }
      P.set(person.id, person); added++; status.push('✓ added');
    } catch (e) { failed++; status.push('✗ ' + e.message); }
  });
  return { people: [...P.values()], units: [...U.values()], status: status, added: added, failed: failed };
}

function txt_(v) { return v instanceof Date ? Utilities.formatDate(v, 'UTC', 'yyyy-MM-dd') : String(v == null ? '' : v).trim(); }
function gen_(v) { const s = txt_(v).toLowerCase(); return /^(m|male|man|boy)/.test(s) ? 'm' : /^(f|female|woman|girl|w)/.test(s) ? 'f' : 'o'; }
function bd_(v) {
  const s = txt_(v), M = 'jan feb mar apr may jun jul aug sep oct nov dec'.split(' '), dim = [31,29,31,30,31,30,31,31,30,31,30,31];
  let m, mo, d;
  if ((m = /^(\d{1,2})\s+([a-z]{3})/i.exec(s))) { d = +m[1]; mo = M.indexOf(m[2].toLowerCase()) + 1; }
  else if ((m = /^([a-z]{3})[a-z]*\.?\s+(\d{1,2})/i.exec(s))) { mo = M.indexOf(m[1].toLowerCase()) + 1; d = +m[2]; }
  else if ((m = /^(\d{1,2})-(\d{1,2})$/.exec(s))) { mo = +m[1]; d = +m[2]; }
  return mo >= 1 && mo <= 12 && d >= 1 && d <= dim[mo - 1] ? ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2) : '';
}
function urls_(v) {
  return txt_(v).split(/[\s,]+/).filter(Boolean).map(u => /^[a-z][a-z0-9+.-]*:/i.test(u) ? u : 'https://' + u)
    .filter(u => /^https?:\/\/[^\s\/]+\.[^\s\/]+/i.test(u)).slice(0, 6).join(' ');
}

// ---------------------------------------------------------------------------
// Tree tab: draws the family as a left-to-right chart (one column per generation).
// ---------------------------------------------------------------------------
const TREE_COLORS = ['#d9ead3', '#fff2cc', '#cfe2f3', '#f4cccc', '#d9d2e9', '#fce5cd'];

function buildTreeSheet() {
  const L = treeLayout_(read_('People', PEOPLE), read_('Units', UNITS));
  if (L.rows < 2) { SpreadsheetApp.getUi().alert('Nothing to show yet. Add some people first.'); return; }
  const ss = SpreadsheetApp.getActive();
  const s = ss.getSheetByName('Tree') || ss.insertSheet('Tree');
  s.getRange(1, 1, s.getMaxRows(), s.getMaxColumns()).breakApart();
  s.clear();
  if (s.getMaxRows() < L.rows) s.insertRowsAfter(s.getMaxRows(), L.rows - s.getMaxRows());
  if (s.getMaxColumns() < L.cols) s.insertColumnsAfter(s.getMaxColumns(), L.cols - s.getMaxColumns());
  const all = s.getRange(1, 1, L.rows, L.cols);
  all.setNumberFormat('@').setValues(L.grid).setBackgrounds(L.bg).setWrap(true).setVerticalAlignment('middle').setFontSize(10);
  all.setBorder(true, true, true, true, true, true, '#b7b7b7', SpreadsheetApp.BorderStyle.SOLID);
  s.getRange(1, 1, 1, L.cols).setFontWeight('bold');
  L.merges.forEach(m => s.getRange(m[0] + 1, m[1] + 1, m[2], m[3]).merge());
  L.headings.forEach(r => s.getRange(r + 1, 1, 1, L.cols).merge().setFontWeight('bold').setWrap(false));
  s.setColumnWidths(1, L.cols, 240);
  s.setFrozenRows(1);
  ss.setActiveSheet(s);
  SpreadsheetApp.getUi().alert('Tree tab updated (' + L.people + ' people). Run Build Tree tab again after changes.');
}

// Pure function: People/Units rows in, grid of text and colours out.
function treeLayout_(people, units) {
  const MON = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ');
  const P = new Map(people.map(p => [p.id, p])), U = new Map(units.map(u => [u.id, u]));
  const mem = {}, kids = {};
  people.slice().sort((a, b) => a.slot - b.slot).forEach(p => { if (U.has(p.unit)) (mem[p.unit] = mem[p.unit] || []).push(p); });
  units.slice().sort((a, b) => a.order - b.order).forEach(u => {
    if (u.parent && U.has(u.parent)) (kids[u.parent] = kids[u.parent] || []).push(u);
  });
  Object.keys(kids).forEach(id => {                       // several spouses: group children by mother
    const ms = mem[id] || [], g = u => { const i = ms.findIndex(p => p.id === u.from); return i > 0 ? i : 1; };
    if (ms.length > 2) kids[id].sort((a, b) => g(a) - g(b));
  });
  const lab = p => {
    const y = [p.born, p.died].filter(Boolean).join('–'), b = /^(\d\d)-(\d\d)$/.exec(p.bday || '');
    return (p.name.trim() || 'Unnamed') + (y ? ' (' + y + ')' : '') + (b ? '  🎂 ' + (+b[2]) + ' ' + MON[+b[1] - 1] : '');
  };
  const text = u => {
    if (u.ref) {
      const p = P.get(u.ref); if (!p) return '';
      const h = (mem[p.unit] || [])[0];
      return '↪ ' + lab(p) + (h && h.id !== p.id ? '  (married ' + h.name.trim() + ')' : '');
    }
    return (mem[u.id] || []).map((p, i) => {
      return (i ? '& ' : '') + lab(p);
    }).join('\n');
  };
  const memo = {}, span = u => {
    if (memo[u.id]) return memo[u.id];
    memo[u.id] = 1;                                       // guards against loops
    const k = kids[u.id] || [];
    return memo[u.id] = k.length ? k.reduce((a, c) => a + span(c), 0) : 1;
  };
  const parentless = units.slice().sort((a, b) => a.order - b.order).filter(u => !(u.parent && U.has(u.parent)) && !u.ref);
  const main = parentless.find(u => !u.side), sections = [];
  if (main) sections.push(['Main family', main]);
  parentless.filter(u => u !== main && !u.side).forEach(u => sections.push(['Other family', u]));
  let row = 1, maxC = 0;
  const cells = [], heads = [], vis = new Set();
  const walk = (u, r, c) => {
    if (vis.has(u.id)) return 1;
    vis.add(u.id);
    cells.push([r, c, span(u), text(u)]);
    maxC = Math.max(maxC, c);
    let rr = r;
    (kids[u.id] || []).forEach(k => { rr += walk(k, rr, c + 1); });
    return span(u);
  };
  sections.forEach(sec => { heads.push([row, sec[0]]); row++; row += walk(sec[1], row, 0); });
  const cols = maxC + 1;
  const grid = Array.from({ length: row }, () => Array(cols).fill(''));
  const bg = Array.from({ length: row }, () => Array(cols).fill('#ffffff'));
  for (let c = 0; c < cols; c++) { grid[0][c] = 'Generation ' + (c + 1); bg[0][c] = '#d0d0d0'; }
  heads.forEach(h => { grid[h[0]][0] = h[1]; for (let c = 0; c < cols; c++) bg[h[0]][c] = '#e8e8e8'; });
  const merges = [];
  cells.forEach(x => {
    grid[x[0]][x[1]] = x[3];
    for (let i = 0; i < x[2]; i++) bg[x[0] + i][x[1]] = TREE_COLORS[x[1] % TREE_COLORS.length];
    if (x[2] > 1) merges.push([x[0], x[1], x[2], 1]);
  });
  return { grid: grid, bg: bg, merges: merges, headings: heads.map(h => h[0]), rows: row, cols: cols, people: people.length };
}

// ---------------------------------------------------------------------------
// Clean-up: remove families that were added as "spouse's parents" in an earlier version.
// ---------------------------------------------------------------------------
function removeInlawFamilies() {
  const people = read_('People', PEOPLE), units = read_('Units', UNITS), r = stripInlaws_(people, units), ui = SpreadsheetApp.getUi();
  if (!r.removedPeople && !r.removedUnits) { ui.alert('No spouse-parent families found.'); return; }
  const ans = ui.alert('This removes ' + r.removedPeople + ' people who were added as parents or siblings of a spouse. It cannot be undone. Continue?', ui.ButtonSet.YES_NO);
  if (ans !== ui.Button.YES) return;
  write_('People', PEOPLE, r.people);
  write_('Units', UNITS, r.units);
  ui.alert('Removed ' + r.removedPeople + ' people.');
}

function stripInlaws_(people, units) {
  const U = new Map(units.map(u => [u.id, u])), kids = {}, gone = new Set();
  units.forEach(u => { if (u.parent && U.has(u.parent)) (kids[u.parent] = kids[u.parent] || []).push(u.id); });
  const mark = id => { if (gone.has(id)) return; gone.add(id); (kids[id] || []).forEach(mark); };
  units.forEach(u => { if (u.side || u.ref) mark(u.id); });
  const keepP = people.filter(p => !gone.has(p.unit));
  return { people: keepP, units: units.filter(u => !gone.has(u.id)), removedPeople: people.length - keepP.length, removedUnits: gone.size };
}

// ---------------------------------------------------------------------------
// Avatar from an image link: the server downloads the picture once and hands it to the
// page, which shrinks it to a small thumbnail. Needs permission to connect to external sites.
// ---------------------------------------------------------------------------
function fetchImage_(url, code) {
  const w = who_(code);
  if (w.locked && !w.me) throw new Error('Not allowed to edit');
  url = String(url || '').trim().replace(/&amp;/g, '&');
  if (!/^https:\/\/[^\s\/]+\.[^\s\/]+(\/|$)/i.test(url) || /^https:\/\/(localhost|\d{1,3}(\.\d{1,3}){3})/i.test(url)) throw new Error('not an image: use a full https link');
  const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true, headers: {
    'User-Agent': 'Mozilla/5.0 (Linux; Android 13) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Mobile Safari/537.36',
    'Accept': 'image/avif,image/webp,image/apng,image/*,*/*;q=0.8', 'Accept-Language': 'en-US,en;q=0.9' } });
  if (r.getResponseCode() !== 200) throw new Error('could not download the image (' + r.getResponseCode() + ')');
  const blob = r.getBlob(), bytes = blob.getBytes();
  let type = String(blob.getContentType() || '').toLowerCase().split(';')[0];
  const b = bytes.slice(0, 12).map(x => x & 255);                      // recognise the picture by its first bytes
  if (b[0] === 255 && b[1] === 216) type = 'image/jpeg';
  else if (b[0] === 137 && b[1] === 80 && b[2] === 78 && b[3] === 71) type = 'image/png';
  else if (b[0] === 71 && b[1] === 73 && b[2] === 70) type = 'image/gif';
  else if (b[0] === 82 && b[1] === 73 && b[2] === 70 && b[3] === 70 && b[8] === 87 && b[9] === 69 && b[10] === 66 && b[11] === 80) type = 'image/webp';
  if (type.indexOf('image/') !== 0) throw new Error('not an image: that link is a web page');
  if (bytes.length > 4000000) throw new Error('image is too large');
  return 'data:' + type + ';base64,' + Utilities.base64Encode(bytes);
}

// Run this once from the Apps Script editor (Run button) to grant the "connect to external sites" permission.
function authorizeImages() {
  UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true });
}
