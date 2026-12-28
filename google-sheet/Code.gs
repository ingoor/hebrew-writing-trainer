/**
 * Hebrew Writing Trainer: keeps the statistics, progress, badges and last 20 texts of all devices in this Google Sheet.
 * The app sends its changes to doPost and gets back what changed elsewhere.
 * How to set it up: see README.md in this folder. Run setup() once, then deploy as a web app.
 *
 * @OnlyCurrentDoc
 */
const APP = 'https://ingoor.github.io/hebrew-writing-trainer/';
const CONNECT = 'Connect';
/* The last four columns of every tab belong to the script and are hidden. */
const HIDDEN = ['Key', 'Data', 'Changed', 'Revision'];
/* One tab per kind of record. Device is always the last visible column. */
const KINDS = {
  p: { tab: 'Texts', head: ['Date', 'Script', 'Mode', 'Letters', 'Wrong', 'Accuracy', 'Minutes', 'Letters/min', 'Finished', 'Device'],
    formats: { 6: '0%', 7: '0.0', 8: '0' },
    show: (v, r) => [date(v.t), script(r), text(v.mode), num(v.k), num(v.e), v.k ? (v.k - v.e) / v.k : '', num(v.ms) / 60000,
      num(v.ms) >= 2000 ? (v.k - v.e) / (v.ms / 60000) : '', v.done ? 'yes' : 'no'] },
  s: { tab: 'Letters', head: ['Date', 'Script', 'Letters tried', 'Wrong', 'Written wrongly', 'Device'], formats: {},
    show: (v, r) => [date(v.t), script(r), tries(v), wrong(v),
      Object.keys(v.miss).sort((a, b) => num(v.miss[b].n) - num(v.miss[a].n)).map(c => c + ' ' + num(v.miss[c].n)).join(', ')] },
  b: { tab: 'Badges', head: ['Earned', 'Script', 'Badge', 'Device'], formats: {}, show: (v, r) => [date(v.t), script(r), lit(text(v.n))] },
  t: { tab: 'Recent texts', head: ['Last used', 'Text', 'Words', 'Source', 'Device'], formats: {},
    show: (v, r) => v ? [date(r.u), lit(v.x.replace(/\s+/g, ' ').slice(0, 500)), v.x.split(/\s+/).filter(w => /[א-ת]/.test(w)).length, v.m === 'auto' ? 'Auto Suggest' : 'Own text']
      : [date(r.u), '(removed)', '', ''] },
  r: { tab: 'Resets', head: ['Date', 'Script', 'What was deleted', 'Device'], formats: {},
    show: (v, r) => [date(v.t), script(r), r.k.split('|')[1] === 's' ? 'Letter statistics' : 'Progress and badges'] }
};

const TEXTS = 20, REMOVED = 100;       // recent texts to keep, and removed ones to remember so that no device brings them back

/* ── Requests from the app ── */
function doGet() {
  return ContentService.createTextOutput('This address is used by the Hebrew Writing Trainer app. There is nothing to see here.');
}

function doPost(e) {
  let answer;
  try {
    const q = JSON.parse(e.postData.contents), props = PropertiesService.getScriptProperties(), key = props.getProperty('KEY');
    if (!key || q.key !== key) answer = { error: 'key' };
    else {
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(25000)) answer = { error: 'busy' };
      else try { answer = sync(q, props, Date.now()); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
    }
  } catch (err) {
    console.error(err && err.stack || err);
    answer = { error: 'script', message: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(answer)).setMimeType(ContentService.MimeType.JSON);
}

/* An item is { y: kind (p, s, b, t or r), c: script ('all' for t), i: id, u: when it changed (ms), v: the record, or null when it was deleted }.
   For p and s the id is the start time of the text, for t it is made from the text itself. A reset (r) deletes everything of its kind up to its time. */
function sync(q, props, now) {
  const book = SpreadsheetApp.getActiveSpreadsheet(), device = text(q.dev).slice(0, 40) || 'unknown', tabs = {};
  let old = num(props.getProperty('REV'));
  for (const y in KINDS) { tabs[y] = read(book, y); old = Math.max(old, tabs[y].rev); }

  const same = new Set();              // sent by this device and stored as sent: no need to send it back
  const answerTo = new Set();          // sent by this device, but the sheet knows better
  const items = (Array.isArray(q.items) ? q.items : []).filter(valid);
  items.sort((a, b) => (b.y === 'r') - (a.y === 'r'));      // resets first
  for (const it of items) {
    const id = it.y + '|' + it.c + '|' + it.i, k = it.c + '|' + it.i, t = tabs[it.y], had = t.byKey.get(k);
    const u = Math.min(num(it.u), now + 6e4), data = it.v ? JSON.stringify(it.v) : '';
    if (gone(tabs, it)) { answerTo.add(id); continue; }
    if (had) {
      if (had.data === data && had.u >= u) { same.add(id); continue; }
      if (!newer(it, u, had)) { answerTo.add(id); continue; }
      Object.assign(had, { data, u, dev: device, dirty: true });
    } else {
      const r = { k, data, u, dev: device, dirty: true };
      t.rows.push(r); t.byKey.set(k, r);
    }
    same.add(id);
    if (it.y === 'r') clearBefore(tabs, it);
  }

  trimTexts(tabs.t);

  const changed = Object.keys(tabs).some(y => tabs[y].cleared || tabs[y].rows.some(r => r.dirty));
  const top = changed ? old + 1 : old;
  if (changed) {
    props.setProperty('REV', String(top));                  // first, so that a revision is never used twice
    for (const y in tabs) write(tabs[y], y, top);
  }
  const uid = props.getProperty('UID');
  /* A device that knows another sheet, or a later state than this one, gets everything */
  const since = q.uid === uid && num(q.since) <= top ? num(q.since) : 0;
  const out = [];
  for (const y in tabs) for (const r of tabs[y].rows) {
    const id = y + '|' + r.k;
    if (same.has(id) || !(r.rev > since || answerTo.has(id))) continue;
    const cut = r.k.indexOf('|');
    out.push({ y, c: r.k.slice(0, cut), i: r.k.slice(cut + 1), u: r.u, v: json(r.data) });
  }
  return { ok: true, texts: true, uid, rev: top, url: book.getUrl(), items: out };
}

function valid(it) {
  if (!it || !KINDS[it.y] || (it.y === 't' ? it.c !== 'all' : it.c !== 'cursive' && it.c !== 'print') || !/^[\w-]{1,40}$/.test(String(it.i))) return false;
  const v = it.v;
  if (v === null) return it.y === 's' || it.y === 't';
  if (!v || typeof v !== 'object' || !num(v.t) || JSON.stringify(v).length > 40000) return false;
  if (it.y === 'p') return typeof v.k === 'number' && typeof v.e === 'number';
  if (it.y === 's') return !!v.att && typeof v.att === 'object' && !!v.miss && typeof v.miss === 'object';
  if (it.y === 't') return typeof v.x === 'string' && !!v.x.trim();
  return it.y === 'b' || it.i === 's' || it.i === 'p';
}
/* Which of two versions of a record counts */
function newer(it, u, had) {
  const v = json(had.data);
  if (it.y === 'r') return it.v.t > (v ? v.t : 0);
  if (it.y === 'b') return !v || it.v.t < v.t;              // the first time it was earned
  if (u !== had.u || it.y === 't') return u > had.u;
  return size(it.y, it.v) > size(it.y, v);                  // from before syncing: the more complete one
}
function size(y, v) { return !v ? 0 : y === 'p' ? num(v.k) : tries(v); }

/* Was this record deleted by a reset? */
function gone(tabs, it) {
  if (it.y === 'r' || it.y === 't') return false;
  const r = tabs.r.byKey.get(it.c + '|' + (it.y === 's' ? 's' : 'p')), v = r && json(r.data);
  return !!v && num(it.y === 'b' ? it.v.t : it.i) <= v.t;
}
function clearBefore(tabs, reset) {
  for (const y of reset.i === 's' ? ['s'] : ['p', 'b']) {
    const t = tabs[y], n = t.rows.length;
    t.rows = t.rows.filter(r => {
      const p = r.k.split('|'), v = json(r.data);
      return p[0] !== reset.c || (y === 'b' ? num(v && v.t) : num(p[1])) > reset.v.t;
    });
    if (t.rows.length === n) continue;
    t.byKey = new Map(t.rows.map(r => [r.k, r]));
    t.cleared = true;
  }
}

/* Keeps the newest texts. Every device does the same with its own list. */
function trimTexts(t) {
  const newest = t.rows.slice().sort((a, b) => b.u - a.u);
  const keep = new Set(newest.filter(r => r.data).slice(0, TEXTS).concat(newest.filter(r => !r.data).slice(0, REMOVED)));
  if (keep.size === t.rows.length) return;
  t.rows = t.rows.filter(r => keep.has(r));
  t.byKey = new Map(t.rows.map(r => [r.k, r]));
  t.cleared = true;
}

/* ── Reading and writing the tabs ── */
function read(book, y) {
  /* Sheets from before this tab existed get it by themselves */
  const sheet = book.getSheetByName(KINDS[y].tab) || (y === 't' ? prepare(book, y) : null), n = KINDS[y].head.length, rows = [], byKey = new Map();
  if (!sheet) throw new Error('The tab "' + KINDS[y].tab + '" is missing. Run setup again.');
  const last = sheet.getLastRow();
  let rev = 0;
  if (last > 1) sheet.getRange(2, 1, last - 1, n + HIDDEN.length).getValues().forEach((c, i) => {
    const r = { at: i + 2, dev: text(c[n - 1]), k: text(c[n]), data: text(c[n + 1]), u: num(c[n + 2]), rev: num(c[n + 3]) };
    if (!r.k || byKey.has(r.k) || (r.data && !json(r.data))) return;
    rev = Math.max(rev, r.rev); byKey.set(r.k, r); rows.push(r);
  });
  return { sheet, last, rows, byKey, rev, cleared: false };
}

/* Writes changed rows in place and new ones at the end. After a reset the whole tab is written again. */
function write(t, y, rev) {
  const kind = KINDS[y], width = kind.head.length + HIDDEN.length, sheet = t.sheet;
  if (t.cleared) {
    if (t.last > 1) sheet.getRange(2, 1, t.last - 1, width).clearContent();
    t.rows.forEach(r => { r.at = 0; });
  }
  const line = r => {
    if (r.dirty) r.rev = rev;
    const v = json(r.data), shown = v || y === 't' ? kind.show(v, r) : [date(r.k.split('|')[1]), script(r), 0, 0, '(deleted)'];
    return shown.concat([lit(r.dev), lit(r.k), lit(r.data), r.u, r.rev]);
  };
  const add = [];
  for (const r of t.rows) {
    if (!r.at) add.push(line(r));
    else if (r.dirty) sheet.getRange(r.at, 1, 1, width).setValues([line(r)]);
  }
  if (!add.length) return;
  const from = t.cleared ? 2 : t.last + 1, short = from + add.length - 1 - sheet.getMaxRows();
  if (short > 0) sheet.insertRowsAfter(sheet.getMaxRows(), short + 200);
  sheet.getRange(from, 1, add.length, width).setValues(add);
  if (from + add.length > 3) sheet.getRange(2, 1, from + add.length - 2, width).sort({ column: 1, ascending: true });
}

/* ── Small helpers ── */
function num(x) { const n = Number(x); return isFinite(n) && n > 0 ? n : 0; }
function text(x) { return x == null ? '' : String(x); }
/* The leading apostrophe makes Sheets keep the text as it is, so that it never turns into a formula, number or date */
function lit(s) { return s ? "'" + s : ''; }
function json(x) { try { return JSON.parse(x); } catch (e) { return null; } }
function date(t) { return new Date(num(t)); }
function script(r) { return r.k.indexOf('print|') === 0 ? 'Print' : 'Cursive'; }
function tries(v) { return Object.keys(v.att).reduce((a, c) => a + num(v.att[c]), 0); }
function wrong(v) { return Object.keys(v.miss).reduce((a, c) => a + num(v.miss[c] && v.miss[c].n), 0); }

/* ── Run once: prepares the tabs and makes the secret key. Running it again changes nothing that is already there. ── */
function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet(), props = PropertiesService.getScriptProperties();
  if (!props.getProperty('KEY')) props.setProperty('KEY', secret());
  if (!props.getProperty('UID')) props.setProperty('UID', Utilities.getUuid());
  Object.keys(KINDS).forEach(y => prepare(book, y));
  showConnect(book, props);
}

function prepare(book, y) {
  const kind = KINDS[y], n = kind.head.length, s = book.getSheetByName(kind.tab) || book.insertSheet(kind.tab, Object.keys(KINDS).indexOf(y)), rows = s.getMaxRows() - 1;
  if (s.getMaxColumns() < n + HIDDEN.length) s.insertColumnsAfter(s.getMaxColumns(), n + HIDDEN.length - s.getMaxColumns());
  s.getRange(1, 1, 1, n + HIDDEN.length).setValues([kind.head.concat(HIDDEN)]).setFontWeight('bold');
  s.setFrozenRows(1);
  s.getRange(2, 1, rows, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  for (const c in kind.formats) s.getRange(2, Number(c), rows, 1).setNumberFormat(kind.formats[c]);
  s.getRange(2, n, rows, 3).setNumberFormat('@');
  s.getRange(2, n + 3, rows, 2).setNumberFormat('0');
  s.setColumnWidth(1, 140);
  if (y === 't') s.setColumnWidth(2, 480);
  s.hideColumns(n + 1, HIDDEN.length);
  if (!s.getProtections(SpreadsheetApp.ProtectionType.SHEET).length)
    s.protect().setDescription('Filled in by the Hebrew Writing Trainer').setWarningOnly(true);
  return s;
}

/* Run this if the link got into the wrong hands: the old link stops working, and every device has to connect again. */
function newKey() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('KEY', secret());
  showConnect(SpreadsheetApp.getActiveSpreadsheet(), props);
}
function secret() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40); }
function showConnect(book, props) {
  const s = book.getSheetByName(CONNECT) || book.insertSheet(CONNECT, Object.keys(KINDS).length);
  s.setColumnWidth(1, 220); s.setColumnWidth(2, 720);
  s.getRange('A1:A4').setValues([['Connect a device'], ['1. Web app address'], ['2. Secret key'], ['3. Link for your devices']]);
  s.getRange('A1').setFontWeight('bold');
  s.getRange('B1').setValue('Paste the web app address in B2. Then open this sheet on each device and tap the link in B4. Keep the link private.');
  s.getRange('B3').setValue("'" + props.getProperty('KEY'));
  s.getRange('B4').setFormula('=IFERROR(HYPERLINK("' + APP + '#sync="&REGEXEXTRACT(B2,"/s/([A-Za-z0-9_-]+)")&"."&B3),"Paste the web app address in B2 first")');
  s.getRange('B1:B4').setWrap(true);
}
