/**
 * Lift & Glow — Stock & Cash web app (data side)
 * ------------------------------------------------------------
 * Lives in the Apps Script project bound to the
 * "Lift & Glow – Shift Reports" Google Sheet.
 * The page itself is hosted on GitHub Pages and talks to this
 * script through doPost (see api_ below).
 *
 * Tabs it creates and uses:
 *   Stock           – ID, Item, Quantity, Last updated, Category
 *   Stock Log       – every change (stock and cash), newest at the bottom
 *   Cash            – one row per date: Date, Cash in register (AED), Saved at
 *   Monthly Summary – rebuilt after every change: per month, per item,
 *                     how much was added and used, and stock at month end
 */

const TZ = 'Asia/Dubai';
const SHEETS = { stock: 'Stock', log: 'Stock Log', cash: 'Cash', summary: 'Monthly Summary' };
const CATEGORIES = ['Powder', 'Fruits', 'Fizzy drinks', 'Coffee', 'Liquid', 'Extra', 'Gym accessories', 'Supplies'];
const OTHER = 'Other';

/* ---------------- Web app ---------------- */

function doGet(e) {
  ensureSheets_();
  if (e && e.parameter && e.parameter.fn) {
    let args = [];
    try { args = JSON.parse(e.parameter.args || '[]'); } catch (err) {}
    return api_(e.parameter.fn, args);
  }
  return HtmlService.createHtmlOutput(
    '<p style="font-family:sans-serif;padding:24px">Lift &amp; Glow app moved to ' +
    '<a href="https://taskroy.github.io/liftandglow/" target="_top">taskroy.github.io/liftandglow</a></p>')
    .setTitle('Lift & Glow — Stock');
}

/** The page sends POST {fn, args} as plain text and gets JSON back. */
function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) {}
  return api_(body.fn, body.args || []);
}

const API_FUNCTIONS = {
  getItems: getItems, addItem: addItem, editItem: editItem, deleteItem: deleteItem,
  saveMovement: saveMovement, saveCash: saveCash, getCash: getCash, getRecent: getRecent,
  getHome: getHome
};

function api_(fn, args) {
  let out;
  try {
    if (!Object.prototype.hasOwnProperty.call(API_FUNCTIONS, fn)) throw new Error('Unknown action');
    out = { ok: true, result: API_FUNCTIONS[fn].apply(null, Array.isArray(args) ? args : []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Run from the editor to create tabs and rebuild the Monthly Summary. */
function setup() { ensureSheets_(); rebuildMonthlySummary(); }

/* ---------------- Stock ---------------- */

function getItems() {
  ensureSheets_();
  return readItems_().map(r => ({ id: r.id, name: r.name, qty: r.qty, cat: r.cat }));
}

/** Home page: recent changes in one call. */
function getHome() {
  // first visit after an update: build the Monthly Summary if it's still empty
  try { if (sheet_(SHEETS.summary) && sheet_(SHEETS.summary).getLastRow() <= 1) withLock_(() => null, true); } catch (e) {}
  return { recent: getRecent(60) };
}

function addItem(name, qty, cat) {
  name = cleanName_(name);
  qty = toQty_(qty);
  cat = cleanCat_(cat);
  if (!name) throw new Error('Write the item name');
  return withLock_(() => {
    if (readItems_().some(r => r.name.toLowerCase() === name.toLowerCase())) {
      throw new Error('"' + name + '" is already in the list');
    }
    const id = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    const now = new Date();
    sheet_(SHEETS.stock).appendRow([id, name, qty, now, cat]);
    log_(now, 'New item', name, qty, qty, id);
    return getItems();
  }, true);
}

function editItem(id, name, qty, cat) {
  name = cleanName_(name);
  qty = toQty_(qty);
  cat = cleanCat_(cat);
  if (!name) throw new Error('Write the item name');
  return withLock_(() => {
    const items = readItems_();
    const it = items.find(r => r.id === String(id));
    if (!it) throw new Error('Item not found');
    if (items.some(r => r.id !== it.id && r.name.toLowerCase() === name.toLowerCase())) {
      throw new Error('"' + name + '" is already in the list');
    }
    const now = new Date();
    sheet_(SHEETS.stock).getRange(it.row, 2, 1, 4).setValues([[name, qty, now, cat]]);
    if (name !== it.name) log_(now, 'Renamed', it.name + ' → ' + name, '', qty, it.id);
    if (qty !== it.qty) log_(now, 'Stock edited', name, qty - it.qty, qty, it.id);
    if (cat !== it.cat) log_(now, 'Category changed', name + ' → ' + cat, '', qty, it.id);
    return getItems();
  }, true);
}

function deleteItem(id) {
  return withLock_(() => {
    const it = readItems_().find(r => r.id === String(id));
    if (it) {
      sheet_(SHEETS.stock).deleteRow(it.row);
      log_(new Date(), 'Deleted', it.name, -it.qty, 0, it.id);
    }
    return getItems();
  }, true);
}

/** Add/Received (mode "in") or Out/Discard (mode "out"). changes = { itemId: positiveNumber } */
function saveMovement(mode, changes) {
  const isIn = mode === 'in';
  changes = changes || {};
  return withLock_(() => {
    const sh = sheet_(SHEETS.stock);
    const now = new Date();
    let saved = 0;
    readItems_().forEach(it => {
      const n = toQty_(changes[it.id]);
      if (!n) return;
      const delta = isIn ? n : -Math.min(n, it.qty);
      if (!delta) return;
      const after = it.qty + delta;
      sh.getRange(it.row, 3, 1, 2).setValues([[after, now]]);
      log_(now, isIn ? 'Received' : 'Out / discard', it.name, delta, after, it.id);
      saved++;
    });
    return { saved: saved, items: getItems() };
  }, true);
}

/* ---------------- Cash ---------------- */

/** One row per date: saving the same date again updates it. */
function saveCash(date, amount) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date || ''))) throw new Error('Pick a date');
  const a = Number(amount);
  if (amount === '' || amount === null || isNaN(a) || a < 0) throw new Error('Write the cash amount');
  const value = Math.round(a * 100) / 100;
  return withLock_(() => {
    const sh = sheet_(SHEETS.cash);
    const now = new Date();
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
    let found = -1, old = null;
    rows.forEach((r, i) => { if (dateStr_(r[0]) === date) { found = i + 2; old = Number(r[1]); } });
    if (found > 0) {
      sh.getRange(found, 2, 1, 2).setValues([[value, now]]);
      log_(now, 'Cash updated', 'Cash for ' + date, value, '', 'cash', old);
    } else {
      sh.appendRow(["'" + date, value, now]);
      log_(now, 'Cash saved', 'Cash for ' + date, value, '', 'cash');
    }
    return getCash();
  }, true);
}

function getCash() {
  ensureSheets_();
  const sh = sheet_(SHEETS.cash);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .map(r => ({ date: dateStr_(r[0]), amount: Number(r[1]) || 0 }))
    .filter(r => r.date)
    .sort((a, b) => a.date < b.date ? 1 : -1)
    .slice(0, 14);
}

/* ---------------- Recent changes ---------------- */

function getRecent(limit) {
  ensureSheets_();
  limit = Math.min(Number(limit) || 60, 200);
  const sh = sheet_(SHEETS.log);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const start = Math.max(2, last - limit + 1);
  return sh.getRange(start, 1, last - start + 1, 8).getValues().reverse().map(r => ({
    when: r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd HH:mm') : String(r[0]),
    action: String(r[2]), item: String(r[3]), change: r[4], after: r[5], old: r[7]
  }));
}

/* ---------------- Monthly Summary ---------------- */

function rebuildMonthlySummary() {
  const items = readItems_();
  const byId = {}, byName = {};
  items.forEach(it => { byId[it.id] = it; byName[it.name.toLowerCase()] = it; });

  const logSh = sheet_(SHEETS.log);
  const logRows = logSh.getLastRow() > 1 ? logSh.getRange(2, 1, logSh.getLastRow() - 1, 7).getValues() : [];

  // months[ym][key] = {name, cat, added, start, used, corrected, end}
  const months = {}, monthCash = {}, lastAfter = {}, meta = {};
  const keyOf = (r) => {
    const id = String(r[6] || '');
    if (id && id !== 'cash') return id;
    const nm = String(r[3]).toLowerCase();
    return byName[nm] ? byName[nm].id : 'name:' + nm;
  };

  logRows.forEach(r => {
    const when = r[0] instanceof Date ? r[0] : null;
    if (!when) return;
    const ym = Utilities.formatDate(when, TZ, 'yyyy-MM');
    const action = String(r[2]);
    if (action.indexOf('Cash') === 0) return;      // cash handled from the Cash tab
    if (action === 'Renamed' || action === 'Category changed') return;
    const key = keyOf(r);
    const ch = Number(r[4]) || 0, after = Number(r[5]) || 0;
    if (!meta[key]) meta[key] = { name: String(r[3]) };
    meta[key].name = String(r[3]);
    months[ym] = months[ym] || {};
    const m = months[ym][key] = months[ym][key] || { start: 0, added: 0, used: 0, corrected: 0, end: null };
    if (action === 'New item') m.start += ch;
    else if (action === 'Received') m.added += ch;
    else if (action === 'Out / discard') m.used += -ch;
    else if (action === 'Stock edited') m.corrected += ch;
    else if (action === 'Deleted') m.corrected += ch;
    m.end = after;
    lastAfter[key] = after;
  });

  const cashSh = sheet_(SHEETS.cash);
  if (cashSh.getLastRow() > 1) {
    cashSh.getRange(2, 1, cashSh.getLastRow() - 1, 2).getValues().forEach(r => {
      const d = dateStr_(r[0]); if (!d) return;
      const ym = d.slice(0, 7);
      monthCash[ym] = monthCash[ym] || { n: 0, total: 0 };
      monthCash[ym].n++; monthCash[ym].total += Number(r[1]) || 0;
    });
  }

  const allMonths = Object.keys(Object.assign({}, months, monthCash)).sort().reverse();
  const sh = sheet_(SHEETS.summary);
  sh.clear();
  const out = [], fmt = [];   // fmt: [rowIndex, type]
  const W = 7;
  const pad = a => { while (a.length < W) a.push(''); return a; };
  out.push(pad(['Lift & Glow — Monthly Summary', '', '', '', '', '', 'Updated ' + Utilities.formatDate(new Date(), TZ, 'd MMM yyyy HH:mm')]));
  fmt.push([out.length, 'title']);
  out.push(pad(['']));

  // stock at month end carries over for items with no activity that month
  const runningEnd = {};
  const monthsAsc = allMonths.slice().reverse();
  const endByMonth = {};
  monthsAsc.forEach(ym => {
    Object.keys(months[ym] || {}).forEach(k => { runningEnd[k] = months[ym][k].end; });
    endByMonth[ym] = Object.assign({}, runningEnd);
  });

  allMonths.forEach(ym => {
    const label = Utilities.formatDate(new Date(ym + '-15T12:00:00'), TZ, 'MMMM yyyy');
    out.push(pad([label])); fmt.push([out.length, 'month']);
    out.push(['Category', 'Item', 'Starting stock (new items)', 'Added / received', 'Used / discarded', 'Corrections', 'Stock at month end']);
    fmt.push([out.length, 'head']);
    const keys = Object.keys(endByMonth[ym] || {});
    const rows = keys.map(k => {
      const it = byId[k];
      const m = (months[ym] || {})[k] || { start: 0, added: 0, used: 0, corrected: 0 };
      return [it ? it.cat : OTHER, it ? it.name : (meta[k] ? meta[k].name : k) + (it ? '' : ' (deleted)'),
              m.start || '', m.added || '', m.used || '', m.corrected || '', endByMonth[ym][k]];
    }).filter(r => r[2] !== '' || r[3] !== '' || r[4] !== '' || r[5] !== '' || r[6] !== 0);
    rows.sort((a, b) => catIndex_(a[0]) - catIndex_(b[0]) || String(a[1]).localeCompare(String(b[1])));
    let tA = 0, tU = 0;
    rows.forEach(r => { out.push(r); tA += Number(r[3]) || 0; tU += Number(r[4]) || 0; });
    out.push(['', 'TOTAL', '', tA, tU, '', '']); fmt.push([out.length, 'total']);
    const c = monthCash[ym];
    out.push(pad(['Cash', c ? (c.n + ' day' + (c.n === 1 ? '' : 's') + ' counted') : 'No cash entered', '', '', '', '',
                  c ? 'AED ' + (Math.round(c.total * 100) / 100) : ''])); fmt.push([out.length, 'cash']);
    out.push(pad(['']));
  });

  if (!allMonths.length) out.push(pad(['No stock changes yet.']));
  sh.getRange(1, 1, out.length, W).setValues(out);
  fmt.forEach(([row, type]) => {
    const rg = sh.getRange(row, 1, 1, W);
    if (type === 'title') rg.setFontWeight('bold').setFontSize(14);
    if (type === 'month') rg.setFontWeight('bold').setFontSize(13).setBackground('#111111').setFontColor('#ffffff');
    if (type === 'head') rg.setFontWeight('bold').setBackground('#ffd6ec').setWrap(true);
    if (type === 'total') rg.setFontWeight('bold').setBackground('#f3f3f3');
    if (type === 'cash') rg.setFontWeight('bold').setBackground('#e2f4ea');
  });
  sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 300);
  for (let c = 3; c <= W; c++) sh.setColumnWidth(c, 130);
  sh.setFrozenRows(1);
}

/* ---------------- Helpers ---------------- */

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  make_(ss, SHEETS.stock, ['ID', 'Item', 'Quantity', 'Last updated', 'Category']);
  make_(ss, SHEETS.log, ['When', 'Date', 'Action', 'Item', 'Change', 'Stock after', 'Item ID', 'Old value']);
  make_(ss, SHEETS.cash, ['Date', 'Cash in register (AED)', 'Saved at']);
  make_(ss, SHEETS.summary, ['Lift & Glow — Monthly Summary']);
  // older sheets: add the new header cells if missing
  const st = ss.getSheetByName(SHEETS.stock);
  if (st.getRange(1, 5).getValue() !== 'Category') st.getRange(1, 5).setValue('Category').setFontWeight('bold').setBackground('#ffd6ec');
  const lg = ss.getSheetByName(SHEETS.log);
  if (lg.getRange(1, 7).getValue() !== 'Item ID') lg.getRange(1, 7, 1, 2).setValues([['Item ID', 'Old value']]).setFontWeight('bold').setBackground('#ffd6ec');
}

function make_(ss, name, headers) {
  if (ss.getSheetByName(name)) return;
  const sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#ffd6ec');
  sh.setFrozenRows(1);
}

function sheet_(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }

function readItems_() {
  const sh = sheet_(SHEETS.stock);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  let fixed = false;
  rows.forEach(r => { if (!r[0] && r[1]) { r[0] = Utilities.getUuid().replace(/-/g, '').slice(0, 10); fixed = true; } });
  if (fixed) sh.getRange(2, 1, rows.length, 1).setValues(rows.map(r => [r[0]]));
  return rows.map((r, i) => ({ row: i + 2, id: String(r[0]), name: String(r[1]).trim(), qty: toQty_(r[2]), cat: cleanCat_(r[4]) }))
             .filter(r => r.name);
}

function log_(when, action, item, change, after, id, old) {
  sheet_(SHEETS.log).appendRow([when, "'" + Utilities.formatDate(when, TZ, 'yyyy-MM-dd'), action, item, change, after,
                                id || '', old === undefined || old === null ? '' : old]);
}

function cleanName_(v) { return String(v || '').replace(/\s+/g, ' ').trim(); }
function cleanCat_(v) {
  const s = String(v || '').trim().toLowerCase();
  const hit = CATEGORIES.find(c => c.toLowerCase() === s);
  return hit || OTHER;
}
function catIndex_(c) { const i = CATEGORIES.indexOf(c); return i < 0 ? 99 : i; }
function dateStr_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '').replace(/^'/, ''); }

function toQty_(v) {
  const n = Number(v);
  return isNaN(n) || n < 0 ? 0 : Math.round(n * 100) / 100;
}

/** Runs fn under the script lock; rebuilds the Monthly Summary after changes. */
function withLock_(fn, rebuild) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    ensureSheets_();
    const res = fn();
    if (rebuild) { try { rebuildMonthlySummary(); } catch (e) { console.error(e); } }
    return res;
  } finally { lock.releaseLock(); }
}
