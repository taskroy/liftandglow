/**
 * Lift & Glow — Stock & Cash web app
 * ------------------------------------------------------------
 * Lives in the Apps Script project bound to the
 * "Lift & Glow – Shift Reports" Google Sheet.
 *
 * Tabs it creates and uses:
 *   Stock      – one row per item: ID, Item, Quantity, Last updated
 *   Stock Log  – every change: new item, received, out/discard, edit, delete
 *   Cash       – one row per cash count: Date, Amount (AED), Saved at
 */

const TZ = 'Asia/Dubai';
const SHEETS = { stock: 'Stock', log: 'Stock Log', cash: 'Cash' };

/* ---------------- Web app ---------------- */

function doGet(e) {
  ensureSheets_();
  if (e && e.parameter && e.parameter.fn) {
    let args = [];
    try { args = JSON.parse(e.parameter.args || '[]'); } catch (err) {}
    return api_(e.parameter.fn, args);
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Lift & Glow — Stock')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Data door for the page hosted on GitHub Pages.
 * The page sends POST {fn, args} as plain text and gets JSON back.
 */
function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) {}
  return api_(body.fn, body.args || []);
}

const API_FUNCTIONS = { getItems, addItem, editItem, deleteItem, saveMovement, saveCash, getCash };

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

/** Run once from the editor to create the tabs. */
function setup() { ensureSheets_(); }

/* ---------------- Stock ---------------- */

/** All items, in the order they were added. */
function getItems() {
  ensureSheets_();
  return readItems_().map(r => ({ id: r.id, name: r.name, qty: r.qty }));
}

/** New item from the Current Stock page. */
function addItem(name, qty) {
  name = String(name || '').trim();
  qty = toQty_(qty);
  if (!name) throw new Error('Write the item name');
  return withLock_(() => {
    if (readItems_().some(r => r.name.toLowerCase() === name.toLowerCase())) {
      throw new Error('"' + name + '" is already in the list');
    }
    const id = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    const now = new Date();
    sheet_(SHEETS.stock).appendRow([id, name, qty, now]);
    log_(now, 'New item', name, qty, qty);
    return getItems();
  });
}

/** Pencil: rename and/or set the stock number. */
function editItem(id, name, qty) {
  name = String(name || '').trim();
  qty = toQty_(qty);
  if (!name) throw new Error('Write the item name');
  return withLock_(() => {
    const items = readItems_();
    const it = items.find(r => r.id === String(id));
    if (!it) throw new Error('Item not found');
    if (items.some(r => r.id !== it.id && r.name.toLowerCase() === name.toLowerCase())) {
      throw new Error('"' + name + '" is already in the list');
    }
    const now = new Date();
    sheet_(SHEETS.stock).getRange(it.row, 2, 1, 3).setValues([[name, qty, now]]);
    if (name !== it.name) log_(now, 'Renamed', it.name + ' → ' + name, '', qty);
    if (qty !== it.qty) log_(now, 'Stock edited', name, qty - it.qty, qty);
    return getItems();
  });
}

function deleteItem(id) {
  return withLock_(() => {
    const it = readItems_().find(r => r.id === String(id));
    if (it) {
      sheet_(SHEETS.stock).deleteRow(it.row);
      log_(new Date(), 'Deleted', it.name, -it.qty, 0);
    }
    return getItems();
  });
}

/**
 * Save from Add/Received (mode "in") or Out/Discard (mode "out").
 * changes = { itemId: positiveNumber, ... }
 */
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
      const delta = isIn ? n : -Math.min(n, it.qty);   // never below 0
      if (!delta) return;
      const after = it.qty + delta;
      sh.getRange(it.row, 3, 1, 2).setValues([[after, now]]);
      log_(now, isIn ? 'Received' : 'Out / discard', it.name, delta, after);
      saved++;
    });
    return { saved: saved, items: getItems() };
  });
}

/* ---------------- Cash ---------------- */

function saveCash(date, amount) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date || ''))) throw new Error('Pick a date');
  const a = Number(amount);
  if (amount === '' || amount === null || isNaN(a) || a < 0) throw new Error('Write the cash amount');
  return withLock_(() => {
    sheet_(SHEETS.cash).appendRow(["'" + date, Math.round(a * 100) / 100, new Date()]);
    return getCash();
  });
}

/** Last 14 cash counts, newest first. */
function getCash() {
  ensureSheets_();
  const sh = sheet_(SHEETS.cash);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    .map(r => ({ date: r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') : String(r[0]),
                 amount: Number(r[1]) || 0 }))
    .reverse().slice(0, 14);
}

/* ---------------- Helpers ---------------- */

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  make_(ss, SHEETS.stock, ['ID', 'Item', 'Quantity', 'Last updated']);
  make_(ss, SHEETS.log, ['When', 'Date', 'Action', 'Item', 'Change', 'Stock after']);
  make_(ss, SHEETS.cash, ['Date', 'Cash in register (AED)', 'Saved at']);
}

function make_(ss, name, headers) {
  if (ss.getSheetByName(name)) return;
  const sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#ffd6ec');
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, headers.length);
}

function sheet_(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }

function readItems_() {
  const sh = sheet_(SHEETS.stock);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  let fixed = false;
  rows.forEach(r => { if (!r[0] && r[1]) { r[0] = Utilities.getUuid().replace(/-/g, '').slice(0, 10); fixed = true; } });
  if (fixed) sh.getRange(2, 1, rows.length, 3).setValues(rows);
  return rows.map((r, i) => ({ row: i + 2, id: String(r[0]), name: String(r[1]).trim(), qty: toQty_(r[2]) }))
             .filter(r => r.name);
}

function log_(when, action, item, change, after) {
  sheet_(SHEETS.log).appendRow([when, "'" + Utilities.formatDate(when, TZ, 'yyyy-MM-dd'), action, item, change, after]);
}

function toQty_(v) {
  const n = Number(v);
  return isNaN(n) || n < 0 ? 0 : Math.round(n * 100) / 100;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { ensureSheets_(); return fn(); } finally { lock.releaseLock(); }
}
