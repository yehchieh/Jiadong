/**
 * 金色記憶球 —— 再發商店回憶資料後台
 * 貼到 Google 試算表的「擴充功能 → Apps Script」裡使用。
 *
 * 試算表會自動建立兩個工作表：
 *   notes  便條（文字、手寫或照片）
 *   items  記憶罐裡的物件與留言
 * 手寫便條與照片會存在雲端硬碟的「再發記憶球-便條照片」資料夾。
 * 想讓某一則不出現在網頁上：把那一列最後的「hidden」打勾即可。
 */

const NOTE_COLS = ['id', 'time', 'name', 'text', 'imageId', 'color', 'x', 'y', 'r', 'z', 'hidden'];
const ITEM_COLS = ['id', 'time', 'kind', 'label', 'name', 'msg', 'hidden'];
const KINDS = ['marble', 'candy', 'abacus', 'ledger', 'soda', 'sign', 'tobacco', 'maltose', 'card', 'lucky', 'match', 'copter', 'other'];
const MAX_IMAGE_CHARS = 1500000; // 約 1MB 的圖片

/** 第一次先手動執行這個函式，完成授權並建立工作表與資料夾 */
function setup() {
  getSheet_('notes', NOTE_COLS);
  getSheet_('items', ITEM_COLS);
  getFolder_();
}

function doGet() {
  const notes = readRows_(getSheet_('notes', NOTE_COLS), NOTE_COLS)
    .filter(n => n.id && n.hidden !== true)
    .map(n => ({
      id: String(n.id), t: toTime_(n.time), name: String(n.name || ''), text: String(n.text || ''),
      imageId: String(n.imageId || ''), c: Number(n.color) || 0,
      x: Number(n.x) || 0, y: Number(n.y) || 0, r: Number(n.r) || 0, z: Number(n.z) || 0
    }));
  const items = readRows_(getSheet_('items', ITEM_COLS), ITEM_COLS)
    .filter(i => i.id && i.hidden !== true)
    .map(i => ({
      id: String(i.id), t: toTime_(i.time), kind: String(i.kind || 'other'), label: String(i.label || ''),
      name: String(i.name || ''), msg: String(i.msg || '')
    }));
  return json_({ ok: true, notes: notes, items: items });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.action === 'addNote') return json_(addNote_(b));
    if (b.action === 'addItem') return json_(addItem_(b));
    if (b.action === 'moveNote') return json_(moveNote_(b));
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function addNote_(b) {
  const id = newId_('n');
  const text = clean_(b.text, 120);
  let imageId = '';
  if (b.img) {
    const m = String(b.img).match(/^data:image\/(png|jpeg|webp);base64,([A-Za-z0-9+/=]+)$/);
    if (!m) throw new Error('bad image');
    if (b.img.length > MAX_IMAGE_CHARS) throw new Error('image too large');
    const ext = m[1] === 'jpeg' ? 'jpg' : m[1];
    const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), 'image/' + m[1], id + '.' + ext);
    const file = getFolder_().createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    imageId = file.getId();
  }
  if (!text && !imageId) throw new Error('empty note');
  const note = {
    id: id, t: Date.now(), name: clean_(b.name, 20), text: text, imageId: imageId,
    c: clampInt_(b.c, 0, 4), x: clampNum_(b.x, 0, 90), y: clampNum_(b.y, 0, 82),
    r: clampNum_(b.r, -8, 8), z: Date.now()
  };
  const sh = getSheet_('notes', NOTE_COLS);
  sh.appendRow([note.id, new Date(), safe_(note.name), safe_(note.text), note.imageId, note.c, note.x, note.y, note.r, note.z, false]);
  sh.getRange(sh.getLastRow(), NOTE_COLS.length).insertCheckboxes();
  return { ok: true, note: note };
}

function addItem_(b) {
  const kind = KINDS.indexOf(b.kind) >= 0 ? b.kind : 'other';
  const msg = clean_(b.msg, 140);
  if (!msg) throw new Error('empty message');
  const item = {
    id: newId_('i'), t: Date.now(), kind: kind,
    label: kind === 'other' ? clean_(b.label, 12) : '', name: clean_(b.name, 20), msg: msg
  };
  const sh = getSheet_('items', ITEM_COLS);
  sh.appendRow([item.id, new Date(), item.kind, safe_(item.label), safe_(item.name), safe_(item.msg), false]);
  sh.getRange(sh.getLastRow(), ITEM_COLS.length).insertCheckboxes();
  return { ok: true, item: item };
}

function moveNote_(b) {
  const sh = getSheet_('notes', NOTE_COLS);
  const cell = sh.getRange('A:A').createTextFinder(String(b.id || '')).matchEntireCell(true).findNext();
  if (!cell || cell.getRow() === 1) throw new Error('not found');
  const row = cell.getRow();
  sh.getRange(row, 7, 1, 2).setValues([[clampNum_(b.x, 0, 90), clampNum_(b.y, 0, 82)]]);
  sh.getRange(row, 10).setValue(Number(b.z) || Date.now());
  return { ok: true };
}

/* ---------- helpers ---------- */
function getSheet_(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(cols);
    sh.setFrozenRows(1);
  }
  return sh;
}
function getFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('再發記憶球-便條照片');
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}
function readRows_(sh, cols) {
  const v = sh.getDataRange().getValues();
  v.shift();
  return v.map(r => { const o = {}; cols.forEach((c, i) => o[c] = r[i]); return o; });
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function newId_(p) { return p + Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }
function clean_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b-\u001f]/g, '').trim().slice(0, n); }
function safe_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; } // 避免被試算表當成公式
function clampNum_(v, a, b) { const n = Number(v); return isFinite(n) ? Math.min(b, Math.max(a, Math.round(n * 100) / 100)) : a; }
function clampInt_(v, a, b) { return Math.round(clampNum_(v, a, b)); }
function toTime_(d) { return d instanceof Date ? d.getTime() : (Number(d) || 0); }
