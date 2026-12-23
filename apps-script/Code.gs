/** ติดตาม NAD - True Online : ฝั่งเก็บข้อมูล (Google Sheet)
   วางโค้ดนี้ใน ส่วนขยาย > Apps Script ของชีต "บันทึกการติดตาม NAD - True Online"
   แท็บ 202609, 202610, ... = บันทึกการติดตาม แยกตาม Act_Mth (เดือนใหม่สร้างแท็บให้เอง)
   แท็บซ่อน _packs, _data = ข้อมูลจากไฟล์ที่อัปโหลด (ย่อแล้ว) ห้ามแก้
   @OnlyCurrentDoc  (ขอสิทธิ์เฉพาะชีตนี้ไฟล์เดียว) */
const TZ = 'Asia/Bangkok';
const HEAD = ['Asset Num', 'ACCOUNT_ID', 'Partner Code', 'ชื่อพนักงานขาย', 'TDS Province Partner', 'สถานะติดตาม', 'วันที่นัดชำระใหม่', 'ชื่อลูกค้า', 'เบอร์โทรลูกค้า', 'บันทึกการโทร', 'บันทึกล่าสุด'];
const WIDTH = [110, 110, 110, 190, 150, 170, 140, 170, 130, 320, 150];
const STATUS = ['โทรแล้ว/นัดจ่าย', 'ยังไม่โทร', 'โทรแล้ว/ติดต่อไม่ได้', 'แจ้งว่าจ่ายแล้ว'];
const CELL = 45000;

/* ---------- เมนูในชีต ---------- */
function onOpen() { SpreadsheetApp.getUi().createMenu('NAD').addItem('ตั้งรหัสทีม', 'setPin').addToUi(); }
function setPin() {
  const ui = SpreadsheetApp.getUi(), r = ui.prompt('ตั้งรหัสทีม', 'อย่างน้อย 8 ตัว มีทั้งตัวอักษรและตัวเลข (อย่าใช้รหัสผ่านของบัญชีอื่น)', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const p = r.getResponseText().trim();
  if (p.length < 8 || !/\d/.test(p) || !/\D/.test(p)) return ui.alert('ยังไม่ได้ตั้ง: ต้องมีอย่างน้อย 8 ตัว และมีทั้งตัวอักษรและตัวเลข');
  PropertiesService.getScriptProperties().setProperty('TEAM_PIN', p); ui.alert('ตั้งรหัสทีมแล้ว ส่งรหัสนี้ให้เฉพาะคนในทีม');
}

/* ---------- API ---------- */
const API = { sync: sync_, getChunk: getChunk_, putChunk: putChunk_, delChunk: delChunk_, putPack: putPack_, delPack: delPack_, saveFu: saveFu_, delFu: delFu_ };
const WRITES = { putChunk: 1, delChunk: 1, putPack: 1, delPack: 1, saveFu: 1, delFu: 1 };
function doGet() { return out_({ ok: true, data: 'NAD API พร้อมใช้งาน' }); }
function doPost(e) {
  let lock = null;
  try {
    const q = JSON.parse(e.postData.contents), pin = PropertiesService.getScriptProperties().getProperty('TEAM_PIN');
    if (!pin) return out_({ ok: false, code: 'setup', error: 'ยังไม่ได้ตั้งรหัสทีม (ในชีต: เมนู NAD > ตั้งรหัสทีม)' });
    if (String(q.pin || '') !== pin) { Utilities.sleep(1000); return out_({ ok: false, code: 'pin', error: 'รหัสทีมไม่ถูกต้อง' }); }
    if (!Object.prototype.hasOwnProperty.call(API, q.fn)) throw new Error('ไม่รู้จักคำสั่ง');
    if (WRITES[q.fn]) { lock = LockService.getScriptLock(); lock.waitLock(30000); }
    const data = API[q.fn].apply(null, q.args || []);
    if (lock) SpreadsheetApp.flush();
    return out_({ ok: true, data: data === undefined ? null : data });
  } catch (x) { return out_({ ok: false, code: 'server', error: String(x && x.message || x) }); }
  finally { if (lock) lock.releaseLock(); }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- helpers ---------- */
function book_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function hidden_(name) { let s = book_().getSheetByName(name); if (!s) { s = book_().insertSheet(name, book_().getSheets().length); s.hideSheet(); } return s; }
function find_(sh, key) { const n = sh.getLastRow(); if (!n) return 0; const v = sh.getRange(1, 1, n, 1).getDisplayValues(); for (let i = 0; i < n; i++) if (v[i][0] === key) return i + 1; return 0; }
/* ข้อความที่ขึ้นต้นด้วย = + - @ ต้องไม่กลายเป็นสูตร */
function safe_(v) { v = String(v == null ? '' : v); return /^[=+\-@']/.test(v) ? "'" + v : v; }
function raw_(v) { return /^'[=+\-@']/.test(v) ? v.slice(1) : v; }
function id_(v, re, what) { v = String(v || ''); if (!re.test(v)) throw new Error(what + ' ไม่ถูกต้อง'); return v; }
const KEY = /^[A-Za-z0-9._-]{1,120}$/;
function month_(m) { return id_(m, /^20\d{2}(0[1-9]|1[0-2])$/, 'Act_Mth'); }
function monthTab_(ym) {
  const b = book_(); let s = b.getSheetByName(ym); if (s) return s;
  s = b.insertSheet(ym, 0); if (s.getMaxColumns() > HEAD.length) s.deleteColumns(HEAD.length + 1, s.getMaxColumns() - HEAD.length);
  s.getRange(1, 1, s.getMaxRows(), HEAD.length).setNumberFormat('@').setVerticalAlignment('top');
  s.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
  s.setFrozenRows(1); WIDTH.forEach((w, i) => s.setColumnWidth(i + 1, w));
  s.getRange(2, 6, s.getMaxRows() - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).setAllowInvalid(false).build());
  return s;
}
function toIso_(v) { const m = String(v).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : /^\d{4}-\d{2}-\d{2}/.test(v) ? String(v).slice(0, 10) : ''; }
function fromIso_(v) { return /^\d{4}-\d{2}-\d{2}$/.test(v) ? v.split('-').reverse().join('/') : ''; }
function toMs_(v) { const d = toIso_(v), t = String(v).match(/(\d{1,2}):(\d{2})(?::(\d{2}))?/); return d ? Date.parse(d + 'T' + (t ? ('0' + t[1]).slice(-2) + ':' + t[2] + ':' + (t[3] || '00') : '00:00:00') + '+07:00') : 0; }

/* ---------- บันทึกการติดตาม ---------- */
function sync_(months) {
  const p = {}, s = book_().getSheetByName('_packs'), n = s ? s.getLastRow() : 0, fu = {};
  if (n) s.getRange(1, 1, n, 2).getDisplayValues().forEach(r => { if (r[0]) p[r[0]] = JSON.parse(r[1]); });
  (months || []).slice(0, 12).forEach(m => {
    m = month_(m); fu[m] = {}; const t = book_().getSheetByName(m), k = t ? t.getLastRow() : 0; if (k < 2) return;
    t.getRange(2, 1, k - 1, HEAD.length).getDisplayValues().forEach(r => { const a = r[0].trim(); if (a) fu[m][a] = { m: +m, st: r[5] || 'ยังไม่โทร', nx: toIso_(r[6]), nm: raw_(r[7]), tel: raw_(r[8]), nt: raw_(r[9]), at: toMs_(r[10]) }; });
  });
  return { packs: p, fu: fu };
}
function saveFu_(asset, d) {
  asset = id_(asset, KEY, 'Asset Num'); if (STATUS.indexOf(d.st) < 0) throw new Error('สถานะติดตามไม่ถูกต้อง');
  const t = monthTab_(month_(d.m)), row = find_(t, asset) || t.getLastRow() + 1; if (row > t.getMaxRows()) t.insertRowsAfter(t.getMaxRows(), 200);
  const cut = (v, n) => safe_(String(v == null ? '' : v).slice(0, n)), now = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm:ss');
  t.getRange(row, 1, 1, HEAD.length).setNumberFormat('@').setValues([[asset, cut(d.c, 40), cut(d.code, 40), cut(d.sn, 200), cut(d.prov, 80), d.st, fromIso_(d.nx || ''), cut(d.nm, 120), cut(d.tel, 30), cut(d.nt, 1000), now]]);
  return toMs_(now);
}
function delFu_(asset) { asset = id_(asset, KEY, 'Asset Num'); book_().getSheets().forEach(s => { if (/^20\d{4}$/.test(s.getName())) { const r = find_(s, asset); if (r > 1) s.deleteRow(r); } }); }

/* ---------- ข้อมูลจากไฟล์ที่อัปโหลด ---------- */
function putRow_(sh, key, vals) {
  const r = find_(sh, key) || sh.getLastRow() + 1; if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
  sh.getRange(r, 1, 1, vals.length + 1).setNumberFormat('@').setValues([[key].concat(vals)]);
}
function delRow_(name, key) { const s = book_().getSheetByName(name); if (!s) return; const r = find_(s, key); if (!r) return; if (s.getMaxRows() < 2) s.insertRowsAfter(1, 1); s.deleteRow(r); }
function putChunk_(key, d) { id_(key, KEY, 'key'); if (typeof d !== 'string' || d.length > CELL * 8) throw new Error('ข้อมูลใหญ่เกินไป'); const v = []; for (let i = 0; i < 8; i++) { const c = d.substr(i * CELL, CELL); v.push(c ? '.' + c : ''); } putRow_(hidden_('_data'), key, v); }
function getChunk_(key) { const s = book_().getSheetByName('_data'), r = s ? find_(s, String(key)) : 0; return r ? s.getRange(r, 2, 1, 8).getDisplayValues()[0].map(c => c.slice(1)).join('') : null; }
function delChunk_(key) { delRow_('_data', String(key)); }
function putPack_(id, meta) { putRow_(hidden_('_packs'), id_(id, KEY, 'id'), [JSON.stringify(meta)]); }
function delPack_(id) { delRow_('_packs', String(id)); }
