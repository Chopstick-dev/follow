/**
 * แดชบอร์ดติดตามงาน สมศ. รอบ 5 & SAR 2568 — Backend (Google Apps Script)
 * ------------------------------------------------------------------
 * - ใช้ Google Sheet เป็นฐานข้อมูล (แท็บชื่อ "tasks")
 * - สแกนโฟลเดอร์ Google Drive นับจำนวนไฟล์ต่อตัวชี้วัด (อัตโนมัติทุก N นาที)
 * - หน้าเว็บบน GitHub Pages เรียกผ่าน Web App URL (อ่านได้ทุกคน / แก้ไขต้องมี PIN)
 *
 * วิธีติดตั้ง: ดู README.md
 */

const CONFIG = {
  SHEET_NAME: 'tasks',

  // ใส่ ID โฟลเดอร์ Drive ของแต่ละกลุ่มงาน (ส่วนท้ายของลิงก์โฟลเดอร์)
  // เช่น https://drive.google.com/drive/folders/1YZQh...  → ID คือ 1YZQh...
  // เว้นว่าง '' = ไม่สแกนกลุ่มนั้น
  DRIVE_FOLDERS: {
    'สมศ. ประถม': '',
    'สมศ. ปฐมวัย': '',
    'SAR ประถม 68': '',
    'SAR ปฐมวัย 68': ''
  },

  SCAN_EVERY_MINUTES: 10,       // ค่าที่ใช้ได้: 1, 5, 10, 15, 30
  MAX_FOLDER_DEPTH: 3,          // ลึกสุดที่ค้นหาโฟลเดอร์ "1.1", "2.3" ... ใต้โฟลเดอร์หลัก
  AUTO_START_FROM_DRIVE: true   // ถ้า "ยังไม่เริ่ม" แต่พบไฟล์ใน Drive → เปลี่ยนเป็น "กำลังดำเนินการ" (50%)
};

const HEADERS = [
  'id', 'order', 'group', 'standard', 'code', 'title', 'progress', 'status',
  'owner', 'note', 'evidences', 'updatedAt',
  'driveFiles', 'driveUrl', 'driveScannedAt'
];
const EDITABLE_FIELDS = ['progress', 'status', 'owner', 'note'];
const VALID_STATUS = ['เสร็จสมบูรณ์', 'รอตรวจสอบ', 'กำลังดำเนินการ', 'ยังไม่เริ่ม'];

/* ============================== SETUP ============================== */

/** รันครั้งเดียวจาก editor: สร้างแท็บ + ตั้งตัวสแกนอัตโนมัติ */
function setup() {
  const sh = getSheet_();
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('EDIT_TOKEN')) props.setProperty('EDIT_TOKEN', 'เปลี่ยนรหัสนี้');
  if (!props.getProperty('VERSION')) props.setProperty('VERSION', '1');

  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'scanDrive')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('scanDrive').timeBased().everyMinutes(CONFIG.SCAN_EVERY_MINUTES).create();

  Logger.log('เรียบร้อย — ไปที่ Project Settings > Script properties แล้วแก้ EDIT_TOKEN เป็น PIN ของคุณ');
}

/* ============================== WEB APP ============================== */

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const version = getVersion_();
    if (p.action === 'ping') return json_({ ok: true, version });
    if (p.since && String(p.since) === String(version)) {
      return json_({ ok: true, changed: false, version });
    }
    return json_({ ok: true, changed: true, version, tasks: readAll_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const body = JSON.parse(e.postData.contents);
    if (!checkToken_(body.token)) return json_({ ok: false, error: 'PIN ไม่ถูกต้อง' });

    switch (body.action) {
      case 'check':  return json_({ ok: true });
      case 'update': updateTask_(body.id, body.updates || {}); break;
      case 'add':    addTask_(body.task); break;
      case 'delete': deleteTask_(body.id); break;
      case 'seed':   seedTasks_(body.tasks); break;
      case 'scan':   scanDrive_(); break;
      default: return json_({ ok: false, error: 'unknown action' });
    }
    return json_({ ok: true, version: bumpVersion_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/* ============================== DATA LAYER ============================== */

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(CONFIG.SHEET_NAME) || ss.insertSheet(CONFIG.SHEET_NAME);
}

function readAll_() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const values = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  return values.filter(r => r[0] !== '').map(r => {
    const o = {};
    HEADERS.forEach((h, i) => { o[h] = r[i]; });
    o.order = Number(o.order) || 0;
    o.progress = Number(o.progress) || 0;
    o.driveFiles = o.driveFiles === '' ? null : Number(o.driveFiles);
    try { o.evidences = o.evidences ? JSON.parse(o.evidences) : []; } catch (_) { o.evidences = []; }
    return o;
  }).sort((a, b) => a.order - b.order);
}

function toRow_(t) {
  return HEADERS.map(h => {
    if (h === 'evidences') return JSON.stringify(t.evidences || []);
    return t[h] === undefined || t[h] === null ? '' : t[h];
  });
}

function findRow_(id) {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  return i === -1 ? -1 : i + 2;
}

function updateTask_(id, updates) {
  const row = findRow_(id);
  if (row === -1) throw new Error('ไม่พบรายการ ' + id);
  const sh = getSheet_();
  EDITABLE_FIELDS.forEach(f => {
    if (!(f in updates)) return;
    let v = updates[f];
    if (f === 'progress') v = Math.max(0, Math.min(100, Number(v) || 0));
    if (f === 'status' && VALID_STATUS.indexOf(v) === -1) throw new Error('สถานะไม่ถูกต้อง');
    if (f === 'owner' || f === 'note') v = String(v).slice(0, 500);
    sh.getRange(row, HEADERS.indexOf(f) + 1).setValue(v);
  });
  sh.getRange(row, HEADERS.indexOf('updatedAt') + 1).setValue(thaiNow_());
}

function addTask_(t) {
  if (!t || !t.id || !t.title) throw new Error('ข้อมูลไม่ครบ');
  t.updatedAt = thaiNow_();
  getSheet_().appendRow(toRow_(t));
}

function deleteTask_(id) {
  const row = findRow_(id);
  if (row !== -1) getSheet_().deleteRow(row);
}

/** นำเข้า 61 ตัวชี้วัดเริ่มต้นครั้งแรก (ทำเฉพาะเมื่อชีตยังว่าง) */
function seedTasks_(tasks) {
  const sh = getSheet_();
  if (sh.getLastRow() > 1) return;
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  const now = thaiNow_();
  const rows = tasks.map(t => toRow_(Object.assign({}, t, { updatedAt: now })));
  if (rows.length) sh.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
}

/* ============================== DRIVE SCANNER ============================== */

/** ถูกเรียกโดย time trigger ทุก N นาที */
function scanDrive() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    if (scanDrive_()) bumpVersion_();
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/** @return {boolean} true ถ้ามีข้อมูลเปลี่ยน */
function scanDrive_() {
  const sh = getSheet_();
  const tasks = readAll_();
  if (!tasks.length) return false;

  const maps = {};
  Object.keys(CONFIG.DRIVE_FOLDERS).forEach(group => {
    const id = CONFIG.DRIVE_FOLDERS[group];
    if (!id) return;
    try { maps[group] = buildFolderMap_(DriveApp.getFolderById(id)); }
    catch (err) { Logger.log('สแกน "' + group + '" ไม่ได้: ' + err); }
  });

  const idCol = HEADERS.indexOf('id') + 1;
  const ids = sh.getRange(2, idCol, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
  const now = thaiNow_();
  let changed = false;

  tasks.forEach(t => {
    const map = maps[t.group];
    if (!map) return;
    const hit = map[String(t.code)];
    const files = hit ? hit.count : 0;
    const url = hit ? hit.url : '';
    const row = ids.indexOf(String(t.id)) + 2;
    if (row < 2) return;

    if (t.driveFiles !== files || t.driveUrl !== url) {
      sh.getRange(row, HEADERS.indexOf('driveFiles') + 1, 1, 3).setValues([[files, url, now]]);
      changed = true;
    }
    if (CONFIG.AUTO_START_FROM_DRIVE && files > 0 && t.status === 'ยังไม่เริ่ม') {
      sh.getRange(row, HEADERS.indexOf('progress') + 1).setValue(50);
      sh.getRange(row, HEADERS.indexOf('status') + 1).setValue('กำลังดำเนินการ');
      sh.getRange(row, HEADERS.indexOf('updatedAt') + 1).setValue(now);
      changed = true;
    }
  });
  return changed;
}

/** หาโฟลเดอร์ที่ชื่อขึ้นต้นด้วยรหัสตัวชี้วัด เช่น "1.1", "2.10 ชื่อ..." → {code: {count, url}} */
function buildFolderMap_(root) {
  const map = {};
  (function walk(folder, depth) {
    const subs = folder.getFolders();
    while (subs.hasNext()) {
      const f = subs.next();
      const code = codeOf_(f.getName());
      if (code && !map[code]) {
        map[code] = { count: countFiles_(f), url: f.getUrl() };
      } else if (!code && depth < CONFIG.MAX_FOLDER_DEPTH) {
        walk(f, depth + 1);
      }
    }
  })(root, 1);
  return map;
}

/** "1.1" → "1.1" | "2.10 xxx" → "2.10" | "1.1.3" → null (โฟลเดอร์ย่อย ไม่ใช่ตัวชี้วัด) */
function codeOf_(name) {
  const m = String(name).match(/^\D*?(\d+\.\d+)(?!\d|\.\d)/);
  return m ? m[1] : null;
}

function countFiles_(folder) {
  let n = 0;
  const files = folder.getFiles();
  while (files.hasNext()) { files.next(); n++; }
  const subs = folder.getFolders();
  while (subs.hasNext()) n += countFiles_(subs.next());
  return n;
}

/* ============================== HELPERS ============================== */

function checkToken_(token) {
  const real = PropertiesService.getScriptProperties().getProperty('EDIT_TOKEN');
  return !!real && real !== 'เปลี่ยนรหัสนี้' && String(token || '') === real;
}

function getVersion_() {
  return PropertiesService.getScriptProperties().getProperty('VERSION') || '1';
}

function bumpVersion_() {
  const v = String(Number(getVersion_()) + 1);
  PropertiesService.getScriptProperties().setProperty('VERSION', v);
  return v;
}

function thaiNow_() {
  const d = new Date();
  const m = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
  const tz = 'Asia/Bangkok';
  const day = Number(Utilities.formatDate(d, tz, 'd'));
  const mon = Number(Utilities.formatDate(d, tz, 'M')) - 1;
  const yr = (Number(Utilities.formatDate(d, tz, 'yyyy')) + 543) % 100;
  return day + ' ' + m[mon] + ' ' + String(yr).padStart(2, '0') + ' ' + Utilities.formatDate(d, tz, 'HH:mm') + ' น.';
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
