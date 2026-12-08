/**
 * ระบบตรวจงานออนไลน์ โรงเรียนปากช่อง — ส่วนเก็บข้อมูลบน Google Sheet (Google Apps Script)
 * พัฒนาโดย ครูกิตติธร กิจจนศิริ (วิทยาศาสตร์และเทคโนโลยี)
 *
 * วิธีติดตั้ง (ทำครั้งเดียว)
 *  1. วางโค้ดทั้งไฟล์นี้แทนโค้ดเดิมในโปรเจกต์ Apps Script แล้วกดบันทึก
 *  2. เลือกฟังก์ชัน setup ด้านบน แล้วกด "เรียกใช้" → อนุญาตสิทธิ์ (Google Sheets + Google Drive)
 *  3. การทำให้ใช้งานได้ → จัดการการทำให้ใช้งานได้ → แก้ไข (รูปดินสอ)
 *     → เวอร์ชัน: "เวอร์ชันใหม่" · ดำเนินการในฐานะ: "ฉัน" · ผู้มีสิทธิ์เข้าถึง: "ทุกคน" → ทำให้ใช้งานได้
 *     (URL /exec เดิมจะยังใช้ได้ ไม่ต้องแก้หน้าเว็บ)
 *
 * ข้อมูลที่เก็บ
 *  - ชีต _data   : ข้อมูลทั้งหมดของระบบ (JSON แบ่งเป็นช่วง ๆ) — ห้ามแก้ด้วยมือ
 *  - ชีต _files  : รายการรูปภาพ/ไฟล์แนบ (ตัวไฟล์อยู่ในโฟลเดอร์ Google Drive ข้าง ๆ ชีตนี้)
 *  - ชีต ข่าว / วิชา / ห้องเรียน / นักเรียน / การส่งงาน : ตารางสรุปสำหรับเปิดดู สร้างใหม่ทุกครั้งที่บันทึก
 *    (แก้ในชีตเหล่านี้จะไม่มีผลกับเว็บ ให้แก้ผ่านหน้าเว็บเท่านั้น)
 */

const SHEET_ID = '18DTaxeFT7dcV9kmSAnSLWpcBN6qn40cZkVr-2suoqw0';
const ADMIN_USER = 'admin';
const DEFAULT_PASS = 'admin752';   // รหัสเริ่มต้น — เปลี่ยนได้จากหน้าเว็บ (เมนู ข้อมูล / Google Sheet) รหัสใหม่จะเก็บแบบเข้ารหัสใน Script Properties
const DATA_SHEET = '_data';
const FILES_SHEET = '_files';
const FOLDER_NAME = 'ระบบตรวจงานออนไลน์ ปากช่อง - ไฟล์แนบ';
const CHUNK = 40000;               // ตัวอักษรต่อ 1 เซลล์ (Google Sheet จำกัด 50,000)
const TOKEN_DAYS = 30;

/* ------------------------------------------------------------------ */

function setup() {
  const ss = ss_();
  dataSheet_(); filesSheet_(); folder_();
  Logger.log('พร้อมใช้งาน: ' + ss.getUrl());
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    switch (p.action || 'get') {
      case 'get': return out_(getState_());
      case 'blob': return out_(getBlob_(p.id));
      case 'ping': return out_({ ok: true, app: 'pakchong-checkwork' });
    }
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: msg_(err) });
  }
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: 'คำขอไม่ถูกต้อง' }); }
  try {
    if (b.action === 'login') return out_(login_(b));
    if (!checkToken_(b.token)) return out_({ ok: false, code: 'AUTH', error: 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่' });
    switch (b.action) {
      case 'save': return out_(save_(b));
      case 'putBlob': return out_(putBlob_(b));
      case 'delBlobs': return out_(delBlobs_(b.ids || []));
      case 'changePass': return out_(changePass_(b));
      case 'logout': revoke_(b.token); return out_({ ok: true });
    }
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: msg_(err) });
  }
}

/* ---------- ข้อมูลหลัก ---------- */

function getState_() {
  const props = PropertiesService.getScriptProperties();
  const sh = dataSheet_(), last = sh.getLastRow();
  let state = null;
  if (last > 0) {
    const json = sh.getRange(1, 1, last, 1).getValues().map(r => String(r[0]).slice(1)).join('');
    if (json) state = JSON.parse(json);
  }
  return { ok: true, state: state, rev: +props.getProperty('rev') || 0, updatedAt: +props.getProperty('updatedAt') || 0 };
}

function save_(b) {
  const json = typeof b.state === 'string' ? b.state : JSON.stringify(b.state);
  const state = JSON.parse(json);
  if (!state || typeof state !== 'object' || !Array.isArray(state.classes)) throw new Error('ข้อมูลไม่ถูกต้อง');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getScriptProperties();
    const rev = +props.getProperty('rev') || 0;
    if (!b.force && +b.rev !== rev) {
      return { ok: false, code: 'CONFLICT', error: 'มีการบันทึกข้อมูลจากเครื่องอื่นหลังจากที่คุณเปิดหน้านี้', rev: rev, updatedAt: +props.getProperty('updatedAt') || 0 };
    }
    const sh = dataSheet_();
    const rows = [];
    for (let i = 0; i < json.length; i += CHUNK) rows.push(['~' + json.slice(i, i + CHUNK)]);
    sh.clearContents();
    if (sh.getMaxRows() < rows.length) sh.insertRowsAfter(sh.getMaxRows(), rows.length - sh.getMaxRows());
    const rg = sh.getRange(1, 1, rows.length, 1);
    rg.setNumberFormat('@');
    rg.setValues(rows);
    SpreadsheetApp.flush();
    const now = Date.now(), nrev = rev + 1;
    props.setProperties({ rev: String(nrev), updatedAt: String(now) });
    let reportError = '';
    try { writeReports_(state); } catch (err) { reportError = msg_(err); }
    return { ok: true, rev: nrev, updatedAt: now, sheetUrl: ss_().getUrl(), reportError: reportError };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- รูปภาพ / ไฟล์แนบ (เก็บใน Google Drive) ---------- */

function findFileRow_(id) {
  if (!id) return null;
  const sh = filesSheet_();
  if (sh.getLastRow() < 2) return null;
  const cell = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
  return cell ? cell.getRow() : null;
}

function getBlob_(id) {
  const row = findFileRow_(id);
  if (!row) return { ok: false, code: 'NOTFOUND', error: 'ไม่พบไฟล์' };
  const v = filesSheet_().getRange(row, 1, 1, 4).getValues()[0];
  const blob = DriveApp.getFileById(v[1]).getBlob();
  return { ok: true, id: id, name: v[2], type: v[3] || blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}

function putBlob_(b) {
  if (!b.id || !b.data) throw new Error('ไม่มีข้อมูลไฟล์');
  if (findFileRow_(b.id)) return { ok: true, id: b.id, existed: true };
  const type = b.type || 'application/octet-stream';
  const name = String(b.name || b.id);
  const file = folder_().createFile(Utilities.newBlob(Utilities.base64Decode(b.data), type, b.id + ' - ' + name));
  filesSheet_().appendRow([b.id, file.getId(), name, type, file.getSize(), new Date()]);
  return { ok: true, id: b.id, fileId: file.getId() };
}

function delBlobs_(ids) {
  const sh = filesSheet_();
  let n = 0;
  ids.forEach(function (id) {
    const row = findFileRow_(id);
    if (!row) return;
    try { DriveApp.getFileById(sh.getRange(row, 2).getValue()).setTrashed(true); } catch (e) {}
    sh.deleteRow(row); n++;
  });
  return { ok: true, deleted: n };
}

/* ---------- ผู้ดูแลระบบ ---------- */

function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'pakchong::' + s, Utilities.Charset.UTF_8)
    .map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join('');
}

function passOk_(p) {
  const h = PropertiesService.getScriptProperties().getProperty('passHash');
  return h ? hash_(p) === h : p === DEFAULT_PASS;
}

function tokens_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('tokens') || '{}'); } catch (e) { return {}; }
}

function saveTokens_(t) {
  const now = Date.now();
  const keep = Object.keys(t).filter(function (k) { return t[k] > now; }).sort(function (a, b) { return t[b] - t[a]; }).slice(0, 30);
  const o = {}; keep.forEach(function (k) { o[k] = t[k]; });
  PropertiesService.getScriptProperties().setProperty('tokens', JSON.stringify(o));
}

function login_(b) {
  if (String(b.user || '').trim() !== ADMIN_USER || !passOk_(String(b.pass || ''))) {
    Utilities.sleep(1200);
    return { ok: false, code: 'AUTH', error: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' };
  }
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
    const t = tokens_(); t[token] = Date.now() + TOKEN_DAYS * 864e5; saveTokens_(t);
    return { ok: true, token: token, sheetUrl: ss_().getUrl() };
  } finally { lock.releaseLock(); }
}

function checkToken_(token) {
  if (!token) return false;
  const exp = tokens_()[token];
  return !!exp && exp > Date.now();
}

function revoke_(token) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try { const t = tokens_(); delete t[token]; saveTokens_(t); } finally { lock.releaseLock(); }
}

function changePass_(b) {
  if (!passOk_(String(b.oldPass || ''))) return { ok: false, code: 'BADPASS', error: 'รหัสผ่านเดิมไม่ถูกต้อง' };
  const np = String(b.newPass || '');
  if (np.length < 6) return { ok: false, error: 'รหัสผ่านใหม่ต้องมีอย่างน้อย 6 ตัวอักษร' };
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const props = PropertiesService.getScriptProperties();
    props.setProperty('passHash', hash_(np));
    // ให้เครื่องอื่นที่เข้าสู่ระบบค้างไว้ต้องเข้าสู่ระบบใหม่ (ยกเว้นเครื่องนี้)
    const t = tokens_(), o = {}; if (t[b.token]) o[b.token] = t[b.token]; saveTokens_(o);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/* ---------- ตารางสรุปสำหรับเปิดดูใน Google Sheet ---------- */

const SEM = { 1: 'ภาคเรียนที่ 1', 2: 'ภาคเรียนที่ 2', 3: 'ภาคฤดูร้อน' };
const CATS = { work: 'คะแนนเก็บ', mid: 'สอบกลางภาค', final: 'สอบปลายภาค' };
const STATUS = { sent: 'ส่งแล้ว', late: 'ส่งช้า', excused: 'ลา/ยกเว้น' };
const DEFAULT_W = { work: 70, mid: 0, final: 30 };

function termLabel_(t) { return t ? (SEM[t.semester] || 'ภาคเรียน') + ' ' + t.year : ''; }
function txt_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return v;
  const s = String(v);
  // ขึ้นต้นด้วยตัวเลขหรือเครื่องหมาย → บังคับเป็นข้อความ (กันรหัส 0123 กลายเป็น 123 และกันสูตร)
  return /^[=+\-@\d]/.test(s) ? "'" + s : s;
}
function round1_(x) { return Math.round(x * 10) / 10; }
function grade_(p) { return p >= 80 ? '4' : p >= 75 ? '3.5' : p >= 70 ? '3' : p >= 65 ? '2.5' : p >= 60 ? '2' : p >= 55 ? '1.5' : p >= 50 ? '1' : '0'; }

function writeReports_(S) {
  const terms = {}; (S.terms || []).forEach(function (t) { terms[t.id] = t; });
  const subs = {}; (S.subjects || []).forEach(function (x) { subs[x.id] = x; });
  const classes = S.classes || [];

  // ข่าว
  const news = (S.news || []).slice().sort(function (a, b) { return (b.pinned - a.pinned) || (b.createdAt - a.createdAt); });
  writeTable_('ข่าว', ['วันที่', 'หัวข้อ', 'ปักหมุด', 'เนื้อหา', 'รูปภาพ', 'ไฟล์/ลิงก์'], news.map(function (n) {
    return [new Date(n.createdAt), txt_(n.title), n.pinned ? 'ปักหมุด' : '', txt_(n.content), (n.images || []).length, (n.files || []).filter(Boolean).length];
  }));

  // วิชา
  writeTable_('วิชา', ['ภาคเรียน', 'รหัสวิชา', 'ชื่อวิชา', 'ครูผู้สอน', 'สัดส่วนคะแนน', 'จำนวนห้อง', 'หมายเหตุ'], (S.subjects || []).map(function (x) {
    const w = x.weighted ? Object.assign({}, DEFAULT_W, x.weights || {}) : null;
    return [termLabel_(terms[x.termId]), txt_(x.code), txt_(x.name), txt_(x.teacher),
      w ? 'เก็บ ' + w.work + ' : กลางภาค ' + w.mid + ' : ปลายภาค ' + w.final : 'รวมคะแนนดิบ',
      classes.filter(function (c) { return c.subjectId === x.id; }).length, txt_(x.note)];
  }));

  const roomRows = [], stuRows = [], workRows = [];
  classes.forEach(function (c) {
    const sj = subs[c.subjectId] || {}, term = termLabel_(terms[sj.termId]);
    const W = sj.weighted ? Object.assign({}, DEFAULT_W, sj.weights || {}) : null;
    const st = c.status || {}, sc = c.scores || {}, A = c.assignments || [];
    const students = (c.students || []).slice().sort(function (a, b) { return ((+a.no || 9999) - (+b.no || 9999)) || String(a.sname).localeCompare(String(b.sname), 'th'); });
    const k = function (s, a) { return s.id + '|' + a.id; };
    const has = function (s, a) { const v = sc[k(s, a)]; return v !== undefined && v !== null && v !== ''; };
    const graded = {}; A.forEach(function (a) { graded[a.id] = students.some(function (s) { return has(s, a); }); });
    let onTime = 0, late = 0, exc = 0;

    students.forEach(function (s) {
      let sent = 0, need = 0; const agg = {};
      A.forEach(function (a) {
        const v = st[k(s, a)] || '';
        if (v === 'sent') onTime++; else if (v === 'late') late++; else if (v === 'excused') exc++;
        if (v !== 'excused') need++;
        if (v === 'sent' || v === 'late') sent++;
        workRows.push([term, txt_(sj.name), txt_(c.name), txt_(s.no), txt_(s.code), txt_(s.sname), txt_(a.title), CATS[a.cat] || CATS.work,
          a.due ? txt_(a.due) : '', v ? STATUS[v] : 'ยังไม่ส่ง', has(s, a) ? +sc[k(s, a)] : '', +a.maxScore || 0]);
        if (v === 'excused') return;
        const cat = W ? (CATS[a.cat] ? a.cat : 'work') : 'all';
        const g = agg[cat] || (agg[cat] = { got: 0, max: 0 });
        if (has(s, a)) g.got += +sc[k(s, a)];
        if (graded[a.id]) g.max += +a.maxScore || 0;
      });
      let got = 0, max = 0;
      if (!W) { const g = agg.all || { got: 0, max: 0 }; got = g.got; max = g.max; }
      else Object.keys(CATS).forEach(function (cat) { const g = agg[cat]; if (W[cat] > 0 && g && g.max) { got += W[cat] * g.got / g.max; max += W[cat]; } });
      const pct = max ? got / max * 100 : 0;
      stuRows.push([term, txt_(sj.name), txt_(c.name), txt_(s.no), txt_(s.code), txt_(s.sname), sent, need - sent, round1_(got), round1_(max), max ? round1_(pct) : '', max ? grade_(pct) : '–']);
    });
    const total = students.length * A.length - exc, sentAll = onTime + late;
    roomRows.push([term, txt_(sj.name), txt_(c.name), students.length, A.length, onTime, late, exc, total - sentAll, total ? round1_(sentAll / total * 100) : 0, txt_(c.message)]);
  });

  writeTable_('ห้องเรียน', ['ภาคเรียน', 'วิชา', 'ห้อง', 'นักเรียน', 'ชิ้นงาน', 'ส่งแล้ว', 'ส่งช้า', 'ลา/ยกเว้น', 'ค้างส่ง', 'ร้อยละการส่ง', 'ข้อความถึงนักเรียน'], roomRows);
  writeTable_('นักเรียน', ['ภาคเรียน', 'วิชา', 'ห้อง', 'เลขที่', 'รหัส', 'ชื่อ-สกุล', 'ส่งแล้ว', 'ค้างส่ง', 'คะแนนรวม', 'คะแนนเต็ม', 'ร้อยละ', 'เกรด'], stuRows);
  writeTable_('การส่งงาน', ['ภาคเรียน', 'วิชา', 'ห้อง', 'เลขที่', 'รหัส', 'ชื่อ-สกุล', 'ชิ้นงาน', 'หมวดคะแนน', 'กำหนดส่ง', 'สถานะ', 'คะแนน', 'คะแนนเต็ม'], workRows);
}

function writeTable_(name, header, rows) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.clearContents();
  const need = rows.length + 2;
  if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
  if (sh.getMaxColumns() < header.length) sh.insertColumnsAfter(sh.getMaxColumns(), header.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#eef2ff');
  if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  if (sh.getFrozenRows() !== 1) sh.setFrozenRows(1);
  const extra = sh.getMaxRows() - Math.max(rows.length + 1, 2);
  if (extra > 50) sh.deleteRows(rows.length + 3, extra - 1);
}

/* ---------- Helpers ---------- */

function ss_() { return SpreadsheetApp.openById(SHEET_ID); }

function dataSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(DATA_SHEET);
  if (!sh) { sh = ss.insertSheet(DATA_SHEET); sh.hideSheet(); }
  return sh;
}

function filesSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(FILES_SHEET);
  if (!sh) {
    sh = ss.insertSheet(FILES_SHEET);
    sh.getRange(1, 1, 1, 6).setValues([['id', 'driveFileId', 'ชื่อไฟล์', 'ชนิด', 'ขนาด (ไบต์)', 'อัปโหลดเมื่อ']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('folderId');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  let parent;
  try { const it = DriveApp.getFileById(SHEET_ID).getParents(); parent = it.hasNext() ? it.next() : DriveApp.getRootFolder(); }
  catch (e) { parent = DriveApp.getRootFolder(); }
  const f = parent.createFolder(FOLDER_NAME);
  props.setProperty('folderId', f.getId());
  return f;
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function msg_(err) { return String((err && err.message) || err); }
