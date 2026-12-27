/**
 * ระบบรายงานสถิติเทศกาล ตำรวจภูธรภาค 2 (Google Apps Script + Google Sheet)
 *
 * วิธีติดตั้ง
 *  1. สร้าง Google Sheet ใหม่ แล้วเปิด ส่วนขยาย > Apps Script
 *  2. วางไฟล์นี้ใน Code.gs และสร้างไฟล์ HTML ชื่อ Index แล้ววางเนื้อหาจาก Index.html
 *     ถ้ามีไฟล์ Accounts.gs (รายชื่อเริ่มต้นของหน่วย) ให้เพิ่มเป็นอีกไฟล์สคริปต์
 *  3. เลือกฟังก์ชัน setup แล้วกด เรียกใช้ และอนุญาตสิทธิ์
 *     บัญชีผู้ใช้อยู่ในชีต "ผู้ใช้งาน" (เก็บรหัสผ่านแบบเข้ารหัส) จัดการได้จากหน้าเว็บด้วยบัญชี admin
 *  4. การทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่ > เว็บแอป
 *     เรียกใช้ในฐานะ: ฉัน    ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน
 *
 * ระบบไม่มีคำสั่งลบสถิติ ทุกการแก้ไขเก็บค่าเดิมไว้ในชีต "ประวัติการแก้ไข"
 * และสำรองทั้งไฟล์ลง Google Drive ทุกคืน
 */
var SH = { usr: 'ผู้ใช้งาน', log: 'ประวัติเข้าใช้งาน', day: 'ข้อมูลรายวัน', his: 'ประวัติการแก้ไข', db: 'ระบบ_ห้ามแก้' };
var KEYS = [
  ['ac', 'เกิดเหตุ (ครั้ง)'], ['lac', 'เกิดเหตุ ปีก่อน'], ['de', 'เสียชีวิต (ราย)'], ['lde', 'เสียชีวิต ปีก่อน'],
  ['in', 'บาดเจ็บ (ราย)'], ['lin', 'บาดเจ็บ ปีก่อน'], ['ve', 'รถเรียกตรวจ (คัน)'], ['vi', 'พบการกระทำผิด (คัน)'],
  ['cg', 'ตั้งจุดกวดขัน (ครั้ง)'], ['cm', 'ตั้งจุดตรวจเมา (ครั้ง)'], ['ten', '10 ข้อหาหลัก (ราย)'],
  ['sp', 'เร็ว (ราย)'], ['dr', 'เมา (ราย)'], ['he', 'หมวก (ราย)'], ['be', 'เข็มขัด (ราย)'], ['wr', 'ย้อนศร (ราย)']];
var META = { name: 'ชื่อเทศกาล', year: 'ปี พ.ศ.', time: 'เวลานำเสนอ', start: 'วันแรก', org: 'ชื่อหน่วยงาน', src: 'แหล่งข้อมูล', n: 'จำนวนวัน', theme: 'ธีม' };

/* ---------- ติดตั้ง ---------- */
function setup() {
  var p = PropertiesService.getScriptProperties(), ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = p.getProperty('SS') ? SpreadsheetApp.openById(p.getProperty('SS')) : SpreadsheetApp.create('ฐานข้อมูลรายงานสถิติเทศกาล');
  p.setProperty('SS', ss.getId());
  ss.setSpreadsheetTimeZone('Asia/Bangkok');
  var s = sheet_(ss, SH.usr, ['ชื่อผู้ใช้', 'ชื่อ-สกุล', 'ตำแหน่ง', 'สิทธิ์', 'สถานะ', 'เกลือ', 'รหัสผ่าน (เข้ารหัส)', 'รุ่น']);
  if (s.getLastRow() < 2) {
    // มีไฟล์ Accounts.gs ใช้รายชื่อในนั้น ถ้าไม่มี สร้างบัญชี admin พร้อมรหัสสุ่ม
    var seed = typeof SEED !== 'undefined' && SEED.length ? SEED : null;
    if (!seed) {
      var tmp = rand_().slice(0, 12), salt = rand_().slice(0, 24);
      seed = [['admin', 'ผู้ดูแลระบบ', 'ผู้ดูแลระบบ', 'admin', salt, hash_(tmp, salt)]];
      Logger.log('บัญชีแรก ชื่อผู้ใช้: admin รหัสผ่านชั่วคราว: ' + tmp + ' (เปลี่ยนทันทีหลังเข้าใช้)');
    }
    s.getRange(2, 1, seed.length, 8).setValues(seed.map(function (u) { return [u[0], u[1], u[2], u[3], 'ใช้งาน', "'" + u[4], "'" + u[5], 1]; }));
  }
  s.hideColumns(6, 3);
  sheet_(ss, SH.log, ['เวลา', 'ชื่อผู้ใช้', 'ผล']);
  sheet_(ss, SH.day, ['รหัส', 'เทศกาล', 'ปี พ.ศ.', 'วันที่ (ลำดับ)', 'วันเดือนปี'].concat(KEYS.map(function (k) { return k[1]; }), ['รวมตั้งด่าน (ครั้ง)', 'รวม 5 ข้อหา (ราย)', 'บันทึกล่าสุด', 'ผู้กรอก']));
  sheet_(ss, SH.his, ['เวลาที่แก้', 'ผู้กรอก', 'เทศกาล', 'วันที่ของข้อมูล', 'รายการ', 'ค่าเดิม', 'ค่าใหม่', 'รหัสเทศกาล', 'รหัสรายการ']);
  var d = sheet_(ss, SH.db, ['รหัส', 'ข้อมูล', 'บันทึกล่าสุด']);
  d.hideSheet();
  [SH.usr, SH.log, SH.day, SH.his, SH.db].forEach(function (n) {
    var h = ss.getSheetByName(n);
    if (!h.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) h.protect().setDescription('ระบบเขียนเอง ห้ามแก้หรือลบ').setWarningOnly(true);
  });
  if (!p.getProperty('FOLDER')) p.setProperty('FOLDER', DriveApp.createFolder('สำรองข้อมูล รายงานสถิติเทศกาล').getId());
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'backupDaily'; });
  if (!has) ScriptApp.newTrigger('backupDaily').timeBased().everyDays(1).atHour(23).create();
  CacheService.getScriptCache().remove('users');
  Logger.log('ติดตั้งเรียบร้อย มีผู้ใช้ ' + (s.getLastRow() - 1) + ' บัญชี');
  Logger.log('ฐานข้อมูล: ' + ss.getUrl());
}

function sheet_(ss, name, head) {
  var s = ss.getSheetByName(name) || ss.insertSheet(name);
  if (s.getLastRow() < 1) {
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#8a1538').setFontColor('#ffffff');
    s.setFrozenRows(1);
  }
  return s;
}
/* สำรองไฟล์ฐานข้อมูลทั้งไฟล์ทุกคืน (เก็บทุกฉบับ ไม่ลบอัตโนมัติ) */
function backupDaily() {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('REV') === p.getProperty('REV_BACKUP')) return; // ไม่มีอะไรเปลี่ยนตั้งแต่ครั้งก่อน
  var name = 'สำรอง_' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd_HHmm');
  DriveApp.getFileById(p.getProperty('SS')).makeCopy(name, DriveApp.getFolderById(p.getProperty('FOLDER')));
  p.setProperty('REV_BACKUP', p.getProperty('REV') || '');
}

/* ---------- หน้าเว็บ ---------- */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('รายงานสถิติเทศกาล')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- อ่านข้อมูล (ต้องเข้าสู่ระบบ) ---------- */
function apiLoad(tok, rev) {
  auth_(tok);
  var c = CacheService.getScriptCache(), now = c.get('rev');
  if (rev && rev === now) return JSON.stringify({ rev: now, same: true });
  var p = PropertiesService.getScriptProperties(); now = p.getProperty('REV') || '0'; c.put('rev', now, 21600);
  if (rev && rev === now) return JSON.stringify({ rev: now, same: true });
  var o = { rev: now, reports: {}, backgrounds: {}, logo: p.getProperty('LOGO') || '' };
  rows_(db_()).forEach(function (r) {
    var id = String(r[0]);
    if (id.indexOf('bg:') === 0) { if (r[1] === 'on') o.backgrounds[id.slice(3)] = { at: 1 }; }
    else if (id) try { o.reports[id] = JSON.parse(r[1]); } catch (e) { }
  });
  return JSON.stringify(o);
}
function apiImage(tok, id) {
  auth_(tok);
  var p = PropertiesService.getScriptProperties();
  var ok = id === p.getProperty('LOGO') || rows_(db_()).some(function (r) { return r[0] === 'bg:' + id && r[1] === 'on'; });
  if (!ok) throw new Error('NOIMG');
  var b = DriveApp.getFileById(id).getBlob();
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}

/* ---------- เขียนข้อมูล ---------- */

/* patch มีเฉพาะรายการที่เปลี่ยน; first = เทศกาลที่ยังไม่เคยบันทึก */
function apiSave(tok, id, patch, first) {
  var by = auth_(tok).name;
  if (!/^[A-Za-z0-9_-]{1,40}$/.test(id)) throw new Error('BADID');
  patch = JSON.parse(patch);
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var sh = db_(), all = rows_(sh), at = -1, cur = { d: {} }, log = [], k, i;
    for (i = 0; i < all.length; i++) if (String(all[i][0]) === id) { at = i + 2; cur = JSON.parse(all[i][1]); break; }
    if (at < 0 && !patch.start) throw new Error('NODOC');
    cur.d = cur.d || {};
    for (k in META) if (patch[k] !== undefined) {
      var v = k === 'year' || k === 'n' ? int_(patch[k]) : text_(patch[k], 300);
      if (v === null || v === '' || (k === 'start' && !/^\d{4}-\d{2}-\d{2}$/.test(v)) || (k === 'n' && (v < 1 || v > 10)) || (first && at > 0)) continue;
      if (cur[k] !== v) { if (at > 0) log.push([k, '', cur[k], v]); cur[k] = v; }
    }
    if (patch.sample === true && at < 0) cur.sample = true;
    KEYS.forEach(function (q) {
      var a = patch.d && patch.d[q[0]];
      if (!Array.isArray(a)) return;
      var o = cur.d[q[0]] || [], out = [];
      for (var j = 0; j < (cur.n || 7); j++) {
        var x = int_(a[j]), old = o[j] === undefined ? null : o[j];
        if (first && x === null) x = old; // การบันทึกครั้งแรกไม่ทับตัวเลขที่คนอื่นกรอกไว้ก่อน
        out.push(x);
        if (x !== old) log.push([q[0], j + 1, old, x]);
      }
      cur.d[q[0]] = out;
    });
    var t = new Date(), stamp = Utilities.formatDate(t, 'Asia/Bangkok', 'dd/MM/yyyy HH:mm:ss');
    // เก็บค่าเดิมก่อนเสมอ แล้วจึงเขียนค่าใหม่
    if (log.length) {
      var h = book_().getSheetByName(SH.his), nm = {};
      KEYS.forEach(function (q) { nm[q[0]] = q[1]; });
      h.getRange(h.getLastRow() + 1, 1, log.length, 9).setValues(log.map(function (l) {
        return [t, safe_(by), safe_(cur.name), l[1] ? 'วันที่ ' + l[1] : '-', nm[l[0]] || META[l[0]], cell_(l[2]), cell_(l[3]), id, l[1] ? 'd.' + l[0] + '.' + (l[1] - 1) : l[0]];
      }));
    }
    var js = JSON.stringify(cur);
    if (at > 0) sh.getRange(at, 2, 1, 2).setValues([[js, t]]); else sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setValues([[id, js, t]]);
    daily_(id, cur, stamp, by);
    return bump_();
  } finally { lock.releaseLock(); }
}

function daily_(id, r, stamp, by) {
  var s = book_().getSheetByName(SH.day), all = rows_(s), have = {}, i;
  for (i = 0; i < all.length; i++) if (String(all[i][0]) === id) have[all[i][3]] = i + 2;
  var p = r.start.split('-').map(Number);
  for (i = 0; i < r.n; i++) {
    var d = new Date(p[0], p[1] - 1, p[2] + i, 12), g = function (k) { var a = r.d[k]; return a && a[i] !== null && a[i] !== undefined ? a[i] : ''; };
    var sum = function (ks) { var z = '', n = 0; ks.forEach(function (k) { var x = g(k); if (x !== '') { n += x; z = n; } }); return z; };
    var row = [id, safe_(r.name) + (r.sample ? ' (ตัวอย่าง)' : ''), r.year, i + 1, "'" + d.getDate() + '/' + (d.getMonth() + 1) + '/' + (d.getFullYear() + 543)]
      .concat(KEYS.map(function (q) { return g(q[0]); }), [sum(['cg', 'cm']), sum(['sp', 'dr', 'he', 'be', 'wr'])]);
    var at = have[i + 1];
    if (at) {
      var old = all[at - 2].slice(5, 21).join('|'), now = row.slice(5, 21).join('|');
      s.getRange(at, 1, 1, row.length).setValues([row]);
      if (old !== now) s.getRange(at, row.length + 1, 1, 2).setValues([["'" + stamp, safe_(by)]]);
    } else s.getRange(s.getLastRow() + 1, 1, 1, row.length + 2).setValues([row.concat(["'" + stamp, safe_(by)])]);
  }
}

function apiHistory(tok) {
  auth_(tok);
  return JSON.stringify(rows_(book_().getSheetByName(SH.his)).map(function (r) {
    return { t: new Date(r[0]).getTime(), by: String(r[1]), id: String(r[7]), p: String(r[8]), o: r[5] === '' ? null : r[5], n: r[6] === '' ? null : r[6] };
  }));
}

/* ---------- รูปภาพ ---------- */
function apiUpload(tok, dataUrl, kind) {
  auth_(tok);
  var m = /^data:(image\/(?:png|jpeg));base64,([A-Za-z0-9+\/=]+)$/.exec(dataUrl);
  if (!m || dataUrl.length > 12e6) throw new Error('BADIMG');
  var p = PropertiesService.getScriptProperties();
  var f = DriveApp.getFolderById(p.getProperty('FOLDER')).createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], (kind === 'logo' ? 'โลโก้_' : 'พื้นหลัง_') + new Date().getTime() + (m[1] === 'image/png' ? '.png' : '.jpg')));
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    if (kind === 'logo') p.setProperty('LOGO', f.getId());
    else { var s = db_(); s.getRange(s.getLastRow() + 1, 1, 1, 3).setValues([['bg:' + f.getId(), 'on', new Date()]]); }
    bump_();
  } finally { lock.releaseLock(); }
  return f.getId();
}
/* เอารูปออกจากหน้าเว็บ แต่ไฟล์ยังอยู่ใน Google Drive */
function apiHideImage(tok, id) {
  auth_(tok);
  var s = db_(), a = rows_(s);
  for (var i = 0; i < a.length; i++) if (a[i][0] === 'bg:' + id) s.getRange(i + 2, 2).setValue('off');
  return bump_();
}

/* ---------- เข้าสู่ระบบ ---------- */
function users_() {
  var c = CacheService.getScriptCache(), s = c.get('users');
  if (s) return JSON.parse(s);
  var o = {};
  rows_(book_().getSheetByName(SH.usr)).forEach(function (r, i) {
    if (r[0]) o[String(r[0]).toLowerCase()] = { row: i + 2, u: String(r[0]), name: String(r[1]), pos: String(r[2]), role: r[3] === 'admin' ? 'admin' : 'user', on: r[4] === 'ใช้งาน', salt: String(r[5]), hash: String(r[6]), ver: Number(r[7]) || 1 };
  });
  c.put('users', JSON.stringify(o), 300);
  return o;
}
function hex_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8).map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join(''); }
function hash_(pw, salt) { var x = hex_(salt + ':' + pw); for (var i = 0; i < 300; i++) x = hex_(x + salt); return x; }
function rand_() { return hex_(Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid()); }
function pub_(u) { return { u: u.u, name: u.name, pos: u.pos, role: u.role, on: u.on }; }
function note_(u, t) { var s = book_().getSheetByName(SH.log); s.getRange(s.getLastRow() + 1, 1, 1, 3).setValues([[new Date(), safe_(text_(u, 40)), t]]); }
function fail_(key) { var c = CacheService.getScriptCache(), n = Number(c.get(key) || 0) + 1; c.put(key, String(n), 600); return n; }

function apiLogin(user, pw, keep) {
  var key = text_(user, 40).toLowerCase(), c = CacheService.getScriptCache(), bad = 'bad:' + hex_(key).slice(0, 20);
  if (Number(c.get(bad) || 0) >= 5 || Number(c.get('badall') || 0) >= 100) throw new Error('BUSY');
  var u = users_()[key], ok = hash_(String(pw || '').slice(0, 100), u ? u.salt : 'x') === (u ? u.hash : '');
  if (!ok || !u.on) {
    fail_('badall');
    if (fail_(bad) === 5) note_(key, 'ใส่รหัสผิด 5 ครั้ง ระงับ 10 นาที');
    throw new Error('WRONG');
  }
  c.remove(bad);
  var p = PropertiesService.getScriptProperties(), now = new Date().getTime(), all = p.getProperties(), tok = rand_();
  for (var k in all) if (k.indexOf('ses:') === 0 && JSON.parse(all[k]).x < now) p.deleteProperty(k);
  p.setProperty('ses:' + hex_(tok), JSON.stringify({ u: key, v: u.ver, x: now + (keep ? 30 * 24 : 12) * 36e5 }));
  note_(u.u, 'เข้าสู่ระบบ');
  return JSON.stringify({ token: tok, user: pub_(u) });
}
function auth_(tok) {
  if (!/^[0-9a-f]{64}$/.test(String(tok || ''))) throw new Error('AUTH');
  var k = 'ses:' + hex_(tok), c = CacheService.getScriptCache(), s = c.get(k);
  if (!s) { s = PropertiesService.getScriptProperties().getProperty(k); if (s) c.put(k, s, 3600); }
  if (!s) throw new Error('AUTH');
  s = JSON.parse(s);
  var u = users_()[s.u];
  if (!u || !u.on || u.ver !== s.v || s.x < new Date().getTime()) throw new Error('AUTH');
  return u;
}
function apiMe(tok) { return JSON.stringify(pub_(auth_(tok))); }
function apiLogout(tok) { var k = 'ses:' + hex_(String(tok)); CacheService.getScriptCache().remove(k); PropertiesService.getScriptProperties().deleteProperty(k); return true; }

/* เปลี่ยนรหัสของตัวเอง (ต้องใส่รหัสเดิม) หรือ admin ตั้งให้ผู้อื่น */
function apiSetPass(tok, target, oldPw, pw) {
  var me = auth_(tok), key = text_(target, 40).toLowerCase(), u = users_()[key], self = me.u.toLowerCase() === key;
  if (!u || (!self && me.role !== 'admin')) throw new Error('DENY');
  if (self) {
    var bad = 'badpw:' + key;
    if (Number(CacheService.getScriptCache().get(bad) || 0) >= 5) throw new Error('BUSY');
    if (hash_(String(oldPw || ''), u.salt) !== u.hash) { fail_(bad); throw new Error('WRONG'); }
  }
  pw = String(pw || '');
  if (pw.length < 6 || pw.length > 100) throw new Error('SHORT');
  var salt = rand_().slice(0, 24);
  book_().getSheetByName(SH.usr).getRange(u.row, 6, 1, 3).setValues([["'" + salt, "'" + hash_(pw, salt), u.ver + 1]]);
  CacheService.getScriptCache().remove('users');
  note_(u.u, 'เปลี่ยนรหัสผ่านโดย ' + me.u);
  return true;
}
function admin_(tok) { var u = auth_(tok); if (u.role !== 'admin') throw new Error('DENY'); return u; }
function apiUsers(tok) { admin_(tok); var o = users_(); return JSON.stringify(Object.keys(o).map(function (k) { return pub_(o[k]); })); }
function apiAddUser(tok, user, name, pos, role, pw) {
  var me = admin_(tok);
  user = text_(user, 30); name = text_(name, 80); pos = text_(pos, 80); pw = String(pw || '');
  if (!/^[A-Za-z0-9._-]{3,30}$/.test(user) || !name) throw new Error('BADUSER');
  if (pw.length < 6 || pw.length > 100) throw new Error('SHORT');
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    CacheService.getScriptCache().remove('users');
    if (users_()[user.toLowerCase()]) throw new Error('EXISTS');
    var s = book_().getSheetByName(SH.usr), salt = rand_().slice(0, 24);
    s.getRange(s.getLastRow() + 1, 1, 1, 8).setValues([["'" + user, safe_(name), safe_(pos), role === 'admin' ? 'admin' : 'user', 'ใช้งาน', "'" + salt, "'" + hash_(pw, salt), 1]]);
    CacheService.getScriptCache().remove('users');
  } finally { lock.releaseLock(); }
  note_(user, 'เพิ่มบัญชีโดย ' + me.u);
  return true;
}
function apiSetActive(tok, target, on) {
  var me = admin_(tok), u = users_()[text_(target, 40).toLowerCase()];
  if (!u || u.u === me.u) throw new Error('DENY');
  var s = book_().getSheetByName(SH.usr);
  s.getRange(u.row, 5).setValue(on ? 'ใช้งาน' : 'ระงับ');
  s.getRange(u.row, 8).setValue(u.ver + 1);
  CacheService.getScriptCache().remove('users');
  note_(u.u, (on ? 'เปิดใช้งานโดย ' : 'ระงับโดย ') + me.u);
  return true;
}

/* ---------- ส่วนช่วย ---------- */
function book_() {
  var id = PropertiesService.getScriptProperties().getProperty('SS');
  if (!id) throw new Error('SETUP');
  return SpreadsheetApp.openById(id);
}
function db_() { return book_().getSheetByName(SH.db); }
function rows_(s) { var n = s.getLastRow(); return n < 2 ? [] : s.getRange(2, 1, n - 1, s.getLastColumn()).getValues(); }
function bump_() { var p = PropertiesService.getScriptProperties(), v = String(Number(p.getProperty('REV') || 0) + 1); p.setProperty('REV', v); CacheService.getScriptCache().put('rev', v, 21600); return v; }
function int_(v) { return typeof v === 'number' && isFinite(v) && v >= 0 && v <= 999999999 ? Math.floor(v) : null; }
function text_(v, n) { return String(v === null || v === undefined ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n); }
function safe_(v) { v = String(v === null || v === undefined ? '' : v); return /^[=+\-@']/.test(v) ? "'" + v : v; }
function cell_(v) { return v === null || v === undefined ? '' : typeof v === 'number' ? v : safe_(v); }
