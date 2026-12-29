/**
 * Code.gs — Backend API สำหรับแอปลงทะเบียนอาหารโรงครัว (มิตรลาว)
 * ------------------------------------------------------------
 * วิธีติดตั้ง (ทำครั้งเดียว):
 * 1) เปิด Google Sheet "ระบบลงทะเบียนอาหารโรงครัว - ฐานข้อมูล"
 * 2) เมนู Extensions > Apps Script
 * 3) ลบโค้ดเดิมในไฟล์ Code.gs (ถ้ามี) แล้ววางไฟล์นี้ทั้งหมดแทน
 * 4) กด Deploy > New deployment > เลือกประเภท "Web app"
 *      - Execute as: Me (บัญชีของคุณ)
 *      - Who has access: Anyone
 * 5) กด Deploy แล้วอนุญาตสิทธิ์ (Authorize access) ตามที่ Google ถาม
 * 6) คัดลอก "Web app URL" ที่ได้ (ลงท้ายด้วย /exec) ส่งให้ผู้พัฒนาแอป
 *    เพื่อนำไปใส่ในไฟล์แอป (ตัวแปร API_URL)
 *
 * ทุกครั้งที่แก้โค้ดนี้ ต้องกด Deploy > Manage deployments > แก้ไข (ไอคอนดินสอ)
 * > Version: New version > Deploy ใหม่ (URL เดิมยังใช้ได้)
 *
 * [อัปเดต ส.ค. 2026] เพิ่มระบบแคชฝั่งเซิร์ฟเวอร์ (CacheService)
 * - อ่าน state ซ้ำ ๆ จะเสิร์ฟจากแคชทันที ไม่ต้องอ่านชีททุกแท็บใหม่ทุกครั้ง
 * - ทุกการเขียน (ลงทะเบียน/บันทึกเมนู/ตั้งรอบใหม่/เช็คอิน) จะเลื่อนเลขรุ่นแคช
 *   ทำให้การอ่านครั้งถัดไปได้ข้อมูลใหม่เสมอ ไม่มีทางได้ข้อมูลค้าง
 */

const SS = SpreadsheetApp.getActiveSpreadsheet();
const SHEET_CONFIG = 'Config';
const SHEET_MENU = 'เมนูรายวัน';
const SHEET_REG = 'การลงทะเบียน';
const SHEET_HMENU = 'ประวัติเมนู';
const SHEET_HREG = 'ประวัติลงทะเบียน';
const SHEET_CI = 'เช็คอิน';
const SHEET_FB = 'ข้อเสนอแนะ';

// ช่วงเวลาสแกน QR เช็คอิน (เวลาไทย) — ต้องตรงกับในแอป
const CI_WINDOWS = {
  breakfast: ['06:30', '08:00'],
  lunch: ['11:55', '13:10'],
  dinner: ['16:00', '18:30']
};

function getOrCreateSheet(name, headers) {
  var sh = SS.getSheetByName(name);
  if (!sh) {
    sh = SS.insertSheet(name);
    sh.appendRow(headers);
  }
  return sh;
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function sheet(name) {
  const sh = SS.getSheetByName(name);
  if (!sh) throw new Error('ไม่พบชีต: ' + name);
  return sh;
}

// Google Sheet อาจแปลงข้อความวันที่เป็น Date object อัตโนมัติ — แปลงกลับเป็น yyyy-MM-dd เสมอ
function isoD(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Bangkok', 'yyyy-MM-dd');
  return String(v || '');
}

// ---------- SERVER CACHE (ทำให้ตอบไวขึ้นมาก) ----------
// หลักการ: เก็บ "เลขรุ่นข้อมูล" (sgen) ไว้ — ทุกครั้งที่มีการเขียน เลขนี้ +1
// ผล state ของแต่ละรุ่นถูกแคชแยกคีย์ตามเลขรุ่น การอ่านหลังการเขียนจึงพลาดแคชเก่าเสมอ (ไม่มีข้อมูลค้าง)
var CACHE_TTL = 21600; // 6 ชม. — TTL ของ "เนื้อ state" (คีย์ตามเลขรุ่น จึงไม่ค้างถ้าเลขรุ่นเดิน)
var SGEN_TTL = 30;     // TTL สั้นของ "เลขรุ่น sgen" — กันแคชเลขรุ่นค้างยาว: ถ้าค้างจะหายเองใน 30 วิ
                       // (แหล่งจริงของ sgen คือ Script Properties ซึ่งเดินเสมอ; cache แค่ช่วยลดการอ่าน)
function _cache() { return CacheService.getScriptCache(); }
function _getGen() {
  var c = _cache(); var g = c.get('sgen');
  if (g === null || g === undefined) {
    g = PropertiesService.getScriptProperties().getProperty('sgen') || '0';
    try { c.put('sgen', g, SGEN_TTL); } catch (e) {}
  }
  return g;
}
function _bumpGen() {
  try {
    var p = PropertiesService.getScriptProperties();
    var g = String((Number(p.getProperty('sgen')) || 0) + 1);
    p.setProperty('sgen', g);
    _cache().put('sgen', g, SGEN_TTL);
  } catch (e) {}
}
// state อาจใหญ่กว่า 100KB (ลิมิตต่อคีย์ของ CacheService) จึงหั่นเป็นท่อนละ 90,000 ตัวอักษร
function _cacheGetState(gen) {
  try {
    var c = _cache(); var n = Number(c.get('st_' + gen + '_n')) || 0;
    if (!n) return null;
    var keys = []; for (var i = 0; i < n; i++) keys.push('st_' + gen + '_' + i);
    var got = c.getAll(keys); var s = '';
    for (var j = 0; j < n; j++) { var part = got['st_' + gen + '_' + j]; if (part === undefined || part === null) return null; s += part; }
    return s;
  } catch (e) { return null; }
}
function _cachePutState(gen, s) {
  try {
    var c = _cache(); var CH = 90000; var n = Math.ceil(s.length / CH) || 1;
    var obj = {}; for (var i = 0; i < n; i++) obj['st_' + gen + '_' + i] = s.substr(i * CH, CH);
    c.putAll(obj, CACHE_TTL);
    c.put('st_' + gen + '_n', String(n), CACHE_TTL);
  } catch (e) { /* แคชไม่สำเร็จก็แค่เสิร์ฟช้าลง ข้อมูลยังถูกต้อง */ }
}

// ---------- READ STATE ----------
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'state';
    const scope = (e && e.parameter && e.parameter.scope) || 'full';
    if (action === 'state') {
      var gen = _getGen();
      if (scope === 'slim') {
        var slimKey = 'slim_' + gen;
        var slimHit = _cacheGetState(slimKey);
        if (slimHit) return ContentService.createTextOutput(slimHit).setMimeType(ContentService.MimeType.JSON);
        var full = getState();
        var slim = { rounds: full.rounds, startDate: full.startDate, menuPub: full.menuPub, regGen: full.regGen, regDeadline: full.regDeadline, menu: full.menu, registrations: full.registrations, checkins: full.checkins, recent: full.history.slice(-2).map(function (h) { return { startDate: h.startDate, rounds: h.rounds, menu: h.menu, registrations: {} }; }), _slim: true };
        var ss = JSON.stringify(slim);
        _cachePutState(slimKey, ss);
        return ContentService.createTextOutput(ss).setMimeType(ContentService.MimeType.JSON);
      }
      var hit = _cacheGetState(gen);
      if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
      var s = JSON.stringify(getState());
      _cachePutState(gen, s);
      return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
    }
    if (action === 'pushOut') return ContentService.createTextOutput(CacheService.getScriptCache().get('po_' + e.parameter.id) || '{"ok":false}').setMimeType(ContentService.MimeType.JSON);   // ตัวส่งแจ้งเตือนมาอ่านข้อความ
    return jsonOut({ error: 'unknown action: ' + action });
  } catch (err) {
    return jsonOut({ error: String(err) });
  }
}

function getState() {
  // Config
  const cfgSh = sheet(SHEET_CONFIG);
  const cfgVals = cfgSh.getDataRange().getValues(); // [ [key,value,desc], ... ]
  let rounds = 3, startDate = '', menuPub = 0, regGen = 0, regDeadline = '';
  for (let i = 1; i < cfgVals.length; i++) {
    const k = cfgVals[i][0];
    if (k === 'rounds') rounds = Number(cfgVals[i][1]) || 3;
    if (k === 'startDate') startDate = isoD(cfgVals[i][1]);
    if (k === 'menuPub') menuPub = Number(cfgVals[i][1]) || 0;
    if (k === 'regGen') regGen = Number(cfgVals[i][1]) || 0;
    if (k === 'regDeadline') { var _rd = cfgVals[i][1]; regDeadline = (_rd instanceof Date) ? _rd.toISOString() : String(_rd || ''); }
  }

  // เมนูรายวัน -> { dayIndex: { mealKey: [items...] } }
  const menuSh = sheet(SHEET_MENU);
  const menuVals = menuSh.getDataRange().getValues(); // header + rows: dayIndex,dateISO,mealKey,itemsJson
  const menu = {};
  for (let i = 1; i < menuVals.length; i++) {
    const row = menuVals[i];
    const dayIndex = row[0];
    if (dayIndex === '' || dayIndex === null || dayIndex === undefined) continue;
    const mealKey = row[2];
    let items = [];
    try { items = JSON.parse(row[3] || '[]'); } catch (e2) { items = []; }
    if (!menu[dayIndex]) menu[dayIndex] = {};
    menu[dayIndex][mealKey] = items;
  }

  // การลงทะเบียน -> { code: { dayIndex: { breakfast, lunch, dinner } } }
  const regSh = sheet(SHEET_REG);
  const regVals = regSh.getDataRange().getValues(); // header + rows: code,dayIndex,breakfast,lunch,dinner,updatedAt
  const registrations = {};
  for (let i = 1; i < regVals.length; i++) {
    const row = regVals[i];
    const code = row[0];
    if (code === '' || code === null || code === undefined) continue;
    const dayIndex = row[1];
    const rec = {};
    if (row[2] !== '' && row[2] !== null) rec.breakfast = !!row[2];
    if (row[3] !== '' && row[3] !== null) rec.lunch = !!row[3];
    if (row[4] !== '' && row[4] !== null) rec.dinner = !!row[4];
    if (!registrations[code]) registrations[code] = {};
    registrations[code][dayIndex] = rec;
  }

  // ประวัติรอบเก่า -> [ { startDate, rounds, menu, registrations } ]
  var history = [];
  var hmap = {};
  var hm = SS.getSheetByName(SHEET_HMENU);
  if (hm) {
    var hmVals = hm.getDataRange().getValues(); // roundId,dayIndex,dateISO,mealKey,itemsJson
    for (var i = 1; i < hmVals.length; i++) {
      var rid = hmVals[i][0];
      if (rid === '' || rid === null) continue;
      if (!hmap[rid]) { var p = String(rid).split('|'); hmap[rid] = { startDate: p[0], rounds: Number(p[1]) || 0, menu: {}, registrations: {} }; }
      var di = hmVals[i][1], mk = hmVals[i][3];
      var items = []; try { items = JSON.parse(hmVals[i][4] || '[]'); } catch (e3) { items = []; }
      if (!hmap[rid].menu[di]) hmap[rid].menu[di] = {};
      hmap[rid].menu[di][mk] = items;
    }
  }
  var hr = SS.getSheetByName(SHEET_HREG);
  if (hr) {
    var hrVals = hr.getDataRange().getValues(); // roundId,code,dayIndex,breakfast,lunch,dinner,updatedAt
    for (var j = 1; j < hrVals.length; j++) {
      var rid2 = hrVals[j][0];
      if (rid2 === '' || rid2 === null) continue;
      if (!hmap[rid2]) { var p2 = String(rid2).split('|'); hmap[rid2] = { startDate: p2[0], rounds: Number(p2[1]) || 0, menu: {}, registrations: {} }; }
      var code = hrVals[j][1], di2 = hrVals[j][2];
      var rec2 = {};
      if (hrVals[j][3] !== '' && hrVals[j][3] !== null) rec2.breakfast = !!hrVals[j][3];
      if (hrVals[j][4] !== '' && hrVals[j][4] !== null) rec2.lunch = !!hrVals[j][4];
      if (hrVals[j][5] !== '' && hrVals[j][5] !== null) rec2.dinner = !!hrVals[j][5];
      if (!hmap[rid2].registrations[code]) hmap[rid2].registrations[code] = {};
      hmap[rid2].registrations[code][di2] = rec2;
    }
  }
  Object.keys(hmap).sort().forEach(function (k) { history.push(hmap[k]); });

  // เช็คอิน (สแกน QR หน้าโรงอาหาร) -> { dateISO: { mealKey: count } }
  var checkins = {};
  var ciSh = SS.getSheetByName(SHEET_CI);
  if (ciSh) {
    var ciVals = ciSh.getDataRange().getValues(); // dateISO, mealKey, count
    for (var c = 1; c < ciVals.length; c++) {
      var cd = isoD(ciVals[c][0]);
      if (!cd) continue;
      if (!checkins[cd]) checkins[cd] = {};
      checkins[cd][ciVals[c][1]] = Number(ciVals[c][2]) || 0;
    }
  }

  // ข้อเสนอแนะ/ผลประเมิน -> [ { roundId, ts, unit, ratings, comment } ]  (ไม่ส่ง code/ชื่อ ออกไป เพื่อความเป็นส่วนตัว)
  var feedback = [];
  var fbSh = SS.getSheetByName(SHEET_FB);
  if (fbSh) {
    var fv = fbSh.getDataRange().getValues(); // roundId,ts,code,unit,taste,clean,portion,variety,comment
    for (var f = 1; f < fv.length; f++) {
      if ((fv[f][0] === '' || fv[f][0] === null) && (fv[f][1] === '' || fv[f][1] === null)) continue;
      var tt = fv[f][1];
      var tsStr = (tt instanceof Date) ? Utilities.formatDate(tt, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm') : String(tt || '');
      feedback.push({
        roundId: String(fv[f][0]), ts: tsStr, unit: String(fv[f][3] || ''),
        ratings: { taste: Number(fv[f][4]) || 0, clean: Number(fv[f][5]) || 0, portion: Number(fv[f][6]) || 0, variety: Number(fv[f][7]) || 0 },
        comment: String(fv[f][8] || '')
      });
    }
  }

  return { rounds: rounds, startDate: startDate, menuPub: menuPub, regGen: regGen, regDeadline: regDeadline, menu: menu, registrations: registrations, history: history, checkins: checkins, feedback: feedback };
}

// ---------- WRITE ACTIONS ----------
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action;
    // ส่งแจ้งเตือน push (ไม่เปลี่ยนข้อมูล จึงไม่ต้องเลื่อนรุ่นแคช) — ตอบกลับทันที
    if (action === 'pushNotify') return jsonOut(osPush_(data.heading, data.content, data.url, data.aud));
    if (action === 'getFeedback') return jsonOut(getFeedback(data));   // อ่านข้อเสนอแนะตรงจากชีต (ไม่ผ่านแคช)
    if (action === 'bustCache') return jsonOut(bustCache());           // ล้างแคช state ที่ค้าง
    if (action === 'gardenSync') return jsonOut(gardenSync(data));     // สวนของฉัน
    if (action === 'palSync') return jsonOut(palSync(data));           // เพื่อนในเกมสวน
    if (action === 'gameSync') return jsonOut(gameSync(data));         // คะแนนเกม (ไม่เกี่ยวกับ state จึงไม่เลื่อนรุ่นแคช)
    var out = null;
    if (action === 'saveConfig') out = saveConfig(data);
    else if (action === 'saveMenuDay') out = saveMenuDay(data);
    else if (action === 'saveHistMenu') out = saveHistMenu(data);
    else if (action === 'saveRegistrationDay') out = saveRegistrationDay(data);
    else if (action === 'saveRegistration') out = saveRegistration(data);
    else if (action === 'newRound') out = newRound(data);
    else if (action === 'checkin') out = checkin(data);
    else if (action === 'clearRegistrations') out = clearRegistrations(data);
    else if (action === 'restoreRound') out = restoreRound(data);
    else if (action === 'purgeHistory') out = purgeHistory(data);
    else if (action === 'saveFeedback') out = saveFeedback(data);
    if (out === null) return jsonOut({ ok: false, error: 'unknown action: ' + action });
    _bumpGen(); // ข้อมูลเปลี่ยน → เลื่อนรุ่นแคช การอ่านครั้งถัดไปจะได้ข้อมูลใหม่
    return jsonOut(out);
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

// กู้คืนรอบจากประวัติกลับเข้ารอบปัจจุบัน (เขียนกลับทีเดียวรวดเดียว เร็ว+ครบ)
// data: { roundId: "yyyy-MM-dd|N" }  — คัดลอกเมนู+ลงทะเบียนของ roundId นั้นทับรอบปัจจุบัน
function restoreRound(data) {
  var roundId = String(data.roundId || '');
  if (!roundId) return { ok: false, error: 'no roundId' };
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var parts = roundId.split('|');
    var startDate = parts[0];
    var rounds = Number(parts[1]) || 0;
    // ----- เมนู: อ่านจากประวัติเมนู เขียนทับเมนูปัจจุบัน -----
    var menuSh = sheet(SHEET_MENU);
    clearDataRows(menuSh);
    var mOut = [];
    var hm = SS.getSheetByName(SHEET_HMENU);
    if (hm) {
      var hv = hm.getDataRange().getValues(); // roundId,dayIndex,dateISO,mealKey,itemsJson
      for (var i = 1; i < hv.length; i++) {
        if (String(hv[i][0]) === roundId) mOut.push([hv[i][1], hv[i][2], hv[i][3], hv[i][4]]);
      }
    }
    if (mOut.length) menuSh.getRange(2, 1, mOut.length, 4).setValues(mOut);
    // ----- ลงทะเบียน: อ่านจากประวัติลงทะเบียน เขียนทับรอบปัจจุบัน -----
    var regSh = sheet(SHEET_REG);
    clearDataRows(regSh);
    var rOut = [];
    var hr = SS.getSheetByName(SHEET_HREG);
    if (hr) {
      var rv = hr.getDataRange().getValues(); // roundId,code,dayIndex,breakfast,lunch,dinner,updatedAt
      for (var j = 1; j < rv.length; j++) {
        if (String(rv[j][0]) === roundId) rOut.push([rv[j][1], rv[j][2], rv[j][3], rv[j][4], rv[j][5], rv[j][6]]);
      }
    }
    if (rOut.length) regSh.getRange(2, 1, rOut.length, 6).setValues(rOut);
    // ----- ตั้ง Config เป็นรอบนี้ + เผยแพร่ -----
    saveConfig({ rounds: rounds, startDate: startDate, menuPub: 1, _skipAutoClear: true });
    return { ok: true, menuRows: mOut.length, regRows: rOut.length, people: (function () { var s = {}; rOut.forEach(function (r) { s[r[0]] = 1; }); return Object.keys(s).length; })() };
  } finally {
    lock.releaseLock();
  }
}

// อ่านข้อเสนอแนะตรงจากชีต (ไม่ผ่านแคช getState) — คืนโดยไม่มี code/ชื่อ
function getFeedback(data) {
  var roundId = (data && data.roundId) ? String(data.roundId) : '';
  var arr = [];
  var fbSh = SS.getSheetByName(SHEET_FB);
  if (fbSh) {
    var fv = fbSh.getDataRange().getValues(); // roundId,ts,code,unit,taste,clean,portion,variety,comment
    for (var f = 1; f < fv.length; f++) {
      if ((fv[f][0] === '' || fv[f][0] === null) && (fv[f][1] === '' || fv[f][1] === null)) continue;
      if (roundId && String(fv[f][0]) !== roundId) continue;
      var tt = fv[f][1];
      var ts = (tt instanceof Date) ? Utilities.formatDate(tt, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm') : String(tt || '');
      arr.push({ roundId: String(fv[f][0]), ts: ts, unit: String(fv[f][3] || ''),
        ratings: { taste: Number(fv[f][4]) || 0, clean: Number(fv[f][5]) || 0, portion: Number(fv[f][6]) || 0, variety: Number(fv[f][7]) || 0 },
        comment: String(fv[f][8] || '') });
    }
  }
  return { ok: true, feedback: arr };
}

// ล้างแคช state ที่ค้าง (แก้อาการ getState เสิร์ฟข้อมูลเก่าเพราะเลขรุ่น sgen หยุดเลื่อน)
function bustCache() {
  var out = { ok: true };
  try {
    var p = PropertiesService.getScriptProperties();
    var g = Number(p.getProperty('sgen')) || 0;
    var c = _cache();
    var keys = ['sgen'];
    for (var gg = 0; gg <= g + 2; gg++) { keys.push('st_' + gg + '_n'); for (var i = 0; i < 12; i++) keys.push('st_' + gg + '_' + i); }
    keys = keys.slice(0, 480);
    try { c.removeAll(keys); } catch (e) {}
    var ng = String(g + 1);
    try { p.setProperty('sgen', ng); } catch (e) {}
    try { c.put('sgen', ng, CACHE_TTL); } catch (e) {}
    out.gen = ng;
  } catch (e) { out.error = String(e); }
  return out;
}
// รันเองจาก Editor เพื่อล้างแคชทันที
function bustCacheNow() { return bustCache(); }

// บันทึกข้อเสนอแนะ/ผลประเมิน (เก็บ code ไว้กันซ้ำ 1 คน/รอบ แต่ getState จะไม่ส่ง code ออก)
// data: { roundId, code, unit, ratings:{taste,clean,portion,variety}, comment, ts }
function saveFeedback(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = getOrCreateSheet(SHEET_FB, ['roundId', 'ts', 'code', 'unit', 'taste', 'clean', 'portion', 'variety', 'comment']);
    var r = data.ratings || {};
    var row = [String(data.roundId || ''), String(data.ts || ''), String(data.code || ''), String(data.unit || ''),
      Number(r.taste) || '', Number(r.clean) || '', Number(r.portion) || '', Number(r.variety) || '', String(data.comment || '')];
    var vals = sh.getDataRange().getValues();
    var foundRow = -1;
    for (var i = 1; i < vals.length; i++) {
      if (String(vals[i][0]) === String(data.roundId) && String(vals[i][2]) === String(data.code)) { foundRow = i + 1; break; }
    }
    if (foundRow > 0) sh.getRange(foundRow, 1, 1, 9).setValues([row]);   // 1 คน/รอบ — แก้ทับของเดิม
    else sh.appendRow(row);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// ล้างประวัติรอบเก่า (ประวัติเมนู + ประวัติลงทะเบียน) เพื่อให้ state เล็ก/เร็ว — รอบปัจจุบันไม่ถูกแตะ
// data: { keepDays }  0/ไม่ส่ง = ลบประวัติทั้งหมด · เช่น 30 = เก็บเฉพาะรอบที่เริ่มภายใน 30 วันล่าสุด
function purgeHistory(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var keepDays = Number(data && data.keepDays) || 0;
    var cutoff = keepDays > 0 ? (Date.now() - keepDays * 86400000) : null;
    function roundStartMs(rid) {
      var p = String(rid).split('|')[0];
      var d = new Date(p + 'T00:00:00+07:00'); if (isNaN(d.getTime())) d = new Date(p);
      return isNaN(d.getTime()) ? 0 : d.getTime();
    }
    function purgeSheet(name) {
      var sh = SS.getSheetByName(name); if (!sh) return { removed: 0, kept: 0 };
      var vals = sh.getDataRange().getValues(); if (vals.length < 2) return { removed: 0, kept: 0 };
      var head = vals[0], keep = [];
      for (var i = 1; i < vals.length; i++) {
        var rid = vals[i][0]; if (rid === '' || rid === null) continue;
        if (cutoff !== null && roundStartMs(rid) >= cutoff) keep.push(vals[i]);
      }
      sh.clearContents();
      sh.getRange(1, 1, 1, head.length).setValues([head]);
      if (keep.length) sh.getRange(2, 1, keep.length, keep[0].length).setValues(keep);
      return { removed: (vals.length - 1) - keep.length, kept: keep.length };
    }
    var m = purgeSheet(SHEET_HMENU), r = purgeSheet(SHEET_HREG);
    _cleanReminderProps_();
    return { ok: true, menuRowsRemoved: m.removed, regRowsRemoved: r.removed, menuRowsKept: m.kept, regRowsKept: r.kept };
  } finally {
    lock.releaseLock();
  }
}
// (ทางเลือก) ล้างประวัติอัตโนมัติทุกเดือน — รันฟังก์ชันนี้ครั้งเดียวจาก Editor เพื่อติดตั้ง
function setupMonthlyPurgeTrigger() {
  var t = ScriptApp.getProjectTriggers();
  for (var i = 0; i < t.length; i++) if (t[i].getHandlerFunction() === 'monthlyPurge') ScriptApp.deleteTrigger(t[i]);
  ScriptApp.newTrigger('monthlyPurge').timeBased().onMonthDay(1).atHour(3).create();
  return 'ตั้งล้างประวัติอัตโนมัติทุกวันที่ 1 (~03:00) แล้ว — เก็บรอบใน 30 วันล่าสุด ลบที่เก่ากว่า';
}
function monthlyPurge() { var r = purgeHistory({ keepDays: 30 }); _bumpGen(); return r; }

// ล้างเฉพาะข้อมูลการลงทะเบียนของรอบปัจจุบัน (เมนู/Config/ประวัติ ไม่ถูกแตะ)
function clearRegistrations(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet(SHEET_REG);
    const last = sh.getLastRow();
    if (last > 1) sh.getRange(2, 1, last - 1, sh.getLastColumn()).clearContent();
    bumpRegGen();   // เปลี่ยน "รุ่นข้อมูล" เพื่อให้ทุกเครื่องรู้ว่าล้างแล้ว → ลงทะเบียนใหม่ได้
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// เพิ่มค่า regGen ใน Config ทีละ 1 (ใช้บอกทุกเครื่องว่าข้อมูลลงทะเบียนถูกรีเซ็ต)
function bumpRegGen() {
  const cfgSh = sheet(SHEET_CONFIG);
  const vals = cfgSh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (vals[i][0] === 'regGen') {
      cfgSh.getRange(i + 1, 2).setValue((Number(vals[i][1]) || 0) + 1);
      return;
    }
  }
  cfgSh.appendRow(['regGen', 1, 'รุ่นข้อมูลลงทะเบียน (เพิ่มขึ้นทุกครั้งที่ล้าง/เริ่มรอบใหม่)']);
}

function saveConfig(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cfgSh = sheet(SHEET_CONFIG);
    const vals = cfgSh.getDataRange().getValues();
    let foundPub = false, foundDl = false;
    var oldStart = '';
    for (let i = 1; i < vals.length; i++) {
      if (vals[i][0] === 'startDate') oldStart = isoD(vals[i][1]);
      if (vals[i][0] === 'rounds' && data.rounds !== undefined) cfgSh.getRange(i + 1, 2).setValue(data.rounds);
      if (vals[i][0] === 'startDate' && data.startDate !== undefined) cfgSh.getRange(i + 1, 2).setValue(data.startDate);
      if (vals[i][0] === 'menuPub') { foundPub = true; if (data.menuPub !== undefined) cfgSh.getRange(i + 1, 2).setValue(data.menuPub); }
      if (vals[i][0] === 'regDeadline') { foundDl = true; if (data.regDeadline !== undefined) cfgSh.getRange(i + 1, 2).setValue(data.regDeadline); }
    }
    if (!foundPub && data.menuPub !== undefined) cfgSh.appendRow(['menuPub', data.menuPub, 'สถานะยืนยันเมนูของรอบ (1=ยืนยันแล้ว)']);
    if (!foundDl && data.regDeadline !== undefined) cfgSh.appendRow(['regDeadline', data.regDeadline, 'เวลาปิดรับลงทะเบียนจริงของรอบ (ISO) สำหรับแจ้งเตือนอัตโนมัติ']);
    // ป้องกันลงทะเบียนค้าง: ถ้า startDate เปลี่ยน ล้างลงทะเบียนเก่าอัตโนมัติ
    if (data.startDate !== undefined && oldStart && isoD(data.startDate) !== oldStart && !data._skipAutoClear) {
      var regSh = sheet(SHEET_REG);
      var lastR = regSh.getLastRow();
      if (lastR > 1) regSh.getRange(2, 1, lastR - 1, regSh.getLastColumn()).clearContent();
      bumpRegGen();
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// เริ่มรอบใหม่: ย้ายข้อมูลรอบเดิมไปเก็บใน "ประวัติเมนู/ประวัติลงทะเบียน" (เพื่อดูย้อนหลัง/สะสม)
// แล้วล้างตารางรอบปัจจุบัน และตั้งค่ารอบใหม่
function newRound(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // อ่านค่ารอบเดิมจาก Config ก่อน เพื่อใช้เป็น roundId ของประวัติ
    var cfgVals = sheet(SHEET_CONFIG).getDataRange().getValues();
    var oldRounds = 3, oldStart = '';
    for (var i = 1; i < cfgVals.length; i++) {
      if (cfgVals[i][0] === 'rounds') oldRounds = Number(cfgVals[i][1]) || 3;
      if (cfgVals[i][0] === 'startDate') oldStart = isoD(cfgVals[i][1]);
    }
    var roundId = oldStart + '|' + oldRounds;

    // [แก้บั๊ก ส.ค. 2026] เดิม archive ด้วย appendRow ทีละแถว — พนักงานหลายร้อยคน
    // ทำให้ newRound ถือ LockService ค้างหลายสิบวินาที คำสั่ง saveMenuDay วันแรก
    // ที่แอดมินพิมพ์ทันทีหลังตั้งรอบเลยรอ lock ไม่ทัน (timeout) → เมนูวันแรกหาย
    // แก้เป็น: รวบทุกแถวเป็น array เดียวแล้วเขียนครั้งเดียวด้วย setValues() → เร็วขึ้นมาก
    var menuSh = sheet(SHEET_MENU);
    var menuVals = menuSh.getDataRange().getValues();
    if (oldStart && menuVals.length > 1) {
      var hMenu = getOrCreateSheet(SHEET_HMENU, ['roundId', 'dayIndex', 'dateISO', 'mealKey', 'itemsJson']);
      var mOut = [];
      for (var m = 1; m < menuVals.length; m++) {
        if (menuVals[m][0] === '' || menuVals[m][0] === null) continue;
        mOut.push([roundId, menuVals[m][0], menuVals[m][1], menuVals[m][2], menuVals[m][3]]);
      }
      if (mOut.length) hMenu.getRange(hMenu.getLastRow() + 1, 1, mOut.length, 5).setValues(mOut);
    }
    var regSh = sheet(SHEET_REG);
    var regVals = regSh.getDataRange().getValues();
    if (oldStart && regVals.length > 1) {
      var hReg = getOrCreateSheet(SHEET_HREG, ['roundId', 'code', 'dayIndex', 'breakfast', 'lunch', 'dinner', 'updatedAt']);
      var rOut = [];
      for (var r = 1; r < regVals.length; r++) {
        if (regVals[r][0] === '' || regVals[r][0] === null) continue;
        rOut.push([roundId, regVals[r][0], regVals[r][1], regVals[r][2], regVals[r][3], regVals[r][4], regVals[r][5]]);
      }
      if (rOut.length) hReg.getRange(hReg.getLastRow() + 1, 1, rOut.length, 7).setValues(rOut);
    }

    clearDataRows(menuSh);
    clearDataRows(regSh);
    data._skipAutoClear = true;
    saveConfig(data);
    bumpRegGen();   // รอบใหม่ = รุ่นข้อมูลใหม่ ทุกเครื่องลงทะเบียนใหม่ได้
    _cleanReminderProps_();   // ล้าง key กันเตือนซ้ำของรอบเก่า กัน Script Properties ล้น
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// เช็คอิน: นับจำนวนคนมาใช้สิทธิ์จริงต่อคาบ (ตรวจช่วงเวลาที่ฝั่งเซิร์ฟเวอร์ด้วย กันสแกนนอกเวลา)
// data: { date: 'yyyy-MM-dd', meal: 'breakfast'|'lunch'|'dinner' }
function checkin(data) {
  var meal = data.meal;
  if (!CI_WINDOWS[meal]) return { ok: false, error: 'invalid meal' };
  // ตรวจเวลาปัจจุบัน (เวลาไทย) ต้องอยู่ในช่วงของคาบนั้น
  var hm = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'HH:mm');
  var today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  var w = CI_WINDOWS[meal];
  if (hm < w[0] || hm > w[1]) return { ok: false, error: 'closed', window: w };
  if (String(data.date) !== today) return { ok: false, error: 'wrong date' };

  // ถ้าคาบนี้ของวันนี้ไม่มีเมนูอาหารในระบบ = ไม่รับเช็คอิน
  var menuVals = sheet(SHEET_MENU).getDataRange().getValues();
  var hasMenu = false;
  for (var mi = 1; mi < menuVals.length; mi++) {
    if (isoD(menuVals[mi][1]) === today && menuVals[mi][2] === meal) {
      var items = [];
      try { items = JSON.parse(menuVals[mi][3] || '[]'); } catch (e2) { items = []; }
      if (items.length) { hasMenu = true; break; }
    }
  }
  if (!hasMenu) return { ok: false, error: 'nomenu' };

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = getOrCreateSheet(SHEET_CI, ['dateISO', 'mealKey', 'count', 'updatedAt']);
    var vals = sh.getDataRange().getValues();
    var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    for (var i = 1; i < vals.length; i++) {
      if (isoD(vals[i][0]) === today && vals[i][1] === meal) {
        var cnt = (Number(vals[i][2]) || 0) + 1;
        sh.getRange(i + 1, 3, 1, 2).setValues([[cnt, now]]);
        return { ok: true, count: cnt };
      }
    }
    sh.appendRow([today, meal, 1, now]);
    return { ok: true, count: 1 };
  } finally {
    lock.releaseLock();
  }
}

function clearDataRows(sh) {
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow > 1) sh.getRange(2, 1, lastRow - 1, lastCol).clearContent();
}

// data: { dayIndex, dateISO, mealKey, items: [{name,emoji,img}] }
function saveMenuDay(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet(SHEET_MENU);
    const vals = sh.getDataRange().getValues();
    let foundRow = -1;
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][0]) === String(data.dayIndex) && vals[i][2] === data.mealKey) {
        foundRow = i + 1;
        break;
      }
    }
    const itemsJson = JSON.stringify(data.items || []);
    if (foundRow > 0) {
      sh.getRange(foundRow, 1, 1, 4).setValues([[data.dayIndex, data.dateISO, data.mealKey, itemsJson]]);
    } else {
      sh.appendRow([data.dayIndex, data.dateISO, data.mealKey, itemsJson]);
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// แก้เมนูของวันที่ยังไม่ผ่านในรอบก่อน (อยู่ในประวัติเมนูแล้ว)
// data: { roundId: "yyyy-MM-dd|N", dayIndex, dateISO, mealKey, items }
function saveHistMenu(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet(SHEET_HMENU);
    const vals = sh.getDataRange().getValues();
    const json = JSON.stringify(data.items || []);
    let hasRound = false, found = false;
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][0]) !== String(data.roundId)) continue;
      hasRound = true;
      if (String(vals[i][1]) === String(data.dayIndex) && vals[i][3] === data.mealKey) {
        sh.getRange(i + 1, 5).setValue(json);
        found = true;
      }
    }
    if (!hasRound) return { ok: false, error: 'round not found' };
    if (!found) sh.appendRow([data.roundId, data.dayIndex, data.dateISO, data.mealKey, json]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// data: { code, dayIndex, breakfast, lunch, dinner }  (ค่าที่ไม่ส่งมาจะไม่ถูกแก้)
function saveRegistrationDay(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet(SHEET_REG);
    const vals = sh.getDataRange().getValues();
    let foundRow = -1;
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][0]) === String(data.code) && String(vals[i][1]) === String(data.dayIndex)) {
        foundRow = i + 1;
        break;
      }
    }
    const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Vientiane', 'yyyy-MM-dd HH:mm:ss');
    const b = data.breakfast !== undefined ? data.breakfast : (foundRow > 0 ? vals[foundRow - 1][2] : '');
    const l = data.lunch !== undefined ? data.lunch : (foundRow > 0 ? vals[foundRow - 1][3] : '');
    const d = data.dinner !== undefined ? data.dinner : (foundRow > 0 ? vals[foundRow - 1][4] : '');
    if (foundRow > 0) {
      sh.getRange(foundRow, 1, 1, 6).setValues([[data.code, data.dayIndex, b, l, d, now]]);
    } else {
      sh.appendRow([data.code, data.dayIndex, b, l, d, now]);
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// บันทึกทั้งรอบครั้งเดียว (atomic): ลบแถวเดิมของรหัสนี้ทิ้ง แล้วเขียนใหม่ทุกวันในล็อกเดียว
// -> ข้อมูลของ 1 คน จะครบทุกวันเสมอ หรือไม่มีเลย (ไม่มีทางลงไม่ครบ)
// data: { code, days: { "0": {breakfast,lunch,dinner}, "1": {...}, ... } }
function saveRegistration(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet(SHEET_REG);
    const vals = sh.getDataRange().getValues();
    // ลบแถวเดิมของรหัสนี้ (ไล่จากล่างขึ้นบน กัน index เลื่อน)
    for (var i = vals.length - 1; i >= 1; i--) {
      if (String(vals[i][0]) === String(data.code)) sh.deleteRow(i + 1);
    }
    var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Vientiane', 'yyyy-MM-dd HH:mm:ss');
    var days = data.days || {};
    var pick = function (v) { return v === undefined || v === null ? '' : v; };
    Object.keys(days).forEach(function (di) {
      var r = days[di] || {};
      sh.appendRow([data.code, Number(di), pick(r.breakfast), pick(r.lunch), pick(r.dinner), now]);
    });
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// ---------- WEB PUSH (OneSignal) ----------
// ส่งแจ้งเตือนเด้งหน้าจอ (เหมือน LINE) ให้ทุกคนที่กด "เปิดการแจ้งเตือน" ไว้
// สำคัญ: REST API Key เป็นความลับ — เก็บใน Script Properties เท่านั้น ห้ามใส่ในไฟล์นี้ (ไฟล์นี้อยู่บน GitHub)
//   ตั้งค่า: Apps Script > Project Settings > Script Properties > เพิ่ม key ชื่อ ONESIGNAL_REST_KEY
var ONESIGNAL_APP_ID = 'e50edb91-4c00-44e6-ae2a-e0d3505d3720';
var APP_HOME_URL = 'https://boboapp2020-design.github.io/ML-CanteenRegister/';
function osKey_() { return PropertiesService.getScriptProperties().getProperty('ONESIGNAL_REST_KEY') || ''; }
// ส่งไปหาทุกคนที่สมัครไว้ — OneSignal แต่ละบัญชีตั้งชื่อ segment "ทุกคน" ไม่เหมือนกัน
// (รุ่นใหม่ = "Total Subscriptions", รุ่นเก่า = "Subscribed Users") จึงไล่ลองทีละชื่อจนเจออันที่มีคนรับจริง
var OS_SEGMENTS = ['Total Subscriptions', 'Subscribed Users', 'Active Subscriptions'];
// ---------- แจ้งเตือนแบบส่งเอง (ใช้ได้ทุกลิงก์ของแอป) ----------
// ตัวส่งอยู่บน Cloudflare: ฝากข้อความไว้ในแคชที่นี่ แล้วส่งแค่เลขไปบอก ตัวส่งจะกลับมาอ่านข้อความเองที่ ?action=pushOut
// aud = 'unreg' คือส่งเฉพาะเครื่องที่ยังมีคนไม่ได้ลงทะเบียนรอบนี้
var CF_PUSH = 'https://ml-canteen-push.mitrlao.workers.dev';
function cfRegCodes_() {
  var sh = sheet(SHEET_REG), n = sh.getLastRow(), m = {};
  if (n > 1) sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r) { if (r[0] !== '') m[String(r[0])] = 1; });
  return Object.keys(m);
}
function cfPush_(heading, content, aud) {
  try {
    var id = Utilities.getUuid(), post = { method: 'post', contentType: 'text/plain', payload: JSON.stringify({ id: id }), muteHttpExceptions: true };
    CacheService.getScriptCache().put('po_' + id, JSON.stringify({ ok: true, h: heading || 'โรงครัวมิตรลาว', c: content || '', skip: aud === 'unreg' ? cfRegCodes_() : [] }), 600);
    var r = JSON.parse(UrlFetchApp.fetch(CF_PUSH + '/poke', post).getContentText());
    if (!r.ok) return { ok: false, n: 0 };
    var reqs = [];
    for (var i = 0; i < Math.min(30, Math.ceil(r.n / r.size)); i++) reqs.push({ url: CF_PUSH + '/run', method: 'post', contentType: 'text/plain', payload: post.payload, muteHttpExceptions: true });
    var sent = 0;
    if (reqs.length) UrlFetchApp.fetchAll(reqs).forEach(function (x) { try { sent += Number(JSON.parse(x.getContentText()).ok_n) || 0; } catch (e) {} });
    return { ok: sent > 0, n: sent, of: r.n };
  } catch (e) { return { ok: false, n: 0, error: String(e) }; }
}
// ส่งทั้งสองทาง: เครื่องที่ย้ายมาแบบใหม่แล้ว แอปยกเลิก OneSignal ให้เอง จึงไม่เด้งซ้ำ
function osPush_(heading, content, url, aud) {
  var own = cfPush_(heading, content, aud), r = osPushOld_(heading, content, url) || { ok: false };
  r.old = r.ok; r.own = own.n; r.ownOf = own.of || 0;
  if (own.ok) r.ok = true;
  return r;
}
function osPushOld_(heading, content, url) {
  var key = osKey_();
  if (!key) return { ok: false, error: 'ยังไม่ได้ตั้งค่า ONESIGNAL_REST_KEY ใน Script Properties' };
  if (!heading) heading = 'โรงครัวมิตรลาว';
  if (!content) content = '';
  var last = null;
  for (var i = 0; i < OS_SEGMENTS.length; i++) {
    var payload = {
      app_id: ONESIGNAL_APP_ID,
      headings: { en: heading },
      contents: { en: content },
      included_segments: [OS_SEGMENTS[i]],
      url: url || APP_HOME_URL
    };
    try {
      var res = UrlFetchApp.fetch('https://onesignal.com/api/v1/notifications', {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: 'Basic ' + key },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });
      var code = res.getResponseCode();
      var body = res.getContentText();
      var j = {};
      try { j = JSON.parse(body); } catch (e2) {}
      // OneSignal รุ่นใหม่ตอบ {"id":"...","external_id":null} โดยไม่มี recipients — ถ้าได้ id จริง = รับส่งแล้ว
      var hasId = j.id && String(j.id).length > 0;
      var hasErr = j.errors && ((j.errors.length) || Object.keys(j.errors).length);
      last = { ok: code === 200 && hasId && !hasErr, code: code, recipients: (j.recipients === undefined ? null : Number(j.recipients)), segment: OS_SEGMENTS[i], body: body };
      if (last.ok) return last;   // สำเร็จแล้ว หยุด (กันส่งซ้ำหลาย segment)
    } catch (err) {
      last = { ok: false, error: String(err), segment: OS_SEGMENTS[i] };
    }
  }
  return last;   // ไม่มี segment ไหนส่งถึงเลย — คืนผลล่าสุดไว้ดู error
}

// ทดสอบส่งเอง: รันฟังก์ชันนี้จาก Apps Script Editor เพื่อยิง push ทดสอบไปหาทุกคนที่สมัครไว้
// ผลจะถูก log ไว้ดูใน Execution log (บอกว่าใช้ segment ไหน ส่งถึงกี่คน)
function testPush() {
  var r = osPush_('🔔 ทดสอบแจ้งเตือน', 'ระบบแจ้งเตือนโรงครัวมิตรลาวพร้อมใช้งานแล้ว', APP_HOME_URL);
  Logger.log(JSON.stringify(r));
  return r;
}

// ---------- แจ้งเตือน "รีบลงทะเบียน" อัตโนมัติ จนถึงปิดรับ ----------
// ส่งซ้ำทุกวัน 2 เวลา (เช้า 07:00 และบ่าย 16:45) + เตือนด่วนก่อนปิด 1 ชม. แล้วหยุดเมื่อปิดรับ
// เวลาปิดรับ: ใช้ค่า regDeadline (ISO) จาก Config ถ้ามี (รองรับกรณีขยายเวลาพิเศษ)
//   ถ้าไม่มี ใช้กติกามาตรฐาน = 17:00 ของวันก่อนวันเริ่มรอบ
// ทำงานด้วย time trigger ทุก 5 นาที · เช้า/บ่ายวันละครั้ง · ชั่วโมงสุดท้ายเตือนทุก 10 นาที
var REMIND_MORNING = '07:00';     // "ก่อน 8 โมง"
var REMIND_AFTERNOON = '16:45';
function _cfgMap_() {
  var vals = sheet(SHEET_CONFIG).getDataRange().getValues();
  var m = {};
  for (var i = 1; i < vals.length; i++) m[vals[i][0]] = vals[i][1];
  return m;
}
function _effectiveDeadline_(cfg) {
  if (cfg.regDeadline) { var d = new Date(cfg.regDeadline); if (!isNaN(d.getTime())) return d; }
  var startDate = isoD(cfg.startDate); if (!startDate) return null;
  return new Date(new Date(startDate + 'T00:00:00+07:00').getTime() - 7 * 3600 * 1000);
}
function remindDeadline() {
  var cfg = _cfgMap_();
  var startDate = isoD(cfg.startDate);
  var rounds = Number(cfg.rounds) || 0;
  var menuPub = Number(cfg.menuPub) || 0;
  remindMeals_(menuPub ? startDate : '');                              // A) เตือนก่อนเวลาทานอาหาร (วันที่มีเมนู) — หาเมนูตามวันที่จริง รวมรอบที่ย้ายเข้าประวัติแล้ว
  if (!startDate || !menuPub) return;                    // ไม่มีรอบ/ยังไม่เผยแพร่เมนู = ไม่เตือนให้ลงทะเบียน
  var deadline = _effectiveDeadline_(cfg); if (!deadline) return;  // B) เตือนรีบลงทะเบียน (จนถึงปิดรับ)
  var hoursUntil = (deadline.getTime() - Date.now()) / 3600000;
  if (hoursUntil <= 0) return;                           // ปิดรับแล้ว หยุดเตือน
  var roundId = startDate + '|' + rounds;
  var props = PropertiesService.getScriptProperties();
  var today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  var hm = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'HH:mm');
  var dlText = Utilities.formatDate(deadline, 'Asia/Bangkok', 'dd/MM HH:mm');
  function fire(slotKey, heading, content) {
    var k = 'rem_' + roundId + '_' + slotKey;
    if (props.getProperty(k) === '1') return;
    var r = osPush_(heading, content, APP_HOME_URL, 'unreg');
    if (r && r.ok) props.setProperty(k, '1');
  }
  // 1) ชั่วโมงสุดท้ายก่อนปิด — เตือนถี่ "ทุก 10 นาที" จนถึงเวลาปิด (นับถอยหลังเหลือกี่นาที)
  //    dedup ตาม "ช่วง 10 นาที" ของนาฬิกา เพื่อให้ส่งช่วงละครั้ง (trigger เดินทุก 5 นาที)
  if (hoursUntil <= 1) {
    var mm = Number(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'mm'));
    var bucket = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd_HH') + '_' + Math.floor(mm / 10);
    var minsLeft = Math.max(1, Math.round(hoursUntil * 60));
    fire('f_' + bucket, '⏰ ใกล้ปิดรับลงทะเบียน!', 'เหลืออีกประมาณ ' + minsLeft + ' นาที (ปิด ' + dlText + ' น.) รีบลงทะเบียนด่วน!');
    return;
  }
  // 2) รอบเช้า 07:00 (หน้าต่าง 07:00–07:59) วันละครั้ง
  if (hm >= REMIND_MORNING && hm < '08:00') { fire('m_' + today, '🍽️ อย่าลืมลงทะเบียนอาหาร', 'ยังเปิดรับลงทะเบียนอยู่ (ปิด ' + dlText + ' น.) รีบลงทะเบียนก่อนหมดเวลา'); return; }
  // 3) รอบบ่าย 16:45 (หน้าต่าง 16:45–16:59) วันละครั้ง
  if (hm >= REMIND_AFTERNOON && hm < '17:00') { fire('a_' + today, '🍽️ อย่าลืมลงทะเบียนอาหาร', 'ยังเปิดรับลงทะเบียนอยู่ (ปิด ' + dlText + ' น.) รีบลงทะเบียนก่อนหมดเวลา'); return; }
}
// ---------- แจ้งเตือน "ก่อนเวลาทานอาหาร" (ทุกวันที่มีเมนู ในช่วงรอบ) ----------
// เตือนแยกตามมื้อ · เฉพาะมื้อที่มีเมนูของวันนั้น · เตือน "ทุก 15 นาที" ตั้งแต่เวลาเริ่ม (s)
// จนถึงเวลาปิดของมื้อนั้น (e = หมดเวลาสแกน/รับอาหาร) — เช้า 08:00, เที่ยง 13:10, เย็น 18:30
var MEAL_REMIND = [
  { key: 'breakfast', s: '07:30', e: '08:00', label: 'อาหารเช้า' },
  { key: 'lunch',     s: '11:30', e: '13:10', label: 'อาหารกลางวัน' },
  { key: 'dinner',    s: '16:30', e: '18:30', label: 'อาหารเย็น' }
];
// วันที่ของวันที่ n ในรอบที่เริ่ม startISO (0 = วันแรก) — คำนวณเหมือนที่แอปแสดงผล (startDate + ลำดับวัน)
// ไม่พึ่งคอลัมน์ dateISO ในชีต เพราะแอปไม่ได้ส่งมาให้ครบเสมอ
function _isoPlusDays_(startISO, n) {
  var ms = new Date(startISO + 'T00:00:00+07:00').getTime();
  if (isNaN(ms)) return '';
  return Utilities.formatDate(new Date(ms + Number(n) * 86400000), 'Asia/Bangkok', 'yyyy-MM-dd');
}
// หาเมนูของ "วันนี้" + มื้อที่ต้องการ — ดูจากตารางเมนูรอบปัจจุบัน (ถ้าเผยแพร่แล้ว) ก่อน แล้วค่อยดูประวัติเมนู
// (กรณีแอดมินตั้งรอบถัดไปล่วงหน้า รอบที่กำลังทานอยู่จะถูกย้ายเข้าประวัติแล้ว ต้องยังเตือนได้)
function _menuItemsByDate_(menuVals, hmenuVals, today, mealKey, curStart) {
  var i;
  if (curStart) {
    for (i = 1; i < menuVals.length; i++) {   // เมนูรอบปัจจุบัน: dayIndex,dateISO,mealKey,itemsJson
      if (menuVals[i][0] === '' || menuVals[i][0] === null) continue;   // แถวว่าง ห้ามนับเป็นวันที่ 0
      if (menuVals[i][2] === mealKey && _isoPlusDays_(curStart, menuVals[i][0]) === today) {
        try { return JSON.parse(menuVals[i][3] || '[]'); } catch (e) { return []; }
      }
    }
  }
  for (i = 1; i < hmenuVals.length; i++) {     // ประวัติเมนู: roundId(startDate|rounds),dayIndex,dateISO,mealKey,itemsJson
    if (hmenuVals[i][3] !== mealKey || hmenuVals[i][1] === '' || hmenuVals[i][1] === null) continue;
    var rs =String(hmenuVals[i][0]).split('|')[0];
    if (_isoPlusDays_(rs, hmenuVals[i][1]) === today) {
      try { return JSON.parse(hmenuVals[i][4] || '[]'); } catch (e) { return []; }
    }
  }
  return [];
}
// curStart = วันเริ่มรอบปัจจุบัน (ส่งมาเฉพาะเมื่อเผยแพร่เมนูแล้ว; ถ้ายังร่างอยู่ส่งว่าง จะไม่เอามาเตือน)
function remindMeals_(curStart) {
  var today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  var hm = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'HH:mm');
  var inWindow = false;                                  // ยังไม่ถึงช่วงมื้อไหน = ไม่ต้องอ่านชีตเลย (trigger เดินทุก 5 นาที)
  for (var w = 0; w < MEAL_REMIND.length; w++) if (hm >= MEAL_REMIND[w].s && hm <= MEAL_REMIND[w].e) inWindow = true;
  if (!inWindow) return;
  var menuVals = curStart ? sheet(SHEET_MENU).getDataRange().getValues() : [];
  var hsh = SS.getSheetByName(SHEET_HMENU);
  var hmenuVals = hsh ? hsh.getDataRange().getValues() : [];
  var props = PropertiesService.getScriptProperties();
  for (var i = 0; i < MEAL_REMIND.length; i++) {
    var m = MEAL_REMIND[i];
    if (!(hm >= m.s && hm <= m.e)) continue;             // อยู่ในช่วง [เริ่ม, หมดเวลากิน] ของมื้อนี้
    // dedup ตามช่วง 15 นาที (เช่น 11:30, 11:45, 12:00 ...) — trigger เดินทุก 5 นาที ส่งช่วงละครั้ง
    var mm = Number(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'mm'));
    var bkt = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'HH') + '_' + Math.floor(mm / 15);
    var k = 'meal_' + today + '_' + m.key + '_' + bkt;
    if (props.getProperty(k) === '1') continue;          // ช่วง 15 นาทีนี้ของมื้อนี้เตือนไปแล้ว
    var items = _menuItemsByDate_(menuVals, hmenuVals, today, m.key, curStart);
    if (!items.length) continue;                         // ไม่มีเมนูมื้อนี้ = ไม่เตือน
    var names = items.map(function (x) { return x.name; }).join(' / ');
    var r = osPush_('🍽️ ถึงเวลา' + m.label + 'แล้ว', 'เมนูวันนี้: ' + names + ' · เชิญรับประทานที่โรงอาหารได้เลย', APP_HOME_URL);
    if (r && r.ok) props.setProperty(k, '1');
  }
}
// รันฟังก์ชันนี้ "ครั้งเดียว" เพื่อติดตั้ง/อัปเดตตัวจับเวลา (หลังจากนั้นทำงานเองทุก 5 นาที)
function setupReminderTrigger() {
  var t = ScriptApp.getProjectTriggers();
  for (var i = 0; i < t.length; i++) if (t[i].getHandlerFunction() === 'remindDeadline') ScriptApp.deleteTrigger(t[i]);
  ScriptApp.newTrigger('remindDeadline').timeBased().everyMinutes(5).create();
  return 'ติดตั้งตัวจับเวลาแล้ว — เช็คทุก 5 นาที (เตือน 07:00, 16:45 และชั่วโมงสุดท้ายทุก 10 นาที)';
}
// ล้างเฉพาะ key "กันเตือนซ้ำ" (rem_/meal_/dl_sent_) — ไม่แตะ sgen, regGen, ONESIGNAL_REST_KEY
// เรียกตอนขึ้นรอบใหม่ เพื่อไม่ให้ Script Properties สะสมจนเต็ม (500KB)
function _cleanReminderProps_() {
  try {
    var props = PropertiesService.getScriptProperties();
    var all = props.getProperties();
    Object.keys(all).forEach(function (k) {
      if (k.indexOf('rem_') === 0 || k.indexOf('meal_') === 0 || k.indexOf('dl_sent_') === 0) {
        try { props.deleteProperty(k); } catch (e) {}
      }
    });
  } catch (e) {}
}
// รันเองได้จาก Editor เพื่อล้าง key เตือนเก่าทันที (เผื่อสะสมไว้เยอะก่อนมีฟังก์ชันนี้)
function cleanReminderPropsNow() { _cleanReminderProps_(); return 'ล้าง key กันเตือนซ้ำเก่าแล้ว'; }

// ---------- เกมพนักงาน (คะแนนแยกเดือน ขึ้นเดือนใหม่เริ่มนับใหม่เองโดยไม่ต้องลบแถวเก่า) ----------
// data: { game, code, name, unit, month, best:[คะแนนดีที่สุดต่อด่าน], star:[ดาวต่อด่าน], open }
// ส่งค่าทั้งชุดทุกครั้งแล้วเซิร์ฟเวอร์เก็บค่าที่สูงกว่า จึงส่งซ้ำได้โดยคะแนนไม่เพี้ยน
var SHEET_GAME = 'คะแนนเกม';
var GAME_IDS = ['kitchen', 'puzzle', 'somtam'];
var GAME_LEVELS = 500;
var GAME_MAX = 30000;   // คะแนนสูงสุดต่อด่านที่ยอมรับ
var GAME_UNIT_TOP = 5;  // คะแนนหน่วยงาน = รวมคนเก่งสุด 5 คน
function gameTxt_(v, n) { return String(v || '').replace(/^[=+\-@\s]+/, '').slice(0, n); }
function gameArr_(v, max) {
  var a = v;
  if (typeof v === 'string') { try { a = JSON.parse(v); } catch (e) { a = []; } }
  var out = [];
  for (var i = 0; i < GAME_LEVELS; i++) out.push(Math.max(0, Math.min(max, Math.floor(Number(a && a[i]) || 0))));
  return out;
}
function gameSum_(a) { return a.reduce(function (x, y) { return x + y; }, 0); }
function gameMonth_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Bangkok', 'yyyy-MM') : String(v || ''); }
function gameSheet_() {
  var sh = SS.getSheetByName(SHEET_GAME);
  if (!sh) {
    sh = SS.insertSheet(SHEET_GAME);
    sh.getRange('A:H').setNumberFormat('@');   // กันชีตแปลง "2026-12" เป็นวันที่
    sh.appendRow(['เดือน', 'เกม', 'รหัส', 'ชื่อ', 'หน่วยงาน', 'คะแนนต่อด่าน', 'ดาวต่อด่าน', 'ด่านที่เปิด', 'คะแนนรวม', 'อัปเดต']);
  }
  return sh;
}
function gameRows_(sh, game) {
  var v = sh.getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (game && String(v[i][1]) !== game) continue;   // game ว่าง = ทุกเกม
    out.push({ row: i + 1, month: gameMonth_(v[i][0]), code: String(v[i][2]), name: String(v[i][3]), unit: String(v[i][4]),
      best: gameArr_(v[i][5], GAME_MAX), star: gameArr_(v[i][6], 3), open: Number(v[i][7]) || 0, total: Number(v[i][8]) || 0, ts: Number(v[i][9]) || 0 });
  }
  return out;
}
// กติกา: ต้องลงทะเบียนอาหารรอบปัจจุบันก่อนถึงเล่นเกมได้ (ยังไม่ประกาศเมนู = ยังลงทะเบียนไม่ได้ จึงไม่กัน)
var GAME_REG_FROM = '2027-01-01';   // กติกานี้เริ่มใช้ตั้งแต่วันนี้ (เวลาไทย) · แก้คู่กับ GAME_REG_FROM ใน index.html
function gameAllowed_(code) {
  if (Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd') < GAME_REG_FROM) return true;
  if (String(_cfgMap_().menuPub) === '0') return true;
  var sh = sheet(SHEET_REG), n = sh.getLastRow();
  if (n < 2) return false;
  return sh.getRange(2, 1, n - 1, 1).getValues().some(function (r) { return String(r[0]) === code; });
}
// ---------- สวนของฉัน ----------
// เก็บสวน 1 คน = 1 แถว · ไม่ส่ง st = ขอโหลด, ส่ง st = ขอบันทึก
// เครื่องเดิมบันทึกทับได้เสมอ เครื่องอื่นต้องถือรุ่นล่าสุด (rev) ก่อน ไม่งั้นได้สวนล่าสุดกลับไปแทน
var SHEET_GARDEN = 'สวน';
var GARDEN_MAX = 45000;   // หนึ่งช่องของชีตเก็บได้ 50,000 ตัวอักษร
function gardenSheet_() {
  var sh = SS.getSheetByName(SHEET_GARDEN);
  if (!sh) {
    sh = SS.insertSheet(SHEET_GARDEN);
    sh.getRange('A:I').setNumberFormat('@');
    sh.appendRow(['รหัส', 'ชื่อ', 'หน่วยงาน', 'รุ่น', 'เครื่อง', 'ลำดับ', 'แปลง', 'อัปเดต', 'ข้อมูลสวน']);
  }
  return sh;
}
function gardenRow_(sh, code) {
  var n = sh.getLastRow();
  if (n < 2) return null;
  var c = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < c.length; i++) if (String(c[i][0]) === code) {
    var v = sh.getRange(i + 2, 1, 1, 9).getValues()[0];
    return { row: i + 2, rev: Number(v[3]) || 0, dev: String(v[4]), seq: Number(v[5]) || 0, st: String(v[8]) };
  }
  return null;
}
// รอบนี้ลงทะเบียนอาหารแล้วหรือยัง ("ทาน" หรือ "ไม่ทาน" นับเหมือนกัน)
function gardenReg_(code) {
  var sh = sheet(SHEET_REG), n = sh.getLastRow();
  var done = n > 1 && sh.getRange(2, 1, n - 1, 1).getValues().some(function (r) { return String(r[0]) === code; });
  return { round: isoD(_cfgMap_().startDate), done: done };
}
function gardenSync(data) {
  var code = String(data.code || ''), dev = gameTxt_(data.dev, 24), rev = Number(data.rev) || 0;
  if (!/^\d{1,8}$/.test(code) || !dev) return { ok: false, error: 'bad code' };
  if (data.st === undefined) {
    if (!gameAllowed_(code)) return { ok: false, error: 'noreg' };
    var g = gardenRow_(gardenSheet_(), code), out = { ok: true, now: Date.now(), rev: g ? g.rev : 0, reg: gardenReg_(code) };
    if (g && (g.dev !== dev || data.none)) out.st = g.st;
    return out;
  }
  var st = String(data.st), o = null;
  try { o = JSON.parse(st); } catch (e) {}
  if (!o || !o.own || !o.P || st.length > GARDEN_MAX) return { ok: false, error: 'bad data' };
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = gardenSheet_(), cur = gardenRow_(sh, code), seq = Number(data.seq) || 0;
    if (cur && cur.dev !== dev && cur.rev !== rev) return { ok: true, now: Date.now(), rev: cur.rev, st: cur.st };
    if (cur && cur.dev === dev && seq < cur.seq) return { ok: true, now: Date.now(), rev: cur.rev };   // ของเก่ามาถึงช้า
    var nr = cur ? cur.rev + 1 : 1, row = cur ? cur.row : sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 9).setValues([[code, gameTxt_(data.name, 60), gameTxt_(data.unit, 80), String(nr), dev, String(seq),
      String(gameSum_(o.own.map(function (x) { return x ? 1 : 0; }))), Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'), st]]);
    SpreadsheetApp.flush();
    return { ok: true, now: Date.now(), rev: nr };
  } finally { lock.releaseLock(); }
}
// ---------- เพื่อนในเกมสวน ----------
// 1 แถว = 1 รายการ: f คำขอ/ความเป็นเพื่อน · o ข้อเสนอแลกผัก · p ของที่รอส่งเข้าสวนผู้รับ (ผัก หรือ รดน้ำ)
// ผักถูกหักจากสวนผู้ส่งในเครื่องก่อน แล้วค่อยแจ้งที่นี่พร้อมเลขอ้างอิง (id) ส่งซ้ำกี่ครั้งก็นับครั้งเดียว
var SHEET_PAL = 'เพื่อน';
var PAL_MAX = 30, PAL_DAY = 10, PAL_QTY = 20, PAL_KEEP = 3 * 86400000;   // เพื่อนสูงสุด · ส่ง/ขอแลกต่อวัน · ต่อครั้ง · ข้อเสนอหมดอายุ 3 วัน
function palSheet_() {
  var sh = SS.getSheetByName(SHEET_PAL);
  if (!sh) {
    sh = SS.insertSheet(SHEET_PAL);
    sh.getRange('A:G').setNumberFormat('@');
    sh.appendRow(['เลขอ้างอิง', 'ชนิด', 'จาก', 'ถึง', 'สถานะ', 'ข้อมูล', 'เวลา']);
  }
  return sh;
}
function palRows_(sh) {
  return sh.getDataRange().getValues().slice(1).map(function (v, i) {
    var d = {}; try { d = JSON.parse(v[5]) || {}; } catch (e) {}
    return { row: i + 2, id: String(v[0]), kd: String(v[1]), a: String(v[2]), b: String(v[3]), st: String(v[4]), d: d, ts: Number(v[6]) || 0 };
  });
}
function palPut_(sh, r) {
  var v = [r.id, r.kd, r.a, r.b, r.st, JSON.stringify(r.d), String(r.ts)];
  if (r.row) sh.getRange(r.row, 1, 1, 7).setValues([v]); else { sh.appendRow(v); r.row = sh.getLastRow(); }
}
function palPair_(rows, x, y) {
  return rows.filter(function (r) { return r.kd === 'f' && r.st !== 'del' && (r.a === x && r.b === y || r.a === y && r.b === x); })[0] || null;
}
function palInfo_(i) {
  i = i || {};
  return { k: /^[a-z]{2}$/.test(String(i.k)) ? String(i.k) : 'tb', n: gameTxt_(i.n, 14), lv: Math.max(1, Math.min(999, Math.floor(Number(i.lv)) || 1)) };
}
function palCrop_(k, n) { return /^[a-z]{2,10}$/.test(String(k)) && Number(n) === Math.floor(Number(n)) && Number(n) >= 1 && Number(n) <= PAL_QTY; }
function palDay_(ts) { return Utilities.formatDate(new Date(ts), 'Asia/Bangkok', 'yyyy-MM-dd'); }
function palSync(data) {
  var code = String(data.code || ''), to = String(data.to || ''), op = String(data.op || 'list'), id = gameTxt_(data.id, 40), now = Date.now();
  if (!/^\d{1,8}$/.test(code)) return { ok: false, error: 'bad code' };
  if (!gameAllowed_(code)) return { ok: false, error: 'noreg' };
  var sh = palSheet_();
  if (op === 'visit') {
    var f0 = palPair_(palRows_(sh), code, to);
    if (!f0 || f0.st !== 'ok') return { ok: false, error: 'nofriend' };
    var g = gardenRow_(gardenSheet_(), to), o = null, out = {};
    try { o = JSON.parse(g.st); } catch (e) {}
    if (!o) return { ok: false, error: 'nogarden' };
    ['own', 'P', 'me', 'xp', 'dec', 'dn', 'dp', 'pets', 'pl', 'rest', 'wr', 'tl', 'cl'].forEach(function (k) { if (o[k] !== undefined) out[k] = o[k]; });
    return { ok: true, now: now, st: out };
  }
  var info = palInfo_(data.me), ack = (Array.isArray(data.ack) ? data.ack : []).slice(0, 80).map(String), err = '';
  var mine = function (r) { return r.a === code || r.b === code; };
  var stale = function (r) { return r.kd === 'o' && r.st === 'open' && mine(r) && now - r.ts > PAL_KEEP; };
  var moved = function (r) { return r.kd === 'f' && r.st !== 'del' && mine(r) && JSON.stringify((r.a === code ? r.d.a : r.d.b) || {}) !== JSON.stringify(info); };
  var rows = palRows_(sh);
  if (op !== 'list' || ack.length || rows.some(stale) || rows.some(moved)) {
    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      rows = palRows_(sh);
      var add = function (r) { palPut_(sh, r); rows.push(r); return r; };
      var give = function (pid, from, who, d) { add({ id: pid, kd: 'p', a: from, b: who, st: 'wait', d: d, ts: now }); };
      var back = function (r) { r.st = 'done'; palPut_(sh, r); give(r.id + 'r', r.b, r.a, { t: 'back', k: r.d.k, n: r.d.n }); };
      rows.forEach(function (r) { if (r.kd === 'p' && r.b === code && r.st === 'wait' && ack.indexOf(r.id) >= 0) { r.st = 'done'; palPut_(sh, r); } });
      rows.filter(stale).forEach(back);
      rows.filter(moved).forEach(function (r) { r.d[r.a === code ? 'a' : 'b'] = info; palPut_(sh, r); });
      var f = palPair_(rows, code, to), has = rows.filter(function (r) { return r.id === id; })[0];
      var used = rows.filter(function (r) { return r.a === code && (r.kd === 'o' || r.kd === 'p' && r.d.t === 'gift') && palDay_(r.ts) === palDay_(now); }).length;
      var count = function (c) { return rows.filter(function (r) { return r.kd === 'f' && r.st !== 'del' && (r.a === c || r.b === c); }).length; };
      if (op === 'add') {
        if (to === code) err = 'self';
        else if (f && f.st === 'ok') err = 'already';
        else if (f && f.a === code) err = 'sent';
        else if (f) { f.st = 'ok'; f.ts = now; palPut_(sh, f); }   // เขาขอเรามาก่อนแล้ว = เป็นเพื่อนกันเลย
        else if (count(code) >= PAL_MAX) err = 'full';
        else if (!/^\d{1,8}$/.test(to) || !gardenRow_(gardenSheet_(), to)) err = 'nogarden';
        else if (count(to) >= PAL_MAX) err = 'hisfull';
        else add({ id: 'f' + now + '-' + code + '-' + to, kd: 'f', a: code, b: to, st: 'wait', d: { a: info }, ts: now });
      } else if (op === 'ok') {
        if (!f || f.st === 'wait' && f.b !== code) err = 'gone';
        else if (f.st === 'wait') { f.st = 'ok'; f.ts = now; f.d.b = info; palPut_(sh, f); }
      } else if (op === 'del') {
        if (f) {
          f.st = 'del'; palPut_(sh, f);
          rows.filter(function (r) { return r.kd === 'o' && r.st === 'open' && (r.a === code && r.b === to || r.a === to && r.b === code); }).forEach(back);
        }
      } else if (op === 'send' || op === 'offer') {
        if (!has) {
          if (id.indexOf(code + '-') !== 0 || !palCrop_(data.k, data.n) || op === 'offer' && (!palCrop_(data.k2, data.n2) || data.k === data.k2)) err = 'bad data';
          else if (!f || f.st !== 'ok') err = 'nofriend';
          else if (used >= PAL_DAY) err = 'limit';
          else if (op === 'send') give(id, code, to, { t: 'gift', k: data.k, n: Number(data.n) });
          else add({ id: id, kd: 'o', a: code, b: to, st: 'open', d: { k: data.k, n: Number(data.n), k2: data.k2, n2: Number(data.n2) }, ts: now });
        }
      } else if (op === 'take') {   // data.x = เลขของการกดแลกครั้งนี้
        if (!has || has.kd !== 'o' || has.b !== code) err = 'gone';
        else if (has.st === 'open') {
          has.st = 'done'; has.d.x = gameTxt_(data.x, 40); palPut_(sh, has);
          give(id + 'a', has.a, has.b, { t: 'swap', k: has.d.k, n: has.d.n });
          give(id + 'b', has.b, has.a, { t: 'swap', k: has.d.k2, n: has.d.n2 });
        } else if (!has.d.x || has.d.x !== gameTxt_(data.x, 40)) err = 'gone';
      } else if (op === 'no') {
        if (has && has.kd === 'o' && has.st === 'open' && mine(has)) back(has);
      } else if (op === 'water') {
        if (!f || f.st !== 'ok') err = 'nofriend';
        else if (rows.some(function (r) { return r.kd === 'p' && r.a === code && r.b === to && r.d.t === 'water' && palDay_(r.ts) === palDay_(now); })) err = 'watered';
        else give('w' + now + '-' + code + '-' + to, code, to, { t: 'water' });
      } else if (op !== 'list') err = 'bad op';
      // ล้างของเก่าที่จบแล้วเกิน 7 วัน ครั้งละไม่เกิน 20 แถว
      var old = rows.filter(function (r) { return (r.st === 'done' || r.st === 'del') && now - r.ts > 7 * 86400000; }).slice(0, 20);
      old.sort(function (x, y) { return y.row - x.row; }).forEach(function (r) { sh.deleteRow(r.row); rows.splice(rows.indexOf(r), 1); });
      SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }
  }
  var v = palView_(rows, code, now);
  if (err) { v.ok = false; v.error = err; }
  return v;
}
function palView_(rows, code, now) {
  var gs = gardenSheet_(), n = gs.getLastRow(), nm = {}, td = palDay_(now);
  if (n > 1) gs.getRange(2, 1, n - 1, 3).getValues().forEach(function (r) { nm[String(r[0])] = [String(r[1]), String(r[2])]; });
  var name = function (c) { return (nm[c] || ['เพื่อน'])[0]; }, out = { ok: true, now: now, fr: [], of: [], box: [], left: PAL_DAY };
  rows.forEach(function (r) {
    if (r.a === code && (r.kd === 'o' || r.kd === 'p' && r.d.t === 'gift') && palDay_(r.ts) === td) out.left--;
    if (r.a !== code && r.b !== code) return;
    var me = r.a === code, c = me ? r.b : r.a;
    if (r.kd === 'f' && r.st !== 'del') out.fr.push({ c: c, n: name(c), u: (nm[c] || ['', ''])[1], st: r.st === 'ok' ? 'ok' : me ? 'out' : 'in', i: (me ? r.d.b : r.d.a) || null,
      w: rows.some(function (q) { return q.kd === 'p' && q.a === code && q.b === c && q.d.t === 'water' && palDay_(q.ts) === td; }) ? 1 : 0 });
    if (r.kd === 'o' && r.st === 'open') out.of.push({ id: r.id, me: me ? 1 : 0, c: c, n: name(c), k: r.d.k, q: r.d.n, k2: r.d.k2, q2: r.d.n2, ts: r.ts });
    if (r.kd === 'p' && r.st === 'wait' && r.b === code) out.box.push({ id: r.id, n: name(r.a), t: r.d.t, k: r.d.k, q: r.d.n, ts: r.ts });
  });
  out.left = Math.max(0, out.left);
  return out;
}
// ---------- รางวัลอันดับประจำเดือน (อันดับรวมทุกเกม) ----------
// ได้เป็นแต้มแลกของ รับได้ครั้งเดียวต่อเดือน ภายในเดือนถัดไป · แก้คู่กับ PRZ ใน game.html
var SHEET_PRIZE = 'รางวัลเกม';
var PRIZE_FROM = '2027-01';   // เดือนแรกที่มีรางวัล
function prizePts_(rank) { return rank === 1 ? 2000 : rank === 2 ? 1500 : rank === 3 ? 1000 : rank <= 10 ? 500 : 0; }
function prevMonth_(m) { var y = Number(m.slice(0, 4)), o = Number(m.slice(5)) - 1; if (!o) { o = 12; y--; } return y + '-' + ('0' + o).slice(-2); }
function prizeSheet_() {
  var sh = SS.getSheetByName(SHEET_PRIZE);
  if (!sh) {
    sh = SS.insertSheet(SHEET_PRIZE);
    sh.getRange('A:G').setNumberFormat('@');
    sh.appendRow(['เดือน', 'รหัส', 'ชื่อ', 'อันดับ', 'แต้มแลก', 'เครื่อง', 'รับเมื่อ']);
  }
  return sh;
}
function prizeOf_(rows, month, code) {
  var pm = prevMonth_(month);
  if (pm < PRIZE_FROM) return null;
  var my = gameAll_(rows, pm, code).my, p = my ? prizePts_(my.rank) : 0;
  if (!p) return null;
  var got = prizeSheet_().getDataRange().getValues().filter(function (r) { return gameMonth_(r[0]) === pm && String(r[1]) === code; })[0];
  return { m: pm, rank: my.rank, p: p, dev: got ? String(got[5]) : '' };
}
function prizeTake_(data, code) {   // เครื่องเดิมกดซ้ำได้คำตอบเดิม เครื่องอื่นรับซ้ำไม่ได้
  var dev = gameTxt_(data.dev, 24), lock = LockService.getScriptLock();
  if (!dev) return { ok: false, error: 'bad data' };
  lock.waitLock(15000);
  try {
    var month = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM'), z = prizeOf_(gameRows_(gameSheet_(), ''), month, code);
    if (!z || z.m !== String(data.prize)) return { ok: false, error: 'gone' };
    if (z.dev && z.dev !== dev) return { ok: false, error: 'got' };
    if (!z.dev) {
      prizeSheet_().appendRow([z.m, code, gameTxt_(data.name, 60), String(z.rank), String(z.p), dev, Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss')]);
      SpreadsheetApp.flush();
    }
    return { ok: true, m: z.m, rank: z.rank, p: z.p };
  } finally { lock.releaseLock(); }
}
function gameSync(data) {
  var game = String(data.game || ''), code = String(data.code || '');
  if (GAME_IDS.indexOf(game) < 0) return { ok: false, error: 'unknown game' };
  if (!/^\d{1,8}$/.test(code)) return { ok: false, error: 'bad code' };
  if (!gameAllowed_(code)) return { ok: false, error: 'noreg' };
  if (data.prize) return prizeTake_(data, code);
  var month = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM');
  var sent = String(data.month || '') === month;   // คะแนนที่ค้างมาจากเดือนก่อนไม่นับ
  var best = gameArr_(sent ? data.best : [], GAME_MAX), star = gameArr_(sent ? data.star : [], 3);
  var open = Math.max(0, Math.min(GAME_LEVELS, Math.floor(Number(data.open) || 0)));
  var sh = gameSheet_(), rows = gameRows_(sh, game), me = null;
  function merge() {   // คืน true ถ้ามีอะไรดีขึ้นจนต้องเขียนชีต
    me = null; var up = false;
    rows.forEach(function (r) { if (r.code === code) { open = Math.max(open, r.open); if (r.month === month) me = r; } });
    var ob = me ? me.best : gameArr_([], 1), os = me ? me.star : gameArr_([], 1);
    best = best.map(function (x, i) { if (x > ob[i]) up = true; return Math.max(x, ob[i]); });
    star = star.map(function (x, i) { if (x > os[i]) up = true; return Math.max(x, os[i]); });
    return up;
  }
  if (merge()) {
    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      rows = gameRows_(sh, game); merge();   // อ่านใหม่ในล็อก กันสองเครื่องเขียนทับกัน
      var total = gameSum_(best), old = me ? me.total : -1;
      var rec = { row: me ? me.row : sh.getLastRow() + 1, month: month, code: code, name: gameTxt_(data.name, 60), unit: gameTxt_(data.unit, 80),
        best: best, star: star, open: open, total: total, ts: total > old ? Date.now() : me.ts };
      sh.getRange(rec.row, 1, 1, 10).setValues([[month, game, code, rec.name, rec.unit, JSON.stringify(best), JSON.stringify(star), String(open), total, rec.ts]]);
      SpreadsheetApp.flush();
      rows = rows.filter(function (r) { return r !== me; }); rows.push(rec);
    } finally { lock.releaseLock(); }
  }
  var every = gameRows_(sh, ''), pz = prizeOf_(every, month, code);
  return { ok: true, month: month, best: best, star: star, open: open, board: gameBoard_(rows, month, code), all: gameAll_(every, month, code), prize: pz && (!pz.dev || pz.dev === gameTxt_(data.dev, 24)) ? pz : null };
}
// อันดับรวมทุกเกม: เรียงตามดาวรวม ดาวเท่ากันดูแต้มรวม แล้วดูว่าใครทำได้ก่อน
function gameAll_(rows, month, code) {
  var m = {};
  rows.forEach(function (r) {
    if (r.month !== month || !(r.total > 0)) return;
    var p = m[r.code] = m[r.code] || { c: r.code, n: r.name, u: r.unit, s: 0, p: 0, ts: 0 };
    p.s += gameSum_(r.star); p.p += r.total; if (r.ts >= p.ts) { p.ts = r.ts; p.n = r.name; p.u = r.unit; }
  });
  var a = Object.keys(m).map(function (k) { return m[k]; }).sort(function (x, y) { return y.s - x.s || y.p - x.p || x.ts - y.ts; }), my = null;
  a.forEach(function (x, i) { if (x.c === code) my = { rank: i + 1, s: x.s, p: x.p }; });
  return { count: a.length, my: my, people: a.slice(0, 30).map(function (x) { return { n: x.n, u: x.u, s: x.s, p: x.p, me: x.c === code }; }) };
}
function gameBoard_(rows, month, code) {
  function sorted(m) { return rows.filter(function (r) { return r.month === m && r.total > 0; }).sort(function (a, b) { return b.total - a.total || a.ts - b.ts; }); }
  var now = sorted(month), units = {}, my = null;
  now.forEach(function (r, i) {
    if (r.code === code) my = { rank: i + 1, s: r.total };
    var u = units[r.unit] = units[r.unit] || { u: r.unit, s: 0, c: 0 };
    if (u.c < GAME_UNIT_TOP) { u.s += r.total; u.c++; }
  });
  var y = Number(month.slice(0, 4)), mo = Number(month.slice(5)) - 1;
  if (mo === 0) { mo = 12; y--; }
  var pm = y + '-' + ('0' + mo).slice(-2), last = sorted(pm)[0];
  return { count: now.length, my: my,
    people: now.slice(0, 30).map(function (r) { return { n: r.name, u: r.unit, s: r.total, me: r.code === code }; }),
    units: Object.keys(units).map(function (k) { return units[k]; }).sort(function (a, b) { return b.s - a.s; }).slice(0, 20),
    champ: last ? { m: pm, n: last.name, u: last.unit, s: last.total } : null };
}
