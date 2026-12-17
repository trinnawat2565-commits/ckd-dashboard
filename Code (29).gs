/**
 * CKD Clinic Dashboard (DM / HT / DM+HT)
 * Google Apps Script ผูกกับ Google Sheet ที่มี sheet: Patients, Labs, Lists
 */

var PATIENT_COLS = {
  'hn': 'hn', 'ชื่อ-สกุล': 'name', 'เพศ': 'sex', 'อายุ': 'age', 'ที่อยู่': 'addr',
  'hcode': 'hcode', 'หน่วยบริการ': 'unit', 'คลินิก': 'clinic', 'สถานะ RRT': 'rrt',
  'วันที่มารับบริการล่าสุด': 'lastVisit', 'หมายเหตุ': 'note'
};
var LAB_COLS = {
  'lab_id': 'id', 'hn': 'hn', 'วันที่ตรวจ': 'date', 'Creatinine': 'cr', 'eGFR': 'egfr',
  'Stage': 'stage', 'HbA1c': 'a1c', 'SBP': 'sbp', 'DBP': 'dbp', 'UACR': 'uacr',
  'Potassium': 'k', 'ผู้บันทึก': 'by', 'เวลาบันทึก': 'at'
};
var TEXT_KEYS = { hn: true, hcode: true };
var TZ = 'Asia/Bangkok';

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('CKD Dashboard คลินิก DM/HT')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('CKD Dashboard')
    .addItem('ตรวจ/สร้างโครงสร้าง sheet', 'setupSheets')
    .addItem('คำนวณ eGFR/Stage ที่ว่างใน Labs', 'fillMissingEgfr')
    .addToUi();
}

/** สร้าง sheet และหัวตารางที่ขาด (ไม่ลบข้อมูลเดิม) */
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  [['Patients', Object.keys(PATIENT_COLS)], ['Labs', Object.keys(LAB_COLS)]].forEach(function (d) {
    var sh = ss.getSheetByName(d[0]) || ss.insertSheet(d[0]);
    var lastCol = Math.max(sh.getLastColumn(), 1);
    var head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
    d[1].forEach(function (h) {
      if (head.indexOf(h) < 0) { head.push(h); sh.getRange(1, head.length).setValue(h).setFontWeight('bold'); }
    });
    sh.setFrozenRows(1);
    var hnCol = head.indexOf('hn') + 1;
    sh.getRange(2, hnCol, sh.getMaxRows() - 1, 1).setNumberFormat('@');
  });
  return 'ok';
}

// ---------- อ่านข้อมูล ----------

function readTable_(name, map) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  var rng = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn());
  var vals = rng.getValues(), disp = rng.getDisplayValues();
  var head = vals[0].map(String), idx = {};
  head.forEach(function (h, i) { if (map[h]) idx[map[h]] = i; });
  var out = [];
  for (var r = 1; r < vals.length; r++) {
    if (vals[r].join('') === '') continue;
    var o = { _row: r + 1 };
    for (var k in idx) {
      var v = vals[r][idx[k]];
      if (TEXT_KEYS[k]) v = disp[r][idx[k]];
      else if (v instanceof Date) v = Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
      else if (v === '') v = null;
      o[k] = v;
    }
    out.push(o);
  }
  return out;
}

/** ข้อมูลทั้งหมดสำหรับหน้าเว็บ */
function getData() {
  var units = [];
  var lists = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Lists');
  if (lists && lists.getLastRow() > 1) {
    units = lists.getRange(2, 1, lists.getLastRow() - 1, 2).getDisplayValues()
      .filter(function (r) { return r[0]; }).map(function (r) { return { unit: r[0], hcode: r[1] }; });
  }
  return JSON.stringify({
    patients: readTable_('Patients', PATIENT_COLS),
    labs: readTable_('Labs', LAB_COLS),
    units: units,
    user: Session.getActiveUser().getEmail(),
    today: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')
  });
}

// ---------- คำนวณ ----------

/** eGFR CKD-EPI 2009 (ไม่ใช้ race) ตรงกับค่าที่ส่งออกจาก HOSxP */
function ckdEpi2009(cr, age, sex) {
  cr = Number(cr); age = Number(age);
  if (!(cr > 0) || !(age > 0) || (sex !== 'ชาย' && sex !== 'หญิง')) return null;
  var f = sex === 'หญิง', k = f ? 0.7 : 0.9, a = f ? -0.329 : -0.411;
  var e = 141 * Math.pow(Math.min(cr / k, 1), a) * Math.pow(Math.max(cr / k, 1), -1.209) *
    Math.pow(0.993, age) * (f ? 1.018 : 1);
  return Math.round(e * 1000) / 1000;
}

function stageOf(egfr) {
  if (egfr === null || egfr === '' || isNaN(egfr)) return '';
  egfr = Number(egfr);
  return egfr >= 90 ? 'G1' : egfr >= 60 ? 'G2' : egfr >= 45 ? 'G3a' : egfr >= 30 ? 'G3b' : egfr >= 15 ? 'G4' : 'G5';
}

// ---------- บันทึก ----------

function headerIndex_(sh) {
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  var idx = {}; head.forEach(function (h, i) { idx[h] = i; });
  return { head: head, idx: idx };
}

function num_(v, lo, hi, label) {
  if (v === null || v === undefined || v === '') return '';
  var n = Number(v);
  if (isNaN(n) || n < lo || n > hi) throw new Error(label + ' ต้องอยู่ระหว่าง ' + lo + '–' + hi);
  return n;
}

/** บันทึกผลตรวจ 1 ครั้ง */
function saveLab(rec) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pt = readTable_('Patients', PATIENT_COLS).filter(function (p) { return p.hn === String(rec.hn); })[0];
  if (!pt) throw new Error('ไม่พบ HN ' + rec.hn + ' ในทะเบียนผู้ป่วย');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(rec.date || '')) throw new Error('กรุณาระบุวันที่ตรวจ');
  var cr = num_(rec.cr, 0.1, 30, 'Creatinine');
  var egfr = num_(rec.egfr, 0, 200, 'eGFR');
  if (egfr === '' && cr !== '') egfr = ckdEpi2009(cr, pt.age, pt.sex) || '';
  var row = {
    'hn': "'" + pt.hn, 'วันที่ตรวจ': new Date(rec.date + 'T00:00:00'),
    'Creatinine': cr, 'eGFR': egfr, 'Stage': stageOf(egfr === '' ? null : egfr),
    'HbA1c': num_(rec.a1c, 3, 20, 'HbA1c'), 'SBP': num_(rec.sbp, 50, 300, 'SBP'),
    'DBP': num_(rec.dbp, 30, 200, 'DBP'), 'UACR': num_(rec.uacr, 0, 10000, 'UACR'),
    'Potassium': num_(rec.k, 1, 10, 'Potassium'),
    'ผู้บันทึก': String(rec.by || Session.getActiveUser().getEmail() || ''), 'เวลาบันทึก': new Date()
  };
  if ([row.Creatinine, row.eGFR, row.HbA1c, row.SBP, row.DBP, row.UACR, row.Potassium].join('') === '')
    throw new Error('กรุณากรอกผลตรวจอย่างน้อย 1 รายการ');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName('Labs'), h = headerIndex_(sh);
    row['lab_id'] = 'L' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    var arr = h.head.map(function (c) { return row.hasOwnProperty(c) ? row[c] : ''; });
    sh.appendRow(arr);
  } finally { lock.releaseLock(); }
  return JSON.stringify({ id: row['lab_id'], hn: pt.hn, date: rec.date, cr: cr === '' ? null : cr,
    egfr: egfr === '' ? null : egfr, stage: row.Stage, a1c: row.HbA1c === '' ? null : row.HbA1c,
    sbp: row.SBP === '' ? null : row.SBP, dbp: row.DBP === '' ? null : row.DBP,
    uacr: row.UACR === '' ? null : row.UACR, k: row.Potassium === '' ? null : row.Potassium });
}

/** เพิ่มหรือแก้ไขผู้ป่วย (อ้างอิงด้วย HN) */
function savePatient(rec) {
  var hn = String(rec.hn || '').trim();
  if (!/^[0-9A-Za-z-]{3,15}$/.test(hn)) throw new Error('HN ไม่ถูกต้อง');
  if (!rec.name) throw new Error('กรุณาระบุชื่อ-สกุล');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Patients'), h = headerIndex_(sh);
    var ex = readTable_('Patients', PATIENT_COLS).filter(function (p) { return p.hn === hn; })[0];
    var vals = {
      'hn': "'" + hn, 'ชื่อ-สกุล': rec.name, 'เพศ': rec.sex || '', 'อายุ': num_(rec.age, 0, 120, 'อายุ'),
      'ที่อยู่': rec.addr || '', 'hcode': rec.hcode ? "'" + rec.hcode : '', 'หน่วยบริการ': rec.unit || '',
      'คลินิก': rec.clinic || '', 'สถานะ RRT': rec.rrt || '', 'หมายเหตุ': rec.note || ''
    };
    if (ex) {
      var r = sh.getRange(ex._row, 1, 1, h.head.length), cur = r.getValues()[0];
      h.head.forEach(function (c, i) { if (vals.hasOwnProperty(c)) cur[i] = vals[c]; });
      r.setValues([cur]);
    } else {
      sh.appendRow(h.head.map(function (c) { return vals.hasOwnProperty(c) ? vals[c] : ''; }));
    }
  } finally { lock.releaseLock(); }
  return JSON.stringify({ hn: hn, created: !ex });
}

/** เติม eGFR/Stage ให้แถวที่มี Creatinine แต่ไม่มี eGFR */
function fillMissingEgfr() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName('Labs'), h = headerIndex_(sh);
  var pts = {}; readTable_('Patients', PATIENT_COLS).forEach(function (p) { pts[p.hn] = p; });
  var rng = sh.getRange(2, 1, sh.getLastRow() - 1, h.head.length), v = rng.getValues(), d = rng.getDisplayValues(), n = 0;
  var I = h.idx;
  v.forEach(function (r, i) {
    var p = pts[d[i][I['hn']]];
    if (r[I['Creatinine']] !== '' && r[I['eGFR']] === '' && p) {
      var e = ckdEpi2009(r[I['Creatinine']], p.age, p.sex);
      if (e !== null) { r[I['eGFR']] = e; r[I['Stage']] = stageOf(e); n++; }
    } else if (r[I['eGFR']] !== '' && r[I['Stage']] === '') { r[I['Stage']] = stageOf(r[I['eGFR']]); n++; }
    r[I['hn']] = "'" + d[i][I['hn']];
  });
  rng.setValues(v);
  SpreadsheetApp.getUi().alert('ปรับปรุง ' + n + ' แถว');
}
