/**
 * Backend ซิงก์ "ระบบสรุปเวรตรวจการ" (supervisor-report) ขึ้น Google Sheets
 * -------------------------------------------------------------------------
 * วิธีติดตั้ง (ทำครั้งเดียว):
 *  1) สร้าง Google Sheet ใหม่ 1 ไฟล์ (ตั้งชื่อเช่น "สำรองเวรตรวจการ")
 *  2) เมนู Extensions > Apps Script  แล้ววางโค้ดนี้แทนของเดิมทั้งหมด > บันทึก
 *  3) (ไม่บังคับ) ถ้าต้องการรหัสกันคนอื่นเขียน:
 *       Project Settings (รูปเฟือง) > Script Properties > Add
 *       Property = SYNC_KEY   Value = <รหัสลับของคุณ>
 *  4) Deploy > New deployment > เลือก Web app
 *       - Execute as: Me
 *       - Who has access: Anyone
 *     กด Deploy แล้วคัดลอก URL ที่ลงท้ายด้วย /exec
 *  5) นำ URL (และ SYNC_KEY ถ้าตั้งไว้) ไปวางในหน้า "ตั้งค่า" ของเว็บสรุปเวรตรวจการ
 *
 * หมายเหตุ: ทุกครั้งที่ซิงก์ จะเขียน JSON ฉบับเต็มลงชีต _backup (กู้คืนได้ครบ)
 *           และสร้างตารางอ่านง่าย 1 แถว/เวร ในชีต Shifts
 *           อยากดูข้อมูลเก่าย้อนหลัง ใช้ File > Version history ของ Google Sheets ได้เลย
 */

var BACKUP_SHEET = '_backup';
var SHIFTS_SHEET = 'Shifts';
var CHUNK = 45000; // ต่อ 1 เซลล์ (ลิมิต Google Sheets = 50,000 ตัวอักษร)

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || 'ping';
  if (action === 'load') return json_(loadLatest_());
  return json_({ ok: true, service: 'supervisor-report-sync' });
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    if (!checkKey_(data.key)) return json_({ ok: false, error: 'UNAUTHORIZED: SYNC_KEY ไม่ตรง' });
    if (data.action === 'save') return json_(save_(data.db));
    if (data.action === 'load') return json_(loadLatest_());
    return json_({ ok: false, error: 'UNKNOWN_ACTION' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function checkKey_(key) {
  var want = PropertiesService.getScriptProperties().getProperty('SYNC_KEY');
  if (!want) return true; // ไม่ได้ตั้งรหัส = อนุญาต
  return String(key || '') === String(want);
}

function save_(db) {
  if (!db || !db.shifts) return { ok: false, error: 'ไม่มีข้อมูล db' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var now = new Date();

    // 1) JSON ฉบับเต็ม (แบ่งชิ้นกันเกินลิมิตเซลล์)
    var b = ss.getSheetByName(BACKUP_SHEET) || ss.insertSheet(BACKUP_SHEET);
    b.clearContents();
    var json = JSON.stringify(db);
    var parts = Math.ceil(json.length / CHUNK) || 0;
    b.getRange('A1').setValue('ซิงก์ล่าสุด'); b.getRange('B1').setValue(now);
    b.getRange('A2').setValue('จำนวนชิ้น');  b.getRange('B2').setValue(parts);
    if (parts > 0) {
      var arr = [];
      for (var i = 0; i < parts; i++) arr.push([json.substr(i * CHUNK, CHUNK)]);
      b.getRange(3, 2, parts, 1).setValues(arr);
    }

    // 2) ตารางอ่านง่าย 1 แถว/เวร
    writeShifts_(ss, db);

    return { ok: true, time: now, shifts: Object.keys(db.shifts).length };
  } finally {
    lock.releaseLock();
  }
}

function writeShifts_(ss, db) {
  var sh = ss.getSheetByName(SHIFTS_SHEET) || ss.insertSheet(SHIFTS_SHEET);
  sh.clear();
  var head = ['วันที่', 'เวร', 'ผู้ตรวจการ', 'จำนวนหน่วยงาน', 'จำนวนปัญหา', 'ประเด็นคุณภาพ', 'สรุป/ข้อเสนอผู้ตรวจการ', 'บันทึกเมื่อ'];
  var rows = [head];
  var list = Object.keys(db.shifts).map(function (k) { return db.shifts[k]; });
  list.sort(function (a, b) { return String(b.date + (b.shift || '')).localeCompare(String(a.date + (a.shift || ''))); });
  list.forEach(function (s) {
    rows.push([
      s.date || '',
      s.shift || '',
      s.supervisor || '',
      s.units ? s.units.length : '',
      s.issues ? s.issues.length : 0,
      s.qTopic || '',
      s.note || '',
      s.created ? new Date(s.created) : ''
    ]);
  });
  sh.getRange(1, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
}

function loadLatest_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var b = ss.getSheetByName(BACKUP_SHEET);
  if (!b) return { ok: true, db: null };
  var parts = Number(b.getRange('B2').getValue()) || 0;
  if (!parts) return { ok: true, db: null };
  var vals = b.getRange(3, 2, parts, 1).getValues();
  var json = vals.map(function (r) { return r[0]; }).join('');
  try {
    return { ok: true, db: JSON.parse(json) };
  } catch (err) {
    return { ok: false, error: 'อ่าน JSON ไม่สำเร็จ' };
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
