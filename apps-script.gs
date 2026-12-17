// ตัวบันทึกความคืบหน้าของนักเรียนลง Google Sheet
// วิธีใช้: สร้างโปรเจกต์ใหม่ที่ script.google.com วางโค้ดนี้ทับทั้งหมด แล้วใส่รหัส Sheet ที่ SHEET_ID
// แล้วกด ทำให้ใช้งานได้ (Deploy) > การทำให้ใช้งานได้รายการใหม่ (New deployment) > เว็บแอป (Web app)
// เรียกใช้ในฐานะ (Execute as) = ฉัน (Me) · ผู้ที่มีสิทธิ์เข้าถึง (Who has access) = ทุกคน (Anyone)

const SHEET_ID = '1NyOv0SzSWOMaKngbqYzrejwy22XTeIBaoILIQkECXUo';
const MAIN = 'ความคืบหน้า';
const LOG = 'ประวัติ';
const STEPS = ['1 คอมพิวเตอร์', '2 Claude Pro', '3 แอป Claude', '4 Avatar', '5 GitHub', '6 ส่งอีเมล'];
const HEAD = ['รหัส FM', 'ชื่อ', 'ทำแล้ว (ข้อ)', 'อยู่ที่ขั้น'].concat(STEPS, ['อีเมล GitHub', 'เข้ามาครั้งแรก', 'อัปเดตล่าสุด']);

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse(e.postData.contents);
    const fm = clean(d.fm).replace(/\s+/g, '').toUpperCase().slice(0, 40);
    const name = clean(d.name).slice(0, 100);
    const email = clean(d.email).slice(0, 200);
    if (!fm) return out({ ok: false });
    const want = Array.isArray(d.done) ? d.done.slice(0, 6) : [];

    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sh = sheet(ss, MAIN, HEAD);
    const log = sheet(ss, LOG, ['เวลา', 'รหัส FM', 'ชื่อ', 'สิ่งที่ทำ']);
    const now = new Date();

    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues().map(r => String(r[0]).toUpperCase()) : [];
    let row = ids.indexOf(fm) + 2;
    const isNew = row < 2;
    if (isNew) {
      row = last + 1;
      const blank = HEAD.map(() => '');
      blank[0] = fm; blank[1] = name; blank[11] = now;
      sh.getRange(row, 1, 1, HEAD.length).setValues([blank]);
      log.appendRow([now, fm, name, 'เข้าครั้งแรก']);
    }
    const r = sh.getRange(row, 1, 1, HEAD.length);
    const v = r.getValues()[0];
    if (name && v[1] !== name) v[1] = name;
    for (let i = 0; i < 6; i++) {
      if (want[i] && !v[4 + i]) { v[4 + i] = now; log.appendRow([now, fm, name, 'ทำข้อ ' + STEPS[i] + ' เสร็จ']); }
    }
    if (email && v[10] !== email) { v[10] = email; log.appendRow([now, fm, name, 'ส่งอีเมล ' + email]); }
    const done = STEPS.map((_, i) => v[4 + i] ? 1 : 0);
    const n = done.reduce((a, b) => a + b, 0);
    const nx = done.indexOf(0);
    v[2] = n;
    v[3] = nx < 0 ? 'ครบแล้ว' : 'ข้อ ' + STEPS[nx];
    v[12] = now;
    r.setValues([v]);
    return out({ ok: true, done: done, email: v[10] ? String(v[10]) : '' });
  } catch (err) {
    return out({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return out({ ok: true, note: 'ตัวบันทึกทำงานอยู่' });
}

function sheet(ss, nameOf, head) {
  let sh = ss.getSheetByName(nameOf);
  if (!sh) sh = ss.insertSheet(nameOf);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
  }
  return sh;
}

// ตัดเครื่องหมาย = + - @ ที่ขึ้นต้นออก ไม่ให้ Google Sheet อ่านเป็นสูตร
function clean(x) {
  return String(x == null ? '' : x).trim().replace(/^[=+\-@\s]+/, '');
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function setup() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  sheet(ss, MAIN, HEAD);
  sheet(ss, LOG, ['เวลา', 'รหัส FM', 'ชื่อ', 'สิ่งที่ทำ']);
}
