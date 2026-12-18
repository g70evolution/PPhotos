/**
 * PPhotos - เก็บประวัติการปริ้นลงชีท
 * วิธีใช้: สร้างชีทใหม่ > ส่วนขยาย > Apps Script > วางโค้ดนี้
 * > ทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่ > เว็บแอป
 *   ดำเนินการในฐานะ: ฉัน, ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน
 * แล้วเอาลิงก์ /exec ไปใส่ใน config.js (LOG_URL)
 */
const LOG_KEY = 'pphotos';      // ต้องตรงกับ LOG_KEY ใน config.js
const SHEET_NAME = 'PrintLog';
const HEADERS = ['เวลา', 'ประเภท', 'กระดาษ', 'ขนาดรูป (มม.)', 'จำนวนรูป', 'รูปต่อแผ่น', 'จำนวนแผ่น', 'ชื่อไฟล์', 'ผู้สั่ง', 'อุปกรณ์'];

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.key !== LOG_KEY) return out_({ ok: false, error: 'bad key' });
    const sh = sheet_();
    sh.appendRow([
      new Date(),
      d.kind === 'test' ? 'หน้าทดสอบ' : 'ปริ้นรูป',
      String(d.paper || '').slice(0, 20),
      String(d.size || '').slice(0, 20),
      Number(d.count) || 0,
      Number(d.perPage) || 0,
      Number(d.pages) || 0,
      String(d.files || '').slice(0, 1000),
      String(d.who || '').slice(0, 40),
      String(d.device || '').slice(0, 200)
    ]);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doGet() {
  return out_({ ok: true, app: 'PPhotos log' });
}

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
