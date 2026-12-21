/**
 * PPhotos - เก็บประวัติการปริ้นลงชีท + ส่งไฟล์ไปปริ้นผ่านอีเมล (Brother Email Print)
 * วิธีใช้: สร้างชีทใหม่ > ส่วนขยาย > Apps Script > วางโค้ดนี้
 * > กดรันฟังก์ชัน authorize ครั้งแรก 1 ครั้ง (อนุญาตชีท + ส่งเมล)
 * > ทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่ > เว็บแอป
 *   ดำเนินการในฐานะ: ฉัน, ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน
 * แล้วเอาลิงก์ /exec ไปใส่ในแอป (ตั้งค่า > ปริ้น EMAIL > ลิงก์ Apps Script) หรือใน config.js (LOG_URL)
 * แก้โค้ดแล้วต้อง "จัดการการทำให้ใช้งานได้ > แก้ไข > เวอร์ชันใหม่" ลิงก์เดิมจึงจะได้โค้ดใหม่
 */
const LOG_KEY = 'pphotos';      // ต้องตรงกับ LOG_KEY ใน config.js
const SHEET_NAME = 'PrintLog';
const HEADERS = ['เวลา', 'ประเภท', 'กระดาษ', 'ขนาดรูป (มม.)', 'จำนวนรูป', 'รูปต่อแผ่น', 'จำนวนแผ่น', 'ชื่อไฟล์', 'ผู้สั่ง', 'อุปกรณ์', 'วิธีปริ้น'];
// ส่งเมลได้เฉพาะไปที่อีเมลเครื่องปริ้น Brother เท่านั้น (กันคนเอาลิงก์ไปส่งเมลมั่ว)
const ALLOW_TO = /^[0-9a-z._-]+@print\.brother\.com$/i;
const MAX_FILES = 10;                   // เครื่อง Brother รับได้ไม่เกิน 10 ไฟล์
const MAX_BYTES = 20 * 1024 * 1024;     // รวมไม่เกิน 20 MB ต่อเมล
const HOW = { dialog: 'หน้าต่างปริ้น', pdf: 'แชร์ PDF', email: 'อีเมล (อัตโนมัติ)', 'email-app': 'อีเมล (แอปเมล)' };

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.key !== LOG_KEY) return out_({ ok: false, error: 'bad key' });
    if (d.action === 'email') return email_(d);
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
      String(d.device || '').slice(0, 200),
      HOW[d.how] || String(d.how || '').slice(0, 20)
    ]);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

// ส่งไฟล์แนบไปที่อีเมลเครื่องปริ้น (ส่งจากบัญชี Google ของคนที่ติดตั้งสคริปต์)
function email_(d) {
  const to = String(d.to || '').trim();
  if (!ALLOW_TO.test(to)) return out_({ ok: false, error: 'ส่งได้เฉพาะอีเมล @print.brother.com' });
  const files = Array.isArray(d.files) ? d.files : [];
  if (!files.length) return out_({ ok: false, error: 'ไม่มีไฟล์แนบ' });
  if (files.length > MAX_FILES) return out_({ ok: false, error: 'ไฟล์เกิน ' + MAX_FILES + ' ไฟล์' });
  let total = 0;
  const blobs = files.map(f => {
    const mime = /^(application\/pdf|image\/jpeg)$/.test(f.mime) ? f.mime : 'application/pdf';
    const name = String(f.name || 'PPhotos').replace(/[^\w.\-]/g, '_').slice(0, 80);
    const bytes = Utilities.base64Decode(String(f.data || ''));
    total += bytes.length;
    return Utilities.newBlob(bytes, mime, name);
  });
  if (total > MAX_BYTES) return out_({ ok: false, error: 'ไฟล์รวมเกิน 20 MB' });
  if (MailApp.getRemainingDailyQuota() < 1) return out_({ ok: false, error: 'โควตาส่งเมลวันนี้หมดแล้ว' });
  MailApp.sendEmail({
    to: to,
    subject: String(d.subject || 'PPhotos').slice(0, 80),
    body: ' ',            // เว้นว่าง: ถ้าเครื่องตั้งให้ปริ้นข้อความเมลด้วย จะได้ไม่มีข้อความยาว
    attachments: blobs,
    name: 'PPhotos'
  });
  return out_({ ok: true, quota: MailApp.getRemainingDailyQuota() });
}

// รันครั้งแรกจากหน้าแก้โค้ด เพื่อกดอนุญาตสิทธิ์ (ชีท + ส่งเมล)
function authorize() {
  sheet_();
  Logger.log('ส่งเมลได้อีกวันนี้: ' + MailApp.getRemainingDailyQuota());
}

function doGet() {
  return out_({ ok: true, app: 'PPhotos log + email print' });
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
