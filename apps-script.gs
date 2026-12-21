// ตัวเก็บคำตอบแบบสำรวจลง Google Sheet
// คำตอบลงแท็บ "แบบสำรวจ" (สร้างให้เองถ้ายังไม่มี) แท็บลงทะเบียนเดิมไม่ถูกแตะ
// อัปเดตโค้ด: วางทับ > บันทึก > ทำให้ใช้งานได้ > จัดการการทำให้ใช้งานได้ > ✏️ แก้ไข > เวอร์ชัน: เวอร์ชันใหม่ > ทำให้ใช้งานได้
//   (ทำแบบนี้ URL /exec เดิมไม่เปลี่ยน ไม่ต้องแก้ index.html)
// วิธีติดตั้ง:
// 1. สร้าง Google Sheet ใหม่ > ส่วนขยาย > Apps Script > วางโค้ดนี้ทับทั้งหมด > บันทึก
// 2. ทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่ > ประเภท: เว็บแอป
//    เรียกใช้ในฐานะ: ฉัน / ผู้มีสิทธิ์เข้าถึง: ทุกคน > ทำให้ใช้งานได้ > อนุญาตสิทธิ์
// 3. คัดลอก URL เว็บแอป (ลงท้ายด้วย /exec) ไปใส่ CONFIG.scriptUrl ใน index.html

const HEADERS = ['เวลา', 'ชื่อ', 'มาไหม', 'มาช้ากี่โมง', 'รูปแบบงาน', 'ดื่ม', 'อาหารที่ทานไม่ได้', '+1', '+1 คือใคร', 'กิจกรรม', 'ช่วยจัด', 'งบต่อคน'];

// stop guest text like "=IMPORTXML(...)" from running as a formula in the sheet
const safe = v => /^[=+\-@]/.test(String(v || '')) ? "'" + v : String(v || '').slice(0, 500);

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('แบบสำรวจ') || ss.insertSheet('แบบสำรวจ');
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  const keys = ['name', 'going', 'late', 'format', 'drink', 'food', 'plus', 'plusWho', 'activities', 'help', 'budget'];
  sh.appendRow([new Date(), ...keys.map(k => safe(d[k]) || '-')]);
  return ContentService.createTextOutput('ok');
}
