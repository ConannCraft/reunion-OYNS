// ตัวเก็บคำตอบ RSVP ลง Google Sheet (+ เก็บสลิปลง Google Drive)
// วิธีติดตั้ง:
// 1. สร้าง Google Sheet ใหม่ > ส่วนขยาย > Apps Script > วางโค้ดนี้ทับทั้งหมด > บันทึก
// 2. ทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่ > ประเภท: เว็บแอป
//    เรียกใช้ในฐานะ: ฉัน / ผู้มีสิทธิ์เข้าถึง: ทุกคน > ทำให้ใช้งานได้ > อนุญาตสิทธิ์
// 3. คัดลอก URL เว็บแอป (ลงท้ายด้วย /exec) ไปใส่ CONFIG.scriptUrl ใน index.html

const HEADERS = ['เวลา', 'ชื่อ', 'มาไหม', 'จำนวนคน', 'ดื่ม', 'แลกของขวัญ', 'ข้อความ', 'สลิป'];

// stop guest text like "=IMPORTXML(...)" from running as a formula in the sheet
const safe = v => /^[=+\-@]/.test(String(v || '')) ? "'" + v : String(v || '').slice(0, 500);

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  let slipUrl = '';
  if (d.slip && /^image\//.test(d.slip.type)) {
    const blob = Utilities.newBlob(Utilities.base64Decode(d.slip.data), d.slip.type, safe(d.name) + '-' + d.slip.name);
    slipUrl = DriveApp.createFile(blob).getUrl();
  }
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  sh.appendRow([new Date(), safe(d.name), safe(d.going), safe(d.people) || '-', safe(d.drink) || '-', safe(d.gift) || '-', safe(d.note), slipUrl]);
  return ContentService.createTextOutput('ok');
}
