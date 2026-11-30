const SHEET_NAME = "Customers";
const HEADERS = ["วันที่บันทึก","ชื่อ-นามสกุล","เบอร์โทรศัพท์","บ้านเลขที่/รายละเอียดที่อยู่","จังหวัด","อำเภอ/เขต","ตำบล/แขวง","รหัสไปรษณีย์","หมายเหตุ","แหล่งที่มา"];

function doGet() {
  return ContentService.createTextOutput("Thailand Address Form API is running.")
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    const p = (e && e.parameter) ? e.parameter : {};
    // Honeypot: ปฏิเสธบอตที่กรอกช่องซ่อน
    if (p.website) return json_({ok:false, message:"Rejected"});
    const required = ["fullname","phone","address","province","district","subdistrict","postcode"];
    for (const k of required) {
      if (!String(p[k] || "").trim()) return json_({ok:false, message:"Missing "+k});
    }
    if (!/^0[0-9]{9}$/.test(String(p.phone))) return json_({ok:false,message:"Invalid phone"});
    if (!/^[0-9]{5}$/.test(String(p.postcode))) return json_({ok:false,message:"Invalid postcode"});

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      let sh = ss.getSheetByName(SHEET_NAME);
      if (!sh) sh = ss.insertSheet(SHEET_NAME);
      if (sh.getLastRow() === 0) {
        sh.appendRow(HEADERS);
        sh.setFrozenRows(1);
      }
      sh.appendRow([
        new Date(), clean_(p.fullname), clean_(p.phone), clean_(p.address),
        clean_(p.province), clean_(p.district), clean_(p.subdistrict),
        clean_(p.postcode), clean_(p.note || ""), "Thailand Address Form"
      ]);
    } finally {
      lock.releaseLock();
    }
    return json_({ok:true});
  } catch (err) {
    return json_({ok:false, message:String(err)});
  }
}

function clean_(value) {
  // ป้องกันสูตรใน Google Sheets และจำกัดความยาวข้อมูล
  let s = String(value || "").trim().slice(0, 500);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* รันฟังก์ชันนี้หนึ่งครั้งจาก Apps Script เพื่อสร้างหัวตาราง */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange("A:A").setNumberFormat("dd/MM/yyyy HH:mm:ss");
    sh.autoResizeColumns(1, HEADERS.length);
  }
}
