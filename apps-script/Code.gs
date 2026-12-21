/**
 * สมุดบัญชี พีพี สุราษฎร์ ซัพพลาย — ตัวเชื่อมระหว่างเว็บกับ Google Sheet
 *
 * วิธีติดตั้ง (ทำครั้งเดียว):
 * 1. เปิด Google Sheet ของบริษัท > ส่วนขยาย (Extensions) > Apps Script
 *    (หรือสร้างโครงการใหม่ที่ script.google.com แล้วใส่รหัสไฟล์ชีตใน SHEET_ID)
 * 2. ลบโค้ดเดิมในไฟล์ Code.gs แล้ววางโค้ดทั้งหมดนี้แทน
 * 3. เปลี่ยน PASSCODE ด้านล่างเป็นรหัสของคุณเอง (อย่างน้อย 8 ตัวอักษร)
 * 4. เลือกฟังก์ชัน setup แล้วกด Run (ครั้งแรก Google จะขออนุญาต ให้กดอนุญาต)
 * 5. Deploy > New deployment > ประเภท Web app
 *      Execute as: Me   ·   Who has access: Anyone
 *    แล้วคัดลอกลิงก์ Web app ไปใส่ในหน้า "ตั้งค่า" ของเว็บ พร้อมรหัสผ่าน
 * ถ้าแก้โค้ดนี้ภายหลัง ต้อง Deploy > Manage deployments > แก้ไข > New version
 */
const PASSCODE = 'ตั้งรหัสของคุณตรงนี้';
const SHEET_ID = '';   // ว่างไว้ถ้าสคริปต์อยู่ในชีต; ถ้าเป็นโครงการแยก ใส่รหัสจากลิงก์ชีต
const PHOTO_FOLDER = 'รูปบิล พีพี สุราษฎร์ ซัพพลาย';
const DOCS_FOLDER_ID = '1mLY0mtmiL1KXLfKNdRIRgd4_UfIoxIuG';   // โฟลเดอร์ "แบบที่ยื่นแล้ว" (ว่าง = สร้างโฟลเดอร์ใหม่ในไดรฟ์)
const DOCS_FOLDER = 'แบบที่ยื่นแล้ว พีพี สุราษฎร์ ซัพพลาย';

const TABLES = {
  bills: ['id', 'no', 'type', 'date', 'month', 'party', 'partyTax', 'desc', 'base', 'vat', 'total', 'claimMonth', 'vatClaim', 'kind', 'status', 'note', 'photos', 'createdAt'],
  filings: ['id', 'sales', 'outVat', 'purch', 'inVat', 'pay', 'penalty', 'fine', 'date', 'ref', 'late'],
  wht: ['id', 'date', 'payer', 'base', 'tax'],
  settings: ['id', 'openStock', 'closeStock'],
  docs: ['id', 'kind', 'period', 'ref', 'date', 'file', 'note']
};
const NUM = ['base', 'vat', 'total', 'sales', 'outVat', 'purch', 'inVat', 'pay', 'penalty', 'fine', 'tax', 'openStock', 'closeStock'];
const BOOL = ['vatClaim', 'late'];

function doGet() {
  return ContentService.createTextOutput('สมุดบัญชีพร้อมใช้งาน').setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  let res;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (PASSCODE === 'ตั้งรหัสของคุณตรงนี้' || PASSCODE.length < 8) throw new Error('ยังไม่ได้ตั้งรหัสผ่านในสคริปต์');
    if (String(req.key || '') !== PASSCODE) throw new Error('รหัสผ่านไม่ถูกต้อง');
    res = { ok: true, data: route_(req) };
  } catch (err) {
    res = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

function route_(req) {
  switch (req.action) {
    case 'all': return readAll_();
    case 'put': return locked_(() => put_(req.table, req.row));
    case 'del': return locked_(() => del_(req.table, req.id));
    case 'photo': return savePhoto_(req.name, req.data);
    case 'pdf': return savePdf_(req.name, req.data);
    default: throw new Error('ไม่รู้จักคำสั่ง');
  }
}

function setup() {
  Object.keys(TABLES).forEach(t => {
    const sh = sheet_(t);
    sh.setFrozenRows(1);
    TABLES[t].forEach((c, i) => sh.getRange(2, i + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat(fmt_(c)));
  });
  folder_();
  return 'ตั้งค่าเสร็จ';
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function sheet_(t) {
  if (!TABLES[t]) throw new Error('ไม่มีตาราง ' + t);
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(t);
  if (!sh) {
    sh = ss.insertSheet(t);
    sh.getRange(1, 1, 1, TABLES[t].length).setValues([TABLES[t]]).setFontWeight('bold');
  }
  return sh;
}

function fmt_(c) { return NUM.indexOf(c) >= 0 ? '#,##0.00' : BOOL.indexOf(c) >= 0 ? 'General' : '@'; }

function clean_(h, v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Bangkok', (h === 'month' || h === 'claimMonth' || h === 'period') ? 'yyyy-MM' : 'yyyy-MM-dd');
  if (NUM.indexOf(h) >= 0) return v === '' ? '' : (Number(v) || 0);
  if (BOOL.indexOf(h) >= 0) return v === true || String(v).toUpperCase() === 'TRUE';
  if (h === 'photos') return String(v || '').split(',').filter(String);
  return String(v);
}

function readAll_() {
  const out = {};
  Object.keys(TABLES).forEach(t => {
    const sh = sheet_(t);
    const values = sh.getDataRange().getValues();
    const head = values.shift() || [];
    out[t] = values.filter(r => r[0] !== '').map(r => {
      const o = {};
      head.forEach((h, i) => { if (h) o[h] = clean_(h, r[i]); });
      return o;
    });
  });
  return out;
}

function rowIndex_(sh, id) {
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues();
  for (let i = 1; i < ids.length; i++) if (ids[i][0] === String(id)) return i + 1;
  return -1;
}

function put_(t, row) {
  if (!row || !row.id) throw new Error('ข้อมูลไม่มีรหัส');
  const sh = sheet_(t), cols = TABLES[t];
  const vals = cols.map(c => {
    const v = row[c];
    if (c === 'photos') return (Array.isArray(v) ? v : []).join(',');
    if (BOOL.indexOf(c) >= 0) return v === true;
    if (NUM.indexOf(c) >= 0) return v === '' || v === undefined || v === null ? '' : Number(v) || 0;
    return v === undefined || v === null ? '' : String(v);
  });
  let r = rowIndex_(sh, row.id);
  if (r < 0) r = sh.getLastRow() + 1;
  const range = sh.getRange(r, 1, 1, cols.length);
  range.setNumberFormats([cols.map(fmt_)]);
  range.setValues([vals]);
  return { id: row.id };
}

function del_(t, id) {
  const sh = sheet_(t), r = rowIndex_(sh, id);
  if (r > 1) sh.deleteRow(r);
  return { id: id };
}

function folder_() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}

function savePhoto_(name, data) {
  if (!data) throw new Error('ไม่มีรูป');
  const blob = Utilities.newBlob(Utilities.base64Decode(data), 'image/jpeg', String(name || 'bill') + '.jpg');
  const file = folder_().createFile(blob);
  return { id: file.getId() };
}

function docsFolder_() {
  if (DOCS_FOLDER_ID) { try { return DriveApp.getFolderById(DOCS_FOLDER_ID); } catch (e) {} }
  const it = DriveApp.getFoldersByName(DOCS_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(DOCS_FOLDER);
}

function savePdf_(name, data) {
  if (!data) throw new Error('ไม่มีไฟล์');
  let n = String(name || 'แบบ').replace(/[\\/]/g, '-');
  if (!/\.pdf$/i.test(n)) n += '.pdf';
  const file = docsFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(data), 'application/pdf', n));
  return { id: file.getId() };
}
