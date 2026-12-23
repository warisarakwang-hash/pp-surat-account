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
  docs: ['id', 'kind', 'period', 'ref', 'date', 'file', 'note'],
  inbox: ['id', 'at', 'from', 'type', 'file', 'text', 'status', 'note']
};
const INBOX_FOLDER = 'บิลจาก LINE';   // สร้างไว้ในโฟลเดอร์แบบที่ยื่นแล้ว
const NUM = ['base', 'vat', 'total', 'sales', 'outVat', 'purch', 'inVat', 'pay', 'penalty', 'fine', 'tax', 'openStock', 'closeStock'];
const BOOL = ['vatClaim', 'late'];

function doGet() {
  return ContentService.createTextOutput('สมุดบัญชีพร้อมใช้งาน').setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  let res;
  try {
    const p = (e && e.parameter) || {};
    if (p.line) return line_(e, p.line);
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

/* ---------- LINE OA: เจ้าของส่งรูปบิล → เก็บลง Drive + ตาราง inbox ---------- */
// ตั้งค่าครั้งเดียว: Project Settings > Script properties ใส่ LINE_TOKEN (Channel access token)
// แล้วรันฟังก์ชัน setupLine เพื่อดูลิงก์ Webhook ที่ต้องเอาไปใส่ใน LINE Developers
function setupLine() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('LINE_HOOK_KEY');
  if (!key) { key = Utilities.getUuid().replace(/-/g, ''); props.setProperty('LINE_HOOK_KEY', key); }
  sheet_('inbox');
  inboxFolder_();
  const url = ScriptApp.getService().getUrl();
  Logger.log('Webhook URL: ' + (url || '(ยังไม่ได้ Deploy เป็นเว็บแอป)') + '?line=' + key);
  Logger.log(props.getProperty('LINE_TOKEN') ? 'มี LINE_TOKEN แล้ว' : 'ยังไม่มี LINE_TOKEN ใน Script properties');
  return url + '?line=' + key;
}

function inboxFolder_() {
  const parent = docsFolder_();
  const it = parent.getFoldersByName(INBOX_FOLDER);
  return it.hasNext() ? it.next() : parent.createFolder(INBOX_FOLDER);
}

// แยกโฟลเดอร์ย่อยตามเดือนที่ได้รับ เช่น 2569-12
function monthFolder_(at) {
  const name = (Number(at.slice(0, 4)) + 543) + '-' + at.slice(5, 7);
  const parent = inboxFolder_(), it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function ok_() { return ContentService.createTextOutput('ok'); }

function line_(e, key) {
  const props = PropertiesService.getScriptProperties();
  if (key !== props.getProperty('LINE_HOOK_KEY')) return ok_();
  const token = props.getProperty('LINE_TOKEN');
  let body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return ok_(); }
  (body.events || []).forEach(ev => {
    try { lineEvent_(ev, token); } catch (err) { console.error(err); }
  });
  return ok_();
}

function lineEvent_(ev, token) {
  if (ev.type !== 'message' || !token) return;
  const m = ev.message, src = ev.source || {}, at = Utilities.formatDate(new Date(ev.timestamp || Date.now()), 'Asia/Bangkok', "yyyy-MM-dd HH:mm");
  const who = lineName_(src.userId, token);
  const row = { id: 'l' + m.id, at: at, from: who, type: m.type, file: '', text: '', status: 'ใหม่', note: '' };
  let reply = '';
  if (m.type === 'image' || m.type === 'file') {
    const res = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/message/' + m.id + '/content',
      { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) { reply = 'รับไฟล์ไม่สำเร็จ ลองส่งใหม่อีกครั้งนะครับ'; }
    else {
      const blob = res.getBlob();
      const ext = m.type === 'file' ? '' : '.jpg';
      blob.setName((m.fileName || ('บิล-' + at.replace(/[: ]/g, '') + '-' + m.id)) + ext);
      row.file = monthFolder_(at).createFile(blob).getId();
      locked_(() => put_('inbox', row));
      const today = countToday_(at.slice(0, 10));
      reply = 'ได้รับบิลแล้ว ✅ (วันนี้ ' + today + ' ใบ)\nถ้ามีหมายเหตุ เช่น ขายให้ใคร ซื้ออะไร พิมพ์ตามมาได้เลยครับ';
    }
  } else if (m.type === 'text') {
    row.text = String(m.text || '').slice(0, 500);
    locked_(() => put_('inbox', row));
    reply = 'จดหมายเหตุไว้แล้วครับ 📝';
  } else {
    reply = 'ส่งได้เป็นรูปถ่ายบิล ไฟล์ PDF หรือข้อความครับ';
  }
  if (reply && ev.replyToken) {
    UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({ replyToken: ev.replyToken, messages: [{ type: 'text', text: reply }] })
    });
  }
}

function lineName_(userId, token) {
  if (!userId) return '';
  const cache = CacheService.getScriptCache(), hit = cache.get('n' + userId);
  if (hit) return hit;
  try {
    const r = UrlFetchApp.fetch('https://api.line.me/v2/bot/profile/' + userId, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    const n = r.getResponseCode() === 200 ? JSON.parse(r.getContentText()).displayName : userId.slice(-6);
    cache.put('n' + userId, n, 21600);
    return n;
  } catch (err) { return userId.slice(-6); }
}

function countToday_(day) {
  const v = sheet_('inbox').getDataRange().getDisplayValues();
  return v.filter(r => String(r[1]).slice(0, 10) === day && r[4]).length;
}
