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
const DOCS_FOLDER = '0845566019067 พีพี สุราษฎร์ ซัพพลาย';   // โฟลเดอร์หลักของบริษัท: บิลจาก LINE / ภ.พ.30 / ภ.ง.ด.50 / ภ.ง.ด.51
const WEBAPP_URL = 'https://script.google.com/macros/s/AKfycbyIoKIUKz4tY-ogSkbh3Sk8RqYgbm2uWNiXTy_-3jXqI2uTpczk1LDZWfcpAGiZT5-wzA/exec';
const COMPANY = 'บริษัท พีพี สุราษฎร์ ซัพพลาย จำกัด';

const TABLES = {
  bills: ['id', 'no', 'type', 'date', 'month', 'party', 'partyTax', 'desc', 'base', 'vat', 'total', 'claimMonth', 'vatClaim', 'kind', 'status', 'note', 'photos', 'createdAt'],
  filings: ['id', 'sales', 'outVat', 'purch', 'inVat', 'pay', 'penalty', 'fine', 'date', 'ref', 'late', 'qr', 'paid', 'sentAt'],
  wht: ['id', 'date', 'payer', 'base', 'tax'],
  settings: ['id', 'openStock', 'closeStock'],
  docs: ['id', 'kind', 'period', 'ref', 'date', 'file', 'note'],
  inbox: ['id', 'at', 'from', 'type', 'file', 'text', 'status', 'note', 'uid', 'amount'],
  lineusers: ['id', 'name', 'notify', 'last']
};
const INBOX_FOLDER = 'บิลจาก LINE';   // สร้างไว้ในโฟลเดอร์แบบที่ยื่นแล้ว
const NUM = ['base', 'vat', 'total', 'sales', 'outVat', 'purch', 'inVat', 'pay', 'penalty', 'fine', 'tax', 'openStock', 'closeStock', 'amount'];
const BOOL = ['vatClaim', 'late', 'paid', 'notify'];

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.view && p.view === viewKey_()) return dashboard_();
  return ContentService.createTextOutput('สมุดบัญชีพร้อมใช้งาน').setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  let res;
  try {
    const p = (e && e.parameter) || {};
    if (p.line) return line_(e, p.line);
    if (p.up) return upload_(e, p.up);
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
    case 'pdf': return saveDoc_(req.name, req.data, 'application/pdf', req.kind, req.period, false);
    case 'qr': return saveDoc_(req.name, req.data, 'image/jpeg', 'ภ.พ.30', req.period, true);
    case 'doc': return saveDoc_(req.name, req.data, req.mime, req.kind, req.period, false);
    case 'notify': return notifyFiling_(req.id);
    default: throw new Error('ไม่รู้จักคำสั่ง');
  }
}

/* ---------- รับไฟล์แบบ/ใบเสร็จจาก e-Filing (ใช้รหัส LINE_HOOK_KEY) ---------- */
function upload_(e, key) {
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  if (key !== PropertiesService.getScriptProperties().getProperty('LINE_HOOK_KEY')) return out({ ok: false });
  const b = JSON.parse(e.postData.contents || '{}');
  return out(locked_(() => {
    const id = b.id || ('e' + b.ref + (b.note === 'ใบเสร็จ' ? 'R' : 'F'));
    if (readAll_().docs.some(d => d.id === id)) return { ok: true, skip: id };
    const f = saveDoc_(b.name, b.data, 'application/pdf', b.kind, b.period, false);
    put_('docs', { id: id, kind: b.kind, period: b.period, ref: b.ref, date: b.date, file: f.id, note: b.note });
    if (b.filing) put_('filings', b.filing);
    return { ok: true, id: f.id };
  }));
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
  } else if (sh.getLastColumn() < TABLES[t].length) {
    sh.getRange(1, 1, 1, TABLES[t].length).setValues([TABLES[t]]).setFontWeight('bold');   // เพิ่มคอลัมน์ใหม่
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

// เก็บไฟล์แยกตามประเภทแบบและงวด เช่น ภ.พ.30/2569-11, ภ.ง.ด.50/2569
function child_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function docFolder_(kind, period) {
  const root = docsFolder_();
  if (!kind) return root;
  const k = child_(root, kind);
  return period ? child_(k, String(period)) : k;
}
function saveDoc_(name, data, mime, kind, period, isPublic) {
  if (!data) throw new Error('ไม่มีไฟล์');
  mime = mime === 'application/pdf' ? mime : 'image/jpeg';
  let n = String(name || 'เอกสาร').replace(/[\\/]/g, '-');
  const ext = mime === 'application/pdf' ? '.pdf' : '.jpg';
  if (n.slice(-4).toLowerCase() !== ext) n += ext;
  const file = docFolder_(kind, period).createFile(Utilities.newBlob(Utilities.base64Decode(data), mime, n));
  if (isPublic) file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);   // LINE ต้องดึงรูป QR ได้
  return { id: file.getId() };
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

const MENU = { bill: 'ส่งบิล', out: 'จดรายจ่าย', book: 'สมุดบัญชี', month: 'ยอดเดือนนี้', tax: 'ภาษีและการจ่ายเงิน', calc: 'คิดภาษี', help: 'วิธีใช้' };
const SITE_URL = 'https://warisarakwang-hash.github.io/pp-surat-account/';
const NO_ACCESS = '🔒 บัญชี LINE นี้ยังไม่ได้รับสิทธิ์ดูข้อมูลบริษัท\nแจ้งสำนักงานบัญชีให้เปิดสิทธิ์ก่อนนะครับ (ส่งบิลและจดรายจ่ายได้ตามปกติ)';

function lineEvent_(ev, token) {
  if (ev.type === 'follow') { lineUser_(ev.source && ev.source.userId, token); return reply_(ev, token, [txt_(helpText_())]); }
  if (ev.type !== 'message' || !token) return;
  const m = ev.message, src = ev.source || {}, uid = src.userId || '';
  const at = Utilities.formatDate(new Date(ev.timestamp || Date.now()), 'Asia/Bangkok', "yyyy-MM-dd HH:mm");
  const who = lineUser_(uid, token);
  const row = { id: 'l' + m.id, at: at, from: who, type: m.type, file: '', text: '', status: 'ใหม่', note: '', uid: uid, amount: '' };
  const cache = CacheService.getScriptCache();
  if (m.type === 'image' || m.type === 'file') {
    const res = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/message/' + m.id + '/content',
      { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return reply_(ev, token, [txt_('รับไฟล์ไม่สำเร็จ ลองส่งใหม่อีกครั้งนะครับ')]);
    const blob = res.getBlob();
    blob.setName((m.fileName || ('บิล-' + at.replace(/[: ]/g, '') + '-' + m.id)) + (m.type === 'file' ? '' : '.jpg'));
    row.file = monthFolder_(at).createFile(blob).getId();
    locked_(() => put_('inbox', row));
    return reply_(ev, token, [txt_('ได้รับบิลแล้ว ✅ (วันนี้ ' + countToday_(at.slice(0, 10)) + ' ใบ)\nถ้ามีหมายเหตุ เช่น ขายให้ใคร ซื้ออะไร พิมพ์ตามมาได้เลยครับ')]);
  }
  if (m.type !== 'text') return reply_(ev, token, [txt_('ส่งได้เป็นรูปถ่ายบิล ไฟล์ PDF หรือข้อความครับ')]);
  const t = String(m.text || '').trim();
  if (t === MENU.bill) return reply_(ev, token, [txt_('📷 ถ่ายรูปบิลส่งมาได้เลยครับ บิลซื้อบิลขายรวมกันได้\nรูปละไม่เกิน 2–3 ใบ ให้เห็นเลขบิล วันที่ และยอดเงินชัด ๆ')]);
  if (t === MENU.out) {
    cache.put('mode' + uid, 'expense', 900);
    return reply_(ev, token, [txt_('💸 พิมพ์รายการตามด้วยจำนวนเงิน เช่น\nค่าน้ำมัน 500\nค่าส่งของ 120\n(พิมพ์หลายบรรทัดได้ บรรทัดละรายการ)')]);
  }
  if (t === MENU.month || t === MENU.tax || t === MENU.book) {
    if (!allowed_(uid)) return reply_(ev, token, [txt_(NO_ACCESS)]);
    if (t === MENU.month) return reply_(ev, token, [txt_(monthText_())]);
    if (t === MENU.tax) return reply_(ev, token, taxMessages_());
    return reply_(ev, token, [txt_('📒 สมุดบัญชี ' + COMPANY + '\nดูสรุปภาษีรายเดือน รายการบิล และเปิดไฟล์บิล/แบบ/ใบเสร็จได้ที่นี่ครับ\n' + WEBAPP_URL + '?view=' + viewKey_()
      + '\n\nโฟลเดอร์เอกสารทั้งหมด:\nhttps://drive.google.com/drive/folders/' + DOCS_FOLDER_ID)]);
  }
  if (t === MENU.help) return reply_(ev, token, [txt_(helpText_())]);
  if (t === MENU.calc) {
    cache.put('mode' + uid, 'calc', 900);
    return reply_(ev, token, [txt_('🧮 พิมพ์ยอดซื้อและยอดขาย (ยอดรวม VAT ตามบิล) เช่น\nซื้อ 28,890 ขาย 30,000\n\nหรือถ้ารู้ยอดภาษีแล้ว พิมพ์\nภาษีซื้อ 1,890 ภาษีขาย 1,962')]);
  }
  const calc = vatQuick_(t);
  if (calc) { cache.remove('mode' + uid); return reply_(ev, token, [txt_(calc)]); }
  // รายจ่าย: โหมดจากปุ่ม หรือขึ้นต้นด้วย จ่าย/ค่า
  let mode = cache.get('mode' + uid);
  if (mode === 'calc') return reply_(ev, token, [txt_('ยังอ่านตัวเลขไม่ออกครับ ลองพิมพ์แบบ "ซื้อ 28,890 ขาย 30,000"')]);
  if (!mode && /^(จ่าย|ค่า)/.test(t) && amount_(t)) mode = 'expense';
  if (mode) {
    const lines = t.split(/\n+/).map(x => x.trim()).filter(Boolean), done = [];
    lines.forEach((ln, i) => {
      const amt = amount_(ln); if (!amt) return;
      const r = Object.assign({}, row, { id: row.id + (i ? '-' + i : ''), type: mode, text: ln.slice(0, 300), amount: amt });
      locked_(() => put_('inbox', r)); done.push(ln.replace(/\s+[\d,]+(\.\d+)?\s*(บาท)?\s*$/, '') + ' ' + fmt2_(amt));
    });
    if (!done.length) return reply_(ev, token, [txt_('ยังไม่เห็นจำนวนเงินครับ ลองพิมพ์แบบ "ค่าน้ำมัน 500"')]);
    cache.remove('mode' + uid);
    const tot = monthAmount_(mode, at.slice(0, 7));
    return reply_(ev, token, [txt_('💸 จดรายจ่ายแล้ว\n' + done.join('\n')
      + '\n\nเดือนนี้รวม ' + fmt2_(tot) + ' บาท')]);
  }
  row.text = t.slice(0, 500);
  locked_(() => put_('inbox', row));
  return reply_(ev, token, [txt_('จดหมายเหตุไว้แล้วครับ 📝')]);
}

// เครื่องคิด VAT แบบเร็วให้เจ้าของ: "ซื้อ 28890 ขาย 30000" หรือ "ภาษีซื้อ 1890 ภาษีขาย 1962"
function vatQuick_(t) {
  const num = re => { const m = t.match(re); return m ? Number(m[1].replace(/,/g, '')) : null; };
  const n = '\\s*(?:=|:)?\\s*([\\d,]+(?:\\.\\d+)?)';
  const vIn = num(new RegExp('ภาษีซื้อ' + n)), vOut = num(new RegExp('ภาษีขาย' + n));
  const r = x => Math.round(x * 100) / 100;
  let msg;
  if (vIn !== null && vOut !== null) {
    const pay = r(vOut - vIn);
    msg = '🧮 คิดให้แล้วครับ\nภาษีขาย ' + fmt2_(vOut) + '\nภาษีซื้อ ' + fmt2_(vIn) + '\n';
    msg += pay >= 0 ? '➡️ ต้องจ่าย VAT ' + fmt2_(pay) + ' บาท' : '➡️ ไม่ต้องจ่าย ภาษีซื้อเกิน ' + fmt2_(-pay) + ' บาท ยกไปเดือนหน้า';
  } else {
    const buy = num(new RegExp('(?:ยอด)?ซื้อ' + n)), sell = num(new RegExp('(?:ยอด)?ขาย' + n));
    if (buy === null || sell === null) return '';
    const o = r(sell * 7 / 107), i = r(buy * 7 / 107), pay = r(o - i), o2 = r(sell * 0.07), i2 = r(buy * 0.07), pay2 = r(o2 - i2);
    msg = '🧮 คิดให้แล้วครับ (ยอดรวม VAT แล้ว)\nขาย ' + fmt2_(sell) + ' → ภาษีขาย ' + fmt2_(o) + '\nซื้อ ' + fmt2_(buy) + ' → ภาษีซื้อ ' + fmt2_(i) + '\n';
    msg += pay >= 0 ? '➡️ ต้องจ่าย VAT ประมาณ ' + fmt2_(pay) + ' บาท' : '➡️ ไม่ต้องจ่าย ภาษีซื้อเกิน ' + fmt2_(-pay) + ' บาท ยกไปเดือนหน้า';
    msg += '\n\n(ถ้ายอดนี้ยังไม่รวม VAT: ' + fmt2_(o2) + ' − ' + fmt2_(i2) + ' = ' + (pay2 >= 0 ? 'จ่าย ' + fmt2_(pay2) : 'เกิน ' + fmt2_(-pay2)) + ' บาท)';
  }
  return msg + '\n\n⚠️ เป็นยอดประมาณ ใช้ได้เฉพาะบิลที่เป็นใบกำกับภาษีถูกต้อง ยอดจริงสำนักงานบัญชีจะยืนยันตอนยื่นครับ';
}

function txt_(t) { return { type: 'text', text: t }; }
function reply_(ev, token, messages) {
  if (!ev.replyToken || !token) return;
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({ replyToken: ev.replyToken, messages: messages.slice(0, 5) })
  });
}
function push_(to, messages, token) {
  const r = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({ to: to, messages: messages.slice(0, 5) })
  });
  return r.getResponseCode() === 200;
}
function amount_(s) {
  const all = String(s).match(/\d[\d,]*(\.\d+)?/g); if (!all) return 0;
  return Math.round(Number(all[all.length - 1].replace(/,/g, '')) * 100) / 100 || 0;
}
function fmt2_(n) { return Number(n || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
const TH_M = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
function beKey_(d) { return (d.getFullYear() + 543) + '-' + ('0' + (d.getMonth() + 1)).slice(-2); }
function mName_(k) { return TH_M[Number(k.slice(5)) - 1] + ' ' + k.slice(0, 4); }
function now_() { return new Date(Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyy-MM-dd'T'HH:mm:ss")); }

function monthAmount_(mode, ym) {   // ym = yyyy-MM (ค.ศ.)
  return readAll_().inbox.filter(x => x.type === mode && String(x.at).slice(0, 7) === ym && x.status !== 'ไม่ใช่บิล')
    .reduce((a, x) => a + Number(x.amount || 0), 0);
}

function vatCalc_(D, k) {
  let sales = 0, outVat = 0, purch = 0, inVat = 0, n = 0;
  D.bills.forEach(b => {
    const mk = b.claimMonth && b.claimMonth !== 'ยังไม่ยื่น' ? b.claimMonth : (b.claimMonth === 'ยังไม่ยื่น' ? '' : b.month);
    if (mk !== k) return; n++;
    if (b.type === 'ขาย') { sales += Number(b.base || 0); outVat += Number(b.vat || 0); }
    else if (b.vatClaim !== false && Number(b.vat) > 0) { purch += Number(b.base || 0); inVat += Number(b.vat || 0); }
  });
  return { sales: sales, outVat: outVat, purch: purch, inVat: inVat, pay: outVat - inVat, n: n };
}

function monthText_() {
  const D = readAll_(), d = now_(), k = beKey_(d), c = vatCalc_(D, k), ym = Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy-MM');
  const waiting = D.inbox.filter(x => x.status === 'ใหม่' && x.file).length;
  const exp = D.inbox.filter(x => x.type === 'expense' && String(x.at).slice(0, 7) === ym && x.status !== 'ไม่ใช่บิล').reduce((a, x) => a + Number(x.amount || 0), 0);
  return '📊 เดือน ' + mName_(k) + ' (บิลที่ลงสมุดแล้ว ' + c.n + ' ใบ)\n'
    + 'ภาษีขาย ' + fmt2_(c.outVat) + '\nภาษีซื้อ ' + fmt2_(c.inVat) + '\n'
    + (c.pay >= 0 ? 'VAT ที่คาดว่าต้องจ่าย ' + fmt2_(c.pay) + ' บาท' : 'ภาษีซื้อมากกว่า ยกไปเดือนหน้า ' + fmt2_(-c.pay) + ' บาท')
    + (waiting ? '\n\n📷 บิลที่ส่งมารอลงสมุดอีก ' + waiting + ' ใบ (ยอดจะเปลี่ยนเมื่อลงครบ)' : '')
    + (exp ? '\n\n💸 รายจ่ายที่จดเดือนนี้ ' + fmt2_(exp) + ' บาท' : '');
}

function qrUrl_(id) { return 'https://lh3.googleusercontent.com/d/' + id; }

function taxMessages_() {
  const D = readAll_(), d = now_(), cur = beKey_(d);
  const pd = new Date(d.getFullYear(), d.getMonth() - 1, 1), prev = beKey_(pd);
  const due = new Date(d.getFullYear(), d.getMonth(), 23), dueTxt = due.getDate() + ' ' + TH_M[due.getMonth()] + ' ' + (due.getFullYear() + 543);
  const f = D.filings.find(x => x.id === prev), out = [];
  if (f) {
    let t = '🧾 ภ.พ.30 เดือน ' + mName_(prev) + ' ยื่นแล้ว' + (f.date ? ' (' + f.date + ')' : '') + '\nภาษีที่ต้องชำระ ' + fmt2_(f.pay) + ' บาท';
    if (Number(f.pay) > 0) t += f.paid ? '\n✅ ชำระเงินแล้ว' : '\nชำระภายใน ' + dueTxt + (f.qr ? '\nสแกน QR ด้านล่างเพื่อจ่ายได้เลยครับ' : '\nรอสำนักงานบัญชีส่ง QR ชำระเงินให้ครับ');
    out.push(txt_(t));
    if (f.qr && !f.paid && Number(f.pay) > 0) out.push({ type: 'image', originalContentUrl: qrUrl_(f.qr), previewImageUrl: qrUrl_(f.qr) });
  } else {
    const c = vatCalc_(D, prev);
    out.push(txt_('📅 ภ.พ.30 เดือน ' + mName_(prev) + ' ยังไม่ได้ยื่น\nกำหนดยื่นออนไลน์ภายใน ' + dueTxt
      + '\nยอดประมาณจากบิล ' + (c.pay >= 0 ? fmt2_(c.pay) + ' บาท' : '0 (ภาษีซื้อมากกว่า)')));
  }
  out.push(txt_('เดือน ' + mName_(cur) + ' กำลังสะสมบิล กด "ยอดเดือนนี้" เพื่อดูยอดล่าสุดครับ'));
  return out;
}

function helpText_() {
  return 'สวัสดีครับ 🙏 ระบบรับบิลของสำนักงานบัญชี\n\n'
    + '📷 ส่งบิล — ถ่ายรูปบิลซื้อ/ขายส่งมาได้เลย รวมกันได้ รูปละ 2–3 ใบ ให้เห็นเลขบิล วันที่ ยอดเงิน ชัด ๆ\n'
    + '💸 จดรายจ่าย — ค่าใช้จ่ายที่ไม่มีบิล เช่น "ค่าน้ำมัน 500"\n'
    + '📒 สมุดบัญชี — ดูสรุปรายเดือน รายการบิล และไฟล์บิล/แบบ/ใบเสร็จ\n'
    + '📊 ยอดเดือนนี้ — ดู VAT ที่คาดว่าต้องจ่าย\n'
    + '🧾 ภาษีและการจ่ายเงิน — ดูกำหนดยื่น และ QR สำหรับจ่ายภาษี\n'
    + '🧮 คิดภาษี — พิมพ์ "ซื้อ 28,890 ขาย 30,000" แล้วบอทคิด VAT ให้\n'
    + '🌐 เปิดเว็บ — เปิดเว็บสมุดบัญชีตัวเต็ม (ครั้งแรกต้องใส่รหัส)\n'
    + '(พิมพ์ "วิธีใช้" เพื่อดูข้อความนี้อีกครั้ง)';
}

function lineUser_(uid, token) {
  if (!uid) return '';
  const name = lineName_(uid, token);
  try {
    locked_(() => {
      const sh = sheet_('lineusers'), r = rowIndex_(sh, uid), now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm');
      if (r < 0) put_('lineusers', { id: uid, name: name, notify: true, last: now });   // ใช้กันแค่สำนักงานบัญชี + เจ้าของ: อนุญาตทุกคน
      else sh.getRange(r, 2, 1, 3).setValues([[name, sh.getRange(r, 3).getValue() === true, now]]);
    });
  } catch (e) { console.error(e); }
  return name;
}

function notifyFiling_(id) {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  if (!token) throw new Error('ยังไม่ได้ใส่ LINE_TOKEN');
  const D = readAll_(), f = D.filings.find(x => x.id === id);
  if (!f) throw new Error('ไม่พบข้อมูลการยื่นเดือนนี้');
  const k = String(id), y = Number(k.slice(0, 4)) - 543, mo = Number(k.slice(5));
  const due = new Date(y, mo, 23), dueTxt = due.getDate() + ' ' + TH_M[due.getMonth()] + ' ' + (due.getFullYear() + 543);
  const doc = D.docs.filter(x => x.kind === 'ภ.พ.30' && x.period === k && x.file).pop();
  let t = '🧾 ยื่น ภ.พ.30 เดือน ' + mName_(k) + ' เรียบร้อยแล้วครับ\n'
    + 'ภาษีขาย ' + fmt2_(f.outVat) + ' − ภาษีซื้อ ' + fmt2_(f.inVat) + '\n';
  if (Number(f.pay) > 0) t += 'ภาษีที่ต้องชำระ ' + fmt2_(f.pay) + ' บาท\n' + (f.paid ? '✅ ชำระแล้ว' : 'กรุณาชำระภายใน ' + dueTxt + (f.qr ? '\nสแกน QR ด้านล่างได้เลยครับ' : ''));
  else t += 'เดือนนี้ไม่มีภาษีต้องชำระ' + (Number(f.pay) < 0 ? ' (ภาษีซื้อเกิน ' + fmt2_(-f.pay) + ' ยกไปเดือนหน้า)' : '');
  if (doc) t += '\n\nแบบที่ยื่น: https://drive.google.com/file/d/' + doc.file + '/view';
  const msgs = [txt_(t)];
  if (f.qr && !f.paid && Number(f.pay) > 0) msgs.push({ type: 'image', originalContentUrl: qrUrl_(f.qr), previewImageUrl: qrUrl_(f.qr) });
  const to = D.lineusers.filter(u => u.notify === true);
  if (!to.length) throw new Error('ยังไม่มีใครเปิดรับแจ้งเตือนทาง LINE');
  let sent = 0; to.forEach(u => { if (push_(u.id, msgs, token)) sent++; });
  locked_(() => put_('filings', Object.assign({}, f, { sentAt: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm') })));
  return { sent: sent, to: to.map(u => u.name) };
}

/* ---------- เมนูด้านล่างของ LINE (Rich menu) — รันครั้งเดียว ---------- */
function setupRichMenu() {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  const W = 2500, H = 1686, cw = W / 4, ch = H / 2;
  // แถวบน: ส่งบิล จดรายจ่าย คิดภาษี ยอดเดือนนี้ · แถวล่าง: ภาษี สมุดบัญชี เปิดเว็บ วิธีใช้
  const acts = [MENU.bill, MENU.out, MENU.calc, MENU.month, MENU.tax, MENU.book, { type: 'uri', label: 'เปิดเว็บ', uri: SITE_URL }, MENU.help];
  const areas = acts.map((a, i) => ({ bounds: { x: (i % 4) * cw, y: Math.floor(i / 4) * ch, width: cw, height: ch }, action: typeof a === 'string' ? { type: 'message', text: a } : a }));
  const api = (path, opt) => UrlFetchApp.fetch('https://api.line.me/v2/bot/' + path, Object.assign({ headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }, opt));
  const old = JSON.parse(api('richmenu/list', {}).getContentText()).richmenus || [];
  const r = api('richmenu', { method: 'post', contentType: 'application/json', payload: JSON.stringify({ size: { width: W, height: H }, selected: true, name: 'เมนูทำบัญชี', chatBarText: 'เมนู', areas: areas }) });
  const id = JSON.parse(r.getContentText()).richMenuId; if (!id) throw new Error(r.getContentText());
  const img = UrlFetchApp.fetch(MENU_IMAGE).getBlob();
  const up = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/richmenu/' + id + '/content', { method: 'post', contentType: 'image/png', payload: img.getBytes(), headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
  if (up.getResponseCode() !== 200) throw new Error('อัปโหลดรูปเมนูไม่ได้: ' + up.getContentText());
  api('user/all/richmenu/' + id, { method: 'post' });
  old.forEach(m => api('richmenu/' + m.richMenuId, { method: 'delete' }));
  Logger.log('ตั้งเมนูแล้ว ' + id);
  return id;
}
const MENU_IMAGE = 'https://warisarakwang-hash.github.io/pp-surat-account/line-menu.png';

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

/* ---------- สิทธิ์ + หน้าสมุดบัญชีสำหรับเจ้าของ (อ่านอย่างเดียว) ---------- */
function allowed_(uid) { return true; }   // ทุกคนที่แอด OA ดูข้อมูลได้ (ถ้าวันหลังต้องการจำกัด ให้เช็กคอลัมน์ notify ใน lineusers)
function viewKey_() {
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty('VIEW_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, ''); props.setProperty('VIEW_KEY', k); }
  return k;
}
function folderUrl_(path) {   // path = ['ภ.พ.30','2569-11'] → ลิงก์ หรือ '' ถ้ายังไม่มีโฟลเดอร์
  const cache = CacheService.getScriptCache(), key = 'f' + path.join('/');
  const hit = cache.get(key); if (hit) return hit === '-' ? '' : hit;
  let f = docsFolder_();
  for (let i = 0; i < path.length; i++) { const it = f.getFoldersByName(path[i]); if (!it.hasNext()) { cache.put(key, '-', 600); return ''; } f = it.next(); }
  const url = 'https://drive.google.com/drive/folders/' + f.getId(); cache.put(key, url, 21600); return url;
}
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }

function dashboard_() {
  const D = readAll_(), d = now_(), cur = beKey_(d), y = cur.slice(0, 4);
  const keys = {}; D.bills.forEach(b => { const k = b.claimMonth && b.claimMonth !== 'ยังไม่ยื่น' ? b.claimMonth : b.month; if (k) keys[k] = 1; });
  D.filings.forEach(f => keys[f.id] = 1); keys[cur] = 1;
  const months = Object.keys(keys).filter(k => /^\d{4}-\d{2}$/.test(k)).sort().reverse();
  const a = (u, t) => u ? '<a href="' + u + '" target="_blank">' + t + '</a>' : '<span class="mute">–</span>';
  let rows = '', tS = 0, tO = 0, tP = 0, tI = 0;
  months.forEach(k => {
    const c = vatCalc_(D, k), f = D.filings.find(x => x.id === k);
    const pay = f ? Number(f.pay) : c.pay;
    const st = f ? (Number(f.pay) > 0 ? (f.paid ? '<b class="ok">ยื่น · จ่ายแล้ว</b>' : '<b class="warn">ยื่นแล้ว · รอจ่าย</b>') : '<b class="ok">ยื่นแล้ว</b>') : (k === cur ? '<span class="mute">กำลังสะสม</span>' : '<b class="warn">ยังไม่ยื่น</b>');
    if (k.slice(0, 4) === y) { tS += c.sales; tO += c.outVat; tP += c.purch; tI += c.inVat; }
    const ce = (Number(k.slice(0, 4)) - 543) + k.slice(4);
    const bills = D.bills.filter(b => (b.claimMonth && b.claimMonth !== 'ยังไม่ยื่น' ? b.claimMonth : b.month) === k)
      .sort((p, q) => String(p.date || '').localeCompare(String(q.date || '')));
    const list = bills.map(b => '<tr><td>' + esc_(b.date ? b.date.slice(8) + '/' + b.date.slice(5, 7) : '–') + '</td><td>' + esc_(b.type) + '</td><td>' + esc_(b.no) + '</td><td>' + esc_(b.party)
      + '</td><td class="n">' + fmt2_(b.base) + '</td><td class="n">' + fmt2_(b.vat) + '</td></tr>').join('');
    rows += '<details' + (k === months[0] ? ' open' : '') + '><summary><span class="m">' + mName_(k) + '</span><span class="n">' + (pay >= 0 ? fmt2_(pay) : '(' + fmt2_(-pay) + ')') + '</span>' + st + '</summary>'
      + '<div class="body"><div class="kv"><span>ภาษีขาย</span><b>' + fmt2_(f ? f.outVat : c.outVat) + '</b><span>ภาษีซื้อ</span><b>' + fmt2_(f ? f.inVat : c.inVat) + '</b>'
      + '<span>ยอดขาย</span><b>' + fmt2_(c.sales) + '</b><span>ยอดซื้อ</span><b>' + fmt2_(c.purch) + '</b></div>'
      + '<p class="links">📷 ' + a(folderUrl_([INBOX_FOLDER, k]), 'รูปบิลที่ส่งเดือนนี้') + ' &nbsp; 🧾 ' + a(folderUrl_(['ภ.พ.30', k]), 'แบบ ภ.พ.30 · ใบเสร็จ') + '</p>'
      + (list ? '<table><tr><th>วันที่</th><th></th><th>เลขที่</th><th>คู่ค้า</th><th>มูลค่า</th><th>VAT</th></tr>' + list + '</table>' : '<p class="mute">ยังไม่มีบิลในสมุด</p>')
      + '</div></details>';
  });
  const html = '<!doctype html><html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
    + '<title>สมุดบัญชี</title><style>'
    + 'body{margin:0;font-family:system-ui,-apple-system,"Sukhumvit Set","Noto Sans Thai",sans-serif;background:#f4f1e8;color:#1d2a20;font-size:15px}'
    + 'header{background:#2f4a35;color:#f4f1e8;padding:18px 16px}header h1{margin:0;font-size:20px}header p{margin:4px 0 0;opacity:.8;font-size:13px}'
    + 'main{padding:12px;max-width:760px;margin:auto}.card{background:#fbfaf5;border:1px solid #d9d4c3;border-radius:6px;padding:12px;margin-bottom:12px}'
    + 'h2{font-size:15px;margin:0 0 8px}.kv{display:grid;grid-template-columns:auto 1fr auto 1fr;gap:4px 10px;font-size:14px}.kv b{text-align:right;font-variant-numeric:tabular-nums}'
    + 'details{background:#fbfaf5;border:1px solid #d9d4c3;border-radius:6px;margin-bottom:8px}summary{display:flex;gap:10px;align-items:center;padding:12px;cursor:pointer;list-style:none}'
    + 'summary .m{font-weight:600;min-width:86px}summary .n{margin-left:auto;font-variant-numeric:tabular-nums}.body{padding:0 12px 12px}'
    + 'table{width:100%;border-collapse:collapse;font-size:13px;margin-top:8px}td,th{padding:5px 4px;border-bottom:1px solid #e6e1d2;text-align:left}th{color:#6b7a6d;font-weight:500}.n{text-align:right;font-variant-numeric:tabular-nums}'
    + '.ok{color:#2f6b3f;font-size:12px}.warn{color:#9c3b2e;font-size:12px}.mute{color:#6b7a6d;font-size:13px}a{color:#2f4a35}.links{font-size:14px;margin:10px 0 0}'
    + '</style></head><body><header><h1>📒 สมุดบัญชี</h1><p>' + COMPANY + ' · เลขผู้เสียภาษี 0845566019067</p></header><main>'
    + '<div class="card"><h2>ปี ' + y + ' (ตามบิลในสมุด)</h2><div class="kv"><span>ยอดขาย</span><b>' + fmt2_(tS) + '</b><span>ภาษีขาย</span><b>' + fmt2_(tO) + '</b>'
    + '<span>ยอดซื้อ</span><b>' + fmt2_(tP) + '</b><span>ภาษีซื้อ</span><b>' + fmt2_(tI) + '</b></div></div>'
    + '<div class="card"><h2>เอกสาร</h2><p class="links">📁 ' + a('https://drive.google.com/drive/folders/' + DOCS_FOLDER_ID, 'โฟลเดอร์ทั้งหมด') + ' &nbsp; 🧾 ' + a(folderUrl_(['ภ.พ.30']), 'ภ.พ.30') + ' &nbsp; 📄 '
    + a(folderUrl_(['ภ.ง.ด.51']), 'ภ.ง.ด.51') + ' &nbsp; 📄 ' + a(folderUrl_(['ภ.ง.ด.50']), 'ภ.ง.ด.50') + ' &nbsp; 📷 ' + a(folderUrl_([INBOX_FOLDER]), 'รูปบิลทั้งหมด') + '</p>'
    + '</div>'
    + '<h2>รายเดือน (ภาษีที่ต้องชำระ)</h2>' + rows
    + '<p class="mute" style="text-align:center;margin:20px 0">ข้อมูล ณ ' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') + ' · อ่านอย่างเดียว</p></main></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('สมุดบัญชี').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
