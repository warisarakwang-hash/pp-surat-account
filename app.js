/* สมุดบัญชี พีพี สุราษฎร์ ซัพพลาย — ข้อมูลอยู่ใน Google Sheet ผ่าน Apps Script */
(() => {
"use strict";

const KINDS = ["สินค้า","ค่าขนส่ง","ค่าน้ำมัน","ค่าโทรศัพท์/อินเทอร์เน็ต","ค่าเช่า","เงินเดือน/ค่าแรง","ค่าธรรมเนียมธนาคาร","ค่าทำบัญชี/สอบบัญชี","วัสดุสิ้นเปลือง","อื่น ๆ"];
const TH = ["ม.ค.","ก.พ.","มี.ค.","เม.ย.","พ.ค.","มิ.ย.","ก.ค.","ส.ค.","ก.ย.","ต.ค.","พ.ย.","ธ.ค."];
const CFG_KEY = "ppsurat.cfg";
const DEFAULT_URL = "https://script.google.com/macros/s/AKfycbyIoKIUKz4tY-ogSkbh3Sk8RqYgbm2uWNiXTy_-3jXqI2uTpczk1LDZWfcpAGiZT5-wzA/exec";

const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const num = v => { const n = parseFloat(String(v ?? "").replace(/,/g, "")); return isFinite(n) ? n : 0; };
const r2 = n => Math.round((n + Number.EPSILON) * 100) / 100;
const fm = n => (+n || 0).toLocaleString("th-TH", {minimumFractionDigits: 2, maximumFractionDigits: 2});
const mk = d => d ? `${+d.slice(0,4) + 543}-${d.slice(5,7)}` : "";
const isKey = k => /^\d{4}-\d{2}$/.test(k || "");
const mName = k => isKey(k) ? `${TH[+k.slice(5) - 1]} ${k.slice(0,4)}` : (k || "–");
const dTh = d => /^\d{4}-\d{2}-\d{2}$/.test(d || "") ? `${d.slice(8,10)}/${d.slice(5,7)}/${+d.slice(0,4) + 543}` : "";
const today = () => { const t = new Date(); return `${t.getFullYear()}-${String(t.getMonth()+1).padStart(2,"0")}-${String(t.getDate()).padStart(2,"0")}`; };
const newId = p => p + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);

let cfg = {}; try { cfg = JSON.parse(localStorage.getItem(CFG_KEY) || "{}"); } catch (e) {}
cfg.url ||= DEFAULT_URL;
let D = {bills: [], filings: [], wht: [], settings: [], docs: [], inbox: [], lineusers: []};

/* ---------- connection ---------- */
async function api(action, extra = {}) {
  if (!cfg.url || !cfg.key) throw new Error("ยังไม่ได้เชื่อมกับ Google Sheet");
  const res = await fetch(cfg.url, {method: "POST", body: JSON.stringify({key: cfg.key, action, ...extra})});
  if (!res.ok) throw new Error("เชื่อมต่อไม่ได้ (" + res.status + ")");
  const out = await res.json();
  if (!out.ok) throw new Error(out.error || "ทำรายการไม่สำเร็จ");
  return out.data;
}
async function load() {
  $("homeSub").textContent = "กำลังเปิดสมุด…";
  try { D = await api("all"); D.docs ||= []; D.inbox ||= []; D.lineusers ||= []; renderAll(); flash(""); }
  catch (e) { $("homeSub").textContent = "เปิดข้อมูลไม่ได้"; flash(e.message, true); if (!cfg.key) openSetup(); }
}
async function put(table, row) { await api("put", {table, row}); const list = D[table]; const i = list.findIndex(x => x.id === row.id); if (i >= 0) list[i] = row; else list.push(row); renderAll(); }
async function del(table, id) { await api("del", {table, id}); D[table] = D[table].filter(x => x.id !== id); renderAll(); }

function flash(t, err) { const f = $("flash"); f.textContent = t; f.hidden = !t; f.classList.toggle("err", !!err); }
function confirmBox(text) { return new Promise(r => { const d = $("confirm"); $("confirmText").textContent = text; d.returnValue = ""; d.showModal(); d.addEventListener("close", () => r(d.returnValue === "yes"), {once: true}); }); }

/* ---------- views ---------- */
const VIEWS = ["home","add","bills","vat","pl","export"];
function route() {
  const v = VIEWS.includes(location.hash.slice(1)) ? location.hash.slice(1) : "home";
  VIEWS.forEach(x => $("v-" + x).hidden = x !== v);
  document.querySelectorAll(".tabs a").forEach(a => a.setAttribute("aria-current", a.getAttribute("href") === "#" + v ? "page" : "false"));
}
addEventListener("hashchange", () => { route(); const h = location.hash.slice(1), el = !VIEWS.includes(h) && h && document.getElementById(h); el ? el.scrollIntoView({behavior: "smooth"}) : scrollTo(0, 0); });

/* ---------- tax logic ---------- */
const claimOf = b => b.claimMonth || b.month;
const claimable = b => b.type === "ซื้อ" && b.vatClaim !== false && num(b.vat) > 0;
const filing = k => D.filings.find(f => f.id === k);
const DOC_KINDS = ["ภ.พ.30", "ภ.ง.ด.50", "ภ.ง.ด.51", "อื่น ๆ"];
const docsOf = (kind, period) => (D.docs || []).filter(d => d.kind === kind && d.period === period && d.file);
const driveUrl = id => `https://drive.google.com/file/d/${encodeURIComponent(id)}/view`;
const pdfLinks = list => list.map((d, i) => `<a class="pdf" href="${driveUrl(d.file)}" target="_blank" rel="noopener" title="${esc(d.ref || "")}">PDF${list.length > 1 ? " " + (i + 1) : ""}</a>`).join(" ");
function readPdf(file) {
  return new Promise((res, rej) => {
    if (file.type !== "application/pdf" && !/\.pdf$/i.test(file.name)) return rej(new Error("รับเฉพาะไฟล์ PDF"));
    if (file.size > 20e6) return rej(new Error("ไฟล์ใหญ่เกิน 20 MB"));
    const r = new FileReader(); r.onload = () => res(String(r.result).split(",")[1]); r.onerror = () => rej(new Error("อ่านไฟล์ไม่ได้")); r.readAsDataURL(file);
  });
}
async function savePdfDoc(file, kind, period, ref, date) {
  const data = await readPdf(file);
  const name = `${kind.replace(/\./g, "")}-${period}${ref ? "-" + ref : ""}.pdf`;
  const r = await api("pdf", {name, data, kind, period});
  const row = {id: newId("d"), kind, period, ref, date, file: r.id, note: "แบบ"};
  await put("docs", row); return row;
}
function monthCalc(k) {
  const s = D.bills.filter(b => b.type === "ขาย" && claimOf(b) === k);
  const p = D.bills.filter(b => claimable(b) && claimOf(b) === k);
  const sum = (a, f) => r2(a.reduce((t, b) => t + num(b[f]), 0));
  const outVat = sum(s, "vat"), inVat = sum(p, "vat");
  return {sales: sum(s, "base"), outVat, purch: sum(p, "base"), inVat, pay: r2(outVat - inVat), count: s.length + p.length,
          issues: [...s, ...p].filter(b => b.status && b.status !== "ปกติ")};
}
function due(k) { let y = +k.slice(0,4) - 543, m = +k.slice(5) + 1; if (m > 12) { m = 1; y++; } const p = `${y}-${String(m).padStart(2,"0")}`; return {paper: p + "-15", efile: p + "-23"}; }
function monthKeys() {
  const s = new Set(D.bills.map(claimOf).filter(isKey));
  D.filings.forEach(f => isKey(f.id) && s.add(f.id));
  s.add(mk(today()));
  return [...s].sort().reverse();
}
const years = () => [...new Set(monthKeys().map(k => k.slice(0,4)))].sort().reverse();
const citTax = n => n <= 300000 ? 0 : n <= 3000000 ? r2((n - 300000) * 0.15) : r2(405000 + (n - 3000000) * 0.2);
function plCalc(y) {
  const inY = b => (b.month || "").startsWith(y + "-");
  const sales = D.bills.filter(b => b.type === "ขาย" && inY(b)), buys = D.bills.filter(b => b.type === "ซื้อ" && inY(b));
  const cost = b => b.vatClaim === false ? num(b.total) : num(b.base);
  const st = D.settings.find(s => s.id === "y" + y) || {};
  const rev = r2(sales.reduce((t, b) => t + num(b.base), 0));
  const goods = r2(buys.filter(b => (b.kind || "สินค้า") === "สินค้า").reduce((t, b) => t + cost(b), 0));
  const os = num(st.openStock), cs = num(st.closeStock), cogs = r2(os + goods - cs);
  const ex = {}; buys.filter(b => (b.kind || "สินค้า") !== "สินค้า").forEach(b => ex[b.kind] = r2((ex[b.kind] || 0) + cost(b)));
  const lineEx = r2((D.inbox || []).filter(x => x.type === "expense" && x.status !== "ไม่ใช่บิล" && mk(String(x.at).slice(0, 10)).startsWith(y + "-")).reduce((t, x) => t + num(x.amount), 0));
  if (lineEx) ex["ค่าใช้จ่ายอื่น (จดทาง LINE ไม่มีบิล)"] = lineEx;
  const exT = r2(Object.values(ex).reduce((a, b) => a + b, 0));
  const half = r2(sales.filter(b => +b.month.slice(5) <= 6).reduce((t, b) => t + num(b.base), 0));
  const w = D.wht.filter(x => mk(x.date).startsWith(y + "-")); const wT = r2(w.reduce((t, x) => t + num(x.tax), 0));
  const net = r2(rev - cogs - exT);
  return {rev, goods, os, cs, cogs, gp: r2(rev - cogs), ex, exT, net, half, wT, w, tax: citTax(Math.max(0, net)), hasClose: st.closeStock !== undefined && st.closeStock !== ""};
}

/* ---------- home ---------- */
function renderHome() {
  const t = today(), cur = mk(t), keys = monthKeys().slice().sort();
  const open = keys.filter(k => k < cur && !filing(k) && due(k).efile >= t);
  const k = open[0] || cur, c = monthCalc(k), d = due(k);
  $("homeTitle").textContent = k < cur ? `ถึงเวลายื่น ภ.พ.30 เดือน ${mName(k)}` : `เดือน ${mName(k)} กำลังสะสมบิล`;
  $("homeSub").textContent = `ข้อมูลล่าสุดจาก Google Sheet · บิลในสมุด ${D.bills.length} ใบ`;
  $("form30").hidden = false;
  $("f30Month").textContent = "เดือน " + mName(k);
  const left = Math.ceil((new Date(d.efile) - new Date(t)) / 864e5);
  $("f30Due").textContent = k < cur ? `ยื่นออนไลน์ภายใน ${dTh(d.efile)} (อีก ${left} วัน)` : `ยื่นได้ตั้งแต่ 1 ${TH[(+k.slice(5)) % 12]} ถึง ${dTh(d.efile)}`;
  $("f30Due").classList.toggle("late", k < cur && left <= 3);
  $("f30l1").textContent = fm(c.sales); $("f30l5").textContent = fm(c.outVat);
  $("f30l6").textContent = fm(c.purch); $("f30l7").textContent = fm(c.inVat);
  $("f30l11t").textContent = c.pay >= 0 ? "ภาษีที่ต้องชำระ" : "ภาษีชำระเกิน (ยกไปเดือนหน้า)";
  $("f30l11").textContent = fm(Math.abs(c.pay));
  $("f30Note").textContent = `จากบิล ${c.count} ใบ` + (c.issues.length ? ` · มี ${c.issues.length} ใบที่ต้องตรวจก่อนยื่น` : " · ไม่มีบิลติดปัญหา");

  const todo = [];
  keys.filter(x => x < cur && !filing(x) && due(x).efile < t && monthCalc(x).count).forEach(x => todo.push([`ไม่มีข้อมูลการยื่น ภ.พ.30 ${mName(x)}`, "#vat", "เลยกำหนด"]));
  const unf = D.bills.filter(b => b.claimMonth === "ยังไม่ยื่น");
  if (unf.length) todo.push([`บิลขายยังไม่ได้ยื่น ${unf.length} ใบ`, "#bills", fm(unf.reduce((a, b) => a + num(b.vat), 0)) + " VAT"]);
  const nodate = D.bills.filter(b => b.type === "ขาย" && !b.date);
  if (nodate.length) todo.push([`บิลขายไม่ลงวันที่ ${nodate.length} ใบ`, "#bills", ""]);
  const newIn = (D.inbox || []).filter(x => x.status === "ใหม่" && x.file);
  if (newIn.length) todo.unshift([`บิลใหม่จาก LINE ${newIn.length} ใบ รอลงสมุด`, "#inbox", ""]);
  const bad = D.bills.filter(b => b.status === "ห้ามใช้" || b.status === "มีปัญหา");
  if (bad.length) todo.push([`บิลที่สถานะมีปัญหา/ห้ามใช้ ${bad.length} ใบ`, "#bills", ""]);
  $("todo").innerHTML = todo.map(([a, h, v]) => `<li><a href="${h}">${esc(a)}</a><span class="mono">${esc(v)}</span></li>`).join("") || `<li>ไม่มีเรื่องค้าง</li>`;

  const y = cur.slice(0,4), p = plCalc(y);
  $("yearKv").innerHTML = [["ยอดขาย (ก่อน VAT)", p.rev], ["ต้นทุนขาย", p.cogs], ["กำไรขั้นต้น", p.gp], ["ค่าใช้จ่าย", p.exT], ["กำไรสุทธิโดยประมาณ", p.net], ["ภาษีถูกหัก ณ ที่จ่าย", p.wT]]
    .map(([a, v]) => `<dt>${a}</dt><dd>${fm(v)}</dd>`).join("");
}

/* ---------- bill form ---------- */
$("b_kind").innerHTML = KINDS.map(k => `<option>${k}</option>`).join("");
const typeVal = () => document.querySelector("input[name=b_type]:checked").value;
function syncType() { document.querySelectorAll("#billForm .buyonly").forEach(e => e.hidden = typeVal() === "ขาย"); checkForm(); }
document.querySelectorAll("input[name=b_type]").forEach(r => r.addEventListener("change", syncType));
$("b_date").addEventListener("change", () => { if ($("b_date").value) $("b_month").value = mk($("b_date").value); });
$("b_fromTotal").addEventListener("click", () => { const t = num($("b_total").value); if (!t) return; const b = r2(t / 1.07); $("b_base").value = b.toFixed(2); $("b_vat").value = r2(t - b).toFixed(2); checkForm(); });
["b_base","b_vat","b_total","b_no","b_month"].forEach(id => $(id).addEventListener("input", checkForm));
$("b_base").addEventListener("change", () => { const b = num($("b_base").value); if (b && !$("b_vat").value) { $("b_vat").value = r2(b * 0.07).toFixed(2); $("b_total").value = r2(b + r2(b * 0.07)).toFixed(2); } checkForm(); });
function checkForm() {
  const b = num($("b_base").value), v = num($("b_vat").value), t = num($("b_total").value), msg = [];
  if (t && Math.abs(b + v - t) > 0.05) msg.push(`มูลค่า + VAT = ${fm(b + v)} ไม่ตรงกับยอดรวม`);
  if (v && Math.abs(b * 0.07 - v) > 1) msg.push(`VAT 7% ของมูลค่าควรเป็น ${fm(b * 0.07)}`);
  const no = $("b_no").value.trim(), id = $("b_id").value;
  const dup = no && D.bills.find(x => x.no === no && x.type === typeVal() && x.id !== id);
  if (dup) msg.push(`เลขบิลนี้มีในสมุดแล้ว (${mName(dup.month)})`);
  $("b_calc").textContent = msg.join(" · ") || (t ? "ยอดถูกต้อง" : "");
  $("b_calc").classList.toggle("bad", msg.length > 0);
}
function fillForm(b) {
  b = b || {};
  $("b_id").value = b.id || "";
  document.querySelector(`input[name=b_type][value="${b.type === "ขาย" ? "ขาย" : "ซื้อ"}"]`).checked = true;
  $("b_no").value = b.no || ""; $("b_date").value = b.date || ""; $("b_month").value = b.month || mk(today());
  $("b_party").value = b.party || ""; $("b_partyTax").value = b.partyTax || ""; $("b_desc").value = b.desc || "";
  $("b_base").value = b.id ? num(b.base).toFixed(2) : ""; $("b_vat").value = b.id ? num(b.vat).toFixed(2) : ""; $("b_total").value = b.id ? num(b.total).toFixed(2) : "";
  $("b_claim").value = b.claimMonth && b.claimMonth !== b.month ? b.claimMonth : "";
  $("b_kind").value = b.kind || "สินค้า"; $("b_status").value = b.status || "ปกติ"; $("b_note").value = b.note || "";
  $("b_vatClaim").checked = b.vatClaim !== false; $("b_photos").value = "";
  $("b_del").hidden = !b.id; $("b_save").textContent = b.id ? "บันทึกการแก้ไข" : "บันทึกลงสมุด";
  syncType();
}
$("b_reset").addEventListener("click", () => fillForm());
function shrink(file) {
  return new Promise((res, rej) => { const img = new Image(); img.onload = () => {
    const s = Math.min(1, 1600 / Math.max(img.width, img.height)), c = document.createElement("canvas");
    c.width = Math.round(img.width * s); c.height = Math.round(img.height * s); c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
    URL.revokeObjectURL(img.src); res(c.toDataURL("image/jpeg", 0.82).split(",")[1]); };
    img.onerror = () => rej(new Error("เปิดรูปไม่ได้")); img.src = URL.createObjectURL(file); });
}
$("billForm").addEventListener("submit", async e => {
  e.preventDefault();
  const id = $("b_id").value || newId("b"), old = D.bills.find(x => x.id === id) || {};
  const type = typeVal(), base = r2(num($("b_base").value)), vat = r2(num($("b_vat").value));
  const row = {...old, id, no: $("b_no").value.trim(), type, date: $("b_date").value, month: $("b_month").value.trim(),
    party: $("b_party").value.trim(), partyTax: $("b_partyTax").value.trim(), desc: $("b_desc").value.trim(),
    base, vat, total: r2(num($("b_total").value) || base + vat), claimMonth: $("b_claim").value.trim() || $("b_month").value.trim(),
    vatClaim: type === "ขาย" ? true : $("b_vatClaim").checked, kind: type === "ขาย" ? "" : $("b_kind").value,
    status: $("b_status").value, note: $("b_note").value.trim(), photos: old.photos || [], createdAt: old.createdAt || new Date().toISOString()};
  if (!isKey(row.month)) { $("b_calc").textContent = "ใส่เดือนภาษีแบบ 2569-12"; $("b_calc").classList.add("bad"); return; }
  const btn = $("b_save"); btn.disabled = true; btn.textContent = "กำลังบันทึก…";
  try {
    for (const f of $("b_photos").files) { const data = await shrink(f); const r = await api("photo", {name: `${row.no || id}-${f.name}`, data}); row.photos = [...row.photos, r.id]; }
    await put("bills", row);
    flash(`บันทึก ${row.no} ลงสมุดแล้ว`); fillForm();
  } catch (err) { flash("บันทึกไม่สำเร็จ: " + err.message, true); }
  finally { btn.disabled = false; btn.textContent = $("b_id").value ? "บันทึกการแก้ไข" : "บันทึกลงสมุด"; }
});
$("b_del").addEventListener("click", async () => {
  const id = $("b_id").value, b = D.bills.find(x => x.id === id); if (!b) return;
  if (!await confirmBox(`ลบบิล ${b.no} ออกจากสมุด? ข้อมูลในชีตจะหายไปด้วย`)) return;
  try { await del("bills", id); flash(`ลบ ${b.no} แล้ว`); fillForm(); location.hash = "#bills"; } catch (err) { flash(err.message, true); }
});

/* paste from Claude */
let pasted = [];
$("pasteBtn").addEventListener("click", () => {
  let arr; try { arr = JSON.parse($("pasteText").value.trim()); } catch (e) { $("pastePreview").innerHTML = `<p class="calc bad">อ่านข้อความไม่ได้ ต้องคัดลอกทั้งบล็อกที่ขึ้นต้นด้วย [ และจบด้วย ]</p>`; return; }
  pasted = (Array.isArray(arr) ? arr : [arr]).map(b => ({
    id: newId("b"), no: String(b.no || ""), type: b.type === "ขาย" ? "ขาย" : "ซื้อ", date: /^\d{4}-\d{2}-\d{2}$/.test(b.date || "") ? b.date : "",
    month: isKey(b.month) ? b.month : mk(b.date), party: String(b.party || ""), partyTax: String(b.partyTax || ""), desc: String(b.desc || ""),
    base: r2(num(b.base)), vat: r2(num(b.vat)), total: r2(num(b.total)), claimMonth: isKey(b.claimMonth) ? b.claimMonth : (isKey(b.month) ? b.month : mk(b.date)),
    vatClaim: b.vatClaim !== false, kind: b.type === "ขาย" ? "" : (KINDS.includes(b.kind) ? b.kind : "สินค้า"),
    status: ["ปกติ","มีปัญหา","ห้ามใช้"].includes(b.status) ? b.status : "ปกติ", note: String(b.note || ""), photos: [], createdAt: new Date().toISOString()}));
  renderPasted();
});
function renderPasted() {
  $("pastePreview").innerHTML = pasted.map((b, i) => {
    const off = Math.abs(b.base + b.vat - b.total) > 0.05, dup = D.bills.find(x => x.no === b.no && x.type === b.type);
    return `<div class="pv"><div><b class="mono">${esc(b.no)}</b> · ${esc(b.type)} · ${dTh(b.date) || "ไม่ลงวันที่"} · เดือนภาษี ${esc(mName(b.month))}</div>
    <div>${esc(b.party)}${b.desc ? " — " + esc(b.desc) : ""}</div>
    <div class="mono">มูลค่า ${fm(b.base)} + VAT ${fm(b.vat)} = ${fm(b.total)}</div>
    ${b.note ? `<div class="calc">${esc(b.note)}</div>` : ""}${off ? `<div class="calc bad">ยอดรวมไม่ตรง</div>` : ""}${dup ? `<div class="calc bad">เลขบิลนี้มีในสมุดแล้ว</div>` : ""}
    <div class="actions"><button type="button" data-p="save" data-i="${i}">บันทึก</button><button type="button" class="quiet" data-p="edit" data-i="${i}">แก้ในฟอร์ม</button><button type="button" class="quiet" data-p="drop" data-i="${i}">ข้าม</button></div></div>`;
  }).join("") || (pasted.length === 0 && $("pasteText").value ? `<p class="calc">บันทึกครบแล้ว</p>` : "");
}
$("pastePreview").addEventListener("click", async e => {
  const act = e.target.dataset.p; if (!act) return; const i = +e.target.dataset.i, b = pasted[i];
  if (act === "drop") { pasted.splice(i, 1); renderPasted(); return; }
  if (act === "edit") { pasted.splice(i, 1); renderPasted(); fillForm({...b, id: ""}); $("b_base").value = b.base.toFixed(2); $("b_vat").value = b.vat.toFixed(2); $("b_total").value = b.total.toFixed(2); checkForm(); $("billForm").scrollIntoView({behavior: "smooth"}); return; }
  e.target.disabled = true;
  try { await put("bills", b); pasted.splice(i, 1); renderPasted(); flash(`บันทึก ${b.no} แล้ว`); } catch (err) { e.target.disabled = false; flash(err.message, true); }
});

/* ---------- register ---------- */
function fillSelects() {
  const keys = monthKeys(), c = $("fMonth").value;
  $("fMonth").innerHTML = `<option value="">ทุกเดือน</option>` + keys.map(k => `<option value="${k}">${mName(k)}</option>`).join(""); $("fMonth").value = c;
  ["plYear","exYear"].forEach(id => { const v = $(id).value; $(id).innerHTML = years().map(y => `<option>${y}</option>`).join(""); if (v) $(id).value = v; });
  $("partyList").innerHTML = [...new Set(D.bills.map(b => b.party).filter(Boolean))].sort().map(p => `<option value="${esc(p)}">`).join("");
}
function renderBills() {
  const m = $("fMonth").value, t = $("fType").value, s = $("fStatus").value, q = $("fText").value.trim().toLowerCase();
  const rows = D.bills.filter(b => (!m || b.month === m || claimOf(b) === m) && (!t || b.type === t) && (!s || (b.status || "ปกติ") === s) && (!q || `${b.no} ${b.party}`.toLowerCase().includes(q)))
    .sort((a, b) => `${b.month}${b.date}`.localeCompare(`${a.month}${a.date}`));
  const sum = f => rows.reduce((x, b) => x + num(b[f]), 0);
  $("billsSub").textContent = `${D.bills.length} ใบในสมุด · แสดง ${rows.length} ใบ`;
  $("billsTbl").tBodies[0].innerHTML = rows.map(b => {
    const st = b.status || "ปกติ", flag = st === "ห้ามใช้" ? "bad" : st === "มีปัญหา" ? "warn" : "";
    const pics = (b.photos || []).map((p, j) => ` <a href="https://drive.google.com/file/d/${encodeURIComponent(p)}/view" target="_blank" rel="noopener">รูป${j + 1}</a>`).join("");
    return `<tr title="${esc(b.note)}"><td>${dTh(b.date) || `<span class="who">ไม่ลงวันที่</span>`}<span class="who">${esc(mName(b.month))}</span></td>
    <td><span class="doc">${esc(b.no)}</span><span class="who">${b.type === "ขาย" ? "ขาย" : "ซื้อ" + (b.kind && b.kind !== "สินค้า" ? " · " + esc(b.kind) : "")}${flag ? `<span class="flag ${flag}">${st}</span>` : ""}</span>${pics}</td>
    <td>${esc(b.party)}${b.note ? `<span class="who">${esc(b.note)}</span>` : ""}</td>
    <td class="n">${fm(b.base)}</td><td class="n">${fm(b.vat)}${b.type === "ซื้อ" && b.vatClaim === false ? `<span class="who">ใช้ไม่ได้</span>` : ""}</td><td class="n">${fm(b.total)}</td>
    <td>${b.claimMonth === "ยังไม่ยื่น" ? `<span class="flag bad">ยังไม่ยื่น</span>` : esc(mName(claimOf(b)))}</td>
    <td><button type="button" class="quiet" data-edit="${esc(b.id)}">แก้ไข</button></td></tr>`;
  }).join("") || `<tr><td colspan="8">ไม่มีบิลตามที่เลือก</td></tr>`;
  $("billsTbl").tFoot.innerHTML = rows.length ? `<tr><td colspan="3">รวม ${rows.length} ใบ</td><td class="n">${fm(sum("base"))}</td><td class="n">${fm(sum("vat"))}</td><td class="n">${fm(sum("total"))}</td><td colspan="2"></td></tr>` : "";
}
["fMonth","fType","fStatus","fText"].forEach(id => $(id).addEventListener("input", renderBills));
$("billsTbl").addEventListener("click", e => { const id = e.target.dataset.edit; if (!id) return; fillForm(D.bills.find(b => b.id === id)); location.hash = "#add"; });

/* ---------- VAT ---------- */
function renderVat() {
  const t = today(), cur = mk(t);
  $("vatTbl").tBodies[0].innerHTML = monthKeys().map(k => {
    const c = monthCalc(k), f = filing(k), d = due(k);
    let st = "";
    if (f) st = f.late ? `<span class="flag warn">ยื่นช้า</span>` : `<span class="flag ok">ยื่นแล้ว</span>`;
    else if (k >= cur) st = `<span class="who">ยังไม่ถึงกำหนด</span>`;
    else if (d.efile >= t) st = `<span class="flag warn">ยื่นภายใน ${dTh(d.efile)}</span>`;
    else st = `<span class="flag bad">ไม่มีข้อมูลการยื่น</span>`;
    const diff = f && Math.abs(num(f.pay) - c.pay) > 0.05;
    return `<tr><td>${mName(k)}${st}${c.issues.length ? `<span class="who">บิลต้องตรวจ ${c.issues.length} ใบ</span>` : ""}</td>
    <td class="n">${fm(c.outVat)}</td><td class="n">${fm(c.inVat)}</td><td class="n${c.pay < 0 ? " neg" : ""}">${fm(c.pay)}</td>
    <td class="n${diff ? " neg" : ""}">${f ? fm(f.pay) : "–"}</td><td class="n">${f ? fm(num(f.penalty) + num(f.fine)) : "–"}</td><td>${f ? dTh(f.date) : "–"} ${pdfLinks(docsOf("ภ.พ.30", k))}</td>
    <td><button type="button" class="quiet" data-file="${k}">${f ? "ดู/แก้" : "บันทึกการยื่น"}</button></td></tr>`;
  }).join("");
}
let fileKey = "";
$("vatTbl").addEventListener("click", e => {
  const k = e.target.dataset.file; if (!k) return; fileKey = k;
  const c = monthCalc(k), f = filing(k) || {};
  $("fileTitle").textContent = `บันทึกการยื่น ภ.พ.30 เดือน ${mName(k)}`;
  $("fileCalc").textContent = `ตามบิล: ยอดขาย ${fm(c.sales)} · ภาษีขาย ${fm(c.outVat)} · ยอดซื้อ ${fm(c.purch)} · ภาษีซื้อ ${fm(c.inVat)} · สุทธิ ${fm(c.pay)}`;
  const v = (x, y) => f[x] !== undefined && f[x] !== "" ? f[x] : y;
  $("g_sales").value = fm(v("sales", c.sales)); $("g_outVat").value = fm(v("outVat", c.outVat)); $("g_purch").value = fm(v("purch", c.purch)); $("g_inVat").value = fm(v("inVat", c.inVat));
  $("g_penalty").value = fm(v("penalty", 0)); $("g_fine").value = fm(v("fine", 0)); $("g_date").value = v("date", today()); $("g_ref").value = v("ref", ""); $("g_late").checked = !!f.late;
  $("g_pdf").value = ""; const have = docsOf("ภ.พ.30", k); $("g_pdfHave").innerHTML = have.length ? "แนบไว้แล้ว: " + pdfLinks(have) : "ยังไม่ได้แนบแบบ";
  $("g_qr").value = ""; $("g_rcpt").value = ""; $("g_paid").checked = !!f.paid;
  $("g_qrHave").innerHTML = (f.qr ? `มี QR แล้ว: <a class="pdf" href="${driveUrl(f.qr)}" target="_blank" rel="noopener">ดู QR</a> ` : "ยังไม่มี QR ชำระเงิน ") + (f.sentAt ? `· ส่งทาง LINE แล้ว ${esc(f.sentAt)}` : "");
  $("g_notify").hidden = !filing(k);
  $("g_del").hidden = !filing(k); $("fileForm").hidden = false; $("fileForm").scrollIntoView({behavior: "smooth"});
});
$("g_close").addEventListener("click", () => $("fileForm").hidden = true);
$("g_notify").addEventListener("click", async () => {
  const f = filing(fileKey); if (!f) return;
  const who = (D.lineusers || []).filter(u => u.notify === true).map(u => u.name).join(", ") || "ยังไม่มีผู้รับ";
  if (!await confirmBox(`ส่งสรุป ภ.พ.30 เดือน ${mName(fileKey)} ${f.qr && !f.paid ? "พร้อม QR ชำระเงิน " : ""}ทาง LINE ถึง: ${who}?`)) return;
  const b = $("g_notify"); b.disabled = true; b.textContent = "กำลังส่ง…";
  try { const r = await api("notify", {id: fileKey}); flash(`ส่งทาง LINE แล้ว ${r.sent} คน`); D = await api("all"); D.docs ||= []; D.inbox ||= []; D.lineusers ||= []; renderAll(); }
  catch (err) { flash(err.message, true); } finally { b.disabled = false; b.textContent = "ส่งให้เจ้าของทาง LINE"; }
});
$("fileForm").addEventListener("submit", async e => {
  e.preventDefault();
  const row = {...(filing(fileKey) || {}), id: fileKey, paid: $("g_paid").checked, sales: r2(num($("g_sales").value)), outVat: r2(num($("g_outVat").value)), purch: r2(num($("g_purch").value)), inVat: r2(num($("g_inVat").value)),
    penalty: r2(num($("g_penalty").value)), fine: r2(num($("g_fine").value)), date: $("g_date").value, ref: $("g_ref").value.trim(), late: $("g_late").checked};
  row.pay = r2(row.outVat - row.inVat);
  const btn = e.target.querySelector("button[type=submit]"); btn.disabled = true;
  try {
    const f = $("g_pdf").files[0];
    if (f) { btn.textContent = "กำลังอัปโหลดแบบ…"; await savePdfDoc(f, "ภ.พ.30", fileKey, row.ref, row.date); }
    const q = $("g_qr").files[0];
    if (q) { btn.textContent = "กำลังอัปโหลด QR…"; const r = await api("qr", {name: `QR-ภพ30-${fileKey}`, data: await shrink(q), period: fileKey}); row.qr = r.id; }
    const rc = $("g_rcpt").files[0];
    if (rc) { btn.textContent = "กำลังอัปโหลดใบเสร็จ…"; const isPdf = rc.type === "application/pdf" || /\.pdf$/i.test(rc.name);
      const r = await api("doc", {name: `ใบเสร็จ-ภพ30-${fileKey}`, data: isPdf ? await readPdf(rc) : await shrink(rc), mime: isPdf ? "application/pdf" : "image/jpeg", kind: "ภ.พ.30", period: fileKey});
      await put("docs", {id: newId("d"), kind: "ภ.พ.30", period: fileKey, ref: row.ref, date: row.date, file: r.id, note: "ใบเสร็จ"}); }
    await put("filings", row); $("fileForm").hidden = true; flash(`บันทึกการยื่นเดือน ${mName(fileKey)}แล้ว`);
  } catch (err) { flash(err.message, true); }
  finally { btn.disabled = false; btn.textContent = "บันทึกการยื่น"; }
});
$("g_del").addEventListener("click", async () => { if (await confirmBox(`ลบข้อมูลการยื่นเดือน ${mName(fileKey)}?`)) { try { await del("filings", fileKey); $("fileForm").hidden = true; } catch (err) { flash(err.message, true); } } });

/* ---------- บิลเข้าจาก LINE ---------- */
function renderInbox() {
  const all = $("inboxAll").checked, list = [...(D.inbox || [])].sort((x, y) => String(y.at).localeCompare(String(x.at)));
  const show = list.filter(x => all || x.status === "ใหม่");
  const nNew = list.filter(x => x.status === "ใหม่" && x.file).length;
  $("inboxCount").textContent = nNew ? `ใหม่ ${nNew} ใบ` : "";
  let lastM = "";
  $("inboxList").innerHTML = show.map(x => {
    const mKey = mk(String(x.at).slice(0, 10)), head = mKey !== lastM ? `<li class="mhead">ได้รับเดือน ${mName(mKey)} · ${show.filter(y => mk(String(y.at).slice(0, 10)) === mKey).length} รายการ</li>` : "";
    lastM = mKey;
    const pic = x.file ? (x.type === "image"
      ? `<a href="${driveUrl(x.file)}" target="_blank" rel="noopener"><img loading="lazy" src="https://drive.google.com/thumbnail?id=${encodeURIComponent(x.file)}&sz=w400" alt="รูปบิล"></a>`
      : `<a class="pdf" href="${driveUrl(x.file)}" target="_blank" rel="noopener">เปิดไฟล์</a>`)
      : x.type === "expense" || x.type === "income" ? `<span class="memo ${x.type}"><b>${x.type === "expense" ? "รายจ่าย" : "เงินเข้า"} ${fm(x.amount)}</b><br>${esc(x.text)}</span>`
      : `<span class="memo">“${esc(x.text)}”</span>`;
    const done = x.status !== "ใหม่";
    return head + `<li class="${done ? "done" : ""}">${pic}<div class="meta"><span class="mono">${esc(String(x.at).slice(5).replace("-", "/"))}</span> ${esc(x.from || "")}
      ${done ? `<span class="flag ok">${esc(x.status)}</span>` : ""}</div>
      <div class="acts">${done ? `<button type="button" class="quiet" data-in="${esc(x.id)}" data-st="ใหม่">ย้อนกลับ</button>`
        : `<button type="button" data-in="${esc(x.id)}" data-st="ลงแล้ว">ลงแล้ว</button><button type="button" class="quiet" data-in="${esc(x.id)}" data-st="ไม่ใช่บิล">ไม่ใช่บิล</button>`}</div></li>`;
  }).join("") || `<li class="empty">${all ? "ยังไม่มีอะไรส่งเข้ามา" : "ไม่มีบิลค้าง 🎉"}</li>`;
}
$("inboxAll").addEventListener("input", renderInbox);
function renderLineUsers() {
  $("lineUsers").innerHTML = (D.lineusers || []).map(u => `<label class="check"><input type="checkbox" data-lu="${esc(u.id)}" ${u.notify === true ? "checked" : ""}> ${esc(u.name || "ไม่ทราบชื่อ")} <span class="who">ล่าสุด ${esc(String(u.last || "").slice(0, 10))}</span></label>`).join("")
    || `<span class="who">ยังไม่มีใครแอด LINE "ทำบัญชี"</span>`;
}
$("lineUsers").addEventListener("input", async e => { const id = e.target.dataset.lu; const u = (D.lineusers || []).find(x => x.id === id); if (!u) return;
  try { await put("lineusers", {...u, notify: e.target.checked}); } catch (err) { flash(err.message, true); } });
$("inboxList").addEventListener("click", async e => {
  const id = e.target.dataset.in, st = e.target.dataset.st; if (!id) return;
  const x = (D.inbox || []).find(r => r.id === id); if (!x) return;
  try { await put("inbox", {...x, status: st}); } catch (err) { flash(err.message, true); }
});

/* ---------- แฟ้มแบบที่ยื่นแล้ว ---------- */
const periodName = d => d.kind === "ภ.พ.30" ? mName(d.period) : (d.period ? "ปี " + d.period : "–");
function renderDocs() {
  const list = [...(D.docs || [])].sort((a, b) => (b.period || "").localeCompare(a.period || "") || a.kind.localeCompare(b.kind));
  $("docTbl").tBodies[0].innerHTML = list.map(d => `<tr><td>${esc(d.kind)}${d.note && d.note !== "แบบ" ? ` <span class="who">${esc(d.note)}</span>` : ""}</td><td>${esc(periodName(d))}</td><td class="mono">${esc(d.ref)}</td><td>${dTh(d.date)}</td>
    <td>${d.file ? `<a class="pdf" href="${driveUrl(d.file)}" target="_blank" rel="noopener">เปิด PDF</a>` : "–"}</td><td><button type="button" class="danger" data-doc="${esc(d.id)}">ลบ</button></td></tr>`).join("")
    || `<tr><td colspan="6">ยังไม่มีแบบในแฟ้ม</td></tr>`;
}
$("d_kind").innerHTML = DOC_KINDS.map(k => `<option>${k}</option>`).join("");
$("d_kind").addEventListener("input", () => { $("d_period").placeholder = $("d_kind").value === "ภ.พ.30" ? "2569-12" : "2569"; });
$("docForm").addEventListener("submit", async e => {
  e.preventDefault(); const kind = $("d_kind").value, period = $("d_period").value.trim(), f = $("d_file").files[0];
  if (kind === "ภ.พ.30" ? !isKey(period) : !/^\d{4}$/.test(period)) { flash(kind === "ภ.พ.30" ? "ใส่เดือนภาษีแบบ 2569-12" : "ใส่ปีภาษีแบบ 2569", true); return; }
  if (!f) { flash("เลือกไฟล์ PDF ก่อน", true); return; }
  const btn = e.target.querySelector("button[type=submit]"); btn.disabled = true; btn.textContent = "กำลังอัปโหลด…";
  try { await savePdfDoc(f, kind, period, $("d_ref").value.trim(), $("d_date").value); e.target.reset(); flash(`เก็บ ${kind} ${period} เข้าแฟ้มแล้ว`); }
  catch (err) { flash(err.message, true); } finally { btn.disabled = false; btn.textContent = "เก็บเข้าแฟ้ม"; }
});
$("docTbl").addEventListener("click", async e => { const id = e.target.dataset.doc; const d = (D.docs || []).find(x => x.id === id);
  if (d && await confirmBox(`เอา ${d.kind} ${periodName(d)} ออกจากแฟ้ม? (ไฟล์ใน Google Drive ยังอยู่)`)) { try { await del("docs", id); } catch (err) { flash(err.message, true); } } });

/* ---------- P&L ---------- */
function renderPL() {
  const y = $("plYear").value || years()[0]; if (!y) return; const c = plCalc(y);
  const r = (a, v, cls = "") => `<tr class="${cls}"><td>${a}</td><td class="${v < 0 ? "neg" : ""}">${v < 0 ? "(" + fm(-v) + ")" : fm(v)}</td></tr>`;
  $("plTbl").innerHTML = r("รายได้จากการขาย", c.rev) + r("สินค้าคงเหลือต้นปี", c.os, "ind") + r("บวก ซื้อสินค้า", c.goods, "ind") + r("หัก สินค้าคงเหลือปลายปี", -c.cs, "ind")
    + r("ต้นทุนขาย", c.cogs, "sub") + r("กำไรขั้นต้น", c.gp, "sub")
    + Object.entries(c.ex).map(([k, v]) => r(esc(k), v, "ind")).join("") + r("รวมค่าใช้จ่ายในการขายและบริหาร", c.exT, "sub") + r("กำไรสุทธิ", c.net, "net");
  $("taxTbl").innerHTML = r("กำไรสุทธิทั้งปี", c.net) + r("ภาษีเงินได้ตามอัตรา SME", c.tax) + r("หัก ภาษีถูกหัก ณ ที่จ่าย", -c.wT) + r("ภ.ง.ด.50 ต้องชำระเพิ่ม", Math.max(0, r2(c.tax - c.wT)), "net")
    + r("ยอดขาย ม.ค.–มิ.ย. (ดูประกอบ ภ.ง.ด.51)", c.half);
  const st = D.settings.find(s => s.id === "y" + y) || {};
  $("s_open").value = st.openStock !== undefined && st.openStock !== "" ? fm(st.openStock) : ""; $("s_close").value = st.closeStock !== undefined && st.closeStock !== "" ? fm(st.closeStock) : "";
  $("whtTbl").tBodies[0].innerHTML = c.w.map(x => `<tr><td>${dTh(x.date)}</td><td>${esc(x.payer)}</td><td class="n">${fm(x.base)}</td><td class="n">${fm(x.tax)}</td><td><button type="button" class="danger" data-w="${esc(x.id)}">ลบ</button></td></tr>`).join("") || `<tr><td colspan="5">ยังไม่มี</td></tr>`;
}
$("plYear").addEventListener("input", renderPL);
$("s_save").addEventListener("click", async () => { const y = $("plYear").value; try { await put("settings", {id: "y" + y, openStock: r2(num($("s_open").value)), closeStock: $("s_close").value.trim() === "" ? "" : r2(num($("s_close").value))}); flash("บันทึกยอดสต็อกแล้ว"); } catch (err) { flash(err.message, true); } });
$("whtForm").addEventListener("submit", async e => { e.preventDefault(); const row = {id: newId("w"), date: $("w_date").value, payer: $("w_payer").value.trim(), base: r2(num($("w_base").value)), tax: r2(num($("w_tax").value))};
  try { await put("wht", row); e.target.reset(); flash("เพิ่ม 50 ทวิ แล้ว"); } catch (err) { flash(err.message, true); } });
$("whtTbl").addEventListener("click", async e => { const id = e.target.dataset.w; if (id && await confirmBox("ลบรายการ 50 ทวิ นี้?")) { try { await del("wht", id); } catch (err) { flash(err.message, true); } } });

/* ---------- export ---------- */
$("exBtn").addEventListener("click", () => {
  if (!window.XLSX) { flash("โหลดตัวสร้างไฟล์ Excel ไม่สำเร็จ ลองรีเฟรชหน้า", true); return; }
  const y = $("exYear").value, inY = b => (b.month || "").startsWith(y + "-"), wb = XLSX.utils.book_new();
  const reg = D.bills.filter(inY).sort((a, b) => `${a.month}${a.date}`.localeCompare(`${b.month}${b.date}`)).map(b => ({"วันที่": dTh(b.date), "เดือนภาษี": b.month, "เลขที่": b.no, "ประเภท": b.type, "คู่ค้า": b.party, "เลขผู้เสียภาษี": b.partyTax, "รายการ": b.desc, "หมวด": b.kind, "มูลค่า": num(b.base), "VAT": num(b.vat), "รวม": num(b.total), "ใช้ภาษีซื้อได้": b.type === "ซื้อ" ? (b.vatClaim === false ? "ไม่ได้" : "ได้") : "", "ยื่นในแบบ": claimOf(b), "สถานะ": b.status, "หมายเหตุ": b.note}));
  const vat = monthKeys().filter(k => k.startsWith(y + "-")).sort().map(k => { const c = monthCalc(k), f = filing(k) || {}; return {"เดือน": k, "ภาษีขาย (บิล)": c.outVat, "ภาษีซื้อ (บิล)": c.inVat, "สุทธิ (บิล)": c.pay, "ยอดขายที่ยื่น": f.sales ?? "", "ภาษีขายที่ยื่น": f.outVat ?? "", "ยอดซื้อที่ยื่น": f.purch ?? "", "ภาษีซื้อที่ยื่น": f.inVat ?? "", "ชำระ": f.pay ?? "", "เงินเพิ่ม+เบี้ยปรับ": f.penalty ?? "", "ค่าปรับอาญา": f.fine ?? "", "วันที่ยื่น": dTh(f.date), "อ้างอิง": f.ref ?? ""}; });
  const c = plCalc(y), pl = [["รายการ","จำนวนเงิน"],["รายได้จากการขาย",c.rev],["สินค้าคงเหลือต้นปี",c.os],["ซื้อสินค้า",c.goods],["สินค้าคงเหลือปลายปี",c.cs],["ต้นทุนขาย",c.cogs],["กำไรขั้นต้น",c.gp],...Object.entries(c.ex).map(([k, v]) => [k, v]),["รวมค่าใช้จ่าย",c.exT],["กำไรสุทธิ",c.net],["ภาษีถูกหัก ณ ที่จ่าย",c.wT]];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(reg), "ทะเบียนบิล");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(vat), "สรุป ภ.พ.30");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(pl), "กำไรขาดทุน");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(c.w.map(x => ({"วันที่": dTh(x.date), "ผู้จ่ายเงิน": x.payer, "ฐาน": num(x.base), "ภาษี": num(x.tax)}))), "50 ทวิ");
  XLSX.writeFile(wb, `บัญชี-พีพีสุราษฎร์-${y}.xlsx`);
});

/* ---------- settings ---------- */
function openSetup() { $("cfgUrl").value = cfg.url || DEFAULT_URL; $("cfgKey").value = cfg.key || ""; $("cfgMsg").textContent = ""; $("setup").showModal(); }
$("openSettings").addEventListener("click", openSetup);
$("cfgCancel").addEventListener("click", () => $("setup").close());
$("setupForm").addEventListener("submit", async e => {
  e.preventDefault();
  const old = cfg; cfg = {url: $("cfgUrl").value.trim(), key: $("cfgKey").value};
  $("cfgSave").disabled = true; $("cfgMsg").textContent = "กำลังทดสอบ…"; $("cfgMsg").classList.remove("bad");
  try { D = await api("all"); D.docs ||= []; D.inbox ||= []; D.lineusers ||= []; try { localStorage.setItem(CFG_KEY, JSON.stringify(cfg)); } catch (err) {} $("setup").close(); renderAll(); flash("เชื่อมต่อแล้ว"); }
  catch (err) { cfg = old; $("cfgMsg").textContent = err.message; $("cfgMsg").classList.add("bad"); }
  finally { $("cfgSave").disabled = false; }
});

function renderAll() { fillSelects(); renderHome(); renderBills(); renderVat(); renderDocs(); renderInbox(); renderLineUsers(); renderPL(); }

route(); fillForm(); load();
})();
