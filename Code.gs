/**
 * บันทึกข้อมูลผลิต 2026 — ตัวเชื่อมระหว่างเว็บกับ Google Sheets
 * วิธีติดตั้ง (ทำครั้งเดียว):
 *   1) ในชีตนี้ เมนู ส่วนขยาย (Extensions) → Apps Script → ลบโค้ดเดิม วางไฟล์นี้ทั้งหมด → บันทึก
 *   2) ปุ่ม ทำให้ใช้งานได้ (Deploy) → การทำให้ใช้งานได้รายการใหม่ (New deployment) → ประเภท เว็บแอป (Web app)
 *        ดำเนินการในฐานะ (Execute as): ฉัน (Me)
 *        ผู้ที่มีสิทธิ์เข้าถึง (Who has access): ทุกคน (Anyone)
 *      → ทำให้ใช้งานได้ → อนุญาตสิทธิ์ → คัดลอก "URL ของเว็บแอป" ที่ลงท้ายด้วย /exec
 *   3) เปิด URL นั้นต่อท้ายด้วย ?action=ping ต้องเห็น "ok":true
 * แก้โค้ดภายหลัง: Deploy → Manage deployments → ✏️ → Version: New version → Deploy (URL เดิม)
 */

// รหัสทีม: เว้นว่าง = ไม่ต้องใช้รหัส (ใครมีลิงก์เว็บก็อ่าน/บันทึกได้) — ถ้าต้องการรหัสภายหลัง ใส่ตัวเลขแล้ว Deploy New version
const TEAM_CODE = '';

// ชีตที่เก็บข้อมูล (ใช้ได้ทั้งแบบผูกกับชีตและแบบแยก)
const SHEET_ID = '13wJJN5c90xYLt10zGNlWWzscQWLeVFwS5ilyioP5N0c';

const SCHEMA = {"so": {"tab": "SO", "fields": [["date", "วันที่ได้รับ PO"], ["soNo", "ใบสั่งผลิต (SO)"], ["customer", "ชื่อลูกค้า"], ["brand", "แบรนด์"], ["po", "PO"], ["standard", "มาตรฐาน"], ["contact", "ติดต่อ"], ["container", "ขนาดตู้"], ["dueText", "กำหนดส่ง"], ["dueDate", "วันส่ง (ประมาณ)"], ["confirmDate", "วันที่ Confirm ฝ่ายขาย"], ["status", "สถานะ"], ["note", "หมายเหตุ"], ["files", "ไฟล์แนบ (JSON)"]], "items": [["product", "รายการ"], ["kind", "ชนิด (ก๋วยเตี๋ยว/หมี่)"], ["packSize", "ขนาดบรรจุ"], ["outerBox", "กล่องนอก"], ["innerBox", "กล่องใน"], ["sachets", "ซอง"], ["sticker", "สติกเกอร์"], ["noodleKg", "เส้น (กก.)"], ["riceKg", "นึ่งข้าว (กก.)"], ["pots", "จำนวนหม้อ"], ["riceType", "ส่วนประกอบ"]]}, "steam": {"tab": "นึ่ง", "fields": [["date", "วันที่"], ["customer", "ลูกค้า"], ["po", "PO"], ["plan", "แผนผลิต"], ["actual", "ผลิตได้"], ["pots", "จำนวนหม้อ"], ["riceKg", "น้ำหนักข้าวที่ใช้ (กก.)"], ["riceLot", "Lot ข้าวที่ใช้"], ["noodleType", "ชนิดเส้น"], ["size", "ขนาดเส้น"], ["steamWaste", "ของเสียนึ่ง (กก.)"], ["dryWaste", "ของเสียอบ (กก.)"], ["water", "น้ำใช้ (หน่วย)"], ["boiler", "น้ำ Boiler (หน่วย)"], ["note", "หมายเหตุ"], ["tHead", "อุณหภูมิหัวนึ่ง (°C)"], ["tTail", "อุณหภูมิท้ายนึ่ง (°C)"], ["ccpDev", "การเบี่ยงเบน CCP 1B (ครั้ง)"]]}, "press": {"tab": "รีด", "fields": [["date", "วันที่"], ["lot", "Lot / วันที่ผลิต"], ["customer", "ลูกค้า"], ["po", "PO"], ["noodleType", "ชนิดเส้น"], ["size", "ขนาดเส้นที่รีด/คลี่"], ["batches", "จำนวนหม้อ/Batch"], ["cartColor", "ป้ายรถตากสี"], ["carts", "จำนวนรถตากเส้น"], ["wasteGood", "ของเสีย เศษดี (กก.)"], ["wasteFloor", "ของเสีย เศษพื้น (กก.)"], ["foldScrap", "เศษพับ (กก.)"], ["note", "หมายเหตุ"]]}, "cut": {"tab": "ตัด", "fields": [["date", "วันที่"], ["lot", "Lot / วันที่ผลิต"], ["customer", "ลูกค้า"], ["po", "PO"], ["noodleType", "ชนิดเส้น"], ["size", "ขนาดเส้นที่ตัด"], ["cartColor", "ป้ายรถตากสี"], ["carts", "จำนวนรถตากเส้น"], ["head", "เศษหัว (กก.)"], ["tail", "เศษหาง (กก.)"], ["floor", "เศษพื้น (กก.)"], ["outputKg", "น้ำหนักเส้นที่ได้ (กก.)"], ["note", "หมายเหตุ"], ["moistMax", "ความชื้นสูงสุด (%)"], ["moistMin", "ความชื้นต่ำสุด (%)"], ["ccp2bDev", "การเบี่ยงเบน CCP 2B (ครั้ง)"]]}, "inkjet": {"tab": "Inkjet", "fields": [["date", "วันที่"], ["customer", "ลูกค้า"], ["po", "PO"], ["product", "ผลิตภัณฑ์"], ["note", "หมายเหตุ"]], "items": [["lot", "Lot / วันที่ผลิต"], ["kg", "จำนวนเส้น (กก.)"], ["bagCode", "Inkjet (ซอง)"], ["cartonCode", "Inkjet (กล่อง)"], ["gross", "ซองสั่ง ไม่หัก%เสีย"], ["net", "ซองสั่ง หัก%เสีย"], ["cartons", "จำนวนกล่อง"]]}, "pack": {"tab": "แพ็ค", "fields": [["date", "วันที่"], ["customer", "ลูกค้า"], ["po", "PO"], ["noodleType", "ชนิดเส้น"], ["size", "ขนาดเส้น มม./ยาว"], ["scrapKg", "เศษเส้น (กก.)"], ["badBags", "ถุงเสีย (ซอง)"], ["prodLot", "Lot ผลิต"], ["yield", "Yield (%)"], ["note", "หมายเหตุ"]], "items": [["inkjetLot", "Lot Inkjet"], ["ordered", "ซองสั่งแพ็ค"], ["packed", "ซองที่แพ็คได้"], ["prodLot", "Lot ผลิต (ของ Lot Inkjet)"]]}};
const NUMERIC = ['moistMax','moistMin','ccp2bDev','tHead','tTail','ccpDev','outerBox','innerBox','sachets','noodleKg','pots','riceKg','steamWaste','dryWaste','water','boiler','batches','carts','wasteGood','wasteFloor','foldScrap',
  'head','tail','floor','kg','gross','net','cartons','ordered','packed','yield'];
const ORDERS_TAB = 'PO';
const ORDER_FIELDS = [['customer','ลูกค้า'],['so','SO'],['po','PO'],['product','สินค้า'],['pack','บรรจุ']];
const TZ = 'Asia/Bangkok';
const VER = 3.5; // v3.4: ไลน์ตัดเพิ่มความชื้น + CCP 2B · v3.5: ไลน์นึ่งอุณหภูมิหัว/ท้ายนึ่งอย่างละ 1 ช่อง + CCP 1B

/* ---------- HTTP ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  return handle_(p.action || 'ping', p, null);
}
function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return out_({ ok: false, error: 'ข้อมูลที่ส่งมาไม่ใช่ JSON' }); }
  return handle_(body.action, body, body);
}
function handle_(action, p, body) {
  try {
    if (TEAM_CODE && String(p.code || '') !== String(TEAM_CODE)) return out_({ ok: false, error: 'รหัสทีมไม่ถูกต้อง', auth: false });
    const ss = book_();
    if (action === 'ping') return out_({ ok: true, ver: VER, sheet: ss.getName(), url: ss.getUrl(), counts: counts_(ss), time: new Date().toISOString() });
    if (action === 'all') return out_({ ok: true, ver: VER, data: readAll_(ss), time: new Date().toISOString() });
    if (action === 'upload') return out_({ ok: true, file: upload_(ss, body || {}) });
    if (action === 'extract') return out_({ ok: true, text: extract_((body || p).id) });
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      if (action === 'upsert') { upsert_(ss, body.line, body.record); return out_({ ok: true, id: body.record.id }); }
      if (action === 'delete') { remove_(ss, body.line, body.id); return out_({ ok: true }); }
      if (action === 'orders') { writeOrders_(ss, body.orders || []); return out_({ ok: true }); }
      if (action === 'replaceAll') { replaceAll_(ss, body.data || {}); return out_({ ok: true, counts: counts_(ss) }); }
    } finally { lock.releaseLock(); }
    return out_({ ok: false, error: 'ไม่รู้จักคำสั่ง ' + action });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function book_() {
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (!ss && SHEET_ID) ss = SpreadsheetApp.openById(SHEET_ID);
  if (!ss) throw new Error('เปิดชีตไม่ได้ ตรวจ SHEET_ID ใน Code.gs');
  return ss;
}

/* ---------- โครงชีต ---------- */
function headers_(line) {
  const s = SCHEMA[line];
  return ['id', 'แก้ไขล่าสุด'].concat(s.items ? ['ลำดับ'] : [], s.fields.map(f => f[1]), s.items ? s.items.map(f => f[1]) : []);
}
function keys_(line) {
  const s = SCHEMA[line];
  return ['id', 'updatedAt'].concat(s.items ? ['_i'] : [], s.fields.map(f => f[0]), s.items ? s.items.map(f => '_' + f[0]) : []);
}
function sheet_(ss, line) {
  const name = line === 'orders' ? ORDERS_TAB : SCHEMA[line].tab;
  let sh = ss.getSheetByName(name);
  const hdr = line === 'orders' ? ORDER_FIELDS.map(f => f[1]) : headers_(line);
  if (!sh) sh = ss.insertSheet(name);
  const cur = sh.getRange(1, 1, 1, hdr.length).getValues()[0];
  if (cur.join('|') !== hdr.join('|')) {
    sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold').setBackground('#E9EDEF');
    sh.setFrozenRows(1);
    // ล้างหัวคอลัมน์เก่าที่เกินมา (เช่น อุณหภูมิต่ำสุด/สูงสุดของ v3.3–3.4) — เฉพาะเมื่อคอลัมน์นั้นไม่มีข้อมูล
    const last = sh.getLastColumn(), rows = sh.getLastRow();
    for (let c = last; c > hdr.length; c--) {
      const empty = rows < 2 || sh.getRange(2, c, rows - 1, 1).getValues().every(v => v[0] === '');
      if (empty) sh.getRange(1, c).clearContent().setBackground(null); else break;
    }
  }
  const props = PropertiesService.getScriptProperties(), flag = 'fmt3_' + name;
  if (!props.getProperty(flag)) { fmt_(sh, line, 2, sh.getMaxRows() - 1); props.setProperty(flag, '1'); }
  return sh;
}
// คอลัมน์ข้อความ = รูปแบบข้อความธรรมดา (กันวันที่/PO ถูกแปลงเป็นตัวเลขหรือวันที่)
function fmt_(sh, line, start, count) {
  if (count < 1) return;
  if (line === 'orders') { sh.getRange(start, 1, count, ORDER_FIELDS.length).setNumberFormat('@'); return; }
  keys_(line).forEach((k, i) => {
    const kk = k.replace(/^_/, '');
    if (NUMERIC.indexOf(kk) < 0 && k !== '_i') sh.getRange(start, i + 1, count, 1).setNumberFormat('@');
  });
}
// ขยายแถวให้พอเขียน
function room_(sh, line, need) {
  const max = sh.getMaxRows(), last = sh.getLastRow();
  if (last + need > max) { const add = last + need - max + 200; sh.insertRowsAfter(max, add); fmt_(sh, line, max + 1, add); }
}
function cellOut_(v, k) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') return JSON.stringify(v);
  if (NUMERIC.indexOf(k.replace(/^_/, '')) >= 0) { if (v === '') return ''; const n = Number(v); return isFinite(n) ? n : String(v); }
  return String(v);
}
function cellIn_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return v;
}
function rowsOf_(line, r) {
  const ks = keys_(line), s = SCHEMA[line];
  const base = Object.assign({}, r, { updatedAt: r.updatedAt || new Date().toISOString() });
  if (!s.items) return [ks.map(k => cellOut_(base[k], k))];
  const items = (r.items && r.items.length) ? r.items : [{}];
  return items.map((it, i) => ks.map(k => k === '_i' ? i + 1 : k.charAt(0) === '_' ? cellOut_(it[k.slice(1)], k) : cellOut_(base[k], k)));
}

/* ---------- อ่าน ---------- */
function readLine_(ss, line) {
  const sh = sheet_(ss, line), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const ks = keys_(line), vals = sh.getRange(2, 1, n, ks.length).getValues(), s = SCHEMA[line];
  const map = {}, order = [];
  vals.forEach(row => {
    const id = String(row[0] || ''); if (!id) return;
    let r = map[id];
    if (!r) { r = map[id] = { id: id }; order.push(id); if (s.items) r.items = []; }
    const it = {};
    ks.forEach((k, i) => {
      if (k === 'id' || k === '_i') return;
      const v = cellIn_(row[i]); if (v === '' || v === null) return;
      if (k.charAt(0) === '_') it[k.slice(1)] = v; else if (r[k] === undefined) r[k] = v;
    });
    if (s.items && Object.keys(it).length) r.items.push(it);
  });
  return order.map(id => map[id]);
}
function readAll_(ss) {
  const d = {};
  Object.keys(SCHEMA).forEach(l => d[l] = readLine_(ss, l));
  d.orders = readOrders_(ss);
  return d;
}
function readOrders_(ss) {
  const sh = sheet_(ss, 'orders'), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const vals = sh.getRange(2, 1, n, ORDER_FIELDS.length).getValues(), map = {}, list = [];
  vals.forEach(r => {
    const [customer, so, po, product, pack] = r.map(v => String(cellIn_(v) || ''));
    if (!customer && !po) return;
    const key = customer + '|' + so + '|' + po;
    if (!map[key]) { map[key] = { customer: customer, so: so, po: po, items: [] }; list.push(map[key]); }
    if (product) map[key].items.push({ product: product, pack: pack });
  });
  return list;
}
function counts_(ss) {
  const c = {};
  Object.keys(SCHEMA).forEach(l => { const sh = ss.getSheetByName(SCHEMA[l].tab); c[l] = sh ? uniqIds_(sh) : 0; });
  const o = ss.getSheetByName(ORDERS_TAB); c.orders = o ? Math.max(o.getLastRow() - 1, 0) : 0;
  return c;
}
function uniqIds_(sh) {
  const n = sh.getLastRow() - 1; if (n < 1) return 0;
  const seen = {}; sh.getRange(2, 1, n, 1).getValues().forEach(r => { if (r[0]) seen[r[0]] = 1; });
  return Object.keys(seen).length;
}

/* ---------- เขียน ---------- */
function rowIndexes_(sh, id) {
  const n = sh.getLastRow() - 1; if (n < 1) return [];
  const ids = sh.getRange(2, 1, n, 1).getValues(), out = [];
  ids.forEach((r, i) => { if (String(r[0]) === String(id)) out.push(i + 2); });
  return out;
}
function upsert_(ss, line, r) {
  if (!SCHEMA[line]) throw new Error('ไม่รู้จักไลน์ ' + line);
  if (!r || !r.id) throw new Error('ไม่มี id');
  const sh = sheet_(ss, line), rows = rowsOf_(line, r), idx = rowIndexes_(sh, r.id);
  if (!SCHEMA[line].items && idx.length === 1) { sh.getRange(idx[0], 1, 1, rows[0].length).setValues(rows); return; }
  for (let i = idx.length - 1; i >= 0; i--) sh.deleteRow(idx[i]);
  room_(sh, line, rows.length);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}
function remove_(ss, line, id) {
  const sh = sheet_(ss, line), idx = rowIndexes_(sh, id);
  for (let i = idx.length - 1; i >= 0; i--) sh.deleteRow(idx[i]);
}
function writeOrders_(ss, orders) {
  const sh = sheet_(ss, 'orders');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, ORDER_FIELDS.length).clearContent();
  const rows = [];
  orders.forEach(o => (o.items && o.items.length ? o.items : [{}]).forEach(it => rows.push([o.customer || '', o.so || '', String(o.po || ''), it.product || '', it.pack || ''])));
  room_(sh, 'orders', rows.length);
  if (rows.length) sh.getRange(2, 1, rows.length, ORDER_FIELDS.length).setValues(rows);
}
function replaceAll_(ss, data) {
  Object.keys(SCHEMA).forEach(line => {
    const sh = sheet_(ss, line), w = keys_(line).length;
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, w).clearContent();
    const rows = [];
    (data[line] || []).forEach(r => { if (r && r.id) rowsOf_(line, r).forEach(x => rows.push(x)); });
    room_(sh, line, rows.length);
    if (rows.length) sh.getRange(2, 1, rows.length, w).setValues(rows);
  });
  if (data.orders) writeOrders_(ss, data.orders);
}

/* ---------- ไฟล์แนบ SO → โฟลเดอร์ใน Google Drive ---------- */
function upload_(ss, b) {
  if (!b.data) throw new Error('ไม่มีข้อมูลไฟล์');
  const name = (b.prefix ? String(b.prefix).replace(/[\\/:*?"<>|]/g, '-') + '_' : '') + (b.name || 'file');
  const blob = Utilities.newBlob(Utilities.base64Decode(b.data), b.mime || 'application/octet-stream', name);
  const f = soFolder_(ss).createFile(blob);
  try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return { id: f.getId(), name: b.name || name, url: f.getUrl(), mime: b.mime || '', size: blob.getBytes().length, at: new Date().toISOString() };
}
/* อ่านข้อความจาก PDF/รูป ด้วย OCR ของ Google Drive (แปลงเป็น Google Docs ชั่วคราวแล้วลบทิ้ง) */
function extract_(id) {
  if (!id) throw new Error('ไม่มีรหัสไฟล์');
  const token = ScriptApp.getOAuthToken(), H = { Authorization: 'Bearer ' + token };
  const api = 'https://www.googleapis.com/drive/v3/files/';
  const cp = UrlFetchApp.fetch(api + encodeURIComponent(id) + '/copy?ocrLanguage=th&fields=id&supportsAllDrives=true', {
    method: 'post', contentType: 'application/json', headers: H, muteHttpExceptions: true,
    payload: JSON.stringify({ name: 'ocr-tmp-' + id, mimeType: 'application/vnd.google-apps.document' }) });
  if (cp.getResponseCode() >= 300) throw new Error('OCR ไม่สำเร็จ (' + cp.getResponseCode() + '): ' + cp.getContentText().slice(0, 200));
  const docId = JSON.parse(cp.getContentText()).id;
  try {
    const ex = UrlFetchApp.fetch(api + docId + '/export?mimeType=text/plain', { headers: H, muteHttpExceptions: true });
    if (ex.getResponseCode() >= 300) throw new Error('อ่านข้อความไม่สำเร็จ (' + ex.getResponseCode() + ')');
    return ex.getContentText('UTF-8');
  } finally {
    try { DriveApp.getFileById(docId).setTrashed(true); } catch (e) {}
  }
}
function soFolder_(ss) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SO_FOLDER');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  let parent;
  try { parent = DriveApp.getFileById(ss.getId()).getParents().next(); } catch (e) { parent = DriveApp.getRootFolder(); }
  const folder = parent.createFolder('ไฟล์แนบ SO — ' + ss.getName());
  props.setProperty('SO_FOLDER', folder.getId());
  return folder;
}

/* ทดสอบใน Apps Script: เลือกฟังก์ชัน test แล้วกด Run */
function test() { Logger.log(JSON.stringify(counts_(book_()))); }
