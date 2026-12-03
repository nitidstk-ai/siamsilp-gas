/**
 * สยามศิลป์ค้าแก๊ส — ตัวรับข้อมูลซิงค์ (Google Apps Script)
 * วางโค้ดนี้ใน Google Sheets > ส่วนขยาย > Apps Script แล้ว Deploy เป็น Web App
 * (ดำเนินการในฐานะ: ฉัน · ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน)
 */
const SHOP_KEY = 'ใส่รหัสร้านที่นี่';   // ต้องตรงกับ "รหัสร้าน" ในแอปทั้งสองเครื่อง
const FOLDER_NAME = 'สยามศิลป์แก๊ส-ข้อมูล';
const KEEP_BACKUP_DAYS = 90;
const SIZES = [4, 7, 15, 48];

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== SHOP_KEY) return out_({ ok: false, error: 'รหัสร้านไม่ถูกต้อง' });
  const f = dataFile_(false);
  const at = Number(PropertiesService.getScriptProperties().getProperty('lastAt')) || null;
  if (!f) return out_({ ok: true, db: null, at: at });
  return out_({ ok: true, db: JSON.parse(f.getBlob().getDataAsString('UTF-8')), at: at });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'ข้อมูลเสีย' }); }
  if (b.key !== SHOP_KEY) return out_({ ok: false, error: 'รหัสร้านไม่ถูกต้อง' });
  if (b.action !== 'push' || !b.db || !Array.isArray(b.db.entries)) return out_({ ok: false, error: 'คำสั่งไม่ถูกต้อง' });
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const props = PropertiesService.getScriptProperties();
    const last = Number(props.getProperty('lastAt')) || 0;
    if (Number(b.at) < last) return out_({ ok: true, skipped: true, at: last });
    const json = JSON.stringify(b.db);
    dataFile_(true).setContent(json);
    props.setProperty('lastAt', String(b.at));
    dailyBackup_(json);
    try { writeSheets_(b.db, Number(b.at)); } catch (err) { console.error(err); }
    return out_({ ok: true, at: Number(b.at) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- storage ---------- */
function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('folderId');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('folderId', f.getId());
  return f;
}
function dataFile_(create) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('fileId');
  if (id) { try { return DriveApp.getFileById(id); } catch (e) {} }
  if (!create) return null;
  const f = folder_().createFile('siamsilp-gas-data.json', '{}', 'application/json');
  props.setProperty('fileId', f.getId());
  return f;
}
function dailyBackup_(json) {
  const tz = Session.getScriptTimeZone() || 'Asia/Bangkok';
  const name = 'backup-' + Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd') + '.json';
  const fo = folder_();
  const it = fo.getFilesByName(name);
  if (it.hasNext()) it.next().setContent(json); else fo.createFile(name, json, 'application/json');
  const cutoff = Date.now() - KEEP_BACKUP_DAYS * 864e5;
  const all = fo.getFiles();
  while (all.hasNext()) {
    const f = all.next();
    if (/^backup-/.test(f.getName()) && f.getDateCreated().getTime() < cutoff) f.setTrashed(true);
  }
}

/* ---------- readable sheets for the son ---------- */
function th_(iso) { const p = iso.split('-'); return p[2] + '/' + p[1] + '/' + (Number(p[0]) + 543); }
function tt_(o) { return o ? SIZES.filter(function (s) { return +o[s]; }).map(function (s) { return s + 'กก.×' + o[s]; }).join(' ') : ''; }
function num_(o) { if (o && typeof o === 'object') return o; return {}; }
function ex_(e) { return (e.extras || []).filter(function (x) { return +x.qty; }).map(function (x) { return x.name + '×' + x.qty; }).join(', '); }

function sheet_(ss, name, header) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.clearContents();
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#e9eef5');
  sh.setFrozenRows(1);
  return sh;
}
function put_(sh, rows, w) { if (rows.length) sh.getRange(2, 1, rows.length, w).setValues(rows); }

function writeSheets_(db, at) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;
  const tz = Session.getScriptTimeZone() || 'Asia/Bangkok';
  const E = db.entries.slice().sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : (b.createdAt || 0) - (a.createdAt || 0); });

  // 1) all entries
  const H1 = ['วันที่', 'ประเภท', 'ลูกค้า', 'ถัง 4', 'ถัง 7', 'ถัง 15', 'ถัง 48', 'สินค้าอื่น', 'ยอดเงินรวม', 'เงินสด', 'โอน', 'คงค้าง', 'ยืมถัง', 'คืนถัง', 'หมายเหตุ'];
  const r1 = E.map(function (e) {
    const p = e.type === 'pay', q = e.qty || {};
    return [th_(e.date), p ? 'รับชำระ' : 'ขาย', e.customer || '-', p ? '' : (q[4] || ''), p ? '' : (q[7] || ''), p ? '' : (q[15] || ''), p ? '' : (q[48] || ''),
      p ? '' : ex_(e), p ? '' : (e.total || 0), e.cash || '', e.transfer || '', p ? '' : (e.credit || ''), p ? '' : tt_(num_(e.tanksOwed)), p ? tt_(num_(e.tanksReturned)) : '', e.note || ''];
  });
  const s1 = sheet_(ss, 'รายการทั้งหมด', H1); put_(s1, r1, H1.length);

  // 2) per day
  const days = {};
  E.forEach(function (e) {
    const d = days[e.date] || (days[e.date] = { n: 0, sales: 0, cash: 0, tr: 0, cr: 0, col: 0, t: { 4: 0, 7: 0, 15: 0, 48: 0 } });
    d.cash += +e.cash || 0; d.tr += +e.transfer || 0;
    if (e.type === 'pay') { d.col += (+e.cash || 0) + (+e.transfer || 0); return; }
    d.n++; d.sales += +e.total || 0; d.cr += +e.credit || 0;
    SIZES.forEach(function (s) { d.t[s] += +((e.qty || {})[s]) || 0; });
  });
  const H2 = ['วันที่', 'จำนวนรายการ', 'ถัง 4', 'ถัง 7', 'ถัง 15', 'ถัง 48', 'ยอดขาย', 'เงินสด', 'โอน', 'ขายเชื่อ', 'รับชำระหนี้'];
  const r2 = Object.keys(days).sort().reverse().map(function (k) { const d = days[k]; return [th_(k), d.n, d.t[4], d.t[7], d.t[15], d.t[48], d.sales, d.cash, d.tr, d.cr, d.col]; });
  const s2 = sheet_(ss, 'สรุปรายวัน', H2); put_(s2, r2, H2.length);

  // 3) customers
  const cs = {};
  E.forEach(function (e) {
    const n = String(e.customer || '(ไม่ระบุชื่อ)').trim(), k = n.toLowerCase();
    const c = cs[k] || (cs[k] = { name: n, sales: 0, debt: 0, tank: { 4: 0, 7: 0, 15: 0, 48: 0 }, last: '' });
    if (e.date > c.last) c.last = e.date;
    if (e.type === 'pay') { c.debt -= (+e.cash || 0) + (+e.transfer || 0); SIZES.forEach(function (s) { c.tank[s] -= +num_(e.tanksReturned)[s] || 0; }); return; }
    c.sales += +e.total || 0; c.debt += +e.credit || 0; SIZES.forEach(function (s) { c.tank[s] += +num_(e.tanksOwed)[s] || 0; });
  });
  const H3 = ['ลูกค้า', 'ยอดซื้อรวม', 'ค้างชำระ (บาท)', 'ค้างถัง 4', 'ค้างถัง 7', 'ค้างถัง 15', 'ค้างถัง 48', 'ซื้อล่าสุด'];
  const r3 = Object.keys(cs).map(function (k) { return cs[k]; })
    .sort(function (a, b) { return b.debt - a.debt || b.sales - a.sales; })
    .map(function (c) { return [c.name, c.sales, Math.max(0, c.debt), Math.max(0, c.tank[4]), Math.max(0, c.tank[7]), Math.max(0, c.tank[15]), Math.max(0, c.tank[48]), th_(c.last)]; });
  const s3 = sheet_(ss, 'ลูกค้า', H3); put_(s3, r3, H3.length);

  // 4) status
  const st = sheet_(ss, 'สถานะ', ['หัวข้อ', 'ค่า']);
  put_(st, [['อัปเดตล่าสุดจากเครื่องร้าน', Utilities.formatDate(new Date(at), tz, 'dd/MM/yyyy HH:mm')], ['จำนวนรายการทั้งหมด', db.entries.length], ['ชื่อร้าน', db.shopName || '']], 2);
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** กด Run ฟังก์ชันนี้ 1 ครั้งตอนติดตั้ง เพื่ออนุญาตสิทธิ์ Drive/Sheets */
function setup() { folder_(); Logger.log('พร้อมใช้งาน — โฟลเดอร์: ' + folder_().getUrl()); }
