/**
 * THEOS-2 Mission Viewer — Apps Script backend (ใช้ Google Sheet เป็นฐานข้อมูลกลาง)
 * หน้าเว็บ (index.html บน GitHub Pages) <—fetch—> Web App นี้ <——> Google Sheet
 *
 * ชีตภายใน (สร้างให้อัตโนมัติ):
 *   _META    ค่าที่กรอก (Status/Cloud/Inc/Area/Remark/Strip…)  1 แถว = 1 ช่อง
 *   _PLANS   ไฟล์ INVP (XML) — แบ่งเป็นก้อนละ 45,000 ตัวอักษร เพราะ 1 ช่องใส่ได้ไม่เกิน 50,000
 *   _ORDERS  Planning Orders
 *   Downlink / Acquisitions / ... แท็บตารางที่หน้าเว็บส่งขึ้นมาให้ดู (เขียนทับทุกครั้งที่ซิงก์)
 */

const VER = '2026-12-08-sync3';                 // ต้องตรงกับ APP_VER ใน index.html
const TOKEN = 'ใส่รหัสเดียวกับ GS_TOKEN_DEFAULT ใน index.html';
const SS_ID = '';                               // เว้นว่าง = ใช้ Google Sheet ที่สคริปต์นี้ผูกอยู่ (สร้างจาก Extensions > Apps Script)
const CHUNK = 45000, CELL_MAX = 49000, SEP = '\u0001';
const SH = { META: '_META', PLANS: '_PLANS', ORD: '_ORDERS' };

/* ---------- helpers ---------- */
function ss_() { return SS_ID ? SpreadsheetApp.openById(SS_ID) : SpreadsheetApp.getActiveSpreadsheet(); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function auth_(t) { return !!TOKEN && String(t || '') === TOKEN; }
function sheet_(name, header, textCols) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
    sh.setFrozenRows(1);
    (textCols || []).forEach(c => sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@')); // เก็บเป็นข้อความ กัน Sheets แปลงเป็นตัวเลข/วันที่
  }
  return sh;
}
function ensureRows_(sh, n) { if (sh.getMaxRows() < n) sh.insertRowsAfter(sh.getMaxRows(), n - sh.getMaxRows() + 200); }
function ensureCols_(sh, n) { if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns()); }
function cell_(x) { return String(x == null ? '' : x).slice(0, CELL_MAX); }

/* เวลาแบบเพิ่มขึ้นเสมอ (ใช้เป็น "เลขเวอร์ชัน" ให้ client ดึงเฉพาะที่เปลี่ยน) */
function nextTs_() {
  const p = PropertiesService.getScriptProperties();
  const t = Math.max(Date.now(), (+p.getProperty('LAST_TS') || 0) + 1);
  p.setProperty('LAST_TS', String(t));
  return t;
}
function setCh_(prop, t) { PropertiesService.getScriptProperties().setProperty(prop, String(t)); }
function chTs_(prop, name, col) {
  const p = PropertiesService.getScriptProperties();
  const v = p.getProperty(prop);
  if (v !== null) return +v;
  let m = 0;
  const sh = ss_().getSheetByName(name);
  if (sh && sh.getLastRow() > 1) sh.getRange(2, col, sh.getLastRow() - 1, 1).getValues().forEach(r => { m = Math.max(m, +r[0] || 0); });
  p.setProperty(prop, String(m));
  return m;
}
function readCol_(sh, col) {
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, col, n, 1).getValues().map(r => String(r[0])) : [];
}

/* ---------- รันครั้งเดียวหลังวางโค้ด (เพื่ออนุญาตสิทธิ์ + สร้างชีต) ---------- */
function setup() {
  sheet_(SH.META, ['k', 'i', 'v', 'ts', 'by'], [1, 2, 3]);
  sheet_(SH.PLANS, ['key', 'name', 'ts', 'deleted', 'by', 'chunks →'], [1, 2]);
  sheet_(SH.ORD, ['key', 'v', 'ts', 'by'], [1, 2]);
  Logger.log('พร้อมใช้งาน — เวอร์ชัน ' + VER);
}

/* ---------- GET: อ่านข้อมูล ---------- */
function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    if (!auth_(p.token)) return out_({ ok: false, error: 'รหัสผ่านไม่ถูกต้อง' });
    const since = +p.since || 0;
    switch (p.action) {
      case 'load':   return out_(load_(since));
      case 'plans2': return out_(plans_(since));
      case 'orders': return out_(orders_(since));
      default:       return out_({ ok: true, ver: VER });
    }
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

function load_(since) {
  const sh = sheet_(SH.META, ['k', 'i', 'v', 'ts', 'by'], [1, 2, 3]);
  sheet_(SH.PLANS, ['key', 'name', 'ts', 'deleted', 'by', 'chunks →'], [1, 2]);
  sheet_(SH.ORD, ['key', 'v', 'ts', 'by'], [1, 2]);
  const n = sh.getLastRow() - 1, items = [];
  if (n > 0) {
    sh.getRange(2, 1, n, 4).getValues().forEach(r => {
      if (+r[3] > since) items.push({ k: String(r[0]), i: String(r[1]), v: String(r[2]), ts: +r[3] });
    });
  }
  return {
    ok: true, ver: VER, items: items,
    ts: chTs_('META_TS', SH.META, 4),
    plansTs: chTs_('PLANS_TS', SH.PLANS, 3),
    ordersTs: chTs_('ORD_TS', SH.ORD, 3)
  };
}

function plans_(since) {
  const sh = sheet_(SH.PLANS, ['key', 'name', 'ts', 'deleted', 'by', 'chunks →'], [1, 2]);
  const n = sh.getLastRow() - 1, plans = [], deleted = [];
  if (n > 0) {
    const w = sh.getLastColumn();
    sh.getRange(2, 1, n, 5).getValues().forEach((m, j) => {
      if (+m[2] <= since) return;
      if (+m[3] === 1) { deleted.push({ key: String(m[0]), ts: +m[2] }); return; }
      const ch = w > 5 ? sh.getRange(j + 2, 6, 1, w - 5).getValues()[0] : [];
      plans.push({ key: String(m[0]), name: String(m[1]), xml: ch.join(''), ts: +m[2] });
    });
  }
  return { ok: true, ver: VER, ts: chTs_('PLANS_TS', SH.PLANS, 3), plans: plans, deleted: deleted };
}

function orders_(since) {
  const sh = sheet_(SH.ORD, ['key', 'v', 'ts', 'by'], [1, 2]);
  const n = sh.getLastRow() - 1, items = [];
  if (n > 0) {
    sh.getRange(2, 1, n, 3).getValues().forEach(r => {
      if (+r[2] > since) items.push({ key: String(r[0]), v: String(r[1]), ts: +r[2] });
    });
  }
  return { ok: true, ver: VER, ts: chTs_('ORD_TS', SH.ORD, 3), items: items };
}

/* ---------- POST: เขียนข้อมูล ---------- */
function doPost(e) {
  let lock = null;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!auth_(b.token)) return out_({ ok: false, error: 'รหัสผ่านไม่ถูกต้อง' });
    lock = LockService.getScriptLock();
    lock.waitLock(30000);                                   // กันหลายคนเขียนชนกัน
    const by = String(b.by || '').slice(0, 60);
    let r = {};
    switch (b.op) {
      case 'set':     r = opSet_(b.items || [], by); break;
      case 'planput': r = opPlanPut_(b.plans || [], by); break;
      case 'plandel': r = opPlanDel_(b.keys || [], by); break;
      case 'ordput':  r = opOrdPut_(b.items || [], by); break;
      case 'tables':  r = opTables_(b.tables || []); break;
      default: throw new Error('ไม่รู้จักคำสั่ง: ' + b.op);
    }
    return out_(Object.assign({ ok: true, ver: VER }, r));
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (_) {} }
  }
}

/* ค่าที่กรอก: upsert ทีละช่อง (v = "" หมายถึงลบ) */
function opSet_(items, by) {
  const sh = sheet_(SH.META, ['k', 'i', 'v', 'ts', 'by'], [1, 2, 3]);
  const t = nextTs_();
  const last = sh.getLastRow();
  const data = last > 1 ? sh.getRange(2, 1, last - 1, 5).getValues() : [];
  const idx = {};
  data.forEach((r, j) => { idx[r[0] + SEP + r[1]] = j; });
  let changed = 0;
  items.forEach(it => {
    const v = cell_(it.v), key = String(it.k) + SEP + String(it.i);
    if (key in idx) {
      const row = data[idx[key]];
      if (String(row[2]) === v) return;                      // ไม่เปลี่ยน → ไม่ต้องปลุกเครื่องอื่น
      data[idx[key]] = [row[0], row[1], v, t, by];
    } else {
      idx[key] = data.length;
      data.push([String(it.k), String(it.i), v, t, by]);
    }
    changed++;
  });
  if (changed) {
    ensureRows_(sh, data.length + 1);
    sh.getRange(2, 1, data.length, 3).setNumberFormat('@');
    sh.getRange(2, 1, data.length, 5).setValues(data);
    setCh_('META_TS', t);
  }
  return { n: changed };
}

/* ไฟล์ INVP (XML) */
function opPlanPut_(plans, by) {
  const sh = sheet_(SH.PLANS, ['key', 'name', 'ts', 'deleted', 'by', 'chunks →'], [1, 2]);
  const t = nextTs_();
  const keys = readCol_(sh, 1);
  plans.forEach(p => {
    const key = String(p.key), xml = String(p.xml || ''), chunks = [];
    for (let o = 0; o < xml.length; o += CHUNK) chunks.push(xml.substr(o, CHUNK));
    if (!chunks.length) chunks.push('');
    let r = keys.indexOf(key);
    if (r < 0) { r = keys.length; keys.push(key); }
    const row = r + 2;
    ensureRows_(sh, row);
    ensureCols_(sh, 5 + chunks.length);
    const lastCol = sh.getMaxColumns();
    if (lastCol > 5) sh.getRange(row, 6, 1, lastCol - 5).clearContent();   // ล้างก้อนเก่า
    sh.getRange(row, 1, 1, 2).setNumberFormat('@').setValues([[key, String(p.name || '')]]);
    sh.getRange(row, 3, 1, 3).setValues([[t, 0, by]]);
    sh.getRange(row, 6, 1, chunks.length).setNumberFormat('@').setValues([chunks]);
  });
  if (plans.length) setCh_('PLANS_TS', t);
  return { n: plans.length };
}

function opPlanDel_(keys, by) {
  const sh = sheet_(SH.PLANS, ['key', 'name', 'ts', 'deleted', 'by', 'chunks →'], [1, 2]);
  const t = nextTs_();
  const ks = readCol_(sh, 1);
  let n = 0;
  keys.forEach(k => {
    const r = ks.indexOf(String(k));
    if (r < 0) return;
    const row = r + 2, lastCol = sh.getMaxColumns();
    if (lastCol > 5) sh.getRange(row, 6, 1, lastCol - 5).clearContent();
    sh.getRange(row, 3, 1, 3).setValues([[t, 1, by]]);                      // เก็บเป็น tombstone ให้เครื่องอื่นรู้ว่าถูกลบ
    n++;
  });
  if (n) setCh_('PLANS_TS', t);
  return { n: n };
}

/* Planning Orders */
function opOrdPut_(items, by) {
  const sh = sheet_(SH.ORD, ['key', 'v', 'ts', 'by'], [1, 2]);
  const t = nextTs_();
  const last = sh.getLastRow();
  const data = last > 1 ? sh.getRange(2, 1, last - 1, 4).getValues() : [];
  const idx = {};
  data.forEach((r, j) => { idx[String(r[0])] = j; });
  let changed = 0;
  items.forEach(it => {
    const key = String(it.key), v = cell_(it.v);
    if (key in idx) {
      if (String(data[idx[key]][1]) === v) return;
      data[idx[key]] = [key, v, t, by];
    } else {
      idx[key] = data.length;
      data.push([key, v, t, by]);
    }
    changed++;
  });
  if (changed) {
    ensureRows_(sh, data.length + 1);
    sh.getRange(2, 1, data.length, 2).setNumberFormat('@');
    sh.getRange(2, 1, data.length, 4).setValues(data);
    setCh_('ORD_TS', t);
  }
  return { n: changed };
}

/* ตารางสำหรับดู/ส่งออก: 1 แท็บ = 1 ตาราง เขียนทับทั้งแท็บ */
function opTables_(tables) {
  const ss = ss_();
  tables.forEach(tb => {
    let name = String(tb.name || 'Sheet').replace(/[\[\]\*\?\:\/\\]/g, '-').slice(0, 90) || 'Sheet';
    if (name.charAt(0) === '_') name = 'T' + name;           // ชื่อที่ขึ้นต้น _ สงวนไว้ให้ชีตภายใน
    const cols = (tb.cols || []).map(cell_), C = cols.length;
    if (!C) return;
    const rows = (tb.rows || []).map(r => { const a = []; for (let c = 0; c < C; c++) a.push(cell_(r[c])); return a; });
    const all = [cols].concat(rows), R = all.length;
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.clear();
    ensureRows_(sh, R);
    ensureCols_(sh, C);
    sh.getRange(1, 1, R, C).setNumberFormat('@').setValues(all);
    sh.getRange(1, 1, 1, C).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  return { n: tables.length };
}
