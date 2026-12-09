/**
 * THEOS-2 Tracker — Google Apps Script backend (Web app)
 * เวอร์ชันนี้ต้องตรงกับ APP_VER ใน index.html
 *
 * โปรโตคอล (สรุปจากโค้ดหน้าเว็บ):
 *   GET  ?token=..&action=load&since=<ms>    -> {ok,items:[{k,i,v}],ts,plansTs,ordersTs,ver}
 *   GET  ?token=..&action=plans2&since=<ms>  -> {ok,plans:[{key,name,xml}],deleted:[{key}],ts}
 *   GET  ?token=..&action=orders&since=<ms>  -> {ok,items:[{key,v}],ts}
 *   POST {token,by,op:"set",items:[{k,i,v}]}
 *   POST {token,op:"planput",plans:[{key,name,xml}]}   POST {op:"plandel",keys:[..]}
 *   POST {token,op:"ordput",items:[{key,v}]}
 *   POST {token,op:"tables",tables:[{name,cols:[..],rows:[[..]]}]}
 */
var VER = "2026-12-09-fix1";
var CHUNK = 45000;          // ขีดจำกัดของ 1 เซลล์ใน Google Sheet คือ 50,000 ตัวอักษร
var MAXCHUNK = 20;

// ตั้งรหัสผ่านใน Project Settings > Script properties: ชื่อ TOKEN (ไม่ควรฝังในโค้ด)
function token_() { return PropertiesService.getScriptProperties().getProperty("TOKEN") || ""; }

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function sheet_(name, header) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); if (header) sh.getRange(1, 1, 1, header.length).setValues([header]); }
  return sh;
}
function prop_(k, v) {
  var p = PropertiesService.getScriptProperties();
  if (v === undefined) return +p.getProperty(k) || 0;
  p.setProperty(k, String(v));
}
// อ่านคอลัมน์ A (key) -> {key: rowNumber}
function keyIndex_(sh) {
  var n = sh.getLastRow(), map = {};
  if (n < 2) return map;
  sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r, i) { map[String(r[0])] = i + 2; });
  return map;
}

function doGet(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var p = e.parameter || {};
    if (!token_() || p.token !== token_()) return out_({ ok: false, error: "รหัสผ่านไม่ถูกต้อง" });
    var since = +p.since || 0, now = Date.now();

    if (p.action === "load") {
      var sh = sheet_("meta", ["key", "k", "i", "v", "ts"]), n = sh.getLastRow(), items = [];
      if (n > 1) sh.getRange(2, 1, n - 1, 5).getValues().forEach(function (r) {
        if (+r[4] > since) items.push({ k: r[1], i: String(r[2]), v: String(r[3]) });
      });
      return out_({ ok: true, items: items, ts: now, plansTs: prop_("PLANS_TS"), ordersTs: prop_("ORDERS_TS"), ver: VER });
    }
    if (p.action === "plans2") {
      var ps = sheet_("plans", ["key", "name", "ts", "deleted", "n"]), m = ps.getLastRow(), plans = [], deleted = [];
      if (m > 1) ps.getRange(2, 1, m - 1, 5 + MAXCHUNK).getValues().forEach(function (r) {
        if (!(+r[2] > since)) return;
        if (+r[3] === 1) { deleted.push({ key: r[0] }); return; }
        var xml = ""; for (var c = 0; c < +r[4]; c++) xml += r[5 + c];
        plans.push({ key: r[0], name: r[1], xml: xml });
      });
      return out_({ ok: true, plans: plans, deleted: deleted, ts: prop_("PLANS_TS") || now });
    }
    if (p.action === "orders") {
      var os = sheet_("orders", ["key", "v", "ts"]), k = os.getLastRow(), its = [];
      if (k > 1) os.getRange(2, 1, k - 1, 3).getValues().forEach(function (r) {
        if (+r[2] > since) its.push({ key: r[0], v: String(r[1]) });
      });
      return out_({ ok: true, items: its, ts: prop_("ORDERS_TS") || now });
    }
    return out_({ ok: true, ver: VER });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally { try { lock.releaseLock(); } catch (x) {} }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    var b = JSON.parse(e.postData.contents), now = Date.now();
    if (!token_() || b.token !== token_()) return out_({ ok: false, error: "รหัสผ่านไม่ถูกต้อง" });

    if (b.op === "set") {                         // ค่าที่กรอก (Status/Cloud/Inc/Area/Remark/Strip ...)
      var sh = sheet_("meta", ["key", "k", "i", "v", "ts"]), idx = keyIndex_(sh), add = [];
      (b.items || []).forEach(function (it) {
        var key = it.k + "\u0001" + it.i, row = [key, it.k, it.i, it.v, now];
        if (idx[key]) sh.getRange(idx[key], 1, 1, 5).setValues([row]); else add.push(row);
      });
      if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 5).setValues(add);
      return out_({ ok: true });
    }
    if (b.op === "planput") {                     // ไฟล์ INVP (XML)
      var ps = sheet_("plans", ["key", "name", "ts", "deleted", "n"]), pi = keyIndex_(ps);
      (b.plans || []).forEach(function (p) {
        var parts = [], s = String(p.xml || "");
        for (var o = 0; o < s.length; o += CHUNK) parts.push(s.substr(o, CHUNK));
        if (parts.length > MAXCHUNK) throw new Error("ไฟล์ XML ใหญ่เกินไป: " + p.key);
        var row = [p.key, p.name, now, 0, parts.length].concat(parts);
        while (row.length < 5 + MAXCHUNK) row.push("");
        var r = pi[p.key] || ps.getLastRow() + 1;
        ps.getRange(r, 1, 1, row.length).setValues([row]); pi[p.key] = r;
      });
      prop_("PLANS_TS", now);
      return out_({ ok: true });
    }
    if (b.op === "plandel") {
      var pd = sheet_("plans", ["key", "name", "ts", "deleted", "n"]), di = keyIndex_(pd);
      (b.keys || []).forEach(function (k) {
        var row = [k, "", now, 1, 0]; while (row.length < 5 + MAXCHUNK) row.push("");
        var r = di[k] || pd.getLastRow() + 1;
        pd.getRange(r, 1, 1, row.length).setValues([row]); di[k] = r;
      });
      prop_("PLANS_TS", now);
      return out_({ ok: true });
    }
    if (b.op === "ordput") {                      // Planning Orders (.xlsx)
      var os = sheet_("orders", ["key", "v", "ts"]), oi = keyIndex_(os), oadd = [];
      (b.items || []).forEach(function (it) {
        var row = [it.key, it.v, now];
        if (oi[it.key]) os.getRange(oi[it.key], 1, 1, 3).setValues([row]); else oadd.push(row);
      });
      if (oadd.length) os.getRange(os.getLastRow() + 1, 1, oadd.length, 3).setValues(oadd);
      prop_("ORDERS_TS", now);
      return out_({ ok: true });
    }
    if (b.op === "tables") {                      // ตารางสรุปแต่ละแท็บ (ไว้ดู/ทำรายงานใน Sheet)
      (b.tables || []).forEach(function (t) {
        var name = "TBL_" + String(t.name).replace(/[\[\]\*\/\\\?:]/g, "_").slice(0, 80);
        var sh = sheet_(name); sh.clearContents();
        var data = [t.cols].concat(t.rows || []);
        sh.getRange(1, 1, data.length, t.cols.length).setValues(data);
      });
      return out_({ ok: true });
    }
    return out_({ ok: false, error: "op ไม่รู้จัก: " + b.op });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally { try { lock.releaseLock(); } catch (x) {} }
}
