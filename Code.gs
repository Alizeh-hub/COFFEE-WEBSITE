// Sip Theory Coffee — order backend. Paste into Google Sheet > Extensions > Apps Script.
const ADMIN_KEY = 'CHANGE-THIS-TO-A-LONG-SECRET';   // staff password for admin.html
const NOTIFY_EMAIL = '';                              // optional: your email for new-order alerts
const SHEET = 'Orders';
const HEAD = ['OrderNo','Time','Status','Name','Phone','Address','Payment','Note','Items','Delivery','Total','ItemsJSON'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET);
  if (!s) { s = ss.insertSheet(SHEET); s.appendRow(HEAD); s.setFrozenRows(1); }
  return s;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function safe_(v, max) {            // trims, limits length, blocks spreadsheet formulas
  v = String(v == null ? '' : v).slice(0, max || 200);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'status') {
      if (d.key !== ADMIN_KEY) return json_({ ok: false });
      lock.waitLock(10000);
      const s = sheet_(), rows = s.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] === d.orderNo) { s.getRange(i + 1, 3).setValue(safe_(d.status, 30)); break; }
      }
      return json_({ ok: true });
    }
    if (d.action !== 'order' || d.website) return json_({ ok: true });   // website = bot trap
    const items = (Array.isArray(d.items) ? d.items : []).slice(0, 30).map(x => ({
      n: safe_(x.n, 60), o: safe_(x.o, 80),
      u: Math.max(0, Math.min(500, Number(x.u) || 0)),
      q: Math.max(1, Math.min(50, parseInt(x.q) || 1))
    }));
    if (!items.length || !d.name || !d.phone || !d.address) return json_({ ok: false });
    const delivery = Math.max(0, Math.min(50, Number(d.delivery) || 0));
    const total = items.reduce((t, x) => t + x.u * x.q, 0) + delivery;
    const text = items.map(x => x.q + 'x ' + x.n + ' (' + x.o + ')').join('; ');
    lock.waitLock(10000);
    sheet_().appendRow([safe_(d.orderNo, 20), new Date(), 'New', safe_(d.name, 80), safe_(d.phone, 30),
      safe_(d.address, 300), safe_(d.payment, 40), safe_(d.note, 300), text, delivery, total, JSON.stringify(items)]);
    if (NOTIFY_EMAIL) MailApp.sendEmail(NOTIFY_EMAIL, 'New order ' + d.orderNo, text + '\nTotal: ' + total + '\n' + d.name + ' ' + d.phone + '\n' + d.address);
    return json_({ ok: true });
  } catch (err) { return json_({ ok: false }); }
  finally { try { lock.releaseLock(); } catch (x) {} }
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.action !== 'list' || p.key !== ADMIN_KEY) return json_({ ok: false });
  const rows = sheet_().getDataRange().getValues().slice(1).slice(-300);
  return json_({ ok: true, orders: rows.map(r => ({
    orderNo: r[0], time: r[1], status: r[2], name: r[3], phone: r[4], address: r[5], payment: r[6],
    note: r[7], delivery: r[9], total: r[10], items: JSON.parse(r[11] || '[]') })) });
}
