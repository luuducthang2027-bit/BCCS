/**
 * Giao dịch hàng hóa treo – backend Google Sheet (Phòng QLTS)
 * Dán vào Extensions → Apps Script của Google Sheet, Deploy → Web app
 * (Execute as: Me, Who has access: Anyone). Dán URL /exec vào app.
 * Gửi WhatsApp tự động (tuỳ chọn): Project Settings → Script properties
 *   PHONE_ID = Phone number ID, TOKEN = access token của WhatsApp Cloud API.
 */
const SH = 'DuLieu', SUM = 'TongHop';
const HD = ['Tháng','Chi nhánh','Mã giao dịch','Ngày xuất','Số ngày treo','Kho xuất','Kho nhận',
  'Trạng thái gốc','Trạng thái','Trách nhiệm','Lý do','Ghi chú','SL lệnh','Mã hàng','Tên hàng',
  'Số lượng','Nhóm','Kỳ báo cáo','File','Ngày lưu'];

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SH);
  if (!s) {
    s = ss.getSheets()[0];
    if (s.getName() !== SUM && String(s.getRange(1, 1).getValue()) === 'Tháng') s.setName(SH);
    else s = ss.insertSheet(SH);
  }
  if (s.getLastRow() === 0) { s.appendRow(HD); s.setFrozenRows(1); }
  return s;
}
function fm_(v, f) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), f) : String(v); }
const mon_ = v => fm_(v, 'yyyy-MM').slice(0, 7);
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** Đọc toàn bộ lịch sử các tháng cho app */
function doGet() {
  const v = sheet_().getDataRange().getValues(); v.shift();
  const H = {};
  v.forEach(r => {
    const m = mon_(r[0]); if (!m) return;
    const D = H[m] || (H[m] = { meta: { period: String(r[17]), file: String(r[18]), saved: fm_(r[19], "yyyy-MM-dd'T'HH:mm:ss") }, tx: [], _: {} });
    const code = String(r[2]);
    let t = D._[code];
    if (!t) { t = D._[code] = { g: String(r[16]), ex: String(r[5]), im: String(r[6]), d: fm_(r[3], 'dd/MM/yyyy'), code,
      reason: String(r[10]), note: String(r[11]), qty: +r[12] || 0, st: String(r[7]), items: [] }; D.tx.push(t); }
    if (r[13] !== '') t.items.push([String(r[13]), String(r[14]), +r[15] || 0]);
  });
  for (const k in H) delete H[k]._;
  return out_({ ok: true, hist: H });
}

/** action: save {month, rows} | delete {month} | wa {to, text} */
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (d.action === 'wa') return out_(wa_(d.to, d.text));
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const keep = others_(d.month);
    if (d.action === 'save') keep.push(...d.rows);
    keep.sort((a, b) => String(b[0]).localeCompare(String(a[0])) || String(a[1]).localeCompare(String(b[1])));
    rewrite_(keep); summary_(keep);
    return out_({ ok: true, rows: keep.length });
  } finally { lock.releaseLock(); }
}
function others_(m) {
  const v = sheet_().getDataRange().getValues(); v.shift();
  return v.filter(r => r[0] !== '' && mon_(r[0]) !== m)
    .map(r => r.map((x, i) => i === 0 ? mon_(x) : i === 3 ? fm_(x, 'dd/MM/yyyy') : i === 19 ? fm_(x, 'yyyy-MM-dd HH:mm') : x));
}
function rewrite_(rows) {
  const s = sheet_(); s.clearContents();
  const n = rows.length;
  s.getRange(1, 1, 1, HD.length).setValues([HD]).setFontWeight('bold');
  if (n) {
    s.getRange(2, 1, n, 1).setNumberFormat('@'); s.getRange(2, 4, n, 1).setNumberFormat('@');
    s.getRange(2, 1, n, HD.length).setValues(rows.map(r => HD.map((_, i) => r[i] ?? '')));
  }
  s.setFrozenRows(1);
}
function summary_(rows) {
  const ss = SpreadsheetApp.getActive();
  const s = ss.getSheetByName(SUM) || ss.insertSheet(SUM);
  const M = {};
  rows.forEach(r => {
    const k = r[0] + '|' + r[1], o = M[k] || (M[k] = { m: r[0], b: r[1], tx: {}, items: 0, qty: 0, max: 0 });
    if (!o.tx[r[2]]) { o.tx[r[2]] = +r[4] || 0; o.qty += +r[12] || 0; }
    o.items++; o.max = Math.max(o.max, +r[4] || 0);
  });
  const out = [['Tháng', 'Chi nhánh', 'Số giao dịch treo', 'Dòng hàng', 'Tổng SL lệnh', 'Treo lâu nhất (ngày)', 'Giao dịch > 7 ngày']];
  Object.values(M).forEach(o => { const t = Object.values(o.tx); out.push([o.m, o.b, t.length, o.items, o.qty, o.max, t.filter(x => x > 7).length]); });
  s.clearContents();
  s.getRange(2, 1, Math.max(out.length - 1, 1), 1).setNumberFormat('@');
  s.getRange(1, 1, out.length, out[0].length).setValues(out);
  s.getRange(1, 1, 1, out[0].length).setFontWeight('bold'); s.setFrozenRows(1);
}
function wa_(to, text) {
  const p = PropertiesService.getScriptProperties();
  const r = UrlFetchApp.fetch('https://graph.facebook.com/v21.0/' + p.getProperty('PHONE_ID') + '/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + p.getProperty('TOKEN') },
    payload: JSON.stringify({ messaging_product: 'whatsapp', to, type: 'text', text: { body: text } })
  });
  return { ok: r.getResponseCode() < 300, res: r.getContentText() };
}
