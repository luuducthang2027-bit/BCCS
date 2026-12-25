/**
 * Giao dịch hàng hóa treo + Tồn kho – backend Google Sheet (Phòng QLTS)
 * Dán vào Extensions → Apps Script của Google Sheet, Deploy → Web app
 * (Execute as: Me, Who has access: Anyone). Dán URL /exec vào app.
 * Sheet: DuLieu (giao dịch treo), TongHop, TonKho (tồn kho), GiaoDichKho (giao dịch xuất/nhập), TonLau (hàng tồn quá 6 tháng).
 * Bắt buộc: Script properties ADMIN_KEY = khoá admin (Phòng QLTS cung cấp riêng).
 * Tuỳ chọn gửi WhatsApp tự động (WhatsApp Cloud API): Script properties PHONE_ID, TOKEN,
 *   WA_TEMPLATE (tên template đã duyệt, thân có 1 biến {{1}}) và WA_LANG (mã ngôn ngữ template, vd vi / en / fr).
 */
const SH = 'DuLieu', SUM = 'TongHop', STK = 'TonKho', GDK = 'GiaoDichKho', TL = 'TonLau';
// Khoá admin lưu trong Script properties (ADMIN_KEY), không ghi trong mã
const HD = ['Tháng','Chi nhánh','Mã giao dịch','Ngày xuất','Số ngày treo','Kho xuất','Kho nhận',
  'Trạng thái gốc','Trạng thái','Trách nhiệm','Lý do','Ghi chú','SL lệnh','Mã hàng','Tên hàng',
  'Số lượng','Nhóm','Kỳ báo cáo','File','Ngày lưu'];
const HS = ['Tháng','Mã kho','Tên kho','Chi nhánh','Loại hàng','Tên hàng','ĐVT','Khả dụng (Quantity)',
  'Cấp dưới (Under)','Tổng (Total)','Đơn giá','Giá trị','Ngày báo cáo','File','Ngày lưu'];
const HG = ['Tháng','Hàng hóa','Đơn vị','Mã đơn vị','SL xuất','SL nhập','Mã giao dịch','Ngày','Nhân viên','Lý do','Kỳ báo cáo','File','Ngày lưu'];
const HL = ['Tháng','Nhóm','Tên hàng','ĐVT','Trạng thái','Ngày nhập từ đối tác','Số lượng','Số dải serial','Serial đầu','Serial cuối','Ngày báo cáo','File','Ngày lưu'];
const TEXT_COLS = { [SH]: [1, 4], [STK]: [1, 13], [GDK]: [1, 8], [TL]: [1, 6, 9, 10, 11] };
const CFG = { '': [SH, HD], Stock: [STK, HS], Trans: [GDK, HG], Aged: [TL, HL] };   // cột giữ dạng chữ (tháng, ngày)

function sheet_(name, hd) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s && name === SH) {
    const f = ss.getSheets()[0];
    if (f.getName() !== SUM && f.getName() !== STK && String(f.getRange(1, 1).getValue()) === 'Tháng' && String(f.getRange(1, 3).getValue()) === 'Mã giao dịch') { f.setName(SH); s = f; }
  }
  if (!s) s = ss.insertSheet(name);
  if (s.getLastRow() === 0) { s.getRange(1, 1, 1, hd.length).setValues([hd]).setFontWeight('bold'); s.setFrozenRows(1); }
  return s;
}
function fm_(v, f) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), f) : String(v); }
const mon_ = v => fm_(v, 'yyyy-MM').slice(0, 7);
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function vals_(name, hd) { const v = sheet_(name, hd).getDataRange().getValues(); v.shift(); return v.filter(r => r[0] !== ''); }

/** Đọc toàn bộ lịch sử giao dịch treo + tồn kho */
function doGet() {
  const H = {};
  vals_(SH, HD).forEach(r => {
    const m = mon_(r[0]); if (!m) return;
    const D = H[m] || (H[m] = { meta: { period: String(r[17]), file: String(r[18]), saved: fm_(r[19], "yyyy-MM-dd'T'HH:mm:ss") }, tx: [], _: {} });
    const code = String(r[2]);
    let t = D._[code];
    if (!t) { t = D._[code] = { g: String(r[16]), ex: String(r[5]), im: String(r[6]), d: fm_(r[3], 'dd/MM/yyyy'), code,
      reason: String(r[10]), note: String(r[11]), qty: +r[12] || 0, st: String(r[7]), items: [] }; D.tx.push(t); }
    if (r[13] !== '') t.items.push([String(r[13]), String(r[14]), +r[15] || 0]);
  });
  for (const k in H) delete H[k]._;
  const S = {};
  vals_(STK, HS).forEach(r => {
    const m = mon_(r[0]); if (!m) return;
    const D = S[m] || (S[m] = { meta: { date: fm_(r[12], 'dd/MM/yyyy'), file: String(r[13]), saved: fm_(r[14], "yyyy-MM-dd'T'HH:mm:ss") }, rows: [] });
    D.rows.push([String(r[1]), String(r[2]), String(r[4]), String(r[5]), String(r[6]), +r[7] || 0, +r[8] || 0, +r[9] || 0, +r[10] || 0]);
  });
  const T = {};
  vals_(GDK, HG).forEach(r => {
    const m = mon_(r[0]); if (!m) return;
    const p = String(r[10]).split('|');
    const D = T[m] || (T[m] = { meta: { from: p[0] || '', to: p[1] || '', file: String(r[11]), saved: fm_(r[12], "yyyy-MM-dd'T'HH:mm:ss") }, rows: [] });
    D.rows.push([String(r[1]), String(r[2]), String(r[3]), +r[4] || 0, +r[5] || 0, String(r[6]), fm_(r[7], 'dd/MM/yyyy'), String(r[8]), String(r[9])]);
  });
  const A = {};
  vals_(TL, HL).forEach(r => {
    const m = mon_(r[0]); if (!m) return;
    const D = A[m] || (A[m] = { meta: { date: fm_(r[10], 'dd/MM/yyyy'), file: String(r[11]), saved: fm_(r[12], "yyyy-MM-dd'T'HH:mm:ss") }, rows: [] });
    D.rows.push([String(r[1]), String(r[2]), String(r[3]), String(r[4]), fm_(r[5], 'yyyy-MM-dd'), +r[6] || 0, +r[7] || 0, String(r[8]), String(r[9])]);
  });
  return out_({ ok: true, hist: H, stock: S, trans: T, aged: A });
}

/** action: save | delete (giao dịch treo) · saveStock | deleteStock (tồn kho) · wa */
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (!/^(save|delete)(Stock|Trans|Aged)?$|^wa$/.test(d.action)) return out_({ ok: false, error: 'action' });
  if (/^(save|delete)/.test(d.action) && !/^\d{4}-\d{2}$/.test(d.month)) return out_({ ok: false, error: 'month' });
  if (/^save/.test(d.action) && !(Array.isArray(d.rows) && d.rows.length)) return out_({ ok: false, error: 'no rows' });
  const ADMIN_KEY = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!ADMIN_KEY || d.key !== ADMIN_KEY) return out_({ ok: false, error: 'not admin' });
  if (d.action === 'wa') return out_(wa_(d.to, d.text));
  const [name, hd] = CFG[String(d.action).replace(/^(save|delete)/, '')] || CFG[''];
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const keep = vals_(name, hd).filter(r => mon_(r[0]) !== d.month).map(r => r.map((x, i) =>
      i === 0 ? mon_(x) : (TEXT_COLS[name].includes(i + 1) ? fm_(x, name === TL && i === 5 ? 'yyyy-MM-dd' : 'dd/MM/yyyy') : (i === hd.length - 1 ? fm_(x, 'yyyy-MM-dd HH:mm') : x))));
    if (/^save/.test(d.action)) keep.push(...d.rows);
    keep.sort((a, b) => String(b[0]).localeCompare(String(a[0])) || String(a[1]).localeCompare(String(b[1])));
    rewrite_(name, hd, keep);
    if (name === SH) summary_(keep);
    return out_({ ok: true, rows: keep.length });
  } finally { lock.releaseLock(); }
}
function rewrite_(name, hd, rows) {
  // ghi đè bản mới trước, chỉ xóa phần dòng thừa sau cùng: lỗi giữa chừng cũng không mất lịch sử
  const s = sheet_(name, hd), old = s.getLastRow();
  s.getRange(1, 1, 1, hd.length).setValues([hd]).setFontWeight('bold');
  if (rows.length) {
    TEXT_COLS[name].forEach(c => s.getRange(2, c, rows.length, 1).setNumberFormat('@'));
    s.getRange(2, 1, rows.length, hd.length).setValues(rows.map(r => hd.map((_, i) => r[i] ?? '')));
    SpreadsheetApp.flush();
  }
  if (old > rows.length + 1) s.getRange(rows.length + 2, 1, old - rows.length - 1, hd.length).clearContent();
  s.setFrozenRows(1);
}
function summary_(rows) {
  const ss = SpreadsheetApp.getActive();
  const s = ss.getSheetByName(SUM) || ss.insertSheet(SUM);
  const M = {};
  rows.forEach(r => {
    const k = r[0] + '|' + r[1], o = M[k] || (M[k] = { m: r[0], b: r[1], tx: {}, items: 0, qty: 0, max: 0 });
    if (!(r[2] in o.tx)) { o.tx[r[2]] = +r[4] || 0; o.qty += +r[12] || 0; }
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
  const send = body => {
    const r = UrlFetchApp.fetch('https://graph.facebook.com/v21.0/' + p.getProperty('PHONE_ID') + '/messages', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + p.getProperty('TOKEN') },
      payload: JSON.stringify(Object.assign({ messaging_product: 'whatsapp', to }, body))
    });
    let j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) {}
    return { ok: r.getResponseCode() < 300, code: j.error && j.error.code, res: r.getContentText() };
  };
  if (!p.getProperty('PHONE_ID') || !p.getProperty('TOKEN')) return { ok: false, error: 'Chưa cài PHONE_ID / TOKEN' };
  // 1) Tin văn bản tự do (chỉ được khi người nhận đã nhắn cho số doanh nghiệp trong 24 giờ)
  let r = send({ type: 'text', text: { body: String(text).slice(0, 4096) } });
  // 2) Ngoài 24 giờ (lỗi 131047) → gửi template đã duyệt nếu có WA_TEMPLATE (1 biến {{1}} trong thân)
  const tpl = p.getProperty('WA_TEMPLATE');
  if (!r.ok && tpl && (r.code === 131047 || r.code === 131026 || /24/.test(r.res))) {
    const param = String(text).replace(/[\r\n\t]+/g, ' | ').replace(/ {4,}/g, '   ').slice(0, 1000);
    r = send({ type: 'template', template: { name: tpl, language: { code: p.getProperty('WA_LANG') || 'vi' },
      components: [{ type: 'body', parameters: [{ type: 'text', text: param }] }] } });
    r.via = 'template';
  }
  return r;
}
