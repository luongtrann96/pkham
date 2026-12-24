/**
 * PHÒNG KHÁM – lưu và đồng bộ dữ liệu lên Google Drive của chính bác sĩ.
 *
 * Cài đặt (làm một lần):
 *   1. Trong phần mềm phòng khám: Cài đặt → Đồng bộ Google Drive → "Chép đoạn mã".
 *   2. Vào script.google.com → Dự án mới → xóa hết chữ có sẵn → dán → bấm Lưu.
 *   3. Triển khai → Triển khai mới → Ứng dụng web → Thực thi: Tôi · Người có quyền truy cập: Bất kỳ ai
 *      → Triển khai → cho phép quyền → chép URL (đuôi /exec).
 *   4. Dán URL vào phần mềm và bấm Kết nối.
 *
 * Dữ liệu nằm trong thư mục "PhongKham_DuLieu" trên Drive. Đừng chia sẻ thư mục này,
 * đừng sửa tay bảng tính, và không đưa mã bí mật cho người ngoài.
 */
var MA_SAN = '';       // mã bí mật: phần mềm tự điền khi bấm "Chép đoạn mã"
var THU_MUC = 'PhongKham_DuLieu';
var SO_O = 8;          // số ô tối đa cho một mục (mỗi ô 45.000 ký tự)
var CO_O = 45000;
var GIU_BAN_NGAY = 14; // giữ bản sao lưu 14 ngày gần nhất

function caiDat() {
  var P = PropertiesService.getScriptProperties();
  var key = MA_SAN || P.getProperty('KEY');
  if (!key) {
    key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 32);
    P.setProperty('KEY', key);
  }
  bang_();
  Logger.log('MÃ BÍ MẬT (dán vào phần mềm): ' + key);
}

function thuMuc_() {
  var it = DriveApp.getFoldersByName(THU_MUC);
  while (it.hasNext()) { var f = it.next(); if (!f.isTrashed()) return f; }
  return DriveApp.createFolder(THU_MUC);
}

function bang_() {
  var P = PropertiesService.getScriptProperties();
  var id = P.getProperty('SHEET');
  if (id) {
    try { if (!DriveApp.getFileById(id).isTrashed()) return SpreadsheetApp.openById(id); } catch (e) {}
  }
  var ss = SpreadsheetApp.create(THU_MUC);
  DriveApp.getFileById(ss.getId()).moveTo(thuMuc_());
  var sh = ss.getSheets()[0];
  sh.getRange(1, 1, 1, 4).setValues([['ma', 'thu_tu', 'luc_sua', 'da_xoa']]);
  P.setProperty('SHEET', ss.getId());
  return ss;
}

function saoLuu_(ss) {
  var P = PropertiesService.getScriptProperties();
  var ngay = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
  if (P.getProperty('NGAY') === ngay) return;
  try {
    var tm = thuMuc_();
    DriveApp.getFileById(ss.getId()).makeCopy('saoluu-' + ngay, tm);
    var it = tm.getFiles(), ds = [];
    while (it.hasNext()) { var f = it.next(); if (f.getName().indexOf('saoluu-') === 0 && !f.isTrashed()) ds.push(f); }
    ds.sort(function (a, b) { return a.getName() < b.getName() ? 1 : -1; });
    for (var i = GIU_BAN_NGAY; i < ds.length; i++) ds[i].setTrashed(true);
    P.setProperty('NGAY', ngay);
  } catch (e) {}
}

function tra_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return tra_({ ok: true, msg: 'Phong kham: san sang' }); }

function doPost(e) {
  var q;
  try { q = JSON.parse(e.postData.contents); } catch (x) { return tra_({ ok: false, err: 'bad' }); }
  var key = MA_SAN || PropertiesService.getScriptProperties().getProperty('KEY');
  if (!key || q.key !== key) return tra_({ ok: false, err: 'key' });
  var khoa = LockService.getScriptLock();
  if (!khoa.tryLock(25000)) return tra_({ ok: false, err: 'busy' });
  try { return tra_(dongBo_(q)); }
  catch (x) { return tra_({ ok: false, err: String(x) }); }
  finally { khoa.releaseLock(); }
}

function dongBo_(q) {
  var ss = bang_(), sh = ss.getSheets()[0], ds = ss.getId();
  if (q.ds && q.ds !== ds) return { ok: true, ds: ds, reset: true };
  var n = sh.getLastRow() - 1;
  var meta = n > 0 ? sh.getRange(2, 1, n, 4).getValues() : [];
  var vt = {}, max = 0, i;
  for (i = 0; i < meta.length; i++) { vt['$' + meta[i][0]] = i; if (Number(meta[i][1]) > max) max = Number(meta[i][1]); }
  var since = Number(q.since) || 0;
  if (since > max) return { ok: true, ds: ds, reset: true };

  var accepted = [], xungDot = [], bo = {}, sua = {}, them = [];
  var changes = q.changes || [];
  if (changes.length) saoLuu_(ss);
  changes.forEach(function (c) {
    var at = vt['$' + c.k], del = c.del ? 1 : 0;
    if (at !== undefined) {
      var cu = Number(meta[at][2]);
      if (cu === c.u && Number(meta[at][3]) === del) { accepted.push(c.k); bo['$' + c.k] = 1; return; }
      if (c.base !== cu) { xungDot.push(at); bo['$' + c.k] = 1; return; }
    }
    var s = del ? '' : JSON.stringify(c.d), o = [];
    if (s.length > SO_O * CO_O) throw new Error('Muc qua lon: ' + c.k);
    for (var j = 0; j < SO_O; j++) o.push(j * CO_O < s.length ? '~' + s.substr(j * CO_O, CO_O) : '');
    max++;
    var row = [c.k, max, c.u, del].concat(o);
    if (at !== undefined) sua[at] = row; else them.push(row);
    accepted.push(c.k); bo['$' + c.k] = 1;
  });

  Object.keys(sua).forEach(function (at) {
    var r = sh.getRange(Number(at) + 2, 1, 1, 4 + SO_O);
    r.setNumberFormat('@'); r.setValues([sua[at]]);
    meta[at] = sua[at].slice(0, 4);
  });
  if (them.length) {
    var dau = meta.length + 2, can = dau + them.length - 1;
    if (can > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), can - sh.getMaxRows() + 500);
    var r2 = sh.getRange(dau, 1, them.length, 4 + SO_O);
    r2.setNumberFormat('@'); r2.setValues(them);
    them.forEach(function (row) { meta.push(row.slice(0, 4)); });
  }

  var chon = [];
  for (i = 0; i < meta.length; i++) if (Number(meta[i][1]) > since && !bo['$' + meta[i][0]]) chon.push(i);
  chon.sort(function (a, b) { return Number(meta[a][1]) - Number(meta[b][1]); });
  var more = chon.length > 300;
  if (more) chon = chon.slice(0, 300);

  var canDoc = chon.concat(xungDot), tat = null;
  if (canDoc.length > 20) tat = sh.getRange(2, 5, meta.length, SO_O).getValues();
  var docDong = function (at) {
    var o = tat ? tat[at] : sh.getRange(at + 2, 5, 1, SO_O).getValues()[0];
    var s = '';
    for (var j = 0; j < SO_O; j++) if (o[j]) s += String(o[j]).slice(1);
    var del = Number(meta[at][3]);
    return { k: meta[at][0], u: Number(meta[at][2]), del: del, d: del ? null : JSON.parse(s) };
  };
  var rows = [], dai = 0, cuoi = since;
  for (i = 0; i < chon.length; i++) {
    var d = docDong(chon[i]);
    rows.push(d); cuoi = Number(meta[chon[i]][1]);
    dai += d.d ? JSON.stringify(d.d).length : 50;
    if (dai > 1500000 && i < chon.length - 1) { more = true; break; }
  }
  return { ok: true, ds: ds, rev: more ? cuoi : max, more: more, rows: rows, accepted: accepted, conflicts: xungDot.map(docDong) };
}
