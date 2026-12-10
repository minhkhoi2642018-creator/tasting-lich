/**
 * TASTING xếp ca: kho dữ liệu chung trên Google Trang tính.
 * Dán toàn bộ tệp này vào Tiện ích mở rộng → Apps Script, rồi Triển khai → Ứng dụng web
 * (Thực thi với tư cách: Tôi · Ai có quyền truy cập: Bất kỳ ai).
 *
 * Trang tính "docs": cột A đường dẫn, B phiên bản (ms), C trở đi là JSON cắt nhỏ (mỗi ô bắt đầu bằng ~).
 * Trang tính "pins": mã PIN của nhân viên (đã băm). Xóa một hàng để đặt lại PIN người đó.
 * Mã quản lý: lần đăng nhập quản lý đầu tiên đặt mã; muốn đổi thì xóa thuộc tính OWNER_KEY
 * trong Cài đặt dự án → Thuộc tính tập lệnh, rồi đăng nhập lại với mã mới.
 *
 * Nhiều quán (12/2026): yêu cầu gửi kèm `shop`. Quán TASTING (không gửi shop) giữ đường dẫn cũ;
 * quán khác lưu dưới "q/<mã quán>/..." và PIN theo "<mã quán>.<mã nhân viên>". Danh sách quán ở "quan/ds".
 * Mã quản lý dùng chung cho mọi quán.
 */
var CHUNK = 45000, MAX_DOC = 600000, MAX_STAFF_DOC = 30000;
var ID = /^[A-Za-z0-9_-]{1,40}$/;
var SHOP = /^[a-z0-9][a-z0-9-]{0,29}$/;
var PATH = /^(quan\/ds|lich\/(congbo|off)|offreq\/[A-Za-z0-9_-]{1,40}|offpub\/[A-Za-z0-9_-]{1,40}|data\/users\/owner\/tasting)$/;
var COLS = { offreq: true, offpub: true };

function doGet() {
  return out({ ok: true, app: 'tasting', at: Date.now() });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, code: 'bad', msg: 'Yêu cầu hỏng' }); }
  try {
    var who = identify(req);
    if (req.op === 'whoami') return out({ ok: true, owner: who.owner, hasKey: !!prop('OWNER_KEY') });
    if (req.op === 'login') return out(login(req));
    if (req.op === 'pull') return out(pull(req, who));
    if (req.op === 'set') return out(setDoc(req, who));
    return out({ ok: false, code: 'bad', msg: 'Lệnh lạ' });
  } catch (err) {
    return out({ ok: false, code: err.code || 'error', msg: String(err.message || err) });
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function fail(code, msg) { var e = new Error(msg); e.code = code; throw e; }
function prop(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function hash(s) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'tasting:' + s, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join('');
}

function identify(req) {
  var k = prop('OWNER_KEY'), owner = !!(k && req.key && hash(String(req.key)) === k);
  var uid = typeof req.uid === 'string' && ID.test(req.uid) ? req.uid : '';
  var shop = typeof req.shop === 'string' && SHOP.test(req.shop) && req.shop !== 'tasting' ? req.shop : '';
  return { owner: owner, uid: uid, pin: typeof req.pin === 'string' ? req.pin : '', shop: shop, pinId: uid && shop ? shop + '.' + uid : uid };
}

// Đường dẫn lưu trong trang tính: quán khác TASTING nằm dưới q/<mã quán>/. Danh sách quán dùng chung.
function store(path, who) {
  return path === 'quan/ds' || !who.shop ? path : 'q/' + who.shop + '/' + path;
}

// Lần đầu (chưa có mã) thì mã gửi lên trở thành mã quản lý.
function login(req) {
  var key = String(req.key || '');
  if (key.length < 4 || key.length > 64) fail('key', 'Mã quản lý cần 4–64 ký tự.');
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var k = prop('OWNER_KEY');
    if (!k) { PropertiesService.getScriptProperties().setProperty('OWNER_KEY', hash(key)); return { ok: true, owner: true, created: true }; }
    if (hash(key) !== k) fail('key', 'Sai mã quản lý.');
    return { ok: true, owner: true };
  } finally { lock.releaseLock(); }
}

function sheet(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, 3).setValues([name === 'pins' ? ['Mã nhân viên', 'PIN (đã băm)', 'Đặt lúc'] : ['Đường dẫn', 'Phiên bản', 'Dữ liệu JSON']]); sh.setFrozenRows(1); }
  return sh;
}

function readAll() {
  var sh = sheet('docs'), n = sh.getLastRow() - 1, m = Math.max(3, sh.getLastColumn()), map = {};
  if (n < 1) return map;
  var rows = sh.getRange(2, 1, n, m).getValues();
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i], path = String(r[0] || '');
    if (!path) continue;
    map[path] = { row: i + 2, ver: Number(r[1]) || 0, raw: r };
  }
  return map;
}
function body(rec) { var s = ''; for (var i = 2; i < rec.raw.length; i++) s += String(rec.raw[i] || '').replace(/^~/, ''); try { return JSON.parse(s); } catch (e) { return null; } }

// Trả về '' nếu được đọc, không thì mã lý do.
function readCheck(path, who) {
  if (who.owner || path === 'quan/ds') return '';
  if (path === 'lich/congbo' || path === 'lich/off' || path.indexOf('offpub/') === 0) return '';
  if (path.indexOf('offreq/') === 0 && path === 'offreq/' + who.uid) {
    try { pinOk(who, false); return ''; } catch (e) { return e.code || 'pin'; }
  }
  return 'denied';
}

// PIN nhân viên: chưa đặt thì ai chọn tên đó cũng đọc được (đơn rỗng); lần gửi đầu đặt PIN.
function pinOk(who, claim) {
  if (!who.uid) return false;
  var sh = sheet('pins'), n = sh.getLastRow() - 1, rows = n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [];
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === who.pinId) {
    if (hash(who.pinId + ':' + who.pin) === String(rows[i][1])) return true;
    fail('pin', 'Sai mã PIN.');
  }
  if (!claim) return true;
  if (!/^\d{4,6}$/.test(who.pin)) fail('pin', 'Cần mã PIN 4–6 số.');
  sh.appendRow([who.pinId, hash(who.pinId + ':' + who.pin), new Date()]);
  return true;
}

function pull(req, who) {
  var all = readAll(), docs = {}, cols = {}, vers = req.vers || {};
  (req.docs || []).slice(0, 20).forEach(function (path) {
    if (!PATH.test(path)) return;
    var why = readCheck(path, who);
    if (why) { docs[path] = { denied: true, code: why }; return; }
    var rec = all[store(path, who)];
    if (!rec) { docs[path] = { exists: false, ver: 0 }; return; }
    if (Number(vers[path]) === rec.ver) { docs[path] = { same: true, ver: rec.ver }; return; }
    docs[path] = { exists: true, ver: rec.ver, data: body(rec) };
  });
  (req.cols || []).slice(0, 5).forEach(function (col) {
    if (!COLS[col]) return;
    if (col === 'offreq' && !who.owner) { cols[col] = { denied: true }; return; }
    var list = [], pre = store(col, who) + '/';
    Object.keys(all).forEach(function (path) {
      if (path.indexOf(pre) !== 0) return;
      var rec = all[path];
      list.push({ id: path.slice(pre.length), ver: rec.ver, data: body(rec) });
    });
    cols[col] = { docs: list };
  });
  return { ok: true, owner: who.owner, docs: docs, cols: cols, at: Date.now() };
}

function setDoc(req, who) {
  var path = String(req.path || '');
  if (!PATH.test(path)) fail('bad', 'Đường dẫn không hợp lệ.');
  var json = JSON.stringify(req.data === undefined ? null : req.data);
  if (!who.owner) {
    if (path !== 'offreq/' + who.uid && path !== 'offpub/' + who.uid) fail('denied', 'Không có quyền ghi.');
    if (json.length > MAX_STAFF_DOC) fail('big', 'Dữ liệu quá lớn.');
  }
  if (json.length > MAX_DOC) fail('big', 'Dữ liệu quá lớn.');
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    if (!who.owner) pinOk(who, true);
    var all = readAll(), sh = sheet('docs'), ver = Date.now(), parts = [], key = store(path, who);
    if (all[key] && all[key].ver >= ver) ver = all[key].ver + 1;
    for (var i = 0; i < json.length; i += CHUNK) parts.push('~' + json.slice(i, i + CHUNK));
    if (!parts.length) parts.push('~');
    var row = all[key] ? all[key].row : sh.getLastRow() + 1, old = all[key] ? all[key].raw.length : 0;
    var vals = [key, ver].concat(parts);
    while (vals.length < old) vals.push('');
    if (sh.getMaxColumns() < vals.length) sh.insertColumnsAfter(sh.getMaxColumns(), vals.length - sh.getMaxColumns());
    sh.getRange(row, 1, 1, vals.length).setNumberFormat('@').setValues([vals]);
    return { ok: true, ver: ver };
  } finally { lock.releaseLock(); }
}
