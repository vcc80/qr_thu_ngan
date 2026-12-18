/**
 * MÁY CHỦ LƯU DỮ LIỆU – QR THU NGÂN (Google Apps Script)
 * Dán toàn bộ file này vào Extensions > Apps Script của một Google Sheet trống.
 * Chạy hàm setup() một lần, sau đó Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). Xem HUONG_DAN.md.
 */

const SERVER_VER = 'v33 - 18/12 (chi tiết + ghi phím)';

const SHEETS = {
  Config:   ['khoa', 'giatri'],
  ChiNhanh: ['ma', 'ten', 'bin', 'sotk', 'tentk', 'nganhang', 'ip'],
  Quay:     ['ma', 'chinhanh', 'ten'],
  ThuNgan:  ['ten', 'chinhanh'],
  Buoi:     ['ten', 'tu', 'den'],
  GiaoDich: ['id', 'thoigian', 'ngay', 'buoi', 'chinhanh', 'quay', 'thungan', 'mabn', 'hoten',
             'sotien', 'noidung', 'trangthai', 'sothamchieu', 'tienve', 'thoigianve', 'ghichu'],
  // ----- Theo dõi thao tác -----
  May:      ['id', 'tenmay', 'vitri', 'chinhanh', 'lancuoi', 'lancuoistr', 'ungdung', 'manhinh', 'ranhgiay', 'thaotaccuoi', 'phienhomnay', 'buochomnay', 'phienban', 'ip'],
  Phien:    ['ngay', 'may', 'chinhanh', 'ungdung', 'manhinh', 'batdau', 'ketthuc', 'giay', 'sobuoc', 'chuoi', 'thongbao', 'chitiet']
};
const CONFIG_TABLES = ['ChiNhanh', 'Quay', 'ThuNgan', 'Buoi'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight('bold');
    sh.getRange(1, 1, sh.getMaxRows(), SHEETS[name].length).setNumberFormat('@'); // lưu dạng chữ
    sh.setFrozenRows(1);
  });
  const cfg = ss.getSheetByName('Config');
  if (cfg.getLastRow() < 2) {
    const key = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    cfg.getRange(2, 1, 2, 2).setValues([['maTruyCap', key], ['matKhauAdmin', 'admin123']]);
  }
  ['tt_giaTriO:1', 'tt_phanMemKhac:1', 'tt_ghiPhim:0', 'tt_chiTiet:0', 'tt_giuNgay:30'].forEach(kv => {
    const [k, v] = kv.split(':');
    if (!read_('Config').some(r => r.khoa === k)) cfg.appendRow([k, v]);
  });
  // Dọn dữ liệu theo dõi cũ mỗi đêm
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'donDepPhien'))
    ScriptApp.newTrigger('donDepPhien').timeBased().everyDays(1).atHour(2).create();
  const buoi = ss.getSheetByName('Buoi');
  if (buoi.getLastRow() < 2) buoi.getRange(2, 1, 2, 3).setValues([['Sáng', '00:00', '12:00'], ['Chiều', '12:00', '23:59']]);
  const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Trang tính1');
  if (s1 && ss.getSheets().length > 1) ss.deleteSheet(s1);
}

/* ---------- tiện ích ---------- */
function sheet_(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function read_(n) {
  const sh = sheet_(n), last = sh.getLastRow(), cols = SHEETS[n];
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, cols.length).getValues()
    .filter(r => r.some(v => v !== ''))
    .map(r => { const o = {}; cols.forEach((c, i) => o[c] = String(r[i])); return o; });
}
function write_(n, rows) {
  const sh = sheet_(n), cols = SHEETS[n], last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, cols.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, cols.length).setValues(rows.map(o => cols.map(c => o[c] == null ? '' : String(o[c]))));
}
function donDepPhien() {
  const sh = sheet_('Phien'), last = sh.getLastRow(); if (last < 2) return;
  const keep = Number(cfg_('tt_giuNgay') || 30);
  const lim = Utilities.formatDate(new Date(Date.now() - keep * 86400000), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
  const days = sh.getRange(2, 1, last - 1, 1).getValues();
  let n = 0; while (n < days.length && String(days[n][0]) < lim) n++;   // dữ liệu ghi theo thứ tự thời gian
  if (n) sh.deleteRows(2, n);
}
function readTail_(n, maxRows) {     // đọc các dòng cuối (nhanh khi bảng lớn)
  const sh = sheet_(n), last = sh.getLastRow(), cols = SHEETS[n];
  if (last < 2) return [];
  const start = Math.max(2, last - maxRows + 1);
  return sh.getRange(start, 1, last - start + 1, cols.length).getValues()
    .map(r => { const o = {}; cols.forEach((c, i) => o[c] = String(r[i])); return o; });
}
function opts_() { return { giaTriO: cfg_('tt_giaTriO') !== '0', phanMemKhac: cfg_('tt_phanMemKhac') !== '0', ghiPhim: cfg_('tt_ghiPhim') === '1', chiTiet: cfg_('tt_chiTiet') === '1', giuNgay: Number(cfg_('tt_giuNgay') || 30) }; }
function cfg_(k) { const r = read_('Config').find(x => x.khoa === k); return r ? r.giatri : ''; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() { return out_({ ok: true, msg: 'Máy chủ QR thu ngân đang chạy', ver: SERVER_VER }); }

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, err: 'Sai dữ liệu' }); }
  const isAdmin = req.pass && req.pass === cfg_('matKhauAdmin');
  const isQuay = isAdmin || (req.key && req.key === cfg_('maTruyCap'));
  if (!isQuay) return out_({ ok: false, err: 'Sai mã truy cập / mật khẩu' });
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    return out_(handle_(req, isAdmin));
  } catch (err) {
    return out_({ ok: false, err: String(err) });
  } finally { try { lock.releaseLock(); } catch (e2) {} }
}

function handle_(req, isAdmin) {
  switch (req.action) {
    case 'config':
      return { ok: true, admin: isAdmin, ver: SERVER_VER, data: {
        ChiNhanh: read_('ChiNhanh'), Quay: read_('Quay'), ThuNgan: read_('ThuNgan'), Buoi: read_('Buoi') } };

    case 'addTx': {
      const t = req.tx, cols = SHEETS.GiaoDich;
      t.trangthai = t.trangthai || 'Chờ';
      sheet_('GiaoDich').appendRow(cols.map(c => t[c] == null ? '' : String(t[c])));
      return { ok: true };
    }

    case 'listTx': {
      let rows = read_('GiaoDich').filter(r => r.ngay >= req.from && r.ngay <= req.to);
      if (req.chinhanh) rows = rows.filter(r => r.chinhanh === req.chinhanh);
      if (req.quay) rows = rows.filter(r => r.quay === req.quay);
      return { ok: true, rows };
    }

    case 'addThuNgan': {         // nhân viên tự thêm tên của mình
      const ten = String(req.ten || '').trim().slice(0, 60), cn = String(req.chinhanh || '').trim();
      if (ten.length < 2) return { ok: false, err: 'Tên không hợp lệ' };
      const rows = read_('ThuNgan');
      if (!rows.some(r => r.ten.toLowerCase() === ten.toLowerCase() && (r.chinhanh === cn || !r.chinhanh)))
        sheet_('ThuNgan').appendRow([ten, cn]);
      return { ok: true };
    }

    case 'agent': {              // máy theo dõi gửi dữ liệu mỗi phút
      const m = req.may || {}, lv = req.live || {};
      if (!m.id) return { ok: false, err: 'Thiếu mã máy' };
      const sh = sheet_('May'), rows = read_('May'), cols = SHEETS.May;
      let i = rows.findIndex(r => r.id === m.id);
      const nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
      const nowMs = String(Date.now());
      const rec = i >= 0 ? rows[i] : { id: m.id, tenmay: m.tenmay || '', vitri: m.vitri || '', chinhanh: m.chinhanh || '' };
      if (i < 0 || Number(m.doiten)) rec.vitri = m.vitri || rec.vitri || '';
      if (i < 0) rec.chinhanh = m.chinhanh || '';
      if (m.ip) rec.ip = m.ip;
      if (!rec.chinhanh && rec.ip) {          // tự gán chi nhánh theo IP nhà mạng
        const cnIp = read_('ChiNhanh').find(c => String(c.ip).split(/[ ,;]+/).indexOf(rec.ip) >= 0);
        const same = rows.find(r => r.ip === rec.ip && r.chinhanh && r.id !== rec.id);
        rec.chinhanh = cnIp ? cnIp.ma : (same ? same.chinhanh : '');
      }
      Object.assign(rec, { lancuoi: nowMs, lancuoistr: nowStr, ungdung: lv.ungdung || '', manhinh: lv.manhinh || '', ranhgiay: lv.ranhgiay || 0,
        thaotaccuoi: lv.thaotaccuoi || '', phienhomnay: lv.phienhomnay || 0, buochomnay: lv.buochomnay || 0, phienban: m.phienban || '' });
      const vals = [cols.map(c => rec[c] == null ? '' : String(rec[c]))];
      if (i >= 0) sh.getRange(i + 2, 1, 1, cols.length).setValues(vals); else sh.appendRow(vals[0]);
      const ph = (req.phien || []).slice(0, 500);
      if (ph.length) {
        const pc = SHEETS.Phien, ps = sheet_('Phien');
        ps.getRange(ps.getLastRow() + 1, 1, ph.length, pc.length).setNumberFormat('@')
          .setValues(ph.map(p => pc.map(c => c === 'may' ? m.id : c === 'chinhanh' ? rec.chinhanh : String(p[c] == null ? '' : p[c]).slice(0, 2000))));
      }
      return { ok: true, opts: opts_(), vitri: rec.vitri, tenmay: rec.tenmay };
    }

    case 'monitor': {
      if (!isAdmin) return { ok: false, err: 'Cần mật khẩu admin' };
      let ph = readTail_('Phien', Number(req.maxRows || 30000)).filter(r => r.ngay >= req.from && r.ngay <= req.to);
      if (req.chinhanh) ph = ph.filter(r => r.chinhanh === req.chinhanh);
      const nowMsNum = Date.now();
      const mays = read_('May').map(m => { const ms = Number(m.lancuoi); m.ageSec = ms > 0 ? Math.round((nowMsNum - ms) / 1000) : 999999; return m; });
      return { ok: true, ver: SERVER_VER, may: mays, phien: ph, opts: opts_(),
        now: Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss') };
    }

    case 'saveMay': {            // đổi tên / vị trí / chi nhánh máy, hoặc xoá máy
      if (!isAdmin) return { ok: false, err: 'Cần mật khẩu admin' };
      const sh = sheet_('May'), rows = read_('May'), cols = SHEETS.May;
      const i = rows.findIndex(r => r.id === req.id);
      if (i < 0) return { ok: false, err: 'Không thấy máy' };
      if (req.xoa) { sh.deleteRow(i + 2); return { ok: true }; }
      ['tenmay', 'vitri', 'chinhanh'].forEach(k => { if (req[k] != null) rows[i][k] = String(req[k]); });
      sh.getRange(i + 2, 1, 1, cols.length).setValues([cols.map(c => rows[i][c])]);
      return { ok: true };
    }

    case 'saveOpts': {
      if (!isAdmin) return { ok: false, err: 'Cần mật khẩu admin' };
      const sh = sheet_('Config'), rows = read_('Config');
      Object.keys(req.opts || {}).forEach(k => {
        if (['tt_giaTriO', 'tt_phanMemKhac', 'tt_ghiPhim', 'tt_chiTiet', 'tt_giuNgay'].indexOf(k) < 0) return;
        const i = rows.findIndex(r => r.khoa === k);
        if (i >= 0) sh.getRange(i + 2, 2).setValue(String(req.opts[k])); else sh.appendRow([k, String(req.opts[k])]);
      });
      return { ok: true };
    }

    case 'setStatus': {           // thu ngân bấm tay "Đã nhận"
      const sh = sheet_('GiaoDich'), rows = read_('GiaoDich'), cols = SHEETS.GiaoDich;
      const i = rows.findIndex(r => r.id === String(req.id));
      if (i < 0) return { ok: false, err: 'Không tìm thấy giao dịch' };
      sh.getRange(i + 2, cols.indexOf('trangthai') + 1).setValue(req.trangthai);
      return { ok: true };
    }

    /* ----- chỉ admin ----- */
    case 'saveConfig': {
      if (!isAdmin) return { ok: false, err: 'Cần mật khẩu admin' };
      if (CONFIG_TABLES.indexOf(req.table) < 0) return { ok: false, err: 'Bảng không hợp lệ' };
      write_(req.table, req.rows || []);
      return { ok: true };
    }

    case 'applyMatch': {          // lưu kết quả dò sổ phụ
      if (!isAdmin) return { ok: false, err: 'Cần mật khẩu admin' };
      const sh = sheet_('GiaoDich'), rows = read_('GiaoDich'), cols = SHEETS.GiaoDich;
      const idx = {}; rows.forEach((r, i) => idx[r.id] = i);
      (req.updates || []).forEach(u => {
        const i = idx[String(u.id)]; if (i == null) return;
        const r = rows[i];
        ['trangthai', 'sothamchieu', 'tienve', 'thoigianve', 'ghichu'].forEach(k => { if (u[k] != null) r[k] = String(u[k]); });
        sh.getRange(i + 2, 1, 1, cols.length).setValues([cols.map(c => r[c])]);
      });
      return { ok: true, n: (req.updates || []).length };
    }

    case 'getKey':
      if (!isAdmin) return { ok: false, err: 'Cần mật khẩu admin' };
      return { ok: true, key: cfg_('maTruyCap') };
  }
  return { ok: false, err: 'Lệnh không hợp lệ' };
}
