/**
 * Guangyu Hanyu · 新年盲盒 Tết 2027
 * Máy bốc thăm "rút phiếu trong thùng" cho trang mở túi gấm.
 *
 * Cách dùng (chỉ làm 1 lần):
 *  1. Chạy hàm caiDat()  → tạo các trang "Cài đặt", "Giải thưởng", "Kết quả", "Thử nghiệm".
 *     Mặc định ở chế độ THỬ NGHIỆM: bạn bè bốc bao nhiêu lần cũng được, ghi vào trang "Thử nghiệm".
 *     Khi chạy thật: menu  Lì xì Tết → Chuyển sang chính thức  (tự xóa dữ liệu thử).
 *  2. Triển khai → Tùy chọn triển khai mới → Ứng dụng web
 *     (Thực thi với tư cách: Tôi · Ai có quyền truy cập: Bất kỳ ai).
 *  3. Gửi link Ứng dụng web cho Claude, hoặc dán vào dòng  api: ""  trong index.html.
 *
 * Thầy sửa số phiếu ở cột "Số phiếu" của trang "Giải thưởng" bất cứ lúc nào.
 */

const SH_GIAI = 'Giải thưởng';
const SH_KQ = 'Kết quả';
const SH_THU = 'Thử nghiệm';
const SH_CD = 'Cài đặt';
const CHINH_THUC = 'Chính thức';
const THU_NGHIEM = 'Thử nghiệm';
const HET_HAN = new Date('2027-02-21T00:00:00+07:00'); // hết Rằm tháng Giêng (20/02/2027)
const MAC_DINH = '05'; // khi thùng hết phiếu: giảm 5%

/* ---------- Cài đặt lần đầu ---------- */
function caiDat() {
  const ss = SpreadsheetApp.getActive();

  const cd = ss.getSheetByName(SH_CD) || ss.insertSheet(SH_CD, 0);
  cd.clear();
  cd.getRange('A1:B1').setValues([['Chế độ', THU_NGHIEM]]);
  cd.getRange('B1').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList([THU_NGHIEM, CHINH_THUC], true).build())
    .setFontWeight('bold').setBackground('#FFF0C4');
  cd.getRange('A1').setFontWeight('bold');
  cd.getRange('A3').setValue('Thử nghiệm: ai cũng bốc bao nhiêu lần cũng được, kết quả ghi vào trang "Thử nghiệm", không tính vào thùng phiếu thật.').setFontStyle('italic');
  cd.getRange('A4').setValue('Chính thức: mỗi số Zalo bốc 1 lần, kết quả ghi vào trang "Kết quả". Dùng menu  Lì xì Tết → Chuyển sang chính thức  để chuyển và xóa dữ liệu thử.').setFontStyle('italic');
  cd.setColumnWidth(1, 120); cd.setColumnWidth(2, 160);

  const g = ss.getSheetByName(SH_GIAI) || ss.insertSheet(SH_GIAI);
  g.clear();
  g.getRange('A:A').setNumberFormat('@');
  const rows = [
    ['Mã', 'Tên giải', 'Số phiếu', 'Đã trúng', 'Còn lại', 'Đã rút (thử nghiệm)'],
    ['AN',   'Túi ẩn – giảm 20% học phí', 1],
    ['L168', 'Lì xì 168.000đ (一路发)',   1],
    ['L66',  'Lì xì 66.000đ (六六大顺)',  5],
    ['1B',   'Tặng thêm 1 buổi học',      7],
    ['10',   'Giảm 10% học phí',          8],
    ['08',   'Giảm 8% học phí',           11],
    ['05',   'Giảm 5% học phí',           11]
  ];
  g.getRange(1, 1, rows.length, 6).setValues(rows.map(r => r.concat(Array(6 - r.length).fill(''))));
  const n = rows.length;
  g.getRange(n + 1, 2).setValue('Tổng');
  g.getRange(n + 1, 1, 1, 6).setFontWeight('bold');
  g.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#8E0F1A').setFontColor('#FFF7E6');
  g.getRange(2, 1, n - 1, 6).setBackground('#FFF7E6');
  g.getRange(2, 6, n - 1, 1).setFontColor('#8a6a3a');
  g.getRange(2, 3, n - 1, 1).setBackground('#FFFFFF').setFontWeight('bold');
  g.setFrozenRows(1);
  g.autoResizeColumns(1, 6);
  g.getRange(n + 3, 1).setValue('Thầy chỉ sửa cột "Số phiếu" (ô trắng). "Đã trúng", "Còn lại" và "Đã rút (thử nghiệm)" tự cập nhật sau mỗi lượt mở túi. Khi thùng hết phiếu, túi sẽ là giảm 5%.').setFontStyle('italic');

  [SH_KQ, SH_THU].forEach((ten, idx) => {
    const k = ss.getSheetByName(ten) || ss.insertSheet(ten);
    if (k.getLastRow() === 0) {
      k.appendRow(['Thời gian', 'Tên', 'Số Zalo', 'Túi số', 'Mã giải', 'Giải', 'Mã quà', 'Mã tặng người thân',
                   'Đã liên hệ / đã trao', 'Người thân đã dùng mã (ghi tên)']);
    }
    ['C:C', 'E:E'].forEach(a => k.getRange(a).setNumberFormat('@'));
    k.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground(idx ? '#5D6F73' : '#8E0F1A').setFontColor('#FFF7E6');
    k.getRange(2, 9, 999, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    k.setFrozenRows(1);
    k.setColumnWidths(1, 10, 150);
  });

  capNhatDem_();
  ss.setActiveSheet(cd);
}

/* ---------- Đếm số đã trúng (ghi số trực tiếp, không dùng công thức) ---------- */
function demCot_(ten) {
  const k = SpreadsheetApp.getActive().getSheetByName(ten), o = {};
  if (k && k.getLastRow() > 1) {
    k.getRange(2, 5, k.getLastRow() - 1, 1).getValues().forEach(r => { const a = String(r[0]); if (a) o[a] = (o[a] || 0) + 1; });
  }
  return o;
}
function capNhatDem_() {
  const g = SpreadsheetApp.getActive().getSheetByName(SH_GIAI);
  if (!g || g.getLastRow() < 2) return;
  const that = demCot_(SH_KQ), thu = demCot_(SH_THU);
  const v = g.getRange(2, 1, g.getLastRow() - 1, 3).getValues();
  let tC = 0, tD = 0, tE = 0, tF = 0;
  v.forEach((r, i) => {
    const id = String(r[0]).trim(), row = i + 2;
    if (String(r[1]).trim() === 'Tổng') {
      g.getRange(row, 3, 1, 4).setValues([[tC, tD, tE, tF]]);
    } else if (id && r[2] !== '' && !isNaN(Number(r[2]))) {
      const so = Number(r[2]), d = that[id] || 0, f = thu[id] || 0;
      g.getRange(row, 4, 1, 3).setValues([[d, Math.max(0, so - d), f]]);
      tC += so; tD += d; tE += Math.max(0, so - d); tF += f;
    }
  });
}
function capNhatDem() { capNhatDem_(); }
function onEdit(e) {
  if (e && e.range && e.range.getSheet().getName() === SH_GIAI && e.range.getColumn() === 3) capNhatDem_();
}

/* ---------- Menu trong Google Sheet ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Lì xì Tết')
    .addItem('Chuyển sang chính thức (xóa dữ liệu thử)', 'chuyenChinhThuc')
    .addItem('Quay lại thử nghiệm', 'chuyenThuNghiem')
    .addSeparator()
    .addItem('Xóa dữ liệu thử nghiệm', 'xoaThuNghiem')
    .addItem('Cập nhật số đếm', 'capNhatDem')
    .addToUi();
}
function cheDo_() {
  const cd = SpreadsheetApp.getActive().getSheetByName(SH_CD);
  return cd && String(cd.getRange('B1').getValue()).trim() === CHINH_THUC ? CHINH_THUC : THU_NGHIEM;
}
function xoaThuNghiem() {
  const k = SpreadsheetApp.getActive().getSheetByName(SH_THU);
  if (k && k.getLastRow() > 1) k.deleteRows(2, k.getLastRow() - 1);
  capNhatDem_();
}
function chuyenChinhThuc() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Chuyển sang chính thức?', 'Dữ liệu ở trang "Thử nghiệm" sẽ bị xóa. Từ giờ mỗi số Zalo chỉ mở túi 1 lần và kết quả ghi vào trang "Kết quả".', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  xoaThuNghiem();
  SpreadsheetApp.getActive().getSheetByName(SH_CD).getRange('B1').setValue(CHINH_THUC);
  ui.alert('Đã chuyển sang chính thức. Chúc Thầy mùa Tết nhiều học viên mới!');
}
function chuyenThuNghiem() {
  SpreadsheetApp.getActive().getSheetByName(SH_CD).getRange('B1').setValue(THU_NGHIEM);
}

/* ---------- Cổng web ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    if (p.action === 'draw') out = boc_(p);
    else if (p.action === 'check') out = tra_(p);
    else if (p.action === 'mode') out = { ok: true, test: cheDo_() !== CHINH_THUC };
    else out = { ok: false, error: 'action' };
  } catch (err) {
    out = { ok: false, error: 'server', detail: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Tiện ích ---------- */
function chuanSo_(s) {
  let d = String(s || '').replace(/\D/g, '');
  if (d.indexOf('84') === 0 && d.length === 11) d = '0' + d.slice(2);
  return /^0\d{9}$/.test(d) ? d : '';
}
function maNgauNhien_(n) {
  const c = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let s = '';
  for (let i = 0; i < n; i++) s += c[Math.floor(Math.random() * c.length)];
  return s;
}
function timTheoSo_(k, phone) {
  const n = k.getLastRow();
  if (n < 2) return null;
  const v = k.getRange(2, 1, n - 1, 8).getValues();
  for (const r of v) {
    if (chuanSo_(r[2]) === phone) {
      return { ok: true, existing: true, name: String(r[1]).replace(/^'/, ''), box: Number(r[3]) - 1,
               tier: String(r[4]), code: String(r[6]), ref: String(r[7]),
               date: (r[0] instanceof Date ? r[0] : new Date()).toISOString() };
    }
  }
  return null;
}

/* ---------- Tra cứu theo số Zalo ---------- */
function tra_(p) {
  const phone = chuanSo_(p.phone);
  if (!phone) return { ok: false, error: 'phone' };
  if (cheDo_() !== CHINH_THUC) return { ok: true, found: false, test: true };
  const k = SpreadsheetApp.getActive().getSheetByName(SH_KQ);
  return timTheoSo_(k, phone) || { ok: true, found: false };
}

/* ---------- Bốc thăm ---------- */
function boc_(p) {
  if (new Date() >= HET_HAN) return { ok: false, error: 'closed' };
  const phone = chuanSo_(p.phone);
  if (!phone) return { ok: false, error: 'phone' };
  let name = String(p.name || '').replace(/\s+/g, ' ').trim().slice(0, 40);
  if (!name) return { ok: false, error: 'name' };
  const box = Math.max(0, Math.min(5, parseInt(p.box, 10) || 0));

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: 'busy' };
  try {
    const ss = SpreadsheetApp.getActive();
    const test = cheDo_() !== CHINH_THUC;
    const k = ss.getSheetByName(test ? SH_THU : SH_KQ);
    const g = ss.getSheetByName(SH_GIAI);

    if (!test) {                       // chính thức: mỗi số Zalo 1 lần
      const cu = timTheoSo_(k, phone);
      if (cu) return cu;
    }

    const giai = g.getRange(2, 1, Math.max(1, g.getLastRow() - 1), 3).getValues()
      .filter(r => String(r[0]).trim() !== '' && r[2] !== '' && !isNaN(Number(r[2])))
      .map(r => ({ id: String(r[0]).trim(), ten: String(r[1]), so: Number(r[2]) }));

    const daTrung = {};
    if (k.getLastRow() > 1) {
      k.getRange(2, 5, k.getLastRow() - 1, 1).getValues()
        .forEach(r => { const a = String(r[0]); daTrung[a] = (daTrung[a] || 0) + 1; });
    }

    const ds = giai.map(x => ({ id: x.id, ten: x.ten, con: Math.max(0, x.so - (daTrung[x.id] || 0)) }))
                   .filter(x => x.con > 0);
    const tong = ds.reduce((a, x) => a + x.con, 0);
    let trung;
    if (!tong) {
      const d = giai.find(x => x.id === MAC_DINH);
      trung = { id: MAC_DINH, ten: d ? d.ten : 'Giảm 5% học phí' };
    } else {
      let r = Math.random() * tong;
      trung = ds[ds.length - 1];
      for (const x of ds) { if ((r -= x.con) < 0) { trung = x; break; } }
    }

    const code = 'GY27-' + trung.id + '-' + maNgauNhien_(4);
    const ref = 'GT27-' + maNgauNhien_(5);
    const now = new Date();
    const safeName = /^[=+\-@]/.test(name) ? "'" + name : name; // chặn công thức trong ô

    k.appendRow([now, safeName, phone, box + 1, trung.id, trung.ten, code, ref, false, '']);
    try { capNhatDem_(); } catch (e2) {}
    SpreadsheetApp.flush();

    return { ok: true, existing: false, test: test, name: name, box: box, tier: trung.id,
             code: code, ref: ref, date: now.toISOString() };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Thử nhanh trong trình soạn thảo (không bắt buộc) ---------- */
function thuBoc() {
  Logger.log(JSON.stringify(boc_({ name: 'Thầy thử', phone: '0900000001', box: '2' })));
}
