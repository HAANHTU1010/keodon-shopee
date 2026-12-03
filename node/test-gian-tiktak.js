/**
 * test-gian-tiktak.js — bản 2.10.0: gian Shopee thứ năm `TikTắk_Shopee` (chủ dự án mở từ sổ T12, 3/12/2026).
 * Chạy: `node node/test-gian-tiktak.js`. Mã bài `TK-xx`.
 *
 * Không mạng. Web App giả chạy MÃ THẬT `src/*.gs`. Hai phần:
 *   A. Nút 4 hằng ngày — gian `SP_TIKTAK` (tùy chọn): sổ CHƯA có sheet vẫn ghi bốn gian cũ; thả file gian mới mà sổ chưa có sheet thì
 *      DỪNG `SAI_HOP_DONG` trước lệnh ghi đầu; sổ có sheet thì đơn vào đúng `TikTắk_Shopee`, dòng Mapping mới mang gian `TikTắk_Shopee`;
 *      thư mục thả tự có tên `TikTắk_Shopee` kể cả máy cài trước 2.10.0 (chưa khai `thu_muc_gian_hang.SP_TIKTAK`).
 *   B. Nút 3 trên SỔ T12 THẬT (`00_DAU_VAO/THÁNG-12-2026-KINH-DOANH.xlsx`, bản sao làm tháng 1/2027 — D-45): `Tổng xuất` có cột O
 *      "TikTak SP" chèn tay → `Tiền xuất` ở P. Mã 2.9.1 gõ cứng O = Tiền xuất nên ghi đè cột TikTak bằng H×G và không dọn đơn
 *      `TikTắk_Shopee` (đơn T12 trôi sang T1). Sổ không có trong kho (có số liệu thật) → thiếu file thì phần B BỎ QUA, nói rõ.
 *
 * Mọi bài có ĐỐI CHỨNG ÂM: sửa đúng đoạn mã 2.10.0 về như 2.9.1 (sửa nguồn trong bộ nhớ) và chứng minh phép chấm TRƯỢT.
 */
'use strict';

require('./mui-gio-du-an').ghimMuiGioDuAn();

const fs = require('fs');
const os = require('os');
const path = require('path');
const gl = require('./gia-lap-web-app');
const { napXlsxVaoGiaLap, r1c1SangA1 } = require('./nap-xlsx-gia-lap');
const { tinhLaiBangTinh } = require('./tinh-lai-gia-lap');

const lop = gl.napLoiMay();
['DanhMuc', 'MapListing', 'Normalize'].forEach((t) => { global[t] = lop[t]; });

const GOC = path.join(__dirname, '..');
const SRC = path.join(GOC, 'src');
const DAU_VAO = path.join(GOC, '..', '..', '00_DAU_VAO');
/** Sổ T12 thật — bản tải mới nhất (`THÁNG-12-2026-KINH-DOANH.xlsx` hay `… (1).xlsx` khi trình duyệt đánh số bản tải lại). */
const FILE_T12 = (() => {
  const ds = fs.existsSync(DAU_VAO) ? fs.readdirSync(DAU_VAO).filter((t) => /^THÁNG-12-2026-KINH-DOANH.*\.xlsx$/.test(t.normalize('NFC')))
    .map((t) => path.join(DAU_VAO, t)).sort((x, y) => fs.statSync(y).mtimeMs - fs.statSync(x).mtimeMs) : [];
  return ds[0] || path.join(DAU_VAO, 'THÁNG-12-2026-KINH-DOANH.xlsx');
})();
const FILE_XUAT = path.join(DAU_VAO, 'Order.toship.20260807_20260906.xlsx');
const TEN_GIAN = 'TikTắk_Shopee';
const NGUON_GS = fs.readdirSync(SRC).filter((f) => /\.gs$/.test(f)).map((f) => fs.readFileSync(path.join(SRC, f), 'utf8')).join('\n');

// ==================================================================== khung test bé

let soDat = 0, soHong = 0, soBo = 0;
const hong = [];
async function test(ma, ten, fn) {
  try {
    const t = await fn();
    if (t === BO_QUA) { soBo++; console.log('BỎ QUA ' + ma + ' ' + ten + ' — thiếu ' + path.basename(FILE_T12) + ' trong 00_DAU_VAO'); return; }
    soDat++;
    console.log('ĐẠT   ' + ma + ' ' + ten);
    if (t) console.log('        · ' + t);
  } catch (e) {
    soHong++;
    hong.push(ma + ' ' + ten + ' -> ' + (e && e.message));
    console.log('HỎNG  ' + ma + ' ' + ten + '\n   -> ' + (e && e.message));
  }
}
const BO_QUA = { boQua: true };
function bang(thuc, mong, vi) {
  const a = JSON.stringify(thuc), b = JSON.stringify(mong);
  if (a !== b) throw new Error((vi ? vi + ': ' : '') + 'được ' + a + ', cần ' + b);
}
function dung(dk, vi) { if (!dk) throw new Error(vi || 'điều kiện sai'); }
async function doiChungAm(fn, moTa) {
  const ra = await fn();
  if (!Array.isArray(ra) || !ra.length) throw new Error('ĐỐI CHỨNG ÂM KHÔNG BÁO LỆCH: ' + moTa + ' — phép chấm này không bắt được gì');
  return 'đối chứng âm: ' + moTa + ' -> LỆCH (' + String(ra[0]).slice(0, 160) + ') ← đúng như phải thế';
}
/** Sửa nguồn cho đối chứng âm; mỗi mốc phải có ĐÚNG một chỗ trong src/*.gs, không thì dừng to. */
function sua(...cap) {
  for (let i = 0; i < cap.length; i += 2) {
    const n = NGUON_GS.split(cap[i]).length - 1;
    if (n !== 1) throw new Error('mốc đối chứng âm cần 1 chỗ, tìm được ' + n + ': ' + cap[i].slice(0, 80) + ' — mã đã đổi, sửa mốc, ĐỪNG bỏ bài');
  }
  return (s) => { for (let i = 0; i < cap.length; i += 2) s = s.split(cap[i]).join(cap[i + 1]); return s; };
}
const C = (ch) => { let n = 0; for (const x of ch) n = n * 26 + x.charCodeAt(0) - 64; return n; };
const L = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const A1 = (sh, r, c) => (sh.congThuc[r + ':' + c] ? r1c1SangA1(sh.congThuc[r + ':' + c], r, c).slice(1) : null);
const boKhoangTrang = (f) => String(f == null ? '' : f).replace(/\s/g, '').replace(/,/g, ';');

// ==================================================================== PHẦN A — nút 4 hằng ngày

const THANG = '2026-12';
const NGAY = '2026-12-03T03:00:00Z';
const SCHEMA_MAP = lop.SCHEMA.MAPPING;
const BANG_TON = [
  [],
  ['', 'STT', 'Tên sản phẩm', 'Tên viết tắt', 'Mã hàng', 'Đơn vị', 'Giá vốn', 'Tổng tồn'],
  ['', 1, 'Hàng mẫu', 'dt5', 'MH001', 'cái', 1500, 9999]
];

function dungFile(o) {
  o = o || {};
  const sim = gl.taoGiaLap({ ngay: NGAY, suaNguon: o.suaNguon });
  const ss = sim.khaiThang(THANG);
  gl.dungSheetGianHang(ss, 'Shopee mall', [{ ma: 'CU0000000001', tvt: 'dt5', sl: 1, h: 1000, i: 0, j: 0, k: 0 }]);
  if (o.coTikTak) gl.dungSheetGianHang(ss, TEN_GIAN, []);
  gl.dungSheetDanhMuc(ss, BANG_TON);
  gl.dungSheetMapping(ss, [SCHEMA_MAP.slice()]);
  gl.dungKhungThieu(ss);
  sim.post = (goi) => JSON.parse(sim.vo.doPost({
    postData: { contents: JSON.stringify(Object.assign({ token: sim.biMat, phienBanMongDoi: sim.vo.PHIEN_BAN, thang: THANG, spreadsheetId: sim.idCua(THANG) }, goi)) }
  }).getContent());
  sim.ss = ss;
  return sim;
}
function chay(o, goi) {
  const sim = dungFile(o);
  const truoc = sim.anhChup(THANG);
  sim.demLai();
  const kq = sim.post(goi);
  const sau = sim.anhChup(THANG);
  const ra = { sim, kq, soLenhGhi: sim.nhatKyGhi.length, soOKhac: sim.soAnh(truoc, sau).length };
  sim.thaoGo();
  return ra;
}
let demMa = 0;
const goiGhiMall = () => ({
  hanhDong: 'ghi',
  lenh: [{ tenSheet: 'Shopee mall', don: [{ maDon: 'TK' + ('00000000000' + (++demMa)).slice(-12), ngay: '2026-12-03', tien: { H: 250000, I: 0, J: 5000, K: 2500 }, dong: [{ tenVietTat: 'dt5', soLuong: 1 }] }] }]
});
const goiXuLyTikTak = (dong) => ({
  hanhDong: 'xuLy', lo: { so: 1, tong: 1 }, ngayGhi: '2026-12-03',
  cacFile: [{ maGianHang: 'SP_TIKTAK', tenFile: 'tiktak.xlsx', dong: dong || [{ maDonSan: 'TKXL00000001' }] }]
});

/** Dòng lớp 1 THẬT: file xuất Shopee nhỏ trong 00_DAU_VAO đọc qua AdapterFileXuat với mã gian `SP_TIKTAK`. */
let DONG_THAT = null;
function dongThat() {
  if (DONG_THAT) return DONG_THAT;
  const { NguonThuMuc } = require('./nguon-thu-muc');
  const cfg = lop.Config.tao();
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'keodon-tk-'));
  const p = path.join(tmp, 'x.xlsx');
  fs.copyFileSync(FILE_XUAT, p);                     // bản gốc chỉ đọc qua bản chép
  const bangXuat = NguonThuMuc.docBang(p, cfg.chung.ten_sheet_du_lieu);
  const a1 = lop.AdapterFileXuat.doc(bangXuat, { san: 'SHOPEE', maGianHang: 'SP_TIKTAK', tenFile: 'tiktak.xlsx' }, cfg);
  fs.rmSync(tmp, { recursive: true, force: true });
  DONG_THAT = a1.dong;
  return DONG_THAT;
}

async function phanA() {
  await test('TK-01', 'CaiDat có gian `SP_TIKTAK` tùy chọn, sheet = tên hiển thị = thư mục mẫu = "TikTắk_Shopee" (NFC)', () => {
    const g = lop.Config.tao().gianHang.SP_TIKTAK;
    dung(g, 'không có SP_TIKTAK');
    bang([g.sheet, g.ten, g.tuyChon], [TEN_GIAN, TEN_GIAN, true]);
    bang(g.sheet === g.sheet.normalize('NFC'), true, 'tên sheet phải NFC');
    const mau = JSON.parse(fs.readFileSync(path.join(GOC, 'bat', 'CAU_HINH_VAN_HANH.mau.json'), 'utf8').replace(/^﻿/, ''));
    bang(mau.thu_muc_gian_hang.SP_TIKTAK, TEN_GIAN, 'thu_muc_gian_hang.SP_TIKTAK của bản mẫu');
    // Bốn gian cũ không đổi một chữ (máy và Google tra sheet theo MÃ).
    bang(Object.keys(mau.thu_muc_gian_hang), ['SP_MALL', 'SP_OFFOOD', 'SP_IMPORT', 'SP_BABYIU', 'SP_TIKTAK']);
    return 'SP_TIKTAK → ' + g.sheet + ' (tuyChon)';
  });

  await test('TK-02', 'sổ CHƯA có sheet `TikTắk_Shopee` (sổ T11 trở về trước) — ghi Shopee mall vẫn chạy, không SAI_HOP_DONG', async () => {
    const x = chay({}, goiGhiMall());
    dung(x.kq.ok, 'phải ghi được: ' + x.kq.loi + ' ' + String(x.kq.thongBao || '').slice(0, 160));
    dung(x.soLenhGhi > 0, 'không có lệnh ghi nào');
    return 'ghi ' + x.soLenhGhi + ' lệnh · ' + await doiChungAm(() => {
      // 2.9.1: hợp đồng đòi đủ sheet của MỌI gian trong cấu hình
      const y = chay({ suaNguon: sua("    if (!sh && cfg.gianHang[ma].tuyChon && sapGhi.indexOf(Utils.chuanHoaChuoi(ten)) < 0) return;\n", '') }, goiGhiMall());
      return y.kq.loi === 'SAI_HOP_DONG' ? ['sổ cũ bị chặn: ' + String(y.kq.thongBao).slice(0, 100)] : [];
    }, 'bỏ luật "gian tùy chọn" khỏi hợp đồng sổ');
  });

  await test('TK-03', 'thả file gian TikTắk mà sổ CHƯA có sheet → DỪNG SAI_HOP_DONG nêu đúng sheet, 0 ô bị đổi', async () => {
    const x = chay({}, goiXuLyTikTak());
    bang([x.kq.ok, x.kq.loi], [false, 'SAI_HOP_DONG']);
    dung(String(x.kq.thongBao).indexOf('thiếu sheet "' + TEN_GIAN + '"') >= 0, 'không nêu thiếu sheet: ' + x.kq.thongBao);
    bang([x.soLenhGhi, x.soOKhac], [0, 0], 'lệnh ghi / ô đổi');
    return String(x.kq.thongBao).slice(0, 110) + '… · ' + await doiChungAm(() => {
      // bỏ vế "lượt này ghi vào nó" → gian tùy chọn luôn được bỏ qua kể cả khi đang ghi
      const y = chay({ suaNguon: sua(' && sapGhi.indexOf(Utils.chuanHoaChuoi(ten)) < 0) return;', ') return;') }, goiXuLyTikTak());
      return y.kq.loi === 'SAI_HOP_DONG' ? [] : ['không chặn, ra ' + (y.kq.loi || 'ok')];
    }, 'gian tùy chọn luôn bỏ qua hợp đồng');
  });

  await test('TK-04', 'sổ CÓ sheet: file xuất Shopee thật thả ở gian TikTắk → đơn vào đúng `TikTắk_Shopee`, Mapping mới ghi gian "TikTắk_Shopee", Shopee mall y nguyên', async () => {
    const dong = dongThat();
    const maDon = Array.from(new Set(dong.map((d) => d.maDonSan)));
    const sim = dungFile({ coTikTak: true });
    const mallTruoc = JSON.stringify(sim.anhChup(THANG)['Shopee mall'] || null);
    const kq = sim.post(goiXuLyTikTak(dong));
    dung(kq.ok, 'xuLy hỏng: ' + kq.loi + ' ' + String(kq.thongBao || '').slice(0, 200));
    const sh = sim.ss.getSheetByName(TEN_GIAN);
    const coMa = new Set();
    for (let r = 4; r <= 400; r++) { const v = sh.giaTri[r + ':3']; if (v != null && v !== '') coMa.add(String(v)); }
    bang(maDon.filter((m) => !coMa.has(String(m))), [], 'mã đơn chưa vào sheet TikTắk');
    const map = sim.ss.getSheetByName('Mapping_san_pham');
    const gian = new Set();
    for (let r = 2; r <= 200; r++) { const v = map.giaTri[r + ':1']; if (v) gian.add(v); }
    bang(Array.from(gian), [TEN_GIAN], 'cột Gian hàng của dòng Mapping mới');
    bang(JSON.stringify(sim.anhChup(THANG)['Shopee mall'] || null), mallTruoc, 'Shopee mall bị đụng');
    sim.thaoGo();
    return maDon.length + ' đơn / ' + dong.length + ' dòng vào ' + TEN_GIAN + ' · ' + await doiChungAm(() => {
      const s2 = dungFile({ coTikTak: true, suaNguon: sua("SP_TIKTAK: { ten: 'TikTắk_Shopee', sheet: 'TikTắk_Shopee', tuyChon: true }", "SP_TIKTAK: { ten: 'TikTắk_Shopee', sheet: 'Shopee mall', tuyChon: true }") });
      s2.post(goiXuLyTikTak(dong));
      const sh2 = s2.ss.getSheetByName(TEN_GIAN);
      const n = Object.keys(sh2.giaTri).filter((k) => /^\d+:3$/.test(k) && +k.split(':')[0] >= 4 && sh2.giaTri[k]).length;
      s2.thaoGo();
      return n === 0 ? ['sheet TikTắk trống, đơn đi nơi khác'] : [];
    }, 'cấu hình trỏ gian TikTắk sang sheet Shopee mall');
  });

  await test('TK-05', 'thư mục thả: máy CHƯA khai `thu_muc_gian_hang.SP_TIKTAK` vẫn có thư mục "TikTắk_Shopee" (không mọc "SP_TIKTAK")', async () => {
    const { NguonThuMucTheoShop } = require('./chay-thu');
    const cfg = lop.Config.tao();
    const cu = { SP_MALL: 'Shopee mall', SP_OFFOOD: 'Offood', SP_IMPORT: 'Importmart', SP_BABYIU: 'Babyiu' };   // cấu hình máy 2.9.1
    const thu = (Lop) => {
      const d = fs.mkdtempSync(path.join(os.tmpdir(), 'keodon-tk-tm-'));
      const n = new Lop(d, cu, 'đã xử lý');
      n.taoThuMuc(cfg);
      const ra = fs.readdirSync(d).map((t) => t.normalize('NFC')).sort();
      fs.writeFileSync(path.join(d, ra.indexOf(TEN_GIAN) >= 0 ? TEN_GIAN : 'SP_TIKTAK', 'don.xlsx'), 'x');
      const thay = n.layFileMoi(cfg).filter((f) => f.maGianHang === 'SP_TIKTAK').length;
      const la = n.fileBoQua(cfg).filter((t) => /KHÔNG PHẢI tên gian hàng/.test(t));
      fs.rmSync(d, { recursive: true, force: true });
      return { ra, thay, la };
    };
    const x = thu(NguonThuMucTheoShop);
    bang(x.ra, ['Babyiu', 'Importmart', 'Offood', 'Shopee mall', TEN_GIAN].sort());
    bang([x.thay, x.la.length], [1, 0], 'file thả trong thư mục TikTắk được đọc, không bị gọi là thư mục lạ');
    return x.ra.join(' · ') + ' · ' + await doiChungAm(() => {
      class Cu extends NguonThuMucTheoShop { tenCua(ma) { return this.tenThuMuc[ma] || ma; } }   // 2.9.1
      const y = thu(Cu);
      return y.ra.indexOf('SP_TIKTAK') >= 0 ? ['mọc thư mục SP_TIKTAK: ' + y.ra.join(',')] : [];
    }, 'tên thư mục như 2.9.1 (chưa khai thì dùng mã)');
  });
}

// ==================================================================== PHẦN B — nút 3 trên sổ T12 thật → T1/2027

let MAU = null;
async function napT12() {
  const sim = gl.taoGiaLap({});
  const ss = sim.khaiThang('2026-12', 'THÁNG-12-2026-KINH-DOANH');
  await napXlsxVaoGiaLap(ss, FILE_T12);
  tinhLaiBangTinh(ss);
  MAU = { ss };
  sim.thaoGo();
}
function saoFile(nguon, dich) {
  nguon.getSheets().forEach((sh) => {
    const n = dich.themSheet(sh.ten);
    ['giaTri', 'congThuc', 'dinhDang', 'nen', 'dam'].forEach((k) => { n[k] = Object.assign({}, sh[k]); });
    n.gopO = sh.gopO.map((g) => Object.assign({}, g));
    n.soDongToiDa = sh.soDongToiDa;
  });
  return dich;
}
function khiFlush(sim, ssMoi) {
  let moc = 0;
  return () => {
    const ds = sim.nhatKyGhi;
    if (ds.length < moc) moc = 0;
    let can = false;
    for (let i = moc; i < ds.length && !can; i++) if (ds[i].sheet !== 'Mapping_san_pham') can = true;
    moc = ds.length;
    if (can) tinhLaiBangTinh(ssMoi);
  };
}
async function nut3(suaNguon) {
  const sim = gl.taoGiaLap({ ngay: '2027-01-01T02:00:00Z', suaNguon });
  const ssCu = saoFile(MAU.ss, sim.khaiThang('2026-12', 'THÁNG-12-2026-KINH-DOANH'));
  const ssMoi = saoFile(MAU.ss, sim.khaiThang('2027-01', 'THÁNG-1-2027-KINH-DOANH'));
  tinhLaiBangTinh(ssCu); tinhLaiBangTinh(ssMoi);
  sim.khiFlush = khiFlush(sim, ssMoi);
  const body = {
    token: sim.biMat, phienBanMongDoi: sim.vo.PHIEN_BAN, hanhDong: 'taoThangMoi',
    thangCu: 12, namCu: 2026, idCu: sim.idCua('2026-12'), thangMoi: 1, namMoi: 2027, idMoi: sim.idCua('2027-01')
  };
  let kq = null;
  for (let i = 0; i < 6; i++) {
    kq = JSON.parse(sim.vo.doPost({ postData: { contents: JSON.stringify(body) } }).getContent());
    if (!(kq.ok && kq.xong === false)) break;
    body.buocDungTruoc = kq.buocKe;
  }
  sim.thaoGo();
  return { kq, ssCu, ssMoi };
}
const lechK = (kq) => (kq.kiem || []).filter((p) => !p.dat).map((p) => p.ma + ' ' + p.chiTiet);
const moTaKq = (kq) => (kq.ok ? '' : kq.loi + ': ' + String(kq.thongBao || (kq.lyDoDung || []).join(' ')).slice(0, 300)) + ' ' + lechK(kq).join(' · ').slice(0, 400);

/** Cột O..Z có tiêu đề "Tiền xuất" ở dòng 3 của `Tổng xuất`. */
function cotTienXuat(sh) {
  for (let c = C('O'); c <= C('Z'); c++) if (String(sh.giaTri['3:' + c] || '').trim().toLowerCase() === 'tiền xuất') return c;
  return 0;
}
/** Phép chấm `Tổng xuất` sau nút 3 — trả danh sách lệch. */
function chamTongXuat(ssMoi) {
  const sh = ssMoi.getSheetByName('Tổng xuất');
  const lech = [];
  const cT = cotTienXuat(sh);
  if (cT !== C('P')) lech.push('"Tiền xuất" không còn ở P (ở ' + (cT ? L(cT) : 'đâu?') + ')');
  let soDong = 0;
  for (let r = 4; r <= 400; r++) {
    if (!sh.giaTri[r + ':5'] && !sh.giaTri[r + ':4']) continue;
    soDong++;
    const o = boKhoangTrang(A1(sh, r, C('O'))), p = boKhoangTrang(A1(sh, r, C('P'))), h = boKhoangTrang(A1(sh, r, C('H')));
    const mongO = boKhoangTrang("SUMIF('TikTắk_Shopee'!$M$4:$M$2003;$E" + r + ";'TikTắk_Shopee'!$G$4:$G$2003)");
    if (o !== mongO && lech.length < 6) lech.push('O' + r + ' = ' + o);
    if (p !== 'H' + r + '*G' + r && lech.length < 6) lech.push('P' + r + ' = ' + p);
    if (h !== 'SUM(I' + r + ':O' + r + ')' && lech.length < 6) lech.push('H' + r + ' = ' + h);
  }
  if (!soDong) lech.push('không có dòng danh mục nào');
  const p2 = boKhoangTrang(A1(sh, 2, C('P')));
  if (p2 !== 'SUM(P4:P2003)') lech.push('P2 = ' + p2);
  if (A1(sh, 2, C('O'))) lech.push('O2 bị ghi: ' + A1(sh, 2, C('O')));
  return lech;
}
/** Phép chấm sheet `TikTắk_Shopee` sau nút 3: không còn đơn T12, khuôn công thức 4→2003, dòng tổng tới 2003. */
function chamTikTak(ssMoi) {
  const sh = ssMoi.getSheetByName(TEN_GIAN);
  if (!sh) return ['mất sheet ' + TEN_GIAN];
  const lech = [];
  for (let r = 4; r <= 2003 && lech.length < 4; r++) {
    for (const c of [1, 3, 4, 7, 8]) {
      const v = sh.giaTri[r + ':' + c];
      if (!sh.congThuc[r + ':' + c] && v != null && v !== '') { lech.push('còn đơn tháng cũ ' + L(c) + r + ' = ' + v); break; }
    }
  }
  ['E', 'F', 'L', 'M', 'N'].forEach((ch) => {
    let n = 0;
    for (let r = 4; r <= 2003; r++) if (sh.congThuc[r + ':' + C(ch)]) n++;
    if (n !== 2000) lech.push('cột ' + ch + ' có ' + n + '/2000 ô công thức');
  });
  if (boKhoangTrang(A1(sh, 3, C('H'))) !== 'SUM(H4:H2003)') lech.push('H3 = ' + A1(sh, 3, C('H')));
  return lech;
}

async function phanB() {
  const coFile = fs.existsSync(FILE_T12);
  if (coFile) await napT12();
  let X = null;
  await test('TK-10', 'nút 3 chế độ 1 trên sổ T12 thật → T1/2027: chạy xong, mọi phép K đạt', async () => {
    if (!coFile) return BO_QUA;
    X = await nut3();
    dung(X.kq.ok && X.kq.xong !== false, 'nút 3 không xong: ' + moTaKq(X.kq));
    bang(lechK(X.kq), [], 'phép K lệch');
    return (X.kq.kiem || []).length + '/' + (X.kq.kiem || []).length + ' phép K đạt';
  });

  await test('TK-11', '`Tổng xuất` sổ T1: O giữ SUMIF `TikTắk_Shopee` tới 2003, "Tiền xuất" ở P = H×G, P2 tổng, H = SUM(I:O)', async () => {
    if (!coFile) return BO_QUA;
    dung(X && X.kq.ok, 'TK-10 chưa chạy được');
    bang(chamTongXuat(X.ssMoi), []);
    const hCu = boKhoangTrang(A1(X.ssCu.getSheetByName('Tổng xuất'), 4, C('H')));
    return 'sổ T12 H4 = ' + hCu + ' → sổ T1 H4 = SUM(I4:O4) · ' + await doiChungAm(async () => {
      // 2.9.1: bố cục gõ cứng I..N + O
      const y = await nut3(sua("    var bcTX = boCucTongXuat(ssMoi);", "    var bcTX = { cotSan: COT_TONG_XUAT.slice(), cotTien: 'O' };"));
      return chamTongXuat(y.ssMoi);
    }, 'bố cục `Tổng xuất` gõ cứng như 2.9.1');
  });

  await test('TK-12', 'sheet `TikTắk_Shopee` sổ T1: đơn T12 đã dọn, khuôn E/F/L/M/N đủ 2.000 dòng, H3 = SUM(H4:H2003)', async () => {
    if (!coFile) return BO_QUA;
    dung(X && X.kq.ok, 'TK-10 chưa chạy được');
    const shCu = X.ssCu.getSheetByName(TEN_GIAN);
    const donCu = Object.keys(shCu.giaTri).filter((k) => /^\d+:3$/.test(k) && +k.split(':')[0] >= 4 && shCu.giaTri[k]).length;
    dung(donCu > 0, 'sổ T12 không có đơn TikTắk nào để kiểm việc dọn');
    bang(chamTikTak(X.ssMoi), []);
    return 'sổ T12 có ' + donCu + ' đơn TikTắk → sổ T1 trắng · ' + await doiChungAm(async () => {
      const y = await nut3(sua("  var SHEET_GIAN_HANG_TUY_CHON = ['TikTắk_Shopee'];", '  var SHEET_GIAN_HANG_TUY_CHON = [];'));
      return chamTikTak(y.ssMoi);
    }, 'nút 3 không biết sheet TikTắk (như 2.9.1)');
  });
}

(async () => {
  console.log('=== test-gian-tiktak (2.10.0): gian Shopee thứ năm `' + TEN_GIAN + '` ===');
  console.log('Sổ T12: ' + path.basename(FILE_T12) + (fs.existsSync(FILE_T12) ? '' : ' (KHÔNG CÓ — phần nút 3 bỏ qua)'));
  await phanA();
  await phanB();
  console.log('\nTổng: ' + soDat + ' đạt · ' + soBo + ' bỏ qua · ' + soHong + ' hỏng');
  if (soHong) { hong.forEach((h) => console.log('  - ' + h)); process.exit(1); }
})().catch((e) => { console.error(e); process.exit(1); });
