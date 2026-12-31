/**
 * chay-thu.js — vỏ Node: chạy luồng kéo đơn trên máy (GIAI ĐOẠN 1 — ghi ra bản sao file tracking .xlsx).
 *
 *   node node/chay-thu.js [--tracking <file>] [--mapping <file>] [--ngay YYYY-MM-DD] [--thoi-diem "YYYY-MM-DD HH:MM"]
 *   node node/chay-thu.js --van-hanh <thư mục 03_VAN_HANH>      ← chế độ VẬN HÀNH (4_CHAY_TOOL.bat gọi)
 *   node node/chay-thu.js --van-hanh <thư mục> --thang 2026-08   ← CHẠY TAY: ghi vào file của tháng khác
 *       (D-21b — rà soát bằng file tab "Tất cả" của tháng trước). Nút 4 KHÔNG bao giờ truyền `--thang`;
 *       Web App vẫn kiểm chéo tên file với tháng nên không thể ghi nhầm sổ.
 *
 *   Chế độ DEV (mặc định): đọc `du-lieu-vao/<GIAN>/*.xlsx` → ghi `out/<tên gốc>_AUTO_<yyyymmdd_HHMM>.xlsx`,
 *       file đã đọc chuyển sang `da-xu-ly/<GIAN>/`.
 *   Chế độ VẬN HÀNH: đọc `03_VAN_HANH/CAU_HINH_VAN_HANH.json`, lấy file ở `1_THA_FILE_XUAT/<GIAN>/`,
 *       chọn file tracking trong `2_FILE_TRACKING/` (hoặc bản `_AUTO_` mới nhất ở `3_KET_QUA/`),
 *       ghi `3_KET_QUA/<gốc>_AUTO_<ngày giờ>.xlsx` + `LOG_<ngày giờ>.txt`, chuyển file sang `4_DA_XU_LY/<GIAN>/`.
 *       Mã thoát: 0 xong · 2 không có file mới · 1 lỗi (đã in rõ phải làm gì).
 */
const fs = require('fs');
const path = require('path');
const { napLoi } = require('./nap-loi');
const { NguonThuMuc } = require('./nguon-thu-muc');
const { chayLenGoogleSheet, thangCua } = require('./chay-google-sheet');
const { WebAppGoogleSheet, idFileThang, canhBaoThangSau, dongHoVN } = require('./gsheet-web-app');
const { KhoTracking, duongDanOut, docBangXlsx, TEN_SHEET_MAPPING } = require('./kho-tracking');
const { taoRunId, dongRun, dongRunTuKetQua, tenMay } = require('./dong-run');
const TT = require('./chay-tiktok');

const ROOT = path.join(__dirname, '..');
const DAU_VAO_MAC_DINH = path.join(ROOT, '..', '..', '00_DAU_VAO');
const args = process.argv.slice(2);
function thamSo(ten) { const i = args.indexOf(ten); return i >= 0 ? args[i + 1] : null; }

const lop = napLoi();

// ---------------------------------------------------------------- tiện ích

function docJson(p) {
  const s = fs.readFileSync(p, 'utf8').replace(/^﻿/, '');
  try { return JSON.parse(s); } catch (e) { throw new Error('File cấu hình ' + p + ' không đúng định dạng JSON: ' + e.message); }
}

function cacFileXlsx(thuMuc, loc) {
  if (!thuMuc || !fs.existsSync(thuMuc)) return [];
  return fs.readdirSync(thuMuc)
    .filter(f => /\.xlsx$/i.test(f) && !f.startsWith('~$') && (!loc || loc(f)))
    .map(f => ({ f, p: path.join(thuMuc, f), t: fs.statSync(path.join(thuMuc, f)).mtimeMs,
      co: fs.statSync(path.join(thuMuc, f)).size }))
    // Bỏ file 0 byte. `duongDanOut` giành tên bằng cách tạo một file rỗng (chống hai máy cùng phút
    // chọn trúng một tên). Lần chạy nào không ghi gì thì file rỗng đó bị xóa ngay, nhưng nếu tool
    // bị tắt ngang thì nó còn lại — và nhặt nhầm nó làm file tracking đầu vào là mất sạch dữ liệu.
    .filter(x => x.co > 0)
    .sort((a, b) => b.t - a.t);
}

/**
 * `duongDanOut` giành sẵn tên file kết quả bằng một file 0 byte. Lần chạy nào không ghi gì
 * (không có đơn mới, hoặc tự kiểm tra hỏng) thì phải trả lại cái tên đó, nếu không thư mục
 * kết quả đầy file rỗng và lần sau dễ nhặt nhầm làm đầu vào.
 */
function xoaChoDaGianh(duongDan) {
  try { if (duongDan && fs.existsSync(duongDan) && fs.statSync(duongDan).size === 0) fs.unlinkSync(duongDan); }
  catch (e) { /* xóa không được thì thôi, phép lọc 0 byte ở `cacFileXlsx` vẫn che được */ }
}

/** Bảng Mapping khởi tạo: dùng khi file tracking chưa có sheet `Mapping sản phẩm`. */
async function mappingKhoiTao(duongDan) {
  if (!duongDan || !fs.existsSync(duongDan)) return null;
  return docBangXlsx(duongDan, TEN_SHEET_MAPPING);
}

/**
 * Đọc lớp 1 của mọi file CHỈ để soát trước khi ghi bất cứ thứ gì. File hỏng thì bỏ qua ở đây,
 * luồng chính vẫn báo lỗi file đó như cũ; việc của hàm này là bắt lỗi thả nhầm thư mục gian hàng.
 */
function quetLop1(files, cfg) {
  const ds = [];
  for (const f of files) {
    try {
      const a = lop.AdapterFileXuat.doc(f.docBang(), { san: f.san, maGianHang: f.maGianHang, tenFile: f.tenFile }, cfg);
      ds.push({
        maGianHang: f.maGianHang, tenFile: f.tenFile,
        maDon: a.dong.map(d => d.maDonSan),
        tenListing: a.dong.map(d => d.tenListing)
      });
    } catch (e) { /* file hỏng: để luồng chính báo lỗi và chuyển sang 4_DA_XU_LY\LOI */ }
  }
  return ds;
}

/**
 * D-04 (YC-36): file xuất của gian hàng khác bị thả nhầm vào thư mục gian này.
 *
 * LUẬT NẰM Ở LÕI — `MapListing.soatThaNhamGian`. Trước 13/9 vỏ này giữ một bản chép tay riêng, và bản
 * chép tay đó chỉ chạy trên đường Excel: đường Google (đường chạy hằng ngày từ bản 2.4.0) gọi nó với
 * bảng Mapping mẫu, mà cấu hình thật không khai file mẫu nào, nên thực tế KHÔNG canh gì. Nay vỏ Google
 * tự canh bằng chính luật này (`kiemGianHangCuaFile_` trong ShellAppsScript.gs), và vỏ Excel gọi lại
 * đúng hàm đó — một luật, không phải hai bản dễ lệch nhau.
 *
 * @param {Array} daDoc  kết quả quetLop1
 * @param {Array} bangMap  bảng Mapping (2 chiều) hoặc null nếu chưa có
 */
function kiemTraGianQuaMapping(daDoc, bangMap, cfg) {
  const kq = lop.MapListing.soatThaNhamGian(daDoc, bangMap, cfg);
  kq.canhBao.forEach((c) => console.log('  CHÚ Ý: ' + c));
  if (!kq.chan.length) return;
  throw new Error(
    kq.chan.map((x) => '  ' + x.cau + '\n' +
      '      · ' + x.tenFile + ': ' + x.soKhac + '/' + x.tong + ' tên hàng đã khai ở gian kia, ' +
      x.soMinh + '/' + x.tong + ' ở gian đang thả').join('\n') + '\n' +
    '  File đúng chỗ mà vẫn bị chặn: sheet Mapping sản phẩm đang khai sai gian cho các tên hàng đó\n' +
    '            (thường do một lần chạy nhầm trước để lại). Sửa cột "Gian hàng" của các dòng đó rồi chạy lại.\n' +
    '  Tool chưa ghi gì cả.');
}

/**
 * Một mã đơn chỉ được nằm ở ĐÚNG MỘT sheet gian hàng. Thấy nó ở hai sheet nghĩa là đã có một lần
 * chạy trước thả file vào nhầm thư mục gian hàng và đơn bị ghi vào sai sổ.
 *
 * Triệu chứng thật 08/9/2026: chủ dự án thả nhầm file, 432 đơn của Shopee mall bị ghi vào sheet
 * `Importmart` và 12 đơn vào `Babyiu`, sheet `Shopee mall` không có đơn nào. Cấu hình mặc định
 * `tiep_tuc_tu_ket_qua_moi_nhat` lại lấy chính file kết quả đó làm đầu vào lần sau, nên cái bẩn
 * sẽ đi tiếp mãi nếu không ai nhận ra.
 *
 * Cảnh báo chứ không chặn: tool không gây ra chuyện này và cũng không sửa được. Người phải quyết.
 */
function kiemTraTrackingBanTruoc(kho, cfg) {
  const k = cfg.keyin;
  const viTri = {};
  for (const ma of Object.keys(cfg.gianHang)) {
    const ten = cfg.gianHang[ma].sheet;
    const ss = kho.docSheet(ten);
    if (!ss) continue;
    for (let r = k.dong_dau; r <= ss.soDong; r++) {
      const o = (ss.giaTri[r - 1] || [])[k.cot_ma_don - 1];
      const s = o == null ? '' : String(o).trim();
      if (!s) continue;
      if (!viTri[s]) viTri[s] = new Set();
      viTri[s].add(ten);
    }
  }
  const trung = Object.keys(viTri).filter((m) => viTri[m].size > 1);
  if (!trung.length) return null;

  const theoCap = {};
  for (const m of trung) {
    const cap = [...viTri[m]].sort().join(' và ');
    (theoCap[cap] = theoCap[cap] || []).push(m);
  }
  const dong = ['CẢNH BÁO: file tracking đang dùng có ' + trung.length +
    ' mã đơn nằm ở HƠN MỘT sheet gian hàng. Một đơn chỉ thuộc một gian hàng.'];
  for (const cap of Object.keys(theoCap)) {
    dong.push('  · ' + cap + ': ' + theoCap[cap].length + ' mã, ví dụ ' + theoCap[cap].slice(0, 3).join(', '));
  }
  dong.push('  Gần như chắc chắn một lần chạy trước đã thả file xuất vào nhầm thư mục gian hàng.');
  dong.push('  Việc phải làm: mở file tracking, xóa các dòng đơn nằm sai sheet, rồi chạy lại từ');
  dong.push('  file tracking sạch trong 2_FILE_TRACKING. Tool KHÔNG tự xóa dòng của bạn.');
  return dong.join('\n');
}

function tomTat(kq, cfg) {
  // Cảnh báo nặng nhất phải đứng TRÊN dòng "GHI THÊM N đơn", không nằm lẫn dưới hàng trăm dòng
  // "chưa nhận ra". Chủ dự án 08/9/2026 đọc "GHI THÊM 414 đơn" tưởng chạy xong, mở file ra thì
  // 444/444 dòng đều vàng vì Mapping chưa ai tick. Lõi đặt câu đó ở kq.canhBao[0].
  const nang = (kq.canhBao || []).filter(function (c) { return String(c).indexOf('CHƯA DÙNG ĐƯỢC') >= 0; });
  const d = nang.slice();
  d.push(`Đọc ${kq.soFile} file (${kq.soFileLoi} lỗi) · ${kq.soDonDoc} đơn / ${kq.soDongDoc} dòng hàng`);
  if (kq.donBoQuaHuyHoan) d.push(`Bỏ ${kq.donBoQuaHuyHoan} đơn hủy/hoàn (file tab "Tất cả")`);
  // D-17: file tab "Tất cả" mà mọi đơn đều hủy/hoàn. Lọc xong không còn gì để ghi. Dòng "GHI THÊM 0 đơn"
  // một mình thì mơ hồ — người vận hành không phân biệt được "tool hỏng" với "file này vốn không có đơn nào
  // hợp lệ". Phải nói thẳng, và nói rằng KHÔNG ghi gì (chứ không phải ghi hụt).
  if (kq.soFile && kq.soDonDoc === 0 && kq.donBoQuaHuyHoan > 0) {
    d.push(`0 đơn hợp lệ sau khi lọc — mọi đơn trong file đều là đơn hủy/hoàn, tool không ghi gì vào file tracking.`);
  }
  d.push(`GHI THÊM ${kq.donGhi} đơn (${kq.dongGhi} dòng, ${kq.donGopO} đơn nhiều hàng đã gộp ô) · bỏ qua ${kq.donDaCo} đơn đã có`);
  d.push(`DÒNG VÀNG cần người xem: ${kq.dongVang}` + (kq.dongVang ? ` — mở file kết quả, đọc cột "${cfg.keyin.tieu_de_note}"` : ''));
  if (kq.tenMoi) d.push(`Mapping sản phẩm: thêm ${kq.tenMoi} tên hàng mới chờ điền`);
  if (kq.giaTriTayThay) d.push(`Trả lại công thức cho ${kq.giaTriTayThay} ô cột Doanh Thu bị gõ số tay`);
  return d;
}

function ghiFileLog(duongDan, tieuDe, kq, cfg) {
  const dong = [tieuDe, ''].concat(tomTat(kq, cfg));
  if (kq.canhBao.length) dong.push('', 'CẦN XEM:', ...kq.canhBao.map(c => '  · ' + c));
  dong.push('', 'NHẬT KÝ CHI TIẾT:');
  kq.nhatKy.forEach(r => {
    const o = lop.Utils.mangSangDoiTuong(lop.LOG_COT, r);
    dong.push([lop.Utils.dinhDangNgayGio(o.thoi_diem), o.gian_hang || '-', o.ten_file || '-',
      'đơn đọc ' + o.so_don_doc, 'ghi ' + o.so_don_ghi, 'đã có ' + o.so_don_da_co,
      'dòng ' + o.so_dong_ghi, 'vàng ' + o.so_dong_vang, 'tên mới ' + o.so_ten_moi, 'lỗi ' + o.so_loi,
      String(o.thong_bao || '')].join(' | '));
  });
  fs.writeFileSync(duongDan, '﻿' + dong.join('\r\n') + '\r\n', 'utf8');
}

// ---------------------------------------------------------------- chế độ DEV

async function chayDev() {
  const thoiDiem = thamSo('--thoi-diem') ? lop.Utils.parseNgay(thamSo('--thoi-diem')) : new Date();
  const ngayGhi = thamSo('--ngay') || null;
  const cfg = lop.Config.tao();
  const goc = thamSo('--tracking') ? path.resolve(thamSo('--tracking'))
    : (cacFileXlsx(path.join(ROOT, 'out'), f => /_AUTO_/i.test(f))[0] || {}).p
    || path.join(DAU_VAO_MAC_DINH, 'THÁNG-8-2026-KINH-DOANH (1).xlsx');
  const out = duongDanOut(goc, path.join(ROOT, 'out'), thoiDiem, lop);
  const fileMapping = thamSo('--mapping') || path.join(DAU_VAO_MAC_DINH, 'DEMO_Mapping_san_pham.xlsx');
  const mapKhoiTao = await mappingKhoiTao(fileMapping);

  console.log('File tracking : ' + goc);
  console.log('Kết quả       : ' + out);
  console.log('Mapping mẫu   : ' + (mapKhoiTao ? fileMapping + ' (' + (mapKhoiTao.length - 1) + ' dòng)' : '(không có — file tracking phải sẵn sheet Mapping sản phẩm)'));

  const nguon = new NguonThuMuc(path.join(ROOT, 'du-lieu-vao'), path.join(ROOT, 'da-xu-ly'));
  nguon.kiemTraThaSaiCho(cfg);        // chế độ dev cũng dính bẫy bỏ qua im lặng y hệt vận hành
  const kho = new KhoTracking(goc, out, lop, { mappingKhoiTao: mapKhoiTao });
  await kho.nap(cfg);
  let kq;
  try {
    kq = lop.chayDongBo(nguon, kho, { thoiDiem, ngayGhi, cfg, hoanThanhSau: true });
  } finally {
    if (kq && !kq.boQua && kq.soFile) await kho.luu();
    else xoaChoDaGianh(out);   // không lưu gì thì trả lại cái tên đã giành, đừng để file 0 byte
  }
  // Lưu xong xuôi (tự kiểm tra đã đạt) mới chuyển file nguồn sang 4_DA_XU_LY. Lưu hỏng thì file
  // vẫn nằm trong thư mục thả để bấm chạy lại — không bắt người vận hành đi tìm file.
  if (kq && kq.danhDauFile) kq.danhDauFile();
  console.log('\n=== KẾT QUẢ ' + lop.Utils.dinhDangNgayGio(thoiDiem) + ' ===');
  tomTat(kq, cfg).forEach(d => console.log('  ' + d));
  if (kq.canhBao.length) console.log('\nCần xem:\n  · ' + kq.canhBao.slice(0, 25).join('\n  · ') + (kq.canhBao.length > 25 ? '\n  · … và ' + (kq.canhBao.length - 25) + ' dòng nữa' : ''));
  if (kq.soFile) console.log('\nĐã ghi: ' + out);
}

// ---------------------------------------------------------------- chế độ VẬN HÀNH (đề bài mục 1.6)

/** Chọn file tracking cho người vận hành; trả về { goc, lyDo } hoặc ném lỗi kèm hướng dẫn. */
function chonFileTracking(cv, thoiDiem) {
  const abs = (p) => path.resolve(cv.__thuMuc, p);
  const autoMoiNhat = (loc) => cacFileXlsx(cv.__ketQua, f => /_AUTO_\d{8}_\d{4}(_\d+)?\.xlsx$/i.test(f) && (!loc || loc(f)))[0] || null;
  const tiepTuc = cv.tiep_tuc_tu_ket_qua_moi_nhat !== false;
  const thang = cv.thang && typeof cv.thang === 'object' ? cv.thang : {};

  if (Object.keys(thang).length) {
    const khoa = thangCua(thoiDiem);                   // giờ Việt Nam, không theo múi giờ máy (YC-40.4)
    if (!thang[khoa]) {
      throw new Error('Chưa khai báo file tracking cho tháng ' + khoa + '.\n' +
        '  Cách sửa: mở CAU_HINH_VAN_HANH.json, trong mục "thang" thêm dòng\n' +
        '      "' + khoa + '": "2_FILE_TRACKING/<tên file của tháng>.xlsx"\n' +
        '  Tool KHÔNG bao giờ tự ghi lùi vào file tháng trước.');
    }
    const f = abs(thang[khoa]);
    if (!fs.existsSync(f)) throw new Error('File tracking tháng ' + khoa + ' không tồn tại: ' + f + '\n  Tải bản .xlsx của tháng từ Google Sheet, đặt vào 2_FILE_TRACKING rồi chạy lại.');
    const base = path.basename(f, '.xlsx');
    const auto = tiepTuc ? autoMoiNhat(x => x.startsWith(base + '_AUTO_')) : null;
    if (auto && auto.t > fs.statSync(f).mtimeMs) return { goc: auto.p, lyDo: 'bản kết quả mới nhất của tháng ' + khoa };
    return { goc: f, lyDo: 'file tracking tháng ' + khoa };
  }
  if (cv.file_tracking) {
    const f = abs(cv.file_tracking);
    if (!fs.existsSync(f)) throw new Error('File tracking khai trong CAU_HINH_VAN_HANH.json không tồn tại: ' + f);
    const base = path.basename(f, '.xlsx');
    const auto = tiepTuc ? autoMoiNhat(x => x.startsWith(base + '_AUTO_')) : null;
    if (auto && auto.t > fs.statSync(f).mtimeMs) return { goc: auto.p, lyDo: 'bản kết quả mới nhất' };
    return { goc: f, lyDo: 'file_tracking trong cấu hình' };
  }
  const ungVien = cacFileXlsx(cv.__fileTracking).map(x => Object.assign({ lyDo: 'file mới nhất trong 2_FILE_TRACKING' }, x))
    .concat(tiepTuc ? cacFileXlsx(cv.__ketQua, f => /_AUTO_\d{8}_\d{4}(_\d+)?\.xlsx$/i.test(f)).map(x => Object.assign({ lyDo: 'bản kết quả mới nhất (chạy tiếp lần trước)' }, x)) : [])
    .sort((a, b) => b.t - a.t);
  if (!ungVien.length) {
    throw new Error('Thư mục 2_FILE_TRACKING chưa có file nào.\n' +
      '  Cách sửa: mở Google Sheet của tháng → File → Tải xuống → Microsoft Excel (.xlsx),\n' +
      '  chép file đó vào ' + cv.__fileTracking + ' rồi bấm lại.');
  }
  return { goc: ungVien[0].p, lyDo: ungVien[0].lyDo };
}

// ------------------------------------------------- bố cục thư mục của vỏ vận hành (GV-v2.6 mục 1)

/**
 * Bố cục MỚI của thư mục giao cho user (`Tool_nhập_liệu`). Chỉ khác bố cục cũ ở ĐƯỜNG DẪN:
 *
 *   1. Thư mục gian hàng mang TÊN SHEET (`Shopee mall`) thay cho mã (`SP_MALL`) — user khỏi
 *      phải nhớ ánh xạ mã ↔ sheet. Ánh xạ nằm ở khóa `thu_muc_gian_hang` của CAU_HINH_VAN_HANH.json.
 *   2. File chạy xong nằm ngay trong `<thư mục gian hàng>/đã xử lý/`, không còn `4_DA_XU_LY` riêng.
 *      File hỏng vào `<thư mục gian hàng>/đã xử lý/LOI/`.
 *
 * MÃ gian hàng (`SP_MALL`…) KHÔNG đổi và không được đổi: Web App trên Google dựng cấu hình từ
 * `src/CaiDat.gs` của chính nó rồi tra sheet theo MÃ. Đổi mã ở máy này là Web App không nhận ra.
 *
 * Lớp này KHÔNG đụng bốn chốt an toàn (`kiemTraThaSaiCho`, `kiemTraTrungGianHang`,
 * `kiemTraGianQuaMapping`, `kiemTraTrackingBanTruoc`) và không đụng phép đọc file — chúng dùng
 * nguyên bản của `NguonThuMuc`. Ở đây chỉ có phép nối đường dẫn.
 */
class NguonThuMucTheoShop extends NguonThuMuc {
  constructor(thuMucTha, tenThuMuc, tenDaXuLy) {
    super(thuMucTha, thuMucTha);
    this.tenThuMuc = tenThuMuc || {};
    this.tenDaXuLy = tenDaXuLy || 'đã xử lý';
  }

  /**
   * mã gian hàng → tên thư mục trên đĩa; chưa khai thì dùng luôn mã (không đoán bừa).
   * 2.10.0: gian TÙY CHỌN (`tuyChon` trong CaiDat — `SP_TIKTAK`) mà `thu_muc_gian_hang` của máy chưa khai (máy cài trước 2.10.0, nút 2 chưa
   * gộp khóa) → dùng TÊN SHEET làm tên thư mục, đúng luật "tên thư mục = tên sheet" của khóa đó. Không thế thì máy cũ mọc thư mục `SP_TIKTAK`.
   */
  tenCua(ma) {
    if (this.tenThuMuc[ma]) return this.tenThuMuc[ma];
    const g = this.cfgGian && this.cfgGian[ma];
    return g && g.tuyChon && g.sheet ? g.sheet : ma;
  }
  thuMucCua(ma) { return path.join(this.vao, this.tenCua(ma)); }
  tenHopLe(cfg) { this.cfgGian = cfg.gianHang; return Object.keys(cfg.gianHang).map(m => this.tenCua(m)); }

  /** Dựng sẵn thư mục thả + thư mục `đã xử lý` cho từng gian hàng, để user thấy chỗ mà thả. */
  taoThuMuc(cfg) {
    this.cfgGian = cfg.gianHang;
    Object.keys(cfg.gianHang).forEach(m => fs.mkdirSync(path.join(this.thuMucCua(m), this.tenDaXuLy), { recursive: true }));
  }

  layFileMoi(cfg) {
    this.cfgGian = cfg.gianHang;
    const files = [];
    for (const gian of Object.keys(cfg.gianHang)) {
      const d = this.thuMucCua(gian);
      for (const f of NguonThuMuc.xlsxTrong(d)) {
        const p = path.join(d, f);
        files.push({
          san: 'SHOPEE', maGianHang: gian, tenFile: f, duongDan: p,
          docBang: () => NguonThuMuc.docBang(p, cfg.chung.ten_sheet_du_lieu)
        });
      }
    }
    return files;
  }

  fileBoQua(cfg) {
    const ds = [];
    for (const gian of Object.keys(cfg.gianHang)) {
      const d = this.thuMucCua(gian);
      if (!fs.existsSync(d)) continue;
      fs.readdirSync(d)
        .filter(f => !/\.xlsx$/i.test(f) && !f.startsWith('~$') && !NguonThuMuc.laFileHeThong(f)
          && fs.statSync(path.join(d, f)).isFile())
        .forEach(f => ds.push(this.tenCua(gian) + '/' + f));
    }
    // Thư mục con KHÔNG khớp tên gian hàng nào: file thả vào đó sẽ không bao giờ được đọc. Phải
    // nhắc ra màn hình — im lặng bỏ qua nghĩa là mất đơn mà không ai biết (NOTES_DEV mục 4.4).
    // Đợt 4: thư mục của sàn khác mà tool CÓ đọc (TikTok Shop — `chay-tiktok.js`) không phải thư mục lạ.
    // macOS trả tên file/thư mục dạng NFD ("đã xử lý" thành "đã xử lý" tách dấu), Windows trả NFC.
    // So chuỗi thô là thư mục ĐÚNG TÊN trên máy Mac bị chấm "tên lạ" → in nhắc sai và người vận hành
    // đi đổi tên thư mục cho "khớp". Chuẩn hóa NFC cả hai phía trước khi so.
    const nfc = (t) => String(t).normalize("NFC");
    const hopLe = this.tenHopLe(cfg).concat(this.thuMucSanKhac || []).map(nfc);
    if (fs.existsSync(this.vao)) {
      for (const ten of fs.readdirSync(this.vao)) {
        const d = path.join(this.vao, ten);
        if (!fs.statSync(d).isDirectory() || hopLe.indexOf(nfc(ten)) >= 0) continue;
        const xlsx = NguonThuMuc.xlsxTrong(d);
        if (xlsx.length) ds.push(ten + '/ (' + xlsx.length + ' file .xlsx trong thư mục KHÔNG PHẢI tên gian hàng; tên hợp lệ: ' + hopLe.join(', ') + ')');
      }
    }
    return ds;
  }

  dongDangCho(cfg) {
    return Object.keys(cfg.gianHang)
      .map(g => this.tenCua(g) + ' ' + NguonThuMuc.xlsxTrong(this.thuMucCua(g)).length)
      .map((x, i) => x + (i === 0 ? ' file' : ''))
      .join(' · ');
  }

  danhDauDaXuLy(f) { this._chuyen(f, path.join(this.thuMucCua(f.maGianHang), this.tenDaXuLy)); }
  danhDauLoi(f) { this._chuyen(f, path.join(this.thuMucCua(f.maGianHang), this.tenDaXuLy, 'LOI')); }
}

/**
 * Đọc đường dẫn thư mục từ CAU_HINH_VAN_HANH.json. Chọn bố cục theo đúng MỘT dấu hiệu:
 *   · có khóa `thu_muc_da_xu_ly`  → bố cục CŨ (một thư mục `4_DA_XU_LY` riêng, thư mục gian hàng mang mã)
 *   · không có                    → bố cục MỚI của GV-v2.6 mục 1
 * Nhờ vậy các bài test đang khai đủ bốn khóa `thu_muc_*` chạy y như cũ, không phải sửa một dòng nào.
 */
function docDuongDan(cv, vh) {
  cv.__thaFile = path.resolve(vh, cv.thu_muc_tha_file || '1_THA_FILE_XUAT');
  cv.__fileTracking = path.resolve(vh, cv.thu_muc_file_tracking || '2_FILE_TRACKING');
  // Không còn `3_KET_QUA`: chế độ Google chỉ sinh nhật ký, và nhật ký nằm trong thư mục `Cấu hình`.
  cv.__ketQua = path.resolve(vh, cv.thu_muc_ket_qua || path.join('Cấu hình', 'nhật ký'));
  cv.__boCucCu = !!cv.thu_muc_da_xu_ly;
  cv.__tenThuMucGian = cv.thu_muc_gian_hang || {};
  cv.__tenDaXuLy = cv.ten_thu_muc_da_xu_ly || 'đã xử lý';
  cv.__daXuLy = cv.__boCucCu
    ? path.resolve(vh, cv.thu_muc_da_xu_ly)
    : path.join(cv.__thaFile, '<tên gian hàng>', cv.__tenDaXuLy);
  fs.mkdirSync(cv.__thaFile, { recursive: true });
  fs.mkdirSync(cv.__ketQua, { recursive: true });
  if (cv.__boCucCu) fs.mkdirSync(cv.__daXuLy, { recursive: true });
  return cv;
}

/**
 * Tìm `CAU_HINH_VAN_HANH.json`. Bố cục cũ để nó ngay gốc thư mục vận hành; bố cục v2.6 để nó trong
 * thư mục `Cấu hình`. Tên thư mục đó có dấu tiếng Việt nên file `.bat` (bắt buộc ASCII thuần, xem
 * NOTES_DEV mục 4.1) không gõ thẳng được — vỏ Node tự dò một cấp thư mục con.
 */
function timFileCauHinh(vh) {
  const ngay = path.join(vh, 'CAU_HINH_VAN_HANH.json');
  if (fs.existsSync(ngay)) return ngay;
  if (!fs.existsSync(vh)) return ngay;
  const con = fs.readdirSync(vh, { withFileTypes: true })
    .filter(d => d.isDirectory())
    .map(d => path.join(vh, d.name, 'CAU_HINH_VAN_HANH.json'))
    .filter(p => fs.existsSync(p));
  if (con.length === 1) return con[0];
  if (con.length > 1) {
    throw new Error('Có ' + con.length + ' file CAU_HINH_VAN_HANH.json trong ' + vh + ':\n' +
      con.map(p => '      · ' + p).join('\n') + '\n' +
      '  Chỉ được có đúng một. Xóa hoặc đổi tên các bản thừa rồi bấm chạy lại.');
  }
  return ngay;
}

/** Nguồn file trên máy, dựng theo đúng bố cục đã đọc được. */
function taoNguon(cv, cfg) {
  if (cv.__boCucCu) return new NguonThuMuc(cv.__thaFile, cv.__daXuLy);
  const n = new NguonThuMucTheoShop(cv.__thaFile, cv.__tenThuMucGian, cv.__tenDaXuLy);
  n.taoThuMuc(cfg);
  n.thuMucSanKhac = [path.basename(TT.taoThuMuc(cv))];        // Đợt 4: dựng sẵn thư mục TikTok Shop, không coi là thư mục lạ
  return n;
}

async function chayVanHanh(thuMuc) {
  const vh = path.resolve(thuMuc);
  const fileCfg = timFileCauHinh(vh);
  if (!fs.existsSync(fileCfg)) throw new Error('Không tìm thấy CAU_HINH_VAN_HANH.json trong ' + vh + '\n' +
    '  File đó phải nằm trong thư mục "Cấu hình", cạnh ba file .bat.\n' +
    '  Bấm đúp 1_CAI_DAT_LAN_DAU.bat một lần: nó tự tạo file từ bản mẫu CAU_HINH_VAN_HANH.mau.json.');
  const cv = docJson(fileCfg);
  cv.__thuMuc = vh;
  docDuongDan(cv, vh);

  const thoiDiem = thamSo('--thoi-diem') ? lop.Utils.parseNgay(thamSo('--thoi-diem')) : new Date();
  const ngayGhi = thamSo('--ngay') || cv.ngay_ghi || null;
  const cfg = lop.Config.tao(cv.cau_hinh);

  // GIAI ĐOẠN 2: ghi thẳng lên Google Sheet qua Web App, không đụng file .xlsx trên máy.
  if (cv.google_sheet && cv.google_sheet.bat === true) return chayVanHanhGoogle(cv, cfg, thoiDiem, ngayGhi);

  fs.mkdirSync(cv.__fileTracking, { recursive: true });   // chỉ chế độ Excel mới cần thư mục này
  const chon = chonFileTracking(cv, thoiDiem);
  const out = duongDanOut(chon.goc, cv.__ketQua, thoiDiem, lop);
  const nhan = lop.Utils.nhanThoiDiem(thoiDiem);
  const fileLog = path.join(cv.__ketQua, 'LOG_' + nhan + '.txt');
  const mapKhoiTao = await mappingKhoiTao(cv.file_mapping_mau ? path.resolve(vh, cv.file_mapping_mau) : null);

  const nguon = taoNguon(cv, cfg);

  console.log('=== KÉO ĐƠN SHOPEE VÀO FILE TRACKING — ' + lop.Utils.dinhDangNgayGio(thoiDiem) + ' ===');
  console.log('Đọc file tracking : ' + path.basename(chon.goc) + '   (' + chon.lyDo + ')');
  console.log('Thư mục thả file  : ' + cv.__thaFile);
  console.log('Đang chờ          : ' + nguon.dongDangCho(cfg));

  // Thả sai chỗ phải hỏng ồn ào TRƯỚC lối ra "không có file mới": ba file .xlsx nằm ở gốc thư mục thả
  // mà báo "không có file mới" là người vận hành yên trí bỏ đi trong khi chưa đơn nào được kéo.
  nguon.kiemTraThaSaiCho(cfg);
  const boQua = nguon.fileBoQua(cfg);
  if (boQua.length) console.log('Bỏ qua (chỉ nhận .xlsx): ' + boQua.join(', '));
  const fileMoi = nguon.layFileMoi(cfg);
  if (!fileMoi.length) {
    console.log('\nKHÔNG CÓ FILE MỚI — không có gì để làm, tool chưa ghi gì cả.');
    console.log('  Vừa chạy xong? File lần trước đã chuyển sang ' + cv.__daXuLy + ' nên không còn nằm ở thư mục thả nữa.');
    console.log('  Muốn chạy tiếp: thả file xuất Shopee (.xlsx, tab "Chờ lấy hàng") vào ' + cv.__thaFile + '\\<TÊN GIAN HÀNG>\\ rồi bấm lại.');
    console.log('  Thả lại đúng file cũ cũng được: đơn đã ghi sẽ bị bỏ qua, không bao giờ ghi trùng.');
    return 2;
  }

  // Soát mã đơn giữa các thư mục gian hàng khi chưa ghi gì: một mã đơn ở hai gian hàng là dấu hiệu
  // chắc chắn của thả nhầm chỗ (lớp 1 chạy lại trong chayDongBo ngay sau đây, tốn thêm một lượt đọc file).
  const daDoc = quetLop1(fileMoi, cfg);
  NguonThuMuc.kiemTraTrungGianHang(daDoc);

  const kho = new KhoTracking(chon.goc, out, lop, { mappingKhoiTao: mapKhoiTao });
  await kho.nap(cfg);
  // D-04: nạp xong mới có sheet Mapping để đối chiếu; nạp chỉ đọc, chưa ghi gì vào file kết quả.
  kiemTraGianQuaMapping(daDoc, kho.docMapping(), cfg);
  const banTruoc = kiemTraTrackingBanTruoc(kho, cfg);
  if (banTruoc) console.log(String.fromCharCode(10) + banTruoc + String.fromCharCode(10));
  let kq;
  try {
    kq = lop.chayDongBo(nguon, kho, { thoiDiem, ngayGhi, cfg, hoanThanhSau: true });
  } finally {
    if (kq && !kq.boQua && kq.soFile) await kho.luu();
    else xoaChoDaGianh(out);   // không lưu gì thì trả lại cái tên đã giành, đừng để file 0 byte
  }
  // Lưu xong xuôi (tự kiểm tra đã đạt) mới chuyển file nguồn sang 4_DA_XU_LY. Lưu hỏng thì file
  // vẫn nằm trong thư mục thả để bấm chạy lại — không bắt người vận hành đi tìm file.
  if (kq && kq.danhDauFile) kq.danhDauFile();

  console.log('\n=== XONG ===');
  tomTat(kq, cfg).forEach(d => console.log('  ' + d));
  if (kq.soFileLoi) console.log('  CÓ FILE LỖI — file đó đã chuyển sang 4_DA_XU_LY\\LOI\\, xem nhật ký bên dưới.');
  console.log('\nFile kết quả: ' + out);
  console.log('Nhật ký     : ' + fileLog);
  if (kq.dongVang) console.log('\nViệc cần làm: mở file kết quả → sheet gian hàng → tìm DÒNG VÀNG → đọc cột "' + cfg.keyin.tieu_de_note + '";\n              sang sheet "Mapping sản phẩm" điền Tên viết tắt cho dòng vàng rồi ghi CÓ ở cột Xác nhận.');
  ghiFileLog(fileLog, 'KÉO ĐƠN — ' + lop.Utils.dinhDangNgayGio(thoiDiem) + '\nFile tracking: ' + chon.goc + ' (' + chon.lyDo + ')\nFile kết quả: ' + out, kq, cfg);
  return kq.soFileLoi ? 1 : 0;
}

/** `--thang` chạy tay: nhận 'yyyy-MM' hoặc 'MM/yyyy'; sai thì ném lỗi rõ ràng chứ không đoán. */
function chuanThangTay(x) {
  const t = String(x == null ? '' : x).trim();
  let m = t.match(/^(\d{4})-(\d{1,2})$/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2);
  m = t.match(/^(\d{1,2})\/(\d{4})$/);
  if (m) return m[2] + '-' + ('0' + m[1]).slice(-2);
  throw new Error('--thang phải có dạng yyyy-MM (ví dụ 2026-08), đang là: ' + t);
}

/**
 * Ghi nhật ký cho lượt Google — ghi CẢ KHI HỎNG. Câu lỗi (kèm mã HTTP thật ở ca lỗi quyền) là thứ duy
 * nhất để dò lại sau, mà cửa sổ đen thì đóng là mất; trước bản này lượt hỏng không để lại dòng nào.
 */
function ghiLogGoogle(fileLog, tieuDe, dong, canhBao, loiFile, loiChung) {
  const ds = [tieuDe, ''].concat(dong || []);
  if (canhBao && canhBao.length) ds.push('', 'CẦN XEM:', ...canhBao.map((c) => '  · ' + c));
  if (loiFile && loiFile.length) ds.push('', 'FILE LỖI:', ...loiFile.map((c) => '  · ' + c));
  if (loiChung) ds.push('', 'LỖI — lượt này KHÔNG xong:', '  ' + String(loiChung).split('\n').join('\n  '));
  try { fs.writeFileSync(fileLog, '\uFEFF' + ds.join('\r\n') + '\r\n', 'utf8'); }
  catch (e) { /* không ghi được nhật ký thì thôi, đừng vì thế mà hỏng cả lượt chạy */ }
}

/**
 * Chế độ Google Sheet (bản 2.5.0). Máy chỉ đọc file xuất rồi gửi lệnh; FILE THÁNG DO MÁY CHỈ ĐỊNH qua
 * `link_thang` trong CAU_HINH_VAN_HANH.json (D-42), Web App mở theo ID và kiểm chéo tên file với tháng.
 * Không sinh file `.xlsx` kết quả. Không có link tháng đang chạy → dừng ngay tại đây, chưa chạm file nào
 * trong thư mục thả, và không bao giờ ghi lùi vào tháng trước.
 */
async function chayVanHanhGoogle(cv, cfg, thoiDiem, ngayGhi) {
  const thangTay = thamSo('--thang') ? chuanThangTay(thamSo('--thang')) : null;
  const thang = thangTay || thangCua(thoiDiem);
  // 2.7.2: tên nhật ký và dòng tiêu đề theo GIỜ VIỆT NAM, không theo múi giờ Windows của máy (tháng đã theo giờ VN từ YC-40.4).
  const gioVN = dongHoVN(thoiDiem);
  const fileLog = path.join(cv.__ketQua, 'LOG_' + lop.Utils.nhanThoiDiem(gioVN) + '.txt');
  const tieuDeLog = 'KÉO ĐƠN LÊN GOOGLE SHEET — ' + lop.Utils.dinhDangNgayGio(gioVN) + '\nTháng: ' + thang;
  // YC-38.3: một RUN id cho cả lượt bấm — gửi kèm mọi POST, in ở dòng tổng kết, ghi vào LOG.
  const runId = taoRunId(thoiDiem, tenMay());
  const run = { runId: runId, file: [], gian: [], donVao: null, loi: null };
  // `link_thang` đi kèm cấu hình Google; cờ `choPhepThangKhac` CHỈ bật ở lượt chạy tay có `--thang`.
  const cauHinhGoogle = Object.assign({}, cv.google_sheet || {},
    { link_thang: cv.link_thang || {}, choPhepThangKhac: !!thangTay });
  const nguon = taoNguon(cv, cfg);
  console.log('=== KÉO ĐƠN SHOPEE LÊN GOOGLE SHEET — ' + lop.Utils.dinhDangNgayGio(gioVN) + ' ===');
  console.log('Đích ghi          : Google Sheet của tháng ' + thang +
    (thangTay ? ' (chạy tay --thang)' : '') + ' (qua Web App Apps Script)');
  console.log('Thư mục thả file  : ' + cv.__thaFile);
  console.log('Đang chờ          : ' + nguon.dongDangCho(cfg));

  try {
    // D-42: tra link tháng NGAY ĐẦU. Thiếu là dừng với câu chuẩn, chưa di chuyển file nào, chưa gọi mạng.
    idFileThang(cauHinhGoogle.link_thang, thang);
    // Kiểm cấu hình Web App TRƯỚC khi đụng tới file của người dùng: thiếu link thì phải hỏng ngay lúc
    // chưa di chuyển gì, để file xuất còn nguyên trong thư mục thả mà bấm lại.
    new WebAppGoogleSheet(Object.assign({ bat: true }, cauHinhGoogle));
    const nhacThangSau = canhBaoThangSau(cauHinhGoogle.link_thang, thang);
    if (nhacThangSau) console.log('  ! ' + nhacThangSau);

    // Thả sai chỗ: dừng trước cả lối ra "không có file mới" (xem chú thích ở chayVanHanh).
    nguon.kiemTraThaSaiCho(cfg);
    // ĐỢT 4 — TikTok Shop. (1) YC-50: thả nhầm SÀN (báo cáo TikTok trong thư mục Shopee, file Shopee/lạ trong thư mục TikTok) → dừng CẢ lượt,
    // chưa ghi gì, chưa chuyển file nào. (2) TikTok chạy trong vòng bọc riêng: lỗi của nó in ra rồi bốn gian Shopee chạy tiếp y như cũ
    // (TT-14) — mã mới hỏng không được làm tắc đường ghi hằng ngày.
    TT.soatThaNhamSan({ lop, cv, cfg, thuMucShopee: (g) => (nguon.thuMucCua ? nguon.thuMucCua(g) : path.join(nguon.vao, g)) });
    let maTT = null, kqTT = null;   // kqTT giữ thống kê TikTok để cộng dòng TỔNG hai sàn (2B.8)
    if (TT.coFile(cv)) {
      try {
        kqTT = await TT.chayTikTok({ lop, cv, thoiDiem, thang, runId, cauHinhGoogle, in: (t) => console.log(t) });
        maTT = kqTT.ma;
      } catch (eTT) {
        maTT = 1;
        console.log('\nLỖI TIKTOK SHOP: ' + eTT.message);
        console.log('  Báo cáo TikTok nằm nguyên trong thư mục để bấm lại. Phần đã ghi lên Google Sheet (nếu có) giữ nguyên, chạy lại không ghi trùng.');
        console.log('  Bốn gian Shopee vẫn chạy tiếp bình thường.');
      }
    }
    const boQua = nguon.fileBoQua(cfg);
    if (boQua.length) console.log('Bỏ qua (chỉ nhận .xlsx): ' + boQua.join(', '));
    const files = nguon.layFileMoi(cfg);
    if (!files.length) {
      if (maTT !== null) {
        console.log('\nShopee: không có file mới trong thư mục bốn gian hàng.');
        return maTT;
      }
      console.log('\nKHÔNG CÓ FILE MỚI — không có gì để làm, tool chưa ghi gì cả.');
      console.log('  Thả file xuất Shopee (.xlsx) vào ' + cv.__thaFile + ' rồi bấm lại.');
      return 2;
    }
    run.file = files.map((f) => f.tenFile);
    run.gian = files.map((f) => lop.Config.gianHang(cfg, f.maGianHang).sheet);

    // lớp 1: đọc từng file; một file hỏng không làm hỏng file khác
    const cacFile = [], loi = [], fileOk = [], fileLoi = [];
    let soDongDoc = 0, soDonDoc = 0, boHuyHoan = 0;
    for (const f of files) {
      try {
        const a = lop.AdapterFileXuat.doc(f.docBang(), { san: f.san, maGianHang: f.maGianHang, tenFile: f.tenFile }, cfg);
        cacFile.push({ maGianHang: f.maGianHang, tenFile: f.tenFile, dong: a.dong });
        const ma = {};
        a.dong.forEach((d) => { ma[d.maDonSan] = 1; });
        soDongDoc += a.dong.length;
        soDonDoc += Object.keys(ma).length;
        boHuyHoan += a.soDonBoQua;
        fileOk.push(f);
      } catch (e) {
        loi.push(f.tenFile + ': ' + e.message);
        fileLoi.push(f);
      }
    }

    // Soát khi chưa gửi gì lên Google và chưa chuyển file nào đi.
    const daDoc = cacFile.map((x) => ({
      maGianHang: x.maGianHang, tenFile: x.tenFile,
      maDon: x.dong.map((d) => d.maDonSan), tenListing: x.dong.map((d) => d.tenListing)
    }));
    NguonThuMuc.kiemTraTrungGianHang(daDoc);
    // D-04: Mapping thật nằm trên Google Sheet, máy này không đọc được trước khi gọi Web App. Có file mẫu
    // trong cấu hình thì đối chiếu tạm bằng file mẫu; không có thì thôi, không đoán bừa.
    kiemTraGianQuaMapping(daDoc, await mappingKhoiTao(cv.file_mapping_mau ? path.resolve(cv.__thuMuc, cv.file_mapping_mau) : null), cfg);

    run.donVao = soDonDoc;
    run.loi = loi.length;
    const kq = await chayLenGoogleSheet({
      lop, cfg, cacFile, thang, ngayGhi, thoiDiem, runId,
      cauHinhGoogle: cauHinhGoogle,
      in: (t) => console.log(t)
    });

    // Ghi lên Google xong MỚI chuyển file nguồn đi (D-48). Gọi mạng hỏng thì file vẫn nằm nguyên chỗ cũ,
    // người vận hành bấm lại là chạy tiếp, không phải đi tìm file trong thư mục đã xử lý.
    fileOk.forEach((f) => nguon.danhDauDaXuLy(f));
    fileLoi.forEach((f) => nguon.danhDauLoi(f));

    const d = [];
    d.push('Đọc ' + files.length + ' file (' + loi.length + ' lỗi) · ' + soDonDoc + ' đơn / ' + soDongDoc + ' dòng hàng');
    if (boHuyHoan) d.push('Bỏ ' + boHuyHoan + ' đơn hủy/hoàn (file tab "Tất cả")');
    d.push('GHI THÊM ' + kq.thongKe.donGhi + ' đơn (' + kq.thongKe.dongGhi + ' dòng) · bỏ qua ' + kq.thongKe.donDaCo + ' đơn đã có');
    d.push('DÒNG VÀNG cần người xem: ' + kq.thongKe.dongVang);
    if (kq.thongKe.tenMoi) d.push('Mapping sản phẩm: thêm ' + kq.thongKe.tenMoi + ' tên hàng mới chờ điền');
    // 2B.8: dòng TỔNG của CẢ LƯỢT khi có cả hai sàn — trước đây '=== XONG ===' chỉ là số của Shopee,
    // người vận hành đọc nhầm thành tổng rồi tưởng TikTok chưa ghi gì.
    const tkTT = kqTT && kqTT.thongKe;
    if (tkTT) {
      d.push('TỔNG CẢ LƯỢT (Shopee + TikTok Shop): ghi ' + (kq.thongKe.donGhi + tkTT.donGhi) + ' đơn · dòng vàng cần xem '
        + (kq.thongKe.dongVang + tkTT.dongVang) + '   [Shopee ' + kq.thongKe.donGhi + ' · TikTok ' + tkTT.donGhi + ']');
    } else if (maTT === 1) {
      d.push('TỔNG CẢ LƯỢT: chỉ có số của Shopee — phần TikTok Shop KHÔNG xong (đọc dòng "LỖI TIKTOK SHOP" ở trên)');
    }
    console.log('\n=== XONG ===');
    d.forEach((x) => console.log('  ' + x));
    // INV-7: chỉ in TÊN file, không in link, không in ID.
    console.log('\nFile trên Google Sheet: ' + (kq.tenFile || '(không rõ tên)'));
    console.log('Nhật ký               : ' + fileLog);
    const canhBao = (nhacThangSau ? [nhacThangSau] : []).concat(kq.canhBao || []);
    canhBao.slice(0, 30).forEach((c) => console.log('  ! ' + c));
    loi.forEach((c) => console.log('  LỖI FILE: ' + c));

    const dongRunXong = dongRunTuKetQua(run, kq);
    console.log('\n' + dongRunXong);
    ghiLogGoogle(fileLog, tieuDeLog + ' · file: ' + (kq.tenFile || ''), [dongRunXong, ''].concat(d), canhBao, loi, null);
    if (maTT === 1) {
      console.log(tkTT ? '\nCHÚ Ý: TikTok Shop đã ghi các báo cáo đọc được, còn báo cáo CHƯA ghi — đọc dòng "LỖI FILE" ở trên.'
        : '\nCHÚ Ý: phần TikTok Shop ở trên KHÔNG xong — đọc dòng "LỖI TIKTOK SHOP".');
    }
    return (loi.length || maTT === 1) ? 1 : 0;
  } catch (e) {
    // D-46: câu lỗi (kể cả mã HTTP thật) phải vào nhật ký, không chỉ trôi qua màn hình rồi mất.
    // YC-38.3: lượt hỏng vẫn có dòng RUN — số nào không chắc thì in "?" chứ không in 0 (Google có thể đã
    // ghi xong rồi mới rớt phản hồi, xem T-WA-05).
    const dongRunLoi = run.file.length ? dongRun(run) : '';
    if (dongRunLoi) console.log('\n' + dongRunLoi);
    ghiLogGoogle(fileLog, tieuDeLog, dongRunLoi ? [dongRunLoi] : [], [], [], e && e.message ? e.message : String(e));
    throw e;
  }
}

// ---------------------------------------------------------------- điểm vào

async function main() {
  const vh = thamSo('--van-hanh');
  if (vh) process.exit(await chayVanHanh(vh));
  await chayDev();
}

// Đợt 4: `require` từ bộ test (chạy trọn nút 4 trong một tiến trình với Web App giả) thì chỉ xuất hàm, không tự chạy.
module.exports = { chayVanHanh, NguonThuMucTheoShop, taoNguon };
if (require.main === module) main().catch(e => {
  console.error('\nLỖI: ' + e.message);
  if (thamSo('--van-hanh')) {
    // Ở chế độ Google Sheet câu 'không ghi gì' là SAI: Apps Script có thể đã ghi xong rồi mới rớt
    // phản hồi. Đo được ở bài T-WA-05: sheet lên 9 dòng trong khi máy vẫn ném lỗi. Nói chắc là nói sai,
    // và người vận hành sẽ đi ghi lại lần nữa.
    var cvG = null;
    try { cvG = docJson(timFileCauHinh(path.resolve(thamSo('--van-hanh')))); } catch (e) { /* không đọc được thì coi như chế độ Excel */ }
    var laGoogle = !!(cvG && cvG.google_sheet && cvG.google_sheet.bat === true);
    console.error(String.fromCharCode(10) + (laGoogle
      ? 'Tool không đụng file gốc trên máy này. Phần đã ghi lên Google Sheet (nếu có) vẫn giữ nguyên;' + String.fromCharCode(10) +
        'chạy lại KHÔNG sinh đơn trùng. Làm theo hướng dẫn ở trên rồi bấm chạy lại;'
      : 'Tool KHÔNG ghi gì vào file gốc. Làm theo hướng dẫn ở trên rồi bấm chạy lại;') +
      String.fromCharCode(10) + 'vẫn lỗi thì chụp màn hình này gửi người phụ trách.');
  }
  process.exit(1);
});
