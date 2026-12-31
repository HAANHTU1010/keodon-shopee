/**
 * AdapterTikTok.gs — LỚP 1 của gian TikTok Shop (Đợt 4, YC-49/50/56; YC-54 chỉ đọc). Nơi DUY NHẤT biết định dạng báo cáo TikTok Seller Center.
 *
 * CHỈ CHẠY TRÊN MÁY (nạp bằng `node/nap-loi.js`), KHÔNG dán lên Apps Script — như `AdapterFileXuat.gs`. Hồ sơ sàn là tri thức kỹ thuật
 * nên nằm trong mã, không nằm trong cấu hình user: TikTok đổi tên cột thì dev sửa file này, user bấm nút 2, KHÔNG phải Deploy Google.
 *
 * BA NGUỒN (đo 15/9 trên file thật; BA đo lại và chốt 16/9):
 *   A · "Sẽ thanh toán"  (Onhold-unsettled-orders-*.xlsx) — cấp SKU, có tiền → ĐƯỜNG CHÍNH, đọc ra ĐƠN CHUẨN (`docSeThanhToan`).
 *   C · Order Export     (Tất cả đơn hàng-*.xlsx)          — KHÔNG DÙNG ở Đợt 4 (D-87 bản sửa 16/9, YC-57 hủy): cột Ngày là NGÀY CHẠY
 *                                                            tool như Shopee. Bộ đọc `docOrderExport` + đường RTS giữ lại nhưng TẮT (hồ sơ `ngay_ghi`).
 *   B · "Đã quyết toán"  (income_*.xlsx)                  — cấp ĐƠN, không ID SKU / Số lượng / Tên sản phẩm → không bao giờ tạo dòng.
 *                                                            Đợt 4 chỉ nhận diện + đọc (`docDaQuyetToan`); INV-1b hoãn Đợt 5 (D-88).
 *
 * TỪ ĐƠN CHUẨN TRỞ XUỐNG là mã production của bốn gian Shopee — không sửa dòng nào. File này KHÔNG tính thuế, KHÔNG tính phí.
 *
 * TIỀN GHI LÊN SỔ — CHỦ DỰ ÁN CHỐT 19/9 (bản 2.8.1; đè cách ánh xạ H/I/J/K của D-78 và "công thức chốt" BA 16/9 mà bản 2.8.0 ghi):
 *   H (Tổng Tiền SP) = Σ "Số tiền quyết toán ước tính" của mọi dòng SKU trong đơn (cột E của báo cáo A lúc đo — tool tra theo TÊN cột).
 *   I (MGG Shop) · J (Chi phí) · K (Thuế) để TRỐNG: ĐƠN CHUẨN chỉ mang `tien.H`, lệnh ghi không có khóa I/J/K nên `so_` của vỏ Google ghi ô
 *   rỗng — đúng cách người dùng nhập tay (71/71 đơn tay trên sổ T9 để trống cả ba ô). Công thức sẵn có L = H − I − J − K ra đúng H.
 *   Vì sao đổi: 2.8.0 ghi H = tiền trước giảm rồi trừ I/J/K — L đúng nhưng H lệch cách ghi tay (0/71 đơn khớp) và cột H của sheet trộn
 *   hai nghĩa (D-91). Nay H khớp tay 68/71 đơn (2 đơn lệch đúng phí SFR mà màn hình Seller Center tách riêng, 1 ô tay để trống).
 *
 * TỰ KIỂM — hàng rào tiền BA 16/9, GIỮ NGUYÊN. Bốn số THÀNH PHẦN dựng từ các cột khác, CHUNG cho A và B (đo A 130/130 dòng, B 311/311):
 *   h = Tổng phụ trước giảm giá + Tổng phụ hoàn tiền trước giảm giá của người bán
 *   i = −(Giảm giá của người bán + Khoản hoàn tiền giảm giá của người bán)
 *   k = −(Thuế GTGT + Thuế TNCN)            (thuế trong báo cáo luôn ≤ 0 nên bằng |GTGT| + |TNCN|; gặp thuế DƯƠNG là dừng)
 *   j = −(Tổng phí) − k
 *   Từng đơn: h − i − j − k = Số tiền quyết toán. Bốn số này KHÔNG ghi lên sổ (trong mã là `thanhPhan`, và H/I/J/K của từng dòng); chúng là
 *   phép đối chiếu ĐỘC LẬP với chính con số được ghi: TikTok đổi nghĩa cột quyết toán hay đổi cách tính phí thì đơn bình thường lệch và
 *   tool DỪNG cả phần TikTok, không ghi đơn nào (`kiemTuKiem`). Lệch MỘT ĐỒNG là dừng.
 * THUẾ TIKTOK LÀM TRÒN CHẴN (half-even) 1% và 0,5% trên Tổng doanh thu (BA đo 122/123 dòng; một đơn tính trên cơ sở khác) — lõi Shopee làm
 * tròn lên nên lệch 1 đ ở 64/130 dòng. CẤM tự dựng công thức thuế cho TikTok: luôn lấy số từ báo cáo.
 *
 * CÓ ĐƠN LÀ GHI — CHỦ DỰ ÁN CHỐT 16/9 sáng (đè luật "bỏ đơn" D-83 của BA):
 *   Tool đẩy lên ĐỦ ĐƠN, ĐỦ SỐ như báo cáo; đơn bất thường thì TÔ VÀNG + ghi lý do vào cột Note để người dùng soát tay.
 *   Lý do: người dùng vẫn soát lượt chạy (3 tiếng nhập tay → 20 phút), và tool KHÔNG BAO GIỜ sửa dòng đã ghi nên phần họ chỉnh tay
 *   không bị đè. Bỏ đơn mới là cái hại: sổ thiếu đơn, không ai biết mà tìm.
 *   Dấu hiệu bất thường ghi vào Note (nhiều dấu thì ghi hết): Tổng phụ trước giảm giá = 0 (đơn hủy) · hoàn TOÀN BỘ ·
 *   hoàn MỘT PHẦN · "Đang chờ hoàn tất trả hàng/hoàn tiền" · quyết toán ước tính = 0 (TikTok chưa tính phí) · lý do chưa quyết toán khác.
 *   NHÓM DUY NHẤT BỊ BỎ: giao dịch KHÔNG phải "Đơn hàng" (quảng cáo, điều chỉnh…) — không có tên hàng/số lượng nên không dựng được dòng kho.
 *   Đo 15/9: 129 đơn → ghi hết, 8 đơn mang Note (7 hủy/hoàn + 1 chưa chốt tiền).
 *
 * BẪY:
 *   1. Mã đơn là CHUỖI 18 chữ số (> Number.MAX_SAFE_INTEGER). Không bao giờ ép sang số; ô đã thành số là DỪNG.
 *   2. Mọi ô là CHUỖI, kể cả tiền → phép nguyên CHẶT, KHÔNG dùng `Utils.parseTien` (hiểu "1.234" là một nghìn hai trăm ba tư).
 *   3. Phí/giảm giá mang dấu âm nhưng CÓ khoản dương (hoàn phí SFR): ĐỔI DẤU, không trị tuyệt đối.
 *   4. Đơn nhiều SKU: phí PHÂN BỔ THEO DÒNG → cộng theo dòng là đúng (ngược Order Export, nơi Order Amount lặp ở mọi dòng).
 *   5. A: tiêu đề dòng 5, dữ liệu 6 · B: tiêu đề 1, dữ liệu 2 · C: tiêu đề 1, mô tả cột dòng 2, dữ liệu 3.
 *   6. Ngày A/B 'yyyy/MM/dd'; C 'dd/MM/yyyy HH:mm:ss' — tách tay theo hồ sơ.
 *   7. `<dimension>` của cả BA loại file SAI (A khai A1:BX6 cho 135 dòng, B A1:BO3, C "A1") — vỏ dò lại vùng; ở đây đối chiếu với số khai
 *      của chính báo cáo: A ô "Tổng số giao dịch"; B sheet "Báo cáo" (Tổng số tiền quyết toán, Tổng phụ trước giảm giá); C số dòng đọc
 *      được không ít hơn vùng khai. Lệch là DỪNG.
 *
 * TIKTOK ĐỔI MẪU XUẤT (đo 20/12/2026, bản 2.10.1) — file A tải 18/12 khác file A 15/9 và 11/12:
 *   · tên file `Onhold-unsettled-orders-<từ>-<đến>(UTC+7).xlsx` → `onhold_<yyyyMMddHHmmss>(UTC+7).xlsx`;
 *   · tên sheet `Đơn hàng chưa quyết toán và kho` → `Unsettled order and adjustment` (tiếng Anh, tiêu đề cột vẫn tiếng Việt)
 *     — CHÍNH chỗ này làm 2.10.0 báo "THẢ NHẦM SÀN" và chặn cả lượt (kể cả Shopee) ngày 19/12;
 *   · "Thời gian tải xuống" `2026-12-11 10:14:07` → `2026/12/18 07:08:25 UTC+7`; "Tổng số giao dịch" số → chuỗi;
 *   · "Ngày tạo giao dịch" có thêm giờ; "Lý do chưa quyết toán" đổi chữ ("Đang chờ giao kiện hàng" → "Chờ giao hàng");
 *   · cột: thêm 7, bỏ 6 (đã bắt đầu từ file 11/12 — tool đọc theo tên cột nên lúc đó vẫn chạy). Các cột tool dùng giữ nguyên tên;
 *     tự kiểm tiền khớp 36/36 đơn.
 * CHỐNG VỠ KHI TIKTOK ĐỔI MẪU LẦN SAU (2.10.1) — nhận diện theo NỘI DUNG, không theo cái vỏ:
 *   · nhận ra báo cáo bằng BỘ CỘT NHẬN DIỆN (`cot_nhan_dien`) ở bất kỳ sheet nào; tên sheet chỉ là gợi ý (`ten_sheet` + `ten_sheet_khac`);
 *   · dòng tiêu đề TÌM trong 30 dòng đầu (không cố định dòng 5); ô khai "Tổng số giao dịch"/"Thời gian tải xuống" tìm theo NHÃN;
 *   · tên cột tra: đúng tên → bí danh (`bi_danh`) → khác chữ hoa/thường mà chỉ khớp ĐÚNG MỘT cột;
 *   · ngày nhận cả `yyyy/MM/dd` lẫn `yyyy-MM-dd`, có/không kèm giờ; cột ngày tạo đơn KHÔNG dùng để ghi (ngày ghi = ngày chạy) nên đọc
 *     hỏng thì chỉ nhắc, không dừng;
 *   · lý do trả hàng nhận theo TỪ KHÓA (trả hàng / hoàn tiền), lý do lạ chưa gặp thì NHẮC trong nhật ký (không tô vàng);
 *   · file trông như báo cáo "Sẽ thanh toán" (tên file onhold/unsettled, hoặc có nhãn "Thời gian tải xuống"/"Tổng số giao dịch") mà
 *     thiếu cột → lỗi THIEU_COT chỉ chặn phần TikTok, BỐN GIAN SHOPEE VẪN CHẠY — không còn bị coi là "thả nhầm sàn".
 *   Hàng rào an toàn GIỮ NGUYÊN: thiếu cột bắt buộc → dừng TikTok; tự kiểm lệch 1 đ → dừng TikTok; đọc hụt so với ô khai → dừng.
 *
 * HAI THAY ĐỔI CUỐI 12/2026 (đo 31/12/2026, bản 2.10.2):
 *   · "TỔNG PHÍ" CÓ THỂ DƯƠNG ở đơn bình thường: khách tự trả phí ship thì TikTok TẠM CỘNG khoản đó vào "Phí vận chuyển ước tính của người
 *     bán" (dương) khi đơn còn "Chờ giao hàng", chưa trừ phí ship thật. Đơn giá thấp mà ship cao → khoản cộng lớn hơn mọi phí → Tổng phí > 0.
 *     2.10.1 coi "phí dương" là đổi cách ghi tiền và dừng cả báo cáo vì MỘT đơn. Nay phí ròng âm KHÔNG tự nó là lỗi: phép tự kiểm
 *     h − i − j − k = quyết toán vẫn bắt được TikTok đảo dấu cột phí. Giải thích được bằng khoản ship → một dòng nhật ký;
 *     không giải thích được → vẫn ghi, tô vàng + Note. Thuế dương, giảm giá ngược dấu, lệch tiền → theo ngưỡng ở khối CHỊU LỖI dưới đây.
 *   · Cột "Thuế TNCN do TikTok Shop khấu trừ" đổi tên thành "Thuế TNCN/TNDN do TikTok Shop khấu trừ" → `BI_DANH_CHUNG`.
 * CHỊU LỖI (chủ dự án yêu cầu 31/12: "file nào cũng chạy được", không để một chỗ lạ dừng cả báo cáo):
 *   · cột tool KHÔNG cần để ghi (`cot_phu`: thuế, doanh thu, ngày tạo, ID SKU) thiếu/đổi tên → nhắc, vẫn ghi. Thuế triệt tiêu trong phép tự
 *     kiểm (j = −phí − k) nên thiếu nó phép tự kiểm vẫn nguyên giá trị;
 *   · cột cần dùng bị đổi tên NHẸ → `doTenGan` tự nhận khi chỉ có đúng một cột lạ gần giống và không khác chữ đổi nghĩa; cột tiền nhận
 *     nhầm thì phép tự kiểm lệch hàng loạt → dừng;
 *   · VÀI đơn lệch tiền (≤ 10% số đơn, tối thiểu 1) → ghi đúng số TikTok trả, TÔ VÀNG + Note; lệch NHIỀU hơn = TikTok đổi cách tính → DỪNG.
 *     Đè luật BA 16/9 "một đơn lệch là dừng cả phần TikTok";
 *   · giao dịch không phải đơn hàng (điều chỉnh, quảng cáo) để trống số lượng/tiền → bỏ qua đúng dòng đó, không dừng;
 *   · một file hỏng trong nhiều file → `chay-tiktok.js` ghi các file tốt, file hỏng nằm lại, mã thoát 1.
 */
var AdapterTikTok = (function () {

  var MA_GIAN = 'TT_SHOP';
  var TEN_SHEET_DICH = 'TikTok Shop';
  var LY_DO_TRA_HANG = 'Đang chờ hoàn tất trả hàng/hoàn tiền';

  /** 76 tiêu đề báo cáo A đo ngày 15/9/2026 — để gọi tên cột LẠ khi TikTok thêm cột (chỉ nhắc, vẫn đọc). */
  var TIEU_DE_A_15_9 = ['Loại giao dịch', 'ID đơn hàng/điều chỉnh', 'Ngày tạo giao dịch', 'Đơn vị tiền tệ', 'Số tiền quyết toán ước tính',
    'Thời gian quyết toán dự kiến', 'Lý do chưa quyết toán', 'ID đơn hàng liên quan', 'Ngày tạo đơn hàng', 'Ngày vận chuyển đơn hàng',
    'Ngày giao đơn hàng', 'ID SKU', 'Số lượng', 'Tên sản phẩm', 'Tên SKU', 'Tổng doanh thu', 'Tổng phụ sau giảm giá của người bán',
    'Tổng phụ trước giảm giá', 'Giảm giá của người bán', 'Tổng phụ của khoản hoàn tiền sau giảm giá của người bán',
    'Tổng phụ hoàn tiền trước giảm giá của người bán', 'Khoản hoàn tiền giảm giá của người bán', 'Tổng phí', 'Phí giao dịch ước tính',
    'Phí hoa hồng của TikTok Shop', 'Phí vận chuyển ước tính của người bán', 'Phí vận chuyển thực tế', 'Chiết khấu phí vận chuyển của nền tảng',
    'Chi phí vận chuyển của khách hàng', 'Phí vận chuyển trả hàng thực tế', 'Phí vận chuyển của khách hàng được hoàn lại', 'Hoàn phí SFR',
    'Trợ cấp giao hàng không thành công', 'Trợ giá vận chuyển', 'Hoa hồng liên kết ước tính',
    'Hoa hồng liên kết trước thuế TNCN (thuế thu nhập cá nhân)', 'Thuế TNCN đã khấu trừ', 'Hoa hồng liên kết Quảng cáo cửa hàng',
    'Hoa hồng của Quảng cáo cửa hàng liên kết trước thuế TNCN',
    'Thuế thu nhập cá nhân đã được khấu trừ vào khoản hoa hồng của Quảng cáo cửa hàng liên kết', 'Hoa hồng của đối tác liên kết',
    'Tiền cọc hoa hồng liên kết', 'Hoàn hoa hồng liên kết', 'Hoa hồng quảng cáo cửa hàng của Đối tác liên kết', 'Phí dịch vụ SFP',
    'Phí dịch vụ hoàn tiền thưởng', 'Phí dịch vụ Ưu đãi đặc biệt trên LIVE', 'Phí dịch vụ Voucher Xtra', 'Phí xử lý đơn hàng',
    'Phí dịch vụ Chương trình EAMS', 'Phí dịch vụ Flash Sale', 'Thuế GTGT do TikTok Shop khấu trừ', 'Thuế TNCN do TikTok Shop khấu trừ',
    'Phí chương trình TikTok PayLater', 'Phí nguồn lực chiến dịch', 'Phí dịch vụ SFR', 'Voucher GMV Max', 'Thuế bán hàng của voucher GMV Max',
    'Gói dịch vụ được quản lý (thuế bán hàng)', 'Gói dịch vụ được quản lý (phí mỗi đơn hàng)', 'Phí quảng cáo GMV Max', 'Số tiền điều chỉnh',
    'ID đơn hàng liên quan', 'Khách thanh toán', 'Tiền hoàn của khách', 'Giảm giá voucher đồng chi trả của người bán',
    'Hoàn tiền giảm giá voucher đồng chi trả của người bán', 'Giảm giá của nền tảng', 'Hoàn tiền giảm giá của nền tảng',
    'Giảm giá voucher đồng chi trả của nền tảng', 'Hoàn tiền giảm giá voucher đồng chi trả của nền tảng',
    'Phí vận chuyển khách hàng thanh toán trước giảm giá', 'Giảm phí vận chuyển của người bán',
    'TikTok Shop giảm phí vận chuyển cho khách hàng', 'Trọng lượng kiện hàng ước tính', 'Trọng lượng kiện hàng được tính phí'];

  /** Cột MỚI của mẫu báo cáo A đo 20/12/2026 (file tải 11/12 và 18/12) — đã biết, không nhắc "cột lạ". */
  var TIEU_DE_A_THEM_12_2026 = ['Hoàn tiền chương trình đảm bảo', 'Phí vận hành logistic', 'Hoa hồng Đối tác TikTok Shop',
    'Phí tối ưu hóa doanh số thuần (NSO)', 'Chi phí marketing của Công cụ AI tự động đề xuất kinh doanh', 'Phí vận chuyển chiều đi',
    'Phí vận chuyển hàng trả'];

  /** Số dòng đầu sheet được dò để tìm dòng tiêu đề (A đang ở dòng 5, B/C ở dòng 1). */
  var SO_DONG_DO_TIEU_DE = 30;

  /** Bảy cột tiền THÀNH PHẦN của phép tự kiểm — cùng TÊN ở báo cáo A và B. Không cột nào trong số này được ghi lên sổ. */
  var COT_TIEN = {
    tien_truoc_giam: 'Tổng phụ trước giảm giá',
    hoan_truoc_giam: 'Tổng phụ hoàn tiền trước giảm giá của người bán',
    giam_gia_shop: 'Giảm giá của người bán',                    // ÂM
    hoan_giam_gia_shop: 'Khoản hoàn tiền giảm giá của người bán', // DƯƠNG khi có hoàn
    tong_phi: 'Tổng phí',                                         // ÂM, đã gồm thuế; có khoản dương
    thue_gtgt: 'Thuế GTGT do TikTok Shop khấu trừ',               // ÂM
    thue_tncn: 'Thuế TNCN do TikTok Shop khấu trừ'                // ÂM
  };

  /**
   * Bí danh tên cột dùng CHUNG cho báo cáo A và B (tên gốc → [tên khác]). TikTok đổi tên một cột tool dùng thì thêm tên mới vào đây.
   * Tên trong bí danh tự được coi là cột đã biết (không nhắc "cột lạ").
   */
  var BI_DANH_CHUNG = {
    'Thuế TNCN do TikTok Shop khấu trừ': ['Thuế TNCN/TNDN do TikTok Shop khấu trừ']   // file tải 31/12/2026
  };

  /** HỒ SƠ SÀN — khung BA chốt, tên cột đo từ file thật. Thêm sàn/báo cáo mới là thêm một hồ sơ, không thêm nhánh rẽ. */
  var HO_SO = {
    TIKTOK_SE_THANH_TOAN: {
      ma: 'TIKTOK_SE_THANH_TOAN',
      ten_bao_cao: 'Sẽ thanh toán (Tài chính → Giao dịch → tab "Sẽ thanh toán")',
      ten_hien_thi: 'TikTok Shop', ma_gian: MA_GIAN, sheet_dich: TEN_SHEET_DICH,
      van_tay: {
        ten_sheet: 'Đơn hàng chưa quyết toán và kho',
        ten_sheet_khac: ['Unsettled order and adjustment'],   // mẫu 12/2026 — tên sheet chỉ là GỢI Ý, nhận diện thật bằng `cot_nhan_dien`
        // Ba cột này cùng có mặt = báo cáo "Sẽ thanh toán", dù sheet tên gì (báo cáo B không có hai cột sau).
        cot_nhan_dien: ['ID đơn hàng/điều chỉnh', 'Số tiền quyết toán ước tính', 'Lý do chưa quyết toán'],
        // Dấu hiệu PHỤ: file trông như báo cáo này dù cột đổi hết → nhận là A (rồi THIEU_COT chặn riêng TikTok), không coi là thả nhầm sàn.
        tu_khoa_ten_file: ['onhold', 'unsettled'],            // chuỗi thường (không RegExp) để hồ sơ sao chép JSON được
        dong_tieu_de: 5,                                      // dòng MONG ĐỢI; không khớp thì dò `SO_DONG_DO_TIEU_DE` dòng đầu
        dong_du_lieu_dau: 6,
        o_tong_giao_dich: { dong: 3, nhan: 'Tổng số giao dịch' },
        o_thoi_gian_tai: { dong: 2, nhan: 'Thời gian tải xuống' },
        cot_bat_buoc: [
          'ID đơn hàng/điều chỉnh', 'Tên SKU',
          'Tên sản phẩm', 'Số lượng', 'Tổng phụ trước giảm giá',
          'Giảm giá của người bán', 'Tổng phí',
          'Số tiền quyết toán ước tính',
          'Tổng phụ hoàn tiền trước giảm giá của người bán', 'Khoản hoàn tiền giảm giá của người bán',
          // Hai cột này KHÔNG có trong danh sách của đề bài nhưng PHẢI bắt buộc: vế (c) của D-83 ("Đang chờ hoàn tất trả hàng/hoàn tiền")
          // và phép lọc 'Đơn hàng' đọc chúng. Thiếu mà vẫn chạy là luật tắt LẶNG — đơn đang trả hàng vào sổ, trừ kho oan.
          'Loại giao dịch', 'Lý do chưa quyết toán'
        ],
        // Có thì dùng (đối chiếu, xếp thứ tự), thiếu thì chỉ nhắc — không cột nào quyết định thứ được ghi lên sổ (2.10.2).
        cot_phu: ['Ngày tạo đơn hàng', 'ID SKU', 'Tổng doanh thu', 'Thuế GTGT do TikTok Shop khấu trừ', 'Thuế TNCN do TikTok Shop khấu trừ']
      },
      cot: {
        ma_don: 'ID đơn hàng/điều chỉnh',               // CHUỖI 18 chữ số
        ngay: 'Ngày tạo đơn hàng',                        // 'yyyy/MM/dd' — dự phòng khi Order Export không có RTS Time
        ten_tren_san: 'Tên sản phẩm',                     // → khoá Mapping cột "Tên trên Shopee"
        phan_loai: 'Tên SKU',                             // → khoá Mapping cột "Phân loại"
        ma_sku_ghi_chu: 'ID SKU',                         // chỉ để đối chiếu, KHÔNG phải khoá
        so_luong: 'Số lượng',
        doanh_thu: 'Tổng doanh thu',
        tien_truoc_giam: COT_TIEN.tien_truoc_giam, hoan_truoc_giam: COT_TIEN.hoan_truoc_giam,
        giam_gia_shop: COT_TIEN.giam_gia_shop, hoan_giam_gia_shop: COT_TIEN.hoan_giam_gia_shop,
        tong_phi: COT_TIEN.tong_phi, thue_gtgt: COT_TIEN.thue_gtgt, thue_tncn: COT_TIEN.thue_tncn,
        van_chuyen_tam: 'Phí vận chuyển ước tính của người bán',  // KHÔNG bắt buộc: chỉ để giải thích "Tổng phí" dương (2.10.2)
        quyet_toan: 'Số tiền quyết toán ước tính',        // → cột H "Tổng Tiền SP" (chủ dự án 19/9) + vế phải của TỰ KIỂM
        loai_giao_dich: 'Loại giao dịch',                 // BẮT BUỘC: chỉ nhận 'Đơn hàng'
        ly_do_chua_quyet_toan: 'Lý do chưa quyết toán'    // BẮT BUỘC: vế (c) của D-83
      },
      loai_giao_dich_don: 'Đơn hàng',
      ly_do_treo: [LY_DO_TRA_HANG],
      // TikTok đổi chữ của lý do (12/2026: "Đang chờ giao kiện hàng" → "Chờ giao hàng") → lý do trả hàng nhận theo TỪ KHÓA, không chỉ khớp đúng chữ.
      ly_do_treo_tu_khoa: ['trả hàng', 'hoàn tiền', 'hoàn hàng', 'return', 'refund'],
      // Lý do đã gặp, BÌNH THƯỜNG (không tô vàng). Lý do ngoài danh sách này và không khớp mẫu trả hàng → nhắc trong nhật ký, vẫn không tô vàng.
      ly_do_binh_thuong: ['Đang chờ giao kiện hàng', 'Đã giao đơn hàng và đang chờ quyết toán', 'Chờ giao hàng'],
      bi_danh: BI_DANH_CHUNG,
      phi_va_giam_gia_mang_dau_am: true,
      phi_phan_bo_theo_dong: true,
      dinh_dang_ngay: 'yyyy/MM/dd',
      moi_o_la_chuoi: true,
      khoa_chong_trung: 'ma_don',
      gop_o_theo_cum_don: true,
      // D-87 BẢN SỬA (chủ dự án chốt 16/9 ~0h30, YC-57 HỦY): cột A = NGÀY CHẠY TOOL, y hệt bốn gian Shopee (`ngayGhi` sẵn có) — MỘT file
      // đầu vào. Lượt đầu ~50 đơn từ đầu tháng cùng mang ngày bấm nút (chủ dự án chấp nhận, hướng dẫn đã ghi).
      // Còn giữ hai giá trị cũ để đổi được không sửa mã: 'RTS_ORDER_EXPORT' (cần thêm file Tất cả đơn hàng) · 'NGAY_TAO_DON'.
      ngay_ghi: 'NGAY_CHAY',
      // Đơn không có trong Order Export (BA chốt) hoặc có mà RTS Time còn trống (chưa sắp xếp vận chuyển — dev xếp chung ca, chờ BA duyệt):
      // 'GHI_VANG' = vẫn ghi, cột A = Ngày tạo đơn, tô vàng + note · 'TREO' = không ghi, lượt sau ghi khi đã có RTS.
      thieu_rts: 'GHI_VANG',
      tieu_de_da_biet: TIEU_DE_A_15_9.concat(TIEU_DE_A_THEM_12_2026)
    },

    TIKTOK_DA_QUYET_TOAN: {
      ma: 'TIKTOK_DA_QUYET_TOAN',
      ten_bao_cao: 'Đã quyết toán (Tài chính → Giao dịch → tab "Đã quyết toán")',
      ten_hien_thi: 'TikTok Shop', ma_gian: MA_GIAN, sheet_dich: TEN_SHEET_DICH,
      van_tay: {
        ten_sheet: 'Chi tiết đơn hàng',
        sheet_kem: ['Báo cáo', 'Lịch sử rút tiền', 'Giải thích về phí'],
        cot_nhan_dien: ['ID đơn hàng/điều chỉnh', 'Tổng số tiền quyết toán'],
        dong_tieu_de: 1,
        dong_du_lieu_dau: 2,
        cot_bat_buoc: [
          'ID đơn hàng/điều chỉnh', 'Loại giao dịch', 'Thời gian tạo đơn hàng', 'Tổng số tiền quyết toán',
          'Tổng phụ trước giảm giá', 'Giảm giá của người bán',
          'Tổng phụ hoàn tiền trước giảm giá của người bán', 'Khoản hoàn tiền giảm giá của người bán',
          'Tổng phí', 'Thuế GTGT do TikTok Shop khấu trừ', 'Thuế TNCN do TikTok Shop khấu trừ'
        ],
        // Bẫy 7 — đối chiếu tổng của chính báo cáo (sheet "Báo cáo"): cộng MỌI dòng "Chi tiết đơn hàng" (kể cả dòng quảng cáo).
        doi_chieu_bao_cao: { sheet: 'Báo cáo', o: [['Tổng số tiền quyết toán', 'quyet_toan'], ['Tổng phụ trước giảm giá', 'tien_truoc_giam']] }
      },
      cot: {
        ma_don: 'ID đơn hàng/điều chỉnh', loai_giao_dich: 'Loại giao dịch', ngay: 'Thời gian tạo đơn hàng',
        quyet_toan: 'Tổng số tiền quyết toán',
        tien_truoc_giam: COT_TIEN.tien_truoc_giam, hoan_truoc_giam: COT_TIEN.hoan_truoc_giam,
        giam_gia_shop: COT_TIEN.giam_gia_shop, hoan_giam_gia_shop: COT_TIEN.hoan_giam_gia_shop,
        tong_phi: COT_TIEN.tong_phi, thue_gtgt: COT_TIEN.thue_gtgt, thue_tncn: COT_TIEN.thue_tncn
      },
      bi_danh: BI_DANH_CHUNG,
      loai_giao_dich_don: 'Đơn hàng',                    // bỏ 36 dòng "GMV thanh toán cho Quảng cáo TikTok"
      tao_dong_moi: false,                                // KHÔNG BAO GIỜ: không có ID SKU / Số lượng / Tên sản phẩm
      // INV-1b (D-81) — cập nhật 4 ô H I J K của đơn DO TOOL GHI. HOÃN SANG ĐỢT 5 (D-88). Công tắc TẮT.
      // Khi làm: theo luật tiền 19/9, H = "Tổng số tiền quyết toán" của đơn, I/J/K để trống — KHÔNG ghi `tien` thành phần của bộ đọc B.
      cap_nhat_tien_inv1b: false
    },

    TIKTOK_ORDER_EXPORT: {
      ma: 'TIKTOK_ORDER_EXPORT',
      ten_bao_cao: 'Tất cả đơn hàng (Đơn hàng → Xuất)',
      van_tay: {
        ten_sheet: 'OrderSKUList', cot_nhan_dien: ['Order ID', 'RTS Time'], dong_tieu_de: 1, dong_du_lieu_dau: 3,
        cot_bat_buoc: ['Order ID', 'RTS Time', 'SKU ID', 'Product Name', 'Variation', 'Quantity']
      },
      // CHỈ đọc hai cột. File có 10 cột người mua (Recipient, Phone #, địa chỉ…) — không cột nào được lấy ra khỏi bảng (INV-4).
      cot: { ma_don: 'Order ID', rts: 'RTS Time', trang_thai: 'Order Status' },
      dinh_dang_ngay: 'dd/MM/yyyy HH:mm:ss'
    }
  };

  /** Tên sheet dữ liệu của file xuất Shopee — chỉ để NHẬN RA thả nhầm sàn. */
  var TEN_SHEET_SHOPEE = 'orders';

  // ---------------------------------------------------------------- tiện ích

  function tenCot(s) { return Utils.nfc(s).replace(/\s+/g, ' ').trim(); }

  function chiMuc(dongTieuDe) {
    var m = {};
    (dongTieuDe || []).forEach(function (t, i) { var k = tenCot(t); if (k && !(k in m)) m[k] = i; });
    return m;
  }

  /**
   * Chỉ số cột của `ten` trong chỉ mục `cm` (của `chiMuc`): đúng tên → bí danh của hồ sơ → khác chữ hoa/thường mà khớp ĐÚNG MỘT cột.
   * Không thấy → undefined. KHÔNG đoán gần đúng (bỏ dấu, cắt chữ…): khớp nhầm cột tiền là ghi sai số, tệ hơn dừng.
   */
  function timCot(cm, ten, hs) {
    var k = tenCot(ten);
    if (k in cm) return cm[k];
    var bd = (hs && hs.bi_danh && hs.bi_danh[ten]) || [];
    for (var i = 0; i < bd.length; i++) { if (tenCot(bd[i]) in cm) return cm[tenCot(bd[i])]; }
    var thuong = [k].concat(bd.map(tenCot)).map(function (x) { return x.toLowerCase(); });
    var gap = Object.keys(cm).filter(function (t) { return thuong.indexOf(t.toLowerCase()) >= 0; });
    if (!gap.length) { var gan = doTenGan(cm, k, hs); return gan === null ? undefined : cm[gan]; }
    return gap.length === 1 ? cm[gap[0]] : undefined;
  }

  /** Ngưỡng giống nhau (hệ số Dice trên tập chữ) để tự nhận một cột đổi tên. */
  var NGUONG_TEN_GAN = 0.75;
  /** Chữ làm ĐỔI NGHĨA cột: có ở tên này mà không có ở tên kia thì không bao giờ coi là cùng cột ("Số lượng" ≠ "Số lượng hoàn"). */
  var CHU_DOI_NGHIA = ['hoàn', 'trả', 'giảm', 'trước', 'sau', 'hủy', 'huỷ', 'phụ', 'phí', 'thuế', 'chưa', 'không', 'đã', 'ngày', 'id', 'tên', 'loại', 'gtgt', 'tncn'];

  function tapChu(s) {
    var m = {};
    tenCot(s).toLowerCase().split(/[\s\/,.()\-:;]+/).forEach(function (x) { if (x) m[x] = 1; });
    return m;
  }

  function doGiong(a, b) {
    var A = tapChu(a), B = tapChu(b), ka = Object.keys(A), kb = Object.keys(B);
    if (CHU_DOI_NGHIA.some(function (x) { return !!A[x] !== !!B[x]; })) return 0;
    var chung = ka.filter(function (x) { return B[x]; }).length;
    return ka.length + kb.length ? 2 * chung / (ka.length + kb.length) : 0;
  }

  /**
   * Cột bị TikTok đổi tên nhẹ: trả tên cột LẠ (chưa từng biết) duy nhất đủ giống `ten`; không có hoặc có từ hai trở lên → null (không đoán).
   * Chỉ áp cho hồ sơ có `tieu_de_da_biet` (báo cáo A), vì phải biết cột nào là lạ.
   */
  function doTenGan(cm, ten, hs) {
    if (!hs || !hs.tieu_de_da_biet || hs.do_ten_gan === false) return null;
    var biet = {};
    hs.tieu_de_da_biet.forEach(function (t) { biet[tenCot(t).toLowerCase()] = 1; });
    var gan = Object.keys(cm).filter(function (t) { return !biet[t.toLowerCase()] && doGiong(ten, t) >= NGUONG_TEN_GAN; });
    return gan.length === 1 ? gan[0] : null;
  }

  function coCot(cm, ten, hs) { return timCot(cm, ten, hs) !== undefined; }

  /** Chuỗi `s` có chứa (không phân biệt hoa/thường) một trong các từ khóa không. */
  function chuaTuKhoa(s, ds) {
    var t = Utils.nfc(s == null ? '' : s).toLowerCase();
    return !!t && (ds || []).some(function (k) { return t.indexOf(Utils.nfc(k).toLowerCase()) >= 0; });
  }

  /**
   * Dòng tiêu đề (đếm từ 1) của hồ sơ `hs` trong `bang`: dòng mong đợi nếu nó chứa đủ `cot_nhan_dien`, không thì dòng ĐẦU TIÊN trong
   * `SO_DONG_DO_TIEU_DE` dòng đầu chứa đủ. Không có → null. `van_tay.tim_tieu_de === false` tắt việc dò (chỉ để test dựng đối chứng âm).
   */
  function timDongTieuDe(bang, hs) {
    var vt = hs.van_tay, can = vt.cot_nhan_dien || vt.cot_bat_buoc || [];
    if (!can.length) return null;
    var du = function (r) { var cm = chiMuc(bang[r - 1] || []); return can.every(function (c) { return coCot(cm, c, hs); }); };
    if (du(vt.dong_tieu_de)) return vt.dong_tieu_de;
    if (vt.tim_tieu_de === false) return null;
    for (var r = 1; r <= Math.min(bang.length, SO_DONG_DO_TIEU_DE); r++) { if (du(r)) return r; }
    return null;
  }

  /** Dòng (đếm từ 1) trong `SO_DONG_DO_TIEU_DE` dòng đầu khớp NHIỀU cột bắt buộc nhất — để báo đúng cột thiếu khi không dòng nào đủ. */
  function dongGiongTieuDeNhat(bang, hs) {
    var vt = hs.van_tay, tot = vt.dong_tieu_de, diem = -1;
    for (var r = 1; r <= Math.min(bang.length, SO_DONG_DO_TIEU_DE); r++) {
      var cm = chiMuc(bang[r - 1] || []);
      var n = vt.cot_bat_buoc.filter(function (c) { return coCot(cm, c, hs); }).length;
      if (n > diem) { diem = n; tot = r; }
    }
    return diem > 0 ? tot : vt.dong_tieu_de;
  }

  /** Bảng có ô nhãn của báo cáo A ("Thời gian tải xuống", "Tổng số giao dịch") ở cột A trong 10 dòng đầu không. */
  function coNhanBaoCaoA(bang, hs) {
    var vt = hs.van_tay;
    var nhan = [vt.o_tong_giao_dich, vt.o_thoi_gian_tai].filter(Boolean).map(function (d) { return tenCot(d.nhan); });
    if (!nhan.length) return false;
    for (var r = 0; r < Math.min(bang.length, 10); r++) { if (nhan.indexOf(tenCot((bang[r] || [])[0])) >= 0) return true; }
    return false;
  }

  function loi(ma, cau) { var e = new Error(cau); e.maKeodon = ma; return e; }

  /** Bẫy 2: số nguyên CHẶT từ ô báo cáo. Ô số của Excel (file bị mở-lưu) vẫn nhận nếu là số nguyên. */
  function soNguyen(v, ten, soDong) {
    if (typeof v === 'number' && isFinite(v) && Math.floor(v) === v) return v;
    var s = Utils.nfc(v == null ? '' : v).trim().replace(/\.0+$/, '');         // "234405.00" là số nguyên, không mơ hồ
    if (/^[+-]?\d+$/.test(s)) return Number(s);
    throw loi('SO_KHONG_HOP_LE', 'Dòng ' + soDong + ', cột "' + ten + '": "' + s.slice(0, 30) + '" không phải số nguyên — báo cáo TikTok ghi ' +
      'tiền là chuỗi chữ số, không có dấu phân cách, không số lẻ. File có thể đã bị mở rồi lưu lại bằng Excel: xuất lại từ TikTok.');
  }

  /** Bẫy 1: mã đơn giữ CHUỖI. Ô đã là SỐ nghĩa là đã mất chính xác — dừng, không đoán lại. */
  function maDon(v, soDong) {
    if (typeof v === 'number') {
      throw loi('MA_DON_THANH_SO', 'Dòng ' + soDong + ': mã đơn đã bị đổi thành SỐ (' + v + ') — mã TikTok 18 chữ số mất chính xác khi thành số và ' +
        'sinh mã trùng. Xuất lại từ TikTok và thả thẳng vào thư mục, ĐỪNG mở rồi lưu bằng Excel. Tool chưa ghi gì.');
    }
    return Utils.nfc(v == null ? '' : v).trim();
  }

  /**
   * Bẫy 6: 'yyyy/MM/dd' → 'yyyy-MM-dd' (chuỗi — vỏ Google dựng nửa đêm theo múi giờ của sổ, `ngayThat_` 2.7.2).
   * Từ 2.10.1 nhận thêm 'yyyy-MM-dd' và đuôi giờ ' HH:mm[:ss]' (+ múi giờ chữ) — mẫu 12/2026 đã thêm giờ vào "Ngày tạo giao dịch".
   * Vẫn CHỈ nhận năm đứng đầu: dd/MM với MM/dd không phân biệt được thì thà dừng còn hơn đảo ngày/tháng.
   */
  function ngayYMD(v, ten, soDong) {
    var s = Utils.nfc(v == null ? '' : v).trim();
    var m = /^(\d{4})[\/-](\d{2})[\/-](\d{2})(?:[ T]\d{1,2}:\d{2}(?::\d{2})?(?:\s*(?:UTC|GMT)?[+-]?\d{0,2}(?::?\d{2})?)?)?$/.exec(s);
    if (!m || +m[2] < 1 || +m[2] > 12 || +m[3] < 1 || +m[3] > 31) {
      throw loi('NGAY_KHONG_HOP_LE', 'Dòng ' + soDong + ', cột "' + ten + '": "' + s.slice(0, 30) + '" không đúng dạng yyyy/MM/dd (có thể kèm giờ) của báo cáo ' +
        'TikTok. File có thể đã bị mở rồi lưu lại bằng Excel: xuất lại từ TikTok.');
    }
    return m[1] + '-' + m[2] + '-' + m[3];
  }

  /** Bẫy 6: 'dd/MM/yyyy HH:mm:ss' (Order Export) → 'yyyy-MM-dd'; ô trống → '' (chưa sắp xếp vận chuyển). Giờ bỏ, ngày giữ nguyên như file. */
  function ngayDMYGio(v, ten, soDong) {
    var s = Utils.nfc(v == null ? '' : v).trim();
    if (!s) return '';
    var m = /^(\d{2})\/(\d{2})\/(\d{4})(?: \d{2}:\d{2}(?::\d{2})?)?$/.exec(s);
    if (!m || +m[2] < 1 || +m[2] > 12 || +m[1] < 1 || +m[1] > 31) {
      throw loi('NGAY_KHONG_HOP_LE', 'Dòng ' + soDong + ', cột "' + ten + '": "' + s.slice(0, 30) + '" không đúng dạng dd/MM/yyyy HH:mm:ss của ' +
        'file Tất cả đơn hàng. File có thể đã bị mở rồi lưu lại bằng Excel: xuất lại từ TikTok.');
    }
    return m[3] + '-' + m[2] + '-' + m[1];
  }

  /** Ô không có giá trị: rỗng, hoặc ký hiệu trống TikTok dùng ("/" ở cột ngày, "-"). */
  function laOTrong(v) { return v == null || /^[\/\-–—]*$/.test(String(v).trim()); }

  function o(bang, dong, cot) { var h = bang[dong - 1]; return h ? h[cot] : undefined; }

  /**
   * Bốn số THÀNH PHẦN h/i/j/k của MỘT dòng (đầu file) — CHỈ cho phép tự kiểm và các cờ SOÁT TAY, KHÔNG ghi lên sổ (luật tiền 19/9).
   * `ci` = chỉ số cột, `c` = tên cột (để báo lỗi).
   */
  function tienDong(h, ci, c, r) {
    // Ô tiền TRỐNG ('' · '/' · '-') = 0: sai thì phép tự kiểm bắt. Cột thuế vắng = 0 (triệt tiêu trong phép tự kiểm).
    var n = function (k) { return laOTrong(h[ci[k]]) ? 0 : soNguyen(h[ci[k]], c[k], r); };
    var G = n('thue_gtgt'), T = n('thue_tncn');
    var K = -(G + T);
    return {
      H: n('tien_truoc_giam') + n('hoan_truoc_giam'),
      hoan: n('hoan_truoc_giam'),
      I: -(n('giam_gia_shop') + n('hoan_giam_gia_shop')),
      K: K,
      J: -n('tong_phi') - K,
      thueDuong: G > 0 || T > 0
    };
  }

  // ---------------------------------------------------------------- NHẬN DIỆN (YC-50)

  /**
   * Nhận diện một workbook bằng TÊN SHEET + TẬP CỘT BẮT BUỘC — không tin tên thư mục.
   * @param {string[]} dsSheet  tên các sheet
   * @param {function(string):Array[]} layBang  tên sheet → bảng 2 chiều ĐỦ dòng (vỏ đã dò lại vùng dữ liệu)
   * @returns {{loai, hoSo, tenSheet, thieuCot: string[], cotLa: string[], soCot: number, canhBao: string[]}}
   *   loai ∈ TIKTOK_SE_THANH_TOAN · TIKTOK_DA_QUYET_TOAN · TIKTOK_ORDER_EXPORT · SHOPEE · KHONG_RO
   */
  var THU_TU_HO_SO = ['TIKTOK_SE_THANH_TOAN', 'TIKTOK_DA_QUYET_TOAN', 'TIKTOK_ORDER_EXPORT'];

  /** Mọi tên sheet đã biết của một hồ sơ (tên đo đầu tiên + tên các mẫu sau). */
  function tenSheetBiet(vt) { return [vt.ten_sheet].concat(vt.ten_sheet_khac || []).map(tenCot); }

  /** Kết quả nhận diện của hồ sơ `hs` ở bảng `bang`, tiêu đề dòng `dongTd`. */
  function ketQuaNhanDien_(hs, tenSheet, bang, dongTd, ghiChu) {
    var vt = hs.van_tay;
    var tieuDe = (bang[dongTd - 1] || []).map(tenCot);
    var cm = chiMuc(tieuDe);
    var thieu = vt.cot_bat_buoc.filter(function (c) { return !coCot(cm, c, hs); });
    var soCot = tieuDe.filter(function (t) { return t; }).length;
    var canhBao = [], cotLa = [];
    if (ghiChu) canhBao.push(ghiChu);
    if (hs.tieu_de_da_biet) {
      var biet = {};
      hs.tieu_de_da_biet.forEach(function (t) { biet[tenCot(t)] = 1; });
      Object.keys(hs.bi_danh || {}).forEach(function (k) { hs.bi_danh[k].forEach(function (t) { biet[tenCot(t)] = 1; }); });
      cotLa = tieuDe.filter(function (t) { return t && !biet[t]; });
    }
    // Cột nhận nhờ tên gần giống: nói rõ, và không gọi nó là cột lạ nữa.
    vt.cot_bat_buoc.concat(vt.cot_phu || []).forEach(function (c) {
      var i = timCot(cm, c, hs);
      if (i === undefined || cotLa.indexOf(tieuDe[i]) < 0 || tieuDe[i].toLowerCase() === tenCot(c).toLowerCase()) return;
      cotLa.splice(cotLa.indexOf(tieuDe[i]), 1);
      canhBao.push('TikTok đổi tên cột "' + c + '" thành "' + tieuDe[i] + '" — tool TỰ NHẬN và vẫn đọc. Báo người phụ trách khi tiện.');
    });
    var thieuPhu = (vt.cot_phu || []).filter(function (c) { return !coCot(cm, c, hs); });
    if (thieuPhu.length && !thieu.length) {
      canhBao.push('Báo cáo không còn cột ' + thieuPhu.map(function (t) { return '"' + t + '"'; }).join(', ') +
        ' — các cột này không dùng để ghi sổ nên tool VẪN GHI. Báo người phụ trách khi tiện.');
    }
    if (cotLa.length) {
      canhBao.push('Báo cáo có ' + cotLa.length + ' cột lạ: ' + cotLa.slice(0, 5).map(function (t) { return '"' + t + '"'; }).join(', ') +
        (cotLa.length > 5 ? '…' : '') + ' — TikTok có thể đã thêm/đổi cột. Tool VẪN ĐỌC theo tên cột.');
    }
    return { loai: hs.ma, hoSo: hs, tenSheet: tenSheet, dongTieuDe: dongTd, thieuCot: thieu, cotLa: cotLa, soCot: soCot, canhBao: canhBao };
  }

  /**
   * Nhận diện một workbook THEO NỘI DUNG (2.10.1) — không tin tên thư mục, không bắt buộc tên sheet:
   *   1. sheet mang tên đã biết của hồ sơ → hồ sơ đó (dòng tiêu đề: dòng mong đợi, hoặc dò; không thấy thì dòng giống nhất → THIEU_COT nói đúng cột);
   *   2. sheet BẤT KỲ có đủ `cot_nhan_dien` trong 30 dòng đầu → hồ sơ đó, kèm một dòng nhắc "tên sheet mới";
   *   3. báo cáo A biến dạng (tên file onhold/unsettled, hoặc có nhãn "Thời gian tải xuống"/"Tổng số giao dịch") → A, cột thiếu sẽ chặn
   *      riêng phần TikTok (THIEU_COT) chứ không chặn cả lượt;
   *   4. có sheet `orders` → SHOPEE; còn lại KHONG_RO.
   * @param {string[]} dsSheet  tên các sheet
   * @param {function(string):Array[]} layBang  tên sheet → bảng 2 chiều ĐỦ dòng (vỏ đã dò lại vùng dữ liệu)
   * @param {string} [tenFile]  tên file — chỉ dùng cho dấu hiệu phụ ở bước 3
   * @returns {{loai, hoSo, tenSheet, dongTieuDe, thieuCot: string[], cotLa: string[], soCot: number, canhBao: string[]}}
   *   loai ∈ TIKTOK_SE_THANH_TOAN · TIKTOK_DA_QUYET_TOAN · TIKTOK_ORDER_EXPORT · SHOPEE · KHONG_RO
   */
  function nhanDien(dsSheet, layBang, tenFile) {
    var ds = dsSheet || [];
    var ten = ds.map(function (t) { return tenCot(t); });
    var i, j, hs, vt, bang, d;
    // 1. Tên sheet đã biết.
    for (i = 0; i < THU_TU_HO_SO.length; i++) {
      hs = HO_SO[THU_TU_HO_SO[i]]; vt = hs.van_tay;
      var biet = tenSheetBiet(vt);
      for (j = 0; j < ten.length; j++) {
        if (biet.indexOf(ten[j]) < 0) continue;
        bang = layBang(ds[j]) || [];
        d = timDongTieuDe(bang, hs) || dongGiongTieuDeNhat(bang, hs);
        return ketQuaNhanDien_(hs, ds[j], bang, d, null);
      }
    }
    // 2. Tên sheet lạ nhưng đủ bộ cột nhận diện.
    for (i = 0; i < THU_TU_HO_SO.length; i++) {
      hs = HO_SO[THU_TU_HO_SO[i]]; vt = hs.van_tay;
      if (!vt.cot_nhan_dien) continue;
      for (j = 0; j < ds.length; j++) {
        if (ten[j] === tenCot(TEN_SHEET_SHOPEE)) continue;
        bang = layBang(ds[j]) || [];
        d = timDongTieuDe(bang, hs);
        if (d) {
          return ketQuaNhanDien_(hs, ds[j], bang, d, 'Báo cáo ' + hs.ten_bao_cao + ' nhận ra theo TIÊU ĐỀ CỘT — sheet tên mới "' + ds[j] +
            '" (tool biết: ' + tenSheetBiet(vt).map(function (t) { return '"' + t + '"'; }).join(', ') + '). TikTok có thể đã đổi mẫu xuất; tool VẪN ĐỌC.');
        }
      }
    }
    // 3. Trông như báo cáo "Sẽ thanh toán" mà cột đã đổi — giao cho phần TikTok báo THIEU_COT, không chặn Shopee.
    if (ten.indexOf(tenCot(TEN_SHEET_SHOPEE)) < 0) {
      hs = HO_SO.TIKTOK_SE_THANH_TOAN; vt = hs.van_tay;
      var theoTen = chuaTuKhoa(tenFile, vt.tu_khoa_ten_file);
      for (j = 0; j < ds.length; j++) {
        bang = layBang(ds[j]) || [];
        if (!bang.length) continue;
        if (theoTen || coNhanBaoCaoA(bang, hs)) {
          return ketQuaNhanDien_(hs, ds[j], bang, dongGiongTieuDeNhat(bang, hs),
            'File trông như báo cáo ' + hs.ten_bao_cao + ' nhưng tiêu đề cột khác mẫu tool biết (sheet "' + ds[j] + '").');
        }
      }
    }
    if (ten.indexOf(tenCot(TEN_SHEET_SHOPEE)) >= 0) return { loai: 'SHOPEE', hoSo: null, tenSheet: TEN_SHEET_SHOPEE, thieuCot: [], cotLa: [], soCot: 0, canhBao: [] };
    return { loai: 'KHONG_RO', hoSo: null, tenSheet: '', thieuCot: [], cotLa: [], soCot: 0, canhBao: [] };
  }

  /**
   * Workbook có phải báo cáo TikTok không — vỏ soát file TikTok bị thả vào thư mục Shopee. Tên sheet đã biết là đủ (rẻ); `tenFile` thêm
   * dấu hiệu phụ theo tên file (onhold/unsettled/income) cho mẫu sheet tên mới. File Shopee thật luôn có sheet `orders` → không bao giờ dính.
   */
  function laSheetTikTok(dsSheet, tenFile) {
    var ten = (dsSheet || []).map(tenCot);
    var theoSheet = THU_TU_HO_SO.some(function (k) {
      return tenSheetBiet(HO_SO[k].van_tay).some(function (t) { return ten.indexOf(t) >= 0; });
    });
    if (theoSheet) return true;
    return !!tenFile && ten.indexOf(tenCot(TEN_SHEET_SHOPEE)) < 0 && /^(onhold|unsettled|income_)/i.test(String(tenFile));
  }

  /** Câu chặn khi thiếu cột bắt buộc — in đúng tên cột bằng tiếng Việt như trong báo cáo (YC-50). */
  function cauThieuCot(nd, tenFile) {
    return 'File "' + tenFile + '" là báo cáo ' + nd.hoSo.ten_bao_cao + ' nhưng THIẾU ' + nd.thieuCot.length + ' cột bắt buộc: ' +
      nd.thieuCot.map(function (c) { return '"' + c + '"'; }).join(', ') + '. TikTok có thể đã đổi tên cột — báo người phụ trách sửa hồ sơ sàn ' +
      '(src/adapters/AdapterTikTok.gs). Tool chưa ghi gì, file nằm nguyên chỗ cũ.';
  }

  /**
   * Chỉ số cột theo tên (kèm bí danh) ở dòng tiêu đề `dongTd`; thiếu cột bắt buộc → THIEU_COT. Gắn thêm `ci.__dongTieuDe` và
   * `ci.__dongDuLieuDau` (giữ khoảng cách tiêu đề → dữ liệu của hồ sơ: A 1 dòng, C 2 dòng vì dòng 2 là mô tả cột).
   */
  function chiSoCot_(bang, hs, tenFile) {
    var vt = hs.van_tay;
    var dongTd = timDongTieuDe(bang, hs) || vt.dong_tieu_de;
    var cm = chiMuc(bang[dongTd - 1] || []);
    var thieu = vt.cot_bat_buoc.filter(function (t) { return !coCot(cm, t, hs); });
    if (thieu.length) throw loi('THIEU_COT', cauThieuCot({ hoSo: hs, thieuCot: thieu }, tenFile));
    var ci = {};
    Object.keys(hs.cot).forEach(function (k) { ci[k] = timCot(cm, hs.cot[k], hs); });
    ci.__dongTieuDe = dongTd;
    ci.__dongDuLieuDau = dongTd + (vt.dong_du_lieu_dau - vt.dong_tieu_de);
    return ci;
  }

  // ---------------------------------------------------------------- A: SẼ THANH TOÁN → ĐƠN CHUẨN (YC-49)

  /**
   * @param {Array[]} bang   sheet "Đơn hàng chưa quyết toán và kho", ĐỦ dòng (dòng 0 = dòng 1 của file)
   * @param {Object} nguon   { tenFile }
   * @param {Object} [hoSo]  mặc định HO_SO.TIKTOK_SE_THANH_TOAN (test truyền bản sửa để dựng đối chứng âm)
   * @returns ĐƠN CHUẨN: { hoSo, tenFile, soDongDoc, soDonDoc, tongGiaoDichKhai, thoiGianTai,
   *   don: [{maDon, ngay:'yyyy-MM-dd' (ngày tạo), tien:{H}, thanhPhan:{H,I,J,K}, quyetToan, lyDo, canhBao,
   *          dong:[{tenListing, tenPhanLoai, soLuong, idSku, H, I, J, K, Q}]}],
   *   boQua: [{maDon, ma, chiTiet, dong}], loiTuKiem: [{maDon, chiTiet}], dongTho: [{maDon, soDong, ngay, H, I, J, K, Q}], canhBao, thongBao }
   *   `tien` = ĐÚNG những ô tiền được GHI lên sổ: chỉ H = Σ Q các dòng của đơn (luật 19/9); không có khóa I/J/K → ô trống.
   *   `thanhPhan` và H/I/J/K của `dong`/`dongTho` = bốn số THÀNH PHẦN (đầu file) — chỉ để tự kiểm / gắn cờ, KHÔNG ghi. Q = quyết toán của dòng.
   *   `don` chỉ gồm đơn GHI ĐƯỢC, xếp theo ngày tạo tăng dần (trong một ngày: đơn cũ trước — file TikTok liệt kê mới nhất trước).
   *   `loiTuKiem` KHÁC RỖNG thì vỏ PHẢI dừng (`kiemTuKiem`) — không ghi đơn nào.
   */
  function docSeThanhToan(bang, nguon, hoSo) {
    var hs = hoSo || HO_SO.TIKTOK_SE_THANH_TOAN, vt = hs.van_tay, c = hs.cot;
    var tenFile = (nguon && nguon.tenFile) || '(không rõ tên file)';
    var ci = chiSoCot_(bang, hs, tenFile);
    var kq = { hoSo: hs, tenFile: tenFile, soDongDoc: 0, soDonDoc: 0, tongGiaoDichKhai: null, thoiGianTai: null,
      don: [], boQua: [], loiTuKiem: [], dongTho: [], canhBao: [], thongBao: [] };
    // Ngày tạo đơn CHỈ là mốc ghi khi hồ sơ để NGAY_TAO_DON / RTS dự phòng. Mặc định (NGAY_CHAY) nó chỉ để xếp thứ tự → TikTok đổi dạng
    // ngày thì nhắc một dòng, KHÔNG dừng cả phần TikTok vì một cột tool không ghi.
    var ngayLaMocGhi = hs.ngay_ghi && hs.ngay_ghi !== 'NGAY_CHAY';
    function ngayDocDuoc(v, r) {
      if (ci.ngay == null && !ngayLaMocGhi) return '';          // không còn cột ngày: `nhanDien` đã nhắc
      try { return ngayYMD(v, c.ngay, r); } catch (e) {
        if (ngayLaMocGhi) throw e;
        if (!ngayHong) ngayHong = { r: r, v: String(v == null ? '' : v).slice(0, 30) };
        return '';
      }
    }

    // Ô khai của chính báo cáo ("Thời gian tải xuống", "Tổng số giao dịch") — tìm theo NHÃN ở cột A, ở dòng mong đợi trước rồi mọi dòng
    // TRÊN dòng tiêu đề (mẫu sau có thể chèn/bớt dòng đầu).
    [['o_tong_giao_dich', 'tongGiaoDichKhai'], ['o_thoi_gian_tai', 'thoiGianTai']].forEach(function (x) {
      var d = vt[x[0]];
      if (!d) return;
      var dongs = [d.dong];
      for (var rr = 1; rr < ci.__dongTieuDe; rr++) { if (rr !== d.dong) dongs.push(rr); }
      for (var q = 0; q < dongs.length; q++) {
        if (tenCot(o(bang, dongs[q], 0)) === tenCot(d.nhan)) { kq[x[1]] = o(bang, dongs[q], 1); return; }
      }
    });

    /** Khoản ship TikTok tạm cộng cho shop (> 0) ở dòng này; cột vắng / ô trống / không phải số → 0 (coi như không giải thích được). */
    function khoanShipTam(h) {
      var v = ci.van_chuyen_tam == null ? NaN : Number(h[ci.van_chuyen_tam]);
      return v > 0 ? v : 0;
    }

    var phiDuongDoShip = [];                            // đơn "Tổng phí" dương vì khoản ship tạm cộng — chỉ để in nhật ký
    var ngayHong = null;                                // ô Ngày tạo đơn đọc không được (chỉ nhắc khi cột Ngày không dùng để ghi)
    var theoDon = {}, thuTu = [];
    // TikTok đổi luôn CHỮ "Đơn hàng" ở cột Loại giao dịch → không dòng nào khớp → bỏ hết mà không ai biết. Khi đó: dòng có tên hàng + số lượng
    // > 0 là đơn hàng, và nhắc. Còn ít nhất một dòng "Đơn hàng" thì giữ luật cũ (loại khác là điều chỉnh/quảng cáo).
    var LOAI_DON = tenCot(hs.loai_giao_dich_don);
    var coLoaiDon = false, loaiMoi = {};
    for (var q0 = ci.__dongDuLieuDau; q0 <= bang.length && !coLoaiDon; q0++) coLoaiDon = tenCot((bang[q0 - 1] || [])[ci.loai_giao_dich]) === LOAI_DON;
    for (var r = ci.__dongDuLieuDau; r <= bang.length; r++) {
      var h = bang[r - 1];
      if (Utils.laDongRong(h)) continue;
      kq.soDongDoc++;
      var ma = maDon(h[ci.ma_don], r);
      var loai = tenCot(h[ci.loai_giao_dich]);
      if (!coLoaiDon && tenCot(h[ci.ten_tren_san]) && Number(h[ci.so_luong]) > 0) { loaiMoi[loai] = (loaiMoi[loai] || 0) + 1; loai = LOAI_DON; }
      if (ma && loai !== LOAI_DON) {
        // Giao dịch điều chỉnh/quảng cáo: không có tên hàng, số lượng (có khi cả tiền) → chỉ giữ để báo "bỏ qua", KHÔNG đọc chặt các ô.
        if (!theoDon[ma]) { theoDon[ma] = []; thuTu.push(ma); }
        theoDon[ma].push({ soDong: r, loai: loai, lyDo: '', H: 0, I: 0, J: 0, K: 0, hoan: 0, Q: 0, shipTam: 0 });
        continue;
      }
      if (!ma) { kq.canhBao.push('Dòng ' + r + ': không có mã đơn → bỏ qua dòng này'); continue; }
      if (!/^\d{15,20}$/.test(ma)) throw loi('MA_DON_LA', 'Dòng ' + r + ': mã đơn "' + ma.slice(0, 30) + '" không phải chuỗi chữ số của TikTok. Tool chưa ghi gì.');
      var t = tienDong(h, ci, c, r);
      var dong = {
        soDong: r,
        tenListing: tenCot(h[ci.ten_tren_san]),
        tenPhanLoai: tenCot(h[ci.phan_loai]),           // khoảng trắng thừa cuối chuỗi ("…in 2 mặt áo ") cắt ở đây
        idSku: Utils.nfc(h[ci.ma_sku_ghi_chu] == null ? '' : h[ci.ma_sku_ghi_chu]).trim(),
        soLuong: soNguyen(h[ci.so_luong], c.so_luong, r),
        H: t.H, I: t.I, J: t.J, K: t.K, hoan: t.hoan, thueDuong: t.thueDuong,
        Q: laOTrong(h[ci.quyet_toan]) ? 0 : soNguyen(h[ci.quyet_toan], c.quyet_toan, r),   // trống = chưa tính phí → 0, tô vàng ở dưới
        shipTam: khoanShipTam(h),
        ngay: ngayDocDuoc(h[ci.ngay], r),
        loai: loai,
        lyDo: ci.ly_do_chua_quyet_toan != null ? tenCot(h[ci.ly_do_chua_quyet_toan]) : ''
      };
      kq.dongTho.push({ maDon: ma, soDong: r, ngay: dong.ngay, H: dong.H, I: dong.I, J: dong.J, K: dong.K, Q: dong.Q });
      if (!theoDon[ma]) { theoDon[ma] = []; thuTu.push(ma); }
      theoDon[ma].push(dong);
    }
    kq.soDonDoc = thuTu.length;

    // Bẫy 7: đối chiếu với số khai của chính báo cáo. Lệch = đọc hụt (vùng <dimension> sai) hoặc file bị cắt → DỪNG.
    if (kq.tongGiaoDichKhai !== null && kq.tongGiaoDichKhai !== '' && kq.tongGiaoDichKhai !== undefined) {
      var khai = Number(String(kq.tongGiaoDichKhai).trim());
      if (isFinite(khai) && khai !== kq.soDongDoc) {
        throw loi('DOC_HUT', 'SỐ DÒNG ĐỌC ĐƯỢC KHÔNG KHỚP Ô "TỔNG SỐ GIAO DỊCH" — File "' + tenFile + '": báo cáo khai "' + vt.o_tong_giao_dich.nhan + '" = ' + khai + ' nhưng tool đọc được ' + kq.soDongDoc +
          ' dòng. Tool KHÔNG ghi gì khi chưa đọc đủ — gửi file cho người phụ trách.');
      }
    }

    if (ngayHong) {
      kq.canhBao.push('Cột "' + c.ngay + '" có ô không đọc được ngày (dòng ' + ngayHong.r + ': "' + ngayHong.v + '") — TikTok có thể đã đổi dạng ngày. ' +
        'Cột này KHÔNG dùng để ghi (cột Ngày trên sổ = ngày chạy tool) nên tool VẪN GHI; báo người phụ trách khi tiện.');
    }

    if (Object.keys(loaiMoi).length) {
      kq.canhBao.push('Cột "' + c.loai_giao_dich + '" không còn chữ "' + LOAI_DON + '" (nay là ' + Object.keys(loaiMoi).map(function (t) { return '"' + t + '"'; }).join(', ') +
        ') — tool coi dòng có tên hàng và số lượng là đơn hàng, VẪN GHI. Báo người phụ trách khi tiện.');
    }
    var LY_DO_TREO = (hs.ly_do_treo || []).map(tenCot);
    var laTreo = function (ly) { return !!ly && (LY_DO_TREO.indexOf(ly) >= 0 || chuaTuKhoa(ly, hs.ly_do_treo_tu_khoa)); };
    // Lý do chưa gặp bao giờ (không thuộc danh sách bình thường, không khớp mẫu trả hàng) → NHẮC để người phụ trách biết TikTok đổi chữ.
    if (hs.ly_do_binh_thuong) {
      var biet = hs.ly_do_binh_thuong.map(tenCot), la = {};
      thuTu.forEach(function (ma) { theoDon[ma].forEach(function (d) { if (d.lyDo && biet.indexOf(d.lyDo) < 0 && !laTreo(d.lyDo)) la[d.lyDo] = (la[d.lyDo] || 0) + 1; }); });
      Object.keys(la).forEach(function (t) {
        kq.thongBao.push('Lý do chưa quyết toán MỚI chưa gặp: "' + t + '" (' + la[t] + ' dòng) — tool coi là bình thường, KHÔNG tô vàng. ' +
          'Nếu đây là đơn trả hàng/hoàn tiền thì báo người phụ trách thêm vào hồ sơ (src/adapters/AdapterTikTok.gs).');
      });
    }
    // Đơn bình thường lệch tự kiểm: gom lại, đếm xong mới quyết (vài đơn → ghi + tô vàng; hàng loạt → dừng).
    var lech = [], soDonBan = 0;
    thuTu.forEach(function (ma, viTri) {
      var ds = theoDon[ma];
      var t = { H: 0, I: 0, J: 0, K: 0 }, Q = 0;
      ds.forEach(function (d) { t.H += d.H; t.I += d.I; t.J += d.J; t.K += d.K; Q += d.Q; });
      var boQua = function (maLyDo, chiTiet) { kq.boQua.push({ maDon: ma, ma: maLyDo, chiTiet: chiTiet, dong: ds }); };
      // Giao dịch KHÔNG phải đơn hàng (quảng cáo, điều chỉnh…) không có tên hàng / số lượng → không dựng được dòng kho. Chỉ nhóm này bị bỏ.
      var khac = ds.filter(function (d) { return d.loai !== LOAI_DON; })[0];
      if (khac) return boQua('KHONG_PHAI_DON_HANG', 'Loại giao dịch "' + khac.loai + '"');

      soDonBan++;
      // CHỦ DỰ ÁN CHỐT 16/9 sáng (đè D-83 "bỏ đơn"): CÓ ĐƠN LÀ GHI — hủy, hoàn, chưa chốt tiền đều ghi đủ dòng và đủ số như báo cáo,
      // rồi TÔ VÀNG + ghi lý do vào cột Note để người dùng soát tay. Tool không bao giờ sửa dòng đã ghi nên phần chỉnh tay không bị đè.
      // Việc của tool là đẩy lên ĐỦ ĐƠN, ĐỦ THÔNG TIN; không ai yêu cầu tự động 100%.
      var cb = [];
      var treo = ds.filter(function (d) { return laTreo(d.lyDo); })[0];
      if (treo) cb.push('"' + treo.lyDo + '" — khách đang đòi trả hàng/hoàn tiền');
      if (ds.every(function (d) { return d.H - d.hoan === 0; })) cb.push('Tổng phụ trước giảm giá = 0 — dấu hiệu ĐƠN HỦY');
      else if (ds.every(function (d) { return d.H === 0; })) cb.push('đã hoàn tiền TOÀN BỘ — doanh thu ròng 0');
      else if (ds.some(function (d) { return d.H === 0 || d.hoan !== 0; })) cb.push('có khoản HOÀN MỘT PHẦN — số lượng bán thật phải kiểm tay');
      if (Q === 0 || ds.some(function (d) { return d.Q === 0; })) cb.push('TikTok CHƯA TÍNH PHÍ (quyết toán ước tính = 0)');
      // KHÔNG gắn cờ theo ô "Lý do chưa quyết toán" nói chung: 129/129 đơn của file thật đều có ô đó ("Đã giao đơn hàng và đang chờ
      // quyết toán", "Đang chờ giao kiện hàng"…) — gắn hết thì cả sổ vàng khè, mà hàng rào tiền (TU_KIEM_LECH) cũng tắt theo vì
      // không còn đơn nào "bình thường". Chỉ đúng một lý do là dấu hiệu thật: "Đang chờ hoàn tất trả hàng/hoàn tiền" (xử ở trên).

      // Phí ròng âm (t.J < 0, "Tổng phí" dương) KHÔNG nằm ở đây từ 2.10.2: xem khối "HAI THAY ĐỔI CUỐI 12/2026" đầu file.
      var duongLa = ds.some(function (d) { return d.thueDuong; }) || t.I < 0 || t.K < 0;
      var lechTuKiem = t.H - t.I - t.J - t.K !== Q;
      if (duongLa || lechTuKiem) {
        // Câu nói theo TÊN CỘT BÁO CÁO, không theo H/I/J/K của sổ: từ 19/9 ô H trên sổ đã là số quyết toán, I/J/K trống.
        var cauTien = duongLa
          ? 'sau khi đổi dấu: giảm giá người bán ' + t.I + ' · phí ' + t.J + ' · thuế ' + t.K + ' — có khoản dương bất thường'
          : 'các cột tiền thành phần cộng ra ' + (t.H - t.I - t.J - t.K) + ' ≠ "Số tiền quyết toán ước tính" ' + Q;
        // Đơn BÌNH THƯỜNG mà tiền không khớp → tính vào `lech`: vài đơn thì ghi + tô vàng, hàng loạt thì DỪNG (luật 31/12, dưới vòng lặp).
        // Đơn đã có dấu bất thường (hủy/hoàn/chưa chốt phí) thì tiền lệch là chuyện của chính nó → vẫn ghi, tô vàng, ghi rõ ở Note.
        if (!cb.length) lech.push({ maDon: ma, chiTiet: cauTien });
        cb.push('tiền trong báo cáo không khớp phép tự kiểm (' + cauTien + ')');
      } else if (t.J < 0) {
        // Tiền khớp từng đồng mà phí ròng lại là khoản CỘNG cho shop: do ship tạm cộng thì bình thường, không thì để người soát tay.
        var shipTam = ds.reduce(function (s, d) { return s + d.shipTam; }, 0);
        if (t.J + shipTam >= 0) phiDuongDoShip.push(ma + ' (ship +' + shipTam + ')');
        else cb.push('TikTok ghi phí là khoản CỘNG ' + (-t.J) + ' đ, không phải do phí ship khách trả — kiểm lại số tiền đơn này');
      }

      // LUẬT TIỀN 19/9 (chủ dự án): ghi đúng con số TikTok trả về — H = Σ "Số tiền quyết toán ước tính", I/J/K KHÔNG có khóa → ô trống.
      // Đơn mang cờ SOÁT TAY cũng ghi đúng con số đó — có thể là 0 (hoàn toàn bộ, chưa tính phí) hoặc một khoản TikTok vẫn trả cho đơn hủy
      // (bồi hoàn phí); người dùng soát dòng vàng. `thanhPhan` chỉ để soi, không ghi.
      kq.don.push({
        maDon: ma, ngay: ds[0].ngay, viTriFile: viTri, tien: { H: Q }, thanhPhan: t, quyetToan: Q, lyDo: ds[0].lyDo, canhBao: cb,
        dong: ds.map(function (d) { return { tenListing: d.tenListing, tenPhanLoai: d.tenPhanLoai, soLuong: d.soLuong, idSku: d.idSku, H: d.H, I: d.I, J: d.J, K: d.K, Q: d.Q }; })
      });
    });
    if (lech.length > nguongLech(soDonBan)) {
      kq.loiTuKiem = lech;
      var boDi = {};
      lech.forEach(function (x) { boDi[x.maDon] = 1; });
      kq.don = kq.don.filter(function (d) { return !boDi[d.maDon]; });
    }
    if (phiDuongDoShip.length) {
      kq.thongBao.push(phiDuongDoShip.length + ' đơn có "Tổng phí" DƯƠNG vì TikTok tạm cộng phí ship khách trả, chưa trừ phí ship thật: ' +
        phiDuongDoShip.slice(0, 5).join(', ') + (phiDuongDoShip.length > 5 ? ' …' : '') + ' — tiền khớp, tool ghi bình thường.');
    }
    // Ngày tạo tăng dần; cùng ngày thì đơn đứng SAU trong file (cũ hơn) lên trước.
    kq.don.sort(function (a, b) { return a.ngay < b.ngay ? -1 : a.ngay > b.ngay ? 1 : b.viTriFile - a.viTriFile; });
    return kq;
  }

  /** Số đơn lệch tự kiểm còn được coi là lẻ tẻ: 10% số đơn, tối thiểu 1; báo cáo một đơn thì 0 (không có gì để so là lẻ hay hàng loạt). */
  function nguongLech(soDon) { return soDon <= 1 ? 0 : Math.max(1, Math.floor(soDon * 0.1)); }

  /** Lệch tự kiểm HÀNG LOẠT (quá `nguongLech`) = TikTok đổi cách tính tiền → DỪNG cả phần TikTok, không ghi đơn nào của báo cáo đó. */
  function kiemTuKiem(dcn) {
    var ds = (dcn && dcn.loiTuKiem) || [];
    if (!ds.length) return;
    throw loi('TU_KIEM_LECH', 'TU_KIEM_LECH — Báo cáo "' + dcn.tenFile + '": ' + ds.length + ' đơn có các cột tiền thành phần (tổng phụ, giảm giá, phí, thuế) ' +
      'KHÔNG cộng ra đúng "Số tiền quyết toán ước tính": ' +
      ds.slice(0, 5).map(function (x) { return x.maDon + ' (' + x.chiTiet + ')'; }).join('; ') + (ds.length > 5 ? ' …' : '') +
      '. TikTok có thể đã đổi cách ghi tiền. Tool DỪNG, KHÔNG ghi đơn nào — gửi file cho người phụ trách.');
  }

  /**
   * ĐƠN CHUẨN → dòng theo "hợp đồng với lớp 2" (lược đồ ở đầu `AdapterFileXuat.gs`) để lõi Shopee tra Mapping, nổ cấu phần, khử trùng.
   * Tiền đưa cho lõi khớp luật 19/9: tiền khách trả = quyết toán CỦA DÒNG (cộng lại = H của đơn), giảm giá shop và phí sàn = 0 trên mọi dòng
   * (giống nhau → lõi không kêu "khác nhau giữa các dòng"). Tiền lõi tự tính vẫn KHÔNG được dùng — vỏ (`chay-tiktok.js`) đè bằng `don.tien`
   * trước khi ghi (lõi tự tính thuế, làm tròn lên; sổ TikTok để trống ô Thuế).
   */
  function sangDongLop1(dcn) {
    var dong = [];
    (dcn.don || []).forEach(function (d) {
      d.dong.forEach(function (x, i) {
        dong.push({
          san: 'TIKTOK', maGianHang: MA_GIAN, maDonSan: d.maDon, ngayDat: null, trangThai: 'KHAC', trangThaiRaw: '',
          skuSan: x.idSku, tenListing: x.tenListing, tenPhanLoai: x.tenPhanLoai, soLuongListing: x.soLuong,
          donGia: null, tienKhachTra: x.Q, giamGiaShop: 0, giamGiaSan: 0, phiSan: 0,
          sttDongTrongDon: i + 1, soDongTrongDon: d.dong.length, tenFileNguon: dcn.tenFile
        });
      });
    });
    return dong;
  }

  // ---------------------------------------------------------------- C: TẤT CẢ ĐƠN HÀNG → RTS Time (YC-56, D-87)

  /**
   * @param {Array[]} bang       sheet OrderSKUList, ĐỦ dòng
   * @param {Object} nguon       { tenFile }
   * @param {number} [soDongKhai] số dòng vùng `<dimension>` / `!ref` của file — bẫy 7: đọc được ÍT hơn vùng khai là DỪNG
   * @returns {{soDongDoc, soDon, theoMa: {maDon: {rts:'yyyy-MM-dd'|'', trangThai}}, canhBao: []}}
   */
  function docOrderExport(bang, nguon, soDongKhai) {
    var hs = HO_SO.TIKTOK_ORDER_EXPORT, vt = hs.van_tay, c = hs.cot;
    var tenFile = (nguon && nguon.tenFile) || '(không rõ tên file)';
    var ci = chiSoCot_(bang, hs, tenFile);
    if (soDongKhai != null && bang.length < Number(soDongKhai)) {
      throw loi('DOC_HUT', 'File "' + tenFile + '": vùng dữ liệu khai ' + soDongKhai + ' dòng nhưng tool đọc được ' + bang.length + ' dòng. Tool KHÔNG ghi gì.');
    }
    var kq = { soDongDoc: 0, soDon: 0, theoMa: {}, canhBao: [] };
    for (var r = ci.__dongDuLieuDau; r <= bang.length; r++) {
      var h = bang[r - 1];
      if (Utils.laDongRong(h)) continue;
      var ma = maDon(h[ci.ma_don], r);
      if (!ma) continue;
      kq.soDongDoc++;
      var rts = ngayDMYGio(h[ci.rts], c.rts, r);
      var x = kq.theoMa[ma];
      if (!x) { kq.theoMa[ma] = { rts: rts, trangThai: ci.trang_thai != null ? tenCot(h[ci.trang_thai]) : '' }; kq.soDon++; continue; }
      if (rts && x.rts && rts !== x.rts) kq.canhBao.push('Đơn ' + ma + ': RTS Time khác nhau giữa các dòng (' + x.rts + ' / ' + rts + ') → lấy ngày đầu');
      if (!x.rts && rts) x.rts = rts;
    }
    if (kq.soDongDoc === 0) throw loi('DOC_HUT', 'File "' + tenFile + '": không đọc được dòng đơn nào từ dòng ' + vt.dong_du_lieu_dau + '. Tool KHÔNG ghi gì.');
    return kq;
  }

  // ---------------------------------------------------------------- B: ĐÃ QUYẾT TOÁN (YC-54 — chỉ đọc, Đợt 5 mới cập nhật)

  /**
   * Đọc báo cáo "Đã quyết toán" ra tổng theo ĐƠN, lọc `Loại giao dịch` = Đơn hàng. KHÔNG tạo dòng, KHÔNG cập nhật ô nào.
   * `tien` ở đây là bốn số THÀNH PHẦN (để đối chiếu `khopTuKiem`), KHÔNG phải số ghi sổ — theo luật 19/9 ô H là `quyetToan`, I/J/K trống.
   * @param {Array[]} [bangBaoCao]  sheet "Báo cáo" — đối chiếu tổng (bẫy 7): cộng MỌI dòng chi tiết phải bằng ô tổng. Lệch → DỪNG.
   */
  function docDaQuyetToan(bang, nguon, hoSo, bangBaoCao) {
    var hs = hoSo || HO_SO.TIKTOK_DA_QUYET_TOAN, vt = hs.van_tay, c = hs.cot;
    var tenFile = (nguon && nguon.tenFile) || '(không rõ tên file)';
    var ci = chiSoCot_(bang, hs, tenFile);
    var kq = { soDongDoc: 0, soDongDonHang: 0, soDongKhac: 0, loaiKhac: {}, don: [], doiChieu: [], canhBao: [] };
    var tong = {};
    var theo = {}, thuTu = [];
    for (var r = ci.__dongDuLieuDau; r <= bang.length; r++) {
      var h = bang[r - 1];
      if (Utils.laDongRong(h)) continue;
      kq.soDongDoc++;
      (vt.doi_chieu_bao_cao ? vt.doi_chieu_bao_cao.o : []).forEach(function (x) { tong[x[1]] = (tong[x[1]] || 0) + soNguyen(h[ci[x[1]]], c[x[1]], r); });
      var loai = tenCot(h[ci.loai_giao_dich]);
      if (loai !== tenCot(hs.loai_giao_dich_don)) { kq.soDongKhac++; kq.loaiKhac[loai] = (kq.loaiKhac[loai] || 0) + 1; continue; }
      kq.soDongDonHang++;
      var ma = maDon(h[ci.ma_don], r);
      var t = tienDong(h, ci, c, r);
      t.Q = soNguyen(h[ci.quyet_toan], c.quyet_toan, r);
      if (!theo[ma]) { theo[ma] = []; thuTu.push(ma); }
      theo[ma].push(t);
    }
    if (bangBaoCao && vt.doi_chieu_bao_cao) {
      vt.doi_chieu_bao_cao.o.forEach(function (x) {
        var nhan = tenCot(x[0]), gt = null;
        for (var i = 0; i < bangBaoCao.length && gt === null; i++) {
          var hang = bangBaoCao[i] || [];
          var j = hang.map(tenCot).indexOf(nhan);
          if (j < 0) continue;
          for (var k = hang.length - 1; k > j; k--) { if (tenCot(hang[k]) !== '') { gt = soNguyen(hang[k], vt.doi_chieu_bao_cao.sheet + ' · ' + x[0], i + 1); break; } }
        }
        if (gt === null) throw loi('DOC_HUT', 'File "' + tenFile + '": sheet "' + vt.doi_chieu_bao_cao.sheet + '" không có ô "' + x[0] + '" để đối chiếu. Tool KHÔNG dùng file này.');
        kq.doiChieu.push({ nhan: x[0], khai: gt, cong: tong[x[1]] || 0 });
        if (gt !== (tong[x[1]] || 0)) {
          throw loi('DOC_HUT', 'File "' + tenFile + '": sheet "' + vt.doi_chieu_bao_cao.sheet + '" khai "' + x[0] + '" = ' + gt + ' nhưng cộng ' + kq.soDongDoc +
            ' dòng chi tiết ra ' + (tong[x[1]] || 0) + '. Tool KHÔNG dùng file này khi chưa đọc đủ.');
        }
      });
    }
    thuTu.forEach(function (ma) {
      var t = { H: 0, I: 0, J: 0, K: 0 }, Q = 0;
      theo[ma].forEach(function (x) { t.H += x.H; t.I += x.I; t.J += x.J; t.K += x.K; Q += x.Q; });
      kq.don.push({ maDon: ma, soDongQuyetToan: theo[ma].length, tien: t, quyetToan: Q, khopTuKiem: t.H - t.I - t.J - t.K === Q });
    });
    return kq;
  }

  return {
    MA_GIAN: MA_GIAN,
    TEN_SHEET_DICH: TEN_SHEET_DICH,
    LY_DO_TRA_HANG: LY_DO_TRA_HANG,
    HO_SO: HO_SO,
    TEN_SHEET_SHOPEE: TEN_SHEET_SHOPEE,
    nhanDien: nhanDien,
    laSheetTikTok: laSheetTikTok,
    cauThieuCot: cauThieuCot,
    docSeThanhToan: docSeThanhToan,
    kiemTuKiem: kiemTuKiem,
    sangDongLop1: sangDongLop1,
    docOrderExport: docOrderExport,
    docDaQuyetToan: docDaQuyetToan
  };
})();
