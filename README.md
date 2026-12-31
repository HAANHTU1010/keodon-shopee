# keodon — kéo đơn Shopee về sổ Google Sheet

Sổ tay người bảo trì. Đọc hết một lượt trước khi sửa dòng mã đầu tiên; phần 6 là nơi tra khi có gì đó
hỏng một cách khó hiểu.

Đề bài và quyết định nghiệp vụ không nằm ở đây mà ở `01_TAI_LIEU/` của dự án:
`00_CONTEXT_TU_DONG_KEO_DON.docx` (bối cảnh), `01_DA_XONG_VA_CHOT.md` (quyết định `D-xx`),
`02_GIAO_VIEC_DEV.md` (việc đang giao). File này chỉ nói về **mã**.

---

## 1. Tool làm gì

Mỗi ngày chủ shop xuất đơn hàng từ Shopee ra file `.xlsx`, thả vào thư mục của gian hàng tương ứng rồi
bấm một nút. Tool đọc file, ghép tên hàng trên sàn sang mã kho nội bộ, tính tiền và thuế, rồi **nối các
dòng đó vào đúng file Google Sheet của tháng** — cùng cái sổ mà chủ shop vẫn gõ tay từ trước.

Năm gian Shopee: Shopee mall, Offood, Importmart, Babyiu và — từ 2.10.0 — `TikTắk_Shopee` (gian TÙY CHỌN, mục 6.7). Mỗi tháng một
file Google Sheet riêng.
Từ 2.8.0 (Đợt 4) thêm gian **TikTok Shop**: đầu vào là báo cáo Tài chính "Sẽ thanh toán" của TikTok, ghi vào sheet `TikTok Shop`
— xem mục 6.5.

Ba ràng buộc định hình toàn bộ thiết kế, và không thương lượng:

1. **Sổ là của chủ shop, không phải của tool.** Tool chỉ được NỐI dòng mới bên dưới. Không sửa, không xóa,
   không sắp xếp lại, không đụng công thức của người ta. Danh sách đầy đủ ở phần 5 (bất biến INV).
2. **Không đoán.** Không ghép được tên hàng thì tô vàng và ghi chú, để người xem; tuyệt đối không tự chọn
   mã gần đúng. Không biết ghi vào file tháng nào thì dừng, không ghi bừa vào tháng trước.
3. **Không giữ dữ liệu người mua.** File xuất Shopee có tên, số điện thoại, địa chỉ. Chín cột đó không
   được đọc, không được gửi đi, không được in ra. Có một máy soát chặn ngay trước lúc gửi.

---

## 2. Kiến trúc: một lõi, hai vỏ

Nghiệp vụ viết **một lần** bằng JavaScript thuần trong `src/*.gs`, rồi chạy ở hai nơi khác hẳn nhau:

```
                        src/*.gs   ← LÕI, JavaScript thuần, không gọi API nào
                       /         \
        VỎ EXCEL (Node)           VỎ GOOGLE (Apps Script)
        node/*.js                 src/ShellAppsScript.gs
        đọc .xlsx bằng ExcelJS    đọc/ghi bằng SpreadsheetApp
        ghi ra .xlsx              ghi thẳng lên Google Sheet
```

Lõi không `require` gì và không gọi `SpreadsheetApp`. Nhờ vậy vỏ Node nạp được chính file `.gs` mà Google
đang chạy — `node/nap-loi.js` đọc file rồi dựng bằng `new Function`. **Test hỏng nghĩa là mã thật hỏng,
không phải bản mô phỏng viết lại bị lệch.** Đây là tính chất đắt nhất của cả kiến trúc này; đừng đánh đổi
nó để lấy chút tiện tay.

### Ba lớp

| Lớp | Việc | Ở đâu |
|---|---|---|
| **1** | Đọc file xuất của sàn → bảng dòng hàng chuẩn hóa | `src/adapters/AdapterFileXuat.gs` — **chỉ lớp này biết Shopee tồn tại**; `src/adapters/AdapterTikTok.gs` — hồ sơ + bộ đọc báo cáo TikTok ra ĐƠN CHUẨN (chỉ chạy trên máy, không dán lên Google) |
| **2** | Ghép tên hàng → mã kho, hệ số, cấu phần, chọn lô, tính tiền và thuế | `MapListing.gs`, `DanhMuc.gs`, `Normalize.gs` |
| **3** | Dựng kế hoạch ghi và ghi xuống sổ | `KeyIn.gs` (Excel) · `ShellAppsScript.gs` (Google) |

Lớp 2 và 3 **không được biết tên sàn**. Bài `FR-21` trong `npm test` rà 5 file lớp 2/3 tìm tên sàn và 17
tên cột của file xuất; có một chữ là hỏng. Thêm sàn mới thì viết adapter mới, không sửa lớp 2.

### Đường chạy thật hằng ngày

```
file .xlsx  →  lớp 1 trên MÁY  →  POST một gói JSON  →  Web App  →  lớp 2 + lớp 3 TRÊN GOOGLE  →  sổ
```

Từ bản 2.4.0, lớp 2 và lớp 3 chạy **trên Google**, không chạy trên máy user. Lý do: mỗi lần sửa cách tính
thuế mà nghiệp vụ chạy trên máy thì phải đi cập nhật từng máy, và trong lúc đó hai máy cho ra hai kết
quả khác nhau trên cùng một sổ. Nay máy chỉ gửi bảng dòng đã qua lớp 1; hành động là `xuLy`.

Đường cũ `doc` + `ghi` (lớp 2 chạy trên máy) **vẫn giữ** làm đường lùi, bật bằng
`google_sheet.duong = "ghi"`. `node/test-xu-ly-tren-google.js` chạy cả hai đường trên dữ liệu thật và so
**từng ô**: giá trị, công thức, định dạng, màu nền, ô gộp. Lệch một ô là hỏng.

---

## 3. Cây thư mục

```
02_CODE/keodon-apps-script/
  src/                      LÕI + vỏ Google. 11 file này là thứ phải dán lên Apps Script.
    Utils.gs                chuẩn hóa chuỗi, NFC, mã đơn
    Schema.gs               tên cột và hình dạng bảng
    CaiDat.gs               cấu hình mặc định (bản đã Deploy là bản có hiệu lực)
    Config.gs               hợp nhất cấu hình + hàng rào tầng 1 cho cột cấm ghi
    Normalize.gs            chuẩn hóa tên hàng trước khi ghép
    MapListing.gs           bảng ghép tên sàn → mã kho; luật "chỉ dùng dòng CÓ"
    DanhMuc.gs              danh mục hàng, tồn kho, chọn lô
    KeyIn.gs                lớp 3 cho vỏ Excel
    Main.gs                 điều phối vỏ Excel
    TaoThangMoi.gs          lõi chuyển sổ sang tháng mới — Web App hành động `taoThangMoi` gọi vào đây
    ShellAppsScript.gs      VỎ GOOGLE: doPost, 5 hành động (ping/doc/ghi/xuLy/taoThangMoi), mọi hàng rào khi ghi
    adapters/               lớp 1 — nơi duy nhất biết tên sàn (AdapterFileXuat = Shopee · AdapterTikTok = TikTok Shop)
    tests/                  bộ test chạy được cả trong Apps Script

  node/                     VỎ EXCEL + công cụ dev. KHÔNG lên máy user dưới dạng mã nguồn.
    nap-loi.js              nạp src/*.gs vào Node bằng new Function
    gsheet-web-app.js       phía máy của Web App: gói POST, tra link_thang, dịch lỗi sang tiếng người
    gia-lap-web-app.js      Web App giả: chạy CHÍNH src/ShellAppsScript.gs với SpreadsheetApp giả
    chay-thu.js             nút 4 gọi vào đây
    nut-3-thang-moi.js      nút 3 gọi vào đây: hỏi 7 trường, chế độ 1 (gọi `taoThangMoi`) / 2, ghi `link_thang`
    dong-goi.js             dựng gói giao user, tự kiểm, nén ra .zip
    dau-van-tay.js          băm từng file src/ để biết Google đang chạy bản nào
    nghiem-thu.js           bộ nghiệm thu trên dữ liệu thật tháng 8
    mui-gio-du-an.js        ghim múi giờ tiến trình test theo `src/appsscript.json` — cho bộ chấm giờ do mã .gs tự sinh
    chay-tiktok.js          gian TikTok Shop: soát thả nhầm sàn, đọc báo cáo, chạy lõi Shopee trên đường `ghi` (mục 6.5)
    test-*.js               19 bộ test, xem bảng ở phần 4
    fixtures/               dữ liệu test đã lọc sạch thông tin người mua

  bat/                      BỐN NÚT BẤM bản Windows — bản gốc. Xem phần 7.
  mac/                      BỐN NÚT BẤM bản macOS (.command) + keodon-mac.sh + cai-dat-mac.js (Đợt 5, mục 6.6)
  package.json              version ở đây phải khớp PHIEN_BAN trong hai vỏ
  moc-nghiem-thu.json       số nghiệm thu thật của shop — KHÔNG lên GitHub
  README.md                 file này
  BAO_CAO_DEV.md            báo cáo đợt hiện hành, ghi đè mỗi đợt
```

Không còn `out/`, `da-xu-ly/`, `du-lieu-vao/`: chế độ DEV cũ tự tạo khi cần, không giữ chỗ trong kho.

---

## 4. Chạy cái gì

```bash
npm install

npm run test-tat-ca      # 16 bộ, phải 0 hỏng — đây là cửa duy nhất trước khi push
npm run nghiem-thu       # đo lại trên dữ liệu thật tháng 8, in bảng số
npm run dong-goi         # dựng gói giao user → 04_BAN_GIAO/Tool_nhap_lieu.zip
npm run dau-van-tay -- --ghi   # tính lại dấu vân tay bản dựng sau khi sửa src/
```

### Bảng bộ test

Số bài lấy từ dòng tổng kết mỗi bộ tự in ra; chạy lại là biết số hiện tại.

| Lệnh | Ký hiệu bài | Canh cái gì |
|---|---|---|
| `npm test` | `T-xx`, `FR-21` | lõi lớp 1–2–3 trong bộ nhớ; lớp 2/3 không biết tên sàn |
| `npm run test-node` | `N-xx` | vỏ Excel trên file thật: đọc, ghi, đổi tên file, khóa chống chạy chồng |
| `npm run test-bat-bien` | `INV-1…INV-11` | các bất biến ở phần 5 (INV-11: trước/sau một lượt ghi trên file DEMO tháng 9 thật) — vi phạm một cái là hỏng cả đợt |
| `npm run test-dinh-tuyen` | `T-DT-xx` | tra `link_thang`, mở file theo ID, kiểm chéo tên file, chống ghi lùi; T-DT-47…50 link dạng `/spreadsheets/u/<số>/d/` hai phía, quét mọi mẫu link trong mã, `link_thang` cũ vẫn đọc đúng; T-DT-21…24 cửa phiên bản theo khoảng (YC-42) |
| `npm run test-xu-ly` | `T-XL-xx` | hai đường `ghi`/`xuLy` cho ra file giống nhau TỪNG Ô; tô lại tab Mapping |
| `npm run test-web-app` | `T-WA-xx` | lỗi mạng, lệch phiên bản, quyền truy cập, cửa chuỗi bí mật, khóa hai máy; T-WA-32 thời gian chờ nút 4 ≥ ngưỡng `xuLy` của `.gs` + 60 giây; T-WA-33 ma trận máy × Google (YC-42) trên đường `xuLy`, gồm máy/Google 2.6.1 cửa cũ |
| `npm run test-chep-cong-thuc` | `T-CT-xx` | chép công thức E/F/L/M/N xuống dòng mới, dấu thời gian ô P1 |
| `npm run test-quyen-mo-file` | `T-QM-xx` | Google từ chối mở/ghi file → câu tiếng Việt nói đúng việc phải làm |
| `npm run test-gia-von-0` | — | bán trúng lô giá vốn 0 → tô vàng + ghi chú |
| `npm run test-nut-van-hanh` | `N-xx` | bốn file `.bat`: ASCII, CRLF, cái bẫy `!`, câu báo lỗi; nút 3 (N-33, N-36…N-43): 7 trường, từng trường sai, khoảng trắng, ghi đè khóa bằng file tạm, chế độ 1 lệch K không ghi link, link `u/<số>`; N-44 chạy thật nút 1, 2, 4 trong thư mục có dấu `!`; N-45 `2_CAP_NHAT.bat /lui` |
| `npm run test-dong-goi` | `DG-xx`, `CN-xx` | gói giao user và nút cập nhật — chạy `.bat` thật bằng `cmd.exe`; DG-13 link tháng `u/<số>` trong gói |
| `npm run test-dau-van-tay` | `DV-xx` | dấu vân tay bản dựng; hằng và hàm mà máy trông đợi ở vỏ Google |
| `npm run test-tao-thang-moi` | `TM-01…TM-13` | chuyển sổ sang tháng mới, đo trên cặp tháng 8→9 thật; TM-13 thao tác `KEO_CT` hai vỏ ra cùng một cột |
| `npm run test-gian-hang` | `T-GH-xx` | file thả nhầm thư mục gian hàng: luật D-04 trên 12 file xuất thật, và vỏ Google chặn trước khi ghi |
| `npm run test-hop-dong` | `T-HD-xx` | YC-38.1 hợp đồng file tháng: lệch khuôn → `SAI_HOP_DONG` trước lệnh ghi đầu tiên; không chặn oan khuôn thật; Mapping ghi THEO TÊN CỘT |
| `npm run test-dong-run` | `T-RUN-xx` | YC-38.3 dòng tổng kết RUN: RUN id giờ Việt Nam, Web App ghi nhật ký + trả số dòng CÓ và băm Mapping, thả lại cùng file ra cùng dòng |
| `npm run test-tao-thang-moi-web` | `TM-W-xx` | YC-35 hành động `taoThangMoi` trên Web App giả, chạy trên file tháng 9 khuôn mới (bản sao → tháng 10) và tháng 8 thật (TM-01…TM-12); TM-W-19…22 phía máy trọn đường: nút 3 → `WebAppGoogleSheet.taoThangMoi` → Web App giả; bộ này GHIM múi giờ dự án (TM-W-25); TM-W-26…29 YC-43: dán vào ô gộp, đóng băng trước khi dọn, câu báo giữa chừng, bản sao kẹt B5; TM-W-30…32 YC-44/2.7.1: cột I chép nguyên văn khuôn + rà mọi công thức tool ghi, dừng ngay khi ô vừa ghi ra #ERROR!, hành động chỉ-đọc `coTaoThang`; TM-W-36…45 YC-62 (2.8.2): cờ mức sheet `B3:<tên>` + chạy tiếp đúng sheet kế, cờ lạ dọn lại từ đầu, thử lại khi Google ngắt lệnh (chờ 5/15/30 giây, tính lại thao tác, không xóa dòng lần hai, hết 4 lần → câu `GOOGLE_QUA_TAI`), không thử lại `CONG_THUC_HONG`, gom lệnh gỡ gộp/kéo công thức đếm trước–sau trên DEMO T9 và sổ T9 thật, bấm lại sau khi chết ngay sau deleteRows, thử lại ở B4 và B8 |
| `npm run test-chuyen-huong` | `T-CH-xx` | 2.7.1 đường truyền: đi theo chuyển hướng tới 5 nấc, ghi đường đi từng nấc, 3xx hỏng/thân rỗng KHÔNG gọi là lỗi quyền; nút 3 mất đường trả lời thì đọc lại cờ rồi mới kết luận (mã thoát 6 khi Google vẫn chạy); T-CH-12 `DA_CHAY_XONG` mã 5 (YC-45); T-CH-14 tháng trên cờ O2 thay so đồng hồ (YC-46) |
| `npm run test-gian-tiktak` | `TK-xx` | 2.10.0 gian `TikTắk_Shopee`: sổ chưa có sheet vẫn ghi bốn gian cũ; thả file gian mới mà sổ thiếu sheet → `SAI_HOP_DONG` 0 ô đổi; xuLy file xuất thật vào đúng sheet + Mapping gian mới; thư mục thả khi máy chưa khai khóa; nút 3 trên SỔ T12 THẬT → T1 (13/13 K, `Tổng xuất` O/P, dọn đơn TikTắk) — thiếu sổ T12 trong `00_DAU_VAO` thì phần nút 3 BỎ QUA |
| `npm run test-tiktok` | `TT-xx` | Đợt 4 TikTok Shop trên file THẬT `00_DAU_VAO/TIKTOK` + sổ tháng 9 thật: bộ đọc (130/129, không ghi 7 + 1 treo, mã chuỗi 18, ngày, tự kiểm thành phần 130/130 + dừng khi lệch, đổi thứ tự cột), TT-58 luật tiền 19/9 (H = Σ quyết toán, I/J/K trống, đối chiếu cách ghi tay), đối chiếu tổng A/B/C, MỘT file + cột A = ngày chạy (D-87 bản sửa) + D-83 ba vế + câu 2B.11, nhận diện + thả nhầm sàn, ghi có gộp ô / cấu phần / Hệ số / thiếu Mapping / công thức / khuôn 17 cột, thả lại cùng file, 166 dòng tay không đổi, báo cáo B không ghi, TT-14 nút 4 trọn đường: Shopee y hệt khi có/không TikTok và TikTok hỏng không chặn Shopee |

**Bộ test phải 0 hỏng ở MỌI múi giờ máy**, không riêng giờ Việt Nam. Thử lại trước khi push:
`TZ=UTC npm run test-tat-ca` (Git Bash) hoặc `$env:TZ='UTC'; npm run test-tat-ca` (PowerShell). Tên múi giờ có dấu `/`
(`America/Los_Angeles`) đặt từ Git Bash sẽ bị MSYS đổi mất trước khi tới Node — đặt từ PowerShell. Bộ nào chấm giờ/ngày
do mã `.gs` tự sinh thì gọi `ghimMuiGioDuAn()` (`node/mui-gio-du-an.js`) ở dòng đầu, vì trên Google mã đó chạy theo
`timeZone` của `appsscript.json`; bộ canh phía MÁY thì KHÔNG ghim (máy user có thể đặt sai múi giờ thật — T-DT-44).

**Luật số một của bộ test: mọi tiêu chí phải có đối chứng âm.** Dựng lại đúng khuyết tật nó phải bắt, rồi
chứng minh phép chấm báo TRƯỢT. Một phép kiểm chỉ có bài ĐẠT là một phép kiểm chưa được kiểm — bệnh này
có tên riêng trong dự án là **TM-10**, theo bài đầu tiên mắc phải: nó chấm "E4/F4/M4/N4 là ARRAYFORMULA"
và ĐẠT trên mọi file, kể cả file không có ô công thức nào.

### `moc-nghiem-thu.json`

`npm run nghiem-thu` so số đo được với mốc trong file này. File chứa doanh thu và giá trị tồn kho thật
nên **không lên GitHub**. Chưa có file thì bộ nghiệm thu vẫn chạy và vẫn in số, chỉ không tự chấm.

Cách dựng lại: chạy một lần không có file, chép các số ở cột "Bản JS" vào một file JSON với các khóa
`thang`, `gian_hang`, `so_dong_doc`, `so_don_doc`, `don_tool_ghi_ban_trong`, `don_co_o_ca_hai_ben`,
`khop_tong_tien_sp`, `khop_mgg_shop`, `khop_chi_phi`, `khop_thue`, `tong_tien_sp_don_chung`,
`dong_vang_luong_v22`, `dong_vang_luong_v1`, `shopee_mall_h3`, `shopee_mall_l3_vung_tool_ghi`,
`o_l_go_tay_trong_vung`, và hai khóa còn lại mà bộ nghiệm thu nêu tên khi thiếu.

---

## 5. Mười bất biến

`npm run test-bat-bien` canh từng cái. Vi phạm một cái là **hỏng cả đợt**, không phải một bài lẻ.

| | Bất biến |
|---|---|
| INV-1 | Không bao giờ sửa hoặc xóa dòng đã có. Số dòng chỉ tăng. |
| INV-2 | Không thêm sheet nào ngoài `Mapping_san_pham`. |
| INV-3 | Không ghi giá trị vào cột E, F, L, M, N — đó là công thức của chủ shop. |
| INV-4 | Không đọc, không ghi, không in 9 cột thông tin người mua. |
| INV-5 | Không ghi đè file gốc. |
| INV-6 | Không tự sửa công thức của người. |
| INV-7 | Không in chuỗi bí mật, link Web App, link hay ID file tháng ra màn hình / nhật ký / báo cáo. |
| INV-8 | Dòng tổng (dòng 3) không bị đụng. |
| INV-9 | Không sửa test để cho qua. |
| INV-10 | File xuất chỉ rời thư mục thả **sau khi** Google đã ghi xong. |

INV-10 nói lại cho rõ, vì nó là luật đắt nhất: `chay-thu.js` chỉ gọi `danhDauDaXuLy` **sau** khi
`await chayLenGoogleSheet()` trả về thành công. Chạy hỏng thì file nằm nguyên chỗ cũ để bấm lại. Đảo hai
dòng đó là sinh ra ca mất đơn mà không ai biết — file đã đi khỏi thư mục thả, mà sổ thì chưa có gì.

---

## 6. Bẫy kỹ thuật

### 6.1. ExcelJS

- **Công thức chia sẻ**: đọc file có `shared formula` rồi ghi lại, ExcelJS ném lỗi. Phải dịch về công thức
  thường trước khi ghi.
- **`ws._merges` không phải danh sách vùng gộp** mà là map từng ô → vùng. Đếm `Object.keys` ra số ô, không
  ra số vùng.
- **Một đối tượng style dùng chung nhiều ô**: sửa style một ô là sửa luôn các ô khác đang trỏ cùng đối
  tượng. Phải clone trước khi sửa.
- **Ngày đi theo UTC** trong ExcelJS còn lõi đi theo giờ địa phương. Lệch múi giờ làm lùi một ngày.
- **Ghi giá trị TRƯỚC khi gộp ô.** Gộp trước thì giá trị ghi vào ô con bị mất.

### 6.2. File xuất Shopee

- **Ba thứ file xuất KHÔNG có**, và đó là lý do tồn tại của lớp 2: không có mã kho nội bộ, không có giá
  vốn, không có số lượng quy đổi. Toàn bộ việc ghép mã sinh ra từ chỗ thiếu này.
- **Tiêu đề dùng dấu tổ hợp** → phải `Utils.nfc` trước khi so tên cột.
- **So tên cột thì trim và NFC, KHÔNG lowercase**: file thật có hai cột chỉ khác hoa/thường và mang số
  khác nhau (bài `N-21` đo được lệch 10/12 dòng). Lowercase là gộp nhầm hai cột đó.
- **`<dimension ref="A1">` trong file xuất là SAI** — không được tin, phải tự dò vùng dữ liệu.
- **Ô trống trong file tab "Tất cả" ghi là `"-"`**, không phải chuỗi rỗng.
- **Làm tròn tiền phải cộng epsilon**, nếu không `Math.round` lệch 1 đồng ở số `.5` do sai số nhị phân.

### 6.3. Ghi lên Google Sheet

- **E, F, M, N là công thức TỪNG DÒNG**, mỗi ô một công thức bọc `ARRAY_CONSTRAIN(...;1;1)`. **KHÔNG phải
  ARRAYFORMULA một ô phủ cả cột.** Ai đọc tài liệu cũ thấy câu "ARRAYFORMULA một ô, ghi vào là hỏng cả
  cột" thì bỏ qua: đã đo lại trên file thật và câu đó sai. Tool **chép công thức của dòng trên xuống dòng
  mới** cho cả năm cột E, F, L, M, N.
- **Vẫn không được ghi GIÁ TRỊ vào E/F/M/N** (INV-3). Hai việc khác nhau: chép công thức thì được, ghi số
  thì không. Hàng rào `kiemCotDuocGhi_` ở đầu `ghiMotSheet_` là cửa duy nhất mọi chỉ số cột phải đi qua,
  và danh sách cửa dựng từ `Config.KEYIN_COT` chứ không gõ tay — gõ tay thì khóa cột thêm sau này tự động
  lọt, và không ai biết cho tới lúc một lượt ghi đè lên công thức của chủ shop.
- **Cột L nằm trong ô gộp**, chỉ giữ công thức ở dòng trên cùng của đơn. Ghi vào ô gộp con là sinh dữ liệu
  mồ côi.
- **Sửa `.gs` xong PHẢI Deploy bản mới.** Lưu thôi là chưa đủ: link `/exec` vẫn chạy bản đã deploy, và
  Google không báo gì cả. Đây là cái bẫy tốn thời gian nhất của cả dự án. Deploy → Manage deployments →
  bút chì → Version: **New version** → Deploy. Hai lớp canh: số bản theo khoảng tương thích (`WEB_APP_TOI_THIEU` ở
  máy, `MAY_TOI_THIEU` ở Google — dưới mốc là chặn, khác bản trong khoảng là nhắc một dòng), và dấu vân tay bản dựng
  (`BAN_DUNG`) so băm từng file khi hai bên cùng số bản. Nút 1 bước 5 in bản thật trên Google và `KHOP`/`KHAC` dấu vân
  tay — dùng nó để kiểm đã Deploy đúng chưa.
- **Web App để access "Anyone"** vì user không đăng nhập Google khi bấm nút. Cửa khóa bằng **chuỗi bí
  mật** trong mỗi gói POST, so bằng SHA-256 hai phía. Gói giao user mang sẵn chuỗi — nên **gói là thứ
  phải giữ**, chỉ đi kênh nội bộ.
- **Giới hạn 6 phút.** Lô 200 đơn, khối 100 dòng, tự dừng ở ngưỡng 240 giây rồi báo máy gọi tiếp. Tô màu
  phải gọi `setBackgrounds` một lần cho cả vùng; tô từng ô là nguyên nhân số một gây hết giờ.
- **Máy chờ Google đủ lâu.** Kéo đơn chờ 300 giây mỗi lượt (`TIMEOUT_MS`): `xuLy` tự dừng gọn ở 240 giây rồi còn
  làm nốt khối đang ghi — chờ 180 như bản cũ là máy báo "không trả lời" giữa lúc Google vẫn ghi (T-WA-32 đọc 240 thẳng
  từ `.gs`). Tạo tháng chờ 400 giây: `taoThangMoi` tự dừng ở 270 giây, và phần dở được lượt sau chạy TỚI CÙNG không
  canh giờ (`buocDungTruoc`) — một lượt có thể đi sát trần 6 phút (`TIMEOUT_TAO_THANG_MS`, bài TM-W-19).
- **Google ngắt MỘT lệnh Bảng tính vì quá lâu — khác trần 6 phút (YC-62, 2.8.2).** Chuyển sổ 9 → 10 trên sổ thật (11/10) chết ở
  B3 với "Service Spreadsheets timed out while accessing document…" (sổ tiếng Việt: "Dịch vụ Bảng tính đã hết thời gian chờ khi
  truy cập vào tài liệu…"). Đây là ngưỡng NỘI BỘ của một lệnh, không điều khiển được; sổ càng nhiều công thức từng dòng (D-57
  kéo 2.000 dòng × 5 cột × 6–7 sheet, tham chiếu chéo 19 sheet) lệnh xóa dòng / áp thay đổi đang chờ càng dễ chạm. Ba việc:
  (a) **gom lệnh** — gỡ gộp một `breakApart` cho cả vùng (cụm cắt một phần gỡ riêng trước, `boGopVungTM_`), kéo công thức một
  khối cột mỗi sheet, nới lưới một lần (`keoCongThucKhoiTM_`), kết quả trên sổ giống hệt bản gỡ từng cụm + kéo từng cột (TM-W-42);
  (b) **cờ mức từng sheet trong B3** — sau mỗi sheet: chạy → flush → đọc lại công thức → ghi cờ `B3:<tên sheet>` → flush; lượt sau
  bỏ qua sheet đã xong, thao tác sheet còn lại tính lại từ ảnh chụp hiện tại; dừng gọn giữa B3 trả `buocKe = B3:<sheet kế>`, luật ép
  chạy tới cùng chỉ áp cho đúng sheet đó (máy cũ gửi `B3` trơn → sheet đầu còn lại); tên trong cờ không khớp → dọn lại B3 từ đầu
  và nói rõ (`buocBatDau`, `phan` của bước B3, TM-W-36/37); (c) **thử lại khi Google ngắt lệnh** — tối đa 3 lần, chờ 5/15/30 giây
  (`TM_SO_LAN_THU_LAI`, `TM_CHO_THU_LAI_GIAY`), mỗi lần CHỤP LẠI sheet và để lõi tính lại thao tác (`tinhLaiThaoTacTM_`) — cấm lặp
  mù lệnh vừa hỏng vì `deleteRows` báo quá hạn có thể ĐÃ chạy xong (TM-W-40) — lần tính lại nhận `khoiDonLuotTruoc` (dòng cuối khối
  đơn lần đầu) để biết dòng đã dồn lên bao nhiêu và soi ô lạc theo độ dồn đó (`mocXoaDong`); bấm lại sau khi Google chết ngay sau
  `deleteRows` cũng không xóa dòng lần hai vì mốc xóa theo cột khóa D, ô lạc dồn lên dòng 4 được giữ + cảnh báo (TM-W-43); không đủ giờ để chờ → dừng gọn; hết 4 lần → câu
  `GOOGLE_QUA_TAI` "đợi khoảng 10 phút rồi bấm lại nút 3 chế độ 1, chạy tiếp từ sau sheet …" (TM-W-38/39); lỗi nghiệp vụ, lỗi quyền,
  `CONG_THUC_HONG` không thử lại (TM-W-41). Câu Google mang ID file được che (`cheIdTrongCauTM_`, INV-7). Nhật ký nút 3 in số giây
  và số lệnh từng sheet (`B3 › Shopee mall — xong: 12 giây · 9 lệnh …`) để đo được trên Google thật. Giả lập mô phỏng Google từ
  chối `breakApart` trên vùng phủ một phần cụm gộp và bơm được lỗi quá hạn theo lệnh (`bomQuaHan`, `sim.loi.quaHan`).
- **Google cấm DÁN vào vùng giao một phần với ô gộp.** `copyTo` mà vùng dán cắt ngang một cụm gộp là ném "Bạn không thể
  thực hiện lệnh dán khi vùng dán giao một phần với một ô hợp nhất" — chèn cột còn làm cụm gộp vắt qua chỗ chèn giãn ra.
  Nút 3 chết ở B5 đúng vì thế trên Google thật (14/9, khuôn tháng 9 gộp `Lợi nhuận`!B3:D3). Mọi lệnh dán phải gỡ gộp trước,
  gộp lại sau (`chenCotGiuGop_`). Giả lập bắt chước luật này (`VungGia.copyTo`) — thiếu nó thì 24 bài TM-W xanh trong khi
  Google chết (TM-W-26).
- **Tạo tháng: đóng băng số phụ thuộc TRƯỚC, phá hủy SAU.** Bước `B2b` ghi cột tháng cũ `Lợi nhuận` thành số cứng trước khi
  dọn bất kỳ sheet nào; chết giữa chừng sau khi dọn thì số tháng cũ trong bản sao vẫn còn (TM-W-27). Mọi ngoại lệ sau khi
  bắt đầu ghi nói bước + cờ + việc phải làm (`loiGiuaChungTM_`); cờ `B5_DANG_LAM` là bản sao hỏng, tool bảo làm bản sao mới.
- **Tạo tháng: KHUÔN CÔNG THỨC CHUẨN (2.9.0, chủ dự án chốt 3/11).** Tool KHÔNG chép/đoán công thức từ sổ tháng cũ nữa — đoán là kéo
  lỗi tháng trước sang tháng sau (sự cố 2/11: ô hằng số `=75000*25+70000` trong dòng đơn thành mẫu cho 2.000 dòng; sổ T11 thật còn cùng
  một cột tra danh mục mà đáy 434/435/457/514/714). Bảng khuôn nằm trong `TaoThangMoi.gs` (`khuonSheetDon`, `khuonDonNgoai`,
  `khuonTongNhap`, `khuonTonKho`, `thaoTacTongXuat`); lệnh `GHI_KHUON` ghi đè CẢ cột 4 → 2003 (`Tổng tồn kho`/`Tổng xuất`: theo dòng danh
  mục), ô có giá trị gõ tay để yên. Luật khuôn: công thức TỪNG DÒNG bọc `IFERROR(…;"")`, vùng tra tới `$2003`; công thức TỔNG (SUM/SUMIF)
  tới `$2003` nhưng KHÔNG bọc IFERROR (bọc là giấu `#REF!`, K-6 hết bắt được). `Đơn ngoài` I và L là cột gõ tay → khuôn xóa công thức.
  Sheet NGOÀI khuôn (`THU CHI`, `Trang tính1`, `Lazada`, `Doanh thu thuế`, `Thông tin shop `…) giữ nguyên văn bản sao. `Lợi nhuận`,
  `THU CHI B`, `Mapping` giữ cách xử lý riêng. K-13 chấm từng ô khuôn (~75.000 ô/tháng). Muốn đổi công thức chuẩn: sửa bảng khuôn
  (cả hai vỏ dùng chung), KHÔNG sửa tay trên sổ rồi mong tool chép theo.
- **Chèn dòng cuối lưới làm Google GIÃN vùng (2.9.0).** `insertRowsAfter` (nới lưới tới 2003) giãn mọi vùng bắt đầu trong lưới mà đáy
  vượt lưới — tool ghi `SUM(H4:H2000)` trước rồi mới nới nên sổ T11 thật ra `SUM(H4:H2688)`, `TikTok Shop` 3439, `Tổng nhập`!I2 3096,
  `Tổng tồn kho`!I 3020. Nay ô tổng ghi SAU lệnh khuôn (lệnh đó nới lưới trước khi ghi); K-12 chấm mọi ô tổng tới đúng 2003. Giả lập
  bắt chước luật này (`gianA1KhiChenDong`) — thiếu nó thì không bài nào thấy.
- **`setFormulasR1C1` nhận `''` KHÔNG xóa ô (2.9.1, đo trên Google thật 3/11).** Google để lại CHỮ `#ERROR!` (không công thức) ở mọi ô
  `''`. Bản 2.9.0 xóa cột trống-khuôn (`Đơn ngoài`!I, L) bằng cách đó → 4.000 ô `#ERROR!`, `L3` = `SUM(L4:L2003)` ra `#ERROR!`, lần chạy thử
  T11 → T12 dừng `CONG_THUC_HONG` ở B3 › Đơn ngoài (đúng chỗ, sổ T11 không bị đụng, link chưa khai). Giả lập 2.9.0 coi `''` là xóa sạch nên
  mọi bài xanh. Nay: muốn xóa ô thì `clearContent()`; giả lập ghi `''` ra `#ERROR!` như Google (YC63-11); ô chữ lỗi không công thức không
  bao giờ được coi là dữ liệu gõ tay (khuôn dọn được khi bấm lại, K-13 chấm nó — YC63-13).
- **`deleteRows` CO tham chiếu từ sheet khác (YC-63).** Google co `Tổng xuất`!I..N `SUMIF(<gian>!$M$4:$M$2000;…)` đúng bằng số
  dòng xóa mỗi tháng → thiếu thầm, rồi `#REF!` khi vùng nằm trọn trong khối xóa. `B3b` ghi khuôn `Tổng xuất` SAU khi dọn, `B4b` ghi khuôn
  `Tổng tồn kho` SAU B4 (khuôn không cần công thức của vỏ nên lượt chạy tiếp vẫn đúng); trước B1 lõi soát mọi sheet không bị dọn
  (`kiemThamChieuSeVo`, mã `THAM_CHIEU_SE_VO`). Giả lập co/`#REF!` y như Google (`doiA1KhiXoaDong`); bộ tính `tinhLai` tính `Tổng xuất`
  theo đúng vùng công thức, hiểu `IFERROR`, và lan lỗi.
- **`THU CHI B` là sổ quỹ chạy liên tục (YC-63).** Không dọn ô nào, không đụng H4/I4/J4; `B3b` chỉ đổi dòng bắt đầu `$X$n:` của ô
  tổng chi phí dòng 4 thành dòng cuối có ngày ở cột A + 1 (K-10: `Lợi nhuận` dòng chi phí trỏ `THU CHI B` = 0).
- **Công thức tool TỰ DỰNG phải khớp dấu phân cách của sổ — nên đừng tự dựng (YC-44).** `setValues('=…')` và `getFormulas()`
  đi theo cài đặt vùng của sổ: sổ Việt Nam dùng `;`. Bản 2.7.0 dựng tay `iferror(H4*G4,"")` cho `Tổng nhập`!I → Google ra
  `#ERROR!` (lỗi phân tích công thức) ở cả khối đầu kỳ, lan sang I2 và `Lợi nhuận` D12/D11/D6 (trỏ vào I2); cùng lệnh ghi đó
  C/E/F/G chép nguyên văn từ `getFormulas()` thì ra số đúng (đo thật 14/9 23:10). Từ 2.7.1 cột I **chép nguyên văn khuôn** như
  C/E/F/G; chỉ khi khuôn không có I dạng H×G mới dựng theo dấu dò từ chính sổ (`dauPhanCachCuaAnh`). Bản `.xlsx` xuất từ
  Google luôn đổi về `,` — nhìn file xuất KHÔNG thấy lỗi này. Ghi xong mỗi bước là đọc lại ô công thức vừa ghi; gặp `#ERROR!`
  thì dừng ngay ở bước đó, nêu ô + công thức Google đang giữ (`kiemCongThucVuaGhiTM_`, mã `CONG_THUC_HONG`, TM-W-30/31).
- **Apps Script có thể chuyển hướng hơn một nấc.** Đo thật: POST → 302 (Location sang `script.googleusercontent.com`) → GET
  → 200 JSON. 14/9 23:01 máy 2.7.0 nhận một phản hồi 302 thân rỗng sau lượt theo đầu tiên và gọi nhầm là "LỖI QUYỀN". Từ
  2.7.1 máy đi theo tối đa 5 nấc, ghi đường đi từng nấc (chỉ tên máy chủ), 3xx hỏng/thân rỗng là lỗi ĐƯỜNG TRUYỀN
  (`CHUYEN_HUONG_HONG`/`KHONG_PHAI_JSON`), chỉ 401/403/trang HTML đăng nhập mới là lỗi quyền. Nút 3 chế độ 1 mất đường trả
  lời thì **đọc lại cờ** bằng hành động chỉ-đọc `coTaoThang` trước khi kết luận: khóa Web App đang giữ → "Google vẫn đang
  chạy, đợi 5 phút" (mã thoát 6), không nói thất bại (T-CH-xx, TM-W-32).
- **Ô NGÀY hiển thị theo múi giờ của SỔ, không theo múi giờ dự án Apps Script (2.7.2).** Một `Date` là một thời điểm;
  Google đổi nó sang múi giờ trong Tệp → Cài đặt của từng sổ. Sổ thật của shop đặt giờ Mỹ (UTC−7, đo 15/9): tool dựng
  `new Date(2026, 8, 15)` = 00:00 giờ Việt Nam → ô lưu 14/09 10:00 → user thấy lùi một ngày. `ngayThat_` nay dựng nửa đêm
  theo `ss.getSpreadsheetTimeZone()` (T-WA-34: sổ giờ Mỹ · UTC · Việt Nam · London, hai đường ghi). Giả lập có
  `setSpreadsheetTimeZone` + `Utilities.parseDate` thật theo múi giờ. Nhãn chữ (dấu thời gian dòng 1, cờ tạo tháng, tên nhật
  ký máy) dựng từ giờ Việt Nam tường minh (`Utilities.formatDate(…, MUI_GIO, …)`, `dongHoVN_`, `dongHoVN`), không dựa múi giờ
  máy/dự án. Ô tool ghi TRƯỚC 2.7.2 trên sổ giờ Mỹ có giờ ẩn 10:00 — nhận ra được bằng phần lẻ của số ngày.
- **Chỉ một thư mục mã cho production.** `03_VAN_HANH` chạy thẳng `02_CODE/keodon-apps-script`: sửa dở trong thư mục đó là
  sửa production. Làm việc trên worktree/nhánh riêng, thư mục production chỉ nhận mã đã merge.
- **Chuỗi trông như ngày bị Google đổi kiểu.** `setValues([['2026-10']])` vào ô chưa ép `@` là thành ngày 01/10/2026.
  Ô cờ `THANG` (O2) của tạo tháng vì thế ghi với định dạng `@` ĐẶT TRƯỚC giá trị (`ghiKhoiO_`), và lõi đọc cờ qua
  `chuanThangCo` (Date → `yyyy-MM`). Giả lập chỉ bắt chước bẫy này khi bật `taoGiaLap({ epNgayNhuGoogle: true })` — bài TM-W-24.
- **Định tuyến tháng nằm trên MÁY** (`link_thang` trong `CAU_HINH_VAN_HANH.json`), không nằm trên Google.
  Máy gửi `spreadsheetId` trong gói. Không có link của tháng đang chạy thì **dừng**, không ghi lùi vào
  tháng trước. Web App còn kiểm chéo tên file với tháng và từ chối nếu lệch.
- **Link Google Sheet có HAI dạng**: `…/spreadsheets/d/<ID>…` và `…/spreadsheets/u/<số>/d/<ID>…` — dạng sau là thanh địa
  chỉ khi trình duyệt đăng nhập nhiều tài khoản Google, tức dạng user copy ra nhiều hơn cả. Mọi mẫu nhận hay CHE link
  phải có nhánh `(?:u\/\d+\/)?` (2.6.1 thiếu ở tám chỗ: nút 3 báo sai ba lượt rồi thoát, nút 4 báo "không phải link").
  Phía máy dùng chung `RE_LINK_SHEET`; T-DT-49 quét cả `src/` lẫn `node/` tìm mẫu thiếu nhánh.

### 6.4. Vỏ vận hành trên Windows

- **File `.bat` phải là ASCII thuần và xuống dòng CRLF.** `cmd.exe` đọc `.bat` theo bảng mã hệ thống chứ
  không theo UTF-8: chữ có dấu viết thẳng trong `.bat` hiện thành ký tự rác và có thể làm hỏng câu lệnh.
  Chữ tiếng Việt có dấu nằm trong mã Node, không nằm trong `.bat`.
- **`chcp 65001 >nul` ở đầu file `.bat`** là để **đầu ra của Node** hiện đúng tiếng Việt, không phải để
  cho chữ trong `.bat` có dấu.
- **Dấu `!` bị `cmd.exe` nuốt** khi bật `setlocal enabledelayedexpansion` — trong câu báo lỗi, trong đoạn JS của
  `node -e`, và tệ nhất là trong ĐƯỜNG DẪN: cài tool vào thư mục có `!` thì nút báo "không tìm thấy cấu hình" dù file
  nằm ngay đó. Từ 2.7.0 **không nút nào bật** delayed expansion và không file `.bat` nào có dấu `!` (N-44). Mã thoát của
  một lệnh chạy trong khối `if (...)` thì đọc bằng `goto` ra ngoài khối: trong khối, `%ERRORLEVEL%` đã bị thay giá trị
  từ lúc cmd đọc cả khối, trước khi lệnh chạy (bước 5 nút 1).
- **File văn bản cho người dùng ghi kèm BOM** (`LOG_*.txt`, `.csv`), nếu không Notepad và Excel mở ra
  thành ký tự rác. Ngược lại **`CAU_HINH_VAN_HANH.json` phải cắt BOM trước khi `JSON.parse`** — Notepad
  hay lưu kèm BOM và làm parse chết.
- **Sửa file trên máy user: ghi file tạm rồi đổi tên**, không bao giờ mở file đích bằng chế độ ghi. Đứt
  giữa chừng thì bản cũ còn nguyên, thay vì thành một file hỏng nửa vời.

### 6.5. Gian TikTok Shop (Đợt 4, 2.8.0; luật tiền 2.8.1)

- **Đầu vào là báo cáo TÀI CHÍNH, không phải file xuất đơn hàng.** File "Tất cả đơn hàng" không có số user nhập (0/70 đơn khớp). Báo cáo
  "Sẽ thanh toán" (`onhold_*.xlsx` từ 18/12/2026, trước đó `Onhold-unsettled-orders-*.xlsx`; tiêu đề dòng 5) có SKU + tiền. Báo cáo "Đã
  quyết toán" (`income_*.xlsx`) cấp ĐƠN, không SKU → không bao giờ tạo dòng; bản này chỉ nhận diện + đối chiếu (INV-1b hoãn Đợt 5, D-88).
- **MỘT file, cột A = NGÀY CHẠY tool y hệt Shopee** (D-87 bản sửa, chủ dự án chốt 16/9; YC-57 "RTS Time của file Tất cả đơn hàng" HỦY).
  Hồ sơ `ngay_ghi: 'NGAY_CHAY'` giữ `ngayGhi` của lõi. Lượt đầu ~50 đơn từ đầu tháng cùng mang một ngày — chủ dự án chấp nhận, hướng dẫn đã ghi.
  Đường RTS vẫn nằm trong mã (`ngay_ghi: 'RTS_ORDER_EXPORT'` → cần file Tất cả đơn hàng, thiếu là dừng `THIEU_ORDER_EXPORT`, thiếu RTS tô vàng);
  mặc định TẮT. Ở chế độ mặc định file Tất cả đơn hàng / Đã quyết toán thả vào chỉ bị nhắc "không dùng", không đọc, không chuyển.
- **TikTok ĐỔI MẪU XUẤT (phát hiện 19/12/2026, sửa ở 2.10.1)** — cùng nút "Xuất", file tải từ 18/12 tên `onhold_<yyyyMMddHHmmss>(UTC+7).xlsx`,
  sheet `Unsettled order and adjustment` (tiêu đề cột vẫn tiếng Việt), giờ tải `yyyy/MM/dd HH:mm:ss UTC+7`, ô "Tổng số giao dịch" là chuỗi, lý do
  "Chờ giao hàng", +7/−6 cột. 2.10.0 nhận diện theo TÊN SHEET cố định → coi là file lạ → "THẢ NHẦM SÀN" chặn CẢ lượt (kể cả Shopee).
  Từ 2.10.1 **nhận diện theo nội dung**: tên sheet chỉ là gợi ý (`ten_sheet` + `ten_sheet_khac`); sheet bất kỳ có đủ `cot_nhan_dien` là nhận;
  dòng tiêu đề dò trong 30 dòng đầu; ô khai tìm theo nhãn; tên cột: đúng tên → `bi_danh` → khác hoa/thường mà khớp đúng một cột; ngày nhận
  `yyyy/MM/dd` hoặc `yyyy-MM-dd` kèm giờ; ngày tạo đơn hỏng chỉ nhắc (không dùng để ghi); lý do trả hàng theo từ khóa
  (`ly_do_treo_tu_khoa`), lý do lạ → dòng nhắc "MỚI chưa gặp"; file trông như báo cáo A (tên onhold/unsettled hoặc có nhãn "Thời gian tải
  xuống") mà cột đổi hết → THIEU_COT CHỈ chặn TikTok, Shopee vẫn chạy. **Lần sau TikTok đổi tên một cột tool dùng**: thêm vào `bi_danh` của
  hồ sơ trong `src/adapters/AdapterTikTok.gs` (file này CHỈ chạy trên máy — không nằm trong dấu vân tay, KHÔNG phải Deploy Google), nâng
  `version` (nút 2 chỉ cập nhật khi số tăng) rồi đẩy `main`. Bài TT-60…TT-64. Hồ sơ KHÔNG được mang RegExp (test sao chép hồ sơ bằng JSON —
  RegExp mất, phép chấm ném lỗi và đối chứng âm "đạt" sai lý do); `doiChungAm` nay để lỗi "mốc đối chứng âm" làm bài HỎNG.
- **"Tổng phí" DƯƠNG + cột thuế đổi tên (31/12/2026, sửa ở 2.10.2)** — (1) khách tự trả ship thì TikTok tạm cộng khoản đó vào `Phí vận chuyển ước tính của
  người bán`; đơn giá thấp mà ship cao thì Tổng phí > 0. 2.10.1 coi phí dương là bất thường → `TU_KIEM_LECH` dừng cả báo cáo vì một đơn. Nay phí dương mà
  tự kiểm KHỚP thì ghi: do ship → một dòng nhật ký; không do ship → tô vàng + Note.
  (2) `Thuế TNCN do TikTok Shop khấu trừ` → `Thuế TNCN/TNDN do…`: thêm vào `BI_DANH_CHUNG` (dùng cho cả báo cáo A và B). Bài TT-65, TT-66.
- **Chịu lỗi (2.10.2, chủ dự án yêu cầu 31/12: "file nào cũng chạy được")** — thiếu `cot_phu` (thuế, doanh thu, ngày tạo, ID SKU) → nhắc, vẫn ghi; cột cần
  dùng đổi tên nhẹ → `doTenGan` tự nhận (một cột lạ duy nhất, giống ≥ 0,75, không khác chữ đổi nghĩa); lệch tự kiểm ≤ 10% số đơn (tối thiểu 1) → ghi +
  tô vàng, nhiều hơn → `TU_KIEM_LECH` dừng; giao dịch điều chỉnh để trống ô → bỏ đúng dòng đó; một file hỏng không chặn file tốt cùng lượt (mã 1, file
  hỏng nằm lại). Vẫn DỪNG: mất hẳn cột tên hàng / số lượng / tiền, đọc hụt dòng, mã đơn thành số. Bài TT-67, TT-68.
- **`<dimension>` của cả ba loại file TikTok SAI** (`A1:BX6` cho 135 dòng…). SheetJS tin nó và đọc hụt, im lặng. `chay-tiktok.js`
  `bangDayDu` dò lại vùng từ ô; đối chiếu: A ô "Tổng số giao dịch", B sheet "Báo cáo" (hai ô tổng), C số dòng ≥ vùng khai — lệch là dừng.
- **Tiền ghi lên sổ — chủ dự án chốt 19/9 (2.8.1)**: H `Tổng Tiền SP` = Σ `Số tiền quyết toán ước tính` các dòng của đơn (cột E của báo cáo
  lúc đo, tool tra theo tên cột); **I/J/K để TRỐNG** như người dùng nhập tay (71/71 đơn tay trên sổ T9), nên L = H = số TikTok trả.
  `don.tien` của ĐƠN CHUẨN chỉ có khóa `H`; lệnh ghi thiếu khóa I/J/K → `so_` của vỏ Google ghi ô rỗng. **Gửi `null`/`''` là ra SỐ 0** — đừng.
  Bản 2.8.0 ghi H = tiền trước giảm rồi trừ I/J/K: L vẫn đúng nhưng H lệch cách ghi tay (0/71), H3 trộn hai nghĩa (D-91). Dòng 2.8.0 đã ghi
  thì giữ nguyên (INV-1), L của chúng vẫn đúng. TT-58 canh luật này (hai đối chứng âm: tiền kiểu 2.8.0 · gửi `null`).
- **Tự kiểm bằng bốn số THÀNH PHẦN (BA 16/9, giữ nguyên), chung A và B** — không ghi lên sổ, chỉ đối chiếu độc lập với cột quyết toán:
  h = Tổng phụ trước giảm + Tổng phụ hoàn tiền trước giảm; i = −(Giảm giá người bán + Khoản hoàn giảm giá); k = −(GTGT + TNCN); j = −Tổng phí − k.
  Từng đơn h − i − j − k = quyết toán: lệch MỘT ĐỒNG là dừng cả phần TikTok (`TU_KIEM_LECH`). Trong mã là `don.thanhPhan` và H/I/J/K của
  `dong`/`dongTho`. Thuế TikTok làm tròn CHẴN (half-even) — CẤM tự dựng công thức thuế, luôn lấy từ báo cáo.
- **CÓ ĐƠN LÀ GHI (chủ dự án chốt 16/9 sáng, đè luật bỏ đơn D-83)**: đơn hủy / hoàn toàn bộ / hoàn một phần / "Đang chờ hoàn tất trả
  hàng/hoàn tiền" / quyết toán ước tính = 0 đều ghi đủ dòng đủ số, rồi **tô vàng + Note `SOÁT TAY: <lý do>`** để nhân viên chỉnh tay
  (tool không bao giờ sửa dòng đã ghi nên phần chỉnh tay không bị đè). Mỗi đơn mang `canhBao: []` từ `docSeThanhToan`.
  Nhóm DUY NHẤT bị bỏ: `Loại giao dịch` ≠ `Đơn hàng` (quảng cáo, điều chỉnh — không có tên hàng để dựng dòng). File 15/9: 129 đơn ghi hết, 8 đơn vàng.
- **Tự kiểm tiền vẫn dừng cả lượt** khi đơn BÌNH THƯỜNG lệch (`TU_KIEM_LECH`); đơn đã có cảnh báo thì tiền lệch chỉ ghi thêm vào Note.
- **Câu in cho user phải GIỐNG HỆT hướng dẫn một trang**: `SỐ DÒNG ĐỌC ĐƯỢC KHÔNG KHỚP Ô "TỔNG SỐ GIAO DỊCH"`,
  `<n> ĐƠN CẦN SOÁT TAY`, `BỎ QUA <n> ĐƠN KHÔNG PHẢI ĐƠN BÁN` (nay chỉ cho giao dịch không phải đơn hàng). Sửa câu là sửa cả `bat/HUONG_DAN_1_TRANG.md`.
- **Mã đơn là chuỗi 18 chữ số** — không bao giờ ép số. Ô đã thành số (file bị mở-lưu bằng Excel) là dừng. Cột C của sổ có mã bị Google đổi
  thành `5.86087E+17` cũng dừng (`soatMaDonTrenSo`): khử trùng so chuỗi sẽ trượt và ghi trùng.
- **Đổi dấu, không trị tuyệt đối**: có khoản phí DƯƠNG (hoàn phí SFR).
- **TikTok đi đường `ghi`, không `xuLy`.** `xuLy` để Google tự tính đủ bốn ô tiền theo luật Shopee (thuế tự tính: K lõi khớp báo cáo 66/130
  dòng) — sổ TikTok chỉ ghi H, để trống I/J/K. Đường
  `ghi` nhận tiền + ngày từng đơn; lõi Shopee (`dungKeHoachGhi_`) vẫn tra Mapping, nổ cấu phần, khử trùng; Google vẫn gộp ô, chép công thức,
  hợp đồng sổ tháng, hàng rào công thức. Gian `TT_SHOP` khai cho Google qua `cauHinh` của CHÍNH gói TikTok — gói Shopee không mang khóa này, nên
  sheet TikTok Shop sai khuôn chỉ chặn TikTok (TT-14). Không sửa `.gs` cho phần TikTok.
- **Lỗi TikTok không chặn Shopee**: `chay-thu.js` bọc `chayTikTok`. Riêng thả nhầm SÀN (`soatThaNhamSan`) dừng cả lượt trước mọi việc.
- **Khuôn sheet `TikTok Shop` có hai bản**: sổ thật 15 cột như Shopee mall; DEMO 13/9 17 cột (Ảnh, Ghi Chú). Đường ghi chỉ nhận khuôn 15 cột
  (DEMO dừng `SAI_HOP_DONG`). Nút 3 tìm TỪNG cột theo nội dung tiêu đề dòng 2, không gõ cứng chữ cái (`TaoThangMoi.boCucTikTokShop`,
  YC-56 BA 16/9); thiếu tiêu đề cần → `KHUON_TIKTOK_LA`, chưa ghi gì.
- **Không đổi tiêu đề cột B của Mapping `Tên trên Shopee`** (P-11): mã gõ cứng, đổi là mọi lượt Shopee dừng `SAI_HOP_DONG`. Dòng TikTok nằm
  thẳng trong `Mapping_san_pham` với Gian hàng = `TikTok Shop` (D-89).
- Nhật ký TikTok riêng: `Cấu hình\nhật ký\LOG_<giờ>_TIKTOK.txt` (dòng RUN riêng, `gian TikTok Shop`).

### 6.6. Chạy trên macOS (Đợt 5)

- **Lõi không phải sửa gì.** `src/*.gs` không gọi API nào của Node; `node/*.js` chạy thật chỉ dính Windows ở lớp vỏ. Cái phải viết mới là **bốn nút**.
- **`mac/`**: bốn `.command` mỏng + ruột chung `keodon-mac.sh` (POSIX sh) + `cai-dat-mac.js`.
  Nút 3 và nút 4 chỉ tìm cấu hình / tìm mã / tìm Node rồi gọi đúng script Node của tool và **dịch mã thoát ra câu tiếng Việt y như bản Windows**
  (nút 4: 0 · 1 · 2; nút 3: 0 · 1 · 3 · 4 · 5 · 6). Lệch một mã là người vận hành đọc sai việc phải làm.
- **Nút 1 và nút 2 viết bằng Node, không bằng shell** (`mac/cai-dat-mac.js`): tải mã từ GitHub, sao lưu `_ban_cu_*` (giữ 3 bản), chép đè đúng
  `src`/`node`/`package.json`, `npm install` chỉ khi danh sách thư viện đổi, `/lui` chép ngược bản **cũ hơn** bản đang chạy (hết bản → mã 11).
  Bản Windows vẫn giữ nguyên PowerShell của nó — **không đụng vào mã đang chạy production**. Gộp hai đường thành một (`node/cap-nhat.js` dùng chung)
  là việc của đợt sau, khi bản Mac đã chạy thật.
- **KHÔNG kèm Node xách tay cho Mac**: bản chính thức có hai kiến trúc (arm64/x64) và tải về vẫn dính Gatekeeper → máy Mac cài Node một lần từ nodejs.org;
  nút 1 in sẵn ba bước khi thiếu.
- **Ba bẫy riêng của macOS, đã vá và có test:**
  1. **Quyền thực thi trong zip** — JSZip mặc định không ghi quyền Unix, giải nén ra là `.command` mất bit `x` và bấm đúp không chạy.
     `nenZip` bản Mac đặt `platform: 'UNIX'` + `unixPermissions` 0755 cho `.command`/`.sh`, 0644 cho phần còn lại (**DG-15**).
  2. **NFD/NFC** — macOS đọc tên thư mục ra dạng NFD, mã so chuỗi thô sẽ chấm thư mục ĐÚNG TÊN thành "thư mục lạ".
     `chay-thu.js` và `nguon-thu-muc.js` chuẩn hóa NFC cả hai phía (**MAC-11**).
  3. **Gatekeeper** — không né được bằng mã (muốn hết thì phải ký + notarize, $99/năm): hướng dẫn một trang chỉ đúng thao tác *chuột phải → Mở*.
- **Gói giao**: `npm run dong-goi-mac` → `04_BAN_GIAO/Tool_nhap_lieu_mac.zip` (lớp ngoài: 4 `.command` + `keodon-mac.sh` + `cai-dat-mac.js`
  + `1_THA_FILE_XUAT` + `Cấu hình`; hướng dẫn `.txt` bản Mac là UTF-8 **không BOM + LF**, khác bản Windows BOM+CRLF cho Notepad — **DG-14**).
- **Cả hai gói nay có NĂM thư mục thả** (4 gian Shopee + `TikTok Shop`) — trước đây user phải bấm nút 4 một lần mới thấy thư mục TikTok (**DG-10**).
- **Bộ test `test-mac`** chạy được ngay trên máy Windows nhờ `sh` của Git Bash: nó chạy THẬT bốn nút với một `node` giả, đọc màn hình và mã thoát.
  Máy không có `sh` thì bộ test nói "BỎ QUA", không giả vờ đạt.

### 6.7. Gian `TikTắk_Shopee` (2.10.0, chủ dự án mở từ sổ T12 ngày 3/12/2026)

- **Gian Shopee thứ năm, bố cục y hệt bốn gian cũ** (15 cột, Mã hàng M). Mã `SP_TIKTAK`, tên hiển thị = tên sheet = tên thư mục thả =
  `TikTắk_Shopee` (NFC — chữ `ắ` gõ trên Mac có thể ra NFD, mọi chỗ so tên đều qua `chuanHoaChuoi`). Dòng Mapping mới mang gian `TikTắk_Shopee`.
- **TÙY CHỌN (`tuyChon: true` trong `CaiDat.gs`)**: sổ tháng chưa có sheet đó (T8…T11, DEMO T9) vẫn chạy bốn gian kia — hợp đồng sổ
  (`kiemHopDongFileThang_`) chỉ đòi sheet của gian tùy chọn khi lượt đó GHI vào nó; thả file gian mới vào sổ thiếu sheet → `SAI_HOP_DONG`
  trước lệnh ghi đầu. Nút 3 coi sheet là gian hàng nếu sổ có (`SHEET_GIAN_HANG_TUY_CHON`, `dsGianHang`), không có thì im lặng bỏ qua.
- **Thư mục thả**: bản mẫu khai `thu_muc_gian_hang.SP_TIKTAK`, nút 2 tự gộp khóa con thiếu vào cấu hình máy. Máy chưa gộp thì
  `NguonThuMucTheoShop.tenCua` lấy TÊN SHEET của gian tùy chọn làm tên thư mục (không mọc thư mục `SP_TIKTAK`).
- **`Tổng xuất` đọc bố cục theo TIÊU ĐỀ dòng 3** (`boCucTongXuat`): cột `Tiền xuất` = cột đầu từ O có chữ "Tiền xuất", cột sàn = I tới
  ngay trước nó. Sổ T12 thật chèn tay cột O "TikTak SP" → `Tiền xuất` sang P; 2.9.1 gõ cứng O nên sẽ ghi đè cột TikTak bằng H×G (TK-11
  đối chứng âm). Tiêu đề không chứa tên sheet thì tra `BI_DANH_TIEU_DE_TX` (`TikTak SP` ↔ `TikTắk_Shopee`). H = SUM(I:<cột sàn cuối>) —
  sổ T12 tay còn `SUM(I:N)` (bỏ sót TikTắk khi trừ tồn), nút 3 tháng sau tự ghi đúng.

---

## 7. Bốn nút bấm

`bat/` trong kho mã là **bản gốc**. `03_VAN_HANH/` trên máy chủ dự án là một bản cài đặt như mọi máy
khác, đồng bộ bằng `node node/dong-goi.js --dong-bo-van-hanh`. Đừng sửa `03_VAN_HANH/` rồi mong nó tự về
kho: chiều đi là `bat/` → `03_VAN_HANH/`, và `DG-06` bắt mọi khác biệt dù chỉ một byte.

| Nút | Việc |
|---|---|
| `1_CAI_DAT_LAN_DAU.bat` | 6 bước kiểm: Node, mã nguồn, thư viện, cấu hình, gọi thử Web App, kết luận |
| `2_CAP_NHAT.bat` | tải bản mã mới nhất từ GitHub. **Không bao giờ ghi đè `CAU_HINH_VAN_HANH.json`** — chỉ THÊM khóa còn thiếu. Sao lưu bản đang chạy vào `Cấu hình\_ban_cu_<yyyyMMdd_HHmm>` (giữ 3) và in đường lùi. `2_CAP_NHAT.bat /lui` chép ngược bản sao lưu gần nhất CŨ HƠN bản đang chạy (bấm lại là lùi thêm một bản; hết bản cũ hơn → mã 11), không đụng cấu hình (N-45) |
| `3_TAO_FILE_THANG_MOI.bat` | hỏi 7 trường. Chế độ 1: chuyển sổ trên Google (`taoThangMoi`), đủ mọi phép K (K-1…K-13 từ 2.8.3) mới khai `link_thang`. Chế độ 2: chỉ khai `link_thang`, không gọi mạng. File `.bat` chỉ tìm cấu hình/mã/Node rồi gọi `node/nut-3-thang-moi.js` |
| `4_CHAY_TOOL.bat` | nút dùng hằng ngày |

Nút 2 không tự ghi đè chính nó — Windows khóa file `.bat` đang chạy. Nó in một dòng nhắc thay vì chép. Hệ quả: sửa
`2_CAP_NHAT.bat` (như `/lui` ở 2.7.0) chỉ tới máy nào nhận **gói giao mới** hoặc được chép tay file đó; máy đã cài vẫn
chạy nút 2 cũ và in "Nut cap nhat co ban moi" mỗi lần cập nhật.

**Trên máy chủ dự án, nút 2 trong `03_VAN_HANH` cập nhật THẲNG vào kho mã** (`..\02_CODE\keodon-apps-script`, vì
`Cấu hình\keodon-apps-script` không tồn tại). Kho đang có bản mới hơn GitHub thì nó chỉ báo "đang là bản mới nhất";
nhưng nếu kho đang ở nhánh phụ với `version` CŨ HƠN `main` trên GitHub, bấm nút 2 ở đó là mã GitHub đè lên kho.

Gói giao user (`npm run dong-goi`) mang bốn nút, thư mục thả file, cấu hình **đầy đủ giá trị thật**, bản
Node xách tay và một trang hướng dẫn. Không mang `src/` và `node/`: mã tới máy user bằng **một đường duy
nhất** là nút 2, nên không thể có chuyện máy này một bản, máy kia một bản.

---

## 8. Trước khi push

1. `npm run test-tat-ca` → 0 hỏng. Không sửa test để cho qua.
2. Sửa `src/*.gs` → `npm run dau-van-tay -- --ghi`.
3. Tăng `version` trong `package.json` (nút 2 chỉ tải khi số lớn hơn) và `PHIEN_BAN` trong **cả hai** vỏ cho bằng nó
   (T-DT-23 canh). Từ 2.7.0 cửa phiên bản là **khoảng tương thích** (YC-42): máy chặn khi Web App dưới
   `WEB_APP_TOI_THIEU`, Google chặn khi máy dưới `MAY_TOI_THIEU`; khác bản trong khoảng thì chỉ nhắc một dòng. Hai mốc
   **chỉ nâng khi đổi giao thức** (thêm/đổi trường trong thân POST, đổi tên hành động) và phải nêu trong báo cáo — nâng
   mốc là quay lại cảnh "Deploy và nút 2 phải sát nhau". Máy tới 2.6.1 còn cửa BẰNG tuyệt đối: Google trả `phienBan` =
   đúng bản máy đó gửi (nếu còn trong khoảng) để nó không tự chặn, máy mới gửi `phienBanMongDoi` = bản Google cửa cũ báo
   (`banGuiDi`). Đừng gỡ hai lớp tương thích đó chừng nào còn máy/Google tới 2.6.1 (T-WA-33 dựng đúng hai ca này).
4. Đổi `.gs` thì nêu rõ trong `BAO_CAO_DEV.md` để chủ dự án dán lại và Deploy **trước khi** user bấm nút 2.
   Đổi `2_CAP_NHAT.bat` thì máy đã cài sẽ in "Nut cap nhat co ban moi" mỗi lần bấm nút 2 (nó không tự ghi đè chính nó) —
   nêu rõ trong báo cáo, vì user sẽ thấy dòng đó.
5. Kho này **công khai**. Không link `/exec`, không chuỗi bí mật, không link file tháng, không số liệu
   thật của shop. `INV-7` quét mỗi lượt chạy test, nhưng đừng dựa vào nó thay cho việc tự nhìn lại.
