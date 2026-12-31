# Kéo đơn Shopee và TikTok Shop lên Google Sheet — hướng dẫn một trang

> **GÓI NÀY CHỨA KHÓA GHI VÀO GOOGLE SHEET: KHÔNG ĐĂNG CÔNG KHAI, KHÔNG GỬI CHO NGƯỜI NGOÀI.**
> Ai có thư mục này là ghi thẳng được vào sổ tiền của shop. Chỉ chép qua kênh nội bộ, không đính kèm email,
> không để trên OneDrive, Google Drive hay Dropbox dùng chung.

Bạn không phải hiểu tool. Bạn chỉ cần thả file đúng chỗ rồi bấm một nút.

---

## Thư mục này có đúng sáu thứ: hai thư mục và bốn nút

| Bấm vào đâu | Để làm gì |
|---|---|
| **`1_THA_FILE_XUAT\`** | Chỗ thả file xuất của sàn. Bên trong có **sáu** thư mục gian hàng: năm gian Shopee (từ bản 2.10.0 thêm `TikTắk_Shopee`) và `TikTok Shop` (máy cài từ gói cũ: thư mục mới tự hiện ra sau lần bấm `2_CAP_NHAT.bat` rồi `4_CHAY_TOOL.bat` đầu tiên của bản mới) |
| **`Cấu hình\`** | Ruột của tool. **Bình thường không phải mở.** Cài đặt, mã và nhật ký nằm trong đó |
| **Bốn file `.bat`** | Bốn cái nút. Bấm đúp là chạy |

| Nút | Khi nào bấm |
|---|---|
| **`1_CAI_DAT_LAN_DAU.bat`** | Đúng **một lần**, lúc mới giải nén lên máy |
| **`2_CAP_NHAT.bat`** | Khi người phụ trách **báo có bản mới**. Không ai báo thì không cần bấm |
| **`3_TAO_FILE_THANG_MOI.bat`** | **Đầu tháng**, khi có sổ của tháng mới |
| **`4_CHAY_TOOL.bat`** | **Mỗi ngày**. Đây là nút bạn dùng |

---

## Lần đầu trên máy mới

> **Có hai gói: một cho máy Windows, một cho MacBook.** Gói Windows là bốn nút `.bat`, gói Mac (`Tool_nhap_lieu_mac.zip`) là bốn nút `.command` — **cả hai đều kèm sẵn Node, không phải cài gì**. Máy Mac chỉ khác đúng một thao tác lần đầu (mục *MacBook: khác Windows đúng một chỗ* ngay dưới). Việc hằng ngày của hai bản giống hệt nhau. Bản bấm nút ngay trong Google Sheet vẫn nằm trong kế hoạch.

1. Giải nén gói ra một thư mục trên máy, ví dụ `Desktop`.
2. Bấm đúp **`1_CAI_DAT_LAN_DAU.bat`**. Nó tự kiểm sáu bước và báo bằng tiếng Việt.
3. Thấy dòng **`[6/6] SAN SANG.`** là xong.

**Bạn không phải điền gì cả.** Gói đã có sẵn link Google Sheet, chuỗi bí mật và link sổ của các tháng.

Lần đầu chạy, nút này **tự tải mã của tool từ trên mạng về** nên hơi lâu một chút. Cứ để nó chạy.

### MacBook: khác Windows đúng một chỗ

Gói cho Mac tên **`Tool_nhap_lieu_mac.zip`**, bốn nút đuôi **`.command`** (bấm đúp y như `.bat`). **Không phải cài Node** — gói đã kèm sẵn.

1. **Lần đầu bấm nút, macOS chặn** vì file tải từ Internet: hiện câu *"không thể mở vì không rõ nhà phát triển"*.
   Cách mở: **chuột phải vào `1_CAI_DAT_LAN_DAU.command` → Mở → Mở**. Chỉ làm một lần: chính nút đó tự gỡ cờ chặn cho cả gói, ba nút còn lại bấm đúp chạy thẳng.
   (Không thấy chữ *Mở* thì vào **Cài đặt hệ thống → Quyền riêng tư & Bảo mật**, kéo xuống cuối, bấm **Vẫn mở**.)
2. **Lần đầu tool đọc thư mục thả file**, macOS hỏi xin quyền vào Desktop/Documents — bấm **Cho phép**, không thì tool không thấy file bạn vừa thả.

Sau đó mọi thứ y hệt bản Windows: thả file vào đúng thư mục gian hàng rồi bấm đúp **`4_CHAY_TOOL.command`**.

> **MacBook đời cũ chạy chip Intel** (máy trước 2020): gói kèm sẵn Node cho máy Apple Silicon thôi, nên máy Intel sẽ thấy nút 1 in ba bước cài Node từ <https://nodejs.org> (chọn bản **LTS**, file `.pkg`). Cài xong bấm lại nút 1 là chạy tiếp bình thường.

---

## Shopee — mỗi ngày, ba bước

1. Trên Kênh Người Bán Shopee, vào **Đơn hàng → Chờ lấy hàng**, bấm **Xuất**, tải file về.
2. Thả file vừa tải vào `1_THA_FILE_XUAT\` rồi vào **đúng thư mục gian hàng**. Tên thư mục **giống hệt tên sheet trên Google**:

   `Shopee mall`   ·   `Offood`   ·   `Importmart`   ·   `Babyiu`   ·   `TikTắk_Shopee`

   Gian **`TikTắk_Shopee`** (từ bản 2.10.0) xuất file y như bốn gian kia, thả vào thư mục cùng tên. Sổ tháng nào chưa có sheet `TikTắk_Shopee` mà thả file vào đó thì tool **dừng, chưa ghi gì** và báo thiếu sheet. Lần đầu chạy gian này, mọi tên hàng đều tô vàng vì Mapping chưa có dòng nào của gian `TikTắk_Shopee` — điền Mapping như các gian khác.

3. Bấm đúp **`4_CHAY_TOOL.bat`**. Đợi vài giây rồi đọc dòng tổng kết.

Chạy xong, **tool tự chuyển file vừa đọc vào `1_THA_FILE_XUAT\<gian hàng>\đã xử lý\`**. Bạn không phải dọn tay.

> **Thả nhầm thư mục là đơn ghi nhầm sổ.** File xuất của Shopee không có cột nào cho biết đơn thuộc gian hàng nào. Tool đối chiếu tên hàng với bảng Mapping, thấy file giống hẳn gian khác thì **dừng và không ghi** — nhưng nhìn kỹ tên thư mục trước khi thả vẫn là cách chắc nhất.

Bấm lại `4_CHAY_TOOL.bat` bao nhiêu lần cũng được. Đơn đã ghi sẽ bị bỏ qua, **không bao giờ ghi trùng**.

---

## TikTok Shop — mỗi ngày, hai bước

1. Trên TikTok Seller Center, vào **Tài chính → Giao dịch → tab đơn hàng chưa quyết toán**, bấm **Xuất**, chọn khoảng **từ ngày 1 của tháng đến hôm nay**, tải file về. File tên bắt đầu bằng `onhold_...` (file xuất trước 18/12/2026 tên `Onhold-unsettled-orders...` — tool đọc được cả hai)
2. Thả file vào `1_THA_FILE_XUAT\TikTok Shop\` rồi bấm đúp **`4_CHAY_TOOL.bat`** như mọi ngày. Một lượt chạy làm cả Shopee lẫn TikTok.

Lấy khoảng thời gian rộng không sao: đơn đã ghi rồi tool tự bỏ qua, **không bao giờ ghi trùng**. Lấy hẹp quá mới là sót đơn.

Chọn định dạng **Excel (.xlsx)** khi xuất — file CSV tool không đọc. **Đừng mở file rồi lưu lại bằng Excel**: Excel đổi mã đơn 18 chữ số thành số, tool sẽ dừng, không ghi.

> ### 🔴 TikTok phải chạy hằng ngày, không được để cách quá 2 ngày
> Shop này đang ở chu kỳ quyết toán nhanh (3 ngày). **Đơn nào TikTok trả tiền xong là rời khỏi tab đó và không xuất lại được nữa** — để lâu là mất đơn khỏi sổ, không có cách nào lấy lại ở bản này.
> Số đo thật ngày 15/9: file xuất cho khoảng 01/09–15/09 chỉ còn **130 dòng**, đơn cũ nhất là 03/09; các ngày 06, 07, 08 mỗi ngày chỉ còn 2 đơn, trong khi ngày 14 và 15 còn gần đủ. Đơn cứ rụng dần như vậy.
> Nếu lỡ nghỉ dài ngày, **báo người phụ trách ngay**, đừng tự chạy rồi coi như xong.

**Cột `Ngày` là ngày bạn bấm nút**, đúng như bên Shopee — không phải ngày khách đặt. Chạy đều mỗi ngày thì hai thứ đó gần như trùng nhau.

### Ba thứ tool tự làm với đơn TikTok, không cần bạn động tay

- **Một đơn nổ thành nhiều dòng.** Một đơn gấu bông = con gấu + áo + túi quà + thiệp. Tool tự tách đúng số dòng và gộp ô tiền cho cả cụm, giống hệt đơn combo bên Shopee.
- **Đơn hủy / hoàn / chưa chốt tiền vẫn được ghi, nhưng TÔ VÀNG.** Tool đẩy lên đủ đơn đủ số như báo cáo rồi tô vàng dòng đó và ghi lý do vào cột `Note` ("SOÁT TAY: …") — ví dụ đơn hủy, đơn đã hoàn tiền toàn bộ, đơn khách đang đòi trả hàng, đơn TikTok chưa tính phí. **Bạn soát mấy dòng vàng đó rồi sửa tay** (xóa dòng, sửa số lượng, sửa tiền). Chạy lại tool **không bao giờ sửa dòng đã ghi**, nên phần bạn chỉnh tay không bị đè.
- **Lấy đúng số tiền TikTok trả về.** Cột `Tổng Tiền SP` = cột **`Số tiền quyết toán ước tính`** trong file TikTok (đơn nhiều dòng thì cộng lại) — đúng con số bạn vẫn gõ tay. Ba cột `MGG Shop`, `Chi phí`, `Thuế` **để trống** như cách bạn vẫn nhập, nên `Doanh Thu` = `Tổng Tiền SP`. Tool không tự tính phí hay thuế. Vài đơn có thể chênh vài nghìn so với số trên màn hình đơn hàng của Seller Center (màn hình tách riêng phí SFR) — số trong file mới là số TikTok trả thật.

Tool ghi vào sheet **`TikTok Shop`**. **Không nhập tay vào sheet `Tiktok` đang ẩn**: `Lợi nhuận` cộng cả hai sheet, có số ở cả hai là doanh số bị cộng hai lần.

### Lượt chạy TikTok đầu tiên: hai điều cần biết

**Một — Mapping phải có dòng TikTok trước khi chạy.** TikTok dùng chung tab `Mapping_san_pham` với Shopee. Người phụ trách sẽ dán sẵn 14 dòng trước khi bàn giao; nếu mở sổ mà cột `Gian hàng` chưa có dòng nào ghi `TikTok Shop` thì **dừng lại, báo người phụ trách, đừng chạy**. Tool không bao giờ sửa dòng đã ghi, nên chạy lúc Mapping còn trống là các đơn đó nằm gộp một dòng vàng, điền Mapping sau cũng không cứu được, phải xóa tay rồi chạy lại.

**Hai — lượt đầu kéo cả đơn cũ về cùng một ngày.** File tài chính chứa mọi đơn chưa quyết toán của cả nửa tháng, nên lượt chạy đầu tiên khoảng **50 đơn** từ đầu tháng tới nay sẽ cùng mang ngày bạn bấm nút. Từ lượt thứ hai trở đi chỉ còn đơn mới nên không lặp lại nữa. Muốn cột `Ngày` của 50 đơn đó đúng ngày thật thì sửa tay một lần, hoặc bỏ qua vì tổng tiền không đổi.

### Lỗi hay gặp riêng của TikTok

| Cửa sổ đen báo | Làm gì |
|---|---|
| `SỐ DÒNG ĐỌC ĐƯỢC KHÔNG KHỚP Ô "TỔNG SỐ GIAO DỊCH"` | File tải về lỗi hoặc đã bị mở ra sửa. Tải lại file mới từ TikTok, **đừng mở ra chỉnh** |
| `… ĐƠN CẦN SOÁT TAY` | Không phải lỗi. Đơn hủy / hoàn / chưa chốt tiền đã được ghi và **tô vàng**; đọc cột `Note` rồi sửa tay mấy dòng đó |
| `BỎ QUA … ĐƠN KHÔNG PHẢI ĐƠN BÁN` | Giao dịch không phải đơn hàng (tiền quảng cáo, điều chỉnh…) — không có tên hàng nên không ghi được thành dòng |
| `KHÔNG CÓ FILE MỚI` | Chưa thả file, hoặc file lần trước đã sang `đã xử lý` |
| `TU_KIEM_LECH` | **Nhiều đơn** có các cột tiền không cộng ra đúng `Số tiền quyết toán ước tính` (TikTok có thể đã đổi cách ghi) — tool **không ghi đơn nào của file đó**. Gửi file cho người phụ trách. Chỉ lệch vài đơn thì tool vẫn ghi và tô vàng các đơn đó |
| `LỖI FILE … — KHÔNG ghi file này` | Một file TikTok đọc không được, **các file khác vẫn đã ghi**. File lỗi nằm nguyên trong thư mục — gửi file đó cho người phụ trách |
| `TikTok đổi tên cột … tool TỰ NHẬN` | Không phải lỗi, tool vẫn ghi. Chụp màn hình báo người phụ trách khi tiện |
| `THẢ NHẦM SÀN` | Báo cáo TikTok nằm trong thư mục gian Shopee, hoặc file Shopee nằm trong thư mục `TikTok Shop`. Chuyển file về đúng chỗ rồi bấm lại. Tool chưa ghi gì |
| `LỖI TIKTOK SHOP: …` | Phần TikTok không xong nhưng **bốn gian Shopee vẫn chạy bình thường**. Đọc câu sau dấu hai chấm; file TikTok nằm nguyên trong thư mục để bấm lại |
| `THIẾU … cột bắt buộc` | TikTok đổi tên cột trong file xuất. Báo người phụ trách, đừng tự sửa |
| `mã đơn đã bị đổi thành SỐ` | File TikTok đã bị mở rồi lưu bằng Excel. Xuất lại từ TikTok, thả thẳng vào thư mục |
| `bản này KHÔNG dùng file này` / `CHƯA dùng báo cáo "Đã quyết toán"` | Bạn thả nhầm file khác (`Tất cả đơn hàng...` hoặc `income_...`). Tool không ghi gì từ file đó — rút ra khỏi thư mục |

## Đầu tháng: tạo sổ của tháng mới

**Trước khi bấm nút:** mở sổ của tháng trước trên Google, vào **File → Tạo bản sao**, đặt tên theo mẫu `THÁNG-10-2026-KINH-DOANH`, rồi mở bản sao đó ra và copy link trên thanh địa chỉ.

Bấm đúp **`3_TAO_FILE_THANG_MOI.bat`**. Nó hỏi đúng bảy câu:

```
[1/7] Thang truoc (1-12):
[2/7] Nam truoc (vd 2026):
[3/7] Link file Google Sheet thang truoc:
[4/7] Thang moi (1-12):
[5/7] Nam moi (vd 2026):
[6/7] Link file Google Sheet thang moi:
[7/7] Che do: 1 hoac 2
```

| Chế độ | Làm gì | Khi nào chọn |
|---|---|---|
| **1** | Chuyển sổ: mang tồn cuối tháng trước sang làm tồn đầu kỳ, đẩy cột `Lợi nhuận`, dọn đơn cũ ở các sheet gian hàng, `TikTok Shop` và `Chi Phí Hàng Ngày`, rồi ghi link | Sổ tháng mới **vừa tạo bản sao**, chưa ai gõ gì vào |
| **2** | **Chỉ khai link** tháng mới cho máy này, không đụng vào dữ liệu | Sổ tháng mới đã được làm xong ở máy khác, hoặc bạn chỉ cần đổi link |

- Gõ sai một câu thì nó báo câu nào sai rồi **hỏi lại từ đầu**. Sai ba lượt thì nó thoát, không đổi gì.
- Trước khi làm, nó in lại bảy giá trị và hỏi `Dung chua? (c/k)`. Gõ `c` mới làm, gõ `k` để nhập lại. Link không in ra màn hình, chỉ báo "hợp lệ".
- Chế độ 1 cần mạng và mất vài phút với sổ lớn — **đừng đóng cửa sổ**. Nó tự kiểm tám phép so trước khi báo xong. **Lệch một phép là dừng, không ghi link.**
- Xong thì cửa sổ in `DA GHI link thang …`. Từ ngày đầu tháng đó, `4_CHAY_TOOL.bat` ghi đơn vào sổ mới.
- Chế độ 1 báo `KHÔNG TẠO ĐƯỢC THÁNG … [DA_KHOI_TAO]` nghĩa là sổ đó đã được chuyển xong từ trước (ở máy khác, hoặc lượt trước mạng rớt): bấm lại, chọn **chế độ 2**. Báo `[SAI_THANG_FILE]` thì đổi tên bản sao cho đúng tháng rồi chạy lại **chế độ 1**.

---

## Nhìn gì sau khi chạy

- **Dòng vàng** ở sheet gian hàng nghĩa là tool chưa biết mặt hàng đó là mã nào. Đọc cột **`Note`** ở ngoài cùng bên phải để biết lý do.
- Sang tab **`Mapping_san_pham`**, tìm dòng vàng, điền **Tên viết tắt** (đúng chữ đang dùng ở cột D của `Tổng tồn kho`), điền **Hệ số** nếu một lần bán bằng nhiều đơn vị kho, rồi gõ **CÓ** ở cột **Xác nhận**. Lần chạy sau dòng đó tự trắng lại.
- Hàng mix vị, combo, hoặc có tặng kèm thì điền cột **Cấu phần** theo mẫu `Vani Hộp x 12; HỘP YG x 12`.

---

## Ba điều tool không bao giờ làm

- **Không sửa dòng đã có.** Chỉ thêm dòng mới ở cuối. Số bạn gõ tay không bị đụng tới.
- **Không đoán mã hàng.** Chưa chắc thì tô vàng cho người xem.
- **Không chuyển file đi khi chưa ghi xong.** Chạy hỏng giữa chừng thì file xuất vẫn nằm nguyên trong thư mục thả, bấm lại là chạy tiếp.

---

## Lưu ý bảo mật — đọc một lần

- **Thư mục `1_THA_FILE_XUAT`** chứa file xuất của sàn (Shopee và TikTok), trong đó có tên, số điện thoại và địa chỉ người mua. Không đồng bộ lên đám mây, không gửi ra ngoài.
- **Thư mục `Cấu hình`** có file `CAU_HINH_VAN_HANH.json` chứa **chuỗi bí mật** và **link sổ của mọi tháng**. Ai có hai thứ đó là ghi được vào sổ.
- Chụp màn hình gửi đi thì che kín dòng `chuoi_bi_mat`.

Bản thân tool **không đọc, không ghi, không gửi đi** một cột thông tin cá nhân nào của người mua.

---

## Khi thấy báo lỗi

Đọc dòng bắt đầu bằng `LỖI:` — trong đó luôn có câu chỉ việc phải làm. Hay gặp nhất:

| Cửa sổ đen báo | Làm gì |
|---|---|
| `KHÔNG CÓ FILE MỚI` | Không phải lỗi. Chưa thả file, thả sai thư mục, hoặc file lần trước đã sang `đã xử lý` |
| `FILE NÀY GIỐNG GIAN …, ĐANG THẢ VÀO …` | File bị thả nhầm thư mục gian hàng. Kéo file sang đúng thư mục rồi bấm lại. Tool chưa ghi gì |
| `CHƯA CÓ LINK FILE THÁNG …` | Sang tháng mới mà máy này chưa khai link. Bấm `3_TAO_FILE_THANG_MOI.bat` |
| `KHÔNG TẠO ĐƯỢC THÁNG …` (nút 3) | Link tháng **không** bị đổi. Đọc câu sau dấu `→` — nó nói đúng việc phải làm |
| `MA CUA TOOL TREN MAY NAY LA BAN CU` (nút 3) | Bấm `2_CAP_NHAT.bat` một lần rồi bấm lại nút 3 |
| `LỖI QUYỀN TRUY CẬP` | Sổ tháng chưa chia sẻ quyền **Chỉnh sửa** cho tài khoản chạy tool. Báo người phụ trách |
| `… KHÔNG CÒN CÔNG THỨC NÀO` | Một cột công thức trong sổ bị xóa sạch. Làm đúng câu nó chỉ, tool chưa ghi gì |
| `SỔ THÁNG KHÔNG ĐÚNG KHUÔN` | Sổ bị đổi tên cột hoặc mất sheet. Báo người phụ trách, đừng tự sửa |
| `… file .xlsx đang nằm ngay gốc thư mục thả` | Bạn quên vào thư mục gian hàng. Chuyển file vào một trong các thư mục gian hàng |
| `Không tìm thấy sheet "orders"` | File thả vào không phải file xuất đơn hàng của Shopee |
| `thiếu cột bắt buộc` | Shopee đổi tên cột. Báo người phụ trách, đừng tự sửa |

Vẫn không xong thì chụp màn hình cửa sổ đen, kèm file `LOG_*.txt` mới nhất trong `Cấu hình\nhật ký\`, gửi người phụ trách. **Che kín dòng `chuoi_bi_mat` nếu nó lọt vào ảnh.**

---

## Cập nhật tool

Khi người phụ trách báo có bản mới, bấm đúp **`2_CAP_NHAT.bat`** (máy Mac: **`2_CAP_NHAT.command`**), đợi vài giây, đọc dòng cuối.

| Cửa sổ đen báo | Nghĩa là |
|---|---|
| `DANG LA BAN MOI NHAT` | Không có gì mới. Làm tiếp như thường |
| `DA CAP NHAT XONG.  2.5.0  ->  2.6.1` | Xong rồi. Bấm `4_CHAY_TOOL.bat` làm việc như mọi ngày |
| Dòng bắt đầu bằng `LOI:` | Đọc câu ngay dưới nó. **Chưa có gì trên máy bị thay đổi**, vẫn chạy `4_CHAY_TOOL.bat` bình thường được |

Nút này **chỉ thay mã của tool**. Nó không đụng link, chuỗi bí mật hay thư mục `1_THA_FILE_XUAT`. Trước khi thay, nó cất bản đang chạy vào một thư mục tên `_ban_cu_...` trong `Cấu hình`, để lùi lại được.
