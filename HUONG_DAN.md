# Trang web Gia Phả — dữ liệu từ file Excel trên Google Drive

Trang web tĩnh (chỉ HTML/CSS/JS, không cần máy chủ riêng). Dữ liệu nằm trong **một file Excel (.xlsx) trên Google Drive**; mỗi khi ai đó sửa file, người xem chỉ cần tải lại trang (hoặc bấm **↻ Cập nhật**) là thấy dữ liệu mới.

Trang cũng đọc được Google Trang tính (Google Sheets), xem mục *Cách 2* ở cuối.

## 1. Tạo bảng tính

Dùng file Excel mẫu: `gia-pha-mau-10-doi.xlsx` (313 người, 10 đời, 4 chi, gốc là cụ tổ mẫu — tên hư cấu) hoặc file nhỏ `mau-nhap-lieu-gia-pha.xlsx` (30 người):

- Trang tính **GiaPha** chứa dữ liệu mẫu: xoá đi rồi nhập dữ liệu dòng họ. Rê chuột vào ô tiêu đề để xem giải thích từng cột; cột Giới tính có danh sách chọn; ID trùng được tô đỏ, ID Cha/Mẹ không tồn tại được tô cam.
- Trang tính **HuongDan** tóm tắt cách nhập.
- Mọi ô đã để dạng văn bản nên `12/3`, `1920`, `khoảng 1900` không bị Excel tự đổi thành ngày tháng.

| Cột | Bắt buộc | Ý nghĩa |
|---|---|---|
| **ID** | ✔ | Mã riêng của mỗi người (1, 2, 3… hoặc A01…). Không được trùng. |
| **Họ tên** | ✔ | |
| Tên khác | | Tên tự, tên hiệu, tên thường gọi |
| Giới tính | | `Nam` / `Nữ` |
| Đời | | Đời thứ mấy. Để trống thì tự tính theo cha mẹ. |
| Chi | | `Chi 1`, `Chi 2`… (ghi `1` cũng được). Chỉ cần ghi cho người đứng đầu chi, con cháu tự thuộc chi của cha/mẹ. |
| ID Cha, ID Mẹ | | ID của cha, mẹ (để trống nếu không rõ / là dâu, rể) |
| ID Vợ/Chồng | | ID vợ/chồng. Nhiều vợ ghi `8;9`. Chỉ cần ghi ở một phía. |
| Thứ tự con | | 1, 2, 3… để sắp xếp anh chị em (mặc định theo năm sinh) |
| Năm sinh, Năm mất | | Ghi tự do: `1920`, `khoảng 1900`, `12/05/1950` |
| Ngày giỗ (âm lịch) | | Dạng `ngày/tháng`, ví dụ `12/3` — dùng cho tab *Ngày giỗ* |
| Nơi sinh, Nơi an táng, Nghề nghiệp / Chức vụ, Ghi chú | | |
| Ảnh | | Link ảnh. Ảnh trên Google Drive phải chia sẻ *Bất kỳ ai có đường liên kết*. |

Thứ tự cột tuỳ ý; tên cột không phân biệt hoa thường/dấu.

**Cách trang hiểu quan hệ:** người có cha/mẹ trong bảng là người trong họ và được vẽ thành nhánh. Người không có cha mẹ nhưng có vợ/chồng là người trong họ thì được coi là dâu/rể và hiện cạnh người đó. Cặp thuỷ tổ (cả hai không có cha mẹ) thì người chồng làm gốc. Nếu gốc là **cụ tổ mẫu** (không rõ cụ ông) thì chỉ nhập cụ bà, các con ghi ID cụ bà vào cột ID Mẹ. **Con trai là cành** (nối dõi, có nhánh tiếp), **con gái là lá** (điểm cuối của nhánh, ghi tên chồng bằng chữ); con của con gái vẫn lưu trong bảng tính và xem được ở bảng chi tiết của người mẹ, nhưng không vẽ thành nhánh. Vợ đứng cạnh chồng, không vẽ thành lá. Bà tổ ở gốc vẫn là cành.

## 2. Đưa file Excel lên Google Drive và chia sẻ

1. Google Drive → **Mới → Tải tệp lên** → chọn file Excel.
2. Bấm chuột phải vào file → **Chia sẻ** → *Quyền truy cập chung* → **Bất kỳ ai có đường liên kết** → vai trò **Người xem** → **Sao chép đường liên kết**.
3. Người phụ trách gia phả được thêm quyền **Người chỉnh sửa** để sửa file.

Sửa dữ liệu: mở file ngay trên Google Drive (Google sẽ mở bằng giao diện Trang tính, file vẫn giữ dạng .xlsx và tự lưu), hoặc sửa trên máy rồi dùng **Quản lý phiên bản → Tải phiên bản mới lên** để giữ nguyên link. *Đừng* xoá rồi tải file mới, vì link sẽ đổi.

## 3. Tạo API key của Google (miễn phí, làm một lần)

Trình duyệt không cho trang web tải thẳng file từ Google Drive, nên phải đi qua Google Drive API bằng một API key:

1. Vào https://console.cloud.google.com → đăng nhập → tạo **Dự án mới** (đặt tên tuỳ ý, ví dụ `gia-pha`).
2. Menu **API và dịch vụ → Thư viện** → tìm **Google Drive API** → **Bật**.
3. **API và dịch vụ → Thông tin xác thực → Tạo thông tin xác thực → Khoá API** → sao chép khoá.
4. Nên bấm vào khoá vừa tạo để **giới hạn**:
   - *Hạn chế API*: chỉ chọn **Google Drive API**.
   - *Hạn chế ứng dụng*: **Trang web (HTTP referrer)**, thêm địa chỉ trang gia phả, ví dụ `https://giapha-ho-cua-ban.netlify.app/*` (và `http://localhost:8080/*` nếu muốn thử trên máy).

API key nằm công khai trong mã trang, nhưng với các giới hạn trên nó chỉ đọc được những file *đã chia sẻ công khai*, và chỉ từ trang web của bạn. Không mất phí với lượng truy cập của một trang gia phả.

## 4. Cấu hình

Mở `config.js`:

```js
excelUrl: "https://drive.google.com/file/d/1AbCdEf.../view?usp=sharing",  // link vừa sao chép
googleApiKey: "AIza...",                                                // khoá API
tenTrangTinh: "",        // để trống: tự tìm trang tính có cột ID và Họ tên
```

và sửa `tenDongHo`, `moTa`. Xong.

**Không muốn tạo API key?** Đặt file Excel cùng thư mục với trang web rồi ghi `excelUrl: "du-lieu.xlsx"`. Khi đó mỗi lần sửa dữ liệu phải tải file mới lên nơi lưu trang web.

**Cách 2 — Google Trang tính:** mở file trên Drive → **Tệp → Lưu dưới dạng Google Trang tính** → **Tệp → Chia sẻ → Xuất bản lên web** → trang tính `GiaPha`, định dạng **.csv** → sao chép link vào `sheetUrl` và để trống `excelUrl`. Cách này không cần API key, nhưng Google cập nhật bản xuất bản chậm khoảng 5 phút.

## 5. Xem thử trên máy

Mở thẳng `index.html` bằng trình duyệt là chạy được (riêng cách đặt file Excel cùng thư mục thì phải chạy máy chủ nhỏ):

```
python -m http.server 8080
```

rồi mở http://localhost:8080

## 6. Đưa lên mạng (miễn phí)

Tải cả thư mục lên một trong các dịch vụ: **GitHub Pages**, **Netlify** (kéo thả thư mục vào app.netlify.com/drop) hoặc **Cloudflare Pages**. Các file cần đưa lên: `index.html`, `config.js`, `manifest.webmanifest`, `icon.svg`, thư mục `css/`, `js/`.

Sau mỗi lần sửa code (không phải dữ liệu), tăng số `?v=` trong `index.html` để trình duyệt của người xem lấy bản mới.

## Tính năng

- Cây phả hệ có 2 kiểu xem:
  - **Danh sách** (mặc định trên điện thoại): mỗi người một dòng, thụt lề theo đời, bấm mũi tên để mở/thu nhánh.
  - **Sơ đồ** (mặc định trên máy tính): kéo để di chuyển, cuộn chuột/chụm 2 ngón để phóng to, nút −/+ dưới mỗi người để thu gọn/mở nhánh.
- Ô **lọc theo chi**: chỉ xem cây, danh sách theo đời và ngày giỗ của một chi.
- Trên điện thoại: thanh chuyển trang ở dưới đáy, bảng chi tiết mở toàn màn hình và đóng bằng nút Back; mặc định mở sẵn 3 đời đầu.
- Có thể **thêm vào màn hình chính** (Chrome: menu ⋮ → *Thêm vào màn hình chính*; iPhone Safari: nút Chia sẻ → *Thêm vào MH chính*) để mở như một ứng dụng.
- Tìm kiếm tên (gõ không dấu cũng được), bấm vào người để xem chi tiết, cha mẹ, vợ chồng, con, anh chị em.
- Tab **Theo đời** và **Ngày giỗ** (xếp theo tháng âm lịch).
- Link chia sẻ thẳng tới một người: `.../index.html#p=ID`.
- Đọc file Excel trên Google Drive (hoặc Google Trang tính), luôn lấy bản mới nhất.
- Lưu bản dữ liệu gần nhất trong trình duyệt, vẫn xem được khi mất mạng.
- Góc dưới hiện **⚠ lưu ý về dữ liệu** khi bảng tính có lỗi (ID trùng, ID cha không tồn tại…).
