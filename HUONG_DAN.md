# Trang web Gia Phả — dữ liệu từ file Excel trên Google Drive

Trang web tĩnh (chỉ HTML/CSS/JS, không cần máy chủ riêng). Dữ liệu nằm trong **một file Excel (.xlsx) trên Google Drive**; mỗi khi ai đó sửa file, người xem chỉ cần tải lại trang (hoặc bấm **↻ Cập nhật**) là thấy dữ liệu mới.

Trang cũng đọc được Google Trang tính (Google Sheets), xem mục *Cách 2* ở cuối.

## 1. Nhập liệu: mỗi chi một trang, mỗi đời một khối

Dữ liệu nhập ở Google Sheets, file có các trang tính **Hướng dẫn** (mục lục, đếm số người, số dòng cần sửa), **Tổ**, **Chi Giáp**, **Chi Ất**, **Chi Bính**, **Chi Đinh**. Trong trang của mỗi chi, mỗi đời là một khối có dải tiêu đề màu, kèm các dòng trống **đã in sẵn mã**.

| Việc | Cách làm |
|---|---|
| Thêm con | Tới khối đúng đời, gõ tên vào dòng trống, chọn *Giới tính*, chọn cha ở cột **Con của** (danh sách chỉ gồm người đời trên cùng chi), ghi *Con thứ*. |
| Thêm vợ/chồng | Gõ tên vào dòng trống cùng khối đời, chọn người trong họ ở cột **Vợ/chồng của**, để trống *Con của*. |
| Ghi mẹ | Không cần. Chỉ khi cha có từ 2 vợ mới chọn **Con của bà**. |
| Con nuôi | Chọn `Có` hoặc `Con thừa tự`. *Con của* ghi cha nuôi. |
| Sửa | Sửa thẳng vào ô; không đổi **Mã** của người đã nhập (con cháu và ảnh gắn theo mã). |
| Xoá | Xoá nội dung từ *Họ tên* trở đi, giữ lại mã. |
| Sót người | Ghi vào dòng trống cuối khối (thứ tự dòng không quan trọng). Đừng cắt/dán đẩy người đã nhập xuống dòng khác, vì họ sẽ bị đổi sang mã khác. |
| Hết dòng trống | Khi còn 1 dòng trống: chọn **cả dòng** đó (bấm số dòng ở lề trái), chèn 1 dòng bên dưới, dán cả dòng vào, sửa mã thành số kế tiếp chưa dùng. |
| Trưởng họ | Trang tự tính theo dòng con trai đẻ lớn nhất, bắt đầu từ chi Giáp; ai không có con trai được ghi thì sang người em kế. Muốn chỉ định người khác ở đời nào thì ghi `Trưởng họ` ở đầu cột *Ghi chú* của người đó; các đời sau tính tiếp từ người ấy. |
| Trưởng họ hiện nay | Trang tính theo *Ngày giỗ* (hoặc *Năm mất*): là người kế ngay sau cụ trưởng họ gần nhất đã mất. Chỉ cần ghi cho cụ gần nhất, các đời trên coi như đã mất. Chưa cụ nào trong dòng trưởng có ngày giỗ thì trang chưa hiện. |
| Trưởng chi | Tính như trưởng họ, riêng trong từng chi; chỉ định người khác bằng cách ghi `Trưởng chi` ở đầu *Ghi chú*. Người đã là trưởng họ thì chỉ hiện nhãn Trưởng họ. |
| Người đã mất, không rõ năm | Ghi `không rõ` ở *Năm mất* để trang không tính là đang sống. |

- Thứ tự dòng trong khối không quan trọng, trang tự sắp theo cha và *Con thứ*.
- Mã gồm chữ của chi (G Giáp, A Ất, B Bính, D Đinh, T Tổ), đời, và hai số thứ tự: `G301` là chi Giáp, đời 3, số 01. Ảnh đặt tên theo mã: `G301.jpg`.
- Cột **Kiểm tra** hiện `✓ Đủ`, hoặc `⚠` kèm lời nhắc.
- Không đổi tên trang tính, tên ô tiêu đề; không ẩn dòng hay dùng bộ lọc. Thêm chi mới: thêm trang cùng cấu trúc và ghi tên trang vào `cacTrangTinh` trong `config.js`.
- Người quản trị dựng lại file (thêm dòng trống, sửa công thức) mà giữ nguyên dữ liệu và mã: tải Google Sheet về .xlsx rồi chạy `python tools/tao_file_nhap_lieu.py <file đang dùng> <file mới>`. File chứa dữ liệu thật (`nhap-lieu-*.xlsx`) không đưa lên kho công khai.

### Kiểu cũ: một trang, liên kết bằng ID

Trang vẫn đọc được bảng một trang kiểu cũ như sau.

Dùng file Excel mẫu `gia-pha-mau-10-doi.xlsx` (họ Đỗ Kim, 321 người, có 3 trường hợp con nuôi, 10 đời, 4 chi Giáp – Ất – Bính – Đinh, gốc là cụ tổ mẫu — tên hư cấu). Tải về từ https://dokimgiapha.github.io/gia-pha-mau-10-doi.xlsx nếu chưa có:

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
| Chi | | `Chi Giáp`, `Chi Ất`, `Chi Bính`, `Chi Đinh`… (hoặc `Chi 1`, `Chi 2`; ghi `1` cũng được). Chỉ cần ghi cho người đứng đầu chi, con cháu tự thuộc chi của cha/mẹ. Ô lọc chi xếp theo thứ tự thiên can: Giáp, Ất, Bính, Đinh, Mậu, Kỷ, Canh, Tân, Nhâm, Quý; sau đó đến Chi Trưởng, Chi Thứ, chi đánh số. |
| ID Cha, ID Mẹ | | ID của cha, mẹ (để trống nếu không rõ / là dâu, rể) |
| Con nuôi | | Để trống nếu là con đẻ. Ghi `Có` (hoặc `Con thừa tự`) nếu là con nuôi. Xem mục *Con nuôi* bên dưới. |
| ID Vợ/Chồng | | ID vợ/chồng. Nhiều vợ ghi `8;9`. Chỉ cần ghi ở một phía. |
| Thứ tự con | | 1, 2, 3… để sắp xếp anh chị em (mặc định theo năm sinh) |
| Năm sinh, Năm mất | | Ghi tự do: `1920`, `khoảng 1900`, `12/05/1950` |
| Ngày giỗ (âm lịch) | | Dạng `ngày/tháng`, ví dụ `12/3` — dùng cho tab *Ngày giỗ* |
| Nơi sinh, Nơi an táng, Nghề nghiệp / Chức vụ, Ghi chú | | |
| Ảnh | | Link ảnh trên Google Drive, hoặc tên file ảnh trong thư mục `anh/` của trang. Xem mục *Thêm ảnh* bên dưới. |

Thứ tự cột tuỳ ý; tên cột không phân biệt hoa thường/dấu.

**Cách trang hiểu quan hệ:** người có cha/mẹ trong bảng là người trong họ và được vẽ thành nhánh. Người không có cha mẹ nhưng có vợ/chồng là người trong họ thì được coi là dâu/rể và hiện cạnh người đó. Cặp thuỷ tổ (cả hai không có cha mẹ) thì người chồng làm gốc. Nếu gốc là **cụ tổ mẫu** (không rõ cụ ông) thì chỉ nhập cụ bà, các con ghi ID cụ bà vào cột ID Mẹ. **Con trai là cành** (nối dõi, có nhánh tiếp), **con gái là lá** (điểm cuối của nhánh, ghi tên chồng bằng chữ); con của con gái vẫn lưu trong bảng tính và xem được ở bảng chi tiết của người mẹ, nhưng không vẽ thành nhánh. Vợ đứng cạnh chồng, không vẽ thành lá. Bà tổ ở gốc vẫn là cành.

### Con nuôi

- Nhập con nuôi như con đẻ: cột **ID Cha / ID Mẹ** ghi **cha mẹ nuôi**, cột **Con nuôi** ghi `Có` (hoặc `Con thừa tự`, `x`, `Con nuôi` — đều được hiểu là con nuôi).
- **Con trai nuôi vẫn là cành**: nối dõi, có vợ con, con cháu bình thường. **Con gái nuôi là lá** như con gái đẻ.
- Trên cây: con nuôi có **màu tím** riêng: thẻ nền tím nhạt viền tím nét đứt, đường nối từ cha mẹ xuống là **nét đứt màu tím**, nhãn **Con nuôi** màu tím; kiểu danh sách: dòng nền tím, nhãn *con nuôi* cạnh tên. Bảng chi tiết ghi "Con nuôi ông …", mục cha mẹ ghi **Cha nuôi / Mẹ nuôi**, và chuỗi *Các đời trước* đánh dấu đời nào là con nuôi.
- **Cha mẹ đẻ, năm nhận nuôi, tên khai sinh** ghi ở cột *Ghi chú* (hoặc *Tên khác*). Mỗi người chỉ có một cặp ID Cha/ID Mẹ trên cây — là cha mẹ nuôi.
- **Con thừa tự** (nhận cháu ruột, thường là con anh em, làm con để giữ hương hỏa): ghi `Con thừa tự`, ID Cha/ID Mẹ là cha mẹ nhận thừa tự, ghi cha đẻ ở *Ghi chú*. Không nhập người đó hai lần.
- Dữ liệu mẫu có 3 ví dụ: Đỗ Kim Văn Phúc (ID 314, con nuôi ngoài họ, nối dõi tới đời 10), Đỗ Kim Đức Thịnh (ID 320, con thừa tự), Đỗ Thị Kim Liên (ID 321, con gái nuôi).

### Thêm ảnh

Có ảnh thì trang hiện ảnh thay cho hình người (vẫn có dấu nam/nữ nhỏ ở góc), trên cây, danh sách và bảng chi tiết. Nên dùng ảnh **vuông, chụp rõ mặt**, khoảng 400×400 điểm ảnh, dưới 300 KB (ảnh quá lớn làm trang tải chậm trên điện thoại). Có hai cách:

**Cách chính — thư mục ảnh đặt tên theo mã số (không cần dán link):**

1. Thư mục ảnh của dòng họ: https://drive.google.com/drive/folders/11IFxIuXpdv_orbd0uLA-f0OTiXDuTezE (đã ghi trong `config.js`, mục `anhThuMuc`). Thư mục phải chia sẻ **Bất kỳ ai có đường liên kết → Người xem**.
2. Đặt tên mỗi ảnh đúng **mã số (cột ID)** của người đó: `20.jpg`, `135.png`… Ghi thêm tên phía sau cũng được: `20 - Đỗ Thị Kim Thảo.jpg`.
3. Danh sách ảnh được cập nhật vào file `anh.json` của trang **30 phút một lần** (tự động, nhờ GitHub Actions). Muốn hiện ngay: vào kho trên GitHub → tab **Actions** → *Cập nhật ảnh từ Google Drive* → **Run workflow**.
4. Thay ảnh khác cho cùng một người: xoá ảnh cũ rồi tải ảnh mới cùng tên lên.

Ô **Ảnh** trong bảng tính, nếu có ghi, được ưu tiên hơn ảnh trong thư mục.

**Cách A — dán link từng ảnh trên Google Drive:**

1. Trên Google Drive tạo một thư mục, ví dụ `Ảnh gia phả`, rồi tải ảnh lên.
2. Bấm chuột phải vào **thư mục** → **Chia sẻ** → *Quyền truy cập chung* → **Bất kỳ ai có đường liên kết** → **Người xem**. Mọi ảnh trong thư mục được chia sẻ theo.
3. Bấm chuột phải vào từng **ảnh** → **Chia sẻ → Sao chép đường liên kết** (dạng `https://drive.google.com/file/d/1AbC.../view?usp=sharing`).
4. Dán link vào ô **Ảnh** của người đó trong bảng tính. Tải lại trang là thấy ảnh.

**Cách B — ảnh nằm cùng trang web (ảnh tải nhanh hơn):**

1. Vào kho https://github.com/dokimgiapha/dokimgiapha.github.io → mở thư mục `anh` → **Add file → Upload files** → kéo ảnh vào → **Commit changes**.
2. Đặt tên file **không dấu, không khoảng trắng**, ví dụ `do-kim-ba-quy.jpg`.
3. Trong bảng tính, ô **Ảnh** chỉ cần ghi tên file: `do-kim-ba-quy.jpg`.

Không dùng được: link Google Photos (photos.app.goo.gl), link Facebook/Zalo, ảnh dán thẳng vào ô bảng tính. Ảnh không hiện thì kiểm tra lại quyền chia sẻ, hoặc mở link ảnh trong cửa sổ ẩn danh xem có xem được không.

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
   - *Hạn chế ứng dụng*: **Trang web (HTTP referrer)**, thêm địa chỉ trang gia phả, ví dụ `https://dokimgiapha.github.io/*` (và `http://localhost:8080/*` nếu muốn thử trên máy).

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

## 5. Trang đã đưa lên mạng (GitHub Pages, miễn phí)

- Địa chỉ trang: **https://dokimgiapha.github.io/**
- Mã nguồn: kho công khai https://github.com/dokimgiapha/dokimgiapha.github.io (nhánh `main`, thư mục gốc). Ai cũng xem được mã nguồn, nên **không để dữ liệu thật trong kho** — dữ liệu thật nằm trong file Google Sheets (hoặc Excel) trên Google Drive.
- **Sửa dữ liệu** (thêm người, sửa năm sinh…): chỉ cần sửa file Excel trên Google Drive. Không phải đưa trang lên lại.
- **Sửa trang** (`config.js`, giao diện…): sửa file trong thư mục trên máy, tăng số `?v=` trong `index.html` (nếu đổi file `css/` hoặc `js/`, để trình duyệt người xem lấy bản mới), rồi chạy trong thư mục đó:

  ```
  git add -A
  git commit -m "Mô tả thay đổi"
  git push
  ```

  Khoảng 1 phút sau trang trên mạng được cập nhật. Có thể sửa thẳng `config.js` trên trang github.com của kho (bấm vào file → biểu tượng bút chì → **Commit changes**) mà không cần máy tính có git.
- Muốn đổi sang tên miền riêng (ví dụ `giaphahole.vn`): vào kho trên GitHub → **Settings → Pages → Custom domain**.

## 6. Xem thử trên máy

Mở thẳng `index.html` bằng trình duyệt là chạy được (riêng cách đặt file Excel cùng thư mục thì phải chạy máy chủ nhỏ):

```
python -m http.server 8080
```

rồi mở http://localhost:8080

Dữ liệu mẫu được dựng sẵn trong `js/du-lieu-mau.js`; trang tự hiện dữ liệu này khi `config.js` chưa có `excelUrl` hoặc `sheetUrl`.

## Tính năng

- Cây phả hệ có 2 kiểu xem:
  - **Danh sách** (mặc định trên điện thoại): mỗi người một dòng, thụt lề theo đời, bấm mũi tên để mở/thu nhánh.
  - **Sơ đồ** (mặc định trên máy tính): kéo để di chuyển, cuộn chuột/chụm 2 ngón để phóng to, nút −/+ dưới mỗi người để thu gọn/mở nhánh.
- Ô **lọc theo chi**: chỉ xem cây, danh sách theo đời và ngày giỗ của một chi.
- Trên điện thoại: thanh chuyển trang ở dưới đáy, bảng chi tiết mở toàn màn hình và đóng bằng nút Back; mặc định mở sẵn 3 đời đầu. Bấm số ở **Mở đến đời** để mở nhanh tới đời muốn xem, bấm tên chi ở dưới ô tìm để chỉ xem chi đó, bấm **Chú thích** để hiện hoặc ẩn bảng ý nghĩa màu và biểu tượng. Trang **Theo đời** có dãy số để nhảy thẳng tới một đời.
- Có thể **thêm vào màn hình chính** (Chrome: menu ⋮ → *Thêm vào màn hình chính*; iPhone Safari: nút Chia sẻ → *Thêm vào MH chính*) để mở như một ứng dụng.
- Phân biệt nam/nữ bằng hình người; con trai là cành, con gái là lá, vợ đứng cạnh chồng.
- Bảng chi tiết có mục **Các đời trước**: toàn bộ tổ tiên từ thuỷ tổ (tổ mẫu) xuống tới người đang xem; dâu/rể thì hiện các đời trước bên chồng/vợ.
- Tìm kiếm tên (gõ không dấu cũng được), bấm vào người để xem chi tiết, cha mẹ, vợ chồng, con, anh chị em.
- Tab **Theo đời** và **Ngày giỗ** (xếp theo tháng âm lịch).
- Link chia sẻ thẳng tới một người: `.../index.html#p=ID`.
- Đọc file Excel trên Google Drive (hoặc Google Trang tính), luôn lấy bản mới nhất.
- Lưu bản dữ liệu gần nhất trong trình duyệt, vẫn xem được khi mất mạng.
- Góc dưới hiện **⚠ lưu ý về dữ liệu** khi bảng tính có lỗi (ID trùng, ID cha không tồn tại…).
