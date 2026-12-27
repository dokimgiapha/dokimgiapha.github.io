// ============================================================
//  CẤU HÌNH TRANG GIA PHẢ — chỉ cần sửa file này
// ============================================================
window.GIAPHA_CONFIG = {
  // Tên hiển thị trên đầu trang
  tenDongHo: "Gia Phả Họ Đỗ Kim",

  // Dòng mô tả ngắn (quê quán, nhà thờ họ...). Để "" nếu không cần.
  moTa: "Xóm 1 - Thôn Bạch Liên, xã Hồng Vân, TP Hà Nội",

  // ---------- CÁCH 1: đọc thẳng file Excel (.xlsx) trên Google Drive ----------
  // Dán link chia sẻ của file Excel, ví dụ:
  //   https://drive.google.com/file/d/1AbCdEf.../view?usp=sharing
  // File phải chia sẻ "Bất kỳ ai có đường liên kết → Người xem".
  // Cũng có thể ghi tên file Excel đặt cùng thư mục trang web, ví dụ: "du-lieu.xlsx"
  excelUrl: "",

  // API key của Google (miễn phí) — bắt buộc khi đọc file trên Google Drive.
  // Cách tạo: xem mục "Tạo API key" trong HUONG_DAN.md
  googleApiKey: "",

  // Tên trang tính (tab) trong file Excel chứa dữ liệu. Để "" sẽ tự tìm tab có cột ID và Họ tên.
  tenTrangTinh: "",

  // ---------- CÁCH 2: dùng Google Trang tính (Google Sheets) ----------
  // Chỉ dùng khi excelUrl để trống. Chấp nhận:
  //  1) Link "Xuất bản lên web" dạng CSV:
  //     https://docs.google.com/spreadsheets/d/e/2PACX-.../pub?gid=0&single=true&output=csv
  //  2) Link chia sẻ thông thường (bảng tính phải để "Bất kỳ ai có đường liên kết đều xem được"):
  //     https://docs.google.com/spreadsheets/d/1AbC.../edit#gid=0
  sheetUrl: "https://docs.google.com/spreadsheets/d/1U4r3v_2cYh65euSlkMAjm8AkjNqT8iGFeuZFqjV7-q4/edit?usp=sharing",

  // Các trang tính của file nhập liệu theo chi (đúng tên trong Google Sheets).
  // Thêm chi mới thì thêm tên trang vào đây.
  cacTrangTinh: ["Tổ", "Chi Giáp", "Chi Ất", "Chi Bính", "Chi Đinh"],

  // ---------- ẢNH CHÂN DUNG ----------
  // Link thư mục ảnh trên Google Drive (chia sẻ "Bất kỳ ai có đường liên kết").
  // Đặt tên mỗi ảnh là MÃ SỐ (cột ID) của người đó, ví dụ 20.jpg — trang tự ghép ảnh.
  // Ô "Ảnh" trong bảng tính (nếu có) được ưu tiên hơn ảnh trong thư mục.
  anhThuMuc: "https://drive.google.com/drive/folders/11IFxIuXpdv_orbd0uLA-f0OTiXDuTezE?usp=sharing",

  // Tên trang tính (tab), chỉ dùng với dạng link số 2. Để "" sẽ lấy theo gid trong link.
  sheetName: "",

  // Bỏ trống cả excelUrl và sheetUrl thì trang hiển thị dữ liệu mẫu.

  // Mở sẵn cây đến đời thứ mấy (0 = mở toàn bộ). Dòng họ đông người nên đặt 4–5.
  moRongDenDoi: 0,
};
