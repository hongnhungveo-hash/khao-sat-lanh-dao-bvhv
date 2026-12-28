# HƯỚNG DẪN TRIỂN KHAI HỆ THỐNG KHẢO SÁT ĐÁNH GIÁ LÃNH ĐẠO ONLINE (BM-01/QT-TCNS-01)

**Đơn vị áp dụng:** Phòng Kế hoạch Tổng hợp (Tổ Nhân sự - Tiền lương) — Bệnh viện Đa khoa Hùng Vương  
**Căn cứ:** Quy trình Đánh giá Lãnh đạo trước khi Tái bổ nhiệm (`QT-TCNS-01/BVĐKHV`) & Biểu mẫu `BM-01/QT-TCNS-01`.

---

## 1. Thành phần bộ công cụ trong thư mục

| STT | Tên tệp | Chức năng chính |
| :---: | :--- | :--- |
| 1 | `index.html` | Ứng dụng Web All-in-One gồm 3 phân hệ: **(1) Phiếu khảo sát online ẩn danh**, **(2) Bảng tổng hợp theo từng lãnh đạo & khoa**, **(3) In Biên bản Kiểm phiếu chuẩn mẫu & xuất Word (.doc)**. |
| 2 | `GoogleAppsScript.js` | Mã nguồn máy chủ Google Apps Script kết nối Google Sheets: tự động khởi tạo 5 trang tính, lưu phiếu khảo sát và tính toán công thức tự động cho 150 lãnh đạo thuộc 36 khoa/phòng. |
| 3 | `danh_sach_lanh_dao.json` | Danh mục chuẩn 36 Khoa/Phòng/PKĐK và 150 Lãnh đạo cấp trung (trích xuất từ dữ liệu nhân sự ngày 26/12/2026). |

---

## 2. Hướng dẫn kết nối Google Sheets (Chỉ cần làm 1 lần, mất 3 phút)

### Bước 1: Tạo Google Sheet lưu dữ liệu
1. Truy cập [Google Sheets](https://docs.google.com/spreadsheets/) và tạo 01 bảng tính mới.
2. Đặt tên bảng tính: **`CSDL Khảo sát Tín nhiệm Lãnh đạo Cấp trung — BVĐK Hùng Vương`**.

### Bước 2: Cài đặt mã nguồn Google Apps Script
1. Trên thanh menu Google Sheets, chọn **Tiện ích mở rộng (Extensions)** → **Apps Script**.
2. Xóa toàn bộ nội dung mặc định trong file `Code.gs`.
3. Mở file `GoogleAppsScript.js`, sao chép toàn bộ nội dung và dán vào `Code.gs`, sau đó nhấn **Lưu (Ctrl + S)**.

### Bước 3: Khởi tạo tự động 5 trang tính chuẩn hóa
1. Trên thanh công cụ Apps Script, chọn hàm **`setupSystem`** rồi bấm **Chạy (Run)**.
2. Cấp quyền truy cập khi Google hỏi (*Review permissions → Chọn tài khoản → Advanced → Go to project → Allow*).
3. Quay lại Google Sheets, hệ thống đã tự tạo đủ **5 trang tính**:
   - `DuLieu_KhaoSat`: Lưu chi tiết từng phiếu nhân viên gửi lên (ẩn danh hoàn toàn).
   - `DanhMuc_LanhDao`: Danh sách 150 lãnh đạo theo 36 khoa/phòng (có thể thêm/sửa trực tiếp tại đây).
   - `TongHop_TheoLanhDao`: Tự động tính **Số phiếu hợp lệ, Điểm TB TC1–TC10, Tổng điểm TB, Xếp loại (Xuất sắc / Khá tốt / Trung bình / Yếu-Kém), Cảnh báo tiêu chí trọng yếu (TC 6, 8, 9, 10)**.
   - `TongHop_TheoKhoa`: Tiến độ khảo sát và điểm trung bình theo từng khoa/phòng.
   - `BienBan_KiemPhieu`: Mẫu biên bản kiểm phiếu tự động lọc theo khoa ngay trên Google Sheets.

### Bước 4: Xuất bản Web App API
1. Ở góc trên bên phải Apps Script, bấm **Triển khai (Deploy)** → **Triển khai mới (New deployment)**.
2. Chọn loại **Ứng dụng web (Web app)**:
   - **Thực thi dưới dạng (Execute as):** `Tôi (Me)`
   - **Ai có quyền truy cập (Who has access):** **`Bất kỳ ai (Anyone)`** *(Bắt buộc để nhân viên quét QR gửi phiếu không cần đăng nhập Gmail)*.
3. Bấm **Triển khai (Deploy)** và sao chép **URL ứng dụng web** (dạng `https://script.google.com/macros/s/.../exec`).

### Bước 5: Gắn link Google Sheets vào Web App `index.html`
- **Cách 1 (Khuyên dùng khi đưa lên mạng cho toàn viện quét QR):** Mở file `index.html` bằng Notepad/VS Code, tìm dòng `const DEFAULT_GAS_URL = "";` và dán URL vừa copy vào giữa hai dấu ngoặc kép rồi lưu lại. Đưa file `index.html` lên GitHub Pages / Netlify / máy chủ nội bộ của Bệnh viện.
- **Cách 2 (Dùng trực tiếp trên máy tính Tổ kiểm phiếu):** Mở `index.html` bằng trình duyệt → vào Tab **📊 Tổng Hợp Theo Khoa** (mật khẩu mặc định: `hungvuong`) → dán URL vào ô trên cùng và bấm **💾 Lưu & Đồng bộ**.

---

## 3. Hướng dẫn vận hành khảo sát & In Biên bản Kiểm phiếu

1. **Tạo Mã QR theo từng Khoa:** Vào Tab **📊 Tổng Hợp Theo Khoa** → chọn Khoa cần khảo sát → bấm **📱 Tạo Mã QR Khoa** để chiếu lên màn hình hoặc in dán tại buổi họp khoa (nhân viên quét QR sẽ tự chọn sẵn tên Khoa).
2. **Theo dõi kết quả trực tiếp:** Bấm **🔄 Tải lại** để xem điểm trung bình từng lãnh đạo theo khoa, cảnh báo tiêu chí trọng yếu (TC 6, 8, 9, 10 < 6,0 hoặc ≥ 25% điểm 0) và ý kiến đóng góp ẩn danh.
3. **In Biên bản Kiểm phiếu chuẩn mẫu:**
   - Bấm **🖨️ Lập Biên Bản Khoa Này** (hoặc sang Tab **🖨️ In Biên Bản**).
   - Hệ thống tự động điền tên Khoa, số phiếu và bảng tổng hợp từng lãnh đạo (STT, Họ tên IN HOA, Số phiếu, Tổng điểm, Xếp loại).
   - Chỉnh sửa tên Tổ trưởng Tổ kiểm phiếu, Thành viên Tổ kiểm phiếu, Đại diện khoa và giờ bắt đầu/kết thúc ở cột bên trái.
   - Bấm **🖨️ In Biên Bản Ngay (Khổ A4)** để in trực tiếp chuẩn lề Nghị định 30/2020/NĐ-CP, hoặc bấm **📄 Tải File Word (.doc)** để lưu hồ sơ.
