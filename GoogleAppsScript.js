/**
 * ============================================================================
 * HỆ THỐNG KHẢO SÁT ĐÁNH GIÁ TÍN NHIỆM LÃNH ĐẠO TRƯỚC KHI TÁI BỔ NHIỆM
 * Bệnh viện Đa khoa Hùng Vương — Phòng Kế hoạch Tổng hợp (Tổ NSTL)
 * Chuẩn Quy trình: QT-TCNS-01/BVĐKHV | Biểu mẫu: BM-01/QT-TCNS-01
 * ============================================================================
 * HƯỚNG DẪN NHANH:
 * 1. Dán toàn bộ mã này vào Google Sheets -> Tiện ích mở rộng -> Apps Script.
 * 2. Chọn hàm 'setupSystem' trên thanh công cụ và bấm Chạy (Run) 1 lần duy nhất.
 * 3. Bấm Triển khai (Deploy) -> Triển khai mới -> Ứng dụng web (Web app):
 *    - Thực thi dưới dạng: Tôi (Me)
 *    - Ai có quyền truy cập: Bất kỳ ai (Anyone)
 * 4. Copy URL Web App dán vào phần Cài đặt của trang Khảo sát Online.
 */

var SHEET_DATA = 'DuLieu_KhaoSat';
var SHEET_LEADERS = 'DanhMuc_LanhDao';
var SHEET_SUMMARY_LEADER = 'TongHop_TheoLanhDao';
var SHEET_SUMMARY_DEPT = 'TongHop_TheoKhoa';
var SHEET_MINUTES = 'BienBan_KiemPhieu';
var SHEET_BGD = 'KetLuan_BGD';
var SHEET_CLOSED = 'DanhSach_DaChot';
var BGD_API_PIN = 'bgd2026';

var DEFAULT_LEADERS = [["Ban giám đốc",3,"00004","Đặng Thanh Hải","Giám đốc bệnh viện","Bác sĩ CKII"],["Ban giám đốc",3,"01155","Nguyễn Trạch Dân","Phó giám đốc","Thạc sĩ, Bác sĩ"],["Ban giám đốc",3,"00005","Nguyễn Văn Ngọc","Phó giám đốc","Bác sĩ CKII"],["Ban Kiểm soát",3,"00143","Nguyễn Minh Hòa","Trưởng Ban Kiểm Soát","Kế toán đại học"],["Chẩn Đoán Hình Ảnh",39,"00296","Nguyễn Thành Lâm","Kỹ thuật viên trưởng","Kỹ thuật viên Đại học"],["Chẩn Đoán Hình Ảnh",39,"00102","Lê Đức Mạnh","Kỹ thuật viên trưởng bộ phận","Kỹ thuật viên Cao đẳng"],["Chẩn Đoán Hình Ảnh",39,"00383","Nguyễn Hoài Nam","Phó trưởng Khoa","Bác sĩ CKI"],["Chẩn Đoán Hình Ảnh",39,"00018","Trần Văn Kiên","Phó trưởng Khoa","Thạc sĩ, Bác sĩ"],["Chẩn Đoán Hình Ảnh",39,"00225","Trương Minh Học","Phó trưởng Khoa","Bác sĩ Chẩn đoán hình ảnh cơ bản"],["Chẩn Đoán Hình Ảnh",39,"00014","Ngô Văn Quý","Trưởng khoa","Bác sĩ CKI"],["Chấn thương chỉnh hình - Ngoại thần kinh",30,"00192","Hà Huy Hùng","Điều dưỡng trưởng khoa","Điều dưỡng trung cấp"],["Chấn thương chỉnh hình - Ngoại thần kinh",30,"00608","Bùi Mạnh Hiệp","Phó trưởng Khoa","Bác sĩ Nội trú"],["Chấn thương chỉnh hình - Ngoại thần kinh",30,"00859","Sùng Seo Xướng","Phó trưởng Khoa","Bác sĩ Nội trú"],["Chấn thương chỉnh hình - Ngoại thần kinh",30,"00062","Nguyễn Xuân Chiến","Trưởng khoa","Bác sĩ CKI"],["Da liễu - Thẩm mỹ",9,"00587","Hồ Thị Phương Thảo","Điều dưỡng trưởng khoa","Điều dưỡng Cao đẳng"],["Da liễu - Thẩm mỹ",9,"00340","Trần Thị Ngoan","Trưởng khoa","Bác sĩ CKI"],["Điều Dưỡng",3,"00206","Nguyễn Thị Hồng Tiệp","Chủ tịch Công đoàn","Cử nhân công tác xã hội"],["Điều Dưỡng",3,"00036","Trần Thị Minh Phương","Điều dưỡng trưởng Bệnh viện","Điều dưỡng Chuyên khoa 1"],["Dinh Dưỡng",38,"00114","Nguyễn Thị Hà","Bếp phó","Nhân viên cấp dưỡng"],["Dinh Dưỡng",38,"00574","Bùi Xuân Mạnh","Bếp trưởng","Nhân viên cấp dưỡng"],["Dinh Dưỡng",38,"00827","Ban Văn Tuyền","Tổ trưởng","Nhân viên cấp dưỡng"],["Dinh Dưỡng",38,"00585","Lê Văn Hởi","Tổ trưởng","Nhân viên cấp dưỡng"],["Dinh Dưỡng",38,"00565","Phạm Thị Luyên","Tổ trưởng","Nhân viên cấp dưỡng"],["Dinh Dưỡng",38,"00932","Lê Thị Luyến","Tổ trưởng Tổ chế biến","Nhân viên cấp dưỡng"],["Đội Lái Xe",15,"01104","Đặng Đức Đoàn","Đội phó","Cao đẳng kỹ thuật hóa học"],["Đội Lái Xe",15,"00480","Nguyễn Duy Côn","Đội phó","Nhân viên lái xe"],["Đội Lái Xe",15,"00717","Nguyễn Tư Duy","Đội trưởng lái xe","Nhân viên lái xe"],["Dược",26,"00424","Tống Thanh Bình","Phó trưởng Khoa","Dược sĩ CKI"],["Dược",26,"00407","Nguyễn Thị Hằng","Tổ trưởng","Thạc sĩ - Dược sĩ"],["HĐQT",3,"00001","Phạm Văn Học","Chủ tịch HĐQT - TGĐ","Luật sư"],["HĐQT",3,"00002","Trần Liên Việt","Thành viên HĐQT - Phó Tổng Giám đốc","Thạc sĩ Luật"],["HĐQT",3,"00003","Nguyễn Thọ Trường","Thành viên Hội đồng quản trị","Bác sĩ CKII"],["Hồi Sức Cấp Cứu",89,"00050","Nguyễn Văn Dũng","Điều dưỡng trưởng bộ phận","Điều dưỡng Cao đẳng"],["Hồi Sức Cấp Cứu",89,"00053","Phạm Hải Dương","Điều dưỡng trưởng bộ phận","Điều dưỡng Đại học"],["Hồi Sức Cấp Cứu",89,"00221","Phạm Minh Phụng","Điều dưỡng trưởng bộ phận","Điều dưỡng Đại học"],["Hồi Sức Cấp Cứu",89,"00130","Lương Minh Tuấn","Phó giám đốc kiêm Trưởng khoa HSCC","Bác sĩ CKI"],["Hồi Sức Cấp Cứu",89,"00037","Hà Thanh Tùng","Phó Giám đốc TTCC kiêm Điều dưỡng trưởng khoa","Điều dưỡng Đại học"],["Hồi Sức Cấp Cứu",89,"00123","Lương Thị Minh Huệ","Phó trưởng Khoa","Bác sĩ CKI"],["Hồi Sức Cấp Cứu",89,"00193","Nguyễn Thị Lan Chi","Phó trưởng Khoa","Thạc sĩ, Bác sĩ"],["Hồi Sức Cấp Cứu",89,"00009","Nguyễn Văn Dũng","Phó trưởng Khoa","Bác sĩ Đa khoa"],["Hồi Sức Cấp Cứu",89,"00207","Phạm Quang Chiến","Phó trưởng Khoa","Bác sĩ CKI"],["Hồi Sức Cấp Cứu",89,"00900","Phan Ánh Hồng","Trưởng đơn vị","Bác sĩ Đa khoa"],["Hùng Vương Farm",32,"00621","Nguyễn Mạnh Lai","Giám đốc công ty","Kỹ sư nông nghiệp"],["Hùng Vương Farm",32,"00606","Đỗ Thị Chà My","Kế toán trưởng công ty","Kế toán đại học"],["Hùng Vương Farm",32,"00049","Ngô Văn Đăng","Phó giám đốc công ty","Nhân viên trồng rau"],["Hùng Vương Farm",32,"01363","Nguyễn Quang Tùng","Tổ trưởng","Kỹ sư lâm nghiệp"],["Hùng Vương Farm",32,"00519","Nguyễn Văn Du","Tổ trưởng","Nhân viên trồng rau"],["Hùng Vương Farm",32,"01628","Hà Đình Quý","Tổ trưởng Tổ chăn nuôi","Bác sĩ thú y"],["Hùng Vương Farm",32,"00840","Phùng Văn Hà","Tổ trưởng tổ sản xuất","Nhân viên trồng rau"],["Khám Bệnh",20,"00343","Trần Thị Thu Phương","Điều dưỡng trưởng khoa","Điều dưỡng Đại học"],["Khám Bệnh",20,"00132","Lê Văn Hợi","Phó trưởng khoa","Bác sĩ CK Nội Tim mạch"],["Khám Bệnh",20,"00279","Lương Hải Yến","Phó trưởng Khoa","Bác sĩ CKI"],["Khám Bệnh",20,"00558","Trần Thị Thanh Hằng","Tổ trưởng Tổ phát triển thương mại KSK doanh nghiệp","Dược sĩ Cao đẳng"],["Khám Bệnh",20,"00871","Trần Đức Quyền","Trưởng đơn vị","Bác sĩ CKI"],["Khám Bệnh",20,"00243","Đỗ Thị Thu","Trưởng khoa","Bác sĩ CKI"],["Kiểm soát nhiễm khuẩn và PC bệnh tật",52,"00182","Nguyễn Thị Thanh Nhàn","Điều dưỡng trưởng khoa","Điều dưỡng Đại học"],["Kiểm soát nhiễm khuẩn và PC bệnh tật",52,"00017","Nguyễn Văn Đoàn","Phó trưởng khoa","Trung cấp điện"],["Kiểm soát nhiễm khuẩn và PC bệnh tật",52,"00883","Ngô Thị Mến","Tổ phó Tổ hộ lý","Nhân viên hộ lý"],["Kiểm soát nhiễm khuẩn và PC bệnh tật",52,"00065","Nguyễn Văn Lịch","Tổ trưởng","Nhân viên hộ lý"],["Kiểm soát nhiễm khuẩn và PC bệnh tật",52,"00465","Lâm Duy Khương","Trưởng khoa","Thạc sĩ, Bác sĩ"],["Kinh Doanh",42,"01044","Trần Thị Quỳnh Nga","Phó Trưởng Phòng","Trung cấp sư phạm"],["Kinh Doanh",42,"00313","Chu Lệ Quyên","Tổ trưởng Tổ quản lý phòng yêu cầu","Cử nhân Quốc tế học"],["Kinh Doanh",42,"00427","Nguyễn Vĩnh An","Tổ trưởng tổ truyền thông","Cao đẳng Công nghệ truyền hình"],["Kinh Doanh",42,"00560","Đặng Trung Kiên","Trưởng phòng","Kỹ thuật viên Đại học"],["Kỹ Thuật - Hạ Tầng",27,"00241","Nguyễn Tuấn Anh","Phó Trưởng Phòng","Cử nhân kỹ thuật y sinh"],["Kỹ Thuật - Hạ Tầng",27,"00258","Nguyễn Văn Hoan","Phó Trưởng Phòng","Trung cấp điện"],["Kỹ Thuật - Hạ Tầng",27,"00555","Nguyễn Văn Hoàng","Tổ trưởng","Nhân viên kỹ thuật"],["Kỹ Thuật - Hạ Tầng",27,"00220","Phùng Đức Hiếu","Tổ trưởng","Kỹ sư xây dựng"],["Kỹ Thuật - Hạ Tầng",27,"00106","Nguyễn Xuân Tình","Trưởng phòng","Kỹ sư CNĐT"],["Liên Chuyên Khoa",48,"00020","Đàm Văn Hùng","Điều dưỡng trưởng khoa","Điều dưỡng Đại học"],["Liên Chuyên Khoa",48,"00290","Nguyễn Văn Thắng","Phó trưởng Khoa","Bác sĩ CKI"],["Liên Chuyên Khoa",48,"00222","Sùng Đức Long","Phó trưởng Khoa","Bác sĩ Nội trú"],["Liên Chuyên Khoa",48,"00111","Hoàng Trung Đức","Trưởng khoa","Bác sĩ CKI"],["Ngoại Tổng Hợp",28,"00208","Trần Mạnh Giang","Điều dưỡng trưởng khoa","Điều dưỡng Đại học"],["Ngoại Tổng Hợp",28,"00060","Lục Việt Tiệp","Phó trưởng Khoa","Thạc sĩ, Bác sĩ"],["Ngoại Tổng Hợp",28,"00122","Phạm Văn Thái","Trưởng khoa","Bác sĩ CKI"],["Nhi",70,"00142","Nguyễn Thị Hồng Chiêm","Điều dưỡng trưởng bộ phận","Điều dưỡng Đại học"],["Nhi",70,"00074","Trần Thị Hồng","Điều dưỡng trưởng khoa kiêm Phó phòng Điều dưỡng","Điều dưỡng Đại học"],["Nhi",70,"00743","Phạm Thị Ngân","Phó giám đốc trung tâm","Bác sĩ Y học dự phòng"],["Nhi",70,"01102","Lục Chí Thắng","Phó trưởng khoa","Bác sĩ Nội trú"],["Nhi",70,"00342","Triệu Thị Trang","Phó trưởng Khoa","Bác sĩ CKI"],["Nhi",70,"00184","Trần Thị Cườm","Trưởng khoa","Thạc sĩ, Bác sĩ"],["Nội Tổng Hợp",50,"00461","Phạm Thế Hùng","Điều dưỡng trưởng bộ phận","Điều dưỡng Cao đẳng"],["Nội Tổng Hợp",50,"00156","Vi Ngọc Tùng","Điều dưỡng trưởng bộ phận","Điều dưỡng Đại học"],["Nội Tổng Hợp",50,"00136","Nguyễn Văn Dương","Điều dưỡng trưởng khoa","Điều dưỡng Đại học"],["Nội Tổng Hợp",50,"00228","Hà Văn Tước","Phó trưởng Khoa","Bác sĩ Đa khoa"],["Nội Tổng Hợp",50,"01146","Nguyễn Thành Công","Trưởng đơn vị","Bác sĩ Nội trú"],["Nội Tổng Hợp",50,"00212","Lâm Ngọc Du","Trưởng khoa","Bác sĩ CKI"],["Pháp chế",38,"00527","Nguyễn Văn Ngọc","Đội phó an ninh","Nhân viên an ninh"],["Pháp chế",38,"01051","Phan Văn Tuấn","Đội trưởng","Nhân viên an ninh"],["Pháp chế",38,"00236","Nguyễn Đức Nhưng","Trưởng phòng","Luật sư"],["Phòng Công Nghệ Thông Tin",8,"00268","Mai Trí Tuệ","Phó Trưởng Phòng","Cao đẳng tin học"],["Phòng Công Nghệ Thông Tin",8,"00088","Nguyễn Minh Tuyên","Trưởng phòng","Kỹ sư CNTT"],["Phòng Kế hoạch Tổng Hợp",24,"00362","Ma Huyền Trang","Phó Trưởng Phòng","Cử nhân Quản trị nhân lực"],["Phòng Kế hoạch Tổng Hợp",24,"00008","Phan Vĩnh Khanh","Phó Trưởng Phòng","Y sĩ điều trị"],["Phòng Kế hoạch Tổng Hợp",24,"00338","Bùi Thị Đào","Tổ trưởng","Điều dưỡng trung cấp"],["Phòng Kế hoạch Tổng Hợp",24,"00260","Trần Đình Vũ","Tổ trưởng","Điều dưỡng Cao đẳng"],["Phòng Kế hoạch Tổng Hợp",24,"00345","Hoàng Đức Luyện","Tổ trưởng Tổ NVY-HN-BHYT","Kỹ sư CNTT"],["Phòng Kế hoạch Tổng Hợp",24,"00133","Ma Văn Hoàng","Trưởng phòng","Kỹ sư CNTT"],["Phụ Sản",46,"00043","Nguyễn Thị Thanh Liễu","Hộ sinh trưởng","Cử nhân Điều dưỡng Sản Phụ Khoa"],["Phụ Sản",46,"00436","Tạ Anh Kiên","Phó giám đốc kiêm Trưởng khoa Phụ Sản","Bác sĩ CKII"],["Phụ Sản",46,"00150","Trần Công Dũng","Phó trưởng Khoa","Bác sĩ CKI"],["Phụ Sản",46,"00403","Trịnh Thị Hạnh","Phó trưởng Khoa","Bác sĩ Nội trú"],["PKĐK Hùng Vương - Chân Mộng",39,"00330","Bùi Sinh Cung","Điều dưỡng trưởng phòng khám","Điều dưỡng Đại học"],["PKĐK Hùng Vương - Chân Mộng",39,"00433","Nguyễn Đức Huỳnh","Giám đốc phòng khám","Bác sĩ Đa khoa"],["PKĐK Hùng Vương - Chân Mộng",39,"01123","Nguyễn Kim Huệ","Kế toán trưởng phòng khám","Kế toán đại học"],["PKĐK Hùng Vương - Chân Mộng",39,"00744","Đỗ Ngọc Hoàng","Tổ trưởng","Nhân viên an ninh"],["PKĐK Hùng Vương - Kim Xuyên",37,"00069","Nguyễn Ngọc Thanh","Điều dưỡng trưởng phòng khám","Điều dưỡng Cao đẳng"],["PKĐK Hùng Vương - Kim Xuyên",37,"00395","Nguyễn Tất Thành","Giám đốc phòng khám","Bác sĩ Nội trú"],["PKĐK Hùng Vương - Kim Xuyên",37,"00991","Nguyễn Thị Hoài Thương","Kế toán trưởng công ty","Kế toán đại học"],["PKĐK Hùng Vương - Kim Xuyên",37,"00979","Phạm Việt Đức","Phó Giám đốc chuyên môn","Bác sĩ CK YHCT"],["PKĐK Hùng Vương - Kim Xuyên",37,"00813","Nguyễn Văn Cường","Tổ trưởng","Nhân viên an ninh"],["PKĐK Hùng Vương - Sơn Dương",48,"00034","Nguyễn Thị Hằng","Điều dưỡng trưởng phòng khám","Điều dưỡng Cao đẳng"],["PKĐK Hùng Vương - Sơn Dương",48,"01134","Nguyễn Văn Thiết","Giám đốc phòng khám","Bác sĩ CKI"],["PKĐK Hùng Vương - Sơn Dương",48,"00075","Trần Minh Sơn Tùng","Giám đốc phòng khám","Kế toán đại học"],["PKĐK Hùng Vương - Sơn Dương",48,"00787","Nguyễn Thị Hồng Diệp","Kế toán trưởng phòng khám","Kế toán đại học"],["PKĐK Hùng Vương - Sơn Dương",48,"00485","Nguyễn Văn Anh","Tổ trưởng","Nhân viên an ninh"],["PKĐK Hùng Vương - Thanh Ba",37,"00334","Bùi Trọng Toàn","Điều dưỡng trưởng phòng khám","Điều dưỡng Cao đẳng"],["PKĐK Hùng Vương - Thanh Ba",37,"01641","Phạm Thị Thúy Nga","Kế toán trưởng phòng khám","Kế toán đại học"],["PKĐK Hùng Vương - Thanh Ba",37,"01055","Lê Ngọc Dung","Phó GĐ chuyên môn PK","Bác sĩ CK Nhi"],["PKĐK Hùng Vương - Thanh Ba",37,"00538","Bùi Thị Phấn","Phó trưởng Khoa","Bác sĩ Nội trú"],["PKĐK Hùng Vương - Thanh Ba",37,"01667","Bùi Hồng Sơn","Tổ trưởng","Nhân viên an ninh"],["Siêu Thị Hùng Vương Mart",14,"00777","Nguyễn Thị Ngọc Ánh","Kế toán trưởng công ty","Kế toán đại học"],["Tài chính",17,"00257","Nguyễn Thành Long","Phó Trưởng Phòng","Kế toán đại học"],["Tài chính",17,"01071","Vũ Ngọc Duy","Phó Trưởng Phòng","Kế toán đại học"],["Tài chính",17,"00149","Phạm Thị Lan Hương","Trưởng Ban","Kế toán đại học"],["Tài chính",17,"00107","Nguyễn Thị Thanh Nhàn","Trưởng phòng kiêm kế toán trưởng","Kế toán đại học"],["Tim Mạch",31,"00409","Nguyễn Duy Hùng","Điều dưỡng trưởng khoa","Điều dưỡng Đại học"],["Tim Mạch",31,"00449","Lưu Thanh Hùng","Phó trưởng Khoa","Thạc sĩ, Bác sĩ"],["Tim Mạch",31,"01511","Phan Nhật Minh","Phó Trưởng Phòng","Bác sĩ Nội trú"],["Tim Mạch",31,"00858","Piter Martinez Benitez","Trưởng khoa","Bác sĩ CKI"],["Trung tâm cấp cứu 115",25,"00170","Lê Đức Dũng","Điều dưỡng trưởng bộ phận","Điều dưỡng Cao đẳng"],["Trung tâm cấp cứu 115",25,"00396","Phùng Chí Nhân","Giám đốc Trung tâm cấp cứu 115","Thạc sĩ, Bác sĩ"],["Trung tâm cấp cứu 115",25,"00266","Bùi Đức Dũng","Phó giám đốc trung tâm 115","Bác sĩ CKI"],["Trung tâm mua sắm tập trung",11,"00230","Phạm Đức Hân","Giám đốc Trung tâm","Thạc sĩ - Dược sĩ"],["Trung tâm mua sắm tập trung",11,"00231","Hà Thị Vân Thanh","Phó giám đốc Trung tâm mua sắm tập trung","Kế toán đại học"],["Trung tâm mua sắm tập trung",11,"00281","Phạm Thị Hải Yến","Phó giám đốc Trung tâm mua sắm tập trung","cử nhân sư phạm"],["Ung Bướu và Chăm sóc giảm nhẹ",26,"00061","Nguyễn Văn Quân","Điều dưỡng trưởng khoa","Điều dưỡng Đại học"],["Ung Bướu và Chăm sóc giảm nhẹ",26,"00253","Đinh Xuân Tuyên","Phó trưởng Khoa","Bác sĩ CKI"],["Ung Bướu và Chăm sóc giảm nhẹ",26,"00423","Nguyễn Thị Hoa","Phó trưởng Khoa","Thạc sĩ, Bác sĩ"],["Ung Bướu và Chăm sóc giảm nhẹ",26,"00644","Nghiêm Xuân Việt","Trưởng khoa","Bác sĩ CKI"],["Xét Nghiệm",30,"00695","Nguyễn Quang Trường","Kỹ thuật viên trưởng khoa","Kỹ thuật viên Đại học"],["Xét Nghiệm",30,"01013","Nguyễn Trung Kiên","Phó trưởng Khoa","Kỹ thuật viên Đại học"],["Xét Nghiệm",30,"00134","Trần Thị Khanh","Phó trưởng Khoa","Kỹ thuật viên Đại học"],["Xét Nghiệm",30,"00412","Nguyễn Thị Thu Hà","Trưởng khoa","Bác sĩ Giải phẫu bệnh cơ bản"],["YHCT - PHCN",41,"00086","Trịnh Thị Hồng Nhung","Điều dưỡng trưởng khoa","Điều dưỡng Đại học"],["YHCT - PHCN",41,"00462","Nguyễn Thị Minh Hải","Kỹ thuật viên trưởng bộ phận","Kỹ thuật viên Đại học"],["YHCT - PHCN",41,"00948","Nguyễn Đức Anh","Phó chủ nhiệm CLB văn thể","Điều dưỡng Đại học"],["YHCT - PHCN",41,"00477","Quách Nguyên Hải","Phó trưởng Khoa","Bác sĩ CK YHCT"],["YHCT - PHCN",41,"00306","Phùng Đức Đạt","Trưởng khoa","Bác sĩ Nội trú"]];

/**
 * CHẠY 1 LẦN DUY NHẤT ĐỂ KHỞI TẠO TOÀN BỘ 5 TRANG TÍNH & CÔNG THỨC TỰ ĐỘNG
 */
function setupSystem() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Sheet Dữ liệu khảo sát gốc (DuLieu_KhaoSat)
  var shData = ss.getSheetByName(SHEET_DATA);
  if (!shData) {
    shData = ss.insertSheet(SHEET_DATA);
  }
  if (shData.getLastRow() === 0) {
    var headers = [
      'Mã phiếu', 'Thời gian gửi', 'Khoa/Phòng', 'Họ tên Lãnh đạo', 'Chức vụ', 'Vị trí người điền',
      'TC1: Kế hoạch khoa', 'TC2: Đào tạo CM', 'TC3: ATNB & TT43', 'TC4: NCKH & Kaizen',
      'TC5: Quản lý TB/VT', 'TC6: Phân công CV*', 'TC7: Đánh giá NV', 'TC8: Đoàn kết NB*',
      'TC9: Giữ chân NS*', 'TC10: Y đức & TP*', 'Tổng điểm', 'Xếp loại phiếu',
      'Ý kiến đóng góp ẩn danh', 'Trạng thái phiếu'
    ];
    shData.getRange(1, 1, 1, headers.length).setValues([headers]);
    shData.getRange(1, 1, 1, headers.length)
      .setBackground('#004B8D').setFontColor('#FFFFFF').setFontWeight('bold')
      .setHorizontalAlignment('center').setWrap(true);
    shData.setFrozenRows(1);
    shData.setColumnWidth(1, 125);
    shData.setColumnWidth(2, 145);
    shData.setColumnWidth(3, 200);
    shData.setColumnWidth(4, 185);
    shData.setColumnWidth(5, 165);
    shData.setColumnWidth(6, 130);
    for (var c = 7; c <= 17; c++) shData.setColumnWidth(c, 82);
    shData.setColumnWidth(18, 110);
    shData.setColumnWidth(19, 280);
    shData.setColumnWidth(20, 115);
  }

  // 2. Sheet Danh mục Lãnh đạo theo Khoa (DanhMuc_LanhDao)
  var shLeaders = ss.getSheetByName(SHEET_LEADERS);
  if (!shLeaders) {
    shLeaders = ss.insertSheet(SHEET_LEADERS);
  }
  if (shLeaders.getLastRow() <= 1) {
    shLeaders.clear();
    var lHeaders = ['Khoa/Phòng', 'Quân số khoa', 'Mã NV', 'Họ và tên Lãnh đạo', 'Chức vụ', 'Chức danh'];
    shLeaders.getRange(1, 1, 1, lHeaders.length).setValues([lHeaders])
      .setBackground('#0B192C').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
    if (DEFAULT_LEADERS.length > 0) {
      shLeaders.getRange(2, 1, DEFAULT_LEADERS.length, 6).setValues(DEFAULT_LEADERS);
    }
    shLeaders.setFrozenRows(1);
    shLeaders.setColumnWidth(1, 220);
    shLeaders.setColumnWidth(2, 100);
    shLeaders.setColumnWidth(3, 85);
    shLeaders.setColumnWidth(4, 200);
    shLeaders.setColumnWidth(5, 220);
    shLeaders.setColumnWidth(6, 180);
  }

  // 3. Sheet Tổng hợp Điểm theo Từng Lãnh đạo & Khoa (TongHop_TheoLanhDao)
  var shSumL = ss.getSheetByName(SHEET_SUMMARY_LEADER);
  if (!shSumL) {
    shSumL = ss.insertSheet(SHEET_SUMMARY_LEADER);
  }
  shSumL.clear();
  shSumL.getRange('A1:S1').merge()
    .setValue('BẢNG TỔNG HỢP KẾT QUẢ KHẢO SÁT TÍN NHIỆM LÃNH ĐẠO CẤP TRUNG THEO KHOA/PHÒNG (BM-01/QT-TCNS-01)')
    .setFontSize(13).setFontWeight('bold').setHorizontalAlignment('center')
    .setBackground('#004B8D').setFontColor('#FFFFFF');
  shSumL.setRowHeight(1, 34);

  var sHeaders = [
    'STT', 'Khoa/Phòng', 'Họ và tên Lãnh đạo', 'Chức vụ', 'Số phiếu hợp lệ',
    'TC1', 'TC2', 'TC3', 'TC4', 'TC5', 'TC6*', 'TC7', 'TC8*', 'TC9*', 'TC10*',
    'Tổng điểm TB', 'Xếp loại tín nhiệm', 'Cảnh báo TC trọng yếu', 'Định hướng Ban Giám đốc'
  ];
  shSumL.getRange(2, 1, 1, sHeaders.length).setValues([sHeaders])
    .setBackground('#1E3E62').setFontColor('#FFFFFF').setFontWeight('bold')
    .setHorizontalAlignment('center').setWrap(true);
  shSumL.setFrozenRows(2);

  var lData = shLeaders.getDataRange().getValues();
  var validLeaders = [];
  for (var i = 1; i < lData.length; i++) {
    if (lData[i][3] && String(lData[i][3]).trim() !== '') {
      validLeaders.push(lData[i]);
    }
  }
  if (validLeaders.length > 0) {
    var formulas = [];
    for (var j = 0; j < validLeaders.length; j++) {
      var r = j + 3;
      var khoa = validLeaders[j][0];
      var hoTen = validLeaders[j][3];
      var chucVu = validLeaders[j][4];
      var critCols = ['G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P'];
      var rowF = [
        j + 1,
        khoa,
        hoTen,
        chucVu,
        '=COUNTIFS(' + SHEET_DATA + '!$C:$C; B' + r + '; ' + SHEET_DATA + '!$D:$D; C' + r + '; ' + SHEET_DATA + '!$T:$T; "Hợp lệ")'
      ];
      for (var cc = 0; cc < 10; cc++) {
        rowF.push('=IF(E' + r + '=0; ""; ROUND(AVERAGEIFS(' + SHEET_DATA + '!$' + critCols[cc] + ':$' + critCols[cc] + '; ' + SHEET_DATA + '!$C:$C; B' + r + '; ' + SHEET_DATA + '!$D:$D; C' + r + '; ' + SHEET_DATA + '!$T:$T; "Hợp lệ"); 2))');
      }
      rowF.push('=IF(E' + r + '=0; ""; ROUND(AVERAGEIFS(' + SHEET_DATA + '!$Q:$Q; ' + SHEET_DATA + '!$C:$C; B' + r + '; ' + SHEET_DATA + '!$D:$D; C' + r + '; ' + SHEET_DATA + '!$T:$T; "Hợp lệ"); 1))');
      rowF.push('=IF(E' + r + '=0; "Chưa khảo sát"; IF(P' + r + '>=90; "Xuất sắc"; IF(P' + r + '>=80; "Khá tốt"; IF(P' + r + '>=50; "Trung bình"; "Yếu / Kém"))))');
      rowF.push('=IF(E' + r + '=0; ""; IF(OR(K' + r + '<6; M' + r + '<6; N' + r + '<6; O' + r + '<6); "CẢNH BÁO: Có TC trọng yếu < 6,0"; "Bình thường"))');
      rowF.push('=IF(E' + r + '=0; ""; IF(P' + r + '>=90; "Đủ ĐK tái bổ nhiệm; quy hoạch nguồn"; IF(P' + r + '>=80; "Đủ ĐK tái bổ nhiệm chính thức"; IF(P' + r + '>=75; "Xem xét tái BN kèm khắc phục"; IF(P' + r + '>=50; "Phỏng vấn giải trình, thử thách 6T"; "Không tái bổ nhiệm")))))');
      formulas.push(rowF);
    }
    shSumL.getRange(3, 1, formulas.length, sHeaders.length).setValues(formulas);
    shSumL.getRange(3, 1, formulas.length, sHeaders.length).setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
    shSumL.getRange(3, 1, formulas.length, 1).setHorizontalAlignment('center');
    shSumL.getRange(3, 5, formulas.length, 13).setHorizontalAlignment('center');
    shSumL.getRange(3, 16, formulas.length, 1).setFontWeight('bold').setNumberFormat('0.0');
  }
  shSumL.setColumnWidth(1, 45);
  shSumL.setColumnWidth(2, 200);
  shSumL.setColumnWidth(3, 185);
  shSumL.setColumnWidth(4, 175);
  shSumL.setColumnWidth(5, 95);
  for (var col = 6; col <= 15; col++) shSumL.setColumnWidth(col, 55);
  shSumL.setColumnWidth(16, 100);
  shSumL.setColumnWidth(17, 130);
  shSumL.setColumnWidth(18, 210);
  shSumL.setColumnWidth(19, 240);

  // 4. Sheet Tổng hợp Theo Khoa (TongHop_TheoKhoa)
  var shSumD = ss.getSheetByName(SHEET_SUMMARY_DEPT);
  if (!shSumD) {
    shSumD = ss.insertSheet(SHEET_SUMMARY_DEPT);
  }
  shSumD.clear();
  shSumD.getRange('A1:G1').merge()
    .setValue('TỔNG HỢP TIẾN ĐỘ KHẢO SÁT TÍN NHIỆM LÃNH ĐẠO THEO TỪNG KHOA/PHÒNG')
    .setFontSize(13).setFontWeight('bold').setHorizontalAlignment('center')
    .setBackground('#0B192C').setFontColor('#FFFFFF');
  shSumD.setRowHeight(1, 34);
  var dHeaders = ['STT', 'Khoa/Phòng', 'Quân số khoa', 'Số Lãnh đạo', 'Tổng phiếu thu về', 'Phiếu hợp lệ', 'Điểm TB chung khoa'];
  shSumD.getRange(2, 1, 1, dHeaders.length).setValues([dHeaders])
    .setBackground('#004B8D').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
  shSumD.setFrozenRows(2);

  var seenDepts = {};
  var deptRows = [];
  var idx = 1;
  for (var d = 1; d < lData.length; d++) {
    var dName = lData[d][0];
    var qs = lData[d][1];
    if (dName && !seenDepts[dName]) {
      seenDepts[dName] = true;
      var rr = idx + 2;
      deptRows.push([
        idx,
        dName,
        qs,
        '=COUNTIFS(' + SHEET_LEADERS + '!$A:$A; B' + rr + '; ' + SHEET_LEADERS + '!$D:$D; "<>")',
        '=COUNTIF(' + SHEET_DATA + '!$C:$C; B' + rr + ')',
        '=COUNTIFS(' + SHEET_DATA + '!$C:$C; B' + rr + '; ' + SHEET_DATA + '!$T:$T; "Hợp lệ")',
        '=IF(F' + rr + '=0; ""; ROUND(AVERAGEIFS(' + SHEET_DATA + '!$Q:$Q; ' + SHEET_DATA + '!$C:$C; B' + rr + '; ' + SHEET_DATA + '!$T:$T; "Hợp lệ"); 1))'
      ]);
      idx++;
    }
  }
  if (deptRows.length > 0) {
    shSumD.getRange(3, 1, deptRows.length, dHeaders.length).setValues(deptRows);
    shSumD.getRange(3, 1, deptRows.length, dHeaders.length).setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
    shSumD.getRange(3, 1, deptRows.length, 1).setHorizontalAlignment('center');
    shSumD.getRange(3, 3, deptRows.length, 5).setHorizontalAlignment('center');
  }
  shSumD.setColumnWidth(1, 50);
  shSumD.setColumnWidth(2, 240);
  for (var dc = 3; dc <= 7; dc++) shSumD.setColumnWidth(dc, 125);

  // 5. Sheet Mẫu Biên bản Kiểm phiếu trên Google Sheets (BienBan_KiemPhieu)
  var shMin = ss.getSheetByName(SHEET_MINUTES);
  if (!shMin) {
    shMin = ss.insertSheet(SHEET_MINUTES);
  }
  shMin.clear();
  shMin.getRange('A1:B1').merge().setValue('CÔNG TY TNHH PHÁT TRIỂN Y HỌC VIỆT').setHorizontalAlignment('center').setFontFamily('Times New Roman').setFontSize(11);
  shMin.getRange('A2:B2').merge().setValue('BỆNH VIỆN ĐA KHOA HÙNG VƯƠNG').setHorizontalAlignment('center').setFontFamily('Times New Roman').setFontSize(11).setFontWeight('bold');
  shMin.getRange('C1:E1').merge().setValue('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM').setHorizontalAlignment('center').setFontFamily('Times New Roman').setFontSize(11).setFontWeight('bold');
  shMin.getRange('C2:E2').merge().setValue('Độc lập – Tự do – Hạnh phúc').setHorizontalAlignment('center').setFontFamily('Times New Roman').setFontSize(12).setFontWeight('bold');
  shMin.getRange('A4:E4').merge().setValue('BIÊN BẢN KIỂM PHIẾU').setHorizontalAlignment('center').setFontFamily('Times New Roman').setFontSize(14).setFontWeight('bold');
  shMin.getRange('A5:E5').merge().setValue('V/v: khảo sát ý kiến nhân viên về năng lực quản lý của lãnh đạo cấp trung').setHorizontalAlignment('center').setFontFamily('Times New Roman').setFontSize(12).setFontWeight('bold');
  shMin.getRange('A7').setValue('Chọn Khoa/Phòng:').setFontWeight('bold').setBackground('#FEF3C7');
  shMin.getRange('B7:E7').merge().setValue('Ngoại Tổng Hợp').setFontWeight('bold').setBackground('#FEF3C7');
  var rule = SpreadsheetApp.newDataValidation().requireValueInRange(shSumD.getRange('B3:B' + (deptRows.length + 2)), true).build();
  shMin.getRange('B7').setDataValidation(rule);

  shMin.getRange('A9:E9').merge().setValue('I. PHẦN KIỂM PHIẾU:').setFontFamily('Times New Roman').setFontSize(12).setFontWeight('bold');
  shMin.getRange('A10:B10').merge().setValue('Số phiếu hợp lệ (tối đa theo lãnh đạo):');
  shMin.getRange('C10').setFormula('=IFERROR(MAXIFS(' + SHEET_SUMMARY_LEADER + '!$E:$E; ' + SHEET_SUMMARY_LEADER + '!$B:$B; B7); 0)');
  shMin.getRange('A12:E12').merge().setValue('II. KẾT QUẢ TỔNG HỢP.').setFontFamily('Times New Roman').setFontSize(12).setFontWeight('bold');
  shMin.getRange('A13:E13').setValues([['STT', 'Họ và tên (người được đánh giá)', 'Số phiếu', 'Tổng điểm', 'Xếp loại']])
    .setFontFamily('Times New Roman').setFontSize(12).setFontWeight('bold').setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  shMin.getRange('A14').setFormula('=IFERROR(ARRAYFORMULA({SEQUENCE(ROWS(FILTER(' + SHEET_SUMMARY_LEADER + '!C3:C; ' + SHEET_SUMMARY_LEADER + '!B3:B=B7; ' + SHEET_SUMMARY_LEADER + '!E3:E>0))) \\ UPPER(FILTER(' + SHEET_SUMMARY_LEADER + '!C3:C; ' + SHEET_SUMMARY_LEADER + '!B3:B=B7; ' + SHEET_SUMMARY_LEADER + '!E3:E>0)) \\ FILTER(' + SHEET_SUMMARY_LEADER + '!E3:E; ' + SHEET_SUMMARY_LEADER + '!B3:B=B7; ' + SHEET_SUMMARY_LEADER + '!E3:E>0) \\ FILTER(' + SHEET_SUMMARY_LEADER + '!P3:P; ' + SHEET_SUMMARY_LEADER + '!B3:B=B7; ' + SHEET_SUMMARY_LEADER + '!E3:E>0) \\ FILTER(' + SHEET_SUMMARY_LEADER + '!Q3:Q; ' + SHEET_SUMMARY_LEADER + '!B3:B=B7; ' + SHEET_SUMMARY_LEADER + '!E3:E>0)}); "Chưa có dữ liệu khảo sát cho khoa này")');
  shMin.setColumnWidth(1, 55);
  shMin.setColumnWidth(2, 260);
  shMin.setColumnWidth(3, 95);
  shMin.setColumnWidth(4, 100);
  shMin.setColumnWidth(5, 120);

  // 6. Sheet Kết luận Họp Xét duyệt Ban Giám đốc (KetLuan_BGD)
  var shBgd = ss.getSheetByName(SHEET_BGD);
  if (!shBgd) {
    shBgd = ss.insertSheet(SHEET_BGD);
  }
  if (shBgd.getLastRow() === 0) {
    var bHeaders = [
      'Mã kết luận', 'Thời gian cập nhật', 'Đơn vị công tác', 'Họ tên Lãnh đạo', 'Chức vụ',
      'Điểm khảo sát TB', 'Xếp loại tín nhiệm', 'Kết quả KPI', 'Chất lượng BV (83TC/TT35)',
      'Sự cố y khoa (TT43)', 'Biến động NS & 3P', 'Nội dung giải trình',
      'Phiếu đồng ý', 'Phiếu không đồng ý', 'Kết luận Ban Giám đốc', 'Trình HĐTV', 'Yêu cầu khắc phục / Ghi chú'
    ];
    shBgd.getRange(1, 1, 1, bHeaders.length).setValues([bHeaders])
      .setBackground('#0B192C').setFontColor('#FFFFFF').setFontWeight('bold')
      .setHorizontalAlignment('center').setWrap(true);
    shBgd.setFrozenRows(1);
    shBgd.setColumnWidth(1, 115);
    shBgd.setColumnWidth(2, 145);
    shBgd.setColumnWidth(3, 190);
    shBgd.setColumnWidth(4, 180);
    shBgd.setColumnWidth(5, 160);
    shBgd.setColumnWidth(6, 95);
    shBgd.setColumnWidth(7, 115);
    for (var bc = 8; bc <= 12; bc++) shBgd.setColumnWidth(bc, 190);
    shBgd.setColumnWidth(13, 90);
    shBgd.setColumnWidth(14, 105);
    shBgd.setColumnWidth(15, 175);
    shBgd.setColumnWidth(16, 130);
    shBgd.setColumnWidth(17, 220);
  }

  SpreadsheetApp.flush();
}

/**
 * XẾP LOẠI TÍN NHIỆM CHUẨN MỤC 5.2 QUY TRÌNH QT-TCNS-01/BVĐKHV
 */
function classifyScore(score) {
  if (score >= 90) return 'Xuất sắc';
  if (score >= 80) return 'Khá tốt';
  if (score >= 50) return 'Trung bình';
  return 'Yếu / Kém';
}

/**
 * API POST: NHẬN PHIẾU KHẢO SÁT TỪ WEB APP VÀ LƯU VÀO GOOGLE SHEETS
 */
function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var payload = {};
    if (e && e.postData && e.postData.contents) {
      payload = JSON.parse(e.postData.contents);
    } else {
      return jsonResponse({ status: 'error', message: 'Không nhận được dữ liệu gửi lên.' });
    }

    var shData = ss.getSheetByName(SHEET_DATA);
    if (!shData) {
      setupSystem();
      shData = ss.getSheetByName(SHEET_DATA);
    }

    if (payload.action === 'setClosedLeaders') {
      var shClosed = ss.getSheetByName(SHEET_CLOSED);
      if (!shClosed) {
        shClosed = ss.insertSheet(SHEET_CLOSED);
        shClosed.getRange(1, 1, 1, 5).setValues([['Khoa/Phòng', 'Họ và tên Lãnh đạo', 'Chức vụ', 'Thời gian chốt', 'Ghi chú / Trạng thái']])
          .setBackground('#0B192C').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
        shClosed.setFrozenRows(1);
      }
      var list = Array.isArray(payload.leaders) ? payload.leaders : [];
      var shouldClose = payload.closed !== false;
      var cRows = shClosed.getDataRange().getValues();
      var nowC = Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy HH:mm:ss');

      list.forEach(function(item) {
        var khoaC = String(item.khoa || '').trim();
        var nameC = String(item.hoTenLanhDao || '').trim();
        if (!khoaC || !nameC) return;
        var foundRow = -1;
        for (var ci = 1; ci < cRows.length; ci++) {
          if (String(cRows[ci][0]).trim().toLowerCase() === khoaC.toLowerCase() &&
              String(cRows[ci][1]).trim().toLowerCase() === nameC.toLowerCase()) {
            foundRow = ci + 1;
            break;
          }
        }
        if (shouldClose) {
          var rec = [khoaC, nameC, String(item.chucVu || '').trim(), nowC, String(item.ghiChu || 'Đã chốt biên bản bổ nhiệm').trim()];
          if (foundRow > 0) {
            shClosed.getRange(foundRow, 1, 1, 5).setValues([rec]);
          } else {
            shClosed.appendRow(rec);
            cRows.push(rec);
          }
        } else if (foundRow > 0) {
          shClosed.deleteRow(foundRow);
          cRows.splice(foundRow - 1, 1);
        }
      });
      return jsonResponse({ status: 'success', message: shouldClose ? 'Đã đóng khảo sát lãnh đạo đã chốt!' : 'Đã mở lại khảo sát!' });
    }

    if (payload.action === 'saveBgdReview') {
      var shBgd = ss.getSheetByName(SHEET_BGD);
      if (!shBgd) {
        setupSystem();
        shBgd = ss.getSheetByName(SHEET_BGD);
      }
      var nowB = new Date();
      var timeB = Utilities.formatDate(nowB, 'GMT+7', 'dd/MM/yyyy HH:mm:ss');
      var bRows = shBgd.getDataRange().getValues();
      var foundIdx = -1;
      for (var bi = 1; bi < bRows.length; bi++) {
        if (String(bRows[bi][2]).trim() === String(payload.khoa || '').trim() &&
            String(bRows[bi][3]).trim() === String(payload.hoTenLanhDao || '').trim()) {
          foundIdx = bi + 1;
          break;
        }
      }
      var maKL = foundIdx > 0 ? String(bRows[foundIdx - 1][0]) : ('BGD-' + Utilities.formatDate(nowB, 'GMT+7', 'yyMMddHHmmss'));
      var rowB = [
        maKL,
        timeB,
        String(payload.khoa || '').trim(),
        String(payload.hoTenLanhDao || '').trim(),
        String(payload.chucVu || '').trim(),
        payload.diemKhaoSat || '',
        String(payload.xepLoai || ''),
        String(payload.kpi || '').trim(),
        String(payload.chatLuong || '').trim(),
        String(payload.suCo || '').trim(),
        String(payload.nhanSu3p || '').trim(),
        String(payload.giaiTrinh || '').trim(),
        Number(payload.phieuDongY || 0),
        Number(payload.phieuKhongDongY || 0),
        String(payload.ketLuan || '').trim(),
        String(payload.trinhHDTV || 'Không').trim(),
        String(payload.ghiChu || '').trim()
      ];
      if (foundIdx > 0) {
        shBgd.getRange(foundIdx, 1, 1, rowB.length).setValues([rowB]);
      } else {
        shBgd.appendRow(rowB);
      }
      return jsonResponse({ status: 'success', message: 'Đã lưu kết luận Ban Giám đốc!', maKetLuan: maKL });
    }

    if (payload.action === 'toggleValidity' && payload.maPhieu) {
      var rows = shData.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(payload.maPhieu)) {
          var newStatus = payload.trangThai === 'Không hợp lệ' ? 'Không hợp lệ' : 'Hợp lệ';
          shData.getRange(i + 1, 20).setValue(newStatus);
          return jsonResponse({ status: 'success', message: 'Đã cập nhật trạng thái phiếu ' + payload.maPhieu });
        }
      }
      return jsonResponse({ status: 'error', message: 'Không tìm thấy mã phiếu.' });
    }

    var scores = payload.scores || [];
    if (scores.length !== 10) {
      return jsonResponse({ status: 'error', message: 'Vui lòng đánh giá đủ 10 tiêu chí.' });
    }
    var total = 0;
    for (var s = 0; s < 10; s++) {
      total += Number(scores[s] || 0);
    }
    var now = new Date();
    var timeStr = Utilities.formatDate(now, 'GMT+7', 'dd/MM/yyyy HH:mm:ss');
    var maPhieu = 'KS-' + Utilities.formatDate(now, 'GMT+7', 'yyMMddHHmmss') + '-' + Math.floor(100 + Math.random() * 900);
    var xepLoai = classifyScore(total);

    var row = [
      maPhieu,
      timeStr,
      String(payload.khoa || '').trim(),
      String(payload.hoTenLanhDao || '').trim(),
      String(payload.chucVu || '').trim(),
      String(payload.viTriNguoiDien || 'Ẩn danh').trim(),
      Number(scores[0]), Number(scores[1]), Number(scores[2]), Number(scores[3]), Number(scores[4]),
      Number(scores[5]), Number(scores[6]), Number(scores[7]), Number(scores[8]), Number(scores[9]),
      total,
      xepLoai,
      String(payload.yKien || '').trim(),
      'Hợp lệ'
    ];

    shData.appendRow(row);

    return jsonResponse({
      status: 'success',
      message: 'Đã lưu phiếu khảo sát thành công!',
      maPhieu: maPhieu,
      tongDiem: total,
      xepLoai: xepLoai
    });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

/**
 * API GET: TRẢ VỀ DANH SÁCH LÃNH ĐẠO & KẾT QUẢ TỔNG HỢP THEO KHOA/TỪNG NGƯỜI
 */
function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var shData = ss.getSheetByName(SHEET_DATA);
    var shLeaders = ss.getSheetByName(SHEET_LEADERS);
    if (!shData || !shLeaders) {
      setupSystem();
      shData = ss.getSheetByName(SHEET_DATA);
      shLeaders = ss.getSheetByName(SHEET_LEADERS);
    }

    var lVals = shLeaders.getDataRange().getValues();
    var deptMap = {};
    for (var i = 1; i < lVals.length; i++) {
      var khoa = String(lVals[i][0] || '').trim();
      var qs = Number(lVals[i][1] || 0);
      var ma = String(lVals[i][2] || '').trim();
      var hoTen = String(lVals[i][3] || '').trim();
      var chucVu = String(lVals[i][4] || '').trim();
      var chucDanh = String(lVals[i][5] || '').trim();
      if (!khoa) continue;
      if (!deptMap[khoa]) {
        deptMap[khoa] = { tenKhoa: khoa, quanSo: qs, lanhDao: [] };
      }
      if (hoTen) {
        deptMap[khoa].lanhDao.push({ ma: ma, hoTen: hoTen, chucVu: chucVu, chucDanh: chucDanh });
      }
    }
    var departments = [];
    Object.keys(deptMap).sort().forEach(function(k) { departments.push(deptMap[k]); });

    var isBgdMode = e && e.parameter && e.parameter.mode === 'bgd' && String(e.parameter.pin || '').toLowerCase() === BGD_API_PIN;

    var dVals = shData.getDataRange().getValues();
    var responses = [];
    var agg = {};
    var bgdComments = [];

    for (var r = 1; r < dVals.length; r++) {
      var row = dVals[r];
      if (!row[2] || !row[3]) continue;
      var yKienRaw = String(row[18] || '').trim();
      var item = {
        maPhieu: String(row[0] || ''),
        thoiGian: String(row[1] || ''),
        khoa: String(row[2] || '').trim(),
        hoTenLanhDao: String(row[3] || '').trim(),
        chucVu: String(row[4] || '').trim(),
        viTriNguoiDien: String(row[5] || ''),
        scores: [
          Number(row[6] || 0), Number(row[7] || 0), Number(row[8] || 0), Number(row[9] || 0), Number(row[10] || 0),
          Number(row[11] || 0), Number(row[12] || 0), Number(row[13] || 0), Number(row[14] || 0), Number(row[15] || 0)
        ],
        tongDiem: Number(row[16] || 0),
        xepLoai: String(row[17] || ''),
        trangThai: String(row[19] || 'Hợp lệ').trim()
      };
      responses.push(item);
      if (isBgdMode && yKienRaw && item.trangThai !== 'Không hợp lệ') {
        bgdComments.push({
          khoa: item.khoa,
          hoTenLanhDao: item.hoTenLanhDao,
          viTri: item.viTriNguoiDien,
          thoiGian: item.thoiGian,
          noiDung: yKienRaw
        });
      }

      var key = item.khoa + '||' + item.hoTenLanhDao;
      if (!agg[key]) {
        agg[key] = {
          khoa: item.khoa,
          hoTenLanhDao: item.hoTenLanhDao,
          chucVu: item.chucVu,
          soPhieuHopLe: 0,
          soPhieuKhongHopLe: 0,
          sumTotal: 0,
          sumCriteria: [0,0,0,0,0,0,0,0,0,0],
          zeroCriteria: [0,0,0,0,0,0,0,0,0,0],
          yKienList: []
        };
      }
      if (item.trangThai === 'Không hợp lệ') {
        agg[key].soPhieuKhongHopLe++;
      } else {
        agg[key].soPhieuHopLe++;
        agg[key].sumTotal += item.tongDiem;
        for (var c = 0; c < 10; c++) {
          agg[key].sumCriteria[c] += item.scores[c];
          if (item.scores[c] === 0) agg[key].zeroCriteria[c]++;
        }
        if (item.yKien) {
          agg[key].yKienList.push({ thoiGian: item.thoiGian, viTri: item.viTriNguoiDien, noiDung: item.yKien });
        }
      }
    }

    var summaryByLeader = [];
    Object.keys(agg).forEach(function(k) {
      var a = agg[k];
      var n = a.soPhieuHopLe;
      var avgTotal = n > 0 ? Math.round((a.sumTotal / n) * 10) / 10 : 0;
      var avgCriteria = [];
      var zeroPct = [];
      var warnings = [];
      var criticalIdx = [5, 7, 8, 9];
      for (var c = 0; c < 10; c++) {
        var av = n > 0 ? Math.round((a.sumCriteria[c] / n) * 100) / 100 : 0;
        var zp = n > 0 ? Math.round((a.zeroCriteria[c] / n) * 1000) / 10 : 0;
        avgCriteria.push(av);
        zeroPct.push(zp);
        if (criticalIdx.indexOf(c) !== -1 && n > 0) {
          if (av < 6.0) warnings.push('TC' + (c + 1) + ' TB ' + av + ' (< 6,0)');
          if (zp >= 25) warnings.push('TC' + (c + 1) + ' có ' + zp + '% điểm 0 (≥ 25%)');
        }
      }
      summaryByLeader.push({
        khoa: a.khoa,
        hoTenLanhDao: a.hoTenLanhDao,
        chucVu: a.chucVu,
        soPhieuHopLe: n,
        soPhieuKhongHopLe: a.soPhieuKhongHopLe,
        tongDiemTB: avgTotal,
        xepLoai: n > 0 ? classifyScore(avgTotal) : 'Chưa có phiếu',
        avgCriteria: avgCriteria,
        zeroPctCriteria: zeroPct,
        canhBaoTrongYeu: warnings
      });
    });

    var shClosedRead = ss.getSheetByName(SHEET_CLOSED);
    var closedLeaders = [];
    if (shClosedRead && shClosedRead.getLastRow() > 1) {
      var clVals = shClosedRead.getDataRange().getValues();
      for (var cli = 1; cli < clVals.length; cli++) {
        if (!clVals[cli][0] || !clVals[cli][1]) continue;
        closedLeaders.push({
          khoa: String(clVals[cli][0]).trim(),
          hoTenLanhDao: String(clVals[cli][1]).trim(),
          chucVu: String(clVals[cli][2] || '').trim(),
          closedAt: String(clVals[cli][3] || '').trim(),
          ghiChu: String(clVals[cli][4] || '').trim()
        });
      }
    }

    var resultObj = {
      status: 'success',
      updatedAt: Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy HH:mm:ss'),
      departments: departments,
      summaryByLeader: summaryByLeader,
      totalResponses: responses.length,
      responses: responses,
      closedLeaders: closedLeaders
    };

    if (isBgdMode) {
      resultObj.bgdComments = bgdComments;
      var shBgd = ss.getSheetByName(SHEET_BGD);
      var bgdReviews = [];
      if (shBgd && shBgd.getLastRow() > 1) {
        var bVals = shBgd.getDataRange().getValues();
        for (var bi = 1; bi < bVals.length; bi++) {
          if (!bVals[bi][2] || !bVals[bi][3]) continue;
          bgdReviews.push({
            maKetLuan: String(bVals[bi][0] || ''),
            thoiGian: String(bVals[bi][1] || ''),
            khoa: String(bVals[bi][2] || '').trim(),
            hoTenLanhDao: String(bVals[bi][3] || '').trim(),
            chucVu: String(bVals[bi][4] || '').trim(),
            diemKhaoSat: bVals[bi][5],
            xepLoai: String(bVals[bi][6] || ''),
            kpi: String(bVals[bi][7] || ''),
            chatLuong: String(bVals[bi][8] || ''),
            suCo: String(bVals[bi][9] || ''),
            nhanSu3p: String(bVals[bi][10] || ''),
            giaiTrinh: String(bVals[bi][11] || ''),
            phieuDongY: Number(bVals[bi][12] || 0),
            phieuKhongDongY: Number(bVals[bi][13] || 0),
            ketLuan: String(bVals[bi][14] || ''),
            trinhHDTV: String(bVals[bi][15] || 'Không'),
            ghiChu: String(bVals[bi][16] || '')
          });
        }
      }
      resultObj.bgdReviews = bgdReviews;
    }

    return jsonResponse(resultObj);
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
