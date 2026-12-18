# Hướng dẫn cài đặt – QR chuyển khoản thu ngân (nhiều chi nhánh)

## Các file

| File | Chỗ để | Dùng cho |
|---|---|---|
| `index.html`, `common.js`, `style.css`, `admin.html` | GitHub (repository `qr-thungan`) | Trang thu ngân, điện thoại, admin |
| `Code.gs` | Google Sheets → Apps Script | Máy chủ lưu dữ liệu |

## Bước 1 – Tạo nơi lưu dữ liệu trên Google Drive (làm 1 lần)

1. Vào drive.google.com bằng tài khoản Google của phòng khám → **Mới → Google Trang tính**, đặt tên `QR Thu Ngan - Du lieu`.
2. Trong Sheet: **Tiện ích mở rộng → Apps Script**. Xoá hết code có sẵn, dán toàn bộ nội dung `Code.gs`, bấm **Lưu**.
3. Ở ô chọn hàm phía trên, chọn **setup** → bấm **Chạy**. Google hỏi quyền: chọn tài khoản → *Nâng cao* → *Đi tới... (không an toàn)* → **Cho phép**. (Đây là script của chính anh/chị nên an toàn.)
4. Quay lại Sheet sẽ thấy các trang: Config, ChiNhanh, Quay, ThuNgan, Buoi, GiaoDich.
   - Trang **Config**: `maTruyCap` (mã cho máy thu ngân) và `matKhauAdmin` (mặc định `admin123`) → **đổi mật khẩu admin ngay**.
5. Trong Apps Script: **Triển khai (Deploy) → Tùy chọn triển khai mới → loại Ứng dụng web**
   - Thực thi với tư cách: **Tôi**
   - Người có quyền truy cập: **Bất kỳ ai**
   - Bấm Triển khai → sao chép **URL ứng dụng web** (dạng `https://script.google.com/macros/s/.../exec`).

> Khi sửa `Code.gs` sau này: **Triển khai → Quản lý triển khai → ✏ → Phiên bản: Mới → Triển khai** (giữ nguyên URL).

## Bước 2 – Cập nhật GitHub

Vào repository `qr-thungan` → **Add file → Upload files** → kéo 4 file `index.html`, `common.js`, `style.css`, `admin.html` → **Commit**. Đợi 1–2 phút.

## Bước 3 – Admin cấu hình

Mở `https://<tên-github>.github.io/qr-thungan/admin.html` → nhập URL ứng dụng web + mật khẩu admin.

Tab **Cấu hình**:
- **Chi nhánh**: mã CN, tên, mã ngân hàng (BIDV = 970418), số tài khoản, tên tài khoản.
- **Quầy**: mã quầy + mã CN.
- **Người thu ngân**: họ tên + mã CN.
- **Buổi**: Sáng 00:00–12:00, Chiều 12:00–23:59 (sửa tuỳ ý).
- Ghi lại **Mã truy cập** hiển thị ở đầu trang.

## Bước 4 – Gửi link cho từng quầy

Trang admin → **Cấu hình → Quầy thu ngân** → bấm **🔗 Link quầy** ở quầy cần gửi:
1. **Link cho máy tính thu ngân**: gửi cho nhân viên quầy (Zalo). Nhân viên mở link là vào thẳng màn hình tạo QR của quầy, không cần cài đặt gì. Nên lưu link vào Bookmark/Desktop.
2. **Link / mã QR cho điện thoại** của quầy: mở trên điện thoại hiển thị QR cho khách.

Lần đầu vào, nhân viên chọn tên mình (hoặc bấm **+ Thêm tên của tôi**). Trang có nút **❓ Hướng dẫn** cho người mới.

> Lần cập nhật này `Code.gs` có thêm chức năng "Thêm tên": dán lại `Code.gs` vào Apps Script → **Triển khai → Quản lý triển khai → ✏ → Phiên bản: Mới → Triển khai**.

## Sử dụng hằng ngày

- **Thu ngân**: chọn tên mình, nhập mã BN – họ tên – số tiền → Enter.
- **Cuối buổi**: tab **Tổng hợp buổi** → chọn buổi, người thu → **In bàn giao** hoặc **Tải file Excel**.
- **Admin**: tab **Tổng quan** xem tổng tiền theo chi nhánh / quầy / người thu.
  Tab **Dò sổ phụ**: tải file Excel lịch sử giao dịch từ BIDV (có thể chọn nhiều file) → xem kết quả → **Lưu kết quả đối chiếu**.

### Trạng thái giao dịch
- **Chờ**: mới tạo QR, chưa đối chiếu.
- **Đã nhận**: tìm thấy trong sổ phụ, đúng số tiền (hoặc thu ngân bấm tay).
- **Lệch tiền**: thấy nội dung nhưng số tiền khác.
- **Chưa thấy**: sổ phụ của ngày đó không có khoản tiền tương ứng.

Có thể dò lại nhiều lần (VD: khách chuyển trễ), các giao dịch đã khớp sẽ được giữ nguyên.

## Phím tắt F9 cho Trinasoft (không cần gõ tay)

1. Trên máy thu ngân cài **AutoHotkey v2** (autohotkey.com → Download v2).
2. Mở link quầy → bấm **⌨ Phím tắt F9** → tải file `QR_<CN>_<Quầy>.ahk` (đã gắn sẵn mã quầy) → chép ra Desktop → bấm đúp để chạy.
   Muốn tự chạy khi bật máy: bấm Windows+R, gõ `shell:startup`, chép file vào thư mục mở ra.
3. Trong Trinasoft, ở cửa sổ thu tiền (BHYT hoặc Dịch vụ) đang có bệnh nhân → bấm **F9**.
   Phím tắt đọc **Mã BN** (lấy 4 số cuối), **Họ và tên**, **BN trả** của cửa sổ đang ở trên cùng → trang QR tự tạo mã và đẩy sang điện thoại.
4. Trang QR của quầy phải đang mở và đã chọn tên người thu.

## Theo dõi thao tác (theodoi.html)

**Cập nhật máy chủ (1 lần):** dán `Code.gs` mới vào Apps Script → Lưu → chọn hàm **setup** → **Chạy** (tạo trang `May`, `Phien` và lịch dọn dữ liệu cũ; Google hỏi thêm quyền "chạy theo lịch" → Cho phép) → **Triển khai → Quản lý triển khai → ✏ → Phiên bản mới → Triển khai**.

**Mở trang:** `https://<tên-github>.github.io/qr_thu_ngan/theodoi.html` (hoặc nút 📊 trong trang admin), đăng nhập bằng mật khẩu admin.

**Cài lên từng máy (1 cú bấm):** tab *Cài đặt theo dõi* → *Tải file cài đặt (.bat)* → chép sang máy → bấm đúp. File có sẵn AutoHotkey v2 (không cần tải), tự cài chạy ngầm, tự chạy khi bật máy. Đặt tên vị trí máy bằng nút ✏ trên trang Theo dõi; chi nhánh tự nhận theo IP nhà mạng (cột `ip` của Chi nhánh) hoặc được gợi ý.

- Máy gửi dữ liệu mỗi 1 phút. Tạm dừng / đổi tên vị trí / thoát: bấm phải biểu tượng H ở khay hệ thống.
- Admin đổi tên vị trí, chi nhánh của máy bằng nút ✏ trên thẻ máy.
- Tuỳ chọn ghi nội dung ô, ghi phần mềm khác, số ngày lưu: tab *Cài đặt theo dõi*. Ô mật khẩu không bao giờ được ghi.

## Cài bằng lệnh PowerShell (không cần chép file)

Trang Theo dõi → Cài đặt theo dõi → mục **Cách 2**: chọn chi nhánh, (tuỳ chọn) tích "Chạy ẩn", bấm **Sao chép lệnh cài**. Trên máy con mở **PowerShell** rồi dán, Enter. Lệnh tự tải AutoHotkey + chương trình, cài tự chạy khi bật máy, chạy ngay.

- **Chạy ẩn**: không có biểu tượng khay. Chỉ gỡ được bằng lệnh gỡ.
- **Gỡ bỏ / tắt**: dán **lệnh gỡ** (`iwr -useb '<base>/uninstall.ps1'|iex`) vào PowerShell của máy đó — dừng chương trình, xoá khỏi khởi động, xoá thư mục %APPDATA%\QRTheoDoi.
- **Tạm tắt 1 lần (không gỡ):** `Get-CimInstance Win32_Process -Filter "Name='AutoHotkey64.exe'" | ? { $_.CommandLine -like '*GhiNhanThaoTac*' } | % { Stop-Process $_.ProcessId -Force }`

## Máy Windows 7 (cài tay)

Lệnh PowerShell và file .bat KHÔNG chạy trên Win 7 (PowerShell quá cũ). Cài tay:
1. Tải **AutoHotkey v2** từ autohotkey.com (file AutoHotkey_2.x_setup.exe), cài bình thường (tự chọn 32/64-bit).
2. Trên trang Theo dõi → Cài đặt theo dõi → chọn chi nhánh → bấm **tải file .ahk** (dòng "Muốn cài tay"). File đã điền sẵn máy chủ + mã + chi nhánh.
3. Bấm đúp file .ahk để chạy (biểu tượng H ở khay). Lần đầu gõ tên vị trí máy.
4. Tự chạy khi bật máy: Windows+R → `shell:startup` → chép file .ahk vào.

Lưu ý TLS: Win 7 cần có bản cập nhật TLS 1.2 (KB3140245) để gửi dữ liệu lên Google. Máy Win 7 đã cập nhật đầy đủ thường đã có. Nếu máy hiện trong danh sách nhưng không cập nhật số liệu, chạy Windows Update rồi thử lại.

## Ghi phím gõ (tùy chọn, để tìm quy luật tự động hoá)

Tab Cài đặt theo dõi có 3 mức, bật tắt bất cứ lúc nào (máy con nhận trong 1 phút):
- **Ghi nội dung ô**: lưu giá trị TRƯỚC → SAU khi sửa mỗi ô (đủ cho hầu hết phân tích; ô mật khẩu không ghi).
- **Ghi phần mềm khác**: tên app + tiêu đề cửa sổ ngoài Trinasoft.
- **Ghi toàn bộ phím gõ trong Trinasoft**: lưu chuỗi phím gõ, CHỈ khi cửa sổ Trinasoft đang active, KHÔNG ghi ô mật khẩu, KHÔNG ghi app khác. Dùng để tìm quy luật nhập liệu; phân tích xong nên tắt. Thông báo cho nhân viên khi bật.

## Ghi chi tiết để tự động hoá (tùy chọn)
Tab Cài đặt theo dõi → "Ghi chi tiết để tự động hoá". Khi bật, nhật ký thêm:
- Vòng đời cửa sổ Trinasoft: "Mở cửa sổ [tiêu đề]" và "Đóng cửa sổ [tiêu đề] sau Ns".
- Mã định danh ô/nút: ClassNN + vị trí {Edit5 @x,y WxH} để nhắm đúng khi viết script tự động.
Bật mức này + "Ghi nội dung ô" + "Ghi phím gõ", làm mẫu quy trình 3-5 lần, rồi gửi nhật ký để dựng tự động hoá.
