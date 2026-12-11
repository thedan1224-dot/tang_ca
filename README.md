# Chấm công tăng ca – Phòng KSCL (GitHub Pages + Google Sheet)

Web chạy trên GitHub Pages. Mỗi người đăng nhập bằng **Mã NV + PIN**, bấm **Gửi** thì dữ liệu ghi vào Google Sheet. Danh sách tăng ca nằm ở **tab riêng**, ai đăng nhập chỉ thấy bản ghi của chính mình (vai trò **QL** thấy cả phòng). Nhiều người gửi cùng lúc được nhờ `LockService` xếp hàng.

## Bước 1 – Tạo Google Sheet và Apps Script
1. Tạo Google Sheet mới (ví dụ "Chấm công tăng ca KSCL").
2. **Tiện ích mở rộng → Apps Script**, xóa code mẫu, dán toàn bộ `Code.gs`.
3. Chọn hàm `doGet` rồi bấm **Chạy** một lần (cấp quyền khi Google hỏi). Việc này tạo sẵn sheet `NhanVien` và `TangCa`.
4. **Triển khai → Tùy chọn triển khai mới → Ứng dụng web**:
   - Thực thi bằng: **Tôi (Me)**
   - Người có quyền truy cập: **Bất kỳ ai (Anyone)**
5. Copy **URL ứng dụng web** (`https://script.google.com/macros/s/.../exec`).

> Sửa `Code.gs` về sau: **Quản lý triển khai → Sửa → Phiên bản mới**, URL cũ mới nhận code mới.

## Bước 2 – Khai báo nhân viên (sheet `NhanVien`)
| Mã NV | Họ tên | Bộ phận | PIN | Vai trò |
|---|---|---|---|---|
| NV001 | Nguyễn Văn A | KSCL | 1111 | NV |
| QL01 | Trưởng phòng KSCL | KSCL | 9999 | QL |

- Xóa 2 dòng mẫu, nhập danh sách nhân viên thật. Mỗi người một **PIN** riêng (4–8 chữ số); nhân viên tự đổi được bằng nút **Đổi PIN**.
- **NV**: chỉ gửi và xem bản ghi của mình. **QL**: xem cả phòng, có tab Tổng hợp, xóa được mọi bản ghi.
- Ai cũng có thể chọn **một hoặc nhiều nhân viên** khi gửi (cùng giờ, cùng nội dung); mỗi người một dòng trong sheet. Cột **Người nhập** ghi người bấm Gửi. Người nhập cũng thấy và xóa được các dòng mình đã nhập hộ.
- Sai PIN 5 lần sẽ bị khóa 10 phút.

## Bước 3 – Gắn URL vào web và đưa lên GitHub
1. Trong `index.html` sửa `const API_URL = '...'` thành URL ở bước 1.
2. Tạo repository GitHub, upload `index.html`. **Settings → Pages → Deploy from a branch → main / (root)**.
3. Gửi link `https://<tên-github>.github.io/<tên-repo>/` cho nhân viên phòng KSCL.

## Lưu ý bảo mật
- **Chỉ chia sẻ file Google Sheet cho trưởng phòng/người quản lý.** Ai mở được Sheet đều đọc được toàn bộ dữ liệu và PIN trong sheet `NhanVien`. Phân quyền "tên ai người ấy thấy" chỉ áp dụng trên web.
- Nên để repository GitHub ở chế độ **Private** nếu gói của bạn cho phép dùng Pages với repo private. File `index.html` chỉ chứa URL API, không chứa dữ liệu hay PIN.
- Bản ghi bị xóa chỉ được đánh dấu `DELETED` trong sheet `TangCa` (giữ làm bản sao lưu), web không hiển thị nữa.
- Mất mạng: bản ghi được giữ trên máy (nền vàng) và tự gửi lại; mỗi bản ghi có ID riêng nên không bị trùng.

- Sửa bản ghi: bấm nút Sửa trên từng dòng; hệ thống ghi cột Sửa lúc và Nội dung sửa (cũ → mới, ai sửa).
