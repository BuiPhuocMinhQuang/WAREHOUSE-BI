# WAREHOUSE BI – Hệ thống quản lý kho hàng

Website quản lý kho hàng cho Công ty TNHH Đầu tư Sản xuất Thương mại Nguyễn Thành. Dự án sử dụng Node.js + Express, SQLite, HTML/CSS/JavaScript và thư viện `xlsx` để đọc/ghi Excel.

## 1. Chức năng
- Đăng nhập nhân viên và quản trị viên; mật khẩu được băm bằng bcrypt.
- Quản trị viên tạo/khóa tài khoản nhân viên.
- Quản lý hàng hóa, nhà cung cấp.
- Lập phiếu nhập/xuất; kiểm tra không cho xuất vượt tồn.
- Tự động cập nhật số lượng tồn.
- Import Excel `.xlsx` / `.xls` (tối đa 10 MB), đọc các sheet danh mục hàng, nhà cung cấp, nhập kho, xuất kho.
- Phân tích nhập/xuất theo tháng, tồn kho theo mặt hàng, cảnh báo tồn thấp.
- Xuất báo cáo tồn kho Excel.
- Dữ liệu lưu trong SQLite tại `db/warehouse.sqlite`, dùng chung cho các tài khoản truy cập cùng máy chủ.

## 2. Cài đặt trên Windows
1. Cài Node.js bản LTS (khuyến nghị Node 20 hoặc 22).
2. Giải nén folder dự án.
3. Sao chép `.env.example` thành `.env`; thay `SESSION_SECRET` và mật khẩu quản trị mặc định.
4. Mở Command Prompt/PowerShell tại folder `WAREHOUSE_BI`.
5. Chạy:
   ```bash
   npm install
   npm start
   ```
6. Mở trình duyệt tại `http://localhost:3000`.

## 3. Tài khoản demo
- Quản trị viên: `admin` / `Admin@12345`
- Nhân viên kho: `nhanvien` / `Kho@12345`

Đổi mật khẩu/tài khoản mặc định trước khi đưa vào sử dụng thật. Tài khoản nhân viên demo có quyền tạo phiếu, sửa danh mục và import Excel; chỉ quản trị viên được quản lý tài khoản.

## 4. Import Excel
File `data.xlsx` được kèm làm dữ liệu mẫu vật liệu xây dựng. Workbook cần có các sheet tương ứng:
- `Danh mục hàng hóa`: Mã hàng, Tên hàng hóa, Danh mục, Đơn vị tính, Tồn đầu kỳ, Mức tồn tối thiểu.
- `Nhập kho`: Mã phiếu, Ngày nhập, Mã hàng, Số lượng nhập, Mã NCC, Ghi chú.
- `Xuất kho`: Mã phiếu, Ngày xuất, Mã hàng, Số lượng xuất, Công trình sử dụng, Ghi chú.
- `Nhà cung cấp`: Mã NCC, Tên nhà cung cấp, Số điện thoại, Địa chỉ.

Tiêu đề bảng đặt ở dòng thứ hai (sau dòng tiêu đề lớn), giống file mẫu kèm theo. Khi import, hệ thống cập nhật danh mục và nhà cung cấp, thay thế toàn bộ giao dịch nhập/xuất hiện có bằng giao dịch trong workbook vừa import, sau đó tính lại tồn kho. Hãy sao lưu file/database trước khi import dữ liệu chính thức.

## 5. Cho nhân viên khác truy cập trong mạng nội bộ
- Cài và chạy server trên một máy tính luôn bật trong mạng công ty.
- Cho phép TCP port `3000` qua Windows Firewall trên máy chủ.
- Nhân viên truy cập `http://IP-MAY-CHU:3000` bằng trình duyệt trong cùng mạng LAN.
- Không dùng `localhost` trên máy nhân viên vì địa chỉ đó trỏ về chính máy của họ.

## 6. Lưu ý bảo mật và triển khai thật
Bản này phù hợp làm đồ án/demo hoặc chạy thử trong mạng nội bộ. Trước khi dùng với dữ liệu doanh nghiệp thật cần thay `SESSION_SECRET`, đổi mật khẩu mặc định, bật HTTPS và đặt `COOKIE_SECURE=true` khi triển khai HTTPS, thiết lập sao lưu SQLite, kiểm soát quyền import và kiểm thử phục hồi dữ liệu. Không nên mở trực tiếp port ra Internet nếu chưa có cấu hình bảo mật và vận hành phù hợp.

## 7. Cấu trúc thư mục
```text
WAREHOUSE_BI/
├── data.xlsx
├── server.js
├── package.json
├── README.md
├── .env.example
├── db/                 # SQLite và session được tạo khi chạy
├── uploads/            # Dự phòng cho file tải lên
└── public/
    ├── index.html
    ├── style.css
    └── app.js
```
