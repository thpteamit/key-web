# THP KEY Management - Web Application

## Mô tả
Web application quản lý key/license với đầy đủ chức năng tương tự như phần mềm desktop hiện tại.

## Tính năng chính

### 🔐 Xác thực & Phân quyền
- **Đăng nhập**: Hệ thống xác thực an toàn với MD5 hash
- **Phân quyền**: Admin và User với quyền hạn khác nhau
- **Session**: Quản lý phiên đăng nhập tự động

### 🔑 Quản lý Key
- **Tạo key**: Hỗ trợ nhiều loại phần mềm (Cubase v2, PC, PR, GD)
- **Thời hạn đa dạng**: 7  ngày, 1 tháng, 3 tháng, 6 tháng, 1 năm, vĩnh viễn
- **Kiểm tra trùng lặp**: Tự động kiểm tra serial main
- **Xem danh sách**: Hiển thị, tìm kiếm, lọc key
- **Copy key**: Một click copy vào clipboard
- **Xóa key**: Chỉ admin hoặc người tạo mới có quyền xóa

### 💰 Hệ thống Points
- **Trừ points**: Tự động trừ points khi tạo key (trừ admin)
- **Bảng giá**: Từ 0-24 points tùy thời hạn
- **Theo dõi**: Hiển thị points realtime

### 👥 Quản lý User (Admin)
- **Thêm user**: Tạo tài khoản mới với role và points
- **Chỉnh sửa**: Cập nhật thông tin, đổi mật khẩu, điều chỉnh points
- **Xóa user**: Xóa tài khoản (trừ chính mình)
- **Phân quyền**: Gán role Admin hoặc User

### 📊 Dashboard & Thống kê
- **Tổng quan**: Số key tổng, đang hoạt động, hết hạn
- **Thống kê cá nhân**: Key đã tạo, points còn lại
- **Thao tác nhanh**: Các nút chức năng chính

### 🎨 Giao diện
- **Responsive**: Tương thích mọi thiết bị
- **Modern UI**: Bootstrap 5 + Font Awesome
- **Glassmorphism**: Hiệu ứng kính trong suốt đẹp mắt
- **Dark theme**: Giao diện tối chuyên nghiệp

## Cài đặt

### Yêu cầu
- Python 3.7+
- Firebase Admin SDK
- Key.json file (Firebase credentials)

### Cách cài đặt
1. **Clone/Download** source code
2. **Chạy file run.bat** (Windows) hoặc cài đặt thủ công:
   ```bash
   pip install -r requirements.txt
   python app.py
   ```
3. **Truy cập**: http://localhost:5000

## Cấu trúc thư mục
```
web-app/
├── app.py                 # Flask application chính
├── requirements.txt       # Dependencies
├── run.bat               # Script chạy nhanh
├── README.md             # Tài liệu này
└── templates/            # HTML templates
    ├── base.html         # Layout cơ bản
    ├── login.html        # Trang đăng nhập
    ├── dashboard.html    # Dashboard
    ├── generate_key.html # Tạo key
    ├── view_keys.html    # Xem key
    ├── users.html        # Quản lý user
    ├── add_user.html     # Thêm user
    ├── edit_user.html    # Sửa user
    └── profile.html      # Thông tin cá nhân
```

## API Endpoints

### Authentication
- `GET /` - Redirect to login/dashboard
- `GET /login` - Trang đăng nhập
- `POST /login` - Xử lý đăng nhập
- `GET /logout` - Đăng xuất

### Dashboard
- `GET /dashboard` - Trang chủ với thống kê

### Key Management
- `GET /generate_key` - Trang tạo key
- `POST /generate_key` - Xử lý tạo key
- `GET /view_keys` - Xem danh sách key
- `GET /delete_key/<key_id>` - Xóa key

### User Management (Admin only)
- `GET /users` - Danh sách user
- `GET /add_user` - Trang thêm user
- `POST /add_user` - Xử lý thêm user
- `GET /edit_user/<user_id>` - Trang sửa user
- `POST /edit_user/<user_id>` - Xử lý sửa user
- `GET /delete_user/<user_id>` - Xóa user

### API
- `GET /api/check_serial` - Kiểm tra serial main
- `GET /profile` - Thông tin cá nhân

## Bảng giá Points
| Thời hạn | Points | Mô tả |
|----------|--------|-------|
| 7  ngày | 0 | Dùng thử miễn phí |
| 1 tháng | 1 | Gói cơ bản |
| 3 tháng | 3 | Gói phổ biến |
| 6 tháng | 6 | Gói nâng cao |
| 1 năm | 12 | Gói tiết kiệm |
| Vĩnh viễn | 24 | Gói cao cấp |

## Tính năng bảo mật
- **MD5 Password Hash**: Tương thích với hệ thống cũ
- **Session Management**: Tự động expire sau 24h
- **Input Validation**: Kiểm tra dữ liệu đầu vào
- **CSRF Protection**: Bảo vệ form submission
- **Role-based Access**: Phân quyền theo vai trò

## Tính năng nâng cao
- **Auto-refresh**: Tự động refresh trạng thái key
- **Copy to Clipboard**: Copy key một click
- **Search & Filter**: Tìm kiếm và lọc mạnh mẽ
- **Toast Notifications**: Thông báo đẹp mắt
- **Responsive Design**: Tối ưu mọi thiết bị

## Troubleshooting

### Lỗi Firebase
- Kiểm tra file `key.json` trong thư mục gốc
- Đảm bảo Firebase Database URL đúng

### Lỗi Dependencies
- Chạy: `pip install -r requirements.txt`
- Cập nhật pip: `python -m pip install --upgrade pip`

### Lỗi Port
- Mặc định chạy port 5000
- Thay đổi trong `app.py`: `app.run(port=8080)`

## Tác giả
Phiên bản web của THP KEY Management System

## License
Private - Chỉ sử dụng nội bộ
