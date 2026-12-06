# Hóa đơn PDF → Excel

Web app (Flask) chuyển hóa đơn GTGT điện tử dạng PDF thành file Excel.
Tài khoản đăng nhập và lịch sử chuyển đổi lưu trong PostgreSQL (hoặc SQLite khi chạy thử).

## Deploy lên server (Docker Compose — khuyên dùng)

Server cần Docker + Docker Compose.

```bash
git clone <repo> pdf2excel && cd pdf2excel     # hoặc scp/rsync thư mục lên server
cp .env.example .env
nano .env        # đổi SECRET_KEY, POSTGRES_PASSWORD, ADMIN_PASSWORD
docker compose up -d --build
```

Mở `http://<ip-server>:8000`, đăng nhập bằng `ADMIN_USERNAME` / `ADMIN_PASSWORD` trong `.env`.

Compose chạy 2 container:
- `db`: PostgreSQL 16, dữ liệu trong volume `pgdata` (không mất khi rebuild).
- `web`: gunicorn 3 worker, cổng 8000. Lúc khởi động tự tạo bảng + tài khoản admin đầu tiên.

### Quản lý tài khoản

```bash
docker compose exec web flask --app app create-user ketoan1          # hỏi mật khẩu
docker compose exec web flask --app app create-user sep --admin
docker compose exec web flask --app app set-password ketoan1
docker compose exec web flask --app app set-active ketoan1 false     # khóa
docker compose exec web flask --app app list-users
```

### Cập nhật code / sao lưu

```bash
docker compose up -d --build                                         # sau khi kéo code mới
docker compose exec db pg_dump -U pdf2excel pdf2excel > backup.sql   # backup
```

### HTTPS (tùy chọn)

Đặt Nginx/Caddy phía trước, proxy tới `127.0.0.1:8000`, rồi đặt `SESSION_COOKIE_SECURE=1` trong `.env`.
Với Nginx nhớ tăng `client_max_body_size 100M;` để upload nhiều PDF.

## Chạy thử trên máy (không cần Postgres)

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python app.py
```

Không đặt `DATABASE_URL` thì dùng SQLite tại `data/app.db`, tài khoản `admin` / `admin123`.
Muốn dùng Postgres local: `DATABASE_URL=postgresql://user:pass@localhost:5432/pdf2excel .venv/bin/python app.py`.

## Dữ liệu lưu trong DB

| Bảng | Nội dung |
|---|---|
| `users` | tên đăng nhập, mật khẩu (hash), admin, khóa/mở, lần đăng nhập cuối |
| `conversions` | ai convert, lúc nào, số file, số file đọc đủ, tên các file, file Excel kết quả |

File Excel được giữ `KEEP_DAYS` ngày (mặc định 7) để tải lại từ mục Lịch sử, sau đó tự xóa (dòng lịch sử vẫn còn).
File PDF upload **không** được lưu — chỉ đọc trong RAM rồi bỏ.

## Cấu trúc code

| File | Vai trò |
|---|---|
| `invoice_parser.py` | Đọc chữ trong PDF (pdfplumber) và tách các trường bằng regex. Danh sách trường ở `FIELDS`. |
| `excel_writer.py` | Tạo file .xlsx (định dạng số, ngày, dòng tổng SUM, cột ghi chú lỗi). |
| `models.py` | Bảng `users`, `conversions` (SQLAlchemy). |
| `app.py` | Đăng nhập, dashboard, API `/api/convert`, tải file, lệnh CLI quản lý user. |

## Thêm trường custom

1. Thêm `Field("ma_truong", "Nhãn cột Excel", "text|number|date")` vào `FIELDS` trong `invoice_parser.py`.
2. Trong `parse_text`, gán `r["ma_truong"] = _find(r"Nhãn trên hóa đơn{_COLON}([^\n]+)", t)`.

Trường mới tự hiện thành checkbox trên dashboard.

## Giới hạn

- Chỉ đọc được PDF có lớp chữ (hóa đơn điện tử). PDF scan/ảnh sẽ được ghi chú "cần OCR".
- Hóa đơn có nhiều mức thuế suất: cột thuế suất ghi dạng `8%; 10%`, tiền thuế lấy dòng tổng tiền thuế.
# convert-pdf2excel
