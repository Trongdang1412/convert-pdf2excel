# Hóa đơn PDF → Excel

Web app (Flask) chuyển hóa đơn GTGT điện tử dạng PDF thành file Excel.
Tài khoản đăng nhập và lịch sử chuyển đổi lưu trong PostgreSQL (hoặc SQLite khi chạy thử).

## Deploy lên VM (Docker + PostgreSQL có sẵn trên VM)

### 1. Tạo database trên Postgres của VM (làm 1 lần)

```bash
sudo -u postgres psql -c "CREATE USER pdf2excel WITH PASSWORD 'mat-khau-db';"
sudo -u postgres psql -c "CREATE DATABASE pdf2excel OWNER pdf2excel;"
```

Postgres chỉ cần nghe ở `127.0.0.1:5432` (mặc định) — container dùng `network_mode: host` nên kết nối thẳng qua localhost.

### 2. Lấy source code về VM

Repo public — không cần mật khẩu:

```bash
curl -L https://github.com/Trongdang1412/convert-pdf2excel/archive/refs/heads/main.tar.gz | tar xz
mv convert-pdf2excel-main convert-pdf2excel && cd convert-pdf2excel
```

(hoặc `git clone https://github.com/Trongdang1412/convert-pdf2excel.git` nếu VM có git)

### 3. Cấu hình và chạy

```bash
cp .env.example .env
nano .env        # SECRET_KEY, DATABASE_URL (mật khẩu DB ở bước 1), ADMIN_PASSWORD
docker compose up -d --build
docker compose logs -f        # xem log, Ctrl+C để thoát
```

Mở `http://<ip-vm>:8000`, đăng nhập bằng `ADMIN_USERNAME` / `ADMIN_PASSWORD`.
Lúc khởi động container tự tạo bảng và tài khoản admin đầu tiên. Nếu VM có firewall: `sudo ufw allow 8000/tcp`.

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
# tải lại source như bước 2 (giữ nguyên file .env), rồi:
docker compose up -d --build
pg_dump -h 127.0.0.1 -U pdf2excel pdf2excel > backup_$(date +%F).sql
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
