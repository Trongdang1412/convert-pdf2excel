"""Web app: đăng nhập -> upload PDF hóa đơn -> Convert -> tải Excel.

Cấu hình qua biến môi trường (xem .env.example):
  DATABASE_URL    postgresql://user:pass@host:5432/db  (mặc định: SQLite file data/app.db)
  SECRET_KEY      bắt buộc khi chạy nhiều worker / deploy
  ADMIN_USERNAME, ADMIN_PASSWORD   tạo tài khoản admin lần đầu (khi bảng users trống)
  KEEP_DAYS       số ngày giữ file Excel trong DB (mặc định 7)
  MAX_UPLOAD_MB   giới hạn dung lượng 1 lần upload (mặc định 100)
"""
from __future__ import annotations

import os
import secrets
from datetime import date, datetime, timedelta
from functools import wraps
from io import BytesIO
from pathlib import Path

import click
from flask import (Flask, abort, flash, g, jsonify, redirect, render_template,
                   request, send_file, session, url_for)

from excel_writer import build_workbook
from invoice_parser import FIELDS, expand_rows, parse_invoice
from models import Conversion, User, db, utcnow

BASE_DIR = Path(__file__).resolve().parent


def _database_url() -> str:
    url = os.environ.get("DATABASE_URL", "").strip()
    if not url:
        (BASE_DIR / "data").mkdir(exist_ok=True)
        return f"sqlite:///{BASE_DIR / 'data' / 'app.db'}"
    # Dùng driver psycopg 3 cho mọi dạng URL postgres
    for prefix in ("postgres://", "postgresql://"):
        if url.startswith(prefix):
            return "postgresql+psycopg://" + url[len(prefix):]
    return url


app = Flask(__name__)
app.config.update(
    SECRET_KEY=os.environ.get("SECRET_KEY") or secrets.token_hex(32),
    SQLALCHEMY_DATABASE_URI=_database_url(),
    SQLALCHEMY_ENGINE_OPTIONS={"pool_pre_ping": True},
    MAX_CONTENT_LENGTH=int(os.environ.get("MAX_UPLOAD_MB", "100")) * 1024 * 1024,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get("SESSION_COOKIE_SECURE", "0") == "1",
    PERMANENT_SESSION_LIFETIME=timedelta(hours=12),
)
KEEP_DAYS = int(os.environ.get("KEEP_DAYS", "7"))
db.init_app(app)


# ---------------------------------------------------------------- DB setup & CLI

def init_db() -> None:
    db.create_all()
    u, p = os.environ.get("ADMIN_USERNAME", "admin"), os.environ.get("ADMIN_PASSWORD")
    if p and not db.session.query(User.id).first():
        admin = User(username=u, is_admin=True)
        admin.set_password(p)
        db.session.add(admin)
        db.session.commit()
        print(f"Đã tạo tài khoản admin '{u}'")


@app.cli.command("init-db")
def init_db_cmd():
    """Tạo bảng và tài khoản admin đầu tiên (từ ADMIN_USERNAME/ADMIN_PASSWORD)."""
    init_db()
    print("DB sẵn sàng:", db.engine.url.render_as_string(hide_password=True))


@app.cli.command("create-user")
@click.argument("username")
@click.option("--admin", is_flag=True, help="Cấp quyền admin")
@click.password_option()
def create_user(username, admin, password):
    """Tạo tài khoản mới."""
    if User.query.filter_by(username=username).first():
        raise click.ClickException("Tài khoản đã tồn tại")
    u = User(username=username, is_admin=admin)
    u.set_password(password)
    db.session.add(u)
    db.session.commit()
    print("Đã tạo", username)


@app.cli.command("set-password")
@click.argument("username")
@click.password_option()
def set_password(username, password):
    """Đổi mật khẩu."""
    u = User.query.filter_by(username=username).first() or abort(404)
    u.set_password(password)
    db.session.commit()
    print("Đã đổi mật khẩu cho", username)


@app.cli.command("set-active")
@click.argument("username")
@click.argument("active", type=bool)
def set_active(username, active):
    """Khóa / mở khóa tài khoản: set-active <user> false|true"""
    u = User.query.filter_by(username=username).first()
    if not u:
        raise click.ClickException("Không có tài khoản này")
    u.is_active = active
    db.session.commit()
    print(username, "->", "hoạt động" if active else "đã khóa")


@app.cli.command("list-users")
def list_users():
    for u in User.query.order_by(User.id):
        last = u.last_login_at.strftime("%Y-%m-%d %H:%M") if u.last_login_at else "-"
        print(f"{u.id:>3}  {u.username:<20} admin={u.is_admin!s:<5} active={u.is_active!s:<5} last_login={last}")


# ---------------------------------------------------------------- auth

def login_required(view):
    @wraps(view)
    def wrapper(*a, **kw):
        uid = session.get("uid")
        user = db.session.get(User, uid) if uid else None
        if not user or not user.is_active:
            session.clear()
            if request.path.startswith("/api/"):
                return jsonify(error="Phiên đăng nhập đã hết hạn"), 401
            return redirect(url_for("login", next=request.path))
        g.user = user
        return view(*a, **kw)
    return wrapper


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        u = User.query.filter_by(username=request.form.get("username", "").strip()).first()
        if u and u.is_active and u.check_password(request.form.get("password", "")):
            session.clear()
            session.permanent = True
            session["uid"] = u.id
            u.last_login_at = utcnow()
            db.session.commit()
            nxt = request.args.get("next", "")
            return redirect(nxt if nxt.startswith("/") and not nxt.startswith("//") else url_for("dashboard"))
        flash("Sai tên đăng nhập hoặc mật khẩu")
    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


# ---------------------------------------------------------------- pages & API

def _history(user: User, limit: int = 20):
    return (Conversion.query.filter_by(user_id=user.id)
            .order_by(Conversion.created_at.desc()).limit(limit).all())


@app.route("/")
@login_required
def dashboard():
    return render_template("dashboard.html", fields=FIELDS, user=g.user.username,
                           history=_history(g.user), keep_days=KEEP_DAYS)


def _json_value(v):
    if isinstance(v, date):
        return v.strftime("%d/%m/%Y")
    return v


def _purge_old_files() -> None:
    """Xóa bytes Excel quá hạn (giữ lại dòng lịch sử)."""
    cutoff = utcnow() - timedelta(days=KEEP_DAYS)
    Conversion.query.filter(Conversion.created_at < cutoff, Conversion.has_file.is_(True)).update(
        {Conversion.xlsx: None, Conversion.has_file: False}, synchronize_session=False)


@app.post("/api/convert")
@login_required
def convert():
    files = [f for f in request.files.getlist("files") if f and f.filename]
    if not files:
        return jsonify(error="Chưa chọn file PDF nào"), 400
    valid_keys = {f.key for f in FIELDS}
    keys = [k for k in request.form.getlist("fields") if k in valid_keys] or [f.key for f in FIELDS if f.default]

    rows = []
    for f in files:
        name = os.path.basename(f.filename)
        if not name.lower().endswith(".pdf"):
            rows.append({"file_name": name, "errors": ["Không phải file PDF"]})
            continue
        rows.append(parse_invoice(BytesIO(f.read()), name))

    xlsx = build_workbook(rows, keys)
    ok = sum(1 for r in rows if not r.get("errors"))
    conv = Conversion(
        token=secrets.token_urlsafe(24), user_id=g.user.id,
        file_count=len(rows), ok_count=ok,
        file_names="\n".join(r["file_name"] for r in rows),
        out_name=f"hoa_don_{datetime.now():%Y%m%d_%H%M%S}.xlsx", xlsx=xlsx,
    )
    db.session.add(conv)
    _purge_old_files()
    db.session.commit()

    return jsonify(
        columns=[{"key": f.key, "label": f.label} for f in FIELDS if f.key in keys],
        rows=[{k: _json_value(r.get(k)) for k in keys} | {"errors": r.get("errors", []), "stt": i}
              for i, inv in enumerate(rows, start=1) for r in expand_rows(inv)],
        ok=ok, total=len(rows),
        download_url=url_for("download", token=conv.token),
    )


@app.get("/download/<token>")
@login_required
def download(token):
    conv = Conversion.query.filter_by(token=token).first()
    if not conv or (conv.user_id != g.user.id and not g.user.is_admin):
        abort(404)
    if not conv.has_file or conv.xlsx is None:
        abort(410, description="File đã hết hạn lưu trữ")
    return send_file(BytesIO(conv.xlsx), as_attachment=True, download_name=conv.out_name,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.delete("/api/conversions/<token>")
@login_required
def delete_conversion(token):
    """Xóa 1 dòng lịch sử (kèm file Excel). Chỉ chủ sở hữu hoặc admin."""
    conv = Conversion.query.filter_by(token=token).first()
    if not conv or (conv.user_id != g.user.id and not g.user.is_admin):
        return jsonify(error="Không tìm thấy lần chuyển đổi này"), 404
    db.session.delete(conv)
    db.session.commit()
    return jsonify(ok=True)


@app.get("/healthz")
def healthz():
    db.session.execute(db.text("SELECT 1"))
    return "ok"


@app.errorhandler(413)
def too_large(_):
    return jsonify(error=f"Tổng dung lượng vượt quá {app.config['MAX_CONTENT_LENGTH'] // 1024 // 1024} MB"), 413


@app.template_filter("vn_time")
def vn_time(dt: datetime) -> str:
    # DB lưu UTC; hiển thị giờ Việt Nam
    return (dt + timedelta(hours=7)).strftime("%d/%m/%Y %H:%M") if dt else ""


if __name__ == "__main__":
    with app.app_context():
        os.environ.setdefault("ADMIN_PASSWORD", "admin123")  # chỉ cho chạy thử local
        init_db()
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", "5000")), debug=False)
