from __future__ import annotations

from datetime import datetime, timezone

from flask_sqlalchemy import SQLAlchemy
from sqlalchemy.orm import deferred
from werkzeug.security import check_password_hash, generate_password_hash

db = SQLAlchemy()


def utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


class User(db.Model):
    __tablename__ = "users"

    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False, index=True)
    password_hash = db.Column(db.String(255), nullable=False)
    is_admin = db.Column(db.Boolean, nullable=False, default=False)
    is_active = db.Column(db.Boolean, nullable=False, default=True)
    created_at = db.Column(db.DateTime, nullable=False, default=utcnow)
    last_login_at = db.Column(db.DateTime)

    def set_password(self, password: str) -> None:
        self.password_hash = generate_password_hash(password)

    def check_password(self, password: str) -> bool:
        return check_password_hash(self.password_hash, password)


class Conversion(db.Model):
    """Một lần bấm Convert. File Excel lưu trong DB để mọi worker đều tải được."""
    __tablename__ = "conversions"

    id = db.Column(db.Integer, primary_key=True)
    token = db.Column(db.String(64), unique=True, nullable=False, index=True)
    user_id = db.Column(db.Integer, db.ForeignKey("users.id", ondelete="CASCADE"), nullable=False, index=True)
    created_at = db.Column(db.DateTime, nullable=False, default=utcnow, index=True)
    file_count = db.Column(db.Integer, nullable=False, default=0)
    ok_count = db.Column(db.Integer, nullable=False, default=0)
    file_names = db.Column(db.Text, nullable=False, default="")  # mỗi tên 1 dòng
    out_name = db.Column(db.String(255), nullable=False)
    # deferred: không tải bytes Excel khi chỉ liệt kê lịch sử; NULL = đã hết hạn lưu trữ
    xlsx = deferred(db.Column(db.LargeBinary))
    has_file = db.Column(db.Boolean, nullable=False, default=True)

    user = db.relationship("User", backref=db.backref("conversions", passive_deletes=True))
