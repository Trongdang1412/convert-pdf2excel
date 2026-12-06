"""Trích xuất các trường dữ liệu từ hóa đơn GTGT điện tử (PDF có lớp văn bản).

Mỗi trường được định nghĩa trong FIELDS. Muốn thêm trường custom: thêm 1 mục vào
FIELDS (key, nhãn cột Excel, kiểu dữ liệu) và viết logic lấy giá trị trong
`parse_text` (thường chỉ cần 1 regex qua hàm `_find`).
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from datetime import date
from pathlib import Path

import pdfplumber


@dataclass(frozen=True)
class Field:
    key: str
    label: str
    kind: str = "text"  # text | number | date | percent
    default: bool = True  # có được chọn sẵn trên dashboard không


FIELDS: list[Field] = [
    Field("file_name", "Tên file"),
    Field("symbol", "Ký hiệu"),
    Field("number", "Số"),
    Field("date", "Ngày tháng năm", "date"),
    Field("seller_name", "Đơn vị bán hàng"),
    Field("seller_tax_code", "MST"),
    Field("subtotal", "Tiền hàng", "number"),
    Field("vat_rate", "Thuế suất GTGT"),
    Field("vat_amount", "Tiền thuế GTGT", "number"),
    Field("total", "Tổng cộng tiền thanh toán", "number"),
    # Các trường tùy chọn (không chọn sẵn)
    Field("buyer_name", "Đơn vị mua hàng", default=False),
    Field("buyer_tax_code", "MST người mua", default=False),
    Field("payment_method", "Hình thức thanh toán", default=False),
    Field("lookup_code", "Mã tra cứu", default=False),
    Field("tax_authority_code", "Mã của cơ quan thuế", default=False),
]
FIELD_MAP = {f.key: f for f in FIELDS}

# ---------------------------------------------------------------- helpers

_SP = r"[ \t]*"
# Nhãn có thể kèm tiếng Anh trong ngoặc: "Ký hiệu (Serial):", "Số (No.):"
_OPT_EN = r"(?:\([^)\n]*\))?"
_COLON = rf"{_SP}{_OPT_EN}{_SP}[:：]?{_SP}"


def _norm(text: str) -> str:
    text = unicodedata.normalize("NFC", text)
    text = text.replace(" ", " ")
    return re.sub(r"[ \t]+", " ", text)


def _find(pattern: str, text: str, flags: int = re.IGNORECASE) -> str | None:
    m = re.search(pattern, text, flags)
    return m.group(1).strip() if m else None


def parse_number(raw: str | None) -> float | None:
    """'1.234.567' / '1,234,567' / '1.234.567,5' / '1,234,567.5' -> float."""
    if not raw:
        return None
    s = re.sub(r"[^\d.,\-]", "", raw)
    if not re.search(r"\d", s):
        return None
    if "." in s and "," in s:
        dec = "." if s.rfind(".") > s.rfind(",") else ","
        thou = "," if dec == "." else "."
        s = s.replace(thou, "").replace(dec, ".")
    elif "." in s or "," in s:
        sep = "." if "." in s else ","
        parts = s.split(sep)
        if len(parts) > 2 or (len(parts[-1]) == 3 and parts[0].lstrip("-") != "0"):
            s = s.replace(sep, "")  # phân cách hàng nghìn
        else:
            s = s.replace(sep, ".")  # phần thập phân
    try:
        v = float(s)
    except ValueError:
        return None
    return int(v) if v.is_integer() else v


_AMOUNT = r"(-?\d[\d.,]*)"


def _clean_tax_code(raw: str | None) -> str | None:
    if not raw:
        return None
    raw = re.sub(r"\s+", "", raw)
    m = re.match(r"(\d{10}(?:-\d{3})?|\d{12,13})", raw)
    return m.group(1) if m else raw or None


# ---------------------------------------------------------------- parsing


def parse_text(text: str) -> dict:
    t = _norm(text)
    r: dict = {}

    r["symbol"] = _find(rf"Ký{_SP}hiệu{_COLON}([A-Z0-9/]{{4,}})", t)
    r["number"] = _find(rf"(?<![A-Za-zÀ-ỹ])Số{_SP}(?:hóa đơn|HĐ)?{_COLON}(\d{{1,10}})\b", t)

    m = re.search(
        rf"Ngày{_SP}{_OPT_EN}{_SP}(\d{{1,2}}){_SP}tháng{_SP}{_OPT_EN}{_SP}(\d{{1,2}})"
        rf"{_SP}năm{_SP}{_OPT_EN}{_SP}(\d{{4}})",
        t,
        re.IGNORECASE,
    ) or re.search(r"Ngày[^\n\d]{0,20}(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})", t, re.IGNORECASE)
    if m:
        try:
            r["date"] = date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            r["date"] = None

    # Tách khối người bán / người mua để không nhầm MST
    buyer_start = re.search(
        r"(Họ tên người mua|Người mua hàng\s*[:(]|Tên đơn vị|Đơn vị mua)", t, re.IGNORECASE
    )
    seller_part = t[: buyer_start.start()] if buyer_start else t
    buyer_part = t[buyer_start.start():] if buyer_start else ""

    r["seller_name"] = _find(
        rf"(?:Đơn vị bán(?: hàng)?|Tên người bán|Người bán(?: hàng)?){_COLON}([^\n]+)", seller_part
    )
    if not r["seller_name"]:
        # Nhiều mẫu in tên công ty ở dòng đầu, không có nhãn
        r["seller_name"] = _find(r"^((?:CÔNG TY|CHI NHÁNH|DOANH NGHIỆP)[^\n]+)$", seller_part, re.M)
    r["seller_tax_code"] = _clean_tax_code(
        _find(rf"Mã số thuế{_COLON}([\d \-]{{10,20}})", seller_part)
    )

    r["buyer_name"] = _find(rf"(?:Tên đơn vị|Đơn vị mua(?: hàng)?){_COLON}([^\n]+)", buyer_part)
    r["buyer_tax_code"] = _clean_tax_code(_find(rf"Mã số thuế{_COLON}([\d \-]{{10,20}})", buyer_part))
    r["payment_method"] = _find(rf"Hình thức thanh toán{_COLON}([^\n]*?)(?:\s+Số tài khoản.*)?$", t, re.I | re.M) or None

    r["subtotal"] = parse_number(
        _find(rf"(?:Cộng tiền hàng(?: hóa, dịch vụ)?|Tổng tiền hàng|Thành tiền trước thuế){_COLON}{_AMOUNT}", t)
    )

    rates = re.findall(rf"Thuế suất(?: GTGT)?{_COLON}(\d{{1,2}}(?:[.,]\d+)?{_SP}%|KCT|KKKNT|\\)", t, re.I)
    rates = list(dict.fromkeys(x.replace(" ", "") for x in rates if x != "\\"))
    r["vat_rate"] = "; ".join(rates) if rates else None

    tax = _find(rf"Tổng (?:cộng )?tiền thuế(?: GTGT)?{_COLON}{_AMOUNT}", t) or _find(
        rf"Tiền thuế(?: GTGT)?{_COLON}{_AMOUNT}", t
    )
    r["vat_amount"] = parse_number(tax)

    r["total"] = parse_number(
        _find(rf"Tổng (?:cộng )?(?:tiền )?thanh toán{_COLON}{_AMOUNT}", t)
        or _find(rf"Tổng cộng{_COLON}{_AMOUNT}", t)
    )

    r["lookup_code"] = _find(rf"Mã tra cứu(?: hóa đơn)?{_COLON}([A-Za-z0-9_\-]+)", t)
    r["tax_authority_code"] = _find(rf"Mã (?:của )?(?:cơ quan thuế|CQT){_COLON}([A-F0-9]{{20,}})", t)

    # Suy ra tiền hàng / tiền thuế khi thiếu 1 trong 3 số
    s, v, tot = r.get("subtotal"), r.get("vat_amount"), r.get("total")
    if s is None and v is not None and tot is not None:
        r["subtotal"] = tot - v
    if v is None and s is not None and tot is not None:
        r["vat_amount"] = tot - s
    if tot is None and s is not None and v is not None:
        r["total"] = s + v
    return r


def _from_filename(name: str) -> dict:
    """Tên file dạng <Số>_<Ký hiệu>_<MST>.pdf (mẫu xuất từ cổng hóa đơn)."""
    m = re.match(r"^(\d+)_([0-9A-Z]{4,})_(\d{10}(?:-\d{3})?)", Path(name).stem, re.I)
    if not m:
        return {}
    return {"number": m.group(1), "symbol": m.group(2).upper(), "seller_tax_code": m.group(3)}


def extract_text(pdf_source) -> str:
    with pdfplumber.open(pdf_source) as pdf:
        return "\n".join((p.extract_text() or "") for p in pdf.pages)


def parse_invoice(pdf_source, file_name: str) -> dict:
    """Trả về dict gồm mọi key trong FIELDS + 'errors' (list[str])."""
    result = {f.key: None for f in FIELDS}
    result["file_name"] = file_name
    errors: list[str] = []
    try:
        text = extract_text(pdf_source)
    except Exception as e:  # file hỏng / có mật khẩu
        errors.append(f"Không đọc được PDF: {e}")
        text = ""
    if text and not text.strip():
        errors.append("PDF không có lớp văn bản (file scan) — cần OCR")
    if text.strip():
        result.update({k: v for k, v in parse_text(text).items() if k in result})

    for k, v in _from_filename(file_name).items():
        if not result.get(k):
            result[k] = v

    missing = [f.label for f in FIELDS if f.default and f.key != "file_name" and result.get(f.key) in (None, "")]
    if missing and text.strip():
        errors.append("Thiếu: " + ", ".join(missing))
    result["errors"] = errors
    return result
