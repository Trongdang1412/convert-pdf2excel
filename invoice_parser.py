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
    Field("vat_rate", "Thuế suất GTGT (%)", "rate"),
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
    # Gạch nối mềm / gạch không ngắt (M-Invoice dùng trong MST, mã CQT) -> "-"
    text = re.sub("[\u00ad\u2010\u2011]", "-", text)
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


_AMOUNT = r"(-?\d[\d.,]*)(?![\d.,]*\s*%)"


def _clean_tax_code(raw: str | None) -> str | None:
    if not raw:
        return None
    raw = re.sub(r"\s+", "", raw)
    m = re.match(r"(\d{10}(?:-\d{3})?|\d{12,13})", raw)
    return m.group(1) if m else raw or None


# Nhãn MST: "Mã số thuế", "MST", "Tax code" (kể cả dạng "Mã số thuế(Tax code)" và chữ số cách nhau)
_MST_PAT = rf"(?:Mã số thuế|\bMST\b|\bTax code\b){_COLON}(\d[\d \-]{{9,40}})"
# Dòng chân trang của nhà cung cấp phần mềm HĐĐT (có MST riêng, không phải người bán/mua)
_PROVIDER_LINE = re.compile(r"^.*(?:cung cấp (?:giải pháp|dịch vụ)|Phát triển bởi|Xuất bởi|phần mềm).*$\n?",
                            re.I | re.M)


def _drop_provider_lines(s: str) -> str:
    return _PROVIDER_LINE.sub("", s)


def _number_on_nearby_line(t: str) -> str | None:
    """Mẫu VNPT: nhãn 'Số (No.) :' đứng cuối dòng, con số in ở dòng riêng phía trên/dưới."""
    lines = t.splitlines()
    for i, line in enumerate(lines):
        if not re.search(rf"(?<![A-Za-zÀ-ỹ])Số{_SP}(?:hóa đơn|HĐ)?{_SP}{_OPT_EN}{_SP}[:：]{_SP}$", line, re.I):
            continue
        for j in (i - 1, i + 1, i - 2, i + 2):
            if 0 <= j < len(lines) and re.fullmatch(r"\s*\d{1,10}\s*", lines[j]):
                return lines[j].strip()
    return None


def _pre_vat_total(nums: list | None) -> tuple | None:
    """Lấy (trước thuế, tiền thuế, sau thuế) từ dãy số của dòng tổng.

    3 số: trước thuế, thuế, sau thuế. 5 số (máy tính tiền): tổng tiền hàng, chiết khấu,
    trước thuế, thuế, sau thuế -> lấy 3 số cuối. Chỉ nhận khi trước thuế + thuế = sau thuế.
    """
    if not nums or len(nums) not in (3, 5):
        return None
    pre, vat, tot = nums[-3:]
    if None in (pre, vat, tot) or abs(pre + vat - tot) > 1:
        return None
    return pre, vat, tot


# ---------------------------------------------------------------- parsing


def parse_text(text: str) -> dict:
    t = _norm(text)
    r: dict = {}

    r["symbol"] = _find(rf"Ký{_SP}hiệu{_COLON}([A-Z0-9/]{{4,}})", t)
    # Bắt buộc có dấu ":" để không nhầm "Số 13 đường ..." trong địa chỉ
    r["number"] = _find(rf"(?<![A-Za-zÀ-ỹ])Số{_SP}(?:hóa đơn|HĐ)?{_SP}{_OPT_EN}{_SP}[:：]{_SP}(\d{{1,10}})\b", t)
    if not r["number"]:
        r["number"] = _number_on_nearby_line(t)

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
    # (bỏ qua dòng chữ ký "Người mua hàng (Buyer)   Người bán hàng (Seller)")
    buyer_start = re.search(
        r"(Họ tên người mua|Người mua hàng\s*[:(](?![^\n]*(?:Người|Đơn vị) bán)|Tên đơn vị|Đơn vị mua)",
        t, re.IGNORECASE
    )
    seller_part = _drop_provider_lines(t[: buyer_start.start()] if buyer_start else t)
    buyer_part = t[buyer_start.start():] if buyer_start else ""

    r["seller_name"] = _find(
        rf"(?:Đơn vị bán(?: hàng)?|Tên người bán|Người bán(?: hàng)?){_COLON}(?!hàng\b)([^\s(][^\n]*)", seller_part
    )
    if not r["seller_name"]:
        # Nhiều mẫu in tên công ty ở dòng đầu, không có nhãn
        r["seller_name"] = _find(r"^((?:CÔNG TY|CHI NHÁNH|DOANH NGHIỆP)[^\n]+)$", seller_part, re.M)
    # Ưu tiên MST nằm ngay sau nhãn "Đơn vị bán hàng" (vd chi nhánh -003), sau đó MST đầu tiên
    seller_label = re.search(r"(?:Đơn vị bán(?: hàng)?|Tên người bán|Người bán(?: hàng)?)\s*(?:\([^)\n]*\))?\s*:",
                             seller_part, re.I)
    mst_pat = _MST_PAT
    r["seller_tax_code"] = _clean_tax_code(
        (_find(mst_pat, seller_part[seller_label.end():]) if seller_label else None)
        or _find(mst_pat, seller_part)
    )

    r["buyer_name"] = _find(rf"(?:Tên đơn vị|Đơn vị mua(?: hàng)?){_COLON}([^\n]+)", buyer_part)
    r["buyer_tax_code"] = _clean_tax_code(_find(_MST_PAT, _drop_provider_lines(buyer_part)))
    r["payment_method"] = _find(
        rf"Hình thức thanh toán{_COLON}([^\n]*?)(?:\s+(?:Số tài khoản|Mã đơn vị|Đồng tiền|Loại tiền)\b.*)?$",
        t, re.I | re.M) or None

    # ---- Tổng tiền cấp hóa đơn
    r["subtotal"] = parse_number(
        _find(rf"(?:Cộng tiền hàng(?: hóa, dịch vụ)?|Tổng tiền hàng|Thành tiền trước thuế){_COLON}{_AMOUNT}", t)
    )
    tax = _find(rf"Tổng (?:cộng )?tiền thuế(?: GTGT)?{_COLON}{_AMOUNT}", t) or _find(
        rf"Tiền thuế(?: GTGT)?{_COLON}{_AMOUNT}", t
    )
    r["vat_amount"] = parse_number(tax)
    r["total"] = parse_number(_find(rf"Tổng (?:cộng )?(?:tiền )?thanh toán{_COLON}{_AMOUNT}", t))
    # Dòng "Tổng cộng [tiền thanh toán]: <trước thuế> <tiền thuế> <sau thuế>" của bảng tổng hợp.
    # Có đủ 3 số thì tin dòng này hơn (nhãn "thanh toán" ở trên có thể đã bắt nhầm số đầu tiên).
    for m in re.finditer(r"^\s*(?:Tổng cộng(?: tiền thanh toán)?|Cộng tiền hàng(?: hóa, dịch vụ)?)\s*"
                         r"(?:\([^)\n]*\))?\s*:?\s*(.+)$", t, re.I | re.M):
        nums = _numbers_only(m.group(1))
        trio = _pre_vat_total(nums)
        if trio:
            r["subtotal"], r["vat_amount"], r["total"] = trio
            break
        if nums and len(nums) == 1 and r["total"] is None and m.group(0).lstrip()[:4].lower() == "tổng":
            r["total"] = nums[0]

    # Suy ra tiền hàng / tiền thuế khi thiếu 1 trong 3 số
    s, v, tot = r.get("subtotal"), r.get("vat_amount"), r.get("total")
    if s is None and v is not None and tot is not None:
        r["subtotal"] = tot - v
    if v is None and s is not None and tot is not None:
        r["vat_amount"] = tot - s
    if tot is None and s is not None and v is not None:
        r["total"] = s + v

    # ---- Tách theo từng mức thuế suất
    lines = _tax_lines_from_summary(t) or _tax_lines_from_columns(t)
    if not lines:
        lines = _tax_lines_from_items_rate_only(t, r["total"])
    if not lines:
        item_lines = _tax_lines_from_items(t)
        single_rate = _find(rf"Thuế suất(?: GTGT)?{_COLON}({_RATE})", t)
        if len(item_lines) > 1 or (item_lines and not single_rate):
            lines = item_lines
        else:
            lines = [{"vat_rate": _norm_rate(single_rate) if single_rate else None,
                      "subtotal": r["subtotal"], "vat_amount": r["vat_amount"], "total": r["total"]}]
    r["tax_lines"] = lines
    rates = [ln["vat_rate"] for ln in lines if ln["vat_rate"]]
    r["vat_rate"] = "; ".join(dict.fromkeys(rates)) or None

    # Hóa đơn không có dòng tổng riêng: cộng từ các dòng thuế suất
    if len(lines) > 1 or r["total"] is None:
        for key in ("subtotal", "vat_amount", "total"):
            if r.get(key) is None and all(ln[key] is not None for ln in lines):
                r[key] = sum(ln[key] for ln in lines)

    r["lookup_code"] = _find(
        rf"Mã (?:số )?tra cứu(?: hóa đơn| HĐĐT)?(?: này)?{_SP}{_OPT_EN}{_SP}[:：]{_SP}([A-Za-z0-9_\-]{{4,}})", t)
    r["tax_authority_code"] = _find(
        rf"Mã (?:của )?(?:cơ quan thuế|CQT){_SP}{_OPT_EN}{_SP}[:：]{_SP}([A-Z0-9][A-Z0-9\-]{{9,}})", t)
    return r


# ---------------------------------------------------------------- thuế suất

_RATE = r"\d{1,2}(?:[.,]\d+)?\s*%|KCT|KKKNT"
_NUM_TOKEN = re.compile(r"-?\d[\d.,]*")


def _norm_rate(raw: str) -> str:
    raw = raw.replace(" ", "").upper()
    return raw.replace(",", ".")


def _numbers_only(s: str) -> list | None:
    """'265.000 21.200 286.200' -> [265000, 21200, 286200]; None nếu có chữ lẫn vào."""
    toks = s.split()
    if not toks or not all(_NUM_TOKEN.fullmatch(x) for x in toks):
        return None
    return [parse_number(x) for x in toks]


# Nhãn dòng trong bảng "Tổng hợp" theo thuế suất (BKAV, MISA, VNPT, Viettel...)
_SUMMARY_LABELS = [
    # vd "Thuế suất 8%: ...", "Tổng tiền chịu thuế suất (Total amount): 8% ..." (M-Invoice)
    (re.compile(rf"^\s*(?:Tổng (?:tiền )?(?:hàng )?(?:chịu )?|Cộng tiền hàng chịu )?thuế suất(?: GTGT)?\s*"
                rf"(?:\([^)\n]*\))?\s*:?\s*(?P<rate>\d{{1,2}}(?:[.,]\d+)?\s*%)\s*(?:\([^)\n]*\))?\s*:?\s*(?P<rest>.*)$", re.I), None),
    (re.compile(r"^\s*Không chịu thuế(?: GTGT)?\s*(?:\([^)\n]*\))?\s*:?\s*(?P<rest>.*)$", re.I), "KCT"),
    (re.compile(r"^\s*Không kê khai(?:,| và)? (?:tính )?nộp thuế(?: GTGT)?\s*(?:\([^)\n]*\))?\s*:?\s*(?P<rest>.*)$",
                re.I), "KKKNT"),
]


def _tax_lines_from_summary(t: str) -> list[dict]:
    out: dict[str, dict] = {}
    for line in t.splitlines():
        for pat, fixed in _SUMMARY_LABELS:
            m = pat.match(line)
            if not m:
                continue
            rest = m.group("rest")
            # vd "...8%(Amount at 8% VAT) 8% 967.002 ..." hoặc "... KCT ..." lặp lại nhãn mức thuế
            rest = re.sub(rf"^\s*(?:{_RATE})\s+", "", rest, flags=re.I)
            nums = _numbers_only(rest)
            if not nums or len(nums) not in (2, 3, 5):
                break  # dòng rỗng (mức thuế không dùng) hoặc không phải bảng tổng hợp
            rate = fixed or _norm_rate(m.group("rate"))
            if len(nums) == 2:
                sub, vat = nums
                tot = sub + vat
            elif trio := _pre_vat_total(nums):
                sub, vat, tot = trio
            else:
                break
            if sub == 0 and vat == 0 and tot == 0:
                break
            out[rate] = {"vat_rate": rate, "subtotal": sub, "vat_amount": vat, "total": tot}
            break
    return list(out.values())


_RATE_HEAD = re.compile(rf"(?:Thuế suất(?: GTGT)?\s*(?P<rate>{_RATE})|(?P<kct>Không chịu thuế)|(?P<kk>Không kê khai[^\n]*?nộp thuế))",
                        re.I)
# Nhãn hàng trong bảng tổng hợp dạng cột -> trường
_COL_ROWS = [
    ("subtotal", re.compile(r"^\s*(?:Cộng tiền hàng|Tiền hàng|Thành tiền(?: trước thuế)?|Tổng tiền hàng)\b", re.I)),
    ("vat_amount", re.compile(r"^\s*(?:VAT|Tiền thuế(?: GTGT)?|Thuế GTGT)\b", re.I)),
    ("total", re.compile(r"^\s*(?:Tổng tiền(?: thanh toán)?|Cộng tiền thanh toán|Thành tiền sau thuế)\b", re.I)),
]


def _tax_lines_from_columns(t: str) -> list[dict]:
    """Bảng tổng hợp dạng cột (VNPT...):
        Thuế suất 8% Thuế suất 10%
        Cộng tiền hàng : 1.814.400 168.000
        VAT : 145.152 16.800
        Tổng tiền : 1.959.552 184.800
    """
    lines = t.splitlines()
    for i, line in enumerate(lines):
        heads = list(_RATE_HEAD.finditer(line))
        if not heads or _RATE_HEAD.sub("", line).strip(" :|\t"):
            continue  # dòng tiêu đề chỉ được chứa các nhãn thuế suất
        rates = [_norm_rate(h.group("rate")) if h.group("rate") else ("KCT" if h.group("kct") else "KKKNT")
                 for h in heads]
        cols = {key: None for key, _ in _COL_ROWS}
        for nxt in lines[i + 1:i + 9]:
            for key, pat in _COL_ROWS:
                m = pat.match(nxt)
                if m and cols[key] is None:
                    nums = _numbers_only(nxt[m.end():].lstrip(" :\t").replace(" : ", " "))
                    if nums and len(nums) == len(rates):
                        cols[key] = nums
                    break
        if cols["subtotal"] is None:
            continue
        out = []
        for j, rate in enumerate(rates):
            sub = cols["subtotal"][j]
            vat = cols["vat_amount"][j] if cols["vat_amount"] else (
                round(sub * float(rate[:-1]) / 100) if rate.endswith("%") else 0)
            tot = cols["total"][j] if cols["total"] else sub + vat
            out.append({"vat_rate": rate, "subtotal": sub, "vat_amount": vat, "total": tot})
        return out
    return []


_ITEM_ROW_RATE_ONLY = re.compile(rf"\s(?P<pre>{_NUM_TOKEN.pattern})\s+(?P<rate>{_RATE})\s*$", re.I)


def _tax_lines_from_items_rate_only(t: str, invoice_total) -> list[dict]:
    """Dòng hàng chỉ có '<thành tiền> <thuế suất>' (không có tiền thuế từng dòng).

    Tự tính tiền thuế = thành tiền × thuế suất; chỉ dùng khi cộng lại khớp tổng hóa đơn.
    """
    if invoice_total is None:
        return []
    agg: dict[str, dict] = {}
    for line in t.splitlines():
        m = _ITEM_ROW_RATE_ONLY.search(line)
        if m and (pre := parse_number(m.group("pre"))) is not None:
            rate = _norm_rate(m.group("rate"))
            agg.setdefault(rate, {"vat_rate": rate, "subtotal": 0})["subtotal"] += pre
    if len(agg) < 2:
        return []
    out = []
    for a in agg.values():
        pct = float(a["vat_rate"][:-1]) if a["vat_rate"].endswith("%") else 0
        vat = round(a["subtotal"] * pct / 100)
        out.append({**a, "vat_amount": vat, "total": a["subtotal"] + vat})
    if abs(sum(x["total"] for x in out) - invoice_total) > len(out):
        return []
    return out


_ITEM_ROW = re.compile(rf"\s(?P<pre>{_NUM_TOKEN.pattern})\s+(?P<rate>{_RATE})\s+(?P<vat>{_NUM_TOKEN.pattern})"
                       rf"(?:\s+(?P<after>{_NUM_TOKEN.pattern}))?\s*$", re.I)


def _tax_lines_from_items(t: str) -> list[dict]:
    """Cộng dồn theo thuế suất từ từng dòng hàng: '... <trước thuế> 8% <tiền thuế> [<sau thuế>]'."""
    agg: dict[str, dict] = {}
    for line in t.splitlines():
        m = _ITEM_ROW.search(line)
        if not m:
            continue
        pre, vat = parse_number(m.group("pre")), parse_number(m.group("vat"))
        after = parse_number(m.group("after")) if m.group("after") else None
        if pre is None or vat is None:
            continue
        rate = _norm_rate(m.group("rate"))
        # Kiểm tra tính hợp lý để tránh bắt nhầm dòng không phải hàng hóa
        if after is not None and abs(pre + vat - after) > 1:
            continue
        if rate.endswith("%"):
            pct = float(rate[:-1])
            if abs(pre * pct / 100 - vat) > max(2, abs(vat) * 0.01):
                continue
        a = agg.setdefault(rate, {"vat_rate": rate, "subtotal": 0, "vat_amount": 0, "total": 0})
        a["subtotal"] += pre
        a["vat_amount"] += vat
        a["total"] += after if after is not None else pre + vat
    return list(agg.values())


def expand_rows(inv: dict) -> list[dict]:
    """1 hóa đơn -> N dòng Excel (mỗi mức thuế suất 1 dòng).

    Thông tin chung (số, ngày, người bán, MST...) lặp lại; Tiền hàng, Thuế suất, Tiền thuế
    và Tổng cộng là số của riêng mức thuế đó, nên cộng cột vẫn ra đúng tổng hóa đơn.
    """
    lines = inv.get("tax_lines") or []
    if len(lines) <= 1:
        row = dict(inv)
        if lines and lines[0].get("vat_rate"):
            row["vat_rate"] = lines[0]["vat_rate"]
        row["vat_rate"] = rate_value(row.get("vat_rate"))
        return [row]
    rows = []
    for i, ln in enumerate(lines):
        row = dict(inv)
        row.update(ln)
        row["vat_rate"] = rate_value(ln.get("vat_rate"))
        row["errors"] = inv.get("errors", []) if i == 0 else []
        rows.append(row)
    return rows


def rate_value(rate):
    """'8%' -> 8, '5.25%' -> 5.25; 'KCT', 'KKKNT' giữ nguyên dạng chữ."""
    if not isinstance(rate, str) or not rate.endswith("%"):
        return rate
    try:
        v = float(rate[:-1].replace(",", "."))
    except ValueError:
        return rate
    return int(v) if v.is_integer() else v


def _from_filename(name: str) -> dict:
    """Tên file dạng <Số>_<Ký hiệu>_<MST>.pdf (mẫu xuất từ cổng hóa đơn)."""
    m = re.match(r"^(\d+)_([0-9A-Z]{4,})_(\d{10}(?:-\d{3})?)", Path(name).stem, re.I)
    if not m:
        return {}
    return {"number": m.group(1), "symbol": m.group(2).upper(), "seller_tax_code": m.group(3)}


def extract_text(pdf_source) -> str:
    with pdfplumber.open(pdf_source) as pdf:
        texts = [p.extract_text() or "" for p in pdf.pages]
    # Một số phần mềm (M-Invoice) nhúng toàn bộ chữ của hóa đơn vào mọi trang -> bỏ trang trùng
    seen, out = set(), []
    for tx in texts:
        key = tx.strip()
        if key and key in seen:
            continue
        seen.add(key)
        out.append(tx)
    return "\n".join(out)


def parse_invoice(pdf_source, file_name: str) -> dict:
    """Trả về dict gồm mọi key trong FIELDS + 'tax_lines' (list[dict]) + 'errors' (list[str])."""
    result = {f.key: None for f in FIELDS}
    result["file_name"] = file_name
    result["tax_lines"] = []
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

    # Đối chiếu: tổng các dòng thuế suất phải khớp tổng hóa đơn
    lines = result["tax_lines"]
    if len(lines) > 1:
        for key, label in (("subtotal", "tiền hàng"), ("vat_amount", "tiền thuế"), ("total", "tổng thanh toán")):
            inv_val = result.get(key)
            if inv_val is not None and all(ln[key] is not None for ln in lines):
                s = sum(ln[key] for ln in lines)
                if abs(s - inv_val) > 1:
                    errors.append(f"Tổng {label} các mức thuế ({s:,.0f}) lệch tổng hóa đơn ({inv_val:,.0f})")
    result["errors"] = errors
    return result
