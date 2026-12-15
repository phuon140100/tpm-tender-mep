# -*- coding: utf-8 -*-
"""Quét file BOQ form CĐT -> phân loại sheet & đề xuất config.
    python inventory.py input.xlsx [config_out.json]
In ra bảng phân loại: MEP (kèm mã hệ), TỔNG HỢP, KHÔNG-MEP, LẪN-MEP, KHÁC
và kiểm tra bố cục cột (STT/Mô tả/ĐVT/KL/VT/NC/Tổng/T.Tiền/Ghi chú).
"""
import json
import re
import sys
import unicodedata
from collections import Counter

_LAST_WB = None

import openpyxl
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI

# Hệ số mặc định của skill khung-boq ("để nguyên như setup ban đầu")
DEFAULT_FACTORS = {"W_RATE": 1.17, "W_PRELIM": 1.03, "NTP": 1.12, "WEC": 1.02, "PRE": 1.05}


def norm(s):
    s = str(s or "").lower().replace("đ", "d")
    s = unicodedata.normalize("NFD", s)
    return re.sub(r"\s+", " ", "".join(c for c in s if unicodedata.category(c) != "Mn"))


SYS_KW = [  # (regex trên tiêu đề sheet không dấu, mã hệ)
    (r"thong tin lien lac|dien nhe|elv|\bict\b|an ninh|camera|telecom|vien thong|extra low voltage", "ELV"),
    (r"phong chay|chua chay|pccc|fire|bao chay", "F"),
    (r"cap thoat nuoc|thoat nuoc|cap nuoc|plumbing|\btbvs\b|thiet bi ve sinh|sanitary|\bp ?& ?d\b|drainage|water supply|sewage|xu ly nuoc thai|\blpg\b|khi gas|tuoi (co|cay)|irrigation|ho boi|swimming pool", "P"),
    (r"dieu hoa|thong gio|hvac|acmv|hut khoi|air.?condition|ventilation", "MVAC"),
    (r"phan thiet bi|thang may|lift|elevator", "EQ"),
    (r"he thong dien|\bdien\b|electrical|chieu sang|trung the|ha the", "E"),
]
NON_MEP = r"preliminar|chi phi chung|ket cau|be tong|cot thep|kien truc|hoan thien|canh quan|cay xanh|giao thong|chuan bi|bien phap|ghi chu chung|phi ql|quan ly|nhom kinh|so hong|tam tinh|du phong|phan than|ham\b(?! .*dien)"
# Sheet GỘP nhiều hệ MEP (VD "B5 MEP" – BILL NO.5 MEP WORKS: Điện, ĐHKK, CTN, PCCC… trong 1 sheet): mã hệ "AUTO" =
# tự nhận hệ theo từng MỤC (tiêu đề nhóm A.1/B.1/I/II…) khi dựng khung – chốt 15.12.2026 (BOQ GO! Pleiku)
MULTI_MEP = r"\bmep\b|\bmepf\b|\bm ?& ?e\b|\bm&e\b|co dien|co - dien"
# Cụm chỉ "MEP nói chung" ("HỆ THỐNG CƠ ĐIỆN", "MEP SYSTEM"): bỏ đi trước khi dò hệ, kẻo chữ "điện" trong "cơ điện"
# làm mọi sheet thành hệ E. Nhiều sheet chung 1 tiêu đề cơ điện -> hệ đọc từ TÊN SHEET (chốt 15.12.2026, BOQ MIS)
GENERIC_MEP = r"co ?-? ?dien|\bmepf?\b|\bm ?& ?e\b"
SHEET_ABBR = [  # viết tắt hay gặp trong tên sheet (chỉ áp cho tên sheet)
    (r"\belv\b|\bict\b|\btel\b", "ELV"),
    (r"\bff\b|\bfa\b|\bfp\b|\bfps\b", "F"),
    (r"\bpl\b|\bplb\b", "P"),
    (r"\bmvac\b|\bac\b", "MVAC"),
    (r"\belec\b|\bel\b", "E"),
]
MEP_INSIDE = r"chieu sang|he thong dien|thiet bi dien|\bden\b|cap nuoc|thoat nuoc|\bbom\b|pccc|chua chay|dieu hoa|thong gio|\bquat\b|thiet bi ve sinh|dau noi dien|trung the"


def sys_of(text):
    """Mã hệ theo từ khóa, sau khi bỏ cụm 'cơ điện / MEP' chung."""
    t = re.sub(GENERIC_MEP, " ", text)
    for rx, code in SYS_KW:
        if re.search(rx, t):
            return code
    return None


def sys_of_sheet_name(name):
    """Hệ đọc từ tên sheet (VD 'B10.3.2-ELV', 'B10.3.3-PL', 'B10.3.5-FF-FA'); None nếu không rõ (VD 'Int MEP')."""
    n = norm(name)
    s = sys_of(n)
    if s:
        return s
    n = re.sub(GENERIC_MEP, " ", n)
    for rx, code in SHEET_ABBR:
        if re.search(rx, n):
            return code
    return None


def sheet_title(ws):
    for addr in ("B5", "A4", "A6", "B6", "C5", "A5", "B4", "A7", "E6", "K6"):
        v = ws[addr].value
        if isinstance(v, str) and re.search(r"bill|bieu|bang|hang muc|he thong", norm(v)):
            return v.strip()
    return ws.title


def heading_text(ws, upto=12):
    """Tiêu đề in trong sheet (hàng 1..upto, cột A–C, chữ thường – bỏ công thức chép tiêu đề =Summary!$A$1).
    Dùng khi tên sheet không nói hệ (VD sheet "03. Telecom" có A8 = "HỆ THỐNG ĐIỆN NHẸ") – chốt 14.12.2026."""
    out = []
    for r in range(1, min(ws.max_row, upto) + 1):
        for c in range(1, 4):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.strip() and not v.startswith("=") and len(v) <= 80:
                out.append(norm(v))
    return " | ".join(out)


def has_sheet_links(ws, min_row=7):
    """Có công thức tham chiếu sheet khác ở phần thân (bỏ hàng 1–6: tiêu đề chép từ sheet khác)."""
    return any(isinstance(c.value, str) and c.value.startswith("=") and "!" in c.value
               for row in ws.iter_rows(min_row=min_row, max_row=min(ws.max_row, 200)) for c in row)


# Chữ nhận diện cột con dưới ĐƠN GIÁ (đã bỏ dấu, chữ thường) – mở rộng 15.12.2026 cho nhiều cách ghi của CĐT
def _is_mat(v):
    return bool(re.match(r"(vat tu|vat lieu|vt\b|supply\b)", v)) or "material" in v


def _is_lab(v):
    return bool(re.match(r"(nhan cong|nc\b|mtc\b|may thi cong|lap dat|thi cong|installation|install\b|nhan luc)", v)) \
        or "labor" in v or "labour" in v or "workmanship" in v or "manpower" in v


def _is_tot(v):
    return bool(re.match(r"(tong|cong\b|sum\b|don gia tong hop|combined)", v)) or "total" in v


def _sub_header(ws, r_sub, cols):
    """Hàng tiêu đề phụ dưới ĐƠN GIÁ / THÀNH TIỀN (VT / NC / [Hao hụt | Vận chuyển] / Tổng).
    Form có CẢ nhóm Đơn giá VÀ nhóm Thành tiền chia cột con (VD dự án thứ ba – alias TGI: Đơn giá VT|NC|HH|Tổng, Thành tiền
    VT|NC|HH|Tổng): chỉ lấy VT/NC/Tổng ĐƠN GIÁ ở BÊN TRÁI cột Thành tiền; cột "Tổng" của nhóm Thành tiền = cột Thành tiền
    chính (amt). Trước 15.12.2026 các chữ lặp lại ghi đè nhau -> lấy nhầm cột thành tiền làm đơn giá -> tham chiếu vòng #VALUE!.
    "Hao hụt / Wastage" của nhóm Đơn giá được cộng vào Tổng như Vận chuyển (trans). Trả True nếu có hàng phụ."""
    a0 = CI(cols["amt"]) if cols.get("amt") else 10 ** 6
    if cols.get("amt"):
        cols.setdefault("_amt0", cols["amt"])               # cột đầu nhóm THÀNH TIỀN (cho suy luận theo vị trí)
    q0 = CI(cols["qty"]) if cols.get("qty") else 0
    sub = False
    for c in ws[r_sub]:
        v = norm(c.value) if c.value is not None and not (isinstance(c.value, str) and c.value.startswith("=")) else ""
        if not v:
            continue
        if c.column >= a0:                                   # nhóm THÀNH TIỀN: chỉ lấy cột Tổng làm cột thành tiền chính
            if _is_tot(v):
                cols["amt"] = L(c.column); sub = True
            elif _is_mat(v) or _is_lab(v) or v.startswith("hao hut"):
                sub = True
            continue
        if q0 and c.column <= q0 and _field_of(v) != "qtyw":
            continue                                         # cột mô tả/quy cách bên trái KL không phải cột đơn giá
        if _is_mat(v): cols["mat"] = L(c.column); sub = True
        # "NC + MTC" (nhân công + máy thi công) cũng là cột NHÂN CÔNG (alias TLDA 15.12.2026: trước đây không nhận -> sheet
        # thiếu cột nhân công -> "Chưa có sheet MEP nào để dựng khung"); thêm Lắp đặt / Installation / Labour & plant…
        elif _is_lab(v):
            cols["lab"] = L(c.column); sub = True
        elif _is_tot(v): cols["tot"] = L(c.column); sub = True
        elif "transport" in v or v.startswith("van chuyen") or v.startswith("hao hut") or "wastage" in v:
            cols["trans"] = L(c.column); sub = True
        elif _field_of(v) == "qtyw": cols.setdefault("qtyw", L(c.column))
    return sub


def detect_layout_strict(ws):
    """Tìm dòng tiêu đề & các cột chuẩn (mẫu CĐT phổ biến)."""
    for r in range(1, 16):
        row = {c.column: norm(c.value) for c in ws[r] if c.value is not None}
        txt = " | ".join(row.values())
        if "stt" in txt and ("dvt" in txt or "don vi" in txt) and ("khoi luong" in txt or "qty" in txt):
            cols = {}
            for c, v in row.items():
                if v.startswith("stt") or v == "no":
                    cols.setdefault("stt", L(c))
                elif "noi dung" in v or "dien giai" in v or "description" in v or "hang muc" in v:
                    cols.setdefault("desc", L(c))
                elif v.startswith("dvt") or v.startswith("don vi"):
                    cols.setdefault("unit", L(c))
                elif "khoi luong" in v or v.startswith("qty"):
                    cols.setdefault("qty", L(c))
                elif "don gia" in v or "unit rate" in v:
                    cols.setdefault("mat", L(c))
                elif "thanh tien" in v or "amount" in v:
                    cols.setdefault("amt", L(c))
                elif "ghi chu" in v or v == "note":
                    cols.setdefault("note", L(c))
            _sub_header(ws, r + 1, cols)
            first = r + 2
            if any(re.fullmatch(r"\[?\d\]?|\(\d\)", norm(c.value)) for c in ws[r + 2] if c.value is not None):
                first = r + 3
            return r, first, cols
    return None, None, {}


_KW = [
    # KL NHÀ THẦU có sẵn trong form (VD "Contractor's Quantity / Khối lượng Nhà thầu") = cột KL WEC, không chèn thêm
    ("qtyw", ("contractor's quantity", "contractors quantity", "contractor quantity", "khoi luong nha thau", "kl nha thau",
              "tenderer's quantity", "tenderer quantity", "bidder's quantity")),
    ("trans", ("transportation", "van chuyen", "transport")),
    ("stt", ("stt", "no", "item no", "so tt", "tt")),
    ("desc", ("noi dung", "dien giai", "description", "hang muc", "mo ta", "cong viec", "ten vat tu", "ten thiet bi", "ten cong", "danh muc", "particular", "work item", "item description")),
    ("unit", ("dvt", "don vi", "unit", "uom", "dv tinh")),
    ("qty", ("khoi luong", "so luong", "qty", "quantity", "sl", "kl")),
    ("mat", ("don gia", "unit rate", "rate", "vat tu", "material")),
    ("amt", ("thanh tien", "amount", "total amount", "tong tien")),
    ("note", ("ghi chu", "note", "remark")),
]
_UNITS = {"m", "m2", "m3", "md", "cai", "bo", "kg", "tan", "cay", "may", "chiec", "ca", "ls", "lot", "tram", "bien", "hop", "cuon", "doi", "set", "pcs", "no", "nos", "unit", "goi", "tb", "lit", "ha", "cap", "tu", "bon", "quat", "van", "ong", "tam", "thanh", "sqm", "cum", "he thong", "ht"}


def _field_of(v):
    """Ô tiêu đề -> tên trường (khớp nguyên từ hoặc cụm từ, tránh khớp nhầm chuỗi con ngắn)."""
    words = v.split()
    if v in ("item", "item no", "item no.") or v.startswith("item stt"):   # form tiếng Anh: cột ITEM = STT
        return "stt"
    for f, keys in _KW:
        for k in keys:
            if (" " in k and k in v) or (" " not in k and (v == k or k in words or (len(k) > 3 and v.startswith(k)))):
                return f
    return None


def _row_fields(ws, r):
    cols, hit, qtys = {}, 0, []
    for c in ws[r]:
        if c.value is None or not isinstance(c.value, str) or c.value.startswith("="): continue
        f = _field_of(norm(c.value))
        if f == "qty": qtys.append(c.column)
        if f == "desc" and "desc" in cols and "desc2" not in cols:
            cols["desc2"] = L(c.column)
            continue
        if f and f not in cols:
            cols[f] = L(c.column); hit += 1
    return cols, hit, qtys


def detect_layout_loose(ws):
    """Chấp nhận mọi bố cục: chấm điểm từng hàng tiêu đề (VN/EN, 1–2 hàng), thiếu cột Mô tả/ĐVT thì suy từ nội dung."""
    best = None
    for r in range(1, min(ws.max_row, 40) + 1):
        cols, hit, qtys = {}, 0, []
        for c in ws[r]:
            if c.value is None: continue
            f = _field_of(norm(c.value))
            if f == "qty": qtys.append(c.column)
            if f == "desc" and "desc" in cols and "desc2" not in cols:
                cols["desc2"] = L(c.column)          # mô tả 2 thứ tiếng: Description (EN) + Diễn giải (VN)
                continue
            if f and f not in cols:
                cols[f] = L(c.column); hit += 1
        if len(qtys) > 1:
            # KL chia theo khu (D:H = BOH/ML/SPA…, I = TỔNG): lấy cột KL ngoài cùng bên phải, trước cột đơn giá/thành tiền
            lim = min([CI(cols[k]) for k in ("mat", "amt") if k in cols] or [10 ** 6])
            q = [x for x in qtys if x < lim] or qtys
            cols["qty"] = L(max(q))
            cols["_qty_parts"] = [L(x) for x in range(min(q), max(q))]
        if hit >= 2 and ("unit" in cols or "desc" in cols or "qty" in cols):
            if best is None or hit > best[0]: best = (hit, r, cols)
    r0, cols = (best[1], best[2]) if best else (0, {})
    # TIÊU ĐỀ 2 HÀNG song ngữ (VD hàng 9 "No|Description|Diễn giải|Unit|Quantity|…", hàng 10 "Stt|Đơn vị|Khối lượng|Material|Labor…"):
    # hàng trên cũng là tiêu đề (≥3 trường) -> lấy hàng trên làm tiêu đề chính, hàng đang chọn là hàng phụ – chốt 15.12.2026
    if best and r0 > 1:
        pc, ph, _ = _row_fields(ws, r0 - 1)
        if ph >= 3 and ("desc" in pc or "desc" not in cols):
            merged = dict(pc)
            for k, v in cols.items():
                if k not in merged and v not in merged.values():
                    merged[k] = v
            cols, r0 = merged, r0 - 1
            if "_qty_parts" in best[2]: cols["_qty_parts"] = best[2]["_qty_parts"]
    # hàng phụ ngay dưới (VT/NC/Tổng)
    sub = _sub_header(ws, r0 + 1, cols) if best else False
    # suy từ nội dung nếu thiếu
    start = r0 + (2 if sub else 1)          # hàng tiêu đề phụ (MATERIAL/LABOUR/TOTAL) không phải dòng dữ liệu
    if "unit" not in cols or "desc" not in cols:
        cnt, ln = {}, {}
        for row in ws.iter_rows(min_row=start, max_row=min(ws.max_row, start + 600)):
            for c in row:
                if isinstance(c.value, str) and c.value.strip() and not c.value.startswith("="):
                    t = norm(c.value).strip()
                    if t in _UNITS: cnt[c.column] = cnt.get(c.column, 0) + 1
                    ln.setdefault(c.column, []).append(len(c.value))
        if "unit" not in cols and cnt:
            uc = max(cnt, key=cnt.get)
            if cnt[uc] >= 3: cols["unit"] = L(uc)
        if "desc" not in cols and "unit" in cols:
            from openpyxl.utils import column_index_from_string as ci
            u = ci(cols["unit"])
            left = [c for c in ln if c < u and len(ln[c]) >= 3]
            if left: cols["desc"] = L(max(left, key=lambda c: sum(ln[c]) / len(ln[c])))
    if "unit" not in cols: return None, None, {}
    first = start
    for rr in range(start, start + 4):  # bỏ hàng số thứ tự cột [1] (2)…
        vals = [norm(c.value) for c in ws[rr] if c.value is not None] if rr <= ws.max_row else []
        if vals and all(re.fullmatch(r"\[?\(?\d{1,2}\)?\]?", x) for x in vals): first = rr + 1
    return r0 or None, first, cols


def detect_layout(ws):
    """Chuẩn trước; nếu không nhận ra Mô tả/ĐVT thì dò rộng (loose). Luôn trả (hàng_tiêu_đề, hàng_đầu, cols)."""
    r, f, c = detect_layout_strict(ws)
    if c.get("unit") and c.get("desc"):
        return r, f, c
    r2, f2, c2 = detect_layout_loose(ws)
    if c2.get("unit"):
        if c:
            c2 = {**c2, **{k: v for k, v in c.items() if k not in c2}}
        return r2, f2, c2
    return r, f, c


_REF = r"\$?([A-Z]{1,3})\$?(\d+)"


def _formula_shape(f, r):
    """Nhận dạng công thức của 1 ô ở hàng r: ('sum', [cột…]) khi cộng các ô CÙNG HÀNG (=G9+H9, =SUM(E9:G9), =ROUND(G9+H9,0));
    ('mul', [cột, cột]) khi nhân 2 ô cùng hàng (=F9*I9, =+$D9*E9, =ROUND(F9*I9,0)); None nếu khác."""
    s = f[1:].upper().replace(" ", "").lstrip("+")
    s = re.sub(r"^(ROUND|IFERROR|N)\((.*?)(,-?\d+\))?$", r"\2", s) if s.startswith(("ROUND(", "N(")) else s
    s = s.strip("()")
    m = re.fullmatch(rf"SUM\({_REF}:{_REF}\)", s)
    if m and int(m.group(2)) == r == int(m.group(4)):
        a, b = CI(m.group(1)), CI(m.group(3))
        return ("sum", [L(x) for x in range(a, b + 1)])
    parts = s.split("+")
    if len(parts) >= 2 and all(re.fullmatch(_REF, p) for p in parts):
        refs = [re.fullmatch(_REF, p) for p in parts]
        if all(int(x.group(2)) == r for x in refs):
            return ("sum", [x.group(1) for x in refs])
    m = re.fullmatch(rf"\+?{_REF}\*\+?{_REF}", s)
    if m and int(m.group(2)) == r == int(m.group(4)):
        return ("mul", [m.group(1), m.group(3)])
    return None


def infer_by_structure(ws, hdr, first, cols):
    """Suy cột ĐƠN GIÁ VT / NC / Tổng / THÀNH TIỀN theo CẤU TRÚC khi chữ tiêu đề không nhận ra (cách người làm giá đọc file –
    chốt 15.12.2026): (1) theo CÔNG THỨC dòng hạng mục: cột Tổng = cột cộng các ô cùng hàng (=G+H…), các số hạng là VT, NC
    (số hạng thứ 3 = vận chuyển/hao hụt); cột Thành tiền = KL × Tổng. (2) form trống công thức: các cột có tiêu đề nằm GIỮA
    cột KL và nhóm Thành tiền, theo thứ tự = VT, NC, [phụ], Tổng. Chỉ điền cột còn thiếu; trả danh sách cột đã suy."""
    need = [k for k in ("mat", "lab", "tot", "amt") if k not in cols]
    if not need or not cols.get("qty") or not first:
        return []
    q, unit = CI(cols["qty"]), cols.get("unit")
    sums, muls, seen = Counter(), Counter(), 0
    for r in range(first, min(ws.max_row, first + 400) + 1):
        if unit and not ws[f"{unit}{r}"].value:
            continue
        seen += 1
        for c in ws[r]:
            v = c.value
            if c.column <= q or not (isinstance(v, str) and v.startswith("=")):
                continue
            sh = _formula_shape(v, r)
            if not sh:
                continue
            kind, ops = sh
            if kind == "sum" and 2 <= len(ops) <= 4 and all(q < CI(o) < c.column for o in ops):
                sums[(L(c.column), tuple(ops))] += 1
            elif kind == "mul" and cols["qty"] in ops:
                other = ops[1] if ops[0] == cols["qty"] else ops[0]
                muls[(L(c.column), other)] += 1
    got = {}
    if sums:
        best = [k for k, n in sums.most_common() if n >= 2 or seen <= 3]
        best.sort(key=lambda k: (not any(o == k[0] for (_, o) in muls), -sums[k]))   # ưu tiên Tổng được nhân với KL
        if best:
            tc, ops = best[0]
            got["tot"], got["mat"], got["lab"] = tc, ops[0], ops[1]
            if len(ops) == 3:
                got["trans"] = ops[2]
            am = [c for (c, o), n in muls.most_common() if o == tc]
            if am:
                got["amt"] = am[0]
    if not {"mat", "lab", "tot"} <= set(got) and hdr:
        # form trống công thức: theo vị trí các cột có tiêu đề giữa KL và nhóm Thành tiền
        a = CI(cols.get("_amt0") or cols.get("amt")) if (cols.get("_amt0") or cols.get("amt")) else None
        if a:
            mid = [x for x in range(q + 1, a)
                   if L(x) != cols.get("qtyw") and any(ws.cell(rr, x).value not in (None, "") for rr in range(hdr, first))]
            if len(mid) in (3, 4):
                got = {"mat": L(mid[0]), "lab": L(mid[1]), "tot": L(mid[-1]), **({"trans": L(mid[2])} if len(mid) == 4 else {})}
    done = []
    for k, v in got.items():
        if k not in cols and v:
            cols[k] = v
            done.append(k)
    return done


def precheck(wb):
    """Rà trước những thứ đã làm hỏng file thật (chương trình tự xử lý khi dựng khung) – chỉ để BÁO cho người dùng."""
    fn = re.compile(r"(?<![\w.])(CONCAT|TEXTJOIN|IFS|XLOOKUP|SWITCH|MAXIFS|MINIFS|FILTER|UNIQUE|SORT)\(|_xludf\.", re.I)
    n_fn = n_cf = n_nfd = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows(max_row=min(ws.max_row, 3000)):
            for c in row:
                v = c.value
                if isinstance(v, str):
                    if v.startswith("=") and fn.search(re.sub(r'"[^"]*"', "", v)):
                        n_fn += 1
                    elif n_nfd < 200 and re.search("[̀-ͯ]", v):
                        n_nfd += 1
        try:
            n_cf += sum(1 for rng in ws.conditional_formatting for rule in rng.rules
                        if any("#REF!" in str(f) for f in (rule.formula or [])))
        except Exception:
            pass
    notes = []
    if n_fn:
        notes.append(f"{n_fn} công thức dùng hàm Excel đời mới thiếu tiền tố (file xuất từ Google Sheets) – sẽ tự sửa để không ra #NAME?")
    if n_cf:
        notes.append(f"{n_cf} quy tắc tô màu có điều kiện bị hỏng (#REF!) – sẽ tự bỏ")
    if n_nfd >= 200:                              # vài ô lẻ có dấu tách rời là bình thường – chỉ báo khi cả file như vậy
        notes.append("Chữ tiếng Việt lưu dạng dấu tách rời – add-in tự chuẩn hóa khi đọc")
    return notes


def mep_sections(ws, first, cols):
    """Mục MEP nằm TRONG sheet không phải MEP (VD "C. STORM DRAINAGE SYSTEM" trong sheet hạ tầng, "C. MEP WORKS" trong
    sheet Totem): tiêu đề mục có STT chữ (mục lớn 1 chữ cái hoặc có SUBTOTAL) khớp từ khóa hệ – chốt 15.12.2026."""
    sc, dc, d2, ac = cols.get("stt"), cols.get("desc"), cols.get("desc2"), cols.get("amt")
    if not (sc and dc):
        return []
    out = []
    for r in range(first or 10, ws.max_row + 1):
        code = ws[f"{sc}{r}"].value
        if not isinstance(code, str) or code.startswith("=") or not code.strip():
            continue
        amt = ws[f"{ac}{r}"].value if ac else None
        if not (re.fullmatch(r"\s*[A-Z]\s*", code) or (isinstance(amt, str) and "SUBTOTAL" in amt.upper())):
            continue
        t = re.sub(r"dien (tich|giai)|mat dien", " ", norm(f"{ws[f'{dc}{r}'].value or ''} {ws[f'{d2}{r}'].value if d2 else ''}"))
        for rx, c in SYS_KW:
            if re.search(rx, t):
                out.append(f"{code.strip()}. {str(ws[f'{dc}{r}'].value).strip()[:45]}")
                break
    return out


def main(path, out=None):
    wb = openpyxl.load_workbook(path)
    res = []
    for ws in wb.worksheets:
        t = sheet_title(ws)
        nt = norm(t)
        hdr, first, cols = detect_layout(ws)
        qty_parts = cols.pop("_qty_parts", None)
        guessed = infer_by_structure(ws, hdr, first, cols) if cols.get("unit") else []
        cols.pop("_amt0", None)
        has_unit = bool(cols.get("unit"))
        kind, sysc, reason = "KHAC", None, ""
        if not has_unit:
            # Tổng hợp = có công thức trỏ sheet khác ở phần thân (không tính hàng 1–6 chép tiêu đề =Summary!$A$1),
            # hoặc tên/tiêu đề là SUMMARY / TỔNG HỢP (sheet tổng hợp CĐT để trống số) – chốt 14.12.2026
            named = re.search(r"\bsummary\b|tong hop", norm(ws.title) + " " + nt) and not re.search(r"preamble|huong dan|cover|bia", norm(ws.title))
            kind = "TONG_HOP" if (has_sheet_links(ws) or named) else "KHAC"
        else:
            ht = heading_text(ws, (hdr or 12) - 1)
            sysc = sys_of(nt)
            if not sysc and not re.search(NON_MEP, nt) and not re.search(NON_MEP, ht):
                # tên sheet không nói hệ (VD "03. Telecom", "04. P&D") -> đọc tiêu đề in trong sheet
                sysc = sys_of(ht)
            if not sysc and re.search(MULTI_MEP, norm(ws.title) + " | " + nt + " | " + ht):
                # tiêu đề chỉ nói "cơ điện / MEP" chung: tên sheet nói hệ (B10.3.2-ELV…) thì theo tên sheet,
                # không thì 1 sheet nhiều hệ -> tự nhận hệ theo từng mục khi dựng khung
                sysc = sys_of_sheet_name(ws.title)
                if not sysc:
                    sysc = "AUTO"
                    reason = "sheet gộp nhiều hệ MEP – tự nhận hệ theo từng mục"
            if re.search(NON_MEP, nt) and not sysc:
                kind = "KHONG_MEP"
                # có mục MEP lẫn bên trong?
                heads = [norm(ws.cell(r, 3).value) for r in range(first or 10, ws.max_row + 1)
                         if ws.cell(r, 2).value and isinstance(ws.cell(r, 2).value, str)
                         and re.fullmatch(r"[A-Z](\.\d+)?", ws.cell(r, 2).value.strip())]
                body = " ".join(norm(ws.cell(r, 3).value) for r in range(first or 10, ws.max_row + 1))
                hit = [h for h in heads if re.search(MEP_INSIDE, h)]
                mb = re.search(r".{0,40}(dau noi dien|trung the).{0,30}", body)
                if hit or mb:
                    kind = "LAN_MEP"
                    reason = (hit[0] if hit else mb.group(0))[:70]
            elif sysc:
                kind = "MEP"
            if kind in ("KHAC", "KHONG_MEP", "LAN_MEP") and not re.search(r"preliminar|chi phi chung|cover|bia", norm(ws.title) + " " + nt):
                secs = mep_sections(ws, first, cols)
                if secs:
                    kind, sysc = "LAN_MEP", "PART"     # chỉ dựng khung các mục MEP trong sheet
                    reason = "; ".join(secs[:4]) + (f" … (+{len(secs) - 4})" if len(secs) > 4 else "")
        res.append({"sheet": ws.title, "title": t, "kind": kind, "system": sysc,
                    "reason": reason, "header_row": hdr, "first_data_row": first, "cols": cols, "rows": ws.max_row,
                    "qty_parts": qty_parts, "guessed": guessed})
    global _LAST_WB
    _LAST_WB = wb                                    # scan() dùng lại để rà trước (khỏi mở file lần 2)
    w = max(len(x["sheet"]) for x in res)
    for x in res:
        print(f"{x['sheet']:<{w}} | {x['kind']:<9} | {x['system'] or '':<4} | hdr={x['header_row']} first={x['first_data_row']} | {x['title'][:55]}" + (f"  <= có mục MEP: {x['reason']}" if x["reason"] else ""))
    lay = [x for x in res if x["kind"] == "MEP"]
    if lay:
        sigs = {json.dumps(x["cols"], sort_keys=True) for x in lay}
        print("\nBố cục cột các sheet MEP:", "ĐỒNG NHẤT" if len(sigs) == 1 else f"KHÁC NHAU ({len(sigs)} kiểu) – cần kiểm tra")
        print(sigs.pop() if len(sigs) == 1 else "")
    if out:
        cfg = suggest_cfg(res, path)
        json.dump(cfg, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        print(f"\nĐã ghi config đề xuất: {out}")
    return res


FRAME_KEYS = ("qty", "mat", "lab", "tot", "amt")


def suggest_cfg(res, path):
    """Config đề xuất (CHƯA hỏi người dùng). rate_sheet KHÔNG có mặc định – bắt buộc hỏi (Bước 2 câu 7)."""
    lay = [x for x in res if x["kind"] == "MEP" and all(k in x["cols"] for k in FRAME_KEYS)] or [x for x in res if x["kind"] == "MEP"]
    base = lay[0] if lay else None

    def full(c):
        c = dict(c or {})
        if "note" not in c and "amt" in c:          # form không có cột GHI CHÚ: coi cột ngay sau THÀNH TIỀN là cột ghi chú (trống)
            c["note"] = L(CI(c["amt"]) + 1)
        return c
    cand = [x for x in res if x["kind"] in ("MEP", "LAN_MEP", "KHAC") and x["cols"].get("unit")]
    return {
        "input": path, "output": re.sub(r"\.xlsx[m]?$", "", path, flags=re.I) + "_LAMGIA_MEP.xlsx",
        "project_name": "", "revision_label": "R1", "prev_label": "LẦN NỘP TRƯỚC",
        "delete_sheets": [], "clean_names": "broken",
        "factors": dict(DEFAULT_FACTORS),
        "head_office": 0.025, "gfa_m2": None, "autocode": True, "suppliers": {},
        "index_tracker": False, "index_position": "end", "show_prev": False,
        "layout": {"header_row": base["header_row"] if base else 7,
                   "first_data_row": base["first_data_row"] if base else 10,
                   "cols": full(base["cols"]) if base else {},
                   "sheet_cols": {x["sheet"]: full(x["cols"]) for x in cand},
                   "sheet_first": {x["sheet"]: x["first_data_row"] for x in cand if x["first_data_row"]},
                   "sheet_header": {x["sheet"]: x["header_row"] for x in cand if x["header_row"]}},
        "mep_sheets": {x["sheet"]: x["system"] for x in res if x["kind"] == "MEP"},
        "summary_sheets": [x["sheet"] for x in res if x["kind"] == "TONG_HOP"],
        "force_code": {}, "no_autocode_sheets": [],
        "_non_mep": [x["sheet"] for x in res if x["kind"] == "KHONG_MEP"],
        "_mixed": [x["sheet"] for x in res if x["kind"] == "LAN_MEP"],
        "_other": [x["sheet"] for x in res if x["kind"] == "KHAC"],
    }


def scan(path):
    """Dùng bởi Add-in: trả {sheets, cfg, layout_kinds} (không in bảng)."""
    import contextlib
    import io
    with contextlib.redirect_stdout(io.StringIO()):
        res = main(path)
    for x in res:
        x["frameable"] = all(k in x["cols"] for k in FRAME_KEYS)
        # cột còn thiếu (chỉ có nghĩa khi sheet trông như bảng khối lượng – có cột ĐVT) -> giao diện báo rõ + cho chọn tay
        x["missing"] = [k for k in FRAME_KEYS if k not in x["cols"]] if x["cols"].get("unit") else []
    mep = [x for x in res if x["kind"] == "MEP"]
    try:
        notes = precheck(_LAST_WB)
    except Exception as e:                       # rà trước chỉ để báo – không được làm hỏng bước quét
        notes = [f"(không rà trước được: {e})"]
    return {"sheets": res, "cfg": suggest_cfg(res, path), "notes": notes,
            "layout_kinds": len({json.dumps(x["cols"], sort_keys=True) for x in mep})}

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
