# -*- coding: utf-8 -*-
"""ĐIỀN GIÁ – "chọn giá" vào nhóm FROM RATE SHEET (MAT rate / LABOR rate) theo skill điền-giá (Phần E, F, G).

MỘT bộ quy tắc dùng chung cho:
  * skill điền-giá (Claude chạy):  python chon_gia.py "<file>.xlsx" [--sheet "BILL 4.5" ...] [--all] [--apply] [--overwrite] [--out file.xlsx]
  * Add-in Excel (Pyodide):         plan_sheet(SnapshotGrid(...))  -> danh sách ô cần ghi, add-in ghi bằng Office.js

Quy tắc (không tự ý đổi – sửa ở đây thì skill và add-in cùng đổi):
  E. Dòng thường (có ĐVT): P = tham chiếu THẲNG tới ô SUPP có giá CAO NHẤT cùng dòng (vd =T25), hòa giá lấy ô đầu tiên từ trái;
     không ghi MAX/ROUND. Không có giá SUPP -> để trống P và báo. Q = =<SUBC1 LABOR>{n} (vd =AB25).
  F. Dòng "Vật tư phụ": P = =SUMPRODUCT(F{a}:F{b},N{a}:N{b})*5% (F = KL WEC, N = UNIT RATE SELECTED MAT; a..b = các dòng
     của nhóm lớn A.1.1/A.1.2/A.2… nằm trước dòng vật tư phụ, nối tiếp không trùng); Q = =P{n}*25%. Không sửa ô SUBC của dòng này.
  G. Cấm MAX/MIN/ROUND/ROUNDUP/ROUNDDOWN trong ô giá. Ô P/Q đã có công thức khác mẫu, số gõ tay hoặc MAX/ROUND -> KHÔNG ghi đè,
     đưa vào danh sách "cần hỏi" (conflicts); chỉ ghi khi người dùng đồng ý (--overwrite / tick trong add-in).
  Mọi ô P, Q đã ghi: chữ XANH DƯƠNG 0000FF, giữ định dạng số.
"""
import json
import re
import sys
import unicodedata

VERSION = "1.0.0"
BLUE = "0000FF"
BANNED = re.compile(r"\b(MAX|MIN|ROUND|ROUNDUP|ROUNDDOWN|MROUND|CEILING|FLOOR|TRUNC|INT)\s*\(", re.I)
STOP = re.compile(r"^(chi phi khac|cac chi phi khac|cac cong viec khac|cong viec khac)\b")
VTP = re.compile(r"vat tu phu")
BIG_GROUP = re.compile(r"^[A-Z]{1,3}(\.\d+){0,3}\.?$")          # A · A.1 · A.1.1 · B.2 · I · II (nhóm lớn)
NUM_GROUP = re.compile(r"^\d+(\.\d+)?\.?$")                     # 1 · 1.1 (chỉ dùng khi sheet không có nhóm dạng chữ)


def norm(s):
    s = str(s if s is not None else "").lower().replace("đ", "d")
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip()


def col_letter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def col_index(s):
    n = 0
    for ch in s.upper():
        n = n * 26 + ord(ch) - 64
    return n


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


# ---------------------------------------------------------------- nguồn dữ liệu
class SnapshotGrid:
    """Dữ liệu sheet do Add-in gửi sang: values/formulas là mảng 2 chiều tính từ ô A1 (hàng 1, cột 1)."""

    def __init__(self, name, values, formulas):
        self.name, self._v, self._f = name, values or [], formulas or []
        self.max_row = len(self._v)
        self.max_col = max([len(r) for r in self._v] or [0])

    def value(self, r, c):
        try:
            v = self._v[r - 1][c - 1]
        except IndexError:
            return None
        return None if v == "" else v

    def formula(self, r, c):
        try:
            f = self._f[r - 1][c - 1]
        except IndexError:
            return None
        return f if isinstance(f, str) and f.startswith("=") else None   # Office.js trả cả hằng số trong 'formulas'


class OpenpyxlGrid:
    """Dùng cho skill: ws_f = sheet đọc công thức, ws_v = sheet đọc giá trị đã tính (data_only=True)."""

    def __init__(self, ws_f, ws_v):
        self.name, self.ws_f, self.ws_v = ws_f.title, ws_f, ws_v
        self.max_row, self.max_col = ws_f.max_row, min(ws_f.max_column, 120)

    def value(self, r, c):
        v = self.ws_v.cell(r, c).value if self.ws_v is not None else None
        if v is None:
            f = self.ws_f.cell(r, c).value
            if not (isinstance(f, str) and f.startswith("=")):
                v = f
        return None if v == "" else v

    def formula(self, r, c):
        f = self.ws_f.cell(r, c).value
        return f if isinstance(f, str) and f.startswith("=") else None


def text(g, r, c):
    v = g.value(r, c)
    if v is None:
        f = g.formula(r, c)
        return "" if f else ""
    return str(v)


# ---------------------------------------------------------------- nhận cột
def detect(g):
    """Đọc tiêu đề để xác định cột (không giả định cố định P/Q/R:X/AB/F/N)."""
    hdr = src = None
    for r in range(1, min(g.max_row, 20) + 1):
        for c in range(1, g.max_col + 1):
            if norm(g.value(r, c)) == "from rate sheet":
                hdr, src = r, c
                break
        if hdr:
            break
    if not hdr:
        return None
    row = {c: norm(g.value(hdr, c)) for c in range(1, g.max_col + 1)}
    sub = {c: norm(g.value(hdr + 1, c)) for c in range(1, g.max_col + 1)}
    cols = {"hdr": hdr, "P": src, "Q": src + 1}
    sel = [c for c, v in row.items() if v == "unit rate selected"]
    cols["N"] = sel[0] if sel else None
    subc1 = [c for c, v in row.items() if v == "subc1"]
    if subc1:
        cols["SUBC1_LAB"] = subc1[0] + 1
        cols["SUPP"] = list(range(src + 2, subc1[0]))
    else:
        cols["SUBC1_LAB"] = None
        cols["SUPP"] = list(range(src + 2, src + 9))
    form = {}
    for c in range(1, src):
        v = row.get(c, "") + " " + sub.get(c, "")
        v = v.strip()
        if not v:
            continue
        if "stt" not in form and (v.startswith("stt") or v in ("no", "no.", "tt")):
            form["stt"] = c
        elif "unit" not in form and (v.startswith("dvt") or v.startswith("don vi") or v.startswith("unit") or v == "d.v.t"):
            form["unit"] = c
        elif "qtyw" not in form and ("khoi luong wec" in v or "kl wec" in v):
            form["qtyw"] = c
        elif "desc" not in form and any(k in v for k in ("noi dung", "mo ta", "dien giai", "description", "hang muc", "cong viec")):
            form["desc"] = c
    cols.update(form)
    # dòng dữ liệu đầu: sau hàng tiêu đề phụ và hàng số cột ([1], [4'], (2)…)
    first = hdr + 2
    for r in range(hdr + 2, hdr + 5):
        vals = [norm(g.value(r, c)) for c in range(1, src) if g.value(r, c) is not None]
        if vals and all(re.fullmatch(r"[\[(]?[\d' =*+\-/\[\]()]*[\])]?", x) for x in vals) and any("[" in x or "(" in x for x in vals):
            first = r + 1
    cols["first"] = first
    return cols


def missing_cols(cols):
    need = {"unit": "ĐVT", "desc": "Mô tả", "qtyw": "KHỐI LƯỢNG WEC", "N": "UNIT RATE SELECTED", "SUBC1_LAB": "SUBC1 LABOR"}
    return [v for k, v in need.items() if not cols.get(k)]


# ---------------------------------------------------------------- lập kế hoạch
def _same(f1, f2):
    k = lambda s: re.sub(r"[\s$]", "", str(s or "")).upper()
    return k(f1) == k(f2)


def _ref_row_col(f):
    m = re.fullmatch(r"=\s*\$?([A-Z]{1,3})\$?(\d+)\s*", str(f or ""), re.I)
    return (col_index(m.group(1)), int(m.group(2))) if m else None


def _current(g, r, c):
    f = g.formula(r, c)
    if f:
        return f
    v = g.value(r, c)
    return v


def plan_sheet(g):
    """Trả về kế hoạch cho 1 sheet. KHÔNG ghi gì."""
    cols = detect(g)
    out = {"sheet": g.name, "ok": False, "writes": [], "conflicts": [], "no_price": [], "vtp": [], "info": [], "chosen": []}
    if not cols:
        out["info"].append("Không có nhóm FROM RATE SHEET – bỏ qua (sheet chưa dựng khung WEC)")
        return out
    miss = missing_cols(cols)
    if miss:
        out["info"].append("Thiếu cột: " + ", ".join(miss) + " – không chọn giá được")
        return out
    out["ok"] = True
    P, Q, N, F, U, D, AB = cols["P"], cols["Q"], cols["N"], cols["qtyw"], cols["unit"], cols["desc"], cols["SUBC1_LAB"]
    stt = cols.get("stt")
    out["cols"] = {k: col_letter(v) for k, v in cols.items() if k in ("P", "Q", "N", "qtyw", "unit", "desc", "SUBC1_LAB", "stt") and v}
    out["cols"]["SUPP"] = f"{col_letter(cols['SUPP'][0])}:{col_letter(cols['SUPP'][-1])}" if cols["SUPP"] else ""
    first = cols["first"]

    # 1) quét thân bill: dòng hạng mục / tiêu đề nhóm / điểm dừng
    rows, end, total_row = [], g.max_row, None
    for r in range(first, g.max_row + 1):
        unit = g.value(r, U)
        d = norm(g.value(r, D))
        is_item = unit is not None and str(unit).strip() not in ("", "…", "...")
        s = str(g.value(r, stt) or "").strip() if stt else ""
        rows.append((r, is_item, d, s))
        if not is_item and d:
            dd = re.sub(r"^([a-z]{1,3}|\d{1,2}|[ivx]{1,4})[.)/-]\s*", "", d)     # bỏ số thứ tự đầu dòng: "B. CHI PHÍ KHÁC"
            if STOP.match(dd) and "tong cong" not in dd and end == g.max_row:
                end = r - 1                       # mục CHI PHÍ KHÁC / CÁC CÔNG VIỆC KHÁC
            if "tong cong" in d:
                total_row = r                     # dòng TỔNG CỘNG cuối cùng (tổng phụ giữa bill không chặn)
    if total_row:
        end = min(end, total_row - 1)
    rows = [x for x in rows if x[0] <= end]
    out["range"] = f"{first}:{end}"
    has_letter = any((not it) and BIG_GROUP.match(s) for _, it, _, s in rows if s)
    boundary_re = BIG_GROUP if has_letter else NUM_GROUP

    last_boundary = first - 1
    PL, QL, NL, FL, ABL = col_letter(P), col_letter(Q), col_letter(N), col_letter(F), col_letter(AB)
    for r, is_item, d, s in rows:
        if not is_item:
            if s and boundary_re.match(s):
                last_boundary = r
            continue
        if VTP.search(d):
            # ---------- Phần F: vật tư phụ
            a, b = last_boundary + 1, r - 1
            last_boundary = r                      # nhóm vật tư phụ kế tiếp nối tiếp, không tính trùng
            if a > b:
                out["info"].append(f"Dòng {r} (vật tư phụ): không có dòng hạng mục phía trên trong nhóm – bỏ qua")
                continue
            fp = f"=SUMPRODUCT({FL}{a}:{FL}{b},{NL}{a}:{NL}{b})*5%"
            fq = f"={PL}{r}*25%"
            out["vtp"].append({"row": r, "range": f"{a}:{b}", "P": fp, "Q": fq})
            for c, L_, fx in ((P, PL, fp), (Q, QL, fq)):
                cur = _current(g, r, c)
                if cur in (None, ""):
                    out["writes"].append({"addr": f"{L_}{r}", "row": r, "formula": fx, "kind": "vtp"})
                elif _same(cur, fx):
                    continue
                else:
                    out["conflicts"].append({"addr": f"{L_}{r}", "row": r, "current": str(cur), "proposed": fx,
                                             "reason": "dòng vật tư phụ có công thức khác mẫu" if not BANNED.search(str(cur)) else "có MAX/ROUND (Phần G)",
                                             "kind": "vtp"})
            continue
        # ---------- Phần E: dòng thường
        best, bestc, texts = None, None, []
        for c in cols["SUPP"]:
            v = g.value(r, c)
            if is_num(v) and v > 0 and (best is None or v > best):
                best, bestc = v, c
            elif isinstance(v, str) and v.strip() and re.search(r"\d", v):
                texts.append(f"{col_letter(c)}{r}")
        if texts:
            out["info"].append(f"Dòng {r}: ô SUPP có giá dạng chữ (không tính): {', '.join(texts)}")
        # P
        curP = _current(g, r, P)
        if bestc is None:
            out["no_price"].append({"row": r, "desc": str(g.value(r, D) or "")[:80]})
        else:
            fp = f"={col_letter(bestc)}{r}"
            ref = _ref_row_col(curP) if isinstance(curP, str) else None
            if curP in (None, "") or (ref and ref[1] == r and ref[0] in cols["SUPP"]):
                if not _same(curP, fp):
                    out["writes"].append({"addr": f"{PL}{r}", "row": r, "formula": fp, "kind": "P",
                                          "note": (f"đổi từ {curP}" if curP else "")})
                out["chosen"].append({"row": r, "cell": f"{col_letter(bestc)}{r}", "price": best})
            else:
                out["conflicts"].append({"addr": f"{PL}{r}", "row": r, "current": str(curP), "proposed": fp,
                                         "reason": "có MAX/ROUND (Phần G)" if BANNED.search(str(curP)) else "ô P đã có công thức/giá khác mẫu",
                                         "kind": "P", "price": best})
        # Q
        fq = f"={ABL}{r}"
        curQ = _current(g, r, Q)
        if curQ in (None, ""):
            out["writes"].append({"addr": f"{QL}{r}", "row": r, "formula": fq, "kind": "Q"})
        elif not _same(curQ, fq):
            out["conflicts"].append({"addr": f"{QL}{r}", "row": r, "current": str(curQ), "proposed": fq,
                                     "reason": "có MAX/ROUND (Phần G)" if BANNED.search(str(curQ)) else "ô Q đã có công thức/giá khác mẫu",
                                     "kind": "Q"})
    out["summary"] = {"ghi": len(out["writes"]), "can_hoi": len(out["conflicts"]), "khong_gia": len(out["no_price"]),
                      "vat_tu_phu": len(out["vtp"])}
    return out


def audit_sheet(g):
    """Phần G – rà soát: liệt kê ô giá (P, Q, SUPP, SUBC) đang dùng MAX/MIN/ROUND…"""
    cols = detect(g)
    if not cols:
        return []
    cand = [cols["P"], cols["Q"]] + cols["SUPP"] + ([cols["SUBC1_LAB"] - 1, cols["SUBC1_LAB"]] if cols.get("SUBC1_LAB") else [])
    bad = []
    for r in range(cols["first"], g.max_row + 1):
        for c in cand:
            f = g.formula(r, c)
            if f and BANNED.search(f):
                bad.append({"addr": f"{col_letter(c)}{r}", "formula": f})
    return bad


def plan_snapshot_json(payload):
    """Cầu nối cho Add-in: payload JSON {"sheets":[{"name","values","formulas"}], "audit":bool} -> JSON kế hoạch."""
    data = json.loads(payload) if isinstance(payload, str) else payload
    res = []
    for s in data["sheets"]:
        g = SnapshotGrid(s["name"], s["values"], s["formulas"])
        p = plan_sheet(g)
        if data.get("audit"):
            p["audit"] = audit_sheet(g)
        res.append(p)
    return json.dumps({"version": VERSION, "sheets": res}, ensure_ascii=False)


# ---------------------------------------------------------------- CLI cho skill
def _cli(argv):
    import argparse
    import os
    import openpyxl
    from openpyxl.styles import Font
    ap = argparse.ArgumentParser(description="Chọn giá vào FROM RATE SHEET (skill điền-giá)")
    ap.add_argument("file")
    ap.add_argument("--sheet", action="append", default=[], help="tên sheet (lặp lại được); bỏ trống = sheet đang chọn")
    ap.add_argument("--all", action="store_true", help="mọi sheet có nhóm FROM RATE SHEET")
    ap.add_argument("--apply", action="store_true", help="ghi vào file (mặc định chỉ xem kế hoạch)")
    ap.add_argument("--overwrite", action="store_true", help="ghi đè cả các ô 'cần hỏi' (chỉ khi người dùng đã đồng ý)")
    ap.add_argument("--out", help="file kết quả (mặc định: ghi đè file vào)")
    a = ap.parse_args(argv)
    wb = openpyxl.load_workbook(a.file)
    try:
        wbv = openpyxl.load_workbook(a.file, data_only=True)
    except Exception:
        wbv = None
    names = a.sheet or ([ws.title for ws in wb.worksheets] if a.all else [wb.active.title])
    plans = []
    for n in names:
        ws = wb[n]
        g = OpenpyxlGrid(ws, wbv[n] if wbv is not None else None)
        p = plan_sheet(g)
        if a.all and not p["ok"]:
            continue
        p["audit"] = audit_sheet(g)
        plans.append(p)
        if a.apply and p["ok"]:
            todo = p["writes"] + (p["conflicts"] if a.overwrite else [])
            for w in todo:
                cell = ws[w["addr"]]
                cell.value = w.get("formula") or w.get("proposed")
                f = cell.font
                cell.font = Font(name=f.name, size=f.size, bold=f.bold, italic=f.italic, color=BLUE)
    if a.apply:
        out = a.out or a.file
        wb.save(out)
    print(json.dumps({"version": VERSION, "file": a.file, "applied": bool(a.apply), "sheets": plans}, ensure_ascii=False, indent=1))
    if not a.apply:
        print("\n(Chỉ xem kế hoạch – thêm --apply để ghi; ô 'conflicts' cần hỏi người dùng trước khi dùng --overwrite)", file=sys.stderr)


if __name__ == "__main__":
    _cli(sys.argv[1:])
