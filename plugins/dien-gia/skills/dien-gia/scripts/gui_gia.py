#!/usr/bin/env python3
"""GỬI GIÁ – hoàn thiện hồ sơ giá MEP để gửi Chủ đầu tư (chốt 17.12.2026, theo file mẫu người dùng đã gửi).

Đầu vào: file làm giá đã dựng khung (có INDEX, vùng làm việc N:AJ ngoài vùng in). Không sửa file gốc:
  check(path, name)            -> báo cáo kiểm tra (không ghi gì)
  finalize(path, out, opts)    -> ghi FILE GỬI MỚI ở `out`

Các bước (đúng thứ tự người dùng làm tay):
 1. Hệ số: đọc hàng hệ số trên INDEX (W Rate, W-PRELIM, W - HS, NTP, WEC, PRE), name W_rate…, cột FACTOR theo mã;
    ô đơn giá phải nhân đúng ô W Rate của sheet; dòng có giá mà hệ số dòng trống/0/lỗi -> báo. Người dùng XÁC NHẬN.
    Ô lỗi công thức (#REF!, #N/A, #VALUE!…) trong vùng in -> báo (giá trị lấy theo lần Lưu gần nhất trong Excel).
 2. Cột đơn giá Vật tư / Nhân công trong vùng in: mọi dòng hạng mục phải là công thức =ROUND(…,0).
 3. Chỉ khi bước 2 sạch: chuyển các ô đó thành SỐ CHẾT (giá trị Excel đã tính). Công thức khác trong vùng in mà trỏ ra
    ngoài vùng in / sheet bị xóa cũng thành số (nếu không sẽ #REF!). H = F+G, I = D*H… giữ công thức.
 4. Xóa sheet INDEX (và RATE, TPM_CHO_CLAUDE nếu có – người dùng bỏ chọn được), xóa MỌI thứ ngoài vùng in (khung điền giá,
    giá NCC, công thức, ghi chú/note, định dạng có điều kiện, kiểu cột/hàng); name trỏ tới sheet đã xóa.
    Ghi chú (comment) TRONG vùng in giữ nguyên trừ khi người dùng chọn xóa (file mẫu giữ).
    Tên file: thay "HS x.xx" bằng hệ số WEC đang chọn (giá trị W - HS, làm tròn 2 số), không có thì thêm " - HS x.xx".
 5. Màu nền trong vùng in: ô khác màu với phần lớn hàng (tô đánh dấu lẻ), hàng hạng mục tô màu hiếm -> đưa về màu chung.
    Trắng đặc = không màu.
"""
import json
import re
import unicodedata
from collections import Counter
from copy import copy

VERSION = "1.0.0"
ERRS = ("#REF!", "#N/A", "#VALUE!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!")
WORK_SHEETS = ("INDEX", "RATE", "TPM_CHO_CLAUDE")          # sheet làm việc – mặc định xóa khi gửi
ROUND_RE = re.compile(r"^=\s*ROUND\s*\((.*),\s*0\s*\)\s*$", re.I | re.S)
LIMIT = 200                                                 # số dòng chi tiết tối đa mỗi danh sách báo cáo


def norm(s):
    s = unicodedata.normalize("NFD", str(s or "")).replace("đ", "d").replace("Đ", "D")
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", s).strip().lower()


def _col(n):
    from openpyxl.utils import get_column_letter
    return get_column_letter(n)


def _cidx(s):
    from openpyxl.utils import column_index_from_string
    return column_index_from_string(s)


def pa_box(ws):
    """Vùng in (vùng đầu tiên) -> (c1, r1, c2, r2) hoặc None."""
    from openpyxl.utils import range_boundaries
    pa = ws.print_area
    if not pa:
        return None
    first = str(pa).split(",")[0].split("!")[-1].replace("$", "")
    try:
        c1, r1, c2, r2 = range_boundaries(first)
    except Exception:
        return None
    if c1 is None or r1 is None:
        return None
    return c1, r1, c2, r2


def _inside(box, r, c):
    return box[0] <= c <= box[2] and box[1] <= r <= box[3]


def _is_formula(v):
    return isinstance(v, str) and v.startswith("=")


def _is_err(v):
    return isinstance(v, str) and v.strip().upper() in ERRS


# ------------------------------------------------------------------ tham chiếu trong công thức
_STR = re.compile(r'"(?:[^"]|"")*"')
_REF = re.compile(r"(?<![A-Za-z0-9_.$])(?:(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!)?"
                  r"(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)(?![A-Za-z0-9_(])")
_NAME = re.compile(r"(?<![A-Za-z0-9_.!$'])([A-Za-z_\\][A-Za-z0-9_.]*)(?![A-Za-z0-9_.(!])")


def refs(formula):
    """[(sheet|None, c1, r1, c2, r2)] – cột/hàng None = cả cột/cả hàng."""
    f = _STR.sub('""', formula[1:] if formula.startswith("=") else formula)
    out = []
    for m in _REF.finditer(f):
        sheet = (m.group(1) or "").replace("''", "'") or m.group(2) or None
        part = m.group(3).replace("$", "")
        a, _, b = part.partition(":")
        b = b or a

        def one(x):
            mm = re.match(r"^([A-Z]{1,3})?(\d+)?$", x)
            col = _cidx(mm.group(1)) if mm and mm.group(1) else None
            row = int(mm.group(2)) if mm and mm.group(2) else None
            return col, row
        ca, ra = one(a)
        cb, rb = one(b)
        out.append((sheet, ca, ra, cb, rb))
    return out


def names_in(formula, known):
    f = _REF.sub(" ", _STR.sub('""', formula))          # bỏ địa chỉ ô trước (A$1 không phải name "A")
    return [m.group(1) for m in _NAME.finditer(f) if m.group(1) in known]


def _name_target(dn):
    """name -> (sheet, c1, r1, c2, r2) hoặc None (hằng số / lỗi)."""
    t = str(dn.attr_text or "")
    if "#REF!" in t:
        return ("#REF!", None, None, None, None)
    rr = refs("=" + t)
    return rr[0] if rr and rr[0][0] else None


# ------------------------------------------------------------------ cột của sheet giá
def price_cols(ws, box):
    """Sheet có khung giá: tìm cột Vật tư / Nhân công (trong vùng in), ô W Rate (hàng 1-2) và cột Hệ số dòng (ngoài vùng in)."""
    c1, r1, c2, r2 = box
    mat = lab = hdr = None
    for r in range(r1, min(r2, r1 + 14) + 1):
        for c in range(c1, c2 + 1):
            t = norm(ws.cell(r, c).value)
            if not t:
                continue
            if mat is None and (t.startswith("vat tu") or t.startswith("material")):
                mat, hdr = c, r
            elif lab is None and (t.startswith("nhan cong") or t.startswith("labor") or t.startswith("labour")):
                lab, hdr = c, max(hdr or r, r)
    if not mat or not lab:
        return None
    unit = qty = None
    for r in range(r1, hdr + 1):
        for c in range(c1, c2 + 1):
            t = norm(ws.cell(r, c).value)
            if unit is None and (t.startswith("don vi") or t == "unit" or t.startswith("dvt")):
                unit = c
            if qty is None and (t.startswith("khoi luong") or t.startswith("qty") or t.startswith("quantity")):
                qty = c
    wcell = None
    for c in range(1, min(ws.max_column, 80) + 1):
        if norm(ws.cell(1, c).value) == "w rate":
            wcell = (c, 2)
            break
    fac = None
    for r in range(max(1, hdr - 2), hdr + 1):
        for c in range(c2 + 1, min(ws.max_column, 80) + 1):
            if norm(ws.cell(r, c).value) == "he so":
                fac = c
    return {"mat": mat, "lab": lab, "hdr": hdr, "unit": unit or 3, "qty": qty or 4, "w": wcell, "fac": fac}


def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def item_rows(ws, box, pc):
    rows = []
    for r in range(pc["hdr"] + 1, box[3] + 1):
        m, l = ws.cell(r, pc["mat"]).value, ws.cell(r, pc["lab"]).value
        u, q = ws.cell(r, pc["unit"]).value, ws.cell(r, pc["qty"]).value
        if m is not None or l is not None or (isinstance(u, str) and u.strip() and _num(q)):
            rows.append(r)
    return rows


# ------------------------------------------------------------------ màu nền
def fill_key(cell):
    f = cell.fill
    if f is None or not f.fill_type:
        return "none"
    col = f.fgColor
    if f.fill_type == "solid":
        if col.type == "rgb" and str(col.rgb).upper() in ("FFFFFFFF", "00FFFFFF"):
            return "none"
        if col.type == "theme" and col.theme == 0 and not col.tint:
            return "none"
        if col.type == "indexed" and col.indexed in (9, 1):
            return "none"
    if col.type == "rgb":
        c = "#" + str(col.rgb)[-6:]
    elif col.type == "theme":
        c = f"theme{col.theme}{'%+d%%' % round(col.tint * 100) if col.tint else ''}"
    else:
        c = f"idx{col.indexed}"
    return f"{f.fill_type}:{c}"


def fill_plan(ws, box, pc, keep_noted=False):
    """[(addr, key_cũ, key_mới, ô_mẫu|None)] – ô_mẫu None = bỏ màu. keep_noted: giữ màu ô có ghi chú (đánh dấu sửa đổi)."""
    c1, r1, c2, r2 = box
    start = (pc["hdr"] + 1) if pc else r1 + 10
    items = set(item_rows(ws, box, pc)) if pc else set()
    rowmaj, rowcells = {}, {}
    from openpyxl.cell.cell import MergedCell
    for r in range(start, r2 + 1):
        keys = [(c, fill_key(ws.cell(r, c))) for c in range(c1, c2 + 1) if not isinstance(ws.cell(r, c), MergedCell)]
        if not keys:
            continue
        cnt = Counter(k for _, k in keys)
        top = max(cnt.items(), key=lambda kv: (kv[1], kv[0] == "none"))[0]
        rowmaj[r], rowcells[r] = top, keys
    out = []
    items = {r for r in items if r in rowmaj}
    imaj = Counter(rowmaj[r] for r in items) if items else Counter()
    common = imaj.most_common(1)[0][0] if imaj else "none"
    rare = max(3, int(0.05 * len(items)))
    for r in sorted(rowmaj):
        target = rowmaj[r]
        if r in items and target != common and target != "none" and imaj[target] <= rare:
            target = common                                  # cả hàng hạng mục tô màu hiếm (đánh dấu) -> màu chung
        ref = None
        if target != "none":
            ref = next((c for c, k in rowcells[r] if k == target), None)
            if ref is None:                                  # màu chung lấy từ hàng hạng mục khác
                rr = next((x for x in sorted(items) if rowmaj[x] == target), None)
                ref = (rr, next(c for c, k in rowcells[rr] if k == target)) if rr else None
                if ref is None:
                    continue
            else:
                ref = (r, ref)
        for c, k in rowcells[r]:
            if k != target and not (keep_noted and ws.cell(r, c).comment):
                out.append((f"{_col(c)}{r}", k, target, f"{_col(ref[1])}{ref[0]}" if ref else None))
    return out


# ------------------------------------------------------------------ KIỂM TRA
def _load(path):
    import openpyxl
    return openpyxl.load_workbook(path), openpyxl.load_workbook(path, data_only=True)


def hs_text(v):
    s = f"{round(float(v), 2):.2f}".rstrip("0")
    return s + "0" if s.endswith(".") else s


def file_name(name, hs):
    name = name or "BOQ.xlsx"
    base, dot, ext = name.rpartition(".")
    if not dot or len(ext) > 5:
        base, ext = name, "xlsx"
    if hs is None:
        return f"{base}.{ext}"
    if re.search(r"\bHS\s*\d+(?:[.,]\d+)?", base, re.I):
        base = re.sub(r"\bHS\s*\d+(?:[.,]\d+)?", f"HS {hs}", base, count=1, flags=re.I)
    else:
        base = f"{base} - HS {hs}"
    return f"{base}.{ext}"


def _factors(wb, wbv):
    out = {"index": [], "names": [], "codes": [], "flags": [], "hs": None}
    known = {}
    for nm, dn in wb.defined_names.items():
        tg = _name_target(dn)
        if nm in ("W_rate", "NTP", "WEC", "PRE"):
            val = None
            if tg and tg[0] in wbv.sheetnames and tg[1]:
                val = wbv[tg[0]].cell(tg[2], tg[1]).value
            out["names"].append({"name": nm, "ref": str(dn.attr_text), "value": val})
            known[nm] = val
    if "INDEX" in wb.sheetnames:
        ws, wv = wb["INDEX"], wbv["INDEX"]
        for c in range(1, min(ws.max_column, 40) + 1):
            lab = ws.cell(1, c).value
            v2 = ws.cell(2, c).value
            if isinstance(lab, str) and not lab.startswith("=") and (_num(v2) or _is_formula(v2)):
                if norm(lab) in ("gfa (m2)",):
                    continue
                out["index"].append({"label": str(lab).strip(), "cell": f"INDEX!{_col(c)}2",
                                     "formula": ws.cell(2, c).value if _is_formula(ws.cell(2, c).value) else None,
                                     "value": wv.cell(2, c).value})
        fcol = ccol = None
        for r in range(3, 8):
            for c in range(1, min(ws.max_column, 40) + 1):
                t = norm(ws.cell(r, c).value)
                if t == "factor":
                    fcol = c
                if t == "code":
                    ccol = c
        if fcol and ccol:
            dist = Counter()
            for r in range(6, ws.max_row + 1):
                code = ws.cell(r, ccol).value
                if not isinstance(code, str) or not re.match(r"^[A-Z][A-Z0-9_\-]*$", code.strip()):   # bỏ dòng tổng/ghi chú cuối INDEX
                    continue
                f, v = ws.cell(r, fcol).value, wv.cell(r, fcol).value
                dist[str(f) if f is not None else "(trống)"] += 1
                if f is None or _is_err(v) or (_num(v) and v == 0):
                    out["flags"].append(f"INDEX!{_col(fcol)}{r}: mã {code} hệ số {'trống' if f is None else v}")
            out["codes"] = [{"expr": k, "count": n} for k, n in dist.most_common()]
    w = known.get("W_rate")
    if not _num(w):
        w = next((x["value"] for x in out["index"] if norm(x["label"]) in ("w - hs", "w-hs", "w hs")), None)
    out["hs"] = hs_text(w) if _num(w) else None
    out["hs_value"] = w if _num(w) else None
    return out


def check(path, name="", wbs=None):
    wb, wbv = wbs or _load(path)
    del_names = [s for s in wb.sheetnames if s.upper() in WORK_SHEETS]
    rep = {"version": VERSION, "factors": _factors(wb, wbv), "sheets": [], "errors": [], "nocache": 0,
           "round_bad": [], "round_ok": 0, "empty_price": [], "w_bad": [], "rowfac_bad": [],
           "fills": [], "fill_count": 0, "outside": [], "work_sheets": del_names, "no_pa": [],
           "comments_in": [], "ext_refs": [], "names_del": [], "zero_head": []}
    hs = rep["factors"]["hs"]
    rep["file_name"] = file_name(name, hs)
    boxes = {}
    for ws in wb.worksheets:
        if ws.title in del_names:
            continue
        box = pa_box(ws)
        if not box:
            rep["no_pa"].append(ws.title)
            continue
        boxes[ws.title] = box
    known = {nm: _name_target(dn) for nm, dn in wb.defined_names.items()}
    for nm, tg in known.items():
        if tg and (tg[0] == "#REF!" or tg[0] in del_names):
            rep["names_del"].append(nm)
    for title, box in boxes.items():
        ws, wv = wb[title], wbv[title]
        c1, r1, c2, r2 = box
        pc = price_cols(ws, box)
        info = {"sheet": title, "area": f"{_col(c1)}{r1}:{_col(c2)}{r2}", "price": bool(pc), "items": 0}
        # lỗi công thức + công thức trỏ ra ngoài vùng in
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
            for c in row:
                v = c.value
                if not _is_formula(v):
                    continue
                cv = wv.cell(c.row, c.column).value
                if _is_err(cv) or "#REF!" in v.upper():
                    rep["errors"].append({"addr": f"{title}!{c.coordinate}", "value": cv if _is_err(cv) else "#REF!", "formula": v[:80]})
                why = _outside_ref(v, title, box, boxes, del_names, known)
                if why and not (pc and c.column in (pc["mat"], pc["lab"]) and ROUND_RE.match(v)):
                    rep["ext_refs"].append({"addr": f"{title}!{c.coordinate}", "formula": v[:80], "why": why, "value": cv})
            for c in row:
                if c.comment:
                    rep["comments_in"].append({"addr": f"{title}!{c.coordinate}", "text": c.comment.text[:80]})
        if pc:
            rows = item_rows(ws, box, pc)
            info["items"] = len(rows)
            wcol = _col(pc["w"][0]) if pc["w"] else None
            for r in rows:
                priced = False
                for c in (pc["mat"], pc["lab"]):
                    v = ws.cell(r, c).value
                    a = f"{title}!{_col(c)}{r}"
                    if v is None:
                        continue
                    if _is_formula(v):
                        m = ROUND_RE.match(v)
                        if not m:
                            rep["round_bad"].append({"addr": a, "kind": "công thức không ROUND", "formula": v[:80]})
                            continue
                        rep["round_ok"] += 1
                        inner = m.group(1).replace("$", "").upper()
                        if wcol and f"{wcol}2" not in re.findall(r"[A-Z]{1,3}\d+", inner) and "W_RATE" not in inner:
                            rep["w_bad"].append({"addr": a, "formula": v[:80], "want": f"${wcol}$2 (W Rate)"})
                        cv = wv.cell(r, c).value
                        if cv is None:
                            rep["nocache"] += 1          # Excel chưa ghi kết quả tính (file chưa Lưu bằng Excel)
                        priced = priced or (_num(cv) and cv != 0)
                    elif _num(v):
                        rep["round_bad"].append({"addr": a, "kind": "số gõ tay", "formula": v})
                        priced = priced or v != 0
                    # chữ (Excluded, Rate only…) – bỏ qua
                if ws.cell(r, pc["mat"]).value is None and ws.cell(r, pc["lab"]).value is None and _num(ws.cell(r, pc["qty"]).value):
                    rep["empty_price"].append(f"{title}!{_col(pc['mat'])}{r}")
                if priced and pc["fac"]:
                    fv = wv.cell(r, pc["fac"]).value
                    if fv is None or _is_err(fv) or (_num(fv) and fv == 0):
                        rep["rowfac_bad"].append({"addr": f"{title}!{_col(pc['fac'])}{r}", "value": fv})
        fp = fill_plan(ws, box, pc)
        rep["fill_count"] += len(fp)
        for a, old, new, ref in fp[:LIMIT]:
            rep["fills"].append({"addr": f"{title}!{a}", "old": old, "new": new, "note": bool(ws[a].comment)})
        # ô tiêu đề (trên bảng) là công thức mà đang hiện 0 – VD "GÓI THẦU CHÍNH" trỏ ô trống ở Summary: người dùng gõ lại
        top = (pc["hdr"] - 1) if pc else min(box[3], 8)
        for row in ws.iter_rows(min_row=box[1], max_row=top, min_col=box[0], max_col=box[2]):
            for c in row:
                if _is_formula(c.value) and _num(wv.cell(c.row, c.column).value) and wv.cell(c.row, c.column).value == 0:
                    rep["zero_head"].append({"addr": f"{title}!{c.coordinate}", "formula": c.value[:60]})
        # ngoài vùng in
        right = below = cm = 0
        for (r, c), cell in ws._cells.items():
            if _inside(box, r, c):
                continue
            if cell.value is not None:
                if c > c2:
                    right += 1
                else:
                    below += 1
            if cell.comment:
                cm += 1
        if right or below or cm:
            rep["outside"].append({"sheet": title, "cols": f"{_col(c2 + 1)}→" if right else "", "right": right, "below": below, "comments": cm})
        rep["sheets"].append(info)
    for k in ("errors", "round_bad", "w_bad", "rowfac_bad", "comments_in", "ext_refs"):
        rep[k + "_count"] = len(rep[k])
        rep[k] = rep[k][:LIMIT]
    rep["empty_count"] = len(rep["empty_price"])
    rep["empty_price"] = rep["empty_price"][:LIMIT]
    rep["ready"] = not rep["round_bad_count"] and rep["round_ok"] > 0
    return rep


def _outside_ref(formula, title, box, boxes, del_names, known):
    for sh, ca, ra, cb, rb in refs(formula):
        sh = sh or title
        if sh in del_names:
            return f"trỏ sheet {sh} (sẽ xóa)"
        b = boxes.get(sh)
        if not b:
            continue
        if (ca and max(ca, cb or ca) > b[2]) or (ra and max(ra, rb or ra) > b[3]):
            return f"trỏ ngoài vùng in {sh}"
    for nm in names_in(formula, known):
        tg = known.get(nm)
        if tg and (tg[0] == "#REF!" or tg[0] in del_names):
            return f"name {nm} trỏ {tg[0]}"
        if tg and tg[0] in boxes and tg[1] and (tg[1] > boxes[tg[0]][2] or tg[2] > boxes[tg[0]][3]):
            return f"name {nm} ngoài vùng in"
    return None


# ------------------------------------------------------------------ HOÀN THIỆN (ghi file mới)
def _clip(sqref, box):
    from openpyxl.worksheet.cell_range import CellRange
    b = CellRange(min_col=box[0], min_row=box[1], max_col=box[2], max_row=box[3])
    keep = []
    for part in str(sqref).split():
        cr = CellRange(part)
        if cr.isdisjoint(b):
            continue
        keep.append(cr.intersection(b).coord)
    return keep


def finalize(path, out, opts=None, name=""):
    from openpyxl.formatting.formatting import ConditionalFormattingList
    from openpyxl.styles import PatternFill
    opts = opts or {}
    wb, wbv = _load(path)
    rep = check(path, name, (wb, wbv))
    if not rep["ready"]:
        raise ValueError(f"Còn {rep['round_bad_count']} ô đơn giá Vật tư/Nhân công chưa ở công thức ROUND – sửa rồi Kiểm tra lại "
                         "(chỉ chuyển số chết khi đã ROUND hết).")
    dels = [s for s in rep["work_sheets"] if s in (opts.get("delete_sheets") if opts.get("delete_sheets") is not None else rep["work_sheets"])]
    known = {nm: _name_target(dn) for nm, dn in wb.defined_names.items()}
    boxes = {ws.title: pa_box(ws) for ws in wb.worksheets if ws.title not in dels and pa_box(ws)}
    done = {"values": 0, "ext_values": 0, "fills": 0, "cells_removed": 0, "comments_removed": 0, "merged_removed": 0,
            "cf_dropped": 0, "sheets_deleted": dels, "names_deleted": [], "nocache": []}
    for title, box in boxes.items():
        ws, wv = wb[title], wbv[title]
        pc = price_cols(ws, box)
        # 3) số chết: đơn giá VT/NC (ROUND) + công thức khác trỏ ra ngoài vùng in / sheet xóa
        for row in ws.iter_rows(min_row=box[1], max_row=box[3], min_col=box[0], max_col=box[2]):
            for c in row:
                v = c.value
                if not _is_formula(v):
                    continue
                main = pc and c.column in (pc["mat"], pc["lab"]) and c.row > pc["hdr"] and ROUND_RE.match(v)
                if main or _outside_ref(v, title, box, boxes, dels, known):
                    cv = wv.cell(c.row, c.column).value
                    if cv is None and main:              # đơn giá phải có số đã tính; công thức khác trả "" -> ô trống
                        done["nocache"].append(f"{title}!{c.coordinate}")
                        continue
                    c.value = cv
                    done["values" if main else "ext_values"] += 1
        # 5) màu nền
        if opts.get("clean_fills", True):
            for a, old, new, ref in fill_plan(ws, box, pc, opts.get("keep_noted_fills", False)):
                ws[a].fill = copy(ws[ref].fill) if ref else PatternFill(fill_type=None)
                done["fills"] += 1
        # ghi chú trong vùng in (tùy chọn)
        if opts.get("del_comments_in"):
            for row in ws.iter_rows(min_row=box[1], max_row=box[3], min_col=box[0], max_col=box[2]):
                for c in row:
                    if c.comment:
                        c.comment = None
                        done["comments_removed"] += 1
        # 4) xóa mọi thứ ngoài vùng in
        for mr in list(ws.merged_cells.ranges):
            if not (box[0] <= mr.min_col and mr.max_col <= box[2] and box[1] <= mr.min_row and mr.max_row <= box[3]):
                ws.merged_cells.remove(mr)
                done["merged_removed"] += 1
        for key in [k for k in ws._cells if not _inside(box, k[0], k[1])]:
            if ws._cells[key].comment:
                done["comments_removed"] += 1
            del ws._cells[key]
            done["cells_removed"] += 1
        cfl = ConditionalFormattingList()
        for cf in ws.conditional_formatting:
            keep = _clip(cf.sqref, box)
            if not keep:
                done["cf_dropped"] += 1
                continue
            for rule in cf.rules:
                cfl.add(" ".join(keep), rule)
        ws.conditional_formatting = cfl
        for dv in list(ws.data_validations.dataValidation):
            keep = _clip(dv.sqref, box)
            if keep:
                dv.sqref = " ".join(keep)
            else:
                ws.data_validations.dataValidation.remove(dv)
        ws._hyperlinks = [h for h in ws._hyperlinks if h.ref and _clip(h.ref, box)]
        for k in list(ws.column_dimensions):
            d = ws.column_dimensions[k]
            lo = d.min or _cidx(k)
            if lo > box[2]:
                del ws.column_dimensions[k]
            elif d.max and d.max > box[2]:
                d.max = box[2]
        for r in [r for r in ws.row_dimensions if r > box[3]]:
            del ws.row_dimensions[r]
    if done["nocache"]:
        raise ValueError(f"{len(done['nocache'])} ô chưa có giá trị đã tính (VD {done['nocache'][0]}) – trong Excel bấm Lưu (Ctrl+S) "
                         "để Excel ghi kết quả tính, rồi chạy lại.")
    # sheet không có vùng in: công thức trỏ sheet sắp xóa -> số
    for ws in wb.worksheets:
        if ws.title in dels or ws.title in boxes:
            continue
        wv = wbv[ws.title]
        for row in ws.iter_rows():
            for c in row:
                if _is_formula(c.value) and _outside_ref(c.value, ws.title, (1, 1, 16384, 1048576), boxes, dels, known):
                    c.value = wv.cell(c.row, c.column).value
                    done["ext_values"] += 1
    for s in dels:
        del wb[s]
    for nm in list(wb.defined_names):
        tg = known.get(nm)
        if tg and (tg[0] == "#REF!" or tg[0] in dels):
            del wb.defined_names[nm]
            done["names_deleted"].append(nm)
    for ws in wb.worksheets:
        for nm in list(ws.defined_names):
            tg = _name_target(ws.defined_names[nm])
            if tg and (tg[0] == "#REF!" or tg[0] in dels):
                del ws.defined_names[nm]
                done["names_deleted"].append(nm)
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws is wb.worksheets[0]
    wb.save(out)
    done["file_name"] = rep["file_name"]
    done["hs"] = rep["factors"]["hs"]
    done["left"] = verify(out)
    return done


def verify(path):
    """Soát file gửi: công thức trỏ sheet không còn / ra ngoài vùng in / #REF!, ô ngoài vùng in còn sót."""
    import openpyxl
    wb = openpyxl.load_workbook(path)
    boxes = {ws.title: pa_box(ws) for ws in wb.worksheets}
    known = {nm: _name_target(dn) for nm, dn in wb.defined_names.items()}
    bad, outside = [], 0
    for ws in wb.worksheets:
        box = boxes[ws.title]
        for (r, c), cell in ws._cells.items():
            if box and not _inside(box, r, c):
                outside += 1
            v = cell.value
            if not _is_formula(v):
                continue
            if "#REF!" in v.upper():
                bad.append(f"{ws.title}!{cell.coordinate}: #REF!")
                continue
            for sh, *_ in refs(v):
                if sh and sh not in boxes:
                    bad.append(f"{ws.title}!{cell.coordinate}: trỏ sheet {sh} không còn")
                    break
            else:
                b = {k: x for k, x in boxes.items() if x}
                why = _outside_ref(v, ws.title, box or (1, 1, 16384, 1048576), b, [], known)
                if why:
                    bad.append(f"{ws.title}!{cell.coordinate}: {why}")
    return {"bad": bad[:LIMIT], "bad_count": len(bad), "outside_cells": outside}


# ------------------------------------------------------------------ cầu nối add-in / CLI
def check_json(s):
    a = json.loads(s)
    return json.dumps(check(a["path"], a.get("name", "")), ensure_ascii=False, default=str)


def finalize_json(s):
    a = json.loads(s)
    return json.dumps(finalize(a["path"], a["out"], a.get("opts") or {}, a.get("name", "")), ensure_ascii=False, default=str)


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="Gửi giá: kiểm tra / tạo file gửi CĐT")
    ap.add_argument("file")
    ap.add_argument("--out", help="ghi file gửi (không có: chỉ kiểm tra)")
    ap.add_argument("--keep", nargs="*", default=[], help="giữ lại sheet làm việc này (VD RATE)")
    ap.add_argument("--no-fills", action="store_true")
    ap.add_argument("--del-comments", action="store_true")
    ap.add_argument("--keep-noted-fills", action="store_true", help="giữ màu ô có ghi chú")
    x = ap.parse_args()
    import os
    nm = os.path.basename(x.file)
    if x.out:
        r0 = check(x.file, nm)
        r = finalize(x.file, x.out, {"delete_sheets": [s for s in r0["work_sheets"] if s not in x.keep],
                                     "clean_fills": not x.no_fills, "del_comments_in": x.del_comments,
                                     "keep_noted_fills": x.keep_noted_fills}, nm)
    else:
        r = check(x.file, nm)
    print(json.dumps(r, ensure_ascii=False, indent=1, default=str))
