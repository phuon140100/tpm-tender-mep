# -*- coding: utf-8 -*-
"""ĐIỀN GIÁ NCC – đọc báo giá NCC (Excel) và khớp vào cột SUPP của BOQ đã dựng khung (skill dien-gia-pro Phần A).

Chạy KHÔNG cần AI (không tốn token): add-in và skill dùng chung file này.
  * skill:  python dien_ncc.py "<BOQ khung>.xlsx" "<báo giá>.xlsx" --ncc "Tên NCC" [--date 16.12]   -> in JSON kế hoạch
  * add-in: plan_json({"sheets":[...snapshot BOQ...], "quote": "/work/quote.xlsx", "ncc": "...", "date": "16.12"})

Quy tắc (chốt 16.12.2026, theo skill dien-gia-pro Phần A + promax Phần F, G):
  1. Quét mọi sheet BOQ có nhóm FROM RATE SHEET (bỏ INDEX/RATE/tổng hợp). Chỉ dòng hạng mục (có ĐVT); bỏ dòng "Vật tư phụ" (Phần F).
  2. Khớp hạng mục báo giá <-> dòng BOQ bằng: KÍCH THƯỚC phải trùng (DN, D/Ø, AxB, mm², A, kW…), từ khóa (Việt/Anh) và
     mã vật tư (cột Code1_Sys của khung so với mã autocode gán cho dòng báo giá). Chắc chắn -> ghi; chưa chắc -> "cần xem"
     (người dùng tick mới ghi); quy đổi D<->DN ống nhựa luôn là "cần xem".
  3. Cột đích theo TỪNG NHÓM DÒNG (giữa 2 dòng tiêu đề): SUPP thấp nhất mà mọi dòng hạng mục của nhóm còn trống và ô nhãn
     của nhóm trống; hết cột trống -> báo, không ghi đè.
  4. Giá = SỐ gốc của báo giá (không làm tròn, không nội suy – Phần G). Nhãn "<NCC> (<hãng>) dd.mm" ở dòng tiêu đề nhóm, cột
     đích: Arial 10, xanh dương 0000FF, đậm, căn phải; không ghi đè nhãn cũ. Hãng khác hãng của nhãn -> ghi chú ở ô giá.
  5. Không tìm thấy -> để trống, liệt kê (dòng BOQ chưa khớp không liệt kê hết; liệt kê dòng BÁO GIÁ chưa dùng).
"""
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from chon_gia import SnapshotGrid, detect, norm, col_letter, is_num, VTP, STOP  # noqa: E402

try:                                   # bộ gán mã của skill khung-boq (cùng runtime trong add-in)
    import autocode
    import codelib
    _SYS = {it[1]: it[3] for it in codelib.LIB if it[0] == "C"}
except Exception:                      # skill chạy riêng không có khung-boq: khớp không dùng mã
    autocode, _SYS = None, {}


def is_spec_only(desc):
    """Dòng chỉ ghi quy cách (DN50, 600x300, 0.75mm…) -> ghép với dòng tiêu đề phía trên."""
    if autocode is not None:
        return autocode.is_spec_only(desc)
    t = norm(desc)
    return bool(t) and not re.search(r"[a-z]{3,}", re.sub(r"\b(dn|mm2?|pn|sch|kw|hp)\b", " ", t))

VERSION = "1.0.0"
BLUE = "0000FF"

# ------------------------------------------------------------------ chuẩn hóa chữ
_PHRASE = [  # cụm Việt/Anh -> 1 token chung (sau norm: không dấu, chữ thường)
    (r"\bmot chieu\b|\b1 chieu\b|\bcheck valve\b|\bnon.?return\b", " motchieu "),
    (r"\bcong tac\b|\bswitch(es)?\b", " congtac "), (r"\bo cam\b|\bsocket(s)?\b|\boutlet(s)?\b", " ocam "),
    (r"\bdau phun\b|\bsprinkler(s)?\b", " dauphun "), (r"\bong gio\b|\bduct(work)?s?\b", " onggio "),
    (r"\bmieng gio\b|\bgrille(s)?\b|\bdiffuser(s)?\b", " mienggio "), (r"\bvan gio\b|\bdamper(s)?\b", " vangio "),
    (r"\bbuom\b|\bbutterfly\b", " buom "), (r"\bvan cong\b|\bgate valve\b", " van cong "), (r"\bvan bi\b|\bball valve\b", " van bi "),
    (r"\by loc\b|\bloc y\b|\bstrainer\b|\by.?strainer\b", " yloc "), (r"\bthang cap\b|\bcable ladder\b", " thangcap "),
    (r"\bmang cap\b|\bcable tray\b", " mangcap "), (r"\bmay bom\b|\bpump(s)?\b", " bom "), (r"\bfan(s)?\b", " quat "),
    (r"\bpipe(s)?\b|\btube(s)?\b", " ong "), (r"\bvalve(s)?\b", " van "), (r"\bcable(s)?\b|\bwire(s)?\b", " cap "),
    (r"\blight(s|ing)?\b|\blamp(s)?\b|\bluminaire(s)?\b", " den "), (r"\belbow(s)?\b", " co "), (r"\btee(s)?\b", " te "),
    (r"\breducer(s)?\b", " con "), (r"\bconduit(s)?\b", " ongluon "), (r"\bong luon\b", " ongluon "),
    (r"\bthep\b|\bsteel\b", " thep "), (r"\bgang\b|\bcast iron\b|\bductile\b", " gang "), (r"\binox\b|\bstainless\b", " inox "),
    (r"\bupvc\b|\bu-pvc\b", " upvc "), (r"\bma kem\b|\bgalvani[sz]ed\b|\bgi\b", " makem "),
    (r"\bcung cap\b|\blap dat\b|\bsupply\b|\binstall(ation)?\b", " "),
]
_STOPW = set("va cac cho loai bao gom gom theo kem the and with of for type including include included "
             "thi tai tren duoi trong ngoai bang mot nhung hoac or to in on by as per at is be this that hang muc "
             "vat tu thiet bi he thong cai bo chiec m md m2 kg lo set pcs no item ea nos unit dvt hieu nhan "
             "mm mm2 cm kw kva hp va bar kpa pa ls lps m3 h hz x".split())
# Ống nhựa: đường kính ngoài D (mm) <-> DN (quy đổi chỉ cho phép ở mức "cần xem")
_D2DN = {16: 10, 20: 15, 25: 20, 32: 25, 40: 32, 50: 40, 63: 50, 75: 65, 90: 80, 110: 100, 125: 110, 140: 125, 160: 150,
         200: 200, 225: 200, 250: 250, 315: 300}


def _num(s):
    s = s.replace(",", ".")
    try:
        f = float(s)
    except ValueError:
        return s
    return str(int(f)) if f == int(f) else str(f)


def sizes(text):
    """Kích thước theo loại: {'dn': {'50'}, 'd': {'63'}, 'dim': {'600x300'}, 'mm2': {'25'}, 'rate': {'16a'}, 'th': {'0.75'}}."""
    t = norm(text).replace("ø", " d").replace("phi", " d ").replace("×", "x").replace("*", "x")
    out = {}

    def add(k, v):
        out.setdefault(k, set()).add(v)
    for m in re.finditer(r"\bdn\s*(\d{1,4})\b", t):
        add("dn", m.group(1))
    for m in re.finditer(r"(?<![a-z0-9])d\s*(\d{2,4}(?:[.,]\d+)?)(?![\d.,]*\s*(?:mm2|mm²))", t):
        add("d", _num(m.group(1)))
    for m in re.finditer(r"(\d+(?:[.,]\d+)?)\s*(?:c\s*)?x\s*(\d+(?:[.,]\d+)?)(?:\s*x\s*(\d+(?:[.,]\d+)?))?", t):
        a, b = _num(m.group(1)), _num(m.group(2))
        add("dim", "x".join([a, b] + ([_num(m.group(3))] if m.group(3) else [])))
    for m in re.finditer(r"(\d+(?:[.,]\d+)?)\s*(?:mm2|mm²|sqmm)", t):
        add("mm2", _num(m.group(1)))
    for m in re.finditer(r"(\d+(?:[.,]\d+)?)\s*(kw|kva|hp|a|w|l/s|m3/h|lps)\b", t):
        add("rate", _num(m.group(1)) + m.group(2))
    for m in re.finditer(r"(\d+[.,]\d+)\s*mm\b", t):
        add("th", _num(m.group(1)))
    return out


def _dims_same(a, b):
    sa, sb = a.split("x"), b.split("x")
    return sa == sb or (len(sa) == len(sb) == 2 and sa == sb[::-1])


def size_check(sb, sq):
    """'ok' (kích thước trùng / không ai ghi), 'one' (chỉ 1 bên ghi), 'conv' (trùng nhờ quy đổi D<->DN), 'no' (khác)."""
    if not sb and not sq:
        return "ok"
    if not sb or not sq:
        return "one"
    shared = set(sb) & set(sq)
    for k in shared:
        if k == "dim":
            if not any(_dims_same(x, y) for x in sb[k] for y in sq[k]):
                return "no"
        elif not (sb[k] & sq[k]):
            return "no"
    if shared:
        return "ok"
    dn_b = sb.get("dn", set()) | {str(_D2DN.get(int(float(x)), "")) for x in sb.get("d", set())}
    dn_q = sq.get("dn", set()) | {str(_D2DN.get(int(float(x)), "")) for x in sq.get("d", set())}
    if (dn_b & dn_q) - {""}:
        return "conv"
    return "no"


def words(text):
    t = " " + norm(text) + " "
    for pat, rep in _PHRASE:
        t = re.sub(pat, rep, t)
    toks = re.findall(r"[a-z0-9]+", t)
    # giữ chữ cái đơn (LOẠI A / LOẠI C), trừ x, d, m (kích thước / đơn vị)
    return {w for w in toks if (len(w) > 1 or w not in "xdm") and w not in _STOPW and not re.search(r"\d", w)}


def numbers(text):
    """Mọi con số trong mô tả (16 cổng, Q=40 l/s, PN10, 2 hạt…) – số ở dòng báo giá phải có ở dòng BOQ."""
    return {_num(m) for m in re.findall(r"\d+(?:[.,]\d+)?", norm(text))}


_SIZE_CHUNK = re.compile(r"^(dn|d|ø)?\d+([.,]\d+)?(mm2?|mm²|a|kw|w|kva|hp|m|l/s|m3/h)?$|^\d+(c)?x\d")


def tags(text):
    """Mã hiệu có chữ lẫn số ở DÒNG ĐẦU (AHU-2F-01, MCCP-SP.1-BF, FCU-03…) – phải trùng nhau."""
    first = norm(str(text).split("\n")[0])
    out = set()
    for ch in re.split(r"[\s,;:()\[\]/]+", first):
        ch = ch.strip(".-")
        if len(ch) >= 3 and re.search(r"\d", ch) and re.search(r"[a-z]", ch) and not _SIZE_CHUNK.match(ch):
            out.add(ch)
    return out


# ------------------------------------------------------------------ đọc báo giá
_K_DESC = ("mo ta", "dien giai", "ten hang", "ten vat tu", "ten san pham", "description", "hang muc", "noi dung", "product",
           "ten thiet bi", "item description", "danh muc")
_K_PRICE = ("don gia", "unit price", "unit rate", "gia ban", "gia chao", "price", "rate", "gia")
_K_NOT_PRICE = ("thanh tien", "amount", "total", "tong")
_K_UNIT = ("dvt", "don vi", "unit", "d.v.t")
_K_BRAND = ("hang sx", "hang san xuat", "nhan hieu", "thuong hieu", "brand", "hang", "manufacturer", "make")
_K_SPEC = ("quy cach", "model", "ma hieu", "ma hang", "specification", "spec", "thong so", "kich thuoc", "size")


def _find_header(ws_rows):
    """ws_rows: list các hàng (list giá trị). Trả (chỉ số hàng tiêu đề, {desc, price, unit, brand, spec})."""
    for i, row in enumerate(ws_rows[:40]):
        cells = [norm(v) for v in row]
        desc = next((j for j, v in enumerate(cells) if v and any(k in v for k in _K_DESC)), None)
        prices = [j for j, v in enumerate(cells) if v and any(k in v for k in _K_PRICE) and not any(k in v for k in _K_NOT_PRICE)]
        if desc is None or not prices:
            continue
        cols = {"desc": desc, "price": prices[0]}
        # Đơn giá tách Vật tư / Nhân công ở hàng dưới: lấy cột VẬT TƯ
        below = [norm(v) for v in ws_rows[i + 1]] if i + 1 < len(ws_rows) else []
        mat = [j for j, v in enumerate(below) if v and any(k in v for k in ("vat tu", "material", "mat"))]
        mat = [j for j in mat if j >= prices[0]]
        if mat:
            cols["price"] = mat[0]
        for key, kws in (("unit", _K_UNIT), ("brand", _K_BRAND), ("spec", _K_SPEC)):
            j = next((j for j, v in enumerate(cells) if v and j not in (cols["desc"], cols["price"]) and
                      any(v.startswith(k) or v == k for k in kws) and "price" not in v and "gia" not in v), None)
            if j is not None:
                cols[key] = j
        return i, cols
    return None, None


def read_quote(path):
    """Đọc mọi sheet của file báo giá -> danh sách hạng mục {desc, text, price, unit, brand, ref}."""
    import openpyxl
    wb =openpyxl.load_workbook(path, data_only=True, read_only=True)
    items, info = [], []
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        h, cols = _find_header(rows)
        if h is None:
            info.append(f"Sheet '{ws.title}': không thấy hàng tiêu đề (Mô tả + Đơn giá) – bỏ qua")
            continue
        head = ""
        for i in range(h + 1, len(rows)):
            row = rows[i]
            g = lambda k: row[cols[k]] if k in cols and cols[k] < len(row) else None   # noqa: E731
            d, p = g("desc"), g("price")
            ds = str(d).strip() if d is not None else ""
            if not ds:
                continue
            if not (is_num(p) and p > 0):
                if not re.fullmatch(r"[\[(]?\d+[\])]?", ds):
                    head = ds                      # dòng tiêu đề/nhóm của báo giá (VD "Van cổng" rồi các dòng DN50, DN65…)
                continue
            text = ds
            if is_spec_only(ds) and head:
                text = head + " " + ds
            spec = g("spec")
            if spec:
                text += " " + str(spec)
            items.append({"desc": ds, "text": text, "price": p, "unit": str(g("unit") or ""),
                          "brand": str(g("brand") or "").strip(), "ref": f"{ws.title}!{i + 1}"})
        info.append(f"Sheet '{ws.title}': {sum(1 for x in items if x['ref'].startswith(ws.title + '!'))} hạng mục có giá "
                    f"(cột mô tả {col_letter(cols['desc'] + 1)}, đơn giá {col_letter(cols['price'] + 1)})")
    return items, info


# ------------------------------------------------------------------ khớp
def _qcode(item, system):
    if not autocode or not system:
        return None
    key = "_code_" + system
    if key not in item:
        try:
            item[key] = autocode.suggest(system, item["text"])
        except Exception:
            item[key] = None
    return item[key]


def line_cover(boq_lines, wq):
    """Tỉ lệ từ của MỘT dòng mô tả BOQ (dòng khớp nhất: Việt hoặc Anh) có trong báo giá – BOQ ghi rõ hơn
    (Cu/XLPE/PVC so với Cu/PVC, 'Loại C' so với 'Loại A') thì không được 'chắc chắn'."""
    best = 0.0
    for ln in boq_lines:
        w = words(ln)
        if w:
            best = max(best, len(w & wq) / len(w))
    return best


def score(boq_text, code, item, boq_lines=None):
    """Điểm khớp 0..1 + mức: 'sure' / 'review' / None."""
    sb, sq = sizes(boq_text), item.setdefault("_s", sizes(item["text"]))
    sc = size_check(sb, sq)
    if sc == "no":
        return 0.0, None, "khác kích thước"
    wb, wq = words(boq_text), item.setdefault("_w", words(item["text"]))
    if not wq:
        return 0.0, None, ""
    inter = wb & wq
    cq = len(inter) / len(wq)
    s = 0.7 * cq + 0.3 * len(inter) / max(1, len(wb))
    why = []
    exact = True                                   # đủ điều kiện "chắc chắn" về số + mã hiệu
    if sc != "conv":
        nq, nb = item.setdefault("_n", numbers(item["text"])), numbers(boq_text)
        if nq - nb:
            if nq and nb and not (nq & nb):
                return 0.0, None, "khác số"
            exact = False
            why.append("số khác: " + ",".join(sorted(nq - nb))[:30])
    tb, tq = tags(boq_text), item.setdefault("_t", tags(item["text"]))
    if tb or tq:
        if tb and tq and not (tb & tq):
            return 0.0, None, "khác mã hiệu"
        if tb != tq:
            exact = False
            why.append("mã hiệu khác")
    qc = _qcode(item, _SYS.get(code)) if code else None
    if code and qc:
        if qc == code:
            s += 0.25
            why.append("cùng mã " + code)
        else:
            s -= 0.3
            why.append(f"mã báo giá {qc} ≠ {code}")
    s = max(0.0, min(1.0, s))
    if sc == "conv":
        why.append("quy đổi D↔DN")
    if sc == "one":
        why.append("chỉ một bên ghi kích thước")
    lvl = None
    if s >= (0.6 if sc == "one" else 0.5):
        lvl = "review"
    cb1 = line_cover(boq_lines or [boq_text], wq)
    if sc == "ok" and exact and cq >= 0.85 and cb1 >= 0.75 and s >= (0.6 if (sb or sq) else 0.75) and not (code and qc and qc != code):
        lvl = "sure"
    elif lvl and cq < 0.85:
        why.append("báo giá có từ không có ở BOQ")
    elif lvl and cb1 < 0.75:
        why.append("BOQ ghi chi tiết hơn báo giá")
    return s, lvl, ", ".join(why)


def best_match(boq_text, code, items, boq_lines=None):
    cand = []
    for i, it in enumerate(items):
        s, lvl, why = score(boq_text, code, it, boq_lines)
        if lvl:
            cand.append((s, lvl, why, i))
    if not cand:
        return None
    cand.sort(key=lambda x: -x[0])
    s, lvl, why, i = cand[0]
    if lvl == "sure" and any(c[1] == "sure" and c[0] > s - 0.1 and items[c[3]]["price"] != items[i]["price"] for c in cand[1:]):
        lvl, why = "review", (why + ", " if why else "") + "có hạng mục báo giá khác gần giống"
    return {"i": i, "score": round(s, 2), "level": lvl, "why": why}


# ------------------------------------------------------------------ kế hoạch theo sheet BOQ
def _code_col(g, hdr):
    for c in range(1, g.max_col + 1):
        if norm(g.value(hdr, c)) == "code1_sys":
            return c
    return None


def plan_sheet(g, items, ncc, date):
    cols = detect(g)
    out = {"sheet": g.name, "ok": False, "writes": [], "labels": [], "info": [], "unmatched": []}
    if not cols or not cols.get("unit") or not cols.get("desc") or not cols["SUPP"]:
        return out
    out["ok"] = True
    U, D, first, supp = cols["unit"], cols["desc"], cols["first"], cols["SUPP"]
    cc = _code_col(g, cols["hdr"])
    # thân bill: tới trước CHI PHÍ KHÁC / TỔNG CỘNG cuối
    end, total = g.max_row, None
    for r in range(first, g.max_row + 1):
        if g.value(r, U) is None:
            d = norm(g.value(r, D))
            dd = re.sub(r"^([a-z]{1,3}|\d{1,2}|[ivx]{1,4})[.)/-]\s*", "", d)
            if d and STOP.match(dd) and end == g.max_row:
                end = r - 1
            if "tong cong" in d:
                total = r
    if total:
        end = min(end, total - 1)
    # nhóm dòng: tách tại dòng tiêu đề (không ĐVT, có mô tả)
    groups, cur, head_txt = [], {"head": None, "rows": []}, ""
    for r in range(first, end + 1):
        unit, desc = g.value(r, U), g.value(r, D)
        if unit is None or str(unit).strip() in ("", "…", "..."):
            if desc is not None and str(desc).strip():
                if cur["rows"] or cur["head"]:
                    groups.append(cur)
                cur = {"head": r, "rows": []}
                head_txt = str(desc)
            continue
        cur["rows"].append((r, str(desc or ""), head_txt))
    groups.append(cur)

    for gr in groups:
        hits = []
        for r, desc, head in gr["rows"]:
            if VTP.search(norm(desc)):
                continue                                   # Phần F: không điền giá NCC vào dòng vật tư phụ
            text = (head + " " + desc) if (is_spec_only(desc) or len(words(desc)) <= 1) else desc
            code = str(g.value(r, cc) or "").strip() if cc else ""
            lines = [ln for ln in str(desc).split("\n") if ln.strip()]
            if text != desc:
                lines = [head.split("\n")[0] + " " + str(desc)]
            m = best_match(text, code or None, items, lines)
            if m:
                hits.append((r, desc, m))
        if not hits:
            continue
        # cột đích: SUPP thấp nhất trống ở MỌI dòng hạng mục của nhóm + ô nhãn trống
        col = None
        for c in supp:
            if all(g.value(r, c) is None and g.formula(r, c) is None for r, _, _ in gr["rows"]) and \
                    (gr["head"] is None or g.value(gr["head"], c) is None):
                col = c
                break
        if col is None:
            out["info"].append(f"Nhóm dòng {gr['rows'][0][0]}–{gr['rows'][-1][0]}: hết cột SUPP trống – không ghi "
                               f"({len(hits)} dòng khớp)")
            continue
        brands = {}
        for _, _, m in hits:
            b = items[m["i"]]["brand"]
            if b:
                brands[b] = brands.get(b, 0) + 1
        main_b = max(brands, key=brands.get) if brands else ""
        gid = f"{g.name}|{gr['head'] or gr['rows'][0][0]}"
        L = col_letter(col)
        for r, desc, m in hits:
            it = items[m["i"]]
            note = f"Hãng: {it['brand']}" if it["brand"] and it["brand"] != main_b else ""
            out["writes"].append({"addr": f"{L}{r}", "row": r, "value": it["price"], "group": gid, "sure": m["level"] == "sure",
                                  "score": m["score"], "why": m["why"], "boq": desc[:90], "quote": it["desc"][:90],
                                  "qref": it["ref"], "brand": it["brand"], "note": note})
            it["_used"] = True
        hit_rows = {r for r, _, _ in hits}
        for r, desc, _ in gr["rows"]:              # cùng nhóm với giá NCC này mà chưa khớp -> việc cho Claude
            if r not in hit_rows and not VTP.search(norm(desc)):
                out["unmatched"].append({"addr": f"{L}{r}", "row": r, "boq": str(desc)[:200], "group": gid})
        if gr["head"] is not None:
            txt = f"{ncc} ({main_b}) {date}" if main_b else f"{ncc} {date}"
            out["labels"].append({"addr": f"{L}{gr['head']}", "text": txt.strip(), "group": gid})
        else:
            out["info"].append(f"Dòng {gr['rows'][0][0]}–{gr['rows'][-1][0]}: không có dòng tiêu đề nhóm để ghi nhãn NCC")
    return out


def plan(sheets, quote_path, ncc, date):
    items, qinfo = read_quote(quote_path)
    res = [plan_sheet(SnapshotGrid(s["name"], s["values"], s["formulas"]), items, ncc, date) for s in sheets]
    unused = [{"ref": it["ref"], "desc": it["desc"][:90], "price": it["price"]} for it in items if not it.get("_used")]
    return {"version": VERSION, "items": len(items), "quote_info": qinfo, "unused": unused,
            "sheets": [p for p in res if p["ok"]]}


# ------------------------------------------------------------------ chuyển phần còn lại cho Claude for Excel
HANDOFF_SHEET = "TPM_CHO_CLAUDE"
HANDOFF_HEAD = ["STT", "Sheet", "Ô đích", "Việc cần làm", "Mô tả BOQ", "Gợi ý từ báo giá", "Giá gợi ý", "Lý do / ghi chú", "Kết quả (Claude ghi)"]


def handoff(plan_res, skipped=(), ncc="", date="", quote_name=""):
    """Phần add-in KHÔNG tự làm -> bảng cho Claude for Excel + câu lệnh dán sẵn (chốt 16.12.2026).
    skipped = địa chỉ 'Sheet!Ô' của các ô người dùng KHÔNG tick (cần xem / bỏ chọn).
    Chỉ đưa: ô cần xem chưa tick, dòng cùng nhóm với giá NCC này mà chưa khớp, hạng mục báo giá chưa dùng
    -> Claude chỉ đọc phần này (ít token), không đọc lại cả file."""
    skipped = set(skipped)
    rows = []
    for p in plan_res.get("sheets", []):
        for w in p.get("writes", []):
            if f"{p['sheet']}!{w['addr']}" in skipped:
                rows.append([p["sheet"], w["addr"], "Xác nhận hoặc tìm giá đúng", w["boq"],
                             f"{w['quote']} ({w['qref']})" + (f" – {w['brand']}" if w.get("brand") else ""),
                             w["value"], w.get("why") or "chưa chắc"])
        for u in p.get("unmatched", []):
            rows.append([p["sheet"], u["addr"], "Tìm giá trong báo giá", u["boq"], "", None,
                         "cùng nhóm với các dòng đã có giá NCC này"])
    for u in plan_res.get("unused", []):
        rows.append(["", "", "Tìm dòng BOQ cho hạng mục báo giá", "", f"{u['desc']} ({u['ref']})", u["price"],
                     "hạng mục báo giá chưa khớp dòng BOQ nào"])
    table = [[i + 1] + r + [""] for i, r in enumerate(rows)]
    src = f"báo giá {ncc}" + (f" ngày {date}" if date else "") + (f" (file {quote_name} – đính kèm)" if quote_name else "")
    prompt = (f"/dien-gia-pro Điền giá NCC (Phần A) cho các dòng trong sheet {HANDOFF_SHEET} theo {src}. "
              f"Mỗi dòng: làm theo cột 'Việc cần làm'; ghi giá vào đúng 'Ô đích' của sheet BOQ ở cột 'Sheet' "
              f"(ô cùng cột SUPP với nhóm, nhãn \"{ncc} dd.mm\" theo quy tắc skill); dòng 'Tìm dòng BOQ…' thì tìm dòng BOQ "
              f"tương ứng trong các sheet có khung. Không sửa ô nào khác, không làm tròn, không nội suy (Phần G). "
              f"Ghi kết quả từng dòng vào cột 'Kết quả (Claude ghi)'.")
    return {"sheet": HANDOFF_SHEET, "head": HANDOFF_HEAD, "rows": table, "prompt": prompt, "count": len(table)}


def handoff_json(payload):
    d = json.loads(payload) if isinstance(payload, str) else payload
    return json.dumps(handoff(d["plan"], d.get("skipped") or [], d.get("ncc") or "", d.get("date") or "",
                              d.get("quote_name") or ""), ensure_ascii=False, default=str)


def plan_json(payload):
    d = json.loads(payload) if isinstance(payload, str) else payload
    return json.dumps(plan(d["sheets"], d["quote"], d.get("ncc") or "NCC", d.get("date") or ""), ensure_ascii=False, default=str)


# ------------------------------------------------------------------ CLI cho skill
def _cli(argv):
    import argparse
    import datetime
    import openpyxl
    from chon_gia import OpenpyxlGrid
    ap = argparse.ArgumentParser()
    ap.add_argument("boq")
    ap.add_argument("quote")
    ap.add_argument("--ncc", default="NCC")
    ap.add_argument("--date", default=datetime.date.today().strftime("%d.%m"))
    a = ap.parse_args(argv)
    wf, wv = openpyxl.load_workbook(a.boq), openpyxl.load_workbook(a.boq, data_only=True)
    items, qinfo = read_quote(a.quote)
    res = [plan_sheet(OpenpyxlGrid(wf[n], wv[n]), items, a.ncc, a.date) for n in wf.sheetnames]
    print(json.dumps({"quote_info": qinfo, "sheets": [p for p in res if p["ok"]],
                      "unused": [it["ref"] + " " + it["desc"] for it in items if not it.get("_used")]},
                     ensure_ascii=False, indent=1, default=str))


if __name__ == "__main__":
    _cli(sys.argv[1:])
