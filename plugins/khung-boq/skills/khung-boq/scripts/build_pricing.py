# -*- coding: utf-8 -*-
"""Dựng khung LÀM GIÁ MEP (chuẩn WEC – mẫu MIS) lên file BOQ form Chủ đầu tư.
    python build_pricing.py config.json
Không xóa sheet nào ngoài danh sách "delete_sheets" (đã được người dùng xác nhận).
"""
import json
import os
import re
import sys
import copy
import unicodedata
from collections import Counter, defaultdict

import openpyxl
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.formatting.rule import FormulaRule
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.worksheet.properties import PageSetupProperties

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from autocode import suggest, is_spec_only, item_system, parent_rule, fallback_code  # noqa: E402
from codelib import LIB       # noqa: E402
from inventory import SYS_KW, sys_of, norm as norm_txt   # noqa: E402  (nhận hệ theo mục cho sheet gộp nhiều hệ)

# hệ của từng mã theo thư viện INDEX – dùng khi dòng quy cách con lấy mã dòng cha (chỉ nhận mã đúng hệ)
CODE_SYS = {x[1]: x[3] for x in LIB if x[0] == "C"}
CODE_SYS_OK = {"E", "ELV", "P", "MVAC", "F"}


def code_fits(code, system):
    cs = CODE_SYS.get(code)
    if not cs or system not in CODE_SYS_OK:
        return True                                   # không rõ hệ -> không chặn
    return cs == system or (system == "E" and cs == "MV")

def set_freeze(ws, cell):
    """Đặt freeze panes AN TOÀN cho Excel (chốt 14.12.2026).
    openpyxl giữ lại các <selection> cũ của form CĐT (vd form khóa cả cột lẫn dòng) rồi thêm selection mới
    -> selection trùng / trỏ tới pane không tồn tại -> Excel báo "found a problem… Repaired Records: View"
    và Office.js createWorkbook từ chối mở. Xóa pane + selection cũ trước khi đặt lại."""
    from openpyxl.worksheet.views import Selection
    v = ws.sheet_view
    v.pane = None
    v.selection = [Selection(activeCell="A1", sqref="A1")]
    if cell and cell != "A1":
        ws.freeze_panes = cell
        seen, keep = set(), []
        for s in v.selection:                     # mỗi pane chỉ một selection
            if s.pane not in seen:
                seen.add(s.pane)
                keep.append(s)
        v.selection = keep


def header_bottom(ws, hdr):
    """Hàng CUỐI của khối tiêu đề: form CĐT hay gộp ô tiêu đề nhiều hàng (alias TLDA 15.12.2026: 'STT' gộp A3:A5,
    tiêu đề cột con ở hàng 4 gộp tới hàng 5) -> freeze / gộp ô cột WEC phải tính tới hàng cuối này, không cắt đôi tiêu đề."""
    hb = hdr
    for mr in ws.merged_cells.ranges:
        if hdr <= mr.min_row <= hdr + 1 and mr.max_row <= hdr + 4:
            hb = max(hb, mr.max_row)
    return hb


FILL_HDR = PatternFill("solid", fgColor="FFDDEBF7")
FILL_WORK = PatternFill("solid", fgColor="FFFFF2CC")
FILL_NOCODE = PatternFill("solid", fgColor="FFFFC7CE")
FILL_NEW = PatternFill("solid", fgColor="FFE2EFDA")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFFFF")
FILL_L1 = PatternFill("solid", fgColor="FFA9D08E")    # nhóm cấp 1: HỆ THỐNG ĐIỆN, ĐIỆN NHẸ… (xanh lá)
FILL_L2 = PatternFill("solid", fgColor="FFD9D9D9")    # nhóm cấp 2: TRUNG THẾ, HẠ THẾ… (xám)
FILL_TOT = PatternFill("solid", fgColor="FFFFE699")   # dòng tổng cộng (vàng)
FONT_B = Font(name="Arial", size=10, bold=True)
FONT_N = Font(name="Arial", size=10)
FONT_IN = Font(name="Arial", size=10, color="FF0000FF")      # ô nhập tay = chữ xanh
# QUY CÁCH ĐIỀN GIÁ THỐNG NHẤT (mep-tender-pricing · boq-price-match-fill · mep-price-library)
FONT_PRICE = Font(name="Arial", size=10, bold=False, color="FF000000")   # GIÁ: đen, không đậm
FONT_LABEL = Font(name="Arial", size=10, bold=True, color="FF0000FF")   # NHÃN HÃNG: xanh dương, đậm
ALIGN_R = Alignment(horizontal="right", vertical="center")              # giá & nhãn hãng: căn phải
FONT_RED = Font(name="Arial", size=10, bold=True, color="FFC00000")
FONT_RED_B = Font(name="Arial", size=10, bold=True, color="FFFF0000")   # giá trị hệ số hàng 2
FONT_BLUE_B = Font(name="Arial", size=10, bold=True, color="FF0000FF")  # tiêu đề FROM RATE SHEET
THIN = Side(style="thin", color="FF999999")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BLK = Side(style="thin", color="FF000000")
BOX_BLACK = Border(left=BLK, right=BLK, top=BLK, bottom=BLK)   # kẻ ô đen cho vùng làm việc
NUM = "#,##0"
NUM_DASH = '#,##0;(#,##0);"-"'      # số 0 hiển thị "-" cho gọn
LOG = defaultdict(list)
RATE_REG = {"rows": [], "idx": {}, "name": "RATE"}   # bảng RATE: mô tả duy nhất -> dòng


def xl_trim(s):
    """Giống TRIM của Excel: bỏ khoảng trắng đầu/cuối và gộp nhiều dấu cách (KHÔNG đụng xuống dòng)."""
    return re.sub(" +", " ", str(s).strip(" "))


# Mô tả CHỈ là kích thước ("DN80", "Ø 6.4", "D110", "300x300") – nằm dưới nhiều nhóm khác nhau (ống HDPE, ống uPVC, van…):
# khóa RATE ghép thêm TÊN NHÓM phía trên, tránh gộp ống & van cùng cỡ thành 1 giá (lỗi BOQ GO! Pleiku – chốt 15.12.2026)
GENERIC_DESC = re.compile(r"^\s*(dn|d|ø|φ|phi|od|size|cỡ|co)?\s*[=:]?\s*\d[\d.,x×*/ \-]*\s*(mm2|mm|cm|m|a|kw|kva|inch|\")?\s*$", re.I)


def rate_register(sheet, row, desc, unit, code, system):
    key = (xl_trim(desc).lower()[:200], system)
    reg = RATE_REG
    if key not in reg["idx"]:
        reg["idx"][key] = len(reg["rows"])
        reg["rows"].append({"desc": xl_trim(desc), "sys": system, "unit": unit, "code": code, "n": 1, "units": {str(unit)}, "codes": {code}})
    else:
        e = reg["rows"][reg["idx"][key]]
        e["n"] += 1
        e["units"].add(str(unit))
        e["codes"].add(code)
        if code and not e["code"]:
            e["code"] = code
    # (ký tự * ? ~ trong mô tả đã được thoát bằng SUBSTITUTE trong công thức MATCH nên không cần cảnh báo)
DEFAULT_COLS = {"stt": "B", "desc": "C", "unit": "D", "qty": "E", "mat": "F",
                "lab": "G", "tot": "H", "amt": "I", "note": "J"}


# ============================================================ tham chiếu công thức
CELLREF = re.compile(r"\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+")
REF_RE = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)|(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})(?![\d(])")


def col_map_factory(ins_points):
    pts = sorted(ins_points)
    return lambda c: c + sum(1 for p in pts if c >= p)


def remap_ref(ref, m):
    if re.fullmatch(r"\$?\d+:\$?\d+", ref):
        return ref

    def sub(mo):
        if mo.group(2):
            return f"{mo.group(1)}{L(m(CI(mo.group(2))))}{mo.group(3)}{mo.group(4)}"
        return f"{mo.group(5)}{L(m(CI(mo.group(6))))}:{mo.group(7)}{L(m(CI(mo.group(8))))}"
    return REF_RE.sub(sub, ref)


def split_sheet(tok):
    if "!" in tok:
        sh, ref = tok.rsplit("!", 1)
        name = sh[1:-1].replace("''", "'") if sh.startswith("'") else sh
        return sh, name, ref
    return None, None, tok


def remap_formula(f, cur_sheet, maps, deleted):
    if not isinstance(f, str) or not f.startswith("="):
        return f, False
    try:
        tok = Tokenizer(f)
    except Exception:
        return f, False
    hit, out = False, []
    for t in tok.items:
        v = t.value
        if t.type == "OPERAND" and t.subtype == "RANGE":
            sh, name, ref = split_sheet(v)
            target = name if sh else cur_sheet
            if name and name in deleted:
                hit = True
            if target in maps and CELLREF.fullmatch(ref):
                ref = remap_ref(ref, maps[target])
                v = f"{sh}!{ref}" if sh else ref
        out.append(v)
    return "=" + "".join(out), hit


def remap_range_str(rng, m):
    try:
        cr = CellRange(rng)
    except Exception:
        return rng
    return f"{L(m(cr.min_col))}{cr.min_row}:{L(m(cr.max_col))}{cr.max_row}"


# ============================================================ defined names
def clean_names(wb, mode):
    if mode == "none":
        return
    sheets = {ws.title for ws in wb.worksheets}

    def junk(txt):
        t = str(txt)
        if "#REF" in t or re.search(r"\[\d+\]", t):
            return True
        mo = re.match(r"^'?(.+?)'?!", t)
        if mo and mo.group(1) not in sheets:
            return True
        return mode == "all_junk" and not mo
    cnt = 0
    for k in [k for k, d in wb.defined_names.items() if junk(d.attr_text)]:
        del wb.defined_names[k]
        cnt += 1
    for ws in wb.worksheets:
        for k in [k for k, d in ws.defined_names.items() if junk(d.attr_text)]:
            del ws.defined_names[k]
            cnt += 1
    LOG["info"].append(f"Đã xóa {cnt} defined name hỏng/rác (mode={mode})")


# ============================================================ chèn cột vật lý
def widths_of(ws, upto=80):
    w = {}
    for k, d in ws.column_dimensions.items():
        lo, hi = (d.min or CI(k)), (d.max or CI(k))
        for c in range(lo, min(hi, upto) + 1):
            w[c] = (d.width, d.hidden)
    return w


def insert_columns(ws, m, new_cols):
    newcells = {}
    for (r, c), cell in list(ws._cells.items()):
        cell.column = m(c)
        newcells[(r, cell.column)] = cell
    ws._cells = newcells
    rngs = [str(x) for x in ws.merged_cells.ranges]
    for x in list(ws.merged_cells.ranges):
        ws.merged_cells.remove(x)
    for x in rngs:
        ws.merged_cells.add(remap_range_str(x, m))
    old = widths_of(ws)
    ws.column_dimensions.clear()
    for c, (wd, hd) in old.items():
        d = ws.column_dimensions[L(m(c))]
        d.width, d.hidden = wd, hd
    for nc, src in new_cols.items():
        ws.column_dimensions[L(nc)].width = old.get(src, (12, False))[0] or 12
    if ws.print_area:
        pa = ws.print_area if isinstance(ws.print_area, str) else ws.print_area[0]
        ws.print_area = remap_range_str(pa.split("!")[-1].replace("$", ""), m)
    if ws.auto_filter.ref:
        ws.auto_filter.ref = remap_range_str(ws.auto_filter.ref, m)
    if ws.freeze_panes:
        mo = re.match(r"([A-Z]+)(\d+)", ws.freeze_panes)
        set_freeze(ws, f"{L(m(CI(mo.group(1))))}{mo.group(2)}")
    cf_old = ws.conditional_formatting
    ws.conditional_formatting = ConditionalFormattingList()
    for cf in cf_old:
        sq = " ".join(remap_range_str(str(r), m) for r in cf.sqref.ranges)
        for rule in cf.rules:
            ws.conditional_formatting.add(sq, rule)
    for dv in ws.data_validations.dataValidation:
        dv.sqref = MultiCellRange(" ".join(remap_range_str(str(r), m) for r in dv.sqref.ranges))
    # Hình ảnh / biểu đồ (VD logo CĐT, đơn vị QS): dời theo cột chèn để giữ đúng vị trí (chốt 15.12.2026).
    # openpyxl chỉ đọc được hình khi có Pillow – add-in nạp Pillow (pyrt.mjs).
    for obj in list(getattr(ws, "_images", [])) + list(getattr(ws, "_charts", [])):
        anc = getattr(obj, "anchor", None)
        for mk in (getattr(anc, "_from", None), getattr(anc, "to", None)):
            if mk is not None and hasattr(mk, "col"):
                mk.col = m(mk.col + 1) - 1          # marker 0-based


def to_blue(f):
    """Giữ nguyên font, chỉ đổi màu chữ sang xanh dương."""
    nf = copy.copy(f)
    nf.color = "FF0000FF"
    return nf


def style_like(dst, src, font=None, fill=None, fmt=None):
    if src is not None and getattr(src, "has_style", False):
        dst._style = copy.copy(src._style)
    if font:
        dst.font = font
    if fill:
        dst.fill = fill
    if fmt:
        dst.number_format = fmt


# ============================================================ sheet chi tiết
class Lay:
    """Vị trí cột SAU khi chèn + vùng làm việc."""

    def __init__(self, cols, m, last_used, start=None, rate=True):
        g = {k: CI(v) for k, v in cols.items()}
        self.stt, self.desc, self.unit = L(m(g["stt"])), L(m(g["desc"])), L(m(g["unit"]))
        self.qty = L(m(g["qty"]))
        # Form CÓ SẴN cột KL nhà thầu (Contractor's Quantity): dùng luôn cột đó làm KL WEC, KHÔNG chèn cột mới;
        # Thành tiền của form đã tính theo KL nhà thầu -> Thành tiền WEC = chính cột Thành tiền (chốt 15.12.2026)
        self.own_qw = "qtyw" in g
        self.qtyw = L(m(g["qtyw"])) if self.own_qw else L(m(g["qty"]) + 1)
        self.mat, self.lab, self.tot = L(m(g["mat"])), L(m(g["lab"])), L(m(g["tot"]))
        self.amt = L(m(g["amt"]))
        self.amtw = self.amt if self.own_qw else L(m(g["amt"]) + 1)
        self.trans = L(m(g["trans"])) if "trans" in g else None      # đơn giá Vận chuyển (người làm giá tự nhập)
        self.desc2 = L(m(g["desc2"])) if "desc2" in g else None      # mô tả tiếng Việt (form song ngữ)
        self.note = L(m(g["note"]))
        s = start or (m(g["note"]) + 2)        # vùng làm việc bắt đầu SAU CỘT ĐỆM 1 cột (form A:L -> đệm M -> vùng làm việc từ N); mọi sheet MEP cùng 1 vị trí
        names = ["MAT_SEL", "LAB_SEL", "MAT_SRC", "LAB_SRC", "S1", "S2", "S3", "S4", "S5", "S6", "S7",
                 "SUBC1_MAT", "SUBC1_LAB", "SUBC2_MAT", "SUBC2_LAB", "SUBC3_MAT", "SUBC3_LAB",
                 "RATE_ROW", "CODE", "CODE2", "FACTOR", "SUM_MAT", "SUM_LAB"]
        if not rate:                           # không có sheet RATE: bỏ RATE ROW + Code2_Mat (chỉ dùng để tra RATE), chốt 15.12.2026
            names.remove("RATE_ROW")
            names.remove("CODE2")
        self.w = {n: L(s + i) for i, n in enumerate(names)}
        self.supp = [self.w[f"S{i}"] for i in range(1, 8)]
        self.param = {"W": self.w["MAT_SEL"], "NTP": self.w["LAB_SEL"], "WEC": self.w["MAT_SRC"], "PRE": self.w["LAB_SRC"]}


def collect_stray(ws, cols, first):
    """Ghi chú/ô lạ của CĐT nằm NGOÀI form (cột sau GHI CHÚ). Gom lại để chuyển ra sau vùng làm việc,
    nhờ đó vùng làm việc luôn bắt đầu ngay sau cột đệm M (cột N) và không đè lên ghi chú của CĐT."""
    nc, out = CI(cols["note"]), []
    for (r, c), cell in list(ws._cells.items()):
        if c <= nc or cell.value in (None, ""):
            continue
        if isinstance(cell.value, str) and cell.value.strip() in ("…", "..."):
            cell.value = None                 # dấu "…" ở hàng số cột: bỏ
            continue
        out.append((r, c, cell.value, copy.copy(cell._style), copy.copy(cell.hyperlink) if cell.hyperlink else None))
        cell.value = None
        cell.hyperlink = None
    return out


def place_stray(ws, lay, stray, hdr, m):
    """GIỮ ghi chú CĐT ngoài form (chốt 15.12.2026 – trước đây bị gỡ hết, mất "Nhà thầu xin vui lòng lưu ý…").
    Đặt lại ĐÚNG chỗ cũ (đã dời theo cột chèn), giữ nguyên định dạng/màu chữ/liên kết, nếu ô đó vẫn TRỐNG sau khi dựng
    vùng làm việc. Chỉ khi ô đó bị vùng làm việc dùng (hàng hệ số 1–2, tiêu đề, công thức dòng hạng mục) mới dời ra
    sau vùng làm việc CÙNG DÒNG. Mọi ghi chú vẫn ghi vào log cdt_notes."""
    if not stray:
        return
    beg, end = CI(lay.w["MAT_SEL"]), CI(lay.w["SUM_LAB"])
    kept = moved = 0
    for r, c, v, st, hl in sorted(stray, key=lambda x: (x[0], x[1])):
        tc = m(c)
        in_work = beg <= tc <= end and r >= hdr          # cột vùng làm việc, từ hàng tiêu đề trở xuống = vùng điền giá
        if in_work or ws.cell(r, tc).value not in (None, ""):
            tc = end + 2
            while ws.cell(r, tc).value not in (None, ""):
                tc += 1
            moved += 1
            LOG["cdt_notes"].append(f"{ws.title}!dòng {r} (cột gốc {L(c)} → dời ra {L(tc)} vì trùng vùng làm việc): {v}")
        else:
            kept += 1
            LOG["cdt_notes"].append(f"{ws.title}!dòng {r} (cột gốc {L(c)} → {L(tc)}, giữ nguyên): {v}")
        cell = ws.cell(r, tc)
        cell.value = v
        cell._style = copy.copy(st)
        if hl is not None:
            hl.ref = cell.coordinate
            cell.hyperlink = hl
    LOG["info"].append(f"{ws.title}: giữ {kept} ô ghi chú CĐT ngoài form tại chỗ"
                       + (f", dời {moved} ô ra sau vùng làm việc (trùng ô vùng làm việc)" if moved else ""))


def is_item_row(ws, r, first, lay):
    if r < first:
        return False
    unit = ws[f"{lay.unit}{r}"].value
    if unit is None or (isinstance(unit, str) and (unit.strip() in ("", "…", "...") or re.match(r"(?i)\s*(note|ghi ch|lưu ý|luu y)", unit))):   # ĐVT "lưu ý" = ghi chú CĐT (15.12.2026)
        return False
    amt = ws[f"{lay.amt}{r}"].value
    if is_excluded(amt):
        return False
    return not (isinstance(amt, str) and "SUBTOTAL" in amt.upper())


def is_excluded(v):
    """Ô Thành tiền CĐT ghi CHỮ (không phải công thức/số): "Excluded", "By Civil", "N/A", "Not included", "Loại trừ"…
    = hạng mục CĐT đã loại trừ -> KHÔNG dựng khung giá, chép nguyên chữ sang Thành tiền WEC (chốt 15.12.2026 – đối chiếu
    file làm bằng skill BOQ Bãi Nồm: bệ móng thiết bị, hố ga, hố đồng hồ nước "Excluded / by Civil")."""
    if not isinstance(v, str):
        return False
    t = v.strip()
    if not t or t.startswith("=") or t in ("-", "…", "..."):
        return False
    return bool(EXCL_RX.search(t))


EXCL_RX = re.compile(r"(?i)exclu|\bby\s+(civil|others?|owner|employer|client|architect|id|main\s*con)|not\s+(included|applicable|in\s+contract|required)"
                     r"|^\s*n\s*/?\s*a\s*$|\bnic\b|lo[aạ]i\s*tr[uừ]|kh[oô]ng\s*bao\s*g[oồ]m|kh[oô]ng\s*thu[oộ]c|do\s+.{0,30}th[uự]c\s*hi[eệ]n")


def text_amount(v):
    """Ô Thành tiền CĐT là CHỮ nhưng KHÔNG phải loại trừ (VD "Rate only, no total amount" – chỉ báo đơn giá):
    VẪN dựng khung đơn giá, GIỮ NGUYÊN chữ ở Thành tiền (CĐT + WEC), KHÔNG có FOR SUMIF (không cộng tổng) – như file skill."""
    return isinstance(v, str) and v.strip() and not v.startswith("=") and not is_excluded(v) \
        and not re.fullmatch(r"[\d.,\s()\-…]+", v.strip()) and "SUBTOTAL" not in v.upper()


# Tiêu đề MỤC "Phần thiết bị" trơn trong sheet gộp/PART (VD cảnh quan: thú nhún, ghế xoay, bồn cây…) KHÔNG phải hệ MEP
# (chốt 15.12.2026 – khung nộp dự án thứ hai không dựng khung mục này). Sheet tên "Phần thiết bị" vẫn là EQ (inventory).
GENERIC_EQ = re.compile(r"\W*(equipments?\W*)?phan thiet bi\W*(equipments?\W*)?$|\W*equipments?\W*$")
SAN_RX = re.compile(r"thiet bi ve sinh|sanitary|\btbvs\b")   # tiêu đề mục thiết bị vệ sinh -> mã SANT (chốt 15.12.2026)
# Sheet PART (sheet xây dựng có mục MEP bên trong): tiêu đề mục là CÔNG VIỆC XÂY DỰNG -> cả mục (và mọi mục con) KHÔNG dựng
# khung, kể cả khi tiêu đề nhắc tên hệ như một vị trí ("Đoạn hàng rào sát Trạm XLNT", "Bệ máy cơ điện – khu máy phát điện").
# Chốt 15.12.2026 (BOQ MIS, sheet hạ tầng nội khu)
CIVIL_HEAD = re.compile(
    r"cong tac (coc|dat|be tong|van khuon|cot thep|hoan thien|ket cau|xay|trat|son|bat)|piling|earth ?works|"
    r"formwork|reinforce|finishing works|\brc works\b|ket cau|btct|hang rao|\bfence\b|\bmuong\b|\bditch\b|be may|"
    r"plinth|\bbe (nuoc|tu hoai|ngam|chua)|bon dau|oil tank|septic|water tank|hoan thien (mai|ho ga)|mai che|canopy|"
    r"nha bao ve|guardhouse|cong thoat nuoc|\brc pipe")


# Nhóm "Bọc cách nhiệt / Ống bọc tiêu âm / Bọc bảo vệ chống UV / Công tác cách nhiệt": các dòng ống bên dưới (thường chỉ ghi
# quy cách "PPR - PN20 - DN15", "∅6.4 - dày 19mm") là CÔNG TÁC BỌC -> mã cách nhiệt, tới dòng vật tư phụ hoặc mục chữ kế tiếp
# (chốt 15.12.2026 theo khung MIS VER 01)
INSUL_RX = re.compile(r"^(cong tac |ong )?(boc )?(cach nhiet|tieu am|bao ve)|^(heat|thermal|acoustic)( pipe)? insulat")
INSUL_MAP = {c: "PINSU" for c in ("PPRP", "uPVCP", "HDPEP", "PINOX", "PGANG", "PSTK", "CPVCP", "PP")}
INSUL_MAP.update({"COPP": "COPINSU", "CONP": "CONINSU", "DUCT": "DUCTINSU"})


def head_level(code):
    """Cấp của tiêu đề mục theo STT: 'E' = 1, 'E.6' = 2, 'g' = 3, 'b.1' = 4; số La Mã / số / công thức -> None."""
    s = str(code or "").strip().rstrip(".")
    if re.fullmatch(r"[A-Z](\.\d+)*", s) and not re.fullmatch(r"[IVX]{2,}", s):
        return 1 + s.count(".")
    if re.fullmatch(r"[a-z](\.\d+)*", s):
        return 3 + s.count(".")
    return None


def part_sys(stack):
    """Hệ của dòng trong sheet PART theo chồng tiêu đề mục (cha -> con): gặp mục xây dựng -> None; còn lại lấy hệ của
    mục SÂU NHẤT có nói hệ (E.6 Trạm XLNT = P, mục con g 'Công tác điện hạ thế' = E)."""
    sysc, san = None, False
    for _lv, verdict, s in stack:
        if verdict == "CIVIL":
            return None, False
        if verdict:
            sysc, san = verdict, s
    return sysc, san


def top_code_fn(ws, lay, first, last):
    """STT của MỤC LỚN: 1 chữ cái A/B/C… (khi sheet cũng dùng số La Mã II/III/IV cho mục con thì I/V/X là La Mã);
    sheet không có mục chữ cái -> mục lớn là số La Mã."""
    codes = {str(ws[f"{lay.stt}{r}"].value).strip() for r in range(first, last + 1)
             if isinstance(ws[f"{lay.stt}{r}"].value, str) and not ws[f"{lay.stt}{r}"].value.startswith("=")}
    roman = any(re.fullmatch(r"[IVX]{2,}", c) for c in codes)
    letters = [c for c in codes if re.fullmatch(r"[A-Z]", c) and not (roman and c in "IVX")]
    if letters:
        return lambda c: isinstance(c, str) and re.fullmatch(r"[A-Z]", c.strip() or "-") and not (roman and c.strip() in "IVX")
    return lambda c: isinstance(c, str) and re.fullmatch(r"[IVX]+", c.strip() or "-")


def build_detail_sheet(ws, system, cfg, st, lay):
    first = cfg["layout"].get("first_data_row", 10)
    hdr = cfg["layout"].get("header_row", 7)
    sub, num = hdr + 1, hdr + 2
    W, P = lay.w, lay.param
    last = ws.max_row
    Q, QW, MAT, LAB, TOT, AMT, AW, U, D = lay.qty, lay.qtyw, lay.mat, lay.lab, lay.tot, lay.amt, lay.amtw, lay.unit, lay.desc

    hb = max(sub, header_bottom(ws, hdr))
    for col, src, txt, code in (() if lay.own_qw else ((QW, Q, "KHỐI LƯỢNG\nWEC", "[4']"), (AW, AMT, "THÀNH TIỀN\nWEC", "[8'] = [4'] * [7]"))):
        # ô tiêu đề nguồn nằm GIỮA một ô gộp (VD 'Tổng' cuối nhóm 'Thành tiền' gộp K3:M3) thì không có định dạng
        # -> lấy định dạng tiêu đề cột Khối lượng (ô đơn, đủ nền/đậm/viền) – alias TLDA 15.12.2026
        sc = CI(src)
        inner = any(mr.min_row <= hdr <= mr.max_row and mr.min_col <= sc <= mr.max_col and (mr.min_row, mr.min_col) != (hdr, sc)
                    for mr in ws.merged_cells.ranges)
        sty = Q if inner else src
        for r in sorted({hdr, sub, num, *range(hdr, hb + 1)}):
            style_like(ws[f"{col}{r}"], ws[f"{sty if r <= hb else src}{r}"])
            ws[f"{col}{r}"].font = to_blue(ws[f"{col}{r}"].font)       # 2 cột WEC: chữ xanh
        ws[f"{col}{hdr}"] = txt
        if num > hb and ws[f"{src}{num}"].value is not None:
            ws[f"{col}{num}"] = code
        try:
            ws.merge_cells(f"{col}{hdr}:{col}{hb}")
        except Exception:
            pass
    # GIỮ NGUYÊN màu nền tiêu đề của form CĐT (chốt 15.12.2026 – trước đây tô đè xanh lá E2EFDA làm mất màu gốc,
    # chữ trắng của CĐT không đọc được). 2 cột WEC mới lấy định dạng (kể cả nền) của cột bên cạnh ở trên.

    labels = {"W": ("W Rate", "=W_rate"), "NTP": ("Sub buy", "=NTP"), "WEC": ("WEC buy", "=WEC"), "PRE": ("Subc_prelim,NC", "=PRE")}
    for k, col in P.items():
        ws[f"{col}1"], ws[f"{col}2"] = labels[k]
        for r in (1, 2):
            ws[f"{col}{r}"].font, ws[f"{col}{r}"].border = (FONT_B if r == 1 else FONT_RED_B), BOX_BLACK
            ws[f"{col}{r}"].fill = PatternFill(fill_type=None)
            ws[f"{col}{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{col}2"].number_format = "0.000"
    # (Bỏ ô "Hệ số giá TK" / HS_TK – chốt 15.12.2026 theo yêu cầu người dùng)
    heads = {W["MAT_SEL"]: ("UNIT RATE SELECTED", "MAT rate"), W["LAB_SEL"]: ("", "LABOR rate"),
             W["MAT_SRC"]: ("FROM RATE SHEET", "MAT rate"), W["LAB_SRC"]: ("", "LABOR rate"),
             W["SUBC1_MAT"]: ("SUBC1", "MAT rate"), W["SUBC1_LAB"]: ("", "LABOR"),
             W["SUBC2_MAT"]: ("SUBC2", "MAT rate"), W["SUBC2_LAB"]: ("", "LABOR"),
             W["SUBC3_MAT"]: ("SUBC3", "MAT rate"), W["SUBC3_LAB"]: ("", "LABOR"),
             **({W["RATE_ROW"]: ("RATE ROW", "Dòng trong RATE")} if "RATE_ROW" in W else {}), W["CODE"]: ("Code1_Sys", "Mã"), **({W["CODE2"]: ("Code2_Mat", "Khóa giá RATE")} if "CODE2" in W else {}), W["FACTOR"]: ("Code3_SELECT", "Hệ số"),
             W["SUM_MAT"]: ("FOR SUMIF", "MAT"), W["SUM_LAB"]: ("FOR SUMIF", "LABOR")}
    names = cfg.get("suppliers", {}).get(system, [])
    for i, c in enumerate(lay.supp):
        heads[c] = (names[i] if i < len(names) else f"SUPP{i+1}", "MAT rate")
    for c, (a, b) in heads.items():
        ws[f"{c}{hdr}"], ws[f"{c}{sub}"] = a, b
        for r in (hdr, sub):
            cell = ws[f"{c}{r}"]
            blue = c in (W["MAT_SRC"], W["LAB_SRC"])          # FROM RATE SHEET: chữ xanh (ô người làm giá tự chọn)
            cell.font, cell.border = (FONT_BLUE_B if blue else FONT_B), BOX_BLACK
            cell.fill = PatternFill(fill_type=None)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    # ĐỘ RỘNG ĐỀU (chốt 15.12.2026 – thay quy tắc 18.11 "theo chữ dài nhất"): mọi cột vùng làm việc CÙNG 1 độ rộng, đủ để
    # tiêu đề một cột (Code3_SELECT, Dòng trong RATE, tên NCC…) nằm trên 1 dòng, không xuống dòng/mất chữ. Tiêu đề merge
    # 2 cột (UNIT RATE SELECTED…) dùng tổng 2 cột. Chữ đậm ~1.2 lần ký tự chuẩn. Tối thiểu 14, tối đa 22 (dài hơn mới xuống dòng).
    pairs = {W[k] for k in ("MAT_SEL", "LAB_SEL", "MAT_SRC", "LAB_SRC", "SUBC1_MAT", "SUBC1_LAB", "SUBC2_MAT", "SUBC2_LAB",
                            "SUBC3_MAT", "SUBC3_LAB", "SUM_MAT", "SUM_LAB")}
    def need(c):
        a, b = heads[c]
        na = len(str(a or "")) * 1.2 + 3
        return max(na / 2 if c in pairs else na, len(str(b or "")) * 1.1 + 3,
                   len(str(ws[f"{c}1"].value or "")) * 1.15 + 3)        # nhãn hệ số hàng 1 (Subc_prelim,NC…)
    width = min(22, max(14, *(need(c) for c in heads)))
    for c in heads:
        ws.column_dimensions[c].width = width
        fits = need(c) <= width
        for r in (hdr, sub):
            ws[f"{c}{r}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=not fits)
    ws.row_dimensions[sub].height = max(ws.row_dimensions[sub].height or 15, 30)   # hàng tiêu đề phụ cao tối thiểu 30
    # MERGE 2 ô tiêu đề ở hàng trên cho mọi cụm đôi (MAT rate + LABOR): UNIT RATE SELECTED, FROM RATE SHEET, SUBC1/2/3, FOR SUMIF
    for a_, b_ in (("MAT_SEL", "LAB_SEL"), ("MAT_SRC", "LAB_SRC"), ("SUBC1_MAT", "SUBC1_LAB"), ("SUBC2_MAT", "SUBC2_LAB"),
                   ("SUBC3_MAT", "SUBC3_LAB"), ("SUM_MAT", "SUM_LAB")):
        try:
            ws.merge_cells(f"{W[a_]}{hdr}:{W[b_]}{hdr}")
        except Exception:
            pass

    heads_ctx = []
    head_row = None
    par_txt, last_item = [], None          # dòng cha của dòng quy cách con (tiêu đề nhóm / dòng hạng mục gần nhất)
    own = lay.own_qw
    st["sys_count"] = None
    part = system == "PART"                  # sheet KHÔNG phải MEP nhưng có MỤC MEP bên trong: chỉ dựng khung các mục MEP
    multi = system == "AUTO" or part         # sheet gộp nhiều hệ: hệ của từng dòng = hệ của MỤC gần nhất phía trên
    cur_sys = None
    san_sec = False                          # đang trong MỤC thiết bị vệ sinh (VD "F. SANITARY WARE & ACCESSORIES" ở sheet nội thất)
    sys_count = Counter()
    top_code = top_code_fn(ws, lay, first, last)
    roman_sheet = any(isinstance(ws[f"{lay.stt}{r}"].value, str) and re.fullmatch(r"[IVX]{2,}\.?", ws[f"{lay.stt}{r}"].value.strip())
                      for r in range(first, last + 1))
    lay.part_runs, run0, run_n = [], None, 0  # các đoạn dòng thuộc mục MEP (sheet PART) -> ô TỔNG PHẦN MEP; run_n = số hạng mục
    part_stack = []                          # sheet PART: [(cấp, hệ | "CIVIL" | None, mục TBVS?)] các tiêu đề mục đang mở
    section = ""                             # tiêu đề MỤC có STT chữ (A, B.2, c…) đang chứa dòng -> ngữ cảnh gán mã
    insul = False                            # đang trong nhóm "Bọc cách nhiệt / tiêu âm / bảo vệ chống UV" (tới dòng vật tư phụ)
    for r in range(first, last + 1):
        av = ws[f"{AMT}{r}"].value
        dv = ws[f"{D}{r}"].value
        dv2 = ws[f"{lay.desc2}{r}"].value if lay.desc2 else None
        if dv and not is_item_row(ws, r, first, lay):
            if head_level(ws[f"{lay.stt}{r}"].value) or top_code(ws[f"{lay.stt}{r}"].value):
                section, insul = f"{dv} {dv2 or ''}".strip(), False
            if INSUL_RX.search(norm_txt(f"{dv} {dv2 or ''}")):
                insul = True
            elif str(dv).strip() == str(dv).strip().upper() and re.search(r"[A-ZĐ]", str(dv)):
                insul = False                    # tiêu đề CHỮ IN cùng cấp (VD "ỐNG THOÁT BẾP" sau "ỐNG BỌC TIÊU ÂM") khép nhóm
        stt_ = ws[f"{lay.stt}{r}"].value
        if part and dv and is_item_row(ws, r, first, lay) and top_code(stt_) \
                and not (roman_sheet and str(stt_).strip().rstrip(".") in ("I", "V", "X")):
            # mục LỚN chữ cái mang luôn ĐVT/KL trên cùng dòng ("F. Chi phí thiết kế – Gói – 1"): vẫn là ranh giới phần
            # -> theo nội dung của chính nó (không phải hệ MEP -> ngoài phần MEP) – alias TLDA 15.12.2026
            ht_ = norm_txt(f"{dv} {dv2 or ''}")
            part_stack = [(1, "CIVIL" if CIVIL_HEAD.search(ht_) else sys_of(ht_), bool(SAN_RX.search(ht_)))]
            cur_sys, san_sec = part_sys(part_stack)
        if multi and not is_item_row(ws, r, first, lay):
            code_ = ws[f"{lay.stt}{r}"].value
            ht = re.sub(r"dien (tich|giai)|mat dien", " ", norm_txt(f"{dv or ''} {dv2 or ''}"))
            # sheet có số La Mã II/III/IV: "I", "V", "X" đứng một mình là số La Mã (mục con), KHÔNG phải mục lớn chữ cái
            # (alias TLDA 15.12.2026: "V. Công tác khác" bị đọc như mục lớn ngang "D. PHẦN MEP" -> bỏ ra ngoài phần MEP)
            roman1 = roman_sheet and isinstance(code_, str) and code_.strip().rstrip(".") in ("I", "V", "X")
            lvl = (head_level(code_) or (1 if top_code(code_) else None)) if part and ht and not roman1 else None
            if lvl:                              # sheet PART: hệ theo chồng tiêu đề mục (cùng cấp thay nhau, cha xây dựng -> bỏ)
                part_stack = [x for x in part_stack if x[0] < lvl]
                verdict = "CIVIL" if CIVIL_HEAD.search(ht) else (None if GENERIC_EQ.match(ht) else sys_of(ht))
                part_stack.append((lvl, verdict, bool(SAN_RX.search(ht))))
                cur_sys, san_sec = part_sys(part_stack)
            elif top_code(code_):
                cur_sys = None                   # mục lớn A/B/C/D: bắt đầu phần mới -> chờ tiêu đề hệ
                san_sec = False
            # tiêu đề hệ có STT là CÔNG THỨC nhưng bắt đầu bằng "HỆ THỐNG… / HẠ TẦNG…" (VD sheet "Int MEP": "HỆ THỐNG ĐIỀU HÒA
            # THÔNG GIÓ") cũng đổi hệ; tiêu đề phụ kiểu "Cable for ACMV system" vẫn không đổi (chốt 15.12.2026)
            sys_head = bool(re.match(r"(he thong|ha tang|thiet bi ve sinh)\b", ht.strip()))
            if not lvl and ht and (isinstance(code_, str) and not code_.startswith("=") or isinstance(av, str) and "SUBTOTAL" in av.upper()
                                   or sys_head):
                if GENERIC_EQ.match(ht):
                    pass                                 # "Phần thiết bị" chung chung không phải tiêu đề hệ MEP
                elif re.search(r"\bdien\s*(,|va|&)\s*dien nhe", ht):
                    cur_sys, san_sec = "E", False        # "HỆ THỐNG ĐIỆN, ĐIỆN NHẸ" -> hệ Điện
                else:
                    for rx, c_ in SYS_KW:
                        if re.search(rx, ht):
                            cur_sys = c_
                            san_sec = bool(SAN_RX.search(ht))
                            break
        if part:                                 # ghi lại đoạn mục MEP
            if cur_sys and run0 is None:
                run0, run_n = r, 0
            elif not cur_sys and run0 is not None:
                if run_n:                        # bỏ đoạn rỗng (chỉ có dòng tiêu đề, VD "E.6 TRẠM XLNT" ngay trước mục con xây dựng)
                    lay.part_runs.append((run0, r - 1))
                run0 = None
        row_sys = (cur_sys or "MIX") if multi else system
        if isinstance(av, str) and "SUBTOTAL" in av.upper():
            if not own:
                ws[f"{AW}{r}"] = re.sub(rf"(?<![A-Z$])(\$?){AMT}(\$?\d+)", rf"\g<1>{AW}\g<2>", av)
                style_like(ws[f"{AW}{r}"], ws[f"{AMT}{r}"])
                ws[f"{AW}{r}"].font = to_blue(ws[f"{AW}{r}"].font)
                style_like(ws[f"{QW}{r}"], ws[f"{Q}{r}"])
            if dv and len(str(dv)) < 150:
                heads_ctx = [f"{dv} {dv2 or ''}".strip()] + heads_ctx[:3]
                head_row = r
            continue
        if not is_item_row(ws, r, first, lay):
            # tiêu đề nhóm dài (VD "Bơm điện chữa cháy (bao gồm van khóa, van 1 chiều, …)" ngay trên dòng "Q1 = 40 l/s") vẫn
            # là ngữ cảnh: chỉ lấy TÊN hạng mục – phần trước "bao gồm / including / kèm theo / (" (phần liệt kê phía sau làm
            # sai mã, VD "Hệ thống chống sét bao gồm kim thu, …, ống luồn") (chốt 15.12.2026 – trước đây bỏ qua tiêu đề > 150 ký tự)
            if dv and not ws[f"{U}{r}"].value and not str(dv).startswith("="):
                hx = f"{dv} {dv2 or ''}".strip()
                if len(str(dv)) >= 150:
                    hx = re.split(r"(?i)\s*(\(|bao gồm|including|include|kèm theo|c/w\b)", unicodedata.normalize("NFC", str(dv)), maxsplit=1)[0][:120]
                heads_ctx = [hx] + heads_ctx[:3]
                # dòng cha của các dòng quy cách con: tiêu đề liền nhau (song ngữ EN rồi VN hai dòng) gộp làm một
                # chỉ lấy TÊN hạng mục (bỏ "bao gồm giá đỡ, vật tư phụ…" – không thì "ống gió" thành vật tư phụ SUBM)
                # (giữ phần trong ngoặc: thường là vật liệu/ký hiệu – "Fire hydrant pipe (HDPE)", "Cold water pipe (PPR-PN10)")
                hp = re.split(r"(?i)\s*(bao gồm|including|included|include|kèm theo|c/w\b)", unicodedata.normalize("NFC", str(dv)), maxsplit=1)[0][:120] or hx
                # dòng quy cách KHÔNG ĐVT ("0.75mm thickness" bỏ trống ĐVT giữa các dòng ống gió) không phải tiêu đề cha
                if not is_spec_only(f"{dv} {dv2 or ''}"):
                    par_txt = (par_txt + [hp]) if head_row == r - 1 else [hp]
                    head_row = r
            if not own:
                style_like(ws[f"{QW}{r}"], ws[f"{Q}{r}"])
                style_like(ws[f"{AW}{r}"], ws[f"{AMT}{r}"])
                if is_excluded(av):
                    ws[f"{AW}{r}"] = av              # "Excluded" -> Thành tiền WEC cũng "Excluded"
            if is_excluded(av) and ws[f"{U}{r}"].value:
                st["excluded"] = st.get("excluded", 0) + 1
            continue
        if part and not cur_sys:                 # dòng hạng mục thuộc phần KHÔNG MEP (kết cấu, san lấp…): giữ nguyên, không dựng khung
            if not own:                          # nhưng 2 cột WEC chèn vào vẫn mang định dạng của dòng (nền, viền) – không để ô trắng
                style_like(ws[f"{QW}{r}"], ws[f"{Q}{r}"])
                style_like(ws[f"{AW}{r}"], ws[f"{AMT}{r}"])
            continue
        sys_count[row_sys] += 1
        run_n += 1

        st["items"] += 1
        # KL WEC = Ô NHẬP TAY (khối lượng WEC đo bóc), để trống – KHÔNG lấy theo KL CĐT.
        # Form có sẵn cột KL nhà thầu: GIỮ NGUYÊN cột đó (công thức/giá trị CĐT), chỉ đổi chữ xanh.
        if not own:
            style_like(ws[f"{QW}{r}"], ws[f"{Q}{r}"])
            ws[f"{QW}{r}"] = None
        ws[f"{QW}{r}"].font = to_blue(ws[f"{QW}{r}"].font)
        if ws[f"{Q}{r}"].value in (None, ""):
            st["noqty"] += 1
            LOG["warn"].append(f"{ws.title}!{Q}{r}: có ĐVT nhưng chưa có khối lượng CĐT")
        for src in (MAT, LAB):                          # BILL không còn cột "Lần nộp trước" (INDEX giữ phần so sánh lần nộp)
            v = ws[f"{src}{r}"].value
            if isinstance(v, (int, float)) and v:
                LOG["warn"].append(f"{ws.title}!{src}{r}: đơn giá cũ trong form CĐT ({v:,.0f}) -> thay bằng công thức")
        if isinstance(av, (int, float)) and av:
            LOG["warn"].append(f"{ws.title}!{AMT}{r}: thành tiền nhập cứng {av:,.0f} -> thay bằng công thức")
        # CÔNG THỨC ĐƠN GIẢN (không IF). Đơn giá Vật tư / Nhân công làm tròn đơn vị: ROUND(…,0) – chốt 14.12.2026
        ws[f"{MAT}{r}"] = f"=ROUND({W['MAT_SEL']}{r}*${P['W']}$2,0)"
        ws[f"{LAB}{r}"] = f"=ROUND({W['LAB_SEL']}{r}*${P['W']}$2,0)"
        # Tổng = VT + NC (+ Vận chuyển nếu form có cột này – người làm giá tự nhập, khung không điền)
        ws[f"{TOT}{r}"] = f"={MAT}{r}+{LAB}{r}" + (f"+{lay.trans}{r}" if lay.trans else "")
        ronly = text_amount(av)
        if ronly:
            if not own:
                style_like(ws[f"{AW}{r}"], ws[f"{AMT}{r}"])
                ws[f"{AW}{r}"] = av                   # "Rate only…" -> Thành tiền WEC cũng giữ chữ
            st["rate_only"] = st.get("rate_only", 0) + 1
            if not re.search(r"(?i)rate\s*only|ch[iỉ]\s*(b[aá]o|cung\s*c[aấ]p|l[aấ]y)\s*đ?[oơ]n\s*gi[aá]", av):
                LOG["warn"].append(f"{ws.title}!{AMT}{r}: Thành tiền CĐT ghi chữ \"{av.strip()[:40]}\" -> dựng đơn giá, KHÔNG cộng tổng (kiểm tra lại)")
        elif own:
            # Thành tiền của form = KL nhà thầu × Tổng (N(): ô KL nhà thầu trống "" không gây #VALUE!)
            ws[f"{AMT}{r}"] = f"=N({QW}{r})*{TOT}{r}"
        else:
            ws[f"{AMT}{r}"] = f"={Q}{r}*{TOT}{r}"
            ws[f"{AW}{r}"] = f"={QW}{r}*{TOT}{r}"
            style_like(ws[f"{AW}{r}"], ws[f"{AMT}{r}"])
            ws[f"{AW}{r}"].font = to_blue(ws[f"{AW}{r}"].font)

        ws[f"{W['MAT_SEL']}{r}"] = f"={W['MAT_SRC']}{r}*{W['FACTOR']}{r}"
        ws[f"{W['LAB_SEL']}{r}"] = f"={W['LAB_SRC']}{r}*${P['PRE']}$2"
        fc = cfg.get("force_code", {}).get(ws.title)
        dvx = f"{dv or ''} {dv2 or ''}".strip()          # form song ngữ: dò mã trên cả mô tả EN + VN
        code = fc if fc else (suggest(row_sys, dvx, heads_ctx, section) if (cfg.get("autocode", True) and ws.title not in cfg.get("no_autocode_sheets", [])) else None)
        if not fc and code:
            if insul:                            # nhóm bọc cách nhiệt/tiêu âm/chống UV: ống -> mã cách nhiệt tương ứng
                code = INSUL_MAP.get(code, code)
            if code.startswith("SUB"):
                insul = False                    # dòng vật tư phụ khép lại nhóm
        auto_on = cfg.get("autocode", True) and ws.title not in cfg.get("no_autocode_sheets", [])
        spec = bool(dvx) and is_spec_only(dvx)
        if spec and not fc and auto_on:
            # dòng QUY CÁCH CON CHƯA CÓ MÃ ("600 x 600mm", "DN110", "0.58mm thickness") -> mã của dòng cha NGAY PHÍA TRÊN:
            # tiêu đề nhóm (không ĐVT) hoặc dòng hạng mục có tên vật tư, dòng nào gần hơn (người dùng duyệt 15.12.2026).
            # Tiêu đề cha: dò mã theo HỆ CỦA CHÍNH TIÊU ĐỀ (ống gió/miệng gió trong sheet Điện vẫn là Điều hòa) và chỉ nhận mã
            # đúng hệ đó (VD "Flanged socket MJ" -> SSSO hệ Điện, sai với ống nước -> không gán, để người dùng chọn).
            # Dòng ĐÃ có mã (dò theo ngữ cảnh) KHÔNG đổi; nếu khác mã dòng cha gần nhất -> đưa vào danh sách "Mã cần xem lại".
            had, pcode = code, None
            if head_row and (not last_item or head_row > last_item[0]):
                ptxt = " ".join(par_txt)
                hs = item_system(ptxt) or sys_of(norm_txt(ptxt))
                psys = hs if hs in CODE_SYS_OK else row_sys
                # tiêu đề cha ĐÁNG TIN (van, ống ghi vật liệu, cách nhiệt, louver, lưới chắn, NRD, MFD, ống gió, đầu phun FM200,
                # mối nối MJ, cửa thăm sàn, chụp thông hơi, đồng hồ nước) -> lấy mã theo tiêu đề, kể cả khi đã có mã khác
                # (người dùng duyệt 16.12.2026)
                ov = parent_rule(psys, ptxt, heads_ctx[len(par_txt):])
                if ov:                       # parent_rule đã là danh sách người dùng duyệt (VD ống PPR trong hệ điều hòa = PPRP)
                    if ov != had:
                        LOG["info"].append(f"{ws.title}!{D}{r}: dòng quy cách \"{str(dv)[:30]}\" theo tiêu đề cha \"{ptxt[:40]}\" -> {ov}"
                                           + (f" (trước: {had})" if had else ""))
                    code, had = ov, ov
                pcode = ov or suggest(psys, ptxt, heads_ctx[len(par_txt):], section)
                # mã CÁP chỉ khi tiêu đề nói rõ là cáp ("Odor control cap" = chụp khử mùi, không phải cáp)
                if pcode and pcode.startswith("CAB") and not re.search(r"cable|\bcap (dien|dong|dieu khien|tin hieu|quang|ngam|nguon|chong chay)|day dien",
                                                                       norm_txt(ptxt)):
                    if not had:
                        LOG["info"].append(f"{ws.title}!{D}{r}: dòng quy cách \"{str(dv)[:30]}\" – tiêu đề cha không phải cáp ({pcode}), để trống")
                    pcode = None
                if pcode and not code_fits(pcode, psys):
                    if not had:
                        LOG["info"].append(f"{ws.title}!{D}{r}: dòng quy cách \"{str(dv)[:30]}\" – mã dòng cha {pcode} khác hệ {psys}, để trống")
                    pcode = None
                if pcode and insul:
                    pcode = INSUL_MAP.get(pcode, pcode)
            elif last_item:
                pcode = last_item[1]
            if pcode and not had:
                LOG["info"].append(f"{ws.title}!{D}{r}: dòng quy cách \"{str(dv)[:30]}\" lấy mã dòng cha -> {pcode}")
                code = pcode
            elif pcode and had and pcode != had:
                # KHÔNG tự đổi (soát 6 BOQ thật 16.12.2026: có nhóm mã hiện tại sai, có nhóm gợi ý dòng cha sai) -> liệt kê để duyệt
                ptx = (" ".join(par_txt) if head_row and (not last_item or head_row > last_item[0]) else "dòng hạng mục phía trên")[:60]
                LOG["doubt"].append(f"{ws.title}!{D}{r}: \"{str(dv)[:25]}\" dưới \"{ptx}\" – mã {had}, dòng cha gợi ý {pcode}")
        if not code and not fc and auto_on:
            code = fallback_code(dvx)            # dòng chưa có mã: mã người dùng đã duyệt (Temperature sensor -> MSENSOR…)
        if not spec:
            last_item = (r, code)
        if san_sec and not fc and code not in ("FDRD", "WM", "FCO", "VCOWL") and not (code or "").startswith("SUB") and cfg.get("autocode", True) and ws.title not in cfg.get("no_autocode_sheets", []):
            code = "SANT"                        # mục thiết bị vệ sinh: mọi dòng (xí, lavabo, vòi, gương, tay vịn, bàn đá, vách WC…) = SANT; phễu thu giữ FDRD
        RN = RATE_REG["name"]
        if cfg.get("rate_sheet", True):
            # CHẾ ĐỘ RATE: dòng BILL -> (mô tả) -> dòng RATE -> mã Code1 + khóa giá (Code1&Code2&Code3) -> đơn giá chọn ở RATE
            gen = head_row and isinstance(dv, str) and GENERIC_DESC.match(dv) and isinstance(ws[f"{D}{head_row}"].value, str)
            rdesc = f"{ws[f'{D}{head_row}'].value} – {dv}" if gen else dv
            kexpr = f'{D}{head_row}&" – "&{D}{r}' if gen else f"{D}{r}"
            rate_register(ws.title, r, rdesc, ws[f"{U}{r}"].value, code, row_sys)
            RR = W["RATE_ROW"]
            ws[f"{RR}{r}"] = (f"=MATCH(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(LEFT(TRIM({kexpr}),200),\"~\",\"~~\"),\"*\",\"~*\"),\"?\",\"~?\")"
                              f"&\"|{row_sys}\",'{RN}'!$X:$X,0)")
            ws[f"{W['CODE']}{r}"] = f"=INDEX('{RN}'!$F:$F,{RR}{r})"
            ws[f"{W['CODE2']}{r}"] = f"=INDEX('{RN}'!$I:$I,{RR}{r})"
            ws[f"{W['MAT_SRC']}{r}"] = f"=INDEX('{RN}'!$J:$J,MATCH({W['CODE2']}{r},'{RN}'!$I:$I,0))"
            ws[f"{W['LAB_SRC']}{r}"] = f"=INDEX('{RN}'!$K:$K,MATCH({W['CODE2']}{r},'{RN}'!$I:$I,0))"
            if code:
                st["coded"] += 1
                st["codes"][code] += 1
            else:
                st["nocode"] += 1
                LOG["nocode"].append(f"{ws.title}!{D}{r}: {str(dv)[:70]}")
        else:
            # CHẾ ĐỘ CŨ: GIÁ CHỌN do người làm giá tự nhập / tự trỏ (VD: =T15 để lấy SUPP1) – KHÔNG tự động chọn giá
            ws[f"{W['MAT_SRC']}{r}"] = None
            ws[f"{W['LAB_SRC']}{r}"] = None
            if code:
                ws[f"{W['CODE']}{r}"] = code
                st["coded"] += 1
                st["codes"][code] += 1
            else:
                st["nocode"] += 1
                LOG["nocode"].append(f"{ws.title}!{D}{r}: {str(dv)[:70]}")
        # như MIS: thiếu mã -> #N/A để buộc gán mã. IF(…="",NA(),…): Excel VLOOKUP với ô mã TRỐNG khớp dòng trống trong INDEX
        # và trả 0 -> giá chọn = giá × 0 = 0 KHÔNG báo lỗi (lỗi thật, file thử 15.12.2026) – chốt 15.12.2026
        ws[f"{W['FACTOR']}{r}"] = f'=IF({W["CODE"]}{r}="",NA(),VLOOKUP({W["CODE"]}{r},INDEX!$C$5:$M$400,10,0))'
        qwx = f"N({QW}{r})" if own else f"{QW}{r}"
        if not ronly:                                 # dòng "Rate only": không cộng vào INDEX
            ws[f"{W['SUM_MAT']}{r}"] = f"={qwx}*{MAT}{r}"
            ws[f"{W['SUM_LAB']}{r}"] = f"={qwx}*{LAB}{r}"
        for c in (W["MAT_SEL"], W["LAB_SEL"], W["SUM_MAT"], W["SUM_LAB"]):
            ws[f"{c}{r}"].number_format, ws[f"{c}{r}"].font = NUM, FONT_PRICE
            ws[f"{c}{r}"].alignment = ALIGN_R
        for c in (W["MAT_SRC"], W["LAB_SRC"]):           # FROM RATE SHEET: luôn CHỮ XANH DƯƠNG (cả chế độ RATE = công thức, cả chế độ cũ = ô tự trỏ)
            ws[f"{c}{r}"].number_format = NUM
            ws[f"{c}{r}"].font = FONT_IN
            ws[f"{c}{r}"].alignment = ALIGN_R
        # ô GIÁ NCC / thầu phụ / lần trước: định dạng giá thống nhất (đen, Arial 10, không đậm, căn phải)
        for c in lay.supp + [W[k] for k in ("SUBC1_MAT", "SUBC1_LAB", "SUBC2_MAT", "SUBC2_LAB", "SUBC3_MAT", "SUBC3_LAB")]:
            ws[f"{c}{r}"].number_format, ws[f"{c}{r}"].font = NUM, FONT_PRICE
            ws[f"{c}{r}"].alignment = ALIGN_R
        # đơn giá trên form (VT, NC, Tổng, Thành tiền KL CĐT): định dạng giá thống nhất, giữ format số của form
        for c in (MAT, LAB, TOT, AMT):
            ws[f"{c}{r}"].font = FONT_PRICE
            ws[f"{c}{r}"].alignment = ALIGN_R
        rm = cfg.get("rate_sheet", True)
        ws[f"{W['CODE']}{r}"].font = FONT_IN          # Code1: chữ XANH DƯƠNG ở mọi chế độ
        if "CODE2" in W:
            ws[f"{W['CODE2']}{r}"].font = FONT_N
        if "RATE_ROW" in W:
            ws[f"{W['RATE_ROW']}{r}"].font = FONT_N
        ws[f"{W['FACTOR']}{r}"].number_format = "0.000"
        ws[f"{W['FACTOR']}{r}"].font = FONT_N                       # Hệ số: chữ đen thường, 0.000, CANH GIỮA (chốt 15.12.2026)
        # kẻ ô ĐEN vùng làm việc CHỈ cho dòng có ĐVT (dòng hạng mục)
        for c in W.values():
            cell = ws[f"{c}{r}"]
            cell.border = BOX_BLACK
            if c in (W["CODE"], W.get("CODE2"), W["FACTOR"]):
                cell.alignment = Alignment(horizontal="center", vertical="center")

    if part and run0 is not None and run_n:
        lay.part_runs.append((run0, None))      # tới trước dòng TỔNG (chốt sau khi tìm dòng tổng)
    if multi:
        SYSN = {"E": "Điện", "ELV": "Điện nhẹ", "P": "Cấp thoát nước", "F": "PCCC", "MVAC": "ĐHKK-TG", "EQ": "Thiết bị", "MIX": "chưa rõ hệ"}
        st["sys_count"] = dict(sys_count)
        LOG["info"].append(f"{ws.title}: sheet gộp nhiều hệ – tự nhận hệ theo mục: "
                           + ", ".join(f"{SYSN.get(k, k)} {v} dòng" for k, v in sys_count.most_common()))
    sp0, sp1 = lay.supp[0], lay.supp[-1]
    ws.conditional_formatting.add(
        f"{W['MAT_SRC']}{first}:{W['MAT_SRC']}{last}",
        FormulaRule(formula=[f'AND(${U}{first}<>"",${W["MAT_SRC"]}{first}="",'
                             f'COUNTIF(${sp0}{first}:${sp1}{first},">0")+COUNTIF(${W["SUBC1_MAT"]}{first},">0")+COUNTIF(${W["SUBC2_MAT"]}{first},">0")+COUNTIF(${W["SUBC3_MAT"]}{first},">0")>0)'],
                    fill=FILL_NOCODE))
    ws.conditional_formatting.add(
        f"{W['LAB_SRC']}{first}:{W['LAB_SRC']}{last}",
        FormulaRule(formula=[f'AND(${U}{first}<>"",${W["LAB_SRC"]}{first}="",'
                             f'COUNTIF(${W["SUBC1_LAB"]}{first},">0")+COUNTIF(${W["SUBC2_LAB"]}{first},">0")+COUNTIF(${W["SUBC3_LAB"]}{first},">0")>0)'],
                    fill=FILL_NOCODE))
    ws.conditional_formatting.add(
        f"{W['CODE']}{first}:{W['CODE']}{last}",
        FormulaRule(formula=[f'AND(${U}{first}<>"",OR(${W["CODE"]}{first}="",${W["CODE"]}{first}=0,ISNA(${W["CODE"]}{first})))'], fill=FILL_NOCODE))


def border_all(ws, lay, cfg, end_row):
    """Vùng làm việc (ngoài vùng in) CHỈ kẻ ô ĐEN ở: 2 hàng tiêu đề + các DÒNG HẠNG MỤC (có ĐVT – dòng có công thức
    giá, kẻ ngay trong build_detail_sheet). Dòng chỉ có tên nhóm/mô tả, dòng trống, tổng phụ: KHÔNG kẻ
    (chốt 15.12.2026 – thay quy tắc 18.11 "kẻ toàn bộ vùng", người dùng thấy kẻ hết không chuyên nghiệp)."""
    hdr = cfg["layout"].get("header_row", 7)
    for r in (hdr, hdr + 1):
        for c in lay.w.values():
            ws[f"{c}{r}"].border = BOX_BLACK


def fit_page_width(ws):
    """Căn trang in: vừa ĐÚNG 1 TRANG NGANG (2 cột WEC chèn thêm không được tràn sang trang khác), chiều dọc tự do.
    Form CĐT gốc dùng scale cố định (VD 99) nên sau khi chèn cột sẽ bị tách trang ngang – luôn đổi sang Fit to 1 page wide."""
    if ws.sheet_properties.pageSetUpPr is None:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    else:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.scale = None


def set_print_view(ws, lay, tot):
    """Vùng in SÁT khung giá chính: từ cột đầu của form tới cột GHI CHÚ; vùng làm việc (từ cột N/T…) nằm NGOÀI vùng in.
    Giữ hàng của vùng in CĐT (đã dời cột) nếu có; không có thì hàng 1 → dòng TỔNG CỘNG (hoặc dòng cuối có dữ liệu form).
    Chế độ xem mặc định: Page Break Preview (chốt 15.12.2026)."""
    r1, r2, c1 = 1, None, "A"
    if ws.print_area:
        pa = ws.print_area if isinstance(ws.print_area, str) else ws.print_area[0]
        mo = re.match(r"\$?([A-Z]+)\$?(\d+):\$?[A-Z]+\$?(\d+)", pa.split("!")[-1].split(",")[0])
        if mo:
            c1, r1, r2 = mo.group(1), int(mo.group(2)), int(mo.group(3))
    if not r2:
        nc = CI(lay.note)
        filled = {r for (r, c), cell in ws._cells.items() if c <= nc and cell.value not in (None, "")}
        r2 = tot or max(filled, default=ws.max_row)
        # các dòng LIỀN SAU dòng tổng (THUẾ VAT, THÀNH TIỀN SAU THUẾ…) thuộc bảng – không cắt khỏi vùng in
        # (alias TLDA 15.12.2026: vùng in dừng ở TỔNG CỘNG TRƯỚC THUẾ, 2 dòng thuế bị đẩy ra ngoài)
        while r2 + 1 in filled:
            r2 += 1
    if CI(c1) > CI(lay.note):
        c1 = "A"
    ws.print_area = f"{c1}{r1}:{lay.note}{r2}"
    v = ws.sheet_view
    v.view = "pageBreakPreview"
    v.zoomScaleSheetLayoutView = v.zoomScaleSheetLayoutView or (v.zoomScale if v.zoomScale and v.zoomScale != 100 else 85)


def part_total(ws, lay, tot):
    """Sheet PART: ô TỔNG PHẦN MEP (WEC + CĐT) = SUBTOTAL các đoạn mục MEP; INDEX/Summary lấy ô này thay cho dòng tổng sheet."""
    runs = getattr(lay, "part_runs", None)
    if not runs:
        lay.part_cells = None
        return
    end_default = (tot - 1) if tot else ws.max_row
    rr = [(a, b if b is not None else end_default) for a, b in runs]
    # NGUYÊN TẮC (người dùng chốt 15.12.2026): CHỈ TRỎ vào ô tổng CÓ SẴN của form, không tự tạo ô khi không cần.
    # (1) form có dòng tổng riêng phần MEP ("Tổng phần D – MEP", "Cộng phần MEP"…: SUBTOTAL/SUM cột Thành tiền cộng từ
    #     đầu mục MEP) -> trỏ Thành tiền / Thành tiền WEC của dòng đó
    if len(rr) == 1:
        a0, b0 = rr[0]
        for r in range(a0, min(b0 + 4, (tot or ws.max_row + 1))):
            v, dv = str(ws[f"{lay.amt}{r}"].value or ""), norm_txt(ws[f"{lay.desc}{r}"].value or "")
            mo = re.search(r"(?:SUBTOTAL\(\s*9\s*,|SUM\()\s*\$?[A-Z]+\$?(\d+)\s*:", v, re.I)
            if mo and abs(int(mo.group(1)) - a0) <= 2 and re.search(r"^\W*(tong|cong|total|sub ?total)\b", dv) and r != tot:
                lay.part_cells = (f"{lay.amtw}{r}", f"{lay.amt}{r}")
                LOG["info"].append(f"{ws.title}: chỉ dựng khung mục MEP (dòng {a0}–{b0}); INDEX trỏ dòng tổng phần MEP của form "
                                   f"({lay.part_cells[0]} WEC / {lay.part_cells[1]} CĐT)")
                return
    # (2) có dòng TỔNG CỘNG + cột Thành tiền WEC chèn thêm -> trỏ ô của dòng TỔNG CỘNG (xem dưới)
    # (3) form không chèn cột (MEP + xây dựng chung 1 cột) & không có dòng tổng phần MEP -> mới tạo ô TỔNG PHẦN MEP riêng
    # (3) người dùng chốt 15.12.2026 (alias PKU): form KHÔNG chèn cột cũng trỏ dòng TỔNG CỘNG – không tạo ô riêng;
    #     chỉ sheet hoàn toàn KHÔNG có dòng tổng mới cần ô tổng ở dưới bảng
    if tot:
        # Có dòng TỔNG CỘNG + cột Thành tiền WEC chèn thêm: KHÔNG tạo ô "TỔNG PHẦN MEP" riêng (người dùng chốt 15.12.2026) –
        # INDEX trỏ thẳng ô Thành tiền / Thành tiền WEC của dòng tổng (cột WEC chỉ có công thức ở dòng MEP nên = tổng phần MEP).
        # Form KHÔNG chèn cột (MEP và xây dựng chung 1 cột Thành tiền) vẫn cần ô riêng để tách phần MEP.
        lay.part_cells = None
        LOG["info"].append(f"{ws.title}: chỉ dựng khung {len(rr)} mục MEP (dòng " + ", ".join(f"{a}–{b}" for a, b in rr) + ")")
        return
    row = tot or (ws.max_row + 2)                 # form không chèn cột / không có dòng tổng: vẫn cần ô tổng riêng phần MEP
    W = lay.w
    fw = "+".join(f"SUBTOTAL(9,{lay.amtw}{a}:{lay.amtw}{b})" for a, b in rr)
    fc = "+".join(f"SUBTOTAL(9,{lay.amt}{a}:{lay.amt}{b})" for a, b in rr)
    ws[f"{W['MAT_SEL']}{row}"] = "TỔNG PHẦN MEP – WEC"
    ws[f"{W['LAB_SEL']}{row}"] = "=" + fw
    ws[f"{W['MAT_SRC']}{row}"] = "TỔNG PHẦN MEP – CĐT"
    ws[f"{W['LAB_SRC']}{row}"] = "=" + fc
    for c in (W["MAT_SEL"], W["LAB_SEL"], W["MAT_SRC"], W["LAB_SRC"]):
        ws[f"{c}{row}"].font, ws[f"{c}{row}"].border = FONT_B, BOX_BLACK
    ws[f"{W['LAB_SEL']}{row}"].number_format = ws[f"{W['LAB_SRC']}{row}"].number_format = NUM
    lay.part_cells = (f"{W['LAB_SEL']}{row}", f"{W['LAB_SRC']}{row}")
    LOG["info"].append(f"{ws.title}: chỉ dựng khung {len(rr)} mục MEP (dòng " + ", ".join(f"{a}–{b}" for a, b in rr)
                       + f"); TỔNG PHẦN MEP ở {lay.part_cells[0]} (WEC) / {lay.part_cells[1]} (CĐT)")


def find_total_row(ws, lay, first=None):
    for r in range(ws.max_row, 9, -1):
        v = ws[f"{lay.desc}{r}"].value
        if isinstance(v, str) and is_total_label(v):
            return r
    # Không có chữ TỔNG CỘNG/TOTAL (VD dòng "BILL NO. 5- MEP WORKS" = SUBTOTAL(9,L11:L2481)): dòng tổng bill = dòng có
    # SUBTOTAL/SUM ở cột Thành tiền cộng TỪ ĐẦU BẢNG (dòng bắt đầu ≤ dòng dữ liệu đầu + 3), lấy dòng thấp nhất – chốt 15.12.2026
    if first:
        for r in range(ws.max_row, first, -1):
            v = ws[f"{lay.amt}{r}"].value
            mo = re.search(r"(?:SUBTOTAL\(\s*9\s*,|SUM\()\s*\$?[A-Z]+\$?(\d+)\s*:", str(v or ""), re.I)
            if mo and int(mo.group(1)) <= first + 3 and r - int(mo.group(1)) > 5:
                return r
    return None


def fix_total_wec(ws, lay, first, tot):
    """Dòng TỔNG CỘNG: Thành tiền WEC = SUBTOTAL(9, toàn bộ vùng từ dòng dữ liệu đầu tới trước dòng tổng) – không chép
    vùng cộng lỗi của CĐT. Nếu SUBTOTAL/SUM của CĐT bỏ sót dòng hạng mục: cảnh báo (ô CĐT giữ nguyên) – chốt 14.12.2026."""
    if not tot:
        return
    ws[f"{lay.amtw}{tot}"] = f"=SUBTOTAL(9,{lay.amtw}{first}:{lay.amtw}{tot - 1})"
    style_like(ws[f"{lay.amtw}{tot}"], ws[f"{lay.amt}{tot}"])
    ws[f"{lay.amtw}{tot}"].font = to_blue(ws[f"{lay.amtw}{tot}"].font)
    av = ws[f"{lay.amt}{tot}"].value
    if av in (None, "") and not lay.own_qw:
        # form CĐT để trống ô tổng Thành tiền (alias TLDA): điền SUBTOTAL để INDEX đối soát được (trước đây tạo ô riêng)
        ws[f"{lay.amt}{tot}"] = f"=SUBTOTAL(9,{lay.amt}{first}:{lay.amt}{tot - 1})"
        ws[f"{lay.amt}{tot}"].number_format = ws[f"{lay.amtw}{tot}"].number_format
        return
    mo = re.match(rf"^=\s*(?:SUBTOTAL\(\s*9\s*,|SUM\()\s*\$?{lay.amt}\$?(\d+)\s*:\s*\$?{lay.amt}\$?(\d+)\s*\)\s*$", str(av or ""), re.I)
    if not mo:
        return
    a, b = int(mo.group(1)), int(mo.group(2))
    miss = [r for r in range(first, tot) if not (a <= r <= b) and is_item_row(ws, r, first, lay)]
    if miss:
        show = ", ".join(str(r) for r in miss[:8]) + (f"… (+{len(miss) - 8})" if len(miss) > 8 else "")
        LOG["warn"].append(f"{ws.title}!{lay.amt}{tot}: tổng CĐT {av} BỎ SÓT {len(miss)} dòng hạng mục ({show}) – "
                           f"cột Thành tiền WEC đã cộng đủ; báo CĐT/kiểm tra lại")


TOTAL_EN = re.compile(r"^\s*(GRAND\s+)?TOTAL\s+(OF|FOR|CARRIED|TO)\b|\bTOTAL\b.*\(\s*EXCL")


def is_total_label(v):
    """Dòng TỔNG CỘNG của sheet: "TỔNG CỘNG…" hoặc form tiếng Anh "TOTAL OF … SYSTEM (EXCL. VAT)",
    "GRAND TOTAL…", "TOTAL CARRIED TO SUMMARY" (chốt 14.12.2026). Không nhận "SUBTOTAL"/"Total rate"."""
    up = v.upper()
    return "TỔNG CỘNG" in up or bool(TOTAL_EN.search(up))


# ============================================================ INDEX
def build_index(wb, cfg, detail, lays, totrow, used):
    if "INDEX" in wb.sheetnames:
        del wb["INDEX"]
    ws = wb.create_sheet("INDEX")
    f = cfg["factors"]
    for c, a, b in zip("JKLMNO", ("W Rate", "W-PRELIM", "W - HS", "NTP buy", "WEC buy", "Subc_prelim,NC"),
                       (f["W_RATE"], f["W_PRELIM"], "=J2*K2", f["NTP"], f["WEC"], f["PRE"])):
        ws[f"{c}1"], ws[f"{c}2"] = a, b
        ws[f"{c}1"].font, ws[f"{c}1"].fill = FONT_B, FILL_WORK
        ws[f"{c}2"].font, ws[f"{c}2"].number_format = FONT_IN, "0.000"
    if "HS_TK" in wb.defined_names:                     # bỏ hệ số giá TK (chốt 15.12.2026) – xóa name cũ nếu file đã có
        del wb.defined_names["HS_TK"]
    for nm, ref in (("W_rate", "$L$2"), ("NTP", "$M$2"), ("WEC", "$N$2"), ("PRE", "$O$2")):
        if nm in wb.defined_names:
            del wb.defined_names[nm]
        wb.defined_names[nm] = DefinedName(nm, attr_text=f"INDEX!{ref}")
    ws["A1"] = cfg.get("project_name", "")
    ws["A1"].font = Font(name="Arial", size=12, bold=True)
    ws["A2"] = "BẢNG MÃ VẬT TƯ – HỆ SỐ – TỔNG HỢP GIÁ VỐN / GIÁ BÁN MEP"
    ws["A2"].font = FONT_B
    prev, cur = cfg.get("prev_label", "LẦN NỘP TRƯỚC"), cfg.get("revision_label", "LẦN NỘP NÀY")
    h3 = ["NO", "DESCRIPTION", "CODE", "SYSTEM", "BRAND", prev, "", "", cur, "", "", "SELECT", "MATERIAL SUPPLIER", "CHÊNH LỆCH", "ĐƠN GIÁ", "NOTE"]
    h4 = ["", "", "", "", "", "TOTAL MATERIAL", "TOTAL LABOR", "TOTAL", "TOTAL MATERIAL", "TOTAL LABOR", "TOTAL", "FACTOR", "", "NAY - TRƯỚC", "ĐỒNG/m2", ""]
    for i, (a, b) in enumerate(zip(h3, h4), start=1):
        for r, v in ((3, a), (4, b)):
            c = ws.cell(r, i, v)
            c.font, c.fill, c.border = FONT_B, FILL_HDR, BOX
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.merge_cells("F3:H3")
    ws.merge_cells("I3:K3")

    def sumif(key, r):
        parts = [f"SUMIF('{s}'!${lays[s].w['CODE']}:${lays[s].w['CODE']},$C{r},'{s}'!{lays[s].w[key]}:{lays[s].w[key]})"
                 for s in detail]
        return "=" + "+".join(parts) if parts else "=0"

    def code_row(r, code, desc="", system="", brand="", fac="PRE*NTP", buy=""):
        ws.cell(r, 2, desc)
        ws.cell(r, 3, code)
        ws.cell(r, 4, system)
        ws.cell(r, 5, brand).font = FONT_IN
        ws.cell(r, 6, 0).font = FONT_IN          # giá lần nộp trước: giai đoạn 1 = 0
        ws.cell(r, 7, 0).font = FONT_IN
        ws.cell(r, 8, f"=F{r}+G{r}")
        ws.cell(r, 9, sumif("SUM_MAT", r))
        ws.cell(r, 10, sumif("SUM_LAB", r))
        ws.cell(r, 11, f"=I{r}+J{r}")
        ws.cell(r, 12, 1 if str(fac) == "1" else f"={fac}").font = FONT_IN
        ws.cell(r, 13, buy)
        ws.cell(r, 14, f"=K{r}-H{r}")            # chênh lệch nay - trước
        ws.cell(r, 15, f"=IF($Q$2>0,K{r}/$Q$2,0)")   # đơn giá đồng/m2 (cần nhập diện tích ở Q2)
        if code not in used:
            ws.cell(r, 16, "(chưa dùng)").font = Font(name="Arial", size=9, color="FF808080")

    LEVEL1 = re.compile(r"^[A-H]$")      # file mẫu mới: A..G = nhóm cấp 1 (hệ thống), I/II/III = nhóm cấp 2
    r, groups, known, seq = 5, [], set(), 0      # groups: (row, level) – level 1 = I, II…; level 2 = A, B…
    for it in LIB:
        if it[0] == "G":
            lvl = 1 if LEVEL1.match(str(it[1])) else 2
            ws.cell(r, 1, it[1])
            ws.cell(r, 2, it[2])
            groups.append((r, lvl))
            seq = 0
        else:
            _, code, desc, system, brand, fac, buy = it
            known.add(code)
            code_row(r, code, desc, system, brand, fac, buy)
            ws.cell(r, 1, f'=IF(C{r}<>0,COUNTA($C$5:$C{r}),"")')   # STT sống như file mẫu: đếm liên tục theo mã
        r += 1
    extra = sorted(set(used) - known)
    if extra:
        ws.cell(r, 1, "H")
        ws.cell(r, 2, "MÃ MỚI (chưa có trong thư viện – kiểm tra hệ số)")
        groups.append((r, 1))
        r += 1
        for i, code in enumerate(extra, start=1):
            code_row(r, code)
            ws.cell(r, 1, i)
            r += 1
    last_code = r - 1
    # SUBTOTAL: nhóm cấp 1 (I, II…) lấy tới trước nhóm cấp 1 kế tiếp; nhóm cấp 2 (A, B…) tới trước nhóm bất kỳ kế tiếp
    for i, (g, lvl) in enumerate(groups):
        if lvl == 0:
            continue
        nxt = [gg for gg, ll in groups[i + 1:] if (ll in (0, 1) if lvl == 1 else True)]
        end_r = (nxt[0] - 1) if nxt else last_code
        if end_r > g:
            for col in "FGHIJKNO":
                ws[f"{col}{g}"] = f"=SUBTOTAL(9,{col}{g+1}:{col}{end_r})"
    GROUP_STYLE = {0: FILL_L1, 1: FILL_L1, 2: FILL_L2}
    for g, lvl in groups:
        for col in range(1, 17):
            c = ws.cell(g, col)
            c.fill = GROUP_STYLE[lvl]
            c.font = Font(name="Arial", size=10, bold=True, color=c.font.color if col in (5, 12) and lvl == 0 else None)
    tot = r
    ws.cell(tot, 2, "TỔNG CỘNG MEP (theo mã)").font = FONT_B
    for col in "FGHIJKNO":
        ws[f"{col}{tot}"] = f"=SUBTOTAL(9,{col}5:{col}{tot-1})"
    for col in range(1, 17):
        ws.cell(tot, col).font, ws.cell(tot, col).fill = FONT_B, FILL_TOT
    for rr in range(5, tot + 1):
        for col in "FGHIJKNO":
            ws[f"{col}{rr}"].number_format = NUM_DASH
    # kiểm tra mã trùng trong INDEX (mã trùng => SUMIF cộng đôi)
    codes_seen = [ws.cell(rr, 3).value for rr in range(5, tot) if ws.cell(rr, 3).value]
    dup = sorted({c for c in codes_seen if codes_seen.count(c) > 1})
    if dup:
        LOG["warn"].append(f"INDEX: mã trùng {dup} – SUMIF sẽ cộng đôi, cần loại bản trùng")

    r = tot + 2
    for c, v in ((1, "STT"), (2, "TỔNG HỢP GÓI THẦU MEP"), (3, "THÔNG SỐ"), (4, "TỶ LỆ")):
        ws.cell(r, c, v).font = FONT_B
        ws.cell(r, c).fill = FILL_HDR
    def _ref(s, i):                                    # sheet PART: lấy ô TỔNG PHẦN MEP thay cho dòng tổng sheet
        pc = getattr(lays[s], "part_cells", None)
        if pc:
            return f"'{s}'!{pc[i]}"
        return f"'{s}'!{(lays[s].amtw if i == 0 else lays[s].amt)}{totrow[s]}" if totrow.get(s) else None
    sum_k = "+".join(x for x in (_ref(s, 0) for s in detail) if x) or "0"
    sum_j = "+".join(x for x in (_ref(s, 1) for s in detail) if x) or "0"
    rows = [
        ("1", "Hệ số Wealthcons (W Rate)", "=J2", None),
        ("2", "Chi phí Prelim (VNĐ)", f"=K{tot}*(K2-1)", f"=IFERROR(C{r+2}/C{r+4},0)"),
        ("3", "Giá gốc (= Giá nộp / W Rate)", f"=C{r+4}/J2", None),
        ("4", "Giá nộp thầu MEP – theo KL WEC", f"=K{tot}", None),
        ("5", "Lợi nhuận gộp (4 - 3)", f"=C{r+4}-C{r+3}", None),
        ("6", "% Lợi nhuận gộp (5 / 4)", f"=IFERROR(C{r+5}/C{r+4},0)", None),
        ("7", "% Head Office", cfg.get("head_office", 0.025), None),
        ("8", "% Lợi nhuận thuần (6 - 7)", f"=C{r+6}-C{r+7}", None),
        ("", "KIỂM TRA ĐỐI SOÁT", None, None),
        ("9", "Tổng Thành tiền WEC các Bill MEP", "=" + sum_k, None),
        ("10", "Chênh lệch (Tổng theo mã − Tổng Bill) – phải ≈ 0", f"=K{tot}-C{r+10}", None),
        ("11", "Tổng Thành tiền theo KL CĐT", "=" + sum_j, None),
        ("12", "Chênh lệch KL WEC so với KL CĐT", f"=C{r+10}-C{r+12}", f"=IFERROR(C{r+13}/C{r+12},0)"),
    ]
    if cfg.get("gfa_m2"):
        rows += [("13", "Diện tích sàn xây dựng (m²)", cfg["gfa_m2"], None),
                 ("14", "Suất đầu tư MEP / m² (KL WEC)", f"=IFERROR(C{r+10}/C{r+14},0)", None)]
    for i, (a, b, c, d) in enumerate(rows, start=1):
        ws.cell(r + i, 1, a)
        ws.cell(r + i, 2, b)
        if c is not None:
            ws.cell(r + i, 3, c).number_format = "0.00%" if b.startswith("%") else NUM
        if d is not None:
            ws.cell(r + i, 4, d).number_format = "0.00%"
        if not a:
            ws.cell(r + i, 2).font = FONT_B
    ws.cell(r + 1, 3).number_format = "0.000"
    last_row = r + len(rows)
    for row in ws.iter_rows(min_row=3, max_row=last_row, max_col=16):
        for c in row:
            if c.row >= 5 and c.row != r:
                b = c.font.b
                c.font = Font(name="Arial", size=10, bold=b, color=c.font.color)
            if c.row <= tot or (r <= c.row <= last_row and c.column <= 4):
                c.border = BOX
    ws["Q1"], ws["Q2"] = "GFA (m2)", cfg.get("gfa_m2") or None
    ws["Q1"].font, ws["Q1"].fill = FONT_B, FILL_WORK
    ws["Q2"].font = FONT_IN
    if cfg.get("index_tracker", False):          # bảng theo dõi tiến độ theo mã (như file mẫu): R..AB
        trk = [("R", "SCOPE OF WORK", ""), ("S", "TCQ 01", "DD/MM/YY"), ("T", "TCQ 02", "DD/MM/YY"),
               ("U", "WORK COMPLETION PROGRESS CHECK LIST", "DESIGN"), ("V", "", "SEPARATE THE FILE"),
               ("W", "", "SEND FILES"), ("X", "", "QTY"), ("Y", "", "DATA"), ("Z", "", "ENTER PRICE"),
               ("AA", "ANALYSIS", ""), ("AB", "NOTE", "")]
        for col, a_, b_ in trk:
            for rr, v in ((3, a_), (4, b_)):
                c = ws[f"{col}{rr}"]
                c.value = v or None
                c.font, c.fill, c.border = FONT_B, FILL_HDR, BOX
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[col].width = 14
        ws.merge_cells("U3:Z3")
        for rr in range(5, tot):
            for col, _, _ in trk:
                ws[f"{col}{rr}"].border = BOX
    ws.print_area = f"A1:P{last_row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "3:4"
    for col, wdt in zip("ABCDEFGHIJKLMNOP", (6, 46, 16, 9, 14, 16, 16, 16, 16, 16, 16, 9, 14, 16, 14, 18)):
        ws.column_dimensions[col].width = wdt
    set_freeze(ws, "C5")

    # ---- cột LẦN NỘP TRƯỚC (F:H) + CHÊNH LỆCH (N): luôn tạo sẵn để dùng cho các lần nộp sau.
    from openpyxl.comments import Comment
    note = ("CỘT LẦN NỘP TRƯỚC: dùng khi nộp lại / điều chỉnh giá (R2, R3...).\n"
            "Cách dùng: copy cột I:J (Vật tư, Nhân công) của lần nộp trước -> Paste VALUES vào F:G.\n"
            "Cột CHÊNH LỆCH (N) sẽ tự hiện số tăng/giảm theo từng mã cho ban lãnh đạo xem.\n"
            "Nộp giai đoạn 1: để toàn bộ = 0. Nộp giai đoạn 2: dán giá của lần nộp này vào, giá mới cập nhật sau.")
    ws["F3"].comment = Comment(note, "WEC")
    ws["N3"].comment = Comment(note, "WEC")
    if not cfg.get("show_prev", False):
        ws.column_dimensions.group("F", "H", hidden=True, outline_level=1)
        ws.column_dimensions.group("N", "N", hidden=True, outline_level=1)
        LOG["info"].append("INDEX: cột LẦN NỘP TRƯỚC & CHÊNH LỆCH đã thu gọn (chưa có số liệu lần trước)")


# ============================================================ sheet tổng hợp
def find_summary_cols(ws):
    """Tìm (cột THÀNH TIỀN, cột GHI CHÚ, dòng tiêu đề) của sheet tổng hợp CĐT."""
    amt_col = note_col = hdr_row = None
    for r in range(1, 12):
        for c in range(1, 12):
            v = ws.cell(r, c).value
            t = norm_txt(v) if isinstance(v, str) else ""
            # "THÀNH TIỀN" hoặc form tiếng Anh "Amount / Tổng cộng (VND)" – chốt 15.12.2026
            if t and (t.startswith("thanh tien") or t.startswith("amount")) and not amt_col:
                amt_col, hdr_row = c, r
            if t and (t.startswith("ghi chu") or t.startswith("remark")):
                note_col = c
        if amt_col:
            break
    return amt_col, note_col, hdr_row


def add_wec_to_summaries(wb, detail, lays, summary_sheets, totrow):
    """Cột 'THÀNH TIỀN WEC' nằm NGAY SAU cột THÀNH TIỀN, TRƯỚC cột GHI CHÚ (cột đã được chèn sẵn trong main)."""
    ref_re = re.compile(r"^=\s*\+?\s*(?:'((?:[^']|'')+)'|([^'!+]+))!\$?([A-Z]+)\$?(\d+)\s*$")   # cho phép "=+'B5 MEP'!L2482"
    wcols, pending = {}, []
    for sname in summary_sheets:
        ws = wb[sname]
        amt_col, note_col, hdr_row = find_summary_cols(ws)
        if not amt_col:
            LOG["warn"].append(f"{sname}: không tìm thấy cột THÀNH TIỀN – bỏ qua")
            continue
        wcol = amt_col + 1
        wcols[sname] = wcol
        fit_page_width(ws)
        h = ws.cell(hdr_row, wcol, "THÀNH TIỀN WEC\n(MEP)")
        style_like(h, ws.cell(hdr_row, amt_col))        # cùng fill/viền/căn lề với ô tiêu đề THÀNH TIỀN
        ws.column_dimensions[L(wcol)].width = 20
        for r in range(hdr_row + 1, ws.max_row + 1):
            style_like(ws.cell(r, wcol), ws.cell(r, amt_col), fmt=NUM)
        # tiêu đề THÀNH TIỀN của CĐT gộp nhiều hàng (VD C9:C10) -> tiêu đề WEC gộp y như vậy, nếu không hàng dưới
        # bị trắng, mất nền/viền (lỗi 15.12.2026, Summary form MIS)
        for m in list(ws.merged_cells.ranges):
            if m.min_col == m.max_col == amt_col and m.min_row == hdr_row and m.max_row > hdr_row:
                try:
                    ws.merge_cells(start_row=hdr_row, start_column=wcol, end_row=m.max_row, end_column=wcol)
                except Exception:
                    pass
                break
        for r in range(hdr_row + 1, ws.max_row + 1):
            v = ws.cell(r, amt_col).value
            if not isinstance(v, str) or not v.startswith("="):
                continue
            mo = ref_re.match(v)
            sn = ((mo.group(1) or mo.group(2)).replace("''", "'")) if mo else None
            if sn in detail:
                # dòng trỏ tới sheet MEP: ô WEC LUÔN lấy dòng TỔNG CỘNG của sheet đó (cột Thành tiền WEC), kể cả khi ô THÀNH TIỀN của CĐT trỏ lệch cột/dòng
                tr = totrow.get(sn) or int(mo.group(4))
                pc = getattr(lays[sn], "part_cells", None)
                ws.cell(r, wcol, f"='{sn}'!{pc[0]}" if pc else f"='{sn}'!{lays[sn].amtw}{tr}")
                if mo.group(3) != lays[sn].amt or int(mo.group(4)) != tr:
                    LOG["warn"].append(f"{sname}!{L(amt_col)}{r}: CĐT trỏ {v} (lệch cột/dòng so với dòng TỔNG CỘNG của '{sn}') – cột WEC đã trỏ đúng, ô CĐT giữ nguyên")
            elif v.upper().startswith(("=SUBTOTAL", "=SUM(")):
                ws.cell(r, wcol, re.sub(rf"(?<![A-Z$])(\$?){L(amt_col)}(\$?\d+)", rf"\g<1>{L(wcol)}\g<2>", v))
            elif sn in summary_sheets:
                pending.append((ws, r, wcol, sn, mo.group(4)))
                continue
            else:
                continue
            style_like(ws.cell(r, wcol), ws.cell(r, amt_col), fmt=NUM)
    for ws, r, wcol, sn, row in pending:
        if sn in wcols:
            ws.cell(r, wcol, f"='{sn}'!{L(wcols[sn])}{row}")
            style_like(ws.cell(r, wcol), ws.cell(r, wcol - 1), fmt=NUM)
    # toàn bộ cột THÀNH TIỀN WEC (tiêu đề + dữ liệu + dòng tổng) = CHỮ XANH DƯƠNG, giữ nguyên đậm/nghiêng
    for sname, wcol in wcols.items():
        ws = wb[sname]
        _, _, hdr_row = find_summary_cols(ws)
        for r in range(hdr_row, ws.max_row + 1):
            c = ws.cell(r, wcol)
            c.font = to_blue(c.font)



# ============================================================ sheet RATE (bảng giá chung)
def build_rate_sheet(wb, cfg):
    """RATE = bảng giá dùng chung. Mỗi MÔ TẢ duy nhất 1 dòng; nhập giá 1 lần, mọi dòng BILL cùng mô tả (hoặc cùng khóa giá) tự lấy.
    Cột: A No · B Mô tả · C ĐVT · D Số dòng · E Remark · F CODE 1 (mã INDEX) · G CODE 2 (khóa) · H CODE 3 ·
    I =F&G&H (KHÓA GIÁ) · J,K ĐƠN GIÁ CHỌN (VT, NC) · L..P báo giá NCC1-5 (VT) · Q..V NTP1-3 (VT,NC) · W = hệ (E/ELV/P/MVAC/F/EQ) · X = LEFT(TRIM(B),200)&"|"&W (khóa tra cứu, ẩn)."""
    name = RATE_REG["name"]
    ws = wb.create_sheet(name)
    ws["J1"], ws["K1"], ws["L1"] = "Sub buy", "WEC buy", "Subc_prelim"
    ws["J2"], ws["K2"], ws["L2"] = "=NTP", "=WEC", "=PRE"
    for c in ("J1", "K1", "L1", "J2", "K2", "L2"):
        ws[c].font, ws[c].border = FONT_B, BOX_BLACK
        ws[c].alignment = Alignment(horizontal="center")
    heads = {"A": "No", "B": "Description", "C": "UNIT", "D": "Số dòng", "E": "Remark", "F": "CODE 1", "G": "CODE 2",
             "H": "CODE 3", "I": "CODE VLOOKUP", "J": "ĐƠN GIÁ CHỌN", "L": "BÁO GIÁ NCC", "Q": "NTP1", "S": "NTP2", "U": "NTP3",
             "W": "HỆ", "X": "KEY (tra cứu)"}
    subs = {"J": "VẬT TƯ", "K": "NHÂN CÔNG", "L": "NCC1", "M": "NCC2", "N": "NCC3", "O": "NCC4", "P": "NCC5",
            "Q": "VẬT TƯ", "R": "NHÂN CÔNG", "S": "VẬT TƯ", "T": "NHÂN CÔNG", "U": "VẬT TƯ", "V": "NHÂN CÔNG"}
    for col in [L(i) for i in range(1, 25)]:
        for r, v in ((4, heads.get(col)), (5, subs.get(col))):
            c = ws[f"{col}{r}"]
            c.value = v
            c.font, c.fill, c.border = FONT_B, FILL_HDR, BOX
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    first = 6
    rows = RATE_REG["rows"]
    last = first + len(rows) - 1
    for i, e in enumerate(rows):
        r = first + i
        ws[f"A{r}"] = i + 1
        ws[f"B{r}"] = e["desc"]
        ws[f"C{r}"] = e["unit"]
        ws[f"D{r}"] = e["n"]
        if len(e["codes"] - {None}) > 1:
            ws[f"E{r}"] = "CẢNH BÁO: cùng mô tả nhưng khác mã/hệ – kiểm tra Code 1"
            LOG["warn"].append(f"RATE!B{r}: mô tả trùng giữa các hệ với mã khác nhau {sorted(map(str, e['codes']))}")
        if len(e["units"]) > 1:
            ws[f"E{r}"] = (ws[f"E{r}"].value or "") + " | CẢNH BÁO: khác ĐVT " + "/".join(sorted(e["units"]))
        ws[f"F{r}"] = e["code"]
        ws[f"G{r}"] = f"M{i+1:05d}"                    # khóa mặc định: duy nhất cho từng dòng; muốn GỘP giá -> gõ cùng khóa
        ws[f"I{r}"] = f"=F{r}&G{r}&H{r}"
        ws[f"W{r}"] = e["sys"]
        ws[f"X{r}"] = f'=LEFT(TRIM(B{r}),200)&"|"&W{r}'
        for col in "FGH":
            ws[f"{col}{r}"].font = FONT_IN
        for col in "JK":
            ws[f"{col}{r}"].font, ws[f"{col}{r}"].number_format = FONT_IN, NUM
        for col in "LMNOPQRSTUV":
            ws[f"{col}{r}"].font, ws[f"{col}{r}"].number_format = FONT_PRICE, NUM
            ws[f"{col}{r}"].alignment = ALIGN_R
        for col in "JK":
            ws[f"{col}{r}"].alignment = ALIGN_R
        ws[f"B{r}"].alignment = Alignment(wrap_text=False, vertical="top")
        for col in "ABCDEFGHIJKLMNOPQRSTUVWX":
            ws[f"{col}{r}"].border = BOX_BLACK
    for col, w_ in zip("ABCDEFGHIJKLMNOPQRSTUVWX", (6, 60, 9, 8, 22, 11, 12, 12, 20, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 7, 14)):
        ws.column_dimensions[col].width = w_
    ws.column_dimensions["X"].hidden = True
    set_freeze(ws, "C6")
    ws.auto_filter.ref = f"A5:V{last}"
    # CF: F trống/không có trong INDEX = hồng; khóa trùng (giá lấy từ dòng đầu của khóa) = xám; có báo giá mà chưa chọn = hồng
    ws.conditional_formatting.add(f"F{first}:F{last}", FormulaRule(
        formula=[f'OR(F{first}="",ISNA(MATCH(F{first},INDEX!$C$5:$C$400,0)))'], fill=FILL_NOCODE))
    ws.conditional_formatting.add(f"J{first}:K{last}", FormulaRule(
        formula=[f'COUNTIF($I${first}:$I{first},$I{first})>1'], fill=PatternFill("solid", fgColor="FFD9D9D9")))
    ws.conditional_formatting.add(f"J{first}:J{last}", FormulaRule(
        formula=[f'AND(J{first}="",COUNTIF($L{first}:$Q{first},">0")+COUNTIF($S{first},">0")+COUNTIF($U{first},">0")>0)'], fill=FILL_NOCODE))
    ws.conditional_formatting.add(f"K{first}:K{last}", FormulaRule(
        formula=[f'AND(K{first}="",COUNTIF($R{first},">0")+COUNTIF($T{first},">0")+COUNTIF($V{first},">0")>0)'], fill=FILL_NOCODE))
    ws.print_area = f"A1:V{last}"
    LOG["info"].append(f"RATE: {len(rows)} dòng mô tả duy nhất (từ {sum(e['n'] for e in rows)} dòng BILL)")

# ============================================================ an toàn khi ghi vào Excel
# Hàm Excel đời mới phải lưu kèm tiền tố "_xlfn." trong file xlsx. File xuất từ Google Sheets (VD dự án thứ ba, alias TGI)
# lưu "CONCAT(" trơn: Excel MỞ file thì bỏ qua được, nhưng lệnh add-in chèn sheet (insertWorksheetsFromBase64) báo
# "internal error" và LibreOffice/Excel tính ra #NAME?. Chốt 15.12.2026: luôn thêm tiền tố trước khi lưu.
XLFN = ("CONCAT", "TEXTJOIN", "IFS", "MAXIFS", "MINIFS", "SWITCH", "XLOOKUP", "XMATCH", "IFNA", "XOR", "DAYS", "ISOWEEKNUM",
        "CEILING.MATH", "FLOOR.MATH", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "PERCENTILE.INC", "PERCENTILE.EXC",
        "QUARTILE.INC", "QUARTILE.EXC", "RANK.EQ", "RANK.AVG", "MODE.SNGL", "AGGREGATE", "NUMBERVALUE", "FORMULATEXT",
        "SHEET", "SHEETS", "UNICHAR", "UNICODE", "CONFIDENCE.NORM", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV")
XLFN_DYN = ("FILTER", "UNIQUE", "SORT", "SORTBY", "SEQUENCE", "RANDARRAY", "LET", "LAMBDA")   # mảng động: _xlfn._xlws. / _xlfn.
# "_xludf." = Excel đã coi hàm là hàm người dùng KHÔNG tồn tại (gặp 15.12.2026: file Google Sheets mở trong Excel rồi
# "Dùng file đang mở" -> Excel trả về '_xludf.CONCAT(' -> #NAME?). Hàm thật có trong danh sách -> đổi về '_xlfn.'.
_XLFN_RX = re.compile(r'("[^"]*")|(?:(?<![\w.])_xludf\.|(?<![\w.]))(' + "|".join(re.escape(f) for f in sorted(XLFN + XLFN_DYN, key=len, reverse=True))
                      + r')\(', re.I)


def add_xlfn(f):
    """Thêm '_xlfn.' cho hàm đời mới còn thiếu (bỏ qua chuỗi trong ngoặc kép và hàm đã có tiền tố)."""
    def rep(m):
        if m.group(1):
            return m.group(1)
        nm = m.group(2).upper()
        pre = "_xlfn._xlws." if nm in ("FILTER", "SORT") else "_xlfn."
        return f"{pre}{nm}("
    return _XLFN_RX.sub(rep, f)


def excel_safe(wb):
    """Làm sạch những thứ Excel chấp nhận khi MỞ file nhưng làm lệnh chèn sheet của add-in thất bại."""
    n_fn = n_cf = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    nv = add_xlfn(v)
                    if nv != v:
                        c.value, n_fn = nv, n_fn + 1
        # định dạng có điều kiện có công thức hỏng (#REF!) – không bao giờ chạy đúng, bỏ để Excel không từ chối
        from openpyxl.formatting.formatting import ConditionalFormattingList
        old, new, dropped = ws.conditional_formatting, ConditionalFormattingList(), 0
        for rng in old:
            for rule in rng.rules:
                if any("#REF!" in str(x) for x in (rule.formula or [])):
                    dropped += 1
                else:
                    new.add(str(rng.sqref), rule)
        if dropped:
            ws.conditional_formatting, n_cf = new, n_cf + dropped
    if n_fn:
        LOG["info"].append(f"Thêm tiền tố _xlfn. cho {n_fn} công thức dùng hàm Excel đời mới (CONCAT, TEXTJOIN…) – file xuất từ Google Sheets")
    if n_cf:
        LOG["info"].append(f"Bỏ {n_cf} quy tắc định dạng có điều kiện có công thức hỏng (#REF!)")


# ============================================================ main
def main(cfg_path):
    """cfg_path: đường dẫn cfg.json HOẶC dict cấu hình (Add-in gọi trực tiếp). Trả về báo cáo (dict) và ghi <output>_log.json."""
    cfg = cfg_path if isinstance(cfg_path, dict) else json.load(open(cfg_path, encoding="utf-8"))
    for k in list(LOG):
        LOG[k].clear()
    wb = openpyxl.load_workbook(cfg["input"])
    names = wb.sheetnames
    detail = {s: v for s, v in cfg["mep_sheets"].items() if s in names}
    miss = [s for s in cfg["mep_sheets"] if s not in names]
    if miss:
        LOG["warn"].append(f"Không tìm thấy sheet: {miss}")
    deleted = {s for s in cfg.get("delete_sheets", []) if s in names}
    for s in deleted & set(detail):
        del detail[s]
    lay_cfg = cfg["layout"]
    cols = {**DEFAULT_COLS, **lay_cfg.get("cols", {})}
    glob_first, glob_hdr = lay_cfg.get("first_data_row", 10), lay_cfg.get("header_row", 7)
    # BỐ CỤC CỘT THEO TỪNG SHEET (sheet_cols / sheet_first / sheet_header): mỗi sheet dùng đúng cột KL / THÀNH TIỀN của chính nó.
    # Sheet thiếu cột Vật tư/Nhân công/Tổng (VD Bill chỉ có Đơn giá/Thành tiền) KHÔNG dựng được khung: giữ nguyên và báo.
    s_cols, s_first, s_hdr = lay_cfg.get("sheet_cols") or {}, lay_cfg.get("sheet_first") or {}, lay_cfg.get("sheet_header") or {}
    SC = {}
    for s in list(detail):
        c_ = {**cols, **(s_cols.get(s) or {})}
        for k_ in ("qtyw", "trans", "desc2"):
            if s in s_cols and k_ not in s_cols[s]:
                c_.pop(k_, None)
        if s in s_cols and not all(k in s_cols[s] for k in ("qty", "mat", "lab", "tot", "amt")):
            LOG["warn"].append(f"{s}: bố cục cột khác chuẩn (thiếu cột Vật tư/Nhân công/Tổng) -> KHÔNG dựng khung sheet này, giữ nguyên")
            del detail[s]
            continue
        i_ = [] if c_.get("qtyw") else [CI(c_["qty"]) + 1, CI(c_["amt"]) + 1]   # có sẵn KL nhà thầu: không chèn cột
        SC[s] = (c_, i_, col_map_factory(i_))

    if cfg.get("rate_sheet", True):
        RATE_REG["name"] = "RATE" if "RATE" not in wb.sheetnames else "RATE_WEC"
        RATE_REG["rows"].clear()
        RATE_REG["idx"].clear()
    clean_names(wb, cfg.get("clean_names", "broken"))
    maps = {s: SC[s][2] for s in detail}
    sum_ins = {}
    for sname in cfg.get("summary_sheets", []):
        if sname in wb.sheetnames and sname not in deleted and sname not in detail:
            ac, _, _ = find_summary_cols(wb[sname])
            if ac:
                sum_ins[sname] = ac + 1
                maps[sname] = col_map_factory([ac + 1])
    n = 0
    for ws in wb.worksheets:
        if ws.title in deleted:
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    nf, hit = remap_formula(c.value, ws.title, maps, deleted)
                    if hit:
                        LOG["deleted_ref"].append(f"{ws.title}!{c.coordinate}: {c.value[:60]} -> để trống")
                        c.value = None
                    elif nf != c.value:
                        c.value, n = nf, n + 1
    LOG["info"].append(f"Cập nhật {n} công thức do chèn cột")
    for s in deleted:
        del wb[s]
    if deleted:
        LOG["info"].append(f"Đã xóa {len(deleted)} sheet: {sorted(deleted)}")

    for sname, ic in sum_ins.items():       # chèn cột THÀNH TIỀN WEC ngay sau THÀNH TIỀN (trước GHI CHÚ)
        insert_columns(wb[sname], maps[sname], {ic: ic - 1})
    # vùng làm việc đặt CÙNG một vị trí cho mọi sheet MEP: CÁCH FORM ĐÚNG 1 CỘT (đệm) -> form A:L thì bắt đầu cột N.
    # Ghi chú CĐT ngoài form: giữ tại chỗ (dời theo cột), chỉ dời ra sau vùng làm việc khi trùng vùng điền giá (place_stray).
    start = max([SC[s][2](CI(SC[s][0]["note"])) + 2 for s in detail] or [14])
    LOG["info"].append(f"Vùng làm việc bắt đầu từ cột {L(start)}")
    lays, totrow, stats, used = {}, {}, {}, Counter()
    for s, sysc in detail.items():
        ws = wb[s]
        cols_s, ins_s, m_s = SC[s]
        lay_cfg["first_data_row"], lay_cfg["header_row"] = s_first.get(s, glob_first), s_hdr.get(s, glob_hdr)
        stray = collect_stray(ws, cols_s, lay_cfg["first_data_row"])
        if ins_s:
            insert_columns(ws, m_s, {ins_s[0]: ins_s[0] - 1, m_s(ins_s[1]) - 1: CI(cols_s["amt"])})
        else:
            LOG["info"].append(f"{s}: form có sẵn cột KL nhà thầu ({cols_s['qtyw']}) -> dùng làm KL WEC, không chèn cột; Thành tiền WEC = cột {cols_s['amt']}")
        lay = Lay(cols_s, m_s, None, start, rate=cfg.get("rate_sheet", True))
        lays[s] = lay
        st = {"items": 0, "coded": 0, "nocode": 0, "noqty": 0, "codes": Counter()}
        build_detail_sheet(ws, sysc, cfg, st, lay)
        fit_page_width(ws)
        place_stray(ws, lay, stray, lay_cfg["header_row"], m_s)
        set_freeze(ws, f"A{max(lay_cfg['first_data_row'], header_bottom(ws, lay_cfg['header_row']) + 1)}")   # khóa dòng tiêu đề (hàng 1..9); bỏ freeze lệch của form CĐT
        totrow[s] = find_total_row(ws, lay, lay_cfg["first_data_row"])
        fix_total_wec(ws, lay, lay_cfg["first_data_row"], totrow[s])
        part_total(ws, lay, totrow[s])
        set_print_view(ws, lay, totrow[s])
        border_all(ws, lay, cfg, totrow[s])
        if not totrow[s]:
            LOG["warn"].append(f"{s}: không tìm thấy dòng TỔNG CỘNG")
        used.update(st["codes"])
        stats[s] = st
    lay_cfg["first_data_row"], lay_cfg["header_row"] = glob_first, glob_hdr

    if cfg.get("rate_sheet", True):
        build_rate_sheet(wb, cfg)
    build_index(wb, cfg, list(detail), lays, totrow, used)
    add_wec_to_summaries(wb, set(detail), lays,
                         [s for s in cfg.get("summary_sheets", []) if s in wb.sheetnames and s not in detail], totrow)
    idx = wb["INDEX"]
    wb._sheets.remove(idx)
    if cfg.get("index_position", "end") == "front":      # mặc định "end": INDEX rồi RATE nằm CUỐI workbook (sau các BILL)
        wb._sheets.insert(min(1, len(wb._sheets)), idx)
    else:
        wb._sheets.append(idx)
    if cfg.get("rate_sheet", True):
        rt = wb[RATE_REG["name"]]
        wb._sheets.remove(rt)
        if cfg.get("index_position", "end") == "front":
            wb._sheets.insert(min(2, len(wb._sheets)), rt)
        else:
            wb._sheets.append(rt)
    wb.active = 0
    for w_ in wb.worksheets:
        w_.sheet_view.tabSelected = w_ is wb.worksheets[0]
    wb.calculation.fullCalcOnLoad = True
    excel_safe(wb)
    wb.save(cfg["output"])

    tot = Counter()
    for st in stats.values():
        for k in ("items", "coded", "nocode", "noqty"):
            tot[k] += st[k]
    rep = {"sheets": {s: {k: (dict(v) if isinstance(v, Counter) else v) for k, v in st.items()} for s, st in stats.items()},
           "total": dict(tot), "workspace_start": L(start), "total_rows": totrow,
           "log": {k: list(v) for k, v in LOG.items()},
           "sheet_order": list(wb.sheetnames),           # add-in: chèn lại TỪNG sheet khi chèn cả file một lần thất bại
           # defined name cấp workbook của file kết quả – add-in dùng khi "ghi khung vào file đang mở"
           # (insertWorksheetsFromBase64 chỉ chép sheet, không chép name cấp workbook)
           "names": [[n, d.attr_text] for n, d in wb.defined_names.items()
                     if d.attr_text and "#REF" not in d.attr_text and "[" not in d.attr_text
                     and not n.startswith("_xl")]}          # _xlfn.IFERROR… = name hệ thống rác (Google Sheets) – không chép
    with open(os.path.splitext(cfg["output"])[0] + "_log.json", "w", encoding="utf-8") as fh:
        json.dump(rep, fh, ensure_ascii=False, indent=1)
    print(json.dumps({"tong": dict(tot), "so_sheet_MEP": len(detail), "canh_bao": len(LOG["warn"]),
                      "bo_sung_cong_thuc": len(LOG["fix"]), "tham_chieu_sheet_xoa": len(LOG["deleted_ref"]),
                      "info": LOG["info"]}, ensure_ascii=False, indent=2))
    return rep


if __name__ == "__main__":
    main(sys.argv[1])
