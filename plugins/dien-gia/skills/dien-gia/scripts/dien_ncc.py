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
  4. Giá ghi dạng CÔNG THỨC số gốc "=25000" (nhân PRELIM: "=25000*1.05"), định dạng #,##0 – không ROUND/MAX, không nội suy
     (Phần G). Nhãn "HÃNG-dd.mm" (>=2 NCC cùng hãng: "NCC/HÃNG-dd.mm"; chiết khấu người dùng nêu: đuôi "(2%)"; hậu tố "(VE)")
     ở hàng trống ngay trên dòng giá (dòng giá liền nhau: hàng trống/tiêu đề trên cả cụm), không chèn hàng; Arial 10, xanh
     dương 0000FF, đậm, căn phải; không ghi đè nhãn cũ. Hãng khác hãng của nhãn -> ghi chú ở ô giá.
  5. Không tìm thấy -> để trống, liệt kê (dòng BOQ chưa khớp không liệt kê hết; liệt kê dòng BÁO GIÁ chưa dùng).
Bổ sung 16.12.2026 theo skill điền giá gốc của người dùng (chat Claude) (dien_gia_core / dien_gia_excel):
  6. Báo giá PDF có chữ: tách SL / đơn giá / thành tiền ở cuối dòng sao cho SL x đơn giá = thành tiền (vá lỗi PDF tách chữ số
     đầu "1 26.500.000"). PDF scan: báo lại, không đoán.
  7. Đối chiếu: SL x đơn giá = thành tiền từng dòng, tổng các dòng = dòng "Tổng cộng" của báo giá. Không khớp -> mọi ô về
     "cần xem". Khớp thêm theo mã thiết bị (WP-01, AHU-1/2), lưu lượng/cột áp bơm (Q m3/h – l/s, H m), số lượng (phân xử).
  8. Phụ phí (vận chuyển, bốc xếp…): HỎI trước; chưa trả lời -> ghi giá gốc; chọn PRELIM -> nhân hệ số
     round(1 + phụ phí / tổng hàng đã khớp, 2). Báo giá cập nhật của NCC đã có cột -> ghi đè đúng cột cũ.
"""
import json
import os
import re
import functools
import sys
from collections import Counter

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

VERSION = "1.3.0"
BLUE = "0000FF"
NUMFMT = "#,##0"

# ------------------------------------------------------------------ chuẩn hóa chữ
_PHRASE = [  # cụm Việt/Anh -> 1 token chung (sau norm: không dấu, chữ thường)
    (r"\bgrilles?\b|\bmieng gio\b", " grill "), (r"\blouvers?\b|\bcua lay gio\b|\bcua thai gio\b", " louver "),
    (r"\bdampers?\b|\bvan gio\b", " damper "),
    (r"\bmot chieu\b|\b1 chieu\b|\bcheck valve\b|\bnon.?return\b", " motchieu "),
    (r"\bcong tac\b|\bswitch(es)?\b", " congtac "), (r"\bo cam\b|\bsocket(s)?\b|\boutlet(s)?\b", " ocam "),
    (r"\bdau phun\b|\bsprinkler(s)?\b", " dauphun "), (r"\bong gio\b|\bduct(work)?s?\b", " onggio "),
    (r"\bmieng gio\b|\bgrille(s)?\b|\bdiffuser(s)?\b", " mienggio "), (r"\bvan gio\b|\bdamper(s)?\b", " vangio "),
    (r"\bbuom\b|\bbutterfly\b", " buom "), (r"\bvan cong\b|\bgate valves?\b", " van vancong "), (r"\bvan bi\b|\bball valves?\b", " van vanbi "),
    (r"\by loc\b|\bloc y\b|\bstrainer\b|\by.?strainer\b", " yloc "), (r"\bthang cap\b|\bcable ladder\b", " thangcap "),
    (r"\bmang cap\b|\bcable tray\b", " mangcap "), (r"\bmay bom\b|\bpump(s)?\b", " bom "), (r"\bfan(s)?\b", " quat "),
    (r"\bpipe(s)?\b|\btube(s)?\b", " ong "), (r"\bvalve(s)?\b", " van "), (r"\bcable(s)?\b|\bwire(s)?\b", " cap "),
    (r"\blight(s|ing)?\b|\blamp(s)?\b|\bluminaire(s)?\b", " den "), (r"\belbow(s)?\b", " co "), (r"\btee(s)?\b", " te "),
    (r"\breducer(s)?\b", " con "), (r"\bconduit(s)?\b", " ongluon "), (r"\bong luon\b|\bong dien\b", " ongluon "),
    (r"\bmay bien ap\b|\btransfo?r?m?ers?\b|\btransfromers?\b|\bmba\b", " mba "),
    (r"\bthep\b|\bsteel\b", " thep "), (r"\bgang\b|\bcast iron\b|\bductile\b", " gang "), (r"\binox\b|\bstainless\b", " inox "),
    (r"\bupvc\b|\bu-pvc\b", " upvc "), (r"\bma kem\b|\bgalvani[sz]ed\b|\bgi\b", " makem "),
    (r"\bcung cap\b|\blap dat\b|\bsupply\b|\binstall(ation)?\b", " "),
]
_PHRASE_MEP = [  # (17.12.2026, người dùng duyệt) cụm Việt/Anh theo hệ – đặt TRƯỚC _PHRASE cũ: cụm cụ thể trước cụm chung
    # --- PCCC ---
    (r"\bvan bao dong\b|\bvan bao uot\b|\b(wet )?alarm (check )?valves?\b", " van baodong "),
    (r"\bcong tac dong chay\b|\bflow switch(es)?\b", " ctdongchay "),
    (r"\bcong tac giam sat( van)?\b|\b(supervisory|tamper) switch(es)?\b", " ctgiamsat "),
    (r"\bdau bao khoi\b|\bsmoke detectors?\b", " baokhoi "), (r"\bdau bao nhiet\b|\bheat detectors?\b", " baonhiet "),
    (r"\bnut (an|nhan) bao chay\b|\bmanual call points?\b|\bbreak glass( units?)?\b", " nutbaochay "),
    (r"\bchuong bao chay\b|\b(fire )?alarm bells?\b", " chuongbaochay "),
    (r"\bcoi (kem )?den\b|\b(horn|sounder) strobes?\b", " coiden "),
    (r"\b(tu )?trung tam bao chay\b|\bfire alarm control panels?\b|\bfacp\b", " trungtambaochay "),
    (r"\bhuong len\b|\bupright\b", " huonglen "), (r"\b(huong|quay) xuong\b|\bpend[ae]nt\b", " huongxuong "),
    (r"\bside ?wall\b|\bgan tuong\b", " gantuong "),
    (r"\bbom bu ap\b|\bbu ap\b|\bjockey( pumps?)?\b", " bom buap "),
    (r"\bdong co diesel\b|\bdiesel( engine)?( driven)?\b", " diesel "),
    (r"\bdong co dien\b|\belectric(al)?( motor)?( driven)?\b", " dien "),
    (r"\bbinh bot\b|\b(abc |dry )?(chemical |)powder\b|\bdry chemical\b", " binh bot "),
    (r"\bbinh khi co2\b|\bbinh co2\b|\bco2\b", " binh khico "), (r"\bextinguishers?\b|\bbinh chua chay\b", " binh "),
    (r"\b(cuon voi|voi cuon)\b|\bhose reels?\b", " cuonvoi "),
    (r"\b(tu|hop) chua chay\b|\bfire hose cabinets?\b|\bfhc\b", " tupccc "),
    (r"\bhong tiep nuoc\b|\bfire department connections?\b|\bfdc\b|\bsiamese( connections?)?\b", " hongtiepnuoc "),
    (r"\btru (cuu hoa|chua chay)\b|\b(pillar |fire )?hydrants?\b", " trucuuhoa "),
    # --- cấp thoát nước ---
    (r"\bcheck valves?\b|\bnon.?return valves?\b", " van motchieu "),   # giữ chữ "van" để so loại van
    (r"\bvan giam ap\b|\bpressure reducing valves?\b|\bprv\b", " van giamap "),
    (r"\bvan an toan\b|\bvan xa ap\b|\b(pressure )?(safety|relief) valves?\b", " van antoan "),
    (r"\bvan xa khi\b|\bair (release|vent) valves?\b|\bair vents?\b|\bair valves?\b", " van xakhi "),
    # (18.12.2026, báo giá van thật: Float ≠ Foot valve, van giảm áp ≠ van hút đáy, relief ≠ air valve)
    (r"\bvan phao\b|\bfloat valves?\b|\bball float valves?\b", " van vanphao "),
    (r"\bvan hut( day)?\b|\bfoot valves?\b", " van vanhut "),
    (r"\bvan can bang\b|\b(static |dynamic )?balancing valves?\b", " van canbang "),
    (r"\bsluice valves?\b", " van vancong "), (r"\bscour valves?\b|\bvan xa can\b", " van xacan "),
    (r"\bkhop noi mem\b|\bflexible (joints?|connectors?|couplings?)\b|\b(rubber )?expansion joints?\b", " khopmem "),
    (r"\bkhop noi nhanh\b|\b(quick|auto) ?couplings?\b", " khopnhanh "),
    (r"\bmat bich\b|\bflanges?d?\b", " bich "),
    (r"\bpheu thu san\b|\bfloor drains?\b", " pheuthusan "), (r"\bpheu thu mai\b|\broof drains?\b", " pheuthumai "),
    (r"\b(bon|ban) cau\b|\bwater closets?\b|\bwc\b|\btoilet (bowl|suite)s?\b", " boncau "),
    (r"\bchau rua mat\b|\blavabo\b|\b(wash ?basin|lavator(y|ies)|basin)s?\b", " chaurua "),
    (r"\bbinh (nong lanh|nuoc nong)\b|\bwater heaters?\b", " binhnonglanh "),
    (r"\bdong ho nuoc\b|\bwater meters?\b", " donghonuoc "), (r"\bdong ho ap( suat)?\b|\bpressure gauges?\b", " donghoap "),
    (r"\bbe tach mo\b|\bgrease (traps?|interceptors?)\b", " tachmo "),
    # --- điều hòa thông gió ---
    (r"\b(hut|thoat) khoi\b|\bsmoke (extract(ion)?|exhaust|evacuation)\b", " hutkhoi "),
    (r"\b(hut )?khi thai\b|\bthai khi\b|\bexhaust\b", " khithai "),
    (r"\b(cap )?gio tuoi\b|\bfresh air\b", " giotuoi "),
    (r"\btang ap\b|\b(stair(case)? )?pressuri[sz]ation\b", " tangap "),
    (r"\bong gio mem\b|\bflex(ible)? ducts?\b", " onggio mem "),
    (r"\bbao on\b|\bcach nhiet\b|\binsulation\b|\binsulated\b", " baoon "),
    (r"\bvan chan lua\b|\bfire dampers?\b", " damper chanlua "),
    (r"\bvan dieu chinh luu luong\b|\bvolume control dampers?\b|\bvcd\b", " damper vcd "),
    (r"\bong dong\b|\bcopper (pipes?|tubes?|tubing)\b", " ongdong "),
    (r"\bdan lanh\b|\bindoor units?\b|\bfan coil( units?)?\b|\bfcu\b", " danlanh "),
    (r"\bdan nong\b|\b(outdoor|condensing) units?\b", " dannong "),
    (r"\bthap giai nhiet\b|\bcooling towers?\b", " thapgiainhiet "),
    # --- điện ---
    (r"\btu (dien )?phan phoi\b|\bdistribution boards?\b", " tuphanphoi "),
    (r"\btu (dien )?tong\b|\bmain switch ?boards?\b|\bmsb\b", " tutong "),
    (r"\btu dieu khien\b|\bcontrol panels?\b", " tudieukhien "),
    (r"\bden (chieu sang )?(su co|khan cap)\b|\bemergency (light(s|ing)?|lamps?|luminaires?)\b", " den densuco "),
    (r"\bden (exit|thoat hiem|chi dan( thoat hiem)?)\b|\bexit (sign|light)s?\b", " den denexit "),
    (r"\bden am tran\b|\bdown ?lights?\b|\brecessed (light|lamp|luminaire)s?\b", " den amtran "),
    (r"\bden huynh quang\b|\bmang den\b|\bfluorescent\b|\bbattens?\b", " den huynhquang "),
    (r"\bo cam doi\b|\b(double|twin) (socket|outlet)s?\b", " ocam doi "),
    (r"\bcong tac (dao chieu|2 chieu|hai chieu)\b|\b(2|two)[ -]way switch(es)?\b", " congtac haichieu "),
    (r"\b(1|one)[ -]way\b", " motchieu "),
    (r"\baptomat\b|\bcircuit breakers?\b", " aptomat "), (r"\bthanh cai\b|\bbus ?bars?\b", " thanhcai "),
    (r"\bhop noi\b|\bjunction box(es)?\b", " hopnoi "),
    (r"\bcoc tiep dia\b|\b(earth(ing)?|ground(ing)?) rods?\b", " coctiepdia "),
    (r"\bkim thu set\b|\blightning (rods?|conductors?)\b|\bair terminals?\b", " kimthuset "),
    (r"\bcut\b", " co "),                            # cút = co (elbow)
    (r"\bchieu sang\b", " den "),                   # "đèn chiếu sáng" = đèn
]
# Nhóm loại: BOQ và báo giá cùng nhóm nhưng KHÔNG có chung loại nào -> loại dòng báo giá (người dùng duyệt 17.12.2026).
# (tên, chữ gốc bắt buộc có ở cả hai bên – None = không cần, tập loại). BOQ gộp nhiều loại (đèn sự cố + exit) vẫn khớp từng loại.
_EXCL = [
    ("van", "van", {"vancong", "vanbi", "buom", "motchieu", "giamap", "antoan", "xakhi", "baodong", "vanphao", "vanhut", "canbang", "xacan"}),
    ("đầu phun", "dauphun", {"huonglen", "huongxuong", "gantuong"}),
    ("phụ kiện ống", None, {"co", "te", "con", "bich", "khopmem"}),
    ("bơm", "bom", {"dien", "diesel", "buap"}),
    ("bình chữa cháy", "binh", {"bot", "khico"}),
    ("quạt", "quat", {"khithai", "giotuoi", "hutkhoi", "tangap"}),
    ("tủ điện", None, {"tuphanphoi", "tutong", "tudieukhien"}),
    ("đèn", "den", {"densuco", "denexit", "amtran"}),
]


def type_clash(wb, wq):
    """Tên nhóm nếu BOQ và báo giá ghi hai LOẠI khác nhau của cùng nhóm (van cổng ≠ van một chiều…), không thì None."""
    for name, base, grp in _EXCL:
        if base and not (base in wb and base in wq):
            continue
        b, q = wb & grp, wq & grp
        if b and q and not (b & q):
            return name
    return None
_PHRASE = _PHRASE_MEP + _PHRASE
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


_DN_STD = {6, 8, 10, 15, 20, 25, 32, 40, 50, 65, 80, 100, 125, 150, 200, 250, 300, 350, 400, 450, 500, 600}


def _dn_od(sz):
    """(18.12.2026, BOQ thật: van/khớp nối trên ống nhựa ghi "DN63 / DN90 / DN110 / DN160") DN không thuộc dãy chuẩn mà là
    đường kính ngoài ống nhựa -> coi là D (quy đổi D<->DN theo bảng _D2DN, mức "cần xem")."""
    odd = {x for x in sz.get("dn", ()) if _f(x).is_integer() and int(_f(x)) in _D2DN and int(_f(x)) not in _DN_STD}
    if not odd:
        return sz
    sz = dict(sz)
    sz["dn"] = sz["dn"] - odd
    sz["d"] = set(sz.get("d", set())) | odd
    if not sz["dn"]:
        del sz["dn"]
    return sz


def size_check(sb, sq):
    """'ok' (kích thước trùng / không ai ghi), 'one' (chỉ 1 bên ghi), 'conv' (trùng nhờ quy đổi D<->DN), 'no' (khác)."""
    if not sb and not sq:
        return "ok"
    if not sb or not sq:
        return "one"
    sb, sq = _dn_od(sb), _dn_od(sq)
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
    if (sb.get("dn", set()) & {_num(x) for x in sq.get("d", set())}) or (sq.get("dn", set()) & {_num(x) for x in sb.get("d", set())}):
        return "conv"                              # ống nhựa: BOQ ghi "DN50" nhưng là ống ngoài 50 (HDPE 50 x 4.6) -> cần xem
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
        if (len(ch) >= 3 and re.search(r"\d", ch) and re.search(r"[a-z]", ch) and not _SIZE_CHUNK.match(ch)
                and not re.fullmatch(r"dyn-?\d+|yyn-?\d+|ip\d+|ik\d+|pn\d+|ie\d|[\d.,]+k?v|tc\d+|tcvn\d+|qcvn\d+|iec\d+|bs\d+|astm\w*|jis\w*", ch)):   # tổ đấu dây MBA, cấp bảo vệ, điện áp, số hiệu tiêu chuẩn: không phải mã hiệu
            out.add(ch)
    return out


_CODE = re.compile(r"\b([A-Z]{2,}(?:-[A-Z0-9]+)*-\d+(?:[/,]\d+)*)\b")


def codes(text):
    """Mã thiết bị kiểu WP-01, AHU-1/2, FCU-2F-03 (theo skill điền giá gốc (chat Claude))."""
    return {c.replace(",", "/") for c in _CODE.findall(norm(text).upper()) if not re.fullmatch(r"(DYN|YYN|IEC|TCVN|QCVN)-?[\d/]+", c)}


_FLOW = r"(\d+(?:[.,]\d+)?)\s*(m3\s*/?\s*h|m³\s*/?\s*h|cmh|l\s*/\s*s|lps)"
_QH = [re.compile(r"q\s*[=:]?\s*" + _FLOW + r".{0,40}?\bh\s*[=:]?\s*(\d+(?:[.,]\d+)?)\s*m\b"),
       re.compile(_FLOW + r"\s*[,@x/;]?\s*(?:h\s*[=:]?\s*)?(\d+(?:[.,]\d+)?)\s*m\b(?!\s*[23³/])")]


def qh(text):
    """Lưu lượng – cột áp của bơm: {(Q m3/h làm tròn 1 số lẻ, H m)}; l/s đổi sang m3/h (x3,6)."""
    t = re.sub(r"(?<=\d)\s*m/h\b", " m3/h", norm(text))   # PDF mất chữ số mũ: "12 m/h" = 12 m3/h
    out = set()
    for rx in _QH:
        for m in rx.finditer(t):
            q = float(m.group(1).replace(",", "."))
            if re.match(r"l|lps", m.group(2)):
                q *= 3.6
            out.add((round(q, 1), round(float(m.group(3).replace(",", ".")), 1)))
    return out


def _drop_flow(sz):
    """Bỏ lưu lượng khỏi nhóm 'rate' khi đã so bằng qh() (l/s và m3/h cùng một lưu lượng)."""
    if "rate" in sz:
        sz = dict(sz)
        sz["rate"] = {v for v in sz["rate"] if not re.search(r"(m3/h|l/s|lps)$", v)}
        if not sz["rate"]:
            del sz["rate"]
    return sz


# ------------------------------------------------------------------ đọc báo giá
_K_DESC = ("mo ta", "dien giai", "ten hang", "ten vat tu", "ten san pham", "description", "hang muc", "noi dung", "product",
           "ten thiet bi", "item description", "danh muc")
_K_PRICE = ("don gia", "unit price", "unit rate", "gia ban", "gia chao", "price", "rate", "gia")
_K_NOT_PRICE = ("thanh tien", "amount", "total", "tong")
_K_UNIT = ("dvt", "don vi", "unit", "d.v.t")
_K_BRAND = ("hang sx", "hang san xuat", "nhan hieu", "thuong hieu", "brand", "hang", "manufacturer", "make")
_K_SPEC = ("quy cach", "model", "ma hieu", "ma hang", "specification", "spec", "thong so", "kich thuoc", "size")
_K_QTY = ("so luong", "s.luong", "s. luong", "sl", "quantity", "qty", "q'ty", "khoi luong", "kl")
_K_AMT = ("thanh tien", "amount", "total", "tong tien", "tong gia")
# phụ phí không có trong BOQ (hỏi người dùng cách tính) và dòng tổng của báo giá
_FEE = re.compile(r"\b(van chuyen|boc xep|boc do|giao hang|phi(?! ?\d)(?! ?d\d)(?! gia cong) |chi phi|delivery|freight|transport(ation)?|packing|dong goi|"
                  r"cuoc|phu phi|surcharge|handling|kiem dinh|hieu chuan|commissioning|calibration|bao tri|bao duong|maintenance|chay thu|testing)\b")
_EXTRA = re.compile(r"hang muc bo sung|additional items?|optional items?|hang muc tuy chon")
_TOTAL = re.compile(r"(tong cong|tong gia tri|tong tien|tong so tien|cong tien|grand total|sub ?total|\btotal\b|"
                    r"^cong\s*($|[:(]|truoc|sau|chua|da |vat|hang))")


def _find_header(ws_rows):
    """ws_rows: list các hàng (list giá trị). Trả (chỉ số hàng tiêu đề, {desc, price, unit, brand, spec})."""
    for i, row in enumerate(ws_rows[:120]):
        # (18.12.2026) ô tiêu đề là nhãn NGẮN; câu dài ("Mô tả chi tiết về hàng hóa, giá cả… xem các trang tiếp theo") không phải
        # tiêu đề -> bỏ. Cột mô tả và cột đơn giá phải là 2 cột khác nhau.
        cells = [norm(v) if len(norm(v)) <= 40 else "" for v in row]
        desc = next((j for j, v in enumerate(cells) if v and any(k in v for k in _K_DESC)), None)
        prices = [j for j, v in enumerate(cells) if v and j != desc and any(k in v for k in _K_PRICE) and not any(k in v for k in _K_NOT_PRICE)]
        if desc is None or not prices:
            continue
        cols = {"desc": desc, "price": prices[0]}
        # Đơn giá tách Vật tư / Nhân công ở hàng dưới: lấy cột VẬT TƯ
        below = [norm(v) for v in ws_rows[i + 1]] if i + 1 < len(ws_rows) else []
        mat = [j for j, v in enumerate(below) if v and any(k in v for k in ("vat tu", "material", "mat"))]
        mat = [j for j in mat if j >= prices[0]]
        if mat:
            cols["price"] = mat[0]
        # (16.12.2026) giá tách nhiều thành phần + cột TỔNG thành phần ("UNIT PRICE-1+2+3+4+5") -> lấy cột tổng
        comb = [j for j, v in enumerate(below + [None] * 0) if v and "+" in v and any(k in v for k in _K_PRICE)]
        comb = comb or [j for j, v in enumerate(cells) if v and "+" in v and any(k in v for k in _K_PRICE)]
        if comb:
            cols["price"] = comb[-1]
        # (17.12.2026, theo skill điền giá gốc) báo giá có cột "giá sau giảm / sau CK / net" -> lấy cột đó, không tự nhân chiết khấu
        net = [j for j, v in enumerate(cells) if v and re.search(r"sau (giam|ck|chiet khau)|net price|gia net|after discount|discounted", v)
               and not any(k in v for k in _K_NOT_PRICE)]
        net = net or [j for j, v in enumerate(below) if v and re.search(r"sau (giam|ck|chiet khau)|net price|gia net|after discount|discounted", v)
                      and not any(k in v for k in _K_NOT_PRICE)]
        if net:
            cols["price"], cols["net"] = net[0], True
        # ngoại tệ: tiêu đề cột giá (hoặc ô gộp phía trên) ghi USD/EUR
        for v in [cells[j] for j in range(len(cells)) if j <= cols["price"]] + [below[cols["price"]] if cols["price"] < len(below) else ""]:
            m_ = re.search(r"\b(usd|eur|sgd|jpy|cny|rmb)\b|us\$", v or "")
            if m_:
                cols["cur"] = (m_.group(1) or "usd").upper()

        for key, kws in (("unit", _K_UNIT), ("brand", _K_BRAND), ("spec", _K_SPEC)):
            j = next((j for j, v in enumerate(cells) if v and j not in (cols["desc"], cols["price"]) and
                      any(v.startswith(k) or v == k for k in kws) and "price" not in v and "gia" not in v), None)
            if j is not None:
                cols[key] = j
        cols["specs"] = [j for j, v in enumerate(cells) if v and j not in (cols["desc"], cols["price"]) and
                         any(v.startswith(k) or v == k for k in _K_SPEC) and "price" not in v and "gia" not in v]
        taken = {v for k, v in cols.items() if k != "specs"}
        for key, kws in (("qty", _K_QTY), ("amount", _K_AMT)):
            j = next((j for j, v in enumerate(cells) if v and j not in taken and
                      any(v.startswith(k) or v == k for k in kws) and "don gia" not in v and "unit price" not in v), None)
            if j is not None:
                cols[key] = j
                taken.add(j)
        return i, cols
    return None, None


_WARN_RX = [  # cảnh báo đọc từ chữ của báo giá (theo skill điền giá gốc (chat Claude), chốt 16.12.2026)
    (re.compile(r"hieu luc|validity|valid (until|for)|co gia tri (den|trong)"), "Báo giá có ghi thời hạn hiệu lực – kiểm tra còn hạn"),
    (re.compile(r"\bmoq\b|minimum order|so luong (dat hang )?toi thieu|dat toi thieu"), "Báo giá có số lượng đặt tối thiểu (MOQ)"),
    (re.compile(r"uoc luong|uoc tinh|tam tinh|estimate|budget(ary)? price|gia tham khao"), "Báo giá ghi 'ước lượng / tạm tính / tham khảo'"),
]


def quote_warnings(texts):
    """Cảnh báo kèm báo cáo: hiệu lực, MOQ, giá ước lượng, VAT ghi mâu thuẫn (8% và 10%)."""
    out, seen = [], set()
    vats = set()
    for t in texts:
        n = norm(t)
        if not n:
            continue
        for rx, msg in _WARN_RX:
            if msg not in seen and rx.search(n):
                seen.add(msg)
                out.append(f"CẢNH BÁO: {msg} – \"{str(t).strip()[:80]}\"")
        if "vat" in n or "thue" in n:
            vats |= {m.replace(",", ".") for m in re.findall(r"(\d+(?:[.,]\d+)?)\s*%", str(t))}
    if len(vats) > 1:
        out.append(f"CẢNH BÁO: VAT ghi mâu thuẫn trong báo giá ({', '.join(sorted(vats))}%) – hỏi lại NCC")
    # (17.12.2026, theo skill điền giá gốc) giá đã gồm VAT -> ghi giá gốc, BÁO (không tự chia); nhiều phương án -> hỏi
    for t in texts:
        n = norm(t)
        if (re.search(r"(da |gia )?(bao gom|gom|co) (ca )?(thue )?(vat|gtgt)|incl(uding|usive|\.)? (of )?vat|vat incl", n)
                and not re.search(r"chua (bao )?gom|khong (bao )?gom|chua co|excl|not incl|without", n)):
            out.append(f"CẢNH BÁO: giá báo ĐÃ GỒM VAT – add-in ghi giá gốc, không tự chia; kiểm tra lại – \"{str(t).strip()[:80]}\"")
            break
    if any(_OPTION.search(norm(t)) for t in texts):
        out.append("CẢNH BÁO: " + OPTION_MSG)
    return out


_OPTION = re.compile(r"\b(option|phuong an|p\.?a\.?)\s*(0?2|ii|b)\b")
OPTION_MSG = ("báo giá có NHIỀU PHƯƠNG ÁN (Option 1 / 2) – mọi ô về \"cần xem\"; chọn phương án nào thì tick dòng đó. "
              "Cần cả hai: phương án 2 ghi cột kế bên, nhãn thêm 'OP2' (Hậu tố nhãn = OP2)")


def read_quote(path):
    """Đọc mọi sheet của file báo giá -> (hạng mục, ghi chú). Xem read_quote_full."""
    items, info, _ = read_quote_full(path)
    return items, info


_QCACHE = {}      # md5 nội dung file -> kết quả đọc (mở file báo giá lớn tốn 10–20 s: đọc thông tin rồi khớp giá chỉ mở 1 lần)


def read_quote_full(path):
    """Đọc mọi sheet của file báo giá -> danh sách hạng mục {desc, text, price, unit, brand, ref, qty, amount, fee},
    ghi chú, các số ở dòng Tổng cộng (để đối chiếu)."""
    import hashlib
    with open(path, "rb") as fh:
        key = hashlib.md5(fh.read()).hexdigest()
    if key in _QCACHE:
        items, info, totals, _h = _QCACHE[key]
        import copy
        return copy.deepcopy(items), list(info), list(totals)
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    items, info, totals, texts, heads = [], [], [], [], []
    for si, ws in enumerate(wb.worksheets):
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        if si < 6:   # phần đầu từng sheet (ô cách nhau " | ") cho quote_meta
            heads += [" | ".join(re.sub(r"\s+", " ", str(v)).strip() for v in r if v not in (None, "") and str(v).strip())
                      for r in rows[:40]]
        texts += [" ".join(str(v) for v in r if isinstance(v, str)) for r in rows]
        h, cols = _find_header(rows)
        if h is None:
            info.append(f"Sheet '{ws.title}': không thấy hàng tiêu đề (Mô tả + Đơn giá) – bỏ qua")
            continue
        head, extra = "", False
        cur = cols.get("cur")
        for i in range(h + 1, len(rows)):
            row = rows[i]
            g = lambda k: row[cols[k]] if k in cols and cols[k] < len(row) else None   # noqa: E731
            d, p = g("desc"), g("price")
            ds = str(d).strip() if d is not None else ""
            if not ds:
                continue
            if not (is_num(p) and p > 0):
                a = g("amount")
                if _TOTAL.search(norm(ds)) and is_num(a) and a > 0:
                    totals.append(a)               # dòng Tổng cộng / Cộng / Total: để đối chiếu, không làm tiêu đề nhóm
                elif str(g("unit") or "").strip():
                    pass                           # dòng có ĐVT mà giá 0/trống (hạng mục không chào) – không phải tiêu đề nhóm
                elif not re.fullmatch(r"[\[(]?\d+[\])]?", ds):
                    head = ds                      # dòng tiêu đề/nhóm của báo giá (VD "Van cổng" rồi các dòng DN50, DN65…)
                    if _EXTRA.search(norm(ds)):
                        extra = True               # mục "HẠNG MỤC BỔ SUNG / ADDITIONAL ITEMS": tính như phụ phí (PRELIM)
                continue
            text = ds
            if is_spec_only(ds) and head:
                text = head + " " + ds
            elif head and not sizes(ds) and sizes(head):
                hs = sizes(head)                     # cỡ ghi ở tiêu đề nhóm (VD "Busway 1250A") – hạng mục không ghi cỡ thì kế thừa
                text = ds + " " + " ".join(([f"dn{v}" for v in sorted(hs.get("dn", ()))] + [v for v in sorted(hs.get("rate", ()))] +
                                            [f"{v}mm2" for v in sorted(hs.get("mm2", ()))]))
            for j in cols.get("specs") or ([cols["spec"]] if "spec" in cols else []):
                if j < len(row) and row[j] not in (None, "") and str(row[j]).strip() not in text:
                    text += " " + str(row[j]).strip()        # mọi cột quy cách: Model, Size W x H…
            q, a = g("qty"), g("amount")
            items.append({"desc": ds, "text": text, "price": p, "unit": str(g("unit") or ""),
                          "brand": str(g("brand") or "").strip(), "ref": f"{ws.title}!{i + 1}",
                          "qty": q if is_num(q) and q > 0 else None, "amount": a if is_num(a) and a > 0 else None,
                          "fee": extra or bool(_FEE.search(" " + norm(ds) + " ")), "head": head, "cur": cur})
            pack_info(items[-1])
        if cur:                                  # tiêu đề ghi USD nhưng giá lớn (VND thật) -> không phải ngoại tệ; giá nhỏ -> ngoại tệ
            ps = sorted(x["price"] for x in items if x["ref"].startswith(ws.title + "!") and not x["fee"])
            if ps and ps[len(ps) // 2] >= 20000:
                cur = None
                for x in items:
                    if x["ref"].startswith(ws.title + "!"):
                        x["cur"] = None
        if cur:
            info.append(f"Sheet '{ws.title}': giá tính bằng {cur} – cần TỶ GIÁ (VND/{cur}) để quy đổi")
        info.append(f"Sheet '{ws.title}': {sum(1 for x in items if x['ref'].startswith(ws.title + '!'))} hạng mục có giá "
                    f"(cột mô tả {col_letter(cols['desc'] + 1)}, đơn giá {col_letter(cols['price'] + 1)})")
    if any(x.get("cur") for x in items) and any(not x.get("cur") for x in items if not x["fee"]):
        items = [x for x in items if not x.get("cur")]   # có sheet VND và sheet ngoại tệ cùng hạng mục -> dùng VND
        info.append("Báo giá có cả sheet VND và sheet ngoại tệ – dùng giá VND")
    info = quote_warnings(texts) + info
    _QCACHE.clear()
    import copy
    _QCACHE[key] = (copy.deepcopy(items), list(info), list(totals), heads)
    return items, info, totals


def quote_heads(path):
    """Phần đầu các sheet của báo giá đã đọc (dùng cache của read_quote_full)."""
    read_quote_full(path)
    return next(iter(_QCACHE.values()))[3]


# ------------------------------------------------------------------ báo giá PDF (chữ do add-in/pdf.js tách theo dòng)
_NUMTOK = re.compile(r"\d[\d.,]*")
_PCT = re.compile(r"\d+(?:[.,]\d+)?\s*%")
_UNIT_TAIL = re.compile(r"\s(m|md|m2|m3|cai|bo|chiec|cuon|tu|he|kg|lo|set|pcs|ea|nos|no|lot|unit|ht|cay|tam|dau|qua|hop|"
                        r"ton|lit|goi|cap|doi|mét|mét dài|cái|bộ|chiếc|cuộn|tủ|hệ|lô|cây|tấm|đầu|quả|hộp|tấn|lít|gói|cặp|đôi)\.?$",
                        re.I)


def parse_group(txt):
    """'1 .992'->1992 ; '4 71,720,000'->471720000 ; '1,00'->1.0 ; '1.500,5'->1500.5 ; '1,500.5'->1500.5."""
    t = txt.replace(" ", "")
    if re.fullmatch(r"\d+,\d{1,2}", t):
        return float(t.replace(",", "."))
    m = re.fullmatch(r"(\d{1,3}(?:\.\d{3})+),(\d{1,2})", t)        # kiểu Việt: chấm nghìn, phẩy thập phân
    if m:
        return float(m.group(1).replace(".", "") + "." + m.group(2))
    m = re.fullmatch(r"(\d{1,3}(?:,\d{3})+)\.(\d{1,2})", t)        # kiểu Anh
    if m:
        return float(m.group(1).replace(",", "") + "." + m.group(2))
    d = re.sub(r"[.,]", "", t)
    return float(d) if d else None


def best_triple(tokens, tol=1.0, min_price=1000):
    """Chia các token số cuối dòng thành 3 nhóm liên tiếp (SL, đơn giá, thành tiền) sao cho SL x đơn giá = thành tiền.
    Phép thử này vá lỗi PDF tách chữ số đầu. Trả (q, p, t, a) với a = chỉ số token bắt đầu nhóm SL."""
    n = len(tokens)
    best = None
    for a in range(n):
        rest = tokens[a:]
        m = len(rest)
        for i in range(1, m - 1):
            for j in range(i + 1, m):
                q, p, t = (parse_group(" ".join(x)) for x in (rest[:i], rest[i:j], rest[j:]))
                if None in (q, p, t) or p < min_price or t < min_price or q <= 0 or t < p:
                    continue
                if abs(q * p - t) <= max(tol, 0.0005 * t):
                    if best is None:
                        best = (q, p, t, a)
        if best:
            break
    return best


def split_line(raw):
    """Một dòng chữ PDF -> {text, unit, qty, price, amount} nếu cuối dòng là bộ SL – đơn giá – thành tiền."""
    line = _PCT.sub(" ", str(raw))                      # "VAT 10%" không phải số tiền
    ms = list(_NUMTOK.finditer(line))
    tail = ms[-8:]
    if len(tail) < 3:
        return None
    bt = best_triple([m.group() for m in tail])
    if not bt:
        return None
    q, p, t, a = bt
    text = line[:tail[a].start()].strip()
    text = re.sub(r"^\s*\d{1,3}[.)]?\s+", "", text)     # STT
    unit = ""
    mu = _UNIT_TAIL.search(" " + text)
    if mu and len(text) > len(mu.group(0)):
        unit = mu.group(1)
        text = text[:len(text) - len(mu.group(0)) + 1].strip()
    return {"text": text.strip(" -:|"), "unit": unit, "qty": q, "price": p, "amount": t}


OCR_MARK = "@@OCR"


def ocr_split(raw):
    """Dòng OCR (PDF scan) không tách được SL x đơn giá = thành tiền vì thành tiền bị con dấu / nhiễu che:
    nhận (SL, đơn giá) nếu phần số thành tiền đọc được là ĐẦU hoặc ĐUÔI của SL x đơn giá (>= 4 chữ số),
    hoặc không còn số nào sau đơn giá. Trả như split_line + 'checked' (False = chưa đối chiếu được thành tiền)."""
    t = _PCT.sub(" ", raw)
    toks = list(_NUMTOK.finditer(t))
    for k in range(max(0, len(toks) - 4), len(toks) - 1):
        q, p = parse_group(toks[k].group()), parse_group(toks[k + 1].group())
        if not q or not p or p < 1000 or q > 100000:
            continue
        rest = "".join(re.sub(r"\D", "", x.group()) for x in toks[k + 2:])
        prod = str(int(round(q * p)))
        ok = len(rest) >= 4 and (prod.startswith(rest[:len(prod)]) or prod.endswith(rest[-len(prod):]) or prod.startswith(rest[:5]) or prod.endswith(rest[-6:]))
        if ok or not rest:
            text = t[:toks[k].start()].strip(" -|")
            m = _UNIT_TAIL.search(" " + text)
            unit = m.group(1) if m else ""
            if m:
                text = text[:len(text) - len(m.group(0)) + 1].strip()
            return {"text": text, "qty": q, "price": p, "amount": q * p, "unit": unit, "checked": bool(ok)}
    return None


def _head_like(raw):
    nr = norm(raw)
    return bool(re.search(r"[a-z]{3,}", nr)) and not re.search(r"\d[\d.,]{3,}\s*$", raw) and not re.match(r"\W*(q|h|motor|vat lieu|vo|canh|truc|p|n|cong suat|luu luong|cot ap)\b", nr)


def read_pdf_lines(pages):
    """pages = [[dòng chữ trang 1], [dòng trang 2], …] -> (hạng mục, ghi chú, số ở dòng Tổng cộng).
    Trang OCR (PDF scan, add-in đọc bằng Tesseract) có dòng đầu "@@OCR"."""
    items, info, totals = [], [], []
    for pn, lines in enumerate(pages, 1):
        lines = [str(x) for x in lines if str(x).strip()]
        ocr = bool(lines) and lines[0].strip() == OCR_MARK
        if ocr:
            lines = lines[1:]
        if not lines:
            info.append(f"Trang {pn}: không có chữ (PDF scan) – add-in không đoán số; nhập tay hoặc chuyển cho Claude")
            continue
        head, n0, buf, last = "", len(items), [], None
        du = None                                  # bảng bơm có cột "Q(m3/h) H(m)" không ghi đơn vị từng dòng
        for x in lines[:60]:
            mdu = re.search(r"\bq\s*\(\s*(m3\s*/?\s*h|l\s*/\s*s|lps)\s*\)\s*h\s*\(\s*m\s*\)", norm(x))
            if mdu:
                du = "l/s" if re.match(r"l", mdu.group(1)) else "m3/h"
                break

        def flush(to_next):
            # dòng chữ giữa 2 hạng mục (chốt 16.12.2026): mô tả PDF nhiều dòng nằm SAU dòng giá (Q, H, Motor…)
            # -> nối vào hạng mục trước; dòng cuối giống tiêu đề nhóm thì để làm tiêu đề cho hạng mục sau
            nonlocal head
            tail = list(buf)
            if to_next and tail and _head_like(tail[-1]):
                head = tail.pop().strip()
            if last is not None and tail and items[last].get("_weak"):   # chỉ hạng mục chỉ ghi Model/quy cách
                items[last]["text"] += " " + " ".join(x.strip() for x in tail[:8])
            elif last is not None and tail and not qh(items[last]["text"]):
                dl = [x.strip() for x in tail[:8] if qh(x)]          # dòng ghi lưu lượng@cột áp ("2x10m3h@30m") của hạng mục trên
                if dl:
                    items[last]["text"] += " " + " ".join(dl)
            buf.clear()

        for raw in lines:
            sp = split_line(raw)
            if ocr and not sp:
                sp = ocr_split(raw)
            nr = norm(raw)
            if not sp or not re.search(r"[a-z]{2,}", norm(sp["text"])):
                if _TOTAL.search(nr):
                    nums = [parse_group(x) for x in _NUMTOK.findall(_PCT.sub(" ", raw))]
                    nums = [x for x in nums if x and x >= 1000]
                    if nums:
                        totals.append(max(nums))
                    flush(False)
                    last = None                        # sau dòng tổng: ghi chú/điều khoản, không nối vào hạng mục
                elif re.search(r"[a-z]", nr):
                    buf.append(raw)
                continue
            if _TOTAL.search(norm(sp["text"])):
                totals.append(sp["amount"])
                flush(False)
                last = None
                continue
            flush(True)
            text = sp["text"]
            if ocr:                                    # OCR: bỏ nhiễu + STT đầu dòng, ĐVT lọt giữa mô tả ("PVC m 1x95mm2")
                text = re.sub(r"^(?:\W*\b[^\W\d]{1,2}\b)*\W*\d{1,3}\s+(?=\D)", "", text).strip()
                if not sp["unit"]:
                    mu = re.search(r"\s(m|md|cái|bộ|set|pcs)\s", " " + text + " ")
                    if mu:
                        sp = dict(sp, unit=mu.group(1))
                        text = (text[:mu.start()] + " " + text[mu.end() - 1:]).strip()
            if du and not qh(text):
                mq = re.search(r"(?<![\w.,/\-*])(\d+(?:[.,]\d+)?)\s+(\d+(?:[.,]\d+)?)\s+(?=[a-zA-Z]|\d+[a-zA-Z])", text)
                if mq:                             # 2 số đầu tiên đứng trước model = Q, H theo tiêu đề cột
                    text = text + f" (Q={mq.group(1)} {du} H={mq.group(2)} m)"
            weak = is_spec_only(text) or len(words(text)) <= 1 or re.match(r"\W*(\d+\W+)?(model|type|ma|kieu|code)\b", norm(text))
            full = (head + " " + text) if head and weak else text
            items.append({"desc": text, "text": full, "price": sp["price"], "unit": sp["unit"], "brand": "",
                          "ref": f"PDF tr.{pn}" + (" (OCR)" if ocr else ""), "qty": sp["qty"], "amount": sp["amount"],
                          "fee": bool(_FEE.search(" " + norm(text) + " ")), "ocr": ocr, "ocr_unchecked": ocr and not sp.get("checked", True),
                          "_weak": bool(weak)})
            pack_info(items[-1])
            last = len(items) - 1
        flush(False)
        info.append(f"Trang {pn}: {len(items) - n0} hạng mục có SL x đơn giá = thành tiền" +
                    (" – ĐỌC BẰNG OCR (PDF scan), kiểm lại số trước khi dùng" if ocr else ""))
    return items, quote_warnings([x for pg in pages for x in pg]) + info, totals


def reconcile(items, totals):
    """SL x đơn giá = thành tiền từng dòng; tổng các dòng = một số ở dòng Tổng cộng. ok: True / False / None (chưa đối chiếu)."""
    bad = []
    for it in items:
        q, a = it.get("qty"), it.get("amount")
        if q and a and abs(q * it["price"] - a) > max(1.0, 0.0005 * a):
            it["_bad"] = True
            bad.append(it["ref"] + " " + it["desc"][:40])
    amts = [it["amount"] if it.get("amount") else (it["qty"] * it["price"] if it.get("qty") else None) for it in items]
    res = {"ok": None, "sum": None, "totals": sorted(set(totals)), "bad": bad, "msg": ""}
    if not items:
        return res
    if any(a is None for a in amts):
        res["msg"] = "Báo giá không có đủ số lượng / thành tiền – chưa đối chiếu được tổng."
    else:
        s = sum(amts)
        res["sum"] = s
        if not totals:
            res["msg"] = f"Không thấy dòng Tổng cộng trong báo giá – chưa đối chiếu tổng (tổng các dòng {s:,.0f})."
        elif any(abs(s - t) <= 1 for t in totals):
            res["ok"] = True
            res["msg"] = f"Tổng các dòng {s:,.0f} khớp tổng báo giá."
        else:
            res["ok"] = False
            res["msg"] = (f"KHÔNG KHỚP TỔNG: các dòng cộng {s:,.0f}, báo giá ghi {', '.join(f'{t:,.0f}' for t in sorted(set(totals)))}"
                          " – có thể đọc thiếu/sai dòng. Mọi ô chuyển sang \"cần xem\".")
    if bad:
        res["ok"] = False
        res["msg"] = (res["msg"] + " " if res["msg"] else "") + f"{len(bad)} dòng SL x đơn giá ≠ thành tiền: " + "; ".join(bad[:5])
    return res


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


# ---- chuẩn hóa cách ghi trước khi so (chốt 16.12.2026 – soát BOQ thật, người dùng duyệt):
#  (1) cỡ cáp "1C x 4 mm2" / "2x2.5mm2" / "4 C - 16 mm2" -> "1c-4mm2"; "XP" = XLPE
#  (2) mã hàng ghép số của chính quy cách (XYZ195150 với 195/150, MD20 với D20, AB26315370 với 263x153x70) -> bỏ
_CAB1 = re.compile(r"(?<![\d.,])(\d{1,2})\s*c\s*(?:x|\*|-)?\s*(\d+(?:[.,]\d+)?)\s*(?:mm2|mm²|sqmm)")
_CAB2 = re.compile(r"(?<![\d.,x+])(\d{1,2})\s*(?:x|\*)\s*(\d+(?:[.,]\d+)?)\s*(?:mm2|mm²|sqmm)")
_SPEC_NUM = re.compile(r"\b(?:ip|ik)\s*\d{2}\b|\bform\s*\d\s*[ab]?\b|\b\d\s*p\s*\d\s*w\b")   # 3P4W: BOQ không ghi -> không tính "số khác" (17.12.2026)


@functools.lru_cache(maxsize=20000)
def canon(text):
    t = norm(text)
    t = _CAB1.sub(r"\1c-\2mm2", t)
    t = _CAB2.sub(r"\1c-\2mm2", t)
    if re.search(r"\b(cu|al|cap|cable|day|wire)\b", t):   # cáp/dây ghi "120mm2" không số lõi = 1 lõi
        t = re.sub(r"(?<![\w.,\-*x])(\d+(?:[.,]\d+)?)\s*(?:mm2|mm²|sqmm)", r"1c-\1mm2", t)
    t = re.sub(r"(?<![\d,.])-?0?[.,]?6/1\s*kv\b", " ", t)   # 0,6/1kV (cả OCR "-06/1kV") = cấp hạ thế chuẩn, không so
    t = re.sub(r"\d+(?:[.,]\d+)?/\d+(?:[.,]\d+)?\s*\((\d+(?:[.,]\d+)?)\)\s*kv\b", r"(\1kv)", t)   # 12,7/22(24)kV = cấp 24kV
    t = re.sub(r"\bxp\b", "xlpe", t)
    t = re.sub(r"\bflangend\b|\bflanged end\b", "flange end", t)
    t = re.sub(r"\b([a-z]{2,5}(?:-[a-z]{1,3})?)-(\d{2,4})\s*x\s*(\d{2,4})\b", r"\1 \2x\3", t)   # EAG-300 x 300 = loại EAG cỡ 300x300
    if re.search(r"\d+c-[\d.]+mm2", t) and not re.search(r"\b(al|nhom|alu\w*|cu)\b", t):
        t += " cu"                                   # cáp không ghi ruột -> ruột đồng
    if re.search(r"\b(hdpe|ppr|upvc|pvc|pe|pp|ong nhua)\b", t):   # ống nhựa "50 x 4.6 (x 4m)" = D50 dày 4.6mm
        t = re.sub(r"(?<![\w.])(\d{2,3})\s*x\s*(\d{1,2}[.,]\d)\b(?:\s*x\s*\d+(?:[.,]\d+)?\b)?", r"d\1 \2mm", t)
    if re.search(r"\b(hdpe|ong|conduit|pipe)\b", t):   # ống HDPE ghi OD/ID "195/150" = "D195/150"
        t = re.sub(r"(?<![\w/.])(\d{2,3})/(\d{2,3})(?![\w/])", r"d\1/\2", t)
    for tok in set(re.findall(r"\b[a-z]+\d{2,}[a-z0-9]*\b", t)):
        dg = "".join(re.findall(r"\d", tok))
        rest = re.findall(r"\d+", re.sub(r"\b" + re.escape(tok) + r"\b", " ", t))
        if any("".join(rest[i:j]) == dg for i in range(len(rest)) for j in range(i + 1, len(rest) + 1)):
            t = re.sub(r"\b" + re.escape(tok) + r"\b", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def _ins(t):
    """Cách điện cáp: xlpe / pvc (vỏ PVC của cáp XLPE không tính) – chỉ khi có cỡ cáp Nc-Smm2."""
    if not re.search(r"\d+c-[\d.]+mm2", t):
        return None
    return "xlpe" if re.search(r"xlpe|cxv", t) else ("pvc" if re.search(r"\bpvc\b|\bcvv\b|\bcv\b", t) else None)


def score(boq_text, code, item, boq_lines=None, own=None):
    """Điểm khớp 0..1 + mức: 'sure' / 'review' / None."""
    raw_item = item
    boq_text = canon(boq_text)
    boq_lines = [canon(x) for x in boq_lines] if boq_lines else None
    if "_ct" not in item:
        item["_ct"] = canon(str(item["text"]))
    item = dict(item, text=item["_ct"])
    for k in ("_s", "_qh", "_w", "_c", "_n", "_t"):
        if k in raw_item:
            item[k] = raw_item[k]
    ib, iq = _ins(boq_text), _ins(item["text"])
    if ib and iq and ib != iq:
        return 0.0, None, "khác loại cách điện cáp (XLPE/PVC)"
    kb = {_f(x) for x in re.findall(r"(\d+(?:[.,]\d+)?)\)?\s*kv\b", boq_text)}
    kq = {_f(x) for x in re.findall(r"(\d+(?:[.,]\d+)?)\)?\s*kv\b", item["text"])}
    if ib and kb and max(kb) > 1.5 and not (kq and max(kq) > 1.5):
        return 0.0, None, "BOQ cáp trung thế, báo giá không ghi kV trung thế"
    sb, sq = sizes(boq_text), item.setdefault("_s", sizes(item["text"]))
    hb, hq = qh(boq_text), item.setdefault("_qh", qh(item["text"]))
    duty = False                                   # lưu lượng + cột áp trùng (l/s ↔ m3/h đã quy đổi)
    if hb and hq:
        if not (hb & hq):
            return 0.0, None, "khác lưu lượng/cột áp"
        duty = True
        sb, sq = _drop_flow(sb), _drop_flow(sq)
    sc = size_check(sb, sq)
    if sc == "no":
        return 0.0, None, "khác kích thước"
    wb, wq = words(boq_text), item.setdefault("_w", words(item["text"]))
    if not wq:
        return 0.0, None, ""
    tc = type_clash(wb, wq)
    if tc:
        return 0.0, None, "khác loại " + tc
    inter = wb & wq
    cq = len(inter) / len(wq)
    s = 0.7 * cq + 0.3 * len(inter) / max(1, len(wb))
    why = []
    exact = True                                   # đủ điều kiện "chắc chắn" về số + mã hiệu
    cb_, cq_ = codes(boq_text), item.setdefault("_c", codes(item["text"]))
    code_ok = bool(cb_ & cq_)
    if code_ok:
        s += 0.15
        why.append("mã thiết bị khớp " + ",".join(sorted(cb_ & cq_)))
    elif cb_ and cq_:
        exact = False
        why.append("mã thiết bị khác")
    if duty:
        s += 0.15
        why.append("Q/H khớp")
    if sc != "conv" and not duty:
        nq, nb = item.setdefault("_n", numbers(item["text"])), numbers(boq_text)
        if not _SPEC_NUM.search(boq_text):          # (3) IP54 / Form 2B: BOQ không ghi -> không tính là "số khác"
            nq = numbers(_SPEC_NUM.sub(" ", item["text"]))
        if nq - nb:
            if nq and nb and not (nq & nb):
                return 0.0, None, "khác số"
            exact = False
            why.append("số khác: " + ",".join(sorted(nq - nb))[:30])
    tb, tq = tags(boq_text), item.setdefault("_t", tags(item["text"]))
    if not _SPEC_NUM.search(boq_text):
        tq = tags(_SPEC_NUM.sub(" ", item["text"]))
    if tb or tq:
        if tb and tq and not (tb & tq) and not duty:     # Q/H bơm trùng: model của hãng khác mã BOQ là bình thường
            return 0.0, None, "khác mã hiệu"
        if not tb and wb and wb <= wq:
            why.append("báo giá ghi thêm mã hiệu")   # (17.12.2026) BOQ không ghi mã, mọi chữ BOQ có trong báo giá: tên là chính
        elif tb != tq:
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
    elif sc == "ok" and "dim" in sb and "dim" in sq and wb and len(inter) / len(wb) >= 0.6 and len(inter) >= 2:
        lvl, s = "review", max(s, 0.5)             # mô tả báo giá dài, BOQ (tiêu đề + cỡ) nằm gần trọn trong đó, cùng cỡ AxB
        why.append("BOQ nằm trong mô tả báo giá")
    ow = words(canon(own)) if own else wb       # từ của CHÍNH dòng BOQ (không gồm tiêu đề nhóm ghép vào)
    if sc == "ok" and sb and sq and wb and wb <= wq and not lvl:
        lvl, s = "review", max(s, 0.5)             # mọi từ của BOQ có trong mô tả báo giá, cùng cỡ
        why.append("BOQ nằm trong mô tả báo giá")
    if duty and not lvl and sc in ("ok", "one"):
        lvl, s = "review", max(s, 0.5)             # bơm: lưu lượng + cột áp trùng (BOQ thường chỉ ghi Q/H) -> cần xem
    par = [words(canon(x)) for x in re.findall(r"\(([^()]{3,40})\)", str(raw_item["text"]))]
    par_hit = any(p and (p <= wb or (ow and ow <= p)) for p in par)
    if par_hit and sc == "ok" and sb and sq and not (cb_ and cq_ and not code_ok):
        lvl = "sure" if exact else "review"        # NCC ghi thuật ngữ BOQ trong ngoặc: "Change of Direction 90° (Elbow)"
        s = max(s, 0.9)
        why.append("thuật ngữ BOQ trong ngoặc của báo giá")
    for k in ("_s", "_qh", "_w", "_c", "_n", "_t"):
        if k in item:
            raw_item[k] = item[k]
    cb1 = line_cover(boq_lines or [boq_text], wq)
    lead = canon(re.split(r"\s*[(\[]", str(raw_item["text"]).split("\n")[0])[0])
    name_exact = (len(lead) >= 4 and bool(re.search(r"[-\d]", lead)) and not re.fullmatch(r"[\d.,\s]+", lead)
                  and (boq_text == lead or boq_text.endswith(" " + lead)))
    if name_exact and not lvl:
        lvl = "review"
    if sc == "ok" and exact and cq >= 0.85 and cb1 >= 0.75 and s >= (0.6 if (sb or sq) else 0.75) and not (code and qc and qc != code):
        lvl = "sure"
    elif code_ok and duty and sc in ("ok", "one") and not (code and qc and qc != code):
        lvl = "sure"                               # thiết bị: trùng cả mã (WP-01) lẫn Q/H – dù tên gọi khác nhau
    elif name_exact and exact and sc in ("ok", "one") and not (code and qc and qc != code):
        lvl, s = "sure", max(s, 0.95)             # BOQ chỉ ghi tên/mã thiết bị (DB-2.1, MSB-01), báo giá ghi đúng tên đó + quy cách trong ngoặc
        why.append("tên thiết bị trùng")
    elif lvl and cq < 0.85:
        why.append("báo giá có từ không có ở BOQ")
    elif lvl and cb1 < 0.75:
        why.append("BOQ ghi chi tiết hơn báo giá")
    return s, lvl, ", ".join(why)


_ORI = r"\b(ngang|doc|dung|horizontal|vertical|flat|edge|h|v)\b"


def _plain_nums(t):
    """Số đứng riêng (bỏ số dính chữ trong mã model như RG-A+G1, AD-T2) – dùng cho phép khớp dự phòng."""
    return {_num(m) for m in re.findall(r"(?<![a-z\d.,])(\d+(?:[.,]\d+)?)(?![a-z\d]|[.,]\d)", re.sub(r"(\d)(mm2?|m|a|kw|w)\b", r"\1", re.sub(r"(\d)\s*x\s*(\d)", r"\1 x \2", t)))}


def best_match(boq_text, code, items, boq_lines=None, qty=None, head=""):
    cand = []
    for i, it in enumerate(items):
        if it.get("fee") or it.get("acc_of") is not None:
            continue                               # phụ phí / phụ kiện đã cộng vào hạng mục chính: không khớp riêng
        s, lvl, why = score(boq_text, code, it, boq_lines,
                            boq_text[len(head):] if head and boq_text.startswith(head) and len(boq_text) > len(head) else None)
        if lvl:
            cand.append((s, lvl, why, i))
    if not cand and qty:                           # EN/VN khác chữ: trùng cỡ + mọi số + SL = KL BOQ -> cần xem (chốt 16.12.2026)
        bt = canon(boq_text)
        sb_, nb_ = sizes(bt), _plain_nums(bt)
        wb_ = words(bt) | words(canon(head or ""))
        fb = []
        for i, it in enumerate(items):
            if it.get("fee") or it.get("acc_of") is not None or not it.get("qty") or abs(it["qty"] - qty) > 1e-6:
                continue
            qt = canon(str(it["text"]))
            sq_ = sizes(qt)
            if sb_ and sq_ and size_check(sb_, sq_) == "ok" and _plain_nums(qt) <= nb_ and (not wb_ or wb_ & words(qt)) and not type_clash(wb_, words(qt)):
                fb.append(i)
        if len(fb) > 1 and wb_:                     # nhiều dòng cùng cỡ + SL: giữ dòng trùng nhiều từ nhất (loại thiết bị)
            ov = [(len(wb_ & words(canon(str(items[i]["text"])))), i) for i in fb]
            mx = max(o for o, _ in ov)
            fb = [i for o, i in ov if o == mx]
        if len(fb) == 1:
            return {"i": fb[0], "score": 0.5, "level": "review", "why": "chữ khác (EN/VN) – khớp cỡ, số và SL = KL BOQ"}
    if not cand:                                   # thiết bị EN/VN: đúng MỘT dòng báo giá cùng công suất (kVA/kW/A) + cùng loại -> cần xem
        bt = canon(boq_text)
        rb = sizes(bt).get("rate")
        wbt = words(bt)
        if rb:
            fr = [i for i, it in enumerate(items) if not it.get("fee") and it.get("acc_of") is None
                  and sizes(canon(str(it["text"]))).get("rate") == rb and wbt & words(canon(str(it["text"])))
                  and not type_clash(wbt, words(canon(str(it["text"]))))]
            if len(fr) == 1:
                return {"i": fr[0], "score": 0.5, "level": "review", "why": "chữ khác (EN/VN) – cùng loại thiết bị và công suất " + ",".join(sorted(rb))}
    items_nos = items
    if cand and not sizes(canon(boq_text)) and sizes(canon(str(items[max(cand)[3]]["text"]))):
        cand_bak, cand = cand, []                  # BOQ không ghi cỡ mà báo giá có cỡ: xét cả nhóm cỡ cùng loại bên dưới
    else:
        cand_bak = None
    if not cand and not sizes(canon(boq_text)):    # BOQ không ghi cỡ, báo giá có nhiều cỡ cùng loại -> đề xuất cỡ nhỏ nhất (cần xem)
        wb_ = words(canon(boq_text)) | words(canon(head or ""))
        bw = words(canon(boq_text))
        pool = []
        for i, it in enumerate(items_nos):
            if it.get("fee") or it.get("acc_of") is not None:
                continue
            qt = canon(str(it["text"]))
            sq_ = sizes(qt)
            k = next((x for x in ("d", "dn", "mm2", "dim") if x in sq_), None)
            if k and bw and bw <= words(qt) and not type_clash(bw, words(qt)):
                v = min(_f(re.split(r"[x/]", x)[0]) for x in sq_[k])
                pool.append((v, k, i))
        if len({(k, v) for v, k, _ in pool}) >= 2 and len({k for _, k, _ in pool}) == 1:
            v, k, i = min(pool)
            return {"i": i, "score": 0.5, "level": "review",
                    "why": f"BOQ không ghi cỡ – đề xuất cỡ nhỏ nhất của báo giá ({items[i]['desc'][:30]}), kiểm lại"}
    if cand_bak and not cand:
        cand = cand_bak
    if not cand:
        return None
    cand.sort(key=lambda x: -x[0])
    s, lvl, why, i = cand[0]
    # BOQ một dòng co/cút không ghi ngang/dọc, báo giá tách co ngang + co dọc khác giá (người dùng chốt 17.12.2026):
    # luôn lấy giá CAO HƠN có thật trong báo giá (an toàn cho dự toán) – KHÔNG bình quân, KHÔNG cộng các loại lại.
    # Luôn "cần xem", lý do liệt kê đủ các giá. BOQ tách riêng co ngang / co dọc -> khớp đúng từng loại (không vào nhánh này).
    if re.search(r"\b(elbow|co|cut)\b", norm(boq_text)) and not re.search(_ORI, norm(boq_text)):
        top = [c for c in cand if c[0] >= s - 0.08]
        ori = [c for c in top if re.search(_ORI, norm(items[c[3]]["text"])) and items[c[3]].get("qty")]
        if len(ori) >= 2 and len({items[c[3]]["price"] for c in ori}) >= 2:
            hi = max(ori, key=lambda c: items[c[3]]["price"])
            opts_ = "; ".join(f"{(items[c[3]].get('desc') or items[c[3]]['text'])[:45]} = {items[c[3]]['price']:,.0f} (SL {items[c[3]]['qty']:g})"
                              for c in ori)
            return {"i": hi[3], "score": round(s, 2), "level": "review", "src": [c[3] for c in ori],
                    "why": "BOQ không ghi ngang/dọc – lấy giá cao hơn (an toàn): " + opts_}
    
    if lvl == "review" and qty:                     # nhiều giá ngang điểm: đúng một dòng có SL = KL BOQ -> chọn dòng đó
        close = [c for c in cand if c[0] > s - 0.05]
        same_q = [c for c in close if items[c[3]].get("qty") and abs(items[c[3]]["qty"] - qty) < 1e-6]
        if len(close) > 1 and len(same_q) == 1 and same_q[0][3] != i:
            s, lvl, why, i = same_q[0]
            why = (why + ", " if why else "") + "SL khớp – chọn giữa các giá gần giống"
    if lvl == "sure":
        close = [c for c in cand if c[1] == "sure" and c[0] > s - 0.1]
        if any(items[c[3]]["price"] != items[i]["price"] for c in close):
            same_q = [c for c in close if qty and items[c[3]].get("qty") and abs(items[c[3]]["qty"] - qty) < 1e-6]
            if len(same_q) == 1:                   # số lượng phân xử (theo skill điền giá gốc (chat Claude))
                s, lvl, why, i = same_q[0]
                why = (why + ", " if why else "") + "SL khớp – chọn giữa các giá gần giống"
            else:
                lvl, why = "review", (why + ", " if why else "") + "có hạng mục báo giá khác gần giống"
    return {"i": i, "score": round(s, 2), "level": lvl, "why": why}


# ------------------------------------------------------------------ kế hoạch theo sheet BOQ
def _code_col(g, hdr):
    for c in range(1, g.max_col + 1):
        if norm(g.value(hdr, c)) == "code1_sys":
            return c
    return None


def _qty_cols(g, hdr, cols):
    """Cột KL WEC (ưu tiên) rồi cột khối lượng của form CĐT – dùng để phân xử bằng số lượng."""
    out = [cols["qtyw"]] if cols.get("qtyw") else []
    for c in range(1, g.max_col + 1):
        v = norm(g.value(hdr, c))
        if c not in out and v and "wec" not in v and any(v.startswith(k) for k in ("khoi luong", "so luong", "quantity", "qty")):
            out.append(c)
    return out


def short_date(date):
    """'16.12', '16/12/2026' -> '16.12'."""
    m = re.match(r"\s*(\d{1,2})[./-](\d{1,2})", str(date or ""))
    return f"{int(m.group(1)):02d}.{int(m.group(2)):02d}" if m else str(date or "").strip()


def _cpt(s):
    """'Alpha Beta' / 'ALPHABETA' / 'alpha-beta' -> 'alphabeta' (so tên NCC/hãng không phân biệt dấu, khoảng trắng)."""
    return re.sub(r"[^a-z0-9]", "", norm(str(s or "")))


_COUNTRY = re.compile(r"^(viet ?nam|vn|han quoc|korea|trung quoc|china|prc|nhat( ban)?|japan|thai ?lan|thailand|malaysia|indonesia|"
                      r"singapore|dai loan|taiwan|an do|india|duc|germany|y|italy|phap|france|anh|uk|my|usa|us|eu|g7|chau au|europe|"
                      r"tay ban nha|spain|tho nhi ky|turkey|thuy dien|sweden|dan mach|denmark|uc|australia|asean|nhap khau|import(ed)?|"
                      r"oem|tuong duong|equivalent|n/?a|-)$")
_BRAND_IN = re.compile(r"(?:\bhang(?: sx| san xuat)?|\bnhan hieu|\bthuong hieu|\bbrand|\bmake|\bmanufacturer)\s*[:：]\s*([a-z0-9][a-z0-9&.\- ]{1,24})")


def item_brand(it):
    """Hãng của MỘT dòng báo giá: cột Hãng/Brand (bỏ xuất xứ: 'HANGX / Korea' -> 'HANGX', 'Việt Nam' -> '') ; không có cột thì
    'Hãng: X' / 'Brand: X' trong mô tả. Trả chữ IN HOA, '' nếu không biết."""
    if "_brand" in it:
        return it["_brand"]
    b = ""
    for part in re.split(r"[/,;(\n]|\s-\s", str(it.get("brand") or "")):
        p = part.strip(" .)-")
        if p and not _COUNTRY.match(norm(p)) and not re.fullmatch(r"[\d\W]+", p):
            b = p
            break
    if not b:
        txt = str(it.get("text") or it.get("desc") or "")
        m = _BRAND_IN.search(norm(txt))
        if m:
            w = m.group(1).split()[:2]
            if w and not _COUNTRY.match(" ".join(w)):
                b = " ".join(w)
    it["_brand"] = b.strip().upper()[:20]
    return it["_brand"]


def _distinct_ncc(ncc, brand):
    """NCC là đại lý/nhà phân phối khác hãng (NCC ABT bán hãng HANGX) -> True ; NCC chính là hãng (HANGX / HANGX VIỆT NAM) -> False."""
    a, b = _cpt(ncc), _cpt(brand)
    return bool(a and b and a not in b and b not in a)


def _label_parts(text):
    """'ABT/ HANGX-08.12(2%)(VE)' -> ['abt', 'hangx'] ; 'ALPHABETA-08.12' -> ['alphabeta']."""
    t = re.split(r"\s*-\s*\d{1,2}[./]\d{1,2}", str(text or ""))[0]
    return [p for p in (_cpt(x) for x in t.split("/")) if p]


def _ncc_names(ncc, aliases=()):
    """Các cách viết tên của NCC này: tên gõ, tên đọc từ báo giá (tên công ty, tên miền email), chữ cái đầu (ALPHA BETA TRADING -> ABT)."""
    out = set()
    for a in [ncc, *(aliases or ())]:
        if not a:
            continue
        out.add(_cpt(a))
        w = [x for x in re.split(r"[^a-z0-9]+", norm(str(a))) if x]
        if len(w) >= 2:
            out.add("".join(x[0] for x in w))
    return {x for x in out if len(x) >= 2}


def label_owner(text, ncc, brand, aliases=()):
    """Nhãn cũ thuộc NCC này? 'ncc' = có tên NCC (mọi cách viết) ; 'brand' = nhãn chỉ ghi hãng, không có NCC khác ; None."""
    parts = _label_parts(text)
    if not parts:
        return None
    names = _ncc_names(ncc, aliases)
    if any(p in names or any(min(len(p), len(n)) >= 5 and (p.startswith(n) or n.startswith(p)) for n in names) for p in parts):
        return "ncc"                                 # ALPHABETA ~ ALPHA BETA TRADING (tên ngắn >= 5 chữ mới so đầu chuỗi)
    b = _cpt(brand)
    if b and len(parts) == 1 and parts[0] == b:
        return "brand"
    return None


def make_label(brand, date, ncc="", multi=False, discount=None, suffix=""):
    """Nhãn NCC: HÃNG-dd.mm ; multi (NCC chỉ là đại lý của hãng, hoặc >=2 NCC cùng hãng – plan_sheet quyết) -> NCC/HÃNG-dd.mm ;
    chiết khấu (chỉ khi người dùng nêu) -> đuôi (2%) ; hậu tố (VE) nếu có."""
    lab = f"{str(brand).strip().upper()}-{short_date(date)}"
    if ncc and multi and norm(ncc) != norm(brand):
        lab = f"{str(ncc).strip().upper()}/{lab}"
    if discount not in (None, "", 0):
        lab += f"({float(str(discount).replace(',', '.')):g}%)"
    return lab + (str(suffix).strip() if suffix else "")


def _fnum(p):
    return str(int(p)) if float(p).is_integer() else repr(float(p))


_ACC = re.compile(r"^\W*(\d+\W+)?(khop noi nhanh|bo khop noi nhanh|auto ?coupling|de khop noi|vo mba|vo may bien ap|vo bao ve mba|vo tu cho mba|vo tu mba|vo tu cho may bien ap|bo nguon phu|nguon phu)\b")


# THÀNH PHẦN của cùng một thiết bị (người dùng duyệt 17.12.2026): bộ phụ kiện lắp đặt, phí hiệu chuẩn / kiểm định đồng hồ…
# ghi NGAY DƯỚI thiết bị, CÙNG SL, tính theo cái/bộ -> cộng vào giá thiết bị. Phí chung cả lô (vận chuyển, bốc xếp, giao hàng,
# đóng gói…) hoặc ĐVT lô/gói/hệ thống vẫn là PRELIM. Hàng bán lẻ đứng riêng (VD "Mặt bích DN100") không gộp.
_COMP = re.compile(r"\b(bo phu kien|phu kien (lap dat|di kem|kem theo|cho)|bo lap dat|vat tu lap dat (di kem|cho)|installation kit|fitting kit|"
                   r"accessor(y|ies)( kit| for)|phi hieu chuan|hieu chuan|calibration|phi kiem dinh|kiem dinh|tem kiem dinh|chung nhan kiem dinh)\b")
_COMP_GEN = re.compile(r"\b(van chuyen|boc xep|boc do|giao hang|dong goi|delivery|freight|transport(ation)?|packing|cuoc|toan bo|he thong|tron goi)\b")
_LOT_UNIT = re.compile(r"^(lo|goi|he thong|ht|ls|lot|tron goi|set he thong)$")


def _comp_line(it):
    d = " " + norm(it["desc"]) + " "
    return bool(_COMP.search(d)) and not _COMP_GEN.search(d) and not _LOT_UNIT.match(norm(it.get("unit") or "").strip(" ."))


# (17.12.2026, theo skill điền giá gốc – phần PCCC/FM200) phụ kiện KHÔNG có dòng BOQ riêng, ghép THEO TÊN vào thiết bị:
#   ắc quy -> tủ điều khiển (2 ắc quy/tủ: '+2*giá'); đế đầu báo -> đầu báo; các món chung của cụm bình (đồng hồ áp, van/bộ
#   kích hoạt, công tắc áp, ống đồng, ống góp, van 1 chiều, ống mềm, kẹp bình…) -> chia đều cho số bình '+(a+b+c)/n'.
# Chỉ khi BOQ KHÔNG có dòng cho món đó (BOQ có thì để khớp bình thường). Luôn "cần xem".
_NAMED_ACC = [
    (re.compile(r"\b(ac quy|battery|batteries)\b"), re.compile(r"\b(tu (dieu khien|trung tam|bao chay|xa khi)|control panel|panel|fire alarm panel|tu)\b")),
    (re.compile(r"\b(de dau bao|de cam bien|detector base|base)\b"), re.compile(r"\b(dau bao|detector)\b")),
]
_POOL_ACC = re.compile(r"\b(dong ho ap|pressure gauge|van kich hoat|bo kich hoat|actuator|cong tac ap|pressure switch|ong dong|copper tube|"
                       r"ong gop|manifold|van 1 chieu|van mot chieu|check valve|ong mem|ong noi mem|flexible hose|discharge hose|hose|kep binh|"
                       r"cylinder bracket|cylinder clamp|clamp|gia do binh|solenoid)\b")
_CYL = re.compile(r"\b(binh|cylinder)\b.*\b(fm.?200|hfc|novec|inergen|co2|khi|gas|\d+(\.\d+)? ?(kg|l|lit))\b|\b(fm.?200|novec|inergen)\b.*\b(binh|cylinder)\b")


def mark_named_accessories(items, boq_text=""):
    boq = " " + norm(boq_text) + " "
    free = lambda i: items[i].get("acc_of") is None and not items[i].get("fee") and not items[i].get("acc")
    for i, it in enumerate(items):
        d = " " + norm(it["desc"]) + " "
        if not free(i) or not it.get("qty"):
            continue
        for rx_acc, rx_main in _NAMED_ACC:
            mm = rx_acc.search(d)
            if not mm or mm.start() > 6 or rx_acc.search(boq):   # tên phải BẮT ĐẦU bằng phụ kiện; BOQ có dòng riêng -> không gộp
                continue
            mains = [j for j, x in enumerate(items) if j != i and x.get("acc_of") is None and not x.get("fee") and x.get("qty")
                     and rx_main.search(" " + norm(x["desc"]) + " ") and not rx_acc.search(" " + norm(x["desc"]) + " ")]
            tot = sum(items[j]["qty"] for j in mains)
            if not mains:
                continue
            if len(mains) == 1 and abs(it["qty"] / items[mains[0]]["qty"] - round(it["qty"] / items[mains[0]]["qty"])) < 1e-6:
                k = round(it["qty"] / items[mains[0]]["qty"])
                tg = [(mains[0], k)]
            elif abs(it["qty"] - tot) < 1e-6:
                tg = [(j, 1) for j in mains]          # đế: SL = tổng SL các loại đầu báo -> mỗi đầu báo 1 đế
            else:
                continue
            it["acc_of"] = tg[0][0]
            for j, k in tg:
                items[j].setdefault("acc", []).append(i)
                if k != 1:
                    items[j].setdefault("acc_k", {})[i] = k
            break
    # món chung cụm bình
    cyl = [j for j, x in enumerate(items) if x.get("qty") and x.get("acc_of") is None and not x.get("fee") and _CYL.search(norm(x["desc"]))
           and not _POOL_ACC.search(norm(x["desc"]))]
    if not cyl:
        return
    pool = [i for i, x in enumerate(items) if free(i) and i not in cyl and x.get("qty") and min(cyl) <= i <= max(cyl) + 20
            and _POOL_ACC.search(" " + norm(x["desc"]) + " ")
            and not (_POOL_ACC.search(" " + norm(x["desc"]) + " ").group(1) in boq)]
    if not pool:
        return
    n = sum(items[j]["qty"] for j in cyl)
    for i in pool:
        items[i]["acc_of"] = cyl[0]
    for j in cyl:
        items[j]["acc_pool"] = (pool, n)


def mark_accessories(items):
    """Phụ kiện đi kèm (chốt 16.12.2026, theo cách điền của người dùng): dòng "Khớp nối nhanh / Auto coupling" NGAY DƯỚI
    một hạng mục chính, cùng SL -> cộng vào giá hạng mục đó =(bơm+khớp nối), luôn "cần xem"; không khớp riêng vào BOQ."""
    for i in range(1, len(items)):
        it, pv = items[i], items[i - 1]
        if not _ACC.match(norm(it["desc"])) and _comp_line(it):
            # thành phần / phí gắn thiết bị: thiết bị chính = dòng ngay trên (hoặc thiết bị mà dòng ngay trên đã gộp vào)
            m = pv.get("acc_of") if pv.get("acc_of") is not None and _comp_line(pv) else i - 1
            main = items[m]
            if (main.get("acc_of") is None and not main.get("fee") and not _comp_line(main) and not _ACC.match(norm(main["desc"]))
                    and it.get("qty") and main.get("qty") and abs(it["qty"] - main["qty"]) < 1e-6):
                it["acc_of"], it["fee"] = m, False
                main.setdefault("acc", []).append(i)
            continue
        if not _ACC.match(norm(it["desc"])):
            continue
        ra = sizes(canon(it["desc"])).get("rate")
        if ra:                                     # phụ kiện ghi công suất ("vỏ tủ cho MBA 630kVA") -> hạng mục chính cùng công suất phía trên
            hit = [j for j in range(i - 1, max(-1, i - 7), -1) if not items[j].get("fee") and items[j].get("acc_of") is None
                   and not _ACC.match(norm(items[j]["desc"])) and sizes(canon(items[j]["desc"])).get("rate") == ra
                   and (not it.get("qty") or not items[j].get("qty") or it["qty"] == items[j]["qty"])]
            if len(hit) == 1:
                it["acc_of"] = hit[0]
                items[hit[0]].setdefault("acc", []).append(i)
                continue
        if (not pv.get("fee") and not _ACC.match(norm(pv["desc"])) and pv.get("acc_of") is None
                and (not it.get("qty") or not pv.get("qty") or it["qty"] == pv["qty"])):
            it["acc_of"] = i - 1
            pv.setdefault("acc", []).append(i)
            continue
        # SL phụ kiện = tổng SL các hạng mục liền trên (VD vỏ MBA SL 3 = MBA 630kVA x2 + 800kVA x1) -> cộng cho từng hạng mục
        run, cum, j = [], 0, i - 1
        while j >= 0 and it.get("qty") and cum < it["qty"]:
            x = items[j]
            if x.get("fee") or _ACC.match(norm(x["desc"])) or x.get("acc_of") is not None or not x.get("qty"):
                break
            run.append(j)
            cum += x["qty"]
            j -= 1
        if len(run) >= 2 and abs(cum - it["qty"]) < 1e-6:
            it["acc_of"] = run[0]
            for j in run:
                items[j].setdefault("acc", []).append(i)


def price_formula(p, factor=None, div=None, rate=None, mult=None, add=None, k=None):
    """Số gốc dạng công thức, KHÔNG ROUND/MAX: =25000 ; nhân PRELIM: =25000*1.05 ; quy đổi đơn vị: =580000/8 (=580000/8*1.05);
    ngoại tệ: =45*26200 (giá USD x tỷ giá); hệ số người dùng nêu (nhập khẩu…): =45*26200*1.69.
    k: cáp N x giá 1 lõi / M sợi (18.12.2026): =139495*3 (=139495*3*1.05)."""
    body = _fnum(p)
    if k and k != 1:
        body += "*" + _fnum(k)
    if add:                                        # phụ kiện đi kèm cộng vào: =(15000000+2500000)*1.02
        body += "".join("+" + _add_term(a)[0] for a in add)
        if rate or div or (factor and factor != 1) or (mult and mult != 1):
            body = "(" + body + ")"
    if rate:
        body += "*" + _fnum(rate)
    if div:
        body += "/" + _fnum(div)
    for f_ in (factor, mult):
        if f_ and f_ != 1:
            body += "*" + _fnum(f_)
    return "=" + body


def _add_term(a):
    """Phụ kiện cộng vào giá: số -> '+a'; ('k', 2, p) -> '+2*p' (2 ắc quy/tủ); ('pool', [a, b, c], 9) -> '+(a+b+c)/9'
    (món chung của cụm bình chia đều cho số bình – theo skill điền giá gốc)."""
    if isinstance(a, (tuple, list)) and a and a[0] == "k":
        return f"{_fnum(a[1])}*{_fnum(a[2])}", a[1] * a[2]
    if isinstance(a, (tuple, list)) and a and a[0] == "pool":
        return "(" + "+".join(_fnum(x) for x in a[1]) + f")/{_fnum(a[2])}", sum(a[1]) / a[2]
    return _fnum(a), a


def price_value(p, factor=None, div=None, rate=None, mult=None, add=None, k=None):
    return (p + sum(_add_term(a)[1] for a in (add or ()))) * (k or 1) * (rate or 1) / (div or 1) * (factor or 1) * (mult or 1)


def plan_sheet(g, items, ncc, date, opts=None):
    """opts: brand (hãng dùng khi dòng báo giá KHÔNG ghi hãng – nhãn theo hãng từng hạng mục; trống -> hãng nhiều dòng nhất, không có -> tên NCC), discount, suffix,
    update (báo giá cập nhật: ghi đè cột cũ của NCC/hãng này)."""
    opts = opts or {}
    cols = detect(g)
    out = {"sheet": g.name, "ok": False, "writes": [], "labels": [], "info": [], "unmatched": [], "cables": []}
    if not cols or not cols.get("unit") or not cols.get("desc") or not cols["SUPP"]:
        return out
    out["ok"] = True
    U, D, first, supp = cols["unit"], cols["desc"], cols["first"], cols["SUPP"]
    cc = _code_col(g, cols["hdr"])
    qcols = _qty_cols(g, cols["hdr"], cols)

    def item_row(r):
        u = g.value(r, U)
        return not (u is None or str(u).strip() in ("", "…", "..."))

    def empty(r, c):
        return g.value(r, c) is None and g.formula(r, c) is None

    def qty_of(r):
        for c in qcols:
            v = g.value(r, c)
            if is_num(v) and v > 0:
                return v
        return None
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
    groups, cur, head_txt, prev_head = [], {"head": None, "rows": []}, "", False
    for r in range(first, end + 1):
        unit, desc = g.value(r, U), g.value(r, D)
        if not item_row(r):
            if desc is not None and str(desc).strip():
                if cur["rows"] or cur["head"]:
                    groups.append(cur)
                cur = {"head": r, "rows": []}
                # tiêu đề song ngữ 2 hàng liền nhau ("Motorised damper (MD)" / "Van gió đóng mở bằng động cơ") -> ghép cả hai
                head_txt = (head_txt + "\n" + str(desc)) if prev_head else str(desc)
                prev_head = True
            else:
                prev_head = False
            continue
        prev_head = False
        cur["rows"].append((r, str(desc or ""), head_txt))
    groups.append(cur)
    keys = [k for k in (norm(ncc), norm(opts.get("brand") or "")) if k]
    ubrand, aliases = (opts.get("brand") or "").strip(), opts.get("aliases") or ()
    qb = Counter(item_brand(it) for it in items if item_brand(it))
    q_brand = qb.most_common(1)[0][0] if qb else ""

    def brand_of(it):                                # hãng trên nhãn của MỘT hạng mục báo giá
        return item_brand(it) or ubrand or q_brand or ncc

    # NCC CÓ HÃNG RIÊNG trong báo giá (hãng X báo kèm hãng Y) -> hãng khác chỉ ghi HÃNG-dd.mm ; NCC CHỈ LÀ ĐẠI LÝ -> NCC/HÃNG-dd.mm
    # (chốt 17.12.2026, khớp toàn bộ nhãn BOQ người dùng điền bằng skill)
    names_ = _ncc_names(ncc, aliases)
    own_brand = any(_cpt(b_) in names_ or any(len(n) >= 4 and (n in _cpt(b_) or _cpt(b_) in n) for n in names_) for b_ in qb)

    def dealer(b):
        return not own_brand and _distinct_ncc(ncc, b)

    def owner(text, brands):
        return next((o for o in (label_owner(text, ncc, b, aliases) for b in brands) if o), None)

    for gr in groups:
        hits, nsr = [], []
        for r, desc, head in gr["rows"]:
            if VTP.search(norm(desc)):
                continue                                   # Phần F: không điền giá NCC vào dòng vật tư phụ
            text = (head + " " + desc) if (is_spec_only(desc) or len(words(desc)) <= 1) else desc
            code = str(g.value(r, cc) or "").strip() if cc else ""
            lines = [ln for ln in str(desc).split("\n") if ln.strip()]
            if text != desc:
                lines = [head.split("\n")[0] + " " + str(desc)]
            # CÁP ĐIỆN (18.12.2026): dòng cáp rõ vật liệu đi theo quy tắc cáp riêng, KHÔNG rơi về cách khớp chung
            cp = cable_price(text, items, opts.get("interp_cable"), opts.get("extrap_cable")) \
                if unit_class(g.value(r, U)) in ("dai", None) else None
            if cp is not None:
                if cp["kind"] == "nocable":
                    continue
                cab = {"row": r, "boq": str(desc)[:90], "key": cp["key"], "mat": cp["mat"], "n": cp["n"], "s": cp["s"], "m": cp["m"],
                       "kind": cp["kind"], "why": cp["why"],
                       "old": [(col_letter(c), g.value(r, c)) for c in supp if isinstance(g.value(r, c), (int, float))]}
                if cp["kind"] in ("exact", "1c"):
                    cab["price"], cab["k"] = items[cp["i"]]["price"], cp["k"]
                    hits.append((r, desc, {"i": cp["i"], "score": 1.0, "level": "review" if cp["dup"] else "sure", "k": cp["k"], "cab": True,
                                           "why": cp["why"] + (", báo giá có nhiều giá cho cùng loại – kiểm tra" if cp["dup"] else "")}))
                elif cp["kind"] in ("interp", "extrap"):
                    cab["formula"] = cp["formula"]
                    nsr.append((r, desc, (cp["formula"], cp["value"], cp["why"], cp["src"])))
                right = cab["price"] * cab["k"] if "price" in cab else None
                fs_ = {1.0, float(opts.get("mult") or 1)} if str(opts.get("mult") or "").replace(".", "", 1).isdigit() else {1.0}
                for cl, v in cab["old"]:             # soát lệch quy ước: "4x1C" đang dùng giá cáp 4 lõi (hoặc ngược lại)
                    if cp.get("alt") and any(abs(v - cp["alt"][0] * f) <= 0.5 for f in fs_) and \
                            not (right and any(abs(v - right * f) <= 0.5 for f in fs_)):
                        cab["lech"] = f"{cl}{r} = {v:,.0f} đang theo {cp['alt'][1]} – LỆCH QUY ƯỚC (đúng: {cp['why']})"
                        out["info"].append(cab["lech"] + " – sửa bằng chế độ Báo giá cập nhật hoặc sửa tay")
                out["cables"].append(cab)
                continue
            m = best_match(text, code or None, items, lines, qty_of(r), head)
            if m:
                hits.append((r, desc, m))
        ns = nsr                                     # nội suy / ngoại suy cáp – CHỈ khi người dùng cho phép (opts interp_cable / extrap_cable)
        if not hits and not ns:
            continue
        lo = gr["head"] if gr["head"] is not None else max(first, gr["rows"][0][0] - 1)
        hi = gr["rows"][-1][0]
        ncc_col_ns = norm(opts.get("interp_col") or "").replace(" ", "") in ("ncc", "cotncc")
        if ns and not ncc_col_ns:                    # nội suy: người dùng gõ cột KHÁC cột NCC (VD V, SUPP5)
            ic = interp_column(opts.get("interp_col"), supp)
            if ic is None:
                out["info"].append(f"Nhóm dòng {lo}–{hi}: {len(ns)} ô nội suy được – chưa nhập cột ghi giá nội suy, không ghi")
            else:
                Li, nlab = col_letter(ic), {}
                for r, desc, (f_, v_, why_, src_) in ns:
                    if not empty(r, ic):
                        out["info"].append(f"{Li}{r}: đã có dữ liệu – không ghi giá nội suy")
                        continue
                    out["writes"].append({"addr": f"{Li}{r}", "row": r, "value": v_, "formula": f_, "_div": None,
                                          "group": f"{g.name}|NS|{lo}", "sure": True, "interp": True, "score": 0, "why": why_,
                                          "_bq": None, "boq": desc[:90], "quote": "nội suy từ " + " / ".join(x["desc"][:40] for x in src_),
                                          "qref": ", ".join(x["ref"] for x in src_), "brand": src_[0]["brand"], "note": "NS: " + why_,
                                          "overwrite": False, "old": None, "_item": None})
                    x = r - 1
                    while x >= lo and item_row(x):
                        x -= 1
                    a = f"{Li}{x}"
                    if x < lo or a in nlab:
                        if a in nlab and nlab[a]:
                            nlab[a]["for"].append(f"{Li}{r}")
                        continue
                    if not empty(x, ic):
                        nlab[a] = None
                        continue
                    nlab[a] = {"addr": a, "text": make_label(brand_of(src_[0]), date, ncc,
                                                             dealer(brand_of(src_[0])), None, "(NS)"),
                               "group": f"{g.name}|NS|{lo}", "for": [f"{Li}{r}"], "overwrite": False}
                out["labels"] += [lb for lb in nlab.values() if lb]
            ns = []
        if not hits and not ns:
            continue

        label_rows = [r for r in range(lo, hi + 1) if not item_row(r)]
        col, overwrite = None, False
        if opts.get("update") and keys:              # báo giá cập nhật: cột đã có nhãn của NCC này (mọi cách viết tên), không thì nhãn chỉ ghi hãng
            hb = list(dict.fromkeys([ubrand] + [brand_of(items[m["i"]]) for _, _, m in hits]))
            own = {c: {owner(g.value(r, c), hb) for r in label_rows if isinstance(g.value(r, c), str)} for c in supp}
            col = next((c for c in supp if "ncc" in own[c]), None) or next((c for c in supp if "brand" in own[c]), None)
            overwrite = col is not None
            if col is None:
                out["info"].append(f"Nhóm dòng {lo}–{hi}: chưa có cột của {ncc} – ghi vào cột SUPP trống mới")
        if col is None:                              # SUPP thấp nhất trống ở MỌI dòng hạng mục của nhóm + ô tiêu đề nhóm
            for c in supp:
                if all(empty(r, c) for r, _, _ in gr["rows"]) and (gr["head"] is None or empty(gr["head"], c)):
                    col = c
                    break
        if col is None:
            out["info"].append(f"Nhóm dòng {gr['rows'][0][0]}–{hi}: hết cột SUPP trống – không ghi ({len(hits)} dòng khớp)")
            continue
        # HÃNG THEO TỪNG HẠNG MỤC (chốt 17.12.2026, như skill điền giá gốc: nhãn = hãng của dòng báo giá được khớp):
        # hãng ghi ở dòng báo giá > hãng người dùng gõ > hãng nhiều dòng nhất của báo giá > tên NCC
        def multi_of(b):                             # hãng này đã có nhãn của NCC khác trong nhóm
            up = str(b).strip().upper()
            return any(c != col and isinstance(g.value(r, c), str) and re.search(r"(^|/)\s*" + re.escape(up) + r"\s*-\s*\d", g.value(r, c).upper())
                       for c in supp for r in label_rows)
        gid = f"{g.name}|{gr['head'] or gr['rows'][0][0]}"
        L = col_letter(col)
        for r, desc, m in list(hits):
            it = items[m["i"]]
            note = ""
            old = g.formula(r, col) or g.value(r, col)
            ub, uq = unit_class(g.value(r, U)), unit_class(it.get("unit"))
            div = unit_conv(g.value(r, U), it)
            unit_bad = bool(ub and uq and ub != uq) and not div
            why = m["why"]
            if div:
                pk = it["pack"]
                why = (why + ", " if why else "") + (f"quy đổi: 1 {it.get('unit') or 'cây'} = {div:g} m -> giá ÷ {div:g}" if pk["kind"] == "len"
                                                     else f"quy đổi: 1 {it.get('unit') or 'tấm'} = {div:g} m2 -> giá ÷ {div:g}")
            elif unit_bad:
                why = (why + ", " if why else "") + f"ĐVT khác: BOQ {g.value(r, U)} / báo giá {it.get('unit')} (báo giá không ghi quy cách để quy đổi)"
            rate = (opts.get("rate") or None) if it.get("cur") else None
            if it.get("cur") and not rate:
                why = (why + ", " if why else "") + f"giá {it['cur']} – chưa nhập tỷ giá"
            acc = [items[j]["price"] if it.get("acc_k", {}).get(j, 1) == 1 else ("k", it["acc_k"][j], items[j]["price"])
                   for j in it.get("acc", ())]
            if it.get("acc_pool"):                       # món chung cụm bình chia đều cho số bình
                js_, n_ = it["acc_pool"]
                acc.append(("pool", [items[j]["qty"] * items[j]["price"] for j in js_], n_))
                for j in js_:
                    items[j]["_used"] = True
            for j in it.get("acc", ()):
                items[j]["_used"] = True                # phụ kiện đã cộng vào thiết bị này
            if acc:
                why = (why + ", " if why else "") + "cộng phụ kiện / thành phần đi kèm dòng dưới báo giá: " + "; ".join(items[j]["desc"][:40] for j in it["acc"])
            fml, val = price_formula(it["price"], None, div, rate, opts.get("mult"), acc, m.get("k")), price_value(it["price"], None, div, rate, opts.get("mult"), acc, m.get("k"))
            for j_ in m.get("src", ()):                   # co ngang/co dọc: các giá đã liệt kê ở lý do
                items[j_]["_used"] = True
            out["writes"].append({"addr": f"{L}{r}", "row": r, "value": val, "formula": fml,
                                  "_div": div, "_rate": rate, "_acc": acc, "_k": m.get("k"), "_cab": bool(m.get("cab")),
                                  "group": gid, "sure": m["level"] == "sure" and not unit_bad and not (it.get("cur") and not rate) and not acc,
                                  "score": m["score"],
                                  "why": why,
                                  "_bq": qty_of(r),
                                  "boq": desc[:90], "quote": it["desc"][:90], "qref": it["ref"], "brand": it["brand"], "_lb": brand_of(it),
                                  "note": note, "overwrite": bool(overwrite and old is not None), "old": old, "_item": m["i"], "_oldv": g.value(r, col)})
            it["_used"] = True
            bq = qty_of(r)
            if it.get("qty") and bq and abs(it["qty"] * (div or 1) - bq) > 1e-6 and not m.get("cab"):   # cáp: SL chỉ tham khảo
                w_ = out["writes"][-1]                 # chỉ ghi chú, không đổi mức chắc chắn
                w_["why"] = (w_["why"] + ", " if w_["why"] else "") + f"SL báo giá {it['qty'] * (div or 1):g} ≠ KL BOQ {bq:g}"
        for r, desc, (f_, v_, why_, src_) in ns:   # nội suy ghi vào CỘT CỦA NCC này (mặc định – biết giá lấy của NCC nào)
            if not empty(r, col) and not overwrite:
                out["info"].append(f"{L}{r}: đã có dữ liệu – không ghi giá nội suy")
                continue
            out["writes"].append({"addr": f"{L}{r}", "row": r, "value": v_, "formula": f_, "_div": None, "group": gid,
                                  "sure": True, "interp": True, "score": 0, "why": why_, "_bq": None, "boq": desc[:90],
                                  "quote": "nội suy từ " + " / ".join(x["desc"][:40] for x in src_),
                                  "qref": ", ".join(x["ref"] for x in src_), "brand": src_[0]["brand"], "_lb": brand_of(src_[0]), "note": "NS: " + why_,
                                  "overwrite": bool(overwrite and not empty(r, col)), "old": g.formula(r, col) or g.value(r, col), "_item": None,
                                  "_oldv": g.value(r, col)})
            hits.append((r, desc, None))
        # nhãn: hàng KHÔNG phải dòng hạng mục, gần nhất phía trên mỗi dòng giá (dòng giá liền nhau dùng chung một nhãn)
        labels, wby = {}, {w["addr"]: w for w in out["writes"] if w["group"] == gid}
        for r, _, _ in hits:
            x = r - 1
            while x >= lo and item_row(x):
                x -= 1
            if x < lo or x < first - 1:
                out["info"].append(f"{L}{r}: không có hàng trống phía trên để ghi nhãn")
                continue
            a = f"{L}{x}"
            if a not in labels:
                cur_v = g.formula(x, col) or g.value(x, col)
                ow = overwrite and isinstance(cur_v, str) and owner(cur_v, hb if opts.get("update") else [ubrand]) is not None
                if cur_v is not None and not ow:
                    out["info"].append(f"{a}: ô nhãn đã có dữ liệu – không ghi nhãn")
                    labels[a] = None
                    continue
                labels[a] = {"addr": a, "text": "", "group": gid, "for": [], "overwrite": bool(ow)}
            if labels[a]:
                labels[a]["for"].append(f"{L}{r}")
        for lb in labels.values():                   # một nhãn cho cụm dòng giá liền nhau: hãng nhiều dòng nhất (hòa: dòng trên cùng)
            if not lb:
                continue
            ws_ = [wby[a] for a in lb["for"] if a in wby]
            cnt = Counter(w["_lb"] for w in ws_)
            b = max(cnt, key=lambda k: (cnt[k], -[w["_lb"] for w in ws_].index(k))) if cnt else (ubrand or q_brand or ncc)
            lb["text"] = make_label(b, date, ncc, multi_of(b) or dealer(b), opts.get("discount"), opts.get("suffix"))
            lb["brand"] = b
            for w in ws_:                            # dòng khác hãng với nhãn của cụm -> ghi chú "Hãng: …" ở ô giá
                if _cpt(w["_lb"]) != _cpt(b) and not w.get("interp"):
                    w["note"] = (w["note"] + "; " if w["note"] else "") + f"Hãng: {w['_lb']}"
        out["labels"] += [lb for lb in labels.values() if lb]
        hit_rows = {r for r, _, _ in hits} | {w["row"] for w in out["writes"] if w.get("interp")}
        for r, desc, _ in gr["rows"]:              # cùng nhóm với giá NCC này mà chưa khớp -> việc cho Claude
            if r not in hit_rows and not VTP.search(norm(desc)):
                out["unmatched"].append({"addr": f"{L}{r}", "row": r, "boq": str(desc)[:200], "group": gid})
    return out


_UNIT_CLS = [  # nhóm ĐVT tương đương (chốt 16.12.2026: ĐVT khác nhóm -> "cần xem")
    ("dai", r"m|md|met|m dai|lm|meter|metre|mtr|m1"), ("dt", r"m2|sqm|met vuong"), ("tt", r"m3|met khoi|khoi"),
    ("cai", r"cai|chiec|pcs|pc|ea|each|no|nos|nr|unit|units|bo|set|sets|cum|qua|con|chiec cai|thiet bi"),
    ("goi", r"lot|lots|ls|l s|goi|tron goi|ht|he|he thong|system|job|item|cong trinh"),
    ("cay", r"cay|thanh|length|ong"), ("cuon", r"cuon|roll|coil"), ("tam", r"tam|sheet|panel"),
    ("kg", r"kg|kgs|kilogram"), ("tan", r"tan|ton|tons"), ("lit", r"lit|lít|litre|liter|l"),
]


def unit_class(u):
    t = norm(str(u or "").replace("²", "2").replace("³", "3")).strip(" .")
    if not t:
        return None
    for k, rx in _UNIT_CLS:
        if re.fullmatch(rf"(?:{rx})", t):
            return k
    return None


# ---- quy đổi đơn vị theo QUY CÁCH ĐÓNG GÓI ghi trong báo giá (chốt 16.12.2026, người dùng yêu cầu):
#  báo giá tính theo cây/ống/thanh/cuộn và ghi "1 cây = 8m", "cây 5,8m", "dài 6m", "L=4m", "8m/cây", "cuộn 15m" -> BOQ tính m:
#  giá/m = giá ÷ chiều dài (ghi công thức =580000/8). Báo giá theo tấm ghi kích thước (1220x2440, 1,22x2,44m) -> BOQ m2: giá ÷ diện tích.
_NUMP = r"(\d+(?:[.,]\d+)?)"
_PACK_LEN = [
    re.compile(r"\b1\s*(?:cay|ong|thanh|cuon|roll|coil)\s*(?:=|la|dai|:)\s*" + _NUMP + r"\s*(?:m|met)\b(?![m23²³])"),
    re.compile(r"\b(?:cay|ong|thanh|cuon|roll|coil|chieu dai|dai|length|l)\s*(?:=|:|dai|/)?\s*" + _NUMP + r"\s*(?:m|met)\b(?![m23²³])"),
    re.compile(_NUMP + r"\s*(?:m|met)\s*/\s*(?:cay|ong|thanh|cuon|roll|coil)\b"),
]
_PACK_AREA = re.compile(r"\b(?:tam\s*)?" + _NUMP + r"\s*(mm|m)?\s*x\s*" + _NUMP + r"\s*(mm|m)\b")


def _f(x):
    return float(str(x).replace(",", "."))


def pack_info(it):
    """Đọc quy cách đóng gói của hạng mục báo giá; gắn it['pack'] = {'kind': 'len'|'area', 'val': số, 'txt': cụm chữ}
    và bỏ cụm đó khỏi it['text'] (tránh số chiều dài/kích thước tấm làm lệch phép khớp kích thước/số)."""
    cls = unit_class(it.get("unit"))
    if cls not in ("cay", "cuon", "tam", None):
        return it
    t = norm(it["text"])
    if cls in ("cay", "cuon", None):
        vals, hit = set(), None
        for rx in _PACK_LEN:
            for m in rx.finditer(t):
                v = _f(m.group(1))
                if 0.5 <= v <= 1000:
                    vals.add(v)
                    hit = hit or m.group(0)
        if len(vals) == 1 and (cls or re.search(r"\b(cay|ong|thanh|cuon|roll|coil)\b", t)):
            it["pack"] = {"kind": "len", "val": vals.pop(), "txt": hit}
    if cls in ("tam", None) and "pack" not in it:
        m = _PACK_AREA.search(t)
        if m and (cls == "tam" or "tam" in t):
            a, b = _f(m.group(1)), _f(m.group(3))
            u = m.group(4) or m.group(2) or "mm"
            area = a * b / 1e6 if u == "mm" else a * b
            if 0.05 <= area <= 50:
                it["pack"] = {"kind": "area", "val": round(area, 4), "txt": m.group(0)}
    if "pack" in it:
        it["text"] = re.sub(re.escape(it["pack"]["txt"]), " ", t, count=1)
    return it


def unit_conv(boq_unit, it):
    """Hệ số chia giá báo giá để ra đơn vị BOQ (None: không cần / không quy đổi được)."""
    ub, uq, pk = unit_class(boq_unit), unit_class(it.get("unit")), it.get("pack")
    if not pk or ub == uq:
        return None
    if pk["kind"] == "len" and ub == "dai":
        return pk["val"]
    if pk["kind"] == "area" and ub == "dt":
        return pk["val"]
    return None


# ---- NỘI SUY GIÁ CÁP (CHỈ khi người dùng yêu cầu – chốt 16.12.2026, theo skill dien-gia-pro Phần A.4):
#  ưu tiên cùng loại + cùng tiết diện, khác số lõi (nội suy theo lõi / chia-nhân số lõi), sau đó nội suy theo tiết diện
#  giữa 2 cỡ kẹp hai bên. Cùng báo giá (cùng NCC). Không ngoại suy. Ghi công thức thể hiện cách tính, chữ ĐỎ #FF0000.
_CAB_CORE = [re.compile(r"(?<![\d.,])(\d{1,2})\s*c\s*(?:x|-|\*)?\s*(\d+(?:[.,]\d+)?)\s*(?:mm2|mm²|sqmm|mm)?"),
             re.compile(r"(?<![\d.,])(\d{1,2})\s*(?:x|\*)\s*(\d+(?:[.,]\d+)?)\s*(?:mm2|mm²|sqmm)"),
             re.compile(r"(?<![\d.,])(\d{1,2})\s*(?:loi|core|cores)\D{0,6}(\d+(?:[.,]\d+)?)\s*(?:mm2|mm²|sqmm)")]
_CAB_ONE = re.compile(r"(?<![\d.,x])(\d+(?:[.,]\d+)?)\s*(?:mm2|mm²|sqmm)")


def cable_spec(text):
    """Cáp điện lực: {'key': loại (ruột, cách điện, vỏ, chống cháy, giáp, trung thế), 'cores': số lõi, 'mm2': tiết diện}.
    Cáp có lõi tiếp địa riêng (4x25+1x16, 3C+E) hoặc nhiều cỡ -> None (không nội suy)."""
    t = norm(text).replace("×", "x")
    if not re.search(r"\b(cap|cable|cxv|cvv|cv|dsta|swa)\b", t) or "+" in t or re.search(r"\+\s*e\b|\bc\s*\+", t):
        return None
    cs = {(int(m.group(1)), _f(m.group(2))) for rx in _CAB_CORE for m in rx.finditer(t)}
    if len(cs) > 1:
        return None
    if cs:
        cores, mm2 = cs.pop()
    else:
        one = {_f(m.group(1)) for m in _CAB_ONE.finditer(t)}
        if len(one) != 1:
            return None
        cores, mm2 = 1, one.pop()
    if not (1 <= cores <= 61 and 0.5 <= mm2 <= 1000):
        return None
    k = []
    k.append("al" if re.search(r"\bal\b|nhom|alum", t) else "cu")
    if re.search(r"cxv|xlpe", t): k.append("xlpe")
    if re.search(r"cvv|\bcv\b|pvc", t) and "xlpe" not in k: k.append("pvc")
    if re.search(r"lszh|lsoh|lsfh|hfr|halogen", t): k.append("lszh")
    if re.search(r"\bfr\b|chong chay|chiu lua|fire resist|\bmica\b", t): k.append("fr")
    if re.search(r"dsta|\bsta\b|swa|awa|giap|armou?r", t): k.append("arm")
    if re.search(r"chong nhieu|screen|shield", t): k.append("scr")
    kv = [_f(x) for x in re.findall(r"(\d+(?:[.,]\d+)?)\s*kv", t)]
    if kv and max(kv) > 1.5: k.append(f"mv{max(kv):g}")
    return {"key": "/".join(k), "cores": cores, "mm2": mm2}


def _lin(p1, x1, p2, x2, x):
    """Công thức nội suy tuyến tính hiển thị cách tính (không ROUND)."""
    a, b = (_fnum(p) for p in (p1, p2))
    return f"={a}+({b}-{a})*({x:g}-{x1:g})/({x2:g}-{x1:g})", p1 + (p2 - p1) * (x - x1) / (x2 - x1)


def interp_column(spec, supp):
    """Cột ghi giá nội suy do NGƯỜI DÙNG gõ: chữ cái cột ('V') hoặc 'SUPP5' ('NCC' = cột của NCC, xử lý trong plan_sheet).
    Không nhập / sai -> None (không ghi)."""
    t = re.sub(r"\s+", "", str(spec or "")).upper()
    m = re.fullmatch(r"SUPP(\d)", t)
    if m:
        n = int(m.group(1))
        return supp[n - 1] if 1 <= n <= len(supp) else None
    if re.fullmatch(r"[A-Z]{1,3}", t):
        n = 0
        for ch in t:
            n = n * 26 + ord(ch) - 64
        return n
    return None


# ---- CÁP ĐIỆN (chốt 18.12.2026 – quy tắc người dùng "ĐIỀN GIÁ CÁP"; mâu thuẫn với quy tắc cũ thì dùng mục này):
#  1. Ký hiệu BOQ: "NC-S"/"NCxS" = cáp N lõi cỡ S. "MxC-S"/"MxNx1C-S" ghi rõ 1C (4x1C-70, 3x1Cx2.5, 4x2x1C-185 = 8 sợi)
#     = M sợi 1 lõi. "1xNC-S" = cáp N lõi. (E) dùng chung giá dòng thường.
#  2. Thứ tự: (a) đúng cáp N lõi cùng vật liệu, cùng cỡ (trừ BOQ ghi rõ MxC); (b) không có -> N x giá 1 lõi cùng vật liệu,
#     cùng cỡ, công thức =139495*3; (c) không có cả hai -> để trống, báo lại. Nội suy / ngoại suy CHỈ khi người dùng cho phép.
#  3. CẤM lấy giá khác vật liệu (Mica/LSHF ≠ Mica/Fr-PVC ≠ XLPE/PVC ≠ PVC/PVC ≠ DSTA), kể cả khi SL trùng.
#     Dòng "(ĐK)" (điều khiển/tín hiệu) chỉ dùng cho BOQ ghi điều khiển/tín hiệu.
_CAB_NOT = re.compile(r"\b(dau cos|cosse|cos|dau cap|dau noi|hop noi|ong noi|terminat\w*|lugs?|glands?|jointing|kep|ong luon|"
                      r"mang|thang|khay|tray|ladder|trunking|conduit|ong|gia do|ty treo|nhan|marker|bang keo)\b")
_CAB_S = r"(\d+(?:[.,]\d+)?)"
_CAB_PAT = [   # (regex, -> (số lõi, cỡ, hệ số sợi/tuyến, ghi rõ 1C))
    (re.compile(rf"(?<![\d.,])(\d+)\s*x\s*(\d+)\s*x\s*\(?\s*1\s*c\s*(?:x|-|\*)?\s*{_CAB_S}"), lambda m: (1, m[3], int(m[1]) * int(m[2]), True)),
    (re.compile(rf"(?<![\d.,])(\d+)\s*x\s*\(?\s*1\s*c\s*(?:x|-|\*)?\s*{_CAB_S}"), lambda m: (1, m[2], int(m[1]), True)),
    (re.compile(rf"(?<![\d.,])(\d+)\s*x\s*\(?\s*(\d+)\s*c\s*(?:x|-|\*)?\s*{_CAB_S}"), lambda m: (int(m[2]), m[3], int(m[1]), False)),
    (re.compile(rf"(?<![\d.,x])(\d+)\s*c\s*(?:x|-|\*)?\s*{_CAB_S}"), lambda m: (int(m[1]), m[2], 1, False)),
    (re.compile(rf"(?<![\d.,])(\d+)\s*(?:loi|core|cores)\D{{0,6}}{_CAB_S}\s*mm2"), lambda m: (int(m[1]), m[2], 1, False)),
    (re.compile(rf"(?<![\d.,x])(\d{{1,2}})\s*x\s*{_CAB_S}(?!\s*x|[\d.,])"), lambda m: (int(m[1]), m[2], 1, False)),
    (re.compile(rf"(?<![\w.,\-*x/])(\d+(?:[.,]\d+)?)\s*mm2"), lambda m: (1, m[1], 1, False)),
]


def cable_mat(text):
    """Vật liệu cáp (lớp cách điện/vỏ) -> 'LSHF' (Mica/LSHF), 'FR' (Mica/Fr-PVC), 'LSZH', 'XLPE' (XLPE/PVC), 'PVC/PVC', 'PVC'
    + cờ /AL /DSTA /SCR (chống nhiễu) /DK (điều khiển) /kV trung thế. Không nhận ra -> None."""
    t = norm(text)
    fr = bool(re.search(r"\bmica\b|\bfr\b|chong chay|chiu lua|fire.?resist", t))
    ls = bool(re.search(r"lshf|lszh|lsoh|lsfh|halogen", t))
    npvc = len(re.findall(r"pvc", t))
    if fr and ls:
        base = "LSHF"
    elif fr:
        base = "FR"
    elif ls:
        base = "LSZH"
    elif re.search(r"xlpe|\bcxv\b|\bxp\b", t):
        base = "XLPE"
    elif re.search(r"\bcvv\b", t) or npvc >= 2:
        base = "PVC/PVC"
    elif re.search(r"\bcv\b", t) or npvc == 1:
        base = "PVC"
    else:
        return None
    k = [base]
    if re.search(r"\bal\b|\bnhom\b|alumin", t): k.append("AL")
    if re.search(r"dsta|\bsta\b|\bswa\b|\bawa\b|giap|armou?r", t): k.append("DSTA")
    if re.search(r"chong nhieu|screen|shield", t): k.append("SCR")
    if re.search(r"\(dk\)|dieu khien|tin hieu|control|signal", t): k.append("DK")
    kv = [_f(x) for x in re.findall(r"(\d+(?:[.,]\d+)?)\)?\s*kv", t)]
    if kv and max(kv) > 1.5: k.append(f"{max(kv):g}kV")
    return "/".join(k)


def cable_parse(text):
    """Dòng cáp điện lực -> {'mat', 'n' (số lõi), 's' (mm2), 'm' (số sợi/tuyến nhân), 'ro1c' (BOQ ghi rõ 1C)} hoặc None
    (không phải cáp, phụ kiện cáp, cáp có lõi tiếp địa riêng '4x25+1x16', nhiều cỡ)."""
    t = norm(text).replace("×", "x").replace("mm²", "mm2").replace("sqmm", "mm2")
    if "+" in t or not re.search(r"\b(cap|cable|cxv|cvv|cv|day|wire|xlpe|lshf|lszh|mica|cu)\b|/pvc|pvc/", t) or _CAB_NOT.search(t):
        return None
    t2 = re.sub(r"\d+(?:[.,]\d+)?\s*/\s*\d+(?:[.,]\d+)?\s*(?:\(\s*\d+(?:[.,]\d+)?\s*\))?\s*kv", " ", t)   # 0,6/1kV
    t2 = re.sub(r"\(\s*e\s*\)", " ", t2)
    for rx, fn in _CAB_PAT:
        got = {fn(m) for m in rx.finditer(t2)}
        if not got:
            continue
        if len(got) > 1:
            return None
        n, s, m, ro1c = got.pop()
        s = _f(s)
        if not (1 <= n <= 61 and 0.5 <= s <= 1000 and 1 <= m <= 20):
            return None
        return {"mat": cable_mat(t), "n": n, "s": s, "m": m, "ro1c": ro1c}
    return None


def _cab_lin(pts, s, k, extrap):
    """Đường thẳng qua 2 mốc (nội suy: 2 mốc hai phía; ngoại suy: 2 mốc gần nhất; 1 mốc: tỉ lệ thuận tiết diện)."""
    lo = [p for p in pts if p[0] < s]
    hi = [p for p in pts if p[0] > s]
    if not extrap:
        if not (lo and hi):
            return None
        (x1, y1, i1), (x2, y2, i2) = lo[-1], hi[0]
    elif lo and hi:
        return None
    elif len(pts) >= 2:
        (x1, y1, i1), (x2, y2, i2) = (pts[-2], pts[-1]) if not hi else (pts[0], pts[1])
    elif pts:
        x1, y1, i1 = pts[0]
        body, v = f"{_fnum(y1)}*{s:g}/{x1:g}", y1 * s / x1
        return (f"={_fnum(k)}*({body})" if k != 1 else "=" + body), v * k, [i1], f"tỉ lệ thuận tiết diện từ 1 mốc {x1:g}mm2={y1:,.0f}"
    else:
        return None
    a, b = _fnum(y1), _fnum(y2)
    body = f"{a}+({b}-{a})*({s:g}-{x1:g})/({x2:g}-{x1:g})"
    v = y1 + (y2 - y1) * (s - x1) / (x2 - x1)
    return (f"={_fnum(k)}*({body})" if k != 1 else "=" + body), v * k, [i1, i2], f"{x1:g}mm2={y1:,.0f}, {x2:g}mm2={y2:,.0f}"


def cable_price(text, items, interp=False, extrap=False):
    """Giá cáp theo quy tắc ĐIỀN GIÁ CÁP. None = không phải dòng cáp rõ vật liệu (dùng cách khớp chung).
    Trả {'kind': 'exact' | '1c' | 'interp' | 'extrap' | 'none' | 'nocable', ...}:
      exact/1c: 'i' dòng báo giá, 'k' hệ số nhân (số sợi / số lõi), 'dup' nhiều dòng báo giá cùng khóa
      interp/extrap: 'formula', 'value', 'src' (các dòng báo giá), 'why'
      none: 'why' (để trống, báo lại); nocable: báo giá không có dòng cáp nào."""
    b = cable_parse(text)
    if not b or not b["mat"]:
        return None
    mat, n, s, m = b["mat"], b["n"], b["s"], b["m"]
    Q, nomat = {}, []
    for i, it in enumerate(items):
        if it.get("fee") or not it.get("price"):
            continue
        if "_cp" not in it:
            it["_cp"] = cable_parse(it["text"]) or False
        q = it["_cp"]
        if not q or q["m"] != 1 or unit_class(it.get("unit")) not in ("dai", None):
            continue
        if not q["mat"]:
            nomat.append((q, i))
            continue
        Q.setdefault((q["mat"], q["n"], q["s"]), []).append(i)
    key = f"{mat} {'%dx' % m if m > 1 else ''}{n}C-{s:g}"
    res = {"mat": mat, "n": n, "s": s, "m": m, "ro1c": b["ro1c"], "key": key}
    if not Q and not nomat:
        return dict(res, kind="nocable")
    a1 = Q.get((mat, 1, s)) if n > 1 else None
    aN = Q.get((mat, m, s)) if b["ro1c"] and m > 1 else None
    res["alt"] = (items[a1[0]]["price"] * n * m, f"{n * m} x giá 1 lõi") if a1 else \
        ((items[aN[0]]["price"], f"giá cáp {m} lõi") if aN else None)   # giá theo quy ước SAI – để soát ô đang có
    L = Q.get((mat, n, s))
    if L:                                               # (a) đúng N lõi (BOQ ghi MxC: n = 1 -> M x giá 1 lõi)
        why = f"cáp {key}: " + (f"{m} sợi x giá 1 lõi" if b["ro1c"] and m > 1 else (f"{m} tuyến x giá cáp {n} lõi" if m > 1 else f"đúng cáp {n} lõi")) + ", cùng vật liệu"
        return dict(res, kind="1c" if n == 1 and m > 1 else "exact", i=L[0], k=m, dup=len({items[j]["price"] for j in L}) > 1, why=why)
    L1 = Q.get((mat, 1, s)) if n > 1 else None
    if L1:                                              # (b) N x giá 1 lõi
        k = m * n
        return dict(res, kind="1c", i=L1[0], k=k, dup=len({items[j]["price"] for j in L1}) > 1,
                    why=f"cáp {key}: báo giá không có cáp {n} lõi -> {k} x giá cáp 1 lõi {s:g}mm2 cùng vật liệu")
    for ex, ok in ((False, interp), (True, extrap)):    # (c) chỉ khi người dùng cho phép
        if not ok:
            continue
        for core, k in ((n, m), (1, m * n)) if n > 1 else ((1, m),):
            pts = sorted((ss, items[Li[0]]["price"], Li[0]) for (mt, nn, ss), Li in Q.items() if mt == mat and nn == core)
            r_ = _cab_lin(pts, s, k, ex)
            if r_:
                f_, v_, src, how = r_
                lab = "NGOẠI SUY (độ tin cậy thấp)" if ex else "NỘI SUY"
                return dict(res, kind="extrap" if ex else "interp", formula=f_, value=v_, src=[items[j] for j in src],
                            why=f"{lab} theo tiết diện – cáp {key}, mốc cáp {core} lõi {mat}: {how}" + (f", x{k}" if k != 1 else ""))
    same = [items[i]["ref"] for q, i in nomat if q["s"] == s and q["n"] in (n, 1)]
    why = f"cáp {key}: báo giá không có mốc cùng vật liệu đúng cỡ ({n} lõi hoặc 1 lõi {s:g}mm2) – để trống"
    if any(mt == mat for (mt, _, _) in Q):
        why += "; có mốc cùng vật liệu khác cỡ – chỉ nội suy khi bạn cho phép"
    if same:
        why += "; báo giá có dòng cùng cỡ KHÔNG ghi vật liệu (" + ", ".join(same[:3]) + ") – kiểm tra tay"
    return dict(res, kind="none", why=why)


def cable_interp(boq_text, items, extrap=False):
    """Giá nội suy cáp (chỉ gọi khi người dùng cho phép) -> (công thức, giá, lý do, dòng báo giá) hoặc None."""
    r = cable_price(boq_text, items, True, extrap)
    if r and r["kind"] in ("interp", "extrap"):
        return r["formula"], r["value"], r["why"], r["src"]
    return None


def _amount(it):
    if it.get("amount"):
        return it["amount"]
    return it["qty"] * it["price"] if it.get("qty") else None


_FEE_PHRASE = re.compile(r"\b(van chuyen|boc xep|boc do|giao hang|dong goi|kiem dinh|hieu chuan|thu nghiem|lap dat|tron goi|"
                         r"phu phi|chi phi|phi|cuoc|commissioning|calibration|testing|surcharge|handling|delivery|freight|"
                         r"transport(ation)?|packing|fee|cost|charge|service|dich vu|cong trinh|toan bo|lo hang|den|tai|cho|cua)\b")


def fee_scope(text):
    """Từ chỉ ĐỐI TƯỢNG của phụ phí ("phí kiểm định van cổng" -> {van, cổng}); phụ phí chung ("phí vận chuyển") -> rỗng.
    Bỏ nguyên CỤM phụ phí trước khi tách từ (tránh "vận chuyển" làm mất chữ "van")."""
    t = _FEE_PHRASE.sub(" ", " " + norm(text) + " ")
    return {w for w in words(t) if len(w) > 1}


def plan(sheets, quote_path=None, ncc="NCC", date="", opts=None, pdf_pages=None):
    """opts thêm: fee = "" (chưa trả lời -> giá gốc) | "prelim" (nhân hệ số PRELIM);
    rate = tỷ giá cho báo giá ngoại tệ (USD/EUR… -> VND); mult = hệ số người dùng nhân thêm (VD 1.69)."""
    opts = dict(opts or {})
    for k in ("rate", "mult"):                      # add-in gửi chữ: "26.200" / "26200" / "1,69"
        v = str(opts.get(k) or "").strip().replace(" ", "")
        if re.fullmatch(r"\d{1,3}(\.\d{3})+", v):
            v = v.replace(".", "")
        try:
            opts[k] = float(v.replace(",", ".")) if v else None
        except ValueError:
            opts[k] = None
        if opts[k] in (0, 1) and k == "mult":
            opts[k] = None
    if pdf_pages is not None:
        items, qinfo, totals = read_pdf_lines(pdf_pages)
    else:
        items, qinfo, totals = read_quote_full(quote_path)
    mark_accessories(items)
    grids = [s if not isinstance(s, dict) else SnapshotGrid(s["name"], s["values"], s["formulas"]) for s in sheets]
    boq_text = " | ".join(str(g.value(r, c)) for g in grids for r in range(1, g.max_row + 1) for c in range(1, min(g.max_col, 12) + 1)
                          if isinstance(g.value(r, c), str))
    mark_named_accessories(items, boq_text)
    if opts.get("total"):
        totals = list(totals) + [float(opts["total"])]   # tổng báo giá người dùng nêu (báo giá không ghi dòng tổng)
    chk = reconcile(items, totals)
    if opts.get("update") and not opts.get("aliases"):   # báo giá cập nhật: tên NCC đọc từ báo giá để nhận lại cột cũ
        try:
            heads = ([x for pg in pdf_pages[:2] for x in pg if str(x).strip() != OCR_MARK] if pdf_pages is not None
                     else [x for x in quote_heads(quote_path) if x] if quote_path else [])
            opts["aliases"] = quote_meta(heads, items, os.path.basename(str(quote_path or "")))["aliases"]
        except Exception:
            opts["aliases"] = []
    res = [plan_sheet(g, items, ncc, date, opts) for g in grids]   # sheet: snapshot add-in (dict) hoặc OpenpyxlGrid (skill)
    res = [p for p in res if p["ok"]]
    # (4) DÒNG TRÙNG TÊN – GHÉP THEO THỨ TỰ (chốt 16.12.2026, soát BOQ thật): báo giá có nhiều dòng cùng mô tả khác giá
    #     (NCC điền lại chính BOQ: "Incoming module 1" ở RMU, MVSG-1, MVSG-2…) và BOQ có ĐÚNG bấy nhiêu dòng khớp mô tả đó
    #     -> dòng BOQ thứ k (theo thứ tự sheet, hàng) lấy dòng báo giá thứ k.
    grp_q = {}
    for i, it in enumerate(items):
        if not it.get("fee"):
            grp_q.setdefault(canon(str(it["desc"])), []).append(i)
    allw = [(p, w) for p in res for w in p["writes"] if w["_item"] is not None and not w.get("_cab")]
    for key, qi in grp_q.items():
        if len(qi) < 2 or len({items[i]["price"] for i in qi}) < 2:
            continue
        ws_ = [(p, w) for p, w in allw if canon(w["boq"]) == key or canon(w["boq"]).endswith(" " + key)]
        if len(ws_) != len(qi):
            continue
        for (p, w), i in zip(ws_, qi):
            it = items[i]
            w["_item"], w["quote"], w["qref"] = i, it["desc"][:90], it["ref"]
            rate = (opts.get("rate") or None) if it.get("cur") else None
            w["value"] = price_value(it["price"], None, w.get("_div"), rate, opts.get("mult"), w.get("_acc"))
            w["formula"] = price_formula(it["price"], None, w.get("_div"), rate, opts.get("mult"), w.get("_acc"))
            w["sure"] = True
            w["why"] = f"dòng trùng tên – ghép theo thứ tự ({len(qi)} dòng báo giá / {len(ws_)} dòng BOQ)"
            it["_used"] = True
    # (3) MỘT dòng báo giá – MỘT dòng BOQ (chốt 16.12.2026). Ngoại lệ: tổng KL các dòng BOQ = SL báo giá (VD 574+720+442 = 1736 m);
    #     báo giá KHÔNG ghi SL (bảng đơn giá) -> không phân xử được, một giá dùng cho mọi dòng cùng quy cách.
    by = {}
    for p in res:
        for w in p["writes"]:
            if w["_item"] is not None and not w.get("_cab"):   # ô nội suy / ô cáp (1 lõi dùng cho nhiều dòng N lõi) không tham gia luật 1-1
                by.setdefault(w["_item"], []).append((p, w))
    for i, lst in by.items():
        it = items[i]
        if len(lst) < 2 or not it.get("qty"):
            continue
        bqs = [w.get("_bq") for _, w in lst]
        iq = it["qty"] * (lst[0][1].get("_div") or 1)          # SL báo giá quy về đơn vị BOQ (cây x 8 m)
        if all(bqs) and abs(sum(bqs) - iq) <= max(1e-6, 1e-6 * iq):
            for _, w in lst:
                w["why"] = (w["why"] + ", " if w["why"] else "") + f"{len(lst)} dòng BOQ chung 1 dòng báo giá (tổng SL {it['qty']:g} khớp)"
            continue
        exact = [x for x in lst if x[1].get("_bq") and abs(x[1]["_bq"] - iq) <= 1e-6]
        best = max(exact or lst, key=lambda x: (x[1]["sure"], x[1]["score"]))
        for p, w in lst:
            if w is not best[1]:
                w["sure"] = False
                w["why"] = (w["why"] + ", " if w["why"] else "") + f"dòng báo giá đã dùng cho {best[0]['sheet']}!{best[1]['addr']} (SL {it['qty']:g})"
    # (1) PHỤ PHÍ – PRELIM THEO PHẠM VI: phụ phí có tên đối tượng (VD "phí kiểm định bơm chữa cháy") chỉ nhân cho các hạng mục
    #     đã khớp có đủ các từ đó; phụ phí chung (vận chuyển, bốc xếp…) nhân cho mọi hạng mục đã khớp. Hệ số mỗi hạng mục =
    #     round(1 + Σ phí áp cho nó / tổng thành tiền phạm vi của phí, 2).
    fees = [it for it in items if it.get("fee")]
    fee_total = sum(_amount(it) or it["price"] for it in fees)
    used = [it for it in items if it.get("_used") and it.get("acc_of") is None]
    accs = {id(it): [items[j] for j in it.get("acc", ()) if items[j].get("_used")] for it in used}
    _pool_done = set()
    for it in used:                                  # món chung cụm bình: thành tiền tính 1 lần (gắn vào bình đầu tiên)
        if it.get("acc_pool") and id(tuple(it["acc_pool"][0])) not in _pool_done and tuple(it["acc_pool"][0]) not in _pool_done:
            _pool_done.add(tuple(it["acc_pool"][0]))
            accs[id(it)] = accs.get(id(it), []) + [items[j] for j in it["acc_pool"][0]]
    # PHỤ KIỆN (khớp nối nhanh, vỏ MBA…) đã cộng thẳng vào giá thiết bị -> thành tiền của nó tính chung với thiết bị đó;
    # PRELIM chỉ lấy từ PHÍ (vận chuyển, kiểm định, chạy thử, bảo trì…), không lấy từ phụ kiện
    _amt0 = _amount

    def _amt(it):
        a = _amt0(it)
        return (a + sum(_amt0(x) or 0 for x in accs.get(id(it), ()))) if a else a
    goods = sum(_amt(it) for it in used) if used and all(_amt(it) for it in used) else None
    factor, add, fee_rows = None, {}, []
    for f in fees:
        amt = _amt(f) or f["price"]
        sc = fee_scope(f["text"])
        tgt = [it for it in used if sc and sc <= words(it["text"])] if sc else list(used)
        note = ""
        if sc and not tgt:
            tgt, note = list(used), "không thấy hạng mục thuộc phạm vi – áp cho mọi hạng mục"
        gsum = sum(_amt(it) for it in tgt) if tgt and all(_amt(it) for it in tgt) else None
        fee_rows.append({"ref": f["ref"], "desc": f["desc"][:90], "amount": amt, "scope": " ".join(sorted(sc)) if sc and not note else "",
                         "n": len(tgt), "goods": gsum, "note": note})
        if opts.get("fee") == "prelim" and gsum:
            for it in tgt:
                add[id(it)] = add.get(id(it), 0) + amt / gsum
    if fees and opts.get("fee") == "prelim":
        if not add:
            qinfo.append("Không tính được hệ số PRELIM (hạng mục đã khớp thiếu số lượng/thành tiền) – ghi giá gốc.")
        else:
            fs_ = {round(1 + v, 2) for v in add.values()}
            factor = fs_.pop() if len(fs_) == 1 and len(add) == len(used) else None
            for fr in fee_rows:
                fr["factor"] = round(1 + fr["amount"] / fr["goods"], 2) if fr["goods"] else None
            # đối chiếu tổng sau PRELIM: hàng đã khớp (gồm phụ kiện) x hệ số  so với  hàng đã khớp + phụ phí
            if goods:
                after = sum(_amt(it) * round(1 + add.get(id(it), 0), 2) for it in used)
                want = goods + sum(fr["amount"] for fr in fee_rows if fr["goods"])
                left = [it for it in items if not it.get("fee") and not it.get("_used") and _amt0(it)]
                qinfo.append(f"Đối chiếu PRELIM: hàng đã khớp {goods:,.0f} x hệ số = {after:,.0f}; hàng đã khớp + phụ phí = {want:,.0f} "
                             f"(lệch {after - want:+,.0f} do làm tròn hệ số 2 số lẻ)."
                             + (f" Còn {len(left)} hạng mục báo giá chưa khớp ({sum(_amt0(x) for x in left):,.0f}) – phụ phí đang dồn hết cho hàng đã khớp; "
                                "khi điền thêm các hạng mục đó hãy khớp lại để hệ số đúng." if left else ""))
    for p in res:
        for w in p["writes"]:
            ii = w.pop("_item")
            if ii is None:                             # ô NỘI SUY cáp: giữ công thức nội suy (giá gốc báo giá, không nhân PRELIM)
                w.pop("_bq", None)
                w.pop("_div", None)
                w.pop("_rate", None)
                w.pop("_acc", None)
                if chk["ok"] is False and w["sure"]:
                    w["sure"], w["why"] = False, "báo giá không khớp tổng, " + w["why"]
                continue
            it = items[ii]
            w.pop("_bq", None)
            div, rate = w.pop("_div", None), w.pop("_rate", None)
            fx = round(1 + add[id(it)], 2) if id(it) in add else None
            if fx and fx != 1:
                w["formula"] = price_formula(it["price"], fx, div, rate, opts.get("mult"), w.get("_acc"), w.get("_k"))
                w["value"] = price_value(it["price"], fx, div, rate, opts.get("mult"), w.get("_acc"), w.get("_k"))
            w.pop("_acc", None)
            if it.get("ocr"):
                w["why"] = (w["why"] + ", " if w["why"] else "") + ("đọc OCR – thành tiền không đọc được, chưa đối chiếu dòng" if it.get("ocr_unchecked") else "đọc OCR")
                if it.get("ocr_unchecked"):
                    w["sure"] = False
            if it.get("_bad") and w["sure"]:
                w["sure"], w["why"] = False, "SL x đơn giá ≠ thành tiền ở báo giá" + (", " + w["why"] if w["why"] else "")
            elif chk["ok"] is False and w["sure"]:
                w["sure"], w["why"] = False, "báo giá không khớp tổng" + (", " + w["why"] if w["why"] else "")
    # BÁO GIÁ CẬP NHẬT (18.12.2026 – "ghi đè, giá nào thay đổi ghi chữ đỏ"): so giá mới với giá đang có; trùng giá -> giữ nguyên ô,
    # không tô đỏ; đổi giá / ô trống được điền -> chữ ĐỎ. Ô cũ là số gõ tay (không công thức) = không rõ nguồn -> "cần xem", hỏi trước.
    # Lần điền thường: chữ đen (kể cả ô nội suy/ngoại suy cáp – màu theo yêu cầu của lần gọi).
    for p in res:
        keep = []
        for w in p["writes"]:
            ov = w.pop("_oldv", None)
            w["red"] = bool(opts.get("update"))
            if w.get("overwrite") and isinstance(ov, (int, float)) and not isinstance(ov, bool):
                if abs(ov - w["value"]) <= 0.5:
                    p["info"].append(f"{w['addr']}: giá không đổi ({ov:,.0f}) – giữ nguyên, không tô đỏ")
                    continue
                if not str(w.get("old") or "").startswith("="):
                    w["sure"] = False
                    w["why"] = f"giá cũ {ov:,.0f} là số gõ tay, không rõ nguồn – xác nhận trước khi thay" + (", " + w["why"] if w["why"] else "")
            keep.append(w)
        p["writes"] = keep
    if any(OPTION_MSG in x for x in qinfo):           # nhiều phương án: không tự chọn -> mọi ô cần xem
        for p in res:
            for w in p["writes"]:
                if w.get("sure"):
                    w["sure"], w["why"] = False, "báo giá nhiều phương án" + (", " + w["why"] if w["why"] else "")
    unused = [{"ref": it["ref"], "desc": it["desc"][:90], "price": it["price"]} for it in items
              if not it.get("_used") and not it.get("fee")]
    quote_items = [{"ref": it.get("ref", ""), "desc": str(it.get("desc") or it.get("text") or "")[:240], "unit": it.get("unit") or "",
                    "qty": it.get("qty"), "price": it.get("price"), "amount": it.get("amount"), "brand": item_brand(it) or "",
                    "note": ", ".join(x for x in ("phụ phí" if it.get("fee") else "", "phụ kiện cộng vào hạng mục khác" if it.get("acc_of") is not None else "",
                                                   "đọc OCR" if it.get("ocr") else "", "đã điền" if it.get("_used") else "") if x)}
                   for it in items]
    return {"version": VERSION, "items": len(items), "quote_info": qinfo, "unused": unused, "check": chk, "quote_items": quote_items,
            "fees": fee_rows,
            "fee_total": fee_total, "fee_mode": opts.get("fee") or "", "factor": factor, "goods": goods,
            "numfmt": NUMFMT, "sheets": res}

# ------------------------------------------------------------------ chuyển phần còn lại cho Claude for Excel
HANDOFF_SHEET = "TPM_CHO_CLAUDE"
HANDOFF_HEAD = ["STT", "Sheet", "Ô đích", "Việc cần làm", "Mô tả BOQ", "Gợi ý từ báo giá", "Giá gợi ý", "Lý do / ghi chú", "Kết quả (Claude ghi)"]


def handoff(plan_res, skipped=(), ncc="", date="", quote_name=""):
    """Phần add-in KHÔNG tự làm -> câu lệnh dán sẵn cho Claude for Excel, gồm bảng việc + toàn bộ báo giá (chốt 16.12.2026;
    18.12.2026: KHÔNG ghi sheet vào BOQ CĐT – HANDOFF_SHEET chỉ còn để nút Dọn xóa sheet cũ của bản trước).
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
    # (18.12.2026, người dùng chốt) KHÔNG tạo sheet nào trong BOQ của CĐT: mọi thứ Claude cần (bảng việc + TOÀN BỘ hạng mục
    # báo giá) nằm ngay trong câu lệnh add-in chép sẵn – người dùng dán vào Claude for Excel, không cần đính kèm file báo giá.
    qi = plan_res.get("quote_items") or []
    qrows = [[it["ref"], it["desc"], it["unit"], it["qty"], it["price"], it["amount"], it["brand"], it["note"], ""] for it in qi]

    def cell(v):
        if v is None or v == "":
            return ""
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        return (f"{v:,}" if isinstance(v, int) else str(v)).replace("\n", " ").replace("|", "/").strip()

    src = f"báo giá {ncc}" + (f" ngày {date}" if date else "") + (f" (file {quote_name})" if quote_name else "")
    jobs = "\n".join(f"{r[0]}. " + " | ".join(x for x in (
        f"Ô {r[1]}!{r[2]}" if r[2] else "", r[3], f"BOQ: {cell(r[4])}" if r[4] else "", f"Gợi ý: {cell(r[5])}" if r[5] else "",
        f"Giá gợi ý: {cell(r[6])}" if r[6] not in (None, "") else "", f"Lý do: {cell(r[7])}" if r[7] else "") if x) for r in table)
    quote = "\n".join(" | ".join(cell(x) for x in q[:8]) for q in qrows)
    prompt = (f"/dien-gia Điền giá NCC (Phần A) theo {src} cho các VIỆC bên dưới. "
              f"Việc có 'Ô': ghi giá vào đúng ô đó (sheet!ô); việc 'Tìm dòng BOQ…' thì tìm dòng BOQ tương ứng trong các sheet có khung, "
              f"báo ô tìm được trước khi ghi. Giá dạng công thức =số, nhãn \"HÃNG-dd.mm\" xanh đậm ở hàng trống ngay trên dòng giá theo quy tắc skill. "
              f"Không sửa ô nào khác, KHÔNG tạo sheet mới, không làm tròn, không nội suy (Phần G). Báo kết quả từng việc trong chat.\n\n"
              f"VIỆC ({len(table)}):\n{jobs}"
              + (f"\n\nBÁO GIÁ – toàn bộ {len(qrows)} hạng mục (vị trí | mô tả | ĐVT | SL | đơn giá | thành tiền | hãng | ghi chú) – "
                 f"dùng danh sách này, KHÔNG cần file báo giá:\n{quote}" if qrows else "\n\nBáo giá: người dùng đính kèm file."))
    return {"rows": table, "prompt": prompt, "count": len(table), "quote_count": len(qrows)}


# ---- THÔNG TIN BÁO GIÁ (chốt 17.12.2026, người dùng yêu cầu): chọn file là tự điền Tên NCC, Ngày báo giá, Hãng ----
_RECIP = re.compile(r"\b(kinh gui|gui den|gui toi|to|kg|attn|attention|nguoi nhan|ben nhan|ben mua|khach hang|customer|client|messrs|cong trinh|du an|project)\b")
_PROSE = re.compile(r"\b(quy cong ty|cong ty chung toi|cua cong ty|cam on|xin |chan thanh|theo yeu cau|tran trong|kinh chuc|hop tac)")
_LEGAL_W = [w.split() for w in (
    "cong ty|cty|chi nhanh|van phong dai dien|vpdd|trach nhiem huu han|tnhh|co phan|cp|tm|dv|kt|sx|xnk|mtv|mot thanh vien|"
    "thuong mai|dich vu|ky thuat|dau tu|xay dung|san xuat|xuat nhap khau|phat trien|giai phap|cong nghe|thiet bi|vat tu|"
    "dien|co dien|tu dong hoa|hoa nhua|nhua|cap dien|cong nghiep|viet nam|vietnam|vn|tap doan|"
    "company|co|ltd|limited|jsc|corp|corporation|inc|group|trading|engineering|technology|technologies|industrial|industries|"
    "industry|equipment|services|service|solutions|automation|the|and|va|of|m&e").split("|")]
_FREEMAIL = {"gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "icloud.com", "yahoo.com.vn"}
_DATE = re.compile(r"(?<![\d.])(\d{1,2})\s*([/.\-])\s*(\d{1,2})\s*\2\s*(20\d{2}|\d{2})(?![\d/])")
_DATE_VN = re.compile(r"ngay\s+(\d{1,2})\s+thang\s+(\d{1,2})\s+nam\s+(20\d{2})")
_MON = {m: i + 1 for i, m in enumerate("jan feb mar apr may jun jul aug sep oct nov dec".split())}
_DATE_EN = re.compile(r"\b(\d{1,2})(?:st|nd|rd|th)?[\s\-]*(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b|"
                      r"\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(\d{1,2})(?:st|nd|rd|th)?\b")


def _strip_legal(words_):
    """Bỏ cụm pháp lý / ngành chung (theo từ đã norm), giữ chữ gốc có dấu."""
    nw = [norm(w).strip(".,()") for w in words_]
    keep, i = [], 0
    while i < len(words_):
        hit = next((len(p) for p in sorted(_LEGAL_W, key=len, reverse=True) if nw[i:i + len(p)] == p), 0)
        if hit:
            i += hit
            continue
        if re.search(r"\w", words_[i]):
            keep.append(words_[i].strip(".,()"))
        i += 1
    return keep


def _short_company(raw):
    """'CÔNG TY CP CÁP ĐIỆN THỊNH PHÁT (THIPHA CABLES)' -> 'THIPHA' ; 'CÔNG TY TNHH THƯƠNG MẠI THÁI SƠN NAM' -> 'THÁI SƠN NAM'."""
    for x in re.findall(r"\(([^()]{2,30})(?:\)|$)", raw.strip()):
        w = [t for t in _strip_legal(x.split()) if norm(t) not in ("cables", "cable")]
        if w and len(w) <= 3 and not re.search(r"\d", " ".join(w)):
            return " ".join(w).upper()
    t = re.sub(r"\(.*?\)", " ", raw)
    t = re.split(r"\s[-–|:;]\s|[:;|]|\b(?:Địa chỉ|Dia chi|Address|Add|Tel|Mobile|ĐT|Người gửi|Nguoi gui|MST|Tax)\b", t, maxsplit=1, flags=re.I)[0]
    w = _strip_legal(t.split())
    return " ".join(w[:3]).upper().strip(" .-")


def _domain_name(d):
    parts = [p for p in d.lower().split(".") if p not in ("com", "vn", "net", "org", "co", "edu", "biz", "info", "asia")]
    parts = [p for p in parts if p not in ("vn", "mail", "www", "sales", "email")] or parts
    return parts[-1].upper() if parts else ""


def _date_of(nl):
    m = _DATE_VN.search(nl)
    if m:
        return int(m.group(1)), int(m.group(2))
    m = _DATE.search(nl)
    if m:
        return int(m.group(1)), int(m.group(3))
    m = _DATE_EN.search(nl)
    if m:
        return (int(m.group(1)), _MON[m.group(2)]) if m.group(1) else (int(m.group(4)), _MON[m.group(3)])
    return None


def quote_meta(lines, items=None, name=""):
    """Đọc phần đầu báo giá: ncc (tên ngắn BÊN BÁO GIÁ – không phải bên nhận), date (dd.mm), brand (hãng nhiều dòng nhất).
    lines: mỗi dòng = các ô cách nhau ' | ' (Excel) hoặc một dòng chữ PDF."""
    lines = [str(x).strip() for x in lines if x is not None and str(x).strip()][:400]
    out = {"ncc": "", "date": "", "brand": "", "why": {}}
    segs = [(k, sg.strip()) for k, ln in enumerate(lines) for sg in str(ln).split(" | ") if sg.strip()]
    # bên nhận: các ô/dòng có Kính gửi / To / KG / Khách hàng… và ô ngay sau nhãn đó
    recip = set()
    for i, (k, sg) in enumerate(segs):
        ns = norm(sg)
        if _RECIP.search(ns[:30]) or re.match(r"\W*(cong ty|cty|company)\s*[:/]", ns):
            nxt = segs[i + 1][1] if i + 1 < len(segs) and segs[i + 1][0] == k else ""
            recip |= {norm(w) for w in _strip_legal((sg + " " + nxt).split()) if len(w) > 2}
    recip -= {"kinh", "gui", "den", "nguoi", "nhan", "khach", "hang", "attn", "customer", "project", "cong", "trinh", "du", "an"}
    send_dom, recip_dom = Counter(), set()
    for k, sg in segs:
        for d in re.findall(r"[\w.\-]+@([\w\-]+(?:\.[\w\-]+)+)", sg.lower()):
            (recip_dom.add(d) if _RECIP.search(norm(sg)[:30]) or set(norm(_domain_name(d)).split()) & recip else send_dom.update([d]))
    comp, cands = None, []
    fname_w = {norm(w) for w in re.split(r"[\W_]+", name or "") if len(w) > 2}
    for k, sg in segs[:300]:
        if k > 80:
            break
        ns = norm(sg)
        if _PROSE.search(ns) or _RECIP.search(ns[:30]) or re.match(r"\W*(cong ty|cty|company)\s*[:/]", ns):
            continue
        if not (re.search(r"\b(cong ty|cty)\s+(tnhh|co phan|cp|tm|mtv|thuong mai|dich vu|ky thuat|tu dong|sx|xnk|\w+)", ns)
                or re.search(r"\b(co\.?,?\s*ltd|ltd\.?|jsc|corporation|corp\.?|limited|inc\.?)\s*$", ns)
                or re.search(r"\b(co\.?,?\s*ltd|jsc|corporation|limited)\b", ns)):
            continue
        seg = re.sub(r"^.*?\b(?:Bên báo giá|Ben bao gia|Nhà cung cấp|Supplier|Vendor|From)\s*[:.]?", "", sg, flags=re.I)
        mm = re.search(r"(c[oô]ng\s*ty|cty)\b.*", seg, re.I)
        cand = _short_company(mm.group(0) if mm else seg)
        if not cand or len(cand) < 2:
            continue
        cw = {norm(w) for w in cand.split()}
        if cw and len(cw & recip) * 2 >= len(cw):
            continue                                   # công ty của bên nhận (người dùng)
        cands.append((cand, sg[:80], bool(cw) and cw <= fname_w))
    if not cands:                                  # "…sản phẩm của Công ty TNHH Hóa Nhựa X" trong lời chào
        for k, sg in segs[:120]:
            m = re.search(r"(?:san pham|dich vu|bao gia|hang hoa)\s+cua\s+(cong ty|cty)\b", norm(sg))
            if m:
                mm = re.search(r"(c[oô]ng\s*ty|cty)\b(?!.*(c[oô]ng\s*ty|cty)\b).*", sg, re.I)
                cand = _short_company(mm.group(0)) if mm else ""
                if cand:
                    cands.append((cand, sg[:80], False))
                    break
    # tên công ty có trong TÊN FILE thường là bên nhận ("…-CONGTY_NHAN.xlsx") -> ưu tiên công ty khác
    pick = next((c for c in cands if not c[2]), cands[0] if cands else None)   # tên file có cả tên NCC ("Quotation HANG_X…") -> vẫn lấy
    if pick:
        comp = pick[0]
        out["why"]["ncc"] = pick[1]
    dom = next((d for d, _ in send_dom.most_common() if d not in recip_dom and d not in _FREEMAIL), None)
    if not comp and dom:
        comp = _domain_name(dom)
        out["why"]["ncc"] = "email @" + dom
    out["ncc"] = comp or ""
    # mọi cách viết tên bên báo giá (để báo giá cập nhật nhận lại cột cũ dù nhãn cũ viết khác: ALPHABETA / ABT / ALPHA BETA)
    out["aliases"] = list(dict.fromkeys([c[0] for c in cands if not c[2]] + [comp or ""]
                                        + [_domain_name(d) for d, _ in send_dom.most_common(3) if d not in recip_dom and d not in _FREEMAIL]))
    out["aliases"] = [a for a in out["aliases"] if a]
    # ngày báo giá: ô/dòng có "ngày / date" (bỏ hiệu lực / valid / giao hàng) > ngày khác ở phần đầu > tên file
    best = None
    for k, sg in segs:
        if k > 120:
            break
        ns = re.split(r"hieu luc|valid|het han|den ngay|giao hang|delivery|thoi gian", norm(sg))[0]   # ngày hiệu lực/giao hàng: bỏ phần sau
        if re.search(r"mm2|kv\b", ns):
            continue
        dm = _date_of(ns)
        if not dm or not (1 <= dm[0] <= 31 and 1 <= dm[1] <= 12):
            continue
        sc = 2 if re.search(r"\b(ngay|date|dated)\b", ns) else (1 if k <= 40 else 0)
        if sc and (not best or sc > best[0]):
            best = (sc, f"{dm[0]:02d}.{dm[1]:02d}", sg[:80])
        if sc == 2:
            break
    if not best and name:
        nn = norm(name)
        m = re.search(r"(?<!\d)(20\d{2})[.\-_]?(\d{2})[.\-_]?(\d{2})(?!\d)", nn)
        dm = (int(m.group(3)), int(m.group(2))) if m else None
        if not dm:
            m = re.search(r"(?<!\d)(\d{1,2})[.\-_](\d{1,2})[.\-_](\d{2}|20\d{2})(?!\d)", nn) or re.search(r"(?<!\d)(\d{2})(\d{2})(\d{2})(?!\d)", nn)
            dm = (int(m.group(1)), int(m.group(2))) if m else None
        dm = dm or _date_of(nn)
        if dm and 1 <= dm[0] <= 31 and 1 <= dm[1] <= 12:
            best = (0, f"{dm[0]:02d}.{dm[1]:02d}", "tên file")
    if best:
        out["date"], out["why"]["date"] = best[1], best[2]
    # hãng: cột Hãng/Brand/Xuất xứ của các dòng hàng – hãng nhiều dòng nhất
    br = Counter(item_brand(it) for it in (items or []) if item_brand(it))
    if br:
        out["brand"] = br.most_common(1)[0][0]
    out["brands"] = [b for b, _ in br.most_common(8)]          # báo giá nhiều hãng: nhãn tự theo hãng từng hạng mục
    return out


def meta_json(payload):
    """add-in: {"quote": "/work/quote.xlsx" | null, "pdf_pages": [...] | null, "name": tên file} -> quote_meta."""
    d = json.loads(payload)
    if d.get("pdf_pages") is not None:
        pages = d["pdf_pages"]
        lines = [x for pg in pages[:2] for x in pg if str(x).strip() != OCR_MARK]
        items = read_pdf_lines(pages)[0]
    else:
        items = read_quote_full(d["quote"])[0]       # mở file 1 lần; bước khớp giá sau dùng lại kết quả
        lines = [x for x in quote_heads(d["quote"]) if x]
    return json.dumps(quote_meta(lines, items, d.get("name") or ""), ensure_ascii=False)


def handoff_json(payload):
    d = json.loads(payload) if isinstance(payload, str) else payload
    return json.dumps(handoff(d["plan"], d.get("skipped") or [], d.get("ncc") or "", d.get("date") or "",
                              d.get("quote_name") or ""), ensure_ascii=False, default=str)


def plan_json(payload):
    d = json.loads(payload) if isinstance(payload, str) else payload
    return json.dumps(plan(d["sheets"], d.get("quote"), d.get("ncc") or "NCC", d.get("date") or "", d.get("opts") or {},
                           d.get("pdf_pages")), ensure_ascii=False, default=str)


# ------------------------------------------------------------------ CLI cho skill
def pdf_pages_from_file(path):
    """PDF có chữ -> [[dòng trang 1], [dòng trang 2]…] cho read_pdf_lines (skill chạy ngoài add-in; add-in dùng pdf.js).
    Cần pdfplumber hoặc pypdf. PDF scan (không có chữ): trang rỗng -> read_pdf_lines báo lại, không đoán."""
    try:
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            return [[ln for ln in (pg.extract_text() or "").split("\n") if ln.strip()] for pg in pdf.pages]
    except ImportError:
        pass
    try:
        from pypdf import PdfReader
    except ImportError:
        raise SystemExit("Cần cài pdfplumber (pip install pdfplumber) hoặc pypdf để đọc báo giá PDF")
    return [[ln for ln in (pg.extract_text() or "").split("\n") if ln.strip()] for pg in PdfReader(path).pages]


def apply_plan(wb, P, include="sure"):
    """Ghi kế hoạch plan() vào workbook openpyxl – giống hệt add-in (chốt 16.12.2026):
    giá = công thức (=số / =số*hệ số PRELIM), #,##0, Arial 10 đen, căn phải; nhãn HÃNG-dd.mm Arial 10 xanh 0000FF đậm căn phải
    (không đụng viền); hãng khác nhãn -> ghi chú ô. include: "sure" (chỉ ô chắc chắn) | "all" | tập địa chỉ "Sheet!Ô".
    Ô đã có dữ liệu không ghi đè (trừ báo giá cập nhật: overwrite). Trả báo cáo ghi/bỏ qua."""
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Font
    rep = {"written": [], "labels": [], "skipped": []}
    for p in P["sheets"]:
        ws = wb[p["sheet"]]
        done = set()
        for w in p["writes"]:
            key = f"{p['sheet']}!{w['addr']}"
            ok = w["sure"] if include == "sure" else (True if include == "all" else key in include)
            if not ok:
                continue
            c = ws[w["addr"]]
            if c.value not in (None, "") and not w.get("overwrite"):
                rep["skipped"].append(f"{key}: ô đã có dữ liệu ({str(c.value)[:30]})")
                continue
            c.value = w["formula"]
            c.number_format = P.get("numfmt") or NUMFMT
            c.font = Font(name="Arial", size=10, bold=False, color="FF0000" if w.get("red") else "000000")   # báo giá cập nhật: ô đổi giá chữ đỏ (18.12.2026)
            c.alignment = Alignment(horizontal="right", vertical=c.alignment.vertical, wrap_text=c.alignment.wrap_text)
            if w.get("note"):
                c.comment = Comment(w["note"], "TPM")
            done.add(w["addr"])
            rep["written"].append(key)
        for lb in p["labels"]:
            if not any(a in done for a in lb["for"]):
                continue
            c = ws[lb["addr"]]
            if c.value not in (None, "") and not lb.get("overwrite"):
                continue
            c.value = lb["text"]
            c.font = Font(name="Arial", size=10, bold=True, color=BLUE)
            c.alignment = Alignment(horizontal="right", vertical=c.alignment.vertical, wrap_text=False)
            rep["labels"].append(f"{p['sheet']}!{lb['addr']}={lb['text']}")
    return rep


def _cli(argv):
    """Skill chạy ngoài add-in (Claude có chạy được Python):
      python dien_ncc.py "<BOQ khung>.xlsx" "<báo giá>.xlsx|.pdf" --ncc "Tên" [--date dd.mm] [--brand HÃNG] [--discount 2]
             [--suffix "(VE)"] [--update] [--fee prelim] [--apply [--include all|"Sheet!X12,Sheet!X14"]] [--out ra.xlsx]
    Không --apply: in kế hoạch JSON (ô chắc chắn / cần xem, nhãn, phụ phí, đối chiếu tổng, hạng mục báo giá chưa dùng).
    --apply mặc định chỉ ghi ô "chắc chắn"; ô "cần xem" chỉ ghi khi người dùng đã duyệt (--include)."""
    import argparse
    import datetime
    import openpyxl
    from chon_gia import OpenpyxlGrid
    ap = argparse.ArgumentParser()
    ap.add_argument("boq")
    ap.add_argument("quote")
    ap.add_argument("--ncc", default="NCC")
    ap.add_argument("--date", default=datetime.date.today().strftime("%d.%m"))
    ap.add_argument("--brand", default="")
    ap.add_argument("--discount", default=None, help="chiết khấu người dùng nêu (đuôi nhãn)")
    ap.add_argument("--suffix", default="", help='hậu tố nhãn, VD "(VE)"')
    ap.add_argument("--update", action="store_true", help="báo giá cập nhật: ghi đè cột cũ của NCC/hãng này")
    ap.add_argument("--fee", default="", choices=["", "prelim"], help="phụ phí: trống = chưa trả lời (giá gốc) | prelim")
    ap.add_argument("--noi-suy-cap", action="store_true", help="CHỈ khi người dùng yêu cầu: nội suy giá cáp (theo lõi, rồi tiết diện)")
    ap.add_argument("--ngoai-suy-cap", action="store_true", help="CHỈ khi người dùng nói rõ 'ngoại suy': đường thẳng qua 2 mốc gần nhất (độ tin cậy thấp)")
    ap.add_argument("--cot-noi-suy", default="", help="BẮT BUỘC khi nội suy (HỎI người dùng): NCC = cột của NCC có giá dùng để nội suy (ưu tiên), hoặc cột khác V / SUPP5")
    ap.add_argument("--rate", default=None, help="tỷ giá khi báo giá ngoại tệ (USD…): giá ghi =giá*tỷ giá")
    ap.add_argument("--mult", default=None, help="hệ số người dùng nhân thêm (VD 1.69): =giá*tỷ giá*1.69")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--include", default="sure", help='"sure" | "all" | danh sách "Sheet!Ô,…" đã được duyệt')
    ap.add_argument("--total", type=float, default=None, help="tổng báo giá (trước VAT) để đối chiếu khi báo giá không ghi dòng tổng")
    ap.add_argument("--sheets", nargs="+", default=None, help="chỉ các sheet này (mặc định mọi sheet có khung)")
    ap.add_argument("--out", help="file kết quả (mặc định <BOQ>_dienGia.xlsx – KHÔNG ghi đè file gốc)")
    a = ap.parse_args(argv)
    wf, wv = openpyxl.load_workbook(a.boq), openpyxl.load_workbook(a.boq, data_only=True)
    names = a.sheets or [n for n in wf.sheetnames if n not in (HANDOFF_SHEET, "INDEX", "RATE")]
    grids = [OpenpyxlGrid(wf[n], wv[n]) for n in names]
    opts = {"brand": a.brand, "discount": a.discount, "suffix": a.suffix, "update": a.update, "fee": a.fee, "total": a.total,
            "interp_cable": a.noi_suy_cap, "extrap_cable": a.ngoai_suy_cap, "interp_col": a.cot_noi_suy, "rate": a.rate, "mult": a.mult}
    if (a.noi_suy_cap or a.ngoai_suy_cap) and not a.cot_noi_suy:
        ap.error("nội suy cần --cot-noi-suy: HỎI người dùng điền giá nội suy vào cột nào")
    is_pdf = a.quote.lower().endswith(".pdf")
    P = plan(grids, None if is_pdf else a.quote, a.ncc, a.date, opts, pdf_pages_from_file(a.quote) if is_pdf else None)
    if a.apply:
        inc = a.include if a.include in ("sure", "all") else {x.strip() for x in a.include.split(",") if x.strip()}
        P["applied"] = apply_plan(wf, P, inc)
        out = a.out or re.sub(r"(\.xls[xm])$", r"_dienGia\1", a.boq, flags=re.I)
        if os.path.abspath(out) == os.path.abspath(a.boq):
            raise SystemExit("Không ghi đè file BOQ gốc – chọn --out khác")
        wf.save(out)
        P["out"] = out
    print(json.dumps(P, ensure_ascii=False, indent=1, default=str))


if __name__ == "__main__":
    _cli(sys.argv[1:])
