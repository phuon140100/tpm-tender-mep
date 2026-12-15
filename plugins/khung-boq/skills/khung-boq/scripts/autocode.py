# -*- coding: utf-8 -*-
"""Gán mã vật tư (Code1_Sys) tự động cho dòng BOQ MEP.

- Chuẩn hóa: chữ thường, bỏ dấu; NHƯNG trước khi bỏ dấu, tách các cặp từ dễ nhầm
  (cáp/cấp, tủ/tư/từ, đèn/đến, máng/mạng).
- Dò trên MÔ TẢ DÒNG trước (qua chuỗi hệ thống), rồi mới dò các TIÊU ĐỀ NHÓM
  (gần nhất trước). Luật đầu tiên khớp sẽ thắng -> luật cụ thể đặt trước.
- Không khớp -> None (dòng tô hồng "CHƯA GÁN MÃ").
Thêm/sửa luật: chỉnh RULES bên dưới, chạy lại build_pricing.py.
"""
import re
import unicodedata

PRE = [  # (từ có dấu, thay thế) – áp dụng trên chữ thường có dấu
    ("cấp", "caap"), ("tủ", "tuu"), ("đến", "deen"), ("mạng", "maang"),
]


def norm(s):
    if s is None:
        return ""
    s = str(s).lower()
    for a, b in PRE:
        s = re.sub(rf"(?<!\w){a}(?!\w)", b, s)
    s = s.replace("đ", "d")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", s)


COMMON_FIRST = [
    (r"vat tu phu|phu kien can thiet|phu kien (ong|duong ong|lap dat)|^phu kien\b|bang keo|dau cosse", "SUB"),
    (r"kiem tra.*(dua vao hoat dong|ban giao)|\bt&c\b|testing|commissioning|van hanh va bao tri", "TC"),
    (r"chong chay lan|firestop", "FFIRE"),
    (r"sleeve|\bong lot\b", "SLEE"),
    (r"chong tham co ong|cat duc|tram tret", "CIV"),
    (r"dao lap|dao dat|dao va dap|dao.*dap dat", "DD"),
]
SUFFIX = {
    "SUB": {"E": "SUBE", "ELV": "SUBELV", "P": "SUBP", "MVAC": "SUBM", "F": "SUBF", "EQ": "SUBP"},
    "TC": {"E": "TCE", "ELV": "TCELV", "P": "TCP", "MVAC": "TCM", "F": "TCF", "EQ": "TCP"},
    "SLEE": {"E": "ESLEE", "ELV": "ESLEE", "P": "PSLEE", "MVAC": "MSLEE", "F": "FSLEE", "EQ": "PSLEE"},
    "CIV": {"E": "ECIV", "ELV": "ELVCIV", "P": "PCIV", "MVAC": "MCIV", "F": "FCIV", "EQ": "PCIV"},
    "DD": {"E": "DDE", "ELV": "DDE", "P": "DDP", "MVAC": "DDP", "F": "DDF", "EQ": "DDP"},
    "FFIRE": {k: "FFIRE" for k in ("E", "ELV", "P", "MVAC", "F", "EQ")},
}

RULES = {
    "E": [
        (r"dau noi.*(luoi|dien luc)|mua dien|\bevn\b|thoa thuan dau noi|xin phep", "MVFEE"),
        (r"dau (do|diesel)|bon dau|caap dau|muc dau|ong xa khoi|ong thoat khoi|po tieu am", "GEN"),
        (r"\bbe (do|may)\b", "ECIV"),              # bệ máy hệ điện hạ thế (chốt 14.12.2026)
        (r"chi phi|thu nghiem|kiem dinh|khao sat|so do don tuyen|ban chi dan|bien bao|bang ten", "TCE"),
        (r"cap trung the|dau cap.*trung the|hop noi cap", "MVCAB"),
        (r"trung the|22kv|24kv|\brmu\b|\blbs\b", "MVPANEL"),
        (r"may bien ap|\bmba\b|transformer", "TRANS"),
        (r"may phat|generator|\bats\b", "GEN"),
        (r"busway|thanh dan", "BUSWAY"),
        (r"isolator|cong tac cach ly", "ISOLATOR"),
        (r"cong tac|o cam|socket|mat na|\bpdu\b", "SSSO"),
        (r"dong ho dien|cong to|kwh", "EM"),
        (r"\bden\b|\bled\b|downlight|batten|\bexit\b|chieu sang|luminaire", "LGT"),
        (r"\btuu\b.*(dau|may phat)", "GEN"),
        (r"\btuu\b|\bdb[-\s]|\bmsb\b|\bsmdb\b|\blp[-\s]|\bev[-\s]|mccb|\bacb\b|tu bu", "DB"),
        (r"thang cap|mang cap|\bmang\b|trunking|cable tray|ladder", "TRAY"),
        (r"\bong mem (loi )?thep|\bong thep|\bong gi\b|\bgi\.?\d|\bimc\b|\bemt\b|\bong stk", "ESTK"),
        (r"hdpe|ong xoan|gan xoan", "CONDHDPE"),
        (r"\bong (dien|luon|pvc|mem|ruot ga)|ruot ga|box cho|hop cho|hop noi|hop chia", "CONDPVC"),
        (r"chong set|tiep dia|noi dat|coc (dong|thep|tiep)|kim thu|thanh noi|earth|dong tran", "EAR"),
        (r"(?<![\d.,])(1[6-9]|[2-9]\d|\d{3}) ?mm2|\d+c ?[-x ]? ?(?<![\d.,])(1[6-9]|[2-9]\d|\d{3})\b", "CABB"),   # cáp >=16mm2, kể cả "Cu/XLPE/PVC/FR 3C-25mm2" không có chữ "cáp"
        (r"\b\d+x\d+c\b|\b(cxv|cxfr|cvv|cvfr|cxe)\b", "CABS"),
        (r"\bcap\b|\bcu/|day dien|mm2|\bcv\b|\bcxv\b", "CABS"),
        (r"nang luong mat troi|solar|\bpv\b", "SOLAR"),
        (r"sac xe|ev charger", "EV"),
    ],
    "ELV": [
        (r"\bloa\b|am thanh|speaker|\bpa\b|amply|khuech dai cong suat|tien khuech dai|micro|phat nhac", "PA"),
        (r"kiem soat ra vao|access control|dau doc the|khoa tu|\bacs\b|mo cua|exit button|controller", "ACS"),
        (r"bao chay|dau bao|smoke|nut nhan|nut an|chuong|\bcoi\b|den bao|den chi thi|\bfacp\b|^module|dien tro (giam sat )?cuoi|dien thoai pccc|nguon phu", "FA"),
        (r"camera|cctv|dau ghi|\bnvr\b|o cung|man hinh", "CCTV"),
        (r"bai xe|barrier|kiem soat xe|parking|vong tu|go giam toc|gio cao su|thanh chan|khai bao the", "CARP"),
        (r"\bbms\b|building management|\bddc\b", "BMS"),
        (r"\bibs\b|khuech dai song|di dong|anten", "IBS"),
        (r"bao dong khan|emergency alarm|goi y ta|thong bao khan|hop kinh khan", "EAS"),
        (r"\bcap (caap )?nguon", "CABS"),
        (r"cap quang|cap maang|cat ?6|cat ?5|\butp\b|dong truc|cap tin hieu|cap dien thoai|\bpair\b|cap chong (chay|nhieu)", "CABE"),
        (r"door ?phone|intercom|tram goi|\btv\b|truyen hinh|catv|tong dai|dien thoai|\bdata\b|maang|\blan\b|switch|\brack\b|\bodf\b|patch|path panel|wifi|access point|router|\btel\b", "TEL"),
        (r"\bong (luon|pvc|mem|ruot ga)|ruot ga|hop cho|\bnot maang|trunking", "CONDPVC"),
        (r"thang cap|mang cap", "TRAY"),
    ],
    "P": [
        (r"xu ly nuoc thai|\bxlnt\b", "XLNT"),
        (r"bich chan|te thong hoi|thong hoi co luoi", "SUBP"),   # phụ kiện đường ống (mã tạm, cần soát)
        (r"\bbom\b|pump|dia chong xoay|cum bom", "PPUMP"),
        (r"bon nuoc|be nuoc|binh tich ap|\btank\b|muc nuoc", "TANK"),
        (r"may nuoc nong|binh nong lanh|heat pump|bom nhiet|water heater", "HEATER"),
        (r"lavabo|bon cau|xi bet|tieu nam|\bvoi\b|sen tam|huong sen|guong|thiet bi ve sinh|chau rua|p-trap|nut nhan xa"
         r"|sanitary|wash ?basin|water closet|urinal|faucet|\bmirror|grab ?bar|soap dispenser|paper (holder|dispenser)|hand dryer|bidet|lavator", "SANT"),
        (r"pheu thu|pheu thoat|ranh thu|thong tac|cleanout|floor drain|cau chan rac|roof drain|nap thu|muong thu", "FDRD"),
        (r"dong ho nuoc|water meter", "WM"),
        (r"\bvan\b|valve|y loc|ro loc|khop noi mem|dong ho (do )?ap|cong tac (ap suat|dong chay)", "PVAL"),
        (r"cach nhiet|cach am|bao on", "PINSU"),
        (r"ong gang|cast iron", "GANG"),
        (r"inox|\bsus\b|ss304", "INOX"),
        (r"\bppr\b", "PPRP"),
        (r"hdpe", "HDPEP"),
        (r"\bpp\b|giam am", "PP"),
        (r"cpvc", "CPVCP"),
        (r"upvc|\bpvc\b|ong nhua", "uPVCP"),
        (r"tuoi cay|irrigation", "IRRIGATION"),
        (r"ho boi|swimming|binh loc|mat (tra|caap|hut)", "SWIMMING"),
        (r"be tu hoai|septic", "ISEPTIC"),
        (r"ho ga|manhole", "MH"),                   # hố ga = mã MH (hệ số WEC) (chốt 14.12.2026)
        (r"dau noi.*(caap|thoat) nuoc|connection cost", "PFEE"),
    ],
    "MVAC": [
        (r"\bahu\b", "AHU"),
        (r"\bpau\b", "PAU"),
        (r"\bquat\b|\bfan\b|\bjet\b", "FAN"),
        (r"van gio|damper|\bvcd\b|\bfd\b|\bfsd\b|\bmfd\b|\bnrd\b|van (1|mot) chieu|van chan lua", "DAMPER"),
        (r"mieng (gio|hut|caap|thoi|thai)|louver|grille|diffuser|\b(rag|sag|eag|fal|eal)\b|cua gio|lam gio|mu gio|chup gio", "AIRG"),
        (r"\bloc\b|filter", "FILLTER"),
        (r"\bong (gio )?mem\b(?!.*(pvc|ruot|thep))|flexible", "FDUCT"),
        (r"ong gio.*(ei|chong chay)|\bei ?\d{2,3}\b", "DUCTEI"),
        (r"ong gio.*(inox|sus)", "DUCT INOX"),
        (r"^(co|loi|chech|giam|ba chac|te|cut)\b.*\d+ ?x ?\d+", "DUCT"),
        (r"cach nhiet.*(ø|phi) ?(6[.,]4|9[.,]5|12[.,]7|15[.,]9|19[.,]1|22[.,]2|25[.,]4|28[.,]6|31[.,]8|34[.,]9|38[.,]1|41[.,]3)\b|cach nhiet ong dong", "COPINSU"),
        (r"cach nhiet.*ngung|cach nhiet.*(ø|phi) ?\d+", "CONINSU"),
        (r"cach nhiet ong gio|tieu am|rockwool|cach nhiet", "DUCTINSU"),
        (r"ong gio|\bduct\b|ton ma kem", "DUCT"),
        (r"ong dong|copper|refnet|chia gas|chia ga", "COPP"),
        (r"nuoc ngung|condensate|\bong (nhua )?upvc|ong nhua", "CONP"),
        (r"cam bien|sensor|thermostat|dieu khien (tu xa|trung tam)|remote", "MSENSOR"),
        (r"dan nong|dan lanh|may lanh|dieu hoa|\bvrv\b|\bvrf\b|\bodu\b|\bfcu\b|\bidu\b|cassette|treo tuong|split", "AIRC"),
        (r"\bong gi\b|\bong thep", "GIM"),
        (r"\bkit\b|bo dieu khien|tuu dieu khien|simily|giam rung|lo xo", "MEQUIP"),
    ],
    "F": [
        (r"^module|^dien tro", "FA"),
        (r"^quat\b", "FAN"),
        (r"\bcap (caap )?nguon", "CABS"),
        (r"xa khi|chua chay khi|sol\W*khi|aerosol", "AEROSOL"),
        (r"\bbom\b|pump|jockey", "FPUMP"),
        (r"sprinkler|dau phun|drencher", "SPK"),
        (r"\bvan\b|valve|y loc|ro loc|khop noi mem|cong tac (dong chay|ap suat)|dong ho ap", "FVAL"),
        (r"\bco2\b", "CO2S"),
        (r"\bfoam\b|bot (hoa|chua chay)", "FOAM"),
        (r"cua sap|cua chong chay|fire shutter", "CUA"),
        (r"dong ho do|luu luong|cam bien ap", "FWM"),
        (r"boc (vach|tuong)|vach ngan chong chay|chong chay lan", "FFIRE"),
        (r"\bbinh\b|bau thuy tinh|lang phun|cuon voi|tuu chua chay|hop chua chay|tru chua chay|hong nuoc|\bfhc\b|voi chua chay|kinh quan sat|tieu lenh|noi quy|thiet bi chua chay", "FEQUIP"),
        (r"ong thep den|black", "BLACKP"),
        (r"\bong (thep|stk)|ma kem|\bdn ?\d+|gia do|treo ong", "FSTK"),
        (r"chong set|kim thu|tiep dia|noi dat|thoat set", "EAR"),
        (r"nghiem thu.*pccc|cap phep.*pccc|tham duyet", "FFEE"),
    ],
    "EQ": [
        (r"thang may|\blift\b|elevator", "LIFT"),
        (r"\bbep\b|hut mui|kitchen", "KITCHEN"),
        (r"may nuoc nong|binh nong lanh|heater", "HEATER"),
    ],
}

# Dò MÔ TẢ DÒNG theo ITEM_CHAIN, dò TIÊU ĐỀ NHÓM theo CTX_CHAIN
ITEM_CHAIN = {"MIX": ["E", "P", "MVAC", "F", "ELV", "EQ"], "E": ["E"], "ELV": ["ELV", "E"], "P": ["P", "E"], "MVAC": ["MVAC", "E"],
              "F": ["F", "ELV", "MVAC", "E"], "EQ": ["EQ", "P", "E"]}
CTX_CHAIN = {"MIX": [], "E": ["E"], "ELV": ["ELV"], "P": ["P"], "MVAC": ["MVAC"],
             "F": ["F", "MVAC", "ELV"], "EQ": ["EQ"]}
_C = {k: [(re.compile(p), c) for p, c in v] for k, v in RULES.items()}
_COMMON = [(re.compile(p), c) for p, c in COMMON_FIRST]


# ---- CHUẨN MÃ MỚI (file PROJECT-BOQ-DATA VER1): luật ưu tiên chạy TRƯỚC RULES, rồi đổi tên/địa phương hóa mã ----
OVERRIDES = {
    "E": [
        (r"(trung the.*(dau noi|xin phep))|((dau noi|xin phep).*trung the)", "MVFEE"),
        (r"dau noi.*(luoi|dien luc)|mua dien|\bevn\b|thoa thuan dau noi|xin phep", "EFEE"),
    ],
    "P": [
        (r"binh tich ap|accumulator", "ACCUM"),
        (r"tuu (dieu khien|dien) bom|tuu bom", "PDB"),
        (r"\bong (thep|stk)|ma kem|\bgi\b", "PSTK"),
    ],
    "MVAC": [
        (r"\blouver\b|cua gio ngoai troi", "LOUVER"),
        (r"box gio|plenum", "AIRPBOX"),
        (r"(\bfd\b|\bfsd\b|\bmfd\b|chong chay|ngan chay).*van gio|van gio.*(chong chay|ngan chay)|\b(fd|fsd|mfd)\b", "MFD"),
        (r"van gio|damper|\bvcd\b", "VCD"),
        (r"quat.*(hut khoi|tang ap|su co)|(hut khoi|tang ap).*quat", "SMFAN"),
        (r"\bchiller\b|may lam lanh nuoc", "CHAIRC"),
        (r"thap giai nhiet|cooling tower", "TOWER"),
        (r"bom nuoc lanh|bom giai nhiet|bom chiller", "CHPUMP"),
        (r"bon chiller|bon tich (nhiet|lanh)", "CHTANK"),
        (r"\bfcu\b|dan trao doi nhiet", "FCU"),
    ],
    "F": [
        (r"\bfm ?200\b", "FM200"),
        (r"tru chua chay|hong nuoc ngoai nha|\bfhydr", "FHYDR"),
        (r"binh chua chay|binh bot|xe day chua chay|binh co2|\bpfex", "PFEX"),
        (r"tuu chua chay|hop chua chay|cuon voi|vong chua chay|lang phun|\bfhc\b|voi chua chay|\bfcabinet", "FCABINET"),
        (r"\bhdpe\b", "FHDPE"),
        (r"\bong gi\b|\bgi ?\d", "FGI"),
    ],
}
RENAME = {"GANG": "PGANG", "INOX": "PINOX", "XLNT": "WTS", "FILLTER": "MEQUIP", "DAMPER": "VCD", "CUA": "FDOOR",
          "DUCT INOX": "MINOX", "GIM": "CHWP", "EV": "EVC", "LPG": "GAS", "MVHDPE": "MVCONDHDPE", "FOAM": "FM200"}
LOCAL = {  # mã dùng chung -> mã riêng theo hệ (chỉ khi sheet không phải hệ E)
    "CONDPVC": {"ELV": "ELVCONDPVC", "P": "PCONDPVC", "MVAC": "MCONDPVC", "F": "FCONDPVC", "EQ": "PCONDPVC"},
    "CONDHDPE": {"ELV": "ELVCONDHDPE", "P": "PCONDHDPE", "MVAC": "MCONDHDPE", "F": "FCONDHDPE", "EQ": "PCONDHDPE"},
    "CABS": {"ELV": "CABE", "P": "CABP", "MVAC": "CABM", "F": "CABF", "EQ": "CABP"},
    "CABB": {"ELV": "CABE", "P": "CABP", "MVAC": "CABM", "F": "CABF", "EQ": "CABP"},
    "TRAY": {"MVAC": "MTRAY"},
    "ESTK": {"P": "PSTK", "F": "FSTK", "MVAC": "CHWP", "EQ": "PSTK"},
}
_O = {k: [(re.compile(p), c) for p, c in v] for k, v in OVERRIDES.items()}


def _final(system, code):
    if code is None:
        return None
    code = RENAME.get(code, code)
    return LOCAL.get(code, {}).get(system, code)


def _suggest(system, desc, contexts=()):
    """system: E/ELV/P/MVAC/F/EQ; contexts: tiêu đề nhóm, GẦN NHẤT TRƯỚC."""
    t = norm(desc)
    for rx, code in _COMMON:
        if rx.search(t):
            if system == "MIX":
                return None   # sheet lẫn MEP: không đoán mã chung, để gán tay
            return SUFFIX.get(code, {}).get(system, code)
    for s in ITEM_CHAIN.get(system, [system]):
        for rx, code in _C.get(s, []):
            if rx.search(t):
                return code
    for c in contexts:
        tc = norm(c)
        for s in CTX_CHAIN.get(system, [system]):
            for rx, code in _C.get(s, []):
                if rx.search(tc):
                    return code
    return None


def suggest(system, desc, contexts=()):
    """Gán mã (đã đổi sang chuẩn mới + địa phương hóa theo hệ). None = chưa gán."""
    t = norm(desc)
    for rx, code in _O.get(system, []):
        if rx.search(t):
            return code
    return _final(system, _suggest(system, desc, contexts))
