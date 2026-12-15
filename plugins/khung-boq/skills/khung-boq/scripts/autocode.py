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

PRE = [  # (từ có dấu, thay thế) – áp dụng trên chữ thường có dấu: GIỮ PHÂN BIỆT các từ chỉ khác nhau ở dấu
    ("cấp", "caap"), ("tủ", "tuu"), ("đến", "deen"), ("mạng", "maang"),
    # 15.12.2026: "công tắc" (switch) ≠ "công tác" (công việc); "dầu" (oil) ≠ "đầu" (đầu dò, đầu nối, đầu phun…)
    ("công tắc", "cong taac"), ("dầu", "daau"),
    ("cát", "caat"),          # cát (sand) ≠ cắt (cut: "cắt đục", "cắt mặt đường")
]
# Dòng gõ KHÔNG DẤU không phân biệt được -> đoán theo ngữ cảnh (cách cũ) rồi đổi sang đúng dạng đã đánh dấu ở trên
_CONG_VIEC = (r"khac|dao|lap|chuan bi|xay|hoan thien|thao|van chuyen|thu|nghiem thu|ve sinh|bao ve|phu tro|chung|thi cong"
              r"|ky thuat|coc|dat|be tong|van khuon|cot thep|ket cau|trat|son|bat|boc|cach nhiet|lap dat|do|kiem tra|quan ly")
GUESS_NO_ACCENT = [
    (rf"\bcong tac\b(?! (?:{_CONG_VIEC})\b)", "cong taac"),
    (r"\bdau (diesel|do\b(?! ?(nhiet|khoi|lua|chay|gas|tia|bao|muc|ap|do am|dia chi))|nhien lieu|fo\b|mo\b)", r"daau \1"),
    (r"\b(bon|caap|muc|bom|loc|kho|be) dau\b", r"\1 daau"),
    (r"\bcat (?=(lap|dem|den|san|vang|hat|mon|to)\b)", "caat "),
    (r"\b(lap|dap|rai|do|lot) cat\b", r"\1 caat"),
]


def _has_accent(s):
    return "đ" in s or unicodedata.normalize("NFD", s) != s


def norm(s):
    if s is None:
        return ""
    # NFC trước: chữ có dấu TÁCH RỜI ("u" + dấu hỏi riêng – file xuất từ Google Sheets/máy Mac, dự án alias TGI 15.12.2026)
    # làm "tủ/cấp" không đổi được thành "tuu/caap" -> tủ điện không ra DB, mã theo nhầm tiêu đề cũ
    s = unicodedata.normalize("NFC", str(s)).lower()
    accented = _has_accent(s)
    for a, b in PRE:
        s = re.sub(rf"(?<!\w){a}(?!\w)", b, s)
    s = s.replace("đ", "d")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = re.sub(r"\s+", " ", s)
    if not accented:
        for a, b in GUESS_NO_ACCENT:
            s = re.sub(a, b, s)
    # CĐT gõ SAI dấu ("Công tác dòng chảy" – alias PKU): đi kèm các chữ này thì chắc chắn là công TẮC
    s = re.sub(r"\bcong tac (?=(dong chay|ap suat|phao|giam sat|hanh trinh|cua|den|don|doi|ba|[1-3] chieu|cam ung|the|muc)\b)",
               "cong taac ", s)
    return s


COMMON_FIRST = [
    # Vật tư phụ (dòng BƠM / hệ thống cấp dầu "kèm van, nối mềm… và phụ kiện cần thiết" KHÔNG phải vật tư phụ – xem NOT_SUB)
    (r"vat tu phu|phu kien can thiet|phu kien (ong|duong ong|lap dat)|^phu kien\b|bang keo|dau cosse|vat tu can thiet"
     r"|necessary materials for completion", "SUB"),
    # cát lấp / cát đệm / lấp cát rãnh hệ thống chờ = mã ĐÀO ĐẤT của hệ đó DDE/DDP/DDF (người dùng chốt 15.12.2026, alias TLDA)
    (r"^\W*((cong tac|thi cong|cung caap|vat lieu) )?caat (lap|dem|den|san|vang|hat|lot|dap)\b(?! .*(hoan tra|mat duong|via he))|^\W*((cong tac|thi cong) )?(lap|dap|rai|do|lot) caat\b(?!.*(hoan tra|mat duong|via he))"
     r"|^\W*(sand (bedding|backfill)|backfill(ing)? (with )?sand)", "DD"),
    (r"kiem tra.*(dua vao hoat dong|ban giao)|\bt&c\b|testing|commissioning|van hanh va bao tri", "TC"),
    (r"chong chay lan|firestop", "FFIRE"),
    (r"sleeve|\bong lot\b", "SLEE"),
    (r"chong tham co ong|cat duc|tram tret|tru be tong|concrete pedestal|\bho van\b|mong tru|pole foundation", "CIV"),   # "Hố van" = CIV, "Hộp van" = van
    (r"dao lap|dao dat|dao va dap|dao.*dap dat|dao va (tai )?lap|dao.*tai lap", "DD"),   # "Đào và tái lắp đường đất" (TGI 15.12.2026)
    # "Thử áp / thử kín …" = chi phí thử nghiệm của hệ (TGI 15.12.2026: trước đây ra mã ống theo tiêu đề nhóm)
    (r"^\W*thu (ap|kin|ap luc|tai|nghiem)\b|pressure test|leak test", "TC"),
]
# Dòng THIẾT BỊ CHÍNH có nhắc "phụ kiện cần thiết" (bơm Q=…, hệ thống cấp dầu) không phải vật tư phụ (chốt 15.12.2026, MIS VER 01)
NOT_SUB = re.compile(r"^(cung caap (va lap dat )?)?(\w+ )?(bom|pump)\b|\bq ?= ?\d.*\bh ?= ?\d|^he thong caap daau|bon daau ngam")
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
        # cáp trung thế ghi quy cách "3C-70mm2 … 24KV (từ MVSG.A đến MVSG.C)" / "Cáp trung thế … (từ tủ trung thế…)" = MVCAB
        (r"^\W*(cap trung the|\d ?c ?[-x]? ?\d+ ?mm2.*(24|22) ?kv)", "MVCAB"),
        (r"\bmvs[bg]\b|\bmvs[bg]-|\brmu\b|tuu trung the", "MVPANEL"),   # tủ trung thế MVSB/MVSG/RMU (kể cả tên có "EVN")
        (r"kiosk|tram hop bo", "MVKIOS"),
        (r"dau noi.*(luoi|dien luc)|mua dien|\bevn\b|thoa thuan dau noi|xin phep", "MVFEE"),
        # "dầu DO" (diesel) – KHÔNG phải "đầu dò" nhiệt/khói (cùng chữ không dấu; TGI 15.12.2026: đầu dò báo cháy ra GEN)
        (r"daau (diesel|do\b|fo\b|nhien lieu)|(bon|caap|muc|loc|bom) daau|ong xa khoi|ong thoat khoi|po tieu am", "GEN"),
        (r"muong cap.*trung the|trung the.*muong cap|medium voltage cable trench", "MVCIV"),
        (r"\bbe (do|may)\b|\bho ga\b|manhole|muong cap|cable trench", "ECIV"),   # bệ máy, hố ga điện (chốt 14/15.12.2026)
        (r"chi phi|thu nghiem|kiem dinh|khao sat|so do don tuyen|ban chi dan|bien bao|bang ten", "TCE"),
        (r"cap trung the|dau cap.*trung the|hop noi cap|(\dc|mm2).*(24 ?kv|22 ?kv)", "MVCAB"),   # DSTA hạ thế vẫn là cáp thường
        (r"may bien ap|\bmba\b|transformer", "TRANS"),           # trước MVPANEL: "Máy biến áp 22KV/0.4KV" là TRANS
        (r"trung the|22kv|24kv|\blbs\b", "MVPANEL"),
        (r"may phat|generator|\bats\b", "GEN"),
        (r"busway|thanh dan", "BUSWAY"),
        (r"isolator|cong taac cach ly", "ISOLATOR"),
        (r"sac xe|ev charg", "EV"),                              # trước DB ("EV charging" không phải tủ EV-)
        (r"knx (lighting )?controller|lighting controller", "DB"),   # bộ điều khiển chiếu sáng KNX nối tủ
        (r"\bloa\b|loudspeaker", "PA"),                          # loa trong mục "HỆ THỐNG ĐIỆN, ĐIỆN NHẸ"
        # "công tác" (CÔNG VIỆC) và "công tắc" (switch) giống nhau khi bỏ dấu: "Công tác khác / đào / lắp đặt…" KHÔNG phải công tắc
        # (alias TLDA 15.12.2026: "Cát lấp" dưới nhóm "Công tác khác" ra SSSO). Đế âm = phụ kiện công tắc, ổ cắm (người dùng chốt)
        (r"cong taac"
         r"|o cam|socket|mat na|\bpdu\b|^\W*((cung caap|lap dat)( va lap dat)? )?de am\b", "SSSO"),
        (r"dong ho dien|cong to|kwh", "EM"),
        (r"\bden\b|\bled\b|downlight|batten|\bexit\b|chieu sang|luminaire", "LGT"),
        (r"\btuu\b.*(daau|may phat)", "GEN"),
        (r"\btuu\b|\bdb[-\s]|\bmsb\b|\bsmdb\b|\blp[-\s]|\bev[-\s]|mccb|\bacb\b|tu bu", "DB"),
        (r"thang cap|mang cap|\bmang\b|trunking|cable tray|ladder", "TRAY"),
        # ống luồn dây GI / thép (IMC, EMT, ống mềm lõi thép) = CONDGI – người dùng chốt 15.12.2026 ("GI D20")
        (r"\bong mem (loi )?thep|\bong thep|\bong gi\b|\bgi\.?\d|^\W*gi\b|\bimc\b|\bemt\b|\bong stk", "CONDGI"),
        (r"hdpe|ong xoan|gan xoan", "CONDHDPE"),
        (r"\bong (dien|luon|pvc|mem|ruot ga|ghen)|luon day|ruot ga|box cho|hop cho|hop noi|hop chia", "CONDPVC"),
        (r"chong set|tiep dia|noi dat|coc (dong|thep|tiep)|kim thu|thanh noi|earth|dong tran|han hoa nhiet|exothermic", "EAR"),
        (r"(?<![\d.,])(1[6-9]|[2-9]\d|\d{3}) ?mm2|\d+c ?[-x ]? ?(?<![\d.,])(1[6-9]|[2-9]\d|\d{3})\b", "CABB"),   # cáp >=16mm2, kể cả "Cu/XLPE/PVC/FR 3C-25mm2" không có chữ "cáp"
        (r"\b\d+x\d+c\b|\b(cxv|cxfr|cvv|cvfr|cxe)\b", "CABS"),
        (r"\bcap\b|\bcu/|day dien|mm2|\bcv\b|\bcxv\b", "CABS"),
        (r"nang luong mat troi|solar|\bpv\b", "SOLAR"),
        (r"sac xe|ev charger", "EV"),
    ],
    "ELV": [
        (r"\bloa\b|am thanh|speaker|\bpa\b|amply|khuech dai cong suat|tien khuech dai|micro|phat nhac", "PA"),
        (r"kiem soat ra vao|access control|dau doc the|khoa tu|\bacs\b|mo cua|exit button|controller", "ACS"),
        (r"bao chay|dau bao|smoke|nut nhan|nut an|chuong|\bcoi\b|den bao|den chi thi|\bfacp\b|^module|dien tro (giam sat )?cuoi"
         r"|dien thoai (pccc|cuu hoa)|fireman telephone|nguon phu|dau do (nhiet|khoi|lua|gas|tia)|detector", "FA"),
        (r"camera|cctv|dau ghi|\bnvr\b|o cung|man hinh", "CCTV"),
        (r"bai xe|barrier|kiem soat xe|parking|vong tu|go giam toc|gio cao su|thanh chan|khai bao the", "CARP"),
        (r"\bbms\b|building management|\bddc\b", "BMS"),
        (r"\bibs\b|khuech dai song|di dong|anten|\bpoi\b|coupler|trich cong suat|splitter|bo chia \d+ duong", "IBS"),
        (r"bao dong khan|emergency alarm|goi y ta|thong bao khan|hop kinh khan", "EAS"),
        (r"\bcap (caap )?nguon", "CABS"),
        (r"cap quang|cap maang|cat ?6|cat ?5|\butp\b|dong truc|cap tin hieu|cap dien thoai|\bpair\b|cap chong (chay|nhieu)", "CABE"),
        (r"door ?phone|intercom|tram goi|\btv\b|truyen hinh|catv|tong dai|dien thoai|\bdata\b|maang|\blan\b|switch|\brack\b|\bodf\b|patch|path panel|wifi|access point|router|\btel\b", "TEL"),
        (r"\bong (luon|pvc|mem|ruot ga|ghen)|luon day|ruot ga|hop cho|\bnot maang|trunking", "CONDPVC"),
        (r"thang cap|mang cap", "TRAY"),
    ],
    "P": [
        (r"xu ly nuoc thai|\bxlnt\b", "XLNT"),
        (r"bich chan|te thong hoi|thong hoi co luoi", "SUBP"),   # phụ kiện đường ống (mã tạm, cần soát)
        # "Cung cấp lắp đặt hoàn thiện hệ thống hồ bơi gồm bơm lọc…" = SWIMMING, trước BƠM
        (r"(lap dat|cung caap).{0,30}(he thong )?ho boi|^he thong ho boi|swimming pool (system|equipment)", "SWIMMING"),
        (r"\bbom\b|pump|dia chong xoay|cum bom|\bq ?=.*\bh ?=", "PPUMP"),   # dòng chỉ ghi "SP-11/12, Q=18m3/h, H=10m"
        (r"bon nuoc|be nuoc|binh tich ap|\btank\b|muc nuoc", "TANK"),
        (r"may nuoc nong|binh nong lanh|heat pump|bom nhiet|water heater", "HEATER"),
        (r"lavabo|bon cau|xi bet|tieu nam|\bvoi\b|sen tam|huong sen|guong|thiet bi ve sinh|chau rua|p-trap|nut nhan xa"
         r"|sanitary|wash ?basin|water closet|urinal|faucet|\bmirror|grab ?bar|soap dispenser|paper (holder|dispenser)|hand dryer|bidet|lavator", "SANT"),
        (r"pheu thu|pheu thoat|ranh thu|thong tac|cleanout|floor drain|cau chan rac|cau thu|roof drain|nap thu|muong thu|chup thong hoi|vent cap", "FDRD"),
        (r"dong ho nuoc|water meter", "WM"),
        (r"\bvan\b|valve|y loc|ro loc|khop noi mem|dong ho (do )?ap|cong taac (ap suat|dong chay)", "PVAL"),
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
        # người dùng chốt 16.12.2026: lưới chắn côn trùng ISN, van gió một chiều NRD, van chặn lửa MFD, louver LOUV – tách khỏi
        # VCD/AIRG (trước đây dòng kích thước dưới các tiêu đề này lấy nhầm AIRG/VCD theo ngữ cảnh)
        (r"^\W*(insect (screen|mesh)|luoi chan con trung)|^\W*\(?i\.?s\)?$", "ISN"),
        (r"non.?return damper|\bnrd\b|van gio (1|mot) chieu", "NRD"),
        (r"\bprd\b|pressure relief damper|van (gio )?xa ap", "DAMPER"),          # van gió xả áp (PRD) = VCD, không phải chặn lửa
        (r"(fire|smoke) damper|\bmfd\b|\bfsd\b|van ch[aă]n lua", "MFD"),
        (r"van gio|damper|\bvcd\b|\bfd\b|van (1|mot) chieu", "DAMPER"),
        (r"mieng (gio|hut|caap|thoi|thai)|grille|diffuser|\b(rag|sag|eag|fag|dl)\b", "AIRG"),   # FAG = miệng gió tươi (MIS)
        (r"louver|\b(fal|eal)\b|cua (lay |thai )?gio (tuoi|thai|ngoai troi)", "LOUV"),
        (r"cua gio|lam gio|mu gio|chup gio", "AIRG"),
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
        # họng tiếp nước (FDC), trụ cấp nước chữa cháy, tủ dụng cụ phá dỡ = FEQUIP; bình giãn nở cụm bơm = FPUMP;
        # sơn lót/băng quấn chống ăn mòn ống = FSTK (chốt 15.12.2026 theo khung MIS VER 01)
        (r"hong tiep|\bfdc\b|fire department connection|dung cu pha|break glass|tru (caap nuoc )?chua chay|fire hydrant", "FEQUIP"),
        (r"binh gian no|expansion tank", "FPUMP"),
        (r"chong an mon|premcote|son lot", "FSTK"),
        (r"xa khi|chua chay khi|sol\W*khi|aerosol", "AEROSOL"),
        (r"\bbom\b|pump|jockey", "FPUMP"),
        (r"sprinkler|dau phun|drencher", "SPK"),
        (r"\bvan\b|valve|y loc|ro loc|khop noi mem|cong taac (dong chay|ap suat)|dong ho ap", "FVAL"),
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
        (r"^\W*(thanh|day|cap) noi dat|^\W*thanh (dong )?tiep dia", "EAR"),   # "Thanh nối đất các tủ rack" không phải TỦ
        (r"\bmvsb\b|\brmu\b", "MVPANEL"),                      # "TỦ MVSB-EVN-TH (RMU 1)" là tủ, không phải phí EVN
        (r"\bmccp?\b", "DB"),                                    # tủ MCCP (chỉ hệ Điện; sheet PCCC giữ theo ngữ cảnh)
        (r"dau noi.*(luoi|dien luc)|mua dien|\bevn\b|thoa thuan dau noi|xin phep", "EFEE"),
    ],
    "P": [
        (r"binh tich ap|accumulator", "ACCUM"),
        (r"^\W*bon (nuoc|inox|chua|nhua)|^\W*bon\b[^,]*\d+([.,]\d+)? ?m3", "TANK"),   # "Bồn INOX 3m3" là BỒN, không phải ống inox
        (r"be quan tinh|inertia base", "PCIV"),
        (r"tuu (dieu khien|dien) bom|tuu bom", "PDB"),
        (r"\bong (thep|stk)|ma kem|\bgi\b", "PSTK"),
    ],
    "MVAC": [
        # ống đồng / ống nước ngưng "kèm cách nhiệt" là ỐNG (khung nộp alias TGI, 15.12.2026), trước luật cách nhiệt
        (r"^\W*(ong dong )?(ø|phi) ?\d+([.,]\d+)?.*(kem|co) cach nhiet", "COPP"),
        (r"nuoc ngung.*(kem|co) cach nhiet", "CONP"),
        (r"^\W*(noi mem|ong gio mem|khop noi mem)|flexible (connector|duct)", "FDUCT"),
        # chốt 15.12.2026 theo khung MIS VER 01
        (r"^(bo dieu khien|thermostat)|gateway|bacnet|^bo chia ga|branch kit", "MEQUIP"),
        (r"^ong dong\b", "COPP"),
        (r"cach nhiet.*ngung", "CONINSU"),
        (r"^(he thong )?(ong )?(thoat )?nuoc ngung|^condensate", "CONP"),
        (r"dien gas|nap gas|gas bo sung|gas charging", "TCM"),
        (r"^\d+([.,]\d+)? ?mm$", "DUCT"),                       # dòng chỉ có độ dày tôn ống gió "0.58mm"
        (r"^son (bao ve|chong)", "SUBM"),
        (r"^ac-", "AIRC"),                                       # máy PAC AC-CP-01
        (r"\blouver\b|cua gio ngoai troi|\b(fal|eal)\b.*(con trung|insect)", "LOUV"),   # FAL/EAL có lưới chắn côn trùng (mã LOUV – người dùng đổi 16.12.2026)
        (r"box gio|plenum", "AIRPBOX"),
        (r"non.?return damper|\bnrd\b|van gio (mot|1) chieu", "NRD"),          # người dùng chốt 16.12.2026
        (r"(\bfd\b|\bfsd\b|\bmfd\b|chong chay|ngan chay).*van gio|van gio.*(chong chay|ngan chay)|\b(fd|fsd|mfd)\b|(fire|smoke) damper|van chan lua", "MFD"),
        (r"van gio|damper|\bvcd\b", "VCD"),
        (r"quat.*(hut khoi|tang ap|su co)|(hut khoi|tang ap).*quat|\b(seaf|sef|paf|spf)\b", "FANEI"),
        (r"\bchiller\b|may lam lanh nuoc", "CHAIRC"),
        (r"thap giai nhiet|cooling tower", "TOWER"),
        (r"bom nuoc lanh|bom giai nhiet|bom chiller", "CHPUMP"),
        (r"bon chiller|bon tich (nhiet|lanh)", "CHTANK"),
        (r"\bfcu\b|dan trao doi nhiet", "FCU"),
    ],
    "F": [
        (r"(nozzle|dau phun).*\bfm ?200\b|\bfm ?200\b.*(nozzle|dau phun)", "FMNZ"),   # đầu phun FM200 – người dùng chốt 16.12.2026
        (r"\bfm ?200\b", "FM200"),
        (r"tru chua chay|hong nuoc ngoai nha|\bfhydr", "FHYDR"),
        (r"binh chua chay|binh bot|xe day chua chay|binh co2|\bpfex", "PFEX"),
        (r"tuu chua chay|hop chua chay|cuon voi|vong chua chay|lang phun|\bfhc\b|voi chua chay|\bfcabinet", "FCABINET"),
        (r"\bhdpe\b", "HDPEP"),                                 # ống HDPE cấp nước chữa cháy = HDPEP (VER 01)
        (r"\bong gi\b|\bgi ?\d", "FGI"),
    ],
    "ELV": [   # chốt 15.12.2026 theo khung MIS VER 01 – chỉ dò trên MÔ TẢ DÒNG (không dò tiêu đề nhóm)
        (r"(o cam|socket)\W+hdmi|hdmi socket|rj45|o cam (maang|dien thoai)|(data|telephone) (socket|outlet)", "TEL"),
        (r"poi_|\bpoi\b|ket hop song", "IBS"),
        (r"^\W*(wifi|access point)", "TEL"),                        # "Wifi Controller" là thiết bị mạng (không phải ACS)
        (r"dau do (nhiet|ap|do am)|temperature|humidity|pressure sensor", "BMS"),   # đầu dò BMS (chỉ hệ ELV)
        (r"^\W*(o cam|socket|outlet)", "SSSO"),                 # ổ cắm điện khác trong hệ ELV – chỉ dòng BẮT ĐẦU bằng
                                                                  # ổ cắm ("Tủ rack … 6 lỗ cắm", "đầu ghi … ổ cắm" không phải)
        (r"(switch|chuyen mach).*cctv|cctv.*(switch|chuyen mach)", "CCTV"),
        # thiết bị mạng/viễn thông = TEL, không phải cáp CABE dù mô tả có chữ UTP
        (r"patch ?panel|bang phoi day|\bswitch\b|chuyen mach|\bpdu\b|media converter|chuyen doi quang|\bsfp\b"
         r"|tuu cap quang|fiber distribution|\bodf\b", "TEL"),
    ],
}
# Luật dùng cho MỌI hệ, chạy trước tất cả (chốt 15.12.2026 theo khung MIS VER 01)
GLOBAL = [
    (r"duct bank", "CONDGI"),                    # người dùng chốt 15.12.2026: gộp ESTK (thép tráng kẽm hệ điện) vào CONDGI
    (r"(water supply|stormwater|wastewater|sewage)( infrastructure)? connection cost"
     r"|(chi phi|phi) dau noi.{0,20}(caap nuoc|nuoc mua|nuoc thai)", "PFEE"),
    (r"fire.?fighting infrastructure|ha tang pccc", "FFEE"),
    (r"giay phep dau noi|utility connection permit|thoa thuan dau noi dien", "MVFEE"),
    (r"^\W*(he thong|mang) tuoi\b|^\W*irrigation system", "IRRIGATION"),     # "Hệ thống tưới" (cảnh quan) – 15.12.2026
    (r"^\W*lo thoat nuoc|weep hole", "FDRD"),                               # "Lỗ thoát nước hông WH" – 15.12.2026
    # mã mới người dùng chốt 16.12.2026 (BOQ BNM). Lưới chắn côn trùng: chỉ dòng BẮT ĐẦU bằng nó
    # ("Cửa lấy gió tươi kèm lưới chắn côn trùng" vẫn là LOUVER)
    (r"^\W*(insect (screen|mesh)|luoi chan con trung)", "ISN"),
    (r"odou?r control cap|chup (loc )?(xu ly )?khu mui", "OCC"),
    (r"flanged (socket|adapter) mj|\bmoi noi (mat bich )?mj\b", "FSMJ"),
    (r"^\W*(floor )?clean ?out|^\W*(nap|cua) (thong tac|thao tac|ve sinh) san", "FCO"),     # người dùng chốt 16.12.2026
    (r"vent cowl|chup thong hoi", "VCOWL"),
    (r"sig(ht|n) glass|kinh quan sat", "SGLS"),                                                # người dùng chốt 16.12.2026 ("Sign glass" = lỗi gõ của CĐT)                                                   # người dùng chốt 16.12.2026
    (r"^\W*(water meter|dong ho nuoc)", "WM"),
]
_G = [(re.compile(p), c) for p, c in GLOBAL]
RENAME = {"LOUVER": "LOUV", "GANG": "PGANG", "INOX": "PINOX", "XLNT": "WTS", "FILLTER": "MEQUIP", "DAMPER": "VCD", "CUA": "FDOOR",
          "DUCT INOX": "MINOX", "GIM": "CHWP", "EV": "EVC", "LPG": "GAS", "MVHDPE": "MVCONDHDPE", "ESTK": "CONDGI", "FOAM": "FM200"}
LOCAL = {  # mã dùng chung -> mã riêng theo hệ (chỉ khi sheet không phải hệ E)
    "CONDPVC": {"ELV": "ELVCONDPVC", "P": "PCONDPVC", "MVAC": "MCONDPVC", "F": "FCONDPVC", "EQ": "PCONDPVC"},
    "CONDHDPE": {"ELV": "ELVCONDHDPE", "P": "PCONDHDPE", "MVAC": "MCONDHDPE", "F": "FCONDHDPE", "EQ": "PCONDHDPE"},
    "CABS": {"ELV": "CABE", "P": "CABP", "MVAC": "CABM", "F": "CABF", "EQ": "CABP"},
    "CABB": {"ELV": "CABE", "P": "CABP", "MVAC": "CABM", "F": "CABF", "EQ": "CABP"},
    "CABE": {"F": "CABF"},                                   # cáp tín hiệu trong hệ PCCC = CABF (VER 01)
    "TRAY": {"MVAC": "MTRAY"},
    "CONDGI": {"P": "PSTK", "F": "FSTK", "MVAC": "CHWP", "EQ": "PSTK"},   # như ESTK trước 15.12.2026 ở hệ khác Điện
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
        if code == "SUB" and NOT_SUB.search(t):
            continue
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


def _ctx_adjust(system, t, code, contexts, section):
    """Chỉnh mã theo NGỮ CẢNH (chốt 15.12.2026 theo khung MIS VER 01).
    contexts: tiêu đề nhóm gần nhất trước; section: tiêu đề MỤC có STT chữ (A, B.2, C…) đang chứa dòng."""
    c0 = norm(contexts[0]) if contexts else ""
    sec = norm(section)
    if system in ("E", "MIX") and "leed" in sec and code not in ("EVC", "SOLAR"):
        return "LEED"                                        # mục "YÊU CẦU LEED": mọi dòng (trừ trạm sạc, điện mặt trời)
    if system == "E" and code in ("SUBE", "TCE") and re.search(r"may phat|generator", sec):
        return "GEN"                                         # mục máy phát: vật tư phụ, chi phí khác = GEN
    if system == "E" and code == "SUBE" and re.search(r"trung the|medium voltage", c0):
        return "MVSUB"                                       # vật tư phụ ngay dưới nhóm cáp/tủ trung thế
    # Hệ BÁO TRỘM (người dùng duyệt 15.12.2026, alias PKU): THIẾT BỊ trong nhóm báo trộm = BURGLAR;
    # cáp, ống luồn, thang máng, vật tư phụ, thử nghiệm trong nhóm giữ mã riêng của chúng
    _BURG = r"bao trom|chong trom|burglar|intrusion|intruder"
    if system in ("ELV", "MIX", "E") and (re.search(_BURG, t) or re.search(_BURG, " | ".join(norm(c) for c in list(contexts or [])) + " | " + sec)) \
            and not re.search(r"^\W*(cap|ong|thang|mang|khay|hop cap|day|nep)\b|\bcable|conduit|\btray\b|trunking|ladder"
                              r"|vat tu phu|phu kien|thu nghiem|kiem tra|chay thu|testing|commissioning|nhan cong", t) \
            and code not in ("SUBELV", "TCELV", "SUB", "TC", "CABE", "CABS"):
        return "BURGLAR"
    # ---- khung nộp alias TGI (15.12.2026) ----
    c01 =" | ".join(norm(c) for c in list(contexts or [])[:2])
    c3 = " | ".join(norm(c) for c in list(contexts or [])[:3])     # busway: nhóm con theo từng tuyến "AL-2000A … Từ MBA đến MSB"
    if system == "E" and re.search(r"busway|thanh dan", c3) and code in (None, "TRANS", "DB", "EAR", "BUSWAY") \
            and not re.search(r"^\W*(tuu|cap|coc|day)\b|tiep dia|noi dat|han hoa nhiet|exothermic|mm2|\bcu/|dien tro|hop kiem tra", t) \
            and not (code == "DB" and re.search(r"\btuu\b|mccb|\bacb\b|chia dien", t)):   # "Đấu nối với tủ điện", tap-off MCCB = DB
        return "BUSWAY"                                      # phụ kiện busway (Elbow, Flexible link, đầu nối MBA…)
    if system == "MVAC" and code == "DUCT" and re.search(r"chong chay|\bei ?\d{2,3}\b", c0) and not re.search(r"khong chong chay", c0) \
            and re.search(r"^\W*(ong gio|\d+([.,]\d+)? ?mm\b)", t):
        return "DUCTEI"                                      # "Ống gió dày 0.75mm" dưới nhóm "Loại chống cháy EI60"
    if system == "MVAC" and code in ("VCD", "AIRG", None) and re.fullmatch(r"\W*\d+ ?x ?\d+\W*", t):
        if re.search(r"\b(mfd|fd|fsd)\b|van chan lua|chong chay|ngan chay", c0):
            return "MFD"                                     # kích thước "1800x500" dưới nhóm "Van chặn lửa (MFD)"
    if system == "MVAC" and code == "DUCT" and re.search(r"inox|stainless|\bsus\b", c0):
        return "MINOX"                                       # "0.58mm" dưới nhóm "Đường ống gió - inox 304"
    if system == "MVAC" and re.search(r"\bpau\b", t):
        return "PAU"                                         # "ODU-01-PAU.01…", "Bộ kit kết nối PAU với ODU"
    if system == "MVAC" and re.search(r"\bodu\b|dan nong", t) and not re.search(r"\bahu\b", t):
        if "cum ahu" in c0:
            return "AHU"                                     # dàn nóng thuộc cụm AHU = AHU; cụm PAU/FCU = FCU
        if re.search(r"cum (pau|fcu)", c0):
            return "FCU"
    if system in ("P", "MIX") and re.search(r"he thong ho boi|swimming pool (system|work)", t) \
            and re.search(r"^\W*(chi phi|cung caap|lap dat|tron goi|hoan thien)", t):
        return "SWIMMING"                                    # dòng trọn gói hệ thống hồ bơi (kể cả "Chi phí … hồ bơi")
    if system in ("P", "MIX") and re.search(r"(he thong|traam|tram) xu li? nuoc thai|wastewater treatment|\bxlnt\b", sec) \
            and not (code or "").startswith("SUB"):
        return "WTS"                                         # mục "HỆ THỐNG XỬ LÝ NƯỚC THẢI" (trọn gói, quan trắc) = WTS (khung nộp EHL)
    if system in ("P", "MIX") and re.search(r"tuoi (co|cay)|irrigation", sec) and not re.search(r"\bbom\b|pump", t) \
            and not (code or "").startswith("SUB"):
        return "IRRIGATION"                                  # mục hệ thống tưới: mọi dòng trừ bơm, vật tư phụ
    return code


# ---- Luật người dùng chốt 15.12.2026 (ưu tiên CAO NHẤT, sau mọi luật khác) ----
_FAN = re.compile(r"\bquat\b|\bfans?\b|^\W*(s?eaf|faf|s?ef|seaf|paf|spf|ppf|saf|tef|kef|cf|jf)\b")
_FAN_NOT = re.compile(r"fan ?coil|\bfcu\b|rack|enclosure|\bddc\b|panel|tuu (dien|dieu khien)|\bmccp?\b|^\W*cp-|switch"
                      r"|cong taac|dong co quat|bien tan|\bvfd\b|cap (nguon|dien)|^cable|module|giam sat|dieu khien quat"
                      r"|dimmer|chiet ap|^\W*(noi mem|khop noi|flexible)")
_FANEI = re.compile(r"hut khoi|tang ap|su co|smoke|pressuri[sz]|fire[ -]?rated|\d{3} ?(°|do ?)c\b"
                    r"|^\W*(seaf|sef|paf|spf|ppf)\b|\b(seaf|sef|paf|spf|ppf)-")
_PUMP = re.compile(r"\bbom\b|\bpumps?\b")
_PUMP_NOT = re.compile(r"phong bom|traam bom|tram bom|pump (station|room)|den bao|indicator|plinth|\bbe (do|may|bom)"
                       r"|^\W*(cuon voi|hose reel)|bom (daau|nhien lieu)|oil pump|fuel|cach nhiet|insulat|module|giam sat"
                       r"|xu ly nuoc thai|wastewater treatment|^\W*chi phi")
_PUMP_NOFIRE = re.compile(r"nuoc thai|thoat nuoc|sewage|waste|drain|submersible|\bchim\b|sinh hoat|domestic|ngung")
_PUMP_FIRE = re.compile(r"chua chay|pccc|\bfire\b|sprinkler|jockey|\bbu ap\b|\befp\b|hose reel")
_SW_NOT = re.compile(r"ap (suat|luc)|dong chay|muc nuoc|\bphao\b|cach ly|pressure|flow|level|float|isolat|door|hanh trinh"
                     r"|giam ap|chenh ap|differential|hop chua|switch box")
# cáp ELV: dòng BẮT ĐẦU bằng cáp/dây hoặc quy cách cáp (không bắt "đầu ghi … cáp mạng")
_ELV_CAB = re.compile(r"^\W*((cung caap|lap dat|bo|cuon) )?(cap|cables?|day (tin hieu|loa|dien|cap))\b"
                      r"|^\W*(cu/|cat ?\d|u/?utp|f/?utp|s/?ftp|rg ?\d|\d+ ?c ?(x|-)|\d+ ?x ?\d+(\.\d+)? ?mm)|\bcable\W*$")
_ELV_CAB_NOT = re.compile(r"\b(thang|mang|khay|ong|hop|tuu|kep|dau|giac|nep)\b cap|tray|ladder|trunking|conduit|connector"
                          r"|termination|patch|\bodf\b|\bcable (tie|gland|mana)|quan ly cap|^(ong|thang|mang|khay)\b|cap quang tuu"
                          r"|hop noi|domino|junction|^\W*(switch|bo chuyen mach|tuu rack|rack)\b")
_VALVE = re.compile(r"\bvan\b|\bvalves?\b|y loc|ro loc|strainer|khop noi mem|flexible joint")
_VALVE_NOT = re.compile(r"van gio|damper|\bho van\b|valve (chamber|pit)|^\W*(bom|pump)|\bq ?=")
_FIRE_CTX = re.compile(r"chua chay|pccc|\bfire\b|sprinkler|hydrant|\bfh\b")
_GAS_CTX = re.compile(r"aerosol|fm ?200|novec|\bco2\b|inergen|chua chay (bang )?khi|khi sach|clean agent")


def _user_rules(system, desc, t, code, contexts, section):
    """Chốt 15.12.2026 (người dùng): công tắc = SSSO; cáp hệ ELV = CABE; bơm CTN = PPUMP; bơm PCCC = FPUMP;
    quạt thông gió = FAN; quạt tạo áp / hút khói = FANEI; van cấp nước PCCC = FVAL; van PICV = PICVVAL."""
    raw = unicodedata.normalize("NFC", str(desc or "")).lower()
    ctx = " | ".join(norm(c) for c in (list(contexts or [])[:2] + [section or ""]))
    if re.search(r"\bpicv\b|pressure independent", t):
        return "PICVVAL"
    # Công tắc: chỉ khi dòng BẮT ĐẦU bằng công tắc / dimmer (sửa 15.12.2026 theo khung nộp EHL: "Van cổng kèm công tắc
    # giám sát" là VAN, "Vật tư phụ lắp đặt công tắc, ổ cắm" là VẬT TƯ PHỤ, đầu ghi/tủ rack không phải công tắc)
    if (re.search(r"^\W*(bộ |cung cấp (và lắp đặt )?)?(công\s*tắc|dimmer|chiết áp)", raw)
            or re.search(r"^\W*(\d ?gang\b|light(ing)? switch|wall switch|\d ?way\b|dimmer)|^\W*switch\b.*\b(\d ?way|gang)\b", t)) \
            and not _SW_NOT.search(t) and code != "BURGLAR":   # "Công tắc cửa" hệ báo trộm = cảm biến cửa (BURGLAR)
        return "SSSO"
    if _FAN.search(t) and not _FAN_NOT.search(t) and not (system == "E" and code == "DB"):   # tủ điện tên quạt "SEAF.B.2"
        return "FANEI" if _FANEI.search(t) else "FAN"        # quạt EAF phòng bơm ở sheet PCCC vẫn là FAN
    if _PUMP.search(t) and not _PUMP_NOT.search(t) and system != "E" and code not in ("SWIMMING", "GEN", "WTS"):
        if system == "F" or _PUMP_FIRE.search(t) or (_PUMP_FIRE.search(ctx) and not _PUMP_NOFIRE.search(t)):
            return "FPUMP"
        if system == "MVAC":
            return "CHPUMP"                                  # bơm nước lạnh/giải nhiệt/bù nước Chiller
        return "PPUMP"
    if system == "ELV" and _ELV_CAB.search(t) and not _ELV_CAB_NOT.search(t):
        return "CABE"
    if _VALVE.search(t) and not _VALVE_NOT.search(t) and system not in ("MVAC", "E", "ELV") \
            and (code in (None, "PVAL", "AEROSOL", "FVAL")              # chỉ dòng VAN (không đổi cuộn vòi, chi phí…)
                 or (code == "SPK" and re.search(r"\bvan\b|\bvalves?\b", t[:30]))):   # "Drain valve set … sprinkler"
        if (system == "F" or _FIRE_CTX.search(t) or _FIRE_CTX.search(ctx)) and not (_GAS_CTX.search(t) or _GAS_CTX.search(ctx)):
            return "FVAL"
    return code


_EARTH_DD = re.compile(r"dao lap|dao dat|dao va dap|dao.*dap dat|dao va (tai )?lap|dao.*tai lap|excavat")
_EARTH_SAND = re.compile(r"^\W*((cong tac|thi cong|cung caap|vat lieu) )?caat (lap|dem|den|san|vang|hat|lot|dap)\b(?! .*(hoan tra|mat duong|via he))|^\W*((cong tac|thi cong) )?(lap|dap|rai|do|lot) caat\b(?!.*(hoan tra|mat duong|via he))"
                         r"|^\W*(sand (bedding|backfill)|backfill(ing)? (with )?sand)")
_SYS_TXT = [   # hệ nói RÕ trong mô tả dòng (thứ tự: cụ thể trước)
    (r"dien nhe|\bttll\b|thong tin lien lac|\belv\b|vien thong|camera|\bdata\b", "ELV"),
    (r"pccc|chua chay|cuu hoa|\bfire\b|sprinkler", "F"),
    (r"caap thoat nuoc|caap nuoc|thoat nuoc|\bctn\b|nuoc thai|nuoc mua|plumbing|drainage|water", "P"),
    (r"dieu hoa|thong gio|\bhvac\b|\bacmv\b", "MVAC"),
    (r"\bdien\b|\bcap (dien|ngam|trung the|ha the)|\bmuong cap|electrical|cable", "E"),
]


def _earth_by_text(t, code):
    """Đào lấp / cát lấp của HỆ NÀO thì mang mã hệ đó (người dùng chốt 15.12.2026): "Cát lấp hệ thống điện chờ" = SUBE,
    "Đào lấp ống cấp nước" = DDP… Mô tả ghi chung "MEP" (không rõ hệ) -> giữ hệ của mục chứa dòng (như dòng đào lấp kề trên)."""
    # chỉ dòng mà CÔNG VIỆC CHÍNH là đào / lấp / cát (bắt đầu bằng các chữ đó) và chưa có mã khác chắc chắn –
    # "Mương cáp trung thế bao gồm (đào, lấp đất, rải cát…)" là hạng mục mương cáp trọn gói, giữ mã của nó (MVCIV)
    if not re.match(r"^\W*((cong tac|thi cong|cung caap|lap dat) )?(dao|lap|dap|rai|caat|sand|backfill|excavat)", t):
        return code
    if code is not None and not re.fullmatch(r"DD(E|P|F|MV)?|SUB(E|ELV|P|M|F)?", code):
        return code
    base = "DD" if (_EARTH_DD.search(t) or _EARTH_SAND.search(t)) else None   # cát lấp theo mã đào đất của hệ
    if not base:
        return code
    for rx, s in _SYS_TXT:
        if re.search(rx, t):
            return SUFFIX[base][s]
    return code


# Dòng QUY CÁCH CON: mô tả chỉ có kích thước / độ dày / DN / ký hiệu, không có tên vật tư
# ("600 x 600mm", "DN110", "0.58mm thickness", "EAG-300 x 300", "800 x 300 c/w IS") -> lấy mã của dòng cha ngay phía trên
# (người dùng duyệt 15.12.2026, BOQ BNM). Dòng có tên vật tư ("Temperature sensor", "Cable, conduits…") KHÔNG thuộc luật này.
_SIZE = r"(dn|d|ø|φ|phi|od|size|co|kich thuoc|kt)?\s*[=:]?\s*\d+([.,]\d+)?(\s*[x×*/]\s*\d+([.,]\d+)?)*\s*(mm2|mm|cm|m2|m|inch|\"|a|kw|kva|l/s|m3/h)?"
_SPEC_FILL = r"(day|thick(ness)?|c/w|is|i\.s|w/|loai|type|vuong|tron|dia|chieu day|day ton)"
_SPEC_ONLY = re.compile(rf"^\W*([a-z]{{1,4}}(-[a-z]{{1,4}})*\s*-\s*)?({_SIZE}|{_SPEC_FILL})(\W+({_SIZE}|{_SPEC_FILL}))*\W*$")


# hệ theo TÊN VẬT TƯ trong tiêu đề nhóm (ống gió, miệng gió… nằm trong sheet Điện/CTN vẫn là Điều hòa – BOQ BNM)
_ITEM_SYS = [
    (r"\bong gio\b|mieng gio|cua (lay |thai |)gio|van gio|\bair duct\b|\bduct(work)?\b|\bgrill(e)?\b|louver|diffuser|\bdamper\b"
     r"|insect (screen|mesh)|luoi chan con trung", "MVAC"),
]


def item_system(desc):
    t = norm(desc)
    for rx, s in _ITEM_SYS:
        if re.search(rx, t):
            return s
    return None


# ---- Tiêu đề cha ĐÁNG TIN cho dòng quy cách con (người dùng duyệt 16.12.2026 sau khi soát 6 BOQ thật) ----
# Dòng quy cách dưới các tiêu đề này lấy mã theo tiêu đề, KỂ CẢ khi đã dò ra mã khác theo ngữ cảnh xa hơn
# (VD "DN150" dưới "Gate valve" từng ra FSTK ống thép; "250x200" dưới "Fresh air louver" từng ra AIRG).
_VALVE_HEAD = re.compile(r"\b(gate|check|ball|butterfly|globe|foot|float|safety|deluge|alarm check|balancing|non.?return|"
                         r"pressure (reducing|relief|regulating)|isol\w*ting)\b.{0,15}valve|\bvalve\b|y.?strainer|automatic air vent"
                         r"|flexible connector|^\W*van\b(?! gio)|^\W*y loc|^\W*khop noi mem")
_PIPE_HEAD = re.compile(r"\bpipe|^\W*(duong )?ong\b(?! gio)")
_MATERIAL = [(r"\bhdpe\b", {"P": "HDPEP", "F": "HDPEP"}), (r"\bcpvc\b", {"P": "CPVCP"}), (r"\bppr\b", {"P": "PPRP", "MVAC": "PPRP"}),
             (r"\bupvc\b|\bpvc\b", {"P": "uPVCP"}), (r"\bgang\b|cast iron|ductile", {"P": "PGANG"}),
             (r"\binox\b|stainless", {"P": "PINOX"}),
             (r"black steel|\bthep\b|\bsteel\b|\bstk\b|\bg\.?i\b|ma kem|galvani", {"P": "PSTK", "F": "FSTK"})]
_INSUL_HEAD = re.compile(r"insulat|cach nhiet")
_TRUST_CODES = {"LOUV", "ISN", "NRD", "MFD", "DUCT", "FMNZ", "FSMJ", "FCO", "VCOWL", "WM", "OCC", "SGLS"}


def parent_rule(system, heading, contexts=()):
    """Mã dòng quy cách con theo tiêu đề cha đáng tin (None = không chắc, giữ cách cũ)."""
    t = norm(heading)
    if _INSUL_HEAD.search(t):
        if system != "MVAC":
            return None
        for c in contexts:                                # cách nhiệt cho ống nào: theo tiêu đề ống ngay phía trên
            ct = norm(c)
            if re.search(r"ngung|condensate|\bdrain", ct):
                return "CONINSU"
            if re.search(r"\bong dong\b|copper|refrigerant|\bgas\b", ct):
                return "COPINSU"
            if re.search(r"chilled|nuoc lanh|chiller", ct):
                return "CHINSU"
            if re.search(r"\bduct|ong gio", ct):
                return "DUCTINSU"
        return None
    if _VALVE_HEAD.search(t):
        if re.search(r"\btap\b|faucet|voi (nuoc|rua|sen)", t):
            return None                                   # "Vòi nước + van khóa" (thiết bị vệ sinh) – không theo luật van
        if system == "MVAC":
            # van GIÓ / van đặc chủng theo chính tiêu đề ("Van chặn lửa (MFD)", "Van xả áp (PRD)", "Van điều chỉnh lưu lượng
            # (VCD)", "Pressure independent control valve" = PICV); chỉ van NƯỚC chiller mới là CHVAL
            c = suggest(system, heading, [])
            if c in ("MFD", "NRD", "VCD", "PICVVAL", "CHVAL"):
                return c
            return "CHVAL" if re.search(r"\bvalve\b|y.?strainer|automatic air vent|flexible connector", t) else None
        return {"F": "FVAL", "P": "PVAL"}.get(system)
    if _PIPE_HEAD.search(t):
        for rx, m in _MATERIAL:
            if re.search(rx, t):
                return m.get(system)
        return None
    c = suggest(system, heading, [])
    return c if c in _TRUST_CODES else None


# dòng CHƯA có mã: mã gợi ý người dùng duyệt 16.12.2026 (BOQ BNM)
_FALLBACK = [(r"^\W*(temperature|humidity) sensor|^\W*cam bien nhiet", "MSENSOR"),
             (r"^\W*cables?,? conduits?,? (and )?junction box", "SUBM")]


def fallback_code(desc):
    t = norm(desc)
    for rx, c in _FALLBACK:
        if re.search(rx, t):
            return c
    return None


def is_spec_only(desc):
    """True khi mô tả chỉ là quy cách (kích thước…) của dòng cha – xem _SPEC_ONLY."""
    t = norm(desc)
    if not t or not re.search(r"\d", t) or re.fullmatch(r"\W*\d+([.,]\d+)?\W*", t):   # số trơn ("1") không phải quy cách
        return False
    return bool(_SPEC_ONLY.match(t))


def suggest(system, desc, contexts=(), section=None):
    """Gán mã (đã đổi sang chuẩn mới + địa phương hóa theo hệ). None = chưa gán."""
    code = _suggest_core(system, desc, contexts, section)
    return _earth_by_text(norm(desc), code)


def _suggest_core(system, desc, contexts=(), section=None):
    t = norm(desc)
    for rx, code in _G:
        if rx.search(t):
            return code
    code = None
    for rx, c in _O.get(system, []):
        if rx.search(t):
            code = c
            break
    if code is None:
        code = _final(system, _suggest(system, desc, contexts))
    code = _ctx_adjust(system, t, code, contexts, section)
    return _user_rules(system, desc, t, code, contexts, section)
