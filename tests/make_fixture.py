# -*- coding: utf-8 -*-
"""Tạo BOQ GIẢ LẬP form Chủ đầu tư để kiểm thử (KHÔNG dùng file dự án thật – repo có thể công khai).
Bao gồm các bẫy đã gặp: ô "…" ở hàng số cột, ghi chú CĐT ngoài form, mô tả > 255 ký tự có * ? ~, mô tả xuống dòng,
cáp "Cu/XLPE/PVC/FR 3C-25mm2" (không có chữ cáp), hố ga, vật tư phụ, tổng phụ SUBTOTAL, sheet tổng hợp trỏ lệch cột,
sheet không MEP, sheet bố cục khác (chỉ Đơn giá/Thành tiền), defined name hỏng."""
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName

T = Side(style="thin")
BOX = Border(left=T, right=T, top=T, bottom=T)
HFILL = PatternFill("solid", fgColor="FFFFFF99")


def form(ws, title, rows, stray=True):
    ws["B5"] = title
    ws["B5"].font = Font(bold=True, size=12)
    heads = {"B": "STT", "C": "NỘI DUNG CÔNG VIỆC", "D": "ĐVT", "E": "KHỐI LƯỢNG", "F": "ĐƠN GIÁ", "I": "THÀNH TIỀN", "J": "GHI CHÚ"}
    for c, v in heads.items():
        ws[f"{c}7"] = v
    ws.merge_cells("F7:H7")
    for c in "BCDEIJ":
        ws.merge_cells(f"{c}7:{c}8")
    for c, v in zip("FGH", ["Vật tư", "Nhân công", "Tổng"]):
        ws[f"{c}8"] = v
    for i, c in enumerate("BCDEFGHIJ"):
        ws[f"{c}9"] = f"[{i + 1}]"
    ws["K9"] = "…"                                   # bẫy: dấu … ở hàng số cột
    for r in (7, 8, 9):
        for c in "BCDEFGHIJ":
            ws[f"{c}{r}"].border, ws[f"{c}{r}"].fill = BOX, HFILL
            ws[f"{c}{r}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    r = 10
    grp_start = {}
    for item in rows:
        kind = item[0]
        if kind == "H":                              # tiêu đề nhóm
            ws[f"B{r}"], ws[f"C{r}"] = item[1], item[2]
            ws[f"C{r}"].font = Font(bold=True)
        elif kind == "I":                            # hạng mục
            _, stt, desc, unit, qty = item[:5]
            ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"], ws[f"E{r}"] = stt, desc, unit, qty
            ws[f"H{r}"] = f"=ROUND(F{r}+G{r},0)"
            ws[f"I{r}"] = f"=IF(E{r}=\"\",0,ROUND(E{r}*H{r},0))"
            if len(item) > 5:
                ws[f"F{r}"] = item[5]                # đơn giá cũ có sẵn trong form
        elif kind == "S":                            # tổng phụ
            ws[f"C{r}"] = item[1]
            ws[f"I{r}"] = f"=SUBTOTAL(9,I{item[2]}:I{r - 1})"
            ws[f"C{r}"].font = Font(bold=True)
        elif kind == "T":                            # TỔNG CỘNG
            ws[f"C{r}"] = "TỔNG CỘNG"
            ws[f"I{r}"] = f"=SUBTOTAL(9,I10:I{r - 1})"
            ws[f"C{r}"].font = Font(bold=True)
            grp_start["total"] = r
        for c in "BCDEFGHIJ":
            ws[f"{c}{r}"].border = BOX
        r += 1
    if stray:
        ws["L12"] = "Bổ sung"                        # bẫy: ghi chú CĐT nằm ngoài form, trùng vùng làm việc -> dời ra sau
        ws["X15"] = "TCQ-04"
        ws["L4"] = "Nhà thầu xin vui lòng lưu ý:"    # bẫy: ghi chú phía trên tiêu đề, không đụng vùng làm việc -> GIỮ tại chỗ
        ws["L4"].font = Font(color="FF0000FF", underline="single")
        try:                                         # bẫy: logo CĐT/QS (hình ảnh) phải được giữ và dời theo cột chèn
            import io
            from PIL import Image as PImage
            from openpyxl.drawing.image import Image as XImage
            buf = io.BytesIO()
            PImage.new("RGB", (120, 40), (200, 30, 30)).save(buf, format="PNG")
            buf.seek(0)
            img = XImage(buf)
            ws.add_image(img, "H1")
        except ImportError:
            pass
    ws.print_area = f"A1:J{r - 1}"
    ws.page_setup.scale = 99
    ws.freeze_panes = "K10"                          # freeze lệch của form CĐT
    return grp_start["total"]


LONG = ("Chi phí hoàn thiện toàn bộ hệ thống XLNT bao gồm bể điều hòa, bể thiếu khí, bể hiếu khí, bể lắng, "
        "bể khử trùng, tủ điện điều khiển, bơm chìm, máy thổi khí* và các phụ kiện? đi kèm theo đúng chỉ dẫn kỹ thuật "
        "~ hồ sơ thiết kế được duyệt, bao gồm vận chuyển, lắp đặt, chạy thử, hướng dẫn vận hành và bảo hành theo quy định")


def main(out):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    th = wb.create_sheet("BANG TONG HOP")
    e = wb.create_sheet("BILL 4.3")
    p = wb.create_sheet("BILL 4.5")
    k = wb.create_sheet("BILL 4.2")
    cb = wb.create_sheet("BILL 1")

    te = form(e, "BILL 4.3 - HỆ THỐNG ĐIỆN", [
        ("H", "A", "TỦ ĐIỆN VÀ CÁP"),
        ("H", "A.1", "Tủ điện"),
        ("I", 1, "Tủ điện tổng MSB 2500A", "tủ", 1, 150000000),
        ("I", 2, "Tủ điện tầng DB-01", "tủ", 12),
        ("H", "A.2", "Cáp điện"),
        ("I", 1, "Cu/XLPE/PVC/FR 3C-25mm2", "m", 350),
        ("I", 2, "Cáp CXV 2x2.5mm2", "m", 1200),
        ("I", 3, "Ống luồn dây điện PVC D20", "m", 800),
        ("I", 4, "Vật tư phụ kiện (ty treo, giá đỡ,...)", "lô", 1),
        ("S", "Cộng A", 10),
        ("H", "B", "CHIẾU SÁNG"),
        ("I", 1, "Đèn LED downlight 12W", "bộ", 240),
        ("I", 2, "Bệ máy phát điện", "cái", 1),
        ("I", 3, "Vật tư phụ", "lô", 1),
        ("T",),
    ])
    tp = form(p, "BILL 4.5 - HỆ THỐNG CẤP THOÁT NƯỚC", [
        ("H", "A", "CẤP NƯỚC"),
        ("I", 1, "Ống PPR PN10 DN25", "m", 500),
        ("I", 2, "Ống PPR PN10 DN25", "m", 120),        # mô tả trùng -> cùng 1 dòng RATE
        ("I", 3, "Van cổng DN100", "cái", 6),
        ("I", 4, "Hố ga thu nước 600x600", "cái", 4),
        ("I", 5, LONG, "hệ thống", 1),
        ("I", 6, "Ống thoát nước uPVC\nD110 (xuống dòng)", "m", 300),
        ("I", 7, "Bơm cấp nước sinh hoạt Q=10m3/h", "bộ", 2),
        ("I", 8, "Vật tư phụ", "lô", 1),
        ("T",),
    ])
    form(k, "BILL 4.2 - KIẾN TRÚC VÀ HOÀN THIỆN", [
        ("H", "A", "TRẦN THẠCH CAO"),
        ("I", 1, "Trần thạch cao khung chìm", "m2", 800),
        ("H", "B", "CHIẾU SÁNG CẢNH QUAN"),
        ("I", 1, "Đèn chiếu sáng sân vườn", "bộ", 20),
        ("T",),
    ], stray=False)
    cb["B5"] = "BILL 1 - CÔNG TÁC CHUẨN BỊ"
    for c, v in zip("BCDEFG", ["STT", "NỘI DUNG CÔNG VIỆC", "ĐVT", "KHỐI LƯỢNG", "ĐƠN GIÁ", "THÀNH TIỀN"]):
        cb[f"{c}7"] = v
    cb["B9"], cb["C9"], cb["D9"], cb["E9"], cb["G9"] = 1, "Lán trại tạm", "lô", 1, "=E9*F9"

    th["B3"] = "BẢNG TỔNG HỢP KINH PHÍ"
    for c, v in zip("BCDE", ["STT", "HẠNG MỤC", "THÀNH TIỀN", "GHI CHÚ"]):
        th[f"{c}6"] = v
    th["B7"], th["C7"], th["D7"] = 1, "Hệ thống điện", f"='BILL 4.3'!I{te}"
    th["B8"], th["C8"], th["D8"] = 2, "Hệ thống cấp thoát nước", f"='BILL 4.5'!H{tp}"   # bẫy: CĐT trỏ lệch cột (H thay vì I)
    th["B9"], th["C9"], th["D9"] = 3, "Kiến trúc", "='BILL 4.2'!I14"
    th["C10"], th["D10"] = "TỔNG CỘNG", "=SUM(D7:D9)"
    wb.defined_names["RAC_HONG"] = DefinedName("RAC_HONG", attr_text="#REF!$A$1")
    wb.defined_names["LINK_NGOAI"] = DefinedName("LINK_NGOAI", attr_text="'[1]Sheet1'!$A$1")
    wb.save(out)
    return out


def form_en(ws, title_en, title_vi, items, total_label, sub_from):
    """Form CĐT tiếng Anh (gặp ở BOQ thật 14.12.2026): tiêu đề hệ in ở A7/A8 (tên sheet không nói hệ), tiêu đề 2 hàng 10–11,
    KL chia theo khu D:H (BOH/ML/SPA/HSK/INF) + I = tổng, RATE J:L (MATERIAL/LABOUR/TOTAL), AMOUNT M, BRANDNAME N, ORIGIN O,
    GHI CHÚ P, ghi chú nhà thầu ở cột R, hàng 1–5 là công thức chép tiêu đề =Summary!$A$1, dòng tổng "TOTAL OF … (EXCL. VAT)"."""
    for a in ("A1", "A2", "A4", "A5"):
        ws[a] = f"=Summary!${a[0]}${a[1:]}"
    ws["R4"], ws["R5"] = "Nhà thầu xin vui lòng lưu ý:", "1. Phải tách riêng khối lượng từng khu"
    ws["A7"], ws["A8"] = title_en, title_vi
    for c, v in zip("ABCDIJMNOP", ["ITEM", "DESCRIPTION", "UNIT", "QUANTITY", "QUANTITY", "RATE (VND)", "AMOUNT\n(VND)", "BRANDNAME", "ORIGIN", "GHI CHÚ"]):
        ws[f"{c}10"] = v
    ws.merge_cells("D10:H10")
    ws.merge_cells("J10:L10")
    for c, v in zip("DEFGHJKL", ["BOH", "ML", "SPA", "HSK", "INF", "MATERIAL", "LABOUR", "TOTAL"]):
        ws[f"{c}11"] = v
    r = 13
    for it in items:
        if it[0] == "H":
            ws[f"A{r}"], ws[f"B{r}"] = it[1], it[2]
        else:
            _, desc, unit, zones = it
            ws[f"A{r}"] = f'=IF(C{r}<>0,COUNTA(C$13:C{r}),"")'
            ws[f"B{r}"], ws[f"C{r}"] = desc, unit
            for c, q in zip("DEFGH", zones):
                if q:
                    ws[f"{c}{r}"] = q
            ws[f"I{r}"] = f"=sum(D{r}:H{r})"
            ws[f"L{r}"] = f"=J{r}+K{r}"
            ws[f"M{r}"] = f"=I{r}*L{r}"
        r += 2
    ws[f"B{r}"] = total_label
    ws[f"M{r}"] = f"=SUBTOTAL(9,M{sub_from}:M{r - 1})"     # bẫy: CĐT có thể bắt đầu vùng cộng sau dòng hạng mục đầu
    ws.freeze_panes = "C12"
    return r


def main_en(out):
    """BOQ giả lập form tiếng Anh – các bẫy gặp ở BOQ thật ngày 14.12.2026 (KHÔNG chứa dữ liệu dự án thật)."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sm = wb.create_sheet("Summary")
    pr = wb.create_sheet("Preamble")
    tl = wb.create_sheet("03. Telecom")
    pd = wb.create_sheet("04. P&D")
    sm["A1"], sm["A2"], sm["A4"], sm["A5"] = "DU AN GIA LAP", "DỰ ÁN GIẢ LẬP", "MEP WORKS", "CÔNG TÁC CƠ ĐIỆN"
    sm["A7"] = "FINAL SUMMARY / TỔNG HỢP"
    for c, v in zip("ABCD", ["ITEM", "DESCRIPTION", "AMOUNT (VND)", "REMARKS"]):
        sm[f"{c}9"] = v
    sm["A11"], sm["B11"] = "1", "EXTRA LOW VOLTAGE SYSTEM"      # CĐT để trống số tiền (không có công thức)
    sm["A13"], sm["B13"] = "2", "PLUMBING AND DRAINAGE SYSTEM"
    for a in ("A1", "A2", "A4", "A5"):
        pr[a] = f"=Summary!${a[0]}${a[1:]}"                     # bẫy: chỉ chép tiêu đề – KHÔNG phải sheet tổng hợp
    pr["A7"], pr["A10"], pr["B10"] = "PRICING PREAMBLE", "Item", "Description"
    pr["A19"], pr["B19"] = "1.0", "The following preambles shall apply to the whole of the works."
    form_en(tl, "EXTRA LOW VOLTAGE SYSTEM", "HỆ THỐNG ĐIỆN NHẸ", [
        ("H", "A", "Telecom system"),
        ("I", "HDPE conduit D130/100", "m", [None, None, None, None, 1000]),
        ("I", "HDPE conduit D65/50", "m", [None, None, None, None, 200]),
        ("I", "Excavation and backfill", "m3", [None, None, None, None, 1200]),
    ], "TOTAL OF EXTRA LOW VOLTAGE SYSTEM (EXCL. VAT)", sub_from=16)   # bỏ sót dòng 15 (hạng mục đầu)
    form_en(pd, "PLUMBING AND DRAINAGE SYSTEM", "HỆ THỐNG CẤP THOÁT NƯỚC", [
        ("H", "A", "COLD WATER SUPPLY"),
        ("I", "Water treatment pump Q=21 m3/h", "set", [2, None, None, None, None]),
        ("I", "Gate valve DN100", "No", [2, 1, 1, None, 2]),
        ("I", "HDPE pipe PN10 DN110", "m", [120, 80, 40, 30, 15]),
    ], "TOTAL OF PLUMBING & DRAINAGE SYSTEM (EXCL. VAT)", sub_from=13)
    wb.save(out)
    return out


def main_multi(out):
    """Form GỘP NHIỀU HỆ trong 1 sheet (giả lập kiểu "BILL NO.5 MEP WORKS"; số liệu bịa): tiêu đề 2 hàng song ngữ (hàng 9 EN,
    hàng 10 VN), mô tả 2 cột (C EN, D VN), CÓ SẴN cột KL nhà thầu (G "Contractor's Quantity") và cột Vận chuyển (J),
    STT là công thức, tiêu đề mục con có STT công thức (không được đổi hệ), dòng tổng bill KHÔNG có chữ TOTAL,
    sheet Summary cột "Amount" trỏ dạng =+'B5 MEP'!L.. – chốt 15.12.2026."""
    wb = openpyxl.Workbook()
    sm = wb.active
    sm.title = "Summary"
    sm["B6"] = "SUMMARY OF TENDER/ BẢNG TỔNG HỢP"
    sm["B8"], sm["C8"], sm["D8"], sm["E8"], sm["F8"] = "Bill No.", "Description", "Diễn giải", "Amount \nTổng cộng (VND)", "Remarks\nGhi chú"
    st = wb.create_sheet("B2 Structure")
    st["B7"] = "BILL NO. 2- STRUCTURAL WORKS"
    for c, v in zip("BCDEFGHIJKLM", ("No", "Description", "Diễn giải", "Unit", "Quantity", "Contractor's Quantity", "Unit Rate", None, None, None, "Amount", "Remark")):
        if v: st[f"{c}9"] = v
    st["E11"], st["C11"], st["F11"] = "m3", "Concrete C30", 10
    ws = wb.create_sheet("B5 MEP")
    ws["B7"], ws["D7"] = "BILL NO. 5- MEP WORKS", "BẢNG SỐ 5 - CÔNG TÁC CƠ ĐIỆN"
    h1 = {"B": "No", "C": "Description", "D": "Diễn giải", "E": "Unit", "F": "Quantity", "G": "Contractor's Quantity",
          "H": "Unit Rate/ Đơn giá (VND)", "L": "Amount", "M": "Remark "}
    h2 = {"B": "Stt", "E": "Đơn vị", "F": "Khối lượng", "G": "Khối lượng \nNhà thầu", "H": "Material\nVật tư", "I": "Labor\nNhân công",
          "J": "Transportation\nVận chuyển", "K": "Total\nTổng cộng", "L": "Thành tiền (VND)", "M": "Ghi chú"}
    for c, v in h1.items():
        ws[f"{c}9"] = v
        ws[f"{c}9"].fill = HFILL
    for c, v in h2.items():
        ws[f"{c}10"] = v
    ws.merge_cells("H9:K9")
    ws.freeze_panes = "A11"
    rows = [  # (stt, EN, VN, unit, qty) – stt None = công thức đánh số; "SUB" = tiêu đề mục con (STT công thức)
        ("B.1", "ELECTRICAL SYSTEM", "HỆ THỐNG ĐIỆN", None, None),
        ("I", "LV DISTRIBUTION", "PHÂN PHỐI HẠ THẾ", None, None),
        ("SUB", "Cable for ACMV system", "Cáp cho hệ thống ACMV", None, None),   # bẫy: KHÔNG được đổi sang hệ MVAC
        (None, "Cu/XLPE/PVC 4C-16mm2", "Cáp điện Cu/XLPE/PVC 4C-16mm2", "m", 120),
        (None, "Main distribution board MSB", "Tủ điện tổng MSB", "set", 1),
        (None, "Note: see drawings", "Ghi chú: xem bản vẽ", "Note", None),       # bẫy: ĐVT "Note" không phải hạng mục
        ("B.2", "AIR CONDITIONING AND MECHANICAL VENTILATION SYSTEM", "HỆ THỐNG ĐIỀU HÒA KHÔNG KHÍ VÀ THÔNG GIÓ", None, None),
        (None, "Fan coil unit FCU-01", "Dàn lạnh FCU-01", "set", 8),
        (None, "Volume control damper 300x300", "Van gió VCD 300x300", "pcs", 12),
        ("B.3", "PLUMBING & DRAINAGE SYSTEM", "HỆ THỐNG CẤP THOÁT NƯỚC", None, None),
        (None, "PPR pipe PN10 DN25", "Ống PPR PN10 DN25", "m", 60),
        ("SUB", "uPVC pipe", "Ống uPVC", None, None),
        (None, "DN100", "DN100", "m", 40),                                      # bẫy: mô tả chỉ có cỡ
        ("SUB", "Gate valve", "Van cổng", None, None),
        (None, "DN100", "DN100", "pcs", 4),                                     # cùng "DN100" nhưng là VAN -> dòng RATE riêng
        # bẫy (15.12.2026): nhóm "Bọc cách nhiệt" -> ống bên dưới là PINSU tới dòng vật tư phụ; nhóm ống sau đó lại là PPRP
        ("SUB", "Heat insulation", "Bọc cách nhiệt", None, None),
        (None, "PPR - PN20 - DN25 - 13mm", "PPR - PN20 - DN25 - dày 13mm", "m", 30),
        (None, "Accessories and all necessary fittings", "Vật tư phụ và tất cả các phụ kiện cần thiết", "lot", 1),
        ("SUB", "Hot water pipes", "Ống nước nóng", None, None),
        (None, "PPR - PN20 - DN32", "PPR - PN20 - DN32", "m", 12),
        ("B.4", "FIRE PROTECTION SYSTEM", "HỆ THỐNG PHÒNG CHÁY CHỮA CHÁY", None, None),
        (None, "Portable fire extinguisher 4kg", "Bình chữa cháy xách tay 4kg", "pcs", 20),
        (None, "Concrete plinth for pumps", "Bệ bê tông cho bơm", "lot", 1),   # bẫy: Thành tiền "Excluded" -> không dựng khung
        (None, "ATS module (future)", "Tủ ATS (tương lai)", "set", 1),          # bẫy: "Rate only" -> dựng đơn giá, không cộng tổng
        # bẫy (15.12.2026): tiêu đề hệ có STT CÔNG THỨC nhưng bắt đầu "HỆ THỐNG…" -> đổi hệ (ĐHKK), dòng sau là MVAC
        ("SUB", "HỆ THỐNG ĐIỀU HÒA THÔNG GIÓ / AIR CONDITIONING AND VENTILATION SYSTEM", "", None, None),
        (None, "Wall mounted fan EAF-02", "Quạt gắn tường EAF-02", "pcs", 2),
        # bẫy (15.12.2026): ĐVT "lưu ý" = ghi chú của CĐT, không phải hạng mục
        (None, "The Contractor shall not amend the descriptions", "Nhà thầu không được chỉnh sửa mô tả", "lưu ý", None),
    ]
    r, heads = 11, []
    for stt, en, vi, unit, qty in rows:
        if stt == "SUB" or stt is None:
            ws[f"B{r}"] = f'=IF(OR(TRIM($E{r})="",ISNUMBER(SEARCH("note",$E{r}))),"",MAX($B$11:B{r - 1})+1)'
        else:
            ws[f"B{r}"] = stt
        ws[f"C{r}"], ws[f"D{r}"] = en, vi
        if unit:
            ws[f"E{r}"] = unit
        if qty is not None:
            ws[f"F{r}"] = qty
            ws[f"G{r}"] = f'=IF(F{r}="","",F{r})'
            ws[f"K{r}"] = f"=SUM(H{r}:J{r})"
            ws[f"L{r}"] = f"=IF(ISNUMBER(G{r}),K{r}*G{r},0)"
        elif stt and stt != "SUB":
            heads.append(r)
        if en.startswith("Concrete plinth"):
            ws[f"L{r}"], ws[f"M{r}"] = "Excluded", "by Civil"
        if en.startswith("ATS module"):
            ws[f"L{r}"] = "Rate only, no total amount"
        r += 1
    tot = r + 1
    ws[f"C{tot}"], ws[f"D{tot}"] = "BILL NO. 5- MEP WORKS", "BẢNG SỐ 5 - CÔNG TÁC CƠ ĐIỆN"
    ws[f"L{tot}"] = f"=SUBTOTAL(9,L11:L{tot - 1})"
    sm["B20"], sm["C20"], sm["D20"], sm["E20"] = "V", "BILL NO.5 - MEPF WORKS", "BẢNG SỐ 5", f"=+'B5 MEP'!L{tot}"
    # bẫy: sheet HẠ TẦNG (không phải MEP) có 1 MỤC MEP bên trong -> chỉ dựng khung mục đó (PART)
    ex = wb.create_sheet("B6 Land&Ext")
    ex["B7"] = "BILL NO. 6- INFRASTRUCTURE & EXTERNAL WORKS"
    for c, v in h1.items():
        ex[f"{c}9"] = v
    for c, v in h2.items():
        ex[f"{c}10"] = v
    rows6 = [("A", "ROAD WORKS", "CÔNG TÁC ĐƯỜNG", None, None), (None, "Asphalt paving 50mm", "Thảm nhựa 50mm", "m2", 300),
             ("B", "STORM DRAINAGE SYSTEM", "HỆ THỐNG THOÁT NƯỚC MƯA", None, None), (None, "uPVC D160", "uPVC D160", "m", 20),
             (None, "Manhole 1000x1000", "Hố ga 1000x1000", "nos", 2),
             ("C", "LANDSCAPE", "CẢNH QUAN", None, None), (None, "Grass planting", "Trồng cỏ", "m2", 150),
             # bẫy: mục THIẾT BỊ VỆ SINH trong sheet không MEP -> mọi dòng SANT (tay vịn inox KHÔNG thành ống inox), phễu thu FDRD
             ("D", "SANITARY WARE & ACCESSORIES", "THIẾT BỊ VỆ SINH & PHỤ KIỆN", None, None),
             (None, "Water Closet (WC-01)", "Bàn cầu", "set", 4), (None, "Stainless steel safety rail", "Tay vịn inox", "set", 2),
             (None, "Vanity counter 1200x600", "Bàn đá lavabo", "set", 1), (None, "Floor drain (FD-02)", "Phễu thu sàn", "set", 3),
             # bẫy (15.12.2026): mục phân cấp E -> E.1/E.2 -> a/b. Hàng rào "sát Trạm XLNT" là XÂY DỰNG (không dựng khung);
             # Trạm XLNT: mục con công tác cọc = xây dựng, mục con công tác điện hạ thế = MEP (hệ E); mục F sau đó không MEP
             ("E", "ANCILLARY WORKS", "HẠNG MỤC PHỤ TRỢ", None, None),
             ("E.1", "FENCE", "HÀNG RÀO", None, None),
             ("a", "Fence segment adjacent to the Waste Water Treatment Plant", "Đoạn hàng rào sát Trạm Xử Lý Nước Thải", None, None),
             (None, "Excavation for fence footing", "Đào đất móng hàng rào", "m3", 12),
             ("E.2", "WASTE WATER TREATMENT PLANT", "TRẠM XỬ LÝ NƯỚC THẢI", None, None),
             ("a", "Piling works", "Công tác cọc", None, None),
             (None, "Precast pile D300", "Cọc bê tông D300", "m", 60),
             ("b", "Low voltage electrical works", "Công tác điện hạ thế", None, None),
             (None, "Cu/PVC 1Cx2.5mm2 wiring", "Dây điện Cu/PVC 1Cx2.5mm2", "m", 200),
             # bẫy (15.12.2026): mục "Phần thiết bị" trơn (thiết bị sân chơi) KHÔNG dựng khung; mục cấp thoát nước cảnh quan:
             # "Lỗ thoát nước hông" = FDRD, "Hệ thống tưới" = IRRIGATION (trước đây để trống mã -> #N/A)
             ("E.3", "EQUIPMENT", "Phần thiết bị", None, None),
             (None, "Spring rider PGE-1", "Thú nhún – PGE-1", "pcs", 2),
             ("E.4", "LANDSCAPE WATER SUPPLY AND DRAINAGE", "HỆ THỐNG CẤP THOÁT NƯỚC CẢNH QUAN", None, None),
             (None, "Weep hole WH", "Lỗ thoát nước hông WH", "vị trí", 6),
             (None, "Irrigation system", "Hệ thống tưới", "lot", 1),
             ("F", "ADDITIONAL WORKS", "CÔNG TÁC BỔ SUNG", None, None),
             (None, "Site cleaning", "Vệ sinh công trường", "lot", 1)]
    r6, secs = 11, []
    for stt, en, vi, unit, qty in rows6:
        ex[f"B{r6}"] = stt if stt else f'=IF(TRIM($E{r6})="","",MAX($B$11:B{r6 - 1})+1)'
        ex[f"C{r6}"], ex[f"D{r6}"] = en, vi
        if unit:
            ex[f"E{r6}"], ex[f"F{r6}"] = unit, qty
            ex[f"G{r6}"] = f'=IF(F{r6}="","",F{r6})'
            ex[f"K{r6}"] = f"=SUM(H{r6}:J{r6})"
            ex[f"L{r6}"] = f"=IF(ISNUMBER(G{r6}),K{r6}*G{r6},0)"
        else:
            secs.append(r6)
        r6 += 1
    for i, a in enumerate(secs):
        b = (secs[i + 1] - 1) if i + 1 < len(secs) else r6 - 1
        if b > a:                                    # tiêu đề nằm ngay trên tiêu đề con: không có tổng (tránh tham chiếu vòng)
            ex[f"L{a}"] = f"=SUBTOTAL(9,L{a + 1}:L{b})"
    t6 = r6 + 1
    ex[f"C{t6}"], ex[f"L{t6}"] = "TOTAL CARRIED TO SUMMARY", f"=SUBTOTAL(9,L11:L{t6 - 1})"
    sm["B22"], sm["C22"], sm["E22"] = "VI", "BILL NO.6 - INFRASTRUCTURE", f"=+'B6 Land&Ext'!L{t6}"
    # bẫy (15.12.2026): file xuất từ Google Sheets – hàm CONCAT THIẾU tiền tố _xlfn. + định dạng có điều kiện công thức #REF!
    # -> add-in ghi vào file đang mở báo "internal error"; khung phải thêm _xlfn. và bỏ quy tắc hỏng
    from openpyxl.formatting.rule import FormulaRule
    sm["H30"] = '=CONCAT("BILL"," ",B22,"-CONCAT(x)")'
    sm["H31"] = '=_xludf.CONCAT("BILL"," ",B21,"-CONCAT(x)")'   # bẫy: Excel đã đổi thành hàm "người dùng" (#NAME?)
    sm.conditional_formatting.add("C14:C22", FormulaRule(formula=["#REF!=54"], fill=PatternFill("solid", fgColor="FFFF00")))
    sm.conditional_formatting.add("E14:E22", FormulaRule(formula=["$E14<0"], fill=PatternFill("solid", fgColor="FF0000")))
    # bẫy (15.12.2026): nhiều sheet MEP chung 1 tiêu đề "HỆ THỐNG CƠ ĐIỆN / MEP SYSTEM", hệ chỉ nằm ở TÊN SHEET
    # -> phải nhận ELV theo tên sheet, không được thành E vì chữ "điện" trong "cơ điện"
    ev = wb.create_sheet("B10.3.2-ELV")
    ev["B6"], ev["B7"] = "BILL 10.3: MEP SYSTEM", "BIỂU 10.3: HỆ THỐNG CƠ ĐIỆN"
    for c, v in h1.items():
        ev[f"{c}9"] = v
    for c, v in h2.items():
        ev[f"{c}10"] = v
    re_ = 11
    for stt, en, vi, unit, qty in [("A", "CCTV SYSTEM", "HỆ THỐNG CAMERA", None, None),
                                   (None, "IP dome camera 4MP", "Camera bán cầu IP 4MP", "set", 12),
                                   (None, "Network video recorder 32CH", "Đầu ghi hình 32 kênh", "set", 1)]:
        ev[f"B{re_}"] = stt if stt else f'=IF(TRIM($E{re_})="","",MAX($B$11:B{re_ - 1})+1)'
        ev[f"C{re_}"], ev[f"D{re_}"] = en, vi
        if unit:
            ev[f"E{re_}"], ev[f"F{re_}"] = unit, qty
            ev[f"G{re_}"] = f'=IF(F{re_}="","",F{re_})'
            ev[f"K{re_}"] = f"=SUM(H{re_}:J{re_})"
            ev[f"L{re_}"] = f"=IF(ISNUMBER(G{re_}),K{re_}*G{re_},0)"
        re_ += 1
    ev[f"C{re_ + 1}"], ev[f"L{re_ + 1}"] = "TOTAL CARRIED TO SUMMARY", f"=SUBTOTAL(9,L11:L{re_})"
    sm["B24"], sm["C24"], sm["E24"] = "VII", "BILL 10.3.2 - ELV", f"=+'B10.3.2-ELV'!L{re_ + 1}"
    # bẫy (15.12.2026): tiêu đề Amount của Summary GỘP 2 hàng (E8:E9, nền màu) -> cột WEC cũng phải gộp 2 hàng
    sm.merge_cells("E8:E9")
    sm["E8"].fill = PatternFill("solid", fgColor="FFFF0000")
    sm["C29"], sm["E29"] = "TOTAL FOR BASE TENDER", "=SUBTOTAL(9,E10:E28)"
    wb.save(out)


def main_waste(out):
    """Bẫy (15.12.2026 – dự án thứ ba, file xuất từ Google Sheets): form có Đơn giá VT|NC|HAO HỤT|TỔNG và Thành tiền
    VT|NC|HAO HỤT|TỔNG. Trước đây chữ lặp lại ghi đè nhau -> lấy cột THÀNH TIỀN làm đơn giá -> tham chiếu vòng #VALUE!.
    Kèm hàm CONCAT thiếu _xlfn. ở cột STT như file thật."""
    wb = openpyxl.Workbook()
    sm = wb.active
    sm.title = "SUM-MEP"
    sm["B5"], sm["B7"], sm["C7"], sm["D7"] = "BẢNG TỔNG HỢP CƠ ĐIỆN", "STT", "HẠNG MỤC", "THÀNH TIỀN"
    ws = wb.create_sheet("EL")
    ws["A4"] = "BIỂU HỆ THỐNG ĐIỆN"
    for c, v in {"A": "STT", "B": "DIỄN GIẢI", "C": "ĐVT", "D": "KHỐI LƯỢNG", "E": "ĐƠN GIÁ", "I": "THÀNH TIỀN (VNĐ)", "M": "GHI CHÚ"}.items():
        ws[f"{c}6"] = v
    ws.merge_cells("E6:H6"); ws.merge_cells("I6:L6")
    for c in "ABCDM":
        ws.merge_cells(f"{c}6:{c}7")
    for c, v in zip("EFGHIJKL", ["VẬT TƯ", "NHÂN CÔNG", "HAO HỤT", "TỔNG"] * 2):
        ws[f"{c}7"] = v
    for i, c in enumerate("ABCDEFGHIJKLM"):
        ws[f"{c}8"] = f"[{i + 1}]"
    rows = [("A", "HỆ THỐNG TRUNG THẾ", None, None), (None, "Cáp 3C-70mm2 Cu/XLPE/PVC/DSTA/PVC-24KV", "m", 230),
            (None, "Đầu cáp ngầm trung thế Tplug 3Cx70mm2 - 24kV", "bộ", 8), (None, "Vật tư phụ", "lô", 1),
            ("B", "HỆ THỐNG CHIẾU SÁNG", None, None), (None, "Đèn LED âm trần 12W", "bộ", 40)]
    r = 9
    for stt, desc, unit, qty in rows:
        ws[f"A{r}"] = stt if stt else f'=CONCAT("1",".",COUNTA($C$9:C{r}))'
        ws[f"B{r}"] = desc
        if unit:
            ws[f"C{r}"], ws[f"D{r}"] = unit, qty
            ws[f"H{r}"] = f"=SUM(E{r}:G{r})"
            for a, b in zip("IJKL", "EFGH"):
                ws[f"{a}{r}"] = f"=+$D{r}*{b}{r}"
        r += 1
    ws[f"B{r}"], ws[f"L{r}"] = "TỔNG CỘNG", f"=SUBTOTAL(9,L9:L{r - 1})"
    sm["B8"], sm["C8"], sm["D8"] = "1", "HỆ THỐNG ĐIỆN", f"=EL!L{r}"
    wb.save(out)


def main_ncmtc(out, mep_sub=False):
    """Bẫy (15.12.2026 – alias TLDA): cột nhân công ghi "NC + MTC" (nhân công + máy thi công); 1 sheet duy nhất có mục
    "PHẦN MEP" gộp nhiều hệ. Trước đây không nhận cột nhân công -> "Chưa có sheet MEP nào để dựng khung"."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BOQ -Mau 1"
    ws["A1"] = "BẢNG TỔNG KHỐI LƯỢNG"
    for c, v in {"A": "STT", "B": "Nội dung công việc", "C": "Thông tin vật tư - thiết bị", "E": "Đơn vị", "F": "Khối lượng",
                 "G": "Đơn giá (Chưa VAT)", "J": "Thành tiền (Chưa VAT)"}.items():
        ws[f"{c}3"] = v
    ws.merge_cells("C3:D3"); ws.merge_cells("G3:I3"); ws.merge_cells("J3:L3")
    for c, v in zip("CDGHIJKL", ["Yêu cầu kỹ thuật", "Nguồn gốc", "Vật tư", "NC + MTC", "Tổng", "Vật tư", "NC + MTC", "Tổng"]):
        ws[f"{c}4"] = v
        ws.merge_cells(f"{c}4:{c}5")
    for c in "ABEF":
        ws.merge_cells(f"{c}3:{c}5")
    rows = [("D", "PHẦN MEP", None, None), ("I", "Phần cấp nước", None, None), (1, "Ống nước PPR D25 PN10", "m", 16),
            (2, "Phụ kiện", "m", 1), ("II", "Phần cấp điện", None, None), (3, "Ống luồn HDPE D65/50", "m", 20),
            # bẫy: "V" đứng một mình là số La Mã (mục con trong PHẦN MEP), không phải mục lớn chữ cái như "F" phía dưới
            ("V", "Công tác khác", None, None), (4, "Đào lấp đất hệ thống MEP chờ", "m3", 23.4),
            ("F", "Chi phí thiết kế", "Gói", 1)]
    r = 7
    for stt, desc, unit, qty in rows:
        if mep_sub and stt == "F":          # biến thể: form có sẵn dòng tổng riêng phần MEP -> INDEX phải trỏ vào dòng này
            ws[f"B{r}"], ws[f"L{r}"] = "Cộng phần MEP", f"=SUBTOTAL(9,L7:L{r - 1})"
            r += 1
        ws[f"A{r}"], ws[f"B{r}"] = stt, desc
        if unit:
            ws[f"E{r}"], ws[f"F{r}"] = unit, qty
            ws[f"I{r}"] = f"=G{r}+H{r}"
            ws[f"J{r}"], ws[f"K{r}"], ws[f"L{r}"] = f"=F{r}*G{r}", f"=F{r}*H{r}", f"=F{r}*I{r}"
        r += 1
    ws[f"B{r}"], ws[f"L{r}"] = "TỔNG CỘNG TRƯỚC THUẾ", f"=SUBTOTAL(9,L7:L{r - 1})"
    # bẫy: 2 dòng thuế ngay dưới dòng tổng, form KHÔNG có vùng in -> vùng in phải gồm cả 2 dòng này
    ws[f"A{r + 1}"], ws[f"B{r + 1}"] = "*", "THUẾ VAT"
    ws[f"A{r + 2}"], ws[f"B{r + 2}"] = "*", "THÀNH TIỀN SAU THUẾ"
    # định dạng như form thật: tiêu đề nền vàng chữ đậm (3 hàng gộp), mục lớn nền xanh cả dòng
    from openpyxl.styles import Font, PatternFill
    yel, blu = PatternFill("solid", fgColor="FFFFD965"), PatternFill("solid", fgColor="FF95DCF7")
    for row in ws.iter_rows(min_row=3, max_row=5, max_col=12):
        for c in row:
            c.fill, c.font = yel, Font(bold=True, size=13)
    for rr in range(7, r):
        if ws[f"A{rr}"].value in ("D", "F"):
            for c in ws[rr][:12]:
                c.fill = blu
    ws.freeze_panes = "G7"
    wb.save(out)


def main_struct(out):
    """Bẫy (15.12.2026): chữ tiêu đề cột nhân công KHÔNG nhận ra được -> phải suy theo cấu trúc như người làm giá.
    F1: có công thức (Tổng = G+H, Thành tiền = F*I) -> suy NC = H theo công thức.
    F2: form trống công thức -> suy theo vị trí (3 cột con giữa KL và Thành tiền = VT, NC, Tổng).
    F3: chỉ 1 cột Đơn giá -> không suy được, phải báo rõ thiếu cột Nhân công/Tổng (người dùng tự gõ cột)."""
    wb = openpyxl.Workbook()
    for k, name in enumerate(("F1", "F2", "F3")):
        ws = wb.active if k == 0 else wb.create_sheet()
        ws.title = name
        ws["A1"] = "BẢNG KHỐI LƯỢNG HỆ THỐNG CẤP THOÁT NƯỚC"
        for c, v in {"A": "STT", "B": "Nội dung công việc", "E": "Đơn vị", "F": "Khối lượng", "G": "Đơn giá", "J": "Thành tiền"}.items():
            ws[f"{c}3"] = v
        if name != "F3":
            ws.merge_cells("G3:I3")
            for c, v in zip("GHI", ["Vật tư", "Phần B (xem ghi chú)", "Tổng"] if name == "F1" else ["Vật tư", "Hạng mục khác", "Σ"]):
                ws[f"{c}4"] = v
        else:
            ws["J3"], ws["H3"] = None, "Thành tiền"
        rows = [("I", "Phần cấp nước", None, None), (1, "Ống nước PPR D25 PN10", "m", 16), (2, "Phụ kiện ống", "cái", 1),
                (3, "Van cổng DN50", "cái", 4)]
        r = 6
        for stt, desc, unit, qty in rows:
            ws[f"A{r}"], ws[f"B{r}"] = stt, desc
            if unit:
                ws[f"E{r}"], ws[f"F{r}"] = unit, qty
                if name == "F1":
                    ws[f"I{r}"], ws[f"J{r}"] = f"=G{r}+H{r}", f"=F{r}*I{r}"
                elif name == "F3":
                    ws[f"H{r}"] = f"=F{r}*G{r}"
            r += 1
    # F4 (15.12.2026, BOQ BNM): dòng QUY CÁCH CON chỉ ghi kích thước nằm dưới tiêu đề nhóm song ngữ (EN rồi VN, không ĐVT)
    # hoặc dưới một dòng hạng mục có tên vật tư -> phải lấy mã của dòng cha ngay phía trên
    ws = wb.create_sheet("F4")
    ws["A1"] = "BẢNG KHỐI LƯỢNG HỆ THỐNG CẤP THOÁT NƯỚC"
    for c, v in {"A": "STT", "B": "Nội dung công việc", "E": "Đơn vị", "F": "Khối lượng", "G": "Đơn giá", "J": "Thành tiền"}.items():
        ws[f"{c}3"] = v
    ws.merge_cells("G3:I3")
    for c, v in zip("GHI", ["Vật tư", "Nhân công", "Tổng"]):
        ws[f"{c}4"] = v
    rows = [("I", "Phần cấp nước", None, None), (1, "Ống nước PPR D25 PN10", "m", 16), (2, "D32", "m", 8), (None, None, None, None),
            (None, "Exhaust air grille (EAG)", None, None), (None, "Miệng gió thải", None, None), (5, "500x300", "cái", 2),
            (None, "Flanged socket MJ", None, None), (None, "Mối nối MJ", None, None), (6, "DN110", "cái", 2),
            (None, "Air duct (GI sheet Z180) included hanger, support and accessories", None, None),
            (None, "Ống gió (Z180) bao gồm giá đỡ ty treo và vật tư phụ", None, None), (7, "0.58mm thickness", "m2", 30),
            (None, "0.75mm thickness", None, None), (None, "0.95mm thickness", "m2", 12),   # dòng quy cách không ĐVT ở giữa
            (None, "Odor control cap", None, None), (None, "Chụp lọc xử lý khử mùi", None, None), (8, "DN100", "cái", 1),
            (None, "Socket outlet", None, None), (None, "Ổ cắm đôi", None, None), (9, "16A", "cái", 2),
            (None, "Flanged gate valve", None, None), (None, "Van cổng mặt bích", None, None),
            (3, "DN50", "cái", 4), (4, "DN65", "cái", 2),
            # đã có mã theo ngữ cảnh (tiêu đề van phía trên) nhưng dòng cha gần nhất là louver -> không tự đổi, đưa vào "Mã cần xem lại"
            (None, "Fresh air louver c/w IS", None, None), (None, "Cửa lấy gió tươi", None, None), (10, "800x400", "cái", 1)]
    r = 6
    for stt, desc, unit, qty in rows:
        ws[f"A{r}"], ws[f"B{r}"] = stt, desc
        if unit:
            ws[f"E{r}"], ws[f"F{r}"] = unit, qty
            ws[f"I{r}"], ws[f"J{r}"] = f"=G{r}+H{r}", f"=F{r}*I{r}"
        r += 1
    wb.save(out)


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "fixture_boq.xlsx")
