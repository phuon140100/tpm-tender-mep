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
        ws["L12"] = "Bổ sung"                        # bẫy: ghi chú CĐT nằm ngoài form
        ws["X15"] = "TCQ-04"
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


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "fixture_boq.xlsx")
